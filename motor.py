"""Lógica de cálculo extraída de gerar_excel_horas_v11.ipynb."""

import re
from pathlib import Path
from typing import NamedTuple, Optional

import pandas as pd

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pypdf import PdfReader


# --- Regras de cálculo ---
DIURNO_INICIO, DIURNO_FIM = 7, 20
HORAS_PRIMEIRA_TAXA = 1      # 1 por DIA nas diurnas (150%) e 1 por noite seguida nas noturnas (187,5%)

DN_COLUNAS = {
    "Horas diurnas":  ("DN D 150%", "DN D 175%"),
    "Horas noturnas": ("DN N 187,5%", "DN N 218,75%"),
}

REGRAS_SIMPLES = {
    "DC D 200%":         (("DC",), "Horas diurnas"),
    "DC N 250%":         (("DC",), "Horas noturnas"),
    "DS D 200%":         (("DS",), "Horas diurnas"),
    "DS N 250%":         (("DS",), "Horas noturnas"),
    "FE D 200%":         (("FE",), "Horas diurnas"),
    "FE N 250%":         (("FE",), "Horas noturnas"),
    "DCFE/DSFE D 200%":  (("DCFE", "DSFE"), "Horas diurnas"),
    "DCFE/DSFE N 250%":  (("DCFE", "DSFE"), "Horas noturnas"),
}

COLUNAS_ENTRADA = ["Dia", "Situacao", "Entrada", "Saida", "Observacoes"]
COLUNAS_PAGAMENTO = [c for par in DN_COLUNAS.values() for c in par] + list(REGRAS_SIMPLES)
COLUNAS_DETALHE = (["Dia", "Situacao", "Entrada", "Saida", "Continuacao DN N", "Grupo noturno",
                    "Horas total", "Horas diurnas", "Horas noturnas", "Observacoes"] + COLUNAS_PAGAMENTO)
COLUNAS_OCULTAS = ["Continuacao DN N", "Grupo noturno", "Horas total", "Horas diurnas", "Horas noturnas"]


class CodigoPagamento(NamedTuple):
    codigo: int
    descricao: str
    percentagem: float
    coluna_detalhe: str


CODIGOS = [
    CodigoPagamento(4543, "Trab. Supl. Dia Nor. Diurno 150%", 1.50, "DN D 150%"),
    CodigoPagamento(4553, "Trab. Supl. Dia Nor. Diurno 175%", 1.75, "DN D 175%"),
    CodigoPagamento(4563, "Trab. Sup. Dia Nor. Noct. 187,5%", 1.875, "DN N 187,5%"),
    CodigoPagamento(4573, "Trab. Sup. Dia Nor. Noc. 218,75%", 2.1875, "DN N 218,75%"),
    CodigoPagamento(4578, "Trab. Supl. DC/Fer. Noct. 250%", 2.50, "DCFE/DSFE N 250%"),
    CodigoPagamento(4583, "Trab. Supl. DC Diurno 200%", 2.00, "DC D 200%"),
    CodigoPagamento(4593, "Trab. Supl. DC Noturno 250%", 2.50, "DC N 250%"),
    CodigoPagamento(4603, "Trab. Supl. DS Diurno 200%", 2.00, "DS D 200%"),
    CodigoPagamento(4613, "Trab. Supl. DS Noturno 250%", 2.50, "DS N 250%"),
    CodigoPagamento(4616, "Trab. Supl. DC/Fer. Diurno 200%", 2.00, "DCFE/DSFE D 200%"),
    CodigoPagamento(4643, "Trab. Normal Diurno Feriado 200%", 2.00, "FE D 200%"),
    CodigoPagamento(4653, "Trab. Normal Noct. Feriado 250%", 2.50, "FE N 250%"),
]


class Compensacao(NamedTuple):
    codigo: int
    descricao: str
    taxa: float
    percentagem: float
    codigos_base: tuple


COMPENSACOES = [
    Compensacao(4253, "Trab. Supl. DN 200% Compensação", 0.25, 2.00, (4543, 4553, 4563, 4573)),  # FE (4643/4653) nao tem compensacao
    Compensacao(4656, "Trab. Supl. DC/Fer. Diurno 200% Comp.", 0.50, 2.00, (4616,)),
    Compensacao(4663, "Trab. Supl. DC Diurno 200% Comp.", 0.50, 2.00, (4583,)),
    Compensacao(4666, "Trab. Supl. DC/Fer. Noct. 250% Comp.", 0.50, 2.50, (4578,)),
    Compensacao(4673, "Trab. Supl. DC Noturno 250% Comp.", 0.50, 2.50, (4593,)),
    Compensacao(4683, "Trab. Supl. DS Diurno 200% Comp.", 0.50, 2.00, (4603,)),
    Compensacao(4693, "Trab. Supl. DS Noturno 250% Comp.", 0.50, 2.50, (4613,)),
]
COLUNAS_RESUMO = ["Codigo", "% da Taxa Horaria", "Horas", "Valor (€)"]

ROTULOS = {"Situacao": "Situação", "Saida": "Saída", "Observacoes": "Observações",
           "Continuacao DN N": "Continuação DN N", "Codigo": "Código", "% da Taxa Horaria": "% da Taxa Horária"}

CAMPOS_CABECALHO = {
    "cod": "CódRow1", "nome": "Nome do FuncionárioRow1", "mes": "Data MêsAnoRow1",
    "ccusto": "C CustoRow1", "cat": "CategoriaRow1",
}
X_FIM_SITUACAO = 119
X_FIM_PERIODOS = 276
X_FIM_MOTIVO_JUSTIF = 428
LARGURA_COLUNA_HORA = 25.4
Y_MIN_TABELA, Y_MAX_TABELA = 80, 600


# --- Leitura do PDF ---
class Campo(NamedTuple):
    nome: str
    valor: Optional[str]
    x: float
    y: float


def parse_hora(txt):
    """'08 00' / '08:00' / '08:00' / '0800' / '8h30' -> horas decimais.

    Aceita HHmm (4 algarismos seguidos), HH mm, HH:mm, HH:mm e HHhmm.
    """
    texto = str(txt or "").strip()

    # HHmm sem separador (ex.: 2200 -> 22:00)
    m = re.fullmatch(r"(\d{2})(\d{2})", texto)
    if m:
        horas, minutos = int(m.group(1)), int(m.group(2))
        return horas + minutos / 60 if minutos < 60 else None

    # HH seguido de qualquer separador nao numerico (espaco, :, h, _, etc.)
    m = re.fullmatch(r"(\d{1,2})\D+(\d{1,2})", texto)
    return int(m.group(1)) + int(m.group(2)) / 60 if m else None


def _propriedade(anotacao, chave):
    no = anotacao
    while no is not None:
        if chave in no:
            return no[chave]
        no = no["/Parent"].get_object() if "/Parent" in no else None
    return None


def ler_campos_pdf(caminho):
    campos = []
    for anotacao in PdfReader(caminho).pages[0].get("/Annots", []):
        a = anotacao.get_object()
        if a.get("/Subtype") != "/Widget":
            continue
        x0, y0, x1, y1 = [float(v) for v in a["/Rect"]]
        valor = _propriedade(a, "/V")
        campos.append(Campo(str(_propriedade(a, "/T")), None if valor is None else str(valor).strip(),
                            (x0 + x1) / 2, (y0 + y1) / 2))
    return campos


def extrair_cabecalho(campos):
    valores = {c.nome: c.valor for c in campos}
    return {chave: valores.get(nome) or "" for chave, nome in CAMPOS_CABECALHO.items()}


def _coluna_por_posicao(x):
    if x < X_FIM_SITUACAO:
        return "sit"
    if x < X_FIM_PERIODOS:
        return int((x - X_FIM_SITUACAO) // LARGURA_COLUNA_HORA)
    if x < X_FIM_MOTIVO_JUSTIF:
        return None
    return "obs"


def extrair_tabela(campos):
    y_do_dia = {int(m.group(1)): c.y for c in campos
                if (m := re.fullmatch(r"Situação Escala1(\d+)", c.nome))}

    def dia_da_linha(y):
        return min(y_do_dia, key=lambda dia: abs(y_do_dia[dia] - y))

    tabela = {dia: {} for dia in y_do_dia}
    for c in campos:
        coluna = _coluna_por_posicao(c.x)
        if c.valor and Y_MIN_TABELA <= c.y <= Y_MAX_TABELA and coluna is not None:
            tabela[dia_da_linha(c.y)][coluna] = c.valor
    return tabela


def extrair_periodos(tabela):
    periodos = []
    for dia in sorted(tabela):
        linha = tabela[dia]
        situacao = linha.get("sit", "").upper()
        obs = linha.get("obs", "")
        for p in range(3):
            entrada, saida = parse_hora(linha.get(2 * p)), parse_hora(linha.get(2 * p + 1))
            if entrada is None or saida is None or not situacao:
                continue
            if 0 < saida <= entrada:
                periodos.append((dia, situacao, entrada, 24, obs))
                periodos.append((dia, situacao, 0, saida, obs))
            else:
                periodos.append((dia, situacao, entrada, saida or 24, obs))
    return periodos


def ler_pdf(caminho):
    campos = ler_campos_pdf(caminho)
    return extrair_cabecalho(campos), extrair_periodos(extrair_tabela(campos))


# --- Detalhe ---
def criar_detalhe(periodos):
    df = pd.DataFrame(periodos, columns=COLUNAS_ENTRADA).astype(
        {"Dia": int, "Entrada": float, "Saida": float})

    df["Horas total"] = df["Saida"] - df["Entrada"]
    df["Horas diurnas"] = (df["Saida"].clip(upper=DIURNO_FIM)
                           - df["Entrada"].clip(lower=DIURNO_INICIO)).clip(lower=0)
    df["Horas noturnas"] = df["Horas total"] - df["Horas diurnas"]

    anterior = df[["Dia", "Saida", "Situacao", "Horas noturnas"]].shift(1)
    dia_normal = df["Situacao"] == "DN"
    tem_noite = df["Horas noturnas"] > 0
    meia_noite = (df["Entrada"] == 0) & (anterior["Saida"] == 24)
    adjacente = (df["Entrada"] - anterior["Saida"]).abs() < 1e-9
    cont_noite = (dia_normal & tem_noite & (anterior["Situacao"] == "DN") & (anterior["Horas noturnas"] > 0)
                  & (df["Dia"] - anterior["Dia"]).isin([0, 1]) & (meia_noite | adjacente))
    df["Continuacao DN N"] = ["Sim" if cn else "Não" for cn in cont_noite]
    df["Grupo noturno"] = (~cont_noite).cumsum()

    def primeira_hora_do_grupo(horas, grupo):
        ja_usadas = horas.groupby(grupo).cumsum() - horas
        return horas.clip(upper=(HORAS_PRIMEIRA_TAXA - ja_usadas).clip(lower=0))

    grupo_de = {"Horas diurnas": df["Dia"], "Horas noturnas": df["Grupo noturno"]}
    for base, (primeira_hora, restantes) in DN_COLUNAS.items():
        horas_dn = df[base].where(dia_normal, 0.0)
        df[primeira_hora] = primeira_hora_do_grupo(horas_dn, grupo_de[base])
        df[restantes] = (df[base] - df[primeira_hora]).where(dia_normal, 0.0)

    for coluna, (situacoes, base) in REGRAS_SIMPLES.items():
        df[coluna] = df[base].where(df["Situacao"].isin(situacoes), 0.0)

    return df[COLUNAS_DETALHE]


# --- Resumo ---
NAN = float("nan")


def _linha_resumo(codigo, percentagem, horas, valor):
    return {"Codigo": codigo, "% da Taxa Horaria": percentagem, "Horas": horas, "Valor (€)": valor}


def _itens_resumo():
    return sorted(CODIGOS + COMPENSACOES, key=lambda item: item.codigo)


def criar_resumo(detalhe, taxa_horaria=None):
    horas_do_codigo = {c.codigo: detalhe[c.coluna_detalhe].sum() for c in CODIGOS}
    linhas = []
    for item in _itens_resumo():
        if isinstance(item, Compensacao):
            horas = item.taxa * sum(horas_do_codigo[codigo] for codigo in item.codigos_base)
            percentagem_tabela = item.taxa
        else:
            horas = horas_do_codigo[item.codigo]
            percentagem_tabela = item.percentagem
        valor = horas * item.percentagem * taxa_horaria if taxa_horaria else NAN
        linhas.append(_linha_resumo(f"{item.codigo} - {item.descricao}", percentagem_tabela, horas, valor))
    return pd.DataFrame(linhas, columns=COLUNAS_RESUMO)


# --- Excel ---
FONTE = "Arial"
F_NORMAL = Font(name=FONTE)
F_NEGRITO = Font(name=FONTE, bold=True)
F_CABECALHO = Font(name=FONTE, bold=True, color="FFFFFF")
F_TITULO = Font(name=FONTE, bold=True, size=14)
FUNDO_CABECALHO = PatternFill("solid", fgColor="000000")
_FINO = Side(style="thin", color="999999")
BORDA = Border(left=_FINO, right=_FINO, top=_FINO, bottom=_FINO)
CENTRADO = Alignment(horizontal="center", vertical="center", wrap_text=True)
MEIO = Alignment(vertical="center")

FMT_HORA = "[h]:mm"
FMT_HORAS_VAZIO = '0.00;-0.00;;@'
FMT_HORAS_TRACO = '0.00;-0.00;"-"'
FMT_EURO = '#,##0.00 "€"'
FOLHA_COMPLETA = "Descrição Completa"
FOLHA_DESCRICAO = "Descrição"
FOLHA_DETALHE = "Detalhe"
LINHAS_LIVRES = 10
MIN_LINHAS_DETALHE = 30


def _cabecalho_tabela(ws, linha, titulos):
    for i, titulo in enumerate(titulos, 1):
        c = ws.cell(linha, i, ROTULOS.get(titulo, titulo))
        c.font, c.fill, c.border, c.alignment = F_CABECALHO, FUNDO_CABECALHO, BORDA, CENTRADO
    ws.row_dimensions[linha].height = 32


def _escrever_detalhe(ws, detalhe):
    letra = {nome: get_column_letter(i) for i, nome in enumerate(detalhe.columns, 1)}
    _cabecalho_tabela(ws, 1, detalhe.columns)
    registos = detalhe[COLUNAS_ENTRADA].to_dict("records")
    ultima = 1 + max(MIN_LINHAS_DETALHE, len(registos) + LINHAS_LIVRES)

    for r in range(2, ultima + 1):
        def ref(nome):
            return f"{letra[nome]}{r}"
        situacao = f'${letra["Situacao"]}{r}'

        if r - 2 < len(registos):
            reg = registos[r - 2]
            ws[ref("Dia")] = int(reg["Dia"])
            ws[ref("Situacao")] = reg["Situacao"]
            ws[ref("Entrada")] = reg["Entrada"] / 24
            ws[ref("Saida")] = reg["Saida"] / 24
            ws[ref("Observacoes")] = reg["Observacoes"]

        ent, sai = ref("Entrada"), ref("Saida")
        ws[ref("Horas total")] = f'=IF(OR({ent}="",{sai}=""),0,ROUND(({sai}-{ent})*24,10))'
        ws[ref("Horas diurnas")] = (f'=IF(OR({ent}="",{sai}=""),0,'
                                    f'ROUND(MAX(0,MIN({sai},{DIURNO_FIM}/24)-MAX({ent},{DIURNO_INICIO}/24))*24,10))')
        ws[ref("Horas noturnas")] = f'=ROUND({ref("Horas total")}-{ref("Horas diurnas")},10)'

        def anterior(nome):
            return f"{letra[nome]}{r - 1}"

        cont_noite = (f'AND({situacao}="DN",{ref("Horas noturnas")}>0,{anterior("Horas noturnas")}>0,'
                      f'{situacao}=${letra["Situacao"]}{r - 1},'
                      f'OR({ref("Dia")}-{anterior("Dia")}=0,{ref("Dia")}-{anterior("Dia")}=1),'
                      f'OR(AND({ent}=0,{anterior("Saida")}=1),'
                      f'ABS({ent}-{anterior("Saida")})<0.000001))')
        ws[ref("Continuacao DN N")] = f'=IF({ref("Dia")}="","",IF(IFERROR({cont_noite},FALSE),"Sim","Não"))'
        ws[ref("Grupo noturno")] = (
            f'=IF({ref("Dia")}="","",IF({ref("Continuacao DN N")}="Sim",'
            f'{anterior("Grupo noturno")},N({anterior("Grupo noturno")})+1))')

        def acima(nome):
            return f"{letra[nome]}$1:{letra[nome]}{r - 1}"
        grupo_de = {"Horas diurnas": "Dia", "Horas noturnas": "Grupo noturno"}
        for base, (primeira_hora, restantes) in DN_COLUNAS.items():
            grupo = grupo_de[base]
            ja_usadas = f'SUMIFS({acima(primeira_hora)},{acima(grupo)},{ref(grupo)})'
            ws[ref(primeira_hora)] = (f'=IF({situacao}="DN",'
                                      f'ROUND(MAX(0,MIN({ref(base)},{HORAS_PRIMEIRA_TAXA}-{ja_usadas})),10),0)')
            ws[ref(restantes)] = f'=IF({situacao}="DN",ROUND({ref(base)}-{ref(primeira_hora)},10),0)'
        for coluna, (situacoes, base) in REGRAS_SIMPLES.items():
            teste = ",".join(f'{situacao}="{s}"' for s in situacoes)
            ws[ref(coluna)] = f'=IF(OR({teste}),ROUND({ref(base)},10),0)'

        for nome in detalhe.columns:
            c = ws[ref(nome)]
            c.font, c.border, c.alignment = F_NORMAL, BORDA, MEIO
            if nome in ("Entrada", "Saida"):
                c.number_format = FMT_HORA
            elif nome.startswith("Horas") or nome in COLUNAS_PAGAMENTO:
                c.number_format = FMT_HORAS_TRACO if r - 2 < len(registos) else FMT_HORAS_VAZIO

    for nome, largura in zip(detalhe.columns, [6, 10, 9, 9, 12, 10, 10, 10, 10, 30] + [12] * len(COLUNAS_PAGAMENTO)):
        ws.column_dimensions[letra[nome]].width = largura
    for nome in COLUNAS_OCULTAS:
        ws.column_dimensions[letra[nome]].hidden = True
    ws.freeze_panes = "A2"
    return ultima, letra


def _estilo_linha_resumo(ws, r):
    for c in range(1, 5):
        x = ws.cell(r, c)
        x.font, x.border, x.alignment = F_NORMAL, BORDA, MEIO
    ws.cell(r, 2).number_format = "0.00%"
    ws.cell(r, 3).number_format = FMT_HORAS_TRACO
    ws.cell(r, 4).number_format = FMT_EURO


def _escrever_resumo(ws, cabecalho, resumo, letra_detalhe, ultima_linha_detalhe, taxa_horaria,
                     ocultar_vazias=False):
    ws["A1"] = "Folha de Trabalho Suplementar – Resumo de horas"
    ws["A1"].font, ws["A1"].alignment = F_TITULO, MEIO
    ws["A2"] = (f'{cabecalho["nome"]} | Cód. {cabecalho["cod"]} | C. Custo {cabecalho["ccusto"]} | '
                f'Categoria {cabecalho["cat"]} | Mês {cabecalho["mes"]}')
    ws["A2"].font, ws["A2"].alignment = F_NORMAL, MEIO

    ws["A4"] = "Taxa Horária (€)"
    ws["B4"] = taxa_horaria
    ws["A4"].font, ws["A4"].alignment = F_NEGRITO, MEIO
    ws["B4"].font, ws["B4"].border, ws["B4"].alignment = F_NORMAL, BORDA, MEIO
    ws["B4"].number_format = FMT_EURO

    primeira = 7
    _cabecalho_tabela(ws, primeira - 1, COLUNAS_RESUMO)
    itens = _itens_resumo()
    linha_do_codigo = {item.codigo: primeira + i for i, item in enumerate(itens)}

    for item, (_, linha) in zip(itens, resumo.iterrows()):
        r = linha_do_codigo[item.codigo]
        ws.cell(r, 1, linha["Codigo"])
        ws.cell(r, 2, linha["% da Taxa Horaria"])
        if isinstance(item, Compensacao):
            celulas_base = ",".join(f"C{linha_do_codigo[codigo]}" for codigo in item.codigos_base)
            ws.cell(r, 3, f"=B{r}*SUM({celulas_base})")
            ws.cell(r, 4, f'=IF($B$4="","",C{r}*{item.percentagem:g}*$B$4)')
        else:
            col = letra_detalhe[item.coluna_detalhe]
            ws.cell(r, 3, f"=SUM({FOLHA_DETALHE}!{col}$2:{col}${ultima_linha_detalhe})")
            ws.cell(r, 4, f'=IF($B$4="","",C{r}*B{r}*$B$4)')
        _estilo_linha_resumo(ws, r)
        if ocultar_vazias and abs(linha["Horas"]) < 1e-9:
            ws.row_dimensions[r].hidden = True

    total = primeira + len(itens)
    ws.cell(total, 1, "TOTAL")
    ws.cell(total, 4, f'=IF($B$4="","",SUM(D{primeira}:D{total - 1}))')
    for c in range(1, 5):
        x = ws.cell(total, c)
        x.font, x.fill, x.border, x.alignment = F_CABECALHO, FUNDO_CABECALHO, BORDA, MEIO
    ws.cell(total, 4).number_format = FMT_EURO

    for col, largura in zip("ABCD", [54, 16, 12, 14]):
        ws.column_dimensions[col].width = largura


def exportar_excel(cabecalho, detalhe, resumo, ficheiro, taxa_horaria=None):
    wb = Workbook()
    ws_descricao = wb.active
    ws_descricao.title = FOLHA_DESCRICAO
    ws_detalhe = wb.create_sheet(FOLHA_DETALHE)
    ws_completa = wb.create_sheet(FOLHA_COMPLETA)

    ultima, letra = _escrever_detalhe(ws_detalhe, detalhe)
    _escrever_resumo(ws_completa, cabecalho, resumo, letra, ultima, taxa_horaria)
    _escrever_resumo(ws_descricao, cabecalho, resumo, letra, ultima, taxa_horaria, ocultar_vazias=True)
    wb.save(ficheiro)


def processar(pdf, saida=None, taxa_horaria=None, csv_pt=None):
    cabecalho, periodos = ler_pdf(pdf)
    detalhe = criar_detalhe(periodos)
    resumo = criar_resumo(detalhe, taxa_horaria)
    if saida:
        base = Path(saida).with_suffix("")
    else:
        m = re.search(r"(\d{1,2})\D+(\d{4})", cabecalho["mes"])
        aaaamm = f"{m.group(2)}{int(m.group(1)):02d}" if m else "AAAAMM"
        base = Path(f"{cabecalho['cod']}_Calculo_Trabalho_Suplementar_{aaaamm}")
    ficheiro_excel = base.with_suffix(".xlsx")
    exportar_excel(cabecalho, detalhe, resumo, ficheiro_excel, taxa_horaria)
    if csv_pt is not None:
        ficheiros = [ficheiro_excel, *exportar_csv(detalhe, resumo, base, csv_pt)]
    else:
        ficheiros = [ficheiro_excel]
    return detalhe, resumo, ficheiros


# --- Auxiliares para a app web ---
def exportar_csv(detalhe, resumo, base, csv_pt):
    sep, dec = (";", ",") if csv_pt else (",", ".")
    ficheiros = []
    for nome, df in (("Detalhe", detalhe), ("Resumo", resumo)):
        destino = Path(f"{nome}_{base.name}.csv")
        df.to_csv(destino, sep=sep, decimal=dec, index=False, encoding="utf-8-sig")
        ficheiros.append(destino)
    return ficheiros


def nome_base(cabecalho):
    m = re.search(r"(\d{1,2})\D+(\d{4})", cabecalho["mes"])
    aaaamm = f"{m.group(2)}{int(m.group(1)):02d}" if m else "AAAAMM"
    return f"{cabecalho['cod']}_Calculo_Trabalho_Suplementar_{aaaamm}"


def excel_em_memoria(cabecalho, detalhe, resumo, taxa_horaria):
    from io import BytesIO
    destino = BytesIO()
    exportar_excel(cabecalho, detalhe, resumo, destino, taxa_horaria)
    destino.seek(0)
    return destino


def csv_em_memoria(df, csv_pt):
    from io import BytesIO
    sep, dec = (";", ",") if csv_pt else (",", ".")
    destino = BytesIO()
    df.to_csv(destino, sep=sep, decimal=dec, index=False, encoding="utf-8-sig")
    destino.seek(0)
    return destino
