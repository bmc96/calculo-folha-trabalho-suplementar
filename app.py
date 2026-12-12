"""App web para gerar o Excel de trabalho suplementar a partir de um PDF.

Versao simplificada: sem st.stop() e com resultados em session_state,
para evitar reruns desnecessarios no Streamlit Cloud.
"""

from html import escape
from io import BytesIO
import re

import pandas as pd
import streamlit as st

import motor


st.set_page_config(page_title="Trabalho Suplementar", page_icon="⏱️", layout="wide")

# Esconde Share/GitHub/Star/Edit e o menu mesmo sem o .streamlit/config.toml.
st.markdown(
    """
    <style>
      #MainMenu,
      [data-testid="stMainMenu"],
      [data-testid="stMainMenuButton"],
      [data-testid="mainMenu"],
      button[aria-label="Menu"],
      button[title="Menu"] {display: none !important;}
      header {visibility: hidden;}
      footer {visibility: hidden;}
      footer, [data-testid="stFooter"], .stFooter {display: none !important;}
      .stActionButton {visibility: hidden;}

      /* Tabelas sem scroll: ocupam toda a largura e mostram todas as linhas */
      .tabela {width:100%; border-collapse:collapse; font-size:16px; table-layout:fixed;}
      .tabela th {background:#000;color:#fff;padding:6px 4px;border:1px solid #555;text-align:center;font-weight:600;}
      .tabela td {padding:6px 4px;border:1px solid #555;text-align:right;overflow-wrap:anywhere;}
      .tabela.resumo td:nth-child(1) {text-align:left;}
      .tabela.resumo th:nth-child(1) {width:55%;}
      .tabela.detalhe td:nth-child(-n+4) {text-align:center;}
      /* Telemovel: Codigo mais estreito (2 linhas), mais espaco para os numeros */
      @media (max-width: 640px) {
        .tabela.resumo {font-size:14px;}
        .tabela.resumo th:nth-child(1) {width:42%;}
        .tabela.resumo th:nth-child(2) {width:19%;}
        .tabela.resumo th:nth-child(3) {width:16%;}
        .tabela.resumo td:nth-child(n+2) {white-space:nowrap; overflow-wrap:normal;}
      }
      /* Detalhe: so scroll horizontal, sem scroll vertical */
      .tabela-scroll {width:100%; overflow-x:auto; overflow-y:hidden;}
      /* Ocupa a pagina toda; as larguras em % repartem o espaco por todas as colunas */
      .tabela.detalhe {min-width:1260px;}
      .tabela.detalhe th {padding:6px 1px; font-size:14px;}
      .tabela.detalhe th:nth-child(n+5) {width:4.79%;}
      .tabela.detalhe td:nth-child(n+5) {padding:6px 3px;}
      .tabela.detalhe th:nth-child(1) {width:3%;}
      .tabela.detalhe th:nth-child(2) {width:4.9%;}
      .tabela.detalhe th:nth-child(3) {width:5%;}
      .tabela.detalhe th:nth-child(4) {width:4.7%;}
      /* Dia e Situacao sempre numa so linha (web e telemovel) */
      .tabela.detalhe td:nth-child(-n+2) {white-space:nowrap; overflow-wrap:normal;}
      /* Observacoes: ultima coluna, alinhada a esquerda */
      .tabela.detalhe th:last-child {width:24.9%; font-size:16px;}
      .tabela.detalhe td:last-child {text-align:left;}

      /* Titulo "Detalhe" com o mesmo tamanho da linha do Mes */
      [data-testid="stExpander"] summary p {font-size:18px !important; font-weight:700 !important;}

      /* Upload: botao a esquerda, texto a sua direita, centrado verticalmente */
      [data-testid="stFileUploaderDropzone"] {
        min-height: 64px !important; padding: 4px 12px !important;
        display: flex !important; flex-direction: row !important; flex-wrap: nowrap !important;
        align-items: center !important; justify-content: flex-start !important;
      }
      [data-testid="stFileUploaderDropzone"] > span {flex: 0 0 auto !important;}
      [data-testid="stFileUploaderDropzone"] button[data-testid="stBaseButton-secondary"] {
        min-height: 44px !important; min-width: 130px !important;
        font-size: 16px !important; padding: 0 18px !important;
      }
      [data-testid="stFileUploaderDropzone"] button[data-testid="stBaseButton-secondary"] * {
        font-size: 16px !important; font-weight: 400 !important;
      }
      button[aria-label="Add files"] {display: none !important;}
      /* Ficheiro carregado: chip compacto em vez de uma caixa larga */
      [data-testid="stFileChip"] {
        width: max-content !important; max-width: 100% !important;
        min-width: 0 !important; height: 44px !important; padding: 0 8px !important;
      }
      [data-testid="stFileChipDeleteBtn"] {width: 28px !important; flex: 0 0 28px !important; align-self: center !important;}
      [data-testid="stFileChipDeleteBtn"] button {
        min-width: 0 !important; width: 28px !important; min-height: 28px !important;
        padding: 0 !important;
      }
      [data-testid="stFileChipName"] {
        width: auto !important; font-size: 16px !important; max-width: 140px !important;
        white-space: nowrap !important; overflow: hidden !important; text-overflow: ellipsis !important;
      }
      /* Taxa: caixa cinzenta identica a do upload, sem botoes + / - */
      [data-testid="stTextInputRootElement"] {
        height: 64px !important; display: flex !important; align-items: center !important;
      }
      [data-testid="stTextInput"] input {
        width: 100% !important; height: 60px !important; min-height: 0 !important;
        line-height: 60px !important; margin: 0 !important; padding: 0 12px !important;
        font-size: 20px !important; text-align: left !important;
      }
      [data-testid="stNumberInputStepDown"],
      [data-testid="stNumberInputStepUp"] {display: none !important;}

      /* Rotulos e botao com o mesmo tamanho, um pouco abaixo do nome */
      [data-testid="stWidgetLabel"] p,
      [data-testid="stMetricLabel"] p {font-size: 18px !important; font-weight: 700 !important;}
      [data-testid="stDownloadButton"] button,
      [data-testid="stDownloadButton"] button * {font-size: 22px !important; font-weight: 600 !important;}
      [data-testid="stDownloadButton"] button {min-height: 84px !important;}

      /* Tres niveis de texto: titulo 32px, seccoes 18px, texto 16px */
      h1 {font-size:32px !important;}
      h3 {font-size:18px !important; font-weight:700 !important;}
      [data-testid="stMetricValue"], [data-testid="stMetricValue"] * {
        font-size:22px !important; font-weight:400 !important; line-height:1.3 !important;
      }
      [data-testid="stMetric"], [data-testid="stMetric"] > div {gap:0 !important;}
      [data-testid="stMainBlockContainer"] {padding-top:2rem !important;}
      @media (max-width: 640px) {h1 {font-size:26px !important;}}
      /* "Press Enter to apply": a direita, centrado na caixa da taxa */
      [data-testid="stTextInput"] div:has(> [data-testid="InputInstructions"]) {
        top: auto !important; bottom: 0 !important; left: auto !important; right: 12px !important;
        height: 64px !important; display: flex !important; align-items: center !important;
      }
      [data-testid="stTextInput"] [data-testid="InputInstructions"] {position: static !important;}
      /* Ficheiro carregado: ocupa quase toda a caixa, com o X na ponta direita */
      [data-testid="stFileUploaderDropzone"] *:has([data-testid="stFileChip"]) {
        flex: 1 1 auto !important; width: 100% !important; max-width: 100% !important;
      }
      [data-testid="stFileChip"] {width: 100% !important; height: 52px !important;}
      /* Sem "200MB per file" */
      [data-testid="stFileUploaderDropzoneInstructions"] {display: none !important;}
      [data-testid="stFileChipName"] {max-width: none !important;}
      [data-testid="stFileChipDeleteBtn"] {margin-left: auto !important;}
      /* Nome do ficheiro ate junto ao X, sem a linha dos MB */
      [data-testid="stFileChip"] div:has(> [data-testid="stFileChipName"]) {
        flex: 1 1 auto !important; min-width: 0 !important; width: auto !important; max-width: none !important;
      }
      [data-testid="stFileChipName"] {width: 100% !important;}
      [data-testid="stFileChipName"] + div {display: none !important;}
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("Cálculo de Trabalho Suplementar")
st.markdown(
    """
    <div style="font-size:16px;line-height:1.6;opacity:0.85;margin-bottom:16px;">
      Carregue a Folha de Trabalho Suplementar (.pdf).<br>
      Caso tenha HRDL, substitua pelo tipo de dia em que foi realizado: DN, DC, DS ou FE.<br>
      Devem ser incluídos na folha os turnos realizados em trabalho extraordinário, mesmo que estejam em escala.
    </div>
    """,
    unsafe_allow_html=True,
)

# wrap=True (por omissao) faz as colunas passarem para a linha de baixo no telemovel.
def ler_taxa(texto):
    """'20,5', '20.5' ou '1.000,00 €' -> numero entre 0 e 1000; None se for invalido."""
    texto = texto.replace(" ", "").removesuffix("€")
    if "," in texto:
        texto = texto.replace(".", "").replace(",", ".")
    try:
        valor = float(texto or 0)
    except ValueError:
        return None
    return valor if 0 <= valor <= 1000 else None


col_pdf, col_espaco, col_taxa = st.columns([1, 1, 1])

with col_pdf:
    upload = st.file_uploader(
        "Folha de Trabalho Suplementar",
        type=["pdf"],
        accept_multiple_files=False,
    )

with col_espaco:
    pass

with col_taxa:
    def arrumar_taxa():
        valor = ler_taxa(st.session_state.taxa_texto)
        if valor is not None:
            numero = f"{valor:,.2f}".translate(str.maketrans(",.", ".,"))
            st.session_state.taxa_texto = f"{numero} €"

    st.session_state.setdefault("taxa_texto", "0,00 €")
    st.text_input(
        "Taxa Horária — opcional",
        key="taxa_texto",
        on_change=arrumar_taxa,
        help=("Com a taxa a 0,00, a coluna Valor e o Total não são calculados.\n\n"
              "Os valores são aproximados: o recibo de vencimento usa uma taxa horária "
              "com mais casas decimais, pelo que podem existir pequenas diferenças."),
    )
    taxa_horaria = ler_taxa(st.session_state.taxa_texto)
    if taxa_horaria is None:
        st.error("Taxa inválida. Escreva um valor como 20,00.")
        taxa_horaria = 0.0


def hora_decimal_para_texto(valor):
    horas = int(valor)
    minutos = int(round((valor - horas) * 60))
    return f"{horas:02d}:{minutos:02d}"


def formato_pt(valor, formato="{:,.2f}"):
    """Formato do recibo de vencimento: 2.213,23 (ponto nos milhares, virgula decimal)."""
    texto = formato.format(valor).translate(str.maketrans(",.", ".,"))
    return texto.replace("%", "\u00a0%").replace("€", "\u00a0€")


MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho",
         "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]


def mes_extenso(texto):
    """'09/2026' -> '09/2026 · Setembro de 2026'; outro formato fica como esta."""
    partes = re.fullmatch(r"\s*(\d{1,2})\s*[/.\- ]\s*(\d{4})\s*", str(texto))
    if not partes or not 1 <= int(partes[1]) <= 12:
        return str(texto)
    mes = int(partes[1])
    return f"{mes:02d}/{partes[2]} · {MESES[mes - 1]} de {partes[2]}"


def tabela_html(df, formatos=None, classe="tabela"):
    """Tabela HTML simples, sem contentor de scroll."""
    formatos = formatos or {}
    def titulo(coluna):
        if coluna == "Valor (€)":
            return "Valor"
        if coluna == "% da Taxa Horaria":
            return "% da Taxa Horária"
        texto = escape(str(motor.ROTULOS.get(coluna, coluna)))
        # Colunas de pagamento: a percentagem passa para a linha de baixo
        return "<br>".join(texto.rsplit(" ", 1)).replace("DCFE/", "DCFE/<wbr>") if texto.endswith("%") else texto

    cabecalho = "".join(f"<th>{titulo(c)}</th>" for c in df.columns)
    linhas = []
    for _, linha in df.iterrows():
        celulas = []
        for coluna in df.columns:
            valor = linha[coluna]
            if pd.isna(valor):
                texto = "-"
            elif coluna in formatos and abs(valor) < 1e-9:
                texto = "-"
            elif coluna in formatos:
                texto = formato_pt(valor, formatos[coluna])
            else:
                texto = str(valor)
            celulas.append(f"<td>{escape(texto)}</td>")
        linhas.append("<tr>" + "".join(celulas) + "</tr>")
    tabela = (f"<table class='{classe}'><thead><tr>" + cabecalho + "</tr></thead><tbody>"
              + "".join(linhas) + "</tbody></table>")
    if "detalhe" in classe:
        return "<div class='tabela-scroll'>" + tabela + "</div>"
    return tabela


if upload is not None:
    # O Streamlit encurta o nome no meio; mostra-se o nome numa linha, cortado no fim.
    # Cada caracter especial e codificado, para o nome nao poder alterar o CSS.
    nome_css = "".join(c if c.isascii() and c.isalnum() else f"\\{ord(c):x} " for c in upload.name)
    st.markdown(
        f"""<style>
          [data-testid="stFileChipName"] {{font-size: 0 !important; white-space: normal !important;}}
          [data-testid="stFileChipName"]::after {{
            content: "{nome_css}"; font-size: 16px; line-height: 20px; display: block;
            white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
          }}
        </style>""",
        unsafe_allow_html=True,
    )
    chave = (upload.name, upload.size, taxa_horaria)
    if st.session_state.get("chave") != chave:
        with st.spinner("A ler o PDF e a calcular..."):
            try:
                taxa = taxa_horaria if taxa_horaria > 0 else None
                cabecalho, periodos = motor.ler_pdf(BytesIO(upload.getvalue()))
                if not periodos and not any(str(v or "").strip() for v in cabecalho.values()):
                    raise ValueError("Nada foi extraido do PDF")
                detalhe = motor.criar_detalhe(periodos)
                resumo = motor.criar_resumo(detalhe, taxa)
                nome_base = motor.nome_base(cabecalho)
                excel = motor.excel_em_memoria(cabecalho, detalhe, resumo, taxa)
            except Exception:
                st.error("Não foi possível carregar o ficheiro.")
                st.stop()
        st.session_state.chave = chave
        st.session_state.dados = (cabecalho, periodos, detalhe, resumo, nome_base, excel, taxa)

    cabecalho, periodos, detalhe, resumo, nome_base, excel, taxa = st.session_state.dados

    col_nome, col_descarregar, col_total = st.columns([1.2, 0.8, 1])
    
    with col_nome:
        st.markdown(
            f'<div style="font-size:18px;font-weight:700;line-height:1.4;width:100%;box-sizing:border-box;overflow-wrap:break-word;">'
            f'{escape(str(cabecalho["cod"]))} · {escape(str(cabecalho["nome"]))}</div>'
            f'<div style="font-size:16px;line-height:1.5;width:100%;box-sizing:border-box;overflow-wrap:break-word;">'
            f'{escape(str(cabecalho["cat"]))} · C. Custo {escape(str(cabecalho["ccusto"]))}</div>'
            f'<div style="font-size:16px;line-height:1.5;width:100%;box-sizing:border-box;overflow-wrap:break-word;">'
            f'{escape(mes_extenso(cabecalho["mes"]))}</div>',
            unsafe_allow_html=True,
        )
    with col_total:
        st.metric("Total", formato_pt(resumo['Valor (€)'].sum(), "{:,.2f}€") if taxa else "-")
    with col_descarregar:
        pass

    st.subheader("Resumo")
    resumo_visivel = resumo[resumo["Horas"].abs() >= 1e-9]
    st.markdown(
        tabela_html(resumo_visivel, {
            "% da Taxa Horaria": "{:.2%}", "Horas": "{:,.2f}", "Valor (€)": "{:,.2f}€",
        }, "tabela resumo"),
        unsafe_allow_html=True,
    )

    with st.expander("Detalhe"):
        colunas = ["Dia", "Situacao", "Entrada", "Saida"] + motor.COLUNAS_PAGAMENTO + ["Observacoes"]
        mostrar = detalhe[colunas].copy()
        mostrar["Entrada"] = mostrar["Entrada"].map(hora_decimal_para_texto)
        mostrar["Saida"] = mostrar["Saida"].map(hora_decimal_para_texto)
        formatos = {c: "{:.2f}" for c in motor.COLUNAS_PAGAMENTO}
        st.markdown(tabela_html(mostrar, formatos, "tabela detalhe"), unsafe_allow_html=True)
