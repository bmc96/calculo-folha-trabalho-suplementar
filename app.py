"""App web para gerar o Excel de trabalho suplementar a partir de um PDF.

Versao simplificada: sem st.stop() e com resultados em session_state,
para evitar reruns desnecessarios no Streamlit Cloud.
"""

from html import escape
from io import BytesIO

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
      .stActionButton {visibility: hidden;}

      /* Upload: botao a esquerda, texto a sua direita, ambos centrados verticalmente */
      [data-testid="stFileUploaderDropzone"] {
        min-height: 90px !important; padding: 4px 12px !important;
        align-items: center !important;
      }
      /* Taxa: caixa cinzenta identica a do upload, com botoes + / - */
      [data-testid="stNumberInputContainer"] {
        height: 90px !important; display: flex !important; align-items: center !important;
      }
      [data-testid="stNumberInputField"] {
        height: 86px !important; min-height: 0 !important; line-height: 86px !important;
        margin: 0 !important; padding: 0 8px !important;
        font-size: 26px !important; text-align: center !important;
      }
      [data-testid="stNumberInputStepDown"],
      [data-testid="stNumberInputStepUp"] {
        display: flex !important; align-items: center !important; justify-content: center !important;
        height: 86px !important;
      }

      /* Rotulos e botao com o mesmo tamanho, um pouco abaixo do nome */
      [data-testid="stWidgetLabel"] p,
      [data-testid="stMetricLabel"] p {font-size: 22px !important; font-weight: 600 !important;}
      [data-testid="stDownloadButton"] button,
      [data-testid="stDownloadButton"] button * {font-size: 22px !important; font-weight: 600 !important;}
      [data-testid="stDownloadButton"] button {min-height: 84px !important;}
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("Cálculo de Trabalho Suplementar")
st.caption("Carrega a folha preenchada (PDF) e descarrega o Excel.")

# wrap=True (por omissao) faz as colunas passarem para a linha de baixo no telemovel.
col_pdf, col_espaco, col_taxa = st.columns([1, 1, 1])

with col_pdf:
    upload = st.file_uploader(
        "Folha de trabalho suplementar (PDF)",
        type=["pdf"],
        accept_multiple_files=False,
    )

with col_espaco:
    pass

with col_taxa:
    taxa_horaria = st.number_input(
        "Taxa horária (€) — opcional",
        min_value=0.0,
        max_value=1000.0,
        value=0.0,
        step=0.01,
        format="%.2f",
        help="Se deixares a 0,00, os valores (€) ficam em branco no Excel.",
    )


def hora_decimal_para_texto(valor):
    horas = int(valor)
    minutos = int(round((valor - horas) * 60))
    return f"{horas:02d}:{minutos:02d}"


if upload is None:
    st.info("Carrega um PDF para começar.")
else:
    chave = (upload.name, upload.size, taxa_horaria)
    if st.session_state.get("chave") != chave:
        with st.spinner("A ler o PDF e a calcular..."):
            try:
                taxa = taxa_horaria if taxa_horaria > 0 else None
                cabecalho, periodos = motor.ler_pdf(BytesIO(upload.getvalue()))
                detalhe = motor.criar_detalhe(periodos)
                resumo = motor.criar_resumo(detalhe, taxa)
                nome_base = motor.nome_base(cabecalho)
                excel = motor.excel_em_memoria(cabecalho, detalhe, resumo, taxa)
            except Exception as erro:
                st.error(f"Não foi possível processar o PDF: {erro}")
                st.exception(erro)
                st.stop()
        st.session_state.chave = chave
        st.session_state.dados = (cabecalho, periodos, detalhe, resumo, nome_base, excel, taxa)

    cabecalho, periodos, detalhe, resumo, nome_base, excel, taxa = st.session_state.dados

    col_nome, col_total, col_descarregar = st.columns([1.2, 0.8, 1])
    with col_nome:
        st.markdown(
            f'<div style="font-size:26px;font-weight:700;line-height:1.25;width:100%;box-sizing:border-box;'
            f'overflow-wrap:break-word;">'
            f'{escape(str(cabecalho["nome"]))}</div>'
            f'<div style="font-size:20px;line-height:1.5;width:100%;box-sizing:border-box;'
            f'overflow-wrap:break-word;">'
            f'Cód. {escape(str(cabecalho["cod"]))} · C. Custo {escape(str(cabecalho["ccusto"]))} · '
            f'{escape(str(cabecalho["cat"]))}</div>'
            f'<div style="font-size:18px;line-height:1.5;width:100%;box-sizing:border-box;">'
            f'Mês {escape(str(cabecalho["mes"]))}</div>',
            unsafe_allow_html=True,
        )
    with col_total:
        st.metric("Total", f"{resumo['Valor (€)'].sum():,.2f} €" if taxa else "—")
    with col_descarregar:
        st.download_button(
            "Descarregar Excel",
            data=excel.getvalue(),
            file_name=f"{nome_base}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
        )

    st.subheader("Resumo")
    resumo_visivel = resumo[resumo["Horas"].abs() >= 1e-9]
    st.dataframe(
        resumo_visivel.style.format(
            {"% da Taxa Horaria": "{:.2%}", "Horas": "{:.3f}", "Valor (€)": "{:.2f} €"},
            na_rep="—",
        ),
        hide_index=True,
        width="stretch",
    )

    with st.expander("Detalhe por período"):
        colunas = (["Dia", "Situacao", "Entrada", "Saida", "Continuacao DN N"] +
                   ["Horas total", "Horas diurnas", "Horas noturnas"] + motor.COLUNAS_PAGAMENTO)
        mostrar = detalhe[colunas].copy()
        mostrar["Entrada"] = mostrar["Entrada"].map(hora_decimal_para_texto)
        mostrar["Saida"] = mostrar["Saida"].map(hora_decimal_para_texto)
        formatos = {c: "{:.3f}" for c in
                    ["Horas total", "Horas diurnas", "Horas noturnas"] + motor.COLUNAS_PAGAMENTO}
        st.dataframe(mostrar.style.format(formatos), hide_index=True, width="stretch")
