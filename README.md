# Cálculo de Trabalho Suplementar — App Web

Interface web para carregar uma *Folha de Trabalho Suplementar* (PDF), calcular as horas
pelos códigos de processamento e descarregar o Excel. Funciona em Windows, macOS e Linux
porque corre no browser.

## Ficheiros

- `app.py` — interface Streamlit
- `motor.py` — lógica extraída do caderno `gerar_excel_horas_v11.ipynb`
- `requirements.txt` — dependências
- `.streamlit/config.toml` — esconde a barra superior (Share/GitHub/Star/Edit)

## Correr localmente

```bash
pip install -r requirements.txt
streamlit run app.py
```

Abre-se automaticamente em `http://localhost:8501`.

## Como usar

1. Carrega **um único PDF** preenchado.
2. A taxa horária é **opcional** e está por omissão a **0,00**. Se a deixares a zero,
   os valores (€) ficam em branco no Excel.
3. Clica em **Gerar Excel**.
4. Vês o resumo, o detalhe por período e descarregas o `.xlsx`.

## Publicar na internet (Streamlit Community Cloud — gratuito)

1. Cria um repositório no GitHub com estes ficheiros.
2. Em <https://share.streamlit.io>, autoriza o GitHub e seleciona o repositório.
3. Indica `app.py` como ficheiro principal e faz *Deploy*.
4. Partilha o link gerado.

As atualizações fazem-se com `git push` (ou pelo upload de ficheiros no site do GitHub).

## Privacidade

Os PDFs carregados contêm nomes, códigos e taxas horárias. Ao usar uma app alojada,
esses dados passam pelo servidor. Se isso for uma preocupação, usa antes a versão
local (`streamlit run app.py`).
