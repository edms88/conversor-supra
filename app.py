"""Interface local do Conversor SUPRA."""
from hashlib import sha256

import pandas as pd
import streamlit as st

from conversor import InputError, Result, SUPRA_HEADERS, book_type, convert, execution_zip, sheets

st.set_page_config(page_title="Conversor SUPRA", page_icon="📄", layout="wide")
st.title("Conversor SUPRA")
st.write("Envie arquivos Excel ou CSV, confira os lançamentos e baixe as planilhas convertidas.")

files = st.file_uploader(
    "Arquivos de origem", type=["xlsx", "xls", "csv"], accept_multiple_files=True,
    help="A primeira linha de cada aba ou CSV deve conter os cabeçalhos.",
)
if not files:
    st.session_state.pop("lote", None)
    st.stop()

st.subheader("Configuração dos arquivos")
inputs = []
settings = []
separators = {"Automático": None, "Ponto e vírgula (;)": ";", "Vírgula (,)": ",",
              "Tabulação": "\t", "Barra vertical (|)": "|"}
for index, uploaded in enumerate(files, 1):
    content = uploaded.getvalue()
    identity = (uploaded.name, sha256(content).hexdigest())
    key = f"{index}-{identity[1]}"
    selection = None
    separator = None
    error = None
    with st.container(border=True):
        st.text(f"{index}. {uploaded.name}")
        try:
            options = sheets(uploaded.name, content)
        except InputError as exc:
            st.error(str(exc))
            error = str(exc)
        else:
            if options:
                selection = st.selectbox(f"Aba do arquivo {index}", options, key=f"sheet-{key}")
            elif book_type(uploaded.name) == ".csv":
                choice = st.selectbox(f"Separador do CSV {index}", list(separators), key=f"csv-{key}")
                separator = separators[choice]
            else:
                error = "Nenhuma aba disponível."
                st.error(error)
    settings.append((identity, selection, separator))
    inputs.append((uploaded.name, content, selection, separator, error))

signature = tuple(settings)
previous = st.session_state.get("lote")
if previous and previous[0] != signature:
    del st.session_state["lote"]

if st.button("Validar e converter", type="primary"):
    with st.spinner("Validando os arquivos e conferindo as exportações…"):
        results = [
            Result(name, sheet, erros=[error]) if error else convert(name, content, sheet, separator)
            for name, content, sheet, separator, error in inputs
        ]
        st.session_state["lote"] = (signature, results, execution_zip(results))

if "lote" not in st.session_state:
    st.stop()

_, results, archive = st.session_state["lote"]
converted = sum(result.arquivo_exportado is not None for result in results)
st.subheader("Conferência do lote")
valid_col, failed_col, row_col = st.columns(3)
valid_col.metric("Arquivos convertidos", converted)
failed_col.metric("Arquivos com erro", len(results) - converted)
row_col.metric("Lançamentos exportados", sum(len(r.linhas) for r in results if r.arquivo_exportado))

for index, result in enumerate(results, 1):
    status = "Verificado" if result.arquivo_exportado else "Com erro"
    with st.expander(f"{index}. {result.arquivo} · {status}", expanded=True):
        if result.aba:
            st.text(f"Aba: {result.aba}")
        for warning in result.avisos:
            st.warning(warning)
        if result.erros:
            st.error(f"{len(result.erros)} ocorrência(s). Arquivo bloqueado para exportação.")
            st.text("\n".join(result.erros[:30]))
            if len(result.erros) > 30:
                st.caption("O relatório no ZIP contém todas as ocorrências.")
        if result.totais:
            st.caption("Totais por coluna (R$)")
            for column, (header, total) in zip(st.columns(len(result.totais)), result.totais.items()):
                label = "—" if total is None else total.replace(".", ",")
                column.metric(header, label)
        if result.duplicados:
            st.caption("Grupos de linhas duplicadas na origem. Consulte a lista completa no relatório.")
            st.text("\n".join(", ".join(map(str, lines)) for lines in result.duplicados[:15]))
        if result.linhas:
            st.caption(f"Prévia de até 50 linhas · {len(result.linhas)} lançamento(s) na origem")
            preview = pd.DataFrame(
                [["" if value is None else str(value) for value in row] for row in result.linhas[:50]],
                columns=SUPRA_HEADERS,
                index=result.originais[:50],
            )
            preview.index.name = "Linha de origem"
            st.dataframe(preview, width="stretch")

st.download_button(
    "Baixar ZIP com os convertidos e o relatório" if converted else "Baixar ZIP com o relatório",
    data=archive, file_name="resultado_supra.zip", mime="application/zip", on_click="ignore",
)
