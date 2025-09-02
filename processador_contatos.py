import pandas as pd
import unicodedata
import os
import re
import streamlit as st
from io import BytesIO
import plotly.express as px  # Biblioteca para gráficos interativos

# ---------------- utilidades ----------------
def normalize(txt: str) -> str:
    if txt is None:
        return ""
    txt = str(txt).strip().lower()
    txt = unicodedata.normalize("NFKD", txt).encode("ascii", "ignore").decode("ascii")
    return "".join(ch if ch.isalnum() or ch.isspace() else " " for ch in txt)

def find_header_row(df_nohdr: pd.DataFrame) -> int:
    targets = {
        "nome": {"nome", "customer name", "name", "cliente", "razao social", "razaosocial"},
        "telefone": {"telefone", "phone", "celular", "mobile", "tel"},
        "email": {"email", "e mail", "e-mail", "mail"},
        "departamento": {"departamento", "setor", "area", "department", "depto"},
    }
    best_idx, best_hits = None, -1
    for i, row in df_nohdr.iterrows():
        cells = [normalize(c) for c in row if pd.notna(c) and str(c).strip()]
        if not cells:
            continue
        row_texts = set(cells)
        row_texts.update(word for cell in cells for word in cell.split())
        hits = sum(any(syn in row_texts for syns in targets.values()) for syns in targets.values())
        if hits > best_hits:
            best_hits, best_idx = hits, i
            if best_hits == 4:
                break
    if best_idx is None or best_hits <= 1:
        raise ValueError("Não foi possível detectar a linha de cabeçalho automaticamente.")
    return best_idx

def choose_column(columns, synonyms):
    cols_norm = {normalize(col): col for col in columns}
    for syn in synonyms:
        syn_norm = normalize(syn)
        if syn_norm in cols_norm:
            return cols_norm[syn_norm]
    candidates = [col for col in columns if any(normalize(syn) in normalize(col) for syn in synonyms)]
    if candidates:
        return sorted(candidates, key=lambda c: len(str(c)))[0]
    return None

def sanitize_filename(name: str) -> str:
    name = re.sub(r'[\\/*?:"<>|]', "_", name)
    name = name.strip().strip(".")
    return name or "contatos"

def to_excel_download(df):
    output = BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False)
    return output.getvalue()

# ---------------- Interface Streamlit ----------------
st.title("📊 Processador Avançado de Contatos – com Gráficos")

uploaded_file = st.file_uploader("📂 Envie sua planilha Excel", type=["xlsx", "xls"])

if uploaded_file:
    try:
        xls = pd.ExcelFile(uploaded_file)
        abas_tier = [a for a in xls.sheet_names if a.lower().startswith("tier")]

        if not abas_tier:
            st.error("Nenhuma aba começando com 'tier' foi encontrada.")
            st.stop()

        aba_escolhida = st.selectbox("Selecione a aba:", abas_tier)

        df_preview = pd.read_excel(uploaded_file, sheet_name=aba_escolhida, header=None)
        linha_cabecalho = find_header_row(df_preview)
        df = pd.read_excel(uploaded_file, sheet_name=aba_escolhida, header=linha_cabecalho)

        alvos = {
            "Nome": ["Nome", "Customer Name", "Name", "Cliente", "Razão Social", "Razao Social"],
            "Telefone": ["Telefone", "Phone", "Celular", "Mobile", "Tel"],
            "E-mail": ["E-mail", "Email", "Mail"],
            "Departamento": ["Departamento", "Setor", "Área", "Area", "Department", "Depto"],
        }

        mapeadas = {}
        for label_final, synonyms in alvos.items():
            col = choose_column(df.columns, synonyms)
            if col:
                mapeadas[label_final] = col

        ordem = ["Nome", "Telefone", "E-mail", "Departamento"]
        faltantes = [lbl for lbl in ordem if lbl not in mapeadas]
        if faltantes:
            st.warning("Colunas não encontradas: " + ", ".join(faltantes))

        selecionadas_orig = [mapeadas[lbl] for lbl in ordem if lbl in mapeadas]
        if not selecionadas_orig:
            st.error("Nenhuma das colunas desejadas foi encontrada.")
            st.stop()

        df_out = df[selecionadas_orig].copy()
        rename_map = {mapeadas[lbl]: lbl for lbl in mapeadas}
        df_out = df_out.rename(columns=rename_map)
        df_out = df_out[[c for c in ordem if c in df_out.columns]]
        df_out = df_out.dropna(how="all", subset=df_out.columns)

        if "Telefone" in df_out.columns:
            df_out["Telefone"] = (
                df_out["Telefone"]
                .astype(str)
                .str.replace(r"\.0$", "", regex=True)
                .str.strip()
            )

        # 🔍 FILTROS AVANÇADOS
        st.subheader("🔍 Filtros")
        for col in df_out.columns:
            if df_out[col].dtype == "object" and col != "Departamento":
                valor = st.text_input(f"Filtrar por {col} (contém):")
                if valor:
                    df_out = df_out[df_out[col].str.contains(valor, case=False, na=False)]

        if "Departamento" in df_out.columns:
            departamentos = sorted(df_out["Departamento"].dropna().unique())
            sel_depto = st.multiselect("Filtrar por Departamento:", departamentos)
            if sel_depto:
                df_out = df_out[df_out["Departamento"].isin(sel_depto)]

        # 📈 ESTATÍSTICAS
        st.subheader("📊 Estatísticas")
        st.metric("Total de contatos", len(df_out))
        if "Departamento" in df_out.columns:
            st.write("Contatos por departamento:")
            contagem_depto = df_out["Departamento"].value_counts().reset_index()
            contagem_depto.columns = ["Departamento", "Quantidade"]
            st.dataframe(contagem_depto)

            # 📊 Gráfico de barras interativo
            fig_bar = px.bar(contagem_depto, x="Departamento", y="Quantidade",
                             title="Distribuição de Contatos por Departamento",
                             text="Quantidade", color="Departamento")
            st.plotly_chart(fig_bar, use_container_width=True)

            # 📊 Gráfico de pizza
            fig_pie = px.pie(contagem_depto, names="Departamento", values="Quantidade",
                             title="Proporção de Contatos por Departamento",
                             hole=0.3)
            st.plotly_chart(fig_pie, use_container_width=True)

        # 📋 RESULTADO
        st.subheader("📋 Contatos")
        st.dataframe(df_out)

        # 📥 DOWNLOAD
        excel_data = to_excel_download(df_out)
        st.download_button(
            label="💾 Baixar Excel Processado",
            data=excel_data,
            file_name=sanitize_filename(f"contatos_{aba_escolhida}.xlsx"),
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        st.error(f"Erro ao processar o arquivo: {e}")
else:
    st.info("Envie um arquivo Excel para começar.")