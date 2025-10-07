# app.py
import streamlit as st
import pandas as pd
import unicodedata
from io import BytesIO
from openpyxl import load_workbook
import plotly.express as px
from collections import Counter
from datetime import datetime

# ========== CONFIGURAÇÃO INICIAL ==========
st.set_page_config(page_title="Lothus Cargo - Dashboard", layout="wide", page_icon="📊")

# 🔸 Cabeçalho visual (adiciona o logo e o título bonito)
st.markdown("""
<div style='display:flex;align-items:center;gap:10px;margin-bottom:20px;'>
  <img src='https://media.glassdoor.com/sql/2745154/lothus-cargo-squarelogo-1640008805941.png' width='45'/>
  <h1 style='margin:0;color:#ff9800;'>Lothus Cargo Dashboard</h1>
</div>
""", unsafe_allow_html=True)

st.markdown("""
    <style>
    /* ======== LAYOUT GERAL ======== */
    [data-testid="stAppViewContainer"] {
        background: linear-gradient(135deg, #f9fafb 0%, #eef2f3 100%);
        color: #222;
        font-family: "Inter", "Segoe UI", sans-serif;
    }

    .block-container {
        padding: 2.5rem 3.5rem 3.5rem 3.5rem !important;
    }

    [data-testid="stSidebar"] {
        background: #fff !important;
        border-right: 1px solid #e5e7eb !important;
        box-shadow: 2px 0 8px rgba(0,0,0,0.05);
    }

    /* ======== TÍTULOS ======== */
    h1 {
        color: #ff9800 !important;
        font-weight: 900;
        font-size: 2.2rem !important;
        letter-spacing: -0.5px;
    }

    h2, h3 {
        color: #333 !important;
        font-weight: 700 !important;
        border-left: 5px solid #ff9800;
        padding-left: 10px;
    }

    /* ======== INPUTS ======== */
    .stSelectbox, .stTextInput, [data-testid="stFileUploader"] {
        border-radius: 10px !important;
        border: 1px solid #ddd !important;
        background-color: #fff !important;
        transition: all 0.2s ease-in-out;
    }
    .stSelectbox:hover, .stTextInput:hover {
        border-color: #ff9800 !important;
        box-shadow: 0 0 4px rgba(255,153,0,0.2);
    }

    /* ======== BOTÕES ======== */
    div.stButton > button:first-child {
        background: linear-gradient(90deg, #ff9800, #ffc266);
        color: white;
        font-weight: 700;
        border: none;
        border-radius: 8px;
        transition: all 0.25s ease;
        padding: 0.6rem 1.2rem;
    }
    div.stButton > button:first-child:hover {
        transform: translateY(-2px);
        box-shadow: 0 4px 10px rgba(255,153,0,0.4);
    }

    .stDataFrame td, .stTable td {
    border-color: #eee !important;
}
            
/* ======== TABELAS ======== */
.stDataFrame, .stTable {
    border-radius: 12px !important;
    overflow: hidden;
    background: white !important;
    color: #111 !important;  /* <<< adiciona texto preto */
    box-shadow: 0 4px 12px rgba(0,0,0,0.05);
}

/* Força o texto das células e cabeçalhos a ficarem pretos */
.stDataFrame [class*="cell"],
.stTable td, .stTable th {
    color: #111 !important;
    font-weight: 500;
}

    /* ======== MÉTRICAS ======== */
    [data-testid="stMetricValue"] {
        color: #ff9800 !important;
        font-weight: 800 !important;
        font-size: 1.7rem !important;
    }
    [data-testid="stMetricLabel"] {
        color: #666 !important;
        font-weight: 500;
    }

    /* ======== GRÁFICOS ======== */
    .plotly {
        background-color: #fff !important;
        border-radius: 14px !important;
        box-shadow: 0 4px 10px rgba(0,0,0,0.08);
        padding: 15px;
    }

    /* ======== SEÇÕES (CARDS) ======== */
    section[data-testid="stHorizontalBlock"] {
        background: #ffffff;
        border-radius: 16px;
        padding: 25px 30px;
        box-shadow: 0 6px 18px rgba(0,0,0,0.05);
        border: 1px solid #eee;
        margin-bottom: 35px;
    }

    /* ======== RODAPÉ ======== */
    footer {visibility: hidden;}
    .custom-footer {
        text-align: center;
        color: #999;
        font-size: 0.9rem;
        padding-top: 15px;
        margin-top: 30px;
    }
    </style>
""", unsafe_allow_html=True)

# ========== FUNÇÕES ==========
def normalize_text(s):
    if s is None:
        return ""
    s = str(s)
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = s.lower().strip().replace(" ", "_").replace("-", "_")
    return s

def safe_parse_date(x):
    try:
        return pd.to_datetime(x, dayfirst=True)
    except:
        return pd.NaT

def normalize_status(s):
    if isinstance(s, pd.Series):
        s = s.iloc[0] if not s.empty else ""
    if pd.isna(s) or str(s).strip() == "":
        return "Outro"
    s = str(s).strip().lower()
    if any(k in s for k in ["aprov", "aprovada", "approved"]):
        return "Aprovada"
    if any(k in s for k in ["reprov", "reprovada", "reprovado", "rejected"]):
        return "Reprovada"
    if any(k in s for k in ["segunda", "segundo"]):
        return "Segunda Opção"
    if any(k in s for k in ["estudo", "study"]):
        return "Estudo"
    if any(k in s for k in ["cancel", "cancelada"]):
        return "Cancelada"
    return s.capitalize()

# ========== INTERFACE ==========
uploaded = st.file_uploader("📤 Faça upload do arquivo Excel", type=["xlsx"])
if not uploaded:
    st.info("Envie o arquivo Excel (.xlsx) para começar a análise.")
    st.stop()

with st.spinner("🔍 Processando planilha e analisando dados..."):
    wb = load_workbook(uploaded, data_only=True)
    sheets = wb.sheetnames
    sheet = st.selectbox("📑 Escolha a planilha", sheets)

    ws = wb[sheet]
    header_row = list(ws.iter_rows(min_row=1, max_row=1))[0]
    detected_cols = [(cell.column, cell.value, normalize_text(cell.value)) for cell in header_row]

    st.success(f"✅ {len(detected_cols)} colunas detectadas com sucesso.")
    st.caption(", ".join([c[1] for c in detected_cols if c[1]]))


# Localiza colunas Cliente e Status
cliente_col_idx = None
status_col_idx = None
for col_idx, col_name, col_norm in detected_cols:
    if "cliente" in col_norm:
        cliente_col_idx = col_idx
    if "status" in col_norm or "situacao" in col_norm:
        status_col_idx = col_idx

if cliente_col_idx is None:
    st.error("Não localizei a coluna 'Cliente'. Verifique o Excel.")
    st.stop()
if status_col_idx is None:
    st.error("Não localizei a coluna 'Status'. Verifique o Excel.")
    st.stop()

# Detecta cores das células da coluna Cliente
color_by_row = {}
for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
    cell = row[cliente_col_idx - 1]
    sc = getattr(cell.fill, "start_color", None)
    rgb = None
    if sc is not None:
        rgb = getattr(sc, "rgb", None)
        if rgb:
            rgb = str(rgb).lower()
            if len(rgb) == 8 and rgb.startswith("ff"):
                rgb = rgb[2:]
            if rgb in ("00000000", "000000"):
                rgb = None
    color_by_row[cell.row - 2] = rgb  # índice 0-based

colors = Counter(color_by_row.values())

mapping_ui = {}
default_choices = ["Casa", "Novo", "Routing", "Outro", "Ignorar"]

# --- Mapeamento fixo de cores ---
FIXED_COLOR_MAP = {
    "92d050": "Casa",      # Verde
    "00b0f0": "Routing",   # Azul
    "ffff00": "Novo",      # Amarelo
    None: "Outro",         # Sem cor
    "": "Outro",
    "000000": "Outro"
}

# Exibição ordenada conforme regra fixa
ORDERED_COLORS = ["92d050", None, "00b0f0", "ffff00"]

st.subheader("🎨 Cores Coluna Cliente")
mapping_ui = {}

cols = st.columns(len(ORDERED_COLORS))
for i, color_hex in enumerate(ORDERED_COLORS):
    count = sum(1 for v in color_by_row.values() if v == color_hex)
    label = color_hex if color_hex else "sem_cor"
    hex_display = ("#" + color_hex[-6:]) if color_hex else "#ffffff"
    tipo = FIXED_COLOR_MAP.get(color_hex, "Outro")
    with cols[i]:
        st.markdown(f"<div style='padding:6px;border-radius:6px;background:{hex_display};text-align:center'>{label}<br/>{count} linhas</div>", unsafe_allow_html=True)
        mapping_ui[color_hex] = st.selectbox(
            f"Mapear '{label}' →", 
            options=["Casa", "Novo", "Routing", "Outro", "Ignorar"],
            index=["Casa", "Novo", "Routing", "Outro", "Ignorar"].index(tipo),
            key=f"map_{i}"
        )


# ---------------- Leitura do Excel em pandas ---------------- #
uploaded.seek(0)
df = pd.read_excel(uploaded, sheet_name=sheet, engine="openpyxl")

# 🔧 Corrige possíveis índices duplicados
df = df.reset_index(drop=True).copy()
df.index = pd.RangeIndex(len(df))

# --- Dicionário de equivalências flexível --- #
aliases = {
    "codigo": ["codigo", "cod", "número", "numero", "cotacao", "cotação"],
    "data_criacao": ["data", "data_criacao", "data criação", "data da criação", "criação", "criação da cotação", "data cotação"],
    "validade": ["validade", "data_validade"],
    "status": ["status", "situação", "situacao"],
    "nome_cliente": ["cliente", "nome_cliente", "cliente_nome"],
    "vendedor": ["vendedor"],
    "inside_sales": ["inside_sales", "inside sales", "inside", "responsável", "responsavel"],
    "modal": ["modal", "modalidade"],
    "assunto": ["assunto", "observação", "descricao", "descrição"],
    "origem": ["origem"],
    "destino": ["destino"],
    "incoterm": ["incoterm"]
}

# Normaliza nomes das colunas
orig_cols = df.columns.tolist()
col_rename = {}
for orig in orig_cols:
    n = normalize_text(orig)
    for std, alist in aliases.items():
        if n in [normalize_text(a) for a in alist]:
            col_rename[orig] = std
            break
df = df.rename(columns=col_rename)

# --- Verifica colunas obrigatórias --- #
required = ["codigo", "data_criacao", "validade", "status", "nome_cliente", "inside_sales"]
normalized_cols = [normalize_text(c) for c in df.columns]
missing = [r for r in required if r not in normalized_cols]

if missing:
    st.error(f"A planilha está faltando as colunas obrigatórias: {missing}. Corrija o Excel antes de prosseguir.")
    st.stop()

# Aplica mapeamento de cores para tipo de cliente
def map_color_to_tipo(idx):
    col = color_by_row.get(idx)
    mapped = mapping_ui.get(col)
    if mapped in ["Ignorar", None]:
        return None
    return mapped

df["cliente_tipo"] = [map_color_to_tipo(i) for i in range(len(df))]

# Normaliza status e datas
df["data_criacao"] = df["data_criacao"].apply(safe_parse_date)
df["validade"] = df["validade"].apply(safe_parse_date)
df["status_norm"] = df["status"].astype(str).apply(lambda x: normalize_status(x))

# Nova coluna: para_negocio
df["para_negocio"] = df["cliente_tipo"].isin(["Casa", "Novo", "Routing"])

if st.session_state.get("debug", False):
    st.dataframe(df.head(40))

# ---------------- Cotações — Resumo por Status ---------------- #
st.subheader("📊 Cotações — Resumo por Status")
status_counts = df["status_norm"].value_counts(dropna=False).reset_index()
status_counts.columns = ["status", "qtd"]
st.table(status_counts)
fig_status = px.bar(status_counts, x="status", y="qtd", title="Distribuição de Cotações por Status")
st.plotly_chart(fig_status, use_container_width=True)

# ---------------- Cotações Para Negócio ---------------- #
st.subheader("💼 Cotações Para Negócio")
total_para_negocio = int(df["para_negocio"].sum())
st.metric("Filtradas para Negócio", total_para_negocio)

cliente_para = df[df["para_negocio"]]
cliente_counts = cliente_para["cliente_tipo"].value_counts().reset_index()
cliente_counts.columns = ["cliente_tipo", "qtd"]
st.table(cliente_counts)
fig_cliente = px.pie(cliente_counts, names="cliente_tipo", values="qtd", title="Proporção por Tipo de Cliente")
st.plotly_chart(fig_cliente, use_container_width=True)

# ---------------- Performance Inside Sales ---------------- #
st.subheader("📈 Performance Inside Sales")
df["inside_sales"] = df["inside_sales"].fillna("SemNome")
total_per_inside = df.groupby("inside_sales").size().reset_index(name="total_cotacoes")
para_negocio_per_inside = df[df["para_negocio"]].groupby("inside_sales").size().reset_index(name="para_negocio")
aprov_per_inside = df[df["status_norm"] == "Aprovada"].groupby("inside_sales").size().reset_index(name="aprovadas")

perf = total_per_inside.merge(para_negocio_per_inside, on="inside_sales", how="left").merge(aprov_per_inside, on="inside_sales", how="left").fillna(0)
perf["para_negocio"] = perf["para_negocio"].astype(int)
perf["aprovadas"] = perf["aprovadas"].astype(int)
perf["pct_aprovadas"] = perf.apply(lambda r: (r["aprovadas"] / r["para_negocio"] * 100) if r["para_negocio"] > 0 else 0, axis=1)
st.dataframe(perf.sort_values("pct_aprovadas", ascending=False))
fig_perf = px.bar(perf.sort_values("pct_aprovadas", ascending=False), x="inside_sales", y="pct_aprovadas", title="% Aprovadas por Inside Sales", labels={"pct_aprovadas": "% Aprovadas"})
st.plotly_chart(fig_perf, use_container_width=True)

# ---------------- Performance Geral ---------------- #
st.subheader("🏆 Performance Geral - Análise Entre Aprovadas")
aprovados = df[df["status_norm"] == "Aprovada"]
aprov_counts = aprovados["cliente_tipo"].value_counts().reset_index()
aprov_counts.columns = ["cliente_tipo", "aprovadas"]
total_aprovadas = int(aprovados.shape[0])
st.metric("Soma total de aprovadas", total_aprovadas)
if total_aprovadas > 0:
    aprov_counts["pct"] = (aprov_counts["aprovadas"] / total_aprovadas) * 100
    st.dataframe(aprov_counts)
    fig_aprov = px.pie(aprov_counts, names="cliente_tipo", values="aprovadas", title="Distribuição de Aprovadas por Tipo de Cliente")
    st.plotly_chart(fig_aprov, use_container_width=True)

# ---------------- Exportação ---------------- #
st.subheader("📤 Exportar Resultado")
csv = df.to_csv(index=False).encode("utf-8")
st.download_button("Baixar CSV completo", data=csv, file_name="relatorio_completo.csv", mime="text/csv")
