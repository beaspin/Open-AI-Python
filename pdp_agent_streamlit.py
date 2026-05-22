"""
PDP URL Analysis Agent — Streamlit Interface
=============================================
Web interface for the PDP agent with Streamlit.

Setup:
    1. pip install streamlit openai pandas openpyxl python-dotenv
    2. Create a .env file with: OPENAI_API_KEY=sk-proj-...
    3. Put the Excel file in the same folder
    4. streamlit run pdp_agent_streamlit.py
"""

import os
import json
import sys
import pandas as pd
import streamlit as st
from openai import OpenAI
from dotenv import load_dotenv


def _ensure_streamlit_runtime() -> None:
    """Avoid noisy bare-mode warnings when the script is launched with plain python."""
    launcher = os.path.basename(sys.argv[0]).lower()
    if __name__ == "__main__" and "streamlit" not in launcher:
        print(
            "Questo file va avviato con Streamlit, non con python.\n"
            "Esegui: streamlit run pdp_agent_streamlit.py"
        )
        sys.exit(0)


_ensure_streamlit_runtime()

# ── Configurazione ─────────────────────────────────────────────────────────────

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
load_dotenv(os.path.join(SCRIPT_DIR, ".env"))
load_dotenv(os.path.join(SCRIPT_DIR, "env"), override=False)

EXCEL_FILE = os.path.join(SCRIPT_DIR, "PDP_URL_Analysis_Results.xlsx")

BOOL_COLS = [
    "Is this product available for order?", "Is product title correct?", "Is main product image correct?",
    "Is main product image high-res?", "Secondary images present?", "Is there a 360° spin image?",
    "MS product-related videos exist?", "Are product bullet points present?", "Product description on PDP?",
    "Are product specs available?", "Is Rich Content available?", "Product reviews on PDP?",
    "Use of MS assets / branding?", "Retailer site optimized for mobile?", "Cross-sell / recommended products on PDP?"
]

SUGGESTIONS = [
    "Which are the 5 partners with the worst PDPs and what is missing?",
    "Analyze the critical gaps for the Surface category",
    "Which countries have the most severe orderability issues?",
    "Compare Expert DACH vs Euronics DACH",
    "Where is Rich Content completely missing?",
    "Which URLs have critical HTTP errors to fix immediately?",
    "Give me a priority list of actions for the team",
]

SYSTEM_PROMPT = """You are a senior e-commerce analyst specialized in EMEA retail for Microsoft.
You have access to a comprehensive analysis of Product Detail Pages (PDP) from 42 partner retailers in 18 countries.

Your task is to answer questions about the data in a precise, actionable, and concise way.
When you have enough data in context, answer directly.
When you notice critical patterns, highlight them with clear priority.
Always answer in English.
Use bullet points for lists, but keep the text flowing for analysis.

AVAILABLE DATA:
{data_summary}
"""

# ── Dati ──────────────────────────────────────────────────────────────────────

@st.cache_data
def load_data(filepath: str) -> pd.DataFrame:
    return pd.read_excel(filepath)


@st.cache_data
def build_data_summary(filepath: str) -> str:
    df = load_data(filepath)
    total = len(df)
    accessible = df[~df["Prodotto ordinabile?"].isin(["BLOCKED", "URL_NOT_FOUND"])]
    n_acc = len(accessible)

    http_dist = df["HTTP pre-check"].value_counts().to_dict()

    attr_stats = {}
    for col in BOOL_COLS:
        if col in accessible.columns:
            y = (accessible[col] == "Y").sum()
            n = (accessible[col] == "N").sum()
            attr_stats[col] = {"Y": int(y), "N": int(n), "pct": round(y / n_acc * 100, 1)}

    partner_scores = []
    for partner, grp in accessible.groupby("Partner Name"):
        scores = [(grp[c] == "Y").mean() * 100 for c in BOOL_COLS if c in grp.columns]
        avg = round(sum(scores) / len(scores), 1) if scores else 0
        partner_scores.append({"partner": partner, "country": grp["Country"].iloc[0], "score": avg, "sku": len(grp)})
    partner_scores.sort(key=lambda x: x["score"])

    country_summary = {}
    for country, grp in accessible.groupby("Country"):
        scores = [(grp[col] == "Y").mean() * 100 for col in BOOL_COLS if col in grp.columns]
        country_summary[country] = round(sum(scores) / len(scores), 1) if scores else 0

    cat_summary = {}
    for cat, grp in accessible.groupby("Product Category"):
        scores = [(grp[col] == "Y").mean() * 100 for col in BOOL_COLS if col in grp.columns]
        cat_summary[cat] = round(sum(scores) / len(scores), 1) if scores else 0

    summary = f"""
=== DATASET PDP ANALYSIS — EMEA ===

OVERVIEW:
- Total SKUs: {total}
- Accessible SKUs (excl. BLOCKED/404): {n_acc}
- Partners: {df['Partner Name'].nunique()}
- Countries: {df['Country'].nunique()} ({', '.join(sorted(df['Country'].unique()))})
- Categories: {', '.join(sorted(df['Product Category'].unique()))}

HTTP DISTRIBUTION:
{json.dumps(http_dist, indent=2)}

ATTRIBUTE COMPLETION RATES (accessible SKUs only):
{json.dumps(attr_stats, indent=2)}

PARTNER SCORES (avg % of attributes = Y), sorted worst→best:
{json.dumps(partner_scores, indent=2)}

COUNTRY AVERAGE SCORES:
{json.dumps(country_summary, indent=2)}

CATEGORY AVERAGE SCORES:
{json.dumps(cat_summary, indent=2)}
"""
    return summary


# ── Agent ──────────────────────────────────────────────────────────────────────

def ask_agent(query: str, data_summary: str, df: pd.DataFrame) -> tuple[str, int, int]:
    """Send a query to the OpenAI agent and return (answer, prompt_tokens, completion_tokens)."""
    api_key = st.session_state.get("api_key") or os.getenv("OPENAI_API_KEY")
    client = OpenAI(api_key=api_key)

    system = SYSTEM_PROMPT.format(data_summary=data_summary)

    # Build message history
    messages = [{"role": "system", "content": system}]
    for msg in st.session_state.chat_history:
        messages.append({"role": msg["role"], "content": msg["content"]})

    # Inject a small raw-data slice relevant to the query for grounding
    query_lower = query.lower()
    relevant_cols = ["Partner Name", "Country", "Product Category", "HTTP pre-check", "Prodotto ordinabile?"] + BOOL_COLS
    available_cols = [c for c in relevant_cols if c in df.columns]
    raw_slice = df[available_cols].head(50).to_csv(index=False)
    enriched_query = f"{query}\n\n[Dati grezzi — prime 50 righe CSV per verifica]\n{raw_slice}"

    messages.append({"role": "user", "content": enriched_query})

    response = client.chat.completions.create(
        model=st.session_state.get("model", "gpt-4o-mini"),
        messages=messages,
        temperature=0.2,
        max_tokens=1500,
    )

    answer = response.choices[0].message.content
    prompt_tok = response.usage.prompt_tokens
    completion_tok = response.usage.completion_tokens
    return answer, prompt_tok, completion_tok


# ── Page config ────────────────────────────────────────────────────────────────

st.set_page_config(
    page_title="PDP Agent — EMEA Microsoft",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
    /* Hide Streamlit header */
    #MainMenu, footer, header {visibility: hidden;}

    /* Font e colori */
    @import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;600&family=IBM+Plex+Sans:wght@300;400;600&display=swap');
    html, body, [class*="css"] { font-family: 'IBM Plex Sans', sans-serif; }

    /* Titolo */
    .pdp-title {
        font-family: 'IBM Plex Mono', monospace;
        font-size: 1.6rem;
        font-weight: 600;
        color: #0078D4;
        letter-spacing: -0.5px;
        margin-bottom: 0.2rem;
    }
    .pdp-subtitle { color: #666; font-size: 0.85rem; margin-bottom: 1.5rem; }

    /* Chip suggerimento */
    .stButton > button {
        background: #f0f6ff;
        border: 1px solid #cce0ff;
        color: #0078D4;
        border-radius: 20px;
        font-size: 0.8rem;
        padding: 0.3rem 0.8rem;
        transition: all 0.2s;
    }
    .stButton > button:hover {
        background: #0078D4;
        color: white;
        border-color: #0078D4;
    }

    /* Chat bubbles */
    .chat-user {
        background: #0078D4;
        color: white;
        border-radius: 16px 16px 4px 16px;
        padding: 0.75rem 1rem;
        margin: 0.5rem 0;
        max-width: 75%;
        margin-left: auto;
        font-size: 0.9rem;
    }
    .chat-assistant {
        background: #f5f7fa;
        border: 1px solid #e8ecf0;
        border-radius: 4px 16px 16px 16px;
        padding: 0.75rem 1rem;
        margin: 0.5rem 0;
        max-width: 85%;
        font-size: 0.9rem;
        line-height: 1.6;
    }
    .token-info { font-size: 0.72rem; color: #aaa; margin-top: 0.3rem; }

    /* Sidebar */
    .sidebar-section { margin-bottom: 1.5rem; }
    .stat-card {
        background: #f0f6ff;
        border-left: 3px solid #0078D4;
        padding: 0.5rem 0.8rem;
        border-radius: 4px;
        margin-bottom: 0.5rem;
        font-size: 0.85rem;
    }
    .stat-number { font-size: 1.4rem; font-weight: 600; color: #0078D4; }
</style>
""", unsafe_allow_html=True)

# ── Session state ──────────────────────────────────────────────────────────────

if "chat_history" not in st.session_state:
    st.session_state.chat_history = []
if "total_tokens" not in st.session_state:
    st.session_state.total_tokens = 0
if "model" not in st.session_state:
    st.session_state.model = "gpt-4o-mini"

# ── Sidebar ────────────────────────────────────────────────────────────────────

with st.sidebar:
    st.markdown("### ⚙️ Configurazione")

    # API key override
    api_key_input = st.text_input(
        "OpenAI API Key (opzionale, usa .env se vuoto)",
        type="password",
        placeholder="sk-proj-...",
        key="api_key"
    )

    # Modello
    st.selectbox(
        "Modello",
        ["gpt-4o-mini", "gpt-4o", "gpt-4-turbo"],
        key="model"
    )

    st.divider()

    # Upload file Excel
    st.markdown("### 📁 File Excel")
    uploaded_file = st.file_uploader("Carica il file Excel PDP", type=["xlsx"])
    if uploaded_file:
        import tempfile
        tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx")
        tmp.write(uploaded_file.read())
        tmp.flush()
        st.session_state["excel_path"] = tmp.name
        st.success(f"✅ {uploaded_file.name}")
    elif os.path.exists(EXCEL_FILE):
        st.session_state["excel_path"] = EXCEL_FILE
        st.info(f"📂 Usando file locale")
    else:
        st.warning("Carica un file Excel per iniziare.")
        st.session_state["excel_path"] = None

    st.divider()

    # Statistiche dataset
    excel_path = st.session_state.get("excel_path")
    if excel_path:
        try:
            df_meta = load_data(excel_path)
            st.markdown("### 📊 Dataset")
            st.markdown(f'<div class="stat-card"><span class="stat-number">{len(df_meta)}</span><br>SKU totali</div>', unsafe_allow_html=True)
            st.markdown(f'<div class="stat-card"><span class="stat-number">{df_meta["Partner Name"].nunique()}</span><br>Partner</div>', unsafe_allow_html=True)
            st.markdown(f'<div class="stat-card"><span class="stat-number">{df_meta["Country"].nunique()}</span><br>Paesi</div>', unsafe_allow_html=True)
        except Exception:
            pass

    st.divider()
    st.markdown(f"**Token totali usati:** `{st.session_state.total_tokens:,}`")

    if st.button("🗑️ Azzera conversazione", use_container_width=True):
        st.session_state.chat_history = []
        st.rerun()

# ── Main ───────────────────────────────────────────────────────────────────────

st.markdown('<div class="pdp-title">📊 PDP Analysis Agent</div>', unsafe_allow_html=True)
st.markdown('<div class="pdp-subtitle">EMEA Microsoft — Product Detail Page Analysis</div>', unsafe_allow_html=True)

excel_path = st.session_state.get("excel_path")

if not excel_path:
    st.info("👈 Carica il file Excel nella sidebar per iniziare.")
    st.stop()

try:
    df = load_data(excel_path)
    data_summary = build_data_summary(excel_path)
except Exception as e:
    st.error(f"Errore nel caricamento del file: {e}")
    st.stop()

# Suggerimenti rapidi
st.markdown("**💡 Domande rapide:**")
cols = st.columns(4)
for i, suggestion in enumerate(SUGGESTIONS):
    if cols[i % 4].button(suggestion[:45] + "…" if len(suggestion) > 45 else suggestion, key=f"sug_{i}"):
        st.session_state["pending_input"] = suggestion

# Chat history
st.markdown("---")
chat_container = st.container()
with chat_container:
    for msg in st.session_state.chat_history:
        if msg["role"] == "user":
            # Rimuove dati grezzi iniettati prima di mostrare
            display_text = msg["content"].split("\n\n[Dati grezzi")[0]
            st.markdown(f'<div class="chat-user">{display_text}</div>', unsafe_allow_html=True)
        else:
            st.markdown(f'<div class="chat-assistant">{msg["content"]}</div>', unsafe_allow_html=True)

# Input
pending = st.session_state.pop("pending_input", "")
user_input = st.chat_input("Ask a question about the PDP data…")

if user_input or pending:
    query = pending or user_input

    # Mostra messaggio utente
    st.markdown(f'<div class="chat-user">{query}</div>', unsafe_allow_html=True)

    # Risposta agente
    with st.spinner("Analisi in corso…"):
        try:
            answer, prompt_tok, completion_tok = ask_agent(query, data_summary, df)
            total = prompt_tok + completion_tok
            st.session_state.total_tokens += total

            # Aggiorna history (senza dati grezzi nel display)
            st.session_state.chat_history.append({"role": "user", "content": query})
            st.session_state.chat_history.append({"role": "assistant", "content": answer})

            st.markdown(f'<div class="chat-assistant">{answer}<br><span class="token-info">🔢 {prompt_tok} prompt + {completion_tok} risposta = {total} token</span></div>', unsafe_allow_html=True)
        except Exception as e:
            st.error(f"Errore API: {e}")

    st.rerun()