"""
PDP URL Analysis Agent — Streamlit Interface
=============================================
Interfaccia web per l'agente PDP con Streamlit.

Setup:
  1. pip install streamlit openai pandas openpyxl python-dotenv
  2. Crea un file .env con: OPENAI_API_KEY=sk-proj-...
  3. Metti il file Excel nella stessa cartella
  4. streamlit run pdp_agent_streamlit.py
"""

import os
import json
import pandas as pd
import streamlit as st
from openai import OpenAI
from dotenv import load_dotenv

# ── Configurazione ─────────────────────────────────────────────────────────────

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
load_dotenv(os.path.join(SCRIPT_DIR, ".env"))
load_dotenv(os.path.join(SCRIPT_DIR, "env"), override=False)

EXCEL_FILE = os.path.join(SCRIPT_DIR, "PDP_URL_Analysis_with_Images.xlsx")

BOOL_COLS = [
    "Prodotto ordinabile?", "Titolo prodotto (H1)?", "Immagine principale?",
    "Immagine alta risoluzione?", "Immagini secondarie?", "Immagine 360°?",
    "Video prodotto?", "Bullet points?", "Descrizione prodotto?",
    "Specifiche tecniche?", "Rich Content?", "Recensioni / Rating?",
    "Branding Microsoft?", "Mobile ottimizzato?", "Cross-sell?"
]

SUGGESTIONS = [
    "Quali sono i 5 partner con i PDP peggiori e cosa manca?",
    "Analizza i gap critici per la categoria Surface",
    "Quali paesi hanno i problemi più gravi di ordinabilità?",
    "Confronta Expert DACH vs Euronics DACH",
    "Dove manca completamente il Rich Content?",
    "Quali URL hanno errori HTTP critici da correggere subito?",
    "Dammi una priorità di intervento per il team",
]

SYSTEM_PROMPT = """Sei un analista senior di e-commerce specializzato in retail EMEA per Microsoft.
Hai accesso a un'analisi completa delle Product Detail Page (PDP) di 42 partner retailer in 18 paesi.

Il tuo compito è rispondere a domande sui dati in modo preciso, actionable e conciso.
Quando hai dati sufficienti nel contesto, rispondi direttamente.
Quando noti pattern critici, evidenziali con priorità chiara.
Rispondi sempre in italiano.
Usa bullet point per liste, ma mantieni il testo scorrevole per le analisi.

DATI DISPONIBILI:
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
- SKU totali: {total}
- SKU accessibili (esclusi BLOCKED/404): {n_acc}
- Partner: {df['Partner Name'].nunique()}
- Paesi: {df['Country'].nunique()} ({', '.join(sorted(df['Country'].unique()))})
- Categorie: {', '.join(sorted(df['Product Category'].unique()))}

DISTRIBUZIONE HTTP:
{json.dumps(http_dist, indent=2)}

COPERTURA ATTRIBUTI (su {n_acc} SKU accessibili):
"""
    for col, stats in attr_stats.items():
        summary += f"  - {col}: {stats['Y']} Y ({stats['pct']}%) | {stats['N']} N\n"

    summary += "\nSCORE QUALITÀ PER PAESE:\n"
    for country, score in sorted(country_summary.items(), key=lambda x: x[1]):
        summary += f"  - {country}: {score}%\n"

    summary += "\nSCORE QUALITÀ PER CATEGORIA:\n"
    for cat, score in sorted(cat_summary.items(), key=lambda x: x[1]):
        summary += f"  - {cat}: {score}%\n"

    summary += "\nBOTTOM 10 PARTNER:\n"
    for p in partner_scores[:10]:
        summary += f"  - {p['partner']} ({p['country']}): {p['score']}% — {p['sku']} SKU\n"

    summary += "\nTOP 10 PARTNER:\n"
    for p in partner_scores[-10:]:
        summary += f"  - {p['partner']} ({p['country']}): {p['score']}% — {p['sku']} SKU\n"

    return summary


def get_row_details(df: pd.DataFrame, query: str) -> str:
    query_lower = query.lower()
    for partner in df["Partner Name"].unique():
        if partner.lower() in query_lower:
            return df[df["Partner Name"] == partner].to_string(index=False, max_cols=20)
    for country in df["Country"].unique():
        if country.lower() in query_lower:
            return df[df["Country"] == country].to_string(index=False, max_cols=20)
    for cat in df["Product Category"].unique():
        if cat.lower() in query_lower:
            return df[df["Product Category"] == cat].to_string(index=False, max_cols=20)
    return df.head(20).to_string(index=False, max_cols=20)


# ── OpenAI ────────────────────────────────────────────────────────────────────

def get_openai_client() -> OpenAI:
    api_key = os.getenv("OPENAI_API_KEY") or st.session_state.get("api_key", "")
    if not api_key:
        st.error("⚠️ OPENAI_API_KEY non trovata. Inseriscila nella sidebar.")
        st.stop()
    return OpenAI(api_key=api_key)


def ask_agent(user_message: str, data_summary: str, df: pd.DataFrame) -> tuple[str, int, int]:
    client = get_openai_client()

    enriched = user_message
    detail_keywords = ["dettaglio", "elenca", "quali url", "lista", "mostra", "sku specifici"]
    if any(kw in user_message.lower() for kw in detail_keywords):
        row_data = get_row_details(df, user_message)
        enriched = f"{user_message}\n\n[Dati grezzi rilevanti:]\n{row_data}"

    messages = [{"role": "system", "content": SYSTEM_PROMPT.format(data_summary=data_summary)}]
    messages += st.session_state.chat_history
    messages.append({"role": "user", "content": enriched})

    response = client.chat.completions.create(
        model=st.session_state.get("model", "gpt-4o-mini"),
        messages=messages,
        temperature=0.3,
        max_tokens=1500,
    )
    answer = response.choices[0].message.content
    return answer, response.usage.prompt_tokens, response.usage.completion_tokens


# ── Streamlit UI ───────────────────────────────────────────────────────────────

st.set_page_config(
    page_title="PDP Agent — EMEA Microsoft",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
    /* Nascondi header Streamlit */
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
st.markdown('<div class="pdp-subtitle">EMEA Microsoft — Analisi Product Detail Page</div>', unsafe_allow_html=True)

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
user_input = st.chat_input("Fai una domanda sui dati PDP…")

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
