"""
PDP URL Analysis Agent
======================
Agente Python che legge il file Excel PDP e risponde a domande
usando l'API OpenAI come motore di ragionamento.

Setup:
  1. pip install openai pandas openpyxl python-dotenv
  2. Crea un file .env nella stessa cartella con:
       OPENAI_API_KEY=sk-proj-...
  3. Metti il file Excel nella stessa cartella dello script
  4. python pdp_agent.py
"""

import os
import json
import pandas as pd
from openai import OpenAI
from dotenv import load_dotenv

# ── Configurazione ─────────────────────────────────────────────────────────────

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
load_dotenv(os.path.join(SCRIPT_DIR, ".env"))
load_dotenv(os.path.join(SCRIPT_DIR, "env"), override=False)

EXCEL_FILE = "PDP_URL_Analysis_with_Images.xlsx"

BOOL_COLS = [
    "Prodotto ordinabile?", "Titolo prodotto (H1)?", "Immagine principale?",
    "Immagine alta risoluzione?", "Immagini secondarie?", "Immagine 360°?",
    "Video prodotto?", "Bullet points?", "Descrizione prodotto?",
    "Specifiche tecniche?", "Rich Content?", "Recensioni / Rating?",
    "Branding Microsoft?", "Mobile ottimizzato?", "Cross-sell?"
]

# ── Caricamento e preparazione dati ───────────────────────────────────────────

def load_data(filepath: str) -> pd.DataFrame:
    df = pd.read_excel(filepath)
    return df


def build_data_summary(df: pd.DataFrame) -> str:
    """Costruisce un riassunto testuale del dataset da passare al LLM."""

    total = len(df)
    accessible = df[~df["Prodotto ordinabile?"].isin(["BLOCKED", "URL_NOT_FOUND"])]
    n_acc = len(accessible)

    # HTTP distribution
    http_dist = df["HTTP pre-check"].value_counts().to_dict()

    # Attribute coverage
    attr_stats = {}
    for col in BOOL_COLS:
        if col in accessible.columns:
            y = (accessible[col] == "Y").sum()
            n = (accessible[col] == "N").sum()
            attr_stats[col] = {"Y": int(y), "N": int(n), "pct": round(y / n_acc * 100, 1)}

    # Partner scores
    partner_scores = []
    for partner, grp in accessible.groupby("Partner Name"):
        scores = [(grp[c] == "Y").mean() * 100 for c in BOOL_COLS if c in grp.columns]
        avg = round(sum(scores) / len(scores), 1) if scores else 0
        partner_scores.append({
            "partner": partner,
            "country": grp["Country"].iloc[0],
            "score": avg,
            "sku": len(grp)
        })
    partner_scores.sort(key=lambda x: x["score"])

    # Country summary
    country_summary = {}
    for country, grp in accessible.groupby("Country"):
        scores = []
        for col in BOOL_COLS:
            if col in grp.columns:
                scores.append((grp[col] == "Y").mean() * 100)
        country_summary[country] = round(sum(scores) / len(scores), 1) if scores else 0

    # Category summary
    cat_summary = {}
    for cat, grp in accessible.groupby("Product Category"):
        scores = []
        for col in BOOL_COLS:
            if col in grp.columns:
                scores.append((grp[col] == "Y").mean() * 100)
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

    summary += f"""
SCORE QUALITÀ PER PAESE (% media attributi presenti):
"""
    for country, score in sorted(country_summary.items(), key=lambda x: x[1]):
        summary += f"  - {country}: {score}%\n"

    summary += f"""
SCORE QUALITÀ PER CATEGORIA:
"""
    for cat, score in sorted(cat_summary.items(), key=lambda x: x[1]):
        summary += f"  - {cat}: {score}%\n"

    summary += f"""
BOTTOM 10 PARTNER (peggiori):
"""
    for p in partner_scores[:10]:
        summary += f"  - {p['partner']} ({p['country']}): {p['score']}% — {p['sku']} SKU\n"

    summary += f"""
TOP 10 PARTNER (migliori):
"""
    for p in partner_scores[-10:]:
        summary += f"  - {p['partner']} ({p['country']}): {p['score']}% — {p['sku']} SKU\n"

    return summary


def get_row_details(df: pd.DataFrame, query: str) -> str:
    """
    Restituisce righe raw del DataFrame rilevanti per la query.
    Usato quando il LLM ha bisogno di dati granulari specifici.
    """
    query_lower = query.lower()

    # Filtra per partner
    for partner in df["Partner Name"].unique():
        if partner.lower() in query_lower:
            subset = df[df["Partner Name"] == partner]
            return subset.to_string(index=False, max_cols=20)

    # Filtra per paese
    for country in df["Country"].unique():
        if country.lower() in query_lower:
            subset = df[df["Country"] == country]
            return subset.to_string(index=False, max_cols=20)

    # Filtra per categoria
    for cat in df["Product Category"].unique():
        if cat.lower() in query_lower:
            subset = df[df["Product Category"] == cat]
            return subset.to_string(index=False, max_cols=20)

    # Nessun filtro: restituisce sample
    return df.head(20).to_string(index=False, max_cols=20)


# ── Sistema prompt ─────────────────────────────────────────────────────────────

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

# ── Agente conversazionale ────────────────────────────────────────────────────

class PDPAgent:
    def __init__(self, df: pd.DataFrame):
        api_key = os.getenv("OPENAI_API_KEY")
        if not api_key:
            raise ValueError(
                "OPENAI_API_KEY non trovata.\n"
                "Crea un file .env nella stessa cartella con:\n"
                "OPENAI_API_KEY=sk-proj-..."
            )
        self.client = OpenAI(api_key=api_key)
        self.df = df
        self.data_summary = build_data_summary(df)
        self.conversation_history = []
        self.model = "gpt-4o-mini"  # economico e veloce; cambia con "gpt-4o" per risposte migliori

    def _build_system(self) -> str:
        return SYSTEM_PROMPT.format(data_summary=self.data_summary)

    def ask(self, user_message: str) -> str:
        """
        Invia una domanda all'agente e ottiene una risposta.
        Mantiene la storia della conversazione per il contesto.
        """
        # Aggiungi dati granulari se la domanda sembra richiedere dettagli specifici
        enriched_message = user_message
        detail_keywords = ["dettaglio", "elenca", "quali url", "lista", "mostra", "sku specifici"]
        if any(kw in user_message.lower() for kw in detail_keywords):
            row_data = get_row_details(self.df, user_message)
            enriched_message = (
                f"{user_message}\n\n"
                f"[Dati grezzi rilevanti per questa domanda:]\n{row_data}"
            )

        # Aggiorna la storia
        self.conversation_history.append({
            "role": "user",
            "content": enriched_message
        })

        # Chiamata API
        response = self.client.chat.completions.create(
            model=self.model,
            messages=[
                {"role": "system", "content": self._build_system()}
            ] + self.conversation_history,
            temperature=0.3,       # bassa per risposte più precise e coerenti
            max_tokens=1500
        )

        answer = response.choices[0].message.content

        # Salva la risposta nella storia
        self.conversation_history.append({
            "role": "assistant",
            "content": answer
        })

        # Info costo token
        usage = response.usage
        print(f"\n  [token usati: {usage.prompt_tokens} prompt + {usage.completion_tokens} risposta]")

        return answer

    def reset(self):
        """Azzera la storia della conversazione."""
        self.conversation_history = []
        print("  [Conversazione azzerata]")


# ── Interfaccia CLI ────────────────────────────────────────────────────────────

WELCOME = """
╔══════════════════════════════════════════════════════╗
║         PDP Analysis Agent — EMEA Microsoft          ║
╚══════════════════════════════════════════════════════╝

  Dati caricati: {total} SKU | {partners} partner | {countries} paesi

  Comandi speciali:
    !reset    — azzera la storia della conversazione
    !summary  — mostra il riassunto dati completo
    !quit     — esci

  Modello: {model}
─────────────────────────────────────────────────────────
"""

SUGGESTIONS = [
    "Quali sono i 5 partner con i PDP peggiori e cosa manca?",
    "Analizza i gap critici per la categoria Surface",
    "Quali paesi hanno i problemi più gravi di ordinabilità?",
    "Confronta Expert DACH vs Euronics DACH",
    "Dove manca completamente il Rich Content?",
    "Quali URL hanno errori HTTP critici da correggere subito?",
    "Dammi una priorità di intervento per il team",
]


def main():
    # Carica dati
    if not os.path.exists(EXCEL_FILE):
        print(f"ERRORE: File '{EXCEL_FILE}' non trovato.")
        print(f"Metti il file Excel nella stessa cartella dello script.")
        return

    print("Caricamento dati...")
    df = load_data(EXCEL_FILE)

    # Crea agente
    try:
        agent = PDPAgent(df)
    except ValueError as e:
        print(f"ERRORE: {e}")
        return

    # Benvenuto
    print(WELCOME.format(
        total=len(df),
        partners=df["Partner Name"].nunique(),
        countries=df["Country"].nunique(),
        model=agent.model
    ))

    # Suggerimenti iniziali
    print("  Domande di esempio:")
    for i, s in enumerate(SUGGESTIONS, 1):
        print(f"  {i}. {s}")
    print()

    # Loop principale
    while True:
        try:
            user_input = input("Tu: ").strip()
        except (KeyboardInterrupt, EOFError):
            print("\nArrivederci!")
            break

        if not user_input:
            continue

        if user_input.lower() == "!quit":
            print("Arrivederci!")
            break
        elif user_input.lower() == "!reset":
            agent.reset()
            continue
        elif user_input.lower() == "!summary":
            print("\n" + agent.data_summary)
            continue

        # Shortcut numeri suggerimenti
        if user_input.isdigit() and 1 <= int(user_input) <= len(SUGGESTIONS):
            user_input = SUGGESTIONS[int(user_input) - 1]
            print(f"  → {user_input}")

        print("\nAgente: ", end="", flush=True)
        try:
            answer = agent.ask(user_input)
            print(answer)
        except Exception as e:
            print(f"ERRORE API: {e}")

        print()


if __name__ == "__main__":
    main()
