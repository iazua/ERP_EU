import os
import re
import time
import pandas as pd
from openai import OpenAI

# ============================================================
# CONFIGURACIÓN
# ============================================================

INPUT_FILE = r"C:\Users\11081183\PycharmProjects\ERP_EU3\raw_comments_genai_output.xlsx"
OUTPUT_FILE = "raw_comments_genai_classified.xlsx"    # <-- archivo de salida

MODEL_NAME = "qwen/qwen2.5-vl-7b"

TEXT_COL = "genai_comment_en"
OUTPUT_COL = "category"
METHOD_COL = "category_method"
ERROR_COL = "category_error"

SAVE_EVERY = 20
SLEEP_BETWEEN_REQUESTS = 0.2
MAX_RETRIES = 3

VALID_CATEGORIES = [
    "Not resolved",
    "PTP",
    "Cleared",
    "Work in progress"
]

# ============================================================
# CLIENTE LM STUDIO
# ============================================================

client = OpenAI(
    base_url="http://localhost:1234/v1",
    api_key="lm-studio"   # dummy/local
)

# ============================================================
# REGLAS HEURÍSTICAS RÁPIDAS
# ============================================================

CATEGORY_KEYWORDS = {
    "PTP": [
        "promise to pay",
        "promised to pay",
        "payment commitment",
        "committed to pay",
        "customer will pay",
        "will make payment",
        "will pay",
        "promised payment",
        "payment promised",
        "agreed to pay",
        "commitment to pay",
        "pay on",
        "payment scheduled by customer",
        "customer committed payment"
    ],

    "Cleared": [
        "money received",
        "payment received",
        "funds received",
        "amount received",
        "received payment",
        "received funds",
        "case closed",
        "closed case",
        "ticket closed",
        "issue closed",
        "case is closed",
        "case has been closed",
        "closed"
    ],

    "Work in progress": [
        "under review",
        "being reviewed",
        "investigating",
        "under investigation",
        "being investigated",
        "in progress",
        "work in progress",
        "working on",
        "being handled",
        "handled internally",
        "assigned to team",
        "assigned for review",
        "escalated internally",
        "internal review",
        "pending internal review",
        "with responsible team",
        "with our team",
        "being managed"
    ],

    "Not resolved": [
        "not resolved",
        "unresolved",
        "issue persists",
        "problem persists",
        "still unresolved",
        "still not resolved",
        "still not working",
        "no resolution",
        "no update",
        "no response",
        "awaiting response",
        "awaiting resolution",
        "no concrete answer",
        "issue remains",
        "problem remains",
        "still open",
        "remains unresolved"
    ]
}


def normalize_text(text: str) -> str:
    """
    Normaliza el texto para matching heurístico.
    """
    if text is None:
        return ""
    text = str(text).strip().lower()
    text = re.sub(r"\s+", " ", text)
    return text


def heuristic_classify(text: str):
    """
    Devuelve una categoría si encuentra un patrón claro.
    Si no encuentra coincidencia, devuelve None.
    """
    txt = normalize_text(text)

    # Orden de prioridad:
    # P2P primero, luego Not resolved, luego Clear, luego Work in progress
    priority_order = ["PTP", "Cleared", "Work in progress", "Not resolved"]

    for category in priority_order:
        for kw in CATEGORY_KEYWORDS[category]:
            if kw in txt:
                return category

    return None


# ============================================================
# CLASIFICACIÓN CON LLM
# ============================================================

SYSTEM_PROMPT = """
You are an assistant that classifies normalized operational support comments.

Your task:
Classify the input comment into exactly one of these categories:

- Not resolved
- PTP
- Cleared
- Work in progress

Category definitions:
- PTP: classify as PTP only if the comment clearly indicates a payment commitment, promise to pay, or commitment to make a payment.
- Work in progress: classify as Work in progress only if the issue is actively being reviewed, handled, investigated, or managed internally by our responsible side.
- Not resolved: classify as Not resolved when the issue has not received a concrete answer or resolution, and it cannot be classified as Work in progress.
- Cleared: classify as Cleared only if the comment clearly states that the money was received or the case is closed.

Rules:
- Choose exactly one category
- Do not explain your answer
- Do not add punctuation
- Return only the category name
- If there is a payment promise, prefer PTP
- If the case is explicitly closed or money is explicitly received, prefer Cleared
- If the issue is actively under internal review/handling, prefer Work in progress
- If there is no concrete answer or resolution and it is not being actively handled, choose Not resolved
"""

def llm_classify_comment(comment: str) -> str:
    """
    Clasifica un comentario usando el modelo local vía LM Studio.
    """
    if comment is None:
        return "Work in progress"

    comment = str(comment).strip()
    if not comment:
        return "Work in progress"

    response = client.chat.completions.create(
        model=MODEL_NAME,
        temperature=0.0,
        messages=[
            {
                "role": "system",
                "content": SYSTEM_PROMPT
            },
            {
                "role": "user",
                "content": comment
            }
        ]
    )

    output = response.choices[0].message.content.strip()

    # Limpieza ligera
    output = output.replace("\n", " ").strip()
    output = output.strip('"').strip("'").strip()

    # Matching exacto
    for cat in VALID_CATEGORIES:
        if output.lower() == cat.lower():
            return cat

    # Matching flexible por si el modelo devuelve algo raro
    low = output.lower()

    if "ptp" in low or "promise to pay" in low or "payment commitment" in low:
        return "PTP"

    if "cleared" in low or "money received" in low or "payment received" in low or "funds received" in low or "closed" in low:
        return "Cleared"

    if "work in progress" in low or "under review" in low or "investigating" in low or "being handled" in low:
        return "Work in progress"

    if "not resolved" in low or "unresolved" in low or "no response" in low or "no resolution" in low:
        return "Not resolved"

    # fallback final conservador
    return "Not resolved"

def classify_with_retry(comment: str, max_retries: int = 3) -> str:
    """
    Wrapper con reintentos.
    """
    last_error = None

    for attempt in range(1, max_retries + 1):
        try:
            return llm_classify_comment(comment)
        except Exception as e:
            last_error = e
            print(f"Retry {attempt}/{max_retries} failed: {type(e).__name__} - {e}")
            time.sleep(1.0)

    raise last_error


# ============================================================
# PROCESAMIENTO EXCEL
# ============================================================

def process_excel(input_file: str, output_file: str):
    if not os.path.exists(input_file):
        raise FileNotFoundError(f"No se encontró el archivo: {os.path.abspath(input_file)}")

    df = pd.read_excel(input_file, engine="openpyxl")

    if TEXT_COL not in df.columns:
        raise ValueError(
            f"No se encontró la columna requerida '{TEXT_COL}'.\n"
            f"Columnas disponibles: {list(df.columns)}"
        )

    # Crear columnas si no existen
    if OUTPUT_COL not in df.columns:
        df[OUTPUT_COL] = ""

    if METHOD_COL not in df.columns:
        df[METHOD_COL] = ""

    if ERROR_COL not in df.columns:
        df[ERROR_COL] = ""

    total_rows = len(df)
    print(f"Total rows: {total_rows}")

    for idx, row in df.iterrows():
        text = row[TEXT_COL]

        existing_output = str(row[OUTPUT_COL]).strip()
        if existing_output:
            continue

        try:
            # 1) heurística rápida
            cat = heuristic_classify(text)

            if cat is not None:
                df.at[idx, OUTPUT_COL] = cat
                df.at[idx, METHOD_COL] = "heuristic"
                df.at[idx, ERROR_COL] = ""
            else:
                # 2) fallback a LLM
                cat = classify_with_retry(text, MAX_RETRIES)
                df.at[idx, OUTPUT_COL] = cat
                df.at[idx, METHOD_COL] = "llm"
                df.at[idx, ERROR_COL] = ""

            print(f"[{idx + 1}/{total_rows}] OK -> {df.at[idx, OUTPUT_COL]} ({df.at[idx, METHOD_COL]})")

        except Exception as e:
            df.at[idx, OUTPUT_COL] = ""
            df.at[idx, METHOD_COL] = ""
            df.at[idx, ERROR_COL] = f"{type(e).__name__}: {str(e)}"
            print(f"[{idx + 1}/{total_rows}] ERROR -> {type(e).__name__}: {e}")

        # autosave periódico
        if (idx + 1) % SAVE_EVERY == 0:
            df.to_excel(output_file, index=False, engine="openpyxl")
            print(f"Autosaved at row {idx + 1}/{total_rows}")

        time.sleep(SLEEP_BETWEEN_REQUESTS)

    # save final
    df.to_excel(output_file, index=False, engine="openpyxl")
    print(f"\nDone. Output saved to: {os.path.abspath(output_file)}")


# ============================================================
# MAIN
# ============================================================

if __name__ == "__main__":
    process_excel(INPUT_FILE, OUTPUT_FILE)