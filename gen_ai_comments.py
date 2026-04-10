import os
import time
import pandas as pd
from openai import OpenAI

# ============================================================
# CONFIGURACIÓN
# ============================================================

INPUT_FILE = r"C:\Users\11081183\PycharmProjects\ERP_EU3\data\input_comments.xlsx"
OUTPUT_FILE = "raw_comments_genai_output.xlsx"   # <-- archivo de salida

MODEL_NAME = "qwen/qwen2.5-vl-7b"

ID_COL = "Customer Number"
TEXT_COL = "Latest User Notes"

OUTPUT_COL = "genai_comment_en"
ERROR_COL = "genai_error"

SAVE_EVERY = 20                 # guarda progreso cada N filas
SLEEP_BETWEEN_REQUESTS = 0.2    # pequeño delay entre llamadas
MAX_RETRIES = 3                 # reintentos por fila si algo falla

# ============================================================
# CLIENTE LM STUDIO
# ============================================================

client = OpenAI(
    base_url="http://localhost:1234/v1",
    api_key="lm-studio"   # dummy/local
)

import re

def light_preclean_for_llm(text: str) -> str:
    """
    Limpieza ligera previa al LLM para eliminar ruido evidente:
    - fechas
    - montos
    - números
    - emails
    - urls
    - ids/códigos simples
    """
    if text is None:
        return ""

    text = str(text)

    # URLs
    text = re.sub(r"http\S+|www\.\S+", " ", text)

    # Emails
    text = re.sub(r"\S+@\S+", " ", text)

    # Montos tipo $245, EUR 120, 120 USD, CLP 30000, etc.
    text = re.sub(r"\b(?:USD|EUR|CLP|GBP|BRL|ARS|MXN)\s?\d+(?:[\.,]\d+)?\b", " ", text, flags=re.IGNORECASE)
    text = re.sub(r"\b\d+(?:[\.,]\d+)?\s?(?:USD|EUR|CLP|GBP|BRL|ARS|MXN)\b", " ", text, flags=re.IGNORECASE)
    text = re.sub(r"[$€£¥]\s?\d+(?:[\.,]\d+)?", " ", text)

    # Fechas comunes: 04/03/2026, 2026-04-03, 03-04-26, etc.
    text = re.sub(r"\b\d{1,2}[/-]\d{1,2}[/-]\d{2,4}\b", " ", text)
    text = re.sub(r"\b\d{4}[/-]\d{1,2}[/-]\d{1,2}\b", " ", text)

    # Horas
    text = re.sub(r"\b\d{1,2}:\d{2}(?::\d{2})?\b", " ", text)

    # Versiones simples tipo v2, v3.1
    text = re.sub(r"\bv\d+(?:\.\d+)*\b", " ", text, flags=re.IGNORECASE)

    # IDs/case numbers simples tipo case12345, ticket-987, id 45678
    text = re.sub(r"\b(?:case|ticket|id|ref|reference|inc|sr|req)[-_:\s]?[a-zA-Z0-9]+\b", " ", text, flags=re.IGNORECASE)

    # Números aislados
    text = re.sub(r"\b\d+\b", " ", text)

    # Compactar espacios
    text = re.sub(r"\s+", " ", text).strip()

    return text

# ============================================================
# PROMPT
# ============================================================

SYSTEM_PROMPT = """
You are an assistant specialized in compressing operational support comments into ultra-concise dashboard summaries.

Your task is to extract only the core issue or status from the comment and rewrite it as one short standardized English sentence.

Strict rules:
- Output must be in English
- Output must contain no more than 15 words
- Keep only the core meaning
- Remove dates, times, amounts, numbers, percentages, IDs, case numbers, versions, and codes
- Remove names of people, teams, vendors, customers, and locations
- Remove operational noise, follow-up details, and communication details
- Do not mention who said something
- Do not mention when it happened
- Do not mention how many times it happened
- Do not mention monetary values
- Do not invent information
- Use a neutral professional tone
- Prefer a single concise sentence
- Return only the final summary sentence

Good examples:
Input: "Customer called on 04/03/2026 and said payment of $245 still not received, John escalated case"
Output: "Payment still pending."

Input: "Issue reopened on 12/01, Maria confirmed device still not syncing after patch v2"
Output: "Device still not syncing after patch."

Input: "P2P transfer of 120 EUR failed again, customer contacted support twice"
Output: "P2P transfer failed again."
"""

def rewrite_comment(comment: str) -> str:
    """
    Envía un comentario al modelo local y devuelve una versión
    ultra-concisa/normalizada en inglés.
    """
    if comment is None:
        return ""

    original_comment = str(comment).strip()
    if not original_comment:
        return ""

    cleaned_comment = light_preclean_for_llm(original_comment)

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
                "content": cleaned_comment
            }
        ]
    )

    output = response.choices[0].message.content.strip()
    output = output.replace("\n", " ").strip()

    # quitar comillas si aparecen
    if output.startswith('"') and output.endswith('"'):
        output = output[1:-1].strip()

    # limpieza final de espacios
    output = re.sub(r"\s+", " ", output).strip()

    # forzar máximo 15 palabras (hard limit)
    words = output.split()
    if len(words) > 15:
        output = " ".join(words[:15]).rstrip(" ,;:")

        # asegurar cierre con punto
        if not output.endswith("."):
            output += "."

    return output

def rewrite_comment_with_retry(comment: str, max_retries: int = 3) -> str:
    """
    Wrapper con reintentos básicos.
    """
    last_error = None
    for attempt in range(1, max_retries + 1):
        try:
            return rewrite_comment(comment)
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

    required_cols = [ID_COL, TEXT_COL]
    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        raise ValueError(
            f"Faltan columnas requeridas: {missing}\n"
            f"Columnas encontradas: {list(df.columns)}"
        )

    # Crear columnas si no existen
    if OUTPUT_COL not in df.columns:
        df[OUTPUT_COL] = ""

    if ERROR_COL not in df.columns:
        df[ERROR_COL] = ""

    total_rows = len(df)
    print(f"Total rows: {total_rows}")

    for idx, row in df.iterrows():
        raw_comment = row[TEXT_COL]

        # Si ya existe output, se salta (útil para reanudar)
        existing_output = str(row[OUTPUT_COL]).strip()
        if existing_output:
            continue

        try:
            rewritten = rewrite_comment_with_retry(raw_comment, MAX_RETRIES)
            df.at[idx, OUTPUT_COL] = rewritten
            df.at[idx, ERROR_COL] = ""

            print(f"[{idx + 1}/{total_rows}] OK")

        except Exception as e:
            df.at[idx, OUTPUT_COL] = ""
            df.at[idx, ERROR_COL] = f"{type(e).__name__}: {str(e)}"
            print(f"[{idx + 1}/{total_rows}] ERROR -> {type(e).__name__}: {e}")

        # autosave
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