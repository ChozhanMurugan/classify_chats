"""
Semantic Classification Engine for Chatbot Analytics
=====================================================
Classifies chatbot conversations as POSITIVE (helpful) or NEGATIVE (unhelpful)
using a two-layer approach:
  Layer 1 — Fast keyword rules
  Layer 2 — Zero-shot NLP model (typeform/distilbart-mnli-12-3)
"""

import json
import os
import re
import time
import warnings
from collections import Counter

# Always resolve file paths relative to this script's location
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

import matplotlib
matplotlib.use("Agg")          # Non-interactive backend — safe for scripts
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import pandas as pd

warnings.filterwarnings("ignore")

# ============================================================
# CONFIGURATION  — change INPUT_FILE to match your filename
# ============================================================
INPUT_FILE     = os.path.join(SCRIPT_DIR, "May to june chats.xlsx")   # accepts .csv or .xlsx
OUTPUT_CSV     = os.path.join(SCRIPT_DIR, "classified_chats.csv")
CHART_OUTPUT   = os.path.join(SCRIPT_DIR, "resolution_trend.png")

# ============================================================
# AZURE OPENAI CONFIGURATION
# Set these four environment variables before running the script.
# Never hard-code credentials here.
#
#   AZURE_OPENAI_ENDPOINT    — e.g. https://my-org.openai.azure.com
#   AZURE_OPENAI_API_KEY     — your Azure OpenAI API key
#   AZURE_OPENAI_DEPLOYMENT  — your deployed model name, e.g. gpt-4o
#   AZURE_OPENAI_API_VERSION — API version, e.g. 2024-02-01  (optional)
# ============================================================
AZURE_ENDPOINT   = os.environ.get("AZURE_OPENAI_ENDPOINT", "")
AZURE_API_KEY    = os.environ.get("AZURE_OPENAI_API_KEY", "")
AZURE_DEPLOYMENT = os.environ.get("AZURE_OPENAI_DEPLOYMENT", "gpt-4o")
AZURE_API_VER    = os.environ.get("AZURE_OPENAI_API_VERSION", "2024-02-01")

# Build the client once if credentials are present; otherwise Layer 2 falls back
_aoai_client = None
if AZURE_ENDPOINT and AZURE_API_KEY:
    try:
        from openai import AzureOpenAI
        _aoai_client = AzureOpenAI(
            azure_endpoint=AZURE_ENDPOINT,
            api_key=AZURE_API_KEY,
            api_version=AZURE_API_VER,
        )
        print(f"[Azure OpenAI] Client initialised — deployment: {AZURE_DEPLOYMENT}")
    except ImportError:
        print("[Azure OpenAI] 'openai' package not installed. "
              "Run: pip install openai>=1.0.0")
else:
    print("[Azure OpenAI] Credentials not set — Layer 2 will fall back to "
          "rule-based POSITIVE labelling.\n"
          "  Set AZURE_OPENAI_ENDPOINT and AZURE_OPENAI_API_KEY to enable.")

# Negative keywords used in Layer 1.
# Only phrases that are unambiguous signs the bot could NOT help the user.
# Everything else is treated as a genuine attempt and classified POSITIVE by Layer 2.
# ── To upgrade to an NLP model, see the comment block at Step 2B below. ──
NEGATIVE_KEYWORDS = [
    "sorry",                   # bot apology — clearest failure signal
    "empty_response",          # placeholder — handled in code, not matched here
]

# Common English stop-words to ignore in word-frequency analysis
STOP_WORDS = {
    "the", "a", "an", "is", "it", "in", "on", "at", "to", "for", "of",
    "and", "or", "but", "i", "my", "me", "you", "your", "can", "do",
    "how", "what", "where", "when", "why", "which", "this", "that",
    "with", "be", "are", "was", "have", "has", "get", "got", "not",
    "no", "so", "if", "from", "by", "as", "up", "about", "into",
    "than", "then", "there", "they", "we", "he", "she", "its", "our",
    "us", "will", "just", "also", "more", "would", "could", "should",
    "may", "might", "did", "does", "had",
}


# ============================================================
# STEP 1 — PARSING
# ============================================================

_parse_debug_done = False   # print one diagnostic, then stay quiet

# Regex that captures a JSON string value (handles escape sequences).
# Stops at the first unescaped " — or at end-of-string for truncated cells.
_RE_JSON_VAL = r'"{key}"\s*:\s*"(?P<val>(?:[^"\\]|\\.)*)'


def _extract_kv(raw, key):
    """Return all values for a JSON string key, tolerating truncated JSON."""
    pattern = _RE_JSON_VAL.format(key=re.escape(key))
    return [m.group("val").strip() for m in re.finditer(pattern, raw, re.DOTALL)]


def parse_chat_history(raw):
    """
    Parse the conversation_log cell and return:
        bot_response    (str or None)  — last bot/answer text
        user_questions  (list[str])    — all user/question texts

    Priority:
      1. Standard json.loads (after optional control-char sanitising)
      2. Regex fallback for truncated cells (Excel 255-char limit)
    """
    global _parse_debug_done

    if not raw or not isinstance(raw, str) or not raw.strip():
        return None, []

    cleaned = raw.strip().lstrip("\ufeff").strip()

    # ── Attempt 1: parse as-is ──────────────────────────────
    data = None
    for candidate in (cleaned,
                      cleaned.replace("\r\n", " ").replace("\r", " ")
                             .replace("\n", " ").replace("\t", " ")):
        candidate = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", " ", candidate)
        try:
            data = json.loads(candidate)
            if isinstance(data, str):
                data = json.loads(data)
            break
        except (json.JSONDecodeError, ValueError):
            pass

    # ── Structured path (valid JSON) ───────────────────────
    if data is not None:
        if not _parse_debug_done:
            keys = list(data.keys()) if isinstance(data, dict) else type(data).__name__
            print(f"  [DEBUG] JSON parse OK — keys: {keys}")
            _parse_debug_done = True

        # Shape A: frontend_data array
        if isinstance(data, dict) and "frontend_data" in data:
            items = data["frontend_data"]
            if isinstance(items, list) and items:
                bot_response = items[-1].get("answer") or None
                if bot_response and not str(bot_response).strip():
                    bot_response = None
                user_questions = [
                    item["question"]
                    for item in items
                    if isinstance(item, dict) and item.get("question")
                ]
                return bot_response, user_questions

        # Shape B: messages array
        if isinstance(data, dict) and "messages" in data:
            bot_response   = None
            user_questions = []
            for msg in (data["messages"] or []):
                if not isinstance(msg, dict):
                    continue
                role = msg.get("role", "").lower()
                content = msg.get("content", "")
                if role == "bot":
                    bot_response = content
                elif role == "user" and content:
                    user_questions.append(content)
            return bot_response, user_questions

        return None, []

    # ── Regex fallback: truncated / malformed JSON ──────────
    # Excel sometimes truncates cell content at 255 chars, leaving the JSON
    # incomplete mid-string.  Extract what we can with regex.
    if not _parse_debug_done:
        print(f"  [INFO] Truncated cell detected (length {len(cleaned)}) — using regex fallback")
        _parse_debug_done = True

    answers   = _extract_kv(cleaned, "answer")
    questions = _extract_kv(cleaned, "question")

    bot_response = (answers[-1] or None) if answers else None
    if bot_response is not None and not bot_response.strip():
        bot_response = None

    return bot_response, questions


print("=" * 60)
print("STEP 1 — Loading and parsing input file")
print("=" * 60)

# Auto-detect file type so the script accepts both CSV and Excel
if INPUT_FILE.lower().endswith(".xlsx") or INPUT_FILE.lower().endswith(".xls"):
    df = pd.read_excel(INPUT_FILE, engine="openpyxl")
else:
    df = pd.read_csv(INPUT_FILE)
print(f"Loaded {len(df)} rows from '{INPUT_FILE}'.")
print(f"Columns: {list(df.columns)}\n")

bot_responses      = []
user_questions_col = []   # kept in df for analytics, dropped before final save

# Detect the column that holds the conversation JSON
CHAT_COL  = next((c for c in df.columns if "log" in c.lower() or "history" in c.lower()), df.columns[0])
DATE_COL  = next((c for c in df.columns if "date" in c.lower() and "modified" not in c.lower()), None)
print(f"Using chat column  : '{CHAT_COL}'")
print(f"Using date column  : '{DATE_COL}'")

# Print a truncated sample of the first non-empty JSON cell so the parser can be verified
sample_raw = next((str(v) for v in df[CHAT_COL] if pd.notna(v) and str(v).strip()), None)
if sample_raw:
    print(f"Sample (first 200 chars): {sample_raw[:200]}\n")

# Force the chat column to plain Python strings immediately after load
# (pandas may keep long Excel strings as openpyxl RichText objects which truncate via row.get)
df[CHAT_COL] = df[CHAT_COL].apply(lambda v: str(v) if pd.notna(v) and v is not None else "")

# Sanity-check: try parsing the first non-empty cell directly from the column
_first_val = next((v for v in df[CHAT_COL] if v.strip()), None)
if _first_val:
    try:
        json.loads(_first_val.strip().lstrip("\ufeff"))
    except Exception:
        pass  # Truncated cells are expected — regex fallback handles them

# Use direct column iteration instead of row.get() — avoids string truncation in pandas iterrows
for raw_val in df[CHAT_COL]:
    bot_resp, user_qs = parse_chat_history(raw_val)
    bot_responses.append(bot_resp)
    user_questions_col.append(user_qs)

df["bot_response"]     = bot_responses
df["_user_questions"]  = user_questions_col
# Join all questions into one readable string; multiple turns separated by " | "
df["user_question"]    = [
    " | ".join(q for q in qs if q) if qs else ""
    for qs in user_questions_col
]

empty_count = df["bot_response"].isna().sum()
print(f"Parsed chat histories. "
      f"{len(df) - empty_count} rows had a valid bot response, "
      f"{empty_count} were empty/unparseable.\n")


# ============================================================
# STEP 2A — LAYER 1: Keyword classification
# ============================================================

def check_negative_keywords(text):  # returns str or None
    """Return the first negative keyword found in text, or None."""
    if not text or not isinstance(text, str):
        return None
    text_lower = text.lower()
    for kw in NEGATIVE_KEYWORDS:
        if kw in text_lower:
            return kw
    return None


print("=" * 60)
print("STEP 2A — Layer 1: Keyword rules")
print("=" * 60)

# Initialise output columns
df["label"]            = pd.NA
df["confidence"]       = pd.NA
df["triggered_keyword"] = pd.NA

layer1_negative = 0
needs_layer2    = []   # indices that Layer 1 did not catch

for idx, row in df.iterrows():
    # Treat empty bot responses as negative immediately
    if pd.isna(row["bot_response"]) or not str(row["bot_response"]).strip():
        df.at[idx, "label"]             = "NEGATIVE"
        df.at[idx, "confidence"]        = 1.0
        df.at[idx, "triggered_keyword"] = "empty_response"
        layer1_negative += 1
        continue

    kw = check_negative_keywords(row["bot_response"])
    if kw:
        df.at[idx, "label"]             = "NEGATIVE"
        df.at[idx, "confidence"]        = 1.0
        df.at[idx, "triggered_keyword"] = kw
        layer1_negative += 1
    else:
        needs_layer2.append(idx)

print(f"Layer 1 done — {layer1_negative} rows labelled NEGATIVE immediately.")
print(f"{len(needs_layer2)} rows need Layer 2 NLP inference.\n")


# ============================================================
# STEP 2B — LAYER 2: Azure OpenAI semantic classifier
# ============================================================
# For each response that passed Layer 1, GPT evaluates whether the bot
# actually answered the user's question.  The model returns structured JSON:
#   {"label": "POSITIVE"|"NEGATIVE", "confidence": 0.0–1.0}
#
# FALLBACK: if the Azure OpenAI client is not configured (missing env vars)
# or an API call fails after retries, the row is marked POSITIVE with
# confidence 0.5 so the pipeline still produces usable output.
# ─────────────────────────────────────────────────────────────────────────

_SYSTEM_PROMPT = """\
You are a quality-assurance analyst evaluating chatbot conversations.

Given a USER QUESTION and a BOT RESPONSE, decide whether the bot was helpful.

Rules:
- POSITIVE  — The bot gave a relevant, substantive answer that addresses the user's question.
- NEGATIVE  — The bot refused, said it doesn't know, gave a generic/empty deflection,
              repeated only filler text, or failed to address the question at all.

Respond with ONLY valid JSON, no extra text:
{"label": "POSITIVE" or "NEGATIVE", "confidence": <float 0.0–1.0>}

confidence must reflect how certain you are (1.0 = completely certain).
"""


def _classify_with_aoai(user_question: str, bot_response: str,
                        retries: int = 2) -> tuple[str, float]:
    """
    Call Azure OpenAI to classify a single (question, response) pair.
    Returns (label, confidence).  Falls back to ("POSITIVE", 0.5) on error.
    """
    user_msg = (
        f"USER QUESTION:\n{user_question or '(no question recorded)'}\n\n"
        f"BOT RESPONSE:\n{bot_response}"
    )
    for attempt in range(retries + 1):
        try:
            response = _aoai_client.chat.completions.create(
                model=AZURE_DEPLOYMENT,
                messages=[
                    {"role": "system", "content": _SYSTEM_PROMPT},
                    {"role": "user",   "content": user_msg},
                ],
                temperature=0,          # deterministic
                max_tokens=60,
                response_format={"type": "json_object"},
            )
            raw = response.choices[0].message.content.strip()
            parsed = json.loads(raw)
            label      = str(parsed.get("label", "POSITIVE")).upper()
            confidence = float(parsed.get("confidence", 0.9))
            if label not in ("POSITIVE", "NEGATIVE"):
                label = "POSITIVE"
            return label, round(confidence, 4)
        except Exception as exc:
            if attempt < retries:
                time.sleep(1.5 * (attempt + 1))   # simple back-off
            else:
                print(f"  [WARN] Azure OpenAI call failed after {retries+1} attempts: {exc}")
                return "POSITIVE", 0.5


if needs_layer2:
    print("=" * 60)
    if _aoai_client:
        print("STEP 2B — Layer 2: Azure OpenAI semantic classification")
        print(f"Sending {len(needs_layer2)} responses to '{AZURE_DEPLOYMENT}' for evaluation...")
    else:
        print("STEP 2B — Layer 2: Fallback — marking non-flagged responses as POSITIVE")
    print("=" * 60)

    for i, idx in enumerate(needs_layer2, 1):
        if _aoai_client:
            bot_text  = str(df.at[idx, "bot_response"]).strip()
            user_text = str(df.at[idx, "user_question"]).strip()
            label, conf = _classify_with_aoai(user_text, bot_text)
            df.at[idx, "label"]      = label
            df.at[idx, "confidence"] = conf
            # Brief progress every 10 rows so the user knows it's running
            if i % 10 == 0 or i == len(needs_layer2):
                print(f"  Classified {i}/{len(needs_layer2)} rows...")
        else:
            df.at[idx, "label"]      = "POSITIVE"
            df.at[idx, "confidence"] = 1.0

    print("Layer 2 complete.")
else:
    print("All rows were handled by Layer 1 — skipping Layer 2.")



# ============================================================
# STEP 3 — OUTPUT
# ============================================================

print("\n" + "=" * 60)
print("STEP 3 — Saving results")
print("=" * 60)

# Build output DataFrame: all original columns + the new ones
output_cols = (
    list(df.columns.difference(
        ["bot_response", "user_question", "label", "confidence",
         "triggered_keyword", "_user_questions"],
        sort=False,
    ))
    + ["user_question", "bot_response", "label", "confidence", "triggered_keyword"]
)
# Keep only columns that actually exist
output_cols = [c for c in output_cols if c in df.columns]

output_df = df[output_cols].copy()
output_df.to_csv(OUTPUT_CSV, index=False)
print(f"Saved {len(output_df)} rows → '{OUTPUT_CSV}'")


# ============================================================
# STEP 4 — ANALYTICS
# ============================================================

print("\n" + "=" * 60)
print("STEP 4 — Analytics")
print("=" * 60)

# ── a. Overall resolution rate ──────────────────────────────
total         = len(df)
positive_count = (df["label"] == "POSITIVE").sum()
negative_count = (df["label"] == "NEGATIVE").sum()
resolution_rate = positive_count / total * 100

print(f"\na) Overall Resolution Rate: {resolution_rate:.1f}%")
print(f"   POSITIVE : {positive_count}")
print(f"   NEGATIVE : {negative_count}")
print(f"   Total    : {total}")

# ── b. Top 10 words in user questions from NEGATIVE rows ────
print("\nb) Top 10 most frequent words in user questions (NEGATIVE rows only):")

negative_mask  = df["label"] == "NEGATIVE"
all_user_words = []

for idx in df[negative_mask].index:
    questions = df.at[idx, "_user_questions"]
    if not isinstance(questions, list):
        continue
    for q in questions:
        if not q:
            continue
        # Extract alphabetic tokens of 3+ characters, lower-cased
        tokens = re.findall(r"\b[a-z]{3,}\b", q.lower())
        all_user_words.extend(t for t in tokens if t not in STOP_WORDS)

if all_user_words:
    top_words = Counter(all_user_words).most_common(10)
    for rank, (word, cnt) in enumerate(top_words, start=1):
        bar = "█" * cnt
        print(f"   {rank:2}. {word:<20} {cnt:>3}x  {bar}")
else:
    print("   No user-question text found in NEGATIVE rows.")

# ── c. Resolution rate grouped by date ──────────────────────
print("\nc) Resolution Rate by Date:")

if DATE_COL is None or DATE_COL not in df.columns:
    print("   date column not found — skipping.")
else:
    date_stats = (
        df.groupby(DATE_COL)["label"]
        .apply(lambda x: round((x == "POSITIVE").sum() / len(x) * 100, 1))
        .reset_index()
    )
    date_stats.columns = ["date", "resolution_rate_%"]
    date_stats["count"] = (
        df.groupby(DATE_COL)["label"].count().values
    )
    print(f"\n   {'Date':<15} {'Rate':>8}   {'Rows':>5}")
    print("   " + "-" * 32)
    for _, r in date_stats.iterrows():
        print(f"   {str(r['date']):<15} {r['resolution_rate_%']:>7.1f}%  {int(r['count']):>5}")


# ============================================================
# STEP 5 — CHART: Resolution trend over time
# ============================================================

print("\n" + "=" * 60)
print("STEP 5 — Generating resolution trend chart")
print("=" * 60)

if DATE_COL is None or DATE_COL not in df.columns:
    print("date column not found — skipping chart.")
else:
    try:
        df["_date_parsed"] = pd.to_datetime(df[DATE_COL], errors="coerce")
        trend_df = df.dropna(subset=["_date_parsed"]).copy().sort_values("_date_parsed")

        daily = (
            trend_df.groupby("_date_parsed")["label"]
            .apply(lambda x: (x == "POSITIVE").sum() / len(x) * 100)
            .reset_index()
        )
        daily.columns = ["date", "resolution_rate"]

        fig, ax = plt.subplots(figsize=(12, 5))

        # Main trend line
        ax.plot(
            daily["date"], daily["resolution_rate"],
            marker="o", linewidth=2.2, color="#2563EB",
            markersize=7, markerfacecolor="white", markeredgewidth=2.2,
            zorder=3,
        )
        # Shaded area under the line
        ax.fill_between(
            daily["date"], daily["resolution_rate"],
            alpha=0.12, color="#2563EB",
        )

        # Average reference line
        avg = daily["resolution_rate"].mean()
        ax.axhline(
            avg, color="#DC2626", linestyle="--", linewidth=1.2, alpha=0.75,
            label=f"Average  {avg:.1f}%",
        )

        # Annotate each point with its value
        for _, row in daily.iterrows():
            ax.annotate(
                f"{row['resolution_rate']:.0f}%",
                xy=(row["date"], row["resolution_rate"]),
                xytext=(0, 9), textcoords="offset points",
                ha="center", fontsize=8, color="#1e40af",
            )

        ax.set_title("Chatbot Resolution Rate Over Time", fontsize=14, fontweight="bold", pad=14)
        ax.set_xlabel("Date", fontsize=11)
        ax.set_ylabel("Resolution Rate (%)", fontsize=11)
        ax.set_ylim(0, 115)
        ax.grid(True, linestyle="--", alpha=0.4, zorder=0)
        ax.xaxis.set_major_formatter(mdates.DateFormatter("%b %d"))
        ax.legend(fontsize=10)
        fig.autofmt_xdate(rotation=35)
        plt.tight_layout()
        plt.savefig(CHART_OUTPUT, dpi=150, bbox_inches="tight")
        plt.close()
        print(f"Chart saved → '{CHART_OUTPUT}'")
    except Exception as exc:
        print(f"Chart generation failed: {exc}")

print("\n" + "=" * 60)
print("ALL DONE")
print(f"  Classified CSV : {OUTPUT_CSV}")
print(f"  Trend chart    : {CHART_OUTPUT}")
print("=" * 60)
