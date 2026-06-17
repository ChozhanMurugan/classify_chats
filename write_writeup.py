"""
One-off script — generates chatbot_app_writeup.docx
"""
import os
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

SCRIPT_DIR  = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DOCX = os.path.join(SCRIPT_DIR, "chatbot_app_writeup.docx")

doc = Document()

# ── Page margins ──────────────────────────────────────────────────────────────
for section in doc.sections:
    section.top_margin    = Inches(1.0)
    section.bottom_margin = Inches(1.0)
    section.left_margin   = Inches(1.2)
    section.right_margin  = Inches(1.2)


# ── Style helpers ─────────────────────────────────────────────────────────────
def heading(text, level=1):
    p = doc.add_heading(text, level=level)
    run = p.runs[0] if p.runs else p.add_run(text)
    run.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
    return p


def body(text):
    p = doc.add_paragraph(text)
    p.paragraph_format.space_after = Pt(6)
    for run in p.runs:
        run.font.size = Pt(11)
    return p


def bullet(text, level=0):
    p = doc.add_paragraph(text, style="List Bullet")
    p.paragraph_format.left_indent = Inches(0.3 + level * 0.25)
    p.paragraph_format.space_after = Pt(3)
    return p


def note_box(text):
    """Shaded paragraph used as an info box."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after  = Pt(6)
    run = p.add_run(text)
    run.font.size  = Pt(10)
    run.font.italic = True
    run.font.color.rgb = RGBColor(0x44, 0x44, 0x44)
    # light blue shading on the paragraph
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), "D9E2F3")
    pPr.append(shd)
    return p


def hr():
    doc.add_paragraph("─" * 80)


# ══════════════════════════════════════════════════════════════════════════════
# TITLE
# ══════════════════════════════════════════════════════════════════════════════
title = doc.add_heading("Chatbot Performance Analytics — Application Write-Up", 0)
for run in title.runs:
    run.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
doc.add_paragraph()

# ══════════════════════════════════════════════════════════════════════════════
# 1. PURPOSE
# ══════════════════════════════════════════════════════════════════════════════
heading("1. Purpose")
body(
    "This application was built to evaluate how effectively the company chatbot is "
    "resolving user queries. Raw conversation data is exported from the chatbot platform "
    "and fed into a two-stage Python pipeline that classifies each conversation as either "
    "POSITIVE (the bot gave a useful, informative answer) or NEGATIVE (the bot failed to "
    "help the user). The results are then compiled into a clean Excel performance report "
    "for stakeholder review."
)

# ══════════════════════════════════════════════════════════════════════════════
# 2. HOW IT WORKS — OVERVIEW
# ══════════════════════════════════════════════════════════════════════════════
heading("2. How It Works — Overview")
body(
    "The application is split into two Python scripts that run in sequence:"
)
bullet("classify_chats.py  — parses and classifies each conversation")
bullet("generate_analytics.py  — reads the classification output and builds the Excel report")
doc.add_paragraph()
body(
    "Input:   chats.xlsx  (raw export from the chatbot platform)\n"
    "Output:  classified_chats.csv  +  chatbot_performance_report.xlsx"
)

# ── Pipeline diagram (text-based) ─────────────────────────────────────────────
doc.add_paragraph()
note_box(
    "Pipeline:  chats.xlsx  →  [Step 1: Parse]  →  [Step 2A: Keyword Rules]  →  "
    "[Step 2B: Heuristic Scorer]  →  classified_chats.csv  →  [Analytics]  →  "
    "chatbot_performance_report.xlsx"
)
doc.add_paragraph()

# ══════════════════════════════════════════════════════════════════════════════
# 3. STEP-BY-STEP BREAKDOWN
# ══════════════════════════════════════════════════════════════════════════════
heading("3. Step-by-Step Breakdown")

heading("Step 1 — Parsing the Conversation Log", level=2)
body(
    "Each row in the input file contains a conversation_log column that stores the full "
    "chat history as a JSON string. The parser extracts two things from this: the bot's "
    "final response text and the list of user questions asked during the conversation."
)
body(
    "Because the data comes from an Excel export, some cells are truncated at 255 characters, "
    "leaving the JSON incomplete. To handle this, the parser uses a two-attempt strategy:"
)
bullet("Attempt 1: standard json.loads() with control-character sanitisation.")
bullet("Attempt 2 (fallback): regex extraction of key-value pairs from the raw string, "
       "tolerating broken or cut-off JSON.")
body(
    "This makes the parser robust to the limitations of the source export format without "
    "requiring any changes to how the data is pulled."
)
doc.add_paragraph()

heading("Step 2A — Layer 1: Keyword Rules", level=2)
body(
    "The first classification layer applies a fast keyword scan against the bot's response "
    "text. A curated list of ten phrases that reliably indicate a failed or confused response "
    "is checked:"
)
for kw in [
    "sorry", "rephrase", "i don't understand", "could you clarify",
    "unfortunately", "i'm not able to", "can you elaborate",
    "i didn't get that", "i cannot", "please try again",
]:
    bullet(f'"{kw}"', level=1)
body(
    "If any of these phrases appear in the bot's response, the conversation is immediately "
    "labelled NEGATIVE with a confidence of 1.0 and the matched keyword is recorded. "
    "Rows with an empty bot response are also labelled NEGATIVE at this stage. "
    "This layer handles the majority of clear-cut failures quickly, without the cost of "
    "heavier inference."
)
doc.add_paragraph()

heading("Step 2B — Layer 2: Heuristic Scorer", level=2)
body(
    "Conversations that passed through Layer 1 without being flagged as negative still need "
    "a verdict. These are scored by a local heuristic classifier that analyses the content "
    "and structure of the bot's response using weighted text features."
)
body("The scorer considers:")
bullet("Response length — longer responses tend to contain more actionable content.")
bullet("Positive signal phrases — e.g. 'you can', 'navigate to', 'click on', 'follow these steps', "
       "'here is how', numbered instructions. Each hit adds to the score.")
bullet("Negative signal phrases — e.g. 'not sure', 'out of scope', 'as an AI', 'cannot help'. "
       "Each hit penalises the score.")
bullet("Presence of numbered steps — a strong positive indicator that the bot gave a structured answer.")
body(
    "The scorer starts from a slightly sub-neutral baseline (0.45) to err on the side of "
    "caution — a response needs to demonstrate clear positive signals to be classified as "
    "POSITIVE. The final score is clamped between 0.0 and 1.0 and stored as the confidence "
    "value. Scores above 0.5 are labelled POSITIVE; at or below are NEGATIVE."
)
doc.add_paragraph()

heading("Step 3 — Output: classified_chats.csv", level=2)
body(
    "After both layers have run, the enriched dataset is saved as classified_chats.csv. "
    "Four new columns are added to the original data:"
)
bullet("bot_response     — the extracted last bot message")
bullet("label            — POSITIVE or NEGATIVE")
bullet("confidence       — numeric score (0.0–1.0)")
bullet("triggered_keyword — the keyword that fired Layer 1, or blank for Layer 2 cases")
doc.add_paragraph()

heading("Step 4 — Analytics Report", level=2)
body(
    "generate_analytics.py reads classified_chats.csv and produces "
    "chatbot_performance_report.xlsx — a six-sheet Excel workbook with embedded charts:"
)
bullet("Dashboard          — KPI cards and summary charts")
bullet("Resolution Trend   — daily resolution rate over the reporting period")
bullet("Failure Analysis   — keyword frequency table and bar chart")
bullet("Confidence Analysis — score distribution across confidence buckets")
bullet("User Breakdown     — per-user resolution rates, colour-coded")
bullet("Raw Data           — full cleaned dataset with label highlighting")

# ══════════════════════════════════════════════════════════════════════════════
# 4. WHY A HEURISTIC APPROACH
# ══════════════════════════════════════════════════════════════════════════════
heading("4. Why a Heuristic Approach Was Used")
body(
    "The ideal solution for classifying natural language responses is a pre-trained NLP model "
    "using zero-shot or fine-tuned inference. The original design included exactly this — "
    "the model typeform/distilbart-mnli-12-3 was selected for its strong zero-shot "
    "classification performance and reasonable size."
)
body(
    "However, downloading pre-trained models from Hugging Face requires outbound internet "
    "access to external model repositories (huggingface.co). This is currently blocked by "
    "corporate network policy, which prevents the transformers library from pulling the "
    "model weights at runtime."
)
body(
    "As a result, the NLP layer was replaced with the local heuristic scorer described above. "
    "The heuristic approach has no external dependencies, runs instantly on any machine, and "
    "produces reasonable results for this dataset. Its limitations are that it relies on "
    "curated signal phrases and cannot generalise to phrasing patterns it was not built for."
)

note_box(
    "Note: The heuristic scorer is a deliberate temporary solution. It can be swapped out "
    "for the NLP model in a single function replacement once the network restriction is lifted — "
    "no other part of the pipeline would need to change."
)
doc.add_paragraph()

# ══════════════════════════════════════════════════════════════════════════════
# 5. UPGRADING TO THE NLP APPROACH
# ══════════════════════════════════════════════════════════════════════════════
heading("5. Upgrading to the NLP Approach (Future Work)")
body(
    "Once the corporate network restriction is resolved — either by whitelisting "
    "huggingface.co, using an internal model registry, or pre-downloading the weights "
    "to a shared network drive — the heuristic scorer can be replaced with a proper "
    "zero-shot NLP classifier. The integration point is the heuristic_classify() function "
    "in classify_chats.py."
)
body("The intended replacement approach:")
bullet(
    "Load the model once at startup using the transformers library: "
    "pipeline('zero-shot-classification', model='typeform/distilbart-mnli-12-3')"
)
bullet(
    "Pass each bot response to the pipeline with two candidate labels: "
    "'helpful and informative answer' vs 'unhelpful or confused response'."
)
bullet(
    "Use the returned confidence scores directly as the classification output — "
    "no threshold tuning required for initial deployment."
)
body(
    "This approach would eliminate dependency on curated keyword lists, handle novel "
    "phrasing and multilingual responses, and produce calibrated confidence scores "
    "backed by a model trained on millions of documents."
)

# ══════════════════════════════════════════════════════════════════════════════
# 6. FILES & DEPENDENCIES
# ══════════════════════════════════════════════════════════════════════════════
heading("6. Files & Dependencies")
body("Project files:")
bullet("classify_chats.py           — classification pipeline")
bullet("generate_analytics.py       — Excel report generator")
bullet("chats.xlsx                  — raw input (chatbot export)")
bullet("classified_chats.csv        — output of the classifier")
bullet("chatbot_performance_report.xlsx  — final analytics report")
doc.add_paragraph()
body("Python dependencies (see requirements.txt):")
for pkg in ["pandas", "openpyxl", "matplotlib", "transformers (future — requires network)"]:
    bullet(pkg, level=1)

hr()
note_box("This document was auto-generated alongside the analytics pipeline.")

doc.save(OUTPUT_DOCX)
print(f"Write-up saved → {OUTPUT_DOCX}")
