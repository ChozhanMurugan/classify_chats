# Chatbot Conversation Classifier & Analytics

A small Python pipeline that reads chatbot conversation logs (CSV or Excel),
classifies each conversation as **POSITIVE** (bot helped) or **NEGATIVE**
(bot failed) using a hybrid keyword + Azure OpenAI approach, and produces a
polished Excel performance report and a Word write-up.

---

## What's in this repo

| File | Purpose |
|---|---|
| `classify_chats.py` | Main pipeline. Parses the input file, classifies every row, writes `classified_chats.csv`, and renders a trend chart. |
| `generate_analytics.py` | Reads `classified_chats.csv` and produces a multi-sheet Excel dashboard (`chatbot_performance_report_<date>.xlsx`). |
| `write_writeup.py` | Generates a formatted Word document (`chatbot_app_writeup.docx`) describing the architecture. |
| `requirements.txt` | Python dependencies. |

Output files (created when you run the scripts):

- `classified_chats.csv` — per-row classification
- `resolution_trend.png` — daily resolution-rate chart
- `chatbot_performance_report_YYYY-MM-DD.xlsx` — Excel dashboard
- `chatbot_app_writeup.docx` — architecture write-up

---

## Prerequisites

- **Windows, macOS, or Linux**
- **Python 3.9 – 3.12** (`python --version` to check)
- ~1 GB free disk space (PyTorch CPU wheel is ~200 MB)
- An **Azure OpenAI** resource with a deployed chat model (e.g. `gpt-4o`).
  *Optional* — without it, the script falls back to a rule-based labeller, but
  classifications will be less accurate.

---

## 1. Get the code

```powershell
git clone <your-repo-url> classify_chats
cd classify_chats
```

If you received the project as a zip, just unzip it and `cd` into the folder.

---

## 2. Create a virtual environment

### Windows (PowerShell)

```powershell
python -m venv .venv
Set-ExecutionPolicy -Scope Process -ExecutionPolicy RemoteSigned
.\.venv\Scripts\Activate.ps1
```

### macOS / Linux (bash)

```bash
python3 -m venv .venv
source .venv/bin/activate
```

You should now see `(.venv)` at the start of your shell prompt.

---

## 3. Install dependencies

```powershell
python -m pip install --upgrade pip
pip install -r requirements.txt
pip install python-docx
```

> `python-docx` is only needed if you intend to run `write_writeup.py`.
> `requirements.txt` already covers `pandas`, `openpyxl`, `transformers`,
> `torch`, `matplotlib`, and `openai`.

**Tip — smaller PyTorch install (CPU only):** if you don't have a GPU, install
the CPU-only build to save ~1.5 GB:

```powershell
pip install torch --index-url https://download.pytorch.org/whl/cpu
```

---

## 4. Configure Azure OpenAI

The classifier uses Azure OpenAI in **Layer 2** (semantic classification of
ambiguous responses). Without it, the script still runs but uses a coarser
fallback.

### 4.1  Create / find your resource

1. Sign in to the [Azure Portal](https://portal.azure.com).
2. Open your **Azure OpenAI** resource (or create one: *Create a resource → AI + Machine Learning → Azure OpenAI*).
3. Click **Keys and Endpoint** in the left menu. You'll need:
   - **Endpoint** — looks like `https://my-org.openai.azure.com/`
   - **Key 1** — a long alphanumeric string
4. Click **Model deployments** → **Manage Deployments**. Either create a new
   deployment of a chat model (recommended: `gpt-4o` or `gpt-4o-mini`) or note
   the **Deployment name** of an existing one. The deployment name is what the
   script uses, *not* the underlying model name.

### 4.2  Set the four environment variables

The script reads these four variables at startup:

| Variable | Example | Required |
|---|---|---|
| `AZURE_OPENAI_ENDPOINT` | `https://my-org.openai.azure.com` | yes |
| `AZURE_OPENAI_API_KEY` | `abcd1234...` | yes |
| `AZURE_OPENAI_DEPLOYMENT` | `gpt-4o` | yes (defaults to `gpt-4o`) |
| `AZURE_OPENAI_API_VERSION` | `2024-02-01` | optional |

#### Windows (PowerShell) — current session only

```powershell
$env:AZURE_OPENAI_ENDPOINT   = "https://my-org.openai.azure.com"
$env:AZURE_OPENAI_API_KEY    = "your-api-key-here"
$env:AZURE_OPENAI_DEPLOYMENT = "gpt-4o"
$env:AZURE_OPENAI_API_VERSION = "2024-02-01"
```

#### Windows — persist across sessions

```powershell
setx AZURE_OPENAI_ENDPOINT   "https://my-org.openai.azure.com"
setx AZURE_OPENAI_API_KEY    "your-api-key-here"
setx AZURE_OPENAI_DEPLOYMENT "gpt-4o"
setx AZURE_OPENAI_API_VERSION "2024-02-01"
```

> Close and re-open the terminal after `setx` for the variables to be visible.

#### macOS / Linux (bash / zsh)

```bash
export AZURE_OPENAI_ENDPOINT="https://my-org.openai.azure.com"
export AZURE_OPENAI_API_KEY="your-api-key-here"
export AZURE_OPENAI_DEPLOYMENT="gpt-4o"
export AZURE_OPENAI_API_VERSION="2024-02-01"
```

Add those lines to `~/.bashrc` or `~/.zshrc` to make them permanent.

### 4.3  Verify it picked up the credentials

When you run the script you should see:

```
[Azure OpenAI] Client initialised — deployment: gpt-4o
```

If instead you see `Credentials not set — Layer 2 will fall back…`, the
environment variables aren't visible to your terminal session. Re-check the
spelling and re-open the shell.

> **Never commit your key.** Don't paste it into the source files. Keep it in
> environment variables (or a local `.env` ignored by git).

---

## 5. Drop your input file in place

Put your conversation export (CSV **or** XLSX) next to `classify_chats.py`,
then open `classify_chats.py` and update line ~31:

```python
INPUT_FILE = os.path.join(SCRIPT_DIR, "May to june chats.xlsx")
```

The file must contain at least:

- a column with the conversation log (auto-detected; commonly named
  `conversation_log` and containing JSON like `{"frontend_data":[…]}`)
- a date column (auto-detected; commonly `created_date`)

---

## 6. Run the pipeline

With the virtual environment activated:

```powershell
# Step 1 — classify
python classify_chats.py

# Step 2 — build the Excel dashboard
python generate_analytics.py

# Step 3 — (optional) generate the Word write-up
python write_writeup.py
```

Each script prints its progress and the path of the file it just wrote.

---

## Troubleshooting

| Symptom | Fix |
|---|---|
| `Activate.ps1 cannot be loaded because running scripts is disabled` | Run `Set-ExecutionPolicy -Scope Process -ExecutionPolicy RemoteSigned` first. |
| `ModuleNotFoundError: No module named 'docx'` | `pip install python-docx` (note: the package is `python-docx`, the import is `docx`). |
| `[Azure OpenAI] Credentials not set` despite setting env vars | You set them in a different shell. Re-open the terminal, or use `$env:VAR` in the *same* session. After `setx`, always open a fresh terminal. |
| `to_datetime() got an unexpected keyword argument 'infer_datetime_format'` | You're on pandas ≥ 2.2. Already patched in `classify_chats.py`; pull latest. |
| `PermissionError` when writing the xlsx report | Close the file in Excel — Excel locks open workbooks. |
| Input file not found | Confirm the filename and extension exactly match `INPUT_FILE` in `classify_chats.py` (Windows is case-insensitive but spaces matter). |
| Truncated-cell warning in Step 1 | Excel limits cell text to ~255 chars when saved a certain way. The script automatically falls back to regex parsing — no action needed. |

---

## Project layout after a successful run

```
classify_chats/
├── .venv/
├── classify_chats.py
├── generate_analytics.py
├── write_writeup.py
├── requirements.txt
├── README.md
├── <your input>.xlsx
├── classified_chats.csv               ← created by step 1
├── resolution_trend.png               ← created by step 1
├── chatbot_performance_report_<date>.xlsx   ← created by step 2
└── chatbot_app_writeup.docx           ← created by step 3
```

---

## License / contact

Internal tool — contact the project owner before redistributing.
