# CV Screening Tool — Setup & User Guide

## What you get

| File | Purpose |
|---|---|
| `app.py` | The full Streamlit application |
| `requirements.txt` | Python library dependencies |
| `SETUP_GUIDE.md` | This guide |

---

## Step 1 — Install Python

1. Go to https://www.python.org/downloads/ and download **Python 3.11** or newer.
2. During installation, **tick the box** that says _"Add Python to PATH"_ — this is important.
3. Click **Install Now** and wait for it to finish.

To verify, open a terminal (Command Prompt on Windows, Terminal on Mac) and type:
```
python --version
```
You should see something like `Python 3.11.x`.

---

## Step 2 — Copy the app files to a folder

Create a folder on your computer, for example:

- **Windows:** `C:\CVScreener\`
- **Mac/Linux:** `~/CVScreener/`

Copy both `app.py` and `requirements.txt` into that folder.

---

## Step 3 — Install the required libraries

Open a terminal, navigate to your folder, and run:

```bash
cd C:\CVScreener
pip install -r requirements.txt
```

This will install Streamlit and all other dependencies. It only needs to be done once.

---

## Step 4 — Run the app

In the same terminal, run:

```bash
streamlit run app.py
```

Your browser will open automatically at **http://localhost:8501** and the app will be ready to use.

To stop the app, press `Ctrl + C` in the terminal.

---

## Step 5 — Create a desktop shortcut (so HR can open it easily)

### Windows

1. Right-click on your Desktop → **New → Shortcut**
2. In the location field, enter:
   ```
   cmd /k "cd /d C:\CVScreener && streamlit run app.py"
   ```
3. Click **Next**, name it `CV Screener`, click **Finish**.
4. Double-clicking the shortcut will open a terminal and launch the app in your browser.

> **Tip:** To give it a nicer icon, right-click the shortcut → Properties → Change Icon → browse for an icon file.

### Mac

1. Open **Script Editor** (search for it with Spotlight).
2. Paste the following:
   ```applescript
   tell application "Terminal"
       do script "cd ~/CVScreener && streamlit run app.py"
       activate
   end tell
   ```
3. Go to **File → Export**, set the format to **Application**, and save it to your Desktop as `CV Screener`.
4. Double-clicking that app will open Terminal and launch the Streamlit app in your browser.

---

## How the Scoring Logic Works

The tool uses **keyword matching** — a simple and transparent approach ideal for an MVP.

### The process

1. **Criteria list** — HR defines a set of keywords and short phrases in the sidebar (e.g., `Python`, `5 years experience`, `report writing`). These can be edited at any time.

2. **Text extraction** — When CVs are uploaded, the tool extracts all the raw text from PDFs (using `pdfplumber`) and Word files (using `python-docx`).

3. **Matching** — For each CV, the tool checks whether each keyword appears anywhere in the extracted text. Matching is **case-insensitive** (so `Python` matches `python`, `PYTHON`, etc.).

4. **Score calculation:**
   ```
   Match Score (%) = (Number of matched keywords / Total keywords) × 100
   ```

5. **Recommendation label:**
   - ✅ **Strong match** — Score ≥ 70%
   - 🟡 **Moderate match** — Score ≥ 40%
   - ❌ **Weak match** — Score < 40%

6. **Ranking** — Candidates are sorted from highest to lowest score.

### Strengths of this approach
- Fully transparent — HR can see exactly which keywords matched and which didn't.
- Fast — processes dozens of CVs in seconds.
- No AI or internet connection required.

### Known limitations
- **No semantic understanding** — "extensive data analysis background" will not match the keyword `data analysis` if the phrase doesn't appear literally.
- **No synonym handling** — `lead` and `led` are treated as different keywords.
- **Keyword quality matters** — If the criteria list is poor, the scores will be poor. Garbage in, garbage out.

---

## Future Improvements (Suggested Roadmap)

Once the MVP has been piloted with HR, consider the following enhancements:

### Phase 2 — Smarter matching
- **Fuzzy matching** (using `rapidfuzz`) to catch near-matches, plurals, and typos.
- **Synonym expansion** — map `led` → `lead`, `managed` → `management`, etc.
- **Stemming/lemmatization** using `nltk` or `spacy`.

### Phase 3 — AI-based semantic matching
- Use a local embedding model (e.g., `sentence-transformers`) to compute semantic similarity between the ToR and each CV — no cloud required.
- Or integrate an LLM API (e.g., Claude, GPT-4o) to produce structured summaries and justifications for each candidate.

### Phase 4 — Candidate intelligence
- **Auto-generated candidate summary** — a 3-sentence profile extracted from the CV.
- **Experience timeline** — automatically detect years of experience from dates mentioned.
- **Red-flag detection** — gaps in employment, mismatched education, etc.

### Phase 5 — Fairness & compliance
- **Bias check** — flag criteria that may introduce unconscious bias (e.g., specific university names, age indicators).
- **Anonymisation mode** — strip names and photos before scoring.
- **Audit trail** — log who ran which screening and when, for HR compliance.

### Phase 6 — Integration
- Connect directly to your HR system or ATS (Applicant Tracking System).
- Email shortlisted candidates automatically.
- Export directly to SharePoint or Google Drive.

---

*Built with Streamlit · pdfplumber · python-docx · pandas · openpyxl*
