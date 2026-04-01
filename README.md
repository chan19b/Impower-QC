# Impower Smart Assist QC Tool

Compares AI-generated answers (Auralis Smart Assist) with human agent replies on Jira tickets. Analyzes citation quality, detects failure patterns, and produces an Excel report with quality metrics and charts.

## First-Time Setup (one-time only)

### 1. Install Python Dependencies

Open Terminal and run:

```bash
cd "/Users/cb19/Documents/MyProjects/Impower QC"
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

### 2. Configure Credentials

Copy the example env file and fill in your credentials:

```bash
cp .env.example .env
```

Edit `.env` with your values:

| Variable | Description |
|----------|-------------|
| `JIRA_EMAIL` | Your Atlassian email (e.g., `cs@auralis.ai`) |
| `JIRA_API_TOKEN` | Jira API token from https://id.atlassian.com/manage-profile/security/api-tokens |
| `AURALIS_BEARER_TOKEN` | Bearer token from Auralis dashboard (see note below) |

> **Note:** The Auralis bearer token expires periodically. If you get authentication errors, log into https://app.auralis.ai, open DevTools (F12), go to Network tab, click any API call, and copy the `authorization` header value (without the "Bearer " prefix).

---

## Running the Program

### Step 1: Open Terminal

- Press `Cmd + Space`, type **Terminal**, and press Enter
- Or open Terminal from **Applications > Utilities > Terminal**

### Step 2: Run

```bash
smartqc
```

Run from anywhere — no need to `cd` into the project folder or activate the virtual environment.

> `smartqc` is a shortcut alias added to your shell. Alternatively:
> ```bash
> python3 "/Users/cb19/Documents/MyProjects/Impower QC/smart_assist_qc.py"
> ```

### Step 3: Choose a date range

```
📅 Select date range:
  1. Today
  2. Yesterday
  3. Custom date range

Enter choice (1/2/3):
```

- Type `1`, `2`, or `3` and press Enter
- If you choose `3`, enter start and end dates in `DD-MM-YYYY` format (e.g., `31-03-2026`)

### Step 4: Choose to create or update a file

```
📁 File options:
  1. Create new file
  2. Update existing file

Enter choice (1/2):
```

- Type `1` to create a new Excel file. A default path under `reports/` is provided — press Enter to accept or type a custom path.
- Type `2` to append to an existing file, then enter the full file path.

### Step 5: Wait for processing

The program will automatically:

1. Fetch all Jira tickets in the selected date range
2. Concurrently scan each ticket for Smart Assist (AI) data on Auralis
3. For each ticket with AI data, fetch the human agent's reply from Jira comments
4. Match each AI answer to the correct corresponding human reply (supports multi-turn conversations)
5. Analyze AI citations from the knowledge base for relevance and faithfulness
6. Translate questions and answers to English via Google Translate
7. Compare and score using the original language for accuracy (English shown in output)
8. Detect failure categories (query mismatch, missing chain-of-thought, human intervention needed)
9. Save everything to the Excel file with charts

---

## Full Example Session

```
$ smartqc

============================================================
  Impower Smart Assist QC Tool
============================================================

📅 Select date range:
  1. Today
  2. Yesterday
  3. Custom date range

Enter choice (1/2/3): 3
Start date (DD-MM-YYYY): 31-03-2026
End date (DD-MM-YYYY): 31-03-2026

📁 File options:
  1. Create new file
  2. Update existing file

Enter choice (1/2): 1
Save to (default: /Users/cb19/Documents/MyProjects/Impower QC/reports/SmartAssist_QC_20260401_115447.xlsx):

🔍 Searching Jira tickets from 2026-03-31 to 2026-03-31...
  Fetched 58 ticket keys...(done)
  Total: 58 tickets in date range

🔍 Scanning 58 tickets for Smart Assist data (concurrent)...
  Checked 58/58 tickets, found 11 with Smart Assist
  ✅ Scan complete: 11 tickets with Smart Assist data out of 58

🔄 Processing 11 Smart Assist tickets...
  📋 IMS-28212: Eigentümerwechsel Hausgeldabrechnung... 1 pair(s), translating... avg score: 4.0/10
  📋 IMS-28186: Dringend: Probleme mit Daueraufträgen... 4 pair(s), translating... avg score: 2.5/10
  📋 IMS-28178: SEPA Formular erstellen ohne offene Posten... 1 pair(s), translating... avg score: 5.0/10
  ...

📊 Generating Excel with 11 entries...

✅ Report saved to: /Users/cb19/Documents/MyProjects/Impower QC/reports/SmartAssist_QC_20260401_115447.xlsx
   11 new entries | 11 total in file
📈 Charts tab updated with quality metrics
```

---

## Output Excel Structure

### Tab 1: QC Report

| Column | Description |
|--------|-------------|
| S.No | Serial number |
| Ticket ID | Clickable link to Jira ticket (e.g., IMS-28178) |
| Question (English) | Customer question translated to English |
| AI Answer (English) | Smart Assist AI answer translated to English |
| Human Agent Answer (English) | Human agent reply translated to English |
| Confidence Score (1-10) | How close the AI answer matches the human answer |
| Failure Category | What went wrong (see categories below) |
| Citation Count | Number of knowledge base articles the AI used |
| Source Relevance (1-10) | How well the citations match the question |
| AI Faithfulness (1-10) | How grounded the AI answer is in its citations |
| Citation Analysis | Human-readable assessment of citation quality and source titles |
| Differences | Key differences between AI and human answers |
| Improvements | Suggested improvements for AI training |

> All scoring and comparison is done in the **original language** for accuracy. Only the display columns show English translations.

**Confidence Score Color Coding:**
- Green (8-10): High quality, AI answer closely matches human
- Yellow (5-7): Moderate quality, some differences
- Red (1-4): Low quality, significant differences

**Row Highlighting:**
- Yellow row: Customer question is a **feature request**
- Orange row: **Human intervention required** — agent needed to check internal systems/account data

### Tab 2: Charts & Analysis

**Charts:**
- **Quality Distribution Pie Chart** — High / Medium / Low breakdown
- **Confidence Score Bar Chart** — Distribution of scores 1-10
- **Key Issue Categories Bar Chart** — The 4 tracked failure types
- **Detailed Failure Breakdown Bar Chart** — All granular failure categories

**Key Issue Summary Table (with counts and percentages):**

| Category | Description |
|----------|-------------|
| Query/Question Failing | AI picked up a keyword but answered a different topic. Detected by comparing question keywords against citations and the AI answer — if the knowledge base articles retrieved don't match the question, or the human addresses the question better than the AI. |
| Chain of Thought Missing | AI answer is heavy on polite filler ("thank you for your inquiry", "I understand that...") but light on actionable content and reasoning. |
| Human Intervention Required | The human agent referenced specific account/system data (e.g., "I checked your account", "after reviewing internally") that AI cannot access. |
| Bad Answers (Score <= 3) | AI answer significantly differs from what the human agent replied — may need retraining on this topic. |

### Tab 3: Flagged Issues

Contains **only** the rows that fall under the three key failure categories, extracted from the main QC Report for easy review.

| Column | Description |
|--------|-------------|
| S.No | Serial number within flagged issues |
| Ticket ID | Clickable link to Jira ticket |
| Issue Type | Which failure category applies to this row |
| Question (English) | Customer question |
| AI Answer (English) | Smart Assist AI answer |
| Human Agent Answer (English) | Human agent reply |
| Confidence Score (1-10) | AI vs human answer similarity |
| Failure Category | Full failure classification |
| Citation Analysis | Citation quality assessment |
| Differences | Key differences |
| Improvements | Suggested improvements |

**Issue Type Color Coding:**
- Red: **Query/Question Failing** — AI misunderstood the question or retrieved wrong knowledge base articles
- Yellow: **Chain of Thought Missing** — AI answer is filler-heavy with weak reasoning
- Orange: **Human Intervention Required** — agent needed to check internal systems/account data

---

## How Scoring Works

The confidence score (1-10) combines three signals:

1. **Keyword overlap** (50%) — How many meaningful keywords are shared between AI and human answers
2. **Sequence similarity** (30%) — How structurally similar the two answers are
3. **Length ratio** (20%) — Penalizes extreme differences in answer length

A **citation bonus** (+1 or +2) is added when:
- Citations are relevant to the question (source relevance >= 0.15)
- AI answer is grounded in the citations (faithfulness >= 0.30)

---

## Troubleshooting

| Issue | Solution |
|-------|----------|
| `Jira authentication failed` | Check `JIRA_EMAIL` and `JIRA_API_TOKEN` in `.env` |
| `Auralis authentication failed` | Refresh `AURALIS_BEARER_TOKEN` from browser DevTools |
| `No tickets found` | Try a wider date range |
| `No Smart Assist data` | Only tickets where Auralis AI was used will appear |
| `No human replies yet` | Tickets where the agent hasn't replied are skipped |
| `Translation failed` | Google Translate may rate-limit; wait and retry |
| `ModuleNotFoundError` | Re-run the first-time setup steps above |
