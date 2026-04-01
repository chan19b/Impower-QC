#!/usr/bin/env python3
# ── Auto-activate venv if not already active ───────────────────────────────────
import os as _os, sys as _sys, subprocess as _sp, site as _site
_sd = _os.path.dirname(_os.path.abspath(__file__))
_venv_site = _os.path.join(_sd, "venv", "lib")
if _os.path.isdir(_venv_site) and not any("Impower QC/venv" in p for p in _site.getsitepackages()):
    _vp = _os.path.join(_sd, "venv", "bin", "python3")
    _sys.exit(_sp.call([_vp] + _sys.argv))
# ───────────────────────────────────────────────────────────────────────────────
"""
Impower Smart Assist QC Tool
Compares AI-generated answers (Auralis) with human agent replies (Jira)
and produces an Excel report with quality metrics and charts.
"""

import os
import sys
import re
import urllib.parse
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta
from difflib import SequenceMatcher

import requests
from requests.auth import HTTPBasicAuth
from dotenv import load_dotenv
import html2text
from deep_translator import GoogleTranslator
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.utils import get_column_letter

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
load_dotenv(os.path.join(SCRIPT_DIR, ".env"))

# ── Configuration ──────────────────────────────────────────────────────────────

JIRA_BASE_URL = os.getenv("JIRA_BASE_URL", "https://impower.atlassian.net")
JIRA_EMAIL = os.getenv("JIRA_EMAIL")
JIRA_API_TOKEN = os.getenv("JIRA_API_TOKEN")
JIRA_PROJECT_KEY = os.getenv("JIRA_PROJECT_KEY", "IMS")

AURALIS_API_URL = os.getenv("AURALIS_API_URL", "https://ae-backend-dashboard-service-prod.api.auralis.ai")
AURALIS_WIDGET_ID = os.getenv("AURALIS_WIDGET_ID", "37df8f35-774c-47fe-b89f-5e5dcf215d14")
AURALIS_BEARER_TOKEN = os.getenv("AURALIS_BEARER_TOKEN")

h2t = html2text.HTML2Text()
h2t.ignore_links = True
h2t.ignore_images = True
h2t.body_width = 0

# Reusable HTTP session for connection pooling
_jira_session = requests.Session()
_auralis_session = requests.Session()


# ── Helpers ────────────────────────────────────────────────────────────────────

def html_to_text(html_content: str) -> str:
    if not html_content:
        return ""
    text = h2t.handle(html_content)
    return re.sub(r"\n{3,}", "\n\n", text).strip()


def adf_to_text(adf_node: dict) -> str:
    if not adf_node:
        return ""
    text_parts = []
    if adf_node.get("type") == "text":
        text_parts.append(adf_node.get("text", ""))
    for child in adf_node.get("content", []):
        text_parts.append(adf_to_text(child))
    return "".join(text_parts)


def translate_to_english(text: str) -> str:
    if not text or len(text.strip()) < 5:
        return text
    try:
        # Translate in chunks of 4500 chars (Google Translate limit)
        chunks = [text[i:i+4500] for i in range(0, len(text), 4500)]
        translated = []
        for chunk in chunks:
            result = GoogleTranslator(source="auto", target="en").translate(chunk)
            translated.append(result if result else chunk)
        return " ".join(translated)
    except Exception as e:
        print(f"  ⚠ Translation failed: {e}")
        return text


def _extract_keywords(text: str) -> set:
    """Extract meaningful keywords (3+ chars) from text, lowercased."""
    stop_words = {
        "the", "and", "for", "are", "but", "not", "you", "all", "can", "had", "her",
        "was", "one", "our", "out", "has", "his", "how", "its", "may", "new", "now",
        "old", "see", "way", "who", "did", "get", "let", "say", "she", "too", "use",
        "this", "that", "with", "have", "from", "they", "been", "said", "each", "which",
        "their", "will", "other", "about", "many", "then", "them", "these", "some",
        "would", "make", "like", "into", "could", "time", "very", "when", "come",
        "your", "what", "there", "please", "thank", "thanks", "hello", "dear", "best",
        "regards", "kind", "sincerely", "also", "here", "just", "more", "should",
        "nach", "oder", "und", "die", "der", "das", "ein", "eine", "ist", "auf",
        "mit", "von", "den", "des", "dem", "sich", "dass", "auch", "noch", "wie",
        "bei", "nur", "als", "aber", "wird", "wir", "sie", "sind", "kann", "ich",
        "nicht", "werden", "bitte", "hallo", "guten", "vielen", "dank",
    }
    words = set(re.findall(r"\b[a-zäöüß]{3,}\b", text.lower()))
    return words - stop_words


def compute_confidence(ai_text: str, human_text: str) -> int:
    """
    Compare AI answer to human answer using multiple signals:
    1. Keyword overlap (semantic similarity proxy)
    2. Sequence similarity (structural similarity)
    3. Length ratio (completeness)
    Returns score 1-10.
    """
    if not ai_text or not human_text:
        return 0

    # Signal 1: Keyword overlap (weight: 50%)
    ai_kw = _extract_keywords(ai_text)
    human_kw = _extract_keywords(human_text)
    if ai_kw and human_kw:
        overlap = len(ai_kw & human_kw)
        union = len(ai_kw | human_kw)
        kw_score = overlap / union if union else 0
    else:
        kw_score = 0

    # Signal 2: Sequence similarity (weight: 30%)
    ai_clean = re.sub(r"\s+", " ", ai_text.lower().strip())
    human_clean = re.sub(r"\s+", " ", human_text.lower().strip())
    seq_score = SequenceMatcher(None, ai_clean[:2000], human_clean[:2000]).ratio()

    # Signal 3: Length ratio - penalize extreme differences (weight: 20%)
    len_ai = max(len(ai_text), 1)
    len_human = max(len(human_text), 1)
    len_ratio = min(len_ai, len_human) / max(len_ai, len_human)

    combined = (kw_score * 0.50) + (seq_score * 0.30) + (len_ratio * 0.20)
    return max(1, min(10, round(combined * 12)))


def analyze_citations(question: str, ai_text: str, citations: list) -> dict:
    """
    Analyze citation quality and AI faithfulness to sources.
    Returns dict with scores and notes.
    """
    if not citations:
        return {
            "citation_count": 0,
            "source_relevance": 0,
            "ai_faithfulness": 0,
            "citation_note": "No citations — AI answered without knowledge base sources",
        }

    q_kw = _extract_keywords(question)
    ai_kw = _extract_keywords(ai_text)

    # Combine all citation chunks into one text
    all_chunks = " ".join(c.get("chunk", "") for c in citations)
    citation_kw = _extract_keywords(all_chunks)

    # Source relevance: how well do citations match the question?
    if q_kw and citation_kw:
        source_relevance = len(q_kw & citation_kw) / len(q_kw)
    else:
        source_relevance = 0.0

    # AI faithfulness: how much of the AI answer is grounded in the citations?
    if ai_kw and citation_kw:
        ai_faithfulness = len(ai_kw & citation_kw) / len(ai_kw)
    else:
        ai_faithfulness = 0.0

    # Build note
    notes = []
    titles = [c.get("title", "Untitled") for c in citations]

    if source_relevance < 0.15:
        notes.append("Citations are poorly relevant to the question — AI may have retrieved wrong documents")
    elif source_relevance < 0.3:
        notes.append("Citations are partially relevant to the question")
    else:
        notes.append("Citations are relevant to the question")

    if ai_faithfulness < 0.15:
        notes.append("AI answer is mostly not grounded in its sources — possible hallucination")
    elif ai_faithfulness < 0.3:
        notes.append("AI answer is partially grounded in citations")
    else:
        notes.append("AI answer is well-grounded in its citation sources")

    notes.append(f"Sources: {'; '.join(titles[:3])}")

    return {
        "citation_count": len(citations),
        "source_relevance": max(1, min(10, round(source_relevance * 10))),
        "ai_faithfulness": max(1, min(10, round(ai_faithfulness * 10))),
        "citation_note": ". ".join(notes),
    }


def _detect_keyword_mismatch(question: str, ai_text: str, human_text: str, citations: list = None) -> bool:
    """
    Detect if AI picked up a keyword but missed the actual question.
    Checks:
    1. Whether citations fetched are relevant to the question (root cause)
    2. Whether human answer addresses the question better than AI does
    """
    q_kw = _extract_keywords(question)
    if not q_kw:
        return False

    # Check if citations are off-topic (wrong articles fetched)
    if citations:
        all_chunks = " ".join(c.get("chunk", "") for c in citations)
        cit_kw = _extract_keywords(all_chunks)
        if cit_kw:
            q_in_cit = len(q_kw & cit_kw) / len(q_kw)
            # Citations share very few keywords with the question — wrong docs fetched
            if q_in_cit < 0.12:
                return True

    # Check if human addresses the question better than AI
    ai_kw = _extract_keywords(ai_text)
    human_kw = _extract_keywords(human_text)
    q_in_ai = len(q_kw & ai_kw) / len(q_kw) if q_kw else 0
    q_in_human = len(q_kw & human_kw) / len(q_kw) if q_kw else 0
    return q_in_human > q_in_ai + 0.15


def _detect_human_intervention_needed(question: str, human_text: str) -> bool:
    """
    Detect if the human answer references specific account/data lookups
    that AI wouldn't have access to (checking systems, referencing specifics).
    """
    intervention_signals_en = [
        "i checked", "i looked", "i can see", "i have checked", "i verified",
        "in your account", "in your case", "for your property", "your ticket",
        "i spoke with", "i consulted", "after reviewing", "upon checking",
        "our team", "the developer", "i escalated", "i forwarded",
        "internally", "your specific", "on our end", "in the system",
    ]
    intervention_signals_de = [
        "ich habe geprüft", "ich habe nachgeschaut", "ich sehe", "bei ihnen",
        "in ihrem fall", "in ihrem konto", "rücksprache", "entwicklung",
        "intern", "weitergeleitet", "bei uns im system", "ich habe nachgefragt",
    ]
    h_lower = human_text.lower()
    return any(sig in h_lower for sig in intervention_signals_en + intervention_signals_de)


def _detect_filler_heavy(ai_text: str) -> bool:
    """
    Detect if AI answer is overly polite / filler-heavy with weak chain-of-thought.
    Checks ratio of polite filler to actual content.
    """
    filler_phrases = [
        "thank you for your", "i understand that", "i would be happy to",
        "i am happy to help", "please let me know", "if you have any",
        "do not hesitate", "feel free to", "i hope this helps",
        "we appreciate your", "thank you for reaching", "thank you for contacting",
        "i'm here to help", "glad to assist",
        "vielen dank für ihre", "ich verstehe", "ich freue mich",
        "zögern sie nicht", "bei weiteren fragen", "gerne helfen",
        "ich hoffe", "mit freundlichen grüßen", "lassen sie mich wissen",
    ]
    ai_lower = ai_text.lower()
    filler_count = sum(1 for p in filler_phrases if p in ai_lower)
    # Count actual sentences (non-filler content)
    sentences = [s.strip() for s in re.split(r"[.!?\n]", ai_text) if len(s.strip()) > 15]
    total_sentences = len(sentences)
    if total_sentences == 0:
        return True
    return filler_count / total_sentences > 0.4


def classify_failure(question: str, ai_text: str, human_text: str, confidence: int, citations: list = None) -> str:
    """
    Classify the type of failure/difference between AI and human answer.
    Returns a category string.
    """
    if confidence >= 8:
        return "Good Match"

    categories = []

    if _detect_keyword_mismatch(question, ai_text, human_text, citations):
        categories.append("Query Misinterpretation")

    if _detect_human_intervention_needed(question, human_text):
        categories.append("Human Intervention Required")

    if _detect_filler_heavy(ai_text):
        categories.append("Filler-Heavy / Weak Chain-of-Thought")

    if not categories:
        if confidence <= 3:
            categories.append("Significantly Different Answer")
        elif confidence <= 5:
            categories.append("Moderately Different Answer")
        else:
            categories.append("Minor Differences")

    return "; ".join(categories)


def find_differences(question: str, ai_text: str, human_text: str, citations: list = None) -> str:
    if not ai_text or not human_text:
        return "One or both answers missing"

    diffs = []

    # Keyword-level differences
    ai_kw = _extract_keywords(ai_text)
    human_kw = _extract_keywords(human_text)
    only_in_ai = ai_kw - human_kw
    only_in_human = human_kw - ai_kw
    if only_in_ai:
        diffs.append(f"AI included {len(only_in_ai)} points not in human answer")
    if only_in_human:
        diffs.append(f"Human included {len(only_in_human)} points not in AI answer")

    # Question relevance — check citations too
    if _detect_keyword_mismatch(question, ai_text, human_text, citations):
        if citations:
            q_kw = _extract_keywords(question)
            all_chunks = " ".join(c.get("chunk", "") for c in citations)
            cit_kw = _extract_keywords(all_chunks)
            q_in_cit = len(q_kw & cit_kw) / len(q_kw) if q_kw else 0
            if q_in_cit < 0.12:
                diffs.append("Wrong knowledge base articles retrieved — citations don't match the question topic")
        diffs.append("AI missed the core question — picked up keyword but answered a different topic")

    # Human intervention
    if _detect_human_intervention_needed(question, human_text):
        diffs.append("Human agent referenced specific account/system data that AI cannot access")

    # Filler
    if _detect_filler_heavy(ai_text):
        diffs.append("AI answer is heavy on polite filler, light on actionable content")

    return "; ".join(diffs) if diffs else "Answers are very similar"


def suggest_improvements(question: str, ai_text: str, human_text: str, confidence: int) -> str:
    if confidence >= 8:
        return "No significant improvement needed"

    suggestions = []

    if _detect_keyword_mismatch(question, ai_text, human_text):
        suggestions.append("Improve question understanding — AI should parse the full question, not just match keywords")

    if _detect_human_intervention_needed(question, human_text):
        suggestions.append("Flag for human handoff — this type of query requires agent to check internal systems/account data")

    if _detect_filler_heavy(ai_text):
        suggestions.append("Reduce filler phrases, strengthen chain-of-thought — lead with the answer, then explain the reasoning")

    if len(ai_text or "") > len(human_text or "") * 2:
        suggestions.append("AI answer too verbose — the human gave a shorter, more direct response")
    elif len(human_text or "") > len(ai_text or "") * 2:
        suggestions.append("AI answer lacks detail — human provided significantly more information")

    if not suggestions:
        if confidence <= 3:
            suggestions.append("Major retraining needed on this topic area")
        elif confidence <= 5:
            suggestions.append("Review AI knowledge base for this topic")
        else:
            suggestions.append("Fine-tune response style to match agent patterns")

    return "; ".join(suggestions)


# ── Jira API ───────────────────────────────────────────────────────────────────

def jira_auth():
    return HTTPBasicAuth(JIRA_EMAIL, JIRA_API_TOKEN)


def jira_get(url, params=None):
    return _jira_session.get(
        url,
        headers={"Accept": "application/json"},
        auth=jira_auth(),
        params=params,
        timeout=30,
    )


def search_jira_tickets(start_date: str, end_date: str) -> list:
    """Search Jira for ticket keys in the given date range using cursor pagination."""
    end_dt = datetime.strptime(end_date, "%Y-%m-%d") + timedelta(days=1)
    jql = (
        f'project = {JIRA_PROJECT_KEY} '
        f'AND created >= "{start_date}" AND created < "{end_dt.strftime("%Y-%m-%d")}" '
        f'ORDER BY created DESC'
    )
    url = f"{JIRA_BASE_URL}/rest/api/3/search/jql"
    all_issues = []
    next_token = None

    print(f"\n🔍 Searching Jira tickets from {start_date} to {end_date}...")

    while True:
        params = {"jql": jql, "maxResults": 100, "fields": "key,summary"}
        if next_token:
            params["nextPageToken"] = next_token
        try:
            resp = jira_get(url, params)
            resp.raise_for_status()
            data = resp.json()
        except requests.exceptions.HTTPError:
            if resp.status_code == 401:
                print("❌ Jira authentication failed. Check JIRA_EMAIL and JIRA_API_TOKEN in .env")
                sys.exit(1)
            print(f"❌ Jira API error: {resp.status_code} {resp.text[:200]}")
            sys.exit(1)

        issues = data.get("issues", [])
        all_issues.extend(issues)
        is_last = data.get("isLast", True)
        print(f"  Fetched {len(all_issues)} ticket keys...{'(done)' if is_last else ''}")

        if is_last or not issues:
            break
        next_token = data.get("nextPageToken")
        if not next_token:
            break

    print(f"  Total: {len(all_issues)} tickets in date range")
    return all_issues


def get_jira_comments(issue_key: str) -> list:
    try:
        resp = jira_get(f"{JIRA_BASE_URL}/rest/api/3/issue/{issue_key}/comment")
        resp.raise_for_status()
        return resp.json().get("comments", [])
    except Exception:
        return []


def extract_agent_replies(comments: list) -> list:
    """
    Extract all human agent replies from Jira comments, in order.
    Skips automated/bot comments and customer replies (reporters).
    Returns list of dicts: [{"text": ..., "author": ..., "created": ...}, ...]
    """
    # Collect all non-bot, non-customer author names to identify agents
    replies = []
    for comment in comments:
        author = comment.get("author", {})
        display_name = author.get("displayName", "")
        # Skip automated/bot comments
        if any(bot in display_name.lower() for bot in ["automation", "bot", "jira", "auralis", "system"]):
            continue
        # Check if this is a public comment (not internal) — agents use public replies
        # Jira Service Desk internal notes have a specific property
        props = comment.get("properties", [])
        is_internal = False
        for prop in props:
            if prop.get("key") == "sd.public.comment" and prop.get("value", {}).get("internal") is True:
                is_internal = True
        body = comment.get("body", {})
        text = adf_to_text(body) if isinstance(body, dict) else str(body)
        if text and len(text.strip()) > 10:
            replies.append({
                "text": text.strip(),
                "author": display_name,
                "created": comment.get("created", ""),
            })
    return replies


# ── Auralis API ────────────────────────────────────────────────────────────────

def _auralis_headers():
    return {
        "Accept": "application/json, text/plain, */*",
        "Content-Type": "application/json",
        "Authorization": f"Bearer {AURALIS_BEARER_TOKEN}",
        "Origin": "https://app.auralis.ai",
        "Referer": "https://app.auralis.ai/",
        "x-auralis-app": "dashboard",
    }


def get_auralis_conversation(ticket_key: str) :
    ticket_url = f"{JIRA_BASE_URL}/browse/{ticket_key}"
    encoded_url = urllib.parse.quote(ticket_url, safe="")
    url = (
        f"{AURALIS_API_URL}/conversations/convo/"
        f"?widget_id={AURALIS_WIDGET_ID}"
        f"&conversation_id={encoded_url}"
    )
    try:
        resp = _auralis_session.get(url, headers=_auralis_headers(), timeout=15)
        if resp.status_code in (404, 400):
            return None
        if resp.status_code == 401:
            return "AUTH_FAIL"
        resp.raise_for_status()
        data = resp.json()
        # Only return if it has messages with an AI answer
        messages = data.get("messages", [])
        has_ai = any(m.get("role") == 2 for m in messages)
        return data if has_ai else None
    except Exception:
        return None


def _extract_question_text(content: str) -> str:
    """Extract the customer question from an Auralis role=1 message."""
    if "## INITIAL REQUEST" in content:
        parts = content.split("## INITIAL REQUEST")
        request_part = parts[1] if len(parts) > 1 else content
        for marker in ["## CONVERSATION HISTORY", "## COMMENTS", "## ADDITIONAL"]:
            if marker in request_part:
                request_part = request_part.split(marker)[0]
        return request_part.strip()
    return content.strip()


def extract_auralis_pairs(convo: dict) -> list:
    """
    Extract all Q&A pairs from an Auralis conversation.
    Returns list of dicts with question, ai_answer, ai_timestamp, and citations.
    """
    messages = convo.get("messages", [])
    pairs = []
    pending_question = None

    for msg in messages:
        role = msg.get("role")
        content = msg.get("content", "")
        timestamp = msg.get("timestamp", 0)

        if role == 1:
            pending_question = _extract_question_text(content)
        elif role == 2 and pending_question is not None:
            ai_text = html_to_text(content) if "<" in content else content.strip()
            citations = msg.get("citations", [])
            if ai_text:
                pairs.append({
                    "question": pending_question,
                    "ai_answer": ai_text,
                    "ai_timestamp": timestamp,
                    "citations": citations,
                })
            pending_question = None

    return pairs


# ── Phase 1: Fast Auralis scan (concurrent) ────────────────────────────────────

def check_auralis_for_ticket(issue: dict) -> tuple:
    """Quick check if a ticket has Smart Assist data. Returns (issue, convo_or_None)."""
    key = issue["key"]
    convo = get_auralis_conversation(key)
    return (issue, convo)


def find_smart_assist_tickets(issues: list) -> list:
    """Concurrently check all tickets against Auralis, return those with AI data."""
    results = []
    total = len(issues)
    found = 0
    checked = 0
    auth_failed = False

    print(f"\n🔍 Scanning {total} tickets for Smart Assist data (concurrent)...")

    with ThreadPoolExecutor(max_workers=10) as executor:
        futures = {executor.submit(check_auralis_for_ticket, issue): issue for issue in issues}
        for future in as_completed(futures):
            checked += 1
            issue, convo = future.result()
            if convo == "AUTH_FAIL":
                auth_failed = True
                break
            if convo is not None:
                found += 1
                results.append((issue, convo))
            if checked % 50 == 0 or checked == total:
                print(f"  Checked {checked}/{total} tickets, found {found} with Smart Assist")

    if auth_failed:
        print("❌ Auralis authentication failed. Update AURALIS_BEARER_TOKEN in .env")
        sys.exit(1)

    print(f"  ✅ Scan complete: {found} tickets with Smart Assist data out of {total}")
    return results


# ── Excel Generation ───────────────────────────────────────────────────────────

HEADER_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
DATA_FONT = Font(name="Calibri", size=10)
WRAP_ALIGNMENT = Alignment(wrap_text=True, vertical="top")
THIN_BORDER = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin"),
)

HEADERS = [
    "S.No", "Ticket ID", "Question (English)",
    "AI Answer (English)", "Human Agent Answer (English)",
    "Confidence Score (1-10)", "Failure Category",
    "Citation Count", "Source Relevance (1-10)", "AI Faithfulness (1-10)", "Citation Analysis",
    "Differences", "Improvements",
]
COLUMN_WIDTHS = [6, 14, 45, 55, 55, 18, 30, 12, 14, 14, 40, 40, 40]


def create_workbook() -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "QC Report"
    for col_idx, header in enumerate(HEADERS, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        cell.border = THIN_BORDER
    for col_idx, width in enumerate(COLUMN_WIDTHS, 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.freeze_panes = "A2"
    return wb


def add_row(ws, row_num: int, serial: int, data: dict):
    ticket_key = data["ticket_id"]
    ticket_url = f"{JIRA_BASE_URL}/browse/{ticket_key}"

    row_data = [
        serial, None,
        data.get("question_english", ""),
        data.get("ai_answer_english", ""), data.get("human_answer_english", ""),
        data.get("confidence", 0), data.get("failure_category", ""),
        data.get("citation_count", 0), data.get("source_relevance", 0),
        data.get("ai_faithfulness", 0), data.get("citation_note", ""),
        data.get("differences", ""), data.get("improvements", ""),
    ]

    for col_idx, value in enumerate(row_data, 1):
        cell = ws.cell(row=row_num, column=col_idx, value=value)
        cell.font = DATA_FONT
        cell.alignment = WRAP_ALIGNMENT
        cell.border = THIN_BORDER

    ticket_cell = ws.cell(row=row_num, column=2)
    ticket_cell.value = ticket_key
    ticket_cell.hyperlink = ticket_url
    ticket_cell.font = Font(name="Calibri", size=10, color="0563C1", underline="single")

    # Detect feature request in question
    question_text = (data.get("question_original", "") + " " + data.get("question_english", "")).lower()
    feature_request_signals = [
        "feature request", "feature-request", "funktionswunsch", "funktionsanfrage",
        "wäre toll wenn", "wäre schön wenn", "es wäre gut wenn",
        "could you add", "would be nice if", "would be great if",
        "please add", "request to add", "new feature", "enhancement request",
        "it would be helpful", "can you implement", "suggestion:",
    ]
    is_feature_request = any(sig in question_text for sig in feature_request_signals)
    data["is_feature_request"] = is_feature_request

    # Highlight entire row: yellow for feature request, orange for human intervention
    category = data.get("failure_category", "")
    if is_feature_request:
        yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        for col_idx in range(1, len(HEADERS) + 1):
            ws.cell(row=row_num, column=col_idx).fill = yellow_fill
    elif "Human Intervention Required" in category:
        orange_fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
        for col_idx in range(1, len(HEADERS) + 1):
            ws.cell(row=row_num, column=col_idx).fill = orange_fill

    # Color-code confidence score cell (column 6 in new layout)
    conf_col = HEADERS.index("Confidence Score (1-10)") + 1
    conf_cell = ws.cell(row=row_num, column=conf_col)
    score = data.get("confidence", 0)
    if score >= 8:
        conf_cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        conf_cell.font = Font(name="Calibri", size=10, bold=True, color="006100")
    elif score >= 5:
        conf_cell.fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
        conf_cell.font = Font(name="Calibri", size=10, bold=True, color="9C6500")
    else:
        conf_cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        conf_cell.font = Font(name="Calibri", size=10, bold=True, color="9C0006")


def build_charts(wb, data_rows: list):
    if "Charts" in wb.sheetnames:
        del wb["Charts"]
    cs = wb.create_sheet("Charts")

    if not data_rows:
        cs.cell(row=1, column=1, value="No data available for charts")
        return

    scores = [r.get("confidence", 0) for r in data_rows]
    total = len(scores)
    high = sum(1 for s in scores if s >= 8)
    medium = sum(1 for s in scores if 5 <= s < 8)
    low = sum(1 for s in scores if s < 5)
    avg_score = round(sum(scores) / total, 1) if total else 0

    cs.cell(row=1, column=1, value="Smart Assist QC Summary").font = Font(bold=True, size=14)
    cs.cell(row=2, column=1, value=f"Total Tickets Analyzed: {total}").font = Font(size=11)
    cs.cell(row=3, column=1, value=f"Average Confidence Score: {avg_score}/10").font = Font(size=11)
    cs.cell(row=4, column=1, value=f"Date: {datetime.now().strftime('%Y-%m-%d %H:%M')}").font = Font(size=11)

    # Chart 1: Quality Distribution (Pie)
    cs.cell(row=7, column=1, value="Category").font = Font(bold=True)
    cs.cell(row=7, column=2, value="Count").font = Font(bold=True)
    for i, (label, count) in enumerate([("High (8-10)", high), ("Medium (5-7)", medium), ("Low (1-4)", low)], 8):
        cs.cell(row=i, column=1, value=label)
        cs.cell(row=i, column=2, value=count)

    pie = PieChart()
    pie.title = "AI Answer Quality Distribution"
    pie.style = 10
    pie.add_data(Reference(cs, min_col=2, min_row=7, max_row=10), titles_from_data=True)
    pie.set_categories(Reference(cs, min_col=1, min_row=8, max_row=10))
    pie.width, pie.height = 18, 12
    cs.add_chart(pie, "D2")

    # Chart 2: Score Distribution (Bar)
    cs.cell(row=13, column=1, value="Score").font = Font(bold=True)
    cs.cell(row=13, column=2, value="Tickets").font = Font(bold=True)
    for score_val in range(1, 11):
        cs.cell(row=13 + score_val, column=1, value=str(score_val))
        cs.cell(row=13 + score_val, column=2, value=sum(1 for s in scores if s == score_val))

    bar = BarChart()
    bar.type = "col"
    bar.title = "Confidence Score Distribution"
    bar.y_axis.title = "Number of Tickets"
    bar.x_axis.title = "Confidence Score"
    bar.style = 10
    bar.add_data(Reference(cs, min_col=2, min_row=13, max_row=23), titles_from_data=True)
    bar.set_categories(Reference(cs, min_col=1, min_row=14, max_row=23))
    bar.shape = 4
    bar.width, bar.height = 18, 12
    cs.add_chart(bar, "D18")

    # ── Key Issue Categories ──
    all_cats = [r.get("failure_category", "") for r in data_rows]

    query_failing = sum(1 for c in all_cats if "Query Misinterpretation" in c)
    chain_missing = sum(1 for c in all_cats if "Filler-Heavy" in c or "Weak Chain-of-Thought" in c)
    human_intervention = sum(1 for c in all_cats if "Human Intervention Required" in c)
    bad_answers = sum(1 for s in scores if s <= 3)

    # Chart 3: Key Issue Categories (Bar)
    cs.cell(row=26, column=1, value="Issue Category").font = Font(bold=True)
    cs.cell(row=26, column=2, value="Tickets").font = Font(bold=True)
    issue_data = [
        ("Query/Question Failing", query_failing),
        ("Chain of Thought Missing", chain_missing),
        ("Human Intervention Required", human_intervention),
        ("Bad Answers (Score <= 3)", bad_answers),
    ]
    for i, (label, count) in enumerate(issue_data, 27):
        cs.cell(row=i, column=1, value=label)
        cs.cell(row=i, column=2, value=count)

    bar2 = BarChart()
    bar2.type = "col"
    bar2.title = "Key Issue Categories"
    bar2.y_axis.title = "Number of Tickets"
    bar2.style = 10
    bar2.add_data(Reference(cs, min_col=2, min_row=26, max_row=30), titles_from_data=True)
    bar2.set_categories(Reference(cs, min_col=1, min_row=27, max_row=30))
    bar2.width, bar2.height = 18, 12
    cs.add_chart(bar2, "D35")

    # Summary table for key issue categories
    cs.cell(row=33, column=1, value="Key Issue Summary").font = Font(bold=True, size=12)
    cs.cell(row=34, column=1, value="Category").font = Font(bold=True)
    cs.cell(row=34, column=2, value="Count").font = Font(bold=True)
    cs.cell(row=34, column=3, value="% of Total").font = Font(bold=True)
    summary_data = [
        ("Query/Question Failing — AI picks up keyword but misses the actual question", query_failing),
        ("Chain of Thought Missing — AI answer is filler-heavy, lacks reasoning", chain_missing),
        ("Human Intervention Required — Agent needs to check systems/account data", human_intervention),
        ("Bad Answers (Score <= 3) — AI answer significantly differs from human", bad_answers),
    ]
    for i, (label, count) in enumerate(summary_data, 35):
        cs.cell(row=i, column=1, value=label)
        cs.cell(row=i, column=2, value=count)
        cs.cell(row=i, column=3, value=f"{round(count/total*100, 1)}%" if total else "0%")
    cs.column_dimensions["C"].width = 12

    # Chart 4: Full Failure Category Breakdown (Bar)
    cat_counts = {}
    for cat_str in all_cats:
        for cat in cat_str.split("; "):
            cat = cat.strip()
            if cat:
                cat_counts[cat] = cat_counts.get(cat, 0) + 1

    if cat_counts:
        cs.cell(row=41, column=1, value="Detailed Failure Breakdown").font = Font(bold=True)
        cs.cell(row=41, column=2, value="Count").font = Font(bold=True)
        sorted_cats = sorted(cat_counts.items(), key=lambda x: -x[1])
        for i, (label, count) in enumerate(sorted_cats, 42):
            cs.cell(row=i, column=1, value=label)
            cs.cell(row=i, column=2, value=count)
        end_row = 42 + len(sorted_cats) - 1

        bar3 = BarChart()
        bar3.type = "col"
        bar3.title = "Detailed Failure Category Breakdown"
        bar3.y_axis.title = "Number of Occurrences"
        bar3.style = 10
        bar3.add_data(Reference(cs, min_col=2, min_row=41, max_row=end_row), titles_from_data=True)
        bar3.set_categories(Reference(cs, min_col=1, min_row=42, max_row=end_row))
        bar3.width, bar3.height = 20, 12
        cs.add_chart(bar3, "D52")

    cs.column_dimensions["A"].width = 35
    cs.column_dimensions["B"].width = 12


def build_flagged_tab(wb, data_rows: list):
    """Create a 3rd tab with only flagged rows (Query Failing, Chain of Thought Missing, Human Intervention)."""
    FLAGGED_KEYWORDS = [
        "Query Misinterpretation",
        "Filler-Heavy",
        "Weak Chain-of-Thought",
        "Human Intervention Required",
    ]

    if "Flagged Issues" in wb.sheetnames:
        del wb["Flagged Issues"]
    fs = wb.create_sheet("Flagged Issues")

    # Write headers
    flagged_headers = [
        "S.No", "Ticket ID", "Issue Type",
        "Question (English)", "AI Answer (English)", "Human Agent Answer (English)",
        "Confidence Score (1-10)", "Failure Category",
        "Citation Analysis", "Differences", "Improvements",
    ]
    flagged_widths = [6, 14, 28, 45, 55, 55, 18, 30, 40, 40, 40]

    for col_idx, header in enumerate(flagged_headers, 1):
        cell = fs.cell(row=1, column=col_idx, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        cell.border = THIN_BORDER
    for col_idx, width in enumerate(flagged_widths, 1):
        fs.column_dimensions[get_column_letter(col_idx)].width = width
    fs.freeze_panes = "A2"

    # Filter and write flagged rows
    serial = 0
    for data in data_rows:
        category = data.get("failure_category", "")
        matched_issues = [kw for kw in FLAGGED_KEYWORDS if kw in category]
        if not matched_issues:
            continue

        serial += 1
        row_num = serial + 1

        # Determine issue type label
        issue_types = []
        if "Query Misinterpretation" in category:
            issue_types.append("Query/Question Failing")
        if "Filler-Heavy" in category or "Weak Chain-of-Thought" in category:
            issue_types.append("Chain of Thought Missing")
        if "Human Intervention Required" in category:
            issue_types.append("Human Intervention Required")
        issue_type = "; ".join(issue_types)

        ticket_key = data.get("ticket_id", "")
        ticket_url = f"{JIRA_BASE_URL}/browse/{ticket_key}"

        row_data = [
            serial, None, issue_type,
            data.get("question_english", ""),
            data.get("ai_answer_english", ""),
            data.get("human_answer_english", ""),
            data.get("confidence", 0),
            category,
            data.get("citation_note", ""),
            data.get("differences", ""),
            data.get("improvements", ""),
        ]

        for col_idx, value in enumerate(row_data, 1):
            cell = fs.cell(row=row_num, column=col_idx, value=value)
            cell.font = DATA_FONT
            cell.alignment = WRAP_ALIGNMENT
            cell.border = THIN_BORDER

        # Clickable ticket ID
        ticket_cell = fs.cell(row=row_num, column=2)
        ticket_cell.value = ticket_key
        ticket_cell.hyperlink = ticket_url
        ticket_cell.font = Font(name="Calibri", size=10, color="0563C1", underline="single")

        # Color-code issue type
        type_cell = fs.cell(row=row_num, column=3)
        if "Query/Question Failing" in issue_type:
            type_cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
            type_cell.font = Font(name="Calibri", size=10, bold=True, color="9C0006")
        elif "Chain of Thought Missing" in issue_type:
            type_cell.fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
            type_cell.font = Font(name="Calibri", size=10, bold=True, color="9C6500")
        elif "Human Intervention Required" in issue_type:
            type_cell.fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
            type_cell.font = Font(name="Calibri", size=10, bold=True)

    if serial == 0:
        fs.cell(row=2, column=1, value="No flagged issues found").font = Font(size=11, italic=True)


# ── Main CLI Flow ──────────────────────────────────────────────────────────────

def get_date_range() -> tuple:
    print("\n📅 Select date range:")
    print("  1. Today")
    print("  2. Yesterday")
    print("  3. Custom date range")
    choice = input("\nEnter choice (1/2/3): ").strip()
    today = datetime.now().date()

    if choice == "1":
        return str(today), str(today)
    elif choice == "2":
        return str(today - timedelta(days=1)), str(today - timedelta(days=1))
    elif choice == "3":
        start = input("Start date (DD-MM-YYYY): ").strip()
        end = input("End date (DD-MM-YYYY): ").strip()
        try:
            start_dt = datetime.strptime(start, "%d-%m-%Y")
            end_dt = datetime.strptime(end, "%d-%m-%Y")
        except ValueError:
            print("❌ Invalid date format. Use DD-MM-YYYY.")
            sys.exit(1)
        return start_dt.strftime("%Y-%m-%d"), end_dt.strftime("%Y-%m-%d")
    else:
        print("❌ Invalid choice.")
        sys.exit(1)


def get_file_choice() -> tuple:
    default_dir = os.path.join(SCRIPT_DIR, "reports")
    print("\n📁 File options:")
    print("  1. Create new file")
    print("  2. Update existing file")
    choice = input("\nEnter choice (1/2): ").strip()

    if choice == "1":
        default_name = f"SmartAssist_QC_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        default_path = os.path.join(default_dir, default_name)
        path = input(f"Save to (default: {default_path}): ").strip().strip("'\"") or default_path
        if not path.endswith(".xlsx"):
            path += ".xlsx"
        # Create parent directory if needed
        parent = os.path.dirname(os.path.abspath(path))
        os.makedirs(parent, exist_ok=True)
        return "create", os.path.abspath(path)
    elif choice == "2":
        path = input("Enter file path: ").strip().strip("'\"")
        if not os.path.exists(path):
            print(f"❌ File not found: {path}")
            sys.exit(1)
        return "update", os.path.abspath(path)
    else:
        print("❌ Invalid choice.")
        sys.exit(1)


def _match_pairs(ai_pairs: list, agent_replies: list) -> list:
    """
    Match each AI answer to the best corresponding human agent reply.

    Strategy: for each AI answer, find the agent reply with the highest
    keyword overlap (the agent likely used parts of the AI suggestion).
    Each agent reply is matched to at most one AI answer.
    """
    if not ai_pairs or not agent_replies:
        return []

    matched = []
    used_replies = set()

    for pair in ai_pairs:
        ai_kw = _extract_keywords(pair["ai_answer"])
        best_idx = -1
        best_score = -1

        for idx, reply in enumerate(agent_replies):
            if idx in used_replies:
                continue
            reply_kw = _extract_keywords(reply["text"])
            if ai_kw and reply_kw:
                overlap = len(ai_kw & reply_kw) / len(ai_kw | reply_kw)
            else:
                overlap = 0
            if overlap > best_score:
                best_score = overlap
                best_idx = idx

        if best_idx >= 0 and best_score > 0.05:
            matched.append((pair, agent_replies[best_idx]))
            used_replies.add(best_idx)

    return matched


def process_ticket(issue: dict, convo: dict):
    """
    Process a ticket: extract all AI Q&A pairs, match each to the
    corresponding human agent reply, return one result per matched pair.
    """
    key = issue["key"]
    summary = issue.get("fields", {}).get("summary", "")
    print(f"  📋 {key}: {summary[:60]}...", end="", flush=True)

    # Extract all AI Q&A pairs from Auralis
    ai_pairs = extract_auralis_pairs(convo)
    if not ai_pairs:
        print(" (no AI answers)")
        return []

    # Fetch all human agent replies from Jira
    comments = get_jira_comments(key)
    agent_replies = extract_agent_replies(comments)

    if not agent_replies:
        print(" (no human replies yet, skipping)")
        return []

    # Match AI answers to human replies
    matched = _match_pairs(ai_pairs, agent_replies)
    if not matched:
        print(" (no matching pairs found)")
        return []

    print(f" {len(matched)} pair(s), translating...", end="", flush=True)

    results = []
    for pair, reply in matched:
        question_english = translate_to_english(pair["question"])
        ai_answer_english = translate_to_english(pair["ai_answer"])
        human_answer_english = translate_to_english(reply["text"])

        # Citation analysis — use original language for keyword matching (citations are in German)
        cit_analysis = analyze_citations(pair["question"], pair["ai_answer"], pair.get("citations", []))

        # All comparison uses ORIGINAL language for accuracy
        q_orig = pair["question"]
        ai_orig = pair["ai_answer"]
        h_orig = reply["text"]

        # Confidence: blend text comparison with citation quality (all scores 1-10)
        text_confidence = compute_confidence(ai_orig, h_orig)
        cit_bonus = 0
        if cit_analysis["source_relevance"] >= 3 and cit_analysis["ai_faithfulness"] >= 3:
            cit_bonus = 2
        elif cit_analysis["source_relevance"] >= 2:
            cit_bonus = 1
        confidence = min(10, text_confidence + cit_bonus)

        failure_category = classify_failure(q_orig, ai_orig, h_orig, confidence, pair.get("citations", []))

        if cit_analysis["citation_count"] == 0:
            failure_category += "; No Citations" if failure_category else "No Citations"
        elif cit_analysis["source_relevance"] <= 1:
            failure_category += "; Wrong Citations Retrieved" if failure_category else "Wrong Citations Retrieved"
        elif cit_analysis["ai_faithfulness"] <= 1:
            failure_category += "; AI Hallucinated Beyond Sources" if failure_category else "AI Hallucinated Beyond Sources"

        differences = find_differences(q_orig, ai_orig, h_orig, pair.get("citations", []))
        improvements = suggest_improvements(q_orig, ai_orig, h_orig, confidence)

        # Add citation-based improvement suggestions
        if cit_analysis["source_relevance"] <= 1 and cit_analysis["citation_count"] > 0:
            improvements += "; Improve document retrieval — citations retrieved were not relevant to the question"
        if cit_analysis["ai_faithfulness"] <= 1 and cit_analysis["citation_count"] > 0:
            improvements += "; AI is not using its sources — answer contains information not found in citations"

        results.append({
            "ticket_id": key,
            "question_original": pair["question"],
            "question_english": question_english,
            "ai_answer_original": pair["ai_answer"],
            "ai_answer_english": ai_answer_english,
            "human_answer_original": reply["text"],
            "human_answer_english": human_answer_english,
            "confidence": confidence,
            "failure_category": failure_category,
            "citation_count": cit_analysis["citation_count"],
            "source_relevance": cit_analysis["source_relevance"],
            "ai_faithfulness": cit_analysis["ai_faithfulness"],
            "citation_note": cit_analysis["citation_note"],
            "differences": differences,
            "improvements": improvements,
        })

    avg_score = round(sum(r["confidence"] for r in results) / len(results), 1)
    print(f" avg score: {avg_score}/10")
    return results


def main():
    print("=" * 60)
    print("  Impower Smart Assist QC Tool")
    print("=" * 60)

    if not JIRA_EMAIL or not JIRA_API_TOKEN:
        print("❌ Missing JIRA_EMAIL or JIRA_API_TOKEN in .env file")
        sys.exit(1)
    if not AURALIS_BEARER_TOKEN:
        print("❌ Missing AURALIS_BEARER_TOKEN in .env file")
        sys.exit(1)

    start_date, end_date = get_date_range()
    file_mode, file_path = get_file_choice()

    # Step 1: Get all ticket keys from Jira
    issues = search_jira_tickets(start_date, end_date)
    if not issues:
        print("\n⚠ No tickets found in the selected date range.")
        sys.exit(0)

    # Step 2: Concurrently scan Auralis for Smart Assist tickets
    sa_tickets = find_smart_assist_tickets(issues)
    if not sa_tickets:
        print("\n⚠ No tickets with Smart Assist data found in this date range.")
        sys.exit(0)

    # Step 3: Process each Smart Assist ticket (get comments, translate, compare)
    print(f"\n🔄 Processing {len(sa_tickets)} Smart Assist tickets...")
    all_results = []
    for issue, convo in sa_tickets:
        results = process_ticket(issue, convo)
        all_results.extend(results)

    if not all_results:
        print("\n⚠ No processable tickets found.")
        sys.exit(0)

    # Step 4: Generate Excel
    print(f"\n📊 Generating Excel with {len(all_results)} entries...")
    if file_mode == "create":
        wb = create_workbook()
        ws = wb.active
        for i, data in enumerate(all_results):
            add_row(ws, i + 2, i + 1, data)
    else:
        wb = load_workbook(file_path)
        ws = wb["QC Report"] if "QC Report" in wb.sheetnames else wb.active
        existing_rows = ws.max_row  # includes header
        for i, data in enumerate(all_results):
            add_row(ws, existing_rows + 1 + i, existing_rows + i, data)

    # Build charts with ALL data
    if file_mode == "update":
        conf_col = HEADERS.index("Confidence Score (1-10)") + 1
        cat_col = HEADERS.index("Failure Category") + 1
        chart_data = []
        for row in range(2, ws.max_row + 1):
            conf_val = ws.cell(row=row, column=conf_col).value
            cat_val = ws.cell(row=row, column=cat_col).value
            if conf_val is not None:
                chart_data.append({"confidence": int(conf_val), "failure_category": cat_val or ""})
    else:
        chart_data = all_results

    build_charts(wb, chart_data)
    build_flagged_tab(wb, chart_data)
    wb.save(file_path)

    print(f"\n✅ Report saved to: {os.path.abspath(file_path)}")
    print(f"   {len(all_results)} new entries | {ws.max_row - 1} total in file")
    print(f"📈 Charts tab updated with quality metrics\n")


if __name__ == "__main__":
    main()
