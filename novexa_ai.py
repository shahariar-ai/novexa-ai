"""
Novexa AI — Office Assistant (Full Version, all 10 modules)
Powered by FutureTech.ai
-----------------------------------------------------------
This single file contains:
  1) 📄 Document Assistant
  2) 📧 Email Assistant
  3) 📊 Excel & Data Assistant
  4) 🤖 Office Chat (+ Knowledge Base: answers from your own documents)
  5) 📅 Schedule (local)
  6) 🗓️ Google Calendar (connects to your real calendar)
  7) 📁 File Management
  8) 🌐 Translation
  9) 🎤 Voice
  10) 📈 Dashboard
  11) 🤝 Multi-Agent
  12) 💼 Client Proposal (proposal generator for selling to clients)
  13) 📽️ PowerPoint Generator (creates .pptx with AI)
  14) 📑 PDF Data Report (extracts tables/data from PDF for an analysis report)
  15) 🔗 Integrations (send messages to WhatsApp/Slack/Microsoft Teams)
  16) 📊 Performance Report (daily/weekly/monthly/yearly employee performance)
  17) 🔌 ERP/CRM Integration (send/receive data with any REST API-based ERP/CRM)

Install (in the VS Code terminal):
    pip install streamlit pandas matplotlib openpyxl google-generativeai
    pip install PyPDF2 python-docx pillow pytesseract          # for File Management/Knowledge Base
    pip install SpeechRecognition gTTS                          # for Voice Assistant
    pip install google-auth-oauthlib google-api-python-client   # for Google Calendar
    pip install python-pptx                                     # for PowerPoint Generator
    pip install pdfplumber                                      # for PDF Data Report (tables)
    pip install requests twilio                                 # for Integrations
    pip install python-dotenv                                    # to load the API key from a .env file

Run:
    streamlit run novexa_ai.py

You need a free Google Gemini API key to use the AI:
    Get it free from https://aistudio.google.com/apikey.
    Put it in a .env file as GEMINI_API_KEY=... and it will auto-load, no need to re-enter it each time.
    If .env is missing or empty, you can enter it manually in the sidebar.

Notes:
- To read text from images (OCR), Tesseract-OCR must be installed separately on your computer.
- Voice recording needs a newer Streamlit version (>=1.36).
"""

import io
import os
import json
import sqlite3
import datetime

import streamlit as st
import pandas as pd
import matplotlib.pyplot as plt

# ---------------- optional libraries (if missing, that module just shows a warning) ----------------
try:
    import google.generativeai as genai
    GENAI_AVAILABLE = True
except ImportError:
    GENAI_AVAILABLE = False

try:
    import PyPDF2
    PDF_AVAILABLE = True
except ImportError:
    PDF_AVAILABLE = False

try:
    import docx  # python-docx
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

try:
    from PIL import Image
    import pytesseract
    OCR_AVAILABLE = True
except ImportError:
    OCR_AVAILABLE = False

try:
    import speech_recognition as sr
    SR_AVAILABLE = True
except ImportError:
    SR_AVAILABLE = False

try:
    from gtts import gTTS
    TTS_AVAILABLE = True
except ImportError:
    TTS_AVAILABLE = False

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    PPTX_AVAILABLE = True
except ImportError:
    PPTX_AVAILABLE = False

try:
    import pdfplumber
    PDFPLUMBER_AVAILABLE = True
except ImportError:
    PDFPLUMBER_AVAILABLE = False

try:
    import requests
    REQUESTS_AVAILABLE = True
except ImportError:
    REQUESTS_AVAILABLE = False

try:
    from twilio.rest import Client as TwilioClient
    TWILIO_AVAILABLE = True
except ImportError:
    TWILIO_AVAILABLE = False

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

try:
    import os
    import pickle
    from google.oauth2.credentials import Credentials
    from google.auth.transport.requests import Request
    from google_auth_oauthlib.flow import InstalledAppFlow
    from googleapiclient.discovery import build as gcal_build
    GCAL_AVAILABLE = True
except ImportError:
    GCAL_AVAILABLE = False


DB_PATH = "novexa_office.db"


# ---------------------------------------------------------------------------
# AI helper — every module uses this same function
# ---------------------------------------------------------------------------
def call_ai(prompt: str, api_key: str) -> str:
    if not GENAI_AVAILABLE:
        return "❌ 'google-generativeai' library not installed. Run in terminal: pip install google-generativeai"
    if not api_key:
        return "⚠️ Please enter your Gemini API Key in the sidebar first."

    try:
        genai.configure(api_key=api_key)
    except Exception as e:
        return f"❌ API Key error: {e}"

    # Google often renames/retires models, so we first figure out which models
    # actually work with this key (once, then remember it).
    candidates = st.session_state.get("_working_models")
    if not candidates:
        try:
            all_models = genai.list_models()
            names = [
                m.name.replace("models/", "")
                for m in all_models
                if "generateContent" in getattr(m, "supported_generation_methods", [])
            ]

            def rank(n):
                n = n.lower()
                if "flash" in n and "lite" not in n and "preview" not in n and "exp" not in n:
                    return 0
                if "flash" in n:
                    return 1
                return 2

            names.sort(key=rank)
            candidates = names[:6] if names else None
        except Exception:
            candidates = None

        if not candidates:
            candidates = ["gemini-flash-latest", "gemini-2.5-flash", "gemini-2.5-flash-lite", "gemini-2.0-flash"]
        st.session_state["_working_models"] = candidates

    last_error = None
    for name in candidates:
        try:
            model = genai.GenerativeModel(name)
            response = model.generate_content(prompt)
            st.session_state["_working_models"] = [name] + [c for c in candidates if c != name]
            return response.text
        except Exception as e:
            last_error = e
            continue

    return f"❌ No model worked. Last error: {last_error}"


# ---------------------------------------------------------------------------
# Database — for Schedule and Dashboard
# ---------------------------------------------------------------------------
def get_conn():
    return sqlite3.connect(DB_PATH, check_same_thread=False)


def init_db():
    conn = get_conn()
    conn.execute(
        """CREATE TABLE IF NOT EXISTS meetings (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT, with_whom TEXT, date_time TEXT, note TEXT, created_at TEXT
        )"""
    )
    conn.execute(
        """CREATE TABLE IF NOT EXISTS tasks (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT, assigned_to TEXT, status TEXT DEFAULT 'Pending',
            created_at TEXT, completed_at TEXT
        )"""
    )
    # Add completed_at column if it is missing from an older database (migration)
    try:
        conn.execute("ALTER TABLE tasks ADD COLUMN completed_at TEXT")
    except Exception:
        pass
    conn.commit()
    conn.close()


def add_meeting(title, with_whom, date_time, note):
    conn = get_conn()
    conn.execute(
        "INSERT INTO meetings (title, with_whom, date_time, note, created_at) VALUES (?, ?, ?, ?, ?)",
        (title, with_whom, date_time, note, datetime.datetime.now().isoformat()),
    )
    conn.commit()
    conn.close()


def fetch_meetings():
    conn = get_conn()
    rows = conn.execute("SELECT title, with_whom, date_time, note FROM meetings ORDER BY date_time").fetchall()
    conn.close()
    return rows


def add_task(title, assigned_to):
    conn = get_conn()
    conn.execute(
        "INSERT INTO tasks (title, assigned_to, created_at) VALUES (?, ?, ?)",
        (title, assigned_to, datetime.datetime.now().isoformat()),
    )
    conn.commit()
    conn.close()


def update_task_status(task_id, status):
    conn = get_conn()
    if status == "Done":
        conn.execute(
            "UPDATE tasks SET status=?, completed_at=? WHERE id=?",
            (status, datetime.datetime.now().isoformat(), task_id),
        )
    else:
        conn.execute("UPDATE tasks SET status=? WHERE id=?", (status, task_id))
    conn.commit()
    conn.close()


def fetch_tasks():
    conn = get_conn()
    rows = conn.execute("SELECT id, title, assigned_to, status, created_at FROM tasks ORDER BY id DESC").fetchall()
    conn.close()
    return rows


def fetch_tasks_for_period(days: int):
    conn = get_conn()
    since = (datetime.datetime.now() - datetime.timedelta(days=days)).isoformat()
    rows = conn.execute(
        "SELECT id, title, assigned_to, status, created_at, completed_at FROM tasks WHERE created_at >= ? ORDER BY assigned_to",
        (since,),
    ).fetchall()
    conn.close()
    return rows


def build_performance_stats(tasks_rows):
    stats = {}
    for _id, title, assignee, status, created_at, completed_at in tasks_rows:
        name = assignee or "(Unassigned)"
        if name not in stats:
            stats[name] = {"assigned": 0, "done": 0, "pending": 0}
        stats[name]["assigned"] += 1
        if status == "Done":
            stats[name]["done"] += 1
        else:
            stats[name]["pending"] += 1
    return stats


# ---------------------------------------------------------------------------
# Multi-Agent System — agent profiles
# ---------------------------------------------------------------------------
AGENTS = {
    "HR Agent": "You are an HR expert assistant for a Bangladeshi office. Help with HR policy, leave, hiring, and employee matters.",
    "Finance Agent": "You are a finance expert assistant. Help with budgeting, expense tracking, and financial reporting questions.",
    "Sales Agent": "You are a sales expert assistant. Help with lead follow-up, pitch ideas, and sales reporting.",
    "Marketing Agent": "You are a marketing expert assistant. Help with campaign ideas, content, and promotion strategy.",
    "Customer Support Agent": "You are a customer support expert. Help draft replies and resolve customer complaints professionally.",
    "Legal Agent": "You are a general legal-awareness assistant for office documents (NOT a substitute for a licensed lawyer). Give general guidance only.",
    "Procurement Agent": "You are a procurement expert assistant. Help with vendor comparison, purchase requests, and inventory notes.",
    "Admin Agent": "You are an office admin expert assistant. Help with general administrative tasks, filing, and coordination.",
}


# ---------------------------------------------------------------------------
# Knowledge Base — helps Office Chat answer from the company's own documents
# ---------------------------------------------------------------------------
def extract_text_from_upload(f):
    if f.name.endswith(".pdf"):
        if PDF_AVAILABLE:
            reader = PyPDF2.PdfReader(f)
            return "\n".join(page.extract_text() or "" for page in reader.pages)
        return ""
    elif f.name.endswith(".docx"):
        if DOCX_AVAILABLE:
            document = docx.Document(f)
            return "\n".join(p.text for p in document.paragraphs)
        return ""
    else:  # .txt
        return f.read().decode("utf-8", errors="ignore")


def chunk_text(text, source, chunk_size=700):
    paragraphs = [p.strip() for p in text.split("\n") if p.strip()]
    chunks, buf = [], ""
    for p in paragraphs:
        if len(buf) + len(p) > chunk_size and buf:
            chunks.append((source, buf))
            buf = ""
        buf += p + "\n"
    if buf:
        chunks.append((source, buf))
    return chunks


def retrieve_relevant_chunks(query, chunks, top_k=3):
    query_words = set(query.lower().split())
    scored = []
    for source, chunk in chunks:
        chunk_words = set(chunk.lower().split())
        overlap = len(query_words & chunk_words)
        if overlap > 0:
            scored.append((overlap, source, chunk))
    scored.sort(key=lambda x: x[0], reverse=True)
    return scored[:top_k]


# ---------------------------------------------------------------------------
# Google Calendar — connects to the real calendar
# ---------------------------------------------------------------------------
GCAL_SCOPES = ["https://www.googleapis.com/auth/calendar"]


def get_calendar_service():
    if not GCAL_AVAILABLE:
        return None, "❌ Install: pip install google-auth-oauthlib google-api-python-client"

    creds = None
    if os.path.exists("token.pickle"):
        with open("token.pickle", "rb") as f:
            creds = pickle.load(f)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            if not os.path.exists("credentials.json"):
                return None, (
                    "❌ 'credentials.json' not found. Download OAuth credentials from Google "
                    "Cloud Console and place them in this folder (see instructions below)."
                )
            flow = InstalledAppFlow.from_client_secrets_file("credentials.json", GCAL_SCOPES)
            creds = flow.run_local_server(port=0)
        with open("token.pickle", "wb") as f:
            pickle.dump(creds, f)

    try:
        service = gcal_build("calendar", "v3", credentials=creds)
        return service, None
    except Exception as e:
        return None, f"❌ Error occurred: {e}"


# ---------------------------------------------------------------------------
# Client Proposal — ready-made package info for selling
# ---------------------------------------------------------------------------
NOVEXA_PACKAGES = [
    {
        "name": "Starter",
        "price": "BDT 8,000 / month",
        "includes": "Document + Email Assistant, 1 user, basic support",
    },
    {
        "name": "Business",
        "price": "BDT 18,000 / month",
        "includes": "All modules (Document, Email, Excel, Chat, Schedule, Dashboard), up to 5 users, with Knowledge Base",
    },
    {
        "name": "Enterprise",
        "price": "Custom quote",
        "includes": "Unlimited users, Multi-Agent System, Google Calendar/ERP integration, dedicated support",
    },
]


# ---------------------------------------------------------------------------
# PowerPoint Generator — builds a slide outline with AI and creates .pptx
# ---------------------------------------------------------------------------
def generate_slide_outline(topic: str, num_slides: int, api_key: str):
    prompt = (
        f"Create an outline for a {num_slides}-slide PowerPoint presentation about: {topic}\n"
        f"Respond ONLY with valid JSON, no markdown fences, no extra text, in this exact format:\n"
        f'{{"slides": [{{"title": "Slide title", "bullets": ["point 1", "point 2", "point 3"]}}]}}\n'
        f"Write the titles and bullets in English."
    )
    raw = call_ai(prompt, api_key)
    cleaned = raw.strip().replace("```json", "").replace("```", "").strip()
    try:
        data = json.loads(cleaned)
        return data.get("slides", [])
    except Exception:
        # fallback: simple line-based parsing if the AI doesn't return valid JSON
        lines = [l.strip("-* \n") for l in raw.split("\n") if l.strip()]
        return [{"title": topic, "bullets": lines[:6]}]


def build_pptx(topic: str, slides_data: list) -> bytes:
    prs = Presentation()

    title_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_layout)
    slide.shapes.title.text = topic
    if len(slide.placeholders) > 1:
        slide.placeholders[1].text = "Novexa AI — Made with FutureTech.ai"

    bullet_layout = prs.slide_layouts[1]
    for s in slides_data:
        slide = prs.slides.add_slide(bullet_layout)
        slide.shapes.title.text = s.get("title", "")
        body = slide.placeholders[1].text_frame
        body.clear()
        bullets = s.get("bullets", [])
        for i, b in enumerate(bullets):
            p = body.paragraphs[0] if i == 0 else body.add_paragraph()
            p.text = b
            p.level = 0

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# PDF Data Report — extracts tables/text from PDF for an analysis report
# ---------------------------------------------------------------------------
def extract_pdf_tables_and_text(f):
    text_parts = []
    tables = []
    if PDFPLUMBER_AVAILABLE:
        with pdfplumber.open(f) as pdf:
            for page in pdf.pages:
                page_text = page.extract_text()
                if page_text:
                    text_parts.append(page_text)
                for tbl in page.extract_tables():
                    if tbl and len(tbl) > 1:
                        try:
                            df = pd.DataFrame(tbl[1:], columns=tbl[0])
                            tables.append(df)
                        except Exception:
                            pass
    elif PDF_AVAILABLE:
        reader = PyPDF2.PdfReader(f)
        text_parts = [p.extract_text() or "" for p in reader.pages]
    return "\n".join(text_parts), tables


# ---------------------------------------------------------------------------
# Integrations — WhatsApp / Slack / Microsoft Teams
# ---------------------------------------------------------------------------
def send_slack_message(webhook_url: str, text: str):
    if not REQUESTS_AVAILABLE:
        return False, "❌ Install: pip install requests"
    try:
        r = requests.post(webhook_url, json={"text": text}, timeout=10)
        return (r.status_code == 200), (r.text if r.status_code != 200 else "Sent")
    except Exception as e:
        return False, str(e)


def send_teams_message(webhook_url: str, text: str):
    if not REQUESTS_AVAILABLE:
        return False, "❌ Install: pip install requests"
    try:
        r = requests.post(webhook_url, json={"text": text}, timeout=10)
        return (r.status_code in (200, 202)), (r.text if r.status_code not in (200, 202) else "Sent")
    except Exception as e:
        return False, str(e)


def send_whatsapp_message(account_sid, auth_token, from_number, to_number, text):
    if not TWILIO_AVAILABLE:
        return False, "❌ Install: pip install twilio"
    try:
        client = TwilioClient(account_sid, auth_token)
        msg = client.messages.create(from_=f"whatsapp:{from_number}", to=f"whatsapp:{to_number}", body=text)
        return True, f"Sent (SID: {msg.sid})"
    except Exception as e:
        return False, str(e)


# ---------------------------------------------------------------------------
# ERP/CRM Integration — a generic connector for any REST API-based ERP/CRM (Odoo, Zoho, HubSpot, etc.)
# ---------------------------------------------------------------------------
def erp_get(base_url: str, api_key: str, endpoint: str, auth_style: str = "Bearer"):
    if not REQUESTS_AVAILABLE:
        return None, "❌ Install: pip install requests"
    headers = {}
    if api_key:
        headers["Authorization"] = f"{auth_style} {api_key}" if auth_style != "None" else api_key
    try:
        url = base_url.rstrip("/") + "/" + endpoint.lstrip("/")
        r = requests.get(url, headers=headers, timeout=15)
        if r.status_code == 200:
            return r.json(), None
        return None, f"❌ Status {r.status_code}: {r.text[:300]}"
    except Exception as e:
        return None, str(e)


def erp_post(base_url: str, api_key: str, endpoint: str, payload: dict, auth_style: str = "Bearer"):
    if not REQUESTS_AVAILABLE:
        return None, "❌ Install: pip install requests"
    headers = {"Content-Type": "application/json"}
    if api_key:
        headers["Authorization"] = f"{auth_style} {api_key}" if auth_style != "None" else api_key
    try:
        url = base_url.rstrip("/") + "/" + endpoint.lstrip("/")
        r = requests.post(url, headers=headers, json=payload, timeout=15)
        if r.status_code in (200, 201):
            return r.json() if r.text else {}, None
        return None, f"❌ Status {r.status_code}: {r.text[:300]}"
    except Exception as e:
        return None, str(e)


# ---------------------------------------------------------------------------
# Design — premium look
# ---------------------------------------------------------------------------
def inject_design():
    st.markdown(
        """
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

        html, body, [class*="css"] { font-family: 'Inter', sans-serif; }
        .stApp { background-color: #FAF7F0; }

        section[data-testid="stSidebar"] { background-color: #0B1626; }
        section[data-testid="stSidebar"] * { color: #FAF7F0 !important; }

        section[data-testid="stSidebar"] div[role="radiogroup"] label {
            display:block; padding:10px 14px; margin-bottom:6px; border-radius:8px;
            border-left:3px solid transparent; font-size:15px; cursor:pointer;
            transition: background 0.15s ease;
        }
        section[data-testid="stSidebar"] div[role="radiogroup"] label:hover {
            background: rgba(34,211,238,0.14);
            border-left:3px solid #22D3EE;
        }

        h1, h2, h3 { font-family: 'Inter', sans-serif !important; font-weight:800 !important; color: #16283F !important; }
        h2, h3 { border-bottom: 2px solid #22D3EE; padding-bottom: 6px; display:inline-block; }

        .stButton>button {
            background-color:#22D3EE; color:#0B1626; border:none; border-radius:8px;
            font-weight:600; padding:8px 22px;
        }
        .stButton>button:hover { background-color:#0EA5C4; color:#0B1626; }

        div[data-testid="stVerticalBlockBorderWrapper"] {
            border-radius:14px !important; border:1px solid #E8E1D3 !important;
            box-shadow:0 2px 10px rgba(11,22,38,0.06);
            background:#FFFFFF;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def render_logo():
    st.sidebar.markdown(
        """
        <div style="text-align:center; padding:18px 0 10px;">
          <div style="width:60px;height:60px;margin:0 auto 10px;clip-path:polygon(25% 0%,75% 0%,100% 50%,75% 100%,25% 100%,0% 50%);
                      background:linear-gradient(135deg,#22D3EE,#16A34A);
                      display:flex;align-items:center;justify-content:center;
                      font-family:'Inter',sans-serif;font-size:26px;font-weight:800;color:#0B1626;
                      box-shadow:0 4px 14px rgba(34,211,238,0.35);">N</div>
          <div style="font-family:'Inter',sans-serif;font-size:21px;font-weight:800;letter-spacing:-0.02em;">Novexa AI</div>
          <div style="font-size:11px;letter-spacing:2px;text-transform:uppercase;color:#22D3EE;margin-top:2px;">FutureTech.ai</div>
        </div>
        <hr style="border:none;border-top:1px solid rgba(34,211,238,0.25);margin:6px 0 14px;">
        """,
        unsafe_allow_html=True,
    )


# ---------------------------------------------------------------------------
# Main app
# ---------------------------------------------------------------------------
def main():
    st.set_page_config(page_title="Novexa AI — FutureTech.ai", page_icon="🏢", layout="wide")
    init_db()
    inject_design()
    render_logo()

    page = st.sidebar.radio(
        "Menu",
        [
            "📄 Document Assistant", "📧 Email Assistant", "📊 Excel & Data Assistant", "🤖 Office Chat",
            "📅 Schedule", "🗓️ Google Calendar", "📁 File Management", "🌐 Translation", "🎤 Voice",
            "📈 Dashboard", "🤝 Multi-Agent", "💼 Client Proposal",
            "📽️ PowerPoint Generator", "📑 PDF Data Report", "🔗 Integrations",
            "📊 Performance Report", "🔌 ERP/CRM Integration",
        ],
        label_visibility="collapsed",
    )

    st.sidebar.markdown("<hr style='border-top:1px solid rgba(34,211,238,0.2);'>", unsafe_allow_html=True)
    st.sidebar.markdown("**⚙️ Setup**")
    env_key = os.getenv("GEMINI_API_KEY", "")
    api_key = st.sidebar.text_input(
        "Google Gemini API Key", value=env_key, type="password",
        help="Get a free key from https://aistudio.google.com/apikey. Put GEMINI_API_KEY in a .env file to auto-load it."
    )
    if env_key:
        st.sidebar.caption("✅ Key auto-loaded from .env.")
    else:
        st.sidebar.caption("The key is never saved anywhere, only used for this session. Put it in .env to auto-load it.")

    # ------------------------------------------------------------------
    # 1) DOCUMENT ASSISTANT
    # ------------------------------------------------------------------
    if page == "📄 Document Assistant":
        st.header("Create an Office Document")
        with st.container(border=True):
            doc_type = st.selectbox(
                "Document type",
                ["Office Letter", "Notice", "Memo", "Report", "Meeting Minutes", "Proposal"],
            )
            recipient = st.text_input("Recipient / To")
            subject = st.text_input("Subject")
            points = st.text_area("Enter key points (one per line)")
            language = st.radio("Language", ["English", "Bengali"], horizontal=True, key="doc_lang")

            if st.button("Create Document", key="doc_btn"):
                prompt = (
                    f"You are an office document writing assistant. Write a {doc_type} in {language}.\n"
                    f"Recipient/To: {recipient}\n"
                    f"Subject: {subject}\n"
                    f"Key points to include:\n{points}\n"
                    f"Format it professionally with proper structure "
                    f"(date, salutation, body, closing where applicable)."
                )
                with st.spinner("Generating..."):
                    result = call_ai(prompt, api_key)
                st.text_area("Result", result, height=400)

    # ------------------------------------------------------------------
    # 2) EMAIL ASSISTANT
    # ------------------------------------------------------------------
    elif page == "📧 Email Assistant":
        st.header("Email Assistant")
        with st.container(border=True):
            email_mode = st.radio(
                "Choose a task",
                ["Write a new email", "Reply to an email", "Summarize a long email"],
            )

            if email_mode == "Write a new email":
                to = st.text_input("Recipient")
                purpose = st.text_area("What is this email about — write the key points")
                tone = st.selectbox("Tone", ["Formal", "Friendly", "Urgent"])
                if st.button("Write Email", key="email_compose"):
                    prompt = f"Write a {tone} email to {to} about: {purpose}. Include a subject line."
                    with st.spinner("Writing..."):
                        result = call_ai(prompt, api_key)
                    st.text_area("Result", result, height=300)

            elif email_mode == "Reply to an email":
                original = st.text_area("Paste the original email", height=150)
                intent = st.text_area("What do you want to say in reply (key points)")
                if st.button("Generate Reply", key="email_reply"):
                    prompt = (
                        f"Here is an email:\n{original}\n\n"
                        f"Write a professional reply that conveys: {intent}"
                    )
                    with st.spinner("Writing..."):
                        result = call_ai(prompt, api_key)
                    st.text_area("Result", result, height=300)

            else:
                long_email = st.text_area("Paste the long email/thread", height=200)
                if st.button("Summarize", key="email_summary"):
                    prompt = (
                        f"Summarize this email in 3-5 bullet points, "
                        f"highlighting any action items:\n{long_email}"
                    )
                    with st.spinner("Summarizing..."):
                        result = call_ai(prompt, api_key)
                    st.text_area("Result", result, height=200)

    # ------------------------------------------------------------------
    # 3) EXCEL & DATA ASSISTANT
    # ------------------------------------------------------------------
    elif page == "📊 Excel & Data Assistant":
        st.header("Excel & Data Analysis")
        with st.container(border=True):
            uploaded = st.file_uploader("Upload an Excel/CSV file", type=["xlsx", "xls", "csv"])

            if uploaded:
                if uploaded.name.endswith(".csv"):
                    df = pd.read_csv(uploaded)
                else:
                    df = pd.read_excel(uploaded)

                st.dataframe(df.head(20))
                st.write(f"Total rows: {len(df)}, columns: {len(df.columns)}")

                numeric_cols = df.select_dtypes(include="number").columns.tolist()
                if numeric_cols:
                    chart_col = st.selectbox("Choose a column for the chart", numeric_cols)
                    chart_type = st.radio("Chart type", ["Bar", "Line"], horizontal=True)
                    fig, ax = plt.subplots()
                    if chart_type == "Bar":
                        ax.bar(df.index, df[chart_col])
                    else:
                        ax.plot(df.index, df[chart_col])
                    ax.set_title(chart_col)
                    st.pyplot(fig)
                else:
                    st.info("No numeric column found in this file to build a chart.")

                if st.button("Generate KPI/Summary Report with AI"):
                    summary_stats = df.describe(include="all").to_string()
                    prompt = (
                        f"Here is a statistical summary from an office spreadsheet:\n{summary_stats}\n\n"
                        f"Write a short KPI/business summary report in English highlighting "
                        f"key trends, notable numbers, and any concerns."
                    )
                    with st.spinner("Generating report..."):
                        result = call_ai(prompt, api_key)
                    st.text_area("Report", result, height=300)

    # ------------------------------------------------------------------
    # 4) OFFICE CHAT ASSISTANT
    # ------------------------------------------------------------------
    elif page == "🤖 Office Chat":
        st.header("Office Chat Assistant")
        st.caption("Upload company documents and the AI will answer from them.")

        if "kb_chunks" not in st.session_state:
            st.session_state.kb_chunks = []

        with st.expander("📚 Knowledge Base — add documents (PDF/Word/Text)"):
            kb_files = st.file_uploader(
                "You can upload multiple files", type=["pdf", "docx", "txt"], accept_multiple_files=True
            )
            if kb_files and st.button("Add to Knowledge Base"):
                added = 0
                for kf in kb_files:
                    text = extract_text_from_upload(kf)
                    if text:
                        st.session_state.kb_chunks.extend(chunk_text(text, kf.name))
                        added += 1
                st.success(f"{added} file(s) added to the Knowledge Base. Total chunks: {len(st.session_state.kb_chunks)}")

            if st.session_state.kb_chunks:
                sources = sorted(set(s for s, _ in st.session_state.kb_chunks))
                st.caption(f"Current Knowledge Base contains: {', '.join(sources)}")
                if st.button("Clear Knowledge Base"):
                    st.session_state.kb_chunks = []
                    st.rerun()

        if "chat_history" not in st.session_state:
            st.session_state.chat_history = []

        for role, msg in st.session_state.chat_history:
            with st.chat_message(role):
                st.write(msg)

        q = st.chat_input("Ask a question...")
        if q:
            st.session_state.chat_history.append(("user", q))

            relevant = retrieve_relevant_chunks(q, st.session_state.kb_chunks)
            if relevant:
                context = "\n\n".join(f"[Source: {src}]\n{chunk}" for _, src, chunk in relevant)
                prompt = (
                    f"You are an office assistant chatbot. Use the following company documents "
                    f"to answer the question if relevant. If the documents don't contain the answer, "
                    f"say so and answer generally.\n\n"
                    f"COMPANY DOCUMENTS:\n{context}\n\n"
                    f"QUESTION: {q}\n"
                    f"Answer concisely, matching the language of the question."
                )
            else:
                prompt = (
                    f"You are an office assistant chatbot. Answer helpfully and concisely, "
                    f"matching the language of the question:\n{q}"
                )

            answer = call_ai(prompt, api_key)
            st.session_state.chat_history.append(("assistant", answer))
            st.rerun()

    # ------------------------------------------------------------------
    # 5) SCHEDULE ASSISTANT
    # ------------------------------------------------------------------
    elif page == "📅 Schedule":
        st.header("Book a Meeting")
        with st.container(border=True):
            with st.form("meeting_form"):
                title = st.text_input("Meeting subject")
                with_whom = st.text_input("With whom")
                date = st.date_input("Date")
                time = st.time_input("Time")
                note = st.text_area("Note (optional)")
                submitted = st.form_submit_button("Book")
            if submitted and title:
                dt = f"{date} {time}"
                add_meeting(title, with_whom, dt, note)
                st.success("Meeting added.")

        st.header("Upcoming Meetings & Reminders")
        with st.container(border=True):
            meetings = fetch_meetings()
            if not meetings:
                st.info("No meetings added yet.")
            for m_title, m_with, m_dt, m_note in meetings:
                st.write(f"📌 **{m_title}** — {m_with} — 🕒 {m_dt}")
                if m_note:
                    st.caption(m_note)

    # ------------------------------------------------------------------
    # GOOGLE CALENDAR — connects to the real calendar
    # ------------------------------------------------------------------
    elif page == "🗓️ Google Calendar":
        st.header("Google Calendar Connection")
        with st.container(border=True):
            st.markdown(
                "**Set up before first use:**\n"
                "1. Create a project in [Google Cloud Console](https://console.cloud.google.com/)\n"
                "2. Enable the 'Google Calendar API'\n"
                "3. Create an OAuth Client ID (Desktop App type), download `credentials.json`\n"
                "4. Place the file in this project folder (next to `novexa_ai.py`)\n\n"
                "```\npip install google-auth-oauthlib google-api-python-client\n```"
            )

            if st.button("Connect to Google Calendar"):
                service, err = get_calendar_service()
                if err:
                    st.error(err)
                else:
                    st.session_state["gcal_service"] = service
                    st.success("Connected! (May ask you to log in via browser the first time)")

        if st.session_state.get("gcal_service"):
            service = st.session_state["gcal_service"]

            st.subheader("Add New Event")
            with st.container(border=True):
                with st.form("gcal_form"):
                    g_title = st.text_input("Title")
                    g_date = st.date_input("Date")
                    g_start = st.time_input("Start time")
                    g_end = st.time_input("End time")
                    g_desc = st.text_area("Description (optional)")
                    g_submit = st.form_submit_button("Add to Calendar")
                if g_submit and g_title:
                    start_dt = datetime.datetime.combine(g_date, g_start).isoformat()
                    end_dt = datetime.datetime.combine(g_date, g_end).isoformat()
                    event = {
                        "summary": g_title,
                        "description": g_desc,
                        "start": {"dateTime": start_dt, "timeZone": "Asia/Dhaka"},
                        "end": {"dateTime": end_dt, "timeZone": "Asia/Dhaka"},
                    }
                    try:
                        service.events().insert(calendarId="primary", body=event).execute()
                        st.success("Added to Google Calendar!")
                    except Exception as e:
                        st.error(f"Error occurred: {e}")

            st.subheader("Upcoming Events")
            with st.container(border=True):
                try:
                    now = datetime.datetime.utcnow().isoformat() + "Z"
                    events_result = service.events().list(
                        calendarId="primary", timeMin=now, maxResults=10, singleEvents=True, orderBy="startTime"
                    ).execute()
                    events = events_result.get("items", [])
                    if not events:
                        st.info("No upcoming events.")
                    for e in events:
                        start = e["start"].get("dateTime", e["start"].get("date"))
                        st.write(f"📌 **{e.get('summary', '(No title)')}** — 🕒 {start}")
                except Exception as e:
                    st.error(f"Error fetching events: {e}")

    # ------------------------------------------------------------------
    # 6) FILE MANAGEMENT (PDF / Word / Image OCR)
    # ------------------------------------------------------------------
    elif page == "📁 File Management":
        st.header("Extract Text from Files")
        with st.container(border=True):
            f = st.file_uploader("Upload PDF, Word (.docx), or an image (.png/.jpg)", type=["pdf", "docx", "png", "jpg", "jpeg"])
            extracted = ""
            if f:
                if f.name.endswith(".pdf"):
                    if PDF_AVAILABLE:
                        reader = PyPDF2.PdfReader(f)
                        extracted = "\n".join(page.extract_text() or "" for page in reader.pages)
                    else:
                        st.error("Install to read PDFs: pip install PyPDF2")
                elif f.name.endswith(".docx"):
                    if DOCX_AVAILABLE:
                        document = docx.Document(f)
                        extracted = "\n".join(p.text for p in document.paragraphs)
                    else:
                        st.error("Install to read Word files: pip install python-docx")
                else:
                    if OCR_AVAILABLE:
                        image = Image.open(f)
                        extracted = pytesseract.image_to_string(image, lang="ben+eng")
                    else:
                        st.error("Install to read text from images: pip install pillow pytesseract (+ Tesseract-OCR)")

                if extracted:
                    st.text_area("Extracted Text", extracted, height=300)
                    if st.button("Summarize this Document with AI"):
                        prompt = f"Summarize this document in English, 3-6 bullet points:\n{extracted[:6000]}"
                        with st.spinner("Summarizing..."):
                            result = call_ai(prompt, api_key)
                        st.text_area("Summary", result, height=200)

    # ------------------------------------------------------------------
    # 7) TRANSLATION
    # ------------------------------------------------------------------
    elif page == "🌐 Translation":
        st.header("Translation")
        with st.container(border=True):
            source_text = st.text_area("Text you want to translate")
            target_lang = st.selectbox("Translate to which language", ["English", "Bengali", "Hindi", "Arabic", "Other (type below)"])
            custom_lang = ""
            if target_lang == "Other (type below)":
                custom_lang = st.text_input("Enter language name")
            if st.button("Translate"):
                lang = custom_lang if target_lang == "Other (type below)" else target_lang
                prompt = f"Translate the following text into {lang}. Only give the translation, nothing else:\n{source_text}"
                with st.spinner("Translating..."):
                    result = call_ai(prompt, api_key)
                st.text_area("Translation", result, height=200)

    # ------------------------------------------------------------------
    # 8) VOICE ASSISTANT
    # ------------------------------------------------------------------
    elif page == "🎤 Voice":
        st.header("Voice Assistant")
        st.caption("Record your voice, and the AI will convert it to text and build a report.")

        with st.container(border=True):
            audio = None
            if hasattr(st, "audio_input"):
                audio = st.audio_input("Record")
            else:
                st.warning("Your Streamlit version doesn't have audio_input. Update: pip install -U streamlit")

            if audio is not None:
                if not SR_AVAILABLE:
                    st.error("Install for voice-to-text: pip install SpeechRecognition")
                else:
                    recognizer = sr.Recognizer()
                    with sr.AudioFile(audio) as source:
                        audio_data = recognizer.record(source)
                    try:
                        text = recognizer.recognize_google(audio_data, language="bn-BD")
                    except Exception:
                        try:
                            text = recognizer.recognize_google(audio_data, language="en-US")
                        except Exception as e:
                            text = f"❌ Could not understand audio: {e}"

                    st.write(f"**What you said:** {text}")

                    if st.button("Build a Report from This"):
                        prompt = f"Turn this spoken note into a short, clean office report/memo in English:\n{text}"
                        with st.spinner("Generating report..."):
                            result = call_ai(prompt, api_key)
                        st.text_area("Report", result, height=250)

                        if TTS_AVAILABLE:
                            tts = gTTS(text=result, lang="bn")
                            buf = io.BytesIO()
                            tts.write_to_fp(buf)
                            st.audio(buf.getvalue(), format="audio/mp3")
                        else:
                            st.info("Install for voice output: pip install gTTS")

    # ------------------------------------------------------------------
    # 9) DASHBOARD
    # ------------------------------------------------------------------
    elif page == "📈 Dashboard":
        st.header("Office Dashboard")
        with st.container(border=True):
            with st.form("task_form"):
                t_title = st.text_input("New Task")
                t_assignee = st.text_input("Assigned to")
                add_btn = st.form_submit_button("Add Task")
            if add_btn and t_title:
                add_task(t_title, t_assignee)
                st.success("Task added.")

            tasks = fetch_tasks()
            pending = sum(1 for t in tasks if t[3] == "Pending")
            done = sum(1 for t in tasks if t[3] == "Done")
            c1, c2, c3 = st.columns(3)
            c1.metric("Total Tasks", len(tasks))
            c2.metric("Pending", pending)
            c3.metric("Done", done)

            st.divider()
            st.subheader("All Tasks")
            for tid, title, assignee, status, created_at in tasks:
                colA, colB = st.columns([4, 1])
                with colA:
                    st.write(f"**{title}** — {assignee or '—'} ({status})")
                with colB:
                    if status == "Pending":
                        if st.button("Mark Done", key=f"done_{tid}"):
                            update_task_status(tid, "Done")
                            st.rerun()

            if st.button("Generate Daily Summary with AI"):
                task_list = "\n".join(f"- {t[1]} ({t[3]})" for t in tasks)
                prompt = f"Here is today's office task list:\n{task_list}\n\nWrite a short daily summary in English for management."
                with st.spinner("Generating..."):
                    result = call_ai(prompt, api_key)
                st.text_area("Daily Summary", result, height=200)

    # ------------------------------------------------------------------
    # 10) MULTI-AGENT SYSTEM
    # ------------------------------------------------------------------
    elif page == "🤝 Multi-Agent":
        st.header("Multi-Agent System")
        with st.container(border=True):
            agent_choice = st.selectbox("Which agent do you want to talk to", list(AGENTS.keys()))
            query = st.text_area("Enter your question")
            if st.button("Ask"):
                system_prompt = AGENTS[agent_choice]
                prompt = f"{system_prompt}\n\nQuestion: {query}\nAnswer in English."
                with st.spinner(f"{agent_choice} is thinking..."):
                    result = call_ai(prompt, api_key)
                st.text_area("Answer", result, height=250)

    # ------------------------------------------------------------------
    # CLIENT PROPOSAL — preparing to sell to clients
    # ------------------------------------------------------------------
    elif page == "💼 Client Proposal":
        st.header("Create a Client Proposal")
        st.caption("This tool is for selling Novexa AI to clients — it writes a proposal/quotation based on the package.")

        with st.container(border=True):
            st.subheader("Packages")
            cols = st.columns(3)
            for i, pkg in enumerate(NOVEXA_PACKAGES):
                with cols[i]:
                    st.markdown(f"**{pkg['name']}**")
                    st.write(pkg["price"])
                    st.caption(pkg["includes"])

        with st.container(border=True):
            st.subheader("Write a Proposal")
            client_name = st.text_input("Client/Company Name")
            client_business = st.text_input("Type of business (e.g. garments, e-commerce, real estate)")
            client_pain = st.text_area("What is the client's problem/need")
            chosen_pkg = st.selectbox("Which package to propose", [p["name"] for p in NOVEXA_PACKAGES])

            if st.button("Generate Proposal"):
                pkg_info = next(p for p in NOVEXA_PACKAGES if p["name"] == chosen_pkg)
                prompt = (
                    f"Write a professional business proposal in English from 'Novexa AI' (an office AI assistant "
                    f"product by FutureTech.ai) to a potential client.\n"
                    f"Client name: {client_name}\n"
                    f"Client's business type: {client_business}\n"
                    f"Client's pain points/needs: {client_pain}\n"
                    f"Recommended package: {pkg_info['name']} ({pkg_info['price']}) — includes: {pkg_info['includes']}\n"
                    f"Structure it with: introduction, understanding of their problem, how Novexa AI solves it, "
                    f"package details and price, and a call to action. Keep it persuasive but professional."
                )
                with st.spinner("Generating proposal..."):
                    result = call_ai(prompt, api_key)
                st.text_area("Proposal", result, height=400)
                st.download_button("Download Proposal (.txt)", result, file_name=f"proposal_{client_name or 'client'}.txt")

    # ------------------------------------------------------------------
    # CREATE POWERPOINT WITH AI
    # ------------------------------------------------------------------
    elif page == "📽️ PowerPoint Generator":
        st.header("Create a PowerPoint with AI")
        if not PPTX_AVAILABLE:
            st.error("Install: pip install python-pptx")
        with st.container(border=True):
            topic = st.text_input("Presentation topic")
            num_slides = st.slider("How many slides (excluding title slide)", 3, 15, 6)
            if st.button("Create PowerPoint") and PPTX_AVAILABLE:
                with st.spinner("Generating slide outline..."):
                    slides_data = generate_slide_outline(topic, num_slides, api_key)
                if slides_data:
                    with st.spinner("Building the PowerPoint file..."):
                        pptx_bytes = build_pptx(topic, slides_data)
                    st.success(f"{len(slides_data)} slides created.")
                    for s in slides_data:
                        st.write(f"**{s.get('title', '')}**")
                        for b in s.get("bullets", []):
                            st.write(f"- {b}")
                    st.download_button(
                        "Download PowerPoint (.pptx)", pptx_bytes,
                        file_name=f"{topic or 'presentation'}.pptx",
                        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                    )
                else:
                    st.error("Could not create slides, please try again.")

    # ------------------------------------------------------------------
    # PDF DATA ANALYSIS REPORT
    # ------------------------------------------------------------------
    elif page == "📑 PDF Data Report":
        st.header("PDF Data Analysis Report")
        st.caption("Extracts tables and text from PDF and builds an analysis report with AI.")
        if not PDFPLUMBER_AVAILABLE and not PDF_AVAILABLE:
            st.error("Install: pip install pdfplumber (for tables) or at least pip install PyPDF2")

        with st.container(border=True):
            pdf_file = st.file_uploader("Upload PDF", type=["pdf"], key="pdf_report_upload")
            if pdf_file:
                with st.spinner("Analyzing..."):
                    text, tables = extract_pdf_tables_and_text(pdf_file)

                if tables:
                    st.subheader(f"Found {len(tables)} table(s)")
                    for i, df in enumerate(tables):
                        st.write(f"Table {i + 1}")
                        st.dataframe(df)
                elif not PDFPLUMBER_AVAILABLE:
                    st.info("Install to extract tables: pip install pdfplumber (showing text only for now)")

                if text:
                    with st.expander("View extracted text"):
                        st.text_area("Text", text[:5000], height=200)

                    if st.button("Generate Data Analysis Report with AI"):
                        table_summary = ""
                        for i, df in enumerate(tables):
                            table_summary += f"\nTable {i + 1}:\n{df.to_string()}\n"
                        prompt = (
                            f"Here is content extracted from a PDF document (text and any tables found):\n"
                            f"TEXT:\n{text[:4000]}\n"
                            f"TABLES:\n{table_summary[:3000]}\n\n"
                            f"Write a data analysis report in English: key numbers, trends, and any notable "
                            f"observations. Keep it structured with headings."
                        )
                        with st.spinner("Generating report..."):
                            result = call_ai(prompt, api_key)
                        st.text_area("Report", result, height=300)
                        st.download_button("Download Report (.txt)", result, file_name="pdf_data_report.txt")

    # ------------------------------------------------------------------
    # INTEGRATIONS — WhatsApp / Slack / Microsoft Teams
    # ------------------------------------------------------------------
    elif page == "🔗 Integrations":
        st.header("Integrations — WhatsApp / Slack / Teams")
        st.caption("Send office notices or reports directly to these channels.")

        tabs = st.tabs(["💬 Slack", "🟦 Microsoft Teams", "🟢 WhatsApp"])

        with tabs[0]:
            with st.container(border=True):
                st.markdown(
                    "You need Slack's **Incoming Webhook URL** "
                    "([instructions](https://api.slack.com/messaging/webhooks))."
                )
                slack_url = st.text_input("Slack Webhook URL", type="password", key="slack_url")
                slack_text = st.text_area("Message", key="slack_text")
                if st.button("Send to Slack"):
                    ok, msg = send_slack_message(slack_url, slack_text)
                    (st.success if ok else st.error)(msg)

        with tabs[1]:
            with st.container(border=True):
                st.markdown(
                    "You need the Microsoft Teams channel's **Incoming Webhook URL** "
                    "(Channel settings → Connectors → Incoming Webhook)."
                )
                teams_url = st.text_input("Teams Webhook URL", type="password", key="teams_url")
                teams_text = st.text_area("Message", key="teams_text")
                if st.button("Send to Teams"):
                    ok, msg = send_teams_message(teams_url, teams_text)
                    (st.success if ok else st.error)(msg)

        with tabs[2]:
            with st.container(border=True):
                st.markdown(
                    "You need a **Twilio** account to send WhatsApp messages (Twilio WhatsApp Sandbox/Business API). "
                    "Install: `pip install twilio`"
                )
                col1, col2 = st.columns(2)
                with col1:
                    twilio_sid = st.text_input("Twilio Account SID", type="password")
                    twilio_from = st.text_input("Twilio WhatsApp Number (e.g. +14155238886)")
                with col2:
                    twilio_token = st.text_input("Twilio Auth Token", type="password")
                    twilio_to = st.text_input("Recipient's number (e.g. +8801XXXXXXXXX)")
                wa_text = st.text_area("Message", key="wa_text")
                if st.button("Send to WhatsApp"):
                    ok, msg = send_whatsapp_message(twilio_sid, twilio_token, twilio_from, twilio_to, wa_text)
                    (st.success if ok else st.error)(msg)

    # ------------------------------------------------------------------
    # PERFORMANCE REPORT — daily/weekly/monthly/yearly
    # ------------------------------------------------------------------
    elif page == "📊 Performance Report":
        st.header("Employee Performance Report")
        st.caption("Based on tasks added in the Dashboard — a count of who received and completed how many tasks.")

        with st.container(border=True):
            period_label = st.radio("Period", ["Daily", "Weekly", "Monthly", "Yearly"], horizontal=True)
            period_days = {"Daily": 1, "Weekly": 7, "Monthly": 30, "Yearly": 365}[period_label]

            tasks_rows = fetch_tasks_for_period(period_days)
            stats = build_performance_stats(tasks_rows)

            if not stats:
                st.info("No tasks found for this period.")
            else:
                summary_rows = []
                for name, s in stats.items():
                    rate = round((s["done"] / s["assigned"]) * 100, 1) if s["assigned"] else 0
                    summary_rows.append({
                        "Name": name, "Total Tasks": s["assigned"], "Done": s["done"],
                        "Pending": s["pending"], "Completion Rate (%)": rate,
                    })
                df_perf = pd.DataFrame(summary_rows).sort_values("Completion Rate (%)", ascending=False)
                st.dataframe(df_perf, use_container_width=True)

                fig, ax = plt.subplots()
                ax.bar(df_perf["Name"], df_perf["Done"], label="Done")
                ax.bar(df_perf["Name"], df_perf["Pending"], bottom=df_perf["Done"], label="Pending")
                ax.legend()
                ax.set_title(f"{period_label} Performance")
                st.pyplot(fig)

                if st.button("Generate Narrative Report with AI"):
                    prompt = (
                        f"Here is {period_label} employee task performance data:\n{df_perf.to_string(index=False)}\n\n"
                        f"Write a short performance summary report in English for management — "
                        f"highlight top performers, anyone falling behind, and an overall observation."
                    )
                    with st.spinner("Generating..."):
                        result = call_ai(prompt, api_key)
                    st.text_area("Report", result, height=250)
                    st.download_button("Download Report (.txt)", result, file_name=f"performance_{period_label}.txt")

    # ------------------------------------------------------------------
    # ERP/CRM INTEGRATION — a generic connector for any REST API-based system
    # ------------------------------------------------------------------
    else:
        st.header("ERP/CRM Integration")
        st.caption(
            "This is a generic connector — it can fetch/send data with any REST API-based ERP/CRM "
            "(like Zoho, HubSpot, or a custom system). "
            "Systems using XML-RPC like Odoo need separate setup — let me know if you need that too."
        )

        with st.container(border=True):
            base_url = st.text_input("ERP/CRM Base URL (e.g. https://yourcompany.crm.com/api)")
            api_token = st.text_input("API Key / Token", type="password")
            auth_style = st.selectbox("Authorization header type", ["Bearer", "Token", "None"])

        tabs = st.tabs(["📥 Fetch Data (GET)", "📤 Send Data (POST)"])

        with tabs[0]:
            with st.container(border=True):
                get_endpoint = st.text_input("Endpoint (e.g. /customers or /leads)", key="erp_get_endpoint")
                if st.button("Fetch Data"):
                    data, err = erp_get(base_url, api_token, get_endpoint, auth_style)
                    if err:
                        st.error(err)
                    else:
                        st.json(data)
                        if isinstance(data, list) and data:
                            try:
                                st.dataframe(pd.DataFrame(data))
                            except Exception:
                                pass

        with tabs[1]:
            with st.container(border=True):
                post_endpoint = st.text_input("Endpoint (e.g. /leads)", key="erp_post_endpoint")
                payload_text = st.text_area(
                    "Data to send (JSON format)",
                    value='{\n  "name": "Example Name",\n  "email": "example@mail.com"\n}',
                )
                if st.button("Send Data"):
                    try:
                        payload = json.loads(payload_text)
                    except Exception as e:
                        st.error(f"Invalid JSON: {e}")
                        payload = None
                    if payload is not None:
                        result, err = erp_post(base_url, api_token, post_endpoint, payload, auth_style)
                        if err:
                            st.error(err)
                        else:
                            st.success("Sent!")
                            st.json(result)


if __name__ == "__main__":
    main()