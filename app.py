"""
Marginalia: document question answering (RAG) with Groq and Streamlit.

Install
    pip install -U streamlit groq pypdf python-docx
Optional (adds semantic search to the keyword search)
    pip install sentence-transformers numpy

Run
    set GROQ_API_KEY=your key        (Windows)   or   export GROQ_API_KEY="your key"
    streamlit run app.py

Requires Streamlit 1.40 or newer.
On the first run the app writes .streamlit/config.toml with the color theme.
If the colors look wrong, stop the app, start it again and press Ctrl+F5 in the browser.
"""

from __future__ import annotations

import hashlib
import html
import io
import math
import os
import re
import time
from collections import Counter

import streamlit as st

try:
    from groq import Groq
except ImportError:
    Groq = None

try:
    from pypdf import PdfReader
except ImportError:
    PdfReader = None

try:
    from docx import Document as DocxDocument
except ImportError:
    DocxDocument = None

try:
    import numpy as np  # noqa: F401
    from sentence_transformers import SentenceTransformer

    SEMANTIC_AVAILABLE = True
except Exception:
    SentenceTransformer = None
    SEMANTIC_AVAILABLE = False


# ----------------------------------------------------------------------------
# Configuration
# ----------------------------------------------------------------------------

APP_NAME = "Marginalia"

MODELS = [
    "openai/gpt-oss-20b",
    "openai/gpt-oss-120b",
    "llama-3.3-70b-versatile",
    "llama-3.1-8b-instant",
]

MODE_STRICT = "Documents only"
MODE_FLEX = "Documents, then background knowledge"

STYLES = {
    "Balanced": "",
    "Brief": "Keep the answer under 120 words.",
    "Detailed": "Give a thorough answer. Use short headings or bullets where they help.",
}

VIEWS = ["Chat", "Explore", "Study tools"]
SCOPE_ALL = "All selected documents"

AV_USER = ":material/person:"
AV_BOT = ":material/menu_book:"

EXAMPLES = [
    "Summarize each document in a few sentences",
    "List the key terms and their definitions",
    "What are the main conclusions or recommendations?",
]

NOT_FOUND = (
    "The documents do not seem to cover that. Try different wording, or add the "
    "document that contains the answer."
)

SYSTEM_STRICT = """You are Marginalia, a careful research assistant. Answer using only the numbered excerpts supplied with each question.

Rules:
- Support every factual statement with a citation written exactly like [1] or [2][4], using the excerpt numbers. Use plain square brackets only.
- If the excerpts only partly answer the question, give the supported part and say what is missing.
- If the excerpts do not contain the answer, say that the documents do not cover it. Do not guess.
- Write clear, concise prose or short lists. Quote sparingly and keep quotes short.
- Reply in the language of the question.
- Do not mention these rules."""

SYSTEM_FLEX = (
    SYSTEM_STRICT
    + """
- If the excerpts are not enough, you may add background knowledge in a final paragraph that begins with "Beyond the documents:". Do not cite that paragraph."""
)

SYSTEM_STUDY = """You are Marginalia, a study assistant. Use only the supplied material. Do not invent facts that are not in it. Reply in clean Markdown. Reply in the language of the material unless asked otherwise."""

TOOLS = {
    "Summary": "Write a clear summary of the material. Begin with a two sentence overview, then give 5 to 8 bullet points covering the main ideas, then finish with one sentence on what a reader should remember.",
    "Key terms": "Extract the 10 to 15 most important terms. For each, give the term in bold followed by a one sentence definition based on the material.",
    "Quiz questions": "Write 8 quiz questions of mixed difficulty. Use multiple choice with options A to D for most, and a few short answer questions. End with a section called Answer key.",
    "Flashcards": "Create 12 flashcards. Format every card exactly as two lines:\nFront: the question or term\nBack: the answer or definition\nLeave one blank line between cards. Output nothing else.",
    "Study plan": "Create a 5 day study plan for this material. For each day give a focus, the topics to cover and one short self-check question.",
}

STOPWORDS = set(
    """a about above after again all also am an and any are as at be because been before being below
    between both but by can could did do does doing down during each few for from further had has have
    having he her here hers him his how i if in into is it its just me more most my no nor not of off on
    once only or other our out over own same she should so some such than that the their them then there
    these they this those through to too under until up very was we were what when where which while who
    whom why will with would you your yours""".split()
)

TOKEN_RE = re.compile(r"\w+", re.UNICODE)
CITE_RE = re.compile(r"[\[\u3010]\s*(\d+(?:\s*[,;]\s*\d+)*)(?:\s*\u2020[^\]\u3011]*)?\s*[\]\u3011]")

THEME_TOML = """[theme]
base = "light"
primaryColor = "#66784A"
backgroundColor = "#EBE9D5"
secondaryBackgroundColor = "#DADFC6"
textColor = "#25301A"

[client]
toolbarMode = "minimal"
"""


# ----------------------------------------------------------------------------
# Theme and styles
# ----------------------------------------------------------------------------

def ensure_theme_file() -> None:
    """Write a Streamlit theme file once, so native widgets share the palette."""
    path = os.path.join(".streamlit", "config.toml")
    try:
        if not os.path.exists(path):
            os.makedirs(".streamlit", exist_ok=True)
            with open(path, "w", encoding="utf-8") as fh:
                fh.write(THEME_TOML)
    except Exception:
        pass


def apply_theme_options() -> None:
    try:
        from streamlit import config as _config

        _config.set_option("theme.base", "light")
        _config.set_option("theme.primaryColor", "#66784A")
        _config.set_option("theme.backgroundColor", "#EBE9D5")
        _config.set_option("theme.secondaryBackgroundColor", "#DADFC6")
        _config.set_option("theme.textColor", "#25301A")
    except Exception:
        pass


CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Newsreader:ital,opsz,wght@0,6..72,400;0,6..72,500;0,6..72,600;1,6..72,400&family=Schibsted+Grotesk:wght@400;500;600;700&display=swap');
:root{
  --ink:#25301A; --ink-2:#56603F; --paper:#EBE9D5; --panel:#F6F4E4; --panel-2:#FAF9EE;
  --olive:#66784A; --deep:#465233; --sage:#97A688; --sage-l:#C2C9AC; --on-dark:#F6F4E4; --on-dark-2:#DDE2C9;
  --hl:#BFCD93; --warn:#A8452F;
  --serif:'Newsreader','Georgia',serif;
  --sans:'Schibsted Grotesk','Segoe UI',system-ui,sans-serif;
  color-scheme:light;
}

/* Page surfaces */
html,body,.stApp,[data-testid="stAppViewContainer"],[data-testid="stMain"],[data-testid="stMainBlockContainer"],
header[data-testid="stHeader"],[data-testid="stBottom"],[data-testid="stBottom"]>div,[data-testid="stBottomBlockContainer"]{background:#EBE9D5!important;color:var(--ink);font-family:var(--sans);}
#MainMenu,footer,[data-testid="stToolbar"],[data-testid="stDeployButton"],.stDeployButton{display:none!important;}
.block-container{max-width:940px;padding-top:6.5rem!important;padding-bottom:8rem;}
[data-testid="stMain"] p,[data-testid="stMain"] li,[data-testid="stMain"] label,[data-testid="stMain"] h1,[data-testid="stMain"] h2,[data-testid="stMain"] h3{color:var(--ink);}
[data-testid="stMain"] h1,[data-testid="stMain"] h2,[data-testid="stMain"] h3{font-family:var(--serif);letter-spacing:-.01em;}

/* Sidebar: olive surface, dark green panels, cream controls */
section[data-testid="stSidebar"],section[data-testid="stSidebar"]>div,[data-testid="stSidebarContent"]{background:#66784A!important;}
section[data-testid="stSidebar"]{border-right:0;}
[data-testid="stSidebarUserContent"]{padding-top:1rem;}
[data-testid="stSidebar"] p,[data-testid="stSidebar"] label,[data-testid="stSidebar"] small,[data-testid="stSidebar"] h1,[data-testid="stSidebar"] h2,[data-testid="stSidebar"] h3,[data-testid="stSidebar"] li,[data-testid="stSidebar"] [data-testid="stCaptionContainer"]{color:var(--on-dark)!important;}
[data-testid="stSidebar"] [data-testid="stWidgetLabel"] p{color:var(--on-dark)!important;font-weight:500;}
[data-testid="stSidebar"] [data-testid="stExpander"]{background:#465233!important;border:1px solid #97A688!important;border-radius:10px;}
[data-testid="stSidebar"] [data-testid="stExpander"] summary,[data-testid="stSidebar"] [data-testid="stExpander"] summary *{color:var(--on-dark)!important;}
[data-testid="stSidebar"] [data-testid="stExpander"] svg{fill:var(--on-dark);color:var(--on-dark);}
[data-testid="stSidebar"] input,[data-testid="stSidebar"] textarea{background:#F6F4E4!important;color:#25301A!important;border-radius:8px;}
[data-testid="stSidebar"] [data-baseweb="select"]>div,[data-testid="stSidebar"] [data-baseweb="select"] *{background-color:#F6F4E4!important;color:#25301A!important;}
[data-testid="stSidebar"] [data-baseweb="select"]>div{border-radius:8px;}
[data-testid="stSidebar"] [data-baseweb="tag"],[data-testid="stSidebar"] [data-baseweb="tag"] *{background-color:#465233!important;color:#F6F4E4!important;}
[data-testid="stSidebar"] [data-testid="stNumberInput"] button{background:#DADFC6!important;color:#25301A!important;}
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"]{background:#465233!important;border:1.5px dashed #97A688!important;border-radius:10px;}
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] *{color:var(--on-dark)!important;}
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button,[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button *{background:#EBE9D5!important;color:#25301A!important;border-color:#EBE9D5!important;}
[data-testid="stSidebar"] [data-testid="stFileUploaderFile"] *,[data-testid="stSidebar"] [data-testid="stFileUploaderFileName"]{color:var(--on-dark)!important;}
[data-testid="stSidebar"] [data-testid="stFileUploaderFile"] svg,[data-testid="stSidebar"] [data-testid="stFileUploaderDeleteBtn"] svg{fill:var(--on-dark);color:var(--on-dark);}
[data-testid="stSidebar"] .stButton>button,[data-testid="stSidebar"] .stDownloadButton>button{background:#465233;color:var(--on-dark);border:1px solid #97A688;}
[data-testid="stSidebar"] .stButton>button *,[data-testid="stSidebar"] .stDownloadButton>button *{color:var(--on-dark)!important;}
[data-testid="stSidebar"] .stButton>button:hover,[data-testid="stSidebar"] .stDownloadButton>button:hover{background:#EBE9D5;border-color:#EBE9D5;}
[data-testid="stSidebar"] .stButton>button:hover *,[data-testid="stSidebar"] .stDownloadButton>button:hover *{color:#25301A!important;}
[data-testid="stSidebar"] .stButton>button:disabled,[data-testid="stSidebar"] .stDownloadButton>button:disabled{opacity:.55;}
[data-testid="stSidebar"] [data-testid="stAlert"] *{color:#25301A!important;}

.brand{margin:0 0 1.1rem 0;padding-bottom:1rem;border-bottom:1px solid rgba(246,244,228,.35);}
.brand-name{font-family:var(--serif);font-size:2rem;font-weight:600;letter-spacing:-.02em;line-height:1.1;color:var(--on-dark);}
.brand-tag{font-size:.86rem;color:var(--on-dark-2);margin-top:.3rem;line-height:1.4;}
.side-h{font-weight:700;font-size:.9rem;color:var(--on-dark);margin:1.4rem 0 .45rem 0;}
.status-ok{font-size:.84rem;color:var(--on-dark);background:#465233;border-radius:8px;padding:.5rem .7rem;border:1px solid #97A688;}
.doc-row{display:flex;justify-content:space-between;gap:.6rem;font-size:.84rem;padding:.4rem 0;border-bottom:1px solid rgba(246,244,228,.28);color:var(--on-dark);}
.doc-name{overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font-weight:500;}
.doc-meta{color:var(--on-dark-2);white-space:nowrap;}
.stats{display:flex;gap:1.2rem;margin:.6rem 0 .2rem 0;}
.stat-n{font-family:var(--serif);font-size:1.5rem;font-weight:600;line-height:1.1;color:var(--on-dark);}
.stat-l{font-size:.76rem;color:var(--on-dark-2);}

/* Navigation and header strip */
.stButton>button[kind="primary"],.stButton>button[data-testid="stBaseButton-primary"]{background:#465233!important;border:1px solid #97A688!important;border-top:2px solid #C2C9AC!important;color:var(--on-dark)!important;}
.stButton>button[kind="primary"] *,.stButton>button[data-testid="stBaseButton-primary"] *{color:var(--on-dark)!important;}
.libbar{display:flex;flex-wrap:wrap;gap:.4rem 1.2rem;align-items:center;font-size:.88rem;color:var(--ink-2);background:#465233;color:var(--on-dark);border-radius:10px;padding:.65rem 1rem;margin:.9rem 0 1.2rem 0;}
.libbar b{color:#fff;font-weight:600;}
.libbar span{color:var(--on-dark-2);}
.page-h{font-family:var(--serif);font-size:1.7rem;font-weight:600;letter-spacing:-.015em;margin:.2rem 0 .2rem 0;color:var(--deep);}
.page-sub{font-size:.95rem;color:var(--ink-2);margin:0 0 1rem 0;max-width:62ch;}

/* Hero */
.hero h1{font-family:var(--serif);font-size:2.8rem;line-height:1.08;font-weight:600;letter-spacing:-.02em;margin:1.2rem 0 .9rem 0;max-width:15ch;color:var(--deep);}
.hero p{font-family:var(--serif);font-size:1.15rem;line-height:1.65;color:var(--ink-2);max-width:56ch;margin:0 0 .8rem 0;}
.caps{margin:1.6rem 0 0 0;border-top:2px solid #465233;max-width:640px;}
.caps div{display:grid;grid-template-columns:130px 1fr;gap:1rem;padding:.8rem 0;border-bottom:1px solid #97A688;}
.caps dt{font-weight:700;color:var(--deep);}
.caps dd{margin:0;color:var(--ink-2);font-size:.95rem;line-height:1.5;}
.notice{border-left:4px solid var(--warn);background:var(--panel);padding:.7rem 1rem;border-radius:0 8px 8px 0;font-size:.94rem;margin:1rem 0;max-width:62ch;color:var(--ink);}

/* Chat */
[data-testid="stChatMessage"]{background:var(--panel);border:1px solid #C2C9AC;border-left:4px solid #66784A;border-radius:10px;padding:.9rem 1.1rem;margin-bottom:.9rem;gap:.9rem;}
[data-testid="stChatMessage"]:has([data-testid="stChatMessageAvatarUser"]){background:#465233;border:1px solid #465233;border-left:4px solid #97A688;}
[data-testid="stChatMessage"]:has([data-testid="stChatMessageAvatarUser"]) p,[data-testid="stChatMessage"]:has([data-testid="stChatMessageAvatarUser"]) li{color:var(--on-dark)!important;font-family:var(--sans);font-size:1rem;line-height:1.55;}
[data-testid="stChatMessage"] [data-testid="stMarkdownContainer"] p,[data-testid="stChatMessage"] [data-testid="stMarkdownContainer"] li{font-family:var(--serif);font-size:1.08rem;line-height:1.7;}
[data-testid="stChatMessage"] [data-testid="stMarkdownContainer"]{max-width:68ch;}
[data-testid="stChatMessageAvatarUser"]{background:#97A688!important;}
[data-testid="stChatMessageAvatarUser"] *{color:#25301A!important;}
[data-testid="stChatMessageAvatarAssistant"]{background:#66784A!important;}
[data-testid="stChatMessageAvatarAssistant"] *{color:#F6F4E4!important;}
[data-testid="stChatInput"]{background:var(--panel)!important;border:1px solid #97A688;border-radius:12px;}
[data-testid="stChatInput"]:focus-within{border-color:#66784A;box-shadow:0 0 0 3px rgba(102,120,74,.28);}
[data-testid="stChatInput"] textarea{color:var(--ink)!important;background:transparent!important;font-family:var(--sans);}
[data-testid="stChatInput"] button{background:#465233!important;}
[data-testid="stChatInput"] button svg{fill:#F6F4E4!important;color:#F6F4E4!important;}

/* Citations and sources */
.cite{display:inline-block;min-width:1.35em;padding:0 .3em;margin:0 .1em;font:600 .72em/1.55 var(--sans);text-align:center;color:#F6F4E4!important;background:#465233;border-radius:4px;vertical-align:super;}
.src{background:var(--panel-2);border:1px solid #C2C9AC;border-left:4px solid #66784A;border-radius:8px;padding:.7rem .9rem;margin:0 0 .7rem 0;}
.src.dim{border-left-color:#97A688;}
.src-head{display:flex;align-items:center;gap:.6rem;font-family:var(--sans);font-size:.86rem;flex-wrap:wrap;color:var(--ink);}
.src-n{display:inline-block;min-width:1.5em;padding:0 .35em;text-align:center;font-weight:700;color:#F6F4E4;background:#465233;border-radius:4px;}
.src.dim .src-n{background:#97A688;color:#25301A;}
.src-name{font-weight:600;overflow-wrap:anywhere;}
.src-loc{color:var(--ink-2);}
.src-tag{margin-left:auto;font-size:.78rem;color:#465233;font-weight:600;}
.src.dim .src-tag{color:var(--ink-2);font-weight:500;}
.meter{height:5px;background:#DADFC6;border-radius:3px;margin:.55rem 0;overflow:hidden;}
.meter>span{display:block;height:100%;background:#66784A;}
.src-text{font-family:var(--serif);font-size:.98rem;line-height:1.6;color:var(--ink);}
.src-text mark,.reader mark{background:var(--hl);color:var(--ink);padding:0 2px;border-radius:2px;}
.meta{font-family:var(--sans);font-size:.8rem;color:var(--ink-2);margin:.3rem 0 .2rem 0;}
.reader{background:var(--panel-2);border:1px solid #C2C9AC;border-radius:10px;padding:1rem 1.2rem;max-height:420px;overflow:auto;font-family:var(--serif);font-size:1.02rem;line-height:1.7;color:var(--ink);}
.study-box{background:var(--panel);border:1px solid #C2C9AC;border-left:4px solid #66784A;border-radius:10px;padding:1rem 1.2rem;}

/* Widgets in the main area */
.stButton>button,.stDownloadButton>button{width:100%;appearance:none;border:1px solid #97A688!important;border-top:2px solid #97A688!important;box-shadow:inset 0 1px 0 rgba(255,255,255,.22)!important;background:var(--panel);color:var(--ink);border-radius:8px;font-family:var(--sans);font-weight:500;transition:border-color .15s,background .15s;}
.stButton>button:hover,.stDownloadButton>button:hover{border-color:#465233;background:#DADFC6;color:var(--ink);}
.stButton>button:focus-visible,.stDownloadButton>button:focus-visible,[data-testid="stChatInput"] textarea:focus-visible{outline:2px solid #465233;outline-offset:2px;}
[data-testid="stMain"] input,[data-testid="stMain"] textarea{background:var(--panel)!important;color:var(--ink)!important;border-radius:8px;}
[data-baseweb="select"]>div{background:var(--panel);border-radius:8px;}
[data-baseweb="popover"] ul,[data-baseweb="popover"] li{background:#F6F4E4!important;color:#25301A!important;}
[data-testid="stMain"] [data-testid="stExpander"]{background:#EFEDD9;border:1px solid #97A688;border-radius:10px;}
[data-testid="stMain"] [data-testid="stExpander"] summary{font-weight:600;}
[data-testid="stStatus"],[data-testid="stStatusWidget"]{background:var(--panel-2);border:1px solid #97A688;border-radius:10px;}
[data-testid="stAlert"]{border-radius:10px;}

@media (max-width:640px){
  .hero h1{font-size:2.1rem;}
  .caps div{grid-template-columns:1fr;gap:.2rem;}
  .block-container{padding-left:1rem;padding-right:1rem;}
}
@media (prefers-reduced-motion:reduce){*{animation:none!important;transition:none!important;}}
</style>
"""


def ui(markup: str) -> None:
    """Render HTML without letting Markdown treat indentation as a code block."""
    st.markdown("".join(line.strip() for line in markup.strip().splitlines()), unsafe_allow_html=True)


def esc(text: str) -> str:
    """Stop dollar signs from being read as math."""
    return text.replace("$", "\\$")


def plural(n: int, word: str) -> str:
    return f"{n} {word}{'' if n == 1 else 's'}"


# ----------------------------------------------------------------------------
# Text processing
# ----------------------------------------------------------------------------

def stem(token: str) -> str:
    for suffix in ("ingly", "edly", "ing", "ed", "es", "s", "ly"):
        if len(token) > len(suffix) + 3 and token.endswith(suffix):
            return token[: -len(suffix)]
    return token


def tokenize(text: str) -> list[str]:
    return [stem(t) for t in TOKEN_RE.findall(text.lower()) if t not in STOPWORDS and len(t) > 1]


def query_terms(text: str) -> list[str]:
    seen, out = set(), []
    for word in TOKEN_RE.findall(text.lower()):
        if word in STOPWORDS or len(word) < 3:
            continue
        s = stem(word)
        if s not in seen:
            seen.add(s)
            out.append(s)
    return out[:14]


def normalize_cites(text: str) -> str:
    """Turn any citation style the model uses into plain [n] markers."""
    def fix(match: re.Match) -> str:
        return "".join(f"[{n}]" for n in re.findall(r"\d+", match.group(1)))

    return CITE_RE.sub(fix, text)


def strip_cites(text: str) -> str:
    return re.sub(r"\s*" + CITE_RE.pattern, "", text)


def clean_text(text: str, merge_lines: bool) -> str:
    text = text.replace("\r", "")
    text = re.sub(r"-\n(\w)", r"\1", text)
    if merge_lines:
        text = re.sub(r"(?<!\n)\n(?!\n)", " ", text)
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def chunk_text(text: str, size: int, overlap: int) -> list[str]:
    parts = re.split(r"(?<=[.!?])\s+|\n{2,}", text)
    sentences = [p.strip() for p in parts if p and p.strip()]
    chunks: list[str] = []
    current: list[str] = []
    current_len = 0
    step = max(size - overlap, 1)

    for sentence in sentences:
        words = sentence.split()
        if len(words) > size:
            if current:
                chunks.append(" ".join(current))
                current, current_len = [], 0
            for i in range(0, len(words), step):
                chunks.append(" ".join(words[i : i + size]))
            continue
        if current_len + len(words) > size and current:
            chunks.append(" ".join(current))
            keep, kept = [], 0
            for prev in reversed(current):
                n = len(prev.split())
                if kept + n > overlap:
                    break
                keep.insert(0, prev)
                kept += n
            current, current_len = keep, kept
        current.append(sentence)
        current_len += len(words)

    if current:
        chunks.append(" ".join(current))
    return [c for c in chunks if len(c.split()) >= 3]


# ----------------------------------------------------------------------------
# File parsing
# ----------------------------------------------------------------------------

@st.cache_data(show_spinner=False, max_entries=64)
def parse_file(name: str, data: bytes) -> dict:
    ext = name.lower().rsplit(".", 1)[-1] if "." in name else ""
    pages: list[tuple] = []

    if ext == "pdf":
        if PdfReader is None:
            raise RuntimeError("Install pypdf to read PDF files: pip install pypdf")
        reader = PdfReader(io.BytesIO(data))
        if reader.is_encrypted:
            try:
                reader.decrypt("")
            except Exception:
                raise RuntimeError("This PDF is password protected.")
        for number, page in enumerate(reader.pages, start=1):
            text = clean_text(page.extract_text() or "", merge_lines=True)
            if text:
                pages.append((number, text))

    elif ext == "docx":
        if DocxDocument is None:
            raise RuntimeError("Install python-docx to read Word files: pip install python-docx")
        doc = DocxDocument(io.BytesIO(data))
        blocks = [p.text for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                cells = [c.text.strip() for c in row.cells if c.text.strip()]
                if cells:
                    blocks.append(" | ".join(cells))
        text = clean_text("\n\n".join(blocks), merge_lines=False)
        if text:
            pages.append((None, text))

    elif ext == "csv":
        text = data.decode("utf-8", errors="replace")
        lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
        text = clean_text("\n\n".join(lines), merge_lines=False)
        if text:
            pages.append((None, text))

    else:
        text = clean_text(data.decode("utf-8", errors="replace"), merge_lines=False)
        if text:
            pages.append((None, text))

    return {"pages": pages, "words": sum(len(t.split()) for _, t in pages)}


# ----------------------------------------------------------------------------
# Retrieval
# ----------------------------------------------------------------------------

class BM25:
    def __init__(self, docs_tokens: list[list[str]], k1: float = 1.5, b: float = 0.75):
        self.n = len(docs_tokens)
        self.k1, self.b = k1, b
        self.lengths = [len(d) for d in docs_tokens]
        self.avgdl = (sum(self.lengths) / self.n) if self.n else 1.0
        self.tf = [Counter(d) for d in docs_tokens]
        df: Counter = Counter()
        for counts in self.tf:
            df.update(counts.keys())
        self.idf = {t: math.log(1 + (self.n - c + 0.5) / (c + 0.5)) for t, c in df.items()}

    def scores(self, query: list[str]) -> list[float]:
        out = [0.0] * self.n
        for i, counts in enumerate(self.tf):
            length = self.lengths[i]
            total = 0.0
            for term in query:
                f = counts.get(term)
                if not f:
                    continue
                total += self.idf[term] * f * (self.k1 + 1) / (
                    f + self.k1 * (1 - self.b + self.b * length / self.avgdl)
                )
            out[i] = total
        return out


@st.cache_resource(show_spinner="Loading the semantic model (first run only)")
def load_embedder():
    return SentenceTransformer("sentence-transformers/all-MiniLM-L6-v2")


def embed(texts: list[str]):
    return load_embedder().encode(texts, normalize_embeddings=True, show_progress_bar=False, batch_size=32)


class Index:
    def __init__(self, chunks: list[dict], use_semantic: bool):
        self.chunks = chunks
        self.bm25 = BM25([tokenize(c["text"]) for c in chunks])
        self.emb = embed([c["text"] for c in chunks]) if (use_semantic and chunks) else None


def build_chunks(docs: dict, size: int, overlap: int) -> list[dict]:
    chunks = []
    for name, doc in docs.items():
        for label, text in doc["pages"]:
            for piece in chunk_text(text, size, overlap):
                chunks.append({"doc": name, "page": label, "text": piece})
    return chunks


def retrieve(index: Index, query: str, k: int, allowed: set[str]) -> list[dict]:
    n = len(index.chunks)
    if not n:
        return []
    ok = [c["doc"] in allowed for c in index.chunks]
    bm = index.bm25.scores(tokenize(query))
    bm_order = [i for i in sorted(range(n), key=lambda i: -bm[i]) if bm[i] > 0 and ok[i]][:50]

    if index.emb is not None:
        sims = (index.emb @ embed([query])[0]).tolist()
        dn_order = [i for i in sorted(range(n), key=lambda i: -sims[i]) if sims[i] > 0.2 and ok[i]][:50]
        fused: Counter = Counter()
        for rank, i in enumerate(bm_order):
            fused[i] += 1 / (60 + rank)
        for rank, i in enumerate(dn_order):
            fused[i] += 1 / (60 + rank)
        ranked = [i for i, _ in fused.most_common(k)]
        top = max(fused.values()) if fused else 1.0
        scores = {i: fused[i] / top for i in ranked}
    else:
        ranked = bm_order[:k]
        top = bm[ranked[0]] if ranked else 1.0
        scores = {i: bm[i] / top for i in ranked}

    return [{**index.chunks[i], "score": scores[i]} for i in ranked]


def sample_material(index: Index, allowed: set[str], max_words: int = 3200) -> str:
    """Pick passages spread evenly across the chosen documents for study tools."""
    chunks = [c for c in index.chunks if c["doc"] in allowed]
    total = sum(len(c["text"].split()) for c in chunks)
    if total > max_words and chunks:
        keep = max(1, int(len(chunks) * max_words / total))
        step = len(chunks) / keep
        chunks = [chunks[int(i * step)] for i in range(keep)]
    parts = []
    for c in chunks:
        where = f"{c['doc']}, page {c['page']}" if c["page"] else c["doc"]
        parts.append(f"({where})\n{c['text']}")
    return "\n\n".join(parts)


# ----------------------------------------------------------------------------
# Model calls
# ----------------------------------------------------------------------------

def secret_key() -> str:
    try:
        value = st.secrets.get("GROQ_API_KEY")
        if value:
            return str(value)
    except Exception:
        pass
    return os.environ.get("GROQ_API_KEY", "")


@st.cache_resource(show_spinner=False)
def get_client(key: str):
    return Groq(api_key=key)


def reasoning_kwargs(model: str, effort: str) -> dict:
    if model.startswith("openai/gpt-oss"):
        return {"extra_body": {"reasoning_effort": effort}}
    return {}


def friendly_error(exc: Exception) -> str:
    msg = str(exc)
    low = msg.lower()
    if "401" in low or "invalid api key" in low:
        return "The API key was rejected. Check the key in the sidebar and try again."
    if "429" in low or "rate limit" in low:
        return "The rate limit was reached. Wait a moment, then try again."
    if "model" in low and any(s in low for s in ("not found", "decommissioned", "does not exist", "access")):
        return "This model is not available for your account. Choose another model in Settings."
    return f"The request failed: {msg}"


def rewrite_query(client, cfg: dict, history: list[dict], question: str) -> str:
    convo = "\n".join(
        f"{m['role'].capitalize()}: {strip_cites(m['content'])[:700]}" for m in history[-4:]
    )
    messages = [
        {
            "role": "system",
            "content": (
                "Rewrite the user's latest question as a standalone search query. Include any names or "
                "topics it refers to from the conversation. Reply with the query only."
            ),
        },
        {"role": "user", "content": f"Conversation:\n{convo}\n\nLatest question: {question}"},
    ]
    try:
        response = client.chat.completions.create(
            model=cfg["model"], messages=messages, temperature=0, **reasoning_kwargs(cfg["model"], "low")
        )
        out = (response.choices[0].message.content or "").strip().strip('"')
        return out if 3 < len(out) < 400 else question
    except Exception:
        return question


def build_messages(cfg: dict, history: list[dict], question: str, results: list[dict]) -> list[dict]:
    system = SYSTEM_STRICT if cfg["mode"] == MODE_STRICT else SYSTEM_FLEX
    style = STYLES.get(cfg["style"], "")
    if style:
        system += f"\n- {style}"
    messages = [{"role": "system", "content": system}]
    for m in history[-6:]:
        messages.append({"role": m["role"], "content": strip_cites(m["content"])})

    if results:
        blocks = []
        for i, r in enumerate(results, start=1):
            where = f"{r['doc']}, page {r['page']}" if r["page"] else r["doc"]
            blocks.append(f"[{i}] ({where})\n{r['text']}")
        context = "\n\n".join(blocks)
    else:
        context = "(No excerpts matched this question.)"

    messages.append({"role": "user", "content": f"Excerpts:\n{context}\n\nQuestion: {question}"})
    return messages


def stream_completion(client, cfg: dict, messages: list[dict], holder) -> tuple[str, str | None]:
    text, error = "", None
    try:
        stream = client.chat.completions.create(
            model=cfg["model"],
            messages=messages,
            temperature=cfg["temperature"],
            stream=True,
            **reasoning_kwargs(cfg["model"], cfg["effort"]),
        )
        for event in stream:
            if not event.choices:
                continue
            piece = event.choices[0].delta.content
            if piece:
                text += piece
                holder.markdown(esc(normalize_cites(text)) + " |")
        if not text.strip():
            error = "The model returned an empty response. Try again or choose another model."
    except Exception as exc:
        error = friendly_error(exc)
    return normalize_cites(text), error


# ----------------------------------------------------------------------------
# Rendering helpers
# ----------------------------------------------------------------------------

def format_answer(text: str, n_sources: int) -> str:
    def chips(match: re.Match) -> str:
        numbers = [int(x) for x in re.findall(r"\d+", match.group(1))]
        return "".join(f'<span class="cite">{n}</span>' for n in numbers if 1 <= n <= n_sources)

    return CITE_RE.sub(chips, esc(text))


def cited_numbers(text: str) -> set[int]:
    found = set()
    for group in CITE_RE.findall(text):
        found.update(int(x) for x in re.findall(r"\d+", group))
    return found


def highlight(text: str, terms: list[str], collapse: bool = True) -> str:
    if collapse:
        text = " ".join(text.split())
    if not terms:
        return html.escape(text).replace("$", "&#36;")
    pattern = re.compile(r"\b(?:" + "|".join(re.escape(t) for t in terms) + r")\w*", re.IGNORECASE)
    out, pos = [], 0
    for m in pattern.finditer(text):
        out.append(html.escape(text[pos : m.start()]))
        out.append("<mark>" + html.escape(m.group(0)) + "</mark>")
        pos = m.end()
    out.append(html.escape(text[pos:]))
    return "".join(out).replace("$", "&#36;")


def render_source_cards(sources: list[dict], terms: list[str], cited: set[int] | None) -> None:
    for i, s in enumerate(sources, start=1):
        if cited is None:
            cls, tag = "", ""
        elif i in cited:
            cls, tag = "", "Cited in the answer"
        else:
            cls, tag = " dim", "Retrieved, not cited"
        location = f"page {s['page']}" if s["page"] else "document"
        ui(
            f"""<div class="src{cls}">
            <div class="src-head"><span class="src-n">{i}</span>
            <span class="src-name">{html.escape(s['doc'])}</span>
            <span class="src-loc">{location}</span>
            <span class="src-tag">{tag}</span></div>
            <div class="meter" title="Match strength"><span style="width:{max(4, int(s['score'] * 100))}%"></span></div>
            <div class="src-text">{highlight(s['text'], terms)}</div></div>"""
        )


def render_sources(msg: dict) -> None:
    sources = msg.get("sources") or []
    if not sources:
        return
    cited = cited_numbers(msg["content"])
    used = len([n for n in cited if 1 <= n <= len(sources)])
    with st.expander(f"Sources: {used} cited of {len(sources)} retrieved"):
        render_source_cards(sources, msg.get("terms", []), cited)


def render_meta(msg: dict) -> None:
    meta = msg.get("meta") or {}
    if not meta:
        return
    bits = []
    if meta.get("rewritten"):
        bits.append(f"Searched for: {html.escape(meta['rewritten'])}")
    n = len(msg.get("sources") or [])
    docs = len({s["doc"] for s in msg.get("sources") or []})
    bits.append(f"{meta['seconds']:.1f} s, {plural(n, 'passage')} from {plural(docs, 'document')}, {html.escape(meta['model'])}")
    ui(f'<div class="meta">{"<br>".join(bits)}</div>')


def render_message(msg: dict) -> None:
    if msg["role"] == "user":
        with st.chat_message("user", avatar=AV_USER):
            st.markdown(esc(msg["content"]))
    else:
        with st.chat_message("assistant", avatar=AV_BOT):
            st.markdown(format_answer(msg["content"], len(msg.get("sources") or [])), unsafe_allow_html=True)
            render_sources(msg)
            render_meta(msg)


def transcript_markdown(messages: list[dict]) -> str:
    lines = [f"# {APP_NAME} conversation", ""]
    for m in messages:
        if m["role"] == "user":
            lines += [f"**Question:** {m['content']}", ""]
        else:
            lines += [m["content"], ""]
            for i, s in enumerate(m.get("sources") or [], start=1):
                page = f", page {s['page']}" if s["page"] else ""
                snippet = " ".join(s["text"].split())[:220]
                lines.append(f"- [{i}] {s['doc']}{page}: {snippet}")
            lines.append("")
    return "\n".join(lines)


def render_flashcards(text: str) -> bool:
    cards = re.findall(r"Front:\s*(.*?)\s*Back:\s*(.*?)(?=\n\s*Front:|\Z)", text, flags=re.S | re.I)
    if not cards:
        return False
    st.caption(f"{plural(len(cards), 'card')}. Open a card to see the answer.")
    for i, (front, back) in enumerate(cards, start=1):
        with st.expander(f"Card {i}: {front.strip()}"):
            st.markdown(esc(back.strip()))
    return True


# ----------------------------------------------------------------------------
# Library and index state
# ----------------------------------------------------------------------------

def load_docs(files, pasted: str) -> tuple[dict, list[tuple[str, str]]]:
    docs: dict = {}
    errors: list[tuple[str, str]] = []
    for f in files or []:
        data = f.getvalue()
        try:
            parsed = parse_file(f.name, data)
        except Exception as exc:
            errors.append((f.name, str(exc)))
            continue
        if not parsed["pages"]:
            errors.append((f.name, "No readable text found. Scanned PDFs need OCR first."))
            continue
        digest = hashlib.md5(data).hexdigest()
        name = f.name if f.name not in docs else f"{f.name} ({digest[:4]})"
        docs[name] = {**parsed, "hash": digest}

    if pasted and pasted.strip():
        text = clean_text(pasted, merge_lines=False)
        docs["Pasted text"] = {
            "pages": [(None, text)],
            "words": len(text.split()),
            "hash": hashlib.md5(text.encode("utf-8")).hexdigest(),
        }
    return docs, errors


def ensure_index(docs: dict, cfg: dict):
    if not docs:
        st.session_state.index = None
        st.session_state.index_sig = None
        return None
    sig = (
        tuple(sorted((n, d["hash"]) for n, d in docs.items())),
        cfg["chunk"],
        cfg["overlap"],
        cfg["semantic"],
    )
    if st.session_state.index_sig != sig:
        with st.spinner("Indexing documents"):
            chunks = build_chunks(docs, cfg["chunk"], cfg["overlap"])
            st.session_state.index = Index(chunks, cfg["semantic"])
            st.session_state.index_sig = sig
    return st.session_state.index


# ----------------------------------------------------------------------------
# Views
# ----------------------------------------------------------------------------

def view_hero() -> None:
    ui(
        """<div class="hero"><h1>Ask questions of your own documents.</h1>
        <p>Add files in the library on the left. Every answer cites the passages it came from, so you can open them
        and read the original wording with your search terms highlighted.</p>
        <dl class="caps">
        <div><dt>Chat</dt><dd>Ask in plain language. Follow-up questions remember the conversation.</dd></div>
        <div><dt>Explore</dt><dd>Search the passages directly and read any document page by page.</dd></div>
        <div><dt>Study tools</dt><dd>Generate a summary, key terms, a quiz, flashcards or a study plan.</dd></div>
        </dl>
        <p style="margin-top:1.2rem;font-family:var(--sans);font-size:.9rem;">Supported: PDF, Word, plain text, Markdown, CSV.</p></div>"""
    )


def answer_question(prompt: str, client, cfg: dict, index: Index, allowed: set[str]) -> None:
    history = list(st.session_state.messages)

    with st.chat_message("user", avatar=AV_USER):
        st.markdown(esc(prompt))

    with st.chat_message("assistant", avatar=AV_BOT):
        started = time.time()
        status = st.status("Searching the library", expanded=False)

        search_query = prompt
        if cfg["rewrite"] and history:
            status.update(label="Reading the conversation for context")
            search_query = rewrite_query(client, cfg, history, prompt)

        status.update(label="Searching the library")
        results = retrieve(index, search_query, cfg["k"], allowed)
        n_docs = len({r["doc"] for r in results})
        status.update(
            label=f"Found {plural(len(results), 'passage')} in {plural(n_docs, 'document')}", state="complete"
        )

        holder = st.empty()
        if not results and cfg["mode"] == MODE_STRICT:
            answer, error = NOT_FOUND, None
            holder.markdown(answer)
        else:
            answer, error = stream_completion(client, cfg, build_messages(cfg, history, prompt, results), holder)

        if error:
            holder.empty()
            st.error(error + " Your question was not saved, so send it again.")
            return

        message = {
            "role": "assistant",
            "content": answer,
            "sources": [{"doc": r["doc"], "page": r["page"], "text": r["text"], "score": r["score"]} for r in results],
            "terms": query_terms(prompt + " " + search_query),
            "meta": {
                "seconds": time.time() - started,
                "model": cfg["model"],
                "rewritten": search_query if search_query != prompt else "",
            },
        }
        holder.markdown(format_answer(answer, len(results)), unsafe_allow_html=True)
        render_sources(message)
        render_meta(message)
        st.session_state.messages.append({"role": "user", "content": prompt})
        st.session_state.messages.append(message)


def view_chat(api_key: str, cfg: dict, index: Index, allowed: set[str]) -> None:
    ready = bool(api_key) and bool(index and index.chunks) and bool(allowed)

    for message in st.session_state.messages:
        render_message(message)

    if st.session_state.messages and st.session_state.messages[-1]["role"] == "assistant":
        col, _ = st.columns([1, 3])
        if col.button("Regenerate answer", key="regen"):
            last_question = st.session_state.messages[-2]["content"]
            st.session_state.messages = st.session_state.messages[:-2]
            st.session_state.pending = last_question
            st.rerun()

    slot = st.empty()
    clicked = None
    if ready and not st.session_state.messages:
        with slot.container():
            st.caption("Try one of these")
            cols = st.columns(len(EXAMPLES))
            for i, (col, example) in enumerate(zip(cols, EXAMPLES)):
                if col.button(example, key=f"example_{i}"):
                    clicked = example

    if not api_key:
        hint = "Add your API key in the sidebar to begin"
    elif not allowed:
        hint = "Select at least one document to search"
    else:
        hint = "Ask about your documents"

    prompt = st.chat_input(hint, disabled=not ready) or clicked or st.session_state.pop("pending", None)
    if prompt and ready:
        slot.empty()
        answer_question(prompt, get_client(api_key), cfg, index, allowed)


def view_explore(docs: dict, index: Index, allowed: set[str]) -> None:
    ui('<div class="page-h">Explore the library</div><div class="page-sub">Search passages directly, without a model. Matches are ranked by relevance and your terms are highlighted.</div>')
    query = st.text_input("Search the passages", placeholder="Type a word or phrase", key="explore_q")
    count = st.number_input("Results to show", min_value=1, max_value=25, value=8, step=1, key="explore_k")

    if query.strip():
        results = retrieve(index, query, int(count), allowed)
        if results:
            st.caption(f"{plural(len(results), 'passage')} found")
            render_source_cards(
                [{"doc": r["doc"], "page": r["page"], "text": r["text"], "score": r["score"]} for r in results],
                query_terms(query),
                None,
            )
        else:
            ui('<div class="notice">No passages matched. Try a shorter query or a different word.</div>')

    ui('<div class="page-h" style="margin-top:1.6rem;">Read a document</div>')
    names = [n for n in docs if n in allowed] or list(docs)
    chosen = st.selectbox("Document", names, key="reader_doc")
    pages = docs[chosen]["pages"]
    label, text = pages[0]
    if len(pages) > 1:
        number = st.number_input(f"Page (1 to {len(pages)})", min_value=1, max_value=len(pages), value=1, step=1, key="reader_page")
        label, text = pages[int(number) - 1]
        st.caption(f"Showing page {label}")
    body = highlight(text, query_terms(query) if query.strip() else [], collapse=False).replace("\n", "<br>")
    st.markdown(f'<div class="reader">{body}</div>', unsafe_allow_html=True)


def view_study(api_key: str, cfg: dict, docs: dict, index: Index, allowed: set[str]) -> None:
    ui('<div class="page-h">Study tools</div><div class="page-sub">Turn your documents into study material. Pick a tool and a scope, then generate.</div>')
    if not api_key:
        ui('<div class="notice">Add your Groq API key in the sidebar to use study tools.</div>')
        return

    left, right = st.columns(2)
    tool = left.selectbox("Tool", list(TOOLS), key="study_tool")
    scope_options = [SCOPE_ALL] + [n for n in docs if n in allowed]
    scope = right.selectbox("Scope", scope_options, key="study_scope")
    focus = st.text_input("Focus on a topic (optional)", placeholder="For example: chapter 2, or neural networks", key="study_focus")

    if st.button("Generate", type="primary", key="study_go"):
        chosen = allowed if scope == SCOPE_ALL else {scope}
        if focus.strip():
            hits = retrieve(index, focus, 10, chosen)
            material = "\n\n".join(
                f"({h['doc']}{', page ' + str(h['page']) if h['page'] else ''})\n{h['text']}" for h in hits
            )
            if not material:
                material = sample_material(index, chosen)
        else:
            material = sample_material(index, chosen)

        instruction = TOOLS[tool] + (f"\nFocus on this topic: {focus.strip()}." if focus.strip() else "")
        messages = [
            {"role": "system", "content": SYSTEM_STUDY},
            {"role": "user", "content": f"Material:\n{material}\n\nTask: {instruction}"},
        ]
        holder = st.empty()
        text, error = stream_completion(get_client(api_key), cfg, messages, holder)
        holder.empty()
        if error:
            st.error(error)
        else:
            st.session_state.study = {"tool": tool, "scope": scope, "text": text}

    result = st.session_state.get("study")
    if result:
        ui(f'<div class="page-h" style="margin-top:1rem;">{html.escape(result["tool"])}</div><div class="meta">Scope: {html.escape(result["scope"])}</div>')
        if not (result["tool"] == "Flashcards" and render_flashcards(result["text"])):
            with st.container():
                st.markdown(esc(result["text"]))
        st.download_button(
            "Download as Markdown",
            data=result["text"],
            file_name=f"marginalia-{result['tool'].lower().replace(' ', '-')}.md",
            mime="text/markdown",
            key="study_dl",
        )


# ----------------------------------------------------------------------------
# App
# ----------------------------------------------------------------------------

ensure_theme_file()
apply_theme_options()
st.set_page_config(page_title=APP_NAME, page_icon=":material/menu_book:", layout="wide", initial_sidebar_state="expanded")
st.markdown(" ".join(line.strip() for line in CSS.splitlines()), unsafe_allow_html=True)

for key, default in {"messages": [], "index": None, "index_sig": None, "view": "Chat", "study": None}.items():
    if key not in st.session_state:
        st.session_state[key] = default

# ---- Sidebar ---------------------------------------------------------------

with st.sidebar:
    ui(
        f"""<div class="brand"><div class="brand-name">{APP_NAME}</div>
        <div class="brand-tag">Ask your documents. Check the evidence.</div></div>"""
    )

    ui('<div class="side-h">Connection</div>')
    api_key = secret_key()
    if api_key:
        ui('<div class="status-ok">Groq API key loaded from your environment</div>')
    else:
        api_key = st.text_input(
            "Groq API key",
            type="password",
            placeholder="Paste your key",
            help="Create a key at console.groq.com. It stays in this session only.",
        )

    ui('<div class="side-h">Library</div>')
    uploads = st.file_uploader(
        "Add documents",
        type=["pdf", "docx", "txt", "md", "csv"],
        accept_multiple_files=True,
        label_visibility="collapsed",
    )
    with st.expander("Paste text instead"):
        pasted_text = st.text_area("Pasted text", height=150, label_visibility="collapsed", placeholder="Paste notes or an article")

    docs, load_errors = load_docs(uploads, pasted_text)
    for fname, problem in load_errors:
        st.warning(f"{fname}: {problem}")

    if len(docs) > 1:
        selected = st.multiselect("Search in", list(docs), default=list(docs))
    else:
        selected = list(docs)
    allowed = set(selected)

    with st.expander("Settings"):
        model = st.selectbox("Model", MODELS, index=0)
        mode = st.selectbox(
            "Answer source",
            [MODE_STRICT, MODE_FLEX],
            help="Documents only refuses to answer when the library has no support.",
        )
        style = st.selectbox("Answer length", list(STYLES), index=0)
        if SEMANTIC_AVAILABLE:
            method = st.selectbox(
                "Search method",
                ["Keyword and meaning", "Keyword only"],
                help="Keyword and meaning finds passages that use different words for the same idea.",
            )
            use_semantic = method == "Keyword and meaning"
        else:
            use_semantic = False
            st.caption("Search method: keyword. Install sentence-transformers to add semantic search.")
        top_k = st.number_input("Passages per question", min_value=1, max_value=12, value=5, step=1)
        chunk_size = st.number_input("Passage length (words)", min_value=60, max_value=500, value=180, step=20)
        overlap = st.number_input("Passage overlap (words)", min_value=0, max_value=150, value=30, step=10)
        temperature = st.number_input("Temperature", min_value=0.0, max_value=1.5, value=0.2, step=0.1)
        rewrite = (
            st.selectbox(
                "Follow-up questions",
                ["Rewrite using the conversation", "Search as written"],
                help="Rewriting makes questions like 'and the second one?' searchable.",
            )
            == "Rewrite using the conversation"
        )
        effort = "low"
        if model.startswith("openai/gpt-oss"):
            effort = st.selectbox("Reasoning depth", ["low", "medium", "high"], index=0)

cfg = {
    "model": model,
    "mode": mode,
    "style": style,
    "semantic": use_semantic,
    "k": int(top_k),
    "chunk": int(chunk_size),
    "overlap": min(int(overlap), int(chunk_size) // 2),
    "temperature": float(temperature),
    "rewrite": rewrite,
    "effort": effort,
}

index = ensure_index(docs, cfg)

with st.sidebar:
    if docs:
        rows = "".join(
            f'<div class="doc-row"><span class="doc-name" title="{html.escape(n)}">{html.escape(n)}</span>'
            f'<span class="doc-meta">{d["words"]:,} words</span></div>'
            for n, d in docs.items()
        )
        ui(f'<div class="side-h">In this library</div>{rows}')
        total_words = sum(d["words"] for d in docs.values())
        ui(
            f"""<div class="stats"><div><div class="stat-n">{len(docs)}</div><div class="stat-l">documents</div></div>
            <div><div class="stat-n">{len(index.chunks) if index else 0}</div><div class="stat-l">passages</div></div>
            <div><div class="stat-n">{total_words:,}</div><div class="stat-l">words</div></div></div>"""
        )

    ui('<div class="side-h">Conversation</div>')
    if st.button("Clear conversation", disabled=not st.session_state.messages):
        st.session_state.messages = []
        st.rerun()
    st.download_button(
        "Download as Markdown",
        data=transcript_markdown(st.session_state.messages),
        file_name="marginalia-conversation.md",
        mime="text/markdown",
        disabled=not st.session_state.messages,
        key="chat_dl",
    )

# ---- Main ------------------------------------------------------------------

if Groq is None:
    st.error("The groq package is not installed. Run: pip install groq")
    st.stop()

nav = st.columns([1, 1, 1.2, 2.4])
for col, name in zip(nav, VIEWS):
    if col.button(name, key=f"nav_{name}", type="primary" if st.session_state.view == name else "secondary"):
        st.session_state.view = name
        st.rerun()

if docs and index and index.chunks:
    engine = "keyword and semantic search" if index.emb is not None else "keyword search"
    ui(
        f"""<div class="libbar"><b>{plural(len(docs), 'document')}</b><b>{plural(len(index.chunks), 'passage')}</b>
        <span>Using {engine}</span><span>Model: {html.escape(cfg['model'])}</span></div>"""
    )

if not docs:
    view_hero()
    if not api_key:
        ui('<div class="notice">Add your Groq API key in the sidebar to start asking questions.</div>')
elif not (index and index.chunks):
    ui('<div class="notice">The documents were read, but no passages could be built from them. Try a lower passage length in Settings.</div>')
elif not allowed:
    ui('<div class="notice">No document is selected. Choose at least one under Search in, in the sidebar.</div>')
else:
    view = st.session_state.view
    if view == "Chat":
        if not api_key:
            ui('<div class="notice">Add your Groq API key in the sidebar to start asking questions.</div>')
        view_chat(api_key, cfg, index, allowed)
    elif view == "Explore":
        view_explore(docs, index, allowed)
    else:
        view_study(api_key, cfg, docs, index, allowed)
