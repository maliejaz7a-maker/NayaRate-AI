import io
import math
import re
from collections import Counter
from datetime import date, datetime
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
import streamlit as st
from groq import Groq
from pypdf import PdfReader

# -----------------------------------------------------------------------------
# Page Configuration
# -----------------------------------------------------------------------------
st.set_page_config(
    page_title="NayaRate AI — Never Quote Last Month's Rate",
    page_icon="💹",
    layout="wide",
    initial_sidebar_state="expanded",
)

# -----------------------------------------------------------------------------
# Custom Colorful Glassmorphic CSS
# -----------------------------------------------------------------------------
st.markdown(
    """
    <style>
    .stApp {
        background: linear-gradient(135deg, #070d1d 0%, #0f172a 46%, #131c38 100%);
        color: #f1f5f9;
    }

    /* Hero Banner */
    .nr-hero {
        background: linear-gradient(118deg, #0ea5e9 0%, #6366f1 42%, #ec4899 82%, #f59e0b 100%);
        padding: 1.8rem 2.2rem;
        border-radius: 20px;
        box-shadow: 0 12px 32px rgba(99, 102, 241, 0.30);
        margin-bottom: 1.25rem;
        color: #ffffff;
    }
    .nr-hero h1 {
        margin: 0;
        font-size: 2.15rem;
        font-weight: 800;
        letter-spacing: -0.5px;
        color: #ffffff;
    }
    .nr-hero p {
        margin: 0.45rem 0 0 0;
        font-size: 1.0rem;
        opacity: 0.96;
        color: #ffffff;
    }
    .nr-badge-row {
        display: flex;
        flex-wrap: wrap;
        gap: 0.5rem;
        margin-top: 0.85rem;
    }
    .nr-pill {
        background: rgba(255, 255, 255, 0.22);
        border: 1px solid rgba(255, 255, 255, 0.35);
        padding: 0.24rem 0.72rem;
        border-radius: 999px;
        font-size: 0.78rem;
        font-weight: 700;
        color: #ffffff;
    }

    /* Glass Panels */
    .glass-box {
        background: rgba(15, 23, 42, 0.72);
        border: 1px solid rgba(148, 163, 184, 0.24);
        border-radius: 16px;
        padding: 1.25rem 1.4rem;
        margin-bottom: 0.9rem;
        backdrop-filter: blur(12px);
    }

    /* KPI Stat Cards */
    .kpi-card {
        background: linear-gradient(145deg, rgba(14, 165, 233, 0.16), rgba(99, 102, 241, 0.16));
        border: 1px solid rgba(56, 189, 248, 0.32);
        border-radius: 15px;
        padding: 0.95rem 1.15rem;
        text-align: center;
        margin-bottom: 0.8rem;
    }
    .kpi-card-red {
        background: linear-gradient(145deg, rgba(244, 63, 94, 0.18), rgba(245, 158, 11, 0.14));
        border: 1px solid rgba(251, 113, 133, 0.42);
    }
    .kpi-card-green {
        background: linear-gradient(145deg, rgba(16, 185, 129, 0.18), rgba(6, 182, 212, 0.14));
        border: 1px solid rgba(52, 211, 153, 0.40);
    }
    .kpi-label {
        font-size: 0.76rem;
        text-transform: uppercase;
        letter-spacing: 0.06em;
        color: #94a3b8;
        font-weight: 700;
    }
    .kpi-value {
        font-size: 1.4rem;
        font-weight: 800;
        color: #f8fafc;
        margin-top: 0.2rem;
    }

    /* Evidence Citation Card */
    .ev-card {
        background: rgba(30, 41, 59, 0.78);
        border-left: 4px solid #38bdf8;
        border-radius: 10px;
        padding: 0.7rem 0.95rem;
        margin-bottom: 0.55rem;
        font-size: 0.88rem;
    }
    .ev-superseded {
        border-left-color: #f59e0b;
        opacity: 0.86;
    }
    .tag-latest {
        background: #10b981;
        color: #022c22;
        padding: 0.1rem 0.48rem;
        border-radius: 6px;
        font-size: 0.70rem;
        font-weight: 800;
        margin-right: 0.4rem;
    }
    .tag-old {
        background: #f59e0b;
        color: #451a03;
        padding: 0.1rem 0.48rem;
        border-radius: 6px;
        font-size: 0.70rem;
        font-weight: 800;
        margin-right: 0.4rem;
    }

    /* Alert Callout */
    .jump-alert {
        background: rgba(244, 63, 94, 0.16);
        border: 1px solid rgba(251, 113, 133, 0.48);
        border-radius: 12px;
        padding: 0.75rem 1rem;
        color: #fecdd3;
        margin-bottom: 0.65rem;
        font-weight: 600;
    }
    .ok-alert {
        background: rgba(16, 185, 129, 0.15);
        border: 1px solid rgba(52, 211, 153, 0.42);
        border-radius: 12px;
        padding: 0.75rem 1rem;
        color: #a7f3d0;
        margin-bottom: 0.65rem;
        font-weight: 600;
    }

    /* Buttons */
    div.stButton > button[kind="primary"] {
        background: linear-gradient(90deg, #0ea5e9 0%, #6366f1 55%, #ec4899 100%);
        color: #ffffff;
        border: none;
        border-radius: 12px;
        font-weight: 700;
        padding: 0.58rem 1.15rem;
        box-shadow: 0 6px 18px rgba(99, 102, 241, 0.35);
    }
    div.stButton > button[kind="primary"]:hover {
        transform: translateY(-1px);
        box-shadow: 0 9px 24px rgba(236, 72, 153, 0.45);
    }

    /* Tabs */
    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
        flex-wrap: wrap;
    }
    .stTabs [data-baseweb="tab"] {
        background-color: rgba(255, 255, 255, 0.06);
        border-radius: 12px;
        padding: 9px 18px;
        color: #cbd5e1;
        font-weight: 600;
    }
    .stTabs [aria-selected="true"] {
        background: linear-gradient(90deg, #0ea5e9 0%, #6366f1 60%, #ec4899 100%) !important;
        color: #ffffff !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# -----------------------------------------------------------------------------
# Constants & Embedded Sample Demo Data (Fictional Sample Rates)
# -----------------------------------------------------------------------------
DEFAULT_GROQ_MODELS = [
    "openai/gpt-oss-120b",
    "openai/gpt-oss-20b",
]
EXCLUDED_MODEL_KEYWORDS = ("whisper", "orpheus", "guard", "safeguard")

SAMPLE_NOV_CSV = """supplier,item_code,item_name,gsm,size,unit,price_pkr,effective_date,notes
Al-Noor Paper Mills (Sample),BP-210,Bleach Paper 210g,210g,23x36 in,Bundle (100 sheets),9200,2026-11-10,Standard finish
Al-Noor Paper Mills (Sample),BP-230,Bleach Paper 230g,230g,23x36 in,Bundle (100 sheets),10000,2026-11-10,High white
Al-Noor Paper Mills (Sample),BP-250,Bleach Paper 250g,250g,23x36 in,Bundle (100 sheets),12000,2026-11-10,Box grade
Al-Noor Paper Mills (Sample),DB-300,Duplex Board 300g,300g,25x36 in,Bundle (100 sheets),11200,2026-11-10,Grey back
Al-Noor Paper Mills (Sample),AC-300,Art Card 300g,300g,23x36 in,Packet (100 sheets),14500,2026-11-10,Gloss coated
Al-Noor Paper Mills (Sample),KP-120,Kraft Paper 120g,120g,24x36 in,Bundle (250 sheets),7800,2026-11-10,Brown unbleached
Crescent Wholesale (Sample),BP-210,Bleach Paper 210g,210g,23x36 in,Bundle (100 sheets),9450,2026-11-12,Free delivery over 20 bundles
Crescent Wholesale (Sample),BP-230,Bleach Paper 230g,230g,23x36 in,Bundle (100 sheets),10200,2026-11-12,Includes cutting
Crescent Wholesale (Sample),BP-250,Bleach Paper 250g,250g,23x36 in,Bundle (100 sheets),11850,2026-11-12,Limited stock
Crescent Wholesale (Sample),DB-300,Duplex Board 300g,300g,25x36 in,Bundle (100 sheets),11500,2026-11-12,White back +400
Crescent Wholesale (Sample),AC-300,Art Card 300g,300g,23x36 in,Packet (100 sheets),14200,2026-11-12,Matte finish
Crescent Wholesale (Sample),KP-120,Kraft Paper 120g,120g,24x36 in,Bundle (250 sheets),7950,2026-11-12,Imported stock
"""

SAMPLE_DEC_CSV = """supplier,item_code,item_name,gsm,size,unit,price_pkr,effective_date,notes
Al-Noor Paper Mills (Sample),BP-210,Bleach Paper 210g,210g,23x36 in,Bundle (100 sheets),9900,2026-12-15,Raw pulp cost revision
Al-Noor Paper Mills (Sample),BP-230,Bleach Paper 230g,230g,23x36 in,Bundle (100 sheets),11500,2026-12-15,Peak season surcharge
Al-Noor Paper Mills (Sample),BP-250,Bleach Paper 250g,250g,23x36 in,Bundle (100 sheets),12000,2026-12-15,Unchanged rate
Al-Noor Paper Mills (Sample),DB-300,Duplex Board 300g,300g,25x36 in,Bundle (100 sheets),12100,2026-12-15,Updated Dec list
Al-Noor Paper Mills (Sample),AC-300,Art Card 300g,300g,23x36 in,Packet (100 sheets),14100,2026-12-15,Winter promo discount
Al-Noor Paper Mills (Sample),KP-120,Kraft Paper 120g,120g,24x36 in,Bundle (250 sheets),8400,2026-12-15,Freight adjustment
Crescent Wholesale (Sample),BP-210,Bleach Paper 210g,210g,23x36 in,Bundle (100 sheets),9700,2026-12-16,Bulk discount 15+ bundles
Crescent Wholesale (Sample),BP-230,Bleach Paper 230g,230g,23x36 in,Bundle (100 sheets),11100,2026-12-16,Best rate this week
Crescent Wholesale (Sample),BP-250,Bleach Paper 250g,250g,23x36 in,Bundle (100 sheets),12400,2026-12-16,New container arrival
Crescent Wholesale (Sample),DB-300,Duplex Board 300g,300g,25x36 in,Bundle (100 sheets),11900,2026-12-16,Includes cutting
Crescent Wholesale (Sample),AC-300,Art Card 300g,300g,23x36 in,Packet (100 sheets),14350,2026-12-16,Ready stock
Crescent Wholesale (Sample),KP-120,Kraft Paper 120g,120g,24x36 in,Bundle (250 sheets),8250,2026-12-16,Standard roll cut
"""

# -----------------------------------------------------------------------------
# Groq Utilities
# -----------------------------------------------------------------------------
def get_groq_api_key() -> Tuple[Optional[str], bool]:
    try:
        key = st.secrets.get("GROQ_API_KEY")
        if key and str(key).strip():
            return str(key).strip(), True
    except Exception:
        pass
    return None, False


@st.cache_data(ttl=300, show_spinner=False)
def fetch_available_groq_models(api_key: str) -> List[str]:
    if not api_key:
        return DEFAULT_GROQ_MODELS
    try:
        client = Groq(api_key=api_key)
        response = client.models.list()
        models = [
            m.id
            for m in getattr(response, "data", [])
            if getattr(m, "id", None)
            and not any(kw in m.id.lower() for kw in EXCLUDED_MODEL_KEYWORDS)
        ]
        if not models:
            return DEFAULT_GROQ_MODELS
        preferred = [m for m in DEFAULT_GROQ_MODELS if m in models]
        others = sorted([m for m in models if m not in preferred])
        return preferred + others
    except Exception:
        return DEFAULT_GROQ_MODELS


def stream_groq_chat(
    api_key: str,
    model: str,
    messages: List[Dict[str, str]],
    temperature: float = 0.2,
    max_tokens: int = 1200,
):
    """Yield text chunks from Groq Chat Completions API for st.write_stream."""
    client = Groq(api_key=api_key)
    try:
        stream = client.chat.completions.create(
            model=model,
            messages=messages,
            temperature=temperature,
            max_tokens=max_tokens,
            stream=True,
        )
        for chunk in stream:
            delta = chunk.choices[0].delta
            content = getattr(delta, "content", None)
            if content:
                yield content
    except Exception:
        # Non-streaming fallback if a model rejects stream=True
        completion = client.chat.completions.create(
            model=model,
            messages=messages,
            temperature=temperature,
            max_tokens=max_tokens,
        )
        text = completion.choices[0].message.content or ""
        if text:
            yield text


# -----------------------------------------------------------------------------
# Date Parsing, File Ingestion & Structured RAG Chunk Builder
# -----------------------------------------------------------------------------
MONTH_MAP = {
    "jan": 1, "january": 1, "feb": 2, "february": 2, "mar": 3, "march": 3,
    "apr": 4, "april": 4, "may": 5, "jun": 6, "june": 6, "jul": 7, "july": 7,
    "aug": 8, "august": 8, "sep": 9, "sept": 9, "september": 9,
    "oct": 10, "october": 10, "nov": 11, "november": 11, "dec": 12, "december": 12,
}


def parse_date_from_text(text: str, fallback: Optional[str] = None) -> str:
    """Extract YYYY-MM-DD date string from text/filename if possible."""
    if not text:
        return fallback or date.today().isoformat()
    s = str(text)
    # 1. Explicit YYYY-MM-DD or YYYY/MM/DD
    m = re.search(r"\b(20\d{2})[-_/](\d{1,2})[-_/](\d{1,2})\b", s)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            return f"{y:04d}-{mo:02d}-{d:02d}"
    # 2. Month name + optional day + year (e.g., Dec 15 2026 or nov_2026)
    m = re.search(
        r"\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|"
        r"jul(?:y)?|aug(?:ust)?|sep(?:t|tember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)"
        r"[\s_-]*(\d{1,2})?[\s,_-]*(20\d{2})\b",
        s,
        flags=re.IGNORECASE,
    )
    if m:
        mo = MONTH_MAP[m.group(1).lower()]
        d = int(m.group(2)) if m.group(2) else 1
        y = int(m.group(3))
        if 1 <= d <= 31:
            return f"{y:04d}-{mo:02d}-{d:02d}"
    return fallback or date.today().isoformat()


def clean_price(val: Any) -> Optional[float]:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return None
    s = re.sub(r"(?i)(pkr|rs\.?|usd|\$|,|/bundle|/pkt|/sheet|/kg)", "", str(val)).strip()
    m = re.search(r"\d+(?:\.\d+)?", s)
    return float(m.group(0)) if m else None


def normalize_key(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(text).lower()).strip()


def find_column(cols: List[str], candidates: Tuple[str, ...]) -> Optional[str]:
    lower_map = {c.lower().strip(): c for c in cols}
    for cand in candidates:
        if cand in lower_map:
            return lower_map[cand]
    for c in cols:
        cl = c.lower()
        for cand in candidates:
            if cand in cl:
                return c
    return None


def df_to_chunks(df: pd.DataFrame, source_file: str, default_date: str) -> List[Dict[str, Any]]:
    """Convert a structured CSV/Excel DataFrame into RAG chunks."""
    chunks: List[Dict[str, Any]] = []
    cols = [str(c) for c in df.columns]
    c_supplier = find_column(cols, ("supplier", "dealer", "vendor", "mill", "company"))
    c_code = find_column(cols, ("item_code", "sku", "code", "id"))
    c_item = find_column(cols, ("item_name", "item", "product", "name", "description", "paper"))
    c_gsm = find_column(cols, ("gsm", "weight", "gram"))
    c_size = find_column(cols, ("size", "dimension"))
    c_unit = find_column(cols, ("unit", "pack", "uom"))
    c_price = find_column(cols, ("price_pkr", "price", "rate", "cost", "amount"))
    c_date = find_column(cols, ("effective_date", "date", "updated"))
    c_notes = find_column(cols, ("notes", "remark", "note", "terms"))

    for idx, row in df.iterrows():
        row_dict = {str(k): "" if pd.isna(v) else str(v).strip() for k, v in row.items()}
        if not any(row_dict.values()):
            continue

        item_name = row_dict.get(c_item, "") if c_item else ""
        if not item_name:
            # fallback to first non-empty descriptive field
            item_name = " ".join([v for k, v in row_dict.items() if v][:3])

        supplier = (row_dict.get(c_supplier, "") if c_supplier else "") or "Unknown Supplier"
        item_code = row_dict.get(c_code, "") if c_code else ""
        gsm = row_dict.get(c_gsm, "") if c_gsm else ""
        size = row_dict.get(c_size, "") if c_size else ""
        unit = (row_dict.get(c_unit, "") if c_unit else "") or "unit"
        price_val = clean_price(row_dict.get(c_price, "")) if c_price else None
        raw_date = row_dict.get(c_date, "") if c_date else ""
        eff_date = parse_date_from_text(raw_date, fallback=default_date)
        notes = row_dict.get(c_notes, "") if c_notes else ""

        # Build rich text representation for retrieval & LLM context
        parts = [f"Supplier: {supplier}", f"Item: {item_name}"]
        if item_code:
            parts.append(f"Code: {item_code}")
        if gsm:
            parts.append(f"GSM: {gsm}")
        if size:
            parts.append(f"Size: {size}")
        if price_val is not None:
            parts.append(f"Price: PKR {price_val:,.0f} per {unit}")
        parts.append(f"Effective Date: {eff_date}")
        if notes:
            parts.append(f"Notes: {notes}")

        chunks.append(
            {
                "id": f"{source_file}_row_{idx + 2}",
                "source_file": source_file,
                "location": f"Row {idx + 2}",
                "effective_date": eff_date,
                "supplier": supplier,
                "item_code": item_code,
                "item_name": item_name,
                "gsm": gsm,
                "size": size,
                "unit": unit,
                "price": price_val,
                "notes": notes,
                "kind": "structured" if price_val is not None else "text",
                "text": " | ".join(parts),
                "status": "LATEST",
            }
        )
    return chunks


def raw_text_to_chunks(text: str, source_file: str, default_date: str) -> List[Dict[str, Any]]:
    """Split unstructured PDF/TXT/WhatsApp dealer messages into date-tagged RAG chunks."""
    chunks: List[Dict[str, Any]] = []
    lines = [ln.strip() for ln in re.split(r"\n+", text) if ln.strip()]
    for idx, ln in enumerate(lines, start=1):
        if len(ln) < 4:
            continue
        eff_date = parse_date_from_text(ln, fallback=default_date)
        # Heuristic price extraction for free-text lines like "230g Bleach Paper = 11,500"
        price_val = None
        m_price = re.search(
            r"(?:pkr|rs\.?|=|:|-|@)\s*([\d,]+(?:\.\d+)?)", ln, flags=re.IGNORECASE
        )
        if m_price:
            price_val = clean_price(m_price.group(1))
        chunks.append(
            {
                "id": f"{source_file}_ln_{idx}",
                "source_file": source_file,
                "location": f"Line {idx}",
                "effective_date": eff_date,
                "supplier": source_file.replace(".txt", "").replace(".pdf", ""),
                "item_code": "",
                "item_name": ln[:80],
                "gsm": "",
                "size": "",
                "unit": "unit",
                "price": price_val,
                "notes": "",
                "kind": "text",
                "text": f"[{eff_date}] {ln}",
                "status": "LATEST",
            }
        )
    return chunks


def mark_latest_and_superseded(chunks: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    For structured price rows, mark only the newest effective_date entry per
    (supplier, item_key) as LATEST and older entries as SUPERSEDED.
    """
    latest_dates: Dict[Tuple[str, str], str] = {}
    for ch in chunks:
        if ch.get("kind") == "structured":
            item_key = normalize_key(ch.get("item_code") or ch.get("item_name"))
            sup_key = normalize_key(ch.get("supplier"))
            pair = (sup_key, item_key)
            cur = latest_dates.get(pair, "")
            if ch["effective_date"] >= cur:
                latest_dates[pair] = ch["effective_date"]

    updated = []
    for ch in chunks:
        item = dict(ch)
        if item.get("kind") == "structured":
            item_key = normalize_key(item.get("item_code") or item.get("item_name"))
            sup_key = normalize_key(item.get("supplier"))
            max_dt = latest_dates.get((sup_key, item_key), item["effective_date"])
            item["status"] = "LATEST" if item["effective_date"] == max_dt else "SUPERSEDED"
        else:
            item["status"] = "TEXT_NOTE"
        updated.append(item)
    return updated


def compute_price_changes(chunks: List[Dict[str, Any]]) -> pd.DataFrame:
    """Compare newest vs previous rate for each (supplier, item) pair."""
    grouped: Dict[Tuple[str, str], List[Dict[str, Any]]] = {}
    for ch in chunks:
        if ch.get("kind") == "structured" and ch.get("price") is not None:
            pair = (
                normalize_key(ch.get("supplier")),
                normalize_key(ch.get("item_code") or ch.get("item_name")),
            )
            grouped.setdefault(pair, []).append(ch)

    rows = []
    for items in grouped.values():
        sorted_items = sorted(items, key=lambda x: x["effective_date"], reverse=True)
        newest = sorted_items[0]
        older = None
        for candidate in sorted_items[1:]:
            if candidate["effective_date"] < newest["effective_date"]:
                older = candidate
                break

        old_price = older["price"] if older else None
        new_price = newest["price"]
        delta_pkr = (new_price - old_price) if old_price is not None else 0.0
        delta_pct = (delta_pkr / old_price * 100.0) if (old_price and old_price > 0) else 0.0

        rows.append(
            {
                "Supplier": newest["supplier"],
                "Item": newest["item_name"],
                "Code": newest["item_code"],
                "Unit": newest["unit"],
                "Old Date": older["effective_date"] if older else "—",
                "Old Price (PKR)": old_price,
                "New Date": newest["effective_date"],
                "New Price (PKR)": new_price,
                "Change (PKR)": delta_pkr if older else None,
                "Change (%)": round(delta_pct, 1) if older else None,
                "New Source": newest["source_file"],
                "Old Source": older["source_file"] if older else "—",
                "Notes": newest.get("notes", ""),
            }
        )
    df_diff = pd.DataFrame(rows)
    if not df_diff.empty:
        df_diff = df_diff.sort_values(
            by=["Change (%)", "Item"], ascending=[False, True], na_position="last"
        ).reset_index(drop=True)
    return df_diff


# -----------------------------------------------------------------------------
# Pure-Python Hybrid RAG Retriever (BM25 + Fuzzy Substring + Date Boost)
# -----------------------------------------------------------------------------
STOPWORDS = {
    "the", "is", "are", "was", "were", "a", "an", "of", "for", "to", "in", "on",
    "at", "and", "or", "me", "my", "what", "which", "how", "much", "give", "show",
    "tell", "please", "with", "between", "from", "by", "this", "that", "it", "do",
    "does", "ka", "ki", "ke", "kya", "hai", "batao", "rate", "rates", "price", "prices",
}


def tokenize(text: str) -> List[str]:
    norm = re.sub(r"(\d+)\s*(?:gm|gsm|gram|grams)\b", r"\1g", str(text).lower())
    raw = re.findall(r"[a-z0-9]+", norm)
    return [t for t in raw if t not in STOPWORDS and len(t) > 0]


def char_ngrams(text: str, n: int = 3) -> Counter:
    clean = re.sub(r"[^a-z0-9]", "", str(text).lower())
    if len(clean) < n:
        return Counter([clean]) if clean else Counter()
    return Counter(clean[i : i + n] for i in range(len(clean) - n + 1))


def hybrid_retrieve(
    query: str,
    chunks: List[Dict[str, Any]],
    top_k: int = 10,
    prefer_latest: bool = True,
) -> List[Tuple[Dict[str, Any], float]]:
    """
    Combine BM25 keyword matching, character-trigram cosine similarity (for typos),
    and date-status boosting. Works zero-config on Streamlit Cloud (no SQLite/Chroma issues).
    """
    if not chunks:
        return []

    q_lower = query.lower()
    # Detect queries that explicitly ask for comparisons / history / changes / all items
    wants_comparison = any(
        w in q_lower
        for w in (
            "compare", "diff", "change", "jump", "increase", "drop", "old", "previous",
            "nov", "dec", "oct", "history", "vs", "versus", "most", "all", "list", "summary",
            "cheapest", "lowest", "highest", "best", "supplier", "dealer",
        )
    )

    q_tokens = tokenize(query)
    if not q_tokens:
        # Broad overview query -> return latest structured entries first
        ordered = sorted(
            chunks,
            key=lambda c: (0 if c["status"] == "LATEST" else 1, c["effective_date"]),
            reverse=False,
        )
        return [(c, 1.0) for c in ordered[:top_k]]

    docs_tokens = [tokenize(c["text"]) for c in chunks]
    n_docs = len(docs_tokens)
    avgdl = sum(len(d) for d in docs_tokens) / max(n_docs, 1)

    df_counts: Counter = Counter()
    for d in docs_tokens:
        for t in set(d):
            df_counts[t] += 1

    q_ngrams = char_ngrams(" ".join(q_tokens))
    q_ng_norm = math.sqrt(sum(v * v for v in q_ngrams.values())) or 1.0

    newest_structured_date = max(
        (c["effective_date"] for c in chunks if c.get("kind") == "structured"),
        default="0000-00-00",
    )
    scored: List[Tuple[Dict[str, Any], float]] = []
    k1, b = 1.5, 0.75

    for ch, d_tok in zip(chunks, docs_tokens):
        # 1. BM25 score
        tf = Counter(d_tok)
        dl = len(d_tok) or 1
        bm25 = 0.0
        for t in q_tokens:
            f = tf.get(t, 0)
            if f > 0:
                idf = math.log((n_docs - df_counts[t] + 0.5) / (df_counts[t] + 0.5) + 1.0)
                bm25 += idf * (f * (k1 + 1)) / (f + k1 * (1 - b + b * dl / max(avgdl, 1e-6)))

        # 2. Fuzzy character trigram cosine similarity
        d_ngrams = char_ngrams(ch["text"])
        common = set(q_ngrams.keys()) & set(d_ngrams.keys())
        dot = sum(q_ngrams[k] * d_ngrams[k] for k in common)
        d_ng_norm = math.sqrt(sum(v * v for v in d_ngrams.values())) or 1.0
        fuzzy_cos = dot / (q_ng_norm * d_ng_norm)

        base_score = bm25 + 2.2 * fuzzy_cos

        # 3. Date-awareness boost (including live pasted TEXT_NOTE updates)
        if prefer_latest and not wants_comparison:
            if ch["status"] == "LATEST":
                base_score *= 1.35
            elif ch["status"] == "TEXT_NOTE":
                base_score *= 1.45 if ch["effective_date"] >= newest_structured_date else 1.15
            elif ch["status"] == "SUPERSEDED":
                base_score *= 0.65

        if wants_comparison and ch["kind"] == "structured":
            base_score += 0.35  # keep both old and new structured pairs visible for comparisons

        scored.append((ch, round(base_score, 3)))

    scored.sort(key=lambda x: (x[1], x[0]["effective_date"]), reverse=True)
    return scored[:top_k]


def build_rag_context(
    retrieved: List[Tuple[Dict[str, Any], float]],
    diff_df: pd.DataFrame,
    include_diffs: bool = True,
) -> str:
    """Format retrieved chunks and Python-verified old-vs-new price changes for Groq."""
    lines = ["### RETRIEVED PRICE-SHEET EVIDENCE"]
    for idx, (ch, score) in enumerate(retrieved, start=1):
        lines.append(
            f"[{idx}] ({ch['status']} | {ch['source_file']} | {ch['location']} | "
            f"score={score:.2f}) {ch['text']}"
        )

    if include_diffs and not diff_df.empty:
        lines.append("\n### VERIFIED OLD vs NEW PRICE CHANGES (PYTHON-COMPUTED)")
        for _, r in diff_df.iterrows():
            if pd.notna(r["Change (PKR)"]):
                sign = "+" if r["Change (PKR)"] > 0 else ""
                lines.append(
                    f"- {r['Supplier']} | {r['Item']} ({r['Unit']}): "
                    f"OLD {r['Old Date']} = PKR {r['Old Price (PKR)']:,.0f} -> "
                    f"NEW {r['New Date']} = PKR {r['New Price (PKR)']:,.0f} "
                    f"({sign}PKR {r['Change (PKR)']:,.0f}, {sign}{r['Change (%)']:.1f}%)"
                )
            else:
                lines.append(
                    f"- {r['Supplier']} | {r['Item']} ({r['Unit']}): "
                    f"LATEST {r['New Date']} = PKR {r['New Price (PKR)']:,.0f} (single date only)"
                )
    return "\n".join(lines)


# -----------------------------------------------------------------------------
# Session State Initialization
# -----------------------------------------------------------------------------
def load_sample_data() -> None:
    nov_df = pd.read_csv(io.StringIO(SAMPLE_NOV_CSV))
    dec_df = pd.read_csv(io.StringIO(SAMPLE_DEC_CSV))
    chunks = df_to_chunks(nov_df, "sample_nov_2026_rates.csv", "2026-11-10")
    chunks += df_to_chunks(dec_df, "sample_dec_2026_rates.csv", "2026-12-15")
    st.session_state.chunks = mark_latest_and_superseded(chunks)
    st.session_state.loaded_sources = [
        "sample_nov_2026_rates.csv",
        "sample_dec_2026_rates.csv",
    ]
    st.session_state.using_samples = True


if "chunks" not in st.session_state:
    st.session_state.chunks = []
    st.session_state.loaded_sources = []
    st.session_state.using_samples = False
    load_sample_data()

if "chat_messages" not in st.session_state:
    st.session_state.chat_messages = [
        {
            "role": "assistant",
            "content": (
                "Assalam-o-Alaikum! I'm **NayaRate AI** — *never quote last month's rate*. I'm your date-aware price-list chatbot. "
                "I've preloaded **two sample supplier sheets** (Nov 2026 & Dec 2026) so you can test me right away.\n\n"
                "Try asking me:\n"
                "- *\"What's the latest price for 230g bleach paper and which supplier is cheaper?\"*\n"
                "- *\"Quote 10 bundles of 230g and 5 bundles of 250g with 10% profit margin\"*\n"
                "- *\"Which items jumped the most from November to December?\"*\n"
                "- *\"210g ka latest rate kya hai?\"* (English or Roman Urdu both work!)"
            ),
            "evidence": [],
        }
    ]

if "pending_prompt" not in st.session_state:
    st.session_state.pending_prompt = None
if "whatsapp_draft" not in st.session_state:
    st.session_state.whatsapp_draft = ""

# -----------------------------------------------------------------------------
# Sidebar Controls
# -----------------------------------------------------------------------------
with st.sidebar:
    st.markdown("## 💹 NayaRate Settings")

    secret_key, has_secret = get_groq_api_key()
    if has_secret:
        st.success("Groq API key loaded from Secrets.")
        override = st.text_input(
            "Override Groq API Key (optional)",
            type="password",
            placeholder="gsk_...",
        )
        groq_api_key = override.strip() if override.strip() else secret_key
    else:
        groq_api_key = st.text_input(
            "Groq API Key",
            type="password",
            placeholder="gsk_...",
            help="Free key at console.groq.com",
        ).strip()
        if not groq_api_key:
            st.info("Add your Groq API key here or in Streamlit Secrets (`GROQ_API_KEY`).")

    available_models = fetch_available_groq_models(groq_api_key or "")
    groq_model = st.selectbox(
        "Groq Model",
        options=available_models,
        index=0,
        help="Fetched live from Groq's active model catalog.",
    )

    st.divider()
    st.markdown("### 🎛️ RAG Controls")
    strict_grounding = st.toggle(
        "Strict Grounding (no guessing)",
        value=True,
        help="Answer strictly from uploaded supplier sheets and cite exact sources.",
    )
    top_k = st.slider("Retrieved Chunks (Top-K)", min_value=4, max_value=20, value=12)
    default_markup = st.number_input("Default Markup (%)", min_value=0.0, max_value=100.0, value=10.0, step=1.0)

    st.divider()
    st.markdown("### 📚 Active Sheets")
    if st.session_state.loaded_sources:
        for src in st.session_state.loaded_sources:
            st.caption(f"• `{src}`")
    else:
        st.caption("No sheets loaded yet.")

    if st.session_state.using_samples:
        st.caption("⚠️ Currently using fictional sample demo rates.")

    if st.button("🗑️ Clear Chat History", use_container_width=True):
        st.session_state.chat_messages = [st.session_state.chat_messages[0]]
        st.rerun()

# -----------------------------------------------------------------------------
# Hero Header & Top KPI Row
# -----------------------------------------------------------------------------
st.markdown(
    """
    <div class="nr-hero">
        <h1>💹 NayaRate AI — Never Quote Last Month's Rate</h1>
        <p>Ask questions in plain English (or Roman Urdu), compare old vs. new supplier rate sheets automatically, catch silent price jumps before quoting, and generate instant WhatsApp customer quotes.</p>
        <div class="nr-badge-row">
            <span class="nr-pill">Workplace Transformation</span>
            <span class="nr-pill">Date-Aware Hybrid RAG</span>
            <span class="nr-pill">Latest vs Superseded Guard</span>
            <span class="nr-pill">Live Groq Streaming</span>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

diff_df = compute_price_changes(st.session_state.chunks)
latest_count = sum(1 for c in st.session_state.chunks if c["status"] == "LATEST")
superseded_count = sum(1 for c in st.session_state.chunks if c["status"] == "SUPERSEDED")
increases_count = int((diff_df["Change (PKR)"].fillna(0) > 0).sum()) if not diff_df.empty else 0
max_jump = diff_df["Change (%)"].max() if (not diff_df.empty and diff_df["Change (%)"].notna().any()) else 0.0

k1, k2, k3, k4 = st.columns(4)
with k1:
    st.markdown(
        f'<div class="kpi-card"><div class="kpi-label">Active Latest Rows</div>'
        f'<div class="kpi-value">{latest_count}</div></div>',
        unsafe_allow_html=True,
    )
with k2:
    st.markdown(
        f'<div class="kpi-card"><div class="kpi-label">Old Superseded Rows</div>'
        f'<div class="kpi-value">{superseded_count}</div></div>',
        unsafe_allow_html=True,
    )
with k3:
    st.markdown(
        f'<div class="kpi-card kpi-card-red"><div class="kpi-label">Price Increases Caught</div>'
        f'<div class="kpi-value">{increases_count}</div></div>',
        unsafe_allow_html=True,
    )
with k4:
    st.markdown(
        f'<div class="kpi-card kpi-card-green"><div class="kpi-label">Biggest Rate Jump</div>'
        f'<div class="kpi-value">+{max_jump:.1f}%</div></div>',
        unsafe_allow_html=True,
    )

# -----------------------------------------------------------------------------
# Main Workspace Tabs
# -----------------------------------------------------------------------------
tab_chat, tab_quote, tab_diff, tab_data = st.tabs(
    [
        "💬 Price-List Chatbot (RAG)",
        "🧮 Instant Quote Calculator",
        "📈 Old vs New Tracker",
        "📂 Price Sheets Library",
    ]
)

# -----------------------------------------------------------------------------
# TAB 1: RAG CHATBOT
# -----------------------------------------------------------------------------
with tab_chat:
    st.markdown("**Quick demo prompts** *(click any chip to ask immediately)*:")
    qp1, qp2, qp3, qp4 = st.columns(4)
    if qp1.button("Compare 230g Nov vs Dec", use_container_width=True):
        st.session_state.pending_prompt = "Compare 230g bleach paper prices between November and December for all suppliers and highlight which one is cheaper now."
    if qp2.button("Quote 10×230g + 5×250g", use_container_width=True):
        st.session_state.pending_prompt = f"Quote 10 bundles of 230g bleach paper and 5 bundles of 250g bleach paper using the cheapest latest rates, add {default_markup:g}% markup, and flag any price jumps."
    if qp3.button("Biggest price jumps?", use_container_width=True):
        st.session_state.pending_prompt = "Which items increased the most between the old and new price sheets? Show old rate, new rate, and % change."
    if qp4.button("Roman Urdu test", use_container_width=True):
        st.session_state.pending_prompt = "210g aur 230g bleach paper ka latest sasta rate kya hai aur purane rate se kitna farq hai?"

    def render_evidence_cards(evidence: List[Tuple[Dict[str, Any], float]]) -> None:
        if not evidence:
            return
        with st.expander(f"🔎 Evidence & Source Citations ({len(evidence)} retrieved chunks)"):
            for ch, score in evidence:
                is_old = ch["status"] == "SUPERSEDED"
                tag_html = (
                    '<span class="tag-old">SUPERSEDED</span>'
                    if is_old
                    else ('<span class="tag-latest">LATEST</span>' if ch["status"] == "LATEST" else '<span class="tag-latest">NOTE</span>')
                )
                css_cls = "ev-card ev-superseded" if is_old else "ev-card"
                st.markdown(
                    f'<div class="{css_cls}">{tag_html}<b>{ch["source_file"]}</b> ({ch["location"]}) '
                    f'• Date: <b>{ch["effective_date"]}</b> • Match: <code>{score:.2f}</code><br>'
                    f'{ch["text"]}</div>',
                    unsafe_allow_html=True,
                )

    chat_box = st.container(height=420)
    with chat_box:
        for msg in st.session_state.chat_messages:
            avatar = "🧑‍💼" if msg["role"] == "user" else "💹"
            with st.chat_message(msg["role"], avatar=avatar):
                st.markdown(msg["content"])
                if msg["role"] == "assistant" and msg.get("evidence"):
                    render_evidence_cards(msg["evidence"])

    typed_prompt = st.chat_input(
        "Ask about latest rates, supplier comparisons, price jumps, or customer quotes...",
        key="nr_chat_input",
    )

    user_prompt = typed_prompt or st.session_state.pending_prompt
    if st.session_state.pending_prompt:
        st.session_state.pending_prompt = None

    if user_prompt:
        if not st.session_state.chunks:
            st.warning("Please upload a price sheet or load sample data in the **Price Sheets Library** tab first.")
        elif not groq_api_key:
            st.warning("Please add your Groq API key in the sidebar (or in Streamlit Secrets as `GROQ_API_KEY`) to chat.")
        else:
            st.session_state.chat_messages.append({"role": "user", "content": user_prompt})
            retrieved = hybrid_retrieve(user_prompt, st.session_state.chunks, top_k=top_k)
            rag_context = build_rag_context(retrieved, diff_df, include_diffs=True)

            grounding_rule = (
                "Answer STRICTLY using the retrieved evidence and Python-computed diff table below. "
                "If a requested item or supplier is not in the evidence, clearly say you don't have it in the uploaded sheets."
                if strict_grounding
                else "Prioritize the retrieved evidence below and clearly label anything outside the sheets."
            )

            system_prompt = (
                "You are NayaRate AI, a sharp, practical wholesale pricing assistant.\n"
                f"{grounding_rule}\n"
                "Rules:\n"
                "1. Always prioritize LATEST prices over SUPERSEDED ones for current quotes, and explicitly warn if an older sheet had a lower rate.\n"
                "2. Show exact arithmetic step-by-step when quoting quantities or markups (unit price × qty = subtotal).\n"
                "3. Cite the exact source filename and effective date for every price you state.\n"
                "4. Match the user's language (English or Roman Urdu). Keep formatting crisp with short bullets or a small Markdown table.\n\n"
                f"{rag_context}"
            )

            # Keep last 6 turns for smooth follow-ups
            recent_history = [
                {"role": m["role"], "content": m["content"]}
                for m in st.session_state.chat_messages[-7:-1]
            ]
            api_messages = [{"role": "system", "content": system_prompt}] + recent_history + [
                {"role": "user", "content": user_prompt}
            ]

            with chat_box:
                with st.chat_message("user", avatar="🧑‍💼"):
                    st.markdown(user_prompt)
                with st.chat_message("assistant", avatar="💹"):
                    try:
                        full_reply = st.write_stream(
                            stream_groq_chat(groq_api_key, groq_model, api_messages)
                        )
                    except Exception as e:
                        full_reply = f"Groq API error: {e}"
                        st.error(full_reply)
                    render_evidence_cards(retrieved)

            st.session_state.chat_messages.append(
                {
                    "role": "assistant",
                    "content": full_reply,
                    "evidence": retrieved,
                }
            )

# -----------------------------------------------------------------------------
# TAB 2: INSTANT QUOTE CALCULATOR (Deterministic Python Math + Groq Reply)
# -----------------------------------------------------------------------------
with tab_quote:
    st.subheader("🧮 Deterministic Customer Quote Builder")
    st.caption(
        "Python computes exact latest rates, superseded price-jump alerts, and markup profit — zero AI rounding errors."
    )

    if diff_df.empty:
        st.info("Load sample data or upload a structured CSV/Excel price sheet in **Price Sheets Library**.")
    else:
        suppliers = ["Cheapest Latest (Auto)"] + sorted(diff_df["Supplier"].unique().tolist())
        items = sorted(diff_df["Item"].unique().tolist())

        ctrl1, ctrl2, ctrl3 = st.columns([1.4, 1, 1])
        with ctrl1:
            sup_choice = st.selectbox("Supplier Mode", options=suppliers)
        with ctrl2:
            markup_pct = st.number_input("Profit Markup (%)", min_value=0.0, max_value=200.0, value=float(default_markup), step=0.5)
        with ctrl3:
            reply_lang = st.selectbox("WhatsApp Reply Language", options=["English", "Roman Urdu"])

        selected_items = st.multiselect(
            "Select Items for Customer Quote",
            options=items,
            default=items[:2] if len(items) >= 2 else items,
        )

        quote_rows = []
        alerts = []
        total_cost = 0.0
        total_old_cost = 0.0
        has_any_old = False

        if selected_items:
            qty_cols = st.columns(min(len(selected_items), 4))
            qty_map: Dict[str, int] = {}
            for i, item_name in enumerate(selected_items):
                with qty_cols[i % len(qty_cols)]:
                    qty_map[item_name] = st.number_input(
                        f"Qty: {item_name}", min_value=1, max_value=10000, value=10 if i == 0 else 5, key=f"qty_{item_name}"
                    )

            for item_name in selected_items:
                subset = diff_df[diff_df["Item"] == item_name]
                if sup_choice == "Cheapest Latest (Auto)":
                    picked = subset.sort_values("New Price (PKR)", ascending=True).iloc[0]
                else:
                    match = subset[subset["Supplier"] == sup_choice]
                    picked = match.iloc[0] if not match.empty else subset.sort_values("New Price (PKR)").iloc[0]

                qty = qty_map[item_name]
                unit_new = float(picked["New Price (PKR)"])
                unit_old = float(picked["Old Price (PKR)"]) if pd.notna(picked["Old Price (PKR)"]) else unit_new
                if pd.notna(picked["Old Price (PKR)"]):
                    has_any_old = True

                line_cost = qty * unit_new
                line_old_cost = qty * unit_old
                line_sell = line_cost * (1 + markup_pct / 100.0)
                total_cost += line_cost
                total_old_cost += line_old_cost

                if unit_new > unit_old:
                    diff_u = unit_new - unit_old
                    pct_u = (diff_u / unit_old) * 100.0
                    alerts.append(
                        f"⚠️ **{item_name}** ({picked['Supplier']}): jumped **+PKR {diff_u:,.0f} (+{pct_u:.1f}%)** "
                        f"since {picked['Old Date']}! Quoting the old rate would lose **PKR {qty * diff_u:,.0f}** on this order."
                    )

                quote_rows.append(
                    {
                        "Item": item_name,
                        "Supplier": picked["Supplier"],
                        "Qty": qty,
                        "Unit": picked["Unit"],
                        "Latest Unit Cost": f"PKR {unit_new:,.0f}",
                        "Cost Subtotal": f"PKR {line_cost:,.0f}",
                        f"Selling (+{markup_pct:g}%)": f"PKR {line_sell:,.0f}",
                        "Source Sheet": f"{picked['New Source']} ({picked['New Date']})",
                    }
                )

            for a in alerts:
                st.markdown(f'<div class="jump-alert">{a}</div>', unsafe_allow_html=True)
            if not alerts:
                st.markdown('<div class="ok-alert">✅ No price increases detected on these items vs. prior sheets.</div>', unsafe_allow_html=True)

            st.dataframe(pd.DataFrame(quote_rows), use_container_width=True, hide_index=True)

            total_sell = total_cost * (1 + markup_pct / 100.0)
            total_profit = total_sell - total_cost
            saved_loss = max(0.0, total_cost - total_old_cost) if has_any_old else 0.0

            q1, q2, q3, q4 = st.columns(4)
            q1.metric("Latest Supplier Cost", f"PKR {total_cost:,.0f}")
            q2.metric("Customer Quote Total", f"PKR {total_sell:,.0f}")
            q3.metric("Gross Profit", f"PKR {total_profit:,.0f}")
            q4.metric("Loss Avoided vs Old Sheet", f"PKR {saved_loss:,.0f}")

            btn_wa, btn_dl = st.columns([1.2, 1])
            summary_lines = [
                f"- {r['Qty']} × {r['Item']} ({r['Unit']}) = {r[f'Selling (+{markup_pct:g}%)']}"
                for r in quote_rows
            ]
            plain_quote = (
                "Quote Summary (Sample/Calculated):\n"
                + "\n".join(summary_lines)
                + f"\nTotal Payable: PKR {total_sell:,.0f}\n"
            )
            with btn_dl:
                st.download_button(
                    "⬇️ Download Quote (.txt)",
                    data=plain_quote,
                    file_name="nayarate_quote.txt",
                    mime="text/plain",
                    use_container_width=True,
                )
            with btn_wa:
                if st.button("✨ Draft Ready-to-Send WhatsApp Reply", type="primary", use_container_width=True):
                    if not groq_api_key:
                        st.session_state.whatsapp_draft = plain_quote
                    else:
                        prompt = (
                            f"Write a short, polite, ready-to-send WhatsApp quote message in {reply_lang} "
                            "for a wholesale customer using ONLY these exact verified figures (do not change any numbers):\n\n"
                            f"{plain_quote}\n"
                            "Mention prices are valid based on the latest supplier rate sheet and invite confirmation."
                        )
                        with st.spinner("Drafting WhatsApp message..."):
                            try:
                                client = Groq(api_key=groq_api_key)
                                comp = client.chat.completions.create(
                                    model=groq_model,
                                    messages=[{"role": "user", "content": prompt}],
                                    temperature=0.3,
                                    max_tokens=400,
                                )
                                st.session_state.whatsapp_draft = comp.choices[0].message.content
                            except Exception as e:
                                st.error(f"Groq API error: {e}")

            if st.session_state.whatsapp_draft:
                st.text_area("Copy & paste into WhatsApp:", value=st.session_state.whatsapp_draft, height=180)

# -----------------------------------------------------------------------------
# TAB 3: OLD vs NEW PRICE TRACKER
# -----------------------------------------------------------------------------
with tab_diff:
    st.subheader("📈 Price Change Tracker (Latest vs. Previous Sheet)")
    if diff_df.empty:
        st.info("No structured price rows loaded yet.")
    else:
        chart_df = diff_df[diff_df["Old Price (PKR)"].notna()].copy()
        if not chart_df.empty:
            chart_df["Label"] = chart_df["Item"] + " (" + chart_df["Supplier"].str.split().str[0] + ")"
            st.markdown("**Old vs. New Rate Comparison (PKR)**")
            st.bar_chart(
                chart_df.set_index("Label")[["Old Price (PKR)", "New Price (PKR)"]],
                color=["#f59e0b", "#0ea5e9"],
            )

        def style_change(val):
            if pd.isna(val):
                return ""
            if val > 0:
                return "color: #fb7185; font-weight: bold;"
            if val < 0:
                return "color: #34d399; font-weight: bold;"
            return "color: #94a3b8;"

        display_cols = [
            "Supplier", "Item", "Old Date", "Old Price (PKR)",
            "New Date", "New Price (PKR)", "Change (PKR)", "Change (%)", "New Source"
        ]
        styler = diff_df[display_cols].style
        styled = (
            styler.map(style_change, subset=["Change (PKR)", "Change (%)"])
            if hasattr(styler, "map")
            else styler.applymap(style_change, subset=["Change (PKR)", "Change (%)"])
        )
        st.dataframe(styled, use_container_width=True, hide_index=True)

# -----------------------------------------------------------------------------
# TAB 4: PRICE SHEETS LIBRARY (REAL RAG INGESTION)
# -----------------------------------------------------------------------------
with tab_data:
    st.subheader("📂 Upload Supplier Price Sheets or Paste WhatsApp Updates")

    col_u1, col_u2 = st.columns([1.2, 1], gap="large")
    with col_u1:
        st.markdown('<div class="glass-box">', unsafe_allow_html=True)
        st.markdown("**1. Upload CSV, Excel (.xlsx), PDF, or TXT files**")
        default_up_date = st.date_input(
            "Fallback effective date (used if filename/rows lack a date)",
            value=date.today(),
        )
        uploaded_files = st.file_uploader(
            "Drop one or more supplier sheets",
            type=["csv", "xlsx", "pdf", "txt"],
            accept_multiple_files=True,
        )
        if st.button("➕ Index Uploaded Files", type="primary"):
            if not uploaded_files:
                st.warning("Choose at least one file first.")
            else:
                new_chunks: List[Dict[str, Any]] = []
                new_names: List[str] = []
                for uf in uploaded_files:
                    fname = uf.name
                    fallback_dt = parse_date_from_text(fname, fallback=default_up_date.isoformat())
                    try:
                        if fname.lower().endswith(".csv"):
                            df = pd.read_csv(uf)
                            new_chunks.extend(df_to_chunks(df, fname, fallback_dt))
                        elif fname.lower().endswith(".xlsx"):
                            df = pd.read_excel(uf)
                            new_chunks.extend(df_to_chunks(df, fname, fallback_dt))
                        elif fname.lower().endswith(".pdf"):
                            reader = PdfReader(uf)
                            pdf_text = "\n".join((p.extract_text() or "") for p in reader.pages)
                            new_chunks.extend(raw_text_to_chunks(pdf_text, fname, fallback_dt))
                        else:
                            txt = uf.getvalue().decode("utf-8", errors="replace")
                            new_chunks.extend(raw_text_to_chunks(txt, fname, fallback_dt))
                        new_names.append(fname)
                    except Exception as e:
                        st.error(f"Could not read `{fname}`: {e}")

                if new_chunks:
                    if st.session_state.using_samples:
                        replace_samples = True
                        # Append or keep? Keep only newly uploaded unless user wants samples mixed
                        base = []
                    else:
                        replace_samples = False
                        base = st.session_state.chunks
                    combined = base + new_chunks
                    st.session_state.chunks = mark_latest_and_superseded(combined)
                    if replace_samples:
                        st.session_state.loaded_sources = list(dict.fromkeys(new_names))
                        st.session_state.using_samples = False
                    else:
                        st.session_state.loaded_sources = list(
                            dict.fromkeys(st.session_state.loaded_sources + new_names)
                        )
                    st.success(f"Indexed {len(new_chunks)} rows/lines from {len(new_names)} file(s)!")
                    st.rerun()
        st.markdown("</div>", unsafe_allow_html=True)

    with col_u2:
        st.markdown('<div class="glass-box">', unsafe_allow_html=True)
        st.markdown("**2. Paste a Quick WhatsApp / Dealer Rate Update**")
        paste_label = st.text_input("Source Label", value="whatsapp_update_dec_2026.txt")
        paste_date = st.date_input("Update Date", value=date.today(), key="paste_dt")
        paste_text = st.text_area(
            "Paste message lines",
            height=130,
            placeholder="Example:\nBleach Paper 230g - PKR 11,800 per bundle (new rate effective Dec 20, 2026)\nKraft Paper 120g = 8,500",
        )
        if st.button("📥 Add Text Update to RAG"):
            if not paste_text.strip():
                st.warning("Paste some rate text first.")
            else:
                added = raw_text_to_chunks(paste_text.strip(), paste_label.strip() or "pasted_note.txt", paste_date.isoformat())
                st.session_state.chunks = mark_latest_and_superseded(st.session_state.chunks + added)
                if paste_label.strip() not in st.session_state.loaded_sources:
                    st.session_state.loaded_sources.append(paste_label.strip())
                st.success(f"Added {len(added)} searchable lines to RAG!")
                st.rerun()
        st.markdown("</div>", unsafe_allow_html=True)

    b_demo, b_clear = st.columns(2)
    with b_demo:
        if st.button("🔄 Reload Sample Paper Rate Sheets (Nov & Dec 2026)", use_container_width=True):
            load_sample_data()
            st.success("Sample demo data reloaded!")
            st.rerun()
    with b_clear:
        if st.button("🧹 Clear All Loaded Data", use_container_width=True):
            st.session_state.chunks = []
            st.session_state.loaded_sources = []
            st.session_state.using_samples = False
            st.rerun()

    if st.session_state.chunks:
        st.markdown("**Indexed RAG Knowledge Base**")
        kb_df = pd.DataFrame(
            [
                {
                    "Status": c["status"],
                    "Date": c["effective_date"],
                    "Supplier": c["supplier"],
                    "Item": c["item_name"],
                    "Price (PKR)": c["price"],
                    "Source": f"{c['source_file']} ({c['location']})",
                }
                for c in st.session_state.chunks
            ]
        )
        st.dataframe(kb_df, use_container_width=True, hide_index=True)
