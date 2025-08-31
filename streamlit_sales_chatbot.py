import os
import io
import json
from typing import List, Dict, Tuple

import streamlit as st
from google import genai

# Optional parsers (installed via requirements)
from PyPDF2 import PdfReader
from docx import Document as DocxDocument
from pptx import Presentation
from openpyxl import load_workbook


# -----------------------------
# App Config
# -----------------------------
st.set_page_config(page_title="IT Sales Assistant", page_icon="💼", layout="wide")
st.title("💼 IT Sales Assistant Chatbot")
st.caption("Sell servers, storage, and IT solutions with an AI copilot")


# -----------------------------
# Sidebar Controls
# -----------------------------
with st.sidebar:
    st.subheader("Settings")
    api_key_input = st.text_input("Gemini API Key (Google AI)", type="password")

    st.markdown("---")
    st.subheader("Sales Context")
    region = st.selectbox("Currency (IDR/USD)", ["IDR", "USD"], index=0)
    target_margin = st.slider("Target margin %", min_value=5, max_value=50, value=20, step=1)
    max_recos = st.slider("Max recommendations", min_value=1, max_value=8, value=4)
    focus_area = st.multiselect(
        "Focus areas",
        ["Servers", "Storage", "Networking", "Virtualization", "Backup/DR", "Security"],
        default=["Servers", "Storage"],
    )

    st.caption("Sales limited to Indonesia; use IDR or USD.")

    st.markdown("---")
    st.subheader("Partner Vendors")
    partners = ["Supermicro", "HPE", "Infortrend", "Red Hat", "Canonical", "Sophos", "Arista"]
    st.write(", ".join(partners))

    st.markdown("---")
    reset_button = st.button("Reset Conversation", help="Clear all messages and restart")


# -----------------------------
# API Key Resolution
# -----------------------------
secrets_key = None
try:
    if "api" in st.secrets and "google" in st.secrets["api"]:
        secrets_key = st.secrets["api"]["google"]
except Exception:
    secrets_key = None

manual_key = st.session_state.get("manual_api_key")
GOOGLE_API_KEY = manual_key or api_key_input or secrets_key or os.getenv("GOOGLE_API_KEY")

if not GOOGLE_API_KEY:
    st.warning("Enter your Gemini API Key to start.")
    with st.form("api_gate_form"):
        form_key = st.text_input("Gemini API Key", type="password")
        submitted = st.form_submit_button("Save and Start")
    if submitted and form_key:
        st.session_state.manual_api_key = form_key
        st.success("API Key saved for this session.")
        st.rerun()
    st.stop()


# -----------------------------
# Data Loading (Product Catalog)
# -----------------------------
BASE_DIR = os.path.dirname(__file__)
DATA_DIR = os.path.join(BASE_DIR, "data")
DATA_PATH = os.path.join(DATA_DIR, "products.json")
RESOURCES_PATH = os.path.join(DATA_DIR, "resources.json")


@st.cache_data(show_spinner=False)
def load_products(path: str) -> List[Dict]:
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return []


def load_resources(path: str) -> List[Dict]:
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return []


def save_products(path: str, items: List[Dict]) -> bool:
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            json.dump(items, f, indent=2, ensure_ascii=False)
        return True
    except Exception:
        return False


def save_resources(path: str, items: List[Dict]) -> bool:
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            json.dump(items, f, indent=2, ensure_ascii=False)
        return True
    except Exception:
        return False


products = load_products(DATA_PATH)
resources = load_resources(RESOURCES_PATH)


# -----------------------------
# Simple Retrieval for Context
# -----------------------------
KEY_FIELDS = ["name", "category", "vendor", "cpu", "ram", "storage", "network", "tags", "use_cases"]


def product_text(p: Dict) -> str:
    fields = []
    for k in KEY_FIELDS:
        v = p.get(k)
        if isinstance(v, list):
            fields.append(", ".join(map(str, v)))
        elif v is not None:
            fields.append(str(v))
    fields.append(f"base_price: {p.get('base_price', 'n/a')}")
    return " | ".join(fields)


def score_product(query: str, p: Dict) -> int:
    text = (query or "").lower()
    hay = product_text(p).lower()
    score = 0
    # naive keyword overlap
    for token in set(t for t in text.replace("/", " ").replace(",", " ").split() if len(t) > 2):
        if token in hay:
            score += 1
    return score


def retrieve_context(query: str, k: int, allowed_categories: List[str]) -> Tuple[str, List[Dict]]:
    if not products:
        return "", []

    filtered = [p for p in products if (not allowed_categories) or (p.get("category") in allowed_categories)]
    ranked = sorted(filtered, key=lambda p: score_product(query, p), reverse=True)[:k]
    lines = []
    for p in ranked:
        price = p.get("base_price")
        lines.append(
            f"- {p.get('name')} ({p.get('vendor')}, {p.get('category')}): base {price} | key specs: CPU={p.get('cpu')} RAM={p.get('ram')} Storage={p.get('storage')} Network={p.get('network')} | tags: {', '.join(p.get('tags', []))}"
        )
    return "\n".join(lines), ranked


def score_text(query: str, text: str) -> int:
    q = (query or "").lower()
    t = (text or "").lower()
    score = 0
    for token in set(tk for tk in q.replace("/", " ").replace(",", " ").split() if len(tk) > 2):
        if token in t:
            score += 1
    return score


def retrieve_resource_snippets(query: str, k: int = 5) -> List[Dict]:
    if not resources:
        return []
    ranked = sorted(resources, key=lambda r: score_text(query, r.get("text", "")), reverse=True)[:k]
    return ranked


def compute_sell_price(base_price: float, margin_percent: int) -> float:
    try:
        base = float(base_price)
    except Exception:
        return 0.0
    return round(base * (1 + (margin_percent / 100.0)), 2)


# -----------------------------
# System Prompt
# -----------------------------
SYSTEM_PROMPT_TEMPLATE = (
    "You are an expert IT solutions salesperson operating in Indonesia only. "
    "You help qualify customers, recommend server, storage, networking, and related solutions, "
    "and propose bundles with clear reasoning. Our official partners are Supermicro, HPE, Infortrend, Red Hat, Canonical, Sophos, and Arista. "
    "Prefer recommending these vendors unless the user requests otherwise.\n\n"
    "Follow these rules: \n"
    "1) Ask 2-4 clarifying questions when details are missing (workloads, users, growth, budget, uptime, security).\n"
    "2) Recommend 1-3 options with pros/cons and rough pricing.\n"
    "3) Sales limited to Indonesia. Show pricing as '{currency}' (IDR or USD) and include target margin of {margin}% (assume base is list price).\n"
    "4) Propose add-ons: support, backup/DR, virtualization, security when relevant.\n"
    "5) Be concise, use bullet points, and avoid hallucinations. Say 'I don't know' if insufficient info.\n"
    "6) If the user asks for an email or quote, return a neatly formatted draft.\n"
)


def build_system_prompt(currency: str, margin: int) -> str:
    return SYSTEM_PROMPT_TEMPLATE.format(currency=currency, margin=margin)


# -----------------------------
# Client and Session State
# -----------------------------
if ("genai_client" not in st.session_state) or (getattr(st.session_state, "_last_key", None) != GOOGLE_API_KEY):
    st.session_state.genai_client = genai.Client(api_key=GOOGLE_API_KEY)
    st.session_state._last_key = GOOGLE_API_KEY
    st.session_state.pop("chat", None)
    st.session_state.pop("messages", None)


if reset_button:
    st.session_state.pop("chat", None)
    st.session_state.pop("messages", None)
    st.rerun()


if "messages" not in st.session_state:
    st.session_state.messages = []


def ensure_chat(system_prompt: str):
    if "chat" not in st.session_state:
        # Try to create chat with system instruction if supported
        try:
            st.session_state.chat = st.session_state.genai_client.chats.create(
                model="gemini-2.5-flash", system_instruction=system_prompt
            )
        except Exception:
            # Fallback without system instruction
            st.session_state.chat = st.session_state.genai_client.chats.create(model="gemini-2.5-flash")


# -----------------------------
# Top Helper UI (Quick actions)
# -----------------------------
st.markdown(
    """
    Tip: Ask me to qualify a deal, size a server, compare vendors, draft a quote, or write a follow-up email.
    """
)

cols = st.columns(4)
quick_prompts = {
    "Deal Qualify": "Help me qualify this opportunity. Ask the right questions.",
    "Server Sizing": "Size a server for a virtualization cluster ~50 VMs, moderate IO.",
    "Compare Options": "Compare 2 server options for a database workload with HA.",
    "Draft Email": "Draft a follow-up email summarizing our proposal and next steps.",
}
qp_chosen = None
for i, (label, text) in enumerate(quick_prompts.items()):
    if cols[i].button(label):
        qp_chosen = text


# -----------------------------
# Document Upload/Ingestion
# -----------------------------
st.markdown("---")
with st.expander("Upload product docs (PDF, DOCX, PPTX, XLSX, CSV)", expanded=False):
    uploaded = st.file_uploader(
        "Drop files to add resources or import products",
        type=["pdf", "docx", "pptx", "xlsx", "csv"],
        accept_multiple_files=True,
    )
    import_mode = st.radio(
        "For spreadsheets (XLSX/CSV):",
        [
            "Treat as products list (add/update)",
            "Treat as general resource text",
        ],
        index=0,
        horizontal=True,
    )
    colu1, colu2 = st.columns([1, 3])
    with colu1:
        process_btn = st.button("Process Uploads", use_container_width=True)
    with colu2:
        st.caption(
            "Excel/CSV expected columns (case-insensitive): name, vendor, category, base_price, cpu, ram, storage, network, tags, use_cases"
        )

    def extract_pdf(file_obj: io.BytesIO) -> str:
        reader = PdfReader(file_obj)
        texts = []
        for page in reader.pages:
            try:
                texts.append(page.extract_text() or "")
            except Exception:
                continue
        return "\n\n".join(texts).strip()

    def extract_docx(file_obj: io.BytesIO) -> str:
        doc = DocxDocument(file_obj)
        paras = [p.text for p in doc.paragraphs if p.text]
        return "\n".join(paras).strip()

    def extract_pptx(file_obj: io.BytesIO) -> str:
        pres = Presentation(file_obj)
        lines = []
        for slide in pres.slides:
            for shape in slide.shapes:
                if hasattr(shape, "text"):
                    txt = (shape.text or "").strip()
                    if txt:
                        lines.append(txt)
        return "\n".join(lines).strip()

    def split_chunks(text: str, max_len: int = 800) -> List[str]:
        text = text.replace("\r", "\n")
        parts: List[str] = []
        buf = []
        cur = 0
        for para in text.split("\n\n"):
            p = para.strip()
            if not p:
                continue
            if cur + len(p) > max_len and buf:
                parts.append("\n".join(buf))
                buf = [p]
                cur = len(p)
            else:
                buf.append(p)
                cur += len(p)
        if buf:
            parts.append("\n".join(buf))
        return parts or ([text[:max_len]] if text else [])

    def parse_csv_bytes(b: bytes) -> List[Dict]:
        import csv

        s = b.decode("utf-8", errors="ignore").splitlines()
        reader = csv.DictReader(s)
        rows = []
        for row in reader:
            rows.append({k.strip().lower(): (v.strip() if isinstance(v, str) else v) for k, v in row.items()})
        return rows

    def parse_xlsx_bytes(b: bytes) -> List[Dict]:
        wb = load_workbook(io.BytesIO(b), data_only=True, read_only=True)
        ws = wb.active
        headers = []
        rows = []
        for r_idx, row in enumerate(ws.iter_rows(values_only=True)):
            vals = [str(v).strip() if v is not None else "" for v in row]
            if r_idx == 0:
                headers = [v.lower() for v in vals]
            else:
                obj = {headers[i]: vals[i] if i < len(vals) else "" for i in range(len(headers))}
                rows.append(obj)
        return rows

    def rows_to_products(rows: List[Dict]) -> List[Dict]:
        out = []
        for r in rows:
            if not r.get("name"):
                continue
            prod = {
                "name": r.get("name"),
                "vendor": r.get("vendor"),
                "category": r.get("category"),
                "cpu": r.get("cpu") or None,
                "ram": r.get("ram") or None,
                "storage": r.get("storage") or None,
                "network": r.get("network") or None,
                "use_cases": [s.strip() for s in (r.get("use_cases") or "").split(",") if s.strip()],
                "tags": [s.strip() for s in (r.get("tags") or "").split(",") if s.strip()],
            }
            base_price = r.get("base_price")
            try:
                if base_price not in ("", None):
                    prod["base_price"] = float(str(base_price).replace(",", ""))
            except Exception:
                pass
            out.append(prod)
        return out

    def merge_products(existing: List[Dict], new_items: List[Dict]) -> Tuple[List[Dict], int, int]:
        index = {(p.get("name"), p.get("vendor")): i for i, p in enumerate(existing)}
        added = 0
        updated = 0
        for item in new_items:
            key = (item.get("name"), item.get("vendor"))
            if key in index:
                existing[index[key]].update({k: v for k, v in item.items() if v not in (None, "")})
                updated += 1
            else:
                existing.append(item)
                added += 1
        return existing, added, updated

    def append_resources(existing: List[Dict], source: str, text: str) -> int:
        if not text:
            return 0
        chunks = split_chunks(text)
        count = 0
        for idx, ch in enumerate(chunks):
            existing.append({
                "source": source,
                "chunk": idx,
                "text": ch,
            })
            count += 1
        return count

    if process_btn and uploaded:
        prod_added = prod_updated = res_chunks = 0
        new_products: List[Dict] = []
        for up in uploaded:
            name = up.name
            suffix = (os.path.splitext(name)[1] or "").lower()
            data = up.read()

            try:
                if suffix == ".pdf":
                    text = extract_pdf(io.BytesIO(data))
                    res_chunks += append_resources(resources, name, text)
                elif suffix == ".docx":
                    text = extract_docx(io.BytesIO(data))
                    res_chunks += append_resources(resources, name, text)
                elif suffix == ".pptx":
                    text = extract_pptx(io.BytesIO(data))
                    res_chunks += append_resources(resources, name, text)
                elif suffix == ".xlsx":
                    rows = parse_xlsx_bytes(data)
                    if import_mode.startswith("Treat as products"):
                        new_products.extend(rows_to_products(rows))
                    else:
                        # Treat as resource text: concatenate row values
                        text = "\n".join([" | ".join(v for v in r.values()) for r in rows])
                        res_chunks += append_resources(resources, name, text)
                elif suffix == ".csv":
                    rows = parse_csv_bytes(data)
                    if import_mode.startswith("Treat as products"):
                        new_products.extend(rows_to_products(rows))
                    else:
                        text = "\n".join([" | ".join(v for v in r.values()) for r in rows])
                        res_chunks += append_resources(resources, name, text)
                else:
                    st.warning(f"Unsupported file type: {name}")
            except Exception as e:
                st.error(f"Failed to process {name}: {e}")

        if new_products:
            products, a, u = merge_products(products, new_products)
            prod_added += a
            prod_updated += u
            if save_products(DATA_PATH, products):
                st.success(f"Products saved: added {prod_added}, updated {prod_updated}")
            else:
                st.error("Failed to save products.json")

        if res_chunks:
            if save_resources(RESOURCES_PATH, resources):
                st.success(f"Resources saved: added {res_chunks} text chunks")
            else:
                st.error("Failed to save resources.json")


# -----------------------------
# Explain From Datasheet
# -----------------------------
st.markdown("---")
with st.expander("Explain product from uploaded datasheet", expanded=False):
    # List all available datasheet sources
    ds_sources = sorted(list({r.get("source") for r in resources if r.get("source")}))
    if not ds_sources:
        st.info("No datasheet uploaded yet. Please upload first.")
    else:
        ds_choice = st.selectbox("Choose datasheet", ds_sources)
        ds_style = st.selectbox(
            "Output style",
            [
                "Short summary",
                "Detailed explanation",
                "Marketing-friendly (sales pitch)",
            ],
            index=1,
        )
        col_a, col_b = st.columns([1, 1])

        # Prepare datasheet text (concatenate chunks with limit)
        def build_datasheet_text(source: str, max_chars: int = 6000) -> str:
            chunks = [r.get("text", "") for r in resources if r.get("source") == source]
            text = "\n\n".join(chunks)
            return text[:max_chars]

        with col_a:
            preview = st.checkbox("Show datasheet text preview", value=False)
        with col_b:
            gen_btn = st.button("Generate Explanation from Datasheet")

        if preview:
            st.text_area("Datasheet preview (truncated)", build_datasheet_text(ds_choice, 2000), height=200)

        if gen_btn and ds_choice:
            # Build system prompt and create chat if needed
            sys_prompt = build_system_prompt(region, target_margin)
            ensure_chat(sys_prompt)

            ds_text = build_datasheet_text(ds_choice)
            task = (
                "Explain the product based on the following datasheet in English. "
                "Include: summary, key specifications, use cases, pros/cons, and compatibility/ecosystem if mentioned. "
                "If pricing signals exist, provide a rough price using currency {currency} and target margin {margin}%. "
                "Avoid hallucinations; if the datasheet lacks info, say so."
            ).format(currency=region, margin=target_margin)

            style_hint = {
                "Short summary": "Use 5-7 concise bullets.",
                "Detailed explanation": "Provide a thorough explanation with subheadings.",
                "Marketing-friendly (sales pitch)": "Use a persuasive but factual tone.",
            }[ds_style]

            composed = (
                f"{sys_prompt}\n\n"
                f"Task: {task}\n\n"
                f"Source: {ds_choice}\n\n"
                f"Datasheet:\n{ds_text}\n\n"
                f"Style: {style_hint}\n\n"
                f"Assistant:"
            )

            # Log user's intent to the chat history
            user_msg = f"Explain product from datasheet: {ds_choice}"
            st.session_state.messages.append({"role": "user", "content": user_msg})
            with st.chat_message("user"):
                st.markdown(user_msg)

            try:
                response = st.session_state.chat.send_message(composed)
                answer = response.text if hasattr(response, "text") else str(response)
            except Exception as e:
                answer = f"Error contacting model: {e}"

            with st.chat_message("assistant"):
                st.markdown(answer)
            st.session_state.messages.append({"role": "assistant", "content": answer})

# -----------------------------
# Past Messages
# -----------------------------
for msg in st.session_state.messages:
    with st.chat_message(msg["role"]):
        st.markdown(msg["content"])


# -----------------------------
# Chat Input Handling
# -----------------------------
user_input = st.chat_input("Describe the customer need or ask a question...")
if qp_chosen and not user_input:
    user_input = qp_chosen

if user_input:
    # Build system prompt and retrieval context
    sys_prompt = build_system_prompt(region, target_margin)
    ensure_chat(sys_prompt)

    context_str, ranked = retrieve_context(user_input, max_recos, allowed_categories=focus_area)
    extra_snippets = retrieve_resource_snippets(user_input, k=4)

    # Show user's message
    st.session_state.messages.append({"role": "user", "content": user_input})
    with st.chat_message("user"):
        st.markdown(user_input)

    # Display retrieved context as expandable sidebar info (optional)
    with st.expander("Context from catalog + uploaded resources", expanded=False):
        if not context_str:
            st.write("No catalog data available. Update data/products.json.")
        else:
            st.code(context_str)
        if extra_snippets:
            st.write("Top resource snippets:")
            for sn in extra_snippets:
                st.markdown(f"- {sn.get('source')} [part {sn.get('chunk')}]\n\n> {sn.get('text')[:400]}...")

    # Compose final prompt with context and pricing hints
    pricing_hints = []
    for p in ranked:
        base = p.get("base_price")
        sell = compute_sell_price(base, target_margin)
        pricing_hints.append(f"{p.get('name')} base {region} {base} -> sell ~ {region} {sell}")

    composed = (
        f"{sys_prompt}\n\n"
        f"Context (top products)\n{context_str}\n\n"
        f"Resource snippets (uploaded docs)\n" + "\n".join([f"- {sn.get('source')}[{sn.get('chunk')}]: {sn.get('text')[:500]}" for sn in extra_snippets]) + "\n\n"
        f"Pricing hints: {', '.join(pricing_hints)}\n\n"
        f"User: {user_input}\nAssistant:"
    )

    # Query model
    try:
        response = st.session_state.chat.send_message(composed)
        answer = response.text if hasattr(response, "text") else str(response)
    except Exception as e:
        answer = f"Error contacting model: {e}"

    # Show assistant message
    with st.chat_message("assistant"):
        st.markdown(answer)
    st.session_state.messages.append({"role": "assistant", "content": answer})


# -----------------------------
# Footer info
# -----------------------------
st.markdown("---")
st.caption(
    "Data source: sample catalog in `data/products.json`. Update with your products, prices, and tags."
)
