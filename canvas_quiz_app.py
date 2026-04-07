import streamlit as st
import re
import io
import requests
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ── Page config ────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Canvas Quiz → Word Doc",
    page_icon="📋",
    layout="centered",
)

# ── Custom CSS ─────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Serif+Display&family=DM+Sans:wght@300;400;500;600&display=swap');

html, body, [class*="css"] {
    font-family: 'DM Sans', sans-serif;
}

.main {
    background-color: #F7F6F2;
}

h1, h2, h3 {
    font-family: 'DM Serif Display', serif;
    letter-spacing: -0.5px;
}

/* Title block */
.title-block {
    background: linear-gradient(135deg, #1a3a5c 0%, #2d6a9f 100%);
    border-radius: 16px;
    padding: 2.5rem 2rem 2rem 2rem;
    margin-bottom: 2rem;
    color: white;
}

.title-block h1 {
    color: white;
    font-size: 2.2rem;
    margin: 0 0 0.4rem 0;
}

.title-block p {
    color: rgba(255,255,255,0.8);
    font-size: 1rem;
    margin: 0;
    font-weight: 300;
}

/* Step cards */
.step-card {
    background: white;
    border-radius: 12px;
    padding: 1.4rem 1.6rem;
    margin-bottom: 1rem;
    border-left: 4px solid #2d6a9f;
    box-shadow: 0 1px 4px rgba(0,0,0,0.07);
}

.step-card h4 {
    font-family: 'DM Serif Display', serif;
    color: #1a3a5c;
    margin: 0 0 0.6rem 0;
    font-size: 1.1rem;
}

.step-card p, .step-card li {
    color: #444;
    font-size: 0.93rem;
    line-height: 1.6;
    margin: 0;
}

.step-card code {
    background: #eef3f8;
    padding: 1px 5px;
    border-radius: 4px;
    font-family: 'Courier New', monospace;
    font-size: 0.88em;
    color: #1a3a5c;
}

.step-card ol, .step-card ul {
    margin: 0.4rem 0 0 0;
    padding-left: 1.4rem;
}

/* Status pill */
.status-ok {
    display: inline-block;
    background: #e8f5e9;
    color: #2e7d32;
    border-radius: 20px;
    padding: 3px 12px;
    font-size: 0.82rem;
    font-weight: 600;
}

.status-warn {
    display: inline-block;
    background: #fff8e1;
    color: #f57f17;
    border-radius: 20px;
    padding: 3px 12px;
    font-size: 0.82rem;
    font-weight: 600;
}

/* Section divider */
.section-label {
    font-size: 0.72rem;
    font-weight: 600;
    letter-spacing: 1.5px;
    text-transform: uppercase;
    color: #2d6a9f;
    margin: 1.8rem 0 0.6rem 0;
}

/* Override Streamlit button */
div.stButton > button {
    background: linear-gradient(135deg, #1a3a5c, #2d6a9f) !important;
    color: white !important;
    border: none !important;
    border-radius: 10px !important;
    padding: 0.7rem 2.2rem !important;
    font-family: 'DM Sans', sans-serif !important;
    font-weight: 600 !important;
    font-size: 1rem !important;
    letter-spacing: 0.3px !important;
    width: 100% !important;
    transition: opacity 0.2s !important;
}

div.stButton > button:hover {
    opacity: 0.88 !important;
}

/* Upload box tweak */
[data-testid="stFileUploader"] {
    border-radius: 10px;
}

/* Input fields */
[data-testid="stTextInput"] input {
    border-radius: 8px !important;
    font-family: 'DM Sans', sans-serif !important;
}

/* Expander */
[data-testid="stExpander"] {
    border-radius: 10px !important;
    border: 1px solid #dde5f0 !important;
}

.footer {
    text-align: center;
    font-size: 0.8rem;
    color: #999;
    margin-top: 3rem;
    padding-top: 1.5rem;
    border-top: 1px solid #e0e0e0;
}
</style>
""", unsafe_allow_html=True)


# ── Helper functions ───────────────────────────────────────────────────────────

def parse_questions(html_content: str) -> list:
    """Parse Canvas quiz HTML and return list of question dicts."""
    soup = BeautifulSoup(html_content, "lxml")
    questions = []

    for q_div in soup.select(".display_question"):
        name_el = q_div.select_one(".question_name")
        q_num   = name_el.get_text(strip=True) if name_el else "Question"

        pts_el = q_div.select_one(".question_points")
        q_pts  = pts_el.get_text(strip=True) if pts_el else ""

        text_div = q_div.select_one(".question_text.user_content")
        q_text   = ""
        img_urls = []

        if text_div:
            for img in text_div.find_all("img"):
                src = img.get("src", "")
                if src and "ally-icon" not in src:
                    if src.startswith("/"):
                        src = "https://rccd.instructure.com" + src
                    img_urls.append(src)
            for img in text_div.find_all("img"):
                img.decompose()
            q_text = text_div.get_text(separator=" ", strip=True)
            q_text = re.sub(r"\s+", " ", q_text).strip()

        answers = []
        for ans_div in q_div.select(".answer_label"):
            ans_text = ans_div.get_text(strip=True)
            if ans_text:
                answers.append(ans_text)

        questions.append({
            "number":  q_num,
            "points":  q_pts,
            "text":    q_text,
            "images":  img_urls,
            "answers": answers,
        })

    return questions


def download_images(img_urls: list, cookie: str) -> dict:
    """Download images from Canvas using session cookie. Returns {url: bytes}."""
    cache   = {}
    if not img_urls:
        return cache

    session = requests.Session()
    session.cookies.set("canvas_session", cookie.strip(), domain="rccd.instructure.com")
    session.headers.update({
        "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                       "AppleWebKit/537.36 Chrome/120 Safari/537.36")
    })

    for url in img_urls:
        try:
            resp = session.get(url, timeout=15)
            ct   = resp.headers.get("content-type", "")
            if resp.status_code == 200 and ct.startswith("image"):
                cache[url] = resp.content
        except Exception:
            pass

    return cache


def add_hr(paragraph, color="1a3a5c", size=4):
    """Add a bottom border (horizontal rule) to a paragraph."""
    pPr  = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bot  = OxmlElement("w:bottom")
    bot.set(qn("w:val"),   "single")
    bot.set(qn("w:sz"),    str(size))
    bot.set(qn("w:space"), "1")
    bot.set(qn("w:color"), color)
    pBdr.append(bot)
    pPr.append(pBdr)


def build_docx(questions: list, image_cache: dict, quiz_title: str = "Exam 1") -> bytes:
    """Build a Word document and return it as bytes."""
    doc = Document()

    # Page setup – US Letter, 1" margins
    sec = doc.sections[0]
    sec.page_width    = int(8.5 * 914400)
    sec.page_height   = int(11  * 914400)
    for attr in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, attr, int(1 * 914400))

    # Default font
    doc.styles["Normal"].font.name = "Arial"
    doc.styles["Normal"].font.size = Pt(11)

    # Title
    tp = doc.add_paragraph()
    tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tr = tp.add_run(quiz_title)
    tr.bold = True
    tr.font.size = Pt(18)
    tr.font.color.rgb = RGBColor(0x1A, 0x3A, 0x5C)

    sp = doc.add_paragraph()
    sp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sr = sp.add_run(f"Total Questions: {len(questions)}")
    sr.font.size = Pt(10)
    sr.font.color.rgb = RGBColor(0x70, 0x70, 0x70)

    doc.add_paragraph()

    LETTERS = ["A", "B", "C", "D", "E", "F"]

    for q in questions:
        # Header
        hdr = doc.add_paragraph()
        hdr.paragraph_format.space_before = Pt(14)
        hdr.paragraph_format.space_after  = Pt(3)
        r1 = hdr.add_run(f"{q['number']}  ")
        r1.bold = True
        r1.font.size = Pt(12)
        r1.font.color.rgb = RGBColor(0x1A, 0x3A, 0x5C)
        if q["points"]:
            r2 = hdr.add_run(f"({q['points']} pts)")
            r2.font.size = Pt(9)
            r2.font.color.rgb = RGBColor(0x88, 0x88, 0x88)
        add_hr(hdr)

        # Images
        for url in q["images"]:
            img_bytes = image_cache.get(url)
            if img_bytes:
                try:
                    ip = doc.add_paragraph()
                    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    ip.add_run().add_picture(io.BytesIO(img_bytes), width=Inches(5.0))
                except Exception as e:
                    doc.add_paragraph().add_run(f"[Image error: {e}]").italic = True
            else:
                np_ = doc.add_paragraph()
                nr  = np_.add_run(f"[Image not available — paste URL into browser: {url}]")
                nr.italic = True
                nr.font.size = Pt(9)
                nr.font.color.rgb = RGBColor(0xAA, 0x44, 0x44)

        # Question text
        qp = doc.add_paragraph()
        qp.paragraph_format.space_before = Pt(5)
        qp.paragraph_format.space_after  = Pt(6)
        qp.add_run(q["text"]).font.size  = Pt(11)

        # Answers
        for ci, ans in enumerate(q["answers"]):
            letter = LETTERS[ci] if ci < len(LETTERS) else str(ci + 1)
            ap = doc.add_paragraph()
            ap.paragraph_format.left_indent  = Inches(0.3)
            ap.paragraph_format.space_before = Pt(2)
            ap.paragraph_format.space_after  = Pt(2)
            rl = ap.add_run(f"{letter}.  ")
            rl.bold = True
            rl.font.size = Pt(11)
            rl.font.color.rgb = RGBColor(0x1A, 0x3A, 0x5C)
            ap.add_run(ans).font.size = Pt(11)

        doc.add_paragraph()

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.read()


# ══════════════════════════════════════════════════════════════════════════════
# UI
# ══════════════════════════════════════════════════════════════════════════════

st.markdown("""
<div class="title-block">
  <h1>📋 Canvas Quiz → Word Doc</h1>
  <p>Export any Canvas quiz to a clean, formatted Word document — images included.</p>
</div>
""", unsafe_allow_html=True)

# ── Instructions ───────────────────────────────────────────────────────────────
with st.expander("📖  Setup instructions — read this first", expanded=True):
    st.markdown("""
<div class="step-card">
  <h4>Step 1 — Save the quiz page as an HTML file</h4>
  <ol>
    <li>Open the Canvas quiz in your browser (the <strong>preview / take</strong> page, not the edit page).</li>
    <li>Press <code>Ctrl + S</code> (Windows) or <code>Cmd + S</code> (Mac).</li>
    <li>In the save dialog, change the format to <strong>"Web Page, HTML Only"</strong> (not "Complete").</li>
    <li>Save the file anywhere you can find it — you'll upload it below.</li>
  </ol>
</div>

<div class="step-card">
  <h4>Step 2 — Get your Canvas session cookie (needed to download images)</h4>
  <ol>
    <li>In Chrome: press <code>F12</code> to open DevTools → click the <strong>Application</strong> tab → expand <strong>Cookies</strong> in the left panel → click your Canvas domain (e.g. <code>rccd.instructure.com</code>).</li>
    <li>In Firefox: press <code>F12</code> → click <strong>Storage</strong> tab → expand <strong>Cookies</strong>.</li>
    <li>Find the cookie named <code>canvas_session</code> and copy its <strong>Value</strong> (it's a long string of letters and numbers).</li>
    <li>Paste it in the field below.</li>
  </ol>
  <p style="margin-top:0.6rem; color:#777; font-size:0.88rem;">
    ⚠️ Your cookie is only used to download images from Canvas and is never stored or sent anywhere else.
    If you skip this step, the document will still be generated but images will show as placeholder notes.
  </p>
</div>

<div class="step-card">
  <h4>Step 3 — Generate your document</h4>
  <p>Upload the HTML file, paste your cookie, give the quiz a title, then click <strong>Generate Document</strong>. Your <code>.docx</code> file will download automatically.</p>
</div>
""", unsafe_allow_html=True)

# ── Inputs ─────────────────────────────────────────────────────────────────────
st.markdown('<p class="section-label">Upload</p>', unsafe_allow_html=True)
uploaded_file = st.file_uploader(
    "Quiz HTML file",
    type=["html", "htm"],
    help="Save the Canvas quiz page with Ctrl+S → HTML Only, then upload here.",
    label_visibility="collapsed",
)

st.markdown('<p class="section-label">Canvas Session Cookie</p>', unsafe_allow_html=True)
cookie_val = st.text_input(
    "canvas_session cookie value",
    type="password",
    placeholder="Paste your canvas_session cookie value here (optional — needed for images)",
    label_visibility="collapsed",
)

st.markdown('<p class="section-label">Document Title</p>', unsafe_allow_html=True)
quiz_title = st.text_input(
    "Quiz / Exam title for the Word document",
    value="Exam 1",
    label_visibility="collapsed",
)

# ── Status indicators ──────────────────────────────────────────────────────────
col1, col2 = st.columns(2)
with col1:
    if uploaded_file:
        st.markdown('<span class="status-ok">✓ HTML file uploaded</span>', unsafe_allow_html=True)
    else:
        st.markdown('<span class="status-warn">⬆ Waiting for HTML file</span>', unsafe_allow_html=True)
with col2:
    if cookie_val.strip():
        st.markdown('<span class="status-ok">✓ Cookie provided — images will be downloaded</span>', unsafe_allow_html=True)
    else:
        st.markdown('<span class="status-warn">⚠ No cookie — images will be skipped</span>', unsafe_allow_html=True)

# ── Generate button ────────────────────────────────────────────────────────────
st.markdown("<br>", unsafe_allow_html=True)

if uploaded_file:
    if st.button("⚡  Generate Document"):
        html_bytes = uploaded_file.read()
        try:
            html_str = html_bytes.decode("utf-8")
        except UnicodeDecodeError:
            html_str = html_bytes.decode("latin-1")

        with st.spinner("Parsing quiz questions…"):
            questions = parse_questions(html_str)

        if not questions:
            st.error("No questions found in the HTML. Make sure you saved the correct Canvas quiz page.")
            st.stop()

        st.success(f"Found **{len(questions)} questions**.")

        # Download images
        all_img_urls = list({url for q in questions for url in q["images"]})
        image_cache  = {}

        if all_img_urls:
            if cookie_val.strip():
                with st.spinner(f"Downloading {len(all_img_urls)} images from Canvas…"):
                    image_cache = download_images(all_img_urls, cookie_val)

                ok   = len(image_cache)
                fail = len(all_img_urls) - ok
                if ok:
                    st.success(f"Downloaded **{ok}** image(s) successfully.")
                if fail:
                    st.warning(
                        f"**{fail}** image(s) could not be downloaded. "
                        "Check that your cookie is correct and hasn't expired. "
                        "The document will include placeholder notes for those images."
                    )
            else:
                st.info(
                    f"Skipping {len(all_img_urls)} image(s) — no cookie provided. "
                    "Add a canvas_session cookie above to include images."
                )
        else:
            st.info("No images found in this quiz.")

        # Build docx
        with st.spinner("Building Word document…"):
            docx_bytes = build_docx(questions, image_cache, quiz_title or "Quiz")

        title_slug = re.sub(r"[^a-z0-9]+", "_", (quiz_title or "quiz").lower()).strip("_")
        filename   = f"{title_slug}.docx"

        st.download_button(
            label="⬇️  Download Word Document",
            data=docx_bytes,
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )

        # Preview
        with st.expander("Preview parsed questions"):
            for q in questions:
                img_note = f" — {len(q['images'])} image(s)" if q["images"] else ""
                st.markdown(f"**{q['number']}** ({q['points']} pts){img_note}")
                st.markdown(f"&nbsp;&nbsp;&nbsp;&nbsp;{q['text'][:120]}{'…' if len(q['text'])>120 else ''}")
                for ci, ans in enumerate(q["answers"]):
                    letters = ["A","B","C","D","E","F"]
                    st.markdown(f"&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;{letters[ci] if ci<6 else ci+1}. {ans}")
                st.markdown("---")
else:
    st.button("⚡  Generate Document", disabled=True)

# ── Footer ─────────────────────────────────────────────────────────────────────
st.markdown("""
<div class="footer">
  Canvas Quiz Exporter · No data is stored or transmitted · Images fetched directly from your institution's Canvas server
</div>
""", unsafe_allow_html=True)