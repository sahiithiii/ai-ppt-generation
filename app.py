import streamlit as st
from groq import Groq
import json
import io
import re
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

st.set_page_config(page_title="AI PPT Generator", page_icon="🎯", layout="wide")

# ── Palette & theme ──────────────────────────────────────────────────────────
THEMES = {
    "Midnight Blue": {
        "bg": RGBColor(0x0F, 0x17, 0x2A),
        "accent": RGBColor(0x38, 0xBD, 0xF8),
        "title_text": RGBColor(0xFF, 0xFF, 0xFF),
        "body_text": RGBColor(0xCB, 0xD5, 0xE1),
        "slide_bg": RGBColor(0x1E, 0x29, 0x3B),
        "card": RGBColor(0x0F, 0x17, 0x2A),
        "subtitle": RGBColor(0x94, 0xA3, 0xB8),
    },
    "Forest Green": {
        "bg": RGBColor(0x06, 0x2B, 0x1A),
        "accent": RGBColor(0x34, 0xD3, 0x99),
        "title_text": RGBColor(0xFF, 0xFF, 0xFF),
        "body_text": RGBColor(0xBB, 0xF7, 0xD0),
        "slide_bg": RGBColor(0x06, 0x4E, 0x35),
        "card": RGBColor(0x02, 0x2C, 0x22),
        "subtitle": RGBColor(0x6E, 0xE7, 0xB7),
    },
    "Crimson Executive": {
        "bg": RGBColor(0x1A, 0x02, 0x02),
        "accent": RGBColor(0xEF, 0x44, 0x44),
        "title_text": RGBColor(0xFF, 0xFF, 0xFF),
        "body_text": RGBColor(0xFC, 0xE7, 0xE7),
        "slide_bg": RGBColor(0x27, 0x07, 0x07),
        "card": RGBColor(0x1A, 0x02, 0x02),
        "subtitle": RGBColor(0xFC, 0xA5, 0xA5),
    },
    "Slate Professional": {
        "bg": RGBColor(0xF8, 0xFA, 0xFC),
        "accent": RGBColor(0x6B, 0x21, 0xA8),
        "title_text": RGBColor(0x0F, 0x17, 0x2A),
        "body_text": RGBColor(0x33, 0x41, 0x55),
        "slide_bg": RGBColor(0xFF, 0xFF, 0xFF),
        "card": RGBColor(0xF1, 0xF5, 0xF9),
        "subtitle": RGBColor(0x64, 0x74, 0x8B),
    },
    "Amber Energy": {
        "bg": RGBColor(0x1C, 0x10, 0x07),
        "accent": RGBColor(0xF5, 0x9E, 0x0B),
        "title_text": RGBColor(0xFF, 0xFF, 0xFF),
        "body_text": RGBColor(0xFE, 0xF3, 0xC7),
        "slide_bg": RGBColor(0x27, 0x18, 0x06),
        "card": RGBColor(0x1C, 0x10, 0x07),
        "subtitle": RGBColor(0xFD, 0xD8, 0x35),
    },
}

SLIDE_COUNTS = [5, 7, 10, 12, 15]
TONES = ["Professional", "Academic", "Startup / Bold", "Educational", "Minimal"]
AUDIENCES = ["General", "Technical", "Executives", "Students", "Investors"]

QUICK_TOPICS = [
    "Artificial Intelligence in Healthcare",
    "Climate Change Solutions",
    "Quantum Computing Basics",
    "Startup Pitch Deck",
    "Blockchain & Web3",
    "Digital Marketing Strategy",
    "Cybersecurity Best Practices",
    "Space Exploration 2030",
]

# ── CSS ───────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600&display=swap');

html, body, [class*="css"] { font-family: 'Inter', sans-serif; }

.stApp { background: #0b1120; }

section[data-testid="stSidebar"] {
    background: #111827 !important;
    border-right: 1px solid #1f2937;
}
section[data-testid="stSidebar"] * { color: #e5e7eb !important; }
section[data-testid="stSidebar"] .stSelectbox label,
section[data-testid="stSidebar"] .stSlider label { color: #9ca3af !important; font-size: 12px !important; }

.block-container { padding: 2rem 2.5rem; }

h1, h2, h3 { color: #f9fafb !important; }

.hero-title {
    font-size: 2.2rem; font-weight: 700;
    background: linear-gradient(90deg, #38bdf8, #818cf8);
    -webkit-background-clip: text; -webkit-text-fill-color: transparent;
    margin-bottom: 0.25rem;
}
.hero-sub { color: #94a3b8; font-size: 1rem; margin-bottom: 1.5rem; }

.topic-chip {
    display: inline-block;
    padding: 5px 14px;
    border-radius: 20px;
    border: 1px solid #334155;
    color: #94a3b8;
    font-size: 13px;
    margin: 4px;
    cursor: pointer;
    background: #1e293b;
    transition: all 0.15s;
}
.topic-chip:hover { border-color: #38bdf8; color: #38bdf8; }

.slide-preview-card {
    background: #1e293b;
    border: 1px solid #334155;
    border-radius: 12px;
    padding: 1.1rem 1.3rem;
    margin-bottom: 10px;
}
.slide-num {
    font-size: 10px; letter-spacing: 0.08em; text-transform: uppercase;
    color: #64748b; margin-bottom: 4px;
}
.slide-title-preview {
    font-size: 15px; font-weight: 600; color: #f1f5f9; margin-bottom: 8px;
}
.slide-bullet {
    font-size: 13px; color: #94a3b8; padding: 2px 0 2px 16px;
    position: relative; line-height: 1.6;
}
.slide-type {
    display: inline-block; font-size: 11px; padding: 2px 8px; border-radius: 20px;
    margin-left: 8px; vertical-align: middle;
}
.type-title  { background: #1e3a5f; color: #38bdf8; }
.type-content { background: #1f2937; color: #9ca3af; }
.type-closing { background: #052e16; color: #34d399; }

.dl-box {
    background: linear-gradient(135deg, #1e3a5f 0%, #1e1b4b 100%);
    border: 1px solid #334155; border-radius: 12px;
    padding: 1.2rem 1.5rem; margin-top: 1rem;
    display: flex; align-items: center; justify-content: space-between;
}

div[data-testid="stTextInput"] input {
    background: #1e293b !important;
    border: 1px solid #334155 !important;
    color: #f1f5f9 !important;
    border-radius: 10px !important;
    font-size: 15px !important;
    padding: 12px 16px !important;
}
div[data-testid="stTextInput"] input:focus { border-color: #38bdf8 !important; }

.stButton > button {
    background: linear-gradient(135deg, #0ea5e9, #6366f1) !important;
    color: white !important; border: none !important;
    border-radius: 10px !important; font-weight: 600 !important;
    font-size: 15px !important; padding: 0.6rem 2rem !important;
    width: 100%;
}
.stButton > button:hover { opacity: 0.9 !important; }
.stButton > button:disabled { opacity: 0.5 !important; }

.stDownloadButton > button {
    background: linear-gradient(135deg, #0ea5e9, #6366f1) !important;
    color: white !important; border: none !important;
    border-radius: 10px !important; font-weight: 600 !important;
    width: 100% !important; padding: 0.65rem !important;
}

.stSelectbox > div > div, .stSlider { color: #e5e7eb; }
div[data-baseweb="select"] > div { background: #1e293b !important; border-color: #334155 !important; color: #f1f5f9 !important; }
</style>
""", unsafe_allow_html=True)


# ── AI outline generation ─────────────────────────────────────────────────────
GROQ_MODELS = {
    "llama-3.3-70b": "llama-3.3-70b-versatile",
    "llama-3.1-8b":  "llama-3.1-8b-instant",
    "mixtral-8x7b":  "mixtral-8x7b-32768",
    "gemma2-9b":     "gemma2-9b-it",
}

def generate_outline(topic: str, n_slides: int, tone: str, audience: str, model_key: str, api_key: str) -> list[dict]:
    client = Groq(api_key=api_key)

    system = """You are a professional presentation designer. Generate a slide outline as JSON.
Return ONLY a JSON array, no markdown, no explanation.
Each slide object has:
  "type": "title" | "content" | "closing"
  "title": string
  "bullets": list of 3-5 concise bullet strings (empty list for title/closing)
  "speaker_note": one sentence tip for the presenter"""

    user = f"""Create a {n_slides}-slide presentation outline on: "{topic}"
Tone: {tone}
Audience: {audience}
Slide 1 must be type "title", last slide type "closing".
Middle slides type "content". Return valid JSON array only."""

    resp = client.chat.completions.create(
        model=GROQ_MODELS[model_key],
        max_tokens=2000,
        messages=[
            {"role": "system", "content": system},
            {"role": "user",   "content": user},
        ],
    )
    raw = resp.choices[0].message.content.strip()
    raw = re.sub(r"^```(?:json)?", "", raw).rstrip("` \n")
    return json.loads(raw)


# ── PPTX builder ──────────────────────────────────────────────────────────────
def build_pptx(slides: list[dict], topic: str, theme: dict) -> bytes:
    prs = Presentation()
    prs.slide_width  = Inches(13.33)
    prs.slide_height = Inches(7.5)

    blank_layout = prs.slide_layouts[6]  # completely blank

    def add_bg(slide, color):
        bg = slide.background
        fill = bg.fill
        fill.solid()
        fill.fore_color.rgb = color

    def txt(slide, text, x, y, w, h, size, bold=False, color=None, align=PP_ALIGN.LEFT, italic=False):
        txb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf  = txb.text_frame
        tf.word_wrap = True
        p   = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.size  = Pt(size)
        run.font.bold  = bold
        run.font.italic = italic
        if color:
            run.font.color.rgb = color

    def accent_bar(slide, x, y, w, h, color):
        from pptx.util import Inches
        shape = slide.shapes.add_shape(1, Inches(x), Inches(y), Inches(w), Inches(h))
        shape.fill.solid()
        shape.fill.fore_color.rgb = color
        shape.line.fill.background()

    for i, s in enumerate(slides):
        slide = prs.slides.add_slide(blank_layout)

        if s["type"] == "title":
            add_bg(slide, theme["bg"])
            # accent left bar
            accent_bar(slide, 0, 0, 0.06, 7.5, theme["accent"])
            # large topic
            txt(slide, topic.upper(), 0.5, 1.8, 9, 0.5, 13,
                bold=True, color=theme["accent"], align=PP_ALIGN.LEFT)
            # main title
            txt(slide, s["title"], 0.5, 2.35, 10, 1.8, 44,
                bold=True, color=theme["title_text"], align=PP_ALIGN.LEFT)
            # subtitle note
            if s.get("speaker_note"):
                txt(slide, s["speaker_note"], 0.5, 4.3, 9, 0.6, 16,
                    color=theme["subtitle"], italic=True)
            # slide number
            txt(slide, f"01 / {len(slides):02d}", 11.5, 6.8, 2, 0.4, 11,
                color=theme["subtitle"], align=PP_ALIGN.RIGHT)

        elif s["type"] == "closing":
            add_bg(slide, theme["bg"])
            accent_bar(slide, 0, 0, 0.06, 7.5, theme["accent"])
            txt(slide, "THANK YOU", 0.5, 2.0, 10, 0.5, 14,
                bold=True, color=theme["accent"])
            txt(slide, s["title"], 0.5, 2.6, 10, 1.4, 38,
                bold=True, color=theme["title_text"])
            if s.get("speaker_note"):
                txt(slide, s["speaker_note"], 0.5, 4.2, 9, 0.5, 15,
                    color=theme["subtitle"], italic=True)
            txt(slide, f"{len(slides):02d} / {len(slides):02d}", 11.5, 6.8, 2, 0.4, 11,
                color=theme["subtitle"], align=PP_ALIGN.RIGHT)

        else:  # content
            add_bg(slide, theme["slide_bg"])
            # header band
            accent_bar(slide, 0, 0, 13.33, 1.15, theme["card"])
            accent_bar(slide, 0, 1.15, 13.33, 0.04, theme["accent"])
            # slide title
            txt(slide, s["title"], 0.45, 0.2, 11, 0.85, 26,
                bold=True, color=theme["title_text"])
            # bullets
            by = 1.45
            for bullet in s.get("bullets", []):
                # dot
                dot = slide.shapes.add_shape(
                    9,  # oval
                    Inches(0.45), Inches(by + 0.08), Inches(0.12), Inches(0.12)
                )
                dot.fill.solid()
                dot.fill.fore_color.rgb = theme["accent"]
                dot.line.fill.background()
                txt(slide, bullet, 0.7, by, 11.8, 0.55, 16, color=theme["body_text"])
                by += 0.72
            # speaker note footer
            if s.get("speaker_note"):
                accent_bar(slide, 0, 6.9, 13.33, 0.6, theme["card"])
                txt(slide, f"💡  {s['speaker_note']}", 0.45, 6.95, 12, 0.45, 11,
                    color=theme["subtitle"], italic=True)
            # slide number
            txt(slide, f"{i+1:02d} / {len(slides):02d}", 11.8, 0.38, 1.3, 0.38, 11,
                color=theme["subtitle"], align=PP_ALIGN.RIGHT)

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


# ── UI ────────────────────────────────────────────────────────────────────────
st.markdown('<div class="hero-title">✦ AI Presentation Generator</div>', unsafe_allow_html=True)
st.markdown('<div class="hero-sub">Generate beautiful, structured slide decks for any topic in seconds.</div>', unsafe_allow_html=True)

# Quick-topic chips
chips_html = "".join(
    f'<span class="topic-chip" onclick="void(0)">{t}</span>' for t in QUICK_TOPICS
)
st.markdown(chips_html, unsafe_allow_html=True)
st.markdown("<br>", unsafe_allow_html=True)

# ── Sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("### ⚙️ Deck Settings")
    st.divider()
    groq_api_key = st.text_input(
        "🔑 Groq API Key",
        type="password",
        placeholder="gsk_...",
        help="Get your free key at console.groq.com",
    )
    st.divider()
    n_slides   = st.select_slider("Number of slides", options=SLIDE_COUNTS, value=7)
    tone       = st.selectbox("Tone", TONES)
    audience   = st.selectbox("Target audience", AUDIENCES)
    theme_name = st.selectbox("Theme", list(THEMES.keys()))
    st.divider()
    st.markdown("**🤖 Groq Model**")
    model_key  = st.selectbox("Model", list(GROQ_MODELS.keys()), index=0)
    st.caption(f"`{GROQ_MODELS[model_key]}`")
    st.divider()
    st.markdown("**Output:** .pptx (editable)")

# ── Main input ────────────────────────────────────────────────────────────────
col_input, col_btn = st.columns([5, 1.2])
with col_input:
    topic = st.text_input(
        label="",
        placeholder="Enter your topic — e.g. 'Deep Learning Fundamentals'",
        label_visibility="collapsed",
    )
with col_btn:
    st.markdown("<div style='height:4px'></div>", unsafe_allow_html=True)
    gen = st.button("Generate ✦", disabled=not (topic.strip() and groq_api_key.strip()))

if not groq_api_key.strip():
    st.info("👈 Enter your Groq API key in the sidebar to get started. Get one free at [console.groq.com](https://console.groq.com)", icon="🔑")

# ── Generate ──────────────────────────────────────────────────────────────────
if gen and topic.strip():
    with st.spinner(f"✦  Generating outline with Groq ({model_key})..."):
        try:
            slides = generate_outline(topic.strip(), n_slides, tone, audience, model_key, groq_api_key.strip())
            st.session_state["slides"] = slides
            st.session_state["topic"]  = topic.strip()
        except Exception as e:
            st.error(f"Generation failed: {e}")

# ── Preview + Download ────────────────────────────────────────────────────────
if "slides" in st.session_state:
    slides = st.session_state["slides"]
    topic_ = st.session_state["topic"]
    theme  = THEMES[theme_name]

    st.markdown(f"### 🗂️ Slide Preview — *{topic_}*")
    st.caption(f"{len(slides)} slides · {tone} · {audience}")

    col_prev, col_dl = st.columns([3, 1])

    with col_prev:
        for i, s in enumerate(slides):
            badge_cls = {"title": "type-title", "content": "type-content", "closing": "type-closing"}.get(s["type"], "type-content")
            bullets_html = "".join(
                f'<div class="slide-bullet">· {b}</div>' for b in s.get("bullets", [])
            )
            st.markdown(f"""
<div class="slide-preview-card">
  <div class="slide-num">SLIDE {i+1:02d} <span class="slide-type {badge_cls}">{s['type'].upper()}</span></div>
  <div class="slide-title-preview">{s['title']}</div>
  {bullets_html}
</div>""", unsafe_allow_html=True)

    with col_dl:
        st.markdown("<div style='height:24px'></div>", unsafe_allow_html=True)
        st.markdown("**Export**")

        with st.spinner("Building .pptx..."):
            pptx_bytes = build_pptx(slides, topic_, theme)

        fname = topic_.replace(" ", "_")[:40] + ".pptx"
        st.download_button(
            label="⬇ Download .pptx",
            data=pptx_bytes,
            file_name=fname,
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        )

        st.markdown("---")
        st.markdown(f"**Slides:** {len(slides)}")
        st.markdown(f"**Theme:** {theme_name}")
        st.markdown(f"**Model:** {model_key}")
        st.markdown(f"**Audience:** {audience}")

        if st.button("🔄 Regenerate"):
            del st.session_state["slides"]
            st.rerun()