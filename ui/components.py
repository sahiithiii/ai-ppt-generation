import streamlit as st

def render_slide_preview(slides):
    for i, s in enumerate(slides):
        badge_cls = {
            "title": "type-title",
            "content": "type-content",
            "closing": "type-closing"
        }.get(s["type"], "type-content")

        bullets_html = "".join(
            f'<div class="slide-bullet">· {b}</div>'
            for b in s.get("bullets", [])
        )

        st.markdown(f"""
        <div class="slide-preview-card">
          <div class="slide-num">SLIDE {i+1:02d}
            <span class="slide-type {badge_cls}">{s['type'].upper()}</span>
          </div>
          <div class="slide-title-preview">{s['title']}</div>
          {bullets_html}
        </div>
        """, unsafe_allow_html=True)