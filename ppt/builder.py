from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
import io

def build_pptx(slides, topic, theme):
    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)

    # keep ALL helper functions + logic exactly same

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()