from pptx.dml.color import RGBColor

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
    # keep rest same...
}

SLIDE_COUNTS = [5, 7, 10, 12, 15]
TONES = ["Professional", "Academic", "Startup / Bold", "Educational", "Minimal"]
AUDIENCES = ["General", "Technical", "Executives", "Students", "Investors"]

GROQ_MODELS = {
    "llama-3.3-70b": "llama-3.3-70b-versatile",
    "llama-3.1-8b":  "llama-3.1-8b-instant",
    "mixtral-8x7b":  "mixtral-8x7b-32768",
    "gemma2-9b":     "gemma2-9b-it",
}