from groq import Groq
import json, re
from config import GROQ_MODELS

def generate_outline(topic, n_slides, tone, audience, model_key, api_key):
    client = Groq(api_key=api_key)

    system = """You are a professional presentation designer...
    (keep same prompt)"""

    user = f"""Create a {n_slides}-slide presentation outline on: "{topic}"..."""

    resp = client.chat.completions.create(
        model=GROQ_MODELS[model_key],
        max_tokens=2000,
        messages=[
            {"role": "system", "content": system},
            {"role": "user", "content": user},
        ],
    )

    raw = resp.choices[0].message.content.strip()
    raw = re.sub(r"^```(?:json)?", "", raw).rstrip("` \n")

    return json.loads(raw)