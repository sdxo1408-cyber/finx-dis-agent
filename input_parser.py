import json
from openai import OpenAI
from config import OPENROUTER_API_KEY, OPENROUTER_BASE_URL, MODEL

client = OpenAI(
    api_key=OPENROUTER_API_KEY,
    base_url=OPENROUTER_BASE_URL
)

SYSTEM_PROMPT = """
You are a data extraction assistant for a raw chicken, fish and mutton business
called Dili Darbar Fresh.

The user will give you daily business data in free-form text.
Extract all values and return ONLY a valid JSON object — no explanation,
no markdown, no extra text.

The JSON must follow this exact structure:
{
  "date": "DD-Mon-YYYY",
  "chicken": {
    "opening_pcs": 0,
    "opening_avg_wt": 0.0,
    "opening_rate": 0,
    "restock_pcs": 0,
    "restock_avg_wt": 0.0,
    "restock_rate": 0,
    "closing_whole_pcs": 0,
    "closing_whole_avg_wt": 0.0,
    "closing_boneless_kg": 0.0,
    "closing_bones_paws_kg": 0.0,
    "closing_wings_kg": 0.0,
    "closing_broiler_kg": 0.0,
    "extra_cuts": [
      {"label": "Cut Name", "closing_kg": 0.0}
    ]
  },
  "fish": {
    "procured_kg": 0.0,
    "rate": 0,
    "closing_kg": 0.0
  },
  "mutton": {
    "procured_kg": 0.0,
    "rate": 0,
    "closing_kg": 0.0
  },
  "revenue": {
    "cash": 0,
    "delivery": 0,
    "upi": 0
  },
  "expenses": [
    {"label": "expense name", "amount": 0, "is_due_payment": false}
  ]
}

Rules:
- If a value is not mentioned, default it to 0
- is_due_payment is true only for supplier due payments
- Date should be today's date if not mentioned
- extra_cuts must ALWAYS be present as an array — use [] if no extra cuts
- Put any chicken cut that is NOT one of these five into extra_cuts:
    Whole Live Birds, Boneless Chicken, Bones & Paws, Wings, Full Broiler — Butchered Skinless
  Examples of extra cuts: Drumsticks, Liver, Gizzard, Keema, Lollipop, etc.
- For extra_cuts, only capture closing_kg — do NOT invent a rate
- Return ONLY the JSON, nothing else
"""

def parse_input(user_text):
    response = client.chat.completions.create(
        model=MODEL,
        messages=[
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user",   "content": user_text}
        ]
    )
    raw = response.choices[0].message.content.strip()
    data = json.loads(raw)

    # Guarantee extra_cuts key always exists
    if "extra_cuts" not in data.get("chicken", {}):
        data["chicken"]["extra_cuts"] = []

    return data
