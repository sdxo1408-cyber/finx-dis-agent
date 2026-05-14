import os
from dotenv import load_dotenv

# Load environment variables from .env file
load_dotenv()

OPENROUTER_API_KEY = os.getenv("OPENROUTER_API_KEY")
if not OPENROUTER_API_KEY:
    raise EnvironmentError(
        "OPENROUTER_API_KEY is not set. "
        "Create a .env file with: OPENROUTER_API_KEY=your-key-here"
    )

OPENROUTER_BASE_URL = "https://openrouter.ai/api/v1"
MODEL               = "anthropic/claude-3-5-haiku"

BASE_DIR          = os.path.dirname(os.path.abspath(__file__))
SHEETS_DIR        = os.path.join(BASE_DIR, "sheets")
CUSTOM_RATES_FILE = os.path.join(BASE_DIR, "custom_rates.json")

os.makedirs(SHEETS_DIR, exist_ok=True)
