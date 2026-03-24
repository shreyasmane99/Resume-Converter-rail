import os
import sys
from dotenv import load_dotenv

load_dotenv(os.path.join(os.path.dirname(os.path.dirname(__file__)), ".env"))

OPENAI_API_KEY = os.getenv("OPENAI_API_KEY", "")
SLACK_WEBHOOK_URL = os.getenv("SLACK_WEBHOOK_URL", "")

PROJECT_ROOT = os.path.dirname(os.path.dirname(__file__))
INPUT_DIR = os.path.join(PROJECT_ROOT, "input")
OUTPUT_DIR = os.path.join(PROJECT_ROOT, "output")
LEDGER_PATH = os.path.join(PROJECT_ROOT, "config", "ledger.json")
LOGO_PATH = os.path.join(PROJECT_ROOT, "config", "elliot_logo.png")

os.makedirs(INPUT_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)


def validate():
    errors = []
    if not OPENAI_API_KEY or OPENAI_API_KEY.startswith("paste_"):
        errors.append("OPENAI_API_KEY is missing in .env")
    if errors:
        print("\n✖ Configuration errors:")
        for e in errors:
            print(f"  - {e}")
        sys.exit(1)
    if not SLACK_WEBHOOK_URL:
        print("  ⚠ SLACK_WEBHOOK_URL not set — Slack notifications disabled")
