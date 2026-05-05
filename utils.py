# utils.py
import os
from dotenv import load_dotenv

# Load the .env file
load_dotenv()

def get_api_key():
    """
    Fetches OpenAI API key from environment.
    Never hardcode API keys in your code — always use .env
    """
    api_key = os.getenv("OPENAI_API_KEY")
    if not api_key:
        raise ValueError("❌ OPENAI_API_KEY not found. Check your .env file.")
    return api_key


def clean_text(text: str) -> str:
    """
    Cleans raw input text by removing extra whitespace and blank lines.
    """
    lines = text.strip().split("\n")
    cleaned = [line.strip() for line in lines if line.strip()]
    return "\n".join(cleaned)