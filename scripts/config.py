"""
설정 관리 모듈
.env 파일에서 API 키와 파일 경로를 로드
"""
import os
from pathlib import Path

try:
    from dotenv import load_dotenv
    env_path = Path(__file__).resolve().parent.parent / ".env"
    load_dotenv(env_path)
except ImportError:
    pass

# === Naver Datalab API ===
NAVER_CLIENT_ID = os.getenv("NAVER_CLIENT_ID", "")
NAVER_CLIENT_SECRET = os.getenv("NAVER_CLIENT_SECRET", "")

# === Gemini API ===
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "")
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-2.5-flash")
GEMINI_URL = f"https://generativelanguage.googleapis.com/v1beta/models/{GEMINI_MODEL}:generateContent?key={GEMINI_API_KEY}"

# === File Paths ===
PRODUCT_FILE = os.getenv("PRODUCT_FILE", "")
PRODUCT_SHEET = os.getenv("PRODUCT_SHEET", "25%폐쇄몰")
HISTORY_FILE = os.getenv("HISTORY_FILE", "")
OUTPUT_BASE_DIR = os.getenv("OUTPUT_BASE_DIR", "")

# === Data directory ===
DATA_DIR = Path(__file__).resolve().parent.parent / "data"
