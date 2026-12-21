"""Application-wide configuration and path constants."""

from pathlib import Path

from dotenv import load_dotenv
import os

load_dotenv(Path(__file__).resolve().parent.parent / ".env")

BASE_DIR = Path(__file__).resolve().parent.parent  # project root (Data_Validation/)
DATA_DIR = BASE_DIR / "data"
UPLOAD_DIR = DATA_DIR / "uploads"
UPLOAD_CHUNK_DIR = BASE_DIR / ".upload_chunks"
OUTPUT_DIR = DATA_DIR / "outputs"
METADATA_FILE = DATA_DIR / "metadata_store.json"
RULES_STORE_FILE = DATA_DIR / "rules_store.json"

# PostgreSQL connection URL for SAP Rules (loaded from .env)
DATABASE_URL = os.getenv(
    "DATABASE_URL",
    "postgresql://postgres:viru@localhost:5432/dhg",
)

MAX_UPLOAD_BYTES = 200 * 1024 * 1024  # 200 MB

ALLOWED_EXTENSIONS = {".xlsx", ".xls"}

# LLM settings (loaded from .env)
LLM_API_KEY = os.getenv("LLM_API_KEY", "")
LLM_MODEL = os.getenv("LLM_MODEL", "gemini-2.0-flash")

# DeepSeek settings (loaded from .env)
DEEPSEEK_API_KEY = os.getenv("DEEPSEEK_API_KEY", "")
DEEPSEEK_MODEL = os.getenv("DEEPSEEK_MODEL", "deepseek-chat")
DEEPSEEK_BASE_URL = os.getenv("DEEPSEEK_BASE_URL", "https://api.deepseek.com")

# Claude on Amazon Bedrock uses the AWS keys below; app/services/ai.py sets the model and provider order

# Threshold for switching from pandas to pyspark (total rows across all sheets)
PYSPARK_ROW_THRESHOLD = 500_000

# Chunk size for pandas chunked reading
CHUNK_SIZE = 50_000

# Max records returned in JSON response
MAX_JSON_RECORDS = 100

# Pagination defaults
DEFAULT_PAGE_SIZE = 50

# Error recovery max retries
MAX_RETRIES = 3

# AWS settings (loaded from .env)
AWS_ACCESS_KEY_ID = os.getenv("AWS_ACCESS_KEY_ID", "")
AWS_SECRET_ACCESS_KEY = os.getenv("AWS_SECRET_ACCESS_KEY", "")
AWS_REGION = os.getenv("AWS_REGION", "us-east-1")
S3_BUCKET_NAME = os.getenv("S3_BUCKET_NAME", "")

# Ensure directories exist
for _d in (UPLOAD_DIR, UPLOAD_CHUNK_DIR, OUTPUT_DIR):
    _d.mkdir(parents=True, exist_ok=True)
