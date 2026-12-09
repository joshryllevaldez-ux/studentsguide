from __future__ import annotations

import asyncio
import copy
import hashlib
import html
import io
import json
import logging
import os
import re
import threading
import time
from collections import OrderedDict, defaultdict, deque
from contextlib import asynccontextmanager
from datetime import datetime, timezone
from typing import Any

import httpx
from dotenv import load_dotenv
from fastapi import FastAPI, File, HTTPException, Request, UploadFile
from fastapi.middleware.gzip import GZipMiddleware
from fastapi.responses import FileResponse, JSONResponse, PlainTextResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (
    Image as RLImage,
    KeepTogether,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
load_dotenv(os.path.join(BASE_DIR, ".env"))
STATIC_DIR = os.path.join(BASE_DIR, "static")
ASSET_DIR = os.path.join(BASE_DIR, "assets")
MAX_UPLOAD_MB = max(1, int(os.getenv("MAX_UPLOAD_MB", "100")))
MAX_UPLOAD_BYTES = MAX_UPLOAD_MB * 1024 * 1024
MAX_SOURCE_CHARS = 55_000
MAX_FILES_PER_UPLOAD = 2
MAX_REQUEST_BYTES = (MAX_UPLOAD_MB * MAX_FILES_PER_UPLOAD + 2) * 1024 * 1024
IP_AI_GENERATION_LIMIT_PER_HOUR = int(os.getenv("IP_AI_GENERATION_LIMIT_PER_HOUR", "25"))
DAILY_AI_GENERATION_LIMIT = int(os.getenv("DAILY_AI_GENERATION_LIMIT", "100"))
AI_CONCURRENCY_LIMIT = max(1, int(os.getenv("AI_CONCURRENCY_LIMIT", "3")))
AI_CALL_TIMEOUT_SECONDS = max(45, int(os.getenv("AI_CALL_TIMEOUT_SECONDS", "120")))
AI_RESPONSE_CACHE_TTL_SECONDS = max(0, int(os.getenv("AI_RESPONSE_CACHE_TTL_SECONDS", "1800")))
AI_RESPONSE_CACHE_MAX_ENTRIES = max(0, int(os.getenv("AI_RESPONSE_CACHE_MAX_ENTRIES", "12")))
_AI_RESPONSE_CACHE: OrderedDict[str, tuple[float, dict[str, Any]]] = OrderedDict()
_AI_RESPONSE_CACHE_LOCK = threading.Lock()
_AI_CACHE_HITS = 0
_AI_CACHE_MISSES = 0
_AI_SEMAPHORE = asyncio.Semaphore(AI_CONCURRENCY_LIMIT)
_AI_LIMIT_LOCK = threading.Lock()
_AI_REQUESTS_BY_IP: dict[str, deque[float]] = defaultdict(deque)
_AI_DAILY_DATE = datetime.now(timezone.utc).date()
_AI_DAILY_COUNT = 0
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()
if GEMINI_API_KEY.lower() in {"your_api_key_here", "replace_me", "changeme"}:
    GEMINI_API_KEY = ""
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-3.5-flash-lite").strip()
GEMINI_FAST_MODEL = os.getenv("GEMINI_FAST_MODEL", "gemini-3.5-flash-lite").strip()
GEMINI_BASE_URL = "https://generativelanguage.googleapis.com/v1beta"

APP_VERSION = "0.4.13"
PROMPT_VERSION = "1.3"
logging.basicConfig(
    level=os.getenv("LOG_LEVEL", "INFO"),
    format="%(asctime)s %(levelname)s %(name)s %(message)s",
)
LOGGER = logging.getLogger("studentsguide")


@asynccontextmanager
async def lifespan(application: FastAPI):
    application.state.http_client = httpx.AsyncClient(
        timeout=httpx.Timeout(180.0, connect=20.0),
        limits=httpx.Limits(max_connections=8, max_keepalive_connections=4, keepalive_expiry=30.0),
    )
    LOGGER.info("service_started ai_model=%s timeout_seconds=%s max_upload_mb=%s concurrency=%s", GEMINI_FAST_MODEL, AI_CALL_TIMEOUT_SECONDS, MAX_UPLOAD_MB, AI_CONCURRENCY_LIMIT)
    try:
        yield
    finally:
        await application.state.http_client.aclose()


app = FastAPI(title="StudentsGUIDE", version=APP_VERSION, lifespan=lifespan)
app.add_middleware(GZipMiddleware, minimum_size=1024, compresslevel=5)

