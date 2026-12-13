import asyncio
import hashlib
import hmac
import io
import json
import os
import re
import secrets
import sqlite3
import tempfile
import time
from typing import Any, Optional

import httpx
from docx import Document
from dotenv import load_dotenv
from fastapi import Depends, FastAPI, File, Form, Header, HTTPException, Query, Request, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse
from google import genai
from google.genai import types
from PIL import Image
from pptx import Presentation
from pydantic import BaseModel
from pypdf import PdfReader
from youtube_transcript_api import YouTubeTranscriptApi

try:
    import psycopg  # type: ignore[import-not-found]
except ImportError:
    psycopg = None  # type: ignore[assignment]

load_dotenv()

GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()
YOUTUBE_API_KEY = os.getenv("YOUTUBE_API_KEY", "").strip()
GOOGLE_CLIENT_ID = os.getenv("GOOGLE_CLIENT_ID", "").strip()
DATABASE_URL = os.getenv("DATABASE_URL", "").strip()
ADMIN_KEY = os.getenv("ADMIN_KEY", "").strip()

USE_POSTGRES = bool(DATABASE_URL and psycopg is not None)

FALLBACK_MODELS = [
    "gemini-3.8-flash",
    "gemini-3.5-flash-lite",
    "gemini-2.5-flash",
]

client = genai.Client(api_key=GEMINI_API_KEY) if GEMINI_API_KEY else None

CACHE_DB = os.path.join(tempfile.gettempdir(), "tubelens_cache.db")
APP_DATA_DIR = os.path.join(os.path.expanduser("~"), ".tubelens_ai")
os.makedirs(APP_DATA_DIR, exist_ok=True)
DATA_DB = os.path.join(APP_DATA_DIR, "tubelens_data.db")

app = FastAPI(title="TubeLens AI API", version="4.1.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.exception_handler(Exception)
async def global_exception_handler(request: Request, exc: Exception) -> JSONResponse:
    print(f"[TubeLens Unhandled Error] {request.url.path}: {exc}")
    return JSONResponse(
        status_code=500,
        content={"detail": "A temporary server error occurred. Please try again."},
    )


# -------------------- UNIFIED DB LAYER (POSTGRESQL OR SQLITE) --------------------
def _adapt_sql(sql: str) -> str:
    return sql.replace("?", "%s") if USE_POSTGRES else sql


def db_fetchone(sql: str, params: tuple[Any, ...] = ()) -> Optional[tuple[Any, ...]]:
    q = _adapt_sql(sql)
    if USE_POSTGRES:
        with psycopg.connect(DATABASE_URL) as conn:
            with conn.cursor() as cur:
                cur.execute(q, params)
                return cur.fetchone()
    with sqlite3.connect(DATA_DB) as conn:
        return conn.execute(q, params).fetchone()


def db_fetchall(sql: str, params: tuple[Any, ...] = ()) -> list[tuple[Any, ...]]:
    q = _adapt_sql(sql)
    if USE_POSTGRES:
        with psycopg.connect(DATABASE_URL) as conn:
            with conn.cursor() as cur:
                cur.execute(q, params)
                return cur.fetchall()
    with sqlite3.connect(DATA_DB) as conn:
        return conn.execute(q, params).fetchall()


def db_execute(sql: str, params: tuple[Any, ...] = ()) -> int:
    q = _adapt_sql(sql)
    if USE_POSTGRES:
        with psycopg.connect(DATABASE_URL) as conn:
            with conn.cursor() as cur:
                cur.execute(q, params)
                rowcount = cur.rowcount
            conn.commit()
            return int(rowcount or 0)
    with sqlite3.connect(DATA_DB) as conn:
        cur = conn.execute(q, params)
        conn.commit()
        return int(cur.rowcount or 0)


def init_dbs() -> None:
    with sqlite3.connect(CACHE_DB) as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS cache (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL,
                expires_at REAL NOT NULL
            )
            """
        )

    if USE_POSTGRES:
        with psycopg.connect(DATABASE_URL) as conn:
            with conn.cursor() as cur:
                cur.execute(
                    """
                    CREATE TABLE IF NOT EXISTS users (
                        id SERIAL PRIMARY KEY,
                        email TEXT UNIQUE NOT NULL,
                        name TEXT NOT NULL,
                        password_hash TEXT,
                        salt TEXT,
                        auth_provider TEXT NOT NULL DEFAULT 'email',
                        avatar_url TEXT DEFAULT '',
                        created_at DOUBLE PRECISION NOT NULL,
                        last_login_at DOUBLE PRECISION NOT NULL DEFAULT 0
                    )
                    """
                )
                cur.execute(
                    """
                    CREATE TABLE IF NOT EXISTS sessions (
                        token TEXT PRIMARY KEY,
                        user_id INTEGER NOT NULL,
                        created_at DOUBLE PRECISION NOT NULL,
                        expires_at DOUBLE PRECISION NOT NULL
                    )
                    """
                )
                cur.execute(
                    """
                    CREATE TABLE IF NOT EXISTS user_data (
                        user_id INTEGER PRIMARY KEY,
                        chats_json TEXT NOT NULL DEFAULT '[]',
                        bookmarks_json TEXT NOT NULL DEFAULT '[]',
                        completed_json TEXT NOT NULL DEFAULT '[]',
                        notes_json TEXT NOT NULL DEFAULT '[]',
                        updated_at DOUBLE PRECISION NOT NULL
                    )
                    """
                )
            conn.commit()
    else:
        with sqlite3.connect(DATA_DB) as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS users (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    email TEXT UNIQUE NOT NULL,
                    name TEXT NOT NULL,
                    password_hash TEXT,
                    salt TEXT,
                    auth_provider TEXT NOT NULL DEFAULT 'email',
                    avatar_url TEXT DEFAULT '',
                    created_at REAL NOT NULL,
                    last_login_at REAL NOT NULL DEFAULT 0
                )
                """
            )
            try:
                conn.execute("ALTER TABLE users ADD COLUMN last_login_at REAL NOT NULL DEFAULT 0")
            except Exception:
                pass
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS sessions (
                    token TEXT PRIMARY KEY,
                    user_id INTEGER NOT NULL,
                    created_at REAL NOT NULL,
                    expires_at REAL NOT NULL
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS user_data (
                    user_id INTEGER PRIMARY KEY,
                    chats_json TEXT NOT NULL DEFAULT '[]',
                    bookmarks_json TEXT NOT NULL DEFAULT '[]',
                    completed_json TEXT NOT NULL DEFAULT '[]',
                    notes_json TEXT NOT NULL DEFAULT '[]',
                    updated_at REAL NOT NULL
                )
                """
            )


init_dbs()


# -------------------- CACHE HELPERS --------------------
def cache_get(key: str) -> Optional[Any]:
    now = time.time()
    try:
        with sqlite3.connect(CACHE_DB) as conn:
            row = conn.execute(
                "SELECT value, expires_at FROM cache WHERE key = ?", (key,)
            ).fetchone()
            if row and row[1] > now:
                return json.loads(row[0])
    except Exception:
        pass
    return None


def cache_set(key: str, value: Any, ttl_seconds: int = 3600) -> None:
    try:
        with sqlite3.connect(CACHE_DB) as conn:
            conn.execute(
                "REPLACE INTO cache (key, value, expires_at) VALUES (?, ?, ?)",
                (key, json.dumps(value), time.time() + ttl_seconds),
            )
    except Exception:
        pass


# -------------------- AUTH HELPERS --------------------
def hash_password(password: str, salt: str) -> str:
    return hashlib.pbkdf2_hmac(
        "sha256", password.encode("utf-8"), salt.encode("utf-8"), 120000
    ).hex()


def create_session(user_id: int, remember: bool = True) -> str:
    token = secrets.token_urlsafe(32)
    now = time.time()
    ttl = 60 * 60 * 24 * 30 if remember else 60 * 60 * 24
    db_execute(
        "INSERT INTO sessions (token, user_id, created_at, expires_at) VALUES (?, ?, ?, ?)",
        (token, user_id, now, now + ttl),
    )
    db_execute("UPDATE users SET last_login_at = ? WHERE id = ?", (now, user_id))
    return token


def ensure_user_data_row(user_id: int) -> None:
    db_execute(
        """
        INSERT INTO user_data
        (user_id, chats_json, bookmarks_json, completed_json, notes_json, updated_at)
        VALUES (?, '[]', '[]', '[]', '[]', ?)
        ON CONFLICT (user_id) DO NOTHING
        """,
        (user_id, time.time()),
    )


def serialize_user(row: tuple[Any, ...]) -> dict[str, Any]:
    return {
        "id": row[0],
        "email": row[1],
        "name": row[2],
        "auth_provider": row[3],
        "avatar_url": row[4] or "",
    }


def get_current_user(authorization: Optional[str] = Header(default=None)) -> dict[str, Any]:
    if not authorization or not authorization.lower().startswith("bearer "):
        raise HTTPException(status_code=401, detail="Please sign in to continue.")
    token = authorization.split(" ", 1)[1].strip()
    now = time.time()
    row = db_fetchone(
        """
        SELECT u.id, u.email, u.name, u.auth_provider, u.avatar_url, s.expires_at
        FROM sessions s
        JOIN users u ON u.id = s.user_id
        WHERE s.token = ?
        """,
        (token,),
    )
    if not row or row[5] <= now:
        raise HTTPException(status_code=401, detail="Your session has expired. Please sign in again.")
    return serialize_user(row[:5])


# -------------------- PYDANTIC MODELS --------------------
class SignupRequest(BaseModel):
    name: str = ""
    email: str
    password: str
    remember: bool = True


class LoginRequest(BaseModel):
    email: str
    password: str
    remember: bool = True


class GoogleAuthRequest(BaseModel):
    credential: Optional[str] = None
    email: Optional[str] = None
    name: Optional[str] = None
    remember: bool = True


class ResetPasswordRequest(BaseModel):
    email: str
    new_password: str


class UserDataPayload(BaseModel):
    chats: list[Any] = []
    bookmarks: list[Any] = []
    completed: list[Any] = []
    notes: list[Any] = []


class RecommendRequest(BaseModel):
    query: str
    category: str = "All"
    language: str = "Any"
    duration: str = "Any"
    include_comments: bool = False
    mode: str = "study"
    limit: int = 2
    exclude_ids: list[str] = []


class NotesRequest(BaseModel):
    video_id: str
    title: str
    channel: str = ""
    note_type: str = "auto"
    start_time: str = ""
    end_time: str = ""


class VideoChatRequest(BaseModel):
    video_id: str
    title: str
    channel: str = ""
    question: str
    history: list[dict[str, str]] = []


class QuizRequest(BaseModel):
    video_id: str
    title: str
    channel: str = ""
    num_questions: int = 5


# -------------------- AUTH ENDPOINTS --------------------
@app.get("/api/auth/config")
async def auth_config() -> dict[str, Any]:
    return {"google_client_id": GOOGLE_CLIENT_ID}


@app.post("/api/auth/signup")
async def auth_signup(req: SignupRequest) -> dict[str, Any]:
    email = req.email.strip().lower()
    if not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", email):
        raise HTTPException(status_code=400, detail="Please enter a valid email address.")
    if len(req.password) < 6:
        raise HTTPException(status_code=400, detail="Password must be at least 6 characters long.")

    name = req.name.strip() or email.split("@")[0].replace(".", " ").title()
    salt = secrets.token_hex(16)
    pw_hash = hash_password(req.password, salt)
    now = time.time()

    try:
        row = db_fetchone(
            """
            INSERT INTO users (email, name, password_hash, salt, auth_provider, avatar_url, created_at, last_login_at)
            VALUES (?, ?, ?, ?, 'email', '', ?, ?)
            RETURNING id
            """,
            (email, name, pw_hash, salt, now, now),
        )
        user_id = int(row[0]) if row else 0
    except Exception as e:
        msg = str(e).lower()
        if "unique" in msg or "duplicate" in msg:
            raise HTTPException(status_code=409, detail="This email is already registered. Please log in.")
        raise

    ensure_user_data_row(user_id)
    token = create_session(user_id, remember=req.remember)
    return {
        "token": token,
        "user": {"id": user_id, "email": email, "name": name, "auth_provider": "email", "avatar_url": ""},
    }


@app.post("/api/auth/login")
async def auth_login(req: LoginRequest) -> dict[str, Any]:
    email = req.email.strip().lower()
    row = db_fetchone(
        "SELECT id, email, name, auth_provider, avatar_url, password_hash, salt FROM users WHERE email = ?",
        (email,),
    )

    if not row:
        raise HTTPException(status_code=401, detail="Invalid email or password.")

    pw_hash = row[5]
    salt = row[6]
    if not pw_hash or not salt:
        raise HTTPException(
            status_code=400,
            detail="This account uses Google Sign-In. Please click 'Continue with Google'.",
        )

    expected = hash_password(req.password, salt)
    if not hmac.compare_digest(expected, pw_hash):
        raise HTTPException(status_code=401, detail="Invalid email or password.")

    ensure_user_data_row(row[0])
    token = create_session(row[0], remember=req.remember)
    return {"token": token, "user": serialize_user(row[:5])}


@app.post("/api/auth/google")
async def auth_google(req: GoogleAuthRequest) -> dict[str, Any]:
    email = ""
    name = ""
    avatar_url = ""

    if req.credential:
        try:
            async with httpx.AsyncClient(timeout=12.0) as http:
                r = await http.get(
                    "https://oauth2.googleapis.com/tokeninfo",
                    params={"id_token": req.credential},
                )
            if r.status_code != 200:
                raise HTTPException(status_code=401, detail="Could not verify Google sign-in.")
            info = r.json()
            if GOOGLE_CLIENT_ID and info.get("aud") != GOOGLE_CLIENT_ID:
                raise HTTPException(status_code=401, detail="Google client ID mismatch.")
            email = str(info.get("email", "")).strip().lower()
            name = str(info.get("name", "")).strip()
            avatar_url = str(info.get("picture", "")).strip()
        except HTTPException:
            raise
        except Exception:
            raise HTTPException(status_code=503, detail="Google sign-in failed due to a network issue. Please try again.")
    elif req.email:
        email = req.email.strip().lower()
        if not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", email):
            raise HTTPException(status_code=400, detail="Please enter a valid Google email address.")
        name = (req.name or "").strip() or email.split("@")[0].replace(".", " ").title()
    else:
        raise HTTPException(status_code=400, detail="Google account details are missing.")

    row = db_fetchone(
        "SELECT id, email, name, auth_provider, avatar_url FROM users WHERE email = ?",
        (email,),
    )
    if row:
        user_id = int(row[0])
        if avatar_url and not row[4]:
            db_execute("UPDATE users SET avatar_url = ? WHERE id = ?", (avatar_url, user_id))
        user_obj = serialize_user((row[0], row[1], row[2], row[3], avatar_url or row[4]))
    else:
        now = time.time()
        inserted = db_fetchone(
            """
            INSERT INTO users (email, name, password_hash, salt, auth_provider, avatar_url, created_at, last_login_at)
            VALUES (?, ?, NULL, NULL, 'google', ?, ?, ?)
            RETURNING id
            """,
            (email, name or email.split("@")[0], avatar_url, now, now),
        )
        user_id = int(inserted[0]) if inserted else 0
        user_obj = {
            "id": user_id,
            "email": email,
            "name": name or email.split("@")[0],
            "auth_provider": "google",
            "avatar_url": avatar_url,
        }

    ensure_user_data_row(user_id)
    token = create_session(user_id, remember=req.remember)
    return {"token": token, "user": user_obj}


@app.post("/api/auth/reset-password")
async def auth_reset_password(req: ResetPasswordRequest) -> dict[str, Any]:
    email = req.email.strip().lower()
    if len(req.new_password) < 6:
        raise HTTPException(status_code=400, detail="New password must be at least 6 characters long.")

    salt = secrets.token_hex(16)
    pw_hash = hash_password(req.new_password, salt)
    updated = db_execute(
        "UPDATE users SET password_hash = ?, salt = ? WHERE email = ?",
        (pw_hash, salt, email),
    )
    if updated == 0:
        raise HTTPException(status_code=404, detail="No account found with this email address.")
    return {"ok": True, "message": "Password updated successfully. You can now log in."}


@app.get("/api/auth/me")
async def auth_me(user: dict[str, Any] = Depends(get_current_user)) -> dict[str, Any]:
    return {"user": user}


@app.post("/api/auth/logout")
async def auth_logout(authorization: Optional[str] = Header(default=None)) -> dict[str, Any]:
    if authorization and authorization.lower().startswith("bearer "):
        token = authorization.split(" ", 1)[1].strip()
        db_execute("DELETE FROM sessions WHERE token = ?", (token,))
    return {"ok": True}


# -------------------- ADMIN ACTIVITY STATS --------------------
@app.get("/api/admin/stats")
async def admin_stats(key: str = Query(default="")) -> dict[str, Any]:
    if not ADMIN_KEY or not hmac.compare_digest(key, ADMIN_KEY):
        raise HTTPException(status_code=403, detail="Unauthorized.")
    rows = db_fetchall(
        """
        SELECT u.id, u.name, u.email, u.auth_provider, u.created_at, u.last_login_at,
               d.chats_json, d.bookmarks_json, d.notes_json
        FROM users u
        LEFT JOIN user_data d ON d.user_id = u.id
        ORDER BY u.last_login_at DESC
        """
    )
    users_out: list[dict[str, Any]] = []
    for r in rows:
        chats = json.loads(r[6]) if r[6] else []
        bms = json.loads(r[7]) if r[7] else []
        notes = json.loads(r[8]) if r[8] else []
        users_out.append(
            {
                "id": r[0],
                "name": r[1],
                "email": r[2],
                "provider": r[3],
                "signed_up": time.strftime("%Y-%m-%d %H:%M UTC", time.gmtime(float(r[4] or 0))),
                "last_login": time.strftime("%Y-%m-%d %H:%M UTC", time.gmtime(float(r[5] or 0))),
                "saved_chats": len(chats),
                "bookmarks": len(bms),
                "saved_notes": len(notes),
            }
        )
    return {
        "database": "postgresql" if USE_POSTGRES else "sqlite",
        "total_users": len(users_out),
        "users": users_out,
    }


# -------------------- USER DATA SYNC ENDPOINTS --------------------
@app.get("/api/user/data")
async def get_user_data(user: dict[str, Any] = Depends(get_current_user)) -> dict[str, Any]:
    ensure_user_data_row(user["id"])
    row = db_fetchone(
        "SELECT chats_json, bookmarks_json, completed_json, notes_json, updated_at FROM user_data WHERE user_id = ?",
        (user["id"],),
    )
    if not row:
        return {"chats": [], "bookmarks": [], "completed": [], "notes": [], "updated_at": 0}
    return {
        "chats": json.loads(row[0]),
        "bookmarks": json.loads(row[1]),
        "completed": json.loads(row[2]),
        "notes": json.loads(row[3]),
        "updated_at": row[4],
    }


@app.put("/api/user/data")
async def save_user_data(
    payload: UserDataPayload,
    user: dict[str, Any] = Depends(get_current_user),
) -> dict[str, Any]:
    now = time.time()
    db_execute(
        """
        INSERT INTO user_data
        (user_id, chats_json, bookmarks_json, completed_json, notes_json, updated_at)
        VALUES (?, ?, ?, ?, ?, ?)
        ON CONFLICT (user_id) DO UPDATE SET
            chats_json = EXCLUDED.chats_json,
            bookmarks_json = EXCLUDED.bookmarks_json,
            completed_json = EXCLUDED.completed_json,
            notes_json = EXCLUDED.notes_json,
            updated_at = EXCLUDED.updated_at
        """,
        (
            user["id"],
            json.dumps(payload.chats),
            json.dumps(payload.bookmarks),
            json.dumps(payload.completed),
            json.dumps(payload.notes),
            now,
        ),
    )
    return {"ok": True, "updated_at": now}


# -------------------- AI & YOUTUBE HELPERS --------------------
def parse_json_safe(raw_text: Optional[str]) -> Any:
    text = (raw_text or "").strip()
    if not text:
        raise ValueError("Empty AI response")
    text = re.sub(r"^```(?:json)?\s*", "", text)
    text = re.sub(r"\s*```$", "", text)
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        match = re.search(r"(\{[\s\S]*\}|\[[\s\S]*\])", text)
        if match:
            return json.loads(match.group(1))
        raise


async def call_gemini_json(
    contents: Any,
    max_tokens: int = 2500,
    temperature: float = 0.2,
) -> Any:
    if not client:
        raise HTTPException(status_code=503, detail="AI service is not configured.")

    last_err: Optional[Exception] = None
    for model_name in FALLBACK_MODELS:
        try:
            resp = await asyncio.to_thread(
                client.models.generate_content,
                model=model_name,
                contents=contents,
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                    temperature=temperature,
                    max_output_tokens=max_tokens,
                ),
            )
            return parse_json_safe(resp.text or "")
        except Exception as e:
            last_err = e
            await asyncio.sleep(0.3)
            continue

    print(f"[TubeLens AI Error] {last_err}")
    raise HTTPException(
        status_code=503,
        detail="The AI service is temporarily busy. Please try again in a moment.",
    )


def extract_text_from_document(file_bytes: bytes, filename: str) -> str:
    ext = os.path.splitext(filename.lower())[1]
    if ext == ".pdf":
        reader = PdfReader(io.BytesIO(file_bytes))
        return "\n".join((page.extract_text() or "") for page in reader.pages[:15]).strip()
    if ext == ".docx":
        doc = Document(io.BytesIO(file_bytes))
        return "\n".join(p.text for p in doc.paragraphs if p.text.strip()).strip()
    if ext == ".pptx":
        prs = Presentation(io.BytesIO(file_bytes))
        parts: list[str] = []
        for slide in prs.slides:
            for shape in slide.shapes:
                txt = getattr(shape, "text", "")
                if isinstance(txt, str) and txt.strip():
                    parts.append(txt.strip())
        return "\n".join(parts).strip()
    return file_bytes.decode("utf-8", errors="ignore").strip()


def parse_iso_duration(iso_dur: str) -> tuple[str, int]:
    match = re.match(r"PT(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?", iso_dur or "")
    if not match:
        return "0:00", 0
    h = int(match.group(1) or 0)
    m = int(match.group(2) or 0)
    s = int(match.group(3) or 0)
    total = h * 3600 + m * 60 + s
    if h > 0:
        return f"{h}:{m:02d}:{s:02d}", total
    return f"{m}:{s:02d}", total


def format_views(count: int) -> str:
    if count >= 1_000_000:
        return f"{count / 1_000_000:.1f}M views"
    if count >= 1_000:
        return f"{count / 1_000:.0f}K views"
    return f"{count} views"


async def search_youtube_videos(
    query: str,
    max_results: int = 25,
    duration: str = "Any",
    language: str = "Any",
) -> list[dict[str, Any]]:
    if not YOUTUBE_API_KEY:
        raise HTTPException(status_code=503, detail="YouTube API key is not configured.")

    q = query.strip()
    if language and language.lower() not in ("any", "all"):
        if language.lower() not in q.lower():
            q = f"{q} {language}"

    fetch_count = max(20, min(max_results, 25))
    cache_key = f"yt_v41:{q.lower()}:{fetch_count}:{duration}"
    cached = cache_get(cache_key)
    if cached is not None:
        return cached

    params: dict[str, Any] = {
        "part": "snippet",
        "q": q,
        "type": "video",
        "maxResults": fetch_count,
        "relevanceLanguage": "en",
        "key": YOUTUBE_API_KEY,
    }
    if duration == "Short":
        params["videoDuration"] = "short"
    elif duration == "Medium":
        params["videoDuration"] = "medium"
    elif duration == "Long":
        params["videoDuration"] = "long"

    v_items: list[dict[str, Any]] = []
    last_err: Optional[Exception] = None

    for attempt in range(2):
        try:
            async with httpx.AsyncClient(timeout=20.0) as http:
                sr = await http.get(
                    "https://www.googleapis.com/youtube/v3/search", params=params
                )
                if sr.status_code == 403:
                    raise HTTPException(
                        status_code=503,
                        detail="YouTube API daily quota limit has been reached. Please try again later.",
                    )
                if sr.status_code != 200:
                    raise HTTPException(
                        status_code=503,
                        detail="Unable to fetch videos from YouTube right now. Please try again.",
                    )
                items = sr.json().get("items", [])
                ids = [it["id"]["videoId"] for it in items if it.get("id", {}).get("videoId")]
                if not ids:
                    return []

                vr = await http.get(
                    "https://www.googleapis.com/youtube/v3/videos",
                    params={
                        "part": "snippet,contentDetails,statistics",
                        "id": ",".join(ids),
                        "key": YOUTUBE_API_KEY,
                    },
                )
                if vr.status_code != 200:
                    return []
                v_items = vr.json().get("items", [])
                last_err = None
                break
        except HTTPException:
            raise
        except Exception as e:
            last_err = e
            if attempt == 0:
                await asyncio.sleep(0.5)

    if last_err is not None:
        print(f"[YouTube Fetch Error] {last_err}")
        raise HTTPException(
            status_code=503,
            detail="Connection to YouTube timed out. Please try again.",
        )

    videos: list[dict[str, Any]] = []
    for it in v_items:
        sn = it.get("snippet", {})
        st = it.get("statistics", {})
        cd = it.get("contentDetails", {})
        dur_str, dur_sec = parse_iso_duration(cd.get("duration", ""))
        if dur_sec < 60:
            continue
        views = int(st.get("viewCount", 0) or 0)
        likes = int(st.get("likeCount", 0) or 0)
        thumbs = sn.get("thumbnails", {})
        thumb = (
            thumbs.get("high", {}).get("url")
            or thumbs.get("medium", {}).get("url")
            or thumbs.get("default", {}).get("url")
            or ""
        )
        videos.append(
            {
                "video_id": it["id"],
                "title": sn.get("title", ""),
                "channel": sn.get("channelTitle", ""),
                "description": (sn.get("description", "") or "")[:300],
                "thumbnail": thumb,
                "duration": dur_str,
                "duration_seconds": dur_sec,
                "views": views,
                "views_text": format_views(views),
                "likes": likes,
                "url": f"https://www.youtube.com/watch?v={it['id']}",
            }
        )

    cache_set(cache_key, videos, ttl_seconds=1800)
    return videos


async def fetch_video_description_fast(video_id: str) -> str:
    if not YOUTUBE_API_KEY:
        return ""
    try:
        async with httpx.AsyncClient(timeout=4.0) as http:
            r = await http.get(
                "https://www.googleapis.com/youtube/v3/videos",
                params={"part": "snippet", "id": video_id, "key": YOUTUBE_API_KEY},
            )
            if r.status_code != 200:
                return ""
            items = r.json().get("items", [])
            if not items:
                return ""
            return str(items[0].get("snippet", {}).get("description", "") or "")[:4000]
    except Exception:
        return ""


async def fetch_comments_fast(video_id: str) -> list[str]:
    if not YOUTUBE_API_KEY:
        return []
    try:
        async with httpx.AsyncClient(timeout=3.0) as http:
            r = await http.get(
                "https://www.googleapis.com/youtube/v3/commentThreads",
                params={
                    "part": "snippet",
                    "videoId": video_id,
                    "maxResults": 8,
                    "order": "relevance",
                    "textFormat": "plainText",
                    "key": YOUTUBE_API_KEY,
                },
            )
            if r.status_code != 200:
                return []
            out: list[str] = []
            for item in r.json().get("items", []):
                txt = (
                    item.get("snippet", {})
                    .get("topLevelComment", {})
                    .get("snippet", {})
                    .get("textDisplay", "")
                )
                if txt:
                    out.append(txt[:160])
            return out
    except Exception:
        return []


def _fetch_transcript_sync(video_id: str) -> list[dict[str, Any]]:
    api = YouTubeTranscriptApi()
    try:
        return api.fetch(video_id, languages=["en", "en-IN", "hi"]).to_raw_data()
    except Exception:
        try:
            return api.fetch(video_id).to_raw_data()
        except Exception:
            return []


async def fetch_transcript_fast(video_id: str, timeout: float = 3.5) -> list[dict[str, Any]]:
    try:
        return await asyncio.wait_for(
            asyncio.to_thread(_fetch_transcript_sync, video_id),
            timeout=timeout,
        )
    except Exception:
        return []


async def get_video_context_cached(video_id: str) -> tuple[str, str]:
    cache_key = f"vctx_v41:{video_id}"
    cached = cache_get(cache_key)
    if cached is not None:
        return str(cached.get("context", "")), str(cached.get("source_mode", "Topic Overview"))

    transcript, description = await asyncio.gather(
        fetch_transcript_fast(video_id, timeout=3.5),
        fetch_video_description_fast(video_id),
    )

    transcript_text = ""
    if transcript:
        lines: list[str] = []
        for item in transcript[:220]:
            start_s = int(float(item.get("start", 0)))
            mm, ss = divmod(start_s, 60)
            lines.append(f"[{mm:02d}:{ss:02d}] {item.get('text', '')}")
        transcript_text = "\n".join(lines)[:10000]

    if transcript_text:
        context = f"Transcript:\n{transcript_text}"
        mode = "Video Transcript"
    elif description:
        context = f"Video Description & Chapters:\n{description}"
        mode = "Video Description & Metadata"
    else:
        context = "Transcript and description were unavailable. Use the video title and subject knowledge."
        mode = "Topic Overview"

    cache_set(cache_key, {"context": context, "source_mode": mode}, ttl_seconds=3600)
    return context, mode


# -------------------- MAIN API ENDPOINTS --------------------
@app.get("/health")
async def health() -> dict[str, Any]:
    return {
        "status": "ok",
        "version": "4.1.0",
        "database": "postgresql" if USE_POSTGRES else "sqlite",
        "gemini_key_loaded": bool(GEMINI_API_KEY),
        "youtube_key_loaded": bool(YOUTUBE_API_KEY),
        "google_oauth_enabled": bool(GOOGLE_CLIENT_ID),
        "models": FALLBACK_MODELS,
    }


@app.post("/api/smart-upload")
async def smart_upload(
    file: Optional[UploadFile] = File(default=None),
    raw_text: Optional[str] = Form(default=None),
    instruction: Optional[str] = Form(default=None),
) -> dict[str, Any]:
    user_note = (instruction or "").strip()
    source_name = "Uploaded Material"
    contents: list[Any] = []

    prompt = (
        "You are TubeLens AI. Analyze the uploaded study material, syllabus, question paper, or image "
        "and break it into clear study sections/questions in clear, professional English.\n"
        f"User instruction: {user_note or 'Find the best YouTube study videos for each section.'}\n"
        "Return ONLY valid JSON with this exact schema:\n"
        "{\n"
        '  "title": "Short clean title (max 6 words)",\n'
        '  "summary": "1-2 sentence helpful summary in clear English",\n'
        '  "sections": [\n'
        "    {\n"
        '      "id": "sec_1",\n'
        '      "title": "Section or Question title",\n'
        '      "subtopics": ["subtopic 1", "subtopic 2", "subtopic 3"],\n'
        '      "search_query": "Best specific YouTube search query for this section"\n'
        "    }\n"
        "  ]\n"
        "}\n"
        "Keep a maximum of 6 sections so results stay fast and focused."
    )

    if file is not None:
        file_bytes = await file.read()
        source_name = file.filename or "upload"
        ext = os.path.splitext(source_name.lower())[1]
        if ext in (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif"):
            try:
                img = Image.open(io.BytesIO(file_bytes)).convert("RGB")
                img.thumbnail((1024, 1024))
                buf = io.BytesIO()
                img.save(buf, format="JPEG", quality=82)
                img_part = types.Part.from_bytes(
                    data=buf.getvalue(), mime_type="image/jpeg"
                )
                contents = [prompt, img_part]
            except Exception:
                raise HTTPException(status_code=400, detail="Could not read this image. Please try another file.")
        else:
            extracted = extract_text_from_document(file_bytes, source_name)
            if not extracted:
                raise HTTPException(status_code=400, detail="No readable text was found in this file.")
            contents = [f"{prompt}\n\nDocument ({source_name}):\n{extracted[:9000]}"]
    elif raw_text and raw_text.strip():
        contents = [f"{prompt}\n\nText:\n{raw_text.strip()[:9000]}"]
    else:
        raise HTTPException(status_code=400, detail="Please attach a file or enter text.")

    data = await call_gemini_json(contents, max_tokens=2500, temperature=0.2)
    sections = data.get("sections", [])
    if not isinstance(sections, list) or not sections:
        sections = [
            {
                "id": "sec_1",
                "title": data.get("title") or source_name,
                "subtopics": [],
                "search_query": user_note or source_name,
            }
        ]
    return {
        "title": data.get("title") or source_name,
        "summary": data.get("summary") or "Topics extracted successfully.",
        "sections": sections[:6],
    }


@app.post("/api/recommend")
async def recommend_videos(req: RecommendRequest) -> dict[str, Any]:
    all_candidates = await search_youtube_videos(
        query=req.query,
        max_results=25,
        duration=req.duration,
        language=req.language,
    )
    excluded = set(req.exclude_ids or [])
    candidates = [v for v in all_candidates if v["video_id"] not in excluded]
    if not candidates:
        return {"videos": [], "has_more": False, "message": "No additional videos found for this topic."}

    pool = candidates[:6]
    comments_map: dict[str, list[str]] = {}
    if req.include_comments:
        top_ids = [v["video_id"] for v in pool[:4]]
        fetched = await asyncio.gather(*(fetch_comments_fast(vid) for vid in top_ids))
        for vid, comms in zip(top_ids, fetched):
            comments_map[vid] = comms

    compact_list = [
        {
            "video_id": v["video_id"],
            "title": v["title"],
            "channel": v["channel"],
            "duration": v["duration"],
            "views": v["views_text"],
            "comments": comments_map.get(v["video_id"], [])[:4],
        }
        for v in pool
    ]

    option_start = len(excluded) + 1
    prompt = (
        f"Select the best {req.limit} YouTube videos for topic: '{req.query}'.\n"
        f"Category: {req.category} | Language preference: {req.language} | Duration preference: {req.duration}\n"
        f"Candidates: {json.dumps(compact_list)}\n"
        "Write all explanations in clear, concise professional English.\n"
        "Return ONLY valid JSON:\n"
        "{\n"
        '  "picks": [\n'
        "    {\n"
        '      "video_id": "exact id",\n'
        f'      "badge": "Option {option_start} · Deep & Exam Guide" or "Option {option_start + 1} · Quick & Easy Revision",\n'
        '      "ai_score": 9.1,\n'
        '      "language_tag": "English" or "Hinglish" or "Hindi",\n'
        '      "best_for": "Short 5-7 word summary",\n'
        '      "reasons": ["short point 1", "short point 2", "short point 3"],\n'
        '      "topic_score": 92,\n'
        '      "engagement_score": 88,\n'
        '      "clarity_score": 90,\n'
        '      "comment_sentiment": "Positive" or "Mixed" or "Off"\n'
        "    }\n"
        "  ]\n"
        "}"
    )

    by_id = {v["video_id"]: v for v in pool}
    try:
        ranked = await call_gemini_json([prompt], max_tokens=1200, temperature=0.2)
        picks = ranked.get("picks", [])
    except Exception:
        picks = []

    results: list[dict[str, Any]] = []
    used_ids: set[str] = set()
    for idx, p in enumerate(picks):
        vid = p.get("video_id")
        if vid in by_id and vid not in used_ids:
            used_ids.add(vid)
            opt_num = option_start + len(results)
            base = dict(by_id[vid])
            base.update(
                {
                    "badge": p.get("badge")
                    or (
                        f"Option {opt_num} · Deep & Exam Guide"
                        if idx == 0
                        else f"Option {opt_num} · Quick & Easy Revision"
                    ),
                    "ai_score": float(p.get("ai_score", 8.8)),
                    "language_tag": p.get("language_tag", "English"),
                    "best_for": p.get("best_for", "Clear step-by-step explanation"),
                    "reasons": p.get("reasons") or ["Well-structured explanation", "Clear pacing for learners"],
                    "topic_score": int(p.get("topic_score", 90)),
                    "engagement_score": int(p.get("engagement_score", 85)),
                    "clarity_score": int(p.get("clarity_score", 88)),
                    "comment_sentiment": (
                        p.get("comment_sentiment", "Positive")
                        if req.include_comments
                        else "Off"
                    ),
                }
            )
            results.append(base)
            if len(results) >= req.limit:
                break

    for v in candidates:
        if len(results) >= req.limit:
            break
        if v["video_id"] not in used_ids:
            used_ids.add(v["video_id"])
            opt_num = option_start + len(results)
            base = dict(v)
            base.update(
                {
                    "badge": (
                        f"Option {opt_num} · Deep & Exam Guide"
                        if len(results) == 0
                        else f"Option {opt_num} · Quick & Easy Revision"
                    ),
                    "ai_score": 8.6,
                    "language_tag": req.language if req.language != "Any" else "English",
                    "best_for": "Relevant explanation on this topic",
                    "reasons": ["Matches your target topic", "Strong viewer engagement"],
                    "topic_score": 88,
                    "engagement_score": 84,
                    "clarity_score": 86,
                    "comment_sentiment": "Off",
                }
            )
            results.append(base)

    remaining = len(candidates) - len(results)
    return {"videos": results, "has_more": remaining > 0}


@app.post("/api/generate-notes")
async def generate_notes(req: NotesRequest) -> dict[str, Any]:
    note_type = (req.note_type or "auto").strip().lower()
    start_t = (req.start_time or "").strip()
    end_t = (req.end_time or "").strip()
    cache_key = f"notes_v41:{req.video_id}:{note_type}:{start_t}:{end_t}"
    cached = cache_get(cache_key)
    if cached is not None:
        return cached

    context_block, source_mode = await get_video_context_cached(req.video_id)

    style_map = {
        "auto": "Balanced, structured study notes with key takeaways, formulas/steps, and revision tips.",
        "lecture": "Comprehensive exam-oriented lecture notes with definitions, formulas, and high-yield exam points.",
        "revision": "Ultra-concise quick-revision cheat sheet with bulleted facts and memory hooks.",
        "steps": "Practical step-by-step procedural breakdown with clear actionable stages.",
    }
    style_desc = style_map.get(note_type, style_map["auto"])

    time_range = ""
    if start_t or end_t:
        time_range = f"Focus specifically on the segment from {start_t or '0:00'} to {end_t or 'end'}."

    prompt = (
        "You are TubeLens AI. Create clear, well-structured, professional English study notes for this YouTube video.\n"
        f"Title: {req.title}\n"
        f"Channel: {req.channel}\n"
        f"Style: {style_desc}\n"
        f"{time_range}\n\n"
        f"{context_block}\n\n"
        "Return ONLY valid JSON with this exact schema:\n"
        "{\n"
        '  "summary": "2-3 sentence clear overview of what the video teaches",\n'
        '  "key_points": ["Key concept 1", "Key concept 2", "Key concept 3", "Key concept 4", "Key concept 5"],\n'
        '  "formulas_or_steps": ["Formula, rule, or step 1", "Formula, rule, or step 2", "Formula, rule, or step 3"],\n'
        '  "timestamps": [{"time": "02:15", "label": "Short topic label"}],\n'
        '  "exam_tips": ["Practical study or exam tip 1", "Practical study or exam tip 2"]\n'
        "}\n"
        "Include real timestamps from the transcript or description when available (up to 6 timestamps)."
    )

    raw_notes = await call_gemini_json([prompt], max_tokens=3000, temperature=0.2)
    notes = {
        "summary": str(raw_notes.get("summary") or "Structured study notes generated for this video."),
        "key_points": raw_notes.get("key_points") if isinstance(raw_notes.get("key_points"), list) else [],
        "formulas_or_steps": raw_notes.get("formulas_or_steps") if isinstance(raw_notes.get("formulas_or_steps"), list) else [],
        "timestamps": raw_notes.get("timestamps") if isinstance(raw_notes.get("timestamps"), list) else [],
        "exam_tips": raw_notes.get("exam_tips") if isinstance(raw_notes.get("exam_tips"), list) else [],
    }

    result = {
        "video_id": req.video_id,
        "title": req.title,
        "channel": req.channel,
        "note_type": note_type,
        "source_mode": source_mode,
        "notes": notes,
    }
    cache_set(cache_key, result, ttl_seconds=86400)
    return result


@app.post("/api/video-chat")
async def video_chat(req: VideoChatRequest) -> dict[str, Any]:
    question = req.question.strip()
    if not question:
        raise HTTPException(status_code=400, detail="Please enter a question about this video.")

    context_block, _ = await get_video_context_cached(req.video_id)
    history_lines = "\n".join(
        f"{m.get('role', 'user').title()}: {m.get('text', '')[:300]}"
        for m in req.history[-6:]
    )

    prompt = (
        "You are TubeLens AI Tutor. Answer the student's question clearly and concisely in professional English, "
        "grounded in this YouTube video's content. Reference timestamps like [04:15] when helpful.\n"
        f"Video Title: {req.title}\nChannel: {req.channel}\n\n"
        f"{context_block[:8500]}\n\n"
        f"Previous conversation:\n{history_lines or 'None'}\n\n"
        f"Student question: {question}\n\n"
        "Return ONLY valid JSON:\n"
        "{\n"
        '  "answer": "Clear, helpful answer with bullet points or steps if needed",\n'
        '  "followups": ["Short suggested follow-up question 1", "Short suggested follow-up question 2"]\n'
        "}"
    )

    data = await call_gemini_json([prompt], max_tokens=1500, temperature=0.25)
    return {
        "answer": str(data.get("answer") or "I could not generate an answer. Please try rephrasing your question."),
        "followups": data.get("followups") if isinstance(data.get("followups"), list) else [],
    }


@app.post("/api/generate-quiz")
async def generate_quiz(req: QuizRequest) -> dict[str, Any]:
    count = max(3, min(req.num_questions, 8))
    cache_key = f"quiz_v41:{req.video_id}:{count}"
    cached = cache_get(cache_key)
    if cached is not None:
        return cached

    context_block, source_mode = await get_video_context_cached(req.video_id)
    prompt = (
        f"Create a {count}-question multiple-choice study quiz in clear professional English based on this YouTube video.\n"
        f"Video Title: {req.title}\nChannel: {req.channel}\n\n"
        f"{context_block[:8500]}\n\n"
        "Return ONLY valid JSON with this exact schema:\n"
        "{\n"
        '  "questions": [\n'
        "    {\n"
        '      "question": "Clear conceptual or exam-style question",\n'
        '      "options": ["Option A", "Option B", "Option C", "Option D"],\n'
        '      "correct_index": 0,\n'
        '      "explanation": "1-2 sentence explanation of why the correct option is right"\n'
        "    }\n"
        "  ]\n"
        "}\n"
        "Ensure each question has exactly 4 options and correct_index is 0, 1, 2, or 3."
    )

    raw = await call_gemini_json([prompt], max_tokens=2400, temperature=0.3)
    questions = raw.get("questions") if isinstance(raw.get("questions"), list) else []
    cleaned: list[dict[str, Any]] = []
    for q in questions[:count]:
        opts = q.get("options") if isinstance(q.get("options"), list) else []
        if len(opts) >= 2:
            idx = int(q.get("correct_index", 0) or 0)
            if idx < 0 or idx >= len(opts):
                idx = 0
            cleaned.append(
                {
                    "question": str(q.get("question", "")),
                    "options": [str(o) for o in opts[:4]],
                    "correct_index": idx,
                    "explanation": str(q.get("explanation", "")),
                }
            )

    result = {
        "video_id": req.video_id,
        "title": req.title,
        "source_mode": source_mode,
        "questions": cleaned,
    }
    cache_set(cache_key, result, ttl_seconds=86400)
    return result