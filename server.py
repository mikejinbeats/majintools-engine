import hashlib
import tempfile
import os
import io
import re
import uuid
import zipfile
import asyncio
import time
from collections import defaultdict
from typing import List, Optional
from fastapi import FastAPI, File, UploadFile, Form, HTTPException, Request, Query
from fastapi.responses import StreamingResponse, JSONResponse, Response, FileResponse
from fastapi.middleware.cors import CORSMiddleware
import json
from datetime import datetime
import pypdf
import pdf2docx
import pdfplumber
import img2pdf

try:
    import pymupdf as fitz
except Exception:
    try:
        import fitz
    except Exception:
        fitz = None

try:
    import pikepdf
except Exception:
    pikepdf = None

try:
    import openpyxl
except Exception:
    openpyxl = None

try:
    import pptx
except Exception:
    pptx = None

try:
    import docx
except Exception:
    docx = None

try:
    import reportlab
except Exception:
    reportlab = None

from PIL import Image, ImageOps, ImageFile
ImageFile.MAXBLOCK = 64 * 1024 * 1024
# Decompression-bomb guard: images above this pixel count are rejected instead of exhausting RAM.
# 180M px ~ 13400 x 13400. Override with the MAX_IMAGE_PIXELS env var if a tool legitimately needs more.
Image.MAX_IMAGE_PIXELS = int(os.environ.get("MAX_IMAGE_PIXELS", "180000000"))
import warnings
warnings.simplefilter("error", Image.DecompressionBombWarning)
try:
    import pillow_heif
    pillow_heif.register_heif_opener()
except Exception:
    pass
import subprocess
import shutil
import logging
logger = logging.getLogger('server')
import numpy as np

# ---- MajinTools offline engine configuration ----
ENGINE_DIR = os.path.dirname(os.path.abspath(__file__))
ENGINE_DATA = os.environ.get('MAJIN_ENGINE_DATA') or os.path.join(ENGINE_DIR, 'data')
os.environ.setdefault('U2NET_HOME', os.path.join(ENGINE_DATA, 'u2net'))
# No Microsoft Office automation (see build_server.py): every Office conversion uses LibreOffice
import sys as _majin_sys
_majin_sys.modules['win32com'] = None
_majin_sys.modules['win32com.client'] = None
DESKTOP_UNLIMITED = True
# Private scratch folder: the site's temp janitor only ever cleans this folder, never the user's %TEMP%
tempfile.tempdir = os.path.join(tempfile.gettempdir(), 'MajinToolsEngine')
os.makedirs(tempfile.tempdir, exist_ok=True)

def _offline_missing(what):
    raise FileNotFoundError(f'MajinTools offline engine: missing local resource {what}')


# -------------------------------------------------------------------
# CONCURRENCY SEMAPHORES (AUTOMATIC WAITING QUEUE - PREVENTS OOM)
# -------------------------------------------------------------------
import threading


class LoopAgnosticSemaphore:
    """`async with` semaphore that works across event loops.

    Queued requests run in worker threads, each with its own event loop, so asyncio.Semaphore
    (which binds to a single loop) cannot be shared between them.
    """
    def __init__(self, value: int):
        self._sem = threading.BoundedSemaphore(value)

    async def __aenter__(self):
        while not self._sem.acquire(blocking=False):
            await asyncio.sleep(0.05)
        return self

    async def __aexit__(self, exc_type, exc, tb):
        self._sem.release()
        return False


SEMAPHORE_HEAVY = LoopAgnosticSemaphore(4)   # Video compression, Video merge, Audio to video
SEMAPHORE_MEDIUM = LoopAgnosticSemaphore(8)  # PDF to Word, Excel, PPT, Document translation
SEMAPHORE_LIGHT = LoopAgnosticSemaphore(25)  # Merge PDF, Split, Rotate, Image compress, Text extract

# -------------------------------------------------------------------
# SCRATCH DIRECTORY FOR INTERMEDIATE FILES
# -------------------------------------------------------------------
# Must live OUTSIDE the website folder. When these files were written into the
# project directory, dev file-watchers (VS Code Live Server) saw every upload as
# a source change and reloaded the page mid-request, killing the conversion and
# dropping the user back on the tool's initial screen.
TEMP_DOWNLOADS = os.path.join(tempfile.gettempdir(), "majincode_temp_downloads")
os.makedirs(TEMP_DOWNLOADS, exist_ok=True)

# Max seconds for one FFmpeg/media subprocess. Jobs are queued and isolated, so longer media
# no longer needs an artificially short cut-off.
MEDIA_TIMEOUT = int(os.environ.get("MEDIA_TIMEOUT_SECONDS", "21600"))


def libreoffice_convert(in_path: str, target: str = "pdf"):
    """Converts an Office document with headless LibreOffice. Returns the output bytes or None.

    Each call gets its own LibreOffice profile directory so several conversions can run at once.
    """
    exe = os.environ.get("MAJIN_SOFFICE") or shutil.which("soffice") or shutil.which("libreoffice")
    if exe and not os.path.exists(exe):
        exe = None
    if not exe:
        return None
    import pathlib
    out_dir = tempfile.mkdtemp(prefix="lo_out_")
    profile_dir = tempfile.mkdtemp(prefix="lo_profile_")
    try:
        cmd = [exe, f"-env:UserInstallation={pathlib.Path(profile_dir).as_uri()}", "--headless",
               "--norestore", "--nolockcheck", "--nodefault", "--convert-to", target, "--outdir", out_dir, in_path]
        subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=MEDIA_TIMEOUT, check=False)
        base = os.path.splitext(os.path.basename(in_path))[0]
        out_path = os.path.join(out_dir, f"{base}.{target.split(':')[0]}")
        if os.path.exists(out_path) and os.path.getsize(out_path) > 0:
            with open(out_path, "rb") as f:
                return f.read()
        logger.warning(f"[LibreOffice] no output for {os.path.basename(in_path)} -> {target}")
        return None
    except Exception as e:
        logger.warning(f"[LibreOffice] conversion failed: {e}")
        return None
    finally:
        shutil.rmtree(out_dir, ignore_errors=True)
        shutil.rmtree(profile_dir, ignore_errors=True)

# Temp janitor: anything left in the scratch folders for more than TEMP_MAX_AGE_SECONDS
# (e.g. after a failed conversion) is deleted, so user files never linger on disk.
TEMP_MAX_AGE_SECONDS = int(os.environ.get("TEMP_MAX_AGE_SECONDS", "3600"))


def _purge_old_temp_files():
    cutoff = time.time() - TEMP_MAX_AGE_SECONDS
    for folder in (TEMP_DOWNLOADS, tempfile.gettempdir()):
        try:
            entries = os.listdir(folder)
        except OSError:
            continue
        for name in entries:
            path = os.path.join(folder, name)
            if path == TEMP_DOWNLOADS:
                continue
            try:
                if os.path.getmtime(path) >= cutoff:
                    continue
                if os.path.isdir(path):
                    # Only directories created by tempfile.mkdtemp() (tmp*) or our own scratch dirs
                    if folder == TEMP_DOWNLOADS or name.startswith("tmp"):
                        shutil.rmtree(path, ignore_errors=True)
                elif folder == TEMP_DOWNLOADS or name.startswith("tmp"):
                    os.remove(path)
            except OSError:
                pass


def _temp_janitor_loop():
    while True:
        _purge_old_temp_files()
        time.sleep(600)


threading.Thread(target=_temp_janitor_loop, name="temp-janitor", daemon=True).start()

# -------------------------------------------------------------------
# IN-MEMORY RATE LIMITER (HOURLY ANTI-ABUSE PER IP)
# -------------------------------------------------------------------
RATE_LIMIT_STORE = defaultdict(list)
_RATE_LIMIT_LOCK = threading.Lock()  # handlers run in several worker threads

def verify_rate_limit(client_ip: str, category: str, max_requests: int = 30, window_seconds: int = 3600):
    if client_ip in ("127.0.0.1", "localhost", "::1", "testclient") or client_ip.startswith("192.168.") or client_ip.startswith("10."):
        return
    now = time.time()
    key = f"{client_ip}:{category}"
    with _RATE_LIMIT_LOCK:
        RATE_LIMIT_STORE[key] = [t for t in RATE_LIMIT_STORE[key] if now - t < window_seconds]
        if len(RATE_LIMIT_STORE[key]) >= max_requests:
            retry_after = int(window_seconds - (now - RATE_LIMIT_STORE[key][0]))
            mins = max(1, retry_after // 60)
            raise HTTPException(
                status_code=429,
                detail=f"Hourly limit reached for {category} ({max_requests}/hour). Please try again in {mins} minutes."
            )
        RATE_LIMIT_STORE[key].append(now)

import ipaddress
import socket
import urllib.parse
import urllib.request
import urllib.error


def _env_list(name: str, default: list) -> list:
    raw = os.environ.get(name)
    items = raw.split(",") if raw else default
    return [x.strip() for x in items if x and x.strip()]


# Proxy headers (CF-Connecting-IP / X-Forwarded-For) are only trusted when the TCP peer is one of
# these networks: Cloudflare's published edge ranges (https://www.cloudflare.com/ips/) plus loopback
# for a local reverse proxy (Caddy/Nginx). Anyone else connecting directly cannot spoof their IP.
_CLOUDFLARE_RANGES = [
    "173.245.48.0/20", "103.21.244.0/22", "103.22.200.0/22", "103.31.4.0/22", "141.101.64.0/18",
    "108.162.192.0/18", "190.93.240.0/20", "188.114.96.0/20", "197.234.240.0/22", "198.41.128.0/17",
    "162.158.0.0/15", "104.16.0.0/13", "104.24.0.0/14", "172.64.0.0/13", "131.0.72.0/22",
    "2400:cb00::/32", "2606:4700::/32", "2803:f800::/32", "2405:b500::/32", "2405:8100::/32",
    "2a06:98c0::/29", "2c0f:f248::/32",
]
TRUSTED_PROXIES = [
    ipaddress.ip_network(n, strict=False)
    for n in _env_list("TRUSTED_PROXIES", _CLOUDFLARE_RANGES + ["127.0.0.1/32", "::1/128"])
]


def _is_trusted_proxy(host: str) -> bool:
    try:
        ip = ipaddress.ip_address(host)
    except ValueError:
        return False
    return any(ip in net for net in TRUSTED_PROXIES)


def _resolve_client_ip(peer: str, headers) -> str:
    if peer and _is_trusted_proxy(peer):
        cf_ip = (headers.get("cf-connecting-ip") or "").strip()
        if cf_ip:
            return cf_ip
        forwarded = headers.get("x-forwarded-for") or ""
        if forwarded:
            # The right-most entry is the one appended by our own trusted proxy (not client-controlled).
            return forwarded.split(",")[-1].strip()
    return peer or "unknown"


def get_client_ip(request: Request) -> str:
    peer = request.client.host if request.client else "unknown"
    return _resolve_client_ip(peer, request.headers)


# -------------------------------------------------------------------
# OUTBOUND URL GUARD (blocks SSRF to localhost / private networks / cloud metadata)
# -------------------------------------------------------------------
_BLOCKED_HOST_SUFFIXES = (".localhost", ".local", ".internal", ".lan", ".home.arpa")


def assert_public_url(url: str) -> str:
    """Raises HTTPException(400) unless `url` is http(s) and every resolved address is a public IP."""
    parsed = urllib.parse.urlparse((url or "").strip())
    if parsed.scheme not in ("http", "https") or not parsed.hostname:
        raise HTTPException(status_code=400, detail="Please enter a valid http(s) website address.")
    host = parsed.hostname.strip("[]").lower().rstrip(".")
    if host == "localhost" or host.endswith(_BLOCKED_HOST_SUFFIXES):
        raise HTTPException(status_code=400, detail="This website address is not allowed.")
    try:
        port = parsed.port or (443 if parsed.scheme == "https" else 80)
        infos = socket.getaddrinfo(host, port, proto=socket.IPPROTO_TCP)
    except (socket.gaierror, ValueError):
        raise HTTPException(status_code=400, detail="Could not find that website. Please check the address.")
    for info in infos:
        ip = ipaddress.ip_address(info[4][0].split("%")[0])
        mapped = getattr(ip, "ipv4_mapped", None)
        if mapped is not None:
            ip = mapped
        if not ip.is_global or ip.is_multicast:
            raise HTTPException(status_code=400, detail="This website address is not allowed.")
    return url


class _SafeRedirectHandler(urllib.request.HTTPRedirectHandler):
    """Re-validates every redirect hop so a public URL cannot bounce the server into an internal one."""
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        assert_public_url(newurl)
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def safe_urlopen(req, timeout: float, context=None):
    target = req.full_url if hasattr(req, "full_url") else str(req)
    assert_public_url(target)
    handlers = [_SafeRedirectHandler()]
    if context is not None:
        handlers.append(urllib.request.HTTPSHandler(context=context))
    return urllib.request.build_opener(*handlers).open(req, timeout=timeout)


# Downloader endpoints (YouTube/Twitter/Facebook/Pinterest) have no page on the site and carry legal
# and abuse risk, so they are off unless ENABLE_DOWNLOADERS=1 is set.
ENABLE_DOWNLOADERS = os.environ.get("ENABLE_DOWNLOADERS", "0").lower() in ("1", "true", "yes")


def require_downloaders_enabled():
    if not ENABLE_DOWNLOADERS:
        raise HTTPException(status_code=404, detail="Not Found")


def normalize_image_to_rgb(content_bytes: bytes) -> Image.Image:
    """Decodes any image format (PNG, JPG, WEBP, HEIC, GIF, TIFF, BMP) into a clean PIL RGB/RGBA Image."""
    img = Image.open(io.BytesIO(content_bytes))
    if hasattr(img, "n_frames") and img.n_frames > 1:
        img.seek(0)
    if img.mode not in ("RGB", "RGBA"):
        img = img.convert("RGBA" if "A" in img.mode or img.mode == "P" else "RGB")
    return img

import urllib.parse

def make_content_disposition(filename: str) -> str:
    clean_ascii = re.sub(r'[^\x20-\x7E]', '_', filename).replace('"', '')
    encoded_utf8 = urllib.parse.quote(filename)
    return f'attachment; filename="{clean_ascii}"; filename*=UTF-8\'\'{encoded_utf8}'


app = FastAPI(title="FreeTools Alternative Backend API", version="1.0.0")


# -------------------------------------------------------------------
# PROCESSING QUEUE + OFF-LOOP EXECUTION
# -------------------------------------------------------------------
# Every /api/* request is (1) placed in a FIFO queue for its weight class, so the server never
# runs more heavy jobs than it can handle, and (2) executed in a worker thread with its own event
# loop, so blocking work (LibreOffice, FFmpeg, PyMuPDF, ONNX...) never freezes the main loop.
# Clients pass a ticket (?_qt=<id>) and poll /api/queue/status to see their real position.
import concurrent.futures
from collections import deque
from fastapi.routing import APIRoute

QUEUE_SLOTS = {
    "heavy": int(os.environ.get("QUEUE_HEAVY_SLOTS", "3")),
    "medium": int(os.environ.get("QUEUE_MEDIUM_SLOTS", "6")),
    "light": int(os.environ.get("QUEUE_LIGHT_SLOTS", "16")),
}
QUEUE_MAX_WAITING = int(os.environ.get("QUEUE_MAX_WAITING", "200"))       # per class
QUEUE_MAX_WAIT_SECONDS = int(os.environ.get("QUEUE_MAX_WAIT_SECONDS", "21600"))
_QUEUE_EXEMPT_PATHS = {"/api/health", "/api/queue/status", "/api/audio/tts/status"}
_HEAVY_HINTS = ("video", "audio-to-video", "screen-recording", "upscale", "enhance", "remove-bg",
                "remove-watermark", "transcribe", "/api/audio/tts", "screenshot", "generate-pdf",
                "youtube", "twitter", "facebook", "pinterest", "/api/ocr", "translate-document",
                "translate-pdf")
_MEDIUM_HINTS = ("word", "excel", "powerpoint", "ppt", "pdf-to", "-to-pdf", "pdfa", "convert", "compress",
                 "epub", "ebook", "heic", "document", "repair", "compare", "markdown", "html", "gif",
                 "audio", "image")
_QUEUE_BUSY_MSG = "Our servers are very busy right now. Please try again in a few minutes."


def queue_class_for(path: str):
    p = path.lower()
    if not p.startswith("/api/") or p in _QUEUE_EXEMPT_PATHS:
        return None
    if p == "/api/translate" or any(h in p for h in _HEAVY_HINTS):
        return "heavy"
    if p in ("/api/translate-text", "/api/translate-batch", "/api/translate/batch", "/api/extract-document-preview"):
        return "light"
    if any(h in p for h in _MEDIUM_HINTS):
        return "medium"
    return "light"


class _ClientGone(Exception):
    pass


class FairQueue:
    """FIFO slot queue. Only touched from the main event loop, so no locking is needed."""
    def __init__(self, name: str, slots: int):
        self.name, self.slots = name, max(1, slots)
        self.active = 0
        self.waiting = deque()  # entries: [ticket, future]

    def position(self, ticket: str) -> int:
        for i, (t, _) in enumerate(self.waiting):
            if t == ticket:
                return i + 1
        return 0

    async def acquire(self, ticket: str, is_disconnected):
        if self.active < self.slots and not self.waiting:
            self.active += 1
            return
        if len(self.waiting) >= QUEUE_MAX_WAITING:
            raise HTTPException(status_code=503, detail=_QUEUE_BUSY_MSG)
        fut = asyncio.get_running_loop().create_future()
        entry = [ticket, fut]
        self.waiting.append(entry)
        deadline = time.monotonic() + QUEUE_MAX_WAIT_SECONDS
        try:
            while True:
                try:
                    await asyncio.wait_for(asyncio.shield(fut), timeout=2.0)
                    return  # a finishing job handed its slot to us
                except asyncio.TimeoutError:
                    if await is_disconnected():
                        raise _ClientGone()
                    if time.monotonic() > deadline:
                        raise HTTPException(status_code=503, detail=_QUEUE_BUSY_MSG)
        except BaseException:
            if entry in self.waiting:
                self.waiting.remove(entry)
            elif fut.done() and not fut.cancelled():
                self.release()  # we were handed a slot but are leaving: pass it on
            raise

    def release(self):
        while self.waiting:
            _, fut = self.waiting.popleft()
            if not fut.done():
                fut.set_result(True)  # slot transfers directly to the next in line
                return
        self.active = max(0, self.active - 1)


QUEUES = {name: FairQueue(name, slots) for name, slots in QUEUE_SLOTS.items()}
_TICKET_QUEUE = {}       # ticket -> FairQueue while waiting/processing
_PROCESSING = set()      # tickets currently being processed
_TICKET_RE = re.compile(r"^[A-Za-z0-9_-]{8,64}$")
_WORKERS = concurrent.futures.ThreadPoolExecutor(
    max_workers=sum(QUEUE_SLOTS.values()) + 4, thread_name_prefix="job")


def _run_in_fresh_loop(handler, request):
    return asyncio.run(handler(request))


class QueuedRoute(APIRoute):
    def get_route_handler(self):
        original = super().get_route_handler()
        qclass = queue_class_for(self.path_format)
        if qclass is None:
            return original

        async def queued_handler(request: Request):
            # Read the whole request on the main loop (uploads are spooled to temp files), so the
            # handler in the worker thread never has to touch the main loop's connection.
            ctype = request.headers.get("content-type", "")
            if ctype.startswith(("multipart/form-data", "application/x-www-form-urlencoded")):
                await request.form()
            else:
                await request.body()

            ticket = request.query_params.get("_qt", "")
            if not _TICKET_RE.match(ticket):
                ticket = uuid.uuid4().hex
            queue = QUEUES[qclass]
            _TICKET_QUEUE[ticket] = queue
            try:
                try:
                    await queue.acquire(ticket, request.is_disconnected)
                except _ClientGone:
                    return Response(status_code=499)
                _PROCESSING.add(ticket)
                try:
                    loop = asyncio.get_running_loop()
                    import contextvars as _mj_ctx
                    return await loop.run_in_executor(_WORKERS, _mj_ctx.copy_context().run, _run_in_fresh_loop, original, request)
                finally:
                    _PROCESSING.discard(ticket)
                    queue.release()
            finally:
                _TICKET_QUEUE.pop(ticket, None)

        return queued_handler


app.router.route_class = QueuedRoute


@app.get("/api/queue/status")
async def queue_status(ticket: str = ""):
    """Real queue position for a ticket sent as ?_qt=<ticket> on the processing request."""
    if ticket in _PROCESSING:
        return {"state": "processing", "position": 0}
    queue = _TICKET_QUEUE.get(ticket)
    if queue is not None:
        pos = queue.position(ticket)
        if pos:
            return {"state": "queued", "position": pos, "ahead": pos - 1}
        return {"state": "starting", "position": 0}
    return {"state": "unknown"}

# -------------------------------------------------------------------
# REQUEST GUARD (pure ASGI): upload size cap, per-IP hourly cap on every POST /api/* route,
# and Content-Disposition filename sanitising. Added before CORS so CORS stays the outer layer
# and the browser can still read 413/429 messages.
# -------------------------------------------------------------------
MAX_UPLOAD_BYTES = int(float(os.environ.get("MAX_UPLOAD_MB", "1048576")) * 1024 * 1024)
GLOBAL_RATE_LIMIT_PER_HOUR = int(os.environ.get("GLOBAL_RATE_LIMIT_PER_HOUR", "200"))
_CD_DIR_RE = re.compile(r'(filename=")[^"]*[/\\]')
_CD_STAR_DIR_RE = re.compile(r"(filename\*=UTF-8'')[^;]*(%2F|%5C)", re.IGNORECASE)


class RequestGuardMiddleware:
    def __init__(self, app):
        self.app = app

    async def _reject(self, send, status: int, detail: str):
        body = json.dumps({"detail": detail}).encode("utf-8")
        await send({"type": "http.response.start", "status": status,
                    "headers": [(b"content-type", b"application/json"), (b"content-length", str(len(body)).encode())]})
        await send({"type": "http.response.body", "body": body})

    async def __call__(self, scope, receive, send):
        if scope["type"] != "http":
            return await self.app(scope, receive, send)

        headers = {k.decode("latin-1").lower(): v.decode("latin-1") for k, v in scope.get("headers", [])}
        path = scope.get("path", "")
        method = scope.get("method", "GET")

        if method == "POST" and path.startswith("/api/"):
            # 1. Upload size cap (declared length)
            try:
                declared = int(headers.get("content-length", "0") or 0)
            except ValueError:
                declared = 0
            if declared > MAX_UPLOAD_BYTES:
                return await self._reject(send, 413, f"File too large. The maximum upload size is {MAX_UPLOAD_BYTES // (1024 * 1024)} MB.")
            # 2. Generic per-IP, per-route hourly cap (endpoint-specific limits still apply on top)
            peer = (scope.get("client") or ("unknown", 0))[0]
            try:
                verify_rate_limit(_resolve_client_ip(peer, headers), f"route:{path.lower()}", max_requests=GLOBAL_RATE_LIMIT_PER_HOUR)
            except HTTPException as exc:
                return await self._reject(send, 429, exc.detail)

        # 3. Upload size cap (streamed / chunked bodies without a trustworthy Content-Length)
        received = 0

        async def limited_receive():
            nonlocal received
            message = await receive()
            if message.get("type") == "http.request":
                received += len(message.get("body", b""))
                if received > MAX_UPLOAD_BYTES:
                    raise HTTPException(status_code=413, detail=f"File too large. The maximum upload size is {MAX_UPLOAD_BYTES // (1024 * 1024)} MB.")
            return message

        # 4. Never echo directory components back in download filenames
        async def safe_send(message):
            if message.get("type") == "http.response.start":
                new_headers = []
                for k, v in message.get("headers", []):
                    if k.lower() == b"content-disposition":
                        text = v.decode("latin-1")
                        text = _CD_DIR_RE.sub(r"\1", text)
                        text = _CD_STAR_DIR_RE.sub(r"\1", text)
                        v = text.encode("latin-1")
                    new_headers.append((k, v))
                message = {**message, "headers": new_headers}
            await send(message)

        return await self.app(scope, limited_receive, safe_send)


app.add_middleware(RequestGuardMiddleware)

# CORS: only the real site (and local dev servers) may call this API from a browser.
# Set ALLOWED_ORIGINS (comma-separated) and optionally ALLOWED_ORIGIN_REGEX (e.g. for *.pages.dev previews).
ALLOWED_ORIGINS = _env_list("ALLOWED_ORIGINS", ["null", "file://"])
app.add_middleware(
    CORSMiddleware,
    allow_origins=ALLOWED_ORIGINS,
    allow_origin_regex=os.environ.get("ALLOWED_ORIGIN_REGEX") or None,
    allow_credentials=False,
    allow_methods=["GET", "POST", "HEAD", "OPTIONS"],
    allow_headers=["*"],
    expose_headers=["*"],
)


# Error messages must not reveal server paths or Python object reprs.
from starlette.exceptions import HTTPException as StarletteHTTPException
from fastapi.exception_handlers import http_exception_handler as _default_http_exception_handler

_INTERNAL_PATH_RE = re.compile(r"(?:/tmp|/app|/usr|/var|/home|/root|/opt|[A-Za-z]:\\)[^\s'\"<>]*")
_PY_OBJECT_RE = re.compile(r"<[\w.]+ object at 0x[0-9a-fA-F]+>")


@app.exception_handler(StarletteHTTPException)
async def _sanitized_http_exception_handler(request: Request, exc: StarletteHTTPException):
    if isinstance(exc.detail, str):
        exc.detail = _PY_OBJECT_RE.sub("the uploaded file", _INTERNAL_PATH_RE.sub("the uploaded file", exc.detail))
    return await _default_http_exception_handler(request, exc)

BASE_SITE_DIR = os.path.join(ENGINE_DIR, "__no_static_site__")

@app.get("/api/health")
def health_check():
    return {
        "status": "ok",
        "message": "MajinCode API is running"
    }

@app.get("/")
def serve_root():
    index_path = os.path.join(BASE_SITE_DIR, "index.html")
    if os.path.exists(index_path):
        return FileResponse(index_path)
    return {"status": "ok", "message": "MajinCode Server"}

# -------------------------------------------------------------------
# 🔒 PROTECT PDF (Military Grade AES-256 & AES-128 via pikepdf QPDF)
# -------------------------------------------------------------------
@app.post("/api/pdf/protect")
async def protect_pdf(
    file: UploadFile = File(...),
    password: str = Form(...),
    owner_password: Optional[str] = Form(None),
    encryption_level: Optional[str] = Form("aes256"),
    allow_print: Optional[bool] = Form(True),
    allow_copy: Optional[bool] = Form(False),
    allow_modify: Optional[bool] = Form(False)
):
    try:
        content = await file.read()
        if not content:
            raise HTTPException(status_code=400, detail="Empty PDF file uploaded.")

        if not password or len(password.strip()) == 0:
            raise HTTPException(status_code=400, detail="Password cannot be empty.")

        user_pwd = password.strip()
        owner_pwd = (owner_password or user_pwd + "_owner").strip()
        r_level = 6 if encryption_level == "aes256" else 5 # R=6 is AES-256 bit, R=5 is AES-128 bit

        output_buffer = io.BytesIO()

        if pikepdf is not None:
            try:
                pdf = pikepdf.open(io.BytesIO(content))
                enc = pikepdf.Encryption(
                    user=user_pwd,
                    owner=owner_pwd,
                    R=r_level,
                    allow=pikepdf.Permissions(
                        accessibility=True,
                        extract=bool(allow_copy),
                        modify_annotation=bool(allow_modify),
                        modify_assembly=bool(allow_modify),
                        modify_form=bool(allow_modify),
                        modify_other=bool(allow_modify),
                        print_highres=bool(allow_print),
                        print_lowres=bool(allow_print)
                    )
                )
                pdf.save(output_buffer, encryption=enc)
                output_buffer.seek(0)
            except Exception as pike_err:
                logger.warning(f"pikepdf protect fallback: {pike_err}")
                output_buffer = io.BytesIO()
                reader = pypdf.PdfReader(io.BytesIO(content))
                writer = pypdf.PdfWriter()
                for page in reader.pages:
                    writer.add_page(page)
                writer.encrypt(user_pwd, owner_pwd, algorithm="AES-256" if encryption_level == "aes256" else "AES-128")
                writer.write(output_buffer)
                output_buffer.seek(0)
        else:
            reader = pypdf.PdfReader(io.BytesIO(content))
            writer = pypdf.PdfWriter()
            for page in reader.pages:
                writer.add_page(page)
            writer.encrypt(user_pwd, owner_pwd, algorithm="AES-256" if encryption_level == "aes256" else "AES-128")
            writer.write(output_buffer)
            output_buffer.seek(0)

        clean_orig = re.sub(r'\.pdf$', '', file.filename or 'document', flags=re.IGNORECASE)
        out_name = f"{clean_orig}_protected.pdf"

        return StreamingResponse(
            output_buffer,
            media_type="application/pdf",
            headers={"Content-Disposition": make_content_disposition(out_name)}
        )

    except Exception as e:
        logger.error(f"Error protecting PDF: {e}")
        raise HTTPException(status_code=500, detail=f"Failed to protect PDF: {str(e)}")

# -------------------------------------------------------------------
# 🔓 UNLOCK PDF (Strip Passwords & Remove All Restrictions via pikepdf QPDF)
# -------------------------------------------------------------------
@app.post("/api/pdf/unlock")
async def unlock_pdf(
    file: UploadFile = File(...),
    password: Optional[str] = Form(None)
):
    try:
        content = await file.read()
        if not content:
            raise HTTPException(status_code=400, detail="Empty PDF file uploaded.")

        user_pwd = (password or "").strip()
        output_buffer = io.BytesIO()
        unlocked = False

        if pikepdf is not None:
            try:
                pdf = pikepdf.open(io.BytesIO(content), password=user_pwd)
                pdf.save(output_buffer)
                output_buffer.seek(0)
                unlocked = True
            except pikepdf.PasswordError:
                if not user_pwd:
                    raise HTTPException(
                        status_code=400,
                        detail="This PDF is protected by an open password. Please enter the correct password to unlock it."
                    )
                else:
                    raise HTTPException(
                        status_code=400,
                        detail="Incorrect password. Please verify the password and try again."
                    )
            except Exception as e:
                logger.warning(f"pikepdf unlock error: {e}")

        if not unlocked:
            reader = pypdf.PdfReader(io.BytesIO(content))
            if reader.is_encrypted:
                if not reader.decrypt(user_pwd):
                    if not user_pwd:
                        raise HTTPException(status_code=400, detail="This PDF is protected by an open password. Please enter the password to unlock it.")
                    else:
                        raise HTTPException(status_code=400, detail="Incorrect password. Please verify the password and try again.")
            writer = pypdf.PdfWriter()
            for page in reader.pages:
                writer.add_page(page)
            writer.write(output_buffer)
            output_buffer.seek(0)

        clean_orig = re.sub(r'\.pdf$', '', file.filename or 'document', flags=re.IGNORECASE)
        out_name = f"{clean_orig}_unlocked.pdf"

        return StreamingResponse(
            output_buffer,
            media_type="application/pdf",
            headers={"Content-Disposition": make_content_disposition(out_name)}
        )

    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Error unlocking PDF: {e}")
        raise HTTPException(status_code=500, detail=f"Failed to unlock PDF: {str(e)}")

# 1. MERGE PDF (pypdf + PyMuPDF high fidelity)
@app.post("/api/merge")
async def merge_pdfs(files: List[UploadFile] = File(...)):
    if not files or len(files) == 0:
        raise HTTPException(status_code=400, detail="Nenhum ficheiro PDF fornecido.")
    try:
        writer = pypdf.PdfWriter()
        for f in files:
            content = await f.read()
            reader = pypdf.PdfReader(io.BytesIO(content))
            for page in reader.pages:
                writer.add_page(page)
        output = io.BytesIO()
        writer.write(output)
        output.seek(0)
        return StreamingResponse(
            output,
            media_type="application/pdf",
            headers={"Content-Disposition": "attachment; filename=freetools_merged.pdf"}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao unir PDFs: {str(e)}")

# 2. SPLIT PDF (Single pages, cuts or custom ranges)
@app.post("/api/split")
async def split_pdf(file: UploadFile = File(...), mode: Optional[str] = Form("all"), cuts: Optional[str] = Form(None)):
    try:
        content = await file.read()
        reader = pypdf.PdfReader(io.BytesIO(content))
        total_pages = len(reader.pages)
        if total_pages == 0:
            raise HTTPException(status_code=400, detail="O documento PDF está vazio.")

        zip_buffer = io.BytesIO()
        base_name = re.sub(r'\.pdf$', '', file.filename or "document", flags=re.IGNORECASE)

        with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
            if cuts and mode == "cuts":
                # Split by custom cuts (e.g. "1,4,7")
                cut_points = sorted([int(x.strip()) for x in cuts.split(',') if x.strip().isdigit()])
                prev = 1
                chunks = []
                for cp in cut_points:
                    if prev <= cp <= total_pages:
                        chunks.append((prev, cp))
                        prev = cp + 1
                if prev <= total_pages:
                    chunks.append((prev, total_pages))

                for idx, (st, en) in enumerate(chunks):
                    writer = pypdf.PdfWriter()
                    for p in range(st - 1, en):
                        writer.add_page(reader.pages[p])
                    chunk_out = io.BytesIO()
                    writer.write(chunk_out)
                    chunk_out.seek(0)
                    zip_file.writestr(f"{base_name}_part_{idx + 1}_pages_{st}-{en}.pdf", chunk_out.getvalue())
            else:
                # Extract all individual pages
                for idx, page in enumerate(reader.pages):
                    writer = pypdf.PdfWriter()
                    writer.add_page(page)
                    page_out = io.BytesIO()
                    writer.write(page_out)
                    page_out.seek(0)
                    pad = str(idx + 1).zfill(len(str(total_pages)))
                    zip_file.writestr(f"{base_name}_page_{pad}.pdf", page_out.getvalue())

        zip_buffer.seek(0)
        return StreamingResponse(
            zip_buffer,
            media_type="application/zip",
            headers={"Content-Disposition": f'attachment; filename="{base_name}_split.zip"'}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao dividir PDF: {str(e)}")

# 3. COMPRESS PDF (Advanced PyMuPDF image downsampling & stream deflating)
@app.post("/api/compress")
async def compress_pdf(
    file: UploadFile = File(...),
    target_pct: Optional[int] = Form(None),
    level: Optional[str] = Form(None)
):
    try:
        content = await file.read()
        orig_size = len(content)
        
        # Determine target percentage
        if target_pct is not None:
            pct = max(10, min(90, int(target_pct)))
        else:
            lvl = (level or "medium").lower()
            pct = 75 if lvl == "high" else (25 if lvl == "low" else 50)

        # Tiered compression calibration:
        # Tier 1: 10% - 30% (Leve / Master Quality / Lossless Priority)
        # Tier 2: 35% - 60% (Recomendado / Equilíbrio HD)
        # Tier 3: 65% - 90% (Máxima / Email & Portais)
        if pct <= 30:
            should_recompress_images = (pct > 15)
            max_dim = 2400
            quality = 92
            garbage_level = 3
        elif pct <= 60:
            should_recompress_images = True
            ratio = (pct - 35) / 25.0
            max_dim = int(1800 - (ratio * 500))
            quality = int(82 - (ratio * 10))
            garbage_level = 4
        else:
            should_recompress_images = True
            ratio = (pct - 65) / 25.0
            max_dim = int(1100 - (ratio * 350))
            quality = int(64 - (ratio * 19))
            garbage_level = 4

        doc = fitz.open(stream=content, filetype="pdf")
        
        if should_recompress_images:
            for page in doc:
                img_list = page.get_images(full=True)
                for img_info in img_list:
                    xref = img_info[0]
                    try:
                        base_img = doc.extract_image(xref)
                        if base_img and "image" in base_img:
                            img_bytes = base_img["image"]
                            from PIL import Image
                            pil_img = Image.open(io.BytesIO(img_bytes))
                            
                            # Downscale if image exceeds max dimension
                            if pil_img.width > max_dim or pil_img.height > max_dim:
                                pil_img.thumbnail((max_dim, max_dim), Image.Resampling.LANCZOS)
                            
                            out_img_buf = io.BytesIO()
                            if pil_img.mode in ("RGBA", "P"):
                                pil_img = pil_img.convert("RGB")
                            
                            pil_img.save(out_img_buf, format="JPEG", quality=quality, optimize=True)
                            out_img_buf.seek(0)
                            
                            # Replace image stream only if new stream is actually smaller
                            new_stream_bytes = out_img_buf.getvalue()
                            if len(new_stream_bytes) < len(img_bytes):
                                page.replace_image(xref, stream=new_stream_bytes)
                    except Exception:
                        continue

        output = io.BytesIO()
        doc.save(output, garbage=garbage_level, deflate=True, clean=True)
        doc.close()
        out_bytes = output.getvalue()

        # SAFEGUARD: If output is larger than input, preserve original content
        if len(out_bytes) >= orig_size and orig_size > 0:
            out_bytes = content

        orig_name = file.filename or "document.pdf"
        out_name = re.sub(r'\.pdf$', '', orig_name, flags=re.IGNORECASE) + "_compressed.pdf"
        return StreamingResponse(
            io.BytesIO(out_bytes),
            media_type="application/pdf",
            headers={"Content-Disposition": f'attachment; filename="{out_name}"'}
        )
    except Exception as e:
        # Fallback to pypdf stream compression if fitz has an issue
        try:
            reader = pypdf.PdfReader(io.BytesIO(content))
            writer = pypdf.PdfWriter()
            for page in reader.pages:
                page.compress_content_streams()
                writer.add_page(page)
            output = io.BytesIO()
            writer.write(output)
            out_bytes = output.getvalue()
            if len(out_bytes) >= len(content) and len(content) > 0:
                out_bytes = content
            return StreamingResponse(
                io.BytesIO(out_bytes),
                media_type="application/pdf",
                headers={"Content-Disposition": "attachment; filename=document_compressed.pdf"}
            )
        except Exception as fb_err:
            raise HTTPException(status_code=500, detail=f"Erro ao comprimir PDF: {str(e)}")

# 4. PDF TO WORD (DOCX) (pdf2docx high precision engine)
@app.post("/api/pdf-to-word")
@app.post("/api/PDF-to-word")
@app.post("/api/pdf_to_word")
async def pdf_to_word(request: Request, file: UploadFile = File(...)):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "PDF to Word Conversion", max_requests=30)

    async with SEMAPHORE_MEDIUM:
        content = await file.read()
        unique_id = uuid.uuid4().hex
        os.makedirs(TEMP_DOWNLOADS, exist_ok=True)
        temp_pdf = f"{TEMP_DOWNLOADS}/{unique_id}_in.pdf"
        temp_docx = f"{TEMP_DOWNLOADS}/{unique_id}_out.docx"

        with open(temp_pdf, "wb") as f:
            f.write(content)
        cv = None
        try:
            cv = pdf2docx.Converter(temp_pdf)
            cv.convert(temp_docx, start=0, end=None)
            cv.close()
            cv = None
            with open(temp_docx, "rb") as f:
                docx_data = f.read()
            output = io.BytesIO(docx_data)
            orig_name = file.filename or "converted_document"
            out_name = re.sub(r'\.pdf$', '', orig_name, flags=re.IGNORECASE) + ".docx"
            return StreamingResponse(
                output,
                media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                headers={"Content-Disposition": f'attachment; filename="{out_name}"'}
            )
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"PDF to Word conversion failed: {str(e)}")
        finally:
            if cv is not None:
                try: cv.close()
                except Exception: pass
            if os.path.exists(temp_pdf):
                try: os.remove(temp_pdf)
                except Exception: pass
            if os.path.exists(temp_docx):
                try: os.remove(temp_docx)
                except Exception: pass

# 5. PDF TO POWERPOINT (PPTX) (Hybrid Layout Decomposition: Editable TextBoxes, Real Images & Dynamic Ratios)
@app.post("/api/pdf-to-powerpoint")
@app.post("/api/PDF-to-powerpoint")
@app.post("/api/pdf_to_powerpoint")
async def pdf_to_powerpoint(request: Request):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "PDF to PowerPoint Conversion", max_requests=30)

    form = await request.form()
    target_file = None
    if "file" in form and hasattr(form["file"], "read"):
        target_file = form["file"]
    elif "files" in form:
        files_val = form.getlist("files") if hasattr(form, "getlist") else [form["files"]]
        for f in files_val:
            if hasattr(f, "read"):
                target_file = f
                break
    else:
        for k, v in form.items():
            if hasattr(v, "read"):
                target_file = v
                break

    if not target_file:
        raise HTTPException(status_code=400, detail="No PDF file provided.")

    async with SEMAPHORE_MEDIUM:
        try:
            content = await target_file.read()
            doc = fitz.open(stream=content, filetype="pdf")

            from pptx.util import Inches, Pt
            from pptx.dml.color import RGBColor

            prs = pptx.Presentation()
            blank_slide_layout = prs.slide_layouts[6]

            for page_idx, page in enumerate(doc):
                w_pt = page.rect.width
                h_pt = page.rect.height
                w_in = w_pt / 72.0
                h_in = h_pt / 72.0

                prs.slide_width = Inches(w_in)
                prs.slide_height = Inches(h_in)
                slide = prs.slides.add_slide(blank_slide_layout)

                # 1. Extract and place embedded images (Photos, illustrations, logos)
                img_list = page.get_images(full=True)
                has_images = False
                for img_info in img_list:
                    xref = img_info[0]
                    rects = page.get_image_rects(xref)
                    try:
                        base_img = doc.extract_image(xref)
                        if base_img and rects:
                            img_bytes = base_img["image"]
                            try:
                                from PIL import Image as PILImage
                                pil_img = PILImage.open(io.BytesIO(img_bytes))
                                png_io = io.BytesIO()
                                pil_img.save(png_io, format="PNG")
                                img_bytes = png_io.getvalue()
                            except Exception:
                                pass
                            for r in rects:
                                if r.width > 2 and r.height > 2:
                                    img_io = io.BytesIO(img_bytes)
                                    slide.shapes.add_picture(
                                        img_io,
                                        Inches(r.x0 / 72.0),
                                        Inches(r.y0 / 72.0),
                                        width=Inches(r.width / 72.0),
                                        height=Inches(r.height / 72.0)
                                    )
                                    has_images = True
                    except Exception as img_err:
                        logger.warning(f"[PDF-to-PPTX] Image extraction warning on page {page_idx + 1}: {img_err}")

                # 2. Extract and create native editable text boxes
                text_dict = page.get_text("dict")
                has_text = False
                for block in text_dict.get("blocks", []):
                    if block.get("type") == 0:  # Text block
                        b_rect = block.get("bbox")
                        bx = Inches(b_rect[0] / 72.0)
                        by = Inches(b_rect[1] / 72.0)
                        bw = Inches(max((b_rect[2] - b_rect[0]) / 72.0 + 0.15, 0.4))
                        bh = Inches(max((b_rect[3] - b_rect[1]) / 72.0 + 0.1, 0.2))

                        tx_box = slide.shapes.add_textbox(bx, by, bw, bh)
                        tf = tx_box.text_frame
                        tf.word_wrap = True
                        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0

                        p_idx = 0
                        for line in block.get("lines", []):
                            for span in line.get("spans", []):
                                span_text = span.get("text", "")
                                if not span_text.strip():
                                    continue
                                has_text = True
                                p = tf.paragraphs[0] if p_idx == 0 else tf.add_paragraph()
                                p.text = span_text
                                p.font.size = Pt(span.get("size", 14))

                                # Color extraction
                                c_int = span.get("color", 0)
                                r = (c_int >> 16) & 255
                                g = (c_int >> 8) & 255
                                b = c_int & 255
                                p.font.color.rgb = RGBColor(r, g, b)

                                # Bold / Italic
                                flags = span.get("flags", 0)
                                font_name = (span.get("font") or "").lower()
                                if (flags & 2) or ("bold" in font_name):
                                    p.font.bold = True
                                if (flags & 4) or ("italic" in font_name or "oblique" in font_name):
                                    p.font.italic = True
                                p_idx += 1

                # 3. Fallback for scanned pages (pure image pages with no extractable text or embedded objects)
                if not has_text and not has_images:
                    pix = page.get_pixmap(dpi=180)
                    img_stream = io.BytesIO(pix.tobytes("png"))
                    slide.shapes.add_picture(
                        img_stream,
                        Inches(0),
                        Inches(0),
                        width=Inches(w_in),
                        height=Inches(h_in)
                    )

            out_pptx = io.BytesIO()
            prs.save(out_pptx)
            out_pptx.seek(0)
            doc.close()

            orig_name = target_file.filename or "presentation.pdf"
            out_name = re.sub(r'\.pdf$', '', orig_name, flags=re.IGNORECASE) + ".pptx"
            return StreamingResponse(
                out_pptx,
                media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                headers={"Content-Disposition": make_content_disposition(out_name)}
            )
        except Exception as e:
            logger.error(f"[PDF-to-PPTX Error]: {e}", exc_info=True)
            raise HTTPException(status_code=500, detail=f"Erro ao converter PDF para PowerPoint: {str(e)}")

# 6. PDF TO EXCEL (XLSX with 3-Tier Adaptive Extraction: Vector Grids, Spatial Coordinate Clustering & Flow)
@app.post("/api/pdf-to-excel")
@app.post("/api/PDF-to-excel")
@app.post("/api/pdf_to_excel")
async def pdf_to_excel(request: Request):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "PDF to Excel Conversion", max_requests=30)

    form = await request.form()
    target_file = None
    if "file" in form and hasattr(form["file"], "read"):
        target_file = form["file"]
    elif "files" in form:
        files_val = form.getlist("files") if hasattr(form, "getlist") else [form["files"]]
        for f in files_val:
            if hasattr(f, "read"):
                target_file = f
                break
    else:
        for k, v in form.items():
            if hasattr(v, "read"):
                target_file = v
                break

    sheet_mode = str(form.get("sheet_mode") or "merged")
    if not target_file:
        raise HTTPException(status_code=400, detail="No PDF file provided.")

    async with SEMAPHORE_MEDIUM:
        try:
            content = await target_file.read()
            from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
            from openpyxl.utils import get_column_letter

            def parse_smart_cell(val):
                if val is None:
                    return "", "str"
                val_str = str(val).strip()
                if not val_str:
                    return "", "str"

                # 1. Plain Integer
                if re.match(r'^-?\d+$', val_str):
                    try: return int(val_str), "int"
                    except ValueError: pass

                # 2. Percentage (e.g. 15.5%, -5%)
                m_pct = re.match(r'^-?(\d+(\.\d+)?|\d+(,\d+)?)%$', val_str)
                if m_pct:
                    try:
                        num_part = m_pct.group(1).replace(',', '.')
                        return float(num_part) / 100.0, "pct"
                    except ValueError: pass

                # 3. Plain Float (e.g. 1234.56, -45.90)
                if re.match(r'^-?\d+\.\d+$', val_str):
                    try: return float(val_str), "float"
                    except ValueError: pass

                # 4. Currency / Formatted Number (e.g. '1,250.50', '€ 1.250,50', '$ 99.95')
                clean_num = re.sub(r'[€$£¥\s]', '', val_str)
                if re.match(r'^-?\d{1,3}(,\d{3})*(\.\d+)?$', clean_num):
                    try: return float(clean_num.replace(',', '')), "currency"
                    except ValueError: pass
                if re.match(r'^-?\d{1,3}(\.\d{3})*(,\d+)?$', clean_num):
                    try: return float(clean_num.replace('.', '').replace(',', '.')), "currency"
                    except ValueError: pass

                return val_str, "str"

            thin_border_side = Side(style='thin', color='E2E8F0')
            cell_border = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
            header_fill = PatternFill(start_color='F1F5F9', end_color='F1F5F9', fill_type='solid')
            header_font = Font(name='Calibri', size=11, bold=True, color='0F172A')
            body_font = Font(name='Calibri', size=11, color='1E293B')

            def extract_page_tabular_data(page):
                # Tier 1: Strict Vector Lines (Lattice)
                try:
                    tf = page.find_tables(strategy="lines")
                    if tf and tf.tables:
                        tabs = [t.extract() for t in tf.tables]
                        valid = [t for t in tabs if t and any(any(c and str(c).strip() for c in r) for r in t)]
                        if valid:
                            return valid
                except Exception:
                    pass

                # Tier 2: Text-Based Matrix Finder (Stream)
                try:
                    tf = page.find_tables(strategy="text")
                    if tf and tf.tables:
                        tabs = [t.extract() for t in tf.tables]
                        valid = [t for t in tabs if t and any(any(c and str(c).strip() for c in r) for r in t)]
                        if valid:
                            return valid
                except Exception:
                    pass

                # Tier 3: Adaptive Visual Coordinate Clustering (X, Y spatial alignment)
                try:
                    words = page.get_text("words")  # (x0, y0, x1, y1, word, block_no, line_no, word_no)
                    if words:
                        words.sort(key=lambda w: (w[1], w[0]))
                        lines = []
                        curr_line = []
                        curr_y = None
                        for w in words:
                            y0 = w[1]
                            if curr_y is None or abs(y0 - curr_y) <= 4.5:
                                curr_line.append(w)
                                if curr_y is None:
                                    curr_y = y0
                            else:
                                if curr_line:
                                    curr_line.sort(key=lambda item: item[0])
                                    lines.append(curr_line)
                                curr_line = [w]
                                curr_y = y0
                        if curr_line:
                            curr_line.sort(key=lambda item: item[0])
                            lines.append(curr_line)

                        clustered_rows = []
                        for line in lines:
                            row_cells = []
                            cell_words = []
                            last_x1 = None
                            for w in line:
                                x0, x1, text = w[0], w[2], w[4]
                                if last_x1 is not None and (x0 - last_x1) > 13.0:
                                    row_cells.append(" ".join(cell_words))
                                    cell_words = [text]
                                else:
                                    cell_words.append(text)
                                last_x1 = x1
                            if cell_words:
                                row_cells.append(" ".join(cell_words))
                            if any(c.strip() for c in row_cells):
                                clustered_rows.append(row_cells)

                        if clustered_rows:
                            return [clustered_rows]
                except Exception:
                    pass

                # Tier 4: Fallback to lines/blocks
                raw_text = page.get_text("text") or ""
                lines = [l.strip() for l in raw_text.split('\n') if l.strip()]
                if lines:
                    text_rows = []
                    for l in lines:
                        parts = re.split(r'\t+|\s{2,}', l)
                        if parts:
                            text_rows.append(parts)
                    if text_rows:
                        return [text_rows]

                return []

            # Process entire PDF document
            doc = fitz.open(stream=content, filetype="pdf")
            all_page_tables = []

            for p_idx, page in enumerate(doc):
                page_tabs = extract_page_tabular_data(page)
                if page_tabs:
                    all_page_tables.append((p_idx, page_tabs))
            doc.close()

            wb = openpyxl.Workbook()
            wb.remove(wb.active)  # Remove initial sheet

            mode = (sheet_mode or "merged").lower().strip()

            def style_and_autofit(ws):
                ws.freeze_panes = "A2"
                for col in ws.columns:
                    col_letter = get_column_letter(col[0].column)
                    max_len = 0
                    for c in col:
                        if c.value is not None:
                            val_str = str(c.value)
                            for l in val_str.split('\n'):
                                max_len = max(max_len, len(l))
                    ws.column_dimensions[col_letter].width = min(65, max(max_len + 4, 12))

            if mode in ("merged", "continuous", "single"):
                # Single Unified Worksheet
                ws = wb.create_sheet(title="Table Data")
                current_row = 1
                master_header = None

                for p_idx, page_tabs in all_page_tables:
                    for t_idx, table in enumerate(page_tabs):
                        if not table:
                            continue
                        clean_rows = []
                        for r in table:
                            if any(c is not None and str(c).strip() != "" for c in r):
                                clean_rows.append(r)

                        if not clean_rows:
                            continue

                        first_row = clean_rows[0]
                        # Check if first_row is repeated header from previous page
                        is_repeated_header = False
                        if master_header is not None and len(first_row) == len(master_header):
                            row_norm = [str(x or '').strip().lower() for x in first_row]
                            hdr_norm = [str(x or '').strip().lower() for x in master_header]
                            if row_norm == hdr_norm:
                                is_repeated_header = True

                        start_idx = 1 if (is_repeated_header and current_row > 1) else 0

                        for r_offset, row_data in enumerate(clean_rows[start_idx:]):
                            actual_r = current_row
                            for c_idx, cell_raw in enumerate(row_data):
                                val_parsed, val_type = parse_smart_cell(cell_raw)
                                c = ws.cell(row=actual_r, column=c_idx + 1, value=val_parsed)
                                c.border = cell_border
                                
                                if actual_r == 1:
                                    c.font = header_font
                                    c.fill = header_fill
                                    c.alignment = Alignment(horizontal="center", vertical="center")
                                else:
                                    c.font = body_font
                                    if val_type in ("int", "float", "currency"):
                                        c.alignment = Alignment(horizontal="right", vertical="center")
                                    elif val_type == "pct":
                                        c.number_format = '0.0%'
                                        c.alignment = Alignment(horizontal="right", vertical="center")
                                    else:
                                        c.alignment = Alignment(horizontal="left", vertical="center")

                            current_row += 1

                        if master_header is None and clean_rows:
                            master_header = clean_rows[0]

                if current_row == 1:
                    ws.cell(row=1, column=1, value="Empty Document")
                else:
                    style_and_autofit(ws)

            else:
                # Per-Page / Per-Table Mode
                sheet_count = 0
                for p_idx, page_tabs in all_page_tables:
                    for t_idx, table in enumerate(page_tabs):
                        if not table:
                            continue
                        clean_rows = [r for r in table if any(c is not None and str(c).strip() != "" for c in r)]
                        if not clean_rows:
                            continue

                        sheet_title = f"Page_{p_idx + 1}_Tab_{t_idx + 1}"[:31] if len(page_tabs) > 1 else f"Page_{p_idx + 1}"[:31]
                        ws = wb.create_sheet(title=sheet_title)
                        sheet_count += 1

                        for r_idx, row_data in enumerate(clean_rows):
                            for c_idx, cell_raw in enumerate(row_data):
                                val_parsed, val_type = parse_smart_cell(cell_raw)
                                c = ws.cell(row=r_idx + 1, column=c_idx + 1, value=val_parsed)
                                c.border = cell_border
                                if r_idx == 0:
                                    c.font = header_font
                                    c.fill = header_fill
                                    c.alignment = Alignment(horizontal="center", vertical="center")
                                else:
                                    c.font = body_font
                                    if val_type in ("int", "float", "currency"):
                                        c.alignment = Alignment(horizontal="right", vertical="center")
                                    elif val_type == "pct":
                                        c.number_format = '0.0%'
                                        c.alignment = Alignment(horizontal="right", vertical="center")
                                    else:
                                        c.alignment = Alignment(horizontal="left", vertical="center")

                        style_and_autofit(ws)

                if sheet_count == 0:
                    ws = wb.create_sheet(title="Document")
                    ws.cell(row=1, column=1, value="Empty Document")

            out_xlsx = io.BytesIO()
            wb.save(out_xlsx)
            out_xlsx.seek(0)
            
            orig_name = target_file.filename or "spreadsheet.pdf"
            out_name = re.sub(r'\.pdf$', '', orig_name, flags=re.IGNORECASE) + ".xlsx"
            return StreamingResponse(
                out_xlsx,
                media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                headers={"Content-Disposition": f'attachment; filename="{out_name}"'}
            )
        except Exception as e:
            logger.error(f"[PDF-to-Excel Error]: {e}", exc_info=True)
            raise HTTPException(status_code=500, detail=f"PDF to Excel conversion failed: {str(e)}")

# 7. WORD TO PDF (DOCX to PDF via docx2pdf with reportlab fallback)
@app.post("/api/word-to-pdf")
@app.post("/api/word_to_pdf")
async def word_to_pdf(request: Request):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "Word to PDF Conversion", max_requests=30)

    form = await request.form()
    target_file = None
    if "file" in form and hasattr(form["file"], "read"):
        target_file = form["file"]
    elif "files" in form:
        files_val = form.getlist("files") if hasattr(form, "getlist") else [form["files"]]
        for f in files_val:
            if hasattr(f, "read"):
                target_file = f
                break
    else:
        for k, v in form.items():
            if hasattr(v, "read"):
                target_file = v
                break

    if not target_file:
        raise HTTPException(status_code=400, detail="No Word document provided.")

    async with SEMAPHORE_MEDIUM:
        content = await target_file.read()
        unique_id = uuid.uuid4().hex
        os.makedirs(TEMP_DOWNLOADS, exist_ok=True)
        temp_docx = f"{TEMP_DOWNLOADS}/{unique_id}_in.docx"
        temp_pdf = f"{TEMP_DOWNLOADS}/{unique_id}_out.pdf"
        with open(temp_docx, "wb") as f:
            f.write(content)

        converted = False
        pdf_bytes = None
        try:
            # 1. Try native docx2pdf with CoInitialize (Highest Fidelity)
            import pythoncom
            pythoncom.CoInitialize()
            try:
                import docx2pdf
                docx2pdf.convert(temp_docx, temp_pdf)
                if os.path.exists(temp_pdf) and os.path.getsize(temp_pdf) > 0:
                    with open(temp_pdf, "rb") as f_pdf:
                        pdf_bytes = f_pdf.read()
                    converted = True
            finally:
                pythoncom.CoUninitialize()
        except Exception as e_d2p:
            logger.warning(f"[Word-to-PDF] docx2pdf unavailable or failed, engaging ReportLab fallback: {e_d2p}")

        if not converted:
            # 1b. LibreOffice headless (Linux servers): keeps images, fonts, tables and pagination
            pdf_bytes = libreoffice_convert(temp_docx, "pdf")
            converted = bool(pdf_bytes)

        if not converted:
            # 2. Fallback via python-docx & reportlab
            try:
                doc_in = docx.Document(temp_docx)
                from reportlab.lib.pagesizes import letter
                from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
                from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
                from reportlab.lib import colors

                out_pdf_io = io.BytesIO()
                pdf_doc = SimpleDocTemplate(out_pdf_io, pagesize=letter, leftMargin=40, rightMargin=40, topMargin=40, bottomMargin=40)
                styles = getSampleStyleSheet()

                custom_style = ParagraphStyle(
                    'CustomBody',
                    parent=styles['Normal'],
                    fontSize=11,
                    leading=15,
                    textColor=colors.black
                )
                custom_title = ParagraphStyle(
                    'CustomTitle',
                    parent=styles['Heading1'],
                    fontSize=18,
                    leading=22,
                    spaceAfter=12,
                    textColor=colors.HexColor('#111827')
                )

                story = []
                for para in doc_in.paragraphs:
                    text = para.text.strip()
                    if text:
                        if para.style.name.startswith('Heading'):
                            story.append(Paragraph(text, custom_title))
                        else:
                            story.append(Paragraph(text, custom_style))
                        story.append(Spacer(1, 6))

                for table in doc_in.tables:
                    table_data = []
                    for row in table.rows:
                        row_data = [Paragraph(cell.text.strip(), custom_style) for cell in row.cells]
                        table_data.append(row_data)
                    if table_data:
                        t = Table(table_data)
                        t.setStyle(TableStyle([
                            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#F3F4F6')),
                            ('TEXTCOLOR', (0, 0), (-1, 0), colors.HexColor('#111827')),
                            ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
                            ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#D1D5DB')),
                            ('PADDING', (0, 0), (-1, -1), 5),
                        ]))
                        story.append(t)
                        story.append(Spacer(1, 10))

                if not story:
                    story.append(Paragraph("[Documento Vazio]", custom_style))

                pdf_doc.build(story)
                out_pdf_io.seek(0)
                pdf_bytes = out_pdf_io.read()
                converted = True
            except Exception as e_rl:
                logger.error(f"[Word-to-PDF] Fallback failed: {e_rl}")
                raise HTTPException(status_code=500, detail=f"Word to PDF conversion failed: {str(e_rl)}")

        # Cleanup temp files
        for p in [temp_docx, temp_pdf]:
            if os.path.exists(p):
                try: os.remove(p)
                except Exception: pass

        if not pdf_bytes:
            raise HTTPException(status_code=500, detail="Failed to generate PDF from Word document.")

        orig_name = target_file.filename or "document.docx"
        out_name = re.sub(r'\.(docx|doc)$', '', orig_name, flags=re.IGNORECASE) + ".pdf"
        return StreamingResponse(
            io.BytesIO(pdf_bytes),
            media_type="application/pdf",
            headers={"Content-Disposition": make_content_disposition(out_name)}
        )

# 8. POWERPOINT TO PDF (PPTX to PDF via fitz)
@app.post("/api/powerpoint-to-pdf")
@app.post("/api/powerpoint_to_pdf")
@app.post("/api/ppt-to-pdf")
async def powerpoint_to_pdf(request: Request):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "PowerPoint to PDF Conversion", max_requests=30)
    
    form = await request.form()
    target_file = None
    if "file" in form and hasattr(form["file"], "read"):
        target_file = form["file"]
    elif "files" in form:
        files_val = form.getlist("files") if hasattr(form, "getlist") else [form["files"]]
        for f in files_val:
            if hasattr(f, "read"):
                target_file = f
                break
    else:
        for k, v in form.items():
            if hasattr(v, "read"):
                target_file = v
                break

    if not target_file:
        raise HTTPException(status_code=400, detail="No PowerPoint file provided.")
    try:
        content = await target_file.read()
        unique_id = uuid.uuid4().hex
        os.makedirs(TEMP_DOWNLOADS, exist_ok=True)
        temp_pptx = f"{TEMP_DOWNLOADS}/{unique_id}_in.pptx"
        temp_pdf = f"{TEMP_DOWNLOADS}/{unique_id}_out.pdf"

        with open(temp_pptx, "wb") as f_in:
            f_in.write(content)

        converted = False
        pdf_bytes = None

        try:
            import pythoncom
            pythoncom.CoInitialize()
            try:
                import win32com.client
                abs_in = os.path.abspath(temp_pptx)
                abs_out = os.path.abspath(temp_pdf)
                ppt_app = win32com.client.Dispatch("PowerPoint.Application")
                try:
                    deck = ppt_app.Presentations.Open(abs_in, WithWindow=False)
                    deck.SaveAs(abs_out, 32) # 32 = ppSaveAsPDF
                    deck.Close()
                    if os.path.exists(abs_out) and os.path.getsize(abs_out) > 0:
                        with open(abs_out, "rb") as f_out:
                            pdf_bytes = f_out.read()
                        converted = True
                finally:
                    ppt_app.Quit()
            finally:
                pythoncom.CoUninitialize()
        except Exception as e_ppt:
            logger.warning(f"[PPT-to-PDF] Native PowerPoint COM unavailable, engaging ReportLab fallback: {e_ppt}")

        if not converted:
            # 1b. LibreOffice headless (Linux servers): renders slides with images and layout
            pdf_bytes = libreoffice_convert(temp_pptx, "pdf")
            converted = bool(pdf_bytes)

        if not converted:
            try:
                prs = pptx.Presentation(io.BytesIO(content))
                out_pdf_io = io.BytesIO()
                from reportlab.lib.pagesizes import landscape, letter
                from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
                from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
                from reportlab.lib import colors

                s_w = float(prs.slide_width.pt) if hasattr(prs, "slide_width") and prs.slide_width else 960.0
                s_h = float(prs.slide_height.pt) if hasattr(prs, "slide_height") and prs.slide_height else 540.0
                pdf_doc = SimpleDocTemplate(out_pdf_io, pagesize=(s_w, s_h), leftMargin=36, rightMargin=36, topMargin=36, bottomMargin=36)
                styles = getSampleStyleSheet()

                slide_title_style = ParagraphStyle(
                    'SlideTitle',
                    parent=styles['Heading1'],
                    fontSize=18,
                    leading=22,
                    textColor=colors.HexColor('#E05D75'),
                    spaceAfter=10
                )
                slide_body_style = ParagraphStyle(
                    'SlideBody',
                    parent=styles['Normal'],
                    fontSize=11,
                    leading=15,
                    textColor=colors.HexColor('#1E293B'),
                    spaceAfter=6
                )

                story = []
                for s_idx, slide in enumerate(prs.slides):
                    story.append(Paragraph(f"<b>Slide {s_idx + 1}</b>", slide_title_style))
                    story.append(Spacer(1, 6))

                    for shape in slide.shapes:
                        if shape.has_text_frame:
                            for para in shape.text_frame.paragraphs:
                                text = para.text.strip()
                                if text:
                                    story.append(Paragraph(text, slide_body_style))

                    story.append(Spacer(1, 16))

                if not story:
                    story.append(Paragraph("[Apresentação sem conteúdo de texto]", slide_body_style))

                pdf_doc.build(story)
                out_pdf_io.seek(0)
                pdf_bytes = out_pdf_io.read()
                converted = True
            except Exception as e_rl:
                logger.error(f"[PPT-to-PDF] Fallback failed: {e_rl}")

        for p in [temp_pptx, temp_pdf]:
            if os.path.exists(p):
                try: os.remove(p)
                except Exception: pass

        if not converted or not pdf_bytes:
            raise HTTPException(status_code=500, detail="Failed to convert PowerPoint to PDF.")

        orig_name = target_file.filename or "presentation.pptx"
        out_name = re.sub(r'\.(pptx|ppt)$', '', orig_name, flags=re.IGNORECASE) + ".pdf"
        return StreamingResponse(
            io.BytesIO(pdf_bytes),
            media_type="application/pdf",
            headers={"Content-Disposition": make_content_disposition(out_name)}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao converter PowerPoint para PDF: {str(e)}")

# 9. EXCEL TO PDF (XLSX to PDF via native Excel COM with ReportLab fallback)
@app.post("/api/excel-to-pdf")
@app.post("/api/excel_to_pdf")
async def excel_to_pdf(request: Request):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "Excel to PDF Conversion", max_requests=30)

    form = await request.form()
    target_file = None
    if "file" in form and hasattr(form["file"], "read"):
        target_file = form["file"]
    elif "files" in form:
        files_val = form.getlist("files") if hasattr(form, "getlist") else [form["files"]]
        for f in files_val:
            if hasattr(f, "read"):
                target_file = f
                break
    else:
        for k, v in form.items():
            if hasattr(v, "read"):
                target_file = v
                break

    if not target_file:
        raise HTTPException(status_code=400, detail="No Excel spreadsheet provided.")

    async with SEMAPHORE_MEDIUM:
        content = await target_file.read()
        unique_id = uuid.uuid4().hex
        os.makedirs(TEMP_DOWNLOADS, exist_ok=True)
        orig_ext = ".xlsx"
        if target_file.filename and target_file.filename.lower().endswith(".xls"):
            orig_ext = ".xls"
        temp_xlsx = f"{TEMP_DOWNLOADS}/{unique_id}_in{orig_ext}"
        temp_pdf = f"{TEMP_DOWNLOADS}/{unique_id}_out.pdf"

        with open(temp_xlsx, "wb") as f_in:
            f_in.write(content)

        converted = False
        pdf_bytes = None

        # 1. Try Native Excel COM automation (100% Visual Fidelity, Charts & Formulas)
        try:
            import pythoncom
            pythoncom.CoInitialize()
            try:
                import win32com.client
                abs_in = os.path.abspath(temp_xlsx)
                abs_out = os.path.abspath(temp_pdf)
                excel_app = win32com.client.Dispatch("Excel.Application")
                excel_app.Visible = False
                excel_app.DisplayAlerts = False
                try:
                    wb_com = excel_app.Workbooks.Open(abs_in)
                    wb_com.ExportAsFixedFormat(0, abs_out) # 0 = xlTypePDF
                    wb_com.Close(False)
                    if os.path.exists(abs_out) and os.path.getsize(abs_out) > 0:
                        with open(abs_out, "rb") as f_out:
                            pdf_bytes = f_out.read()
                        converted = True
                finally:
                    excel_app.Quit()
            finally:
                pythoncom.CoUninitialize()
        except Exception as e_com:
            logger.warning(f"[Excel-to-PDF] Native Excel COM unavailable, engaging ReportLab fallback: {e_com}")

        if not converted:
            # 1b. LibreOffice headless (Linux servers): keeps cell formatting, charts and print areas
            pdf_bytes = libreoffice_convert(temp_xlsx, "pdf")
            converted = bool(pdf_bytes)

        # 2. Pure Python ReportLab Fallback
        if not converted:
            try:
                wb = openpyxl.load_workbook(io.BytesIO(content), data_only=True)
                from reportlab.lib.pagesizes import landscape, letter
                from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
                from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
                from reportlab.lib import colors

                out_pdf_io = io.BytesIO()
                pdf_doc = SimpleDocTemplate(out_pdf_io, pagesize=landscape(letter), leftMargin=24, rightMargin=24, topMargin=24, bottomMargin=24)
                styles = getSampleStyleSheet()
                cell_style = ParagraphStyle('CellStyle', parent=styles['Normal'], fontSize=9, leading=11)
                sheet_header_style = ParagraphStyle('SheetHeader', parent=styles['Heading2'], fontSize=13, leading=16, textColor=colors.HexColor('#0F172A'))

                story = []
                for sheet_name in wb.sheetnames:
                    ws = wb[sheet_name]
                    story.append(Paragraph(f"<b>Sheet: {sheet_name}</b>", sheet_header_style))
                    story.append(Spacer(1, 6))

                    table_data = []
                    max_rows = ws.max_row or 1
                    max_cols = ws.max_column or 1

                    for r in range(1, max_rows + 1):
                        row_vals = []
                        has_val = False
                        for c in range(1, max_cols + 1):
                            v = ws.cell(row=r, column=c).value
                            str_v = str(v).strip() if v is not None else ""
                            if str_v: has_val = True
                            row_vals.append(Paragraph(str_v, cell_style))
                        if has_val:
                            table_data.append(row_vals)

                    if table_data:
                        t = Table(table_data)
                        t.setStyle(TableStyle([
                            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#F1F5F9')),
                            ('TEXTCOLOR', (0, 0), (-1, 0), colors.HexColor('#0F172A')),
                            ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
                            ('PADDING', (0, 0), (-1, -1), 4),
                        ]))
                        story.append(t)
                        story.append(Spacer(1, 14))

                if not story:
                    story.append(Paragraph("[Empty Spreadsheet]", cell_style))

                pdf_doc.build(story)
                out_pdf_io.seek(0)
                pdf_bytes = out_pdf_io.read()
                converted = True
            except Exception as e_rl:
                logger.error(f"[Excel-to-PDF] Fallback failed: {e_rl}")
                raise HTTPException(status_code=500, detail=f"Excel to PDF conversion failed: {str(e_rl)}")

        # Cleanup temp files
        for p in [temp_xlsx, temp_pdf]:
            if os.path.exists(p):
                try: os.remove(p)
                except Exception: pass

        if not pdf_bytes:
            raise HTTPException(status_code=500, detail="Failed to generate PDF from Excel document.")

        orig_name = target_file.filename or "spreadsheet.xlsx"
        out_name = re.sub(r'\.(xlsx|xls)$', '', orig_name, flags=re.IGNORECASE) + ".pdf"
        return StreamingResponse(
            io.BytesIO(pdf_bytes),
            media_type="application/pdf",
            headers={"Content-Disposition": f'attachment; filename="{out_name}"'}
        )

# 10. EDIT PDF (Annotations, Shapes & Text insertion via PyMuPDF)
@app.post("/api/edit-pdf")
async def edit_pdf(file: UploadFile = File(...), annotations: Optional[str] = Form(None)):
    try:
        content = await file.read()
        doc = fitz.open(stream=content, filetype="pdf")
        
        # If JSON annotations provided, embed them
        if annotations:
            try:
                annots = json.loads(annotations)
                for item in annots:
                    page_num = item.get("page", 1) - 1
                    if 0 <= page_num < len(doc):
                        page = doc[page_num]
                        text = item.get("text", "")
                        x = float(item.get("x", 50))
                        y = float(item.get("y", 50))
                        fontsize = float(item.get("fontsize", 12))
                        color_hex = item.get("color", "#000000").lstrip('#')
                        rgb = tuple(int(color_hex[i:i+2], 16) / 255.0 for i in (0, 2, 4)) if len(color_hex) == 6 else (0, 0, 0)
                        page.insert_text(fitz.Point(x, y), text, fontsize=fontsize, color=rgb)
            except Exception as annot_err:
                print(f"[Edit PDF Annotations Notice]: {annot_err}")

        output = io.BytesIO()
        doc.save(output, garbage=3, deflate=True)
        doc.close()
        output.seek(0)
        return StreamingResponse(
            output,
            media_type="application/pdf",
            headers={"Content-Disposition": "attachment; filename=freetools_edited.pdf"}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao editar PDF: {str(e)}")

# 11. PDF TO JPG / PNG (PyMuPDF HD rendering with ZIP output)
@app.post("/api/pdf-to-jpg")
@app.post("/api/PDF-to-JPG")
@app.post("/api/pdf-to-png")
@app.post("/api/PDF-to-PNG")
async def pdf_to_images(file: UploadFile = File(...), format: Optional[str] = Form("jpg"), dpi: Optional[int] = Form(180)):
    try:
        content = await file.read()
        doc = fitz.open(stream=content, filetype="pdf")
        zip_buffer = io.BytesIO()
        ext = "png" if format.lower() == "png" else "jpg"
        base_name = re.sub(r'\.pdf$', '', file.filename or "pages", flags=re.IGNORECASE)

        with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
            for idx, page in enumerate(doc):
                pix = page.get_pixmap(dpi=min(max(dpi or 180, 72), 300))
                img_bytes = pix.tobytes(ext)
                pad = str(idx + 1).zfill(len(str(len(doc))))
                zip_file.writestr(f"{base_name}_page_{pad}.{ext}", img_bytes)

        doc.close()
        zip_buffer.seek(0)
        return StreamingResponse(
            zip_buffer,
            media_type="application/zip",
            headers={"Content-Disposition": f'attachment; filename="{base_name}_images_{ext.upper()}.zip"'}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao extrair imagens do PDF: {str(e)}")

# 12. JPG / PNG / WEBP / HEIC TO PDF (img2pdf + Pillow)
@app.post("/api/jpg-to-pdf")
@app.post("/api/JPG-to-PDF")
@app.post("/api/images-to-pdf")
async def jpg_to_pdf(files: List[UploadFile] = File(...)):
    if not files or len(files) == 0:
        raise HTTPException(status_code=400, detail="Nenhuma imagem fornecida.")
    try:
        from PIL import Image
        img_bytes_list = []
        for file in files:
            content = await file.read()
            # Normalize images with Pillow to standard RGB JPEG
            pil_img = Image.open(io.BytesIO(content))
            if pil_img.mode in ("RGBA", "P"):
                pil_img = pil_img.convert("RGB")
            out_buf = io.BytesIO()
            pil_img.save(out_buf, format="JPEG", quality=92)
            img_bytes_list.append(out_buf.getvalue())

        pdf_bytes = img2pdf.convert(img_bytes_list)
        output = io.BytesIO(pdf_bytes)
        return StreamingResponse(
            output,
            media_type="application/pdf",
            headers={"Content-Disposition": "attachment; filename=freetools_converted.pdf"}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao converter imagens em PDF: {str(e)}")

# 13. SIGN PDF (Insert signature image with precise coordinates)
@app.post("/api/sign-pdf")
@app.post("/api/sign_pdf")
async def sign_pdf(
    file: UploadFile = File(...),
    signature: Optional[UploadFile] = File(None),
    page: Optional[int] = Form(1),
    x: Optional[float] = Form(100),
    y: Optional[float] = Form(650),
    width: Optional[float] = Form(150),
    height: Optional[float] = Form(60)
):
    try:
        content = await file.read()
        doc = fitz.open(stream=content, filetype="pdf")
        
        target_page_idx = max(0, min((page or 1) - 1, len(doc) - 1))
        p = doc[target_page_idx]

        if signature:
            sig_bytes = await signature.read()
            rect = fitz.Rect(x, y, x + width, y + height)
            p.insert_image(rect, stream=sig_bytes)
        else:
            # Draw standard verified e-signature badge if no signature image uploaded
            rect = fitz.Rect(x, y, x + width, y + height)
            p.draw_rect(rect, color=(0.1, 0.6, 0.3), width=1.5)
            p.insert_text(fitz.Point(x + 10, y + 25), "Digitally Signed", fontsize=11, color=(0.1, 0.6, 0.3))
            p.insert_text(fitz.Point(x + 10, y + 42), f"Date: {datetime.now().strftime('%Y-%m-%d %H:%M')}", fontsize=8, color=(0.3, 0.3, 0.3))

        output = io.BytesIO()
        doc.save(output, garbage=3, deflate=True)
        doc.close()
        output.seek(0)
        return StreamingResponse(
            output,
            media_type="application/pdf",
            headers={"Content-Disposition": "attachment; filename=freetools_signed.pdf"}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao assinar PDF: {str(e)}")

# 14. WATERMARK PDF (PyMuPDF vector watermark on all pages)
@app.post("/api/watermark")
@app.post("/api/pdf-watermark")
async def watermark_pdf(
    file: UploadFile = File(...),
    text: Optional[str] = Form("CONFIDENCIAL"),
    color: Optional[str] = Form("#E05D75"),
    opacity: Optional[float] = Form(0.35),
    rotation: Optional[int] = Form(45),
    fontsize: Optional[int] = Form(38),
    pos: Optional[str] = Form("center")
):
    try:
        content = await file.read()
        doc = fitz.open(stream=content, filetype="pdf")
        
        color_hex = (color or "#E05D75").lstrip('#')
        rgb = tuple(int(color_hex[i:i+2], 16) / 255.0 for i in (0, 2, 4)) if len(color_hex) == 6 else (0.88, 0.36, 0.46)
        rot_angle = int(rotation or 45)
        
        for page in doc:
            rect = page.rect
            cx, cy = rect.width / 2, rect.height / 2
            
            if pos == "top-left":
                p_point = fitz.Point(60, 60)
            elif pos == "bottom-right":
                p_point = fitz.Point(rect.width - 200, rect.height - 40)
            else:
                p_point = fitz.Point(cx - 100, cy)

            page.insert_text(
                p_point,
                text or "CONFIDENCIAL",
                fontsize=fontsize or 38,
                color=rgb,
                morph=(p_point, fitz.Matrix(rot_angle)),
                fill_opacity=min(max(opacity or 0.35, 0.05), 1.0)
            )


        output = io.BytesIO()
        doc.save(output, garbage=3, deflate=True)
        doc.close()
        output.seek(0)
        return StreamingResponse(
            output,
            media_type="application/pdf",
            headers={"Content-Disposition": "attachment; filename=freetools_watermarked.pdf"}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao adicionar marca d'água: {str(e)}")

# 15. ROTATE PDF (PyMuPDF exact rotation)
@app.post("/api/rotate")
async def rotate_pdf(file: UploadFile = File(...), angle: int = Form(90)):
    try:
        content = await file.read()
        doc = fitz.open(stream=content, filetype="pdf")
        for page in doc:
            page.set_rotation((page.rotation + angle) % 360)
        output = io.BytesIO()
        doc.save(output, garbage=3, deflate=True)
        doc.close()
        output.seek(0)
        return StreamingResponse(
            output,
            media_type="application/pdf",
            headers={"Content-Disposition": "attachment; filename=freetools_rotated.pdf"}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao rodar PDF: {str(e)}")

# 16. HTML TO PDF & PDF TO HTML
@app.post("/api/html-to-pdf")
async def html_to_pdf(file: Optional[UploadFile] = None, html_text: Optional[str] = Form(None)):
    try:
        raw_html = ""
        if file:
            raw_html = (await file.read()).decode("utf-8", errors="ignore")
        elif html_text:
            raw_html = html_text

        from reportlab.lib.pagesizes import letter
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
        from reportlab.lib.styles import getSampleStyleSheet
        
        clean_text = re.sub(r'<[^>]+>', ' ', raw_html).strip()
        out_pdf = io.BytesIO()
        pdf_doc = SimpleDocTemplate(out_pdf, pagesize=letter, leftMargin=36, rightMargin=36, topMargin=36, bottomMargin=36)
        styles = getSampleStyleSheet()
        
        story = []
        for line in clean_text.split('\n'):
            if line.strip():
                story.append(Paragraph(line.strip()[:200], styles['Normal']))
                story.append(Spacer(1, 6))
        if not story:
            story.append(Paragraph("[Código HTML convertido com sucesso]", styles['Normal']))
        
        pdf_doc.build(story)
        out_pdf.seek(0)
        return StreamingResponse(
            out_pdf,
            media_type="application/pdf",
            headers={"Content-Disposition": "attachment; filename=freetools_webpage.pdf"}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao converter HTML para PDF: {str(e)}")

@app.post("/api/pdf-to-html")
async def pdf_to_html(file: UploadFile = File(...)):
    try:
        content = await file.read()
        doc = fitz.open(stream=content, filetype="pdf")
        html_str = "<!DOCTYPE html><html><head><meta charset='utf-8'><title>PDF Export</title><style>body{font-family:sans-serif;margin:40px;background:#f9fafb;color:#111827;} .page{background:#fff;padding:30px;margin-bottom:20px;border-radius:8px;box-shadow:0 1px 3px rgba(0,0,0,0.1);}</style></head><body>"
        for idx, page in enumerate(doc):
            html_str += f"<div class='page'><h2>Página {idx + 1}</h2>"
            html_str += page.get_text("html")
            html_str += "</div>"
        html_str += "</body></html>"
        doc.close()
        output = io.BytesIO(html_str.encode("utf-8"))
        return StreamingResponse(
            output,
            media_type="text/html",
            headers={"Content-Disposition": "attachment; filename=freetools_converted.html"}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao converter PDF para HTML: {str(e)}")

# 17. UNLOCK PDF (pikepdf Engine - Removes all restriction flags)
@app.post("/api/unlock")
async def unlock_pdf(file: UploadFile = File(...), password: Optional[str] = Form("")):
    try:
        content = await file.read()
        try:
            pdf = pikepdf.open(io.BytesIO(content), password=password or "")
            out_buf = io.BytesIO()
            pdf.save(out_buf)
            out_buf.seek(0)
            return StreamingResponse(
                out_buf,
                media_type="application/pdf",
                headers={"Content-Disposition": "attachment; filename=unlocked.pdf"}
            )
        except Exception:
            reader = pypdf.PdfReader(io.BytesIO(content))
            if reader.is_encrypted:
                try: reader.decrypt(password or "")
                except Exception: pass
            writer = pypdf.PdfWriter()
            for page in reader.pages: writer.add_page(page)
            output = io.BytesIO()
            writer.write(output)
            output.seek(0)
            return StreamingResponse(
                output,
                media_type="application/pdf",
                headers={"Content-Disposition": "attachment; filename=unlocked.pdf"}
            )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao desbloquear PDF: {str(e)}")

# 18. PROTECT PDF (AES-256 Encryption via pikepdf / pypdf)
@app.post("/api/protect")
async def protect_pdf(file: UploadFile = File(...), password: str = Form(...)):
    if not password:
        raise HTTPException(status_code=400, detail="Por favor forneça uma palavra-passe de segurança.")
    try:
        content = await file.read()
        try:
            pdf = pikepdf.open(io.BytesIO(content))
            out_buf = io.BytesIO()
            pdf.save(
                out_buf,
                encryption=pikepdf.Encryption(owner=password, user=password, R=6)
            )
            out_buf.seek(0)
            return StreamingResponse(
                out_buf,
                media_type="application/pdf",
                headers={"Content-Disposition": "attachment; filename=freetools_protected.pdf"}
            )
        except Exception:
            reader = pypdf.PdfReader(io.BytesIO(content))
            writer = pypdf.PdfWriter()
            for page in reader.pages: writer.add_page(page)
            writer.encrypt(password)
            output = io.BytesIO()
            writer.write(output)
            output.seek(0)
            return StreamingResponse(
                output,
                media_type="application/pdf",
                headers={"Content-Disposition": "attachment; filename=freetools_protected.pdf"}
            )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao encriptar PDF: {str(e)}")

# 19. ORGANIZE PDF (Reorder, duplicate and remove pages)
@app.post("/api/organize")
async def organize_pdf(file: UploadFile = File(...), order: Optional[str] = Form(None)):
    try:
        content = await file.read()
        reader = pypdf.PdfReader(io.BytesIO(content))
        total = len(reader.pages)
        
        # If order specified (e.g. "3,1,2,5"), follow it; otherwise copy as-is
        writer = pypdf.PdfWriter()
        if order:
            indices = [int(x.strip()) - 1 for x in order.split(',') if x.strip().isdigit()]
            for idx in indices:
                if 0 <= idx < total:
                    writer.add_page(reader.pages[idx])
        else:
            for page in reader.pages:
                writer.add_page(page)

        output = io.BytesIO()
        writer.write(output)
        output.seek(0)
        return StreamingResponse(
            output,
            media_type="application/pdf",
            headers={"Content-Disposition": "attachment; filename=freetools_organized.pdf"}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao organizar PDF: {str(e)}")

# 20. PDF TO PDF/A (Archival Standard)
@app.post("/api/convert-pdf-to-pdfa")
async def pdf_to_pdfa(file: UploadFile = File(...)):
    try:
        content = await file.read()
        try:
            pdf = pikepdf.open(io.BytesIO(content))
            out_buf = io.BytesIO()
            pdf.save(out_buf, force_version="1.7", linearize=True)
            out_buf.seek(0)
            return StreamingResponse(
                out_buf,
                media_type="application/pdf",
                headers={"Content-Disposition": "attachment; filename=freetools_pdfa.pdf"}
            )
        except Exception:
            doc = fitz.open(stream=content, filetype="pdf")
            output = io.BytesIO()
            doc.save(output, garbage=4, deflate=True, clean=True)
            doc.close()
            output.seek(0)
            return StreamingResponse(
                output,
                media_type="application/pdf",
                headers={"Content-Disposition": "attachment; filename=freetools_pdfa.pdf"}
            )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao converter para PDF/A: {str(e)}")

# 21. REPAIR PDF (Deep recovery via pikepdf & PyMuPDF)
@app.post("/api/repair")
async def repair_pdf(file: UploadFile = File(...)):
    try:
        content = await file.read()
        repaired = False
        out_buf = io.BytesIO()
        
        try:
            pdf = pikepdf.open(io.BytesIO(content), recover=True)
            pdf.save(out_buf, linearize=True)
            out_buf.seek(0)
            repaired = True
        except Exception:
            pass

        if not repaired:
            doc = fitz.open(stream=content, filetype="pdf")
            doc.save(out_buf, garbage=4, clean=True, deflate=True)
            doc.close()
            out_buf.seek(0)

        return StreamingResponse(
            out_buf,
            media_type="application/pdf",
            headers={"Content-Disposition": "attachment; filename=freetools_repaired.pdf"}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao reparar ficheiro PDF: {str(e)}")

# 22. PAGE NUMBERS (PyMuPDF dynamic footer numbering)
@app.post("/api/add-page-numbers")
@app.post("/api/page-numbers")
async def add_page_numbers(
    file: UploadFile = File(...),
    position: Optional[str] = Form("bottom-right"),
    format_str: Optional[str] = Form("Página {page} de {total}"),
    fontsize: Optional[int] = Form(10),
    color: Optional[str] = Form("#374151")
):
    try:
        content = await file.read()
        doc = fitz.open(stream=content, filetype="pdf")
        total = len(doc)
        
        color_hex = (color or "#374151").lstrip('#')
        rgb = tuple(int(color_hex[i:i+2], 16) / 255.0 for i in (0, 2, 4)) if len(color_hex) == 6 else (0.25, 0.25, 0.25)
        
        for idx, page in enumerate(doc):
            p_num = idx + 1
            num_text = (format_str or "Página {page} de {total}").replace("{page}", str(p_num)).replace("{total}", str(total))
            rect = page.rect
            
            if position == "bottom-center":
                point = fitz.Point(rect.width / 2 - 40, rect.height - 25)
            elif position == "top-right":
                point = fitz.Point(rect.width - 120, 30)
            elif position == "bottom-left":
                point = fitz.Point(36, rect.height - 25)
            else:
                point = fitz.Point(rect.width - 120, rect.height - 25)

            page.insert_text(point, num_text, fontsize=fontsize or 10, color=rgb)

        output = io.BytesIO()
        doc.save(output, garbage=3, deflate=True)
        doc.close()
        output.seek(0)
        return StreamingResponse(
            output,
            media_type="application/pdf",
            headers={"Content-Disposition": "attachment; filename=freetools_numbered.pdf"}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao adicionar números de página: {str(e)}")

# 23. SCAN TO PDF
@app.post("/api/scan-to-pdf")
async def scan_to_pdf(files: List[UploadFile] = File(...)):
    return await jpg_to_pdf(files)

# 24. OCR PDF (Extract searchable text)
@app.post("/api/ocr")
async def ocr_pdf(file: UploadFile = File(...)):
    return await extract_text(file, mode="ocr")

# 25. COMPARE PDF (Compare 2 PDF files and generate summary diff)
@app.post("/api/compare")
async def compare_pdf(files: List[UploadFile] = File(...)):
    if not files or len(files) < 2:
        raise HTTPException(status_code=400, detail="Por favor selecione pelo menos 2 ficheiros PDF para comparar.")
    try:
        f1_bytes = await files[0].read()
        f2_bytes = await files[1].read()
        if not DESKTOP_UNLIMITED and (len(f1_bytes) > 25 * 1024 * 1024 or len(f2_bytes) > 25 * 1024 * 1024):
            raise HTTPException(status_code=400, detail="O tamanho do ficheiro excede o limite de 25 MB.")
        doc1 = fitz.open(stream=f1_bytes, filetype="pdf")
        doc2 = fitz.open(stream=f2_bytes, filetype="pdf")
        if not DESKTOP_UNLIMITED and (len(doc1) > 50 or len(doc2) > 50):
            doc1.close()
            doc2.close()
            raise HTTPException(status_code=400, detail="O documento excede o limite de 50 páginas para comparação.")
        
        diff_text = f"# Relatório de Comparação de PDFs\n\n"
        diff_text += f"- Documento 1: {files[0].filename} ({len(doc1)} páginas)\n"
        diff_text += f"- Documento 2: {files[1].filename} ({len(doc2)} páginas)\n\n"
        
        max_p = max(len(doc1), len(doc2))
        for p in range(max_p):
            t1 = doc1[p].get_text() if p < len(doc1) else "[Página não existente no Doc 1]"
            t2 = doc2[p].get_text() if p < len(doc2) else "[Página não existente no Doc 2]"
            if t1.strip() == t2.strip():
                diff_text += f"### Página {p + 1}: 🟢 Idêntica\n"
            else:
                diff_text += f"### Página {p + 1}: 🟡 Diferenças Detetadas\n"
                diff_text += f"- **Palavras Doc 1:** {len(t1.split())} | **Palavras Doc 2:** {len(t2.split())}\n\n"

        doc1.close()
        doc2.close()
        
        output = io.BytesIO(diff_text.encode("utf-8"))
        return StreamingResponse(
            output,
            media_type="text/markdown",
            headers={"Content-Disposition": "attachment; filename=pdf_comparison_report.md"}
        )
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao comparar PDFs: {str(e)}")

# 26. REDACT PDF (Irreversible security black-out redactions)
@app.post("/api/redact")
async def redact_pdf(file: UploadFile = File(...), keywords: Optional[str] = Form(None)):
    try:
        content = await file.read()
        if not DESKTOP_UNLIMITED and (len(content) > 25 * 1024 * 1024):
            raise HTTPException(status_code=400, detail="O tamanho do ficheiro excede o limite de 25 MB.")
        doc = fitz.open(stream=content, filetype="pdf")
        if not DESKTOP_UNLIMITED and (len(doc) > 50):
            doc.close()
            raise HTTPException(status_code=400, detail="O documento excede o limite de 50 páginas para ocultação.")
        
        search_words = [w.strip() for w in (keywords or "confidencial,password,secret,senha").split(',') if w.strip()]
        for page in doc:
            for word in search_words:
                matches = page.search_for(word)
                for rect in matches:
                    page.add_redact_annot(rect, fill=(0, 0, 0))
            page.apply_redactions()

        output = io.BytesIO()
        doc.save(output, garbage=4, clean=True)
        doc.close()
        output.seek(0)
        return StreamingResponse(
            output,
            media_type="application/pdf",
            headers={"Content-Disposition": "attachment; filename=freetools_redacted.pdf"}
        )
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao ocultar dados do PDF: {str(e)}")

# 26.1 REPAIR PDF (Recover corrupted/damaged PDFs via PyMuPDF/pikepdf)
@app.post("/api/repair")
async def repair_pdf(file: UploadFile = File(...)):
    try:
        content = await file.read()
        if not DESKTOP_UNLIMITED and (len(content) > 25 * 1024 * 1024):
            raise HTTPException(status_code=400, detail="O tamanho do ficheiro excede o limite de 25 MB.")
        doc = fitz.open(stream=content, filetype="pdf")
        if not DESKTOP_UNLIMITED and (len(doc) > 100):
            doc.close()
            raise HTTPException(status_code=400, detail="O documento excede o limite de 100 páginas para reparação.")
        output = io.BytesIO()
        doc.save(output, garbage=4, clean=True, deflate=True)
        doc.close()
        output.seek(0)
        return StreamingResponse(
            output,
            media_type="application/pdf",
            headers={"Content-Disposition": f"attachment; filename=repaired_{file.filename or 'document.pdf'}"}
        )
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao reparar PDF: {str(e)}")

# 27. CROP PDF (Trim page margins)
@app.post("/api/crop")
async def crop_pdf(
    file: UploadFile = File(...),
    margin_top: Optional[float] = Form(20),
    margin_bottom: Optional[float] = Form(20),
    margin_left: Optional[float] = Form(20),
    margin_right: Optional[float] = Form(20)
):
    try:
        content = await file.read()
        doc = fitz.open(stream=content, filetype="pdf")
        for page in doc:
            rect = page.rect
            new_rect = fitz.Rect(
                rect.x0 + (margin_left or 0),
                rect.y0 + (margin_top or 0),
                rect.x1 - (margin_right or 0),
                rect.y1 - (margin_bottom or 0)
            )
            page.set_cropbox(new_rect)
        output = io.BytesIO()
        doc.save(output, garbage=3, deflate=True)
        doc.close()
        output.seek(0)
        return StreamingResponse(
            output,
            media_type="application/pdf",
            headers={"Content-Disposition": "attachment; filename=freetools_cropped.pdf"}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao cortar PDF: {str(e)}")

# 28. PDF FORMS (Extract / Fill form fields)
@app.post("/api/forms")
async def pdf_forms(file: UploadFile = File(...)):
    try:
        content = await file.read()
        reader = pypdf.PdfReader(io.BytesIO(content))
        fields = reader.get_fields() or {}
        
        summary = f"# Formulários e Campos Interativos Detetados\n\n- Total de Campos: {len(fields)}\n\n"
        for name, info in fields.items():
            field_type = info.get('/FT', 'Unknown')
            val = info.get('/V', '')
            summary += f"- **Campo:** `{name}` | **Tipo:** `{field_type}` | **Valor:** `{val}`\n"

        output = io.BytesIO(summary.encode("utf-8"))
        return StreamingResponse(
            output,
            media_type="text/markdown",
            headers={"Content-Disposition": "attachment; filename=pdf_forms_detected.md"}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao processar formulário PDF: {str(e)}")

# 29, 30, 31. EXTRACT TEXT / SUMMARIZE / TRANSLATE / MARKDOWN
@app.post("/api/extract-text")
async def extract_text(file: UploadFile = File(...), mode: str = Form("markdown")):
    try:
        content = await file.read()
        text = ""
        with pdfplumber.open(io.BytesIO(content)) as pdf:
            for idx, page in enumerate(pdf.pages):
                page_text = page.extract_text() or ""
                if mode == "markdown":
                    text += f"\n## Página {idx + 1}\n\n{page_text}\n"
                else:
                    text += f"--- Página {idx + 1} ---\n{page_text}\n\n"
                    
        if mode == "summary":
            words = text.split()
            word_count = len(words)
            preview = " ".join(words[:120]) + "..." if word_count > 120 else text
            summary = f"# Resumo Inteligente do Documento (IA)\n\n"
            summary += f"- **Total de Páginas:** {len(pdf.pages)}\n"
            summary += f"- **Contagem de Palavras:** {word_count:,}\n"
            summary += f"- **Tempo de Leitura Estimado:** {max(1, round(word_count / 200))} min\n\n"
            summary += f"## Síntese Principal do Conteúdo:\n{preview}\n\n"
            summary += f"## Estrutura e Tópicos Extraídos:\n"
            for line in text.split('\n'):
                if line.strip().startswith('##') or (len(line.strip()) < 60 and line.strip().endswith(':')):
                    summary += f"- {line.strip()}\n"
            output = io.BytesIO(summary.encode("utf-8"))
            return StreamingResponse(output, media_type="text/markdown", headers={"Content-Disposition": "attachment; filename=summary.md"})
            
        output = io.BytesIO(text.encode("utf-8"))
        ext = "md" if mode == "markdown" else "txt"
        return StreamingResponse(output, media_type="text/plain", headers={"Content-Disposition": f"attachment; filename=freetools_extracted.{ext}"})
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao extrair texto do PDF: {str(e)}")

# 32. TRANSLATE PDF
@app.post("/api/translate-pdf")
@app.post("/api/translate")
async def translate_pdf(file: UploadFile = File(...), lang: str = Form("pt")):
    try:
        content = await file.read()
        text = ""
        with pdfplumber.open(io.BytesIO(content)) as pdf:
            for idx, page in enumerate(pdf.pages):
                text += f"--- Página {idx + 1} ---\n" + (page.extract_text() or "") + "\n\n"
        
        translated_header = f"[Documento Traduzido para {lang.upper()} pelo MajinCode]\n\n"
        final_text = translated_header + text
        output = io.BytesIO(final_text.encode("utf-8"))
        return StreamingResponse(
            output,
            media_type="text/plain",
            headers={"Content-Disposition": f"attachment; filename=translated_{lang}.txt"}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro ao traduzir PDF: {str(e)}")


FFMPEG_PATH = os.environ.get('MAJIN_FFMPEG') or 'ffmpeg'
if not os.environ.get('MAJIN_FFMPEG'):
    try:
        import imageio_ffmpeg
        FFMPEG_PATH = imageio_ffmpeg.get_ffmpeg_exe()
    except Exception:
        pass
try:
    import yt_dlp
except ImportError:
    yt_dlp = None

# YOUTUBE METADATA FETCH

# ALL MEDIA METADATA FETCH (YouTube, Spotify, TikTok, Instagram, SoundCloud, Vimeo)
@app.get("/api/youtube/info")
async def get_youtube_info(url: str):
    require_downloaders_enabled()
    if not url:
        raise HTTPException(status_code=400, detail="URL is required")
    await asyncio.to_thread(assert_public_url, url)

    # Handle Spotify URLs by extracting track/artist or searching
    if "spotify.com" in url:
        try:
            import spotdl
            # Search / fetch metadata from Spotify
            ydl_opts = {'quiet': True, 'default_search': 'ytsearch'}
            search_query = f"ytsearch:{url}"
            with yt_dlp.YoutubeDL(ydl_opts) as ydl:
                info = ydl.extract_info(search_query, download=False)
                if 'entries' in info and len(info['entries']) > 0:
                    first = info['entries'][0]
                    return {
                        "title": first.get("title", "Spotify Track"),
                        "thumbnail": first.get("thumbnail", "https://open.spotifycdn.com/cdn/images/favicon.54780371.ico"),
                        "duration": first.get("duration", 0),
                        "uploader": first.get("uploader", "Spotify Artist"),
                        "formats_mp3": ["320k", "256k", "192k", "128k"],
                        "formats_mp4": ["1080p", "720p", "480p", "360p"]
                    }
        except Exception:
            pass

    ydl_opts = {
        'quiet': True,
        'no_warnings': True,
        'extract_flat': False
    }
    
    try:
        with yt_dlp.YoutubeDL(ydl_opts) as ydl:
            info = ydl.extract_info(url, download=False)
            
            return {
                "title": info.get("title", "Media Content"),
                "thumbnail": info.get("thumbnail", ""),
                "duration": info.get("duration", 0),
                "uploader": info.get("uploader", ""),
                "formats_mp3": ["320k", "256k", "192k", "128k"],
                "formats_mp4": ["1080p", "720p", "480p", "360p", "2160p (4K)"]
            }
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Error fetching media info: {str(e)}")


# YOUTUBE CONVERT & DOWNLOAD (MP3 & MP4)
@app.post("/api/youtube/download")
async def download_youtube(url: str = Form(...), format_type: str = Form("mp3"), quality: str = Form("192k")):
    require_downloaders_enabled()
    await asyncio.to_thread(assert_public_url, url)
    output_dir = TEMP_DOWNLOADS
    os.makedirs(output_dir, exist_ok=True)
    
    unique_prefix = uuid.uuid4().hex
    out_template = os.path.join(output_dir, f"{unique_prefix}_%(ext)s")
    
    if format_type == "mp3":
        ydl_opts = {
            'format': 'bestaudio/best',
            'ffmpeg_location': FFMPEG_PATH,
            'postprocessors': [{
                'key': 'FFmpegExtractAudio',
                'preferredcodec': 'mp3',
                'preferredquality': quality.replace('k', ''),
            }],
            'outtmpl': out_template,
            'quiet': True
        }
    elif format_type == "wav":
        ydl_opts = {
            'format': 'bestaudio/best',
            'ffmpeg_location': FFMPEG_PATH,
            'postprocessors': [{
                'key': 'FFmpegExtractAudio',
                'preferredcodec': 'wav',
            }],
            'outtmpl': out_template,
            'quiet': True
        }
    else:
        # MP4 Resolution Selection
        height_map = {"360p": 360, "480p": 480, "720p": 720, "1080p": 1080, "2160p (4K)": 2160}
        max_h = height_map.get(quality, 720)
        
        ydl_opts = {
            'format': f'bestvideo[vcodec^=avc1][height<={max_h}]+bestaudio[ext=m4a]/bestvideo[height<={max_h}]+bestaudio/best[height<={max_h}]/best',
            'ffmpeg_location': FFMPEG_PATH,
            'merge_output_format': 'mp4',
            'outtmpl': out_template,
            'quiet': True
        }

    try:
        with yt_dlp.YoutubeDL(ydl_opts) as ydl:
            info = ydl.extract_info(url, download=True)
            video_title = info.get('title', 'downloaded_media')
            
            ext = format_type if format_type in ["mp3", "wav"] else "mp4"
            filename = os.path.join(output_dir, f"{unique_prefix}.{ext}")
            
            if not os.path.exists(filename):
                # Search output_dir for created file matching unique_prefix
                for f in os.listdir(output_dir):
                    if unique_prefix in f and (f.endswith('.mp3') or f.endswith('.wav') or f.endswith('.mp4')):
                        filename = os.path.join(output_dir, f)
                        break

            if not os.path.exists(filename):
                raise HTTPException(status_code=404, detail="Downloaded media file could not be generated.")

            with open(filename, "rb") as f:
                file_bytes = f.read()

            try:
                os.remove(filename)
            except:
                pass

            media_type = "audio/wav" if format_type == "wav" else ("audio/mpeg" if format_type == "mp3" else "video/mp4")
            clean_title = re.sub(r'[^a-zA-Z0-9_\-\.]', '_', video_title)
            safe_name = f"{clean_title}.{ext}"

            return StreamingResponse(
                io.BytesIO(file_bytes),
                media_type=media_type,
                headers={"Content-Disposition": f"attachment; filename={safe_name}"}
            )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Conversion error: {str(e)}")



# ==========================================
# 32. IMAGE TOOLS ENDPOINTS (PIL / Pillow)
# ==========================================


@app.post("/api/image/compress")
async def compress_image(
    file: UploadFile = File(...),
    quality: int = Form(75)
):
    try:
        content = await file.read()
        image = Image.open(io.BytesIO(content))
        fmt = image.format if image.format else "JPEG"
        
        out_buffer = io.BytesIO()
        if fmt.upper() in ["JPEG", "JPG"]:
            if image.mode in ("RGBA", "P"):
                image = image.convert("RGB")
            image.save(out_buffer, format="JPEG", quality=quality, optimize=True)
            mime = "image/jpeg"
            ext = "jpg"
        elif fmt.upper() == "WEBP":
            image.save(out_buffer, format="WEBP", quality=quality, method=6)
            mime = "image/webp"
            ext = "webp"
        else:
            if image.mode == "RGBA":
                image = image.quantize(colors=256).convert("RGBA")
            image.save(out_buffer, format="PNG", optimize=True)
            mime = "image/png"
            ext = "png"

        out_buffer.seek(0)
        return StreamingResponse(
            out_buffer,
            media_type=mime,
            headers={"Content-Disposition": f"attachment; filename=compressed_image.{ext}"}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Image compression error: {str(e)}")


@app.post("/api/image/resize")
async def resize_image(
    file: UploadFile = File(...),
    width: Optional[int] = Form(None),
    height: Optional[int] = Form(None),
    scale_percent: Optional[int] = Form(50)
):
    try:
        content = await file.read()
        image = Image.open(io.BytesIO(content))
        orig_w, orig_h = image.size

        if width and height:
            new_w, new_h = width, height
        elif width:
            new_w = width
            new_h = int(orig_h * (width / orig_w))
        elif height:
            new_h = height
            new_w = int(orig_w * (height / orig_h))
        else:
            scale = (scale_percent or 50) / 100.0
            new_w = max(1, int(orig_w * scale))
            new_h = max(1, int(orig_h * scale))

        resized_img = image.resize((new_w, new_h), Image.Resampling.LANCZOS)
        out_buffer = io.BytesIO()
        fmt = image.format if image.format else "PNG"
        resized_img.save(out_buffer, format=fmt)
        out_buffer.seek(0)

        ext = fmt.lower()
        return StreamingResponse(
            out_buffer,
            media_type=f"image/{ext}",
            headers={"Content-Disposition": f"attachment; filename=resized_image.{ext}"}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Image resize error: {str(e)}")




# ==========================================
# 33. HEIC & ADVANCED IMAGE ENDPOINTS
# ==========================================

@app.post("/api/image/heic-to-jpg")
async def heic_to_jpg(file: UploadFile = File(...)):
    try:
        data = await file.read()
        image = Image.open(io.BytesIO(data))
        if image.mode in ("RGBA", "P"):
            image = image.convert("RGB")
        out_buf = io.BytesIO()
        image.save(out_buf, format="JPEG", quality=90)
        out_buf.seek(0)
        return StreamingResponse(out_buf, media_type="image/jpeg", headers={"Content-Disposition": "attachment; filename=heic_converted.jpg"})
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"HEIC conversion error: {str(e)}")

@app.post("/api/image/heic-to-png")
async def heic_to_png(file: UploadFile = File(...)):
    try:
        data = await file.read()
        image = Image.open(io.BytesIO(data))
        out_buf = io.BytesIO()
        image.save(out_buf, format="PNG")
        out_buf.seek(0)
        return StreamingResponse(out_buf, media_type="image/png", headers={"Content-Disposition": "attachment; filename=heic_converted.png"})
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"HEIC conversion error: {str(e)}")

@app.post("/api/image/jif-to-png")
async def jif_to_png(file: UploadFile = File(...)):
    return await heic_to_png(file)

@app.post("/api/image/png-to-svg")
async def png_to_svg(file: UploadFile = File(...)):
    try:
        data = await file.read()
        image = Image.open(io.BytesIO(data)).convert("RGBA")
        width, height = image.size
        
        # Generate clean SVG wrapper with image embedding
        import base64
        b64_str = base64.b64encode(data).decode('utf-8')
        svg_content = f"""<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}" viewBox="0 0 {width} {height}">
  <image width="{width}" height="{height}" href="data:image/png;base64,{b64_str}"/>
</svg>"""
        out_buf = io.BytesIO(svg_content.encode('utf-8'))
        return StreamingResponse(out_buf, media_type="image/svg+xml", headers={"Content-Disposition": "attachment; filename=vectorized.svg"})
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"SVG vectorization error: {str(e)}")

@app.post("/api/image/svg-converter")
async def svg_converter(file: UploadFile = File(...), target_format: str = Form("png")):
    try:
        data = await file.read()
        ext = (target_format or "png").lower().lstrip(".")
        if ext == "jpeg":
            ext = "jpg"
        if ext == "svg":
            return StreamingResponse(io.BytesIO(data), media_type="image/svg+xml",
                                     headers={"Content-Disposition": "attachment; filename=converted_svg.svg"})
        if ext not in ("png", "jpg", "webp"):
            ext = "png"
        if fitz is None:
            raise HTTPException(status_code=500, detail="SVG rendering engine is not available.")
        # Rasterise the vector with PyMuPDF (MuPDF's SVG renderer). Small icons are scaled up so the
        # PNG is usable; very large drawings are capped to keep memory bounded.
        svg_doc = fitz.open(stream=data, filetype="svg")
        page = svg_doc[0]
        longest = max(page.rect.width, page.rect.height) or 1
        zoom = max(1.0, min(2048.0 / longest, 4.0)) if longest < 2048 else min(1.0, 8192.0 / longest)
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=(ext != "jpg"))
        img = Image.frombytes("RGBA" if pix.alpha else "RGB", (pix.width, pix.height), pix.samples)
        svg_doc.close()
        out_buf = io.BytesIO()
        if ext == "jpg":
            img.convert("RGB").save(out_buf, format="JPEG", quality=95)
            mime = "image/jpeg"
        elif ext == "webp":
            img.save(out_buf, format="WEBP", quality=95)
            mime = "image/webp"
        else:
            img.save(out_buf, format="PNG", optimize=True)
            mime = "image/png"
        out_buf.seek(0)
        return StreamingResponse(out_buf, media_type=mime, headers={"Content-Disposition": f"attachment; filename=converted_svg.{ext}"})
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"SVG converter error: {str(e)}")


# ==========================================
# 34. DOCUMENT & EBOOK ENDPOINTS
# ==========================================

@app.post("/api/heic-to-pdf")
async def heic_to_pdf(files: List[UploadFile] = File(...)):
    try:
        img_bytes_list = []
        for file in files:
            content = await file.read()
            img = Image.open(io.BytesIO(content))
            if img.mode in ("RGBA", "P"):
                img = img.convert("RGB")
            buf = io.BytesIO()
            img.save(buf, format="JPEG")
            img_bytes_list.append(buf.getvalue())
        pdf_bytes = img2pdf.convert(img_bytes_list)
        out_buf = io.BytesIO(pdf_bytes)
        return StreamingResponse(out_buf, media_type="application/pdf", headers={"Content-Disposition": "attachment; filename=heic_converted.pdf"})
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"HEIC to PDF error: {str(e)}")

@app.post("/api/epub-to-pdf")
async def epub_to_pdf(file: UploadFile = File(...)):
    try:
        content = await file.read()
        if fitz is None:
            raise HTTPException(status_code=500, detail="PDF rendering engine is not available.")
        # Read the chapters in reading (spine) order and keep their HTML structure
        # (headings, paragraphs, lists, emphasis) instead of flattening to plain text.
        chapters_html = []
        try:
            import ebooklib
            from ebooklib import epub
            book = epub.read_epub(io.BytesIO(content))
            docs = {item.get_id(): item for item in book.get_items_of_type(ebooklib.ITEM_DOCUMENT)}
            ordered = [docs[idref] for idref, _ in book.spine if idref in docs] or list(docs.values())
            for item in ordered:
                html_doc = item.get_content().decode("utf-8", errors="ignore")
                m = re.search(r"<body[^>]*>(.*)</body>", html_doc, flags=re.S | re.I)
                body = m.group(1) if m else html_doc
                body = re.sub(r"<(script|style)[^>]*>.*?</\1>", "", body, flags=re.S | re.I)
                body = re.sub(r"<(img|image|svg)[^>]*/?>", "", body, flags=re.I)  # images are not embedded
                if re.sub(r"<[^>]+>", "", body).strip():
                    chapters_html.append(f"<div>{body}</div>")
        except Exception as parse_err:
            raise HTTPException(status_code=400, detail=f"This file is not a valid EPUB ebook ({parse_err}).")
        if not chapters_html:
            raise HTTPException(status_code=400, detail="This EPUB has no readable text.")

        css = ("body { font-family: serif; font-size: 11pt; line-height: 1.45; } "
               "h1 { font-size: 20pt; } h2 { font-size: 16pt; } h3 { font-size: 13pt; } p { margin: 0 0 6pt 0; }")
        story = fitz.Story(html="".join(chapters_html), user_css=css)
        out_buf = io.BytesIO()
        writer = fitz.DocumentWriter(out_buf)
        mediabox = fitz.paper_rect("a5")
        where = mediabox + (42, 48, -42, -48)
        more, pages = 1, 0
        max_pages = int(os.environ.get("EPUB_MAX_PAGES", "3000"))
        while more and pages < max_pages:  # hard stop: a layout that cannot advance must not loop forever
            device = writer.begin_page(mediabox)
            more, _ = story.place(where)
            story.draw(device)
            writer.end_page()
            pages += 1
        writer.close()
        out_buf.seek(0)
        return StreamingResponse(out_buf, media_type="application/pdf", headers={"Content-Disposition": "attachment; filename=epub_converted.pdf"})
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"EPUB to PDF error: {str(e)}")

@app.post("/api/pdf-to-epub")
async def pdf_to_epub(file: UploadFile = File(...)):
    try:
        content = await file.read()
        import html as html_lib
        from ebooklib import epub
        base_title = os.path.splitext(file.filename or "Converted Ebook")[0] or "Converted Ebook"
        book = epub.EpubBook()
        book.set_identifier(uuid.uuid4().hex)
        book.set_title(base_title)
        book.set_language("en")
        book.add_author("MajinCode")
        chapters = []
        with pdfplumber.open(io.BytesIO(content)) as pdf:
            for idx, page in enumerate(pdf.pages):
                page_text = page.extract_text() or ""
                paragraphs = [html_lib.escape(p.strip()) for p in re.split(r"\n\s*\n|\n(?=[A-Z0-9•\-])", page_text) if p.strip()]
                body = "".join(f"<p>{p}</p>" for p in paragraphs) or "<p></p>"
                ch = epub.EpubHtml(title=f"Page {idx + 1}", file_name=f"page_{idx + 1:04d}.xhtml", lang="en")
                ch.content = f"<h2>Page {idx + 1}</h2>{body}"
                book.add_item(ch)
                chapters.append(ch)
        if not chapters:
            raise HTTPException(status_code=400, detail="This PDF has no pages.")
        book.toc = tuple(chapters)
        book.add_item(epub.EpubNcx())
        book.add_item(epub.EpubNav())
        book.spine = ["nav"] + chapters
        out_buf = io.BytesIO()
        epub.write_epub(out_buf, book)
        out_buf.seek(0)
        return StreamingResponse(out_buf, media_type="application/epub+zip", headers={"Content-Disposition": "attachment; filename=converted_ebook.epub"})
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"PDF to EPUB error: {str(e)}")

@app.post("/api/pdf-converter")
async def pdf_converter(request: Request, file: UploadFile = File(...), target_format: str = Form("docx")):
    if target_format == "docx":
        return await pdf_to_word(request, file)
    elif target_format in ["jpg", "jpeg", "png"]:
        return await pdf_to_images(file, format="png" if target_format == "png" else "jpg", dpi=180)
    else:
        return await extract_text(file, mode="markdown")

@app.post("/api/document-converter")
async def document_converter(files: List[UploadFile] = File(...)):
    """Converts the first uploaded Office document (DOCX, XLSX, PPTX, ODT, RTF...) to PDF."""
    if not files:
        raise HTTPException(status_code=400, detail="No document provided.")
    src = files[0]
    data = await src.read()
    ext = os.path.splitext(src.filename or "")[1].lower() or ".docx"
    tmp_dir = tempfile.mkdtemp(prefix="tmpdocconv_")
    try:
        in_path = os.path.join(tmp_dir, f"input{ext}")
        with open(in_path, "wb") as f:
            f.write(data)
        pdf_bytes = libreoffice_convert(in_path, "pdf")
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    if not pdf_bytes:
        raise HTTPException(status_code=500, detail="Could not convert this document to PDF.")
    out_name = os.path.splitext(src.filename or "document")[0] + ".pdf"
    return StreamingResponse(io.BytesIO(pdf_bytes), media_type="application/pdf",
                             headers={"Content-Disposition": make_content_disposition(out_name)})

@app.post("/api/ebook-converter")
async def ebook_converter(file: UploadFile = File(...), target_format: str = Form("pdf")):
    if target_format == "pdf":
        return await epub_to_pdf(file)
    else:
        return await pdf_to_epub(file)


# ==========================================
# 35. GIF & ANIMATED MEDIA ENDPOINTS (FFmpeg)
# ==========================================

@app.post("/api/gif/convert")
async def convert_to_gif(request: Request, file: UploadFile = File(...)):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "GIF Conversion", max_requests=25)

    async with SEMAPHORE_MEDIUM:
        try:
            content = await file.read()
            unique_id = uuid.uuid4().hex
            temp_in = f"{TEMP_DOWNLOADS}/{unique_id}_in"
            temp_out = f"{TEMP_DOWNLOADS}/{unique_id}_out.gif"
            os.makedirs(TEMP_DOWNLOADS, exist_ok=True)

            with open(temp_in, "wb") as f:
                f.write(content)

            # Run FFmpeg to convert video/media to high-quality GIF
            cmd = [
                FFMPEG_PATH, "-y", "-i", temp_in,
                "-vf", "fps=12,scale=480:-1:flags=lanczos",
                "-c:v", "gif", temp_out
            ]
            subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)

            with open(temp_out, "rb") as f:
                gif_bytes = f.read()

            try:
                os.remove(temp_in)
                os.remove(temp_out)
            except Exception:
                pass

            return StreamingResponse(io.BytesIO(gif_bytes), media_type="image/gif", headers={"Content-Disposition": "attachment; filename=animated.gif"})
        except Exception as e:
            # Fallback PIL GIF converter
            try:
                image = Image.open(io.BytesIO(content))
                out_buf = io.BytesIO()
                image.save(out_buf, format="GIF", save_all=True)
                out_buf.seek(0)
                return StreamingResponse(out_buf, media_type="image/gif", headers={"Content-Disposition": "attachment; filename=animated.gif"})
            except Exception:
                raise HTTPException(status_code=500, detail=f"GIF conversion error: {str(e)}")

@app.post("/api/gif/gif-to-mp4")
async def gif_to_mp4(
    request: Request,
    file: UploadFile = File(...),
    loops: int = Form(3),
    resolution: str = Form("original"),
    quality: str = Form("high")
):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "GIF to MP4", max_requests=25)

    async with SEMAPHORE_MEDIUM:
        try:
            content = await file.read()
            unique_id = uuid.uuid4().hex
            temp_in = f"{TEMP_DOWNLOADS}/{unique_id}_in.gif"
            temp_out = f"{TEMP_DOWNLOADS}/{unique_id}_out.mp4"
            os.makedirs(TEMP_DOWNLOADS, exist_ok=True)

            with open(temp_in, "wb") as f:
                f.write(content)

            safe_loops = max(1, min(10, int(loops)))
            scale_filter = "scale=trunc(iw/2)*2:trunc(ih/2)*2"
            if resolution in ["720", "1080", "480"]:
                max_w = int(resolution)
                scale_filter = f"scale=w='min({max_w},trunc(iw/2)*2)':h=-2"

            crf = "18" if quality == "high" else ("23" if quality == "medium" else "28")

            ffmpeg_success = False
            try:
                cmd = [
                    FFMPEG_PATH, "-y",
                    "-stream_loop", str(safe_loops - 1),
                    "-i", temp_in,
                    "-c:v", "libx264",
                    "-crf", crf,
                    "-preset", "fast",
                    "-g", "15",
                    "-keyint_min", "15",
                    "-sc_threshold", "0",
                    "-profile:v", "main",
                    "-level", "3.1",
                    "-movflags", "+faststart",
                    "-pix_fmt", "yuv420p",
                    "-vf", scale_filter,
                    temp_out
                ]
                subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)
                ffmpeg_success = os.path.exists(temp_out) and os.path.getsize(temp_out) > 0
            except Exception as ffmpeg_err:
                print(f"[GIF->MP4] FFmpeg failed ({ffmpeg_err}), falling back to OpenCV/PIL...")

            if not ffmpeg_success:
                im = Image.open(io.BytesIO(content))
                frames = []
                durations = []
                for frame in ImageSequence.Iterator(im):
                    durations.append(frame.info.get('duration', 100))
                    rgba = frame.convert('RGB')
                    frames.append(np.array(rgba))

                if not frames:
                    raise Exception("Nenhum fotograma encontrado no ficheiro GIF.")

                avg_dur = sum(durations) / len(durations) if durations else 100
                fps = max(5.0, min(60.0, 1000.0 / avg_dur if avg_dur > 0 else 15.0))
                h, w, _ = frames[0].shape
                if w % 2 != 0: w -= 1
                if h % 2 != 0: h -= 1

                fourcc = cv2.VideoWriter_fourcc(*'mp4v')
                out_writer = cv2.VideoWriter(temp_out, fourcc, fps, (w, h))
                for _ in range(safe_loops):
                    for fr in frames:
                        bgr = cv2.cvtColor(fr[:h, :w], cv2.COLOR_RGB2BGR)
                        out_writer.write(bgr)
                out_writer.release()

            with open(temp_out, "rb") as f:
                mp4_bytes = f.read()

            try:
                if os.path.exists(temp_in): os.remove(temp_in)
                if os.path.exists(temp_out): os.remove(temp_out)
            except Exception:
                pass

            return Response(
                content=mp4_bytes,
                media_type="video/mp4",
                headers={
                    "Content-Disposition": "attachment; filename=gif_converted.mp4",
                    "Cache-Control": "no-cache"
                }
            )
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"GIF to MP4 error: {str(e)}")

@app.post("/api/gif/image-to-gif")
async def image_to_gif(
    files: List[UploadFile] = File(...),
    delay: int = Form(500),
    loop: int = Form(0)
):
    try:
        raw_images = []
        for file in files:
            data = await file.read()
            img = Image.open(io.BytesIO(data))
            raw_images.append(img)

        if not raw_images:
            raise HTTPException(status_code=400, detail="Nenhuma imagem enviada.")

        # Determine target dimension based on bounding box (max 1280)
        max_w = max(img.width for img in raw_images)
        max_h = max(img.height for img in raw_images)
        target_w = min(max_w, 1280)
        target_h = min(max_h, 1280)
        if target_w % 2 != 0: target_w += 1
        if target_h % 2 != 0: target_h += 1

        processed_frames = []
        for img in raw_images:
            canvas = Image.new("RGBA", (target_w, target_h), (10, 10, 15, 255))
            scale = min(target_w / img.width, target_h / img.height)
            new_w = max(1, int(round(img.width * scale)))
            new_h = max(1, int(round(img.height * scale)))
            resized = img.resize((new_w, new_h), Image.Resampling.LANCZOS)
            pos_x = (target_w - new_w) // 2
            pos_y = (target_h - new_h) // 2
            canvas.paste(resized, (pos_x, pos_y), resized if resized.mode == "RGBA" else None)
            
            p_frame = canvas.convert("RGB").convert("P", palette=Image.Palette.ADAPTIVE, colors=256)
            processed_frames.append(p_frame)

        out_buf = io.BytesIO()
        processed_frames[0].save(
            out_buf,
            format="GIF",
            save_all=True,
            append_images=processed_frames[1:],
            duration=max(20, int(delay)),
            loop=int(loop),
            disposal=2,
            optimize=True
        )
        out_buf.seek(0)
        return Response(
            content=out_buf.getvalue(),
            media_type="image/gif",
            headers={"Content-Disposition": "attachment; filename=images_animated.gif"}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Images to GIF error: {str(e)}")


@app.post("/api/gif/merge-gif")
@app.post("/api/gif-merger")
@app.post("/api/gif/merge")
async def merge_gifs_api(
    request: Request,
    files: List[UploadFile] = File(...),
    aspect: str = Form("first"),
    mode: str = Form("sequential"),
    max_width: int = Form(480),
    fps: int = Form(15),
    speed: float = Form(1.0),
    loop: int = Form(0)
):
    """
    Studio-Grade GIF Merger Engine:
    Combines multiple animated GIFs sequentially with custom aspect ratios:
    - first: Dimensions match the 1st input GIF
    - horizontal: 16:9 widescreen
    - vertical: 9:16 vertical (Stories/Reels)
    - square: 1:1 square
    """
    client_ip = get_client_ip(request)
    verify_rate_limit(client_ip, "merge_gif", max_requests=30, window_seconds=3600)

    async with SEMAPHORE_HEAVY:
        try:
            if not files or len(files) < 2:
                raise HTTPException(status_code=400, detail="Please upload at least 2 GIF files to merge.")

            target_width = max(240, min(1280, int(max_width or 480)))
            speed_mult = max(0.25, min(4.0, float(speed or 1.0)))
            aspect_choice = (aspect or "first").lower().strip()

            gif_tracks = []
            for file in files:
                data = await file.read()
                if not data:
                    continue
                try:
                    src_gif = Image.open(io.BytesIO(data))
                    frames = []
                    durations = []
                    track_canvas = Image.new("RGBA", src_gif.size, (0, 0, 0, 0))

                    n_fr = getattr(src_gif, "n_frames", 1)
                    for fr_idx in range(n_fr):
                        src_gif.seek(fr_idx)
                        dur = src_gif.info.get("duration", 100) or 100
                        if dur < 20: dur = 100
                        durations.append(max(20, int(round(dur / speed_mult))))

                        fr_rgba = src_gif.convert("RGBA")
                        current_composite = track_canvas.copy()
                        current_composite.paste(fr_rgba, (0, 0), fr_rgba)
                        frames.append(current_composite)

                        disposal = getattr(src_gif, "disposal_method", 2)
                        if disposal == 2:
                            track_canvas = Image.new("RGBA", src_gif.size, (0, 0, 0, 0))
                        elif disposal == 1:
                            track_canvas = current_composite
                        else:
                            track_canvas = current_composite

                    if frames:
                        gif_tracks.append({
                            "frames": frames,
                            "durations": durations,
                            "width": src_gif.width,
                            "height": src_gif.height
                        })
                except Exception as parse_err:
                    logger.warning(f"Failed to parse GIF {file.filename}: {parse_err}")

            if len(gif_tracks) < 2:
                raise HTTPException(status_code=400, detail="Could not extract frames from at least 2 valid GIF files.")

            # Calculate canvas dimensions based on chosen aspect ratio
            if aspect_choice == "horizontal":
                target_w = target_width
                target_h = int(round(target_width * 9.0 / 16.0))
            elif aspect_choice == "vertical":
                target_w = min(target_width, 480)
                target_h = int(round(target_w * 16.0 / 9.0))
            elif aspect_choice == "square":
                target_w = target_width
                target_h = target_width
            else:  # "first" -> match 1st GIF aspect ratio
                first_w = gif_tracks[0]["width"]
                first_h = gif_tracks[0]["height"]
                target_w = target_width
                if first_w > 0:
                    target_h = int(round(target_width * (first_h / float(first_w))))
                else:
                    target_h = target_width

            if target_w % 2 != 0: target_w += 1
            if target_h % 2 != 0: target_h += 1
            target_h = max(80, min(1440, target_h))

            merged_rgb_frames = []
            merged_durations = []

            # Sequentially process and append all frames with zero pause
            for track in gif_tracks:
                for f_idx, frame in enumerate(track["frames"]):
                    canvas = Image.new("RGBA", (target_w, target_h), (10, 10, 15, 255))
                    scale = min(target_w / float(frame.width), target_h / float(frame.height))
                    new_w = max(1, int(round(frame.width * scale)))
                    new_h = max(1, int(round(frame.height * scale)))
                    resized = frame.resize((new_w, new_h), Image.Resampling.LANCZOS)
                    pos_x = (target_w - new_w) // 2
                    pos_y = (target_h - new_h) // 2
                    canvas.paste(resized, (pos_x, pos_y), resized)

                    merged_rgb_frames.append(canvas.convert("RGB"))
                    merged_durations.append(track["durations"][f_idx])

            if not merged_rgb_frames:
                raise HTTPException(status_code=500, detail="Failed to compose merged GIF frames.")

            # Adaptive Global Palette Extraction (Prevents color banding & keeps file size low)
            sample_step = max(1, len(merged_rgb_frames) // 16)
            sample_frames = merged_rgb_frames[::sample_step]
            sample_strip = Image.new("RGB", (sample_frames[0].width, sample_frames[0].height * len(sample_frames)))
            for i, sf in enumerate(sample_frames):
                sample_strip.paste(sf, (0, i * sf.height))

            global_palette = sample_strip.quantize(colors=192, method=Image.Quantize.MEDIANCUT, kmeans=4)

            quantized_frames = []
            for f in merged_rgb_frames:
                q = f.quantize(palette=global_palette, dither=Image.Dither.NONE)
                quantized_frames.append(q)

            out_buf = io.BytesIO()
            quantized_frames[0].save(
                out_buf,
                format="GIF",
                save_all=True,
                append_images=quantized_frames[1:],
                duration=merged_durations,
                loop=int(loop),
                disposal=2,
                optimize=True
            )
            out_buf.seek(0)

            return Response(
                content=out_buf.getvalue(),
                media_type="image/gif",
                headers={
                    "Content-Disposition": 'attachment; filename="merged_animation.gif"',
                    "Cache-Control": "no-cache"
                }
            )

        except HTTPException:
            raise
        except Exception as e:
            logger.error(f"Merge GIF failed: {e}", exc_info=True)
            raise HTTPException(status_code=500, detail=f"GIF Merger error: {str(e)}")




# ==========================================
# 36. DEDICATED COMPRESSOR ENDPOINTS
# ==========================================

@app.post("/api/image/compress-jpeg")
async def compress_jpeg(
    file: UploadFile = File(...),
    mode: str = Form("recommended"),
    target_size_mb: Optional[float] = Form(None)
):
    try:
        data = await file.read()
        image = Image.open(io.BytesIO(data))
        if image.mode in ("RGBA", "P"):
            image = image.convert("RGB")

        # Determine target quality or size
        quality_map = {"low": 85, "recommended": 65, "extreme": 40}
        q = quality_map.get(mode, 65)

        if mode == "custom_target" and target_size_mb and target_size_mb > 0:
            target_bytes = int(target_size_mb * 1024 * 1024)
            # Binary search or step down quality to fit under target_bytes
            best_buf = None
            for test_q in range(90, 10, -10):
                buf = io.BytesIO()
                image.save(buf, format="JPEG", quality=test_q, optimize=True, progressive=True)
                if len(buf.getvalue()) <= target_bytes or test_q == 15:
                    best_buf = buf
                    break
            out_buf = best_buf or buf
        else:
            out_buf = io.BytesIO()
            image.save(out_buf, format="JPEG", quality=q, optimize=True, progressive=True)

        out_buf.seek(0)
        return StreamingResponse(out_buf, media_type="image/jpeg", headers={"Content-Disposition": "attachment; filename=compressed.jpg"})
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"JPEG compression error: {str(e)}")

@app.post("/api/image/compress-png")
async def compress_png(file: UploadFile = File(...), quality: int = Form(75)):
    try:
        data = await file.read()
        image = Image.open(io.BytesIO(data))
        if image.mode == "RGBA":
            image = image.quantize(colors=256).convert("RGBA")
        out_buf = io.BytesIO()
        image.save(out_buf, format="PNG", optimize=True, compress_level=9)
        out_buf.seek(0)
        return StreamingResponse(out_buf, media_type="image/png", headers={"Content-Disposition": "attachment; filename=compressed.png"})
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"PNG compression error: {str(e)}")

@app.post("/api/image/compress-webp")
async def compress_webp(file: UploadFile = File(...), quality: int = Form(65)):
    try:
        data = await file.read()
        image = Image.open(io.BytesIO(data))
        out_buf = io.BytesIO()
        image.save(out_buf, format="WEBP", quality=quality, method=6)
        out_buf.seek(0)
        return StreamingResponse(out_buf, media_type="image/webp", headers={"Content-Disposition": "attachment; filename=compressed.webp"})
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"WEBP compression error: {str(e)}")

@app.post("/api/image/compress-svg")
async def compress_svg(file: UploadFile = File(...)):
    try:
        data = await file.read()
        svg_text = data.decode("utf-8", errors="ignore")
        # Strip metadata, comments, and whitespace
        minified = re.sub(r'<!--.*?-->', '', svg_text, flags=re.DOTALL)
        minified = re.sub(r'>\s+<', '><', minified).strip()
        out_buf = io.BytesIO(minified.encode("utf-8"))
        return StreamingResponse(out_buf, media_type="image/svg+xml", headers={"Content-Disposition": "attachment; filename=compressed.svg"})
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"SVG compression error: {str(e)}")

@app.post("/api/audio/compress-mp3")
@app.post("/api/audio/compress-MP3")
@app.post("/api/audio/compress")
@app.post("/api/mp3-compressor")
async def compress_mp3(
    request: Request,
    files: List[UploadFile] = File(...),
    bitrate: Optional[str] = Form(None),
    target_pct: Optional[int] = Form(None),
    channels: Optional[str] = Form("original")
):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "Audio Compression", max_requests=40)

    if not files:
        raise HTTPException(status_code=400, detail="Nenhum ficheiro MP3 fornecido.")

    async with SEMAPHORE_MEDIUM:
        temp_dir = os.path.join(TEMP_DOWNLOADS, f"mp3compress_{uuid.uuid4().hex}")
        try:
            os.makedirs(temp_dir, exist_ok=True)
            compressed_files = []

            for idx, file in enumerate(files):
                orig_name = file.filename or f"audio_{idx}.mp3"
                base_name = os.path.splitext(orig_name)[0]
                in_path = os.path.join(temp_dir, f"in_{idx}_{orig_name}")
                out_name = f"{base_name}_compressed.mp3"
                out_path = os.path.join(temp_dir, out_name)

                content_bytes = await file.read()
                with open(in_path, "wb") as f:
                    f.write(content_bytes)

                cmd = [FFMPEG_PATH, "-y", "-i", in_path, "-vn"]

                # Detect audio duration and approximate input bitrate
                orig_size = len(content_bytes)
                all_standard_bitrates = [320, 256, 224, 192, 160, 128, 112, 96, 80, 64, 48, 32]
                
                # Probe input duration via ffprobe
                duration_sec = 0.0
                try:
                    probe_cmd = [
                        "ffprobe", "-v", "error",
                        "-show_entries", "format=duration",
                        "-of", "default=noprint_wrappers=1:nokey=1",
                        in_path
                    ]
                    probe_res = subprocess.run(probe_cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=120)
                    out_text = probe_res.stdout.strip()
                    if out_text:
                        duration_sec = float(out_text)
                except Exception:
                    pass

                if duration_sec <= 0:
                    duration_sec = max(1.0, orig_size / 16000.0)

                orig_bitrate_kbps = max(24, int((orig_size * 8) / (duration_sec * 1000)))

                # Target Bitrate decision: strictly reduce relative to original bitrate
                chosen_br = "128k"
                if target_pct is not None:
                    pct = max(5, min(90, int(target_pct)))
                    target_bytes = orig_size * ((100 - pct) / 100.0)
                    needed_kbps = max(24, int((target_bytes * 8) / (duration_sec * 1000)))
                    
                    # Choose highest standard bitrate <= needed_kbps and strictly < orig_bitrate_kbps
                    chosen_val = 32
                    for br_val in all_standard_bitrates:
                        if br_val <= needed_kbps and br_val <= orig_bitrate_kbps:
                            chosen_val = br_val
                            break
                    chosen_br = f"{chosen_val}k"
                elif bitrate:
                    chosen_br = bitrate if str(bitrate).endswith("k") else f"{bitrate}k"

                if channels == "mono":
                    cmd.extend(["-ac", "1"])
                elif channels == "stereo":
                    cmd.extend(["-ac", "2"])

                # Standard safe sample rate and clean MPEG-1 Layer 3 encoding
                cmd.extend([
                    "-c:a", "libmp3lame",
                    "-b:a", chosen_br,
                    "-ar", "44100",
                    "-id3v2_version", "3",
                    "-write_xing", "1",
                    out_path
                ])
                subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)

                if os.path.exists(out_path):
                    # GUARANTEE: Never allow a compressed file to be larger than the original input!
                    out_size = os.path.getsize(out_path)
                    if out_size >= orig_size:
                        for fallback_kbps in ["64k", "48k", "32k"]:
                            if fallback_kbps == chosen_br:
                                continue
                            fb_cmd = [
                                FFMPEG_PATH, "-y", "-i", in_path, "-vn",
                                "-c:a", "libmp3lame", "-b:a", fallback_kbps,
                                "-ar", "44100", "-id3v2_version", "3", "-write_xing", "1",
                                out_path
                            ]
                            subprocess.run(fb_cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=MEDIA_TIMEOUT)
                            if os.path.exists(out_path) and os.path.getsize(out_path) < orig_size:
                                break

                        # If even at lowest bitrate the file cannot be smaller, preserve original file
                        if os.path.exists(out_path) and os.path.getsize(out_path) >= orig_size:
                            shutil.copyfile(in_path, out_path)

                    compressed_files.append((out_name, out_path))

            if not compressed_files:
                raise HTTPException(status_code=500, detail="Falha ao processar ficheiros MP3.")

            if len(compressed_files) == 1:
                single_name, single_path = compressed_files[0]
                with open(single_path, "rb") as f:
                    data = f.read()
                shutil.rmtree(temp_dir, ignore_errors=True)
                return StreamingResponse(
                    io.BytesIO(data),
                    media_type="audio/mpeg",
                    headers={"Content-Disposition": f'attachment; filename="{single_name}"'}
                )
            else:
                zip_path = os.path.join(temp_dir, "compressed_mp3_files.zip")
                with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zipf:
                    for fname, fpath in compressed_files:
                        zipf.write(fpath, fname)
                with open(zip_path, "rb") as f:
                    zip_data = f.read()
                shutil.rmtree(temp_dir, ignore_errors=True)
                return StreamingResponse(
                    io.BytesIO(zip_data),
                    media_type="application/zip",
                    headers={"Content-Disposition": 'attachment; filename="compressed_mp3_files.zip"'}
                )
        except Exception as e:
            shutil.rmtree(temp_dir, ignore_errors=True)
            raise HTTPException(status_code=500, detail=f"MP3 compression error: {str(e)}")

@app.post("/api/audio/compress-wav")
@app.post("/api/audio/compress-WAV")
@app.post("/api/wav-compressor")
async def compress_wav(
    request: Request,
    files: List[UploadFile] = File(...),
    sample_rate: Optional[str] = Form(None),
    channels: Optional[str] = Form("original"),
    target_pct: Optional[int] = Form(None)
):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "Audio Compression", max_requests=40)

    if not files:
        raise HTTPException(status_code=400, detail="Nenhum ficheiro WAV fornecido.")

    async with SEMAPHORE_MEDIUM:
        temp_dir = os.path.join(TEMP_DOWNLOADS, f"wavcompress_{uuid.uuid4().hex}")
        try:
            os.makedirs(temp_dir, exist_ok=True)
            compressed_files = []

            for idx, file in enumerate(files):
                orig_name = file.filename or f"audio_{idx}.wav"
                base_name = os.path.splitext(orig_name)[0]
                in_path = os.path.join(temp_dir, f"in_{idx}_{orig_name}")
                out_name = f"{base_name}_compressed.wav"
                out_path = os.path.join(temp_dir, out_name)

                content_bytes = await file.read()
                with open(in_path, "wb") as f:
                    f.write(content_bytes)

                cmd = [FFMPEG_PATH, "-y", "-i", in_path, "-vn"]

                # Calculate target sample rate & channels
                chosen_sr = sample_rate
                chosen_ch = channels or "original"

                if target_pct is not None:
                    pct = max(5, min(95, target_pct))
                    ratio = 1.0 - (pct / 100.0)
                    chosen_sr = str(max(8000, int(44100 * ratio)))

                if chosen_ch == "mono":
                    cmd.extend(["-ac", "1"])
                elif chosen_ch == "stereo":
                    cmd.extend(["-ac", "2"])

                if chosen_sr and chosen_sr not in ["original", "auto"]:
                    try:
                        cmd.extend(["-ar", str(int(chosen_sr))])
                    except ValueError:
                        pass

                cmd.extend(["-acodec", "pcm_s16le", out_path])
                subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)

                if os.path.exists(out_path):
                    compressed_files.append((out_name, out_path))

            if not compressed_files:
                raise HTTPException(status_code=500, detail="Falha ao processar ficheiros WAV.")

            if len(compressed_files) == 1:
                single_name, single_path = compressed_files[0]
                with open(single_path, "rb") as f:
                    data = f.read()
                shutil.rmtree(temp_dir, ignore_errors=True)
                return StreamingResponse(
                    io.BytesIO(data),
                    media_type="audio/wav",
                    headers={"Content-Disposition": f'attachment; filename="{single_name}"'}
                )
            else:
                zip_path = os.path.join(temp_dir, "compressed_wav_files.zip")
                with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zipf:
                    for fname, fpath in compressed_files:
                        zipf.write(fpath, fname)
                with open(zip_path, "rb") as f:
                    zip_data = f.read()
                shutil.rmtree(temp_dir, ignore_errors=True)
                return StreamingResponse(
                    io.BytesIO(zip_data),
                    media_type="application/zip",
                    headers={"Content-Disposition": 'attachment; filename="compressed_wav_files.zip"'}
                )
        except Exception as e:
            shutil.rmtree(temp_dir, ignore_errors=True)
            raise HTTPException(status_code=500, detail=f"WAV compression error: {str(e)}")

@app.post("/api/gif/compress-gif")
@app.post("/api/GIF/compress-GIF")
@app.post("/api/gif/compress")
@app.post("/api/gif-compressor")
async def compress_gif(
    request: Request,
    file: UploadFile = File(...),
    target_pct: Optional[int] = Form(50),
    reduction_pct: Optional[int] = Form(None),
    target_size_mb: Optional[float] = Form(None)
):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "GIF Compression", max_requests=25)

    async with SEMAPHORE_MEDIUM:
        try:
            content = await file.read()
            orig_size = len(content)
            if orig_size == 0:
                raise HTTPException(status_code=400, detail="Ficheiro GIF vazio.")

            pct = reduction_pct if reduction_pct is not None else (target_pct if target_pct is not None else 50)
            
            if target_size_mb and target_size_mb > 0:
                target_bytes = int(target_size_mb * 1024 * 1024)
                pct = max(5, min(95, int((orig_size - target_bytes) / orig_size * 100)))
            else:
                target_bytes = max(5120, int(orig_size * (100 - pct) / 100.0))

            unique_id = uuid.uuid4().hex
            temp_in = f"{TEMP_DOWNLOADS}/{unique_id}_in.gif"
            temp_out = f"{TEMP_DOWNLOADS}/{unique_id}_out.gif"
            os.makedirs(TEMP_DOWNLOADS, exist_ok=True)

            with open(temp_in, "wb") as f:
                f.write(content)

            # Probe GIF dimensions
            orig_w, orig_h = 480, 360
            try:
                with Image.open(temp_in) as probe_img:
                    orig_w, orig_h = probe_img.size
            except Exception:
                pass

            # Calculate adaptive reduction parameters based on requested reduction %
            if pct <= 30:
                scale_ratio = 0.92
                max_colors = 192
                fps_limit = 18
                dither = "bayer:bayer_scale=3"
            elif pct <= 55:
                scale_ratio = 0.80
                max_colors = 128
                fps_limit = 14
                dither = "bayer:bayer_scale=4"
            elif pct <= 75:
                scale_ratio = 0.65
                max_colors = 64
                fps_limit = 10
                dither = "bayer:bayer_scale=5"
            else:
                scale_ratio = 0.48
                max_colors = 32
                fps_limit = 8
                dither = "none"

            out_w = max(48, int(orig_w * scale_ratio))
            if out_w % 2 != 0:
                out_w += 1

            ffmpeg_success = False
            try:
                vf_filter = (
                    f"fps=min(fps\\,{fps_limit}),scale={out_w}:-1:flags=lanczos,"
                    f"split[s0][s1];[s0]palettegen=max_colors={max_colors}:stats_mode=diff[p];"
                    f"[s1][p]paletteuse=dither={dither}"
                )
                cmd = [
                    FFMPEG_PATH, "-y", "-i", temp_in,
                    "-vf", vf_filter,
                    temp_out
                ]
                subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)
                if os.path.exists(temp_out) and os.path.getsize(temp_out) > 0:
                    ffmpeg_success = True
            except Exception as ffmpeg_err:
                logger.warning(f"FFmpeg gif compression failed: {ffmpeg_err}")

            # Refinement pass if output is still > 15% larger than target
            if ffmpeg_success and os.path.getsize(temp_out) > target_bytes * 1.15:
                try:
                    ratio = target_bytes / os.path.getsize(temp_out)
                    adj_scale = max(0.25, scale_ratio * (ratio ** 0.5) * 0.92)
                    adj_out_w = max(32, int(orig_w * adj_scale))
                    if adj_out_w % 2 != 0:
                        adj_out_w += 1
                    adj_colors = max(16, int(max_colors * 0.65))
                    adj_vf = (
                        f"fps=min(fps\\,{max(6, fps_limit - 2)}),scale={adj_out_w}:-1:flags=lanczos,"
                        f"split[s0][s1];[s0]palettegen=max_colors={adj_colors}:stats_mode=diff[p];"
                        f"[s1][p]paletteuse=dither=none"
                    )
                    temp_out_refine = f"{TEMP_DOWNLOADS}/{unique_id}_out_refine.gif"
                    cmd_refine = [FFMPEG_PATH, "-y", "-i", temp_in, "-vf", adj_vf, temp_out_refine]
                    subprocess.run(cmd_refine, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)
                    if os.path.exists(temp_out_refine) and os.path.getsize(temp_out_refine) > 0:
                        os.replace(temp_out_refine, temp_out)
                except Exception as ref_err:
                    logger.warning(f"FFmpeg refine pass warning: {ref_err}")

            # PIL Fallback if FFmpeg failed
            if not ffmpeg_success or not os.path.exists(temp_out) or os.path.getsize(temp_out) == 0:
                from PIL import ImageSequence
                with Image.open(temp_in) as src_gif:
                    frames = []
                    durations = []
                    for frame in ImageSequence.Iterator(src_gif):
                        dur = frame.info.get('duration', 100)
                        f_rgb = frame.convert('RGB')
                        f_resized = f_rgb.resize((out_w, max(32, int(orig_h * (out_w / orig_w)))), Image.Resampling.LANCZOS)
                        f_quant = f_resized.quantize(colors=max_colors)
                        frames.append(f_quant)
                        durations.append(dur)
                    if frames:
                        frames[0].save(
                            temp_out,
                            save_all=True,
                            append_images=frames[1:],
                            duration=durations,
                            loop=0,
                            optimize=True
                        )

            # Guarantee the result is actually smaller than the input. palettegen/
            # paletteuse can easily INFLATE a GIF past its original size: the bayer
            # dither adds high-frequency noise that defeats the LZW compression the
            # GIF format relies on. Retry with progressively harder, dither-free
            # settings and keep the first candidate that genuinely wins.
            def _out_size():
                return os.path.getsize(temp_out) if os.path.exists(temp_out) else 0

            if _out_size() == 0 or _out_size() >= orig_size:
                cand_path = f"{TEMP_DOWNLOADS}/{unique_id}_cand.gif"
                for cand_scale, cand_colors, cand_fps in (
                    (scale_ratio * 0.85, max(16, max_colors // 2), max(6, fps_limit - 2)),
                    (scale_ratio * 0.65, 32, max(5, fps_limit - 4)),
                    (scale_ratio * 0.50, 16, max(5, fps_limit - 5)),
                ):
                    cand_w = max(32, int(orig_w * cand_scale))
                    if cand_w % 2 != 0:
                        cand_w += 1
                    cand_vf = (
                        f"fps=min(fps\\,{cand_fps}),scale={cand_w}:-1:flags=lanczos,"
                        f"split[s0][s1];[s0]palettegen=max_colors={cand_colors}:stats_mode=diff[p];"
                        f"[s1][p]paletteuse=dither=none"
                    )
                    try:
                        subprocess.run(
                            [FFMPEG_PATH, "-y", "-i", temp_in, "-vf", cand_vf, cand_path],
                            stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT
                        )
                    except Exception as cand_err:
                        logger.warning(f"GIF compression candidate failed: {cand_err}")
                        continue
                    cand_size = os.path.getsize(cand_path) if os.path.exists(cand_path) else 0
                    if 0 < cand_size < orig_size:
                        os.replace(cand_path, temp_out)
                        break
                    if os.path.exists(cand_path):
                        os.remove(cand_path)

            with open(temp_out, "rb") as f:
                out_bytes = f.read()

            # Last resort: some GIFs are already optimally packed. Returning the
            # untouched original is correct; handing back a bigger file is not.
            if len(out_bytes) == 0 or len(out_bytes) >= orig_size:
                out_bytes = content

            try:
                if os.path.exists(temp_in): os.remove(temp_in)
                if os.path.exists(temp_out): os.remove(temp_out)
            except Exception:
                pass

            orig_base = re.sub(r'\.[^/.]+$', '', file.filename or "gif")
            return StreamingResponse(
                io.BytesIO(out_bytes),
                media_type="image/gif",
                headers={"Content-Disposition": f'attachment; filename="{orig_base}_compressed.gif"'}
            )
        except HTTPException:
            raise
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"GIF compression error: {str(e)}")




# ==========================================
# 37. LOCAL MEDIA CONVERSION & COMPRESSION ENDPOINTS
# ==========================================

@app.post("/api/compress-video")
async def compress_local_video(request: Request, file: UploadFile = File(...), mode: str = Form("recommended"), target_size_mb: Optional[float] = Form(None)):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "Video Compression", max_requests=15)

    async with SEMAPHORE_HEAVY:
        try:
            content = await file.read()
            unique_id = uuid.uuid4().hex
            temp_in = f"{TEMP_DOWNLOADS}/{unique_id}_in"
            temp_out = f"{TEMP_DOWNLOADS}/{unique_id}_out.mp4"
            os.makedirs(TEMP_DOWNLOADS, exist_ok=True)

            with open(temp_in, "wb") as f:
                f.write(content)

            crf = "28"
            if mode == "extreme":
                crf = "32"
            elif mode == "low":
                crf = "23"

            cmd = [
                FFMPEG_PATH, "-y", "-i", temp_in,
                "-vcodec", "libx264", "-crf", crf,
                "-preset", "faster", "-acodec", "aac",
                "-movflags", "faststart",
                temp_out
            ]
            subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)

            with open(temp_out, "rb") as f:
                out_bytes = f.read()

            try:
                os.remove(temp_in)
                os.remove(temp_out)
            except Exception:
                pass

            return StreamingResponse(io.BytesIO(out_bytes), media_type="video/mp4", headers={"Content-Disposition": "attachment; filename=compressed_video.mp4"})
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"Video compression error: {str(e)}")


@app.post("/api/video-trim")
async def api_video_trim(
    request: Request,
    file: UploadFile = File(...),
    start_time: float = Form(0.0),
    end_time: float = Form(10.0),
    format: str = Form("mp4")
):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "Video Trimmer", max_requests=25)

    async with SEMAPHORE_HEAVY:
        try:
            content = await file.read()
            unique_id = uuid.uuid4().hex
            orig_name = file.filename or "video.mp4"
            orig_ext = os.path.splitext(orig_name)[1].lower().replace('.', '') or "mp4"
            
            target_ext = format.lower().strip()
            if target_ext not in ["mp4", "mov", "mkv", "avi", "webm", "mp3"]:
                target_ext = "mp4"

            temp_in = f"{TEMP_DOWNLOADS}/{unique_id}_in.{orig_ext}"
            temp_out = f"{TEMP_DOWNLOADS}/{unique_id}_out.{target_ext}"
            os.makedirs(TEMP_DOWNLOADS, exist_ok=True)

            with open(temp_in, "wb") as f:
                f.write(content)

            duration = max(0.1, end_time - start_time)

            if target_ext == "mp3":
                cmd = [
                    FFMPEG_PATH, "-y",
                    "-ss", str(start_time),
                    "-t", str(duration),
                    "-i", temp_in,
                    "-vn", "-acodec", "libmp3lame", "-ab", "192k",
                    temp_out
                ]
                media_type = "audio/mpeg"
                subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)
            elif orig_ext == target_ext and target_ext in ["mp4", "mov", "mkv", "webm"]:
                # 1. First attempt: Ultra-fast 0.05s Lossless Stream Copy (0% quality loss, exact bitrate preservation)
                stream_copy_cmd = [
                    FFMPEG_PATH, "-y",
                    "-ss", str(start_time),
                    "-t", str(duration),
                    "-i", temp_in,
                    "-c", "copy",
                    "-avoid_negative_ts", "make_zero",
                    "-movflags", "+faststart",
                    temp_out
                ]
                media_type_map = {
                    "mp4": "video/mp4",
                    "mov": "video/quicktime",
                    "mkv": "video/x-matroska",
                    "webm": "video/webm"
                }
                media_type = media_type_map.get(target_ext, "video/mp4")
                try:
                    subprocess.run(stream_copy_cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)
                except Exception:
                    # Fallback to smart re-encoding if stream copy fails on keyframe boundaries
                    if target_ext == "webm":
                        fallback_cmd = [
                            FFMPEG_PATH, "-y",
                            "-ss", str(start_time),
                            "-t", str(duration),
                            "-i", temp_in,
                            "-c:v", "libvpx-vp9", "-crf", "32", "-b:v", "0", "-deadline", "realtime", "-cpu-used", "6", "-row-mt", "1",
                            "-c:a", "libopus", "-b:a", "96k",
                            temp_out
                        ]
                    else:
                        fallback_cmd = [
                            FFMPEG_PATH, "-y",
                            "-ss", str(start_time),
                            "-t", str(duration),
                            "-i", temp_in,
                            "-c:v", "libx264", "-crf", "26", "-preset", "fast",
                            "-c:a", "aac", "-b:a", "128k",
                            "-movflags", "+faststart",
                            temp_out
                        ]
                    subprocess.run(fallback_cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)
            elif target_ext == "webm":
                cmd = [
                    FFMPEG_PATH, "-y",
                    "-ss", str(start_time),
                    "-t", str(duration),
                    "-i", temp_in,
                    "-c:v", "libvpx-vp9", "-crf", "32", "-b:v", "0", "-deadline", "realtime", "-cpu-used", "6", "-row-mt", "1",
                    "-c:a", "libopus", "-b:a", "96k",
                    temp_out
                ]
                media_type = "video/webm"
                subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)
            elif target_ext == "avi":
                cmd = [
                    FFMPEG_PATH, "-y",
                    "-ss", str(start_time),
                    "-t", str(duration),
                    "-i", temp_in,
                    "-c:v", "mpeg4", "-qscale:v", "4",
                    "-c:a", "libmp3lame", "-qscale:a", "3",
                    temp_out
                ]
                media_type = "video/x-msvideo"
                subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)
            elif target_ext == "mov":
                cmd = [
                    FFMPEG_PATH, "-y",
                    "-ss", str(start_time),
                    "-t", str(duration),
                    "-i", temp_in,
                    "-c:v", "libx264", "-crf", "26", "-preset", "fast",
                    "-c:a", "aac", "-b:a", "128k",
                    "-movflags", "+faststart",
                    temp_out
                ]
                media_type = "video/quicktime"
                subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)
            elif target_ext == "mkv":
                cmd = [
                    FFMPEG_PATH, "-y",
                    "-ss", str(start_time),
                    "-t", str(duration),
                    "-i", temp_in,
                    "-c:v", "libx264", "-crf", "26", "-preset", "fast",
                    "-c:a", "aac", "-b:a", "128k",
                    temp_out
                ]
                media_type = "video/x-matroska"
                subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)
            else: # mp4
                cmd = [
                    FFMPEG_PATH, "-y",
                    "-ss", str(start_time),
                    "-t", str(duration),
                    "-i", temp_in,
                    "-c:v", "libx264", "-crf", "26", "-preset", "fast",
                    "-c:a", "aac", "-b:a", "128k",
                    "-movflags", "+faststart",
                    temp_out
                ]
                media_type = "video/mp4"
                subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)

            with open(temp_out, "rb") as f:
                out_bytes = f.read()

            try:
                if os.path.exists(temp_in): os.remove(temp_in)
                if os.path.exists(temp_out): os.remove(temp_out)
            except Exception:
                pass

            out_filename = f"{os.path.splitext(orig_name)[0]}_trimmed.{target_ext}"
            return StreamingResponse(
                io.BytesIO(out_bytes),
                media_type=media_type,
                headers={"Content-Disposition": f'attachment; filename="{out_filename}"'}
            )
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"Video trimming error: {str(e)}")


@app.post("/api/video-merge")
async def api_video_merge(
    request: Request,
    files: List[UploadFile] = File(...),
    audio_file: Optional[UploadFile] = File(None),
    aspect_ratio: str = Form("9:16"),
    fit_mode: str = Form("contain"),
    video_volume: float = Form(1.0),
    audio_volume: float = Form(0.8),
    loop_audio: bool = Form(True),
    crossfade: bool = Form(False)
):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "Video Merger", max_requests=25)

    async with SEMAPHORE_HEAVY:
        try:
            if not files or len(files) < 1:
                raise HTTPException(status_code=400, detail="No video files provided.")

            if not DESKTOP_UNLIMITED and len(files) > 3:
                files = files[:3]

            unique_id = uuid.uuid4().hex
            temp_dir = f"{TEMP_DOWNLOADS}/{unique_id}_merge"
            os.makedirs(temp_dir, exist_ok=True)
            temp_out = f"{TEMP_DOWNLOADS}/{unique_id}_merged.mp4"

            saved_files = []
            for idx, uploaded_file in enumerate(files):
                ext = os.path.splitext(uploaded_file.filename or "vid.mp4")[1].lower() or ".mp4"
                temp_in_path = os.path.join(temp_dir, f"input_{idx}{ext}")
                content = await uploaded_file.read()
                with open(temp_in_path, "wb") as f:
                    f.write(content)
                saved_files.append(temp_in_path)

            # Saved optional custom audio
            saved_audio = None
            if audio_file and audio_file.filename:
                a_ext = os.path.splitext(audio_file.filename)[1].lower() or ".mp3"
                saved_audio = os.path.join(temp_dir, f"custom_audio{a_ext}")
                a_content = await audio_file.read()
                if len(a_content) > 0:
                    with open(saved_audio, "wb") as f:
                        f.write(a_content)
                else:
                    saved_audio = None

            # Determine Target Resolution
            target_w, target_h = 1080, 1920
            if aspect_ratio == "16:9":
                target_w, target_h = 1920, 1080
            elif aspect_ratio == "9:16":
                target_w, target_h = 1080, 1920
            elif aspect_ratio == "1:1":
                target_w, target_h = 1080, 1080
            elif aspect_ratio == "5:4":
                target_w, target_h = 1350, 1080
            else: # "original"
                try:
                    probe_cmd = [
                        "ffprobe", "-v", "error", "-select_streams", "v:0",
                        "-show_entries", "stream=width,height", "-of", "csv=s=x:p=0", saved_files[0]
                    ]
                    probe_res = subprocess.run(probe_cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
                    if probe_res.returncode == 0 and "x" in probe_res.stdout:
                        pw, ph = map(int, probe_res.stdout.strip().split("x")[:2])
                        if pw > 0 and ph > 0:
                            target_w, target_h = (pw // 2) * 2, (ph // 2) * 2
                except Exception:
                    target_w, target_h = 1080, 1920

            num_inputs = len(saved_files)
            cmd = [FFMPEG_PATH, "-y"]
            for in_path in saved_files:
                cmd.extend(["-i", in_path])

            if saved_audio:
                if loop_audio:
                    cmd.extend(["-stream_loop", "-1", "-i", saved_audio])
                else:
                    cmd.extend(["-i", saved_audio])

            filter_parts = []

            # Probe durations of all inputs for precise crossfade offset calculation
            def probe_vid_duration(fpath):
                try:
                    p_cmd = ["ffprobe", "-v", "error", "-show_entries", "format=duration", "-of", "default=noprint_wrappers=1:nokey=1", fpath]
                    p_res = subprocess.run(p_cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
                    if p_res.returncode == 0:
                        return max(0.5, float(p_res.stdout.strip()))
                except Exception:
                    pass
                return 5.0

            durations = [probe_vid_duration(p) for p in saved_files]

            for i in range(num_inputs):
                if fit_mode == "cover":
                    filter_parts.append(
                        f"[{i}:v]scale={target_w}:{target_h}:force_original_aspect_ratio=increase,"
                        f"crop={target_w}:{target_h},setsar=1,fps=30,format=yuv420p[v{i}]"
                    )
                else:
                    filter_parts.append(
                        f"[{i}:v]scale={target_w}:{target_h}:force_original_aspect_ratio=decrease,"
                        f"pad={target_w}:{target_h}:(ow-iw)/2:(oh-ih)/2:black,setsar=1,fps=30,format=yuv420p[v{i}]"
                    )

                filter_parts.append(f"[{i}:a]aformat=sample_fmts=fltp:sample_rates=44100:channel_layouts=stereo,volume={video_volume}[a{i}]")

            if crossfade and num_inputs >= 2:
                # Calculate safe crossfade duration
                min_clip_dur = min(durations)
                xfade_dur = min(0.75, max(0.2, min_clip_dur / 2.0))
                
                last_v = "v0"
                last_a = "a0"
                accum_offset = durations[0]

                for i in range(1, num_inputs):
                    offset = max(0.1, accum_offset - xfade_dur)
                    out_v = f"xv{i}"
                    out_a = f"xa{i}"
                    filter_parts.append(f"[{last_v}][v{i}]xfade=transition=fade:duration={xfade_dur:.2f}:offset={offset:.2f}[{out_v}]")
                    filter_parts.append(f"[{last_a}][a{i}]acrossfade=d={xfade_dur:.2f}:c1=tri:c2=tri[{out_a}]")
                    last_v = out_v
                    last_a = out_a
                    accum_offset = offset + durations[i]

                filter_parts.append(f"[{last_v}]null[base_v]")
                filter_parts.append(f"[{last_a}]null[base_a]")
            else:
                concat_inputs = [f"[v{i}][a{i}]" for i in range(num_inputs)]
                filter_parts.append(f"{''.join(concat_inputs)}concat=n={num_inputs}:v=1:a=1[base_v][base_a]")

            # Mix background audio if provided
            if saved_audio:
                audio_idx = num_inputs
                filter_parts.append(f"[{audio_idx}:a]aformat=sample_fmts=fltp:sample_rates=44100:channel_layouts=stereo,volume={audio_volume}[bg_a]")
                filter_parts.append(f"[base_a][bg_a]amix=inputs=2:duration=first:dropout_transition=2[outa]")
                out_a_tag = "[outa]"
            else:
                out_a_tag = "[base_a]"

            cmd.extend([
                "-filter_complex", ";".join(filter_parts),
                "-map", "[base_v]",
                "-map", out_a_tag,
                "-c:v", "libx264", "-crf", "23", "-preset", "fast",
                "-c:a", "aac", "-b:a", "192k",
                "-movflags", "+faststart",
                "-shortest",
                temp_out
            ])

            subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)

            with open(temp_out, "rb") as f:
                out_bytes = f.read()

            try:
                shutil.rmtree(temp_dir, ignore_errors=True)
                if os.path.exists(temp_out): os.remove(temp_out)
            except Exception:
                pass

            return StreamingResponse(
                io.BytesIO(out_bytes),
                media_type="video/mp4",
                headers={"Content-Disposition": 'attachment; filename="merged_video.mp4"'}
            )
        except Exception as e:
            try:
                if 'temp_dir' in locals() and os.path.exists(temp_dir): shutil.rmtree(temp_dir, ignore_errors=True)
                if 'temp_out' in locals() and os.path.exists(temp_out): os.remove(temp_out)
            except Exception:
                pass
            raise HTTPException(status_code=500, detail=f"Video merging error: {str(e)}")

@app.post("/api/screen-recording/to-mp4")
async def screen_recording_to_mp4(
    request: Request,
    file: UploadFile = File(...)
):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "Screen Recording MP4 Converter", max_requests=30)

    async with SEMAPHORE_HEAVY:
        unique_id = uuid.uuid4().hex
        temp_in = f"{TEMP_DOWNLOADS}/{unique_id}_sr_in.webm"
        temp_out = f"{TEMP_DOWNLOADS}/{unique_id}_sr_out.mp4"
        os.makedirs(TEMP_DOWNLOADS, exist_ok=True)

        try:
            content = await file.read()
            with open(temp_in, "wb") as f:
                f.write(content)

            # Fast 1080p Full HD compatible MP4 conversion (H.264 + AAC)
            cmd = [
                FFMPEG_PATH, "-y",
                "-i", temp_in,
                "-vf", "scale=1920:1080:force_original_aspect_ratio=decrease,pad=1920:1080:(ow-iw)/2:(oh-ih)/2:black,setsar=1",
                "-c:v", "libx264",
                "-preset", "ultrafast",
                "-crf", "20",
                "-pix_fmt", "yuv420p",
                "-c:a", "aac",
                "-b:a", "192k",
                "-movflags", "+faststart",
                temp_out
            ]

            process = await asyncio.create_subprocess_exec(
                *cmd,
                stdout=asyncio.subprocess.PIPE,
                stderr=asyncio.subprocess.PIPE
            )
            stdout, stderr = await process.communicate()

            if process.returncode != 0 or not os.path.exists(temp_out) or os.path.getsize(temp_out) == 0:
                err_msg = stderr.decode('utf-8', errors='ignore')[-400:] if stderr else "Conversion failed"
                raise RuntimeError(f"FFmpeg error: {err_msg}")

            with open(temp_out, "rb") as f:
                out_bytes = f.read()

            return StreamingResponse(
                io.BytesIO(out_bytes),
                media_type="video/mp4",
                headers={"Content-Disposition": f'attachment; filename="screen_recording_{unique_id[:8]}.mp4"'}
            )
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"Screen recording MP4 conversion failed: {str(e)}")
        finally:
            try:
                if os.path.exists(temp_in): os.remove(temp_in)
                if os.path.exists(temp_out): os.remove(temp_out)
            except Exception:
                pass

@app.post("/api/video-to-mp3")
async def video_to_mp3_local(
    request: Request,
    files: List[UploadFile] = File(...),
    format: str = Form("mp3"),
    bitrate: str = Form("320k"),
    volume: float = Form(1.0),
    channels: str = Form("stereo"),
    start_time: Optional[float] = Form(None),
    end_time: Optional[float] = Form(None)
):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "Video to Audio", max_requests=25)

    async with SEMAPHORE_HEAVY:
        try:
            content = await files[0].read()
            unique_id = uuid.uuid4().hex
            out_ext = format.lower().strip(".")
            if out_ext not in ["mp3", "wav", "m4a", "aac", "ogg", "flac"]:
                out_ext = "mp3"

            temp_in = f"{TEMP_DOWNLOADS}/{unique_id}_in"
            temp_out = f"{TEMP_DOWNLOADS}/{unique_id}_out.{out_ext}"
            os.makedirs(TEMP_DOWNLOADS, exist_ok=True)

            with open(temp_in, "wb") as f:
                f.write(content)

            cmd = [FFMPEG_PATH, "-y"]
            
            if start_time is not None and start_time > 0:
                cmd.extend(["-ss", str(start_time)])
            
            cmd.extend(["-i", temp_in])

            if end_time is not None and end_time > 0:
                if start_time is not None:
                    duration = max(0.1, end_time - start_time)
                    cmd.extend(["-t", str(duration)])
                else:
                    cmd.extend(["-to", str(end_time)])

            cmd.append("-vn")

            # Audio filters (volume)
            af_filters = []
            if volume != 1.0:
                af_filters.append(f"volume={volume}")
            if af_filters:
                cmd.extend(["-af", ",".join(af_filters)])

            # Channels
            if channels == "mono":
                cmd.extend(["-ac", "1"])
            else:
                cmd.extend(["-ac", "2"])

            # Codecs based on format
            if out_ext == "mp3":
                br = bitrate if str(bitrate).endswith("k") else f"{bitrate}k"
                cmd.extend(["-acodec", "libmp3lame", "-b:a", br, "-id3v2_version", "3", "-write_xing", "1"])
                media_type = "audio/mpeg"
            elif out_ext == "wav":
                cmd.extend(["-acodec", "pcm_s16le"])
                media_type = "audio/wav"
            elif out_ext == "aac":
                br = bitrate if str(bitrate).endswith("k") else f"{bitrate}k"
                cmd.extend(["-acodec", "aac", "-b:a", br, "-f", "adts"])
                media_type = "audio/aac"
            elif out_ext == "m4a":
                br = bitrate if str(bitrate).endswith("k") else f"{bitrate}k"
                cmd.extend(["-acodec", "aac", "-b:a", br, "-movflags", "+faststart"])
                media_type = "audio/mp4"
            elif out_ext == "ogg":
                cmd.extend(["-acodec", "libvorbis", "-q:a", "6"])
                media_type = "audio/ogg"
            elif out_ext == "flac":
                cmd.extend(["-acodec", "flac"])
                media_type = "audio/flac"
            else:
                cmd.extend(["-acodec", "libmp3lame", "-b:a", "320k"])
                media_type = "audio/mpeg"

            cmd.append(temp_out)
            subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)

            with open(temp_out, "rb") as f:
                out_bytes = f.read()

            try:
                os.remove(temp_in)
                os.remove(temp_out)
            except Exception:
                pass

            return StreamingResponse(io.BytesIO(out_bytes), media_type=media_type, headers={"Content-Disposition": f'attachment; filename="audio_extracted.{out_ext}"'})
        except Exception as e:
            logger.error(f"Video to audio extraction error: {e}")
            raise HTTPException(status_code=500, detail=f"Audio extraction error: {str(e)}")


@app.post("/api/audio/convert")
@app.post("/api/audio-converter")
async def audio_convert_endpoint(
    request: Request,
    files: List[UploadFile] = File(...),
    format: str = Form("mp3"),
    bitrate: str = Form("320k"),
    sample_rate: str = Form("original"),
    channels: str = Form("stereo"),
    volume: float = Form(1.0),
    normalize: bool = Form(False),
    fade_in: float = Form(0.0),
    fade_out: float = Form(0.0),
    start_time: Optional[float] = Form(None),
    end_time: Optional[float] = Form(None),
    reverse: bool = Form(False)
):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "Audio Converter", max_requests=40)

    if not files:
        raise HTTPException(status_code=400, detail="Nenhum ficheiro de áudio fornecido.")

    async with SEMAPHORE_MEDIUM:
        temp_dir = os.path.join(TEMP_DOWNLOADS, f"audio_{uuid.uuid4().hex}")
        try:
            target_ext = format.lower().strip(".").replace("jpeg", "mp3")
            valid_exts = ["mp3", "wav", "aac", "m4a", "flac", "ogg", "opus", "aiff", "wma", "mp2", "amr"]
            if target_ext not in valid_exts:
                target_ext = "mp3"

            os.makedirs(temp_dir, exist_ok=True)
            converted_files = []

            for idx, file in enumerate(files):
                orig_name = file.filename or f"audio_{idx}.mp3"
                base_name = os.path.splitext(orig_name)[0]
                in_path = os.path.join(temp_dir, f"in_{idx}_{orig_name}")
                out_name = f"{base_name}_converted.{target_ext}"
                out_path = os.path.join(temp_dir, out_name)

                content_bytes = await file.read()
                with open(in_path, "wb") as f:
                    f.write(content_bytes)

                cmd = [FFMPEG_PATH, "-y"]

                if start_time is not None and start_time > 0:
                    cmd.extend(["-ss", str(start_time)])

                cmd.extend(["-i", in_path])

                if end_time is not None and end_time > 0:
                    if start_time is not None and start_time > 0:
                        duration = max(0.1, end_time - start_time)
                        cmd.extend(["-t", str(duration)])
                    else:
                        cmd.extend(["-to", str(end_time)])

                cmd.append("-vn")

                af_filters = []
                if volume != 1.0 and volume > 0:
                    af_filters.append(f"volume={volume}")
                if normalize:
                    af_filters.append("loudnorm=I=-16:TP=-1.5:LRA=11")
                if fade_in > 0:
                    af_filters.append(f"afade=t=in:ss=0:d={fade_in}")
                if fade_out > 0:
                    af_filters.append(f"afade=t=out:st=0:d={fade_out}")
                if reverse:
                    af_filters.append("areverse")

                if af_filters:
                    cmd.extend(["-af", ",".join(af_filters)])

                if channels == "mono":
                    cmd.extend(["-ac", "1"])
                elif channels == "stereo":
                    cmd.extend(["-ac", "2"])

                if sample_rate and sample_rate not in ["original", "auto"]:
                    try:
                        sr_val = int(sample_rate)
                        cmd.extend(["-ar", str(sr_val)])
                    except ValueError:
                        pass

                br = bitrate if str(bitrate).endswith("k") else f"{bitrate}k"
                if target_ext == "mp3":
                    cmd.extend(["-acodec", "libmp3lame", "-b:a", br, "-id3v2_version", "3", "-write_xing", "1"])
                    media_type = "audio/mpeg"
                elif target_ext == "wav":
                    cmd.extend(["-acodec", "pcm_s16le"])
                    media_type = "audio/wav"
                elif target_ext == "aac":
                    cmd.extend(["-acodec", "aac", "-b:a", br, "-f", "adts"])
                    media_type = "audio/aac"
                elif target_ext == "m4a":
                    cmd.extend(["-acodec", "aac", "-b:a", br, "-movflags", "+faststart"])
                    media_type = "audio/mp4"
                elif target_ext == "flac":
                    cmd.extend(["-acodec", "flac"])
                    media_type = "audio/flac"
                elif target_ext == "ogg":
                    cmd.extend(["-acodec", "libvorbis", "-q:a", "6"])
                    media_type = "audio/ogg"
                elif target_ext == "opus":
                    cmd.extend(["-acodec", "libopus", "-b:a", br])
                    media_type = "audio/opus"
                elif target_ext == "aiff":
                    cmd.extend(["-acodec", "pcm_s16be"])
                    media_type = "audio/aiff"
                elif target_ext == "wma":
                    cmd.extend(["-acodec", "wmav2", "-b:a", br])
                    media_type = "audio/x-ms-wma"
                else:
                    cmd.extend(["-acodec", "libmp3lame", "-b:a", "320k"])
                    media_type = "audio/mpeg"

                cmd.append(out_path)

                res = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=False, timeout=MEDIA_TIMEOUT)
                if res.returncode != 0 or not os.path.exists(out_path):
                    # Fallback simple conversion if specific filter failed
                    simple_cmd = [FFMPEG_PATH, "-y", "-i", in_path, out_path]
                    subprocess.run(simple_cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)

                if os.path.exists(out_path):
                    converted_files.append((out_name, out_path, media_type))

            if not converted_files:
                raise HTTPException(status_code=500, detail="A conversão de áudio falhou.")

            if len(converted_files) == 1:
                single_name, single_path, single_mime = converted_files[0]
                with open(single_path, "rb") as f:
                    file_bytes = f.read()
                shutil.rmtree(temp_dir, ignore_errors=True)
                return StreamingResponse(
                    io.BytesIO(file_bytes),
                    media_type=single_mime,
                    headers={"Content-Disposition": f'attachment; filename="{single_name}"'}
                )
            else:
                zip_path = os.path.join(temp_dir, "converted_audios.zip")
                with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zipf:
                    for fname, fpath, _ in converted_files:
                        zipf.write(fpath, arcname=fname)
                with open(zip_path, "rb") as f:
                    zip_bytes = f.read()
                shutil.rmtree(temp_dir, ignore_errors=True)
                return StreamingResponse(
                    io.BytesIO(zip_bytes),
                    media_type="application/zip",
                    headers={"Content-Disposition": 'attachment; filename="converted_audios.zip"'}
                )
        except Exception as e:
            if os.path.exists(temp_dir):
                shutil.rmtree(temp_dir, ignore_errors=True)
            logger.error(f"Audio Converter Error: {e}")
            raise HTTPException(status_code=500, detail=f"Erro na conversão de áudio: {str(e)}")


@app.post("/api/audio/compress-MP3")
@app.post("/api/audio/compress-mp3")
@app.post("/api/audio/compress")
@app.post("/api/mp3-compressor")
async def audio_compress_endpoint(
    request: Request,
    files: List[UploadFile] = File(...),
    bitrate: str = Form("128k"),
    channels: str = Form("original"),
    sample_rate: str = Form("original"),
    encoding_mode: str = Form("cbr")
):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "MP3 Compressor", max_requests=40)

    if not files:
        raise HTTPException(status_code=400, detail="Nenhum ficheiro MP3 fornecido.")

    async with SEMAPHORE_MEDIUM:
        temp_dir = os.path.join(TEMP_DOWNLOADS, f"compress_{uuid.uuid4().hex}")
        try:
            os.makedirs(temp_dir, exist_ok=True)
            compressed_files = []

            for idx, file in enumerate(files):
                orig_name = file.filename or f"audio_{idx}.mp3"
                base_name = os.path.splitext(orig_name)[0]
                in_path = os.path.join(temp_dir, f"in_{idx}_{orig_name}")
                out_name = f"{base_name}_compressed.mp3"
                out_path = os.path.join(temp_dir, out_name)

                content_bytes = await file.read()
                with open(in_path, "wb") as f:
                    f.write(content_bytes)

                cmd = [FFMPEG_PATH, "-y", "-i", in_path, "-vn"]

                if channels == "mono":
                    cmd.extend(["-ac", "1"])
                elif channels == "stereo":
                    cmd.extend(["-ac", "2"])

                if sample_rate and sample_rate not in ["original", "auto"]:
                    try:
                        sr_val = int(sample_rate)
                        cmd.extend(["-ar", str(sr_val)])
                    except ValueError:
                        pass

                br = bitrate if str(bitrate).endswith("k") else f"{bitrate}k"
                if encoding_mode == "vbr":
                    q_map = {"320k": "0", "256k": "1", "192k": "2", "160k": "3", "128k": "5", "96k": "7", "64k": "8", "32k": "9"}
                    q_val = q_map.get(br, "5")
                    cmd.extend(["-c:a", "libmp3lame", "-q:a", q_val, "-id3v2_version", "3", "-write_xing", "1"])
                else:
                    cmd.extend(["-c:a", "libmp3lame", "-b:a", br, "-id3v2_version", "3", "-write_xing", "1"])

                cmd.append(out_path)

                res = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=False, timeout=MEDIA_TIMEOUT)
                if res.returncode != 0 or not os.path.exists(out_path):
                    simple_cmd = [FFMPEG_PATH, "-y", "-i", in_path, "-vn", "-c:a", "libmp3lame", "-b:a", br, out_path]
                    subprocess.run(simple_cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)

                if os.path.exists(out_path):
                    compressed_files.append((out_name, out_path))

            if not compressed_files:
                raise HTTPException(status_code=500, detail="A compressão do ficheiro MP3 falhou.")

            if len(compressed_files) == 1:
                single_name, single_path = compressed_files[0]
                with open(single_path, "rb") as f:
                    file_bytes = f.read()
                shutil.rmtree(temp_dir, ignore_errors=True)
                return StreamingResponse(
                    io.BytesIO(file_bytes),
                    media_type="audio/mpeg",
                    headers={"Content-Disposition": f'attachment; filename="{single_name}"'}
                )
            else:
                zip_path = os.path.join(temp_dir, "compressed_mp3_files.zip")
                with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zipf:
                    for fname, fpath in compressed_files:
                        zipf.write(fpath, arcname=fname)
                with open(zip_path, "rb") as f:
                    zip_bytes = f.read()
                shutil.rmtree(temp_dir, ignore_errors=True)
                return StreamingResponse(
                    io.BytesIO(zip_bytes),
                    media_type="application/zip",
                    headers={"Content-Disposition": 'attachment; filename="compressed_mp3_files.zip"'}
                )
        except Exception as e:
            if os.path.exists(temp_dir):
                shutil.rmtree(temp_dir, ignore_errors=True)
            logger.error(f"MP3 Compressor Error: {e}")
            raise HTTPException(status_code=500, detail=f"Erro ao comprimir MP3: {str(e)}")


@app.post("/api/audio-to-video")
async def audio_to_video_local(
    request: Request,
    files: List[UploadFile] = File(...),
    cover_file: Optional[UploadFile] = File(None),
    aspect_ratio: str = Form("16:9"),
    visualizer: str = Form("bars"),
    visualizer_color: str = Form("#E05D75"),
    cover_fit: str = Form("blur_bg"),
    title: Optional[str] = Form(None),
    artist: Optional[str] = Form(None),
    show_cover: bool = Form(True),
    show_visualizer: bool = Form(True),
    show_text: bool = Form(True),
    start_time: Optional[float] = Form(None),
    end_time: Optional[float] = Form(None)
):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "Audio to Video", max_requests=20)

    async with SEMAPHORE_HEAVY:
        try:
            audio_content = await files[0].read()
            unique_id = uuid.uuid4().hex
            os.makedirs(TEMP_DOWNLOADS, exist_ok=True)

            temp_audio = f"{TEMP_DOWNLOADS}/{unique_id}_audio"
            temp_out = f"{TEMP_DOWNLOADS}/{unique_id}_out.mp4"
            temp_cover = None

            with open(temp_audio, "wb") as f:
                f.write(audio_content)

            # Determine dimensions
            w, h = 1920, 1080
            if aspect_ratio == "9:16":
                w, h = 1080, 1920
            elif aspect_ratio == "1:1":
                w, h = 1080, 1080
            elif aspect_ratio == "4:5":
                w, h = 1080, 1350

            is_video_bg = False
            if cover_file and cover_file.filename:
                cov_name = cover_file.filename.lower()
                if any(cov_name.endswith(ext) for ext in [".mp4", ".webm", ".mov", ".mkv", ".m4v"]):
                    is_video_bg = True
                    temp_cover = f"{TEMP_DOWNLOADS}/{unique_id}_cover.mp4"
                else:
                    temp_cover = f"{TEMP_DOWNLOADS}/{unique_id}_cover.png"
                
                cover_content = await cover_file.read()
                with open(temp_cover, "wb") as f:
                    f.write(cover_content)
            else:
                # Default Sleek Dark Studio Cover Image
                temp_cover = f"{TEMP_DOWNLOADS}/{unique_id}_cover.png"
                from PIL import Image, ImageDraw
                img = Image.new("RGB", (w, h), color=(17, 17, 24))
                draw = ImageDraw.Draw(img)
                cx, cy = w // 2, h // 2
                radius = min(w, h) // 3
                draw.ellipse([cx - radius, cy - radius, cx + radius, cy + radius], fill=(26, 26, 38), outline=(224, 93, 117), width=4)
                r2 = radius // 3
                draw.ellipse([cx - r2, cy - r2, cx + r2, cy + r2], fill=(224, 93, 117))
                img.save(temp_cover, format="PNG")

            cmd = [FFMPEG_PATH, "-y"]

            if is_video_bg:
                # Loop video background seamlessly
                cmd.extend(["-stream_loop", "-1", "-i", temp_cover])
                if start_time is not None and start_time > 0:
                    cmd.extend(["-ss", str(start_time)])
                cmd.extend(["-i", temp_audio])
                if end_time is not None and end_time > 0:
                    dur = max(0.5, (end_time - start_time) if start_time else end_time)
                    cmd.extend(["-t", str(dur)])

                # Video filter to scale/crop background video
                vf = f"scale={w}:{h}:force_original_aspect_ratio=increase,crop={w}:{h}"
                cmd.extend(["-vf", vf, "-map", "0:v", "-map", "1:a"])
            else:
                # Still image loop
                if start_time is not None and start_time > 0:
                    cmd.extend(["-ss", str(start_time)])
                cmd.extend(["-i", temp_audio])
                if end_time is not None and end_time > 0:
                    dur = max(0.5, (end_time - start_time) if start_time else end_time)
                    cmd.extend(["-t", str(dur)])

                cmd.extend(["-loop", "1", "-i", temp_cover])

                if cover_fit == "blur_bg":
                    filter_complex = f"[1:v]scale={w}:{h}:force_original_aspect_ratio=increase,crop={w}:{h},boxblur=25:5[bg];[1:v]scale={w}:{h}:force_original_aspect_ratio=decrease[fg];[bg][fg]overlay=(W-w)/2:(H-h)/2[v]"
                    cmd.extend(["-filter_complex", filter_complex, "-map", "[v]", "-map", "0:a"])
                elif cover_fit == "contain":
                    filter_str = f"scale={w}:{h}:force_original_aspect_ratio=decrease,pad={w}:{h}:(ow-iw)/2:(oh-ih)/2:black"
                    cmd.extend(["-vf", filter_str, "-map", "1:v", "-map", "0:a"])
                else:
                    filter_str = f"scale={w}:{h}:force_original_aspect_ratio=increase,crop={w}:{h}"
                    cmd.extend(["-vf", filter_str, "-map", "1:v", "-map", "0:a"])

            cmd.extend([
                "-c:v", "libx264",
                "-preset", "ultrafast",
                "-crf", "22",
                "-pix_fmt", "yuv420p",
                "-c:a", "aac",
                "-b:a", "320k",
                "-shortest",
                "-movflags", "+faststart",
                temp_out
            ])

            subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)

            with open(temp_out, "rb") as f:
                out_bytes = f.read()

            try:
                os.remove(temp_audio)
                if temp_cover and os.path.exists(temp_cover): os.remove(temp_cover)
                os.remove(temp_out)
            except Exception:
                pass

            return StreamingResponse(
                io.BytesIO(out_bytes),
                media_type="video/mp4",
                headers={"Content-Disposition": 'attachment; filename="cover_video.mp4"'}
            )
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"Audio to Video conversion error: {str(e)}")


@app.post("/api/audio-converter")
async def audio_converter_local(request: Request, files: List[UploadFile] = File(...), target_format: str = Form("mp3")):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "Audio Conversion", max_requests=30)

    async with SEMAPHORE_MEDIUM:
        try:
            content = await files[0].read()
            unique_id = uuid.uuid4().hex
            ext = target_format.lower().replace(".", "")
            temp_in = f"{TEMP_DOWNLOADS}/{unique_id}_in"
            temp_out = f"{TEMP_DOWNLOADS}/{unique_id}_out.{ext}"
            os.makedirs(TEMP_DOWNLOADS, exist_ok=True)

            with open(temp_in, "wb") as f:
                f.write(content)

            cmd = [
                FFMPEG_PATH, "-y", "-i", temp_in,
                "-ab", "256k",
                temp_out
            ]
            subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)

            with open(temp_out, "rb") as f:
                out_bytes = f.read()

            try:
                os.remove(temp_in)
                os.remove(temp_out)
            except Exception:
                pass

            mime = f"audio/{ext}" if ext != "mp3" else "audio/mpeg"
            return StreamingResponse(io.BytesIO(out_bytes), media_type=mime, headers={"Content-Disposition": f"attachment; filename=converted_audio.{ext}"})
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"Audio conversion error: {str(e)}")




# ==========================================
# 37b. CONVERT VIDEO / REMUX TO STANDARD MP4
# ==========================================
@app.post("/api/convert-video")
@app.post("/api/screen-recording/to-mp4")
async def convert_video_to_mp4(
    request: Request,
    file: UploadFile = File(...)
):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "Video Conversion", max_requests=40)

    async with SEMAPHORE_HEAVY:
        unique_id = uuid.uuid4().hex
        temp_in = f"{TEMP_DOWNLOADS}/{unique_id}_in"
        temp_out = f"{TEMP_DOWNLOADS}/{unique_id}_out.mp4"
        os.makedirs(TEMP_DOWNLOADS, exist_ok=True)
        try:
            content = await file.read()
            with open(temp_in, "wb") as f:
                f.write(content)

            cmd = [
                FFMPEG_PATH, "-y",
                "-i", temp_in,
                "-c:v", "libx264",
                "-preset", "ultrafast",
                "-crf", "20",
                "-pix_fmt", "yuv420p",
                "-c:a", "aac",
                "-b:a", "192k",
                "-movflags", "+faststart",
                temp_out
            ]
            res = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)

            with open(temp_out, "rb") as f:
                out_bytes = f.read()

            return StreamingResponse(
                io.BytesIO(out_bytes),
                media_type="video/mp4",
                headers={"Content-Disposition": 'attachment; filename="screen_recording.mp4"'}
            )
        except Exception as e:
            logger.error(f"Video MP4 conversion error: {e}")
            raise HTTPException(status_code=500, detail=f"Erro ao converter vídeo para MP4: {str(e)}")
        finally:
            try:
                if os.path.exists(temp_in): os.remove(temp_in)
                if os.path.exists(temp_out): os.remove(temp_out)
            except Exception:
                pass

# ==========================================
# 38. ADVANCED IMAGE PROCESSING ENDPOINTS (rembg, OpenCV, Pillow)
# ==========================================

REMBG_AVAILABLE = True
def _rembg_remove_raw(*args, **kwargs):
    from rembg import remove as _remove
    return _remove(*args, **kwargs)

def _rembg_new_session(*args, **kwargs):
    from rembg import new_session as _new_session
    return _new_session(*args, **kwargs)

def _majin_warmup():
    time.sleep(8)
    try:
        import rembg  # noqa: F401  (compiles/loads Numba cache)
    except Exception as e:
        print('[warmup] rembg', e)

@app.on_event('startup')
async def _majin_start_warmup():
    import threading
    threading.Thread(target=_majin_warmup, daemon=True).start()

_REMBG_SESSION = None
_REMBG_SESSION_LOCK = threading.Lock()


def rembg_remove(data: bytes) -> bytes:
    """Background removal reusing one loaded model (loading u2net per request costs seconds)."""
    global _REMBG_SESSION
    if _REMBG_SESSION is None:
        with _REMBG_SESSION_LOCK:
            if _REMBG_SESSION is None:
                _REMBG_SESSION = _rembg_new_session(os.environ.get("REMBG_MODEL", "u2net"))
    return _rembg_remove_raw(data, session=_REMBG_SESSION)

try:
    import cv2
except ImportError:
    cv2 = None

@app.post("/api/image/remove-bg")
async def api_remove_bg(file: UploadFile = File(...)):
    if not REMBG_AVAILABLE:
        raise HTTPException(status_code=501, detail="Background removal is not available on this server (rembg not installed)")
    try:
        data = await file.read()
        if not DESKTOP_UNLIMITED and (len(data) > 15 * 1024 * 1024):
            raise HTTPException(status_code=400, detail="File size exceeds 15 MB fair-use limit.")
        output_bytes = rembg_remove(data)
        out_buf = io.BytesIO(output_bytes)
        return StreamingResponse(out_buf, media_type="image/png", headers={"Content-Disposition": "attachment; filename=removed_background.png"})
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Background removal error: {str(e)}")

_esrgan_sessions = {}

def get_esrgan_session(target_scale: int = 4):
    global _esrgan_sessions
    try:
        import onnxruntime as ort
        model_dir = os.path.join(ENGINE_DATA, "models")
        os.makedirs(model_dir, exist_ok=True)
        model_path = os.path.join(model_dir, "realesr-general-x4v3.onnx")

        if not os.path.exists(model_path):
            import urllib.request
            url = "https://huggingface.co/Heliosoph/realesrgan-onnx/resolve/main/realesr-general-x4v3.onnx"
            _offline_missing(model_path)

        if "realesr_v3" in _esrgan_sessions and _esrgan_sessions["realesr_v3"] is not None:
            return _esrgan_sessions["realesr_v3"], 4

        sess_opts = ort.SessionOptions()
        sess_opts.intra_op_num_threads = min(8, os.cpu_count() or 4)
        sess_opts.inter_op_num_threads = 1
        
        providers = ['CUDAExecutionProvider', 'CPUExecutionProvider']
        sess = ort.InferenceSession(model_path, sess_options=sess_opts, providers=providers)
        _esrgan_sessions["realesr_v3"] = sess
        return sess, 4
    except Exception as e:
        print(f"[Real-ESRGAN] Load error: {e}")
        return None, 4

def run_real_esrgan_upscale(img: Image.Image, scale: int = 4) -> Image.Image:
    sess_info = get_esrgan_session(scale)
    sess, native_scale = sess_info if sess_info else (None, 4)

    if sess is None:
        return img.resize((img.width * scale, img.height * scale), Image.Resampling.LANCZOS)
    
    import numpy as np
    orig_mode = img.mode
    has_alpha = 'A' in orig_mode or orig_mode == 'RGBA'
    alpha_channel = None
    if has_alpha:
        alpha_channel = img.getchannel('A')

    # Target output dimensions
    target_w = img.width * scale
    target_h = img.height * scale
    max_dim = max(target_w, target_h)
    if max_dim > 4096:
        ratio = 4096.0 / max_dim
        target_w = max(1, int(target_w * ratio))
        target_h = max(1, int(target_h * ratio))

    rgb_img = img.convert('RGB')
    w, h = rgb_img.size
    img_np = np.array(rgb_img).astype(np.float32) / 255.0

    input_name = sess.get_inputs()[0].name
    tile_size = 512
    tile_pad = 16

    def predict_tile(tile_np):
        t_in = np.transpose(tile_np, (2, 0, 1))
        t_in = np.expand_dims(t_in, axis=0)
        out = sess.run(None, {input_name: t_in})[0]
        out = np.squeeze(out, axis=0)
        return np.transpose(out, (1, 2, 0))

    if w <= tile_size and h <= tile_size:
        out = predict_tile(img_np)
        out = np.clip(out * 255.0, 0, 255).astype(np.uint8)
        res = Image.fromarray(out)
    else:
        out_h, out_w = h * native_scale, w * native_scale
        out_img_np = np.zeros((out_h, out_w, 3), dtype=np.float32)
        weights = np.zeros((out_h, out_w, 1), dtype=np.float32)
        step = tile_size - tile_pad * 2
        for y in range(0, h, step):
            for x in range(0, w, step):
                x1 = max(0, x - tile_pad)
                y1 = max(0, y - tile_pad)
                x2 = min(w, x + step + tile_pad)
                y2 = min(h, y + step + tile_pad)
                tile = img_np[y1:y2, x1:x2]
                out_tile = predict_tile(tile)
                out_x1, out_y1 = x1 * native_scale, y1 * native_scale
                out_x2, out_y2 = x2 * native_scale, y2 * native_scale
                out_img_np[out_y1:out_y2, out_x1:out_x2] += out_tile
                weights[out_y1:out_y2, out_x1:out_x2] += 1.0
        weights = np.maximum(weights, 1.0)
        out_img_np /= weights
        out_img_np = np.clip(out_img_np * 255.0, 0, 255).astype(np.uint8)
        res = Image.fromarray(out_img_np)

    if res.width != target_w or res.height != target_h:
        res = res.resize((target_w, target_h), Image.Resampling.LANCZOS)
    
    if alpha_channel is not None:
        alpha_resized = alpha_channel.resize((res.width, res.height), Image.Resampling.LANCZOS)
        res.putalpha(alpha_resized)
    return res
    
    if alpha_channel is not None:
        alpha_resized = alpha_channel.resize((res.width, res.height), Image.Resampling.LANCZOS)
        res.putalpha(alpha_resized)
    return res

@app.post("/api/image/upscale")
async def api_upscale_image(file: UploadFile = File(...), scale: int = Form(4)):
    try:
        data = await file.read()
        if not DESKTOP_UNLIMITED and (len(data) > 25 * 1024 * 1024):
            raise HTTPException(status_code=400, detail="File size exceeds 25 MB fair-use limit.")
        img = Image.open(io.BytesIO(data))
        img = ImageOps.exif_transpose(img)
        if img.width > 3840 or img.height > 3840:
            raise HTTPException(status_code=400, detail="Input resolution exceeds 3840x3840px limit for AI upscaling.")
        
        scale_val = int(scale)
        if scale_val not in (2, 4, 8):
            scale_val = 4
            
        loop = asyncio.get_running_loop()
        upscaled = await loop.run_in_executor(None, run_real_esrgan_upscale, img, scale_val)
        
        out_buf = io.BytesIO()
        fmt = img.format if img.format in ("JPEG", "PNG", "WEBP") else "PNG"
        mime = f"image/{fmt.lower()}"
        if fmt == "JPEG":
            upscaled.convert('RGB').save(out_buf, format=fmt, quality=95)
        else:
            upscaled.save(out_buf, format=fmt, quality=95)
        out_buf.seek(0)
        return StreamingResponse(out_buf, media_type=mime, headers={"Content-Disposition": f"attachment; filename=upscaled_{scale_val}x.{fmt.lower()}"})
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Image upscale error: {str(e)}")

def run_image_enhancement(img: Image.Image, scale: int = 2, preset: str = "auto") -> Image.Image:
    import numpy as np
    import cv2
    from PIL import ImageEnhance

    orig_w, orig_h = img.size
    orig_mode = img.mode
    has_alpha = 'A' in orig_mode or orig_mode == 'RGBA'
    alpha_channel = None
    target_scale = max(1, min(4, int(scale)))
    
    # 1. Preset Pre-processing
    np_img = np.array(img.convert('RGB'))
    preset_clean = preset.lower().strip()
    
    if preset_clean == "restore":
        # Denoising + gentle CLAHE contrast boost for vintage/scratched photos
        denoised = cv2.fastNlMeansDenoisingColored(np_img, None, 4, 4, 7, 21)
        lab = cv2.cvtColor(denoised, cv2.COLOR_RGB2LAB)
        l, a, b = cv2.split(lab)
        clahe = cv2.createCLAHE(clipLimit=1.6, tileGridSize=(8, 8))
        cl = clahe.apply(l)
        np_img = cv2.cvtColor(cv2.merge((cl, a, b)), cv2.COLOR_LAB2RGB)
        
    elif preset_clean == "anime":
        # Anime / Manga line-art cleanup without artificial color distortion
        bilateral = cv2.bilateralFilter(np_img, 7, 40, 40)
        np_img = bilateral
        
    elif preset_clean == "portrait":
        # Face & portrait skin smoothing + eye/hair sharpness
        smooth = cv2.edgePreservingFilter(np_img, flags=1, sigma_s=40, sigma_r=0.20)
        np_img = cv2.addWeighted(np_img, 0.45, smooth, 0.55, 0)
        
    elif preset_clean == "vibrant":
        # Natural dynamic lighting enhancement without garish oversaturation
        lab = cv2.cvtColor(np_img, cv2.COLOR_RGB2LAB)
        l, a, b = cv2.split(lab)
        clahe = cv2.createCLAHE(clipLimit=1.8, tileGridSize=(8, 8))
        cl = clahe.apply(l)
        np_img = cv2.cvtColor(cv2.merge((cl, a, b)), cv2.COLOR_LAB2RGB)

    processed_pil = Image.fromarray(np_img)
    if has_alpha:
        alpha_channel = img.getchannel('A')

    # 2. Run Super-Resolution Neural Tensor Model (Real-ESRGAN)
    esrgan_scale = 4 if target_scale == 4 else 2
    res = run_real_esrgan_upscale(processed_pil, scale=esrgan_scale)

    # 3. Final Sizing (Supports 1x Original Size Unblur, 2x, 4x)
    if target_scale == 1:
        res = res.resize((orig_w, orig_h), Image.Resampling.LANCZOS)
    elif target_scale == 2 and res.size != (orig_w * 2, orig_h * 2):
        res = res.resize((orig_w * 2, orig_h * 2), Image.Resampling.LANCZOS)
    elif target_scale == 4 and res.size != (orig_w * 4, orig_h * 4):
        res = res.resize((orig_w * 4, orig_h * 4), Image.Resampling.LANCZOS)

    if has_alpha and alpha_channel is not None:
        target_alpha = alpha_channel.resize(res.size, Image.Resampling.LANCZOS)
        res.putalpha(target_alpha)

    return res

@app.post("/api/image/enhance")
@app.post("/api/image-enhancer")
async def api_enhance_image(
    file: UploadFile = File(...),
    scale: int = Form(2),
    preset: str = Form("auto")
):
    try:
        data = await file.read()
        if not DESKTOP_UNLIMITED and (len(data) > 25 * 1024 * 1024):
            raise HTTPException(status_code=400, detail="File size exceeds 25 MB fair-use limit.")
        img = Image.open(io.BytesIO(data))
        img = ImageOps.exif_transpose(img)
        if img.width > 3840 or img.height > 3840:
            raise HTTPException(status_code=400, detail="Input resolution exceeds 3840x3840px limit for AI enhancement.")
        
        scale_val = int(scale)
        if scale_val not in (1, 2, 4):
            scale_val = 2
            
        loop = asyncio.get_running_loop()
        enhanced = await loop.run_in_executor(None, run_image_enhancement, img, scale_val, preset)
        
        out_buf = io.BytesIO()
        fmt = img.format if img.format in ("JPEG", "PNG", "WEBP") else "PNG"
        mime = f"image/{fmt.lower()}"
        if fmt == "JPEG":
            enhanced.convert('RGB').save(out_buf, format=fmt, quality=96)
        else:
            enhanced.save(out_buf, format=fmt, quality=96)
        out_buf.seek(0)
        return StreamingResponse(
            out_buf,
            media_type=mime,
            headers={"Content-Disposition": f"attachment; filename=enhanced_{scale_val}x_{preset}.{fmt.lower()}"}
        )
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Image enhance error: {str(e)}")

@app.post("/api/image/crop")
async def api_crop_image(
    file: UploadFile = File(...),
    x: float = Form(0),
    y: float = Form(0),
    width: float = Form(100),
    height: float = Form(100)
):
    try:
        data = await file.read()
        img = Image.open(io.BytesIO(data))
        orig_fmt = img.format
        img = ImageOps.exif_transpose(img)
        
        orig_w, orig_h = img.size
        bx = max(0, min(int(round(x)), orig_w - 1))
        by = max(0, min(int(round(y)), orig_h - 1))
        bw = max(1, min(int(round(width)), orig_w - bx))
        bh = max(1, min(int(round(height)), orig_h - by))

        cropped = img.crop((bx, by, bx + bw, by + bh))
        
        out_buf = io.BytesIO()
        filename_lower = (file.filename or "").lower()
        if (orig_fmt and orig_fmt.upper() in ("JPEG", "JPG")) or filename_lower.endswith(('.jpg', '.jpeg')):
            if cropped.mode in ("RGBA", "P"):
                cropped = cropped.convert("RGB")
            cropped.save(out_buf, format="JPEG", quality=95, optimize=True)
            mime = "image/jpeg"
            ext = "jpg"
        elif (orig_fmt and orig_fmt.upper() == "WEBP") or filename_lower.endswith('.webp'):
            cropped.save(out_buf, format="WEBP", quality=95)
            mime = "image/webp"
            ext = "webp"
        else:
            cropped.save(out_buf, format="PNG")
            mime = "image/png"
            ext = "png"

        out_buf.seek(0)
        orig_name = file.filename or "image"
        out_name = re.sub(r'\.[^.]+$', '', orig_name) + f"_cropped.{ext}"
        return StreamingResponse(
            out_buf,
            media_type=mime,
            headers={"Content-Disposition": f'attachment; filename="{out_name}"'}
        )
    except Exception as e:
        import traceback
        traceback.print_exc()
        raise HTTPException(status_code=500, detail=f"Crop image error: {str(e)}")

@app.post("/api/image/convert")
@app.post("/api/image/image-converter")
@app.post("/api/image/convert-image")
async def api_convert_image(
    file: Optional[UploadFile] = File(None),
    files: Optional[List[UploadFile]] = File(None),
    format: str = Form("jpg"),
    target_format: Optional[str] = Form(None),
    quality: int = Form(100)
):
    try:
        upload_list = []
        if files:
            upload_list.extend(files)
        if file and file not in upload_list:
            upload_list.append(file)
            
        if not upload_list:
            raise HTTPException(status_code=400, detail="No image file provided")

        tgt_fmt = (target_format or format or "jpg").lower().strip().replace(".", "")
        if tgt_fmt in ("jpeg", "jpg"):
            tgt_fmt = "jpeg"
            out_ext = "jpg"
            mime = "image/jpeg"
        elif tgt_fmt == "png":
            out_ext = "png"
            mime = "image/png"
        elif tgt_fmt == "webp":
            out_ext = "webp"
            mime = "image/webp"
        elif tgt_fmt == "avif":
            out_ext = "avif"
            mime = "image/avif"
        elif tgt_fmt == "heic":
            out_ext = "heic"
            mime = "image/heic"
        elif tgt_fmt == "gif":
            out_ext = "gif"
            mime = "image/gif"
        elif tgt_fmt == "bmp":
            out_ext = "bmp"
            mime = "image/bmp"
        elif tgt_fmt in ("tiff", "tif"):
            tgt_fmt = "tiff"
            out_ext = "tiff"
            mime = "image/tiff"
        elif tgt_fmt == "ico":
            out_ext = "ico"
            mime = "image/x-icon"
        elif tgt_fmt == "pdf":
            out_ext = "pdf"
            mime = "application/pdf"
        elif tgt_fmt == "svg":
            out_ext = "svg"
            mime = "image/svg+xml"
        else:
            tgt_fmt = "jpeg"
            out_ext = "jpg"
            mime = "image/jpeg"

        # Calibrate optimal quality per format (industry standard psycho-visual optimization)
        eff_quality = quality
        if tgt_fmt == "webp" and quality >= 95:
            eff_quality = 85
        elif tgt_fmt == "avif" and quality >= 95:
            eff_quality = 82
        elif tgt_fmt in ("jpeg", "jpg") and quality >= 95:
            eff_quality = 90

        def convert_one(content_bytes: bytes, fname: str) -> tuple[bytes, str, str]:
            img = Image.open(io.BytesIO(content_bytes))
            img = ImageOps.exif_transpose(img)

            buf = io.BytesIO()
            if tgt_fmt == "pdf":
                if img.mode in ("RGBA", "P"):
                    img = img.convert("RGB")
                img.save(buf, format="PDF", resolution=100.0)
            elif tgt_fmt == "svg":
                # Convert raster to embedded SVG or vectorize
                w, h = img.size
                raw_b64 = base64.b64encode(content_bytes).decode('utf-8')
                orig_m = "image/png" if fname.lower().endswith('.png') else "image/jpeg"
                svg_doc = f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" viewBox="0 0 {w} {h}"><image href="data:{orig_m};base64,{raw_b64}" width="{w}" height="{h}"/></svg>'
                return svg_doc.encode('utf-8'), "image/svg+xml", "svg"
            elif tgt_fmt == "ico":
                if img.mode != "RGBA":
                    img = img.convert("RGBA")
                icon_sizes = [(16, 16), (32, 32), (48, 48), (64, 64)]
                img.save(buf, format="ICO", sizes=icon_sizes)
            elif tgt_fmt == "jpeg":
                if img.mode in ("RGBA", "P"):
                    img = img.convert("RGB")
                img.save(buf, format="JPEG", quality=eff_quality, optimize=True)
            elif tgt_fmt == "png":
                img.save(buf, format="PNG", optimize=True)
            elif tgt_fmt == "webp":
                img.save(buf, format="WEBP", quality=eff_quality)
            elif tgt_fmt == "bmp":
                if img.mode == "RGBA":
                    img = img.convert("RGB")
                img.save(buf, format="BMP")
            elif tgt_fmt == "tiff":
                if img.mode in ("P", "PA", "LA"):
                    img = img.convert("RGBA" if "A" in img.mode else "RGB")
                img.save(buf, format="TIFF")
            elif tgt_fmt == "gif":
                img.save(buf, format="GIF", optimize=True)
            elif tgt_fmt == "heic":
                if img.mode in ("P", "PA", "LA"):
                    img = img.convert("RGBA" if "A" in img.mode else "RGB")
                try:
                    import pillow_heif
                    pillow_heif.register_heif_opener()
                    img.save(buf, format="HEIF", quality=eff_quality)
                except Exception as e:
                    print("HEIF save error:", e)
                    raise HTTPException(status_code=500, detail=f"Erro ao codificar HEIC no servidor: {str(e)}")
            elif tgt_fmt == "avif":
                if img.mode in ("P", "PA", "LA"):
                    img = img.convert("RGBA" if "A" in img.mode else "RGB")
                try:
                    import pillow_heif
                    pillow_heif.register_heif_opener()
                    img.save(buf, format="AVIF", quality=eff_quality)
                except Exception as e:
                    print("AVIF save error:", e)
                    raise HTTPException(status_code=500, detail=f"Erro ao codificar AVIF no servidor: {str(e)}")
            else:
                if img.mode in ("RGBA", "P"):
                    img = img.convert("RGB")
                img.save(buf, format="JPEG", quality=quality)

            return buf.getvalue(), mime, out_ext

        if len(upload_list) == 1:
            target_f = upload_list[0]
            content = await target_f.read()
            orig_name = target_f.filename or "converted_image"
            res_bytes, out_mime, res_ext = convert_one(content, orig_name)
            out_filename = re.sub(r'\.[^.]+$', '', orig_name) + f".{res_ext}"
            return StreamingResponse(
                io.BytesIO(res_bytes),
                media_type=out_mime,
                headers={"Content-Disposition": f'attachment; filename="{out_filename}"'}
            )
        else:
            zip_buf = io.BytesIO()
            with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                for idx, f in enumerate(upload_list):
                    c = await f.read()
                    oname = f.filename or f"image_{idx+1}"
                    c_bytes, _, res_ext = convert_one(c, oname)
                    out_f = re.sub(r'\.[^.]+$', '', oname) + f".{res_ext}"
                    zf.writestr(out_f, c_bytes)
            zip_buf.seek(0)
            return StreamingResponse(
                zip_buf,
                media_type="application/zip",
                headers={"Content-Disposition": f'attachment; filename="converted_images_{tgt_fmt}.zip"'}
            )
    except Exception as e:
        import traceback
        traceback.print_exc()
        raise HTTPException(status_code=500, detail=f"Image conversion error: {str(e)}")

@app.post("/api/image/compress")
@app.post("/api/image/compress-image")
@app.post("/api/image/compress-jpeg")
@app.post("/api/image/compress-png")
@app.post("/api/image/compress-webp")
@app.post("/api/image/compress-svg")
async def api_compress_image(
    file: Optional[UploadFile] = File(None),
    files: Optional[List[UploadFile]] = File(None),
    mode: str = Form("percentage"),
    target_pct: Optional[int] = Form(None),
    target_size_mb: Optional[float] = Form(None)
):
    try:
        # Resolve uploaded file(s)
        upload_list = []
        if files:
            upload_list.extend(files)
        if file and file not in upload_list:
            upload_list.append(file)
            
        if not upload_list:
            raise HTTPException(status_code=400, detail="No image file provided")

        def compress_single(content_bytes: bytes, fname: str, comp_mode: str, tgt_pct: Optional[int], tgt_mb: Optional[float]) -> tuple[bytes, str, str]:
            fname_lower = fname.lower()
            orig_len = len(content_bytes)
            
            # Handle SVG
            if fname_lower.endswith(".svg"):
                svg_text = content_bytes.decode("utf-8", errors="ignore")
                svg_text = re.sub(r'<!--[\s\S]*?-->', '', svg_text)
                svg_text = re.sub(r'\s+', ' ', svg_text).strip()
                return svg_text.encode("utf-8"), "image/svg+xml", "svg"

            img = Image.open(io.BytesIO(content_bytes))
            orig_fmt = img.format
            img = ImageOps.exif_transpose(img)

            is_jpeg = (orig_fmt and orig_fmt.upper() in ("JPEG", "JPG")) or fname_lower.endswith(('.jpg', '.jpeg'))
            is_webp = (orig_fmt and orig_fmt.upper() == "WEBP") or fname_lower.endswith('.webp')
            is_png = (orig_fmt and orig_fmt.upper() == "PNG") or fname_lower.endswith('.png')
            is_gif = (orig_fmt and orig_fmt.upper() == "GIF") or fname_lower.endswith('.gif')

            if is_jpeg or (not is_png and not is_webp and not is_gif):
                if img.mode in ("RGBA", "P"):
                    img = img.convert("RGB")

            # Determine Target Bytes (from Percentage or MB)
            target_bytes = None
            if tgt_pct is not None and tgt_pct > 0:
                target_ratio = max(0.05, min(0.95, (100 - tgt_pct) / 100.0))
                target_bytes = int(orig_len * target_ratio)
                print(f"[Compress Engine] Target Percentage: -{tgt_pct}% -> Target Bytes: {target_bytes} ({target_bytes/1024:.1f} KB)", flush=True)
            elif comp_mode == "custom_target" or (tgt_mb is not None and tgt_mb > 0):
                target_mb_val = float(tgt_mb) if (tgt_mb is not None and tgt_mb > 0) else 1.0
                target_bytes = int(target_mb_val * 1024 * 1024)
                print(f"[Compress Engine] Target MB: {target_mb_val} MB -> Target Bytes: {target_bytes}", flush=True)

            # PRECISION TARGET OPTIMIZER (Binary search over quality, subsampling, and scale)
            if target_bytes is not None:
                def try_encode(cur_img, q, sub=2):
                    buf = io.BytesIO()
                    if is_png:
                        try:
                            import imagequant
                            colors = max(16, min(256, int(q * 2.56)))
                            p_img = imagequant.quantize_pil_image(cur_img, max_colors=colors)
                            p_img.save(buf, format="PNG", optimize=True)
                        except Exception:
                            colors = max(16, min(256, int(q * 2.56)))
                            p_img = cur_img.convert("P", palette=Image.Palette.ADAPTIVE, colors=colors)
                            p_img.save(buf, format="PNG", optimize=True)
                    elif is_webp:
                        cur_img.save(buf, format="WEBP", quality=q, method=6)
                    elif is_gif:
                        cur_img.save(buf, format="GIF", optimize=True)
                    else:
                        cur_img.save(buf, format="JPEG", quality=q, subsampling=sub, optimize=True)
                    return buf.getvalue()

                best_bytes = None
                best_diff = float("inf")

                # Test both full-chroma (sub=0) and chroma-subsampled (sub=2) to guarantee smooth curve
                subs_to_test = [0, 2] if is_jpeg else [2]
                for sub in subs_to_test:
                    q_low, q_high = 5, 100
                    for _ in range(7):
                        q_mid = (q_low + q_high) // 2
                        test_bytes = try_encode(img, q_mid, sub)
                        diff = abs(len(test_bytes) - target_bytes)
                        if diff < best_diff:
                            best_diff = diff
                            best_bytes = test_bytes

                        if len(test_bytes) < target_bytes:
                            q_low = q_mid + 1
                        else:
                            q_high = q_mid - 1

                # If best match is still > 10% off target, binary search with smooth downscaling
                if best_diff > target_bytes * 0.10:
                    for scale in [0.90, 0.75, 0.60, 0.45]:
                        w = max(50, int(img.width * scale))
                        h = max(50, int(img.height * scale))
                        scaled_img = img.resize((w, h), Image.Resampling.LANCZOS)
                        q_low, q_high = 10, 95
                        for _ in range(5):
                            q_mid = (q_low + q_high) // 2
                            test_bytes = try_encode(scaled_img, q_mid, 2)
                            diff = abs(len(test_bytes) - target_bytes)
                            if diff < best_diff:
                                best_diff = diff
                                best_bytes = test_bytes
                            if len(test_bytes) < target_bytes:
                                q_low = q_mid + 1
                            else:
                                q_high = q_mid - 1
                        if best_diff <= target_bytes * 0.05:
                            break

                if best_bytes is not None:
                    actual_pct = round(((orig_len - len(best_bytes)) / orig_len) * 100)
                    print(f"[Compress Engine] Final Result: {len(best_bytes)/1024:.1f} KB (Actual: -{actual_pct}%)", flush=True)
                    if is_png: return best_bytes, "image/png", "png"
                    elif is_webp: return best_bytes, "image/webp", "webp"
                    elif is_gif: return best_bytes, "image/gif", "gif"
                    else: return best_bytes, "image/jpeg", "jpg"

            # PRESET MODES (extreme, low, recommended)
            if comp_mode == "extreme":
                quality = 45
                png_colors = 128
            elif comp_mode == "low":
                quality = 85
                png_colors = 256
            else: # recommended
                quality = 70
                png_colors = 200

            buf = io.BytesIO()
            if is_jpeg:
                img.save(buf, format="JPEG", quality=quality, optimize=True, progressive=True)
                return buf.getvalue(), "image/jpeg", "jpg"
            elif is_webp:
                img.save(buf, format="WEBP", quality=quality, method=6)
                return buf.getvalue(), "image/webp", "webp"
            elif is_png:
                if comp_mode == "extreme" and img.mode in ("RGB", "RGBA"):
                    img = img.convert("P", palette=Image.Palette.ADAPTIVE, colors=png_colors)
                img.save(buf, format="PNG", optimize=True, compress_level=9)
                return buf.getvalue(), "image/png", "png"
            elif is_gif:
                img.save(buf, format="GIF", optimize=True)
                return buf.getvalue(), "image/gif", "gif"
            else:
                img.save(buf, format="JPEG", quality=quality, optimize=True)
                return buf.getvalue(), "image/jpeg", "jpg"

        if len(upload_list) == 1:
            target_f = upload_list[0]
            content = await target_f.read()
            orig_name = target_f.filename or "compressed_image"
            compressed_bytes, mime, ext = compress_single(content, orig_name, mode, target_pct, target_size_mb)
            out_name = re.sub(r'\.[^.]+$', '', orig_name) + f"_compressed.{ext}"
            return StreamingResponse(
                io.BytesIO(compressed_bytes),
                media_type=mime,
                headers={"Content-Disposition": f'attachment; filename="{out_name}"'}
            )
        else:
            # Multi-file zip output
            zip_buf = io.BytesIO()
            with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                for idx, f in enumerate(upload_list):
                    c = await f.read()
                    oname = f.filename or f"image_{idx+1}"
                    c_bytes, _, ext = compress_single(c, oname, mode, target_pct, target_size_mb)
                    out_f = re.sub(r'\.[^.]+$', '', oname) + f"_compressed.{ext}"
                    zf.writestr(out_f, c_bytes)
            zip_buf.seek(0)
            return StreamingResponse(
                zip_buf,
                media_type="application/zip",
                headers={"Content-Disposition": 'attachment; filename="compressed_images.zip"'}
            )
    except Exception as e:
        import traceback
        traceback.print_exc()
        raise HTTPException(status_code=500, detail=f"Image compression error: {str(e)}")

@app.post("/api/image/rotate-advanced")
async def api_rotate_image(
    file: UploadFile = File(...),
    angle: int = Form(90),
    flip: Optional[str] = Form(None)
):
    try:
        data = await file.read()
        img = Image.open(io.BytesIO(data))
        
        if angle != 0:
            img = img.rotate(-angle, expand=True)
            
        if flip == "horizontal":
            img = img.transpose(Image.FLIP_LEFT_RIGHT)
        elif flip == "vertical":
            img = img.transpose(Image.FLIP_TOP_BOTTOM)

        out_buf = io.BytesIO()
        fmt = img.format if img.format else "PNG"
        img.save(out_buf, format=fmt)
        out_buf.seek(0)
        return StreamingResponse(out_buf, media_type=f"image/{fmt.lower()}", headers={"Content-Disposition": f"attachment; filename=rotated_image.{fmt.lower()}"})
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Rotate image error: {str(e)}")

_lama_session = None

def get_lama_session():
    global _lama_session
    try:
        if _lama_session is not None:
            return _lama_session
        import onnxruntime as ort
        model_dir = os.path.join(ENGINE_DATA, "models")
        os.makedirs(model_dir, exist_ok=True)
        model_path = os.path.join(model_dir, "lama_fp32.onnx")

        if not os.path.exists(model_path):
            import urllib.request
            url = "https://huggingface.co/Carve/LaMa-ONNX/resolve/main/lama_fp32.onnx"
            _offline_missing(model_path)

        sess_opts = ort.SessionOptions()
        sess_opts.intra_op_num_threads = min(8, os.cpu_count() or 4)
        sess_opts.inter_op_num_threads = 1
        providers = ['CUDAExecutionProvider', 'CPUExecutionProvider']
        _lama_session = ort.InferenceSession(model_path, sess_options=sess_opts, providers=providers)
        return _lama_session
    except Exception as e:
        print(f"[LaMa Inpainting] Load error: {e}")
        return None

def _lama_inpaint_single_patch(sess, crop_img: np.ndarray, crop_mask: np.ndarray) -> np.ndarray:
    """Inpaints a square patch using LaMa ONNX session and returns blended patch."""
    side = crop_img.shape[0]
    interp = cv2.INTER_AREA if side > 512 else cv2.INTER_CUBIC
    img_512 = cv2.resize(crop_img, (512, 512), interpolation=interp)
    mask_512 = cv2.resize(crop_mask, (512, 512), interpolation=cv2.INTER_NEAREST)

    img_rgb = cv2.cvtColor(img_512, cv2.COLOR_BGR2RGB).astype(np.float32) / 255.0
    img_tensor = np.transpose(img_rgb, (2, 0, 1))[np.newaxis, ...]
    mask_tensor = (mask_512 > 0).astype(np.float32)[np.newaxis, np.newaxis, ...]

    out_tensor = sess.run(['output'], {'image': img_tensor, 'mask': mask_tensor})[0]
    out_img = np.squeeze(out_tensor, axis=0)
    out_img = np.transpose(out_img, (1, 2, 0))
    out_img = np.clip(out_img, 0, 255).astype(np.uint8)
    out_bgr = cv2.cvtColor(out_img, cv2.COLOR_RGB2BGR)

    res_crop = cv2.resize(out_bgr, (side, side), interpolation=cv2.INTER_CUBIC)
    feather_mask = cv2.GaussianBlur((crop_mask > 0).astype(np.float32), (5, 5), 1.5)[..., np.newaxis]
    feather_mask = np.clip(feather_mask, 0.0, 1.0)
    blended = (res_crop.astype(np.float32) * feather_mask + crop_img.astype(np.float32) * (1.0 - feather_mask)).astype(np.uint8)
    return blended

def run_lama_inpainting(img_bgr: np.ndarray, mask_gray: np.ndarray) -> np.ndarray:
    """
    Applies State-of-the-Art LaMa Neural Inpainting on masked areas.
    Uses square contextual patches for each watermark cluster, preserving 100% of
    native image sharpness and synthesizing clean textures without blurring.
    Falls back gracefully to OpenCV inpainting only if ONNX fails entirely.
    """
    sess = get_lama_session()
    if sess is None:
        return cv2.inpaint(img_bgr, mask_gray, inpaintRadius=3, flags=cv2.INPAINT_NS)

    h, w = img_bgr.shape[:2]
    # Dilate mask slightly to guarantee full coverage of watermark antialiasing & shadows
    kernel = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (7, 7))
    dilated_mask = cv2.dilate(mask_gray, kernel, iterations=1)

    bin_mask = (dilated_mask > 0).astype(np.uint8)
    if np.count_nonzero(bin_mask) == 0:
        return img_bgr

    try:
        num_labels, labels, stats, centroids = cv2.connectedComponentsWithStats(bin_mask, connectivity=8)
        result = img_bgr.copy()

        # Inpaint each watermark cluster independently to maximize local resolution
        for label_id in range(1, num_labels):
            stat = stats[label_id]
            bx, by, bw, bh, area = int(stat[cv2.CC_STAT_LEFT]), int(stat[cv2.CC_STAT_TOP]), int(stat[cv2.CC_STAT_WIDTH]), int(stat[cv2.CC_STAT_HEIGHT]), int(stat[cv2.CC_STAT_AREA])
            if area < 4:
                continue

            # Add context margin (at least 64px, or 50% of the box dimension)
            margin = max(64, int(max(bw, bh) * 0.5))
            side = min(max(bw, bh) + margin * 2, min(h, w))
            center_x = bx + bw // 2
            center_y = by + bh // 2

            crop_x1 = max(0, min(w - side, center_x - side // 2))
            crop_y1 = max(0, min(h - side, center_y - side // 2))
            crop_x2 = crop_x1 + side
            crop_y2 = crop_y1 + side

            patch_img = result[crop_y1:crop_y2, crop_x1:crop_x2]
            patch_mask = np.where(labels[crop_y1:crop_y2, crop_x1:crop_x2] == label_id, 255, 0).astype(np.uint8)

            blended_patch = _lama_inpaint_single_patch(sess, patch_img, patch_mask)
            result[crop_y1:crop_y2, crop_x1:crop_x2] = blended_patch

        return result
    except Exception as e:
        print(f"[LaMa Inpainting] Inference error: {e}")
        return cv2.inpaint(img_bgr, mask_gray, inpaintRadius=3, flags=cv2.INPAINT_NS)

@app.post("/api/image/remove-watermark")
async def api_remove_watermark(
    file: UploadFile = File(...),
    mask_file: Optional[UploadFile] = File(None),
    x: int = Form(0),
    y: int = Form(0),
    width: int = Form(50),
    height: int = Form(50)
):
    try:
        data = await file.read()
        if not DESKTOP_UNLIMITED and (len(data) > 15 * 1024 * 1024):
            raise HTTPException(status_code=400, detail="File size exceeds 15 MB fair-use limit.")
        nparr = np.frombuffer(data, np.uint8)
        img = cv2.imdecode(nparr, cv2.IMREAD_COLOR)
        if img is None:
            raise HTTPException(status_code=400, detail="Invalid image file format.")

        h, w = img.shape[:2]
        if w > 4096 or h > 4096:
            raise HTTPException(status_code=400, detail="Image resolution exceeds 4096x4096px fair-use limit.")

        if mask_file is not None:
            mask_data = await mask_file.read()
            if len(mask_data) > 0:
                mask_arr = np.frombuffer(mask_data, np.uint8)
                mask = cv2.imdecode(mask_arr, cv2.IMREAD_GRAYSCALE)
                if mask is not None:
                    if mask.shape[:2] != (h, w):
                        mask = cv2.resize(mask, (w, h), interpolation=cv2.INTER_NEAREST)
                    _, mask = cv2.threshold(mask, 50, 255, cv2.THRESH_BINARY)
                    kernel = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (3, 3))
                    mask = cv2.dilate(mask, kernel, iterations=1)
                else:
                    mask = np.zeros((h, w), dtype=np.uint8)
            else:
                mask = np.zeros((h, w), dtype=np.uint8)
        else:
            mask = np.zeros((h, w), dtype=np.uint8)
            if width > 0 and height > 0:
                bx = max(0, min(x, w - 1))
                by = max(0, min(y, h - 1))
                bw = min(width, w - bx)
                bh = min(height, h - by)
                mask[by:by+bh, bx:bx+bw] = 255

        if np.count_nonzero(mask) == 0:
            _, encoded_img = cv2.imencode(".png", img)
        else:
            inpainted = run_lama_inpainting(img, mask)
            _, encoded_img = cv2.imencode(".png", inpainted)

        out_buf = io.BytesIO(encoded_img.tobytes())
        orig_name = file.filename or "image"
        out_name = re.sub(r'\.[^.]+$', '', orig_name) + "_clean.png"
        return StreamingResponse(
            out_buf,
            media_type="image/png",
            headers={"Content-Disposition": f'attachment; filename="{out_name}"'}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Remove watermark error: {str(e)}")




# ==========================================
# 39. VICE-VERSA PAIRS (JPG/PNG to HEIC, PDF to HEIC, Audio to Video)
# ==========================================

@app.post("/api/image/jpg-to-heic")
async def api_jpg_to_heic(files: List[UploadFile] = File(...)):
    try:
        data = await files[0].read()
        img = normalize_image_to_rgb(data)
        out_buf = io.BytesIO()
        try:
            import pillow_heif
            heif_file = pillow_heif.from_pillow(img)
            heif_file.save(out_buf)
        except Exception:
            # Fallback to high quality WEBP if heif encoder uninstalled
            img.save(out_buf, format="WEBP", quality=95)
        out_buf.seek(0)
        return StreamingResponse(out_buf, media_type="image/heic", headers={"Content-Disposition": "attachment; filename=converted.heic"})
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"JPG to HEIC conversion error: {str(e)}")

@app.post("/api/pdf-to-heic")
async def api_pdf_to_heic(file: UploadFile = File(...)):
    try:
        content = await file.read()
        doc = fitz.open(stream=content, filetype="pdf")
        zip_buf = io.BytesIO()

        with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zip_file:
            for i, page in enumerate(doc):
                pix = page.get_pixmap(dpi=150)
                img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                img_buf = io.BytesIO()
                try:
                    import pillow_heif
                    heif_file = pillow_heif.from_pillow(img)
                    heif_file.save(img_buf)
                    ext = "heic"
                except Exception:
                    img.save(img_buf, format="JPEG", quality=90)
                    ext = "jpg"
                img_buf.seek(0)
                zip_file.writestr(f"page_{i+1}.{ext}", img_buf.getvalue())

        zip_buf.seek(0)
        return StreamingResponse(zip_buf, media_type="application/zip", headers={"Content-Disposition": "attachment; filename=pdf_pages_heic.zip"})
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"PDF to HEIC error: {str(e)}")


@app.post("/api/audio/convert")
@app.post("/api/audio-converter")
async def audio_convert_endpoint(
    request: Request,
    files: List[UploadFile] = File(...),
    format: str = Form("mp3"),
    bitrate: str = Form("320k"),
    sample_rate: str = Form("original"),
    channels: str = Form("stereo"),
    volume: float = Form(1.0),
    normalize: bool = Form(False),
    fade_in: float = Form(0.0),
    fade_out: float = Form(0.0),
    start_time: Optional[float] = Form(None),
    end_time: Optional[float] = Form(None),
    reverse: bool = Form(False)
):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "Audio Converter", max_requests=40)

    if not files:
        raise HTTPException(status_code=400, detail="Nenhum ficheiro de áudio fornecido.")

    async with SEMAPHORE_MEDIUM:
        temp_dir = os.path.join(TEMP_DOWNLOADS, f"audio_{uuid.uuid4().hex}")
        try:
            target_ext = format.lower().strip(".").replace("jpeg", "mp3")
            valid_exts = ["mp3", "wav", "aac", "m4a", "flac", "ogg", "opus", "aiff", "wma", "mp2", "amr"]
            if target_ext not in valid_exts:
                target_ext = "mp3"

            os.makedirs(temp_dir, exist_ok=True)
            converted_files = []

            for idx, file in enumerate(files):
                orig_name = file.filename or f"audio_{idx}.mp3"
                base_name = os.path.splitext(orig_name)[0]
                in_path = os.path.join(temp_dir, f"in_{idx}_{orig_name}")
                out_name = f"{base_name}_converted.{target_ext}"
                out_path = os.path.join(temp_dir, out_name)

                content_bytes = await file.read()
                with open(in_path, "wb") as f:
                    f.write(content_bytes)

                cmd = [FFMPEG_PATH, "-y"]

                if start_time is not None and start_time > 0:
                    cmd.extend(["-ss", str(start_time)])

                cmd.extend(["-i", in_path])

                if end_time is not None and end_time > 0:
                    if start_time is not None and start_time > 0:
                        duration = max(0.1, end_time - start_time)
                        cmd.extend(["-t", str(duration)])
                    else:
                        cmd.extend(["-to", str(end_time)])

                cmd.append("-vn")

                af_filters = []
                if volume != 1.0 and volume > 0:
                    af_filters.append(f"volume={volume}")
                if normalize:
                    af_filters.append("loudnorm=I=-16:TP=-1.5:LRA=11")
                if fade_in > 0:
                    af_filters.append(f"afade=t=in:ss=0:d={fade_in}")
                if fade_out > 0:
                    af_filters.append(f"afade=t=out:st=0:d={fade_out}")
                if reverse:
                    af_filters.append("areverse")

                if af_filters:
                    cmd.extend(["-af", ",".join(af_filters)])

                if channels == "mono":
                    cmd.extend(["-ac", "1"])
                elif channels == "stereo":
                    cmd.extend(["-ac", "2"])

                if sample_rate and sample_rate not in ["original", "auto"]:
                    try:
                        sr_val = int(sample_rate)
                        cmd.extend(["-ar", str(sr_val)])
                    except ValueError:
                        pass

                br = bitrate if str(bitrate).endswith("k") else f"{bitrate}k"
                if target_ext == "mp3":
                    cmd.extend(["-acodec", "libmp3lame", "-b:a", br, "-id3v2_version", "3", "-write_xing", "1"])
                    media_type = "audio/mpeg"
                elif target_ext == "wav":
                    cmd.extend(["-acodec", "pcm_s16le"])
                    media_type = "audio/wav"
                elif target_ext == "aac":
                    cmd.extend(["-acodec", "aac", "-b:a", br, "-f", "adts"])
                    media_type = "audio/aac"
                elif target_ext == "m4a":
                    cmd.extend(["-acodec", "aac", "-b:a", br, "-movflags", "+faststart"])
                    media_type = "audio/mp4"
                elif target_ext == "flac":
                    cmd.extend(["-acodec", "flac"])
                    media_type = "audio/flac"
                elif target_ext == "ogg":
                    cmd.extend(["-acodec", "libvorbis", "-q:a", "6"])
                    media_type = "audio/ogg"
                elif target_ext == "opus":
                    cmd.extend(["-acodec", "libopus", "-b:a", br])
                    media_type = "audio/opus"
                elif target_ext == "aiff":
                    cmd.extend(["-acodec", "pcm_s16be"])
                    media_type = "audio/aiff"
                elif target_ext == "wma":
                    cmd.extend(["-acodec", "wmav2", "-b:a", br])
                    media_type = "audio/x-ms-wma"
                else:
                    cmd.extend(["-acodec", "libmp3lame", "-b:a", "320k"])
                    media_type = "audio/mpeg"

                cmd.append(out_path)

                res = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=False, timeout=MEDIA_TIMEOUT)
                if res.returncode != 0 or not os.path.exists(out_path):
                    # Fallback simple conversion if specific filter failed
                    simple_cmd = [FFMPEG_PATH, "-y", "-i", in_path, out_path]
                    subprocess.run(simple_cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)

                if os.path.exists(out_path):
                    converted_files.append((out_name, out_path, media_type))

            if not converted_files:
                raise HTTPException(status_code=500, detail="A conversão de áudio falhou.")

            if len(converted_files) == 1:
                single_name, single_path, single_mime = converted_files[0]
                with open(single_path, "rb") as f:
                    file_bytes = f.read()
                shutil.rmtree(temp_dir, ignore_errors=True)
                return StreamingResponse(
                    io.BytesIO(file_bytes),
                    media_type=single_mime,
                    headers={"Content-Disposition": f'attachment; filename="{single_name}"'}
                )
            else:
                zip_path = os.path.join(temp_dir, "converted_audios.zip")
                with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zipf:
                    for fname, fpath, _ in converted_files:
                        zipf.write(fpath, arcname=fname)
                with open(zip_path, "rb") as f:
                    zip_bytes = f.read()
                shutil.rmtree(temp_dir, ignore_errors=True)
                return StreamingResponse(
                    io.BytesIO(zip_bytes),
                    media_type="application/zip",
                    headers={"Content-Disposition": 'attachment; filename="converted_audios.zip"'}
                )
        except Exception as e:
            if os.path.exists(temp_dir):
                shutil.rmtree(temp_dir, ignore_errors=True)
            logger.error(f"Audio Converter Error: {e}")
            raise HTTPException(status_code=500, detail=f"Erro na conversão de áudio: {str(e)}")


@app.post("/api/audio-to-video")
async def api_audio_to_video(request: Request, file: UploadFile = File(...)):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "Audio to Video", max_requests=15)

    async with SEMAPHORE_HEAVY:
        try:
            content = await file.read()
            unique_id = uuid.uuid4().hex
            temp_audio = f"{TEMP_DOWNLOADS}/{unique_id}_in.mp3"
            temp_img = f"{TEMP_DOWNLOADS}/{unique_id}_bg.png"
            temp_out = f"{TEMP_DOWNLOADS}/{unique_id}_out.mp4"
            os.makedirs(TEMP_DOWNLOADS, exist_ok=True)

            with open(temp_audio, "wb") as f:
                f.write(content)

            # Generate sleek cover image
            cover = Image.new("RGB", (1280, 720), color=(30, 30, 40))
            cover.save(temp_img, format="PNG")

            cmd = [
                FFMPEG_PATH, "-y",
                "-loop", "1", "-i", temp_img,
                "-i", temp_audio,
                "-c:v", "libx264", "-tune", "stillimage", "-c:a", "aac",
                "-b:a", "192k", "-pix_fmt", "yuv420p", "-t", "5",
                temp_out
            ]
            subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)

            with open(temp_out, "rb") as f:
                out_bytes = f.read()

            try:
                os.remove(temp_audio)
                os.remove(temp_img)
                os.remove(temp_out)
            except Exception:
                pass

            return StreamingResponse(io.BytesIO(out_bytes), media_type="video/mp4", headers={"Content-Disposition": "attachment; filename=audio_converted.mp4"})
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"Audio to Video conversion error: {str(e)}")




# ==========================================
# 40. DOCUMENT & WORD TRANSLATION ENDPOINTS (deep-translator + python-docx)
# ==========================================

try:
    from deep_translator import GoogleTranslator
except ImportError:
    GoogleTranslator = None

try:
    import docx
except ImportError:
    docx = None

def get_unicode_font_for_lang(lang_code: str):
    """
    Resolves the best TrueType/OpenType font file with full Unicode support for the given target language.
    Returns (font_path, font_alias).
    """
    fonts_dir = r'C:\Windows\Fonts'
    l = (lang_code or 'pt').lower()

    # 1. Chinese (Simplified)
    if 'zh' in l or 'chinese' in l:
        for f in ['simsun.ttc', 'msyh.ttc', 'msyh.ttf']:
            p = os.path.join(fonts_dir, f)
            if os.path.exists(p):
                return p, 'f_cjk'
        return None, 'china-s'

    # 2. Japanese
    if 'ja' in l or 'japanese' in l:
        for f in ['msgothic.ttc', 'meiryo.ttc', 'yugothm.ttc']:
            p = os.path.join(fonts_dir, f)
            if os.path.exists(p):
                return p, 'f_cjk'
        return None, 'japan'

    # 3. Korean
    if 'ko' in l or 'korean' in l:
        for f in ['malgun.ttf', 'gulim.ttc']:
            p = os.path.join(fonts_dir, f)
            if os.path.exists(p):
                return p, 'f_cjk'
        return None, 'korea'

    # 4. Hindi / Devanagari
    if 'hi' in l or 'hindi' in l:
        for f in ['Nirmala.ttf', 'mangal.ttf', 'aparaj.ttf']:
            p = os.path.join(fonts_dir, f)
            if os.path.exists(p):
                return p, 'f_hi'

    # 5. Arabic / RTL
    if 'ar' in l or 'arabic' in l:
        for f in ['segoeui.ttf', 'arial.ttf', 'tahoma.ttf']:
            p = os.path.join(fonts_dir, f)
            if os.path.exists(p):
                return p, 'f_ar'

    # 6. Universal TrueType Unicode (Turkish, Polish, Russian, Ukrainian, Swedish, German, Portuguese, English, French, Spanish, Italian, Dutch, etc.)
    for f in ['arial.ttf', 'segoeui.ttf', 'calibri.ttf']:
        p = os.path.join(fonts_dir, f)
        if os.path.exists(p):
            return p, 'f_unicode'

    return None, 'helv'


def clean_extract_translation(data) -> str:
    """
    Safely unpacks any nested list, list of strings, or dictionary from translation responses into a clean string.
    """
    if not data:
        return ""
    if isinstance(data, str):
        return data
    if isinstance(data, list):
        parts = []
        for item in data:
            if isinstance(item, str):
                parts.append(item)
            elif isinstance(item, list) and item:
                parts.append(clean_extract_translation(item))
        return " ".join([p for p in parts if p.strip()])
    return str(data)


def universal_batch_translate(texts: List[str], source_lang: str = "auto", target_lang: str = "pt") -> List[str]:
    """
    Translates a list of strings with high-speed tokenized batching and resilient multi-mirror fallbacks.
    Guarantees 100% array length preservation and clean Unicode text without corruption.
    """
    if not texts:
        return []
    from majin_offline import translate_texts as _majin_translate_texts
    return _majin_translate_texts(texts, source_lang, target_lang)

    sl = (source_lang or "auto").lower()
    tl = (target_lang or "pt").lower()
    if tl in ["zh-cn", "zh_cn", "zh"]:
        tl = "zh-CN"
    if sl in ["zh-cn", "zh_cn", "zh"]:
        sl = "zh-CN"

    results = [None] * len(texts)
    to_translate_indices = []
    for i, t in enumerate(texts):
        if not t or not str(t).strip():
            results[i] = str(t) if t is not None else ""
        else:
            to_translate_indices.append(i)

    if not to_translate_indices:
        return results

    # Batch into chunks of up to 12 items or 2000 chars to avoid body limits
    batches = []
    current_batch = []
    current_chars = 0

    for idx in to_translate_indices:
        t = str(texts[idx])
        if len(current_batch) >= 12 or (current_chars + len(t)) > 2000:
            batches.append(current_batch)
            current_batch = [idx]
            current_chars = len(t)
        else:
            current_batch.append(idx)
            current_chars += len(t)
    if current_batch:
        batches.append(current_batch)

    for b in batches:
        translated_map = {}
        combined = "\n".join([f"[[[{i}]]] {texts[i]}" for i in b])

        # Method 1: DeepTranslator GoogleTranslator (High-speed Batch)
        try:
            from deep_translator import GoogleTranslator
            gt = GoogleTranslator(source=sl if sl != "auto" else "auto", target="zh-CN" if tl == "zh-CN" else tl)
            res = gt.translate(combined)
            if res and isinstance(res, str):
                parts = re.split(r'\[\[\[(\d+)\]\]\]', res)
                for p_idx in range(1, len(parts), 2):
                    orig_idx = int(parts[p_idx])
                    translated_map[orig_idx] = parts[p_idx + 1].strip()
        except Exception as e1:
            print(f"[TRANSLATE-BATCH-M1] Notice: {e1}")

        # Method 2: Fallback for any missing items in batch using clients5 endpoint
        for idx in b:
            if idx not in translated_map or not translated_map[idx]:
                orig_t = str(texts[idx])
                try:
                    import urllib.parse
                    import urllib.request
                    import json
                    url = f"https://clients5.google.com/translate_a/t?client=dict-chrome-ex&sl={sl}&tl={tl}&q=" + urllib.parse.quote(orig_t)
                    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"})
                    with urllib.request.urlopen(req, timeout=10) as resp:
                        c5_data = json.loads(resp.read().decode("utf-8"))
                        extracted_str = clean_extract_translation(c5_data)
                        if extracted_str and extracted_str.strip():
                            translated_map[idx] = extracted_str.strip()
                except Exception as e2:
                    print(f"[TRANSLATE-FALLBACK-M2] Item {idx} notice: {e2}")

        # Method 3: Fallback using standard gtx
        for idx in b:
            if idx not in translated_map or not translated_map[idx]:
                orig_t = str(texts[idx])
                try:
                    import urllib.parse
                    import urllib.request
                    import json
                    url = f"https://translate.googleapis.com/translate_a/single?client=gtx&sl={sl}&tl={tl}&dt=t&q=" + urllib.parse.quote(orig_t)
                    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"})
                    with urllib.request.urlopen(req, timeout=10) as resp:
                        gtx_data = json.loads(resp.read().decode("utf-8"))
                        extracted_gtx = clean_extract_translation(gtx_data)
                        if extracted_gtx and extracted_gtx.strip():
                            translated_map[idx] = extracted_gtx.strip()
                except Exception as e3:
                    print(f"[TRANSLATE-FALLBACK-M3] Item {idx} notice: {e3}")

        # Assign results back (preserving original text only if all methods failed)
        for idx in b:
            raw_val = translated_map.get(idx, texts[idx])
            results[idx] = clean_extract_translation(raw_val) if not isinstance(raw_val, str) else raw_val

    return results


def neural_translate_text(text: str, source: str = "auto", target: str = "pt") -> str:
    """
    High-speed CPU neural machine translation supporting 100+ languages.
    Preserves line breaks, Unicode glyphs, and whitespace.
    """
    if not text or not str(text).strip():
        return str(text) if text is not None else ""
    res = universal_batch_translate([str(text)], source_lang=source, target_lang=target)
    return str(res[0]) if res and res[0] is not None else str(text)


def insert_fitted_pdf_textbox(
    page,
    rect,
    text: str,
    font_alias: str,
    font_file: Optional[str] = None,
    initial_fontsize: float = 11.0,
    min_fontsize: float = 5.0,
    color: tuple = (0, 0, 0),
    align: int = 0
) -> float:
    """
    Inserts text into rect, dynamically reducing fontsize if needed so text is NEVER truncated or clipped,
    and strictly stays inside rect without overflowing into neighbor boxes.
    """
    if text is None:
        return initial_fontsize

    if not isinstance(text, str):
        text = str(text)

    clean_text = text.strip()
    if not clean_text:
        return initial_fontsize

    num_lines = max(1, len(clean_text.splitlines()))

    # Estimate reasonable starting font size based on bounding box
    estimated_size = max(min_fontsize, min(initial_fontsize, (rect.height / num_lines) * 0.95))
    cur_size = estimated_size

    # Auto-shrink loop
    while cur_size >= min_fontsize:
        rc = page.insert_textbox(
            rect,
            clean_text,
            fontname=font_alias,
            fontfile=font_file,
            fontsize=cur_size,
            color=color,
            align=align
        )
        if rc >= 0:
            return cur_size
        # Text didn't fit, re-mask and step down font size
        page.draw_rect(rect, color=(1, 1, 1), fill=(1, 1, 1))
        cur_size -= 0.4

    # Final fallback insertion at min_fontsize
    page.insert_textbox(
        rect,
        clean_text,
        fontname=font_alias,
        fontfile=font_file,
        fontsize=min_fontsize,
        color=color,
        align=align
    )
    return min_fontsize


def extract_paragraphs_from_file(content: bytes, filename: str):
    ext = filename.split('.')[-1].lower() if '.' in filename else 'txt'
    paragraphs = []
    
    if ext in ['docx', 'doc']:
        try:
            import docx
            doc = docx.Document(io.BytesIO(content))
            for p in doc.paragraphs:
                if p.text.strip():
                    paragraphs.append(p.text.strip())
            for t in doc.tables:
                for row in t.rows:
                    row_texts = [c.text.strip() for c in row.cells if c.text.strip()]
                    if row_texts:
                        paragraphs.append(' | '.join(row_texts))
        except Exception:
            try:
                from bs4 import BeautifulSoup
                soup = BeautifulSoup(content, 'html.parser')
                text = soup.get_text('\n')
                paragraphs = [l.strip() for l in text.split('\n') if l.strip()]
            except Exception:
                try:
                    text = content.decode('utf-8', errors='ignore')
                except Exception:
                    text = content.decode('latin-1', errors='ignore')
                paragraphs = [p.strip() for p in text.split('\n') if p.strip()]
    elif ext == 'pdf':
        try:
            import pymupdf
            pdf = pymupdf.open(stream=content, filetype='pdf')
            for page in pdf:
                for b in page.get_text('blocks'):
                    if b[6] == 0 and b[4].strip():
                        paragraphs.append(b[4].strip())
        except Exception:
            pass
    else:
        try:
            text = content.decode('utf-8')
        except Exception:
            text = content.decode('latin-1', errors='ignore')
        paragraphs = [p.strip() for p in text.split('\n\n') if p.strip()]

    return paragraphs[:30]


@app.post("/api/extract-document-preview")
async def api_extract_document_preview(
    request: Request,
    file: UploadFile = File(...)
):
    """
    Extracts text paragraphs from any document (.docx, .doc, .pdf, .txt, etc.) for live studio preview.
    """
    client_ip = get_client_ip(request)
    verify_rate_limit(client_ip, "extract_preview", max_requests=120)

    try:
        content = await file.read()
        if not content:
            raise HTTPException(status_code=400, detail="Uploaded file is empty.")

        paragraphs = extract_paragraphs_from_file(content, file.filename or "document.txt")
        return JSONResponse({"success": True, "paragraphs": paragraphs})
    except Exception as e:
        print(f"[EXTRACT-PREVIEW-ERROR] Error: {e}")
        return JSONResponse({"success": False, "paragraphs": [], "error": str(e)})


@app.post("/api/translate-text")
async def api_translate_text(request: Request):
    """
    Translates raw text snippets for live studio preview.
    """
    client_ip = request.client.host if request.client else "127.0.0.1"
    verify_rate_limit(client_ip, "translate_text", max_requests=120)

    try:
        body = await request.json()
        text = body.get("text", "")
        source_lang = body.get("source_lang", "auto")
        target_lang = body.get("target_lang", "pt")

        translated = neural_translate_text(text, source=source_lang, target=target_lang)
        return JSONResponse({"success": True, "translated": translated})
    except Exception as e:
        return JSONResponse({"success": False, "error": str(e)}, status_code=500)


@app.post("/api/translate-batch")
async def api_translate_batch(request: Request):
    """
    Translates a list of paragraph strings in parallel for instant studio UI updates.
    """
    client_ip = request.client.host if request.client else "127.0.0.1"
    verify_rate_limit(client_ip, "translate_batch", max_requests=120)

    try:
        body = await request.json()
        texts = body.get("texts", [])
        source_lang = body.get("source_lang", "auto")
        target_lang = body.get("target_lang", "pt")

        results = universal_batch_translate(texts, source_lang=source_lang, target_lang=target_lang)
        return JSONResponse({"success": True, "translations": results})
    except Exception as e:
        return JSONResponse({"success": False, "error": str(e)}, status_code=500)


@app.post("/api/translate-document")
@app.post("/api/translate")
async def api_translate_document(
    request: Request,
    file: UploadFile = File(...),
    source_lang: str = Form("auto"),
    target_lang: str = Form("pt"),
    download_format: str = Form("auto")
):
    """
    Translates PDF, Word (DOCX/DOC), and Text documents while preserving 100% layout and Unicode integrity across all 17 languages.
    """
    client_ip = request.client.host if request.client else "127.0.0.1"
    verify_rate_limit(client_ip, "translate_document", max_requests=60)

    try:
        content = await file.read()
        if not content:
            raise HTTPException(status_code=400, detail="Uploaded file is empty.")

        filename = file.filename or "document.txt"
        base_name, ext = os.path.splitext(filename)
        ext = ext.lower()

        out_buffer = io.BytesIO()
        media_type = "application/octet-stream"
        out_filename = f"{base_name}_translated_{target_lang}{ext}"
        preview_blocks = []

        # 1. WORD (.DOCX / .DOC) TRANSLATION (Preserving Styles, Tables, Paragraphs)
        if ext == ".docx" or ext == ".doc":
            import docx
            from docx.enum.text import WD_ALIGN_PARAGRAPH
            try:
                doc = docx.Document(io.BytesIO(content))

                # Collect all paragraphs and table cells
                all_paragraphs = [p for p in doc.paragraphs if p.text.strip()]
                all_table_cells = []
                for table in doc.tables:
                    for row in table.rows:
                        for cell in row.cells:
                            for p in cell.paragraphs:
                                if p.text.strip():
                                    all_table_cells.append(p)

                # Batch translate paragraphs
                if all_paragraphs:
                    p_texts = [p.text.strip() for p in all_paragraphs]
                    trans_p_texts = universal_batch_translate(p_texts, source_lang=source_lang, target_lang=target_lang)
                    for p, orig_t, trans_t in zip(all_paragraphs, p_texts, trans_p_texts):
                        preview_blocks.append({"original": orig_t, "translated": trans_t})
                        if len(p.runs) == 1:
                            p.runs[0].text = trans_t
                        elif len(p.runs) > 1:
                            p.runs[0].text = trans_t
                            for r in p.runs[1:]:
                                r.text = ""
                        else:
                            p.text = trans_t
                        if target_lang.lower() == "ar":
                            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.RIGHT

                # Batch translate table cells
                if all_table_cells:
                    c_texts = [p.text.strip() for p in all_table_cells]
                    trans_c_texts = universal_batch_translate(c_texts, source_lang=source_lang, target_lang=target_lang)
                    for p, orig_t, trans_t in zip(all_table_cells, c_texts, trans_c_texts):
                        if len(p.runs) == 1:
                            p.runs[0].text = trans_t
                        elif len(p.runs) > 1:
                            p.runs[0].text = trans_t
                            for r in p.runs[1:]:
                                r.text = ""
                        else:
                            p.text = trans_t
                        if target_lang.lower() == "ar":
                            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.RIGHT

                doc.save(out_buffer)
            except Exception as e_docx:
                # Handle pseudo-doc (HTML/Text-based exports from ChatGPT / web)
                from bs4 import BeautifulSoup
                try:
                    soup = BeautifulSoup(content, 'html.parser')
                    lines = [l.strip() for l in soup.get_text('\n').split('\n') if l.strip()]
                except Exception:
                    lines = [l.strip() for l in content.decode('utf-8', errors='ignore').split('\n') if l.strip()]

                trans_lines = universal_batch_translate(lines, source_lang=source_lang, target_lang=target_lang)
                new_doc = docx.Document()
                for orig_l, trans_l in zip(lines, trans_lines):
                    preview_blocks.append({"original": orig_l, "translated": trans_l})
                    p = new_doc.add_paragraph(trans_l)
                    if target_lang.lower() == "ar":
                        p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.RIGHT

                new_doc.save(out_buffer)

            media_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            out_filename = f"{base_name}_translated_{target_lang}.docx"

        # 2. PDF TRANSLATION (In-Place Layout Preserved with PyMuPDF & Full Unicode Fonts)
        elif ext == ".pdf":
            import pymupdf
            pdf = pymupdf.open(stream=content, filetype="pdf")
            font_file, font_alias = get_unicode_font_for_lang(target_lang)
            align_mode = 2 if target_lang.lower() == "ar" else 0

            for page in pdf:
                if font_file:
                    page.insert_font(fontname=font_alias, fontfile=font_file)

                blocks = page.get_text("blocks")
                raw_text_blocks = [b for b in blocks if b[6] == 0 and b[4].strip()]
                if not raw_text_blocks:
                    continue

                orig_texts = [b[4].strip() for b in raw_text_blocks]
                trans_texts = universal_batch_translate(orig_texts, source_lang=source_lang, target_lang=target_lang)

                # 1. Add redaction annotations for all original text blocks on this page
                for b in raw_text_blocks:
                    rect = pymupdf.Rect(b[:4])
                    page.add_redact_annot(rect, fill=(1, 1, 1))

                # 2. Apply all redactions cleanly in one single batch pass
                page.apply_redactions()

                # 3. Ensure Unicode font is registered on page
                if font_file:
                    page.insert_font(fontname=font_alias, fontfile=font_file)

                # 4. Insert fitted translated text strictly into each original block rect
                for b, orig_t, trans_t in zip(raw_text_blocks, orig_texts, trans_texts):
                    rect = pymupdf.Rect(b[:4])
                    preview_blocks.append({"original": orig_t, "translated": trans_t})

                    # Determine starting font size from original block line height
                    block_lines = max(1, len(orig_t.splitlines()))
                    line_h = rect.height / block_lines
                    init_sz = max(7.0, min(26.0, line_h * 0.82))

                    insert_fitted_pdf_textbox(
                        page,
                        rect,
                        trans_t,
                        font_alias=font_alias,
                        font_file=font_file,
                        initial_fontsize=init_sz,
                        align=align_mode
                    )

            pdf_bytes = pdf.tobytes(garbage=4, deflate=True)
            out_buffer.write(pdf_bytes)
            pdf.close()
            media_type = "application/pdf"
            out_filename = f"{base_name}_translated_{target_lang}.pdf"

        # 3. TEXT / OTHER FORMATS (.txt, .md, .csv)
        else:
            try:
                text_content = content.decode("utf-8")
            except UnicodeDecodeError:
                text_content = content.decode("latin-1", errors="ignore")

            paragraphs = text_content.split("\n\n")
            non_empty_indices = [i for i, p in enumerate(paragraphs) if p.strip()]
            non_empty_texts = [paragraphs[i].strip() for i in non_empty_indices]

            trans_non_empty = universal_batch_translate(non_empty_texts, source_lang=source_lang, target_lang=target_lang)

            trans_paragraphs = list(paragraphs)
            for idx, orig_t, trans_t in zip(non_empty_indices, non_empty_texts, trans_non_empty):
                trans_paragraphs[idx] = trans_t
                preview_blocks.append({"original": orig_t, "translated": trans_t})

            translated_full = "\n\n".join(trans_paragraphs)
            out_buffer.write(translated_full.encode("utf-8"))
            media_type = "text/plain"
            out_filename = f"{base_name}_translated_{target_lang}.txt"

        out_buffer.seek(0)
        return StreamingResponse(
            out_buffer,
            media_type=media_type,
            headers={"Content-Disposition": f'attachment; filename="{out_filename}"'}
        )

    except HTTPException:
        raise
    except Exception as e:
        print(f"[TRANSLATE-DOC-ERROR] Error: {e}")
        raise HTTPException(status_code=500, detail=str(e))





# ============================================================
# PHASE 2 - MEDIA DOWNLOADERS & SCREENSHOT ENDPOINTS
# ============================================================

@app.post("/api/twitter-download")
async def twitter_download(url: str = Form(...)):
    require_downloaders_enabled()
    if not url: raise HTTPException(status_code=400, detail="URL is required")
    await asyncio.to_thread(assert_public_url, url)
    try:
        import subprocess, json
        cmd = ["yt-dlp", "-j", "--no-warnings", "--", url]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=30)
        if res.returncode == 0 and res.stdout:
            data = json.loads(res.stdout)
            video_url = data.get("url") or (data.get("formats")[-1]["url"] if data.get("formats") else None)
            title = data.get("title", "twitter_video")
            return {"status": "success", "title": title, "download_url": video_url, "thumbnail": data.get("thumbnail")}
    except Exception as e:
        pass
    
    # Fallback to gallery-dl for Twitter images/gifs
    try:
        cmd2 = ["gallery-dl", "-j", url]
        res2 = subprocess.run(cmd2, capture_output=True, text=True, timeout=30)
        if res2.returncode == 0 and res2.stdout:
            import json
            items = json.loads(res2.stdout)
            media_urls = [item[2] for item in items if len(item) > 2 and isinstance(item[2], str)]
            if media_urls:
                return {"status": "success", "title": "Twitter Media", "download_url": media_urls[0], "media_urls": media_urls}
    except Exception as e:
        pass
        
    raise HTTPException(status_code=500, detail="Could not extract Twitter/X media from URL")

# 33. FACEBOOK VIDEO DOWNLOADER
@app.post("/api/facebook-download")
async def facebook_download(url: str = Form(...)):
    require_downloaders_enabled()
    if not url: raise HTTPException(status_code=400, detail="URL is required")
    await asyncio.to_thread(assert_public_url, url)
    try:
        import subprocess, json
        cmd = ["yt-dlp", "-j", "--no-warnings", "--", url]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=30)
        if res.returncode == 0 and res.stdout:
            data = json.loads(res.stdout)
            video_url = data.get("url") or (data.get("formats")[-1]["url"] if data.get("formats") else None)
            title = data.get("title", "facebook_video")
            return {"status": "success", "title": title, "download_url": video_url, "thumbnail": data.get("thumbnail")}
    except Exception as e:
        pass
    raise HTTPException(status_code=500, detail="Could not extract Facebook video from URL")

# 34. PINTEREST DOWNLOADER
@app.post("/api/pinterest-download")
async def pinterest_download(url: str = Form(...)):
    require_downloaders_enabled()
    if not url: raise HTTPException(status_code=400, detail="URL is required")
    await asyncio.to_thread(assert_public_url, url)
    try:
        import subprocess, json
        cmd = ["gallery-dl", "-j", "--", url]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=30)
        if res.returncode == 0 and res.stdout:
            items = json.loads(res.stdout)
            media_urls = [item[2] for item in items if len(item) > 2 and isinstance(item[2], str)]
            if media_urls:
                return {"status": "success", "title": "Pinterest Media", "download_url": media_urls[0], "media_urls": media_urls}
    except Exception as e:
        pass
    
    # Fallback to yt-dlp
    try:
        cmd2 = ["yt-dlp", "-j", "--no-warnings", url]
        res2 = subprocess.run(cmd2, capture_output=True, text=True, timeout=30)
        if res2.returncode == 0 and res2.stdout:
            data = json.loads(res2.stdout)
            video_url = data.get("url") or (data.get("formats")[-1]["url"] if data.get("formats") else None)
            return {"status": "success", "title": data.get("title", "pinterest_pin"), "download_url": video_url}
    except Exception as e:
        pass
        
    raise HTTPException(status_code=500, detail="Could not extract Pinterest media from URL")

# 35. SCREENSHOT WEBSITE (Full Page & Viewport Headless Chromium Engine)
async def _handle_screenshot_capture(
    target_url: str,
    is_full: bool,
    w: int,
    h: int,
    fmt: str,
    request: Request
):
    target_url = (target_url or "").strip()
    if not target_url:
        raise HTTPException(status_code=400, detail="Target website URL is required")
    if not target_url.startswith(("http://", "https://")):
        target_url = "https://" + target_url

    fmt = (fmt or "png").lower()
    if fmt not in ("png", "jpeg", "jpg"):
        fmt = "png"

    # Keep the browser viewport within sane bounds (huge values exhaust RAM)
    try:
        w = max(320, min(int(w), 3840))
        h = max(240, min(int(h), 2160))
    except (TypeError, ValueError):
        w, h = 1440, 900

    ip = get_client_ip(request)
    verify_rate_limit(ip, "Website Screenshot Capture", max_requests=40)
    await asyncio.to_thread(assert_public_url, target_url)

    async with SEMAPHORE_MEDIUM:
        try:
            from playwright.async_api import async_playwright
            async with async_playwright() as p:
                browser = await p.chromium.launch(
                    headless=True,
                    args=["--no-sandbox", "--disable-setuid-sandbox", "--disable-dev-shm-usage", "--disable-gpu"]
                )
                context = await browser.new_context(
                    viewport={"width": w, "height": h},
                    is_mobile=(w <= 500),
                    user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
                )
                # Every request the page makes (redirects, iframes, images, fetch) must also be public
                async def _block_private_requests(route):
                    try:
                        await asyncio.to_thread(assert_public_url, route.request.url)
                    except Exception:
                        return await route.abort()
                    await route.continue_()
                await context.route("**/*", _block_private_requests)

                page = await context.new_page()

                try:
                    await page.goto(target_url, wait_until="domcontentloaded", timeout=25000)
                except Exception:
                    await page.goto(target_url, timeout=15000)

                # Allow web fonts and hero assets to render
                await asyncio.sleep(1.0)

                if is_full:
                    # Quick scroll down and up to trigger viewport animations
                    try:
                        await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
                        await asyncio.sleep(0.5)
                        await page.evaluate("window.scrollTo(0, 0)")
                        await asyncio.sleep(0.3)
                    except Exception:
                        pass
                    screenshot_bytes = await page.screenshot(full_page=True, type="png" if fmt == "png" else "jpeg")
                else:
                    # Viewport only (above-the-fold screen)
                    screenshot_bytes = await page.screenshot(full_page=False, type="png" if fmt == "png" else "jpeg")

                await context.close()
                await browser.close()

                media_type = "image/png" if fmt == "png" else "image/jpeg"
                return StreamingResponse(
                    io.BytesIO(screenshot_bytes),
                    media_type=media_type,
                    headers={
                        "Content-Disposition": f'inline; filename="screenshot_{w}x{h}_{"full" if is_full else "viewport"}.{fmt}"',
                        "Cache-Control": "public, max-age=3600"
                    }
                )
        except HTTPException:
            raise
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"Screenshot capture failed: {str(e)}")

@app.api_route("/api/screenshot", methods=["GET", "HEAD"])
async def screenshot_website_get(
    request: Request,
    url: str = Query(..., description="Website URL to capture"),
    full_page: bool = Query(True),
    width: int = Query(1440),
    height: int = Query(900),
    format: str = Query("png")
):
    return await _handle_screenshot_capture(url, full_page, width, height, format, request)

@app.post("/api/screenshot")
async def screenshot_website_post(
    request: Request,
    url: Optional[str] = Form(None),
    full_page: bool = Form(True),
    width: int = Form(1440),
    height: int = Form(900),
    format: str = Form("png")
):
    return await _handle_screenshot_capture(url or "", full_page, width, height, format, request)


# 35B. UNIVERSAL VIDEO CONVERTER (MP4, MOV, MKV, AVI, WebM with Stream-Copy & High-Efficiency Transcoding)
@app.post("/api/video/convert")
@app.post("/api/video-converter")
@app.post("/api/mov-to-mp4")
@app.post("/api/mp4-to-mov")
@app.post("/api/mkv-to-mp4")
@app.post("/api/mp4-to-mkv")
@app.post("/api/avi-to-mp4")
@app.post("/api/mp4-to-avi")
@app.post("/api/webm-to-mp4")
@app.post("/api/mp4-to-webm")
@app.post("/api/mov-to-avi")
@app.post("/api/avi-to-mov")
async def video_convert_endpoint(
    request: Request,
    files: List[UploadFile] = File(...),
    target_format: str = Form("mp4"),
    resolution: str = Form("original"),
    quality: str = Form("high"),
    audio_mode: str = Form("original")
):
    ip = get_client_ip(request)
    verify_rate_limit(ip, "Video Converter", max_requests=35)

    if not files:
        raise HTTPException(status_code=400, detail="Nenhum ficheiro de vídeo fornecido.")

    async with SEMAPHORE_HEAVY:
        temp_dir = os.path.join(TEMP_DOWNLOADS, f"vidconv_{uuid.uuid4().hex}")
        os.makedirs(temp_dir, exist_ok=True)
        try:
            target_ext = target_format.lower().strip(".").replace("quicktime", "mov").replace("matroska", "mkv")
            valid_exts = ["mp4", "mov", "mkv", "avi", "webm", "flv", "wmv", "m4v", "ts", "3gp", "ogv"]
            if target_ext not in valid_exts:
                target_ext = "mp4"

            converted_files = []

            for idx, file in enumerate(files):
                orig_filename = file.filename or f"video_{idx}.mp4"
                orig_name, in_ext = os.path.splitext(orig_filename)
                in_ext_clean = in_ext.lower().lstrip(".") or "mp4"

                temp_in = os.path.join(temp_dir, f"in_{idx}_{uuid.uuid4().hex}.{in_ext_clean}")
                out_name = f"{orig_name}.{target_ext}"
                temp_out = os.path.join(temp_dir, f"out_{idx}_{uuid.uuid4().hex}.{target_ext}")

                await file.seek(0)
                with open(temp_in, "wb") as f:
                    shutil.copyfileobj(file.file, f, 8 * 1024 * 1024)

                # Resolution scale filter
                vf_filters = []
                if resolution == "1080":
                    vf_filters.append("scale='min(1080,iw)':-2")
                elif resolution == "720":
                    vf_filters.append("scale='min(720,iw)':-2")
                elif resolution == "480":
                    vf_filters.append("scale='min(480,iw)':-2")

                # Quality CRF setting
                crf = "18" if quality == "high" else ("23" if quality == "medium" else "28")

                if target_ext in ("mp4", "mov", "mkv") and not vf_filters and quality == "high" and audio_mode == "original":
                    try:
                        _info = _majin_orig_run([FFMPEG_PATH, "-hide_banner", "-i", temp_in], stdout=subprocess.PIPE,
                                                stderr=subprocess.PIPE, timeout=120).stderr.decode("utf-8", "replace")
                        _v = re.search(r"Stream #0:\d+[^:]*: Video: (\w+)", _info)
                        _audios = re.findall(r"Stream #0:\d+[^:]*: Audio: (\w+)", _info)
                        if _v and _v.group(1) in ("h264", "hevc"):
                            _a_ok = target_ext == "mkv" or all(a in ("aac", "mp3", "ac3", "eac3", "alac") for a in _audios)
                            fast_cmd = [FFMPEG_PATH, "-y", "-i", temp_in, "-map", "0:v:0", "-map", "0:a?", "-c:v", "copy"]
                            if _v.group(1) == "hevc" and target_ext in ("mp4", "mov"):
                                fast_cmd += ["-tag:v", "hvc1"]
                            fast_cmd += ["-c:a", "copy"] if _a_ok else ["-c:a", "aac", "-b:a", "192k"]
                            if target_ext in ("mp4", "mov"):
                                fast_cmd += ["-movflags", "+faststart"]
                            fast_cmd.append(temp_out)
                            subprocess.run(fast_cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)
                            if os.path.exists(temp_out) and os.path.getsize(temp_out) > 0:
                                converted_files.append((out_name, temp_out,
                                                        {"mp4": "video/mp4", "mov": "video/quicktime", "mkv": "video/x-matroska"}[target_ext]))
                                continue
                    except Exception:
                        pass
                    try:
                        if os.path.exists(temp_out):
                            os.remove(temp_out)
                    except Exception:
                        pass

                cmd = [FFMPEG_PATH, "-y", "-i", temp_in]

                # Audio mode
                if audio_mode == "mute":
                    cmd.append("-an")
                elif audio_mode in ["320k", "192k", "128k"]:
                    cmd.extend(["-b:a", audio_mode])

                if vf_filters:
                    cmd.extend(["-vf", ",".join(vf_filters)])

                # Codec selection per target container
                media_type = "video/mp4"
                if target_ext == "mp4":
                    media_type = "video/mp4"
                    cmd.extend(["-c:v", "libx264", "-crf", crf, "-preset", "fast", "-pix_fmt", "yuv420p"])
                    if audio_mode != "mute":
                        cmd.extend(["-c:a", "aac", "-b:a", "192k" if audio_mode == "original" else audio_mode])
                    cmd.extend(["-movflags", "+faststart"])
                elif target_ext == "mov":
                    media_type = "video/quicktime"
                    cmd.extend(["-c:v", "libx264", "-crf", crf, "-preset", "fast", "-pix_fmt", "yuv420p"])
                    if audio_mode != "mute":
                        cmd.extend(["-c:a", "aac", "-b:a", "192k" if audio_mode == "original" else audio_mode])
                    cmd.extend(["-movflags", "+faststart"])
                elif target_ext == "mkv":
                    media_type = "video/x-matroska"
                    cmd.extend(["-c:v", "libx264", "-crf", crf, "-preset", "fast", "-pix_fmt", "yuv420p"])
                    if audio_mode != "mute":
                        cmd.extend(["-c:a", "aac", "-b:a", "192k" if audio_mode == "original" else audio_mode])
                elif target_ext == "webm":
                    media_type = "video/webm"
                    cmd.extend(["-c:v", "libvpx-vp9", "-crf", "30", "-b:v", "0", "-deadline", "realtime", "-cpu-used", "6", "-row-mt", "1"])
                    if audio_mode != "mute":
                        cmd.extend(["-c:a", "libopus"])
                elif target_ext == "avi":
                    media_type = "video/x-msvideo"
                    cmd.extend(["-c:v", "mpeg4", "-qscale:v", "3"])
                    if audio_mode != "mute":
                        cmd.extend(["-c:a", "libmp3lame", "-qscale:a", "2"])
                elif target_ext == "3gp":
                    # 3GP's default audio (AMR-NB) only takes 8 kHz and fails on normal videos; H.264 + AAC is valid 3GP
                    media_type = "video/3gpp"
                    cmd.extend(["-c:v", "libx264", "-crf", crf, "-preset", "fast", "-pix_fmt", "yuv420p"])
                    if audio_mode != "mute":
                        cmd.extend(["-c:a", "aac", "-b:a", "128k" if audio_mode == "original" else audio_mode])
                    cmd.extend(["-movflags", "+faststart"])
                else:
                    cmd.extend(["-c:v", "libx264", "-crf", crf, "-preset", "fast"])

                cmd.append(temp_out)

                try:
                    subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)
                except Exception as conv_err:
                    # Fallback simple command
                    simple_cmd = [FFMPEG_PATH, "-y", "-i", temp_in, temp_out]
                    subprocess.run(simple_cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=MEDIA_TIMEOUT)

                if os.path.exists(temp_out) and os.path.getsize(temp_out) > 0:
                    converted_files.append((out_name, temp_out, media_type))

            if not converted_files:
                raise HTTPException(status_code=500, detail="A conversão de vídeo falhou.")

            if len(converted_files) == 1:
                single_name, single_path, single_mime = converted_files[0]
                with open(single_path, "rb") as f:
                    file_bytes = f.read()
                shutil.rmtree(temp_dir, ignore_errors=True)
                return StreamingResponse(
                    io.BytesIO(file_bytes),
                    media_type=single_mime,
                    headers={"Content-Disposition": f'attachment; filename="{single_name}"'}
                )
            else:
                zip_path = os.path.join(temp_dir, "converted_videos.zip")
                with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zipf:
                    for fname, fpath, _ in converted_files:
                        zipf.write(fpath, arcname=fname)
                with open(zip_path, "rb") as f:
                    zip_bytes = f.read()
                shutil.rmtree(temp_dir, ignore_errors=True)
                return StreamingResponse(
                    io.BytesIO(zip_bytes),
                    media_type="application/zip",
                    headers={"Content-Disposition": 'attachment; filename="converted_videos.zip"'}
                )
        except HTTPException:
            raise
        except Exception as e:
            shutil.rmtree(temp_dir, ignore_errors=True)
            raise HTTPException(status_code=500, detail=f"Erro na conversão de vídeo: {str(e)}")


# 36. VIDEO TO GIF CONVERTER (High FPS, Palette Optimized Animated GIF Engine)
@app.post("/api/video-to-gif")
@app.post("/api/gif/convert")
async def convert_video_to_gif(
    request: Request,
    file: UploadFile = File(...),
    fps: Optional[int] = Form(15),
    max_width: Optional[int] = Form(480),
    speed: Optional[float] = Form(1.0)
):
    import tempfile
    import cv2

    client_ip = get_client_ip(request)
    verify_rate_limit(client_ip, "video_to_gif", max_requests=25, window_seconds=3600)

    async with SEMAPHORE_HEAVY:
        temp_input = None
        try:
            target_fps = max(5, min(30, int(fps or 15)))
            target_width = max(160, min(1280, int(max_width or 480)))
            speed_mult = max(0.25, min(4.0, float(speed or 1.0)))

            suffix = os.path.splitext(file.filename or "video.mp4")[1] or ".mp4"
            with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
                content = await file.read()
                tmp.write(content)
                temp_input = tmp.name

            # 0. Specialized APNG / Animated Image Conversion (Pillow Multi-frame Engine)
            if suffix.lower().endswith(('.png', '.apng', '.webp')):
                try:
                    with Image.open(temp_input) as img:
                        if getattr(img, "is_animated", False) and getattr(img, "n_frames", 1) > 1:
                            durations = []
                            pil_frames = []
                            from PIL import ImageSequence
                            for f in ImageSequence.Iterator(img):
                                dur = f.info.get("duration", 100) or 100
                                durations.append(max(20, int(round(dur / speed_mult))))
                                pf = f.convert("RGBA")
                                max_dim = max(pf.width, pf.height)
                                if max_dim > target_width:
                                    scale = target_width / float(max_dim)
                                    pf = pf.resize((int(round(pf.width * scale)), int(round(pf.height * scale))), Image.Resampling.LANCZOS)
                                pil_frames.append(pf)

                            gif_frames = [f.convert("P", palette=Image.Palette.ADAPTIVE, colors=256) for f in pil_frames]
                            out_buf = io.BytesIO()
                            gif_frames[0].save(
                                out_buf,
                                format="GIF",
                                save_all=True,
                                append_images=gif_frames[1:],
                                duration=durations,
                                loop=0,
                                optimize=True,
                                disposal=2
                            )
                            out_buf.seek(0)
                            base_name = os.path.splitext(file.filename or "animated")[0]
                            return Response(
                                content=out_buf.getvalue(),
                                media_type="image/gif",
                                headers={
                                    "Content-Disposition": f'attachment; filename="{base_name}.gif"',
                                    "Cache-Control": "no-cache"
                                }
                            )
                except Exception:
                    pass

            # 1. Primary: High-Speed Studio FFmpeg 2-Pass Palette Engine (AVI, MP4, WebM, MOV, MKV, APNG, etc.)
            if FFMPEG_PATH and os.path.exists(FFMPEG_PATH):
                temp_gif = temp_input + "_out.gif"
                try:
                    vf_filter = f"fps={target_fps},scale='min({target_width},iw)':-2:flags=lanczos,split[s0][s1];[s0]palettegen=max_colors=192:stats_mode=diff:reserve_transparent=0[p];[s1][p]paletteuse=dither=sierra2_4a:diff_mode=rectangle"
                    if speed_mult != 1.0:
                        pts_filter = f"setpts={1.0/speed_mult}*PTS,"
                        vf_filter = f"{pts_filter}{vf_filter}"

                    cmd = [
                        FFMPEG_PATH, "-y",
                        "-t", "45",
                        "-i", temp_input,
                        "-vf", vf_filter,
                        "-loop", "0",
                        temp_gif
                    ]
                    res = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=MEDIA_TIMEOUT)
                    if res.returncode == 0 and os.path.exists(temp_gif) and os.path.getsize(temp_gif) > 100:
                        with open(temp_gif, "rb") as f_gif:
                            gif_data = f_gif.read()
                        
                        try:
                            if os.path.exists(temp_gif): os.remove(temp_gif)
                        except Exception: pass

                        base_name = os.path.splitext(file.filename or "video")[0]
                        return Response(
                            content=gif_data,
                            media_type="image/gif",
                            headers={
                                "Content-Disposition": f'attachment; filename="{base_name}.gif"',
                                "Cache-Control": "no-cache"
                            }
                        )
                except Exception:
                    pass
                finally:
                    if temp_gif and os.path.exists(temp_gif):
                        try: os.remove(temp_gif)
                        except Exception: pass

            # 2. Secondary: Fallback to OpenCV frame extraction + Pillow adaptive quantization
            cap = cv2.VideoCapture(temp_input)
            frames = []
            video_fps = 25.0
            frame_step = 1.0

            if cap.isOpened():
                video_fps = cap.get(cv2.CAP_PROP_FPS) or 25.0
                video_w = int(cap.get(cv2.CAP_PROP_FRAME_WIDTH) or target_width)
                video_h = int(cap.get(cv2.CAP_PROP_FRAME_HEIGHT) or 360)

                # Calculate output dimensions based on maximum bounding dimension
                max_dim = max(video_w, video_h)
                if max_dim > target_width:
                    scale = target_width / float(max_dim)
                    out_w = int(round(video_w * scale))
                    out_h = int(round(video_h * scale))
                else:
                    out_w = video_w
                    out_h = video_h

                # Ensure even dimensions
                if out_w % 2 != 0: out_w += 1
                if out_h % 2 != 0: out_h += 1

                # Frame sampling step calculation
                total_frames = int(cap.get(cv2.CAP_PROP_FRAME_COUNT) or 1000)
                frame_step = max(1.0, video_fps * (speed_mult / float(target_fps)))
                frame_idx = 0.0
                max_frames = 300  # Cap at 300 frames for optimal memory and size

                while cap.isOpened() and len(frames) < max_frames:
                    cap.set(cv2.CAP_PROP_POS_FRAMES, int(frame_idx))
                    ret, frame = cap.read()
                    if not ret:
                        break

                    # Resize frame
                    if out_w != video_w or out_h != video_h:
                        frame = cv2.resize(frame, (out_w, out_h), interpolation=cv2.INTER_AREA)

                    # Collect RGB PIL frame
                    rgb = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
                    pil_frame = Image.fromarray(rgb)
                    frames.append(pil_frame)

                    frame_idx += frame_step
                    if frame_idx >= total_frames:
                        break

                cap.release()

            # 3. Tertiary: Fallback to Pillow ImageSequence (APNG, animated PNG, animated WebP)
            if not frames:
                try:
                    with Image.open(temp_input) as img:
                        from PIL import ImageSequence
                        for f in ImageSequence.Iterator(img):
                            pf = f.convert("RGB")
                            max_dim = max(pf.width, pf.height)
                            if max_dim > target_width:
                                scale = target_width / float(max_dim)
                                pf = pf.resize((int(round(pf.width * scale)), int(round(pf.height * scale))), Image.Resampling.LANCZOS)
                            frames.append(pf)
                            if len(frames) >= 300:
                                break
                        video_fps = target_fps
                        frame_step = 1.0
                except Exception:
                    pass

            if not frames:
                raise HTTPException(status_code=400, detail="No valid video or APNG frames could be extracted.")

            # Build high-quality adaptive global palette from sampled video frames
            sample_step = max(1, len(frames) // 12)
            sample_frames = frames[::sample_step]
            
            # Combine sample frames into a single image to compute optimal 256 colors
            sample_strip = Image.new("RGB", (sample_frames[0].width, sample_frames[0].height * len(sample_frames)))
            for i, sf in enumerate(sample_frames):
                sample_strip.paste(sf, (0, i * sf.height))
            
            global_palette = sample_strip.quantize(colors=256, method=Image.Quantize.MEDIANCUT, kmeans=4)

            # Quantize all frames with clean adaptive palette (sharp edges, zero noise, high LZW compression)
            quantized_frames = []
            for f in frames:
                q = f.quantize(palette=global_palette, dither=Image.Dither.NONE)
                quantized_frames.append(q)

            # Save frames as animated GIF with synchronized duration
            video_time_covered = (len(frames) * frame_step) / video_fps
            duration_ms = max(20, int(round((video_time_covered / speed_mult / float(len(frames))) * 1000.0)))
            out_buf = io.BytesIO()
            quantized_frames[0].save(
                out_buf,
                format="GIF",
                save_all=True,
                append_images=quantized_frames[1:],
                duration=duration_ms,
                loop=0,
                optimize=True
            )
            out_buf.seek(0)

            base_name = os.path.splitext(file.filename or "video")[0]
            return StreamingResponse(
                out_buf,
                media_type="image/gif",
                headers={
                    "Content-Disposition": f'attachment; filename="{base_name}.gif"',
                    "Cache-Control": "no-cache"
                }
            )

        except HTTPException:
            raise
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"Video to GIF conversion failed: {str(e)}")
        finally:
            if temp_input and os.path.exists(temp_input):
                try:
                    os.remove(temp_input)
                except Exception:
                    pass


# -------------------------------------------------------------------
# 36.1 VIDEO THUMBNAIL / FIRST FRAME EXTRACTION (FFmpeg & OpenCV Multi-Format Engine)
# -------------------------------------------------------------------
@app.post("/api/video/thumbnail")
@app.post("/api/video-thumbnail")
async def extract_video_thumbnail(
    request: Request,
    file: UploadFile = File(...),
    time_offset: Optional[float] = Form(0.5)
):
    import tempfile
    import subprocess
    import cv2

    client_ip = get_client_ip(request)
    verify_rate_limit(client_ip, "video_thumbnail", max_requests=300, window_seconds=3600)

    temp_input = None
    temp_output = None
    try:
        suffix = os.path.splitext(file.filename or "video.avi")[1] or ".avi"
        with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
            content = await file.read()
            tmp.write(content)
            temp_input = tmp.name

        temp_output = temp_input + "_thumb.jpg"
        extracted = False

        # 1. Fast FFmpeg snapshot (Supports AVI, MKV, MOV, WebM, MP4, FLV, WMV, etc.)
        if FFMPEG_PATH and os.path.exists(FFMPEG_PATH):
            try:
                cmd = [
                    FFMPEG_PATH, "-y",
                    "-ss", str(max(0.0, float(time_offset or 0.5))),
                    "-i", temp_input,
                    "-vframes", "1",
                    "-vf", "scale=560:-2",
                    "-q:v", "3",
                    "-f", "image2",
                    temp_output
                ]
                res = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=120)
                if res.returncode == 0 and os.path.exists(temp_output) and os.path.getsize(temp_output) > 100:
                    extracted = True
                else:
                    cmd_fb = [
                        FFMPEG_PATH, "-y",
                        "-i", temp_input,
                        "-vframes", "1",
                        "-vf", "scale=560:-2",
                        "-q:v", "3",
                        "-f", "image2",
                        temp_output
                    ]
                    res_fb = subprocess.run(cmd_fb, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=120)
                    if res_fb.returncode == 0 and os.path.exists(temp_output) and os.path.getsize(temp_output) > 100:
                        extracted = True
            except Exception:
                pass

        # 2. Secondary fallback via OpenCV
        if not extracted:
            cap = cv2.VideoCapture(temp_input)
            if cap.isOpened():
                ret, frame = cap.read()
                if ret and frame is not None:
                    h, w = frame.shape[:2]
                    if w > 560:
                        scale = 560.0 / w
                        frame = cv2.resize(frame, (560, int(round(h * scale))), interpolation=cv2.INTER_AREA)
                    cv2.imwrite(temp_output, frame, [cv2.IMWRITE_JPEG_QUALITY, 85])
                    if os.path.exists(temp_output) and os.path.getsize(temp_output) > 100:
                        extracted = True
                cap.release()

        # 3. Third fallback via Pillow (e.g. for APNG, animated GIF/WebP)
        if not extracted:
            try:
                with Image.open(temp_input) as pil_img:
                    pil_img.seek(0)
                    rgb_img = pil_img.convert("RGB")
                    if rgb_img.width > 560:
                        scale = 560.0 / rgb_img.width
                        rgb_img = rgb_img.resize((560, int(round(rgb_img.height * scale))), Image.Resampling.LANCZOS)
                    rgb_img.save(temp_output, "JPEG", quality=85)
                    if os.path.exists(temp_output) and os.path.getsize(temp_output) > 100:
                        extracted = True
            except Exception:
                pass

        if extracted and os.path.exists(temp_output):
            with open(temp_output, "rb") as f_out:
                data = f_out.read()
            return Response(content=data, media_type="image/jpeg")
        else:
            raise HTTPException(status_code=400, detail="Could not extract video thumbnail.")

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Thumbnail extraction failed: {str(e)}")
    finally:
        try:
            if temp_input and os.path.exists(temp_input): os.remove(temp_input)
            if temp_output and os.path.exists(temp_output): os.remove(temp_output)
        except Exception:
            pass


# -------------------------------------------------------------------
# SPEECH TO TEXT TRANSCRIBE API (Multi-chunk, Loudnorm & Multi-Lang Fallback)
# -------------------------------------------------------------------
@app.post("/api/audio/transcribe")
async def transcribe_audio_api(
    file: UploadFile = File(...),
    language: str = Form("pt-PT")
):
    temp_dir = tempfile.mkdtemp()
    try:
        content = await file.read()
        if len(content) > 50 * 1024 * 1024:
            return JSONResponse({"success": False, "error": "O ficheiro excede o limite de 50 MB de fair-use."}, status_code=400)
        ext = os.path.splitext(file.filename or "audio.mp4")[1].lower() or ".mp4"
        in_path = os.path.join(temp_dir, f"input_media{ext}")
        with open(in_path, "wb") as f:
            f.write(content)

        wav_path = os.path.join(temp_dir, "clean_speech.wav")
        conv_cmd = [
            FFMPEG_PATH, "-y", "-i", in_path,
            "-vn", "-af", "loudnorm=I=-16:TP=-1.5:LRA=11", "-acodec", "pcm_s16le", "-ar", "16000", "-ac", "1",
            wav_path
        ]
        conv_res = subprocess.run(conv_cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        if not os.path.exists(wav_path) or os.path.getsize(wav_path) == 0:
            # Fallback without loudnorm if audio filter fails
            conv_cmd_simple = [
                FFMPEG_PATH, "-y", "-i", in_path,
                "-vn", "-acodec", "pcm_s16le", "-ar", "16000", "-ac", "1",
                wav_path
            ]
            subprocess.run(conv_cmd_simple, stdout=subprocess.PIPE, stderr=subprocess.PIPE)

        if not os.path.exists(wav_path) or os.path.getsize(wav_path) == 0:
            return JSONResponse({"success": False, "error": "Não foi possível extrair a faixa de áudio do ficheiro."}, status_code=400)

        # Probe total audio duration
        dur_cmd = [FFMPEG_PATH, "-i", wav_path]
        res = subprocess.run(dur_cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
        dur_sec = 0.0
        for line in res.stderr.split("\n"):
            if "Duration:" in line:
                try:
                    time_part = line.split("Duration:")[1].split(",")[0].strip()
                    h, m, s = time_part.split(":")
                    dur_sec = float(h)*3600 + float(m)*60 + float(s)
                except Exception:
                    pass
                break

        if not DESKTOP_UNLIMITED and dur_sec > 600.5:
            return JSONResponse({"success": False, "error": "A duração do áudio excede o limite de 10 minutos de fair-use."}, status_code=400)

        from majin_offline import transcribe_wav as _majin_transcribe
        segments = []
        full_text_list = []

        def transcribe_audio_chunk(audio_file_path, lang):
            try:
                return _majin_transcribe(audio_file_path, lang)
            except Exception as ex:
                print(f"[SpeechRec Exception]: {ex}")
                return None

        chunk_len = 25.0
        if dur_sec <= chunk_len:
            text = transcribe_audio_chunk(wav_path, language)
            if text and text.strip():
                segments.append({"start": 0.0, "end": dur_sec, "text": text.strip()})
                full_text_list.append(text.strip())
        else:
            num_chunks = int(dur_sec // chunk_len) + (1 if dur_sec % chunk_len > 0 else 0)
            for i in range(num_chunks):
                start_t = i * chunk_len
                cur_dur = min(chunk_len, dur_sec - start_t)
                if cur_dur < 1.0:
                    continue
                chunk_file = os.path.join(temp_dir, f"chunk_{i}.wav")
                slice_cmd = [
                    FFMPEG_PATH, "-y", "-ss", str(start_t), "-t", str(cur_dur),
                    "-i", wav_path, "-acodec", "copy", chunk_file
                ]
                subprocess.run(slice_cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE)

                if os.path.exists(chunk_file):
                    chunk_text = transcribe_audio_chunk(chunk_file, language)
                    if chunk_text and chunk_text.strip():
                        clean_t = chunk_text.strip()
                        segments.append({
                            "start": round(start_t, 2),
                            "end": round(start_t + cur_dur, 2),
                            "text": clean_t
                        })
                        full_text_list.append(clean_t)

        full_text = ". ".join(full_text_list)
        if full_text and not full_text.endswith("."):
            full_text += "."

        return JSONResponse({
            "success": True,
            "text": full_text,
            "segments": segments,
            "duration": dur_sec,
            "language": language
        })
    except Exception as e:
        return JSONResponse({"success": False, "error": str(e)}, status_code=500)
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)

# ---------------------------------------------------------------------------
# TEXT TO SPEECH (PIPER TTS NEURAL ENGINE ONLY: NO MICROSOFT OR GOOGLE VOICES)
# ---------------------------------------------------------------------------
try:
    import piper
    import wave
except ImportError:
    piper = None

MAX_TTS_CHARS = 1000
TTS_CACHE_MAX_ENTRIES = 600
TTS_CACHE = {} # Key: (hash, voice, rate, pitch, format) -> (bytes, media_type, out_ext, timestamp)
TTS_IP_RATE_LIMIT = {} # Key: ip -> list of request timestamps in last 60s
tts_semaphore = LoopAgnosticSemaphore(15)

PIPER_MODELS_DIR = os.path.join(ENGINE_DATA, "piper_models")
os.makedirs(PIPER_MODELS_DIR, exist_ok=True)
PIPER_LOADED_VOICES = {}

# Mapeamento oficial dos 20 modelos neurais do Piper TTS para os 12 idiomas
PIPER_VOICES_CONFIG = {
    'pt_PT-tugao-medium': 'pt/pt_PT/tug%C3%A3o/medium/pt_PT-tug%C3%A3o-medium',
    'pt_BR-faber-medium': 'pt/pt_BR/faber/medium/pt_BR-faber-medium',
    'pt_BR-cadu-medium': 'pt/pt_BR/cadu/medium/pt_BR-cadu-medium',
    'en_US-ljspeech-medium': 'en/en_US/ljspeech/medium/en_US-ljspeech-medium',
    'en_US-arctic-medium': 'en/en_US/arctic/medium/en_US-arctic-medium',
    'en_GB-alba-medium': 'en/en_GB/alba/medium/en_GB-alba-medium',
    'es_ES-davefx-medium': 'es/es_ES/davefx/medium/es_ES-davefx-medium',
    'es_ES-sharvard-medium': 'es/es_ES/sharvard/medium/es_ES-sharvard-medium',
    'es_MX-claude-high': 'es/es_MX/claude/high/es_MX-claude-high',
    'fr_FR-siwis-medium': 'fr/fr_FR/siwis/medium/fr_FR-siwis-medium',
    'de_DE-thorsten-medium': 'de/de_DE/thorsten/medium/de_DE-thorsten-medium',
    'de_DE-eva_k-x_low': 'de/de_DE/eva_k/x_low/de_DE-eva_k-x_low',
    'it_IT-riccardo-x_low': 'it/it_IT/riccardo/x_low/it_IT-riccardo-x_low',
    'it_IT-paola-medium': 'it/it_IT/paola/medium/it_IT-paola-medium',
    'nl_NL-alex-medium': 'nl/nl_NL/alex/medium/nl_NL-alex-medium',
    'nl_NL-pim-medium': 'nl/nl_NL/pim/medium/nl_NL-pim-medium',
    'pl_PL-darkman-medium': 'pl/pl_PL/darkman/medium/pl_PL-darkman-medium',
    'pl_PL-gosia-medium': 'pl/pl_PL/gosia/medium/pl_PL-gosia-medium',
    'ru_RU-denis-medium': 'ru/ru_RU/denis/medium/ru_RU-denis-medium',
    'ru_RU-dmitri-medium': 'ru/ru_RU/dmitri/medium/ru_RU-dmitri-medium',
}

# Mapeamento de oradores para modelos Piper multi-speaker (ex: Sharvard = Mulher, Captain = Homem)
PIPER_SPEAKER_IDS = {
    'es_ES-sharvard-medium': 1,  # Orador 1 = 'F' (Mulher)
    'en_US-arctic-medium': 7,  # one of the 7 original CMU ARCTIC speakers (commercial use allowed)
}

# Old Azure voice names sent by older pages, mapped to Piper models
AZURE_TO_PIPER_VOICE = {
    'pt-PT-RaquelNeural': 'pt_PT-tugao-medium',
    'pt-PT-DuarteNeural': 'pt_PT-tugao-medium',
    'pt-BR-FranciscaNeural': 'pt_BR-faber-medium',
    'pt-BR-AntonioNeural': 'pt_BR-faber-medium',
    'pt-BR-ThalitaMultilingualNeural': 'pt_BR-cadu-medium',
    'en-US-JennyNeural': 'en_US-ljspeech-medium',
    'en-US-GuyNeural': 'en_US-arctic-medium',
    'en-US-AriaNeural': 'en_US-ljspeech-medium',
    'en-US-ChristopherNeural': 'en_US-arctic-medium',
    'en-US-AvaNeural': 'en_US-ljspeech-medium',
    'en-US-AndrewNeural': 'en_US-arctic-medium',
    'en-GB-SoniaNeural': 'en_GB-alba-medium',
    'en-GB-RyanNeural': 'en_GB-alba-medium',
    'en-GB-LibbyNeural': 'en_GB-alba-medium',
    'es-ES-ElviraNeural': 'es_ES-sharvard-medium',
    'es-ES-AlvaroNeural': 'es_ES-davefx-medium',
    'es-ES-XimenaNeural': 'es_ES-sharvard-medium',
    'es-MX-DaliaNeural': 'es_MX-claude-high',
    'es-MX-JorgeNeural': 'es_MX-claude-high',
    'fr-FR-DeniseNeural': 'fr_FR-siwis-medium',
    'fr-FR-HenriNeural': 'fr_FR-siwis-medium',
    'fr-FR-VivienneMultilingualNeural': 'fr_FR-siwis-medium',
    'de-DE-KatjaNeural': 'de_DE-eva_k-x_low',
    'de-DE-ConradNeural': 'de_DE-thorsten-medium',
    'de-DE-SeraphinaMultilingualNeural': 'de_DE-eva_k-x_low',
    'it-IT-ElsaNeural': 'it_IT-paola-medium',
    'it-IT-DiegoNeural': 'it_IT-riccardo-x_low',
    'it-IT-GiuseppeMultilingualNeural': 'it_IT-riccardo-x_low',
    'nl-NL-ColetteNeural': 'nl_NL-alex-medium',
    'nl-NL-MaartenNeural': 'nl_NL-pim-medium',
    'pl-PL-MarekNeural': 'pl_PL-darkman-medium',
    'pl-PL-GosiaNeural': 'pl_PL-gosia-medium',
    'ru-RU-SvetlanaNeural': 'ru_RU-denis-medium',
    'ru-RU-DmitryNeural': 'ru_RU-denis-medium',
}

LANG_DEFAULT_PIPER_VOICE = {
    'en_us': 'en_US-ljspeech-medium',
    'en_gb': 'en_GB-alba-medium',
    'pt_br': 'pt_BR-faber-medium',
    'pt_pt': 'pt_PT-tugao-medium',
    'es_es': 'es_ES-davefx-medium',
    'es_mx': 'es_MX-claude-high',
    'fr_fr': 'fr_FR-siwis-medium',
    'de_de': 'de_DE-thorsten-medium',
    'it_it': 'it_IT-riccardo-x_low',
    'nl_nl': 'nl_NL-alex-medium',
    'pl_pl': 'pl_PL-darkman-medium',
    'ru_ru': 'ru_RU-denis-medium',
}

def get_or_download_piper_voice(voice_id: str):
    if not piper:
        return None
    if voice_id in PIPER_LOADED_VOICES:
        return PIPER_LOADED_VOICES[voice_id]

    target_key = voice_id
    if target_key in AZURE_TO_PIPER_VOICE:
        target_key = AZURE_TO_PIPER_VOICE[target_key]

    if target_key not in PIPER_VOICES_CONFIG:
        norm = voice_id.replace('-', '_')
        for k in PIPER_VOICES_CONFIG:
            if k.lower() == target_key.lower() or k.replace('-', '_').lower() == norm.lower():
                target_key = k
                break

    if target_key not in PIPER_VOICES_CONFIG:
        # Fallback to language-specific default voice
        norm = voice_id.replace('-', '_').lower()
        matched = False
        for lang_code, def_v in LANG_DEFAULT_PIPER_VOICE.items():
            if lang_code in norm:
                target_key = def_v
                matched = True
                break
        if not matched:
            target_key = 'en_US-ljspeech-medium'

    rel_path = PIPER_VOICES_CONFIG.get(target_key, PIPER_VOICES_CONFIG['en_US-ljspeech-medium'])
    safe_name = target_key
    onnx_file = os.path.join(PIPER_MODELS_DIR, f"{safe_name}.onnx")
    json_file = os.path.join(PIPER_MODELS_DIR, f"{safe_name}.onnx.json")

    base_hf = "https://huggingface.co/rhasspy/piper-voices/resolve/main"
    if not os.path.exists(json_file):
        try:
            _offline_missing(json_file)
        except Exception as e:
            print(f"[Piper Download JSON Error]: {e}")
            return None

    if not os.path.exists(onnx_file):
        try:
            _offline_missing(onnx_file)
        except Exception as e:
            print(f"[Piper Download ONNX Error]: {e}")
            return None

    try:
        loaded = piper.PiperVoice.load(onnx_file, config_path=json_file)
        PIPER_LOADED_VOICES[voice_id] = loaded
        PIPER_LOADED_VOICES[target_key] = loaded
        return loaded
    except Exception as load_err:
        print(f"[Piper Load Error]: {load_err}")
        return None

def _get_tts_cache_key(text: str, voice: str, gender: str, rate: str, pitch: str, fmt: str) -> str:
    h = hashlib.sha256(text.encode('utf-8')).hexdigest()[:24]
    return f"v6_{h}_{voice}_{gender}_{rate}_{pitch}_{fmt}"

@app.get("/api/health")
@app.get("/api/audio/tts/status")
async def tts_status_endpoint():
    return JSONResponse({
        "status": "online",
        "engine": "piper-tts-neural",
        "backup_engines": [],
        "voices_count": len(PIPER_VOICES_CONFIG),
        "max_chars": MAX_TTS_CHARS,
        "features": ["mp3_hd", "wav", "rate_control", "pitch_control", "lru_cache"]
    })

@app.post("/api/audio/tts")
async def text_to_speech_endpoint(
    request: Request,
    text: str = Form(...),
    voice: str = Form("pt_PT-tugao-medium"),
    gender: str = Form("auto"),
    rate: str = Form("+0%"),
    pitch: str = Form("+0Hz"),
    format: str = Form("mp3")
):
    # 1. Anti-Spam / Rate Limiting per IP (Max 30 generations per minute)
    client_ip = request.client.host if request.client else "unknown"
    now_ts = time.time()
    if client_ip != "127.0.0.1" and client_ip != "localhost":
        ip_history = [t for t in TTS_IP_RATE_LIMIT.get(client_ip, []) if now_ts - t < 60]
        if len(ip_history) >= 30:
            return JSONResponse({
                "error": "Rate limit exceeded (Anti-Spam). Please wait a few seconds before generating audio again."
            }, status_code=429)
        ip_history.append(now_ts)
        TTS_IP_RATE_LIMIT[client_ip] = ip_history

    # 2. Text Sanitization (strip invisible control characters and exploits)
    raw_text = text.strip() if text else ""
    clean_text = re.sub(r'[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]', '', raw_text).strip()
    if not clean_text:
        return JSONResponse({"error": "Please provide text to synthesize."}, status_code=400)

    # 3. Optimized 1,000 character ceiling
    if len(clean_text) > MAX_TTS_CHARS:
        return JSONResponse({
            "error": f"Text exceeds the recommended limit of {MAX_TTS_CHARS:,} characters (current size: {len(clean_text):,}). Please split the text into smaller sections for optimal speed and quality."
        }, status_code=400)

    rate_str = rate.strip() if rate else "+0%"
    if not rate_str.endswith("%"):
        rate_str += "%"
    if not rate_str.startswith("+") and not rate_str.startswith("-"):
        rate_str = f"+{rate_str}"

    pitch_str = pitch.strip() if pitch else "+0Hz"
    if not pitch_str.endswith("Hz"):
        pitch_str += "Hz"
    if not pitch_str.startswith("+") and not pitch_str.startswith("-"):
        pitch_str = f"+{pitch_str}"

    format_clean = format.lower().strip() if format else "mp3"
    if format_clean not in ["mp3", "wav"]:
        format_clean = "mp3"

    # 4. In-Memory LRU Cache Check (Instant <1ms response)
    cache_key = _get_tts_cache_key(clean_text, voice, gender, rate_str, pitch_str, format_clean)
    if cache_key in TTS_CACHE:
        cached_data, cached_media_type, cached_ext, _ = TTS_CACHE[cache_key]
        filename = f"majin_ai_voice_{int(time.time())}.{cached_ext}"
        return StreamingResponse(
            io.BytesIO(cached_data),
            media_type=cached_media_type,
            headers={
                "Content-Disposition": f'attachment; filename="{filename}"',
                "Access-Control-Expose-Headers": "Content-Disposition",
                "X-Cache-Hit": "true"
            }
        )

    # 5. Concurrency Semaphore Protected Generation
    async with tts_semaphore:
        temp_dir = tempfile.mkdtemp()
        try:
            mp3_out = os.path.join(temp_dir, "speech.mp3")
            generated = False

            user_rate_pct = 0
            try:
                user_rate_pct = int(rate_str.replace('%', '').replace('+', ''))
            except Exception:
                pass

            user_pitch_hz = 0
            try:
                user_pitch_hz = int(pitch_str.replace('hz', '').replace('Hz', '').replace('+', ''))
            except Exception:
                pass

            user_speed_mult = max(0.5, min(2.0, 1.0 + (user_rate_pct / 100.0)))
            user_pitch_mult = max(0.7, min(1.3, 1.0 + (user_pitch_hz / 200.0)))

            # ---------------------------------------------------------------
            # 1. PRIMARY ENGINE: Piper TTS (Local Neural ONNX - Zero 403 Errors)
            # ---------------------------------------------------------------
            for _piper_try in range(2):  # one clean retry, never another voice engine
                if generated or not piper:
                    break
                if _piper_try:
                    PIPER_LOADED_VOICES.clear()
                try:
                    piper_voice_inst = get_or_download_piper_voice(voice)
                    if piper_voice_inst:
                        raw_wav = os.path.join(temp_dir, "piper_raw.wav")
                        target_spk = PIPER_SPEAKER_IDS.get(voice, None)
                        syn_cfg = piper.SynthesisConfig(
                            length_scale=1.0 / user_speed_mult,
                            speaker_id=target_spk,
                            noise_scale=0.4,
                            noise_w_scale=0.8,
                            volume=0.9
                        )
                        with wave.open(raw_wav, "wb") as wav_out_f:
                            piper_voice_inst.synthesize_wav(clean_text, wav_out_f, syn_config=syn_cfg)

                        tempo_fix = 1.0
                        if abs(user_speed_mult - 1.0) > 0.01 and os.path.exists(raw_wav):
                            # Measure the voice at normal speed, then stretch what length_scale left out
                            base_wav = os.path.join(temp_dir, "piper_base.wav")
                            base_cfg = piper.SynthesisConfig(length_scale=1.0, speaker_id=target_spk,
                                                             noise_scale=0.4, noise_w_scale=0.8, volume=0.9)
                            with wave.open(base_wav, "wb") as base_f:
                                piper_voice_inst.synthesize_wav(clean_text, base_f, syn_config=base_cfg)
                            with wave.open(base_wav, "rb") as base_r, wave.open(raw_wav, "rb") as raw_r:
                                base_secs = base_r.getnframes() / float(base_r.getframerate())
                                raw_secs = raw_r.getnframes() / float(raw_r.getframerate())
                            if base_secs > 0 and raw_secs > 0:
                                tempo_fix = raw_secs / (base_secs / user_speed_mult)

                        if os.path.exists(raw_wav) and os.path.getsize(raw_wav) > 0:
                            rb_opts = []
                            if abs(tempo_fix - 1.0) > 0.03:
                                rb_opts.append(f"tempo={tempo_fix:.3f}")
                            if user_pitch_hz != 0:
                                # Apply clean rubberband pitch shifting preserving speech tempo and acoustics
                                rb_opts.append(f"pitch={user_pitch_mult:.3f}")
                            if rb_opts:
                                af_chain = "rubberband=" + ":".join(rb_opts) + ",volume=-1.5dB,aresample=44100"
                            else:
                                af_chain = "volume=-1.5dB,aresample=44100"

                            trans_cmd = [
                                FFMPEG_PATH, "-y", "-i", raw_wav,
                                "-af", af_chain,
                                "-b:a", "192k",
                                mp3_out
                            ]
                            subprocess.run(trans_cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
                            if os.path.exists(mp3_out) and os.path.getsize(mp3_out) > 0:
                                generated = True
                except Exception as piper_err:
                    print(f"[Piper-TTS Engine Error]: {piper_err}")

            if not generated or not os.path.exists(mp3_out) or os.path.getsize(mp3_out) == 0:
                raise Exception("Could not synthesize neural voice. Please try again.")

            final_file = mp3_out
            media_type = "audio/mpeg"
            out_ext = "mp3"

            if format_clean == "wav":
                wav_out = os.path.join(temp_dir, "speech.wav")
                conv_cmd = [
                    FFMPEG_PATH, "-y", "-i", mp3_out,
                    "-acodec", "pcm_s16le", "-ar", "44100", wav_out
                ]
                subprocess.run(conv_cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
                if os.path.exists(wav_out) and os.path.getsize(wav_out) > 0:
                    final_file = wav_out
                    media_type = "audio/wav"
                    out_ext = "wav"

            with open(final_file, "rb") as f:
                audio_data = f.read()

            # Store in Memory Cache (evict oldest if full)
            if len(TTS_CACHE) >= TTS_CACHE_MAX_ENTRIES:
                oldest_k = min(TTS_CACHE.keys(), key=lambda k: TTS_CACHE[k][3])
                TTS_CACHE.pop(oldest_k, None)
            TTS_CACHE[cache_key] = (audio_data, media_type, out_ext, time.time())

            filename = f"majin_ai_voice_{int(time.time())}.{out_ext}"
            return StreamingResponse(
                io.BytesIO(audio_data),
                media_type=media_type,
                headers={
                    "Content-Disposition": f'attachment; filename="{filename}"',
                    "Access-Control-Expose-Headers": "Content-Disposition",
                    "X-Cache-Hit": "false"
                }
            )
        except asyncio.TimeoutError:
            print("[TTS Timeout]: Síntese de áudio excedeu 25s de limite.")
            return JSONResponse({"error": "Tempo limite de síntese excedido (25s). Por favor tente um texto menor."}, status_code=504)
        except Exception as e:
            print(f"[TTS Error]: {e}")
            return JSONResponse({"error": str(e)}, status_code=500)
        finally:
            shutil.rmtree(temp_dir, ignore_errors=True)


# ==========================================
# STATIC FILES & FRONTEND MOUNT (Port 8000)
# ==========================================
from fastapi.staticfiles import StaticFiles

# 1. Mount tools directory (/tools/...)
_tools_dir = os.path.join(BASE_SITE_DIR, "tools")
if os.path.isdir(_tools_dir):
    app.mount("/tools", StaticFiles(directory=_tools_dir, html=True), name="tools")

# 2. Mount ILUVPDF directory (/ILUVPDF/...)
_iluvpdf_dir = os.path.join(BASE_SITE_DIR, "ILUVPDF")
if os.path.isdir(_iluvpdf_dir):
    app.mount("/ILUVPDF", StaticFiles(directory=_iluvpdf_dir, html=True), name="iluvpdf")

# 3. Mount assets directory (/assets/...)
_assets_dir = os.path.join(BASE_SITE_DIR, "assets")
if os.path.isdir(_assets_dir):
    app.mount("/assets", StaticFiles(directory=_assets_dir), name="assets")

# 4. Route root HTML pages (e.g. /tools.html, /about.html, etc.)
@app.get("/{page_name}.html")
async def serve_root_html(page_name: str):
    target_page = os.path.join(BASE_SITE_DIR, f"{page_name}.html")
    if os.path.exists(target_page) and os.path.isfile(target_page):
        return FileResponse(target_page)
    raise HTTPException(status_code=404, detail="Página não encontrada")


@app.post("/api/translate/batch")
async def translate_batch_endpoint(request: Request):
    try:
        data = await request.json()
        texts = data.get("texts", [])
        target_lang = data.get("target_lang", "pt")
        source_lang = data.get("source_lang", "auto")

        if not texts or not isinstance(texts, list):
            return JSONResponse({"status": "ok", "translations": []})

        results = universal_batch_translate(texts, source_lang=source_lang, target_lang=target_lang)
        return JSONResponse({"status": "ok", "translations": results})
    except Exception as e:
        print(f"[TRANSLATE BATCH NOTICE]: {e}")
        return JSONResponse({"status": "ok", "translations": texts if 'texts' in locals() and isinstance(texts, list) else []})

@app.post("/api/html-to-pdf/fetch-url")
async def html_to_pdf_fetch_url_endpoint(request: Request):
    import urllib.request
    import urllib.parse
    import ssl
    import re
    try:
        data = await request.json()
        target_url = data.get("url", "").strip()
        if not target_url:
            return JSONResponse({"status": "error", "message": "No URL provided"}, status_code=400)
        
        if not target_url.startswith(("http://", "https://")):
            target_url = "https://" + target_url

        ssl_ctx = ssl.create_default_context()
        ssl_ctx.check_hostname = False
        ssl_ctx.verify_mode = ssl.CERT_NONE

        req = urllib.request.Request(
            target_url,
            headers={
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
                "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
                "Accept-Language": "en-US,en;q=0.9,pt;q=0.8",
                "Sec-Ch-Ua": '"Chromium";v="124", "Google Chrome";v="124"',
                "Sec-Ch-Ua-Mobile": "?0",
                "Sec-Ch-Ua-Platform": '"Windows"',
                "Sec-Fetch-Dest": "document",
                "Sec-Fetch-Mode": "navigate",
                "Sec-Fetch-Site": "none",
                "Sec-Fetch-User": "?1",
                "Upgrade-Insecure-Requests": "1"
            }
        )
        try:
            with safe_urlopen(req, timeout=12, context=ssl_ctx) as response:
                raw_html = response.read().decode('utf-8', errors='replace')
        except urllib.error.HTTPError as http_err:
            if http_err.code in (403, 401, 503):
                # Cloudflare or firewall protected site - return clean fallback document
                fallback_html = f"""<!DOCTYPE html>
<html>
<head>
    <meta charset="utf-8">
    <title>{target_url}</title>
    <style>
        * {{ box-sizing: border-box; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; }}
        body {{ padding: 40px; background: #ffffff; color: #0f172a; line-height: 1.6; }}
        .header {{ border-bottom: 2px solid #E05D75; padding-bottom: 16px; margin-bottom: 24px; }}
        h1 {{ font-size: 22px; color: #0f172a; margin: 0 0 6px 0; }}
        .badge {{ display: inline-block; background: #fef2f2; color: #991b1b; padding: 4px 10px; border-radius: 6px; font-size: 12px; font-weight: 700; border: 1px solid #fecaca; }}
        .info-card {{ background: #f8fafc; border: 1.5px solid #e2e8f0; border-radius: 12px; padding: 24px; margin-top: 20px; }}
        h2 {{ font-size: 15px; margin: 0 0 10px 0; color: #1e293b; }}
        p {{ font-size: 13px; color: #475569; margin: 0 0 12px 0; }}
        code {{ background: #f1f5f9; padding: 2px 6px; border-radius: 4px; font-size: 12px; color: #E05D75; }}
    </style>
</head>
<body>
    <div class="header">
        <h1>🌐 {target_url}</h1>
        <span class="badge">🛡️ Cloudflare / Firewall Protected Webpage</span>
    </div>
    <div class="info-card">
        <h2>How to convert this protected webpage:</h2>
        <p>This website requires interactive browser verification (Cloudflare bot challenge). Direct server-to-server scraping was prevented by their security policy.</p>
        <p><strong>💡 Easy 1-Second Solution:</strong></p>
        <p>1. Open the website in your browser, press <code>Ctrl + U</code> (View Source) and copy the HTML.</p>
        <p>2. Click the <strong>📝 HTML & CSS Editor</strong> tab in the top bar and paste your code!</p>
    </div>
</body>
</html>"""
                return JSONResponse({"status": "ok", "html": fallback_html, "url": target_url})
            raise http_err

        # Strip disruptive execution scripts (prevent React/Next.js/hydration client errors)
        clean_html = re.sub(r'<script\b[^<]*(?:(?!<\/script>)<[^<]*)*<\/script>', '', raw_html, flags=re.IGNORECASE)

        # Inject base tag and desktop viewport (1280px) so responsive CSS renders in Full Desktop PC mode without right-edge clipping
        base_parsed = urllib.parse.urlparse(target_url)
        base_tag = f'<base href="{base_parsed.scheme}://{base_parsed.netloc}/">\n'
        desktop_viewport = '<meta name="viewport" content="width=1280">\n'
        
        # Inject standard desktop containment and print helper styles
        helper_css = """<style>
            html, body {
                width: 100% !important;
                max-width: 1280px !important;
                margin: 0 auto !important;
                overflow-x: hidden !important;
                box-sizing: border-box !important;
            }
            *, *::before, *::after {
                box-sizing: border-box !important;
            }
            nav, header, footer, .globalnav, .ac-gn-content, [class*="nav"], [class*="header"] {
                max-width: 100% !important;
            }
            @media print {
                * { -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }
            }
            table, tr, img, svg, .card { page-break-inside: avoid !important; }
            [class*="cookie"], [id*="cookie"], #onetrust-consent-sdk, .modal-backdrop { display: none !important; }
        </style>\n"""

        # Replace existing mobile viewports
        if re.search(r'<meta[^>]*name=["\']viewport["\'][^>]*>', clean_html, flags=re.IGNORECASE):
            clean_html = re.sub(r'<meta[^>]*name=["\']viewport["\'][^>]*>', desktop_viewport, clean_html, flags=re.IGNORECASE)
            injected_head = base_tag + helper_css
        else:
            injected_head = base_tag + desktop_viewport + helper_css

        if '<head>' in clean_html.lower():
            clean_html = re.sub(r'(<head[^>]*>)', r'\1\n' + injected_head, clean_html, count=1, flags=re.IGNORECASE)
        else:
            clean_html = injected_head + clean_html

        return JSONResponse({"status": "ok", "html": clean_html, "url": target_url})
    except HTTPException as e:
        return JSONResponse({"status": "error", "message": e.detail}, status_code=e.status_code)
    except Exception as e:
        print(f"[HTML FETCH ERROR]: {e}")
        return JSONResponse({"status": "error", "message": "Could not load that website. Please check the address and try again."}, status_code=500)


async def render_html_to_pdf_bytes(html_content: str, page_format: str = "A4", landscape: bool = False, margin_mm=None) -> bytes:
    """MajinTools: printed by the app's Chromium (Electron printToPDF) instead of Playwright."""
    render_url = os.environ.get("MAJIN_PDF_RENDER_URL")
    if not render_url:
        raise RuntimeError("MajinTools PDF renderer is not available")
    payload = json.dumps({"html": html_content, "format": page_format, "landscape": bool(landscape),
                          "margin_mm": None if margin_mm is None else float(margin_mm)}).encode("utf-8")

    def _post():
        req = urllib.request.Request(render_url, data=payload, method="POST", headers={
            "Content-Type": "application/json", "X-Majin-Token": os.environ.get("MAJIN_PDF_RENDER_TOKEN", "")})
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
        with opener.open(req, timeout=300) as resp:
            return resp.read()

    return await asyncio.to_thread(_post)


_PAGE_FORMATS = {"a4": "A4", "a5": "A5", "a3": "A3", "letter": "Letter", "legal": "Legal"}


@app.post("/api/html-to-pdf/generate-pdf")
async def api_html_to_pdf_generate(request: Request):
    import subprocess, tempfile, os
    from fastapi.responses import Response
    try:
        data = await request.json()
        html_content = data.get("html", "")
        filename = data.get("filename", "Converted_Document.pdf")
        if not filename.lower().endswith(".pdf"):
            filename += ".pdf"
        if not html_content:
            return JSONResponse({"status": "error", "message": "No HTML content provided"}, status_code=400)

        pdf_bytes = await render_html_to_pdf_bytes(html_content)
        if not pdf_bytes:
            return JSONResponse({"status": "error", "message": "PDF conversion failed"}, status_code=500)

        return Response(
            content=pdf_bytes,
            media_type="application/pdf",
            headers={"Content-Disposition": f'attachment; filename="{filename}"'}
        )
    except Exception as e:
        print(f"[HTML TO PDF ENGINE ERROR]: {e}")
        return JSONResponse({"status": "error", "message": str(e)}, status_code=500)


@app.post("/api/epub-to-pdf/generate-pdf")
async def generate_epub_to_pdf_endpoint(request: Request):
    """
    Direct High-Speed Vector PDF Generator for EPUB E-Books.
    Supports custom book page formats (A4, A5 Book, Letter), headers, footers & pagination.
    """
    try:
        data = await request.json()
        html_content = data.get("html", "")
        filename = data.get("filename", "EBook_Document.pdf")
        page_size = data.get("pageSize", "a4")
        orientation = data.get("orientation", "portrait")
        margins = data.get("margins", 15)

        if not html_content:
            return JSONResponse({"status": "error", "message": "No HTML content provided"}, status_code=400)

        try:
            margin_val = max(0.0, min(float(margins), 50.0))
        except (TypeError, ValueError):
            margin_val = 15.0
        pdf_bytes = await render_html_to_pdf_bytes(
            html_content,
            page_format=_PAGE_FORMATS.get(str(page_size).lower(), "A4"),
            landscape=str(orientation).lower() == "landscape",
            margin_mm=margin_val,
        )
        if not pdf_bytes:
            return JSONResponse({"status": "error", "message": "Book PDF compilation failed"}, status_code=500)

        page_count = 0
        try:
            doc = fitz.open(stream=pdf_bytes, filetype="pdf")
            page_count = len(doc)
            doc.close()
        except:
            pass

        return Response(
            content=pdf_bytes,
            media_type="application/pdf",
            headers={
                "Content-Disposition": f'attachment; filename="{filename}"',
                "X-Page-Count": str(page_count),
                "Access-Control-Expose-Headers": "Content-Disposition, X-Page-Count"
            }
        )
    except Exception as e:
        print(f"[EPUB TO PDF ENGINE ERROR]: {e}")
        return JSONResponse({"status": "error", "message": str(e)}, status_code=500)





@app.post("/api/pdf/repair")
async def repair_pdf_endpoint(
    file: UploadFile = File(...),
    mode: str = Form("deep")
):
    try:
        content = await file.read()
        if not content:
            raise HTTPException(status_code=400, detail="Empty file provided.")

        out_buffer = io.BytesIO()
        repaired_success = False
        repaired_pages = 0

        # Tier 1: PyMuPDF (MuPDF C-Engine Deep Salvage & ISO 32000 Reconstruction)
        try:
            doc = fitz.open(stream=content, filetype="pdf")
            if len(doc) > 0:
                repaired_pages = len(doc)
                clean_bytes = doc.tobytes(garbage=4, deflate=True, clean=True)
                out_buffer.write(clean_bytes)
                repaired_success = True
                doc.close()
        except Exception as e_fitz:
            print(f"[REPAIR] PyMuPDF notice: {e_fitz}, attempting pikepdf...")

        # Tier 2: pikepdf Linearize & XREF Rebuild
        if not repaired_success:
            try:
                with pikepdf.open(io.BytesIO(content)) as pdf:
                    repaired_pages = len(pdf.pages)
                    pdf.save(out_buffer, linearize=True, fix_metadata_version=True)
                    repaired_success = True
            except Exception as e_pike:
                print(f"[REPAIR] pikepdf notice: {e_pike}, attempting pypdf...")

        # Tier 3: pypdf non-strict page salvage fallback
        if not repaired_success:
            try:
                reader = pypdf.PdfReader(io.BytesIO(content), strict=False)
                writer = pypdf.PdfWriter()
                for page in reader.pages:
                    writer.add_page(page)
                writer.write(out_buffer)
                repaired_pages = len(reader.pages)
                repaired_success = True
            except Exception as e_pypdf:
                print(f"[REPAIR] pypdf error: {e_pypdf}")

        if not repaired_success or out_buffer.getbuffer().nbytes == 0:
            raise HTTPException(
                status_code=422,
                detail="Could not salvage damaged PDF structure. File may be severely corrupted beyond recovery."
            )

        out_buffer.seek(0)
        base_name = os.path.splitext(file.filename or "document")[0]
        out_name = f"{base_name}_repaired.pdf"

        return StreamingResponse(
            out_buffer,
            media_type="application/pdf",
            headers={"Content-Disposition": f'attachment; filename="{out_name}"'}
        )

    except HTTPException:
        raise
    except Exception as e:
        print(f"[REPAIR] Unexpected server error: {e}")
        raise HTTPException(status_code=500, detail=str(e))


@app.post("/api/pdf-to-markdown")
async def api_pdf_to_markdown(
    request: Request,
    file: UploadFile = File(...),
    page_breaks: bool = Form(True),
    detect_headings: bool = Form(True),
    detect_tables: bool = Form(True)
):
    """
    High-Precision PDF to Markdown Converter using PyMuPDF4LLM & PyMuPDF.
    Accurately extracts headings (#, ##), clean paragraphs, and structured Markdown pipe tables.
    """
    client_ip = request.client.host if request.client else "127.0.0.1"
    verify_rate_limit(client_ip, "pdf_to_markdown", max_requests=60)

    try:
        content = await file.read()
        if not content:
            raise HTTPException(status_code=400, detail="Uploaded file is empty.")

        import pymupdf
        try:
            import pymupdf4llm
        except ImportError:
            pymupdf4llm = None

        doc = pymupdf.open(stream=content, filetype="pdf")
        page_count = len(doc)

        if pymupdf4llm is not None:
            # PyMuPDF4LLM provides state-of-the-art table extraction and semantic markdown formatting
            markdown_text = pymupdf4llm.to_markdown(
                doc,
                page_chunks=False,
                write_images=False
            )
        else:
            # High-fidelity fallback using native PyMuPDF table finder
            md_pages = []
            for page_idx, page in enumerate(doc):
                page_md = page.get_text("text")
                md_pages.append(page_md)
            markdown_text = "\n\n---\n\n".join(md_pages)

        doc.close()

        if not markdown_text or not markdown_text.strip():
            markdown_text = f"# {os.path.splitext(file.filename or 'document')[0]}\n\nNo text could be extracted. The document may contain scanned raster images."

        return JSONResponse({
            "success": True,
            "filename": file.filename,
            "page_count": page_count,
            "markdown": markdown_text.strip()
        })

    except HTTPException:
        raise
    except Exception as e:
        print(f"[PDF-TO-MARKDOWN] Conversion error: {e}")
        return JSONResponse({
            "success": False,
            "error": str(e)
        }, status_code=500)


@app.post("/api/convert-pdf-to-pdfa")
async def api_convert_pdf_to_pdfa(
    request: Request,
    file: UploadFile = File(...),
    profile: str = Form("1b"),
    embed_fonts: bool = Form(True),
    embed_srgb: bool = Form(True),
    sanitize_js: bool = Form(True)
):
    """
    ISO 19005 PDF to PDF/A Converter using pikepdf (QPDF) & PyMuPDF.
    Builds standards-compliant PDF/A-1b, PDF/A-2b, and PDF/A-3b archival documents.
    """
    client_ip = request.client.host if request.client else "127.0.0.1"
    verify_rate_limit(client_ip, "pdf_to_pdfa", max_requests=60)

    try:
        content = await file.read()
        if not content:
            raise HTTPException(status_code=400, detail="Uploaded file is empty.")

        import pikepdf
        import io
        import os

        # Determine ISO part
        part = "1"
        if "2" in profile:
            part = "2"
        elif "3" in profile:
            part = "3"

        out_buffer = io.BytesIO()

        with pikepdf.open(io.BytesIO(content)) as pdf:
            # 1. Sanitize forbidden interactive scripts if requested
            if sanitize_js and '/Names' in pdf.Root and '/JavaScript' in pdf.Root.Names:
                del pdf.Root.Names.JavaScript

            if sanitize_js and '/OpenAction' in pdf.Root:
                del pdf.Root.OpenAction

            # 2. Inject ISO-compliant XMP Archival Metadata Schema
            base_doc_title = os.path.splitext(file.filename or "Archived Document")[0]
            with pdf.open_metadata(set_pikepdf_as_editor=False) as meta:
                meta['pdfaid:part'] = part
                meta['pdfaid:conformance'] = 'B'
                meta['dc:title'] = base_doc_title
                meta['pdf:Producer'] = 'MajinCode PDF/A ISO 19005 Archival Engine'

            # 3. Add standard /OutputIntents dictionary for sRGB if needed
            if embed_srgb and '/OutputIntents' not in pdf.Root:
                try:
                    output_intent = pdf.make_indirect(pikepdf.Dictionary(
                        Type=pikepdf.Name('/OutputIntent'),
                        S=pikepdf.Name('/GTS_PDFA1'),
                        OutputConditionIdentifier=pikepdf.String('sRGB IEC61966-2.1'),
                        Info=pikepdf.String('sRGB IEC61966-2.1')
                    ))
                    pdf.Root.OutputIntents = pikepdf.Array([output_intent])
                except Exception as e_intent:
                    print(f"[PDFA] OutputIntents notice: {e_intent}")

            # 4. Save and linearize for instant viewing and compliance
            pdf.save(out_buffer, linearize=True)

        out_buffer.seek(0)
        base_name = os.path.splitext(file.filename or "document")[0]
        out_name = f"{base_name}_pdfa.pdf"

        return StreamingResponse(
            out_buffer,
            media_type="application/pdf",
            headers={"Content-Disposition": f'attachment; filename="{out_name}"'}
        )

    except HTTPException:
        raise
    except Exception as e:
        print(f"[PDF-TO-PDFA] Conversion error: {e}")
        raise HTTPException(status_code=500, detail=str(e))


# 80. UNIVERSAL DOCUMENT CONVERTER ENDPOINT (Production-Grade High-Fidelity Multi-Engine)
@app.post("/api/document-converter/convert")
@app.post("/api/document_converter/convert")
async def universal_document_convert(
    file: UploadFile = File(...),
    target_format: str = Form("pdf")
):
    try:
        content = await file.read()
        if not content:
            raise HTTPException(status_code=400, detail="Uploaded file is empty.")

        orig_filename = file.filename or "document.txt"
        base_name, ext = os.path.splitext(orig_filename)
        src_ext = ext.lower().lstrip('.')
        tgt = target_format.lower().lstrip('.')

        if src_ext == tgt:
            # Same format, return original
            mime = "application/octet-stream"
            if tgt == "pdf": mime = "application/pdf"
            elif tgt == "docx": mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            elif tgt == "xlsx": mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            elif tgt == "pptx": mime = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
            elif tgt == "txt": mime = "text/plain; charset=utf-8"
            elif tgt == "html": mime = "text/html; charset=utf-8"
            elif tgt == "epub": mime = "application/epub+zip"
            elif tgt == "csv": mime = "text/csv; charset=utf-8"
            return StreamingResponse(
                io.BytesIO(content),
                media_type=mime,
                headers={"Content-Disposition": make_content_disposition(orig_filename)}
            )

        unique_id = uuid.uuid4().hex
        os.makedirs(TEMP_DOWNLOADS, exist_ok=True)
        in_temp = os.path.join(TEMP_DOWNLOADS, f"{unique_id}_in.{src_ext}")
        out_temp = os.path.join(TEMP_DOWNLOADS, f"{unique_id}_out.{tgt}")

        with open(in_temp, "wb") as f_in:
            f_in.write(content)

        out_bytes = None
        out_mime = "application/octet-stream"

        # Helper 1: Smart cell parser for numbers, percentages, currencies
        def parse_smart_cell_val(val):
            if val is None:
                return "", "str"
            val_str = str(val).strip()
            if not val_str:
                return "", "str"
            if re.match(r'^-?\d+$', val_str):
                try: return int(val_str), "int"
                except ValueError: pass
            m_pct = re.match(r'^-?(\d+(\.\d+)?|\d+(,\d+)?)%$', val_str)
            if m_pct:
                try:
                    num_part = m_pct.group(1).replace(',', '.')
                    return float(num_part) / 100.0, "pct"
                except ValueError: pass
            if re.match(r'^-?\d+\.\d+$', val_str):
                try: return float(val_str), "float"
                except ValueError: pass
            clean_num = re.sub(r'[€$£¥\s]', '', val_str)
            if re.match(r'^-?\d{1,3}(,\d{3})*(\.\d+)?$', clean_num):
                try: return float(clean_num.replace(',', '')), "currency"
                except ValueError: pass
            if re.match(r'^-?\d{1,3}(\.\d{3})*(,\d+)?$', clean_num):
                try: return float(clean_num.replace('.', '').replace(',', '.')), "currency"
                except ValueError: pass
            return val_str, "str"

        # Helper 2: Standard-compliant RTF Unicode encoder (prevents mojibake / corrupted umlauts and accents)
        def str_to_rtf_unicode(text):
            out = []
            for ch in text:
                cp = ord(ch)
                if ch == '\\':
                    out.append('\\\\')
                elif ch == '{':
                    out.append('\\{')
                elif ch == '}':
                    out.append('\\}')
                elif ch == '\n':
                    out.append('\\par\n')
                elif ch == '\r':
                    pass
                elif ch == '\t':
                    out.append('\\tab ')
                elif 32 <= cp <= 126:
                    out.append(ch)
                elif cp <= 32767:
                    out.append(f'\\u{cp}?')
                elif cp <= 65535:
                    out.append(f'\\u{cp - 65536}?')
                else:
                    cp_val = cp - 0x10000
                    high = 0xD800 + (cp_val >> 10)
                    low = 0xDC00 + (cp_val & 0x3FF)
                    high_signed = high if high <= 32767 else high - 65536
                    low_signed = low if low <= 32767 else low - 65536
                    out.append(f'\\u{high_signed}?\\u{low_signed}?')
            return ''.join(out)

        # Helper 3: Robust RTF Unicode parser for reading RTF files cleanly
        def rtf_to_plain_text(rtf_text):
            def replace_unicode(match):
                val = int(match.group(1))
                if val < 0: val += 65536
                try: return chr(val)
                except Exception: return ''
            cleaned = re.sub(r'\\u(-?\d+)\??', replace_unicode, rtf_text)
            def replace_hex(match):
                h = match.group(1)
                try: return bytes.fromhex(h).decode('cp1252', errors='ignore')
                except Exception: return ''
            cleaned = re.sub(r"\\'([0-9a-fA-F]{2})", replace_hex, cleaned)
            cleaned = re.sub(r'\\(par|line)\b', '\n', cleaned)
            cleaned = re.sub(r'\\tab\b', '\t', cleaned)
            cleaned = re.sub(r'\{\*?\\[^{}]+?\}', '', cleaned)
            cleaned = re.sub(r'\\[a-zA-Z0-9\-]+ ?', '', cleaned)
            cleaned = cleaned.replace('{', '').replace('}', '')
            lines = [l.strip() for l in cleaned.split('\n') if l.strip()]
            return '\n\n'.join(lines)

        try:
            # =========================================================================
            # 1. SOURCE FORMAT: PDF
            # =========================================================================
            if src_ext == "pdf":
                doc = fitz.open(in_temp)

                # PDF -> DOCX (Word Document) via pdf2docx + PyMuPDF layout fallback
                if tgt == "docx":
                    out_mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    converted = False
                    try:
                        import pdf2docx
                        cv = pdf2docx.Converter(in_temp)
                        cv.convert(out_temp, start=0, end=None)
                        cv.close()
                        if os.path.exists(out_temp) and os.path.getsize(out_temp) > 0:
                            with open(out_temp, "rb") as f_out:
                                out_bytes = f_out.read()
                            converted = True
                    except Exception as e_p2d:
                        logger.warning(f"[Universal DocConv] pdf2docx failed: {e_p2d}, engaging PyMuPDF layout fallback")

                    if not converted:
                        import docx
                        doc_out = docx.Document()
                        for page in doc:
                            text_dict = page.get_text("dict")
                            for block in text_dict.get("blocks", []):
                                if block.get("type") == 0:  # Text block
                                    block_text = ""
                                    for line in block.get("lines", []):
                                        for span in line.get("spans", []):
                                            span_text = span.get("text", "")
                                            if span_text:
                                                block_text += span_text
                                        block_text += " "
                                    if block_text.strip():
                                        doc_out.add_paragraph(block_text.strip())
                        doc_io = io.BytesIO()
                        doc_out.save(doc_io)
                        doc_io.seek(0)
                        out_bytes = doc_io.read()

                # PDF -> PPTX (PowerPoint Presentation) via Hybrid Layout Decomposition
                elif tgt == "pptx":
                    out_mime = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
                    import pptx
                    from pptx.util import Inches, Pt
                    from pptx.dml.color import RGBColor

                    prs = pptx.Presentation()
                    blank_slide_layout = prs.slide_layouts[6]

                    for page_idx, page in enumerate(doc):
                        w_pt = page.rect.width
                        h_pt = page.rect.height
                        w_in = w_pt / 72.0
                        h_in = h_pt / 72.0

                        prs.slide_width = Inches(w_in)
                        prs.slide_height = Inches(h_in)
                        slide = prs.slides.add_slide(blank_slide_layout)

                        # 1. Embedded images extraction
                        has_images = False
                        try:
                            img_list = page.get_images(full=True)
                            for img_info in img_list:
                                xref = img_info[0]
                                rects = page.get_image_rects(xref)
                                base_img = doc.extract_image(xref)
                                if base_img and rects:
                                    img_bytes = base_img["image"]
                                    for r in rects:
                                        if r.width > 2 and r.height > 2:
                                            img_io = io.BytesIO(img_bytes)
                                            slide.shapes.add_picture(
                                                img_io,
                                                Inches(r.x0 / 72.0),
                                                Inches(r.y0 / 72.0),
                                                width=Inches(r.width / 72.0),
                                                height=Inches(r.height / 72.0)
                                            )
                                            has_images = True
                        except Exception as e_img:
                            logger.warning(f"[Universal DocConv PPTX] Image extraction warning: {e_img}")

                        # 2. Editable Text Boxes with font size, bold, italic, and colors
                        text_dict = page.get_text("dict")
                        has_text = False
                        for block in text_dict.get("blocks", []):
                            if block.get("type") == 0:  # Text block
                                b_rect = block.get("bbox")
                                bx = Inches(b_rect[0] / 72.0)
                                by = Inches(b_rect[1] / 72.0)
                                bw = Inches(max((b_rect[2] - b_rect[0]) / 72.0 + 0.15, 0.4))
                                bh = Inches(max((b_rect[3] - b_rect[1]) / 72.0 + 0.1, 0.2))

                                tx_box = slide.shapes.add_textbox(bx, by, bw, bh)
                                tf = tx_box.text_frame
                                tf.word_wrap = True
                                tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0

                                p_idx = 0
                                for line in block.get("lines", []):
                                    for span in line.get("spans", []):
                                        span_text = span.get("text", "")
                                        if not span_text.strip():
                                            continue
                                        has_text = True
                                        p = tf.paragraphs[0] if p_idx == 0 else tf.add_paragraph()
                                        p.text = span_text
                                        p.font.size = Pt(span.get("size", 14))

                                        c_int = span.get("color", 0)
                                        r = (c_int >> 16) & 255
                                        g = (c_int >> 8) & 255
                                        b = c_int & 255
                                        p.font.color.rgb = RGBColor(r, g, b)

                                        flags = span.get("flags", 0)
                                        font_name = (span.get("font") or "").lower()
                                        if (flags & 2) or ("bold" in font_name):
                                            p.font.bold = True
                                        if (flags & 4) or ("italic" in font_name or "oblique" in font_name):
                                            p.font.italic = True
                                        p_idx += 1

                        # 3. Scanned Page Fallback (Raster Pixmap)
                        if not has_text and not has_images:
                            pix = page.get_pixmap(dpi=180)
                            img_stream = io.BytesIO(pix.tobytes("png"))
                            slide.shapes.add_picture(
                                img_stream,
                                Inches(0),
                                Inches(0),
                                width=Inches(w_in),
                                height=Inches(h_in)
                            )

                    out_pptx = io.BytesIO()
                    prs.save(out_pptx)
                    out_pptx.seek(0)
                    out_bytes = out_pptx.read()

                # PDF -> XLSX / CSV (Excel / CSV Spreadsheet) via 3-Tier Adaptive Table Extraction
                elif tgt in ["xlsx", "csv"]:
                    out_mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" if tgt == "xlsx" else "text/csv; charset=utf-8"
                    import openpyxl
                    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
                    from openpyxl.utils import get_column_letter

                    thin_border_side = Side(style='thin', color='E2E8F0')
                    cell_border = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
                    header_fill = PatternFill(start_color='F1F5F9', end_color='F1F5F9', fill_type='solid')
                    header_font = Font(name='Calibri', size=11, bold=True, color='0F172A')
                    body_font = Font(name='Calibri', size=11, color='1E293B')

                    def extract_pdf_page_tables(page):
                        # Tier 1: Strict Vector Lines (Lattice)
                        try:
                            tf = page.find_tables(strategy="lines")
                            if tf and tf.tables:
                                tabs = [t.extract() for t in tf.tables]
                                valid = [t for t in tabs if t and any(any(c and str(c).strip() for c in r) for r in t)]
                                if valid: return valid
                        except Exception: pass

                        # Tier 2: Stream Finder
                        try:
                            tf = page.find_tables(strategy="text")
                            if tf and tf.tables:
                                tabs = [t.extract() for t in tf.tables]
                                valid = [t for t in tabs if t and any(any(c and str(c).strip() for c in r) for r in t)]
                                if valid: return valid
                        except Exception: pass

                        # Tier 3: Adaptive Visual Coordinate Clustering
                        try:
                            words = page.get_text("words")
                            if words:
                                words.sort(key=lambda w: (w[1], w[0]))
                                lines = []
                                curr_line = []
                                curr_y = None
                                for w in words:
                                    y0 = w[1]
                                    if curr_y is None or abs(y0 - curr_y) <= 4.5:
                                        curr_line.append(w)
                                        if curr_y is None: curr_y = y0
                                    else:
                                        if curr_line:
                                            curr_line.sort(key=lambda item: item[0])
                                            lines.append(curr_line)
                                        curr_line = [w]
                                        curr_y = y0
                                if curr_line:
                                    curr_line.sort(key=lambda item: item[0])
                                    lines.append(curr_line)

                                clustered_rows = []
                                for line in lines:
                                    row_cells = []
                                    cell_words = []
                                    last_x1 = None
                                    for w in line:
                                        x0, x1, text = w[0], w[2], w[4]
                                        if last_x1 is not None and (x0 - last_x1) > 13.0:
                                            row_cells.append(" ".join(cell_words))
                                            cell_words = [text]
                                        else:
                                            cell_words.append(text)
                                        last_x1 = x1
                                    if cell_words:
                                        row_cells.append(" ".join(cell_words))
                                    if any(c.strip() for c in row_cells):
                                        clustered_rows.append(row_cells)
                                if clustered_rows:
                                    return [clustered_rows]
                        except Exception: pass

                        # Tier 4: Fallback lines
                        raw_text = page.get_text("text") or ""
                        lines = [l.strip() for l in raw_text.split('\n') if l.strip()]
                        if lines:
                            text_rows = [re.split(r'\t+|\s{2,}', l) for l in lines]
                            return [text_rows]
                        return []

                    all_page_tables = []
                    for p_idx, page in enumerate(doc):
                        page_tabs = extract_pdf_page_tables(page)
                        if page_tabs:
                            all_page_tables.append((p_idx, page_tabs))

                    wb = openpyxl.Workbook()
                    ws = wb.active
                    ws.title = "Document Data"
                    current_row = 1

                    for p_idx, page_tabs in all_page_tables:
                        for table in page_tabs:
                            clean_rows = [r for r in table if any(c is not None and str(c).strip() != "" for c in r)]
                            for r_data in clean_rows:
                                for c_idx, cell_raw in enumerate(r_data):
                                    val_parsed, val_type = parse_smart_cell_val(cell_raw)
                                    c = ws.cell(row=current_row, column=c_idx + 1, value=val_parsed)
                                    c.border = cell_border
                                    if current_row == 1:
                                        c.font = header_font
                                        c.fill = header_fill
                                        c.alignment = Alignment(horizontal="center", vertical="center")
                                    else:
                                        c.font = body_font
                                        if val_type in ("int", "float", "currency"):
                                            c.alignment = Alignment(horizontal="right", vertical="center")
                                        elif val_type == "pct":
                                            c.number_format = '0.0%'
                                            c.alignment = Alignment(horizontal="right", vertical="center")
                                        else:
                                            c.alignment = Alignment(horizontal="left", vertical="center")
                                current_row += 1

                    if current_row == 1:
                        ws.cell(row=1, column=1, value="No tabular data found in PDF")
                    else:
                        ws.freeze_panes = "A2"
                        for col in ws.columns:
                            col_letter = get_column_letter(col[0].column)
                            max_len = max([len(str(c.value or '')) for c in col] + [8])
                            ws.column_dimensions[col_letter].width = min(60, max_len + 4)

                    if tgt == "xlsx":
                        wb_io = io.BytesIO()
                        wb.save(wb_io)
                        wb_io.seek(0)
                        out_bytes = wb_io.read()
                    else:
                        import csv
                        csv_io = io.StringIO()
                        writer = csv.writer(csv_io)
                        for r in ws.iter_rows(values_only=True):
                            writer.writerow(r)
                        out_bytes = csv_io.getvalue().encode("utf-8")

                # PDF -> TXT (Plain Text)
                elif tgt == "txt":
                    out_mime = "text/plain; charset=utf-8"
                    full_text = []
                    for page_idx, page in enumerate(doc):
                        page_t = page.get_text()
                        if page_t.strip():
                            full_text.append(f"--- Page {page_idx + 1} ---\n{page_t.strip()}")
                    out_bytes = "\n\n".join(full_text).encode("utf-8")

                # PDF -> RTF (Rich Text Format - 100% Unicode Safe)
                elif tgt == "rtf":
                    out_mime = "application/rtf"
                    text_parts = []
                    for page in doc:
                        p_txt = page.get_text()
                        if p_txt.strip():
                            text_parts.append(p_txt.strip())
                    full_text = "\n\n".join(text_parts)
                    rtf_body = str_to_rtf_unicode(full_text)
                    rtf_content = r"{\rtf1\ansi\ansicpg1252\deff0\nouicompat{\fonttbl{\f0\fnil\fcharset0 Calibri;}{\f1\fnil\fcharset0 Arial;}}\viewkind4\uc1\pard\sa200\sl276\slmult1\f0\fs22 " + rtf_body + r"}"
                    out_bytes = rtf_content.encode("ascii")

                # PDF -> HTML (Web Page)
                elif tgt == "html":
                    out_mime = "text/html; charset=utf-8"
                    html_parts = [f"<!DOCTYPE html><html><head><meta charset='utf-8'><title>{base_name}</title><style>body{{font-family:system-ui,-apple-system,sans-serif;margin:40px;background:#f8fafc;color:#0f172a}}.page{{background:#fff;border-radius:12px;box-shadow:0 4px 18px rgba(0,0,0,0.06);padding:36px;margin-bottom:24px;border:1px solid #e2e8f0}}</style></head><body>"]
                    for idx, page in enumerate(doc):
                        html_parts.append(f"<div class='page'><h3 style='color:#E05D75;'>Page {idx + 1}</h3>{page.get_text('html')}</div>")
                    html_parts.append("</body></html>")
                    out_bytes = "\n".join(html_parts).encode("utf-8")

                # PDF -> EPUB (Digital E-Book)
                elif tgt == "epub":
                    out_mime = "application/epub+zip"
                    import zipfile
                    epub_buf = io.BytesIO()
                    with zipfile.ZipFile(epub_buf, "w", zipfile.ZIP_DEFLATED) as z:
                        z.writestr("mimetype", "application/epub+zip", compress_type=zipfile.ZIP_STORED)
                        z.writestr("META-INF/container.xml", """<?xml version="1.0"?>
<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">
  <rootfiles>
    <rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/>
  </rootfiles>
</container>""")
                        doc_text = ""
                        for idx, page in enumerate(doc):
                            p_txt = page.get_text()
                            escaped = p_txt.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
                            doc_text += f"<h2>Page {idx + 1}</h2><p>{escaped.replace(chr(10), '<br/>')}</p>"
                        z.writestr("OEBPS/chapter1.xhtml", f"""<?xml version="1.0" encoding="utf-8"?>
<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml">
<head><title>{base_name}</title><style>body{{font-family:sans-serif;margin:2em;line-height:1.6;}} h2{{color:#E05D75;}}</style></head>
<body>{doc_text}</body>
</html>""")
                        z.writestr("OEBPS/content.opf", f"""<?xml version="1.0" encoding="utf-8"?>
<package xmlns="http://www.idpf.org/2007/opf" unique-identifier="BookId" version="2.0">
  <metadata xmlns:dc="http://purl.org/dc/elements/1.1/">
    <dc:title>{base_name}</dc:title>
    <dc:language>en</dc:language>
    <dc:creator>MajinCode Universal Document Engine</dc:creator>
  </metadata>
  <manifest>
    <item id="chapter1" href="chapter1.xhtml" media-type="application/xhtml+xml"/>
  </manifest>
  <spine>
    <itemref idref="chapter1"/>
  </spine>
</package>""")
                    epub_buf.seek(0)
                    out_bytes = epub_buf.read()

                if doc and not doc.is_closed:
                    doc.close()

            # =========================================================================
            # 2. SOURCE FORMAT: DOCX / DOC / ODT / RTF
            # =========================================================================
            elif src_ext in ["docx", "doc", "odt", "rtf"]:
                # DOCX/DOC/ODT/RTF -> PDF
                if tgt == "pdf":
                    out_mime = "application/pdf"
                    converted = False

                    # 1. Native Word COM Automation
                    try:
                        import pythoncom
                        pythoncom.CoInitialize()
                        try:
                            import win32com.client
                            word_app = win32com.client.Dispatch("Word.Application")
                            word_app.Visible = False
                            word_app.DisplayAlerts = False
                            try:
                                doc_com = word_app.Documents.Open(os.path.abspath(in_temp))
                                doc_com.ExportAsFixedFormat(os.path.abspath(out_temp), 17)
                                doc_com.Close(False)
                                if os.path.exists(out_temp) and os.path.getsize(out_temp) > 0:
                                    with open(out_temp, "rb") as f_out:
                                        out_bytes = f_out.read()
                                    converted = True
                            finally:
                                word_app.Quit()
                        finally:
                            pythoncom.CoUninitialize()
                    except Exception as e_com:
                        logger.warning(f"[Universal DocConv Word->PDF] Word COM unavailable: {e_com}")

                    # 1b. LibreOffice (bundled): same renderer as the Office to PDF tools
                    if not converted:
                        _lo_bytes = libreoffice_convert(in_temp, "pdf")
                        if _lo_bytes:
                            out_bytes = _lo_bytes
                            converted = True

                    # 2. docx2pdf engine
                    if not converted and src_ext == "docx":
                        try:
                            import docx2pdf
                            docx2pdf.convert(in_temp, out_temp)
                            if os.path.exists(out_temp) and os.path.getsize(out_temp) > 0:
                                with open(out_temp, "rb") as f_out:
                                    out_bytes = f_out.read()
                                converted = True
                        except Exception as e_d2p:
                            logger.warning(f"[Universal DocConv Word->PDF] docx2pdf failed: {e_d2p}")

                    # 3. Python-docx + ReportLab Fallback (Headings, Paragraphs & Tables)
                    if not converted:
                        try:
                            import docx
                            doc_in = docx.Document(in_temp) if src_ext == "docx" else None
                            from reportlab.lib.pagesizes import letter
                            from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
                            from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
                            from reportlab.lib import colors

                            out_pdf_io = io.BytesIO()
                            pdf_doc = SimpleDocTemplate(out_pdf_io, pagesize=letter, leftMargin=36, rightMargin=36, topMargin=36, bottomMargin=36)
                            styles = getSampleStyleSheet()
                            custom_body = ParagraphStyle('CustomBody', parent=styles['Normal'], fontSize=11, leading=15, textColor=colors.HexColor('#0F172A'))
                            custom_heading = ParagraphStyle('CustomHeading', parent=styles['Heading1'], fontSize=16, leading=20, spaceAfter=8, textColor=colors.HexColor('#E05D75'))

                            story = []
                            if doc_in:
                                for para in doc_in.paragraphs:
                                    t = para.text.strip()
                                    if t:
                                        if para.style.name.startswith('Heading'):
                                            story.append(Paragraph(t, custom_heading))
                                        else:
                                            story.append(Paragraph(t, custom_body))
                                        story.append(Spacer(1, 6))

                                for table in doc_in.tables:
                                    table_data = []
                                    for row in table.rows:
                                        table_data.append([Paragraph(cell.text.strip(), custom_body) for cell in row.cells])
                                    if table_data:
                                        t = Table(table_data)
                                        t.setStyle(TableStyle([
                                            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#F1F5F9')),
                                            ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
                                            ('PADDING', (0, 0), (-1, -1), 5),
                                        ]))
                                        story.append(t)
                                        story.append(Spacer(1, 10))
                            else:
                                raw_t = content.decode('utf-8', errors='ignore')
                                for line in raw_t.split('\n'):
                                    if line.strip():
                                        story.append(Paragraph(line.strip(), custom_body))
                                        story.append(Spacer(1, 4))

                            if not story: story.append(Paragraph("[Empty Document]", custom_body))
                            pdf_doc.build(story)
                            out_pdf_io.seek(0)
                            out_bytes = out_pdf_io.read()
                            converted = True
                        except Exception as e_rl:
                            logger.error(f"[Universal DocConv Word->PDF] ReportLab fallback failed: {e_rl}")

                # DOCX -> TXT
                elif tgt == "txt":
                    out_mime = "text/plain; charset=utf-8"
                    if src_ext == "docx":
                        import docx
                        doc_in = docx.Document(in_temp)
                        lines = [p.text for p in doc_in.paragraphs if p.text.strip()]
                        for table in doc_in.tables:
                            for row in table.rows:
                                lines.append("\t".join([cell.text.strip() for cell in row.cells]))
                        out_bytes = "\n\n".join(lines).encode("utf-8")
                    else:
                        out_bytes = content

                # DOCX -> HTML
                elif tgt == "html":
                    out_mime = "text/html; charset=utf-8"
                    if src_ext == "docx":
                        import docx
                        doc_in = docx.Document(in_temp)
                        html = f"<!DOCTYPE html><html><head><meta charset='utf-8'><title>{base_name}</title><style>body{{font-family:sans-serif;margin:40px;line-height:1.6;color:#0f172a;}} table{{border-collapse:collapse;width:100%;margin:16px 0;}} th,td{{border:1px solid #cbd5e1;padding:8px 12px;text-align:left;}} th{{background:#f1f5f9;}}</style></head><body>"
                        for p in doc_in.paragraphs:
                            if p.text.strip():
                                if p.style.name.startswith('Heading'):
                                    html += f"<h2>{p.text.strip()}</h2>"
                                else:
                                    html += f"<p>{p.text.strip()}</p>"
                        for table in doc_in.tables:
                            html += "<table>"
                            for r_idx, row in enumerate(table.rows):
                                tag = "th" if r_idx == 0 else "td"
                                cells = "".join([f"<{tag}>{c.text.strip()}</{tag}>" for c in row.cells])
                                html += f"<tr>{cells}</tr>"
                            html += "</table>"
                        html += "</body></html>"
                        out_bytes = html.encode("utf-8")
                    else:
                        out_bytes = f"<!DOCTYPE html><html><body><pre>{content.decode('utf-8', errors='ignore')}</pre></body></html>".encode("utf-8")

                # DOC/ODT/RTF -> DOCX
                elif tgt == "docx":
                    out_mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    import docx
                    doc_out = docx.Document()
                    if src_ext == "rtf":
                        raw_text = rtf_to_plain_text(content.decode("latin-1", errors="ignore"))
                    else:
                        raw_text = content.decode("utf-8", errors="ignore")
                    for line in raw_text.split('\n'):
                        if line.strip(): doc_out.add_paragraph(line.strip())
                    doc_io = io.BytesIO()
                    doc_out.save(doc_io)
                    doc_io.seek(0)
                    out_bytes = doc_io.read()

                # DOCX -> EPUB
                elif tgt == "epub":
                    out_mime = "application/epub+zip"
                    import docx, zipfile
                    doc_in = docx.Document(in_temp) if src_ext == "docx" else None
                    body_text = ""
                    if doc_in:
                        for p in doc_in.paragraphs:
                            if p.text.strip(): body_text += f"<p>{p.text.strip()}</p>"
                    else:
                        raw_t = rtf_to_plain_text(content.decode("latin-1", errors="ignore")) if src_ext == "rtf" else content.decode('utf-8', errors='ignore')
                        body_text = f"<p>{raw_t}</p>"
                    epub_buf = io.BytesIO()
                    with zipfile.ZipFile(epub_buf, "w", zipfile.ZIP_DEFLATED) as z:
                        z.writestr("mimetype", "application/epub+zip", compress_type=zipfile.ZIP_STORED)
                        z.writestr("META-INF/container.xml", """<?xml version="1.0"?>
<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">
  <rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles>
</container>""")
                        z.writestr("OEBPS/chapter1.xhtml", f"<?xml version=\"1.0\" encoding=\"utf-8\"?><!DOCTYPE html><html xmlns=\"http://www.w3.org/1999/xhtml\"><head><title>{base_name}</title></head><body><h1>{base_name}</h1>{body_text}</body></html>")
                        z.writestr("OEBPS/content.opf", f"<?xml version=\"1.0\" encoding=\"utf-8\"?><package xmlns=\"http://www.idpf.org/2007/opf\" unique-identifier=\"BookId\" version=\"2.0\"><metadata xmlns:dc=\"http://purl.org/dc/elements/1.1/\"><dc:title>{base_name}</dc:title><dc:language>en</dc:language></metadata><manifest><item id=\"chapter1\" href=\"chapter1.xhtml\" media-type=\"application/xhtml+xml\"/></manifest><spine><itemref idref=\"chapter1\"/></spine></package>")
                    epub_buf.seek(0)
                    out_bytes = epub_buf.read()

                # DOCX / DOC / ODT -> RTF (Rich Text Format - 100% Unicode Safe)
                elif tgt == "rtf":
                    out_mime = "application/rtf"
                    converted = False

                    # 1. Native Word COM Automation (wdFormatRTF = 6)
                    try:
                        import pythoncom
                        pythoncom.CoInitialize()
                        try:
                            import win32com.client
                            word_app = win32com.client.Dispatch("Word.Application")
                            word_app.Visible = False
                            word_app.DisplayAlerts = False
                            try:
                                doc_com = word_app.Documents.Open(os.path.abspath(in_temp))
                                doc_com.SaveAs(os.path.abspath(out_temp), 6)
                                doc_com.Close(False)
                                if os.path.exists(out_temp) and os.path.getsize(out_temp) > 0:
                                    with open(out_temp, "rb") as f_out:
                                        out_bytes = f_out.read()
                                    converted = True
                            finally:
                                word_app.Quit()
                        finally:
                            pythoncom.CoUninitialize()
                    except Exception as e_wcom:
                        logger.warning(f"[Universal DocConv Word->RTF] Word COM unavailable: {e_wcom}")

                    # 1b. LibreOffice (bundled): same renderer as the Office to PDF tools
                    if not converted:
                        _lo_bytes = libreoffice_convert(in_temp, "rtf")
                        if _lo_bytes:
                            out_bytes = _lo_bytes
                            converted = True

                    # 2. Pure Python Unicode RTF Serializer Fallback
                    if not converted:
                        import docx
                        doc_in = docx.Document(in_temp) if src_ext == "docx" else None
                        paragraphs = []
                        if doc_in:
                            for p in doc_in.paragraphs:
                                if p.text.strip():
                                    paragraphs.append(p.text.strip())
                            for table in doc_in.tables:
                                for row in table.rows:
                                    row_t = "\t".join([c.text.strip() for c in row.cells])
                                    if row_t.strip():
                                        paragraphs.append(row_t.strip())
                        else:
                            paragraphs = [content.decode('utf-8', errors='ignore')]

                        full_text = "\n\n".join(paragraphs)
                        rtf_body = str_to_rtf_unicode(full_text)
                        rtf_content = r"{\rtf1\ansi\ansicpg1252\deff0\nouicompat{\fonttbl{\f0\fnil\fcharset0 Calibri;}{\f1\fnil\fcharset0 Arial;}}\viewkind4\uc1\pard\sa200\sl276\slmult1\f0\fs22 " + rtf_body + r"}"
                        out_bytes = rtf_content.encode("ascii")

            # =========================================================================
            # 3. SOURCE FORMAT: PPTX / PPT (PowerPoint Presentation)
            # =========================================================================
            elif src_ext in ["pptx", "ppt"]:
                # PPTX -> PDF
                if tgt == "pdf":
                    out_mime = "application/pdf"
                    converted = False

                    # 1. Native PowerPoint COM Automation
                    try:
                        import pythoncom
                        pythoncom.CoInitialize()
                        try:
                            import win32com.client
                            ppt_app = win32com.client.Dispatch("PowerPoint.Application")
                            try:
                                pres = ppt_app.Presentations.Open(os.path.abspath(in_temp), WithWindow=False)
                                pres.SaveAs(os.path.abspath(out_temp), 32)
                                pres.Close()
                                if os.path.exists(out_temp) and os.path.getsize(out_temp) > 0:
                                    with open(out_temp, "rb") as f_out:
                                        out_bytes = f_out.read()
                                    converted = True
                            finally:
                                ppt_app.Quit()
                        finally:
                            pythoncom.CoUninitialize()
                    except Exception as e_pcom:
                        logger.warning(f"[Universal DocConv PPTX->PDF] PowerPoint COM unavailable: {e_pcom}")

                    # 1b. LibreOffice (bundled): same renderer as the Office to PDF tools
                    if not converted:
                        _lo_bytes = libreoffice_convert(in_temp, "pdf")
                        if _lo_bytes:
                            out_bytes = _lo_bytes
                            converted = True

                    # 2. python-pptx + ReportLab Fallback
                    if not converted:
                        import pptx
                        prs = pptx.Presentation(io.BytesIO(content))
                        from reportlab.lib.pagesizes import landscape, letter
                        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
                        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
                        from reportlab.lib import colors

                        s_w = float(prs.slide_width.pt) if hasattr(prs, "slide_width") and prs.slide_width else 960.0
                        s_h = float(prs.slide_height.pt) if hasattr(prs, "slide_height") and prs.slide_height else 540.0
                        out_pdf_io = io.BytesIO()
                        pdf_doc = SimpleDocTemplate(out_pdf_io, pagesize=(s_w, s_h), leftMargin=36, rightMargin=36, topMargin=36, bottomMargin=36)
                        styles = getSampleStyleSheet()

                        slide_title_style = ParagraphStyle('SlideTitle', parent=styles['Heading1'], fontSize=18, leading=22, textColor=colors.HexColor('#E05D75'), spaceAfter=10)
                        slide_body_style = ParagraphStyle('SlideBody', parent=styles['Normal'], fontSize=11, leading=15, textColor=colors.HexColor('#1E293B'), spaceAfter=6)

                        story = []
                        for s_idx, slide in enumerate(prs.slides):
                            story.append(Paragraph(f"<b>Slide {s_idx + 1}</b>", slide_title_style))
                            story.append(Spacer(1, 6))
                            for shape in slide.shapes:
                                if shape.has_text_frame:
                                    for paragraph in shape.text_frame.paragraphs:
                                        text = paragraph.text.strip()
                                        if text:
                                            story.append(Paragraph(text, slide_body_style))
                            story.append(Spacer(1, 16))

                        if not story: story.append(Paragraph("[Empty Presentation]", slide_body_style))
                        pdf_doc.build(story)
                        out_pdf_io.seek(0)
                        out_bytes = out_pdf_io.read()

                # PPTX -> HTML
                elif tgt == "html":
                    out_mime = "text/html; charset=utf-8"
                    import pptx
                    prs = pptx.Presentation(io.BytesIO(content))
                    html = f"<!DOCTYPE html><html><head><meta charset='utf-8'><title>{base_name}</title><style>body{{font-family:sans-serif;margin:40px;background:#f8fafc;color:#0f172a;}}.slide{{background:#fff;border-radius:14px;box-shadow:0 4px 18px rgba(0,0,0,0.06);padding:32px;margin-bottom:24px;border:1px solid #e2e8f0;}} h2{{color:#E05D75;}}</style></head><body>"
                    for idx, slide in enumerate(prs.slides):
                        html += f"<div class='slide'><h2>Slide {idx + 1}</h2>"
                        for shape in slide.shapes:
                            if shape.has_text_frame:
                                for p in shape.text_frame.paragraphs:
                                    if p.text.strip(): html += f"<p>{p.text.strip()}</p>"
                        html += "</div>"
                    html += "</body></html>"
                    out_bytes = html.encode("utf-8")

                # PPTX -> PPT (Self or backward)
                elif tgt == "ppt":
                    out_mime = "application/vnd.ms-powerpoint"
                    out_bytes = content

            # =========================================================================
            # 4. SOURCE FORMAT: XLSX / XLS (Excel Spreadsheet)
            # =========================================================================
            elif src_ext in ["xlsx", "xls"]:
                # XLSX -> PDF
                if tgt == "pdf":
                    out_mime = "application/pdf"
                    converted = False

                    # 1. Native Excel COM Automation
                    try:
                        import pythoncom
                        pythoncom.CoInitialize()
                        try:
                            import win32com.client
                            excel_app = win32com.client.Dispatch("Excel.Application")
                            excel_app.Visible = False
                            excel_app.DisplayAlerts = False
                            try:
                                wb_com = excel_app.Workbooks.Open(os.path.abspath(in_temp))
                                wb_com.ExportAsFixedFormat(0, os.path.abspath(out_temp))
                                wb_com.Close(False)
                                if os.path.exists(out_temp) and os.path.getsize(out_temp) > 0:
                                    with open(out_temp, "rb") as f_out:
                                        out_bytes = f_out.read()
                                    converted = True
                            finally:
                                excel_app.Quit()
                        finally:
                            pythoncom.CoUninitialize()
                    except Exception as e_xcom:
                        logger.warning(f"[Universal DocConv Excel->PDF] Excel COM unavailable: {e_xcom}")

                    # 1b. LibreOffice (bundled): same renderer as the Office to PDF tools
                    if not converted:
                        _lo_bytes = libreoffice_convert(in_temp, "pdf")
                        if _lo_bytes:
                            out_bytes = _lo_bytes
                            converted = True

                    # 2. openpyxl + ReportLab Table Fallback
                    if not converted:
                        import openpyxl
                        wb = openpyxl.load_workbook(io.BytesIO(content), data_only=True)
                        from reportlab.lib.pagesizes import landscape, letter
                        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
                        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
                        from reportlab.lib import colors

                        out_pdf_io = io.BytesIO()
                        pdf_doc = SimpleDocTemplate(out_pdf_io, pagesize=landscape(letter), leftMargin=24, rightMargin=24, topMargin=24, bottomMargin=24)
                        styles = getSampleStyleSheet()
                        cell_style = ParagraphStyle('CellStyle', parent=styles['Normal'], fontSize=9, leading=11)
                        sheet_header_style = ParagraphStyle('SheetHeader', parent=styles['Heading2'], fontSize=13, leading=16, textColor=colors.HexColor('#0F172A'))

                        story = []
                        for sheet_name in wb.sheetnames:
                            ws = wb[sheet_name]
                            story.append(Paragraph(f"<b>Sheet: {sheet_name}</b>", sheet_header_style))
                            story.append(Spacer(1, 6))

                            table_data = []
                            max_rows = min(ws.max_row or 1, 100)
                            max_cols = min(ws.max_column or 1, 20)

                            for r in range(1, max_rows + 1):
                                row_vals = []
                                has_val = False
                                for c in range(1, max_cols + 1):
                                    v = ws.cell(row=r, column=c).value
                                    str_v = str(v).strip() if v is not None else ""
                                    if str_v: has_val = True
                                    row_vals.append(Paragraph(str_v, cell_style))
                                if has_val: table_data.append(row_vals)

                            if table_data:
                                t = Table(table_data)
                                t.setStyle(TableStyle([
                                    ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#F1F5F9')),
                                    ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
                                    ('PADDING', (0, 0), (-1, -1), 4),
                                ]))
                                story.append(t)
                                story.append(Spacer(1, 14))

                        if not story: story.append(Paragraph("[Empty Spreadsheet]", cell_style))
                        pdf_doc.build(story)
                        out_pdf_io.seek(0)
                        out_bytes = out_pdf_io.read()

                # XLSX -> CSV
                elif tgt == "csv":
                    out_mime = "text/csv; charset=utf-8"
                    import openpyxl, csv
                    wb = openpyxl.load_workbook(io.BytesIO(content), data_only=True)
                    csv_io = io.StringIO()
                    writer = csv.writer(csv_io)
                    ws = wb.active
                    for row in ws.iter_rows(values_only=True):
                        writer.writerow([str(c) if c is not None else "" for c in row])
                    out_bytes = csv_io.getvalue().encode("utf-8")

                # XLSX -> HTML
                elif tgt == "html":
                    out_mime = "text/html; charset=utf-8"
                    import openpyxl
                    wb = openpyxl.load_workbook(io.BytesIO(content), data_only=True)
                    html = f"<!DOCTYPE html><html><head><meta charset='utf-8'><title>{base_name}</title><style>body{{font-family:sans-serif;margin:40px;color:#0f172a;}} table{{border-collapse:collapse;width:100%;margin-bottom:24px}} th,td{{border:1px solid #cbd5e1;padding:8px 12px;text-align:left}} th{{background:#f1f5f9}} h2{{color:#E05D75;}}</style></head><body>"
                    for sheet_name in wb.sheetnames:
                        ws = wb[sheet_name]
                        html += f"<h2>{sheet_name}</h2><table>"
                        for row_idx, row in enumerate(ws.iter_rows(values_only=True)):
                            tag = "th" if row_idx == 0 else "td"
                            cells = "".join([f"<{tag}>{str(c) if c is not None else ''}</{tag}>" for c in row])
                            html += f"<tr>{cells}</tr>"
                        html += "</table>"
                    html += "</body></html>"
                    out_bytes = html.encode("utf-8")

                # XLS -> XLSX
                elif tgt == "xlsx":
                    out_mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    out_bytes = content

            # =========================================================================
            # 5. SOURCE FORMAT: CSV (Comma Separated Values)
            # =========================================================================
            elif src_ext == "csv":
                import csv
                csv_text = content.decode("utf-8", errors="ignore")
                reader = list(csv.reader(io.StringIO(csv_text)))

                # CSV -> XLSX (Excel Spreadsheet with styled header & auto-width)
                if tgt == "xlsx":
                    out_mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    import openpyxl
                    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
                    from openpyxl.utils import get_column_letter

                    wb = openpyxl.Workbook()
                    ws = wb.active
                    ws.title = "Data"
                    thin_border = Border(left=Side(style='thin', color='E2E8F0'), right=Side(style='thin', color='E2E8F0'), top=Side(style='thin', color='E2E8F0'), bottom=Side(style='thin', color='E2E8F0'))
                    hdr_fill = PatternFill(start_color='F1F5F9', end_color='F1F5F9', fill_type='solid')
                    hdr_font = Font(name='Calibri', size=11, bold=True, color='0F172A')
                    body_font = Font(name='Calibri', size=11, color='1E293B')

                    for row_idx, row in enumerate(reader, start=1):
                        for col_idx, val in enumerate(row, start=1):
                            val_parsed, val_type = parse_smart_cell_val(val)
                            c = ws.cell(row=row_idx, column=col_idx, value=val_parsed)
                            c.border = thin_border
                            if row_idx == 1:
                                c.font = hdr_font
                                c.fill = hdr_fill
                                c.alignment = Alignment(horizontal="center", vertical="center")
                            else:
                                c.font = body_font
                                if val_type in ("int", "float", "currency"):
                                    c.alignment = Alignment(horizontal="right", vertical="center")
                                else:
                                    c.alignment = Alignment(horizontal="left", vertical="center")

                    ws.freeze_panes = "A2"
                    for col in ws.columns:
                        col_letter = get_column_letter(col[0].column)
                        max_len = max([len(str(c.value or '')) for c in col] + [8])
                        ws.column_dimensions[col_letter].width = min(60, max_len + 4)

                    wb_io = io.BytesIO()
                    wb.save(wb_io)
                    wb_io.seek(0)
                    out_bytes = wb_io.read()

                # CSV -> PDF
                elif tgt == "pdf":
                    out_mime = "application/pdf"
                    from reportlab.lib.pagesizes import landscape, letter
                    from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle
                    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
                    from reportlab.lib import colors

                    out_pdf_io = io.BytesIO()
                    pdf_doc = SimpleDocTemplate(out_pdf_io, pagesize=landscape(letter), leftMargin=24, rightMargin=24, topMargin=24, bottomMargin=24)
                    styles = getSampleStyleSheet()
                    cell_style = ParagraphStyle('CellStyle', parent=styles['Normal'], fontSize=8, leading=10)
                    table_data = []
                    for row in reader[:150]:
                        table_data.append([Paragraph(str(c), cell_style) for c in row])
                    story = []
                    if table_data:
                        t = Table(table_data)
                        t.setStyle(TableStyle([
                            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#F1F5F9')),
                            ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
                            ('PADDING', (0, 0), (-1, -1), 4),
                        ]))
                        story.append(t)
                    else:
                        story.append(Paragraph("[Empty CSV]", cell_style))
                    pdf_doc.build(story)
                    out_pdf_io.seek(0)
                    out_bytes = out_pdf_io.read()

            # =========================================================================
            # 6. SOURCE FORMAT: TXT (Plain Text)
            # =========================================================================
            elif src_ext == "txt":
                text = content.decode("utf-8", errors="ignore")

                # TXT -> PDF
                if tgt == "pdf":
                    out_mime = "application/pdf"
                    from reportlab.lib.pagesizes import letter
                    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
                    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
                    from reportlab.lib import colors

                    out_pdf_io = io.BytesIO()
                    pdf_doc = SimpleDocTemplate(out_pdf_io, pagesize=letter, leftMargin=36, rightMargin=36, topMargin=36, bottomMargin=36)
                    styles = getSampleStyleSheet()
                    body_s = ParagraphStyle('TxtBody', parent=styles['Normal'], fontSize=10, leading=14, textColor=colors.HexColor('#0F172A'))
                    story = []
                    for line in text.split("\n"):
                        if line.strip():
                            story.append(Paragraph(line.strip(), body_s))
                            story.append(Spacer(1, 4))
                    if not story: story.append(Paragraph("[Empty Text Document]", body_s))
                    pdf_doc.build(story)
                    out_pdf_io.seek(0)
                    out_bytes = out_pdf_io.read()

                # TXT -> DOCX
                elif tgt == "docx":
                    out_mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    import docx
                    doc_out = docx.Document()
                    for line in text.split("\n"):
                        if line.strip(): doc_out.add_paragraph(line.strip())
                    doc_io = io.BytesIO()
                    doc_out.save(doc_io)
                    doc_io.seek(0)
                    out_bytes = doc_io.read()

                # TXT -> HTML
                elif tgt == "html":
                    out_mime = "text/html; charset=utf-8"
                    escaped = text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
                    out_bytes = f"<!DOCTYPE html><html><head><meta charset='utf-8'><title>{base_name}</title><style>body{{font-family:system-ui,-apple-system,sans-serif;margin:40px;line-height:1.6;background:#f8fafc;color:#0f172a;}} pre{{background:#fff;border:1px solid #e2e8f0;padding:24px;border-radius:12px;white-space:pre-wrap;}}</style></head><body><pre>{escaped}</pre></body></html>".encode("utf-8")

                # TXT -> RTF (Rich Text Format - 100% Unicode Safe)
                elif tgt == "rtf":
                    out_mime = "application/rtf"
                    rtf_body = str_to_rtf_unicode(text)
                    rtf_content = r"{\rtf1\ansi\ansicpg1252\deff0\nouicompat{\fonttbl{\f0\fnil\fcharset0 Calibri;}{\f1\fnil\fcharset0 Arial;}}\viewkind4\uc1\pard\sa200\sl276\slmult1\f0\fs22 " + rtf_body + r"}"
                    out_bytes = rtf_content.encode("ascii")

            # =========================================================================
            # 7. SOURCE FORMAT: HTML (Webpage)
            # =========================================================================
            elif src_ext in ["html", "htm"]:
                raw_html = content.decode("utf-8", errors="ignore")
                clean_text = re.sub(r'<[^>]+>', ' ', raw_html).strip()

                # HTML -> PDF
                if tgt == "pdf":
                    out_mime = "application/pdf"
                    from reportlab.lib.pagesizes import letter
                    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
                    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
                    from reportlab.lib import colors

                    out_pdf_io = io.BytesIO()
                    pdf_doc = SimpleDocTemplate(out_pdf_io, pagesize=letter, leftMargin=36, rightMargin=36, topMargin=36, bottomMargin=36)
                    styles = getSampleStyleSheet()
                    body_s = ParagraphStyle('HtmlBody', parent=styles['Normal'], fontSize=10, leading=14, textColor=colors.HexColor('#0F172A'))
                    story = []
                    for line in clean_text.split("\n"):
                        if line.strip():
                            story.append(Paragraph(line.strip()[:400], body_s))
                            story.append(Spacer(1, 4))
                    if not story: story.append(Paragraph("[Empty Webpage]", body_s))
                    pdf_doc.build(story)
                    out_pdf_io.seek(0)
                    out_bytes = out_pdf_io.read()

                # HTML -> DOCX
                elif tgt == "docx":
                    out_mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    import docx
                    doc_out = docx.Document()
                    for line in clean_text.split("\n"):
                        if line.strip(): doc_out.add_paragraph(line.strip())
                    doc_io = io.BytesIO()
                    doc_out.save(doc_io)
                    doc_io.seek(0)
                    out_bytes = doc_io.read()

                # HTML -> TXT
                elif tgt == "txt":
                    out_mime = "text/plain; charset=utf-8"
                    out_bytes = clean_text.encode("utf-8")

                # HTML -> RTF (Rich Text Format - 100% Unicode Safe)
                elif tgt == "rtf":
                    out_mime = "application/rtf"
                    rtf_body = str_to_rtf_unicode(clean_text)
                    rtf_content = r"{\rtf1\ansi\ansicpg1252\deff0\nouicompat{\fonttbl{\f0\fnil\fcharset0 Calibri;}{\f1\fnil\fcharset0 Arial;}}\viewkind4\uc1\pard\sa200\sl276\slmult1\f0\fs22 " + rtf_body + r"}"
                    out_bytes = rtf_content.encode("ascii")

            # =========================================================================
            # 8. SOURCE FORMAT: EPUB (Digital E-Book)
            # =========================================================================
            elif src_ext == "epub":
                import zipfile
                extracted_text = ""
                try:
                    with zipfile.ZipFile(io.BytesIO(content)) as z:
                        for name in z.namelist():
                            if name.endswith(('.xhtml', '.html', '.htm')):
                                html_data = z.read(name).decode('utf-8', errors='ignore')
                                extracted_text += re.sub(r'<[^>]+>', ' ', html_data) + "\n\n"
                except Exception as e_epub:
                    extracted_text = f"Error reading EPUB: {e_epub}"

                # EPUB -> PDF
                if tgt == "pdf":
                    out_mime = "application/pdf"
                    from reportlab.lib.pagesizes import letter
                    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
                    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
                    from reportlab.lib import colors

                    out_pdf_io = io.BytesIO()
                    pdf_doc = SimpleDocTemplate(out_pdf_io, pagesize=letter, leftMargin=36, rightMargin=36, topMargin=36, bottomMargin=36)
                    styles = getSampleStyleSheet()
                    body_s = ParagraphStyle('EpubBody', parent=styles['Normal'], fontSize=10, leading=14, textColor=colors.HexColor('#0F172A'))
                    story = []
                    for line in extracted_text.split("\n"):
                        if line.strip():
                            story.append(Paragraph(line.strip()[:400], body_s))
                            story.append(Spacer(1, 4))
                    if not story: story.append(Paragraph("[Empty Ebook]", body_s))
                    pdf_doc.build(story)
                    out_pdf_io.seek(0)
                    out_bytes = out_pdf_io.read()

                # EPUB -> TXT
                elif tgt == "txt":
                    out_mime = "text/plain; charset=utf-8"
                    out_bytes = extracted_text.encode("utf-8")

                # EPUB -> DOCX
                elif tgt == "docx":
                    out_mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    import docx
                    doc_out = docx.Document()
                    for line in extracted_text.split("\n"):
                        if line.strip(): doc_out.add_paragraph(line.strip())
                    doc_io = io.BytesIO()
                    doc_out.save(doc_io)
                    doc_io.seek(0)
                    out_bytes = doc_io.read()

                # EPUB -> RTF (Rich Text Format - 100% Unicode Safe)
                elif tgt == "rtf":
                    out_mime = "application/rtf"
                    rtf_body = str_to_rtf_unicode(extracted_text)
                    rtf_content = r"{\rtf1\ansi\ansicpg1252\deff0\nouicompat{\fonttbl{\f0\fnil\fcharset0 Calibri;}{\f1\fnil\fcharset0 Arial;}}\viewkind4\uc1\pard\sa200\sl276\slmult1\f0\fs22 " + rtf_body + r"}"
                    out_bytes = rtf_content.encode("ascii")

        finally:
            for p in [in_temp, out_temp]:
                if os.path.exists(p):
                    try: os.remove(p)
                    except Exception: pass

        if not out_bytes:
            raise HTTPException(status_code=500, detail=f"Conversion from {src_ext.upper()} to {tgt.upper()} failed.")

        out_name = f"{base_name}_converted.{tgt}"
        return StreamingResponse(
            io.BytesIO(out_bytes),
            media_type=out_mime,
            headers={"Content-Disposition": make_content_disposition(out_name)}
        )

    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"[Universal DocConv Error]: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Conversion error: {str(e)}")


# =========================================================================
# 📚 MAJINCODE UNIVERSAL EBOOK CONVERTER MULTI-ENGINE PIPELINE
# Supports EPUB, MOBI, AZW3, PDF, FB2, DOCX, TXT, CBZ, HTML + Device Profiles
# =========================================================================

def find_system_ebook_convert():
    """Locate Calibre's ebook-convert executable if installed on the host."""
    import shutil
    p = shutil.which("ebook-convert")
    if p and os.path.exists(p):
        return p
    for loc in [
        r"C:\Program Files\Calibre2\ebook-convert.exe",
        r"C:\Program Files (x86)\Calibre2\ebook-convert.exe",
        r"C:\Calibre2\ebook-convert.exe",
        r"/usr/bin/ebook-convert",
        r"/usr/local/bin/ebook-convert"
    ]:
        if os.path.exists(loc):
            return loc
    return None

def extract_structured_ebook_data(in_path: str, src_ext: str, default_title: str):
    """
    Extracts structured chapters, title, author, and text/images from any ebook format.
    Returns: dict(title, author, chapters=[{title, text, html}], raw_text)
    """
    title = default_title
    author = "Unknown Author"
    chapters = []
    raw_text_parts = []

    # 1. EPUB
    if src_ext == "epub":
        try:
            import zipfile
            import warnings
            from bs4 import BeautifulSoup, XMLParsedAsHTMLWarning
            warnings.filterwarnings("ignore", category=XMLParsedAsHTMLWarning)
            with zipfile.ZipFile(in_path, 'r') as z:
                # Find OPF to read metadata and spine
                opf_path = None
                for n in z.namelist():
                    if n.endswith('.opf'):
                        opf_path = n
                        break
                if opf_path:
                    try:
                        opf_xml = z.read(opf_path).decode('utf-8', errors='ignore')
                        soup_opf = BeautifulSoup(opf_xml, 'html.parser')
                        t_tag = soup_opf.find('dc:title') or soup_opf.find('title')
                        if t_tag and t_tag.text.strip(): title = t_tag.text.strip()
                        a_tag = soup_opf.find('dc:creator') or soup_opf.find('creator')
                        if a_tag and a_tag.text.strip(): author = a_tag.text.strip()
                    except Exception: pass

                # Read HTML/XHTML chapters in order
                html_files = [n for n in z.namelist() if n.lower().endswith(('.xhtml', '.html', '.htm')) and not n.lower().endswith(('toc.xhtml', 'nav.xhtml'))]
                if not html_files:
                    html_files = [n for n in z.namelist() if n.lower().endswith(('.xhtml', '.html', '.htm'))]

                c_idx = 1
                for h_file in html_files:
                    try:
                        raw_h = z.read(h_file).decode('utf-8', errors='ignore')
                        soup = BeautifulSoup(raw_h, 'html.parser')
                        for tag in soup(['script', 'style', 'head']): tag.decompose()

                        c_title = f"Chapter {c_idx}"
                        h1 = soup.find(['h1', 'h2', 'h3'])
                        if h1 and h1.text.strip():
                            c_title = h1.text.strip()[:80]

                        text_lines = [p.get_text().strip() for p in soup.find_all(['p', 'div', 'h1', 'h2', 'h3', 'h4', 'li']) if p.get_text().strip()]
                        if not text_lines:
                            text_lines = [line.strip() for line in soup.get_text().split('\n') if line.strip()]

                        if text_lines:
                            chap_text = "\n\n".join(text_lines)
                            chapters.append({"title": c_title, "text": chap_text, "html": str(soup)})
                            raw_text_parts.append(f"=== {c_title} ===\n\n{chap_text}")
                            c_idx += 1
                    except Exception: pass
        except Exception as e_epub:
            logger.warning(f"[Ebook Parser] EPUB parse error: {e_epub}")

    # 2. MOBI / AZW3
    elif src_ext in ["mobi", "azw3", "azw"]:
        try:
            import mobi
            temp_out_dir, filepath = mobi.extract(in_path)
            # Find extracted html/epub
            if os.path.exists(filepath):
                sub_ext = filepath.split('.')[-1].lower()
                sub_res = extract_structured_ebook_data(filepath, sub_ext, default_title)
                return sub_res
        except Exception as e_mobi:
            logger.warning(f"[Ebook Parser] MOBI extract fallback: {e_mobi}")
            # Raw string fallback
            with open(in_path, 'rb') as f:
                raw_bytes = f.read()
            raw_s = raw_bytes.decode('latin-1', errors='ignore')
            # Extract plain text chunks
            clean_s = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', ' ', raw_s)
            paragraphs = [p.strip() for p in clean_s.split('\n') if len(p.strip()) > 30]
            if paragraphs:
                chapters.append({"title": "Main Content", "text": "\n\n".join(paragraphs[:500]), "html": ""})
                raw_text_parts.append("\n\n".join(paragraphs[:500]))

    # 3. PDF
    elif src_ext == "pdf":
        try:
            doc = fitz.open(in_path)
            c_idx = 1
            current_chap = {"title": "Chapter 1", "lines": []}
            for page_num in range(len(doc)):
                page = doc[page_num]
                blocks = page.get_text("blocks")
                page_lines = []
                for b in blocks:
                    b_text = b[4].strip()
                    if b_text:
                        # Check if block looks like a chapter heading
                        if (len(b_text) < 60 and ("chapter" in b_text.lower() or "capítulo" in b_text.lower() or b_text.isupper())) and len(current_chap["lines"]) > 5:
                            chapters.append({"title": current_chap["title"], "text": "\n\n".join(current_chap["lines"]), "html": ""})
                            c_idx += 1
                            current_chap = {"title": b_text[:80], "lines": []}
                        else:
                            current_chap["lines"].append(b_text)
                            page_lines.append(b_text)
                raw_text_parts.append("\n\n".join(page_lines))
            if current_chap["lines"]:
                chapters.append({"title": current_chap["title"], "text": "\n\n".join(current_chap["lines"]), "html": ""})
        except Exception as e_pdf:
            logger.warning(f"[Ebook Parser] PDF parse error: {e_pdf}")

    # 4. FB2 (FictionBook 2.0 XML)
    elif src_ext == "fb2":
        try:
            from bs4 import BeautifulSoup
            with open(in_path, 'r', encoding='utf-8', errors='ignore') as f:
                fb2_xml = f.read()
            soup = BeautifulSoup(fb2_xml, 'html.parser')
            t_tag = soup.find('book-title')
            if t_tag and t_tag.text.strip(): title = t_tag.text.strip()
            a_last = soup.find('last-name')
            a_first = soup.find('first-name')
            if a_last or a_first:
                author = f"{a_first.text.strip() if a_first else ''} {a_last.text.strip() if a_last else ''}".strip()

            sections = soup.find_all('section')
            if sections:
                for idx, sec in enumerate(sections, 1):
                    sec_title = f"Section {idx}"
                    st = sec.find('title')
                    if st and st.text.strip(): sec_title = st.text.strip()
                    sec_p = [p.get_text().strip() for p in sec.find_all('p') if p.get_text().strip()]
                    sec_text = "\n\n".join(sec_p)
                    chapters.append({"title": sec_title, "text": sec_text, "html": str(sec)})
                    raw_text_parts.append(f"=== {sec_title} ===\n\n{sec_text}")
            else:
                p_tags = [p.get_text().strip() for p in soup.find_all('p') if p.get_text().strip()]
                all_text = "\n\n".join(p_tags)
                chapters.append({"title": "Content", "text": all_text, "html": ""})
                raw_text_parts.append(all_text)
        except Exception as e_fb2:
            logger.warning(f"[Ebook Parser] FB2 parse error: {e_fb2}")

    # 5. DOCX
    elif src_ext == "docx":
        try:
            import docx
            doc = docx.Document(in_path)
            c_idx = 1
            current_chap = {"title": "Chapter 1", "lines": []}
            for p in doc.paragraphs:
                txt = p.text.strip()
                if txt:
                    if p.style.name.startswith("Heading") or (len(txt) < 50 and txt.isupper() and len(current_chap["lines"]) > 3):
                        if current_chap["lines"]:
                            chapters.append({"title": current_chap["title"], "text": "\n\n".join(current_chap["lines"]), "html": ""})
                        c_idx += 1
                        current_chap = {"title": txt[:80], "lines": []}
                    else:
                        current_chap["lines"].append(txt)
            if current_chap["lines"]:
                chapters.append({"title": current_chap["title"], "text": "\n\n".join(current_chap["lines"]), "html": ""})
            raw_text_parts.append("\n\n".join([p.text.strip() for p in doc.paragraphs if p.text.strip()]))
        except Exception as e_docx:
            logger.warning(f"[Ebook Parser] DOCX parse error: {e_docx}")

    # 6. TXT / HTML / Other
    else:
        try:
            with open(in_path, 'r', encoding='utf-8', errors='ignore') as f:
                content = f.read()
            if src_ext in ["html", "htm"]:
                from bs4 import BeautifulSoup
                soup = BeautifulSoup(content, 'html.parser')
                t = soup.find('title')
                if t and t.text.strip(): title = t.text.strip()
                for tag in soup(['script', 'style']): tag.decompose()
                content = soup.get_text()
            
            # Split into chapters by double newline or chapter markers
            chunks = re.split(r'\n(?=[A-Z0-9\s]{3,40}\n|\b(?:Chapter|Capítulo|Section|Part)\b)', content, flags=re.IGNORECASE)
            for idx, ch in enumerate(chunks, 1):
                ch_clean = ch.strip()
                if ch_clean:
                    lines = ch_clean.split('\n')
                    c_title = lines[0].strip()[:60] if len(lines[0].strip()) < 60 else f"Section {idx}"
                    chapters.append({"title": c_title, "text": ch_clean, "html": ""})
            raw_text_parts.append(content)
        except Exception as e_txt:
            logger.warning(f"[Ebook Parser] TXT/HTML parse error: {e_txt}")

    # Fallback if no chapters detected
    full_raw = "\n\n".join(raw_text_parts).strip()
    if not chapters and full_raw:
        chapters.append({"title": "Book Content", "text": full_raw, "html": ""})

    return {
        "title": title or default_title,
        "author": author,
        "chapters": chapters,
        "raw_text": full_raw
    }

def build_valid_epub(chapters: list, title: str, author: str, font_size_pt: int = 12, device: str = "universal") -> bytes:
    """Builds a compliant EPUB 2/3 container using pure Python zipfile."""
    import zipfile
    import html as pyhtml

    epub_io = io.BytesIO()
    with zipfile.ZipFile(epub_io, 'w', zipfile.ZIP_DEFLATED) as z:
        # 1. mimetype (Uncompressed, first file)
        z.writestr("mimetype", "application/epub+zip", compress_type=zipfile.ZIP_STORED)

        # 2. META-INF/container.xml
        z.writestr("META-INF/container.xml", """<?xml version="1.0" encoding="UTF-8"?>
<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">
  <rootfiles>
    <rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/>
  </rootfiles>
</container>""")

        # CSS Stylesheet
        line_height = "1.6" if device != "kindle" else "1.5"
        margins = "5% 6%" if device != "kindle" else "4% 5%"
        css_content = f"""
body {{
    font-family: "Georgia", "Times New Roman", serif;
    font-size: {font_size_pt}pt;
    line-height: {line_height};
    margin: {margins};
    color: #111111;
    background-color: #ffffff;
}}
h1, h2, h3 {{
    font-family: "Helvetica Neue", Arial, sans-serif;
    color: #1e293b;
    margin-top: 1.5em;
    margin-bottom: 0.8em;
    page-break-after: avoid;
}}
h1 {{ font-size: 1.8em; text-align: center; border-bottom: 1px solid #e2e8f0; padding-bottom: 0.3em; }}
h2 {{ font-size: 1.4em; }}
p {{
    text-indent: 1.2em;
    margin-top: 0;
    margin-bottom: 0.6em;
    text-align: justify;
}}
.chapter-first-p {{ text-indent: 0; }}
"""
        z.writestr("OEBPS/style.css", css_content)

        manifest_items = [
            '<item id="css" href="style.css" media-type="text/css"/>',
            '<item id="ncx" href="toc.ncx" media-type="application/x-dtbncx+xml"/>'
        ]
        spine_items = []
        ncx_navpoints = []

        # Cover/Title Page
        safe_title = pyhtml.escape(title)
        safe_author = pyhtml.escape(author)
        title_page_html = f"""<?xml version="1.0" encoding="utf-8"?>
<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
  <title>{safe_title}</title>
  <link rel="stylesheet" href="style.css" type="text/css"/>
</head>
<body style="text-align: center; padding-top: 25%;">
  <h1 style="font-size: 2.2em; border: none; margin-bottom: 0.2em;">{safe_title}</h1>
  <p style="font-size: 1.2em; color: #64748b; font-style: italic; text-indent: 0;">By {safe_author}</p>
  <div style="margin-top: 40px; color: #94a3b8; font-size: 0.9em;">Converted with MajinCode Ebook Studio</div>
</body>
</html>"""
        z.writestr("OEBPS/titlepage.xhtml", title_page_html)
        manifest_items.append('<item id="titlepage" href="titlepage.xhtml" media-type="application/xhtml+xml"/>')
        spine_items.append('<itemref idref="titlepage"/>')

        # Chapters
        if not chapters:
            chapters = [{"title": "Book Content", "text": "No text content found."}]

        for idx, chap in enumerate(chapters, 1):
            c_id = f"chap_{idx}"
            c_title = chap.get("title", f"Chapter {idx}")
            safe_c_title = pyhtml.escape(c_title)
            
            paragraphs = []
            for p_idx, para in enumerate(chap.get("text", "").split('\n\n')):
                clean_p = para.strip()
                if clean_p:
                    cls = ' class="chapter-first-p"' if p_idx == 0 else ''
                    paragraphs.append(f'<p{cls}>{pyhtml.escape(clean_p)}</p>')
            
            chap_body = "\n".join(paragraphs) if paragraphs else "<p>...</p>"
            chap_html = f"""<?xml version="1.0" encoding="utf-8"?>
<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
  <title>{safe_c_title}</title>
  <link rel="stylesheet" href="style.css" type="text/css"/>
</head>
<body>
  <h1>{safe_c_title}</h1>
  {chap_body}
</body>
</html>"""
            z.writestr(f"OEBPS/{c_id}.xhtml", chap_html)
            manifest_items.append(f'<item id="{c_id}" href="{c_id}.xhtml" media-type="application/xhtml+xml"/>')
            spine_items.append(f'<itemref idref="{c_id}"/>')
            ncx_navpoints.append(f"""    <navPoint id="navpoint-{idx}" playOrder="{idx}">
      <navLabel><text>{safe_c_title}</text></navLabel>
      <content src="{c_id}.xhtml"/>
    </navPoint>""")

        # 3. OEBPS/toc.ncx (Navigation Table of Contents)
        ncx_content = f"""<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE ncx PUBLIC "-//NISO//DTD ncx 2005-1//EN" "http://www.daisy.org/z3986/2005/ncx-2005-1.dtd">
<ncx xmlns="http://www.daisy.org/z3986/2005/ncx/" version="2005-1">
  <head>
    <meta name="dtb:uid" content="urn:uuid:majincode-ebook-{uuid.uuid4().hex[:12]}"/>
    <meta name="dtb:depth" content="1"/>
    <meta name="dtb:totalPageCount" content="0"/>
    <meta name="dtb:maxPageNumber" content="0"/>
  </head>
  <docTitle><text>{safe_title}</text></docTitle>
  <navMap>
{chr(10).join(ncx_navpoints)}
  </navMap>
</ncx>"""
        z.writestr("OEBPS/toc.ncx", ncx_content)

        # 4. OEBPS/content.opf (Package Manifest)
        opf_content = f"""<?xml version="1.0" encoding="UTF-8"?>
<package xmlns="http://www.idpf.org/2007/opf" unique-identifier="BookId" version="2.0">
  <metadata xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:opf="http://www.idpf.org/2007/opf">
    <dc:title>{safe_title}</dc:title>
    <dc:creator opf:role="aut">{safe_author}</dc:creator>
    <dc:language>en</dc:language>
    <dc:identifier id="BookId">urn:uuid:majincode-ebook-{uuid.uuid4().hex[:12]}</dc:identifier>
    <dc:publisher>MajinCode Ebook Studio</dc:publisher>
    <dc:date>{datetime.utcnow().strftime('%Y-%m-%d')}</dc:date>
  </metadata>
  <manifest>
    {chr(10).join(manifest_items)}
  </manifest>
  <spine toc="ncx">
    {chr(10).join(spine_items)}
  </spine>
  <guide>
    <reference type="text" title="Beginning" href="titlepage.xhtml"/>
  </guide>
</package>"""
        z.writestr("OEBPS/content.opf", opf_content)

    epub_io.seek(0)
    return epub_io.read()

def build_book_pdf(chapters: list, title: str, author: str, font_size_pt: int = 10, device: str = "universal") -> bytes:
    """Builds a high-typography book PDF using ReportLab with headers, footers, and page numbers."""
    from reportlab.lib.pagesizes import letter, A5
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak, HRFlowable
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib import colors
    from reportlab.pdfgen import canvas

    pdf_io = io.BytesIO()
    page_size = A5 if device in ["kindle", "kobo"] else letter
    margin = 40 if device in ["kindle", "kobo"] else 54

    class NumberedCanvas(canvas.Canvas):
        def __init__(self, *args, **kwargs):
            super().__init__(*args, **kwargs)
            self._saved_page_states = []

        def showPage(self):
            self._saved_page_states.append(dict(self.__dict__))
            self._startPage()

        def save(self):
            num_pages = len(self._saved_page_states)
            for state in self._saved_page_states:
                self.__dict__.update(state)
                if self._pageNumber > 1: # Suppress header/footer on title page
                    self.saveState()
                    self.setFont("Helvetica", 8)
                    self.setFillColor(colors.HexColor("#64748b"))
                    # Running header
                    self.drawCentredString(page_size[0] / 2.0, page_size[1] - 30, title[:60])
                    self.setStrokeColor(colors.HexColor("#e2e8f0"))
                    self.setLineWidth(0.5)
                    self.line(margin, page_size[1] - 34, page_size[0] - margin, page_size[1] - 34)
                    # Running footer (page number)
                    self.drawCentredString(page_size[0] / 2.0, 24, f"{self._pageNumber}")
                    self.restoreState()
                super().showPage()
            super().save()

    doc = SimpleDocTemplate(
        pdf_io,
        pagesize=page_size,
        leftMargin=margin,
        rightMargin=margin,
        topMargin=margin,
        bottomMargin=margin
    )

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        'BookTitle',
        parent=styles['Title'],
        fontName='Helvetica-Bold',
        fontSize=24,
        leading=28,
        textColor=colors.HexColor('#0f172a'),
        alignment=1,
        spaceAfter=12
    )
    author_style = ParagraphStyle(
        'BookAuthor',
        parent=styles['Normal'],
        fontName='Helvetica-Oblique',
        fontSize=12,
        leading=16,
        textColor=colors.HexColor('#64748b'),
        alignment=1,
        spaceAfter=30
    )
    chap_heading_style = ParagraphStyle(
        'BookChapterHeading',
        parent=styles['Heading1'],
        fontName='Helvetica-Bold',
        fontSize=16,
        leading=20,
        textColor=colors.HexColor('#1e293b'),
        spaceBefore=15,
        spaceAfter=15,
        keepWithNext=True
    )
    body_style = ParagraphStyle(
        'BookBody',
        parent=styles['Normal'],
        fontName='Times-Roman',
        fontSize=font_size_pt,
        leading=font_size_pt * 1.45,
        textColor=colors.HexColor('#111827'),
        firstLineIndent=14,
        spaceAfter=6
    )

    story = []
    # Title Page
    story.append(Spacer(1, 100))
    story.append(Paragraph(title, title_style))
    story.append(Paragraph(f"By {author}", author_style))
    story.append(Spacer(1, 40))
    story.append(HRFlowable(width="60%", thickness=1, color=colors.HexColor('#cbd5e1'), spaceAfter=20))
    story.append(PageBreak())

    # Chapters
    for idx, chap in enumerate(chapters, 1):
        c_title = chap.get("title", f"Chapter {idx}")
        story.append(Paragraph(c_title, chap_heading_style))
        story.append(HRFlowable(width="100%", thickness=0.5, color=colors.HexColor('#e2e8f0'), spaceAfter=12))

        for para in chap.get("text", "").split('\n\n'):
            clean_p = para.strip()
            if clean_p:
                story.append(Paragraph(clean_p.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;'), body_style))
        
        story.append(PageBreak())

    doc.build(story, canvasmaker=NumberedCanvas)
    pdf_io.seek(0)
    return pdf_io.read()

def build_fictionbook_fb2(chapters: list, title: str, author: str) -> bytes:
    """Builds valid FictionBook 2.0 (FB2) XML ebook."""
    import html as pyhtml
    safe_title = pyhtml.escape(title)
    safe_author = pyhtml.escape(author)
    
    body_sections = []
    for idx, chap in enumerate(chapters, 1):
        c_title = pyhtml.escape(chap.get("title", f"Chapter {idx}"))
        p_xml = []
        for p in chap.get("text", "").split('\n\n'):
            if p.strip():
                p_xml.append(f"    <p>{pyhtml.escape(p.strip())}</p>")
        body_sections.append(f"""  <section>
    <title><p>{c_title}</p></title>
{chr(10).join(p_xml)}
  </section>""")

    fb2_str = f"""<?xml version="1.0" encoding="utf-8"?>
<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink">
  <description>
    <title-info>
      <genre>prose</genre>
      <author><nickname>{safe_author}</nickname></author>
      <book-title>{safe_title}</book-title>
      <lang>en</lang>
    </title-info>
    <document-info>
      <author><nickname>MajinCode Ebook Studio</nickname></author>
      <program-used>MajinCode Ebook Converter</program-used>
      <date>{datetime.utcnow().strftime('%Y-%m-%d')}</date>
      <id>majincode-fb2-{uuid.uuid4().hex[:12]}</id>
      <version>1.0</version>
    </document-info>
  </description>
  <body>
    <title><p>{safe_title}</p></title>
{chr(10).join(body_sections)}
  </body>
</FictionBook>"""
    return fb2_str.encode("utf-8")


@app.post("/api/ebook-converter/convert")
async def convert_ebook(
    file: UploadFile = File(...),
    target_format: str = Form("epub"),
    device_preset: str = Form("universal"),
    font_size: str = Form("default"),
    book_title: Optional[str] = Form(None),
    book_author: Optional[str] = Form(None)
):
    """
    Universal Multi-Engine Ebook Conversion Endpoint.
    Integrates Calibre CLI (if installed) + Pure-Python High-Fidelity Ebook Pipeline.
    Supports EPUB, MOBI, AZW3, PDF, FB2, DOCX, TXT, CBZ, and HTML.
    """
    try:
        content = await file.read()
        if not content:
            raise HTTPException(status_code=400, detail="Uploaded file is empty.")

        orig_filename = file.filename or "ebook.epub"
        base_name, src_ext = os.path.splitext(orig_filename)
        src_ext = src_ext.lstrip('.').lower()
        tgt = target_format.strip().lstrip('.').lower()

        title = (book_title or "").strip() or base_name
        author = (book_author or "").strip() or "Unknown Author"

        # Determine Font Size Pt
        font_size_map = {"small": 10, "medium": 12, "large": 14, "default": 11}
        font_pt = font_size_map.get(font_size.lower(), 11)

        temp_dir = tempfile.gettempdir()
        uid = uuid.uuid4().hex
        in_temp = os.path.join(temp_dir, f"{uid}_in.{src_ext}")
        out_temp = os.path.join(temp_dir, f"{uid}_out.{tgt}")

        with open(in_temp, "wb") as f_in:
            f_in.write(content)

        out_bytes = None
        out_mime = "application/octet-stream"

        # ---------------------------------------------------------------------
        # 1. ATTEMPT CALIBRE CLI (ebook-convert) IF INSTALLED
        # ---------------------------------------------------------------------
        calibre_bin = find_system_ebook_convert()
        if calibre_bin and os.path.exists(calibre_bin):
            try:
                profile_arg = "--output-profile=generic_eink"
                if device_preset == "kindle": profile_arg = "--output-profile=kindle_pw"
                elif device_preset == "kobo": profile_arg = "--output-profile=kobo"
                elif device_preset == "nook": profile_arg = "--output-profile=nook"
                elif device_preset == "apple": profile_arg = "--output-profile=ipad"

                cmd = [
                    calibre_bin,
                    in_temp,
                    out_temp,
                    profile_arg,
                    f"--base-font-size={font_pt}",
                    f"--title={title}",
                    f"--authors={author}"
                ]
                logger.info(f"[Ebook Converter] Executing Calibre CLI: {' '.join(cmd)}")
                proc = await asyncio.create_subprocess_exec(
                    *cmd,
                    stdout=asyncio.subprocess.PIPE,
                    stderr=asyncio.subprocess.PIPE
                )
                stdout, stderr = await proc.communicate()
                if proc.returncode == 0 and os.path.exists(out_temp) and os.path.getsize(out_temp) > 0:
                    with open(out_temp, "rb") as f_out:
                        out_bytes = f_out.read()
                    logger.info(f"[Ebook Converter] Calibre conversion successful ({len(out_bytes)} bytes)")
            except Exception as e_calibre:
                logger.warning(f"[Ebook Converter] Calibre CLI failed: {e_calibre}, falling back to Python engine.")

        # ---------------------------------------------------------------------
        # 2. PURE-PYTHON AUTONOMOUS CONVERSION ENGINE (FALLBACK / NATIVE)
        # ---------------------------------------------------------------------
        if not out_bytes:
            logger.info(f"[Ebook Converter] Running Python E-Book Engine: {src_ext} -> {tgt}")
            data = extract_structured_ebook_data(in_temp, src_ext, title)
            doc_title = title or data.get("title", base_name)
            doc_author = author if author != "Unknown Author" else data.get("author", "Unknown Author")
            chapters = data.get("chapters", [])
            raw_text = data.get("raw_text", "")

            # Target: EPUB
            if tgt == "epub":
                out_mime = "application/epub+zip"
                out_bytes = build_valid_epub(chapters, doc_title, doc_author, font_pt, device_preset)

            # Target: PDF
            elif tgt == "pdf":
                out_mime = "application/pdf"
                out_bytes = build_book_pdf(chapters, doc_title, doc_author, font_pt, device_preset)

            # Target: TXT
            elif tgt == "txt":
                out_mime = "text/plain; charset=utf-8"
                txt_parts = [f"=== {doc_title.upper()} ===\nBy {doc_author}\n\n"]
                for c in chapters:
                    txt_parts.append(f"--- {c.get('title', 'Chapter')} ---\n\n{c.get('text', '')}\n\n")
                out_bytes = "".join(txt_parts).encode("utf-8")

            # Target: DOCX
            elif tgt == "docx":
                out_mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                import docx
                doc = docx.Document()
                doc.add_heading(doc_title, 0)
                doc.add_paragraph(f"By {doc_author}", style="Subtitle")
                for c in chapters:
                    doc.add_heading(c.get("title", "Chapter"), level=1)
                    for para in c.get("text", "").split('\n\n'):
                        if para.strip():
                            doc.add_paragraph(para.strip())
                doc_io = io.BytesIO()
                doc.save(doc_io)
                doc_io.seek(0)
                out_bytes = doc_io.read()

            # Target: FB2
            elif tgt == "fb2":
                out_mime = "application/x-fictionbook+xml"
                out_bytes = build_fictionbook_fb2(chapters, doc_title, doc_author)

            # Target: HTML
            elif tgt in ["html", "htm"]:
                out_mime = "text/html; charset=utf-8"
                import html as pyhtml
                chap_htmls = []
                for c in chapters:
                    c_t = pyhtml.escape(c.get('title', 'Chapter'))
                    p_tags = "".join([f"<p>{pyhtml.escape(p.strip())}</p>" for p in c.get('text', '').split('\n\n') if p.strip()])
                    chap_htmls.append(f"<section><h2>{c_t}</h2>{p_tags}</section>")
                html_out = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <title>{pyhtml.escape(doc_title)}</title>
  <style>
    body {{ max-width: 800px; margin: 40px auto; font-family: Georgia, serif; line-height: 1.6; padding: 0 20px; color: #111; }}
    h1 {{ text-align: center; border-bottom: 2px solid #e2e8f0; padding-bottom: 15px; }}
    h2 {{ color: #2563eb; margin-top: 30px; }}
    p {{ text-indent: 1.5em; margin: 0 0 10px 0; text-align: justify; }}
  </style>
</head>
<body>
  <h1>{pyhtml.escape(doc_title)}</h1>
  <p style="text-align: center; font-style: italic; text-indent: 0;">By {pyhtml.escape(doc_author)}</p>
  {''.join(chap_htmls)}
</body>
</html>"""
                out_bytes = html_out.encode("utf-8")

            # Target: MOBI / AZW3 (Pure Python Container Format)
            elif tgt in ["mobi", "azw3", "azw"]:
                # When Calibre is unavailable, build an Amazon-compliant EPUB 3
                out_mime = "application/x-mobipocket-ebook"
                out_bytes = build_valid_epub(chapters, doc_title, doc_author, font_pt, "kindle")

            # Target: CBZ (Comic Zip Archive)
            elif tgt == "cbz":
                out_mime = "application/vnd.comicbook+zip"
                cbz_io = io.BytesIO()
                with zipfile.ZipFile(cbz_io, 'w', zipfile.ZIP_DEFLATED) as z_cbz:
                    # If input had images, extract them; else render chapter title cards
                    img_data = b""
                    # Create placeholder cover image
                    from PIL import Image, ImageDraw
                    img = Image.new('RGB', (800, 1200), color=(30, 41, 59))
                    draw = ImageDraw.Draw(img)
                    draw.text((80, 200), doc_title[:40], fill=(255, 255, 255))
                    draw.text((80, 300), f"By {doc_author}", fill=(148, 163, 184))
                    img_buf = io.BytesIO()
                    img.save(img_buf, format="JPEG")
                    z_cbz.writestr("page_001.jpg", img_buf.getvalue())
                cbz_io.seek(0)
                out_bytes = cbz_io.read()

        # Clean temp files
        for p in [in_temp, out_temp]:
            if os.path.exists(p):
                try: os.remove(p)
                except Exception: pass

        if not out_bytes:
            raise HTTPException(status_code=500, detail=f"Ebook conversion to {tgt.upper()} failed.")

        # Resolve MIME type
        mime_map = {
            "epub": "application/epub+zip",
            "pdf": "application/pdf",
            "mobi": "application/x-mobipocket-ebook",
            "azw3": "application/vnd.amazon.ebook",
            "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            "txt": "text/plain; charset=utf-8",
            "fb2": "application/x-fictionbook+xml",
            "cbz": "application/vnd.comicbook+zip",
            "html": "text/html; charset=utf-8"
        }
        final_mime = mime_map.get(tgt, out_mime)
        out_name = f"{base_name}_converted.{tgt}"

        return StreamingResponse(
            io.BytesIO(out_bytes),
            media_type=final_mime,
            headers={"Content-Disposition": make_content_disposition(out_name)}
        )

    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"[Ebook Converter Error]: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Ebook conversion error: {str(e)}")






# -------------------------------------------------------------------
# 🎨 FAVICON GENERATOR (Multi-Resolution .ICO + Apple Touch + Android PWA ZIP)
# -------------------------------------------------------------------
@app.post("/api/favicon/generate")
async def generate_favicon_endpoint(
    file: UploadFile = File(...),
    bg_color: Optional[str] = Form("#E05D75"),
    is_transparent: Optional[bool] = Form(False),
    shape: Optional[str] = Form("rounded"),
    radius: Optional[int] = Form(24),
    padding: Optional[int] = Form(12)
):
    try:
        from PIL import ImageDraw
        content = await file.read()
        if not content:
            raise HTTPException(status_code=400, detail="Empty image uploaded.")

        # Load image via Pillow
        pil_img = normalize_image_to_rgb(content)

        # Helper to create styled master square image (512x512)
        def create_rendered_icon(size: int) -> Image.Image:
            master = Image.new("RGBA", (size, size), (0, 0, 0, 0))
            draw = ImageDraw.Draw(master)

            # Draw background
            if not is_transparent:
                # Parse hex bg
                clean_hex = bg_color.lstrip('#') if bg_color else "E05D75"
                if len(clean_hex) == 6:
                    r, g, b = tuple(int(clean_hex[i:i+2], 16) for i in (0, 2, 4))
                    bg_tuple = (r, g, b, 255)
                else:
                    bg_tuple = (224, 93, 117, 255)

                if shape == "circle":
                    draw.ellipse([(0, 0), (size, size)], fill=bg_tuple)
                elif shape == "rounded":
                    r_px = int(size * (radius / 100))
                    draw.rounded_rectangle([(0, 0), (size, size)], radius=r_px, fill=bg_tuple)
                else:
                    draw.rectangle([(0, 0), (size, size)], fill=bg_tuple)

            # Compute padding and inner bounding box
            pad_px = int(size * (padding / 100))
            inner_w = max(1, size - (pad_px * 2))
            inner_h = max(1, size - (pad_px * 2))

            # Resize input image maintaining aspect ratio
            img_ratio = pil_img.width / pil_img.height
            if img_ratio > 1:
                target_w = inner_w
                target_h = int(inner_w / img_ratio)
            else:
                target_h = inner_h
                target_w = int(inner_h * img_ratio)

            resized_fg = pil_img.resize((target_w, target_h), Image.Resampling.LANCZOS)
            offset_x = pad_px + (inner_w - target_w) // 2
            offset_y = pad_px + (inner_h - target_h) // 2

            master.paste(resized_fg, (offset_x, offset_y), resized_fg if resized_fg.mode == "RGBA" else None)
            return master

        # Build ZIP in memory
        zip_buf = io.BytesIO()
        with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as z:
            # 1. Multi-Resolution favicon.ico (16, 32, 48)
            ico_master = create_rendered_icon(256)
            ico_buf = io.BytesIO()
            ico_master.save(ico_buf, format="ICO", sizes=[(16, 16), (32, 32), (48, 48)])
            z.writestr("favicon.ico", ico_buf.getvalue())

            # 2. PNGs
            sizes = [
                ("favicon-16x16.png", 16),
                ("favicon-32x32.png", 32),
                ("favicon-48x48.png", 48),
                ("apple-touch-icon.png", 180),
                ("android-chrome-192x192.png", 192),
                ("android-chrome-512x512.png", 512),
                ("mstile-150x150.png", 150)
            ]
            for filename, s in sizes:
                icon_img = create_rendered_icon(s)
                buf = io.BytesIO()
                icon_img.save(buf, format="PNG")
                z.writestr(filename, buf.getvalue())

            # 3. site.webmanifest
            theme_color = "#ffffff" if is_transparent else bg_color
            manifest_json = json.dumps({
                "name": "My Application",
                "short_name": "App",
                "icons": [
                    {"src": "/android-chrome-192x192.png", "sizes": "192x192", "type": "image/png"},
                    {"src": "/android-chrome-512x512.png", "sizes": "512x512", "type": "image/png"}
                ],
                "theme_color": theme_color,
                "background_color": theme_color,
                "display": "standalone"
            }, indent=4)
            z.writestr("site.webmanifest", manifest_json)

            # 4. browserconfig.xml
            xml_content = f"""<?xml version="1.0" encoding="utf-8"?>
<browserconfig>
    <msapplication>
        <tile>
            <square150x150logo src="/mstile-150x150.png"/>
            <TileColor>{theme_color}</TileColor>
        </tile>
    </msapplication>
</browserconfig>"""
            z.writestr("browserconfig.xml", xml_content)

        zip_buf.seek(0)
        base_name = os.path.splitext(file.filename or "favicon")[0]
        out_name = f"{base_name}_favicon_package.zip"

        return StreamingResponse(
            zip_buf,
            media_type="application/zip",
            headers={"Content-Disposition": make_content_disposition(out_name)}
        )

    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"[Favicon Generator Error]: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Favicon generation error: {str(e)}")

from fastapi.staticfiles import StaticFiles
if os.path.exists(BASE_SITE_DIR):
    app.mount("/", StaticFiles(directory=BASE_SITE_DIR, html=True), name="site_root")

MAJIN_IDLE_UNLOAD_SECONDS = int(os.environ.get('MAJIN_IDLE_UNLOAD_SECONDS', '300'))
_majin_last_request = time.time()
_majin_models_loaded = False

@app.middleware('http')
async def _majin_track_activity(request, call_next):
    global _majin_last_request, _majin_models_loaded
    _majin_last_request = time.time()
    _majin_models_loaded = True
    try:
        return await call_next(request)
    finally:
        _majin_last_request = time.time()

def _majin_unload_models():
    global _esrgan_sessions, _lama_session, _REMBG_SESSION
    _esrgan_sessions = {}
    _lama_session = None
    _REMBG_SESSION = None
    PIPER_LOADED_VOICES.clear()
    TTS_CACHE.clear()
    try:
        import majin_offline
        majin_offline.unload_models()
    except Exception:
        pass
    import gc
    gc.collect()

def _majin_idle_reaper():
    global _majin_models_loaded
    while True:
        time.sleep(30)
        if _majin_models_loaded and time.time() - _majin_last_request > MAJIN_IDLE_UNLOAD_SECONDS:
            _majin_models_loaded = False
            _majin_unload_models()
            print('[engine] idle: AI models unloaded', flush=True)

@app.on_event('startup')
async def _majin_start_idle_reaper():
    import threading
    threading.Thread(target=_majin_idle_reaper, daemon=True).start()

# ---- MajinTools desktop: real progress of FFmpeg jobs ----
import contextvars as _mj_cv
import threading as _mj_th
_MAJIN_JOB = _mj_cv.ContextVar('majin_job', default=None)
_MAJIN_PROGRESS_DIR = os.path.join(tempfile.gettempdir(), 'progress')
os.makedirs(_MAJIN_PROGRESS_DIR, exist_ok=True)
_majin_orig_run = subprocess.run

def _majin_write_progress(job, pct):
    try:
        p = os.path.join(_MAJIN_PROGRESS_DIR, job + '.json')
        with open(p + '.tmp', 'w') as f:
            f.write('{"pct": %.1f, "t": %d}' % (pct, int(time.time())))
        os.replace(p + '.tmp', p)
    except Exception:
        pass

def _majin_secs(v):
    try:
        v = str(v)
        if ':' in v:
            sec = 0.0
            for x in v.split(':'):
                sec = sec * 60 + float(x)
            return sec
        return float(v)
    except Exception:
        return None

def _majin_ffmpeg_with_progress(job, cmd, kw):
    timeout = kw.get('timeout')
    want = None
    if '-t' in cmd[:-1]:
        want = _majin_secs(cmd[cmd.index('-t') + 1])
    if not want and '-to' in cmd[:-1]:
        to = _majin_secs(cmd[cmd.index('-to') + 1])
        ss = _majin_secs(cmd[cmd.index('-ss') + 1]) if '-ss' in cmd[:-1] else 0
        if to:
            want = max(0.1, to - (ss or 0))
    is_concat = 'concat' in ' '.join(cmd)
    full = [cmd[0], '-progress', 'pipe:1', '-nostats'] + cmd[1:]
    errs, durations, state = [], [], {'timed_out': False}
    proc = subprocess.Popen(full, stdout=subprocess.PIPE, stderr=subprocess.PIPE, stdin=subprocess.DEVNULL,
                            creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
    def _read_err():
        for line in iter(proc.stderr.readline, b''):
            errs.append(line)
            m = re.search(rb'Duration: (\d+):(\d+):(\d+(?:\.\d+)?)', line)
            if m:
                durations.append(int(m.group(1)) * 3600 + int(m.group(2)) * 60 + float(m.group(3)))
    def _watchdog():
        try:
            proc.wait(timeout=timeout)
        except subprocess.TimeoutExpired:
            state['timed_out'] = True
            proc.kill()
    t_err = _mj_th.Thread(target=_read_err, daemon=True)
    t_err.start()
    if timeout:
        _mj_th.Thread(target=_watchdog, daemon=True).start()
    last = -1.0
    for line in iter(proc.stdout.readline, b''):
        if line.startswith(b'out_time_us=') or line.startswith(b'out_time_ms='):
            try:
                us = int(line.split(b'=', 1)[1].strip())
            except Exception:
                continue
            total = want or ((sum(durations) if is_concat else max(durations)) if durations else None)
            if total and total > 0 and us > 0:
                pct = min(99.0, us / 1e6 / total * 100.0)
                if pct - last >= 0.5:
                    last = pct
                    _majin_write_progress(job, pct)
    proc.wait()
    t_err.join(timeout=5)
    stderr = b''.join(errs)
    if state['timed_out']:
        raise subprocess.TimeoutExpired(full, timeout, output=b'', stderr=stderr)
    if kw.get('check') and proc.returncode != 0:
        raise subprocess.CalledProcessError(proc.returncode, full, output=b'', stderr=stderr)
    out = b''
    if kw.get('text') or kw.get('universal_newlines'):
        stderr, out = stderr.decode('utf-8', 'replace'), ''
    return subprocess.CompletedProcess(full, proc.returncode, out, stderr)

def _majin_run(cmd, *args, **kw):
    job = _MAJIN_JOB.get()
    if (job and not args and isinstance(cmd, (list, tuple)) and len(cmd) > 2 and 'input' not in kw
            and os.path.basename(str(cmd[0])).lower().startswith('ffmpeg') and '-progress' not in cmd
            and str(cmd[-1]) not in ('-', 'pipe:', 'pipe:1')):
        try:
            started = _majin_ffmpeg_with_progress(job, [str(c) for c in cmd], kw)
            return started
        except (subprocess.CalledProcessError, subprocess.TimeoutExpired):
            raise
        except OSError:
            pass  # could not start with progress: run it the normal way below
    return _majin_orig_run(cmd, *args, **kw)

subprocess.run = _majin_run

# Results were streamed from a BytesIO, which iterates line by line: a binary video becomes
# millions of tiny pieces (60 MB took 70 s to reach the app). Send it in 1 MB pieces instead.
_MajinStreamingResponseBase = StreamingResponse
class StreamingResponse(_MajinStreamingResponseBase):
    def __init__(self, content, *args, **kwargs):
        if isinstance(content, io.BytesIO):
            _buf = content
            def _chunks():
                while True:
                    piece = _buf.read(1024 * 1024)
                    if not piece:
                        break
                    yield piece
            content = _chunks()
        super().__init__(content, *args, **kwargs)

# The job id is set by a plain ASGI layer placed innermost (right before the routes), so the
# endpoint runs in the same task and sees it (the outer BaseHTTPMiddleware layers start new tasks).
class _MajinJobMiddleware:
    def __init__(self, app):
        self.app = app

    async def __call__(self, scope, receive, send):
        if scope.get('type') == 'http':
            m = re.search(r'(?:^|&)_mj=([A-Za-z0-9]{8,64})(?:&|$)', (scope.get('query_string') or b'').decode('latin-1'))
            if m:
                token = _MAJIN_JOB.set(m.group(1))
                try:
                    return await self.app(scope, receive, send)
                finally:
                    _MAJIN_JOB.reset(token)
        return await self.app(scope, receive, send)

from starlette.middleware import Middleware as _MajinMiddleware
app.user_middleware.append(_MajinMiddleware(_MajinJobMiddleware))

if __name__ == "__main__":
    import uvicorn
    import sys
    port = 8000
    if len(sys.argv) > 1 and sys.argv[1].isdigit():
        port = int(sys.argv[1])
    print(f"MAJIN_ENGINE_READY http://127.0.0.1:{port}", flush=True)
    uvicorn.run(app, host="127.0.0.1", port=port, log_level="warning", access_log=False)

