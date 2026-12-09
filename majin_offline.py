"""
MajinTools offline replacements for the online services used by the MajinCode backend.

- transcribe_wav(): Google Speech Recognition -> faster-whisper "base" (CPU, int8)
- translate_texts(): Google Translate -> Mozilla Firefox Translations models (MPL-2.0), run by the
  app itself (src/translation/bergamotWorker.js) and reached through MAJIN_TRANSLATE_URL.

Models live in MAJIN_ENGINE_DATA (see server.py): whisper-base/, mozilla-translate/.
"""
import os
import re
import threading

ENGINE_DIR = os.path.dirname(os.path.abspath(__file__))
ENGINE_DATA = os.environ.get("MAJIN_ENGINE_DATA") or os.path.join(ENGINE_DIR, "data")
CPU_THREADS = max(1, (os.cpu_count() or 2))

_lock = threading.Lock()
_whisper = None


def unload_models():
    """Release Whisper so an idle engine gives RAM back to the system.
    (The translator runs in the app and frees itself after 5 idle minutes.)"""
    global _whisper
    with _lock:
        _whisper = None


# ---------------------------------------------------------------------------
# Speech to text
# ---------------------------------------------------------------------------
def _get_whisper():
    global _whisper
    with _lock:
        if _whisper is None:
            from faster_whisper import WhisperModel
            _whisper = WhisperModel(os.path.join(ENGINE_DATA, "whisper-base"), device="cpu",
                                    compute_type="int8", cpu_threads=CPU_THREADS)
    return _whisper


def _load_audio_16k(path):
    """Decode any audio file to 16 kHz mono float32 with the bundled FFmpeg (no PyAV)."""
    import subprocess
    import numpy as np
    ffmpeg = os.environ.get("MAJIN_FFMPEG") or "ffmpeg"
    proc = subprocess.run([ffmpeg, "-nostdin", "-i", path, "-vn", "-ac", "1", "-ar", "16000", "-f", "f32le", "-"],
                          stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                          creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    if proc.returncode != 0:
        raise RuntimeError(proc.stderr.decode("utf-8", "ignore")[-300:])
    return np.frombuffer(proc.stdout, dtype=np.float32).copy()


def transcribe_wav(wav_path, lang="auto"):
    """Returns the transcript of a WAV file (or None when nothing was recognised)."""
    code = (lang or "auto").split("-")[0].lower()
    model = _get_whisper()
    segments, _info = model.transcribe(
        _load_audio_16k(wav_path),
        language=None if code in ("", "auto") else code,
        beam_size=5,
        vad_filter=True,
    )
    text = " ".join(s.text.strip() for s in segments).strip()
    return text or None


# ---------------------------------------------------------------------------
# Translation
# ---------------------------------------------------------------------------
TRANSLATE_URL = os.environ.get("MAJIN_TRANSLATE_URL", "")
TRANSLATE_TOKEN = os.environ.get("MAJIN_TRANSLATE_TOKEN", "")
# The 17 languages of the Translate PDF tool. Each has a Mozilla model to and from English;
# other pairs pivot through English (done by the app's translator).
SUPPORTED_LANGS = ("en", "pt", "es", "fr", "de", "it", "nl", "pl", "ru", "zh", "ja", "ko", "ar", "hi", "tr", "sv", "uk")
_ALIASES = {"zh-cn": "zh", "zh-hans": "zh", "zh-sg": "zh", "zh-tw": "zh", "zh-hant": "zh", "zh-hk": "zh"}
_REQUEST_BATCH = 200  # pieces per request to the app


def _norm(code):
    c = (code or "auto").strip().lower().replace("_", "-")
    if c == "auto":
        return c
    c = _ALIASES.get(c, c)
    return c.split("-")[0]


def _detect(texts):
    """Most likely source language among the supported ones (English when unsure)."""
    sample = " ".join(t for t in texts if t and t.strip())[:3000]
    try:
        from langdetect import detect_langs, DetectorFactory
        DetectorFactory.seed = 0
        for guess in detect_langs(sample):
            code = _norm(guess.lang)
            if code in SUPPORTED_LANGS:
                return code
    except Exception:
        pass
    return "en"


def _post_translate(src, tgt, pieces):
    import json
    import urllib.request
    if not TRANSLATE_URL:
        raise RuntimeError("The offline translator is not available.")
    body = json.dumps({"from": src, "to": tgt, "texts": pieces}).encode("utf-8")
    req = urllib.request.Request(TRANSLATE_URL, data=body, method="POST",
                                 headers={"Content-Type": "application/json", "X-Majin-Token": TRANSLATE_TOKEN})
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))  # loopback only, never a proxy
    with opener.open(req, timeout=3600) as resp:
        out = json.loads(resp.read().decode("utf-8"))["texts"]
    if len(out) != len(pieces):
        raise RuntimeError("The offline translator returned an unexpected result.")
    return out


_SENT_SPLIT = re.compile(r"(?<=[.!?。！？])\s+")


def _segments(text, max_chars=400):
    """Split one line into translation-sized pieces (sentences, then hard cuts)."""
    parts = []
    for sent in _SENT_SPLIT.split(text):
        while len(sent) > max_chars:
            cut = sent.rfind(" ", 0, max_chars)
            cut = cut if cut > 50 else max_chars
            parts.append(sent[:cut])
            sent = sent[cut:].lstrip()
        if sent:
            parts.append(sent)
    return parts


def translate_texts(texts, source_lang="auto", target_lang="pt"):
    """Same contract as the site's universal_batch_translate: list in, list out, same length."""
    if not texts:
        return []
    texts = ["" if t is None else str(t) for t in texts]
    tl = _norm(target_lang)
    sl = _norm(source_lang)
    if sl == "auto":
        sl = _detect(texts)
    if sl not in SUPPORTED_LANGS:
        sl = "en"
    if tl not in SUPPORTED_LANGS or sl == tl:
        return list(texts)

    # Flatten: every non-empty line -> segments, remembering how to rebuild
    pieces = []          # source strings to translate
    layout = []          # per text: list of lines; each line = (prefix_ws, [piece idx], suffix_ws) or raw str
    for t in texts:
        lines_layout = []
        for line in t.split("\n"):
            stripped = line.strip()
            if not stripped or not re.search(r"\w", stripped):
                lines_layout.append(line)
                continue
            lead = line[: len(line) - len(line.lstrip())]
            trail = line[len(line.rstrip()):]
            idxs = []
            for seg in _segments(stripped):
                idxs.append(len(pieces))
                pieces.append(seg)
            lines_layout.append((lead, idxs, trail))
        layout.append(lines_layout)

    out = []
    for i in range(0, len(pieces), _REQUEST_BATCH):
        chunk = pieces[i:i + _REQUEST_BATCH]
        done = _post_translate(sl, tl, chunk)
        out.extend((d or "").strip() or c for d, c in zip(done, chunk))

    rebuilt = []
    for lines_layout in layout:
        lines = []
        for item in lines_layout:
            if isinstance(item, str):
                lines.append(item)
            else:
                lead, idxs, trail = item
                lines.append(lead + " ".join(out[k] for k in idxs) + trail)
        rebuilt.append("\n".join(lines))
    return rebuilt
