import asyncio
import base64
import csv
from datetime import date, datetime, timedelta
import io
import json
import math
import os
from pathlib import Path
import random
import re
import shutil
import subprocess
import time
import wave
from zoneinfo import ZoneInfo

from google.auth.transport.requests import Request
from google.oauth2 import service_account
from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload
import httpx
import openpyxl

try:
    from pypinyin import Style as PinyinStyle, lazy_pinyin
except ImportError:
    PinyinStyle = None
    lazy_pinyin = None

# --- Configuration ---
MODEL_NAME = (
    os.environ.get("POLYGLOT_MODEL", "").strip()
    or os.environ.get("SOL_MODEL", "").strip()
    or "gpt-6.2-sol"
)
ZH_MODEL_NAME = (
    os.environ.get("POLYGLOT_ZH_MODEL", "").strip()
    or "qwen4-max"
)
DASHSCOPE_BASE_URL = (
    os.environ.get("DASHSCOPE_BASE_URL", "https://dashscope-intl.aliyuncs.com/compatible-mode/v1").strip().rstrip("/")
    or "https://dashscope-intl.aliyuncs.com/compatible-mode/v1"
)
_TTS_PROVIDER_ALIASES = {
    "inworld_tts_2": "inworld-tts-2",
    "inworld_tts_2_flash": "inworld-tts-2-flash",
    "inworld_tts2": "inworld-tts-2",
    "inworld_tts2_flash": "inworld-tts-2-flash",
    "qwen_audio_3_1_tts_flash": "qwen-audio-3.1-tts-flash",
    "qwen_audio_3.1_tts_flash": "qwen-audio-3.1-tts-flash",
}
VALID_TTS_PROVIDERS = {
    "chirp3_hd",
    "inworld-tts-2",
    "inworld-tts-2-flash",
    "eleven_v4",
    "eleven_v4_turbo",
    "qwen-audio-3.1-tts-flash",
}
def _parse_bool(raw_val: str, default: bool = False) -> bool:
    val = (raw_val or "").strip().lower()
    if not val:
        return default
    return val in ("1", "true", "yes", "on")


# Mandarin is enabled by default; set ENABLE_MANDARIN=false to deactivate it.
ENABLE_MANDARIN = _parse_bool(os.environ.get("ENABLE_MANDARIN", "true"), default=True)
ENABLE_MANDARIN_VERBS = _parse_bool(os.environ.get("ENABLE_MANDARIN_VERBS", "true"), default=True)
ENABLE_MANDARIN_VERBS_POLYGLOT = _parse_bool(os.environ.get("ENABLE_MANDARIN_VERBS_POLYGLOT", "true"), default=True)
VERBS_BATCH_SIZE = max(1, int(os.environ.get("VERBS_BATCH_SIZE", "50")))
VERBS_TSV_FILENAME = os.environ.get("VERBS_TSV_FILENAME", "").strip()

LANG_ORDER = ("en", "fr", "es", "el", "zh") if ENABLE_MANDARIN else ("en", "fr", "es", "el")
ACTIVE_TTS_LANGS = tuple(
    dict.fromkeys(list(LANG_ORDER) + (["en", "zh"] if ENABLE_MANDARIN_VERBS else []))
)
LANG_BADGES = {"en": "EN", "fr": "FR", "es": "MX", "el": "EL", "zh": "ZH"}


def _resolve_tts_provider(raw_val: str, empty_default: str, same_target: str) -> str:
    val = (raw_val or "").strip().lower()
    if not val:
        val = empty_default
    elif val in ("same", "default"):
        val = same_target
    return _TTS_PROVIDER_ALIASES.get(val, val)


TTS_PROVIDER = _resolve_tts_provider(
    os.environ.get("TTS_PROVIDER", "chirp3_hd"),
    empty_default="chirp3_hd",
    same_target="chirp3_hd",
)
# Per-language TTS routing:
# - English (en), French (fr), Mexican Spanish (es), and Greek (el) default to Google Chirp 3 HD
# - Mandarin (zh) defaults to Alibaba Qwen-Audio 3.1 TTS Flash (Singapore)
# (set TTS_PROVIDER_EL=same or TTS_PROVIDER_ZH=same to follow TTS_PROVIDER).
_ALL_LANG_TTS_PROVIDERS = {
    "en": _resolve_tts_provider(os.environ.get("TTS_PROVIDER_EN", ""), TTS_PROVIDER, TTS_PROVIDER),
    "fr": _resolve_tts_provider(os.environ.get("TTS_PROVIDER_FR", ""), TTS_PROVIDER, TTS_PROVIDER),
    "es": _resolve_tts_provider(os.environ.get("TTS_PROVIDER_ES", ""), TTS_PROVIDER, TTS_PROVIDER),
    "el": _resolve_tts_provider(os.environ.get("TTS_PROVIDER_EL", ""), "chirp3_hd", TTS_PROVIDER),
    "zh": _resolve_tts_provider(os.environ.get("TTS_PROVIDER_ZH", ""), "qwen-audio-3.1-tts-flash", TTS_PROVIDER),
}
LANG_TTS_PROVIDERS = {k: _ALL_LANG_TTS_PROVIDERS[k] for k in ACTIVE_TTS_LANGS}

DEFAULT_START_DATE = "2026-11-27"  # Day 1 (reset to beginning of spreadsheet)
BATCH_SIZE = max(1, int((os.environ.get("BATCH_SIZE") or "5").strip() or "5"))
NUM_BATCHES = max(1, min(4, int((os.environ.get("NUM_BATCHES") or "1").strip() or "1")))
SENTENCE_OFFSET = int((os.environ.get("SENTENCE_OFFSET") or "0").strip() or "0")
DEFAULT_WEEKEND_HALF_START_DATE = "2026-11-29"
WEEKEND_HALF_ENABLED = _parse_bool(os.environ.get("WEEKEND_HALF_ENABLED", "true"), default=True)
WEEKEND_HALF_START_DATE = date.fromisoformat(
    os.environ.get("WEEKEND_HALF_START_DATE", DEFAULT_WEEKEND_HALF_START_DATE).strip() or DEFAULT_WEEKEND_HALF_START_DATE
)
# Spaced-repetition Polyglot mode:
# - Adds 1 new 5-sentence batch every day (including weekends when POLYGLOT_WEEKEND_FULL=true)
# - Automatically re-surfaces prior new batches on Day 3 (+2), Day 6 (+5), and Day 10 (+9)
#   so from Day 10 onward each day shows 4 batches of 5 sentences (1 new + 3 old) at $0 extra API cost.
DEFAULT_SRS_START_DATE = "2026-12-04"
SRS_START_DATE = date.fromisoformat(
    os.environ.get("SRS_START_DATE", DEFAULT_SRS_START_DATE).strip() or DEFAULT_SRS_START_DATE
)
LEGACY_BATCH_SIZE = max(1, int((os.environ.get("LEGACY_BATCH_SIZE") or "10").strip() or "10"))
LEGACY_NUM_BATCHES = max(1, int((os.environ.get("LEGACY_NUM_BATCHES") or "2").strip() or "2"))
POLYGLOT_WEEKEND_FULL = _parse_bool(os.environ.get("POLYGLOT_WEEKEND_FULL", "true"), default=True)


def _parse_review_offsets(raw_val: str) -> tuple[int, ...]:
    cleaned = (raw_val or "").strip().lower()
    if cleaned in ("none", "off", "false", "0"):
        return ()
    raw_src = raw_val if cleaned else "2,5,9"
    vals: list[int] = []
    for tok in re.split(r"[,;\s]+", raw_src.strip()):
        if not tok:
            continue
        n = int(tok)
        if n >= 1 and n not in vals:
            vals.append(n)
    return tuple(sorted(vals))


SRS_REVIEW_OFFSETS = _parse_review_offsets(os.environ.get("SRS_REVIEW_OFFSETS", "2,5,9"))
PAUSE_SEC = float(os.environ.get("PAUSE_SEC", "1.0"))
SENTENCE_REPEATS = max(1, int(os.environ.get("SENTENCE_REPEATS", "1")))
TRANSLATION_REPEATS = max(1, min(5, int(os.environ.get("TRANSLATION_REPEATS", "1"))))
HISTORY_DAYS = max(1, int(os.environ.get("HISTORY_DAYS", "7")))

MAX_TRANSLATION_RETRIES = 3
CHIRP_TTS_CONCURRENCY = max(1, int(os.environ.get("CHIRP_TTS_CONCURRENCY", "3")))
CHIRP_TTS_RPM = max(10, int(os.environ.get("CHIRP_TTS_RPM", "150")))  # Stay safely below Google Chirp 3 HD's 200 req/min quota
ELEVEN_TTS_CONCURRENCY = max(1, int(os.environ.get("ELEVEN_TTS_CONCURRENCY", "2")))  # Keeps 1 slot of headroom below ElevenLabs' 3-concurrent-request limit
ELEVEN_SLOT_COOLDOWN_SEC = float(os.environ.get("ELEVEN_SLOT_COOLDOWN_SEC", "0.2"))
INWORLD_TTS_CONCURRENCY = max(1, int(os.environ.get("INWORLD_TTS_CONCURRENCY", "4")))  # Keeps 1 slot of headroom below Inworld On-Demand's 5-concurrent-request limit
INWORLD_SLOT_COOLDOWN_SEC = float(os.environ.get("INWORLD_SLOT_COOLDOWN_SEC", "0.1"))
INWORLD_INSTRUCTION = os.environ.get("INWORLD_INSTRUCTION", "").strip()
INWORLD_DELIVERY_MODE = os.environ.get("INWORLD_DELIVERY_MODE", "").strip().upper()
QWEN_TTS_CONCURRENCY = max(1, int(os.environ.get("QWEN_TTS_CONCURRENCY", "2")))
QWEN_TTS_SLOT_COOLDOWN_SEC = float(os.environ.get("QWEN_TTS_SLOT_COOLDOWN_SEC", "0.45"))
QWEN_TTS_VOICE_ROTATION = (
    os.environ.get("QWEN_TTS_VOICE_ROTATION", "sentence").strip().lower() or "sentence"
)
DEFAULT_QWEN_ZH_INSTRUCTION = (
    "用清晰沉稳的播客旁白语气朗读，吐字清楚，节奏平稳自然。"
)
QWEN_TTS_INSTRUCTION_ZH = (
    os.environ.get("QWEN_TTS_INSTRUCTION_ZH", "").strip() or DEFAULT_QWEN_ZH_INSTRUCTION
)
SAMPLE_RATE = 24000
BYTES_PER_SEC = SAMPLE_RATE * 2  # 16-bit mono PCM

DOCS_DIR = Path("docs")
DAYS_DIR = DOCS_DIR / "days"
HISTORY_JSON = DOCS_DIR / "history.json"
SRS_POOL_JSON = DOCS_DIR / "srs_pool.json"
ARTIFACTS_DIR = Path("artifacts")
TMP_WAV = Path("tmp_batch.wav")

# Google Cloud Chirp 3: HD MALE voices (1M free characters/month)
# Other official Chirp 3 HD male personas: Achird, Algenib, Algieba, Alnilam,
# Iapetus, Puck, Rasalgethi, Sadachbia, Sadaltager, Schedar, Umbriel, Zubenelgenubi
CHIRP_VOICES = {
    "en": {"languageCode": "en-US", "name": "en-US-Chirp3-HD-Charon", "speed": 1.0},
    "fr": {"languageCode": "fr-FR", "name": "fr-FR-Chirp3-HD-Orus", "speed": 1.0},
    "es": {"languageCode": "es-US", "name": "es-US-Chirp3-HD-Fenrir", "speed": 1.0},
    "el": {"languageCode": "el-GR", "name": "el-GR-Chirp3-HD-Enceladus", "speed": 1.0},
    "zh": {"languageCode": "cmn-CN", "name": "cmn-CN-Chirp3-HD-Alnilam", "speed": 1.0},
}

# Inworld Realtime TTS-2 / Flash MALE voices (cross-lingual across 200+ locales with
# explicit BCP-47 language tags; override via GitHub Actions Variables
# INWORLD_VOICE_EN / _FR / _ES / _EL with any system, designed, or cloned voiceId).
INWORLD_VOICES = {
    "en": {
        "voice_id": os.environ.get("INWORLD_VOICE_EN", "").strip() or "Dennis",
        "language": "en-US",
        "speed": 1.0,
        "instruction": "Speak clearly and naturally in relaxed, everyday conversational American English.",
    },
    "fr": {
        "voice_id": os.environ.get("INWORLD_VOICE_FR", "").strip() or "Alain",
        "language": "fr-FR",
        "speed": 1.0,
        "instruction": "Speak clearly and naturally in everyday conversational French.",
    },
    "es": {
        "voice_id": os.environ.get("INWORLD_VOICE_ES", "").strip() or "Miguel",
        "language": "es-MX",
        "speed": 1.0,
        "instruction": "Speak clearly and naturally in everyday conversational Mexican Spanish.",
    },
    "el": {
        "voice_id": os.environ.get("INWORLD_VOICE_EL", "").strip() or "Arthur",
        "language": "el-GR",
        "speed": 1.0,
        "instruction": "Speak clearly and naturally in everyday conversational Modern Greek.",
    },
    "zh": {
        "voice_id": os.environ.get("INWORLD_VOICE_ZH", "").strip() or "Yichen",
        "language": "zh-CN",
        "speed": 1.0,
        "instruction": "Speak clearly and naturally in everyday conversational Mandarin Chinese.",
    },
}

# ElevenLabs v4 / v4 Turbo MALE voices (defaults use built-in multilingual male voices;
# override via GitHub Actions Variables ELEVEN_VOICE_EN / _FR / _ES / _EL with native
# Voice Library IDs for Mexican Spanish, French, and Modern Greek accents).
ELEVEN_VOICES = {
    "en": {
        "voice_id": os.environ.get("ELEVEN_VOICE_EN", "").strip() or "nPczCjzI2devNBz1zQrb",  # Brian (male)
        "lang": "en",
        "speed": 1.0,
    },
    "fr": {
        "voice_id": os.environ.get("ELEVEN_VOICE_FR", "").strip() or "JBFqnCBsd6RMkjVDRZzb",  # George (male)
        "lang": "fr",
        "speed": 1.0,
    },
    "es": {
        "voice_id": os.environ.get("ELEVEN_VOICE_ES", "").strip() or "iP95p4xoKVk53GoZ742B",  # Chris (male)
        "lang": "es",
        "speed": 1.0,
    },
    "el": {
        "voice_id": os.environ.get("ELEVEN_VOICE_EL", "").strip() or "onwK4e9ZLuTAKqWW03F9",  # Daniel (male)
        "lang": "el",
        "speed": 1.0,
    },
    "zh": {
        "voice_id": os.environ.get("ELEVEN_VOICE_ZH", "").strip() or "pqHfZKP75CvOlQylNhV4",  # Bill (male)
        "lang": "zh",
        "speed": 1.0,
    },
}

MODEL_PRICING_PER_M = {
    "gpt-6.2-sol": (1.75, 1.75, 0.175, 10.00),
    "qwen4-max": (1.50, 1.50, 0.075, 4.50),
    "claude-fable-5-2": (5.00, 6.25, 0.50, 25.00),
    "claude-sonnet-5-5": (3.00, 3.75, 0.30, 15.00),
}

# Alibaba Qwen-Audio 3.1 TTS Flash (Singapore) Mandarin voices:
# Default uses the Singapore male voice only (xunanchuan_v3.1) with narrator instruction steering.
# Override via QWEN_TTS_VOICES_ZH (comma-separated) if you ever want to re-enable multi-voice rotation.
QWEN_AUDIO_31_VOICE_GENDERS = {
    "xunanchuan_v3.1": "M",
    "longanhuan_v3.1": "F",
    "longanlingxin_v3.1": "F",
    "longanfengyue_v3.1": "F",
}
QWEN_AUDIO_31_ZH_DEFAULT_VOICES = (
    "xunanchuan_v3.1",     # Male (narrator)
)


def _parse_qwen_zh_voices() -> tuple[str, ...]:
    raw = os.environ.get("QWEN_TTS_VOICES_ZH", "").strip()
    if not raw:
        return QWEN_AUDIO_31_ZH_DEFAULT_VOICES
    parsed = tuple(v.strip() for v in raw.split(",") if v.strip())
    return parsed or QWEN_AUDIO_31_ZH_DEFAULT_VOICES


QWEN_AUDIO_31_ZH_VOICES = _parse_qwen_zh_voices()

# Pricing for qwen-audio-3.1-tts-flash in Singapore (USD per 1M tokens): (input, output)
QWEN_AUDIO_31_TTS_FLASH_PRICING_PER_M = (0.23, 1.87)

# Estimated TTS rate per 1,000 characters (USD); Chirp 3 HD has 1M free chars/mo ($0 within free tier).
# qwen-audio-3.1-tts-flash uses exact token billing when token usage is returned (fallback ~$4.50/1M chars).
TTS_RATE_PER_1K = {
    "chirp3_hd": 0.0,
    "inworld-tts-2-flash": 0.015,      # On-Demand $15 / 1M chars
    "inworld-tts-2": 0.025,            # On-Demand $25 / 1M chars
    "eleven_v4_turbo": 0.04,
    "eleven_v4": 0.08,
    "qwen-audio-3.1-tts-flash": 0.0045,  # Fallback estimate only; exact token cost used when reported
}

# Dialect & script guardrails
VOSOTROS_RE = re.compile(
    r"\b(vosotros|vosotras|vuestro|vuestra|vuestros|vuestras|os|"
    r"sois|vais|dais|veis|estáis|habéis|tenéis|hacéis|podéis)\b",
    re.IGNORECASE,
)
GREEK_LETTER_RE = re.compile(r"[\u0370-\u03ff]")
LATIN_LETTER_RE = re.compile(r"[A-Za-z]")
POLYTONIC_RE = re.compile(r"[\u1f00-\u1fff]")
CJK_RE = re.compile(r"[\u4e00-\u9fff]")
PINYIN_TONE_RE = re.compile(r"[āáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜĀÁǍÀĒÉĚÈĪÍǏÌŌÓǑÒŪÚǓÙǕǗǙǛ]")
LATIN_WORD_RE = re.compile(r"\b[A-Za-z]?[a-z]{2,}\b")
DIGIT_RE = re.compile(r"\d")

TRANSLATION_SCHEMA = {
    "type": "object",
    "properties": {
        "items": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "fr": {"type": "string"},
                    "es": {"type": "string"},
                    "el": {"type": "string"},
                },
                "required": ["fr", "es", "el"],
                "additionalProperties": False,
            },
        }
    },
    "required": ["items"],
    "additionalProperties": False,
}

ZH_TRANSLATION_SCHEMA = {
    "type": "object",
    "properties": {
        "items": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "zh": {"type": "string"},
                    "pinyin": {"type": "string"},
                    "gloss": {"type": "string"},
                },
                "required": ["zh", "pinyin", "gloss"],
                "additionalProperties": False,
            },
        }
    },
    "required": ["items"],
    "additionalProperties": False,
}

HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<meta name="theme-color" content="#111111">
<meta http-equiv="Cache-Control" content="no-cache, no-store, must-revalidate">
<title>Daily Polyglot Drill</title>
<style>
  * { box-sizing: border-box; }
  body { font-family: system-ui, -apple-system, sans-serif; background: #111; color: #f3f3f3;
         max-width: 680px; margin: 0 auto; padding: 14px 14px 36px; }
  .meta { font-size: 0.82rem; color: #8e8e93; text-align: center; margin-bottom: 10px; }
  .day-bar { display: flex; align-items: center; justify-content: center; gap: 8px;
             flex-wrap: wrap; margin-bottom: 12px; }
  .day-bar label { font-size: 0.86rem; color: #aaa; font-weight: 600; }
  .day-bar select { background: #1d1d1f; color: #fff; border: 1px solid #3a3a3d;
                    border-radius: 10px; padding: 7px 10px; font-size: 0.9rem;
                    max-width: 100%; }
  .today-btn { background: #1e3a5f; color: #fff; border: 1px solid #60a5fa;
               border-radius: 10px; padding: 7px 11px; font-size: 0.84rem;
               font-weight: 600; cursor: pointer; }
  .today-btn[hidden] { display: none; }
  .tabs { display: grid; grid-template-columns: repeat(auto-fit, minmax(140px, 1fr));
          gap: 10px; margin-bottom: 14px; }
  .tab { background: #1d1d1f; color: #ccc; border: 1px solid #333; border-radius: 12px;
         padding: 10px; font-size: 0.95rem; font-weight: 600; cursor: pointer; text-align: center; }
  .tab span { display: block; font-size: 0.76rem; font-weight: 400; color: #8e8e93; margin-top: 2px; }
  .tab.active { background: #1e3a5f; border-color: #60a5fa; color: #fff; }
  .tab.active span { color: #bfdbfe; }
  .card { background: #1a1a1d; border-radius: 16px; padding: 14px; margin-bottom: 14px; }
  .counter { font-size: 0.8rem; color: #8e8e93; text-align: center; margin-bottom: 10px; }
  .lang-row { display: flex; align-items: baseline; gap: 10px; padding: 10px 12px;
              border-radius: 10px; border: 1px solid transparent; margin-bottom: 8px;
              background: #222226; transition: background 0.12s, border-color 0.12s; }
  .lang-row:last-child { margin-bottom: 0; }
  .lang-row.speaking { background: #1e3a5f; border-color: #60a5fa; }
  .lang-row.hidden .lang-text { opacity: 0; }
  .lang-row.skipped { display: none; }
  .badge { flex-shrink: 0; font-size: 0.7rem; font-weight: 700; letter-spacing: 0.04em;
           padding: 3px 6px; border-radius: 6px; background: #333; color: #bbb; width: 34px;
           text-align: center; }
  .lang-row.speaking .badge { background: #60a5fa; color: #0a192f; }
  .lang-content { display: flex; flex-direction: column; gap: 3px; min-width: 0; }
  .lang-text { font-size: 1.12rem; line-height: 1.38; font-weight: 500; color: #f3f3f3;
               transition: opacity 0.12s ease; }
  .pinyin-text, .gloss-text { font-size: 0.88rem; line-height: 1.32; font-weight: 400; color: #a1a1aa;
                 transition: opacity 0.12s ease; }
  #row-fr .lang-text { color: #93c5fd; }
  #row-es .lang-text { color: #fde68a; }
  #row-el .lang-text { color: #86efac; }
  #row-zh { align-items: flex-start; }
  #row-zh .badge { margin-top: 32px; }
  #row-zh .lang-text { color: #fca5a5; font-size: 4.48rem; line-height: 1.22; overflow-wrap: anywhere; }
  .lang-row.speaking .lang-text { color: #ffffff; font-weight: 600; }
  .lang-row.speaking .pinyin-text, .lang-row.speaking .gloss-text { color: #dbeafe; }
  .lang-row.hidden .pinyin-text, .lang-row.hidden .gloss-text { opacity: 0; }
  .pinyin-hidden .pinyin-text, .pinyin-hidden .gloss-text { display: none; }
  .play-btn { width: 100%; padding: 12px; margin-bottom: 10px; border-radius: 12px;
              border: 1px solid #3b82f6; background: #1e3a5f; color: #fff;
              font-size: 1rem; font-weight: 600; cursor: pointer; }
  .play-btn.playing { background: #26262a; border-color: #555; color: #e5e7eb; }
  audio { width: 100%; margin-bottom: 12px; }
  .controls { display: flex; gap: 10px 16px; justify-content: center; align-items: center;
              flex-wrap: wrap; font-size: 0.9rem; color: #ccc; margin-bottom: 16px; }
  .controls label { display: inline-flex; align-items: center; gap: 6px; }
  .controls label[hidden] { display: none; }
  .controls label.disabled { opacity: 0.45; }
  select { background: #222; color: #fff; border: 1px solid #444;
           border-radius: 6px; padding: 4px 8px; font-size: 0.9rem; }
  select:disabled { opacity: 0.45; }
  .baked-note { font-size: 0.78rem; color: #93c5fd; }
  .list { display: flex; flex-direction: column; gap: 6px; }
  .item { padding: 11px 13px; border-radius: 10px; background: #18181a;
          cursor: pointer; font-size: 0.92rem; color: #aaa; }
  .item.active { background: #1e3a5f; color: #fff; }
  .mode-switch { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; margin-bottom: 12px; }
  .mode-btn { background: #1d1d1f; color: #bbb; border: 1px solid #333; border-radius: 12px;
              padding: 9px 10px; font-size: 0.92rem; font-weight: 700; cursor: pointer; }
  .mode-btn.active { background: #1e3a5f; border-color: #60a5fa; color: #fff; }
  .ep-panel[hidden], .drills-panel[hidden] { display: none; }
  .ep-header { font-size: 0.86rem; color: #93c5fd; text-align: center; margin-bottom: 10px; font-weight: 600; }
  .ep-bar { display: flex; align-items: center; justify-content: center; gap: 8px; flex-wrap: wrap; margin-bottom: 12px; }
  .ep-bar select { background: #1d1d1f; color: #fff; border: 1px solid #3a3a3d; border-radius: 10px; padding: 7px 10px; font-size: 0.9rem; }
  .ep-quick-btn { background: #26262a; color: #ddd; border: 1px solid #444; border-radius: 10px; padding: 7px 10px; font-size: 0.82rem; font-weight: 600; cursor: pointer; }
  .ep-quick-btn.active { background: #1e3a5f; border-color: #60a5fa; color: #fff; }
  .ep-lang-tabs { display: grid; grid-template-columns: repeat(auto-fit, minmax(110px, 1fr)); gap: 8px; margin-bottom: 12px; }
  .ep-controls-row { display: flex; gap: 8px; margin-bottom: 10px; }
  .ep-controls-row .play-btn { margin-bottom: 0; }
  .ep-skip-btn { background: #26262a; color: #e5e7eb; border: 1px solid #444; border-radius: 12px; padding: 0 14px; font-size: 0.9rem; font-weight: 600; cursor: pointer; white-space: nowrap; }
  .ep-transcript { display: flex; flex-direction: column; gap: 6px; margin-top: 8px; }
  .ep-line { padding: 10px 12px; border-radius: 10px; background: #18181a; border: 1px solid transparent; cursor: pointer; }
  .ep-line.active { background: #1e3a5f; border-color: #60a5fa; }
  .ep-line-spk { font-size: 0.72rem; font-weight: 700; text-transform: uppercase; letter-spacing: 0.04em; color: #93c5fd; margin-bottom: 2px; }
  .ep-line-tgt { font-size: 1.05rem; line-height: 1.4; color: #f3f3f3; font-weight: 500; }
  .ep-line.zh-line .ep-line-tgt { font-size: 1.45rem; }
  .ep-line-py { font-size: 0.86rem; color: #a1a1aa; margin-top: 2px; }
  .ep-line-en { font-size: 0.88rem; color: #cbd5e1; margin-top: 3px; }
  .ep-line-note { font-size: 0.8rem; color: #93c5fd; margin-top: 3px; font-style: italic; }
  .ep-hide-all .ep-transcript { display: none; }
  .ep-hide-tgt .ep-line-tgt { display: none; }
  .ep-hide-py .ep-line-py { display: none; }
  .ep-hide-en .ep-line-en, .ep-hide-en .ep-line-note { display: none; }
  .ep-empty { text-align: center; color: #8e8e93; padding: 24px 12px; font-size: 0.92rem; }
</style>
</head>
<body>
  <div class="mode-switch">
    <button id="modeDrillsBtn" class="mode-btn active" type="button">Polyglot Drills</button>
    <button id="modeEpisodesBtn" class="mode-btn" type="button">Daily Episodes</button>
  </div>

  <div id="drillsPanel" class="drills-panel">
  <div id="headerMeta" class="meta">__HEADER_META__</div>

  <div class="day-bar">
    <label for="daySelect">Day:</label>
    <select id="daySelect" aria-label="Select drill day (last __HISTORY_DAYS__ days)"></select>
    <button id="todayBtn" class="today-btn" type="button" hidden>Current Day</button>
  </div>

  <div id="tabs" class="tabs"></div>

  <div class="card">
    <div id="counter" class="counter">Tap Play to start</div>
    <div id="row-en" class="lang-row"><span class="badge">EN</span><span id="txt-en" class="lang-text">Ready</span></div>
    <div id="row-fr" class="lang-row"><span class="badge">FR</span><span id="txt-fr" class="lang-text"></span></div>
    <div id="row-es" class="lang-row"><span class="badge">MX</span><span id="txt-es" class="lang-text"></span></div>
    <div id="row-el" class="lang-row"><span class="badge">EL</span><span id="txt-el" class="lang-text"></span></div>
    <div id="row-zh" class="lang-row"><span class="badge">ZH</span><div class="lang-content"><span id="txt-zh" class="lang-text"></span><span id="txt-pinyin" class="pinyin-text"></span><span id="txt-gloss" class="gloss-text"></span></div></div>
  </div>

  <button id="playPauseBtn" class="play-btn" type="button">▶ Play</button>
  <audio id="audio" controls loop preload="auto"></audio>

  <div class="controls">
    <label>Repeat set:
      <select id="repeatCount" aria-label="Repeat full sentence set">
        <option value="1" selected>1x</option>
        <option value="2">2x</option>
        <option value="3">3x</option>
        <option value="4">4x</option>
        <option value="5">5x</option>
        <option value="inf">∞ (Loop 1)</option>
      </select>
    </label>
    <label>Repeat translation:
      <select id="transRepeatCount" aria-label="Repeat each translation (excludes English)">
        <option value="1" selected>1x</option>
        <option value="2">2x</option>
        <option value="3">3x</option>
        <option value="4">4x</option>
        <option value="5">5x</option>
      </select>
    </label>
    <span id="bakedNote" class="baked-note"></span>
    <label>Speed:
      <select id="speed">
        <option value="0.8">0.8x</option>
        <option value="0.9">0.9x</option>
        <option value="1" selected>1.0x</option>
        <option value="1.15">1.15x</option>
        <option value="1.25">1.25x</option>
      </select>
    </label>
    <label>
      <input type="checkbox" id="extraPauseToggle"> Extra pause
      <select id="extraPauseSec" aria-label="Extra pause seconds">
        <option value="1">+1s</option>
        <option value="2" selected>+2s</option>
        <option value="3">+3s</option>
        <option value="4">+4s</option>
        <option value="5">+5s</option>
      </select>
    </label>
    <label id="enBeforeEachLabel"><input type="checkbox" id="enBeforeEach"> English before each language</label>
    <label id="skipZhLabel"><input type="checkbox" id="skipZh"> Skip Mandarin</label>
    <label id="skipEuroLabel"><input type="checkbox" id="skipEuro"> Skip European languages</label>
    <label id="pinyinLabel"><input type="checkbox" id="showPinyin" checked> Pinyin/Gloss</label>
    <label><input type="checkbox" id="revealMode"> Reveal each language as it speaks</label>
    <label id="keepAwakeLabel"><input type="checkbox" id="keepAwake"> Keep screen awake</label>
  </div>

  <div id="list" class="list"></div>
  </div>

  <div id="episodesPanel" class="ep-panel" hidden>
    <div id="epStatus" class="ep-header">Loading daily episodes…</div>
    <div class="ep-bar">
      <select id="epDateSelect" aria-label="Select episode date"></select>
      <button id="epYesterdayBtn" class="ep-quick-btn" type="button">Yesterday</button>
      <button id="epTodayBtn" class="ep-quick-btn" type="button">Today</button>
      <button id="epPlayAllBtn" class="ep-quick-btn" type="button">▶ Play All</button>
    </div>
    <div id="epLangTabs" class="ep-lang-tabs"></div>
    <div class="card">
      <div id="epNowTitle" class="counter">Select an episode to listen</div>
      <div class="ep-controls-row">
        <button id="epBack10Btn" class="ep-skip-btn" type="button">-10s</button>
        <button id="epPlayBtn" class="play-btn" type="button">▶ Play Episode</button>
        <button id="epFwd10Btn" class="ep-skip-btn" type="button">+10s</button>
      </div>
      <audio id="epAudio" controls preload="auto"></audio>
      <div class="controls" style="margin-bottom:0;">
        <label>Speed:
          <select id="epSpeed">
            <option value="0.85">0.85x</option>
            <option value="1">1.0x</option>
            <option value="1.15" selected>1.15x</option>
            <option value="1.25">1.25x</option>
            <option value="1.35">1.35x</option>
          </select>
        </label>
        <label><input type="checkbox" id="epHideAll"> Hide transcript</label>
        <label><input type="checkbox" id="epShowTgt" checked> Target</label>
        <label id="epShowPyLabel"><input type="checkbox" id="epShowPy" checked> Pinyin</label>
        <label><input type="checkbox" id="epShowEn"> English</label>
      </div>
    </div>
    <div id="epTranscript" class="ep-transcript"></div>
  </div>

<script>
  const DEFAULT_DAY_ID = "__DEFAULT_DAY_ID__";
  const HISTORY_LIMIT = __HISTORY_DAYS__;
  const days = __DAYS_JSON__;
  const REPEAT_STORAGE_KEY = "polyglotRepeatTarget";
  const TRANS_REPEAT_STORAGE_KEY = "polyglotTransRepeatTarget";
  const PINYIN_STORAGE_KEY = "polyglotShowPinyin";
  const EN_BEFORE_EACH_STORAGE_KEY = "polyglotEnBeforeEach";
  const SKIP_ZH_STORAGE_KEY = "polyglotSkipZh";
  const SKIP_EURO_STORAGE_KEY = "polyglotSkipEuro";
  const EXTRA_PAUSE_ON_KEY = "polyglotExtraPauseOn";
  const EXTRA_PAUSE_SEC_KEY = "polyglotExtraPauseSec";
  const KEEP_AWAKE_STORAGE_KEY = "polyglotKeepAwake";

  const LANG_LABELS = { en: "EN", fr: "FR", es: "MX", el: "EL", zh: "ZH" };
  const LANG_RANK = { en: 0, fr: 1, es: 2, el: 3, zh: 4 };

  const headerMetaEl = document.getElementById("headerMeta");
  const daySelect = document.getElementById("daySelect");
  const todayBtn = document.getElementById("todayBtn");
  const tabsEl = document.getElementById("tabs");
  const playPauseBtn = document.getElementById("playPauseBtn");
  const audio = document.getElementById("audio");
  const counterEl = document.getElementById("counter");
  const extraPauseToggle = document.getElementById("extraPauseToggle");
  const extraPauseSecSelect = document.getElementById("extraPauseSec");
  const enBeforeEach = document.getElementById("enBeforeEach");
  const enBeforeEachLabel = document.getElementById("enBeforeEachLabel");
  const skipZh = document.getElementById("skipZh");
  const skipZhLabel = document.getElementById("skipZhLabel");
  const skipEuro = document.getElementById("skipEuro");
  const skipEuroLabel = document.getElementById("skipEuroLabel");
  const showPinyin = document.getElementById("showPinyin");
  const pinyinLabel = document.getElementById("pinyinLabel");
  const revealMode = document.getElementById("revealMode");
  const keepAwake = document.getElementById("keepAwake");
  const keepAwakeLabel = document.getElementById("keepAwakeLabel");
  const speedSelect = document.getElementById("speed");
  const repeatSelect = document.getElementById("repeatCount");
  const transRepeatSelect = document.getElementById("transRepeatCount");
  const bakedNoteEl = document.getElementById("bakedNote");
  const listEl = document.getElementById("list");

  const rows = {
    en: document.getElementById("row-en"),
    fr: document.getElementById("row-fr"),
    es: document.getElementById("row-es"),
    el: document.getElementById("row-el"),
    zh: document.getElementById("row-zh"),
  };
  const texts = {
    en: document.getElementById("txt-en"),
    fr: document.getElementById("txt-fr"),
    es: document.getElementById("txt-es"),
    el: document.getElementById("txt-el"),
    zh: document.getElementById("txt-zh"),
    pinyin: document.getElementById("txt-pinyin"),
    gloss: document.getElementById("txt-gloss"),
  };

  let activeDayIndex = 0;
  let activeBatchIndex = 0;
  let itemEls = [];
  let uniqueSentenceEntries = [];
  let lastSentIdx = -1;
  let wakeLockSentinel = null;

  // Live repeat (whole set + per-translation) & extra-pause state
  let repeatTarget = 1; // 1..5 or Infinity
  let transRepeatTarget = 1; // 1..5 (applies to fr/es/el/zh, never en)
  let lockedCueIdx = 0;
  let playerPass = 1;
  let completedCueIdx = -1;
  let activeSegIdx = 0;
  let segPass = 1;
  let pausedCurrentSegPass = false;
  let pendingRepeatSegIdx = -1;
  let playingEnPromptForSegIdx = -1;
  let awaitingEnPromptSeek = false;
  let maxRevealedRank = 0;

  let isInternalSeek = false;
  let internalSeekTarget = null;
  let repeatCooldownUntil = 0;
  let isUserPlaying = false;
  let isExtraPausing = false;
  let extraPauseTimer = null;

  function getActiveDay() {
    return days[activeDayIndex];
  }

  function getActiveBatches() {
    return getActiveDay().batches;
  }

  function dayHasMandarin(day) {
    if (!day) return false;
    if (typeof day.hasMandarin === "boolean") return day.hasMandarin;
    const firstCue = day.batches && day.batches[0] && day.batches[0].cues && day.batches[0].cues[0];
    return Boolean(firstCue && firstCue.zh && typeof firstCue.zh_start === "number");
  }

  function getBatchLanguages(day, batch) {
    if (batch && Array.isArray(batch.languages) && batch.languages.length) {
      return batch.languages;
    }
    return dayHasMandarin(day) ? ["en", "fr", "es", "el", "zh"] : ["en", "fr", "es", "el"];
  }

  const EURO_LANGS = new Set(["fr", "es", "el"]);

  function canSkipMandarinInBatch(day, batch) {
    const langs = getBatchLanguages(day, batch);
    return langs.includes("zh") && langs.some(l => l !== "en" && l !== "zh");
  }

  function canSkipEuroInBatch(day, batch) {
    const langs = getBatchLanguages(day, batch);
    return langs.includes("zh") && langs.some(l => EURO_LANGS.has(l));
  }

  function canEnBeforeEachInBatch(day, batch) {
    const langs = getBatchLanguages(day, batch);
    const canSkipZh = canSkipMandarinInBatch(day, batch);
    const canSkipEuro = canSkipEuroInBatch(day, batch);
    const nonEnLangs = langs.filter(
      l =>
        l !== "en" &&
        !(l === "zh" && canSkipZh && skipZh.checked) &&
        !(EURO_LANGS.has(l) && canSkipEuro && skipEuro.checked)
    );
    return langs.includes("en") && nonEnLangs.length > 1;
  }

  function getBatchStorageKey(day) {
    return "polyglotBatch_" + day.id;
  }

  function parseRepeatSetting(val) {
    if (val === "inf") return Infinity;
    const n = parseInt(val, 10);
    return Number.isInteger(n) && n >= 1 ? n : 1;
  }

  function parseTransRepeatSetting(val) {
    const n = parseInt(val, 10);
    return Number.isInteger(n) && n >= 1 && n <= 5 ? n : 1;
  }

  function getExtraPauseSeconds() {
    if (!extraPauseToggle.checked) return 0;
    const n = parseFloat(extraPauseSecSelect.value);
    return Number.isFinite(n) && n > 0 ? n : 0;
  }

  const savedRepeat = localStorage.getItem(REPEAT_STORAGE_KEY);
  if (savedRepeat && Array.from(repeatSelect.options).some(o => o.value === savedRepeat)) {
    repeatSelect.value = savedRepeat;
  }
  repeatTarget = parseRepeatSetting(repeatSelect.value);

  const savedTransRepeat = localStorage.getItem(TRANS_REPEAT_STORAGE_KEY);
  if (savedTransRepeat && Array.from(transRepeatSelect.options).some(o => o.value === savedTransRepeat)) {
    transRepeatSelect.value = savedTransRepeat;
  }
  transRepeatTarget = parseTransRepeatSetting(transRepeatSelect.value);

  const savedPinyin = localStorage.getItem(PINYIN_STORAGE_KEY);
  if (savedPinyin !== null) {
    showPinyin.checked = savedPinyin === "true";
  }

  const savedEnBeforeEach = localStorage.getItem(EN_BEFORE_EACH_STORAGE_KEY);
  if (savedEnBeforeEach !== null) {
    enBeforeEach.checked = savedEnBeforeEach === "true";
  }

  const savedSkipZh = localStorage.getItem(SKIP_ZH_STORAGE_KEY);
  if (savedSkipZh !== null) {
    skipZh.checked = savedSkipZh === "true";
  }

  const savedSkipEuro = localStorage.getItem(SKIP_EURO_STORAGE_KEY);
  if (savedSkipEuro !== null) {
    skipEuro.checked = savedSkipEuro === "true";
  }
  if (skipZh.checked && skipEuro.checked) {
    skipEuro.checked = false;
  }

  const savedExtraPauseOn = localStorage.getItem(EXTRA_PAUSE_ON_KEY);
  if (savedExtraPauseOn !== null) {
    extraPauseToggle.checked = savedExtraPauseOn === "true";
  }
  const savedExtraPauseSec = localStorage.getItem(EXTRA_PAUSE_SEC_KEY);
  if (savedExtraPauseSec && Array.from(extraPauseSecSelect.options).some(o => o.value === savedExtraPauseSec)) {
    extraPauseSecSelect.value = savedExtraPauseSec;
  }

  const wakeLockSupported = "wakeLock" in navigator && typeof navigator.wakeLock.request === "function";
  if (!wakeLockSupported) {
    keepAwakeLabel.hidden = true;
    keepAwake.checked = false;
  } else {
    const savedKeepAwake = localStorage.getItem(KEEP_AWAKE_STORAGE_KEY);
    if (savedKeepAwake !== null) {
      keepAwake.checked = savedKeepAwake === "true";
    }
  }

  function applyPinyinVisibility() {
    rows.zh.classList.toggle("pinyin-hidden", !showPinyin.checked);
  }

  function applyBatchLanguageUI() {
    const day = getActiveDay();
    const batches = getActiveBatches();
    const batch = batches && batches[activeBatchIndex];
    const langs = getBatchLanguages(day, batch);
    const hasZh = langs.includes("zh");
    const canSkipZh = canSkipMandarinInBatch(day, batch);
    const canSkipEuro = canSkipEuroInBatch(day, batch);
    const zhSkipped = canSkipZh && skipZh.checked;
    const euroSkipped = canSkipEuro && skipEuro.checked;
    const canEnPrompt = canEnBeforeEachInBatch(day, batch);

    enBeforeEachLabel.hidden = !canEnPrompt;
    skipZhLabel.hidden = !canSkipZh;
    skipEuroLabel.hidden = !canSkipEuro;
    pinyinLabel.hidden = !hasZh;
    showPinyin.disabled = !hasZh || zhSkipped;
    pinyinLabel.classList.toggle("disabled", !hasZh || zhSkipped);

    ["en", "fr", "es", "el", "zh"].forEach((lang) => {
      const present = langs.includes(lang);
      const skipped = !present || (lang === "zh" && zhSkipped) || (EURO_LANGS.has(lang) && euroSkipped);
      rows[lang].classList.toggle("skipped", skipped);
    });
  }

  function applyExtraPauseUI() {
    extraPauseSecSelect.disabled = !extraPauseToggle.checked;
  }

  applyPinyinVisibility();
  applyExtraPauseUI();

  function applySpeed() {
    audio.playbackRate = parseFloat(speedSelect.value);
    updateMediaSessionPositionState();
  }

  async function syncWakeLock() {
    if (!wakeLockSupported) return;
    const shouldHold =
      keepAwake.checked &&
      isUserPlaying &&
      document.visibilityState === "visible";
    if (shouldHold) {
      if (wakeLockSentinel) return;
      try {
        const sentinel = await navigator.wakeLock.request("screen");
        wakeLockSentinel = sentinel;
        sentinel.addEventListener("release", () => {
          if (wakeLockSentinel === sentinel) {
            wakeLockSentinel = null;
          }
        });
      } catch (_) {
        wakeLockSentinel = null;
      }
    } else if (wakeLockSentinel) {
      const toRelease = wakeLockSentinel;
      wakeLockSentinel = null;
      try {
        await toRelease.release();
      } catch (_) {}
    }
  }

  function updatePlayPauseButton() {
    if (isExtraPausing) {
      playPauseBtn.textContent = `⏸ Pause (+${getExtraPauseSeconds()}s pause…)`;
      playPauseBtn.classList.add("playing");
    } else if (isUserPlaying && !audio.paused) {
      playPauseBtn.textContent = "⏸ Pause";
      playPauseBtn.classList.add("playing");
    } else {
      playPauseBtn.textContent = "▶ Play";
      playPauseBtn.classList.remove("playing");
    }
  }

  function clearExtraPause() {
    if (extraPauseTimer !== null) {
      clearTimeout(extraPauseTimer);
      extraPauseTimer = null;
    }
    if (isExtraPausing) {
      isExtraPausing = false;
      updatePlayPauseButton();
    }
  }

  function startExtraPause(seconds, batch, cue, activeSeg, promptTargetKey) {
    clearExtraPause();
    isExtraPausing = true;
    audio.pause();
    updatePlayPauseButton();
    updateMediaSessionPlaybackState();
    counterEl.textContent = formatCounter(batch, cue, activeSeg, true, promptTargetKey) + ` · +${seconds}s pause`;
    extraPauseTimer = setTimeout(() => {
      extraPauseTimer = null;
      isExtraPausing = false;
      if (isUserPlaying) {
        applySpeed();
        const p = audio.play();
        if (p && typeof p.catch === "function") {
          p.catch(() => {
            isUserPlaying = false;
            updatePlayPauseButton();
            updateMediaSessionPlaybackState();
            syncWakeLock();
          });
        }
      }
      updatePlayPauseButton();
      updateMediaSessionPlaybackState();
      updateDisplay();
    }, Math.round(seconds * 1000));
  }

  function updateMediaSessionPlaybackState() {
    if (!("mediaSession" in navigator)) return;
    try {
      navigator.mediaSession.playbackState =
        (isUserPlaying && (!audio.paused || isExtraPausing)) ? "playing" : "paused";
    } catch (_) {}
  }

  function updateMediaSessionPositionState() {
    if (!("mediaSession" in navigator) || typeof navigator.mediaSession.setPositionState !== "function") {
      return;
    }
    const dur = audio.duration;
    if (!Number.isFinite(dur) || dur <= 0) return;
    const pos = Math.max(0, Math.min(dur, Number.isFinite(audio.currentTime) ? audio.currentTime : 0));
    const rate = Number.isFinite(audio.playbackRate) && audio.playbackRate > 0 ? audio.playbackRate : 1;
    try {
      navigator.mediaSession.setPositionState({
        duration: dur,
        playbackRate: rate,
        position: pos,
      });
    } catch (_) {}
  }

  function updateMediaSession(day, batch, cue) {
    if (!("mediaSession" in navigator)) return;
    const canSkipZh = canSkipMandarinInBatch(day, batch);
    const canSkipEuro = canSkipEuroInBatch(day, batch);
    const activeLangs = getBatchLanguages(day, batch).filter(
      l =>
        !(l === "zh" && canSkipZh && skipZh.checked) &&
        !(EURO_LANGS.has(l) && canSkipEuro && skipEuro.checked)
    );
    let albumChain;
    if (enBeforeEach.checked && canEnBeforeEachInBatch(day, batch)) {
      const targets = activeLangs.filter(l => l !== "en");
      albumChain = targets.map(l => `EN → ${LANG_LABELS[l] || l.toUpperCase()}`).join(" · ");
    } else {
      albumChain = activeLangs.map(l => LANG_LABELS[l] || l.toUpperCase()).join(" → ");
    }
    let activeCue = cue || null;
    if (!activeCue && lastSentIdx >= 0 && batch && Array.isArray(batch.cues)) {
      activeCue = batch.cues.find(c => c.sent_idx === lastSentIdx) || null;
    }
    const title = activeCue && activeCue.en
      ? `${activeCue.sent_idx + 1}/${batch.sentenceCount} · ${activeCue.en}`
      : `Polyglot Drill · ${batch.label}`;
    const artist = activeCue
      ? `${batch.label} · ${day.date} · Day ${day.dayNumber}`
      : `${day.date} · Day ${day.dayNumber} (${batch.range})`;
    try {
      navigator.mediaSession.metadata = new MediaMetadata({
        title,
        artist,
        album: albumChain,
      });
    } catch (_) {}
    updateMediaSessionPlaybackState();
    updateMediaSessionPositionState();
  }

  function startPlayback() {
    clearExtraPause();
    isUserPlaying = true;
    applySpeed();
    const playPromise = audio.play();
    if (playPromise && typeof playPromise.catch === "function") {
      playPromise.catch(() => {
        isUserPlaying = false;
        updatePlayPauseButton();
        updateMediaSessionPlaybackState();
        syncWakeLock();
      });
    }
    updatePlayPauseButton();
    updateMediaSessionPlaybackState();
    syncWakeLock();
  }

  function pausePlayback() {
    isUserPlaying = false;
    clearExtraPause();
    audio.pause();
    updatePlayPauseButton();
    updateMediaSessionPlaybackState();
    syncWakeLock();
    updateDisplay();
  }

  function jumpToSentenceEntry(entry, shouldPlay) {
    const batch = getActiveBatches()[activeBatchIndex];
    if (!batch || !entry || !batch.cues[entry.firstCueIdx]) return;
    clearExtraPause();
    resetRepeatTracking(entry.firstCueIdx);
    const targetCue = batch.cues[entry.firstCueIdx];
    const jumpSec = typeof targetCue.en_start === "number"
      ? Math.max(targetCue.start, targetCue.en_start - 0.05)
      : targetCue.start + 0.01;
    seekInternally(jumpSec);
    if (shouldPlay) {
      startPlayback();
    } else {
      updateMediaSessionPositionState();
    }
    updateDisplay();
  }

  function jumpToSentenceOffset(delta) {
    const batch = getActiveBatches()[activeBatchIndex];
    if (!batch || !uniqueSentenceEntries.length) return;
    const cues = batch.cues;
    const t = audio.currentTime;
    let curCueIdx = lockedCueIdx >= 0 && lockedCueIdx < cues.length
      ? lockedCueIdx
      : cues.findIndex(c => t >= c.start && t < c.end);
    if (curCueIdx < 0) curCueIdx = 0;
    const curSentIdx = cues[curCueIdx] ? cues[curCueIdx].sent_idx : 0;
    let listIdx = uniqueSentenceEntries.findIndex(e => e.sentIdx === curSentIdx);
    if (listIdx < 0) listIdx = 0;

    // On "Previous", restart the current sentence if >2.5s into it; otherwise step back one sentence
    if (delta < 0) {
      const curFirstCue = cues[uniqueSentenceEntries[listIdx].firstCueIdx];
      if (curFirstCue && (t - curFirstCue.start) > 2.5) {
        jumpToSentenceEntry(uniqueSentenceEntries[listIdx], isUserPlaying || !audio.paused || isExtraPausing);
        return;
      }
    }

    const len = uniqueSentenceEntries.length;
    const nextListIdx = ((listIdx + delta) % len + len) % len;
    jumpToSentenceEntry(uniqueSentenceEntries[nextListIdx], isUserPlaying || !audio.paused || isExtraPausing);
  }

  function seekManuallyBy(targetSec) {
    const dur = audio.duration;
    const clamped = Number.isFinite(dur) && dur > 0
      ? Math.max(0, Math.min(dur - 0.05, targetSec))
      : Math.max(0, targetSec);
    clearExtraPause();
    lockedCueIdx = -1;
    playerPass = 1;
    completedCueIdx = -1;
    maxRevealedRank = 0;
    resetSegmentTracking(-1);
    audio.currentTime = clamped;
    updateMediaSessionPositionState();
    updateDisplay();
  }

  function initMediaSessionHandlers() {
    if (!("mediaSession" in navigator) || typeof navigator.mediaSession.setActionHandler !== "function") {
      return;
    }
    const handlers = {
      play: () => startPlayback(),
      pause: () => pausePlayback(),
      stop: () => {
        pausePlayback();
        resetRepeatTracking(0);
        seekInternally(0);
        updateMediaSessionPositionState();
        updateDisplay();
      },
      previoustrack: () => jumpToSentenceOffset(-1),
      nexttrack: () => jumpToSentenceOffset(1),
      seekbackward: (details) => {
        const offset = (details && Number.isFinite(details.seekOffset)) ? details.seekOffset : 5;
        seekManuallyBy(audio.currentTime - offset);
      },
      seekforward: (details) => {
        const offset = (details && Number.isFinite(details.seekOffset)) ? details.seekOffset : 5;
        seekManuallyBy(audio.currentTime + offset);
      },
      seekto: (details) => {
        if (!details || !Number.isFinite(details.seekTime)) return;
        seekManuallyBy(details.seekTime);
      },
    };
    Object.entries(handlers).forEach(([action, fn]) => {
      try {
        navigator.mediaSession.setActionHandler(action, fn);
      } catch (_) {}
    });
  }

  function renderDayOptions() {
    daySelect.innerHTML = "";
    days.forEach((day, idx) => {
      const opt = document.createElement("option");
      opt.value = String(idx);
      const isCurrent = day.id === DEFAULT_DAY_ID;
      opt.textContent = isCurrent
        ? `${day.date} · Day ${day.dayNumber} (Current)`
        : `${day.date} · Day ${day.dayNumber}`;
      daySelect.appendChild(opt);
    });
  }

  function renderTabs() {
    const batches = getActiveBatches();
    tabsEl.innerHTML = "";
    batches.forEach((batch, idx) => {
      const btn = document.createElement("button");
      btn.className = "tab" + (idx === activeBatchIndex ? " active" : "");
      btn.innerHTML = `${batch.label}<span>${batch.range}</span>`;
      btn.onclick = () => selectBatch(idx, false);
      tabsEl.appendChild(btn);
    });
  }

  function resetSegmentTracking(segIdx) {
    activeSegIdx = segIdx;
    segPass = 1;
    pausedCurrentSegPass = false;
    pendingRepeatSegIdx = -1;
    playingEnPromptForSegIdx = -1;
    awaitingEnPromptSeek = false;
  }

  function resetRepeatTracking(cueIdx) {
    lockedCueIdx = cueIdx;
    playerPass = 1;
    completedCueIdx = -1;
    maxRevealedRank = 0;
    resetSegmentTracking(0);
  }

  function seekInternally(targetSeconds) {
    isInternalSeek = true;
    internalSeekTarget = targetSeconds;
    repeatCooldownUntil = performance.now() + 350;
    audio.currentTime = targetSeconds;
    setTimeout(() => { isInternalSeek = false; }, 150);
  }

  function formatBakedNote(day) {
    const parts = [];
    if (day.bakedRepeats > 1) parts.push(`${day.bakedRepeats}x set`);
    if (day.bakedTranslationRepeats > 1) parts.push(`${day.bakedTranslationRepeats}x trans`);
    return parts.length ? `(MP3 baked: ${parts.join(", ")})` : "";
  }

  function selectDay(dayIdx, isInitialLoad) {
    if (!isInitialLoad && dayIdx === activeDayIndex) return;
    clearExtraPause();
    isUserPlaying = false;
    syncWakeLock();
    activeDayIndex = dayIdx;

    const day = getActiveDay();
    daySelect.value = String(dayIdx);
    todayBtn.hidden = day.id === DEFAULT_DAY_ID;

    const historyTag = days.length > 1 ? ` · ${days.length}/${HISTORY_LIMIT} days` : "";
    headerMetaEl.textContent = day.headerMeta + historyTag;
    bakedNoteEl.textContent = formatBakedNote(day);

    const savedBatch = parseInt(localStorage.getItem(getBatchStorageKey(day)) || "0", 10);
    const initialBatchIdx =
      Number.isInteger(savedBatch) && savedBatch >= 0 && savedBatch < day.batches.length
        ? savedBatch
        : 0;
    selectBatch(initialBatchIdx, true);
  }

  function selectBatch(idx, forceReload) {
    if (!forceReload && idx === activeBatchIndex) return;
    clearExtraPause();
    isUserPlaying = false;
    activeBatchIndex = idx;

    const day = getActiveDay();
    const batches = day.batches;
    localStorage.setItem(getBatchStorageKey(day), String(idx));

    const batch = batches[activeBatchIndex];
    lastSentIdx = -1;
    resetRepeatTracking(0);
    applyBatchLanguageUI();
    renderTabs();
    updateMediaSession(day, batch);

    audio.pause();
    syncWakeLock();
    audio.src = batch.audioSrc;
    audio.load();
    applySpeed();
    updatePlayPauseButton();
    updateMediaSessionPlaybackState();

    // Build clickable list of unique sentences (jumping to Pass 1 of each sentence)
    listEl.innerHTML = "";
    uniqueSentenceEntries = [];
    const seenSent = new Set();
    batch.cues.forEach((cue, cueIdx) => {
      if (!seenSent.has(cue.sent_idx)) {
        seenSent.add(cue.sent_idx);
        uniqueSentenceEntries.push({ sentIdx: cue.sent_idx, firstCueIdx: cueIdx, en: cue.en });
      }
    });

    itemEls = uniqueSentenceEntries.map((entry) => {
      const div = document.createElement("div");
      div.className = "item";
      div.textContent = `${entry.sentIdx + 1}. ${entry.en}`;
      div.onclick = () => jumpToSentenceEntry(entry, true);
      listEl.appendChild(div);
      return div;
    });

    updateDisplay();
  }

  function getActiveSegments(cue) {
    const day = getActiveDay();
    const batch = getActiveBatches()[activeBatchIndex];
    const batchLangs = getBatchLanguages(day, batch);
    const hasZh = batchLangs.includes("zh") && typeof cue.zh_start === "number";
    const shouldSkipZh = canSkipMandarinInBatch(day, batch) && skipZh.checked;
    const shouldSkipEuro = canSkipEuroInBatch(day, batch) && skipEuro.checked;
    const includeZh = hasZh && !shouldSkipZh;
    const includeEuro = !shouldSkipEuro;
    let rawSegs;

    if (Array.isArray(cue.segments) && cue.segments.length) {
      rawSegs = cue.segments
        .filter(s => (includeZh || s.key !== "zh") && (includeEuro || !EURO_LANGS.has(s.key)))
        .map(s => ({
          key: s.key,
          start: s.start,
          end: s.end,
          prevEnd: typeof s.prev_end === "number" ? s.prev_end : cue.start,
          next: s.next,
          bakedPass: s.baked_pass || 1,
          bakedPasses: s.baked_passes || 1,
        }));
    } else {
      const enStart = typeof cue.en_start === "number" ? cue.en_start : cue.start;
      rawSegs = [
        { key: "en", start: enStart, end: cue.en_end, prevEnd: cue.start, next: (includeEuro && batchLangs.includes("fr")) ? cue.fr_start : cue.zh_start, bakedPass: 1, bakedPasses: 1 },
      ];
      if (includeEuro && batchLangs.includes("fr")) {
        rawSegs.push({ key: "fr", start: cue.fr_start, end: cue.fr_end, prevEnd: cue.en_end, next: cue.es_start, bakedPass: 1, bakedPasses: 1 });
      }
      if (includeEuro && batchLangs.includes("es")) {
        rawSegs.push({ key: "es", start: cue.es_start, end: cue.es_end, prevEnd: cue.fr_end, next: cue.el_start, bakedPass: 1, bakedPasses: 1 });
      }
      if (includeEuro && batchLangs.includes("el")) {
        rawSegs.push({ key: "el", start: cue.el_start, end: cue.el_end, prevEnd: cue.es_end, next: hasZh ? cue.zh_start : cue.end, bakedPass: 1, bakedPasses: 1 });
      }
      if (includeZh) {
        const prevKeyEnd = (includeEuro && batchLangs.includes("el")) ? cue.el_end : cue.en_end;
        rawSegs.push({ key: "zh", start: cue.zh_start, end: cue.zh_end, prevEnd: prevKeyEnd, next: cue.end, bakedPass: 1, bakedPasses: 1 });
      }
    }

    return rawSegs.map((s, idx) => {
      const isLast = idx === rawSegs.length - 1;
      const gapAfter = Math.max(0, s.next - s.end);
      const gapBefore = Math.max(0, s.start - s.prevEnd);
      const extraPauseAt = s.end + Math.min(0.12, gapAfter * 0.25);

      let repeatAt;
      if (isLast && !shouldSkipZh && typeof cue.repeat_at === "number") {
        repeatAt = cue.repeat_at;
      } else if (isLast && shouldSkipZh && typeof cue.el_repeat_at === "number") {
        repeatAt = cue.el_repeat_at;
      } else if (gapAfter >= 0.20) {
        repeatAt = s.end + Math.min(0.35, Math.max(0.05, gapAfter - 0.15));
      } else {
        repeatAt = Math.max(s.end, s.next - 0.05);
      }

      const lead = Math.min(0.45, gapBefore * 0.6);
      let seekBackTo = s.start - lead;
      if (gapBefore >= 0.55) {
        seekBackTo = Math.max(s.prevEnd + 0.40, seekBackTo);
      }
      seekBackTo = Math.max(cue.start + 0.01, seekBackTo);

      return {
        ...s,
        isLast,
        extraPauseAt,
        repeatAt,
        seekBackTo,
      };
    });
  }

  function findSegmentIndexAtTime(segs, t) {
    for (let i = 0; i < segs.length; i++) {
      if (t < segs[i].next) return i;
    }
    return segs.length - 1;
  }

  function formatCounter(batch, cue, activeSeg, showSegPass, promptTargetKey) {
    let text = `${batch.label} · Sentence ${cue.sent_idx + 1} of ${batch.sentenceCount}`;
    if (repeatTarget === Infinity) {
      text += ` · Looping`;
    } else if (repeatTarget > 1) {
      text += ` · Set ${Math.min(playerPass, repeatTarget)}/${repeatTarget}`;
    } else if (cue.baked_passes > 1) {
      text += ` · Set ${cue.baked_pass}/${cue.baked_passes}`;
    }
    if (promptTargetKey) {
      const nextBadge = LANG_LABELS[promptTargetKey] || promptTargetKey.toUpperCase();
      text += ` · EN → ${nextBadge}`;
    } else if (activeSeg && activeSeg.key !== "en" && showSegPass) {
      const badge = LANG_LABELS[activeSeg.key] || activeSeg.key.toUpperCase();
      if (transRepeatTarget > 1) {
        text += ` · ${badge} ${Math.min(segPass, transRepeatTarget)}/${transRepeatTarget}`;
      } else if (activeSeg.bakedPasses > 1) {
        text += ` · ${badge} ${activeSeg.bakedPass}/${activeSeg.bakedPasses}`;
      }
    }
    return text;
  }

  function updateDisplay() {
    const batch = getActiveBatches()[activeBatchIndex];
    const cues = batch.cues;
    if (!cues || !cues.length) return;

    const nowMs = performance.now();
    const t = audio.currentTime;
    let idx = cues.findIndex(c => t >= c.start && t < c.end);
    if (idx === -1) {
      idx = t >= cues[cues.length - 1].end ? cues.length - 1 : 0;
    }

    if (isExtraPausing) {
      return;
    }

    const activeDay = getActiveDay();
    const batchLangs = getBatchLanguages(activeDay, batch);
    const shouldSkipZh = canSkipMandarinInBatch(activeDay, batch) && skipZh.checked;
    const shouldSkipEuro = canSkipEuroInBatch(activeDay, batch) && skipEuro.checked;
    const isEnBeforeEachActive = enBeforeEach.checked && canEnBeforeEachInBatch(activeDay, batch);

    // Handle active playback: extra pauses, per-translation repeats (excl. EN), skip Mandarin/Euro, and set repeats
    if (!audio.paused && nowMs >= repeatCooldownUntil) {
      if (lockedCueIdx === -1) {
        // User just finished a manual scrub
        if (shouldSkipZh && typeof cues[idx].zh_start === "number" && t >= cues[idx].zh_start) {
          const nextIdx = (idx + 1) % cues.length;
          resetRepeatTracking(nextIdx);
          seekInternally(cues[nextIdx].start + 0.01);
          return;
        }
        if (
          shouldSkipEuro &&
          typeof cues[idx].en_end === "number" &&
          typeof cues[idx].zh_start === "number" &&
          t >= cues[idx].en_end &&
          t < cues[idx].zh_start
        ) {
          resetRepeatTracking(idx);
          const initSegs = getActiveSegments(cues[idx]);
          const zhIdx = initSegs.findIndex(s => s.key === "zh");
          if (zhIdx >= 0) {
            resetSegmentTracking(zhIdx);
            pendingRepeatSegIdx = zhIdx;
            seekInternally(initSegs[zhIdx].seekBackTo);
            return;
          }
        }
        resetRepeatTracking(idx);
        const initSegs = getActiveSegments(cues[idx]);
        const sIdx = findSegmentIndexAtTime(initSegs, t);
        activeSegIdx = sIdx;
        segPass = 1;
        pausedCurrentSegPass = typeof initSegs[sIdx].end === "number" && t >= initSegs[sIdx].extraPauseAt;
        maxRevealedRank = LANG_RANK[initSegs[sIdx].key] || 0;
      }

      const lockedCue = cues[lockedCueIdx];
      const lockedSegs = getActiveSegments(lockedCue);
      if (activeSegIdx < 0 || activeSegIdx >= lockedSegs.length) {
        resetSegmentTracking(findSegmentIndexAtTime(lockedSegs, t));
      }

      // Handle wrap-around on a 1-sentence batch
      if (cues.length === 1 && completedCueIdx === 0 && t < lockedCue.start + 0.4) {
        resetRepeatTracking(0);
      }

      const needsMoreSetPasses = repeatTarget === Infinity || playerPass < repeatTarget;

      if (idx === lockedCueIdx) {
        const extraSec = getExtraPauseSeconds();

        // Special state: replaying English once as a live prompt before the next target language
        if (playingEnPromptForSegIdx >= 0) {
          const enSeg = lockedSegs[0];
          if (playingEnPromptForSegIdx >= lockedSegs.length || !enSeg || enSeg.key !== "en") {
            // Target segment vanished (e.g., Skip Mandarin toggled on while prompting for ZH)
            if (repeatTarget > 1 && needsMoreSetPasses) {
              if (repeatTarget !== Infinity) playerPass += 1;
              maxRevealedRank = 0;
              resetSegmentTracking(0);
              seekInternally(lockedCue.start + 0.01);
              counterEl.textContent = formatCounter(batch, lockedCue, lockedSegs[0], false);
              return;
            } else {
              const nextIdx = (lockedCueIdx + 1) % cues.length;
              resetRepeatTracking(nextIdx);
              seekInternally(cues[nextIdx].start + 0.01);
              counterEl.textContent = formatCounter(batch, cues[nextIdx], null, false);
              return;
            }
          }

          if (awaitingEnPromptSeek) {
            if (t < enSeg.repeatAt) {
              awaitingEnPromptSeek = false;
            } else {
              return;
            }
          }

          const targetSegIdx = playingEnPromptForSegIdx;
          const targetSeg = lockedSegs[targetSegIdx];

          if (
            extraSec > 0 &&
            !pausedCurrentSegPass &&
            typeof enSeg.end === "number" &&
            t >= enSeg.extraPauseAt &&
            t < enSeg.next - 0.04
          ) {
            pausedCurrentSegPass = true;
            startExtraPause(extraSec, batch, lockedCue, enSeg, targetSeg.key);
            return;
          }

          if (t >= enSeg.repeatAt) {
            resetSegmentTracking(targetSegIdx);
            pendingRepeatSegIdx = targetSegIdx;
            seekInternally(targetSeg.seekBackTo);
            counterEl.textContent = formatCounter(batch, lockedCue, targetSeg, true);
            return;
          }
        } else {
          const curSeg = lockedSegs[activeSegIdx];
          if (pendingRepeatSegIdx === activeSegIdx && t >= curSeg.start) {
            pendingRepeatSegIdx = -1;
          }

          const canRepeatTrans = curSeg.key !== "en" && transRepeatTarget > 1;
          const needsMoreTransPasses = canRepeatTrans && segPass < transRepeatTarget;

          // 1. Extra pause right after current language clip finishes (applies to every translation repetition too)
          if (
            extraSec > 0 &&
            !pausedCurrentSegPass &&
            typeof curSeg.end === "number" &&
            t >= curSeg.extraPauseAt &&
            t < curSeg.next - 0.04
          ) {
            pausedCurrentSegPass = true;
            startExtraPause(extraSec, batch, lockedCue, curSeg);
            return;
          }

          // 2. End of current language clip: repeat translation, replay EN prompt before next language, advance, or finish pass
          if (t >= curSeg.repeatAt) {
            if (needsMoreTransPasses) {
              segPass += 1;
              pausedCurrentSegPass = false;
              pendingRepeatSegIdx = activeSegIdx;
              seekInternally(curSeg.seekBackTo);
              counterEl.textContent = formatCounter(batch, lockedCue, curSeg, true);
              return;
            } else if (activeSegIdx < lockedSegs.length - 1) {
              const nextSegIdx = activeSegIdx + 1;
              const nextSeg = lockedSegs[nextSegIdx];
              const enSeg = lockedSegs[0];
              if (
                isEnBeforeEachActive &&
                enSeg &&
                enSeg.key === "en" &&
                curSeg.key !== "en" &&
                nextSeg.key !== "en" &&
                nextSeg.key !== curSeg.key
              ) {
                playingEnPromptForSegIdx = nextSegIdx;
                awaitingEnPromptSeek = true;
                pausedCurrentSegPass = false;
                pendingRepeatSegIdx = -1;
                seekInternally(enSeg.seekBackTo);
                counterEl.textContent = formatCounter(batch, lockedCue, enSeg, false, nextSeg.key);
                return;
              }
              // Finished this language clip; advance tracking to the next language in the sentence
              resetSegmentTracking(nextSegIdx);
              if (shouldSkipEuro && curSeg.key === "en" && nextSeg.key === "zh") {
                pendingRepeatSegIdx = nextSegIdx;
                seekInternally(nextSeg.seekBackTo);
                counterEl.textContent = formatCounter(batch, lockedCue, nextSeg, true);
                return;
              }
            } else {
              // Finished the last language clip of this sentence pass
              if (repeatTarget > 1 && needsMoreSetPasses) {
                if (repeatTarget !== Infinity) playerPass += 1;
                maxRevealedRank = 0;
                resetSegmentTracking(0);
                seekInternally(lockedCue.start + 0.01);
                counterEl.textContent = formatCounter(batch, lockedCue, lockedSegs[0], false);
                return;
              } else if (shouldSkipZh) {
                const nextIdx = (lockedCueIdx + 1) % cues.length;
                resetRepeatTracking(nextIdx);
                seekInternally(cues[nextIdx].start + 0.01);
                counterEl.textContent = formatCounter(batch, cues[nextIdx], null, false);
                return;
              } else {
                completedCueIdx = lockedCueIdx;
              }
            }
          }
        }
      } else {
        // Audio crossed into next cue before timer caught the trailing silence
        const lastSegIdx = lockedSegs.length - 1;
        const lastSeg = lockedSegs[lastSegIdx];
        const needsLastTrans =
          activeSegIdx === lastSegIdx &&
          lastSeg.key !== "en" &&
          transRepeatTarget > 1 &&
          segPass < transRepeatTarget;

        if (needsLastTrans) {
          segPass += 1;
          pausedCurrentSegPass = false;
          pendingRepeatSegIdx = lastSegIdx;
          seekInternally(lastSeg.seekBackTo);
          counterEl.textContent = formatCounter(batch, lockedCue, lastSeg, true);
          return;
        } else if (repeatTarget > 1 && completedCueIdx !== lockedCueIdx && needsMoreSetPasses) {
          if (repeatTarget !== Infinity) playerPass += 1;
          maxRevealedRank = 0;
          resetSegmentTracking(0);
          seekInternally(lockedCue.start + 0.01);
          counterEl.textContent = formatCounter(batch, lockedCue, lockedSegs[0], false);
          return;
        } else {
          resetRepeatTracking(idx);
        }
      }
    } else if (audio.paused && repeatTarget === 1 && transRepeatTarget === 1 && lockedCueIdx !== idx) {
      resetRepeatTracking(idx);
    }

    const cue = cues[idx];
    const segs = getActiveSegments(cue);
    if (cue.sent_idx !== lastSentIdx) {
      if (lastSentIdx >= 0 && itemEls[lastSentIdx]) {
        itemEls[lastSentIdx].classList.remove("active");
      }
      if (itemEls[cue.sent_idx]) itemEls[cue.sent_idx].classList.add("active");
      texts.en.textContent = cue.en || "";
      texts.fr.textContent = cue.fr || "";
      texts.es.textContent = cue.es || "";
      texts.el.textContent = cue.el || "";
      texts.zh.textContent = cue.zh || "";
      texts.pinyin.textContent = cue.pinyin || "";
      texts.gloss.textContent = cue.gloss || "";
      texts.gloss.style.display = cue.gloss ? "" : "none";
      lastSentIdx = cue.sent_idx;
      updateMediaSession(activeDay, batch, cue);
    }

    // Determine which language is currently highlighted & active for display
    let speaking = "en";
    let displaySeg = segs[0] || null;
    let showSegPassInCounter = false;
    let promptTargetKey = "";

    if (idx === lockedCueIdx && playingEnPromptForSegIdx >= 0 && playingEnPromptForSegIdx < segs.length) {
      displaySeg = segs[0] || null;
      speaking = "en";
      showSegPassInCounter = false;
      promptTargetKey = segs[playingEnPromptForSegIdx].key;
    } else if (idx === lockedCueIdx && pendingRepeatSegIdx >= 0 && pendingRepeatSegIdx < segs.length) {
      displaySeg = segs[pendingRepeatSegIdx];
      speaking = displaySeg.key;
      showSegPassInCounter = true;
    } else {
      for (let i = segs.length - 1; i >= 0; i--) {
        if (t >= segs[i].start) {
          displaySeg = segs[i];
          speaking = segs[i].key;
          showSegPassInCounter = true;
          break;
        }
      }
    }

    if (idx === lockedCueIdx && displaySeg && !promptTargetKey) {
      const rank = LANG_RANK[displaySeg.key] || 0;
      if (t >= displaySeg.start && rank > maxRevealedRank) {
        maxRevealedRank = rank;
      }
    }

    counterEl.textContent = formatCounter(batch, cue, displaySeg, showSegPassInCounter, promptTargetKey);

    Object.entries(rows).forEach(([lang, el]) => {
      el.classList.toggle("speaking", lang === speaking);
    });

    const progressive = revealMode.checked;
    const revealedRank = idx === lockedCueIdx ? maxRevealedRank : (LANG_RANK[speaking] || 0);
    rows.fr.classList.toggle("hidden", batchLangs.includes("fr") && progressive && revealedRank < 1 && typeof cue.fr_start === "number" && t < cue.fr_start);
    rows.es.classList.toggle("hidden", batchLangs.includes("es") && progressive && revealedRank < 2 && typeof cue.es_start === "number" && t < cue.es_start);
    rows.el.classList.toggle("hidden", batchLangs.includes("el") && progressive && revealedRank < 3 && typeof cue.el_start === "number" && t < cue.el_start);
    rows.zh.classList.toggle(
      "hidden",
      batchLangs.includes("zh") && progressive && revealedRank < 4 && typeof cue.zh_start === "number" && t < cue.zh_start
    );
  }

  daySelect.onchange = () => {
    const idx = parseInt(daySelect.value, 10);
    if (Number.isInteger(idx) && idx >= 0 && idx < days.length) {
      selectDay(idx, false);
    }
  };

  todayBtn.onclick = () => {
    const defaultIdx = days.findIndex(d => d.id === DEFAULT_DAY_ID);
    selectDay(defaultIdx >= 0 ? defaultIdx : 0, false);
  };

  playPauseBtn.onclick = () => {
    if (isUserPlaying || isExtraPausing || !audio.paused) {
      pausePlayback();
    } else {
      startPlayback();
    }
  };

  repeatSelect.onchange = () => {
    repeatTarget = parseRepeatSetting(repeatSelect.value);
    localStorage.setItem(REPEAT_STORAGE_KEY, repeatSelect.value);
    const cues = getActiveBatches()[activeBatchIndex].cues;
    const t = audio.currentTime;
    const idx = cues.findIndex(c => t >= c.start && t < c.end);
    const curCueIdx = idx >= 0 ? idx : 0;
    lockedCueIdx = curCueIdx;
    playerPass = 1;
    completedCueIdx = -1;
    updateDisplay();
  };

  transRepeatSelect.onchange = () => {
    transRepeatTarget = parseTransRepeatSetting(transRepeatSelect.value);
    localStorage.setItem(TRANS_REPEAT_STORAGE_KEY, transRepeatSelect.value);
    const cues = getActiveBatches()[activeBatchIndex].cues;
    const t = audio.currentTime;
    const idx = cues.findIndex(c => t >= c.start && t < c.end);
    const curCueIdx = idx >= 0 ? idx : 0;
    const segs = getActiveSegments(cues[curCueIdx]);
    const sIdx = findSegmentIndexAtTime(segs, t);
    lockedCueIdx = curCueIdx;
    activeSegIdx = sIdx;
    segPass = 1;
    pendingRepeatSegIdx = -1;
    updateDisplay();
  };

  extraPauseToggle.onchange = () => {
    localStorage.setItem(EXTRA_PAUSE_ON_KEY, String(extraPauseToggle.checked));
    applyExtraPauseUI();
    if (!extraPauseToggle.checked && isExtraPausing) {
      clearExtraPause();
      if (isUserPlaying) {
        applySpeed();
        audio.play().catch(() => {});
      }
    }
    updateDisplay();
  };

  extraPauseSecSelect.onchange = () => {
    localStorage.setItem(EXTRA_PAUSE_SEC_KEY, extraPauseSecSelect.value);
    updatePlayPauseButton();
  };

  enBeforeEach.onchange = () => {
    localStorage.setItem(EN_BEFORE_EACH_STORAGE_KEY, String(enBeforeEach.checked));
    const curDay = getActiveDay();
    const curBatch = getActiveBatches()[activeBatchIndex];
    updateMediaSession(curDay, curBatch);
    if (!enBeforeEach.checked && playingEnPromptForSegIdx >= 0 && lockedCueIdx >= 0 && curBatch.cues[lockedCueIdx]) {
      const lockedCue = curBatch.cues[lockedCueIdx];
      const segs = getActiveSegments(lockedCue);
      const targetSegIdx = Math.min(playingEnPromptForSegIdx, segs.length - 1);
      const targetSeg = segs[targetSegIdx];
      clearExtraPause();
      resetSegmentTracking(targetSegIdx);
      if (targetSeg) {
        pendingRepeatSegIdx = targetSegIdx;
        seekInternally(targetSeg.seekBackTo);
      }
      if (isUserPlaying && audio.paused) {
        applySpeed();
        audio.play().catch(() => {});
      }
    }
    updateDisplay();
  };

  skipZh.onchange = () => {
    if (skipZh.checked && skipEuro.checked) {
      skipEuro.checked = false;
      localStorage.setItem(SKIP_EURO_STORAGE_KEY, "false");
    }
    localStorage.setItem(SKIP_ZH_STORAGE_KEY, String(skipZh.checked));
    const curDay = getActiveDay();
    const curBatch = getActiveBatches()[activeBatchIndex];
    applyBatchLanguageUI();
    updateMediaSession(curDay, curBatch);
    const cues = curBatch.cues;
    const t = audio.currentTime;
    const idx = cues.findIndex(c => t >= c.start && t < c.end);
    const wasPromptingForZh =
      canSkipMandarinInBatch(curDay, curBatch) &&
      skipZh.checked &&
      playingEnPromptForSegIdx >= 0 &&
      idx >= 0 &&
      playingEnPromptForSegIdx >= getActiveSegments(cues[idx]).length;
    // If user turned on Skip Mandarin while inside Mandarin (or prompting EN -> ZH), handle cleanly
    if (
      canSkipMandarinInBatch(curDay, curBatch) &&
      skipZh.checked &&
      idx >= 0 &&
      (wasPromptingForZh || (typeof cues[idx].zh_start === "number" && t >= cues[idx].zh_start))
    ) {
      if (!audio.paused || isExtraPausing) {
        clearExtraPause();
        const needsMorePasses = repeatTarget === Infinity || playerPass < repeatTarget;
        if (repeatTarget > 1 && needsMorePasses) {
          if (repeatTarget !== Infinity) playerPass += 1;
          maxRevealedRank = 0;
          resetSegmentTracking(0);
          seekInternally(cues[idx].start + 0.01);
        } else {
          const nextIdx = (idx + 1) % cues.length;
          resetRepeatTracking(nextIdx);
          seekInternally(cues[nextIdx].start + 0.01);
        }
        if (isUserPlaying && audio.paused) {
          applySpeed();
          audio.play().catch(() => {});
        }
      } else {
        // Paused on Mandarin: clear lock so resuming immediately advances past Mandarin
        lockedCueIdx = -1;
        completedCueIdx = -1;
        resetSegmentTracking(-1);
      }
    }
    updateDisplay();
  };

  skipEuro.onchange = () => {
    if (skipEuro.checked && skipZh.checked) {
      skipZh.checked = false;
      localStorage.setItem(SKIP_ZH_STORAGE_KEY, "false");
    }
    localStorage.setItem(SKIP_EURO_STORAGE_KEY, String(skipEuro.checked));
    const curDay = getActiveDay();
    const curBatch = getActiveBatches()[activeBatchIndex];
    applyBatchLanguageUI();
    updateMediaSession(curDay, curBatch);
    const cues = curBatch.cues;
    const t = audio.currentTime;
    const idx = cues.findIndex(c => t >= c.start && t < c.end);
    if (
      canSkipEuroInBatch(curDay, curBatch) &&
      skipEuro.checked &&
      idx >= 0 &&
      typeof cues[idx].en_end === "number" &&
      typeof cues[idx].zh_start === "number" &&
      t >= cues[idx].en_end &&
      t < cues[idx].zh_start
    ) {
      const segs = getActiveSegments(cues[idx]);
      const zhIdx = segs.findIndex(s => s.key === "zh");
      if (zhIdx >= 0) {
        if (!audio.paused || isExtraPausing) {
          clearExtraPause();
          lockedCueIdx = idx;
          resetSegmentTracking(zhIdx);
          pendingRepeatSegIdx = zhIdx;
          seekInternally(segs[zhIdx].seekBackTo);
          if (isUserPlaying && audio.paused) {
            applySpeed();
            audio.play().catch(() => {});
          }
        } else {
          lockedCueIdx = -1;
          completedCueIdx = -1;
          resetSegmentTracking(-1);
        }
      }
    }
    updateDisplay();
  };

  audio.addEventListener("seeking", () => {
    if (!isInternalSeek) {
      clearExtraPause();
      lockedCueIdx = -1;
      playerPass = 1;
      completedCueIdx = -1;
      maxRevealedRank = 0;
      resetSegmentTracking(-1);
    }
  });

  speedSelect.onchange = applySpeed;
  audio.addEventListener("loadedmetadata", applySpeed);
  audio.addEventListener("play", () => {
    clearExtraPause();
    isUserPlaying = true;
    applySpeed();
    updatePlayPauseButton();
    updateMediaSessionPlaybackState();
    updateMediaSessionPositionState();
    syncWakeLock();
  });
  audio.addEventListener("pause", () => {
    if (!isExtraPausing) {
      isUserPlaying = false;
      updatePlayPauseButton();
      updateMediaSessionPlaybackState();
      syncWakeLock();
    }
  });
  audio.addEventListener("ended", () => {
    if (!audio.loop) {
      isUserPlaying = false;
      clearExtraPause();
      updatePlayPauseButton();
      updateMediaSessionPlaybackState();
      syncWakeLock();
    }
  });
  showPinyin.onchange = () => {
    localStorage.setItem(PINYIN_STORAGE_KEY, String(showPinyin.checked));
    applyPinyinVisibility();
  };
  revealMode.onchange = updateDisplay;
  keepAwake.onchange = () => {
    localStorage.setItem(KEEP_AWAKE_STORAGE_KEY, String(keepAwake.checked));
    syncWakeLock();
  };
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "visible") {
      syncWakeLock();
    }
  });
  audio.addEventListener("seeked", () => {
    if (internalSeekTarget !== null && Math.abs(audio.currentTime - internalSeekTarget) < 0.5) {
      repeatCooldownUntil = 0;
      internalSeekTarget = null;
      if (awaitingEnPromptSeek) {
        awaitingEnPromptSeek = false;
      }
    }
    updateMediaSessionPositionState();
    updateDisplay();
  });
  audio.addEventListener("timeupdate", updateDisplay);
  setInterval(updateDisplay, 40);

  initMediaSessionHandlers();
  renderDayOptions();
  // Always default to the current day on load
  const defaultDayIdx = days.findIndex(d => d.id === DEFAULT_DAY_ID);
  selectDay(defaultDayIdx >= 0 ? defaultDayIdx : 0, true);

  // =========================================================================
  // DAILY EPISODES TAB (Stitched Euro C1 + Mandarin Continuous Audio)
  // =========================================================================
  const EPISODES_INDEX_URL = "https://lucashickson.github.io/daily-polyglot-player/anki-media/episodes/index.json";
  const EP_SPEED_KEY = "polyglotEpisodeSpeed";
  const modeDrillsBtn = document.getElementById("modeDrillsBtn");
  const modeEpisodesBtn = document.getElementById("modeEpisodesBtn");
  const drillsPanel = document.getElementById("drillsPanel");
  const episodesPanel = document.getElementById("episodesPanel");
  const epStatus = document.getElementById("epStatus");
  const epDateSelect = document.getElementById("epDateSelect");
  const epYesterdayBtn = document.getElementById("epYesterdayBtn");
  const epTodayBtn = document.getElementById("epTodayBtn");
  const epPlayAllBtn = document.getElementById("epPlayAllBtn");
  const epLangTabs = document.getElementById("epLangTabs");
  const epNowTitle = document.getElementById("epNowTitle");
  const epPlayBtn = document.getElementById("epPlayBtn");
  const epBack10Btn = document.getElementById("epBack10Btn");
  const epFwd10Btn = document.getElementById("epFwd10Btn");
  const epAudio = document.getElementById("epAudio");
  const epSpeed = document.getElementById("epSpeed");
  const epHideAll = document.getElementById("epHideAll");
  const epShowTgt = document.getElementById("epShowTgt");
  const epShowPy = document.getElementById("epShowPy");
  const epShowPyLabel = document.getElementById("epShowPyLabel");
  const epShowEn = document.getElementById("epShowEn");
  const epTranscript = document.getElementById("epTranscript");

  let epLoaded = false;
  let epCatalog = [];
  let epDates = [];
  let epActiveDate = "";
  let epActiveLang = "";
  let epPlayAllQueue = false;
  let epSegments = [];
  let epLineEls = [];
  let epLastSegIdx = -1;

  const savedEpSpeed = localStorage.getItem(EP_SPEED_KEY);
  if (savedEpSpeed && Array.from(epSpeed.options).some(o => o.value === savedEpSpeed)) {
    epSpeed.value = savedEpSpeed;
  }

  function applyEpTranscriptFlags() {
    episodesPanel.classList.toggle("ep-hide-all", epHideAll.checked);
    episodesPanel.classList.toggle("ep-hide-tgt", !epShowTgt.checked);
    episodesPanel.classList.toggle("ep-hide-py", !epShowPy.checked);
    episodesPanel.classList.toggle("ep-hide-en", !epShowEn.checked);
  }
  applyEpTranscriptFlags();

  function fmtDur(sec) {
    const s = Math.max(0, Math.round(sec || 0));
    const m = Math.floor(s / 60);
    const r = s % 60;
    return `${m}:${r < 10 ? "0" : ""}${r}`;
  }

  function switchAppMode(mode) {
    const showEp = mode === "episodes";
    drillsPanel.hidden = showEp;
    episodesPanel.hidden = !showEp;
    modeDrillsBtn.classList.toggle("active", !showEp);
    modeEpisodesBtn.classList.toggle("active", showEp);
    if (showEp) {
      pausePlayback();
      if (!epLoaded) loadEpisodesIndex();
    } else {
      epAudio.pause();
    }
  }

  modeDrillsBtn.onclick = () => switchAppMode("drills");
  modeEpisodesBtn.onclick = () => switchAppMode("episodes");

  async function loadEpisodesIndex() {
    epStatus.textContent = "Loading daily episodes…";
    try {
      const resp = await fetch(EPISODES_INDEX_URL + "?v=" + Date.now(), { cache: "no-store" });
      if (!resp.ok) throw new Error("HTTP " + resp.status);
      const data = await resp.json();
      epCatalog = Array.isArray(data.episodes) ? data.episodes : [];
      epLoaded = true;
      if (!epCatalog.length) {
        epStatus.textContent = "No stitched episodes published yet — they will appear automatically after the next 2:15 AM sync.";
        epTranscript.innerHTML = '<div class="ep-empty">Run the daily pipeline to generate your first continuous episodes.</div>';
        return;
      }
      epDates = Array.from(new Set(epCatalog.map(e => e.date))).sort().reverse();
      epDateSelect.innerHTML = "";
      epDates.forEach((d, idx) => {
        const opt = document.createElement("option");
        opt.value = d;
        opt.textContent = idx === 0 ? `${d} (Latest)` : (idx === 1 ? `${d} (Yesterday)` : d);
        epDateSelect.appendChild(opt);
      });
      // Default to Yesterday (index 1) for Fluency Development re-listening if available; else Latest (index 0)
      const defaultEpDate = epDates.length > 1 ? epDates[1] : epDates[0];
      selectEpisodeDate(defaultEpDate);
    } catch (err) {
      epStatus.textContent = "Daily episodes will appear here after the next 2:15 AM sync.";
      epTranscript.innerHTML = '<div class="ep-empty">No episode catalog found yet.</div>';
    }
  }

  function getEpisodesForDate(d) {
    const order = { fr: 0, es: 1, el: 2, zh: 3 };
    return epCatalog.filter(e => e.date === d).sort((a, b) => (order[a.lang] ?? 9) - (order[b.lang] ?? 9));
  }

  function selectEpisodeDate(d) {
    epActiveDate = d;
    epDateSelect.value = d;
    epTodayBtn.classList.toggle("active", epDates[0] === d);
    epYesterdayBtn.classList.toggle("active", epDates[1] === d);
    epYesterdayBtn.hidden = epDates.length < 2;
    const eps = getEpisodesForDate(d);
    epStatus.textContent = `${d} · ${eps.length} episode(s) · ${fmtDur(eps.reduce((a, e) => a + (e.durationSec || 0), 0))} total`;
    epLangTabs.innerHTML = "";
    eps.forEach(ep => {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "tab" + (ep.lang === epActiveLang ? " active" : "");
      const badge = (ep.lang === "es" ? "MX" : ep.lang.toUpperCase());
      btn.innerHTML = `${badge} · ${fmtDur(ep.durationSec)}<span>${ep.format || ""}</span>`;
      btn.onclick = () => { epPlayAllQueue = false; epPlayAllBtn.classList.remove("active"); loadEpisode(ep, false); };
      epLangTabs.appendChild(btn);
    });
    const nextEp = eps.find(e => e.lang === epActiveLang) || eps[0];
    if (nextEp) loadEpisode(nextEp, false);
  }

  async function loadEpisode(ep, autoPlay) {
    epActiveLang = ep.lang;
    Array.from(epLangTabs.children).forEach((btn, idx) => {
      const eps = getEpisodesForDate(epActiveDate);
      btn.classList.toggle("active", eps[idx] && eps[idx].lang === ep.lang);
    });
    epShowPyLabel.hidden = ep.lang !== "zh";
    epNowTitle.textContent = `${ep.langName || ep.lang.toUpperCase()} · ${ep.title} (${fmtDur(ep.durationSec)})`;
    epAudio.pause();
    epAudio.src = ep.audioUrl + "?v=" + Date.now();
    epAudio.load();
    epAudio.playbackRate = parseFloat(epSpeed.value) || 1.15;
    epPlayBtn.textContent = "▶ Play Episode";
    epPlayBtn.classList.remove("playing");
    epSegments = [];
    epLineEls = [];
    epLastSegIdx = -1;
    epTranscript.innerHTML = '<div class="ep-empty">Loading transcript…</div>';

    if ("mediaSession" in navigator) {
      try {
        navigator.mediaSession.metadata = new MediaMetadata({
          title: ep.title,
          artist: `${ep.langName || ep.lang.toUpperCase()} · ${ep.date}`,
          album: "Daily Episodes",
        });
      } catch (_) {}
    }

    try {
      const resp = await fetch(ep.jsonUrl + "?v=" + Date.now(), { cache: "no-store" });
      if (resp.ok) {
        const full = await resp.json();
        epSegments = Array.isArray(full.segments) ? full.segments : [];
        renderEpTranscript(ep.lang);
      }
    } catch (_) {
      epTranscript.innerHTML = "";
    }
    if (autoPlay) {
      epAudio.playbackRate = parseFloat(epSpeed.value) || 1.15;
      epAudio.play().catch(() => {});
    }
  }

  function renderEpTranscript(lang) {
    epTranscript.innerHTML = "";
    epLineEls = epSegments.map((seg, idx) => {
      const div = document.createElement("div");
      div.className = "ep-line" + (lang === "zh" ? " zh-line" : "");
      if (seg.speaker) {
        const sp = document.createElement("div");
        sp.className = "ep-line-spk";
        sp.textContent = seg.speaker;
        div.appendChild(sp);
      }
      const tgt = document.createElement("div");
      tgt.className = "ep-line-tgt";
      tgt.textContent = seg.target || "";
      div.appendChild(tgt);
      if (seg.pinyin) {
        const py = document.createElement("div");
        py.className = "ep-line-py";
        py.textContent = seg.pinyin;
        div.appendChild(py);
      }
      if (seg.english) {
        const en = document.createElement("div");
        en.className = "ep-line-en";
        en.textContent = seg.english;
        div.appendChild(en);
      }
      if (seg.note) {
        const nt = document.createElement("div");
        nt.className = "ep-line-note";
        nt.textContent = seg.note;
        div.appendChild(nt);
      }
      div.onclick = () => {
        epAudio.currentTime = Math.max(0, seg.start || 0);
        epAudio.playbackRate = parseFloat(epSpeed.value) || 1.15;
        epAudio.play().catch(() => {});
      };
      epTranscript.appendChild(div);
      return div;
    });
  }

  function updateEpHighlight() {
    if (!epSegments.length || episodesPanel.hidden) return;
    const t = epAudio.currentTime;
    let found = -1;
    for (let i = epSegments.length - 1; i >= 0; i--) {
      if (t >= epSegments[i].start - 0.05) { found = i; break; }
    }
    if (found !== epLastSegIdx) {
      if (epLastSegIdx >= 0 && epLineEls[epLastSegIdx]) epLineEls[epLastSegIdx].classList.remove("active");
      if (found >= 0 && epLineEls[found]) {
        epLineEls[found].classList.add("active");
        if (!epHideAll.checked && !epAudio.paused) {
          epLineEls[found].scrollIntoView({ behavior: "smooth", block: "nearest" });
        }
      }
      epLastSegIdx = found;
    }
  }

  epDateSelect.onchange = () => selectEpisodeDate(epDateSelect.value);
  epYesterdayBtn.onclick = () => { if (epDates[1]) selectEpisodeDate(epDates[1]); };
  epTodayBtn.onclick = () => { if (epDates[0]) selectEpisodeDate(epDates[0]); };
  epPlayAllBtn.onclick = () => {
    const eps = getEpisodesForDate(epActiveDate);
    if (!eps.length) return;
    epPlayAllQueue = true;
    epPlayAllBtn.classList.add("active");
    loadEpisode(eps[0], true);
  };
  epPlayBtn.onclick = () => {
    if (epAudio.paused) {
      epAudio.playbackRate = parseFloat(epSpeed.value) || 1.15;
      epAudio.play().catch(() => {});
    } else {
      epAudio.pause();
    }
  };
  epBack10Btn.onclick = () => { epAudio.currentTime = Math.max(0, epAudio.currentTime - 10); };
  epFwd10Btn.onclick = () => { epAudio.currentTime = Math.min(epAudio.duration || epAudio.currentTime + 10, epAudio.currentTime + 10); };
  epSpeed.onchange = () => {
    localStorage.setItem(EP_SPEED_KEY, epSpeed.value);
    epAudio.playbackRate = parseFloat(epSpeed.value) || 1.15;
  };
  epHideAll.onchange = applyEpTranscriptFlags;
  epShowTgt.onchange = applyEpTranscriptFlags;
  epShowPy.onchange = applyEpTranscriptFlags;
  epShowEn.onchange = applyEpTranscriptFlags;
  epAudio.addEventListener("play", () => {
    epAudio.playbackRate = parseFloat(epSpeed.value) || 1.15;
    epPlayBtn.textContent = "⏸ Pause Episode";
    epPlayBtn.classList.add("playing");
  });
  epAudio.addEventListener("pause", () => {
    epPlayBtn.textContent = "▶ Play Episode";
    epPlayBtn.classList.remove("playing");
  });
  epAudio.addEventListener("timeupdate", updateEpHighlight);
  epAudio.addEventListener("ended", () => {
    if (!epPlayAllQueue) return;
    const eps = getEpisodesForDate(epActiveDate);
    const curIdx = eps.findIndex(e => e.lang === epActiveLang);
    if (curIdx >= 0 && curIdx + 1 < eps.length) {
      loadEpisode(eps[curIdx + 1], true);
    } else {
      epPlayAllQueue = false;
      epPlayAllBtn.classList.remove("active");
    }
  });
</script>
</body>
</html>
"""


def parse_pause_ranges(
    raw_ranges: str,
    env_name: str = "PIPELINE_PAUSE_RANGES",
) -> list[tuple[date, date | None]]:
    """Parse comma/semicolon/newline-separated inclusive YYYY-MM-DD pause ranges.

    Supported formats per entry:
      - Closed range: '2026-12-12:2026-12-19' (or '2026-12-12..2026-12-19')
      - Open-ended pause: '2026-12-12:' or '2026-12-12:open' or '2026-12-12:ongoing'
      - Single paused day: '2026-12-25'
    Merges overlapping/adjacent ranges cleanly.
    """
    ranges: list[tuple[date, date | None]] = []
    for raw_token in re.split(r"[,;\n]+", raw_ranges or ""):
        token = raw_token.strip()
        if not token:
            continue
        if ":" in token:
            parts = token.split(":", 1)
        elif ".." in token:
            parts = token.split("..", 1)
        else:
            parts = [token, token]

        start_s = parts[0].strip()
        end_s = parts[1].strip()
        try:
            start_d = date.fromisoformat(start_s)
        except ValueError as exc:
            raise RuntimeError(
                f"Invalid {env_name} entry '{token}': start date '{start_s}' must be YYYY-MM-DD."
            ) from exc

        if not end_s or end_s.lower() in ("open", "ongoing", "inf", "infinity", "*"):
            end_d: date | None = None
        else:
            try:
                end_d = date.fromisoformat(end_s)
            except ValueError as exc:
                raise RuntimeError(
                    f"Invalid {env_name} entry '{token}': end date '{end_s}' must be YYYY-MM-DD or 'open'."
                ) from exc
            if end_d < start_d:
                raise RuntimeError(
                    f"Invalid {env_name} entry '{token}': end date {end_d} is before start date {start_d}."
                )
        ranges.append((start_d, end_d))

    if not ranges:
        return []

    ranges.sort(key=lambda r: (r[0], date.max if r[1] is None else r[1]))
    merged: list[tuple[date, date | None]] = [ranges[0]]
    for start_d, end_d in ranges[1:]:
        prev_start, prev_end = merged[-1]
        if prev_end is None:
            continue
        if start_d <= prev_end + timedelta(days=1):
            new_end = None if end_d is None else max(prev_end, end_d)
            merged[-1] = (prev_start, new_end)
        else:
            merged.append((start_d, end_d))
    return merged


def format_pause_ranges(ranges: list[tuple[date, date | None]]) -> str:
    if not ranges:
        return "(none)"
    return ", ".join(
        f"{s.isoformat()}:{'open' if e is None else e.isoformat()}" for s, e in ranges
    )


def find_active_pause(
    target_date: date,
    pause_ranges: list[tuple[date, date | None]],
) -> tuple[date, date | None] | None:
    for p_start, p_end in pause_ranges:
        if p_start <= target_date and (p_end is None or target_date <= p_end):
            return (p_start, p_end)
    return None


def compute_active_day_number(
    target_date: date,
    start_date: date,
    pause_ranges: list[tuple[date, date | None]],
) -> tuple[int, tuple[date, date | None] | None, int]:
    """Count non-paused days in [start_date, target_date] so resuming after a pause
    picks up at the exact next day_number without skipping any verbs, sentences, or grammar stages."""
    active_pause = find_active_pause(target_date, pause_ranges)
    if target_date < start_date:
        return (target_date - start_date).days + 1, active_pause, 0

    total_days = (target_date - start_date).days + 1
    paused_days = 0
    for p_start, p_end in pause_ranges:
        ov_start = max(p_start, start_date)
        ov_end = target_date if p_end is None else min(p_end, target_date)
        if ov_start <= ov_end:
            paused_days += (ov_end - ov_start).days + 1

    return total_days - paused_days, active_pause, paused_days


def find_calendar_date_for_active_day(
    start_date: date,
    target_day_number: int,
    pause_ranges: list[tuple[date, date | None]],
) -> date:
    """Map an explicit DAY_OVERRIDE to the target_day_number-th non-paused calendar date."""
    if target_day_number <= 0:
        return start_date + timedelta(days=target_day_number - 1)
    cur = start_date
    remaining = target_day_number - 1
    for p_start, p_end in pause_ranges:
        if p_end is not None and p_end < cur:
            continue
        if p_start <= cur:
            if p_end is None:
                return cur + timedelta(days=remaining)
            cur = p_end + timedelta(days=1)
            continue
        gap_days = (p_start - cur).days
        if remaining < gap_days:
            return cur + timedelta(days=remaining)
        remaining -= gap_days
        if p_end is None:
            return p_start + timedelta(days=remaining)
        cur = p_end + timedelta(days=1)
    return cur + timedelta(days=remaining)


def is_weekend_half_day(
    d: date,
    enabled: bool,
    weekend_start_date: date,
) -> bool:
    return enabled and d >= weekend_start_date and d.weekday() in (5, 6)


def compute_weighted_study_days(
    target_date: date,
    start_date: date,
    pause_ranges: list[tuple[date, date | None]],
    weekend_half_enabled: bool,
    weekend_half_start_date: date,
) -> float:
    """Count non-paused days in [start_date, target_date], counting Sat/Sun as 0.5 day
    from weekend_half_start_date onward so CEFR/HSK grammar pacing slows in lockstep."""
    if target_date < start_date:
        return float((target_date - start_date).days + 1)
    total = 0.0
    cur = start_date
    while cur <= target_date:
        if find_active_pause(cur, pause_ranges) is None:
            total += 0.5 if is_weekend_half_day(cur, weekend_half_enabled, weekend_half_start_date) else 1.0
        cur += timedelta(days=1)
    return round(total, 2)


def compute_cumulative_item_window(
    target_date: date,
    start_date: date,
    pause_ranges: list[tuple[date, date | None]],
    daily_count_fn,
) -> tuple[int, int]:
    """Return (prior_items_sum, today_item_count) across all non-paused days in [start_date, target_date]."""
    if target_date < start_date:
        return 0, 0
    prior = 0
    cur = start_date
    while cur < target_date:
        if find_active_pause(cur, pause_ranges) is None:
            prior += daily_count_fn(cur)
        cur += timedelta(days=1)
    today_cnt = 0 if find_active_pause(target_date, pause_ranges) is not None else daily_count_fn(target_date)
    return prior, today_cnt


def compute_llm_cost_usd(usage: dict, model_name: str = MODEL_NAME) -> float:
    r_in, r_cw, r_cr, r_out = MODEL_PRICING_PER_M.get(model_name, (1.75, 1.75, 0.175, 10.00))
    return (
        usage["input_tokens"] * r_in
        + usage["cache_write_tokens"] * r_cw
        + usage["cached_input_tokens"] * r_cr
        + usage["output_tokens"] * r_out
    ) / 1_000_000


def compute_tts_cost_usd(
    lang_providers: dict[str, str],
    tts_chars: dict[str, int],
    qwen_tts_tokens: dict[str, int] | None = None,
) -> float:
    total = 0.0
    has_qwen_tokens = bool(
        qwen_tts_tokens
        and (qwen_tts_tokens.get("input_tokens", 0) > 0 or qwen_tts_tokens.get("output_tokens", 0) > 0)
    )
    qwen_token_cost_added = False

    for lang_key, char_count in tts_chars.items():
        provider = lang_providers[lang_key]
        if provider == "qwen-audio-3.1-tts-flash" and has_qwen_tokens:
            if not qwen_token_cost_added:
                r_in, r_out = QWEN_AUDIO_31_TTS_FLASH_PRICING_PER_M
                total += (
                    qwen_tts_tokens.get("input_tokens", 0) * r_in
                    + qwen_tts_tokens.get("output_tokens", 0) * r_out
                ) / 1_000_000
                qwen_token_cost_added = True
        else:
            total += (char_count / 1000.0) * TTS_RATE_PER_1K.get(provider, 0.0)
    return total


def select_qwen_audio_31_voice(voice_slot: int, day_number: int) -> str:
    voices = QWEN_AUDIO_31_ZH_VOICES
    if QWEN_TTS_VOICE_ROTATION == "day":
        idx = (max(1, day_number) - 1) % len(voices)
    else:
        idx = ((max(1, day_number) - 1) + max(0, voice_slot)) % len(voices)
    return voices[idx]


def format_qwen_voice_pool_summary() -> str:
    unique_voices = list(dict.fromkeys(QWEN_AUDIO_31_ZH_VOICES))
    labeled = [
        f"{v}[{QWEN_AUDIO_31_VOICE_GENDERS[v]}]" if v in QWEN_AUDIO_31_VOICE_GENDERS else v
        for v in unique_voices
    ]
    if len(unique_voices) == 1:
        return f"{labeled[0]} (narrator)"
    mode_tag = "rotating per sentence" if QWEN_TTS_VOICE_ROTATION != "day" else "rotating daily"
    return f"{' / '.join(labeled)} ({mode_tag})"


def resolve_qwen_tts_endpoint(base_url_override: str, workspace_id: str) -> str:
    base = (base_url_override or "").strip().rstrip("/")
    if base:
        if base.endswith("/SpeechSynthesizer"):
            return base
        if base.endswith("/api/v1"):
            return f"{base}/services/audio/tts/SpeechSynthesizer"
        return f"{base}/api/v1/services/audio/tts/SpeechSynthesizer"
    ws = (workspace_id or "").strip()
    if ws:
        ws_clean = re.sub(r"^https?://", "", ws, flags=re.IGNORECASE).split("/", 1)[0].strip().rstrip(".")
        if ws_clean:
            host = ws_clean if "." in ws_clean else f"{ws_clean}.ap-southeast-1.maas.aliyuncs.com"
            return f"https://{host}/api/v1/services/audio/tts/SpeechSynthesizer"
    return "https://dashscope-intl.aliyuncs.com/api/v1/services/audio/tts/SpeechSynthesizer"


def get_active_voice_summary(lang_providers: dict[str, str]) -> dict[str, str]:
    summary: dict[str, str] = {}
    for lang_key in ACTIVE_TTS_LANGS:
        provider = lang_providers[lang_key]
        if provider == "chirp3_hd":
            summary[lang_key] = CHIRP_VOICES[lang_key]["name"]
        elif provider in ("inworld-tts-2", "inworld-tts-2-flash"):
            v = INWORLD_VOICES[lang_key]
            summary[lang_key] = f"{v['voice_id']} ({v['language']})"
        elif provider == "qwen-audio-3.1-tts-flash":
            summary[lang_key] = format_qwen_voice_pool_summary()
        else:
            summary[lang_key] = ELEVEN_VOICES[lang_key]["voice_id"]
    return summary


def get_provider_display_name(provider: str) -> str:
    return {
        "chirp3_hd": "Google Chirp 3 HD",
        "inworld-tts-2": "Inworld Realtime TTS-2 (inworld-tts-2)",
        "inworld-tts-2-flash": "Inworld Realtime TTS-2 Flash (inworld-tts-2-flash)",
        "eleven_v4": "ElevenLabs v4 (eleven_v4)",
        "eleven_v4_turbo": "ElevenLabs v4 Turbo (eleven_v4_turbo)",
        "qwen-audio-3.1-tts-flash": "Alibaba Qwen-Audio 3.1 TTS Flash (qwen-audio-3.1-tts-flash)",
    }.get(provider, provider)


def format_tts_providers_display(lang_providers: dict[str, str]) -> str:
    unique_providers = list(dict.fromkeys(lang_providers[k] for k in ACTIVE_TTS_LANGS))
    if len(unique_providers) == 1:
        return get_provider_display_name(unique_providers[0])
    parts: list[str] = []
    for prov in unique_providers:
        badges = "/".join(LANG_BADGES[k] for k in ACTIVE_TTS_LANGS if lang_providers[k] == prov)
        parts.append(f"{get_provider_display_name(prov)} ({badges})")
    return " + ".join(parts)


def format_tts_providers_log(lang_providers: dict[str, str]) -> str:
    unique_providers = set(lang_providers.values())
    if len(unique_providers) == 1:
        return next(iter(unique_providers))
    overrides = [f"{k}:{lang_providers[k]}" for k in ACTIVE_TTS_LANGS if lang_providers[k] != TTS_PROVIDER]
    if overrides:
        return f"{TTS_PROVIDER} ({', '.join(overrides)})"
    return ", ".join(f"{k}:{lang_providers[k]}" for k in ACTIVE_TTS_LANGS)


def get_google_workspace_services():
    oauth_raw = os.environ.get("GOOGLE_OAUTH_JSON", "").strip()
    if not oauth_raw:
        raise RuntimeError("Missing GOOGLE_OAUTH_JSON environment variable.")
    info = json.loads(oauth_raw)
    creds = Credentials.from_authorized_user_info(
        info,
        scopes=[
            "https://www.googleapis.com/auth/drive",
            "https://www.googleapis.com/auth/spreadsheets",
        ],
    )
    if creds.expired and creds.refresh_token:
        creds.refresh(Request())
    drive_service = build("drive", "v3", credentials=creds, cache_discovery=False)
    sheets_service = build("sheets", "v4", credentials=creds, cache_discovery=False)
    return drive_service, sheets_service


def get_google_tts_access_token() -> tuple[str, str]:
    sa_raw = os.environ.get("GOOGLE_TTS_SA_JSON", "").strip()
    if not sa_raw:
        raise RuntimeError("Missing GOOGLE_TTS_SA_JSON environment variable (required when any language uses chirp3_hd).")
    info = json.loads(sa_raw)
    creds = service_account.Credentials.from_service_account_info(
        info,
        scopes=["https://www.googleapis.com/auth/cloud-platform"],
    )
    creds.refresh(Request())
    return creds.token, info.get("project_id", "")


def get_or_create_drive_subfolder(drive_service, parent_id: str, subfolder_name: str) -> tuple[str, str]:
    escaped_name = subfolder_name.replace("'", "\\'")
    query = (
        f"name = '{escaped_name}' and '{parent_id}' in parents "
        f"and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
    )
    res = (
        drive_service.files()
        .list(
            q=query,
            fields="files(id, name, webViewLink)",
            pageSize=5,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        )
        .execute()
    )
    files = res.get("files", [])
    if files:
        return files[0]["id"], files[0].get("webViewLink", "")

    metadata = {
        "name": subfolder_name,
        "mimeType": "application/vnd.google-apps.folder",
        "parents": [parent_id],
    }
    created = (
        drive_service.files()
        .create(body=metadata, fields="id, webViewLink", supportsAllDrives=True)
        .execute()
    )
    return created["id"], created.get("webViewLink", "")


def upload_bytes_to_drive(
    drive_service,
    folder_id: str,
    file_name: str,
    data_bytes: bytes,
    mime_type: str,
    resumable: bool = False,
) -> str:
    escaped_name = file_name.replace("'", "\\'")
    query = f"name = '{escaped_name}' and '{folder_id}' in parents and trashed = false"
    existing = (
        drive_service.files()
        .list(
            q=query,
            fields="files(id)",
            pageSize=5,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        )
        .execute()
        .get("files", [])
    )
    media = MediaIoBaseUpload(io.BytesIO(data_bytes), mimetype=mime_type, resumable=resumable)
    if existing:
        updated = (
            drive_service.files()
            .update(
                fileId=existing[0]["id"],
                media_body=media,
                fields="id, webViewLink",
                supportsAllDrives=True,
            )
            .execute()
        )
        return updated.get("webViewLink", "")

    metadata = {"name": file_name, "parents": [folder_id]}
    created = (
        drive_service.files()
        .create(
            body=metadata,
            media_body=media,
            fields="id, webViewLink",
            supportsAllDrives=True,
        )
        .execute()
    )
    return created.get("webViewLink", "")


def fmt_lrc_time(seconds: float) -> str:
    total_cs = max(0, round(seconds * 100))
    mins, rem_cs = divmod(total_cs, 6000)
    secs, cs = divmod(rem_cs, 100)
    return f"[{mins:02d}:{secs:02d}.{cs:02d}]"


def build_lrc_text(cues: list[dict]) -> str:
    lines: list[str] = []
    for cue in cues:
        segs = cue.get("segments")
        if isinstance(segs, list) and segs:
            for seg in segs:
                k = seg["key"]
                if k == "zh":
                    zh_line = f"{cue['zh']} ({cue['pinyin']})" if cue.get("pinyin") else cue["zh"]
                    lines.append(f"{fmt_lrc_time(seg['start'])} [ZH] {zh_line}")
                else:
                    badge = LANG_BADGES.get(k, k.upper())
                    lines.append(f"{fmt_lrc_time(seg['start'])} [{badge}] {cue[k]}")
        else:
            lines.append(f"{fmt_lrc_time(cue.get('en_start', cue['start']))} [EN] {cue['en']}")
            lines.append(f"{fmt_lrc_time(cue['fr_start'])} [FR] {cue['fr']}")
            lines.append(f"{fmt_lrc_time(cue['es_start'])} [MX] {cue['es']}")
            lines.append(f"{fmt_lrc_time(cue['el_start'])} [EL] {cue['el']}")
            if cue.get("zh") and cue.get("zh_start") is not None:
                zh_line = f"{cue['zh']} ({cue['pinyin']})" if cue.get("pinyin") else cue["zh"]
                lines.append(f"{fmt_lrc_time(cue['zh_start'])} [ZH] {zh_line}")
    return "\n".join(lines) + "\n"


def build_archive_tsv(batches_payload: list[dict]) -> str:
    new_batches = [b for b in batches_payload if not b.get("isReview")]
    has_zh = any(
        cue.get("zh")
        for batch in new_batches
        for cue in batch["cues"]
    )
    buf = io.StringIO()
    writer = csv.writer(buf, delimiter="\t", lineterminator="\n")
    header = ["Batch", "Sentence #", "English", "French", "Mexican Spanish", "Modern Greek"]
    if has_zh:
        header.extend(["Mandarin", "Pinyin", "English Gloss"])
    writer.writerow(header)
    for batch in new_batches:
        seen_sent: set[int] = set()
        for cue in batch["cues"]:
            s_idx = cue["sent_idx"]
            if s_idx in seen_sent:
                continue
            seen_sent.add(s_idx)
            row = [
                batch["label"],
                s_idx + 1,
                cue["en"],
                cue["fr"],
                cue["es"],
                cue["el"],
            ]
            if has_zh:
                row.extend([cue.get("zh", ""), cue.get("pinyin", ""), cue.get("gloss", "")])
            writer.writerow(row)
    return buf.getvalue()


def archive_to_google_drive(
    drive_service,
    polyglot_folder_id: str,
    fallback_folder_id: str,
    date_str: str,
    cycle_number: int,
    day_number: int,
    batches_payload: list[dict],
    day_audio_dir: Path,
) -> tuple[str, list[dict]]:
    if polyglot_folder_id:
        base_folder_id = polyglot_folder_id
    elif fallback_folder_id:
        base_folder_id, _ = get_or_create_drive_subfolder(
            drive_service, fallback_folder_id, "Polyglot_Audio"
        )
    else:
        print("[Drive Archive] Neither POLYGLOT_OUTPUT_FOLDER_ID nor OUTPUT_FOLDER_ID is set; skipping archive.")
        return "", []

    day_folder_name = f"{date_str}_C{cycle_number:02d}_Day_{day_number:03d}"
    day_folder_id, day_folder_url = get_or_create_drive_subfolder(
        drive_service, base_folder_id, day_folder_name
    )
    prefix = f"Polyglot_C{cycle_number:02d}_Day_{day_number:03d}_{date_str}"
    uploaded_files: list[dict] = []

    for batch in batches_payload:
        if batch.get("isReview"):
            continue
        b_id = batch["id"]
        audio_rel = str(batch.get("audioSrc", "")).split("?", 1)[0].strip()
        local_mp3 = (DOCS_DIR / audio_rel) if audio_rel else (day_audio_dir / f"batch_{b_id}.mp3")
        mp3_stem = local_mp3.stem
        mp3_archive_name = f"{prefix}_{mp3_stem}.mp3"
        mp3_url = upload_bytes_to_drive(
            drive_service,
            day_folder_id,
            mp3_archive_name,
            local_mp3.read_bytes(),
            mime_type="audio/mpeg",
            resumable=True,
        )
        uploaded_files.append({"name": mp3_archive_name, "url": mp3_url})

        # Matching .lrc file so archived MP3s also display synced text offline in Android players (e.g., Musicolet)
        lrc_archive_name = f"{prefix}_{mp3_stem}.lrc"
        lrc_url = upload_bytes_to_drive(
            drive_service,
            day_folder_id,
            lrc_archive_name,
            build_lrc_text(batch["cues"]).encode("utf-8"),
            mime_type="text/plain",
            resumable=False,
        )
        uploaded_files.append({"name": lrc_archive_name, "url": lrc_url})

    tsv_archive_name = f"{prefix}_sentences.tsv"
    tsv_url = upload_bytes_to_drive(
        drive_service,
        day_folder_id,
        tsv_archive_name,
        build_archive_tsv(batches_payload).encode("utf-8"),
        mime_type="text/tab-separated-values",
        resumable=False,
    )
    uploaded_files.append({"name": tsv_archive_name, "url": tsv_url})

    print(
        f"[Drive Archive] Uploaded {len(uploaded_files)} file(s) to '{day_folder_name}' -> {day_folder_url}"
    )
    return day_folder_url, uploaded_files



def load_srs_pool(docs_dir: Path, pool_json_path: Path) -> list[dict]:
    """Load prior SRS primary-batch entries whose MP3 files still exist on disk (newest-first)."""
    if not pool_json_path.exists():
        return []
    try:
        raw = json.loads(pool_json_path.read_text(encoding="utf-8"))
        items = raw.get("entries", []) if isinstance(raw, dict) else (raw if isinstance(raw, list) else [])
    except Exception as exc:
        print(f"[SRS Pool] Could not parse existing {pool_json_path.name} ({exc}); starting fresh.")
        return []

    valid: list[dict] = []
    seen_ids: set[str] = set()
    for item in items:
        if not isinstance(item, dict):
            continue
        oid = str(item.get("originId") or item.get("date") or "").strip()
        audio_rel = str(item.get("audioRelPath") or str(item.get("audioSrc", "")).split("?", 1)[0]).strip()
        cues = item.get("cues")
        if not oid or oid in seen_ids or not audio_rel or not isinstance(cues, list) or not cues:
            continue
        if not (docs_dir / audio_rel).is_file():
            print(f"[SRS Pool] Skipping '{oid}' (audio file missing: {audio_rel}).")
            continue
        seen_ids.add(oid)
        valid.append({**item, "originId": oid, "audioRelPath": audio_rel})

    valid.sort(key=lambda e: (str(e.get("date", "")), int(e.get("dayNumber", 0))), reverse=True)
    return valid


def build_srs_review_batches(
    prior_pool: list[dict],
    current_day_id: str,
    review_offsets: tuple[int, ...],
    start_batch_id: int = 2,
) -> list[dict]:
    """Select prior SRS batches at active-study-day offsets (e.g. offsets 2, 5, 9 -> Days 3, 6, 10)."""
    if not review_offsets or not prior_pool:
        return []

    eligible_prior = [
        e for e in prior_pool
        if str(e.get("originId", "")) != current_day_id and str(e.get("date", "")) < current_day_id
    ]
    eligible_prior.sort(key=lambda e: (str(e.get("date", "")), int(e.get("dayNumber", 0))), reverse=True)

    reviews: list[dict] = []
    used_origins: set[str] = set()
    next_id = start_batch_id

    for offset in review_offsets:
        idx = offset - 1
        if idx < 0 or idx >= len(eligible_prior):
            continue
        src_entry = eligible_prior[idx]
        oid = src_entry["originId"]
        if oid in used_origins:
            continue
        used_origins.add(oid)

        study_day_label = offset + 1  # offset 2 -> Day 3, offset 5 -> Day 6, offset 9 -> Day 10
        short_range = str(src_entry.get("shortRange") or src_entry.get("range") or "").strip()
        origin_date = str(src_entry.get("date") or oid)
        try:
            short_date = date.fromisoformat(origin_date).strftime("%b %d")
        except ValueError:
            short_date = origin_date

        reviews.append({
            "id": next_id,
            "label": f"Batch {next_id} · Day {study_day_label}",
            "range": f"{short_range} · {short_date}",
            "languages": list(src_entry.get("languages") or LANG_ORDER),
            "sentenceCount": int(src_entry.get("sentenceCount") or len(src_entry["cues"])),
            "audioSrc": src_entry["audioSrc"],
            "cues": src_entry["cues"],
            "isReview": True,
            "srsDay": study_day_label,
            "srsOffset": offset,
            "originDayId": oid,
            "originDate": origin_date,
        })
        next_id += 1

    return reviews


def save_srs_pool(
    pool_json_path: Path,
    prior_pool: list[dict],
    today_pool_entry: dict | None,
    review_offsets: tuple[int, ...],
) -> list[dict]:
    """Upsert today's primary batch into docs/srs_pool.json and keep enough entries for future reviews."""
    max_needed = (max(review_offsets) + 2) if review_offsets else 0
    merged: list[dict] = []
    seen_ids: set[str] = set()

    if today_pool_entry is not None and max_needed > 0:
        oid = today_pool_entry["originId"]
        merged.append(today_pool_entry)
        seen_ids.add(oid)

    for item in prior_pool:
        oid = item.get("originId")
        if oid and oid not in seen_ids:
            seen_ids.add(oid)
            merged.append(item)

    merged.sort(key=lambda e: (str(e.get("date", "")), int(e.get("dayNumber", 0))), reverse=True)
    retained_pool = merged[:max_needed] if max_needed > 0 else []

    if retained_pool:
        pool_json_path.write_text(
            json.dumps(
                {
                    "reviewOffsets": list(review_offsets),
                    "maxEntries": max_needed,
                    "entries": retained_pool,
                },
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )
    elif pool_json_path.exists():
        pool_json_path.unlink(missing_ok=True)

    return retained_pool


def update_rolling_history(
    docs_dir: Path,
    days_dir: Path,
    history_json_path: Path,
    today_entry: dict,
    max_days: int,
    protected_audio_rel_paths: set[str] | None = None,
) -> list[dict]:
    """Merge today's drill into docs/history.json, verify MP3s exist, and prune unreferenced audio files.
    UI dropdown keeps the newest `max_days` days while reference-counted pruning preserves older
    SRS audio files still referenced by any retained UI day or upcoming review slot."""
    existing_days: list[dict] = []
    if history_json_path.exists():
        try:
            raw = json.loads(history_json_path.read_text(encoding="utf-8"))
            if isinstance(raw, dict) and isinstance(raw.get("days"), list):
                existing_days = raw["days"]
            elif isinstance(raw, list):
                existing_days = raw
        except Exception as exc:
            print(f"[History] Could not parse existing {history_json_path.name} ({exc}); starting fresh.")

    def _entry_has_all_audio(entry: dict) -> bool:
        if not isinstance(entry, dict) or not entry.get("id"):
            return False
        batches = entry.get("batches")
        if not isinstance(batches, list) or not batches:
            return False
        for batch in batches:
            audio_src = str(batch.get("audioSrc", "")).split("?", 1)[0].strip()
            if not audio_src:
                return False
            if not (docs_dir / audio_src).is_file():
                return False
        return True

    older_valid: list[dict] = []
    seen_ids = {today_entry["id"]}
    for entry in existing_days:
        eid = entry.get("id") if isinstance(entry, dict) else None
        if not eid or eid in seen_ids:
            continue
        if _entry_has_all_audio(entry):
            seen_ids.add(eid)
            older_valid.append(entry)
        else:
            print(f"[History] Dropping incomplete entry '{eid}' (missing MP3 file(s)).")

    # Sort older entries newest-first, keep up to (max_days - 1) so today_entry is always retained
    older_valid.sort(key=lambda d: (str(d.get("date", "")), int(d.get("dayNumber", 0))), reverse=True)
    retained = [today_entry] + older_valid[: max(0, max_days - 1)]
    retained.sort(key=lambda d: (str(d.get("date", "")), int(d.get("dayNumber", 0))), reverse=True)

    # Collect every MP3 path still referenced by either a retained UI day or the active SRS pool
    referenced_rel_paths: set[str] = set(protected_audio_rel_paths or ())
    for entry in retained:
        for batch in entry.get("batches", []):
            rel = str(batch.get("audioSrc", "")).split("?", 1)[0].strip()
            if rel:
                referenced_rel_paths.add(rel)

    # Prune unreferenced MP3 files and remove empty expired day folders under docs/days/
    retained_ids = {d["id"] for d in retained}
    if days_dir.exists():
        for child in days_dir.iterdir():
            if not child.is_dir():
                continue
            for mp3_file in child.glob("*.mp3"):
                rel = f"days/{child.name}/{mp3_file.name}"
                if rel not in referenced_rel_paths:
                    mp3_file.unlink(missing_ok=True)
                    print(f"[History] Pruned unreferenced audio: {rel}")
            if child.name not in retained_ids and not any(child.iterdir()):
                shutil.rmtree(child, ignore_errors=True)
                print(f"[History] Pruned expired folder: days/{child.name}")

    # Clean up any legacy root-level batch_*.mp3 files from earlier single-day versions
    for legacy_mp3 in docs_dir.glob("batch_*.mp3"):
        legacy_mp3.unlink(missing_ok=True)

    history_payload = {
        "updatedAt": today_entry["date"],
        "defaultDayId": today_entry["id"],
        "maxDays": max_days,
        "days": retained,
    }
    history_json_path.write_text(
        json.dumps(history_payload, ensure_ascii=False), encoding="utf-8"
    )
    return retained


def load_english_sentences(drive_service, sheets_service, file_id: str) -> tuple[list[str], bool]:
    meta = (
        drive_service.files()
        .get(fileId=file_id, fields="id, name, mimeType", supportsAllDrives=True)
        .execute()
    )
    mime_type = meta["mimeType"]
    name = meta["name"].lower()
    is_google_sheet = mime_type == "application/vnd.google-apps.spreadsheet"

    if is_google_sheet:
        sheet_meta = sheets_service.spreadsheets().get(spreadsheetId=file_id).execute()
        sheet_titles = [s["properties"]["title"] for s in sheet_meta.get("sheets", [])]
        target_sheet = next((t for t in sheet_titles if "log" not in t.lower()), sheet_titles[0])
        values_res = (
            sheets_service.spreadsheets()
            .values()
            .get(spreadsheetId=file_id, range=f"'{target_sheet}'!A:A")
            .execute()
        )
        raw_rows = values_res.get("values", [])
    else:
        buf = io.BytesIO()
        request = drive_service.files().get_media(fileId=file_id, supportsAllDrives=True)
        downloader = MediaIoBaseDownload(buf, request)
        done = False
        while not done:
            _, done = downloader.next_chunk()
        buf.seek(0)

        if name.endswith(".xlsx") or "spreadsheetml" in mime_type:
            wb = openpyxl.load_workbook(buf, read_only=True, data_only=True)
            target_name = next((t for t in wb.sheetnames if "log" not in t.lower()), wb.sheetnames[0])
            ws = wb[target_name]
            raw_rows = [[str(row[0]).strip() if row and row[0] is not None else ""] for row in ws.iter_rows(values_only=True)]
        else:
            raw_rows = list(csv.reader(io.StringIO(buf.getvalue().decode("utf-8-sig"))))

    # Column A holds English sentences with NO header row
    sentences: list[str] = []
    for row in raw_rows:
        if not row:
            continue
        text = re.sub(r"[\t\r\n]+", " ", str(row[0])).strip()
        text = re.sub(r"\s{2,}", " ", text)
        if text:
            sentences.append(text)
    return sentences, is_google_sheet


_ZH_TO_PINYIN_PUNCT = str.maketrans({
    "。": ".",
    "，": ",",
    "？": "?",
    "！": "!",
    "；": ";",
    "：": ":",
    "、": ",",
    "“": '"',
    "”": '"',
    "‘": "'",
    "’": "'",
    "（": "(",
    "）": ")",
})
_PINYIN_CLOSING_PUNCT_RE = re.compile(r'^[.,?!;:)"\']+$')
_PINYIN_SPACE_BEFORE_PUNCT_RE = re.compile(r'\s+([.,?!;:)"\'])')
_PINYIN_SPACE_AFTER_PUNCT_RE = re.compile(r'([.,?!;:])(?=[^\s"\'.)])')


def zh_to_pinyin(zh_text: str) -> str:
    """Generate tone-marked Hanyu Pinyin offline via pypinyin ($0 LLM cost)."""
    text = clean_text(zh_text)
    if not text or lazy_pinyin is None or PinyinStyle is None:
        return ""
    tokens = lazy_pinyin(text, style=PinyinStyle.TONE, errors="default")
    out_parts: list[str] = []
    for raw_tok in tokens:
        tok = str(raw_tok).translate(_ZH_TO_PINYIN_PUNCT).strip()
        if not tok:
            continue
        if _PINYIN_CLOSING_PUNCT_RE.match(tok):
            if out_parts:
                out_parts[-1] = out_parts[-1] + tok
            else:
                out_parts.append(tok)
        elif out_parts and out_parts[-1].endswith(("(", '"')):
            out_parts[-1] = out_parts[-1] + tok
        else:
            out_parts.append(tok)
    result = " ".join(out_parts)
    result = _PINYIN_SPACE_BEFORE_PUNCT_RE.sub(r"\1", result)
    result = _PINYIN_SPACE_AFTER_PUNCT_RE.sub(r"\1 ", result)
    return result.strip()


def load_mandarin_verbs_tsv(
    drive_service,
    folder_id: str,
    target_date_strs: list[str],
    exact_filename: str = "",
) -> tuple[list[tuple[str, str]], str]:
    """Download today's (or latest fallback) Verbs38_*.tsv from Drive as (en, zh) pairs."""
    if not folder_id:
        return [], ""

    if exact_filename:
        safe_name = exact_filename.replace("'", "\\'")
        query = f"name = '{safe_name}' and '{folder_id}' in parents and trashed = false"
    else:
        query = f"'{folder_id}' in parents and trashed = false and name contains '.tsv'"

    res = (
        drive_service.files()
        .list(
            q=query,
            fields="files(id, name, createdTime, modifiedTime)",
            pageSize=100,
            orderBy="modifiedTime desc",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        )
        .execute()
    )
    candidates = [
        f for f in res.get("files", [])
        if f.get("name", "").startswith("Verbs38_") and f.get("name", "").lower().endswith(".tsv")
    ]
    if not candidates:
        return [], ""

    chosen = None
    if exact_filename:
        chosen = candidates[0]
    else:
        for d_str in target_date_strs:
            if not d_str:
                continue
            for item in candidates:
                if f"_{d_str}_" in item["name"] or d_str in item["name"]:
                    chosen = item
                    break
            if chosen is not None:
                break
        if chosen is None:
            chosen = candidates[0]
            print(
                f"[Mandarin Verbs] No Verbs38 TSV matched {target_date_strs}; "
                f"falling back to latest available: {chosen['name']}"
            )

    buf = io.BytesIO()
    request = drive_service.files().get_media(fileId=chosen["id"], supportsAllDrives=True)
    downloader = MediaIoBaseDownload(buf, request)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    tsv_text = buf.getvalue().decode("utf-8-sig")

    pairs: list[tuple[str, str, str, str]] = []
    for row in csv.reader(io.StringIO(tsv_text), delimiter="\t"):
        if len(row) < 2:
            continue
        en = clean_text(row[0])
        zh = normalize_zh_text(row[1])
        py = clean_text(row[2]) if len(row) >= 3 else ""
        gl = clean_text(row[3]) if len(row) >= 4 else ""
        if en and zh:
            pairs.append((en, zh, py, gl))
    return pairs, chosen["name"]


def clean_text(text: str) -> str:
    s = re.sub(r"[\t\r\n]+", " ", str(text)).strip()
    return re.sub(r"\s{2,}", " ", s)


def normalize_greek(text: str) -> str:
    s = clean_text(text).replace("\u037e", ";")
    return s


def validate_translations(items: list[dict], expected_count: int) -> list[str]:
    errors: list[str] = []
    if len(items) != expected_count:
        return [f"Expected {expected_count} items, got {len(items)}."]

    for idx, item in enumerate(items, start=1):
        fr = clean_text(item.get("fr", ""))
        es = clean_text(item.get("es", ""))
        el = normalize_greek(item.get("el", ""))

        if not fr or not es or not el:
            errors.append(f"Item {idx}: empty translation field.")
            continue
        if VOSOTROS_RE.search(es):
            errors.append(f"Item {idx} Spanish '{es}' uses vosotros (use Mexican Spanish tú/usted/ustedes).")
        if not GREEK_LETTER_RE.search(el):
            errors.append(f"Item {idx} Greek '{el}' has no Greek characters.")
        if LATIN_LETTER_RE.search(el):
            errors.append(f"Item {idx} Greek '{el}' contains Latin characters (Greek script only).")
        if POLYTONIC_RE.search(el):
            errors.append(f"Item {idx} Greek '{el}' contains polytonic accents (use monotonic script).")
        if DIGIT_RE.search(fr):
            errors.append(f"Item {idx} French '{fr}' contains digits (spell out all numbers in French words).")
        if DIGIT_RE.search(es):
            errors.append(f"Item {idx} Spanish '{es}' contains digits (spell out all numbers in Spanish words).")
        if DIGIT_RE.search(el):
            errors.append(f"Item {idx} Greek '{el}' contains digits (spell out all numbers in Greek words).")
    return errors


def normalize_zh_text(text: str) -> str:
    s = clean_text(text)
    s = s.translate(str.maketrans({",": "，", "?": "？", "!": "！", ":": "：", ";": "；"}))
    s = re.sub(r"(?<=[\u4e00-\u9fff”’）！？])\.", "。", s)
    if CJK_RE.search(s):
        s = re.sub(r"(?<!\d)\.$", "。", s)
    s = re.sub(r"\s*([，。！？；：])\s*", r"\1", s)
    return s.strip()


def validate_zh_translations(items: list[dict], expected_count: int) -> list[str]:
    errors: list[str] = []
    if len(items) != expected_count:
        return [f"Expected {expected_count} Mandarin items, got {len(items)}."]

    for idx, item in enumerate(items, start=1):
        zh = normalize_zh_text(item.get("zh", ""))
        pinyin = clean_text(item.get("pinyin", ""))
        gloss = clean_text(item.get("gloss", ""))

        if not zh or not pinyin or not gloss:
            errors.append(f"Item {idx}: empty 'zh', 'pinyin', or 'gloss' field.")
            continue
        if not CJK_RE.search(zh):
            errors.append(f"Item {idx} Mandarin '{zh}' contains no Chinese characters.")
        if PINYIN_TONE_RE.search(zh):
            errors.append(f"Item {idx} Mandarin '{zh}' leaked Pinyin tone marks into 'zh'.")
        if LATIN_WORD_RE.search(zh):
            errors.append(
                f"Item {idx} Mandarin '{zh}' contains Latin word(s) (transliterate names/words into Simplified Chinese)."
            )
        if CJK_RE.search(pinyin):
            errors.append(f"Item {idx} Pinyin '{pinyin}' contains Chinese characters (Pinyin only).")
        if not LATIN_LETTER_RE.search(pinyin):
            errors.append(f"Item {idx} Pinyin '{pinyin}' contains no Latin letters.")
        if PINYIN_TONE_RE.search(gloss):
            errors.append(f"Item {idx} Gloss '{gloss}' leaked Pinyin tone marks (word-by-word English gloss only).")
    return errors


async def call_llm_translate(
    client: httpx.AsyncClient,
    model_name: str,
    openai_api_key: str,
    anthropic_api_key: str,
    dashscope_api_key: str,
    system_text: str,
    prompt: str,
    schema: dict,
    schema_name: str,
    usage: dict,
) -> list[dict]:
    if model_name.startswith("claude-"):
        payload = {
            "model": model_name,
            "max_tokens": 8192,
            "system": [{"type": "text", "text": system_text, "cache_control": {"type": "ephemeral"}}],
            "thinking": {"type": "adaptive"},
            "messages": [{"role": "user", "content": prompt}],
            "output_config": {
                "effort": "low",
                "format": {"type": "json_schema", "schema": schema},
            },
        }
        headers = {
            "x-api-key": anthropic_api_key,
            "anthropic-version": "2023-06-01",
            "content-type": "application/json",
        }
        resp = await client.post("https://api.anthropic.com/v1/messages", headers=headers, json=payload)
        data = resp.json()
        usage["llm_calls"] += 1
        if "usage" in data:
            u = data["usage"]
            usage["input_tokens"] += u.get("input_tokens", 0)
            usage["cache_write_tokens"] += u.get("cache_creation_input_tokens", 0)
            usage["cached_input_tokens"] += u.get("cache_read_input_tokens", 0)
            usage["output_tokens"] += u.get("output_tokens", 0)
        if "error" in data:
            raise RuntimeError(f"Anthropic API Error ({model_name}): {data['error']}")
        text_block = next((b for b in data.get("content", []) if b.get("type") == "text" and b.get("text")), None)
        if not text_block:
            raise RuntimeError(f"Anthropic ({model_name}) returned no text.")
        return json.loads(text_block["text"])["items"]

    is_qwen = model_name.startswith("qwen")
    endpoint_url = f"{DASHSCOPE_BASE_URL}/chat/completions" if is_qwen else "https://api.openai.com/v1/chat/completions"
    api_key = dashscope_api_key if is_qwen else openai_api_key
    provider_label = "DashScope/Qwen" if is_qwen else "OpenAI"

    payload = {
        "model": model_name,
        "reasoning_effort": "low",
        "max_completion_tokens": 8192,
        "messages": [
            {"role": "system", "content": system_text},
            {"role": "user", "content": prompt},
        ],
        "response_format": {
            "type": "json_schema",
            "json_schema": {
                "name": schema_name,
                "strict": True,
                "schema": schema,
            },
        },
    }
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json",
    }
    resp = await client.post(endpoint_url, headers=headers, json=payload)
    data = resp.json()
    usage["llm_calls"] += 1
    if "usage" in data:
        u = data["usage"]
        prompt_tokens = u.get("prompt_tokens", 0)
        cached_tokens = (u.get("prompt_tokens_details") or {}).get("cached_tokens", 0)
        usage["input_tokens"] += max(0, prompt_tokens - cached_tokens)
        usage["cached_input_tokens"] += cached_tokens
        usage["output_tokens"] += u.get("completion_tokens", 0)
    if "error" in data:
        raise RuntimeError(f"{provider_label} API Error ({model_name}): {data['error']}")
    choices = data.get("choices", [])
    if not choices:
        raise RuntimeError(f"{provider_label} ({model_name}) returned empty choices.")
    content = choices[0]["message"].get("content", "")
    if not content:
        raise RuntimeError(f"{provider_label} ({model_name}) returned empty content.")
    return json.loads(content)["items"]


async def translate_batch(
    client: httpx.AsyncClient,
    openai_api_key: str,
    anthropic_api_key: str,
    dashscope_api_key: str,
    sentences: list[str],
    usage: dict,
) -> list[dict]:
    system_text = (
        "You are a native multilingual translator creating natural, everyday spoken audio drills "
        "in Metropolitan French (fr), Mexican Spanish (es), and Modern Greek (el).\n"
        "Rules:\n"
        "- Translate meaning, tone, and conversational flow naturally—never stiff textbook calques.\n"
        "- French (fr): Everyday spoken French of France. Prefer 'on' over 'nous', avoid stiff "
        "subject-verb inversion in casual questions, and default to 'tu' unless clearly formal.\n"
        "- Mexican Spanish (es): Everyday spoken Spanish of Mexico (tú/usted/ustedes—NEVER vosotros "
        "or Spain-only slang like ordenador, zumo, coger, aparcar). Include proper ¿...? punctuation.\n"
        "- Modern Greek (el): Everyday spoken Demotic Greek (Δημοτική) in standard monotonic Greek "
        "script ONLY (no Latin/Greeklish, no polytonic accents). End Greek questions with ';'.\n"
        "- Spell out ALL numbers in full words across French (fr), Mexican Spanish (es), and Modern Greek (el)—"
        "including cardinals, ordinals, clock times, dates, years, prices, and percentages (e.g., 'trois heures', "
        "'vingt-cinq euros', 'las tres y media', 'veinte pesos', 'τρεις η ώρα', 'είκοσι ευρώ'). NEVER use Arabic digits (0-9).\n"
        "- Output clean text ready for Text-to-Speech (no parentheses, slashes, notes, or alternatives).\n"
        "- Keep the exact same order and count as the input list."
    )

    feedback = ""
    errors: list[str] = []
    for attempt in range(1, MAX_TRANSLATION_RETRIES + 1):
        prompt = (
            f"Translate these {len(sentences)} English sentences in exact order "
            f"(note: adjacent sentences may form a continuous conversation—keep pronoun register and context coherent):\n"
            f"{json.dumps(sentences, ensure_ascii=False)}{feedback}"
        )
        items = await call_llm_translate(
            client=client,
            model_name=MODEL_NAME,
            openai_api_key=openai_api_key,
            anthropic_api_key=anthropic_api_key,
            dashscope_api_key=dashscope_api_key,
            system_text=system_text,
            prompt=prompt,
            schema=TRANSLATION_SCHEMA,
            schema_name="polyglot_translations",
            usage=usage,
        )
        errors = validate_translations(items, len(sentences))
        if not errors:
            return [
                {
                    "fr": clean_text(it["fr"]),
                    "es": clean_text(it["es"]),
                    "el": normalize_greek(it["el"]),
                }
                for it in items
            ]
        print(f"  [Translate FR/MX/EL] Attempt {attempt} had {len(errors)} issue(s); retrying...")
        feedback = "\nFIX THESE ISSUES STRICTLY:\n" + "\n".join(errors[:8])

    raise RuntimeError(f"FR/MX/EL translation validation failed after {MAX_TRANSLATION_RETRIES} attempts: {errors[:5]}")


async def translate_batch_zh(
    client: httpx.AsyncClient,
    openai_api_key: str,
    anthropic_api_key: str,
    dashscope_api_key: str,
    sentences: list[str],
    zh_usage: dict,
) -> list[dict]:
    system_text = (
        "You are a native Mandarin Chinese translator creating natural, everyday spoken audio drills "
        "in contemporary Mainland Mandarin (普通话) using Simplified Chinese characters.\n"
        "Rules:\n"
        "- Translate meaning, tone, and conversational flow naturally without vocabulary restrictions—never stiff textbook calques.\n"
        "- Transliterate personal names (e.g., Sarah -> 莎拉) naturally into Simplified Chinese characters so Mandarin TTS reads them smoothly.\n"
        "- 'zh': Clean Simplified Chinese characters with standard full-width Chinese punctuation (。，！？) ONLY. "
        "NO Pinyin, NO English words, NO parentheses, slashes, notes, or alternatives.\n"
        "- 'pinyin': Accurate Hanyu Pinyin with tone marks (e.g., āáǎà) matching 'zh' exactly, spaced naturally by words, "
        "with standard punctuation and ZERO Chinese characters.\n"
        "- 'gloss': Complete word-by-word English gloss covering every Chinese word in 'zh' in order "
        "(e.g., '我 I 吃 eat 苹果 apple'); NO Pinyin tone marks and NO verbose grammar tags.\n"
        "- Keep the exact same order and count as the input list."
    )

    feedback = ""
    errors: list[str] = []
    for attempt in range(1, MAX_TRANSLATION_RETRIES + 1):
        prompt = (
            f"Translate these {len(sentences)} English sentences into natural spoken Mandarin Chinese (Simplified) "
            f"with matching tone-marked Pinyin and word-by-word English gloss in exact order "
            f"(note: adjacent sentences may form a continuous conversation—keep pronoun register and context coherent):\n"
            f"{json.dumps(sentences, ensure_ascii=False)}{feedback}"
        )
        try:
            items = await call_llm_translate(
                client=client,
                model_name=ZH_MODEL_NAME,
                openai_api_key=openai_api_key,
                anthropic_api_key=anthropic_api_key,
                dashscope_api_key=dashscope_api_key,
                system_text=system_text,
                prompt=prompt,
                schema=ZH_TRANSLATION_SCHEMA,
                schema_name="mandarin_translations",
                usage=zh_usage,
            )
        except (httpx.TimeoutException, httpx.TransportError) as exc:
            if attempt == MAX_TRANSLATION_RETRIES:
                raise RuntimeError(f"Mandarin translation network/timeout error ({ZH_MODEL_NAME}): {exc}") from exc
            print(f"  [Translate ZH/{ZH_MODEL_NAME}] Attempt {attempt} timed out ({exc}); retrying...")
            await asyncio.sleep(2.0 * attempt)
            continue

        errors = validate_zh_translations(items, len(sentences))
        if not errors:
            return [
                {
                    "zh": normalize_zh_text(it["zh"]),
                    "pinyin": clean_text(it["pinyin"]),
                    "gloss": clean_text(it["gloss"]),
                }
                for it in items
            ]
        print(f"  [Translate ZH/{ZH_MODEL_NAME}] Attempt {attempt} had {len(errors)} issue(s); retrying...")
        feedback = "\nFIX THESE ISSUES STRICTLY:\n" + "\n".join(errors[:8])

    raise RuntimeError(f"Mandarin translation validation failed after {MAX_TRANSLATION_RETRIES} attempts: {errors[:5]}")


def extract_pcm_from_wav(wav_bytes: bytes) -> bytes:
    with wave.open(io.BytesIO(wav_bytes), "rb") as wf:
        if wf.getnchannels() != 1 or wf.getsampwidth() != 2 or wf.getframerate() != SAMPLE_RATE:
            raise RuntimeError(
                f"Unexpected WAV format: {wf.getnchannels()}ch, {wf.getsampwidth()}B, {wf.getframerate()}Hz"
            )
        return wf.readframes(wf.getnframes())


def normalize_raw_pcm(pcm_bytes: bytes, label: str) -> bytes:
    if not pcm_bytes:
        raise RuntimeError(f"Empty PCM audio returned for {label}.")
    # Ensure 16-bit sample alignment (2 bytes per sample)
    if len(pcm_bytes) % 2 != 0:
        pcm_bytes = pcm_bytes[:-1]
    return pcm_bytes


class AsyncRateLimiter:
    """Enforces a smooth requests-per-minute ceiling across concurrent asyncio tasks."""

    def __init__(self, rpm: int):
        self._interval = 60.0 / max(1, rpm)
        self._lock = asyncio.Lock()
        self._next_allowed = 0.0

    async def acquire(self):
        async with self._lock:
            now = time.monotonic()
            if now < self._next_allowed:
                await asyncio.sleep(self._next_allowed - now)
                now = time.monotonic()
            self._next_allowed = now + self._interval


async def synthesize_chirp_pcm(
    client: httpx.AsyncClient,
    access_token: str,
    project_id: str,
    text: str,
    lang_key: str,
    semaphore: asyncio.Semaphore,
    tts_chars: dict,
    rate_limiter: AsyncRateLimiter | None = None,
) -> bytes:
    cfg = CHIRP_VOICES[lang_key]
    audio_config = {
        "audioEncoding": "LINEAR16",
        "sampleRateHertz": SAMPLE_RATE,
    }
    if cfg.get("speed", 1.0) != 1.0:
        audio_config["speakingRate"] = cfg["speed"]

    payload = {
        "input": {"text": text},
        "voice": {
            "languageCode": cfg["languageCode"],
            "name": cfg["name"],
        },
        "audioConfig": audio_config,
    }
    headers = {
        "Authorization": f"Bearer {access_token}",
        "Content-Type": "application/json",
    }
    if project_id:
        headers["x-goog-user-project"] = project_id

    max_attempts = 8
    for attempt in range(max_attempts):
        wait_sec = 0.0
        try:
            async with semaphore:
                if rate_limiter is not None:
                    await rate_limiter.acquire()
                resp = await client.post(
                    "https://texttospeech.googleapis.com/v1/text:synthesize",
                    headers=headers,
                    json=payload,
                )
            if resp.status_code == 200:
                audio_b64 = resp.json()["audioContent"]
                tts_chars[lang_key] += len(text)
                return extract_pcm_from_wav(base64.b64decode(audio_b64))
            if resp.status_code in (429, 500, 502, 503, 504) and attempt < max_attempts - 1:
                try:
                    retry_after = float(resp.headers.get("retry-after", "0") or 0)
                except ValueError:
                    retry_after = 0.0
                base_wait = min(30.0, 5.0 * (attempt + 1)) if resp.status_code == 429 else min(15.0, 2.0 * (attempt + 1))
                wait_sec = max(retry_after, base_wait) + random.uniform(0.3, 1.2)
                print(
                    f"  [Google Chirp TTS] HTTP {resp.status_code} ({cfg['name']}, "
                    f"attempt {attempt + 1}/{max_attempts}); retrying in {wait_sec:.1f}s..."
                )
            else:
                raise RuntimeError(
                    f"Google TTS HTTP {resp.status_code} ({cfg['name']}): {resp.text[:300]}"
                )
        except (httpx.TimeoutException, httpx.TransportError) as exc:
            if attempt == max_attempts - 1:
                raise RuntimeError(f"Google TTS network error ({cfg['name']}): {exc}") from exc
            wait_sec = min(20.0, 2.5 * (attempt + 1)) + random.uniform(0.2, 0.8)
            print(
                f"  [Google Chirp TTS] Network error ({cfg['name']}, "
                f"attempt {attempt + 1}/{max_attempts}); retrying in {wait_sec:.1f}s..."
            )

        if wait_sec > 0:
            await asyncio.sleep(wait_sec)

    raise RuntimeError(f"Google TTS failed for {cfg['name']}.")


async def synthesize_elevenlabs_pcm(
    client: httpx.AsyncClient,
    elevenlabs_api_key: str,
    model_id: str,
    text: str,
    lang_key: str,
    semaphore: asyncio.Semaphore,
    tts_chars: dict,
) -> bytes:
    cfg = ELEVEN_VOICES[lang_key]
    voice_id = cfg["voice_id"]
    url = f"https://api.elevenlabs.io/v1/text-to-speech/{voice_id}?output_format=pcm_24000"

    voice_settings = {
        "stability": 0.5,
        "similarity_boost": 0.75,
    }
    if cfg.get("speed", 1.0) != 1.0:
        voice_settings["speed"] = cfg["speed"]

    payload = {
        "text": text,
        "model_id": model_id,  # "eleven_v4" or "eleven_v4_turbo"
        "language_code": cfg["lang"],
        "voice_settings": voice_settings,
    }
    headers = {
        "xi-api-key": elevenlabs_api_key,
        "Content-Type": "application/json",
    }

    max_attempts = 7
    for attempt in range(max_attempts):
        wait_sec = 0.0
        try:
            async with semaphore:
                resp = await client.post(url, headers=headers, json=payload)
                # Brief cooldown before releasing the slot so ElevenLabs finishes
                # tearing down the server-side concurrency lease
                if ELEVEN_SLOT_COOLDOWN_SEC > 0:
                    await asyncio.sleep(ELEVEN_SLOT_COOLDOWN_SEC)

            if resp.status_code == 200:
                tts_chars[lang_key] += len(text)
                return normalize_raw_pcm(resp.content, f"{model_id}/{voice_id}")

            if resp.status_code in (429, 500, 502, 503, 504) and attempt < max_attempts - 1:
                try:
                    retry_after = float(resp.headers.get("retry-after", "0") or 0)
                except ValueError:
                    retry_after = 0.0
                wait_sec = max(retry_after, min(15.0, 2.0 * (attempt + 1))) + random.uniform(0.2, 0.8)
                print(
                    f"  [ElevenLabs] HTTP {resp.status_code} ({lang_key}, attempt {attempt + 1}/{max_attempts}); "
                    f"retrying in {wait_sec:.1f}s..."
                )
            else:
                raise RuntimeError(
                    f"ElevenLabs HTTP {resp.status_code} ({model_id}, voice={voice_id}): {resp.text[:300]}"
                )
        except (httpx.TimeoutException, httpx.TransportError) as exc:
            if attempt == max_attempts - 1:
                raise RuntimeError(f"ElevenLabs network error ({model_id}, voice={voice_id}): {exc}") from exc
            wait_sec = min(15.0, 2.0 * (attempt + 1)) + random.uniform(0.2, 0.8)
            print(
                f"  [ElevenLabs] Network error ({lang_key}, attempt {attempt + 1}/{max_attempts}); "
                f"retrying in {wait_sec:.1f}s..."
            )

        # Sleep OUTSIDE the semaphore so we don't block other slots while backing off
        if wait_sec > 0:
            await asyncio.sleep(wait_sec)

    raise RuntimeError(f"ElevenLabs TTS failed for {model_id} (voice={voice_id}).")


def decode_inworld_audio_to_pcm(raw_bytes: bytes, label: str) -> bytes:
    if raw_bytes[:4] == b"RIFF":
        return extract_pcm_from_wav(raw_bytes)
    return normalize_raw_pcm(raw_bytes, label)


async def synthesize_inworld_pcm(
    client: httpx.AsyncClient,
    inworld_api_key: str,
    model_id: str,
    text: str,
    lang_key: str,
    semaphore: asyncio.Semaphore,
    tts_chars: dict,
) -> bytes:
    cfg = INWORLD_VOICES[lang_key]
    voice_id = cfg["voice_id"]
    url = "https://api.inworld.ai/tts/v1/voice"

    audio_config = {
        "audioEncoding": "LINEAR16",
        "sampleRateHertz": SAMPLE_RATE,
    }
    if cfg.get("speed", 1.0) != 1.0:
        audio_config["speakingRate"] = cfg["speed"]

    payload = {
        "text": text,
        "voiceId": voice_id,
        "modelId": model_id,  # "inworld-tts-2" or "inworld-tts-2-flash"
        "language": cfg["language"],
        "audioConfig": audio_config,
    }
    # Natural-language steering & deliveryMode apply to Realtime TTS-2 (not Flash)
    if model_id == "inworld-tts-2":
        instruction = INWORLD_INSTRUCTION or cfg.get("instruction", "")
        if instruction:
            payload["instruction"] = instruction
        if INWORLD_DELIVERY_MODE in ("STABLE", "BALANCED", "CREATIVE"):
            payload["deliveryMode"] = INWORLD_DELIVERY_MODE

    auth_token = inworld_api_key.strip()
    if auth_token.lower().startswith("basic "):
        auth_token = auth_token[6:].strip()

    headers = {
        "Authorization": f"Basic {auth_token}",
        "Content-Type": "application/json",
    }

    max_attempts = 7
    for attempt in range(max_attempts):
        wait_sec = 0.0
        try:
            async with semaphore:
                resp = await client.post(url, headers=headers, json=payload)
                if INWORLD_SLOT_COOLDOWN_SEC > 0:
                    await asyncio.sleep(INWORLD_SLOT_COOLDOWN_SEC)

            if resp.status_code == 200:
                body = resp.json()
                audio_b64 = body.get("audioContent", "")
                if not audio_b64:
                    raise RuntimeError(f"Inworld TTS returned empty audioContent ({model_id}, voice={voice_id}).")
                usage_obj = body.get("usage") or {}
                processed = usage_obj.get("processedCharactersCount")
                tts_chars[lang_key] += int(processed) if isinstance(processed, int) and processed > 0 else len(text)
                return decode_inworld_audio_to_pcm(base64.b64decode(audio_b64), f"{model_id}/{voice_id}")

            if resp.status_code in (429, 500, 502, 503, 504) and attempt < max_attempts - 1:
                try:
                    retry_after = float(resp.headers.get("retry-after", "0") or 0)
                except ValueError:
                    retry_after = 0.0
                wait_sec = max(retry_after, min(15.0, 2.0 * (attempt + 1))) + random.uniform(0.2, 0.8)
                print(
                    f"  [Inworld] HTTP {resp.status_code} ({lang_key}, attempt {attempt + 1}/{max_attempts}); "
                    f"retrying in {wait_sec:.1f}s..."
                )
            else:
                raise RuntimeError(
                    f"Inworld HTTP {resp.status_code} ({model_id}, voice={voice_id}): {resp.text[:300]}"
                )
        except (httpx.TimeoutException, httpx.TransportError) as exc:
            if attempt == max_attempts - 1:
                raise RuntimeError(f"Inworld network error ({model_id}, voice={voice_id}): {exc}") from exc
            wait_sec = min(15.0, 2.0 * (attempt + 1)) + random.uniform(0.2, 0.8)
            print(
                f"  [Inworld] Network error ({lang_key}, attempt {attempt + 1}/{max_attempts}); "
                f"retrying in {wait_sec:.1f}s..."
            )

        if wait_sec > 0:
            await asyncio.sleep(wait_sec)

    raise RuntimeError(f"Inworld TTS failed for {model_id} (voice={voice_id}).")


async def synthesize_qwen_audio_31_pcm(
    client: httpx.AsyncClient,
    dashscope_tts_api_key: str,
    endpoint_url: str,
    text: str,
    lang_key: str,
    voice_id: str,
    instruction: str,
    semaphore: asyncio.Semaphore,
    tts_chars: dict,
    qwen_tts_tokens: dict,
    qwen_voice_counts: dict,
) -> bytes:
    input_obj: dict = {
        "text": text,
        "voice": voice_id,
        "format": "wav",
        "sample_rate": SAMPLE_RATE,
    }
    if instruction:
        input_obj["instruction"] = instruction

    payload = {
        "model": "qwen-audio-3.1-tts-flash",
        "input": input_obj,
    }
    headers = {
        "Authorization": f"Bearer {dashscope_tts_api_key}",
        "Content-Type": "application/json",
    }

    max_attempts = 8
    for attempt in range(max_attempts):
        wait_sec = 0.0
        try:
            async with semaphore:
                resp = await client.post(endpoint_url, headers=headers, json=payload)
                if QWEN_TTS_SLOT_COOLDOWN_SEC > 0:
                    await asyncio.sleep(QWEN_TTS_SLOT_COOLDOWN_SEC)

            if resp.status_code == 200:
                try:
                    body = resp.json()
                except ValueError as exc:
                    raise RuntimeError(
                        f"Qwen-Audio TTS returned non-JSON HTTP 200 (voice={voice_id}): {resp.text[:250]}"
                    ) from exc

                if body.get("code") or body.get("error"):
                    err_detail = body.get("message") or body.get("error") or str(body)
                    raise RuntimeError(
                        f"Qwen-Audio TTS API error (voice={voice_id}): {err_detail}"
                    )

                audio_obj = (body.get("output") or {}).get("audio") or {}
                audio_b64 = (audio_obj.get("data") or "").strip()
                audio_url = (audio_obj.get("url") or "").strip()

                if audio_b64:
                    raw_bytes = base64.b64decode(audio_b64)
                elif audio_url:
                    dl_resp = await client.get(audio_url)
                    if dl_resp.status_code != 200:
                        if dl_resp.status_code in (429, 500, 502, 503, 504) and attempt < max_attempts - 1:
                            wait_sec = min(15.0, 2.0 * (attempt + 1)) + random.uniform(0.2, 0.8)
                            print(
                                f"  [Qwen-Audio TTS] Audio download HTTP {dl_resp.status_code} ({voice_id}, "
                                f"attempt {attempt + 1}/{max_attempts}); retrying in {wait_sec:.1f}s..."
                            )
                            await asyncio.sleep(wait_sec)
                            continue
                        raise RuntimeError(
                            f"Qwen-Audio TTS audio download HTTP {dl_resp.status_code} (voice={voice_id})."
                        )
                    raw_bytes = dl_resp.content
                else:
                    raise RuntimeError(
                        f"Qwen-Audio TTS returned neither audio data nor URL (voice={voice_id}): {str(body)[:300]}"
                    )

                usage_obj = body.get("usage") or {}
                chars_billed = usage_obj.get("characters")
                tts_chars[lang_key] += int(chars_billed) if isinstance(chars_billed, int) and chars_billed > 0 else len(text)
                in_tok = usage_obj.get("input_tokens")
                out_tok = usage_obj.get("output_tokens")
                if isinstance(in_tok, int) and in_tok > 0:
                    qwen_tts_tokens["input_tokens"] += in_tok
                if isinstance(out_tok, int) and out_tok > 0:
                    qwen_tts_tokens["output_tokens"] += out_tok
                qwen_voice_counts[voice_id] = qwen_voice_counts.get(voice_id, 0) + 1

                if raw_bytes[:4] == b"RIFF":
                    return extract_pcm_from_wav(raw_bytes)
                return normalize_raw_pcm(raw_bytes, f"qwen-audio-3.1-tts-flash/{voice_id}")

            if resp.status_code in (429, 500, 502, 503, 504) and attempt < max_attempts - 1:
                try:
                    retry_after = float(resp.headers.get("retry-after", "0") or 0)
                except ValueError:
                    retry_after = 0.0
                wait_sec = max(retry_after, min(15.0, 2.0 * (attempt + 1))) + random.uniform(0.2, 0.8)
                print(
                    f"  [Qwen-Audio TTS] HTTP {resp.status_code} ({lang_key}/{voice_id}, "
                    f"attempt {attempt + 1}/{max_attempts}); retrying in {wait_sec:.1f}s..."
                )
            else:
                raise RuntimeError(
                    f"Qwen-Audio TTS HTTP {resp.status_code} (voice={voice_id}, endpoint={endpoint_url}): "
                    f"{resp.text[:300]}"
                )
        except (httpx.TimeoutException, httpx.TransportError) as exc:
            if attempt == max_attempts - 1:
                raise RuntimeError(f"Qwen-Audio TTS network error (voice={voice_id}): {exc}") from exc
            wait_sec = min(15.0, 2.0 * (attempt + 1)) + random.uniform(0.2, 0.8)
            print(
                f"  [Qwen-Audio TTS] Network error ({lang_key}/{voice_id}, "
                f"attempt {attempt + 1}/{max_attempts}); retrying in {wait_sec:.1f}s..."
            )

        if wait_sec > 0:
            await asyncio.sleep(wait_sec)

    raise RuntimeError(f"Qwen-Audio TTS failed for voice={voice_id}.")


async def synthesize_pcm(
    client: httpx.AsyncClient,
    tts_ctx: dict,
    text: str,
    lang_key: str,
    tts_chars: dict,
    voice_slot: int = 0,
) -> bytes:
    provider = tts_ctx["lang_providers"][lang_key]
    semaphore = tts_ctx["semaphores"][provider]
    if provider == "chirp3_hd":
        return await synthesize_chirp_pcm(
            client=client,
            access_token=tts_ctx["gcp_token"],
            project_id=tts_ctx["gcp_project_id"],
            text=text,
            lang_key=lang_key,
            semaphore=semaphore,
            tts_chars=tts_chars,
            rate_limiter=tts_ctx.get("chirp_rate_limiter"),
        )
    if provider in ("inworld-tts-2", "inworld-tts-2-flash"):
        return await synthesize_inworld_pcm(
            client=client,
            inworld_api_key=tts_ctx["inworld_api_key"],
            model_id=provider,
            text=text,
            lang_key=lang_key,
            semaphore=semaphore,
            tts_chars=tts_chars,
        )
    if provider in ("eleven_v4", "eleven_v4_turbo"):
        return await synthesize_elevenlabs_pcm(
            client=client,
            elevenlabs_api_key=tts_ctx["eleven_api_key"],
            model_id=provider,
            text=text,
            lang_key=lang_key,
            semaphore=semaphore,
            tts_chars=tts_chars,
        )
    if provider == "qwen-audio-3.1-tts-flash":
        voice_id = select_qwen_audio_31_voice(
            voice_slot=voice_slot,
            day_number=tts_ctx.get("day_number", 1),
        )
        instruction = QWEN_TTS_INSTRUCTION_ZH if lang_key == "zh" else ""
        return await synthesize_qwen_audio_31_pcm(
            client=client,
            dashscope_tts_api_key=tts_ctx["dashscope_tts_api_key"],
            endpoint_url=tts_ctx["qwen_tts_endpoint"],
            text=text,
            lang_key=lang_key,
            voice_id=voice_id,
            instruction=instruction,
            semaphore=semaphore,
            tts_chars=tts_chars,
            qwen_tts_tokens=tts_ctx["qwen_tts_tokens"],
            qwen_voice_counts=tts_ctx["qwen_voice_counts"],
        )
    raise RuntimeError(f"Unsupported TTS provider for '{lang_key}': {provider}")


def silence_pcm(seconds: float) -> bytes:
    return b"\x00\x00" * int(SAMPLE_RATE * seconds)


async def build_single_batch(
    client: httpx.AsyncClient,
    openai_api_key: str,
    anthropic_api_key: str,
    dashscope_api_key: str,
    tts_ctx: dict,
    batch_en: list[str],
    mp3_path: Path,
    usage: dict,
    zh_usage: dict,
    tts_chars: dict,
    sentence_repeats: int = 1,
    translation_repeats: int = 1,
    voice_slot_base: int = 0,
) -> list[dict]:
    # Translate FR/MX/EL (primary LLM), and ZH+Pinyin (Qwen4-Max) only when ENABLE_MANDARIN is True
    if ENABLE_MANDARIN:
        west_translations, zh_translations = await asyncio.gather(
            translate_batch(client, openai_api_key, anthropic_api_key, dashscope_api_key, batch_en, usage),
            translate_batch_zh(client, openai_api_key, anthropic_api_key, dashscope_api_key, batch_en, zh_usage),
        )
        translations = [
            {**w, **z} for w, z in zip(west_translations, zh_translations)
        ]
    else:
        west_translations = await translate_batch(
            client, openai_api_key, anthropic_api_key, dashscope_api_key, batch_en, usage
        )
        translations = [
            {**w, "zh": "", "pinyin": "", "gloss": ""} for w in west_translations
        ]

    # Synthesize active languages concurrently (each provider uses its own concurrency semaphore);
    # Mandarin TTS always uses Hanzi only when enabled.
    async def synth_row(row_offset: int, en_t: str, tr: dict) -> tuple[bytes, bytes, bytes, bytes, bytes | None]:
        slot = voice_slot_base + row_offset
        tasks = [
            synthesize_pcm(client, tts_ctx, en_t, "en", tts_chars, voice_slot=slot),
            synthesize_pcm(client, tts_ctx, tr["fr"], "fr", tts_chars, voice_slot=slot),
            synthesize_pcm(client, tts_ctx, tr["es"], "es", tts_chars, voice_slot=slot),
            synthesize_pcm(client, tts_ctx, tr["el"], "el", tts_chars, voice_slot=slot),
        ]
        if ENABLE_MANDARIN:
            tasks.append(synthesize_pcm(client, tts_ctx, tr["zh"], "zh", tts_chars, voice_slot=slot))
        results = await asyncio.gather(*tasks)
        zh_pcm = results[4] if ENABLE_MANDARIN else None
        return results[0], results[1], results[2], results[3], zh_pcm

    row_audios = await asyncio.gather(
        *[synth_row(i, en_t, tr) for i, (en_t, tr) in enumerate(zip(batch_en, translations))]
    )

    pause_bytes = silence_pcm(PAUSE_SEC)
    pause_dur = len(pause_bytes) / BYTES_PER_SEC

    # Split sentence-boundary silence into 0.5s lead-in before EN + remaining trailing silence
    # after the last language. Normal 1x playback keeps the exact same PAUSE_SEC gap between
    # sentences, while live repeats get a ~0.65s silent cushion before the next EN starts.
    lead_in_sec = min(0.5, max(0.0, PAUSE_SEC / 2.0))
    trail_sec = max(0.0, PAUSE_SEC - lead_in_sec)
    lead_in_bytes = silence_pcm(lead_in_sec)
    trail_bytes = silence_pcm(trail_sec)
    lead_in_dur = len(lead_in_bytes) / BYTES_PER_SEC
    trail_dur = len(trail_bytes) / BYTES_PER_SEC

    chunks: list[bytes] = []
    cues: list[dict] = []
    current_time = 0.0

    for sent_idx, (en_text, tr, (en_pcm, fr_pcm, es_pcm, el_pcm, zh_pcm)) in enumerate(
        zip(batch_en, translations, row_audios)
    ):
        lang_clips: list[tuple[str, bytes, float, int]] = [
            ("en", en_pcm, len(en_pcm) / BYTES_PER_SEC, 1),  # English always plays once per set
            ("fr", fr_pcm, len(fr_pcm) / BYTES_PER_SEC, translation_repeats),
            ("es", es_pcm, len(es_pcm) / BYTES_PER_SEC, translation_repeats),
            ("el", el_pcm, len(el_pcm) / BYTES_PER_SEC, translation_repeats),
        ]
        if ENABLE_MANDARIN and zh_pcm is not None:
            lang_clips.append(("zh", zh_pcm, len(zh_pcm) / BYTES_PER_SEC, translation_repeats))

        # Reuse the exact same synthesized PCM buffers for baked-in repeats ($0 extra TTS cost)
        for pass_num in range(1, sentence_repeats + 1):
            start_t = current_time
            t_cursor = start_t + lead_in_dur
            chunks.append(lead_in_bytes)

            # Build flattened list of (key, pcm, dur, baked_pass, baked_passes)
            flat_clips: list[tuple[str, bytes, float, int, int]] = []
            for key, pcm_buf, dur, rep_count in lang_clips:
                for r_idx in range(1, rep_count + 1):
                    flat_clips.append((key, pcm_buf, dur, r_idx, rep_count))

            segments: list[dict] = []
            first_start: dict[str, float] = {}
            last_end: dict[str, float] = {}
            prev_end_t = start_t

            for c_idx, (key, pcm_buf, dur, b_pass, b_passes) in enumerate(flat_clips):
                is_last_clip = c_idx == len(flat_clips) - 1
                clip_start = t_cursor
                clip_end = clip_start + dur
                after_bytes = trail_bytes if is_last_clip else pause_bytes
                after_dur = trail_dur if is_last_clip else pause_dur
                next_t = clip_end + after_dur

                if key not in first_start:
                    first_start[key] = clip_start
                last_end[key] = clip_end

                segments.append({
                    "key": key,
                    "start": round(clip_start, 3),
                    "end": round(clip_end, 3),
                    "prev_end": round(prev_end_t, 3),
                    "next": round(next_t, 3),
                    "baked_pass": b_pass,
                    "baked_passes": b_passes,
                })
                chunks.extend([pcm_buf, after_bytes])
                prev_end_t = clip_end
                t_cursor = next_t

            end_t = t_cursor
            last_key = flat_clips[-1][0]
            last_speech_end = last_end[last_key]
            if trail_dur >= 0.20:
                repeat_at = last_speech_end + max(0.0, trail_dur - 0.15)
            else:
                repeat_at = max(last_speech_end, end_t - 0.05)

            if ENABLE_MANDARIN and zh_pcm is not None:
                zh_start = first_start["zh"]
                zh_end = last_end["zh"]
                el_end_final = last_end["el"]
                if pause_dur >= 0.20:
                    el_repeat_at = el_end_final + min(0.35, max(0.0, pause_dur - 0.15))
                else:
                    el_repeat_at = max(el_end_final, zh_start - 0.05)
            else:
                zh_start = None
                zh_end = None
                el_repeat_at = repeat_at

            cue_obj = {
                "sent_idx": sent_idx,
                "baked_pass": pass_num,
                "baked_passes": sentence_repeats,
                "baked_trans_passes": translation_repeats,
                "en": en_text,
                "fr": tr["fr"],
                "es": tr["es"],
                "el": tr["el"],
                "zh": tr["zh"],
                "pinyin": tr["pinyin"],
                "gloss": tr.get("gloss", ""),
                "start": round(start_t, 3),
                "en_start": round(first_start["en"], 3),
                "en_end": round(last_end["en"], 3),
                "fr_start": round(first_start["fr"], 3),
                "fr_end": round(last_end["fr"], 3),
                "es_start": round(first_start["es"], 3),
                "es_end": round(last_end["es"], 3),
                "el_start": round(first_start["el"], 3),
                "el_end": round(last_end["el"], 3),
                "el_repeat_at": round(el_repeat_at, 3),
                "repeat_at": round(repeat_at, 3),
                "end": round(end_t, 3),
                "segments": segments,
            }
            if zh_start is not None and zh_end is not None:
                cue_obj["zh_start"] = round(zh_start, 3)
                cue_obj["zh_end"] = round(zh_end, 3)

            cues.append(cue_obj)
            current_time = end_t

    with wave.open(str(TMP_WAV), "wb") as wf:
        wf.setnchannels(1)
        wf.setsampwidth(2)
        wf.setframerate(SAMPLE_RATE)
        wf.writeframes(b"".join(chunks))

    subprocess.run(
        ["ffmpeg", "-y", "-i", str(TMP_WAV), "-b:a", "96k", str(mp3_path)],
        check=True,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    TMP_WAV.unlink(missing_ok=True)
    return cues


async def build_bilingual_zh_batch(
    client: httpx.AsyncClient,
    openai_api_key: str,
    anthropic_api_key: str,
    dashscope_api_key: str,
    tts_ctx: dict,
    pairs: list[tuple[str, str, str, str]],
    mp3_path: Path,
    usage: dict,
    tts_chars: dict,
    verbs_tts_chars: dict,
    verbs_qwen_tts_tokens: dict,
    include_polyglot: bool = True,
    sentence_repeats: int = 1,
    translation_repeats: int = 1,
    voice_slot_base: int = 0,
) -> list[dict]:
    """Synthesize a Mandarin verb audio batch from pre-generated Verbs38 TSV rows.
    When include_polyglot=True, translates EN -> FR/MX/EL in chunks of 25 and synthesizes
    EN -> FR -> MX -> EL -> ZH (using Chirp 3 HD for EN/FR/MX/EL by default).
    """
    pinyins = [py or zh_to_pinyin(zh) for _, zh, py, _ in pairs]

    west_translations: list[dict] = []
    if include_polyglot:
        en_list = [en for en, _, _, _ in pairs]
        chunk_size = 25
        en_chunks = [en_list[i : i + chunk_size] for i in range(0, len(en_list), chunk_size)]
        chunk_results = await asyncio.gather(
            *[
                translate_batch(
                    client, openai_api_key, anthropic_api_key, dashscope_api_key, ch, usage
                )
                for ch in en_chunks
            ]
        )
        for res_chunk in chunk_results:
            west_translations.extend(res_chunk)
    else:
        west_translations = [{"fr": "", "es": "", "el": ""} for _ in pairs]

    async def synth_row(row_offset: int, en_t: str, zh_t: str, tr: dict) -> dict[str, bytes]:
        slot = voice_slot_base + row_offset
        if include_polyglot:
            en_pcm, fr_pcm, es_pcm, el_pcm, zh_pcm = await asyncio.gather(
                synthesize_pcm(client, tts_ctx, en_t, "en", tts_chars, voice_slot=slot),
                synthesize_pcm(client, tts_ctx, tr["fr"], "fr", tts_chars, voice_slot=slot),
                synthesize_pcm(client, tts_ctx, tr["es"], "es", tts_chars, voice_slot=slot),
                synthesize_pcm(client, tts_ctx, tr["el"], "el", tts_chars, voice_slot=slot),
                synthesize_pcm(client, tts_ctx, zh_t, "zh", tts_chars, voice_slot=slot),
            )
            return {"en": en_pcm, "fr": fr_pcm, "es": es_pcm, "el": el_pcm, "zh": zh_pcm}
        en_pcm, zh_pcm = await asyncio.gather(
            synthesize_pcm(client, tts_ctx, en_t, "en", tts_chars, voice_slot=slot),
            synthesize_pcm(client, tts_ctx, zh_t, "zh", tts_chars, voice_slot=slot),
        )
        return {"en": en_pcm, "zh": zh_pcm}

    tracked_langs = ("en", "fr", "es", "el", "zh") if include_polyglot else ("en", "zh")
    before_chars = {k: tts_chars.get(k, 0) for k in tracked_langs}
    q_toks = tts_ctx["qwen_tts_tokens"]
    before_q_in = q_toks["input_tokens"]
    before_q_out = q_toks["output_tokens"]
    row_audios = await asyncio.gather(
        *[
            synth_row(i, en_t, zh_t, tr)
            for i, ((en_t, zh_t, _, _), tr) in enumerate(zip(pairs, west_translations))
        ]
    )
    for k in tracked_langs:
        verbs_tts_chars[k] = verbs_tts_chars.get(k, 0) + (tts_chars.get(k, 0) - before_chars[k])
    verbs_qwen_tts_tokens["input_tokens"] += q_toks["input_tokens"] - before_q_in
    verbs_qwen_tts_tokens["output_tokens"] += q_toks["output_tokens"] - before_q_out

    pause_bytes = silence_pcm(PAUSE_SEC)
    pause_dur = len(pause_bytes) / BYTES_PER_SEC
    lead_in_sec = min(0.5, max(0.0, PAUSE_SEC / 2.0))
    trail_sec = max(0.0, PAUSE_SEC - lead_in_sec)
    lead_in_bytes = silence_pcm(lead_in_sec)
    trail_bytes = silence_pcm(trail_sec)
    lead_in_dur = len(lead_in_bytes) / BYTES_PER_SEC
    trail_dur = len(trail_bytes) / BYTES_PER_SEC

    chunks: list[bytes] = []
    cues: list[dict] = []
    current_time = 0.0

    for sent_idx, ((en_text, zh_text, _, gloss_text), tr, py_text, pcm_map) in enumerate(
        zip(pairs, west_translations, pinyins, row_audios)
    ):
        lang_clips: list[tuple[str, bytes, float, int]] = [
            ("en", pcm_map["en"], len(pcm_map["en"]) / BYTES_PER_SEC, 1),  # English plays once per set
        ]
        if include_polyglot:
            lang_clips.extend([
                ("fr", pcm_map["fr"], len(pcm_map["fr"]) / BYTES_PER_SEC, translation_repeats),
                ("es", pcm_map["es"], len(pcm_map["es"]) / BYTES_PER_SEC, translation_repeats),
                ("el", pcm_map["el"], len(pcm_map["el"]) / BYTES_PER_SEC, translation_repeats),
            ])
        lang_clips.append(("zh", pcm_map["zh"], len(pcm_map["zh"]) / BYTES_PER_SEC, translation_repeats))

        for pass_num in range(1, sentence_repeats + 1):
            start_t = current_time
            t_cursor = start_t + lead_in_dur
            chunks.append(lead_in_bytes)

            flat_clips: list[tuple[str, bytes, float, int, int]] = []
            for key, pcm_buf, dur, rep_count in lang_clips:
                for r_idx in range(1, rep_count + 1):
                    flat_clips.append((key, pcm_buf, dur, r_idx, rep_count))

            segments: list[dict] = []
            first_start: dict[str, float] = {}
            last_end: dict[str, float] = {}
            prev_end_t = start_t

            for c_idx, (key, pcm_buf, dur, b_pass, b_passes) in enumerate(flat_clips):
                is_last_clip = c_idx == len(flat_clips) - 1
                clip_start = t_cursor
                clip_end = clip_start + dur
                after_bytes = trail_bytes if is_last_clip else pause_bytes
                after_dur = trail_dur if is_last_clip else pause_dur
                next_t = clip_end + after_dur

                if key not in first_start:
                    first_start[key] = clip_start
                last_end[key] = clip_end

                segments.append({
                    "key": key,
                    "start": round(clip_start, 3),
                    "end": round(clip_end, 3),
                    "prev_end": round(prev_end_t, 3),
                    "next": round(next_t, 3),
                    "baked_pass": b_pass,
                    "baked_passes": b_passes,
                })
                chunks.extend([pcm_buf, after_bytes])
                prev_end_t = clip_end
                t_cursor = next_t

            end_t = t_cursor
            last_speech_end = last_end["zh"]
            if trail_dur >= 0.20:
                repeat_at = last_speech_end + max(0.0, trail_dur - 0.15)
            else:
                repeat_at = max(last_speech_end, end_t - 0.05)

            cue_obj = {
                "sent_idx": sent_idx,
                "baked_pass": pass_num,
                "baked_passes": sentence_repeats,
                "baked_trans_passes": translation_repeats,
                "en": en_text,
                "fr": tr["fr"],
                "es": tr["es"],
                "el": tr["el"],
                "zh": zh_text,
                "pinyin": py_text,
                "gloss": gloss_text,
                "start": round(start_t, 3),
                "en_start": round(first_start["en"], 3),
                "en_end": round(last_end["en"], 3),
                "zh_start": round(first_start["zh"], 3),
                "zh_end": round(last_end["zh"], 3),
                "repeat_at": round(repeat_at, 3),
                "end": round(end_t, 3),
                "segments": segments,
            }
            if include_polyglot:
                el_end_final = last_end["el"]
                if pause_dur >= 0.20:
                    el_repeat_at = el_end_final + min(0.35, max(0.0, pause_dur - 0.15))
                else:
                    el_repeat_at = max(el_end_final, first_start["zh"] - 0.05)
                cue_obj.update({
                    "fr_start": round(first_start["fr"], 3),
                    "fr_end": round(last_end["fr"], 3),
                    "es_start": round(first_start["es"], 3),
                    "es_end": round(last_end["es"], 3),
                    "el_start": round(first_start["el"], 3),
                    "el_end": round(last_end["el"], 3),
                    "el_repeat_at": round(el_repeat_at, 3),
                })
            cues.append(cue_obj)
            current_time = end_t

    with wave.open(str(TMP_WAV), "wb") as wf:
        wf.setnchannels(1)
        wf.setsampwidth(2)
        wf.setframerate(SAMPLE_RATE)
        wf.writeframes(b"".join(chunks))

    subprocess.run(
        ["ffmpeg", "-y", "-i", str(TMP_WAV), "-b:a", "96k", str(mp3_path)],
        check=True,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    TMP_WAV.unlink(missing_ok=True)
    return cues


def append_run_log(sheets_service, spreadsheet_id: str, entry: dict):
    try:
        meta = sheets_service.spreadsheets().get(spreadsheetId=spreadsheet_id).execute()
        sheet_titles = [s["properties"]["title"] for s in meta.get("sheets", [])]
        if "Logs" not in sheet_titles:
            sheets_service.spreadsheets().batchUpdate(
                spreadsheetId=spreadsheet_id,
                body={"requests": [{"addSheet": {"properties": {"title": "Logs"}}}]},
            ).execute()
            headers = [[
                "Timestamp", "Date", "Cycle", "Day", "Status", "Model",
                "Batches", "Sentences", "TTS Chars", "Runtime (s)",
                "LLM In Tokens", "LLM Out Tokens", "Est. LLM Cost (USD)",
                "Drive Archive URL", "TTS Provider", "Est. TTS Cost (USD)",
            ]]
            sheets_service.spreadsheets().values().append(
                spreadsheetId=spreadsheet_id,
                range="Logs!A1",
                valueInputOption="USER_ENTERED",
                body={"values": headers},
            ).execute()

        row = [[
            entry["timestamp"],
            entry["date_str"],
            entry["cycle_number"],
            entry["day_number"],
            entry["status"],
            f"{MODEL_NAME} + {ZH_MODEL_NAME}" if ENABLE_MANDARIN else MODEL_NAME,
            entry["batches_label"],
            entry["total_sentences"],
            entry["total_tts_chars"],
            round(entry["elapsed_seconds"], 1),
            entry["input_tokens"],
            entry["output_tokens"],
            round(entry["estimated_llm_cost_usd"], 5),
            entry.get("drive_archive_url", ""),
            entry["tts_provider"],
            round(entry["estimated_tts_cost_usd"], 5),
        ]]
        sheets_service.spreadsheets().values().append(
            spreadsheetId=spreadsheet_id,
            range="Logs!A1",
            valueInputOption="USER_ENTERED",
            body={"values": row},
        ).execute()
    except Exception as exc:
        print(f"[Warning] Failed to append run log to Sheets: {exc}")


def write_step_summary(markdown_text: str):
    summary_path = os.environ.get("GITHUB_STEP_SUMMARY", "").strip()
    if summary_path:
        try:
            with open(summary_path, "a", encoding="utf-8") as fh:
                fh.write(markdown_text + "\n")
        except Exception as exc:
            print(f"[Warning] Could not write GITHUB_STEP_SUMMARY: {exc}")


async def main():
    start_time = time.time()
    ARTIFACTS_DIR.mkdir(parents=True, exist_ok=True)
    DOCS_DIR.mkdir(parents=True, exist_ok=True)

    if TTS_PROVIDER not in VALID_TTS_PROVIDERS:
        raise RuntimeError(
            f"Invalid TTS_PROVIDER '{TTS_PROVIDER}'. Choose one of: {sorted(VALID_TTS_PROVIDERS)}"
        )
    for lang_key, prov in LANG_TTS_PROVIDERS.items():
        if prov not in VALID_TTS_PROVIDERS:
            raise RuntimeError(
                f"Invalid TTS provider '{prov}' for language '{lang_key}'. "
                f"Choose one of: {sorted(VALID_TTS_PROVIDERS)}"
            )

    usage = {
        "llm_calls": 0,
        "input_tokens": 0,
        "cache_write_tokens": 0,
        "cached_input_tokens": 0,
        "output_tokens": 0,
    }
    zh_usage = {
        "llm_calls": 0,
        "input_tokens": 0,
        "cache_write_tokens": 0,
        "cached_input_tokens": 0,
        "output_tokens": 0,
    }
    tts_chars = {k: 0 for k in ACTIVE_TTS_LANGS}
    verbs_tts_chars = {k: 0 for k in ACTIVE_TTS_LANGS}
    qwen_tts_tokens = {"input_tokens": 0, "output_tokens": 0}
    verbs_qwen_tts_tokens = {"input_tokens": 0, "output_tokens": 0}
    qwen_voice_counts: dict[str, int] = {}

    openai_api_key = os.environ.get("OPENAI_API_KEY", "").strip()
    anthropic_api_key = os.environ.get("ANTHROPIC_API_KEY", "").strip()
    dashscope_api_key = os.environ.get("DASHSCOPE_API_KEY", "").strip()
    dashscope_tts_api_key = os.environ.get("DASHSCOPE_TTS_API_KEY", "").strip()
    dashscope_tts_workspace_id = os.environ.get("DASHSCOPE_TTS_WORKSPACE_ID", "").strip()
    dashscope_tts_base_url = os.environ.get("DASHSCOPE_TTS_BASE_URL", "").strip()
    elevenlabs_api_key = os.environ.get("ELEVENLABS_API_KEY", "").strip()
    inworld_api_key = os.environ.get("INWORLD_API_KEY", "").strip()
    spreadsheet_id = os.environ.get("POLYGLOT_SPREADSHEET_ID", "").strip()
    polyglot_output_folder_id = os.environ.get("POLYGLOT_OUTPUT_FOLDER_ID", "").strip()
    verbs38_output_folder_id = os.environ.get("VERBS38_OUTPUT_FOLDER_ID", "").strip()
    fallback_output_folder_id = os.environ.get("OUTPUT_FOLDER_ID", "").strip()
    tz_name = os.environ.get("TIMEZONE", "America/Chicago").strip()
    start_date_str = os.environ.get("START_DATE", DEFAULT_START_DATE).strip()
    pipeline_pause_ranges_raw = os.environ.get("PIPELINE_PAUSE_RANGES", "").strip()
    pages_url = os.environ.get("PAGES_URL", "https://lucashickson.github.io/daily-polyglot-player/").strip()

    if not spreadsheet_id:
        raise RuntimeError("POLYGLOT_SPREADSHEET_ID secret must be set.")

    active_models = [("POLYGLOT_MODEL", MODEL_NAME)]
    if ENABLE_MANDARIN:
        active_models.append(("POLYGLOT_ZH_MODEL", ZH_MODEL_NAME))
    for m_label, m_name in active_models:
        if m_name.startswith("claude-") and not anthropic_api_key:
            raise RuntimeError(f"ANTHROPIC_API_KEY must be set when {m_label} is {m_name}.")
        elif m_name.startswith("qwen") and not dashscope_api_key:
            raise RuntimeError(f"DASHSCOPE_API_KEY must be set when {m_label} is {m_name}.")
        elif not m_name.startswith("claude-") and not m_name.startswith("qwen") and not openai_api_key:
            raise RuntimeError(f"OPENAI_API_KEY must be set when {m_label} is {m_name}.")

    now_local = datetime.now(ZoneInfo(tz_name))
    today_cst = now_local.date()
    date_str = today_cst.isoformat()
    timestamp_str = now_local.strftime("%Y-%m-%d %H:%M:%S")
    start_date = date.fromisoformat(start_date_str)

    pipeline_pause_ranges = parse_pause_ranges(
        pipeline_pause_ranges_raw, env_name="PIPELINE_PAUSE_RANGES"
    )
    day_override = os.environ.get("DAY_OVERRIDE", "").strip()
    if day_override:
        day_number = int(day_override)
        effective_date = find_calendar_date_for_active_day(start_date, day_number, pipeline_pause_ranges)
        pipeline_paused_days = 0
    else:
        day_number, active_pipeline_pause, pipeline_paused_days = compute_active_day_number(
            today_cst, start_date, pipeline_pause_ranges
        )
        if active_pipeline_pause is not None and not VERBS_TSV_FILENAME:
            p_s, p_e = active_pipeline_pause
            p_desc = f"{p_s.isoformat()}..{'open' if p_e is None else p_e.isoformat()}"
            resume_note = (
                f" Resumes {(p_e + timedelta(days=1)).isoformat()} at Day {day_number + 1}."
                if p_e is not None
                else " Edit PIPELINE_PAUSE_RANGES to resume."
            )
            msg = f"Pipeline paused on {date_str} (PIPELINE_PAUSE_RANGES: {p_desc}).{resume_note}"
            print(msg)
            write_step_summary(f"### Daily Polyglot Audio Player Skipped (Pipeline Paused)\n\n- {msg}\n")
            return
        effective_date = today_cst
    if day_number < 1:
        print(f"Start date {start_date} is in the future. Exiting.")
        return

    drive_service, sheets_service = get_google_workspace_services()
    sentences, is_google_sheet = load_english_sentences(drive_service, sheets_service, spreadsheet_id)
    total_sentences = len(sentences)
    if total_sentences == 0:
        raise RuntimeError("No English sentences found in Column A of the spreadsheet.")

    # Initialize credentials & per-provider concurrency semaphores only for providers actually used
    used_providers = set(LANG_TTS_PROVIDERS.values())
    tts_ctx: dict = {
        "lang_providers": dict(LANG_TTS_PROVIDERS),
        "semaphores": {},
        "day_number": day_number,
        "qwen_tts_tokens": qwen_tts_tokens,
        "qwen_voice_counts": qwen_voice_counts,
    }

    if "chirp3_hd" in used_providers:
        gcp_token, gcp_project_id = get_google_tts_access_token()
        tts_ctx["gcp_token"] = gcp_token
        tts_ctx["gcp_project_id"] = gcp_project_id
        tts_ctx["semaphores"]["chirp3_hd"] = asyncio.Semaphore(CHIRP_TTS_CONCURRENCY)
        tts_ctx["chirp_rate_limiter"] = AsyncRateLimiter(CHIRP_TTS_RPM)

    used_inworld = used_providers.intersection({"inworld-tts-2", "inworld-tts-2-flash"})
    if used_inworld:
        if not inworld_api_key:
            raise RuntimeError(
                f"INWORLD_API_KEY secret must be set when using {', '.join(sorted(used_inworld))}."
            )
        tts_ctx["inworld_api_key"] = inworld_api_key
        inworld_sem = asyncio.Semaphore(INWORLD_TTS_CONCURRENCY)
        for prov in used_inworld:
            tts_ctx["semaphores"][prov] = inworld_sem

    used_eleven = used_providers.intersection({"eleven_v4", "eleven_v4_turbo"})
    if used_eleven:
        if not elevenlabs_api_key:
            raise RuntimeError(
                f"ELEVENLABS_API_KEY secret must be set when using {', '.join(sorted(used_eleven))}."
            )
        tts_ctx["eleven_api_key"] = elevenlabs_api_key
        eleven_sem = asyncio.Semaphore(ELEVEN_TTS_CONCURRENCY)
        for prov in used_eleven:
            tts_ctx["semaphores"][prov] = eleven_sem

    if "qwen-audio-3.1-tts-flash" in used_providers:
        effective_qwen_tts_key = dashscope_tts_api_key
        if not effective_qwen_tts_key:
            is_us_dashscope = "dashscope-us" in DASHSCOPE_BASE_URL.lower() or "us-east-1" in DASHSCOPE_BASE_URL.lower()
            if dashscope_api_key and not is_us_dashscope:
                effective_qwen_tts_key = dashscope_api_key
            else:
                raise RuntimeError(
                    "DASHSCOPE_TTS_API_KEY secret (Singapore region) must be set when using qwen-audio-3.1-tts-flash "
                    "(Alibaba TTS is not available in US Virginia)."
                )
        qwen_tts_endpoint = resolve_qwen_tts_endpoint(dashscope_tts_base_url, dashscope_tts_workspace_id)
        tts_ctx["dashscope_tts_api_key"] = effective_qwen_tts_key
        tts_ctx["qwen_tts_endpoint"] = qwen_tts_endpoint
        tts_ctx["semaphores"]["qwen-audio-3.1-tts-flash"] = asyncio.Semaphore(QWEN_TTS_CONCURRENCY)
        print(
            f"[Qwen-Audio TTS] Endpoint: {qwen_tts_endpoint} | "
            f"Voices: {format_qwen_voice_pool_summary()} | Instruction: {QWEN_TTS_INSTRUCTION_ZH}"
        )

    def _poly_daily_batches(d: date) -> int:
        if d < SRS_START_DATE:
            if is_weekend_half_day(d, WEEKEND_HALF_ENABLED, WEEKEND_HALF_START_DATE):
                return max(1, LEGACY_NUM_BATCHES // 2)
            return LEGACY_NUM_BATCHES
        if not POLYGLOT_WEEKEND_FULL and is_weekend_half_day(d, WEEKEND_HALF_ENABLED, WEEKEND_HALF_START_DATE):
            return max(1, NUM_BATCHES // 2)
        return NUM_BATCHES

    def _poly_daily_sentences(d: date) -> int:
        b_size = LEGACY_BATCH_SIZE if d < SRS_START_DATE else BATCH_SIZE
        b_cnt = _poly_daily_batches(d)
        return min(total_sentences, b_size * min(b_cnt, math.ceil(total_sentences / b_size)))

    # Deterministic daily slice honoring the legacy-to-SRS transition on SRS_START_DATE,
    # keeping 1 new 5-sentence batch on weekends as well, with seamless sheet wrap-around.
    today_batch_count = (
        NUM_BATCHES
        if (POLYGLOT_WEEKEND_FULL or not is_weekend_half_day(effective_date, WEEKEND_HALF_ENABLED, WEEKEND_HALF_START_DATE))
        else max(1, NUM_BATCHES // 2)
    )
    batches_to_build = min(today_batch_count, math.ceil(total_sentences / BATCH_SIZE))
    prior_sentences, _ = compute_cumulative_item_window(
        target_date=effective_date,
        start_date=start_date,
        pause_ranges=pipeline_pause_ranges,
        daily_count_fn=_poly_daily_sentences,
    )
    daily_total = min(total_sentences, BATCH_SIZE * batches_to_build)
    global_start = max(0, prior_sentences + SENTENCE_OFFSET)
    cycle_number = (global_start // total_sentences) + 1
    weekday_total = min(total_sentences, BATCH_SIZE * min(NUM_BATCHES, math.ceil(total_sentences / BATCH_SIZE)))
    days_per_cycle = math.ceil(total_sentences / max(1, weekday_total))
    day_in_cycle = ((global_start % total_sentences) // max(1, weekday_total)) + 1

    provider_display = format_tts_providers_display(LANG_TTS_PROVIDERS)
    provider_log_label = format_tts_providers_log(LANG_TTS_PROVIDERS)
    active_voices = get_active_voice_summary(LANG_TTS_PROVIDERS)

    srs_days_label = "/".join(str(o + 1) for o in SRS_REVIEW_OFFSETS) if SRS_REVIEW_OFFSETS else "off"
    print(
        f"CST Date: {today_cst} | Effective Date: {effective_date} | Cycle {cycle_number} "
        f"(Day {day_in_cycle}/{days_per_cycle}, Cumulative Day {day_number}) | "
        f"Sheet size: {total_sentences} | TTS: {provider_display} | "
        f"Building {batches_to_build} new batch(es) of {BATCH_SIZE} (SRS reviews: Day 1/{srs_days_label}) | "
        f"Baked repeats: {SENTENCE_REPEATS}x set, {TRANSLATION_REPEATS}x trans"
    )

    day_id = effective_date.isoformat()
    day_audio_dir = DAYS_DIR / day_id
    day_audio_dir.mkdir(parents=True, exist_ok=True)
    for old_mp3 in day_audio_dir.glob("*.mp3"):
        old_mp3.unlink()

    prior_srs_pool = load_srs_pool(DOCS_DIR, SRS_POOL_JSON)
    cache_buster = int(time.time())
    batches_payload: list[dict] = []
    today_pool_entry: dict | None = None

    async with httpx.AsyncClient(timeout=httpx.Timeout(120.0, connect=30.0)) as client:
        for b in range(batches_to_build):
            b_start_global = global_start + b * BATCH_SIZE
            b_count = min(BATCH_SIZE, daily_total - b * BATCH_SIZE)
            indices = [(b_start_global + i) % total_sentences for i in range(b_count)]
            batch_en = [sentences[idx] for idx in indices]

            r_start = indices[0] + 1
            r_end = indices[-1] + 1
            range_str = (
                f"#{r_start}–{r_end}"
                if r_start <= r_end
                else f"#{r_start}–{total_sentences}, #1–{r_end}"
            )
            mp3_name = f"batch_{b + 1}.mp3"
            audio_rel_path = f"days/{day_id}/{mp3_name}"
            audio_src = f"{audio_rel_path}?v={cache_buster}"
            batch_label = f"Batch {b + 1} · New" if (SRS_REVIEW_OFFSETS and batches_to_build == 1) else f"Batch {b + 1}"
            print(f"Building {batch_label} ({range_str}, {len(batch_en)} sentences, {SENTENCE_REPEATS}x set, {TRANSLATION_REPEATS}x trans)...")

            cues = await build_single_batch(
                client=client,
                openai_api_key=openai_api_key,
                anthropic_api_key=anthropic_api_key,
                dashscope_api_key=dashscope_api_key,
                tts_ctx=tts_ctx,
                batch_en=batch_en,
                mp3_path=day_audio_dir / mp3_name,
                usage=usage,
                zh_usage=zh_usage,
                tts_chars=tts_chars,
                sentence_repeats=SENTENCE_REPEATS,
                translation_repeats=TRANSLATION_REPEATS,
                voice_slot_base=b * BATCH_SIZE,
            )

            batches_payload.append({
                "id": b + 1,
                "label": batch_label,
                "range": f"{range_str} ({len(batch_en)} sentences)",
                "languages": list(LANG_ORDER),
                "sentenceCount": len(batch_en),
                "audioSrc": audio_src,
                "cues": cues,
                "isReview": False,
                "srsDay": 1,
                "originDayId": day_id,
            })

            if b == 0 and SRS_REVIEW_OFFSETS:
                today_pool_entry = {
                    "originId": day_id,
                    "date": day_id,
                    "dayNumber": day_number,
                    "cycleNumber": cycle_number,
                    "shortRange": range_str,
                    "range": f"{range_str} ({len(batch_en)} sentences)",
                    "languages": list(LANG_ORDER),
                    "sentenceCount": len(batch_en),
                    "audioRelPath": audio_rel_path,
                    "audioSrc": audio_src,
                    "cues": cues,
                }

        # Attach zero-cost spaced-repetition review batches (Day 3, Day 6, Day 10 -> offsets 2, 5, 9)
        review_batches = build_srs_review_batches(
            prior_pool=prior_srs_pool,
            current_day_id=day_id,
            review_offsets=SRS_REVIEW_OFFSETS,
            start_batch_id=len(batches_payload) + 1,
        )
        if review_batches:
            print(
                f"[SRS] Attached {len(review_batches)} review batch(es) ($0 extra API cost): "
                + ", ".join(f"{rb['label']} ({rb['range']})" for rb in review_batches)
            )
            batches_payload.extend(review_batches)
        elif SRS_REVIEW_OFFSETS:
            print(
                f"[SRS] Ramp-up phase ({len(prior_srs_pool)} prior SRS batch(es) in pool); "
                f"Day 3 review starts once 2 prior SRS days exist."
            )

        # Optional daily Mandarin Verbs batches (e.g., 100 EN -> ZH sentences split 2 x 50)
        verbs_tsv_name = ""
        verbs_sentence_count = 0
        if ENABLE_MANDARIN_VERBS:
            verbs_folder_id = verbs38_output_folder_id or fallback_output_folder_id
            verb_pairs, verbs_tsv_name = load_mandarin_verbs_tsv(
                drive_service=drive_service,
                folder_id=verbs_folder_id,
                target_date_strs=list(dict.fromkeys([day_id, date_str])),
                exact_filename=VERBS_TSV_FILENAME,
            )
            if verb_pairs:
                if lazy_pinyin is None:
                    print("[Warning] pypinyin is not installed; Pinyin subtitle will be blank for Mandarin Verbs batches.")
                verbs_sentence_count = len(verb_pairs)
                num_verb_batches = math.ceil(verbs_sentence_count / VERBS_BATCH_SIZE)
                print(
                    f"[Mandarin Verbs] Loaded {verbs_sentence_count} EN -> ZH sentences from '{verbs_tsv_name}'; "
                    f"building {num_verb_batches} batch(es) of up to {VERBS_BATCH_SIZE}..."
                )
                for vb in range(num_verb_batches):
                    chunk_start = vb * VERBS_BATCH_SIZE
                    chunk_pairs = verb_pairs[chunk_start : chunk_start + VERBS_BATCH_SIZE]
                    v_start_num = chunk_start + 1
                    v_end_num = chunk_start + len(chunk_pairs)
                    batch_id = len(batches_payload) + 1
                    mp3_name = f"verbs_{vb + 1}.mp3"
                    print(
                        f"Building ZH Verbs {vb + 1} (#{v_start_num}–{v_end_num}, "
                        f"{len(chunk_pairs)} sentences, {SENTENCE_REPEATS}x set, {TRANSLATION_REPEATS}x trans)..."
                    )
                    v_cues = await build_bilingual_zh_batch(
                        client=client,
                        openai_api_key=openai_api_key,
                        anthropic_api_key=anthropic_api_key,
                        dashscope_api_key=dashscope_api_key,
                        tts_ctx=tts_ctx,
                        pairs=chunk_pairs,
                        mp3_path=day_audio_dir / mp3_name,
                        usage=usage,
                        tts_chars=tts_chars,
                        verbs_tts_chars=verbs_tts_chars,
                        verbs_qwen_tts_tokens=verbs_qwen_tts_tokens,
                        include_polyglot=ENABLE_MANDARIN_VERBS_POLYGLOT,
                        sentence_repeats=SENTENCE_REPEATS,
                        translation_repeats=TRANSLATION_REPEATS,
                        voice_slot_base=chunk_start,
                    )
                    verbs_langs = ["en", "fr", "es", "el", "zh"] if ENABLE_MANDARIN_VERBS_POLYGLOT else ["en", "zh"]
                    batches_payload.append({
                        "id": batch_id,
                        "label": f"ZH Verbs {vb + 1}",
                        "range": f"#{v_start_num}–{v_end_num} ({len(chunk_pairs)} sentences)",
                        "languages": verbs_langs,
                        "sentenceCount": len(chunk_pairs),
                        "audioSrc": f"days/{day_id}/{mp3_name}?v={cache_buster}",
                        "cues": v_cues,
                        "isReview": False,
                    })
            else:
                print(
                    "[Mandarin Verbs] Warning: No Verbs38_*.tsv found in Drive "
                    "(set VERBS38_OUTPUT_FOLDER_ID); publishing polyglot batches only."
                )

    polyglot_new_today = sum(
        b["sentenceCount"] for b in batches_payload
        if not b["label"].startswith("ZH Verbs") and not b.get("isReview")
    )
    polyglot_review_today = sum(
        b["sentenceCount"] for b in batches_payload
        if not b["label"].startswith("ZH Verbs") and b.get("isReview")
    )
    polyglot_today = polyglot_new_today + polyglot_review_today
    total_today = sum(b["sentenceCount"] for b in batches_payload)
    lang_chain = " → ".join(LANG_BADGES[k] for k in LANG_ORDER)
    verbs_chain = "EN → FR → MX → EL → ZH" if ENABLE_MANDARIN_VERBS_POLYGLOT else "EN → ZH"
    poly_summary_str = (
        f"{polyglot_new_today} new + {polyglot_review_today} review"
        if polyglot_review_today > 0
        else f"{polyglot_new_today} new"
    )
    if verbs_sentence_count > 0:
        header_meta = (
            f"{day_id} · Day {day_number} (Cycle {cycle_number}) · "
            f"{poly_summary_str} polyglot ({lang_chain}) + {verbs_sentence_count} ZH verbs ({verbs_chain})"
        )
    else:
        header_meta = f"{day_id} · Day {day_number} (Cycle {cycle_number}) · {poly_summary_str} · {lang_chain}"

    retained_srs_pool = save_srs_pool(
        pool_json_path=SRS_POOL_JSON,
        prior_pool=prior_srs_pool,
        today_pool_entry=today_pool_entry,
        review_offsets=SRS_REVIEW_OFFSETS,
    )
    protected_srs_audio = {e["audioRelPath"] for e in retained_srs_pool if e.get("audioRelPath")}

    today_entry = {
        "id": day_id,
        "date": day_id,
        "cycleNumber": cycle_number,
        "dayNumber": day_number,
        "hasMandarin": ENABLE_MANDARIN or (verbs_sentence_count > 0),
        "bakedRepeats": SENTENCE_REPEATS,
        "bakedTranslationRepeats": TRANSLATION_REPEATS,
        "totalSentences": total_today,
        "verbsTsvName": verbs_tsv_name,
        "headerMeta": header_meta,
        "batches": batches_payload,
    }
    retained_days = update_rolling_history(
        docs_dir=DOCS_DIR,
        days_dir=DAYS_DIR,
        history_json_path=HISTORY_JSON,
        today_entry=today_entry,
        max_days=HISTORY_DAYS,
        protected_audio_rel_paths=protected_srs_audio,
    )
    retained_day_ids = [d["id"] for d in retained_days]
    days_json = json.dumps(retained_days, ensure_ascii=False).replace("</", "<\\/")

    html = (
        HTML_TEMPLATE
        .replace("__DEFAULT_DAY_ID__", day_id)
        .replace("__HISTORY_DAYS__", str(HISTORY_DAYS))
        .replace("__HEADER_META__", header_meta)
        .replace("__DAYS_JSON__", days_json)
    )
    (DOCS_DIR / "index.html").write_text(html, encoding="utf-8")
    (DOCS_DIR / ".nojekyll").write_text("", encoding="utf-8")

    # Permanent archive to Google Drive (dated subfolder with MP3s, .lrc synced lyrics, and sentences TSV)
    drive_archive_url, archived_files = archive_to_google_drive(
        drive_service=drive_service,
        polyglot_folder_id=polyglot_output_folder_id,
        fallback_folder_id=fallback_output_folder_id,
        date_str=date_str,
        cycle_number=cycle_number,
        day_number=day_number,
        batches_payload=batches_payload,
        day_audio_dir=day_audio_dir,
    )

    elapsed = time.time() - start_time
    est_west_llm_cost = compute_llm_cost_usd(usage, MODEL_NAME)
    est_zh_llm_cost = compute_llm_cost_usd(zh_usage, ZH_MODEL_NAME) if ENABLE_MANDARIN else 0.0
    est_llm_cost = est_west_llm_cost + est_zh_llm_cost
    total_tts_chars = sum(tts_chars.values())
    est_tts_cost = compute_tts_cost_usd(LANG_TTS_PROVIDERS, tts_chars, qwen_tts_tokens=qwen_tts_tokens)
    batches_label = " | ".join(f"{b['label']}: {b['range']}" for b in batches_payload)

    total_llm_in = (
        usage["input_tokens"] + usage["cached_input_tokens"]
        + zh_usage["input_tokens"] + zh_usage["cached_input_tokens"]
    )
    total_llm_out = usage["output_tokens"] + zh_usage["output_tokens"]

    est_verbs_tts_cost = (
        compute_tts_cost_usd(LANG_TTS_PROVIDERS, verbs_tts_chars, qwen_tts_tokens=verbs_qwen_tts_tokens)
        if verbs_sentence_count
        else 0.0
    )
    diagnostics = {
        "status": "Success",
        "date": date_str,
        "cycle_number": cycle_number,
        "day_number": day_number,
        "mandarin_enabled": ENABLE_MANDARIN,
        "mandarin_verbs_enabled": ENABLE_MANDARIN_VERBS,
        "mandarin_verbs_tsv": verbs_tsv_name or None,
        "mandarin_verbs_sentences": verbs_sentence_count,
        "mandarin_verbs_tts_chars": verbs_tts_chars,
        "estimated_mandarin_verbs_tts_cost_usd": round(est_verbs_tts_cost, 5),
        "qwen_tts_tokens": qwen_tts_tokens if "qwen-audio-3.1-tts-flash" in used_providers else None,
        "qwen_tts_voice_counts": qwen_voice_counts if "qwen-audio-3.1-tts-flash" in used_providers else None,
        "qwen_tts_instruction_zh": QWEN_TTS_INSTRUCTION_ZH if "qwen-audio-3.1-tts-flash" in used_providers else None,
        "active_languages": list(LANG_ORDER),
        "model": MODEL_NAME,
        "zh_model": ZH_MODEL_NAME if ENABLE_MANDARIN else None,
        "tts_provider": provider_log_label,
        "tts_providers": dict(LANG_TTS_PROVIDERS),
        "tts_provider_display": provider_display,
        "sentence_repeats": SENTENCE_REPEATS,
        "translation_repeats": TRANSLATION_REPEATS,
        "voices": active_voices,
        "total_sentences_in_sheet": total_sentences,
        "srs_review_offsets": list(SRS_REVIEW_OFFSETS),
        "srs_pool_size": len(retained_srs_pool),
        "polyglot_new_sentences": polyglot_new_today,
        "polyglot_review_sentences": polyglot_review_today,
        "batches": [
            {
                "label": b["label"],
                "range": b["range"],
                "languages": b["languages"],
                "count": b["sentenceCount"],
                "isReview": bool(b.get("isReview")),
            }
            for b in batches_payload
        ],
        "tts_chars": tts_chars,
        "total_tts_chars": total_tts_chars,
        "estimated_tts_cost_usd": round(est_tts_cost, 5),
        "llm_usage": usage,
        "zh_llm_usage": zh_usage,
        "estimated_west_llm_cost_usd": round(est_west_llm_cost, 5),
        "estimated_zh_llm_cost_usd": round(est_zh_llm_cost, 5),
        "estimated_llm_cost_usd": round(est_llm_cost, 5),
        "estimated_total_cost_usd": round(est_llm_cost + est_tts_cost, 5),
        "elapsed_seconds": round(elapsed, 1),
        "player_url": pages_url,
        "history_days_limit": HISTORY_DAYS,
        "retained_days": retained_day_ids,
        "drive_archive_url": drive_archive_url,
        "archived_files": archived_files,
    }
    (ARTIFACTS_DIR / "polyglot_audio_diagnostics.json").write_text(
        json.dumps(diagnostics, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    if is_google_sheet:
        append_run_log(
            sheets_service,
            spreadsheet_id,
            {
                "timestamp": timestamp_str,
                "date_str": date_str,
                "cycle_number": cycle_number,
                "day_number": day_number,
                "status": "Success",
                "batches_label": batches_label,
                "total_sentences": total_today,
                "total_tts_chars": total_tts_chars,
                "elapsed_seconds": elapsed,
                "input_tokens": total_llm_in,
                "output_tokens": total_llm_out,
                "estimated_llm_cost_usd": est_llm_cost,
                "drive_archive_url": drive_archive_url,
                "tts_provider": provider_log_label,
                "estimated_tts_cost_usd": est_tts_cost,
            },
        )

    drive_line = (
        f"- **Google Drive Archive:** [{date_str}_C{cycle_number:02d}_Day_{day_number:03d}]({drive_archive_url})\n"
        if drive_archive_url
        else "- **Google Drive Archive:** *(skipped — set `POLYGLOT_OUTPUT_FOLDER_ID` or `OUTPUT_FOLDER_ID`)*\n"
    )
    if used_providers == {"chirp3_hd"}:
        tts_cost_label = "`$0.00000` *(within 1M free chars/mo)*"
    elif "chirp3_hd" in used_providers:
        tts_cost_label = f"`${est_tts_cost:.5f}` *(Chirp 3 HD chars `$0` within 1M free/mo)*"
    else:
        tts_cost_label = f"`${est_tts_cost:.5f}`"

    voices_line = ", ".join(f"`{k}={active_voices[k]}`" for k in ACTIVE_TTS_LANGS)
    chars_breakdown = ", ".join(f"{LANG_BADGES[k]}: {tts_chars[k]:,}" for k in ACTIVE_TTS_LANGS)
    verbs_line = (
        f"- **Mandarin Verb Batches:** `{verbs_sentence_count}` {verbs_chain} sentences from `{verbs_tsv_name}` "
        f"(TTS est. `${est_verbs_tts_cost:.5f}`)\n"
        if verbs_sentence_count > 0
        else ("- **Mandarin Verb Batches:** *(none found in Drive)*\n" if ENABLE_MANDARIN_VERBS else "- **Mandarin Verb Batches:** *(disabled)*\n")
    )
    if ENABLE_MANDARIN:
        models_line = (
            f"FR/MX/EL=`{MODEL_NAME}` (`${est_west_llm_cost:.5f}`) + "
            f"ZH/Pinyin=`{ZH_MODEL_NAME}` (`${est_zh_llm_cost:.5f}`) — total `${est_llm_cost:.5f}`"
        )
    else:
        models_line = f"FR/MX/EL=`{MODEL_NAME}` (`${est_west_llm_cost:.5f}`) *(Mandarin deactivated)*"

    summary_md = (
        f"### Daily Polyglot Audio Player Built (Cycle {cycle_number}, Day {day_number})\n\n"
        f"- **Player URL:** {pages_url}\n"
        f"- **Player History:** `{len(retained_day_ids)}/{HISTORY_DAYS}` day(s) available (`{', '.join(retained_day_ids)}`, default: `{day_id}`)\n"
        f"{drive_line}"
        f"- **Languages:** `{lang_chain}`\n"
        f"- **Batches:** {batches_label}\n"
        f"{verbs_line}"
        f"- **TTS Engine:** `{provider_display}` (est. {tts_cost_label})\n"
        f"- **Voices:** {voices_line}\n"
        f"- **Baked Repeats:** `{SENTENCE_REPEATS}x` set, `{TRANSLATION_REPEATS}x` per translation *(plus live 1x–5x switchers in player)*\n"
        f"- **Translation Model:** {models_line}\n"
        f"- **TTS Chars:** `{total_tts_chars:,}` total ({chars_breakdown})"
        + (
            f" | Qwen TTS tokens: `{qwen_tts_tokens['input_tokens']:,}` in / `{qwen_tts_tokens['output_tokens']:,}` out"
            if "qwen-audio-3.1-tts-flash" in used_providers
            and (qwen_tts_tokens["input_tokens"] > 0 or qwen_tts_tokens["output_tokens"] > 0)
            else ""
        )
        + "\n"
        f"- **Runtime:** {elapsed:.1f}s\n"
    )
    write_step_summary(summary_md)
    print(
        f"Done in {elapsed:.1f}s! [{provider_display}] {total_tts_chars:,} TTS chars "
        f"(est. TTS ${est_tts_cost:.5f}, LLM ${est_llm_cost:.5f})."
    )


if __name__ == "__main__":
    asyncio.run(main())