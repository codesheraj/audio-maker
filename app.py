import os
import re
import json
import time
import uuid
import wave
import base64
import subprocess
import urllib.request
import urllib.error
from io import BytesIO
from pathlib import Path
from typing import List, Optional

import edge_tts
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from pydantic import BaseModel
from pypdf import PdfReader
from docx import Document

try:
    import fitz  # PyMuPDF
    HAS_PYMUPDF = True
except ImportError:
    HAS_PYMUPDF = False

try:
    import imageio_ffmpeg
    FFMPEG_EXE = imageio_ffmpeg.get_ffmpeg_exe()
    HAS_FFMPEG = True
except Exception:
    FFMPEG_EXE = None
    HAS_FFMPEG = False

app = FastAPI(title="Bangla & English Smart Audio & Video Studio")

BASE_DIR = Path(__file__).resolve().parent
AUDIO_DIR = BASE_DIR / "generated_audio"
AUDIO_DIR.mkdir(exist_ok=True)

# ----------------------------
# Voice Models / Personas
# ----------------------------
VOICE_PRESETS = [
    {
        "id": "gemini_cruz",
        "engine": "gemini",
        "category": "Gemini AI · ইতিহাস",
        "name": "Cruz (Poised & Professional · Deep Pitch)",
        "desc": "গম্ভীর, পরিশীলিত ও পেশাদার — ইতিহাস, প্রামাণ্যচিত্র ও সিরিয়াস ন্যারেশনের জন্য সেরা",
        "voice": "Cruz",
        "style": "Poised, professional, and authoritative documentary narration with a deep resonant tone and natural pauses",
        "rate": 0,
        "pitch": 0,
        "sample": "বাংলার প্রাচীন ইতিহাস ও সভ্যতার প্রতিটি অধ্যায়ে লুকিয়ে আছে মানুষের সংগ্রাম ও প্রজ্ঞার অসাধারণ গল্প।"
    },
    {
        "id": "gemini_jett",
        "engine": "gemini",
        "category": "Gemini AI · দর্শন",
        "name": "Jett (Warm & Empathetic · Deep Pitch)",
        "desc": "উষ্ণ, আন্তরিক ও গভীর কণ্ঠ — দর্শন, আত্মউন্নয়ন ও মননশীল আলোচনার জন্য অনন্য",
        "voice": "Jett",
        "style": "Warm, empathetic, thoughtful, and calm philosophical narration with deep pitch",
        "rate": 0,
        "pitch": 0,
        "sample": "মানুষের চিন্তা, অনুভূতি এবং সত্যের অনুসন্ধানই আমাদের জীবনকে গভীর ও অর্থবহ করে তোলে।"
    },
    {
        "id": "gemini_riko",
        "engine": "gemini",
        "category": "Gemini AI · পাঠ্যবই",
        "name": "Riko (Confident & Clear · Deep Pitch)",
        "desc": "আত্মবিশ্বাসী ও ঝকঝকে স্পষ্ট উচ্চারণ — পাঠ্যবই, লেকচার ও একাডেমিক পাঠের জন্য সেরা",
        "voice": "Riko",
        "style": "Confident, crystal-clear, well-paced educational lecture and textbook narration",
        "rate": 0,
        "pitch": 0,
        "sample": "আজকের অধ্যায়ে আমরা মূল ধারণাটি ধাপে ধাপে বুঝব এবং বাস্তব উদাহরণের মাধ্যমে বিশ্লেষণ করব।"
    },
    {
        "id": "gemini_charon",
        "engine": "gemini",
        "category": "Gemini AI · তথ্যচিত্র",
        "name": "Charon (Informative · Deep Pitch)",
        "desc": "তথ্যবহুল, বিশ্লেষণধর্মী ও স্থির কণ্ঠ — গবেষণা, বিজ্ঞান, সংবাদ ও প্রবন্ধ পাঠের জন্য উপযুক্ত",
        "voice": "Charon",
        "style": "Informative, articulate, steady, and engaging explainer tone",
        "rate": 0,
        "pitch": 0,
        "sample": "বিজ্ঞান ও ইতিহাসের নির্ভরযোগ্য তথ্য বিশ্লেষণ করলে দেখা যায়, প্রতিটি পরিবর্তনের পেছনে রয়েছে সুস্পষ্ট কারণ।"
    },
    {
        "id": "history_bn_male",
        "engine": "edge",
        "category": "Free · ইতিহাস",
        "name": "ইতিহাস ও ডকুমেন্টারি (প্রদীপ - Free)",
        "desc": "কোনো API Key ছাড়াই ফ্রি বাংলা গভীর ও গম্ভীর ডকুমেন্টারি ভয়েস (আনলিমিটেড)",
        "voice": "bn-BD-PradeepNeural",
        "style": "",
        "rate": -8,
        "pitch": -4,
        "sample": "বাংলার প্রাচীন ইতিহাস ও ঐতিহ্যের প্রতিটি অধ্যায়ে লুকিয়ে আছে এক গৌরবময় অতীতের গল্প।"
    },
    {
        "id": "philosophy_bn_male",
        "engine": "edge",
        "category": "Free · দর্শন",
        "name": "দর্শন ও গভীর চিন্তা (ভাস্কর - Free)",
        "desc": "কোনো API Key ছাড়াই ফ্রি ধীরস্থির ও চিন্তনশীল বাংলা কণ্ঠ (আনলিমিটেড)",
        "voice": "bn-IN-BashkarNeural",
        "style": "",
        "rate": -12,
        "pitch": -5,
        "sample": "মানুষের অস্তিত্ব, সত্যের অনুসন্ধান এবং নৈতিকতার প্রশ্নই দর্শনের মূল ভিত্তি।"
    },
    {
        "id": "textbook_bn_female",
        "engine": "edge",
        "category": "Free · পাঠ্যবই",
        "name": "পাঠ্যবই ও একাডেমিক (নবনীতা - Free)",
        "desc": "কোনো API Key ছাড়াই ফ্রি পরিষ্কার বাংলা একাডেমিক কণ্ঠ (আনলিমিটেড)",
        "voice": "bn-BD-NabanitaNeural",
        "style": "",
        "rate": 0,
        "pitch": 0,
        "sample": "আজকের অধ্যায়ে আমরা পদার্থবিজ্ঞানের মৌলিক সূত্র এবং এর বাস্তব প্রয়োগ নিয়ে আলোচনা করব।"
    },
    {
        "id": "story_bn_female",
        "engine": "edge",
        "category": "Free · সাহিত্য",
        "name": "গল্প ও সাহিত্য (তনিশা - Free)",
        "desc": "কোনো API Key ছাড়াই ফ্রি আবেগপূর্ণ বাংলা অডিওবুক কণ্ঠ (আনলিমিটেড)",
        "voice": "bn-IN-TanishaaNeural",
        "style": "",
        "rate": -4,
        "pitch": 2,
        "sample": "বর্ষার সেই সন্ধ্যায় জানালার পাশে বসে সে পুরোনো চিঠিগুলো আরেকবার খুলে দেখল।"
    },
    {
        "id": "news_bn_male",
        "engine": "edge",
        "category": "Free · সংবাদ",
        "name": "সংবাদ ও তথ্যচিত্র (প্রদীপ - Free)",
        "desc": "কোনো API Key ছাড়াই ফ্রি প্রাণবন্ত ও পেশাদার উপস্থাপনা (আনলিমিটেড)",
        "voice": "bn-BD-PradeepNeural",
        "style": "",
        "rate": 6,
        "pitch": 2,
        "sample": "আজকের বিশেষ প্রতিবেদনে থাকছে সাম্প্রতিক বিজ্ঞান ও প্রযুক্তির গুরুত্বপূর্ণ সব তথ্য।"
    },
    {
        "id": "en_textbook_female",
        "engine": "edge",
        "category": "Free · English",
        "name": "English Academic (Emma - Free)",
        "desc": "কোনো API Key ছাড়াই ফ্রি ইংরেজি একাডেমিক ভয়েস (আনলিমিটেড)",
        "voice": "en-US-EmmaMultilingualNeural",
        "style": "",
        "rate": 0,
        "pitch": 0,
        "sample": "In this chapter, we will examine the core principles and step-by-step examples."
    },
]

PRESET_MAP = {p["id"]: p for p in VOICE_PRESETS}


# ----------------------------
# Pydantic Models
# ----------------------------
class PrepareRequest(BaseModel):
    text: str
    gemini_api_key: Optional[str] = ""
    use_ai: bool = False
    chunk_index: int = 1


class ChapterItem(BaseModel):
    title: str
    content: str


class SynthesizeRequest(BaseModel):
    chapters: List[ChapterItem]
    preset_id: str
    rate_offset: int = 0
    pitch_offset: int = 0
    include_titles: bool = True
    gemini_api_key: Optional[str] = ""
    gemini_tts_model: Optional[str] = "gemini-3.8-flash-lite-tts"
    style_prompt: Optional[str] = ""


class PreviewRequest(BaseModel):
    preset_id: str
    rate_offset: int = 0
    pitch_offset: int = 0
    custom_text: Optional[str] = ""
    gemini_api_key: Optional[str] = ""
    gemini_tts_model: Optional[str] = "gemini-3.8-flash-lite-tts"
    style_prompt: Optional[str] = ""


class SummarySlideRequest(BaseModel):
    title: str
    content: str
    gemini_api_key: str


class SlideImageItem(BaseModel):
    image_base64: str
    duration: float


class MakeVideoRequest(BaseModel):
    job_id: str
    audio_filename: str
    slides: List[SlideImageItem]


# ----------------------------
# Text Cleaning & Structuring
# ----------------------------
def is_mostly_bengali(text: str) -> bool:
    bn_chars = len(re.findall(r"[\u0980-\u09FF]", text))
    en_chars = len(re.findall(r"[A-Za-z]", text))
    return bn_chars >= en_chars


def clean_pdf_and_punctuate_offline(raw_text: str) -> str:
    text = raw_text.replace("\r\n", "\n").replace("\r", "\n")
    lines = text.split("\n")
    cleaned_lines = []
    for line in lines:
        stripped = line.strip()
        if re.fullmatch(r"[-–—\s]*[\d০-৯]+[-–—\s]*", stripped):
            continue
        cleaned_lines.append(stripped)

    heading_pattern = re.compile(
        r"^(অধ্যায়|পরিচ্ছেদ|বিষয়|টপিক|পর্ব|পাঠ|Chapter|Unit|Lesson|Topic|Section|Part|#|\d+[\.\)]|[০-৯]+[\.\)])\s*",
        re.IGNORECASE
    )

    merged_paragraphs = []
    buffer = []

    for line in cleaned_lines:
        if not line:
            if buffer:
                merged_paragraphs.append(" ".join(buffer))
                buffer = []
            continue

        if heading_pattern.match(line) and len(line) < 100:
            if buffer:
                merged_paragraphs.append(" ".join(buffer))
                buffer = []
            merged_paragraphs.append(line)
            continue

        if buffer:
            prev = buffer[-1]
            if re.search(r"[।\.?!:]$", prev) and len(line) > 0 and line[0].isupper() and len(prev) > 120:
                merged_paragraphs.append(" ".join(buffer))
                buffer = [line]
            else:
                if prev.endswith("-") and len(prev) > 1 and prev[-2].isalpha():
                    buffer[-1] = prev[:-1] + line
                else:
                    buffer.append(line)
        else:
            buffer.append(line)

    if buffer:
        merged_paragraphs.append(" ".join(buffer))

    final_paragraphs = []
    for para in merged_paragraphs:
        p = re.sub(r"\s+", " ", para).strip()
        if not p:
            continue

        if is_mostly_bengali(p):
            p = p.replace("|", "।")
            p = re.sub(r"\s+([।,?!;:])", r"\1", p)
            p = re.sub(r"([।,?!;:])([^\s\d০-৯\"'”’\)\]])", r"\1 \2", p)
        else:
            p = re.sub(r"\s+([.,?!;:])", r"\1", p)
            p = re.sub(r"([.,?!;:])([^\s\d\"'”’\)\]])", r"\1 \2", p)

        is_heading = bool(heading_pattern.match(p) and len(p) < 100)
        if not is_heading and not re.search(r"[।\.?!:]$", p):
            p += "।" if is_mostly_bengali(p) else "."

        final_paragraphs.append(p)

    return "\n\n".join(final_paragraphs)


def split_into_chapters_offline(formatted_text: str) -> List[dict]:
    paragraphs = [p.strip() for p in formatted_text.split("\n\n") if p.strip()]
    if not paragraphs:
        return []

    bn_mode = is_mostly_bengali(formatted_text)
    heading_regex = re.compile(
        r"^(#+\s*.+|(অধ্যায়|পরিচ্ছেদ|বিষয়|টপিক|পর্ব|পাঠ|Chapter|Unit|Lesson|Topic|Section|Part)\s*[-–:\d০-৯]*.*)$",
        re.IGNORECASE
    )

    chapters = []
    current_title = "ভূমিকা / মূল আলোচনা" if bn_mode else "Introduction / Overview"
    current_body = []

    for p in paragraphs:
        is_short_heading = (len(p) <= 95 and not re.search(r"[।\.?!]$", p) and len(p.split()) <= 12)
        if heading_regex.match(p) or is_short_heading:
            if current_body:
                chapters.append({"title": current_title, "content": "\n\n".join(current_body)})
                current_body = []
            current_title = re.sub(r"^#+\s*", "", p).strip(" :-–—")
        else:
            current_body.append(p)

    if current_body:
        chapters.append({"title": current_title, "content": "\n\n".join(current_body)})

    if len(chapters) == 1 and len(chapters[0]["content"]) > 3200:
        paras = chapters[0]["content"].split("\n\n")
        chapters = []
        chunk = []
        chunk_len = 0
        idx = 1
        for p in paras:
            chunk.append(p)
            chunk_len += len(p)
            if chunk_len >= 2800:
                label = f"অধ্যায় / টপিক {idx}" if bn_mode else f"Topic / Section {idx}"
                chapters.append({"title": label, "content": "\n\n".join(chunk)})
                chunk = []
                chunk_len = 0
                idx += 1
        if chunk:
            label = f"অধ্যায় / টপিক {idx}" if bn_mode else f"Topic / Section {idx}"
            chapters.append({"title": label, "content": "\n\n".join(chunk)})

    return chapters


def parse_markers_from_ai_text(ai_text: str, marker: str, default_title: str) -> List[dict]:
    pattern = re.compile(rf"===\s*{marker}\s*:\s*(.+?)\s*===", re.IGNORECASE)
    matches = list(pattern.finditer(ai_text))
    if not matches:
        cleaned = ai_text.strip()
        return [{"title": default_title, "content": cleaned}] if cleaned else []

    items = []
    pre = ai_text[:matches[0].start()].strip()
    if pre:
        items.append({"title": default_title, "content": pre})

    for i, m in enumerate(matches):
        title = m.group(1).strip() or default_title
        start = m.end()
        end = matches[i + 1].start() if i + 1 < len(matches) else len(ai_text)
        body = ai_text[start:end].strip()
        if body:
            items.append({"title": title, "content": body})
    return items


def prepare_chunk_with_gemini(raw_chunk: str, api_key: str, chunk_index: int) -> List[dict]:
    endpoint = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent?key={api_key.strip()}"

    prompt = f"""You are an expert Bengali & English audiobook editor.
Clean and prepare the following text for natural Text-to-Speech narration:
1. Repair broken PDF/OCR spelling or missing vowel signs (e.g. broken Bengali words like "রপোবলিক" -> "রিপাবলিক", "সরদোর ফজলুলি করম" -> "সরদার ফজলুল করিম", "ভূ মিকা" -> "ভূমিকা") accurately based on context without skipping or summarizing the content.
2. Remove stray page numbers, header/footer artifacts, and weird OCR symbols.
3. Add smooth, accurate punctuation (দাঁড়ি '।', কমা ',', প্রশ্নবোধক '?', সেমিকোলন ';', or English '.', ',') so it sounds natural and pleasant when read aloud.
4. Organize the text into clear Chapters/Topics using this exact marker format before each section:
===CHAPTER: শিরোনাম বা টপিকের নাম===

Do NOT return JSON or markdown code blocks. Return ONLY the formatted sections with the ===CHAPTER: ...=== markers.

TEXT:
{raw_chunk}
"""
    payload = {
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {"temperature": 0.2, "maxOutputTokens": 8192}
    }

    last_err = None
    for attempt in range(2):
        try:
            req = urllib.request.Request(
                endpoint,
                data=json.dumps(payload).encode("utf-8"),
                headers={"Content-Type": "application/json"},
                method="POST"
            )
            with urllib.request.urlopen(req, timeout=60) as resp:
                result = json.loads(resp.read().decode("utf-8"))
            ai_text = result["candidates"][0]["content"]["parts"][0]["text"]
            default_title = f"অংশ {chunk_index}" if is_mostly_bengali(raw_chunk) else f"Section {chunk_index}"
            chapters = parse_markers_from_ai_text(ai_text, "CHAPTER", default_title)
            if chapters:
                return chapters
            raise ValueError("Empty formatted output from Gemini.")
        except urllib.error.HTTPError as e:
            err_body = e.read().decode("utf-8", errors="replace")
            last_err = f"HTTP {e.code}: {err_body[:300]}"
            if e.code in (500, 502, 503, 504) and attempt == 0:
                time.sleep(2.5)
                continue
            break
        except Exception as e:
            last_err = str(e)
            if attempt == 0:
                time.sleep(2)
                continue
            break

    raise RuntimeError(last_err or "Unknown Gemini API error")


# ----------------------------
# Audio Synthesis Helpers
# ----------------------------
def split_text_for_tts(text: str, max_chars: int = 3800) -> List[str]:
    text = text.strip()
    if len(text) <= max_chars:
        return [text] if text else []

    sentences = re.split(r"(?<=[।\.?!\n])\s+", text)
    chunks = []
    current = ""
    for s in sentences:
        s = s.strip()
        if not s:
            continue
        if len(current) + len(s) + 1 <= max_chars:
            current = (current + " " + s).strip()
        else:
            if current:
                chunks.append(current)
            if len(s) > max_chars:
                for i in range(0, len(s), max_chars):
                    chunks.append(s[i:i + max_chars])
                current = ""
            else:
                current = s
    if current:
        chunks.append(current)
    return chunks


async def synthesize_edge_mp3(text: str, voice: str, rate: int, pitch: int) -> bytes:
    rate = max(-50, min(50, int(rate)))
    pitch = max(-20, min(20, int(pitch)))
    rate_str = f"{rate:+d}%"
    pitch_str = f"{pitch:+d}Hz"

    audio_buffer = bytearray()
    for chunk in split_text_for_tts(text, max_chars=2000):
        communicate = edge_tts.Communicate(chunk, voice, rate=rate_str, pitch=pitch_str)
        async for message in communicate.stream():
            if message["type"] == "audio":
                audio_buffer.extend(message["data"])
    return bytes(audio_buffer)


def merge_wav_or_pcm_chunks(chunks_data: List[tuple]) -> bytes:
    pcm_frames = bytearray()
    nchannels, sampwidth, framerate = 1, 2, 24000

    for raw_bytes, mime_type in chunks_data:
        if raw_bytes[:4] == b"RIFF" or "wav" in mime_type.lower():
            with wave.open(BytesIO(raw_bytes), "rb") as w_in:
                nchannels = w_in.getnchannels()
                sampwidth = w_in.getsampwidth()
                framerate = w_in.getframerate()
                pcm_frames.extend(w_in.readframes(w_in.getnframes()))
        else:
            m = re.search(r"rate=(\d+)", mime_type)
            if m:
                framerate = int(m.group(1))
            pcm_frames.extend(raw_bytes)

    out = BytesIO()
    with wave.open(out, "wb") as w_out:
        w_out.setnchannels(nchannels)
        w_out.setsampwidth(sampwidth)
        w_out.setframerate(framerate)
        w_out.writeframes(bytes(pcm_frames))
    return out.getvalue()


def _single_gemini_request(chunk: str, voice_name: str, style_prompt: str, api_key: str, model_id: str) -> tuple:
    endpoint = f"https://generativelanguage.googleapis.com/v1beta/models/{model_id}:generateContent?key={api_key.strip()}"

    part = {"text": chunk}
    if style_prompt and style_prompt.strip():
        part["speechMetadata"] = {"style": style_prompt.strip()}

    payload = {
        "contents": [{"role": "user", "parts": [part]}],
        "generationConfig": {
            "responseModalities": ["AUDIO"],
            "speechConfig": {
                "voiceConfig": {
                    "voice": voice_name
                }
            }
        }
    }

    try:
        req = urllib.request.Request(
            endpoint,
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST"
        )
        with urllib.request.urlopen(req, timeout=150) as resp:
            result = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        if e.code == 400:
            fallback_payload = {
                "contents": [{"role": "user", "parts": [{"text": chunk}]}],
                "generationConfig": {
                    "responseModalities": ["AUDIO"],
                    "speechConfig": {
                        "voiceConfig": {
                            "prebuiltVoiceConfig": {"voiceName": voice_name}
                        }
                    }
                }
            }
            req2 = urllib.request.Request(
                endpoint,
                data=json.dumps(fallback_payload).encode("utf-8"),
                headers={"Content-Type": "application/json"},
                method="POST"
            )
            with urllib.request.urlopen(req2, timeout=150) as resp2:
                result = json.loads(resp2.read().decode("utf-8"))
        else:
            raise

    candidates = result.get("candidates", [])
    if not candidates:
        raise RuntimeError("Gemini TTS কোনো অডিও পাঠায়নি।")

    parts = candidates[0].get("content", {}).get("parts", [])
    for p in parts:
        inline = p.get("inlineData") or p.get("inline_data")
        if inline and inline.get("data"):
            raw_audio = base64.b64decode(inline["data"])
            mime = inline.get("mimeType") or inline.get("mime_type") or "audio/wav"
            return raw_audio, mime

    raise RuntimeError("Gemini TTS রেসপন্সে অডিও ডেটা পাওয়া যায়নি।")


def _call_gemini_with_retry_and_fallback(chunk: str, voice_name: str, style_prompt: str, api_key: str, primary_model: str) -> tuple:
    alt_model = "gemini-3.8-flash-tts" if primary_model == "gemini-3.8-flash-lite-tts" else "gemini-3.8-flash-lite-tts"
    models_to_try = [
        (primary_model, [3, 6, 10]),
        (alt_model, [2, 5])
    ]

    last_error = ""
    for model_id, wait_times in models_to_try:
        for attempt in range(len(wait_times) + 1):
            try:
                return _single_gemini_request(chunk, voice_name, style_prompt, api_key, model_id)
            except urllib.error.HTTPError as e:
                err_body = e.read().decode("utf-8", errors="replace")
                last_error = f"HTTP {e.code} ({model_id}): {err_body}"
                if e.code == 429:
                    break
                elif e.code in (500, 502, 503, 504) and attempt < len(wait_times):
                    time.sleep(wait_times[attempt])
                    continue
                else:
                    break
            except Exception as e:
                last_error = f"Error ({model_id}): {str(e)}"
                if attempt < len(wait_times):
                    time.sleep(wait_times[attempt])
                    continue
                break

    raise RuntimeError(
        f"Google সার্ভারে অতিরিক্ত চাপ (503) অথবা আজকের ফ্রি কোটা (429) শেষ হয়েছে।\n"
        f"👉 সমাধান: কিছুক্ষণ পর চেষ্টা করুন অথবা Free (প্রদীপ/ভাস্কর/নবনীতা) ভয়েস দিয়ে আনলিমিটেড অডিও বানান।\n\nমূল বার্তা: {last_error}"
    )


def synthesize_gemini_wav(text: str, voice_name: str, style_prompt: str, api_key: str, model_id: str) -> bytes:
    if not api_key or not api_key.strip():
        raise ValueError("Cruz, Jett, Riko বা Charon ভয়েস ব্যবহার করতে হলে Gemini API Key দিতে হবে।")

    allowed_models = {"gemini-3.8-flash-tts", "gemini-3.8-flash-lite-tts"}
    if model_id not in allowed_models:
        model_id = "gemini-3.8-flash-lite-tts"

    raw_chunks = []
    chunks = split_text_for_tts(text, max_chars=3800)
    for idx, chunk in enumerate(chunks):
        if idx > 0:
            time.sleep(1.2)
        raw_bytes, mime = _call_gemini_with_retry_and_fallback(chunk, voice_name, style_prompt, api_key, model_id)
        raw_chunks.append((raw_bytes, mime))

    return merge_wav_or_pcm_chunks(raw_chunks)


# ----------------------------
# API Endpoints
# ----------------------------
@app.get("/", response_class=HTMLResponse)
async def home():
    return HTMLResponse(content=HTML_PAGE)


@app.get("/api/voices")
async def get_voices():
    return {"presets": VOICE_PRESETS, "has_ffmpeg": HAS_FFMPEG}


@app.post("/api/extract")
async def extract_file(
    file: UploadFile = File(...),
    start_page: Optional[int] = Form(None),
    end_page: Optional[int] = Form(None)
):
    filename = (file.filename or "").lower()
    raw_bytes = await file.read()
    if not raw_bytes:
        raise HTTPException(status_code=400, detail="ফাইলটি খালি।")

    total_pages = 0
    extracted_pages = 0

    try:
        if filename.endswith(".pdf"):
            if HAS_PYMUPDF:
                doc = fitz.open(stream=raw_bytes, filetype="pdf")
                total_pages = len(doc)
                s_idx = max(0, (start_page - 1) if start_page and start_page >= 1 else 0)
                e_idx = min(total_pages, end_page if end_page and end_page >= 1 else total_pages)
                pages_text = []
                for idx in range(s_idx, e_idx):
                    txt = doc[idx].get_text("text") or ""
                    if txt.strip():
                        extracted_pages += 1
                        pages_text.append(txt.strip())
                text = "\n\n".join(pages_text)
                doc.close()
            else:
                reader = PdfReader(BytesIO(raw_bytes))
                total_pages = len(reader.pages)
                s_idx = max(0, (start_page - 1) if start_page and start_page >= 1 else 0)
                e_idx = min(total_pages, end_page if end_page and end_page >= 1 else total_pages)
                pages_text = []
                for idx in range(s_idx, e_idx):
                    extracted = reader.pages[idx].extract_text() or ""
                    if extracted.strip():
                        extracted_pages += 1
                        pages_text.append(extracted.strip())
                text = "\n\n".join(pages_text)
        elif filename.endswith(".docx"):
            doc = Document(BytesIO(raw_bytes))
            text = "\n\n".join(p.text for p in doc.paragraphs if p.text.strip())
        elif filename.endswith(".txt") or filename.endswith(".md"):
            text = raw_bytes.decode("utf-8", errors="replace")
        else:
            raise HTTPException(status_code=400, detail="শুধুমাত্র PDF, DOCX অথবা TXT ফাইল সাপোর্ট করে।")
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"ফাইল পড়তে সমস্যা হয়েছে: {str(e)}")

    if not text.strip():
        raise HTTPException(
            status_code=400,
            detail="ফাইল থেকে কোনো লেখা পাওয়া যায়নি। PDF-টি স্ক্যান করা ছবি হলে নিচে Gemini AI OCR অপশন ব্যবহার করুন।"
        )

    return {
        "text": text,
        "filename": file.filename,
        "total_pages": total_pages,
        "extracted_pages": extracted_pages,
        "char_count": len(text)
    }


@app.post("/api/extract_ai_ocr")
async def extract_pdf_with_gemini_ocr(
    file: UploadFile = File(...),
    gemini_api_key: str = Form(...),
    start_page: int = Form(1),
    end_page: int = Form(10)
):
    if not gemini_api_key or not gemini_api_key.strip():
        raise HTTPException(status_code=400, detail="AI OCR-এর জন্য Gemini API Key দিতে হবে।")
    if not HAS_PYMUPDF:
        raise HTTPException(status_code=500, detail="সার্ভারে PyMuPDF (fitz) ইনস্টল নেই।")

    filename = (file.filename or "").lower()
    if not filename.endswith(".pdf"):
        raise HTTPException(status_code=400, detail="AI OCR শুধাত্র PDF ফাইলের জন্য।")

    raw_bytes = await file.read()
    try:
        src_doc = fitz.open(stream=raw_bytes, filetype="pdf")
        total_pages = len(src_doc)
        s_idx = max(0, start_page - 1)
        e_idx = min(total_pages, end_page)
        if e_idx <= s_idx:
            raise HTTPException(status_code=400, detail="সঠিক পেজ নম্বর দিন (যেমন শুরু: 1, শেষ: 10)।")
        if (e_idx - s_idx) > 12:
            e_idx = s_idx + 12

        mini_doc = fitz.open()
        mini_doc.insert_pdf(src_doc, from_page=s_idx, to_page=e_idx - 1)
        mini_bytes = mini_doc.tobytes()
        mini_doc.close()
        src_doc.close()
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"PDF পেজ কাটতে সমস্যা হয়েছে: {str(e)}")

    endpoint = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent?key={gemini_api_key.strip()}"
    payload = {
        "contents": [{
            "role": "user",
            "parts": [
                {
                    "inlineData": {
                        "mimeType": "application/pdf",
                        "data": base64.b64encode(mini_bytes).decode("utf-8")
                    }
                },
                {
                    "text": (
                        "Read all these PDF pages carefully and extract ALL body text in clean, accurate Unicode Bengali (or English if English). "
                        "Fix any broken OCR characters, ignore watermarks, page numbers, and repeated headers/footers. "
                        "Keep natural paragraphs with proper দাঁড়ি (।), কমা (,), and punctuation so it sounds great as an audiobook. "
                        "Return ONLY the extracted text."
                    )
                }
            ]
        }],
        "generationConfig": {"temperature": 0.1, "maxOutputTokens": 8192}
    }

    try:
        req = urllib.request.Request(
            endpoint,
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST"
        )
        with urllib.request.urlopen(req, timeout=90) as resp:
            result = json.loads(resp.read().decode("utf-8"))
        extracted_text = result["candidates"][0]["content"]["parts"][0]["text"].strip()
    except urllib.error.HTTPError as e:
        err_body = e.read().decode("utf-8", errors="replace")
        raise HTTPException(status_code=500, detail=f"Gemini OCR Error ({e.code}): {err_body[:400]}")
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Gemini OCR Error: {str(e)}")

    return {
        "text": extracted_text,
        "total_pages": total_pages,
        "processed_from": s_idx + 1,
        "processed_to": e_idx
    }


@app.post("/api/prepare_chunk")
async def prepare_text_chunk(req: PrepareRequest):
    if not req.text or not req.text.strip():
        raise HTTPException(status_code=400, detail="টেক্সট খালি।")

    if req.use_ai and req.gemini_api_key and req.gemini_api_key.strip():
        try:
            chapters = prepare_chunk_with_gemini(req.text, req.gemini_api_key, req.chunk_index)
            return {"chapters": chapters, "mode": "gemini-ai", "warning": ""}
        except Exception as e:
            cleaned = clean_pdf_and_punctuate_offline(req.text)
            chapters = split_into_chapters_offline(cleaned)
            return {
                "chapters": chapters,
                "mode": "built-in",
                "warning": f"অংশ {req.chunk_index}-এ Gemini AI সমস্যা ({str(e)[:120]}), তাই বিল্ট-ইন ফরম্যাটার ব্যবহার হয়েছে।"
            }

    cleaned = clean_pdf_and_punctuate_offline(req.text)
    chapters = split_into_chapters_offline(cleaned)
    return {"chapters": chapters, "mode": "built-in", "warning": ""}


@app.post("/api/prepare")
async def prepare_text(req: PrepareRequest):
    return await prepare_text_chunk(req)


@app.post("/api/make_summary_slides")
async def make_summary_slides(req: SummarySlideRequest):
    if not req.gemini_api_key or not req.gemini_api_key.strip():
        raise HTTPException(status_code=400, detail="AI বুলেট-পয়েন্ট স্লাইডের জন্য Gemini API Key দিন।")

    endpoint = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent?key={req.gemini_api_key.strip()}"
    prompt = f"""Create 3 to 6 clean, engaging presentation slides in the same language (Bengali or English) summarizing the following chapter.
For each slide, use this exact format:
===SLIDE: Short Slide Title===
• Key point 1 (concise)
• Key point 2 (concise)
• Key point 3 (concise)

Do NOT output markdown code blocks or JSON.

CHAPTER TITLE: {req.title}
CONTENT:
{req.content[:12000]}
"""
    payload = {
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {"temperature": 0.3, "maxOutputTokens": 4096}
    }
    try:
        req_http = urllib.request.Request(
            endpoint,
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST"
        )
        with urllib.request.urlopen(req_http, timeout=60) as resp:
            result = json.loads(resp.read().decode("utf-8"))
        ai_text = result["candidates"][0]["content"]["parts"][0]["text"]
        slides = parse_markers_from_ai_text(ai_text, "SLIDE", req.title)
        if not slides:
            raise ValueError("স্লাইড তৈরি হয়নি।")
        return {"slides": slides}
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"স্লাইড তৈরিতে সমস্যা: {str(e)}")


@app.post("/api/preview")
async def preview_voice(req: PreviewRequest):
    preset = PRESET_MAP.get(req.preset_id)
    if not preset:
        raise HTTPException(status_code=404, detail="ভয়েস মডেল পাওয়া যায়নি।")

    sample_text = req.custom_text.strip() if req.custom_text and req.custom_text.strip() else preset["sample"]

    job_dir = AUDIO_DIR / "previews"
    job_dir.mkdir(exist_ok=True)

    try:
        if preset["engine"] == "gemini":
            style = (req.style_prompt or "").strip() or preset.get("style", "")
            audio_bytes = synthesize_gemini_wav(
                sample_text,
                preset["voice"],
                style,
                req.gemini_api_key or "",
                req.gemini_tts_model or "gemini-3.8-flash-lite-tts"
            )
            fname = f"preview_{uuid.uuid4().hex[:8]}.wav"
        else:
            rate = preset["rate"] + req.rate_offset
            pitch = preset["pitch"] + req.pitch_offset
            audio_bytes = await synthesize_edge_mp3(sample_text, preset["voice"], rate, pitch)
            fname = f"preview_{uuid.uuid4().hex[:8]}.mp3"
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

    (job_dir / fname).write_bytes(audio_bytes)
    return {"url": f"/api/audio/previews/{fname}"}


@app.post("/api/synthesize")
async def synthesize_audiobook(req: SynthesizeRequest):
    preset = PRESET_MAP.get(req.preset_id)
    if not preset:
        raise HTTPException(status_code=404, detail="ভয়েস মডেল পাওয়া যায়নি।")

    valid_chapters = [ch for ch in req.chapters if ch.content.strip()]
    if not valid_chapters:
        raise HTTPException(status_code=400, detail="অডিও তৈরি করার জন্য কোনো টেক্সট পাওয়া যায়নি।")

    job_id = uuid.uuid4().hex[:10]
    job_dir = AUDIO_DIR / job_id
    job_dir.mkdir(parents=True, exist_ok=True)

    is_gemini = preset["engine"] == "gemini"
    ext = "wav" if is_gemini else "mp3"

    full_mp3_buffer = bytearray()
    full_wav_chunks = []
    chapter_outputs = []
    full_script_parts = []

    try:
        for idx, ch in enumerate(valid_chapters, start=1):
            title = ch.title.strip() or f"অধ্যায় {idx}"
            body = ch.content.strip()
            sep = "।" if is_mostly_bengali(title + body) else "."

            spoken_text = f"{title}{sep}\n\n{body}" if req.include_titles else body
            full_script_parts.append(f"=== {title} ===\n\n{body}")

            if is_gemini:
                style = (req.style_prompt or "").strip() or preset.get("style", "")
                audio_bytes = synthesize_gemini_wav(
                    spoken_text,
                    preset["voice"],
                    style,
                    req.gemini_api_key or "",
                    req.gemini_tts_model or "gemini-3.8-flash-lite-tts"
                )
                full_wav_chunks.append((audio_bytes, "audio/wav"))
            else:
                rate = preset["rate"] + req.rate_offset
                pitch = preset["pitch"] + req.pitch_offset
                audio_bytes = await synthesize_edge_mp3(spoken_text, preset["voice"], rate, pitch)
                full_mp3_buffer.extend(audio_bytes)

            if not audio_bytes:
                raise RuntimeError(f"অধ্যায় {idx}-এর অডিও খালি এসেছে।")

            ch_filename = f"chapter_{idx:02d}.{ext}"
            (job_dir / ch_filename).write_bytes(audio_bytes)

            safe_title = re.sub(r"[^0-9A-Za-zঅ-হ়-ৣ_-]+", "_", title)[:40]
            chapter_outputs.append({
                "index": idx,
                "title": title,
                "filename": ch_filename,
                "play_url": f"/api/audio/{job_id}/{ch_filename}",
                "download_url": f"/api/audio/{job_id}/{ch_filename}?download=1",
                "download_name": f"{idx:02d}_{safe_title}.{ext}"
            })

        full_filename = f"complete_audiobook.{ext}"
        if is_gemini:
            merged_wav = merge_wav_or_pcm_chunks(full_wav_chunks)
            (job_dir / full_filename).write_bytes(merged_wav)
        else:
            (job_dir / full_filename).write_bytes(bytes(full_mp3_buffer))

        script_filename = "formatted_script.txt"
        (job_dir / script_filename).write_text("\n\n\n".join(full_script_parts), encoding="utf-8")

    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

    return {
        "job_id": job_id,
        "audio_ext": ext.upper(),
        "preset_name": preset["name"],
        "full_filename": full_filename,
        "full_play_url": f"/api/audio/{job_id}/{full_filename}",
        "full_download_url": f"/api/audio/{job_id}/{full_filename}?download=1",
        "full_download_name": full_filename,
        "script_download_url": f"/api/audio/{job_id}/{script_filename}?download=1",
        "chapters": chapter_outputs
    }


@app.post("/api/make_video")
async def make_video_from_slides(req: MakeVideoRequest):
    if not HAS_FFMPEG or not FFMPEG_EXE:
        raise HTTPException(status_code=501, detail="FFMPEG_NOT_INSTALLED")

    if not re.fullmatch(r"[A-Za-z0-9_-]+", req.job_id) or not re.fullmatch(r"[A-Za-z0-9_.-]+", req.audio_filename):
        raise HTTPException(status_code=400, detail="Invalid audio path")

    job_dir = AUDIO_DIR / req.job_id
    audio_path = job_dir / req.audio_filename
    if not audio_path.exists():
        raise HTTPException(status_code=404, detail="অডিও ফাইল পাওয়া যায়নি।")

    if not req.slides:
        raise HTTPException(status_code=400, detail="কোনো স্লাইড পাওয়া যায়নি।")

    vid_id = uuid.uuid4().hex[:8]
    work_dir = job_dir / f"vid_{vid_id}"
    work_dir.mkdir(parents=True, exist_ok=True)

    concat_lines = []
    last_slide_name = None

    try:
        for idx, s in enumerate(req.slides, start=1):
            b64 = s.image_base64.split(",", 1)[-1]
            img_bytes = base64.b64decode(b64)
            slide_name = f"slide_{idx:03d}.png"
            (work_dir / slide_name).write_bytes(img_bytes)

            dur = max(1.5, float(s.duration))
            # Add extra buffer on final slide so -shortest cuts exactly at audio end
            if idx == len(req.slides):
                dur += 15.0

            concat_lines.append(f"file '{slide_name}'")
            concat_lines.append(f"duration {dur:.2f}")
            last_slide_name = slide_name

        if last_slide_name:
            concat_lines.append(f"file '{last_slide_name}'")

        (work_dir / "concat.txt").write_text("\n".join(concat_lines), encoding="utf-8")

        out_filename = f"video_{Path(req.audio_filename).stem}_{vid_id}.mp4"
        out_path = job_dir / out_filename

        cmd = [
            FFMPEG_EXE, "-y",
            "-f", "concat", "-safe", "0", "-i", "concat.txt",
            "-i", str(audio_path.resolve()),
            "-vf", "fps=2,scale=1280:720:force_original_aspect_ratio=decrease,pad=1280:720:(ow-iw)/2:(oh-ih)/2,format=yuv420p",
            "-c:v", "libx264", "-preset", "ultrafast", "-tune", "stillimage",
            "-c:a", "aac", "-b:a", "128k",
            "-movflags", "+faststart",
            "-shortest",
            str(out_path.resolve())
        ]

        proc = subprocess.run(cmd, cwd=str(work_dir), capture_output=True, text=True, timeout=240)
        if proc.returncode != 0 or not out_path.exists():
            raise RuntimeError(proc.stderr[-500:] if proc.stderr else "FFmpeg encoding failed")

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"ভিডিও তৈরিতে সমস্যা হয়েছে: {str(e)}")

    return {
        "play_url": f"/api/audio/{req.job_id}/{out_filename}",
        "download_url": f"/api/audio/{req.job_id}/{out_filename}?download=1",
        "download_name": out_filename
    }


@app.get("/api/audio/{job_id}/{filename}")
async def serve_audio(job_id: str, filename: str, download: int = 0):
    if not re.fullmatch(r"[A-Za-z0-9_-]+", job_id) or not re.fullmatch(r"[A-Za-z0-9_.-]+", filename):
        raise HTTPException(status_code=400, detail="Invalid path")

    file_path = AUDIO_DIR / job_id / filename
    if not file_path.exists():
        raise HTTPException(status_code=404, detail="ফাইল পাওয়া যায়নি।")

    if filename.endswith(".txt"):
        media_type = "text/plain; charset=utf-8"
    elif filename.endswith(".wav"):
        media_type = "audio/wav"
    elif filename.endswith(".mp4"):
        media_type = "video/mp4"
    else:
        media_type = "audio/mpeg"

    if download == 1:
        return FileResponse(path=file_path, media_type=media_type, filename=filename)
    return FileResponse(path=file_path, media_type=media_type)


# ----------------------------
# Embedded Modern Bengali Web UI
# ----------------------------
HTML_PAGE = r"""<!DOCTYPE html>
<html lang="bn">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>স্মার্ট অডিওবুক, স্লাইড ও ভিডিও স্টুডিও</title>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link href="https://fonts.googleapis.com/css2?family=Hind+Siliguri:wght@400;500;600;700&display=swap" rel="stylesheet">
  <style>
    :root {
      --bg: #0f172a;
      --card: #1e293b;
      --card-2: #273549;
      --border: #334155;
      --text: #f8fafc;
      --muted: #94a3b8;
      --accent: #38bdf8;
      --accent-2: #818cf8;
      --success: #22c55e;
      --warn: #f59e0b;
      --danger: #ef4444;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: 'Hind Siliguri', system-ui, -apple-system, sans-serif;
      background: radial-gradient(circle at top right, #1e1b4b 0%, var(--bg) 45%);
      color: var(--text);
      min-height: 100vh;
      line-height: 1.6;
    }
    .container { max-width: 1080px; margin: 0 auto; padding: 28px 18px 60px; }
    header { text-align: center; margin-bottom: 28px; }
    header h1 {
      margin: 0;
      font-size: 2rem;
      background: linear-gradient(90deg, #38bdf8, #a78bfa);
      -webkit-background-clip: text;
      -webkit-text-fill-color: transparent;
    }
    header p { margin: 6px 0 0; color: var(--muted); font-size: 1rem; }
    .step-card {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 16px;
      padding: 22px;
      margin-bottom: 22px;
      box-shadow: 0 12px 30px rgba(0,0,0,0.25);
    }
    .step-title { display: flex; align-items: center; gap: 10px; font-size: 1.25rem; font-weight: 700; margin: 0 0 14px; }
    .badge {
      background: linear-gradient(135deg, var(--accent), var(--accent-2));
      color: #0f172a;
      width: 30px; height: 30px;
      border-radius: 50%;
      display: inline-flex; align-items: center; justify-content: center;
      font-weight: 700; font-size: 0.95rem; flex-shrink: 0;
    }
    .upload-zone {
      border: 2px dashed var(--border);
      border-radius: 12px;
      padding: 20px;
      text-align: center;
      background: rgba(15, 23, 42, 0.45);
      cursor: pointer;
      transition: 0.2s;
      margin-bottom: 14px;
    }
    .upload-zone:hover { border-color: var(--accent); background: rgba(56, 189, 248, 0.06); }
    textarea, input[type="text"], input[type="password"], input[type="number"], select {
      width: 100%;
      background: #0f172a;
      color: var(--text);
      border: 1px solid var(--border);
      border-radius: 10px;
      padding: 11px 14px;
      font-family: inherit;
      font-size: 0.98rem;
      outline: none;
    }
    textarea:focus, input:focus, select:focus { border-color: var(--accent); }
    textarea { min-height: 160px; resize: vertical; }
    .row { display: flex; flex-wrap: wrap; gap: 12px; align-items: center; margin-top: 12px; }
    .btn {
      background: linear-gradient(135deg, var(--accent), var(--accent-2));
      color: #0f172a;
      border: none;
      border-radius: 10px;
      padding: 11px 20px;
      font-family: inherit;
      font-size: 1rem;
      font-weight: 700;
      cursor: pointer;
      display: inline-flex; align-items: center; gap: 8px;
      text-decoration: none;
      transition: transform 0.12s, opacity 0.2s;
    }
    .btn:hover { opacity: 0.92; transform: translateY(-1px); }
    .btn:disabled { opacity: 0.5; cursor: not-allowed; transform: none; }
    .btn-secondary { background: var(--card-2); color: var(--text); border: 1px solid var(--border); }
    .btn-success { background: var(--success); color: #052e16; }
    .btn-video { background: linear-gradient(135deg, #f43f5e, #f59e0b); color: #fff; }
    .btn-sm { padding: 7px 14px; font-size: 0.9rem; }
    .btn-danger {
      background: rgba(239, 68, 68, 0.18);
      color: #fca5a5;
      border: 1px solid rgba(239, 68, 68, 0.4);
      padding: 7px 12px;
      font-size: 0.88rem;
    }
    .ai-box {
      background: rgba(15, 23, 42, 0.55);
      border: 1px solid var(--border);
      border-radius: 12px;
      padding: 14px;
      margin-top: 12px;
    }
    .chapter-card {
      background: rgba(15, 23, 42, 0.55);
      border: 1px solid var(--border);
      border-radius: 12px;
      padding: 14px;
      margin-bottom: 12px;
    }
    .chapter-header { display: flex; justify-content: space-between; align-items: center; gap: 10px; margin-bottom: 10px; flex-wrap: wrap; }
    .chapter-audio-box { margin-top: 10px; padding: 12px; border-radius: 10px; background: rgba(30, 41, 59, 0.7); border: 1px solid var(--border); }
    .preset-grid {
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(255px, 1fr));
      gap: 12px;
      margin-bottom: 16px;
    }
    .preset-card {
      background: #0f172a;
      border: 2px solid var(--border);
      border-radius: 12px;
      padding: 14px;
      cursor: pointer;
      transition: 0.18s;
    }
    .preset-card:hover { border-color: var(--accent); }
    .preset-card.active { border-color: var(--accent); background: rgba(56, 189, 248, 0.1); }
    .cat-tag {
      display: inline-block;
      font-size: 0.78rem;
      font-weight: 700;
      padding: 2px 9px;
      border-radius: 999px;
      background: rgba(129, 140, 248, 0.2);
      color: #c7d2fe;
      margin-bottom: 6px;
    }
    .cat-tag.gemini { background: rgba(56, 189, 248, 0.22); color: #7dd3fc; }
    .preset-name { font-weight: 700; font-size: 0.98rem; margin-bottom: 4px; }
    .preset-desc { font-size: 0.85rem; color: var(--muted); }
    .sliders {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(230px, 1fr));
      gap: 16px;
      background: rgba(15, 23, 42, 0.55);
      padding: 14px;
      border-radius: 12px;
      border: 1px solid var(--border);
      margin-bottom: 16px;
    }
    input[type="range"] { width: 100%; accent-color: var(--accent); }
    .status-msg { margin-top: 10px; padding: 10px 14px; border-radius: 10px; font-size: 0.95rem; display: none; white-space: pre-wrap; }
    .status-info { display: block; background: rgba(56, 189, 248, 0.15); border: 1px solid rgba(56, 189, 248, 0.35); color: #bae6fd; }
    .status-warn { display: block; background: rgba(245, 158, 11, 0.15); border: 1px solid rgba(245, 158, 11, 0.4); color: #fde68a; }
    .status-err { display: block; background: rgba(239, 68, 68, 0.18); border: 1px solid rgba(239, 68, 68, 0.4); color: #fecaca; }
    .audio-result-card { background: rgba(15, 23, 42, 0.65); border: 1px solid var(--border); border-radius: 12px; padding: 14px; margin-bottom: 12px; }
    audio, video { width: 100%; margin-top: 8px; border-radius: 10px; }
    .slide-canvas-wrap {
      position: relative;
      background: #020617;
      border-radius: 14px;
      overflow: hidden;
      border: 1px solid var(--border);
      margin-top: 12px;
    }
    #slideCanvas {
      width: 100%;
      height: auto;
      display: block;
    }
    .slide-controls {
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 10px;
      margin-top: 12px;
    }
    .hidden { display: none; }
  </style>
</head>
<body>
  <div class="container">
    <header>
      <h1>স্মার্ট অডিওবুক, স্লাইড ও ভিডিও স্টুডিও</h1>
      <p>PDF, Word বা টেক্সট থেকে নিখুঁত বিরামচিহ্ন, অধ্যায়, স্লাইড-শো এবং HD MP4 ভিডিও তৈরি করুন</p>
    </header>

    <!-- STEP 1 -->
    <section class="step-card">
      <h2 class="step-title"><span class="badge">১</span> PDF, Docs (DOCX), বা টেক্সট দিন</h2>
      <div class="upload-zone" onclick="document.getElementById('fileInput').click()">
        <input type="file" id="fileInput" accept=".pdf,.docx,.txt,.md" class="hidden" onchange="handleFileUpload(event)" />
        <strong>ফাইল আপলোড করতে এখানে ক্লিক করুন</strong> (.pdf, .docx, .txt)<br>
        <span style="color: var(--muted); font-size: 0.9rem;" id="fileStatus">অথবা নিচের বক্সে সরাসরি আপনার লেখা পেস্ট করুন</span>
      </div>

      <div id="pdfToolsBox" class="ai-box hidden" style="margin-bottom: 12px;">
        <div style="font-weight:700; margin-bottom:6px;">📄 বড় বা ভাঙা বাংলা PDF? নির্দিষ্ট পেজ থেকে AI OCR দিয়ে একদম শুদ্ধ টেক্সট তুলুন:</div>
        <div style="display:flex; flex-wrap:wrap; gap:10px; align-items:center;">
          <div style="width:120px;">
            <label style="font-size:0.85rem; color:var(--muted);">শুরু পেজ</label>
            <input type="number" id="ocrStartPage" value="1" min="1" />
          </div>
          <div style="width:120px;">
            <label style="font-size:0.85rem; color:var(--muted);">শেষ পেজ (সর্বোচ্চ ১২টি)</label>
            <input type="number" id="ocrEndPage" value="10" min="1" />
          </div>
          <div style="flex:1; min-width:220px; padding-top:20px;">
            <button class="btn btn-secondary btn-sm" id="aiOcrBtn" onclick="extractWithAiOcr()">📷 AI দিয়ে এই পেজগুলোর নির্ভুল বাংলা তুলুন</button>
          </div>
        </div>
      </div>

      <textarea id="rawText" placeholder="এখানে আপনার লেখা পেস্ট করুন অথবা উপরে ফাইল আপলোড করুন..."></textarea>

      <div class="ai-box">
        <label style="display:flex; align-items:center; gap:8px; cursor:pointer; font-weight:600;">
          <input type="checkbox" id="useAiCheck" onchange="toggleAiInput()" />
          AI দিয়ে ভাঙা বাংলা বানান ঠিক করা, দাঁড়ি-কমা ও অধ্যায় সাজাতে চাই (Gemini API Key লাগবে)
        </label>
        <div id="aiKeyWrap" class="hidden" style="margin-top:10px;">
          <input type="password" id="geminiKey" placeholder="আপনার Google Gemini API Key দিন" oninput="syncApiKey(this.value)" />
        </div>
      </div>

      <div class="row">
        <button class="btn" id="prepareBtn" onclick="prepareText()">✨ লেখা সাজান ও অধ্যায় তৈরি করুন</button>
        <button class="btn btn-danger hidden" id="stopPrepareBtn" onclick="stopPrepare = true">⏹️ থামান</button>
      </div>
      <div id="step1Status" class="status-msg"></div>
    </section>

    <!-- STEP 2 -->
    <section class="step-card hidden" id="step2Card">
      <h2 class="step-title"><span class="badge">২</span> সাজানো লেখা ও অধ্যায়সমূহ (প্রয়োজনে আলাদাভাবে অডিও বা স্লাইড বানান)</h2>
      <p style="color:var(--muted); margin-top:-6px; font-size:0.92rem;">নিচের ৩ নম্বর ধাপে ভয়েস বাছাই করে প্রতিটি অধ্যায়ের পাশে থাকা <strong>"🎙️ এই অধ্যায়টি অডিও করুন"</strong> বাটন দিয়ে একে একে অডিও ও স্লাইড/ভিডিও বানান।</p>
      <div id="chaptersContainer"></div>
      <div class="row">
        <button class="btn btn-secondary" onclick="addEmptyChapter()">+ নতুন অধ্যায় যোগ করুন</button>
      </div>
    </section>

    <!-- STEP 3 -->
    <section class="step-card hidden" id="step3Card">
      <h2 class="step-title"><span class="badge">৩</span> অডিও ভয়েস মডেল নির্বাচন করুন</h2>
      <div class="preset-grid" id="presetGrid"></div>

      <div id="geminiOptionsBox" class="sliders">
        <div>
          <label style="font-weight:600;">Gemini API Key (<a href="https://aistudio.google.com/apikey" target="_blank" style="color:var(--accent);">ফ্রি Key নিন</a>)</label>
          <input type="password" id="geminiKeyStep3" placeholder="AIzaSy... আপনার Gemini API Key দিন" oninput="syncApiKey(this.value)" style="margin-top:6px;" />
        </div>
        <div>
          <label style="font-weight:600;">Gemini ভয়েস মডেল</label>
          <select id="geminiTtsModel" style="margin-top:6px;">
            <option value="gemini-3.8-flash-lite-tts">Gemini 3.8 Flash-Lite TTS (দ্রুত ও কম চাপ)</option>
            <option value="gemini-3.8-flash-tts">Gemini 3.8 Flash TTS (সেরা স্টুডিও কোয়ালিটি)</option>
          </select>
        </div>
        <div style="grid-column: 1 / -1;">
          <label style="font-weight:600;">ভয়েস বলার ধরন / স্টাইল (ইচ্ছা হলে পরিবর্তন করতে পারেন)</label>
          <input type="text" id="stylePromptInput" placeholder="যেমন: Poised, calm documentary narration" style="margin-top:6px;" />
        </div>
      </div>

      <div id="edgeSlidersBox" class="sliders hidden">
        <div>
          <label>কথার গতি (Speed): <strong id="rateVal">0%</strong></label>
          <input type="range" id="rateRange" min="-30" max="30" value="0" oninput="document.getElementById('rateVal').innerText = (this.value > 0 ? '+' : '') + this.value + '%'" />
        </div>
        <div>
          <label>স্বরের গভীরতা (Pitch): <strong id="pitchVal">0Hz</strong></label>
          <input type="range" id="pitchRange" min="-10" max="10" value="0" oninput="document.getElementById('pitchVal').innerText = (this.value > 0 ? '+' : '') + this.value + 'Hz'" />
        </div>
      </div>

      <div class="row" style="margin-bottom: 12px;">
        <label style="display:flex; align-items:center; gap:8px; cursor:pointer;">
          <input type="checkbox" id="includeTitles" checked />
          প্রতিটি অডিওর শুরুতে অধ্যায়ের নাম/শিরোনাম বলবে
        </label>
      </div>

      <div class="row">
        <button class="btn btn-secondary" id="previewBtn" onclick="previewVoice()">🔊 ভয়েস টেস্ট (Preview)</button>
        <button class="btn" id="synthBtn" onclick="generateAudio()">🎙️ সব অধ্যায় একসাথে অডিও করুন</button>
      </div>
      <div id="previewPlayerWrap" class="hidden" style="margin-top:12px;">
        <audio id="previewAudio" controls></audio>
      </div>
      <div id="step3Status" class="status-msg"></div>
    </section>

    <!-- STEP 4 -->
    <section class="step-card hidden" id="step4Card">
      <h2 class="step-title"><span class="badge">৪</span> অডিও শুনুন ও ডাউনলোড করুন</h2>
      <div id="audioResults"></div>
    </section>

    <!-- STEP 5: SLIDE & VIDEO STUDIO -->
    <section class="step-card hidden" id="step5Card">
      <h2 class="step-title"><span class="badge">৫</span> স্লাইড ও HD ভিডিও স্টুডিও <span id="studioTargetName" style="font-size:0.95rem; color:var(--accent); font-weight:500;"></span></h2>

      <div class="sliders" style="margin-bottom:12px;">
        <div>
          <label style="font-weight:600;">স্লাইড থিম (রঙ ও ডিজাইন)</label>
          <select id="slideThemeSelect" onchange="drawCurrentSlide()" style="margin-top:6px;">
            <option value="history_gold">ইতিহাস ও ডকুমেন্টারি (Royal Dark Gold)</option>
            <option value="philosophy_indigo">দর্শন ও মননশীল (Midnight Indigo)</option>
            <option value="textbook_light">পাঠ্যবই ও একাডেমিক (Clean Light)</option>
          </select>
        </div>
        <div style="display:flex; flex-direction:column; justify-content:flex-end; gap:8px;">
          <button class="btn btn-secondary btn-sm" id="aiBulletBtn" onclick="convertToAiBulletSlides()">✨ AI দিয়ে বুলেট-পয়েন্ট স্লাইড বানান</button>
        </div>
      </div>

      <div class="slide-canvas-wrap">
        <canvas id="slideCanvas" width="1280" height="720"></canvas>
      </div>

      <div class="slide-controls">
        <div style="display:flex; gap:8px; align-items:center;">
          <button class="btn btn-secondary btn-sm" onclick="prevSlide()">◀ আগের স্লাইড</button>
          <strong id="slideCounter" style="min-width:95px; text-align:center;">স্লাইড ১ / ১</strong>
          <button class="btn btn-secondary btn-sm" onclick="nextSlide()">পরের স্লাইড ▶</button>
        </div>
        <div style="display:flex; gap:8px; flex-wrap:wrap;">
          <button class="btn btn-secondary btn-sm" onclick="toggleSlideShowPlay()">▶️ অডিওসহ স্লাইড-শো চালান</button>
          <button class="btn btn-video btn-sm" id="makeVideoBtn" onclick="exportMp4Video()">🎬 HD MP4 ভিডিও তৈরি ও ডাউনলোড</button>
        </div>
      </div>

      <audio id="studioAudio" controls class="hidden" style="margin-top:12px;"></audio>
      <div id="step5Status" class="status-msg"></div>
      <div id="videoResultBox" class="hidden" style="margin-top:14px;"></div>
    </section>
  </div>

  <script>
    let presets = [];
    let selectedPresetId = "gemini_cruz";
    let chapters = [];
    let uploadedFileObj = null;
    let stopPrepare = false;

    // Slide & Video Studio state
    let studioSlides = [];
    let currentSlideIdx = 0;
    let studioJobId = "";
    let studioAudioFilename = "";
    let studioAudioUrl = "";
    let studioRawTitle = "";
    let studioRawContent = "";
    let slideTimings = [];

    window.addEventListener("DOMContentLoaded", async () => {
      const savedKey = localStorage.getItem("gemini_api_key") || "";
      if (savedKey) {
        document.getElementById("geminiKey").value = savedKey;
        document.getElementById("geminiKeyStep3").value = savedKey;
      }

      const res = await fetch("/api/voices");
      const data = await res.json();
      presets = data.presets || [];
      renderPresets();
      updateEngineUI();

      // Auto-sync slide while playing in Slide Studio
      const sAudio = document.getElementById("studioAudio");
      sAudio.addEventListener("timeupdate", () => {
        if (!slideTimings.length || sAudio.paused) return;
        const t = sAudio.currentTime;
        for (let i = 0; i < slideTimings.length; i++) {
          if (t >= slideTimings[i].start && t < slideTimings[i].end) {
            if (currentSlideIdx !== i) {
              currentSlideIdx = i;
              drawCurrentSlide();
            }
            break;
          }
        }
      });
    });

    function syncApiKey(val) {
      document.getElementById("geminiKey").value = val;
      document.getElementById("geminiKeyStep3").value = val;
      localStorage.setItem("gemini_api_key", val.trim());
    }

    function toggleAiInput() {
      const checked = document.getElementById("useAiCheck").checked;
      document.getElementById("aiKeyWrap").classList.toggle("hidden", !checked);
    }

    function setStatus(elId, msg, type = "info") {
      const el = document.getElementById(elId);
      el.className = "status-msg status-" + type;
      el.innerText = msg;
    }

    function clearStatus(elId) {
      const el = document.getElementById(elId);
      el.className = "status-msg";
      el.innerText = "";
    }

    async function handleFileUpload(e) {
      const file = e.target.files[0];
      if (!file) return;
      uploadedFileObj = file;
      document.getElementById("fileStatus").innerText = "ফাইল পড়া হচ্ছে: " + file.name + "...";
      clearStatus("step1Status");

      const formData = new FormData();
      formData.append("file", file);

      try {
        const res = await fetch("/api/extract", { method: "POST", body: formData });
        const data = await res.json();
        if (!res.ok) throw new Error(data.detail || "ফাইল পড়তে ব্যর্থ");

        document.getElementById("rawText").value = data.text;
        let info = `✅ লোড হয়েছে: ${file.name} (মোট ${data.char_count} অক্ষর)`;
        if (data.total_pages > 0) {
          info = `✅ লোড হয়েছে: ${file.name} — মোট ${data.total_pages} পেজের মধ্যে ${data.extracted_pages} পেজ থেকে লেখা পাওয়া গেছে (${data.char_count} অক্ষর)`;
          document.getElementById("pdfToolsBox").classList.remove("hidden");
        } else {
          document.getElementById("pdfToolsBox").classList.add("hidden");
        }
        document.getElementById("fileStatus").innerText = info;

        if (data.total_pages > 0 && data.extracted_pages < data.total_pages) {
          setStatus("step1Status", `⚠️ মোট ${data.total_pages} পেজের মধ্যে ${data.total_pages - data.extracted_pages}টি পেজে লেখা ছিল না (সম্ভবত স্ক্যান করা ছবি)। চাইলে উপরের "📷 AI দিয়ে এই পেজগুলোর নির্ভুল বাংলা তুলুন" বাটন ব্যবহার করতে পারেন।`, "warn");
        }
      } catch (err) {
        document.getElementById("fileStatus").innerText = "❌ সমস্যা হয়েছে";
        if (file.name.toLowerCase().endsWith(".pdf")) {
          document.getElementById("pdfToolsBox").classList.remove("hidden");
        }
        setStatus("step1Status", err.message, "err");
      }
    }

    async function extractWithAiOcr() {
      if (!uploadedFileObj) {
        setStatus("step1Status", "প্রথমে একটি PDF ফাইল আপলোড করুন।", "err");
        return;
      }
      const apiKey = document.getElementById("geminiKey").value.trim() || document.getElementById("geminiKeyStep3").value.trim();
      if (!apiKey) {
        document.getElementById("useAiCheck").checked = true;
        toggleAiInput();
        setStatus("step1Status", "AI OCR ব্যবহার করতে নিচের বক্সে আপনার Gemini API Key দিন।", "err");
        return;
      }

      const startPage = parseInt(document.getElementById("ocrStartPage").value, 10) || 1;
      const endPage = parseInt(document.getElementById("ocrEndPage").value, 10) || (startPage + 9);

      const btn = document.getElementById("aiOcrBtn");
      btn.disabled = true;
      setStatus("step1Status", `🔍 পেজ ${startPage} থেকে ${endPage} পর্যন্ত Gemini AI সরাসরি ছবি/PDF দেখে শুদ্ধ বাংলা তুলছে...`, "info");

      const formData = new FormData();
      formData.append("file", uploadedFileObj);
      formData.append("gemini_api_key", apiKey);
      formData.append("start_page", startPage);
      formData.append("end_page", endPage);

      try {
        const res = await fetch("/api/extract_ai_ocr", { method: "POST", body: formData });
        const data = await res.json();
        if (!res.ok) throw new Error(data.detail || "AI OCR ব্যর্থ হয়েছে");

        document.getElementById("rawText").value = data.text;
        setStatus("step1Status", `✅ পেজ ${data.processed_from} থেকে ${data.processed_to} পর্যন্ত (মোট ${data.total_pages} পেজের মধ্যে) নির্ভুল লেখা তোলা হয়েছে!`, "info");
      } catch (err) {
        setStatus("step1Status", err.message, "err");
      } finally {
        btn.disabled = false;
      }
    }

    function splitRawTextForChunks(text, maxChars = 4200) {
      if (text.length <= maxChars) return [text];
      const paragraphs = text.split(/\n{2,}/);
      const chunks = [];
      let curr = "";
      for (const p of paragraphs) {
        const cleanP = p.trim();
        if (!cleanP) continue;
        if ((curr.length + cleanP.length + 2) <= maxChars) {
          curr = curr ? (curr + "\n\n" + cleanP) : cleanP;
        } else {
          if (curr) chunks.push(curr);
          if (cleanP.length > maxChars) {
            for (let i = 0; i < cleanP.length; i += maxChars) {
              chunks.push(cleanP.slice(i, i + maxChars));
            }
            curr = "";
          } else {
            curr = cleanP;
          }
        }
      }
      if (curr) chunks.push(curr);
      return chunks;
    }

    async function prepareText() {
      const text = document.getElementById("rawText").value.trim();
      if (!text) {
        setStatus("step1Status", "অনুগ্রহ করে টেক্সট লিখুন বা ফাইল আপলোড করুন।", "err");
        return;
      }

      const useAi = document.getElementById("useAiCheck").checked;
      const apiKey = document.getElementById("geminiKey").value.trim();
      if (apiKey) localStorage.setItem("gemini_api_key", apiKey);

      const btn = document.getElementById("prepareBtn");
      const stopBtn = document.getElementById("stopPrepareBtn");
      btn.disabled = true;
      stopPrepare = false;

      if (!useAi || !apiKey) {
        setStatus("step1Status", "লেখা পরিষ্কার করা হচ্ছে, দাঁড়ি-কমা বসানো হচ্ছে এবং অধ্যায় সাজানো হচ্ছে...", "info");
        try {
          const res = await fetch("/api/prepare_chunk", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ text, gemini_api_key: "", use_ai: false, chunk_index: 1 })
          });
          const data = await res.json();
          if (!res.ok) throw new Error(data.detail || "প্রসেস করতে সমস্যা হয়েছে");
          chapters = (data.chapters || []).map(ch => ({ ...ch, audio: null }));
          renderChapters();
          document.getElementById("step2Card").classList.remove("hidden");
          document.getElementById("step3Card").classList.remove("hidden");
          setStatus("step1Status", `✅ সফলভাবে ${chapters.length}টি অধ্যায়/টপিকে সাজানো হয়েছে (স্মার্ট বিল্ট-ইন প্রসেসর)।`, "info");
          document.getElementById("step2Card").scrollIntoView({ behavior: "smooth" });
        } catch (err) {
          setStatus("step1Status", err.message, "err");
        } finally {
          btn.disabled = false;
        }
        return;
      }

      const chunks = splitRawTextForChunks(text, 4200);
      chapters = [];
      let warnings = [];
      stopBtn.classList.remove("hidden");
      document.getElementById("step2Card").classList.remove("hidden");
      document.getElementById("step3Card").classList.remove("hidden");

      try {
        for (let i = 0; i < chunks.length; i++) {
          if (stopPrepare) break;
          setStatus("step1Status", `✨ Gemini AI দিয়ে লেখা ও দাঁড়ি-কমা সাজানো হচ্ছে... (অংশ ${i + 1} / ${chunks.length})`, "info");

          const res = await fetch("/api/prepare_chunk", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
              text: chunks[i],
              gemini_api_key: apiKey,
              use_ai: true,
              chunk_index: i + 1
            })
          });
          const data = await res.json();
          if (!res.ok) throw new Error(data.detail || "প্রসেস করতে সমস্যা হয়েছে");

          const newChs = (data.chapters || []).map(ch => ({ ...ch, audio: null }));
          chapters.push(...newChs);
          if (data.warning) warnings.push(data.warning);
          renderChapters();
        }

        if (warnings.length) {
          setStatus("step1Status", `⚠️ ${chapters.length}টি অধ্যায় তৈরি হয়েছে। কিছু অংশে সতর্কতা:\n` + warnings[0], "warn");
        } else if (stopPrepare) {
          setStatus("step1Status", `⏹️ থামানো হয়েছে! এ পর্যন্ত ${chapters.length}টি অধ্যায় সাজানো হয়েছে।`, "warn");
        } else {
          setStatus("step1Status", `✅ Gemini AI সফলভাবে ${chapters.length}টি অধ্যায়/টপিকে সাজিয়েছে!`, "info");
        }
      } catch (err) {
        setStatus("step1Status", err.message, "err");
      } finally {
        btn.disabled = false;
        stopBtn.classList.add("hidden");
      }
    }

    function renderChapters() {
      const container = document.getElementById("chaptersContainer");
      container.innerHTML = "";

      chapters.forEach((ch, idx) => {
        const card = document.createElement("div");
        card.className = "chapter-card";

        const header = document.createElement("div");
        header.className = "chapter-header";

        const titleInput = document.createElement("input");
        titleInput.type = "text";
        titleInput.style.flex = "1";
        titleInput.style.minWidth = "220px";
        titleInput.value = ch.title;
        titleInput.placeholder = "অধ্যায় বা টপিকের নাম";
        titleInput.oninput = (e) => { chapters[idx].title = e.target.value; };

        const btnGroup = document.createElement("div");
        btnGroup.style.display = "flex";
        btnGroup.style.gap = "8px";

        const genOneBtn = document.createElement("button");
        genOneBtn.className = "btn btn-sm";
        genOneBtn.innerText = "🎙️ এই অধ্যায়টি অডিও করুন";
        genOneBtn.onclick = () => generateSingleChapter(idx, genOneBtn);

        const delBtn = document.createElement("button");
        delBtn.className = "btn btn-danger";
        delBtn.innerText = "মুছুন";
        delBtn.onclick = () => {
          chapters.splice(idx, 1);
          renderChapters();
        };

        btnGroup.appendChild(genOneBtn);
        btnGroup.appendChild(delBtn);

        header.appendChild(titleInput);
        header.appendChild(btnGroup);

        const bodyArea = document.createElement("textarea");
        bodyArea.value = ch.content;
        bodyArea.style.minHeight = "120px";
        bodyArea.oninput = (e) => { chapters[idx].content = e.target.value; };

        card.appendChild(header);
        card.appendChild(bodyArea);

        const statusDiv = document.createElement("div");
        statusDiv.id = `chStatus_${idx}`;
        statusDiv.className = "status-msg";
        card.appendChild(statusDiv);

        if (ch.audio) {
          const audioBox = document.createElement("div");
          audioBox.className = "chapter-audio-box";

          const topBar = document.createElement("div");
          topBar.style.cssText = "display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px;";
          topBar.innerHTML = `<strong>✅ অডিও প্রস্তুত (${escapeHtml(ch.audio.ext)})</strong>`;

          const actionWrap = document.createElement("div");
          actionWrap.style.cssText = "display:flex; gap:8px; flex-wrap:wrap;";

          const slideBtn = document.createElement("button");
          slideBtn.className = "btn btn-video btn-sm";
          slideBtn.innerText = "🎞️ স্লাইড ও ভিডিও বানান";
          slideBtn.onclick = () => openSlideStudioForChapter(idx);

          const dlLink = document.createElement("a");
          dlLink.className = "btn btn-success btn-sm";
          dlLink.href = ch.audio.download_url;
          dlLink.download = ch.audio.download_name;
          dlLink.innerText = "⬇️ ডাউনলোড";

          actionWrap.appendChild(slideBtn);
          actionWrap.appendChild(dlLink);
          topBar.appendChild(actionWrap);

          const audioEl = document.createElement("audio");
          audioEl.controls = true;
          audioEl.src = ch.audio.play_url;

          audioBox.appendChild(topBar);
          audioBox.appendChild(audioEl);
          card.appendChild(audioBox);
        }

        container.appendChild(card);
      });
    }

    async function generateSingleChapter(idx, btn) {
      const ch = chapters[idx];
      if (!ch || !ch.content.trim()) {
        setStatus(`chStatus_${idx}`, "এই অধ্যায়ে কোনো লেখা নেই।", "err");
        return;
      }

      btn.disabled = true;
      const oldText = btn.innerText;
      btn.innerText = "⏳ তৈরি হচ্ছে...";
      setStatus(`chStatus_${idx}`, "অডিও তৈরি হচ্ছে (সার্ভারে চাপ থাকলে অটোমেটিক retry করবে, একটু অপেক্ষা করুন)...", "info");

      const rate_offset = parseInt(document.getElementById("rateRange").value, 10) || 0;
      const pitch_offset = parseInt(document.getElementById("pitchRange").value, 10) || 0;
      const include_titles = document.getElementById("includeTitles").checked;
      const gemini_api_key = document.getElementById("geminiKeyStep3").value.trim();
      const gemini_tts_model = document.getElementById("geminiTtsModel").value;
      const style_prompt = document.getElementById("stylePromptInput").value;

      try {
        const res = await fetch("/api/synthesize", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            chapters: [{ title: ch.title, content: ch.content }],
            preset_id: selectedPresetId,
            rate_offset,
            pitch_offset,
            include_titles,
            gemini_api_key,
            gemini_tts_model,
            style_prompt
          })
        });
        const data = await res.json();
        if (!res.ok) throw new Error(data.detail || "অডিও তৈরি করতে সমস্যা হয়েছে");

        const outCh = data.chapters[0];
        chapters[idx].audio = {
          job_id: data.job_id,
          filename: outCh.filename,
          ext: data.audio_ext,
          play_url: outCh.play_url,
          download_url: outCh.download_url,
          download_name: outCh.download_name
        };
        renderChapters();
      } catch (err) {
        setStatus(`chStatus_${idx}`, err.message, "err");
        btn.disabled = false;
        btn.innerText = oldText;
      }
    }

    function addEmptyChapter() {
      chapters.push({ title: `নতুন অধ্যায় ${chapters.length + 1}`, content: "", audio: null });
      renderChapters();
    }

    function renderPresets() {
      const grid = document.getElementById("presetGrid");
      grid.innerHTML = "";
      presets.forEach((p) => {
        const card = document.createElement("div");
        card.className = "preset-card" + (p.id === selectedPresetId ? " active" : "");
        card.onclick = () => {
          selectedPresetId = p.id;
          renderPresets();
          updateEngineUI();
        };
        const isGemini = p.engine === "gemini";
        card.innerHTML = `
          <span class="cat-tag ${isGemini ? 'gemini' : ''}">${p.category}</span>
          <div class="preset-name">${p.name}</div>
          <div class="preset-desc">${p.desc}</div>
        `;
        grid.appendChild(card);
      });
    }

    function updateEngineUI() {
      const preset = presets.find(p => p.id === selectedPresetId);
      if (!preset) return;
      const isGemini = preset.engine === "gemini";
      document.getElementById("geminiOptionsBox").classList.toggle("hidden", !isGemini);
      document.getElementById("edgeSlidersBox").classList.toggle("hidden", isGemini);
      if (isGemini) {
        document.getElementById("stylePromptInput").value = preset.style || "";
      }
    }

    async function previewVoice() {
      const btn = document.getElementById("previewBtn");
      btn.disabled = true;
      clearStatus("step3Status");

      const rate_offset = parseInt(document.getElementById("rateRange").value, 10) || 0;
      const pitch_offset = parseInt(document.getElementById("pitchRange").value, 10) || 0;
      const gemini_api_key = document.getElementById("geminiKeyStep3").value.trim();
      const gemini_tts_model = document.getElementById("geminiTtsModel").value;
      const style_prompt = document.getElementById("stylePromptInput").value;

      try {
        const res = await fetch("/api/preview", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            preset_id: selectedPresetId,
            rate_offset,
            pitch_offset,
            gemini_api_key,
            gemini_tts_model,
            style_prompt
          })
        });
        const data = await res.json();
        if (!res.ok) throw new Error(data.detail || "প্রিভিউ ব্যর্থ হয়েছে");

        const wrap = document.getElementById("previewPlayerWrap");
        const audio = document.getElementById("previewAudio");
        audio.src = data.url;
        wrap.classList.remove("hidden");
        audio.play();
      } catch (err) {
        setStatus("step3Status", err.message, "err");
      } finally {
        btn.disabled = false;
      }
    }

    async function generateAudio() {
      const valid = chapters.filter(c => c.content && c.content.trim()).map(c => ({ title: c.title, content: c.content }));
      if (!valid.length) {
        setStatus("step3Status", "কমপক্ষে একটি অধ্যায়ে টেক্সট থাকতে হবে।", "err");
        return;
      }

      const btn = document.getElementById("synthBtn");
      btn.disabled = true;
      setStatus("step3Status", "সব অধ্যায়ের অডিও তৈরি হচ্ছে... (বড় বই হলে কয়েক মিনিট সময় লাগতে পারে)", "info");

      const rate_offset = parseInt(document.getElementById("rateRange").value, 10) || 0;
      const pitch_offset = parseInt(document.getElementById("pitchRange").value, 10) || 0;
      const include_titles = document.getElementById("includeTitles").checked;
      const gemini_api_key = document.getElementById("geminiKeyStep3").value.trim();
      const gemini_tts_model = document.getElementById("geminiTtsModel").value;
      const style_prompt = document.getElementById("stylePromptInput").value;

      try {
        const res = await fetch("/api/synthesize", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            chapters: valid,
            preset_id: selectedPresetId,
            rate_offset,
            pitch_offset,
            include_titles,
            gemini_api_key,
            gemini_tts_model,
            style_prompt
          })
        });
        const data = await res.json();
        if (!res.ok) throw new Error(data.detail || "অডিও তৈরি করতে সমস্যা হয়েছে");

        renderResults(data, valid);
        setStatus("step3Status", "✅ সব অধ্যায়ের অডিও সফলভাবে তৈরি হয়েছে!", "info");
        document.getElementById("step4Card").classList.remove("hidden");
        document.getElementById("step4Card").scrollIntoView({ behavior: "smooth" });
      } catch (err) {
        setStatus("step3Status", err.message, "err");
      } finally {
        btn.disabled = false;
      }
    }

    function escapeHtml(str) {
      return str.replace(/[&<>"']/g, m => ({
        "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"
      }[m]));
    }

    function renderResults(data, validChapters) {
      const container = document.getElementById("audioResults");
      container.innerHTML = "";
      const ext = data.audio_ext || "MP3";

      const fullCard = document.createElement("div");
      fullCard.className = "audio-result-card";
      fullCard.style.borderColor = "var(--accent)";
      fullCard.innerHTML = `
        <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;">
          <div>
            <strong style="font-size:1.1rem;">🎧 সম্পূর্ণ অডিওবুক (সব অধ্যায় একসাথে)</strong><br>
            <span style="color:var(--muted); font-size:0.9rem;">ভয়েস মডেল: ${escapeHtml(data.preset_name)} (${ext})</span>
          </div>
          <div style="display:flex; gap:8px; flex-wrap:wrap;" id="fullActionBtns">
            <a class="btn btn-success btn-sm" href="${data.full_download_url}" download="${escapeHtml(data.full_download_name)}">⬇️ সম্পূর্ণ ${ext} ডাউনলোড</a>
            <a class="btn btn-secondary btn-sm" href="${data.script_download_url}" download="formatted_script.txt">📄 সাজানো টেক্সট (.txt)</a>
          </div>
        </div>
        <audio controls src="${data.full_play_url}"></audio>
      `;

      const fullSlideBtn = document.createElement("button");
      fullSlideBtn.className = "btn btn-video btn-sm";
      fullSlideBtn.innerText = "🎞️ সম্পূর্ণ বইয়ের স্লাইড ও ভিডিও বানান";
      fullSlideBtn.onclick = () => openSlideStudioCustom(
        "সম্পূর্ণ অডিওবুক",
        validChapters,
        data.job_id,
        data.full_filename,
        data.full_play_url
      );
      fullCard.querySelector("#fullActionBtns").prepend(fullSlideBtn);
      container.appendChild(fullCard);

      const h3 = document.createElement("h3");
      h3.style.margin = "16px 0 10px";
      h3.innerText = "অধ্যায় অনুযায়ী আলাদা অডিও:";
      container.appendChild(h3);

      data.chapters.forEach((ch, idx) => {
        const card = document.createElement("div");
        card.className = "audio-result-card";
        card.innerHTML = `
          <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;">
            <strong>অধ্যায় ${ch.index}: ${escapeHtml(ch.title)}</strong>
            <div style="display:flex; gap:8px; flex-wrap:wrap;" class="ch-acts">
              <a class="btn btn-secondary btn-sm" href="${ch.download_url}" download="${escapeHtml(ch.download_name)}">⬇️ ডাউনলোড ${ext}</a>
            </div>
          </div>
          <audio controls src="${ch.play_url}"></audio>
        `;
        const sBtn = document.createElement("button");
        sBtn.className = "btn btn-video btn-sm";
        sBtn.innerText = "🎞️ স্লাইড ও ভিডিও";
        sBtn.onclick = () => openSlideStudioCustom(
          ch.title,
          [validChapters[idx]],
          data.job_id,
          ch.filename,
          ch.play_url
        );
        card.querySelector(".ch-acts").prepend(sBtn);
        container.appendChild(card);
      });
    }

    // ----------------------------
    // Slide & HD Video Studio Logic
    // ----------------------------
    function buildReadingSlides(chapterList) {
      const slides = [];
      chapterList.forEach((ch, cIdx) => {
        const title = (ch.title || `অধ্যায় ${cIdx + 1}`).trim();
        slides.push({
          isTitleSlide: true,
          heading: title,
          body: chapterList.length > 1 ? `অধ্যায় ${cIdx + 1}` : "অডিওবুক ও স্লাইড প্রেজেন্টেশন"
        });

        const text = (ch.content || "").trim();
        const sentences = text.split(/(?<=[।\.?!\n])\s+/);
        let curr = "";
        for (const s of sentences) {
          const cleanS = s.trim();
          if (!cleanS) continue;
          if ((curr.length + cleanS.length + 1) <= 340) {
            curr = curr ? (curr + " " + cleanS) : cleanS;
          } else {
            if (curr) slides.push({ isTitleSlide: false, heading: title, body: curr });
            if (cleanS.length > 340) {
              for (let i = 0; i < cleanS.length; i += 320) {
                slides.push({ isTitleSlide: false, heading: title, body: cleanS.slice(i, i + 320) });
              }
              curr = "";
            } else {
              curr = cleanS;
            }
          }
        }
        if (curr) slides.push({ isTitleSlide: false, heading: title, body: curr });
      });
      return slides;
    }

    async function openSlideStudioForChapter(idx) {
      const ch = chapters[idx];
      if (!ch || !ch.audio) return;
      await openSlideStudioCustom(
        ch.title,
        [{ title: ch.title, content: ch.content }],
        ch.audio.job_id,
        ch.audio.filename,
        ch.audio.play_url
      );
    }

    async function openSlideStudioCustom(label, chapterList, jobId, audioFilename, playUrl) {
      await document.fonts.ready;
      studioJobId = jobId;
      studioAudioFilename = audioFilename;
      studioAudioUrl = playUrl;
      studioRawTitle = label;
      studioRawContent = chapterList.map(c => c.content).join("\n\n");

      studioSlides = buildReadingSlides(chapterList);
      currentSlideIdx = 0;

      document.getElementById("studioTargetName").innerText = `— ${label}`;
      document.getElementById("step5Card").classList.remove("hidden");
      document.getElementById("videoResultBox").classList.add("hidden");
      clearStatus("step5Status");

      const sAudio = document.getElementById("studioAudio");
      sAudio.src = playUrl;
      sAudio.classList.remove("hidden");
      sAudio.onloadedmetadata = () => computeSlideTimings(sAudio.duration);

      drawCurrentSlide();
      document.getElementById("step5Card").scrollIntoView({ behavior: "smooth" });
    }

    function computeSlideTimings(totalDur) {
      if (!totalDur || !isFinite(totalDur) || !studioSlides.length) return [];
      const weights = studioSlides.map(s => s.isTitleSlide ? 25 : Math.max(40, s.body.length));
      const totalWeight = weights.reduce((a, b) => a + b, 0);
      let cursor = 0;
      slideTimings = weights.map((w, idx) => {
        const dur = (w / totalWeight) * totalDur;
        const item = { start: cursor, end: cursor + dur, duration: dur };
        cursor += dur;
        return item;
      });
      if (slideTimings.length) slideTimings[slideTimings.length - 1].end = totalDur + 1;
      return slideTimings;
    }

    function wrapCanvasLines(ctx, text, maxWidth) {
      const paragraphs = text.split(/\n+/);
      const lines = [];
      for (const para of paragraphs) {
        const words = para.trim().split(/\s+/);
        let line = "";
        for (const w of words) {
          const test = line ? (line + " " + w) : w;
          if (ctx.measureText(test).width > maxWidth && line) {
            lines.push(line);
            line = w;
          } else {
            line = test;
          }
        }
        if (line) lines.push(line);
        lines.push("");
      }
      while (lines.length && lines[lines.length - 1] === "") lines.pop();
      return lines;
    }

    function renderSlideToCanvas(canvas, slide, index, total, themeId) {
      const ctx = canvas.getContext("2d");
      const W = 1280, H = 720;
      canvas.width = W;
      canvas.height = H;

      const themes = {
        history_gold: { bg1: "#0f172a", bg2: "#1e1b2e", accent: "#f59e0b", title: "#fef3c7", text: "#f8fafc", muted: "#94a3b8", card: "rgba(255,255,255,0.04)" },
        philosophy_indigo: { bg1: "#090d1f", bg2: "#1e1b4b", accent: "#38bdf8", title: "#e0f2fe", text: "#f1f5f9", muted: "#94a3b8", card: "rgba(56,189,248,0.05)" },
        textbook_light: { bg1: "#f8fafc", bg2: "#e2e8f0", accent: "#2563eb", title: "#0f172a", text: "#1e293b", muted: "#475569", card: "rgba(255,255,255,0.85)" }
      };
      const th = themes[themeId] || themes.history_gold;

      // Background gradient
      const grad = ctx.createLinearGradient(0, 0, W, H);
      grad.addColorStop(0, th.bg1);
      grad.addColorStop(1, th.bg2);
      ctx.fillStyle = grad;
      ctx.fillRect(0, 0, W, H);

      // Subtle card panel
      ctx.fillStyle = th.card;
      ctx.beginPath();
      ctx.roundRect(56, 52, W - 112, H - 120, 24);
      ctx.fill();
      ctx.strokeStyle = th.accent;
      ctx.globalAlpha = 0.28;
      ctx.lineWidth = 2;
      ctx.stroke();
      ctx.globalAlpha = 1;

      // Top accent bar
      ctx.fillStyle = th.accent;
      ctx.fillRect(56, 52, W - 112, 8);

      if (slide.isTitleSlide) {
        ctx.textAlign = "center";
        ctx.fillStyle = th.accent;
        ctx.font = "700 28px 'Hind Siliguri', sans-serif";
        ctx.fillText(slide.body || "অডিওবুক উপস্থাপনা", W / 2, 230);

        ctx.fillStyle = th.title;
        ctx.font = "700 54px 'Hind Siliguri', sans-serif";
        const titleLines = wrapCanvasLines(ctx, slide.heading, W - 220);
        let y = 320;
        titleLines.slice(0, 4).forEach(line => {
          ctx.fillText(line, W / 2, y);
          y += 72;
        });
      } else {
        ctx.textAlign = "left";
        ctx.fillStyle = th.accent;
        ctx.font = "700 26px 'Hind Siliguri', sans-serif";
        ctx.fillText(slide.heading.slice(0, 70), 96, 118);

        ctx.fillStyle = th.text;
        let fontSize = 34;
        let lines = [];
        while (fontSize >= 22) {
          ctx.font = `500 ${fontSize}px 'Hind Siliguri', sans-serif`;
          lines = wrapCanvasLines(ctx, slide.body, W - 192);
          if (lines.length * (fontSize * 1.55) <= 440) break;
          fontSize -= 3;
        }

        const lineHeight = fontSize * 1.55;
        let y = 185;
        lines.forEach(line => {
          if (line === "") {
            y += lineHeight * 0.45;
          } else {
            ctx.fillText(line, 96, y);
            y += lineHeight;
          }
        });
      }

      // Footer & progress bar
      ctx.textAlign = "right";
      ctx.fillStyle = th.muted;
      ctx.font = "600 22px 'Hind Siliguri', sans-serif";
      ctx.fillText(`স্লাইড ${index + 1} / ${total}`, W - 70, H - 28);

      const progW = ((index + 1) / total) * (W - 112);
      ctx.fillStyle = th.accent;
      ctx.fillRect(56, H - 16, progW, 6);
    }

    function drawCurrentSlide() {
      if (!studioSlides.length) return;
      const canvas = document.getElementById("slideCanvas");
      const theme = document.getElementById("slideThemeSelect").value;
      renderSlideToCanvas(canvas, studioSlides[currentSlideIdx], currentSlideIdx, studioSlides.length, theme);
      document.getElementById("slideCounter").innerText = `স্লাইড ${currentSlideIdx + 1} / ${studioSlides.length}`;
    }

    function prevSlide() {
      if (currentSlideIdx > 0) {
        currentSlideIdx--;
        drawCurrentSlide();
      }
    }

    function nextSlide() {
      if (currentSlideIdx < studioSlides.length - 1) {
        currentSlideIdx++;
        drawCurrentSlide();
      }
    }

    function toggleSlideShowPlay() {
      const sAudio = document.getElementById("studioAudio");
      if (sAudio.paused) {
        if (!slideTimings.length && isFinite(sAudio.duration)) computeSlideTimings(sAudio.duration);
        sAudio.play();
      } else {
        sAudio.pause();
      }
    }

    async function convertToAiBulletSlides() {
      const apiKey = document.getElementById("geminiKeyStep3").value.trim() || document.getElementById("geminiKey").value.trim();
      if (!apiKey) {
        setStatus("step5Status", "AI বুলেট-পয়েন্ট স্লাইডের জন্য ৩ নম্বর ধাপে আপনার Gemini API Key দিন।", "err");
        return;
      }

      const btn = document.getElementById("aiBulletBtn");
      btn.disabled = true;
      setStatus("step5Status", "✨ AI দিয়ে মূল পয়েন্ট বের করে সুন্দর স্লাইড বানানো হচ্ছে...", "info");

      try {
        const res = await fetch("/api/make_summary_slides", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            title: studioRawTitle,
            content: studioRawContent,
            gemini_api_key: apiKey
          })
        });
        const data = await res.json();
        if (!res.ok) throw new Error(data.detail || "স্লাইড বানানো যায়নি");

        const aiSlides = [{ isTitleSlide: true, heading: studioRawTitle, body: "সারসংক্ষেপ ও মূল পয়েন্ট" }];
        data.slides.forEach(s => {
          aiSlides.push({ isTitleSlide: false, heading: s.title, body: s.content });
        });

        studioSlides = aiSlides;
        currentSlideIdx = 0;
        const sAudio = document.getElementById("studioAudio");
        if (isFinite(sAudio.duration)) computeSlideTimings(sAudio.duration);
        drawCurrentSlide();
        setStatus("step5Status", `✅ ${studioSlides.length}টি AI বুলেট-পয়েন্ট স্লাইড তৈরি হয়েছে! এখন চাইলে ভিডিও বানাতে পারেন।`, "info");
      } catch (err) {
        setStatus("step5Status", err.message, "err");
      } finally {
        btn.disabled = false;
      }
    }

    async function exportMp4Video() {
      if (!studioSlides.length || !studioJobId) return;

      const btn = document.getElementById("makeVideoBtn");
      btn.disabled = true;
      setStatus("step5Status", "🎬 স্লাইড ছবি ও অডিও জুড়ে HD MP4 ভিডিও তৈরি হচ্ছে... (১০-৩০ সেকেন্ড সময় লাগতে পারে)", "info");

      await document.fonts.ready;
      const sAudio = document.getElementById("studioAudio");
      if (!isFinite(sAudio.duration) || sAudio.duration <= 0) {
        await new Promise(resolve => {
          sAudio.addEventListener("loadedmetadata", resolve, { once: true });
          sAudio.load();
        });
      }

      const timings = computeSlideTimings(sAudio.duration || (studioSlides.length * 6));
      const theme = document.getElementById("slideThemeSelect").value;
      const offCanvas = document.createElement("canvas");

      const slidePayload = studioSlides.map((sl, i) => {
        renderSlideToCanvas(offCanvas, sl, i, studioSlides.length, theme);
        return {
          image_base64: offCanvas.toDataURL("image/png"),
          duration: timings[i] ? timings[i].duration : 5.0
        };
      });

      try {
        const res = await fetch("/api/make_video", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            job_id: studioJobId,
            audio_filename: studioAudioFilename,
            slides: slidePayload
          })
        });
        const data = await res.json();

        if (res.status === 501) {
          setStatus("step5Status", "⚠️ আপনার কম্পিউটারে FFmpeg ইনস্টল নেই, তাই ব্রাউজার দিয়ে সরাসরি ভিডিও রেকর্ড হচ্ছে (ভিডিও শেষ না হওয়া পর্যন্ত ট্যাব খোলা রাখুন)...", "warn");
          await recordVideoInBrowserFallback(sAudio, timings, theme);
          return;
        }

        if (!res.ok) throw new Error(data.detail || "ভিডিও তৈরি ব্যর্থ হয়েছে");

        const box = document.getElementById("videoResultBox");
        box.classList.remove("hidden");
        box.innerHTML = `
          <div class="audio-result-card" style="border-color: var(--success);">
            <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;">
              <strong>🎉 আপনার HD MP4 ভিডিও প্রস্তুত!</strong>
              <a class="btn btn-success btn-sm" href="${data.download_url}" download="${escapeHtml(data.download_name)}">⬇️ MP4 ভিডিও ডাউনলোড করুন</a>
            </div>
            <video controls src="${data.play_url}"></video>
          </div>
        `;
        setStatus("step5Status", "✅ HD MP4 ভিডিও সফলভাবে তৈরি হয়েছে!", "info");
      } catch (err) {
        setStatus("step5Status", err.message, "err");
      } finally {
        btn.disabled = false;
      }
    }

    async function recordVideoInBrowserFallback(audioEl, timings, theme) {
      const canvas = document.getElementById("slideCanvas");
      const stream = canvas.captureStream(2);
      const audioCtx = new (window.AudioContext || window.webkitAudioContext)();
      const resp = await fetch(audioEl.src);
      const buf = await audioCtx.decodeAudioData(await resp.arrayBuffer());
      const src = audioCtx.createBufferSource();
      src.buffer = buf;
      const dest = audioCtx.createMediaStreamDestination();
      src.connect(dest);

      const combined = new MediaStream([...stream.getVideoTracks(), ...dest.stream.getAudioTracks()]);
      const mime = MediaRecorder.isTypeSupported("video/mp4") ? "video/mp4" : "video/webm";
      const rec = new MediaRecorder(combined, { mimeType: mime });
      const chunks = [];
      rec.ondataavailable = e => { if (e.data.size) chunks.push(e.data); };

      const done = new Promise(resolve => { rec.onstop = resolve; });
      rec.start();
      src.start();

      const startT = performance.now();
      const timer = setInterval(() => {
        const elapsed = (performance.now() - startT) / 1000;
        for (let i = 0; i < timings.length; i++) {
          if (elapsed >= timings[i].start && elapsed < timings[i].end) {
            currentSlideIdx = i;
            drawCurrentSlide();
            break;
          }
        }
      }, 400);

      src.onended = () => {
        clearInterval(timer);
        rec.stop();
        audioCtx.close();
      };

      await done;
      const blob = new Blob(chunks, { type: mime });
      const url = URL.createObjectURL(blob);
      const ext = mime.includes("mp4") ? "mp4" : "webm";

      const box = document.getElementById("videoResultBox");
      box.classList.remove("hidden");
      box.innerHTML = `
        <div class="audio-result-card" style="border-color: var(--success);">
          <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;">
            <strong>🎉 ভিডিও প্রস্তুত!</strong>
            <a class="btn btn-success btn-sm" href="${url}" download="audiobook_video.${ext}">⬇️ ভিডিও ডাউনলোড (${ext.toUpperCase()})</a>
          </div>
          <video controls src="${url}"></video>
        </div>
      `;
      setStatus("step5Status", "✅ ভিডিও সফলভাবে তৈরি হয়েছে!", "info");
    }
  </script>
</body>
</html>
"""

if __name__ == "__main__":
    import uvicorn
    port = int(os.environ.get("PORT", 8000))
    print(f"\n✅ অ্যাপটি চালু হচ্ছে! ব্রাউজারে ওপেন করুন: http://localhost:{port}\n")
    uvicorn.run(app, host="0.0.0.0", port=port)