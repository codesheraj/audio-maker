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
    html_file = BASE_DIR / "index.html"
    if not html_file.exists():
        return HTMLResponse("<h1>index.html ফাইলটি পাওয়া যায়নি! app.py-এর পাশেই index.html সেভ করুন।</h1>", status_code=500)
    return HTMLResponse(content=html_file.read_text(encoding="utf-8"))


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

            return {
                "text": text,
                "filename": file.filename,
                "is_pdf": True,
                "total_pages": total_pages,
                "extracted_pages": extracted_pages,
                "char_count": len(text)
            }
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
        raise HTTPException(status_code=400, detail="ফাইল থেকে কোনো লেখা পাওয়া যায়নি।")

    return {
        "text": text,
        "filename": file.filename,
        "is_pdf": False,
        "total_pages": 0,
        "extracted_pages": 0,
        "char_count": len(text)
    }


@app.post("/api/extract_ai_ocr")
async def extract_pdf_with_gemini_ocr(
    file: UploadFile = File(...),
    gemini_api_key: str = Form(...),
    start_page: int = Form(1),
    end_page: int = Form(8)
):
    if not gemini_api_key or not gemini_api_key.strip():
        raise HTTPException(status_code=400, detail="AI OCR-এর জন্য Gemini API Key দিতে হবে।")
    if not HAS_PYMUPDF:
        raise HTTPException(status_code=500, detail="সার্ভারে PyMuPDF (fitz) ইনস্টল নেই।")

    filename = (file.filename or "").lower()
    if not filename.endswith(".pdf"):
        raise HTTPException(status_code=400, detail="AI OCR শুধুমাত্র PDF ফাইলের জন্য।")

    raw_bytes = await file.read()
    try:
        src_doc = fitz.open(stream=raw_bytes, filetype="pdf")
        total_pages = len(src_doc)
        s_idx = max(0, start_page - 1)
        e_idx = min(total_pages, end_page)
        if e_idx <= s_idx:
            raise HTTPException(status_code=400, detail="সঠিক পেজ নম্বর দিন।")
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
                        "Read all these PDF pages carefully in order and extract ALL body text in clean, accurate Unicode Bengali (or English if English). "
                        "Repair any broken OCR/font characters, ignore watermarks, page numbers, and repeated headers/footers. "
                        "Keep chapter/topic headings clearly on their own separate lines. "
                        "Format paragraphs naturally with proper দাঁড়ি (।), কমা (,), and punctuation so it is ready to be read aloud as an audiobook. "
                        "Return ONLY the extracted text."
                    )
                }
            ]
        }],
        "generationConfig": {"temperature": 0.1, "maxOutputTokens": 8192}
    }

    last_err = ""
    for attempt, wait_sec in enumerate([3, 6, 10]):
        try:
            req = urllib.request.Request(
                endpoint,
                data=json.dumps(payload).encode("utf-8"),
                headers={"Content-Type": "application/json"},
                method="POST"
            )
            with urllib.request.urlopen(req, timeout=110) as resp:
                result = json.loads(resp.read().decode("utf-8"))
            parts = result.get("candidates", [{}])[0].get("content", {}).get("parts", [])
            extracted_text = "\n".join(p.get("text", "") for p in parts if p.get("text")).strip()
            return {
                "text": extracted_text,
                "total_pages": total_pages,
                "processed_from": s_idx + 1,
                "processed_to": e_idx
            }
        except urllib.error.HTTPError as e:
            err_body = e.read().decode("utf-8", errors="replace")
            last_err = f"HTTP {e.code}: {err_body[:350]}"
            if e.code in (429, 500, 502, 503, 504):
                time.sleep(wait_sec)
                continue
            break
        except Exception as e:
            last_err = str(e)
            time.sleep(wait_sec)
            continue

    raise HTTPException(status_code=500, detail=f"Gemini OCR Error: {last_err}")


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
        "full_play_url": f"/api/audio/{job_id}/{full_filename}",
        "full_filename": full_filename,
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


if __name__ == "__main__":
    import uvicorn
    port = int(os.environ.get("PORT", 8000))
    print(f"\n✅ অ্যাপটি চালু হচ্ছে! ব্রাউজারে ওপেন করুন: http://localhost:{port}\n")
    uvicorn.run(app, host="0.0.0.0", port=port)