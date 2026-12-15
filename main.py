import io
import base64
import urllib.request
import urllib.error
import asyncio
import os
import json
import re
import math
import zipfile
from pathlib import Path
import pymupdf
from PIL import Image, ImageOps
from docx import Document
from pptx import Presentation
from dotenv import load_dotenv
from fastapi import FastAPI, File, Form, UploadFile, HTTPException
from pydantic import BaseModel
from fastapi.middleware.cors import CORSMiddleware
from google import genai
from google.genai import types

load_dotenv()

app = FastAPI(title="Dang Ly Quiz Generator API")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

MAX_FILES = 50
MODEL_CANDIDATES = [
    "gemini-3.5-pro",
    "gemini-3-pro-preview",
    "gemini-2.5-pro",
    "gemini-2.5-flash",
    "gemini-3-flash-preview",
    "gemini-3.5-flash",
    "gemini-3.5-flash-lite",
    "gemini-2.5-flash-lite",
]
PRO_FIRST_CANDIDATES = [
    "gemini-3.5-pro",
    "gemini-3-pro-preview",
    "gemini-2.5-pro",
    "gemini-3.5-flash",
    "gemini-3-flash-preview",
    "gemini-2.5-flash",
    "gemini-3.5-flash-lite",
    "gemini-2.5-flash-lite",
]
BASE_DIR = Path(__file__).resolve().parent
LIBRARY_DIR = BASE_DIR / "library"

SUBJECTS = [
    {
        "id": "thanh-toan-quoc-te",
        "name": "Thanh toán quốc tế",
        "description": "Hối phiếu, Séc, L/C, UCP 600, ISBP, nhờ thu, chuyển tiền",
        "folder": "thanh-toan-quoc-te",
    },
    {
        "id": "giao-nhan-van-tai-quoc-te",
        "name": "Giao nhận vận tải quốc tế",
        "description": "Incoterms, vận đơn (B/L, AWB), container, giao nhận, bảo hiểm",
        "folder": "giao-nhan-van-tai-quoc-te",
    },
    {
        "id": "kinh-doanh-quoc-te",
        "name": "Kinh doanh quốc tế",
        "description": "Thương mại quốc tế, FDI, chiến lược toàn cầu, tỷ giá, văn hóa",
        "folder": "kinh-doanh-quoc-te",
    },
    {
        "id": "khac",
        "name": "Môn học khác",
        "description": "Tự tải tài liệu hoặc dán văn bản cho bất kỳ môn học nào",
        "folder": "",
    },
]

SUBJECT_MAP = {s["id"]: s for s in SUBJECTS}
SUPPORTED_EXTS = {".pdf", ".docx", ".pptx", ".txt", ".md", ".jpg", ".jpeg", ".png", ".webp"}

QUIZ_SCHEMA = {
    "type": "OBJECT",
    "properties": {
        "questions": {
            "type": "ARRAY",
            "items": {
                "type": "OBJECT",
                "properties": {
                    "topic": {"type": "STRING"},
                    "difficulty": {"type": "STRING", "enum": ["easy", "medium", "hard"]},
                    "q": {"type": "STRING"},
                    "opts": {
                        "type": "ARRAY",
                        "items": {"type": "STRING"},
                    },
                    "ans": {"type": "INTEGER"},
                    "exp": {"type": "STRING"},
                },
                "required": ["topic", "difficulty", "q", "opts", "ans", "exp"],
            },
        }
    },
    "required": ["questions"],
}

SYSTEM_PROMPT = """
Bạn là giảng viên đại học chuyên ra đề thi trắc nghiệm cuối kỳ dựa trên tài liệu (văn bản, Word, PDF hoặc hình ảnh) được cung cấp.
Quy tắc bắt buộc (TUYỆT ĐỐI TUÂN THỦ):
1. ĐỘ CHÍNH XÁC TUYỆT ĐỐI & TRỌNG TÂM UCP 600: Chỉ ra câu hỏi dựa trên thông tin CÓ THẬT trong tài liệu nguồn. Chủ yếu sử dụng quy tắc UCP 600 làm căn cứ trọng tâm; các luật khác (như ULB 1930, ULC 1931, Luật CCCCN 2005, ISBP...) rất ít khi nhắc đến và chỉ dùng khi tài liệu đề cập trực tiếp. Nếu tài liệu là slide gợi mở (chỉ có câu hỏi thảo luận), phải dùng kiến thức chuyên môn chuẩn xác 100%, TUYỆT ĐỐI KHÔNG BỊA ĐẶT số liệu, mốc ngày, điều khoản hay quy tắc sai.
2. GHI RÕ NGUỒN / CĂN CỨ TRONG ĐÁP ÁN (exp): Mọi câu hỏi bắt buộc kết thúc phần giải thích (exp) bằng nguồn trích xuất hoặc căn cứ cụ thể theo đúng 1 trong 2 mẫu sau:
   - Nếu trích từ file tài liệu: "(Nguồn: <tên file trong thẻ [Nguồn file: ...]> — trang/mục/điều khoản ...)"
   - Nếu mở rộng từ kiến thức chuẩn hoặc slide gợi mở: "(Căn cứ: UCP 600 — Điều ... / Kiến thức chuyên môn chuẩn)"
3. DUY NHẤT 1 ĐÁP ÁN ĐÚNG: Mỗi câu phải có đúng 4 phương án (opts) với độ dài tương đương nhau. Chỉ có DUY NHẤT 1 phương án đúng hoàn toàn; 3 phương án nhiễu phải sai rõ ràng, không gây tranh cãi hoặc có 2 đáp án cùng đúng.
4. KIỂM TRA CHÉO CHỈ SỐ ans: Quy ước ans là chỉ số 0-based (0 = A, 1 = B, 2 = C, 3 = D). Trước khi xuất JSON, bắt buộc đối chiếu để opts[ans] khớp 100% với đáp án đúng và phần exp. Không ghi tiền tố "A. ", "B. ", "C. ", "D. " vào đầu nội dung opts.
5. Phân bổ độ khó: 30% Nhận biết (easy), 40% Thông hiểu (medium), 30% Vận dụng/Gài bẫy so sánh (hard). Không hỏi các câu mơ hồ kiểu "Theo trang slide..." hay "Nội dung nào không có trong tài liệu".
""".strip()

IMAGE_MIME_MAP = {
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".png": "image/png",
    ".webp": "image/webp",
}



def extract_zip_safe(zip_path: Path, dest_dir: Path):
    if not zip_path.exists():
        return
    with zipfile.ZipFile(zip_path, "r") as zf:
        for member in zf.infolist():
            if member.is_dir():
                continue
            rel = Path(member.filename)
            if "__MACOSX" in rel.parts or rel.name.startswith("."):
                continue
            # Prevent path traversal
            clean_parts = [p for p in rel.parts if p not in ("", ".", "..")]
            if not clean_parts:
                continue
            target = dest_dir.joinpath(*clean_parts)
            target.parent.mkdir(parents=True, exist_ok=True)
            with zf.open(member, "r") as src, open(target, "wb") as dst:
                dst.write(src.read())


_library_synced = False


def sync_library_zips():
    global _library_synced
    if _library_synced:
        return
    _library_synced = True
    root_zip = BASE_DIR / "library.zip"
    if root_zip.exists():
        # Check whether zip already starts with "library/"
        with zipfile.ZipFile(root_zip, "r") as zf:
            names = [n for n in zf.namelist() if not n.startswith("__MACOSX")]
        has_library_prefix = any(n.startswith("library/") or n.startswith("library\\") for n in names)
        extract_zip_safe(root_zip, BASE_DIR if has_library_prefix else LIBRARY_DIR)

    if LIBRARY_DIR.exists():
        for subj in SUBJECTS:
            folder = subj.get("folder")
            if not folder:
                continue
            subj_dir = LIBRARY_DIR / folder
            if subj_dir.exists():
                for zpath in sorted(subj_dir.glob("*.zip")):
                    extract_zip_safe(zpath, subj_dir)


def get_subject_library_files(folder_name: str) -> list[Path]:
    if not folder_name:
        return []
    folder_path = LIBRARY_DIR / folder_name
    if not folder_path.exists() or not folder_path.is_dir():
        return []
    files = [
        p
        for p in sorted(folder_path.iterdir())
        if p.is_file() and p.suffix.lower() in SUPPORTED_EXTS and not p.name.startswith(".")
    ]
    return files[:MAX_FILES]


def split_text_chunks(text: str, chunk_size: int = 35000) -> list[str]:
    clean = text.strip()
    if not clean:
        return []
    return [clean[i : i + chunk_size] for i in range(0, len(clean), chunk_size) if clean[i : i + chunk_size].strip()]


def extract_pdf_chunks(pdf_bytes: bytes, pages_per_chunk: int = 80) -> list[str]:
    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    total_pages = len(doc)
    if total_pages == 0:
        return []

    chunks = []
    for start in range(0, total_pages, pages_per_chunk):
        end = min(start + pages_per_chunk, total_pages)
        text_parts = []
        for page_num in range(start, end):
            page_text = doc[page_num].get_text("text").strip()
            if page_text:
                text_parts.append(f"[Trang {page_num + 1}]\n{page_text}")
        combined = "\n\n".join(text_parts)
        if combined:
            chunks.append(combined)
    return chunks


def extract_docx_chunks(docx_bytes: bytes) -> list[str]:
    doc = Document(io.BytesIO(docx_bytes))
    parts = []
    for p in doc.paragraphs:
        t = p.text.strip()
        if t:
            parts.append(t)
    for table in doc.tables:
        for row in table.rows:
            row_vals = [cell.text.strip() for cell in row.cells if cell.text.strip()]
            if row_vals:
                parts.append(" | ".join(row_vals))
    return split_text_chunks("\n".join(parts))



def extract_pptx_chunks(pptx_bytes: bytes) -> list[str]:
    prs = Presentation(io.BytesIO(pptx_bytes))
    slide_parts = []
    for idx, slide in enumerate(prs.slides, start=1):
        lines = []
        for shape in slide.shapes:
            if shape.has_text_frame:
                for p in shape.text_frame.paragraphs:
                    t = p.text.strip()
                    if t:
                        lines.append(t)
            if shape.has_table:
                for row in shape.table.rows:
                    row_vals = [cell.text.strip() for cell in row.cells if cell.text.strip()]
                    if row_vals:
                        lines.append(" | ".join(row_vals))
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes = slide.notes_slide.notes_text_frame.text.strip()
            if notes:
                lines.append(f"[Ghi chú]: {notes}")
        if lines:
            slide_parts.append(f"[Slide {idx}]\n" + "\n".join(lines))
    return split_text_chunks("\n\n".join(slide_parts))



def normalize_image_to_jpeg(raw_bytes: bytes, max_dim: int = 2048) -> bytes | None:
    try:
        with Image.open(io.BytesIO(raw_bytes)) as img:
            img = ImageOps.exif_transpose(img)
            if img.mode != "RGB":
                img = img.convert("RGB")
            img.thumbnail((max_dim, max_dim), Image.Resampling.LANCZOS)
            out = io.BytesIO()
            img.save(out, format="JPEG", quality=85, optimize=True)
            return out.getvalue()
    except Exception:
        return None


def render_scanned_pdf_to_jpegs(pdf_bytes: bytes, max_pages: int = 20, dpi: int = 150) -> list[bytes]:
    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    images: list[bytes] = []
    for page_num in range(min(len(doc), max_pages)):
        pix = doc[page_num].get_pixmap(dpi=dpi, alpha=False)
        jpeg_bytes = normalize_image_to_jpeg(pix.tobytes("png"))
        if jpeg_bytes:
            images.append(jpeg_bytes)
    return images


def process_file_bytes(
    filename: str,
    raw_bytes: bytes,
    content_type: str | None,
    text_chunks: list[str],
    media_items: list[tuple[types.Part, int]],
):
    if not raw_bytes:
        return
    fname = (filename or "").lower()
    if fname.endswith(".pdf"):
        extracted = extract_pdf_chunks(raw_bytes, pages_per_chunk=80)
        if extracted:
            text_chunks.extend([f"[Nguồn file: {filename}]\n{c}" for c in extracted])
        else:
            scanned_jpegs = render_scanned_pdf_to_jpegs(raw_bytes, max_pages=20, dpi=150)
            if not scanned_jpegs:
                raise HTTPException(status_code=400, detail=f"Không thể đọc nội dung từ file PDF '{filename}'.")
            for jb in scanned_jpegs:
                media_items.append((types.Part.from_bytes(data=jb, mime_type="image/jpeg"), len(jb)))
    elif fname.endswith(".docx"):
        extracted = extract_docx_chunks(raw_bytes)
        if not extracted:
            raise HTTPException(status_code=400, detail=f"File Word '{filename}' không có nội dung chữ.")
        text_chunks.extend([f"[Nguồn file: {filename}]\n{c}" for c in extracted])
    elif fname.endswith(".pptx"):
        extracted = extract_pptx_chunks(raw_bytes)
        if not extracted:
            raise HTTPException(status_code=400, detail=f"File PowerPoint '{filename}' không có nội dung chữ.")
        text_chunks.extend([f"[Nguồn file: {filename}]\n{c}" for c in extracted])
    elif fname.endswith(".ppt"):
        raise HTTPException(
            status_code=400,
            detail=f"File '{filename}' là định dạng .ppt cũ chưa hỗ trợ trực tiếp. Vui lòng mở bằng PowerPoint và chọn Save As -> .pptx hoặc .pdf.",
        )
    elif fname.endswith(".txt") or fname.endswith(".md"):
        decoded = raw_bytes.decode("utf-8", errors="ignore")
        text_chunks.extend([f"[Nguồn file: {filename}]\n{c}" for c in split_text_chunks(decoded)])
    else:
        ext = os.path.splitext(fname)[1]
        mime = IMAGE_MIME_MAP.get(ext) or content_type
        if mime and mime.startswith("image/"):
            clean_jpeg = normalize_image_to_jpeg(raw_bytes)
            if not clean_jpeg:
                raise HTTPException(
                    status_code=400,
                    detail=f"Ảnh '{filename}' bị lỗi định dạng hoặc không đọc được. Vui lòng thử lưu lại dưới dạng JPG/PNG chuẩn.",
                )
            media_items.append((types.Part.from_bytes(data=clean_jpeg, mime_type="image/jpeg"), len(clean_jpeg)))
        else:
            raise HTTPException(
                status_code=400,
                detail=f"Định dạng file '{filename}' chưa hỗ trợ. Chỉ nhận PDF, DOCX, PPTX, TXT, MD hoặc ảnh (JPG, PNG, WEBP).",
            )



def merge_text_chunks(chunks: list[str], max_chars: int = 100000) -> list[str]:
    merged: list[str] = []
    buf: list[str] = []
    buf_len = 0
    for c in chunks:
        c = c.strip()
        if not c:
            continue
        if buf and buf_len + len(c) + 2 > max_chars:
            merged.append("\n\n".join(buf))
            buf = [c]
            buf_len = len(c)
        else:
            buf.append(c)
            buf_len += len(c) + 2
    if buf:
        merged.append("\n\n".join(buf))
    return merged


def batch_media_items(
    items: list[tuple[types.Part, int]],
    max_items: int = 8,
    max_bytes: int = 12 * 1024 * 1024,
) -> list[list[types.Part]]:
    batches: list[list[types.Part]] = []
    current_batch: list[types.Part] = []
    current_bytes = 0

    for part, size in items:
        if current_batch and (len(current_batch) >= max_items or current_bytes + size > max_bytes):
            batches.append(current_batch)
            current_batch = []
            current_bytes = 0
        current_batch.append(part)
        current_bytes += size

    if current_batch:
        batches.append(current_batch)
    return batches


@app.get("/")
def health_check():
    return {"status": "ok", "service": "Dang Ly Quiz API", "max_files": MAX_FILES}



@app.get("/api/models")
def list_available_models(user_api_key: str = ""):
    api_key = user_api_key.strip() or os.getenv("GEMINI_API_KEY", "").strip()
    if not api_key:
        raise HTTPException(status_code=400, detail="Chưa có API Key để kiểm tra danh sách model.")
    try:
        client = genai.Client(api_key=api_key)
        models = []
        for m in client.models.list():
            name = getattr(m, "name", "") or ""
            short_name = name.replace("models/", "")
            actions = getattr(m, "supported_actions", None) or getattr(m, "supported_generation_methods", None) or []
            actions_str = " ".join(str(a) for a in actions)
            if short_name and ("gemini" in short_name.lower() or "gemma" in short_name.lower()):
                if not actions or "generateContent" in actions_str:
                    display = getattr(m, "display_name", "") or short_name
                    models.append({"id": short_name, "name": display})
        return {"models": models}
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Không lấy được danh sách model: {str(e)}")


@app.get("/api/subjects")
def list_subjects():
    sync_library_zips()
    result = []
    for subj in SUBJECTS:
        lib_files = get_subject_library_files(subj["folder"])
        result.append(
            {
                "id": subj["id"],
                "name": subj["name"],
                "description": subj["description"],
                "folder": subj["folder"],
                "file_count": len(lib_files),
                "files": [p.name for p in lib_files],
                "has_library": bool(subj["folder"]),
            }
        )
    return {"subjects": result}



SAFETY_SETTINGS = [
    types.SafetySetting(category="HARM_CATEGORY_HATE_SPEECH", threshold="BLOCK_ONLY_HIGH"),
    types.SafetySetting(category="HARM_CATEGORY_HARASSMENT", threshold="BLOCK_ONLY_HIGH"),
    types.SafetySetting(category="HARM_CATEGORY_SEXUALLY_EXPLICIT", threshold="BLOCK_ONLY_HIGH"),
    types.SafetySetting(category="HARM_CATEGORY_DANGEROUS_CONTENT", threshold="BLOCK_ONLY_HIGH"),
]




def format_key_label(key: str, idx: int, provider: str, is_user_key: bool = False) -> str:
    tail = key[-4:] if len(key) >= 4 else key
    if is_user_key:
        return f"{provider} Key riêng (...{tail})"
    return f"{provider} Key #{idx + 1} (...{tail})"


def collect_gemini_keys(user_api_key: str = "") -> list[str]:
    keys: list[str] = []
    if user_api_key and user_api_key.strip():
        for k in user_api_key.replace("\n", ",").split(","):
            k = k.strip()
            if k and k not in keys:
                keys.append(k)
        return keys

    env_names = ["GEMINI_API_KEY", "GEMINI_API_KEY_2", "GEMINI_API_KEY_3", "GEMINI_API_KEY_4", "GEMINI_API_KEY_5"]
    for name in env_names:
        raw = os.getenv(name, "").strip()
        if not raw:
            continue
        for k in raw.replace("\n", ",").split(","):
            k = k.strip()
            if k and k not in keys:
                keys.append(k)
    return keys


def collect_openai_keys(user_openai_key: str = "") -> list[str]:
    keys: list[str] = []
    if user_openai_key and user_openai_key.strip():
        for k in user_openai_key.replace("\n", ",").split(","):
            k = k.strip()
            if k and k not in keys:
                keys.append(k)
        return keys

    for name in ["OPENAI_API_KEY", "OPENAI_API_KEY_2", "OPENAI_API_KEY_3"]:
        raw = os.getenv(name, "").strip()
        if not raw:
            continue
        for k in raw.replace("\n", ",").split(","):
            k = k.strip()
            if k and k not in keys:
                keys.append(k)
    return keys


def collect_groq_keys() -> list[str]:
    keys: list[str] = []
    for name in ["GROQ_API_KEY", "GROQ_API_KEY_2", "GROQ_API_KEY_3"]:
        raw = os.getenv(name, "").strip()
        if not raw:
            continue
        for k in raw.replace("\n", ",").split(","):
            k = k.strip()
            if k and k not in keys:
                keys.append(k)
    return keys


async def call_openai_quiz(
    openai_keys: list[str],
    contents,
    is_media: bool = False,
    base_url_override: str = "",
    model_override: str = "",
    provider_name: str = "ChatGPT",
) -> tuple[str, str]:
    base_url = (base_url_override or os.getenv("OPENAI_BASE_URL", "https://api.openai.com/v1")).strip().rstrip("/")
    model_id = (model_override or os.getenv("OPENAI_MODEL", "gpt-4o-mini")).strip() or "gpt-4o-mini"
    if not base_url_override and any(k.startswith("gsk_") for k in openai_keys) and base_url == "https://api.openai.com/v1":
        base_url = "https://api.groq.com/openai/v1"
        model_id = os.getenv("GROQ_MODEL", "openai/gpt-oss-120b").strip() or "openai/gpt-oss-120b"
        provider_name = "Groq"

    if not is_media:
        user_content = str(contents)
        if "api.groq.com" in base_url and len(user_content) > 12000:
            user_content = user_content[:12000] + "\n\n[Đã rút gọn phần cuối tài liệu để phù hợp giới hạn token/phút của Groq.]"
    else:
        content_parts = []
        for item in contents:
            if isinstance(item, str):
                content_parts.append({"type": "text", "text": item})
            else:
                inline = getattr(item, "inline_data", None)
                if inline and getattr(inline, "data", None):
                    mime = getattr(inline, "mime_type", None) or "image/jpeg"
                    b64 = base64.b64encode(inline.data).decode("ascii")
                    content_parts.append({
                        "type": "image_url",
                        "image_url": {"url": f"data:{mime};base64,{b64}"},
                    })
        user_content = content_parts

    json_instruction = (
        '\n\nTrả về JSON hợp lệ theo đúng cấu trúc: '
        '{"questions": [{"topic": "...", "difficulty": "easy|medium|hard", "q": "...", "opts": ["...", "...", "...", "..."], "ans": 0, "exp": "..."}]}.'
    )
    if isinstance(user_content, str):
        user_content = user_content + json_instruction
    else:
        user_content.append({"type": "text", "text": json_instruction})

    def _post_json(url: str, key: str, payload_dict: dict, timeout_sec: float = 90.0) -> dict:
        req_obj = urllib.request.Request(
            url,
            data=json.dumps(payload_dict).encode("utf-8"),
            headers={
                "Authorization": f"Bearer {key}",
                "Content-Type": "application/json",
                "User-Agent": "Mozilla/5.0 (compatible; DangLyQuizBackend/1.0)",
            },
            method="POST",
        )
        with urllib.request.urlopen(req_obj, timeout=timeout_sec) as r:
            return json.loads(r.read().decode("utf-8"))

    last_err = None
    for key in openai_keys:
        try:
            payload_body = {
                "model": model_id,
                "messages": [
                    {"role": "system", "content": SYSTEM_PROMPT},
                    {"role": "user", "content": user_content},
                ],
                "response_format": {"type": "json_object"},
                "temperature": 0.3,
            }
            try:
                data = await asyncio.to_thread(_post_json, f"{base_url}/chat/completions", key, payload_body, 90.0)
            except urllib.error.HTTPError as he_rf:
                if he_rf.code == 400:
                    payload_body.pop("response_format", None)
                    data = await asyncio.to_thread(_post_json, f"{base_url}/chat/completions", key, payload_body, 90.0)
                else:
                    raise
            text_out = data["choices"][0]["message"]["content"]
            return text_out, f"{model_id} ({provider_name})"
        except urllib.error.HTTPError as he:
            err_body = he.read().decode("utf-8", errors="ignore")[:300]
            last_err = RuntimeError(f"OpenAI HTTP {he.code}: {err_body}")
            continue
        except Exception as e:
            last_err = e
            continue
    raise last_err or RuntimeError("Không gọi được OpenAI/ChatGPT.")


async def call_openai_text(
    openai_keys: list[str],
    prompt: str,
    temperature: float = 0.4,
    base_url_override: str = "",
    model_override: str = "",
) -> str:
    base_url = (base_url_override or os.getenv("OPENAI_BASE_URL", "https://api.openai.com/v1")).strip().rstrip("/")
    model_id = (model_override or os.getenv("OPENAI_MODEL", "gpt-4o-mini")).strip() or "gpt-4o-mini"
    if not base_url_override and any(k.startswith("gsk_") for k in openai_keys) and base_url == "https://api.openai.com/v1":
        base_url = "https://api.groq.com/openai/v1"
        model_id = os.getenv("GROQ_MODEL", "openai/gpt-oss-120b").strip() or "openai/gpt-oss-120b"
    def _post_text(url: str, key: str, payload_dict: dict) -> dict:
        req_obj = urllib.request.Request(
            url,
            data=json.dumps(payload_dict).encode("utf-8"),
            headers={
                "Authorization": f"Bearer {key}",
                "Content-Type": "application/json",
                "User-Agent": "Mozilla/5.0 (compatible; DangLyQuizBackend/1.0)",
            },
            method="POST",
        )
        with urllib.request.urlopen(req_obj, timeout=60.0) as r:
            return json.loads(r.read().decode("utf-8"))

    last_err = None
    for key in openai_keys:
        try:
            data = await asyncio.to_thread(
                _post_text,
                f"{base_url}/chat/completions",
                key,
                {
                    "model": model_id,
                    "messages": [{"role": "user", "content": prompt}],
                    "temperature": temperature,
                },
            )
            return (data["choices"][0]["message"]["content"] or "").strip()
        except urllib.error.HTTPError as he:
            err_body = he.read().decode("utf-8", errors="ignore")[:200]
            last_err = RuntimeError(f"OpenAI HTTP {he.code}: {err_body}")
            continue
        except Exception as e:
            last_err = e
            continue
    if last_err:
        raise last_err
    return ""


async def call_groq_quiz(groq_keys: list[str], contents) -> tuple[str, str]:
    groq_model = os.getenv("GROQ_MODEL", "openai/gpt-oss-120b").strip() or "openai/gpt-oss-120b"
    candidates = [groq_model]
    for fallback_m in ("openai/gpt-oss-120b", "qwen/qwen3.8-27b", "openai/gpt-oss-20b"):
        if fallback_m not in candidates:
            candidates.append(fallback_m)
    last_err = None
    for m in candidates:
        try:
            return await call_openai_quiz(
                groq_keys,
                contents,
                is_media=False,
                base_url_override="https://api.groq.com/openai/v1",
                model_override=m,
                provider_name="Groq",
            )
        except Exception as e:
            last_err = e
            continue
    raise last_err or RuntimeError("Không gọi được Groq API.")


async def call_groq_text(groq_keys: list[str], prompt: str, temperature: float = 0.4) -> str:
    groq_model = os.getenv("GROQ_MODEL", "openai/gpt-oss-120b").strip() or "openai/gpt-oss-120b"
    candidates = [groq_model]
    for fallback_m in ("openai/gpt-oss-120b", "qwen/qwen3.8-27b", "openai/gpt-oss-20b"):
        if fallback_m not in candidates:
            candidates.append(fallback_m)
    last_err = None
    for m in candidates:
        try:
            txt = await call_openai_text(
                groq_keys,
                prompt,
                temperature=temperature,
                base_url_override="https://api.groq.com/openai/v1",
                model_override=m,
            )
            if txt:
                return txt
        except Exception as e:
            last_err = e
            continue
    if last_err:
        raise last_err
    return ""


def build_model_order(model_choice: str) -> list[str]:
    choice = (model_choice or "auto").strip()
    if not choice or choice == "auto":
        return list(MODEL_CANDIDATES)
    if choice == "auto-pro":
        return list(PRO_FIRST_CANDIDATES)
    ordered = [choice]
    for m in MODEL_CANDIDATES:
        if m != choice:
            ordered.append(m)
    return ordered


async def call_gemini_with_retry(
    client,
    contents,
    model_choice: str = "auto",
    max_retries_per_model: int = 2,
):
    models_to_try = build_model_order(model_choice)
    last_err = None
    for model_name in models_to_try:
        for attempt in range(max_retries_per_model):
            try:
                res = client.models.generate_content(
                    model=model_name,
                    contents=contents,
                    config=types.GenerateContentConfig(
                        system_instruction=SYSTEM_PROMPT,
                        response_mime_type="application/json",
                        response_schema=QUIZ_SCHEMA,
                        temperature=0.3,
                        max_output_tokens=8192,
                        safety_settings=SAFETY_SETTINGS,
                    ),
                )
                return res, model_name
            except Exception as e:
                last_err = e
                err_str = str(e)
                is_retryable_overload = "503" in err_str or "UNAVAILABLE" in err_str
                is_switchable = (
                    "404" in err_str
                    or "NOT_FOUND" in err_str
                    or "429" in err_str
                    or "RESOURCE_EXHAUSTED" in err_str
                    or is_retryable_overload
                )
                if is_retryable_overload and attempt < max_retries_per_model - 1:
                    await asyncio.sleep(1.5)
                    continue
                if is_switchable:
                    break
                raise
    raise last_err


def extract_response_info(response) -> tuple[str, str]:
    raw = (getattr(response, "text", None) or "").strip()
    finish_reason = ""
    candidates = getattr(response, "candidates", None) or []
    if candidates:
        c0 = candidates[0]
        finish_reason = str(getattr(c0, "finish_reason", "") or "")
        if not raw:
            content = getattr(c0, "content", None)
            parts = getattr(content, "parts", None) or []
            raw = "".join(getattr(p, "text", "") or "" for p in parts).strip()
    return raw, finish_reason


def parse_batch(raw_text: str) -> list[dict]:
    if not raw_text:
        return []
    cleaned = re.sub(r"<think>.*?</think>", "", raw_text, flags=re.DOTALL).strip()
    if cleaned.startswith("```"):
        cleaned = cleaned.split("\n", 1)[-1]
        if cleaned.endswith("```"):
            cleaned = cleaned.rsplit("```", 1)[0].strip()
    if not cleaned.startswith("{"):
        m_json = re.search(r"\{.*\}", cleaned, flags=re.DOTALL)
        if m_json:
            cleaned = m_json.group(0)
    data = json.loads(cleaned)
    letter_map = {"A": 0, "B": 1, "C": 2, "D": 3}
    out = []
    for item in data.get("questions", []):
        opts = item.get("opts") or []
        if len(opts) > 4:
            opts = opts[:4]
            item["opts"] = opts
        ans_raw = item.get("ans", -1)
        if isinstance(ans_raw, str):
            ans_up = ans_raw.strip().upper()
            ans_val = letter_map.get(ans_up, int(ans_up) if ans_up.isdigit() else -1)
        else:
            ans_val = int(ans_raw)
        if len(opts) == 4 and 0 <= ans_val <= 3 and item.get("q"):
            cleaned_opts = []
            for o in opts:
                s = str(o).strip()
                if len(s) > 2 and s[0] in ("A", "B", "C", "D") and s[1] in (".", ")", ":"):
                    s = s[2:].strip()
                cleaned_opts.append(s)
            if any(not o for o in cleaned_opts):
                continue
            item["q"] = str(item["q"]).strip()
            item["opts"] = cleaned_opts
            item["ans"] = ans_val
            item["exp"] = str(item.get("exp") or "").strip()
            out.append(item)
    return out



async def audit_questions_with_ai(
    questions: list[dict],
    subject_name: str,
    gemini_keys: list[str],
    openai_keys: list[str],
    model_choice: str = "auto",
    groq_keys: list[str] | None = None,
) -> list[dict]:
    if not questions:
        return questions
    audit_prompt = (
        f"Bạn là Hội đồng phản biện đề thi môn {subject_name}.\n"
        "Hãy kiểm tra thật kỹ từng câu hỏi trắc nghiệm trong JSON dưới đây và SỬA LẠI NGAY nếu phát hiện bất kỳ lỗi nào sau:\n"
        "1. SAI KIẾN THỨC CHUYÊN MÔN (ưu tiên kiểm tra theo UCP 600 là chính, hạn chế nhắc các luật phụ trừ khi câu hỏi đề cập trực tiếp; tuyệt đối không để sai số liệu/điều khoản).\n"
        "2. LỆCH CHỈ SỐ ĐÁP ÁN (ans): Kiểm tra xem opts[ans] (0=A, 1=B, 2=C, 3=D) có khớp 100% với đáp án đúng được giải thích trong exp hay không. Nếu lệch, PHẢI sửa lại ans cho đúng.\n"
        "3. THIẾU NGUỒN / CĂN CỨ: Đảm bảo cuối exp có ghi rõ nguồn trích từ file nào hoặc căn cứ từ điều khoản/kiến thức nào.\n"
        "4. CÓ NHIỀU HƠN 1 ĐÁP ÁN ĐÚNG hoặc KHÔNG CÓ ĐÁP ÁN ĐÚNG: Sửa lại phương án nhiễu cho rõ ràng để chỉ có duy nhất 1 đáp án đúng.\n"
        "Trả về ĐÚNG JSON theo schema {\"questions\": [...]} giữ nguyên các câu đã đúng và cập nhật các câu đã sửa.\n\n"
        f"DANH SÁCH CÂU HỎI CẦN KIỂM ĐỊNH:\n{json.dumps({'questions': questions}, ensure_ascii=False)}"
    )

    for gk in gemini_keys:
        try:
            g_client = genai.Client(api_key=gk)
            res, _ = await call_gemini_with_retry(g_client, audit_prompt, model_choice=model_choice)
            raw_txt, _ = extract_response_info(res)
            audited = parse_batch(raw_txt)
            if audited and len(audited) >= max(1, int(len(questions) * 0.6)):
                return audited
        except Exception:
            continue

    if groq_keys:
        try:
            gq_txt, _ = await call_groq_quiz(groq_keys, audit_prompt)
            audited = parse_batch(gq_txt)
            if audited and len(audited) >= max(1, int(len(questions) * 0.6)):
                return audited
        except Exception:
            pass

    if openai_keys:
        try:
            oa_txt, _ = await call_openai_quiz(openai_keys, audit_prompt, is_media=False)
            audited = parse_batch(oa_txt)
            if audited and len(audited) >= max(1, int(len(questions) * 0.6)):
                return audited
        except Exception:
            pass

    return questions


@app.post("/api/generate-quiz")
async def generate_quiz(
    files: list[UploadFile] = File(default=[]),
    pasted_text: str = Form(""),
    user_api_key: str = Form(""),
    user_openai_key: str = Form(""),
    subject_id: str = Form(""),
    source_mode: str = Form("upload"),
    selected_library_files: str = Form(""),
    num_questions: int = Form(20),
    difficulty_mode: str = Form("mixed"),
    model_name: str = Form("auto"),
    custom_instruction: str = Form(""),
):
    gemini_keys = collect_gemini_keys(user_api_key)
    groq_keys = collect_groq_keys()
    openai_keys = collect_openai_keys(user_openai_key)
    if not gemini_keys and not groq_keys and not openai_keys:
        raise HTTPException(
            status_code=500,
            detail="Server chưa có GEMINI_API_KEY, GROQ_API_KEY hoặc OPENAI_API_KEY trong mục Environment.",
        )

    if len(files) > MAX_FILES:
        raise HTTPException(
            status_code=400,
            detail=f"Chỉ cho phép tải lên tối đa {MAX_FILES} file cùng lúc (bạn đang gửi {len(files)} file).",
        )

    subj_info = SUBJECT_MAP.get(subject_id)
    subject_name = subj_info["name"] if subj_info else "Tổng hợp"
    subject_context = f"Môn học: {subject_name}. " if subj_info else ""

    text_chunks: list[str] = []
    media_items: list[tuple[types.Part, int]] = []

    try:
        if source_mode in ("library", "both"):
            sync_library_zips()
            if not subj_info or not subj_info["folder"]:
                if source_mode == "library":
                    raise HTTPException(status_code=400, detail="Môn học này không có thư viện tài liệu sẵn. Vui lòng tự tải tài liệu lên.")
            else:
                lib_paths = get_subject_library_files(subj_info["folder"])
                if not lib_paths and source_mode == "library":
                    raise HTTPException(
                        status_code=400,
                        detail=f"Môn '{subject_name}' chưa có tài liệu sẵn trên server. Hãy chuyển sang 'Tự tải tài liệu lên' hoặc thêm file vào thư mục library/{subj_info['folder']} trên GitHub.",
                    )
                if selected_library_files.strip():
                    try:
                        parsed_sel = json.loads(selected_library_files)
                        if isinstance(parsed_sel, list):
                            chosen_names = {str(x) for x in parsed_sel}
                        else:
                            chosen_names = {s.strip() for s in selected_library_files.split(",") if s.strip()}
                    except Exception:
                        chosen_names = {s.strip() for s in selected_library_files.split(",") if s.strip()}
                    lib_paths = [p for p in lib_paths if p.name in chosen_names]
                    if not lib_paths and source_mode == "library":
                        raise HTTPException(
                            status_code=400,
                            detail="Vui lòng tích chọn ít nhất 1 file trong danh sách tài liệu có sẵn.",
                        )
                for p in lib_paths:
                    process_file_bytes(p.name, p.read_bytes(), None, text_chunks, media_items)

        if source_mode in ("upload", "both"):
            if pasted_text.strip():
                text_chunks.extend(split_text_chunks(pasted_text))
            for f in files:
                raw_bytes = await f.read()
                process_file_bytes(f.filename or "", raw_bytes, f.content_type, text_chunks, media_items)

        merged_text_chunks = merge_text_chunks(text_chunks, max_chars=35000)
        media_batches = batch_media_items(media_items, max_items=10, max_bytes=14 * 1024 * 1024)
        tasks: list[tuple[str, object]] = [("text", c) for c in merged_text_chunks] + [("media", b) for b in media_batches]

        if not tasks:
            raise HTTPException(
                status_code=400,
                detail="Vui lòng chọn môn có tài liệu sẵn, tải lên ít nhất 1 file (PDF, Word, TXT, Ảnh) hoặc dán văn bản.",
            )

        # Keep API calls per quiz <= 6 so Free Tier (15 requests/minute) is not exceeded
        max_calls = min(num_questions, 6)
        if len(tasks) > max_calls:
            sampled_indices = sorted({int(i * len(tasks) / max_calls) for i in range(max_calls)})
            tasks = [tasks[i] for i in sampled_indices]

        extra_req = custom_instruction.strip()
        extra_note = f"\nYÊU CẦU RIÊNG CỦA NGƯỜI DÙNG (ưu tiên thực hiện): {extra_req}" if extra_req else ""

        all_questions: list[dict] = []
        debug_reasons: list[str] = []
        used_models: list[str] = []
        used_keys: list[str] = []
        is_user_gemini = bool(user_api_key and user_api_key.strip())
        is_user_openai = bool(user_openai_key and user_openai_key.strip())
        per_task = max(1, math.ceil(num_questions / len(tasks)))

        for idx, (kind, payload) in enumerate(tasks):
            remaining = num_questions - len(all_questions)
            if remaining <= 0:
                break
            target_count = min(per_task, remaining)

            if kind == "text":
                contents = (
                    f"{subject_context}Hãy tạo đúng {target_count} câu hỏi trắc nghiệm từ phần tài liệu #{idx + 1} dưới đây. "
                    f"Chế độ độ khó ưu tiên: {difficulty_mode}.{extra_note}\n\n"
                    f'TÀI LIỆU NGUỒN:\n"""\n{payload}\n"""'
                )
            else:
                prompt = (
                    f"{subject_context}Hãy đọc kỹ toàn bộ nội dung trong các hình ảnh/tài liệu đính kèm (nhóm #{idx + 1}) "
                    f"và tạo đúng {target_count} câu hỏi trắc nghiệm. "
                    f"Chế độ độ khó ưu tiên: {difficulty_mode}.{extra_note}"
                )
                contents = [*payload, prompt]

            task_succeeded = False
            last_gemini_err = None

            for g_idx, g_key in enumerate(gemini_keys):
                g_client = genai.Client(api_key=g_key)
                g_label = format_key_label(g_key, g_idx, "Gemini", is_user_gemini)
                try:
                    response, used_m = await call_gemini_with_retry(g_client, contents, model_choice=model_name)
                    if used_m not in used_models:
                        used_models.append(used_m)
                    raw_txt, finish_reason = extract_response_info(response)
                    batch_qs = parse_batch(raw_txt)
                    if batch_qs:
                        if g_label not in used_keys:
                            used_keys.append(g_label)
                        all_questions.extend(batch_qs)
                        task_succeeded = True
                        break
                    debug_reasons.append(f"task#{idx + 1}: empty (finish={finish_reason or 'unknown'})")
                except Exception as batch_err:
                    last_gemini_err = batch_err
                    if kind == "media" and len(payload) > 1 and "Unable to process input image" in str(batch_err):
                        per_img = max(1, math.ceil(target_count / len(payload)))
                        for single_part in payload:
                            if len(all_questions) >= num_questions:
                                break
                            try:
                                single_prompt = (
                                    f"{subject_context}Hãy đọc kỹ nội dung trong hình ảnh đính kèm và tạo đúng "
                                    f"{min(per_img, num_questions - len(all_questions))} câu hỏi trắc nghiệm. "
                                    f"Chế độ độ khó ưu tiên: {difficulty_mode}."
                                )
                                res_single, used_s = await call_gemini_with_retry(g_client, [single_part, single_prompt], model_choice=model_name)
                                if used_s not in used_models:
                                    used_models.append(used_s)
                                s_txt, _ = extract_response_info(res_single)
                                s_qs = parse_batch(s_txt)
                                if s_qs:
                                    if g_label not in used_keys:
                                        used_keys.append(g_label)
                                    all_questions.extend(s_qs)
                                    task_succeeded = True
                            except Exception:
                                continue
                        if task_succeeded:
                            break
                    continue

            if not task_succeeded and groq_keys and kind != "media":
                try:
                    gq_txt, gq_model = await call_groq_quiz(groq_keys, contents)
                    gq_qs = parse_batch(gq_txt)
                    if gq_qs:
                        if gq_model not in used_models:
                            used_models.append(gq_model)
                        gq_label = format_key_label(groq_keys[0], 0, "Groq", False)
                        if gq_label not in used_keys:
                            used_keys.append(gq_label)
                        all_questions.extend(gq_qs)
                        task_succeeded = True
                except Exception as gq_err:
                    debug_reasons.append(f"groq_err: {str(gq_err)[:200]}")

            if not task_succeeded and openai_keys:
                try:
                    oa_txt, oa_model = await call_openai_quiz(openai_keys, contents, is_media=(kind == "media"))
                    oa_qs = parse_batch(oa_txt)
                    if oa_qs:
                        if oa_model not in used_models:
                            used_models.append(oa_model)
                        oa_label = format_key_label(openai_keys[0], 0, "OpenAI/ChatGPT", is_user_openai)
                        if oa_label not in used_keys:
                            used_keys.append(oa_label)
                        all_questions.extend(oa_qs)
                        task_succeeded = True
                except Exception as oa_err:
                    debug_reasons.append(f"openai_err: {str(oa_err)[:200]}")

            if not task_succeeded and last_gemini_err and not groq_keys and not openai_keys:
                raise last_gemini_err

        if not all_questions:
            reason_note = f" Chi tiết: {'; '.join(debug_reasons[:3])}" if debug_reasons else ""
            raise HTTPException(status_code=500, detail=f"AI không trả về câu hỏi hợp lệ từ tài liệu này.{reason_note}")

        seen_q = set()
        deduped = []
        for q in all_questions:
            key_q = q["q"].lower().strip()
            if key_q not in seen_q:
                seen_q.add(key_q)
                deduped.append(q)

        final_questions = deduped[:num_questions]
        final_questions = await audit_questions_with_ai(
            final_questions,
            subject_name,
            gemini_keys,
            openai_keys,
            model_choice=model_name,
            groq_keys=groq_keys,
        )

        for i, q in enumerate(final_questions[:num_questions], start=1):
            q["id"] = i
        all_questions = final_questions

        return {
            "total": len(all_questions[:num_questions]),
            "subject": subject_name,
            "model_used": ", ".join(used_models),
            "key_used": ", ".join(used_keys),
            "questions": all_questions[:num_questions],
        }
    except HTTPException:
        raise
    except Exception as e:
        err_msg = str(e)
        if "429" in err_msg or "RESOURCE_EXHAUSTED" in err_msg:
            raise HTTPException(
                status_code=429,
                detail="API Gemini miễn phí đang chạm giới hạn 15 lượt/phút. Bạn vui lòng đợi khoảng 1 phút rồi bấm Tạo đề lại nhé.",
            )
        if "503" in err_msg or "UNAVAILABLE" in err_msg:
            raise HTTPException(
                status_code=503,
                detail="Máy chủ AI của Google đang quá tải tạm thời (503). Bạn vui lòng đợi 10–15 giây rồi bấm Tạo đề lại nhé.",
            )
        raise HTTPException(
            status_code=500,
            detail=f"Lỗi xử lý trên server ({type(e).__name__}): {err_msg}",
        )



async def call_gemini_text_with_fallback(client, prompt: str, model_choice: str = "auto", max_output_tokens: int = 1500, temperature: float = 0.4) -> str:
    last_err = None
    for m_name in build_model_order(model_choice):
        for attempt in range(2):
            try:
                res = client.models.generate_content(
                    model=m_name,
                    contents=prompt,
                    config=types.GenerateContentConfig(
                        temperature=temperature,
                        max_output_tokens=max_output_tokens,
                        safety_settings=SAFETY_SETTINGS,
                    ),
                )
                txt, _ = extract_response_info(res)
                if txt:
                    return txt
                break
            except Exception as e:
                last_err = e
                err_str = str(e)
                if ("503" in err_str or "UNAVAILABLE" in err_str) and attempt == 0:
                    await asyncio.sleep(1.5)
                    continue
                if any(k in err_str for k in ("404", "NOT_FOUND", "429", "RESOURCE_EXHAUSTED", "503", "UNAVAILABLE")):
                    break
                raise
    if last_err:
        raise last_err
    return ""


class ExplainRequest(BaseModel):
    subject: str = ""
    question: str
    opts: list[str]
    correct_index: int
    user_index: int | None = None
    exp: str = ""
    user_followup: str = "Giải thích chi tiết tại sao đáp án đúng lại đúng và vì sao các đáp án còn lại sai."
    user_api_key: str = ""
    user_openai_key: str = ""


@app.post("/api/explain-question")
async def explain_question(req: ExplainRequest):

    letters = ["A", "B", "C", "D"]
    opts_text = "\n".join(f"{letters[i]}. {opt}" for i, opt in enumerate(req.opts[:4]))
    correct_letter = letters[req.correct_index] if 0 <= req.correct_index < 4 else "?"
    user_choice = (
        f"{letters[req.user_index]}. {req.opts[req.user_index]}"
        if req.user_index is not None and 0 <= req.user_index < len(req.opts)
        else "Chưa chọn"
    )

    prompt = (
        f"Bạn là giảng viên đại học đang giải đáp thắc mắc cho sinh viên.\n"
        f"Môn học: {req.subject or 'Tổng hợp'}\n"
        f"Câu hỏi: {req.question}\n"
        f"Các phương án:\n{opts_text}\n"
        f"Đáp án đúng: {correct_letter}\n"
        f"Sinh viên đã chọn: {user_choice}\n"
        f"Giải thích ngắn có sẵn: {req.exp}\n\n"
        f"Câu hỏi của sinh viên: {req.user_followup}\n\n"
        f"Hãy trả lời rõ ràng, ngắn gọn, dễ hiểu bằng tiếng Việt (dùng gạch đầu dòng nếu cần)."
    )

    g_keys = collect_gemini_keys(req.user_api_key)
    gq_keys = collect_groq_keys()
    oa_keys = collect_openai_keys(req.user_openai_key)
    if not g_keys and not gq_keys and not oa_keys:
        raise HTTPException(status_code=500, detail="Chưa có API Key trên server.")
    try:
        answer_text = ""
        for gk in g_keys:
            try:
                client = genai.Client(api_key=gk)
                answer_text = await call_gemini_text_with_fallback(client, prompt, model_choice="auto", max_output_tokens=1500, temperature=0.4)
                if answer_text:
                    break
            except Exception:
                continue
        if not answer_text and gq_keys:
            try:
                answer_text = await call_groq_text(gq_keys, prompt, temperature=0.4)
            except Exception:
                pass
        if not answer_text and oa_keys:
            answer_text = await call_openai_text(oa_keys, prompt, temperature=0.4)
        if not answer_text:
            raise HTTPException(status_code=500, detail="AI không trả về nội dung giải thích.")
        return {"answer": answer_text}
    except HTTPException:
        raise
    except Exception as e:
        err_msg = str(e)
        if "429" in err_msg or "RESOURCE_EXHAUSTED" in err_msg:
            raise HTTPException(status_code=429, detail="API Gemini miễn phí đang chạm giới hạn 15 lượt/phút. Đợi khoảng 1 phút rồi thử lại nhé.")
        if "503" in err_msg or "UNAVAILABLE" in err_msg:
            raise HTTPException(status_code=503, detail="Máy chủ AI Google đang quá tải tạm thời (503). Đợi 10–15 giây rồi thử lại nhé.")
        raise HTTPException(status_code=500, detail=f"Lỗi giải thích câu hỏi ({type(e).__name__}): {err_msg}")


class ChatMessage(BaseModel):
    role: str
    text: str


class ChatTutorRequest(BaseModel):
    subject: str = ""
    messages: list[ChatMessage]
    user_api_key: str = ""
    user_openai_key: str = ""


@app.post("/api/chat-tutor")
async def chat_tutor(req: ChatTutorRequest):

    history_lines = []
    for m in req.messages[-12:]:
        prefix = "Sinh viên" if m.role == "user" else "Trợ lý AI"
        history_lines.append(f"{prefix}: {m.text}")
    convo_text = "\n\n".join(history_lines)

    prompt = (
        f"Bạn là trợ lý học tập môn {req.subject or 'Tổng hợp'}. "
        f"Hãy trả lời ngắn gọn, rõ ràng, dễ hiểu bằng tiếng Việt dựa trên cuộc hội thoại sau:\n\n"
        f"{convo_text}\n\nTrợ lý AI:"
    )

    g_keys = collect_gemini_keys(req.user_api_key)
    gq_keys = collect_groq_keys()
    oa_keys = collect_openai_keys(req.user_openai_key)
    if not g_keys and not gq_keys and not oa_keys:
        raise HTTPException(status_code=500, detail="Chưa có API Key trên server.")
    try:
        answer_text = ""
        for gk in g_keys:
            try:
                client = genai.Client(api_key=gk)
                answer_text = await call_gemini_text_with_fallback(client, prompt, model_choice="auto", max_output_tokens=1500, temperature=0.5)
                if answer_text:
                    break
            except Exception:
                continue
        if not answer_text and gq_keys:
            try:
                answer_text = await call_groq_text(gq_keys, prompt, temperature=0.5)
            except Exception:
                pass
        if not answer_text and oa_keys:
            answer_text = await call_openai_text(oa_keys, prompt, temperature=0.5)
        if not answer_text:
            raise HTTPException(status_code=500, detail="AI không trả về câu trả lời.")
        return {"answer": answer_text}
    except HTTPException:
        raise
    except Exception as e:
        err_msg = str(e)
        if "429" in err_msg or "RESOURCE_EXHAUSTED" in err_msg:
            raise HTTPException(status_code=429, detail="API Gemini miễn phí đang chạm giới hạn 15 lượt/phút. Đợi khoảng 1 phút rồi thử lại.")
        if "503" in err_msg or "UNAVAILABLE" in err_msg:
            raise HTTPException(status_code=503, detail="Máy chủ AI Google đang quá tải tạm thời (503). Đợi 10–15 giây rồi thử lại.")
        raise HTTPException(status_code=500, detail=f"Lỗi chat AI ({type(e).__name__}): {err_msg}")