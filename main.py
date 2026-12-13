import os
import json
import math
import pymupdf
from dotenv import load_dotenv
from fastapi import FastAPI, File, Form, UploadFile, HTTPException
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
Bạn là giảng viên đại học chuyên ra đề thi trắc nghiệm cuối kỳ dựa trên tài liệu được cung cấp.
Quy tắc bắt buộc:
1. Phân bổ độ khó: 30% Nhận biết (easy), 40% Thông hiểu (medium), 30% Vận dụng/Gài bẫy so sánh (hard).
2. Đáp án nhiễu phải lấy từ chính các khái niệm dễ nhầm trong tài liệu (tráo đổi chủ thể, mốc thời gian, điều kiện luật), không viết đáp án sai ngớ ngẩn.
3. Độ dài 4 phương án (opts) phải tương đương nhau; trả về đúng 4 phương án.
4. Mỗi câu có phần giải thích (exp) ngắn gọn, bám sát tài liệu.
5. Không bịa đặt kiến thức ngoài tài liệu được cung cấp.
""".strip()


def extract_pdf_chunks(pdf_bytes: bytes, pages_per_chunk: int = 20) -> list[str]:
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


@app.get("/")
def health_check():
    return {"status": "ok", "service": "Dang Ly Quiz API"}


@app.post("/api/generate-quiz")
async def generate_quiz(
    file: UploadFile = File(...),
    num_questions: int = Form(20),
    difficulty_mode: str = Form("mixed"),
):
    api_key = os.getenv("GEMINI_API_KEY", "").strip()
    if not api_key:
        raise HTTPException(
            status_code=500,
            detail="Server chưa có biến môi trường GEMINI_API_KEY trong mục Environment trên Render.",
        )

    if not file.filename or not file.filename.lower().endswith(".pdf"):
        raise HTTPException(status_code=400, detail="Hiện tại chỉ hỗ trợ file .pdf")

    try:
        pdf_bytes = await file.read()
        chunks = extract_pdf_chunks(pdf_bytes, pages_per_chunk=20)

        if not chunks:
            raise HTTPException(
                status_code=400,
                detail="Không trích xuất được chữ từ PDF (có thể đây là file PDF dạng ảnh scan).",
            )

        client = genai.Client(api_key=api_key)
        questions_per_chunk = max(1, math.ceil(num_questions / len(chunks)))
        all_questions: list[dict] = []

        for idx, chunk_text in enumerate(chunks):
            remaining = num_questions - len(all_questions)
            if remaining <= 0:
                break
            target_count = min(questions_per_chunk, remaining)

            user_prompt = (
                f"Hãy tạo đúng {target_count} câu hỏi trắc nghiệm từ phần tài liệu #{idx + 1} dưới đây. "
                f"Chế độ độ khó ưu tiên: {difficulty_mode}.\n\n"
                f'TÀI LIỆU NGUỒN:\n"""\n{chunk_text}\n"""'
            )

            response = client.models.generate_content(
                model="gemini-3.5-flash-lite",
                contents=user_prompt,
                config=types.GenerateContentConfig(
                    system_instruction=SYSTEM_PROMPT,
                    response_mime_type="application/json",
                    response_schema=QUIZ_SCHEMA,
                    temperature=0.4,
                ),
            )

            raw_text = (response.text or "").strip()
            if not raw_text:
                continue
            batch_data = json.loads(raw_text)
            for item in batch_data.get("questions", []):
                if len(item.get("opts", [])) == 4 and 0 <= int(item.get("ans", -1)) <= 3:
                    all_questions.append(item)

        if not all_questions:
            raise HTTPException(
                status_code=500,
                detail="AI không trả về câu hỏi hợp lệ từ tài liệu này.",
            )

        for i, q in enumerate(all_questions[:num_questions], start=1):
            q["id"] = i

        return {
            "total": len(all_questions[:num_questions]),
            "questions": all_questions[:num_questions],
        }
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Lỗi xử lý trên server ({type(e).__name__}): {str(e)}",
        )
