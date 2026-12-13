import os
import json
import math
from typing import Literal
import fitz  # PyMuPDF
from dotenv import load_dotenv
from fastapi import FastAPI, File, Form, UploadFile, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel, Field
from google import genai
from google.genai import types

load_dotenv()

API_KEY = os.getenv("GEMINI_API_KEY")
if not API_KEY:
    raise RuntimeError("Thiếu biến môi trường GEMINI_API_KEY")

client = genai.Client(api_key=API_KEY)

app = FastAPI(title="Dang Ly Quiz Generator API")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)


class QuizQuestion(BaseModel):
    id: int
    topic: str = Field(description="Tên chương hoặc chủ đề nhỏ")
    difficulty: Literal["easy", "medium", "hard"]
    q: str = Field(description="Nội dung câu hỏi")
    opts: list[str] = Field(description="Đúng 4 lựa chọn A, B, C, D")
    ans: int = Field(ge=0, le=3, description="Chỉ số đáp án đúng từ 0 đến 3")
    exp: str = Field(description="Giải thích chi tiết đáp án đúng và bẫy cần tránh")


class QuizBatch(BaseModel):
    questions: list[QuizQuestion]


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
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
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
    if not file.filename or not file.filename.lower().endswith(".pdf"):
        raise HTTPException(status_code=400, detail="Hiện tại chỉ hỗ trợ file .pdf")

    pdf_bytes = await file.read()
    chunks = extract_pdf_chunks(pdf_bytes, pages_per_chunk=20)

    if not chunks:
        raise HTTPException(
            status_code=400,
            detail="Không trích xuất được chữ từ PDF (có thể đây là file PDF dạng ảnh scan).",
        )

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
            model="gemini-2.5-flash",
            contents=user_prompt,
            config=types.GenerateContentConfig(
                system_instruction=SYSTEM_PROMPT,
                response_mime_type="application/json",
                response_schema=QuizBatch,
                temperature=0.4,
            ),
        )

        batch_data = json.loads(response.text)
        for item in batch_data.get("questions", []):
            if len(item.get("opts", [])) == 4:
                all_questions.append(item)

    for i, q in enumerate(all_questions[:num_questions], start=1):
        q["id"] = i

    return {
        "total": len(all_questions[:num_questions]),
        "questions": all_questions[:num_questions],
    }
