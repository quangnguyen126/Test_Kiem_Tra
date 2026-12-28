"""NotebookLM-style source-grounded study notes and quiz generator for slides (.pptx), PDFs, and docs."""

from __future__ import annotations

import json
import random
import re
import time
from pathlib import Path

import docx
import pptx
import requests
from pypdf import PdfReader

from ai_solver import FALLBACK_MODELS


def _post_gemini_with_fallback(payload: dict, api_key: str, model: str, timeout: int = 45) -> dict:
    if not api_key or not api_key.strip():
        raise ValueError("Vui lòng nhập Gemini API Key.")

    models_to_try = [model] + [m for m in FALLBACK_MODELS if m != model]
    resp = None
    last_error = None

    for candidate_model in models_to_try:
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{candidate_model}:generateContent"
        try:
            r = requests.post(
                url,
                params={"key": api_key.strip()},
                json=payload,
                timeout=timeout,
            )
            if r.status_code == 200:
                resp = r
                break
            if r.status_code in (404, 429, 500, 502, 503, 504):
                last_error = RuntimeError(f"Model {candidate_model} lỗi ({r.status_code})")
                if r.status_code == 429:
                    time.sleep(2)
                continue
            resp = r
            break
        except requests.RequestException as exc:
            last_error = RuntimeError(f"Lỗi kết nối ({candidate_model}): {exc}")
            continue

    if resp is None:
        raise last_error or RuntimeError("Không thể kết nối tới Gemini API.")

    if resp.status_code != 200:
        try:
            err_msg = resp.json().get("error", {}).get("message", resp.text)
        except Exception:
            err_msg = resp.text
        raise RuntimeError(f"Lỗi Gemini API ({resp.status_code}): {err_msg}")

    data = resp.json()
    candidates = data.get("candidates") or []
    if not candidates:
        raise RuntimeError("Gemini API không trả về kết quả.")
    return data


def extract_source_document(file_path: str) -> dict:
    """Extract text with [Slide X] / [Trang X] anchors from .pptx, .pdf, .docx, or .txt."""
    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"Không tìm thấy tệp: {file_path}")

    suffix = path.suffix.lower()
    sections: list[str] = []

    if suffix == ".pptx":
        prs = pptx.Presentation(str(path))
        for idx, slide in enumerate(prs.slides, start=1):
            parts: list[str] = []
            for shape in slide.shapes:
                if shape.has_text_frame:
                    for p in shape.text_frame.paragraphs:
                        t = p.text.strip()
                        if t:
                            parts.append(t)
                if shape.has_table:
                    for row in shape.table.rows:
                        row_txt = " | ".join(c.text.strip() for c in row.cells if c.text.strip())
                        if row_txt:
                            parts.append(row_txt)
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                notes = slide.notes_slide.notes_text_frame.text.strip()
                if notes:
                    parts.append(f"[Ghi chú diễn giả]: {notes}")
            if parts:
                sections.append(f"[Slide {idx}]\n" + "\n".join(parts))

    elif suffix == ".pdf":
        reader = PdfReader(str(path))
        for idx, page in enumerate(reader.pages, start=1):
            txt = (page.extract_text() or "").strip()
            if txt:
                sections.append(f"[Trang {idx}]\n{txt}")

    elif suffix == ".docx":
        doc = docx.Document(str(path))
        lines = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                row_txt = " | ".join(c.text.strip() for c in row.cells if c.text.strip())
                if row_txt:
                    lines.append(row_txt)
        if lines:
            sections.append("[Tài liệu Word]\n" + "\n".join(lines))

    elif suffix in (".txt", ".md", ".csv"):
        content = None
        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
            try:
                content = path.read_text(encoding=enc)
                break
            except UnicodeDecodeError:
                continue
        if content is None:
            raise ValueError("Không thể đọc mã hóa ký tự của tệp.")
        if content.strip():
            sections.append(content.strip())
    else:
        raise ValueError(f"Định dạng chưa hỗ trợ: {suffix}. Hỗ trợ .pptx, .pdf, .docx, .txt, .md.")

    full_text = "\n\n".join(sections).strip()
    if not full_text:
        raise ValueError(
            "Không trích xuất được chữ từ tài liệu (nếu là PDF scan dạng ảnh, hãy chuyển sang PDF có text trước)."
        )

    return {
        "file_name": path.name,
        "section_count": len(sections),
        "char_count": len(full_text),
        "source_text": full_text,
    }


def _truncate_source(source_text: str, max_chars: int = 120000) -> str:
    if len(source_text) <= max_chars:
        return source_text
    return source_text[:max_chars] + "\n\n[...Nội dung phía sau đã được rút gọn do giới hạn độ dài...]"


def generate_study_notes(
    source_text: str,
    api_key: str,
    model: str = "gemini-3.5-flash-lite",
    focus: str = "",
) -> str:
    """Generate NotebookLM-style source-grounded study notes with citations."""
    clipped = _truncate_source(source_text)
    focus_line = f"\nYêu cầu trọng tâm thêm của người học: {focus.strip()}\n" if focus and focus.strip() else ""

    prompt = (
        "Bạn là trợ lý học tập theo phương pháp NotebookLM (Source-Grounded).\n"
        "NGUYÊN TẮC BẮT BUỘC:\n"
        "1. CHỈ sử dụng thông tin có thật trong TÀI LIỆU NGUỒN bên dưới. TUYỆT ĐỐI KHÔNG bịa đặt hoặc thêm kiến thức bên ngoài.\n"
        "2. Mọi ý chính, định nghĩa hoặc số liệu PHẢI kèm trích dẫn nguồn đúng theo thẻ [Slide X] hoặc [Trang X] có trong tài liệu.\n"
        "3. Trình bày rõ ràng bằng tiếng Việt theo cấu trúc:\n"
        "   - ## 1. Tóm tắt tổng quan\n"
        "   - ## 2. Kiến thức trọng tâm theo chủ đề\n"
        "   - ## 3. Khái niệm / Thuật ngữ cần nhớ\n"
        "   - ## 4. Điểm dễ nhầm lẫn khi ôn thi\n"
        f"{focus_line}\n"
        "=== TÀI LIỆU NGUỒN ===\n"
        f"{clipped}"
    )

    payload = {
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {"temperature": 0.15},
    }
    data = _post_gemini_with_fallback(payload, api_key=api_key, model=model, timeout=60)
    parts = data["candidates"][0].get("content", {}).get("parts", [])
    return "".join(p.get("text", "") for p in parts).strip()


def _split_sections(source_text: str) -> list[str]:
    parts = re.split(r"(?=\[(?:Slide|Trang)\s+\d+\])", source_text)
    cleaned = [p.strip() for p in parts if p.strip()]
    return cleaned if len(cleaned) > 1 else [source_text]


def _get_chunk_for_batch(sections: list[str], batch_idx: int, total_batches: int, max_chars: int = 90000) -> str:
    if len(sections) <= 1 or total_batches <= 1:
        return _truncate_source("\n\n".join(sections), max_chars=max_chars)
    # Distribute sections evenly across batches so both early and late slides/pages are covered
    chunk_size = max(1, len(sections) // total_batches)
    start = batch_idx * chunk_size
    end = len(sections) if batch_idx == total_batches - 1 else min(len(sections), start + chunk_size + 1)
    chunk_text = "\n\n".join(sections[start:end])
    return _truncate_source(chunk_text, max_chars=max_chars)


def _normalize_answer_letter(raw_ans: str) -> str:
    s = str(raw_ans or "").strip().upper()
    if s in ("A", "B", "C", "D"):
        return s
    m = re.search(r"OPTION\s*([A-D])\b", s)
    if m:
        return m.group(1)
    m2 = re.match(r"^\(?([A-D])\)?[\.\:\)\s]?", s)
    if m2:
        return m2.group(1)
    return ""


def _shuffle_options_balanced(q_obj: dict) -> dict:
    """Shuffle options so the correct answer is evenly distributed across A, B, C, D."""
    labels = ["A", "B", "C", "D"]
    opts = q_obj["options"]
    correct_text = next((o["text"] for o in opts if o["label"] == q_obj["answer"]), None)
    if not correct_text:
        return q_obj
    texts = [o["text"] for o in opts]
    random.shuffle(texts)
    q_obj["options"] = [{"label": labels[i], "text": texts[i]} for i in range(4)]
    q_obj["answer"] = next(o["label"] for o in q_obj["options"] if o["text"] == correct_text)
    return q_obj


def _audit_questions_with_source(
    questions: list[dict],
    source_text: str,
    api_key: str,
    model: str,
) -> list[dict]:
    """Stage 2 (NotebookLM-style Self-Audit): verify every question & answer against source text."""
    if not questions:
        return questions

    q_lines = []
    for q in questions:
        opts = " | ".join(f"{o['label']}. {o['text']}" for o in q["options"])
        q_lines.append(
            f"Câu {q['number']}: {q['prompt']}\n{opts}\nĐáp án dự kiến: {q['answer']} | Giải thích: {q['explanation']}"
        )

    audit_prompt = (
        "Bạn là Giảng viên thẩm định đề thi trắc nghiệm. Hãy đối chiếu TỪNG câu hỏi dưới đây với TÀI LIỆU NGUỒN.\n"
        "Tiêu chí chấm:\n"
        "- valid = true nếu câu hỏi rõ ràng, chỉ có DUY NHẤT 1 đáp án đúng dựa trên tài liệu nguồn.\n"
        "- valid = false nếu câu hỏi bịa kiến thức ngoài tài liệu, mơ hồ, hoặc có từ 2 đáp án đúng trở lên.\n"
        "- Nếu đáp án dự kiến bị sai so với tài liệu, hãy sửa lại `correct_answer` (A/B/C/D) và `fixed_explanation` cho chuẩn xác kèm trích dẫn [Slide X]/[Trang X].\n\n"
        "=== CÂU HỎI CẦN THẨM ĐỊNH ===\n"
        + "\n\n".join(q_lines)
        + "\n\n=== TÀI LIỆU NGUỒN ===\n"
        + _truncate_source(source_text, max_chars=90000)
    )

    payload = {
        "contents": [{"parts": [{"text": audit_prompt}]}],
        "generationConfig": {
            "temperature": 0.0,
            "responseMimeType": "application/json",
            "responseSchema": {
                "type": "ARRAY",
                "items": {
                    "type": "OBJECT",
                    "properties": {
                        "number": {"type": "INTEGER"},
                        "valid": {"type": "BOOLEAN"},
                        "correct_answer": {"type": "STRING", "enum": ["A", "B", "C", "D"]},
                        "fixed_explanation": {"type": "STRING"},
                    },
                    "required": ["number", "valid", "correct_answer", "fixed_explanation"],
                },
            },
        },
    }

    try:
        data = _post_gemini_with_fallback(payload, api_key=api_key, model=model, timeout=45)
        parts = data["candidates"][0].get("content", {}).get("parts", [])
        raw = "".join(p.get("text", "") for p in parts).strip()
        if raw.startswith("```"):
            raw = raw.strip("`")
            if raw.lower().startswith("json"):
                raw = raw[4:].strip()
        audit_items = json.loads(raw)
        audit_map = {int(it["number"]): it for it in audit_items if isinstance(it, dict) and "number" in it}

        verified: list[dict] = []
        for q in questions:
            au = audit_map.get(q["number"])
            if not au:
                verified.append(q)
                continue
            if not au.get("valid", True):
                continue
            ans = _normalize_answer_letter(au.get("correct_answer", q["answer"]))
            if ans:
                q["answer"] = ans
            fixed_exp = str(au.get("fixed_explanation", "")).strip()
            if fixed_exp:
                q["explanation"] = fixed_exp
            verified.append(q)
        return verified if verified else questions
    except Exception:
        return questions


def generate_quiz_from_source(
    source_text: str,
    api_key: str,
    num_questions: int = 20,
    difficulty: str = "Trung bình - Khá",
    model: str = "gemini-3.5-flash-lite",
    focus: str = "",
    file_name: str = "Đề tạo từ tài liệu",
    verify_mode: bool = True,
) -> dict:
    """Generate exam-grade, source-grounded multiple-choice questions with optional 2nd-pass audit."""
    sections = _split_sections(source_text)
    focus_line = f"\nTrọng tâm ưu tiên: {focus.strip()}" if focus and focus.strip() else ""

    all_questions: list[dict] = []
    batch_target = 15
    target_total = max(1, min(60, int(num_questions)))
    total_batches = max(1, (target_total + batch_target - 1) // batch_target)
    remaining = target_total
    batch_idx = 0

    while remaining > 0 and batch_idx < total_batches + 1:
        count_now = min(batch_target, remaining)
        chunk_text = _get_chunk_for_batch(sections, min(batch_idx, total_batches - 1), total_batches)
        avoid_prompts = ""
        if all_questions:
            prev_list = "\n".join(f"- {q['prompt'][:90]}" for q in all_questions[-25:])
            avoid_prompts = f"\nKHÔNG lặp lại các câu hỏi đã tạo sau:\n{prev_list}\n"

        prompt = (
            "Bạn là Giảng viên đại học đang biên soạn ĐỀ THI TRẮC NGHIỆM CHÍNH THỨC theo chuẩn NotebookLM (Source-Grounded).\n"
            "MỤC TIÊU: Tạo câu hỏi có xác suất ra thi cao nhất, chuẩn xác tuyệt đối.\n\n"
            "QUY TẮC BẮT BUỘC:\n"
            "1. CHỈ sử dụng kiến thức trong TÀI LIỆU NGUỒN bên dưới. Tuyệt đối không tự thêm kiến thức ngoài tài liệu.\n"
            "2. PHÂN BỔ DẠNG CÂU HỎI DỄ RA THI:\n"
            "   - ~35% Khái niệm cốt lõi, điều kiện, quy trình, đặc điểm quan trọng được nhấn mạnh.\n"
            "   - ~35% Phân biệt / So sánh / Phát biểu ĐÚNG hoặc KHÔNG ĐÚNG ('Nhận định nào sau đây đúng/sai về...', 'Điểm khác biệt giữa X và Y là...').\n"
            "   - ~30% Hiểu bản chất & Tình huống vận dụng ('Khi xảy ra X thì...', 'Mục đích chính của Y là...').\n"
            "3. KỸ THUẬT VIẾT 4 LỰA CHỌN A, B, C, D:\n"
            "   - Chỉ có DUY NHẤT 1 đáp án đúng hoàn toàn; 3 phương án nhiễu phải hợp lý (dùng khái niệm gần kề/đảo điều kiện trong tài liệu), KHÔNG viết đáp án sai ngớ ngẩn.\n"
            "   - Độ dài và văn phong của 4 lựa chọn A, B, C, D phải TƯƠNG ĐƯƠNG nhau (tránh lỗi đáp án đúng luôn dài nhất).\n"
            "4. TRÍCH DẪN NGUỒN: Phần explanation BẮT BUỘC ghi rõ `[Slide X]` hoặc `[Trang X]` và câu chứng minh từ tài liệu.\n"
            f"5. Tạo đúng {count_now} câu hỏi (mức độ: {difficulty}).{focus_line}\n"
            f"{avoid_prompts}\n"
            "=== TÀI LIỆU NGUỒN ===\n"
            f"{chunk_text}"
        )

        payload = {
            "contents": [{"parts": [{"text": prompt}]}],
            "generationConfig": {
                "temperature": 0.15,
                "responseMimeType": "application/json",
                "responseSchema": {
                    "type": "ARRAY",
                    "items": {
                        "type": "OBJECT",
                        "properties": {
                            "number": {"type": "INTEGER"},
                            "prompt": {"type": "STRING"},
                            "optionA": {"type": "STRING"},
                            "optionB": {"type": "STRING"},
                            "optionC": {"type": "STRING"},
                            "optionD": {"type": "STRING"},
                            "answer": {"type": "STRING", "enum": ["A", "B", "C", "D"]},
                            "explanation": {"type": "STRING"},
                        },
                        "required": [
                            "number",
                            "prompt",
                            "optionA",
                            "optionB",
                            "optionC",
                            "optionD",
                            "answer",
                            "explanation",
                        ],
                    },
                },
            },
        }

        data = _post_gemini_with_fallback(payload, api_key=api_key, model=model, timeout=60)
        parts = data["candidates"][0].get("content", {}).get("parts", [])
        raw_text = "".join(p.get("text", "") for p in parts).strip()
        if raw_text.startswith("```"):
            raw_text = raw_text.strip("`")
            if raw_text.lower().startswith("json"):
                raw_text = raw_text[4:].strip()

        items = json.loads(raw_text)
        if not isinstance(items, list) or not items:
            break

        batch_questions: list[dict] = []
        for item in items:
            ans = _normalize_answer_letter(item.get("answer", ""))
            if not ans:
                continue
            q_obj = {
                "number": len(all_questions) + len(batch_questions) + 1,
                "prompt": str(item.get("prompt", "")).strip(),
                "options": [
                    {"label": "A", "text": str(item.get("optionA", "")).strip()},
                    {"label": "B", "text": str(item.get("optionB", "")).strip()},
                    {"label": "C", "text": str(item.get("optionC", "")).strip()},
                    {"label": "D", "text": str(item.get("optionD", "")).strip()},
                ],
                "answer": ans,
                "explanation": str(item.get("explanation", "")).strip(),
                "answer_source": "notebook_source",
            }
            if q_obj["prompt"] and all(o["text"] for o in q_obj["options"]):
                batch_questions.append(_shuffle_options_balanced(q_obj))

        if verify_mode and batch_questions:
            batch_questions = _audit_questions_with_source(batch_questions, chunk_text, api_key=api_key, model=model)

        all_questions.extend(batch_questions)
        remaining -= len(batch_questions)
        batch_idx += 1

    # Re-number cleanly 1..N
    for idx, q in enumerate(all_questions, start=1):
        q["number"] = idx

    return {
        "file_name": file_name,
        "questions": all_questions,
        "total": len(all_questions),
        "with_answers": len(all_questions),
        "without_answers": 0,
    }


def export_notes_to_file(notes_text: str, output_path: str, title: str = "Tóm tắt kiến thức") -> str:
    path = Path(output_path)
    if path.suffix.lower() == ".docx":
        doc = docx.Document()
        doc.add_heading(title, level=1)
        for line in notes_text.splitlines():
            stripped = line.strip()
            if not stripped:
                continue
            if stripped.startswith("### "):
                doc.add_heading(stripped[4:], level=3)
            elif stripped.startswith("## "):
                doc.add_heading(stripped[3:], level=2)
            elif stripped.startswith("# "):
                doc.add_heading(stripped[2:], level=1)
            else:
                doc.add_paragraph(stripped)
        doc.save(str(path))
        return str(path)

    path.write_text(notes_text, encoding="utf-8")
    return str(path)
