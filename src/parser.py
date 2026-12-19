"""Document parser for extracting multiple-choice questions and answers from .docx and .txt files."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

import docx


@dataclass
class OptionItem:
    label: str  # 'A', 'B', 'C', 'D', ...
    text: str
    marked_star: bool = False
    is_highlighted: bool = False
    is_colored: bool = False
    is_underlined: bool = False
    is_bold: bool = False


@dataclass
class QuestionItem:
    number: int
    prompt: str
    options: list[OptionItem] = field(default_factory=list)
    answer: Optional[str] = None  # 'A', 'B', 'C', 'D', ...
    explanation: str = ""
    answer_source: str = ""  # 'inline', 'key_section', 'table', 'star', 'style', ''

    def to_dict(self) -> dict:
        return {
            "number": self.number,
            "prompt": self.prompt,
            "options": [{"label": o.label, "text": o.text} for o in self.options],
            "answer": self.answer,
            "explanation": self.explanation,
            "answer_source": self.answer_source,
        }


# Regex patterns
RE_KEY_HEADER = re.compile(
    r"^(?:ĐÁP\s*ÁN(?:\s*CHI\s*TIẾT)?|BẢNG\s*ĐÁP\s*ÁN|ANSWER\s*KEY|KEY)\s*[:\.\-–—]?\s*$",
    re.IGNORECASE,
)
RE_KEY_PAIR = re.compile(
    r"(?:Câu\s*)?(\d{1,4})\s*[\.\:\-\)\s]\s*([A-Fa-f])(?![A-Za-zÀ-ỹ])",
    re.IGNORECASE,
)
RE_INLINE_ANSWER = re.compile(
    r"^(?:Đáp\s*án(?:\s*đúng)?|ĐA|Answer|Ans|Key)\s*[:\.\-–—]?\s*\(?([A-Fa-f])\)?(?:\s*[\.\)\:\-–—]\s*(.*)|\s+(.*))?$",
    re.IGNORECASE,
)
RE_ARROW_ANSWER = re.compile(
    r"^(?:=>|->|→)\s*\(?([A-Fa-f])\)?(?:\s*(.*))?$",
    re.IGNORECASE,
)
RE_EXPLANATION = re.compile(
    r"^(?:Giải\s*thích|Hướng\s*dẫn|Explanation|Ghi\s*chú|Note)\s*[:\.\-–—]\s*(.+)$",
    re.IGNORECASE,
)
RE_QUESTION_PREFIX = re.compile(
    r"^(?:Câu(?:\s*hỏi)?|Question|Q|Bài)\s*(\d{1,4})\s*[\.\:\-\)]\s*(.+)$",
    re.IGNORECASE,
)
RE_NUMBERED_QUESTION = re.compile(
    r"^(\d{1,4})\s*[\.\)]\s+(.+)$",
)
RE_OPTION_START = re.compile(
    r"^(\*?)\s*\(?([A-Fa-f])\s*(\*?)\s*[\.\)\:\-]\s*(.+)$"
)
RE_MULTI_OPTION_SPLIT = re.compile(
    r"\s+(?=\*?\(?[B-Fb-f]\*?[\.\)\:])"
)


@dataclass
class ParagraphInfo:
    text: str
    is_highlighted: bool = False
    is_colored: bool = False
    is_underlined: bool = False
    is_bold: bool = False


def _analyze_docx_paragraph(p: docx.text.paragraph.Paragraph) -> ParagraphInfo:
    text = p.text.strip()
    if not text:
        return ParagraphInfo(text="")

    non_empty_runs = [r for r in p.runs if r.text and r.text.strip()]
    if not non_empty_runs:
        return ParagraphInfo(text=text)

    highlighted = any(r.font.highlight_color is not None for r in non_empty_runs)
    colored = False
    for r in non_empty_runs:
        if r.font.color and r.font.color.rgb:
            rgb_hex = str(r.font.color.rgb).upper()
            if rgb_hex not in ("000000", "FFFFFF", "AUTO"):
                colored = True
                break

    underlined = all(bool(r.underline) for r in non_empty_runs)
    # Check if the body text (or majority of runs) is bold
    bold_chars = sum(len(r.text.strip()) for r in non_empty_runs if r.bold)
    total_chars = sum(len(r.text.strip()) for r in non_empty_runs)
    is_bold = total_chars > 0 and (bold_chars / total_chars) >= 0.6

    return ParagraphInfo(
        text=text,
        is_highlighted=highlighted,
        is_colored=colored,
        is_underlined=underlined,
        is_bold=is_bold,
    )


def _extract_table_answers(doc: docx.document.Document) -> dict[int, str]:
    answers: dict[int, str] = {}
    for table in doc.tables:
        for row in table.rows:
            cells = [c.text.strip() for c in row.cells]
            # Try pair-wise cells: e.g. ['1', 'A', '2', 'B']
            for idx in range(len(cells) - 1):
                m_num = re.fullmatch(r"(?:Câu\s*)?(\d{1,4})[\.\:]?", cells[idx], re.IGNORECASE)
                m_ans = re.fullmatch(r"([A-Fa-f])[\.\)]?", cells[idx + 1], re.IGNORECASE)
                if m_num and m_ans:
                    answers[int(m_num.group(1))] = m_ans.group(1).upper()
            # Also try single cell containing "1. A" or "Câu 1: B"
            for cell_text in cells:
                for m in RE_KEY_PAIR.finditer(cell_text):
                    answers[int(m.group(1))] = m.group(2).upper()
    return answers


def _split_inline_options(line: str) -> list[str]:
    """Split a line like 'A. foo   B. bar   C. baz' into separate option strings."""
    if not RE_OPTION_START.match(line):
        return [line]
    parts = RE_MULTI_OPTION_SPLIT.split(line)
    valid_parts = [p.strip() for p in parts if p.strip()]
    if len(valid_parts) > 1 and all(RE_OPTION_START.match(p) for p in valid_parts):
        return valid_parts
    return [line]


def _resolve_style_or_star_answer(q: QuestionItem) -> None:
    if q.answer:
        return

    starred = [o for o in q.options if o.marked_star]
    if len(starred) == 1:
        q.answer = starred[0].label
        q.answer_source = "star"
        return

    for attr in ("is_highlighted", "is_colored", "is_underlined", "is_bold"):
        matched = [o for o in q.options if getattr(o, attr)]
        if len(matched) == 1:
            q.answer = matched[0].label
            q.answer_source = "style"
            return


def parse_paragraphs(paragraphs: list[ParagraphInfo], table_answers: Optional[dict[int, str]] = None) -> dict:
    questions: list[QuestionItem] = []
    key_section_answers: dict[int, str] = dict(table_answers or {})

    current_q: Optional[QuestionItem] = None
    in_key_section = False
    auto_q_num = 1

    def finalize_current():
        nonlocal current_q
        if current_q is not None:
            _resolve_style_or_star_answer(current_q)
            if current_q.options or current_q.prompt:
                questions.append(current_q)
            current_q = None

    for p_info in paragraphs:
        raw_line = p_info.text.strip()
        if not raw_line:
            continue

        # Check if entering answer key section
        if RE_KEY_HEADER.match(raw_line):
            finalize_current()
            in_key_section = True
            continue

        if in_key_section:
            pairs = list(RE_KEY_PAIR.finditer(raw_line))
            if pairs:
                for m in pairs:
                    key_section_answers[int(m.group(1))] = m.group(2).upper()
                continue
            # If a new question starts after key section, exit key section
            if RE_QUESTION_PREFIX.match(raw_line):
                in_key_section = False
            else:
                continue

        # Check inline answer
        m_ans = RE_INLINE_ANSWER.match(raw_line) or RE_ARROW_ANSWER.match(raw_line)
        if m_ans and current_q is not None:
            current_q.answer = m_ans.group(1).upper()
            current_q.answer_source = "inline"
            extra = (m_ans.group(2) or "") or (m_ans.group(3) if len(m_ans.groups()) >= 3 else "")
            if extra and extra.strip():
                extra_clean = extra.strip()
                m_exp = RE_EXPLANATION.match(extra_clean)
                current_q.explanation = m_exp.group(1).strip() if m_exp else extra_clean
            continue

        # Check explanation line
        m_exp = RE_EXPLANATION.match(raw_line)
        if m_exp and current_q is not None:
            exp_text = m_exp.group(1).strip()
            current_q.explanation = (
                f"{current_q.explanation}\n{exp_text}".strip()
                if current_q.explanation
                else exp_text
            )
            continue

        # Check explicit question prefix ("Câu 1. ...", "Question 2: ...")
        m_q = RE_QUESTION_PREFIX.match(raw_line)
        if m_q:
            finalize_current()
            q_num = int(m_q.group(1))
            auto_q_num = q_num + 1
            current_q = QuestionItem(number=q_num, prompt=m_q.group(2).strip())
            continue

        # Check option(s)
        split_lines = _split_inline_options(raw_line)
        if RE_OPTION_START.match(split_lines[0]) and current_q is not None:
            for opt_line in split_lines:
                m_opt = RE_OPTION_START.match(opt_line)
                if not m_opt:
                    continue
                star1, label, star2, opt_text = m_opt.groups()
                opt_text_clean = opt_text.strip()
                leading_star = False
                if opt_text_clean.startswith("*") and not opt_text_clean.startswith("**"):
                    leading_star = True
                    opt_text_clean = opt_text_clean[1:].strip()
                trailing_star = False
                if opt_text_clean.endswith("*") and not opt_text_clean.endswith("**"):
                    trailing_star = True
                    opt_text_clean = opt_text_clean[:-1].strip()
                marked_star = bool(star1 or star2 or leading_star or trailing_star)
                current_q.options.append(
                    OptionItem(
                        label=label.upper(),
                        text=opt_text_clean,
                        marked_star=marked_star,
                        is_highlighted=p_info.is_highlighted if len(split_lines) == 1 else False,
                        is_colored=p_info.is_colored if len(split_lines) == 1 else False,
                        is_underlined=p_info.is_underlined if len(split_lines) == 1 else False,
                        is_bold=p_info.is_bold if len(split_lines) == 1 else False,
                    )
                )
            continue

        # Check generic numbered question ("1. What is ...")
        m_num_q = RE_NUMBERED_QUESTION.match(raw_line)
        if m_num_q and (current_q is None or len(current_q.options) >= 2):
            finalize_current()
            q_num = int(m_num_q.group(1))
            auto_q_num = q_num + 1
            current_q = QuestionItem(number=q_num, prompt=m_num_q.group(2).strip())
            continue

        # Continuation of prompt or last option
        if current_q is not None:
            if current_q.options:
                current_q.options[-1].text = f"{current_q.options[-1].text} {raw_line}".strip()
            else:
                current_q.prompt = f"{current_q.prompt}\n{raw_line}".strip()

    finalize_current()

    # Keep only valid multiple-choice questions (with at least 2 options)
    valid_questions = [q for q in questions if len(q.options) >= 2]

    # Apply key section / table answers
    for q in valid_questions:
        if not q.answer and q.number in key_section_answers:
            q.answer = key_section_answers[q.number]
            q.answer_source = "key_section"

    # Re-index sequentially if numbers were missing or duplicated, while keeping original number
    with_answers = sum(1 for q in valid_questions if q.answer)
    return {
        "questions": [q.to_dict() for q in valid_questions],
        "total": len(valid_questions),
        "with_answers": with_answers,
        "without_answers": len(valid_questions) - with_answers,
    }


def parse_file(file_path: str) -> dict:
    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"Không tìm thấy tệp: {file_path}")

    suffix = path.suffix.lower()
    if suffix == ".docx":
        doc = docx.Document(str(path))
        paragraphs = [_analyze_docx_paragraph(p) for p in doc.paragraphs]
        table_answers = _extract_table_answers(doc)
        result = parse_paragraphs(paragraphs, table_answers=table_answers)
        result["file_name"] = path.name
        return result

    if suffix in (".txt", ".md", ".csv"):
        content = None
        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
            try:
                content = path.read_text(encoding=enc)
                break
            except UnicodeDecodeError:
                continue
        if content is None:
            raise ValueError("Không thể đọc mã hóa ký tự của tệp văn bản.")
        paragraphs = [ParagraphInfo(text=line) for line in content.splitlines()]
        result = parse_paragraphs(paragraphs)
        result["file_name"] = path.name
        return result

    if suffix == ".pdf":
        from pypdf import PdfReader

        reader = PdfReader(str(path))
        lines: list[str] = []
        for page in reader.pages:
            page_text = page.extract_text() or ""
            lines.extend(page_text.splitlines())
        paragraphs = [ParagraphInfo(text=line) for line in lines]
        result = parse_paragraphs(paragraphs)
        result["file_name"] = path.name
        return result

    raise ValueError(f"Định dạng chưa hỗ trợ: {suffix}. Vui lòng chọn file .docx, .pdf hoặc .txt.")


def parse_text(raw_text: str, title: str = "Văn bản đã dán") -> dict:
    paragraphs = [ParagraphInfo(text=line) for line in raw_text.splitlines()]
    result = parse_paragraphs(paragraphs)
    result["file_name"] = title
    return result


def apply_answer_key_text(questions: list[dict], key_text: str) -> dict:
    """Parse an answer key string like '1.D 2.C 3.A' or 'A B C D' and apply to questions."""
    pairs = list(RE_KEY_PAIR.finditer(key_text))
    applied = 0

    if pairs:
        mapping = {int(m.group(1)): m.group(2).upper() for m in pairs}
        for idx, q in enumerate(questions, start=1):
            num = q.get("number", idx)
            if num in mapping:
                q["answer"] = mapping[num]
                q["answer_source"] = "manual_key"
                applied += 1
    else:
        # Fallback: space/comma/newline separated letters like "A B C D"
        letters = re.findall(r"\b([A-Fa-f])\b", key_text)
        for q, letter in zip(questions, letters):
            q["answer"] = letter.upper()
            q["answer_source"] = "manual_key"
            applied += 1

    with_answers = sum(1 for q in questions if q.get("answer"))
    return {
        "questions": questions,
        "total": len(questions),
        "with_answers": with_answers,
        "without_answers": len(questions) - with_answers,
        "applied": applied,
    }


def export_quiz_to_file(questions: list[dict], output_path: str, title: str = "Bộ câu hỏi trắc nghiệm") -> str:
    """Export questions with answers and explanations to .docx or .txt."""
    path = Path(output_path)
    suffix = path.suffix.lower()

    if suffix == ".docx":
        doc = docx.Document()
        heading = doc.add_heading(title, level=1)
        heading.alignment = 1
        for idx, q in enumerate(questions, start=1):
            num = q.get("number", idx)
            p_q = doc.add_paragraph()
            run_q = p_q.add_run(f"Câu {num}. {q.get('prompt', '')}")
            run_q.bold = True

            for opt in q.get("options", []):
                p_opt = doc.add_paragraph(f"{opt['label']}. {opt['text']}")
                if q.get("answer") and opt["label"] == q["answer"]:
                    for r in p_opt.runs:
                        r.bold = True

            if q.get("answer"):
                doc.add_paragraph(f"Đáp án: {q['answer']}")
            if q.get("explanation"):
                doc.add_paragraph(f"Giải thích: {q['explanation']}")
            doc.add_paragraph("")
        doc.save(str(path))
        return str(path)

    # Default: .txt
    lines = [title, "=" * len(title), ""]
    for idx, q in enumerate(questions, start=1):
        num = q.get("number", idx)
        lines.append(f"Câu {num}. {q.get('prompt', '')}")
        for opt in q.get("options", []):
            lines.append(f"{opt['label']}. {opt['text']}")
        if q.get("answer"):
            lines.append(f"Đáp án: {q['answer']}")
        if q.get("explanation"):
            lines.append(f"Giải thích: {q['explanation']}")
        lines.append("")
    path.write_text("\n".join(lines), encoding="utf-8")
    return str(path)
