"""AI-assisted answer solver and prompt builder for unanswered quiz questions."""

from __future__ import annotations

import json
import time
from pathlib import Path
from typing import Optional

import requests

CONFIG_PATH = Path.home() / ".trac_nghiem_on_tap_config.json"
SESSION_PATH = Path.home() / ".trac_nghiem_on_tap_session.json"


def save_session(session_data: dict) -> None:
    try:
        SESSION_PATH.write_text(
            json.dumps(session_data, ensure_ascii=False),
            encoding="utf-8",
        )
    except Exception:
        pass


def load_session() -> Optional[dict]:
    if not SESSION_PATH.exists():
        return None
    try:
        data = json.loads(SESSION_PATH.read_text(encoding="utf-8"))
        if isinstance(data, dict) and data.get("questions"):
            return data
    except Exception:
        pass
    return None


def clear_session() -> None:
    try:
        if SESSION_PATH.exists():
            SESSION_PATH.unlink()
    except Exception:
        pass


def load_saved_api_key() -> str:
    if not CONFIG_PATH.exists():
        return ""
    try:
        data = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
        return str(data.get("gemini_api_key", "")).strip()
    except Exception:
        return ""


def save_api_key(api_key: str) -> None:
    try:
        CONFIG_PATH.write_text(
            json.dumps({"gemini_api_key": api_key.strip()}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
    except Exception:
        pass


def build_copy_prompt(questions: list[dict]) -> str:
    """Build a ready-to-paste prompt for ChatGPT / Gemini web when user has no API key."""
    unanswered = [q for q in questions if not q.get("answer")]
    if not unanswered:
        return ""

    lines = [
        "Hãy giải các câu hỏi trắc nghiệm dưới đây và CHỈ trả về bảng đáp án theo đúng định dạng:",
        "1. A",
        "2. B",
        "...",
        "",
    ]
    for q in unanswered:
        lines.append(f"Câu {q['number']}. {q['prompt']}")
        for opt in q.get("options", []):
            lines.append(f"{opt['label']}. {opt['text']}")
        lines.append("")
    return "\n".join(lines).strip()


FALLBACK_MODELS = [
    "gemini-3.5-flash-lite",
    "gemini-3.1-flash-lite",
    "gemini-3.6-flash",
    "gemini-3.8-flash",
]


def solve_batch_with_gemini(
    questions_batch: list[dict],
    api_key: str,
    model: str = "gemini-3.5-flash-lite",
) -> dict[int, dict[str, str]]:
    """Solve a batch of questions via Gemini REST API and return {number: {answer, explanation}}."""
    if not api_key or not api_key.strip():
        raise ValueError("Vui lòng nhập Gemini API Key.")

    prompt_items = []
    valid_labels_by_num: dict[int, set[str]] = {}
    for q in questions_batch:
        num = int(q["number"])
        opts = q.get("options", [])
        valid_labels_by_num[num] = {o["label"].upper() for o in opts}
        opts_str = "\n".join(f"{o['label']}. {o['text']}" for o in opts)
        prompt_items.append(f"Câu {num}: {q['prompt']}\n{opts_str}")

    instruction = (
        "Bạn là chuyên gia giải đề trắc nghiệm. Hãy chọn 1 đáp án đúng nhất (chỉ 1 chữ cái A/B/C/D) và giải thích ngắn gọn 1 câu bằng tiếng Việt cho mỗi câu:\n\n"
        + "\n\n".join(prompt_items)
    )

    payload = {
        "contents": [{"parts": [{"text": instruction}]}],
        "generationConfig": {
            "temperature": 0.1,
            "responseMimeType": "application/json",
            "responseSchema": {
                "type": "ARRAY",
                "items": {
                    "type": "OBJECT",
                    "properties": {
                        "number": {"type": "INTEGER"},
                        "answer": {"type": "STRING"},
                        "explanation": {"type": "STRING"},
                    },
                    "required": ["number", "answer", "explanation"],
                },
            },
        },
    }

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
                timeout=25,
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

    parts = candidates[0].get("content", {}).get("parts", [])
    raw_text = "".join(p.get("text", "") for p in parts).strip()
    if raw_text.startswith("```"):
        raw_text = raw_text.strip("`")
        if raw_text.lower().startswith("json"):
            raw_text = raw_text[4:].strip()

    parsed = json.loads(raw_text)
    if not isinstance(parsed, list):
        raise RuntimeError("Kết quả AI trả về không đúng định dạng danh sách JSON.")

    results: dict[int, dict[str, str]] = {}
    for item in parsed:
        if not isinstance(item, dict):
            continue
        try:
            num = int(item.get("number"))
        except (TypeError, ValueError):
            continue
        ans = str(item.get("answer", "")).strip().upper()
        if ans and ans[0] in valid_labels_by_num.get(num, set()):
            results[num] = {
                "answer": ans[0],
                "explanation": str(item.get("explanation", "")).strip(),
            }

    return results
