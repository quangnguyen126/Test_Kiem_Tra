"""Desktop application entrypoint using pywebview."""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Optional

import webview

from ai_solver import (
    build_copy_prompt,
    clear_session,
    load_saved_api_key,
    load_session,
    save_api_key,
    save_session,
    solve_batch_with_gemini,
)
from parser import apply_answer_key_text, export_quiz_to_file, parse_file, parse_text
from study_generator import (
    export_notes_to_file,
    extract_source_document,
    generate_quiz_from_source,
    generate_study_notes,
)


def _get_resource_path(relative_name: str) -> Path:
    base_dir = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base_dir / relative_name


class QuizApi:
    def __init__(self) -> None:
        self._window: Optional[webview.Window] = None

    def set_window(self, window: webview.Window) -> None:
        self._window = window

    def pick_and_parse_file(self) -> dict:
        if self._window is None:
            return {"error": "Cửa sổ ứng dụng chưa sẵn sàng."}

        dialog_type = (
            webview.FileDialog.OPEN
            if hasattr(webview, "FileDialog")
            else webview.OPEN_DIALOG
        )
        file_types = ("Tài liệu trắc nghiệm (*.docx;*.pdf;*.txt;*.md)", "Tất cả tệp (*.*)")
        result = self._window.create_file_dialog(
            dialog_type,
            allow_multiple=False,
            file_types=file_types,
        )
        if not result:
            return {"cancelled": True}

        file_path = result[0] if isinstance(result, (list, tuple)) else result
        try:
            return parse_file(file_path)
        except Exception as exc:
            return {"error": f"Không thể đọc tệp: {exc}"}

    def parse_raw_text(self, text: str) -> dict:
        try:
            return parse_text(text)
        except Exception as exc:
            return {"error": f"Không thể phân tích văn bản: {exc}"}

    def apply_answer_key(self, questions: list[dict], key_text: str) -> dict:
        try:
            return apply_answer_key_text(questions, key_text)
        except Exception as exc:
            return {"error": f"Không thể áp dụng bảng đáp án: {exc}"}

    def get_saved_api_key(self) -> str:
        return load_saved_api_key()

    def build_prompt_for_unanswered(self, questions: list[dict]) -> dict:
        try:
            return {"prompt": build_copy_prompt(questions)}
        except Exception as exc:
            return {"error": str(exc)}

    def solve_batch_ai(self, questions_batch: list[dict], api_key: str, model: str = "gemini-3.5-flash-lite") -> dict:
        try:
            results = solve_batch_with_gemini(questions_batch, api_key=api_key, model=model)
            save_api_key(api_key)
            return {"results": {str(k): v for k, v in results.items()}}
        except Exception as exc:
            return {"error": str(exc)}

    def export_quiz(self, questions: list[dict], title: str = "Bo_cau_hoi_da_giai") -> dict:
        if self._window is None:
            return {"error": "Cửa sổ ứng dụng chưa sẵn sàng."}
        dialog_type = (
            webview.FileDialog.SAVE
            if hasattr(webview, "FileDialog")
            else webview.SAVE_DIALOG
        )
        safe_name = Path(title).stem or "Bo_cau_hoi_da_giai"
        result = self._window.create_file_dialog(
            dialog_type,
            save_filename=f"{safe_name}_co_dap_an.docx",
            file_types=("Word Document (*.docx)", "Text File (*.txt)"),
        )
        if not result:
            return {"cancelled": True}
        out_path = result[0] if isinstance(result, (list, tuple)) else result
        try:
            saved = export_quiz_to_file(questions, out_path, title=safe_name)
            return {"path": saved}
        except Exception as exc:
            return {"error": f"Không thể xuất tệp: {exc}"}

    def save_quiz_session(self, session_data: dict) -> bool:
        save_session(session_data)
        return True

    def load_quiz_session(self) -> Optional[dict]:
        return load_session()

    def clear_quiz_session(self) -> bool:
        clear_session()
        return True

    def pick_source_document(self) -> dict:
        if self._window is None:
            return {"error": "Cửa sổ ứng dụng chưa sẵn sàng."}
        dialog_type = (
            webview.FileDialog.OPEN
            if hasattr(webview, "FileDialog")
            else webview.OPEN_DIALOG
        )
        file_types = ("Slide và Tài liệu (*.pptx;*.pdf;*.docx;*.txt;*.md)", "Tất cả tệp (*.*)")
        result = self._window.create_file_dialog(
            dialog_type,
            allow_multiple=False,
            file_types=file_types,
        )
        if not result:
            return {"cancelled": True}
        file_path = result[0] if isinstance(result, (list, tuple)) else result
        try:
            return extract_source_document(file_path)
        except Exception as exc:
            return {"error": f"Không thể đọc tài liệu nguồn: {exc}"}

    def generate_notes_from_source(self, source_text: str, api_key: str, model: str = "gemini-3.5-flash-lite", focus: str = "") -> dict:
        try:
            notes = generate_study_notes(source_text, api_key=api_key, model=model, focus=focus)
            save_api_key(api_key)
            return {"notes": notes}
        except Exception as exc:
            return {"error": str(exc)}

    def generate_quiz_from_source_doc(
        self,
        source_text: str,
        api_key: str,
        num_questions: int = 20,
        difficulty: str = "Trung bình - Khá",
        model: str = "gemini-3.5-flash-lite",
        focus: str = "",
        file_name: str = "Đề từ tài liệu",
        verify_mode: bool = True,
    ) -> dict:
        try:
            res = generate_quiz_from_source(
                source_text=source_text,
                api_key=api_key,
                num_questions=num_questions,
                difficulty=difficulty,
                model=model,
                focus=focus,
                file_name=file_name,
                verify_mode=verify_mode,
            )
            save_api_key(api_key)
            return res
        except Exception as exc:
            return {"error": str(exc)}

    def export_notes(self, notes_text: str, title: str = "Tom_tat_kien_thuc") -> dict:
        if self._window is None:
            return {"error": "Cửa sổ ứng dụng chưa sẵn sàng."}
        dialog_type = (
            webview.FileDialog.SAVE
            if hasattr(webview, "FileDialog")
            else webview.SAVE_DIALOG
        )
        safe_name = Path(title).stem or "Tom_tat_kien_thuc"
        result = self._window.create_file_dialog(
            dialog_type,
            save_filename=f"{safe_name}_tom_tat.docx",
            file_types=("Word Document (*.docx)", "Markdown or Text (*.md;*.txt)"),
        )
        if not result:
            return {"cancelled": True}
        out_path = result[0] if isinstance(result, (list, tuple)) else result
        try:
            saved = export_notes_to_file(notes_text, out_path, title=safe_name)
            return {"path": saved}
        except Exception as exc:
            return {"error": f"Không thể xuất tóm tắt: {exc}"}


def main() -> None:
    api = QuizApi()
    html_path = _get_resource_path("ui.html")
    window = webview.create_window(
        title="Ôn Tập Trắc Nghiệm",
        url=html_path.as_uri(),
        js_api=api,
        width=1160,
        height=780,
        min_size=(760, 560),
    )
    api.set_window(window)
    webview.start(debug=False)


if __name__ == "__main__":
    main()
