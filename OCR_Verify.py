import logging
import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    from .ocr_core import (
        DEFAULT_GEMINI_MODEL,
        build_gemini_prompt,
        call_gemini_verify,
        combine_ocr_results,
        create_gemini_client,
        create_vision_client,
        format_verify_error,
        gemini_sdk_available,
        load_config,
        merge_verify_results,
        normalize_model_name,
        ocr_image,
        parse_gemini_result,
        setup_credentials,
        split_ocr_documents,
        validate_image_files,
    )
    from . import order_automation as order_auto
except ImportError:
    from ocr_core import (
        DEFAULT_GEMINI_MODEL,
        build_gemini_prompt,
        call_gemini_verify,
        combine_ocr_results,
        create_gemini_client,
        create_vision_client,
        format_verify_error,
        gemini_sdk_available,
        load_config,
        merge_verify_results,
        normalize_model_name,
        ocr_image,
        parse_gemini_result,
        setup_credentials,
        split_ocr_documents,
        validate_image_files,
    )
    import order_automation as order_auto

# UI 테마 — 다크 헤더 + 클린 카드 레이아웃
_COLORS = {
    "bg": "#eef2f7",
    "header": "#0f172a",
    "header_sub": "#94a3b8",
    "card": "#ffffff",
    "card_border": "#e2e8f0",
    "primary": "#3b82f6",
    "primary_dark": "#2563eb",
    "accent": "#8b5cf6",
    "accent_light": "#f5f3ff",
    "ocr_tint": "#f0f9ff",
    "verify_tint": "#faf5ff",
    "text": "#0f172a",
    "text_secondary": "#64748b",
    "text_muted": "#94a3b8",
    "success": "#10b981",
    "success_bg": "#ecfdf5",
    "warning": "#f59e0b",
    "warning_bg": "#fffbeb",
    "error": "#ef4444",
    "error_bg": "#fef2f2",
    "step_done": "#3b82f6",
    "step_active": "#8b5cf6",
    "step_idle": "#cbd5e1",
    "status_bar": "#1e293b",
}

class _GuiLogHandler(logging.Handler):
    """자동화 로그를 GUI 상세 영역에 실시간으로 전달한다."""

    def __init__(self, append_fn):
        super().__init__()
        self._append_fn = append_fn

    def emit(self, record: logging.LogRecord) -> None:
        try:
            self._append_fn(self.format(record))
        except Exception:
            self.handleError(record)


class VisionOcrApp:
    STEPS = ("이미지 선택", "OCR 추출", "오탈자 검증")

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("송월 OCR Verify · 오탈자 검증")
        self.root.geometry("1100x960")
        self.root.minsize(950, 780)
        self.root.configure(bg=_COLORS["bg"])

        self.client = None
        self._processing = False
        self._verifying = False
        self._automating = False
        self._current_step = 0
        self._ocr_text = ""
        self._ocr_results: list[tuple[str, str]] = []
        self._image_paths: list[str] = []
        self._has_ocr_result = False
        self._config = load_config()
        self.gemini_api_key = self._config["gemini_api_key"]
        self.gemini_model = self._config["gemini_model"]

        self._init_styles()
        self._init_client()
        self._create_widgets()

    def _init_styles(self) -> None:
        style = ttk.Style()
        style.theme_use("clam")

        style.configure("TFrame", background=_COLORS["bg"])
        style.configure("Card.TFrame", background=_COLORS["card"])
        style.configure(
            "Header.TLabel",
            background=_COLORS["header"],
            foreground="#f8fafc",
            font=("맑은 고딕", 18, "bold"),
        )
        style.configure(
            "HeaderSub.TLabel",
            background=_COLORS["header"],
            foreground=_COLORS["header_sub"],
            font=("맑은 고딕", 9),
        )
        style.configure(
            "PanelTitle.TLabel",
            background=_COLORS["card"],
            foreground=_COLORS["text"],
            font=("맑은 고딕", 11, "bold"),
        )
        style.configure(
            "PanelBadge.TLabel",
            background=_COLORS["card"],
            foreground=_COLORS["text_secondary"],
            font=("맑은 고딕", 8),
        )
        style.configure(
            "Primary.TButton",
            font=("맑은 고딕", 10, "bold"),
            padding=(16, 10),
        )
        style.configure(
            "Accent.TButton",
            font=("맑은 고딕", 10, "bold"),
            padding=(16, 10),
        )
        style.configure(
            "Ghost.TButton",
            font=("맑은 고딕", 9),
            padding=(10, 6),
        )
        style.configure(
            "Status.TLabel",
            background=_COLORS["status_bar"],
            foreground="#cbd5e1",
            font=("맑은 고딕", 9),
            padding=(14, 8),
        )
        style.configure("Verify.Treeview", font=("맑은 고딕", 9), rowheight=28)
        style.configure(
            "Verify.Treeview.Heading",
            font=("맑은 고딕", 9, "bold"),
            background=_COLORS["accent_light"],
        )
        style.configure("FileList.TFrame", background=_COLORS["card"])

    def _init_client(self) -> None:
        ok, err_msg = setup_credentials(self._config["vision_credentials"])
        if not ok:
            messagebox.showerror("인증 오류", err_msg)
            return
        try:
            self.client = create_vision_client()
        except Exception as e:
            messagebox.showerror("인증 오류", f"Vision API 클라이언트 생성 실패:\n{e}")

    def _create_widgets(self) -> None:
        self._build_header()
        self._build_step_bar()
        self._build_action_bar()
        self._build_main_panels()
        self._build_status_bar()

    def _build_header(self) -> None:
        header = tk.Frame(self.root, bg=_COLORS["header"], height=104)
        header.pack(fill=tk.X)
        header.pack_propagate(False)

        inner = tk.Frame(header, bg=_COLORS["header"])
        inner.pack(fill=tk.BOTH, expand=True, padx=24, pady=(18, 14))

        title_row = tk.Frame(inner, bg=_COLORS["header"])
        title_row.pack(fill=tk.X)

        tk.Label(
            title_row,
            text="송월 OCR Verify",
            bg=_COLORS["header"],
            fg="#f8fafc",
            font=("맑은 고딕", 20, "bold"),
        ).pack(side=tk.LEFT)

        tk.Label(
            title_row,
            text="  ·  ",
            bg=_COLORS["header"],
            fg=_COLORS["accent"],
            font=("맑은 고딕", 20, "bold"),
        ).pack(side=tk.LEFT)

        tk.Label(
            title_row,
            text="오탈자 검증",
            bg=_COLORS["header"],
            fg=_COLORS["accent"],
            font=("맑은 고딕", 20, "bold"),
        ).pack(side=tk.LEFT)

        tk.Label(
            inner,
            text="이미지 OCR·오탈자 검증과 특판 주문서 자동 검증을 지원합니다.",
            bg=_COLORS["header"],
            fg=_COLORS["header_sub"],
            font=("맑은 고딕", 9),
            pady=2,
        ).pack(anchor="w", pady=(10, 4))

    def _build_step_bar(self) -> None:
        bar = tk.Frame(self.root, bg=_COLORS["bg"], pady=14)
        bar.pack(fill=tk.X, padx=24)

        self._step_frames: list[tk.Frame] = []
        self._step_circles: list[tk.Canvas] = []
        self._step_labels: list[tk.Label] = []

        steps_inner = tk.Frame(bar, bg=_COLORS["bg"])
        steps_inner.pack()

        for i, name in enumerate(self.STEPS):
            step_col = tk.Frame(steps_inner, bg=_COLORS["bg"])
            step_col.pack(side=tk.LEFT)

            circle = tk.Canvas(step_col, width=32, height=32, bg=_COLORS["bg"], highlightthickness=0)
            circle.pack()
            self._step_circles.append(circle)

            lbl = tk.Label(
                step_col,
                text=name,
                bg=_COLORS["bg"],
                fg=_COLORS["text_muted"],
                font=("맑은 고딕", 9),
            )
            lbl.pack(pady=(4, 0))
            self._step_labels.append(lbl)
            self._step_frames.append(step_col)

            if i < len(self.STEPS) - 1:
                line = tk.Canvas(steps_inner, width=80, height=4, bg=_COLORS["bg"], highlightthickness=0)
                line.pack(side=tk.LEFT, padx=4, pady=(14, 20))
                line.create_rectangle(0, 0, 80, 4, fill=_COLORS["step_idle"], outline="")

        self._update_step_indicator(0)

    def _update_step_indicator(self, active_index: int) -> None:
        self._current_step = active_index
        for i, circle in enumerate(self._step_circles):
            circle.delete("all")
            if i < active_index:
                color = _COLORS["step_done"]
                text, text_color = "✓", "#ffffff"
            elif i == active_index:
                color = _COLORS["step_active"]
                text, text_color = str(i + 1), "#ffffff"
            else:
                color = _COLORS["step_idle"]
                text, text_color = str(i + 1), _COLORS["text_secondary"]

            circle.create_oval(2, 2, 30, 30, fill=color, outline="")
            circle.create_text(16, 16, text=text, fill=text_color, font=("맑은 고딕", 10, "bold"))

            self._step_labels[i].configure(
                fg=_COLORS["step_active"] if i == active_index else (
                    _COLORS["step_done"] if i < active_index else _COLORS["text_muted"]
                ),
                font=("맑은 고딕", 9, "bold" if i == active_index else "normal"),
            )

    def _build_action_bar(self) -> None:
        bar = tk.Frame(self.root, bg=_COLORS["bg"])
        bar.pack(fill=tk.X, padx=24, pady=(0, 4))

        left = tk.Frame(bar, bg=_COLORS["bg"])
        left.pack(side=tk.LEFT, fill=tk.X, expand=True)

        self.lbl_file_path = tk.Label(
            left,
            text="📄  선택된 파일 없음",
            bg=_COLORS["bg"],
            fg=_COLORS["text_secondary"],
            font=("맑은 고딕", 9, "bold"),
            anchor="w",
        )
        self.lbl_file_path.pack(anchor="w")

        btn_row = tk.Frame(bar, bg=_COLORS["bg"])
        btn_row.pack(side=tk.RIGHT)

        self.btn_clear_files = ttk.Button(
            btn_row,
            text="목록 지우기",
            style="Ghost.TButton",
            command=self._clear_file_list,
            state=tk.DISABLED,
        )
        self.btn_clear_files.pack(side=tk.RIGHT, padx=(8, 0))

        self.btn_auto = ttk.Button(
            btn_row,
            text="⚡  자동 검증",
            style="Accent.TButton",
            command=self._on_auto_verify,
        )
        self.btn_auto.pack(side=tk.RIGHT, padx=(8, 0))

        self.btn_verify = ttk.Button(
            btn_row,
            text="✦  오탈자 검증",
            style="Accent.TButton",
            command=self._on_verify,
            state=tk.DISABLED,
        )
        self.btn_verify.pack(side=tk.RIGHT, padx=(8, 0))

        self.btn_select = ttk.Button(
            btn_row,
            text="📷  이미지 선택 및 OCR",
            style="Primary.TButton",
            command=self._on_select_and_ocr,
        )
        self.btn_select.pack(side=tk.RIGHT)

        # 선택된 이미지 목록
        list_outer = tk.Frame(self.root, bg=_COLORS["card_border"], highlightthickness=1,
                              highlightbackground=_COLORS["card_border"])
        list_outer.pack(fill=tk.X, padx=24, pady=(0, 8))

        list_inner = tk.Frame(list_outer, bg=_COLORS["card"])
        list_inner.pack(fill=tk.X, padx=1, pady=1)

        list_header = tk.Frame(list_inner, bg=_COLORS["card"])
        list_header.pack(fill=tk.X, padx=12, pady=(8, 4))

        tk.Label(
            list_header,
            text="선택된 이미지",
            bg=_COLORS["card"],
            fg=_COLORS["text"],
            font=("맑은 고딕", 9, "bold"),
        ).pack(side=tk.LEFT)

        self.lbl_file_count = tk.Label(
            list_header,
            text="0개",
            bg=_COLORS["card"],
            fg=_COLORS["text_muted"],
            font=("맑은 고딕", 9),
        )
        self.lbl_file_count.pack(side=tk.RIGHT)

        list_body = tk.Frame(list_inner, bg=_COLORS["card"])
        list_body.pack(fill=tk.X, padx=12, pady=(0, 8))

        self.lst_files = tk.Listbox(
            list_body,
            height=4,
            font=("맑은 고딕", 9),
            bg=_COLORS["ocr_tint"],
            fg=_COLORS["text"],
            selectbackground="#bfdbfe",
            selectforeground=_COLORS["text"],
            relief=tk.FLAT,
            highlightthickness=1,
            highlightbackground=_COLORS["card_border"],
            activestyle="none",
        )
        lst_scroll = ttk.Scrollbar(list_body, orient=tk.VERTICAL, command=self.lst_files.yview)
        self.lst_files.configure(yscrollcommand=lst_scroll.set)
        self.lst_files.pack(side=tk.LEFT, fill=tk.X, expand=True)
        lst_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        self.lst_files.insert(tk.END, "  이미지를 선택하면 목록에 추가됩니다.")
        self.lst_files.configure(state=tk.DISABLED)

    def _build_main_panels(self) -> None:
        container = tk.Frame(self.root, bg=_COLORS["bg"])
        container.pack(fill=tk.BOTH, expand=True, padx=24, pady=(0, 12))

        paned = ttk.PanedWindow(container, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True)

        # ── OCR 패널 ──
        ocr_outer, ocr_card = self._make_card(_COLORS["ocr_tint"], "OCR 추출 텍스트", "Google Vision API")
        paned.add(ocr_outer, weight=1)

        ocr_body = tk.Frame(ocr_card, bg=_COLORS["card"])
        ocr_body.pack(fill=tk.BOTH, expand=True, padx=16, pady=(0, 14))

        ocr_toolbar = tk.Frame(ocr_body, bg=_COLORS["card"])
        ocr_toolbar.pack(fill=tk.X, pady=(0, 8))

        self.btn_copy_ocr = ttk.Button(
            ocr_toolbar, text="복사", style="Ghost.TButton",
            command=self._copy_ocr, state=tk.DISABLED,
        )
        self.btn_copy_ocr.pack(side=tk.RIGHT)

        self.txt_extracted = self._make_text_widget(ocr_body, _COLORS["ocr_tint"])
        self.txt_extracted.insert(tk.END, "이미지를 선택하면 OCR 결과가 여기에 표시됩니다.\n(여러 장 선택 시 이미지별로 구분되어 표시됩니다.)")
        self.txt_extracted.configure(state=tk.DISABLED)

        # ── 검증 패널 ──
        verify_outer, verify_card = self._make_card(_COLORS["verify_tint"], "오탈자 검증 결과", "Gemini API")
        paned.add(verify_outer, weight=1)

        verify_body = tk.Frame(verify_card, bg=_COLORS["card"])
        verify_body.pack(fill=tk.BOTH, expand=True, padx=16, pady=(0, 14))

        # .env 설정 상태 표시
        api_frame = tk.Frame(
            verify_body,
            bg=_COLORS["accent_light"],
            highlightthickness=1,
            highlightbackground="#ddd6fe",
            padx=10,
            pady=8,
        )
        api_frame.pack(fill=tk.X, pady=(0, 10))

        api_title = tk.Frame(api_frame, bg=_COLORS["accent_light"])
        api_title.pack(fill=tk.X)
        tk.Label(
            api_title,
            text=".env 설정",
            bg=_COLORS["accent_light"],
            fg=_COLORS["accent"],
            font=("맑은 고딕", 9, "bold"),
        ).pack(side=tk.LEFT)
        tk.Label(
            api_title,
            text=os.path.basename(self._config["env_path"]),
            bg=_COLORS["accent_light"],
            fg=_COLORS["text_muted"],
            font=("맑은 고딕", 8),
        ).pack(side=tk.RIGHT)

        vision_ok = bool(self.client)
        gemini_ok = bool(self.gemini_api_key)
        env_ok = self._config["env_loaded"]

        status_lines = [
            f"환경파일: {'로드됨' if env_ok else '없음 (.env 생성 필요)'}",
            f"Vision API: {'준비됨' if vision_ok else '인증 실패'}",
            f"Gemini API: {'준비됨' if gemini_ok else 'GEMINI_API_KEY 없음'}",
            f"모델: {self.gemini_model}",
        ]
        self.lbl_env_status = tk.Label(
            api_frame,
            text="\n".join(status_lines),
            bg=_COLORS["accent_light"],
            fg=_COLORS["text_secondary"] if (env_ok and gemini_ok and vision_ok) else _COLORS["warning"],
            font=("맑은 고딕", 8),
            justify=tk.LEFT,
            anchor="w",
        )
        self.lbl_env_status.pack(fill=tk.X, pady=(6, 0))

        # 검증 상태 배지
        badge_row = tk.Frame(verify_body, bg=_COLORS["card"])
        badge_row.pack(fill=tk.X, pady=(0, 10))

        self.frm_verify_badge = tk.Frame(badge_row, bg=_COLORS["card_border"], padx=12, pady=8)
        self.frm_verify_badge.pack(fill=tk.X)

        self.lbl_verify_status = tk.Label(
            self.frm_verify_badge,
            text="⏳  검증 대기",
            bg=_COLORS["card_border"],
            fg=_COLORS["text_secondary"],
            font=("맑은 고딕", 10, "bold"),
            anchor="w",
        )
        self.lbl_verify_status.pack(side=tk.LEFT)

        self.lbl_verify_summary = tk.Label(
            self.frm_verify_badge,
            text="OCR 완료 후 자동으로 검증이 시작됩니다.",
            bg=_COLORS["card_border"],
            fg=_COLORS["text_muted"],
            font=("맑은 고딕", 9),
            anchor="e",
            wraplength=480,
            justify=tk.RIGHT,
        )
        self.lbl_verify_summary.pack(side=tk.RIGHT, fill=tk.X, expand=True)

        # 검증 결과 영역 (요약 테이블 + 상세 로그 세로 분할)
        result_paned = ttk.PanedWindow(verify_body, orient=tk.VERTICAL)
        result_paned.pack(fill=tk.BOTH, expand=True)

        tree_section = tk.Frame(result_paned, bg=_COLORS["card"])
        result_paned.add(tree_section, weight=1)

        tk.Label(
            tree_section,
            text="오류 요약",
            bg=_COLORS["card"],
            fg=_COLORS["text"],
            font=("맑은 고딕", 9, "bold"),
        ).pack(anchor="w", pady=(0, 4))

        tree_frame = tk.Frame(tree_section, bg=_COLORS["card_border"], highlightthickness=1,
                             highlightbackground=_COLORS["card_border"])
        tree_frame.pack(fill=tk.BOTH, expand=True)

        cols = ("line", "type", "message")
        self.tree_issues = ttk.Treeview(
            tree_frame, columns=cols, show="headings",
            style="Verify.Treeview", height=4,
        )
        headings = {
            "line": ("#", 36),
            "type": ("유형", 100),
            "message": ("오류 내용", 420),
        }
        for col, (text, width) in headings.items():
            self.tree_issues.heading(col, text=text)
            anchor = "center" if col == "line" else "w"
            self.tree_issues.column(col, width=width, anchor=anchor, stretch=(col == "message"))

        vsb = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.tree_issues.yview)
        self.tree_issues.configure(yscrollcommand=vsb.set)
        self.tree_issues.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)

        detail_section = tk.Frame(result_paned, bg=_COLORS["card"])
        result_paned.add(detail_section, weight=3)

        tk.Label(
            detail_section,
            text="검증 상세 로그",
            bg=_COLORS["card"],
            fg=_COLORS["text"],
            font=("맑은 고딕", 9, "bold"),
        ).pack(anchor="w", pady=(8, 4))

        self.txt_verify_detail = self._make_text_widget(detail_section, _COLORS["verify_tint"], height=14)
        self.txt_verify_detail.insert(
            tk.END,
            ".env의 GEMINI_API_KEY로 OCR 결과를 논리·정황·오탈자 기준으로 검증합니다.",
        )
        self.txt_verify_detail.configure(state=tk.DISABLED)

    def _make_card(self, accent_color: str, title: str, badge: str) -> tuple[tk.Frame, tk.Frame]:
        """PanedWindow용 outer 프레임과 콘텐츠용 inner 프레임을 반환한다."""
        outer = tk.Frame(bg=_COLORS["card_border"], highlightthickness=1,
                         highlightbackground=_COLORS["card_border"])
        inner = tk.Frame(outer, bg=_COLORS["card"])
        inner.pack(fill=tk.BOTH, expand=True, padx=1, pady=1)

        header = tk.Frame(inner, bg=_COLORS["card"])
        header.pack(fill=tk.X, padx=16, pady=(14, 0))

        accent_bar = tk.Frame(header, bg=accent_color, width=4, height=20)
        accent_bar.pack(side=tk.LEFT, padx=(0, 10))
        accent_bar.pack_propagate(False)

        tk.Label(header, text=title, bg=_COLORS["card"], fg=_COLORS["text"],
                 font=("맑은 고딕", 11, "bold")).pack(side=tk.LEFT)

        tk.Label(header, text=f"  {badge}", bg=_COLORS["card"], fg=_COLORS["text_muted"],
                 font=("맑은 고딕", 8)).pack(side=tk.LEFT)

        return outer, inner

    def _make_text_widget(self, parent, bg: str, height: int = 12) -> tk.Text:
        frame = tk.Frame(parent, bg=_COLORS["card_border"], highlightthickness=1,
                         highlightbackground=_COLORS["card_border"])
        frame.pack(fill=tk.BOTH, expand=True)

        txt = tk.Text(
            frame, wrap=tk.WORD, height=height,
            font=("맑은 고딕", 10), bg=bg, fg=_COLORS["text"],
            relief=tk.FLAT, padx=12, pady=10,
            insertbackground=_COLORS["primary"],
            selectbackground="#bfdbfe",
        )
        sb = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=txt.yview)
        txt.configure(yscrollcommand=sb.set)
        txt.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        return txt

    def _build_status_bar(self) -> None:
        bar = tk.Frame(self.root, bg=_COLORS["status_bar"])
        bar.pack(side=tk.BOTTOM, fill=tk.X)

        self.lbl_status = ttk.Label(bar, text="●  대기 중", style="Status.TLabel")
        self.lbl_status.pack(fill=tk.X)

    # ── UI 헬퍼 ──

    def _set_text(self, widget: tk.Text, content: str, readonly: bool = True) -> None:
        widget.configure(state=tk.NORMAL)
        widget.delete("1.0", tk.END)
        widget.insert(tk.END, content)
        widget.configure(state=tk.DISABLED if readonly else tk.NORMAL)

    def _set_status(self, text: str, color: str = "#cbd5e1") -> None:
        self.lbl_status.configure(text=f"●  {text}")
        style = ttk.Style()
        style.configure("Status.TLabel", foreground=color)

    def _is_busy(self) -> bool:
        return self._processing or self._verifying or self._automating

    def _set_busy(self, busy: bool) -> None:
        state = tk.DISABLED if busy else tk.NORMAL
        self.btn_select.configure(state=state)
        self.btn_auto.configure(state=state)
        clear_state = tk.NORMAL if (not busy and self._image_paths) else tk.DISABLED
        self.btn_clear_files.configure(state=clear_state)
        verify_state = tk.NORMAL if (not busy and self._ocr_text) else tk.DISABLED
        self.btn_verify.configure(state=verify_state)
        self.root.configure(cursor="watch" if busy else "")

    def _update_file_list_ui(self) -> None:
        self.lst_files.configure(state=tk.NORMAL)
        self.lst_files.delete(0, tk.END)

        if not self._image_paths:
            self.lst_files.insert(tk.END, "  이미지를 선택하면 목록에 추가됩니다.")
            self.lst_files.configure(state=tk.DISABLED)
            self.lbl_file_path.configure(text="📄  선택된 파일 없음", fg=_COLORS["text_secondary"])
            self.lbl_file_count.configure(text="0개")
            self.btn_clear_files.configure(state=tk.DISABLED)
            return

        for path in self._image_paths:
            self.lst_files.insert(tk.END, f"  {os.path.basename(path)}")

        count = len(self._image_paths)
        self.lbl_file_count.configure(text=f"{count}개")
        self.lbl_file_path.configure(
            text=f"📄  {count}개 이미지 (추가 선택 시 목록 하단에 이어 붙음)",
            fg=_COLORS["primary"],
        )
        if not self._is_busy():
            self.btn_clear_files.configure(state=tk.NORMAL)

    def _append_image_paths(self, new_paths: list[str]) -> list[str]:
        """목록에 새 경로를 추가하고, 실제로 추가된 경로만 반환한다 (중복 제외)."""
        existing = {os.path.normpath(p) for p in self._image_paths}
        added: list[str] = []
        for path in new_paths:
            normalized = os.path.normpath(path)
            if normalized in existing:
                continue
            existing.add(normalized)
            self._image_paths.append(path)
            added.append(path)
        return added

    def _clear_file_list(self) -> None:
        if self._is_busy():
            return
        self._image_paths = []
        self._ocr_text = ""
        self._ocr_results = []
        self._has_ocr_result = False
        self._update_file_list_ui()
        self._set_text(self.txt_extracted, "이미지를 선택하면 OCR 결과가 여기에 표시됩니다.\n(여러 장 선택 시 이미지별로 구분되어 표시됩니다.)")
        self.btn_copy_ocr.configure(state=tk.DISABLED)
        self._reset_verify_panel()
        self._update_step_indicator(0)
        self._set_status("대기 중")

    def _highlight_file_at(self, index: int) -> None:
        if 0 <= index < self.lst_files.size():
            self.lst_files.selection_clear(0, tk.END)
            self.lst_files.selection_set(index)
            self.lst_files.see(index)

    def _ocr_single_image(self, image_path: str) -> str:
        return ocr_image(self.client, image_path)

    def _reset_verify_panel(self) -> None:
        for item in self.tree_issues.get_children():
            self.tree_issues.delete(item)
        self.frm_verify_badge.configure(bg=_COLORS["card_border"])
        self.lbl_verify_status.configure(
            text="⏳  검증 대기", bg=_COLORS["card_border"], fg=_COLORS["text_secondary"],
        )
        self.lbl_verify_summary.configure(
            text=".env의 GEMINI_API_KEY로 검증을 실행할 수 있습니다.",
            bg=_COLORS["card_border"], fg=_COLORS["text_muted"],
        )
        self._set_text(
            self.txt_verify_detail,
            ".env의 GEMINI_API_KEY로 OCR 결과를 논리·정황·오탈자 기준으로 검증합니다.",
        )

    def _show_verify_result(self, result: dict) -> None:
        is_pass = result["is_pass"]
        bg = _COLORS["success_bg"] if is_pass else _COLORS["warning_bg"]
        color = _COLORS["success"] if is_pass else _COLORS["warning"]
        self.frm_verify_badge.configure(bg=bg)
        icon = "✓" if is_pass else "⚠"
        self.lbl_verify_status.configure(
            text=f"{icon}  {result['title']}",
            bg=bg, fg=color,
        )
        self.lbl_verify_summary.configure(
            text=result["summary"], bg=bg, fg=_COLORS["text_secondary"],
        )

        for item in self.tree_issues.get_children():
            self.tree_issues.delete(item)

        if not is_pass:
            issues = result.get("issues") or [{"type": "Gemini 검증", "message": result["detail"]}]
            for i, issue in enumerate(issues, 1):
                msg = issue.get("message", "")
                self.tree_issues.insert(
                    "",
                    tk.END,
                    values=(i, issue.get("type", "Gemini 검증"), msg),
                )

        self._set_text(self.txt_verify_detail, result["detail"])

    def _copy_ocr(self) -> None:
        content = self.txt_extracted.get("1.0", tk.END).strip()
        if content:
            self.root.clipboard_clear()
            self.root.clipboard_append(content)
            self._set_status("OCR 텍스트가 클립보드에 복사되었습니다.", _COLORS["success"])

    # ── OCR ──

    def _on_select_and_ocr(self) -> None:
        if self._is_busy():
            return
        if not self.client:
            messagebox.showerror("오류", "Vision API 클라이언트가 초기화되지 않았습니다.")
            return

        image_paths = filedialog.askopenfilenames(
            title="OCR 적용할 이미지 선택 (다중 선택 가능)",
            filetypes=[
                ("이미지 파일", "*.png *.jpg *.jpeg *.bmp *.gif *.tiff *.webp"),
                ("PNG", "*.png"), ("JPEG", "*.jpg *.jpeg"), ("모든 파일", "*.*"),
            ],
        )
        if not image_paths:
            return

        valid_paths, validation_errors = validate_image_files(list(image_paths))
        if validation_errors:
            messagebox.showwarning(
                "일부 파일 제외",
                "다음 파일은 처리에서 제외되었습니다:\n\n" + "\n".join(validation_errors),
            )
        if not valid_paths:
            messagebox.showerror("파일 오류", "처리 가능한 이미지가 없습니다.")
            return

        added_paths = self._append_image_paths(valid_paths)
        if not added_paths:
            messagebox.showinfo("알림", "선택한 이미지가 모두 이미 목록에 있습니다.")
            return

        append_results = self._has_ocr_result
        self._reset_verify_panel()
        self._update_file_list_ui()
        self._update_step_indicator(0)

        batch_count = len(added_paths)
        total_count = len(self._image_paths)
        list_offset = total_count - batch_count

        self._set_text(
            self.txt_extracted,
            f"OCR 분석 중… (0/{batch_count})",
            readonly=False,
        )
        self._processing = True
        self._set_busy(True)
        self._set_status(
            f"OCR 처리 중… 새 이미지 {batch_count}개 (전체 {total_count}개)",
            "#93c5fd",
        )
        self._update_step_indicator(1)

        threading.Thread(
            target=self._run_ocr_batch,
            args=(added_paths, list_offset, append_results),
            daemon=True,
        ).start()

    def _run_ocr_batch(
        self,
        image_paths: list[str],
        list_offset: int = 0,
        append_results: bool = False,
    ) -> None:
        total = len(image_paths)
        successes: list[tuple[str, str]] = []
        failures: list[str] = []

        try:
            for index, image_path in enumerate(image_paths):
                filename = os.path.basename(image_path)
                current = index + 1

                self.root.after(0, lambda i=list_offset + index: self._highlight_file_at(i))
                self.root.after(
                    0,
                    lambda c=current, t=total, fn=filename: self._set_status(
                        f"OCR 처리 중… ({c}/{t}) — {fn}", "#93c5fd",
                    ),
                )
                self.root.after(
                    0,
                    lambda c=current, t=total: self._set_text(
                        self.txt_extracted,
                        f"OCR 분석 중… ({c}/{t})\n잠시만 기다려 주세요.",
                        readonly=False,
                    ),
                )

                try:
                    text = self._ocr_single_image(image_path)
                    successes.append((filename, text))
                except Exception as e:
                    failures.append(f"{filename}: {e}")

            self.root.after(
                0,
                lambda: self._on_ocr_batch_complete(
                    successes, failures, total, append_results,
                ),
            )

        except Exception as e:
            self.root.after(0, lambda: self._on_ocr_error(str(e)))

    def _on_ocr_batch_complete(
        self,
        successes: list[tuple[str, str]],
        failures: list[str],
        total: int,
        append_results: bool = False,
    ) -> None:
        if not successes:
            fail_msg = "\n".join(failures) if failures else "알 수 없는 오류"
            self._on_ocr_error(f"모든 이미지 처리에 실패했습니다.\n\n{fail_msg}")
            return

        new_combined = combine_ocr_results(successes)
        if append_results and self._has_ocr_result:
            combined = self._ocr_text + "\n\n" + new_combined
            self._ocr_results.extend(successes)
        else:
            combined = new_combined
            self._ocr_results = list(successes)

        if failures:
            combined += "\n\n" + "─" * 36 + "\n⚠ 처리 실패 파일\n" + "─" * 36 + "\n"
            combined += "\n".join(failures)

        self._on_ocr_success(
            combined,
            success_count=len(successes),
            total=total,
            total_in_list=len(self._image_paths),
        )

        if failures:
            messagebox.showwarning(
                "일부 실패",
                f"{total}개 중 {len(successes)}개 성공, {len(failures)}개 실패했습니다.\n"
                "실패 목록은 OCR 결과 하단에 표시됩니다.",
            )

    def _on_ocr_success(
        self,
        text: str,
        success_count: int = 1,
        total: int = 1,
        total_in_list: int | None = None,
    ) -> None:
        self._processing = False
        self._ocr_text = text
        self._has_ocr_result = True
        self._set_text(self.txt_extracted, text)
        self.btn_copy_ocr.configure(state=tk.NORMAL)
        self._set_busy(False)
        list_total = total_in_list or total
        if total > 1 or (total_in_list and total_in_list > total):
            self._set_status(
                f"OCR 완료 ({success_count}/{total}장, 목록 {list_total}개) — 오탈자 검증 시작",
                _COLORS["success"],
            )
        else:
            self._set_status("OCR 완료 — 오탈자 검증 시작", _COLORS["success"])
        self._update_step_indicator(2)
        if self.gemini_api_key:
            self._start_verification(auto=True)
        else:
            self._set_status(
                "OCR 완료 — .env에 GEMINI_API_KEY를 설정한 뒤 오탈자 검증을 실행하세요.",
                _COLORS["success"],
            )
            self.lbl_verify_summary.configure(
                text=".env에 GEMINI_API_KEY를 설정한 뒤 ‘오탈자 검증’을 누르세요.",
                bg=_COLORS["card_border"],
                fg=_COLORS["text_muted"],
            )

    def _on_ocr_no_text(self) -> None:
        self._processing = False
        self._set_text(self.txt_extracted, "이미지에서 텍스트를 찾지 못했습니다.\n더 선명한 이미지를 사용해 보세요.")
        self._set_busy(False)
        self._set_status("OCR 결과 없음", _COLORS["warning"])
        self._update_step_indicator(0)
        messagebox.showwarning("결과 없음", "OCR 결과에서 텍스트를 추출하지 못했습니다.")

    def _on_ocr_error(self, message: str) -> None:
        self._processing = False
        self._set_text(self.txt_extracted, f"오류 발생:\n{message}")
        self._set_busy(False)
        self._set_status("OCR 오류", _COLORS["error"])
        self._update_step_indicator(0)
        messagebox.showerror("OCR 오류", message)

    # ── 오탈자 검증 (Gemini) ──

    def _on_verify(self) -> None:
        if self._is_busy() or not self._ocr_text:
            return
        if not self.gemini_api_key:
            messagebox.showwarning(
                "Gemini API 키 필요",
                f".env 파일에 GEMINI_API_KEY를 설정하세요.\n\n경로:\n{self._config['env_path']}",
            )
            return
        if not gemini_sdk_available():
            messagebox.showerror(
                "Gemini SDK 없음",
                "google-genai 패키지가 설치되지 않았습니다.\n\npip install google-genai",
            )
            return
        self._start_verification(auto=False)

    def _on_auto_verify(self) -> None:
        """네트워크 폴더 증분 복사 + OCR/AI 검증 자동화를 실행한다."""
        if self._is_busy():
            return
        if not self.gemini_api_key:
            messagebox.showwarning(
                "Gemini API 키 필요",
                f".env 파일에 GEMINI_API_KEY를 설정하세요.\n\n경로:\n{self._config['env_path']}",
            )
            return
        if not gemini_sdk_available():
            messagebox.showerror(
                "Gemini SDK 없음",
                "google-genai 패키지가 설치되지 않았습니다.\n\npip install google-genai",
            )
            return

        confirmed = messagebox.askyesno(
            "자동 검증",
            "현재 월과(있으면) 다음 월의 특판 주문서 폴더를 복사하고\n"
            "미검증 폴더에 대해 OCR·AI 검증을 실행할까요?\n\n"
            "예: 7월 실행 → 7월+8월 / 12월 실행 → 12월+다음 해 1월\n"
            "이미 완료된 폴더는 건너뛰고, 실패 항목만 재시도합니다.",
        )
        if not confirmed:
            return

        self._automating = True
        self._set_busy(True)
        self._update_step_indicator(2)
        self.frm_verify_badge.configure(bg="#ede9fe")
        self.lbl_verify_status.configure(
            text="🔄  자동 검증 중…", bg="#ede9fe", fg=_COLORS["accent"],
        )
        self.lbl_verify_summary.configure(
            text="네트워크 폴더 복사 및 OCR·AI 검증을 진행합니다.",
            bg="#ede9fe",
            fg=_COLORS["text_secondary"],
        )
        self._set_text(
            self.txt_verify_detail,
            "자동 검증을 시작합니다.\n로그가 아래에 표시됩니다.\n\n",
        )
        self._set_status("자동 검증 실행 중…", "#c4b5fd")
        threading.Thread(target=self._run_auto_verify, daemon=True).start()

    def _append_auto_log(self, line: str) -> None:
        def _append() -> None:
            self.txt_verify_detail.configure(state=tk.NORMAL)
            self.txt_verify_detail.insert(tk.END, line + "\n")
            self.txt_verify_detail.see(tk.END)
            self.txt_verify_detail.configure(state=tk.DISABLED)
            # 상태바에 최신 한 줄만 표시
            short = line.strip()
            if short:
                self._set_status(f"자동 검증 — {short[-80:]}", "#c4b5fd")

        self.root.after(0, _append)

    def _run_auto_verify(self) -> None:
        gui_handler: logging.Handler | None = None
        logger: logging.Logger | None = None
        try:
            config = order_auto.load_automation_config()
            logger = order_auto.configure_logging(config.log_dir)
            gui_handler = _GuiLogHandler(self._append_auto_log)
            gui_handler.setFormatter(
                logging.Formatter("%(asctime)s [%(levelname)s] %(message)s", "%H:%M:%S")
            )
            logger.addHandler(gui_handler)

            with order_auto.ProcessLock(config.lock_path):
                logger.info("GUI에서 특판 OCR 자동 검증을 시작했습니다.")
                exit_code = order_auto.run_automation(config, logger=logger)
                logger.info("자동 검증 종료 (코드=%d)", exit_code)

            self.root.after(0, lambda: self._on_auto_verify_done(exit_code, config))
        except order_auto.AlreadyRunningError as exc:
            self.root.after(0, lambda: self._on_auto_verify_error(str(exc), already_running=True))
        except Exception as exc:
            self.root.after(0, lambda e=exc: self._on_auto_verify_error(str(e)))
        finally:
            if logger is not None and gui_handler is not None:
                logger.removeHandler(gui_handler)
                gui_handler.close()

    def _on_auto_verify_done(self, exit_code: int, config) -> None:
        self._automating = False
        self._set_busy(False)

        tracking = (
            f"{config.target_root}\\(현재연도 주문서)\\(현재월)\\{config.tracking_filename}"
        )
        if exit_code == order_auto.EXIT_SUCCESS:
            bg, color, title = _COLORS["success_bg"], _COLORS["success"], "자동 검증 완료"
            summary = "신규·미완료 폴더 검증이 정상 완료되었습니다."
            status_color = _COLORS["success"]
        elif exit_code == order_auto.EXIT_PARTIAL_FAILURE:
            bg, color, title = _COLORS["warning_bg"], _COLORS["warning"], "부분 실패"
            summary = "일부 폴더 처리에 실패했습니다. 다음 실행 시 재시도됩니다."
            status_color = _COLORS["warning"]
        else:
            bg, color, title = _COLORS["error_bg"], _COLORS["error"], "자동 검증 실패"
            summary = f"초기화 또는 치명적 오류로 종료되었습니다. (코드={exit_code})"
            status_color = _COLORS["error"]

        self.frm_verify_badge.configure(bg=bg)
        self.lbl_verify_status.configure(text=f"{'✓' if exit_code == 0 else '⚠'}  {title}", bg=bg, fg=color)
        self.lbl_verify_summary.configure(text=summary, bg=bg, fg=_COLORS["text_secondary"])
        self._set_status(f"{title} — {summary}", status_color)

        detail = self.txt_verify_detail.get("1.0", tk.END).strip()
        detail += (
            f"\n\n── 결과 ──\n{summary}\n"
            f"종료 코드: {exit_code}\n"
            f"추적 Excel: {tracking}\n"
            f"로그 폴더: {config.log_dir}"
        )
        self._set_text(self.txt_verify_detail, detail)

        if exit_code == order_auto.EXIT_SUCCESS:
            messagebox.showinfo("자동 검증 완료", summary)
        elif exit_code == order_auto.EXIT_PARTIAL_FAILURE:
            messagebox.showwarning("자동 검증 부분 실패", summary)
        else:
            messagebox.showerror("자동 검증 실패", summary)

    def _on_auto_verify_error(self, message: str, already_running: bool = False) -> None:
        self._automating = False
        self._set_busy(False)
        title = "이미 실행 중" if already_running else "자동 검증 실패"
        bg = _COLORS["warning_bg"] if already_running else _COLORS["error_bg"]
        color = _COLORS["warning"] if already_running else _COLORS["error"]
        self.frm_verify_badge.configure(bg=bg)
        self.lbl_verify_status.configure(text=f"⚠  {title}", bg=bg, fg=color)
        self.lbl_verify_summary.configure(text=message, bg=bg, fg=_COLORS["text_secondary"])
        self._set_status(f"{title} — {message}", color)
        detail = self.txt_verify_detail.get("1.0", tk.END).strip()
        self._set_text(self.txt_verify_detail, f"{detail}\n\n── 오류 ──\n{message}")
        if already_running:
            messagebox.showwarning(title, message)
        else:
            messagebox.showerror(title, message)

    def _start_verification(self, auto: bool = False) -> None:
        if not gemini_sdk_available():
            self._on_verify_error("google-genai 패키지가 설치되지 않았습니다. pip install google-genai를 실행하세요.")
            return
        if not self.gemini_api_key:
            self._on_verify_error(f".env에 GEMINI_API_KEY가 없습니다.\n{self._config['env_path']}")
            return

        self._verifying = True
        self._set_busy(True)
        self._update_step_indicator(2)

        self.frm_verify_badge.configure(bg="#ede9fe")
        self.lbl_verify_status.configure(
            text="🔄  검증 중…", bg="#ede9fe", fg=_COLORS["accent"],
        )
        self.lbl_verify_summary.configure(
            text="Gemini API로 오탈자를 분석하고 있습니다." if not auto else "OCR 완료 — 자동 검증 진행 중…",
            bg="#ede9fe", fg=_COLORS["text_secondary"],
        )
        self._set_text(self.txt_verify_detail, "검증 API 호출 중…\n잠시만 기다려 주세요.")
        self._set_status("오탈자 검증 중…", "#c4b5fd")

        threading.Thread(target=self._run_verification, daemon=True).start()

    def _run_verification(self) -> None:
        try:
            api_key = self.gemini_api_key
            model = self.gemini_model or DEFAULT_GEMINI_MODEL
            if not api_key:
                raise ValueError(".env에 GEMINI_API_KEY가 설정되지 않았습니다.")

            documents = list(self._ocr_results)
            if not documents and self._ocr_text:
                documents = split_ocr_documents(self._ocr_text)
            if not documents:
                raise ValueError("검증할 OCR 결과가 없습니다.")

            client = create_gemini_client(api_key)
            used_model = model
            all_issues: list[dict] = []
            detail_parts: list[str] = []
            pass_count = 0
            total = len(documents)

            for index, (filename, text) in enumerate(documents):
                current = index + 1
                self.root.after(
                    0,
                    lambda c=current, t=total, fn=filename: self._set_status(
                        f"오탈자 검증 중… ({c}/{t}) — {fn}", "#c4b5fd",
                    ),
                )
                self.root.after(
                    0,
                    lambda c=current, t=total, fn=filename: self._set_text(
                        self.txt_verify_detail,
                        f"Gemini API 호출 중… ({c}/{t})\n📄 {fn}",
                    ),
                )

                response_text, used_model = call_gemini_verify(
                    client,
                    used_model,
                    build_gemini_prompt(text, document_name=filename),
                )
                parsed = parse_gemini_result(response_text)
                if parsed["is_pass"]:
                    pass_count += 1
                    detail_parts.append(f"📄 {filename}\nPASS")
                    continue

                detail_parts.append(f"📄 {filename}\n{parsed['detail']}")
                for issue in parsed.get("issues") or []:
                    message = issue.get("message", parsed["detail"])
                    all_issues.append({
                        "type": issue.get("type", "Gemini 검증"),
                        "message": f"[{filename}] {message}",
                    })

            result = merge_verify_results(total, pass_count, all_issues, detail_parts)
            if used_model != normalize_model_name(model):
                result["summary"] += f" (모델 자동 전환: {used_model})"
            self.root.after(0, lambda: self._on_verify_success(result, used_model))
        except Exception as e:
            summary, detail = format_verify_error(e)
            self.root.after(0, lambda s=summary, d=detail: self._on_verify_error(s, d))

    def _on_verify_success(self, result: dict, used_model: str | None = None) -> None:
        self._verifying = False
        self._set_busy(False)
        self._show_verify_result(result)
        color = _COLORS["success"] if result["is_pass"] else _COLORS["warning"]
        status = f"검증 완료 — {result['summary']}"
        if used_model:
            status += f" [{used_model}]"
        self._set_status(status, color)

    def _on_verify_error(self, summary: str, detail: str | None = None) -> None:
        self._verifying = False
        self._set_busy(False)
        full_detail = detail or summary

        self.frm_verify_badge.configure(bg=_COLORS["error_bg"])
        self.lbl_verify_status.configure(text="✕  검증 실패", bg=_COLORS["error_bg"], fg=_COLORS["error"])
        self.lbl_verify_summary.configure(
            text=summary,
            bg=_COLORS["error_bg"],
            fg=_COLORS["text_secondary"],
            wraplength=420,
            justify=tk.LEFT,
        )
        self._set_text(self.txt_verify_detail, full_detail)
        self._set_status(f"검증 오류 — {summary}", _COLORS["error"])
        messagebox.showerror("검증 실패", f"{summary}\n\n자세한 내용은 오른쪽 상세 영역을 확인하세요.")


if __name__ == "__main__":
    root = tk.Tk()
    VisionOcrApp(root)
    root.mainloop()
