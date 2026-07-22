"""특판 주문서 폴더를 복사하고 OCR·Gemini 검증 결과를 추적하는 무인 진입점."""

from __future__ import annotations

import logging
import os
import re
import shutil
import sys
import tempfile
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Callable

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

try:
    from .ocr_core import (
        build_gemini_prompt,
        call_gemini_verify,
        create_gemini_client,
        create_vision_client,
        load_config,
        ocr_image,
        parse_gemini_result,
        setup_credentials,
    )
except ImportError:
    from ocr_core import (
        build_gemini_prompt,
        call_gemini_verify,
        create_gemini_client,
        create_vision_client,
        load_config,
        ocr_image,
        parse_gemini_result,
        setup_credentials,
    )


DEFAULT_SOURCE_ROOT = Path(r"\\192.168.0.196\마케팅부\특판주문서\우산")
DEFAULT_TARGET_ROOT = Path(
    r"\\192.168.0.196\마케팅부\특판주문서\특판주문서(AI검증 완료)\우산"
)
DEFAULT_TRACKING_FILENAME = "AI검증결과.xlsx"

EXIT_SUCCESS = 0
EXIT_PARTIAL_FAILURE = 1
EXIT_INITIALIZATION_FAILURE = 2
EXIT_ALREADY_RUNNING = 3

HEADER_TIME = "검증 시간"
HEADER_FOLDER = "폴더명"
HEADER_OCR = "OCR TEXT"
HEADER_STATUS = "PASS/ERROR"
HEADER_REASON = "ERROR 사유"
RETRY_MARKER = "처리 실패"
IMAGE_EXTENSIONS = {".jpg", ".jpeg"}
COL_TIME = 1
COL_FOLDER = 2
COL_OCR = 3
COL_STATUS = 4
COL_REASON = 5
TIME_FORMAT = "%Y-%m-%d %H:%M:%S"

OcrFunction = Callable[[object, str], str]
VerifyFunction = Callable[[object, str, str], tuple[str, str]]


@dataclass(frozen=True)
class FolderVerifyResult:
    ocr_text: str
    status: str
    reason: str
    failed: bool


@dataclass(frozen=True)
class AutomationConfig:
    source_root: Path
    target_root: Path
    tracking_filename: str
    log_dir: Path
    lock_path: Path
    vision_credentials: str
    gemini_api_key: str
    gemini_model: str


class AlreadyRunningError(RuntimeError):
    """다른 자동화 프로세스가 잠금을 보유하고 있음."""


class ProcessLock:
    """프로세스가 비정상 종료되어도 OS가 해제하는 단일 실행 잠금."""

    def __init__(self, path: Path):
        self.path = path
        self._file = None

    def __enter__(self) -> "ProcessLock":
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self._file = self.path.open("a+b")
        self._file.seek(0)
        try:
            if os.name == "nt":
                import msvcrt

                msvcrt.locking(self._file.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl

                fcntl.flock(self._file.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        except (OSError, BlockingIOError) as exc:
            self._file.close()
            self._file = None
            raise AlreadyRunningError(f"이미 실행 중입니다: {self.path}") from exc

        self._file.seek(0)
        self._file.truncate()
        metadata = f"{os.getpid()}\n{datetime.now().isoformat()}\n".encode("utf-8")
        self._file.write(metadata)
        self._file.flush()
        return self

    def __exit__(self, exc_type, exc_value, traceback) -> None:
        if self._file is None:
            return
        try:
            self._file.seek(0)
            if os.name == "nt":
                import msvcrt

                msvcrt.locking(self._file.fileno(), msvcrt.LK_UNLCK, 1)
            else:
                import fcntl

                fcntl.flock(self._file.fileno(), fcntl.LOCK_UN)
        finally:
            self._file.close()
            self._file = None
            try:
                self.path.unlink()
            except OSError:
                pass


class TrackingWorkbook:
    """검증 시간·폴더명·OCR·판정·사유를 관리하는 원자적 저장 Excel."""

    def __init__(self, path: Path):
        self.path = path
        if path.exists():
            self.workbook = load_workbook(path)
            self.sheet = self.workbook.active
        else:
            self.workbook = Workbook()
            self.sheet = self.workbook.active
            self.sheet.title = "AI검증결과"

        self._ensure_layout()
        self._rows = self._index_rows()
        self._apply_column_widths()

    def _header_values(self) -> list[str]:
        return [
            "" if self.sheet.cell(1, col).value is None else str(self.sheet.cell(1, col).value).strip()
            for col in range(1, 6)
        ]

    def _ensure_layout(self) -> None:
        """구형 2·3열 시트를 5열(시간/폴더/OCR/상태/사유)로 맞춘다."""
        headers = self._header_values()
        already_new = (
            headers[0] == HEADER_TIME
            and headers[1] == HEADER_FOLDER
            and headers[2] == HEADER_OCR
            and headers[3] == HEADER_STATUS
        )
        if already_new:
            self.sheet.cell(1, COL_REASON, HEADER_REASON)
        elif headers[0] == HEADER_TIME and headers[1] == HEADER_FOLDER:
            # 구형 3열: 시간 / 폴더 / 결과
            legacy_results: list[tuple[int, str]] = []
            for row in range(2, self.sheet.max_row + 1):
                legacy_results.append(
                    (row, "" if self.sheet.cell(row, 3).value is None else str(self.sheet.cell(row, 3).value))
                )
            self.sheet.cell(1, COL_OCR, HEADER_OCR)
            self.sheet.cell(1, COL_STATUS, HEADER_STATUS)
            self.sheet.cell(1, COL_REASON, HEADER_REASON)
            for row, legacy in legacy_results:
                status, reason = _split_legacy_result(legacy)
                self.sheet.cell(row, COL_OCR, "")
                self.sheet.cell(row, COL_STATUS, status)
                self.sheet.cell(row, COL_REASON, reason)
        elif headers[0] == HEADER_FOLDER:
            # 구형 2열: 폴더 / 결과
            self.sheet.insert_cols(1)
            legacy_results: list[tuple[int, str]] = []
            for row in range(2, self.sheet.max_row + 1):
                legacy_results.append(
                    (row, "" if self.sheet.cell(row, 3).value is None else str(self.sheet.cell(row, 3).value))
                )
            self.sheet.cell(1, COL_TIME, HEADER_TIME)
            self.sheet.cell(1, COL_FOLDER, HEADER_FOLDER)
            self.sheet.cell(1, COL_OCR, HEADER_OCR)
            self.sheet.cell(1, COL_STATUS, HEADER_STATUS)
            self.sheet.cell(1, COL_REASON, HEADER_REASON)
            for row, legacy in legacy_results:
                status, reason = _split_legacy_result(legacy)
                self.sheet.cell(row, COL_OCR, "")
                self.sheet.cell(row, COL_STATUS, status)
                self.sheet.cell(row, COL_REASON, reason)
        else:
            self.sheet.cell(1, COL_TIME, HEADER_TIME)
            self.sheet.cell(1, COL_FOLDER, HEADER_FOLDER)
            self.sheet.cell(1, COL_OCR, HEADER_OCR)
            self.sheet.cell(1, COL_STATUS, HEADER_STATUS)
            self.sheet.cell(1, COL_REASON, HEADER_REASON)

        if self.sheet.max_column > 5:
            self.sheet.delete_cols(6, self.sheet.max_column - 5)

        for row in range(2, self.sheet.max_row + 1):
            for col in (COL_OCR, COL_REASON):
                cell = self.sheet.cell(row, col)
                if cell.value is not None:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")

    def _apply_column_widths(self) -> None:
        widths = {
            COL_TIME: 20,
            COL_FOLDER: 36,
            COL_OCR: 50,
            COL_STATUS: 12,
            COL_REASON: 55,
        }
        for col, width in widths.items():
            self.sheet.column_dimensions[get_column_letter(col)].width = width

    def _index_rows(self) -> dict[str, int]:
        rows: dict[str, int] = {}
        for row in range(2, self.sheet.max_row + 1):
            value = self.sheet.cell(row, COL_FOLDER).value
            if value is not None and str(value).strip():
                rows.setdefault(str(value).strip(), row)
        return rows

    def contains(self, folder_name: str) -> bool:
        return folder_name in self._rows

    def add_pending(self, folder_name: str) -> None:
        if self.contains(folder_name):
            return
        row = self.sheet.max_row + 1
        self.sheet.cell(row, COL_TIME, "")
        self.sheet.cell(row, COL_FOLDER, folder_name)
        for col in (COL_OCR, COL_STATUS, COL_REASON):
            cell = self.sheet.cell(row, col, "")
            if col in (COL_OCR, COL_REASON):
                cell.alignment = Alignment(wrap_text=True, vertical="top")
        self._rows[folder_name] = row

    def pending_folders(self) -> list[str]:
        pending: list[str] = []
        for folder_name, row in self._rows.items():
            status_raw = self.sheet.cell(row, COL_STATUS).value
            reason_raw = self.sheet.cell(row, COL_REASON).value
            status = "" if status_raw is None else str(status_raw).strip()
            reason = "" if reason_raw is None else str(reason_raw)
            if not status or RETRY_MARKER in status or RETRY_MARKER in reason:
                pending.append(folder_name)
        return pending

    def set_result(
        self,
        folder_name: str,
        *,
        ocr_text: str = "",
        status: str = "",
        reason: str = "",
        verified_at: datetime | None = None,
    ) -> None:
        row = self._rows[folder_name]
        stamp = verified_at or datetime.now()
        self.sheet.cell(row, COL_TIME, stamp.strftime(TIME_FORMAT))

        ocr_value = str(ocr_text).replace("\r\n", "\n").replace("\r", "\n")
        reason_value = str(reason).replace("\r\n", "\n").replace("\r", "\n")
        status_value = str(status).strip()

        ocr_cell = self.sheet.cell(row, COL_OCR, ocr_value)
        ocr_cell.alignment = Alignment(wrap_text=True, vertical="top")
        self.sheet.cell(row, COL_STATUS, status_value)
        reason_cell = self.sheet.cell(row, COL_REASON, reason_value)
        reason_cell.alignment = Alignment(wrap_text=True, vertical="top")

        line_count = max(
            1,
            ocr_value.count("\n") + 1,
            reason_value.count("\n") + 1,
        )
        self.sheet.row_dimensions[row].height = max(18, min(220, 14 * line_count))

    def save_atomic(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        fd, temp_name = tempfile.mkstemp(
            prefix=f".{self.path.stem}-",
            suffix=self.path.suffix,
            dir=self.path.parent,
        )
        os.close(fd)
        temp_path = Path(temp_name)
        try:
            self.workbook.save(temp_path)
            os.replace(temp_path, self.path)
        finally:
            if temp_path.exists():
                temp_path.unlink()


def _split_legacy_result(legacy: str) -> tuple[str, str]:
    """구형 단일 결과 셀을 (상태, 사유)로 분리한다."""
    text = (legacy or "").strip()
    if not text:
        return "", ""
    if RETRY_MARKER in text:
        return RETRY_MARKER, text
    upper = text.upper()
    if upper == "PASS" or (upper.startswith("PASS") and "ERROR" not in upper):
        return "PASS", ""
    if "ERROR" in upper:
        return "ERROR", text
    return "ERROR", text


def _normalize_reason_line(verdict: str) -> str:
    text = verdict.strip()
    if text.upper().startswith("ERROR -"):
        return text[8:].strip()
    if text.upper().startswith("ERROR"):
        return text[5:].strip(" -:\n")
    if text.startswith(RETRY_MARKER):
        return text
    return text


def summarize_folder_verification(
    image_items: list[tuple[str, str, str]],
) -> FolderVerifyResult:
    """
    이미지별 (파일명, OCR텍스트, 판정문)을 폴더 단위 엑셀 값으로 합친다.
    판정문은 PASS / ERROR... / 처리 실패 - ...
    """
    if not image_items:
        return FolderVerifyResult(
            ocr_text="",
            status=RETRY_MARKER,
            reason="JPG/JPEG 이미지 없음",
            failed=True,
        )

    ocr_blocks: list[str] = []
    reasons: list[str] = []
    has_error = False
    has_failure = False
    multi = len(image_items) > 1

    for index, (filename, ocr_text, verdict) in enumerate(image_items, start=1):
        label = f"■ 이미지 {index} ({filename})" if multi else ""
        body = (ocr_text or "").strip()
        if label:
            ocr_blocks.append(f"{label}\n{body}" if body else label)
        elif body:
            ocr_blocks.append(body)

        verdict_stripped = (verdict or "").strip()
        if not verdict_stripped:
            continue
        if RETRY_MARKER in verdict_stripped:
            has_failure = True
            reason = _normalize_reason_line(verdict_stripped)
            reasons.append(f"{label}\n{reason}".strip() if label else reason)
        elif verdict_stripped.upper() == "PASS":
            continue
        else:
            has_error = True
            reason = _normalize_reason_line(verdict_stripped)
            reasons.append(f"{label}\n{reason}".strip() if label else reason)

    if has_failure:
        status = RETRY_MARKER
    elif has_error:
        status = "ERROR"
    else:
        status = "PASS"

    return FolderVerifyResult(
        ocr_text="\n\n".join(ocr_blocks),
        status=status,
        reason="\n\n".join(reasons),
        failed=has_failure,
    )


def load_automation_config() -> AutomationConfig:
    """ocr_core 설정을 로드한 뒤 자동화 전용 환경변수를 적용한다."""
    core_config = load_config()
    app_dir = Path(__file__).resolve().parent
    source = Path(os.getenv("ORDER_SOURCE_ROOT", str(DEFAULT_SOURCE_ROOT)).strip())
    target = Path(os.getenv("ORDER_TARGET_ROOT", str(DEFAULT_TARGET_ROOT)).strip())
    tracking_filename = (
        os.getenv("ORDER_TRACKING_FILENAME", DEFAULT_TRACKING_FILENAME).strip()
        or DEFAULT_TRACKING_FILENAME
    )
    if Path(tracking_filename).name != tracking_filename:
        raise ValueError("ORDER_TRACKING_FILENAME에는 파일명만 지정해야 합니다.")

    log_dir = Path(os.getenv("ORDER_LOG_DIR", str(app_dir / "logs")).strip())
    lock_path = Path(
        os.getenv("ORDER_LOCK_PATH", str(app_dir / "order_automation.lock")).strip()
    )
    return AutomationConfig(
        source_root=source,
        target_root=target,
        tracking_filename=tracking_filename,
        log_dir=log_dir,
        lock_path=lock_path,
        vision_credentials=core_config["vision_credentials"],
        gemini_api_key=core_config["gemini_api_key"],
        gemini_model=core_config["gemini_model"],
    )


def configure_logging(log_dir: Path, today: date | None = None) -> logging.Logger:
    log_dir.mkdir(parents=True, exist_ok=True)
    current = today or date.today()
    log_path = log_dir / f"order_automation_{current:%Y%m%d}.log"
    logger = logging.getLogger("order_automation")
    logger.setLevel(logging.INFO)
    logger.propagate = False
    for handler in list(logger.handlers):
        handler.close()
        logger.removeHandler(handler)

    formatter = logging.Formatter(
        "%(asctime)s [%(levelname)s] %(message)s", datefmt="%Y-%m-%d %H:%M:%S"
    )
    file_handler = logging.FileHandler(log_path, encoding="utf-8")
    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)
    stream_handler = logging.StreamHandler()
    stream_handler.setFormatter(formatter)
    logger.addHandler(stream_handler)
    return logger


def _fuzzy_name(value: str) -> str:
    return re.sub(r"\s+", "", value).casefold()


def find_fuzzy_child(parent: Path, expected_name: str) -> Path | None:
    """공백 차이를 무시해 직계 하위 폴더 하나를 찾는다."""
    expected = _fuzzy_name(expected_name)
    matches = sorted(
        (
            child
            for child in parent.iterdir()
            if child.is_dir() and _fuzzy_name(child.name) == expected
        ),
        key=lambda path: path.name.casefold(),
    )
    if len(matches) > 1:
        names = ", ".join(path.name for path in matches)
        raise RuntimeError(f"폴더 후보가 여러 개입니다 ({expected_name}): {names}")
    return matches[0] if matches else None


def _year_folder_name(year: int) -> str:
    return f"{year % 100:02d}년 주문서"


def _month_folder_name(month: int) -> str:
    return f"{month}월"


def next_month_date(current: date) -> date:
    """다음 달의 1일을 반환한다. 12월이면 다음 해 1월."""
    if current.month == 12:
        return date(current.year + 1, 1, 1)
    return date(current.year, current.month + 1, 1)


def resolve_month_folders(
    source_root: Path,
    target_root: Path,
    current: date | None = None,
    *,
    required: bool = True,
) -> tuple[Path, Path] | None:
    """지정 연·월의 원본을 탐색하고 대상 폴더를 생성한다.

    required=False 이고 원본이 없으면 None을 반환한다.
    """
    current = current or date.today()
    year_name = _year_folder_name(current.year)
    month_name = _month_folder_name(current.month)

    if not source_root.is_dir():
        if required:
            raise FileNotFoundError(f"원본 루트에 접근할 수 없습니다: {source_root}")
        return None

    source_year = find_fuzzy_child(source_root, year_name)
    if source_year is None:
        if required:
            raise FileNotFoundError(f"원본 연도 폴더를 찾을 수 없습니다: {year_name}")
        return None
    source_month = find_fuzzy_child(source_year, month_name)
    if source_month is None:
        if required:
            raise FileNotFoundError(f"원본 월 폴더를 찾을 수 없습니다: {month_name}")
        return None

    target_root.mkdir(parents=True, exist_ok=True)
    target_year = find_fuzzy_child(target_root, year_name)
    if target_year is None:
        target_year = target_root / year_name
        target_year.mkdir()
    target_month = find_fuzzy_child(target_year, month_name)
    if target_month is None:
        target_month = target_year / month_name
        target_month.mkdir()
    return source_month, target_month


def resolve_work_months(
    source_root: Path, target_root: Path, current: date | None = None
) -> list[tuple[Path, Path, str]]:
    """현재 월(필수) + 다음 월(있으면) 작업 대상을 반환한다.

    예: 2026-07 → 26년/7월 + (있으면) 26년/8월
        2026-12 → 26년/12월 + (있으면) 27년/1월
    """
    current = current or date.today()
    pairs: list[tuple[Path, Path, str]] = []

    current_pair = resolve_month_folders(
        source_root, target_root, current, required=True
    )
    assert current_pair is not None
    current_label = f"{_year_folder_name(current.year)}/{_month_folder_name(current.month)}"
    pairs.append((current_pair[0], current_pair[1], current_label))

    following = next_month_date(current)
    next_pair = resolve_month_folders(
        source_root, target_root, following, required=False
    )
    if next_pair is not None:
        next_label = (
            f"{_year_folder_name(following.year)}/{_month_folder_name(following.month)}"
        )
        pairs.append((next_pair[0], next_pair[1], next_label))
    return pairs


def copy_folder_atomic(source: Path, destination: Path) -> bool:
    """임시 디렉터리로 전체 복사 후 목적지 이름으로 확정한다."""
    if destination.exists():
        if not destination.is_dir():
            raise FileExistsError(f"대상 경로가 폴더가 아닙니다: {destination}")
        return False

    temp_path = Path(
        tempfile.mkdtemp(prefix=f".{destination.name}-copy-", dir=destination.parent)
    )
    try:
        temp_path.rmdir()
        shutil.copytree(source, temp_path)
        os.replace(temp_path, destination)
        return True
    finally:
        if temp_path.exists():
            shutil.rmtree(temp_path, ignore_errors=True)


def discover_jpeg_files(folder: Path) -> list[Path]:
    return sorted(
        (
            path
            for path in folder.rglob("*")
            if path.is_file() and path.suffix.casefold() in IMAGE_EXTENSIONS
        ),
        key=lambda path: str(path.relative_to(folder)).casefold(),
    )


def _one_line_error(error: Exception) -> str:
    text = " ".join(str(error).split())
    return text[:500] if text else error.__class__.__name__


def process_folder(
    folder: Path,
    vision_client: object,
    gemini_client: object,
    model: str,
    *,
    ocr_func: OcrFunction = ocr_image,
    verify_func: VerifyFunction = call_gemini_verify,
    logger: logging.Logger | None = None,
) -> FolderVerifyResult:
    """폴더의 JPEG를 이미지별로 검증한다."""
    log = logger or logging.getLogger("order_automation")
    if not folder.is_dir():
        reason = f"대상 폴더 없음: {folder}"
        log.error("폴더 검증 실패 — %s", reason)
        return FolderVerifyResult("", RETRY_MARKER, reason, True)
    images = discover_jpeg_files(folder)
    if not images:
        reason = "JPG/JPEG 이미지 없음"
        log.error("폴더 검증 실패 (%s) — %s", folder.name, reason)
        return FolderVerifyResult("", RETRY_MARKER, reason, True)

    image_items: list[tuple[str, str, str]] = []
    used_model = model
    for image_path in images:
        filename = image_path.name
        try:
            extracted_text = ocr_func(vision_client, str(image_path))
            prompt = build_gemini_prompt(extracted_text, document_name=filename)
            response_text, used_model = verify_func(
                gemini_client, used_model, prompt
            )
            parsed = parse_gemini_result(response_text)
            verdict = "PASS" if parsed["is_pass"] else parsed["detail"]
            image_items.append((filename, extracted_text, verdict))
            if parsed["is_pass"]:
                log.info("이미지 검증 PASS — %s / %s", folder.name, filename)
            else:
                log.warning(
                    "이미지 검증 ERROR — %s / %s\n%s",
                    folder.name,
                    filename,
                    verdict,
                )
        except Exception as exc:
            reason = _one_line_error(exc)
            image_items.append((filename, "", f"{RETRY_MARKER} - {reason}"))
            log.error(
                "이미지 처리 실패 — %s / %s — 원인: %s",
                folder.name,
                filename,
                reason,
            )

    return summarize_folder_verification(image_items)


def _initialize_api_clients(config: AutomationConfig) -> tuple[object, object]:
    ok, message = setup_credentials(config.vision_credentials)
    if not ok:
        raise RuntimeError(message)
    if not config.gemini_api_key:
        raise RuntimeError(".env에 GEMINI_API_KEY가 없습니다.")
    return create_vision_client(), create_gemini_client(config.gemini_api_key)


def _process_one_month(
    *,
    source_month: Path,
    target_month: Path,
    month_label: str,
    config: AutomationConfig,
    logger: logging.Logger,
    vision_client: object | None,
    gemini_client: object | None,
    ocr_func: OcrFunction,
    verify_func: VerifyFunction,
    client_factory: Callable[[AutomationConfig], tuple[object, object]],
) -> tuple[int, object | None, object | None]:
    """
    한 달 폴더를 복사·검증한다.
    반환: (종료코드 후보 EXIT_SUCCESS|PARTIAL|INIT, vision, gemini)
    INIT는 이 월에서 치명적일 때만 쓰이며, 호출측에서 전체 실패로 올릴 수 있다.
    """
    logger.info("월 작업 시작: %s", month_label)
    try:
        tracker = TrackingWorkbook(target_month / config.tracking_filename)
        source_folders = sorted(
            (path for path in source_month.iterdir() if path.is_dir()),
            key=lambda path: path.name.casefold(),
        )
    except Exception:
        logger.exception("월 폴더 또는 추적 파일 초기화/목록 조회 실패: %s", month_label)
        return EXIT_INITIALIZATION_FAILURE, vision_client, gemini_client

    partial_failure = False
    for source_folder in source_folders:
        if tracker.contains(source_folder.name):
            continue
        try:
            copied = copy_folder_atomic(
                source_folder, target_month / source_folder.name
            )
            logger.info(
                "[%s] %s 폴더: %s",
                month_label,
                "신규 복사" if copied else "기존 대상 재사용",
                source_folder.name,
            )
            tracker.add_pending(source_folder.name)
            tracker.save_atomic()
        except Exception:
            partial_failure = True
            logger.exception(
                "[%s] 폴더 복사 또는 대기 상태 저장 실패: %s",
                month_label,
                source_folder.name,
            )

    pending = tracker.pending_folders()
    if not pending:
        logger.info("[%s] 처리할 폴더가 없습니다.", month_label)
        code = EXIT_PARTIAL_FAILURE if partial_failure else EXIT_SUCCESS
        return code, vision_client, gemini_client

    if vision_client is None or gemini_client is None:
        try:
            vision_client, gemini_client = client_factory(config)
        except Exception:
            logger.exception("OCR/Gemini 클라이언트 초기화 실패")
            return EXIT_INITIALIZATION_FAILURE, vision_client, gemini_client

    for folder_name in pending:
        try:
            folder_result = process_folder(
                target_month / folder_name,
                vision_client,
                gemini_client,
                config.gemini_model,
                ocr_func=ocr_func,
                verify_func=verify_func,
                logger=logger,
            )
            tracker.set_result(
                folder_name,
                ocr_text=folder_result.ocr_text,
                status=folder_result.status,
                reason=folder_result.reason,
            )
            tracker.save_atomic()
            partial_failure = partial_failure or folder_result.failed
            if folder_result.failed:
                logger.error(
                    "[%s] 폴더 검증 실패(다음 실행 재시도): %s\n원인:\n%s",
                    month_label,
                    folder_name,
                    folder_result.reason or folder_result.status,
                )
            elif folder_result.status == "ERROR":
                logger.warning(
                    "[%s] 폴더 검증 ERROR: %s\n사유:\n%s",
                    month_label,
                    folder_name,
                    folder_result.reason,
                )
            else:
                logger.info("[%s] 폴더 검증 완료: %s", month_label, folder_name)
        except Exception as exc:
            partial_failure = True
            reason = _one_line_error(exc)
            logger.exception(
                "[%s] 폴더 검증 또는 결과 저장 실패: %s — 원인: %s",
                month_label,
                folder_name,
                reason,
            )
            try:
                tracker.set_result(
                    folder_name,
                    ocr_text="",
                    status=RETRY_MARKER,
                    reason=reason,
                )
                tracker.save_atomic()
            except Exception as save_exc:
                logger.exception(
                    "[%s] 처리 실패 상태 저장도 실패: %s — 원인: %s",
                    month_label,
                    folder_name,
                    _one_line_error(save_exc),
                )

    logger.info("월 작업 종료: %s", month_label)
    code = EXIT_PARTIAL_FAILURE if partial_failure else EXIT_SUCCESS
    return code, vision_client, gemini_client


def run_automation(
    config: AutomationConfig,
    *,
    current: date | None = None,
    logger: logging.Logger | None = None,
    client_factory: Callable[[AutomationConfig], tuple[object, object]] = _initialize_api_clients,
    ocr_func: OcrFunction = ocr_image,
    verify_func: VerifyFunction = call_gemini_verify,
) -> int:
    """현재 월 + (있으면) 다음 월을 복사·재개·검증한다."""
    logger = logger or configure_logging(config.log_dir, current)
    try:
        work_months = resolve_work_months(
            config.source_root, config.target_root, current
        )
    except Exception:
        logger.exception("월 폴더 초기화 실패")
        return EXIT_INITIALIZATION_FAILURE

    labels = [label for _, _, label in work_months]
    logger.info("작업 대상 월: %s", ", ".join(labels))
    if len(work_months) == 1:
        following = next_month_date(current or date.today())
        logger.info(
            "다음 월(%s/%s) 원본 폴더가 없어 현재 월만 처리합니다.",
            _year_folder_name(following.year),
            _month_folder_name(following.month),
        )

    worst_code = EXIT_SUCCESS
    vision_client: object | None = None
    gemini_client: object | None = None
    for source_month, target_month, month_label in work_months:
        code, vision_client, gemini_client = _process_one_month(
            source_month=source_month,
            target_month=target_month,
            month_label=month_label,
            config=config,
            logger=logger,
            vision_client=vision_client,
            gemini_client=gemini_client,
            ocr_func=ocr_func,
            verify_func=verify_func,
            client_factory=client_factory,
        )
        if code == EXIT_INITIALIZATION_FAILURE:
            return EXIT_INITIALIZATION_FAILURE
        if code == EXIT_PARTIAL_FAILURE:
            worst_code = EXIT_PARTIAL_FAILURE

    return worst_code


def main() -> int:
    try:
        config = load_automation_config()
        logger = configure_logging(config.log_dir)
    except Exception as exc:
        print(f"자동화 설정 초기화 실패: {exc}", file=sys.stderr)
        return EXIT_INITIALIZATION_FAILURE

    try:
        with ProcessLock(config.lock_path):
            logger.info("특판 OCR 자동화 시작")
            exit_code = run_automation(config, logger=logger)
            logger.info("특판 OCR 자동화 종료 (코드=%d)", exit_code)
            return exit_code
    except AlreadyRunningError as exc:
        logger.warning("%s", exc)
        return EXIT_ALREADY_RUNNING
    except Exception:
        logger.exception("예상하지 못한 초기화 오류")
        return EXIT_INITIALIZATION_FAILURE


if __name__ == "__main__":
    raise SystemExit(main())
