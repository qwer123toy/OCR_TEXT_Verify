"""Vision OCR과 Gemini 검증을 GUI에서 독립적으로 제공하는 공유 코어."""

import io
import os
import re
import sys
import time
from datetime import datetime
from typing import Any

from dotenv import load_dotenv
from google.cloud import vision

try:
    from google import genai
    from google.genai import types as genai_types
except ImportError:
    genai = None
    genai_types = None


ENV_FILENAME = ".env"
DEFAULT_VISION_CREDENTIALS = "songwol-ocr-d520280c08c5.json"
DEFAULT_GEMINI_MODEL = "gemini-3.1-flash-lite"
# 신규 계정에서 2.5-flash 등 구형 모델은 404 — 아래 순서로 자동 폴백
GEMINI_FALLBACK_MODELS = (
    "gemini-3.1-flash-lite",
    "gemini-3.5-flash",
    "gemini-flash-latest",
)
MAX_IMAGE_SIZE_MB = 20
SUPPORTED_EXTENSIONS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tiff", ".webp"}
DEFAULT_GEMINI_MAX_RETRIES = 6
DEFAULT_GEMINI_REQUEST_INTERVAL_SEC = 4.5
_RETRY_AFTER_RE = re.compile(r"retry in (\d+(?:\.\d+)?)s", re.IGNORECASE)
_last_gemini_call_monotonic = 0.0

__all__ = [
    "DEFAULT_GEMINI_MODEL",
    "build_gemini_prompt",
    "call_gemini_verify",
    "combine_ocr_results",
    "create_gemini_client",
    "create_vision_client",
    "format_verify_error",
    "gemini_sdk_available",
    "load_config",
    "merge_verify_results",
    "normalize_model_name",
    "ocr_image",
    "parse_gemini_result",
    "rewrite_verify_wording",
    "setup_credentials",
    "split_ocr_documents",
    "validate_image_files",
]


def _get_app_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def _resolve_path(path: str) -> str:
    """상대 경로는 앱 폴더 기준으로 절대 경로로 변환한다."""
    path = path.strip().strip('"').strip("'")
    if not path:
        return ""
    if os.path.isabs(path):
        return path
    return os.path.normpath(os.path.join(_get_app_dir(), path))


def _get_resource_path(filename: str) -> str:
    if getattr(sys, "frozen", False):
        bundled = os.path.join(sys._MEIPASS, filename)
        if os.path.isfile(bundled):
            return bundled
    beside_app = os.path.join(_get_app_dir(), filename)
    if os.path.isfile(beside_app):
        return beside_app
    return os.path.join(_get_app_dir(), filename)


def load_config() -> dict[str, Any]:
    """앱 폴더의 .env를 읽어 Vision / Gemini 설정을 반환한다."""
    env_path = os.path.join(_get_app_dir(), ENV_FILENAME)
    env_loaded = False
    if os.path.isfile(env_path):
        load_dotenv(env_path, override=True)
        env_loaded = True

    vision_path = (
        os.getenv("GOOGLE_APPLICATION_CREDENTIALS", "").strip()
        or os.getenv("VISION_CREDENTIALS_PATH", "").strip()
        or DEFAULT_VISION_CREDENTIALS
    )
    vision_path = _resolve_path(vision_path)
    if not os.path.isfile(vision_path):
        fallback = _get_resource_path(
            os.path.basename(vision_path) or DEFAULT_VISION_CREDENTIALS
        )
        if os.path.isfile(fallback):
            vision_path = fallback

    return {
        "env_path": env_path,
        "env_loaded": env_loaded,
        "vision_credentials": vision_path,
        "gemini_api_key": os.getenv("GEMINI_API_KEY", "").strip(),
        "gemini_model": os.getenv(
            "GEMINI_MODEL", DEFAULT_GEMINI_MODEL
        ).strip() or DEFAULT_GEMINI_MODEL,
    }


def setup_credentials(credentials_path: str) -> tuple[bool, str]:
    """Vision 서비스 계정 경로를 검증하고 환경 변수에 등록한다."""
    if not credentials_path or not os.path.isfile(credentials_path):
        return False, (
            "Vision API 인증 키 파일을 찾을 수 없습니다.\n"
            f"경로: {credentials_path or '(비어 있음)'}\n\n"
            f"{ENV_FILENAME} 파일의 GOOGLE_APPLICATION_CREDENTIALS 값을 확인하세요."
        )
    os.environ["GOOGLE_APPLICATION_CREDENTIALS"] = credentials_path
    return True, ""


def create_vision_client() -> vision.ImageAnnotatorClient:
    """설정된 자격 증명으로 Vision 클라이언트를 생성한다."""
    return vision.ImageAnnotatorClient()


def _extract_text_from_response(response: vision.AnnotateImageResponse) -> str:
    if response.full_text_annotation and response.full_text_annotation.text:
        return response.full_text_annotation.text.strip()
    if response.text_annotations:
        return response.text_annotations[0].description.strip()
    return ""


def _validate_image_file(image_path: str) -> tuple[bool, str]:
    if not os.path.isfile(image_path):
        return False, "파일이 존재하지 않습니다."

    ext = os.path.splitext(image_path)[1].lower()
    if ext not in SUPPORTED_EXTENSIONS:
        supported = ", ".join(sorted(SUPPORTED_EXTENSIONS))
        return False, f"지원하지 않는 파일 형식입니다.\n지원 형식: {supported}"

    try:
        size_mb = os.path.getsize(image_path) / (1024 * 1024)
    except OSError as e:
        return False, f"파일 크기를 확인할 수 없습니다: {e}"

    if size_mb > MAX_IMAGE_SIZE_MB:
        return False, (
            f"파일 크기가 너무 큽니다 ({size_mb:.1f}MB).\n"
            f"최대 {MAX_IMAGE_SIZE_MB}MB까지 지원합니다."
        )
    if size_mb == 0:
        return False, "빈 파일입니다."
    return True, ""


def validate_image_files(image_paths: list[str]) -> tuple[list[str], list[str]]:
    """여러 이미지 파일을 검증하고 (유효 목록, 오류 메시지 목록)을 반환한다."""
    valid: list[str] = []
    errors: list[str] = []
    for path in image_paths:
        ok, msg = _validate_image_file(path)
        if ok:
            valid.append(path)
        else:
            errors.append(f"{os.path.basename(path)}: {msg}")
    return valid, errors


def ocr_image(client: vision.ImageAnnotatorClient, image_path: str) -> str:
    """이미지 한 장을 Vision document_text_detection으로 OCR 처리한다."""
    with io.open(image_path, "rb") as file:
        content = file.read()
    if not content:
        raise ValueError("이미지 파일이 비어 있습니다.")

    response = client.document_text_detection(image=vision.Image(content=content))
    if response.error.message:
        raise RuntimeError(f"Vision API 오류: {response.error.message}")

    extracted = _extract_text_from_response(response)
    if not extracted:
        raise ValueError("텍스트를 찾지 못했습니다.")
    return extracted


def combine_ocr_results(results: list[tuple[str, str]]) -> str:
    """이미지별 OCR 결과를 하나의 텍스트로 합친다."""
    parts: list[str] = []
    for filename, text in results:
        separator = "─" * 36
        parts.append(f"{separator}\n📄  {filename}\n{separator}\n{text}")
    return "\n\n".join(parts)


def split_ocr_documents(combined: str) -> list[tuple[str, str]]:
    """합쳐진 OCR 텍스트를 (파일명, 본문) 목록으로 분리한다."""
    pattern = re.compile(r"^─+\n📄\s+(.+?)\n─+\n", re.MULTILINE)
    matches = list(pattern.finditer(combined))
    if not matches:
        stripped = combined.strip()
        if not stripped or stripped.startswith("⚠"):
            return []
        return [("문서", stripped)]

    docs: list[tuple[str, str]] = []
    for index, match in enumerate(matches):
        filename = match.group(1).strip()
        start = match.end()
        end = matches[index + 1].start() if index + 1 < len(matches) else len(combined)
        body = combined[start:end].strip()
        if body.startswith("─") and "⚠ 처리 실패" in body:
            body = body.split("─" * 36)[0].strip()
        if body:
            docs.append((filename, body))
    return docs


def build_gemini_prompt(extracted_text: str, document_name: str | None = None) -> str:
    """Gemini에 전달할 오탈자·논리 검증 프롬프트를 생성한다.

    document_name은 호환용으로 받을 수 있으나, 검증에는 사용하지 않는다.
    검증 대상은 OCR로 추출된 본문 텍스트만이다.
    """
    _ = document_name
    current_date = datetime.now().strftime("%Y-%m-%d")
    return f"""[시스템 지시어]
역할: OCR 추출 텍스트 교열 AI
현재 날짜: {current_date}

수행 업무:
이미지에서 OCR로 추출한 텍스트 내부에서만 오탈자, OCR 오인식, 문맥 모순을 찾으십시오.
원문의 기본 틀과 작성 의도는 임의로 변경하지 마십시오.

핵심 원칙 (반드시 준수):
- 검증 대상은 이미지에서 OCR로 추출한 텍스트뿐입니다.
- '문서', '서류', '원본 파일' 같은 표현을 사용하지 마십시오. 반드시 'OCR 추출 텍스트' 또는 '추출된 텍스트'라고 쓰십시오.
- 폴더명, 이미지 파일명, 경로명은 절대 참고하거나 비교하지 마십시오.
- 파일명·폴더명에 날짜/상호/내용이 있어도 오류 근거로 사용하지 마십시오.
- OCR 추출 텍스트에 표시된 날짜가 현재 날짜({current_date})보다 이전이면 반드시 ERROR로 판정하십시오.
- 과거 날짜 오류의 사유에는 추출된 텍스트에서 발견한 날짜를 명시하고, 해당 날짜를 확인해 달라고 안내하십시오.
- 날짜가 여러 개이면 행사일·작성일 등 주요 날짜를 각각 확인하되, 단순 기간·과거 이력·참고 날짜는 과거 날짜 오류에서 제외하십시오.
- 어순 변경, 도치, 반복, 쉼표를 이용한 표현 등 의도적인 언어 유희는 맞춤법 오류나 문맥 오류로 판정하지 마십시오.
- 예: '자나깨나 불조심'을 '불조심, 자나깨나'로 표현한 것은 ERROR가 아닙니다.
- 문장과 떨어져 있는 로고·상표명·브랜드 문구·영문 슬로건 또는 장식용 글자는 OCR이 부정확해 보여도 ERROR로 판정하지 마십시오.
- 확실한 오류만 ERROR로 판정하고, 애매하면 PASS하십시오.

검증 규칙:
1. 날짜 확인
   - OCR 추출 텍스트의 주요 날짜가 현재 날짜({current_date})보다 이전이면 ERROR - [날짜 확인]으로 출력
   - 날짜와 요일이 함께 있으면 서로 맞는지 확인 (예: 2026-07-16과 목요일)
2. 텍스트 내부 정합성: 같은 OCR 추출 텍스트 안에서만 교차 검증
   - 연도·기간·주년·수량 등 숫자가 문맥상 서로 모순되는지 확인
3. OCR 오인식·오탈자: 0/O, 1/l/I, 깨진 글자, 명백한 맞춤법 오류
   - 단, 로고·상표·브랜드·슬로건·장식 문구로 보이는 고립된 텍스트는 검증 대상에서 제외
4. 정황 모순: 앞뒤 문맥이 명확히 충돌하는 경우만

출력 규격 (절대 준수):
- 서론·부연·파일명·구분선 출력 금지
- 동일 문장·구절 반복 출력 금지
- 사유 문장에 '문서'라는 단어를 쓰지 말고 'OCR 추출 텍스트' 또는 '추출된 텍스트'를 사용
- 오류가 없으면: PASS (이 한 단어만)
- 오류가 있으면: ERROR - [오류 유형] 핵심 사유 (1~2문장, 문장을 끝까지 완성할 것, 오류마다 1줄)

[입력 데이터 — 이미지 OCR 추출 텍스트]
{extracted_text}
"""


def rewrite_verify_wording(text: str) -> str:
    """모델이 '문서'라고 쓴 표현을 OCR 추출 텍스트 기준으로 바꾼다."""
    replacements = (
        ("문서에 명시된", "OCR 추출 텍스트에 있는"),
        ("문서에 기재된", "OCR 추출 텍스트에 있는"),
        ("문서에 표시된", "OCR 추출 텍스트에 있는"),
        ("문서에 적힌", "OCR 추출 텍스트에 있는"),
        ("문서 내 기재된", "OCR 추출 텍스트에 있는"),
        ("문서 내의", "OCR 추출 텍스트의"),
        ("문서 내", "OCR 추출 텍스트"),
        ("문서의 주요 날짜", "OCR 추출 텍스트의 주요 날짜"),
        ("문서의", "OCR 추출 텍스트의"),
        ("해당 문서", "해당 OCR 추출 텍스트"),
        ("같은 문서", "같은 OCR 추출 텍스트"),
        ("문서에서", "OCR 추출 텍스트에서"),
        ("문서를", "OCR 추출 텍스트를"),
        ("문서가", "OCR 추출 텍스트가"),
        ("문서 ", "OCR 추출 텍스트 "),
    )
    updated = text
    for old, new in replacements:
        updated = updated.replace(old, new)
    return updated


def _collapse_runaway_repetition(text: str, max_len: int = 2000) -> str:
    """
    모델이 같은 구절을 연속으로 반복할 때만 잘라낸다.
    비교 문구(예: '산사모' vs '산악회')처럼 문장 안에 유사 문자열이 두 번 나오는 것은 정상이다.
    """
    for size in range(min(80, len(text) // 3), 10, -1):
        i = 0
        while i <= len(text) - size * 2:
            chunk = text[i : i + size]
            if text[i + size : i + size * 2] == chunk:
                end = i + size
                while end + size <= len(text) and text[end : end + size] == chunk:
                    end += size
                return text[: i + size].rstrip(" ,.;") + "…"
            i += 1

    if len(text) > max_len:
        return text[:max_len].rstrip() + "…"
    return text


def _sanitize_gemini_response(text: str) -> str:
    """Gemini 응답에서 연속 반복 루프만 정리한다. 정상 ERROR 문장은 자르지 않는다."""
    cleaned: list[str] = []
    for line in text.splitlines():
        stripped = line.strip()
        if not stripped:
            continue
        if stripped.upper().startswith("ERROR -"):
            stripped = _collapse_runaway_repetition(stripped)
        cleaned.append(rewrite_verify_wording(stripped))
    return "\n".join(cleaned)


def _is_ocr_header_line(line: str) -> bool:
    """OCR 결과 구분선·파일명 헤더 여부."""
    stripped = line.strip()
    if not stripped:
        return True
    if stripped.startswith("📄"):
        return True
    if stripped and all(ch in "─━-" for ch in stripped):
        return True
    return False


def parse_gemini_result(response_text: str) -> dict[str, Any]:
    """Gemini 응답을 검증 UI 데이터로 변환한다. 다중 PASS 응답도 처리한다."""
    result = rewrite_verify_wording(response_text.strip())
    upper = result.upper()

    if upper == "PASS":
        return {
            "is_pass": True,
            "title": "정상",
            "summary": "Gemini 검증 결과: 오류가 발견되지 않았습니다.",
            "detail": "PASS",
            "issues": [],
        }

    if upper.startswith("ERROR -"):
        sanitized = _collapse_runaway_repetition(result)
        error_type = "Gemini 검증"
        if sanitized.startswith("ERROR - [") and "]" in sanitized:
            error_type = sanitized[sanitized.index("[") + 1 : sanitized.index("]")]
        return {
            "is_pass": False,
            "title": "주의 필요",
            "summary": "Gemini가 검토가 필요한 오류를 감지했습니다.",
            "detail": sanitized,
            "issues": [{"type": error_type, "message": sanitized}],
        }

    lines = [line.strip() for line in result.splitlines() if line.strip()]
    error_lines = [line for line in lines if line.upper().startswith("ERROR -")]
    pass_lines = [line for line in lines if line.upper() == "PASS"]
    other_lines = [
        line
        for line in lines
        if not _is_ocr_header_line(line)
        and line.upper() != "PASS"
        and not line.upper().startswith("ERROR -")
    ]

    if error_lines:
        detail_lines = [_collapse_runaway_repetition(line) for line in error_lines]
        detail = "\n".join(detail_lines)
        issues = []
        for line in detail_lines:
            error_type = "Gemini 검증"
            if line.startswith("ERROR - [") and "]" in line:
                error_type = line[line.index("[") + 1 : line.index("]")]
            issues.append({"type": error_type, "message": line})
        return {
            "is_pass": False,
            "title": "주의 필요",
            "summary": f"Gemini가 {len(error_lines)}건의 오류를 감지했습니다.",
            "detail": detail,
            "issues": issues,
        }

    if pass_lines and not other_lines:
        count = len(pass_lines)
        summary = (
            "Gemini 검증 결과: 오류가 발견되지 않았습니다."
            if count == 1
            else f"Gemini 검증 결과: {count}개 문서 모두 정상 (PASS)"
        )
        return {
            "is_pass": True,
            "title": "정상",
            "summary": summary,
            "detail": result,
            "issues": [],
        }

    raise ValueError(
        "Gemini 응답 형식이 올바르지 않습니다. PASS 또는 ERROR - [오류 유형] 형식이어야 합니다.\n"
        f"수신 응답: {result[:300]}"
    )


def merge_verify_results(
    total: int,
    pass_count: int,
    issues: list[dict[str, Any]],
    detail_parts: list[str],
) -> dict[str, Any]:
    """이미지별 검증 결과를 하나의 UI 데이터로 합친다."""
    detail = "\n\n".join(detail_parts)
    if not issues:
        summary = (
            "Gemini 검증 결과: 오류가 발견되지 않았습니다."
            if total <= 1
            else f"Gemini 검증 결과: {total}개 문서 모두 정상 (PASS)"
        )
        return {
            "is_pass": True,
            "title": "정상",
            "summary": summary,
            "detail": detail or "PASS",
            "issues": [],
        }

    fail_docs = total - pass_count
    summary = (
        f"Gemini가 {len(issues)}건의 오류를 감지했습니다."
        if total <= 1
        else f"Gemini가 {len(issues)}건의 오류를 감지했습니다. ({fail_docs}/{total}개 문서)"
    )
    return {
        "is_pass": False,
        "title": "주의 필요",
        "summary": summary,
        "detail": detail,
        "issues": issues,
    }


def format_verify_error(error: Exception | str) -> tuple[str, str]:
    """
    검증 오류를 (짧은 요약, 전체 상세)로 변환한다.
    UI 배지에는 요약만, 상세 영역에는 전체 로그를 표시한다.
    """
    raw = str(error).strip()
    upper = raw.upper()

    if "RESOURCE_EXHAUSTED" in upper or "QUOTA" in upper:
        summary = "Gemini API 할당량 오류 (RESOURCE_EXHAUSTED)"
        detail = (
            "원인: 사용량이 아니라 ‘할당량 0’ 또는 결제/티어 미활성화인 경우가 많습니다.\n"
            "한 번도 안 써도 이 오류가 날 수 있습니다.\n\n"
            "확인 순서:\n"
            "  1) Google AI Studio에서 해당 프로젝트에 Billing(결제)이 연결됐는지 확인\n"
            "     → 결제 미연결이면 free tier limit이 0으로 잡혀 즉시 실패합니다.\n"
            "  2) .env의 GEMINI_MODEL을 계정에서 사용 가능한 모델로 변경\n"
            "     예: gemini-2.5-flash / gemini-2.0-flash / gemini-flash-latest\n"
            "  3) 새 프로젝트 + 새 API 키를 만들고 Billing을 연결한 뒤 다시 시도\n"
            "  4) https://ai.google.dev/gemini-api/docs/rate-limits 에서 할당량 확인\n\n"
            f"원본 오류:\n{raw}"
        )
        return summary, detail

    if "API_KEY" in upper or "INVALID" in upper and "KEY" in upper:
        summary = "Gemini API 키가 올바르지 않습니다"
        detail = (
            "원인: API 키 인증에 실패했습니다.\n"
            "해결: .env의 GEMINI_API_KEY 값을 확인하세요.\n\n"
            f"원본 오류:\n{raw}"
        )
        return summary, detail

    if "PERMISSION" in upper or "403" in raw:
        summary = "Gemini API 권한 오류"
        detail = f"원인: API 호출 권한이 없습니다.\n\n원본 오류:\n{raw}"
        return summary, detail

    if "NOT_FOUND" in upper or "404" in raw:
        if "no longer available to new users" in raw.lower():
            summary = "해당 Gemini 모델은 신규 계정에서 사용 불가"
            detail = (
                "원인: .env에 설정한 모델이 신규 사용자에게 더 이상 제공되지 않습니다.\n"
                "(예: gemini-2.5-flash → 404 NotFound)\n\n"
                "해결: .env의 GEMINI_MODEL을 아래 중 하나로 변경하세요.\n"
                "  • gemini-3.1-flash-lite  (권장)\n"
                "  • gemini-3.5-flash\n"
                "  • gemini-flash-latest\n\n"
                "프로그램은 실패 시 위 모델로 자동 재시도합니다.\n\n"
                f"원본 오류:\n{raw}"
            )
        else:
            summary = "Gemini 모델을 찾을 수 없습니다"
            detail = (
                "원인: .env의 GEMINI_MODEL 값이 잘못되었습니다.\n"
                "해결: gemini-3.1-flash-lite 또는 gemini-3.5-flash 로 변경하세요.\n\n"
                f"원본 오류:\n{raw}"
            )
        return summary, detail

    if "UNAVAILABLE" in upper or "503" in raw:
        summary = "Gemini 서버 일시 과부하 (503)"
        detail = (
            "원인: 선택한 모델에 접속 요청이 몰려 일시적으로 실패했습니다.\n"
            "해결: 잠시 후 다시 시도하거나 GEMINI_MODEL=gemini-3.1-flash-lite 로 변경하세요.\n\n"
            f"원본 오류:\n{raw}"
        )
        return summary, detail

    first_line = raw.splitlines()[0] if raw else "알 수 없는 오류"
    if len(first_line) > 80:
        first_line = first_line[:77] + "…"
    return first_line, f"검증 중 오류가 발생했습니다.\n\n원본 오류:\n{raw}"


def normalize_model_name(model: str) -> str:
    """Gemini SDK에 전달할 수 있도록 models/ 접두사를 제거한다."""
    model = model.strip()
    if model.startswith("models/"):
        model = model[len("models/") :]
    return model


def gemini_sdk_available() -> bool:
    """google-genai SDK 사용 가능 여부를 반환한다."""
    return genai is not None and genai_types is not None


def create_gemini_client(api_key: str):
    """API 키로 Gemini 클라이언트를 생성한다."""
    if not gemini_sdk_available():
        raise RuntimeError(
            "google-genai 패키지가 설치되지 않았습니다. pip install google-genai를 실행하세요."
        )
    return genai.Client(api_key=api_key)


def _gemini_max_retries() -> int:
    raw = os.getenv("GEMINI_MAX_RETRIES", str(DEFAULT_GEMINI_MAX_RETRIES)).strip()
    try:
        return max(1, int(raw))
    except ValueError:
        return DEFAULT_GEMINI_MAX_RETRIES


def _gemini_request_interval_sec() -> float:
    raw = os.getenv(
        "GEMINI_REQUEST_INTERVAL_SEC",
        str(DEFAULT_GEMINI_REQUEST_INTERVAL_SEC),
    ).strip()
    try:
        return max(0.0, float(raw))
    except ValueError:
        return DEFAULT_GEMINI_REQUEST_INTERVAL_SEC


def _wait_for_gemini_rate_limit() -> None:
    """무료 티어 RPM 초과를 줄이기 위해 요청 사이 최소 간격을 둔다."""
    global _last_gemini_call_monotonic
    interval = _gemini_request_interval_sec()
    if interval <= 0:
        return
    elapsed = time.monotonic() - _last_gemini_call_monotonic
    if elapsed < interval:
        time.sleep(interval - elapsed)


def _parse_retry_after_seconds(error_text: str) -> float | None:
    match = _RETRY_AFTER_RE.search(error_text)
    if not match:
        return None
    return float(match.group(1)) + 1.0


def _is_gemini_quota_error(error_text: str) -> bool:
    upper = error_text.upper()
    return (
        "429" in error_text
        or "RESOURCE_EXHAUSTED" in upper
        or "QUOTA" in upper
        or "RATE_LIMIT" in upper
        or "RATE LIMIT" in upper
    )


def _is_gemini_transient_error(error_text: str) -> bool:
    upper = error_text.upper()
    return _is_gemini_quota_error(error_text) or "503" in error_text or "UNAVAILABLE" in upper


def _is_gemini_model_not_found(error_text: str) -> bool:
    upper = error_text.upper()
    return (
        "404" in error_text
        or "NOT_FOUND" in upper
        or "no longer available to new users" in error_text.lower()
    )


def call_gemini_verify(client, model: str, prompt: str) -> tuple[str, str]:
    """
    Gemini 검증 API 호출. (응답 텍스트, 실제 사용 모델) 반환.
    설정 모델이 신규 계정에서 404면 폴백 모델을 순서대로 시도한다.
    """
    if genai_types is None:
        raise RuntimeError(
            "google-genai 패키지가 설치되지 않았습니다. pip install google-genai를 실행하세요."
        )

    primary = normalize_model_name(model)
    models_to_try = [primary] + [m for m in GEMINI_FALLBACK_MODELS if m != primary]
    last_error: Exception | None = None
    max_retries = _gemini_max_retries()

    config = genai_types.GenerateContentConfig(temperature=0, max_output_tokens=512)

    for current_model in models_to_try:
        for attempt in range(max_retries):
            try:
                _wait_for_gemini_rate_limit()
                response = client.models.generate_content(
                    model=current_model,
                    contents=prompt,
                    config=config,
                )
                global _last_gemini_call_monotonic
                _last_gemini_call_monotonic = time.monotonic()
                if not response.text:
                    raise RuntimeError(
                        f"Gemini({current_model})가 텍스트 응답을 반환하지 않았습니다."
                    )
                return _sanitize_gemini_response(response.text.strip()), current_model
            except Exception as e:
                err = str(e)
                if _is_gemini_transient_error(err) and attempt < max_retries - 1:
                    wait_seconds = _parse_retry_after_seconds(err)
                    if wait_seconds is None:
                        wait_seconds = max(
                            _gemini_request_interval_sec(),
                            min(60.0, 5.0 * (attempt + 1)),
                        )
                    time.sleep(wait_seconds)
                    last_error = e
                    continue
                if _is_gemini_model_not_found(err) and current_model != models_to_try[-1]:
                    last_error = e
                    break
                raise

    if last_error:
        raise last_error
    raise RuntimeError("사용 가능한 Gemini 모델이 없습니다.")
