# OCR TEXT Verify

OCR TEXT Verify(송월 OCR Verify)는 특판 주문서 이미지에서 텍스트를 추출하고, AI로 오탈자·날짜·문맥 오류를 검증하는 데스크톱 애플리케이션입니다. 수동 검증 GUI와 네트워크 공유 폴더 자동 검증 파이프라인을 함께 제공합니다.

## 스크린샷
<img width="1100" height="990" alt="screenshot" src="https://github.com/user-attachments/assets/4e47a869-e74f-43c0-b761-7ae1d3e8917f" />


## 개요

Google Cloud Vision API로 이미지에서 텍스트를 OCR하고, Gemini LLM으로 추출 텍스트만 대상으로 논리 검증을 수행합니다. 자동화 모드에서는 공유 폴더의 당월·익월 주문서를 복사한 뒤 폴더별로 검증하고, 결과를 Excel(`AI검증결과.xlsx`)에 기록합니다.

## 주요 기능

### 수동 검증 (GUI)

- 이미지 다중 선택 후 Vision OCR 실행
- Gemini 기반 오탈자·날짜·문맥 교차 검증
- 이미지별 PASS / ERROR 결과 표시

### LLM 논리 검증

- 실행 시점 **현재 날짜**를 프롬프트에 주입해 날짜 정합성 검사
- 연도·기간·주년 등 텍스트 **내부** 수치 교차 검증
- OCR 오인식·명백한 오탈자 탐지
- 폴더명·파일명·로고·브랜드 문구는 검증 대상에서 제외
- 의도적 어순 변경·언어 유희는 오류로 판정하지 않음

### 자동화 파이프라인

- 공유 폴더에서 **당월 + 익월** 폴더 자동 탐색 (12월 → 다음 해 1월 전환 포함)
- Excel에 없는 폴더만 선별 복사 (중복 스킵)
- 폴더 내 JPG/JPEG 이미지별 OCR → Gemini 검증
- 검증 시간·폴더명·OCR 텍스트·PASS/ERROR·사유를 Excel 5열로 저장
- 처리 실패 건은 다음 실행 시 자동 재시도
- 프로세스 Lock으로 중복 실행 방지

### GUI 자동 검증

- **「자동 검증」** 버튼으로 `order_automation`과 동일한 무인 워크플로 실행
- 실행 로그를 GUI에 실시간 표시

## 기술 스택

### 아키텍처

- **Dual-Engine**: Vision OCR + Gemini LLM 2단계 검증
- **모듈 분리**: `ocr_core`(공통 API) · `OCR_Verify`(GUI) · `order_automation`(무인 실행)

### 주요 라이브러리

- **google-cloud-vision** : 이미지 텍스트 추출
- **google-genai** : Gemini 검증 API
- **openpyxl** : 검증 결과 Excel 기록
- **python-dotenv** : `.env` 설정 로드
- **pyinstaller** : Windows EXE 패키징

### 개발 환경

- **언어** : Python 3
- **UI** : tkinter / ttk
- **대상 OS** : Windows (UNC 네트워크 경로·Lock 파일 기준)

## 환경 설정

1. 저장소를 클론한 뒤 의존성을 설치합니다.

   ```bash
   pip install -r requirements.txt
   ```

2. `.env.example`을 복사해 `.env`를 만듭니다.

   ```bash
   copy .env.example .env
   ```

3. `.env`에 다음을 설정합니다 (값은 저장소에 올리지 마세요).

   | 변수 | 설명 |
   |------|------|
   | `GOOGLE_APPLICATION_CREDENTIALS` | Vision 서비스 계정 JSON **로컬 경로** |
   | `GEMINI_API_KEY` | Gemini API 키 |
   | `GEMINI_MODEL` | 사용 모델 (예: `gemini-3.1-flash-lite`) |
   | `ORDER_SOURCE_ROOT` | 원본 특판 주문서 UNC 경로 |
   | `ORDER_TARGET_ROOT` | AI 검증 완료 복사본 UNC 경로 |

4. Vision JSON 키 파일은 프로젝트 폴더에 두고, Git에는 **커밋하지 않습니다** (`.gitignore`에 포함).

## 실행 방법

### GUI (수동·자동 검증)

```bash
python OCR_Verify.py
```

### 무인 자동화 (CLI)

```bash
python order_automation.py
```

### EXE 빌드

```bash
pyinstaller OCR_Verify.spec
```

빌드 결과는 `dist/OCR_Verify/` (또는 spec 설정에 따른 출력 경로)에 생성됩니다. 배포 시 `.env`와 Vision JSON은 exe와 **같은 폴더**에 별도로 두세요.

## Excel 추적 형식 (`AI검증결과.xlsx`)

| 열 | 항목 | 설명 |
|----|------|------|
| A | 검증 시간 | `YYYY-MM-DD HH:MM:SS` |
| B | 폴더명 | 복사·스킵 기준 키 |
| C | OCR TEXT | Vision 추출 원문 |
| D | PASS/ERROR | 최종 판정 |
| E | ERROR 사유 | 오류 유형 및 설명 (개행 지원) |

## 프로젝트 구조

```
OCR_TEXT_TEST/
├── OCR_Verify.py          # GUI (수동 OCR·검증, 자동 검증 버튼)
├── ocr_core.py            # Vision / Gemini 공통 로직
├── order_automation.py    # 공유 폴더 복사·검증·Excel 추적
├── test_order_automation.py
├── OCR_Verify.spec        # PyInstaller 설정
├── requirements.txt
├── .env.example           # 설정 템플릿 (키 값 없음)
└── README.md
```

## 자동화 워크플로 요약

```
[원본 공유폴더] → 당월·익월 탐색
       ↓
[대상 공유폴더] → Excel 기준 신규 폴더만 복사
       ↓
[폴더별 JPG] → Vision OCR → Gemini PASS/ERROR
       ↓
[AI검증결과.xlsx] → 검증 시간·OCR·판정·사유 기록
```

## 테스트

```bash
python -m unittest test_order_automation.py
```

## 보안 안내

- **`.env`**, **Vision 서비스 계정 JSON**, **API 키**는 Git에 올리지 마세요.
- 공개 저장소에 푸시하기 전에 `git status`로 비밀 파일이 스테이징되지 않았는지 확인하세요.

## 라이선스

이 프로젝트는 내부 업무·개인 학습 목적으로 개발되었습니다.

## 개발자

**이지맨**

- GitHub : [qwer123toy](https://github.com/qwer123toy)
- 저장소 : [OCR_TEXT_Verify](https://github.com/qwer123toy/OCR_TEXT_Verify)
