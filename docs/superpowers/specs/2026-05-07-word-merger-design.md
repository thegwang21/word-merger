# Word Merger 설계

- **작성일**: 2026-05-07
- **상태**: 설계 승인됨
- **대상 OS**: Windows (개발은 macOS 가능)

## 1. 개요

지정된 폴더에 들어 있는 여러 `.docx` 파일을 파일명 자연 정렬 순서로 합치고, 각 문서 사이에 빈 페이지 1장을 삽입하여 하나의 `.docx` 파일로 만드는 Windows용 GUI 유틸리티.

### 사용 시나리오

- 보고서·제안서 합본을 만들어 인쇄하거나 PDF로 변환해 제출
- 여러 사람이 작성한 챕터/섹션 .docx 파일을 한 권으로 묶음

### 성공 기준

- 폴더 선택 후 한 번의 클릭으로 합본 .docx 생성
- 원본 문서의 머리글·바닥글·페이지 번호·서식이 보존됨 (각 원본 = 별도 섹션)
- Word가 설치된 PC에서 가장 높은 충실도로 동작
- Word가 없는 PC에서도 차선의 결과로 동작 (단일 .exe 배포)

## 2. 핵심 요구사항

### 입력
- 폴더 경로 (사용자 선택)
- 폴더 안 `.docx` 파일들

### 출력
- 단일 `.docx` 합본 파일
- 기본 경로: `<입력폴더>/합본_YYYYMMDD_HHMM.docx`

### 동작 규칙
| 항목 | 규칙 |
|---|---|
| 파일 정렬 | 파일명 자연 정렬 (natural sort) — `1, 2, 10` 순서 보장 |
| 빈 페이지 | 모든 인접 문서 사이에 정확히 1장 |
| 머리글/바닥글 | 원본대로 보존, 각 문서 = 별도 섹션 |
| 페이지 번호 | 원본대로 (각 섹션이 자체 번호 유지) |
| 합본 파일명 | 기본은 타임스탬프 포함, 사용자가 바꿀 수 있음 |

### 비요구사항 (YAGNI)
- `.doc` (레거시) 직접 합치기 — 발견 시 경고 후 스킵
- 페이지 번호 통합 모드 / 표지 자동 생성
- 드래그앤드롭 GUI / 윈도우 우클릭 메뉴 통합
- PDF 변환

## 3. 아키텍처

### 컴포넌트 계층

```
GUI (Tkinter)
  └─ Orchestrator (pipeline.py)
       ├─ FileScanner       — 폴더 스캔, 자연 정렬, 필터
       └─ Merger (인터페이스)
            ├─ WordComMerger      (pywin32, Word COM)
            └─ DocxComposeMerger  (docxcompose 라이브러리)
```

### 핵심 결정

- **Merger는 인터페이스**. 시그니처: `merge(ordered_files: list[Path], output_path: Path) -> MergeResult`
- 두 어댑터가 같은 시그니처를 공유, 빈 페이지 삽입은 각자 내부에서 처리 (백엔드별 메커니즘 다름)
- **엔진 자동 감지**: 부팅 시 `pywin32`로 Word 사용 가능 여부 확인 → 가능하면 `WordComMerger`, 실패 시 `DocxComposeMerger`로 fallback
- **GUI에서 엔진 강제 선택 가능** (자동·Word·docxcompose) — 디버깅/검증용

### 데이터 흐름

1. 사용자가 GUI에서 폴더 선택 → "합치기 실행"
2. `FileScanner.scan(folder)` → 정렬된 파일 목록
3. `pipeline.validate(files)` → 0개/1개 처리, .doc 경고
4. `Orchestrator`가 엔진 결정 → `Merger` 인스턴스 생성
5. `Merger.merge(files, output)` → 결과 반환
6. GUI에 결과 표시 (성공/실패/경고/로그 경로)

## 4. 컴포넌트 상세

### 4.1 FileScanner (`scanner.py`)

**책임**: 입력 폴더에서 합칠 파일 목록을 결정

- `*.docx`만 수집
- 다음 패턴은 제외: `~$*.docx` (Word 임시), `.`로 시작, 출력 파일 자체, `합본_*.docx`(이전 실행 산출물)
- 자연 정렬 (`natsort` 라이브러리 또는 직접 구현 — `re.split('([0-9]+)', name)`)
- `.doc`(레거시) 발견 시 별도 목록으로 반환 → 호출 측에서 경고 표시

**인터페이스**:
```python
@dataclass
class ScanResult:
    docx_files: list[Path]      # 정렬된 합칠 파일들
    skipped_doc_files: list[Path]   # 경고용
    skipped_other: list[Path]

def scan(folder: Path, output_path: Path) -> ScanResult
```

### 4.2 Merger 인터페이스 (`mergers/base.py`)

```python
@dataclass
class MergeResult:
    success: bool
    output_path: Path
    pages_estimate: int | None
    warnings: list[str]
    error: str | None

class Merger(Protocol):
    name: str
    def merge(self, files: list[Path], output: Path,
              progress_cb: Callable[[int, int], None]) -> MergeResult: ...

def detect_word_available() -> bool:
    """pywin32로 Word.Application 디스패치를 시도. 가능하면 True."""
```

`progress_cb(current, total)` — GUI 진행률 갱신용 콜백.

### 4.3 WordComMerger (`mergers/word_com.py`)

- `win32com.client.DispatchEx("Word.Application")` (별도 인스턴스, 사용자 Word와 분리)
- `Visible = False`, `DisplayAlerts = wdAlertsNone`
- 첫 파일을 열어 베이스 문서로 사용 → 끝으로 이동
- 각 후속 파일에 대해:
  1. `Selection.InsertBreak(Type=wdPageBreak)` (빈 페이지 1장)
  2. `Selection.InsertFile(FileName=..., ConfirmConversions=False)` — 섹션과 머리글·페이지번호를 보존
- 완료 후 `SaveAs2(output, FileFormat=wdFormatXMLDocument)` → `Quit`
- 예외 처리: `try/finally`로 Word 인스턴스를 반드시 종료(좀비 프로세스 방지)

### 4.4 DocxComposeMerger (`mergers/docx_compose.py`)

- `from docxcompose.composer import Composer` + `python-docx`
- 첫 파일을 `Document(path)`로 열고 `Composer(master)` 생성
- 각 후속 파일:
  1. master에 페이지 브레이크 삽입 후 빈 단락 추가 (= 빈 페이지)
  2. `composer.append(Document(path))` — docxcompose가 섹션과 머리글 처리
- `master.save(output)`
- 한계: 일부 OLE 개체·복잡한 번호 매김에서 충실도 손실 가능 — 경고 메시지에 명시

### 4.5 Orchestrator (`pipeline.py`)

```python
def run(folder: Path, output: Path,
        engine: Literal["auto", "word", "docxcompose"] = "auto",
        progress_cb: Callable[[int, int], None] | None = None) -> MergeResult
```

- Scanner 실행 → 파일 0개 시 즉시 실패 결과
- 1개면 단순 복사 (빈 페이지 불필요)
- 엔진 결정 (`auto`면 `detect_word_available()`)
- 선택된 Merger로 `merge()` 호출
- Word COM 실패 시 자동 fallback 1회 → `DocxComposeMerger` 시도
- 로그 파일 작성 (`logging_setup.py`)

### 4.6 GUI (`gui.py`)

- Tkinter, 단일 창
- 위젯: 입력 폴더 (`Entry` + `찾아보기`), 출력 파일 (`Entry` + `찾아보기`), 엔진 선택 (`Radiobutton`), 진행률 바 (`ttk.Progressbar`), 실행 버튼, 결과 라벨
- 입력 폴더 선택 시 자동 미리보기 (Scanner 호출 → 첫 5개 파일명 표시)
- 실행은 `threading.Thread`로 워커에서 수행, 콜백은 `tk.after()`로 메인 스레드에 마샬링 → GUI freeze 방지
- 완료 시: 성공이면 `os.startfile(output_dir)` 버튼, 실패면 메시지 + 로그 경로

## 5. 에러 처리

| 시나리오 | 처리 |
|---|---|
| 입력 폴더에 .docx 0개 | 즉시 다이얼로그, 작업 중단 |
| 1개만 있음 | 단순 복사 (빈 페이지 없음), 사용자에게 안내 |
| `.doc` 파일 발견 | 경고에 추가, 스킵 후 계속 진행 |
| 파일이 Word에서 열려 있음 (lock) | "다음 파일이 다른 곳에서 열려 있습니다…" 메시지, 중단 |
| 손상된 docx | 처음 발생 시 다이얼로그(스킵/중단 선택), 이후는 동일 정책 적용 |
| 비밀번호 보호 docx | 손상 케이스와 동일 처리 |
| Word COM 크래시 | docxcompose로 자동 fallback 1회 시도, 실패 시 부분 결과 폐기 후 보고 |
| 출력 파일 이미 존재 (사용자 지정) | 확인 다이얼로그 (덮어쓰기 / 취소) |
| 출력 디렉토리 권한 없음 | 즉시 안내 후 중단 |
| 한글/공백 경로 | `pathlib.Path` + 절대경로로 통일, COM에 전달 시 `str(path.resolve())` |

**로깅**: 출력 폴더에 `merge_log_YYYYMMDD_HHMM.txt` 생성 — 사용 엔진, 입력 파일 목록, 경고, 예외 스택트레이스 기록.

## 6. 테스트 전략

### macOS에서 자동 실행 가능 (CI 가능)

- `test_scanner.py`
  - 자연 정렬 (`1.docx, 2.docx, 10.docx` 순서)
  - 출력 파일·`~$*.docx`·숨김 파일 제외
  - `.doc` 분리 반환
- `test_docx_compose_merger.py` — 픽스처 .docx 3개로:
  - 출력 파일 생성 확인
  - 모든 원본 본문 텍스트가 결과에 포함
  - 출력의 섹션 수 ≥ 원본 각각의 섹션 수 합 (각 원본 섹션 보존 검증)
  - 각 원본의 머리글 텍스트가 결과 섹션 머리글에 모두 등장
  - 인접 문서 사이에 페이지 브레이크가 정확히 N−1개 존재 (XML `<w:br w:type="page"/>` 개수 검증)
- `test_pipeline.py`
  - 0개/1개/다수 파일 케이스
  - 엔진 강제 선택
  - 손상된 파일 시뮬레이션 (잘못된 zip)

### Windows + Word 환경에서만

- `test_word_com_merger.py` — Word 미설치 시 `pytest.skip`
- 수동 통합 테스트: 빌드된 .exe로 실 폴더 실행 → 결과 검증

### 픽스처

- 작은 보고서 단편 3종 (`tests/fixtures/sample1.docx` 등)
  - 서로 다른 머리글
  - 서로 다른 페이지 번호 형식 (1, 2, 3 / i, ii, iii)
  - 서로 다른 폰트·스타일

## 7. 프로젝트 구조

```
word-merger/
├── src/word_merger/
│   ├── __init__.py
│   ├── __main__.py          # python -m word_merger 진입점
│   ├── gui.py
│   ├── pipeline.py
│   ├── scanner.py
│   ├── mergers/
│   │   ├── __init__.py
│   │   ├── base.py
│   │   ├── word_com.py
│   │   └── docx_compose.py
│   └── logging_setup.py
├── tests/
│   ├── fixtures/
│   ├── test_scanner.py
│   ├── test_pipeline.py
│   ├── test_docx_compose_merger.py
│   └── test_word_com_merger.py
├── pyproject.toml
├── build_exe.ps1
└── README.md
```

## 8. 의존성

| 패키지 | 용도 | 환경 |
|---|---|---|
| `python-docx` | docx 조작·빈 페이지 삽입 보조 | 크로스 플랫폼 |
| `docxcompose` | Word 없을 때 합치기 | 크로스 플랫폼 |
| `natsort` | 자연 정렬 | 크로스 플랫폼 |
| `pywin32` | Word COM | Windows 전용 (`extras_require = {"windows": ["pywin32"]}`) |
| `pyinstaller` | .exe 패키징 | 빌드 시점만 (dev) |
| `pytest` | 테스트 | dev |

## 9. 배포

```powershell
# build_exe.ps1 (Windows에서 실행)
pyinstaller --onefile --windowed `
  --name "WordMerger" `
  --hidden-import=win32com `
  --hidden-import=win32com.client `
  src/word_merger/__main__.py
```

산출물: `dist/WordMerger.exe` — 더블클릭으로 실행.

## 10. 개발 워크플로

1. **macOS**에서 Scanner·Pipeline·DocxComposeMerger 개발 → `pytest` 자동 검증
2. **Windows**(VM/실기)에서 WordComMerger 개발 → 수동 + Windows 한정 pytest
3. PyInstaller로 `.exe` 빌드 → 실 사용자 PC에서 스모크 테스트
4. README에 사용법(폴더 준비 방법·엔진 선택)·트러블슈팅 정리

## 11. 향후 확장 가능성 (현재 범위 밖)

- 표지·목차 자동 생성
- PDF 출력 (Word COM이면 `ExportAsFixedFormat` 한 줄)
- 양면 인쇄용 홀수 페이지 정렬 모드
- 윈도우 우클릭 메뉴 통합
- 페이지 번호 통합 모드 (전체 1~N 연속)

—

설계 승인일: 2026-05-07
