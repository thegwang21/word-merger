# Word Merger

지정된 폴더의 `.docx` 파일을 파일명 자연 정렬 순서로 하나의 합본 .docx로 합칩니다. 인접 문서 사이에 빈 페이지 1장을 자동 삽입합니다. 머리글·바닥글·페이지 번호는 사용 엔진에 따라 보존 정도가 다릅니다(아래 엔진 표 참조).

## 사용 방법 (사용자)

1. `WordMerger.exe` 더블클릭
2. **입력 폴더** 선택 — 합칠 .docx 파일들이 들어 있는 폴더
3. **출력 파일** 확인 — 기본값은 `<입력폴더>/합본_YYYYMMDD_HHMM.docx`
4. **엔진**은 보통 `자동`으로 두면 됩니다.
5. **합치기 실행**

### 엔진 비교

| 엔진 | 머리글/페이지번호 보존 | 요구 |
|---|---|---|
| Word COM (자동·Word 설치 시) | 거의 완전 (각 원본이 별도 섹션·자체 머리글 유지) | Microsoft Word 설치 |
| docxcompose (Word 미설치 시) | 첫 문서의 머리글만 유지 — 후속 문서 머리글은 손실. 머리글 손실 경고 표시 | 없음 |

고품질 합본이 필요하면 Word가 설치된 PC에서 실행하세요.

### 파일 정렬

파일명 오름차순(자연 정렬)으로 합쳐집니다. 순서를 보장하려면 파일명에 번호를 붙이세요. 예: `01_서문.docx`, `02_본문.docx`, `10_부록.docx`.

### 자동 제외 파일

- Word 임시 잠금 파일: `~$*.docx`
- 숨김 파일: `.`로 시작
- 이전 실행 결과물: `합본_*.docx`
- 출력 파일 자체

### .doc 파일

레거시 `.doc` 파일은 합치기에서 제외됩니다(미리보기에 경고로 표시). 필요하면 Word에서 `.docx`로 다시 저장한 뒤 폴더에 넣으세요.

## 빌드 (개발자)

### macOS / Linux — 자동 테스트
```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -e ".[dev]"
pytest
```

Word COM 어댑터 테스트는 macOS/Linux에서 자동으로 건너뜁니다.

### Windows — .exe 빌드

**옵션 A — GitHub Actions (권장):** main 브랜치에 푸시하면 자동으로 `windows-latest` 러너에서 빌드되어 artifact로 `WordMerger-windows-exe`를 다운로드할 수 있습니다. 태그(`v*`)를 푸시하면 GitHub Release에도 자동 첨부됩니다.

워크플로 파일: [`.github/workflows/build.yml`](.github/workflows/build.yml)

다운로드:
1. GitHub 리포지토리 → Actions 탭 → 최근 워크플로 실행 클릭
2. 페이지 하단 "Artifacts" 섹션의 `WordMerger-windows-exe` 클릭

**옵션 B — Windows 머신에서 직접:** PowerShell에서
```powershell
pwsh -File build_exe.ps1
```
산출물: `dist\WordMerger.exe`

빌드 후 Word가 설치된 별도 머신에서 다음 통합 테스트를 권장합니다:
```powershell
pytest tests/test_word_com_merger.py -v
```

## 트러블슈팅

| 증상 | 해결 |
|---|---|
| "다음 파일이 다른 곳에서 열려 있습니다…" | Word에서 해당 파일을 닫고 다시 시도 |
| 출력 파일 권한 오류 | 출력 파일을 다른 위치(예: 바탕화면)로 변경 |
| 머리글이 첫 문서만 살아 있음 | 엔진을 `Word COM`으로 강제 (Word 설치 PC 한정), 또는 docxcompose 한계 수용 |
| Word 없는 PC에서 일부 OLE 개체 누락 | docxcompose의 알려진 한계 — 해당 PC에서 Word 설치 권장 |

## 설계 문서

- 설계: [`docs/superpowers/specs/2026-05-07-word-merger-design.md`](docs/superpowers/specs/2026-05-07-word-merger-design.md)
- 구현 계획: [`docs/superpowers/plans/2026-05-07-word-merger.md`](docs/superpowers/plans/2026-05-07-word-merger.md)

## 라이선스

(미정)
