# 논문 수집 자동화 (Auto Paper Collector)

[English](README.md) | **한국어**

연구 주제 하나를 정리된 논문 자료집으로 바꿔 주는 Windows용 도구입니다.
주제와 키워드 몇 개를 입력하면 학술 데이터베이스를 검색해 논문 순위를 매기고,
**오픈액세스(정당하게 무료 공개된)** PDF를 내려받은 뒤, 요약과 번역까지 담은 엑셀 한 장으로
정리합니다. 모든 조작은 내 PC에서 도는 웹 대시보드에서 합니다.

> 개인 연구용 도구입니다. 오픈액세스 논문만 받으며, 로그인·결제가 필요한 페이지는 건너뛰고,
> CAPTCHA는 항상 사람이 직접 풉니다.

## 화면

<p align="center">
  <img src="docs/screenshots/overview-ko.png" alt="대시보드: Claude 연동, 설정, 키워드 편수 확인" width="760">
</p>
<p align="center">
  <img src="docs/screenshots/pipeline-ko.png" alt="9단계 파이프라인 진행 상황" width="560">
</p>

화면 오른쪽 위 버튼으로 한국어/English를 바로 바꿀 수 있습니다 ([영어 화면](README.md#screenshots)).

---

## 주요 기능

- **균형 키워드 검색** — 모든 키워드가 같은 수의 후보를 내므로, 검색량이 많은 키워드 하나가
  결과를 독차지하지 않습니다.
- **설명 가능한 순위** — 논문마다 적합도 점수(키워드 일치 수, 정확 구문 일치, 제목 겹침, 인용수,
  최신성)를 엑셀에 남겨 *왜* 뽑혔는지 확인할 수 있습니다.
  최종 정렬: 인용수 → 적합도 → 제1저자 h-index → 출판연도.
- **여러 학술 소스** — OpenAlex · Crossref · Semantic Scholar · Unpaywall.
- **단계별 PDF 확보** — 직접 다운로드 → 헤드리스 브라우저 → 랜딩페이지 분석 →
  봇 확인이 필요한 경우 사람이 함께하는 실제 크롬 창.
- **엑셀이 단일 기준** — 모든 단계가 같은 엑셀(`PDF 확보 여부` = 확보/미확보)을 읽고 갱신하며,
  미확보 행은 노란색으로 표시됩니다.
- **자동 요약 + AI 번역** — PDF 본문으로 구조화 요약을 만들고 Claude로 번역합니다(선택).
- **로컬 웹 대시보드** — 실시간 로그, 실패한 단계부터 이어서 실행, 실행 기록, 한국어/English 화면 전환.
- **Windows 설치 파일** — Python·라이브러리·Playwright·크롬까지 자동으로 준비합니다.

## 파이프라인 (9단계)

| 단계 | 스크립트 | 하는 일 |
|---|---|---|
| 1 | `collect_papers_generic.py` | 메타데이터 수집·순위화 → `논문 list/{주제}_논문_list.xlsx` |
| 2 | `collect_pdfs_generic.py` | 오픈액세스 PDF 다운로드(Unpaywall / OpenAlex 링크) |
| 3 | `collect_pdfs_landing_generic.py` | 미확보분을 랜딩페이지로 재시도(사이트 API, HTML 분석, 헤드리스 브라우저) |
| 4 | `merge_and_update_generic.py` | PDF 폴더 병합, 엑셀 최신화·대조 검증, 미확보 노란색 표시 |
| 5 | `download_oa_pdf_generic.py` | 남은 오픈액세스 PDF를 실제 크롬 창으로 열기 — CAPTCHA는 사람이 처리 |
| 6 | `summarize_pdfs_generic.py` | 본문 추출 후 구조화 요약, 번역용 발췌 파일 생성 |
| 7 | *(Claude CLI)* | 발췌문을 Claude로 번역 |
| 8 | `merge_translation_generic.py` | 번역 결과를 엑셀에 병합 |
| 9 | `format_summary_excel.py` | 엑셀 서식 마무리 + 작업 파일 정리(휴지통으로) |

PowerShell에서 한 단계씩 실행하거나, `run_pipeline.py`로 1~5단계를 한 번에 돌릴 수도 있습니다.

## 설치

### 방법 A — 설치 파일 (권장)

1. [최신 릴리스](../../releases/latest)에서 `AutoPaperCollectorSetup.exe`를 내려받습니다.
2. 실행합니다. **"Windows의 PC 보호"** 창이 뜨면 **추가 정보 → 실행**을 누르세요
   (코드 서명이 없는 설치 파일이라 뜹니다. 아래 [「Windows의 PC 보호」 창이 뜨는 이유](#windows의-pc-보호-창이-뜨는-이유) 참고).
3. Python이 없으면 winget으로 자동 설치한 뒤, 필요한 라이브러리·Playwright 크로미움·
   구글 크롬을 준비합니다.
4. 바탕 화면이나 시작 메뉴의 **Auto Paper Collector**를 실행하면 브라우저에 대시보드가 열립니다.

> winget이 없는 오래된 PC에서는 아래 방법 B의 1번대로 Python을 먼저 설치하세요.

#### 「Windows의 PC 보호」 창이 뜨는 이유

설치 파일을 실행하면 Microsoft Defender SmartScreen이 아래처럼 파란 창을 띄우며 실행을 막을 수 있습니다.
정상적인 현상입니다.

- 이 설치 파일에는 **코드 서명이 없습니다.** 코드 서명 인증서는 유료이고, 이 프로그램은 무료 개인
  프로젝트입니다. 또 Windows는 내려받은 사람이 아직 적은 새 파일이면 내용과 관계없이 이 창을 띄웁니다.
- **바이러스가 발견됐다는 뜻이 아닙니다.** 백신이 실제로 위협을 찾으면 빨간색의 다른 경고가 뜹니다.

| ① **추가 정보**를 누릅니다 | ② **실행**을 누릅니다 |
| :---: | :---: |
| <img src="docs/screenshots/smartscreen-1.png" alt="Windows의 PC 보호 — 추가 정보" width="360"> | <img src="docs/screenshots/smartscreen-2.png" alt="Windows의 PC 보호 — 실행 (게시자: 알 수 없는 게시자)" width="360"> |

"게시자: 알 수 없는 게시자"라고 나오는 것도 서명이 없기 때문입니다.

**진짜 파일인지 확인하려면**

1. 이 저장소의 [릴리스](../../releases/latest) 페이지에서만 내려받으세요.
2. 원하면 파일의 SHA-256 값을 릴리스 페이지의 파일 옆에 적힌 `sha256:` 값과 비교해 보세요.
   PowerShell에서:
   ```powershell
   Get-FileHash "$env:USERPROFILE\Downloads\AutoPaperCollectorSetup.exe" -Algorithm SHA256
   ```
3. 설치 파일에 들어가는 소스 코드는 모두 이 저장소에 공개돼 있고, 직접 빌드할 수도 있습니다
   ([설치 파일 만들기](#설치-파일-만들기) 참고).

### 방법 B — 소스 코드로 실행

1. **Python 3.10 이상 설치** — [python.org](https://www.python.org/downloads/)에서 받습니다.
   설치 첫 화면 맨 아래 **`Add python.exe to PATH`를 반드시 체크**하세요.
   이걸 빠뜨리면 이후 단계가 전부 막힙니다. PowerShell에서 확인:
   ```powershell
   python --version
   ```
   > Python은 직접 설치해야 하는 유일한 프로그램입니다. 나머지를 자동 설치하는 스크립트도
   > 파이썬으로 만들어져 있어서, 파이썬이 먼저 있어야 돌릴 수 있기 때문입니다.
2. 코드 받기:
   ```powershell
   git clone <이 저장소 주소>
   cd auto-paper-collector
   ```
3. 나머지 자동 설치(라이브러리·Playwright 크로미움·크롬 점검):
   ```powershell
   python Download_program_for_thesis.py --yes
   ```
   직접 설치하려면:
   ```powershell
   pip install -r requirements.txt
   python -m playwright install chromium
   ```
4. `실행.bat`을 더블클릭하거나 아래 명령으로 대시보드를 엽니다.
   ```powershell
   python webapp/app.py
   ```
   `http://127.0.0.1:5175`에서 열립니다(내 PC 전용, 외부에 공개되지 않음).

### 선택 사항

- **Claude Code** — 7단계(번역)에만 필요합니다. [claude.ai/download](https://claude.ai/download)에서
  Claude 데스크톱 앱을 설치한 뒤 대시보드의 **Claude 연동하기**를 누르세요.
- **Poppler**(`pdftotext`) — 요약용 본문 추출 품질이 좋아집니다.
  `winget install oschwartz10612.Poppler`. 없으면 `pypdf`로 대신합니다.
- **진단** — `진단_실행.bat`이 Python·라이브러리·크롬·Playwright 상태를 점검합니다.

> 실행은 **Windows PowerShell이나 대시보드**에서 하세요. Spyder·주피터 같은 IDE 내장 콘솔에서는
> 사람 입력 대기와 크롬 제어가 제대로 동작하지 않습니다.

## 사용법

1. **주제**(파일 이름에 쓰일 짧은 라벨)와 **키워드**(한 줄에 하나)를 입력합니다.
2. **키워드 편수 확인**으로 키워드마다 실제 몇 편이 검색되는지 보고, 0편이거나 너무 적은 키워드는 바꿉니다.
3. **목표 편수**와 **이메일**(학술 API 정중 사용용)을 입력합니다.
4. **실행**을 누릅니다. 5단계에서 크롬 창에 CAPTCHA가 뜨면 직접 풀고 대시보드의
   **계속(Enter)**을 누르세요(그 논문을 건너뛰려면 `s` 전송).

대시보드에 튜토리얼(`/tutorial`)이 들어 있습니다.

### 결과물

| 파일 / 폴더 | 내용 |
|---|---|
| `논문 list/{주제}_논문_list.xlsx` | 논문 목록, 검색 근거(키워드·적합도 점수), 요약 |
| `{주제}_total_pdf/` | 확보한 PDF 모음 |

9단계가 끝나면 이 두 가지만 남습니다. 중간에 만든 작업 파일(중간 저장·백업 엑셀, 번역작업 파일,
작업 로그 `{주제}_작업이력.md`, 임시 폴더)은 **휴지통**으로 옮기므로 필요하면 되살릴 수 있습니다.
결과 폴더에 있는 다른 파일은 건드리지 않습니다.

## 이용 원칙

| | |
|---|---|
| **오픈액세스만** | 로그인·결제 페이지는 감지되면 건너뛰며, 우회하지 않습니다. |
| **사람 검증** | CAPTCHA는 자동으로 풀지 않습니다 — 사람이 직접 풉니다. |
| **정중한 요청** | 요청 사이에 간격을 두고, API에는 연락처 이메일을 함께 보냅니다. |
| **신원 은폐 없음** | 프록시·IP 위장 없이, 실제 브라우저의 정상 페이지 로드만 사용합니다. |

출판사 이용 약관과 소속 기관의 정책을 따르세요. 개인 연구 목적으로 사용하세요.

## 기술 스택

Python · Flask (Server-Sent Events) · pandas / openpyxl · requests · BeautifulSoup ·
Playwright · Selenium / undetected-chromedriver · pypdf · Claude Code CLI · Inno Setup

## 폴더 구조

```
auto-paper-collector/
├─ pipeline_config.py          # 주제·키워드·목표 편수·이메일·저장 위치
├─ collect_*.py / merge_*.py / download_oa_pdf_generic.py / summarize_*.py / format_*.py
├─ run_pipeline.py             # 콘솔에서 1~5단계 일괄 실행
├─ Download_program_for_thesis.py  # 실행 환경 자동 설치·점검
├─ 진단.py / 진단_실행.bat       # 설치 상태 진단
├─ 실행.bat                     # 실행 파일
├─ webapp/                     # Flask 대시보드 (app.py, pipeline_runner.py, 한/영)
├─ build_tools/                # 설치 파일 빌드 (Inno Setup)
├─ docs/screenshots/           # README에 쓰는 화면 이미지
└─ MD/                         # 설계 노트와 Claude Code용 실행 설명서
```

## 설치 파일 만들기

```powershell
winget install JRSoftware.InnoSetup
powershell -ExecutionPolicy Bypass -File build_tools\build.ps1
```

결과물은 `webapp\static\downloads\AutoPaperCollectorSetup.exe`에 생깁니다.
`webapp/app_version.py`의 버전과 같은 태그(예: `v1.0.0`)로 GitHub 릴리스를 만들고 첨부하세요.

## 문의

질문·기능 요청: **2002donghyun@naver.com**
(대시보드의 *문의 · 개선 요청* 칸을 써도 됩니다)

## 라이선스

[MIT](LICENSE) © 2026 DONGHYUN HAN
