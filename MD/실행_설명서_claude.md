# 논문 수집·요약 파이프라인 — 실행 설명서 (Claude Code용 반자동 런북)

이 문서는 **다른 PC의 Claude Code에게 "이 파일 읽고 그대로 실행해줘"라고 시키면, Claude Code가
파이프라인 전체를 반자동으로 진행하도록** 쓴 지시서입니다.
사람은 CAPTCHA·수동 다운로드처럼 **사람만 할 수 있는 순간에만** 개입합니다(완전 자동 아님, 그래도 됨).

> **시작하는 법(사람이 할 일):** 이 코드 묶음이 있는 폴더에서 Claude Code를 열고 이렇게 말하면 됩니다 —
> **"`MD/실행_설명서_claude.md` 읽고 그대로 파이프라인 실행해줘."**
> 그러면 Claude Code가 아래 순서대로 스크립트를 돌리고, 사람 개입이 필요할 때 멈춰서 안내합니다.

(설계 배경은 `CLAUDE.md`, 사용자용 안내는 저장소의 `README.ko.md` 참조)

---

## 0. 역할 분담 — 누가 무엇을 하나

이 파이프라인의 단계는 성격이 **세 가지**입니다. Claude Code는 이 구분을 반드시 지켜야 합니다.

| 유형 | 단계 | 실행 주체 | 이유 |
|---|---|---|---|
| **자동(배치)** | 1 수집 · 2 OA다운로드 · 3 랜딩 · 4 병합 · 6 요약 · 8 번역병합 · 9 서식 | **Claude Code가 자기 도구(Bash/PowerShell)로 직접 실행** | 사람 입력 없이 끝까지 돎(오류 시 EOF는 자동으로 '건너뜀' 처리) |
| **사람 개입(실제 창)** | 5 브라우저 최종 다운로드 | **실제 PowerShell 창에서 실행**(§4 방식) | CAPTCHA·수동 다운로드 대기(`input()`)는 진짜 콘솔에서만 사람이 Enter 가능 |
| **Claude Code가 직접 수행** | 7 번역 | **Claude Code(AI)가 파일을 읽고 번역해 저장** | 스크립트가 아니라 AI가 하는 일(§5) |

> ⚠️ **중요(사람 개입의 기술적 이유):** Claude Code가 5단계를 *자기 도구로* 실행하면, CAPTCHA
> 대기 `input()`이 사람을 기다리지 못하고 **즉시 EOF로 넘어가** CAPTCHA를 못 푼 채 실패합니다.
> 그래서 5단계는 반드시 **실제 PowerShell 창**(§4)에서 돌려야 사람이 개입할 수 있습니다.

---

## 1. 전제 조건 (실행 전 1회)

### 1-1. 환경
- **Windows PowerShell 창**에서 실행(Spyder·주피터 IDE 콘솔 금지 — `input()`·브라우저 제어 오작동).
- Python **3.10 이상**(설치 시 "Add python.exe to PATH" 체크).

### 1-2. 자동 설치
PowerShell에서 한 번 실행하면 라이브러리·Playwright 브라우저·Chrome 설치까지 처리:
```powershell
python Download_program_for_thesis.py
```
- 필요 라이브러리: requests, pandas, openpyxl, tqdm, beautifulsoup4, playwright,
  undetected-chromedriver, selenium, python-docx + `python -m playwright install chromium`.
- **요약(6단계)용 PDF 텍스트 추출:** Poppler(`pdftotext`) 권장, 없으면 pypdf로 자동 대체.
  (Poppler: `winget install oschwartz10612.Poppler` 후 PATH 등록. 없어도 pypdf로 동작.)

### 1-3. 파일 배치 (불변 조건)
모든 `*.py`(`pipeline_config.py` 포함)를 **같은 폴더에 함께** 둘 것("한 폴더 = 한 세트").
떨어지면 `import pipeline_config` 실패로 아무것도 안 돈다.

---

## 2. 설정 — Claude Code가 **반드시 사용자에게 먼저 물어봐야 하는 4가지 값**

이 파이프라인은 **다른 사용자도 재사용**하도록 만든 범용 도구입니다. `pipeline_config.py`에는
이전 실행자가 쓰던 값(예: TOPIC="OPAMP")이 **그대로 남아 있을 수 있으므로, Claude Code는 이 값을
그대로 쓰지 말고, 실행 전에 반드시 채팅으로 아래 4가지를 사용자에게 물어봐야 한다**(이미 대화에서
확실히 들은 값이 있다면 다시 묻지 않아도 됨):

1. **논문 주제(TOPIC)** — 파일/폴더/로그 이름에 쓰일 짧은 라벨 (예: "MCSA", "OPAMP")
2. **검색 키워드(KEYWORDS)** — 검색에 쓸 구문 목록. 여러 개일수록 정밀도↑ (비우면 TOPIC 한 단어로 검색됨을 안내)
3. **목표 수집 편수(TARGET_COUNT)** — 최종 엑셀에 담을 논문 수
4. **이메일(USER_EMAIL)** — OpenAlex/Unpaywall API 정중 사용(polite pool)용 이메일

### 2-1. 키워드 확정 전 필수: 실제 존재 편수 확인

OpenAlex는 `title_and_abstract.search`에서 **정확한 구문(phrase) 매칭**만 쓰므로, 사람이 그럴듯하게
지어낸 긴 검색 구문이 실제 논문 제목/초록에는 한 편도 안 걸리는 경우가 흔하다(예: "extended Kalman
filter rotor speed estimation" → 0편, 짧은 "rotor speed estimation" → 318편). **TARGET_COUNT를
아무리 올려도 실제 매치가 0인 키워드는 여전히 0편**이므로, 반드시 키워드를 확정하기 전에 아래처럼
각 키워드의 **실제 존재 편수**를 조회해 표로 보여주고, 사람에게 진행 여부를 물어야 한다.

```python
import requests
for kw in KEYWORDS:
    params = {"filter": f'title_and_abstract.search:"{kw}",language:en',
              "per-page": 1, "mailto": USER_EMAIL}
    r = requests.get("https://api.openalex.org/works", params=params, timeout=15)
    count = r.json().get("meta", {}).get("count", "?")
    print(f"{count:>6}  {kw}")
```
- 이 표를 사람에게 보여준 뒤, **"이대로 진행할지, 키워드를 바꿀지"를 반드시 물어보고 답을 받은 뒤에만**
  다음 단계(설정 반영)로 넘어간다. 0편이거나 지나치게 적은 키워드는 더 짧고 일반적인 구문으로
  바꾸도록 제안한다(예: 약어 활용 — "model reference adaptive system speed estimation"(4편) →
  "MRAS speed estimation"(43편)).

Claude Code는 사람이 최종 확정한 값을 받으면 `pipeline_config.py` 상단의
`TOPIC`/`TARGET_COUNT`/`KEYWORDS`/`USER_EMAIL`을 `Edit`으로 직접 반영하고,
**바뀐 값을 사용자에게 요약해 확인**시킨 뒤 §3 실행 순서로 넘어간다.

```python
TOPIC = "MCSA"            # 수집 주제 (파일/폴더/로그 이름에 사용)
TARGET_COUNT = 500        # 최종 엑셀 목표 논문 수
KEYWORDS = [ ... ]        # 검색 구문(비우면 TOPIC 한 단어). 여러 개일수록 정밀도↑
USER_EMAIL = "..."        # OpenAlex/Unpaywall 정중 사용용 이메일
# BASE_DIR = ""           # 비우면 이 폴더 자동 사용(옮겨도 자동 최신화)
```
- 산출물: `논문 list/`(엑셀), `{TOPIC}_total_pdf/`(최종 PDF), `작업기록/`(3단계 상태 json).
- **크롬 버전:** 손댈 필요 없습니다. `download_oa_pdf_generic.py`가
  **실행할 때마다 설치된 크롬 버전을 자동 감지**합니다(`_detect_chrome_major`).
  (예전에는 `CHROME_VERSION_MAIN`에 숫자를 박아뒀는데, 크롬이 자동 업데이트되면 브라우저 단계가
  통째로 죽는 문제가 실제로 발생해 자동 감지로 바꿨습니다.)

### 2-2. 이미 수집한 주제에 논문을 더 추가하고 싶을 때(추가 수집 `--append`)

같은 TOPIC으로 이미 한 번 실행한 뒤, **관련 키워드를 더 넣어 논문을 더 모으고 싶을 때** 쓴다.
기존 엑셀을 덮어쓰지 않고, 부족한 편수만 새로 찾아 뒤에 이어 붙인다(DOI 기준 자동 중복 제외,
기존 번호·PDF 확보 상태 그대로 유지).

```bash
python collect_papers_generic.py --append --max-papers 15
```
- `--max-papers`는 **"새 전체 목표 편수"**다(추가로 몇 편이 아니라 최종 합계). 예: 기존 10편 +
  `--max-papers 15` → 부족한 5편만 새로 검색해 11~15번으로 추가.
- 이미 `--max-papers` 이상이면 아무것도 하지 않고 종료(안전).
- 새 키워드를 검색에 반영하려면 먼저 `pipeline_config.py`의 `KEYWORDS`에 원하는 구문을 추가한
  뒤 이 명령을 실행한다(§2-1처럼 실제 존재 편수를 먼저 확인하는 걸 권장).
- 추가 수집 뒤에는 평소처럼 2~9단계(§3)를 그대로 이어서 돌리면 된다 — 새로 추가된 번호만
  자동으로 "미확보"이므로 PDF 다운로드도 그 번호들만 새로 시도된다.
- **주의:** 논문 목록이 아니라 **1단계를 그냥(‑‑append 없이) 다시 돌리면 전체가 새로 계산되어
  덮어써진다**(번호 재배정 자체는 §2-1을 거쳐 고친 5개 스크립트가 안전하게 처리하지만, 그 사이에
  목록에서 빠진 논문의 PDF는 `{TOPIC}_total_pdf`에 "고아"로 남는다). 기존 목록을 유지하려면
  반드시 `--append`를 쓸 것.

---

## 3. 실행 순서 (Claude Code가 이 순서대로)

### 3-A. 수집 파이프라인
| 순서 | 명령 | 유형 | 입력 → 출력 |
|---|---|---|---|
| 1 | `python collect_papers_generic.py` | 자동 | 학술 API → `논문 list/{TOPIC}_논문_list.xlsx` (전부 '미확보') |
| 2 | `python collect_pdfs_generic.py --use-browser` | 자동 | 엑셀 PDF URL → `{TOPIC}_pdf/` + '확보' 갱신 |
| 3 | `python collect_pdfs_landing_generic.py` | 자동 | 미확보분 재시도 → `작업기록/{TOPIC}_landing_state.json` |
| 4 | `python merge_and_update_generic.py` | 자동 | `_pdf` → `{TOPIC}_total_pdf/` + 엑셀 최신화 |
| 5 | `python download_oa_pdf_generic.py` | **사람 개입** | 남은 미확보 크롬 다운로드 → 완료 후 `_pdf`·`_dl_tmp` 삭제(total만 남김) |

> **CAPTCHA는 사람이 직접 풉니다** — 이건 예외 없음(`CLAUDE.md` §10-1).

### 3-B. 요약·설명 (후처리)
| 순서 | 명령/작업 | 유형 | 역할 |
|---|---|---|---|
| 6 | `python summarize_pdfs_generic.py --export-translation` | 자동 | 한글 구조화 요약 채움 + 설명용 영문 발췌(`번역작업/번역요청_XX.txt`+manifest) 생성 |
| 7 | **Claude Code가 직접 번역** (§5) | AI 수행 | `번역요청_XX.txt` 읽어 `번역결과_XX.txt` 저장 |
| 8 | `python merge_translation_generic.py` | 자동 | manifest 기준으로 '요약'에 `• 설명:` 병합 |
| 9 | `python format_summary_excel.py` | 자동 | '요약' 열 서식 + 작업 파일(checkpoint·백업 엑셀, 번역작업, 작업기록, 작업이력.md, 임시 폴더)을 휴지통으로. `--no-cleanup`이면 서식만 |

---

## 4. ★ 사람 개입 단계(5) 실행법 — 실제 창에서

Claude Code는 5단계를 **자기 도구로 직접 실행하지 말고**, 아래 (A) 또는 (B)로 처리한다.

### (A) Claude Code가 별도 PowerShell 창을 띄우는 방식 (권장 — 더 자동)
Claude Code가 PowerShell 도구로 아래를 실행하면 **새 콘솔 창**이 뜨고, 그 창은 진짜 stdin이 있어
사람이 직접 Enter를 누를 수 있다:
```powershell
Start-Process powershell -ArgumentList '-NoExit','-Command','cd ""<이 폴더 경로>""; python download_oa_pdf_generic.py'
```
그 뒤 Claude Code는 사람에게 이렇게 안내하고 **대기**한다:
> "새로 뜬 PowerShell 창에서 진행됩니다. 크롬 창에 **CAPTCHA/퍼즐이 뜨거나 수동 다운로드가 필요하면
> 직접 처리하고 그 창에서 Enter**를 눌러주세요. 창의 작업이 끝나면 저에게 '끝났어'라고 알려주세요."

사람이 완료를 알리면 Claude Code가 다음 단계(6→…)를 이어간다.

### (B) 사람이 직접 실행하는 방식 (더 단순·확실)
Claude Code는 사람에게 **직접 실행할 명령만 제시**하고, 나머지 단계는 자동으로 처리한다:
```bash
python download_oa_pdf_generic.py
```
사람이 그 창에서 CAPTCHA·수동 다운로드를 처리하고, 끝나면 Claude Code에게 알린다.

### 그 창에서 사람이 보게 되는 대기 문구(그대로 대응하면 됨)
- 브라우저(5): `크롬 창에서 PDF를 직접 받은 뒤 Enter를 누르세요 (건너뛰려면 s 입력 후 Enter)...`
- 엑셀 잠금(공통): `엑셀에서 이 파일을 닫은 뒤 Enter... (건너뛰려면 s)` → **엑셀을 닫고 Enter**.

> **윤리 준수:** CAPTCHA는 **사람이** 푼다(Claude Code 자동 해결 금지). 로그인·결제 우회 금지. 오픈액세스만.

---

## 5. ★ 7단계 번역 — Claude Code가 그대로 수행할 지시

**이 단계에는 실행할 스크립트가 없다.** 번역은 Claude Code(AI)가 직접 파일을 읽고 써서 한다.
Claude Code는 6단계가 끝나 `번역작업/번역요청_XX.txt`들이 생기면, **아래를 그대로 수행**한다:

1. `번역작업/` 폴더의 `번역요청_*.txt`를 **번호 순서대로 전부** `Read`로 읽는다.
2. 각 파일의 **모든 줄**을 자연스러운 한글 한 문장으로 번역한다. 규칙:
   - **줄 수를 원문과 똑같이 유지**(1편=1줄, 빈 줄 추가/삭제 금지 — manifest 매칭의 근거).
   - 줄 앞 **`[001]` 번호 태그는 그대로** 둔다.
   - **수치·단위·대문자 약어(FFT, MCSA, SVM, 5.5kW 등)는 번역하지 말고 그대로** 둔다.
3. 번역 결과를 같은 폴더에 **`번역결과_XX.txt`**(번호 XX는 요청 파일과 동일)로 `Write` 저장(UTF-8).
4. 모든 조각을 저장한 뒤 8단계(`merge_translation_generic.py`)를 실행한다.

> **사람이 직접 시키고 싶을 때의 문장(방법 ①):** 위를 굳이 설명서에 맡기지 않고 사람이 채팅으로
> **"번역작업 폴더의 번역요청_*.txt를 전부 읽어 한글로 번역해 번역결과_XX.txt로 저장해줘.
> 줄 수와 [번호] 태그는 유지"** 라고 입력해도 동일하게 동작한다.
> **즉 "번역 명령"은 Python 코드가 아니라, 이 지시문(설명서의 이 절 또는 사람의 이 문장)이다.**

---

## 6. 실행 전 체크리스트
- [ ] PowerShell에서 실행(Spyder 금지)
- [ ] `pipeline_config.py`의 TOPIC/TARGET_COUNT/KEYWORDS 설정
- [ ] 모든 `.py`가 같은 폴더에 함께 있음
- [ ] **엑셀 파일을 닫아둠**(열려 있으면 저장 시 PermissionError)
- [ ] Chrome 설치 (버전은 실행할 때 자동 감지)
- [ ] 수집 직후 **엑셀 상위 제목이 주제와 맞는지** 사람이 의미 검증

---

## 7. 검증(다른 PC 최종 확인) — 순서대로
1. `python Download_program_for_thesis.py` → 라이브러리·크롬·파일배치 점검 통과?
2. `python -c "import pipeline_config as cfg; print(cfg.OUTPUT_XLSX)"` → 경로 정상 출력?
3. **소량 테스트:** `TARGET_COUNT=10`으로 낮춰 1→2단계만 → 엑셀 10행·PDF 몇 편 생성 확인.
4. 요약 테스트: `python summarize_pdfs_generic.py --limit 3 --export-translation` → 요약 3편 + 번역요청 파일 생성 확인.
5. 문제없으면 `TARGET_COUNT`를 목표값으로 올려 전체 실행.

---

## 8. 문제 해결
| 증상 | 원인 | 대처 |
|---|---|---|
| `ModuleNotFoundError` | 라이브러리 미설치 / 파일 분산 | `Download_program_for_thesis.py` 실행, 같은 폴더 확인 |
| `InvalidSessionIdException` | 크롬 버전 불일치(업데이트 직후 등) | `진단_실행.bat`으로 `[3] 크롬 버전` 확인 후 재실행 |
| CAPTCHA 대기가 그냥 넘어감 | Claude Code 도구로 직접 실행(stdin 없음) | 5단계는 §4(A/B) 실제 창에서 실행 |
| `PermissionError`(엑셀) | 엑셀 열려 있음 | 엑셀 닫고 재시도 |
| `Executable doesn't exist`(3단계) | Playwright 브라우저 미설치 | `python -m playwright install chromium` |
| `ChunkedEncodingError` | 서버 연결 일시 끊김 | 자동 1회 재시도 후 그 편만 실패 처리(정상) |
| 번역병합 `[검증실패]` | 번역결과 줄 수 ≠ 대상 편수 | 해당 조각만 다시 번역(줄 수·태그 유지) |
| 요약 '설명' 빈 논문 | 스캔/인코딩 PDF라 추출 실패 | Claude Code가 해당 PDF 직접 열어 수동 요약 |

---

## 9. Claude Code에게 (오케스트레이션 지침)
- **시작점:** 사람이 "이 설명서 읽고 실행해줘"라고 하면, **먼저 §2의 4가지 값(논문 주제·키워드·
  목표 수집수·이메일)을 채팅으로 묻고**, **§2-1대로 키워드별 실제 존재 편수를 OpenAlex에서 조회해
  표로 보여준 뒤 진행/키워드 변경 여부를 반드시 물어** 확정한 값을 `pipeline_config.py`에 반영하고,
  그 다음 §3 순서대로 진행하되 §0 역할 분담을 지킨다. 이미 대화에서 값을 확실히 들었다면 다시 묻지
  않는다.
- **exit 0 ≠ 정확.** 각 단계 후 산출물(엑셀 제목·행수·PDF 수)을 직접 검토해 품질을 판단한다.
- **5단계(사람 개입)는 자기 도구로 직접 실행하지 말 것** — §4(A) 새 창 또는 (B) 사람 실행으로.
  CAPTCHA는 사람이 푼다(자동 해결 금지).
- **7단계 번역은 스크립트가 아니라 네가 직접** 한다(§5): 줄 수·`[번호]` 태그·수치/약어 유지.
- 윤리적 하한선(CLAUDE.md 9장) 준수: 오픈액세스만, 로그인/결제 우회 금지, IP 위장 금지.
- 코드를 고치면 `내_수정내역.md`에 `날짜 — 변경 — 이유` 한 줄 남길 것.
