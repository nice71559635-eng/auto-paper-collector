"""논문 수집 파이프라인 공용 설정.

★ 여기(아래 '편집하세요' 구역)만 바꾸면 주제/개수가 세 스크립트 전체에 반영됩니다.
  - collect_papers_generic.py       (메타데이터 수집)
  - collect_pdfs_generic.py         (오픈액세스 PDF 다운로드)
  - collect_pdfs_landing_generic.py (랜딩페이지 하이브리드 보강)
"""
from pathlib import Path

# ==================== 여기를 편집하세요 ====================
TOPIC = "OPAMP"          # 수집할 주제 라벨. 예: "OPAMP", "MCSA". (파일명/폴더명/로그에 사용)

TARGET_COUNT = 50     # 최종 Excel에 저장할 논문 목표 개수. 예: 400

# 균형 후보 수집 배수(γ).
# 키워드 수를 K, 목표 논문 수를 N이라 할 때 키워드별 후보 수는
# q = ceil(CANDIDATE_MULTIPLIER * N / K) 로 계산됩니다.
# 예: N=50, K=5, γ=2.0 -> 각 키워드 20편, 총 후보 최대 100편(중복 제거 전)
CANDIDATE_MULTIPLIER = 2.0

KEYWORDS = [
     "operational amplifier",
     "CMOS operational amplifier"
]

USER_EMAIL = ""           # OpenAlex/Unpaywall 정중 사용용 이메일
BASE_DIR = r""                                    # 결과 저장 폴더. 비워두면 이 파일이 있는 폴더를
                                                 # 자동 사용(폴더를 옮겨도 자동 최신화). 특정 폴더에
                                                 # 저장하려면 경로 입력. 예: r"D:\papers"
MAX_PAGES_PER_KEYWORD = 5                        # 키워드당 OpenAlex 최대 페이지(페이지당 200편)
# =========================================================

# --- 아래는 자동 계산(편집 불필요) ---
if not KEYWORDS:
    KEYWORDS = [TOPIC]

# BASE_DIR이 비어 있으면 이 설정 파일이 있는 폴더를 기준으로 사용(이동해도 자동 최신화)
BASE = Path(BASE_DIR) if BASE_DIR else Path(__file__).resolve().parent
# 엑셀 산출물은 BASE 아래 '논문 list' 폴더에 모아 둔다(고정 경로 아님 — BASE 기준 상대경로라 폴더를 옮겨도 자동 최신화).
XLSX_DIR = BASE / "논문 list"
XLSX_DIR.mkdir(parents=True, exist_ok=True)
OUTPUT_XLSX = str(XLSX_DIR / f"{TOPIC}_논문_list.xlsx")
CHECKPOINT_XLSX = str(XLSX_DIR / f"{TOPIC}_논문_list_checkpoint.xlsx")
LOG_MD = str(BASE / f"{TOPIC}_작업이력.md")
PDF_DIR = BASE / f"{TOPIC}_pdf"
LANDING_STATE = str(BASE / f"{TOPIC}_landing_state.json")
