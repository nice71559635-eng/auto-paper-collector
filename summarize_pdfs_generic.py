# -*- coding: utf-8 -*-
"""[범용] 수집한 PDF를 읽어 논문별 '요약'을 만들어 엑셀의 '요약' 컬럼(비고 옆)에 채운다.

[방식 A] 한글 구조화 요약 (번역 불필요, 무료)
  본문에서 '논문마다 다른 부분'만 뽑아 한글 라벨로 정리한다.
    [기법] 사용 기법·약어      [실험조건] 정격/전압/주파수/회전수
    [대상 결함] 다룬 고장 유형  [성능] 정확도 등 수치   [데이터] 샘플 수·실험/시뮬레이션
  수치와 기법 약어(FFT, MCSA, CNN 등)는 번역하지 않는다 — 번역하면 오히려 알아보기 어려움.
  자주 쓰이는 전문용어는 GLOSSARY로 한글 병기한다(주제에 맞게 자유롭게 추가 가능).

[방식 B] '설명'(서술 요약) 채우기 — Claude 직접 번역 절차
  1) --export-translation 으로 초록·결론의 영어 원문 발췌를 조각 파일(번역작업/번역요청_XX.txt)
     + manifest(줄 순서=번호)로 저장한다.
  2) Claude(이 어시스턴트)가 각 번역요청 파일을 읽고 한글로 번역해 번역작업/번역결과_XX.txt 로 저장한다.
     (외부 웹 번역기는 쓰지 않는다. 과거 linnk.ai 방식은 무료 한도로 중단돼 폐기했다.)
  3) merge_translation_generic.py 가 manifest 기준으로 '요약' 컬럼에 '• 설명:' 줄을 덧붙인다.

동작:
  [1] {TOPIC}_total_pdf 에서 파일명 앞 [번호]로 엑셀 행과 PDF를 매칭
  [2] PDF 본문 텍스트 추출(pdftotext 우선, 실패 시 pypdf)
  [3] 한글 구조화 요약 생성 -> 엑셀 '요약' 컬럼(비고 옆, 없으면 자동 생성)
  * 해당 번호의 PDF가 없으면 자동으로 건너뛰고 다음 논문 진행

실행(Windows PowerShell):
    python summarize_pdfs_generic.py                        # 요약이 빈 행만 채움(이어하기)
    python summarize_pdfs_generic.py --force                # 이미 있는 요약도 다시 생성
    python summarize_pdfs_generic.py --limit 10             # 앞 10편만(테스트)
    python summarize_pdfs_generic.py --export-translation   # 설명용 영문 발췌 파일(+manifest) 생성
"""
import argparse
import json
import re
import subprocess
import sys
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

sys.path.insert(0, str(Path(__file__).resolve().parent))
import pipeline_config as cfg

try:
    sys.stdout.reconfigure(encoding="utf-8")
except AttributeError:
    pass

EXCEL = Path(cfg.OUTPUT_XLSX)
TOTAL_PDF_DIR = cfg.BASE / f"{cfg.TOPIC}_total_pdf"
TRANS_DIR = cfg.BASE / "번역작업"          # 번역요청/번역결과 파일 보관 폴더

SUMMARY_COL = "요약"
NOTE_COL = "비고"
MAX_SUMMARY_CHARS = 900
SAVE_EVERY = 25
CHUNK_CHARS = 15000                         # 번역기 1회 붙여넣기 최대 글자 수(사이트 한도 20,000자)
CHUNK_ITEMS = 45                            # 조각당 최대 논문 수

NUM_RE = re.compile(r"^(\d+)-")

# pypdf 미설치 경고를 논문마다 반복 출력하지 않기 위한 1회성 플래그(extract_text에서 사용)
_PYPDF_WARNED = False

# 전문용어 한글 병기 사전 — 주제가 바뀌면 여기에 추가하면 된다.
GLOSSARY = {
    "broken rotor bar": "회전자 바 파손",
    "rotor bar": "회전자 바",
    "bearing": "베어링 결함",
    "air gap eccentricity": "공극 편심",
    "eccentricity": "편심",
    "stator winding": "고정자 권선",
    "inter-turn": "층간 단락",
    "shorted turn": "권선 단락",
    "short circuit": "단락",
    "misalignment": "축 정렬 불량",
    "demagnetization": "감자",
    "gear": "기어 결함",
    "open circuit": "개방 회로",
    "load torque": "부하 토크",
    "wavelet": "웨이블릿 변환",
    "neural network": "신경망",
    "deep learning": "딥러닝",
    "machine learning": "기계학습",
    "convolutional": "합성곱 신경망(CNN)",
    "support vector machine": "서포트벡터머신(SVM)",
    "fuzzy": "퍼지 이론",
    "genetic algorithm": "유전 알고리즘",
    "finite element": "유한요소해석",
    "spectrum analysis": "스펙트럼 해석",
}

SECTION_PATTERNS = {
    "abstract": r"abstract|summary",
    "method": r"method(?:s|ology)?|experimental(?:\s+setup)?|materials\s+and\s+methods|proposed\s+\w+|test\s+rig",
    "result": r"results?(?:\s+and\s+discussion)?|discussion|findings",
    "conclusion": r"conclusions?(?:\s+and\s+future\s+work)?|concluding\s+remarks",
}
NEXT_HEAD = (r"abstract|summary|introduction|related\s+work|background|method(?:s|ology)?|experimental|"
             r"materials\s+and\s+methods|results?|discussion|conclusions?|references|acknowledg\w*")

ACR_STOP = {"IEEE", "PDF", "DOI", "ISBN", "IEE", "USA", "UK", "AND", "THE", "FIG", "TABLE",
            "III", "II", "IV", "AC", "DC", "IET", "MDPI", "CC", "BY", "ISSN", "VOL", "NO"}


def number_of(name):
    """PDF 파일명 앞머리의 번호를 뽑아 3자리 문자열로 반환('7-foo.pdf' -> '007')."""
    m = NUM_RE.match(str(name))
    return m.group(1).zfill(3) if m else None


def content_key(name_or_stem):
    """파일명에서 앞의 '번호-' 접두어를 뗀 나머지(제목+저자+연도)로 논문 '내용'을 식별.

    번호는 1단계를 다시 돌리면(키워드 변경 등) 같은 TOPIC이라도 논문마다 재배정될 수 있어
    번호만으로 매칭하면 total_pdf에 남은 '다른 논문'의 PDF를 지금 엑셀의 같은 번호 논문으로
    착각해 엉뚱한 논문 내용을 요약해버릴 수 있다(실제로 재현됨). 제목/저자/연도가 실제로
    같아야만 일치하는 이 키로 매칭해야 한다.
    """
    name = str(name_or_stem)
    if name.lower().endswith(".pdf"):
        name = name[:-4]
    name = NUM_RE.sub("", name)
    return re.sub(r"[^\w.\-]", "_", name, flags=re.UNICODE)


def extract_text(pdf_path):
    """PDF에서 본문 텍스트를 추출한다. pdftotext(정확·빠름) 우선, 실패 시 pypdf 대체.

    1) pdftotext(Poppler CLI)를 '-'(표준출력)로 실행 → 레이아웃 엔진 기반이라 다단 편집·
       표가 섞인 논문도 잘 뽑는다. 결과가 300자 초과면 '성공'으로 보고 그대로 사용.
       (timeout=120초, decode는 깨진 바이트를 무시하는 'ignore'로 안전 처리)
    2) pdftotext가 없거나(미설치) 결과가 빈약하면 pypdf로 대체 — 순수 파이썬이라
       외부 프로그램 없이 동작하지만 복잡한 레이아웃엔 덜 정확. 앞 30페이지만 읽는다
       (논문 본문·결론은 대개 그 안에 있고, 참고문헌까지 다 읽으면 잡음만 늘기 때문).
    3) 둘 다 실패하면 빈 문자열 → 상위에서 '스캔 이미지 PDF' 등으로 처리.
    """
    try:
        out = subprocess.run(["pdftotext", str(pdf_path), "-"], capture_output=True, timeout=120)
        txt = out.stdout.decode("utf-8", "ignore")
        if len(txt.strip()) > 300:            # 300자 이하 = 추출 거의 실패 → pypdf로 넘어감
            return txt
    except Exception:                          # pdftotext 미설치/타임아웃/오류 → 조용히 대체
        pass
    try:
        from pypdf import PdfReader
    except ImportError:
        # pypdf 미설치 + Poppler 미설치이면 '모든' 논문이 추출 실패로 처리돼, 원인을 모른 채
        # 요약이 통째로 비는 사고가 난다(실제 발생). 조용히 넘어가지 말고 크게 알린다.
        global _PYPDF_WARNED
        if not _PYPDF_WARNED:
            _PYPDF_WARNED = True
            print("\n" + "!" * 70, flush=True)
            print("[중요] PDF 본문 추출기가 하나도 없습니다 — 요약이 전부 실패합니다.", flush=True)
            print("  원인: Poppler(pdftotext) 미설치 + pypdf 미설치", flush=True)
            print("  해결: 아래 중 하나를 실행한 뒤 6단계(요약)를 --force로 다시 돌리세요.", flush=True)
            print(f"     {sys.executable} -m pip install pypdf", flush=True)
            print("     (또는) python Download_program_for_thesis.py", flush=True)
            print("!" * 70 + "\n", flush=True)
        return ""
    try:
        reader = PdfReader(str(pdf_path))
        return "\n".join((p.extract_text() or "") for p in reader.pages[:30])  # 앞 30p만
    except Exception:
        return ""                              # 이 PDF만 실패(스캔 이미지 등)


def clean(text):
    """추출 원문을 후속 정규식 처리가 쉽도록 표준화한다.

    - \\r → \\n            : OS별 개행문자 통일
    - '-\\n' 제거          : 줄 끝에서 하이픈으로 잘린 단어(예: 'mo-\\ntor')를 'motor'로 복원
    - 연속 개행 → ' \\n '   : 줄바꿈을 공백으로 감싼 단일 마커로 정규화(섹션 경계 탐지에 활용)
    - 연속 공백/탭 → 공백 1칸 : 간격 잡음 제거
    """
    text = text.replace("\r", "\n")
    text = re.sub(r"-\n\s*", "", text)         # 하이픈 줄바꿈 이음
    text = re.sub(r"\n+", " \n ", text)        # 개행 정규화
    return re.sub(r"[ \t]+", " ", text)        # 공백 압축


def find_section(text, key, max_chars=1800):
    """본문에서 특정 섹션(abstract/method/result/conclusion)의 텍스트 블록을 잘라온다.

    동작:
      1) 먼저 '한 줄 전체가 제목'인 형태를 찾는다(예: 줄 통째로 '3. Conclusion').
         정규식 앞부분 '(?:\\d+\\.?\\d*\\s*)?'는 '3.' 같은 번호 접두어를 허용.
      2) 못 찾으면 완화해서 '단어 뒤에 :.- 가 붙은' 인라인 제목도 허용.
      3) 그래도 없으면 빈 문자열.
      4) 제목을 찾으면 그 뒤부터 '다음 섹션 제목(NEXT_HEAD)'이 나오기 직전까지를 블록으로 잡되,
         다음 제목이 없으면 max_chars까지만(폭주 방지).
    반환: 해당 섹션 본문(최대 max_chars자).
    """
    pat = SECTION_PATTERNS[key]
    # (1) 줄 전체가 제목인 경우 (?im: 여러 줄 + 대소문자 무시)
    m = re.search(rf"(?im)^\s*(?:\d+\.?\d*\s*)?(?:{pat})\s*[:.\-]?\s*$", text)
    if not m:
        # (2) 인라인 제목 완화 매칭
        m = re.search(rf"(?i)\b(?:{pat})\b\s*[:.\-]", text)
    if not m:
        return ""                              # (3) 섹션 없음
    start = m.end()
    # (4) 다음 섹션 제목 위치 = 이 섹션의 끝
    nxt = re.search(rf"(?im)^\s*(?:\d+\.?\d*\s*)?(?:{NEXT_HEAD})\s*[:.\-]?\s*$", text[start:])
    end = start + (nxt.start() if nxt else max_chars)
    return text[start:end][:max_chars].strip()


def sentences(block):
    """텍스트 블록을 '요약에 쓸 만한 온전한 문장'들로 분리·선별한다.

    - 개행을 공백으로 합친 뒤, 마침표/물음표/느낌표 다음에 대문자/여는괄호로 시작하는
      지점에서 문장 분할(약어의 소수점 등은 대문자 시작이 아니라 대체로 안 잘림).
    - 잡음 문장 배제:
        · 40자 미만/400자 초과(파편·표 캡션·과도하게 긴 병합문 제거)
        · 알파벳 비율 60% 미만(수식·표·기호 덩어리 제거)
        · copyright/doi/http/@/www 포함(저작권 고지·URL 등 메타 제거)
    반환: 걸러진 문장 리스트(초록·결론에서 서술 발췌할 때 사용).
    """
    block = re.sub(r"\s*\n\s*", " ", block)                      # 개행 → 공백
    out = []
    for s in re.split(r"(?<=[.!?])\s+(?=[A-Z(])", block):        # 문장 경계 분할
        s = s.strip()
        if len(s) < 40 or len(s) > 400:                         # 길이 필터
            continue
        if sum(c.isalpha() for c in s) < len(s) * 0.6:          # 알파벳 비율 필터(수식/표 제거)
            continue
        if re.search(r"(?i)(copyright|all rights reserved|doi:|http|@|www\.)", s):  # 메타 제거
            continue
        out.append(s)
    return out


# ---------- [방식 A] 한글 구조화 요약 ----------
def _flat(t):
    """사전 매칭 전용으로 개행 마커를 공백으로 되돌린 텍스트.

    clean()은 섹션 경계를 찾으려고 개행을 공백+개행+공백 마커로 남겨 둔다. 그 상태로
    사전을 대조하면, PDF에서 두 단어 이상 키워드가 줄바꿈으로 쪼개져 추출됐을 때
    (예: 'broken rotor bar'가 'broken' + 개행 + 'rotor bar') 매칭되지 않아
    정작 핵심 결함을 놓친다. 재현 검증 중 실제로 발견된 문제다.
    """
    return re.sub(r"\s+", " ", t).lower()


def kf_techniques(t):
    """기법 약어(대문자 2~6자, 3회 이상 등장) + 사전에 있는 기법 용어."""
    freq = {}
    for a in re.findall(r"\b([A-Z]{2,6})\b", t):
        if a not in ACR_STOP:
            freq[a] = freq.get(a, 0) + 1
    acrs = [a for a, c in sorted(freq.items(), key=lambda x: -x[1]) if c >= 3][:6]
    low = _flat(t)
    terms = [f"{k}({v})" for k, v in GLOSSARY.items()
             if k in low and any(w in k for w in
                                 ("wavelet", "neural", "learning", "convolutional",
                                  "support vector", "fuzzy", "genetic", "finite", "spectrum"))]
    return acrs + terms[:3]


def kf_specs(t):
    """정격·전압·주파수·회전수 등 실험 대상 사양."""
    out, seen = [], set()
    for v, u in re.findall(r"(?i)\b(\d{1,4}(?:\.\d+)?)\s*(kW|hp|kV|V|Hz|kHz|rpm|r/min|A|Nm)\b", t):
        s = f"{v}{u}"
        if s.lower() not in seen:
            seen.add(s.lower())
            out.append(s)
        if len(out) >= 6:
            break
    return out


def kf_faults(t):
    """다룬 고장·결함 유형(사전 우선, 없으면 'X fault' 패턴)."""
    low, out = _flat(t), []
    for k, v in GLOSSARY.items():
        if k in low and any(w in k for w in
                            ("bar", "bearing", "eccentric", "winding", "turn", "short",
                             "misalign", "demagnet", "gear", "open circuit")):
            out.append(f"{k}({v})")
    if not out:
        for m in re.findall(r"(?i)\b([a-z]+(?:\s+[a-z]+)?)\s+(?:fault|failure|defect)s?\b", t):
            m = m.strip().lower()
            if 3 < len(m) < 28 and m not in out:
                out.append(m)
    return out[:4]


def kf_perf(t):
    """정확도 등 성능 수치."""
    out = []
    for name, val in re.findall(
            r"(?i)\b(accuracy|precision|recall|f1[- ]?score|error rate)\D{0,20}?(\d{1,3}(?:\.\d+)?)\s*%", t):
        s = f"{name.lower()} {val}%"
        if s not in out:
            out.append(s)
        if len(out) >= 4:
            break
    return out


def kf_data(t):
    """데이터 규모 및 실험/시뮬레이션 구분."""
    out = []
    m = re.search(r"(?i)\b(\d{2,6})\s+(samples|instances|images|signals|records|datasets?)\b", t)
    if m:
        out.append(f"{m.group(1)} {m.group(2).lower()}")
    low = _flat(t)
    kinds = []
    if re.search(r"(?i)\b(experimental setup|test rig|test bench|laboratory)\b", low):
        kinds.append("실험 기반")
    if re.search(r"(?i)\b(simulat\w+|finite element|matlab|simulink)\b", low):
        kinds.append("시뮬레이션 병행")
    out += kinds
    return out


def build_summary_ko(text):
    """한글 라벨 + 수치/기법으로 구성된 구조화 요약(번역 불필요)."""
    t = clean(text)
    if len(t.strip()) < 300:
        return "", "본문 텍스트 추출 불가(스캔 이미지 PDF 가능성)"

    parts = []
    for label, vals in (
        ("기법", kf_techniques(t)),
        ("실험조건", kf_specs(t)),
        ("대상 결함", kf_faults(t)),
        ("성능", kf_perf(t)),
        ("데이터", kf_data(t)),
    ):
        if vals:
            parts.append(f"[{label}] " + ", ".join(vals))

    if not parts:
        return "", "특징 추출 실패(본문 구조 불명확)"
    s = "\n".join(parts)
    return (s[:MAX_SUMMARY_CHARS].rstrip() + " …") if len(s) > MAX_SUMMARY_CHARS else s, ""


# ---------- [방식 B] 번역용 영문 서술 추출 ----------
def extract_prose_en(text, max_sents=3):
    """초록·결론에서 서술 문장만 뽑는다(번역 대상)."""
    t = clean(text)
    picks = []
    ab = find_section(t, "abstract")
    picks += sentences(ab)[:2] if ab else sentences(t[:3000])[:2]
    co = find_section(t, "conclusion") or find_section(t, "result")
    if co:
        picks += sentences(co)[:1]
    return " ".join(picks[:max_sents]).strip()


def write_translation_files(rows):
    """번역요청 파일 + manifest 저장.

    안전 설계:
      - 1편 = 1줄, 빈 줄 없음  -> 줄 수만 보존되면 '위치'로 정확히 되돌릴 수 있다.
      - manifest(.json)에 줄 순서대로 번호를 따로 저장 -> 번역문의 [001] 태그가
        지워지거나 변형돼도 매칭이 깨지지 않는다(태그는 교차검증용 보조 수단).
      - 조각당 CHUNK_ITEMS편으로 작게 -> 문제가 생겨도 그 조각만 다시 하면 된다.
    """
    TRANS_DIR.mkdir(parents=True, exist_ok=True)
    for pat in ("번역요청_*.txt", "번역요청_*.manifest.json"):
        for old in TRANS_DIR.glob(pat):
            old.unlink()

    chunks, cur, size = [], [], 0
    for num, prose in rows:
        prose = re.sub(r"\s+", " ", prose).strip()      # 줄바꿈 제거 = 1편 1줄 보장
        line = f"[{num}] {prose}"
        if cur and (len(cur) >= CHUNK_ITEMS or size + len(line) > CHUNK_CHARS):
            chunks.append(cur); cur, size = [], 0
        cur.append((num, line)); size += len(line) + 1
    if cur:
        chunks.append(cur)

    for i, ch in enumerate(chunks, start=1):
        (TRANS_DIR / f"번역요청_{i:02d}.txt").write_text(
            "\n".join(line for _, line in ch), encoding="utf-8")
        (TRANS_DIR / f"번역요청_{i:02d}.manifest.json").write_text(
            json.dumps({"chunk": i, "count": len(ch),
                        "numbers": [n for n, _ in ch]}, ensure_ascii=False, indent=2),
            encoding="utf-8")
    return len(chunks), TRANS_DIR


def save_with_retry(save_fn, what):
    while True:
        try:
            save_fn()
            return True
        except PermissionError:
            print(f"   -> [경고] '{EXCEL.name}'이(가) 열려 있어 '{what}' 저장 실패.", flush=True)
            print("      엑셀에서 닫은 뒤 Enter (건너뛰려면 s 입력 후 Enter)...", flush=True)
            try:
                ans = input().strip().lower()
            except EOFError:
                ans = "s"
            if ans == "s":
                return False


def reapply_yellow():
    try:
        wb = load_workbook(EXCEL)
        ws = wb.active
        header = {ws.cell(row=1, column=c).value: c for c in range(1, ws.max_column + 1)}
        col = header.get("PDF 확보 여부")
        if not col:
            return
        yellow = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        no_fill = PatternFill(fill_type=None)
        filled = 0
        for r in range(2, ws.max_row + 1):
            cell = ws.cell(row=r, column=col)
            if str(cell.value) == "미확보":
                cell.fill = yellow
                filled += 1
            else:
                cell.fill = no_fill
        save_with_retry(lambda: wb.save(EXCEL), "노란색 서식 재적용")
        print(f"[서식] '미확보' 노란색 재적용: {filled}개 셀", flush=True)
    except Exception as e:
        print(f"[경고] 서식 재적용 실패: {e}", flush=True)


def main():
    ap = argparse.ArgumentParser(description=f"[{cfg.TOPIC}] PDF 요약 -> 엑셀 '요약' 컬럼")
    ap.add_argument("--force", action="store_true", help="이미 요약이 있어도 다시 생성")
    ap.add_argument("--limit", type=int, default=None, help="처리할 최대 편수(테스트용)")
    ap.add_argument("--export-translation", action="store_true",
                    help="번역용 영문 서술 파일(번역작업/번역요청_XX.txt)도 생성")
    args = ap.parse_args()

    if not EXCEL.exists():
        print(f"[중단] 엑셀이 없습니다: {EXCEL}")
        return
    df = pd.read_excel(EXCEL, dtype={"번호": str})
    df["번호"] = df["번호"].astype(str).str.zfill(3)

    if SUMMARY_COL not in df.columns:
        cols = list(df.columns)
        pos = cols.index(NOTE_COL) + 1 if NOTE_COL in cols else len(cols)
        df.insert(pos, SUMMARY_COL, "")
        print(f"[준비] '{SUMMARY_COL}' 컬럼을 '{NOTE_COL}' 옆에 생성했습니다.", flush=True)
    df[SUMMARY_COL] = df[SUMMARY_COL].fillna("").astype(str)

    pdf_by_key = {}
    if TOTAL_PDF_DIR.exists():
        for p in TOTAL_PDF_DIR.glob("*.pdf"):
            pdf_by_key.setdefault(content_key(p.name), p)
    print(f"[대상] 엑셀 {len(df)}행 / '{TOTAL_PDF_DIR.name}' PDF {len(pdf_by_key)}편", flush=True)

    done = skipped_no_pdf = skipped_have = failed = processed = 0
    trans_rows = []
    for idx, row in df.iterrows():
        num = row["번호"]
        if args.limit and processed >= args.limit:
            break
        pdf = pdf_by_key.get(content_key(row["파일명"]))
        if pdf is None:                       # PDF 없음 -> 자동으로 다음 논문
            skipped_no_pdf += 1
            continue
        if not args.force and row[SUMMARY_COL].strip() and not args.export_translation:
            skipped_have += 1
            continue

        processed += 1
        print(f"[{processed}] 번호 {num} 처리 중... ({pdf.name[:45]})", flush=True)
        text = extract_text(pdf)

        if args.force or not row[SUMMARY_COL].strip():
            summary, err = build_summary_ko(text)
            if summary:
                df.at[idx, SUMMARY_COL] = summary
                done += 1
                print(f"    -> 요약 완료 ({len(summary)}자)", flush=True)
            else:
                df.at[idx, SUMMARY_COL] = err
                failed += 1
                print(f"    -> 실패: {err}", flush=True)

        if args.export_translation:
            prose = extract_prose_en(text)
            if prose:
                trans_rows.append((num, prose))

        if processed % SAVE_EVERY == 0:
            save_with_retry(lambda: df.to_excel(EXCEL, index=False, engine="openpyxl"),
                            f"중간 저장({processed}편)")
            print(f"    -> [중간 저장] {processed}편까지 기록", flush=True)

    save_with_retry(lambda: df.to_excel(EXCEL, index=False, engine="openpyxl"), "요약 결과")
    reapply_yellow()

    print(f"\n==== [{cfg.TOPIC}] 요약(한글 구조화) 완료 ====", flush=True)
    print(f"요약 생성: {done}편 / 추출 실패: {failed}편", flush=True)
    print(f"건너뜀 — PDF 없음: {skipped_no_pdf}편 / 이미 요약 있음: {skipped_have}편", flush=True)

    # exit 0이라도 결과가 통째로 비었으면 '성공'이 아니다 — 원인과 복구 방법을 명시한다.
    if failed and done == 0:
        print("\n" + "!" * 70, flush=True)
        print("[경고] 요약이 한 편도 생성되지 않았습니다(전부 추출 실패).", flush=True)
        if _PYPDF_WARNED:
            print("  원인: PDF 본문 추출기 미설치 → 위의 [중요] 안내대로 pypdf를 설치하세요.", flush=True)
        else:
            print("  원인: 스캔 이미지 PDF이거나 추출기가 본문을 읽지 못했습니다.", flush=True)
        print("  설치 후 재실행: python summarize_pdfs_generic.py --export-translation --force", flush=True)
        print("!" * 70, flush=True)

    if args.export_translation and trans_rows:
        n, path = write_translation_files(trans_rows)
        print(f"\n==== 설명용 영문 발췌 파일 생성 완료 ====", flush=True)
        print(f"{path} 안에 '번역요청_01.txt' ~ '번역요청_{n:02d}.txt' ({n}개) + manifest", flush=True)
        print("→ Claude가 각 '번역요청_XX.txt'를 읽어 한글로 번역해 같은 폴더에", flush=True)
        print("  '번역결과_XX.txt'로 저장한 뒤, merge_translation_generic.py로 '요약'에 '• 설명:' 병합.", flush=True)
    print(f"저장: {EXCEL}", flush=True)


if __name__ == "__main__":
    main()
