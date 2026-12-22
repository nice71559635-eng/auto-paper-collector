"""[범용] PDF 폴더 병합 + 엑셀 상태 최신화 + 대조 검증 + URL 직접 다운로드 + 미확보 노란색.

경로/주제는 pipeline_config.py에서 가져오며, 이 파일이 있는 폴더를 자동 인식하므로
collect_papers_generic 등과 한 폴더에 두고 폴더째 옮겨도 그대로 작동한다.

병합 소스 폴더(SRC_FOLDERS)는 순서대로 처리하며, 앞 폴더가 우선이다.
(뒤 폴더의 PDF는 파일명 앞 [번호]가 이미 있으면 건너뜀.) 없는 폴더는 자동으로 건너뛴다.

[1] 병합    : SRC_FOLDERS -> {TOPIC}_total_pdf 로 복사(이동 아님, 원본 보존)
[2] 최신화  : total 폴더 기준으로 엑셀 'PDF 확보 여부' 갱신
[3] 검증    : 확보/미확보 상태와 실제 폴더 대조
[4] 다운로드: PDF URL 있음 & 미확보 인 논문을 URL에서 직접 받아 total에 저장
[5] 노란색  : 남은 '미확보' 셀을 노란색으로 채움
"""
import re
import shutil
import sys
from pathlib import Path

import pandas as pd
import requests
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# 이 스크립트가 있는 폴더를 모듈 경로에 추가 → 실행 위치와 무관하게 같은 폴더의
# pipeline_config.py를 찾아 import (폴더를 통째로 옮겨도 그대로 작동)
sys.path.insert(0, str(Path(__file__).resolve().parent))
import pipeline_config as cfg

# Windows 콘솔 한글/특수문자 깨짐 방지
try:
    sys.stdout.reconfigure(encoding="utf-8")
except AttributeError:
    pass

# --- 경로: 전부 config에서 유도 (하드코딩 없음) ---
BASE = cfg.BASE
EXCEL = Path(cfg.OUTPUT_XLSX)
DEST = BASE / f"{cfg.TOPIC}_total_pdf"
SRC_FOLDERS = [
    cfg.PDF_DIR,                      # {TOPIC}_pdf  (collect_pdfs_generic 결과)
]

NUM_RE = re.compile(r"^(\d+)-")
MIN_PDF_BYTES = 10 * 1024
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")


def number_of(path_or_name):
    name = path_or_name.name if isinstance(path_or_name, Path) else path_or_name
    m = NUM_RE.match(name)
    return m.group(1) if m else None


def content_key(path_or_name):
    """파일명에서 앞의 '번호-' 접두어를 뗀 나머지(제목+저자+연도)로 논문 '내용'을 식별.

    번호는 1단계를 다시 돌리면(키워드 변경 등) 같은 TOPIC이라도 논문마다 재배정될 수 있어
    번호만으로는 total_pdf의 파일이 지금 엑셀의 같은 번호 논문과 실제로 같은지 보장할 수 없다.
    제목/저자/연도 부분이 실제로 같아야만 일치하므로 이걸로 확보 여부를 판단해야
    번호가 재배정된 다른 논문을 '이미 확보'로 착각하지 않는다.
    """
    name = path_or_name.stem if isinstance(path_or_name, Path) else str(path_or_name)
    # Path는 .stem이 확장자를 떼주지만, 문자열로 들어온 '파일명' 값에는 .pdf가 붙어 있을 수
    # 있다. 한쪽만 확장자가 남으면 같은 논문인데도 키가 달라져 매칭이 통째로 실패한다.
    if name.lower().endswith(".pdf"):
        name = name[:-4]
    name = NUM_RE.sub("", name)
    # 실제 저장된 파일명은 특수문자(어퍼스트로피 등)가 '_'로 치환돼 있을 수 있으므로,
    # 엑셀의 원본 표기와 비교 가능하도록 양쪽 다 같은 방식으로 정규화한다.
    return re.sub(r"[^\w.\-]", "_", name, flags=re.UNICODE)


def sanitize_filename(name):
    """영숫자·밑줄·하이픈·점·악센트문자는 유지, 그 외(공백·특수문자)는 '_'로 치환."""
    return re.sub(r"[^\w.\-]", "_", str(name), flags=re.UNICODE)


def sorted_pdfs(folder):
    if not folder.exists():
        return []
    pdfs = list(folder.glob("*.pdf"))
    return sorted(pdfs, key=lambda p: (int(number_of(p)) if number_of(p) else 10**9, p.name))


def merge():
    DEST.mkdir(exist_ok=True)
    seen = set()
    total_copied = skipped = 0
    print("==== [1단계] PDF 병합 ====")
    for i, folder in enumerate(SRC_FOLDERS):
        if not folder.exists():
            print(f"  (건너뜀: '{folder.name}' 폴더 없음)")
            continue
        copied_here = 0
        for p in sorted_pdfs(folder):
            # 중복 판정은 번호가 아니라 '내용 키'로 한다.
            # 번호로 거르면, extra 폴더에 번호 재배정 이전의 오래된 파일이 남아 있을 때
            # 번호가 같다는 이유만으로 '다른 논문'을 건너뛴다(그 논문이 통째로 유실됨).
            # 내용 키를 쓰면 같은 논문일 때만 건너뛰므로 안전하다.
            key = content_key(p)
            if i > 0 and key in seen:   # 첫 폴더가 우선, 이후 폴더는 같은 내용만 스킵
                skipped += 1
                continue
            shutil.copy2(p, DEST / p.name)
            seen.add(key)
            copied_here += 1
            total_copied += 1
        print(f"  '{folder.name}' 복사: {copied_here}편")
    print(f"내용 중복으로 건너뜀: {skipped}편")
    print(f"{DEST.name} 파일 수: {len(list(DEST.glob('*.pdf')))}편")


def update_excel():
    # 번호가 아니라 내용(제목+저자+연도)으로 매칭 — 번호는 키워드 변경 등으로 재배정될 수 있어
    # 번호만 보면 total_pdf에 남아 있는 '다른 논문'을 지금 엑셀의 같은 번호 논문으로 착각할 수 있다.
    have = {content_key(p) for p in DEST.glob("*.pdf")}
    df = pd.read_excel(EXCEL, dtype={"번호": str})
    df["번호"] = df["번호"].str.zfill(3)
    before = (df["PDF 확보 여부"] == "확보").sum()
    df["PDF 확보 여부"] = df["파일명"].apply(lambda fn: "확보" if content_key(fn) in have else "미확보")
    after = (df["PDF 확보 여부"] == "확보").sum()
    orphan = sorted(have - set(df["파일명"].apply(content_key)))
    df.to_excel(EXCEL, index=False, engine="openpyxl")
    print("\n==== [3단계] 엑셀 최신화 완료 ====")
    print(f"total 폴더 내 PDF 편 수: {len(have)}")
    print(f"'확보' 표시: {before}편 -> {after}편 / '미확보': {len(df) - after}편")
    print(f"엑셀에 없는 논문의 PDF(이상치): {orphan if orphan else '없음'}")


def verify():
    # 번호가 아니라 내용(제목+저자+연도) 기준으로 대조 — update_excel()과 동일한 판단 기준을
    # 써야 여기서 헛갈리는 불일치(번호만 다른 재배정)를 오탐하지 않는다.
    pdf_by_key = {content_key(p): p.stem for p in DEST.glob("*.pdf")}
    df = pd.read_excel(EXCEL, dtype={"번호": str})
    df["번호"] = df["번호"].str.zfill(3)
    have_no_file, file_not_confirmed, renumbered = [], [], []
    for _, row in df.iterrows():
        key = content_key(row["파일명"])
        in_folder = key in pdf_by_key
        if row["PDF 확보 여부"] == "확보" and not in_folder:
            have_no_file.append(row["번호"])
        if row["PDF 확보 여부"] == "미확보" and in_folder:
            file_not_confirmed.append(row["번호"])
        if in_folder and pdf_by_key[key] != str(row["파일명"]):
            renumbered.append((row["번호"], str(row["파일명"]), pdf_by_key[key]))
    orphan = sorted(set(pdf_by_key) - set(df["파일명"].apply(content_key)))
    consistent = not have_no_file and not file_not_confirmed and not orphan
    print(f"\n==== [2단계] {DEST.name} ↔ 엑셀 대조 검증 (최신화 전 점검) ====")
    print(f"엑셀 행 수: {len(df)} / total 폴더 PDF 수: {len(pdf_by_key)}")
    print(f"'확보'인데 파일 없음: {len(have_no_file)}건 {have_no_file if have_no_file else ''}")
    print(f"'미확보'인데 파일 존재: {len(file_not_confirmed)}건 {file_not_confirmed if file_not_confirmed else ''}")
    print(f"엑셀에 없는 논문의 PDF: {orphan if orphan else '없음'}")
    print(f"내용은 같으나 파일명의 번호가 재배정된 경우: {len(renumbered)}건 (정상 — 파일명은 다음 정리 때 맞춰짐)")
    if consistent:
        print("종합: 최신화 전부터 이미 일치 (다음 단계에서 바뀌는 것 없음)")
    else:
        print("종합: 불일치 있음 — 아래 [3단계] 엑셀 최신화에서 폴더 기준으로 바로잡습니다.")


def _try_pdf_download(url, dest):
    try:
        r = requests.get(url, headers={"User-Agent": UA}, timeout=30,
                          stream=True, allow_redirects=True)
    except requests.RequestException as e:
        return False, f"요청오류({e.__class__.__name__})"
    if r.status_code != 200:
        return False, f"HTTP {r.status_code}"
    try:
        content = r.content
    except requests.RequestException as e:
        return False, f"본문오류({e.__class__.__name__})"
    if content[:5] != b"%PDF-":
        return False, "PDF 아님(%PDF 헤더 없음)"
    if len(content) < MIN_PDF_BYTES:
        return False, f"크기부족({len(content)}B)"
    dest.write_bytes(content)
    return True, "성공"


def download_missing():
    df = pd.read_excel(EXCEL, dtype={"번호": str})
    df["번호"] = df["번호"].str.zfill(3)
    print("\n==== [4단계] PDF URL 직접 다운로드 ====")
    # 공개판: 비고 칸은 이 단계가 필요하면 만든다(원본에서는 빠진 단계가 만들었음).
    # 대상은 'PDF URL 있음 + 미확보' — 1단계가 오픈액세스 논문에만 PDF URL을 채우므로
    # 이 조건이 곧 '2·3단계에서 못 받은 오픈액세스 논문'이다.
    if "비고" not in df.columns:
        df["비고"] = ""
    df["비고"] = df["비고"].fillna("").astype(str)
    url_ok = df["PDF URL"].notna() & (df["PDF URL"].astype(str).str.strip() != "")
    targets = df[url_ok & (df["PDF 확보 여부"] == "미확보")]
    print(f"대상(미확보 + PDF URL 있음): {len(targets)}편")
    success = fail = 0
    for idx, row in targets.iterrows():
        url = str(row["PDF URL"]).strip()
        dest = DEST / (sanitize_filename(row["파일명"]) + ".pdf")
        ok, reason = _try_pdf_download(url, dest)
        if ok:
            df.at[idx, "PDF 확보 여부"] = "확보"
            df.at[idx, "비고"] = "다운로드 완료(URL 직접)"
            success += 1
            print(f"  [성공] {row['번호']} -> {dest.name}")
        else:
            fail += 1
            print(f"  [실패] {row['번호']} ({reason})")
    df.to_excel(EXCEL, index=False, engine="openpyxl")
    print(f"다운로드 성공: {success}편 / 실패: {fail}편")


def highlight():
    wb = load_workbook(EXCEL)
    ws = wb.active
    header = {ws.cell(row=1, column=c).value: c for c in range(1, ws.max_column + 1)}
    status_col = header.get("PDF 확보 여부")
    yellow = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    no_fill = PatternFill(fill_type=None)
    filled = 0
    for r in range(2, ws.max_row + 1):
        cell = ws.cell(row=r, column=status_col)
        if str(cell.value) == "미확보":
            cell.fill = yellow
            filled += 1
        else:
            cell.fill = no_fill
    wb.save(EXCEL)
    print("\n==== [5단계] '미확보' 셀 노란색 채우기 완료 ====")
    print(f"노란색 채운 셀: {filled}개 / 저장: {EXCEL}")


if __name__ == "__main__":
    print(f"[주제: {cfg.TOPIC}] 병합/최신화/검증/다운로드/노란색 시작")
    merge()
    # verify()가 update_excel() 뒤에 있으면 의미가 없다. update_excel()이 확보 여부를
    # 폴더 기준으로 통째로 다시 쓰기 때문에, 그 직후 대조하면 불일치가 항상 0건이 나온다.
    # 최신화 '전'에 점검해야 이번 실행이 무엇을 고치는지 알 수 있다.
    verify()
    update_excel()
    download_missing()
    highlight()
