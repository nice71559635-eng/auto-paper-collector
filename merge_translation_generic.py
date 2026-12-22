# -*- coding: utf-8 -*-
"""번역결과_XX.txt 를 읽어 엑셀 '요약' 컬럼에 한글 서술('• 설명:')을 추가한다.

안전 설계(오정렬·오염 차단):
  1) 매칭은 번역문의 [001] 태그가 아니라 manifest(줄 순서 = 번호)로 한다.
     -> 태그가 지워지거나 [001년]으로 바뀌어도 매칭이 깨지지 않는다.
  2) 줄 수 검증: 번역결과 줄 수 != manifest 편수 이면 그 조각은 '건너뛰고 보고'.
     -> 번역기가 문장을 합치거나 분리해 밀린 경우를 잡아낸다.
  3) 내용 교차검증: 원문에 있던 숫자/약어가 번역문 같은 줄에 없으면 경고.
  4) 엑셀은 병합 전에 자동 백업. 기존 요약은 덮어쓰지 않고 '• 설명:' 줄만 덧붙임.
  5) 이미 '• 설명:'이 있는 셀은 다시 추가하지 않음(중복 방지, 재실행 안전).

준비:
  번역작업/번역요청_XX.txt        (영문 발췌 원문, summarize --export-translation으로 생성)
  번역작업/번역요청_XX.manifest.json (줄 순서별 번호)
  번역작업/번역결과_XX.txt        (Claude가 번역요청_XX.txt를 읽어 한글로 번역해 저장한 결과)

실행(엑셀 닫고): python merge_translation_generic.py
"""
import json
import re
import shutil
import sys
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font

sys.path.insert(0, str(Path(__file__).resolve().parent))
import pipeline_config as cfg

try:
    sys.stdout.reconfigure(encoding="utf-8")
except AttributeError:
    pass

EXCEL = Path(cfg.OUTPUT_XLSX)
TRANS_DIR = cfg.BASE / "번역작업"
SUMMARY_COL = "요약"
DESC_PREFIX = "• 설명: "
FONT = "맑은 고딕"
TAG_RE = re.compile(r"^\s*\[\s*\d+\s*[년]?\s*\]\s*")   # 줄 앞머리의 [001]/[001년] 태그 제거용 정규식


def strip_tag(line):
    """번역문 앞의 '[001]' 같은 번호 태그를 떼고 순수 본문만 남긴다.

    번역기가 [001]을 [001년]으로 바꾸거나 공백을 넣는 등 태그를 변형해도
    TAG_RE가 흡수하므로, 셀에는 태그 없이 깨끗한 한글 서술만 들어간다.
    (매칭 자체는 태그가 아니라 manifest 순서로 하므로 태그는 표시용일 뿐이다.)
    """
    return TAG_RE.sub("", line).strip()


def tokens_for_check(en):
    """원문(영문 발췌)에서 '번역 후에도 반드시 살아남아야 할 핵심 토큰'을 뽑는다.

    번역이 엉뚱한 줄로 밀렸는지(정렬 오류) 감지하기 위한 지문(fingerprint) 역할.
      - \\d{2,}(...단위): 두 자리 이상 숫자 + 선택적 공학 단위(kW/hp/kV/Hz/rpm/%/A 등)
        → 성능·사양 수치는 번역해도 숫자 그대로 남아야 한다.
      - [A-Z]{3,6}: MCSA, FFT, SVM 같은 대문자 약어 → 번역해도 원문 그대로 남는다.
    이렇게 뽑은 토큰이 번역문 같은 줄에 대부분 없으면 '다른 논문 내용이 들어왔다'고 의심.
    """
    toks = set(re.findall(r"\d{2,}(?:\.\d+)?\s*(?:kW|hp|kV|Hz|kHz|rpm|%|A)?", en))  # 숫자+단위
    toks |= set(re.findall(r"\b[A-Z]{3,6}\b", en))                                   # 대문자 약어
    return {t.strip() for t in toks if len(t.strip()) >= 2}                           # 2자 미만 잡음 제거


def load_lines(path):
    """파일을 읽어 '빈 줄을 제외한' 줄 리스트로 반환(줄 순서 = 논문 순서 규약)."""
    return [l for l in path.read_text(encoding="utf-8").split("\n") if l.strip()]


def main():
    if not EXCEL.exists():
        print(f"[중단] 엑셀이 없습니다: {EXCEL}")
        return
    requests = sorted(TRANS_DIR.glob("번역요청_*.txt"))
    if not requests:
        print(f"[중단] '{TRANS_DIR}'에 번역요청 파일이 없습니다.")
        return

    # 엑셀 백업 후 로드
    try:
        backup = EXCEL.with_name(EXCEL.stem + "_번역병합전_백업.xlsx")
        shutil.copy2(EXCEL, backup)
    except PermissionError:
        print("[중단] 엑셀이 열려 있습니다. 닫고 다시 실행하세요.")
        return
    wb = load_workbook(EXCEL)
    ws = wb.active
    header = {ws.cell(1, c).value: c for c in range(1, ws.max_column + 1)}
    if SUMMARY_COL not in header:
        print(f"[중단] '{SUMMARY_COL}' 컬럼이 없습니다.")
        return
    scol = header[SUMMARY_COL]
    # 번호 -> 엑셀 행
    ncol = header["번호"]
    row_of = {}
    for r in range(2, ws.max_row + 1):
        n = ws.cell(r, ncol).value
        if n is not None:
            row_of[str(n).zfill(3)] = r

    wrap = Alignment(wrap_text=True, vertical="top", horizontal="left")
    font = Font(name=FONT, size=10)

    total_added = total_skip_chunk = total_warn = 0
    for req in requests:
        stem = req.stem                       # 번역요청_01
        idx = stem.split("_")[-1]
        res = TRANS_DIR / f"번역결과_{idx}.txt"
        man = TRANS_DIR / f"{stem}.manifest.json"
        if not res.exists():
            print(f"[대기] {res.name} 없음 — 이 조각은 아직 번역 안 됨(건너뜀)")
            continue
        numbers = json.loads(man.read_text(encoding="utf-8"))["numbers"]
        en_lines = load_lines(req)
        ko_lines = load_lines(res)

        # (2) 줄 수 검증
        if len(ko_lines) != len(numbers):
            print(f"[검증실패] {res.name}: 번역 {len(ko_lines)}줄 != 대상 {len(numbers)}편 "
                  f"-> 이 조각 전체 건너뜀(다시 번역 필요)")
            total_skip_chunk += 1
            continue

        added = 0
        for i, num in enumerate(numbers):
            ko = strip_tag(ko_lines[i])
            en = en_lines[i] if i < len(en_lines) else ""
            # (3) 내용 교차검증(경고만)
            need = tokens_for_check(en)
            if need:
                miss = [t for t in need if t not in ko_lines[i]]
                if len(miss) > len(need) * 0.6:     # 절반 이상 사라지면 정렬 의심
                    print(f"  [경고] {num}번: 원문 토큰 상당수 누락({miss[:4]}...) — 정렬 확인 권장")
                    total_warn += 1
            r = row_of.get(str(num).zfill(3))
            if r is None:
                continue
            cell = ws.cell(r, scol)
            cur = str(cell.value or "")
            if DESC_PREFIX.strip() in cur:          # (5) 중복 방지
                continue
            cell.value = (cur.rstrip() + "\n" + DESC_PREFIX + ko).strip()
            cell.alignment = wrap
            cell.font = font
            added += 1
        print(f"[병합] {res.name}: {added}편 추가")
        total_added += added

    while True:
        try:
            wb.save(EXCEL)
            break
        except PermissionError:
            print("[경고] 엑셀이 열려 있어 저장 실패. 닫고 Enter (건너뛰려면 s):")
            try:
                if input().strip().lower() == "s":
                    return
            except EOFError:
                return

    print(f"\n==== 번역 병합 완료 ====")
    print(f"'• 설명:' 추가: {total_added}편 / 검증실패로 건너뛴 조각: {total_skip_chunk}개 / 교차검증 경고: {total_warn}건")
    print(f"백업: {backup.name}")
    print(f"저장: {EXCEL}")
    print("※ 행 높이가 늘었으면 format_summary_excel.py 실행 대신, 엑셀에서 '행 높이 자동 맞춤'을 쓰세요.")


if __name__ == "__main__":
    main()
