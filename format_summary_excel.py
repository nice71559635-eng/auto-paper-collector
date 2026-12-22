# -*- coding: utf-8 -*-
"""'요약' 컬럼을 엑셀에서 한눈에 들어오게 서식 정리.

- 내용: [기법] X  ->  • 기법: X   (불릿 목록으로 재구성)
- 서식: 자동 줄 바꿈(wrap) + 위 정렬 + 열 너비 + 맑은 고딕 + 행 높이 자동 추정
- 헤더: 굵게 + 배경색 + 가운데 정렬, 헤더 행 고정
- 기존 '미확보' 노란색 등 다른 서식은 건드리지 않는다(openpyxl로 열어 그대로 저장).

실행: python format_summary_excel.py     (엑셀을 닫아둔 상태에서)
"""
import re
import sys
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

sys.path.insert(0, str(Path(__file__).resolve().parent))
import pipeline_config as cfg

try:
    sys.stdout.reconfigure(encoding="utf-8")
except AttributeError:
    pass

EXCEL = Path(cfg.OUTPUT_XLSX)
SUMMARY_COL = "요약"
COL_WIDTH = 115         # 요약 열 너비(맨 오른쪽 열이라 넓혀도 무방 — 가로로 길게 표시)
FONT = "맑은 고딕"
LABEL_RE = re.compile(r"^\[(.+?)\]\s*(.*)$")


def to_bullets(text):
    """[기법] X -> • 기법: X. 이미 '•'로 시작하는 줄은 그대로 둔다(재실행해도 중복 안 됨)."""
    if not text or not str(text).strip():
        return text
    out = []
    for ln in str(text).split("\n"):
        ln = ln.strip()
        if not ln:
            continue
        if ln.startswith("•"):          # 이미 불릿 처리된 줄 -> 그대로
            out.append(ln)
            continue
        m = LABEL_RE.match(ln)
        out.append(f"• {m.group(1)}: {m.group(2)}" if m else f"• {ln}")
    return "\n".join(out)


def est_row_height(text):
    """자동 줄바꿈(wrap) 후 필요한 '행 높이(pt)'를 추정한다.

    openpyxl은 엑셀처럼 '행 높이 자동 맞춤'을 못 하므로, 셀 텍스트가 열 너비 안에서
    몇 줄로 접힐지 직접 계산해 높이를 지정한다(안 하면 기본 15pt로 눌려 내용이 잘림).

    계산 원리:
      - 한글/전각 문자는 폭 2, 영문/숫자는 폭 1로 가중(ord>0x1100을 전각 기준으로 근사).
      - 열 너비(COL_WIDTH) × 1.85 ≈ 한 시각적 줄에 들어가는 '가중 폭' 용량(per_line).
      - 각 논리 줄(\n 단위)의 가중 폭을 per_line으로 올림 나눗셈 → 그 줄이 차지하는 시각적 줄 수.
      - (총 시각적 줄 수 × 15.5pt) + 여백 4pt. 최소 30, 최대 200으로 제한.
    ※ 어디까지나 추정치라 완벽하진 않다. 엑셀에서 '행 높이 자동 맞춤'을 쓰면 더 정확.
    """
    per_line = COL_WIDTH * 1.85            # 한 시각적 줄에 들어가는 대략적 '가중 폭' 용량
    lines = 0
    for ln in str(text).split("\n"):       # \n = 불릿 한 줄
        w = sum(2 if ord(c) > 0x1100 else 1 for c in ln)   # 전각=2, 반각=1로 가중 폭 합산
        lines += max(1, -(-w // int(per_line)))            # -(-a//b) = 올림 나눗셈(최소 1줄)
    return min(max(lines * 15.5 + 4, 30), 200)             # 줄당 15.5pt + 여백, 30~200 범위로 클램프


def main():
    if not EXCEL.exists():
        print(f"[중단] 엑셀이 없습니다: {EXCEL}")
        return
    try:
        wb = load_workbook(EXCEL)
    except PermissionError:
        print("[중단] 엑셀이 열려 있습니다. 닫고 다시 실행하세요.")
        return
    ws = wb.active
    header = {ws.cell(1, c).value: c for c in range(1, ws.max_column + 1)}
    if SUMMARY_COL not in header:
        print(f"[중단] '{SUMMARY_COL}' 컬럼이 없습니다. 먼저 summarize_pdfs_generic.py를 실행하세요.")
        return
    col = header[SUMMARY_COL]
    letter = get_column_letter(col)

    # 열 너비
    ws.column_dimensions[letter].width = COL_WIDTH

    # 헤더 셀 서식
    h = ws.cell(1, col)
    h.font = Font(name=FONT, bold=True, color="FFFFFF")
    h.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # 본문 셀: 불릿 변환 + 자동 줄바꿈 + 위 정렬
    wrap = Alignment(wrap_text=True, vertical="top", horizontal="left")
    font = Font(name=FONT, size=10)
    changed = 0
    for r in range(2, ws.max_row + 1):
        cell = ws.cell(r, col)
        if cell.value is None or not str(cell.value).strip():
            continue
        cell.value = to_bullets(cell.value)
        cell.alignment = wrap
        cell.font = font
        ws.row_dimensions[r].height = est_row_height(cell.value)
        changed += 1

    # 헤더 행 고정(스크롤해도 제목 줄 유지)
    ws.freeze_panes = "A2"

    while True:
        try:
            wb.save(EXCEL)
            break
        except PermissionError:
            print("[경고] 엑셀이 열려 있어 저장 실패. 닫은 뒤 Enter (건너뛰려면 s):")
            try:
                if input().strip().lower() == "s":
                    return
            except EOFError:
                return

    print("==== '요약' 컬럼 서식 정리 완료 ====")
    print(f"불릿 변환·서식 적용: {changed}개 셀")
    print(f"열 너비 {COL_WIDTH} / 자동 줄바꿈 ON / 위 정렬 / 헤더 고정")
    print(f"저장: {EXCEL}")


if __name__ == "__main__":
    main()
