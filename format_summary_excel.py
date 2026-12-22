# -*- coding: utf-8 -*-
"""'요약' 컬럼을 엑셀에서 한눈에 들어오게 서식 정리.

- 내용: [기법] X  ->  • 기법: X   (불릿 목록으로 재구성)
- 서식: 자동 줄 바꿈(wrap) + 위 정렬 + 열 너비 + 맑은 고딕 + 행 높이 자동 추정
- 헤더: 굵게 + 배경색 + 가운데 정렬, 헤더 행 고정
- 기존 '미확보' 노란색 등 다른 서식은 건드리지 않는다(openpyxl로 열어 그대로 저장).
- 마무리: 서식 저장이 끝나면 결과 폴더의 작업 파일을 휴지통으로 보낸다(파일 정리).
  남는 것은 {TOPIC}_total_pdf 폴더와 논문 list/{TOPIC}_논문_list.xlsx 두 가지뿐이다.

실행: python format_summary_excel.py                (엑셀을 닫아둔 상태에서)
      python format_summary_excel.py --no-cleanup   (파일 정리 없이 서식만)
"""
import ctypes
import re
import sys
from ctypes import wintypes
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


# ── 파일 정리 ─────────────────────────────────────────────────────────────
# 파이프라인이 만든 '작업 파일'만 이름으로 콕 집어 지운다. 결과 폴더(BASE)에는 사용자의
# 다른 파일이 함께 있을 수 있으므로, 폴더를 통째로 비우거나 패턴으로 넓게 지우지 않는다.
# 지우는 방식은 휴지통(되살릴 수 있음).
XLSX_DIR = EXCEL.parent
TRANS_DIR = cfg.BASE / "번역작업"
WORKLOG_DIR = cfg.BASE / "작업기록"


def _cleanup_targets():
    """(경로, 설명) 목록. 존재하는 것만 돌려준다."""
    t = cfg.TOPIC
    items = [
        (Path(cfg.CHECKPOINT_XLSX), "1단계 중간 저장 엑셀"),
        (XLSX_DIR / f"{EXCEL.stem}_번역병합전_백업.xlsx", "번역 병합 전 백업 엑셀"),
        (Path(cfg.LOG_MD), "작업 이력 로그"),
        (Path(cfg.LANDING_STATE), "3단계 진행 기록"),
        (WORKLOG_DIR / f"{t}_landing_state.json", "3단계 진행 기록"),
        (cfg.PDF_DIR, "임시 PDF 폴더"),
        (cfg.BASE / f"{t}_dl_tmp", "임시 다운로드 폴더"),
    ]
    if TRANS_DIR.is_dir():
        for f in sorted(TRANS_DIR.iterdir()):
            if f.is_file() and re.match(r"^번역(요청|결과)_\d+", f.name):
                items.append((f, "번역 작업 파일"))
    return [(p, why) for p, why in items if p.exists()]


class _SHFILEOPSTRUCTW(ctypes.Structure):
    _fields_ = [
        ("hwnd", wintypes.HWND),
        ("wFunc", wintypes.UINT),
        ("pFrom", wintypes.LPCWSTR),
        ("pTo", wintypes.LPCWSTR),
        ("fFlags", ctypes.c_ushort),
        ("fAnyOperationsAborted", wintypes.BOOL),
        ("hNameMappings", ctypes.c_void_p),
        ("lpszProgressTitle", wintypes.LPCWSTR),
    ]


def _to_recycle_bin(path: Path) -> bool:
    """Windows 휴지통으로 보낸다. 확인 창·진행 창 없이 조용히 처리."""
    FO_DELETE = 0x0003
    FOF_SILENT, FOF_NOCONFIRMATION, FOF_ALLOWUNDO, FOF_NOERRORUI = 0x0004, 0x0010, 0x0040, 0x0400
    op = _SHFILEOPSTRUCTW()
    op.wFunc = FO_DELETE
    op.pFrom = str(path.resolve()) + "\0"   # 목록 끝을 알리는 빈 문자(\0\0)
    op.fFlags = FOF_SILENT | FOF_NOCONFIRMATION | FOF_ALLOWUNDO | FOF_NOERRORUI
    rc = ctypes.windll.shell32.SHFileOperationW(ctypes.byref(op))
    return rc == 0 and not op.fAnyOperationsAborted and not path.exists()


def _remove_if_empty(folder: Path):
    try:
        if folder.is_dir() and not any(folder.iterdir()):
            folder.rmdir()
            print(f"  - 빈 폴더 정리: {folder.name}")
    except OSError:
        pass


def cleanup_work_files():
    print()
    print("==== 파일 정리 (작업 파일 → 휴지통) ====")
    targets = _cleanup_targets()
    if not targets:
        print("정리할 작업 파일이 없습니다.")
    moved = failed = 0
    for path, why in targets:
        rel = path.relative_to(cfg.BASE) if path.is_relative_to(cfg.BASE) else path
        if _to_recycle_bin(path):
            moved += 1
            print(f"  - 휴지통으로: {rel}  ({why})")
        else:
            failed += 1
            print(f"  [건너뜀] {rel} — 다른 프로그램이 쓰고 있을 수 있습니다.")
    _remove_if_empty(TRANS_DIR)
    _remove_if_empty(WORKLOG_DIR)
    if targets:
        print(f"휴지통으로 보냄: {moved}개" + (f" / 건너뜀: {failed}개" if failed else ""))
    print("남은 결과물:")
    print(f"  - PDF  : {cfg.BASE / f'{cfg.TOPIC}_total_pdf'}")
    print(f"  - 엑셀 : {EXCEL}")


def main():
    cleanup = "--no-cleanup" not in sys.argv[1:]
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

    if cleanup:
        cleanup_work_files()


if __name__ == "__main__":
    main()
