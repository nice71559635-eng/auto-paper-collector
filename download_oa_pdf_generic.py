"""오픈액세스 논문 PDF 수집 전체 파이프라인 (독립 실행 스크립트).
merge_and_update.py와 동일한 5단계이되, 4단계 다운로드를 '실제 브라우저'로 수행한다.

[1] 병합    : {TOPIC}_pdf -> {TOPIC}_total_pdf (복사, 번호중복 스킵)
[2] 최신화  : {TOPIC}_total_pdf 기준으로 {TOPIC}_논문_list.xlsx 'PDF 확보 여부' 갱신
[3] 검증    : 확보/미확보 상태와 실제 폴더 대조
[4] 다운로드: PDF URL 있음 & 미확보 인 논문을
             실제 크롬(undetected_chromedriver)으로 열어 PDF를 받아 저장 + 행을 '확보'로 갱신
[5] 노란색  : 남은 '미확보' 셀을 노란색으로 채움
[6] 정리    : {TOPIC}_total_pdf 만 남기고 원본 {TOPIC}_pdf 삭제
             (단, total_pdf에 PDF가 실제로 있을 때만 — 병합 실패 시 원본 보존)
             + 임시 다운로드 폴더 {TOPIC}_dl_tmp 를 통째로 제거(잔여물 정리)

윤리적 하한선(코드 고정): CAPTCHA 자동해결 안 함(사람이 직접), 로그인/유료 페이지 건너뜀,
오픈액세스 대상만, 요청 간 지연, 프록시/IP 은폐 없음.

실행(PC 앞에서 직접): python download_oa_pdf.py
"""
# --- 최신 파이썬 호환 패치 (distutils 제거 대응) ---
# Python 3.12부터 표준 distutils가 사라졌다. setuptools가 깔려 있으면 대체본이 제공되지만,
# 없는 PC에서는 undetected_chromedriver가 import에 실패한다. 그래서 최소 구현을 끼워 넣는다.
#
# ★ 주의: uc의 patcher.py는 LooseVersion 객체의 **.version 속성(정수 리스트)** 을 쓴다
#   (self.version_main = release.version[0]). 이걸 빼먹으면
#   "AttributeError: 'LooseVersion' object has no attribute 'version'" 으로 브라우저 단계가 즉사한다.
#   실제로 그 사고가 있었으므로 진짜 distutils와 같은 형태를 갖춘다.
import sys
from types import ModuleType

try:
    import distutils  # setuptools가 제공하는 경우 포함
    from distutils.version import LooseVersion as _LV  # noqa: F401  (존재 확인용)
except Exception:
    import re as _re

    class LooseVersion:
        """distutils.version.LooseVersion 의 최소 호환 구현."""

        def __init__(self, vstring=""):
            self.vstring = str(vstring)
            self.v = self.vstring  # 옛 코드 호환용
            parts = [p for p in _re.split(r"[._\-+]", self.vstring) if p != ""]
            self.version = [int(p) if p.isdigit() else p for p in parts]

        def _key(self):
            return [x for x in self.version if isinstance(x, int)]

        def __str__(self):
            return self.vstring

        def __repr__(self):
            return f"LooseVersion('{self.vstring}')"

        def _cmp_to(self, other):
            if isinstance(other, str):
                other = LooseVersion(other)
            return self._key(), other._key()

        def __eq__(self, other):
            a, b = self._cmp_to(other); return a == b

        def __lt__(self, other):
            a, b = self._cmp_to(other); return a < b

        def __le__(self, other):
            a, b = self._cmp_to(other); return a <= b

        def __gt__(self, other):
            a, b = self._cmp_to(other); return a > b

        def __ge__(self, other):
            a, b = self._cmp_to(other); return a >= b

    _d = ModuleType("distutils")
    _dv = ModuleType("distutils.version")
    _dv.LooseVersion = LooseVersion
    _dv.StrictVersion = LooseVersion
    _d.version = _dv
    sys.modules["distutils"] = _d
    sys.modules["distutils.version"] = _dv
# --------------------------------------------------
import random
import re
import shutil
import time
from pathlib import Path
from urllib.parse import urljoin

import pandas as pd
import undetected_chromedriver as uc
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from selenium.webdriver.common.by import By
from selenium.common.exceptions import WebDriverException

try:
    sys.stdout.reconfigure(encoding="utf-8")
except AttributeError:
    pass

# uc가 Windows에서 종료될 때 나는 무해한 __del__ 잔여 예외(WinError 6) 억제
uc.Chrome.__del__ = lambda self: None

# 이 스크립트가 있는 폴더를 모듈 경로에 추가 → 실행 위치와 무관하게 같은 폴더의
# pipeline_config.py를 찾아 import (폴더를 통째로 옮겨도 그대로 작동)
sys.path.insert(0, str(Path(__file__).resolve().parent))
import pipeline_config as cfg

# --- 경로: 전부 config에서 유도 (하드코딩 없음) ---
BASE = cfg.BASE
EXCEL = Path(cfg.OUTPUT_XLSX)
DEST = BASE / f"{cfg.TOPIC}_total_pdf"
TMP = BASE / f"{cfg.TOPIC}_dl_tmp"
SRC_FOLDERS = [
    cfg.PDF_DIR,                      # {TOPIC}_pdf  (collect_pdfs_generic 결과)
]
def _detect_chrome_major():
    """이 PC에 설치된 크롬의 메이저 버전을 실행할 때마다 직접 알아낸다.

    버전을 코드에 숫자로 적어두면 PC마다(또는 크롬이 자동 업데이트되면) 어긋나서
    브라우저 세션이 곧바로 죽는다(InvalidSessionIdException). 그래서 고정값 대신 탐지한다.
    찾지 못하면 None을 돌려주고, 그때는 undetected_chromedriver가 알아서 판단하게 둔다.
    """
    # 1) 레지스트리 (가장 빠르고 정확)
    try:
        import winreg
        for root in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
            try:
                with winreg.OpenKey(root, r"Software\Google\Chrome\BLBeacon") as k:
                    v, _ = winreg.QueryValueEx(k, "version")
                    if v:
                        return int(str(v).split(".")[0])
            except OSError:
                continue
    except Exception:
        pass

    # 2) 설치 폴더 안의 버전 폴더명 (예: .../Application/150.0.7871.189/)
    import glob as _glob
    import os as _os
    pats = [
        r"C:\Program Files\Google\Chrome\Application",
        r"C:\Program Files (x86)\Google\Chrome\Application",
        _os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application"),
    ]
    best = None
    for base in pats:
        for d in _glob.glob(_os.path.join(base, "[0-9]*.[0-9]*.[0-9]*.[0-9]*")):
            try:
                major = int(_os.path.basename(d).split(".")[0])
                best = major if best is None else max(best, major)
            except ValueError:
                continue
    return best


# 실행 시점에 자동 감지. 감지 실패 시 None -> uc 가 스스로 판단한다.
CHROME_VERSION_MAIN = _detect_chrome_major()
MIN_PDF_BYTES = 10 * 1024

CAPTCHA_KW = ["captcha", "recaptcha", "i'm not a robot", "로봇이 아닙",
              "verify you are human", "are you a robot", "checking your browser"]
PAYWALL_KW = ["purchase pdf", "purchase this article", "buy this article",
              "rent this article", "add to cart", "subscribe to view"]
OA_KW = ["open access", "openaccess", "open-access"]

NUM_RE = re.compile(r"^(\d+)-")


def number_of(path_or_name):
    name = path_or_name.name if isinstance(path_or_name, Path) else path_or_name
    m = NUM_RE.match(name)
    return m.group(1) if m else None


def content_key(path_or_name):
    """파일명에서 앞의 '번호-' 접두어를 뗀 나머지(제목+저자+연도)로 논문 '내용'을 식별.

    번호는 1단계를 다시 돌리면(키워드 변경 등) 같은 TOPIC이라도 논문마다 재배정될 수 있어
    번호만으로는 total_pdf의 파일이 지금 엑셀의 같은 번호 논문과 실제로 같은지 보장할 수 없다.
    """
    name = path_or_name.stem if isinstance(path_or_name, Path) else str(path_or_name)
    name = NUM_RE.sub("", name)
    # 실제 저장된 파일명은 특수문자(어퍼스트로피 등)가 '_'로 치환돼 있을 수 있으므로,
    # 엑셀의 원본 표기와 비교 가능하도록 양쪽 다 같은 방식으로 정규화한다.
    return re.sub(r"[^\w.\-]", "_", name, flags=re.UNICODE)


def sanitize_filename(name):
    return re.sub(r"[^\w.\-]", "_", str(name), flags=re.UNICODE)


def save_with_retry(save_fn, what):
    """엑셀 파일이 열려 있어 저장이 막히면(PermissionError) 닫을 때까지 안내 후 재시도."""
    while True:
        try:
            save_fn()
            return True
        except PermissionError:
            print(f"   -> [경고] '{EXCEL.name}'이(가) 열려 있어 '{what}' 저장에 실패했습니다.")
            print("      엑셀에서 이 파일을 닫은 뒤 Enter를 누르세요 (저장 건너뛰려면 s 입력 후 Enter)...")
            try:
                ans = input().strip().lower()
            except EOFError:
                ans = "s"
            if ans == "s":
                print(f"   -> '{what}' 저장을 건너뜁니다.")
                return False


def sorted_pdfs(folder):
    if not folder.exists():
        return []
    return sorted(folder.glob("*.pdf"),
                  key=lambda p: (int(number_of(p)) if number_of(p) else 10**9, p.name))


# ================= [1] 병합 =================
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


# ================= [2] 최신화 =================
def update_excel():
    # 번호가 아니라 내용(제목+저자+연도)으로 매칭 — 번호는 키워드 변경 등으로 재배정될 수 있어
    # 번호만 보면 total_pdf에 남아 있는 '다른 논문'을 지금 엑셀의 같은 번호 논문으로 착각할 수 있다.
    have = {content_key(p) for p in DEST.glob("*.pdf")}
    df = pd.read_excel(EXCEL, dtype={"번호": str})
    df["번호"] = df["번호"].str.zfill(3)
    before = (df["PDF 확보 여부"] == "확보").sum()
    df["PDF 확보 여부"] = df["파일명"].apply(lambda fn: "확보" if content_key(fn) in have else "미확보").astype(str)
    after = (df["PDF 확보 여부"] == "확보").sum()
    orphan = sorted(have - set(df["파일명"].apply(content_key)))
    save_with_retry(lambda: df.to_excel(EXCEL, index=False, engine="openpyxl"), "2단계 최신화")
    print("\n==== [2단계] 엑셀 최신화 완료 ====")
    print(f"'확보' {before} -> {after}편 / '미확보' {len(df) - after}편 / 이상치: {orphan if orphan else '없음'}")


# ================= [3] 검증 =================
def verify():
    pdf_by_key = {content_key(p): p.stem for p in DEST.glob("*.pdf")}
    df = pd.read_excel(EXCEL, dtype={"번호": str})
    df["번호"] = df["번호"].str.zfill(3)
    df["PDF 확보 여부"] = df["PDF 확보 여부"].fillna("미확보").astype(str)
    have_no_file, file_not_confirmed, renumbered = [], [], []
    for _, row in df.iterrows():
        key = content_key(row["파일명"])
        in_folder = key in pdf_by_key
        if row["PDF 확보 여부"] == "확보" and not in_folder:
            have_no_file.append(row["번호"])
        if row["PDF 확보 여부"] == "미확보" and in_folder:
            file_not_confirmed.append(row["번호"])
        if in_folder and pdf_by_key[key] != str(row["파일명"]):
            renumbered.append(row["번호"])
    orphan = sorted(set(pdf_by_key) - set(df["파일명"].apply(content_key)))
    consistent = not have_no_file and not file_not_confirmed and not orphan
    print("\n==== [3단계] 대조 검증 ====")
    print(f"엑셀 {len(df)}행 / 폴더 PDF {len(pdf_by_key)}편")
    print(f"확보인데 파일없음: {len(have_no_file)}건 / 미확보인데 파일존재: {len(file_not_confirmed)}건 / 이상치: {orphan if orphan else '없음'}")
    print(f"내용은 같으나 파일명의 번호가 재배정된 경우: {len(renumbered)}건 (정상)")
    print(f"종합: {'완전히 일치 ✓' if consistent else '불일치 항목 있음 ✗'}")


# ================= [4] 브라우저 다운로드 =================
def make_driver():
    TMP.mkdir(exist_ok=True)
    options = uc.ChromeOptions()
    options.add_experimental_option("prefs", {
        "download.default_directory": str(TMP),
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "plugins.always_open_pdf_externally": True,
    })
    return uc.Chrome(options=options, version_main=CHROME_VERSION_MAIN)


def resolve_pdf_url(driver):
    if ".pdf" in driver.current_url.lower():
        return driver.current_url
    try:
        c = driver.find_element(By.XPATH, "//meta[@name='citation_pdf_url']").get_attribute("content")
        if c and c.strip():
            return c.strip()
    except Exception:
        pass
    xpaths = [
        "//a[contains(@href,'/bitstream/') and contains(translate(@href,'PDF','pdf'),'.pdf')]",
        "//a[contains(translate(@href,'PDF','pdf'),'.pdf')]",
        "//a[contains(@href,'/download')]",
        "//a[contains(translate(normalize-space(text()),'DOWNLOAD PDF','download pdf'),'download pdf')]",
        "//a[normalize-space(translate(text(),'PDF','pdf'))='pdf']",
    ]
    for xp in xpaths:
        try:
            href = driver.find_element(By.XPATH, xp).get_attribute("href")
            if href and href.strip() and not href.startswith("javascript"):
                return href.strip()
        except Exception:
            continue
    return None


def wait_for_download(before, timeout):
    for _ in range(timeout):
        if list(TMP.glob("*.crdownload")):
            time.sleep(1)
            continue
        new = [p for p in TMP.glob("*.pdf") if p not in before]
        if new:
            return max(new, key=lambda p: p.stat().st_mtime)
        time.sleep(1)
    new = [p for p in TMP.glob("*.pdf") if p not in before]
    return max(new, key=lambda p: p.stat().st_mtime) if new else None


def browser_download(driver, url, dest):
    before = set(TMP.glob("*.pdf"))
    driver.get(url)
    time.sleep(4)
    low = driver.page_source.lower()
    is_oa = any(k in low for k in OA_KW)

    if any(k in low for k in CAPTCHA_KW):
        print("   -> [보안검증 감지] 크롬 창에서 검증을 해제하세요.")
        print("      (원하시면 그 창에서 PDF 버튼을 직접 눌러 받으셔도 됩니다.) 완료 후 이 창에서 Enter...")
        try:
            input()
        except EOFError:
            pass
        time.sleep(2)
        low = driver.page_source.lower()
        is_oa = is_oa or any(k in low for k in OA_KW)

    # 1) 수동/자동으로 이미 다운로드가 발생했으면 그 파일을 먼저 사용
    got = wait_for_download(before, timeout=6)

    # 2) 유료/로그인 페이지면 건너뜀 (단, 'open access' 표시가 있으면 계속 진행)
    if not got and not is_oa and any(k in low for k in PAYWALL_KW):
        return False, "로그인/유료 접근 필요 — 건너뜀"

    # 3) PDF 링크 자동 탐색 후 다운로드
    if not got:
        pdf_url = resolve_pdf_url(driver)
        if pdf_url:
            pdf_url = urljoin(driver.current_url, pdf_url)
            if pdf_url.lower() != driver.current_url.lower():
                driver.get(pdf_url)
            got = wait_for_download(before, timeout=40)

    # 4) 자동으로 못 받았으면 수동 확인 대기 (사람이 크롬 창에서 직접 다운로드)
    if not got:
        print("   -> [수동 확인] 자동 다운로드에 실패했습니다.")
        print("      크롬 창에서 PDF를 직접 받은 뒤 Enter를 누르세요 (건너뛰려면 s 입력 후 Enter)...")
        try:
            ans = input().strip().lower()
        except EOFError:
            ans = "s"
        if ans != "s":
            time.sleep(2)
            got = wait_for_download(before, timeout=20)

    if not got:
        return False, "다운로드 미발생(건너뜀 또는 뷰어/차단)"
    if got.stat().st_size < MIN_PDF_BYTES:
        got.unlink(missing_ok=True)
        return False, f"크기부족({got.stat().st_size}B)"
    with open(got, "rb") as f:
        if f.read(5) != b"%PDF-":
            got.unlink(missing_ok=True)
            return False, "PDF 아님(%PDF 헤더 없음)"
    shutil.move(str(got), str(dest))
    return True, "성공"


def download_missing():
    df = pd.read_excel(EXCEL, dtype={"번호": str})
    df["번호"] = df["번호"].str.zfill(3)
    df["PDF 확보 여부"] = df["PDF 확보 여부"].fillna("미확보").astype(str)
    print("\n==== [4단계] PDF URL 브라우저 다운로드 ====")
    # 공개판: 비고 칸은 이 단계가 필요하면 만든다(원본에서는 빠진 단계가 만들었음).
    # 대상은 'PDF URL 있음 + 미확보' — 1단계가 오픈액세스 논문에만 PDF URL을 채우므로
    # 이 조건이 곧 '2·3단계에서 못 받은 오픈액세스 논문'이다.
    if "비고" not in df.columns:
        df["비고"] = ""
    df["비고"] = df["비고"].fillna("").astype(str)
    url_ok = df["PDF URL"].notna() & (df["PDF URL"].astype(str).str.strip() != "")
    targets = df[url_ok & (df["PDF 확보 여부"] == "미확보")]
    print(f"대상(미확보 + PDF URL 있음): {len(targets)}편")
    if targets.empty:
        print("대상이 없습니다.")
        return

    # 이전 실행에서 남은 임시 다운로드 잔여물 정리(중복 (1),(2)... 방지)
    TMP.mkdir(exist_ok=True)
    for f in TMP.glob("*"):
        try:
            f.unlink()
        except Exception:
            pass

    driver = make_driver()
    success = fail = 0
    try:
        for i, (idx, row) in enumerate(targets.iterrows(), start=1):
            url = str(row["PDF URL"]).strip()
            dest = DEST / (sanitize_filename(row["파일명"]) + ".pdf")
            print(f"\n[{i}/{len(targets)}] 번호 {row['번호']}")
            print(f"  URL: {url}")
            # 논문별 예외 격리: 브라우저 하나가 죽어도 전체가 중단되지 않게 감싼다.
            try:
                ok, reason = browser_download(driver, url, dest)
            except WebDriverException as e:
                # 세션이 끊기거나 크롬 창이 닫힌 경우 → 드라이버를 새로 만들어 한 번만 재시도
                print(f"  [경고] 브라우저 세션 오류({e.__class__.__name__}) — 드라이버 재생성 후 재시도합니다.")
                try:
                    driver.quit()
                except Exception:
                    pass
                try:
                    driver = make_driver()
                    ok, reason = browser_download(driver, url, dest)
                except Exception as e2:
                    ok, reason = False, f"세션 재생성 후에도 실패({e2.__class__.__name__})"
            except Exception as e:
                ok, reason = False, f"예외({e.__class__.__name__}: {e})"
            if ok:
                df.at[idx, "PDF 확보 여부"] = "확보"
                df.at[idx, "비고"] = "다운로드 완료(브라우저)"
                success += 1
                print(f"  [성공] -> {dest.name}")
            else:
                fail += 1
                print(f"  [실패] {reason}")
            if i < len(targets):
                time.sleep(random.uniform(2.5, 4.5))
    finally:
        try:
            driver.quit()
        except Exception:
            pass
    save_with_retry(lambda: df.to_excel(EXCEL, index=False, engine="openpyxl"),
                    "4단계 다운로드 결과(PDF 확보/비고)")
    print(f"\n[4단계 결과] 성공: {success}편 / 실패: {fail}편")
    remove_tmp()


# ================= [5] 노란색 =================
def highlight():
    wb = load_workbook(EXCEL)
    ws = wb.active
    col = {ws.cell(row=1, column=c).value: c for c in range(1, ws.max_column + 1)}["PDF 확보 여부"]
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
    save_with_retry(lambda: wb.save(EXCEL), "5단계 노란색")
    print("\n==== [5단계] '미확보' 셀 노란색 채우기 완료 ====")
    print(f"노란색 채운 셀: {filled}개 / 저장: {EXCEL}")


# ================= 임시 다운로드 폴더 정리 =================
def remove_tmp():
    """임시 다운로드 폴더({TOPIC}_dl_tmp)를 통째로 삭제한다.

    확보된 PDF는 이미 {TOPIC}_total_pdf로 옮겨진 뒤이므로, 여기 남는 것은 실패/부분 다운로드 등
    잔여물이다. 실행이 끝나면 잔여물이 쌓이지 않도록 폴더째 제거한다.
    (주의: 이 스크립트가 여는 크롬 창에서 직접 받은 다른 파일도 이 폴더로 떨어지므로,
     그 창에서는 개인 파일을 내려받지 말 것 — 실행 종료 시 함께 삭제됨.)
    """
    try:
        if TMP.exists():
            shutil.rmtree(TMP)
            print(f"[정리] 임시 폴더 '{TMP.name}' 삭제 완료")
    except Exception as e:
        print(f"[경고] 임시 폴더 '{TMP.name}' 삭제 실패: {e}")


# ================= [6] 원본 폴더 정리 =================
def cleanup_sources():
    """병합이 끝난 뒤 {TOPIC}_total_pdf 만 남기고 원본 {TOPIC}_pdf 삭제.

    안전장치: total_pdf 폴더가 존재하고 그 안에 PDF가 실제로 들어 있을 때만 삭제한다
    (병합 실패 시 원본까지 지워 데이터가 사라지는 것을 방지).
    """
    print("\n==== [6단계] 원본 PDF 폴더 정리 ====")
    total_pdfs = list(DEST.glob("*.pdf")) if DEST.exists() else []
    if not total_pdfs:
        print(f"  [건너뜀] '{DEST.name}'에 PDF가 없어(병합 실패 가능) 원본을 삭제하지 않습니다.")
        return
    removed = 0
    for folder in SRC_FOLDERS:
        # total_pdf 자신은 절대 삭제 대상이 아님(경로 동일 방지)
        if folder.resolve() == DEST.resolve():
            continue
        if not folder.exists():
            print(f"  (건너뜀: '{folder.name}' 폴더 없음)")
            continue
        try:
            shutil.rmtree(folder)
            removed += 1
            print(f"  삭제: '{folder.name}'")
        except Exception as e:
            print(f"  [경고] '{folder.name}' 삭제 실패: {e}")
    print(f"'{DEST.name}' 유지({len(total_pdfs)}편) / 원본 폴더 {removed}개 삭제 완료")


if __name__ == "__main__":
    merge()
    update_excel()
    verify()
    download_missing()
    highlight()
    cleanup_sources()
    remove_tmp()   # 마지막 단계: 임시 다운로드 폴더({TOPIC}_dl_tmp) 제거(잔여물 정리)
