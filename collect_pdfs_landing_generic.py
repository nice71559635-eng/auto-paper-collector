"""[범용] 랜딩페이지 하이브리드(B: 범용 HTML 탐색 -> A: 사이트별 API -> C: 헤드리스 브라우저) PDF 보강.

원본 collect_pdfs_landing.py를 주제 비의존으로 일반화한 버전.
- 대상: 하드코딩 DOI 목록 대신, 엑셀에서 'PDF URL 있음 & 미확보'인 논문을 동적으로 선정.
- 경로: pipeline_config.py에서 가져옴.
"""
import json
import re
import time
from datetime import datetime
from pathlib import Path
from urllib.parse import urljoin, urlparse

import pandas as pd
import requests
from bs4 import BeautifulSoup

# 이 스크립트가 있는 폴더를 모듈 경로에 추가 → 실행 위치(cwd)와 무관하게
# 같은 폴더의 pipeline_config.py를 찾아 import한다. (폴더를 통째로 옮겨도 그대로 작동)
import sys as _sys
from pathlib import Path as _Path
_sys.path.insert(0, str(_Path(__file__).resolve().parent))
import pipeline_config as cfg

# Windows 콘솔 한글/특수문자 깨짐 방지
try:
    _sys.stdout.reconfigure(encoding="utf-8")
except AttributeError:
    pass

EXCEL_PATH = cfg.OUTPUT_XLSX
PDF_DIR = cfg.PDF_DIR
# 작업이력.md는 1·2단계와 공유하는 로그이므로 원위치(config 경로) 그대로 둔다.
LOG_MD = cfg.LOG_MD
# landing_state.json(랜딩 전용)만 BASE 아래 '작업기록' 폴더에 모아 둔다.
# (고정 경로 아님 — cfg.BASE 기준 상대경로라 폴더를 통째로 옮겨도 자동 최신화.
#  파일명은 config에서 그대로 가져와 주제별 이름 {TOPIC}_... 을 유지한다.)
LOG_DIR = cfg.BASE / "작업기록"
LOG_DIR.mkdir(parents=True, exist_ok=True)
STATE_PATH = LOG_DIR / Path(cfg.LANDING_STATE).name
USER_EMAIL = cfg.USER_EMAIL
USER_AGENT = f"paper-collector-landing ({cfg.TOPIC}, mailto:{USER_EMAIL})"
STATUS_DONE = "확보"
REQUEST_TIMEOUT = 15
MIN_PDF_BYTES = 10 * 1024

KEYWORDS = ["download", "full text", "full-text", "pdf", "fulltext"]


def request_with_backoff(method, url, **kwargs):
    network_retries = 0
    rate_limit_retries = 0
    delay = 1
    while True:
        try:
            resp = requests.request(method, url, timeout=REQUEST_TIMEOUT, **kwargs)
        except requests.RequestException:
            network_retries += 1
            if network_retries > 3:
                raise
            time.sleep(delay)
            delay *= 2
            continue
        if resp.status_code == 429:
            rate_limit_retries += 1
            if rate_limit_retries > 5:
                resp.raise_for_status()
            retry_after = resp.headers.get("Retry-After")
            time.sleep(float(retry_after) if retry_after else delay)
            delay *= 2
            continue
        return resp


def is_valid_pdf(content, content_type=None):
    if content[:5] != b"%PDF-":
        return False
    if len(content) < MIN_PDF_BYTES:
        return False
    if content_type and "pdf" not in content_type.lower():
        return False
    return True


def try_download(url, dest_path):
    try:
        resp = request_with_backoff("GET", url, headers={"User-Agent": USER_AGENT}, stream=True)
    except Exception as e:
        return False, f"요청 오류({e.__class__.__name__})"
    if resp.status_code != 200:
        return False, f"HTTP {resp.status_code}"
    try:
        content = resp.content
    except requests.exceptions.RequestException as e:
        return False, f"응답 본문 읽기 오류({e.__class__.__name__})"
    if not is_valid_pdf(content, resp.headers.get("Content-Type")):
        return False, "유효성 검증 실패(%PDF헤더/최소크기/Content-Type 중 불일치)"
    dest_path.write_bytes(content)
    return True, None


def stage_b_generic_scan(landing_url, dest_path):
    try:
        resp = request_with_backoff("GET", landing_url, headers={"User-Agent": USER_AGENT})
    except Exception as e:
        return False, f"B실패(페이지 요청 오류: {e.__class__.__name__})"
    if resp.status_code != 200:
        return False, f"B실패(페이지 HTTP {resp.status_code})"
    try:
        page_text = resp.text
    except requests.exceptions.RequestException as e:
        return False, f"B실패(페이지 본문 읽기 오류: {e.__class__.__name__})"

    soup = BeautifulSoup(page_text, "html.parser")
    candidates = []

    meta = soup.find("meta", attrs={"name": "citation_pdf_url"})
    if meta and meta.get("content"):
        candidates.append(urljoin(landing_url, meta["content"]))

    for a in soup.find_all("a", href=True):
        href = a["href"]
        if href.lower().split("?")[0].endswith(".pdf"):
            candidates.append(urljoin(landing_url, href))

    for a in soup.find_all("a", href=True):
        text = (a.get_text() or "").lower()
        href_lower = a["href"].lower()
        if any(k in text or k in href_lower for k in KEYWORDS):
            candidates.append(urljoin(landing_url, a["href"]))

    seen, ordered = set(), []
    for c in candidates:
        if c not in seen:
            seen.add(c)
            ordered.append(c)

    if not ordered:
        return False, "B실패(citation_pdf_url 없음, .pdf링크 없음, 키워드링크 없음)"

    last_err = None
    for cand in ordered:
        ok, err = try_download(cand, dest_path)
        if ok:
            return True, f"B성공(citation_pdf_url/링크 탐색 -> {cand})"
        last_err = err
    return False, f"B실패(후보 {len(ordered)}개 시도, 마지막 사유: {last_err})"


def stage_a_sitespecific(landing_url, dest_path):
    """사이트별 공식 API 규칙. 현재 Figshare만 구현. 다른 사이트는 여기에 추가 가능."""
    host = urlparse(landing_url).netloc
    if "figshare.com" not in host:
        return None, "A없음(도메인 규칙 미보유)"

    m = re.search(r"/(\d+)(?:/versions/\d+)?/?(?:\?.*)?$", landing_url)
    if not m:
        return False, "A실패(Figshare article id 추출 실패)"
    article_id = m.group(1)

    try:
        resp = request_with_backoff(
            "GET", f"https://api.figshare.com/v2/articles/{article_id}",
            headers={"User-Agent": USER_AGENT},
        )
    except Exception as e:
        return False, f"A실패(Figshare API 오류: {e.__class__.__name__})"
    if resp.status_code != 200:
        return False, f"A실패(Figshare API HTTP {resp.status_code})"

    data = resp.json()
    pdf_files = [f for f in data.get("files", []) if f.get("name", "").lower().endswith(".pdf")]
    if not pdf_files:
        return False, "A실패(files 배열에 PDF 없음)"

    for f in pdf_files:
        ok, err = try_download(f["download_url"], dest_path)
        if ok:
            return True, f"A성공(Figshare API -> {f['download_url']})"
    return False, "A실패(다운로드 URL 유효성 검증 실패)"


BLOCK_KEYWORDS = {
    "captcha": ["captcha", "recaptcha", "verify you are human", "i'm not a robot"],
    "login": ["sign in to continue", "please log in", "log in to access", "please sign in"],
    "paywall": ["purchase this article", "subscribe to access", "get access", "buy this article",
                "rent this article"],
}
PDF_LINK_HINTS = ["Download PDF", "download pdf", "Full Text PDF", "PDF", "Download"]


def detect_block_reason(status_code, page_text_lower):
    if status_code in (403, 503):
        return f"봇 차단(HTTP {status_code} 반복)"
    for kind, keywords in BLOCK_KEYWORDS.items():
        if any(k in page_text_lower for k in keywords):
            label = {"captcha": "CAPTCHA 감지", "login": "로그인 요구", "paywall": "유료 결제 페이지(paywall)"}[kind]
            return label
    return None


def stage_c_browser(landing_url, dest_path, doi):
    from playwright.sync_api import sync_playwright

    captured = {}

    def on_response(response):
        if "pdf_bytes" in captured:
            return
        ctype = response.headers.get("content-type", "")
        if "pdf" in ctype.lower():
            try:
                body = response.body()
            except Exception:
                return
            if body[:5] == b"%PDF-":
                captured["pdf_bytes"] = body

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page(user_agent=(
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
            "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
        ))
        page.on("response", on_response)
        try:
            resp = None
            try:
                resp = page.goto(landing_url, timeout=20000, wait_until="networkidle")
            except Exception:
                pass

            status_code = resp.status if resp else None
            page_text_lower = ""
            try:
                page_text_lower = page.content().lower()
            except Exception:
                pass

            block_reason = detect_block_reason(status_code, page_text_lower)
            if block_reason:
                return False, f"C중단({block_reason})", True

            if "pdf_bytes" not in captured:
                for hint in PDF_LINK_HINTS:
                    try:
                        locator = page.get_by_text(hint, exact=False).first
                        if locator.count() == 0:
                            continue
                        with page.expect_download(timeout=8000) as dl_info:
                            locator.click(timeout=5000)
                        dl_info.value.save_as(str(dest_path))
                        content = dest_path.read_bytes()
                        if is_valid_pdf(content):
                            return True, f"C성공(브라우저 클릭: '{hint}')", False
                        dest_path.unlink(missing_ok=True)
                    except Exception:
                        continue

            if "pdf_bytes" in captured and is_valid_pdf(captured["pdf_bytes"]):
                dest_path.write_bytes(captured["pdf_bytes"])
                return True, "C성공(브라우저 렌더링 응답 캡처)", False

            return False, "C실패(PDF 응답도 없고 다운로드 링크도 못 찾음)", False
        finally:
            browser.close()


def run_stage_c(results):
    needs_c = [(doi, r) for doi, r in results.items() if r["status"] == "needs_c"]
    total = len(needs_c)
    if total:
        print(f"\n==== [3단계] C단계(브라우저) 대상: {total}편 ====", flush=True)
    for i, (doi, r) in enumerate(needs_c, start=1):
        print(f"[C {i}/{total}] 번호 {r['번호']} ({r['domain']}) 브라우저 시도...", flush=True)
        dest_path = PDF_DIR / f"{r['파일명']}.pdf"
        try:
            ok, msg, manual = stage_c_browser(r["landing_url"], dest_path, doi)
        except Exception as e:
            ok, msg, manual = False, f"C실패(예외: {e.__class__.__name__}: {e})", False
        r["chain"] = r["chain"] + " -> " + msg
        if ok:
            r["status"] = "success"
            r["stage"] = "C"
            print("    -> C성공", flush=True)
        elif manual:
            r["status"] = "manual"
            r["chain"] = r["chain"] + " -> 수동 확인 필요"
            print("    -> 수동 확인 필요", flush=True)
        else:
            r["chain"] = r["chain"] + " -> 수동 확인 필요(C단계 실패)"
            r["status"] = "manual"
            print("    -> C실패(수동 확인 필요)", flush=True)
    return results


def apply_stage_c_results_to_excel(results):
    df = pd.read_excel(EXCEL_PATH, dtype={"번호": str})
    for doi, r in results.items():
        if r["stage"] == "C" and r["status"] == "success":
            idx = df[df["DOI"] == doi].index
            if len(idx):
                df.at[idx[0], "PDF 확보 여부"] = STATUS_DONE
    df.to_excel(EXCEL_PATH, index=False, engine="openpyxl")


def run_b_and_a():
    df = pd.read_excel(EXCEL_PATH, dtype={"번호": str})
    # 대상: PDF URL이 있고 아직 미확보인 논문(동적 선정 — 하드코딩 DOI 목록 없음)
    has_url = df["PDF URL"].notna() & (df["PDF URL"].astype(str).str.strip() != "")
    targets = df[has_url & (df["PDF 확보 여부"] != STATUS_DONE)]

    total = len(targets)
    print(f"\n==== [3단계] 랜딩페이지 보강 시작 — B/A 단계 대상: {total}편 ====", flush=True)
    results = {}
    for i, (idx, row) in enumerate(targets.iterrows(), start=1):
        doi = row["DOI"]
        landing_url = row["PDF URL"]
        dest_path = PDF_DIR / f"{row['파일명']}.pdf"
        domain = urlparse(str(landing_url)).netloc
        chain = []
        print(f"[B/A {i}/{total}] 번호 {row['번호']} ({domain}) ...", flush=True)

        ok_b, msg_b = stage_b_generic_scan(landing_url, dest_path)
        chain.append(msg_b)
        if ok_b:
            df.at[idx, "PDF 확보 여부"] = STATUS_DONE
            results[doi] = {"번호": row["번호"], "domain": domain, "chain": " -> ".join(chain), "status": "success", "stage": "B"}
            print("    -> B성공", flush=True)
            continue

        ok_a, msg_a = stage_a_sitespecific(landing_url, dest_path)
        chain.append(msg_a)
        if ok_a:
            df.at[idx, "PDF 확보 여부"] = STATUS_DONE
            results[doi] = {"번호": row["번호"], "domain": domain, "chain": " -> ".join(chain), "status": "success", "stage": "A"}
            print("    -> A성공", flush=True)
            continue

        results[doi] = {
            "번호": row["번호"], "domain": domain, "chain": " -> ".join(chain),
            "status": "needs_c", "stage": None, "landing_url": landing_url,
            "파일명": row["파일명"],
        }
        print("    -> B/A 실패, C단계 대기", flush=True)

    df.to_excel(EXCEL_PATH, index=False, engine="openpyxl")
    STATE_PATH.write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding="utf-8")
    b = sum(1 for r in results.values() if r["stage"] == "B")
    a = sum(1 for r in results.values() if r["stage"] == "A")
    c_wait = sum(1 for r in results.values() if r["status"] == "needs_c")
    print(f"[B/A 완료] B성공 {b}편 / A성공 {a}편 / C단계 대기 {c_wait}편", flush=True)
    return results


def append_history_log(results):
    lines = [
        "",
        "---",
        "",
        f"# 랜딩페이지 하이브리드 보강 이력 (주제: {cfg.TOPIC})",
        f"실행 시각: {datetime.now().isoformat(timespec='seconds')}",
        "",
        "| 번호 | DOI | 도메인 | 결과 | 상세(단계 체인) |",
        "|---|---|---|---|---|",
    ]
    for doi, r in results.items():
        if r["status"] == "success":
            outcome = f"{r['stage']}성공"
        elif r["status"] == "manual":
            outcome = "수동 확인 필요"
        else:
            outcome = r["status"]
        chain = r["chain"].replace("|", "\\|")
        lines.append(f"| {r['번호']} | {doi} | {r['domain']} | {outcome} | {chain} |")
    with open(LOG_MD, "a", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")


def print_final_summary(results):
    b_success = [r for r in results.values() if r.get("stage") == "B"]
    a_success = [r for r in results.values() if r.get("stage") == "A"]
    c_success = [r for r in results.values() if r.get("stage") == "C"]
    manual = [r for r in results.values() if r["status"] == "manual"]

    print(f"\n==== [{cfg.TOPIC}] 랜딩페이지 하이브리드 보강 완료 ====")
    print(f"대상 {len(results)}편 중 이번에 확보: {len(b_success) + len(a_success) + len(c_success)}편")
    print(f"  B성공: {len(b_success)}편 / A성공: {len(a_success)}편 / C성공: {len(c_success)}편")
    print(f"수동 확인 필요로 남은 편수: {len(manual)}편")
    domain_fail_count = {}
    for r in manual:
        domain_fail_count[r["domain"]] = domain_fail_count.get(r["domain"], 0) + 1
    repeat_domains = [d for d, c in domain_fail_count.items() if c >= 2]
    print(f"A단계 확장 후보 도메인(반복 실패 2회 이상): {repeat_domains if repeat_domains else '없음'}")
    print(f"갱신된 엑셀 경로: {Path(EXCEL_PATH).resolve()}")


if __name__ == "__main__":
    PDF_DIR.mkdir(exist_ok=True)
    results = run_b_and_a()
    results = run_stage_c(results)
    apply_stage_c_results_to_excel(results)
    STATE_PATH.write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding="utf-8")
    append_history_log(results)
    print_final_summary(results)
