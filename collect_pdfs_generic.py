"""[범용] 오픈액세스 논문 PDF 다운로드. 경로/이메일은 pipeline_config.py에서 설정.

원본 collect_pdfs.py를 주제 비의존으로 일반화한 버전.
- 입력 엑셀: config.OUTPUT_XLSX
- 저장 폴더: config.PDF_DIR
"""
import argparse
import time
from datetime import datetime

import pandas as pd
import requests
from tqdm import tqdm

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
# 최종 누적 폴더. 5단계(최종 다운로드)의 정리가 {TOPIC}_pdf를 지우더라도, 이미 확보한 논문은 여기에 남아 있으므로
# 재실행 시 이 폴더를 함께 확인해 '이미 확보한 논문'을 다시 받지 않는다(누적 유지).
TOTAL_PDF_DIR = cfg.BASE / f"{cfg.TOPIC}_total_pdf"
LOG_MD = cfg.LOG_MD
USER_EMAIL = cfg.USER_EMAIL
USER_AGENT = f"paper-collector ({cfg.TOPIC}, mailto:{USER_EMAIL})"
UNPAYWALL_BASE = "https://api.unpaywall.org/v2/"
REQUEST_TIMEOUT = 15

STATUS_DONE = "확보"
STATUS_PENDING = "미확보"

stats = {
    "attempted": 0, "success": 0, "failed": 0, "invalid_pdf": 0,
    "skipped_existing": 0, "recovered_via_unpaywall": 0, "recovered_via_browser": 0,
}
log_entries = []


def log_failure(doi, stage, error):
    log_entries.append({
        "doi": doi or "N/A", "stage": stage, "error": str(error),
        "time": datetime.now().isoformat(timespec="seconds"),
    })


import re as _re
_NUM_RE = _re.compile(r"^(\d+)-")


def _content_key(name_or_stem):
    """파일명에서 앞의 '번호-' 접두어를 뗀 나머지(제목+저자+연도)로 논문 '내용'을 식별.

    번호는 1단계를 다시 돌리면(키워드 변경 등) 같은 TOPIC이라도 논문마다 재배정될 수 있어
    번호만으로는 같은 논문인지 보장할 수 없다. 제목/저자/연도 부분은 내용이 실제로 같아야만
    일치하므로 이걸로 판단해야 다른 논문을 같은 논문으로 착각하지 않는다.
    """
    name = str(name_or_stem)
    if name.lower().endswith(".pdf"):
        name = name[:-4]
    name = _NUM_RE.sub("", name)
    # 실제 저장된 파일명은 특수문자(어퍼스트로피 등)가 '_'로 치환돼 있을 수 있으므로,
    # 엑셀의 원본 표기와 비교 가능하도록 양쪽 다 같은 방식으로 정규화한다.
    return _re.sub(r"[^\w.\-]", "_", name, flags=_re.UNICODE)


def already_secured_keys():
    """{TOPIC}_total_pdf에 이미 들어 있는 논문의 '내용 키' 집합을 반환.

    파일명 앞의 번호가 아니라 번호를 뗀 나머지(제목+저자+연도)로 판단하므로, 재실행 사이에
    번호가 재배정돼도(예: 키워드 변경으로 순위가 바뀜) 실제로 같은 논문일 때만 매칭된다.
    폴더가 없으면 빈 집합(=평소처럼 전부 시도).
    """
    keys = set()
    if not TOTAL_PDF_DIR.exists():
        return keys
    for p in TOTAL_PDF_DIR.glob("*.pdf"):
        keys.add(_content_key(p.name))
    return keys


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


def download_pdf(url, dest_path, doi):
    # 최초 1회 + 스트리밍 도중 연결이 끊기면(ChunkedEncodingError 등) 1회 재시도.
    # 한 편의 일시적 네트워크 실패가 전체 실행을 중단시키지 않도록 예외를 격리한다.
    for attempt in range(2):
        try:
            resp = request_with_backoff("GET", url, headers={"User-Agent": USER_AGENT}, stream=True)
        except Exception as e:
            log_failure(doi, "PDF 다운로드", e)
            return False

        if resp.status_code != 200:
            log_failure(doi, "PDF 다운로드", f"HTTP {resp.status_code}")
            resp.close()
            return False

        try:
            chunks = []
            for i, chunk in enumerate(resp.iter_content(chunk_size=8192)):
                if i == 0 and not chunk.startswith(b"%PDF-"):
                    log_failure(doi, "PDF 유효성 검증", "응답 내용이 PDF 형식이 아님 (%PDF 헤더 없음)")
                    stats["invalid_pdf"] += 1
                    resp.close()
                    return False
                chunks.append(chunk)
            dest_path.write_bytes(b"".join(chunks))
            resp.close()
            return True
        except requests.exceptions.RequestException as e:
            # 서버가 응답을 다 보내기 전에 연결을 끊음 → 1회 재시도, 그래도 실패면 이 편만 실패 처리.
            resp.close()
            if attempt == 0:
                time.sleep(2)
                continue
            log_failure(doi, "PDF 다운로드(스트리밍 끊김)", f"{e.__class__.__name__}: {e}")
            return False
    return False


def unpaywall_alt_urls(doi, exclude_url):
    try:
        resp = request_with_backoff("GET", f"{UNPAYWALL_BASE}{doi}", params={"email": USER_EMAIL})
    except Exception as e:
        log_failure(doi, "Unpaywall 조회", e)
        return []
    if resp.status_code != 200:
        return []
    data = resp.json()
    candidates = [data.get("best_oa_location") or {}] + (data.get("oa_locations") or [])
    urls, seen = [], {exclude_url}
    for loc in candidates:
        url = loc.get("url_for_pdf") or loc.get("url")
        if url and url not in seen:
            seen.add(url)
            urls.append(url)
    return urls


def download_with_fallback(primary_url, dest_path, doi, browser_page=None):
    if download_pdf(primary_url, dest_path, doi):
        return True
    for alt_url in unpaywall_alt_urls(doi, primary_url):
        if download_pdf(alt_url, dest_path, doi):
            stats["recovered_via_unpaywall"] += 1
            return True
    if browser_page is not None:
        if browser_download_pdf(browser_page, primary_url, dest_path, doi):
            stats["recovered_via_browser"] += 1
            return True
    return False


PDF_LINK_HINTS = ["Download PDF", "download pdf", "Full Text PDF", "PDF", "Download"]


def browser_download_pdf(page, url, dest_path, doi):
    """실제 Chromium 렌더링으로 봇 차단/랜딩페이지 우회를 시도한다."""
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

    page.on("response", on_response)
    try:
        try:
            page.goto(url, timeout=20000, wait_until="networkidle")
        except Exception:
            pass

        if "pdf_bytes" not in captured:
            for hint in PDF_LINK_HINTS:
                try:
                    locator = page.get_by_text(hint, exact=False).first
                    if locator.count() == 0:
                        continue
                    with page.expect_download(timeout=8000) as dl_info:
                        locator.click(timeout=5000)
                    dl_info.value.save_as(str(dest_path))
                    if dest_path.read_bytes()[:5] == b"%PDF-":
                        return True
                    dest_path.unlink(missing_ok=True)
                except Exception:
                    continue

        if "pdf_bytes" in captured:
            dest_path.write_bytes(captured["pdf_bytes"])
            return True
    except Exception as e:
        log_failure(doi, "브라우저 다운로드", e)
        return False
    finally:
        page.remove_listener("response", on_response)

    log_failure(doi, "브라우저 다운로드", "PDF를 찾지 못함 (응답도 없고 다운로드 링크도 없음)")
    return False


def append_history_log(elapsed):
    lines = [
        "",
        "---",
        "",
        f"# PDF 다운로드 이력 (주제: {cfg.TOPIC})",
        f"실행 시각: {datetime.now().isoformat(timespec='seconds')}",
        "",
        "## 다운로드 결과 요약",
        f"- 시도: {stats['attempted']}편",
        f"- 성공: {stats['success']}편",
        f"- 실패: {stats['failed']}편 (유효성 검증 실패 {stats['invalid_pdf']}편 포함)",
        f"- Unpaywall 대체 위치로 복구: {stats['recovered_via_unpaywall']}편",
        f"- 브라우저 렌더링으로 복구: {stats['recovered_via_browser']}편",
        f"- 기존 파일 재사용(스킵): {stats['skipped_existing']}편",
        f"- 총 소요 시간: {elapsed:.1f}초 ({elapsed / 60:.1f}분)",
        "",
        "## 실패/스킵 상세",
    ]
    if log_entries:
        lines.append("| DOI | 실패 단계 | 에러 메시지 | 시각 |")
        lines.append("|---|---|---|---|")
        for e in log_entries:
            error_msg = e["error"].replace("|", "\\|").replace("\n", " ")
            lines.append(f"| {e['doi']} | {e['stage']} | {error_msg} | {e['time']} |")
    else:
        lines.append("실패 항목 없음.")
    with open(LOG_MD, "a", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")


def run(targets, df, browser_page):
    # 이미 최종 폴더({TOPIC}_total_pdf)에 확보돼 있는 논문(내용 기준)은 다시 받지 않는다(실행 간 누적 유지).
    secured = already_secured_keys()
    if secured:
        print(f"  (이미 확보된 논문 {len(secured)}편은 '{TOTAL_PDF_DIR.name}'에서 확인 — 건너뜁니다)")

    for idx, row in tqdm(list(targets.iterrows()), desc="PDF 다운로드"):
        stats["attempted"] += 1
        dest_path = PDF_DIR / f"{row['파일명']}.pdf"

        if dest_path.exists() or _content_key(row["파일명"]) in secured:
            stats["skipped_existing"] += 1
            df.at[idx, "PDF 확보 여부"] = STATUS_DONE
            continue

        if download_with_fallback(row["PDF URL"], dest_path, row["DOI"], browser_page):
            df.at[idx, "PDF 확보 여부"] = STATUS_DONE
            stats["success"] += 1
        else:
            stats["failed"] += 1


def main():
    parser = argparse.ArgumentParser(description=f"[{cfg.TOPIC}] 오픈액세스 논문 PDF 다운로드")
    parser.add_argument("--limit", type=int, default=None, help="처리할 최대 논문 수 (테스트용)")
    parser.add_argument("--use-browser", action="store_true",
                        help="requests로 실패한 건을 Playwright(헤드리스 Chromium)로 재시도")
    args = parser.parse_args()

    PDF_DIR.mkdir(exist_ok=True)
    df = pd.read_excel(EXCEL_PATH, dtype={"번호": str})

    has_url = df["PDF URL"].notna() & (df["PDF URL"].astype(str).str.strip() != "")
    not_done = df["PDF 확보 여부"] != STATUS_DONE
    targets = df[has_url & not_done]
    if args.limit:
        targets = targets.head(args.limit)

    print(f"[주제: {cfg.TOPIC}] PDF 다운로드 대상: {len(targets)}편")
    start_time = time.time()
    if args.use_browser:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            page = browser.new_page(user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
            ))
            run(targets, df, page)
            browser.close()
    else:
        run(targets, df, None)
    elapsed = time.time() - start_time

    df.to_excel(EXCEL_PATH, index=False, engine="openpyxl")
    append_history_log(elapsed)

    print(f"\n==== [{cfg.TOPIC}] PDF 다운로드 완료 ====")
    print(f"시도: {stats['attempted']}편")
    print(f"성공: {stats['success']}편 (기존 파일 재사용: {stats['skipped_existing']}편, "
          f"Unpaywall 복구: {stats['recovered_via_unpaywall']}편, "
          f"브라우저 복구: {stats['recovered_via_browser']}편)")
    print(f"실패: {stats['failed']}편 (유효성 검증 실패: {stats['invalid_pdf']}편 포함)")
    print(f"총 소요 시간: {elapsed:.1f}초")
    print(f"저장 경로: {PDF_DIR.resolve()}")


if __name__ == "__main__":
    main()
