"""[범용] 논문 메타데이터 수집. 주제/개수/키워드는 pipeline_config.py에서 설정.

원본 collect_papers.py를 주제 비의존(topic-agnostic)으로 일반화한 버전.
- 검색 키워드: config.KEYWORDS  (비우면 [TOPIC])
- 목표 개수:   config.TARGET_COUNT
- 출력 파일:   config.OUTPUT_XLSX 등 (TOPIC 접두)
"""
import argparse
import math
import os
import re
import time
from datetime import datetime
from urllib.parse import quote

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

USER_EMAIL = cfg.USER_EMAIL
KEYWORDS = cfg.KEYWORDS
CANDIDATE_MULTIPLIER = getattr(cfg, "CANDIDATE_MULTIPLIER", 2.0)

PER_PAGE = 200
CHECKPOINT_EVERY = 50
S2_PAUSE_SECONDS = 1.05

OUTPUT_XLSX = cfg.OUTPUT_XLSX
CHECKPOINT_XLSX = cfg.CHECKPOINT_XLSX
LOG_MD = cfg.LOG_MD

OPENALEX_BASE = "https://api.openalex.org/works"
S2_PAPER_BASE = "https://api.semanticscholar.org/graph/v1/paper/DOI:"
S2_AUTHOR_BASE = "https://api.semanticscholar.org/graph/v1/author/"
CROSSREF_BASE = "https://api.crossref.org/works"

EXCEL_COLUMNS = [
    "번호", "파일명", "제목", "저자", "제1저자", "제1저자 h-index", "출판연도",
    "저널/학회명", "DOI", "검색 키워드", "키워드 일치 수", "적합도 점수",
    "인용수", "인용수 출처", "오픈액세스", "PDF URL",
    "Google Scholar URL", "PDF 확보 여부",
]

INVALID_FILENAME_CHARS = str.maketrans("", "", ':/\\?*"<>|')

stats = {
    "openalex_calls": 0, "s2_calls": 0, "crossref_calls": 0,
    "no_doi_excluded": 0, "hindex_success": 0, "hindex_fail": 0,
    "oa_count": 0, "paid_count": 0,
    "candidate_raw": 0, "candidate_unique": 0, "candidate_duplicates": 0,
    "keyword_quota": 0, "candidate_multiplier": CANDIDATE_MULTIPLIER,
}
keyword_candidate_counts = {}
log_entries = []


def log_failure(doi, stage, error):
    log_entries.append({
        "doi": doi or "N/A", "stage": stage, "error": str(error),
        "time": datetime.now().isoformat(timespec="seconds"),
    })


def request_with_backoff(method, url, *, api_name, **kwargs):
    network_retries = 0
    rate_limit_retries = 0
    delay = 1
    while True:
        try:
            resp = requests.request(method, url, timeout=20, **kwargs)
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
        stats[f"{api_name}_calls"] += 1
        return resp


def openalex_search(keyword, max_pages):
    cursor = "*"
    pages = 0
    while cursor and pages < max_pages:
        params = {
            "filter": f'title_and_abstract.search:"{keyword}",language:en',
            "per-page": PER_PAGE,
            "cursor": cursor,
            "mailto": USER_EMAIL,
        }
        try:
            resp = request_with_backoff("GET", OPENALEX_BASE, api_name="openalex", params=params)
        except Exception as e:
            log_failure(None, f"검색(OpenAlex): {keyword}", e)
            return
        if resp.status_code != 200:
            log_failure(None, f"검색(OpenAlex): {keyword}", f"HTTP {resp.status_code}")
            return
        data = resp.json()
        results = data.get("results", [])
        for work in results:
            yield work
        if not results:
            return
        cursor = data.get("meta", {}).get("next_cursor")
        pages += 1


def parse_openalex_work(work):
    doi = work.get("doi")
    if not doi:
        return None
    doi_clean = doi.replace("https://doi.org/", "").strip().lower()

    authorships = work.get("authorships", [])
    authors = [a.get("author", {}).get("display_name", "") for a in authorships if a.get("author")]
    authors = [a for a in authors if a and any(c.isalpha() for c in a)]

    primary_location = work.get("primary_location") or {}
    source = primary_location.get("source") or {}
    venue_name = source.get("display_name", "")
    if not venue_name:
        venue_name = (work.get("host_venue") or {}).get("display_name", "")

    oa_info = work.get("open_access", {}) or {}
    is_oa = bool(oa_info.get("is_oa", False))
    best_oa = work.get("best_oa_location") or {}
    pdf_url = ""
    if is_oa:
        pdf_url = best_oa.get("pdf_url") or oa_info.get("oa_url") or ""

    return {
        "doi": doi_clean,
        "title": work.get("title") or work.get("display_name") or "",
        "authors": authors,
        "first_author": authors[0] if authors else "",
        "year": work.get("publication_year"),
        "venue": venue_name,
        "cited_by_openalex": work.get("cited_by_count"),
        "is_oa": is_oa,
        "pdf_url": pdf_url,
    }


def crossref_lookup(doi):
    url = f"{CROSSREF_BASE}/{doi}"
    resp = request_with_backoff("GET", url, api_name="crossref", params={"mailto": USER_EMAIL})
    if resp.status_code != 200:
        return None
    return resp.json().get("message", {})


def fill_missing_from_crossref(parsed, doi_clean):
    if parsed["title"] and parsed["authors"] and parsed["year"] and parsed["venue"]:
        return parsed
    try:
        cr = crossref_lookup(doi_clean)
    except Exception as e:
        log_failure(doi_clean, "Crossref fallback", e)
        return parsed
    if not cr:
        return parsed
    if not parsed["title"] and cr.get("title"):
        parsed["title"] = cr["title"][0]
    if not parsed["authors"] and cr.get("author"):
        names = [f"{a.get('given', '')} {a.get('family', '')}".strip() for a in cr["author"]]
        parsed["authors"] = [n for n in names if n and any(c.isalpha() for c in n)]
        parsed["first_author"] = parsed["authors"][0] if parsed["authors"] else ""
    if not parsed["year"]:
        for key in ("published", "published-print", "published-online"):
            date_parts = (cr.get(key) or {}).get("date-parts")
            if date_parts:
                parsed["year"] = date_parts[0][0]
                break
    if not parsed["venue"] and cr.get("container-title"):
        parsed["venue"] = cr["container-title"][0]
    return parsed


def s2_lookup(doi):
    url = f"{S2_PAPER_BASE}{doi}"
    params = {"fields": "citationCount,authors.authorId,authors.name"}
    resp = request_with_backoff("GET", url, api_name="s2", params=params)
    time.sleep(S2_PAUSE_SECONDS)
    if resp.status_code != 200:
        return None
    return resp.json()


def s2_author_hindex(author_id):
    url = f"{S2_AUTHOR_BASE}{author_id}"
    resp = request_with_backoff("GET", url, api_name="s2", params={"fields": "hIndex"})
    time.sleep(S2_PAUSE_SECONDS)
    if resp.status_code != 200:
        return None
    return resp.json().get("hIndex")


def enrich_with_semantic_scholar(doi_clean, parsed):
    hindex = "N/A"
    citation_count = parsed["cited_by_openalex"]
    citation_source = "OpenAlex" if citation_count is not None else ""

    try:
        s2_data = s2_lookup(doi_clean)
    except Exception as e:
        log_failure(doi_clean, "Semantic Scholar 조회", e)
        s2_data = None

    if s2_data:
        if citation_count is None:
            citation_count = s2_data.get("citationCount")
            citation_source = "Semantic Scholar" if citation_count is not None else citation_source
        s2_authors = s2_data.get("authors") or []
        author_id = s2_authors[0].get("authorId") if s2_authors else None
        if author_id:
            try:
                h = s2_author_hindex(author_id)
            except Exception as e:
                log_failure(doi_clean, "h-index 조회", e)
                h = None
            if h is not None:
                hindex = h
                stats["hindex_success"] += 1
            else:
                stats["hindex_fail"] += 1
        else:
            stats["hindex_fail"] += 1
    else:
        stats["hindex_fail"] += 1

    if citation_count is None:
        citation_count = 0
        citation_source = citation_source or "N/A"
    return hindex, citation_count, citation_source


def sanitize_filename_part(text):
    text = text.translate(INVALID_FILENAME_CHARS)
    return "_".join(text.strip().split())


def make_filename(number, title, first_author, year):
    last_name = first_author.strip().split()[-1] if first_author.strip() else "Unknown"
    parts = [number, sanitize_filename_part(title[:40]), sanitize_filename_part(last_name), str(year)]
    return "-".join(parts)


def build_record(doi_clean, parsed, hindex, citation_count, citation_source):
    return {
        "제목": parsed["title"],
        "저자": "; ".join(parsed["authors"]),
        "제1저자": parsed["first_author"],
        "제1저자 h-index": hindex,
        "출판연도": parsed["year"],
        "저널/학회명": parsed["venue"],
        "DOI": doi_clean,
        "인용수": citation_count,
        "인용수 출처": citation_source,
        "오픈액세스": "Yes" if parsed["is_oa"] else "No",
        "PDF URL": parsed["pdf_url"],
        "Google Scholar URL": f"https://scholar.google.com/scholar?q={quote(doi_clean)}",
        "PDF 확보 여부": "미확보",
    }


def save_checkpoint(records):
    rows = []
    for i, r in enumerate(records, start=1):
        num = str(i).zfill(3)
        row = dict(r)
        row["번호"] = num
        row["파일명"] = make_filename(num, row["제목"], row["제1저자"], row["출판연도"])
        rows.append(row)
    df = pd.DataFrame(rows, columns=EXCEL_COLUMNS)
    df.to_excel(CHECKPOINT_XLSX, index=False, engine="openpyxl")


def normalize_search_text(text):
    """제목/키워드 비교용 정규화: 소문자화 후 영숫자 토큰만 남긴다."""
    return " ".join(re.findall(r"[a-z0-9]+", str(text).lower()))


def keyword_title_match(title, keyword):
    """키워드 구문과 논문 제목 사이의 단순하고 재현 가능한 일치도를 계산한다."""
    title_norm = normalize_search_text(title)
    keyword_norm = normalize_search_text(keyword)
    if not title_norm or not keyword_norm:
        return 0, 0.0

    exact_phrase = int(keyword_norm in title_norm)
    title_tokens = set(title_norm.split())
    keyword_tokens = [t for t in keyword_norm.split() if len(t) >= 3]
    if not keyword_tokens:
        keyword_tokens = keyword_norm.split()
    overlap = (sum(token in title_tokens for token in keyword_tokens) / len(keyword_tokens)
               if keyword_tokens else 0.0)
    return exact_phrase, overlap


def candidate_relevance_score(candidate):
    """후보 선택용 휴리스틱 점수. 검색 재현성과 설명 가능성을 우선한다."""
    work = candidate["work"]
    hit_count = len(candidate["matched_keywords"])
    exact_phrase = candidate["best_exact_phrase"]
    title_overlap = candidate["best_title_overlap"]
    citations = work.get("cited_by_count") or 0
    year = work.get("publication_year") or 0

    # 여러 키워드에서 동시에 검색된 논문을 가장 강하게 우대한다.
    # 제목 구문/토큰 일치, 인용수(log), 최신성은 보조 지표로 사용한다.
    recency = max(0, year - 2000) / 100.0
    return (
        100.0 * hit_count
        + 20.0 * exact_phrase
        + 10.0 * title_overlap
        + math.log1p(max(0, citations))
        + recency
    )


def collect_balanced_candidates(target_max, max_pages_per_keyword, candidate_multiplier,
                                 exclude_dois=None):
    """각 키워드에서 동일한 수의 후보를 모은 뒤 DOI 기준으로 통합한다.

    exclude_dois: 이미 엑셀에 있는 논문의 DOI 집합(추가 수집 모드). 이 DOI는 후보로
    아예 세지 않아(키워드 할당량을 갉아먹지 않음) 새 논문 자리를 그만큼 더 확보한다.
    """
    exclude_dois = exclude_dois or set()
    stats["candidate_raw"] = 0
    stats["candidate_unique"] = 0
    stats["candidate_duplicates"] = 0
    stats["already_have_excluded"] = 0
    keyword_candidate_counts.clear()

    keyword_count = max(1, len(KEYWORDS))
    quota = max(1, math.ceil(candidate_multiplier * target_max / keyword_count))
    stats["keyword_quota"] = quota
    stats["candidate_multiplier"] = candidate_multiplier

    candidates = {}
    for keyword in tqdm(KEYWORDS, desc="키워드별 후보 수집"):
        accepted_for_keyword = 0
        seen_for_keyword = set()
        for work in openalex_search(keyword, max_pages_per_keyword):
            if accepted_for_keyword >= quota:
                break

            raw_doi = work.get("doi")
            if not raw_doi:
                stats["no_doi_excluded"] += 1
                continue

            doi_clean = raw_doi.replace("https://doi.org/", "").strip().lower()
            if not doi_clean:
                stats["no_doi_excluded"] += 1
                continue
            if doi_clean in exclude_dois:
                stats["already_have_excluded"] += 1
                continue
            if doi_clean in seen_for_keyword:
                continue
            seen_for_keyword.add(doi_clean)

            # 다른 키워드와 중복되는 DOI도 해당 키워드의 후보 1편으로 계산한다.
            # 이렇게 해야 각 키워드가 동일한 q편씩 검색 결과에 기여한다.
            accepted_for_keyword += 1
            stats["candidate_raw"] += 1

            title = work.get("title") or work.get("display_name") or ""
            exact_phrase, title_overlap = keyword_title_match(title, keyword)

            if doi_clean not in candidates:
                candidates[doi_clean] = {
                    "doi": doi_clean,
                    "work": work,
                    "matched_keywords": [],
                    "best_exact_phrase": exact_phrase,
                    "best_title_overlap": title_overlap,
                }
            else:
                stats["candidate_duplicates"] += 1
                candidate = candidates[doi_clean]
                candidate["best_exact_phrase"] = max(
                    candidate["best_exact_phrase"], exact_phrase
                )
                candidate["best_title_overlap"] = max(
                    candidate["best_title_overlap"], title_overlap
                )

            candidate = candidates[doi_clean]
            if keyword not in candidate["matched_keywords"]:
                candidate["matched_keywords"].append(keyword)

        keyword_candidate_counts[keyword] = accepted_for_keyword

    for candidate in candidates.values():
        candidate["relevance_score"] = candidate_relevance_score(candidate)

    stats["candidate_unique"] = len(candidates)
    return sorted(
        candidates.values(),
        key=lambda c: (
            -c["relevance_score"],
            -(c["work"].get("cited_by_count") or 0),
            -(c["work"].get("publication_year") or 0),
            c["doi"],
        ),
    )


def collect(target_max, max_pages_per_keyword, candidate_multiplier, exclude_dois=None):
    """균형 후보군을 만든 후 적합도 순으로 검증·보강하여 최종 N편을 선정한다."""
    ranked_candidates = collect_balanced_candidates(
        target_max, max_pages_per_keyword, candidate_multiplier, exclude_dois=exclude_dois
    )

    records = []
    for candidate in tqdm(ranked_candidates, desc="후보 검증/메타데이터 보강"):
        if len(records) >= target_max:
            break

        doi_clean = candidate["doi"]
        parsed = parse_openalex_work(candidate["work"])
        if parsed is None:
            stats["no_doi_excluded"] += 1
            continue

        parsed = fill_missing_from_crossref(parsed, doi_clean)
        if not parsed["title"] or not parsed["authors"] or not parsed["year"]:
            log_failure(doi_clean, "메타데이터 검증", "필수 필드(제목/저자/연도) 누락")
            continue

        hindex, citation_count, citation_source = enrich_with_semantic_scholar(
            doi_clean, parsed
        )
        record = build_record(
            doi_clean, parsed, hindex, citation_count, citation_source
        )
        record["검색 키워드"] = "; ".join(candidate["matched_keywords"])
        record["키워드 일치 수"] = len(candidate["matched_keywords"])
        record["적합도 점수"] = round(candidate["relevance_score"], 3)
        records.append(record)

        stats["oa_count" if parsed["is_oa"] else "paid_count"] += 1

        if len(records) % CHECKPOINT_EVERY == 0:
            save_checkpoint(records)

    return records


def sort_key(r):
    """최종 정렬 기준: 인용수(1순위, 내림차순) → 적합도 점수 → 제1저자 h-index → 출판연도.

    인용수가 가장 많은 논문이 목록 맨 위에 오도록 한다. 인용수가 같으면 적합도 점수가 높은 순,
    그다음 h-index·최신순으로 정렬한다.
    """
    relevance = r["적합도 점수"] if isinstance(r["적합도 점수"], (int, float)) else 0
    citation = r["인용수"] if isinstance(r["인용수"], (int, float)) else 0
    h = r["제1저자 h-index"]
    h_val = h if isinstance(h, (int, float)) else -1
    year = r["출판연도"] if isinstance(r["출판연도"], (int, float)) else 0
    return (-citation, -relevance, -h_val, -year)


def finalize(records, start_num=1):
    """번호를 매기고 파일명을 만든다.

    start_num: 번호를 매기기 시작할 값(기본 1). 추가 수집 모드에서는 기존 논문 번호를
    그대로 두고 새 논문에만 그 뒤 번호를 이어 붙이기 위해 len(기존)+1을 넘겨준다.
    """
    records_sorted = sorted(records, key=sort_key)
    for i, r in enumerate(records_sorted, start=start_num):
        num = str(i).zfill(3)
        r["번호"] = num
        r["파일명"] = make_filename(num, r["제목"], r["제1저자"], r["출판연도"])
    return records_sorted


def write_history_log(records, elapsed):
    lines = [
        f"# 작업 이력 (주제: {cfg.TOPIC})",
        f"실행 시각: {datetime.now().isoformat(timespec='seconds')}",
        f"검색 키워드: {KEYWORDS}",
        f"목표 개수: {cfg.TARGET_COUNT}",
        f"후보 배수(γ): {stats['candidate_multiplier']}",
        f"키워드별 후보 할당(q): {stats['keyword_quota']}편",
        "",
        "## 균형 후보 수집 통계",
        f"- 중복 제거 전 후보: {stats['candidate_raw']}편",
        f"- DOI 중복: {stats['candidate_duplicates']}편",
        f"- DOI 중복 제거 후 후보: {stats['candidate_unique']}편",
        *[f"- {keyword}: {count}편" for keyword, count in keyword_candidate_counts.items()],
        "",
        "## API 호출 통계",
        f"- OpenAlex 호출: {stats['openalex_calls']}회",
        f"- Semantic Scholar 호출: {stats['s2_calls']}회",
        f"- Crossref 호출: {stats['crossref_calls']}회",
        "",
        "## 수집 결과 요약",
        f"- 총 수집: {len(records)}편",
        f"- 오픈액세스: {stats['oa_count']}편 / 유료: {stats['paid_count']}편",
        f"- DOI 없음으로 제외: {stats['no_doi_excluded']}편",
        f"- h-index 조회 성공: {stats['hindex_success']}건 / 실패: {stats['hindex_fail']}건",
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
    with open(LOG_MD, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def write_append_history_log(existing_count, added_records, elapsed):
    lines = [
        "",
        f"## [추가 수집] 실행 시각: {datetime.now().isoformat(timespec='seconds')}",
        f"검색 키워드: {KEYWORDS}",
        f"기존 {existing_count}편 + 신규 {len(added_records)}편 = 총 {existing_count + len(added_records)}편",
        f"이미 보유 중이라 후보에서 제외한 DOI: {stats['already_have_excluded']}건",
        f"오픈액세스: {stats['oa_count']}편 / 유료: {stats['paid_count']}편",
        f"총 소요 시간: {elapsed:.1f}초 ({elapsed / 60:.1f}분)",
    ]
    with open(LOG_MD, "a", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")


def main():
    parser = argparse.ArgumentParser(description=f"[{cfg.TOPIC}] 논문 리스트 수집")
    parser.add_argument("--max-papers", type=int, default=cfg.TARGET_COUNT,
                         help=f"수집 목표 개수 (기본: config.TARGET_COUNT={cfg.TARGET_COUNT})")
    parser.add_argument("--max-pages", type=int, default=cfg.MAX_PAGES_PER_KEYWORD,
                         help="키워드당 OpenAlex 최대 페이지 수")
    parser.add_argument(
        "--candidate-multiplier", type=float, default=CANDIDATE_MULTIPLIER,
        help=("균형 후보 수집 배수 γ. 키워드별 후보 수는 "
              "ceil(γ × 목표수 / 키워드수)로 계산")
    )
    parser.add_argument(
        "--append", action="store_true",
        help=("기존 엑셀을 덮어쓰지 않고 유지한 채, --max-papers를 '새 전체 목표 편수'로 보고 "
              "모자란 만큼만 새 논문을 찾아 뒤에 추가한다(DOI 기준 중복 자동 제외, 기존 번호 유지).")
    )
    args = parser.parse_args()

    if args.max_papers <= 0:
        parser.error("--max-papers는 1 이상이어야 합니다.")
    if args.candidate_multiplier <= 0:
        parser.error("--candidate-multiplier는 0보다 커야 합니다.")

    if args.append:
        if not os.path.exists(OUTPUT_XLSX):
            parser.error(f"--append이지만 기존 엑셀이 없습니다: {OUTPUT_XLSX} (처음엔 --append 없이 실행하세요.)")
        existing_df = pd.read_excel(OUTPUT_XLSX, dtype={"번호": str})
        existing_df["번호"] = existing_df["번호"].astype(str).str.zfill(3)
        existing_dois = {str(d).replace("https://doi.org/", "").strip().lower()
                          for d in existing_df["DOI"].dropna()}
        needed = args.max_papers - len(existing_df)
        print(f"[주제: {cfg.TOPIC}] 추가 수집 (기존 {len(existing_df)}편, 새 전체 목표 {args.max_papers}편)")
        if needed <= 0:
            print(f"이미 {len(existing_df)}편으로 목표 {args.max_papers}편 이상입니다. 추가 수집 없이 종료합니다.")
            return
        print(f"검색 키워드: {KEYWORDS}")
        print(f"필요한 추가 편수: {needed}편 (기존 논문 DOI {len(existing_dois)}개는 후보에서 자동 제외)")
        start_time = time.time()
        records = collect(needed, args.max_pages, args.candidate_multiplier,
                           exclude_dois=existing_dois)
        elapsed = time.time() - start_time

        if len(records) < needed:
            print(f"참고: 추가 목표({needed}편)보다 적게 수집됨 — 현재 {len(records)}편. "
                  f"키워드를 늘리거나 --max-pages를 키우면 더 모을 수 있습니다.")

        new_records_sorted = finalize(records, start_num=len(existing_df) + 1)
        new_df = pd.DataFrame(new_records_sorted, columns=EXCEL_COLUMNS)
        combined_df = pd.concat([existing_df, new_df], ignore_index=True)
        combined_df.to_excel(OUTPUT_XLSX, index=False, engine="openpyxl")
        write_append_history_log(len(existing_df), new_records_sorted, elapsed)

        print(f"\n==== [{cfg.TOPIC}] 추가 수집 완료 ====")
        print(f"기존 {len(existing_df)}편 + 신규 {len(new_records_sorted)}편 = 총 {len(combined_df)}편")
        print(f"이미 보유 중이라 제외한 DOI: {stats['already_have_excluded']}건")
        print(f"오픈액세스: {stats['oa_count']} / 유료: {stats['paid_count']}")
        print(f"총 소요 시간: {elapsed:.1f}초 ({elapsed / 60:.1f}분)")
        print(f"저장 경로: {os.path.abspath(OUTPUT_XLSX)}")
        return

    keyword_count = max(1, len(KEYWORDS))
    quota = math.ceil(args.candidate_multiplier * args.max_papers / keyword_count)
    print(f"[주제: {cfg.TOPIC}] 논문 수집 시작 (최종 목표 {args.max_papers}편)")
    print(f"검색 키워드: {KEYWORDS}")
    print(f"균형 후보 수집: γ={args.candidate_multiplier}, 키워드별 q={quota}편, "
          f"중복 제거 전 최대 {quota * keyword_count}편")
    start_time = time.time()
    records = collect(args.max_papers, args.max_pages, args.candidate_multiplier)
    elapsed = time.time() - start_time

    if len(records) < args.max_papers:
        print(f"참고: 목표({args.max_papers}편)보다 적게 수집됨 — 현재 {len(records)}편. "
              f"키워드를 늘리거나 --max-pages를 키우면 더 모을 수 있습니다.")

    records_sorted = finalize(records)
    df = pd.DataFrame(records_sorted, columns=EXCEL_COLUMNS)
    df.to_excel(OUTPUT_XLSX, index=False, engine="openpyxl")
    write_history_log(records_sorted, elapsed)

    print(f"\n==== [{cfg.TOPIC}] 수집 완료 ====")
    print(f"총 수집 논문 수: {len(records_sorted)}")
    print(f"균형 후보: 키워드별 {stats['keyword_quota']}편 / "
          f"중복 전 {stats['candidate_raw']}편 / DOI 중복 제거 후 {stats['candidate_unique']}편")
    for keyword, count in keyword_candidate_counts.items():
        print(f"  - {keyword}: {count}편")
    print(f"오픈액세스: {stats['oa_count']} / 유료: {stats['paid_count']}")
    print(f"DOI 없어서 제외: {stats['no_doi_excluded']}")
    print(f"h-index 조회 성공: {stats['hindex_success']} / 실패: {stats['hindex_fail']}")
    print(f"API 호출 - OpenAlex: {stats['openalex_calls']} / "
          f"Semantic Scholar: {stats['s2_calls']} / Crossref: {stats['crossref_calls']}")
    print(f"총 소요 시간: {elapsed:.1f}초 ({elapsed / 60:.1f}분)")
    print(f"저장 경로: {os.path.abspath(OUTPUT_XLSX)}")


if __name__ == "__main__":
    main()
