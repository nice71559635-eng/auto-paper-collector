"""설치 상태 진단 — 특히 5단계(브라우저 사용 단계)가 실패하는 원인을 찾는다.

다른 PC에서 "논문은 모이는데 PDF가 거의 안 받아진다" 싶을 때 실행하면,
어느 항목이 문제인지 한 화면으로 보여준다.

실행:  python 진단.py     (또는 진단_실행.bat 더블클릭)
"""
from __future__ import annotations

import re
import subprocess
import sys
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")
except AttributeError:
    pass

BASE = Path(__file__).resolve().parent
OK, NG, WARN = "[정상]", "[문제]", "[주의]"
problems: list[str] = []


def line(mark: str, text: str) -> None:
    print(f"  {mark} {text}")


def chrome_version() -> str | None:
    """설치된 크롬의 버전을 찾는다(레지스트리 → 파일 순)."""
    try:
        out = subprocess.run(
            ["powershell", "-NoProfile", "-Command",
             r"$p=@('C:\Program Files\Google\Chrome\Application\chrome.exe',"
             r"'C:\Program Files (x86)\Google\Chrome\Application\chrome.exe');"
             r"foreach($x in $p){if(Test-Path $x){(Get-Item $x).VersionInfo.ProductVersion;break}}"],
            capture_output=True, text=True, timeout=30,
        )
        v = (out.stdout or "").strip()
        return v or None
    except Exception:
        return None


print("=" * 62)
print("  논문 수집 자동화 — 설치 상태 진단")
print("=" * 62)

# 1. 파이썬
print("\n[1] 파이썬")
v = sys.version_info
if v >= (3, 10):
    line(OK, f"Python {v.major}.{v.minor}.{v.micro}")
else:
    line(NG, f"Python {v.major}.{v.minor} — 3.10 이상이 필요합니다")
    problems.append("Python 3.10 이상 설치")

# 2. 라이브러리
print("\n[2] 필요한 라이브러리")
libs = {
    "requests": "requests", "pandas": "pandas", "openpyxl": "openpyxl",
    "tqdm": "tqdm", "beautifulsoup4": "bs4", "playwright": "playwright",
    "undetected-chromedriver": "undetected_chromedriver", "selenium": "selenium",
    "flask": "flask",
}
missing = []
for name, mod in libs.items():
    try:
        __import__(mod)
        line(OK, name)
    except Exception as e:
        line(NG, f"{name} — {e.__class__.__name__}")
        missing.append(name)
if missing:
    problems.append("pip install " + " ".join(missing))

# 3. 크롬 버전 (5단계 실패의 최대 원인)
print("\n[3] 크롬 버전  ★ 5단계가 실패하는 가장 흔한 원인")
cv = chrome_version()
if not cv:
    line(NG, "크롬을 찾지 못했습니다")
    problems.append("Google Chrome 설치")
else:
    major = cv.split(".")[0]
    line(OK, f"설치된 크롬: {cv} (메이저 {major})")
    for fn in ("download_oa_pdf_generic.py",):
        p = BASE / fn
        if not p.exists():
            line(WARN, f"{fn} 없음")
            continue
        src = p.read_text(encoding="utf-8")
        if "_detect_chrome_major" in src:
            # 실행할 때마다 자동 감지 -> 크롬이 업데이트돼도 어긋나지 않음
            ns: dict = {}
            m = re.search(r"def _detect_chrome_major.*?^CHROME_VERSION_MAIN = _detect_chrome_major\(\)",
                           src, re.S | re.M)
            detected = None
            if m:
                try:
                    exec(m.group(0), ns)
                    detected = ns.get("CHROME_VERSION_MAIN")
                except Exception:
                    pass
            if detected is None:
                line(WARN, f"{fn}: 자동 감지 방식이나 이번엔 버전을 못 찾음 "
                            "(드라이버가 스스로 판단하므로 대개 문제없음)")
            elif str(detected) == major:
                line(OK, f"{fn}: 자동 감지 {detected} — 설치된 크롬과 일치")
            else:
                line(WARN, f"{fn}: 자동 감지 {detected} / 설치 {major} — 크롬 업데이트 직후일 수 있음")
        else:
            m = re.search(r"CHROME_VERSION_MAIN\s*=\s*(\d+)", src)
            code_v = m.group(1) if m else "?"
            if code_v == major:
                line(OK, f"{fn}: 고정값 {code_v} — 지금은 일치(크롬이 업데이트되면 깨집니다)")
            else:
                line(NG, f"{fn}: 고정값 {code_v} — 설치된 크롬({major})과 불일치!")
                problems.append(f"{fn}가 옛 버전입니다. 최신 설치 파일로 다시 설치하세요"
                                 " (최신본은 크롬 버전을 자동 감지합니다)")

# 4. Playwright 브라우저 (3단계용)
print("\n[4] Playwright 브라우저 (3단계)")
try:
    from playwright.sync_api import sync_playwright
    with sync_playwright() as pw:
        b = pw.chromium.launch(headless=True)
        b.close()
    line(OK, "정상 실행됨")
except Exception as e:
    line(NG, f"{e.__class__.__name__}: {str(e)[:80]}")
    problems.append("python -m playwright install chromium")

# 5. Claude Code (7단계 번역)
print("\n[5] Claude Code (7단계 번역)")
try:
    sys.path.insert(0, str(BASE / "webapp"))
    import claude_bridge
    exe = claude_bridge.find_claude_executable()
    if not exe:
        line(NG, "claude 실행 파일을 찾지 못했습니다")
        problems.append("https://claude.ai/download 에서 Claude 데스크톱 앱 설치")
    else:
        line(OK, f"찾음: {exe}")
        r = claude_bridge.check_login_status(timeout=60)
        if r["logged_in"]:
            line(OK, "로그인 상태 정상")
        else:
            line(NG, "로그인 필요 — 대시보드의 'Claude 연동하기'")
            problems.append("Claude Code 로그인")
except Exception as e:
    line(WARN, f"확인 불가: {e.__class__.__name__}")

# 6. 설정
print("\n[6] 현재 설정")
try:
    sys.path.insert(0, str(BASE))
    import pipeline_config as cfg
    line(OK, f"주제={cfg.TOPIC} / 목표={cfg.TARGET_COUNT}편 / 키워드 {len(cfg.KEYWORDS)}개")
    line(OK, f"결과 저장 위치: {cfg.BASE}")
except Exception as e:
    line(NG, f"설정 파일 오류: {e}")
    problems.append("pipeline_config.py 확인")

# 결과
print("\n" + "=" * 62)
if problems:
    print(f"  문제 {len(problems)}건 — 아래를 처리하세요")
    print("=" * 62)
    for i, s in enumerate(problems, 1):
        print(f"  {i}. {s}")
else:
    print("  모든 항목 정상입니다.")
    print("=" * 62)
print()
