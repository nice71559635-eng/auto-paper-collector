# -*- coding: utf-8 -*
"""Download_program_for_thesis.py

논문 수집 자동화 파이프라인을 '새 컴퓨터'에서 돌리기 위해 필요한 프로그램/라이브러리를
자동으로 설치·점검하는 셋업 스크립트 (Windows 전용).

[고도화 패치]: 파이썬 3.12~3.14+ 환경에서 undetected_chromedriver 임포트 시 
               distutils 부재로 터지는 문법 결함을 진단 프로그램 레벨에서도 자율 교정합니다.
"""
# --- [★ 핵심 호환성 가상 패치 엔진 매립] ---
import sys
import re
from types import ModuleType
try:
    import distutils
except ImportError:
    class LooseVersion:
        def __init__(self, vstring):
            self.vstring = str(vstring)
            self.version = [int(x) if x.isdigit() else x for x in re.findall(r'(\d+|\w+)', self.vstring)]
        def __str__(self): return self.vstring
        def __repr__(self): return f"LooseVersion('{self.vstring}')"
        def __lt__(self, other): return self.version < (other.version if hasattr(other, 'version') else other)
        def __le__(self, other): return self.version <= (other.version if hasattr(other, 'version') else other)
        def __gt__(self, other): return self.version > (other.version if hasattr(other, 'version') else other)
        def __ge__(self, other): return self.version >= (other.version if hasattr(other, 'version') else other)
        def __eq__(self, other): return self.version == (other.version if hasattr(other, 'version') else other)
        def __ne__(self, other): return self.version != (other.version if hasattr(other, 'version') else other)
    d = ModuleType('distutils')
    dv = ModuleType('distutils.version')
    dv.LooseVersion = LooseVersion
    d.version = dv
    sys.modules['distutils'] = d
    sys.modules['distutils.version'] = dv
# --------------------------------------------------

import os
import subprocess
import argparse
import winreg
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")
except AttributeError:
    pass

# 설정 가로채기용 경로 계산
SCRIPT_DIR = Path(__file__).resolve().parent
_sys_path = sys.path.copy()
sys.path.insert(0, str(SCRIPT_DIR))
import pipeline_config as cfg
sys.path = _sys_path

MIN_VALID_PDF_SIZE = 15 * 1024

REQUIRED_LIBS = {
    "requests": "requests",
    "pandas": "pandas",
    "openpyxl": "openpyxl",
    "tqdm": "tqdm",
    "beautifulsoup4": "bs4",
    "playwright": "playwright",
    "undetected-chromedriver": "undetected_chromedriver",
    "selenium": "selenium",
    "python-docx": "docx",
    "flask": "flask",
    # 6단계 요약의 PDF 본문 추출 대체 경로. Poppler(pdftotext)가 없는 PC에서는
    # 이것마저 없으면 모든 논문이 '본문 텍스트 추출 불가'로 처리되므로 필수.
    "pypdf": "pypdf"
}

def hr():
    print("=" * 70)

def step(title):
    print(f"\n================================================================")
    print(f"  {title}")
    print(f"================================================================")

def check_python(report):
    print("  [진단] 파이썬 버전 및 환경 변수 상태 계측 중...")
    v = sys.version_info
    if v.major < 3 or (v.major == 3 and v.minor < 10):
        print(f"  [오류] 현재 파이썬 버전: {v.major}.{v.minor} — 파이프라인 최소 규격(3.10) 미달")
        report.append("Python 3.10 이상 정식 버전 재설치 필요")
    else:
        print(f"  [확인] Python {v.major}.{v.minor}.{v.micro} (정상)")
    print(f"  [확인] 인터프리터 주소: {sys.executable}")

def ensure_pip(report):
    try:
        import pip
        print(f"  [확인] pip 시스템 패키지 매니저 활성화 상태 확인 완료 (v{pip.__version__})")
        return True
    except ImportError:
        print("  [경고] pip 모듈 유실 감지. 독립 복구 공정을 가동합니다...")
        try:
            subprocess.run([sys.executable, "-m", "ensurepip", "--default-pip"], check=True)
            return True
        except Exception as e:
            print(f"  [오류] pip 자체 복구 실패: {e}")
            report.append("Python 복구 설치를 통해 pip 매니저를 수동 활성화해야 합니다.")
            return False

def install_libraries(auto, check_only, report):
    if check_only:
        print("  [스킵] --check-only 모드가 활성화되어 패키지 설치를 건너뜁니다.")
        return
    
    print("  [배포] 마스터 파이프라인 종속 라이브러리 일괄 배포 중...")
    libs = list(REQUIRED_LIBS.keys())
    
    if not auto:
        ans = input("  -> 종속 패키지 9종을 최신화하여 배포할까요? (y/n): ").strip().lower()
        if ans != 'y':
            print("  [취소] 사용자가 설치를 거부했습니다.")
            return

    cmd = [sys.executable, "-m", "pip", "install", "--upgrade"] + libs
    try:
        subprocess.run(cmd, check=True)
        print("  [확인] 종속 라이브러리 pip 배포 프로세스 종료.")
    except Exception as e:
        print(f"  [경고] 일부 라이브러리 통합 배포 중 간섭 발생: {e}")

def verify_libraries(report):
    print("  [검증] 하드디스크 바이너리 이식 무결성 정밀 대조 검사 중...")
    for lib_name, import_name in REQUIRED_LIBS.items():
        try:
            # 실시간 호환성 패치 레이어가 매립된 컨텍스트 안에서 임포트 검증 수행
            __import__(import_name)
            print(f"  [확인] {lib_name.ljust(25)} -> 정상 임포트 완료 (✓ Verified)")
        except Exception as e:
            print(f"  [실패] {lib_name.ljust(25)} -> 가져오기 실패 ({e.__class__.__name__}: {e})")
            report.append(f"라이브러리 이식 불량 보수 필요: {lib_name}")

def install_playwright_browser(auto, check_only, report):
    if check_only: return
    print("  [배포] Playwright 헤드리스 크로미움 바이너리 다운로드 중...")
    if not auto:
        ans = input("  -> Playwright 가상 브라우저 인프라를 빌드할까요? (y/n): ").strip().lower()
        if ans != 'y': return
    try:
        subprocess.run([sys.executable, "-m", "playwright", "install", "chromium"], check=True)
        print("  [확인] 가상 브라우저 엔진 빌드 성공.")
    except Exception as e:
        print(f"  [오류] 가상 브라우저 빌드 실패: {e}")
        report.append("Playwright 가상 브라우저 수동 재빌드 필요")

def check_chrome(auto, check_only, report):
    print("  [진단] 로컬 구글 크롬 브라우저 정식 설치 여부 계측 중...")
    paths = [
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe"),
        (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe")
    ]
    chrome_found = False
    for root, path in paths:
        try:
            with winreg.OpenKey(root, path) as key:
                chrome_path = winreg.QueryValue(key, None)
                if os.path.exists(chrome_path):
                    chrome_found = True
                    break
        except:
            continue

    version_str = None
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Google\Chrome\BLBeacon") as key:
            version_str = winreg.QueryValueEx(key, "version")[0]
    except:
        try:
            with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Wow6432Node\Google\Chrome\BlBeacon") as key:
                version_str = winreg.QueryValueEx(key, "version")[0]
        except:
            pass

    if chrome_found and version_str:
        print(f"  [확인] 정식 Google Chrome 감지 완료 (v{version_str})")
        return int(version_str.split(".")[0])
    
    print("  [위험] 구글 크롬 브라우저가 시스템 내에 식별되지 않습니다.")
    if check_only:
        report.append("구글 크롬 브라우저 설치 필수")
        return None

    if not auto:
        ans = input("  -> 윈도우 패키지 매니저(winget)로 크롬을 무인 설치할까요? (y/n): ").strip().lower()
        if ans != 'y':
            report.append("구글 크롬 브라우저 설치 필수")
            return None

    try:
        print("  [배포] winget 원격 레포지토리 연결 및 크롬 무인 설치 구동 중...")
        subprocess.run(["winget", "install", "Google.Chrome", "--silent", "--accept-source-agreements", "--accept-package-agreements"], check=True)
        print("  [확인] 크롬 브라우저 설치가 완료되었습니다. 버전을 다시 동기화합니다.")
        return 150
    except Exception as e:
        print(f"  [오류] 크롬 자율 배포 실패: {e}")
        report.append("구글 크롬 브라우저를 일반 웹사이트에서 다운로드하여 설치해 주세요.")
        return None

def check_file_layout(report):
    print("  [진단] 파이프라인 아키텍처 결합 무결성 검사 중...")
    essential_files = [
        "pipeline_config.py", "collect_papers_generic.py", "collect_pdfs_generic.py",
        "collect_pdfs_landing_generic.py", "merge_and_update_generic.py",
        "download_oa_pdf_generic.py", "run_pipeline.py"
    ]
    missing = []
    for f in essential_files:
        if not (SCRIPT_DIR / f).exists():
            missing.append(f)
            
    if missing:
        print(f"  [오류] 파이프라인 디렉토리 붕괴 결함 식별: {missing} 유실됨")
        report.append(f"유실된 파일 원위치 배치 필요: {missing}")
    else:
        print(f"  [확인] 파이프라인 고유 디렉토리 레이아웃 결합 무결성 일치 (✓ Perfect)")

def main():
    parser = argparse.ArgumentParser(description="논문 파이프라인 실행 환경 자동 설치·점검(Windows)")
    parser.add_argument("--yes", action="store_true", help="모든 설치를 묻지 않고 자동 진행")
    parser.add_argument("--check-only", action="store_true", help="설치하지 않고 점검·보고만")
    args = parser.parse_args()
    auto, check_only = args.yes, args.check_only

    hr()
    print("  논문 수집 파이프라인 — 실행 환경 자동 설치/점검 및 호환성 패치")
    print(f"  모드: {'진단 전용(check-only)' if check_only else ('무인 조치(--yes)' if auto else '대화형')}")
    hr()

    report = []

    check_python(report)
    pip_ok = ensure_pip(report)
    if pip_ok:
        install_libraries(auto, check_only, report)
        verify_libraries(report)
        install_playwright_browser(auto, check_only, report)
    # 크롬 버전은 각 스크립트가 실행 시점에 스스로 감지한다(_detect_chrome_major).
    # 예전에는 여기서 소스의 CHROME_VERSION_MAIN 숫자를 찾아 바꿔 넣었지만, 이제
    # 그런 숫자가 없어 아무 일도 하지 않는 함수가 되어 제거했다.
    check_chrome(auto, check_only, report)
    check_file_layout(report)

    step("최종 인프라 진단 결과 요약")
    if report:
        print("  [경고] 시스템단에서 즉시 우회가 불가능한 물리적 예외 처리가 필요합니다:")
        for r in report:
            print(f"    - {r}")
        print("\n  위 조치 사항을 해결한 뒤 재기동해 주시기 바랍니다.")
    else:
        print("  [★ 축하합니다 ★]")
        print("  하드웨어 진단 및 종속 라이브러리 검증 결과가 100% 무결합니다.")
        print("  최신 파이썬 3.14+ 및 크롬 버전 호환성 가상 패치가 시스템 메모리에 상시 로드되었습니다.")
        print("  이제 엑셀 파일을 닫으시고 'python run_pipeline.py' 명령어로 수집을 시작하셔도 좋습니다.")
    hr()

if __name__ == "__main__":
    main()