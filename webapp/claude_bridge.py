"""claude CLI(헤드리스) 호출 래퍼 — 7단계(번역) 등 AI 판단이 필요한 단계에서 사용.

이미 로그인된 Claude Code CLI 계정을 그대로 재사용한다(별도 API 키 불필요).
단, Claude 데스크톱 앱에 번들된 claude.exe를 자식 프로세스로 직접 호출하면
"Not logged in"이 뜰 수 있음이 확인됨 — 이 경우 사람이 일반 PowerShell 창에서
`claude login`을 한 번 실행해 CLI 자체를 로그인해 둬야 한다(데스크톱 앱 로그인과는 별개 저장소).
"""
from __future__ import annotations

import glob
import json
import os
import shutil
import subprocess
from pathlib import Path
from typing import Optional
from urllib.parse import quote

_CACHED_PATH: Optional[str] = None

# Claude Code는 별도 제품이라 우리 설치 프로그램에 포함할 수 없다. 그래서 이 PC에 없을 때
# "무엇을 어디서 받아야 하는지"까지 알려준다(단순히 '못 찾았다'만 뜨면 원인을 알기 어렵다).
NOT_INSTALLED_MSG = (
    "이 PC에 Claude Code가 설치돼 있지 않습니다.\n\n"
    "해결 방법:\n"
    "1) https://claude.ai/download 에서 Claude 데스크톱 앱을 설치하세요 "
    "(Claude Code가 함께 들어 있습니다).\n"
    "2) 앱에 로그인한 뒤, 이 화면의 'Claude 연동하기'를 다시 누르세요.\n\n"
    "※ 번역(7단계) 자동화에만 쓰이므로, 설치하지 않으면 1~6단계까지만 진행됩니다."
)


class ClaudeCallError(RuntimeError):
    """claude CLI를 찾지 못했거나, 호출이 실패했거나, 로그인이 필요할 때."""


def _version_key(path: str) -> tuple:
    """'.../claude-code/2.1.219/claude.exe' 의 버전 폴더명을 숫자로 비교하기 위한 키.

    최근 앱은 '.../claude-code/2.1.354/3c0bcad9fa80/claude.exe' 처럼 버전 폴더 아래에
    해시 폴더를 하나 더 두므로, 위로 올라가며 처음 나오는 '숫자.숫자...' 폴더를 버전으로 본다.
    문자열 정렬을 쓰면 '2.1.9' 가 '2.1.219' 보다 뒤로 와서 옛 버전이 선택된다.
    """
    for part in Path(path).parents:
        try:
            return tuple(int(x) for x in part.name.split("."))
        except ValueError:
            continue
    return (0,)


def _candidate_patterns() -> list[str]:
    """claude.exe 가 있을 만한 위치들.

    Claude 데스크톱 앱은 설치 방식에 따라 서로 다른 곳에 CLI를 둔다.
      - claude.ai에서 받은 일반 설치본 : %APPDATA%\\Claude\\claude-code\\{버전}\\claude.exe
                                        (최근 버전은 {버전}\\{해시}\\claude.exe 로 한 단계 더 깊다)
      - Microsoft Store(MSIX) 설치본   : %LOCALAPPDATA%\\Packages\\Claude_*\\LocalCache\\Roaming\\...
    한쪽만 보면 다른 방식으로 설치한 PC에서 "설치돼 있는데 못 찾는" 문제가 생긴다.
    """
    appdata = os.environ.get("APPDATA", "")
    local = os.environ.get("LOCALAPPDATA", "")
    home = os.environ.get("USERPROFILE", "")
    pats: list[str] = []
    bundle_dirs: list[Path] = []  # 데스크톱 앱이 CLI를 넣어 두는 claude-code 폴더들
    if appdata:
        bundle_dirs.append(Path(appdata) / "Claude" / "claude-code")
        pats.append(str(Path(appdata) / "npm" / "claude.cmd"))
    if local:
        bundle_dirs.append(Path(local) / "Packages" / "Claude_*" / "LocalCache" / "Roaming"
                           / "Claude" / "claude-code")
        bundle_dirs.append(Path(local) / "Claude" / "claude-code")
        bundle_dirs.append(Path(local) / "Programs" / "Claude" / "claude-code")
    for d in bundle_dirs:
        pats.append(str(d / "*" / "claude.exe"))        # {버전}\claude.exe
        pats.append(str(d / "*" / "*" / "claude.exe"))  # {버전}\{해시}\claude.exe
    if home:
        pats.append(str(Path(home) / ".local" / "bin" / "claude.exe"))
    return pats


def find_claude_executable() -> Optional[str]:
    """PATH에서 먼저 찾고, 없으면 Claude 데스크톱 앱 번들 경로들을 폭넓게 탐색한다."""
    global _CACHED_PATH
    if _CACHED_PATH and Path(_CACHED_PATH).exists():
        return _CACHED_PATH

    on_path = shutil.which("claude") or shutil.which("claude.cmd") or shutil.which("claude.exe")
    if on_path:
        _CACHED_PATH = on_path
        return on_path

    found: list[str] = []
    for pattern in _candidate_patterns():
        found.extend(glob.glob(pattern))
    if found:
        # 버전 폴더가 있는 경로는 숫자 기준 최신을 고른다.
        _CACHED_PATH = max(found, key=_version_key)
        return _CACHED_PATH
    return None


def call_claude_headless(prompt: str, cwd: Optional[str] = None, timeout: int = 300) -> str:
    """claude -p 를 헤드리스로 호출해 응답 텍스트를 반환한다. 실패 시 ClaudeCallError."""
    exe = find_claude_executable()
    if not exe:
        raise ClaudeCallError(
            NOT_INSTALLED_MSG
        )
    try:
        result = subprocess.run(
            [exe, "-p", prompt],
            cwd=cwd,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
        )
    except subprocess.TimeoutExpired as exc:
        raise ClaudeCallError(f"claude CLI 응답이 {timeout}초 안에 오지 않았습니다(시간 초과).") from exc

    out = (result.stdout or "").strip()
    err = (result.stderr or "").strip()
    combined = f"{out}\n{err}".lower()
    if result.returncode != 0 or "not logged in" in combined:
        raise ClaudeCallError(
            "claude CLI 인증이 필요합니다. 대시보드의 'Claude 연동하기' 버튼으로 로그인하거나, "
            "일반 PowerShell 창에서 'claude'를 실행한 뒤 '/login'으로 로그인하세요. (Claude "
            "데스크톱 앱 로그인과는 별개 저장소라 CLI에서도 한 번은 로그인해야 합니다.)\n"
            f"반환코드 {result.returncode} / 출력 일부: {(out or err)[:300]}"
        )
    return out


def check_login_status(timeout: int = 30) -> dict:
    """CLI 로그인 상태를 확인한다.

    `claude auth status --json` 은 **API 사용량을 쓰지 않고** 즉시 답한다.
    예전에는 실제 질문을 한 번 던져 확인했는데, 버튼 한 번이 곧 요금이라 눌러보기 부담스러웠다.

    반환: {"logged_in": bool, "detail": str}
    """
    exe = find_claude_executable()
    if not exe:
        return {"logged_in": False, "detail": NOT_INSTALLED_MSG}
    try:
        proc = subprocess.run([exe, "auth", "status", "--json"],
                              capture_output=True, text=True,
                              encoding="utf-8", errors="replace", timeout=timeout)
        info = json.loads(proc.stdout or "{}")
    except (OSError, subprocess.TimeoutExpired, json.JSONDecodeError) as exc:
        return {"logged_in": False,
                "detail": f"로그인 상태를 확인하지 못했습니다({type(exc).__name__})."}

    if not info.get("loggedIn"):
        return {"logged_in": False, "detail": "아직 로그인되지 않았습니다."}

    email = info.get("email") or "계정 정보 없음"
    plan = info.get("subscriptionType") or ""
    return {"logged_in": True,
            "detail": f"{email} 로 로그인됨" + (f" ({plan} 구독)" if plan else "")}


def launch_login_console() -> bool:
    """CLI 로그인만 곧바로 진행하는 창을 띄운다.

    `claude` 를 그냥 실행하면 테마 선택 -> 로그인 방식 선택 -> 브라우저 순서라 처음 쓰는
    사람에게 복잡했다. `auth login --claudeai` 는 그 단계를 건너뛰고 브라우저 승인 화면으로
    바로 간다(승인만 누르면 끝).

    참고: Claude '앱' 로그인과 'CLI' 로그인은 저장소가 다르다(앱: APPDATA 아래 Claude 폴더,
    CLI: ~/.claude/.credentials.json). 7단계 번역은 CLI 를 직접 호출하므로 여기서
    CLI 를 로그인시켜야 하며, 앱을 여는 것으로는 대체할 수 없다.
    """
    exe = find_claude_executable()
    if not exe:
        return False
    creationflags = subprocess.CREATE_NEW_CONSOLE if os.name == "nt" else 0
    try:
        subprocess.Popen([exe, "auth", "login", "--claudeai"], creationflags=creationflags)
    except OSError:
        return False
    return True


# ---------------------------------------------------------------- 편집 모드
# Claude 데스크톱 앱이 등록하는 딥링크. 앱 리소스에서 확인한 실제 형식이다:
#   claude://code/new?folder=<URL 인코딩된 폴더 경로>
# 이걸 쓰면 콘솔 창(PowerShell)이 아니라 Claude 앱의 Code 화면이 그 폴더로 열린다.
CLAUDE_CODE_NEW_URL = "claude://code/new?folder={folder}"


def _edit_log(msg: str) -> None:
    """편집 모드가 왜 실패했는지 서버 콘솔에 남긴다.

    조용히 콘솔로 물러서면 사용자는 "앱이 없다"는 잘못된 안내만 보게 되고, 원인을 알 수 없다.
    실제로 그 상태를 진단하는 데 오래 걸렸으므로 이유를 반드시 출력한다.
    """
    print(f"[편집 모드] {msg}", flush=True)


def claude_app_installed() -> bool:
    """claude:// 딥링크가 등록돼 있는지 = Claude 데스크톱 앱이 깔려 있는지 확인한다.

    HKCU 와 HKCR 을 모두 본다. 설치 방식(Microsoft Store / 일반 설치)에 따라 등록되는
    위치가 달라질 수 있어, 한쪽만 보면 설치돼 있는데도 없다고 판단할 수 있다.
    """
    if os.name != "nt":
        return False
    try:
        import winreg
    except ImportError:
        return False

    candidates = (
        (winreg.HKEY_CURRENT_USER, r"Software\Classes\claude\shell\open\command"),
        (winreg.HKEY_CLASSES_ROOT, r"claude\shell\open\command"),
    )
    for hive, path in candidates:
        try:
            with winreg.OpenKey(hive, path):
                return True
        except OSError:
            continue
    return False


def launch_edit_app(folder: str) -> bool:
    """Claude 데스크톱 앱을 Code 모드로 열고 작업 폴더를 지정한다(편집 모드 기본 경로).

    ★ 레지스트리로 '설치됐는지' 먼저 묻지 않고, 곧바로 열어보고 판단한다.
      예전에는 HKCU/HKCR 에서 claude:// 등록을 확인한 뒤에야 실행했는데, 앱이 분명히 설치돼
      있고 같은 코드를 따로 돌리면 잘 되는데도 **서버 프로세스에서만** 그 키를 못 찾아
      "앱 미설치"로 오판하는 일이 있었다(로그로 확인). 확인 단계가 오히려 실패 지점이 된 셈이다.
      실제로 여는 데 성공하면 설치된 것이고, 실패하면 그때 물러서면 된다.

    실행 방법은 두 가지를 차례로 시도한다. os.startfile 이 막히면 `cmd /c start` 로 재시도한다.
    """
    url = CLAUDE_CODE_NEW_URL.format(folder=quote(str(folder), safe=""))

    try:
        os.startfile(url)          # noqa: S606 - Windows 전용 프로토콜 실행
        return True
    except Exception as exc:       # noqa: BLE001 - 어떤 실패든 다음 방법으로 넘어간다
        _edit_log(f"os.startfile 실패({type(exc).__name__}: {exc}) -> cmd start 로 재시도")

    try:
        creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        subprocess.Popen(["cmd", "/c", "start", "", url], creationflags=creationflags)
        return True
    except Exception as exc:       # noqa: BLE001
        _edit_log(f"cmd start 도 실패({type(exc).__name__}: {exc}) -> 콘솔 방식으로 물러섬")
        # 둘 다 실패했을 때만 레지스트리 상태를 함께 남긴다(원인 좁히기용 참고 정보).
        _edit_log(f"참고: claude:// 프로토콜 등록 여부 = {claude_app_installed()}")
        return False

def launch_edit_console(folder: str) -> bool:
    """Claude 앱이 없는 PC용 대비책 — 새 콘솔 창에서 그 폴더의 claude CLI를 연다.

    app.py의 편집 모드는 앱(launch_edit_app)을 먼저 시도하고 실패하면 이 함수로 물러선다.
    예전에 이 함수가 빠져 있어, 앱이 없는 PC에서는 편집 모드가 콘솔로 물러서지 못하고
    AttributeError로 500을 냈다(사용자에겐 그냥 '오류'로만 보였다).
    """
    exe = find_claude_executable()
    if not exe:
        _edit_log("[편집 모드] claude 실행 파일을 찾지 못했습니다.")
        return False
    creationflags = subprocess.CREATE_NEW_CONSOLE if os.name == "nt" else 0
    try:
        subprocess.Popen([exe], cwd=folder, creationflags=creationflags)
    except OSError as exc:
        _edit_log(f"[편집 모드] 콘솔 실행 실패: {exc}")
        return False
    return True
