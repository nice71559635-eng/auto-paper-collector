"""논문 수집 자동화 — 로컬 웹 대시보드.

개인 PC에서 `python app.py`로 실행하는 로컬 전용 서버(외부 공개 없음). 브라우저에서
주제·키워드·목표 편수를 입력하고 "실행"을 누르면 기존 파이프라인 스크립트들을 순서대로
돌리고, 진행 상황을 실시간 로그로 보여준다. 5단계(사람 개입)는 새 콘솔 창으로,
7단계(번역)는 claude CLI 헤드리스 호출로 자동 처리한다(pipeline_runner.py 참조).
"""
from __future__ import annotations

import json
import os
import re
import queue
import subprocess
import threading
import time
import webbrowser
from pathlib import Path
from urllib.parse import quote

import requests
from flask import Flask, Response, jsonify, render_template, request

import app_version
import claude_bridge
import pipeline_runner
from pipeline_runner import BASE, STAGES, manager

app = Flask(__name__)


FEEDBACK_FILE = BASE / "피드백.md"

# 문의 메일을 받을 주소와 고정 제목. 여기만 고치면 UI·메일 양쪽에 함께 반영된다.
FEEDBACK_TO = "2002donghyun@naver.com"
FEEDBACK_SUBJECT = "자동 논문 수집에 대한 문의 사항"


def build_feedback_mailto(category, message, stamp):
    """문의 내용을 담은 mailto: 주소를 만든다(사용자 PC의 메일 앱이 이걸로 열린다).

    메일을 서버에서 직접 보내지 않는 이유: 발송에는 메일 계정 비밀번호가 필요한데,
    배포되는 프로그램 안에 그걸 넣어두면 설치한 누구나 꺼내 쓸 수 있게 된다. 대신 각자
    본인 메일 앱으로 보내게 하면 자격증명이 필요 없고, 보낸 사람이 자연히 드러난다.
    """
    body = (
        f"[분류] {category}\n"
        f"[작성 시각] {stamp}\n\n"
        f"{message}\n\n"
        "---\n"
        "이 메일은 '자동 논문 수집' 프로그램의 문의 기능으로 작성되었습니다.\n"
    )
    # 한글·줄바꿈이 그대로 들어가면 메일 앱이 주소를 잘못 해석하므로 전부 퍼센트 인코딩한다.
    return (f"mailto:{FEEDBACK_TO}"
            f"?subject={quote(FEEDBACK_SUBJECT, safe='')}"
            f"&body={quote(body, safe='')}")


@app.route("/")
def index():
    return render_template("index.html", stages=STAGES)


@app.route("/tutorial")
def tutorial():
    return render_template("tutorial.html")


@app.route("/api/config")
def get_config():
    """현재 저장된 설정을 UI 초기값으로 돌려준다."""
    return jsonify(pipeline_runner.read_pipeline_config())


@app.route("/api/history", methods=["GET", "DELETE"])
def history():
    """실행할 때 입력한 값들의 기록(계산기 앱의 '기록'과 같은 역할)."""
    if request.method == "DELETE":
        pipeline_runner.clear_history()
        return jsonify({"ok": True})
    items = pipeline_runner.read_history()
    return jsonify({
        "items": list(reversed(items)),          # 최신이 위로
        "max": pipeline_runner.MAX_HISTORY,
        "path": str(pipeline_runner.HISTORY_FILE),
    })


@app.route("/api/pick-folder", methods=["POST"])
def pick_folder():
    """저장 위치 선택 — 로컬 전용 앱이므로 서버가 곧 내 PC라, 네이티브 폴더 선택창을 띄운다."""
    try:
        import tkinter as tk
        from tkinter import filedialog
    except ImportError:
        return jsonify({"error": "이 PC의 파이썬에 tkinter가 없어 폴더 선택창을 열 수 없습니다. "
                                  "경로를 직접 입력해 주세요."}), 500

    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    try:
        chosen = filedialog.askdirectory(title="결과를 저장할 폴더 선택")
    finally:
        root.destroy()
    return jsonify({"path": chosen or ""})


@app.route("/api/feedback", methods=["GET", "POST"])
def feedback():
    """문의·개선 요청을 이 PC의 '피드백.md'에 쌓아둔다(나중에 열어서 반영하기 위함)."""
    if request.method == "GET":
        text = FEEDBACK_FILE.read_text(encoding="utf-8") if FEEDBACK_FILE.exists() else ""
        return jsonify({"content": text, "path": str(FEEDBACK_FILE)})

    data = request.get_json(force=True) or {}
    category = (data.get("category") or "기타").strip()
    message = (data.get("message") or "").strip()
    if not message:
        return jsonify({"error": "내용을 입력해 주세요."}), 400

    stamp = time.strftime("%Y-%m-%d %H:%M")
    entry = f"\n## [{category}] {stamp}\n\n{message}\n"
    if not FEEDBACK_FILE.exists():
        FEEDBACK_FILE.write_text("# 문의 · 개선 요청 모음\n\n"
                                  "이 파일은 웹 대시보드의 '문의하기'로 남긴 내용이 쌓이는 곳입니다.\n",
                                  encoding="utf-8")
    # 메일 앱이 열리지 않는 PC도 있으므로, 로컬 저장을 먼저 끝내 내용이 유실되지 않게 한다.
    with FEEDBACK_FILE.open("a", encoding="utf-8") as f:
        f.write(entry)
    return jsonify({
        "ok": True,
        "path": str(FEEDBACK_FILE),
        "mailto": build_feedback_mailto(category, message, stamp),
        "to": FEEDBACK_TO,
    })


EDIT_MODE_PROMPT = """이 폴더는 '논문 수집 자동화' 프로그램입니다. 제가 쓰다 보니 고치고 싶은 게 생겼습니다.

먼저 아래 두 문서를 읽고 구조와 설계 의도를 파악해 주세요.
  - MD/CLAUDE.md              (프로젝트 전체 맥락, 지켜야 할 원칙)
  - MD/실행_설명서_claude.md   (9단계 파이프라인이 어떻게 도는지)

그다음 제 요청을 반영해 주세요. 작업할 때 지켜주세요:
  1. 고치기 전에 무엇을 왜 바꿀지 먼저 설명하고 확인받기
  2. 수집 결과물(논문 list/, *_total_pdf/)은 절대 건드리지 말기
  3. 다 고친 뒤에는 바뀐 내용을 '내_수정내역.md'에 날짜와 함께 한 줄로 남기기
     (이 파일은 프로그램을 업데이트해도 지워지지 않아, 나중에 다시 적용할 때 근거가 됩니다)

제 요청: (여기에 원하는 것을 적으세요)
"""


@app.route("/api/edit-mode", methods=["POST"])
def edit_mode():
    """이 프로그램 폴더에서 Claude Code를 열어, 사용자가 직접 고칠 수 있게 한다.

    Claude 데스크톱 앱(Code 화면)을 우선 연다 — 콘솔 창보다 쓰기 편하고, 이 기능을 쓰는
    사용자는 앱을 설치한 상태를 전제로 하기 때문이다. 앱이 없는 PC에서는 예전처럼
    CLI 콘솔로 물러선다(둘 다 안 되면 그때 안내).
    """
    if claude_bridge.launch_edit_app(str(BASE)):
        opened = "app"
    elif claude_bridge.launch_edit_console(str(BASE)):
        opened = "console"
    else:
        # 왜 실패했는지에 따라 안내가 달라야 한다. 실행 파일조차 없으면 '설치하세요'가 맞지만,
        # 설치돼 있는데 실행만 막힌 경우(claude:// 딥링크 미등록 등)에 같은 안내를 내면
        # 사용자는 이미 깔린 것을 또 깔러 간다. 앱이 있는 PC에서도 딥링크가 막히는 일이
        # 실제로 있었으므로 두 경우를 구분한다.
        if claude_bridge.find_claude_executable():
            return jsonify({
                "reason": "launch_failed",
                "error": (
                    "Claude Code는 이 PC에 설치돼 있는데 실행이 막혔습니다.\n\n"
                    "다시 설치하실 필요는 없습니다. 아래를 순서대로 해보세요:\n"
                    "  1) Claude 앱을 한 번 실행했다가 닫은 뒤 다시 시도\n"
                    "  2) 그래도 안 되면 직접 여세요 - 터미널(PowerShell)에서\n"
                    f'     cd "{BASE}"  실행 후  claude\n'
                    "  3) '시작 문장 복사'를 눌러 그 창에 붙여넣으면 동일하게 쓸 수 있습니다\n\n"
                    "자세한 원인은 프로그램 폴더의 '편집모드_로그.txt'에 남습니다."
                ),
            }), 500
        return jsonify({
            "reason": "not_installed",
            "error": ("이 PC에 Claude Code가 없습니다.\n\n"
                      "위 '0. Claude 연동'의 안내대로 Claude 데스크톱 앱을 설치한 뒤 "
                      "다시 시도해 주세요."),
        }), 400
    return jsonify({"ok": True, "opened": opened,
                    "folder": str(BASE), "prompt": EDIT_MODE_PROMPT})


@app.route("/api/version")
def version():
    """화면 하단에 표시할 프로그램 버전. (공개판은 외부 배포 사이트를 확인하지 않는다)"""
    return jsonify({"current": app_version.APP_VERSION})


@app.route("/api/claude-status")
def claude_status():
    """실제 API 요청 1회로 claude CLI 로그인 상태를 확인한다 — 버튼 클릭 시에만 호출할 것."""
    return jsonify(claude_bridge.check_login_status())


@app.route("/api/claude-connect", methods=["POST"])
def claude_connect():
    """'Claude 연동하기' 버튼 — CAPTCHA 단계와 같은 방식으로 새 콘솔 창에서 claude를 띄운다.
    실제 로그인 승인(브라우저 동의)은 사람이 그 창에서 직접 완료해야 한다."""
    ok = claude_bridge.launch_login_console()
    if not ok:
        return jsonify({"error": claude_bridge.NOT_INSTALLED_MSG}), 500
    return jsonify({"ok": True})


@app.route("/api/keyword-check", methods=["POST"])
def keyword_check():
    """키워드 확정 전, 각 키워드로 실제 검색되는 논문 수를 OpenAlex에서 미리 조회한다.
    (실행_설명서_claude.md §2-1과 동일한 목적 — 0편짜리 키워드를 실행 전에 걸러내기 위함)"""
    data = request.get_json(force=True) or {}
    keywords = [k.strip() for k in data.get("keywords", []) if k.strip()]
    email = (data.get("email") or "").strip() or "example@example.com"
    if not keywords:
        return jsonify({"error": "키워드를 1개 이상 입력하세요."}), 400

    results = []
    for kw in keywords:
        try:
            r = requests.get(
                "https://api.openalex.org/works",
                params={
                    "filter": f'title_and_abstract.search:"{kw}",language:en',
                    "per-page": 1,
                    "mailto": email,
                },
                timeout=15,
            )
            count = r.json().get("meta", {}).get("count", None)
        except Exception as exc:  # noqa: BLE001 - 조회 실패는 UI에 사유만 보여주면 됨
            count = None
            results.append({"keyword": kw, "count": None, "error": str(exc)})
            continue
        results.append({"keyword": kw, "count": count})
        time.sleep(0.1)  # OpenAlex에 과도한 연속 요청을 피하기 위한 최소 지연
    return jsonify({"results": results})


@app.route("/api/start", methods=["POST"])
def start_run():
    data = request.get_json(force=True) or {}
    topic = (data.get("topic") or "").strip()
    email = (data.get("email") or "").strip()
    keywords = [k.strip() for k in data.get("keywords", []) if k.strip()]
    try:
        target_count = int(data.get("target_count") or 0)
    except ValueError:
        target_count = 0

    if not topic or not email or target_count <= 0:
        return jsonify({"error": "주제 / 이메일 / 목표 편수(1 이상)를 모두 입력하세요."}), 400

    base_dir = (data.get("base_dir") or "").strip()
    if base_dir and not Path(base_dir).is_dir():
        return jsonify({"error": f"저장 위치 폴더를 찾을 수 없습니다: {base_dir}"}), 400

    try:
        start_stage = int(data.get("start_stage") or 1)
    except ValueError:
        start_stage = 1
    start_stage = min(max(start_stage, 1), len(STAGES))

    started = manager.start(topic, target_count, keywords, email, base_dir, start_stage)
    if not started:
        return jsonify({"error": "이미 다른 실행이 진행 중입니다."}), 409
    return jsonify({"ok": True})


@app.route("/api/send-input", methods=["POST"])
def send_input():
    """사람 개입 단계(5)에 '계속(Enter)' 또는 's' 같은 입력을 전달한다."""
    data = request.get_json(force=True) or {}
    ok = manager.send_input(data.get("text", ""))
    if not ok:
        return jsonify({"error": "지금은 입력을 받을 수 있는 단계가 아닙니다."}), 409
    return jsonify({"ok": True})


@app.route("/api/resume", methods=["POST"])
def resume_run():
    ok, err = manager.resume()
    if not ok:
        return jsonify({"error": err}), 409
    return jsonify({"ok": True})


@app.route("/api/skip-stage", methods=["POST"])
def skip_stage():
    ok = manager.skip_current()
    return jsonify({"ok": ok})


@app.route("/api/events")
def events():
    """실행 로그·단계 상태를 실시간으로 내려주는 Server-Sent Events 스트림."""

    def stream():
        q = manager.subscribe()
        try:
            while True:
                try:
                    event = q.get(timeout=15)
                    yield f"data: {json.dumps(event, ensure_ascii=False)}\n\n"
                except queue.Empty:
                    yield ": ping\n\n"  # 연결 유지용 하트비트
        finally:
            manager.unsubscribe(q)

    return Response(stream(), mimetype="text/event-stream")


@app.route("/api/status")
def status():
    return jsonify({"running": manager.running})


@app.route("/api/results")
def results():
    """지금까지 생성된 주제별 산출물(엑셀·PDF 폴더)을 나열한다."""
    out_base = pipeline_runner.output_base()
    xlsx_dir = out_base / "논문 list"
    items = []
    if xlsx_dir.exists():
        for xlsx in sorted(xlsx_dir.glob("*_논문_list.xlsx")):
            # '~$...'는 엑셀이 파일을 열어둘 때 만드는 임시 잠금 파일 — 결과 목록에서 제외
            if xlsx.name.startswith("~$"):
                continue
            topic = xlsx.stem.replace("_논문_list", "")
            pdf_dir = out_base / f"{topic}_total_pdf"
            pdf_count = len(list(pdf_dir.glob("*.pdf"))) if pdf_dir.exists() else 0
            items.append({
                "topic": topic,
                "xlsx_path": str(xlsx),
                "pdf_dir": str(pdf_dir) if pdf_dir.exists() else None,
                "pdf_count": pdf_count,
            })
    return jsonify({"items": items})


def open_dashboard(url: str) -> None:
    """대시보드를 브라우저로 연다. Chrome이 있으면 Chrome, 없으면 기본 브라우저.

    Chrome을 우선하는 이유: 5단계에서 CAPTCHA를 푸는 창도 Chrome이라 창이 한 종류로 통일되고,
    즐겨찾기·로그인 상태를 한곳에서 관리할 수 있어서. (Edge 등에서도 기능은 정상 동작한다)
    """
    candidates = [
        Path(os.environ.get("ProgramFiles", r"C:\Program Files")) /
        "Google/Chrome/Application/chrome.exe",
        Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")) /
        "Google/Chrome/Application/chrome.exe",
        Path(os.environ.get("LOCALAPPDATA", "")) / "Google/Chrome/Application/chrome.exe",
    ]
    for exe in candidates:
        try:
            if exe.is_file():
                subprocess.Popen([str(exe), url])
                return
        except OSError:
            pass
    webbrowser.open_new_tab(url)   # Chrome이 없으면 기본 브라우저


if __name__ == "__main__":
    print(f"기준 폴더(BASE): {BASE}")
    url = "http://127.0.0.1:5175"
    threading.Timer(1.0, lambda: open_dashboard(url)).start()
    app.run(host="127.0.0.1", port=5175, debug=False, threaded=True)
