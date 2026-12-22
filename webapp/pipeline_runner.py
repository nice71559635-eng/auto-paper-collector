"""파이프라인 오케스트레이션 — 웹 UI(app.py)가 이 모듈을 통해 9단계를 순서대로 실행한다.

기존 스크립트(collect_papers_generic.py 등)는 전혀 수정하지 않고 subprocess로 그대로 호출한다.
- 자동(auto) 단계: 표준출력을 실시간으로 읽어 웹 화면 로그에 스트리밍.
- 사람 개입(console) 단계(5): 실제 콘솔 창을 새로 띄워(Windows CREATE_NEW_CONSOLE) 그 창에서
  CAPTCHA·수동 다운로드를 처리하게 하고, 창이 끝날 때까지 기다린 뒤 자동으로 다음 단계로 넘어간다
  (실행_설명서_claude.md §4(A) 방식과 동일한 이유 — input()이 진짜 TTY에서만 동작하기 때문).
- AI 단계(7 번역): claude_bridge로 claude CLI를 헤드리스 호출해 번역요청_*.txt -> 번역결과_*.txt 생성.
"""
from __future__ import annotations

import json
import os
import queue
import re
import subprocess
import sys
import threading
import time
from pathlib import Path
from typing import Optional

import claude_bridge

BASE = Path(__file__).resolve().parent.parent  # website_version/ (webapp/의 상위 폴더)


def _child_env() -> dict:
    """자식 파이썬 프로세스가 stdout뿐 아니라 stderr(tqdm 진행률 표시줄 등)도 UTF-8로 쓰도록 강제.

    각 스크립트는 stdout만 sys.stdout.reconfigure("utf-8")로 재설정하고 stderr는 그대로 두는데,
    tqdm은 기본으로 stderr에 씀 — 그래서 콘솔 코드페이지에 따라 한글이 깨져 보이던 문제를 해결."""
    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "utf-8"
    # 파이프로 연결되면 파이썬이 출력을 버퍼링해서, 사람 개입 단계의 "Enter를 누르세요" 같은
    # 안내가 화면에 늦게 뜬다 → 버퍼링을 꺼서 실시간으로 보이게 한다.
    env["PYTHONUNBUFFERED"] = "1"
    return env

STAGES = [
    {"id": 1, "label": "1단계 · 메타데이터 수집", "label_en": "Stage 1 · Collect metadata",
     "kind": "auto", "script": "collect_papers_generic.py", "args": []},
    {"id": 2, "label": "2단계 · PDF 다운로드", "label_en": "Stage 2 · Download open-access PDFs",
     "kind": "auto", "script": "collect_pdfs_generic.py", "args": ["--use-browser"]},
    {"id": 3, "label": "3단계 · 랜딩페이지 보강", "label_en": "Stage 3 · Landing-page retry",
     "kind": "auto", "script": "collect_pdfs_landing_generic.py", "args": []},
    {"id": 4, "label": "4단계 · 병합 · 정리", "label_en": "Stage 4 · Merge & update",
     "kind": "auto", "script": "merge_and_update_generic.py", "args": []},
    {"id": 5, "label": "5단계 · 최종 다운로드 (사람 개입 · 새 창)",
     "label_en": "Stage 5 · Final browser download (human-in-the-loop)",
     "kind": "console", "script": "download_oa_pdf_generic.py", "args": []},
    {"id": 6, "label": "6단계 · 요약 생성", "label_en": "Stage 6 · Generate summaries",
     "kind": "auto", "script": "summarize_pdfs_generic.py", "args": ["--export-translation"]},
    {"id": 7, "label": "7단계 · 번역 (AI 자동)", "label_en": "Stage 7 · Translate (AI)",
     "kind": "ai", "script": None, "args": []},
    {"id": 8, "label": "8단계 · 번역 결과 병합", "label_en": "Stage 8 · Merge translations",
     "kind": "auto", "script": "merge_translation_generic.py", "args": []},
    {"id": 9, "label": "9단계 · 엑셀 서식 · 파일 정리", "label_en": "Stage 9 · Format Excel & tidy up",
     "kind": "auto", "script": "format_summary_excel.py", "args": []},
]

# 번역(AI) 단계의 id — 로그를 이 단계에 붙일 때 쓴다(번호를 코드 곳곳에 박지 않기 위함).
TRANSLATION_STAGE_ID = next(s["id"] for s in STAGES if s["kind"] == "ai")

TRANSLATE_PROMPT_TEMPLATE = """아래는 논문 요약 보강용 영문 발췌 목록입니다. 각 줄을 자연스러운 한국어 한 문장으로 번역하세요.
규칙:
1) 줄 수를 원문과 정확히 동일하게 유지하세요(빈 줄 추가/삭제 금지 — 줄 수가 다르면 이후 자동 병합이 실패합니다).
2) 각 줄 맨 앞의 [번호] 태그(예: [001])는 번역하지 말고 그대로 두세요.
3) 수치, 단위, 대문자 약어(FFT, MCSA, SVM, 5.5kW 등)는 번역하지 말고 원문 그대로 두세요.
4) 번역된 줄들만 출력하세요. 다른 설명·머리말·인사말은 절대 추가하지 마세요.

--- 원문 시작 ---
{content}
--- 원문 끝 ---
"""


_TAG_RE = re.compile(r"^\s*\[(\d+)\]\s*(.*)$")


def normalize_translation(request_text: str, translated_text: str) -> tuple[str, str]:
    """번역 결과를 '요청 1줄 = 결과 1줄'로 맞춰 준다.

    8단계 병합 스크립트는 줄 수가 정확히 같아야 받아들이는데, AI가 한 논문의 여러 문장을
    줄바꿈해 내놓는 경우가 있다(태그를 반복하며 3~4줄로 쪼갬). 그러면 줄 수가 어긋나
    번역이 통째로 버려진다. 그래서 [번호] 태그를 기준으로 다시 한 줄로 합친다.

    반환: (정리된 텍스트, 경고 메시지 또는 빈 문자열)
    """
    order: list[str] = []
    for line in request_text.splitlines():
        m = _TAG_RE.match(line)
        if m:
            order.append(m.group(1))
    if not order:                      # 태그 형식이 아니면 손대지 않는다
        return translated_text, ""

    buckets: dict[str, list[str]] = {n: [] for n in order}
    current: Optional[str] = None
    for line in translated_text.splitlines():
        m = _TAG_RE.match(line)
        if m:
            current = m.group(1)
            body = m.group(2).strip()
            if current in buckets:
                if body:
                    buckets[current].append(body)
            else:
                current = None         # 요청에 없던 번호는 버린다
        elif current and line.strip():
            buckets[current].append(line.strip())   # 태그 없는 줄 = 앞 논문의 이어진 문장

    missing = [n for n in order if not buckets[n]]
    fixed = "\n".join(f"[{n}] " + " ".join(buckets[n]) for n in order)
    warn = f"번역이 비어 있는 항목 {len(missing)}건: {', '.join(missing[:5])}" if missing else ""
    return fixed, warn


def update_pipeline_config(topic: str, target_count: int, keywords: list[str], user_email: str,
                            base_dir: str = "") -> None:
    """pipeline_config.py 상단의 '여기를 편집하세요' 구역을 사용자가 입력한 값으로 갱신한다."""
    cfg_path = BASE / "pipeline_config.py"
    text = cfg_path.read_text(encoding="utf-8")

    def kw_literal(kws: list[str]) -> str:
        if not kws:
            return "[]"
        items = ",\n".join(f'     "{k}"' for k in kws)
        return "[\n" + items + "\n]"

    # 주의: 치환 문자열을 그냥 넘기면 Windows 경로의 역슬래시(D:\papers의 \p 등)가 정규식
    # 이스케이프로 해석돼 오류가 난다. 함수형 치환을 쓰면 이스케이프 처리를 건너뛴다.
    def repl(value: str):
        return lambda _m: value

    text = re.sub(r'TOPIC\s*=\s*".*?"', repl(f'TOPIC = "{topic}"'), text, count=1)
    text = re.sub(r'TARGET_COUNT\s*=\s*\d+', repl(f'TARGET_COUNT = {int(target_count)}'), text, count=1)
    # 비탐욕 매칭이 KEYWORDS 블록 안 주석의 '([])' 같은 문자열에 먼저 걸리지 않도록,
    # 닫는 대괄호가 줄 맨 앞에 단독으로 오는 지점(원본 파일의 실제 형식)까지 매칭한다.
    text = re.sub(r'KEYWORDS\s*=\s*\[.*?\n\]', repl(f'KEYWORDS = {kw_literal(keywords)}'), text,
                   count=1, flags=re.S)
    text = re.sub(r'USER_EMAIL\s*=\s*".*?"', repl(f'USER_EMAIL = "{user_email}"'), text, count=1)
    # 저장 위치. 비우면 pipeline_config.py가 자기 폴더를 자동 사용(기존 동작 유지).
    # 경로 끝의 역슬래시는 r"..." 안에서 닫는 따옴표를 escape 해버리므로 제거한다.
    safe = (base_dir or "").replace('"', '').rstrip("\\")
    text = re.sub(r'BASE_DIR\s*=\s*r?".*?"', repl(f'BASE_DIR = r"{safe}"'), text, count=1)

    cfg_path.write_text(text, encoding="utf-8")


def read_pipeline_config() -> dict:
    """현재 pipeline_config.py에 저장된 값을 읽어 UI 초기값으로 돌려준다."""
    text = (BASE / "pipeline_config.py").read_text(encoding="utf-8")

    def find(pattern: str, default: str = "") -> str:
        m = re.search(pattern, text, flags=re.S)
        return m.group(1) if m else default

    keywords_block = find(r'KEYWORDS\s*=\s*\[(.*?)\n\]')
    keywords = re.findall(r'"([^"]+)"', keywords_block)
    return {
        "topic": find(r'TOPIC\s*=\s*"(.*?)"'),
        "target_count": find(r'TARGET_COUNT\s*=\s*(\d+)', "100"),
        "keywords": keywords,
        "email": find(r'USER_EMAIL\s*=\s*"(.*?)"'),
        "base_dir": find(r'BASE_DIR\s*=\s*r?"(.*?)"'),
    }


# ---------------------------------------------------------------- 실행 기록
# 계산기 앱의 '기록'처럼, 실행할 때 입력한 값을 시간순으로 남긴다.
# 프로그램 폴더에 두는 이유: 결과 저장 위치(BASE_DIR)를 바꿔도 기록은 이어지게 하려고.
HISTORY_FILE = BASE / "실행기록.json"
MAX_HISTORY = 20  # 이 개수를 넘으면 오래된 것부터 지운다


def read_history() -> list[dict]:
    if not HISTORY_FILE.exists():
        return []
    try:
        data = json.loads(HISTORY_FILE.read_text(encoding="utf-8"))
        return data if isinstance(data, list) else []
    except (json.JSONDecodeError, OSError):
        return []  # 파일이 깨져도 실행은 계속돼야 하므로 조용히 빈 목록


def _write_history(items: list[dict]) -> None:
    try:
        HISTORY_FILE.write_text(
            json.dumps(items[-MAX_HISTORY:], ensure_ascii=False, indent=2), encoding="utf-8")
    except OSError:
        pass  # 기록 실패가 수집 자체를 막아서는 안 된다


def append_history(entry: dict) -> None:
    items = read_history()
    items.append(entry)
    _write_history(items)


def update_last_history(**fields) -> None:
    """방금 추가한 기록에 결과(완료/중단)를 덧붙인다."""
    items = read_history()
    if items:
        items[-1].update(fields)
        _write_history(items)


def clear_history() -> None:
    _write_history([])


def output_base() -> Path:
    """결과물이 실제로 저장되는 폴더(BASE_DIR가 비었으면 프로그램 폴더)."""
    configured = read_pipeline_config().get("base_dir", "")
    return Path(configured) if configured else BASE


class RunManager:
    """단일 실행(개인용 로컬 앱이라 동시에 하나만 돈다고 가정) 상태 + SSE 구독자 관리."""

    def __init__(self) -> None:
        self.lock = threading.Lock()
        self.running = False
        self.history: list[dict] = []
        self.subscribers: list[queue.Queue] = []
        self.current_proc: Optional[subprocess.Popen] = None
        self.last_config: Optional[dict] = None
        self.failed_stage_id: Optional[int] = None
        self.current_stage_id: Optional[int] = None
        self.skip_requested_stage: Optional[int] = None
        # 사람 개입 단계를 예전처럼 새 콘솔 창으로 돌리고 싶을 때만 1로 설정(문제 대비용 탈출구).
        self.use_new_console = os.environ.get("USE_NEW_CONSOLE") == "1"

    def _emit(self, event: dict) -> None:
        with self.lock:
            self.history.append(event)
            for q in self.subscribers:
                q.put(event)

    def subscribe(self) -> queue.Queue:
        q: queue.Queue = queue.Queue()
        with self.lock:
            self.subscribers.append(q)
            for e in self.history:
                q.put(e)
        return q

    def unsubscribe(self, q: queue.Queue) -> None:
        with self.lock:
            if q in self.subscribers:
                self.subscribers.remove(q)

    def start(self, topic: str, target_count: int, keywords: list[str], user_email: str,
               base_dir: str = "", start_stage: int = 1) -> bool:
        """start_stage: 이 단계부터 실행(앞 단계는 건너뜀).

        서버를 껐다 켜거나 일부 단계를 수동으로 처리한 뒤 나머지만 이어서 돌릴 때 쓴다.
        (실패 직후 재개는 resume()이 담당 — 그쪽은 같은 세션에서만 유효)
        """
        with self.lock:
            if self.running:
                return False
            self.running = True
            self.history = []
            self.last_config = {
                "topic": topic, "target_count": target_count,
                "keywords": keywords, "email": user_email, "base_dir": base_dir,
            }
            self.failed_stage_id = None

        stage_label = next((s["label"] for s in STAGES if s["id"] == start_stage), f"{start_stage}단계")
        append_history({
            "시각": time.strftime("%Y-%m-%d %H:%M"),
            "주제": topic,
            "키워드": keywords,
            "목표편수": target_count,
            "이메일": user_email,
            "저장위치": base_dir or "(프로그램 폴더)",
            "시작단계": stage_label,
            "결과": "진행 중",
        })

        threading.Thread(
            target=self._run,
            args=(topic, target_count, keywords, user_email, base_dir, start_stage),
            daemon=True,
        ).start()
        return True

    def resume(self) -> tuple[bool, Optional[str]]:
        """직전 실행이 멈춘 단계부터(그 단계를 다시 시도하며) 이어서 실행한다."""
        with self.lock:
            if self.running:
                return False, "이미 다른 실행이 진행 중입니다."
            if not self.last_config or self.failed_stage_id is None:
                return False, "이어서 실행할 실패 기록이 없습니다."
            cfg = self.last_config
            start_stage_id = self.failed_stage_id
            self.running = True
        threading.Thread(
            target=self._run,
            args=(cfg["topic"], cfg["target_count"], cfg["keywords"], cfg["email"],
                  cfg.get("base_dir", ""), start_stage_id),
            daemon=True,
        ).start()
        return True, None

    def skip_current(self) -> bool:
        """5단계처럼 사람을 기다리는 프로세스를 강제 종료해 다음 단계로 넘어가게 한다.

        '사람이 일부러 건너뛴 것'을 기록해 둬야, 나중에 종료코드만 보고 실패로 오해하지 않는다.
        """
        with self.lock:
            proc = self.current_proc
            stage_id = self.current_stage_id
        if proc and proc.poll() is None:
            with self.lock:
                self.skip_requested_stage = stage_id
            proc.terminate()
            return True
        return False

    # ------------------------------------------------------------------
    def _run(self, topic: str, target_count: int, keywords: list[str], user_email: str,
              base_dir: str = "", start_stage_id: int = 1) -> None:
        try:
            update_pipeline_config(topic, target_count, keywords, user_email, base_dir)
            if start_stage_id <= 1:
                self._emit({"type": "log", "text": f"설정 반영 완료 — 주제={topic}, 목표={target_count}편"})
            else:
                self._emit({"type": "log",
                             "text": f"{start_stage_id}단계부터 이어서 실행합니다(그 이전 단계는 건너뜀)."})

            for stage in STAGES:
                if stage["id"] < start_stage_id:
                    # 건너뛴 단계가 '대기'로 남아 헷갈리지 않도록 표시해 준다.
                    self._emit({"type": "stage", "stage_id": stage["id"],
                                 "label": stage["label"], "status": "skipped"})
                    continue

                with self.lock:
                    self.current_stage_id = stage["id"]
                self._emit({"type": "stage", "stage_id": stage["id"], "label": stage["label"],
                             "status": "running"})
                start = time.time()

                if stage["kind"] == "auto":
                    ok = self._run_auto(stage)
                elif stage["kind"] == "console":
                    ok = self._run_console(stage)
                else:  # ai
                    ok = self._run_translation_stage()

                elapsed = time.time() - start
                status = "success" if ok else "error"
                self._emit({"type": "stage", "stage_id": stage["id"], "label": stage["label"],
                             "status": status, "elapsed": round(elapsed, 1)})
                if not ok:
                    with self.lock:
                        self.failed_stage_id = stage["id"]
                    update_last_history(결과=f"{stage['label']}에서 중단")
                    self._emit({"type": "done", "status": "error", "stage_id": stage["id"],
                                 "text": f"{stage['label']}에서 중단되었습니다."})
                    return

            with self.lock:
                self.failed_stage_id = None
            update_last_history(결과="완료")
            self._emit({"type": "done", "status": "success", "text": "전체 파이프라인 완료"})
        finally:
            with self.lock:
                self.running = False
                self.current_proc = None

    def _run_auto(self, stage: dict) -> bool:
        cmd = [sys.executable, str(BASE / stage["script"]), *stage["args"]]
        try:
            proc = subprocess.Popen(
                cmd, cwd=str(BASE), stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                text=True, encoding="utf-8", errors="replace", bufsize=1, env=_child_env(),
            )
        except OSError as exc:
            self._emit({"type": "log", "text": f"[오류] {stage['script']} 실행 실패: {exc}"})
            return False

        with self.lock:
            self.current_proc = proc
        assert proc.stdout is not None
        for line in proc.stdout:
            self._emit({"type": "log", "stage_id": stage["id"], "text": line.rstrip()})
        proc.wait()
        with self.lock:
            self.current_proc = None
        return proc.returncode == 0

    def _run_console(self, stage: dict) -> bool:
        """사람 개입 단계(5).

        기본은 웹 화면 안에서 처리한다 — 자식 프로세스의 stdin을 파이프로 열어두고, 화면의
        '보내기'/'계속(Enter)' 버튼이 그 파이프에 써 준다. 그래서 별도 콘솔 창이 필요 없다.
        (CAPTCHA를 푸는 크롬 창은 스크립트가 직접 띄우므로 그대로 뜬다.)
        USE_NEW_CONSOLE=1 이면 예전처럼 새 콘솔 창으로 실행한다(문제 시 대비용).
        """
        cmd = [sys.executable, str(BASE / stage["script"]), *stage["args"]]

        if self.use_new_console:
            self._emit({
                "type": "log", "stage_id": stage["id"],
                "text": ("새 콘솔 창에서 실행됩니다. CAPTCHA나 수동 다운로드가 뜨면 그 창에서 직접 "
                          "처리한 뒤 안내대로 Enter를 누르세요."),
            })
            creationflags = subprocess.CREATE_NEW_CONSOLE if sys.platform == "win32" else 0
            try:
                proc = subprocess.Popen(cmd, cwd=str(BASE), creationflags=creationflags, env=_child_env())
            except OSError as exc:
                self._emit({"type": "log", "text": f"[오류] {stage['script']} 실행 실패: {exc}"})
                return False
            with self.lock:
                self.current_proc = proc
            proc.wait()
            with self.lock:
                self.current_proc = None
            return True

        self._emit({
            "type": "log", "stage_id": stage["id"],
            "text": ("크롬 창이 뜨면 CAPTCHA·수동 다운로드를 직접 처리한 뒤, 이 화면 아래 입력칸의 "
                      "'계속(Enter)' 버튼을 누르세요. (건너뛰려면 's'를 입력해 보내거나 '건너뛰기' 버튼)"),
        })
        try:
            proc = subprocess.Popen(
                cmd, cwd=str(BASE), stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT, text=True, encoding="utf-8", errors="replace",
                bufsize=1, env=_child_env(),
            )
        except OSError as exc:
            self._emit({"type": "log", "text": f"[오류] {stage['script']} 실행 실패: {exc}"})
            return False

        with self.lock:
            self.current_proc = proc
        assert proc.stdout is not None
        for line in proc.stdout:
            self._emit({"type": "log", "stage_id": stage["id"], "text": line.rstrip()})
        proc.wait()
        with self.lock:
            self.current_proc = None
            skipped = self.skip_requested_stage == stage["id"]
            self.skip_requested_stage = None

        # 사람이 '건너뛰기'를 눌러 끝낸 것과, 스크립트가 스스로 죽은 것을 구분한다.
        # 예전에는 무조건 성공으로 처리해서, 사람 개입 단계가 즉사해도 화면엔 초록불이 켜지고
        # 기록에도 '완료'로 남았다(그 바람에 원인 파악이 늦어졌다).
        if skipped:
            self._emit({"type": "log", "stage_id": stage["id"],
                         "text": "사용자가 건너뛰어 다음 단계로 진행합니다."})
            return True
        if proc.returncode != 0:
            self._emit({"type": "log", "stage_id": stage["id"],
                         "text": (f"[실패] {stage['script']} 이(가) 오류로 종료했습니다"
                                   f"(종료코드 {proc.returncode}).\n"
                                   "  위 로그의 마지막 오류 메시지를 확인하세요. "
                                   "브라우저(크롬) 관련 오류라면 '진단_실행.bat'을 돌려보세요.")})
            return False
        return True

    def send_input(self, text: str) -> bool:
        """실행 중인 사람 개입 단계의 stdin에 한 줄을 써 준다(웹 화면의 '계속' 버튼용)."""
        with self.lock:
            proc = self.current_proc
        if not proc or proc.poll() is not None or not proc.stdin:
            return False
        try:
            proc.stdin.write(text + "\n")
            proc.stdin.flush()
        except (OSError, ValueError):
            return False
        self._emit({"type": "log", "text": f"[입력 전송] {text or '(Enter)'}"})
        return True

    def _run_translation_stage(self) -> bool:
        # 번역요청 파일은 6단계 스크립트가 '결과 저장 위치'(BASE_DIR) 아래에 만든다.
        # 프로그램 폴더에서 찾으면, 저장 위치를 따로 지정한 경우 파일을 못 찾고 조용히 건너뛴다
        # (실제로 이 때문에 번역이 통째로 빠진 적이 있음).
        work_dir = output_base() / "번역작업"
        if not work_dir.exists():
            self._emit({"type": "log",
                         "text": f"[건너뜀] 번역작업 폴더가 없습니다: {work_dir}\n"
                                  "  6단계(요약 생성)가 끝나야 번역요청 파일이 만들어집니다."})
            return True

        requests_files = sorted(work_dir.glob("번역요청_*.txt"))
        if not requests_files:
            self._emit({"type": "log",
                         "text": f"[건너뜀] 번역요청 파일이 없습니다: {work_dir}"})
            return True

        self._emit({"type": "log", "stage_id": TRANSLATION_STAGE_ID,
                     "text": f"번역 대상 {len(requests_files)}개 — 폴더: {work_dir}"})

        for req_path in requests_files:
            suffix = req_path.stem.split("번역요청_")[-1]
            result_path = work_dir / f"번역결과_{suffix}.txt"
            self._emit({"type": "log", "stage_id": TRANSLATION_STAGE_ID, "text": f"claude CLI로 번역 중: {req_path.name}"})
            content = req_path.read_text(encoding="utf-8")
            prompt = TRANSLATE_PROMPT_TEMPLATE.format(content=content)
            try:
                translated = claude_bridge.call_claude_headless(prompt, cwd=str(BASE))
            except claude_bridge.ClaudeCallError as exc:
                self._emit({"type": "log", "stage_id": TRANSLATION_STAGE_ID, "text": f"[오류] {exc}"})
                return False

            raw_lines = len(translated.splitlines())
            normalized, warn = normalize_translation(content, translated)
            fixed_lines = len(normalized.splitlines())
            if raw_lines != fixed_lines:
                self._emit({
                    "type": "log", "stage_id": TRANSLATION_STAGE_ID,
                    "text": (f"  줄 정리: {raw_lines}줄 -> {fixed_lines}줄 "
                              "(한 논문이 여러 줄로 나뉜 것을 합침)"),
                })
            if warn:
                self._emit({"type": "log", "stage_id": TRANSLATION_STAGE_ID, "text": f"  [경고] {req_path.name}: {warn}"})
            result_path.write_text(normalized + "\n", encoding="utf-8")
            self._emit({"type": "log", "stage_id": TRANSLATION_STAGE_ID, "text": f"저장 완료: {result_path.name}"})

        return True


manager = RunManager()
