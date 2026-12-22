// 한/영 화면 전환.
//  - 정적 문구: HTML의 data-i18n(내용), data-i18n-ph(placeholder), data-i18n-title(툴팁) 키를 사전으로 바꾼다.
//    한국어 원문은 HTML에 그대로 적혀 있으므로, 처음 읽을 때 그 값을 'ko'로 기억해 둔다(사전에 중복으로 적지 않음).
//  - 단계 이름: data-label-ko / data-label-en 속성(서버의 STAGES 에서 채움).
//  - 튜토리얼처럼 긴 글: data-lang-block="ko|en" 블록 중 하나만 보여준다.
//  - 스크립트에서 만드는 문구(알림창 등): t("키", {변수}) 로 꺼내 쓴다.
// 서버가 돌려주는 오류 문구와 실행 로그는 한국어 그대로다(파이프라인 스크립트 출력).

const I18N = {
  en: {
    // 정적 문구 (HTML)
    title: "Auto Paper Collector",
    subtitle: "Enter a topic and keywords — the app collects scholarly papers, downloads open-access PDFs, and writes summaries and translations automatically.",
    nav_tutorial: "How to use (tutorial)",
    claude_h: "0. Connect Claude (for automatic translation, once per PC)",
    claude_badge_unknown: "Not checked",
    claude_check: "Check connection",
    claude_connect: "Connect Claude",
    claude_hint1: "Clicking <b>Connect</b> opens a small window and an <b>approval page in your browser</b>. Click <b>Approve</b> and you are done — the window closes by itself, or you can close it. Then click <b>Check connection</b> to see which account is connected.",
    claude_hint2: "Translation (Stage 7) calls Claude <b>headlessly, without a person</b>, so this connection is needed once, separately from signing in to the app. Once per PC is enough.",
    claude_hint3: "If this PC <strong>does not have Claude Code</strong>, install the Claude desktop app from <a href=\"https://claude.ai/download\" target=\"_blank\" rel=\"noopener\">claude.ai/download</a> first. Without it the run stops at Stage 7 (translation).",
    config_h: "1. Settings",
    topic_label: "Topic (a short label used in file and folder names)",
    topic_ph: "e.g. OPAMP",
    keywords_label: "Search keywords (one per line; if empty, the topic is used)",
    count_label: "Target number of papers",
    email_label: "Email (for polite use of scholarly APIs)",
    basedir_label: "Output folder (if empty, saved in the program folder)",
    basedir_ph: "e.g. D:\\papers or a OneDrive-synced folder",
    pick_folder: "Choose folder",
    basedir_hint: "If you use several PCs, choose a synced folder such as OneDrive or Google Drive to continue from any PC.",
    start_stage_label: "Start stage (usually Stage 1; if you finished some stages manually, pick the next one)",
    btn_check: "Check keyword counts",
    btn_start: "Run",
    btn_history: "History",
    btn_history_title: "See settings from previous runs",
    history_h: "Run history",
    history_clear: "Clear all",
    kw_col: "Keyword",
    kw_count_col: "Papers found",
    kw_hint: "For keywords with 0 or very few results, try a shorter, more common phrase.",
    progress_h: "2. Progress",
    console_hint: "This stage needs you. Handle the CAPTCHA or manual download in the Chrome window, then click 'Continue (Enter)' below. To skip a paper, send 's'.",
    stdin_ph: "Usually leave empty and click 'Continue (Enter)' (send s to skip)",
    send_enter: "Continue (Enter)",
    send_text: "Send input",
    btn_skip: "Force-stop this stage",
    btn_resume: "Resume from failed stage",
    results_h: "3. Results",
    results_empty: "No finished results yet.",
    col_topic: "Topic",
    col_excel: "Excel",
    feedback_h: "4. Questions · Feature requests",
    feedback_hint: "Leave anything inconvenient or any feature you would like. Clicking <b>Submit</b> saves it to <code>피드백.md</code> on this PC and then opens your mail app with the subject and body filled in — just click <b>Send</b> to reach the developer.",
    fb_category: "Category",
    fb_bug: "Bug · Error",
    fb_feature: "Feature request",
    fb_usage: "Usage question",
    fb_etc: "Other",
    fb_message: "Message",
    fb_ph: "e.g. A button that opens the result folder would be nice",
    fb_send: "Submit",
    fb_view: "View what I've submitted",
    edit_h: "5. Edit mode — customize it your way",
    edit_hint: "If you want something to work differently, you can ask <b>Claude Code in plain words</b> instead of editing code yourself. The button below opens <b>the Code screen of the Claude app</b> in this program's folder. Paste the starter prompt there and describe what you want. <span class=\"muted\">(If the app screen cannot be opened, a console window opens instead — same features.)</span>",
    edit_open: "Open edit mode",
    edit_copy: "Copy starter prompt",
    edit_notice: "Note: changes made here are <b>overwritten by the next update</b>. That is why the starter prompt asks Claude to record changes in <code>내_수정내역.md</code>. This file survives updates, so show it to Claude Code after an update to reapply the same changes.",
    tut_title: "How to use (tutorial)",
    tut_sub: "If this is your first time, follow these steps in order.",
    tut_back: "← Back to dashboard",

    // 스크립트 문구
    history_note: "Keeps the latest {max} runs",
    history_empty: "No history yet.",
    history_restore: "Load these settings",
    history_target: "target {n}",
    history_keywords: "Keywords",
    history_none: "(none)",
    history_dir: "Output folder",
    history_confirm_clear: "Delete all run history?\n(Collected papers and PDFs are not deleted.)",
    fb_need_message: "Please enter a message.",
    fb_saved_mail: "Saved.\n\nWhen your mail app opens, click 'Send' to deliver it to {to}.\n(Even if the mail app does not open, the message is saved in this file:)\n\n{path}",
    fb_saved: "Saved. Location:\n{path}",
    fb_view_empty: "(Nothing submitted yet)",
    need_topic_or_kw: "Enter a topic or keywords first.",
    checking: "Checking...",
    lookup_failed: "Lookup failed",
    papers_n: "{n}",
    no_running_stage: "No stage is running right now.\n\nThe progress shown is an earlier run being replayed.\nTo continue, choose a 'Start stage' and click 'Run'.",
    claude_badge_ok: "Connected",
    claude_badge_need: "Not connected",
    claude_connect_started: "Sign in from the new window, then click 'Check connection'.",
    edit_opened_app: "The Code screen of the Claude app has opened.",
    edit_opened_console: "A Claude Code console window has opened.\n(The app screen could not be opened, so a console was used — same features.)",
    edit_opened_detail: "{where}\n\nWorking folder: {folder}\n\nUse 'Copy starter prompt', paste it,\nand write what you want after \"제 요청:\" at the bottom.",
    edit_copied: "Starter prompt copied. Paste it into the Claude Code window.",
    edit_copy_failed: "Copy failed. Please select the text shown on screen and copy it manually.",
    version: "v{v}",
  },
  ko: {
    history_note: "최근 {max}건까지 보관됩니다",
    history_empty: "아직 기록이 없습니다.",
    history_restore: "이 설정 불러오기",
    history_target: "목표 {n}편",
    history_keywords: "키워드",
    history_none: "(없음)",
    history_dir: "저장위치",
    history_confirm_clear: "실행 기록을 전부 지울까요?\n(수집한 논문·PDF는 지워지지 않습니다)",
    fb_need_message: "내용을 입력해 주세요.",
    fb_saved_mail: "남겼습니다.\n\n메일 앱이 열리면 '보내기'를 눌러 {to} 로 전달해 주세요.\n(메일 앱이 열리지 않아도 내용은 아래 파일에 저장돼 있습니다)\n\n{path}",
    fb_saved: "남겼습니다. 저장 위치:\n{path}",
    fb_view_empty: "(아직 남긴 내용이 없습니다)",
    need_topic_or_kw: "주제 또는 키워드를 먼저 입력하세요.",
    checking: "확인 중...",
    lookup_failed: "조회 실패",
    papers_n: "{n}편",
    no_running_stage: "지금 실행 중인 단계가 없습니다.\n\n화면에 남아 있는 진행 상황은 이전 기록이 다시 표시된 것입니다.\n이어서 하시려면 '시작 단계'를 골라 '실행'을 누르세요.",
    claude_badge_ok: "연동됨",
    claude_badge_need: "연동 필요",
    claude_connect_started: "새 창에서 로그인을 진행한 뒤 '연동 상태 확인'을 눌러주세요.",
    edit_opened_app: "Claude 앱의 Code 화면이 열렸습니다.",
    edit_opened_console: "Claude Code 콘솔 창이 열렸습니다.\n(앱 화면을 여는 데 실패해 콘솔로 열었습니다 — 기능은 같습니다)",
    edit_opened_detail: "{where}\n\n작업 폴더: {folder}\n\n'시작 문장 복사'로 문장을 복사해 붙여넣고,\n맨 아래 \"제 요청:\" 뒤에 원하는 것을 적으세요.",
    edit_copied: "시작 문장을 복사했습니다. Claude Code 창에 붙여넣으세요.",
    edit_copy_failed: "복사에 실패했습니다. 화면에 표시된 문장을 직접 선택해 복사해 주세요.",
    version: "버전 {v}",
  },
};

const LANG_KEY = "apc_lang";

function detectLang() {
  const saved = localStorage.getItem(LANG_KEY);
  if (saved === "ko" || saved === "en") return saved;
  return (navigator.language || "").toLowerCase().startsWith("ko") ? "ko" : "en";
}

let currentLang = detectLang();

// HTML에 적힌 한국어 원문을 처음 한 번 'ko' 사전으로 기억한다.
function captureKorean() {
  const ko = I18N.ko;
  document.querySelectorAll("[data-i18n]").forEach((el) => {
    const k = el.dataset.i18n;
    if (!(k in ko)) ko[k] = el.innerHTML;
  });
  document.querySelectorAll("[data-i18n-ph]").forEach((el) => {
    const k = el.dataset.i18nPh;
    if (!(k in ko)) ko[k] = el.getAttribute("placeholder") || "";
  });
  document.querySelectorAll("[data-i18n-title]").forEach((el) => {
    const k = el.dataset.i18nTitle;
    if (!(k in ko)) ko[k] = el.getAttribute("title") || "";
  });
}

function t(key, vars = {}) {
  const dict = I18N[currentLang] || I18N.ko;
  let s = key in dict ? dict[key] : (I18N.ko[key] ?? key);
  for (const [k, v] of Object.entries(vars)) s = s.split(`{${k}}`).join(String(v));
  return s;
}

function applyLang(lang) {
  currentLang = lang === "en" ? "en" : "ko";
  localStorage.setItem(LANG_KEY, currentLang);
  document.documentElement.lang = currentLang;

  document.querySelectorAll("[data-i18n]").forEach((el) => { el.innerHTML = t(el.dataset.i18n); });
  document.querySelectorAll("[data-i18n-ph]").forEach((el) => { el.setAttribute("placeholder", t(el.dataset.i18nPh)); });
  document.querySelectorAll("[data-i18n-title]").forEach((el) => { el.setAttribute("title", t(el.dataset.i18nTitle)); });
  document.querySelectorAll("[data-label-ko]").forEach((el) => {
    el.textContent = currentLang === "en" ? el.dataset.labelEn : el.dataset.labelKo;
  });
  document.querySelectorAll("[data-lang-block]").forEach((el) => {
    el.classList.toggle("hidden", el.dataset.langBlock !== currentLang);
  });
  document.querySelectorAll(".lang-btn").forEach((b) => {
    b.classList.toggle("active", b.dataset.lang === currentLang);
  });
  document.dispatchEvent(new CustomEvent("langchange", { detail: currentLang }));
}

captureKorean();
document.querySelectorAll(".lang-btn").forEach((b) => {
  b.addEventListener("click", () => applyLang(b.dataset.lang));
});
applyLang(currentLang);
