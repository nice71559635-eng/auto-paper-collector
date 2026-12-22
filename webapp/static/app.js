const $ = (sel) => document.querySelector(sel);

const logEl = $("#log");
const btnStart = $("#btn-start");
const btnCheck = $("#btn-check");
const btnSkip = $("#btn-skip");
const btnResume = $("#btn-resume");

function getKeywords() {
  return $("#keywords").value.split("\n").map((s) => s.trim()).filter(Boolean);
}

function appendLog(text) {
  logEl.textContent += text + "\n";
  logEl.scrollTop = logEl.scrollHeight;
}

const consoleInput = $("#console-input");

function setStageStatus(stageId, status, elapsed) {
  const li = document.querySelector(`.stage[data-stage-id="${stageId}"]`);
  if (!li) return;
  li.classList.remove("pending", "running", "success", "error", "skipped");
  li.classList.add(status);
  if (elapsed !== undefined) {
    li.querySelector(".elapsed").textContent = `${elapsed}s`;
  }
  // 사람 개입(console) 단계가 진행 중일 때만 입력칸과 강제종료 버튼을 보여준다.
  // 단계 번호를 박지 않고 서버 STAGES 의 kind 로 판단한다(단계 구성이 바뀌어도 그대로 동작).
  const needsHuman = status === "running" && li.dataset.kind === "console";
  btnSkip.classList.toggle("hidden", !needsHuman);
  consoleInput.classList.toggle("hidden", !needsHuman);
}

async function sendStdin(text) {
  const res = await fetch("/api/send-input", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ text }),
  });
  const data = await res.json();
  if (data.error) alert(data.error);
}

$("#btn-send-enter").addEventListener("click", () => sendStdin(""));
$("#btn-send-text").addEventListener("click", () => {
  const box = $("#stdin-text");
  sendStdin(box.value);
  box.value = "";
});

$("#btn-pick-folder").addEventListener("click", async () => {
  const res = await fetch("/api/pick-folder", { method: "POST" });
  const data = await res.json();
  if (data.error) {
    alert(data.error);
    return;
  }
  if (data.path) $("#base_dir").value = data.path;
});

async function loadConfig() {
  const res = await fetch("/api/config");
  const cfg = await res.json();
  if (cfg.topic) $("#topic").value = cfg.topic;
  if (cfg.keywords && cfg.keywords.length) $("#keywords").value = cfg.keywords.join("\n");
  if (cfg.target_count) $("#target_count").value = cfg.target_count;
  if (cfg.email) $("#email").value = cfg.email;
  if (cfg.base_dir) $("#base_dir").value = cfg.base_dir;
}

// ---------------------------------------------------------------- 실행 기록
const historyPanel = $("#history-panel");

function esc(s) {
  return String(s ?? "").replace(/[&<>"]/g, (c) =>
    ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
}

function renderHistory(data) {
  lastHistory = data;
  const list = $("#history-list");
  $("#history-note").textContent = t("history_note", { max: data.max });
  if (!data.items.length) {
    list.innerHTML = `<p class="hint">${t("history_empty")}</p>`;
    return;
  }
  list.innerHTML = data.items.map((it, i) => {
    const kw = (it["키워드"] || []).join(", ");
    const res = it["결과"] || "";
    const cls = res === "완료" ? "ok" : (res === "진행 중" ? "unknown" : "fail");
    return `
      <div class="history-item">
        <div class="history-row">
          <span class="history-time">${esc(it["시각"])}</span>
          <span class="badge ${cls}">${esc(res)}</span>
          <button class="btn secondary small-btn" data-restore="${i}">${t("history_restore")}</button>
        </div>
        <div class="history-meta">
          <b>${esc(it["주제"])}</b> · ${t("history_target", { n: esc(it["목표편수"]) })} · ${esc(it["시작단계"] || "")}<br>
          ${t("history_keywords")}: ${esc(kw) || t("history_none")}<br>
          ${t("history_dir")}: ${esc(it["저장위치"])}
        </div>
      </div>`;
  }).join("");

  list.querySelectorAll("[data-restore]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const it = data.items[Number(btn.dataset.restore)];
      $("#topic").value = it["주제"] || "";
      $("#keywords").value = (it["키워드"] || []).join("\n");
      $("#target_count").value = it["목표편수"] || "";
      $("#email").value = it["이메일"] || "";
      $("#base_dir").value = it["저장위치"] === "(프로그램 폴더)" ? "" : (it["저장위치"] || "");
      historyPanel.classList.add("hidden");
      $("#topic").scrollIntoView({ behavior: "smooth", block: "center" });
    });
  });
}

$("#btn-history").addEventListener("click", async () => {
  if (!historyPanel.classList.contains("hidden")) {
    historyPanel.classList.add("hidden");
    return;
  }
  const res = await fetch("/api/history");
  renderHistory(await res.json());
  historyPanel.classList.remove("hidden");
});

$("#btn-history-clear").addEventListener("click", async () => {
  if (!confirm(t("history_confirm_clear"))) return;
  await fetch("/api/history", { method: "DELETE" });
  const res = await fetch("/api/history");
  renderHistory(await res.json());
});

$("#btn-feedback-send").addEventListener("click", async () => {
  const message = $("#fb-message").value.trim();
  if (!message) {
    alert(t("fb_need_message"));
    return;
  }
  const res = await fetch("/api/feedback", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ category: $("#fb-category").value, message }),
  });
  const data = await res.json();
  if (data.error) {
    alert(data.error);
    return;
  }
  $("#fb-message").value = "";

  // 내용은 이미 이 PC에 저장됐다. 이어서 메일 앱을 열어 담당자에게 보낼 수 있게 한다.
  // (메일 앱이 없는 PC에서는 아무 일도 일어나지 않지만, 저장은 이미 끝났으므로 유실되지 않는다.)
  if (data.mailto) {
    window.location.href = data.mailto;
    alert(t("fb_saved_mail", { to: data.to, path: data.path }));
  } else {
    alert(t("fb_saved", { path: data.path }));
  }
});

$("#btn-feedback-view").addEventListener("click", async () => {
  const view = $("#feedback-view");
  if (!view.classList.contains("hidden")) {
    view.classList.add("hidden");
    return;
  }
  const res = await fetch("/api/feedback");
  const data = await res.json();
  view.textContent = data.content || t("fb_view_empty");
  view.classList.remove("hidden");
});

btnCheck.addEventListener("click", async () => {
  const keywords = getKeywords();
  const topic = $("#topic").value.trim();
  const email = $("#email").value.trim();
  if (keywords.length === 0 && !topic) {
    alert(t("need_topic_or_kw"));
    return;
  }
  const list = keywords.length ? keywords : [topic];
  btnCheck.disabled = true;
  btnCheck.textContent = t("checking");
  try {
    const res = await fetch("/api/keyword-check", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ keywords: list, email }),
    });
    const data = await res.json();
    if (data.error) {
      alert(data.error);
      return;
    }
    lastKeywordResults = data.results;
    renderKeywordResults();
    $("#keyword-check-result").classList.remove("hidden");
  } finally {
    btnCheck.disabled = false;
    btnCheck.textContent = t("btn_check");
  }
});

btnStart.addEventListener("click", async () => {
  const payload = {
    topic: $("#topic").value.trim(),
    keywords: getKeywords(),
    target_count: $("#target_count").value,
    email: $("#email").value.trim(),
    base_dir: $("#base_dir").value.trim(),
    start_stage: $("#start_stage").value,
  };
  const res = await fetch("/api/start", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  const data = await res.json();
  if (data.error) {
    alert(data.error);
    return;
  }
  logEl.textContent = "";
  document.querySelectorAll(".stage").forEach((li) => {
    li.classList.remove("running", "success", "error");
    li.classList.add("pending");
  });
  btnStart.disabled = true;
  btnResume.classList.add("hidden");
});

btnSkip.addEventListener("click", async () => {
  const res = await fetch("/api/skip-stage", { method: "POST" });
  const data = await res.json();
  // 종료할 대상이 없으면 아무 반응이 없어 '먹통'처럼 보였다 → 이유를 알려준다.
  if (!data.ok) {
    alert(t("no_running_stage"));
    btnSkip.classList.add("hidden");
    consoleInput.classList.add("hidden");
  }
});

btnResume.addEventListener("click", async () => {
  const res = await fetch("/api/resume", { method: "POST" });
  const data = await res.json();
  if (data.error) {
    alert(data.error);
    return;
  }
  btnStart.disabled = true;
  btnResume.classList.add("hidden");
});

async function loadResults() {
  const res = await fetch("/api/results");
  const data = await res.json();
  const table = $("#results-table");
  const body = $("#results-body");
  if (!data.items.length) {
    table.classList.add("hidden");
    $("#results-empty").classList.remove("hidden");
    return;
  }
  $("#results-empty").classList.add("hidden");
  table.classList.remove("hidden");
  body.innerHTML = "";
  for (const item of data.items) {
    const tr = document.createElement("tr");
    tr.innerHTML = `<td>${esc(item.topic)}</td><td>${esc(item.xlsx_path)}</td><td>${t("papers_n", { n: item.pdf_count })}</td>`;
    body.appendChild(tr);
  }
}

const claudeBadge = $("#claude-badge");
const claudeDetail = $("#claude-detail");

async function checkClaudeStatus() {
  claudeBadge.textContent = t("checking");
  claudeBadge.className = "badge unknown";
  claudeDetail.textContent = "";
  const res = await fetch("/api/claude-status");
  const data = await res.json();
  claudeBadge.textContent = data.logged_in ? t("claude_badge_ok") : t("claude_badge_need");
  claudeBadge.className = `badge ${data.logged_in ? "ok" : "fail"}`;
  claudeDetail.textContent = data.detail || "";
}

$("#btn-claude-check").addEventListener("click", checkClaudeStatus);

$("#btn-claude-connect").addEventListener("click", async () => {
  const res = await fetch("/api/claude-connect", { method: "POST" });
  const data = await res.json();
  if (data.error) {
    alert(data.error);
    return;
  }
  claudeDetail.textContent = t("claude_connect_started");
});

function connectEvents() {
  const es = new EventSource("/api/events");
  es.onmessage = (evt) => {
    const data = JSON.parse(evt.data);
    if (data.type === "log") {
      appendLog(data.text);
    } else if (data.type === "stage") {
      setStageStatus(data.stage_id, data.status, data.elapsed);
    } else if (data.type === "done") {
      appendLog(`\n=== ${data.text} ===`);
      btnStart.disabled = false;
      btnSkip.classList.add("hidden");
      consoleInput.classList.add("hidden");
      btnResume.classList.toggle("hidden", data.status !== "error");
      loadResults();
    }
  };
}

// ── 편집 모드 ────────────────────────────────────────────────────────────
// 사용자가 이 프로그램을 자기 방식대로 고치고 싶을 때, 설치 폴더에서 Claude Code를 열어준다.
// 시작 문장(프롬프트)은 서버가 갖고 있어 화면과 항상 같은 내용을 쓴다.
let editPrompt = "";

async function openEditMode() {
  const res = await fetch("/api/edit-mode", { method: "POST" });
  const d = await res.json();
  if (d.error) {
    alert(d.error);
    return;
  }
  editPrompt = d.prompt || "";
  const box = $("#edit-prompt");
  box.textContent = editPrompt;
  box.classList.remove("hidden");
  const where = d.opened === "app" ? t("edit_opened_app") : t("edit_opened_console");
  alert(t("edit_opened_detail", { where, folder: d.folder }));
}

$("#btn-edit-open").addEventListener("click", openEditMode);

$("#btn-edit-copy").addEventListener("click", async () => {
  // 아직 프롬프트를 못 받았으면 서버에서 먼저 받아온다(창은 띄우지 않음).
  if (!editPrompt) {
    const res = await fetch("/api/edit-mode", { method: "POST" });
    const d = await res.json();
    if (d.error) { alert(d.error); return; }
    editPrompt = d.prompt || "";
    const box = $("#edit-prompt");
    box.textContent = editPrompt;
    box.classList.remove("hidden");
  }
  try {
    await navigator.clipboard.writeText(editPrompt);
    alert(t("edit_copied"));
  } catch {
    alert(t("edit_copy_failed"));
  }
});

// ── 버전 표시 ─────────────────────────────────────────────────────────────
let appVersion = "";

function renderVersion() {
  $("#version-line").textContent = appVersion ? t("version", { v: appVersion }) : "";
}

async function showVersion() {
  try {
    appVersion = (await (await fetch("/api/version")).json()).current || "";
  } catch {
    appVersion = "";
  }
  renderVersion();
}

// 키워드 편수 확인 결과표 (언어를 바꾸면 다시 그린다)
let lastKeywordResults = null;
function renderKeywordResults() {
  if (!lastKeywordResults) return;
  const body = $("#keyword-check-body");
  body.innerHTML = "";
  for (const row of lastKeywordResults) {
    const tr = document.createElement("tr");
    const count = row.count === null ? t("lookup_failed") : t("papers_n", { n: row.count });
    tr.innerHTML = `<td>${esc(row.keyword)}</td><td>${esc(count)}</td>`;
    body.appendChild(tr);
  }
}

// 언어를 바꾸면 스크립트가 만든 문구(버전·기록·결과표)도 다시 그린다.
let lastHistory = null;
document.addEventListener("langchange", () => {
  renderVersion();
  renderKeywordResults();
  if (lastHistory && !historyPanel.classList.contains("hidden")) renderHistory(lastHistory);
  loadResults();
});

connectEvents();
loadConfig();
loadResults();
showVersion();
