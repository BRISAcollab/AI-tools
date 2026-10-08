// ── Runs & Queue — server-side runs that survive closing the page ────────────
//
// Every TIAB run (sent now or queued) is persisted on the server. This panel
// lists this workspace's runs, polls their progress, and offers downloads,
// cancel / resume / rename / delete and a metadata.xlsx export for the Report.

const runsState = { jobs: [], selected: new Set(), timer: null, busy: false };

const ACTIVE_STATUSES = new Set(["running", "queued"]);
const STATUS_LABELS = {
  queued: "Queued", running: "Running", done: "Done", cancelled: "Stopped",
  error: "Error", awaiting_key: "Needs API key",
};
const STATUS_BADGE = {
  queued: "info", running: "info", done: "ok", cancelled: "warn", error: "bad", awaiting_key: "warn",
};
const PROVIDER_KEY_FIELD = { openai: "apiKey", anthropic: "apiKeyClaude", google: "apiKeyGoogle" };
const PROVIDER_LABEL = { openai: "OpenAI", anthropic: "Anthropic", google: "Google" };

function runsHeaders(extra = {}) {
  return { "X-Owner": getWorkspaceCode(), ...extra };
}

function fmtDuration(sec) {
  if (sec == null) return "—";
  const s = Math.round(sec), h = Math.floor(s / 3600), m = Math.floor((s % 3600) / 60), r = s % 60;
  return h ? `${h}h ${String(m).padStart(2, "0")}m` : m ? `${m}m ${String(r).padStart(2, "0")}s` : `${r}s`;
}
function fmtInt(n) { return (n || 0).toLocaleString(); }
function fmtTokens(n) {
  n = n || 0;
  if (n >= 1e6) return `${(n / 1e6).toFixed(2)}M`;
  if (n >= 1e4) return `${(n / 1e3).toFixed(1)}k`;
  return n.toLocaleString();
}
function fmtCost(c) {
  if (c == null) return "—";
  return c < 0.01 ? `$${c.toFixed(4)}` : `$${c.toFixed(2)}`;
}
function fmtClock(t) { return t ? new Date(t * 1000).toLocaleString() : "—"; }

function el(tag, attrs = {}, ...children) {
  const node = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (v == null || v === false) continue;
    if (k === "class") node.className = v;
    else if (k.startsWith("on")) node.addEventListener(k.slice(2), v);
    else node.setAttribute(k, v === true ? "" : v);
  }
  for (const c of children.flat()) {
    if (c == null || c === false) continue;
    node.appendChild(typeof c === "string" ? document.createTextNode(c) : c);
  }
  return node;
}

function showQueueNotice(msg, isError = false) {
  const n = document.getElementById("queueNotice");
  if (!n) return;
  n.textContent = msg;
  n.classList.toggle("is-error", isError);
  n.classList.remove("hidden");
  clearTimeout(showQueueNotice._t);
  showQueueNotice._t = setTimeout(() => n.classList.add("hidden"), 6000);
}

async function runsApi(method, url, body) {
  const resp = await fetch(url, {
    method,
    headers: runsHeaders(body ? { "Content-Type": "application/json" } : {}),
    body: body ? JSON.stringify(body) : undefined,
  });
  if (!resp.ok) {
    let detail = "";
    try { detail = (await resp.json()).detail || ""; } catch {}
    throw new Error(detail || `Request failed (${resp.status})`);
  }
  return resp;
}

// ── Fetch & poll ──────────────────────────────────────────────────────────────

async function refreshRuns() {
  if (runsState.busy) return;
  runsState.busy = true;
  try {
    const resp = await fetch("/api/jobs", { headers: runsHeaders() });
    if (resp.ok) {
      runsState.jobs = (await resp.json()).jobs || [];
      const ids = new Set(runsState.jobs.map(j => j.id));
      runsState.selected.forEach(id => { if (!ids.has(id)) runsState.selected.delete(id); });
      if (await autoResumeAwaiting()) {
        runsState.jobs = (await (await fetch("/api/jobs", { headers: runsHeaders() })).json()).jobs || [];
      }
      renderRuns();
    }
  } catch {}
  finally { runsState.busy = false; scheduleRunsPoll(); }
}

function scheduleRunsPoll() {
  clearTimeout(runsState.timer);
  if (document.hidden) return;   // resumes on visibilitychange
  const active = runsState.jobs.some(j => ACTIVE_STATUSES.has(j.status) || j.stopping);
  runsState.timer = setTimeout(refreshRuns, active ? 3000 : 20000);
}

// ── Render ────────────────────────────────────────────────────────────────────

function renderRuns() {
  const table = document.getElementById("runsTable");
  const tbody = table?.querySelector("tbody");
  const empty = document.getElementById("runsEmpty");
  if (!tbody) return;
  const jobs = runsState.jobs;
  empty.classList.toggle("hidden", jobs.length > 0);
  table.classList.toggle("hidden", jobs.length === 0);
  tbody.replaceChildren(...jobs.map(renderRunRow));

  const selAll = document.getElementById("runsSelectAll");
  if (selAll) {
    selAll.checked = jobs.length > 0 && jobs.every(j => runsState.selected.has(j.id));
    selAll.indeterminate = runsState.selected.size > 0 && !selAll.checked;
  }
  const btnExport = document.getElementById("btnExportMetadata");
  if (btnExport) {
    btnExport.disabled = runsState.selected.size === 0;
    btnExport.textContent = runsState.selected.size
      ? `Export metadata.xlsx (${runsState.selected.size})` : "Export metadata.xlsx";
  }
  renderAwaitingBanner();
}

function renderRunRow(j) {
  const pct = j.total ? Math.floor((j.processed / j.total) * 100) : 0;
  const params = Object.entries(j.params || {}).map(([k, v]) =>
    k === "reasoning_effort" ? `effort ${v}` : k === "temperature" ? `temp ${v}` : `${k} ${v}`).join(" · ");
  const u = j.usage || {};
  const t = j.timing || {};

  let statusText = STATUS_LABELS[j.status] || j.status;
  if (j.status === "queued" && j.queue_position) statusText = `Queued #${j.queue_position}`;
  if (j.stopping) statusText = "Stopping…";

  const timeTitle = [
    `First article sent: ${fmtClock(t.first_request_at)}`,
    `Last article finished: ${fmtClock(t.last_result_at)}`,
    `First → last: ${fmtDuration(t.wall_seconds)}`,
    `Active time (excluding pauses/restarts): ${fmtDuration(t.active_seconds)}`,
    j.processed && t.active_seconds ? `Throughput: ${(j.processed / (t.active_seconds / 60)).toFixed(0)} articles/min (articles run in parallel)` : "",
  ].filter(Boolean).join("\n");
  const tokTitle = [
    `Input: ${fmtInt(u.input_tokens)} (cached: ${fmtInt(u.cached_input_tokens)})`,
    `Output: ${fmtInt(u.output_tokens)} (reasoning: ${fmtInt(u.reasoning_tokens)})`,
    `API calls (incl. retries): ${fmtInt(u.api_calls)}`,
    j.model_versions?.length ? `Model version: ${j.model_versions.join(", ")}` : "",
  ].filter(Boolean).join("\n");
  const cost = j.cost || {};
  const costTitle = cost.cost_total == null
    ? "No price on file for this model"
    : `Input: ${fmtCost(cost.cost_input)} · Output: ${fmtCost(cost.cost_output)}\nEstimate from standard API prices`;

  const downloadable = j.processed > 0;
  const partial = j.status !== "done";
  const dlBase = `/api/result/${j.id}${partial ? "?partial=1&" : "?"}`;
  const fileBase = (j.name || "screening_result").replace(/[/\\?%*:|"<>]/g, "_");

  const actions = el("div", { class: "run-actions" },
    downloadable && el("a", { class: "btn btn-ghost btn-sm", href: `${dlBase}format=xlsx`, download: `${fileBase}.xlsx`,
      title: partial ? "Download what is finished so far" : "Download results" }, partial ? "XLSX (partial)" : "XLSX"),
    downloadable && el("a", { class: "btn btn-ghost btn-sm", href: `${dlBase}format=csv`, download: `${fileBase}.csv` },
      partial ? "CSV (partial)" : "CSV"),
    ACTIVE_STATUSES.has(j.status) && el("button", { class: "btn btn-ghost btn-sm", type: "button",
      onclick: () => cancelRun(j) }, j.status === "queued" ? "Remove from queue" : "Stop"),
    ["cancelled", "error", "awaiting_key"].includes(j.status) && !j.stopping && j.processed < j.total &&
      el("button", { class: "btn btn-secondary btn-sm", type: "button", onclick: () => resumeRun(j),
        title: "Continue from the first unfinished article" }, "Resume"),
    el("button", { class: "btn btn-ghost btn-sm", type: "button", onclick: () => renameRun(j), title: "Rename" }, "Rename"),
    !ACTIVE_STATUSES.has(j.status) && el("button", { class: "btn btn-ghost btn-sm run-delete", type: "button",
      onclick: () => deleteRun(j), title: "Delete this run and its results from the server" }, "Delete"),
  );

  return el("tr", { class: `run-row status-${j.status}` },
    el("td", {}, el("input", { type: "checkbox", checked: runsState.selected.has(j.id), title: "Include in metadata export",
      onchange: e => { e.target.checked ? runsState.selected.add(j.id) : runsState.selected.delete(j.id); renderRuns(); } })),
    el("td", { class: "run-name" },
      el("div", { class: "run-title", title: j.name }, j.name || "(unnamed)"),
      el("div", { class: "run-sub" }, `${fmtClock(j.created_at)}${j.filename ? " · " + j.filename : ""}`),
      j.error && el("div", { class: "run-error" }, j.error)),
    el("td", {}, el("div", {}, j.model || ""), params && el("div", { class: "run-sub" }, params)),
    el("td", {}, el("span", { class: `badge ${STATUS_BADGE[j.status] || ""}` }, statusText)),
    el("td", { class: "run-progress" },
      el("div", { class: "mini-track" }, el("div", { class: "mini-bar", style: `width:${pct}%` })),
      el("div", { class: "run-sub" }, `${fmtInt(j.processed)} / ${fmtInt(j.total)} (${pct}%)`)),
    el("td", { title: timeTitle }, fmtDuration(t.active_seconds)),
    el("td", { title: tokTitle }, `${fmtTokens(u.input_tokens)} / ${fmtTokens(u.output_tokens)}`),
    el("td", { title: costTitle }, fmtCost(cost.cost_total)),
    el("td", {}, actions),
  );
}

// Runs paused by a server restart resume on their own as soon as this page is
// open and the provider's key is in this browser — the key is sent once, just
// as when screening, and is still never stored on the server.
const autoResumeTried = new Set();

async function autoResumeAwaiting() {
  const providers = [...new Set(runsState.jobs.filter(j => j.status === "awaiting_key").map(j => j.provider))];
  let resumed = 0;
  for (const p of providers) {
    if (autoResumeTried.has(p) || !keyFor(p)) continue;
    autoResumeTried.add(p);   // once per page load; a bad key falls back to the manual button
    try {
      const r = await (await runsApi("POST", "/api/jobs/resume-awaiting", { provider: p, api_key: keyFor(p) })).json();
      resumed += r.resumed || 0;
    } catch {}
  }
  if (resumed) {
    showQueueNotice(`${resumed} run(s) paused by a server restart resumed automatically with the API key saved in this browser.`);
    return true;
  }
  return false;
}

function renderAwaitingBanner() {
  const box = document.getElementById("runsAwaiting");
  if (!box) return;
  const waiting = runsState.jobs.filter(j => j.status === "awaiting_key");
  if (!waiting.length) { box.classList.add("hidden"); box.replaceChildren(); return; }
  const providers = [...new Set(waiting.map(j => j.provider))];
  box.replaceChildren(
    el("p", {}, `${waiting.length} run(s) paused because the server restarted. API keys are never stored on the server, so enter your key in Configuration and resume — they continue from where they stopped.`),
    el("div", { class: "runs-awaiting-actions" },
      ...providers.map(p => el("button", { class: "btn btn-primary btn-sm", type: "button",
        onclick: () => resumeAwaiting(p) }, `Resume all ${PROVIDER_LABEL[p] || p} runs`))),
  );
  box.classList.remove("hidden");
}

// ── Actions ───────────────────────────────────────────────────────────────────

function keyFor(provider) {
  return (document.getElementById(PROVIDER_KEY_FIELD[provider] || "apiKey")?.value || "").trim();
}

async function cancelRun(j) {
  const msg = j.status === "queued"
    ? `Remove "${j.name}" from the queue?`
    : `Stop "${j.name}"? Finished articles are kept and you can resume later.`;
  if (!confirm(msg)) return;
  try { await runsApi("POST", `/api/cancel/${j.id}`); }
  catch (e) { showQueueNotice(e.message, true); }
  refreshRuns();
}

async function resumeRun(j) {
  const key = keyFor(j.provider);
  try {
    await runsApi("POST", `/api/jobs/${j.id}/resume`, { api_key: key || null });
    showQueueNotice(`"${j.name}" queued to resume.`);
  } catch (e) {
    const hint = /API key/i.test(e.message)
      ? ` Enter your ${PROVIDER_LABEL[j.provider] || j.provider} API key in Configuration first.` : "";
    showQueueNotice(e.message + hint, true);
  }
  refreshRuns();
}

async function resumeAwaiting(provider) {
  const key = keyFor(provider);
  if (!key) {
    showQueueNotice(`Enter your ${PROVIDER_LABEL[provider] || provider} API key in Configuration (Step 1), then click Resume again.`, true);
    document.getElementById("configCard")?.scrollIntoView({ behavior: "smooth" });
    return;
  }
  try {
    const r = await (await runsApi("POST", "/api/jobs/resume-awaiting", { provider, api_key: key })).json();
    showQueueNotice(`${r.resumed} run(s) resumed.`);
  } catch (e) { showQueueNotice(e.message, true); }
  refreshRuns();
}

async function renameRun(j) {
  const name = prompt("Run name (used for the download filenames):", j.name || "");
  if (name == null || !name.trim() || name.trim() === j.name) return;
  try { await runsApi("PATCH", `/api/jobs/${j.id}`, { name: name.trim() }); }
  catch (e) { showQueueNotice(e.message, true); }
  refreshRuns();
}

async function deleteRun(j) {
  if (!confirm(`Delete "${j.name}" and its results from the server? This cannot be undone.`)) return;
  try { await runsApi("DELETE", `/api/jobs/${j.id}`); runsState.selected.delete(j.id); }
  catch (e) { showQueueNotice(e.message, true); }
  refreshRuns();
}

async function exportMetadata() {
  const ids = runsState.jobs.filter(j => runsState.selected.has(j.id)).map(j => j.id);
  if (!ids.length) return;
  try {
    const resp = await runsApi("POST", "/api/jobs/metadata", { ids });
    const url = URL.createObjectURL(await resp.blob());
    const a = el("a", { href: url, download: "metadata.xlsx" });
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  } catch (e) { showQueueNotice(e.message, true); }
}

async function addToQueue() {
  const btn = document.getElementById("btnQueue");
  try {
    clearError();
    const payload = buildPayload();
    const project = (payload.name || (state.filename || "").replace(/\.[^.]+$/, "")).trim();
    Object.assign(payload, {
      queue: true,
      auto_name: !!document.getElementById("autoNameRuns")?.checked && !!project,
      project,
      run_date: localDateYYYYMMDD(),
    });
    delete payload.sample_preview;
    btn.disabled = true;
    const resp = await fetch("/api/start", {
      method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(payload),
    });
    if (!resp.ok) {
      const txt = await resp.text().catch(() => "");
      throw new Error(`Could not add to queue (${resp.status}). ${txt}`);
    }
    const data = await resp.json();
    showQueueNotice(`Added to queue: "${data.name}". You can change the model or settings and add another run.`);
    await refreshRuns();
    document.getElementById("runsCard")?.scrollIntoView({ behavior: "smooth", block: "nearest" });
  } catch (e) { showError(e.message || String(e)); }
  finally { btn.disabled = !state.rows.length; }
}

// ── Workspace code ────────────────────────────────────────────────────────────

function initWorkspaceBox() {
  const codeEl = document.getElementById("workspaceCode");
  if (codeEl) codeEl.textContent = getWorkspaceCode();
  document.getElementById("btnCopyWorkspace")?.addEventListener("click", async e => {
    try { await navigator.clipboard.writeText(getWorkspaceCode()); e.target.textContent = "Copied!"; }
    catch { e.target.textContent = "Copy failed"; }
    setTimeout(() => (e.target.textContent = "Copy"), 1500);
  });
  document.getElementById("btnUseWorkspace")?.addEventListener("click", () => {
    const input = document.getElementById("workspaceInput");
    const code = (input?.value || "").trim();
    if (!/^[A-Za-z0-9_-]{8,64}$/.test(code)) { showQueueNotice("That doesn't look like a workspace code.", true); return; }
    if (!confirm("Switch this browser to that workspace? Runs from the current code stay on the server; you can switch back with the old code.")) return;
    try { localStorage.setItem("workspace_code", code); } catch {}
    if (codeEl) codeEl.textContent = code;
    input.value = "";
    runsState.selected.clear();
    refreshRuns();
  });
}

// ── Init ──────────────────────────────────────────────────────────────────────

document.addEventListener("DOMContentLoaded", () => {
  if (!document.getElementById("runsCard")) return;
  document.getElementById("btnQueue")?.addEventListener("click", addToQueue);
  document.getElementById("btnRunsRefresh")?.addEventListener("click", refreshRuns);
  document.getElementById("btnExportMetadata")?.addEventListener("click", exportMetadata);
  document.getElementById("runsSelectAll")?.addEventListener("change", e => {
    runsState.selected = e.target.checked ? new Set(runsState.jobs.map(j => j.id)) : new Set();
    renderRuns();
  });
  document.addEventListener("visibilitychange", () => { if (!document.hidden) refreshRuns(); });
  initWorkspaceBox();
  refreshRuns();
});
