// ── Shared utilities ──────────────────────────────────────────────────────────

const debounce = (fn, ms = 300) => {
  let t;
  return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); };
};

function splitLines(txt) {
  return txt.split(/\r?\n/).map(s => s.replace(/^[-•\s]+/, "").trim()).filter(Boolean);
}

// ── CSV helpers ───────────────────────────────────────────────────────────────

function csvToArray(text) {
  const lines = text.split(/\r?\n/).filter(l => l.length > 0);
  if (!lines.length) return [];
  const delim = detectDelimiter(lines[0]);
  if (lines[0].charCodeAt(0) === 0xfeff) lines[0] = lines[0].slice(1);
  const header = splitCsvLine(lines[0], delim).map(s => s.trim());
  const out = [];
  for (let i = 1; i < lines.length; i++) {
    const cols = splitCsvLine(lines[i], delim);
    const obj = {};
    header.forEach((h, idx) => obj[h] = cols[idx] ?? "");
    out.push(obj);
  }
  return out;
}

function detectDelimiter(headerLine) {
  const commas = (headerLine.match(/,/g) || []).length;
  const semis  = (headerLine.match(/;/g) || []).length;
  return semis > commas ? ";" : ",";
}

function splitCsvLine(line, delim) {
  const out = []; let cur = ""; let inQ = false;
  for (let i = 0; i < line.length; i++) {
    const c = line[i];
    if (c === '"') {
      if (inQ && line[i + 1] === '"') { cur += '"'; i++; }
      else { inQ = !inQ; }
      continue;
    }
    if (c === delim && !inQ) { out.push(cur); cur = ""; continue; }
    cur += c;
  }
  out.push(cur);
  return out.map(s => s.trim());
}

function decodeTextWithFallback(buffer) {
  const dec = (enc) => new TextDecoder(enc, { fatal: false }).decode(buffer);
  let txt = dec("utf-8");
  const bad = (txt.match(/�/g) || []).length;
  if (bad > 0 && bad / Math.max(1, txt.length) > 0.001) {
    try { txt = dec("windows-1252"); } catch {}
  }
  return txt;
}

// ── Column inference ──────────────────────────────────────────────────────────
// Returns { cols: string[], rows: object[] }
// cols = column names after normalisation (always includes "title"/"abstract" if found)
// rows = normalised rows (original rows if no mapping needed)

function inferColumns(rows) {
  if (!rows.length) return { cols: [], rows: [] };
  const rawCols = Object.keys(rows[0]);
  const map = rawCols.reduce((a, c) => { a[c.toLowerCase().trim()] = c; return a; }, {});
  const variants = {
    title:    ["title", "título", "titulo"],
    abstract: ["abstract", "resumo", "summary"],
  };
  const chosen = {};
  for (const k in variants) {
    for (const v of variants[k]) {
      if (map[v]) { chosen[k] = map[v]; break; }
    }
  }
  if (chosen.title || chosen.abstract) {
    const normalized = rows.map(row => {
      const r2 = { ...row };
      if (chosen.title)    r2.title    = row[chosen.title];
      if (chosen.abstract) r2.abstract = row[chosen.abstract];
      return r2;
    });
    return { cols: Object.keys(normalized[0] ?? {}), rows: normalized };
  }
  return { cols: rawCols, rows };
}

// ── OpenAI reasoning models ───────────────────────────────────────────────────

// Reasoning-effort levels accepted by each model (Responses API `reasoning.effort`),
// per the OpenAI model pages. Models not listed use the original GPT-5 set.
const REASONING_EFFORTS_DEFAULT = ["minimal", "low", "medium", "high"];
const _EFF_NONE_MAX   = ["none", "low", "medium", "high", "xhigh", "max"];
const _EFF_LOW_MAX    = ["low", "medium", "high", "xhigh", "max"];
const _EFF_NONE_XHIGH = ["none", "low", "medium", "high", "xhigh"];
const _EFF_PRO        = ["medium", "high", "xhigh"];
const REASONING_EFFORTS_BY_MODEL = {
  "gpt-6-astra":   _EFF_LOW_MAX,
  "gpt-6.1-sol":   _EFF_LOW_MAX,
  "gpt-6-sol":     _EFF_NONE_MAX,
  "gpt-6-luna":    _EFF_NONE_MAX,
  "gpt-5.6-sol":   _EFF_NONE_MAX,
  "gpt-5.6-terra": _EFF_NONE_MAX,
  "gpt-5.6-luna":  _EFF_NONE_MAX,
  "gpt-5.5":       _EFF_NONE_XHIGH,
  "gpt-5.5-pro":   _EFF_PRO,
  "gpt-5.4":       _EFF_NONE_XHIGH,
  "gpt-5.4-mini":  _EFF_NONE_XHIGH,
  "gpt-5.4-nano":  _EFF_NONE_XHIGH,
  "gpt-5.4-pro":   _EFF_PRO,
  "gpt-5.2":       _EFF_NONE_XHIGH,
  "gpt-5.2-pro":   _EFF_PRO,
  "gpt-5.1":       ["none", "low", "medium", "high"],
  "gpt-5-pro":     ["high"],
};
const REASONING_EFFORT_LABELS = {
  none: "None", minimal: "Minimal", low: "Low", medium: "Medium",
  high: "High", xhigh: "Extra high", max: "Max",
};

function isOpenAIReasoningModel(model) { return /^gpt-[56]/.test(model || ""); }

// Rebuild a reasoning-effort <select> with the levels the model supports,
// keeping the current (or saved) choice when still valid, else "medium"
// (or the only level available, e.g. GPT-5 Pro = high).
function syncReasoningEffortOptions(selectEl, model, storageKey) {
  if (!selectEl) return;
  const levels = REASONING_EFFORTS_BY_MODEL[model] || REASONING_EFFORTS_DEFAULT;
  const saved  = storageKey ? localStorage.getItem(storageKey) : null;
  const fallback = levels.includes("medium") ? "medium" : levels[0];
  const wanted = [selectEl.value, saved].find(v => v && levels.includes(v)) || fallback;
  selectEl.innerHTML = "";
  levels.forEach(lv => {
    const opt = document.createElement("option");
    opt.value = lv; opt.textContent = REASONING_EFFORT_LABELS[lv] || lv;
    selectEl.appendChild(opt);
  });
  selectEl.value = wanted;
}

// ── Workspace (scopes the Runs & Queue list to this browser) ─────────────────

function getWorkspaceCode() {
  let code = null;
  try { code = localStorage.getItem("workspace_code"); } catch {}
  if (!code || !/^[A-Za-z0-9_-]{8,64}$/.test(code)) {
    code = (window.crypto?.randomUUID?.() ||
            Array.from({ length: 4 }, () => Math.random().toString(36).slice(2, 10)).join("")).replace(/-/g, "");
    try { localStorage.setItem("workspace_code", code); } catch {}
  }
  return code;
}

function localDateYYYYMMDD(d = new Date()) {
  const p = n => String(n).padStart(2, "0");
  return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}`;
}

// ── Claude models ─────────────────────────────────────────────────────────────

// Effort levels each Claude model accepts (`output_config.effort`). Claude Haiku 4.5
// has no effort parameter; it is the only listed model that still takes temperature.
const CLAUDE_EFFORTS = {
  "claude-fable-5-1": _EFF_LOW_MAX, "claude-opus-5-5": _EFF_LOW_MAX, "claude-opus-5": _EFF_LOW_MAX,
  "claude-sonnet-5-5": _EFF_LOW_MAX, "claude-sonnet-5": _EFF_LOW_MAX, "claude-haiku-5-5": _EFF_LOW_MAX,
  "claude-opus-4-8": _EFF_LOW_MAX, "claude-opus-4-7": _EFF_LOW_MAX,
  "claude-opus-4-6": ["low", "medium", "high", "max"], "claude-sonnet-4-6": ["low", "medium", "high", "max"],
};
const CLAUDE_TEMPERATURE_MODELS = new Set(["claude-haiku-4-5"]);

// Show Effort (with the model's levels) or Temperature for the selected Claude model.
function syncClaudeParams(model, effortSel, effortWrap, tempWrap, storageKey) {
  const levels = CLAUDE_EFFORTS[model];
  if (effortWrap) effortWrap.classList.toggle("hidden", !levels);
  if (tempWrap) tempWrap.classList.toggle("hidden", !CLAUDE_TEMPERATURE_MODELS.has(model));
  if (!levels || !effortSel) return;
  const saved = storageKey ? (() => { try { return localStorage.getItem(storageKey); } catch { return null; } })() : null;
  const wanted = [effortSel.value, saved].find(v => v && levels.includes(v)) || "medium";
  effortSel.innerHTML = "";
  levels.forEach(lv => {
    const opt = document.createElement("option");
    opt.value = lv; opt.textContent = REASONING_EFFORT_LABELS[lv] || lv;
    effortSel.appendChild(opt);
  });
  effortSel.value = wanted;
}

// A model saved in this browser that is no longer offered (renamed or retired)
// would leave the <select> empty: fall back to the option marked as default.
function ensureValidModel(selectEl) {
  if (!selectEl || selectEl.value) return;
  const def = [...selectEl.options].find(o => o.defaultSelected && !o.disabled)
           || [...selectEl.options].find(o => !o.disabled);
  if (def) selectEl.value = def.value;
}

// Request params for a Claude model from the visible fields.
function claudeParams(model, effortId, tempId) {
  const params = {};
  if (CLAUDE_EFFORTS[model]) {
    const e = document.getElementById(effortId)?.value;
    if (e) params.reasoning_effort = e;
  } else if (CLAUDE_TEMPERATURE_MODELS.has(model)) {
    const t = document.getElementById(tempId)?.value?.trim();
    if (t) params.temperature = Number(t);
  }
  return params;
}
