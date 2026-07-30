// Phoenix Contribution CSV exporter
//
// Runs in the page's context on hr.phoenixedu.com.bd (world: MAIN, document_start).
// 1. Hooks XMLHttpRequest before the app boots and captures the Authorization
//    header the app itself sends to its API. The token never leaves this page.
// 2. Adds a "CSV" button on the My Monthly Contributions page. Pick a date
//    range; the exporter calls the same API for every month the range touches
//    (GET hrapi.phoenixedu.com.bd/api/monthly-contributions/me?month=YYYY-MM),
//    merges the rows, and lets you assign a Title per day before downloading
//    contribution_data.csv (columns: date,title,hours,details).
(() => {
  "use strict";

  const API_BASE = "https://hrapi.phoenixedu.com.bd/api/monthly-contributions/me";
  const PAGE_PATH = "/my-monthly-contributions";
  const TITLES_KEY = "phoenixCsvTitles";

  // ---- capture the app's own Authorization header --------------------------
  let authHeader = null;
  const origSetHeader = XMLHttpRequest.prototype.setRequestHeader;
  XMLHttpRequest.prototype.setRequestHeader = function (name, value) {
    if (/^authorization$/i.test(name) && /^Bearer /.test(value)) authHeader = value;
    return origSetHeader.call(this, name, value);
  };

  // ---- helpers -------------------------------------------------------------
  const pad2 = (n) => String(n).padStart(2, "0");
  const isoToday = () => {
    const d = new Date();
    return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
  };
  const defaultRange = () => {
    // reporting periods run roughly 26th -> 25th; prefill accordingly, editable
    const now = new Date();
    const from = new Date(now.getFullYear(), now.getMonth() - 1, 26);
    const to = new Date(now.getFullYear(), now.getMonth(), 25);
    const iso = (d) => `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
    return { from: iso(from), to: iso(to) };
  };
  const monthsBetween = (fromIso, toIso) => {
    // local-date arithmetic only; toISOString() shifts to UTC and can drop a month
    const [fy, fm] = fromIso.split("-").map(Number);
    const [ty, tm] = toIso.split("-").map(Number);
    const months = [];
    for (let y = fy, m = fm; y < ty || (y === ty && m <= tm); m === 12 ? (y++, m = 1) : m++) {
      months.push(`${y}-${pad2(m)}`);
    }
    return months;
  };
  const ddmmyyyy = (iso) => {
    const [y, m, d] = iso.split("-");
    return `${d}.${m}.${y}`;
  };
  const csvField = (s) => `"${String(s).replace(/"/g, '""')}"`;
  const loadTitles = () => {
    try { return JSON.parse(localStorage.getItem(TITLES_KEY)) || []; } catch { return []; }
  };
  const saveTitles = (titles) => {
    const known = new Set(loadTitles());
    titles.forEach((t) => t && known.add(t));
    localStorage.setItem(TITLES_KEY, JSON.stringify([...known].slice(0, 50)));
  };

  const fetchMonth = async (month) => {
    const res = await fetch(`${API_BASE}?month=${month}`, { headers: { Authorization: authHeader } });
    if (res.status === 401) throw new Error("Session expired — reload the page (Ctrl+R) and try again.");
    if (!res.ok) throw new Error(`API error ${res.status} for ${month}`);
    const json = await res.json();
    return (json.data && json.data.rows) || [];
  };

  // ---- UI ------------------------------------------------------------------
  const css = `
    #pcx-btn { position: fixed; right: 18px; bottom: 18px; z-index: 99999; padding: 10px 16px;
      border-radius: 999px; border: 1px solid #3b4a6b; background: #16203a; color: #e6ecff;
      font: 600 13px system-ui, sans-serif; cursor: pointer; box-shadow: 0 4px 14px rgba(0,0,0,.4); }
    #pcx-btn:hover { background: #1d2a4d; }
    #pcx-panel { position: fixed; right: 18px; bottom: 66px; z-index: 99999; width: 560px;
      max-height: 78vh; display: flex; flex-direction: column; border-radius: 14px;
      border: 1px solid #3b4a6b; background: #0d1528; color: #dbe4ff;
      font: 13px system-ui, sans-serif; box-shadow: 0 10px 34px rgba(0,0,0,.55); }
    #pcx-panel header { padding: 12px 16px; font-weight: 700; border-bottom: 1px solid #24314f;
      display: flex; justify-content: space-between; align-items: center; }
    #pcx-panel .pcx-x { cursor: pointer; opacity: .7; padding: 2px 6px; }
    #pcx-panel .pcx-controls { display: flex; gap: 8px; align-items: end; padding: 12px 16px; flex-wrap: wrap; }
    #pcx-panel label { display: flex; flex-direction: column; gap: 3px; font-size: 11px; color: #93a4cf; }
    #pcx-panel input[type=date] { background: #16203a; border: 1px solid #3b4a6b; color: #e6ecff;
      border-radius: 8px; padding: 5px 8px; font: inherit; color-scheme: dark; }
    #pcx-panel button.pcx-act { background: #2c4bd8; border: 0; color: #fff; font: 600 13px system-ui;
      border-radius: 8px; padding: 8px 14px; cursor: pointer; }
    #pcx-panel button.pcx-act:disabled { opacity: .45; cursor: default; }
    #pcx-status { padding: 0 16px 8px; color: #93a4cf; min-height: 18px; }
    #pcx-rows { overflow-y: auto; padding: 0 10px; }
    #pcx-rows table { width: 100%; border-collapse: collapse; }
    #pcx-rows th { text-align: left; font-size: 11px; color: #93a4cf; padding: 4px 6px; position: sticky; top: 0; background: #0d1528; }
    #pcx-rows td { padding: 4px 6px; border-top: 1px solid #1c2740; vertical-align: top; }
    #pcx-rows td.pcx-log { max-width: 210px; color: #b9c6ea; }
    #pcx-rows input[type=text] { width: 130px; background: #16203a; border: 1px solid #3b4a6b;
      color: #e6ecff; border-radius: 6px; padding: 4px 6px; font: inherit; }
    #pcx-panel footer { padding: 12px 16px; border-top: 1px solid #24314f; display: flex; gap: 10px; align-items: center; }
  `;

  let panel = null;
  let loadedRows = [];

  const el = (tag, attrs = {}, ...children) => {
    const node = document.createElement(tag);
    Object.entries(attrs).forEach(([k, v]) => {
      if (k === "text") node.textContent = v;
      else if (k.startsWith("on")) node.addEventListener(k.slice(2), v);
      else node.setAttribute(k, v);
    });
    children.forEach((c) => node.append(c));
    return node;
  };

  const setStatus = (msg) => { const s = document.getElementById("pcx-status"); if (s) s.textContent = msg; };

  const renderRows = () => {
    const wrap = document.getElementById("pcx-rows");
    wrap.textContent = "";
    if (!loadedRows.length) return;
    const datalist = el("datalist", { id: "pcx-titles" });
    loadTitles().forEach((t) => datalist.append(el("option", { value: t })));
    const table = el("table", {},
      el("tr", {}, ...["", "Date", "Hours", "Work-log", "Title"].map((h) => el("th", { text: h }))));
    loadedRows.forEach((row) => {
      const check = el("input", { type: "checkbox" });
      check.checked = row.include;
      check.addEventListener("change", () => (row.include = check.checked));
      const title = el("input", { type: "text", list: "pcx-titles", placeholder: "e.g. Private Book" });
      title.value = row.title;
      title.addEventListener("input", () => (row.title = title.value));
      const log = el("td", { class: "pcx-log", text: row.workLog.length > 70 ? row.workLog.slice(0, 70) + "…" : row.workLog });
      log.title = row.workLog;
      table.append(el("tr", {},
        el("td", {}, check),
        el("td", { text: ddmmyyyy(row.date) }),
        el("td", { text: row.worked }),
        log,
        el("td", {}, title)));
    });
    wrap.append(datalist, table);
  };

  const doLoad = async () => {
    if (!authHeader) { setStatus("No API session captured yet — reload the page (Ctrl+R), then reopen this panel."); return; }
    const from = document.getElementById("pcx-from").value;
    const to = document.getElementById("pcx-to").value;
    if (!from || !to || from > to) { setStatus("Pick a valid date range first."); return; }
    setStatus("Fetching " + monthsBetween(from, to).join(", ") + "…");
    try {
      const rows = [];
      for (const month of monthsBetween(from, to)) rows.push(...await fetchMonth(month));
      const seen = new Set();
      loadedRows = rows
        .filter((r) => r.date >= from && r.date <= to && !seen.has(r.date) && seen.add(r.date))
        .sort((a, b) => a.date.localeCompare(b.date))
        .map((r) => ({
          date: r.date,
          worked: r.totalWorkedHours || `${Math.floor((r.workMinutes || 0) / 60)}h ${(r.workMinutes || 0) % 60}m`,
          workLog: (r.workLog || "").trim(),
          title: "",
          include: !!(r.workLog || "").trim(),
        }));
      const noLog = loadedRows.filter((r) => !r.workLog).length;
      setStatus(`${loadedRows.length} day(s) in range` + (noLog ? ` — ${noLog} without a work-log are unchecked` : "") + ". Assign titles, then download.");
      renderRows();
      document.getElementById("pcx-dl").disabled = !loadedRows.length;
    } catch (err) {
      setStatus(err.message);
    }
  };

  const doDownload = () => {
    const rows = loadedRows.filter((r) => r.include);
    if (!rows.length) { setStatus("Nothing selected."); return; }
    const missing = rows.filter((r) => !r.title.trim()).length;
    const lines = ["date,title,hours,details"];
    rows.forEach((r) => lines.push([ddmmyyyy(r.date), r.title.trim(), r.worked, r.workLog].map(csvField).join(",")));
    saveTitles(rows.map((r) => r.title.trim()));
    const blob = new Blob([lines.join("\r\n") + "\r\n"], { type: "text/csv" });
    const a = el("a", { href: URL.createObjectURL(blob), download: "contribution_data.csv" });
    document.body.append(a);
    a.click();
    a.remove();
    setStatus(`Downloaded ${rows.length} row(s).` + (missing ? ` Note: ${missing} row(s) have no title yet — fill them in the CSV or here.` : ""));
  };

  const openPanel = () => {
    if (panel) { panel.remove(); panel = null; return; }
    const range = defaultRange();
    panel = el("div", { id: "pcx-panel" },
      el("header", {}, el("span", { text: "Contribution CSV export" }),
        el("span", { class: "pcx-x", text: "✕", onclick: () => { panel.remove(); panel = null; } })),
      el("div", { class: "pcx-controls" },
        el("label", {}, "From", el("input", { id: "pcx-from", type: "date", value: range.from, max: isoToday() })),
        el("label", {}, "To", el("input", { id: "pcx-to", type: "date", value: range.to })),
        el("button", { class: "pcx-act", text: "Load days", onclick: doLoad })),
      el("div", { id: "pcx-status", text: "Set your reporting range and press Load days." }),
      el("div", { id: "pcx-rows" }),
      el("footer", {},
        el("button", { class: "pcx-act", id: "pcx-dl", text: "Download contribution_data.csv", onclick: doDownload, disabled: "" })));
    document.body.append(panel);
  };

  // ---- mount ---------------------------------------------------------------
  const mount = () => {
    const onPage = location.pathname === PAGE_PATH;
    const btn = document.getElementById("pcx-btn");
    if (onPage && !btn && document.body) {
      document.body.append(el("button", { id: "pcx-btn", text: "⬇ CSV", title: "Export contributions as CSV", onclick: openPanel }));
    } else if (!onPage && btn) {
      btn.remove();
      if (panel) { panel.remove(); panel = null; }
    }
  };
  const boot = () => {
    const style = document.createElement("style");
    style.textContent = css;
    document.head.append(style);
    mount();
    setInterval(mount, 700); // SPA route changes don't reload the page
  };
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", boot);
  else boot();
})();
