import json
import os
import subprocess
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import pandas as pd


BASE_DIR = Path(__file__).resolve().parent
PROGRESS_FILE = BASE_DIR / "China_progress.xlsx"
SOURCE_FILE = BASE_DIR / "China.xlsx"
HOST = "127.0.0.1"
PORT = 8765

PAGE = """<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <meta name="theme-color" content="#f6f8fc">
  <title>Mail Merge | Progress dashboard</title>
  <style>
    :root {
      color-scheme: light;
      font-family: "Segoe UI", Inter, -apple-system, BlinkMacSystemFont, Arial, sans-serif;
      color: #182230;
      background: #f6f8fc;
      font-synthesis: none;
      text-rendering: optimizeLegibility;
      --muted: #687588;
      --line: #e6eaf0;
      --blue: #315ce8;
      --green: #13845b;
      --amber: #ad6908;
      --red: #c33f48;
    }
    * { box-sizing: border-box; }
    body { margin: 0; min-width: 320px; }
    button, input, select { font: inherit; }
    button:focus-visible, input:focus-visible, select:focus-visible {
      outline: 3px solid #315ce83d;
      outline-offset: 2px;
    }
    .topbar {
      height: 70px;
      display: flex;
      align-items: center;
      justify-content: space-between;
      padding: 0 max(26px, calc((100% - 1240px) / 2));
      background: #fff;
      border-bottom: 1px solid var(--line);
    }
    .brand { display: flex; align-items: center; gap: 11px; font-weight: 700; letter-spacing: -.2px; }
    .brand-mark {
      display: grid;
      place-items: center;
      width: 36px;
      height: 36px;
      border-radius: 11px;
      color: white;
      background: linear-gradient(145deg, #4775ff, #3154d7);
      box-shadow: 0 4px 10px #315ce82d;
    }
    .readonly {
      display: inline-flex;
      align-items: center;
      gap: 7px;
      padding: 7px 11px;
      border: 1px solid #e5eaf1;
      border-radius: 20px;
      color: #536174;
      background: #fbfcfe;
      font-size: 12px;
      font-weight: 600;
    }
    .readonly svg { color: #18835c; }
    main { max-width: 1240px; margin: 0 auto; padding: 34px 26px 56px; }
    .page-heading {
      display: flex;
      justify-content: space-between;
      align-items: flex-end;
      gap: 24px;
      margin-bottom: 23px;
    }
    .eyebrow { margin: 0 0 8px; color: var(--blue); font-size: 12px; font-weight: 700; letter-spacing: 1.15px; text-transform: uppercase; }
    h1 { margin: 0; font-size: clamp(25px, 3vw, 32px); letter-spacing: -1px; line-height: 1.2; }
    .subtitle { margin: 9px 0 0; color: var(--muted); font-size: 14px; }
    .refresh-button {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 9px;
      min-height: 42px;
      padding: 0 15px;
      border: 1px solid #315ce8;
      border-radius: 8px;
      color: white;
      background: var(--blue);
      box-shadow: 0 3px 8px #315ce82a;
      font-size: 13px;
      font-weight: 650;
      cursor: pointer;
      transition: background .15s ease, transform .15s ease;
    }
    .refresh-button:hover { background: #244bd0; transform: translateY(-1px); }
    .refresh-button:disabled { opacity: .65; cursor: wait; transform: none; }
    .notice {
      display: flex;
      align-items: flex-start;
      gap: 12px;
      padding: 14px 16px;
      margin-bottom: 20px;
      border: 1px solid #dce7ff;
      border-radius: 10px;
      color: #334f94;
      background: #eef3ff;
      font-size: 13px;
      line-height: 1.5;
    }
    .notice.warning { border-color: #f5dfb5; color: #80520e; background: #fff8e9; }
    .notice.error { border-color: #f3d2d5; color: #9f313b; background: #fff1f2; }
    .notice-icon { flex: 0 0 auto; margin-top: 1px; }
    .notice strong { display: block; margin-bottom: 2px; font-size: 13px; }
    .notice p { margin: 0; }
    .overview {
      padding: 20px 22px 19px;
      margin-bottom: 18px;
      border: 1px solid var(--line);
      border-radius: 12px;
      background: #fff;
      box-shadow: 0 2px 7px #1a2a4308;
    }
    .overview-top { display: flex; justify-content: space-between; align-items: center; gap: 18px; }
    .section-title { margin: 0; font-size: 15px; font-weight: 700; }
    .completion { color: var(--muted); font-size: 12px; }
    .progress-track { overflow: hidden; height: 8px; margin: 16px 0 12px; border-radius: 9px; background: #edf0f5; }
    .progress-fill { width: 0; height: 100%; border-radius: inherit; background: linear-gradient(90deg, #315ce8, #6b8bff); transition: width .35s ease; }
    .progress-legend { display: flex; flex-wrap: wrap; gap: 18px; color: var(--muted); font-size: 12px; }
    .legend-item { display: inline-flex; align-items: center; gap: 6px; }
    .legend-dot { width: 7px; height: 7px; border-radius: 50%; background: #9ba7b8; }
    .legend-dot.sent { background: #21a477; }
    .legend-dot.skipped { background: #e7a630; }
    .legend-dot.errors { background: #df5c65; }
    .cards { display: grid; grid-template-columns: repeat(5, minmax(0, 1fr)); gap: 14px; margin: 0 0 23px; }
    .card {
      position: relative;
      min-height: 116px;
      padding: 17px 18px 15px;
      border: 1px solid var(--line);
      border-radius: 11px;
      background: #fff;
      box-shadow: 0 2px 7px #1a2a4308;
      transition: border-color .15s ease, box-shadow .15s ease, transform .15s ease;
    }
    .card.clickable { cursor: pointer; }
    .card.clickable:hover { border-color: #c5d1ff; box-shadow: 0 5px 14px #1a2a4310; transform: translateY(-1px); }
    .card.active { border-color: #8fa6ff; box-shadow: 0 0 0 2px #315ce814; }
    .card-label { display: flex; justify-content: space-between; align-items: center; gap: 8px; color: var(--muted); font-size: 12px; font-weight: 600; }
    .card-icon { display: grid; place-items: center; width: 29px; height: 29px; border-radius: 8px; color: #64748b; background: #f2f4f8; }
    .card-icon.blue { color: #315ce8; background: #edf1ff; }
    .card-icon.green { color: #13845b; background: #e9f7f1; }
    .card-icon.amber { color: #ad6908; background: #fff5e3; }
    .card-icon.red { color: #c33f48; background: #fff0f1; }
    .card-value { display: block; margin-top: 10px; font-size: 27px; font-weight: 700; letter-spacing: -.7px; line-height: 1; }
    .card-hint { margin-top: 7px; color: #8893a3; font-size: 11px; }
    .table-panel { overflow: hidden; border: 1px solid var(--line); border-radius: 12px; background: #fff; box-shadow: 0 2px 7px #1a2a4308; }
    .table-heading { display: flex; justify-content: space-between; align-items: center; gap: 16px; padding: 18px 20px 15px; }
    .table-heading h2 { margin: 0; font-size: 15px; }
    .result-count { margin-top: 4px; color: var(--muted); font-size: 12px; }
    .file-meta { color: #818c9b; font-size: 11px; text-align: right; }
    .controls {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 10px;
      padding: 12px 20px;
      border-top: 1px solid #f0f2f6;
      border-bottom: 1px solid var(--line);
      background: #fbfcfe;
    }
    .search-box { position: relative; flex: 1 1 230px; max-width: 390px; }
    .search-box svg { position: absolute; top: 10px; left: 11px; color: #8994a4; pointer-events: none; }
    .search-input, .filter-select {
      width: 100%;
      height: 37px;
      border: 1px solid #dfe4ec;
      border-radius: 7px;
      color: #263244;
      background: #fff;
      font-size: 12px;
    }
    .search-input { padding: 0 12px 0 35px; }
    .search-input::placeholder { color: #929cab; }
    .filter-select { width: auto; min-width: 142px; padding: 0 30px 0 10px; }
    .auto-refresh { display: inline-flex; align-items: center; gap: 7px; margin-left: auto; color: #5e6b7c; font-size: 12px; cursor: pointer; }
    .auto-refresh input { width: 14px; height: 14px; accent-color: var(--blue); }
    .table-wrap { overflow-x: auto; }
    table { width: 100%; border-collapse: collapse; min-width: 720px; }
    th { padding: 11px 16px; color: #758195; background: #fff; font-size: 10px; font-weight: 700; letter-spacing: .7px; text-align: left; text-transform: uppercase; }
    td { padding: 12px 16px; border-top: 1px solid #f0f2f6; color: #344054; font-size: 12px; vertical-align: middle; }
    tbody tr { transition: background .12s ease; }
    tbody tr:hover { background: #fafbff; }
    tbody tr.error-row { background: #fffafa; }
    .row-number { color: #8994a4; font-variant-numeric: tabular-nums; }
    .name-cell { max-width: 240px; color: #263244; font-weight: 600; }
    .email-cell { color: #51617a; }
    .status { display: inline-flex; align-items: center; gap: 6px; padding: 5px 9px; border-radius: 20px; font-size: 10px; font-weight: 650; white-space: nowrap; }
    .status::before { width: 6px; height: 6px; border-radius: 50%; background: currentColor; content: ""; }
    .status.sent { color: #147753; background: #eaf7f1; }
    .status.error { color: #b53a43; background: #fff0f1; }
    .status.skipped { color: #9b620d; background: #fff5e4; }
    .status.pending { color: #64748b; background: #f0f2f5; }
    .empty { height: 105px; color: #778397; text-align: center; }
    .table-footer { display: flex; align-items: center; justify-content: space-between; gap: 12px; min-height: 55px; padding: 10px 18px; border-top: 1px solid var(--line); color: #758195; font-size: 11px; }
    .pagination { display: flex; align-items: center; gap: 8px; }
    .page-button { min-width: 31px; height: 30px; padding: 0 9px; border: 1px solid #e0e5ed; border-radius: 6px; color: #536174; background: #fff; font-size: 11px; cursor: pointer; }
    .page-button:hover:not(:disabled) { border-color: #aabaff; color: var(--blue); }
    .page-button:disabled { color: #aeb7c4; background: #f8f9fb; cursor: not-allowed; }
    .page-indicator { color: #536174; font-variant-numeric: tabular-nums; }
    @media (max-width: 980px) { .cards { grid-template-columns: repeat(3, minmax(0, 1fr)); } }
    @media (max-width: 640px) {
      .topbar { height: 60px; padding: 0 17px; }
      main { padding: 25px 15px 38px; }
      .page-heading { align-items: flex-start; flex-direction: column; gap: 15px; }
      .refresh-button { width: 100%; }
      .cards { grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 10px; }
      .card { min-height: 105px; padding: 13px; }
      .card-value { font-size: 24px; }
      .overview { padding: 16px; }
      .progress-legend { gap: 10px 14px; }
      .table-heading { align-items: flex-start; flex-direction: column; padding: 16px; }
      .file-meta { text-align: left; overflow-wrap: anywhere; }
      .controls { padding: 12px; }
      .search-box { flex-basis: 100%; max-width: none; }
      .filter-select { flex: 1; }
      .auto-refresh { margin-left: 0; }
      .table-footer { align-items: flex-start; flex-direction: column; padding: 12px; }
      .pagination { align-self: flex-end; }
    }
    @media (prefers-reduced-motion: reduce) { *, *::before, *::after { scroll-behavior: auto !important; transition-duration: .01ms !important; } }
  </style>
</head>
<body>
  <header class="topbar">
    <div class="brand">
      <span class="brand-mark" aria-hidden="true">
        <svg width="19" height="19" viewBox="0 0 24 24" fill="none"><path d="M4 6.5h16v11H4v-11Z" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round"/><path d="m5 7.5 7 5.5 7-5.5" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>
      </span>
      <span>Mail Merge</span>
    </div>
    <span class="readonly">
      <svg width="14" height="14" viewBox="0 0 20 20" fill="none" aria-hidden="true"><rect x="4.5" y="8.5" width="11" height="8" rx="1.7" stroke="currentColor" stroke-width="1.5"/><path d="M6.8 8.5V6a3.2 3.2 0 0 1 6.4 0v2.5" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"/></svg>
      Read-only dashboard
    </span>
  </header>
  <main>
    <section class="page-heading">
      <div>
        <p class="eyebrow">Campaign overview</p>
        <h1>Email progress</h1>
        <p class="subtitle">Track saved delivery results and find a contact by name, email, or row number.</p>
      </div>
      <button id="refresh" class="refresh-button" type="button">
        <svg width="15" height="15" viewBox="0 0 20 20" fill="none" aria-hidden="true"><path d="M16 7a6.5 6.5 0 0 0-11.7-1L3 8m0 0V4.8M3 8h3.2M4 13a6.5 6.5 0 0 0 11.7 1L17 12m0 0v3.2m0-3.2h-3.2" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></svg>
        <span>Refresh progress</span>
      </button>
    </section>
    <div id="notice" class="notice" role="status" aria-live="polite">
      <svg class="notice-icon" width="18" height="18" viewBox="0 0 20 20" fill="none" aria-hidden="true"><circle cx="10" cy="10" r="7.2" stroke="currentColor" stroke-width="1.5"/><path d="M10 9v4M10 6.5h.01" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/></svg>
      <div><strong id="notice-title">Loading progress</strong><p id="notice-text">Checking the latest saved workbook.</p></div>
    </div>
    <section class="overview" aria-label="Campaign completion">
      <div class="overview-top">
        <h2 class="section-title">Overall progress</h2>
        <span id="completion" class="completion">Waiting for saved progress</span>
      </div>
      <div class="progress-track" role="progressbar" aria-label="Email progress" aria-valuemin="0" aria-valuemax="100" aria-valuenow="0">
        <div id="progress-fill" class="progress-fill"></div>
      </div>
      <div class="progress-legend">
        <span class="legend-item"><i class="legend-dot sent"></i><span id="legend-sent">Sent —</span></span>
        <span class="legend-item"><i class="legend-dot skipped"></i><span id="legend-skipped">Skipped —</span></span>
        <span class="legend-item"><i class="legend-dot errors"></i><span id="legend-errors">Errors —</span></span>
        <span class="legend-item"><i class="legend-dot"></i><span id="legend-pending">Pending —</span></span>
      </div>
    </section>
    <section class="cards" aria-label="Progress summary">
      <article class="card">
        <div class="card-label"><span>Total contacts</span><span class="card-icon blue"><svg width="16" height="16" viewBox="0 0 20 20" fill="none"><path d="M3 5.2h14v9.6H3V5.2Z" stroke="currentColor" stroke-width="1.5" stroke-linejoin="round"/><path d="m4 6.2 6 4.7 6-4.7" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/></svg></span></div>
        <strong id="total" class="card-value">—</strong><div class="card-hint">Rows in workbook</div>
      </article>
      <article class="card clickable" data-filter="Sent" tabindex="0" role="button" aria-label="Show sent emails">
        <div class="card-label"><span>Sent</span><span class="card-icon green"><svg width="16" height="16" viewBox="0 0 20 20" fill="none"><path d="m4.5 10.3 3.6 3.5 7.4-7.5" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg></span></div>
        <strong id="sent" class="card-value">—</strong><div class="card-hint">Successfully marked sent</div>
      </article>
      <article class="card clickable" data-filter="Skipped" tabindex="0" role="button" aria-label="Show skipped rows">
        <div class="card-label"><span>Skipped</span><span class="card-icon amber"><svg width="16" height="16" viewBox="0 0 20 20" fill="none"><path d="M10 3.2 17 16H3l7-12.8Z" stroke="currentColor" stroke-width="1.5" stroke-linejoin="round"/><path d="M10 7.5v3.7M10 13.5h.01" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/></svg></span></div>
        <strong id="skipped" class="card-value">—</strong><div class="card-hint">Excluded from sending</div>
      </article>
      <article class="card clickable" data-filter="Error" tabindex="0" role="button" aria-label="Show email errors">
        <div class="card-label"><span>Errors</span><span class="card-icon red"><svg width="16" height="16" viewBox="0 0 20 20" fill="none"><circle cx="10" cy="10" r="7" stroke="currentColor" stroke-width="1.5"/><path d="m7.5 7.5 5 5m0-5-5 5" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"/></svg></span></div>
        <strong id="errors" class="card-value">—</strong><div class="card-hint">Review these rows</div>
      </article>
      <article class="card clickable" data-filter="Pending" tabindex="0" role="button" aria-label="Show pending rows">
        <div class="card-label"><span>Pending</span><span class="card-icon"><svg width="16" height="16" viewBox="0 0 20 20" fill="none"><circle cx="10" cy="10" r="7" stroke="currentColor" stroke-width="1.5"/><path d="M10 6v4l2.5 1.5" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/></svg></span></div>
        <strong id="pending" class="card-value">—</strong><div class="card-hint">Not marked complete</div>
      </article>
    </section>
    <section class="table-panel" aria-label="Contact delivery details">
      <div class="table-heading">
        <div><h2>Contact activity</h2><div id="result-count" class="result-count">Waiting for data…</div></div>
        <div id="file-meta" class="file-meta"></div>
      </div>
      <div class="controls">
        <label class="search-box">
          <svg width="15" height="15" viewBox="0 0 20 20" fill="none" aria-hidden="true"><circle cx="8.8" cy="8.8" r="5.5" stroke="currentColor" stroke-width="1.5"/><path d="m13 13 4 4" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"/></svg>
          <input id="search" class="search-input" type="search" placeholder="Search name, email, school, or row…" aria-label="Search contacts">
        </label>
        <select id="filter" class="filter-select" aria-label="Filter by email status">
          <option value="all">All statuses</option>
          <option value="Sent">Sent</option>
          <option value="Skipped">Skipped</option>
          <option value="Error">Errors</option>
          <option value="Pending">Pending</option>
        </select>
        <label class="auto-refresh"><input id="auto" type="checkbox" checked> Auto-refresh · 15 sec</label>
      </div>
      <div class="table-wrap">
        <table>
          <thead><tr><th scope="col">Excel row</th><th scope="col">Name</th><th scope="col">School</th><th scope="col">Email address</th><th scope="col">Status</th></tr></thead>
          <tbody id="rows"><tr><td colspan="5" class="empty">Loading saved progress…</td></tr></tbody>
        </table>
      </div>
      <div class="table-footer">
        <span id="page-summary">Showing 0 contacts</span>
        <div class="pagination" aria-label="Table pages">
          <button id="previous" class="page-button" type="button" aria-label="Previous page">←</button>
          <span id="page-indicator" class="page-indicator">Page 0 of 0</span>
          <button id="next" class="page-button" type="button" aria-label="Next page">→</button>
        </div>
      </div>
    </section>
  </main>
  <script>
    const notice = document.getElementById("notice");
    const pageSize = 25;
    let records = [];
    let currentPage = 1;
    let isRefreshing = false;

    function text(value) {
      return value === null || value === undefined ? "" : String(value);
    }

    function statusKind(value) {
      if (value === "Sent") return "sent";
      if (value.startsWith("Error:")) return "error";
      if (value.startsWith("Skipped")) return "skipped";
      return "pending";
    }

    function renderRows() {
      const filter = document.getElementById("filter").value;
      const query = document.getElementById("search").value.trim().toLowerCase();
      const filtered = records.filter(row => {
        const kind = statusKind(row.status);
        const matchesFilter = filter === "all" ||
          (filter === "Pending" ? kind === "pending" : row.status.startsWith(filter));
        const matchesSearch = [row.excel_row, row.name, row.school, row.email, row.status]
          .some(value => text(value).toLowerCase().includes(query));
        return matchesFilter && matchesSearch;
      });
      const totalPages = Math.ceil(filtered.length / pageSize);
      currentPage = Math.min(currentPage, Math.max(1, totalPages));
      const start = (currentPage - 1) * pageSize;
      const pageRows = filtered.slice(start, start + pageSize);
      const body = document.getElementById("rows");
      body.replaceChildren();
      if (!filtered.length) {
        const tr = document.createElement("tr");
        const td = document.createElement("td");
        td.colSpan = 5;
        td.className = "empty";
        td.textContent = records.length ? "No matching rows." : "No rows available.";
        tr.append(td);
        body.append(tr);
      } else {
        for (const row of pageRows) {
          const kind = statusKind(row.status);
          const tr = document.createElement("tr");
          if (kind === "error") tr.className = "error-row";
          for (const [value, className] of [
            [row.excel_row, "row-number"],
            [row.name, "name-cell"],
            [row.school, ""],
            [row.email, "email-cell"]
          ]) {
            const td = document.createElement("td");
            if (className) td.className = className;
            td.textContent = text(value) || "—";
            tr.append(td);
          }
          const td = document.createElement("td");
          const badge = document.createElement("span");
          badge.className = `status ${kind}`;
          badge.textContent = row.status || "Pending";
          td.append(badge);
          tr.append(td);
          body.append(tr);
        }
      }
      document.getElementById("result-count").textContent =
        `${filtered.length.toLocaleString()} ${filtered.length === 1 ? "contact" : "contacts"} found`;
      document.getElementById("page-summary").textContent = filtered.length
        ? `Showing ${(start + 1).toLocaleString()}–${Math.min(start + pageRows.length, filtered.length).toLocaleString()} of ${filtered.length.toLocaleString()} contacts`
        : "Showing 0 contacts";
      document.getElementById("page-indicator").textContent =
        `Page ${filtered.length ? currentPage : 0} of ${totalPages}`;
      document.getElementById("previous").disabled = currentPage <= 1 || !filtered.length;
      document.getElementById("next").disabled = currentPage >= totalPages || !filtered.length;
    }

    async function refresh() {
      if (isRefreshing) return;
      isRefreshing = true;
      document.getElementById("refresh").disabled = true;
      document.getElementById("refresh").querySelector("span").textContent = "Refreshing…";
      try {
        const response = await fetch("/api/status", { cache: "no-store" });
        if (!response.ok) throw new Error(`Server returned ${response.status}`);
        const data = await response.json();
        records = data.rows || [];
        const summary = data.summary;
        for (const id of ["total", "sent", "skipped", "errors", "pending"]) {
          document.getElementById(id).textContent = summary
            ? summary[id].toLocaleString() : "—";
        }
        const noticeTitle = document.getElementById("notice-title");
        const noticeText = document.getElementById("notice-text");
        const noticeIcon = notice.querySelector(".notice-icon");
        notice.className = "notice";
        if (data.state === "sending") {
          notice.classList.add("warning");
          noticeTitle.textContent = "Email sending is in progress";
          noticeIcon.style.color = "#ad6908";
        } else if (data.state === "error") {
          notice.classList.add("error");
          noticeTitle.textContent = "Progress could not be loaded";
          noticeIcon.style.color = "#c33f48";
        } else {
          noticeTitle.textContent = "Progress is up to date";
          noticeIcon.style.color = "#315ce8";
        }
        noticeText.textContent = data.message;
        document.getElementById("file-meta").textContent = data.last_saved
          ? `${data.file} · Saved ${new Date(data.last_saved).toLocaleString()}` : "";
        const completed = summary
          ? summary.sent + summary.skipped + summary.errors : 0;
        const percent = summary && summary.total
          ? Math.min(100, (completed / summary.total) * 100) : 0;
        document.getElementById("progress-fill").style.width = `${percent}%`;
        document.querySelector('[role="progressbar"]').setAttribute("aria-valuenow", String(Math.round(percent)));
        document.getElementById("completion").textContent = summary
          ? `${percent.toFixed(1)}% processed` : "Waiting for saved progress";
        document.getElementById("legend-sent").textContent = `Sent ${summary ? summary.sent.toLocaleString() : "—"}`;
        document.getElementById("legend-skipped").textContent = `Skipped ${summary ? summary.skipped.toLocaleString() : "—"}`;
        document.getElementById("legend-errors").textContent = `Errors ${summary ? summary.errors.toLocaleString() : "—"}`;
        document.getElementById("legend-pending").textContent = `Pending ${summary ? summary.pending.toLocaleString() : "—"}`;
        renderRows();
      } catch (error) {
        notice.className = "notice error";
        document.getElementById("notice-title").textContent = "Could not refresh progress";
        document.getElementById("notice-text").textContent = error.message;
      } finally {
        isRefreshing = false;
        document.getElementById("refresh").disabled = false;
        document.getElementById("refresh").querySelector("span").textContent = "Refresh progress";
      }
    }

    document.getElementById("refresh").addEventListener("click", refresh);
    document.getElementById("filter").addEventListener("change", () => { currentPage = 1; renderRows(); });
    document.getElementById("search").addEventListener("input", () => { currentPage = 1; renderRows(); });
    document.getElementById("previous").addEventListener("click", () => { currentPage--; renderRows(); });
    document.getElementById("next").addEventListener("click", () => { currentPage++; renderRows(); });
    document.querySelectorAll(".card[data-filter]").forEach(card => {
      function selectCardFilter() {
        const filter = document.getElementById("filter");
        const value = card.dataset.filter;
        filter.value = filter.value === value ? "all" : value;
        currentPage = 1;
        document.querySelectorAll(".card[data-filter]").forEach(item => {
          item.classList.toggle("active", item.dataset.filter === filter.value);
        });
        renderRows();
        document.querySelector(".table-panel").scrollIntoView({ behavior: "smooth", block: "start" });
      }
      card.addEventListener("click", selectCardFilter);
      card.addEventListener("keydown", event => {
        if (event.key === "Enter" || event.key === " ") {
          event.preventDefault();
          selectCardFilter();
        }
      });
    });
    window.setInterval(() => {
      if (document.getElementById("auto").checked) refresh();
    }, 15000);
    refresh();
  </script>
</body>
</html>
"""


def sender_process_ids():
    if os.name != "nt":
        raise RuntimeError("Sender-process detection is only configured for Windows.")

    command = (
        "Get-CimInstance Win32_Process | "
        "Where-Object { $_.Name -match '^python(w)?\\.exe$' -and "
        "$_.CommandLine -match '(?i)(^|[\\\\/\" ])send\\.py([ \" ]|$)' } | "
        "ForEach-Object { $_.ProcessId }"
    )
    result = subprocess.run(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", command],
        check=True,
        capture_output=True,
        text=True,
        timeout=10,
    )
    return [line.strip() for line in result.stdout.splitlines() if line.strip()]


def workbook_status():
    workbook = PROGRESS_FILE if PROGRESS_FILE.exists() else SOURCE_FILE
    last_saved = None
    if workbook.exists():
        last_saved = datetime.fromtimestamp(
            workbook.stat().st_mtime
        ).astimezone().isoformat(timespec="seconds")

    active_senders = sender_process_ids()
    if active_senders:
        return {
            "state": "sending",
            "message": (
                "Email sending is active. Workbook reading is paused to avoid a "
                "conflict; this dashboard will show the latest saved progress after "
                "the sender exits."
            ),
            "file": workbook.name if workbook.exists() else None,
            "last_saved": last_saved,
            "summary": None,
            "rows": [],
        }

    if not workbook.exists():
        return {
            "state": "error",
            "message": "Neither China_progress.xlsx nor China.xlsx was found.",
            "file": None,
            "last_saved": None,
            "summary": None,
            "rows": [],
        }

    try:
        frame = pd.read_excel(workbook)
    except (OSError, ValueError, ImportError) as error:
        return {
            "state": "error",
            "message": (
                f"Could not read {workbook.name}: {error}. Check that it is not "
                "being edited or replaced, then refresh."
            ),
            "file": workbook.name,
            "last_saved": last_saved,
            "summary": None,
            "rows": [],
        }

    if "Sent" not in frame.columns:
        return {
            "state": "error",
            "message": f"{workbook.name} does not contain the required 'Sent' column.",
            "file": workbook.name,
            "last_saved": last_saved,
            "summary": None,
            "rows": [],
        }

    # Recheck after reading so a sender launched during the read cannot expose a
    # possibly incomplete snapshot.
    if sender_process_ids():
        return {
            "state": "sending",
            "message": (
                "Email sending started while progress was loading. The snapshot was "
                "discarded; refresh after sending stops."
            ),
            "file": workbook.name,
            "last_saved": last_saved,
            "summary": None,
            "rows": [],
        }

    statuses = frame["Sent"].fillna("").astype(str).str.strip()
    sent = statuses.eq("Sent")
    skipped = statuses.str.startswith("Skipped")
    errors = statuses.str.startswith("Error:")
    pending = ~(sent | skipped | errors)

    rows = []
    for index, row in frame.iterrows():
        def cell(column):
            if column not in frame.columns or pd.isna(row[column]):
                return ""
            return str(row[column]).strip()

        rows.append(
            {
                "excel_row": int(index) + 2,
                "name": cell("Name"),
                "school": cell("School"),
                "email": cell("Email"),
                "status": statuses.iloc[index],
            }
        )

    return {
        "state": "ready",
        "message": f"Showing saved progress from {workbook.name}. This dashboard is read-only.",
        "file": workbook.name,
        "last_saved": last_saved,
        "summary": {
            "total": len(frame),
            "sent": int(sent.sum()),
            "skipped": int(skipped.sum()),
            "errors": int(errors.sum()),
            "pending": int(pending.sum()),
        },
        "rows": rows,
    }


class DashboardHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        if self.path == "/":
            body = PAGE.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(body)
            return

        if self.path == "/api/status":
            try:
                data = workbook_status()
            except (OSError, RuntimeError, subprocess.SubprocessError) as error:
                data = {
                    "state": "error",
                    "message": f"Could not safely check progress: {error}",
                    "file": None,
                    "last_saved": None,
                    "summary": None,
                    "rows": [],
                }
            body = json.dumps(data, ensure_ascii=False).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(body)
            return

        self.send_error(404)

    def log_message(self, format_string, *args):
        print(f"{self.log_date_time_string()} {format_string % args}")


def main():
    server = ThreadingHTTPServer((HOST, PORT), DashboardHandler)
    print(f"Read-only dashboard: http://{HOST}:{PORT}")
    print("Press Ctrl+C to stop. This dashboard never sends email.")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopping dashboard.")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
