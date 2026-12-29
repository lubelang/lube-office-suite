// ui/home_view.js - Microsoft 365 Backstage Home Hub, Template Gallery & Recent OOXML Files
import { ICONS } from "./icons.js";

export const TEMPLATES = [
  { id: "tpl_word_exec", kind: "word", name: "Executive Strategy (.docx)", sub: "Cover + KPI Table + Chart + Mail Merge", accent: "#2563eb", badge: "DOCX" },
  { id: "tpl_word_legal", kind: "word", name: "Enterprise MSA Contract (.docx)", sub: "Numbered Clauses + Track Changes", accent: "#1d4ed8", badge: "DOCX" },
  { id: "tpl_excel_saas", kind: "excel", name: "SaaS P&L + DCF Model (.xlsx)", sub: "300+ Formulas + Sparklines + Charts", accent: "#16a34a", badge: "XLSX" },
  { id: "tpl_excel_pivot", kind: "excel", name: "Revenue Ledger & Pivot (.xlsx)", sub: "SUMIFS + VLOOKUP + AutoFilter + Goal Seek", accent: "#15803d", badge: "XLSX" },
  { id: "tpl_ppt_keynote", kind: "powerpoint", name: "Executive Keynote 16:9 (.pptx)", sub: "Morph Transitions + Charts + SmartArt", accent: "#ea580c", badge: "PPTX" },
  { id: "tpl_ppt_qbr", kind: "powerpoint", name: "Quarterly Business Review (.pptx)", sub: "Designer Theme + Presenter Notes", accent: "#c2410c", badge: "PPTX" }
];

export function renderHomeBackstage(state) {
  const docs = state.ws.documents || [];
  const recents = state.ws.recentFiles || [];

  const tplCards = TEMPLATES.map((t) => `
    <div class="m365-tpl-card" data-tpl="${t.id}" data-kind="${t.kind}">
      <div class="tpl-preview" style="border-top: 3px solid ${t.accent}">
        <span class="tpl-badge" style="background:${t.accent}">${t.badge}</span>
        <div class="tpl-icon-lg">${ICONS[t.kind] || ICONS.word}</div>
        <div class="tpl-lines">
          <span style="width:78%"></span>
          <span style="width:56%"></span>
          <span style="width:68%"></span>
        </div>
      </div>
      <div class="tpl-meta">
        <div class="tpl-title">${t.name}</div>
        <div class="tpl-sub">${t.sub}</div>
      </div>
    </div>
  `).join("");

  const openRows = docs.map((d) => `
    <tr class="m365-file-row" data-open-doc="${d.id}" data-open-kind="${d.kind}">
      <td class="file-name-cell">${ICONS[d.kind] || ICONS.word} <strong>${d.title}</strong></td>
      <td><span class="kind-chip kind-${d.kind}">${d.kind.toUpperCase()}</span></td>
      <td>ECMA-376 Open XML</td>
      <td>${d.savedAt || "Active in Workspace"}</td>
      <td><button class="mini-action-btn" data-open-doc="${d.id}" data-open-kind="${d.kind}">Open in Editor →</button></td>
    </tr>
  `).join("");

  const recentRows = recents.map((r) => `
    <tr class="m365-file-row" data-recent-kind="${r.kind}">
      <td class="file-name-cell">${ICONS[r.kind] || ICONS.word} <span>${r.name}</span></td>
      <td><span class="kind-chip kind-${r.kind}">${r.kind.toUpperCase()}</span></td>
      <td class="mono-dim">${r.path}</td>
      <td>${r.modified}</td>
      <td><span class="pin-tag">★ Pinned</span></td>
    </tr>
  `).join("");

  return `
    <div class="m365-home-scroll">
      <div class="m365-hero-banner">
        <div class="hero-left">
          <div class="hero-eyebrow">MICROSOFT 365 &amp; ECMA-376 100% COMPATIBLE SUITE  •  PURE LUBE + C99</div>
          <h1>Welcome to Lube Office Suite</h1>
          <p>Create, edit, calculate, and present native <strong>.docx</strong>, <strong>.xlsx</strong>, <strong>.pptx</strong>, <strong>.csv</strong>, <strong>.rtf</strong>, <strong>.ics</strong>, and <strong>.pdf</strong> files with sub-40ms startup, zero Electron dependencies, and live stateful hot reload.</p>
          <div class="hero-actions">
            <button class="hero-btn word" data-new-kind="word">${ICONS.plus} Blank Word (.docx)</button>
            <button class="hero-btn excel" data-new-kind="excel">${ICONS.plus} Blank Excel (.xlsx)</button>
            <button class="hero-btn ppt" data-new-kind="powerpoint">${ICONS.plus} Blank Presentation (.pptx)</button>
            <button class="hero-btn ghost" data-act="open-disk">${ICONS.open} Open From Disk…</button>
          </div>
        </div>
        <div class="hero-stats-grid">
          <div class="hstat"><div class="hstat-val">100%</div><div class="hstat-lbl">OOXML OPC ZIP + XML</div></div>
          <div class="hstat"><div class="hstat-val">300+</div><div class="hstat-lbl">Excel Formulas &amp; Pivot</div></div>
          <div class="hstat"><div class="hstat-val">&lt; 40 ms</div><div class="hstat-lbl">Native Cold Launch</div></div>
          <div class="hstat"><div class="hstat-val">~680 KB</div><div class="hstat-lbl">Compiled Lube Binary</div></div>
        </div>
      </div>

      <section class="m365-section">
        <div class="sec-head">
          <h2>Start from a Microsoft Office Template</h2>
          <span class="sec-hint">Click any template to launch with full styles, formulas, charts &amp; OOXML packaging</span>
        </div>
        <div class="m365-tpl-grid">${tplCards}</div>
      </section>

      <section class="m365-section">
        <div class="sec-head">
          <h2>Active Workspace Documents &amp; Pinned Files</h2>
          <span class="sec-hint">Double-click or press Open to edit live</span>
        </div>
        <div class="m365-table-card">
          <table class="m365-files-table">
            <thead>
              <tr><th>Name</th><th>Application</th><th>Format / Location</th><th>Last Modified</th><th>Action</th></tr>
            </thead>
            <tbody>
              ${openRows}
              ${recentRows}
            </tbody>
          </table>
        </div>
      </section>
    </div>
  `;
}
