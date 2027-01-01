// ui/app.js - Complete Unified Lube Office 365 Controller (Home, Word, Excel, PowerPoint, OneNote, Outlook, Copilot, Native Menus & Sub-50ms Hot Reload)
import { ICONS } from "./icons.js";
import { renderHomeBackstage } from "./home_view.js";
import { renderWordWorkspace, bindWordEvents, computeWordStats } from "./word_view.js";
import { renderExcelWorkspace, bindExcelEvents, getExcelStatusSummary } from "./excel_view.js";
import { renderPptWorkspace, bindPptEvents } from "./ppt_view.js";
import {
  renderOneNoteWorkspace, bindOneNoteEvents,
  renderOutlookWorkspace, bindOutlookEvents,
  renderCopilotSidebar, bindCopilotEvents
} from "./suite_views.js";

const appEl = document.getElementById("app");

export const state = {
  version: "0.1.0",
  hotCount: 0,
  snapSeq: 17,
  lastSnapFile: "",
  prefs: { theme: "dark", autoSave: true, zoomPct: 100 },
  ws: {
    activeApp: "home",
    activeDocId: "doc_word_q4_strategy",
    documents: [],
    recentFiles: [],
    onenote: {},
    outlook: {}
  },
  ribbonTab: {
    word: "Home",
    excel: "Home",
    powerpoint: "Home"
  },
  showCopilot: false,
  searchQuery: "",
  toast: ""
};

let wsSock = null;
let nextRpcId = 1;
const pendingRpc = new Map();

export function rpc(method, params = {}) {
  return new Promise((resolve) => {
    const id = nextRpcId++;
    if (wsSock && wsSock.readyState === WebSocket.OPEN) {
      pendingRpc.set(id, resolve);
      wsSock.send(JSON.stringify({ id, method, params }));
    } else {
      fetch("/__loffice/rpc", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ method, params })
      }).then((r) => r.json()).then(resolve).catch((e) => resolve({ ok: false, error: String(e) }));
    }
  });
}

export function getActiveDoc(kindOverride = "") {
  const docs = state.ws.documents || [];
  const targetKind = kindOverride || state.ws.activeApp;
  let doc = docs.find((d) => d.id === state.ws.activeDocId);
  if (doc && (!kindOverride || doc.kind === targetKind) && (targetKind === "word" || targetKind === "excel" || targetKind === "powerpoint") && doc.kind === targetKind) {
    return doc;
  }
  doc = docs.find((d) => d.kind === targetKind);
  if (doc) {
    state.ws.activeDocId = doc.id;
    return doc;
  }
  return docs[0] || null;
}

function createBlankDocument(kind) {
  const id = `doc_${kind}_${Date.now()}`;
  if (kind === "word") {
    return {
      id, kind: "word", title: `Document_${(state.ws.documents || []).length + 1}.docx`, filePath: "", dirty: false, savedAt: "New",
      pageSetup: { size: "Letter", orientation: "portrait", marginLeftIn: 1.0, columns: 1, watermark: "", pageColor: "#ffffff" },
      headerText: "LUBE OFFICE WORD  •  ECMA-376 DOCUMENT", footerText: "Confidential", showPageNumbers: true, trackChanges: false, viewMode: "print",
      blocks: [
        { id: "b1", type: "paragraph", style: "Title", align: "left", runs: [{ text: "Untitled Executive Document", bold: true, size: 24, color: "#0F172A" }] },
        { id: "b2", type: "paragraph", style: "Normal", align: "left", runs: [{ text: "Start typing here or insert tables, charts, equations, and mail-merge fields.", size: 11, color: "#1E293B" }] }
      ],
      comments: [], footnotes: [], mailMerge: { previewActive: false, recordIndex: 0, recipients: [] }
    };
  }
  if (kind === "excel") {
    return {
      id, kind: "excel", title: `Workbook_${(state.ws.documents || []).length + 1}.xlsx`, filePath: "", dirty: false, savedAt: "New",
      activeSheet: 0, namedRanges: {},
      sheets: [{
        id: "sh_1", name: "Sheet1", tabColor: "#16A34A", freezeRow: 1, freezeCol: 0, autoFilter: "",
        colWidths: { A: 160, B: 120, C: 120 }, condFormats: [], sparklines: [], charts: [],
        cells: { A1: { v: "Item", b: true }, B1: { v: "Q1", b: true }, C1: { v: "Q2", b: true }, A2: { v: "Revenue" }, B2: { v: 1250, fmt: "currency" }, C2: { v: 1680, fmt: "currency" } }
      }]
    };
  }
  return {
    id, kind: "powerpoint", title: `Presentation_${(state.ws.documents || []).length + 1}.pptx`, filePath: "", dirty: false, savedAt: "New",
    aspect: "16:9", themeId: "executive_midnight", activeSlide: 0,
    slides: [{
      id: "sld_1", layout: "title", bg: "linear-gradient(135deg, #0F172A 0%, #1E3A8A 100%)",
      transition: { type: "morph", durationMs: 700 }, notes: "",
      elements: [{ id: "e1", type: "text", x: 80, y: 180, w: 800, h: 100, text: "Click to Edit Slide Title", fontSize: 42, bold: true, color: "#F8FAFC", align: "center", anim: "fade" }]
    }]
  };
}

function accentForApp(app) {
  if (app === "excel") return "#15803d";
  if (app === "powerpoint") return "#c2410c";
  if (app === "onenote") return "#6d28d9";
  if (app === "outlook") return "#0369a1";
  return "#1d4ed8";
}

function iconForKind(kind) {
  if (kind === "excel") return ICONS.excel;
  if (kind === "powerpoint") return ICONS.powerpoint;
  if (kind === "onenote") return ICONS.onenote;
  if (kind === "outlook") return ICONS.outlook;
  return ICONS.word;
}

function syncNativeTitlebarRects() {
  if (!(window.webkit && window.webkit.messageHandlers && window.webkit.messageHandlers.loffice)) return;
  const interactive = document.querySelectorAll(".m365-titlebar button, .m365-titlebar input, .m365-titlebar .tb-brand, .m365-titlebar .autosave-pill, .m365-titlebar .timelapse-pill");
  const segs = [];
  interactive.forEach((el) => {
    const r = el.getBoundingClientRect();
    if (r.width > 0) segs.push(`${Math.round(r.left)},${Math.round(r.right)}`);
  });
  window.webkit.messageHandlers.loffice.postMessage(`__loffice_tb:1|0|36|${segs.slice(0, 22).join(";")}`);
}

export function renderApp() {
  const prevApp = state.ws.activeApp;
  const activeDocBefore = getActiveDoc();
  const prevSheetKey = activeDocBefore ? `${prevApp}:${activeDocBefore.id}:${activeDocBefore.activeSheet || 0}` : "";
  const prevXlVp = appEl.querySelector("#xl-grid-viewport");
  const savedXlScroll = prevXlVp ? { top: prevXlVp.scrollTop, left: prevXlVp.scrollLeft } : null;

  const isLight = state.prefs.theme === "light";
  document.documentElement.className = isLight ? "theme-light" : "";
  document.documentElement.style.setProperty("--accent-cur", accentForApp(state.ws.activeApp));

  const docs = state.ws.documents || [];
  const activeDoc = getActiveDoc();

  const tabsHtml = docs.map((d) => `
    <button class="tb-doc-tab ${state.ws.activeApp === d.kind && d.id === state.ws.activeDocId ? "active" : ""}" data-doc-id="${d.id}" data-doc-kind="${d.kind}">
      ${iconForKind(d.kind)}
      <span>${d.title}${d.dirty ? " •" : ""}</span>
    </button>
  `).join("");

  const railItems = [
    { id: "home", label: "Home", icon: ICONS.home },
    { id: "word", label: "Word", icon: ICONS.word },
    { id: "excel", label: "Excel", icon: ICONS.excel },
    { id: "powerpoint", label: "Slides", icon: ICONS.powerpoint },
    { id: "onenote", label: "OneNote", icon: ICONS.onenote },
    { id: "outlook", label: "Outlook", icon: ICONS.outlook }
  ];

  let mainHtml = "";
  if (state.ws.activeApp === "home") mainHtml = renderHomeBackstage(state);
  else if (state.ws.activeApp === "word" && activeDoc) mainHtml = renderWordWorkspace(activeDoc, state);
  else if (state.ws.activeApp === "excel" && activeDoc) mainHtml = renderExcelWorkspace(activeDoc, state);
  else if (state.ws.activeApp === "powerpoint" && activeDoc) mainHtml = renderPptWorkspace(activeDoc, state);
  else if (state.ws.activeApp === "onenote") mainHtml = renderOneNoteWorkspace(state);
  else if (state.ws.activeApp === "outlook") mainHtml = renderOutlookWorkspace(state);
  else mainHtml = renderHomeBackstage(state);

  let statusExtra = "PKZIP DEFLATE • UTF-8";
  if (state.ws.activeApp === "word" && activeDoc) {
    const wst = computeWordStats(activeDoc);
    statusExtra = `Page 1 of ${wst.pages}  •  ${wst.words} words  •  ${wst.chars} chars  •  English (US)`;
  } else if (state.ws.activeApp === "excel" && activeDoc) {
    statusExtra = getExcelStatusSummary(activeDoc, state);
  } else if (state.ws.activeApp === "powerpoint" && activeDoc) {
    const slides = activeDoc.slides || [];
    statusExtra = `Slide ${(activeDoc.activeSlide || 0) + 1} of ${slides.length}  •  16:9 Widescreen (12.19M x 6.86M EMU)  •  Theme: ${activeDoc.themeId}`;
  } else if (state.ws.activeApp === "onenote") {
    statusExtra = "OneNote Digital Notebook  •  Instant Sync Active";
  } else if (state.ws.activeApp === "outlook") {
    statusExtra = "Outlook Mail & Calendar  •  RFC-5322 (.eml) & RFC-5545 (.ics)";
  }

  appEl.innerHTML = `
    <div class="loffice-workbench">
      <header class="m365-titlebar">
        <div class="tb-left">
          <div class="tb-brand" data-switch-app="home" title="Microsoft 365 / Lube Office App Launcher">
            ${ICONS.waffle}
            <span>Lube Office 365</span>
          </div>
          <div class="autosave-pill" data-act="toggle-autosave">
            <span class="autosave-dot" style="background:${state.prefs.autoSave ? "#22c55e" : "#64748b"}"></span>
            <span>AutoSave ${state.prefs.autoSave ? "On" : "Off"}</span>
          </div>
          <button class="tb-icon-btn" data-act="save-disk" title="Save OOXML to Disk (⌘S)">${ICONS.save}</button>
          <button class="tb-icon-btn" data-act="open-disk" title="Open OOXML File (⌘O)">${ICONS.open}</button>
          <button class="tb-icon-btn" data-act="export-pdf" title="Export Vector PDF">${ICONS.pdf}</button>
        </div>

        <div class="tb-center">
          <div class="tb-doc-tabs">${tabsHtml}</div>
        </div>

        <div class="tb-right">
          <div class="tb-search">
            ${ICONS.search}
            <input id="global-search-input" placeholder="Search commands, formulas, text (⌘K)" value="${state.searchQuery}" />
          </div>
          <button class="timelapse-pill" data-act="snap-now" title="Capture Live 1080p Timelapse Frame">
            <span class="rec-dot"></span>
            ${ICONS.camera}
            <span>TL #${String(state.snapSeq).padStart(2, "0")}</span>
          </button>
          <button class="tb-icon-btn primary-pill" data-act="toggle-copilot">
            ${ICONS.copilot}
            <span>Copilot</span>
          </button>
          <button class="tb-icon-btn" data-act="toggle-theme" title="Toggle Dark/Light Fluent Theme">
            ${isLight ? ICONS.moon : ICONS.sun}
          </button>
        </div>
      </header>

      <div class="m365-body">
        <aside class="m365-app-rail">
          ${railItems.map((r) => `
            <button class="rail-btn ${state.ws.activeApp === r.id ? "active" : ""}" data-switch-app="${r.id}">
              ${r.icon}
              <span>${r.label}</span>
            </button>
          `).join("")}
          <div class="rail-spacer"></div>
        </aside>

        <main class="m365-workspace">
          ${mainHtml}
        </main>

        ${state.showCopilot ? renderCopilotSidebar(state) : ""}
      </div>

      <footer class="m365-statusbar">
        <div class="sb-left">
          <span class="sb-badge">● ${state.ws.activeApp.toUpperCase()}  •  100% Microsoft OOXML (ECMA-376)</span>
          <span class="sb-badge">Lube C99 VM  •  Hot Reloads: ${state.hotCount}  •  Frames: ${state.snapSeq}</span>
        </div>
        <div class="sb-right">
          <span id="xl-status-summary">${statusExtra}</span>
          <span>${state.prefs.zoomPct}%</span>
          <input type="range" class="sb-zoom-slider" min="50" max="200" value="${state.prefs.zoomPct}" id="zoom-slider" />
        </div>
      </footer>
      ${state.toast ? `<div class="loffice-toast">${state.toast}</div>` : ""}
    </div>
  `;

  const persistWs = () => rpc("workspace.save", state.ws);

  if (state.ws.activeApp === "word" && activeDoc) bindWordEvents(appEl, activeDoc, state, renderApp, persistWs);
  else if (state.ws.activeApp === "excel" && activeDoc) bindExcelEvents(appEl, activeDoc, state, renderApp, persistWs, rpc);
  else if (state.ws.activeApp === "powerpoint" && activeDoc) bindPptEvents(appEl, activeDoc, state, renderApp, persistWs);
  else if (state.ws.activeApp === "onenote") bindOneNoteEvents(appEl, state, renderApp, persistWs);
  else if (state.ws.activeApp === "outlook") bindOutlookEvents(appEl, state, renderApp, persistWs, rpc);

  if (savedXlScroll && state.ws.activeApp === "excel" && activeDoc) {
    const nextSheetKey = `excel:${activeDoc.id}:${activeDoc.activeSheet || 0}`;
    if (prevSheetKey === nextSheetKey) {
      const nextXlVp = appEl.querySelector("#xl-grid-viewport");
      if (nextXlVp) {
        nextXlVp.scrollTop = savedXlScroll.top;
        nextXlVp.scrollLeft = savedXlScroll.left;
      }
    }
  }

  if (state.showCopilot) bindCopilotEvents(appEl, state, activeDoc, renderApp, persistWs, rpc);

  appEl.querySelectorAll("[data-switch-app]").forEach((btn) => {
    btn.onclick = () => {
      const app = btn.dataset.switchApp;
      state.ws.activeApp = app;
      if (app === "word" || app === "excel" || app === "powerpoint") getActiveDoc(app);
      persistWs();
      renderApp();
    };
  });

  appEl.querySelectorAll("[data-doc-id]").forEach((btn) => {
    btn.onclick = () => {
      state.ws.activeDocId = btn.dataset.docId;
      state.ws.activeApp = btn.dataset.docKind;
      persistWs();
      renderApp();
    };
  });

  appEl.querySelectorAll("[data-open-doc]").forEach((el) => {
    el.onclick = (e) => {
      e.stopPropagation();
      state.ws.activeDocId = el.dataset.openDoc;
      state.ws.activeApp = el.dataset.openKind;
      persistWs();
      renderApp();
    };
  });

  appEl.querySelectorAll("[data-tpl]").forEach((card) => {
    card.onclick = () => {
      const k = card.dataset.kind;
      state.ws.activeApp = k;
      getActiveDoc(k);
      persistWs();
      renderApp();
    };
  });

  appEl.querySelectorAll("[data-new-kind]").forEach((btn) => {
    btn.onclick = () => {
      const k = btn.dataset.newKind;
      const nd = createBlankDocument(k);
      state.ws.documents.push(nd);
      state.ws.activeDocId = nd.id;
      state.ws.activeApp = k;
      persistWs();
      renderApp();
    };
  });

  appEl.querySelectorAll("[data-rtab]").forEach((btn) => {
    btn.onclick = () => {
      state.ribbonTab[state.ws.activeApp] = btn.dataset.rtab;
      renderApp();
    };
  });

  appEl.querySelectorAll("[data-switch-copilot]").forEach((btn) => {
    btn.onclick = () => { state.showCopilot = !state.showCopilot; renderApp(); };
  });

  const cpBtn = appEl.querySelector('[data-act="toggle-copilot"]');
  if (cpBtn) cpBtn.onclick = () => { state.showCopilot = !state.showCopilot; renderApp(); };

  const autoBtn = appEl.querySelector('[data-act="toggle-autosave"]');
  if (autoBtn) autoBtn.onclick = () => {
    state.prefs.autoSave = !state.prefs.autoSave;
    rpc("prefs.save", { autoSave: state.prefs.autoSave });
    renderApp();
  };

  const zoomSlider = appEl.querySelector("#zoom-slider");
  if (zoomSlider) {
    zoomSlider.oninput = () => {
      state.prefs.zoomPct = Number(zoomSlider.value) || 100;
      renderApp();
    };
  }

  const saveDiskBtn = appEl.querySelector('[data-act="save-disk"]');
  if (saveDiskBtn) {
    saveDiskBtn.onclick = async () => {
      const doc = getActiveDoc();
      if (!doc) return;
      const res = await rpc("doc.saveDisk", { document: doc, captureTimelapse: true });
      if (res && res.ok) {
        state.ws = res.ws || state.ws;
        state.toast = `Saved 100% ECMA-376 OOXML: ${res.path} (${res.bytesWritten} bytes)`;
        setTimeout(() => { state.toast = ""; renderApp(); }, 3000);
        renderApp();
      }
    };
  }

  const openDiskBtn = appEl.querySelector('[data-act="open-disk"]');
  if (openDiskBtn) {
    openDiskBtn.onclick = async () => {
      const res = await rpc("doc.openDisk", {});
      if (res && res.ok) { state.ws = res.ws || state.ws; renderApp(); }
    };
  }

  const pdfBtn = appEl.querySelector('[data-act="export-pdf"]');
  if (pdfBtn) {
    pdfBtn.onclick = async () => {
      const doc = getActiveDoc();
      const defN = doc ? doc.title.replace(/\.[^.]+$/, "") + ".pdf" : "Lube_Office_Document.pdf";
      const res = await rpc("doc.exportPdf", { defaultName: defN });
      if (res && res.ok) {
        state.toast = `Exported Vector PDF: ${res.path}`;
        setTimeout(() => { state.toast = ""; renderApp(); }, 3000);
        renderApp();
      }
    };
  }

  const snapBtn = appEl.querySelector('[data-act="snap-now"]');
  if (snapBtn) snapBtn.onclick = () => rpc("timelapse.snapshot", { label: "manual_ui_capture" });

  const themeBtn = appEl.querySelector('[data-act="toggle-theme"]');
  if (themeBtn) themeBtn.onclick = async () => {
    const next = state.prefs.theme === "light" ? "dark" : "light";
    state.prefs.theme = next;
    await rpc("prefs.save", { theme: next });
    renderApp();
  };

  requestAnimationFrame(syncNativeTitlebarRects);
}

function handleMenuCommand(cmd) {
  if (cmd === "suite.home") state.ws.activeApp = "home";
  else if (cmd === "suite.word") { state.ws.activeApp = "word"; getActiveDoc("word"); }
  else if (cmd === "suite.excel") { state.ws.activeApp = "excel"; getActiveDoc("excel"); }
  else if (cmd === "suite.powerpoint") { state.ws.activeApp = "powerpoint"; getActiveDoc("powerpoint"); }
  else if (cmd === "suite.onenote") state.ws.activeApp = "onenote";
  else if (cmd === "suite.outlook") state.ws.activeApp = "outlook";
  else if (cmd === "suite.copilot") state.showCopilot = !state.showCopilot;
  else if (cmd === "file.newWord") { const d = createBlankDocument("word"); state.ws.documents.push(d); state.ws.activeDocId = d.id; state.ws.activeApp = "word"; }
  else if (cmd === "file.newExcel") { const d = createBlankDocument("excel"); state.ws.documents.push(d); state.ws.activeDocId = d.id; state.ws.activeApp = "excel"; }
  else if (cmd === "file.newPpt") { const d = createBlankDocument("powerpoint"); state.ws.documents.push(d); state.ws.activeDocId = d.id; state.ws.activeApp = "powerpoint"; }
  else if (cmd === "file.open") { document.querySelector('[data-act="open-disk"]')?.click(); return; }
  else if (cmd === "file.save" || cmd === "file.saveAs") { document.querySelector('[data-act="save-disk"]')?.click(); return; }
  else if (cmd === "file.exportPdf") { document.querySelector('[data-act="export-pdf"]')?.click(); return; }
  else if (cmd === "view.toggleTheme") { document.querySelector('[data-act="toggle-theme"]')?.click(); return; }
  else if (cmd === "view.zoomIn") state.prefs.zoomPct = Math.min(200, (state.prefs.zoomPct || 100) + 10);
  else if (cmd === "view.zoomOut") state.prefs.zoomPct = Math.max(50, (state.prefs.zoomPct || 100) - 10);
  else if (cmd === "view.zoomReset") state.prefs.zoomPct = 100;
  else if (cmd === "ppt.present" || cmd === "ppt.presenter") {
    state.ws.activeApp = "powerpoint";
    getActiveDoc("powerpoint");
    if (state.pptUi) state.pptUi.viewMode = "presenter";
  }
  renderApp();
}

window.__lofficeState = state;
window.__lofficeRender = renderApp;

function connectWs() {
  const wsProto = location.protocol === "https:" ? "wss:" : "ws:";
  wsSock = new WebSocket(`${wsProto}//${location.host}/`);
  wsSock.onmessage = (ev) => {
    try {
      const msg = JSON.parse(ev.data);
      if (msg.id && pendingRpc.has(msg.id)) {
        const fn = pendingRpc.get(msg.id);
        pendingRpc.delete(msg.id);
        fn(msg.result);
        return;
      }
      if (msg.type === "init") {
        state.version = msg.version || state.version;
        state.prefs = Object.assign(state.prefs, msg.prefs || {});
        state.ws = msg.ws || state.ws;
        state.hotCount = msg.hotCount || 0;
        state.snapSeq = msg.snapSeq || state.snapSeq;
        renderApp();
      } else if (msg.type === "command") {
        handleMenuCommand(msg.command);
      } else if (msg.type === "timelapse_captured") {
        state.snapSeq = msg.seq || state.snapSeq;
        state.lastSnapFile = msg.name || "";
        renderApp();
      } else if (msg.type === "hot_reload") {
        if (msg.target === "css") {
          const link = document.getElementById("app-stylesheet");
          if (link) link.href = `/app.css?t=${Date.now()}`;
        } else {
          location.reload();
        }
      }
    } catch (_) {}
  };
}

connectWs();
renderApp();
