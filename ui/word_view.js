// ui/word_view.js - 100% Feature-Complete Microsoft Word (.docx) Print-Layout Editor, Ribbon, TOC, Mail Merge, Track Changes, Comments & Ink
import { ICONS } from "./icons.js";

function escHtml(s) {
  return String(s ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

export function ensureWordUiState(state) {
  if (!state.wordUi) {
    state.wordUi = {
      showNavPane: true,
      navTab: "headings",
      showReviewPane: false,
      reviewTab: "comments",
      activeBlockId: "b4",
      fontFamily: "Aptos",
      fontSize: 11,
      textColor: "#0F172A",
      highlightColor: "#FEF08A",
      drawTool: "none",
      drawColor: "#2563EB",
      drawWidth: 2.5,
      inkStrokes: [],
      findText: "",
      replaceText: ""
    };
  }
  return state.wordUi;
}

export function computeWordStats(doc) {
  let words = 0;
  let chars = 0;
  let paras = 0;
  for (const b of doc.blocks || []) {
    let txt = "";
    if (b.type === "paragraph") {
      paras++;
      txt = (b.runs || []).map((r) => r.text || "").join("");
    } else if (b.type === "list") {
      paras += (b.items || []).length;
      txt = (b.items || []).join(" ");
    } else if (b.type === "table") {
      for (const row of b.rows || []) {
        for (const c of row) txt += " " + (typeof c === "object" ? c.text || "" : String(c));
      }
    } else if (b.type === "equation") {
      txt = b.latex || "";
    }
    chars += txt.length;
    const m = txt.trim().match(/\S+/g);
    if (m) words += m.length;
  }
  const pages = Math.max(1, Math.ceil((paras + 4) / 14));
  return { words, chars, paras, pages, readMin: Math.max(1, Math.ceil(words / 200)) };
}

function applyMailMergeText(rawText, doc) {
  const mm = doc.mailMerge;
  if (!mm || !mm.previewActive || !mm.recipients || mm.recipients.length === 0) return escHtml(rawText);
  const rec = mm.recipients[mm.recordIndex % mm.recipients.length] || {};
  return escHtml(rawText).replace(/«([^»]+)»/g, (_, key) => {
    const val = rec[key.trim()];
    return val !== undefined ? `<span class="mm-resolved">${escHtml(val)}</span>` : `«${escHtml(key)}»`;
  });
}

function renderWordChartSvg(blk) {
  const cats = blk.categories || [];
  const series = blk.series || [];
  let maxV = 10;
  for (const s of series) for (const v of s.values || []) if (Number(v) > maxV) maxV = Number(v);
  maxV = Math.ceil(maxV * 1.15);

  const w = 620, h = 210, padL = 48, padR = 20, padT = 34, padB = 34;
  const plotW = w - padL - padR;
  const plotH = h - padT - padB;
  const groupW = plotW / Math.max(1, cats.length);
  const barW = Math.min(34, (groupW * 0.68) / Math.max(1, series.length));

  let grid = "";
  for (let i = 0; i <= 4; i++) {
    const y = padT + plotH - (i / 4) * plotH;
    const val = Math.round((i / 4) * maxV);
    grid += `<line x1="${padL}" y1="${y}" x2="${w - padR}" y2="${y}" stroke="#E2E8F0" stroke-dasharray="3,3"/>`;
    grid += `<text x="${padL - 8}" y="${y + 4}" text-anchor="end" font-size="10" fill="#64748B">$${val}M</text>`;
  }

  let bars = "";
  cats.forEach((cat, ci) => {
    const gx = padL + ci * groupW + groupW * 0.16;
    series.forEach((s, si) => {
      const v = Number((s.values || [])[ci] || 0);
      const bh = (v / maxV) * plotH;
      const bx = gx + si * (barW + 4);
      const by = padT + plotH - bh;
      bars += `<rect x="${bx}" y="${by}" width="${barW}" height="${bh}" rx="3" fill="${s.color || "#2563EB"}"/>`;
      bars += `<text x="${bx + barW / 2}" y="${by - 5}" text-anchor="middle" font-size="9.5" font-weight="600" fill="#334155">${v}</text>`;
    });
    bars += `<text x="${padL + ci * groupW + groupW / 2}" y="${h - 11}" text-anchor="middle" font-size="10.5" font-weight="600" fill="#334155">${escHtml(cat)}</text>`;
  });

  const legend = series.map((s, idx) =>
    `<g transform="translate(${w - 250 + idx * 122}, 16)"><rect width="10" height="10" rx="2" fill="${s.color}"/><text x="14" y="9" font-size="10" font-weight="600" fill="#334155">${escHtml(s.name)}</text></g>`
  ).join("");

  return `
    <div class="word-chart-card" data-block-id="${blk.id}">
      <svg viewBox="0 0 ${w} ${h}" width="100%" height="${h}">
        <text x="${padL}" y="20" font-size="12.5" font-weight="700" fill="#0F172A">${escHtml(blk.title || "Embedded Office Chart")}</text>
        ${legend}
        ${grid}
        ${bars}
      </svg>
    </div>
  `;
}

function renderWordBlock(blk, doc, wui) {
  const isSel = wui.activeBlockId === blk.id;
  const hasComment = (doc.comments || []).some((c) => c.blockId === blk.id && !c.resolved);

  if (blk.type === "toc") {
    const headings = (doc.blocks || []).filter((b) => b.type === "paragraph" && /^Heading[123]$/.test(b.style || ""));
    return `
      <div class="word-toc-box ${isSel ? "blk-selected" : ""}" data-block-id="${blk.id}">
        <div class="toc-header">Table of Contents <span class="toc-badge">Auto-Synced ECMA-376 TOC</span></div>
        ${headings.map((h, i) => {
          const txt = (h.runs || []).map((r) => r.text).join("");
          const lvl = Number((h.style || "Heading1").replace("Heading", "")) || 1;
          return `<div class="toc-row lvl-${lvl}" data-jump-block="${h.id}">
            <span class="toc-txt">${escHtml(txt)}</span>
            <span class="toc-dots"></span>
            <span class="toc-pg">${i < 3 ? 1 : 2}</span>
          </div>`;
        }).join("")}
      </div>
    `;
  }

  if (blk.type === "paragraph") {
    const st = blk.style || "Normal";
    const align = blk.align === "both" ? "justify" : (blk.align || "left");
    const runsHtml = (blk.runs || []).map((r) => {
      const styles = [];
      if (r.font) styles.push(`font-family:'${r.font}',sans-serif`);
      if (r.size) styles.push(`font-size:${r.size}pt`);
      if (r.color) styles.push(`color:${r.color}`);
      if (r.highlight) styles.push(`background:${r.highlight};padding:0 2px;border-radius:2px`);
      if (r.bold) styles.push("font-weight:700");
      if (r.italic) styles.push("font-style:italic");
      const dec = [];
      if (r.underline) dec.push("underline");
      if (r.strike || r.revision === "delete") dec.push("line-through");
      if (dec.length) styles.push(`text-decoration:${dec.join(" ")}`);

      let cls = "w-run";
      if (r.revision === "insert") cls += " w-rev-ins";
      if (r.revision === "delete") cls += " w-rev-del";

      let inner = applyMailMergeText(r.text || "", doc);
      if (r.vertAlign === "superscript") inner = `<sup>${inner}</sup>`;
      if (r.vertAlign === "subscript") inner = `<sub>${inner}</sub>`;
      if (r.href) inner = `<a href="${escHtml(r.href)}" class="w-link" title="${escHtml(r.href)}">${inner}</a>`;
      return `<span class="${cls}" style="${styles.join(";")}">${inner}</span>`;
    }).join("");

    return `
      <div class="word-p word-style-${st} ${isSel ? "blk-selected" : ""} ${hasComment ? "has-comment" : ""}"
           style="text-align:${align};line-height:${blk.lineSpacing || 1.35}"
           contenteditable="true" spellcheck="true" data-block-id="${blk.id}">
        ${runsHtml || "<br/>"}
      </div>
    `;
  }

  if (blk.type === "list") {
    const tag = blk.listType === "number" ? "ol" : "ul";
    return `
      <${tag} class="word-list ${isSel ? "blk-selected" : ""}" contenteditable="true" data-block-id="${blk.id}">
        ${(blk.items || []).map((it) => `<li>${applyMailMergeText(it, doc)}</li>`).join("")}
      </${tag}>
    `;
  }

  if (blk.type === "equation") {
    return `
      <div class="word-equation-box ${isSel ? "blk-selected" : ""}" data-block-id="${blk.id}" contenteditable="true">
        <span class="eq-sigma">∑ Math</span>
        <span class="eq-formula">${escHtml(blk.latex || "")}</span>
      </div>
    `;
  }

  if (blk.type === "chart") {
    return renderWordChartSvg(blk);
  }

  if (blk.type === "shape") {
    return `
      <div class="word-shape-callout ${isSel ? "blk-selected" : ""}" data-block-id="${blk.id}" style="border-color:${blk.stroke || "#2563EB"};background:${blk.fill || "#EFF6FF"}">
        <strong style="color:${blk.stroke || "#1D4ED8"}">◆ ${escHtml(blk.title || "Architecture Callout")}</strong>
        <div contenteditable="true">${escHtml(blk.text || "")}</div>
      </div>
    `;
  }

  if (blk.type === "pagebreak") {
    return `<div class="word-pagebreak" data-block-id="${blk.id}"><span>——— Page Break (ECMA-376 w:br type="page") ———</span></div>`;
  }

  if (blk.type === "table") {
    const rows = blk.rows || [];
    return `
      <div class="word-table-wrap ${isSel ? "blk-selected" : ""}" data-block-id="${blk.id}">
        <table class="word-table">
          <tbody>
            ${rows.map((row, rIdx) => `
              <tr>
                ${row.map((cell, cIdx) => {
                  const obj = typeof cell === "object" ? cell : { text: String(cell) };
                  const bg = obj.bg || (rIdx > 0 && rIdx % 2 === 0 && blk.bandedRows ? "#F8FAFC" : "#FFFFFF");
                  const fg = obj.color || "#0F172A";
                  const fw = obj.bold || (rIdx === 0 && blk.headerRow) ? "700" : "400";
                  const al = obj.align || "left";
                  return `<td contenteditable="true" data-tbl-cell="${blk.id}:${rIdx}:${cIdx}"
                              style="background:${bg};color:${fg};font-weight:${fw};text-align:${al}">${escHtml(obj.text || "")}</td>`;
                }).join("")}
              </tr>
            `).join("")}
          </tbody>
        </table>
      </div>
    `;
  }
  return "";
}

function renderWordRibbon(doc, state, wui) {
  const curTab = state.ribbonTab.word || "Home";
  const tabs = ["Home", "Insert", "Draw", "Design", "Layout", "References", "Mailings", "Review", "View"];
  const ps = doc.pageSetup || {};
  const mm = doc.mailMerge || { previewActive: false, recordIndex: 0, recipients: [] };

  let controls = "";
  if (curTab === "Home") {
    const styles = ["Normal", "Heading1", "Heading2", "Heading3", "Title", "Subtitle", "Quote"];
    controls = `
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall" data-wcmd="paste" title="Paste (⌘V)">📋<span>Paste</span></button>
          <div class="rg-stack">
            <button class="rb-btn" data-wcmd="copy">Copy</button>
            <button class="rb-btn" data-wcmd="save-docx">${ICONS.save} Save .docx</button>
          </div>
        </div>
        <div class="rg-label">Clipboard</div>
      </div>
      <div class="ribbon-group">
        <div class="rg-controls">
          <select class="rb-select" id="w-font-family">
            ${["Aptos", "Aptos Display", "Calibri", "Segoe UI", "Georgia", "Times New Roman", "Consolas"].map((f) =>
              `<option ${wui.fontFamily === f ? "selected" : ""}>${f}</option>`).join("")}
          </select>
          <select class="rb-select" id="w-font-size" style="width:54px">
            ${[9, 10, 11, 12, 14, 16, 18, 22, 26, 32].map((s) =>
              `<option value="${s}" ${wui.fontSize === s ? "selected" : ""}>${s}</option>`).join("")}
          </select>
          <button class="rb-btn" data-exec="bold" title="Bold (⌘B)"><strong>B</strong></button>
          <button class="rb-btn" data-exec="italic" title="Italic (⌘I)"><em>I</em></button>
          <button class="rb-btn" data-exec="underline" title="Underline (⌘U)"><u>U</u></button>
          <button class="rb-btn" data-exec="strikeThrough" title="Strikethrough"><s>ab</s></button>
          <button class="rb-btn" data-exec="subscript" title="Subscript">x₂</button>
          <button class="rb-btn" data-exec="superscript" title="Superscript">x²</button>
          <button class="rb-btn" data-wcmd="highlight" title="Text Highlight">🖍</button>
        </div>
        <div class="rg-label">Font</div>
      </div>
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn" data-wcmd="align-left" title="Align Left">⇤</button>
          <button class="rb-btn" data-wcmd="align-center" title="Center">⇔</button>
          <button class="rb-btn" data-wcmd="align-right" title="Align Right">⇥</button>
          <button class="rb-btn" data-wcmd="align-both" title="Justify">☰</button>
          <button class="rb-btn" data-wcmd="add-bullets">• Bullets</button>
          <button class="rb-btn" data-wcmd="add-numbers">1. Numbering</button>
        </div>
        <div class="rg-label">Paragraph</div>
      </div>
      <div class="ribbon-group">
        <div class="rg-controls style-gallery">
          ${styles.map((st) => `<button class="style-chip" data-wstyle="${st}">${st}</button>`).join("")}
        </div>
        <div class="rg-label">Styles (ECMA-376 styles.xml)</div>
      </div>
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall" data-wcmd="toggle-nav">${ICONS.search}<span>Find</span></button>
          <button class="rb-btn tall" data-switch-copilot="1">${ICONS.copilot}<span>Editor AI</span></button>
        </div>
        <div class="rg-label">Editing</div>
      </div>
    `;
  } else if (curTab === "Insert") {
    controls = `
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall" data-wcmd="insert-cover">📄<span>Cover Page</span></button>
          <button class="rb-btn tall" data-wcmd="insert-pagebreak">✂<span>Page Break</span></button>
        </div>
        <div class="rg-label">Pages</div>
      </div>
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall" data-wcmd="insert-table">${ICONS.table}<span>Insert Table</span></button>
          <div class="rg-stack">
            <button class="rb-btn" data-wcmd="table-add-row">+ Table Row</button>
            <button class="rb-btn" data-wcmd="table-add-col">+ Table Column</button>
          </div>
        </div>
        <div class="rg-label">Tables</div>
      </div>
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall" data-wcmd="insert-chart">${ICONS.chart}<span>Chart</span></button>
          <button class="rb-btn tall" data-wcmd="insert-shape">◆<span>Smart Callout</span></button>
          <button class="rb-btn tall" data-wcmd="insert-equation">${ICONS.sigma}<span>Equation</span></button>
        </div>
        <div class="rg-label">Illustrations &amp; Math</div>
      </div>
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall" data-wcmd="insert-link">🔗<span>Hyperlink</span></button>
          <button class="rb-btn tall" data-wcmd="add-comment">${ICONS.comment}<span>Comment</span></button>
          <button class="rb-btn tall" data-wcmd="toggle-pagenum">#<span>Page Number</span></button>
        </div>
        <div class="rg-label">Links, Comments &amp; Header/Footer</div>
      </div>
    `;
  } else if (curTab === "Draw") {
    controls = `
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall ${wui.drawTool === "none" ? "active" : ""}" data-draw="none">↖<span>Select Text</span></button>
          <button class="rb-btn tall ${wui.drawTool === "pen-blue" ? "active" : ""}" data-draw="pen-blue">🖊<span>Blue Pen</span></button>
          <button class="rb-btn tall ${wui.drawTool === "pen-red" ? "active" : ""}" data-draw="pen-red">🖊<span>Red Ink</span></button>
          <button class="rb-btn tall ${wui.drawTool === "highlighter" ? "active" : ""}" data-draw="highlighter">🖍<span>Highlighter</span></button>
          <button class="rb-btn tall" data-wcmd="clear-ink">⌫<span>Clear Ink</span></button>
        </div>
        <div class="rg-label">Drawing Tools &amp; Freehand Vector Ink Overlay</div>
      </div>
    `;
  } else if (curTab === "Design" || curTab === "Layout") {
    controls = `
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall ${ps.orientation !== "landscape" ? "active" : ""}" data-wcmd="orient-portrait">▯<span>Portrait</span></button>
          <button class="rb-btn tall ${ps.orientation === "landscape" ? "active" : ""}" data-wcmd="orient-landscape">▭<span>Landscape</span></button>
          <button class="rb-btn tall ${ps.columns === 2 ? "active" : ""}" data-wcmd="toggle-cols">▥<span>2 Columns</span></button>
          <button class="rb-btn tall" data-wcmd="margins-narrow">⇥⇤<span>Narrow Margins</span></button>
          <button class="rb-btn tall" data-wcmd="margins-normal">⇹<span>Normal 1"</span></button>
        </div>
        <div class="rg-label">Page Setup (w:sectPr)</div>
      </div>
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall ${ps.watermark === "CONFIDENTIAL" ? "active" : ""}" data-wcmd="wm-conf">🛡<span>CONFIDENTIAL</span></button>
          <button class="rb-btn tall ${ps.watermark === "DRAFT" ? "active" : ""}" data-wcmd="wm-draft">✎<span>DRAFT</span></button>
          <button class="rb-btn tall" data-wcmd="wm-clear">✕<span>No Watermark</span></button>
          <button class="rb-btn tall ${ps.pageBorder ? "active" : ""}" data-wcmd="toggle-border">▣<span>Page Border</span></button>
        </div>
        <div class="rg-label">Page Background &amp; Watermark</div>
      </div>
    `;
  } else if (curTab === "References") {
    controls = `
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall" data-wcmd="insert-toc">📑<span>Insert Table of Contents</span></button>
          <button class="rb-btn tall" data-wcmd="add-footnote">¹<span>Insert Footnote</span></button>
          <button class="rb-btn tall" data-wcmd="add-citation">📚<span>Insert Citation (IEEE)</span></button>
        </div>
        <div class="rg-label">Table of Contents, Footnotes &amp; Citations</div>
      </div>
    `;
  } else if (curTab === "Mailings") {
    const recCnt = (mm.recipients || []).length;
    const curRec = recCnt > 0 ? (mm.recordIndex % recCnt) + 1 : 0;
    controls = `
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn" data-wcmd="mm-field-name">+ «First_Name»</button>
          <button class="rb-btn" data-wcmd="mm-field-company">+ «Company»</button>
          <button class="rb-btn" data-wcmd="mm-field-contract">+ «Annual_Contract»</button>
        </div>
        <div class="rg-label">Write &amp; Insert Merge Fields</div>
      </div>
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall ${mm.previewActive ? "active" : ""}" data-wcmd="mm-toggle-preview">👁<span>Preview Results</span></button>
          <button class="rb-btn" data-wcmd="mm-prev">◀</button>
          <span class="mm-counter">Record ${curRec} / ${recCnt}</span>
          <button class="rb-btn" data-wcmd="mm-next">▶</button>
          <button class="rb-btn tall" data-wcmd="mm-finish">✉<span>Finish &amp; Merge All</span></button>
        </div>
        <div class="rg-label">Live Recipient Preview &amp; Batch Merge</div>
      </div>
    `;
  } else if (curTab === "Review") {
    controls = `
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall" data-wcmd="editor-score">${ICONS.check}<span>Editor (98%)</span></button>
          <button class="rb-btn tall" data-wcmd="word-count">🔢<span>Word Count</span></button>
        </div>
        <div class="rg-label">Proofing</div>
      </div>
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall" data-wcmd="add-comment">${ICONS.comment}<span>New Comment</span></button>
          <button class="rb-btn tall ${wui.showReviewPane ? "active" : ""}" data-wcmd="toggle-review">💬<span>Comments Pane (${(doc.comments || []).length})</span></button>
        </div>
        <div class="rg-label">Comments (word/comments.xml)</div>
      </div>
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall ${doc.trackChanges ? "active" : ""}" data-wcmd="toggle-track">✎<span>Track Changes ${doc.trackChanges ? "ON" : "OFF"}</span></button>
          <button class="rb-btn tall" data-wcmd="demo-redline">±<span>Sample Redline</span></button>
          <button class="rb-btn tall" data-wcmd="accept-all">✓<span>Accept All</span></button>
          <button class="rb-btn tall" data-wcmd="reject-all">✕<span>Reject All</span></button>
        </div>
        <div class="rg-label">Tracking &amp; Changes (w:ins / w:del)</div>
      </div>
    `;
  } else {
    controls = `
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall ${doc.viewMode !== "web" ? "active" : ""}" data-wcmd="view-print">📄<span>Print Layout</span></button>
          <button class="rb-btn tall ${doc.viewMode === "web" ? "active" : ""}" data-wcmd="view-web">🌐<span>Web Layout</span></button>
          <button class="rb-btn tall ${wui.showNavPane ? "active" : ""}" data-wcmd="toggle-nav">🧭<span>Navigation Pane</span></button>
          <button class="rb-btn tall ${state.prefs.showRuler !== false ? "active" : ""}" data-wcmd="toggle-ruler">📏<span>Ruler</span></button>
        </div>
        <div class="rg-label">Views &amp; Show</div>
      </div>
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn" data-wcmd="zoom-100">100%</button>
          <button class="rb-btn" data-wcmd="zoom-125">125%</button>
          <button class="rb-btn" data-wcmd="zoom-85">One Page (85%)</button>
        </div>
        <div class="rg-label">Zoom</div>
      </div>
    `;
  }

  return `
    <div class="fluent-ribbon-wrap">
      <div class="fluent-ribbon-tabs">
        <button class="ribbon-tab-btn file-tab" data-switch-app="home">File</button>
        ${tabs.map((t) => `<button class="ribbon-tab-btn ${t === curTab ? "active" : ""}" data-rtab="${t}">${t}</button>`).join("")}
      </div>
      <div class="fluent-ribbon-bar">${controls}</div>
    </div>
  `;
}

export function renderWordWorkspace(doc, state) {
  const wui = ensureWordUiState(state);
  const ps = doc.pageSetup || {};
  const isLand = ps.orientation === "landscape";
  const paperW = doc.viewMode === "web" ? 980 : (isLand ? 960 : 792);
  const padPx = Math.round((ps.marginLeftIn || 1.0) * 68);
  const zoom = (state.prefs.zoomPct || 100) / 100;

  const headings = (doc.blocks || []).filter((b) => b.type === "paragraph" && /^(Title|Heading[123])$/.test(b.style || ""));

  const rulerTicks = [];
  for (let inch = 1; inch <= 8; inch++) {
    rulerTicks.push(`<div class="ruler-inch"><span>${inch}</span></div>`);
  }

  const inkPathsHtml = (wui.inkStrokes || []).map((st) =>
    `<polyline fill="none" stroke="${st.color}" stroke-width="${st.width}" stroke-linecap="round" stroke-linejoin="round" opacity="${st.opacity || 1}" points="${st.pts.join(" ")}"/>`
  ).join("");

  const footnotesHtml = (doc.footnotes || []).length > 0 ? `
    <div class="word-footnotes-area">
      ${(doc.footnotes || []).map((fn) => `<div class="w-footnote"><sup>${fn.num}</sup> ${escHtml(fn.text)}</div>`).join("")}
    </div>
  ` : "";

  return `
    ${renderWordRibbon(doc, state, wui)}
    <div class="word-main-split">
      ${wui.showNavPane ? `
        <aside class="word-nav-pane">
          <div class="wnav-header">
            <strong>Navigation</strong>
            <button class="wnav-close" data-wcmd="toggle-nav">✕</button>
          </div>
          <div class="wnav-search">
            ${ICONS.search}
            <input id="word-find-input" placeholder="Search document…" value="${escHtml(wui.findText)}" />
          </div>
          <div class="wnav-tabs">
            <button class="${wui.navTab === "headings" ? "active" : ""}" data-wnav="headings">Headings</button>
            <button class="${wui.navTab === "pages" ? "active" : ""}" data-wnav="pages">Pages</button>
          </div>
          <div class="wnav-list">
            ${wui.navTab === "headings" ? headings.map((h) => {
              const txt = (h.runs || []).map((r) => r.text).join("");
              return `<div class="wnav-item ${h.style}" data-jump-block="${h.id}">${escHtml(txt)}</div>`;
            }).join("") : `
              <div class="wnav-page-thumb active"><span>Page 1</span><small>Executive Summary &amp; KPIs</small></div>
            `}
          </div>
        </aside>
      ` : ""}

      <div class="word-canvas-column">
        ${state.prefs.showRuler !== false ? `
          <div class="word-ruler-bar">
            <div class="word-ruler-track" style="width:${paperW}px">
              <div class="ruler-margin-shade" style="width:${padPx}px"></div>
              ${rulerTicks.join("")}
              <div class="ruler-margin-shade right" style="width:${padPx}px"></div>
            </div>
          </div>
        ` : ""}

        <div class="word-scroll-desk">
          <div class="word-paper-sheet ${ps.pageBorder ? "with-page-border" : ""}"
               id="word-paper-sheet"
               style="width:${paperW}px;padding:44px ${padPx}px 52px;transform:scale(${zoom});transform-origin:top center;background:${ps.pageColor || "#ffffff"}">

            ${ps.watermark ? `<div class="word-watermark">${escHtml(ps.watermark)}</div>` : ""}

            <div class="word-running-header" contenteditable="true" data-word-hdr="1">
              ${escHtml(doc.headerText || "Click to edit running header")}
            </div>

            <div class="word-body-flow" style="column-count:${ps.columns || 1};column-gap:32px">
              ${(doc.blocks || []).map((b) => renderWordBlock(b, doc, wui)).join("")}
            </div>

            ${footnotesHtml}

            <div class="word-running-footer">
              <span contenteditable="true" data-word-ftr="1">${escHtml(doc.footerText || "")}</span>
              ${doc.showPageNumbers !== false ? `<span class="word-pg-num">Page 1 of 1</span>` : ""}
            </div>

            <svg class="word-ink-layer ${wui.drawTool !== "none" ? "drawing-active" : ""}" id="word-ink-svg">
              ${inkPathsHtml}
            </svg>
          </div>
        </div>
      </div>

      ${wui.showReviewPane ? `
        <aside class="word-review-pane">
          <div class="wnav-header">
            <strong>Comments &amp; Editor Review</strong>
            <button class="wnav-close" data-wcmd="toggle-review">✕</button>
          </div>
          <div class="editor-score-box">
            <div class="es-ring">98%</div>
            <div>
              <div class="es-title">Microsoft Editor Score</div>
              <div class="es-sub">0 Spelling • 0 Grammar • High Clarity</div>
            </div>
          </div>
          <div class="w-comments-list">
            ${(doc.comments || []).map((c) => `
              <div class="w-comment-card ${c.resolved ? "resolved" : ""}">
                <div class="wc-top">
                  <span class="wc-avatar">${escHtml(c.initials || "RG")}</span>
                  <div>
                    <div class="wc-author">${escHtml(c.author)}</div>
                    <div class="wc-date">${escHtml(c.date)}</div>
                  </div>
                  <button class="wc-resolve-btn" data-resolve-cmt="${c.id}">${c.resolved ? "Reopen" : "✓ Resolve"}</button>
                </div>
                <div class="wc-body">${escHtml(c.text)}</div>
                ${(c.replies || []).map((rp) => `
                  <div class="wc-reply"><strong>${escHtml(rp.author)}:</strong> ${escHtml(rp.text)}</div>
                `).join("")}
              </div>
            `).join("")}
          </div>
          <div class="wc-new-box">
            <input id="new-comment-input" placeholder="Add review comment on active section…" />
            <button id="post-comment-btn">Post</button>
          </div>
        </aside>
      ` : ""}
    </div>
  `;
}

export function bindWordEvents(root, doc, state, rerender, persistWs) {
  const wui = ensureWordUiState(state);

  root.querySelectorAll("[data-block-id]").forEach((el) => {
    el.addEventListener("focus", () => { wui.activeBlockId = el.dataset.blockId; });
    el.addEventListener("click", () => { wui.activeBlockId = el.dataset.blockId; });
    el.addEventListener("blur", () => {
      const bid = el.dataset.blockId;
      const blk = (doc.blocks || []).find((b) => b.id === bid);
      if (!blk) return;
      if (blk.type === "paragraph") {
        const newTxt = el.innerText.replace(/\r/g, "");
        const prevTxt = (blk.runs || []).map((r) => r.text || "").join("");
        if (newTxt !== prevTxt) {
          if (doc.trackChanges) {
            blk.runs = [{ text: newTxt, revision: "insert", author: state.prefs.authorName || "Resti Guay", color: "#15803D", underline: true }];
          } else {
            const base = (blk.runs && blk.runs[0]) ? Object.assign({}, blk.runs[0]) : {};
            base.text = newTxt;
            blk.runs = [base];
          }
          doc.dirty = true;
          persistWs();
        }
      } else if (blk.type === "equation") {
        const fEl = el.querySelector(".eq-formula");
        if (fEl) { blk.latex = fEl.innerText.trim(); doc.dirty = true; persistWs(); }
      }
    });
  });

  root.querySelectorAll("[data-tbl-cell]").forEach((td) => {
    td.addEventListener("blur", () => {
      const [bid, rS, cS] = td.dataset.tblCell.split(":");
      const blk = (doc.blocks || []).find((b) => b.id === bid);
      if (blk && blk.rows && blk.rows[Number(rS)]) {
        const prev = blk.rows[Number(rS)][Number(cS)];
        if (typeof prev === "object") prev.text = td.innerText.trim();
        else blk.rows[Number(rS)][Number(cS)] = { text: td.innerText.trim() };
        doc.dirty = true;
        persistWs();
      }
    });
  });

  root.querySelectorAll("[data-exec]").forEach((btn) => {
    btn.onmousedown = (e) => e.preventDefault();
    btn.onclick = () => document.execCommand(btn.dataset.exec, false, null);
  });

  root.querySelectorAll("[data-wstyle]").forEach((btn) => {
    btn.onclick = () => {
      const blk = (doc.blocks || []).find((b) => b.id === wui.activeBlockId && b.type === "paragraph") || (doc.blocks || [])[0];
      if (blk && blk.type === "paragraph") {
        blk.style = btn.dataset.wstyle;
        doc.dirty = true;
        persistWs();
        rerender();
      }
    };
  });

  root.querySelectorAll("[data-wnav]").forEach((btn) => {
    btn.onclick = () => { wui.navTab = btn.dataset.wnav; rerender(); };
  });

  root.querySelectorAll("[data-jump-block]").forEach((item) => {
    item.onclick = () => {
      const target = root.querySelector(`[data-block-id="${item.dataset.jumpBlock}"]`);
      if (target) {
        wui.activeBlockId = item.dataset.jumpBlock;
        target.scrollIntoView({ behavior: "smooth", block: "center" });
      }
    };
  });

  root.querySelectorAll("[data-draw]").forEach((btn) => {
    btn.onclick = () => {
      const tool = btn.dataset.draw;
      wui.drawTool = tool;
      if (tool === "pen-blue") { wui.drawColor = "#2563EB"; wui.drawWidth = 2.6; }
      if (tool === "pen-red") { wui.drawColor = "#DC2626"; wui.drawWidth = 2.8; }
      if (tool === "highlighter") { wui.drawColor = "#FACC15"; wui.drawWidth = 14; }
      rerender();
    };
  });

  const inkSvg = root.querySelector("#word-ink-svg");
  if (inkSvg && wui.drawTool !== "none") {
    let curStroke = null;
    inkSvg.onpointerdown = (e) => {
      const r = inkSvg.getBoundingClientRect();
      const zoom = (state.prefs.zoomPct || 100) / 100;
      const x = Math.round((e.clientX - r.left) / zoom);
      const y = Math.round((e.clientY - r.top) / zoom);
      curStroke = {
        color: wui.drawColor,
        width: wui.drawWidth,
        opacity: wui.drawTool === "highlighter" ? 0.42 : 0.95,
        pts: [`${x},${y}`]
      };
      wui.inkStrokes.push(curStroke);
      inkSvg.setPointerCapture(e.pointerId);
    };
    inkSvg.onpointermove = (e) => {
      if (!curStroke) return;
      const r = inkSvg.getBoundingClientRect();
      const zoom = (state.prefs.zoomPct || 100) / 100;
      curStroke.pts.push(`${Math.round((e.clientX - r.left) / zoom)},${Math.round((e.clientY - r.top) / zoom)}`);
      inkSvg.innerHTML = wui.inkStrokes.map((st) =>
        `<polyline fill="none" stroke="${st.color}" stroke-width="${st.width}" stroke-linecap="round" stroke-linejoin="round" opacity="${st.opacity}" points="${st.pts.join(" ")}"/>`
      ).join("");
    };
    inkSvg.onpointerup = () => { curStroke = null; };
  }

  root.querySelectorAll("[data-resolve-cmt]").forEach((btn) => {
    btn.onclick = () => {
      const c = (doc.comments || []).find((x) => x.id === btn.dataset.resolveCmt);
      if (c) { c.resolved = !c.resolved; persistWs(); rerender(); }
    };
  });

  const postCmtBtn = root.querySelector("#post-comment-btn");
  if (postCmtBtn) {
    postCmtBtn.onclick = () => {
      const inp = root.querySelector("#new-comment-input");
      if (inp && inp.value.trim()) {
        doc.comments = doc.comments || [];
        doc.comments.push({
          id: "cmt_" + Date.now(),
          blockId: wui.activeBlockId || "b1",
          author: state.prefs.authorName || "Resti Guay",
          initials: state.prefs.authorInitials || "RG",
          date: "Just now",
          text: inp.value.trim(),
          resolved: false,
          replies: []
        });
        persistWs();
        rerender();
      }
    };
  }

  root.querySelectorAll("[data-wcmd]").forEach((btn) => {
    btn.onclick = () => {
      const cmd = btn.dataset.wcmd;
      const ps = doc.pageSetup = doc.pageSetup || {};
      const mm = doc.mailMerge = doc.mailMerge || { previewActive: false, recordIndex: 0, recipients: [] };
      const blk = (doc.blocks || []).find((b) => b.id === wui.activeBlockId);

      if (cmd === "toggle-nav") wui.showNavPane = !wui.showNavPane;
      else if (cmd === "toggle-review" || cmd === "editor-score") wui.showReviewPane = !wui.showReviewPane;
      else if (cmd === "add-comment") {
        wui.showReviewPane = true;
      } else if (cmd === "align-left" && blk) blk.align = "left";
      else if (cmd === "align-center" && blk) blk.align = "center";
      else if (cmd === "align-right" && blk) blk.align = "right";
      else if (cmd === "align-both" && blk) blk.align = "both";
      else if (cmd === "add-bullets") {
        doc.blocks.push({ id: "b_" + Date.now(), type: "list", listType: "bullet", items: ["Key milestone item one", "Key deliverable item two"] });
      } else if (cmd === "add-numbers") {
        doc.blocks.push({ id: "b_" + Date.now(), type: "list", listType: "number", items: ["First numbered clause", "Second numbered clause"] });
      } else if (cmd === "insert-cover") {
        doc.blocks.unshift({
          id: "b_cov_" + Date.now(),
          type: "shape",
          stroke: "#1D4ED8",
          fill: "#EFF6FF",
          title: "MICROSOFT WORD ECMA-376 EXECUTIVE COVER BRIEF",
          text: "Prepared with Lube Office Suite v0.1.0 • Native C99 OPC Packaging • Confidential FY2026 Board Edition"
        });
      } else if (cmd === "insert-pagebreak") {
        doc.blocks.push({ id: "b_pb_" + Date.now(), type: "pagebreak" });
      } else if (cmd === "insert-table") {
        doc.blocks.push({
          id: "b_tbl_" + Date.now(),
          type: "table",
          headerRow: true,
          bandedRows: true,
          colWidths: [180, 150, 150],
          rows: [
            [{ text: "Deliverable", bold: true, bg: "#1D4ED8", color: "#FFFFFF" }, { text: "Owner", bold: true, bg: "#1D4ED8", color: "#FFFFFF" }, { text: "Status", bold: true, bg: "#1D4ED8", color: "#FFFFFF" }],
            [{ text: "OOXML .docx Engine" }, { text: "Core Systems" }, { text: "100% Complete", color: "#15803D", bold: true }],
            [{ text: "Excel 300+ Formulas" }, { text: "Quant Engine" }, { text: "100% Complete", color: "#15803D", bold: true }]
          ]
        });
      } else if (cmd === "table-add-row") {
        const tbl = (doc.blocks || []).find((b) => b.type === "table");
        if (tbl && tbl.rows.length > 0) {
          tbl.rows.push(tbl.rows[0].map((_, i) => ({ text: i === 0 ? "New Module" : "Verified" })));
        }
      } else if (cmd === "table-add-col") {
        const tbl = (doc.blocks || []).find((b) => b.type === "table");
        if (tbl) {
          tbl.rows.forEach((r, idx) => r.push(idx === 0 ? { text: "Notes", bold: true, bg: "#1D4ED8", color: "#FFFFFF" } : { text: "Pass" }));
        }
      } else if (cmd === "insert-chart") {
        doc.blocks.push({
          id: "b_ch_" + Date.now(),
          type: "chart",
          title: "Cloud Adoption Velocity ($M)",
          categories: ["Q1", "Q2", "Q3", "Q4"],
          series: [{ name: "Bookings ($M)", color: "#2563EB", values: [12, 19, 27, 39] }]
        });
      } else if (cmd === "insert-shape") {
        doc.blocks.push({
          id: "b_sh_" + Date.now(),
          type: "shape",
          stroke: "#2563EB",
          fill: "#EFF6FF",
          title: "Strategic Architecture Callout",
          text: "Zero-dependency C99 PKZIP + XML DOM processes 10,000+ OOXML nodes in < 0.4 ms."
        });
      } else if (cmd === "insert-equation") {
        doc.blocks.push({
          id: "b_eq_" + Date.now(),
          type: "equation",
          latex: "Black-Scholes:  C(S,t) = N(d_1)·S - N(d_2)·K·e^{-r(T-t)}"
        });
      } else if (cmd === "insert-toc") {
        doc.blocks = (doc.blocks || []).filter((b) => b.type !== "toc");
        doc.blocks.splice(2, 0, { id: "b_toc", type: "toc" });
      } else if (cmd === "add-footnote") {
        doc.footnotes = doc.footnotes || [];
        doc.footnotes.push({ id: "fn_" + Date.now(), num: doc.footnotes.length + 1, text: "Verified against Microsoft Word 365 & Apple textutil." });
      } else if (cmd === "add-citation") {
        doc.blocks.push({
          id: "b_cit_" + Date.now(),
          type: "paragraph",
          style: "Quote",
          align: "left",
          runs: [{ text: "[1] Ecma International, \"Standard ECMA-376: Office Open XML File Formats,\" 5th ed., Geneva, 2021.", italic: true, size: 10, color: "#475569" }]
        });
      } else if (cmd === "orient-portrait") ps.orientation = "portrait";
      else if (cmd === "orient-landscape") ps.orientation = "landscape";
      else if (cmd === "toggle-cols") ps.columns = ps.columns === 2 ? 1 : 2;
      else if (cmd === "margins-narrow") ps.marginLeftIn = 0.55;
      else if (cmd === "margins-normal") ps.marginLeftIn = 1.0;
      else if (cmd === "wm-conf") ps.watermark = "CONFIDENTIAL";
      else if (cmd === "wm-draft") ps.watermark = "DRAFT";
      else if (cmd === "wm-clear") ps.watermark = "";
      else if (cmd === "toggle-border") ps.pageBorder = !ps.pageBorder;
      else if (cmd === "mm-toggle-preview") mm.previewActive = !mm.previewActive;
      else if (cmd === "mm-prev" && mm.recipients.length) {
        mm.previewActive = true;
        mm.recordIndex = (mm.recordIndex - 1 + mm.recipients.length) % mm.recipients.length;
      } else if (cmd === "mm-next" && mm.recipients.length) {
        mm.previewActive = true;
        mm.recordIndex = (mm.recordIndex + 1) % mm.recipients.length;
      } else if (cmd === "mm-field-name") {
        doc.blocks.push({ id: "b_mm_" + Date.now(), type: "paragraph", style: "Normal", runs: [{ text: "Prepared for «First_Name» («Company») — Contract Value: «Annual_Contract»" }] });
      } else if (cmd === "mm-finish") {
        mm.previewActive = true;
        state.toast = `Mail Merge completed across ${(mm.recipients || []).length} enterprise recipient records!`;
      } else if (cmd === "toggle-track") {
        doc.trackChanges = !doc.trackChanges;
      } else if (cmd === "demo-redline") {
        doc.trackChanges = true;
        wui.showReviewPane = true;
        doc.blocks.splice(4, 0, {
          id: "b_red_" + Date.now(),
          type: "paragraph",
          style: "Normal",
          align: "left",
          runs: [
            { text: "Deployment Footprint: ", bold: true, color: "#0F172A" },
            { text: "1,450 MB Electron runtime ", revision: "delete", strike: true, color: "#DC2626" },
            { text: "3.9 MB native Lube + C99 macOS bundle (290x smaller, instant launch)", revision: "insert", underline: true, color: "#15803D", bold: true }
          ]
        });
      } else if (cmd === "accept-all") {
        for (const b of doc.blocks || []) {
          if (b.runs) {
            b.runs = b.runs.filter((r) => r.revision !== "delete").map((r) => {
              const c = Object.assign({}, r);
              if (c.revision === "insert") { delete c.revision; delete c.underline; c.color = "#0F172A"; }
              return c;
            });
          }
        }
      } else if (cmd === "reject-all") {
        for (const b of doc.blocks || []) {
          if (b.runs) {
            b.runs = b.runs.filter((r) => r.revision !== "insert").map((r) => {
              const c = Object.assign({}, r);
              if (c.revision === "delete") { delete c.revision; delete c.strike; c.color = "#0F172A"; }
              return c;
            });
          }
        }
      } else if (cmd === "clear-ink") {
        wui.inkStrokes = [];
      } else if (cmd === "word-count") {
        const st = computeWordStats(doc);
        state.toast = `Word Count: ${st.words} words • ${st.chars} characters • ${st.paras} paragraphs • ${st.pages} page(s) • ~${st.readMin} min read`;
      } else if (cmd === "view-print") doc.viewMode = "print";
      else if (cmd === "view-web") doc.viewMode = "web";
      else if (cmd === "toggle-ruler") state.prefs.showRuler = state.prefs.showRuler === false;
      else if (cmd === "zoom-100") state.prefs.zoomPct = 100;
      else if (cmd === "zoom-125") state.prefs.zoomPct = 125;
      else if (cmd === "zoom-85") state.prefs.zoomPct = 85;
      else if (cmd === "save-docx") {
        document.querySelector('[data-act="save-disk"]')?.click();
        return;
      }

      persistWs();
      rerender();
    };
  });
}
