// ui/excel_view.js - Complete Microsoft Excel (.xlsx) Grid, Formula Bar, Sparklines, Data Bars, Live Charts, PivotTable, Goal Seek & Office Scripts
import { ICONS } from "./icons.js";
import {
  idxToCol, parseCellAddr, expandRangeAddrs, toNum, isNumLike,
  evaluateWorkbook, formatExcelValue, computeSelectionStats, generatePivotWorksheet
} from "./excel_engine.js";

function esc(s) {
  return String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

function getSelectionBounds(selStart, selEnd) {
  const a = parseCellAddr(selStart) || parseCellAddr("A1");
  const b = parseCellAddr(selEnd || selStart) || a;
  const r0 = Math.min(a.row, b.row), r1 = Math.max(a.row, b.row);
  const c0 = Math.min(a.col, b.col), c1 = Math.max(a.col, b.col);
  return { r0, r1, c0, c1, activeRow: a.row, activeCol: a.col, multi: r1 > r0 || c1 > c0 };
}

function formatSelectionLabel(selStart, selEnd) {
  const b = getSelectionBounds(selStart, selEnd);
  const tl = `${idxToCol(b.c0)}${b.r0 + 1}`;
  if (!b.multi) return tl;
  return `${tl}:${idxToCol(b.c1)}${b.r1 + 1}`;
}

function applyExcelSelectionDom(root, wb, state) {
  const xui = ensureExcelUiState(state);
  const sheet = (wb.sheets || [])[wb.activeSheet || 0];
  const bounds = getSelectionBounds(xui.selStart, xui.selEnd);

  root.querySelectorAll(".xl-autofill-dot").forEach((dot) => dot.remove());

  root.querySelectorAll("[data-cell]").forEach((td) => {
    const r = Number(td.dataset.r);
    const c = Number(td.dataset.c);
    const inRange = r >= bounds.r0 && r <= bounds.r1 && c >= bounds.c0 && c <= bounds.c1;
    const isActive = r === bounds.activeRow && c === bounds.activeCol;
    const isTop = inRange && r === bounds.r0;
    const isRight = inRange && c === bounds.c1;
    const isBottom = inRange && r === bounds.r1;
    const isLeft = inRange && c === bounds.c0;
    const isBr = inRange && r === bounds.r1 && c === bounds.c1;

    td.classList.toggle("in-range", inRange);
    td.classList.toggle("multi-range", inRange && bounds.multi);
    td.classList.toggle("active-cell", isActive);
    td.classList.toggle("sel-top", isTop);
    td.classList.toggle("sel-right", isRight);
    td.classList.toggle("sel-bottom", isBottom);
    td.classList.toggle("sel-left", isLeft);
    td.classList.toggle("sel-corner-br", isBr);

    if (isBr && !xui.editingCell) {
      const dot = document.createElement("span");
      dot.className = "xl-autofill-dot";
      td.appendChild(dot);
    }
  });

  root.querySelectorAll(".xl-col-hdr[data-col-hdr]").forEach((th) => {
    const c = Number(th.dataset.colHdr);
    th.classList.toggle("hdr-sel", c >= bounds.c0 && c <= bounds.c1);
  });
  root.querySelectorAll(".xl-row-hdr[data-row-hdr]").forEach((td) => {
    const r = Number(td.dataset.rowHdr);
    td.classList.toggle("hdr-sel", r >= bounds.r0 && r <= bounds.r1);
  });

  const nameBox = root.querySelector("#xl-name-box");
  if (nameBox && document.activeElement !== nameBox) {
    nameBox.value = formatSelectionLabel(xui.selStart, xui.selEnd);
  }
  const fInput = root.querySelector("#xl-formula-input");
  if (fInput && document.activeElement !== fInput && sheet) {
    const activeCell = (sheet.cells || {})[xui.selStart] || {};
    fInput.value = activeCell.f || (activeCell.v !== undefined ? String(activeCell.v) : "");
  }
  const statusEl = root.querySelector("#xl-status-summary");
  if (statusEl) {
    statusEl.textContent = getExcelStatusSummary(wb, state);
  }
}

export function ensureExcelUiState(state) {
  if (!state.excelUi) {
    state.excelUi = {
      selStart: "F4",
      selEnd: "F4",
      isDragging: false,
      editingCell: "",
      formulaDraft: "",
      showFormulas: false,
      showScriptDrawer: false,
      scriptCode: `// Office Script (JavaScriptCore Native Sandbox)\nfunction main(workbook) {\n  const sh = workbook.getActiveWorksheet();\n  sh.getRange("A14").setValue("Script Forecast Q1-27");\n  sh.getRange("B14").setValue(14250);\n  sh.getRange("B14").setBold(true);\n  console.log("Updated Forecast B14 =", sh.getRange("B14").getValue());\n}`,
      scriptLogs: [],
      showGoalSeekModal: false,
      gsTarget: "F8",
      gsGoal: "20000",
      gsVar: "E2",
      gsResult: ""
    };
  }
  return state.excelUi;
}

function renderSparklineSvg(sheet, sp) {
  const addrs = expandRangeAddrs(sp.range);
  const vals = addrs.map((a) => toNum((sheet.cells || {})[a]?.v));
  if (!vals.length) return "";
  const minV = Math.min(...vals, 0);
  const maxV = Math.max(...vals, 1);
  const span = Math.max(1e-6, maxV - minV);
  const w = 108, h = 20;

  if (sp.kind === "column") {
    const bw = Math.floor((w - 8) / vals.length) - 3;
    const bars = vals.map((v, i) => {
      const bh = Math.max(2, Math.round(((v - minV) / span) * (h - 4)));
      return `<rect x="${4 + i * (bw + 3)}" y="${h - 2 - bh}" width="${bw}" height="${bh}" rx="1.5" fill="${sp.color || "#F59E0B"}"/>`;
    }).join("");
    return `<svg viewBox="0 0 ${w} ${h}" width="${w}" height="${h}">${bars}</svg>`;
  }

  const pts = vals.map((v, i) => {
    const x = 5 + (i / Math.max(1, vals.length - 1)) * (w - 10);
    const y = h - 3 - ((v - minV) / span) * (h - 6);
    return `${x.toFixed(1)},${y.toFixed(1)}`;
  });
  const last = pts[pts.length - 1].split(",");
  return `<svg viewBox="0 0 ${w} ${h}" width="${w}" height="${h}">
    <polyline fill="none" stroke="${sp.color || "#3B82F6"}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" points="${pts.join(" ")}"/>
    <circle cx="${last[0]}" cy="${last[1]}" r="2.3" fill="${sp.color || "#3B82F6"}"/>
  </svg>`;
}

function renderExcelFloatingChart(sheet, ch) {
  const cats = expandRangeAddrs(ch.catRange).map((a) => String((sheet.cells || {})[a]?.v || a));
  const series = (ch.series || []).map((s) => ({
    name: s.name,
    color: s.color || "#2563EB",
    values: expandRangeAddrs(s.range).map((a) => toNum((sheet.cells || {})[a]?.v))
  }));
  let maxV = 10;
  series.forEach((s) => s.values.forEach((v) => { if (v > maxV) maxV = v; }));
  maxV = Math.ceil(maxV * 1.15);

  const w = ch.w || 560, h = ch.h || 235;
  const padL = 56, padR = 18, padT = 36, padB = 30;
  const pw = w - padL - padR, ph = h - padT - padB;
  const gw = pw / Math.max(1, cats.length);
  const bw = Math.min(30, (gw * 0.66) / Math.max(1, series.length));

  let grid = "";
  for (let i = 0; i <= 4; i++) {
    const y = padT + ph - (i / 4) * ph;
    const lbl = Math.round((i / 4) * maxV).toLocaleString("en-US");
    grid += `<line x1="${padL}" y1="${y}" x2="${w - padR}" y2="${y}" stroke="rgba(148,163,184,0.22)" stroke-dasharray="3,3"/>`;
    grid += `<text x="${padL - 7}" y="${y + 3.5}" text-anchor="end" font-size="9.5" fill="#94A3B8">$${lbl}</text>`;
  }

  let bars = "";
  if (ch.type === "line") {
    series.forEach((s) => {
      const pts = cats.map((_, ci) => {
        const x = padL + ci * gw + gw / 2;
        const y = padT + ph - ((s.values[ci] || 0) / maxV) * ph;
        return `${x.toFixed(1)},${y.toFixed(1)}`;
      });
      bars += `<polyline fill="none" stroke="${s.color}" stroke-width="2.5" points="${pts.join(" ")}"/>`;
      pts.forEach((p) => { const [px, py] = p.split(","); bars += `<circle cx="${px}" cy="${py}" r="3.5" fill="${s.color}"/>`; });
    });
    cats.forEach((cat, ci) => {
      bars += `<text x="${padL + ci * gw + gw / 2}" y="${h - 9}" text-anchor="middle" font-size="10" font-weight="600" fill="currentColor">${esc(cat)}</text>`;
    });
  } else {
    cats.forEach((cat, ci) => {
      const gx = padL + ci * gw + gw * 0.17;
      series.forEach((s, si) => {
        const v = s.values[ci] || 0;
        const bh = Math.max(1, (v / maxV) * ph);
        const bx = gx + si * (bw + 4);
        const by = padT + ph - bh;
        bars += `<rect x="${bx}" y="${by}" width="${bw}" height="${bh}" rx="3" fill="${s.color}"/>`;
      });
      bars += `<text x="${padL + ci * gw + gw / 2}" y="${h - 9}" text-anchor="middle" font-size="10" font-weight="600" fill="currentColor">${esc(cat)}</text>`;
    });
  }

  const leg = series.map((s, idx) =>
    `<g transform="translate(${w - 245 + idx * 120}, 15)"><rect width="9" height="9" rx="2" fill="${s.color}"/><text x="13" y="8" font-size="9.5" font-weight="600" fill="currentColor">${esc(s.name)}</text></g>`
  ).join("");

  return `
    <div class="xl-floating-chart" style="left:${ch.x || 24}px;top:${ch.y || 340}px;width:${w}px;height:${h}px">
      <svg viewBox="0 0 ${w} ${h}" width="${w}" height="${h}">
        <text x="16" y="21" font-size="12" font-weight="700" fill="currentColor">${esc(ch.title)}</text>
        ${leg}
        ${grid}
        ${bars}
      </svg>
    </div>
  `;
}

function buildCondFormatLookup(sheet) {
  const map = {};
  for (const cf of sheet.condFormats || []) {
    const addrs = expandRangeAddrs(cf.range);
    const nums = addrs.map((a) => toNum((sheet.cells || {})[a]?.v));
    const maxV = Math.max(...nums, 1);
    const minV = Math.min(...nums, 0);
    addrs.forEach((a) => {
      const v = toNum((sheet.cells || {})[a]?.v);
      if (cf.type === "dataBar") {
        map[a] = { kind: "dataBar", pct: Math.min(100, Math.max(4, Math.round((v / maxV) * 100))), color: cf.color || "#22C55E" };
      } else if (cf.type === "colorScale") {
        const ratio = (v - minV) / Math.max(1, maxV - minV);
        map[a] = { kind: "colorScale", alpha: (0.12 + ratio * 0.28).toFixed(2) };
      }
    });
  }
  return map;
}

function renderExcelRibbon(wb, sheet, state, xui) {
  const curTab = state.ribbonTab.excel || "Home";
  const tabs = ["Home", "Insert", "Page Layout", "Formulas", "Data", "Review", "View", "Automate"];

  let controls = "";
  if (curTab === "Home") {
    controls = `
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall" data-xcmd="save-xlsx">${ICONS.save}<span>Save .xlsx</span></button>
          <button class="rb-btn tall" data-xcmd="copy-cell">📋<span>Copy</span></button>
        </div>
        <div class="rg-label">Workbook</div>
      </div>
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn" data-xcmd="toggle-bold"><strong>B</strong></button>
          <button class="rb-btn" data-xcmd="toggle-italic"><em>I</em></button>
          <button class="rb-btn" data-xcmd="fill-green" title="Accent Fill">🎨 Fill</button>
          <button class="rb-btn" data-xcmd="align-left">⇤</button>
          <button class="rb-btn" data-xcmd="align-center">⇔</button>
          <button class="rb-btn" data-xcmd="align-right">⇥</button>
        </div>
        <div class="rg-label">Font &amp; Alignment</div>
      </div>
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn" data-xcmd="fmt-currency">$ Currency</button>
          <button class="rb-btn" data-xcmd="fmt-percent">% Percent</button>
          <button class="rb-btn" data-xcmd="fmt-comma">, Comma</button>
          <button class="rb-btn" data-xcmd="fmt-general">General</button>
        </div>
        <div class="rg-label">Number (numFmts)</div>
      </div>
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall" data-xcmd="add-databar">📊<span>Data Bars</span></button>
          <button class="rb-btn tall" data-xcmd="autosum">${ICONS.sigma}<span>AutoSum</span></button>
          <button class="rb-btn tall" data-xcmd="build-pivot">${ICONS.table}<span>PivotTable</span></button>
        </div>
        <div class="rg-label">Styles &amp; Analysis</div>
      </div>
    `;
  } else if (curTab === "Insert") {
    controls = `
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall" data-xcmd="build-pivot">${ICONS.table}<span>PivotTable</span></button>
          <button class="rb-btn tall" data-xcmd="chart-col">${ICONS.chart}<span>Column Chart</span></button>
          <button class="rb-btn tall" data-xcmd="chart-line">📈<span>Line Chart</span></button>
          <button class="rb-btn tall" data-xcmd="add-sparkline">⚡<span>Sparkline</span></button>
        </div>
        <div class="rg-label">PivotTables, Charts &amp; Sparklines</div>
      </div>
    `;
  } else if (curTab === "Formulas") {
    controls = `
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall" data-xcmd="autosum">${ICONS.sigma}<span>AutoSum</span></button>
          <button class="rb-btn" data-ins-fn="=NPV(0.09, B8:E8)">Financial (NPV/PMT/IRR)</button>
          <button class="rb-btn" data-ins-fn="=IF(F9>0.4, &quot;PASS&quot;, &quot;REVIEW&quot;)">Logical (IF/IFS)</button>
          <button class="rb-btn" data-ins-fn="=XLOOKUP(&quot;DL-104&quot;, A2:A8, F2:F8)">Lookup (XLOOKUP)</button>
          <button class="rb-btn" data-ins-fn="=STDEV.S(B4:E4)">Statistical (STDEV)</button>
        </div>
        <div class="rg-label">300+ Function Library</div>
      </div>
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall ${xui.showFormulas ? "active" : ""}" data-xcmd="toggle-show-formulas">${ICONS.fx}<span>Show Formulas</span></button>
          <button class="rb-btn tall" data-xcmd="recalc-now">↻<span>Calculate Now</span></button>
        </div>
        <div class="rg-label">Formula Auditing</div>
      </div>
    `;
  } else if (curTab === "Data") {
    controls = `
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall" data-xcmd="sort-asc">A↓Z<span>Sort Asc</span></button>
          <button class="rb-btn tall" data-xcmd="sort-desc">Z↓A<span>Sort Desc</span></button>
          <button class="rb-btn tall ${sheet.autoFilter ? "active" : ""}" data-xcmd="toggle-filter">${ICONS.filter}<span>AutoFilter</span></button>
        </div>
        <div class="rg-label">Sort &amp; Filter</div>
      </div>
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall ${xui.showGoalSeekModal ? "active" : ""}" data-xcmd="open-goalseek">🎯<span>What-If Goal Seek</span></button>
          <button class="rb-btn tall" data-xcmd="build-pivot">${ICONS.table}<span>Generate Pivot</span></button>
        </div>
        <div class="rg-label">Forecast &amp; Data Tools</div>
      </div>
    `;
  } else if (curTab === "Automate") {
    controls = `
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall ${xui.showScriptDrawer ? "active" : ""}" data-xcmd="toggle-scripts">⚙<span>Office Scripts IDE</span></button>
          <button class="rb-btn tall" data-xcmd="run-script">${ICONS.play}<span>Run Macro (JSC)</span></button>
        </div>
        <div class="rg-label">Native JavaScriptCore Office Scripts &amp; Macros</div>
      </div>
    `;
  } else {
    controls = `
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall ${sheet.freezeRow > 0 ? "active" : ""}" data-xcmd="toggle-freeze">❄<span>Freeze Top Row</span></button>
          <button class="rb-btn tall ${xui.showFormulas ? "active" : ""}" data-xcmd="toggle-show-formulas">${ICONS.fx}<span>Show Formulas</span></button>
          <button class="rb-btn tall" data-xcmd="add-sheet">${ICONS.plus}<span>New Worksheet</span></button>
        </div>
        <div class="rg-label">Sheet View &amp; Freeze Panes</div>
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

export function renderExcelWorkspace(wb, state) {
  evaluateWorkbook(wb);
  const xui = ensureExcelUiState(state);
  const sheets = wb.sheets || [];
  const sIdx = Math.min(sheets.length - 1, Math.max(0, wb.activeSheet || 0));
  const sheet = sheets[sIdx] || { name: "Sheet1", cells: {} };

  const activeCellObj = (sheet.cells || {})[xui.selStart] || {};
  const barValue = activeCellObj.f || (activeCellObj.v !== undefined ? String(activeCellObj.v) : "");

  const selBounds = getSelectionBounds(xui.selStart, xui.selEnd);
  const condMap = buildCondFormatLookup(sheet);
  const sparkMap = {};
  (sheet.sparklines || []).forEach((sp) => { sparkMap[sp.cell.toUpperCase()] = sp; });

  // Parse AutoFilter headers
  const filterCols = new Set();
  if (sheet.autoFilter) {
    const p = sheet.autoFilter.split(":");
    const a = parseCellAddr(p[0]), b = parseCellAddr(p[1] || p[0]);
    if (a && b) for (let c = a.col; c <= b.col; c++) filterCols.add(`${idxToCol(c)}${a.row + 1}`);
  }

  const totalCols = 11; // A..K
  const totalRows = 24;

  let colHeaders = `<th class="xl-corner" id="xl-select-all">◢</th>`;
  for (let c = 0; c < totalCols; c++) {
    const colL = idxToCol(c);
    const w = (sheet.colWidths || {})[colL] || 112;
    const hdrSel = c >= selBounds.c0 && c <= selBounds.c1;
    colHeaders += `<th class="xl-col-hdr ${hdrSel ? "hdr-sel" : ""}" data-col-hdr="${c}" style="width:${w}px;min-width:${w}px">${colL}</th>`;
  }

  let rowsHtml = "";
  for (let r = 1; r <= totalRows; r++) {
    const r0 = r - 1;
    const isFrozenBottom = sheet.freezeRow === r;
    const rowHdrSel = r0 >= selBounds.r0 && r0 <= selBounds.r1;
    let tds = `<td class="xl-row-hdr ${isFrozenBottom ? "frozen-row-border" : ""} ${rowHdrSel ? "hdr-sel" : ""}" data-row-hdr="${r0}">${r}</td>`;
    for (let c = 0; c < totalCols; c++) {
      const colL = idxToCol(c);
      const addr = `${colL}${r}`;
      const cell = (sheet.cells || {})[addr] || {};
      const isInRange = r0 >= selBounds.r0 && r0 <= selBounds.r1 && c >= selBounds.c0 && c <= selBounds.c1;
      const isActive = r0 === selBounds.activeRow && c === selBounds.activeCol;
      const isTop = isInRange && r0 === selBounds.r0;
      const isRight = isInRange && c === selBounds.c1;
      const isBottom = isInRange && r0 === selBounds.r1;
      const isLeft = isInRange && c === selBounds.c0;
      const isBrCorner = isInRange && r0 === selBounds.r1 && c === selBounds.c1;
      const cf = condMap[addr];
      const sp = sparkMap[addr];

      const st = [];
      if (cell.bg) st.push(`background:${cell.bg}`);
      else if (cf?.kind === "colorScale") st.push(`background:rgba(34,197,94,${cf.alpha})`);
      if (cell.fg) st.push(`color:${cell.fg}`);
      if (cell.b) st.push("font-weight:700");
      if (cell.i) st.push("font-style:italic");
      const align = cell.align || (isNumLike(cell.v) ? "right" : "left");
      st.push(`text-align:${align}`);

      let innerHtml = "";
      if (xui.editingCell === addr) {
        innerHtml = `<input class="xl-inline-editor" id="xl-cell-editor" value="${esc(barValue)}" />`;
      } else if (sp) {
        innerHtml = renderSparklineSvg(sheet, sp);
      } else if (xui.showFormulas && cell.f) {
        innerHtml = `<span class="xl-formula-pill">${esc(cell.f)}</span>`;
      } else {
        const disp = formatExcelValue(cell.v, cell.fmt);
        innerHtml = `${cf?.kind === "dataBar" ? `<span class="xl-databar" style="width:${cf.pct}%;background:${cf.color}"></span>` : ""}
                     <span class="xl-cell-txt">${esc(disp)}${filterCols.has(addr) ? `<span class="xl-filter-caret">▾</span>` : ""}</span>`;
      }

      const cls = [
        "xl-cell",
        isInRange ? "in-range" : "",
        isInRange && selBounds.multi ? "multi-range" : "",
        isActive ? "active-cell" : "",
        isTop ? "sel-top" : "",
        isRight ? "sel-right" : "",
        isBottom ? "sel-bottom" : "",
        isLeft ? "sel-left" : "",
        isBrCorner ? "sel-corner-br" : "",
        isFrozenBottom ? "frozen-row-border" : ""
      ].filter(Boolean).join(" ");

      tds += `<td class="${cls}" data-cell="${addr}" data-r="${r0}" data-c="${c}" style="${st.join(";")}">
                ${innerHtml}
                ${isBrCorner && !xui.editingCell ? `<span class="xl-autofill-dot"></span>` : ""}
              </td>`;
    }
    rowsHtml += `<tr>${tds}</tr>`;
  }

  const chartsHtml = (sheet.charts || []).map((ch) => renderExcelFloatingChart(sheet, ch)).join("");

  return `
    ${renderExcelRibbon(wb, sheet, state, xui)}
    <div class="xl-formula-bar">
      <input class="xl-name-box" id="xl-name-box" value="${formatSelectionLabel(xui.selStart, xui.selEnd)}" title="Name Box / Jump to Cell" />
      <div class="xl-fx-badge" title="Insert Function">${ICONS.fx}</div>
      <input class="xl-formula-input" id="xl-formula-input" placeholder="Enter value or Excel formula (e.g. =SUM(B2:E2), =VLOOKUP(...), =NPV(...))" value="${esc(barValue)}" />
    </div>

    <div class="xl-main-split">
      <div class="xl-grid-viewport" id="xl-grid-viewport" tabindex="0">
        <div class="xl-grid-canvas">
          <table class="xl-grid-table">
            <thead><tr>${colHeaders}</tr></thead>
            <tbody>${rowsHtml}</tbody>
          </table>
          ${chartsHtml}
        </div>
      </div>

      ${xui.showScriptDrawer ? `
        <aside class="xl-script-drawer">
          <div class="wnav-header">
            <strong>⚙ Office Scripts (JavaScriptCore)</strong>
            <button class="wnav-close" data-xcmd="toggle-scripts">✕</button>
          </div>
          <div class="xl-script-desc">Automate worksheets natively via macOS JavaScriptCore — zero Node.js required.</div>
          <textarea id="xl-script-editor" class="xl-script-textarea">${esc(xui.scriptCode)}</textarea>
          <div class="xl-script-actions">
            <button class="hero-btn excel" id="xl-run-script-btn">${ICONS.play} Run Office Script</button>
          </div>
          <div class="xl-script-console">
            <div class="xsc-title">Execution Console</div>
            ${(xui.scriptLogs || []).length ? xui.scriptLogs.map((l) => `<div class="xsc-line">&gt; ${esc(l)}</div>`).join("") : `<div class="xsc-dim">Ready to execute main(workbook)…</div>`}
          </div>
        </aside>
      ` : ""}
    </div>

    <div class="xl-sheet-tabs-bar">
      <button class="xl-add-sheet-btn" data-xcmd="add-sheet" title="Add Worksheet">${ICONS.plus}</button>
      ${sheets.map((s, idx) => `
        <button class="xl-sheet-tab ${idx === sIdx ? "active" : ""}" data-sheet-idx="${idx}" style="--tab-accent:${s.tabColor || "#16A34A"}">
          <span>${esc(s.name)}</span>
        </button>
      `).join("")}
      <div class="xl-tabs-meta">300+ Excel Functions • SharedStrings SST • Dynamic Array &amp; Goal Seek Ready</div>
    </div>

    ${xui.showGoalSeekModal ? `
      <div class="loffice-modal-backdrop">
        <div class="loffice-modal">
          <div class="lm-head">
            <strong>🎯 What-If Analysis — Goal Seek Solver</strong>
            <button class="wnav-close" data-xcmd="close-goalseek">✕</button>
          </div>
          <div class="lm-body">
            <label>Set Formula Cell: <input id="gs-target" value="${esc(xui.gsTarget)}" /></label>
            <label>To Target Value: <input id="gs-goal" value="${esc(xui.gsGoal)}" /></label>
            <label>By Changing Input Cell: <input id="gs-var" value="${esc(xui.gsVar)}" /></label>
            ${xui.gsResult ? `<div class="gs-result-banner">${esc(xui.gsResult)}</div>` : ""}
          </div>
          <div class="lm-foot">
            <button class="hero-btn excel" id="gs-solve-btn">Solve Numerically (Lube C99)</button>
            <button class="rb-btn" data-xcmd="close-goalseek">Close</button>
          </div>
        </div>
      </div>
    ` : ""}
  `;
}

export function getExcelStatusSummary(wb, state) {
  const xui = ensureExcelUiState(state);
  const sheet = (wb.sheets || [])[wb.activeSheet || 0];
  if (!sheet) return "Ready";
  const addrs = expandRangeAddrs(`${xui.selStart}:${xui.selEnd}`);
  const st = computeSelectionStats(sheet, addrs);
  if (st.numCount > 1) {
    return `Average: ${formatExcelValue(st.avg, "comma")}  •  Count: ${st.count}  •  Min: ${formatExcelValue(st.min, "comma")}  •  Max: ${formatExcelValue(st.max, "comma")}  •  Sum: ${formatExcelValue(st.sum, "currency")}`;
  }
  return `Cell ${xui.selStart}  •  Sheet ${(wb.activeSheet || 0) + 1} of ${(wb.sheets || []).length}  •  AutoRecalc`;
}

export function bindExcelEvents(root, wb, state, rerender, persistWs, rpc) {
  const xui = ensureExcelUiState(state);
  const sheets = wb.sheets || [];
  const sheet = sheets[wb.activeSheet || 0] || sheets[0];
  if (!sheet) return;

  const commitCellValue = (addr, rawStr) => {
    sheet.cells = sheet.cells || {};
    const cell = sheet.cells[addr] = sheet.cells[addr] || {};
    const trimmed = String(rawStr ?? "").trim();
    if (trimmed.startsWith("=")) {
      cell.f = trimmed;
    } else {
      delete cell.f;
      if (trimmed === "") cell.v = "";
      else if (isNumLike(trimmed)) cell.v = Number(trimmed);
      else cell.v = trimmed;
    }
    evaluateWorkbook(wb);
    wb.dirty = true;
    persistWs();
  };

  const clearSelectionRange = () => {
    const addrs = expandRangeAddrs(`${xui.selStart}:${xui.selEnd}`);
    sheet.cells = sheet.cells || {};
    addrs.forEach((a) => {
      if (sheet.cells[a]) {
        delete sheet.cells[a].f;
        sheet.cells[a].v = "";
      }
    });
    evaluateWorkbook(wb);
    wb.dirty = true;
    persistWs();
    rerender();
  };

  const copySelectionToClipboard = () => {
    const b = getSelectionBounds(xui.selStart, xui.selEnd);
    const lines = [];
    for (let r = b.r0 + 1; r <= b.r1 + 1; r++) {
      const cols = [];
      for (let c = b.c0; c <= b.c1; c++) {
        const cell = (sheet.cells || {})[`${idxToCol(c)}${r}`];
        cols.push(cell && cell.v !== undefined ? String(cell.v) : "");
      }
      lines.push(cols.join("\t"));
    }
    const tsv = lines.join("\n");
    try { navigator.clipboard?.writeText?.(tsv); } catch (_) {}
    state.toast = `Copied ${formatSelectionLabel(xui.selStart, xui.selEnd)}`;
    setTimeout(() => { state.toast = ""; rerender(); }, 1800);
    rerender();
  };

  const startInlineEdit = (seedText = null) => {
    xui.isDragging = false;
    xui.editingCell = xui.selStart;
    rerender();
    const ed = root.querySelector("#xl-cell-editor");
    if (ed) {
      ed.focus();
      if (seedText !== null) {
        ed.value = seedText;
        ed.setSelectionRange(seedText.length, seedText.length);
      } else {
        ed.select();
      }
    }
  };

  if (window.__xlCleanup) {
    window.__xlCleanup();
    window.__xlCleanup = null;
  }

  const viewport = root.querySelector("#xl-grid-viewport");

  root.querySelectorAll("[data-cell]").forEach((td) => {
    td.onmousedown = (e) => {
      if (e.button !== 0 || e.target.tagName === "INPUT") return;
      e.preventDefault();
      window.getSelection()?.removeAllRanges?.();
      const addr = td.dataset.cell;
      const prevEdit = root.querySelector("#xl-cell-editor");
      const wasEditingOther = Boolean(xui.editingCell && xui.editingCell !== addr);
      if (wasEditingOther) {
        if (prevEdit) commitCellValue(xui.editingCell, prevEdit.value);
        xui.editingCell = "";
      }
      if (e.shiftKey && xui.selStart) {
        xui.selEnd = addr;
      } else {
        xui.selStart = addr;
        xui.selEnd = addr;
      }
      xui.isDragging = true;
      if (wasEditingOther) {
        rerender();
        root.querySelector("#xl-grid-viewport")?.focus({ preventScroll: true });
      } else {
        applyExcelSelectionDom(root, wb, state);
        viewport?.focus({ preventScroll: true });
      }
    };
    td.ondblclick = (e) => {
      e.preventDefault();
      xui.isDragging = false;
      xui.selStart = xui.selEnd = td.dataset.cell;
      xui.editingCell = td.dataset.cell;
      rerender();
      const ed = root.querySelector("#xl-cell-editor");
      if (ed) { ed.focus(); ed.select(); }
    };
  });

  root.querySelectorAll(".xl-col-hdr[data-col-hdr]").forEach((th) => {
    th.onmousedown = (e) => {
      if (e.button !== 0) return;
      e.preventDefault();
      window.getSelection()?.removeAllRanges?.();
      const cIdx = Number(th.dataset.colHdr);
      const col = idxToCol(cIdx);
      if (e.shiftKey && xui.selStart) {
        xui.selEnd = `${col}24`;
      } else {
        xui.selStart = `${col}1`;
        xui.selEnd = `${col}24`;
      }
      applyExcelSelectionDom(root, wb, state);
      viewport?.focus({ preventScroll: true });
    };
  });
  root.querySelectorAll(".xl-row-hdr[data-row-hdr]").forEach((td) => {
    td.onmousedown = (e) => {
      if (e.button !== 0) return;
      e.preventDefault();
      window.getSelection()?.removeAllRanges?.();
      const rowNum = Number(td.dataset.rowHdr) + 1;
      if (e.shiftKey && xui.selStart) {
        xui.selEnd = `K${rowNum}`;
      } else {
        xui.selStart = `A${rowNum}`;
        xui.selEnd = `K${rowNum}`;
      }
      applyExcelSelectionDom(root, wb, state);
      viewport?.focus({ preventScroll: true });
    };
  });
  const cornerBtn = root.querySelector("#xl-select-all");
  if (cornerBtn) {
    cornerBtn.onmousedown = (e) => {
      if (e.button !== 0) return;
      e.preventDefault();
      window.getSelection()?.removeAllRanges?.();
      xui.selStart = "A1";
      xui.selEnd = "K24";
      applyExcelSelectionDom(root, wb, state);
    };
  }

  const onWindowMove = (e) => {
    if (!xui.isDragging) return;
    if ((e.buttons & 1) === 0) {
      xui.isDragging = false;
      return;
    }
    const targetTd = (e.target && typeof e.target.closest === "function" && e.target.closest("[data-cell]")) ||
      document.elementFromPoint(e.clientX, e.clientY)?.closest?.("[data-cell]");
    if (targetTd && root.contains(targetTd) && targetTd.dataset.cell !== xui.selEnd) {
      xui.selEnd = targetTd.dataset.cell;
      applyExcelSelectionDom(root, wb, state);
    }
  };
  const onWindowUp = () => {
    xui.isDragging = false;
  };
  const onGridKeyDown = (e) => {
    if (state.ws.activeApp !== "excel" || xui.editingCell) return;
    if (e.target && typeof e.target.closest === "function" && e.target.closest("input, textarea, select")) return;
    const moves = {
      ArrowUp: [0, -1],
      ArrowDown: [0, 1],
      ArrowLeft: [-1, 0],
      ArrowRight: [1, 0]
    };
    const delta = moves[e.key];
    if (delta) {
      e.preventDefault();
      const base = parseCellAddr(e.shiftKey ? (xui.selEnd || xui.selStart) : xui.selStart) || parseCellAddr("A1");
      const nc = Math.max(0, Math.min(10, base.col + delta[0]));
      const nr = Math.max(0, Math.min(23, base.row + delta[1]));
      const nextAddr = `${idxToCol(nc)}${nr + 1}`;
      if (e.shiftKey) xui.selEnd = nextAddr;
      else xui.selStart = xui.selEnd = nextAddr;
      applyExcelSelectionDom(root, wb, state);
      root.querySelector(`[data-cell="${nextAddr}"]`)?.scrollIntoView({ block: "nearest", inline: "nearest" });
      return;
    }
    if (e.key === "F2" || (e.key === "Enter" && document.activeElement === viewport)) {
      e.preventDefault();
      startInlineEdit();
      return;
    }
    if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "c") {
      e.preventDefault();
      copySelectionToClipboard();
      return;
    }
    if (e.key === "Delete" || e.key === "Backspace") {
      e.preventDefault();
      clearSelectionRange();
      return;
    }
    if (!e.metaKey && !e.ctrlKey && !e.altKey && e.key.length === 1 && document.activeElement === viewport) {
      e.preventDefault();
      startInlineEdit(e.key);
    }
  };
  const onSelectStart = (e) => {
    const t = e.target;
    if (t && typeof t.closest === "function" && !t.closest("input, textarea, [contenteditable='true']")) {
      if (root.contains(t) && t.closest("#xl-grid-viewport, .xl-grid-table")) {
        e.preventDefault();
      }
    }
  };
  document.addEventListener("selectstart", onSelectStart);
  window.addEventListener("mousemove", onWindowMove);
  window.addEventListener("mouseup", onWindowUp);
  window.addEventListener("blur", onWindowUp);
  if (viewport) viewport.addEventListener("keydown", onGridKeyDown);
  window.__xlCleanup = () => {
    document.removeEventListener("selectstart", onSelectStart);
    window.removeEventListener("mousemove", onWindowMove);
    window.removeEventListener("mouseup", onWindowUp);
    window.removeEventListener("blur", onWindowUp);
    if (viewport) viewport.removeEventListener("keydown", onGridKeyDown);
  };

  const inlineEd = root.querySelector("#xl-cell-editor");
  if (inlineEd) {
    inlineEd.onkeydown = (e) => {
      if (e.key === "Enter") {
        const cur = parseCellAddr(xui.editingCell);
        commitCellValue(xui.editingCell, inlineEd.value);
        xui.editingCell = "";
        if (cur) xui.selStart = xui.selEnd = `${cur.colStr}${cur.rowNum + 1}`;
        rerender();
      } else if (e.key === "Escape") {
        xui.editingCell = "";
        rerender();
      }
    };
    inlineEd.onblur = () => {
      if (xui.editingCell) {
        commitCellValue(xui.editingCell, inlineEd.value);
        xui.editingCell = "";
        rerender();
      }
    };
  }

  const fInput = root.querySelector("#xl-formula-input");
  if (fInput) {
    fInput.onkeydown = (e) => {
      if (e.key === "Enter") {
        commitCellValue(xui.selStart, fInput.value);
        rerender();
      }
    };
  }

  const nameBox = root.querySelector("#xl-name-box");
  if (nameBox) {
    nameBox.onkeydown = (e) => {
      if (e.key === "Enter") {
        const v = nameBox.value.trim().toUpperCase();
        if (v.includes(":")) {
          const [a, b] = v.split(":");
          if (parseCellAddr(a) && parseCellAddr(b)) { xui.selStart = a; xui.selEnd = b; rerender(); }
        } else if (parseCellAddr(v)) {
          xui.selStart = xui.selEnd = v;
          rerender();
        }
      }
    };
  }

  root.querySelectorAll("[data-sheet-idx]").forEach((btn) => {
    btn.onclick = () => {
      wb.activeSheet = Number(btn.dataset.sheetIdx) || 0;
      xui.selStart = xui.selEnd = "A1";
      persistWs();
      rerender();
    };
  });

  root.querySelectorAll("[data-ins-fn]").forEach((btn) => {
    btn.onclick = () => {
      commitCellValue(xui.selStart, btn.dataset.insFn);
      rerender();
    };
  });

  const runScriptExec = async () => {
    const ta = root.querySelector("#xl-script-editor");
    if (ta) xui.scriptCode = ta.value;
    const res = await rpc("excel.runScript", { script: xui.scriptCode, workbook: wb });
    if (res && res.ok && res.state && res.state.sheets) {
      wb.sheets = res.state.sheets;
      evaluateWorkbook(wb);
      xui.scriptLogs = res.logs || ["Script executed successfully."];
      persistWs();
    } else {
      xui.scriptLogs = [res?.error || "Script execution failed"];
    }
    rerender();
  };

  const runBtn = root.querySelector("#xl-run-script-btn");
  if (runBtn) runBtn.onclick = runScriptExec;

  const gsSolve = root.querySelector("#gs-solve-btn");
  if (gsSolve) {
    gsSolve.onclick = async () => {
      xui.gsTarget = root.querySelector("#gs-target").value.trim().toUpperCase();
      xui.gsGoal = root.querySelector("#gs-goal").value.trim();
      xui.gsVar = root.querySelector("#gs-var").value.trim().toUpperCase();
      const res = await rpc("excel.goalSeek", {
        workbook: wb,
        sheetIndex: wb.activeSheet || 0,
        targetCell: xui.gsTarget,
        goalValue: Number(xui.gsGoal) || 0,
        variableCell: xui.gsVar
      });
      if (res && res.ok && res.workbook) {
        wb.sheets = res.workbook.sheets;
        evaluateWorkbook(wb);
        xui.gsResult = `Converged! Input ${res.variableCell} = ${formatExcelValue(res.solvedValue, "currency")} → ${res.targetCell} = ${formatExcelValue(res.achievedValue, "currency")}`;
        persistWs();
        rerender();
      }
    };
  }

  root.querySelectorAll("[data-xcmd]").forEach((btn) => {
    btn.onclick = () => {
      const cmd = btn.dataset.xcmd;
      const addrs = expandRangeAddrs(`${xui.selStart}:${xui.selEnd}`);
      const eachSel = (fn) => addrs.forEach((a) => { sheet.cells[a] = sheet.cells[a] || { v: "" }; fn(sheet.cells[a]); });

      if (cmd === "copy-cell") {
        copySelectionToClipboard();
        return;
      } else if (cmd === "toggle-bold") eachSel((c) => { c.b = !c.b; });
      else if (cmd === "toggle-italic") eachSel((c) => { c.i = !c.i; });
      else if (cmd === "fill-green") eachSel((c) => { c.bg = c.bg ? "" : "#DCFCE7"; c.fg = c.bg ? "#14532D" : ""; });
      else if (cmd === "align-left") eachSel((c) => { c.align = "left"; });
      else if (cmd === "align-center") eachSel((c) => { c.align = "center"; });
      else if (cmd === "align-right") eachSel((c) => { c.align = "right"; });
      else if (cmd === "fmt-currency") eachSel((c) => { c.fmt = "currency"; });
      else if (cmd === "fmt-percent") eachSel((c) => { c.fmt = "percent"; });
      else if (cmd === "fmt-comma") eachSel((c) => { c.fmt = "comma"; });
      else if (cmd === "fmt-general") eachSel((c) => { delete c.fmt; });
      else if (cmd === "add-databar") {
        sheet.condFormats = sheet.condFormats || [];
        sheet.condFormats.push({ range: `${xui.selStart}:${xui.selEnd}`, type: "dataBar", color: "#3B82F6" });
      } else if (cmd === "autosum") {
        const p = parseCellAddr(xui.selStart);
        if (p && p.rowNum > 2) commitCellValue(xui.selStart, `=SUM(${p.colStr}2:${p.colStr}${p.rowNum - 1})`);
      } else if (cmd === "build-pivot") {
        wb.sheets = (wb.sheets || []).filter((s) => s.name !== "Pivot Analysis");
        wb.sheets.push(generatePivotWorksheet(wb));
        wb.activeSheet = wb.sheets.length - 1;
        xui.selStart = xui.selEnd = "E4";
      } else if (cmd === "chart-col" || cmd === "chart-line") {
        sheet.charts = sheet.charts || [];
        if (sheet.charts.length > 0) sheet.charts[0].type = cmd === "chart-line" ? "line" : "column";
      } else if (cmd === "add-sparkline") {
        sheet.sparklines = sheet.sparklines || [];
        sheet.sparklines.push({ cell: xui.selStart, range: "B4:E4", kind: "line", color: "#3B82F6" });
      } else if (cmd === "toggle-show-formulas") xui.showFormulas = !xui.showFormulas;
      else if (cmd === "recalc-now") evaluateWorkbook(wb);
      else if (cmd === "toggle-filter") sheet.autoFilter = sheet.autoFilter ? "" : "A1:G8";
      else if (cmd === "sort-asc" || cmd === "sort-desc") {
        const asc = cmd === "sort-asc";
        const p = parseCellAddr(xui.selStart) || { colStr: "F" };
        const rows = [];
        for (let r = 2; r <= 8; r++) {
          const snap = {};
          for (let c = 0; c < 8; c++) { const cl = idxToCol(c); if (sheet.cells[`${cl}${r}`]) snap[cl] = Object.assign({}, sheet.cells[`${cl}${r}`]); }
          if (Object.keys(snap).length) rows.push(snap);
        }
        rows.sort((a, b) => {
          const va = a[p.colStr]?.v ?? "", vb = b[p.colStr]?.v ?? "";
          const cmp = (isNumLike(va) && isNumLike(vb)) ? (Number(va) - Number(vb)) : String(va).localeCompare(String(vb));
          return asc ? cmp : -cmp;
        });
        rows.forEach((snap, idx) => {
          for (let c = 0; c < 8; c++) { const cl = idxToCol(c); if (snap[cl]) sheet.cells[`${cl}${idx + 2}`] = snap[cl]; }
        });
        evaluateWorkbook(wb);
      } else if (cmd === "open-goalseek") xui.showGoalSeekModal = true;
      else if (cmd === "close-goalseek") { xui.showGoalSeekModal = false; xui.gsResult = ""; }
      else if (cmd === "toggle-scripts") xui.showScriptDrawer = !xui.showScriptDrawer;
      else if (cmd === "run-script") { xui.showScriptDrawer = true; runScriptExec(); return; }
      else if (cmd === "toggle-freeze") sheet.freezeRow = sheet.freezeRow ? 0 : 1;
      else if (cmd === "add-sheet") {
        wb.sheets.push({
          id: "sh_" + Date.now(),
          name: `Sheet${wb.sheets.length + 1}`,
          tabColor: "#3B82F6",
          freezeRow: 1,
          freezeCol: 0,
          colWidths: {},
          cells: { A1: { v: "Metric", b: true }, B1: { v: "Value", b: true }, A2: { v: "Sample" }, B2: { v: 100 } }
        });
        wb.activeSheet = wb.sheets.length - 1;
      } else if (cmd === "save-xlsx") {
        document.querySelector('[data-act="save-disk"]')?.click();
        return;
      }

      persistWs();
      rerender();
    };
  });
}
