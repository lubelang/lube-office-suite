// ui/ppt_view.js - Complete Microsoft PowerPoint (.pptx) 16:9 DrawingML Studio, Themes, Morph Transitions, Animation Pane, Slide Sorter & Presenter View
import { ICONS } from "./icons.js";

function esc(s) {
  return String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

export const PPT_THEMES = [
  { id: "executive_midnight", name: "Executive Midnight", bg: "linear-gradient(135deg, #0F172A 0%, #1E3A8A 60%, #0F766E 100%)", fg: "#F8FAFC", card: "#1E293B", accent: "#3B82F6" },
  { id: "fluent_azure", name: "Fluent Azure", bg: "linear-gradient(135deg, #1E3A8A 0%, #2563EB 100%)", fg: "#FFFFFF", card: "#172554", accent: "#60A5FA" },
  { id: "emerald_growth", name: "Emerald Growth", bg: "linear-gradient(135deg, #064E3B 0%, #0F172A 100%)", fg: "#ECFDF5", card: "#065F46", accent: "#34D399" },
  { id: "crimson_keynote", name: "Crimson Keynote", bg: "linear-gradient(135deg, #450A0A 0%, #1E1B4B 100%)", fg: "#FEF2F2", card: "#7F1D1D", accent: "#F97316" },
  { id: "nordic_light", name: "Nordic Light", bg: "linear-gradient(135deg, #FFFFFF 0%, #EFF6FF 100%)", fg: "#0F172A", card: "#DBEAFE", accent: "#1D4ED8" },
  { id: "violet_velvet", name: "Violet Velvet", bg: "linear-gradient(135deg, #2E1065 0%, #0F172A 100%)", fg: "#F5F3FF", card: "#4C1D95", accent: "#A78BFA" }
];

export function ensurePptUiState(state) {
  if (!state.pptUi) {
    state.pptUi = {
      selectedElId: "e2",
      editingElId: "",
      viewMode: "normal", // normal | sorter | presenter | slideshow
      showAnimPane: false,
      showDesignerPane: false,
      laserPos: null,
      elapsedSec: 142
    };
  }
  return state.pptUi;
}

function renderSlideChartSvg(el) {
  const cats = el.categories || [];
  const series = el.series || [];
  let maxV = 10;
  series.forEach((s) => (s.values || []).forEach((v) => { if (Number(v) > maxV) maxV = Number(v); }));
  maxV = Math.ceil(maxV * 1.15);

  const w = el.w || 480, h = el.h || 300;
  const padL = 48, padR = 16, padT = 38, padB = 32;
  const pw = w - padL - padR, ph = h - padT - padB;
  const gw = pw / Math.max(1, cats.length);
  const bw = Math.min(34, (gw * 0.68) / Math.max(1, series.length));

  let grid = "";
  for (let i = 0; i <= 4; i++) {
    const y = padT + ph - (i / 4) * ph;
    grid += `<line x1="${padL}" y1="${y}" x2="${w - padR}" y2="${y}" stroke="rgba(148,163,184,0.22)" stroke-dasharray="3,3"/>`;
    grid += `<text x="${padL - 7}" y="${y + 4}" text-anchor="end" font-size="10" fill="#94A3B8">$${Math.round((i / 4) * maxV)}M</text>`;
  }

  let bars = "";
  cats.forEach((cat, ci) => {
    const gx = padL + ci * gw + gw * 0.16;
    series.forEach((s, si) => {
      const v = Number((s.values || [])[ci] || 0);
      const bh = (v / maxV) * ph;
      const bx = gx + si * (bw + 5);
      const by = padT + ph - bh;
      bars += `<rect x="${bx}" y="${by}" width="${bw}" height="${bh}" rx="4" fill="${s.color || "#3B82F6"}"/>`;
      bars += `<text x="${bx + bw / 2}" y="${by - 5}" text-anchor="middle" font-size="10" font-weight="700" fill="#E2E8F0">${v}</text>`;
    });
    bars += `<text x="${padL + ci * gw + gw / 2}" y="${h - 10}" text-anchor="middle" font-size="11" font-weight="600" fill="#CBD5E1">${esc(cat)}</text>`;
  });

  return `
    <svg viewBox="0 0 ${w} ${h}" width="100%" height="100%" style="background:rgba(15,23,42,0.72);border-radius:12px;border:1px solid rgba(59,130,246,0.35)">
      <text x="16" y="23" font-size="13" font-weight="700" fill="#F8FAFC">${esc(el.title || "Chart")}</text>
      ${grid}
      ${bars}
    </svg>
  `;
}

export function renderSlideElementsHtml(slide, pui, interactive = true) {
  return (slide.elements || []).map((el) => {
    const isSel = interactive && pui.selectedElId === el.id;
    const isEdit = interactive && pui.editingElId === el.id;
    const baseStyle = `left:${el.x}px;top:${el.y}px;width:${el.w}px;height:${el.h}px;`;

    let body = "";
    if (el.type === "chart") {
      body = renderSlideChartSvg(el);
    } else if (el.type === "table") {
      const rows = el.rows || [];
      body = `
        <table class="ppt-el-table">
          <tbody>
            ${rows.map((r, ri) => `
              <tr>${r.map((c) => `<td class="${ri === 0 ? "hdr" : ""}">${esc(c)}</td>`).join("")}</tr>
            `).join("")}
          </tbody>
        </table>
      `;
    } else if (el.type === "smartart") {
      const steps = el.steps || [];
      body = `
        <div class="ppt-smartart-flow">
          ${steps.map((s, idx) => `
            <div class="sa-chevron">
              <span class="sa-num">${idx + 1}</span>
              <span>${esc(s)}</span>
            </div>
          `).join(`<span class="sa-arrow">➜</span>`)}
        </div>
      `;
    } else {
      const radius = el.shape === "ellipse" ? "50%" : (el.shape === "roundRect" ? "14px" : "4px");
      const bg = el.fill && el.fill !== "none" ? el.fill : "transparent";
      const bdr = el.stroke && el.stroke !== "none" ? `2px solid ${el.stroke}` : "none";
      const lines = esc(el.text || "").replace(/\n/g, "<br/>");
      body = `
        <div class="ppt-shape-box"
             ${isEdit ? 'contenteditable="true"' : ""}
             data-ppt-edit="${el.id}"
             style="border-radius:${radius};background:${bg};border:${bdr};color:${el.color || "#F8FAFC"};font-size:${el.fontSize || 18}px;font-weight:${el.bold ? 700 : 400};text-align:${el.align || "left"};justify-content:${el.align === "center" ? "center" : "flex-start"}">
          <div>${lines}</div>
        </div>
      `;
    }

    return `
      <div class="ppt-el ${isSel ? "selected" : ""}" data-el-id="${el.id}" style="${baseStyle}">
        ${body}
        ${isSel ? `
          <span class="ppt-handle tl"></span><span class="ppt-handle tr"></span>
          <span class="ppt-handle bl"></span><span class="ppt-handle br" data-resize-el="${el.id}"></span>
        ` : ""}
      </div>
    `;
  }).join("");
}

function renderPptRibbon(pres, slide, state, pui) {
  const curTab = state.ribbonTab.powerpoint || "Home";
  const tabs = ["Home", "Insert", "Draw", "Design", "Transitions", "Animations", "Slide Show", "Review", "View"];
  const trType = slide?.transition?.type || "fade";

  let controls = "";
  if (curTab === "Home") {
    controls = `
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall" data-pcmd="save-pptx">${ICONS.save}<span>Save .pptx</span></button>
          <button class="rb-btn tall" data-pcmd="new-slide">${ICONS.plus}<span>New Slide</span></button>
          <button class="rb-btn tall" data-pcmd="dup-slide">❐<span>Duplicate</span></button>
        </div>
        <div class="rg-label">Slides</div>
      </div>
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn" data-pcmd="font-up">A▲</button>
          <button class="rb-btn" data-pcmd="font-down">A▼</button>
          <button class="rb-btn" data-pcmd="toggle-bold"><strong>B</strong></button>
          <button class="rb-btn" data-pcmd="align-left">⇤</button>
          <button class="rb-btn" data-pcmd="align-center">⇔</button>
        </div>
        <div class="rg-label">Typography</div>
      </div>
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall" data-pcmd="add-text">T<span>Text Box</span></button>
          <button class="rb-btn tall" data-pcmd="add-shape">▣<span>Shape</span></button>
          <button class="rb-btn tall" data-pcmd="add-smartart">❖<span>SmartArt</span></button>
          <button class="rb-btn tall" data-pcmd="center-el">✛<span>Center</span></button>
        </div>
        <div class="rg-label">DrawingML &amp; Arrange</div>
      </div>
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall" data-pcmd="view-presenter">🖥<span>Presenter View</span></button>
          <button class="rb-btn tall" data-pcmd="view-slideshow">${ICONS.play}<span>Present</span></button>
        </div>
        <div class="rg-label">Present</div>
      </div>
    `;
  } else if (curTab === "Insert") {
    controls = `
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall" data-pcmd="new-slide">${ICONS.plus}<span>New Slide</span></button>
          <button class="rb-btn tall" data-pcmd="add-text">T<span>Text Box</span></button>
          <button class="rb-btn tall" data-pcmd="add-shape">▣<span>Rounded Card</span></button>
          <button class="rb-btn tall" data-pcmd="add-ellipse">◯<span>Circle Badge</span></button>
          <button class="rb-btn tall" data-pcmd="add-table">${ICONS.table}<span>Table</span></button>
          <button class="rb-btn tall" data-pcmd="add-chart">${ICONS.chart}<span>Chart</span></button>
          <button class="rb-btn tall" data-pcmd="add-smartart">❖<span>SmartArt</span></button>
        </div>
        <div class="rg-label">Insert Slide Objects (ECMA-376 p:sp / a:tbl)</div>
      </div>
    `;
  } else if (curTab === "Design") {
    controls = `
      <div class="ribbon-group">
        <div class="rg-controls">
          ${PPT_THEMES.map((th) => `
            <button class="ppt-theme-swatch ${pres.themeId === th.id ? "active" : ""}" data-ptheme="${th.id}" style="background:${th.bg};color:${th.fg}">
              <span>${th.name}</span>
            </button>
          `).join("")}
        </div>
        <div class="rg-label">Microsoft Designer Themes (ppt/theme/theme1.xml)</div>
      </div>
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall ${pui.showDesignerPane ? "active" : ""}" data-pcmd="toggle-designer">${ICONS.copilot}<span>Designer Ideas</span></button>
        </div>
        <div class="rg-label">Designer</div>
      </div>
    `;
  } else if (curTab === "Transitions") {
    const trs = ["none", "fade", "push", "wipe", "split", "morph", "zoom"];
    controls = `
      <div class="ribbon-group">
        <div class="rg-controls">
          ${trs.map((t) => `<button class="rb-btn tall ${trType === t ? "active" : ""}" data-ptrans="${t}">✨<span>${t.toUpperCase()}</span></button>`).join("")}
          <button class="rb-btn tall" data-pcmd="apply-trans-all">✓<span>Apply To All</span></button>
        </div>
        <div class="rg-label">Slide Transitions (Morph &amp; Motion Interpolation)</div>
      </div>
    `;
  } else if (curTab === "Animations") {
    const anims = ["none", "fade", "fly-in", "zoom", "bounce"];
    controls = `
      <div class="ribbon-group">
        <div class="rg-controls">
          ${anims.map((a) => `<button class="rb-btn tall" data-panim="${a}">★<span>${a}</span></button>`).join("")}
          <button class="rb-btn tall ${pui.showAnimPane ? "active" : ""}" data-pcmd="toggle-anim-pane">☰<span>Animation Pane</span></button>
        </div>
        <div class="rg-label">Object Entrance &amp; Emphasis Animations</div>
      </div>
    `;
  } else {
    controls = `
      <div class="ribbon-group">
        <div class="rg-controls">
          <button class="rb-btn tall ${pui.viewMode === "normal" ? "active" : ""}" data-pcmd="view-normal">▣<span>Normal</span></button>
          <button class="rb-btn tall ${pui.viewMode === "sorter" ? "active" : ""}" data-pcmd="view-sorter">⊞<span>Slide Sorter</span></button>
          <button class="rb-btn tall ${pui.viewMode === "presenter" ? "active" : ""}" data-pcmd="view-presenter">🖥<span>Presenter View</span></button>
          <button class="rb-btn tall ${pui.viewMode === "slideshow" ? "active" : ""}" data-pcmd="view-slideshow">${ICONS.play}<span>From Current Slide</span></button>
        </div>
        <div class="rg-label">Presentation Views</div>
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

export function renderPptWorkspace(pres, state) {
  const pui = ensurePptUiState(state);
  const slides = pres.slides || [];
  const sIdx = Math.min(slides.length - 1, Math.max(0, pres.activeSlide || 0));
  const slide = slides[sIdx] || { id: "s1", bg: "#0F172A", elements: [], notes: "" };
  const nextSlide = slides[sIdx + 1] || null;

  if (pui.viewMode === "presenter") {
    return `
      ${renderPptRibbon(pres, slide, state, pui)}
      <div class="ppt-presenter-view">
        <div class="pv-left">
          <div class="pv-topbar">
            <span class="pv-timer">⏱ 00:02:22  •  LIVE PRESENTER VIEW</span>
            <div class="pv-nav-btns">
              <button class="rb-btn" data-pcmd="prev-slide">◀ Prev</button>
              <span>Slide ${sIdx + 1} of ${slides.length}</span>
              <button class="rb-btn" data-pcmd="next-slide">Next ▶</button>
              <button class="hero-btn ppt" data-pcmd="view-normal">End Show</button>
            </div>
          </div>
          <div class="pv-current-stage-wrap">
            <div class="ppt-slide-canvas" style="background:${slide.bg};transform:scale(0.68);transform-origin:top left">
              ${renderSlideElementsHtml(slide, pui, false)}
            </div>
          </div>
        </div>
        <div class="pv-right">
          <div class="pv-next-card">
            <div class="pv-lbl">NEXT SLIDE ${nextSlide ? `(${sIdx + 2} of ${slides.length})` : "(END OF DECK)"}</div>
            ${nextSlide ? `
              <div class="pv-next-box">
                <div class="ppt-slide-canvas" style="background:${nextSlide.bg};transform:scale(0.34);transform-origin:top left">
                  ${renderSlideElementsHtml(nextSlide, pui, false)}
                </div>
              </div>
            ` : `<div class="pv-end-msg">End of Presentation</div>`}
          </div>
          <div class="pv-notes-card">
            <div class="pv-lbl">SPEAKER NOTES (ppt/notesSlides/notesSlide${sIdx + 1}.xml)</div>
            <div class="pv-notes-body">${esc(slide.notes || "No speaker notes for this slide.")}</div>
          </div>
        </div>
      </div>
    `;
  }

  if (pui.viewMode === "sorter") {
    return `
      ${renderPptRibbon(pres, slide, state, pui)}
      <div class="ppt-sorter-grid">
        ${slides.map((s, idx) => `
          <div class="ppt-sorter-card ${idx === sIdx ? "active" : ""}" data-select-slide="${idx}">
            <div class="psc-stage-wrap">
              <div class="ppt-slide-canvas" style="background:${s.bg};transform:scale(0.35);transform-origin:top left">
                ${renderSlideElementsHtml(s, pui, false)}
              </div>
            </div>
            <div class="psc-foot">
              <strong>Slide ${idx + 1}</strong>
              <span>✨ ${(s.transition?.type || "fade").toUpperCase()}</span>
            </div>
          </div>
        `).join("")}
      </div>
    `;
  }

  return `
    ${renderPptRibbon(pres, slide, state, pui)}
    <div class="ppt-main-split">
      <aside class="ppt-filmstrip">
        ${slides.map((s, idx) => `
          <div class="ppt-thumb-row ${idx === sIdx ? "active" : ""}" data-select-slide="${idx}">
            <div class="ppt-thumb-num">
              <span>${idx + 1}</span>
              <small>★</small>
            </div>
            <div class="ppt-thumb-frame">
              <div class="ppt-slide-canvas" style="background:${s.bg};transform:scale(0.168);transform-origin:top left;pointer-events:none">
                ${renderSlideElementsHtml(s, pui, false)}
              </div>
            </div>
          </div>
        `).join("")}
      </aside>

      <div class="ppt-center-col">
        <div class="ppt-stage-viewport">
          <div class="ppt-stage-scaler">
            <div class="ppt-slide-canvas" id="ppt-live-canvas" style="background:${slide.bg}">
              ${renderSlideElementsHtml(slide, pui, true)}
            </div>
          </div>
        </div>
        <div class="ppt-notes-bar">
          <span class="pnb-lbl">Speaker Notes:</span>
          <input id="ppt-notes-input" value="${esc(slide.notes || "")}" placeholder="Click to add speaker notes (saved to ppt/notesSlides)…" />
        </div>
      </div>

      ${pui.showAnimPane ? `
        <aside class="word-review-pane">
          <div class="wnav-header">
            <strong>★ Animation &amp; Transition Pane</strong>
            <button class="wnav-close" data-pcmd="toggle-anim-pane">✕</button>
          </div>
          <div class="ppt-anim-list">
            <div class="pa-trans-banner">Slide Transition: <strong>${(slide.transition?.type || "morph").toUpperCase()}</strong> (${slide.transition?.durationMs || 700} ms)</div>
            ${(slide.elements || []).map((el, i) => `
              <div class="pa-item ${pui.selectedElId === el.id ? "active" : ""}" data-el-pick="${el.id}">
                <span class="pa-step">${i + 1}</span>
                <div class="pa-meta">
                  <div class="pa-name">${esc((el.text || el.title || el.type).slice(0, 28))}</div>
                  <div class="pa-effect">Entrance: <strong>${el.anim || "fade"}</strong> • On Click</div>
                </div>
              </div>
            `).join("")}
          </div>
        </aside>
      ` : ""}
    </div>
  `;
}

export function bindPptEvents(root, pres, state, rerender, persistWs) {
  const pui = ensurePptUiState(state);
  const slides = pres.slides || [];
  const sIdx = Math.min(slides.length - 1, Math.max(0, pres.activeSlide || 0));
  const slide = slides[sIdx];
  if (!slide) return;

  root.querySelectorAll("[data-select-slide]").forEach((el) => {
    el.onclick = () => {
      pres.activeSlide = Number(el.dataset.selectSlide) || 0;
      if (pui.viewMode === "sorter") pui.viewMode = "normal";
      pui.editingElId = "";
      persistWs();
      rerender();
    };
  });

  root.querySelectorAll("[data-el-pick]").forEach((el) => {
    el.onclick = () => { pui.selectedElId = el.dataset.elPick; rerender(); };
  });

  const canvas = root.querySelector("#ppt-live-canvas");
  if (canvas) {
    root.querySelectorAll("[data-el-id]").forEach((box) => {
      box.onmousedown = (e) => {
        if (pui.editingElId === box.dataset.elId) return;
        e.stopPropagation();
        const elId = box.dataset.elId;
        pui.selectedElId = elId;
        const targetEl = (slide.elements || []).find((x) => x.id === elId);
        if (!targetEl) return;

        const isResize = Boolean(e.target.dataset.resizeEl);
        const startX = e.clientX, startY = e.clientY;
        const origX = targetEl.x, origY = targetEl.y, origW = targetEl.w, origH = targetEl.h;
        let moved = false;

        const onMove = (me) => {
          const dx = Math.round((me.clientX - startX) / 0.86);
          const dy = Math.round((me.clientY - startY) / 0.86);
          if (Math.abs(dx) > 2 || Math.abs(dy) > 2) moved = true;
          if (isResize) {
            targetEl.w = Math.max(60, origW + dx);
            targetEl.h = Math.max(36, origH + dy);
            box.style.width = `${targetEl.w}px`;
            box.style.height = `${targetEl.h}px`;
          } else {
            targetEl.x = origX + dx;
            targetEl.y = origY + dy;
            box.style.left = `${targetEl.x}px`;
            box.style.top = `${targetEl.y}px`;
          }
        };
        const onUp = () => {
          window.removeEventListener("mousemove", onMove);
          window.removeEventListener("mouseup", onUp);
          if (moved) persistWs();
          rerender();
        };
        window.addEventListener("mousemove", onMove);
        window.addEventListener("mouseup", onUp);
      };

      box.ondblclick = (e) => {
        e.stopPropagation();
        pui.selectedElId = box.dataset.elId;
        pui.editingElId = box.dataset.elId;
        rerender();
        root.querySelector(`[data-ppt-edit="${box.dataset.elId}"]`)?.focus();
      };
    });

    root.querySelectorAll("[data-ppt-edit]").forEach((ed) => {
      if (ed.getAttribute("contenteditable") === "true") {
        ed.onblur = () => {
          const targetEl = (slide.elements || []).find((x) => x.id === ed.dataset.pptEdit);
          if (targetEl) {
            targetEl.text = ed.innerText.replace(/\r/g, "");
            persistWs();
          }
          pui.editingElId = "";
          rerender();
        };
      }
    });
  }

  const notesInp = root.querySelector("#ppt-notes-input");
  if (notesInp) {
    notesInp.onchange = () => {
      slide.notes = notesInp.value;
      persistWs();
    };
  }

  root.querySelectorAll("[data-ptheme]").forEach((btn) => {
    btn.onclick = () => {
      const th = PPT_THEMES.find((x) => x.id === btn.dataset.ptheme);
      if (th) {
        pres.themeId = th.id;
        (pres.slides || []).forEach((s) => { s.bg = th.bg; });
        persistWs();
        rerender();
      }
    };
  });

  root.querySelectorAll("[data-ptrans]").forEach((btn) => {
    btn.onclick = () => {
      slide.transition = { type: btn.dataset.ptrans, durationMs: 700 };
      persistWs();
      rerender();
    };
  });

  root.querySelectorAll("[data-panim]").forEach((btn) => {
    btn.onclick = () => {
      const el = (slide.elements || []).find((x) => x.id === pui.selectedElId);
      if (el) { el.anim = btn.dataset.panim; pui.showAnimPane = true; persistWs(); rerender(); }
    };
  });

  root.querySelectorAll("[data-pcmd]").forEach((btn) => {
    btn.onclick = () => {
      const cmd = btn.dataset.pcmd;
      const selEl = (slide.elements || []).find((x) => x.id === pui.selectedElId);

      if (cmd === "new-slide") {
        slides.push({
          id: "sld_" + Date.now(),
          layout: "content",
          bg: slide.bg,
          transition: { type: "morph", durationMs: 700 },
          notes: "Executive summary notes.",
          elements: [
            { id: "n1_" + Date.now(), type: "text", x: 64, y: 48, w: 830, h: 60, text: "New Executive Slide Title", fontSize: 34, bold: true, color: "#F8FAFC", align: "left", anim: "fade" },
            { id: "n2_" + Date.now(), type: "shape", shape: "roundRect", x: 64, y: 140, w: 830, h: 280, fill: "#1E293B", stroke: "#3B82F6", text: "• Double-click any card or text box to edit inline\n• Export 100% ECMA-376 .pptx with DrawingML coordinates", fontSize: 20, bold: false, color: "#E2E8F0", align: "left", anim: "fly-in" }
          ]
        });
        pres.activeSlide = slides.length - 1;
      } else if (cmd === "dup-slide") {
        const copy = JSON.parse(JSON.stringify(slide));
        copy.id = "sld_" + Date.now();
        slides.splice(sIdx + 1, 0, copy);
        pres.activeSlide = sIdx + 1;
      } else if (cmd === "font-up" && selEl) selEl.fontSize = (selEl.fontSize || 18) + 2;
      else if (cmd === "font-down" && selEl) selEl.fontSize = Math.max(10, (selEl.fontSize || 18) - 2);
      else if (cmd === "toggle-bold" && selEl) selEl.bold = !selEl.bold;
      else if (cmd === "align-left" && selEl) selEl.align = "left";
      else if (cmd === "align-center" && selEl) selEl.align = "center";
      else if (cmd === "center-el" && selEl) selEl.x = Math.round((960 - selEl.w) / 2);
      else if (cmd === "add-text") {
        slide.elements.push({ id: "el_" + Date.now(), type: "text", x: 140, y: 180, w: 420, h: 64, text: "Key Strategic Callout", fontSize: 26, bold: true, color: "#F8FAFC", align: "left", anim: "fade" });
      } else if (cmd === "add-shape" || cmd === "add-ellipse") {
        slide.elements.push({
          id: "el_" + Date.now(),
          type: "shape",
          shape: cmd === "add-ellipse" ? "ellipse" : "roundRect",
          x: 320, y: 210, w: 260, h: 120,
          fill: "#1D4ED8", stroke: "#93C5FD",
          text: "100% Native OOXML", fontSize: 18, bold: true, color: "#FFFFFF", align: "center", anim: "zoom"
        });
      } else if (cmd === "add-table") {
        slide.elements.push({
          id: "el_" + Date.now(),
          type: "table",
          x: 120, y: 180, w: 720, h: 180,
          rows: [["Metric", "Q3", "Q4"], ["ARR", "$33.6M", "$46.2M"], ["Margin", "49.6%", "53.7%"]],
          anim: "fade"
        });
      } else if (cmd === "add-chart") {
        slide.elements.push({
          id: "el_" + Date.now(),
          type: "chart",
          x: 180, y: 140, w: 520, h: 300,
          title: "Enterprise Expansion ($M)",
          categories: ["Q1", "Q2", "Q3", "Q4"],
          series: [{ name: "ARR", color: "#3B82F6", values: [18, 25, 34, 46] }],
          anim: "zoom"
        });
      } else if (cmd === "add-smartart") {
        slide.elements.push({
          id: "el_" + Date.now(),
          type: "smartart",
          x: 80, y: 410, w: 800, h: 80,
          steps: ["Design", "Compile C99", "Hot Reload", "Ship .pptx"],
          anim: "fly-in"
        });
      } else if (cmd === "apply-trans-all") {
        slides.forEach((s) => { s.transition = Object.assign({}, slide.transition); });
      } else if (cmd === "toggle-anim-pane") pui.showAnimPane = !pui.showAnimPane;
      else if (cmd === "view-normal") pui.viewMode = "normal";
      else if (cmd === "view-sorter") pui.viewMode = "sorter";
      else if (cmd === "view-presenter" || cmd === "view-slideshow") pui.viewMode = "presenter";
      else if (cmd === "prev-slide") pres.activeSlide = Math.max(0, sIdx - 1);
      else if (cmd === "next-slide") pres.activeSlide = Math.min(slides.length - 1, sIdx + 1);
      else if (cmd === "save-pptx") {
        document.querySelector('[data-act="save-disk"]')?.click();
        return;
      }

      persistWs();
      rerender();
    };
  });
}
