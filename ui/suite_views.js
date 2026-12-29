// ui/suite_views.js - Microsoft OneNote 3-Tier Notebooks, Microsoft Outlook Mail & .ics Calendar, and Unified M365 Copilot AI Assistant
import { ICONS } from "./icons.js";

function esc(s) {
  return String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

/* =========================================================================
 * 1. Microsoft OneNote 3-Tier Digital Notebook
 * ========================================================================= */
export function renderOneNoteWorkspace(state) {
  const on = state.ws.onenote || { notebooks: [] };
  const nb = (on.notebooks || [])[0] || { id: "nb1", name: "Engineering", sections: [] };
  const sec = (nb.sections || []).find((s) => s.id === on.activeSectionId) || nb.sections[0] || { id: "s1", name: "General", pages: [] };
  const page = (sec.pages || []).find((p) => p.id === on.activePageId) || sec.pages[0] || { id: "p1", title: "Untitled Page", todos: [], body: "" };

  return `
    <div class="fluent-ribbon-wrap">
      <div class="fluent-ribbon-tabs">
        <button class="ribbon-tab-btn file-tab" data-switch-app="home">File</button>
        <button class="ribbon-tab-btn active">Home</button>
        <button class="ribbon-tab-btn">Insert</button>
        <button class="ribbon-tab-btn">Draw</button>
        <button class="ribbon-tab-btn">View</button>
      </div>
      <div class="fluent-ribbon-bar">
        <div class="ribbon-group">
          <div class="rg-controls">
            <button class="rb-btn tall" data-oncmd="add-section">${ICONS.plus}<span>New Section</span></button>
            <button class="rb-btn tall" data-oncmd="add-page">📄<span>New Page</span></button>
            <button class="rb-btn tall" data-oncmd="add-todo">☑<span>To-Do Tag</span></button>
          </div>
          <div class="rg-label">Notebook Structure &amp; Tags</div>
        </div>
        <div class="ribbon-group">
          <div class="rg-controls">
            <button class="rb-btn" data-oncmd="tag-arch">🏷 Architecture</button>
            <button class="rb-btn" data-oncmd="tag-important">★ Important</button>
          </div>
          <div class="rg-label">Categorize</div>
        </div>
      </div>
    </div>

    <div class="onenote-split">
      <aside class="on-sections-col">
        <div class="on-nb-header">📓 ${esc(nb.name)}</div>
        ${(nb.sections || []).map((s) => `
          <button class="on-sec-item ${s.id === sec.id ? "active" : ""}" data-on-sec="${s.id}">
            <span class="on-sec-dot" style="background:${s.color || "#8B5CF6"}"></span>
            <span>${esc(s.name)}</span>
          </button>
        `).join("")}
      </aside>

      <aside class="on-pages-col">
        <div class="on-col-hdr">Pages (${(sec.pages || []).length})</div>
        ${(sec.pages || []).map((p) => `
          <div class="on-page-item ${p.id === page.id ? "active" : ""}" data-on-page="${p.id}">
            <div class="onp-title">${esc(p.title)}</div>
            <div class="onp-date">${esc(p.updatedAt || "Today")}</div>
          </div>
        `).join("")}
      </aside>

      <section class="on-canvas-col">
        <div class="on-page-sheet">
          <input class="on-title-input" id="on-page-title" value="${esc(page.title)}" />
          <div class="on-meta-row">
            <span>${esc(page.updatedAt || "December 29, 2026")}</span>
            ${(page.tags || []).map((tg) => `<span class="on-tag-pill">${esc(tg)}</span>`).join("")}
          </div>

          <div class="on-todos-card">
            <div class="ont-hdr">Action Items &amp; Verification Checklist</div>
            ${(page.todos || []).map((td) => `
              <label class="on-todo-row">
                <input type="checkbox" ${td.done ? "checked" : ""} data-on-todo="${td.id}" />
                <span class="${td.done ? "done" : ""}">${esc(td.text)}</span>
              </label>
            `).join("")}
          </div>

          <textarea class="on-body-editor" id="on-page-body" placeholder="Type freeform notes anywhere on the canvas…">${esc(page.body || "")}</textarea>
        </div>
      </section>
    </div>
  `;
}

export function bindOneNoteEvents(root, state, rerender, persistWs) {
  const on = state.ws.onenote;
  if (!on || !on.notebooks?.length) return;
  const nb = on.notebooks[0];
  const sec = nb.sections.find((s) => s.id === on.activeSectionId) || nb.sections[0];
  const page = sec?.pages.find((p) => p.id === on.activePageId) || sec?.pages[0];

  root.querySelectorAll("[data-on-sec]").forEach((b) => {
    b.onclick = () => {
      on.activeSectionId = b.dataset.onSec;
      const ns = nb.sections.find((s) => s.id === on.activeSectionId);
      if (ns?.pages?.length) on.activePageId = ns.pages[0].id;
      persistWs();
      rerender();
    };
  });

  root.querySelectorAll("[data-on-page]").forEach((b) => {
    b.onclick = () => { on.activePageId = b.dataset.onPage; persistWs(); rerender(); };
  });

  root.querySelectorAll("[data-on-todo]").forEach((cb) => {
    cb.onchange = () => {
      const td = (page?.todos || []).find((t) => t.id === cb.dataset.onTodo);
      if (td) { td.done = cb.checked; persistWs(); rerender(); }
    };
  });

  const titleInp = root.querySelector("#on-page-title");
  if (titleInp && page) titleInp.onchange = () => { page.title = titleInp.value; persistWs(); rerender(); };

  const bodyTa = root.querySelector("#on-page-body");
  if (bodyTa && page) bodyTa.onchange = () => { page.body = bodyTa.value; persistWs(); };

  root.querySelectorAll("[data-oncmd]").forEach((btn) => {
    btn.onclick = () => {
      const cmd = btn.dataset.oncmd;
      if (cmd === "add-section") {
        const ns = { id: "sec_" + Date.now(), name: "New Section", color: "#3B82F6", pages: [{ id: "pg_" + Date.now(), title: "Quick Notes", updatedAt: "Just now", tags: ["Draft"], todos: [], body: "" }] };
        nb.sections.push(ns);
        on.activeSectionId = ns.id;
        on.activePageId = ns.pages[0].id;
      } else if (cmd === "add-page" && sec) {
        const np = { id: "pg_" + Date.now(), title: "Meeting Notes — FY2026", updatedAt: "Just now", tags: ["Notes"], todos: [{ id: "t_" + Date.now(), text: "Follow up on action item", done: false }], body: "" };
        sec.pages.push(np);
        on.activePageId = np.id;
      } else if (cmd === "add-todo" && page) {
        page.todos = page.todos || [];
        page.todos.push({ id: "td_" + Date.now(), text: "New engineering action item", done: false });
      } else if (cmd === "tag-important" && page) {
        page.tags = page.tags || [];
        if (!page.tags.includes("Important")) page.tags.push("Important");
      }
      persistWs();
      rerender();
    };
  });
}

/* =========================================================================
 * 2. Microsoft Outlook Mail (.eml) & Calendar (.ics)
 * ========================================================================= */
export function renderOutlookWorkspace(state) {
  const ol = state.ws.outlook || { subView: "mail", activeFolder: "inbox", mails: [], events: [] };
  const sub = ol.subView || "mail";
  const folder = ol.activeFolder || "inbox";
  const list = (ol.mails || []).filter((m) => folder === "flagged" ? m.flagged : m.folder === folder);
  const activeMail = list.find((m) => m.id === ol.selectedMailId) || list[0] || null;

  return `
    <div class="fluent-ribbon-wrap">
      <div class="fluent-ribbon-tabs">
        <button class="ribbon-tab-btn file-tab" data-switch-app="home">File</button>
        <button class="ribbon-tab-btn ${sub === "mail" ? "active" : ""}" data-ol-sub="mail">Mail</button>
        <button class="ribbon-tab-btn ${sub === "calendar" ? "active" : ""}" data-ol-sub="calendar">Calendar (.ics)</button>
      </div>
      <div class="fluent-ribbon-bar">
        <div class="ribbon-group">
          <div class="rg-controls">
            <button class="rb-btn tall" data-olcmd="new-mail">✉<span>New Mail</span></button>
            <button class="rb-btn tall" data-olcmd="new-event">📅<span>New Meeting</span></button>
            <button class="rb-btn tall" data-olcmd="export-ics">${ICONS.save}<span>Export .ics</span></button>
            <button class="rb-btn tall" data-olcmd="export-eml">📨<span>Export .eml</span></button>
          </div>
          <div class="rg-label">RFC-5322 Mail &amp; RFC-5545 iCalendar</div>
        </div>
      </div>
    </div>

    ${sub === "calendar" ? `
      <div class="ol-calendar-view">
        <div class="olc-header">
          <h2>December 2026 — Executive Schedule (RFC-5545 iCalendar .ics Compatible)</h2>
          <button class="hero-btn word" data-olcmd="new-event">${ICONS.plus} Add Calendar Event</button>
        </div>
        <div class="olc-cards-grid">
          ${(ol.events || []).map((ev) => `
            <div class="olc-event-card" style="border-left: 4px solid ${ev.category || "#2563EB"}">
              <div class="olce-date">${esc(ev.date)}  •  ${esc(ev.startTime)} – ${esc(ev.endTime)}</div>
              <div class="olce-title">${esc(ev.title)}</div>
              <div class="olce-loc">📍 ${esc(ev.location)}  •  Organizer: ${esc(ev.organizer)}</div>
            </div>
          `).join("")}
        </div>
      </div>
    ` : `
      <div class="outlook-split">
        <aside class="ol-folders-col">
          <button class="ol-fld-btn ${folder === "inbox" ? "active" : ""}" data-ol-fld="inbox">📥 Focused Inbox</button>
          <button class="ol-fld-btn ${folder === "flagged" ? "active" : ""}" data-ol-fld="flagged">🚩 Flagged</button>
          <button class="ol-fld-btn ${folder === "sent" ? "active" : ""}" data-ol-fld="sent">📤 Sent Items</button>
        </aside>

        <aside class="ol-list-col">
          ${list.map((m) => `
            <div class="ol-mail-item ${activeMail && m.id === activeMail.id ? "active" : ""}" data-ol-mail="${m.id}">
              <div class="olm-top">
                <strong>${esc(m.fromName)}</strong>
                <span>${esc(m.date)}</span>
              </div>
              <div class="olm-subj">${m.flagged ? "🚩 " : ""}${esc(m.subject)}</div>
              <div class="olm-prev">${esc((m.body || "").slice(0, 74))}…</div>
            </div>
          `).join("")}
        </aside>

        <section class="ol-reading-col">
          ${activeMail ? `
            <div class="ol-read-card">
              <h2>${esc(activeMail.subject)}</h2>
              <div class="olr-sender">
                <span class="wc-avatar">${esc(activeMail.fromName.slice(0, 2).toUpperCase())}</span>
                <div>
                  <div><strong>${esc(activeMail.fromName)}</strong> &lt;${esc(activeMail.fromEmail)}&gt;</div>
                  <div class="wc-date">To: ${esc(activeMail.toEmail)}  •  ${esc(activeMail.date)}</div>
                </div>
              </div>
              ${(activeMail.attachments || []).length ? `
                <div class="olr-attach-row">
                  ${activeMail.attachments.map((a) => `<span class="olr-att-chip">📎 ${esc(a)}</span>`).join("")}
                </div>
              ` : ""}
              <pre class="olr-body">${esc(activeMail.body)}</pre>
            </div>
          ` : `<div class="stage-placeholder">No message selected</div>`}
        </section>
      </div>
    `}
  `;
}

export function bindOutlookEvents(root, state, rerender, persistWs, rpc) {
  const ol = state.ws.outlook;
  if (!ol) return;

  root.querySelectorAll("[data-ol-sub]").forEach((b) => {
    b.onclick = () => { ol.subView = b.dataset.olSub; persistWs(); rerender(); };
  });
  root.querySelectorAll("[data-ol-fld]").forEach((b) => {
    b.onclick = () => { ol.activeFolder = b.dataset.olFld; persistWs(); rerender(); };
  });
  root.querySelectorAll("[data-ol-mail]").forEach((b) => {
    b.onclick = () => { ol.selectedMailId = b.dataset.olMail; persistWs(); rerender(); };
  });

  root.querySelectorAll("[data-olcmd]").forEach((btn) => {
    btn.onclick = async () => {
      const cmd = btn.dataset.olcmd;
      if (cmd === "new-mail") {
        ol.subView = "mail";
        ol.activeFolder = "sent";
        const nm = {
          id: "mail_" + Date.now(),
          folder: "sent",
          fromName: state.prefs.authorName || "Resti Guay",
          fromEmail: "resti@lubelang.org",
          toEmail: "exec-staff@contoso.com",
          subject: "FY2026 Lube Office Suite Rollout & OOXML Verification Complete",
          date: "Just now",
          unread: false,
          flagged: true,
          attachments: ["Q4_2026_Executive_Strategy.docx", "SaaS_Financial_Model_2026.xlsx"],
          body: "All Microsoft Word (.docx), Excel (.xlsx), and PowerPoint (.pptx) packages passed 100% round-trip verification."
        };
        ol.mails.unshift(nm);
        ol.selectedMailId = nm.id;
      } else if (cmd === "new-event") {
        ol.subView = "calendar";
        ol.events.push({
          id: "ev_" + Date.now(),
          title: "Global Enterprise Deployment Sync",
          date: "2027-01-02",
          startTime: "11:00",
          endTime: "12:00",
          location: "Microsoft Teams / Room 4A",
          category: "#16A34A",
          organizer: "resti@lubelang.org"
        });
      } else if (cmd === "export-ics") {
        const res = await rpc("outlook.exportIcs", { path: "/tmp/Lube_Office_Calendar.ics" });
        if (res?.ok) state.toast = "Exported RFC-5545 iCalendar: /tmp/Lube_Office_Calendar.ics";
      } else if (cmd === "export-eml") {
        const m = (ol.mails || [])[0] || {};
        const res = await rpc("outlook.exportEml", { mail: m, path: "/tmp/Lube_Office_Message.eml" });
        if (res?.ok) state.toast = "Exported RFC-5322 Message: /tmp/Lube_Office_Message.eml";
      }
      persistWs();
      rerender();
    };
  });
}

/* =========================================================================
 * 3. Unified Microsoft 365 Copilot AI Assistant Right Drawer
 * ========================================================================= */
export function renderCopilotSidebar(state) {
  if (!state.copilotMsgs) {
    state.copilotMsgs = [
      { role: "ai", text: "Hi! I'm Lube Office 365 Copilot. Ask me to draft Word sections, generate Excel formulas, analyze P&L margins, or build new PowerPoint slides." }
    ];
  }
  return `
    <aside class="copilot-drawer">
      <div class="wnav-header">
        <strong style="display:flex;align-items:center;gap:6px">${ICONS.copilot} Microsoft 365 Copilot</strong>
        <button class="wnav-close" id="close-copilot-btn">✕</button>
      </div>
      <div class="cp-quick-chips">
        <button data-cp-q="Analyze EBITDA profit margin & suggest formula">📊 Analyze P&amp;L Margin</button>
        <button data-cp-q="Draft executive OOXML architecture summary">✍ Draft Word Section</button>
        <button data-cp-q="Q4 Enterprise ARR & Margin Highlights">📽 Generate Slide</button>
      </div>
      <div class="cp-chat-log">
        ${state.copilotMsgs.map((m) => `
          <div class="cp-bubble ${m.role}">
            <div class="cp-txt">${esc(m.text)}</div>
          </div>
        `).join("")}
      </div>
      <div class="wc-new-box">
        <input id="copilot-prompt-input" placeholder="Ask Copilot about your ${state.ws.activeApp} doc…" />
        <button id="copilot-send-btn">Send</button>
      </div>
    </aside>
  `;
}

export function bindCopilotEvents(root, state, activeDoc, rerender, persistWs, rpc) {
  const closeBtn = root.querySelector("#close-copilot-btn");
  if (closeBtn) closeBtn.onclick = () => { state.showCopilot = false; rerender(); };

  const askCopilot = async (promptText) => {
    if (!promptText.trim()) return;
    state.copilotMsgs = state.copilotMsgs || [];
    state.copilotMsgs.push({ role: "user", text: promptText });
    const res = await rpc("copilot.ask", {
      appKind: state.ws.activeApp,
      prompt: promptText,
      document: activeDoc || {}
    });
    if (res?.ok) {
      state.copilotMsgs.push({ role: "ai", text: res.reply });
      if (state.ws.activeApp === "word" && activeDoc && res.insertParagraph) {
        activeDoc.blocks.push({
          id: "b_cp_" + Date.now(),
          type: "paragraph",
          style: "Quote",
          align: "left",
          runs: [{ text: res.insertParagraph, italic: true, color: "#1E3A8A" }]
        });
        persistWs();
      } else if (state.ws.activeApp === "powerpoint" && activeDoc && res.newSlide) {
        activeDoc.slides.push(res.newSlide);
        activeDoc.activeSlide = activeDoc.slides.length - 1;
        persistWs();
      }
    }
    rerender();
  };

  root.querySelectorAll("[data-cp-q]").forEach((b) => {
    b.onclick = () => askCopilot(b.dataset.cpQ);
  });

  const sendBtn = root.querySelector("#copilot-send-btn");
  const inp = root.querySelector("#copilot-prompt-input");
  if (sendBtn && inp) {
    sendBtn.onclick = () => askCopilot(inp.value);
    inp.onkeydown = (e) => { if (e.key === "Enter") askCopilot(inp.value); };
  }
}
