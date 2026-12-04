/* ==========================================================================
   Trà Sữa Study Reader — Interactive Copy-Learning & Client DOCX Engine
   ========================================================================== */

(() => {
  "use strict";

  const STORAGE_PREFS = "trasua_reader_prefs_v1";
  const STORAGE_PROGRESS = "trasua_reader_progress_v1";
  const STORAGE_CURSORS = "trasua_reader_cursors_v1";
  const STORAGE_CUSTOM_BOOKS = "trasua_reader_custom_books_v1";

  const DEFAULT_PREFS = {
    theme: "milk-tea",
    font: "sans",
    fontSize: 18.5,
    lineHeight: "1.85",
    width: "standard",
    warmth: 0,
    sidebarCollapsed: window.innerWidth <= 980,
    focusDim: false,
    recallMode: "off", // "off" | "item" | "step"
    activeBookId: "qtnnl",
  };

  const STATUS_NEXT = { todo: "copying", copying: "done", done: "todo" };
  const STATUS_LABEL = {
    todo: "Chưa thuộc",
    copying: "Đang chép",
    done: "Đã thuộc ✓",
  };

  let prefs = loadJSON(STORAGE_PREFS, DEFAULT_PREFS);
  if (prefs.recallMode === true) prefs.recallMode = "item";
  else if (prefs.recallMode === false || !["off", "item", "step", "mindmap"].includes(prefs.recallMode)) prefs.recallMode = "off";
  if (window.innerWidth <= 980 && !localStorage.getItem(STORAGE_PREFS)) {
    prefs.sidebarCollapsed = true;
  }

  let progress = loadJSON(STORAGE_PROGRESS, {});
  let cursors = loadJSON(STORAGE_CURSORS, {});
  let customBooks = loadJSON(STORAGE_CUSTOM_BOOKS, []);

  let allBooks = [...(window.STUDY_BOOKS || []), ...customBooks];
  let activeBook = allBooks.find((b) => b.id === prefs.activeBookId) || allBooks[0];
  let activeFilter = "all";
  let readableBlocks = [];
  let activeCursorIdx = -1;
  let stepHistory = [];
  let mindmapHistory = [];
  let toastTimer = null;

  // DOM References
  const htmlEl = document.documentElement;
  const workspaceEl = document.getElementById("workspace");
  const subjectTabsEl = document.getElementById("subject-tabs");
  const tocListEl = document.getElementById("toc-list");
  const readingStageEl = document.getElementById("reading-stage");
  const paperSheetEl = document.getElementById("paper-sheet");
  const warmthVeilEl = document.getElementById("warmth-veil");
  const cursorIndicatorEl = document.getElementById("cursor-indicator");

  const progressTextEl = document.getElementById("progress-text");
  const progressBarDoneEl = document.getElementById("progress-bar-done");
  const progressBarCopyingEl = document.getElementById("progress-bar-copying");
  const statDoneEl = document.getElementById("stat-done");
  const statCopyingEl = document.getElementById("stat-copying");

  const btnToggleSidebar = document.getElementById("btn-toggle-sidebar");
  const btnFocusDim = document.getElementById("btn-focus-dim");
  const btnRecallItem = document.getElementById("btn-recall-item");
  const btnRecallStep = document.getElementById("btn-recall-step");
  const btnMindmap = document.getElementById("btn-mindmap");
  const stepDockEl = document.getElementById("step-dock");
  const btnStepPrev = document.getElementById("btn-step-prev");
  const btnStepNext = document.getElementById("btn-step-next");
  const btnStepReset = document.getElementById("btn-step-reset");
  const stepCounterEl = document.getElementById("step-counter");
  const btnAppearance = document.getElementById("btn-appearance");
  const popoverEl = document.getElementById("appearance-popover");

  const btnSearch = document.getElementById("btn-search");
  const searchModalEl = document.getElementById("search-modal");
  const searchInputEl = document.getElementById("search-input");
  const searchResultsEl = document.getElementById("search-results");

  const btnOpenDocx = document.getElementById("btn-open-docx");
  const docxFileInput = document.getElementById("docx-file-input");
  const dropOverlayEl = document.getElementById("drop-overlay");
  const toastEl = document.getElementById("toast");

  // Controls inside Appearance Popover
  const rangeFontSize = document.getElementById("range-font-size");
  const fontSizeValEl = document.getElementById("font-size-val");
  const rangeWarmth = document.getElementById("range-warmth");
  const warmthValEl = document.getElementById("warmth-val");

  function loadJSON(key, fallback) {
    try {
      const raw = localStorage.getItem(key);
      if (!raw) return structuredClone(fallback);
      const parsed = JSON.parse(raw);
      return Array.isArray(fallback)
        ? Array.isArray(parsed) ? parsed : structuredClone(fallback)
        : { ...fallback, ...parsed };
    } catch {
      return structuredClone(fallback);
    }
  }

  function saveJSON(key, val) {
    try {
      localStorage.setItem(key, JSON.stringify(val));
    } catch {
      // Ignore quota errors gracefully
    }
  }

  function showToast(msg) {
    toastEl.textContent = msg;
    toastEl.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      toastEl.hidden = true;
    }, 2600);
  }

  function stripVN(str) {
    return (str || "")
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/đ/g, "d")
      .replace(/Đ/g, "D")
      .toLowerCase();
  }

  function escHtml(str) {
    return (str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  // ========================================================================
  // Preferences & Eye-Comfort Controls
  // ========================================================================
  function applyPrefs() {
    htmlEl.setAttribute("data-theme", prefs.theme);
    htmlEl.setAttribute("data-font", prefs.font);
    htmlEl.setAttribute("data-width", prefs.width);
    htmlEl.style.setProperty("--reader-size", `${prefs.fontSize}px`);
    htmlEl.style.setProperty("--reader-lh", prefs.lineHeight);

    const alpha = (Number(prefs.warmth) || 0) / 100;
    warmthVeilEl.style.background = `rgba(255, 168, 64, ${alpha.toFixed(2)})`;
    warmthValEl.textContent = `${prefs.warmth}%`;
    rangeWarmth.value = prefs.warmth;

    fontSizeValEl.textContent = `${prefs.fontSize}px`;
    rangeFontSize.value = prefs.fontSize;

    workspaceEl.classList.toggle("sidebar-collapsed", !!prefs.sidebarCollapsed);
    document.body.classList.toggle("focus-dim-on", !!prefs.focusDim);
    btnFocusDim.setAttribute("aria-pressed", String(!!prefs.focusDim));

    const mode = prefs.recallMode || "off";
    document.body.classList.toggle("recall-item-mode", mode === "item");
    document.body.classList.toggle("recall-step-mode", mode === "step");
    document.body.classList.toggle("mindmap-mode", mode === "mindmap");
    btnRecallItem.setAttribute("aria-pressed", String(mode === "item"));
    btnRecallStep.setAttribute("aria-pressed", String(mode === "step"));
    if (btnMindmap) btnMindmap.setAttribute("aria-pressed", String(mode === "mindmap"));
    stepDockEl.hidden = mode !== "step" && mode !== "mindmap";
    syncDockLabels(mode);

    document.querySelectorAll("#theme-grid .theme-chip").forEach((el) => {
      el.classList.toggle("active", el.dataset.themeVal === prefs.theme);
    });
    document.querySelectorAll("#font-seg .seg-btn").forEach((el) => {
      el.classList.toggle("active", el.dataset.fontVal === prefs.font);
    });
    document.querySelectorAll("#lh-seg .seg-btn").forEach((el) => {
      el.classList.toggle("active", el.dataset.lhVal === String(prefs.lineHeight));
    });
    document.querySelectorAll("#width-seg .seg-btn").forEach((el) => {
      el.classList.toggle("active", el.dataset.widthVal === prefs.width);
    });
  }

  function updatePref(patch) {
    prefs = { ...prefs, ...patch };
    saveJSON(STORAGE_PREFS, prefs);
    applyPrefs();
  }

  // ========================================================================
  // Progress & Status Helpers
  // ========================================================================
  function getBookProgress(bookId) {
    return progress[bookId] || {};
  }

  function getCardStatus(bookId, cardId) {
    return (progress[bookId] && progress[bookId][cardId]) || "todo";
  }

  function setCardStatus(bookId, cardId, status) {
    if (!progress[bookId]) progress[bookId] = {};
    if (status === "todo") {
      delete progress[bookId][cardId];
    } else {
      progress[bookId][cardId] = status;
    }
    saveJSON(STORAGE_PROGRESS, progress);
    refreshProgressUI();
  }

  function computeBookStats(book) {
    const cards = book.sections.filter((s) => s.kind === "card");
    const total = cards.length;
    const map = getBookProgress(book.id);
    let done = 0;
    let copying = 0;
    for (const c of cards) {
      const st = map[c.id];
      if (st === "done") done++;
      else if (st === "copying") copying++;
    }
    return { total, done, copying };
  }

  function refreshProgressUI() {
    if (!activeBook) return;
    const { total, done, copying } = computeBookStats(activeBook);
    progressTextEl.textContent = `${done} / ${total}`;
    statDoneEl.textContent = String(done);
    statCopyingEl.textContent = String(copying);

    const pctDone = total ? (done / total) * 100 : 0;
    const pctCopy = total ? ((done + copying) / total) * 100 : 0;
    progressBarDoneEl.style.width = `${pctDone.toFixed(1)}%`;
    progressBarCopyingEl.style.width = `${pctCopy.toFixed(1)}%`;

    // Update cards & TOC items in place
    paperSheetEl.querySelectorAll(".study-card").forEach((cardEl) => {
      const cid = cardEl.dataset.cardId;
      const st = getCardStatus(activeBook.id, cid);
      cardEl.dataset.status = st;
      const btn = cardEl.querySelector(".status-btn");
      if (btn) {
        btn.dataset.active = st;
        btn.textContent = STATUS_LABEL[st];
      }
      const hidden = activeFilter !== "all" && st !== activeFilter;
      cardEl.classList.toggle("filtered-out", hidden);
    });

    tocListEl.querySelectorAll(".toc-q").forEach((tocEl) => {
      const cid = tocEl.dataset.cardId;
      const st = getCardStatus(activeBook.id, cid);
      tocEl.dataset.status = st;
      const hidden = activeFilter !== "all" && st !== activeFilter;
      tocEl.style.display = hidden ? "none" : "flex";
    });

    renderSubjectTabs();
  }

  // ========================================================================
  // Render Subject Tabs, TOC, and Paper Content
  // ========================================================================
  function renderSubjectTabs() {
    subjectTabsEl.innerHTML = "";
    for (const book of allBooks) {
      const btn = document.createElement("button");
      btn.className = "subject-tab" + (activeBook && book.id === activeBook.id ? " active" : "");
      btn.dataset.bookId = book.id;
      btn.title = book.shortTitle;
      const st = computeBookStats(book);
      const pct = st.total ? Math.round((st.done / st.total) * 100) : 0;
      btn.innerHTML = `<span>${escHtml(book.badge || book.shortTitle)}</span>` +
        (pct > 0 ? `<span class="tab-pct">${pct}%</span>` : "");
      btn.addEventListener("click", () => switchBook(book.id));
      subjectTabsEl.appendChild(btn);
    }
  }

  function renderTOC() {
    if (!activeBook) return;
    const frag = document.createDocumentFragment();
    for (const item of activeBook.toc) {
      const el = document.createElement("div");
      if (item.kind === "part") {
        el.className = "toc-part";
        el.textContent = item.title;
      } else if (item.kind === "chapter") {
        el.className = "toc-chapter";
        el.textContent = item.title;
        el.addEventListener("click", () => scrollToAnchor(item.id));
      } else {
        el.className = "toc-q";
        el.dataset.cardId = item.id;
        el.dataset.status = getCardStatus(activeBook.id, item.id);
        el.innerHTML = `<span class="toc-dot"></span><span class="toc-title">${escHtml(item.title)}</span>`;
        el.addEventListener("click", () => {
          scrollToAnchor(item.id);
          const cardEl = document.getElementById(item.id);
          const firstBlk = cardEl && cardEl.querySelector(".study-block");
          if (firstBlk) setActiveBlock(firstBlk, false);
        });
      }
      frag.appendChild(el);
    }
    tocListEl.innerHTML = "";
    tocListEl.appendChild(frag);
  }

  function blockTypeClass(type) {
    if (type === "subheading") return "blk-subheading";
    if (type === "bullet") return "blk-bullet";
    if (type === "formula-block") return "blk-formula";
    if (type === "table") return "blk-table";
    return "blk-paragraph";
  }

  function renderBookContent() {
    if (!activeBook) return;
    const stats = activeBook.stats || {};
    const partsHtml = [];

    partsHtml.push(`
      <header class="book-header">
        <div class="book-kicker">${escHtml(activeBook.badge || "TÀI LIỆU")} · Chế độ đọc &amp; chép</div>
        <h1 class="book-title">${escHtml(activeBook.title || activeBook.shortTitle)}</h1>
        ${activeBook.subtitle ? `<p class="book-subtitle">${escHtml(activeBook.subtitle)}</p>` : ""}
        <div class="book-meta-row">
          <span>📚 ${stats.questions || 0} mục học</span>
          ${stats.tables ? `<span>📊 ${stats.tables} bảng đối chiếu</span>` : ""}
          ${stats.formulas ? `<span>∑ ${stats.formulas} công thức toán</span>` : ""}
          <span>📄 ${escHtml(activeBook.filename || "")}</span>
        </div>
      </header>
    `);

    for (const sec of activeBook.sections) {
      if (sec.kind === "part") {
        partsHtml.push(`<div id="${escHtml(sec.id)}" class="part-banner">${sec.html || escHtml(sec.title)}</div>`);
      } else if (sec.kind === "chapter") {
        partsHtml.push(`<h2 id="${escHtml(sec.id)}" class="chapter-heading">${sec.html || escHtml(sec.title)}</h2>`);
      } else if (sec.kind === "intro-block") {
        const b = sec.block;
        partsHtml.push(
          `<div class="study-block ${blockTypeClass(b.type)}" data-block-id="${escHtml(b.id)}">${b.html}</div>`
        );
      } else if (sec.kind === "card") {
        const st = getCardStatus(activeBook.id, sec.id);
        const bodyItems = sec.items
          .map(
            (b) =>
              `<div class="study-block ${blockTypeClass(b.type)}" data-block-id="${escHtml(b.id)}">${b.html}</div>`
          )
          .join("");

        partsHtml.push(`
          <section id="${escHtml(sec.id)}" class="study-card" data-card-id="${escHtml(sec.id)}" data-status="${st}">
            <div class="card-header">
              <h3 class="card-title">${sec.titleHtml || escHtml(sec.title)}</h3>
              <div class="card-actions">
                <button class="status-btn" data-active="${st}" title="Bấm để chuyển: Chưa thuộc → Đang chép → Đã thuộc">${STATUS_LABEL[st]}</button>
              </div>
            </div>
            <div class="card-recall-bar">
              <span class="card-recall-count">Đã mở 0 / ${sec.items.length} ý</span>
              <div class="card-recall-actions">
                <button class="card-recall-btn card-reveal-all" type="button">Mở hết câu</button>
                <button class="card-recall-btn card-hide-all" type="button">Che lại câu</button>
              </div>
            </div>
            <div class="card-body">${bodyItems}</div>
            ${buildCardMindMapHtml(sec)}
          </section>
        `);
      }
    }

    paperSheetEl.innerHTML = partsHtml.join("");
    readableBlocks = Array.from(paperSheetEl.querySelectorAll(".study-block"));
    activeCursorIdx = -1;
    stepHistory = [];
    mindmapHistory = [];

    // Restore last cursor or scroll position for this book
    const saved = cursors[activeBook.id];
    if (saved && saved.blockId) {
      const blk = paperSheetEl.querySelector(`.study-block[data-block-id="${CSS.escape(saved.blockId)}"]`);
      if (blk) {
        setActiveBlock(blk, false, false);
        requestAnimationFrame(() => {
          readingStageEl.scrollTop = saved.scrollTop || 0;
        });
      }
    } else {
      readingStageEl.scrollTop = 0;
    }

    refreshProgressUI();
    updateRecallCounters();
    updateMindMapBadges();
  }

  function switchBook(bookId) {
    const found = allBooks.find((b) => b.id === bookId);
    if (!found) return;
    saveCursorPosition();
    activeBook = found;
    updatePref({ activeBookId: bookId });
    renderSubjectTabs();
    renderTOC();
    renderBookContent();
  }

  function scrollToAnchor(id) {
    const el = document.getElementById(id);
    if (!el) return;
    el.scrollIntoView({ behavior: "smooth", block: "start" });
  }

  // ========================================================================
  // Copy-Cursor Engine (Click, J/K, Focus Dim)
  // ========================================================================
  function setActiveBlock(blkEl, shouldScroll = true, persist = true) {
    if (!blkEl) return;
    paperSheetEl.querySelectorAll(".study-block.cursor-active").forEach((el) => {
      el.classList.remove("cursor-active");
    });
    paperSheetEl.querySelectorAll(".study-card.card-has-cursor").forEach((el) => {
      el.classList.remove("card-has-cursor");
    });

    blkEl.classList.add("cursor-active");
    const parentCard = blkEl.closest(".study-card");
    if (parentCard) {
      parentCard.classList.add("card-has-cursor");
      setActiveTocCard(parentCard.dataset.cardId);
    }

    activeCursorIdx = readableBlocks.indexOf(blkEl);
    cursorIndicatorEl.textContent =
      activeCursorIdx >= 0
        ? `Ý ${activeCursorIdx + 1} / ${readableBlocks.length}`
        : "Sẵn sàng chép bài";

    if (shouldScroll) {
      const stageRect = readingStageEl.getBoundingClientRect();
      const blkRect = blkEl.getBoundingClientRect();
      const targetOffset = stageRect.height * 0.34;
      const delta = blkRect.top - stageRect.top - targetOffset;
      readingStageEl.scrollBy({ top: delta, behavior: "smooth" });
    }

    if (persist) saveCursorPosition(blkEl.dataset.blockId);
  }

  function saveCursorPosition(blockId) {
    if (!activeBook) return;
    const prev = cursors[activeBook.id] || {};
    cursors[activeBook.id] = {
      blockId: blockId || prev.blockId || null,
      scrollTop: readingStageEl.scrollTop,
    };
    saveJSON(STORAGE_CURSORS, cursors);
  }

  function stepCursor(delta) {
    const visibleBlocks = readableBlocks.filter((b) => {
      const c = b.closest(".study-card");
      return !c || !c.classList.contains("filtered-out");
    });
    if (!visibleBlocks.length) return;

    const currentEl = readableBlocks[activeCursorIdx];
    let pos = visibleBlocks.indexOf(currentEl);
    if (pos === -1) {
      pos = delta > 0 ? 0 : visibleBlocks.length - 1;
    } else {
      pos = Math.max(0, Math.min(visibleBlocks.length - 1, pos + delta));
    }
    setActiveBlock(visibleBlocks[pos], true, true);
  }

  function setActiveTocCard(cardId) {
    tocListEl.querySelectorAll(".toc-q.active").forEach((el) => el.classList.remove("active"));
    const target = tocListEl.querySelector(`.toc-q[data-card-id="${CSS.escape(cardId)}"]`);
    if (target) {
      target.classList.add("active");
      target.scrollIntoView({ block: "nearest" });
    }
  }

  // Scrollspy (lightweight throttled)
  let scrollTimer = null;
  readingStageEl.addEventListener("scroll", () => {
    clearTimeout(scrollTimer);
    scrollTimer = setTimeout(() => {
      saveCursorPosition();
      const stageTop = readingStageEl.getBoundingClientRect().top + 120;
      let currentCard = null;
      for (const card of paperSheetEl.querySelectorAll(".study-card:not(.filtered-out)")) {
        const rect = card.getBoundingClientRect();
        if (rect.top <= stageTop) currentCard = card;
        else break;
      }
      if (currentCard) setActiveTocCard(currentCard.dataset.cardId);
    }, 120);
  });

  // Delegated clicks inside Paper Sheet
  // ========================================================================
  // Keyword Mind-Map Builder & Interactive Stepper
  // ========================================================================
  function cleanLeadPhrase(str) {
    return (str || "")
      .replace(/^(Thứ nhất là|Thứ hai là|Thứ ba là|Thứ tư là|Thứ năm là|Trước hết là|Tiếp theo là|Cuối cùng là|Về|Đối với)\s+/i, "")
      .replace(/^[•–\-▪▸►]\s*/, "")
      .trim();
  }

  function splitKeywordList(raw) {
    const cleaned = (raw || "").replace(/\.$/, "").trim();
    if (!cleaned) return [];
    const parts = cleaned
      .split(/\s*,\s*|\s+và\s+|\s+hay\s+|\s+hoặc\s+/i)
      .map((s) => s.trim())
      .filter(Boolean);
    return parts.length >= 2 ? parts : [cleaned];
  }

  function parseSentenceToSubNode(sentence) {
    const s = sentence.trim().replace(/\.$/, "");
    if (!s) return null;
    const listMatch = s.match(/^(.+?)\s+(?:bao gồm|gồm có|gồm|như)\s+(.+)$/i);
    if (listMatch) {
      const label = cleanLeadPhrase(listMatch[1]);
      const chips = splitKeywordList(listMatch[2]);
      return { label, chips };
    }
    const colonIdx = s.indexOf(":");
    if (colonIdx > 2 && colonIdx < 48) {
      const label = cleanLeadPhrase(s.slice(0, colonIdx));
      const rest = s.slice(colonIdx + 1).trim();
      const chips = rest.includes(",") || /\s+và\s+/i.test(rest) ? splitKeywordList(rest) : [rest];
      return { label, chips };
    }
    return { label: cleanLeadPhrase(s), chips: [] };
  }

  function parseTextToMindMapBranch(rawText) {
    const text = (rawText || "").replace(/^[•–\-▪▸►]\s*/, "").trim();
    if (!text) return null;
    let head = "";
    let body = "";
    const colonIdx = text.indexOf(":");
    if (colonIdx > 1 && colonIdx < 85) {
      head = text.slice(0, colonIdx).trim();
      body = text.slice(colonIdx + 1).trim();
    } else {
      const words = text.split(/\s+/);
      head = words.slice(0, Math.min(8, words.length)).join(" ") + (words.length > 8 ? "…" : "");
      body = text;
    }

    const sentences = body
      .split(/(?<=[\.;])\s+/)
      .map((x) => x.trim())
      .filter(Boolean);

    const subs = [];
    sentences.forEach((sent) => {
      const node = parseSentenceToSubNode(sent);
      if (node && (node.label || node.chips.length > 0)) subs.push(node);
    });
    if (subs.length === 0 && body) subs.push({ label: body, chips: [] });
    return { head, subs };
  }

  function parseTableToMindMapBranches(htmlStr) {
    const tmp = document.createElement("div");
    tmp.innerHTML = htmlStr || "";
    const rows = Array.from(tmp.querySelectorAll("tr"));
    if (rows.length <= 1) return [];
    const headers = Array.from(rows[0].querySelectorAll("th,td")).map((c) => c.textContent.trim());
    const out = [];
    for (let i = 1; i < rows.length; i++) {
      const cells = Array.from(rows[i].querySelectorAll("th,td")).map((c) => c.textContent.trim());
      if (!cells[0]) continue;
      const subs = [];
      for (let c = 1; c < cells.length; c++) {
        if (!cells[c]) continue;
        subs.push({ label: headers[c] ? `${headers[c]}: ${cells[c]}` : cells[c], chips: [] });
      }
      out.push({ head: cells[0], subs });
    }
    return out;
  }

  function buildCardMindMapHtml(sec) {
    const nodesHtml = [];
    sec.items.forEach((b) => {
      if (b.type === "subheading") {
        nodesHtml.push(`<div class="mm-section mm-step-node mm-hidden">${escHtml(b.text)}</div>`);
        return;
      }
      if (b.type === "table") {
        const tblBranches = parseTableToMindMapBranches(b.html);
        tblBranches.forEach((br) => {
          const subsHtml = br.subs
            .map((sub) => `<div class="mm-sub mm-step-node mm-hidden"><div class="mm-sub-label">${escHtml(sub.label)}</div></div>`)
            .join("");
          nodesHtml.push(`
            <div class="mm-branch mm-step-node mm-hidden">
              <div class="mm-branch-head">
                <span class="mm-branch-title"><span class="mm-dot"></span><span>${escHtml(br.head)}</span></span>
                <span class="mm-badge mm-branch-badge"></span>
              </div>
              <div class="mm-children">${subsHtml}</div>
            </div>
          `);
        });
        return;
      }
      const br = parseTextToMindMapBranch(b.text);
      if (!br) return;
      const subsHtml = br.subs
        .map((sub) => {
          const chipsHtml = sub.chips.length
            ? `<div class="mm-chips">${sub.chips.map((ch) => `<span class="mm-chip">${escHtml(ch)}</span>`).join("")}</div>`
            : "";
          return `
            <div class="mm-sub mm-step-node mm-hidden">
              <div class="mm-sub-label">${escHtml(sub.label)}</div>
              ${chipsHtml}
            </div>
          `;
        })
        .join("");

      nodesHtml.push(`
        <div class="mm-branch mm-step-node mm-hidden">
          <div class="mm-branch-head">
            <span class="mm-branch-title"><span class="mm-dot"></span><span>${escHtml(br.head)}</span></span>
            <span class="mm-badge mm-branch-badge"></span>
          </div>
          <div class="mm-children">${subsHtml}</div>
        </div>
      `);
    });

    const shortTitle = (sec.title || "").split(".")[0] + " — Sơ đồ tư duy từ khóa";
    return `
      <div class="mindmap-wrap">
        <div class="mm-root" title="Bấm để bung toàn bộ sơ đồ câu này hoặc thu gọn về tiêu đề">
          <span class="mm-root-label"><span>🌿</span><span>${escHtml(shortTitle)}</span></span>
          <span class="mm-badge mm-root-badge"></span>
        </div>
        <div class="mm-tree">${nodesHtml.join("")}</div>
      </div>
    `;
  }

  function syncDockLabels(mode) {
    if (mode === "mindmap") {
      btnStepPrev.textContent = "◀ Thu 1 nhánh";
      btnStepNext.textContent = "▶ Bung nhánh tiếp (+1)";
      btnStepReset.textContent = "↺ Về tiêu đề";
    } else {
      btnStepPrev.textContent = "◀ Che 1 dòng";
      btnStepNext.textContent = "▶ Hiện dòng tiếp (+1)";
      btnStepReset.textContent = "↺ Che hết";
    }
  }

  function updateMindMapBadges() {
    let totalNodes = 0;
    let openedNodes = 0;
    paperSheetEl.querySelectorAll(".study-card:not(.filtered-out)").forEach((card) => {
      const wrap = card.querySelector(".mindmap-wrap");
      if (!wrap) return;
      const nodes = wrap.querySelectorAll(".mm-step-node");
      const hidden = wrap.querySelectorAll(".mm-step-node.mm-hidden");
      totalNodes += nodes.length;
      openedNodes += nodes.length - hidden.length;
      const rootBadge = wrap.querySelector(".mm-root-badge");
      if (rootBadge) {
        rootBadge.textContent = hidden.length === 0 ? "Thu gọn" : `+${hidden.length} nhánh`;
      }
      wrap.querySelectorAll(".mm-branch").forEach((br) => {
        const brSubs = br.querySelectorAll(".mm-sub");
        const brHid = br.querySelectorAll(".mm-sub.mm-hidden");
        const bBadge = br.querySelector(".mm-branch-badge");
        if (bBadge) {
          bBadge.textContent = brSubs.length === 0 ? "" : brHid.length === 0 ? "Thu gọn" : `+${brHid.length}`;
        }
      });
    });
    if (prefs.recallMode === "mindmap") {
      stepCounterEl.textContent = `${openedNodes} / ${totalNodes}`;
    }
  }

  function clearLatestMindMapHighlight() {
    paperSheetEl.querySelectorAll(".mm-latest").forEach((el) => el.classList.remove("mm-latest"));
  }

  function mindmapResetAll(silent = false) {
    paperSheetEl.querySelectorAll(".mm-step-node").forEach((el) => el.classList.add("mm-hidden"));
    clearLatestMindMapHighlight();
    mindmapHistory = [];
    updateMindMapBadges();
    if (!silent) showToast("Đã thu gọn toàn bộ về tiêu đề gốc");
  }

  function toggleMindMapCard(card) {
    const wrap = card.querySelector(".mindmap-wrap");
    if (!wrap) return;
    const hidden = wrap.querySelectorAll(".mm-step-node.mm-hidden");
    clearLatestMindMapHighlight();
    if (hidden.length > 0) {
      hidden.forEach((el) => {
        el.classList.remove("mm-hidden");
        mindmapHistory.push(el);
      });
    } else {
      wrap.querySelectorAll(".mm-step-node").forEach((el) => el.classList.add("mm-hidden"));
    }
    updateMindMapBadges();
  }

  function toggleMindMapBranch(branch) {
    const hiddenSubs = branch.querySelectorAll(".mm-sub.mm-hidden");
    clearLatestMindMapHighlight();
    if (hiddenSubs.length > 0) {
      const nextSub = hiddenSubs[0];
      nextSub.classList.remove("mm-hidden");
      nextSub.classList.add("mm-latest");
      mindmapHistory.push(nextSub);
    } else {
      branch.querySelectorAll(".mm-sub").forEach((el) => el.classList.add("mm-hidden"));
    }
    updateMindMapBadges();
  }

  function mindmapStepNext(cardScope = null) {
    let nextNode = null;
    if (cardScope) {
      nextNode = cardScope.querySelector(".mindmap-wrap .mm-step-node.mm-hidden");
    } else {
      const curBlk = readableBlocks[activeCursorIdx];
      const curCard = curBlk ? curBlk.closest(".study-card") : null;
      if (curCard) {
        nextNode = curCard.querySelector(".mindmap-wrap .mm-step-node.mm-hidden");
      }
      if (!nextNode) {
        const cards = Array.from(paperSheetEl.querySelectorAll(".study-card:not(.filtered-out)"));
        for (const c of cards) {
          const cand = c.querySelector(".mindmap-wrap .mm-step-node.mm-hidden");
          if (cand) {
            nextNode = cand;
            break;
          }
        }
      }
    }

    if (!nextNode) {
      showToast("Đã bung hết toàn bộ sơ đồ tư duy ✓");
      return;
    }

    // Ensure parent branch is visible when revealing a sub-node
    const parentBranch = nextNode.closest(".mm-branch");
    if (parentBranch && parentBranch.classList.contains("mm-hidden")) {
      parentBranch.classList.remove("mm-hidden");
      mindmapHistory.push(parentBranch);
    }

    clearLatestMindMapHighlight();
    nextNode.classList.remove("mm-hidden");
    nextNode.classList.add("mm-latest");
    mindmapHistory.push(nextNode);
    nextNode.scrollIntoView({ behavior: "smooth", block: "nearest" });
    updateMindMapBadges();
  }

  function mindmapStepPrev() {
    while (mindmapHistory.length > 0) {
      const last = mindmapHistory.pop();
      if (last && last.isConnected && !last.classList.contains("mm-hidden")) {
        last.classList.add("mm-hidden");
        last.classList.remove("mm-latest");
        clearLatestMindMapHighlight();
        const prev = mindmapHistory[mindmapHistory.length - 1];
        if (prev && prev.isConnected && !prev.classList.contains("mm-hidden")) {
          prev.classList.add("mm-latest");
          prev.scrollIntoView({ behavior: "smooth", block: "nearest" });
        }
        updateMindMapBadges();
        return;
      }
    }
    showToast("Tất cả sơ đồ đang thu gọn về tiêu đề");
  }

  // ========================================================================
  // Per-Item & Step-by-Step Recall Engine
  // ========================================================================
  function getAllCardBlocks() {
    return Array.from(paperSheetEl.querySelectorAll(".study-card:not(.filtered-out) .card-body .study-block"));
  }

  function updateRecallCounters() {
    const allBlks = getAllCardBlocks();
    const openedAll = allBlks.filter((b) => b.classList.contains("block-revealed")).length;
    if (prefs.recallMode !== "mindmap") {
      stepCounterEl.textContent = `${openedAll} / ${allBlks.length}`;
    }

    paperSheetEl.querySelectorAll(".study-card").forEach((card) => {
      const blks = card.querySelectorAll(".card-body .study-block");
      const opened = card.querySelectorAll(".card-body .study-block.block-revealed").length;
      const lbl = card.querySelector(".card-recall-count");
      if (lbl) lbl.textContent = `Đã mở ${opened} / ${blks.length} ý`;
    });
  }

  function clearLatestStepHighlight() {
    paperSheetEl.querySelectorAll(".block-step-latest").forEach((el) => el.classList.remove("block-step-latest"));
  }

  function resetAllRevealed(silent = false) {
    paperSheetEl.querySelectorAll(".block-revealed").forEach((el) => el.classList.remove("block-revealed"));
    clearLatestStepHighlight();
    stepHistory = [];
    updateRecallCounters();
    if (!silent) showToast("Đã che lại toàn bộ các dòng");
  }

  function setRecallMode(targetMode) {
    const nextMode = prefs.recallMode === targetMode ? "off" : targetMode;
    resetAllRevealed(true);
    mindmapResetAll(true);
    updatePref({ recallMode: nextMode });
    if (nextMode === "item") {
      showToast("Che từng ý: bấm dòng nào hiện dòng đó (H)");
    } else if (nextMode === "step") {
      showToast("Từng dòng: nhấn Space hoặc bấm Hiện dòng tiếp (L)");
    } else if (nextMode === "mindmap") {
      showToast("Sơ đồ tư duy: bấm câu để bung hết hoặc nhấn Space bung từng nhánh (M)");
    } else {
      showToast("Đã tắt chế độ che nhẩm");
    }
    updateRecallCounters();
    updateMindMapBadges();
  }

  function stepRevealNext(cardScope = null) {
    let nextBlk = null;
    if (cardScope) {
      nextBlk = cardScope.querySelector(".card-body .study-block:not(.block-revealed)");
    } else {
      const allBlks = getAllCardBlocks();
      const curBlk = readableBlocks[activeCursorIdx];
      const curCard = curBlk ? curBlk.closest(".study-card") : null;
      if (curCard) {
        nextBlk = curCard.querySelector(".card-body .study-block:not(.block-revealed)");
      }
      if (!nextBlk) {
        nextBlk = allBlks.find((b) => !b.classList.contains("block-revealed")) || null;
      }
    }

    if (!nextBlk) {
      showToast("Đã mở hết toàn bộ các dòng ✓");
      return;
    }

    clearLatestStepHighlight();
    nextBlk.classList.add("block-revealed", "block-step-latest");
    stepHistory.push(nextBlk);
    setActiveBlock(nextBlk, true, true);
    updateRecallCounters();
  }

  function stepHidePrev() {
    while (stepHistory.length > 0) {
      const last = stepHistory.pop();
      if (last && last.isConnected && last.classList.contains("block-revealed")) {
        last.classList.remove("block-revealed", "block-step-latest");
        clearLatestStepHighlight();
        const prev = stepHistory[stepHistory.length - 1];
        if (prev && prev.isConnected) {
          prev.classList.add("block-step-latest");
          setActiveBlock(prev, true, true);
        }
        updateRecallCounters();
        return;
      }
    }
    showToast("Tất cả các dòng đều đang được che");
  }

  paperSheetEl.addEventListener("click", (e) => {
    const statusBtn = e.target.closest(".status-btn");
    if (statusBtn) {
      const card = statusBtn.closest(".study-card");
      if (!card) return;
      const cid = card.dataset.cardId;
      const cur = getCardStatus(activeBook.id, cid);
      const nxt = STATUS_NEXT[cur] || "todo";
      setCardStatus(activeBook.id, cid, nxt);
      if (nxt === "done") showToast("Đã đánh dấu: Đã thuộc ✓");
      else if (nxt === "copying") showToast("Đã đánh dấu: Đang chép");
      return;
    }

    const revealAllBtn = e.target.closest(".card-reveal-all");
    if (revealAllBtn) {
      const card = revealAllBtn.closest(".study-card");
      if (card) {
        card.querySelectorAll(".card-body .study-block").forEach((b) => {
          if (!b.classList.contains("block-revealed")) {
            b.classList.add("block-revealed");
            stepHistory.push(b);
          }
        });
        updateRecallCounters();
      }
      return;
    }

    const hideAllBtn = e.target.closest(".card-hide-all");
    if (hideAllBtn) {
      const card = hideAllBtn.closest(".study-card");
      if (card) {
        card.querySelectorAll(".card-body .study-block").forEach((b) => {
          b.classList.remove("block-revealed", "block-step-latest");
        });
        updateRecallCounters();
      }
      return;
    }

    const card = e.target.closest(".study-card");
    const blk = e.target.closest(".study-block");
    const mode = prefs.recallMode || "off";

    if (mode === "mindmap" && card) {
      if (e.target.closest(".mm-root") || e.target.closest(".card-title")) {
        toggleMindMapCard(card);
        return;
      }
      const brHead = e.target.closest(".mm-branch-head");
      if (brHead) {
        const br = brHead.closest(".mm-branch");
        if (br) toggleMindMapBranch(br);
        return;
      }
      return;
    }

    if (mode === "item" && blk && blk.closest(".card-body")) {
      blk.classList.toggle("block-revealed");
      setActiveBlock(blk, false, true);
      updateRecallCounters();
      return;
    }

    if (mode === "step" && card && e.target.closest(".card-body")) {
      if (blk && blk.classList.contains("block-revealed")) {
        setActiveBlock(blk, false, true);
      } else {
        stepRevealNext(card);
      }
      return;
    }

    if (blk) {
      setActiveBlock(blk, false, true);
      return;
    }

    const title = e.target.closest(".card-title");
    if (title && card) {
      const firstBlk = card.querySelector(".study-block");
      if (firstBlk) setActiveBlock(firstBlk, false, true);
    }
  });

  // ========================================================================
  // Search Modal (Accent-Insensitive Vietnamese)
  // ========================================================================
  function openSearch() {
    searchModalEl.hidden = false;
    searchInputEl.value = "";
    searchResultsEl.innerHTML =
      '<div class="search-empty">Nhập từ khóa để nhảy thẳng tới câu hoặc đoạn chứa nội dung đó.</div>';
    requestAnimationFrame(() => searchInputEl.focus());
  }

  function closeSearch() {
    searchModalEl.hidden = true;
  }

  function runSearch(query) {
    const q = stripVN(query.trim());
    if (!q || q.length < 2) {
      searchResultsEl.innerHTML =
        '<div class="search-empty">Gõ ít nhất 2 ký tự (không cần dấu tiếng Việt)...</div>';
      return;
    }
    const matches = [];
    for (const sec of activeBook.sections) {
      if (sec.kind === "card") {
        if (stripVN(sec.title).includes(q)) {
          matches.push({ cardId: sec.id, blockId: null, title: sec.title, snippet: sec.title });
        }
        for (const item of sec.items) {
          if (stripVN(item.text).includes(q)) {
            matches.push({
              cardId: sec.id,
              blockId: item.id,
              title: sec.title,
              snippet: item.text.slice(0, 180) + (item.text.length > 180 ? "…" : ""),
            });
          }
          if (matches.length >= 35) break;
        }
      }
      if (matches.length >= 35) break;
    }

    if (!matches.length) {
      searchResultsEl.innerHTML = '<div class="search-empty">Không tìm thấy nội dung phù hợp trong môn này.</div>';
      return;
    }

    searchResultsEl.innerHTML = matches
      .map(
        (m, i) => `
      <div class="search-item" data-idx="${i}">
        <div class="search-item-title">${escHtml(m.title)}</div>
        <div class="search-item-snippet">${escHtml(m.snippet)}</div>
      </div>`
      )
      .join("");

    searchResultsEl.querySelectorAll(".search-item").forEach((el) => {
      el.addEventListener("click", () => {
        const m = matches[Number(el.dataset.idx)];
        closeSearch();
        if (activeFilter !== "all") {
          activeFilter = "all";
          document.querySelectorAll("#status-filters .filter-pill").forEach((p) => {
            p.classList.toggle("active", p.dataset.filter === "all");
          });
          refreshProgressUI();
        }
        const targetEl = m.blockId
          ? paperSheetEl.querySelector(`.study-block[data-block-id="${CSS.escape(m.blockId)}"]`)
          : document.getElementById(m.cardId);
        if (targetEl) {
          if (targetEl.classList.contains("study-block")) {
            targetEl.classList.add("block-revealed");
            setActiveBlock(targetEl, true, true);
            updateRecallCounters();
          } else {
            targetEl.scrollIntoView({ behavior: "smooth", block: "start" });
          }
        }
      });
    });
  }

  // ========================================================================
  // UI Event Bindings & Keyboard Shortcuts
  // ========================================================================
  btnToggleSidebar.addEventListener("click", () => updatePref({ sidebarCollapsed: !prefs.sidebarCollapsed }));
  btnFocusDim.addEventListener("click", () => updatePref({ focusDim: !prefs.focusDim }));
  btnRecallItem.addEventListener("click", () => setRecallMode("item"));
  btnRecallStep.addEventListener("click", () => setRecallMode("step"));
  if (btnMindmap) btnMindmap.addEventListener("click", () => setRecallMode("mindmap"));
  btnStepNext.addEventListener("click", () => (prefs.recallMode === "mindmap" ? mindmapStepNext() : stepRevealNext()));
  btnStepPrev.addEventListener("click", () => (prefs.recallMode === "mindmap" ? mindmapStepPrev() : stepHidePrev()));
  btnStepReset.addEventListener("click", () => (prefs.recallMode === "mindmap" ? mindmapResetAll() : resetAllRevealed()));

  btnAppearance.addEventListener("click", (e) => {
    e.stopPropagation();
    const isHidden = popoverEl.hidden;
    popoverEl.hidden = !isHidden;
    btnAppearance.setAttribute("aria-expanded", String(isHidden));
  });

  document.addEventListener("click", (e) => {
    if (!popoverEl.hidden && !popoverEl.contains(e.target) && e.target !== btnAppearance) {
      popoverEl.hidden = true;
      btnAppearance.setAttribute("aria-expanded", "false");
    }
  });

  document.getElementById("theme-grid").addEventListener("click", (e) => {
    const chip = e.target.closest(".theme-chip");
    if (chip) updatePref({ theme: chip.dataset.themeVal });
  });

  document.getElementById("font-seg").addEventListener("click", (e) => {
    const btn = e.target.closest(".seg-btn");
    if (btn) updatePref({ font: btn.dataset.fontVal });
  });

  document.getElementById("lh-seg").addEventListener("click", (e) => {
    const btn = e.target.closest(".seg-btn");
    if (btn) updatePref({ lineHeight: btn.dataset.lhVal });
  });

  document.getElementById("width-seg").addEventListener("click", (e) => {
    const btn = e.target.closest(".seg-btn");
    if (btn) updatePref({ width: btn.dataset.widthVal });
  });

  rangeFontSize.addEventListener("input", () => updatePref({ fontSize: Number(rangeFontSize.value) }));
  document.getElementById("btn-font-dec").addEventListener("click", () =>
    updatePref({ fontSize: Math.max(15, prefs.fontSize - 0.5) })
  );
  document.getElementById("btn-font-inc").addEventListener("click", () =>
    updatePref({ fontSize: Math.min(24, prefs.fontSize + 0.5) })
  );
  rangeWarmth.addEventListener("input", () => updatePref({ warmth: Number(rangeWarmth.value) }));

  document.getElementById("status-filters").addEventListener("click", (e) => {
    const pill = e.target.closest(".filter-pill");
    if (!pill) return;
    activeFilter = pill.dataset.filter;
    document.querySelectorAll("#status-filters .filter-pill").forEach((p) => {
      p.classList.toggle("active", p === pill);
    });
    refreshProgressUI();
  });

  if (typeof btnSearch !== "undefined" && btnSearch) btnSearch.addEventListener("click", openSearch);
  searchModalEl.addEventListener("click", (e) => {
    if (e.target === searchModalEl) closeSearch();
  });
  searchInputEl.addEventListener("input", () => runSearch(searchInputEl.value));

  document.addEventListener("keydown", (e) => {
    const tag = (e.target && e.target.tagName) || "";
    const inInput = tag === "INPUT" || tag === "TEXTAREA";

    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "k") {
      e.preventDefault();
      searchModalEl.hidden ? openSearch() : closeSearch();
      return;
    }
    if (e.key === "Escape") {
      if (!searchModalEl.hidden) closeSearch();
      if (!popoverEl.hidden) {
        popoverEl.hidden = true;
        btnAppearance.setAttribute("aria-expanded", "false");
      }
      return;
    }
    if (inInput) return;

    const mode = prefs.recallMode || "off";
    if (e.key === "/") {
      e.preventDefault();
      openSearch();
    } else if (mode === "mindmap" && (e.key === " " || e.key === "Enter" || e.key.toLowerCase() === "j" || e.key === "ArrowDown")) {
      e.preventDefault();
      mindmapStepNext();
    } else if (mode === "mindmap" && (e.key === "Backspace" || e.key.toLowerCase() === "k" || e.key === "ArrowUp")) {
      e.preventDefault();
      mindmapStepPrev();
    } else if (mode === "mindmap" && e.key.toLowerCase() === "r") {
      e.preventDefault();
      mindmapResetAll();
    } else if (mode === "step" && (e.key === " " || e.key === "Enter" || e.key.toLowerCase() === "j" || e.key === "ArrowDown")) {
      e.preventDefault();
      stepRevealNext();
    } else if (mode === "step" && (e.key === "Backspace" || e.key.toLowerCase() === "k" || e.key === "ArrowUp")) {
      e.preventDefault();
      stepHidePrev();
    } else if (mode === "step" && e.key.toLowerCase() === "r") {
      e.preventDefault();
      resetAllRevealed();
    } else if (e.key.toLowerCase() === "j" || e.key === "ArrowDown") {
      e.preventDefault();
      stepCursor(1);
    } else if (e.key.toLowerCase() === "k" || e.key === "ArrowUp") {
      e.preventDefault();
      stepCursor(-1);
    } else if (e.key.toLowerCase() === "f") {
      e.preventDefault();
      updatePref({ focusDim: !prefs.focusDim });
    } else if (e.key.toLowerCase() === "h") {
      e.preventDefault();
      setRecallMode("item");
    } else if (e.key.toLowerCase() === "l") {
      e.preventDefault();
      setRecallMode("step");
    } else if (e.key.toLowerCase() === "m") {
      e.preventDefault();
      setRecallMode("mindmap");
    } else if (e.key.toLowerCase() === "b") {
      e.preventDefault();
      updatePref({ sidebarCollapsed: !prefs.sidebarCollapsed });
    } else if (e.key === "[") {
      updatePref({ fontSize: Math.max(15, prefs.fontSize - 0.5) });
    } else if (e.key === "]") {
      updatePref({ fontSize: Math.min(24, prefs.fontSize + 0.5) });
    } else if (e.key === " " && mode === "item") {
      e.preventDefault();
      const curBlk = readableBlocks[activeCursorIdx];
      if (curBlk && curBlk.closest(".card-body")) {
        curBlk.classList.toggle("block-revealed");
        updateRecallCounters();
      }
    }
  });

  // ========================================================================
  // Client-side Drag & Drop / Open Any .docx (Zero CDN Dependencies)
  // ========================================================================
  if (typeof btnOpenDocx !== "undefined" && btnOpenDocx) btnOpenDocx.addEventListener("click", () => docxFileInput.click());
  docxFileInput.addEventListener("change", async () => {
    if (docxFileInput.files && docxFileInput.files[0]) {
      await handleDocxFile(docxFileInput.files[0]);
      docxFileInput.value = "";
    }
  });

  let dragDepth = 0;
  window.addEventListener("dragenter", (e) => {
    e.preventDefault();
    dragDepth++;
    dropOverlayEl.hidden = false;
  });
  window.addEventListener("dragleave", (e) => {
    e.preventDefault();
    dragDepth--;
    if (dragDepth <= 0) {
      dragDepth = 0;
      dropOverlayEl.hidden = true;
    }
  });
  window.addEventListener("dragover", (e) => e.preventDefault());
  window.addEventListener("drop", async (e) => {
    e.preventDefault();
    dragDepth = 0;
    dropOverlayEl.hidden = true;
    const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
    if (file) await handleDocxFile(file);
  });

  async function extractZipEntryText(arrayBuffer, targetPath) {
    const u8 = new Uint8Array(arrayBuffer);
    const dv = new DataView(arrayBuffer);

    // Find End of Central Directory (PK\x05\x06)
    let eocd = -1;
    for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) {
      if (dv.getUint32(i, true) === 0x06054b50) {
        eocd = i;
        break;
      }
    }
    if (eocd === -1) throw new Error("Không phải file .docx (ZIP) hợp lệ.");

    const cdCount = dv.getUint16(eocd + 10, true);
    let offset = dv.getUint32(eocd + 16, true);
    const dec = new TextDecoder("utf-8");

    for (let i = 0; i < cdCount; i++) {
      if (dv.getUint32(offset, true) !== 0x02014b50) break;
      const method = dv.getUint16(offset + 10, true);
      const compSize = dv.getUint32(offset + 20, true);
      const nameLen = dv.getUint16(offset + 28, true);
      const extraLen = dv.getUint16(offset + 30, true);
      const commentLen = dv.getUint16(offset + 32, true);
      const localHeaderOffset = dv.getUint32(offset + 42, true);
      const name = dec.decode(u8.subarray(offset + 46, offset + 46 + nameLen));

      if (name === targetPath) {
        const lhNameLen = dv.getUint16(localHeaderOffset + 26, true);
        const lhExtraLen = dv.getUint16(localHeaderOffset + 28, true);
        const dataStart = localHeaderOffset + 30 + lhNameLen + lhExtraLen;
        const compBytes = u8.subarray(dataStart, dataStart + compSize);
        if (method === 0) return dec.decode(compBytes);
        if (method === 8) {
          const ds = new DecompressionStream("deflate-raw");
          const stream = new Blob([compBytes]).stream().pipeThrough(ds);
          return await new Response(stream).text();
        }
        throw new Error(`Không hỗ trợ phương thức nén ZIP: ${method}`);
      }
      offset += 46 + nameLen + extraLen + commentLen;
    }
    throw new Error(`Không tìm thấy ${targetPath} trong file .docx.`);
  }

  function ommlNodeToMathML(node) {
    const name = node.localName;
    const kids = () => Array.from(node.children).map(ommlNodeToMathML).join("");
    if (name === "oMathPara") {
      return Array.from(node.children).filter((c) => c.localName === "oMath").map(ommlNodeToMathML).join("");
    }
    if (name === "oMath") {
      return `<math xmlns="http://www.w3.org/1998/Math/MathML" display="inline">${kids()}</math>`;
    }
    if (name === "r") {
      const txt = Array.from(node.children).filter((c) => c.localName === "t").map((t) => t.textContent || "").join("");
      return txt ? `<mi>${escHtml(txt)}</mi>` : "";
    }
    if (name === "f") {
      const num = Array.from(node.children).find((c) => c.localName === "num");
      const den = Array.from(node.children).find((c) => c.localName === "den");
      return `<mfrac><mrow>${num ? Array.from(num.children).map(ommlNodeToMathML).join("") : ""}</mrow><mrow>${den ? Array.from(den.children).map(ommlNodeToMathML).join("") : ""}</mrow></mfrac>`;
    }
    if (name === "rad") {
      const e = Array.from(node.children).find((c) => c.localName === "e");
      return `<msqrt><mrow>${e ? Array.from(e.children).map(ommlNodeToMathML).join("") : ""}</mrow></msqrt>`;
    }
    if (name === "sSub") {
      const e = Array.from(node.children).find((c) => c.localName === "e");
      const sub = Array.from(node.children).find((c) => c.localName === "sub");
      return `<msub><mrow>${e ? Array.from(e.children).map(ommlNodeToMathML).join("") : ""}</mrow><mrow>${sub ? Array.from(sub.children).map(ommlNodeToMathML).join("") : ""}</mrow></msub>`;
    }
    if (name === "sSup") {
      const e = Array.from(node.children).find((c) => c.localName === "e");
      const sup = Array.from(node.children).find((c) => c.localName === "sup");
      return `<msup><mrow>${e ? Array.from(e.children).map(ommlNodeToMathML).join("") : ""}</mrow><mrow>${sup ? Array.from(sup.children).map(ommlNodeToMathML).join("") : ""}</mrow></msup>`;
    }
    if (name === "d") {
      const es = Array.from(node.children).filter((c) => c.localName === "e").map((e) => `<mrow>${Array.from(e.children).map(ommlNodeToMathML).join("")}</mrow>`).join("");
      return `<mrow><mo>(</mo>${es}<mo>)</mo></mrow>`;
    }
    if (["dPr", "radPr", "rPr", "ctrlPr", "naryPr", "fPr"].includes(name)) return "";
    return kids();
  }

  async function handleDocxFile(file) {
    if (!file.name.toLowerCase().endsWith(".docx")) {
      showToast("Vui lòng chọn file định dạng .docx");
      return;
    }
    try {
      const buf = await file.arrayBuffer();
      const xmlText = await extractZipEntryText(buf, "word/document.xml");
      const doc = new DOMParser().parseFromString(xmlText, "application/xml");
      const body = doc.getElementsByTagNameNS("*", "body")[0];
      if (!body) throw new Error("Không đọc được nội dung word/document.xml");

      const bookId = "custom-" + stripVN(file.name).replace(/[^a-z0-9]+/g, "-").slice(0, 32);
      const shortTitle = file.name.replace(/\.docx$/i, "");
      const sections = [];
      const toc = [];
      let currentCard = null;
      let qCount = 0;
      let tblCount = 0;

      const flush = () => {
        if (currentCard) {
          sections.push(currentCard);
          currentCard = null;
        }
      };

      const renderP = (p) => {
        const bufHtml = [];
        const bufTxt = [];
        for (const ch of Array.from(p.children)) {
          if (ch.localName === "r") {
            const rPr = Array.from(ch.children).find((x) => x.localName === "rPr");
            const isB = rPr && Array.from(rPr.children).some((x) => x.localName === "b");
            const isI = rPr && Array.from(rPr.children).some((x) => x.localName === "i");
            let t = "";
            for (const rc of Array.from(ch.children)) {
              if (rc.localName === "t") t += rc.textContent || "";
              else if (rc.localName === "tab") t += " ";
            }
            if (t) {
              bufTxt.push(t);
              let h = escHtml(t);
              if (isI) h = `<em>${h}</em>`;
              if (isB) h = `<strong>${h}</strong>`;
              bufHtml.push(h);
            }
          } else if (ch.localName === "oMath" || ch.localName === "oMathPara") {
            bufTxt.push(ch.textContent || "");
            bufHtml.push(`<span class="math-wrap">${ommlNodeToMathML(ch)}</span>`);
          }
        }
        return { html: bufHtml.join("").trim(), text: bufTxt.join("").trim() };
      };

      for (const node of Array.from(body.children)) {
        if (node.localName === "p") {
          const { html: pHtml, text: pTxt } = renderP(node);
          if (!pTxt) continue;
          if (/^PHẦN\s+[0-9IVX]+/i.test(pTxt)) {
            flush();
            const id = `${bookId}-part-${sections.length}`;
            sections.push({ kind: "part", id, title: pTxt, html: pHtml });
            toc.push({ kind: "part", id, title: pTxt });
          } else if (/^(CHƯƠNG\s+[0-9IVX]+|Nhóm chủ đề\s+\d+|Chuyên đề\s+\d+|BÀI TẬP\s+\d+)/i.test(pTxt)) {
            flush();
            const id = `${bookId}-chap-${sections.length}`;
            sections.push({ kind: "chapter", id, title: pTxt, html: pHtml });
            toc.push({ kind: "chapter", id, title: pTxt });
          } else if (/^(Câu|Bài|Công thức|Mô hình)\s+\d+[\.:]?/i.test(pTxt)) {
            flush();
            qCount++;
            const id = `${bookId}-q-${qCount}`;
            currentCard = { kind: "card", id, title: pTxt, titleHtml: pHtml, items: [] };
            toc.push({ kind: "question", id, title: pTxt });
          } else {
            const btype = /^[•–\-▪]/.test(pTxt) ? "bullet" : "paragraph";
            const blk = { id: `${bookId}-b-${Math.random().toString(36).slice(2, 8)}`, type: btype, html: pHtml, text: pTxt };
            if (currentCard) currentCard.items.push(blk);
            else sections.push({ kind: "intro-block", id: blk.id, block: blk });
          }
        } else if (node.localName === "tbl") {
          tblCount++;
          const rows = Array.from(node.children).filter((c) => c.localName === "tr");
          const trs = rows.map((tr, ri) => {
            const cells = Array.from(tr.children).filter((c) => c.localName === "tc");
            const tag = ri === 0 ? "th" : "td";
            const tds = cells.map((tc) => {
              const ps = Array.from(tc.children).filter((c) => c.localName === "p").map((p) => `<p>${renderP(p).html}</p>`).join("");
              return `<${tag}>${ps || "&nbsp;"}</${tag}>`;
            }).join("");
            return `<tr>${tds}</tr>`;
          }).join("");
          const tblHtml = `<div class="table-scroll"><table><tbody>${trs}</tbody></table></div>`;
          const blk = { id: `${bookId}-tbl-${tblCount}`, type: "table", html: tblHtml, text: node.textContent || "" };
          if (currentCard) currentCard.items.push(blk);
          else sections.push({ kind: "intro-block", id: blk.id, block: blk });
        }
      }
      flush();

      const newBook = {
        id: bookId,
        shortTitle,
        badge: "DOCX",
        filename: file.name,
        title: shortTitle,
        subtitle: "Tài liệu mở trực tiếp trên trình duyệt",
        stats: { questions: qCount, tables: tblCount, formulas: 0 },
        toc,
        sections,
      };

      customBooks = customBooks.filter((b) => b.id !== bookId);
      customBooks.push(newBook);
      saveJSON(STORAGE_CUSTOM_BOOKS, customBooks);
      allBooks = [...(window.STUDY_BOOKS || []), ...customBooks];
      switchBook(bookId);
      showToast(`Đã mở "${file.name}" trên nền Trà Sữa!`);
    } catch (err) {
      showToast("Lỗi đọc .docx: " + (err && err.message ? err.message : "Không xác định"));
    }
  }

  // ========================================================================
  // Boot
  // ========================================================================
  applyPrefs();
  renderSubjectTabs();
  renderTOC();
  renderBookContent();
})();
