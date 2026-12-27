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
    studyMode: "read", // "read" | "recall" | "mindmap"
    mindmapStyle: "step", // "step" | "skeleton" | "full"
    mindmapLayout: "balanced", // "balanced" | "right"
    activeBookId: "qtnnl",
  };

  const STATUS_NEXT = { todo: "copying", copying: "done", done: "todo" };
  const STATUS_LABEL = {
    todo: "Chưa thuộc",
    copying: "Đang chép",
    done: "Đã thuộc ✓",
  };

  let prefs = loadJSON(STORAGE_PREFS, DEFAULT_PREFS);
  if (!["read", "recall", "mindmap"].includes(prefs.studyMode)) {
    if (prefs.mindmapActive) prefs.studyMode = "mindmap";
    else if (prefs.recallMode && prefs.recallMode !== "off") prefs.studyMode = "recall";
    else prefs.studyMode = "read";
  }
  if (!["full", "step", "skeleton"].includes(prefs.mindmapStyle)) prefs.mindmapStyle = "step";
  if (!["balanced", "right"].includes(prefs.mindmapLayout)) prefs.mindmapLayout = "balanced";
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
  let mmState = null; // { blk, tree, flatNodes, parentMap, revealedIds, revealStack, latestId, zoom }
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
  const studyModeSeg = document.getElementById("study-mode-seg");
  const mmModalEl = document.getElementById("mindmap-modal");
  const mmScopeGroup = document.getElementById("mm-scope-group");
  const mmModalStyleGroup = document.getElementById("mm-modal-style-group");
  const mmBtnLayout = document.getElementById("mm-btn-layout");
  const mmProgressPill = document.getElementById("mm-progress-pill");
  const mmBtnPrev = document.getElementById("mm-btn-prev");
  const mmBtnNext = document.getElementById("mm-btn-next");
  const mmBtnReset = document.getElementById("mm-btn-reset");
  const mmBtnPrevBlk = document.getElementById("mm-btn-prev-blk");
  const mmBtnNextBlk = document.getElementById("mm-btn-next-blk");
  const mmBtnOrig = document.getElementById("mm-btn-orig");
  const mmBtnFit = document.getElementById("mm-btn-fit");
  const mmBtnZoomOut = document.getElementById("mm-btn-zoom-out");
  const mmBtnZoomIn = document.getElementById("mm-btn-zoom-in");
  const mmBtnExport = document.getElementById("mm-btn-export");
  const mmBtnClose = document.getElementById("mm-btn-close");
  const mmStageViewport = document.getElementById("mm-stage-viewport");
  const mmStageInner = document.getElementById("mm-stage-inner");
  const mmSvgLinks = document.getElementById("mm-svg-links");
  const mmNodesLayer = document.getElementById("mm-nodes-layer");
  const mmOrigStrip = document.getElementById("mm-orig-strip");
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
    if (btnFocusDim) btnFocusDim.setAttribute("aria-pressed", String(!!prefs.focusDim));

    const mode = prefs.studyMode || "read";
    document.body.classList.toggle("recall-mode", mode === "recall");
    document.body.classList.toggle("recall-item-mode", mode === "recall");
    document.body.classList.toggle("recall-step-mode", mode === "recall");
    document.body.classList.toggle("block-mindmap-mode", mode === "mindmap");

    if (studyModeSeg) {
      studyModeSeg.querySelectorAll(".sm-btn").forEach((b) => {
        b.classList.toggle("active", b.dataset.studyMode === mode);
      });
    }
    if (mmModalStyleGroup) {
      mmModalStyleGroup.querySelectorAll(".mm-mode-btn").forEach((b) => {
        b.classList.toggle("active", b.dataset.mmStyle === prefs.mindmapStyle);
      });
    }
    if (mmBtnLayout) {
      mmBtnLayout.textContent = prefs.mindmapLayout === "balanced" ? "✦ 2 bên" : "➔ Ngang";
    }
    if (stepDockEl) stepDockEl.hidden = mode !== "recall";
    syncDockLabels();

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

  function renderCardBlocksHtml(items) {
    return items
      .map((b) => {
        const mmQuick = b.type === "subheading" ? "" : '<button type="button" class="blk-mm-btn" title="Mở sơ đồ tư duy đoạn này">🌿</button>';
        return `<div class="study-block ${blockTypeClass(b.type)}" data-block-id="${escHtml(b.id)}">${mmQuick}${b.html}</div>`;
      })
      .join("");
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
        const bodyItems = renderCardBlocksHtml(sec.items);
        const hasFull = Array.isArray(sec.fullItems) && sec.fullItems.length > 0;
        const detailToggleBtn = hasFull
          ? `<button type="button" class="card-detail-btn" data-mode="concise" title="Chuyển giữa bản cô đọng dễ học và bản đầy đủ chuẩn thi">📖 Bản đầy đủ</button>`
          : "";

        partsHtml.push(`
          <section id="${escHtml(sec.id)}" class="study-card" data-card-id="${escHtml(sec.id)}" data-status="${st}">
            <div class="card-header">
              <h3 class="card-title">${sec.titleHtml || escHtml(sec.title)}</h3>
              <div class="card-actions">
                ${detailToggleBtn}
                <button type="button" class="card-mm-btn" title="Mở Sơ đồ tư duy hoàn chỉnh của cả câu này">🌿 Sơ đồ câu</button>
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
          </section>
        `);
      }
    }

    paperSheetEl.innerHTML = partsHtml.join("");
    readableBlocks = Array.from(paperSheetEl.querySelectorAll(".study-block"));
    activeCursorIdx = -1;
    stepHistory = [];
    closeMindMapModal();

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
  // True Horizontal SVG Bezier Mind-Map Engine (1 Node at a Time)
  // ========================================================================
  function capitalizeFirst(str) {
    const s = (str || "").trim();
    if (!s) return "";
    return s.charAt(0).toUpperCase() + s.slice(1);
  }

  function condenseLabel(str) {
    return capitalizeFirst(
      (str || "")
        .replace(/^(Thứ nhất là|Thứ hai là|Thứ ba là|Thứ tư là|Thứ năm là|Trước hết là|Tiếp theo là|Cuối cùng là|Để|Nhằm|Do đó,|Vì vậy,|Tuy nhiên,|Ngoài ra,|Đồng thời,)\s+/i, "")
        .replace(/^(Xem\s+(?:doanh nghiệp|đây|nó)\s+là\s+(?:một\s+)?)/i, "")
        .replace(/^(Doanh nghiệp\s+phải\s+)/i, "")
        .replace(/^[•–\-▪▸►]\s*/, "")
        .replace(/[,;:\-]+$/, "")
        .trim()
    );
  }

  function splitKeywordList(raw) {
    const cleaned = (raw || "").replace(/\.$/, "").trim();
    if (!cleaned) return [];
    const parts = cleaned
      .split(/\s*,\s*|\s*;\s*|\s+và\s+(?![^()]*\))/i)
      .map((s) => s.trim())
      .filter(Boolean);
    return parts.length >= 2 ? parts.map(capitalizeFirst) : [capitalizeFirst(cleaned)];
  }

  function splitSentencesSafe(text) {
    const protectedText = (text || "")
      .replace(/(\d)\.(\d)/g, "$1\u0000$2")
      .replace(/\b(TP|TS|ThS|GS|PGS|VD|TNHH|CP)\./g, "$1\u0001");
    return protectedText
      .split(/(?<=[\.;])\s+/)
      .map((s) => s.replace(/\u0000/g, ".").replace(/\u0001/g, ".").trim())
      .filter(Boolean);
  }

  function parseTableToTreeNodes(htmlStr) {
    const tmp = document.createElement("div");
    tmp.innerHTML = htmlStr || "";
    const rows = Array.from(tmp.querySelectorAll("tr"));
    if (rows.length <= 1) return [];
    const headers = Array.from(rows[0].querySelectorAll("th,td")).map((c) => c.textContent.trim());
    const out = [];
    for (let i = 1; i < rows.length; i++) {
      const cells = Array.from(rows[i].querySelectorAll("th,td")).map((c) => c.textContent.trim());
      if (!cells[0]) continue;
      const children = [];
      for (let c = 1; c < cells.length; c++) {
        if (!cells[c]) continue;
        children.push({
          label: headers[c] ? `${headers[c]}: ${cells[c]}` : cells[c],
          children: [],
        });
      }
      out.push({ label: cells[0], children });
    }
    return out;
  }

  function parseSentenceToTreeNode(sentence, idx) {
    const s = sentence.trim().replace(/\.$/, "");
    if (!s) return null;

    // Pattern A: Dual/Parallel Dimensions: "... cả về X như ... và về Y như ..."
    const dualMatch = s.match(/^(.*?)\s+(?:cả\s+)?về\s+([^\s,;]+(?:\s+[^\s,;]+){0,3}?)\s+(?:như|gồm|là|:)\s+(.+?)\s+và\s+về\s+([^\s,;]+(?:\s+[^\s,;]+){0,3}?)\s+(?:như|gồm|là|:)\s+(.+)$/i);
    if (dualMatch) {
      let lead = dualMatch[1].trim();
      let sublabel = "";
      const commaSplit = lead.match(/^Để\s+([^,]+),\s*(.+)$/i);
      if (commaSplit) {
        sublabel = capitalizeFirst(commaSplit[1].trim());
        lead = commaSplit[2].trim();
      }
      const branchLabel = condenseLabel(lead) || `Ý chính ${idx + 1}`;
      const dim1 = capitalizeFirst(`Về ${dualMatch[2].trim()}`);
      const leaves1 = splitKeywordList(dualMatch[3]).map((k) => ({ label: k, children: [] }));
      const dim2 = capitalizeFirst(`Về ${dualMatch[4].trim()}`);
      const leaves2 = splitKeywordList(dualMatch[5]).map((k) => ({ label: k, children: [] }));
      return {
        label: branchLabel,
        sublabel,
        children: [
          { label: dim1, children: leaves1 },
          { label: dim2, children: leaves2 },
        ],
      };
    }

    // Pattern A2: Cause -> Effect ("Do/Vì/Bởi vì ..., nên/vì vậy ...")
    const causeMatch = s.match(/^(?:Do|Vì|Bởi vì)\s+(.+?),\s*(?:nên|do đó|vì vậy|dẫn đến)?\s*(.+)$/i);
    if (causeMatch && s.length > 65) {
      return {
        label: `Quan hệ Nhân — Quả (${idx + 1})`,
        children: [
          { label: `Nguyên nhân: ${condenseLabel(causeMatch[1])}`, children: [] },
          { label: `Hệ quả: ${condenseLabel(causeMatch[2])}`, children: [] },
        ],
      };
    }

    // Pattern A3: Contrast/Pair ("một mặt ..., mặt khác ..." or "vừa ..., vừa ...")
    const pairMatch = s.match(/^(.*?)\s+(?:một mặt\s+(.+?),?\s*mặt khác\s+(.+)|vừa\s+(.+?),?\s*vừa\s+(.+))$/i);
    if (pairMatch) {
      const lead = condenseLabel(pairMatch[1]) || `Song hành (${idx + 1})`;
      const p1 = condenseLabel(pairMatch[2] || pairMatch[4]);
      const p2 = condenseLabel(pairMatch[3] || pairMatch[5]);
      return {
        label: lead,
        children: [
          { label: p1, children: [] },
          { label: p2, children: [] },
        ],
      };
    }

    // Pattern B: Progression / Lifecycle Chain: "... từ A, B, C đến D"
    const flowMatch = s.match(/^(.+?)\s+từ\s+([^,]+(?:,\s*[^,]+)+)\s+đến\s+(.+)$/i);
    if (flowMatch) {
      let lead = flowMatch[1].trim();
      lead = lead.replace(/\s+(?:luôn\s+vận\s+động\s+không\s+ngừng\s+qua\s+các\s+giai\s+đoạn\s+vòng\s+đời|qua\s+các\s+giai\s+đoạn|qua\s+các\s+bước)$/i, " — Vòng đời");
      const branchLabel = condenseLabel(lead) || `Tiến trình ${idx + 1}`;
      const startItems = flowMatch[2].split(/\s*,\s*/).map((x) => capitalizeFirst(x)).filter(Boolean);
      const endItem = capitalizeFirst(flowMatch[3].trim());
      const allSteps = [...startItems, endItem].map((step, si) => ({
        label: `${si + 1}. ${step}`,
        children: [],
      }));
      return {
        label: branchLabel,
        children: allSteps,
      };
    }

    // Pattern C: Enumeration: "... bao gồm / gồm có / gồm / như / cụ thể là ..."
    const enumMatch = s.match(/^(.+?)\s+(?:bao gồm|gồm có|gồm|cụ thể là|như)\s+(.+)$/i);
    if (enumMatch) {
      const branchLabel = condenseLabel(enumMatch[1]) || `Nội dung ${idx + 1}`;
      const leaves = splitKeywordList(enumMatch[2]).map((k) => ({ label: k, children: [] }));
      return { label: branchLabel, children: leaves };
    }

    // Pattern D: Colon sub-list inside sentence
    const colonIdx = s.indexOf(":");
    if (colonIdx > 2 && colonIdx < 56) {
      const branchLabel = condenseLabel(s.slice(0, colonIdx));
      const rest = s.slice(colonIdx + 1).trim();
      const leaves = (rest.includes(",") || /\s+và\s+/i.test(rest) ? splitKeywordList(rest) : [capitalizeFirst(rest)]).map((k) => ({
        label: k,
        children: [],
      }));
      return { label: branchLabel, children: leaves };
    }

    // Pattern E: Long sentence with >= 3 comma clauses
    const commaParts = s.split(/\s*,\s*/).map((x) => x.trim()).filter(Boolean);
    if (s.length > 85 && commaParts.length >= 3) {
      return {
        label: condenseLabel(commaParts[0]),
        children: commaParts.slice(1).map((c) => ({ label: capitalizeFirst(c), children: [] })),
      };
    }

    return { label: condenseLabel(s), children: [] };
  }

  function assignTreeMeta(node, depth, colorIdx, state) {
    node.id = `n-${state.seq++}`;
    node.depth = depth;
    node.colorIdx = colorIdx;
    state.flatNodes.push(node);
    (node.children || []).forEach((ch, idx) => {
      const cIdx = depth === 0 ? idx % 4 : colorIdx;
      state.parentMap.set(ch, node);
      assignTreeMeta(ch, depth + 1, cIdx, state);
    });
  }

  function parseBlockToMindMapTree(rawText, rawHtml, btype) {
    let rootNode;
    if (btype === "table") {
      const children = parseTableToTreeNodes(rawHtml);
      rootNode = {
        label: "Bảng đối chiếu từ khóa",
        sublabel: "",
        children: children.length ? children : [{ label: "Dữ liệu bảng", children: [] }],
      };
    } else {
      const text = (rawText || "").replace(/^[•–\-▪▸►]\s*/, "").trim();
      let rootLabel = "Ý chính";
      let body = text;
      const colonIdx = text.indexOf(":");
      if (colonIdx > 1 && colonIdx < 85) {
        rootLabel = text.slice(0, colonIdx).trim();
        body = text.slice(colonIdx + 1).trim();
      } else {
        const words = text.split(/\s+/);
        rootLabel = words.slice(0, Math.min(7, words.length)).join(" ") + (words.length > 7 ? "…" : "");
        body = text;
      }

      const sentences = splitSentencesSafe(body);
      const children = [];
      sentences.forEach((sent, idx) => {
        const br = parseSentenceToTreeNode(sent, idx);
        if (br) children.push(br);
      });
      if (!children.length && body) {
        children.push({ label: condenseLabel(body), children: [] });
      }
      rootNode = { label: capitalizeFirst(rootLabel), sublabel: "", children };
    }

    const metaState = { seq: 0, flatNodes: [], parentMap: new Map() };
    assignTreeMeta(rootNode, 0, 0, metaState);
    // Re-key parentMap by node.id for O(1) lookup
    const parentById = new Map();
    metaState.parentMap.forEach((parent, child) => parentById.set(child.id, parent.id));
    return {
      root: rootNode,
      flatNodes: metaState.flatNodes,
      parentById,
    };
  }

  function countHiddenDescendants(node, revealedIds) {
    let cnt = 0;
    for (const ch of node.children || []) {
      if (!revealedIds.has(ch.id)) cnt++;
      cnt += countHiddenDescendants(ch, revealedIds);
    }
    return cnt;
  }

  function getBlockCleanData(blk) {
    const clone = blk.cloneNode(true);
    clone.querySelectorAll(".blk-mm-btn").forEach((el) => el.remove());
    return {
      text: (clone.textContent || "").trim(),
      html: clone.innerHTML,
    };
  }

  function condenseRootQuestion(raw) {
    const t = (raw || "").trim();
    if (t.length <= 84) return t;
    const words = t.split(/\s+/);
    let acc = "";
    for (const w of words) {
      if ((acc + " " + w).trim().length > 80) break;
      acc = (acc + " " + w).trim();
    }
    return acc + "…";
  }

  function capTreeDepth(node, depth = 0) {
    if (depth >= 3) {
      node.children = [];
      return;
    }
    (node.children || []).forEach((ch) => capTreeDepth(ch, depth + 1));
  }

  function parseCardToMindMapTree(cardEl) {
    const titleEl = cardEl && cardEl.querySelector(".card-title");
    const rawTitle = titleEl ? titleEl.textContent.trim() : "Sơ đồ cả câu";
    const rootLabel = condenseRootQuestion(rawTitle);
    const children = [];
    if (cardEl) {
      const blks = Array.from(cardEl.querySelectorAll(".card-body .study-block"));
      let curSub = null;
      blks.forEach((b) => {
        const clean = getBlockCleanData(b);
        if (!clean.text) return;
        if (b.classList.contains("blk-subheading")) {
          curSub = { label: clean.text.replace(/:$/, ""), children: [] };
          children.push(curSub);
        } else {
          const isTable = b.classList.contains("blk-table");
          // Skip redundant summary comparison tables if sibling bullet branches already exist
          const siblingList = curSub ? curSub.children : children;
          if (isTable && siblingList.length >= 2) return;

          const btype = isTable ? "table" : "text";
          const subTree = parseBlockToMindMapTree(clean.text, clean.html, btype);
          const branchNode = {
            label: subTree.root.label,
            children: subTree.root.children,
          };
          siblingList.push(branchNode);
        }
      });
    }
    const rootNode = { label: rootLabel, sublabel: "", children };
    capTreeDepth(rootNode, 0);
    const metaState = { seq: 0, flatNodes: [], parentMap: new Map() };
    assignTreeMeta(rootNode, 0, 0, metaState);
    const parentById = new Map();
    metaState.parentMap.forEach((parent, child) => parentById.set(child.id, parent.id));
    return {
      root: rootNode,
      flatNodes: metaState.flatNodes,
      parentById,
    };
  }

  function applyMindMapTransform() {
    if (!mmState || !mmStageInner) return;
    mmStageInner.style.transform = `translate(${mmState.tx}px, ${mmState.ty}px) scale(${mmState.zoom})`;
  }

  function mmFitToView() {
    if (!mmState || !mmStageViewport) return;
    const vpW = mmStageViewport.clientWidth || 900;
    const vpH = mmStageViewport.clientHeight || 560;
    const cw = mmState.canvasW || 600;
    const ch = mmState.canvasH || 340;
    const fitZoom = Math.max(0.45, Math.min(1.12, Math.min((vpW - 48) / cw, (vpH - 48) / ch)));
    mmState.zoom = Number(fitZoom.toFixed(2));
    mmState.tx = Math.round((vpW - cw * mmState.zoom) / 2);
    mmState.ty = Math.round((vpH - ch * mmState.zoom) / 2);
    applyMindMapTransform();
  }

  function syncMindMapVisibility(newlyAddedId = null) {
    if (!mmState) return;
    const { tree, revealedIds, latestId, masteredIds } = mmState;
    const totalCount = tree.flatNodes.length;
    const shownCount = revealedIds.size;

    if (mmProgressPill) mmProgressPill.textContent = `${shownCount} / ${totalCount} nút`;
    if (mmBtnNext) mmBtnNext.disabled = shownCount >= totalCount;
    if (mmBtnPrev) mmBtnPrev.disabled = mmState.revealStack.length === 0;

    mmNodesLayer.querySelectorAll(".mm-node").forEach((el) => {
      const nid = el.dataset.nodeId;
      const isShown = revealedIds.has(nid);
      el.classList.toggle("mm-node-hidden", !isShown);
      el.classList.toggle("mm-latest", nid === latestId);
      el.classList.toggle("mm-node-mastered", !!(masteredIds && masteredIds.has(nid)));
      const nodeObj = tree.flatNodes.find((n) => n.id === nid);
      if (nodeObj) {
        const hiddenKids = countHiddenDescendants(nodeObj, revealedIds);
        const badge = el.querySelector(".mm-node-badge");
        if (badge) {
          badge.textContent = hiddenKids > 0 ? `+${hiddenKids}` : "";
          badge.hidden = hiddenKids === 0;
        }
      }
    });

    mmSvgLinks.querySelectorAll(".mm-link, .mm-link-dot").forEach((el) => {
      const tid = el.getAttribute("data-target-id");
      const isShown = revealedIds.has(tid);
      el.classList.toggle("mm-link-hidden", !isShown);
      if (el.classList.contains("mm-link")) {
        el.classList.toggle("mm-link-new", isShown && tid === newlyAddedId);
      }
    });
  }

  function renderMindMapStage(autoFit = false) {
    if (!mmState) return;
    const { tree, revealedIds, latestId, masteredIds } = mmState;
    const layout = prefs.mindmapLayout || "balanced";

    // 1. Build ALL nodes of the tree ONCE at permanent coordinates (zero jitter on step)
    mmNodesLayer.innerHTML = "";
    mmSvgLinks.innerHTML = "";
    const domById = new Map();
    const allKids = (node) => node.children || [];

    // Determine side ('right' or 'left') for every node
    const sideById = new Map();
    sideById.set(tree.root.id, "center");
    const rootKids = allKids(tree.root);
    const assignSide = (node, side) => {
      sideById.set(node.id, side);
      allKids(node).forEach((ch) => assignSide(ch, side));
    };
    rootKids.forEach((rk, i) => {
      const side = layout === "balanced" && i % 2 === 1 ? "left" : "right";
      assignSide(rk, side);
    });

    for (const node of tree.flatNodes) {
      const side = sideById.get(node.id) || "right";
      const el = document.createElement("div");
      el.className = `mm-node mm-depth-${Math.min(node.depth, 3)} mm-c-${node.colorIdx} mm-side-${side}`;
      if (!revealedIds.has(node.id)) el.classList.add("mm-node-hidden");
      if (node.id === latestId) el.classList.add("mm-latest");
      if (masteredIds && masteredIds.has(node.id)) el.classList.add("mm-node-mastered");
      el.dataset.nodeId = node.id;

      const hasAnyKids = (node.children || []).length > 0;
      const badgeHtml = hasAnyKids ? `<span class="mm-node-badge"></span>` : "";
      const subHtml = node.sublabel ? `<div class="mm-node-sub">${escHtml(node.sublabel)}</div>` : "";
      el.innerHTML = `<div class="mm-node-main"><span class="mm-node-text">${escHtml(node.label)}</span>${badgeHtml}</div>${subHtml}`;
      mmNodesLayer.appendChild(el);
      domById.set(node.id, el);
    }

    // 2. Measure every node unscaled
    const metrics = new Map();
    domById.forEach((el, id) => {
      metrics.set(id, { w: el.offsetWidth, h: el.offsetHeight, x: 0, y: 0, subH: el.offsetHeight });
    });

    // 3. Tidy tree layout on FULL tree (permanent coordinates)
    const H_GAP = 62;
    const V_GAP = 14;
    const PAD_X = 56;
    const PAD_Y = 48;

    function computeSubtreeHeight(node) {
      const kids = allKids(node);
      const m = metrics.get(node.id);
      if (!kids.length) {
        m.subH = m.h;
        return m.subH;
      }
      let sum = 0;
      kids.forEach((k, i) => {
        sum += computeSubtreeHeight(k);
        if (i > 0) sum += V_GAP;
      });
      m.subH = Math.max(m.h, sum);
      return m.subH;
    }

    const rightRoots = rootKids.filter((k) => sideById.get(k.id) === "right");
    const leftRoots = rootKids.filter((k) => sideById.get(k.id) === "left");

    rootKids.forEach((k) => computeSubtreeHeight(k));
    const sumGroupH = (arr) =>
      arr.reduce((acc, n, i) => acc + metrics.get(n.id).subH + (i > 0 ? V_GAP : 0), 0);

    const rightH = sumGroupH(rightRoots);
    const leftH = sumGroupH(leftRoots);
    const rootM = metrics.get(tree.root.id);
    const totalH = Math.max(rootM.h, rightH, leftH);

    // Place root temporarily at (0, (totalH - rootM.h)/2)
    rootM.x = 0;
    rootM.y = (totalH - rootM.h) / 2;

    function layoutSubtree(node, anchorX, topY, dir) {
      const m = metrics.get(node.id);
      const kids = allKids(node);
      const x = dir === 1 ? anchorX : anchorX - m.w;
      if (!kids.length) {
        m.x = x;
        m.y = topY + (m.subH - m.h) / 2;
        return;
      }
      const nextAnchorX = dir === 1 ? x + m.w + H_GAP : x - H_GAP;
      let curY = topY;
      const kidsH = sumGroupH(kids);
      if (kidsH < m.subH) curY += (m.subH - kidsH) / 2;

      kids.forEach((k) => {
        const km = metrics.get(k.id);
        layoutSubtree(k, nextAnchorX, curY, dir);
        curY += km.subH + V_GAP;
      });

      const firstM = metrics.get(kids[0].id);
      const lastM = metrics.get(kids[kids.length - 1].id);
      m.x = x;
      m.y = (firstM.y + firstM.h / 2 + lastM.y + lastM.h / 2) / 2 - m.h / 2;
    }

    // Layout Right group
    let ry = (totalH - rightH) / 2;
    rightRoots.forEach((rk) => {
      layoutSubtree(rk, rootM.w + H_GAP, ry, 1);
      ry += metrics.get(rk.id).subH + V_GAP;
    });

    // Layout Left group
    let ly = (totalH - leftH) / 2;
    leftRoots.forEach((lk) => {
      layoutSubtree(lk, -H_GAP, ly, -1);
      ly += metrics.get(lk.id).subH + V_GAP;
    });

    // Normalize coordinates so minX = PAD_X, minY = PAD_Y
    let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
    metrics.forEach((m) => {
      minX = Math.min(minX, m.x);
      minY = Math.min(minY, m.y);
      maxX = Math.max(maxX, m.x + m.w);
      maxY = Math.max(maxY, m.y + m.h);
    });
    const shiftX = PAD_X - minX;
    const shiftY = PAD_Y - minY;
    metrics.forEach((m) => {
      m.x += shiftX;
      m.y += shiftY;
    });

    const canvasW = Math.max(maxX - minX + PAD_X * 2, 420);
    const canvasH = Math.max(maxY - minY + PAD_Y * 2, 260);
    mmState.canvasW = canvasW;
    mmState.canvasH = canvasH;

    mmStageInner.style.width = `${canvasW}px`;
    mmStageInner.style.height = `${canvasH}px`;
    mmSvgLinks.setAttribute("width", String(canvasW));
    mmSvgLinks.setAttribute("height", String(canvasH));
    mmSvgLinks.setAttribute("viewBox", `0 0 ${canvasW} ${canvasH}`);

    // 4. Position DOM nodes & draw tapered cubic-Bezier SVG edges + anchor dots
    domById.forEach((el, id) => {
      const m = metrics.get(id);
      el.style.left = `${m.x}px`;
      el.style.top = `${m.y}px`;
    });

    const svgNs = "http://www.w3.org/2000/svg";
    for (const node of tree.flatNodes) {
      if (node.depth === 0) continue;
      const pId = tree.parentById.get(node.id);
      if (!pId) continue;
      const pm = metrics.get(pId);
      const cm = metrics.get(node.id);
      const isLeft = sideById.get(node.id) === "left";

      const x1 = isLeft ? pm.x : pm.x + pm.w;
      const y1 = pm.y + pm.h / 2;
      const x2 = isLeft ? cm.x + cm.w : cm.x;
      const y2 = cm.y + cm.h / 2;
      const cpx = (x1 + x2) / 2;

      const path = document.createElementNS(svgNs, "path");
      path.setAttribute("d", `M ${x1} ${y1} C ${cpx} ${y1}, ${cpx} ${y2}, ${x2} ${y2}`);
      path.setAttribute("data-target-id", node.id);
      path.setAttribute("class", `mm-link mm-link-c-${node.colorIdx}`);
      path.setAttribute("stroke-width", node.depth === 1 ? "3.2" : node.depth === 2 ? "2.2" : "1.7");
      mmSvgLinks.appendChild(path);

      const dot = document.createElementNS(svgNs, "circle");
      dot.setAttribute("cx", String(x2));
      dot.setAttribute("cy", String(y2));
      dot.setAttribute("r", "3.2");
      dot.setAttribute("data-target-id", node.id);
      dot.setAttribute("class", `mm-link-dot mm-dot-c-${node.colorIdx}`);
      mmSvgLinks.appendChild(dot);
    }

    syncMindMapVisibility(null);
    if (autoFit) {
      mmFitToView();
    } else {
      applyMindMapTransform();
    }
  }

  function applyDisclosurePreset(tree, style) {
    const revealedIds = new Set([tree.root.id]);
    const revealStack = [];
    if (style === "full") {
      tree.flatNodes.forEach((n) => {
        if (n.id !== tree.root.id) {
          revealedIds.add(n.id);
          revealStack.push(n.id);
        }
      });
    } else if (style === "skeleton") {
      (tree.root.children || []).forEach((ch) => {
        revealedIds.add(ch.id);
        revealStack.push(ch.id);
      });
    }
    return { revealedIds, revealStack };
  }

  function openMindMapModal(targetEl, scope = "block") {
    if (!targetEl) return;
    const isCardTarget = targetEl.classList.contains("study-card");
    const cardEl = isCardTarget ? targetEl : targetEl.closest(".study-card");
    const blk = isCardTarget ? (cardEl.querySelector(".study-block") || null) : targetEl;
    const useCardScope = scope === "card" && cardEl;
    const clean = blk ? getBlockCleanData(blk) : { text: "", html: "" };
    const tree = useCardScope
      ? parseCardToMindMapTree(cardEl)
      : parseBlockToMindMapTree(clean.text, clean.html, blk && blk.classList.contains("blk-table") ? "table" : "text");

    const { revealedIds, revealStack } = applyDisclosurePreset(tree, prefs.mindmapStyle || "step");

    mmState = {
      blk,
      cardEl,
      scope: useCardScope ? "card" : "block",
      tree,
      revealedIds,
      revealStack,
      masteredIds: new Set(),
      latestId: tree.root.id,
      zoom: 1,
      tx: 0,
      ty: 0,
      canvasW: 600,
      canvasH: 340,
    };

    if (mmScopeGroup) {
      mmScopeGroup.querySelectorAll(".mm-mode-btn").forEach((b) => {
        b.classList.toggle("active", b.dataset.mmScope === mmState.scope);
      });
    }
    if (mmBtnPrevBlk) mmBtnPrevBlk.textContent = mmState.scope === "card" ? "‹ Câu" : "‹ Đoạn";
    if (mmBtnNextBlk) mmBtnNextBlk.textContent = mmState.scope === "card" ? "Câu ›" : "Đoạn ›";
    if (mmOrigStrip) {
      if (useCardScope && cardEl) {
        const cardBodyClone = cardEl.querySelector(".card-body").cloneNode(true);
        cardBodyClone.querySelectorAll(".blk-mm-btn").forEach((el) => el.remove());
        mmOrigStrip.innerHTML = cardBodyClone.innerHTML;
      } else {
        mmOrigStrip.innerHTML = clean.html;
      }
      mmOrigStrip.hidden = true;
    }
    if (mmBtnOrig) mmBtnOrig.classList.remove("active");
    mmModalEl.hidden = false;
    if (blk) setActiveBlock(blk, false, true);
    requestAnimationFrame(() => renderMindMapStage(true));
  }

  function closeMindMapModal() {
    if (mmModalEl) mmModalEl.hidden = true;
    mmState = null;
  }

  function mmRevealNextOne(targetParentId = null) {
    if (!mmState) return false;
    const { tree, revealedIds, revealStack } = mmState;
    let candidate = null;

    if (targetParentId) {
      const parentNode = tree.flatNodes.find((n) => n.id === targetParentId);
      if (parentNode) {
        candidate = (parentNode.children || []).find((c) => !revealedIds.has(c.id)) || null;
      }
    }
    if (!candidate) {
      candidate = tree.flatNodes.find((n) => {
        if (revealedIds.has(n.id)) return false;
        const pId = tree.parentById.get(n.id);
        return !pId || revealedIds.has(pId);
      }) || null;
    }

    if (!candidate) {
      showToast("Đã mở hết tất cả nhánh của đoạn này ✓");
      return false;
    }

    revealedIds.add(candidate.id);
    revealStack.push(candidate.id);
    mmState.latestId = candidate.id;
    syncMindMapVisibility(candidate.id);
    return true;
  }

  function mmHideLastOne() {
    if (!mmState || !mmState.revealStack.length) {
      showToast("Đang ở nút gốc");
      return false;
    }
    const { tree, revealedIds, revealStack } = mmState;
    const lastId = revealStack.pop();
    const removeSubtree = (node) => {
      revealedIds.delete(node.id);
      (node.children || []).forEach(removeSubtree);
    };
    const targetNode = tree.flatNodes.find((n) => n.id === lastId);
    if (targetNode) removeSubtree(targetNode);
    mmState.latestId = revealStack.length ? revealStack[revealStack.length - 1] : tree.root.id;
    syncMindMapVisibility(null);
    return true;
  }

  function mmApplyStyleOnOpenModal(style) {
    if (!mmState) return;
    const { revealedIds, revealStack } = applyDisclosurePreset(mmState.tree, style);
    mmState.revealedIds = revealedIds;
    mmState.revealStack = revealStack;
    mmState.latestId = mmState.tree.root.id;
    syncMindMapVisibility(null);
  }

  function mmExportSVG() {
    if (!mmState) return;
    const w = mmState.canvasW || 800;
    const h = mmState.canvasH || 500;
    const cs = getComputedStyle(document.documentElement);
    const bgPaper = cs.getPropertyValue("--bg-paper").trim() || "#F1E8D9";
    const bgCard = cs.getPropertyValue("--bg-card").trim() || "#F6EFE2";
    const inkPrimary = cs.getPropertyValue("--ink-primary").trim() || "#3D2E23";
    const accent = cs.getPropertyValue("--accent").trim() || "#8F522E";
    const accentInk = cs.getPropertyValue("--accent-ink").trim() || "#FAF4EB";
    const doneCol = cs.getPropertyValue("--done").trim() || "#4A6B4E";
    const copyCol = cs.getPropertyValue("--copying").trim() || "#B0722C";
    const borderCol = cs.getPropertyValue("--border").trim() || "#D8C9B4";
    const colors = [accent, doneCol, copyCol, "#8D5B6B"];

    const paths = Array.from(mmSvgLinks.querySelectorAll("path:not(.mm-link-hidden)")).map((p) => {
      const cIdx = (p.getAttribute("class") || "").match(/mm-link-c-(\d)/);
      const col = colors[cIdx ? Number(cIdx[1]) : 0];
      const sw = p.getAttribute("stroke-width") || "2";
      return `<path d="${p.getAttribute("d")}" fill="none" stroke="${col}" stroke-width="${sw}" stroke-linecap="round" opacity="0.88"/>`;
    });

    const nodeEls = Array.from(mmNodesLayer.querySelectorAll(".mm-node:not(.mm-node-hidden)")).map((el) => {
      const x = parseFloat(el.style.left) || 0;
      const y = parseFloat(el.style.top) || 0;
      const nw = el.offsetWidth;
      const nh = el.offsetHeight;
      const isRoot = el.classList.contains("mm-depth-0");
      const text = escHtml((el.querySelector(".mm-node-text") || {}).textContent || "");
      const cMatch = el.className.match(/mm-c-(\d)/);
      const stroke = isRoot ? accent : colors[cMatch ? Number(cMatch[1]) : 0];
      const fill = isRoot ? accent : bgCard;
      const txtFill = isRoot ? accentInk : inkPrimary;
      return `<g transform="translate(${x},${y})"><rect width="${nw}" height="${nh}" rx="12" fill="${fill}" stroke="${stroke}" stroke-width="${isRoot ? 2 : 1.5}"/><text x="14" y="${nh / 2 + 5}" font-family="sans-serif" font-size="13" font-weight="${isRoot ? 700 : 500}" fill="${txtFill}">${text}</text></g>`;
    });

    const svgStr = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}"><rect width="100%" height="100%" fill="${bgPaper}"/><rect width="100%" height="100%" fill="none" stroke="${borderCol}"/>${paths.join("")}${nodeEls.join("")}</svg>`;
    const blob = new Blob([svgStr], { type: "image/svg+xml;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "so-do-tu-duy.svg";
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    showToast("Đã tải xuống ảnh sơ đồ SVG sắc nét!");
  }

  function mmSwitchSiblingBlock(delta) {
    if (!mmState) return;
    if (mmState.scope === "card" && mmState.cardEl) {
      const cards = Array.from(paperSheetEl.querySelectorAll(".study-card:not(.filtered-out)"));
      const idx = cards.indexOf(mmState.cardEl);
      if (idx === -1) return;
      const nextIdx = Math.max(0, Math.min(cards.length - 1, idx + delta));
      if (nextIdx === idx) return;
      openMindMapModal(cards[nextIdx], "card");
      return;
    }
    if (!mmState.blk) return;
    const idx = readableBlocks.indexOf(mmState.blk);
    if (idx === -1) return;
    const nextIdx = Math.max(0, Math.min(readableBlocks.length - 1, idx + delta));
    if (nextIdx === idx) return;
    openMindMapModal(readableBlocks[nextIdx], "block");
  }

  function setStudyMode(nextMode) {
    if (!["read", "recall", "mindmap"].includes(nextMode)) return;
    if (nextMode !== "mindmap") closeMindMapModal();
    if (nextMode !== "recall") resetAllRevealed(true);
    updatePref({ studyMode: nextMode });
    if (nextMode === "read") showToast("Chế độ Đọc chép — bấm bất kỳ ý nào để đánh dấu đang chép");
    else if (nextMode === "recall") showToast("Tự nhẩm: bấm vào ý để hé lộ hoặc nhấn Space mở từng dòng");
    else showToast("Sơ đồ tư duy: bấm vào bất kỳ đoạn nào để vẽ sơ đồ");
    updateRecallCounters();
  }

  function setMindMapStyle(style) {
    if (!["full", "step", "skeleton"].includes(style)) return;
    updatePref({ mindmapStyle: style });
    if (mmState) mmApplyStyleOnOpenModal(style);
    const msgs = {
      step: "Từng nhánh: bấm đoạn → mở từng nút 1",
      skeleton: "Khung xương: chỉ hiện các nhánh chính để tự nhẩm chi tiết",
      full: "Hiện hết: bung toàn bộ sơ đồ ngay",
    };
    showToast(msgs[style]);
  }

  function syncDockLabels() {
    btnStepPrev.textContent = "◀ Che 1 dòng";
    btnStepNext.textContent = "▶ Hiện dòng tiếp (+1)";
    btnStepReset.textContent = "↺ Che hết";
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
    stepCounterEl.textContent = `${openedAll} / ${allBlks.length}`;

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
    setStudyMode(prefs.studyMode === "recall" ? "read" : "recall");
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
    const detailBtn = e.target.closest(".card-detail-btn");
    if (detailBtn) {
      const card = detailBtn.closest(".study-card");
      if (!card || !activeBook) return;
      const sec = activeBook.sections.find((s) => s.kind === "card" && s.id === card.dataset.cardId);
      if (!sec || !Array.isArray(sec.fullItems) || !sec.fullItems.length) return;
      const nextFull = detailBtn.dataset.mode !== "full";
      detailBtn.dataset.mode = nextFull ? "full" : "concise";
      detailBtn.textContent = nextFull ? "⚡ Bản cô đọng" : "📖 Bản đầy đủ";
      detailBtn.classList.toggle("is-full", nextFull);
      const bodyEl = card.querySelector(".card-body");
      if (bodyEl) bodyEl.innerHTML = renderCardBlocksHtml(nextFull ? sec.fullItems : sec.items);
      readableBlocks = Array.from(paperSheetEl.querySelectorAll(".study-block"));
      updateRecallCounters();
      showToast(nextFull ? "Đang xem: Bản đầy đủ chuẩn thi" : "Đang xem: Bản cô đọng dễ học");
      return;
    }
    const cardMmBtn = e.target.closest(".card-mm-btn");
    if (cardMmBtn) {
      const card = cardMmBtn.closest(".study-card");
      if (card) openMindMapModal(card, "card");
      return;
    }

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
    const mode = prefs.studyMode || "read";

    // Quick 🌿 Mind-Map trigger button inside any block (works in any mode)
    if (e.target.closest(".blk-mm-btn") && blk) {
      openMindMapModal(blk);
      return;
    }

    // If Mind Map mode is active, clicking any study-block opens the real SVG Mind-Map Stage Modal
    if (mode === "mindmap" && blk) {
      openMindMapModal(blk);
      return;
    }

    if (mode === "recall" && blk && blk.closest(".card-body")) {
      blk.classList.toggle("block-revealed");
      setActiveBlock(blk, false, true);
      updateRecallCounters();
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
  if (btnToggleSidebar) btnToggleSidebar.addEventListener("click", () => updatePref({ sidebarCollapsed: !prefs.sidebarCollapsed }));
  if (btnFocusDim) btnFocusDim.addEventListener("click", () => updatePref({ focusDim: !prefs.focusDim }));
  if (studyModeSeg) {
    studyModeSeg.addEventListener("click", (e) => {
      const btn = e.target.closest(".sm-btn");
      if (btn && btn.dataset.studyMode) setStudyMode(btn.dataset.studyMode);
    });
  }
  if (mmBtnLayout) {
    mmBtnLayout.addEventListener("click", () => {
      const nextLayout = prefs.mindmapLayout === "balanced" ? "right" : "balanced";
      updatePref({ mindmapLayout: nextLayout });
      if (mmState) renderMindMapStage(true);
    });
  }
  if (mmModalStyleGroup) {
    mmModalStyleGroup.addEventListener("click", (e) => {
      const btn = e.target.closest(".mm-mode-btn");
      if (btn && btn.dataset.mmStyle) setMindMapStyle(btn.dataset.mmStyle);
    });
  }
  if (mmBtnClose) mmBtnClose.addEventListener("click", closeMindMapModal);
  if (mmModalEl) {
    mmModalEl.addEventListener("click", (e) => {
      if (e.target === mmModalEl) closeMindMapModal();
    });
  }
  if (mmBtnNext) mmBtnNext.addEventListener("click", () => mmRevealNextOne());
  if (mmBtnPrev) mmBtnPrev.addEventListener("click", () => mmHideLastOne());
  if (mmBtnReset) mmBtnReset.addEventListener("click", () => mmApplyStyleOnOpenModal("step"));
  if (mmBtnPrevBlk) mmBtnPrevBlk.addEventListener("click", () => mmSwitchSiblingBlock(-1));
  if (mmBtnNextBlk) mmBtnNextBlk.addEventListener("click", () => mmSwitchSiblingBlock(1));
  if (mmBtnOrig) {
    mmBtnOrig.addEventListener("click", () => {
      if (!mmOrigStrip) return;
      mmOrigStrip.hidden = !mmOrigStrip.hidden;
      mmBtnOrig.classList.toggle("active", !mmOrigStrip.hidden);
    });
  }
  if (mmScopeGroup) {
    mmScopeGroup.addEventListener("click", (e) => {
      const btn = e.target.closest(".mm-mode-btn");
      if (btn && btn.dataset.mmScope && mmState) {
        openMindMapModal(mmState.blk, btn.dataset.mmScope);
      }
    });
  }
  if (mmBtnFit) mmBtnFit.addEventListener("click", () => mmFitToView());
  if (mmBtnExport) mmBtnExport.addEventListener("click", mmExportSVG);
  if (mmBtnZoomIn) {
    mmBtnZoomIn.addEventListener("click", () => {
      if (!mmState) return;
      mmState.zoom = Math.min(1.5, Number((mmState.zoom + 0.1).toFixed(2)));
      applyMindMapTransform();
    });
  }
  if (mmBtnZoomOut) {
    mmBtnZoomOut.addEventListener("click", () => {
      if (!mmState) return;
      mmState.zoom = Math.max(0.45, Number((mmState.zoom - 0.1).toFixed(2)));
      applyMindMapTransform();
    });
  }
  if (mmStageViewport) {
    let panDrag = null;
    mmStageViewport.addEventListener("pointerdown", (e) => {
      if (!mmState || e.target.closest(".mm-node, .mm-floating-bar, .mm-canvas-tools, button")) return;
      panDrag = { x: e.clientX, y: e.clientY, tx: mmState.tx, ty: mmState.ty };
      mmStageViewport.classList.add("panning");
      mmStageViewport.setPointerCapture(e.pointerId);
    });
    mmStageViewport.addEventListener("pointermove", (e) => {
      if (!panDrag || !mmState) return;
      mmState.tx = panDrag.tx + (e.clientX - panDrag.x);
      mmState.ty = panDrag.ty + (e.clientY - panDrag.y);
      applyMindMapTransform();
    });
    const endPan = () => {
      panDrag = null;
      mmStageViewport.classList.remove("panning");
    };
    mmStageViewport.addEventListener("pointerup", endPan);
    mmStageViewport.addEventListener("pointercancel", endPan);
    mmStageViewport.addEventListener("wheel", (e) => {
      if (!mmState) return;
      e.preventDefault();
      const delta = e.deltaY < 0 ? 0.08 : -0.08;
      mmState.zoom = Math.max(0.45, Math.min(1.5, Number((mmState.zoom + delta).toFixed(2))));
      applyMindMapTransform();
    }, { passive: false });
  }
  if (mmNodesLayer) {
    mmNodesLayer.addEventListener("click", (e) => {
      const nodeEl = e.target.closest(".mm-node");
      if (!nodeEl || !mmState) return;
      mmRevealNextOne(nodeEl.dataset.nodeId);
    });
    mmNodesLayer.addEventListener("dblclick", (e) => {
      const nodeEl = e.target.closest(".mm-node");
      if (!nodeEl || !mmState) return;
      const nid = nodeEl.dataset.nodeId;
      if (mmState.masteredIds.has(nid)) mmState.masteredIds.delete(nid);
      else mmState.masteredIds.add(nid);
      nodeEl.classList.toggle("mm-node-mastered", mmState.masteredIds.has(nid));
    });
  }
  if (btnStepNext) btnStepNext.addEventListener("click", () => stepRevealNext());
  if (btnStepPrev) btnStepPrev.addEventListener("click", () => stepHidePrev());
  if (btnStepReset) btnStepReset.addEventListener("click", () => resetAllRevealed());

  if (btnAppearance) {
    btnAppearance.addEventListener("click", (e) => {
      e.stopPropagation();
      const isHidden = popoverEl.hidden;
      popoverEl.hidden = !isHidden;
      btnAppearance.setAttribute("aria-expanded", String(isHidden));
    });
  }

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
      if (mmModalEl && !mmModalEl.hidden) {
        closeMindMapModal();
        return;
      }
      if (!searchModalEl.hidden) closeSearch();
      if (!popoverEl.hidden) {
        popoverEl.hidden = true;
        btnAppearance.setAttribute("aria-expanded", "false");
      }
      return;
    }
    if (inInput) return;

    const mode = prefs.studyMode || "read";
    if (mmModalEl && !mmModalEl.hidden) {
      if (e.key === " " || e.key === "ArrowRight" || e.key === "Enter") {
        e.preventDefault();
        mmRevealNextOne();
      } else if (e.key === "Backspace" || e.key === "ArrowLeft") {
        e.preventDefault();
        mmHideLastOne();
      } else if (e.key.toLowerCase() === "r") {
        e.preventDefault();
        mmApplyStyleOnOpenModal("step");
      } else if (e.key.toLowerCase() === "a") {
        e.preventDefault();
        mmApplyStyleOnOpenModal("full");
      } else if (e.key === "0") {
        e.preventDefault();
        mmFitToView();
      } else if (e.key === "[") {
        e.preventDefault();
        mmSwitchSiblingBlock(-1);
      } else if (e.key === "]") {
        e.preventDefault();
        mmSwitchSiblingBlock(1);
      }
      return;
    }
    if (e.key === "/") {
      e.preventDefault();
      openSearch();
    } else if (mode === "recall" && (e.key === " " || e.key === "Enter")) {
      e.preventDefault();
      stepRevealNext();
    } else if (mode === "recall" && e.key === "Backspace") {
      e.preventDefault();
      stepHidePrev();
    } else if (mode === "recall" && e.key.toLowerCase() === "r") {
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
    } else if (e.key.toLowerCase() === "h" || e.key === "2") {
      e.preventDefault();
      setStudyMode(mode === "recall" ? "read" : "recall");
    } else if (e.key.toLowerCase() === "m" || e.key === "3") {
      e.preventDefault();
      setStudyMode(mode === "mindmap" ? "read" : "mindmap");
    } else if (e.key === "1") {
      e.preventDefault();
      setStudyMode("read");
    } else if (e.key.toLowerCase() === "b") {
      e.preventDefault();
      updatePref({ sidebarCollapsed: !prefs.sidebarCollapsed });
    } else if (e.key === "[") {
      updatePref({ fontSize: Math.max(15, prefs.fontSize - 0.5) });
    } else if (e.key === "]") {
      updatePref({ fontSize: Math.min(24, prefs.fontSize + 0.5) });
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
