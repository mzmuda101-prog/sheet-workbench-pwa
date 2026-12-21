// @ts-check
// command-palette.js — wspólna paleta poleceń (⌘K / Ctrl+K) dla rodziny aplikacji Workbench.
//
// Czysty, wyizolowany moduł bez sprzężenia z bebechami konkretnej aplikacji (identyczny w
// sheet-workbench-pwa i documents-workbench-pwa; aplikacja dostarcza tylko konfigurację
// w osobnym lekkim adapterze, np. app/sheet-palette.js).
//
// API:
//   const palette = SwbCommandPalette.createCommandPalette({
//     getCommands: () => CommandItem[],
//     getExtraSections?: (query: string, normQuery: string) => Section[],
//     storageKey?: string,          // klucz localStorage na ostatnio używane (domyślnie 5)
//     maxRecent?: number,           // domyślnie 5
//     placeholder?: () => string,
//     label?: () => string,
//     t?: (key: string, params?: Record<string, string | number>) => string,
//     formatShortcut?: (s: string) => string,
//     canOpen?: (e?: KeyboardEvent) => boolean,
//     onRun?: (item: CommandItem) => void,
//   });
//   palette.open(initialQuery?) / palette.close(opts?) / palette.toggle() / palette.isOpen() / palette.destroy()
//
// Ruch: 0 ms otwierania, zamykania i nawigacji strzałkami (emil-design-eng / Raycast).

const SwbCommandPalette = (() => {
  const DEFAULT_STRINGS = {
    label: "Command palette",
    placeholder: "Search tools, commands…",
    recentSection: "Recently used",
    toolsSection: "Tools & commands",
    suggestedSection: "Quick actions",
    noResults: "No matching commands",
    clear: "Clear",
    close: "Esc",
    closeAria: "Close command palette",
    unavailable: "Unavailable",
    navHint: "Navigate",
    runHint: "Run",
    escHint: "Close",
    resultsCount: "{n} results",
  };

  /** Składa polskie znaki i diakrytyki do ASCII lowercase (np. „żółty” → „zolty”, „Średnia” → „srednia”). */
  function normalizeText(str) {
    return String(str || "")
      .replace(/[łŁ]/g, "l")
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .toLowerCase()
      .trim();
  }

  /** Dzielenie na słowa (litery i cyfry). */
  function tokenize(normStr) {
    return normStr ? normStr.split(/[\s\-_/.,:;→]+/).filter(Boolean) : [];
  }

  /** Sprawdza, czy dwa słowa różnią się najwyżej o 1 literówkę (podmiana, brak, nadmiar, zamiana sąsiadów). */
  function isWithinEdit1(a, b) {
    const la = a.length;
    const lb = b.length;
    if (Math.abs(la - lb) > 1) return false;
    if (la < 3 || lb < 3) return false;
    let i = 0;
    let j = 0;
    let diffs = 0;
    while (i < la && j < lb) {
      if (a[i] === b[j]) {
        i++;
        j++;
        continue;
      }
      diffs++;
      if (diffs > 1) return false;
      // transpozycja dwóch sąsiednich liter (np. „odro” ↔ „rodo” albo „zmien” ↔ „zmein”)
      if (i + 1 < la && j + 1 < lb && a[i] === b[j + 1] && a[i + 1] === b[j]) {
        i += 2;
        j += 2;
        continue;
      }
      if (la > lb) i++;
      else if (lb > la) j++;
      else { i++; j++; }
    }
    if (i < la || j < lb) diffs++;
    return diffs <= 1;
  }

  /** Dopasowanie podciągu w kolejności (fuzzy subsequence) w obrębie jednego słowa, np. „anmz” → „anonimizacja”. */
  function subsequenceScore(query, target) {
    if (!query || query.length < 3 || query.length > target.length) return 0;
    const words = tokenize(target);
    let best = 0;
    for (let w = 0; w < words.length; w++) {
      const word = words[w];
      if (query.length > word.length || word.length > query.length * 3) continue;
      let qi = 0;
      let consecutive = 0;
      let maxConsecutive = 0;
      for (let ti = 0; ti < word.length && qi < query.length; ti++) {
        if (word[ti] === query[qi]) {
          qi++;
          consecutive++;
          if (consecutive > maxConsecutive) maxConsecutive = consecutive;
        } else {
          consecutive = 0;
        }
      }
      if (qi === query.length && word[0] === query[0] && maxConsecutive >= 2) {
        best = Math.max(best, 190 + maxConsecutive * 16 - Math.min(40, word.length - query.length));
      }
    }
    return best;
  }

  /**
   * Ocenia dopasowanie polecenia do zapytania (0 = brak dopasowania).
   * Hierarchia: dokładny prefiks nazwy > początek słowa w nazwie > podciąg w nazwie
   * > wszystkie słowa zapytania (dowolna kolejność) > synonim/słowo kluczowe > ścieżka > literówka / fuzzy.
   */
  function scoreCommand(item, normQuery, queryTokens) {
    if (!normQuery) return 1;
    const label = normalizeText(item.label);
    const labelTokens = tokenize(label);
    const path = normalizeText(item.path || "");
    const keywordsRaw = Array.isArray(item.keywords) ? item.keywords : (item.keywords ? [item.keywords] : []);
    const keywords = keywordsRaw.map(normalizeText).filter(Boolean);

    let best = 0;

    // 1. Nazwa (label)
    if (label === normQuery) best = Math.max(best, 1000);
    else if (label.startsWith(normQuery)) best = Math.max(best, 860 - Math.min(60, label.length - normQuery.length));
    else if (labelTokens.some((tok) => tok.startsWith(normQuery))) best = Math.max(best, 760);
    else if (label.includes(normQuery)) best = Math.max(best, 660);

    // 2. Synonimy / słowa kluczowe
    for (let i = 0; i < keywords.length; i++) {
      const kw = keywords[i];
      if (kw === normQuery) best = Math.max(best, 640);
      else if (kw.startsWith(normQuery)) best = Math.max(best, 580);
      else if (tokenize(kw).some((tok) => tok.startsWith(normQuery))) best = Math.max(best, 540);
      else if (kw.includes(normQuery)) best = Math.max(best, 490);
    }

    // 3. Ścieżka w menu (np. „Widok → Zamroź”)
    if (path && path.includes(normQuery)) {
      best = Math.max(best, 390);
    }

    // 4. Wielowyrazowe zapytanie w dowolnej kolejności (np. „wiersz wstaw” → „Wstaw wiersz”)
    if (queryTokens.length > 1) {
      const allText = `${label} ${keywords.join(" ")} ${path}`;
      const allTokens = tokenize(allText);
      let matchedAll = true;
      let tokenBonus = 0;
      for (let i = 0; i < queryTokens.length; i++) {
        const qt = queryTokens[i];
        if (labelTokens.some((lt) => lt.startsWith(qt))) tokenBonus += 130;
        else if (label.includes(qt)) tokenBonus += 95;
        else if (allTokens.some((at) => at.startsWith(qt))) tokenBonus += 85;
        else if (allText.includes(qt)) tokenBonus += 60;
        else if (qt.length >= 4 && allTokens.some((at) => isWithinEdit1(qt, at))) tokenBonus += 45;
        else { matchedAll = false; break; }
      }
      if (matchedAll) {
        best = Math.max(best, 420 + Math.min(300, tokenBonus));
      }
    }

    // 5. Tolerancja drobnych literówek (1 edycja na słowie ≥4 znaki) lub podciąg (≥3 znaki)
    if (best === 0 && normQuery.length >= 3) {
      if (queryTokens.length === 1) {
        const qt = queryTokens[0];
        if (qt.length >= 4) {
          if (labelTokens.some((lt) => isWithinEdit1(qt, lt))) best = Math.max(best, 340);
          else if (keywords.some((kw) => tokenize(kw).some((kt) => isWithinEdit1(qt, kt)))) best = Math.max(best, 310);
        }
        if (best === 0) {
          const sub = subsequenceScore(qt, label);
          if (sub > 0) best = Math.max(best, sub);
        }
      }
    }

    return best;
  }

  function isApplePlatform() {
    const pf = (navigator.userAgentData && navigator.userAgentData.platform) || navigator.platform || "";
    const ua = navigator.userAgent || "";
    return /Mac|iPhone|iPad|iPod/i.test(pf) || (/Mac/i.test(ua) && !/Windows/i.test(ua));
  }

  function isPrimaryMod(e) {
    if (typeof window.swbMod === "function") return window.swbMod(e);
    return isApplePlatform() ? !!e.metaKey && !e.ctrlKey : !!(e.ctrlKey || e.metaKey);
  }

  const DEFAULT_ICON = '<circle cx="11" cy="11" r="7"/><path d="m21 21-4.3-4.3"/>';

  function createCommandPalette(opts) {
    const o = opts || {};
    const storageKey = o.storageKey || "swb-cmd-palette-recent-v1";
    const maxRecent = typeof o.maxRecent === "number" ? o.maxRecent : 5;
    const formatShortcut = typeof o.formatShortcut === "function" ? o.formatShortcut : (s) => s;

    const tr = (key, params) => {
      let val;
      if (typeof o.t === "function") {
        val = o.t(key, params);
      }
      if (!val || val === key) {
        val = DEFAULT_STRINGS[key] || key;
        if (params) {
          for (const [k, v] of Object.entries(params)) {
            val = val.replaceAll(`{${k}}`, String(v));
          }
        }
      }
      return val;
    };

    // ── pamięć ostatnio używanych (localStorage) ──
    function loadRecent() {
      try {
        const raw = localStorage.getItem(storageKey);
        if (!raw) return [];
        const parsed = JSON.parse(raw);
        return Array.isArray(parsed) ? parsed.filter((x) => typeof x === "string").slice(0, maxRecent) : [];
      } catch {
        return [];
      }
    }

    function saveRecent(id) {
      if (!id) return;
      try {
        const next = [id, ...loadRecent().filter((x) => x !== id)].slice(0, maxRecent);
        localStorage.setItem(storageKey, JSON.stringify(next));
      } catch {
        /* tryb prywatny lub brak miejsca */
      }
    }

    // ── DOM (tworzony raz, ukryty przez [hidden], 0 ms pokazywania) ──
    const backdrop = document.createElement("div");
    backdrop.className = "cp-backdrop";
    backdrop.id = "cmdPaletteBackdrop";
    backdrop.hidden = true;
    backdrop.setAttribute("role", "dialog");
    backdrop.setAttribute("aria-modal", "true");

    const dialog = document.createElement("div");
    dialog.className = "cp-dialog";

    const head = document.createElement("div");
    head.className = "cp-head";

    const searchIco = document.createElement("span");
    searchIco.className = "cp-search-ico";
    searchIco.setAttribute("aria-hidden", "true");
    searchIco.innerHTML = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="11" cy="11" r="7"/><path d="m21 21-4.3-4.3"/></svg>';

    const input = document.createElement("input");
    input.type = "text";
    input.id = "cmdPaletteInput";
    input.className = "cp-input";
    input.autocomplete = "off";
    input.spellcheck = false;
    input.setAttribute("enterkeyhint", "go");
    input.setAttribute("role", "combobox");
    input.setAttribute("aria-autocomplete", "list");
    input.setAttribute("aria-expanded", "true");
    input.setAttribute("aria-controls", "cmdPaletteList");

    const clearBtn = document.createElement("button");
    clearBtn.type = "button";
    clearBtn.className = "cp-clear";
    clearBtn.hidden = true;
    clearBtn.textContent = "×";

    const closeBtn = document.createElement("button");
    closeBtn.type = "button";
    closeBtn.className = "cp-close";
    closeBtn.textContent = "Esc";

    head.append(searchIco, input, clearBtn, closeBtn);

    const list = document.createElement("div");
    list.className = "cp-list";
    list.id = "cmdPaletteList";
    list.setAttribute("role", "listbox");

    const foot = document.createElement("div");
    foot.className = "cp-foot";
    foot.setAttribute("aria-hidden", "true");

    const live = document.createElement("div");
    live.className = "cp-sr";
    live.setAttribute("role", "status");
    live.setAttribute("aria-live", "polite");

    dialog.append(head, list, foot, live);
    backdrop.append(dialog);
    document.body.append(backdrop);

    // ── stan ──
    let openState = false;
    /** @type {HTMLElement | null} */
    let prevFocus = null;
    /** @type {any[]} */
    let flatItems = [];
    /** @type {HTMLButtonElement[]} */
    let flatEls = [];
    let activeIdx = -1;

    function syncChromeText() {
      const lbl = typeof o.label === "function" ? o.label() : tr("label");
      const ph = typeof o.placeholder === "function" ? o.placeholder() : tr("placeholder");
      backdrop.setAttribute("aria-label", lbl);
      input.placeholder = ph;
      input.setAttribute("aria-label", ph);
      clearBtn.setAttribute("aria-label", tr("clear"));
      closeBtn.textContent = tr("close");
      closeBtn.setAttribute("aria-label", tr("closeAria"));
      foot.innerHTML =
        `<span class="cp-foot-keys">` +
        `<span class="cp-foot-hint"><kbd class="cp-kbd">↑↓</kbd> ${escapeHtml(tr("navHint"))}</span>` +
        `<span class="cp-foot-hint"><kbd class="cp-kbd">↵</kbd> ${escapeHtml(tr("runHint"))}</span>` +
        `<span class="cp-foot-hint"><kbd class="cp-kbd">Esc</kbd> ${escapeHtml(tr("escHint"))}</span>` +
        `</span>`;
    }

    function escapeHtml(s) {
      return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
    }

    function isItemDisabled(item) {
      return typeof item.disabled === "function" ? !!item.disabled() : !!item.disabled;
    }

    function buildSections(rawQuery) {
      const q = rawQuery.trim();
      const normQ = normalizeText(q);
      const qTokens = tokenize(normQ);
      const allCommands = typeof o.getCommands === "function" ? o.getCommands() : [];
      const recentIds = loadRecent();
      /** @type {{ id: string, title: string, items: any[] }[]} */
      const sections = [];

      if (!normQ) {
        // Stan pusty: Ostatnio używane (do 5) + najważniejsze polecenia startowe (bez dubli)
        const byId = new Map(allCommands.map((c) => [c.id, c]));
        const recentItems = recentIds.map((id) => byId.get(id)).filter((c) => c && !c.hiddenWhenEmpty);
        const usedIds = new Set(recentItems.map((c) => c.id));
        if (recentItems.length) {
          sections.push({ id: "recent", title: tr("recentSection"), items: recentItems });
        }
        const starters = allCommands.filter((c) => c.starter && !usedIds.has(c.id));
        const rest = allCommands.filter((c) => !c.starter && !usedIds.has(c.id));
        const primary = starters.length ? starters.concat(rest.slice(0, Math.max(0, 12 - starters.length))) : allCommands.filter((c) => !usedIds.has(c.id)).slice(0, 12);
        if (primary.length) {
          sections.push({
            id: "tools",
            title: recentItems.length ? tr("suggestedSection") : tr("toolsSection"),
            items: primary,
          });
        }
      } else {
        const recentSet = new Set(recentIds);
        const scored = [];
        for (let i = 0; i < allCommands.length; i++) {
          const item = allCommands[i];
          const s = scoreCommand(item, normQ, qTokens);
          if (s <= 0) continue;
          const disabled = isItemDisabled(item);
          const adj = s + (recentSet.has(item.id) ? 15 : 0) - (disabled ? 120 : 0);
          scored.push({ item, score: adj });
        }
        scored.sort((a, b) => b.score - a.score || String(a.item.label).localeCompare(String(b.item.label)));
        if (scored.length) {
          sections.push({
            id: "tools",
            title: tr("toolsSection"),
            items: scored.map((x) => x.item),
          });
        }
      }

      if (typeof o.getExtraSections === "function") {
        const extras = o.getExtraSections(q, normQ) || [];
        for (let i = 0; i < extras.length; i++) {
          const sec = extras[i];
          if (sec && Array.isArray(sec.items) && sec.items.length) {
            sections.push(sec);
          }
        }
      }

      return sections;
    }

    function setActive(idx, optsScroll) {
      if (!flatEls.length) {
        activeIdx = -1;
        input.removeAttribute("aria-activedescendant");
        return;
      }
      const next = ((idx % flatEls.length) + flatEls.length) % flatEls.length;
      if (activeIdx >= 0 && flatEls[activeIdx]) {
        flatEls[activeIdx].setAttribute("aria-selected", "false");
      }
      activeIdx = next;
      const el = flatEls[activeIdx];
      el.setAttribute("aria-selected", "true");
      input.setAttribute("aria-activedescendant", el.id);
      if (optsScroll !== false && typeof el.scrollIntoView === "function") {
        el.scrollIntoView({ block: "nearest" });
      }
    }

    function render() {
      const q = input.value;
      clearBtn.hidden = q.length === 0;
      const sections = buildSections(q);
      flatItems = [];
      flatEls = [];
      activeIdx = -1;

      if (!sections.length) {
        const empty = document.createElement("div");
        empty.className = "cp-empty";
        empty.textContent = tr("noResults");
        list.replaceChildren(empty);
        input.removeAttribute("aria-activedescendant");
        live.textContent = tr("noResults");
        return;
      }

      const frag = document.createDocumentFragment();
      for (let si = 0; si < sections.length; si++) {
        const sec = sections[si];
        const group = document.createElement("div");
        group.className = "cp-group";
        group.setAttribute("role", "group");
        const titleId = `cpGrp-${si}`;
        group.setAttribute("aria-labelledby", titleId);

        const titleEl = document.createElement("div");
        titleEl.className = "cp-group-title";
        titleEl.id = titleId;
        titleEl.textContent = sec.title;
        group.append(titleEl);

        for (let ii = 0; ii < sec.items.length; ii++) {
          const item = sec.items[ii];
          const globalIdx = flatItems.length;
          const disabled = isItemDisabled(item);

          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = "cp-item";
          btn.id = `cpOpt-${globalIdx}`;
          btn.tabIndex = -1;
          btn.setAttribute("role", "option");
          btn.setAttribute("aria-selected", "false");
          if (disabled) btn.setAttribute("aria-disabled", "true");
          if (item.id) btn.dataset.cpId = item.id;
          if (sec.id) btn.dataset.cpSec = sec.id;

          const ico = document.createElement("span");
          ico.className = "cp-item-ico";
          ico.setAttribute("aria-hidden", "true");
          ico.innerHTML = `<svg viewBox="0 0 24 24">${item.icon || DEFAULT_ICON}</svg>`;

          const body = document.createElement("span");
          body.className = "cp-item-body";

          const lbl = document.createElement("span");
          lbl.className = "cp-item-label";
          lbl.textContent = String(item.label || "");
          body.append(lbl);

          const subText = disabled && item.disabledReason
            ? (typeof item.disabledReason === "function" ? item.disabledReason() : item.disabledReason)
            : (item.path || item.subtitle || "");
          if (subText) {
            const sub = document.createElement("span");
            sub.className = `cp-item-sub${item.monoSub ? " cp-mono" : ""}`;
            sub.textContent = String(subText);
            body.append(sub);
          }

          btn.append(ico, body);

          const meta = document.createElement("span");
          meta.className = "cp-item-meta";
          if (disabled) {
            const b = document.createElement("span");
            b.className = "cp-badge";
            b.textContent = tr("unavailable");
            meta.append(b);
          } else if (item.badge) {
            const b = document.createElement("span");
            b.className = `cp-badge${item.badgeCurrent ? " is-current" : ""}`;
            b.textContent = String(item.badge);
            meta.append(b);
          }
          if (item.shortcut) {
            const kbd = document.createElement("kbd");
            kbd.className = "cp-kbd";
            kbd.textContent = formatShortcut(item.shortcut);
            meta.append(kbd);
          }
          if (meta.childNodes.length) btn.append(meta);

          btn.addEventListener("pointermove", (e) => {
            if (e.pointerType === "mouse" && activeIdx !== globalIdx) {
              setActive(globalIdx, false);
            }
          });
          btn.addEventListener("click", (e) => {
            e.preventDefault();
            executeIndex(globalIdx);
          });

          group.append(btn);
          flatItems.push(item);
          flatEls.push(btn);
        }
        frag.append(group);
      }

      list.replaceChildren(frag);
      list.scrollTop = 0;

      // Wybierz pierwszą dostępną pozycję (albo 0, jeśli wszystkie niedostępne)
      const firstEnabled = flatItems.findIndex((it) => !isItemDisabled(it));
      setActive(firstEnabled >= 0 ? firstEnabled : 0, false);
      live.textContent = tr("resultsCount", { n: flatItems.length });
    }

    function executeIndex(idx) {
      const item = flatItems[idx];
      if (!item || isItemDisabled(item)) return;
      if (item.remember !== false && item.id) {
        saveRecent(item.id);
      }
      // Zamykamy natychmiast PRZED wykonaniem, bez przywracania starego fokusu — akcja może ustawić nowy fokus
      close({ restoreFocus: false });
      try {
        if (typeof item.run === "function") item.run();
        if (typeof o.onRun === "function") o.onRun(item);
      } catch (err) {
        console.error("[CommandPalette] Błąd wykonania polecenia:", item.id, err);
      }
    }

    function open(initialQuery) {
      if (openState) {
        input.focus();
        return;
      }
      prevFocus = document.activeElement instanceof HTMLElement ? document.activeElement : null;
      openState = true;
      syncChromeText();
      input.value = typeof initialQuery === "string" ? initialQuery : "";
      backdrop.hidden = false;
      render();
      input.focus();
      if (input.value) input.setSelectionRange(input.value.length, input.value.length);
    }

    function close(closeOpts) {
      if (!openState) return;
      const restoreFocus = !closeOpts || closeOpts.restoreFocus !== false;
      openState = false;
      backdrop.hidden = true;
      const target = prevFocus;
      prevFocus = null;
      if (restoreFocus && target && target.isConnected) {
        try { target.focus(); } catch { /* element nie może przyjąć fokusu */ }
      }
    }

    function toggle() {
      if (openState) close({ restoreFocus: true });
      else open();
    }

    // ── zdarzenia wewnątrz palety ──
    input.addEventListener("input", render);

    clearBtn.addEventListener("click", () => {
      input.value = "";
      render();
      input.focus();
    });

    closeBtn.addEventListener("click", () => close({ restoreFocus: true }));

    backdrop.addEventListener("pointerdown", (e) => {
      if (e.target === backdrop) {
        e.preventDefault();
        close({ restoreFocus: true });
      }
    });

    dialog.addEventListener("pointerdown", (e) => {
      const target = e.target instanceof Element ? e.target : null;
      if (target && !target.closest("input, button")) {
        e.preventDefault();
      }
    });

    dialog.addEventListener("keydown", (e) => {
      if (!openState) return;
      if (e.key === "Escape") {
        e.preventDefault();
        e.stopPropagation();
        close({ restoreFocus: true });
        return;
      }
      if (e.key === "ArrowDown") {
        e.preventDefault();
        e.stopPropagation();
        setActive(activeIdx + 1, true);
        return;
      }
      if (e.key === "ArrowUp") {
        e.preventDefault();
        e.stopPropagation();
        setActive(activeIdx - 1, true);
        return;
      }
      if (e.key === "Home" && document.activeElement !== input) {
        e.preventDefault();
        setActive(0, true);
        return;
      }
      if (e.key === "End" && document.activeElement !== input) {
        e.preventDefault();
        setActive(flatEls.length - 1, true);
        return;
      }
      if (e.key === "Enter") {
        if (document.activeElement === closeBtn || document.activeElement === clearBtn) return;
        e.preventDefault();
        e.stopPropagation();
        if (activeIdx >= 0) executeIndex(activeIdx);
        return;
      }
      // Focus trap (Tab zostaje wewnątrz okna: pole ↔ wyczyść ↔ zamknij)
      if (e.key === "Tab") {
        const focusables = [input, ...(clearBtn.hidden ? [] : [clearBtn]), closeBtn];
        const cur = focusables.indexOf(/** @type {any} */ (document.activeElement));
        const next = cur < 0 ? 0 : (cur + (e.shiftKey ? -1 : 1) + focusables.length) % focusables.length;
        e.preventDefault();
        focusables[next].focus();
      }
    });

    // ── globalny skrót ⌘K / Ctrl+K oraz Escape gdy paleta jest otwarta (capture) ──
    function onGlobalKeyDown(e) {
      if (openState && e.key === "Escape") {
        e.preventDefault();
        e.stopPropagation();
        close({ restoreFocus: true });
        return;
      }
      if (o.shortcut === false) return;
      if (!isPrimaryMod(e) || e.altKey || e.shiftKey) return;
      const isK = e.code === "KeyK" || (typeof e.key === "string" && e.key.toLowerCase() === "k");
      if (!isK) return;
      if (openState) {
        e.preventDefault();
        e.stopPropagation();
        close({ restoreFocus: true });
        return;
      }
      if (typeof o.canOpen === "function" && !o.canOpen(e)) return;
      e.preventDefault();
      e.stopPropagation();
      open();
    }

    document.addEventListener("keydown", onGlobalKeyDown, true);

    return {
      open,
      close,
      toggle,
      isOpen: () => openState,
      refresh: () => { if (openState) { syncChromeText(); render(); } },
      destroy: () => {
        document.removeEventListener("keydown", onGlobalKeyDown, true);
        backdrop.remove();
      },
    };
  }

  return {
    createCommandPalette,
    normalizeText,
    scoreCommand,
  };
})();
