// @ts-check
// App bootstrap: event wiring, initial render, and runtime startup.

scheduleCursorHintInit();

panelToggle.addEventListener("click", toggleSidebar);
if (panelHandle) panelHandle.addEventListener("click", toggleSidebar);
if (sidebarScrim) sidebarScrim.addEventListener("click", () => setSidebarOpen(false));
document.querySelectorAll("details.panel").forEach((/** @type {HTMLDetailsElement} */ det) => {
  det.addEventListener("toggle", () => {
    renderShownAnalyses(det.id); // to, co pominięto, gdy panel był zwinięty
    if (!isSidebarOpen()) return;
    requestAnimationFrame(() => syncSidebarHandle()); // [EN] :has() width changes — no resize event; keep handle aligned
    window.setTimeout(() => syncSidebarHandle(), 260);
  });
});
if (sectionNavigatorEl) {
  sectionNavigatorEl.addEventListener("click", (e) => {
    const btn = /** @type {HTMLElement | null} */ (/** @type {HTMLElement} */ (e.target).closest("button[data-section-index]"));
    if (!btn) return;
    const idx = parseInt(btn.dataset.sectionIndex || "", 10);
    if (!Number.isFinite(idx) || idx < 0 || idx >= currentSections.length) return;
    focusSection(currentSections[idx]);
  });
}
if (repeatBlockDetectorEl) {
  repeatBlockDetectorEl.addEventListener("click", (e) => {
    const btn = /** @type {HTMLElement | null} */ (/** @type {HTMLElement} */ (e.target).closest("button[data-repeat-group-index]"));
    if (!btn) return;
    const groupIndex = parseInt(btn.dataset.repeatGroupIndex || "", 10);
    const blockIndex = parseInt(btn.dataset.repeatBlockIndex || "", 10);
    if (!Number.isFinite(groupIndex) || !Number.isFinite(blockIndex)) return;
    focusRepeatingBlock(groupIndex, blockIndex);
  });
}
if (durationAnalysisSummaryEl) {
  durationAnalysisSummaryEl.addEventListener("click", (e) => {
    e.stopPropagation();
    const btn = /** @type {HTMLElement | null} */ (/** @type {HTMLElement} */ (e.target).closest("button[data-duration-action]"));
    if (!btn) return;
    const action = btn.dataset.durationAction;

    if (action === "toggle-long" && canUseLongView()) {
      tableViewMode = tableViewMode === "long" ? "wide" : "long";
      manualColumnWidths = {};
      withSceneTransition(() => {
        scheduleViewRefresh({ table: true, analyses: true, sync: true });
      });
      toast(tableViewMode === "long" ? t("wideLongOn") : t("wideLongOff"), "info");
      return;
    }

    if (action === "reset-filters") {
      resetFiltersBtn.click();
    }
  });
  durationAnalysisSummaryEl.addEventListener("change", (e) => {
    e.stopPropagation();
    const control = /** @type {HTMLInputElement | null} */ (/** @type {HTMLElement} */ (e.target).closest("[data-duration-control]"));
    if (!control) return;
    const kind = control.dataset.durationControl;
    if (kind === "status") {
      durationAnalysisState.statusFilter = control.value || "all";
    } else if (kind === "sort") {
      durationAnalysisState.sortMetric = control.value || "avg";
    } else if (kind === "count") {
      const next = parseInt(control.value || "14", 10);
      durationAnalysisState.showCount = Number.isFinite(next) && next > 0 ? next : 14;
    }
    scheduleViewRefresh({ analyses: true });
  });
}
if (durationAnalysisListEl) {
  durationAnalysisListEl.addEventListener("click", (e) => {
    e.stopPropagation();
    const btn = /** @type {HTMLElement | null} */ (/** @type {HTMLElement} */ (e.target).closest("button[data-duration-action='filter-entity']"));
    if (!btn) return;
    const entity = (btn.dataset.durationEntity || "").trim();
    if (!entity) return;
    searchQueryEl.value = entity;
    filtersCommitted = true;
    applyFilters();
    sortRows();
    scheduleViewRefresh({ table: true, analyses: true, formula: true, filterBadge: true });
    toast(t("filteredFor", { value: entity }), "info");
  });
}
if (monthlySummaryEl) {
  const withScroll = (fn) => {
    const sb = document.querySelector(".sidebar");
    const savedScroll = sb ? sb.scrollTop : 0;
    fn();
    renderMonthlySummary();
    if (sb) sb.scrollTop = savedScroll;
  };
  monthlySummaryEl.addEventListener("change", (e) => {
    const control = /** @type {HTMLInputElement | null} */ (/** @type {HTMLElement} */ (e.target).closest("[data-monthly-control]"));
    if (!control) return;
    e.stopPropagation();
    const kind = control.dataset.monthlyControl;
    withScroll(() => {
      if (kind === "metric") monthlySummaryState.metric = control.value || "occurrences";
      else if (kind === "months") monthlySummaryState.months = parseInt(control.value, 10);
      else if (kind === "anchor") monthlySummaryState.anchor = control.value === "today" ? "today" : "data";
      else if (kind === "split") monthlySummaryState.split = control.checked;
      else if (kind === "gap") monthlySummaryState.gap = control.checked;
    });
  });
  // chipy multi-wyboru: kolumny dat (min. 1) oraz kolumny miary (min. 1, jeśli już są wybrane)
  monthlySummaryEl.addEventListener("click", (e) => {
    const dateChip = /** @type {HTMLElement} */ (e.target).closest("[data-monthly-datecol]");
    const measChip = /** @type {HTMLElement} */ (e.target).closest("[data-monthly-measurecol]");
    const chip = /** @type {HTMLElement} */ (dateChip || measChip);
    if (!chip) return;
    e.stopPropagation();
    const stateKey = dateChip ? "dateCols" : "measureCols";
    const idx = parseInt(chip.dataset[dateChip ? "monthlyDatecol" : "monthlyMeasurecol"] ?? "", 10);
    const cur = Array.isArray(monthlySummaryState[stateKey]) ? monthlySummaryState[stateKey].slice() : [];
    const pos = cur.indexOf(idx);
    if (pos >= 0) { if (cur.length > 1) cur.splice(pos, 1); } // zostaw co najmniej jedną
    else cur.push(idx);
    withScroll(() => { monthlySummaryState[stateKey] = cur; });
  });
}

if (aggregationWorkbenchSummaryEl) {
  aggregationWorkbenchSummaryEl.addEventListener("change", (e) => {
    e.stopPropagation();
    // przewija się wewnętrzny .sidebar-scroll (pasek szukajki nad nim stoi w miejscu)
    const sidebarEl = document.querySelector(".sidebar-scroll") || document.querySelector(".sidebar");
    const savedSidebarScroll = sidebarEl ? sidebarEl.scrollTop : 0;
    const control = /** @type {HTMLInputElement | null} */ (/** @type {HTMLElement} */ (e.target).closest("[data-aggregation-control]"));
    if (!control) return;
    const kind = control.dataset.aggregationControl;
    if (kind === "source") aggregationWorkbenchState.sourceMode = control.value || "auto";
    if (kind === "scope") aggregationWorkbenchState.scopeMode = control.value || "filtered";
    if (kind === "header") {
      aggregationWorkbenchState.headerRowChoice = control.value === "manual" ? "manual" : "auto";
      if (aggregationWorkbenchState.headerRowChoice === "manual") {
        const fallbackRow = Number.isFinite(aggregationWorkbenchState.customHeaderRow) && aggregationWorkbenchState.customHeaderRow > 0
          ? aggregationWorkbenchState.customHeaderRow
          : currentHeaderRow;
        aggregationWorkbenchState.customHeaderRow = fallbackRow;
      }
    }
    if (kind === "header-number") {
      const next = parseInt(control.value || "", 10);
      if (!Number.isFinite(next) || next < 1) {
        toast(t("positiveHeaderRow"), "warning");
        control.value = String(aggregationWorkbenchState.customHeaderRow || currentHeaderRow);
        return;
      }
      if (!isValidAggregationHeaderRow(next)) {
        toast(t("invalidHeaderRow", { row: next }), "error");
        control.value = String(aggregationWorkbenchState.customHeaderRow || currentHeaderRow);
        return;
      }
      aggregationWorkbenchState.customHeaderRow = next;
      aggregationWorkbenchState.headerRowChoice = "manual";
    }
    if (kind === "measure-pick") {
      // Obsluzone przez event click na przycisku
      return;
    }
    if (kind === "aggregation") aggregationWorkbenchState.aggregation = control.value || "count";
    if (kind === "match") aggregationWorkbenchState.matchMode = control.value || "contains";
    if (kind === "groupmode") aggregationWorkbenchState.groupMode = control.value || "exact";
    if (kind === "grouppattern") aggregationWorkbenchState.groupPattern = control.value || "";
    if (kind === "measurefilter") {
      aggregationWorkbenchState.measureFilterMode = control.value || "all";
      const valueInput = aggregationWorkbenchSummaryEl.querySelector("[data-aggregation-control=\"measurefilter-value\"]");
      if (valueInput) {
        /** @type {HTMLElement} */ (valueInput).style.display = aggregationWorkbenchState.measureFilterMode === "all" ? "none" : "inline-block";
      }
    }
    if (kind === "measurefilter-value") {
      aggregationWorkbenchState.measureFilterValue = control.value || "";
    }
    if (kind === "count") {
      const next = parseInt(control.value || "20", 10);
      aggregationWorkbenchState.showCount = Number.isFinite(next) && next > 0 ? next : 20;
    }
    if (kind === "having") {
      aggregationWorkbenchState.havingMode = control.value || "all";
      const valueInput = aggregationWorkbenchSummaryEl.querySelector("[data-aggregation-control=\"having-value\"]");
      if (valueInput) {
        /** @type {HTMLElement} */ (valueInput).style.display = aggregationWorkbenchState.havingMode === "all" ? "none" : "inline-block";
      }
    }
    if (kind === "having-value") {
      const next = parseFloat(control.value || "0");
      aggregationWorkbenchState.havingValue = Number.isFinite(next) && next >= 0 ? next : 10;
    }
    renderAggregationWorkbench();
    if (sidebarEl) sidebarEl.scrollTop = savedSidebarScroll;
  });

  aggregationWorkbenchSummaryEl.addEventListener("click", (e) => {
    if (/** @type {HTMLElement} */ (e.target).closest("[data-aggregation-control=\"measure-pick\"]")) {
      e.stopPropagation();
      openMeasurePicker();
      return;
    }
    if (/** @type {HTMLElement} */ (e.target).closest("[data-aggregation-control=\"groupby-pick\"]")) {
      e.stopPropagation();
      openGroupByPicker();
    }
  });
}
if (aggregationWorkbenchListEl) {
  aggregationWorkbenchListEl.addEventListener("change", (e) => {
    const opsToggle = /** @type {HTMLInputElement | null} */ (/** @type {HTMLElement} */ (e.target).closest("[data-aggregation-control='result-search-ops']"));
    if (opsToggle) {
      aggregationWorkbenchState.resultSearchOperators = !!opsToggle.checked;
      // Zapytanie zostaje — zmienia się tylko sposób jego czytania, więc od razu
      // widać różnicę na tej samej frazie.
      renderAggregationWorkbench();
      return;
    }
    const control = /** @type {HTMLInputElement | null} */ (/** @type {HTMLElement} */ (e.target).closest("[data-aggregation-control='match']"));
    if (!control) return;
    aggregationWorkbenchState.matchMode = control.value || "contains";
    // Zsynchronizuj wszystkie inne selekty match w kartach
    aggregationWorkbenchListEl.querySelectorAll("[data-aggregation-control='match']").forEach((sel) => {
      /** @type {HTMLInputElement} */ (sel).value = aggregationWorkbenchState.matchMode;
    });
  });
  aggregationWorkbenchListEl.addEventListener("keydown", (e) => {
    if (/** @type {HTMLElement} */ (e.target).classList.contains("aggregation-result-search") && e.key === "Enter") {
      e.preventDefault();
      aggregationWorkbenchState.resultSearch = /** @type {HTMLInputElement} */ (e.target).value || "";
      renderAggregationWorkbench();
    }
  });
  aggregationWorkbenchListEl.addEventListener("click", (e) => {
    e.stopPropagation();
    const btn = /** @type {HTMLElement | null} */ (/** @type {HTMLElement} */ (e.target).closest("button[data-aggregation-action='filter-group']"));
    if (!btn) return;
    const value = (btn.dataset.aggregationValue || "").trim();
    if (!value) return;
    searchQueryEl.value = value;
    if (filterModeEl) {
      filterModeEl.value = aggregationWorkbenchState.matchMode === "exact" ? "equals" : "contains";
    }
    filtersCommitted = true;
    applyFilters();
    sortRows();
    scheduleViewRefresh({ table: true, analyses: true, formula: true, filterBadge: true });
    toast(t("filteredFor", { value }), "info");
  });
}
if (columnProfilerEl) {
  columnProfilerEl.addEventListener("click", (e) => {
    const btn = /** @type {HTMLElement | null} */ (/** @type {HTMLElement} */ (e.target).closest("button[data-profile-col-index]"));
    if (!btn) return;
    const colIdx = parseInt(btn.dataset.profileColIndex || "", 10);
    if (!Number.isFinite(colIdx)) return;
    focusColumnProfile(colIdx);
  });
}
if (sheetInspectorSummaryEl) {
  sheetInspectorSummaryEl.addEventListener("click", (e) => {
    const btn = /** @type {HTMLElement | null} */ (/** @type {HTMLElement} */ (e.target).closest("button[data-inspector-action]"));
    if (!btn) return;
    const action = btn.dataset.inspectorAction;

    if (action === "set-header") {
      const headerRow = parseInt(btn.dataset.inspectorHeaderRow || "", 10);
      if (!Number.isFinite(headerRow)) return;
      if (autoHeaderRowEl) autoHeaderRowEl.checked = false;
      headerRowEl.value = String(headerRow);
      loadBtn.click();
      return;
    }

    if (action === "toggle-long" && canUseLongView()) {
      tableViewMode = tableViewMode === "long" ? "wide" : "long";
      manualColumnWidths = {};
      withSceneTransition(() => {
        scheduleViewRefresh({ table: true, analyses: true, sync: true });
      });
      toast(tableViewMode === "long" ? t("wideLongOn") : t("wideLongOff"), "info");
      return;
    }

    if (action === "focus-col") {
      const colIdx = parseInt(btn.dataset.profileColIndex || "", 10);
      if (!Number.isFinite(colIdx)) return;
      focusColumnProfile(colIdx);
    }
  });
}
if (formulaWorkbenchListEl) {
  formulaWorkbenchListEl.addEventListener("click", (e) => {
    const btn = /** @type {HTMLElement | null} */ (/** @type {HTMLElement} */ (e.target).closest("button[data-formula-address]"));
    if (!btn) return;
    focusFormulaEntry(btn.dataset.formulaAddress || "");
  });
}
if (kpiListEl) {
  kpiListEl.addEventListener("click", (e) => {
    const btn = /** @type {HTMLElement | null} */ (/** @type {HTMLElement} */ (e.target).closest("button[data-kpi-address]"));
    if (!btn) return;
    focusKpiEntry(btn.dataset.kpiAddress || "");
  });
}
if (wideLongToggleEl) {
  wideLongToggleEl.addEventListener("click", () => {
    if (!canUseLongView()) return;
    tableViewMode = tableViewMode === "long" ? "wide" : "long";
    manualColumnWidths = {};
    withSceneTransition(() => {
      scheduleViewRefresh({ table: true, analyses: true, sync: true });
    });
    toast(tableViewMode === "long" ? t("wideLongOn") : t("wideLongOff"), "info");
  });
}
if (freezeHeadersEl) {
  freezeHeadersEl.addEventListener("change", () => {
    applyFreezeHeaders();
    rememberSheetFreeze();
    toast(freezeHeadersEl.checked ? t("freezeHeadersOn") : t("freezeHeadersOff"), "info");
  });
  applyFreezeHeaders();
}
[showFontColorsEl, showCellFillsEl, showCellFontsEl, showCellBordersEl, showConditionalFormattingEl, showSubheadersEl, smartColWidthsEl].forEach((el) => {
  if (!el) return;
  el.addEventListener("change", () => {
    syncCellStyleFlags();
    saveCellStylePreferences();
    renderActiveTable();
  });
});
if (wrapCellsEl) {
  wrapCellsEl.addEventListener("change", () => {
    applyWrapCells();
    saveCellStylePreferences();
    // Nowy silnik mierzy wysokości zawiniętych wierszy, ale ich pamięć zależy od zawijania
    // (klucz środowiska w computeRenderEnvKey) — trzeba przerysować, żeby ją odświeżyć.
    if (typeof swbVirt !== "undefined" && swbVirt.enabled() && currentHeaders.length) renderActiveTable();
  });
}
if (virtRowsEl && typeof swbVirt !== "undefined") {
  // „Limit wierszy” dotyczy tylko starego rysowania — przy nowym silniku widać wszystkie wiersze,
  // więc pole tylko by myliło (dawniej: „nic nie robi”).
  const syncMaxRowsField = () => {
    const field = maxRowsEl && maxRowsEl.closest("label");
    if (field) field.hidden = swbVirt.enabled();
  };
  virtRowsEl.checked = swbVirt.enabled();
  syncMaxRowsField();
  virtRowsEl.addEventListener("change", () => {
    swbVirt.setEnabled(virtRowsEl.checked);
    syncMaxRowsField();
    if (swbVirt.isForcedByUrl()) toast(t("virtForcedByUrl"), "info");
    if (currentHeaders.length) renderActiveTable();
  });
}
if (rowHeightAllEl) {
  let _rowHeightRenderTid;
  rowHeightAllEl.addEventListener("input", () => {
    applyRowHeightAllPreference();
    clearTimeout(_rowHeightRenderTid);
    _rowHeightRenderTid = setTimeout(renderActiveTable, 200); // debounce — pełny render tylko po pauzie wpisywania
  });
}
if (colWidthAllEl) {
  let _colWidthRenderTid;
  colWidthAllEl.addEventListener("input", () => {
    applyColWidthAllPreference();
    clearTimeout(_colWidthRenderTid);
    _colWidthRenderTid = setTimeout(renderActiveTable, 200);
  });
}
if (freezeFirstColEl) {
  freezeFirstColEl.addEventListener("change", () => {
    applyFreezeFirstColumn();
    syncFreezeCountField();
    if (!rememberSheetFreeze()) saveCellStylePreferences(); // bez pliku: domyślne ustawienie
  });
}
const freezeColCountEl = /** @type {HTMLInputElement | null} */ (document.getElementById("freezeColCount"));
if (freezeColCountEl) {
  freezeColCountEl.addEventListener("change", () => {
    setFrozenColCount(freezeColCountEl.value);
    freezeColCountEl.value = String(frozenColCount); // poza 1–10 → przycięte
    applyFreezeFirstColumn();
    rememberSheetFreeze();
  });
}
syncFreezeCountField();
if (autoFillFormulasEl) {
  autoFillFormulasEl.addEventListener("change", () => {
    syncCellStyleFlags();
    saveCellStylePreferences();
  });
}
if (recalcDatesEl) {
  recalcDatesEl.addEventListener("change", () => {
    syncCellStyleFlags();
    saveCellStylePreferences();
    rebuildCurrentSheetData(); // przeliczanie dzieje się w buildRows → trzeba odbudować dane
  });
}
// „Podświetl pasujące komórki" — wspólny stan dla filtra tekstowego i dat (oba checkboxy
// trzymane w zgodzie); podświetla od razu, ale nie ukrywa wierszy dopóki nie kliknięto „Filtruj".
[highlightMatchCellsEl, highlightMatchCellsDateEl].forEach((el) => {
  if (!el) return;
  el.addEventListener("change", () => {
    const on = !!el.checked;
    if (highlightMatchCellsEl) highlightMatchCellsEl.checked = on;
    if (highlightMatchCellsDateEl) highlightMatchCellsDateEl.checked = on;
    if (!currentHeaders.length) return;
    applyFilters();
    sortRows();
    renderActiveTable();
    updateFilterBadge();
  });
});
window.addEventListener("resize", () => {
  syncTableViewportHeight();
  syncFrozenHeaderMetrics();
}, { passive: true });
window.addEventListener("orientationchange", () => {
  window.setTimeout(() => {
    syncTableViewportHeight();
    syncFrozenHeaderMetrics();
  }, 120);
}, { passive: true });
syncTableViewportHeight();
if (readingToggle) {
  readingToggle.addEventListener("click", () => {
    const enabled = !rootEl.classList.contains("reading");
    setReadingMode(enabled);
  });
}
const _debouncedRenderFormula = (() => {
  let _tid;
  return () => { clearTimeout(_tid); _tid = setTimeout(renderFormulaWorkbench, 280); };
})();
[formulaSearchEl, formulaFilterEl, formulaFunctionFilterEl].forEach((el) => {
  if (!el) return;
  el.addEventListener("input", _debouncedRenderFormula);
  el.addEventListener("change", renderFormulaWorkbench);
});

document.addEventListener("click", (e) => {
  if (!isSidebarOpen()) return;
  // Klik poza panelem zamyka go TYLKO w trybie drawer (telefon / tablet w pionie).
  // Na desktopie i tablecie w poziomie panel jest stały — klik w tabelę go nie chowa.
  if (typeof sidebarIsDrawer === "function" && !sidebarIsDrawer()) return;
  if (sidebarEl && sidebarEl.contains(/** @type {Node} */ (e.target))) return;
  if (panelToggle && panelToggle.contains(/** @type {Node} */ (e.target))) return;
  if (panelHandle && panelHandle.contains(/** @type {Node} */ (e.target))) return;
  // szyna i wstążka (rail.js, ribbon.js) same otwierają panel — ich klik go nie zamyka
  // telefon (etap 7b/7c): rząd poleceń, arkusz kart i ⋯ też otwierają panele
  if (/** @type {HTMLElement} */ (e.target).closest && /** @type {HTMLElement} */ (e.target).closest("#sidebarRail, #ribbon, #phBottom, #phSheet, #appMenu, .ch-dialog")) return; // .ch-dialog: wykres na pełnym ekranie wraca do panelu
  if (columnPickerEl && !columnPickerEl.classList.contains("hidden") && columnPickerEl.contains(/** @type {Node} */ (e.target))) return;
  if (quickSearchPopupEl && !quickSearchPopupEl.classList.contains("hidden") && quickSearchPopupEl.contains(/** @type {Node} */ (e.target))) return;
  setSidebarOpen(false);
});


// Upuszczenie pliku w dowolnym miejscu okna (etap 8, jak Documents Workbench app-frame.js). Strefa w panelu
// i pola, które same obsługują upuszczenie, robią to wcześniej (defaultPrevented).
{
  let dragDepth = 0;
  const hasFiles = (e) => Array.from(e.dataTransfer?.types || []).includes("Files");
  window.addEventListener("dragenter", (e) => { if (!hasFiles(e)) return; dragDepth++; document.body.classList.add("drag-active"); });
  window.addEventListener("dragleave", () => { dragDepth = Math.max(0, dragDepth - 1); if (!dragDepth) document.body.classList.remove("drag-active"); });
  window.addEventListener("dragover", (e) => { if (hasFiles(e)) e.preventDefault(); });
  window.addEventListener("drop", async (e) => {
    dragDepth = 0;
    document.body.classList.remove("drag-active");
    if (e.defaultPrevented || !hasFiles(e)) return;
    e.preventDefault();
    const file = e.dataTransfer?.files[0];
    if (!file) return;
    if (typeof confirmReloadWithUnsaved === "function" && typeof hasUnsavedChanges !== "undefined" && hasUnsavedChanges && !(await confirmReloadWithUnsaved())) return;
    handleFile(file).then((ok) => { if (ok) openDefaultSheet(); });
  });
}

dropZone.addEventListener("dragover", (e) => {
  e.preventDefault();
  dropZone.classList.add("dragover");
});

dropZone.addEventListener("dragleave", () => {
  dropZone.classList.remove("dragover");
});

dropZone.addEventListener("drop", (e) => {
  e.preventDefault();
  dropZone.classList.remove("dragover");
  const file = e.dataTransfer?.files[0];
  // drag-drop nie daje uchwytu FSA → zapis przez picker / pobranie; arkusz otwiera się od razu
  handleFile(file).then((ok) => { if (ok) openDefaultSheet(); });
});

// Gdy dostępne File System Access API, kliknięcie/aktywacja strefy otwiera plik
// przez showOpenFilePicker (zwraca uchwyt → zapis w miejscu). Bez FSA: natywny <input>.
if (canOpenFSA) {
  dropZone.addEventListener("click", (e) => {
    e.preventDefault();
    openWorkbookViaFsa();
  });
}

dropZone.addEventListener("keydown", (e) => {
  if (e.key === "Enter" || e.key === " ") {
    e.preventDefault();
    if (canOpenFSA) openWorkbookViaFsa();
    else fileInput.click();
  }
});

// Przycisk „Wybierz plik z dysku" w empty state — ten sam flow co drop-zone,
// żeby plik dało się wczytać bez wysuwania sidebara.
const emptyOpenBtn = document.getElementById("emptyOpenBtn");
if (emptyOpenBtn) {
  emptyOpenBtn.addEventListener("click", () => {
    if (canOpenFSA) openWorkbookViaFsa();
    else fileInput.click();
  });
}

sheetSelect.addEventListener("change", () => {
  if (!workbook) return;
  setStatus("Wybrano arkusz");
  applyAutoHeaderRowIfEnabled();
});

if (autoHeaderRowEl) {
  autoHeaderRowEl.addEventListener("change", (e) => {
    // świadomy klik = preferencja na kolejne pliki (zmiany z kodu nie mają isTrusted)
    if (e.isTrusted) { try { localStorage.setItem(AUTO_HEADER_KEY, autoHeaderRowEl.checked ? "1" : "0"); } catch { /* */ } }
    if (applyAutoHeaderRowIfEnabled()) {
      toast(t("headerDetected"), "info");
    }
  });
}
// Ręcznie wpisany wiersz nagłówka wygrywa z wykrywaniem — ale tylko dla tego pliku
// (preferencja „Auto” wraca przy następnym otwarciu pliku).
if (headerRowEl && autoHeaderRowEl) {
  headerRowEl.addEventListener("input", (e) => { if (e.isTrusted) autoHeaderRowEl.checked = false; });
}

// ── Skoki między regionami (obsługa bez myszy) ───────────────────────────────
// Przy 17 panelach w sidebarze jedyną drogą do tabeli był Tab przez wszystko.
// Główne skróty siedzą na CYFRACH, nie na F1-F12: na klawiaturach do tabletów rząd
// funkcyjny bywa dostępny dopiero przez Fn (albo go nie ma). F6 zostaje jako alias
// dla desktopu. Rozpoznajemy po e.code (fizyczny klawisz) — e.key przy Alt potrafi
// zwrócić złożony znak (macOS: Option+s → "ß"), a na polskim układzie AltGr+litera
// to ą/ó/ś, więc litery pod Altem odpadają z definicji.
const APP_REGIONS = ["panel", "toolbar", "grid", "toasts"]; // dymki: tylko gdy jakiś jest
const REGION_DIGIT_CODES = { Digit1: "panel", Digit2: "toolbar", Digit3: "grid" };

function firstFocusableIn(container) {
  if (!container) return null;
  const candidates = container.querySelectorAll(
    "summary, button:not([disabled]), input:not([type=hidden]):not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex^='-'])"
  );
  for (const el of candidates) {
    if (el.closest(".hidden")) continue;
    if (el.offsetParent === null && getComputedStyle(el).position !== "fixed") continue;
    return el;
  }
  return null;
}

function currentAppRegion() {
  const active = document.activeElement;
  if (!active || active === document.body) return null;
  if (sidebarEl && sidebarEl.contains(active)) return "panel";
  if (tbodyEl && tbodyEl.contains(active)) return "grid";
  if (toastBox.contains(active)) return "toasts";
  const toolbar = document.querySelector(".table-toolbar");
  if (toolbar && toolbar.contains(active)) return "toolbar";
  // wstążka (ribbon.js, komputer) to region „pasek” — jest w niej Szukaj i polecenia
  const ribbon = document.getElementById("ribbon");
  if (ribbon && !ribbon.hidden && ribbon.contains(active)) return "toolbar";
  return null;
}

// Zwraca PRAWDĘ dopiero gdy fokus faktycznie usiadł na celu. To nie jest ozdobnik:
// element bywa niewidoczny (display:none), a wtedy .focus() jest cichym no-op.
// Ślepe zwracanie true zatrzymywało cykl F6 na pustym regionie — na desktopie pasek
// nad tabelą jest ukryty (szybkie szukanie żyje w trybie czytania, a #toolbarToggle
// to kontrolka mobilna), więc F6 grzązł i nigdy nie dochodził do tabeli.
function focusIfPossible(el) {
  if (!el) return false;
  el.focus();
  return document.activeElement === el;
}

function focusAppRegion(region) {
  if (region === "toasts") return focusToasts();
  if (region === "panel") {
    if (typeof isSidebarOpen === "function" && !isSidebarOpen()) setSidebarOpen(true);
    // setSidebarOpen zdejmuje inert synchronicznie, więc focus łapie od razu —
    // nie trzeba czekać na koniec animacji wsuwania.
    return focusIfPossible(firstFocusableIn(sidebarEl));
  }
  if (region === "toolbar") {
    // Najpierw szybkie szukanie, jeśli pasek jest odsłonięty; inaczej pierwsza
    // widoczna kontrolka paska nad tabelą (Wide-to-Long, układ z Excela itd.).
    const preferred = quickSearchWrap && !quickSearchWrap.classList.contains("hidden")
      ? firstFocusableIn(quickSearchWrap)
      : null;
    return focusIfPossible(preferred || firstFocusableIn(document.querySelector(".table-toolbar")));
  }
  if (region === "grid") {
    if (!tbodyEl) return false;
    const cell = (typeof findCellElement === "function" ? findCellElement(focusedCellState) : null)
      || tbodyEl.querySelector("tr[data-row-key] td[data-col-index]");
    if (!cell) return false;
    // Bez tabindex focus() na <td> jest no-op — upewnij się, że to właśnie ta komórka
    // trzyma teraz punkt wejścia siatki.
    if (typeof syncGridRovingTabindex === "function") syncGridRovingTabindex(cell);
    return focusIfPossible(cell);
  }
  return false;
}

// F6 / Shift+F6: kolejny (poprzedni) region względem tego, w którym stoi fokus.
// Regiony bez treści (np. pasek szukania przed wczytaniem pliku) przeskakujemy.
function cycleAppRegion(dir) {
  const len = APP_REGIONS.length;
  const from = currentAppRegion();
  const start = from ? APP_REGIONS.indexOf(from) : (dir > 0 ? -1 : 0);
  for (let step = 1; step <= len; step++) {
    const idx = ((start + dir * step) % len + len) % len;
    if (focusAppRegion(APP_REGIONS[idx])) return true;
  }
  return false;
}

// Skip-link: pierwszy przystanek Tab na stronie skacze wprost na aktywną komórkę.
// Gdy arkusza jeszcze nie ma, oddaj fokus panelowi (tam jest wczytywanie pliku).
const skipToTableBtn = document.getElementById("skipToTable");
if (skipToTableBtn) {
  skipToTableBtn.addEventListener("click", () => {
    if (!focusAppRegion("grid")) focusAppRegion("panel");
  });
}

// Tab pod otwartym menu komórki, wiersza albo nagłówka zamyka je i nic więcej: menu działa na zaznaczeniu, z którym je otwarto, więc
// podświetlenie nie może odjechać. Panel z polami (filtr kolumny) ma własny obieg Tab, gdy fokus jest w nim.
document.addEventListener("keydown", (e) => {
  if (e.key !== "Tab" || !swbMenuGuard || swbMod(e) || e.ctrlKey || e.altKey) return;
  if (document.activeElement !== document.body && !gridHasDomFocus() && !document.activeElement?.closest('[role="menu"]')) return;
  e.preventDefault();
  e.stopImmediatePropagation();
  swbMenuGuard.close();
}, true);

document.addEventListener("keydown", (e) => {
  // Raport zakrywa tabelę (inert), ale fokus może spaść na <body> — wtedy litera,
  // strzałki czy Ctrl+V trafiały w niewidoczną komórkę pod nakładką.
  if (typeof rpIsOpen !== "undefined" && rpIsOpen) return;
  const meta = swbMod(e); // skróty apki: ⌘ na Macu (Control wolny), Ctrl gdzie indziej
  // „zwykły klawisz” (pisanie, strzałki, Enter, /): bez żadnego Controla ani ⌘ — na Macu Control+litera
  // nie wpisuje litery (to skróty systemu), więc nie może otwierać edytora komórki
  const anyMod = e.ctrlKey || e.metaKey;
  const popupOpen = typeof isQuickSearchPopupOpen === "function"
    ? isQuickSearchPopupOpen()
    : !!(quickSearchPopupEl && !quickSearchPopupEl.classList.contains("hidden"));

  // Popup szybkiego szukania ma priorytet: Enter = Szukaj (niezależnie od fokusu), Esc obsługiwane
  // niżej, a strzałki ↓/↑ po wynikach w wireQuickSearchScope (ui-controls.js). Bez tego Enter na „luźnym"
  // fokusie otwierał edytor komórki zamiast szukać.
  if (popupOpen && !anyMod && !e.altKey) {
    if (e.key === "Enter") {
      // Checkbox/przycisk/live-hit: własna aktywacja (tablet + klawiatura bez myszy).
      if (typeof qsEnterShouldActivateControl === "function" && qsEnterShouldActivateControl(e.target)) {
        if (typeof qsActivateFocusedControl === "function" && qsActivateFocusedControl(e.target)) {
          e.preventDefault();
        }
        return;
      }
      e.preventDefault();
      if (typeof commitQuickSearch === "function") commitQuickSearch();
      return;
    }
  }

  // `/` — szybkie otwarcie popup szukania (gdy nie piszesz w polu/edytorze
  // i nie masz aktywnej komórki — wtedy `/` ma iść do edytora jak inny znak).
  if (!popupOpen && !anyMod && !e.altKey && e.key === "/" && !shouldIgnoreTableArrowNavigation() && !focusedCellState) {
    if (currentHeaders.length && quickSearchPopupEl && quickSearchPopupInput) {
      e.preventDefault();
      openQuickSearchPopup();
      return;
    }
  }

  // Ctrl/⌘+strzałka — skok do krawędzi danych; z Shiftem — rozciągnięcie zaznaczenia do niej
  // (jak w Excelu; ta sama funkcja co „pstryknięcie” kółkiem na telefonie, table.js swbJumpToEdge).
  const EDGE_DIR = { ArrowDown: "down", ArrowUp: "up", ArrowLeft: "left", ArrowRight: "right" };
  if (meta && !e.altKey && EDGE_DIR[e.key] && focusedCellState && !shouldIgnoreTableArrowNavigation()) {
    e.preventDefault();
    swbJumpToEdge(EDGE_DIR[e.key], e.shiftKey);
    return;
  }
  if (!anyMod && !e.altKey && !shouldIgnoreTableArrowNavigation()) {
    let handled = false;
    // UWAGA: `e.shiftKey` jest prawdziwe także dla samego klawisza Shift, więc bez tej
    // bramki gołe przytrzymanie Shifta zakładało zaznaczenie 1×1 i przełączało tryb
    // na komórkowy, zanim padła jakakolwiek strzałka.
    const isArrowKey = e.key === "ArrowUp" || e.key === "ArrowDown"
      || e.key === "ArrowLeft" || e.key === "ArrowRight";
    if (e.shiftKey && isArrowKey) {
      // Zakres jest z natury operacją na komórkach — Shift zawsze schodzi na ten poziom.
      if (!selectedCellState && focusedCellState) {
        setSelectedCell(focusedCellState.rowKey, focusedCellState.colIndex0, { scroll: false });
      }
      setSelectionKind("cell", { repaint: false });
      if (e.key === "ArrowUp") handled = moveSelectedCell(-1, 0);
      if (e.key === "ArrowDown") handled = moveSelectedCell(1, 0);
      if (e.key === "ArrowLeft") handled = moveSelectedCell(0, -1);
      if (e.key === "ArrowRight") handled = moveSelectedCell(0, 1);
    } else if (e.shiftKey) {
      // Shift bez strzałki — nic tu po nas (Shift+Spacja obsłużona niżej).
    } else if (!isCellSelectionMode() && (e.key === "ArrowLeft" || e.key === "ArrowRight")) {
      // Zaznaczony jest cały wiersz — w bok nie ma czym ruszać, więc ←/→ przewijają
      // widok. Zaznaczenie zostaje nietknięte (patrz selectionKind w core.js).
      handled = scrollTableHorizontally(e.key === "ArrowRight" ? 1 : -1);
    } else {
      if (e.key === "ArrowUp") handled = moveFocusedCell(-1, 0);
      if (e.key === "ArrowDown") handled = moveFocusedCell(1, 0);
      if (e.key === "ArrowLeft") handled = moveFocusedCell(0, -1);
      if (e.key === "ArrowRight") handled = moveFocusedCell(0, 1);
    }
    if (handled) {
      e.preventDefault();
      if (e.shiftKey) clearTextSelection(); // Shift+strzałki nie zostawia zaznaczonego tekstu
      return;
    }
  }
  // Ctrl/⌘+C / Ctrl/⌘+V — kopiuj/wklej zaznaczony zakres komórek (TSV, kompatybilne
  // z Excelem/Arkuszami). Tylko gdy komórka ma fokus i nie jesteśmy w polu tekstowym
  // (inaczej normalne kopiowanie/wklejanie tekstu przestałoby działać wszędzie indziej).
  if (meta && !e.altKey && !e.shiftKey && (focusedCellState || swbBlankHeader) && !shouldIgnoreTableArrowNavigation()) {
    if (e.key.toLowerCase() === "c") {
      e.preventDefault();
      copySelectionToClipboard();
      return;
    }
    if (e.key.toLowerCase() === "v") {
      e.preventDefault();
      pasteClipboardToSelection();
      return;
    }
    if (e.key.toLowerCase() === "x") {
      e.preventDefault();
      cutSelectionToClipboard();
      return;
    }
  }
  // Ctrl/⌘+Shift+V — wklej same wartości (wygląd komórki docelowej zostaje), jak „Wklej jako
  // zwykły tekst” w innych programach. Format niesie tylko kopia z tej aplikacji.
  if (meta && !e.altKey && e.shiftKey && e.key.toLowerCase() === "v" && (focusedCellState || swbBlankHeader) && !shouldIgnoreTableArrowNavigation()) {
    e.preventDefault();
    pasteClipboardToSelection({ mode: "values" });
    return;
  }
  // Shift+Spacja — przełącznik poziomu zaznaczenia: cały wiersz ↔ sama komórka.
  // Jedyne wejście w tryb komórki bez myszy (Shift+klik wymaga wskaźnika), a przy
  // okazji zgodne z arkuszami, gdzie Shift+Space zaznacza wiersz. MUSI stać przed
  // gałęzią „znak drukowalny otwiera edytor" — spacja to też znak o długości 1.
  if (!anyMod && !e.altKey && e.shiftKey && e.key === " "
    && focusedCellState && !shouldIgnoreTableArrowNavigation()) {
    e.preventDefault();
    // Kierunek ustalamy PRZED przestawieniem — isCellSelectionMode() czyta już nową
    // wartość, więc pytanie o nią po zmianie dawało odwrotny wynik.
    const goingToCell = !isCellSelectionMode();
    setSelectionKind(goingToCell ? "cell" : "row", { repaint: false });
    // Powrót do wiersza zwija zakres. setSelectedCell(null) nie odświeża podświetlenia
    // wiersza, więc przemalowanie robimy raz, po ustaleniu OBU stanów.
    if (!goingToCell) setSelectedCell("", -1);
    syncFocusedCellInDom({ clearMissing: false });
    syncRangeHighlightInDom(); // litera kolumny w nagłówku: tylko na poziomie komórki
    return;
  }
  // Enter lub znak drukowalny na zaznaczonej komórce otwiera edytor (jak w Excelu).
  // Polskie litery idą z AltGr (Windows: Ctrl+Alt) albo z Option (Mac: Alt) — to pisanie, nie skrót.
  // Ctrl+Alt+litera, która NIE dała innego znaku (Ctrl+Alt+R → „r”), to skrót (reset sortowania,
  // szerokości), nie pisanie — AltGr daje wtedy ą/ś/ł…, czyli coś innego niż sam klawisz.
  const plainKey = /^Key[A-Z]$/.test(e.code || "") && e.key.toLowerCase() === e.code.slice(3).toLowerCase();
  const altLetter = e.key.length === 1 && !e.metaKey && !(e.ctrlKey && e.altKey && plainKey)
    && (e.getModifierState?.("AltGraph") || (e.altKey && !e.ctrlKey) || (e.altKey && e.ctrlKey && /\p{L}/u.test(e.key)));
  if (e.key === "Tab" && !anyMod && !e.altKey) swbTabFromGrid();
  if (((!anyMod && !e.altKey) || altLetter) && focusedCellState && !shouldIgnoreTableArrowNavigation()) {
    if (e.key === "Tab" && swbTabMoves()) {
      // Tab na zaznaczonej komórce = komórka obok, jak w Excelu, także bez wpisu (Mateusz, 2026-12-23). Na brzegu wiersza kursor
      // zostaje: fokus na przycisku obok przy podświetlonej komórce gubił dalsze pisanie. Wyjście z tabeli: Esc, potem Tab.
      const { rowKey, colIndex0 } = focusedCellState;
      setSelectionKind("cell", { repaint: false });
      swbMoveAfterEntry(rowKey, colIndex0, { col: e.shiftKey ? -1 : 1, tab: true, skip: true });
      if (focusedCellState) { e.preventDefault(); giveGridDomFocus(); return; }
    } else if (e.key === "Escape") swbTabRun = null;
    else if (e.key === "Enter") {
      // Enter na zaznaczonej komórce = krok w dół, Shift+Enter w górę (jak w Excelu; edycja: F2, dwuklik
      // albo pisanie). Dawniej otwierał edytor — Enter + pisanie w ostatnim wierszu nadpisywało go
      // zamiast zacząć nowy (2026-11-14). W ostatnim wierszu danych: nowy wiersz roboczy.
      if (swbMoveAfterEntry(focusedCellState.rowKey, focusedCellState.colIndex0, { row: e.shiftKey ? -1 : 1, skip: true })) {
        e.preventDefault();
        return;
      }
    } else if (e.key.length === 1) {
      // komórka przewinięta daleko poza ekran nie jest narysowana: wróć do niej, jak Excel, zamiast gubić znak
      const left = swbTakeLeftEntry();
      if (!findCellElement(focusedCellState)) syncFocusedCellInDom({ clearMissing: false, scroll: true });
      const td = findCellElement(focusedCellState);
      if (td) {
        e.preventDefault();
        openCellEditor(td, { initialChar: left + e.key });
        return;
      }
    }
  }
  if (meta && e.key === "Enter") {
    e.preventDefault();
    applyFilterBtn.click();
  }
  if (meta && e.altKey && e.key.toLowerCase() === "s") {
    e.preventDefault();
    saveAsBtn.click();
  }
  // Ctrl/⌘+S: zapis w miejscu (gdy włączony), inaczej "Zapisz jako…".
  if (meta && !e.altKey && !e.shiftKey && e.key.toLowerCase() === "s") {
    e.preventDefault();
    if (saveBtn && !saveBtn.disabled) saveBtn.click();
    else saveAsBtn.click();
  }
  if (meta && e.shiftKey && e.key.toLowerCase() === "e") {
    e.preventDefault();
    exportCsvBtn.click();
  }
  if (meta && e.shiftKey && e.key.toLowerCase() === "x") {
    e.preventDefault();
    resetFiltersBtn.click();
  }
  // Ctrl/⌘+Alt+R — reset sortowania (e.code: na Macu Option zmienia znak, „®”).
  // Nie S: Ctrl+Alt+S = AltGr+S = „ś” na polskiej klawiaturze w Windows.
  if (meta && e.altKey && !e.shiftKey && e.code === "KeyR") {
    e.preventDefault();
    swbResetSort();
  }
  if (meta && e.altKey && e.key.toLowerCase() === "w") {
    e.preventDefault();
    resetWidthsBtn.click();
  }
  if (meta && e.altKey && e.key.toLowerCase() === "k") {
    e.preventDefault();
    lastPickerTriggerEl = filter1PickBtn;
    openColumnPicker("filter1");
  }
  // Ctrl/⌘+Alt+1/2/3 — skok wprost do panelu / paska szukania / tabeli.
  // F6 i Shift+F6 robią to samo cyklicznie (alias dla pełnowymiarowych klawiatur).
  if (meta && e.altKey && !e.shiftKey && REGION_DIGIT_CODES[e.code]) {
    if (focusAppRegion(REGION_DIGIT_CODES[e.code])) {
      e.preventDefault();
      return;
    }
  }
  if (e.key === "F6" && !anyMod && !e.altKey) {
    if (cycleAppRegion(e.shiftKey ? -1 : 1)) {
      e.preventDefault();
      return;
    }
  }
  // Ctrl/⌘+/ — okno „Skróty i pomoc” (kontrakt UX; e.code, bo „/” na różnych układach to różne
  // klawisze). Ctrl/⌘+Alt+/ — szybki przełącznik jasny ↔ ciemny (dawniej był pod samym Ctrl/⌘+/).
  if (meta && e.code === "Slash" && !e.shiftKey) {
    e.preventDefault();
    if (e.altKey) toggleThemeQuick();
    else if (typeof swbOpenShortcuts === "function") swbOpenShortcuts();
    return;
  }
  if (meta && e.shiftKey && e.key.toLowerCase() === "f") {
    e.preventDefault();
    if (quickSearchPopupEl && !quickSearchPopupEl.classList.contains("hidden")) {
      closeQuickSearchPopup();
    } else if (currentHeaders.length && quickSearchPopupEl && quickSearchPopupInput) {
      openQuickSearchPopup();
    } else if (!currentHeaders.length) {
      toast(t("loadSheetToSearch"), "info");
    }
  }
  // Escape najpierw zamyka NAKŁADKI (modal / okno szukania), a dopiero potem rusza
  // zaznaczenie w tabeli. Odwrotna kolejność powodowała, że przy zaznaczonej komórce
  // Esc odznaczał ją i robił `return` — okno szukania zostawało otwarte i nie dało się
  // go zamknąć z klawiatury bez wcześniejszego odznaczenia komórki.
  if (e.key === "Escape" && !columnPickerEl.classList.contains("hidden")) {
    e.preventDefault();
    closeColumnPicker();
    return;
  }
  if (e.key === "Escape" && exportModalEl && !exportModalEl.classList.contains("hidden")) {
    e.preventDefault();
    closeExportModal();
    return;
  }
  if (e.key === "Escape" && quickSearchPopupEl && !quickSearchPopupEl.classList.contains("hidden")) {
    e.preventDefault();
    closeQuickSearchPopup(); // oddaje fokus tam, skąd otwarto okno
    return;
  }

  // Odznaczanie jak w arkuszach (tylko Escape — żadnych liter, by nie kolidowały
  // z wpisywaniem do komórki). Shift+Esc = pełne odznaczenie; Esc = progresywnie:
  // najpierw zwiń zakres do aktywnej komórki, dopiero potem zdejmij fokus wiersza.
  // komórka nad nagłówkiem (pre-row) ma osobne zaznaczenie — Esc zdejmuje i je
  if (e.key === "Escape" && !e.defaultPrevented && typeof clearPreActiveCell === "function" && clearPreActiveCell()) {
    e.preventDefault();
    return;
  }
  // Esc najpierw kończy wycinanie (przerywana ramka), jak w Excelu — zaznaczenie zostaje
  if (e.key === "Escape" && !e.defaultPrevented && typeof swbCancelCut === "function" && swbCancelCut()) {
    e.preventDefault();
    return;
  }
  if (e.key === "Escape" && (selectedCellState || focusedCellState)) {
    if (e.shiftKey) {
      e.preventDefault();
      setSelectedCell("", -1);
      setFocusedCell("", -1);
      return;
    }
    if (hasActiveCellRange()) {
      e.preventDefault();
      setSelectedCell("", -1); // zwiń zakres, zostaw aktywną komórkę (fokus)
      return;
    }
    if (focusedCellState) {
      e.preventDefault();
      setFocusedCell("", -1);
      return;
    }
  }

  // Esc zamyka panel-nakładkę. Panel OBOK tabeli (≥1024 px) jest częścią układu —
  // Esc zamyka go tylko, gdy fokus jest w nim samym.
  if (e.key === "Escape" && isSidebarOpen()) {
    const docked = typeof appFrame !== "undefined" && appFrame.isDocked();
    if (!docked || (sidebarEl && sidebarEl.contains(document.activeElement))) setSidebarOpen(false);
  }
});

setEmptyState(DEFAULT_EMPTY_TITLE, defaultEmptySub());
updateDateChipsActive();
updateQuickSearchColumnButtons();
updateSortControls();
setDirtyState(false);
syncQuickSearchInputs();
// Sidebar otwarty na starcie tylko na większych ekranach. Na telefonie zasłaniałby
// cały widok, a jego późniejsze domknięcie + przeskok uchwytu na dolny pasek
// generowały duży layout shift (CLS) przy ładowaniu. Plik można wczytać
// przyciskiem w pustym stanie — sidebar nie jest potrzebny od pierwszej klatki.
// Od 1024 px panel stoi obok tabeli i pamięta, czy był otwarty (app-frame.js).
setSidebarOpen(typeof appFrame !== "undefined" ? appFrame.dockedInitialOpen() : window.matchMedia("(min-width: 769px)").matches);
syncSidebarHandle();
// Bez wczytanego arkusza panele analiz zostają „brudne" — dorenderują się przy
// otwarciu <details> (renderDirtyAnalysesForPanel) lub po loadBtn. Oszczędza boot.
if (currentHeaders.length) {
  scheduleViewRefresh({ analyses: true, formula: true });
}
populateSortColumnSelect();
populateEditColumnSelect();
renderSortPresets();
updateWideLongToggle();

// Z File System Access API "Zapisz" nadpisuje plik w miejscu — odblokuj przycisk.
// Bez FSA pozostaje wyłączony (fallback: "Zapisz jako…"). Tytuł ustawia language.js.
if (canFSA && saveBtn) {
  saveBtn.disabled = false;
  saveBtn.removeAttribute("aria-disabled");
}

// Biblioteki XLSX/JSZip dogrywane są LENIWIE (ensureXlsxLibs) przy pierwszym
// wczytaniu/zapisie pliku — przy starcie traktujemy runtime jako dostępny, żeby
// UI (input pliku, przyciski, dropzone) NIE był zablokowany. Realny brak (np.
// offline bez cache) zgłosi bramka ensureXlsxLibs(true) w handleFile/loadSampleFile.
setRuntimeAvailability(true);

// Anty-lag pierwszego otwarcia panelu: w bezczynności po starcie wymuszamy jednorazową
// rasteryzację wysuwanego panelu (niewidocznie, pod treścią). Bez tego PIERWSZE otwarcie
// maluje całe poddrzewo paneli/SVG w jednej klatce (~150ms zacięcia); kolejne są już płynne.
//
// WAŻNE (fix glitcha „przezroczysty panel po wczytaniu arkusza"): pre-warm zakłada panel
// SCHOWANY. Pomijamy go, gdy:
//   • sidebar jest OTWARTY/widoczny (desktop) — `.prewarm` (opacity:0.001, z-index:-1)
//     zrobiłby z widocznego panelu przezroczystą dziurę za treścią;
//   • arkusz jest już wczytany (po interakcji) — wtedy idle-callback potrafił odpalić się
//     późno, w trakcie ciężkiego renderu, a zdjęcie klasy przez rAF było głodzone → panel
//     zostawał przezroczysty aż do następnego kliknięcia.
// Dodatkowo TWARDY bezpiecznik (setTimeout) zdejmuje klasę, nawet gdyby rAF utknął.
function prewarmSidebar() {
  const sidebar = document.querySelector(".sidebar");
  if (!sidebar) return;
  if ((typeof isSidebarOpen === "function" && isSidebarOpen()) || workbook) return;
  sidebar.classList.add("prewarm");
  const clear = () => sidebar.classList.remove("prewarm");
  requestAnimationFrame(() => requestAnimationFrame(clear));
  window.setTimeout(clear, 250); // bezpiecznik: .prewarm nigdy nie utknie
}
// timeout na idle-callback, żeby nie odpalił się „kiedyś później" w trakcie wczytywania
(window.requestIdleCallback
  ? (fn) => window.requestIdleCallback(fn, { timeout: 1200 })
  : (fn) => window.setTimeout(fn, 200))(prewarmSidebar);

window.addEventListener("beforeunload", (e) => {
  if (!hasUnsavedChanges || reloadConfirmed) return; // przy „Aktualizuj” już zapytaliśmy
  e.preventDefault();
  e.returnValue = "";
});

if ("serviceWorker" in navigator) {
  /** @type {ServiceWorker | null} */
  let waitingServiceWorker = null;
  let refreshingForUpdate = false;

  const showAppUpdate = (worker) => {
    waitingServiceWorker = worker;
    if (!appUpdateBtn) return;
    appUpdateBtn.classList.remove("hidden");
    appUpdateBtn.textContent = t("updateNow");
    // podpowiedź daje statyczny data-hint-pl/en w HTML (cursor-hint), nie natywny title
    toast(t("updateAvailable"), "info", { action: t("updateNow"), onAction: () => appUpdateBtn.click() });
  };

  if (appUpdateBtn) {
    appUpdateBtn.addEventListener("click", async () => {
      if (appUpdateBtn.classList.contains("is-busy")) return; // drugi klik w trakcie = nic
      if (!(await confirmReloadWithUnsaved())) return;
      // Najpierw WIDOCZNA zmiana stanu (spinner + tekst + blokada), dopiero potem
      // robota. Aktywacja nowego workera i przeładowanie trwają kilkaset ms do paru
      // sekund — bez tego klik wyglądał, jakby przycisk go nie zarejestrował.
      appUpdateBtn.classList.add("is-busy");
      appUpdateBtn.setAttribute("aria-busy", "true");
      appUpdateBtn.disabled = true;
      appUpdateBtn.textContent = t("refreshingApp");
      if (!waitingServiceWorker) {
        hardRefreshApp();
        return;
      }
      waitingServiceWorker.postMessage({ type: "SKIP_WAITING" });
      // Bezpiecznik: gdyby nowy worker nie przejął kontroli (zdarza się, gdy karta
      // wisi pod starym SW), nie zostawiaj wiecznego „Odświeżam…" — po 4 s idziemy
      // twardą ścieżką (czyszczenie cache + reload), która kończy się zawsze.
      window.setTimeout(() => {
        if (!refreshingForUpdate) hardRefreshApp();
      }, 4000);
    });
  }

  // Czy strona była JUŻ kontrolowana przez SW w chwili startu. Jeśli tak, to
  // późniejszy controllerchange = wymiana SW = AKTUALIZACJA → przeładuj. Jeśli nie
  // (pierwsze wejście), controllerchange pochodzi z clients.claim() świeżo
  // zainstalowanego SW — to NIE jest aktualizacja, więc NIE przeładowujemy
  // (inaczej każde pierwsze otwarcie robi zbędny pełny reload/mignięcie).
  const hadControllerAtStart = !!navigator.serviceWorker.controller;
  navigator.serviceWorker.addEventListener("controllerchange", () => {
    if (refreshingForUpdate) return;
    if (!hadControllerAtStart) return; // pierwsze przejęcie (claim), nie aktualizacja
    // Aktualizację kliknięto w INNEJ karcie/oknie aplikacji, a tu są niezapisane zmiany —
    // nie przeładowuj sam; „Aktualizuj” zostaje na później (nowa wersja już działa).
    if (hasUnsavedChanges && !reloadConfirmed) {
      waitingServiceWorker = null;
      if (appUpdateBtn) {
        appUpdateBtn.classList.remove("hidden", "is-busy");
        appUpdateBtn.disabled = false;
        appUpdateBtn.removeAttribute("aria-busy");
        appUpdateBtn.textContent = t("updateNow");
      }
      toast(t("updateWaitsForSave"), "info");
      return;
    }
    refreshingForUpdate = true;
    window.location.reload();
  });

  navigator.serviceWorker.register(`sw.js?v=${APP_BUILD_VERSION}`).then((registration) => {
    if (registration.waiting && navigator.serviceWorker.controller) {
      showAppUpdate(registration.waiting);
    }

    registration.addEventListener("updatefound", () => {
      const worker = registration.installing;
      if (!worker) return;
      worker.addEventListener("statechange", () => {
        if (worker.state === "installed" && navigator.serviceWorker.controller) {
          showAppUpdate(worker);
        }
      });
    });

    registration.update().catch(() => {});

    // PWA wznowiona z tła / trzymana otwarta: sprawdź nową wersję przy powrocie na
    // pierwszy plan oraz okresowo. Bez tego użytkownik z ikony na ekranie głównym
    // siedzi na starym buildzie aż do pełnego przeładowania. update() po znalezieniu
    // nowego sw.js sam odpali updatefound → showAppUpdate (przycisk + toast).
    const checkForUpdate = () => registration.update().catch(() => {});
    document.addEventListener("visibilitychange", () => {
      if (document.visibilityState === "visible") checkForUpdate();
    });
    window.setInterval(checkForUpdate, 30 * 60 * 1000);
  }).catch(() => { window.dispatchEvent(new Event("dwb:sw-failed")); }); // offline-status.js: „nie zadziała bez internetu”
}

// Zwalnianie bezczynnych ciężkich workerów po zejściu w tło (iOS / Android — mniej RAM = mniejsze
// ryzyko ubicia procesu). Rejestrowane w bootstrap.js (na końcu), więc drafts.js i session-resume.js
// zdążyły już zapisać szkic i migawkę; każdy worker wstaje leniwie przy kolejnej akcji.
// Na komputerze model AI zwalniamy dopiero po 5 min w tle (żeby zwykłe przełączenie karty nie
// przeładowywało modelu); na telefonie/tablecie (pointer: coarse) od razu.
let swbAiIdleTimer = 0;
function swbReleaseIdleWorkersForBackground(includeAiNow = true) {
  /** @type {string[]} */
  const released = [];
  if (includeAiNow && typeof LocalAI !== "undefined" && typeof LocalAI.releaseIdle === "function" && LocalAI.releaseIdle()) released.push("local-ai");
  const xlsxWasm = /** @type {any} */ (window).SWB_XLSX_WASM;
  if (xlsxWasm && typeof xlsxWasm.releaseIdleWorker === "function" && xlsxWasm.releaseIdleWorker()) released.push("xlsx-wasm");
  if (typeof swbOfficeCrypt !== "undefined" && typeof swbOfficeCrypt.releaseIdle === "function" && swbOfficeCrypt.releaseIdle()) released.push("office-crypt");
  if (typeof releaseIdleBuildRowsWorker === "function" && releaseIdleBuildRowsWorker()) released.push("build-rows");
  if (typeof swbFormulaReleaseIdle === "function" && swbFormulaReleaseIdle()) released.push("formula-wasm");
  return released;
}
document.addEventListener("visibilitychange", () => {
  if (document.visibilityState === "hidden") {
    const coarse = typeof matchMedia === "function" && matchMedia("(pointer: coarse)").matches;
    swbReleaseIdleWorkersForBackground(coarse);
    if (!coarse) {
      clearTimeout(swbAiIdleTimer);
      swbAiIdleTimer = window.setTimeout(() => {
        if (document.visibilityState === "hidden" && typeof LocalAI !== "undefined" && typeof LocalAI.releaseIdle === "function") {
          LocalAI.releaseIdle();
        }
      }, 5 * 60 * 1000);
    }
  } else {
    clearTimeout(swbAiIdleTimer);
    swbAiIdleTimer = 0;
  }
});
