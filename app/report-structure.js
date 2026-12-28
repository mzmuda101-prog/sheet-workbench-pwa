// @ts-check
// report-structure.js — pytanie o niepewny układ tabeli: pasek nad kartką Raportu, linia „Układ tabeli” w „Zawartość”, okno
// „Zmień” i notka w panelu „Podsumowanie miesięczne”. Budowę tabeli i pamięć odpowiedzi trzyma swbStructure() w analysis.js.

/** „od, od2 … od8” w cudzysłowie; `max` = ile nazw najwyżej pokazać. */
function rpStructureNames(/** @type {number[]} */ cols, max = 4) {
  const names = cols.map(rpColName);
  return `„${names.length > max ? `${names.slice(0, max - 1).join(", ")} … ${names[names.length - 1]}` : names.join(", ")}”`;
}

/** Pytanie i dwie szybkie odpowiedzi: { text, options: [{ label, groups }] }. */
function rpStructureQuestion() {
  const s = swbStructure();
  if (!s.question) return null;
  const { cols, field, group } = s.question;
  let { kind } = s.question;
  const [yes, no] = s.choices;
  // Kolumny, które pierwsza odpowiedź dokłada do grup. Gdy jest ich więcej, niż pada w pytaniu („Osoba” i „Prac. 2”), pytamy o wszystkie.
  const kept = new Set(no.flat());
  const moved = yes.flat().filter((c) => c >= 0 && !kept.has(c)).sort((a, b) => a - b);
  if (kind === "place" && moved.length > s.asked.length) kind = "same";
  const list = ["whole", "same"].includes(s.question.kind) ? cols : moved;
  const count = (/** @type {number[][]} */ rows) => rows.filter((g) => g.some((c) => c >= 0)).length;
  const word = (/** @type {number} */ n) => t(rpPluralKey("rpStructWord", n));
  const same = (/** @type {number} */ c) => s.guess.map((g) => g[(s.guess.find((x) => x.includes(c)) || []).indexOf(c)]).filter((x) => x >= 0);
  const option = (/** @type {string} */ label, /** @type {number[][]} */ groups) => ({ label, groups });
  if (kind === "whole") {
    const rest = cols.flatMap(same).filter((c) => !cols.includes(c)).sort((a, b) => a - b);
    return { text: t("rpStructAsk_whole", { cols: rpStructureNames(cols), rest: rpStructureNames(rest) }), options: [option(t("rpStructYes_whole"), yes), option(t("rpStructNo_whole", { n: count(no) }), no)] };
  }
  if (kind === "missing" && moved.length === 1) {
    const f = yes[0].findIndex((_, i) => yes.some((g) => g[i] === cols[0]));
    const other = yes.map((g) => g[f]).find((c) => c >= 0 && c !== cols[0]) ?? cols[0];
    return { text: t("rpStructAsk_missing", { cols: rpStructureNames(cols), field: field ? `„${rpFieldName(other)}”` : "", group }), options: [option(t("rpStructYes_missing"), yes), option(t("rpStructNo_missing"), no)] };
  }
  if (kind === "place" || kind === "missing") {
    const to = [...new Set(list.map((c) => yes.findIndex((g) => g.includes(c))))];
    return {
      text: t(list.length > 1 ? "rpStructAsk_places" : "rpStructAsk_place", { cols: rpStructureNames(list) }),
      options: [option(to.length > 1 ? t("rpStructYes_places") : t("rpStructYes_place", { group: to[0] + 1 }), yes), option(t("rpStructNo_place"), no)],
    };
  }
  const text = t(`rpStructAsk_${kind}`, { cols: rpStructureNames(list) });
  if (kind === "same") return { text, options: [option(t("rpStructYes_same"), yes), option(t("rpStructNo_same"), no)] };
  if (kind === "years") return { text, options: [option(t("rpStructYes_years"), yes), option(t("rpStructNo_years"), no)] };
  const n = count(yes);
  return { text, options: [option(t("rpStructYes_groups", { n, word: word(n) }), yes), option(t("rpStructNo_groups"), no)] };
}

function rpStructureAnswer(/** @type {number[][]} */ groups) {
  swbSaveStructure({ g: groups });
  toast(t("rpStructSaved"), "success");
}

/** Pasek nad kartką i linia w „Zawartość”. */
function rpRenderStructure() {
  const bar = document.getElementById("rpStructBar");
  const line = document.getElementById("rpStructLine");
  if (!bar || !line) return;
  const ask = rpMode === "table" ? null : rpStructureQuestion();
  bar.classList.toggle("hidden", !ask);
  bar.replaceChildren();
  if (ask) {
    const text = rpEl("p", "rp-struct-ask", ask.text);
    text.id = "rpStructAsk";
    const box = rpEl("div", "rp-struct-answers");
    ask.options.forEach((o, i) => box.append(rpStructureButton(o.label, () => {
      rpStructureAnswer(o.groups);
      rpContentBtn?.focus({ preventScroll: true }); // pasek znika razem z klikniętym przyciskiem
    }, "", String(i))));
    box.append(rpStructureButton(t("rpStructOther"), () => rpEditStructure(), "ghost"));
    bar.append(text, box);
  }
  line.replaceChildren();
  if (rpMode === "table") return;
  const s = swbStructure();
  const n = s.groups.length;
  const fields = n ? s.groups[0].map((_, f) => s.groups.map((g) => g[f]).find((c) => c >= 0)).filter((c) => c !== undefined).map(rpFieldName).join(", ") : "";
  const what = ask ? t("rpStructWaiting") : n ? t("rpStructGroups", { n, word: t(rpPluralKey("rpStructWord", n)), fields }) : t("rpStructNone");
  const apart = s.apart.length ? ` · ${t("rpStructApart", { cols: s.apart.map(rpColName).join(", ") })}` : "";
  line.append(rpEl("span", "", `${t("rpStructLine", { what })}${apart}`), rpStructureButton(t("rpStructChange"), () => rpEditStructure(), "ghost"));
}

function rpStructureButton(/** @type {string} */ label, /** @type {() => void} */ onClick, cls = "", answer = "") {
  const b = rpEl("button", `btn btn-sm ${cls}`.trim(), label);
  b.type = "button";
  if (answer) b.dataset.answer = answer;
  b.addEventListener("click", onClick);
  return b;
}

/** Panel „Podsumowanie miesięczne”: sama informacja, pytanie jest w oknie. */
function rpStructureNotice() {
  const b = rpStructureButton(t("rpStructPanel"), rpAskStructure, "ghost monthly-structure");
  b.id = "monthlyStructure";
  return b;
}

async function rpAskStructure() {
  const ask = rpStructureQuestion();
  if (!ask) return;
  const id = swbStructureId();
  const pick = await appDialog({
    title: t("rpStructTitle"),
    message: ask.text,
    className: "rp-struct-dialog",
    actions: [...ask.options.map((o, i) => ({ label: o.label, value: String(i), kind: "primary" })), { label: t("rpStructOther"), value: "other", kind: "secondary" }],
  });
  if (pick === null || id !== swbStructureId()) return; // w tym czasie otwarto inny plik albo zmieniono nagłówek
  if (pick === "other") rpEditStructure();
  else rpStructureAnswer(ask.options[Number(pick)].groups);
}

/** Okno „Zmień” / „Inaczej…”: grupa i rodzaj każdej kolumny. */
async function rpEditStructure() {
  const s = swbStructure();
  const id = swbStructureId();
  const now = s.question ? s.choices[0].filter((g) => g.some((c) => c >= 0)) : s.groups;
  const most = Math.max(now.length + 1, 4);
  const list = rpEl("div", "rp-struct-list");
  const select = (/** @type {string} */ label, /** @type {string[][]} */ options, /** @type {string} */ value) => {
    const sel = rpEl("select");
    sel.setAttribute("aria-label", label);
    options.forEach(([v, text]) => { const o = rpEl("option", "", text); o.value = v; sel.appendChild(o); });
    sel.value = value;
    return sel;
  };
  const kindName = (/** @type {string} */ k) => t(`rpStructKind_${k}`);
  const picks = currentHeaders.map((_, c) => c).filter((c) => s.kinds[c] || swbOwnHeader(currentHeaders[c], c)).map((c) => {
    const col = rpColName(c);
    const group = select(t("rpStructGroupOf", { col }), [["-1", t("rpStructAlone")], ...Array.from({ length: most }, (_, i) => [String(i), t("rpGroupN", { n: i + 1 })])], String(now.findIndex((g) => g.includes(c))));
    const kind = select(t("rpStructKindOf", { col }), [["", t("rpStructAuto", { kind: kindName(s.kinds[c]).toLowerCase() })], ...["date", "number", "text"].map((k) => [k, kindName(k)])], s.answer?.k?.[c] || "");
    const row = rpEl("div", "rp-struct-row");
    row.append(rpEl("span", "rp-struct-name", col), group, kind);
    list.append(row);
    return { c, group, kind };
  });
  const pick = await appDialog({
    title: t("rpStructTitle"),
    message: t("rpStructHelp"),
    content: list,
    className: "rp-struct-dialog",
    actions: [{ label: t("dlgSave"), value: "save", kind: "primary" }, ...(s.answer ? [{ label: t("rpStructReset"), value: "reset", kind: "secondary" }] : []), { label: t("dlgCancel"), value: null, kind: "secondary" }],
  });
  if (pick === null || id !== swbStructureId()) return;
  if (pick === "reset") { swbSaveStructure(null); return; }
  const to = new Map(picks.map((p) => [p.c, Number(p.group.value)]));
  const kept = now.map((g, i) => g.map((c) => (to.get(c) === i ? c : -1)));
  const adds = picks.filter((p) => to.get(p.c) >= 0 && !kept[to.get(p.c)]?.includes(p.c)).map((p) => ({ c: p.c, to: to.get(p.c) }));
  const k = Object.fromEntries(picks.filter((p) => p.kind.value).map((p) => [p.c, p.kind.value]));
  const groups = SwbTableStructure.arrange(currentHeaders.map(swbOwnHeader), s.kinds, kept, adds).filter((g) => g.some((c) => c >= 0));
  // „Zapisz” bez zmian w tabeli, o którą nikt nie pytał, niczego nie zapamiętuje.
  if (!s.question && !s.answer && !Object.keys(k).length && JSON.stringify(groups) === JSON.stringify(now)) return;
  swbSaveStructure({ g: groups, ...(Object.keys(k).length ? { k } : {}) });
  toast(t("rpStructSaved"), "success");
}

/** Odpowiedź się zmieniła: otwarty Raport liczy się od nowa, w tym samym miejscu kartki. */
function rpStructureChanged() {
  if (!rpIsOpen || rpMode === "table") return;
  rpData = rpCollectAll();
  rpRender();
}
