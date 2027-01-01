// Florilegium's small windows: one page with several views, opened from the tab (dialog.js on the other side). It searches
// the library itself; whatever touches the document is asked for with call().
import { button, make } from "./dom.js?v=0.8.0";
import { library, describe } from "./library.js?v=0.8.0";

/* global Office */

const view = document.getElementById("view");
const tell = (message) => Office.context.ui.messageParent(JSON.stringify(message));
const close = () => tell({ type: "close" });

// ------------------------------------------------------------------ asking the add-in's page
const waiting = new Map();
let asked = 0;
function call(name, ...args) {
  return new Promise((resolve, reject) => {
    const id = ++asked;
    waiting.set(id, { resolve, reject });
    tell({ type: "call", id, name, args });
  });
}
let isShown = false;
function receive(arg) {
  const m = JSON.parse(arg.message);
  if (m.type === "show") {
    isShown = true;
    const draw = VIEWS[m.view] || VIEWS.report;
    onEnter = null;
    further = () => {};
    view.replaceChildren();
    draw(m.data);
  } else if (m.type === "progress") {
    further(m.text);
  } else if (m.type === "answer" && waiting.has(m.id)) {
    const { resolve, reject } = waiting.get(m.id);
    waiting.delete(m.id);
    if ("error" in m) reject(new Error(m.error)); else resolve(m.value);
  }
}
let onEnter = null;
let further = () => {};                                // the view that shows how far something is
document.addEventListener("keydown", (e) => {
  if (e.key === "Escape") { e.preventDefault(); close(); }
  if (e.key === "Enter" && onEnter && !(e.target instanceof HTMLButtonElement)) { e.preventDefault(); onEnter(); }
});

// ------------------------------------------------------------------ little helpers
const hint = (text, more = {}) => make("p", { className: "hint", textContent: text, ...more });
const closing = (...left) => make("div", { className: "buttons" }, ...left, make("span", { className: "space" }), button("Close", close));

// Runs what a button asks for: nothing else can be clicked meanwhile, and an error is said in the window.
function working(note) {
  return async (run) => {
    const all = [...view.querySelectorAll("button, input, select")].filter((x) => !x.disabled);
    all.forEach((x) => { x.disabled = true; });
    document.body.style.cursor = "progress";
    note.textContent = "Working…";
    note.className = "hint";
    try { await run(); note.textContent = ""; } catch (err) {
      note.textContent = err.message;
      note.className = "problem";
    }
    all.forEach((x) => { x.disabled = false; });
    document.body.style.cursor = "";
  };
}

// ------------------------------------------------------------------ Cite
// `forms`: [{value, text}], the ways a citation can be put in the text (Word); the first one is the usual one.
function cite({ title: name = "Insert Citation", base, where = "", hint: advice = "", forms = [] }) {
  const chosen = new Map();                            // id -> search result
  let shown = [];
  let active = -1;                                     // the row the arrow keys are on
  let searches = 0;
  const title = make("h1", { textContent: name });
  if (!base) {
    const note = hint("");
    const work = working(note);
    view.append(title, make("p", { className: "problem", textContent: "Florilegium isn't running on this computer, or it can't be reached." }),
      hint(advice), note, closing(button("Try again", () => work(async () => {
        const again = await call("connect");
        if (again.base) { view.replaceChildren(); cite(again); } else throw new Error("Still no answer from Florilegium.");
      }), { className: "primary" })));
    return;
  }
  const field = make("input", { type: "search", placeholder: "Author, title, year or DOI", autocomplete: "off", spellcheck: false,
    attrs: { "aria-label": "Search your library", autocorrect: "off", autocapitalize: "off" } });
  const list = make("ul", { className: "list pick", attrs: { "aria-label": "Papers found" } });
  const chips = make("ul", { className: "chips", hidden: true, attrs: { "aria-label": "Papers for this citation" } });
  const note = hint("");
  const work = working(note);
  const go = button("Insert", () => insert(), { className: "primary", disabled: true });
  const form = forms.length ? make("select", {}, ...forms.map((f) => make("option", { value: f.value, textContent: f.text }))) : null;

  const insert = () => {
    if (!chosen.size && shown[active]) toggle(shown[active], true);
    if (chosen.size) work(() => call("insert", [...chosen.keys()], ...(form ? [form.value] : [])));
  };
  function toggle(r, on = !chosen.has(r.id)) {
    if (on) chosen.set(r.id, r); else chosen.delete(r.id);
    draw();
  }
  function draw() {
    list.replaceChildren(...shown.map((r, i) => {
      const d = describe(r);
      const box = make("input", { type: "checkbox", checked: chosen.has(r.id), tabIndex: -1, attrs: { "aria-label": d.title } });
      return make("li", { className: [chosen.has(r.id) ? "chosen" : "", i === active ? "active" : ""].join(" ").trim(), on: {
        click: () => { active = i; toggle(r); field.focus(); }, dblclick: () => { toggle(r, true); insert(); },
      } }, box, make("div", {}, make("div", { className: "title", textContent: d.title }), make("div", { className: "meta", textContent: d.line }),
        r.retracted ? make("div", { className: "meta problem", textContent: "Retracted" }) : null));
    }));
    if (!shown.length) {
      list.append(make("li", { className: "empty", textContent: field.value.trim() ? "Nothing found." : "Type to search your Florilegium library." }));
    }
    if (list.children[active]) list.children[active].scrollIntoView({ block: "nearest" });
    chips.hidden = !chosen.size;
    chips.replaceChildren(...[...chosen.values()].map((r) => make("li", { title: r.title || "" },
      [r.creator || r.title || r.id, r.year].filter(Boolean).join(" "),
      button("×", () => { toggle(r, false); field.focus(); }, { attrs: { "aria-label": `Leave out ${r.title}` } }))));
    go.disabled = !chosen.size && !shown[active];
    go.textContent = chosen.size > 1 ? `Insert ${chosen.size} papers` : "Insert";
  }
  let timer = null;
  const search = async () => {
    const text = field.value.trim();
    const mine = ++searches;
    try {
      const found = text ? await library.search(base, text, 50) : [];
      if (mine !== searches) return;
      shown = found;
      active = found.length ? 0 : -1;
      note.textContent = "";
      draw();
    } catch (err) {
      if (mine === searches) { note.textContent = err.message; note.className = "problem"; }
    }
  };
  field.addEventListener("input", () => { clearTimeout(timer); timer = setTimeout(search, 180); });
  field.addEventListener("keydown", (e) => {
    const step = { ArrowDown: 1, ArrowUp: -1 }[e.key];
    if (step && shown.length) { e.preventDefault(); active = Math.min(shown.length - 1, Math.max(0, active + step)); draw(); }
    if (e.key === " " && (e.metaKey || e.ctrlKey) && shown[active]) { e.preventDefault(); toggle(shown[active]); }
  });
  onEnter = insert;
  view.append(title, field, list, chips, ...(form ? [make("label", { className: "beside" }, "Show as", form)] : []), note, make("div", { className: "buttons" },
    button("Use what's selected in Florilegium", () => work(async () => {
      const picked = await library.selection(base);
      if (!picked.length) throw new Error("Nothing is selected in Florilegium's list.");
      picked.forEach((r) => chosen.set(r.id, r));
      setTimeout(draw);
    }), { className: "link" }), make("span", { className: "space" }), button("Cancel", close), go));
  if (where) view.append(hint(where));
  draw();
  field.focus();
}

// ------------------------------------------------------------------ Edit Citation (Word)
// A Mac makes "see" into "See" at the space after it. The field asks it not to (autocorrect; a Mac doesn't know autocapitalize),
// and refuses the typed letters in another case. Other replacements stay, such as an accented letter picked by holding a key.
function keepCase(e) {
  const given = (e.data || "").toLowerCase();
  if (e.inputType === "insertReplacementText" && given && !/^[^\x00-\x7f]$/u.test(given) &&
    e.target.value.toLowerCase().includes(given)) e.preventDefault();
}
function edit({ model, locators }) {
  const { items } = model;
  const list = make("ol", { className: "list" });
  const note = hint("");
  const work = working(note);
  const order = make("input", { type: "checkbox", checked: Boolean(model.unsorted), on: { change: () => { model.unsorted = order.checked; } } });
  const leaveOut = (label, key, item) => make("label", { className: "check" }, make("input", { type: "checkbox", checked: Boolean(item[key]),
    on: { change: (e) => { item[key] = e.target.checked; } } }), label);
  function draw() {
    order.checked = Boolean(model.unsorted);
    list.replaceChildren(...items.map((item, i) => {
      const text = (label, key, placeholder = "") => make("label", {}, label, make("input", { type: "text", value: item[key] || "", placeholder,
        autocomplete: "off", spellcheck: false, attrs: { autocorrect: "off", autocapitalize: "off" },
        on: { input: (e) => { item[key] = e.target.value; }, beforeinput: keepCase } }));
      const kinds = locators.includes(item.label) ? locators : [...locators, item.label];
      const change = (label, off, run) => button(label, () => { run(); draw(); }, { className: "small", disabled: off });
      const move = (by) => () => { items.splice(i + by, 0, items.splice(i, 1)[0]); model.unsorted = true; };
      return make("li", {}, make("div", { className: "title", textContent: item.title }), make("div", { className: "meta", textContent: item.line }),
        make("div", { className: "row" }, make("label", {}, "Place", make("select", { on: { change: (e) => { item.label = e.target.value; } } },
          ...kinds.map((k) => make("option", { value: k, textContent: k, selected: k === item.label })))), text("Number", "locator", "3, 12–14")),
        make("div", { className: "row" }, text("Text before", "prefix", "see "), text("Text after", "suffix")),
        make("div", { className: "row buttons" }, leaveOut("Leave out the author", "suppressAuthor", item), leaveOut("Leave out the year", "leaveOutYear", item),
        change("Up", i === 0, move(-1)), change("Down", i === items.length - 1, move(1)),
        change("Remove", items.length === 1, () => items.splice(i, 1))));
    }));
  }
  const save = () => work(() => call("saveCitation", model));
  onEnter = save;
  draw();
  view.append(make("h1", { textContent: "Edit Citation" }),
    ...(model.byHand ? [make("p", { className: "problem", textContent: "This citation's text was changed by hand. Saving replaces that text." })] : []),
    list, make("label", { className: "check" }, order, "Keep this order (otherwise the style sorts them)"),
    hint("Styles with numbers have no author or year to leave out, and some, such as ACS, don't print page numbers. What you choose is kept " +
      "for other styles."), note,
    make("div", { className: "buttons" }, make("span", { className: "space" }), button("Cancel", close), button("Save", save, { className: "primary" })));
}

// ------------------------------------------------------------------ Edit Citation in the reference list (Word)
function listed({ papers = [] }) {
  const note = hint("");
  const work = working(note);
  view.append(make("h1", { textContent: "Only in the reference list" }), hint(papers.length
    ? "These papers aren't cited in the text."
    : "Every paper in this list is cited in the text. To add one that isn't, choose Cite, and Show as: Only in the reference list."));
  if (papers.length) {
    view.append(make("ul", { className: "list" }, ...papers.map((p) => make("li", {}, make("div", { className: "title", textContent: p.title }),
      make("div", { className: "row buttons" }, make("span", { className: "meta", textContent: p.line }), make("span", { className: "space" }),
        button("Take out", () => work(() => call("takeFromList", [p.uris])), { className: "small" }))))),
    hint("Zotero's Refresh takes out papers it doesn't know. Update puts them back."));
  }
  view.append(note, closing());
}

// ------------------------------------------------------------------ Style > More styles…
// `styles`: [{id, title, own}], `own`: the add-in brings it along, so it needs no Florilegium.
function style({ base, styles = [], current = "", markers = null, what = "document" }) {
  const note = hint("");
  const work = working(note);
  const dots = [];
  const list = make("ul", { className: "list pick" }, ...styles.map((s) => {
    const dot = make("input", { type: "radio", name: "style", value: s.id, checked: s.id === current });
    dots.push(dot);
    return make("li", { className: s.id === current ? "chosen" : "", on: { click: () => {
      dots.forEach((d) => { d.checked = d === dot; });
      [...list.children].forEach((li, i) => { li.className = dots[i] === dot ? "chosen" : ""; });
      go.disabled = !canUse();
    } } }, dot, make("div", { className: "title", textContent: s.title }));
  }));
  const chosen = () => (dots.find((d) => d.checked) || {}).value || "";
  const canUse = () => Boolean(base) || styles.some((s) => s.own && s.id === chosen());
  const use = () => { if (chosen() && canUse()) work(() => call("changeStyle", chosen())); };
  const go = button("Use this style", use, { className: "primary", disabled: !canUse() });
  onEnter = use;
  view.append(make("h1", { textContent: `Citation style of this ${what}` }), list);
  if (markers && markers.value === "none") view.append(hint("With this style nothing stands in the text: the references at the foot of a slide are its citations."));
  else if (markers) {
    const select = make("select", { disabled: !markers.can }, make("option", { value: "numbers", textContent: "Numbers: [1]" }),
      make("option", { value: "author-year", textContent: `Author and year: ${markers.example}` }));
    select.value = markers.value;
    select.addEventListener("change", () => work(() => call("changeMarkers", select.value)));
    view.append(make("label", {}, "Citations in the text", select));
    if (!markers.can && current) view.append(hint("This style numbers its citations. For author and year, choose a style such as APA."));
  }
  view.append(base ? hint("For more styles, click Styles in Florilegium, then open this window again.")
    : make("p", { className: "problem", textContent: `Start Florilegium to choose ${styles.some((s) => s.own) ? "one of its styles" : "another style"}.` }), note,
  make("div", { className: "buttons" }, make("span", { className: "space" }), button("Cancel", close),
    go));
}

// ------------------------------------------------------------------ Preferences
function preferences({ title = "Florilegium Preferences", connected, status, advice = "", links = null, instant = null, details = [] }) {
  const note = hint("");
  const work = working(note);
  view.append(make("h1", { textContent: title }), make("p", { className: connected ? "ok" : "problem", textContent: status }));
  if (advice) view.append(hint(advice));
  if (links !== null) {
    const box = make("input", { type: "checkbox", checked: links, on: { change: () => call("setLinks", box.checked) } });
    view.append(make("label", { className: "check" }, box, "Link citations to the papers (DOI)"));
  }
  if (instant) {
    const about = hint("");
    const say = () => { about.textContent = (instant.choices.find((c) => c.value === select.value) || {}).about || ""; };
    const select = make("select", { disabled: !instant.can, on: { change: () => { say(); work(() => call("setInstant", select.value)); } } },
      ...instant.choices.map((c) => make("option", { value: c.value, textContent: c.text })));
    select.value = instant.value;
    say();
    view.append(make("label", {}, "When citations are updated in this document", select), about);
  }
  view.append(make("div", { className: "list" }, make("pre", { textContent: details.join("\n") })), note,
    closing(button("Connect again", () => work(async () => { const d = await call("preferences"); view.replaceChildren(); preferences(d); }))));
}

// ------------------------------------------------------------------ what happened
// `offer`: a better way to work that the person may choose: {title, text, choices: [{value, text, isMain}]}.
function report({ lines = [], questions = [], stopped = false, offer = null }) {
  const note = hint("");
  const work = working(note);
  const title = make("h1", { textContent: questions.length ? "Citations changed by hand" : offer ? offer.title : "Florilegium" });
  view.append(title);
  if (lines.length) view.append(make("ul", { className: "lines" }, ...lines.map((l) => make("li", { className: l.kind || "", textContent: l.text }))));
  if (questions.length) {
    view.append(hint("These citations don't show the text the style gives them. Nothing is changed until you choose."),
      make("ul", { className: "list" }, ...questions.map((q) => {
        const answer = (a) => () => work(() => call("answer", q.name, a));
        return make("li", {}, make("div", { textContent: `Yours: "${q.now}"` }), make("div", { className: "meta", textContent: `The style's: "${q.would}"` }),
          make("div", { className: "row buttons" }, button("Show", () => work(() => call("showCitation", q.name, q.now)), { className: "small" }),
            button("Keep mine", answer("keep"), { className: "small" }), button("Use the style's", answer("replace"), { className: "small" })));
      })));
  }
  if (offer) {
    const choose = (value) => () => work(() => call("takeOffer", value));
    const buttons = offer.choices.map((c) => button(c.text, choose(c.value), c.isMain ? { className: "primary" } : {}));
    view.append(make("p", { textContent: offer.text }), note, make("div", { className: "buttons" }, buttons[0], make("span", { className: "space" }), ...buttons.slice(1)));
    title.tabIndex = -1;                               // it comes in the middle of something, so a key pressed just then must not choose
    title.focus({ preventScroll: true });
    return;
  }
  const last = closing(...(stopped ? [button("Update the others", () => work(() => call("updateRest")))] : []));
  view.append(note, last);
  if (!questions.length) onEnter = close;
  last.lastElementChild.focus({ preventScroll: true });          // it stands below the edge when there is much to say, and the title was gone
}

// A citation with several papers: which one to open in Florilegium.
function pick({ papers }) {
  const note = hint("");
  const work = working(note);
  view.append(make("h1", { textContent: "Which paper?" }), make("ul", { className: "list pick" }, ...papers.map((p) => (
    make("li", { on: { click: () => work(() => call("showReference", p.id)) } }, make("div", {}, make("div", { className: "title", textContent: p.title }),
      make("div", { className: "meta", textContent: p.line })))))), note, closing());
}

// The bar follows what the text says, "Writing citations: 40 of 120…" or "35%". Where it doesn't say, the bar only moves.
function progress({ text }) {
  const line = make("p", {});
  const done = make("div", {});
  const bar = make("div", { attrs: { role: "progressbar", "aria-label": "Progress" } }, done);
  further = (now) => {
    const [, part, all, percent] = /(\d+) of (\d+)|(\d+)%/.exec(now) || [];
    const share = percent ? Number(percent) : all > 0 ? Math.round((100 * part) / all) : null;
    line.textContent = now;
    bar.className = share === null ? "bar" : "bar known";
    if (share === null) bar.removeAttribute("aria-valuenow"); else bar.setAttribute("aria-valuenow", String(share));
    done.style = share === null ? "" : `width: ${Math.min(100, share)}%`;
  };
  view.append(make("h1", { textContent: "Florilegium" }), line, bar);
  further(text);
}

const VIEWS = { cite, edit, listed, style, preferences, report, pick, progress };

// Last, when everything above is there: Office may answer at once.
Office.onReady(() => {
  Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, receive, () => {
    const knock = () => { if (!isShown) { tell({ type: "ready" }); setTimeout(knock, 700); } };
    knock();
  });
});
