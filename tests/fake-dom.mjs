// As much of a page as Word's panel (word/panel.js) needs, for the tests: elements with their text, attributes and listeners.
class Element {
  constructor(tag) { Object.assign(this, { tag, className: "", hidden: false, value: "", scrollTop: 0, parent: null, children: [], attrs: {}, heard: {} }); }
  append(...nodes) { nodes.forEach((n) => { if (n instanceof Element) n.parent = this; this.children.push(n); }); }
  replaceChildren(...nodes) { this.children = []; this.append(...nodes); }
  get textContent() { return this.children.map((c) => (c instanceof Element ? c.textContent : String(c))).join(""); }
  set textContent(t) { this.children = t === "" ? [] : [String(t)]; }
  setAttribute(k, v) { this.attrs[k] = v; }
  addEventListener(type, f) { (this.heard[type] = this.heard[type] || []).push(f); }
  focus() { globalThis.document.activeElement = this; }
  scrollIntoView() { this.shown = true; }
  // "li", "button.entry", ".look"
  matches(what) { const [tag, name] = what.split("."); return (!tag || tag === this.tag) && (!name || this.className.split(" ").includes(name)); }
  querySelectorAll(what) { return this.children.filter((c) => c instanceof Element).flatMap((c) => [...(c.matches(what) ? [c] : []), ...c.querySelectorAll(what)]); }
  querySelector(what) { return this.querySelectorAll(what)[0] || null; }

  // For the tests.
  tell(type, more = {}) { return Promise.all((this.heard[type] || []).map((f) => f({ key: "", preventDefault() {}, target: this, ...more }))); }
  click(text) {
    const all = this.querySelectorAll("button").filter((b) => b.textContent === text && !b.hidden);
    if (all.length !== 1) throw new Error(`${all.length} buttons say "${text}"`);
    return all[0].tell("click");
  }
  // The entries of a list as text, their parts apart.
  lines(what = "li") {
    const parts = (e) => (e.children.some((c) => c instanceof Element) ? e.children.flatMap((c) => (c instanceof Element ? parts(c) : [c])) : [e.textContent]);
    return this.querySelectorAll(what).map((li) => parts(li).filter(Boolean).join(" | "));
  }
}

// `ids`: the elements the page has from the start.
export function installPage(...ids) {
  const byId = Object.fromEntries(ids.map((id) => [id, new Element("main")]));
  globalThis.document = { createElement: (tag) => new Element(tag), getElementById: (id) => byId[id] || null, activeElement: null };
  return byId[ids[0]];
}
