// Little helpers to build a page with, for the windows and Word's panel. What comes from a library or a document goes in as text,
// never as HTML.
export function make(tag, props = {}, ...children) {
  const { attrs = {}, on = {}, ...rest } = props;
  const el = Object.assign(document.createElement(tag), rest);
  for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, v);
  for (const [k, f] of Object.entries(on)) el.addEventListener(k, f);
  el.append(...children.filter((c) => c !== null && c !== undefined));
  return el;
}
export const button = (text, run, more = {}) => make("button", { type: "button", textContent: text, on: { click: run }, ...more });
