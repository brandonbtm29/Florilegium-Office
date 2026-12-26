// The buttons of the Florilegium tab. They run in the add-in's own page (the manifests ask for a shared runtime), which stays
// out of sight since 0.6.0 (host.js). With `pane`, for manifests from before that, a button opens the pane, and what it did
// or couldn't do is said there.
//
// `actions`: name in the manifest (<FunctionName>) -> what to do. `ready`: resolves when the pane has looked for
// Florilegium; before that, a button that needs the library would find none.

/* global Office */

export function connectRibbon(actions, ready = Promise.resolve(), { pane = true } = {}) {
  if (!Office.actions || !Office.actions.associate) return false;      // a manifest from before 0.4.0, or an old Office
  for (const [name, run] of Object.entries(actions)) {
    Office.actions.associate(name, async (event) => {
      try {
        if (pane && Office.addin && Office.addin.showAsTaskpane) await Office.addin.showAsTaskpane();
      } catch (err) {
        console.warn(err);                             // the work can still be done
      }
      if (event && event.completed) event.completed();   // Office takes the next click; the pane shows it is busy
      try {
        await ready;
        await run();
      } catch (err) {
        console.error(err);
      }
    });
  }
  return true;
}

// Brings a part of the pane into view and puts the cursor in it.
export function goTo(element) {
  window.focus();
  element.scrollIntoView({ block: "nearest" });
  element.focus();
}
