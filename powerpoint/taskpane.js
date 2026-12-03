import { findFlorilegium } from "../shared/connection.js?v=0.1.0";
import { ADDIN_VERSION } from "../shared/version.js?v=0.1.0";

const $ = (id) => document.getElementById(id);
let office = { host: "?", platform: "?", version: "?" };
let lastResult = null;

Office.onReady(() => {
  const d = (Office.context && Office.context.diagnostics) || {};
  office = { host: d.host || "?", platform: d.platform || "?", version: d.version || "?" };
  $("retry").addEventListener("click", connect);
  connect();
});

async function connect() {
  setStatus("Looking for Florilegium on this computer…");
  showHint("");
  $("retry").hidden = true;
  showDetails();

  lastResult = await findFlorilegium({
    onSlow: () => showHint(
      "Still waiting. If PowerPoint or your browser asks whether this add-in may reach apps on this computer, " +
      "choose Allow."),
  });

  if (lastResult.found) {
    const s = lastResult.status;
    const refs = typeof s.references === "number" ? ` (${s.references.toLocaleString()} references)` : "";
    setStatus(`Connected to Florilegium ${s.version || ""}${refs}.`, "ok");
    showHint("");
  } else {
    setStatus("Florilegium isn't running on this computer, or PowerPoint can't reach it.", "problem");
    showHint(adviceFor(office.platform));
    $("retry").hidden = false;
  }
  showDetails();
}

function adviceFor(platform) {
  const start = "Start Florilegium on this computer, then click Try again.";
  if (platform === "Mac") {
    return start + " PowerPoint for Mac needs Florilegium's secure connection (https, port 23121), " +
      "which comes in Florilegium 0.6.";
  }
  return start;
}

function setStatus(text, kind = "") {
  const el = $("status-text");
  el.textContent = text;
  el.className = kind;
}

function showHint(text) {
  const el = $("hint");
  el.textContent = text;
  el.hidden = !text;
}

function showDetails() {
  const lines = [
    `Add-in: ${ADDIN_VERSION}`,
    `Office: ${office.host} | ${office.platform} | ${office.version}`,
    `Page: ${location.origin}`,
  ];
  if (lastResult) {
    for (const t of lastResult.tried) {
      lines.push(`${t.base}: ${t.ok ? "OK" : t.error} (${t.ms} ms)`);
    }
  }
  $("details-text").textContent = lines.join("\n");
}
