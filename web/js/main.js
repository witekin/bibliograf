// Landing controller for the www build. The PAGE ITSELF is rendered by the
// engine's own render_page (browser transport) -- the SAME front end the local
// build uses. This script only HYDRATES it: it boots the in-browser engine,
// binds the controls the page already carries, and moves bytes across the JS
// <-> Pyodide-FS boundary. No bibliography logic lives here; it calls the Python
// orchestrator (web/app.py, loaded as `app`), which reuses the engine. Nothing
// is sent anywhere: the file goes into the virtual FS, the engine runs on that
// path, the result comes back out as a Blob to download.
//
// One render source: a profile or language change does not rebuild the DOM by
// hand -- it asks app.render_main() for the fresh <main> (rendered by the same
// render_page) and swaps it in, then re-binds. So there is no second layout to
// drift from the desktop one.

import { t, setLang, getLang, availableLangs, loadCatalogs } from "./i18n.js";

const $ = (id) => document.getElementById(id);
const MB = 1024 * 1024;
const SIZE_LIMIT = 50 * MB;            // a real bibliography sheet is < 1 MB
const MIME = {
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  md: "text/markdown",
};

let pyodide = null;
let app = null;              // PyProxy of the `app` module
let currentName = null;      // display name of the WORKING file (FS-resident); it
                             // changes on convert/relabel, and drives download names.
                             // The file lives in the Pyodide FS and survives a DOM
                             // re-render, so we never re-write it from a JS File —
                             // that would clobber a convert/relabel done in place.
let lastConfirmBody = "";    // the „generate despite notes?” body, "" when clean
let transformDirty = false;  // the working file was convert/relabel-transformed in place
                             // (an ephemeral /work copy, LOST unless downloaded); keeps
                             // the persist button shown even on a clean, note-free sheet.

// --- tiny helpers -------------------------------------------------------------

function store(key, value) {
  try { localStorage.setItem(key, value); } catch (e) { /* private mode: session only */ }
}
function recall(key) {
  try { return localStorage.getItem(key); } catch (e) { return null; }
}
function humanSize(n) {
  if (n >= MB) return (n / MB).toFixed(1) + " MB";
  if (n >= 1024) return Math.round(n / 1024) + " KB";
  return n + " B";
}
function stemOf(name) {
  return (name || "bibliografia").replace(/\.xlsx$/i, "");
}
function setStatus(el, msg, isError) {
  if (!el) return;
  el.textContent = msg || "";
  el.classList.toggle("error", !!isError);
}

// Read a file the engine wrote into the FS and download it in ONE step (no
// intermediate „now click the link”): a throwaway anchor, clicked programmatically.
function triggerDownload(fsPath, filename, mime) {
  const bytes = pyodide.FS.readFile(fsPath);
  const url = URL.createObjectURL(new Blob([bytes], { type: mime }));
  const a = document.createElement("a");
  a.href = url; a.download = filename;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}

// Read a file the engine wrote into the FS and hand it to a download link.
function wireDownload(anchor, fsPath, filename, mime) {
  const bytes = pyodide.FS.readFile(fsPath);
  const blob = new Blob([bytes], { type: mime });
  if (anchor._url) URL.revokeObjectURL(anchor._url);
  anchor._url = URL.createObjectURL(blob);
  anchor.href = anchor._url;
  anchor.download = filename;
  anchor.hidden = false;
}

// --- capability gate ----------------------------------------------------------

function capable() {
  const hasWasm = typeof WebAssembly === "object" &&
    typeof WebAssembly.instantiate === "function";
  const hasFile = typeof File !== "undefined" && typeof FileReader !== "undefined" &&
    typeof Blob !== "undefined" && typeof URL.createObjectURL === "function";
  return hasWasm && hasFile;
}

// --- boot ---------------------------------------------------------------------

const PYSETUP = `
import sys, os, zipfile
sys.path.insert(0, "/pkg")
os.makedirs("/work", exist_ok=True)
with zipfile.ZipFile("/pkg.zip") as z:
    z.extractall("/pkg")
import app
`;

async function boot() {
  const bootEl = $("boot");
  const msg = $("boot-msg");
  try {
    if (msg) msg.textContent = t("web.boot_step_runtime");
    if (typeof loadPyodide !== "function") throw new Error("loadPyodide missing");
    pyodide = await loadPyodide({ indexURL: "pyodide/" });

    if (msg) msg.textContent = t("web.boot_step_packages");
    await pyodide.loadPackage("lxml");   // compiled WASM wheel, same-origin from the local lock

    if (msg) msg.textContent = t("web.boot_step_pkg");
    const zip = new Uint8Array(await (await fetch("pkg.zip")).arrayBuffer());
    pyodide.FS.writeFile("/pkg.zip", zip);
    await pyodide.runPythonAsync(PYSETUP);
    app = pyodide.pyimport("app");

    // Pin both language targets (interface + sheet) the engine localizes in.
    pinLangs();
    if (bootEl) bootEl.hidden = true;
    ready();
  } catch (e) {
    if (bootEl) bootEl.classList.add("failed");
    if (msg) msg.textContent = t("web.boot_error") + ": " + (e && e.message ? e.message : e);
    console.error(e);
  }
}

// The engine is up: let the controls it backs work. Generate stays disabled
// until a valid file is loaded (handleFile flips it).
function ready() {
  const p = $("profile"); if (p) p.disabled = false;
}

// --- language targets (interface + sheet), localStorage-backed ----------------
// The two targets the language modal shows: the interface language (getLang) and
// the sheet-headers language. When „linked” (the default), the sheet follows the
// interface — the same model as the local build's settings, kept here in
// localStorage since the www build has no settings.json.

function isLinked() { return recall("sheet_language_linked") !== "0"; }
function sheetLangOf() {
  return isLinked() ? getLang() : (recall("sheet_language") || getLang());
}
// Push both language targets into the engine so validate / new_sheet / the render
// all see the same state.
function pinLangs() {
  if (!app) return;
  app.set_lang(getLang());
  app.set_sheet_linked(isLinked());
  app.set_sheet_lang(sheetLangOf());
}

// --- re-render (one source) ---------------------------------------------------

// Swap <main> for a freshly rendered one (same render_page, browser transport)
// for the current language + profile, then re-bind. Used on a language switch
// and on a profile change (so the style-preview dialog and the profile-tagged
// labels follow). A loaded file is re-applied so its data state is not lost.
async function rerender() {
  if (!app) return;
  pinLangs();
  const lang = getLang();
  const prof = $("profile") ? $("profile").value : "";
  const main = document.querySelector("main");
  main.innerHTML = app.render_main(lang, prof, sheetLangOf(), isLinked());
  document.documentElement.lang = lang;
  wire();
  const bootEl = $("boot"); if (bootEl) bootEl.hidden = true;
  ready();
  // The working file is still in the FS after the DOM swap — do NOT re-write it
  // from a JS File (that would undo a convert/relabel done in place). Just restore
  // the loaded look and re-validate the CURRENT file with the new style.
  if (currentName) { restoreLoaded(); revalidate(); }
}

// Restore the „file loaded” look after a re-render (no FS write): the drop zone's
// loaded state and the „Wczytano: <currentName>” hint.
function restoreLoaded() {
  const zone = $("dropzone"); if (zone) zone.classList.add("loaded");
  const hint = $("drop-hint");
  if (hint && currentName) hint.textContent = t("web.file_loaded", { name: currentName });
}

// --- language switch ----------------------------------------------------------

async function onLangChange(value) {
  const lang = setLang(value);
  store("interface_language", lang);
  document.documentElement.lang = lang;
  if (app) { pinLangs(); await rerender(); }   // sheet follows if linked
}

// The sheet-headers target (own row in the modal, only when not linked).
async function onSheetLangChange(value) {
  store("sheet_language", value);
  if (app) { pinLangs(); await rerender(); }
}

// „Sheet language as in the interface”: when re-checked, the sheet snaps back to
// the interface language.
async function onLinkChange(checked) {
  store("sheet_language_linked", checked ? "1" : "0");
  if (checked) store("sheet_language", getLang());
  if (app) { pinLangs(); await rerender(); }
}

// --- profile change -----------------------------------------------------------

async function onProfileChange() {
  const prof = $("profile").value;
  store("last_profile", prof);
  await rerender();
}

// --- upload (button + dropzone, one handler) ----------------------------------

function pickFirstXlsx(fileList, statusEl) {
  const files = Array.from(fileList || []);
  if (files.length === 0) return null;
  const xlsx = files.filter((f) => f.name.toLowerCase().endsWith(".xlsx"));
  if (xlsx.length === 0) {
    setStatus(statusEl, t("web.no_xlsx_in_drop"), true);
    return null;
  }
  if (files.length > 1 || xlsx.length !== files.length) {
    setStatus(statusEl, t("web.took_first_xlsx", { name: xlsx[0].name }));
  }
  return xlsx[0];
}

async function handleFile(file, adopt = true) {
  const status = $("status");
  const dataState = $("data-state");
  const zone = $("dropzone");
  const hint = $("drop-hint");
  resetOutputs();
  if (zone) zone.classList.remove("loaded", "invalid");

  // Fast gate: extension + non-empty + size limit. Rejects the obvious without
  // waking the engine.
  if (!file.name.toLowerCase().endsWith(".xlsx")) {
    if (zone) zone.classList.add("invalid");
    setStatus(status, t("web.not_xlsx"), true);
    setStatus(dataState, t("web.not_xlsx"), true);
    return;
  }
  if (file.size === 0) {
    if (zone) zone.classList.add("invalid");
    setStatus(status, t("web.file_empty"), true);
    setStatus(dataState, t("web.file_empty"), true);
    return;
  }
  if (file.size > SIZE_LIMIT) {
    if (zone) zone.classList.add("invalid");
    setStatus(status, t("web.file_too_big",
      { size: humanSize(file.size), limit: humanSize(SIZE_LIMIT) }), true);
    return;
  }

  const bytes = new Uint8Array(await file.arrayBuffer());
  const fsPath = app.prepare_input(file.name);   // engine reads a real-named copy
  pyodide.FS.writeFile(fsPath, bytes);
  currentName = file.name;                        // provisional; validate returns the
                                                  // canonical working name (our own
                                                  // download tokens trimmed) below
  transformDirty = false;                         // a fresh upload starts clean
  if (zone) zone.classList.add("loaded");
  if (hint) hint.textContent = t("web.file_loaded", { name: file.name });

  // Real gate: reuse the engine's own detectors AND run the same check the local
  // page runs by itself on every visit, so the gaps/warnings show right after
  // upload (not only after generating). Pass the chosen style so the check is the
  // one that style would apply.
  setStatus(status, t("web.validating"));
  const res = revalidate();
  // Adopt the engine's canonical working name for display (our own download tokens
  // trimmed from a re-uploaded copy), so „Wczytano:” and later download names all
  // build on the same stable base.
  if (res && res.working_name) {
    currentName = res.working_name;
    if (hint) hint.textContent = t("web.file_loaded", { name: currentName });
  }
  if (adopt) adoptSheetProfile(res);
}

// Switch the dropdown to the sheet's own saved style (settings precedence: the
// profile is a property of THIS bibliography). Called on the events where the
// working file CHANGES — a fresh upload, a convert-in-place, a relabel-in-place —
// never on a plain re-render (that would undo a user's own pick). Returns whether
// it switched.
function adoptSheetProfile(res) {
  if (!res || !res.ok || !res.sheet_profile) return false;
  const sel = $("profile");
  if (sel && sel.value !== res.sheet_profile
      && [...sel.options].some((o) => o.value === res.sheet_profile)) {
    sel.value = res.sheet_profile;
    store("last_profile", res.sheet_profile);
    revalidate();                 // re-check with the adopted style
    return true;
  }
  return false;
}

// Run the engine's validate on the current working file and paint the data step —
// the same path an upload takes, so it can also re-run after a convert-in-place
// (the working file is the converted one by then). All engine-rendered: the check
// card (_check_block) or the old-format offer (_convert_offer), never hand-built.
function revalidate() {
  const status = $("status"), dataState = $("data-state"), zone = $("dropzone");
  const g = $("generate");
  const da = $("data-actions");
  const mm = $("mismatch");
  const res = JSON.parse(app.validate($("profile") ? $("profile").value : ""));
  // The header-language „relabel to X” offer, engine-rendered (server._mismatch_banner);
  // present only when the sheet's headers differ from the sheet-language target.
  if (mm) mm.innerHTML = res.mismatch_html || "";
  if (res.ok) {
    setStatus(status, "");
    if (dataState) dataState.innerHTML = res.check_html || "";
    setStepState(res.state);
    lastConfirmBody = res.confirm_body || "";   // gate Generate if there are notes
    if (g) g.disabled = false;
    // „Download sheet” (persist the working file) is offered when the sheet on screen
    // would differ from the file the user holds -- notes to write, the chosen style
    // differs from the sheet's own, OR the file was convert/relabel-transformed (an
    // ephemeral /work copy, lost unless downloaded). One why-agnostic control.
    const sel = $("profile");
    const profileDiffers = !!res.sheet_profile && sel && sel.value !== res.sheet_profile;
    if (da) da.hidden = !(res.state !== "ok" || profileDiffers || transformDirty);
  } else if (res.error_kind === "old_format") {
    setStatus(status, "");                       // clear „checking file…”
    if (dataState) dataState.innerHTML = res.convert_offer || "";
    setStepState("error");
    lastConfirmBody = "";
    if (g) g.disabled = true;
    if (da) da.hidden = true;
  } else {
    if (zone) zone.classList.add("invalid");
    if (g) g.disabled = true;
    setStatus(status, res.message, true);
    if (dataState) { dataState.textContent = res.message; dataState.classList.add("error"); }
    lastConfirmBody = "";
    if (da) da.hidden = true;
  }
  return res;
}

// --- outputs ------------------------------------------------------------------

// Progressive disclosure: every result region starts hidden and only the one
// matching the current state is shown.
function resetOutputs() {
  const ids = ["gen-message", "result", "preview-wrap", "data-actions"];
  for (const id of ids) { const el = $(id); if (el) el.hidden = true; }
}

// The Generate click is a GATE: when the check found notes, it opens the same
// „generate despite the notes?” confirmation the local page shows (body filled by
// validate, from server._confirm_body), and only „generate anyway” proceeds.
function onGenerate() {
  if (!app) return;
  if (lastConfirmBody) {
    const body = $("confirm-body");
    if (body) body.innerHTML = lastConfirmBody;
    const dlg = $("mconfirm");
    if (dlg && dlg.showModal) { dlg.showModal(); return; }
  }
  doGenerate();
}

async function doGenerate() {
  if (!app) return;
  const status = $("status");
  const btn = $("generate");
  if (btn) btn.disabled = true;
  setStatus(status, t("web.generating"));
  await new Promise((r) => setTimeout(r, 0));   // let the status paint before WASM blocks
  try {
    const res = JSON.parse(app.generate($("profile").value));
    store("last_profile", $("profile").value);
    if (!res.ok) {
      // Defensive: an old-format file should have been caught at validate. If it
      // reaches here, re-run validate so the data step shows the convert offer.
      if (res.error_kind === "old_format") { revalidate(); return; }
      setStatus(status, res.message, true);
      return;
    }
    // The finished-file card, rendered by the engine (server._result_card) — same
    // card the local page shows, with download links in place of open-in-Word.
    const result = $("result");
    result.innerHTML = res.result_card;
    result.hidden = false;
    const stem = stemOf(currentName);
    // The card carries #dl-docx / #dl-md; fill them with the FS bytes now that the
    // card is in the DOM.
    wireDownload($("dl-docx"), res.docx, `${stem}-${$("profile").value}.docx`, MIME.docx);
    wireDownload($("dl-md"), res.md, `${stem}-${$("profile").value}.md`, MIME.md);
    // The „save notes into a sheet” action already sits in the data step (shown by
    // revalidate when there are notes) — nothing to reveal here.
    // The on-page preview (the browser's stand-in for open-in-Word), collapsible.
    $("preview").innerHTML = res.preview_html;
    $("preview-wrap").hidden = false;
    let m = t("web.generated", { count: res.count });
    if (res.skipped > 0) m += t("web.skipped_note", { skipped: res.skipped });
    // The generate result belongs BY the finished-file card, not in the file step.
    const gm = $("gen-message"); if (gm) { gm.textContent = m; gm.hidden = false; }
    setStatus(status, "");
  } finally {
    if (btn) btn.disabled = false;
  }
}

// Colour the DATA step badge (the 3rd in the browser build: style, file, data,
// generate) to match the state, the way the local page's badge does. The text in
// #data-state and the notes table carry the detail; this is just the at-a-glance
// cue. Safe if the class is unstyled — it only adds a hint, never removes the
// number.
function setStepState(state) {
  const li = document.querySelectorAll("ol.steps > li")[2];
  const badge = li && li.querySelector(".step");
  if (!badge) return;
  badge.classList.remove("warning", "error");
  if (state === "warning" || state === "error") badge.classList.add(state);
}

async function onAnnotate() {
  if (!app) return;
  const status = $("status");
  setStatus(status, t("web.annotating"));
  await new Promise((r) => setTimeout(r, 0));
  const res = JSON.parse(app.annotate($("profile").value));
  if (!res.ok) { setStatus(status, res.message, true); return; }
  // One click: annotate AND download. The button stays, so clicking again just
  // re-downloads — no „shrinks first, downloads on the second click”. The engine
  // names the download (working name + a minute-stamp, so repeated saves stay
  // unique without the browser's „ (1)(2)” counters).
  triggerDownload(res.path, res.filename || `${stemOf(currentName)}.xlsx`, MIME.xlsx);
  setStatus(status, t("web.annotated_ready"));
}

// Relabel the sheet's headers to the target language IN PLACE (the browser
// counterpart of the local page's /relabel), then re-validate: the mismatch offer
// clears and the user carries on with the same file.
async function onRelabel(lang) {
  if (!app) return;
  await new Promise((r) => setTimeout(r, 0));
  const res = JSON.parse(app.relabel_in_place(lang));
  if (!res.ok) { setStatus($("status"), res.message, true); return; }
  currentName = res.filename || currentName;   // headers relabeled → new working name
  transformDirty = true;             // the relabeled file lives only in /work now
  restoreLoaded();
  adoptSheetProfile(revalidate());
}

async function onConvert() {
  if (!app) return;
  const status = $("status");
  setStatus(status, t("web.converting"));
  await new Promise((r) => setTimeout(r, 0));
  const res = JSON.parse(app.convert_old(sheetLangOf()));
  if (!res.ok) { setStatus(status, res.message, true); return; }
  // Convert-in-place: app.convert_old made the converted file the working input and
  // gave it a proper name. Adopt that name, restore the loaded look, re-validate —
  // the old-format offer clears and the user carries on. No separate „download
  // converted” sheet: if they want the file, „download sheet with notes” is the
  // useful one (it carries the notes too).
  currentName = res.filename || currentName;
  transformDirty = true;             // the converted 3.0 file lives only in /work now
  restoreLoaded();
  adoptSheetProfile(revalidate());   // the converted sheet may carry its own style
  setStatus(status, t("web.converted_ready"));
}

async function onNewSheet() {
  if (!app) return;
  const status = $("new-status");
  setStatus(status, "");
  await new Promise((r) => setTimeout(r, 0));
  const res = JSON.parse(app.new_sheet($("profile").value, sheetLangOf()));
  if (!res.ok) { setStatus(status, res.message, true); return; }
  // One click: generate AND download the empty template (no second „now click the
  // link” button). The steps below tell the user what to do with it.
  triggerDownload(res.path, res.filename, MIME.xlsx);
  // The 1-2-3 steps are always visible in the dialog; nothing to reveal here.
}

// --- wiring (run on boot AND after every re-render) ---------------------------

function on(id, event, handler) {
  const el = $(id);
  if (el) el.addEventListener(event, handler);
}

// Onboarding state (0.53 A+B): the download banner's dismissal and the „how it
// works" collapse, both localStorage-backed, client-side only (nothing leaves the
// tab). rerender() re-runs render_main() (server defaults: banner visible, callout
// hidden, <details open>) then wire() on EVERY language/profile swap, so any state
// JS applied is WIPED unless re-applied — hence applyOnboardingState() runs inside
// wire() and on boot. Idempotent and null-safe: fine to call repeatedly and when
// the elements are absent. recall()/store() are already try/catch-wrapped.
function applyOnboardingState() {
  const banner = $("dl-banner");
  const callout = $("dl-callout");
  if (recall("bibliograf-dl-dismissed") === "1") {
    if (banner) banner.hidden = true;      // hide the top banner…
    if (callout) callout.hidden = false;   // …and reveal the in-section fallback
  }
  // The server renders <details open>; clear .open ONLY when the flag says the
  // user collapsed it. JS never re-implements the toggle (that double-fires and
  // breaks native keyboard/ARIA) — it only sets the initial state here.
  const hiw = $("hiw");
  if (hiw && recall("bibliograf-hiw-collapsed") === "1") hiw.open = false;
}

// Delegated document-level listeners: added ONCE (they survive the <main> swap on
// re-render, so they must not be re-added in wire()). Two jobs the strict CSP took
// away from inline handlers: opening a dialog from a [data-dialog] button, and
// stopping the steps form from submitting (there is no server to submit to).
function wireGlobal() {
  document.addEventListener("click", (e) => {
    // Clicking the backdrop closes a modal: the click lands on the <dialog>
    // element itself (its content is inside), never on a child.
    if (e.target.tagName === "DIALOG") { e.target.close(); return; }
    const opener = e.target.closest("[data-dialog]");
    if (opener) {
      const dlg = document.getElementById(opener.getAttribute("data-dialog"));
      if (dlg && dlg.showModal) dlg.showModal();
    }
    // „Generate anyway” inside the confirmation: close it and compose.
    const anyway = e.target.closest('[data-action="generate-anyway"]');
    if (anyway) {
      const dlg = document.getElementById("mconfirm");
      if (dlg && dlg.open) dlg.close();
      doGenerate();
    }
    // „Convert” in the old-format offer (rendered by _convert_offer in the data step).
    if (e.target.closest('[data-action="convert"]')) onConvert();
    // „Relabel to X” in the header-mismatch banner.
    const rl = e.target.closest('[data-action="relabel"]');
    if (rl) onRelabel(rl.getAttribute("data-lang"));
    // „Back to fixes” closes the confirmation without composing.
    if (e.target.closest('[data-action="confirm-close"]')) {
      const dlg = document.getElementById("mconfirm");
      if (dlg && dlg.open) dlg.close();
    }
    // Dismiss the offline-download banner: remember it, hide the banner, reveal
    // the in-section callout. Click bubbles, so delegation is fine here (unlike the
    // <details> toggle). If „how it works" is currently collapsed, auto-expand it
    // (and persist that) so the fallback callout is actually visible — the owner's
    // choice, so the close button is never a dead control.
    if (e.target.closest('[data-action="dismiss-dl"]')) {
      store("bibliograf-dl-dismissed", "1");
      const banner = $("dl-banner");
      const callout = $("dl-callout");
      if (banner) banner.hidden = true;
      if (callout) callout.hidden = false;
      const hiw = $("hiw");
      if (hiw && !hiw.open) {
        hiw.open = true;                            // fires the toggle listener,
        store("bibliograf-hiw-collapsed", "0");     // which also persists this
      }
    }
  });
  document.addEventListener("submit", (e) => {
    if (e.target && e.target.id === "steps") e.preventDefault();
  });
}

function wire() {
  on("mlang-interface", "change", (e) => onLangChange(e.target.value));
  on("mlang-sheet", "change", (e) => onSheetLangChange(e.target.value));
  on("mlang-link", "change", (e) => onLinkChange(e.target.checked));
  on("profile", "change", onProfileChange);

  const input = $("file-input");
  const zone = $("dropzone");
  if (zone && input) {
    zone.addEventListener("click", () => input.click());
    zone.addEventListener("keydown", (e) => {
      if (e.key === "Enter" || e.key === " ") { e.preventDefault(); input.click(); }
    });
    input.addEventListener("change", () => {
      const f = pickFirstXlsx(input.files, $("status"));
      if (f) handleFile(f);
    });
    zone.addEventListener("dragover", (e) => { e.preventDefault(); zone.classList.add("dragover"); });
    zone.addEventListener("dragleave", () => zone.classList.remove("dragover"));
    zone.addEventListener("drop", (e) => {
      e.preventDefault();
      zone.classList.remove("dragover");
      const f = pickFirstXlsx(e.dataTransfer.files, $("status"));
      if (f) handleFile(f);
    });
  }

  on("generate", "click", onGenerate);
  on("annotate", "click", onAnnotate);
  on("new-sheet", "click", onNewSheet);
  // #convert is a data-action button now (wireGlobal handles it).

  // „How it works" collapse memory: the `toggle` event does NOT bubble, so bind
  // it DIRECTLY to the recreated <details> every render (never via the delegated
  // document listener). Writes the flag from .open; the initial state is set by
  // applyOnboardingState() below, not by re-implementing the toggle.
  const hiw = $("hiw");
  if (hiw) hiw.addEventListener("toggle", () => {
    store("bibliograf-hiw-collapsed", hiw.open ? "0" : "1");
  });

  // Re-apply the persisted onboarding state after every render (render_main resets
  // to the server defaults). Runs last so the elements it touches are all present.
  applyOnboardingState();
}

// --- start --------------------------------------------------------------------

async function start() {
  // The language the page was built/served in (baked into <html lang>), read
  // before we touch it, so we can tell whether a remembered choice differs.
  const built = document.documentElement.getAttribute("lang") || "pl";

  // Load the shipped catalogues first, so even the loader/capability text is
  // localized. A fetch failure is non-fatal: t() then shows raw keys.
  try { await loadCatalogs(); } catch (e) { console.error(e); }

  // Language: remembered choice, else the browser's, else the default. The page
  // was built in the default language; if the remembered choice differs, the
  // first re-render (after boot) brings the page to it.
  const remembered = recall("interface_language");
  const navLang = (navigator.language || "pl").slice(0, 2);
  const initial = remembered || (availableLangs().includes(navLang) ? navLang : "pl");
  setLang(initial);
  document.documentElement.lang = getLang();

  if (!capable()) {
    const bootEl = $("boot"); if (bootEl) bootEl.hidden = true;
    const un = $("unsupported"); if (un) un.hidden = false;
    return;
  }
  wireGlobal();   // once: dialog openers + submit guard survive the <main> swap
  wire();
  await boot();

  // Restore the remembered STYLE (last_profile) -- a per-browser preference, like the
  // language above. Applied at boot BEFORE any sheet is loaded; a sheet's own style
  // then overrides it via adoptSheetProfile (precedence: sheet-profile > last_profile >
  // the baked default). Only if it is still a shipped option.
  const sel = $("profile");
  const rememberedProfile = recall("last_profile");
  let profileRestored = false;
  if (sel && rememberedProfile && sel.value !== rememberedProfile
      && [...sel.options].some((o) => o.value === rememberedProfile)) {
    sel.value = rememberedProfile;
    profileRestored = true;
  }

  // If the remembered language OR style differs from what the page was built in,
  // bring the whole page to it now that the engine can render.
  if (app && (getLang() !== built || profileRestored)) await rerender();
}

start();
