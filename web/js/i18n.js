// Thin reader over the shipped language catalogues -- no strings of its own.
//
// Every clause the landing shows lives in `lang/<code>.json`, the SAME file the
// engine reads: the browser chrome (dropzone, loading steps, capability warning)
// under the `web.*` section, the labels it shares with the local page under their
// existing keys (`html.*`). One source, so a wording change propagates to the
// portable page and this one at once; nothing is duplicated in JavaScript.
//
// The catalogues are fetched same-origin BEFORE Pyodide boots, so even the loader
// messages are localized. `t()` resolves a dotted key ("web.tagline",
// "html.btn_generate") to its clause and fills {named} slots. Plural lists are not
// used by the landing, so `t()` deals only in plain strings.

const DEFAULT_LANG = "pl";

const catalogs = {};      // code -> parsed catalogue
let langs = [];           // available codes, from lang/available.json
let currentLang = DEFAULT_LANG;

// Fetch the shipped catalogues (the build writes `lang/available.json` next to
// them from src/lang/, so this list is never hand-kept). Same-origin; the strict
// CSP allows it. Returns the available codes.
export async function loadCatalogs() {
  langs = await (await fetch("lang/available.json")).json();
  await Promise.all(langs.map(async (code) => {
    catalogs[code] = await (await fetch(`lang/${code}.json`)).json();
  }));
  return availableLangs();
}

export function availableLangs() {
  return langs.slice();
}

export function setLang(lang) {
  if (catalogs[lang]) currentLang = lang;
  else if (catalogs[DEFAULT_LANG]) currentLang = DEFAULT_LANG;
  else currentLang = langs[0] || DEFAULT_LANG;
  return currentLang;
}

export function getLang() {
  return currentLang;
}

function lookup(catalog, key) {
  let node = catalog;
  for (const part of key.split(".")) {
    if (node == null || typeof node !== "object" || !(part in node)) return undefined;
    node = node[part];
  }
  return typeof node === "string" ? node : undefined;
}

export function t(key, params) {
  let s = lookup(catalogs[currentLang] || {}, key);
  if (s === undefined) s = lookup(catalogs[DEFAULT_LANG] || {}, key);
  if (s === undefined) s = key;               // never throw in the UI
  if (params) {
    for (const k of Object.keys(params)) {
      s = s.replace(new RegExp("\\{" + k + "\\}", "g"), params[k]);
    }
  }
  return s;
}
