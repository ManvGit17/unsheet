// The page: choosing a file, progress, and showing the result.
// Everything that comes from a workbook is put on the page as text, never as HTML.

const LIMIT = 25 * 2 ** 20;
const SHOWN = 200_000; // characters of one file shown on the page; the download has everything
const ORDER = ["model.py", "excel_functions.py", "REPORT.md", "test_model.py", "inputs.json", "excel_answers.json"];
const KEYWORDS = new Set(
  ("False None True and as assert async await break class continue def del elif else except finally for from " +
    "global if import in is lambda nonlocal not or pass raise return try while with yield").split(" "),
);
const TOKENS =
  /(#[^\n]*)|([rbfuRBFU]{0,2}(?:"""[^]*?(?:"""|$)|'''[^]*?(?:'''|$)|"(?:[^"\\\n]|\\[^])*"?|'(?:[^'\\\n]|\\[^])*'?))|([A-Za-z_]\w*)|(\d[\w.]*)/g;

const $ = (id) => document.getElementById(id);
let worker = null;
let clock = 0;
let job = 0;
let result = null;
let open = "";

// Where Pyodide and Ruff come from. "?pyodide=" and "?ruff=" are for tests and must be on this site.
function base(name) {
  const asked = new URLSearchParams(location.search).get(name);
  if (asked) {
    const url = new URL(asked, location.href);
    if (url.origin === location.origin) return url.href;
  }
  return document.querySelector(`meta[name="${name}-base"]`).content;
}

// A worker loaded from a normal address follows only its own HTTP headers, which a static host does
// not let us set. One started from a blob: address inherits the policy in index.html, so the code
// that holds the workbook cannot connect anywhere else either.
function startWorker() {
  // import() and not a plain import: browsers check a worker's plain imports against worker-src.
  const code = `const ready = import(${JSON.stringify(new URL("worker.js", import.meta.url).href)});
    onmessage = ({ data }) => ready.then((it) => it.run(data), () => postMessage({ broken: true }));`;
  const address = URL.createObjectURL(new Blob([code], { type: "text/javascript" }));
  const fresh = new Worker(address, { type: "module" });
  const broken = () => {
    stopWorker();
    fail("The converter could not be started. Reload the page to try again.");
  };
  fresh.onmessage = ({ data }) => {
    if (data.broken) return broken();
    if (data.stage) $("stage").textContent = data.stage;
    else if (data.error) fail(data.error);
    else show(data);
  };
  fresh.onerror = (event) => {
    event.preventDefault();
    broken();
  };
  return fresh;
}

function stopWorker() {
  worker?.terminate();
  worker = null;
}

function busy(on, name = "") {
  clearInterval(clock);
  $("choose").hidden = on;
  $("working").hidden = !on;
  if (!on) return;
  $("notice").hidden = true;
  $("results").hidden = true;
  $("working-name").textContent = name;
  $("clock").textContent = "";
  $("cancel").focus();
  const start = Date.now();
  clock = setInterval(() => {
    $("clock").textContent = `${Math.round((Date.now() - start) / 1000)} s`;
  }, 1000);
}

function fail(message) {
  busy(false);
  $("notice").textContent = message;
  $("notice").hidden = false;
  $("file").focus();
}

async function convert(file) {
  if (!$("working").hidden) return;
  if (file.size > LIMIT) {
    fail(`${file.name} is ${(file.size / 2 ** 20).toFixed(1)} MB. The limit on this page is 25 MB.`);
    return;
  }
  busy(true, file.name);
  const mine = ++job;
  $("stage").textContent = "Reading the file";
  let bytes;
  try {
    bytes = await file.arrayBuffer();
  } catch {
    if (mine !== job) return;
    fail(`${file.name} could not be read. If it is a folder, open it and choose a workbook inside.`);
    return;
  }
  if (mine !== job) return; // cancelled meanwhile
  worker ??= startWorker();
  worker.postMessage({ bytes, name: file.name, pyodide: base("pyodide"), ruff: base("ruff") }, [bytes]);
}

function show(data) {
  busy(false);
  result = data;
  $("results-title").textContent = data.name;
  $("summary").replaceChildren(
    ...data.summary.map((line) => {
      const item = document.createElement("li");
      item.textContent = line;
      return item;
    }),
  );
  for (const cell of document.querySelectorAll("[data-count]")) {
    const count = data.counts[cell.dataset.count];
    cell.textContent = count.toLocaleString("en");
    cell.classList.toggle("wrong", cell.dataset.count === "mismatch" && count > 0);
  }
  const names = ORDER.filter((name) => name in data.files);
  $("tabs").replaceChildren(
    ...names.map((name) => {
      const tab = document.createElement("button");
      tab.type = "button";
      tab.id = `tab-${name}`;
      tab.textContent = name;
      tab.setAttribute("role", "tab");
      tab.setAttribute("aria-controls", "panel");
      tab.addEventListener("click", () => select(name));
      return tab;
    }),
  );
  $("unformatted").hidden = data.formatted;
  select(names[0]);
  $("results").hidden = false;
  $("results-title").focus();
}

function select(name) {
  open = name;
  for (const tab of $("tabs").children) {
    const chosen = tab.textContent === name;
    tab.setAttribute("aria-selected", String(chosen));
    tab.tabIndex = chosen ? 0 : -1;
  }
  const text = result.files[name];
  const shown = text.slice(0, SHOWN);
  $("cut").hidden = shown.length === text.length;
  $("cut").textContent = `Only the first ${SHOWN.toLocaleString("en")} characters are shown. Copy and download give the whole file.`;
  $("code").replaceChildren(name.endsWith(".py") ? coloured(shown) : shown);
  $("panel").setAttribute("aria-labelledby", `tab-${name}`);
  $("panel").scrollTo(0, 0);
  $("copied").textContent = "";
}

function coloured(source) {
  const page = document.createDocumentFragment();
  let end = 0;
  for (const found of source.matchAll(TOKENS)) {
    const [text, comment, string, word] = found;
    if (word && !KEYWORDS.has(word)) continue;
    const span = document.createElement("span");
    span.className = comment ? "c" : string ? "s" : word ? "k" : "n";
    span.textContent = text;
    page.append(source.slice(end, found.index), span);
    end = found.index + text.length;
  }
  page.append(source.slice(end));
  return page;
}

$("file").addEventListener("change", () => {
  const [file] = $("file").files;
  $("file").value = ""; // so that the same file can be chosen again
  if (file) convert(file);
});

$("sample").addEventListener("click", async () => {
  try {
    const answer = await fetch(new URL("sample.xlsx", import.meta.url));
    if (!answer.ok) throw new Error();
    await convert(new File([await answer.arrayBuffer()], "sample.xlsx"));
  } catch {
    fail("The sample could not be loaded. Check the connection and try again.");
  }
});

$("cancel").addEventListener("click", () => {
  job += 1;
  stopWorker();
  busy(false);
  $("file").focus();
});

// Accept a drop anywhere, so that a near miss does not make the browser open the file instead.
addEventListener("dragover", (event) => {
  event.preventDefault();
  $("drop").classList.add("over");
});
addEventListener("dragleave", (event) => {
  if (!event.relatedTarget) $("drop").classList.remove("over");
});
addEventListener("drop", (event) => {
  event.preventDefault();
  $("drop").classList.remove("over");
  const [file] = event.dataTransfer.files;
  if (file) convert(file);
});

$("tabs").addEventListener("keydown", (event) => {
  const tabs = [...$("tabs").children];
  const at = tabs.indexOf(document.activeElement);
  const to = { ArrowRight: at + 1, ArrowLeft: at - 1, Home: 0, End: tabs.length - 1 }[event.key];
  if (to === undefined) return;
  event.preventDefault();
  const tab = tabs[(to + tabs.length) % tabs.length];
  select(tab.textContent);
  tab.focus();
});

$("copy").addEventListener("click", async () => {
  try {
    await navigator.clipboard.writeText(result.files[open]);
    $("copied").textContent = `Copied ${open}`;
  } catch {
    getSelection().selectAllChildren($("code"));
    $("copied").textContent = "The browser did not allow copying. The text is selected: press Ctrl+C or Command+C.";
  }
});

$("download").addEventListener("click", () => {
  const link = document.createElement("a");
  link.href = URL.createObjectURL(new Blob([result.zip], { type: "application/zip" }));
  link.download = `${result.folder}.zip`;
  link.click();
  setTimeout(() => URL.revokeObjectURL(link.href), 60_000);
});
