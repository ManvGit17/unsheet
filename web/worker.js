// Runs unsheet in Pyodide, away from the page. Cancelling means ending this worker.
// Started by app.js through a blob: address, so the policy in index.html applies here too.

const PYTHON = `
import ast, io, json, zipfile
from unsheet.browser import convert_bytes
from unsheet.naming import snake
from unsheet.project import _seal


def same_code(before, after):
    return ast.dump(ast.parse(before)) == ast.dump(ast.parse(after))


def sealed(report, before, after):
    """REPORT.md with the stamp of the formatted model.py, so that a later run sees it was not edited."""
    return report.replace(_seal(before), _seal(after))


def pack(files, name):
    """The folder name and a .zip of the output files."""
    folder = snake(name.rsplit(".", 1)[0]) or "workbook"
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as archive:
        for file, text in json.loads(files).items():
            archive.writestr(f"{folder}/{file}", text)
    return folder, out.getvalue()
`;

let python = null;
let ruff = null;

const say = (stage) => postMessage({ stage });

async function loadPython(address) {
  const { loadPyodide } = await import(`${address}pyodide.mjs`);
  const [pyodide, source] = await Promise.all([
    loadPyodide({ indexURL: address }),
    fetch(new URL("unsheet.zip", import.meta.url)).then((answer) => {
      if (!answer.ok) throw new Error("unsheet.zip is missing");
      return answer.arrayBuffer();
    }),
  ]);
  pyodide.unpackArchive(source, "zip", { extractDir: "/unsheet" });
  pyodide.runPython("import sys; sys.path.insert(0, '/unsheet')");
  pyodide.runPython(PYTHON);
  return pyodide;
}

async function loadRuff(address) {
  const { default: start, Workspace, PositionEncoding } = await import(`${address}ruff_wasm.js`);
  await start({ module_or_path: `${address}ruff_wasm_bg.wasm` });
  return new Workspace({ "line-length": 100 }, PositionEncoding.Utf32);
}

// Formatting comes after the check, so the result is kept only if it is the same program.
async function format(py, files) {
  let formatter;
  try {
    formatter = await ruff;
  } catch {
    return false;
  }
  const same = py.globals.get("same_code");
  const sealed = py.globals.get("sealed");
  let all = true;
  for (const name of Object.keys(files).filter((n) => n.endsWith(".py"))) {
    try {
      const text = formatter.format(files[name]);
      if (!same(files[name], text)) throw new Error("the code changed");
      if (name === "model.py") files["REPORT.md"] = sealed(files["REPORT.md"], files[name], text);
      files[name] = text;
    } catch {
      all = false;
    }
  }
  same.destroy();
  sealed.destroy();
  return all;
}

export async function run(data) {
  const { bytes, name } = data;
  let py;
  try {
    if (!python) say("Loading Python. The first time takes longest.");
    ruff ??= loadRuff(data.ruff);
    ruff.catch(() => {}); // dealt with in format()
    python ??= loadPython(data.pyodide);
    py = await python;
  } catch (problem) {
    console.error(problem);
    python = ruff = null;
    postMessage({ error: "Python could not be loaded. Check the connection and try again." });
    return;
  }
  try {
    say("Converting and checking every formula cell");
    const convert = py.globals.get("convert_bytes");
    const done = JSON.parse(convert(py.toPy(new Uint8Array(bytes)), name));
    convert.destroy();
    if (done.error) {
      postMessage({ error: `${name} could not be converted: ${done.error}.` });
      return;
    }
    say("Formatting the code");
    done.formatted = await format(py, done.files);
    const pack = py.globals.get("pack");
    const packed = pack(JSON.stringify(done.files), name);
    const [folder, archive] = packed.toJs();
    packed.destroy();
    pack.destroy();
    postMessage({ ...done, name, folder, zip: archive });
  } catch (problem) {
    console.error(problem);
    const last = String(problem.message ?? problem).trim().split("\n").pop().slice(0, 300);
    postMessage({ error: `${name} could not be converted. This is a fault in unsheet, not in your file. (${last})` });
    python = null; // start clean: the interpreter may be out of memory
  }
}
