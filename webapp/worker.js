// Runs sanitize_pptx.py in the browser with Pyodide, off the page's main thread so the page stays responsive.
// The deck and key are handled here, in this tab's memory: nothing is uploaded, stored or logged.
const PYODIDE = "https://cdn.jsdelivr.net/pyodide/v314.0.8/full/";
importScripts(PYODIDE + "pyodide.js");

const ready = (async () => {
  const py = await loadPyodide({ indexURL: PYODIDE });
  for (const f of ["sanitize_pptx.py", "sanitize_dummy.py", "slide_svg.py", "bridge.py"]) {
    const r = await fetch("py/" + f, { cache: "no-store" });
    if (!r.ok) throw new Error(`Could not load ${f}`);
    py.FS.writeFile("/home/pyodide/" + f, await r.text());
  }
  py.runPython("import sys; sys.path.insert(0, '/home/pyodide'); import bridge");
  return py.pyimport("bridge");
})();
ready.then(() => postMessage({ ready: true }), (e) => postMessage({ ready: false, message: String(e.message || e) }));

onmessage = async (e) => {
  const { id, fn, body } = e.data;
  try {
    const bridge = await ready;
    postMessage({ id, ...JSON.parse(bridge.call(fn, JSON.stringify(body))) });
  } catch (err) {
    postMessage({ id, ok: false, error: "failed", message: "Sanitize could not start in this browser: " + String(err.message || err) });
  }
};
