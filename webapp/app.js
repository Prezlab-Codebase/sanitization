// Sanitize, web version. All deck work happens in worker.js (sanitize_pptx.py in Pyodide), in this tab's memory.
// The only request that leaves the browser with deck information is the optional AI one, and it carries the
// shape of each text (role, length, kind), never its words: "Show exactly what is sent" displays it in full.
"use strict";

const CAPTIONS = {
  start: "Open a deck to mask it before it goes to Prezlab, or to restore it when it comes back. The deck never leaves this browser.",
  idle: "Choose how to mask the deck, or restore one that came back.",
  keywords: "Type your own terms, one per line. Preview highlights every match, and after you confirm, each one becomes [X].",
  all: "All text except slide titles becomes [X], and chart numbers become placeholders.",
  full: "All text, slide titles included, becomes [X], and chart numbers become placeholders.",
  dummy: "All text becomes realistic fictional text. The AI sees only the length and kind of each text, never the words.",
  files: "The masked deck goes to Prezlab. The restore key stays with you.",
  restore: "Pick the restore key. The real text returns, and a summary lists the slides to check for layout.",
};
const OFFLINE = "Runs in your browser · nothing uploaded";
const AI_NOTE = "AI sees text shapes only";
const ICON = {
  keywords: document.querySelector('[data-mode="keywords"] svg').outerHTML,
  all: document.querySelector('[data-mode="all"] svg').outerHTML,
  full: document.querySelector('[data-mode="full"] svg').outerHTML,
  dummy: document.querySelector('[data-mode="dummy"] svg').outerHTML,
  restore: document.querySelector('[data-mode="restore"] svg').outerHTML,
  check: '<svg viewBox="0 0 32 32" aria-hidden="true"><circle cx="16" cy="16" r="13" fill="none" stroke="#002528" stroke-width="2.5"/><path d="M10 16.5l4 4 8-9" fill="none" stroke="#002528" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"/></svg>',
  xlsx: '<svg viewBox="0 0 34 40" aria-hidden="true"><path d="M2 2h20l10 10v26H2z" fill="#f4f6f6" stroke="#62848c" stroke-width="1.6" stroke-linejoin="round"/><path d="M22 2v10h10" fill="none" stroke="#62848c" stroke-width="1.6" stroke-linejoin="round"/><text x="17" y="33" text-anchor="middle" font-size="8" font-weight="700" fill="#62848c" font-family="Segoe UI, sans-serif">XLSX</text></svg>',
  pptx: '<svg viewBox="0 0 34 40" aria-hidden="true"><path d="M2 2h20l10 10v26H2z" fill="#e3f6f9" stroke="#002528" stroke-width="1.6" stroke-linejoin="round"/><path d="M22 2v10h10" fill="none" stroke="#002528" stroke-width="1.6" stroke-linejoin="round"/><text x="17" y="33" text-anchor="middle" font-size="8" font-weight="700" fill="#002528" font-family="Segoe UI, sans-serif">PPTX</text></svg>',
};
const CHUNK = 120;      // texts per AI request
const PARALLEL = 3;     // AI requests at a time

const state = {
  engine: "loading",   // loading | ready | failed (Pyodide in the worker)
  engineError: "",
  ai: { ai: false, code: false }, // what the server offers
  deck: null,          // name of the open deck
  data: null,          // the deck as base64, held in this tab only; masking and restoring replace it
  marked: [],          // slides with highlights in the preview
  view: "start", keywords: "", keyFile: null, error: "",
  theme: "", code: "", // dummy content: the storyline asked for, the server's access code (memory only, never saved)
  sent: null,          // what the AI was or would be sent, for "Show exactly what is sent"
  confirm: null,       // {title, text, ok} over the card
  busy: "", busyNote: "",
  result: null, preview: null,
};

const $ = (s) => document.querySelector(s);
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);

// ---- the engine, in a worker --------------------------------------------------------------
const worker = new Worker("worker.js");
const pending = new Map();
let nextId = 1;
worker.onmessage = (e) => {
  const m = e.data;
  if ("ready" in m) {
    state.engine = m.ready ? "ready" : "failed";
    state.engineError = m.message || "";
    if (!state.busy) render();
    return;
  }
  const p = pending.get(m.id);
  if (!p) return;
  pending.delete(m.id);
  m.ok ? p.ok(m.result) : p.fail(m);
};
function api(fn, body) {
  return new Promise((ok, fail) => {
    const id = nextId++;
    pending.set(id, { ok, fail });
    worker.postMessage({ id, fn, body });
  });
}

// ---- the AI relay (optional) ----------------------------------------------------------------
fetch("api/status", { cache: "no-store" }).then((r) => (r.ok ? r.json() : null)).then((j) => {
  if (j) { state.ai = j; render(); }
}).catch(() => {}); // a static copy of the page has no AI: Dummy Content stays off

async function aiRequest(slides, brief) {
  const headers = { "Content-Type": "application/json" };
  if (state.code) headers["X-Access-Code"] = state.code;
  for (let attempt = 0; ; attempt++) {
    const r = await fetch("api/dummy", { method: "POST", headers, body: JSON.stringify({ slides, theme: state.theme, brief }) });
    const j = await r.json().catch(() => ({ message: "The AI service is not responding. Try again later." }));
    if (r.ok) return j;
    if (attempt || [400, 403, 413, 503].includes(r.status)) throw j; // one retry, only for errors that may pass
  }
}

function chunks(slides) {
  // groups of up to CHUNK texts, keeping each slide's texts together where they fit
  const out = [];
  let cur = [], n = 0;
  for (const g of slides) {
    for (let i = 0; i < g.items.length; i += CHUNK) {
      const part = { ...g, items: g.items.slice(i, i + CHUNK) };
      if (n + part.items.length > CHUNK && cur.length) { out.push(cur); cur = []; n = 0; }
      cur.push(part); n += part.items.length;
    }
  }
  if (cur.length) out.push(cur);
  return out;
}

// ---- files ----------------------------------------------------------------------------------
function readB64(file) {
  return new Promise((ok, fail) => { const fr = new FileReader(); fr.onload = () => ok(fr.result.split(",")[1]); fr.onerror = fail; fr.readAsDataURL(file); });
}
function bytesOf(b64) {
  const bin = atob(b64), bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return bytes;
}
function save(b64, name, type) {
  const url = URL.createObjectURL(new Blob([bytesOf(b64)], { type }));
  const a = Object.assign(document.createElement("a"), { href: url, download: name });
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}
const PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation";
const XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

// ---- slide pictures ------------------------------------------------------------------------
// slide_svg.py draws each slide as SVG in the worker, from the deck in this tab: no PowerPoint, nothing uploaded.
// Pictures in the slides become blob: URLs, released when that drawing is no longer needed.
const slides = { src: null, status: "none", list: [], more: 0, ratio: 16 / 9, error: "", shown: "", at: 0 };
const drawn = new Map(); // deck (base64) -> drawing: the open deck and its preview, so Cancel shows the slides at once

function keepDrawn() {
  for (const [src, d] of drawn) if (src !== state.data && src !== state.preview) { d.urls.forEach((u) => URL.revokeObjectURL(u)); drawn.delete(src); }
}

function syncSlides() {
  const src = state.deck ? state.preview || state.data : null;
  if (src === slides.src) return;
  slides.src = src;
  keepDrawn();
  const hit = src && drawn.get(src);
  if (!src || hit) { Object.assign(slides, hit || { list: [] }, { status: src ? "ready" : "none" }); return; }
  Object.assign(slides, { status: "loading", list: [], more: 0 });
  api("slides", { deck: src }).then((j) => {
    const urls = j.images.map((im) => URL.createObjectURL(new Blob([bytesOf(im.b64)], { type: im.mime })));
    const list = j.slides.map((sl) => ({ ...sl, svg: sl.svg.replace(/sanitize-img:(\d+)/g, (_, k) => urls[+k] || "") }));
    const d = { list, more: j.more, ratio: j.ratio, urls, at: Date.now() };
    drawn.set(src, d);
    keepDrawn(); // the deck may have changed while this was drawn
    if (slides.src === src) { Object.assign(slides, d, { status: "ready" }); renderSlides(); }
  }, (e) => {
    if (slides.src === src) { Object.assign(slides, { status: "failed", error: e.message || String(e) }); renderSlides(); }
  });
}

// Text that doesn't fit. A word wider than its box means the browser's font runs wider than the deck's (a font this
// computer doesn't have, or spacing it can't match): PowerPoint would not have split that word, so the box's text is
// shrunk until every word fits. Boxes set to "Shrink text on overflow" are also shrunk to fit their height, as in PowerPoint.
const MIN_FIT = 0.5;
function overflows(div) {
  const m = div.closest("foreignObject")?.getScreenCTM();
  if (!m || Math.abs(m.b) > 1e-6 || Math.abs(m.c) > 1e-6 || !m.a) return false; // rotated text: leave it as drawn
  const tol = 0.5 * m.a, box = div.getBoundingClientRect();
  if (!div.style.whiteSpace.includes("nowrap")) {
    const was = div.style.overflowWrap;
    div.style.overflowWrap = "normal"; // a word too wide now sticks out of its paragraph instead of breaking
    try {
      for (const p of div.children) {
        const edge = p.getBoundingClientRect(), range = document.createRange();
        range.selectNodeContents(p);
        for (const r of range.getClientRects()) if (r.width && (r.left < edge.left - tol || r.right > edge.right + tol)) return true;
      }
    } finally { div.style.overflowWrap = was; }
  }
  if (div.dataset.fit === "shrink" && div.firstElementChild) {
    const cs = getComputedStyle(div), room = box.height - (parseFloat(cs.paddingTop) + parseFloat(cs.paddingBottom)) * m.a;
    if (div.lastElementChild.getBoundingClientRect().bottom - div.firstElementChild.getBoundingClientRect().top > room + tol) return true;
  }
  return false;
}
function fitText(root) {
  for (const div of root.querySelectorAll("div.tx")) {
    let fit = 1;
    while (fit > MIN_FIT && overflows(div)) { fit = Math.round(fit * 100 - 4) / 100; div.style.setProperty("--fit", fit); }
    if (fit <= MIN_FIT && div.dataset.fit !== "shrink" && overflows(div)) div.style.removeProperty("--fit"); // too long in PowerPoint too
  }
}
const fitter = new IntersectionObserver((entries) => {
  for (const e of entries) if (e.isIntersecting) { fitter.unobserve(e.target); fitText(e.target); }
}, { rootMargin: "400px 0px" });

function slideLabel() {
  if (state.preview) return state.marked.length ? `Preview · highlights on ${state.marked.length} of ${slides.list.length || "the"} slides` : "Preview";
  if (state.view === "files") return state.result.mode === "dummy" ? "Dummy deck, as Prezlab will see it" : "Masked deck, as Prezlab will see it";
  if (state.view === "restored") return "Restored deck";
  return "";
}

function chipsFor(sl) {
  const out = [];
  if (state.preview && state.marked.includes(sl.n)) out.push('<span class="chip hl">Highlighted</span>');
  if (state.view === "restored" && state.result.check.some((c) => c.slide === sl.n)) out.push('<span class="chip check">Check layout</span>');
  if (sl.hidden) out.push('<span class="chip muted">Hidden</span>');
  return out.join("");
}

function renderSlides() {
  const box = $("#slides");
  box.hidden = !state.deck;
  if (!state.deck) return;
  const n = slides.list.length;
  const count = slides.status === "ready" ? `${n + slides.more} ${n + slides.more === 1 ? "slide" : "slides"}` : "";
  const label = slideLabel();
  const key = [slides.src && slides.at, slides.status, label, state.view, state.marked.join()].join("|");
  if (key === slides.shown) return; // unchanged: keep the drawn slides rather than inlining them again
  slides.shown = key;
  let grid;
  if (slides.status === "loading") {
    grid = `<div class="grid" aria-busy="true">${Array.from({ length: 6 }, () => `<div class="tile skeleton"><div class="pic" style="aspect-ratio:${slides.ratio}"></div><div class="cap">&nbsp;</div></div>`).join("")}</div>`;
  } else if (slides.status === "failed") {
    grid = `<div class="note info">The slides could not be drawn: ${esc(slides.error)}. Masking and restoring still work.</div>`;
  } else if (!n) {
    grid = `<div class="note info">This deck has no slides.</div>`;
  } else {
    grid = `<div class="grid">${slides.list.map((sl, i) => `<button class="tile${state.preview && state.marked.includes(sl.n) ? " marked" : ""}" type="button" data-act="view" data-i="${i}" aria-label="Slide ${sl.n}, show larger">
      <div class="pic" style="aspect-ratio:${slides.ratio}">${sl.svg}</div><div class="cap"><span>${sl.n}</span>${chipsFor(sl)}</div></button>`).join("")}</div>
      ${slides.more ? `<p class="hint">Showing the first ${n} slides of ${n + slides.more}.</p>` : ""}`;
  }
  box.innerHTML = `<div class="slides-head"><h2>Slides</h2><span class="count">${slides.status === "loading" ? "Drawing the slides" : count}</span>${label ? `<span class="label">${esc(label)}</span>` : ""}</div>
    ${grid}<p class="hint drawn">Drawn in this browser from the deck itself, so fonts and effects are close but not exact. Open the saved deck in PowerPoint for the final look.</p>`;
  fitter.disconnect();
  document.fonts.ready.then(() => box.querySelectorAll(".tile:not(.skeleton)").forEach((t) => fitter.observe(t)));
  if (viewer.open) showSlide(viewer.i);
}

// the larger view of one slide
const viewer = Object.assign($("#viewer"), { i: 0 });
function showSlide(i) {
  const n = slides.list.length;
  if (!n) return viewer.close();
  viewer.i = (i + n) % n;
  const sl = slides.list[viewer.i];
  $("#viewerTitle").innerHTML = `Slide ${sl.n} <span class="count">of ${n + slides.more}</span>${chipsFor(sl)}`;
  Object.assign($("#viewerPic").style, { aspectRatio: slides.ratio, width: `min(100%, calc((88vh - 130px) * ${slides.ratio}))` });
  $("#viewerPic").innerHTML = sl.svg;
  if (!viewer.open) viewer.showModal();
  document.fonts.ready.then(() => fitText($("#viewerPic")));
}
viewer.addEventListener("keydown", (e) => {
  if (e.key === "ArrowRight" || e.key === "ArrowDown") { e.preventDefault(); showSlide(viewer.i + 1); }
  else if (e.key === "ArrowLeft" || e.key === "ArrowUp") { e.preventDefault(); showSlide(viewer.i - 1); }
});
viewer.addEventListener("click", (e) => { if (e.target === viewer) viewer.close(); }); // a click on the backdrop
viewer.addEventListener("close", () => { $("#viewerPic").innerHTML = ""; $("#viewerTitle").innerHTML = ""; });

// ---- rendering ------------------------------------------------------------------------------
function footer(buttons, note = OFFLINE) {
  return `<footer><span class="offline">${esc(note)}</span>${buttons}</footer>`;
}
function messagesHtml(list) {
  return (list || []).map((m) => `<div class="note ${m.level === "note" ? "info" : ""}">${esc(m.text)}</div>`).join("");
}
const errorHtml = () => (state.error ? `<div class="error">${esc(state.error)}</div>` : "");

function dummyOff() {
  return state.ai.ai ? "" : "The AI option is not set up on this server.";
}

function renderCard() {
  const card = $("#card");
  let html = "";
  if (state.busy) {
    html = `<div class="body busy"><div class="spinner">${Array.from({ length: 8 }, (_, i) => `<i style="transform:rotate(${i * 45}deg);animation-delay:${(i - 8) / 8}s"></i>`).join("")}</div>
      <div>${esc(state.busy)}${state.busyNote ? `<small>${esc(state.busyNote)}</small>` : ""}</div></div>${footer("", state.view === "dummy" ? AI_NOTE : OFFLINE)}`;
  } else if (state.view === "start") {
    const loading = state.engine === "loading" ? `<div class="note info">Getting Sanitize ready in this browser. The first visit downloads about 10 MB.</div>` : "";
    const failed = state.engine === "failed" ? `<div class="error">Sanitize could not start in this browser: ${esc(state.engineError)}. Try an up-to-date Edge, Chrome or Firefox.</div>` : "";
    html = `<div class="body"><h2>Open a deck</h2><p class="sub">Pick the .pptx to mask before sending it to Prezlab, or the deck that came back to restore it. It is read in this browser and never uploaded.</p>
      ${loading}${failed}${errorHtml()}</div>
      ${footer(`<button class="btn primary" data-act="open">Open deck</button>`)}`;
  } else if (state.view === "idle") {
    const off = dummyOff();
    html = `<div class="body"><h2>What next?</h2><p class="sub">${esc(state.deck)} is open.</p><div class="choices">
      <button class="choice" data-mode="keywords">${ICON.keywords}<span><b>Mask Keywords</b><small>Only your own terms become [X].</small></span></button>
      <button class="choice" data-mode="all">${ICON.all}<span><b>Mask All</b><small>All text except slide titles becomes [X].</small></span></button>
      <button class="choice" data-mode="full">${ICON.full}<span><b>Full Masking</b><small>All text, slide titles included, becomes [X].</small></span></button>
      <button class="choice" data-mode="dummy" ${off ? "disabled" : ""}>${ICON.dummy}<span><b>Dummy Content<span class="tag">AI</span></b><small>${esc(off || "All text becomes realistic fictional text. The AI never sees your words.")}</small></span></button>
      <button class="choice" data-mode="restore">${ICON.restore}<span><b>Restore</b><small>Put the original text back with the restore key.</small></span></button>
      </div>${errorHtml()}</div>${footer("")}`;
  } else if (state.view === "keywords") {
    html = `<div class="body"><h2>Mask Keywords</h2><p class="sub">Enter one term per line. Preview shows every match before anything is masked.</p>
      <textarea id="kw" aria-label="Terms to mask, one per line" placeholder="Project Falcon&#10;Client name">${esc(state.keywords)}</textarea>
      <p class="hint">Terms also match inside longer words. Add each Arabic spelling on its own line. Write "term | Label" to name a term in the key.</p>
      ${errorHtml()}</div>
      ${footer(`<button class="btn" data-act="cancel">Cancel</button><button class="btn primary" data-act="preview" ${state.keywords.trim() ? "" : "disabled"}>Preview</button>`)}`;
  } else if (state.view === "all" || state.view === "full") {
    const full = state.view === "full";
    html = `<div class="body"><h2>${full ? "Full Masking" : "Mask All"}</h2><p class="sub">${esc(CAPTIONS[state.view])}</p>
      ${errorHtml()}</div>
      ${footer(`<button class="btn" data-act="cancel">Cancel</button><button class="btn primary" data-act="preview">Preview</button>`)}`;
  } else if (state.view === "dummy") {
    html = `<div class="body"><h2>Dummy Content</h2><p class="sub">Every text, slide titles included, becomes realistic fictional text of about the same length, so designers see a believable deck. The restore key puts the real text back.</p>
      <div class="sees"><b>What the AI sees</b>, for each text: where it sits (title, bullet, table cell, chart label, notes), its length in characters and words, its kind (text, number, date, percentage, email) and its letter case and script.
      <ul><li>It never sees a word of your deck, nor the deck itself.</li><li>Numbers and dates are sent as patterns only: 9 for a digit, A for a letter (Q3 2024 becomes A9 9999).</li></ul></div>
      <label class="field" for="theme">Storyline <span class="hint">(optional)</span></label>
      <input class="text" id="theme" maxlength="300" placeholder="For example: a regional logistics company planning its expansion" value="${esc(state.theme)}">
      <p class="hint">Sent to the AI as written, so describe a fictional setting: never the real client or project.</p>
      ${state.ai.code ? `<label class="field" for="code">Access code</label><input class="text" id="code" type="password" autocomplete="off" value="${esc(state.code)}">` : ""}
      <details id="sentBox" ${state.sent ? "open" : ""}><summary>Show exactly what is sent</summary>${state.sent ? `<pre class="sent">${esc(JSON.stringify(state.sent, null, 1))}</pre>` : `<p class="hint">Opening this prepares the request on this computer and shows it, without sending anything.</p>`}</details>
      ${errorHtml()}</div>
      ${footer(`<button class="btn" data-act="cancel">Cancel</button><button class="btn primary" data-act="generate" ${state.ai.code && !state.code ? "disabled" : ""}>Create dummy deck</button>`, AI_NOTE)}`;
  } else if (state.view === "files") {
    const r = state.result, dummy = r.mode === "dummy";
    html = `<div class="body"><h2>Two files</h2><p class="sub">The ${dummy ? "dummy" : "masked"} deck goes to Prezlab. The restore key stays with you.</p>
      <p class="sub">${esc(r.summary)}</p>
      <h3>Kept by you</h3>
      <div class="file">${ICON.xlsx}<div class="meta"><b title="${esc(r.key_name)}">${esc(r.key_name)}</b><small>Restore key</small></div><button class="btn" data-act="save-key">Save</button></div>
      <p class="file-caption">Never send it: it holds every original value. Browsers save to Downloads, so move it somewhere safe.</p>
      <h3>Sent to Prezlab</h3>
      <div class="file">${ICON.pptx}<div class="meta"><b title="${esc(r.deck_name)}">${esc(r.deck_name)}</b><small>${dummy ? "Deck with dummy content" : "Masked deck"}</small></div><button class="btn" data-act="save-deck">Save</button></div>
      <p class="file-caption">For formatting. Rename it if the file name identifies the client.</p>
      ${messagesHtml(r.messages)}${(r.notes || []).length ? `<div class="note info">Check by hand: ${esc(r.notes.map((n) => `${n.location}: ${n.note}`).join("\n"))}</div>` : ""}
      </div>${footer(`<button class="btn primary" data-act="done">Done</button>`)}`;
  } else if (state.view === "restore") {
    html = `<div class="body"><h2>Restore</h2><p class="sub">Open the deck that came back, then pick the restore key you saved when masking.</p>
      <label class="field" for="keyName">Restore key</label>
      <div class="row"><input id="keyName" readonly placeholder="No file selected" value="${esc(state.keyFile ? state.keyFile.name : "")}"><button class="btn" data-act="browse-key">Browse</button></div>
      <p class="hint">The key is read in this browser and never uploaded. A key made for a different deck is refused.</p>
      ${errorHtml()}</div>
      ${footer(`<button class="btn" data-act="cancel">Cancel</button><button class="btn primary" data-act="restore" ${state.keyFile ? "" : "disabled"}>Restore</button>`)}`;
  } else if (state.view === "restored") {
    const r = state.result;
    const list = r.check.length
      ? `<p class="sub">Real text is often longer than what was on the slides. Check the layout on these slides:</p><ul class="check-list">${r.check.map((c) => `<li><button type="button" dir="auto" data-act="view-n" data-n="${c.slide}" title="Show slide ${c.slide}">Slide ${c.slide}${c.title ? " · " + esc(c.title) : ""}</button></li>`).join("")}</ul>`
      : `<p class="sub">No slide needs a layout check.</p>`;
    const title = r.restored === r.to_restore ? "Original text restored" : r.restored ? "Some text was not restored" : "Nothing was restored";
    html = `<div class="body"><div class="done-title">${r.restored ? ICON.check : ""}<h2>${title}</h2></div>${r.restored ? list : ""}${messagesHtml(r.messages)}</div>
      ${footer(`<button class="btn" data-act="done">Done</button><button class="btn primary" data-act="save-restored">Save deck</button>`)}`;
  }
  if (state.confirm && !state.busy) {
    const c = state.confirm;
    const where = state.marked.length ? `Highlighted on ${state.marked.length === 1 ? "slide" : "slides"} ${state.marked.join(", ")}. ` : "";
    const check = c.ok && state.preview ? `<p class="hint">${where}<button class="link" data-act="save-preview">Save a highlighted copy</button> to check it in PowerPoint first.</p>` : "";
    html += `<div class="confirm" role="dialog" aria-modal="true" aria-labelledby="confirmTitle"><div class="body"><h2 id="confirmTitle">${esc(c.title)}</h2><p class="sub">${esc(c.text)}</p>${check}</div>
      ${footer(c.ok ? `<button class="btn" data-act="confirm-cancel">Cancel</button><button class="btn primary" data-act="mask">Mask</button>` : `<button class="btn primary" data-act="confirm-cancel">OK</button>`, "")}</div>`;
  }
  card.innerHTML = html;

  const kw = $("#kw");
  if (kw) kw.addEventListener("input", () => { state.keywords = kw.value; card.querySelector('[data-act="preview"]').disabled = !kw.value.trim(); });
  const theme = $("#theme");
  if (theme) theme.addEventListener("input", () => { state.theme = theme.value; });
  const code = $("#code");
  if (code) code.addEventListener("input", () => { state.code = code.value; card.querySelector('[data-act="generate"]').disabled = !code.value; });
  const sent = $("#sentBox");
  if (sent) sent.addEventListener("toggle", () => { if (sent.open && !state.sent) showSent(); });
  const focus = card.querySelector(".confirm .btn.primary") || (kw && !state.confirm ? kw : null);
  if (focus) focus.focus();
}

function render() {
  const view = state.view === "restored" ? "restore" : state.view;
  $("#caption").textContent = CAPTIONS[view] || CAPTIONS.start;
  $("#deckLabel").innerHTML = state.deck ? `<strong title="${esc(state.deck)}">${esc(state.deck)}</strong>` : "No deck open";
  $("#openBtn").textContent = state.deck ? "Open another deck" : "Open deck";
  $("#openBtn").disabled = !!state.busy;
  document.querySelectorAll(".ribbon .tool").forEach((t) => {
    t.disabled = !state.deck || !!state.busy || (t.dataset.mode === "dummy" && !!dummyOff());
    t.title = t.dataset.mode === "dummy" ? dummyOff() : "";
    t.setAttribute("aria-pressed", String(t.dataset.mode === view));
  });
  $("#where").textContent = state.view === "dummy" ? AI_NOTE : OFFLINE;
  document.body.classList.toggle("has-deck", !!state.deck);
  renderCard();
  syncSlides();
  renderSlides();
}

// ---- actions --------------------------------------------------------------------------------
function go(view) {
  Object.assign(state, { view, error: "", confirm: null, marked: [], preview: null, sent: null });
  render();
}

async function run(text, fn, note = "") {
  state.busy = text; state.busyNote = note || (state.engine === "loading" ? "Getting Sanitize ready in this browser first." : "");
  state.error = ""; render();
  try { await fn(); }
  catch (e) { state.error = e.message || String(e); state.confirm = null; }
  finally { state.busy = ""; state.busyNote = ""; render(); }
}

async function openDeck(file) {
  await run("Opening the deck", async () => {
    const data = await readB64(file);
    const j = await api("open", { name: file.name, deck: data });
    Object.assign(state, { deck: j.name, data, view: "idle", keyFile: null, result: null, preview: null, marked: [], sent: null });
  });
  if (state.error && !state.deck) state.view = "start";
  render();
}

const CONFIRM = {
  all: { title: "Mask all text?", text: "The highlighted text becomes [X]. Slide titles stay readable, and chart numbers become placeholders.", ok: true },
  full: { title: "Mask all text, titles included?", text: "The highlighted text becomes [X], slide titles too, and chart numbers become placeholders. Send the slide order with the deck if designers need it.", ok: true },
};

async function preview() {
  const mode = state.view;
  await run(mode === "keywords" ? "Highlighting matches" : "Highlighting all text", async () => {
    const j = await api("preview", { mode, keywords: state.keywords, deck: state.data });
    Object.assign(state, { marked: j.marked, preview: j.deck });
    state.confirm = CONFIRM[mode] || (j.count
      ? { title: `Mask ${j.count} ${j.count === 1 ? "match" : "matches"}?`, text: "The highlighted text becomes [X]. A restore key is saved so you can put it back.", ok: true }
      : { title: "No matches", text: "None of these terms appear in the deck. Check the spelling: each Arabic spelling needs its own line.", ok: false });
  });
}

function finish(j, mode) {
  Object.assign(state, { deck: j.deck_name, data: j.deck, marked: [], result: { ...j, mode }, preview: null, sent: null, view: "files" });
}

async function mask() {
  const mode = state.view;
  state.confirm = null;
  await run("Masking", async () => finish(await api("mask", { mode, keywords: state.keywords, deck: state.data, name: state.deck }), mode));
}

async function showSent() {
  // builds the AI request here and shows it; nothing is sent
  try { state.sent = await api("plan", { deck: state.data }); }
  catch (e) { state.error = e.message || String(e); }
  render();
}

async function generate() {
  await run("Describing each text", async () => {
    const request = await api("plan", { deck: state.data });
    state.sent = request;
    if (!request.count) throw new Error("This deck has no text to replace.");
    const parts = chunks(request.slides), replies = {};
    let done = 0;
    const progress = () => { state.busy = "Writing dummy content"; state.busyNote = `${done} of ${request.count} texts`; render(); };
    const take = (j) => { Object.assign(replies, j.items || {}); done = Object.keys(replies).length; progress(); return j; };
    progress();
    const first = take(await aiRequest(parts[0], ""));  // the first part sets the storyline the others follow
    const brief = first.brief || "";
    const rest = parts.slice(1);
    await Promise.all(Array.from({ length: Math.min(PARALLEL, rest.length) }, async () => {
      while (rest.length) take(await aiRequest(rest.shift(), brief));
    }));
    state.busy = "Putting it in the deck"; state.busyNote = ""; render();
    finish(await api("mask_dummy", { deck: state.data, name: state.deck, replies }), "dummy");
  });
}

async function restore() {
  await run("Restoring your slides", async () => {
    const j = await api("restore", { key: await readB64(state.keyFile), deck: state.data, name: state.deck });
    Object.assign(state, { deck: j.name, data: j.deck, result: j, view: "restored", keyFile: null });
  });
}

function cancelConfirm() {
  // Mask All and Full Masking have nothing to edit, so cancelling leaves them; Mask Keywords keeps the terms for another try
  if (state.view === "all" || state.view === "full") return go("idle");
  Object.assign(state, { confirm: null, marked: [], preview: null });
  render();
}

document.addEventListener("click", (e) => {
  const el = e.target.closest("[data-act], [data-mode]");
  if (!el || el.disabled) return;
  if (el.dataset.mode) { go(el.dataset.mode); if (el.dataset.mode === "all" || el.dataset.mode === "full") preview(); return; }
  const act = el.dataset.act, r = state.result;
  if (act === "open") $("#deckInput").click();
  else if (act === "cancel" || act === "done") go(state.deck ? "idle" : "start");
  else if (act === "preview") preview();
  else if (act === "confirm-cancel") cancelConfirm();
  else if (act === "mask") mask();
  else if (act === "generate") generate();
  else if (act === "browse-key") $("#keyInput").click();
  else if (act === "restore") restore();
  else if (act === "save-key") save(r.key, r.key_name, XLSX);
  else if (act === "save-deck") save(r.deck, r.deck_name, PPTX);
  else if (act === "save-restored") save(r.deck, r.name, PPTX);
  else if (act === "view") showSlide(+el.dataset.i);
  else if (act === "view-n") { const i = slides.list.findIndex((sl) => sl.n === +el.dataset.n); if (i >= 0) showSlide(i); }
  else if (act === "viewer-prev") showSlide(viewer.i - 1);
  else if (act === "viewer-next") showSlide(viewer.i + 1);
  else if (act === "viewer-close") viewer.close();
  else if (act === "save-preview") save(state.preview, state.deck.replace(/\.pptx$/i, "") + "_preview.pptx", PPTX);
});
$("#openBtn").addEventListener("click", () => $("#deckInput").click());
$("#deckInput").addEventListener("change", (e) => { const f = e.target.files[0]; e.target.value = ""; if (f) openDeck(f); });
$("#keyInput").addEventListener("change", (e) => { const f = e.target.files[0]; e.target.value = ""; if (f) { state.keyFile = f; state.error = ""; render(); } });
document.addEventListener("keydown", (e) => { if (e.key === "Escape" && state.confirm && !state.busy && !viewer.open) cancelConfirm(); });
window.addEventListener("beforeunload", (e) => { if (state.result && state.view === "files") e.preventDefault(); }); // the key exists only in this tab until saved
render();
