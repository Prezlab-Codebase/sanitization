// Sanitize admin page: the one admin (ADMINS in sanitize_admin.py) changes some of the server's settings here.
// Every value is checked and stored by the server; this page only shows them and sends changes.
"use strict";

const $ = (s) => document.querySelector(s);
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);
const SOURCE = { saved: ["saved", "Saved here"], server: ["", "Server's value"], default: ["", "Default"], unset: ["unset", "Not set"] };
const PROBLEM = new URLSearchParams(location.search).get("problem");
const PROBLEMS = {
  cancelled: "Sign-in was cancelled.",
  expired: "The sign-in took too long or was opened twice. Sign in again.",
  not_admin: "This page is for Sanitize's admin only. That account isn't the admin.",
  secret: "Microsoft refused the server's sign-in secret: it may have expired. Whoever runs the server can set a new ENTRA_CLIENT_SECRET.",
  exchange: "Microsoft didn't complete the sign-in. Try again.",
  unreachable: "The server couldn't reach Microsoft. Try again.",
  token: "Microsoft's answer couldn't be checked. Try again.",
};
let state = null;
const messages = {}; // setting name -> {kind, text}, shown under the setting until the next change

function when(iso) {
  // DD/MM/YYYY HH:MM, local time
  const d = new Date(iso);
  if (isNaN(d)) return esc(iso);
  const two = (n) => String(n).padStart(2, "0");
  return `${two(d.getDate())}/${two(d.getMonth() + 1)}/${d.getFullYear()} ${two(d.getHours())}:${two(d.getMinutes())}`;
}

async function load() {
  const r = await fetch("/admin/api/state", { cache: "no-store" }).catch(() => null);
  const j = r ? await r.json().catch(() => null) : null;
  if (!r || !j) return show(`<div class="card"><h1>Admin</h1><p class="sub">The server isn't answering. Reload the page to try again.</p></div>`);
  if (j.enabled === false) {
    return show(`<div class="card"><h1>Admin page not set up</h1><p class="sub">Whoever runs the server needs to set:</p>
      <ul>${j.missing.map((m) => `<li>${esc(m)}</li>`).join("")}</ul><p class="sub">See "Admin page" in the README.</p></div>`);
  }
  if (!j.signed_in) {
    if (PROBLEM) history.replaceState(null, "", "/admin");
    return show(`<div class="card"><h1>Sign in</h1><p class="sub">The server's settings, for Sanitize's admin only.</p>
      ${PROBLEM ? `<div class="msg error">${esc(PROBLEMS[PROBLEM] || "Sign-in didn't work. Try again.")}</div><p></p>` : ""}
      <a class="btn primary" href="/admin/login">Sign in with Microsoft</a></div>`);
  }
  if (PROBLEM) history.replaceState(null, "", "/admin");
  state = j;
  render();
}

function show(html) {
  $("#main").innerHTML = html;
  $("#who").hidden = !state;
}

function editor(s) {
  const id = `v-${s.name}`;
  if (s.kind === "choice") {
    return `<select id="${id}" aria-label="${esc(s.label)}">${s.choices.map((c) => `<option value="${esc(c.value)}" ${c.value === s.value ? "selected" : ""}>${esc(c.label)}</option>`).join("")}</select>`;
  }
  if (s.kind === "number") return `<input id="${id}" type="number" inputmode="numeric" value="${esc(s.value)}" aria-label="${esc(s.label)}">`;
  if (s.kind === "secret") return `<input id="${id}" type="password" autocomplete="off" spellcheck="false" placeholder="Paste a new value" aria-label="${esc(s.label)}">`;
  return `<input id="${id}" type="text" autocomplete="off" spellcheck="false" value="${esc(s.value)}" aria-label="${esc(s.label)}">`;
}

function row(s) {
  const [cls, text] = SOURCE[s.source];
  const now = s.current ? `<p class="now">Now: <b>${esc(s.current)}</b></p>` : "";
  const reset = s.source === "saved"
    ? `<button class="btn" type="button" data-act="reset" data-name="${s.name}">Use the server's value${s.server ? ` (${esc(s.server)})` : " (none)"}</button>` : "";
  const clear = s.kind === "secret" && !s.required && s.current
    ? `<button class="btn" type="button" data-act="clear" data-name="${s.name}">Clear</button>` : "";
  const m = messages[s.name];
  return `<div class="row"><div class="head"><label for="v-${s.name}">${esc(s.label)}</label><span class="chip ${cls}">${text}</span></div>
    <p class="help">${esc(s.help)}</p>${now}
    <div class="edit">${editor(s)}<button class="btn primary" type="button" data-act="save" data-name="${s.name}" ${s.kind === "secret" ? "disabled" : ""}>Save</button>${clear}${reset}</div>
    ${m ? `<div class="msg ${m.kind}">${esc(m.text)}</div>` : ""}</div>`;
}

function render() {
  const s = state;
  $("#email").textContent = s.email;
  const groups = s.groups.map((g) => `<section class="card"><h2>${esc(g.title)}</h2><p class="sub">${esc(g.intro)}</p>${g.settings.map(row).join("")}</section>`).join("");
  const hist = s.history.length
    ? `<table><thead><tr><th>When</th><th>Setting</th><th>Change</th><th>By</th></tr></thead><tbody>${s.history.map((h) => `<tr><td>${when(h.at)}</td><td>${esc(h.label)}</td><td>${h.action === "reset" ? "Back to the server's value" : "Saved"}</td><td>${esc(h.by)}</td></tr>`).join("")}</tbody></table>`
    : `<p class="sub">No changes yet.</p>`;
  show(`${s.problem ? `<div class="note">${esc(s.problem)}</div>` : ""}
    <div class="card"><h1>Settings</h1><p class="sub">Saved values are encrypted on the server and apply at once. Only you can open this page.</p></div>
    ${groups}
    <section class="card"><h2>History</h2><p class="sub">Which setting changed, when and by whom. Values are never recorded.</p>${hist}</section>
    <section class="card server-only"><h2>Set on the server only</h2><p class="sub">These stay with whoever runs the server.</p>
      <ul>${s.server_only.map((v) => `<li><code>${esc(v.name)}</code>: ${esc(v.why)}</li>`).join("")}</ul></section>`);
  document.querySelectorAll('.edit input[type="password"]').forEach((input) => {
    input.addEventListener("input", () => { input.parentElement.querySelector('[data-act="save"]').disabled = !input.value.trim(); });
  });
}

async function post(path, body) {
  const r = await fetch(path, { method: "POST", headers: { "Content-Type": "application/json", "X-CSRF-Token": state.csrf }, body: JSON.stringify(body) }).catch(() => null);
  const j = r ? await r.json().catch(() => ({})) : { message: "The server isn't answering. Try again." };
  if (r && r.status === 403) { state = null; return load(); }
  return { ok: !!(r && r.ok), j };
}

async function act(kind, name, button) {
  const input = document.getElementById(`v-${name}`);
  const value = kind === "clear" ? "" : input ? input.value : "";
  document.querySelectorAll("[data-act]").forEach((b) => { b.disabled = true; });
  button.textContent = kind === "reset" ? "Checking…" : "Saving…";
  const { ok, j } = await post(kind === "reset" ? "/admin/api/reset" : "/admin/api/save", { name, value });
  if (!state) return;
  if (ok) { state = j; messages[name] = { kind: "ok", text: kind === "reset" ? "Back to the server's value. Applied." : kind === "clear" ? "Cleared. Applied." : "Saved. Applied." }; }
  else messages[name] = { kind: "error", text: j.message || "That didn't work. Try again." };
  render();
}

document.addEventListener("click", (e) => {
  const b = e.target.closest("[data-act]");
  if (b && !b.disabled) act(b.dataset.act, b.dataset.name, b);
});
$("#signout").addEventListener("click", async () => {
  await post("/admin/api/signout", {});
  state = null;
  load();
});
load();
