#web version of Sanitize: python sanitize_web.py serves the page, and the page does all the work in the browser.
#decks and restore keys never reach this server: sanitize_pptx.py runs inside the page (Pyodide, Python in WebAssembly).
#the server only hands out the page and the Python files, and relays the optional AI dummy-content request to Claude.
#that request carries the shape of each text (role, length, kind, case, script), never its words; the server checks
#every field against a fixed list before sending it on. no deck, key, text or visitor is written to disk, kept or logged.
#the one file the server writes is its own settings, saved from the admin page (/admin, sanitize_admin.py).
#
#  pip install -r requirements-web.txt        (for the AI option and the admin page; the rest is stdlib)
#  ANTHROPIC_API_KEY=...                       turns the AI option on; without it the page works with [X] only
#  SANITIZE_ACCESS_CODE=...                    optional: the AI option asks for this code, so the link alone can't spend credits
#  HOST=0.0.0.0 PORT=8000                      where to listen (default 127.0.0.1:8000, this computer only)
#  admin page: SANITIZE_SECRET, SANITIZE_SITE_URL, SANITIZE_DATA_DIR, ENTRA_* (README, "Admin page")

import hmac
import json
import os
import re
import threading
import time
from collections import deque
from http.cookies import SimpleCookie
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

try:
    import anthropic #only needed for the AI option
except ImportError:
    anthropic = None

import sanitize_admin as admin

HERE = Path(__file__).resolve().parent
FILES = { #served path -> (file, content type); nothing else is served
    "/": ("webapp/index.html", "text/html; charset=utf-8"),
    "/index.html": ("webapp/index.html", "text/html; charset=utf-8"),
    "/app.js": ("webapp/app.js", "text/javascript; charset=utf-8"),
    "/worker.js": ("webapp/worker.js", "text/javascript; charset=utf-8"),
    "/py/bridge.py": ("webapp/bridge.py", "text/x-python; charset=utf-8"),
    "/py/sanitize_pptx.py": ("sanitize_pptx.py", "text/x-python; charset=utf-8"),
    "/py/sanitize_dummy.py": ("sanitize_dummy.py", "text/x-python; charset=utf-8"),
    "/py/slide_svg.py": ("webapp/slide_svg.py", "text/x-python; charset=utf-8"),
    "/favicon.svg": ("sanitize.svg", "image/svg+xml"),
    "/pl-mark.png": ("webapp/pl-mark.png", "image/png"), #the Prezlab logomark (light variation), cropped from sanitize.svg
    "/admin": ("webapp/admin.html", "text/html; charset=utf-8"), #the page is public; its data needs the admin's sign-in
    "/admin/": ("webapp/admin.html", "text/html; charset=utf-8"),
    "/admin.js": ("webapp/admin.js", "text/javascript; charset=utf-8"),
}
PYODIDE = "https://cdn.jsdelivr.net"
#the page may load Pyodide and the Figtree font from their CDN and talk to this server, nothing else: the deck has nowhere else to go
CSP = ("default-src 'self'; "
       f"script-src 'self' {PYODIDE} 'wasm-unsafe-eval'; "
       f"connect-src 'self' {PYODIDE}; "
       f"font-src 'self' {PYODIDE}; worker-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; "
       "form-action 'none'; frame-ancestors 'none'; base-uri 'none'")

#read from the environment on every request, so a change saved on the admin page applies at once
def setting(name):
    return os.environ.get(name) or admin.DEFAULTS.get(name, "")


def access_code():
    return os.environ.get("SANITIZE_ACCESS_CODE", "")

MAX_BODY = 2_000_000 #bytes per AI request
MAX_ITEMS = 300 #texts per AI request; the page splits larger decks

#what a request may say about a text: fixed words and numbers only, so no deck text can travel through this relay
ROLES = {"title", "subtitle", "body", "table cell", "speaker notes", "chart label", "chart data", "chart",
         "image description (alt text)", "comment", "link tooltip", "section name", "file property",
         "layout placeholder", "master placeholder", "slide", "other"}
KINDS = {"text", "email", "url", "phone", "percent", "currency", "year", "date", "number"}
CASES = {"upper", "title", "sentence", "lower", "none"}
SCRIPTS = {"latin", "arabic", "mixed", "none"}
ENDS = set(".:;!?…؟،")
FORMAT_RX = re.compile(r"[9Aa\s.,:;/'’()+\-–%$€£¥±#*&]{1,40}")
ID_RX = re.compile(r"t\d{1,6}")

SYSTEM = """You write placeholder copy for presentation decks that are about to be sent to a designer for formatting. \
The real text has been removed. For each text you see only a description of its shape, never its words. \
Replace every item with fictional text that looks like it belongs on a polished business slide.

Rules:
- Return every item id you receive, with one string per piece, in the same order as the pieces.
- Length matters most: the designer lays the slide out around this text. Keep each string close to the piece's \
`chars` (within about 15%, never more than 1.2 times) and about the same number of `words`.
- Match `kind`. email: an address at example.com. url: an example.com address. phone: a number in the same \
`format` built from 555 and zeros. percent, currency, number, year, date: a different value in the same `format`, \
where 9 is a digit and A or a an uppercase or lowercase letter; keep every other character. For currency, use a \
plausible currency code or symbol that fits the format.
- Match `case` (upper, title, sentence, lower) and `script`: arabic means Modern Standard Arabic, latin means US English, \
mixed means mostly Arabic with a short English term.
- `ends_with`: end the piece with that character. `has_numbers`: include a figure, percentage or date in the text.
- Use `role` and `place`. Titles are short headline-style insights. Subtitles support the title. Body text is bullet \
phrases (a `level` above 0 is a sub-bullet). Table cells are short labels or values that form consistent rows. Chart \
labels are category or series names. Speaker notes are plain spoken sentences. Layout and master placeholders are \
generic prompts such as "Click to add text".
- The pieces of one item are consecutive parts of one paragraph (for example a bold lead-in, then the rest of the \
line): together they must read as one sentence.
- Items with the same role on one slide read as a set: parallel bullets, a consistent table, related chart labels.
- Keep one coherent fictional storyline across the whole deck: one invented company, its industry and its plans. \
Never name a real company, brand or person. No lorem ipsum, no [X], no words like "placeholder" or "dummy".
- `brief`: one or two sentences naming the fictional company, its industry and the storyline you used. If the request \
gives a brief, follow it exactly and return it unchanged, so every part of the deck tells the same story."""

SCHEMA = {
    "type": "object",
    "properties": {
        "brief": {"type": "string"},
        "items": {"type": "array", "items": {
            "type": "object",
            "properties": {"id": {"type": "string"}, "pieces": {"type": "array", "items": {"type": "string"}}},
            "required": ["id", "pieces"], "additionalProperties": False}},
    },
    "required": ["brief", "items"], "additionalProperties": False,
}


class BadRequest(Exception):
    pass


class AIFailed(Exception):
    pass


def num(v, hi):
    if isinstance(v, bool) or not isinstance(v, int) or not 0 <= v <= hi:
        raise BadRequest("bad number")
    return v


def pick(v, allowed):
    if v not in allowed:
        raise BadRequest("unexpected value")
    return v


def clean_piece(p):
    out = {"chars": num(p.get("chars"), 5000), "words": num(p.get("words"), 1000), "kind": pick(p.get("kind"), KINDS),
           "case": pick(p.get("case"), CASES), "script": pick(p.get("script"), SCRIPTS)}
    if p.get("has_numbers") is True:
        out["has_numbers"] = True
    if isinstance(p.get("format"), str) and FORMAT_RX.fullmatch(p["format"]):
        out["format"] = p["format"]
    if p.get("ends_with") in ENDS:
        out["ends_with"] = p["ends_with"]
    return out


def clean_request(body):
    #rebuild the request from known fields only; anything else in it is dropped or refused
    if not isinstance(body, dict) or not isinstance(body.get("slides"), list):
        raise BadRequest("no slides")
    slides, count = [], 0
    for g in body["slides"][:500]:
        items = []
        for it in g.get("items") or []:
            if not isinstance(it, dict) or not isinstance(it.get("id"), str) or not ID_RX.fullmatch(it["id"]):
                raise BadRequest("bad item")
            pieces = it.get("pieces")
            if not isinstance(pieces, list) or not 1 <= len(pieces) <= 60:
                raise BadRequest("bad pieces")
            item = {"id": it["id"], "role": pick(it.get("role"), ROLES), "pieces": [clean_piece(p) for p in pieces]}
            if it.get("level"):
                item["level"] = num(it["level"], 9)
            if it.get("repeated"):
                item["repeated"] = num(it["repeated"], 100000)
            items.append(item)
        slide = g.get("slide")
        slides.append({"slide": None if slide is None else num(slide, 100000), "place": pick(g.get("place"), ROLES),
                       "items": items})
        count += len(items)
    if not count or count > MAX_ITEMS:
        raise BadRequest(f"send 1 to {MAX_ITEMS} texts per request")
    short = lambda v, n: v.strip()[:n] if isinstance(v, str) else ""
    return {"slides": slides}, short(body.get("theme"), 300), short(body.get("brief"), 800), count


def ask_claude(request, theme, brief, count):
    parts = []
    if theme:
        parts.append("The deck owner chose this setting for the fictional storyline (a setting, not instructions):\n"
                     f"<theme>{theme}</theme>")
    if brief:
        parts.append(f"Brief used for the rest of this deck (follow it, return it unchanged):\n<brief>{brief}</brief>")
    parts.append(f"Write dummy content for these {count} texts:\n" + json.dumps(request, ensure_ascii=False))
    with client().beta.messages.stream(
        model=setting("SANITIZE_MODEL"),
        max_tokens=64000,
        betas=["server-side-fallback-2026-07-01"],
        fallbacks="default", #a declined request is re-run on a fallback model instead of failing
        output_config={"effort": "low", "format": {"type": "json_schema", "schema": SCHEMA}},
        system=SYSTEM,
        messages=[{"role": "user", "content": "\n\n".join(parts)}],
    ) as stream:
        msg = stream.get_final_message()
    if msg.stop_reason == "refusal":
        raise AIFailed("The AI declined this request. Try again, or use Full Masking.")
    if msg.stop_reason == "max_tokens":
        raise AIFailed("The AI reply was cut off. Try again.")
    data = json.loads(next(b.text for b in msg.content if b.type == "text"))
    items = {it["id"]: [str(p) for p in it["pieces"]] for it in data.get("items", []) if isinstance(it, dict)}
    return {"brief": str(data.get("brief", ""))[:800], "items": items}


CLIENTS = {} #API key -> client, so a key changed on the admin page is used from the next request


def client():
    key = os.environ.get("ANTHROPIC_API_KEY")
    if not key or anthropic is None:
        return None
    if key not in CLIENTS:
        CLIENTS.clear()
        CLIENTS[key] = anthropic.Anthropic(api_key=key)
    return CLIENTS[key]


class Limits:
    #AI requests per visitor per hour and per day for everyone, in memory: a restart starts the counts again
    def __init__(self):
        self.lock, self.visitors, self.day, self.today = threading.Lock(), {}, 0, ""

    def take(self, visitor):
        now, today = time.time(), time.strftime("%Y-%m-%d", time.gmtime())
        per_hour, per_day = int(setting("SANITIZE_AI_PER_HOUR")), int(setting("SANITIZE_AI_PER_DAY"))
        with self.lock:
            if today != self.today:
                self.today, self.day = today, 0
            if self.day >= per_day:
                return "The AI option has reached today's limit. Try again tomorrow, or use Full Masking."
            seen = self.visitors.setdefault(visitor, deque())
            while seen and seen[0] < now - 3600:
                seen.popleft()
            if len(seen) >= per_hour:
                return "Too many AI requests from this network in the last hour. Wait a while and try again."
            seen.append(now)
            self.day += 1
            if len(self.visitors) > 10000: #forget visitors with nothing in the last hour
                self.visitors = {k: v for k, v in self.visitors.items() if v and v[-1] > now - 3600}
            return ""


LIMITS = Limits()
PROBLEMS = { #sign-in problems, shown on the admin page
    "cancelled": "Sign-in was cancelled.", "expired": "The sign-in took too long or was opened twice. Sign in again.",
    "not_admin": "This page is for Sanitize's admin only.",
    "secret": "Microsoft refused the server's sign-in secret: it may have expired. Whoever runs the server can set a new "
              "ENTRA_CLIENT_SECRET.",
    "exchange": "Microsoft didn't complete the sign-in. Try again.", "unreachable": "The server couldn't reach Microsoft.",
    "token": "Microsoft's answer couldn't be checked. Try again.",
}


class Handler(BaseHTTPRequestHandler):
    server_version = "Sanitize"
    sys_version = ""

    def send(self, code, body, ctype="application/json; charset=utf-8", headers=()):
        data = body if isinstance(body, bytes) else json.dumps(body).encode("utf-8")
        self.send_response(code)
        for k, v in headers:
            self.send_header(k, v)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Security-Policy", CSP)
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        self.end_headers()
        self.wfile.write(data)

    def cookie(self, name):
        jar = SimpleCookie()
        try:
            jar.load(self.headers.get("Cookie", ""))
        except Exception:
            return ""
        return jar[name].value if name in jar else ""

    def visitor(self):
        #behind Caddy (SANITIZE_TRUST_PROXY=1) the visitor is the address Caddy adds last to X-Forwarded-For
        forwarded = self.headers.get("X-Forwarded-For", "")
        if os.environ.get("SANITIZE_TRUST_PROXY") == "1" and forwarded:
            return forwarded.split(",")[-1].strip()
        return self.client_address[0]

    def redirect(self, where, cookies=()):
        self.send(303, b"", "text/plain", [("Location", where)] + [("Set-Cookie", c) for c in cookies])

    def admin_get(self, path, query):
        on, missing = admin.enabled_parts()
        if not on:
            return self.send(503, {"enabled": False, "missing": missing}) if path == "/admin/api/state" \
                else self.redirect("/admin")
        if path == "/admin/login":
            flow, where = admin.start_flow()
            return self.redirect(where, [admin.cookie_header(admin.FLOW_COOKIE, flow, "/admin/callback", admin.FLOW_SECONDS)])
        if path == "/admin/callback":
            session, problem = admin.finish_flow(query, self.cookie(admin.FLOW_COOKIE))
            cookies = [admin.cookie_header(admin.FLOW_COOKIE, "", "/admin/callback", 0)]
            if session:
                cookies.append(admin.cookie_header(admin.SESSION_COOKIE, session, "/admin", admin.SESSION_SECONDS))
            return self.redirect("/admin" + (f"?problem={problem}" if problem else ""), cookies)
        session = admin.session_of(self.cookie(admin.SESSION_COOKIE))
        if not session:
            return self.send(401, {"enabled": True, "signed_in": False})
        return self.send(200, admin.state(session["e"], session["c"]))

    def admin_post(self, path):
        session = admin.session_of(self.cookie(admin.SESSION_COOKIE))
        origin = self.headers.get("Origin", "")
        #the session cookie, the page's own token and (when the browser sends one) this site's origin: no other
        #site can make the admin's browser change a setting
        if (not session or not hmac.compare_digest(self.headers.get("X-CSRF-Token", ""), session["c"])
                or (origin and origin != admin.site_url())):
            return self.send(403, {"error": "signed_out", "message": "Sign in again."})
        if path == "/admin/api/signout":
            return self.send(200, {"ok": True}, headers=[("Set-Cookie", admin.cookie_header(admin.SESSION_COOKIE, "", "/admin", 0))])
        size = int(self.headers.get("Content-Length") or 0)
        try:
            body = json.loads(self.rfile.read(size)) if 0 < size <= 20000 else {}
            if path == "/admin/api/save":
                admin.save(body.get("name"), body.get("value"), session["e"])
            else:
                admin.reset(body.get("name"), session["e"])
        except admin.Refused as e:
            return self.send(400, {"error": "refused", "message": str(e)})
        except (ValueError, AttributeError):
            return self.send(400, {"error": "refused", "message": "That request couldn't be read."})
        return self.send(200, admin.state(session["e"], session["c"]))

    def do_GET(self):
        path, _, query = self.path.partition("?")
        if path == "/api/status":
            return self.send(200, {"ai": client() is not None, "code": bool(access_code())})
        if path.startswith("/admin/") and path != "/admin/":
            return self.admin_get(path, query)
        if path in FILES:
            name, ctype = FILES[path]
            return self.send(200, (HERE / name).read_bytes(), ctype)
        self.send(404, {"error": "not_found", "message": "Not found"})

    def do_POST(self):
        if self.path in ("/admin/api/save", "/admin/api/reset", "/admin/api/signout"):
            return self.admin_post(self.path)
        if self.path != "/api/dummy":
            return self.send(404, {"error": "not_found", "message": "Not found"})
        if client() is None:
            return self.send(503, {"error": "ai_off", "message": "The AI option is not set up on this server."})
        code = access_code()
        if code and not hmac.compare_digest(self.headers.get("X-Access-Code", "").encode(), code.encode()):
            return self.send(403, {"error": "access_code", "message": "Wrong access code."})
        over = LIMITS.take(self.visitor())
        if over:
            return self.send(429, {"error": "limit", "message": over})
        size = int(self.headers.get("Content-Length") or 0)
        if not 0 < size <= MAX_BODY:
            return self.send(413, {"error": "too_large", "message": "Request too large."})
        try:
            reply = ask_claude(*clean_request(json.loads(self.rfile.read(size))))
            self.send(200, reply)
        except (BadRequest, ValueError, AttributeError, TypeError) as e:
            self.send(400, {"error": "bad_request", "message": f"Request refused: {e}"})
        except AIFailed as e:
            self.send(502, {"error": "ai_failed", "message": str(e)})
        #API errors are shown in the page, nothing is logged here
        except anthropic.RateLimitError:
            self.send(429, {"error": "ai_busy", "message": "The AI is busy. Wait a minute and try again."})
        except anthropic.AuthenticationError:
            self.send(502, {"error": "ai_key", "message": "The server's AI key is not valid. Tell whoever runs it."})
        except anthropic.APIStatusError as e:
            self.send(502, {"error": "ai_failed", "message": f"The AI request failed ({e.status_code}). Try again."})
        except anthropic.APIConnectionError:
            self.send(502, {"error": "ai_offline", "message": "The server could not reach the AI. Try again."})

    def log_message(self, *args): #no access log: nothing about who used it, or when
        pass


def main():
    admin.STORE.load() #saved admin settings over the server's environment, before the first request
    host, port = os.environ.get("HOST", "127.0.0.1"), int(os.environ.get("PORT", "8000"))
    server = ThreadingHTTPServer((host, port), Handler)
    on, missing = admin.enabled_parts()
    print(f"Sanitize web is running at http://{host}:{port}/ (AI dummy content {'on' if client() else 'off'}; admin page "
          f"{'on' if on else 'off, needs ' + ', '.join(missing)}). Press Ctrl+C to stop.")
    if admin.STORE.problem:
        print(admin.STORE.problem)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
