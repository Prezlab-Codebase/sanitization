#admin page for the web version (/admin): the one admin changes some of the server's environment variables from the
#browser, without access to the server. Same model as the Training Hub's admin page.
#
#who: ADMINS below, set here in the code on purpose. Adding an admin takes a reviewed change to this file, so nobody
#     can make themselves admin from the page or the server's files. The admin signs in with Microsoft (Entra ID,
#     OpenID Connect, code flow with PKCE); only accounts in ENTRA_TENANT_ID get past it.
#what: only the variables in SETTINGS. The rest stay with whoever runs the server (SERVER_ONLY says why).
#where: one file, SANITIZE_DATA_DIR/settings.json, holding the saved values sealed with AES-256-GCM (key derived from
#     SANITIZE_SECRET, bound to each variable's name) and the change history (which variable, saved or reset, by whom,
#     when; never the value). It is the only thing the server writes: no deck, key, text or visitor is ever stored.
#when: at start-up saved values are written over the server's environment; saving or resetting one applies at once,
#     no restart. "Use the server's value" removes the saved value and puts back the one the server started with.
#guards: an Anthropic key is checked with Anthropic, and Microsoft sign-in values with Microsoft, before they're saved,
#     so a typo can't switch the AI off or lock the admin out of this page.

import base64
import hashlib
import hmac
import json
import os
import re
import secrets
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timezone
from pathlib import Path

try:
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
except ImportError: #the admin page stays off; the rest of the site works
    AESGCM = None

try:
    import anthropic
except ImportError:
    anthropic = None

ADMINS = ("leen.farah@prezlab.com",)

MODELS = ("claude-opus-5-5", "claude-sonnet-5-5", "claude-haiku-5-5")
DEFAULTS = {"SANITIZE_MODEL": "claude-opus-5-5", "SANITIZE_AI_PER_HOUR": "120", "SANITIZE_AI_PER_DAY": "2000"}
GUID = re.compile(r"^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$", re.I)

GROUPS = [
    {"id": "ai", "title": "Dummy Content (AI)",
     "intro": "Applies at once, no restart. A key is checked with Anthropic before it's saved."},
    {"id": "limits", "title": "Limits",
     "intro": "Caps on AI requests, so a shared link or a leaked code can't run up the bill. The page splits a deck "
              "into requests of up to 120 texts: a 1,000-text deck takes about 9."},
    {"id": "signin", "title": "Microsoft sign-in for this page",
     "intro": "From the app registration in the Entra admin center. Checked with Microsoft before they're saved, so "
              "values Microsoft doesn't accept can't lock you out of this page."},
]

SETTINGS = [
    {"name": "ANTHROPIC_API_KEY", "group": "ai", "label": "Anthropic API key", "kind": "secret",
     "help": "Turns Dummy Content on. Blank: the page offers [X] masking only. Create one in the Anthropic Console, "
             "ideally a key for Sanitize alone with a monthly spend limit."},
    {"name": "SANITIZE_ACCESS_CODE", "group": "ai", "label": "Access code", "kind": "secret",
     "help": "Dummy Content asks for this code, so the link alone can't spend credits. Blank: no code asked. "
             "At least 8 characters."},
    {"name": "SANITIZE_MODEL", "group": "ai", "label": "Model", "kind": "choice",
     "choices": [{"value": "claude-opus-5-5", "label": "Claude Opus 5.5 (best writing)"},
                 {"value": "claude-sonnet-5-5", "label": "Claude Sonnet 5.5"},
                 {"value": "claude-haiku-5-5", "label": "Claude Haiku 5.5 (fastest, lowest cost)"}],
     "help": "Writes the dummy text. A request the model declines is retried on a fallback model."},
    {"name": "SANITIZE_AI_PER_HOUR", "group": "limits", "label": "Requests per visitor per hour", "kind": "number",
     "min": 1, "max": 10000,
     "help": "Counted per network address: people in one office share it."},
    {"name": "SANITIZE_AI_PER_DAY", "group": "limits", "label": "Requests per day, everyone together", "kind": "number",
     "min": 1, "max": 1000000, "help": "Resets at midnight UTC."},
    {"name": "ENTRA_TENANT_ID", "group": "signin", "label": "Directory (tenant) ID", "kind": "text", "required": True,
     "help": "Overview page of the app registration."},
    {"name": "ENTRA_CLIENT_ID", "group": "signin", "label": "Application (client) ID", "kind": "text", "required": True,
     "help": "Overview page of the app registration."},
    {"name": "ENTRA_CLIENT_SECRET", "group": "signin", "label": "Client secret", "kind": "secret", "required": True,
     "help": "Certificates & secrets: the secret's Value, not its Secret ID. It expires (24 months at most): paste the "
             "new one here before it does."},
]
BY_NAME = {s["name"]: s for s in SETTINGS}
SIGNIN = ("ENTRA_TENANT_ID", "ENTRA_CLIENT_ID", "ENTRA_CLIENT_SECRET")

SERVER_ONLY = [
    {"name": "SANITIZE_SECRET", "why": "Seals the saved values and signs your sign-in. Changing it signs you out and "
                                       "makes saved values unreadable until they're saved again."},
    {"name": "SANITIZE_SITE_URL", "why": "The site's address, for the Microsoft sign-in redirect."},
    {"name": "SANITIZE_DATA_DIR", "why": "The folder holding settings.json. It must survive redeploys."},
    {"name": "SANITIZE_TRUST_PROXY", "why": "Set to 1 behind Caddy, so limits count each visitor, not the proxy."},
    {"name": "HOST, PORT", "why": "Where the server listens."},
]

SESSION_COOKIE, FLOW_COOKIE = "sanitize_admin", "sanitize_flow"
SESSION_SECONDS, FLOW_SECONDS = 8 * 3600, 600
CLOCK_SKEW = 300
HISTORY_KEPT = 200


class Refused(Exception):
    """A value that can't be saved; the message says why, for the admin."""


#---- keys and sealing
def master_key():
    raw = (os.environ.get("SANITIZE_SECRET") or "").strip()
    if not raw:
        return None
    try:
        decoded = base64.b64decode(raw, validate=True)
        if len(decoded) == 32:
            return decoded
    except ValueError:
        pass
    return hashlib.sha256(raw.encode()).digest() if len(raw) >= 32 else None


def subkey(purpose):
    key = master_key()
    return hmac.new(key, purpose.encode(), hashlib.sha256).digest() if key else None


def b64u(data):
    return base64.urlsafe_b64encode(data).rstrip(b"=").decode()


def unb64u(text):
    return base64.urlsafe_b64decode(text + "=" * (-len(text) % 4))


def seal(name, value):
    iv = secrets.token_bytes(12)
    return "v1." + b64u(iv) + "." + b64u(AESGCM(subkey("settings")).encrypt(iv, value.encode(), name.encode()))


def unseal(name, sealed):
    #None when malformed, tampered with, moved to another variable or sealed under another SANITIZE_SECRET
    try:
        version, iv, data = sealed.split(".")
        if version != "v1":
            return None
        return AESGCM(subkey("settings")).decrypt(unb64u(iv), unb64u(data), name.encode()).decode()
    except Exception:
        return None


def sign(purpose, payload):
    body = b64u(json.dumps(payload, separators=(",", ":")).encode())
    return body + "." + b64u(hmac.new(subkey(purpose), body.encode(), hashlib.sha256).digest())


def unsign(purpose, value):
    try:
        body, mac = (value or "").split(".")
        key = subkey(purpose)
        if not key or not hmac.compare_digest(mac, b64u(hmac.new(key, body.encode(), hashlib.sha256).digest())):
            return None
        payload = json.loads(unb64u(body))
        return payload if isinstance(payload, dict) and payload.get("x", 0) > time.time() else None
    except Exception:
        return None


#---- the settings file
class Store:
    def __init__(self):
        self.lock = threading.Lock()
        self.server = {} #what the server started with, for "Use the server's value"
        self.saved = {} #name -> value, applied over the environment
        self.history = []
        self.problem = ""

    def path(self):
        return Path(os.environ.get("SANITIZE_DATA_DIR") or Path(__file__).resolve().parent / "data") / "settings.json"

    def load(self):
        #once, at start-up: remember the server's values, then apply the saved ones over them
        with self.lock:
            self.server = {n: os.environ.get(n) for n in BY_NAME}
            self.saved, self.history, self.problem = {}, [], ""
            if not enabled_parts()[0] or not self.path().exists():
                return
            try:
                data = json.loads(self.path().read_text(encoding="utf-8"))
            except (OSError, ValueError):
                self.problem = "The settings file couldn't be read, so the server's own values apply."
                return
            self.history = [h for h in data.get("history", []) if isinstance(h, dict)][-HISTORY_KEPT:]
            lost = []
            for name, sealed in (data.get("values") or {}).items():
                if name not in BY_NAME or not isinstance(sealed, str):
                    continue
                value = unseal(name, sealed)
                if value is None:
                    lost.append(name)
                else:
                    self.saved[name] = value
                    os.environ[name] = value
            if lost:
                self.problem = ("Saved values for " + ", ".join(lost) + " couldn't be read (SANITIZE_SECRET changed?): "
                                "the server's own values apply. Save them again.")

    def write(self):
        path = self.path()
        path.parent.mkdir(parents=True, exist_ok=True)
        data = {"version": 1, "values": {n: seal(n, v) for n, v in self.saved.items()}, "history": self.history}
        tmp = path.with_suffix(".tmp")
        fd = os.open(tmp, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=1)
        os.replace(tmp, path)

    def change(self, name, value, by):
        #value None: back to the server's value
        with self.lock:
            before = (dict(self.saved), list(self.history))
            if value is None:
                self.saved.pop(name, None)
            else:
                self.saved[name] = value
            self.history = (self.history + [{"name": name, "action": "reset" if value is None else "saved", "by": by,
                                             "at": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")}])[-HISTORY_KEPT:]
            try:
                self.write()
            except OSError as e:
                self.saved, self.history = before
                raise Refused(f"The settings file couldn't be written ({e.strerror or e}). Nothing changed.")
            current = value if value is not None else self.server.get(name)
            if current is None:
                os.environ.pop(name, None)
            else:
                os.environ[name] = current


STORE = Store()


def enabled_parts():
    #(on, what's missing): the admin page needs the encryption library, a secret, the site address and sign-in values
    missing = []
    if AESGCM is None:
        missing.append("the cryptography package (pip install -r requirements-web.txt)")
    if master_key() is None:
        missing.append("SANITIZE_SECRET (a base64 32-byte key, or a passphrase of 32+ characters)")
    if not site_url():
        missing.append("SANITIZE_SITE_URL")
    missing += [n for n in SIGNIN if not os.environ.get(n)]
    return not missing, missing


def site_url():
    return (os.environ.get("SANITIZE_SITE_URL") or "").strip().rstrip("/")


def secure_cookies():
    return site_url().startswith("https://")


#---- checks before saving
def check_value(name, value):
    #the cleaned value, or Refused
    s = BY_NAME.get(name)
    if s is None:
        raise Refused("That setting can't be changed here.")
    if not isinstance(value, str):
        raise Refused("Send the value as text.")
    value = value.strip()
    if len(value) > 4000 or any(ord(c) < 32 for c in value):
        raise Refused(f"{s['label']}: that doesn't look right (too long, or it has line breaks).")
    if not value and s.get("required"):
        raise Refused(f"{s['label']} can't be blank.")
    if not value:
        return value
    if name in ("ENTRA_TENANT_ID", "ENTRA_CLIENT_ID") and not GUID.match(value):
        raise Refused(f"{s['label']}: a 36-character ID such as 00000000-0000-0000-0000-000000000000.")
    if name == "ENTRA_CLIENT_SECRET" and GUID.match(value):
        raise Refused("Client secret: that's the secret's ID. Paste its Value instead (Certificates & secrets).")
    if name == "SANITIZE_ACCESS_CODE" and len(value) < 8:
        raise Refused("Access code: at least 8 characters.")
    if name == "ANTHROPIC_API_KEY" and not value.startswith("sk-ant-"):
        raise Refused("Anthropic API key: keys start with sk-ant-. Copy the whole key from the Anthropic Console.")
    if s["kind"] == "choice" and value not in {c["value"] for c in s["choices"]}:
        raise Refused(f"{s['label']}: pick one of the options.")
    if s["kind"] == "number":
        if not value.isdigit() or not s["min"] <= int(value) <= s["max"]:
            raise Refused(f"{s['label']}: a whole number from {s['min']:,} to {s['max']:,}.")
        value = str(int(value))
    return value


def verify_anthropic(key, model):
    #Refused unless Anthropic accepts the key and lets it use the model. Looking a model up spends no tokens.
    if anthropic is None:
        raise Refused("The anthropic package isn't installed on the server (pip install -r requirements-web.txt).")
    try:
        anthropic.Anthropic(api_key=key, max_retries=0, timeout=20).models.retrieve(model)
    except anthropic.AuthenticationError:
        raise Refused("Anthropic didn't accept this key. Copy it again from the Anthropic Console.")
    except anthropic.PermissionDeniedError:
        raise Refused("Anthropic accepted the key but refused it access. Check its workspace in the Console.")
    except anthropic.NotFoundError:
        raise Refused(f"This key has no access to {model}. Pick another model, or check the key's workspace.")
    except anthropic.APIConnectionError:
        raise Refused("The server couldn't reach Anthropic to check the key. Try again.")
    except anthropic.APIStatusError as e:
        raise Refused(f"Anthropic couldn't check the key right now ({e.status_code}). Try again.")


def verify_entra(tenant, client, secret):
    #an app-only token request: Microsoft answers it only for a real tenant, app and secret
    body = urllib.parse.urlencode({"client_id": client, "client_secret": secret, "grant_type": "client_credentials",
                                   "scope": "https://graph.microsoft.com/.default"}).encode()
    request = urllib.request.Request(f"https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token", data=body,
                                     headers={"Content-Type": "application/x-www-form-urlencoded"})
    try:
        with urllib.request.urlopen(request, timeout=15):
            return
    except urllib.error.HTTPError as e:
        try:
            payload = json.loads(e.read())
        except ValueError:
            payload = {}
        lines = str(payload.get("error_description") or "").splitlines()
        first = lines[0].split(". ")[0].rstrip(".") if lines else "" #the AADSTS code and what it means, without the trace
        raise Refused("Microsoft didn't accept these sign-in values" + (f" ({first})" if first else "") + ". Nothing changed.")
    except (urllib.error.URLError, OSError):
        raise Refused("The server couldn't reach Microsoft to check these values. Try again.")


def verify(name, value):
    #checks with Anthropic or Microsoft when the change could break the AI or sign-in
    if name == "ANTHROPIC_API_KEY" and value:
        verify_anthropic(value, os.environ.get("SANITIZE_MODEL") or DEFAULTS["SANITIZE_MODEL"])
    elif name == "SANITIZE_MODEL" and os.environ.get("ANTHROPIC_API_KEY"):
        verify_anthropic(os.environ["ANTHROPIC_API_KEY"], value or DEFAULTS["SANITIZE_MODEL"])
    elif name in SIGNIN:
        values = {n: os.environ.get(n, "") for n in SIGNIN} | {name: value}
        if not all(values.values()):
            raise Refused("Microsoft sign-in needs all three values: the server has none for "
                          + ", ".join(BY_NAME[n]["label"] for n in SIGNIN if not values[n]) + ".")
        verify_entra(values["ENTRA_TENANT_ID"].lower(), values["ENTRA_CLIENT_ID"], values["ENTRA_CLIENT_SECRET"])


def save(name, value, by):
    value = check_value(name, value)
    verify(name, value)
    STORE.change(name, value, by)


def reset(name, by):
    if name not in BY_NAME:
        raise Refused("That setting can't be changed here.")
    if name not in STORE.saved:
        raise Refused("Nothing saved here for that setting: it already uses the server's value.")
    server = STORE.server.get(name) or ""
    if name in SIGNIN or name == "SANITIZE_MODEL" or server: #the server's value must work too (or switch the AI off)
        verify(name, server)
    STORE.change(name, None, by)


#---- what the page shows
def hint(name, value):
    if not value:
        return ""
    if BY_NAME[name]["kind"] == "secret":
        return "Set · ends in " + value[-4:] if len(value) >= 12 else "Set"
    return value


def state(email, csrf):
    groups = []
    for g in GROUPS:
        rows = []
        for s in (s for s in SETTINGS if s["group"] == g["id"]):
            name = s["name"]
            current, server = os.environ.get(name) or "", STORE.server.get(name) or ""
            source = "saved" if name in STORE.saved else "server" if server else "default" if name in DEFAULTS else "unset"
            row = {k: s[k] for k in ("name", "label", "help", "kind") if k in s}
            row.update({"choices": s.get("choices"), "required": bool(s.get("required")), "source": source,
                        "current": hint(name, current) if current else DEFAULTS.get(name, ""),
                        "server": hint(name, server) if server else DEFAULTS.get(name, "")})
            if s["kind"] != "secret":
                row["value"] = current or DEFAULTS.get(name, "")
            rows.append(row)
        groups.append(dict(g, settings=rows))
    return {"enabled": True, "signed_in": True, "email": email, "csrf": csrf, "groups": groups,
            "server_only": SERVER_ONLY, "problem": STORE.problem, "file": str(STORE.path()),
            "history": [{**h, "label": BY_NAME.get(h.get("name"), {}).get("label", h.get("name"))}
                        for h in reversed(STORE.history)]}


#---- Microsoft sign-in
def authority():
    return f"https://login.microsoftonline.com/{os.environ['ENTRA_TENANT_ID'].strip().lower()}"


def redirect_uri():
    return site_url() + "/admin/callback"


def start_flow():
    #(flow cookie value, where to send the browser)
    state_, nonce, verifier = (secrets.token_urlsafe(32) for _ in range(3))
    challenge = b64u(hashlib.sha256(verifier.encode()).digest())
    query = urllib.parse.urlencode({
        "client_id": os.environ["ENTRA_CLIENT_ID"].strip(), "response_type": "code",
        "response_mode": "query", #a top-level GET back, which carries a SameSite=Lax cookie
        "redirect_uri": redirect_uri(), "scope": "openid profile email", "state": state_, "nonce": nonce,
        "code_challenge": challenge, "code_challenge_method": "S256", "prompt": "select_account"})
    cookie = sign("flow", {"s": state_, "n": nonce, "v": verifier, "x": int(time.time()) + FLOW_SECONDS})
    return cookie, f"{authority()}/oauth2/v2.0/authorize?{query}"


def redeem_code(code, flow):
    #(email, problem): trades the code for an ID token and reads who signed in
    body = urllib.parse.urlencode({
        "client_id": os.environ["ENTRA_CLIENT_ID"].strip(), "client_secret": os.environ["ENTRA_CLIENT_SECRET"].strip(),
        "grant_type": "authorization_code", "code": code, "redirect_uri": redirect_uri(), "code_verifier": flow["v"],
        "scope": "openid profile email"}).encode()
    request = urllib.request.Request(f"{authority()}/oauth2/v2.0/token", data=body,
                                     headers={"Content-Type": "application/x-www-form-urlencoded"})
    try:
        with urllib.request.urlopen(request, timeout=15) as r:
            payload = json.loads(r.read())
    except urllib.error.HTTPError as e:
        try:
            error = json.loads(e.read()).get("error", "")
        except ValueError:
            error = ""
        return None, "secret" if error == "invalid_client" else "exchange"
    except (urllib.error.URLError, OSError, ValueError):
        return None, "unreachable"
    return read_id_token(payload.get("id_token"), flow["n"])


def read_id_token(token, nonce):
    #straight from Microsoft's token endpoint over TLS, for our secret, so its signature isn't re-checked
    #(OpenID Connect Core 3.1.3.7, step 6); issuer, tenant, audience, nonce and expiry are
    try:
        claims = json.loads(unb64u(token.split(".")[1]))
    except Exception:
        return None, "token"
    text = lambda k: claims.get(k).strip() if isinstance(claims.get(k), str) else ""
    tenant = os.environ["ENTRA_TENANT_ID"].strip().lower()
    if (text("iss").lower() != f"https://login.microsoftonline.com/{tenant}/v2.0" or text("tid").lower() != tenant
            or text("aud").lower() != os.environ["ENTRA_CLIENT_ID"].strip().lower()
            or not hmac.compare_digest(text("nonce"), nonce)
            or not isinstance(claims.get("exp"), (int, float)) or claims["exp"] + CLOCK_SKEW < time.time()):
        return None, "token"
    email = next((v.lower() for v in (text("email"), text("preferred_username"))
                  if re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", v)), "")
    return (email, "") if email else (None, "token")


def finish_flow(query, flow_cookie):
    #(session cookie value or None, problem code for the page)
    flow = unsign("flow", flow_cookie)
    params = urllib.parse.parse_qs(query)
    if params.get("error"):
        return None, "cancelled"
    if not flow or not hmac.compare_digest(params.get("state", [""])[0], flow.get("s", "")):
        return None, "expired"
    email, problem = redeem_code(params.get("code", [""])[0], flow)
    if not email:
        return None, problem
    if email not in ADMINS:
        return None, "not_admin"
    return sign("session", {"e": email, "c": secrets.token_urlsafe(24), "x": int(time.time()) + SESSION_SECONDS}), ""


def session_of(cookie):
    session = unsign("session", cookie)
    return session if session and session.get("e") in ADMINS else None


def cookie_header(name, value, path, max_age):
    parts = [f"{name}={value}", f"Path={path}", f"Max-Age={max_age}", "HttpOnly", "SameSite=Lax"]
    return "; ".join(parts + (["Secure"] if secure_cookies() else []))
