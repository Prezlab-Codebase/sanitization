#runs inside the web page (Pyodide, in a web worker): the page calls call(fn, json) and gets json back.
#decks and keys come in and go out as base64; nothing is written anywhere or sent from here.
#the same work as sanitize_app.py. slide pictures are drawn here too, by slide_svg.py, since PowerPoint is not available.

import base64
import json
import re
import io
import zipfile

import sanitize_pptx as sp
import sanitize_dummy as sd
import slide_svg

RESTORE_HINT = "Open the returned deck in Sanitize, choose Restore and pick this key."
FRIENDLY = {"wrong_key": "This key was made for a different deck. Pick the key saved when this deck was masked."}
PLAN = {} #the last dummy-content plan: it holds the original text, so it stays here, in this page's memory


def b64(data):
    return base64.b64encode(data).decode()


def unb64(s):
    return base64.b64decode(s)


def stem(name):
    return name[:-5] if name.lower().endswith(".pptx") else name


def slide_titles(deck):
    #{slide number: title text}, for the list of slides to check after restore
    z = zipfile.ZipFile(io.BytesIO(deck))
    titles = {}
    for part, loc in sp.build_locations(z).items():
        n = sp.slide_no(loc)
        if n and sp.SLIDE_RX.match(part):
            root = sp.parse_root(z.read(part))
            keep = sp.title_paragraphs(root)
            paras = [p for p in root.getElementsByTagNameNS(sp.NS_A, "p") if p in keep]
            text = " ".join("".join(sp.get_text(t) for t in p.getElementsByTagNameNS(sp.NS_A, "t")) for p in paras)
            titles[n] = re.sub("[\u2060\u200b\u200c\u2063]", "", text).strip()
    return titles


def slides_in(locations):
    #slide numbers named in report locations ("Slide 3", "Slide 3 chart"...), in order
    return sorted({int(m.group(1)) for loc in locations for m in [re.match(r"Slide (\d+)", loc or "")] if m})


def masked(r, name, suffix):
    return {"deck": b64(r["deck"]), "deck_name": stem(name) + suffix, "key": b64(r["key"]),
            "key_name": stem(name) + "_restore_key.xlsx", "notes": r["notes"],
            "messages": r["messages"], "summary": r["summary"]["text"]}


def api_open(req):
    deck = unb64(req["deck"])
    sp.check_deck(deck)
    PLAN.clear()
    return {"name": req["name"]}


def api_preview(req):
    mode = req["mode"]
    full = mode != "keywords"
    r = sp.preview_deck(unb64(req["deck"]), None if full else req.get("keywords", ""), full=full,
                        titles=mode in ("full", "dummy"))
    found = [f for f in r["findings"] if not f["type"].startswith("METADATA_")] #file properties are always cleared
    return {"count": len(found), "marked": slides_in(f["location"] for f in found), "deck": b64(r["deck"]),
            "summary": r["summary"]["text"]}


def api_mask(req):
    deck, name, mode = unb64(req["deck"]), req["name"], req["mode"]
    if mode == "keywords":
        r = sp.mask_keywords(deck, req.get("keywords", ""), name, restore_hint=RESTORE_HINT)
    else:
        r = sp.mask_all(deck, name, restore_hint=RESTORE_HINT, titles=mode == "full")
    return masked(r, name, "_redacted.pptx")


def api_plan(req):
    #what the AI is sent: the shape of each text only. the original text stays in PLAN
    plan = sd.dummy_plan(unb64(req["deck"]))
    PLAN.clear()
    PLAN.update(plan["keys"])
    return plan["request"]


def api_mask_dummy(req):
    if not PLAN:
        raise sp.SanitizeError("no_plan", "Start the dummy content again: the deck changed.")
    deck, name = unb64(req["deck"]), req["name"]
    r = sd.mask_dummy(deck, name, dict(PLAN), req.get("replies") or {}, restore_hint=RESTORE_HINT)
    PLAN.clear()
    return masked(r, name, "_dummy.pptx")


def api_restore(req):
    r = sp.restore_deck(unb64(req["deck"]), unb64(req["key"])) #never forced: another deck's key writes wrong text
    titles = slide_titles(r["deck"])
    layout = next((m["items"] for m in r["messages"] if m["code"] == "check_layout"), [])
    return {"deck": b64(r["deck"]), "name": stem(req["name"]) + "_restored.pptx",
            "check": [{"slide": n, "title": titles.get(n, "")} for n in slides_in(layout)],
            "messages": [m for m in r["messages"] if m["code"] != "check_layout"], "summary": r["summary"]["text"],
            "restored": r["summary"]["restored"], "to_restore": r["summary"]["to_restore"]}


def api_slides(req):
    #the slides drawn as SVG, with their pictures as base64 for the page to turn into blob URLs
    return slide_svg.render_deck(unb64(req["deck"]))


FUNCS = {"slides": api_slides, "open": api_open, "preview": api_preview, "mask": api_mask, "plan": api_plan,
         "mask_dummy": api_mask_dummy, "restore": api_restore}


def call(fn, body):
    try:
        return json.dumps({"ok": True, "result": FUNCS[fn](json.loads(body))})
    except sp.SanitizeError as e:
        return json.dumps({"ok": False, "error": e.code, "message": FRIENDLY.get(e.code, str(e))})
    except Exception as e: #shown in the page instead of a silent failure
        return json.dumps({"ok": False, "error": "failed", "message": f"Something went wrong: {e}"})
