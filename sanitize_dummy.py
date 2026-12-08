#dummy content for sanitize_pptx.py: all text becomes realistic-looking fictional text instead of [X], restorable with the key.
#the AI never sees the deck: dummy_plan() describes each text by its shape only (role, length, word count, kind, case,
#script, digit/letter pattern for numbers and dates), mask_dummy() puts the replies in. stdlib only, runs in the browser too.
#
#  plan = dummy_plan(deck)                    -> {"request": structure to send to the AI, "keys": {id: what it stands for}}
#  replies = {"t1": ["Northwind Logistics"], ...}   (one string per piece, from the AI)
#  result = mask_dummy(deck, name, plan["keys"], replies)   -> same as sanitize_pptx.mask_all()
#
#"keys" holds the original text: it stays where the deck is (never sent). only "request" goes to the AI.

import re

import sanitize_pptx as sp

ARABIC = re.compile(r"[؀-ۿݐ-ݿࢠ-ࣿﭐ-﷿ﹰ-﻿]")
END_PUNCT = ".:;!?…؟،"
CURRENCY = r"(?:[A-Z]{3}|[$€£¥]|ر\.?س|د\.?إ)"
KINDS = [ #first match wins; the pattern is tried on the text with Arabic-Indic digits as ASCII
    ("email", re.compile(r"[\w.+\-]+@[\w\-]+(?:\.[\w\-]+)+")),
    ("url", re.compile(r"(?:https?://|www\.)\S+|[\w\-]+(?:\.[\w\-]+)*\.(?:com|net|org|io|ae|sa|qa|jo)(?:/\S*)?", re.I)),
    ("phone", re.compile(r"(?=(?:\D*\d){7})\+?[\d\s\-().]{7,20}")),
    ("percent", re.compile(r"[-+±]?\d[\d.,]*\s?%")),
    ("currency", re.compile(rf"{CURRENCY}\s?[-+]?\d[\d.,]*\s?(?:[kKmMbB]n?|bn|mn|million|billion)?"
                            rf"|[-+]?\d[\d.,]*\s?(?:[kKmMbB]n?|bn|mn|million|billion)?\s?{CURRENCY}")),
    ("year", re.compile(r"(?:19|20)\d\d")),
    ("date", re.compile(r"\d{1,4}[/.\-]\d{1,2}[/.\-]\d{1,4}|(?:Q[1-4]|H[12]|FY)\s?'?\d{2,4}"
                        r"|\d{1,2}\s[A-Za-z]{3,9}\.?\s\d{4}|[A-Za-z]{3,9}\.?\s\d{1,2},?\s\d{4}|[A-Za-z]{3,9}\.?\s\d{4}", re.I)),
    ("number", re.compile(r"[-+±]?\d[\d.,]*\s?[kKmMbBxX]?")),
]


def kind_of(s):
    t = s.translate(sp.DIGIT_MAP)
    return next((k for k, rx in KINDS if rx.fullmatch(t)), "text")


def script_of(s):
    arabic = len(ARABIC.findall(s))
    latin = sum(1 for ch in s if ch.isalpha()) - arabic
    return "arabic" if arabic and arabic >= latin else "mixed" if arabic else "latin" if latin else "none"


def case_of(s):
    letters = [ch for ch in s if ch.isalpha() and not ARABIC.match(ch)]
    if not letters:
        return "none"
    if all(ch.isupper() for ch in letters):
        return "upper"
    words = [w for w in s.split() if w[:1].isalpha() and not ARABIC.match(w[:1])]
    if len(words) > 1 and all(w[0].isupper() for w in words):
        return "title"
    return "sentence" if letters[0].isupper() else "lower"


def shape(s):
    #the pattern of a value, never its content: 9 for a digit, A/a for a letter (Q3 2024 -> A9 9999)
    out = []
    for ch in s.translate(sp.DIGIT_MAP):
        out.append("9" if ch.isdigit() else ("A" if ch.isupper() else "a") if ch.isalpha() else ch)
    return "".join(out)[:40]


def describe(core):
    #what the AI is told about one piece of text: its shape, never its words
    kind = kind_of(core)
    d = {"chars": len(core), "words": len(core.split()), "kind": kind, "case": case_of(core), "script": script_of(core)}
    if kind == "text" and any(ch.isdigit() for ch in core.translate(sp.DIGIT_MAP)):
        d["has_numbers"] = True
    if kind in ("percent", "currency", "year", "date", "number", "phone"):
        d["format"] = shape(core)
    if core[-1:] in END_PUNCT:
        d["ends_with"] = core[-1]
    return d


def where_of(loc):
    #(slide number or None, what kind of place) from a sanitize_pptx location such as "Slide 3 chart (chart labels)"
    m = re.match(r"Slide (\d+)", loc or "")
    n = int(m.group(1)) if m else None
    rest = (loc or "")[m.end():] if m else (loc or "")
    for needle, place in ((" notes", "speaker notes"), ("(chart labels)", "chart label"), ("(embedded data)", "chart data"),
                          (" chart", "chart"), ("(alt text)", "image description (alt text)"), ("(comment)", "comment"),
                          ("(link screentip)", "link tooltip"), ("Sections", "section name"),
                          ("File properties", "file property"), ("Slide layouts", "layout placeholder"),
                          ("Slide master", "master placeholder")):
        if needle in rest:
            return n, place
    return n, "slide" if n else "other"


def pieces_of(e):
    #the pieces of a masked text, as sanitize_pptx shows them: each line and formatting change is its own piece
    pos, out = 0, []
    for n in e.get("parts") or [len(e["value"])]:
        out.append(e["value"][pos:pos + n])
        pos += n
    return out


def dummy_plan(deck, titles=True):
    """Describe every text mask_all would mask, by shape only, for the AI to write dummy content for.

    titles: replace slide titles too (default), as in --all --titles. Returns {"request": {"slides": [...], "count"},
    "keys": {id: [chart label?, original text, parts, indices of pieces sent]}}. Only "request" may leave the machine."""
    sp.check_deck(deck)
    job = sp.Job([], {}, preview=False, full=True, titles=titles)
    sp.process_package(deck, job)
    groups, keys = {}, {}
    for e in job.entries.values(): #in processing order: slide by slide, top of the XML first
        if e["kind"] != "mask":
            continue
        pieces = pieces_of(e)
        sent = [i for i, p in enumerate(pieces) if any(ch.isalnum() for ch in p)]
        if not sent:
            continue
        tid = f"t{len(keys) + 1}"
        keys[tid] = [e["type"] == "CHART_LABEL", e["value"], list(e.get("parts") or []), sent]
        n, place = where_of(e["locations"][0])
        role, level = e.get("role") or (None, 0)
        item = {"id": tid, "role": role or place, "pieces": [describe(pieces[i].strip()) for i in sent]}
        if level:
            item["level"] = level
        if len(e["locations"]) > 1:
            item["repeated"] = len(e["locations"])
        groups.setdefault((n is None, n or 0, place if n is None or place != "slide" else ""), []).append(item)
    slides = []
    for (_, n, place), items in sorted(groups.items()):
        g = {"slide": n or None, "place": place or "slide", "items": items}
        slides.append(g)
    return {"request": {"slides": slides, "count": len(keys)}, "keys": keys}


def fit(text, chars):
    #keep dummy text close to the original length: cut at a word boundary when it runs long
    limit = max(int(chars * 1.3), chars + 6)
    text = sp.clean_fill(text)
    if len(text) <= limit:
        return text
    cut = text[:limit].rsplit(" ", 1)[0].rstrip(",;:-–")
    return cut if len(cut) >= chars * 0.6 else text[:limit]


def dummy_map(keys, replies):
    """{id: [one text per piece sent]} from the AI -> the dummy argument of sanitize_pptx.mask_all, and the ids left as [X]."""
    dummy, missing = {}, []
    for tid, (label, text, parts, sent) in keys.items():
        got = replies.get(tid)
        if not isinstance(got, list) or not got:
            missing.append(tid)
            continue
        pieces = pieces_of({"value": text, "parts": parts})
        fills = [sp.X_MASK] * len(pieces)
        for k, i in enumerate(sent):
            if k < len(got) and isinstance(got[k], str) and got[k].strip():
                fills[i] = fit(got[k], len(pieces[i].strip()))
        if all(f == sp.X_MASK for f in fills):
            missing.append(tid)
            continue
        dummy[label, text, tuple(parts) if len(parts) > 1 else ()] = fills
    return dummy, missing


def mask_dummy(deck, name, keys, replies, titles=True, restore_hint=sp.RESTORE_HINT):
    """mask_all with dummy content: keys from dummy_plan(), replies {id: [text per piece]} from the AI.
    Texts without a reply become [X], as in mask_all. Returns the same as sanitize_pptx.mask_all, plus a message
    when some texts stayed [X]."""
    dummy, missing = dummy_map(keys, replies)
    r = sp.mask_all(deck, name, restore_hint=restore_hint, titles=titles, dummy=dummy)
    if missing:
        r["messages"].append(sp.message("note", "dummy_missing",
                                        f"{len(missing)} texts got no dummy content and show [X] instead.", missing))
    return r
