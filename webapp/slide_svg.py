#draws each slide of a .pptx as SVG, in the browser (Pyodide), so the page shows slides without PowerPoint and without
#uploading the deck. a layout preview, not a faithful copy: backgrounds, shapes, pictures, text and tables in their
#theme colors and fonts; charts, SmartArt and embedded objects are labeled boxes. stdlib only.
#
#  render_deck(deck bytes) -> {"slides": [{"n", "svg", "hidden"}], "images": [{"mime", "b64"}], "more": n not drawn}
#  pictures are not inside the SVG: each <image> points to "sanitize-img:<k>", item k of "images",
#  so a logo on every slide is sent once; the page swaps the token for a blob URL.

import base64
import colorsys
import html
import io
import math
import posixpath
import re
import secrets
import zipfile

import sanitize_pptx as sp

NS_A, NS_P, NS_R, NS_C = sp.NS_A, sp.NS_P, sp.NS_R, sp.NS_C
EMU = 12700 #per point: the SVG is drawn in points, so a 18 pt font is 18 units high
MAX_SLIDES = 200
MAX_IMAGE = 6_000_000 #bytes; bigger pictures show as a labeled box
MAX_IMAGES = 60_000_000 #bytes for all pictures together
MIME = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".gif": "image/gif", ".bmp": "image/bmp",
        ".svg": "image/svg+xml", ".webp": "image/webp"}
SYMBOL_FONTS = ("wingdings", "symbol", "webdings", "marlett")
INVISIBLE = re.compile("[⁠​‌⁣﻿\x00-\x08\x0b\x0c\x0e-\x1f]")
TITLE_TYPES = {"title", "ctrTitle"}
BODY_TYPES = {"body", "subTitle", "obj", ""}
ALIGN = {"l": "left", "ctr": "center", "r": "right", "just": "justify", "dist": "justify"}
ANCHOR = {"t": "flex-start", "ctr": "center", "b": "flex-end"}
PRESET = {"black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "008000", "blue": "0000FF",
          "yellow": "FFFF00", "gray": "808080", "grey": "808080", "orange": "FFA500", "purple": "800080"}


def esc(s):
    return html.escape(INVISIBLE.sub("", s), quote=True)


def num(v, default=0.0):
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


def pt(v, default=0.0):
    return num(v, default * EMU) / EMU


def find(el, ns, local):
    return sp.first_child(el, ns, local) if el is not None else None


def nv_pr(shape):
    #p:nvPr of a shape, picture, table frame, group or connector
    nv = next((c for c in sp.children(shape, NS_P) if c.localName.startswith("nv")), None)
    return find(nv, NS_P, "nvPr")


def ph_of(shape):
    ph = find(nv_pr(shape), NS_P, "ph")
    return None if ph is None else (ph.getAttribute("type"), ph.getAttribute("idx"))


def style_of(ph):
    #which master text style a placeholder takes
    if ph is None:
        return "other"
    return "title" if ph[0] in TITLE_TYPES else "body" if ph[0] in BODY_TYPES else "other"


#---- colors
def hex_rgb(h):
    h = (h or "000000")[-6:]
    try:
        return tuple(int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))
    except ValueError:
        return (0.0, 0.0, 0.0)


def rgb_hex(rgb):
    return "#" + "".join(f"{round(max(0, min(1, c)) * 255):02x}" for c in rgb)


class Theme:
    def __init__(self, root, clr_map):
        self.colors, self.fonts = {}, {"major": "", "minor": "", "major_cs": "", "minor_cs": ""}
        scheme = root.getElementsByTagNameNS(NS_A, "clrScheme") if root is not None else []
        for c in sp.children(scheme[0], NS_A) if scheme else []:
            v = next(iter(sp.children(c, NS_A)), None)
            if v is not None:
                self.colors[c.localName] = v.getAttribute("lastClr") or v.getAttribute("val")
        for kind in ("major", "minor"):
            f = root.getElementsByTagNameNS(NS_A, kind + "Font") if root is not None else []
            if f:
                self.fonts[kind] = (find(f[0], NS_A, "latin") or f[0]).getAttribute("typeface")
                cs = find(f[0], NS_A, "cs")
                self.fonts[kind + "_cs"] = cs.getAttribute("typeface") if cs is not None else ""
        self.map = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
        if clr_map is not None:
            self.map.update({k: v for k, v in clr_map.attributes.items()})

    def scheme(self, name):
        return self.colors.get(self.map.get(name, name), "000000")

    def tint(self, css, amount=0.75):
        #a color mixed with white, for banded table rows
        return rgb_hex(tuple(c + (1 - c) * amount for c in hex_rgb(css[1:])))

    def color(self, el):
        #(css color, opacity) of a color element (srgbClr, schemeClr...), modifiers applied
        if el is None:
            return None
        ln = el.localName
        if ln == "srgbClr":
            rgb = hex_rgb(el.getAttribute("val"))
        elif ln == "schemeClr":
            val = el.getAttribute("val")
            rgb = hex_rgb(self.scheme("accent1" if val == "phClr" else val))
        elif ln == "sysClr":
            rgb = hex_rgb(el.getAttribute("lastClr") or ("FFFFFF" if el.getAttribute("val") == "window" else "000000"))
        elif ln == "prstClr":
            rgb = hex_rgb(PRESET.get(el.getAttribute("val"), "000000"))
        elif ln == "scrgbClr":
            rgb = tuple(num(el.getAttribute(k)) / 100000 for k in ("r", "g", "b"))
        else:
            return None
        alpha = 1.0
        h, l, s = colorsys.rgb_to_hls(*rgb)
        for m in sp.children(el, NS_A):
            v = num(m.getAttribute("val"), 100000) / 100000
            if m.localName == "lumMod":
                l *= v
            elif m.localName == "lumOff":
                l += v
            elif m.localName == "satMod":
                s *= v
            elif m.localName in ("tint", "shade"):
                rgb = colorsys.hls_to_rgb(h, max(0, min(1, l)), max(0, min(1, s)))
                rgb = tuple(c * v + (1 - v) for c in rgb) if m.localName == "tint" else tuple(c * v for c in rgb)
                h, l, s = colorsys.rgb_to_hls(*rgb)
            elif m.localName == "alpha":
                alpha = v
        return rgb_hex(colorsys.hls_to_rgb(h, max(0, min(1, l)), max(0, min(1, s)))), alpha


def color_in(parent, theme):
    #the first color element inside parent (a solidFill, a fillRef...)
    if parent is None:
        return None
    for c in sp.children(parent, NS_A):
        got = theme.color(c)
        if got:
            return got
    return None


#---- the deck
class Deck:
    def clip_id(self):
        self.clips += 1
        return f"{self.clip_prefix}-{self.clips}"

    def __init__(self, data):
        self.z = zipfile.ZipFile(io.BytesIO(data))
        self.names = set(self.z.namelist())
        self.parsed, self.images, self.image_ids, self.image_bytes = {}, [], {}, 0
        self.clip_prefix, self.clips = "c" + secrets.token_hex(3), 0 #ids unique on the page, whatever else it shows
        pres = self.root("ppt/presentation.xml")
        size = find(pres, NS_P, "sldSz")
        self.w = pt(size.getAttribute("cx") if size is not None else None, 960)
        self.h = pt(size.getAttribute("cy") if size is not None else None, 540)
        self.default_style = find(pres, NS_P, "defaultTextStyle")
        rid = {i: full for i, _, full in sp.rels_of(self.z, self.names, "ppt/presentation.xml")}
        self.slides = []
        for sid in pres.getElementsByTagNameNS(NS_P, "sldId"):
            part = rid.get(sid.getAttributeNS(NS_R, "id"))
            if part in self.names:
                self.slides.append(part)

    def root(self, part):
        if part not in self.parsed:
            self.parsed[part] = sp.parse_root(self.z.read(part)) if part in self.names else None
        return self.parsed[part]

    def rel(self, part, typ):
        return next((full for _, t, full in sp.rels_of(self.z, self.names, part) if t == typ), None)

    def target(self, part, rid):
        key = ("rels", part)
        if key not in self.parsed:
            self.parsed[key] = {i: full for i, _, full in sp.rels_of(self.z, self.names, part)}
        return self.parsed[key].get(rid)

    def image(self, part, rid):
        #"sanitize-img:<k>" for a picture the browser can show, None otherwise (EMF, WMF, TIFF, too big)
        target = self.target(part, rid)
        if target is None or target not in self.names:
            return None
        if target in self.image_ids:
            return self.image_ids[target]
        mime = MIME.get(posixpath.splitext(target)[1].lower())
        size = self.z.getinfo(target).file_size
        ref = None
        if mime and size <= MAX_IMAGE and self.image_bytes + size <= MAX_IMAGES:
            self.image_bytes += size
            self.images.append({"mime": mime, "b64": base64.b64encode(self.z.read(target)).decode()})
            ref = f"sanitize-img:{len(self.images) - 1}"
        self.image_ids[target] = ref
        return ref


class Slide:
    #one slide with its layout, master and theme: everything a shape may inherit from
    def __init__(self, deck, part):
        self.deck, self.part = deck, part
        self.root = deck.root(part)
        self.layout_part = deck.rel(part, "slideLayout")
        self.layout = deck.root(self.layout_part) if self.layout_part else None
        self.master_part = deck.rel(self.layout_part, "slideMaster") if self.layout_part else None
        self.master = deck.root(self.master_part) if self.master_part else None
        theme_part = deck.rel(self.master_part, "theme") if self.master_part else None
        self.theme = Theme(deck.root(theme_part) if theme_part else None, find(self.master, NS_P, "clrMap"))
        tx = find(self.master, NS_P, "txStyles")
        self.text_styles = {k: find(tx, NS_P, k + "Style") for k in ("title", "body", "other")}

    def placeholders(self, root):
        found = []
        for el in sp.iter_elements(find(find(root, NS_P, "cSld"), NS_P, "spTree") or root):
            ph = ph_of(el) if el.namespaceURI == NS_P and el.localName in ("sp", "pic", "graphicFrame") else None
            if ph is not None:
                found.append((ph, el))
        return found

    def inherited(self, ph):
        #(layout shape, master shape) a slide placeholder takes its position and styles from
        typ, idx = ph
        family = "title" if typ in TITLE_TYPES else "body" if typ in BODY_TYPES else typ
        lay = None
        if self.layout is not None:
            cands = self.placeholders(self.layout)
            lay = (next((el for (t, i), el in cands if idx and i == idx), None)
                   or next((el for (t, i), el in cands if typ and t == typ), None)
                   or next((el for (t, i), el in cands if ("title" if t in TITLE_TYPES else "body" if t in BODY_TYPES else t) == family and not typ in ("dt", "ftr", "sldNum")), None))
        mas = None
        if self.master is not None:
            cands = self.placeholders(self.master)
            mas = next((el for (t, i), el in cands
                        if ("title" if t in TITLE_TYPES else "body" if t in BODY_TYPES else t) == family), None)
        return lay, mas


#---- text
def merge_rpr(props, rpr, theme):
    if rpr is None:
        return
    for a in ("sz", "b", "i", "u", "cap", "baseline", "spc"):
        if rpr.hasAttribute(a):
            props[a] = rpr.getAttribute(a)
    for c in sp.children(rpr, NS_A):
        if c.localName == "solidFill":
            props["color"] = color_in(c, theme)
        elif c.localName == "gradFill":
            stops = c.getElementsByTagNameNS(NS_A, "gs")
            props["color"] = color_in(stops[0], theme) if stops else props.get("color")
        elif c.localName == "latin" and c.getAttribute("typeface"):
            props["font"] = c.getAttribute("typeface")
        elif c.localName == "cs" and c.getAttribute("typeface"):
            props["font_cs"] = c.getAttribute("typeface")
        elif c.localName == "highlight":
            props["hl"] = color_in(c, theme)


def merge_ppr(props, ppr, theme):
    if ppr is None:
        return
    for a in ("algn", "marL", "indent", "rtl"):
        if ppr.hasAttribute(a):
            props[a] = ppr.getAttribute(a)
    for c in sp.children(ppr, NS_A):
        ln = c.localName
        if ln == "buNone":
            props["bu"] = None
        elif ln == "buChar":
            props["bu"] = ("char", c.getAttribute("char"))
        elif ln == "buAutoNum":
            props["bu"] = ("num", c.getAttribute("type") or "arabicPeriod", int(num(c.getAttribute("startAt"), 1)))
        elif ln == "buFont":
            props["buFont"] = c.getAttribute("typeface")
        elif ln == "buClr":
            props["buClr"] = color_in(c, theme)
        elif ln == "lnSpc":
            pct = find(c, NS_A, "spcPct")
            if pct is not None:
                props["lnSpc"] = num(pct.getAttribute("val"), 100000) / 100000
        elif ln in ("spcBef", "spcAft"):
            pts = find(c, NS_A, "spcPts")
            if pts is not None:
                props[ln] = num(pts.getAttribute("val")) / 100
        elif ln == "defRPr":
            merge_rpr(props, c, theme)


def autonum(kind, n):
    letters = lambda k: "" if k <= 0 else letters((k - 1) // 26) + chr(97 + (k - 1) % 26)
    value = letters(n) if kind.startswith("alphaLc") else letters(n).upper() if kind.startswith("alphaUc") else str(n)
    if kind.startswith(("romanLc", "romanUc")):
        out, k = "", n
        for v, s in ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"), (50, "l"), (40, "xl"),
                     (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")):
            out, k = out + s * (k // v), k % v
        value = out if kind.startswith("romanLc") else out.upper()
    return f"({value})" if kind.endswith("ParenBoth") else f"{value})" if kind.endswith("ParenR") else f"{value}."


def font_stack(props, theme, major):
    def resolve(name):
        if name.startswith("+mj"):
            return theme.fonts["major_cs" if name.endswith("cs") else "major"]
        if name.startswith("+mn"):
            return theme.fonts["minor_cs" if name.endswith("cs") else "minor"]
        return name
    names = [resolve(props.get("font") or ("+mj-lt" if major else "+mn-lt")),
             resolve(props.get("font_cs") or ("+mj-cs" if major else "+mn-cs"))]
    names = [n for n in dict.fromkeys(names) if n]
    return ", ".join(f"'{n}'" for n in names) + ", 'Segoe UI', Arial, sans-serif"


def fitted(px):
    #a length the page can shrink: it sets --fit on a text box whose words don't fit (see fitText in app.js)
    return f"calc({px:.2f}px * var(--fit, 1))"


def span_style(props, theme, major, scale):
    css = [f"font-size:{fitted(num(props.get('sz'), 1800) / 100 * scale)}", f"font-family:{font_stack(props, theme, major)}"]
    if num(props.get("spc")): #character spacing, in hundredths of a point
        css.append(f"letter-spacing:{fitted(num(props['spc']) / 100 * scale)}")
    color = props.get("color")
    if color:
        css.append(f"color:{color[0]}" + (f";opacity:{color[1]:.2f}" if color[1] < 1 else ""))
    if props.get("b") in ("1", "true"):
        css.append("font-weight:700")
    if props.get("i") in ("1", "true"):
        css.append("font-style:italic")
    if props.get("u") and props["u"] != "none":
        css.append("text-decoration:underline")
    if props.get("cap") == "all":
        css.append("text-transform:uppercase")
    elif props.get("cap") == "small":
        css.append("font-variant:small-caps")
    if props.get("hl"):
        css.append(f"background:{props['hl'][0]}")
    if num(props.get("baseline")):
        css.append("vertical-align:" + ("super" if num(props["baseline"]) > 0 else "sub") + ";font-size:smaller")
    return ";".join(css)


def text_html(body, inherited, own, ctx, major, base_color=None, scale=1.0):
    #the paragraphs of a txBody as HTML. inherited: list styles from the master and layout, lowest priority first;
    #base_color: the shape's own text color (its style), above those; own: the shape's list style, above that
    theme, out, counters = ctx.theme, [], {}
    for p in sp.children(body, NS_A, "p"):
        ppr = find(p, NS_A, "pPr")
        lvl = int(num(ppr.getAttribute("lvl"))) if ppr is not None and ppr.getAttribute("lvl") else 0
        props = {}
        for src in inherited:
            if src is not None:
                merge_ppr(props, find(src, NS_A, f"lvl{lvl + 1}pPr"), theme)
        if base_color:
            props["color"] = base_color
        if own is not None:
            merge_ppr(props, find(own, NS_A, f"lvl{lvl + 1}pPr"), theme)
        merge_ppr(props, ppr, theme)
        runs, has_text = [], False
        for el in sp.children(p, NS_A):
            if el.localName in ("r", "fld"):
                rp = dict(props)
                merge_rpr(rp, find(el, NS_A, "rPr"), theme)
                t = find(el, NS_A, "t")
                text = INVISIBLE.sub("", sp.get_text(t) if t is not None else "")
                has_text |= bool(text.strip())
                runs.append(f'<span style="{span_style(rp, theme, major, scale)}">{esc(text)}</span>')
            elif el.localName == "br":
                runs.append("<br/>")
        end = dict(props)
        merge_rpr(end, find(p, NS_A, "endParaRPr"), theme)
        size = num(end.get("sz"), 1800) / 100 * scale
        bullet = ""
        bu = props.get("bu")
        if bu and has_text:
            if bu[0] == "num":
                key = (lvl, bu[1])
                counters[key] = counters.get(key, bu[2] - 1) + 1
                mark = autonum(bu[1], counters[key])
            else:
                mark = "•" if (props.get("buFont") or "").lower().startswith(SYMBOL_FONTS) else bu[1] or "•"
            bcolor = (props.get("buClr") or props.get("color") or (None,))[0]
            bwidth = max(-pt(props.get("indent")), size * 0.9)
            bullet = (f'<span style="display:inline-block;min-width:{bwidth:.1f}px;font-size:{fitted(num(props.get("sz"), 1800) / 100 * scale)}'
                      + (f";color:{bcolor}" if bcolor else "") + f'">{esc(mark)}</span>')
        if not bu or not has_text:
            counters = {k: v for k, v in counters.items() if k[0] < lvl}
        css = ["flex-shrink:0", #an overfull box overflows, as in PowerPoint, rather than squeezing its lines together
               f"margin:{fitted(props.get('spcBef', 0) * scale)} 0 {fitted(props.get('spcAft', 0) * scale)}",
               f"text-align:{ALIGN.get(props.get('algn'), 'left')}", f"line-height:{props.get('lnSpc', 1.0) * 1.2:.2f}",
               f"min-height:{fitted(size * props.get('lnSpc', 1.0) * 1.2)}", f"padding-left:{pt(props.get('marL')):.1f}px",
               f"text-indent:{pt(props.get('indent')):.1f}px" if bullet else "text-indent:0"]
        if props.get("rtl") == "1":
            css.append("direction:rtl")
        out.append(f'<p dir="auto" style="{";".join(css)}">{bullet}{"".join(runs) or "<br/>"}</p>')
    return "".join(out)


#---- shapes
def xfrm_box(shape, inherit=()):
    #(x, y, w, h, rot, flipH, flipV) in points, from the shape or the placeholder it inherits from
    for s in (shape, *inherit):
        x = sp.xfrm_of(s) if s is not None else None
        off, ext = find(x, NS_A, "off"), find(x, NS_A, "ext")
        if off is not None and ext is not None:
            return (pt(off.getAttribute("x")), pt(off.getAttribute("y")), pt(ext.getAttribute("cx")),
                    pt(ext.getAttribute("cy")), num(x.getAttribute("rot")) / 60000,
                    x.getAttribute("flipH") == "1", x.getAttribute("flipV") == "1")
    return None


def fill_of(sp_pr, style, ctx, part):
    #("color", css, opacity), ("image", image_fill(...)) or None
    theme = ctx.theme
    for c in sp.children(sp_pr, NS_A) if sp_pr is not None else []:
        if c.localName == "noFill":
            return None
        if c.localName == "solidFill":
            got = color_in(c, theme)
            return ("color", *got) if got else None
        if c.localName == "gradFill":
            stops = c.getElementsByTagNameNS(NS_A, "gs")
            got = color_in(stops[0], theme) if stops else None
            return ("color", *got) if got else None
        if c.localName == "pattFill":
            got = color_in(find(c, NS_A, "fgClr"), theme)
            return ("color", *got) if got else None
        if c.localName == "blipFill":
            got = image_fill(c, ctx, part)
            return ("image", got) if got else None
    ref = find(style, NS_A, "fillRef")
    if ref is not None and ref.getAttribute("idx") not in ("", "0"):
        got = color_in(ref, theme)
        return ("color", *got) if got else None
    return None


def image_fill(blip_fill, ctx, part):
    #a picture fill: {"ref", "alpha", "fill": (l, t, r, b) of the shape it stretches to, "src": (l, t, r, b) cropped off}
    blip = find(blip_fill, NS_A, "blip")
    ref = ctx.deck.image(part, blip.getAttributeNS(NS_R, "embed")) if blip is not None else None
    if not ref:
        return None
    amt = find(blip, NS_A, "alphaModFix")
    edges = lambda el: tuple(num(el.getAttribute(k)) / 100000 for k in "ltrb") if el is not None else (0, 0, 0, 0)
    return {"ref": ref, "alpha": num(amt.getAttribute("amt"), 100000) / 100000 if amt is not None else 1.0,
            "fill": edges(find(find(blip_fill, NS_A, "stretch"), NS_A, "fillRect")), "src": edges(find(blip_fill, NS_A, "srcRect"))}


def image_svg(info, box, geo, ctx):
    #the picture placed as its fill says (stretched, cropped, see-through), clipped to the shape's outline
    x, y, w, h = box[:4]
    fl, ft, fr, fb = info["fill"]
    fx, fy, fw, fh = x + fl * w, y + ft * h, w * (1 - fl - fr), h * (1 - ft - fb)
    sl, st, sr, sb = info["src"]
    iw, ih = fw / max(1 - sl - sr, 0.01), fh / max(1 - st - sb, 0.01)
    flip = (box[5] if len(box) > 5 else False, box[6] if len(box) > 6 else False)
    turn = (f' transform="translate({2 * x + w if flip[0] else 0:.2f} {2 * y + h if flip[1] else 0:.2f}) '
            f'scale({-1 if flip[0] else 1} {-1 if flip[1] else 1})"' if any(flip) else "")
    alpha = f' opacity="{info["alpha"]:.2f}"' if info["alpha"] < 1 else ""
    img = (f'<image href="{info["ref"]}" x="{fx - sl * iw:.2f}" y="{fy - st * ih:.2f}" width="{iw:.2f}" height="{ih:.2f}" '
           f'preserveAspectRatio="none"{alpha}{turn}/>')
    tag, attrs = geo
    if tag == "line":
        return ""
    shape = "".join(f"<path {d}/>" for d, filled, _ in attrs if filled) if tag == "paths" else f"<{tag} {attrs}/>"
    cid = ctx.deck.clip_id()
    return f'<clipPath id="{cid}">{shape}</clipPath><g clip-path="url(#{cid})">{img}</g>'


def line_of(sp_pr, style, ctx):
    #(css color, opacity, width) or None
    ln = find(sp_pr, NS_A, "ln")
    width = max(pt(ln.getAttribute("w"), 0.75), 0.5) if ln is not None and ln.getAttribute("w") else 0.75
    if ln is not None:
        if find(ln, NS_A, "noFill") is not None:
            return None
        grad = find(ln, NS_A, "gradFill") #a gradient line is drawn in its first color
        stops = grad.getElementsByTagNameNS(NS_A, "gs") if grad is not None else []
        got = color_in(find(ln, NS_A, "solidFill"), ctx.theme) or (color_in(stops[0], ctx.theme) if stops else None)
        if got:
            return (*got, width)
    ref = find(style, NS_A, "lnRef")
    if ref is not None and ref.getAttribute("idx") not in ("", "0"):
        got = color_in(ref, ctx.theme)
        return (*got, width) if got else None
    return None


def paint(fill, line):
    css = []
    if fill and fill[0] == "color":
        css.append(f'fill="{fill[1]}"' + (f' fill-opacity="{fill[2]:.2f}"' if fill[2] < 1 else ""))
    else:
        css.append('fill="none"')
    if line:
        css.append(f'stroke="{line[0]}" stroke-width="{line[2]:.2f}"' + (f' stroke-opacity="{line[1]:.2f}"' if line[1] < 1 else ""))
    return " ".join(css)


def geometry(sp_pr, box):
    #SVG for the outline of a shape: preset shapes common on slides, custom paths, a rectangle otherwise
    x, y, w, h = box[:4]
    prst = find(sp_pr, NS_A, "prstGeom")
    kind = prst.getAttribute("prst") if prst is not None else None
    if kind is None and find(sp_pr, NS_A, "custGeom") is not None:
        return ("paths", custom_path(find(sp_pr, NS_A, "custGeom"), box))
    kind = kind or "rect"
    if kind in ("ellipse", "flowChartConnector"):
        return ("ellipse", f'cx="{x + w / 2:.2f}" cy="{y + h / 2:.2f}" rx="{w / 2:.2f}" ry="{h / 2:.2f}"')
    adj = {g.getAttribute("name"): num(g.getAttribute("fmla").split()[-1]) for g in prst.getElementsByTagNameNS(NS_A, "gd")
           if g.getAttribute("fmla").startswith("val")} if prst is not None else {}
    if kind in ("roundRect", "flowChartAlternateProcess"):
        r = min(w, h) * adj.get("adj", 16667) / 100000
        return ("rect", f'x="{x:.2f}" y="{y:.2f}" width="{w:.2f}" height="{h:.2f}" rx="{r:.2f}"')
    corners = {"round1Rect": lambda a: (0, a("adj", 16667), 0, 0),
               "round2SameRect": lambda a: (a("adj1", 16667), a("adj1", 16667), a("adj2", 0), a("adj2", 0)),
               "round2DiagRect": lambda a: (a("adj1", 16667), a("adj2", 0), a("adj1", 16667), a("adj2", 0)),
               "snip1Rect": lambda a: (0, a("adj", 16667), 0, 0),
               "snip2SameRect": lambda a: (a("adj1", 16667), a("adj1", 16667), a("adj2", 0), a("adj2", 0)),
               "snip2DiagRect": lambda a: (a("adj1", 0), a("adj2", 16667), a("adj1", 0), a("adj2", 16667))}.get(kind)
    if corners:
        tl, tr, br, bl = (min(w, h) * v / 100000 for v in corners(lambda k, d: adj.get(k, d)))
        snip = kind.startswith("snip")
        turn = lambda r, ex, ey: f"L{ex:.2f},{ey:.2f}" if snip or not r else f"A{r:.2f},{r:.2f} 0 0 1 {ex:.2f},{ey:.2f}"
        return ("path", f'd="M{x + tl:.2f},{y:.2f} H{x + w - tr:.2f} {turn(tr, x + w, y + tr)} V{y + h - br:.2f} '
                        f'{turn(br, x + w - br, y + h)} H{x + bl:.2f} {turn(bl, x, y + h - bl)} V{y + tl:.2f} {turn(tl, x + tl, y)} Z"')
    if kind == "line" or kind.startswith(("straightConnector", "bentConnector", "curvedConnector")):
        x1, x2 = (x + w, x) if box[5] else (x, x + w)
        y1, y2 = (y + h, y) if box[6] else (y, y + h)
        return ("line", f'x1="{x1:.2f}" y1="{y1:.2f}" x2="{x2:.2f}" y2="{y2:.2f}"')
    pts = {"triangle": [(.5, 0), (1, 1), (0, 1)], "rtTriangle": [(0, 0), (1, 1), (0, 1)],
           "diamond": [(.5, 0), (1, .5), (.5, 1), (0, .5)], "flowChartDecision": [(.5, 0), (1, .5), (.5, 1), (0, .5)],
           "parallelogram": [(.25, 0), (1, 0), (.75, 1), (0, 1)], "trapezoid": [(.25, 0), (.75, 0), (1, 1), (0, 1)],
           "homePlate": [(0, 0), (.8, 0), (1, .5), (.8, 1), (0, 1)], "chevron": [(0, 0), (.8, 0), (1, .5), (.8, 1), (0, 1), (.2, .5)],
           "pentagon": [(.5, 0), (1, .38), (.81, 1), (.19, 1), (0, .38)], "hexagon": [(.25, 0), (.75, 0), (1, .5), (.75, 1), (.25, 1), (0, .5)],
           "rightArrow": [(0, .25), (.7, .25), (.7, 0), (1, .5), (.7, 1), (.7, .75), (0, .75)],
           "leftArrow": [(1, .25), (.3, .25), (.3, 0), (0, .5), (.3, 1), (.3, .75), (1, .75)],
           "upArrow": [(.25, 1), (.25, .3), (0, .3), (.5, 0), (1, .3), (.75, .3), (.75, 1)],
           "downArrow": [(.25, 0), (.25, .7), (0, .7), (.5, 1), (1, .7), (.75, .7), (.75, 0)]}.get(kind)
    if pts:
        return ("polygon", 'points="' + " ".join(f"{x + px * w:.2f},{y + py * h:.2f}" for px, py in pts) + '"')
    return ("rect", f'x="{x:.2f}" y="{y:.2f}" width="{w:.2f}" height="{h:.2f}"')


def custom_path(cust, box):
    #[(d, filled, stroked)]: each path of a custom shape can be fill-only (stroke="0") or line-only (fill="none")
    x, y, w, h = box[:4]
    out = []
    for path in cust.getElementsByTagNameNS(NS_A, "path"):
        d = []
        #path coordinates run 0..w and 0..h of the path, or are EMU when it gives no size
        pw, ph = num(path.getAttribute("w")), num(path.getAttribute("h"))
        sx, sy = (w / pw if pw else 1 / EMU), (h / ph if ph else 1 / EMU)
        at = lambda p: f"{x + num(p.getAttribute('x')) * sx:.2f},{y + num(p.getAttribute('y')) * sy:.2f}"
        for c in sp.children(path, NS_A):
            pts = sp.children(c, NS_A, "pt")
            if c.localName == "moveTo" and pts:
                d.append("M" + at(pts[0]))
            elif c.localName == "lnTo" and pts:
                d.append("L" + at(pts[0]))
            elif c.localName == "cubicBezTo" and len(pts) == 3:
                d.append("C" + " ".join(at(p) for p in pts))
            elif c.localName == "quadBezTo" and len(pts) == 2:
                d.append("Q" + " ".join(at(p) for p in pts))
            elif c.localName == "close":
                d.append("Z")
        if d:
            out.append((f'd="{" ".join(d)}"', path.getAttribute("fill") != "none", path.getAttribute("stroke") not in ("0", "false")))
    return out or [(f'd="M{x},{y}h{w}v{h}h{-w}Z"', True, True)]


def outline(geo, fill, line):
    tag, attrs = geo
    if tag == "line":
        return f"<line {attrs} {paint(None, line)}/>" if line else ""
    if (fill is None or fill[0] != "color") and not line:
        return ""
    if tag == "paths":
        return "".join(f"<path {d} {paint(fill if filled else None, line if stroked else None)}/>" for d, filled, stroked in attrs
                       if (filled and fill and fill[0] == "color") or (stroked and line))
    return f"<{tag} {attrs} {paint(fill, line)}/>"


def picture(ref, box, src_rect=None):
    x, y, w, h = box[:4]
    if not ref:
        return placeholder_box(box, "Picture")
    l, t, r, b = ((num(src_rect.getAttribute(k)) / 100000 for k in ("l", "t", "r", "b")) if src_rect is not None
                  else (0, 0, 0, 0))
    if any((l, t, r, b)):
        fw, fh = w / max(1 - l - r, 0.01), h / max(1 - t - b, 0.01)
        return (f'<svg x="{x:.2f}" y="{y:.2f}" width="{w:.2f}" height="{h:.2f}" viewBox="0 0 {w:.2f} {h:.2f}" preserveAspectRatio="none">'
                f'<image href="{ref}" x="{-l * fw:.2f}" y="{-t * fh:.2f}" width="{fw:.2f}" height="{fh:.2f}" preserveAspectRatio="none"/></svg>')
    return f'<image href="{ref}" x="{x:.2f}" y="{y:.2f}" width="{w:.2f}" height="{h:.2f}" preserveAspectRatio="none"/>'


def placeholder_box(box, label):
    x, y, w, h = box[:4]
    size = max(min(h * 0.18, w * 0.12, 16), 5)
    return (f'<rect x="{x:.2f}" y="{y:.2f}" width="{w:.2f}" height="{h:.2f}" fill="#e3f6f9" stroke="#62848c" stroke-width="0.75" stroke-dasharray="4 3"/>'
            f'<text x="{x + w / 2:.2f}" y="{y + h / 2:.2f}" font-size="{size:.1f}" fill="#62848c" text-anchor="middle" '
            f'dominant-baseline="middle" font-family="Figtree, Segoe UI, sans-serif">{esc(label)}</text>')


def text_box(body, box, bodies, inherited, ctx, major, base_color):
    #a txBody laid out in its box: insets, anchoring, wrapping and autofit come from the shape and what it inherits
    attrs = {}
    for b in bodies: #lowest priority first
        pr = find(b, NS_A, "bodyPr") if b is not None else None
        if pr is not None:
            attrs.update(pr.attributes.items())
            fit = find(pr, NS_A, "normAutofit")
            if fit is not None:
                attrs["fontScale"] = fit.getAttribute("fontScale") or "100000"
            elif find(pr, NS_A, "noAutofit") is not None or find(pr, NS_A, "spAutoFit") is not None:
                attrs.pop("fontScale", None)
    inner = text_html(body, inherited, find(body, NS_A, "lstStyle"), ctx, major, base_color,
                      num(attrs.get("fontScale"), 100000) / 100000)
    if "<span" not in inner:
        return ""
    x, y, w, h = box[:4]
    l, t, r, b = (pt(attrs.get(k), d) for k, d in (("lIns", 7.2), ("tIns", 3.6), ("rIns", 7.2), ("bIns", 3.6)))
    wrap = "white-space:nowrap;" if attrs.get("wrap") == "none" else "overflow-wrap:break-word;"
    fit = ' data-fit="shrink"' if "fontScale" in attrs else "" #PowerPoint shrinks this text to fit the box
    return (f'<foreignObject x="{x:.2f}" y="{y:.2f}" width="{max(w, 1):.2f}" height="{max(h, 1):.2f}" overflow="visible">'
            f'<div xmlns="http://www.w3.org/1999/xhtml" class="tx"{fit} style="box-sizing:border-box;width:100%;height:100%;display:flex;'
            f'flex-direction:column;justify-content:{ANCHOR.get(attrs.get("anchor"), "flex-start")};'
            f'padding:{t:.1f}px {r:.1f}px {b:.1f}px {l:.1f}px;{wrap}color:#000;unicode-bidi:plaintext">{inner}</div></foreignObject>')


FILLS = ("noFill", "solidFill", "gradFill", "blipFill", "pattFill")


def cell_border(tc_pr, side, ctx, styled):
    ln = find(tc_pr, NS_A, f"ln{side}")
    if ln is None or (find(ln, NS_A, "solidFill") is None and find(ln, NS_A, "noFill") is None):
        return "1px solid #fff" if styled else "none"
    got = color_in(find(ln, NS_A, "solidFill"), ctx.theme)
    return f"{max(pt(ln.getAttribute('w'), 1), 0.5):.2f}px solid {got[0]}" if got else "none"


def table(tbl, box, ctx):
    theme = ctx.theme
    pr = find(tbl, NS_A, "tblPr")
    first_row = pr is not None and pr.getAttribute("firstRow") == "1"
    banded = pr is not None and pr.getAttribute("bandRow") == "1"
    accent = rgb_hex(hex_rgb(theme.scheme("accent1")))
    styled = find(pr, NS_A, "tableStyleId") is not None #the default table style: tinted rows, darker bands, white grid
    cols = [pt(g.getAttribute("w")) for g in sp.children(find(tbl, NS_A, "tblGrid"), NS_A, "gridCol")]
    rows = []
    for r, tr in enumerate(sp.children(tbl, NS_A, "tr")):
        cells = []
        for tc in sp.children(tr, NS_A, "tc"):
            if tc.getAttribute("hMerge") == "1" or tc.getAttribute("vMerge") == "1":
                continue
            tc_pr = find(tc, NS_A, "tcPr")
            fill = fill_of(tc_pr, None, ctx, ctx.part) if tc_pr is not None else None
            own = tc_pr is not None and any(c.localName in FILLS for c in sp.children(tc_pr, NS_A)) #the cell's own fill, "none" included
            header = first_row and r == 0
            band = banded and r % 2 == (1 if first_row else 0)
            bg = (fill[1] if fill and fill[0] == "color" else "transparent" if own else accent if header
                  else theme.tint(accent, 0.75) if band else theme.tint(accent, 0.88) if styled else "transparent")
            color = (rgb_hex(hex_rgb(theme.scheme("lt1"))), 1.0) if header and not own else None
            sides = ";".join(f"border-{css}:{cell_border(tc_pr, side, ctx, styled)}" for side, css in
                             (("L", "left"), ("R", "right"), ("T", "top"), ("B", "bottom")))
            pad = " ".join(f"{pt(tc_pr.getAttribute(k) if tc_pr is not None else None, d):.1f}px"
                           for k, d in (("marT", 3.6), ("marR", 7.2), ("marB", 3.6), ("marL", 7.2)))
            valign = {"ctr": "middle", "b": "bottom"}.get(tc_pr.getAttribute("anchor") if tc_pr is not None else "", "top")
            body = find(tc, NS_A, "txBody")
            inner = text_html(body, [ctx.deck.default_style, ctx.text_styles["other"]], find(body, NS_A, "lstStyle"),
                              ctx, False, color) if body is not None else ""
            span = "".join(f' {a}="{int(num(tc.getAttribute(b)))}"' for a, b in (("colspan", "gridSpan"), ("rowspan", "rowSpan"))
                           if tc.getAttribute(b))
            weight = "font-weight:700;" if header else ""
            cells.append(f'<td{span} style="background:{bg};{weight}{sides};padding:{pad};vertical-align:{valign}">{inner}</td>')
        rows.append(f'<tr style="height:{pt(tr.getAttribute("h")):.1f}px">{"".join(cells)}</tr>')
    x, y, w, h = box[:4]
    return (f'<foreignObject x="{x:.2f}" y="{y:.2f}" width="{max(w, sum(cols)):.2f}" height="{max(h, 1):.2f}" overflow="visible">'
            f'<table xmlns="http://www.w3.org/1999/xhtml" style="table-layout:fixed;border-collapse:collapse;width:{sum(cols) or w:.1f}px">'
            f'<colgroup>{"".join(f"<col style=width:{c:.1f}px>" for c in cols)}</colgroup>{"".join(rows)}</table></foreignObject>')


class Ctx:
    def __init__(self, slide, part):
        self.deck, self.theme, self.text_styles, self.part, self.slide = slide.deck, slide.theme, slide.text_styles, part, slide


def draw_shape(el, ctx, layer):
    #one element of a shape tree as SVG; layer is "master", "layout" or "slide" (master and layout placeholders are skipped)
    ln = el.localName
    if el.namespaceURI != NS_P:
        return ""
    if ln == "grpSp":
        x = sp.xfrm_of(el)
        off, ext, choff, chext = (find(x, NS_A, k) for k in ("off", "ext", "chOff", "chExt"))
        inner = "".join(draw_shape(c, ctx, layer) for c in sp.children(el, NS_P))
        if None in (off, ext, choff, chext):
            return f"<g>{inner}</g>"
        sx = num(ext.getAttribute("cx")) / (num(chext.getAttribute("cx")) or 1)
        sy = num(ext.getAttribute("cy")) / (num(chext.getAttribute("cy")) or 1)
        return (f'<g transform="translate({pt(off.getAttribute("x")):.2f} {pt(off.getAttribute("y")):.2f}) scale({sx:.4f} {sy:.4f}) '
                f'translate({-pt(choff.getAttribute("x")):.2f} {-pt(choff.getAttribute("y")):.2f})">{inner}</g>')
    if ln not in ("sp", "pic", "graphicFrame", "cxnSp"):
        return ""
    ph = ph_of(el)
    if ph is not None and layer != "slide":
        return "" #prompts on layouts and the master don't show on slides
    lay, mas = ctx.slide.inherited(ph) if ph is not None else (None, None)
    box = xfrm_box(el, (lay, mas))
    if box is None:
        return ""
    sp_pr = find(el, NS_P, "spPr")
    style = find(el, NS_P, "style")
    out = ""
    if ln == "pic":
        info = image_fill(find(el, NS_P, "blipFill"), ctx, ctx.part)
        geo = geometry(sp_pr, box)
        out = (image_svg(info, box, geo, ctx) if info else picture(None, box)) + outline(geo, None, line_of(sp_pr, style, ctx))
    elif ln == "graphicFrame":
        data = el.getElementsByTagNameNS(NS_A, "graphicData")
        uri = data[0].getAttribute("uri") if data else ""
        tbl = el.getElementsByTagNameNS(NS_A, "tbl")
        if tbl:
            out = table(tbl[0], box, ctx)
        else:
            chart = el.getElementsByTagNameNS(NS_C, "chart")
            part = ctx.deck.target(ctx.part, chart[0].getAttributeNS(NS_R, "id")) if chart else None
            drawn = chart_svg(ctx.deck.root(part), box, ctx.theme) if part in ctx.deck.names else ""
            label = "Chart" if "chart" in uri else "SmartArt" if uri.endswith("/diagram") else "Embedded object"
            #an embedded object (Excel, think-cell...) keeps a picture of itself: show that
            preview = next((image_fill(find(pic, NS_P, "blipFill"), ctx, ctx.part) for pic in el.getElementsByTagNameNS(NS_P, "pic")), None)
            if not drawn and preview:
                drawn = image_svg(preview, box, ("rect", f'x="{box[0]:.2f}" y="{box[1]:.2f}" width="{box[2]:.2f}" height="{box[3]:.2f}"'), ctx)
            #a tiny object is a hidden marker some add-ins leave on slides: nothing to show
            out = drawn or ("" if min(box[2], box[3]) < 6 else placeholder_box(box, label))
    else:
        fill = fill_of(sp_pr, style, ctx, ctx.part)
        if fill is None and ph is not None:
            for inh in (lay, mas):
                if inh is not None and find(inh, NS_P, "spPr") is not None:
                    fill = fill_of(find(inh, NS_P, "spPr"), find(inh, NS_P, "style"), ctx, ctx.part)
                    if fill:
                        break
        geo = geometry(sp_pr, box)
        if fill and fill[0] == "image":
            out = image_svg(fill[1], box, geo, ctx)
        out += outline(geo, fill, line_of(sp_pr, style, ctx))
        body = find(el, NS_P, "txBody")
        if body is not None:
            kind = style_of(ph)
            #list styles, lowest priority first: the master's text styles (or the deck's default text style for
            #shapes that aren't placeholders), then what the master and layout placeholders add
            base = [ctx.text_styles.get(kind)] if ph is not None else [ctx.deck.default_style, ctx.text_styles["other"]]
            inherited_bodies = [find(m, NS_P, "txBody") if m is not None else None for m in (mas, lay)]
            inherited = base + [find(b, NS_A, "lstStyle") if b is not None else None for b in inherited_bodies]
            base_color = color_in(find(style, NS_A, "fontRef"), ctx.theme)
            out += text_box(body, box, inherited_bodies + [body], inherited, ctx, kind == "title", base_color)
    rot = box[4]
    if rot:
        x, y, w, h = box[:4]
        out = f'<g transform="rotate({rot:.2f} {x + w / 2:.2f} {y + h / 2:.2f})">{out}</g>'
    return out


#---- charts, drawn from the values cached in the chart part (what PowerPoint shows until the data is edited)
def cached(el):
    #[(idx, text)] of the first strCache, numCache or literal list under el
    for local in ("strCache", "numCache", "strLit", "numLit"):
        c = el.getElementsByTagNameNS(NS_C, local) if el is not None else []
        if c:
            pts = []
            for p in sp.children(c[0], NS_C, "pt"):
                v = find(p, NS_C, "v")
                pts.append((int(num(p.getAttribute("idx"))), sp.get_text(v) if v is not None else ""))
            return pts
    return []


def flag(el, local, default=False):
    got = find(el, NS_C, local) if el is not None else None
    return default if got is None else got.getAttribute("val") in ("1", "true", "")


def series_of(group, theme, offset):
    out = []
    shared = find(group, NS_C, "dLbls")
    for k, ser in enumerate(sp.children(group, NS_C, "ser")):
        lbls = find(ser, NS_C, "dLbls")
        show = flag(lbls, "showVal", flag(shared, "showVal")) and not flag(lbls, "delete")
        hidden = {int(num(find(d, NS_C, "idx").getAttribute("val"))) for d in sp.children(lbls, NS_C, "dLbl")
                  if find(d, NS_C, "idx") is not None and flag(d, "delete")} if lbls is not None else set()
        name = " ".join(v for _, v in cached(find(ser, NS_C, "tx")))
        cats = dict(cached(find(ser, NS_C, "cat")))
        vals = {i: num(v, None) for i, v in cached(find(ser, NS_C, "val"))}
        fill = color_in(find(find(ser, NS_C, "spPr"), NS_A, "solidFill"), theme)
        line = find(find(ser, NS_C, "spPr"), NS_A, "ln")
        if fill is None and line is not None:
            fill = color_in(find(line, NS_A, "solidFill"), theme)
        points = {}
        for dpt in sp.children(ser, NS_C, "dPt"):
            idx = find(dpt, NS_C, "idx")
            got = color_in(find(find(dpt, NS_C, "spPr"), NS_A, "solidFill"), theme)
            if idx is not None and got:
                points[int(num(idx.getAttribute("val")))] = got[0]
        color = fill[0] if fill else rgb_hex(hex_rgb(theme.scheme(f"accent{(offset + k) % 6 + 1}")))
        out.append({"name": name, "cats": cats, "vals": vals, "color": color, "points": points,
                    "labels": show, "no_label": hidden})
    return out


def nice_max(v):
    if v <= 0:
        return 1
    mag = 10 ** (len(str(int(v))) - 1)
    return next(m * mag for m in (1, 1.2, 1.5, 2, 2.5, 3, 4, 5, 6, 8, 10) if m * mag >= v)


def fmt(v):
    return f"{v:,.0f}" if abs(v) >= 100 or v == int(v) else f"{v:,.1f}"


def chart_svg(root, box, theme):
    #column, bar, line, area, pie and doughnut charts; other kinds return "" and show as a labeled box
    if root is None:
        return ""
    plot = root.getElementsByTagNameNS(NS_C, "plotArea")
    groups = [g for g in sp.children(plot[0], NS_C) if g.localName.endswith("Chart")] if plot else []
    if not groups:
        return ""
    kinds = {"barChart", "bar3DChart", "lineChart", "line3DChart", "areaChart", "area3DChart", "pieChart",
             "pie3DChart", "doughnutChart"}
    series, kind = [], groups[0].localName
    gap_el = find(groups[0], NS_C, "gapWidth")
    gap = num(gap_el.getAttribute("val"), 150) if gap_el is not None else 150
    val_ax = plot[0].getElementsByTagNameNS(NS_C, "valAx")
    axis_shown = not (val_ax and flag(val_ax[0], "delete"))
    grid = bool(val_ax) and find(val_ax[0], NS_C, "majorGridlines") is not None
    for g in groups:
        if g.localName not in kinds:
            return ""
        series += [dict(s, kind=g.localName, horizontal=find(g, NS_C, "barDir") is not None
                        and find(g, NS_C, "barDir").getAttribute("val") == "bar",
                        stacked=find(g, NS_C, "grouping") is not None
                        and find(g, NS_C, "grouping").getAttribute("val") in ("stacked", "percentStacked"))
                   for s in series_of(g, theme, len(series))]
    if not series:
        return ""
    x, y, w, h = box[:4]
    fs = max(min(h * 0.045, 12), 6)
    out = [f'<g font-family="Figtree, Segoe UI, sans-serif" font-size="{fs:.1f}" fill="#595959">']
    title = root.getElementsByTagNameNS(NS_C, "title")
    deleted = root.getElementsByTagNameNS(NS_C, "autoTitleDeleted")
    text = " ".join(sp.get_text(t) for t in title[0].getElementsByTagNameNS(NS_A, "t")) if title else ""
    if not text and title is not None and len(series) == 1 and not (deleted and deleted[0].getAttribute("val") == "1"):
        text = series[0]["name"]
    top = y + h * 0.04
    if text:
        out.append(f'<text x="{x + w / 2:.2f}" y="{top + fs * 1.2:.2f}" text-anchor="middle" font-weight="700" '
                   f'font-size="{fs * 1.2:.1f}" fill="#404040">{esc(INVISIBLE.sub("", text))}</text>')
        top += fs * 2.2
    cats = max((max(s["cats"]) + 1 if s["cats"] else 0 for s in series), default=0)
    count = max(cats, max((max(s["vals"]) + 1 if s["vals"] else 0 for s in series), default=0))
    labels = next((s["cats"] for s in series if s["cats"]), {})
    if kind in ("pieChart", "pie3DChart", "doughnutChart"):
        s0 = series[0]
        vals = [max(s0["vals"].get(i) or 0, 0) for i in range(count)]
        total = sum(vals) or 1
        r = min(w * 0.4, (y + h - top) * 0.45)
        cx, cy, a = x + w / 2, top + (y + h - top) / 2, -90.0
        for i, v in enumerate(vals):
            if not v:
                continue
            sweep = v / total * 360
            color = s0["points"].get(i) or rgb_hex(hex_rgb(theme.scheme(f"accent{i % 6 + 1}")))
            if sweep >= 359.99:
                out.append(f'<circle cx="{cx:.2f}" cy="{cy:.2f}" r="{r:.2f}" fill="{color}"/>')
            else:
                p1 = (cx + r * math.cos(math.radians(a)), cy + r * math.sin(math.radians(a)))
                p2 = (cx + r * math.cos(math.radians(a + sweep)), cy + r * math.sin(math.radians(a + sweep)))
                out.append(f'<path d="M{cx:.2f},{cy:.2f} L{p1[0]:.2f},{p1[1]:.2f} A{r:.2f},{r:.2f} 0 {int(sweep > 180)} 1 '
                           f'{p2[0]:.2f},{p2[1]:.2f} Z" fill="{color}" stroke="#fff" stroke-width="0.75"/>')
            a += sweep
        if kind == "doughnutChart":
            out.append(f'<circle cx="{cx:.2f}" cy="{cy:.2f}" r="{r * 0.5:.2f}" fill="#fff"/>')
        out.append("</g>")
        return "".join(out)
    horizontal = series[0]["horizontal"]
    stacked = any(s["stacked"] for s in series)
    totals = [sum(max(s["vals"].get(i) or 0, 0) for s in series) for i in range(count)]
    high = max(totals if stacked else [v or 0 for s in series for v in s["vals"].values()] or [0])
    low = min([0] + [v or 0 for s in series for v in s["vals"].values()])
    high = nice_max(high)
    left, bottom = x + w * (0.22 if horizontal else 0.1), y + h * 0.9
    right, top = x + w * 0.97, top + fs
    pw, ph_ = right - left, bottom - top
    span = (high - low) or 1
    for k in range(5): #gridlines and value labels, where the chart shows them
        v = low + span * k / 4
        if horizontal:
            gx = left + pw * k / 4
            out.append((f'<line x1="{gx:.2f}" y1="{top:.2f}" x2="{gx:.2f}" y2="{bottom:.2f}" stroke="#d9d9d9" stroke-width="0.5"/>' if grid else "")
                       + (f'<text x="{gx:.2f}" y="{bottom + fs * 1.2:.2f}" text-anchor="middle">{fmt(v)}</text>' if axis_shown else ""))
        else:
            gy = bottom - ph_ * k / 4
            out.append((f'<line x1="{left:.2f}" y1="{gy:.2f}" x2="{right:.2f}" y2="{gy:.2f}" stroke="#d9d9d9" stroke-width="0.5"/>' if grid else "")
                       + (f'<text x="{left - fs * 0.4:.2f}" y="{gy + fs * 0.35:.2f}" text-anchor="end">{fmt(v)}</text>' if axis_shown else ""))
    band = (ph_ if horizontal else pw) / max(count, 1)
    scale = lambda v: (v - low) / span
    bars = [s for s in series if s["kind"].startswith("bar")]
    for i in range(count):
        label = INVISIBLE.sub("", labels.get(i, ""))
        if horizontal:
            out.append(f'<text x="{left - fs * 0.4:.2f}" y="{top + band * (i + 0.5) + fs * 0.35:.2f}" text-anchor="end">{esc(label[:24])}</text>')
        else:
            lines, cur = [], ""
            for word in label.split(): #wrapped to the category's width, as PowerPoint does
                if cur and len(cur + " " + word) * fs * 0.48 > band:
                    lines.append(cur); cur = word
                else:
                    cur = f"{cur} {word}".strip()
            lines += [cur] if cur else []
            cx_ = left + band * (i + 0.5)
            out.append(f'<text x="{cx_:.2f}" y="{bottom + fs * 1.3:.2f}" text-anchor="middle">'
                       + "".join(f'<tspan x="{cx_:.2f}" dy="{0 if k == 0 else fs * 1.15:.2f}">{esc(t)}</tspan>' for k, t in enumerate(lines))
                       + "</text>")
        base = 0.0
        for k, s in enumerate(bars):
            v = s["vals"].get(i)
            if v is None:
                continue
            color = s["points"].get(i) or s["color"]
            share = band / (1 + gap / 100) #the bars' share of each category, from the gap width
            if stacked:
                a0, a1, slot, width = base, base + max(v, 0), 0, share
                base = a1
            else:
                a0, a1, slot, width = min(0, v), max(0, v), k, share / max(len(bars), 1)
            start = band * i + (band - share) / 2 + slot * width
            if horizontal:
                bx, by, bw, bh = left + pw * scale(a0), top + start, pw * (scale(a1) - scale(a0)), width
            else:
                bx, by, bw, bh = left + start, bottom - ph_ * scale(a1), width, ph_ * (scale(a1) - scale(a0))
            out.append(f'<rect x="{bx:.2f}" y="{by:.2f}" width="{bw:.2f}" height="{bh:.2f}" fill="{color}"/>')
            if s["labels"] and i not in s["no_label"]:
                r_, g_, b_ = hex_rgb(color) if color.startswith("#") else (0, 0, 0) #channels 0..1
                ink = "#ffffff" if r_ * 0.299 + g_ * 0.587 + b_ * 0.114 < 0.6 else "#404040"
                inside = stacked or bh > fs * 1.6
                ty = by + bh / 2 + fs * 0.35 if inside or horizontal else by - fs * 0.4
                out.append(f'<text x="{bx + bw / 2:.2f}" y="{ty:.2f}" text-anchor="middle" fill="{ink if inside else "#404040"}">{fmt(v)}</text>')
    for s in series:
        if s["kind"].startswith(("line", "area")):
            pts = [(left + band * (i + 0.5), bottom - ph_ * scale(s["vals"][i])) for i in range(count) if s["vals"].get(i) is not None]
            if not pts:
                continue
            path = " ".join(f"{px:.2f},{py:.2f}" for px, py in pts)
            if s["kind"].startswith("area"):
                out.append(f'<polygon points="{pts[0][0]:.2f},{bottom:.2f} {path} {pts[-1][0]:.2f},{bottom:.2f}" fill="{s["color"]}" fill-opacity="0.85"/>')
            else:
                out.append(f'<polyline points="{path}" fill="none" stroke="{s["color"]}" stroke-width="{max(fs * 0.2, 1):.2f}"/>')
    axis = (f'<line x1="{left:.2f}" y1="{top:.2f}" x2="{left:.2f}" y2="{bottom:.2f}" stroke="#bfbfbf" stroke-width="0.75"/>' if horizontal
            else f'<line x1="{left:.2f}" y1="{bottom - ph_ * scale(0):.2f}" x2="{right:.2f}" y2="{bottom - ph_ * scale(0):.2f}" stroke="#bfbfbf" stroke-width="0.75"/>')
    out.append(axis + "</g>")
    return "".join(out)


def background(slide):
    for root, part in ((slide.root, slide.part), (slide.layout, slide.layout_part), (slide.master, slide.master_part)):
        bg = find(find(root, NS_P, "cSld"), NS_P, "bg")
        if bg is None:
            continue
        ctx = Ctx(slide, part)
        pr, ref = find(bg, NS_P, "bgPr"), find(bg, NS_P, "bgRef")
        if pr is not None:
            return fill_of(pr, None, ctx, part)
        if ref is not None:
            got = color_in(ref, slide.theme)
            return ("color", *got) if got else None
    return ("color", "#ffffff", 1.0)


def tree(root):
    return [c for c in sp.children(find(find(root, NS_P, "cSld"), NS_P, "spTree") or root, NS_P)
            if c.localName not in ("nvGrpSpPr", "grpSpPr")] if root is not None else []


def draw_slide(deck, part):
    slide = Slide(deck, part)
    w, h = deck.w, deck.h
    bg = background(slide)
    out = [f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w:.2f} {h:.2f}" preserveAspectRatio="xMidYMid meet">'
           f'<rect width="{w:.2f}" height="{h:.2f}" fill="#ffffff"/>']
    if bg and bg[0] == "color":
        out.append(f'<rect width="{w:.2f}" height="{h:.2f}" fill="{bg[1]}"/>')
    elif bg and bg[0] == "image":
        alpha = f' opacity="{bg[1]["alpha"]:.2f}"' if bg[1]["alpha"] < 1 else ""
        out.append(f'<image href="{bg[1]["ref"]}" width="{w:.2f}" height="{h:.2f}" preserveAspectRatio="xMidYMid slice"{alpha}/>')
    show_master = (slide.root.getAttribute("showMasterSp") != "0"
                   and (slide.layout is None or slide.layout.getAttribute("showMasterSp") != "0"))
    layers = ([(slide.master, slide.master_part, "master")] if show_master else []) + \
             [(slide.layout, slide.layout_part, "layout"), (slide.root, part, "slide")]
    for root, rpart, layer in layers:
        ctx = Ctx(slide, rpart)
        for el in tree(root):
            try:
                out.append(draw_shape(el, ctx, layer))
            except Exception: #one odd shape never hides the rest of the slide
                continue
    out.append("</svg>")
    return "".join(out)


def failed_slide(deck):
    return (f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {deck.w:.2f} {deck.h:.2f}">'
            f'<rect width="100%" height="100%" fill="#f4f6f6"/>{placeholder_box((0, 0, deck.w, deck.h), "No preview for this slide")}</svg>')


def render_deck(data, limit=MAX_SLIDES):
    deck = Deck(data)
    slides = []
    for n, part in enumerate(deck.slides[:limit], 1):
        try:
            svg = draw_slide(deck, part)
        except Exception:
            svg = failed_slide(deck)
        slides.append({"n": n, "svg": svg, "hidden": deck.root(part).getAttribute("show") == "0"})
    return {"slides": slides, "images": deck.images, "more": max(len(deck.slides) - limit, 0),
            "ratio": deck.w / deck.h if deck.h else 16 / 9}
