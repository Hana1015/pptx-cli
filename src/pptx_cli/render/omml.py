"""Lightweight OOXML Math (OMML) -> native HTML5 MathML converter.

Zero external JS or KaTeX dependencies — Chromium renders ``<math>`` natively.
"""

from __future__ import annotations

import html

from lxml import etree

from pptx_cli.package import local_name


def _esc(s: str) -> str:
    return html.escape(s, quote=True)


def _child(el: etree._Element, name: str) -> etree._Element | None:
    for ch in el:
        if local_name(ch.tag) == name:
            return ch
    return None


def _children(el: etree._Element, name: str) -> list[etree._Element]:
    return [ch for ch in el if local_name(ch.tag) == name]


def _extract_font_size(el: etree._Element) -> float | None:
    for node in el.iter():
        if local_name(node.tag) == "rPr" and "sz" in node.attrib:
            try:
                return float(node.attrib["sz"]) / 100.0
            except ValueError:
                pass
    return None


def _convert_run_text(txt: str) -> str:
    if not txt:
        return ""
    stripped = txt.strip()
    if not stripped:
        return f"<mtext>{_esc(txt)}</mtext>"
    # Classify single token heuristically into mn / mo / mi / mtext
    if all(c.isdigit() or c == "." for c in stripped):
        return f"<mn>{_esc(stripped)}</mn>"
    if stripped in "+-−=≠≈≤≥<>×÷·±∓/()[]{},;:!|^~∞∑∏∫√∂":
        return f"<mo>{_esc(stripped)}</mo>"
    if len(stripped) == 1 and stripped.isalpha():
        return f"<mi>{_esc(stripped)}</mi>"
    # Mixed operators/letters inside one OMML run: split lightly
    parts: list[str] = []
    buf = ""
    for ch in txt:
        if ch in "+-−=≠≈≤≥<>×÷·±∓()[]{},;:/":
            if buf:
                parts.append(_convert_atom(buf))
                buf = ""
            parts.append(f"<mo>{_esc(ch)}</mo>")
        elif ch.isspace():
            if buf:
                parts.append(_convert_atom(buf))
                buf = ""
        else:
            buf += ch
    if buf:
        parts.append(_convert_atom(buf))
    return "".join(parts)


def _convert_atom(tok: str) -> str:
    if all(c.isdigit() or c == "." for c in tok):
        return f"<mn>{_esc(tok)}</mn>"
    if len(tok) == 1:
        return f"<mi>{_esc(tok)}</mi>"
    return f"<mi mathvariant=\"normal\">{_esc(tok)}</mi>"


def _conv_children(el: etree._Element | None) -> str:
    if el is None:
        return "<mrow/>"
    return "".join(_conv(ch) for ch in el)


def _conv(el: etree._Element) -> str:
    tag = local_name(el.tag)
    if tag in ("oMath", "oMathPara", "e", "box", "borderBox", "groupChr", "phant"):
        return _conv_children(el)
    if tag in ("rPr", "ctrlPr", "dPr", "fPr", "sSubPr", "sSupPr", "sSubSupPr", "radPr", "naryPr", "accPr", "barPr", "mPr"):
        return ""
    if tag == "r":
        t = _child(el, "t")
        if t is not None and t.text:
            return _convert_run_text(t.text)
        return ""
    if tag == "t":
        return _convert_run_text(el.text or "")
    if tag == "f":
        fpr = _child(el, "fPr")
        ftype = "bar"
        if fpr is not None:
            ft = _child(fpr, "type")
            if ft is not None and ft.get("val"):
                ftype = ft.get("val", "bar")
        num = _conv_children(_child(el, "num"))
        den = _conv_children(_child(el, "den"))
        if ftype in ("lin", "skw"):
            return f"<mrow><mrow>{num}</mrow><mo>/</mo><mrow>{den}</mrow></mrow>"
        if ftype == "noBar":
            return f'<mfrac linethickness="0"><mrow>{num}</mrow><mrow>{den}</mrow></mfrac>'
        return f"<mfrac><mrow>{num}</mrow><mrow>{den}</mrow></mfrac>"
    if tag == "sSub":
        e = _conv_children(_child(el, "e"))
        sub = _conv_children(_child(el, "sub"))
        return f"<msub><mrow>{e}</mrow><mrow>{sub}</mrow></msub>"
    if tag == "sSup":
        e = _conv_children(_child(el, "e"))
        sup = _conv_children(_child(el, "sup"))
        return f"<msup><mrow>{e}</mrow><mrow>{sup}</mrow></msup>"
    if tag == "sSubSup":
        e = _conv_children(_child(el, "e"))
        sub = _conv_children(_child(el, "sub"))
        sup = _conv_children(_child(el, "sup"))
        return f"<msubsup><mrow>{e}</mrow><mrow>{sub}</mrow><mrow>{sup}</mrow></msubsup>"
    if tag == "d":
        dpr = _child(el, "dPr")
        beg = "("
        end = ")"
        sep = ","
        if dpr is not None:
            bc = _child(dpr, "begChr")
            ec = _child(dpr, "endChr")
            sc = _child(dpr, "sepChr")
            if bc is not None and "val" in bc.attrib:
                beg = bc.attrib["val"]
            if ec is not None and "val" in ec.attrib:
                end = ec.attrib["val"]
            if sc is not None and "val" in sc.attrib:
                sep = sc.attrib["val"]
        es = _children(el, "e")
        body = f"<mo>{_esc(sep)}</mo>".join(f"<mrow>{_conv_children(e)}</mrow>" for e in es)
        beg_m = f"<mo>{_esc(beg)}</mo>" if beg else ""
        end_m = f"<mo>{_esc(end)}</mo>" if end else ""
        return f"<mrow>{beg_m}{body}{end_m}</mrow>"
    if tag == "rad":
        rpr = _child(el, "radPr")
        deg_hide = False
        if rpr is not None:
            dh = _child(rpr, "degHide")
            if dh is not None and dh.get("val") in ("1", "true", "on"):
                deg_hide = True
        e = _conv_children(_child(el, "e"))
        deg = _child(el, "deg")
        if deg_hide or deg is None or len(deg) == 0:
            return f"<msqrt><mrow>{e}</mrow></msqrt>"
        return f"<mroot><mrow>{e}</mrow><mrow>{_conv_children(deg)}</mrow></mroot>"
    if tag == "nary":
        npr = _child(el, "naryPr")
        chr_val = "∫"
        if npr is not None:
            c = _child(npr, "chr")
            if c is not None and c.get("val"):
                chr_val = c.get("val", "∫")
        sub = _child(el, "sub")
        sup = _child(el, "sup")
        e = _conv_children(_child(el, "e"))
        op = f"<mo>{_esc(chr_val)}</mo>"
        has_sub = sub is not None and len(sub) > 0
        has_sup = sup is not None and len(sup) > 0
        if has_sub and has_sup:
            nary = f"<munderover>{op}<mrow>{_conv_children(sub)}</mrow><mrow>{_conv_children(sup)}</mrow></munderover>"
        elif has_sub:
            nary = f"<munder>{op}<mrow>{_conv_children(sub)}</mrow></munder>"
        elif has_sup:
            nary = f"<mover>{op}<mrow>{_conv_children(sup)}</mrow></mover>"
        else:
            nary = op
        return f"<mrow>{nary}{e}</mrow>"
    if tag == "acc":
        apr = _child(el, "accPr")
        chr_val = "\u0302"
        if apr is not None:
            c = _child(apr, "chr")
            if c is not None and c.get("val"):
                chr_val = c.get("val", "\u0302")
        e = _conv_children(_child(el, "e"))
        return f"<mover><mrow>{e}</mrow><mo>{_esc(chr_val)}</mo></mover>"
    if tag == "bar":
        bpr = _child(el, "barPr")
        pos = "top"
        if bpr is not None:
            p = _child(bpr, "pos")
            if p is not None and p.get("val") == "bot":
                pos = "bot"
        e = _conv_children(_child(el, "e"))
        bar_tag = "munder" if pos == "bot" else "mover"
        return f"<{bar_tag}><mrow>{e}</mrow><mo>\u00af</mo></{bar_tag}>"
    if tag == "limLow":
        return f"<munder><mrow>{_conv_children(_child(el, 'e'))}</mrow><mrow>{_conv_children(_child(el, 'lim'))}</mrow></munder>"
    if tag == "limUpp":
        return f"<mover><mrow>{_conv_children(_child(el, 'e'))}</mrow><mrow>{_conv_children(_child(el, 'lim'))}</mrow></mover>"
    if tag == "func":
        fname = _conv_children(_child(el, "fName"))
        e = _conv_children(_child(el, "e"))
        return f"<mrow>{fname}<mo>&#x2061;</mo>{e}</mrow>"
    if tag == "m" and ("officeDocument/2006/math" in el.tag or _children(el, "mr")):
        rows_html: list[str] = []
        for mr in _children(el, "mr"):
            cells = "".join(f"<mtd><mrow>{_conv_children(ce)}</mrow></mtd>" for ce in _children(mr, "e"))
            rows_html.append(f"<mtr>{cells}</mtr>")
        return f"<mtable>{''.join(rows_html)}</mtable>"
    if tag == "eqArr":
        rows_html = [f"<mtr><mtd><mrow>{_conv_children(ce)}</mrow></mtd></mtr>" for ce in _children(el, "e")]
        return f"<mtable>{''.join(rows_html)}</mtable>"
    return _conv_children(el)


def omml_to_html(elem: etree._Element, *, default_sz_pt: float | None = None, color_css: str | None = None) -> str:
    """Convert an ``<a14:m>``, ``<m:oMathPara>``, or ``<m:oMath>`` element into inline MathML HTML."""
    inner = _conv(elem)
    if not inner:
        return ""
    sz = _extract_font_size(elem) or default_sz_pt
    styles = ["vertical-align:middle", "font-family:'Cambria Math','STIX Two Math',serif"]
    if sz is not None:
        styles.append(f"font-size:{sz:.2f}pt")
    if color_css:
        styles.append(f"color:{color_css}")
    return f'<math xmlns="http://www.w3.org/1998/Math/MathML" style="{";".join(styles)};">{inner}</math>'
