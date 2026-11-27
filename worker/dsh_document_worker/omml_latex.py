from __future__ import annotations

import re
import unicodedata
from xml.etree import ElementTree as StdET

from defusedxml import ElementTree as ET
from .latex_readability import normalize_latex, script_base, root_index, math_fence
from .symbol_maps import decode_symbol, canonical_symbol_font, symbol_marker
from .word_context import properties as word_properties, resolve_character_font

VERSION = "omml-latex-v4"
M_NAMES = {"http://schemas.openxmlformats.org/officeDocument/2006/math",
           "http://purl.oclc.org/ooxml/officeDocument/math"}
W_NAMES = {"http://schemas.openxmlformats.org/wordprocessingml/2006/main",
           "http://purl.oclc.org/ooxml/wordprocessingml/main"}
W14_NAME = "http://schemas.microsoft.com/office/word/2010/wordml"

SYMBOLS = dict(zip("αβγδεζηθικλμνξοπρστυφχψω", ["alpha", "beta", "gamma", "delta", "epsilon", "zeta", "eta", "theta", "iota", "kappa", "lambda", "mu", "nu", "xi", "omicron", "pi", "rho", "sigma", "tau", "upsilon", "varphi", "chi", "psi", "omega"]))
SYMBOLS.update(dict(zip("ΓΔΘΛΞΠΣΥΦΨΩ", ["Gamma", "Delta", "Theta", "Lambda", "Xi", "Pi", "Sigma", "Upsilon", "Phi", "Psi", "Omega"])))
SYMBOLS.pop("ο")
SYMBOLS["ε"] = "varepsilon"
SYMBOLS.update({"ϵ": "epsilon", "ϑ": "vartheta", "ϕ": "phi", "ϖ": "varpi", "ϱ": "varrho", "ς": "varsigma",
    "∑": "sum", "∏": "prod", "∐": "coprod", "∫": "int", "∬": "iint", "∭": "iiint", "∮": "oint",
    "⋃": "bigcup", "⋂": "bigcap", "⋁": "bigvee", "⋀": "bigwedge", "⨁": "bigoplus", "⨂": "bigotimes",
    "±": "pm", "∓": "mp", "×": "times", "÷": "div", "⋅": "cdot", "·": "cdot", "∗": "ast",
    "≤": "leq", "≥": "geq", "≠": "neq", "≈": "approx", "≅": "cong", "≡": "equiv", "∝": "propto",
    "∈": "in", "∉": "notin", "∋": "ni", "⊂": "subset", "⊃": "supset", "⊆": "subseteq", "⊇": "supseteq",
    "∪": "cup", "∩": "cap", "∅": "emptyset", "∀": "forall", "∃": "exists", "¬": "neg", "∧": "wedge", "∨": "vee",
    "⊕": "oplus", "⊗": "otimes", "⊥": "perp", "∥": "parallel", "∣": "mid", "∞": "infty", "∂": "partial", "∇": "nabla",
    "→": "to", "←": "leftarrow", "↔": "leftrightarrow", "⇒": "Rightarrow", "⇐": "Leftarrow", "⇔": "Leftrightarrow",
    "↦": "mapsto", "↑": "uparrow", "↓": "downarrow", "…": "ldots", "⋯": "cdots", "⋮": "vdots", "⋱": "ddots",
    "ℵ": "aleph", "ℏ": "hbar", "ℓ": "ell", "ℜ": "Re", "ℑ": "Im", "∠": "angle", "°": "circ"})
LETTERS = {"ℂ": ("mathbb", "C"), "ℍ": ("mathbb", "H"), "ℕ": ("mathbb", "N"), "ℙ": ("mathbb", "P"), "ℚ": ("mathbb", "Q"), "ℝ": ("mathbb", "R"), "ℤ": ("mathbb", "Z"), "ℬ": ("mathcal", "B"), "ℰ": ("mathcal", "E"), "ℱ": ("mathcal", "F"), "ℋ": ("mathcal", "H"), "ℐ": ("mathcal", "I"), "ℒ": ("mathcal", "L"), "ℳ": ("mathcal", "M"), "ℛ": ("mathcal", "R")}
SYMBOLS.pop("°")
PLANCK_ITALIC_H = "ℎ"
MATH_ALPHANUMERIC_FAMILIES = (("DOUBLE-STRUCK", "mathbb"), ("FRAKTUR", "mathfrak"), ("SCRIPT", "mathcal"),
                              ("MONOSPACE", "mathtt"), ("SANS-SERIF", "mathsf"))
FUNCTIONS = set("sin cos tan cot sec csc sinh cosh tanh coth arcsin arccos arctan log ln exp lim limsup liminf max min sup inf det gcd ker dim arg deg hom Pr".split())
ACCENTS = {"̂": "widehat", "^": "widehat", "̃": "widetilde", "~": "widetilde", "̄": "overline", "¯": "overline", "⃗": "vec", "→": "overrightarrow", "⃖": "overleftarrow", "⃡": "overleftrightarrow", "̇": "dot", "̈": "ddot", "̆": "breve", "̌": "check", "́": "acute", "̀": "grave"}
ACCENTS["\u0305"] = "overline"
NARY = {char: SYMBOLS[char] for char in "∑∏∐∫∬∭∮⋃⋂⋁⋀⨁⨂"}
NARY.update({"∪": "bigcup", "∩": "bigcap", "∧": "bigwedge", "∨": "bigvee"})
DELIMITERS = {"": ".", "(": "(", ")": ")", "[": "[", "]": "]", "{": r"\{", "}": r"\}", "|": "|", "‖": r"\Vert", "∥": r"\Vert", "⟨": r"\langle", "⟩": r"\rangle", "〈": r"\langle", "〉": r"\rangle", "⌊": r"\lfloor", "⌋": r"\rfloor", "⌈": r"\lceil", "⌉": r"\rceil", "⟦": r"\lbrack", "⟧": r"\rbrack"}
DELIMITERS.pop("⟦")
DELIMITERS.pop("⟧")
DELIMITERS["∣"] = "|"
DELIMITERS.update({"（": "(", "）": ")"})
ESCAPES = {"\\": r"\backslash{}", "{": r"\{", "}": r"\}", "#": r"\#", "$": r"\$", "%": r"\%", "&": r"\&", "_": r"\_", "^": r"\hat{}", "~": r"\sim "}


def _name(tag):
    return tag[1:].split("}", 1) if tag.startswith("{") else ("", tag)


def _pua(char):
    n = ord(char)
    return 0xE000 <= n <= 0xF8FF or 0xF0000 <= n <= 0xFFFFD or 0x100000 <= n <= 0x10FFFD


def _text(text):
    table = {**ESCAPES, "\\": r"\textbackslash{}", "^": r"\textasciicircum{}", "~": r"\textasciitilde{}"}
    return "".join(table.get(c, c) for c in text)


def placeholder(label):
    return r"\text{[OMML " + _text(label) + "]}"


def _alphanumeric_family(name):
    for keyword, command in MATH_ALPHANUMERIC_FAMILIES:
        if keyword in name:
            return command
    return None


def _styled_alphanumeric(c):
    name = unicodedata.name(c)
    base = unicodedata.normalize("NFKD", c)
    value = latex_text(base) if base != c else c
    family = _alphanumeric_family(name)
    bold = "BOLD" in name
    if family is not None:
        value = "\\" + family + "{" + value + "}"
        return r"\boldsymbol{" + value + "}" if bold else value
    if "ITALIC" in name:
        return r"\boldsymbol{" + value + "}" if bold else value
    return r"\mathbf{" + value + "}"


def latex_text(text):
    result, prose = [], []
    def flush():
        if prose:
            result.append(r"\text{" + _text("".join(prose)) + "}")
            prose.clear()
    for c in text or "":
        if _pua(c) or unicodedata.category(c) in {"Cc", "Cs"} and c not in "\n\r\t":
            flush()
            result.append(r"\text{" + symbol_marker(ord(c)) + "}" if _pua(c) else placeholder(f"unresolved U+{ord(c):04X}"))
        elif c in SYMBOLS:
            flush()
            result.append("\\" + SYMBOLS[c] + "{}")
        elif c in LETTERS:
            flush()
            command, letter = LETTERS[c]
            result.append("\\" + command + "{" + letter + "}")
        elif c == PLANCK_ITALIC_H:
            flush()
            result.append("h")
        elif unicodedata.name(c, "").startswith("MATHEMATICAL "):
            flush()
            result.append(_styled_alphanumeric(c))
        elif ord(c) > 127 and unicodedata.category(c).startswith("L") and "GREEK" not in unicodedata.name(c, ""):
            prose.append(c)
        else:
            flush()
            result.append("-" if c == "−" else ESCAPES.get(c, r"\ " if c.isspace() else c))
    flush()
    return "".join(result)


PROPS = {
    "oMathParaPr": {"jc"}, "rPr": {"sty", "scr", "nor", "lit", "aln", "brk"},
    "argPr": {"argSz"}, "fPr": {"type"}, "sSubPr": {"subHide"}, "sSupPr": {"supHide"},
    "sSubSupPr": {"alnScr", "subHide", "supHide"}, "sPrePr": {"subHide", "supHide"}, "radPr": {"degHide"},
    "dPr": {"begChr", "endChr", "sepChr", "grow", "shp"},
    "naryPr": {"chr", "limLoc", "grow", "subHide", "supHide"},
    "limLowPr": set(), "limUppPr": set(), "funcPr": set(), "accPr": {"chr"},
    "barPr": {"pos"}, "groupChrPr": {"chr", "pos", "vertJc"},
    "boxPr": {"opEmu", "noBreak", "diff", "brk", "aln"},
    "borderBoxPr": {"hideTop", "hideBot", "hideLeft", "hideRight", "strikeH", "strikeV", "strikeBLTR", "strikeTLBR"},
    "mPr": {"baseJc", "plcHide", "rSp", "rSpRule", "cGp", "cGpRule", "cSp", "mcs"},
    "mcPr": {"count", "mcJc"}, "eqArrPr": {"baseJc", "maxDist", "objDist", "rSp", "rSpRule"},
    "phantPr": {"show", "transp", "zeroAsc", "zeroDesc", "zeroWid"}, "ctrlPr": set(),
}
BOOLS = set("nor lit aln alnScr degHide grow subHide supHide opEmu noBreak diff plcHide maxDist objDist hideTop hideBot hideLeft hideRight strikeH strikeV strikeBLTR strikeTLBR show transp zeroAsc zeroDesc zeroWid".split())
ENUMS = {"sty": {"p", "b", "i", "bi"}, "scr": {"roman", "script", "fraktur", "double-struck", "sans-serif", "monospace"}, "type": {"bar", "skw", "lin", "noBar"}, "pos": {"top", "bot"}, "vertJc": {"top", "bot"}, "limLoc": {"subSup", "undOvr"}, "shp": {"centered", "match"}}
LAYOUT = set("jc argSz alnScr grow shp vertJc limLoc baseJc plcHide rSp rSpRule cGp cGpRule cSp count mcJc maxDist objDist opEmu noBreak diff lit brk aln transp zeroAsc zeroDesc zeroWid".split())
WORD_PROPS = set("rPr rFonts b bCs i iCs color sz szCs lang spacing position kern highlight vertAlign u shd".split())
WORD_FILL_CHILDREN = {"textFill": {"solidFill"}, "solidFill": {"schemeClr", "srgbClr"}, "schemeClr": set(), "srgbClr": set()}
WORD_SCHEME_COLORS = set("bg1 tx1 bg2 tx2 accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink dk1 lt1 dk2 lt2 phClr".split())
TRANSPARENT = set("oMath oMathPara e num den sub sup deg lim fName".split())
SLOTS = {"f": {"num", "den"}, "sSub": {"e", "sub"}, "sSup": {"e", "sup"}, "sSubSup": {"e", "sub", "sup"}, "sPre": {"e", "sub", "sup"}, "rad": {"e", "deg"}, "d": {"e"}, "nary": {"e", "sub", "sup"}, "limLow": {"e", "lim"}, "limUpp": {"e", "lim"}, "func": {"fName", "e"}, "acc": {"e"}, "bar": {"e"}, "groupChr": {"e"}, "box": {"e"}, "borderBox": {"e"}, "phant": {"e"}, "m": {"mr"}, "mr": {"e"}, "eqArr": {"e"}}


def parse_omml(source_xml):
    if not isinstance(source_xml, str):
        raise ValueError("Source OMML must be XML text")
    if len(source_xml.encode("utf-8")) > 1_000_000:
        raise ValueError("Source OMML exceeds the node budget")
    return ET.fromstring(source_xml)


def convert_omml(source_xml):
    return render_omml(parse_omml(source_xml))


def render_omml(root):
    if _name(root.tag)[0] not in M_NAMES or _name(root.tag)[1] not in {"oMath", "oMathPara"}:
        raise ValueError("Source root is not an OMML equation")
    diagnostics, layout_notes, paths, parents, appearance_records = [], [], {}, {}, {}
    symbol_mappings, transformed_texts = [], {}
    stack = [(root, [])]
    while stack:
        node, path = stack.pop()
        paths[id(node)] = path
        if len(path) > 128:
            raise ValueError("OMML nesting exceeds the conversion budget")
        parents.update((id(c), node) for c in node)
        stack.extend((c, path + [i]) for i, c in enumerate(node))

    def issue(node, message, code="MATH_SOURCE_UNSUPPORTED", **details):
        diagnostic = {"code": code, "path": paths[id(node)], "element": _name(node.tag)[1],
                      "message": message, "sourceXml": StdET.tostring(node, encoding="unicode"), **details}
        if diagnostic not in diagnostics:
            diagnostics.append(diagnostic)
        return placeholder(message)

    def literal(node, text):
        run = node
        while run is not None and _name(run.tag)[1] != "r":
            run = parents.get(id(run))
        font_style = {}
        if run is not None:
            for props in run:
                if _name(props.tag)[0] in W_NAMES and _name(props.tag)[1] == "rPr":
                    font_style = word_properties(props)
        projected = []
        for index, c in enumerate(text or ""):
            font_info = resolve_character_font(font_style, c)
            font = font_info.get("name") if font_info.get("status") == "resolved" else None
            if _pua(c) or canonical_symbol_font(font) and 32 <= ord(c) <= 255:
                decoded, proof = decode_symbol(font, f"{ord(c):04X}")
                if decoded is not None:
                    if decoded != c:
                        symbol_mappings.append(dict(path=paths[id(node)], scalarIndex=index,
                            decoded=decoded, fontResolution=font_info, **proof))
                    c = decoded
                elif canonical_symbol_font(font) and not _pua(c):
                    marker = symbol_marker(ord(c))
                    issue(node, f"unresolved U+{ord(c):04X}", "SYMBOL_PUA_UNMAPPED",
                        marker=marker, codePoint=f"U+{ord(c):04X}", fontResolution=font_info)
                    projected.append(marker)
                    continue
            if _pua(c) or unicodedata.category(c) in {"Cc", "Cs"} and c not in "\n\r\t":
                extra = {"marker": r"\text{" + symbol_marker(ord(c)) + "}", "codePoint": f"U+{ord(c):04X}"} if _pua(c) else {}
                issue(node, f"unresolved U+{ord(c):04X}", "SYMBOL_PUA_UNMAPPED" if _pua(c) else "MATH_SOURCE_UNSUPPORTED", **extra)
            projected.append(c)
        transformed_texts[id(node)] = "".join(projected)
        return latex_text("".join(projected))

    def children(node, tag):
        return [c for c in node if _name(c.tag)[0] in M_NAMES and _name(c.tag)[1] == tag]

    def prop(node, key, default=None):
        for c in node:
            if _name(c.tag)[0] in M_NAMES and _name(c.tag)[1] in PROPS:
                found = children(c, key)
                if found:
                    value = next((v for k, v in found[0].attrib.items() if _name(k)[0] in M_NAMES and _name(k)[1] == "val"), None)
                    return value if value is not None else "1" if key in BOOLS else "" if key in {"chr", "begChr", "endChr", "sepChr"} else "undOvr" if key == "limLoc" else default
        return default

    def enabled(node, key, default=False):
        return prop(node, key, "1" if default else "0") in {"1", "true", "on"}

    def content(node, allowed=None, renderer=None):
        result = ""
        if (node.text or "").strip():
            result += issue(node, "unexpected XML text") + literal(node, node.text)
        for c in node:
            ns, tag = _name(c.tag)
            if allowed is None or ns not in M_NAMES or tag not in allowed:
                result += (renderer or render)(c)
            if (c.tail or "").strip():
                result += issue(c, "unexpected XML tail text") + literal(c, c.tail)
        return result

    def slot(node, key, optional=False):
        found = children(node, key)
        if not found:
            return "" if optional else issue(node, "missing " + key)
        if len(found) != 1:
            return issue(node, "duplicate " + key) + "".join(render(c) for c in found)
        return render(found[0])

    def word_fill(node):
        tag = _name(node.tag)[1]
        result = ""
        value_key = "{" + W14_NAME + "}val"
        if tag in {"schemeClr", "srgbClr"}:
            value = node.attrib.get(value_key)
            valid = value in WORD_SCHEME_COLORS if tag == "schemeClr" else bool(value and re.fullmatch(r"[0-9a-fA-F]{6}", value))
            if set(node.attrib) != {value_key} or not valid:
                result += issue(node, "unsupported Word fill color " + tag, attributes=dict(node.attrib))
            layout_notes.append(f"Word 2010 text fill: {tag}={value}: color not exactly reconstructed")
        elif node.attrib:
            result += issue(node, "unsupported attributes on Word fill " + tag, attributes=dict(node.attrib))
        if tag in {"textFill", "solidFill"} and len(node) > 1:
            result += issue(node, "duplicate Word fill choice " + tag)
        if (node.text or "").strip():
            result += issue(node, "unexpected XML text") + literal(node, node.text)
        for child in node:
            cns, key = _name(child.tag)
            if cns == W14_NAME and key in WORD_FILL_CHILDREN[tag]:
                result += word_fill(child)
            else:
                result += issue(child, "unsupported Word fill " + tag + "/" + key) + render(child)
            if (child.tail or "").strip():
                result += issue(child, "unexpected XML tail text") + literal(child, child.tail)
        layout_notes.append("Word 2010 text fill: " + tag + ": appearance retained in source XML")
        return result

    def word_run_child(node):
        if node.tag != "{" + W14_NAME + "}textFill":
            return render(node)
        source = StdET.tostring(node, encoding="unicode")
        appearance_records.setdefault(source, []).append(paths[id(node)])
        return word_fill(node)

    def properties(node):
        ns, tag = _name(node.tag)
        result = ""
        if ns in W_NAMES and tag in WORD_PROPS:
            layout_notes.append("Word run property: " + tag)
            parent = parents.get(id(node))
            if tag == "rPr" and parent is not None and _name(parent.tag)[0] in M_NAMES and _name(parent.tag)[1] in {"r", "ctrlPr"}:
                return content(node, renderer=word_run_child)
            return content(node)
        if ns not in M_NAMES or tag not in PROPS:
            return None
        if node.attrib:
            result += issue(node, "unsupported attributes on " + tag)
        seen = set()
        for c in node:
            cns, key = _name(c.tag)
            if (cns, key) in seen:
                result += issue(c, "duplicate property " + key)
            seen.add((cns, key))
            if cns in M_NAMES and (key == "ctrlPr" or key in {"mcs", "mc", "mcPr"}):
                result += render(c)
                continue
            if cns in W_NAMES and tag in {"rPr", "ctrlPr"}:
                result += render(c)
                continue
            if cns not in M_NAMES or key not in PROPS[tag]:
                result += issue(c, "unsupported " + tag + "/" + key) + literal(c, "".join(c.itertext()))
                continue
            values = [v for k, v in c.attrib.items() if _name(k)[0] in M_NAMES and _name(k)[1] == "val"]
            unsupported = [k for k in c.attrib if not (_name(k)[0] in M_NAMES and _name(k)[1] == "val") and not (key == "brk" and _name(k)[0] in M_NAMES and _name(k)[1] == "alnAt")]
            value = values[0] if values else None
            invalid = value is not None and (key in BOOLS and value not in {"0", "1", "true", "false", "on", "off"} or key in ENUMS and value not in ENUMS[key])
            if unsupported or invalid:
                result += issue(c, "unsupported property " + key, attributes=dict(c.attrib))
            if len(c) or (c.text or "").strip():
                result += issue(c, "unexpected property content") + content(c)
            if (c.tail or "").strip():
                result += issue(c, "unexpected XML tail text") + literal(c, c.tail)
            if key in LAYOUT:
                layout_notes.append(f"{tag}/{key}={value}: placement/typography not exactly reconstructed")
            if key == "argSz" or key == "aln" and value in {None, "1", "true", "on"}:
                layout_notes.append(f"{tag}/{key}: source XML retains layout preference")
        if (node.text or "").strip():
            result += issue(node, "unexpected property text") + literal(node, node.text)
        return result

    def render(node):
        ns, tag = _name(node.tag)
        property_text = properties(node)
        if property_text is not None:
            return property_text
        if ns not in M_NAMES:
            return issue(node, "uninterpreted " + tag) + literal(node, node.text) + "".join(render(c) + (literal(c, c.tail) if (c.tail or "").strip() else "") for c in node)
        if tag in {"mcs", "mc"}:
            return content(node)
        attrs = ""
        if node.attrib and not (tag == "t" and set(node.attrib) <= {"{http://www.w3.org/XML/1998/namespace}space"}):
            attrs = issue(node, "unsupported attributes on " + tag, attributes=dict(node.attrib))
        if tag == "t":
            return attrs + literal(node, node.text) + "".join(issue(c, "child inside math text") + render(c) + (issue(c, "unexpected XML tail text") + literal(c, c.tail) if (c.tail or "").strip() else "") for c in node)
        if tag in TRANSPARENT:
            return attrs + content(node)
        if tag == "r":
            prior_diagnostics = len(diagnostics)
            value = content(node)
            text_only = all(_name(c.tag)[0] in M_NAMES and _name(c.tag)[1] in {"t", "rPr"} or _name(c.tag)[0] in W_NAMES and _name(c.tag)[1] == "rPr" for c in node)
            if enabled(node, "nor") and text_only and len(diagnostics) == prior_diagnostics and not attrs:
                value = r"\text{" + _text("".join(transformed_texts.get(id(c), c.text or "") for c in children(node, "t"))) + "}"
            else:
                script = prop(node, "scr", "roman")
                style = prop(node, "sty", "i")
                command = {"script": "mathcal", "fraktur": "mathfrak", "double-struck": "mathbb", "sans-serif": "mathsf", "monospace": "mathtt"}.get(script)
                if command:
                    value = "\\" + command + "{" + value + "}"
                if style in {"b", "bi"}:
                    value = (r"\boldsymbol{" if style == "bi" or command else r"\mathbf{") + value + "}"
                elif style == "p" and not command:
                    value = r"\mathrm{" + value + "}"
            return attrs + value
        if tag not in SLOTS:
            return attrs + issue(node, "uninterpreted " + tag) + literal(node, node.text) + "".join(render(c) + (literal(c, c.tail) if (c.tail or "").strip() else "") for c in node)
        extra = attrs + content(node, SLOTS[tag])
        e = lambda: slot(node, "e")
        if tag == "f":
            num, den, kind = slot(node, "num"), slot(node, "den"), prop(node, "type", "bar")
            value = (r"\genfrac{}{}{0pt}{}{" + num + "}{" + den + "}" if kind == "noBar" else
                     "{" + num + "}/{" + den + "}" if kind == "lin" else
                     "{}^{" + num + r"}\! / \!{}_{" + den + "}" if kind == "skw" else
                     r"\frac{" + num + "}{" + den + "}")
        elif tag in {"sSub", "sSup", "sSubSup", "sPre"}:
            indices = ("" if enabled(node, "subHide") else "_{" + slot(node, "sub") + "}" if "sub" in SLOTS[tag] else "")
            indices += ("" if enabled(node, "supHide") else "^{" + slot(node, "sup") + "}" if "sup" in SLOTS[tag] else "")
            value = "{}" + indices + "{" + e() + "}" if tag == "sPre" else script_base(e()) + indices
        elif tag == "rad":
            degree = "" if enabled(node, "degHide") else slot(node, "deg", True)
            value = r"\sqrt" + (root_index(degree) if degree else "") + "{" + e() + "}"
        elif tag == "d":
            begin, end = prop(node, "begChr", "("), prop(node, "endChr", ")")
            sep = prop(node, "sepChr", "|")
            values = children(node, "e")
            inner = literal(node, sep).join(render(c) for c in values) if values else slot(node, "e")
            if begin not in DELIMITERS or end not in DELIMITERS:
                value = issue(node, "unsupported delimiter", begin=begin, end=end) + literal(node, begin) + inner + literal(node, end)
            else:
                if begin in {"（", "）"} or end in {"（", "）"}:
                    layout_notes.append("Fullwidth delimiter: width not exactly reconstructed; source XML retains the glyph")
                value = math_fence(DELIMITERS[begin], inner, DELIMITERS[end])
        elif tag == "nary":
            char = prop(node, "chr", "∫")
            operator = NARY.get(char)
            if operator is None:
                value = issue(node, "unsupported nary character", character=char) + literal(node, char)
            else:
                value = "\\" + operator
            sub, sup = slot(node, "sub", True), slot(node, "sup", True)
            value += ("_{" + sub + "}" if sub and not enabled(node, "subHide") else "") + ("^{" + sup + "}" if sup and not enabled(node, "supHide") else "") + " {" + e() + "}"
        elif tag in {"limLow", "limUpp"}:
            value = (r"\underset{" if tag == "limLow" else r"\overset{") + slot(node, "lim") + "}{" + e() + "}"
        elif tag == "func":
            name_node = children(node, "fName")
            name = slot(node, "fName")
            raw_name = "".join(c.text or "" for c in name_node[0].iter() if _name(c.tag)[1] == "t") if len(name_node) == 1 else ""
            simple = bool(name_node) and all(_name(c.tag)[1] in {"fName", "r", "t", "rPr", "scr", "sty", "nor", "ctrlPr"} for c in name_node[0].iter())
            readable_name = normalize_latex(name)["text"]
            ordinary_name = readable_name in {raw_name, r"\mathrm{" + raw_name + "}", r"\text{" + raw_name + "}"}
            if simple and ordinary_name and re.fullmatch(r"[A-Za-z]+", raw_name):
                name = "\\" + raw_name if raw_name in FUNCTIONS else r"\operatorname{" + raw_name + "}"
            value = name + " {" + e() + "}"
        elif tag in {"m", "mr", "eqArr"}:
            if tag == "mr":
                values = children(node, "e")
                value = " & ".join(render(c) for c in values) if values else issue(node, "missing e")
            else:
                values = children(node, "mr" if tag == "m" else "e")
                rows = [render(c) for c in values]
                if tag == "m" and len({len(children(c, "e")) for c in values}) > 1:
                    extra += issue(node, "ragged matrix rows")
                value = r"\begin{" + ("matrix" if tag == "m" else "gathered") + "}" + r" \\ ".join(rows) + r"\end{" + ("matrix" if tag == "m" else "gathered") + "}" if rows else issue(node, "missing " + ("mr" if tag == "m" else "e"))
        elif tag == "acc":
            char = prop(node, "chr", "̂")
            value = "\\" + ACCENTS[char] + "{" + e() + "}" if char in ACCENTS else issue(node, "unsupported accent", character=char) + r"\overset{" + literal(node, char) + "}{" + e() + "}"
        elif tag == "bar":
            default_pos = "bot" if children(node, "barPr") else "top"
            value = (r"\underline{" if prop(node, "pos", default_pos) == "bot" else r"\overline{") + e() + "}"
        elif tag == "groupChr":
            char, pos = prop(node, "chr", "⏟"), prop(node, "pos", "bot")
            command = {("⏟", "bot"): "underbrace", ("⏞", "top"): "overbrace", ("︸", "bot"): "underbrace", ("︷", "top"): "overbrace", ("→", "top"): "overrightarrow", ("←", "top"): "overleftarrow"}.get((char, pos))
            value = "\\" + command + "{" + e() + "}" if command else issue(node, "unsupported group character", character=char, position=pos) + (r"\underset{" if pos == "bot" else r"\overset{") + literal(node, char) + "}{" + e() + "}"
        elif tag == "box":
            value = "{" + e() + "}"
        elif tag == "borderBox":
            changed = any(enabled(node, key) for key in PROPS["borderBoxPr"])
            value = (issue(node, "border box edge/strike properties") if changed else "") + r"\boxed{" + e() + "}"
        else:
            value = "{" + e() + "}" if enabled(node, "show", True) else r"\phantom{" + e() + "}"
            if any(enabled(node, key) for key in {"zeroAsc", "zeroDesc", "zeroWid"}):
                value = issue(node, "unsupported phantom dimensions") + value
        return value + extra

    text = render(root)
    for diagnostic in diagnostics:
        marker = diagnostic.get("marker", placeholder(diagnostic["message"]))
        if marker not in text:
            text += marker
    if not text.strip():
        text = issue(root, "source empty", "MATH_SOURCE_EMPTY", reason="source-has-no-equation-content")
    readable = normalize_latex(text)
    text = readable["text"]
    limitations = sorted({d["message"] for d in diagnostics})
    return {"text": text, "diagnostics": diagnostics, "limitations": limitations,
            "sourceCoverage": "partial" if diagnostics else "accounted",
            "provenance": {"backend": "omml-latex", "version": VERSION,
                           "readability": readable["provenance"],
                           "scope": "single source OMML structural conversion",
                           "latexRequirements": ["amsmath", "amssymb", "unicode-math", "Unicode TeX engine with a Unicode math font and source-language text fonts"],
                           "typographyAndPlacement": "not-exactly-reconstructed",
                           "symbolMappings": symbol_mappings,
                           "wordRunAppearance": [{"sourceXml": source, "paths": source_paths,
                                                   "scope": "Word run text fill; color not exactly reconstructed"}
                                                  for source, source_paths in appearance_records.items()],
                           "layoutNotes": sorted(set(layout_notes)), "limitations": limitations}}
