from functools import lru_cache

@lru_cache(maxsize=2048)
def _short_tag(tag):
    return (tag[1:].split("}", 1)[0] if tag.startswith("{") else "", tag.rsplit("}", 1)[-1])


def local(element):
    tag = element.tag
    return _short_tag(tag)[1] if len(tag) <= 1024 else tag.rsplit("}", 1)[-1]


def attr(element, name, default=None):
    if element is None:
        return default
    for key, value in element.attrib.items():
        if key == name or key.rsplit("}", 1)[-1] == name:
            return value
    return default


def properties(element):
    result = {}
    if element is None:
        return result
    for e in element:
        key = local(e)
        if key == "rFonts":
            result["fonts"] = {k.rsplit("}", 1)[-1]: v for k, v in e.attrib.items()}
        elif key in ("u","em"):
            value = attr(e,"val","single" if key == "u" else "unknown")
            result["underline" if key == "u" else "emphasisMark"] = False if value == "none" else value
        elif key in ("b", "i", "strike", "dstrike", "vanish", "webHidden", "rtl", "cs"):
            result[{"vanish": "hidden"}.get(key, key)] = attr(e, "val", "1") not in ("0", "false", "off")
        elif key in ("vertAlign", "color", "highlight", "position", "sz", "lang", "outlineLvl"):
            result[key] = attr(e, "val", attr(e, "eastAsia"))
            if key == "lang":
                result["languages"] = {k.rsplit("}",1)[-1]:v for k,v in e.attrib.items()}
    return result


def character_font_slot(char,style):
    if style.get("cs") or style.get("rtl"):
        return "cs"
    fonts = style.get("fonts",{})
    if fonts.get("eastAsia") == "Times New Roman" and fonts.get("ascii") and fonts.get("ascii") == fonts.get("hAnsi") and not any(fonts.get(k+"Theme") for k in ("ascii","hAnsi","eastAsia")):
        return "ascii"
    cp,hint = ord(char),fonts.get("hint")
    if cp > 0xFFFF:
        return None
    if cp <= 0x7F:
        return "ascii"
    if 0x590 <= cp <= 0x7BF or 0xFB1D <= cp <= 0xFB4F or 0xFB50 <= cp <= 0xFDFF or 0xFE70 <= cp <= 0xFEFE:
        return "ascii"
    if 0x1100 <= cp <= 0x11FF or 0x2F00 <= cp <= 0x4DBF or 0x4E00 <= cp <= 0x9FAF or 0xA000 <= cp <= 0xA4CF or 0xAC00 <= cp <= 0xD7AF or 0xF900 <= cp <= 0xFAFF or 0xFE30 <= cp <= 0xFE6F or 0xFF00 <= cp <= 0xFFEF:
        return "eastAsia"
    if hint == "eastAsia":
        if 0xE000 <= cp <= 0xF8FF or 0x2B0 <= cp <= 0x4FF or 0x2000 <= cp <= 0x27BF or 0x2E80 <= cp <= 0x2EFF or 0xFB00 <= cp <= 0xFB1C:
            return "eastAsia"
        zh = str(style.get("languages",{}).get("eastAsia",style.get("lang","") or "")).lower().startswith("zh")
        if cp in (0xA1,0xA4,0xA7,0xA8,0xAA,0xAD,0xAF,0xD7,0xF7) or 0xB0 <= cp <= 0xB4 or 0xB6 <= cp <= 0xBA or 0xBC <= cp <= 0xBF:
            return "eastAsia"
        if zh and (cp in (0xE0,0xE1,0xE8,0xE9,0xEA,0xEC,0xED,0xF2,0xF3,0xF9,0xFA,0xFC) or 0x100 <= cp <= 0x2AF or 0x1E00 <= cp <= 0x1EFF):
            return "eastAsia"
        if 0x100 <= cp <= 0x2AF:
            return None
    return "hAnsi"


def resolve_character_font(style,char):
    fonts = style.get("fonts")
    if not fonts:
        info = style.get("effectiveFont",{})
        return dict(info) if info.get("status") == "resolved" else {"status":"unknown","reason":"font-unspecified"}
    if style.get("conditionalTableStyle"):
        return {"status":"unknown","reason":"conditional-table-style"}
    slot = character_font_slot(char,style)
    if slot is None:
        return {"status":"unknown","reason":"font-slot-unverified"}
    if fonts.get(slot+"Theme"):
        return {"status":"unknown","slot":slot,"reason":"theme-font"}
    font = fonts.get(slot)
    if not font:
        return {"status":"unknown","slot":slot,"reason":"font-slot-unspecified"}
    return {"status":"resolved","slot":slot,"name":font}
