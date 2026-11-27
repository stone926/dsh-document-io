from collections import Counter
from hashlib import sha256
from io import BytesIO
import re
import struct
from .latex_readability import FUNCTIONS, normalize_latex, script_base, root_index, math_fence

CONTROL_WORD_END = re.compile(r"(?<!\\)(?:\\\\)*\\[A-Za-z]+\Z")

CONTINUATION_TAGS = frozenset({0, *range(1, 20)})
FUTURE_RECORD_FLOOR = 100


def is_record_start(value):
    if value is None:
        return False
    return value in CONTINUATION_TAGS or value >= FUTURE_RECORD_FLOOR


class MtefError(ValueError):
    def __init__(self, message, offset=0, code="MTEF_INVALID_DATA"):
        super().__init__(message)
        self.offset, self.code = offset, code


class Reader:
    def __init__(self, data):
        self.data, self.pos, self.nodes = data, 0, 0
        self.diagnostics, self.records = [], []
        self.fonts, self.styles = {}, {}
        self.stopped = False
        self.failure_start = None
        self.layout_notes = []
        self.skipped_records = []

    def take(self, count):
        if count < 0 or self.pos + count > len(self.data):
            raise MtefError(f"Truncated MTEF: need {count} byte(s)", self.pos)
        value = self.data[self.pos:self.pos + count]
        self.pos += count
        return value

    def u8(self):
        return self.take(1)[0]

    def u16(self):
        return int.from_bytes(self.take(2), "little")

    def uint(self):
        value = self.u8()
        return self.u16() if value == 255 else value

    def sint(self):
        value = self.u8()
        return self.u16() - 32768 if value == 255 else value - 128

    def zstring(self):
        end = self.data.find(b"\0", self.pos, min(len(self.data), self.pos + 4097))
        if end < 0:
            raise MtefError("Unterminated MTEF string", self.pos)
        return self.take(end - self.pos + 1)[:-1].decode("latin1")

    def warn(self, code, message, offset, **details):
        self.diagnostics.append(dict(code=code, message=message, offset=offset, **details))

    def nudge(self, options):
        if options & 8:
            x, y = self.u8(), self.u8()
            if x == y == 128:
                self.take(4)

    def dimensions(self):
        count, ended = self.u8(), 0
        while ended < count:
            byte = self.u8()
            for nibble in (byte >> 4, byte & 15):
                if nibble == 15:
                    ended += 1
                    if ended == count:
                        break

    def sequence(self, depth=0):
        result = []
        while not self.stopped:
            start = self.pos
            try:
                if depth > 96 or self.nodes > 50000:
                    raise MtefError("MTEF nesting/record budget exceeded", start, "MTEF_BUDGET_EXCEEDED")
                tag = self.u8()
                if tag == 0:
                    return result
                self.nodes += 1
                node = self.record(tag, start, depth)
                self.records.append((tag, start, self.pos))
                if node is not None:
                    node.update(start=start, end=self.pos)
                    result.append(node)
            except MtefError as error:
                self.warn(error.code, str(error), error.offset)
                result.append(dict(tag="unknown", text=f"{error.code} at byte {error.offset}", start=start, end=self.pos))
                self.stopped = True
                self.failure_start = start
        return result

    def record(self, tag, start, depth):
        if tag >= 100:
            size = self.uint()
            payload_start = self.pos
            self.take(size)
            following = self.data[self.pos] if self.pos < len(self.data) else None
            if not is_record_start(following):
                raise MtefError(f"MTEF record {tag} payload is not followed by a record tag",
                                start, "MTEF_UNKNOWN_RECORD_BOUNDARY")
            self.skipped_records.append(dict(tag=tag, offset=start, byteLength=self.pos - start,
                                             payloadOffset=payload_start, payloadByteLength=size))
            self.warn("MTEF_UNKNOWN_RECORD",
                      f"Uninterpreted future record {tag} ({size} bytes); its declared length was skipped and decoding continued.",
                      start, recordStatus="skipped-record", recordTag=tag,
                      payloadOffset=payload_start, payloadByteLength=size)
            return dict(tag="unknown", text=f"MTEF record {tag}")
        if tag in range(10, 15):
            return None
        if tag == 7:
            self.take(self.u8() * 3)
            return None
        if tag == 8:
            self.styles[len(self.styles) + 1] = (self.uint(), self.u8())
            return None
        if tag == 9:
            size = self.u8()
            self.take(2 if size == 101 else 3 if size == 100 else 1)
            return None
        if tag == 15:
            self.uint()
            return None
        if tag == 16:
            options = self.u8()
            self.take(8 if options & 1 else 6)
            if options & 4:
                self.zstring()
            return None
        if tag == 17:
            self.fonts[len(self.fonts) + 1] = dict(encoding=self.uint(), name=self.zstring())
            return None
        if tag == 18:
            self.u8()
            self.dimensions()
            self.dimensions()
            for _ in range(self.u8()):
                if self.uint():
                    self.u8()
            return None
        if tag == 19:
            self.zstring()
            return None
        if tag not in range(1, 7):
            raise MtefError(f"Unknown MTEF record {tag}; remaining bytes retained in the original stream", start, "MTEF_UNKNOWN_RECORD")
        options = self.u8()
        allowed={1:15,2:63,3:8,4:10,5:8,6:8}[tag]
        if options & ~allowed:
            raise MtefError(f"Unknown flags {options:#x} on MTEF record {tag}", start, "MTEF_UNKNOWN_RECORD")
        self.nudge(options)
        if tag == 1:
            if options & 4:
                self.take(2)
            if options & 2:
                self.record(7, self.pos, depth)
            return dict(tag="line", children=[] if options & 1 else self.sequence(depth + 1))
        if tag == 2:
            face = self.sint()
            code = None if options & 32 else self.u16()
            font_position = self.u8() if options & 4 else self.u16() if options & 16 else None
            if options & 4 and options & 16:
                self.u16()
                self.warn("MTEF_CHAR_ENCODING", "Both 8- and 16-bit font positions are present", start)
            return dict(tag="char", code=code, face=face, fontPosition=font_position,
                        functionStart=bool(options & 2),
                        embellishments=self.sequence(depth + 1) if options & 1 else [])
        if tag == 3:
            selector, variation = self.u8(), self.u8()
            if variation & 128:
                variation = (variation & 127) | (self.u8() << 8)
            specific = self.u8()
            return dict(tag="template", selector=selector, variation=variation, options=specific, children=self.sequence(depth + 1))
        if tag == 4:
            horizontal, vertical = self.u8(), self.u8()
            if options & 2:
                self.record(7, self.pos, depth)
            return dict(tag="pile", horizontal=horizontal, vertical=vertical, children=self.sequence(depth + 1))
        if tag == 5:
            self.take(3)
            rows, columns = self.u8(), self.u8()
            partitions = self.take((rows + 4) // 4) + self.take((columns + 4) // 4)
            if any(partitions):
                self.warn("MTEF_MATRIX_PARTITIONS", "Matrix partition lines are retained in evidence but not reproduced in LaTeX", start)
            return dict(tag="matrix", rows=rows, columns=columns, children=self.sequence(depth + 1))
        return dict(tag="embellishment", value=self.u8())


def join_pieces(pieces):
    result, last = [], ""
    for piece in pieces:
        if not piece:
            continue
        if (piece[0].isalpha() or not piece[0].isascii()) and CONTROL_WORD_END.search(last):
            result.append("{}")
        result.append(piece)
        last = piece
    return "".join(result)


def _latex(nodes, reader):
    from .omml_latex import latex_text

    def unknown(label, node):
        reader.warn("MTEF_LATEX_PARTIAL", label, node.get("start", 0))
        return r"\text{[" + latex_text(label) + "]}"

    def content(items):
        pieces=[]
        index = 0
        while index < len(items):
            item = items[index]
            def function_char(node):
                code = node.get("code")
                return (node["tag"] == "char" and node.get("face") == 2 and not node.get("embellishments")
                        and code is not None and chr(code).isalnum())
            if function_char(item):
                end = index + 1
                while end < len(items) and function_char(items[end]) and not items[end].get("functionStart"):
                    end += 1
                name = "".join(chr(node["code"]) for node in items[index:end])
                if name in FUNCTIONS:
                    pieces.append("\\" + name + "{}")
                    reader.readability_functions = getattr(reader, "readability_functions", [])
                    reader.readability_functions.append(dict(name=name, start=item.get("start"),
                                                            end=items[end - 1].get("end"), basis="MTEF fnFUNCTION=2"))
                    index = end
                    continue
                pieces.extend(render(node) for node in items[index:end])
                index = end
                continue
            value=render(item)
            if item["tag"]=="template" and item["selector"] in (27,28,29) and not item["variation"] & 1:
                while pieces and not pieces[-1]:
                    pieces.pop()
                base=pieces.pop() if pieces else ""
                pieces.append(script_base(base)+value)
            else:
                pieces.append(value)
            index += 1
        return join_pieces(pieces)

    def embellish(value, embellishment):
        number = embellishment.get("value")
        macros = {2:"dot",3:"ddot",4:"dddot",8:"tilde",9:"hat",10:"not",11:"overrightarrow",12:"overleftarrow",13:"overleftrightarrow",17:"overline",24:"ddddot",29:"underline"}
        if number in (5, 6, 18):
            return script_base(value) + "^{" + r"\prime" * {5:1,6:2,18:3}[number] + "}"
        if number in macros:
            return "\\" + macros[number] + "{" + value + "}"
        return value + unknown(f"MTEF embellishment {number}", embellishment)

    def render(node):
        tag = node["tag"]
        if tag == "unknown":
            return r"\text{[" + latex_text(node["text"]) + "]}"
        if tag == "line":
            return content(node["children"])
        if tag == "char":
            code = node["code"]
            spaces = {0xEF02:r"\,",0xEF03:r"\:",0xEF04:r"\mspace{6mu}",0xEF05:r"\quad ",0xEF06:r"\qquad ",0xEF08:"",0xEF22:r"\!"}
            if node.get("spacing")=="medium":
                value=r"\:"
            elif code in (0xEC07,0xEC08):
                value="|"
            elif code in spaces:
                value = spaces[code]
            elif code is None or 0xD800 <= code <= 0xF8FF or code < 32:
                value = unknown(f"MTEF character {code if code is not None else 'font-position '+str(node['fontPosition'])}", node)
            else:
                value = latex_text(chr(code))
                if value.startswith("\\") and value[1:].isalpha():
                    value += "{}"
                if node["face"] == 7:
                    value = r"\boldsymbol{" + value + "}"
                elif node["face"] in (1, 2) and (chr(code).isascii() and chr(code).isalpha()
                                               or not chr(code).isascii() and not value.startswith(r"\text{")):
                    value = r"\mathrm{" + value + "}"
            for embellishment in node["embellishments"]:
                value = embellish(value, embellishment)
            return value
        if tag == "pile":
            return r"\begin{gathered}" + r"\\".join(render(child) for child in node["children"]) + r"\end{gathered}"
        if tag == "matrix":
            rows, cols = node["rows"], node["columns"]
            cells = [render(child) for child in node["children"]]
            if not rows or not cols or rows * cols != len(cells):
                return unknown(f"MTEF matrix dimensions {rows}x{cols}, {len(cells)} cells", node) + "{" + " ; ".join(cells) + "}"
            return r"\begin{matrix}" + r"\\".join(" & ".join(cells[row * cols:(row + 1) * cols]) for row in range(rows)) + r"\end{matrix}"
        if tag == "embellishment":
            return unknown("MTEF detached embellishment", node)
        values = [render(child) for child in node["children"]]
        selector, variation = node["selector"], node["variation"]
        def slot(index, required=True):
            return values[index] if index < len(values) else unknown(f"MTEF missing slot {index}", node) if required else ""
        def extra(count):
            return unknown("MTEF extra template slots", node) + "{" + " ; ".join(values[count:]) + "}" if len(values) > count else ""
        masks={**{i:3 for i in range(9)},9:0x33,10:1,11:7,12:1,13:1,14:0x3f,15:0x17f,**{i:0x70 for i in range(16,23)},23:0x71,24:1,25:1,27:1,28:1,29:1,31:15,32:0,33:0,34:0,37:31}
        allowed_specific=(0,1,2) if selector<=9 else (0,1) if selector==15 else (0,)
        if node.get('options',0) not in allowed_specific:
            return unknown(f"MTEF template {selector} unsupported options {node['options']}",node)+"{"+" ; ".join(values)+"}"
        if selector in masks and variation & ~masks[selector]:
            return unknown(f"MTEF template {selector} unsupported variation {variation}",node)+"{"+" ; ".join(values)+"}"
        if selector <= 9:
            pairs = [(r"\langle",r"\rangle"),("(",")"),(r"\{",r"\}"),("[","]"),("|","|"),(r"\Vert",r"\Vert"),(r"\lfloor",r"\rfloor"),(r"\lceil",r"\rceil"),("⟦","⟧")]
            if selector == 9:
                left = ["(",")","[","]"][variation & 3]
                right = ["(",")","[","]"][(variation >> 4) & 3]
            else:
                left, right = pairs[selector]
                left, right = left if variation & 1 else ".", right if variation & 2 else "."
            return math_fence(left, slot(0), right) + extra(3)
        if selector == 10:
            return (r"\sqrt" + root_index(slot(1)) + "{" + slot(0) + "}" if variation & 1 else r"\sqrt{" + slot(0) + "}") + extra(2)
        if selector == 11:
            return r"\frac{" + slot(0) + "}{" + slot(1) + "}" + extra(2)
        if selector in (12, 13):
            macro = "underline" if selector == 12 else "overline"
            value = "\\" + macro + "{" + slot(0) + "}"
            return ("\\" + macro + "{" + value + "}" if variation & 1 else value) + extra(1)
        if selector == 14:
            top, bottom = slot(0,False),slot(1,False)
            arrow = r"\leftrightarrow" if variation & 48==48 else r"\leftarrow" if variation & 16 else r"\rightarrow"
            if variation & 3:
                glyphs=tuple(child.get('code') for child in node['children'][2:] if child['tag']=='char')
                pairs={(0x2192,0x2190):r"\rightleftarrows",(0x2190,0x2192):r"\leftrightarrows",(0x21C0,0x21BD):r"\rightleftharpoons",(0x21BC,0x21C1):r"\leftrightharpoons"}
                arrow=pairs.get(glyphs)
                if arrow is None:
                    return unknown(f"MTEF paired arrow {variation}",node)+"{"+" ; ".join(values)+"}"
            return (r"\overset{"+top+"}{" if variation & 4 else "")+(r"\underset{"+bottom+"}{" if variation & 8 else "")+arrow+("}" if variation & 8 else "")+("}" if variation & 4 else "")+extra(4 if variation & 3 else 3)
        if selector in range(15, 23):
            operator = {15:r"\int",16:r"\sum",17:r"\prod",18:r"\coprod",19:r"\bigcup",20:r"\bigcap"}.get(selector, slot(3, False))
            if selector == 15:
                count,loop=variation & 3,variation & 12
                operator = {1:r"\int",2:r"\iint",3:r"\iiint"}.get(count, r"\int")
                if loop==4:
                    operator={1:r"\oint",2:"∯",3:"∰"}.get(count,r"\oint")
                elif loop in (8,12):
                    if count not in (0,1):
                        return unknown(f"MTEF oriented integral multiplicity {count}",node)+"{"+" ; ".join(values)+"}"
                    operator="∲" if loop==8 else "∳"
            lower, upper = slot(1,False),slot(2,False)
            return operator + ("_{"+lower+"}" if lower else "") + ("^{"+upper+"}" if upper else "") + " " + slot(0) + extra(4)
        if selector == 23:
            return script_base(slot(0)) + ("_{"+slot(1,False)+"}" if slot(1,False) else "") + ("^{"+slot(2,False)+"}" if slot(2,False) else "") + extra(3)
        if selector in (27,28,29):
            sub, sup = slot(0,False),slot(1,False)
            return ("{}" if variation & 1 else "") + ("_{"+sub+"}" if sub else "") + ("^{"+sup+"}" if sup else "") + extra(2)
        if selector == 24:
            macro = "overbrace" if variation & 1 else "underbrace"
            return "\\"+macro+"{"+slot(0)+"}"+("^{" if variation & 1 else "_{")+slot(1,False)+"}"+extra(3)
        if selector == 34:
            glyph=node['children'][1] if len(node['children'])>1 else {}
            if glyph.get('tag')!='char' or glyph.get('code')!=0x2322:
                return unknown('MTEF arc glyph is unverified',node)+'{'+' ; '.join(values)+'}'
            return r'\overset{\frown}{'+slot(0)+'}'+extra(2)
        if selector in (31,32,33):
            macro = {31:"overleftarrow" if variation & 1 and not variation & 2 else "overrightarrow",32:"widetilde",33:"widehat"}[selector]
            if selector == 31 and variation & 3 == 3:
                macro="overleftrightarrow"
            if selector == 31 and variation & 4:
                macro=macro.replace("over","under")
            if selector==31 and variation & 8:
                arrow=r"\leftharpoonup" if variation & 1 and not variation & 2 else r"\rightharpoonup" if variation & 3 !=3 else r"\rightleftharpoons"
                return (r"\underset{" if variation & 4 else r"\overset{")+arrow+"}{"+slot(0)+"}"+extra(1)
            glyph_count=2 if len(node['children'])==2 and node['children'][1]['tag']=='char' and node['children'][1].get('code') in (0x20D6,0x20D7,0x20E1,0x302,0x303) else 1
            return "\\"+macro+"{"+slot(0)+"}"+extra(glyph_count)
        if selector == 37:
            if variation==0:
                return "{"+slot(0)+"}"+extra(1)
            if variation==30:
                return r"\boxed{"+slot(0)+"}"+extra(1)
            return unknown(f"MTEF partial/rounded box {variation}",node)+"{"+" ; ".join(values)+"}"
        return unknown(f"MTEF template {selector} variation {variation}", node)+"{"+" ; ".join(values)+"}"
    return content(nodes)


def parse_mtef(data):
    if len(data) > 1_000_000:
        raise MtefError("MTEF exceeds the 1 MB object budget", code="MTEF_BUDGET_EXCEEDED")
    reader = Reader(data)
    version, platform, product, major, minor = reader.take(5)
    if version == 3:
        from .word_mtef_v3 import LegacyReader
        reader=LegacyReader(data)
        reader.pos=5
        application,options="Equation Editor",0
    elif version == 5:
        application, options = reader.zstring(), reader.u8()
    else:
        raise MtefError(f"MTEF version {version} has no decoder", 0, "MTEF_VERSION_UNSUPPORTED")
    nodes = reader.sequence()
    def source_range(offset, byte_length=None):
        remaining = data[offset:] if byte_length is None else data[offset:offset + byte_length]
        return dict(offset=offset, byteLength=len(remaining), sha256=sha256(remaining).hexdigest(),
                    previewHex=remaining[:32].hex(), previewTruncated=len(remaining) > 32)

    uninterpreted = [dict(**source_range(item["payloadOffset"], item["payloadByteLength"]),
                          recordStatus="skipped-record", recordTag=item["tag"])
                     for item in reader.skipped_records]
    if reader.stopped:
        uninterpreted.append(source_range(reader.failure_start))
    zero_tail = None
    if options & ~1:
        reader.warn("MTEF_HEADER_OPTIONS",f"Unknown equation option bits {options & ~1:#x}",reader.pos)
        nodes.append(dict(tag="unknown",text=f"MTEF equation option bits {options & ~1:#x}"))
    if not reader.stopped and reader.pos < len(data) and any(data[reader.pos:]):
        trailing = source_range(reader.pos)
        uninterpreted.append(trailing)
        reader.warn("MTEF_TRAILING_DATA", f"{len(data)-reader.pos} trailing bytes remain uninterpreted", **trailing)
        nodes.append(dict(tag="unknown",text="MTEF trailing data"))
    elif not reader.stopped and reader.pos < len(data):
        zero_tail = source_range(reader.pos)
    latex = _latex(nodes, reader)
    source_fully_parsed = not reader.stopped and reader.pos == len(data)
    mathematical_content = "partial" if reader.diagnostics else "decoded"
    if not latex.strip():
        source_empty = source_fully_parsed and not reader.diagnostics
        mathematical_content = "empty-source" if source_empty else "partial"
        reader.warn("MTEF_EMPTY_OUTPUT", "Equation source contains no mathematical content" if source_empty else "Equation contains no decoded mathematical content", reader.pos,
                    reason="empty-source" if source_empty else "no-decoded-content", sourceFullyParsed=source_fully_parsed,
                    parsedRecordCount=len(reader.records))
        latex = r"\text{[MTEF empty equation]}"
    readable = normalize_latex(latex)
    latex = readable["text"]
    return dict(text=latex, diagnostics=reader.diagnostics, sourceCoverage="partial" if reader.diagnostics else "accounted",
                provenance=dict(backend="mtef-static-latex",version="mtef-static-latex-v4",mtefVersion=version,platform=platform,product=product,
                                readability={**readable["provenance"], "sourceFunctions": getattr(reader, "readability_functions", [])},
                                productVersion=f"{major}.{minor}",application=application,inline=bool(options&1) if version==5 else None,
                                bytes=len(data),sha256=sha256(data).hexdigest(),consumedBytes=reader.pos,records=dict(Counter(str(record[0]) for record in reader.records)),
                                mathematicalContent=mathematical_content,sourceFullyParsed=source_fully_parsed,
                                uninterpretedRanges=uninterpreted,ignoredZeroTailRange=zero_tail,fallbackRequired=bool(reader.diagnostics),
                                layoutNotes=["Source font appearance, colors, point sizes, nudges and spacing are not reconstructed.",*reader.layout_notes],
                                fonts=reader.fonts,styles=reader.styles))


def decode_equation_native_stream(stream):
    if len(stream)>1_000_028:
        raise MtefError("Equation Native stream exceeds its interpretation budget", code="MTEF_BUDGET_EXCEEDED")
    if len(stream)<28:
        raise MtefError("Equation Native header is truncated")
    header_size=struct.unpack_from("<H",stream)[0]
    declared=struct.unpack_from("<I",stream,8)[0]
    if header_size<28 or header_size>len(stream) or declared>len(stream)-header_size:
        raise MtefError("Equation Native header range exceeds the stored stream")
    try:
        result=parse_mtef(stream[header_size:header_size+declared])
    except MtefError as error:
        error.stream_offset=header_size+error.offset
        raise
    result["provenance"].update(stream="Equation Native",streamOffset=header_size,streamBytes=len(stream),
                                declaredMtefBytes=declared,streamSha256=sha256(stream).hexdigest())
    for diagnostic in result["diagnostics"]:
        diagnostic["streamOffset"]=header_size+diagnostic["offset"]
    for source in result["provenance"]["uninterpretedRanges"]:
        source["streamOffset"]=header_size+source["offset"]
    if result["provenance"]["ignoredZeroTailRange"] is not None:
        result["provenance"]["ignoredZeroTailRange"]["streamOffset"]=header_size+result["provenance"]["ignoredZeroTailRange"]["offset"]
    return result


def decode_equation_native(payload):
    import olefile
    if len(payload) > 8*1024*1024:
        raise MtefError("Embedded object exceeds the 8 MB interpretation budget", code="MTEF_BUDGET_EXCEEDED")
    with olefile.OleFileIO(BytesIO(payload),write_mode=False,raise_defects=olefile.DEFECT_FATAL) as ole:
        if not ole.exists("Equation Native"):
            raise MtefError("The embedded object has no Equation Native stream", code="MTEF_STREAM_MISSING")
        if ole.get_size("Equation Native")>1_000_028:
            raise MtefError("Equation Native stream exceeds its interpretation budget", code="MTEF_BUDGET_EXCEEDED")
        stream=ole.openstream("Equation Native").read(1_000_029)
    result=decode_equation_native_stream(stream)
    result['provenance']['objectSha256']=sha256(payload).hexdigest()
    return result
