from .word_mtef import MtefError, Reader


class LegacyReader(Reader):

    def ruler(self, depth):
        start = self.pos
        self.record(7, start, depth)
        self.records.append((7, start, self.pos))

    def record(self, raw_tag, start, depth):
        tag, options = raw_tag & 15, raw_tag >> 4
        if tag in range(10, 15):
            if options:
                raise MtefError("Legacy typesize record has unknown option flags", start, "MTEF_UNKNOWN_RECORD")
            return None
        if tag == 7:
            if options:
                raise MtefError("Legacy ruler record has unknown option flags", start, "MTEF_UNKNOWN_RECORD")
            self.take(self.u8() * 3)
            return None
        if tag == 8:
            if options:
                raise MtefError("Legacy font record has unknown option flags", start, "MTEF_UNKNOWN_RECORD")
            face, style, name = self.u8(), self.u8(), self.zstring()
            self.fonts[face] = dict(name=name, style=style, legacy=True)
            return None
        if tag == 9:
            if options:
                raise MtefError("Legacy size record has unknown option flags", start, "MTEF_UNKNOWN_RECORD")
            size = self.u8()
            self.take(2 if size == 101 else 3 if size == 100 else 1)
            return None
        if tag not in range(1, 7):
            raise MtefError(f"Unknown legacy MTEF record {tag}; remaining bytes retained in the original stream", start, "MTEF_UNKNOWN_RECORD")
        known_options = {1: 15, 2: 11, 3: 8, 4: 10, 5: 8, 6: 8}[tag]
        if options & ~known_options:
            raise MtefError(f"Unknown flags {options:#x} on legacy MTEF record {tag}", start, "MTEF_UNKNOWN_RECORD")
        self.nudge(options)
        if tag == 1:
            if options & 4:
                self.take(2)
            if options & 2:
                self.ruler(depth)
            return dict(tag="line", children=[] if options & 1 else self.sequence(depth + 1))
        if tag == 2:
            face, code = self.u8() - 128, self.u16()
            original_code = code
            font = self.fonts.get(-face, {}) if face < 0 else {}
            verified_extra=face==11 and code in (0x22EF,0x2218,0x2229,0x222A)
            verified_text=face<0 and font.get('name','').casefold()=='times new roman' and code==ord('-')
            if (face < 0 and not verified_text) or (face == 11 and not verified_extra) or code < 256 and (face in (4,5) or face == 6 and chr(code).isalpha()):
                self.warn("MTEF_CHAR_ENCODING", f"Legacy character {code} uses an unresolved symbolic font position", start, typeface=face, fontName=font.get("name"))
                code = None
            return dict(tag="char", code=code, face=face,
                        spacing="medium" if face==24 and original_code==0xEB04 else None,
                        fontPosition=original_code if code is None else None,
                        legacyCode=original_code,
                        embellishments=self.sequence(depth + 1) if options & 2 else [])
        if tag == 3:
            selector, variation, specific = self.u8(), self.u8(), self.u8()
            children = self.sequence(depth + 1)
            canonical = self.template(selector, variation)
            if canonical and selector in (18,19,20):
                glyph=children[1] if len(children)>1 else {}
                if glyph.get('tag')!='char' or glyph.get('code')!={18:0x2190,19:0x2192,20:0x2194}[selector]:
                    canonical=None
                else:
                    empty=dict(tag='line',children=[])
                    children=([children[0],empty] if variation==0 else [empty,children[0]])+children[1:]
            if canonical and selector in (29,35):
                valid=len(children)==4 and all(slot.get('tag')=='line' for slot in children[:3])
                if valid:
                    glyph=children[3]
                    valid=glyph.get('tag')=='char' and glyph.get('code')=={29:0x2211,35:0x222A}[selector]
                if valid and variation==0:
                    valid=not children[2]['children']
                if valid and variation==2:
                    valid=not children[1]['children'] and not children[2]['children']
                if not valid:
                    canonical=None
            if canonical and selector==42:
                glyph=children[3] if len(children)>3 else {}
                if glyph.get('tag')=='line' and len(glyph.get('children',[]))==1:
                    glyph=glyph['children'][0]
                if glyph.get('tag')!='char':
                    canonical=None
            if canonical and selector==41:
                self.layout_notes.append('Legacy diagonal fraction geometry is represented as a mathematical fraction.')
            if canonical is None:
                canonical = (100 + selector, variation)
                self.warn("MTEF_LEGACY_TEMPLATE_UNSUPPORTED", f"Legacy template {selector} variation {variation} retains its source children", start, selector=selector, variation=variation)
            return dict(tag="template", selector=canonical[0], variation=canonical[1],
                        options=specific, legacySelector=selector, legacyVariation=variation,
                        children=children)
        if tag == 4:
            horizontal, vertical = self.u8(), self.u8()
            if options & 2:
                self.ruler(depth)
            return dict(tag="pile", horizontal=horizontal, vertical=vertical, children=self.sequence(depth + 1))
        if tag == 5:
            self.take(3)
            rows, columns = self.u8(), self.u8()
            partitions = self.take((rows + 4) // 4) + self.take((columns + 4) // 4)
            if any(partitions):
                self.warn("MTEF_MATRIX_PARTITIONS", "Legacy matrix partition lines are retained in evidence but not reproduced in LaTeX", start)
            return dict(tag="matrix", rows=rows, columns=columns, children=self.sequence(depth + 1))
        return dict(tag="embellishment", value=self.u8())

    @staticmethod
    def template(selector, variation):
        if 0 <= selector <= 5 and variation in (0, 1, 2):
            return selector, (3, 1, 2)[variation]
        if selector in (6, 7) and variation == 0:
            return selector, 3
        if selector == 13 and variation in (0, 1):
            return 10, variation
        if selector == 14 and variation in (0, 1):
            return 11, 0
        if selector in (15, 44) and variation in (0, 1, 2):
            return (28, 27, 29)[variation], int(selector == 44)
        if selector in (16, 17) and variation in (0, 1):
            return selector - 4, variation
        if selector in (18,19,20) and variation in (0,1):
            return 14,{18:0x10,19:0x20,20:0x30}[selector]|(4 if variation==0 else 8)
        if selector in (29,35) and variation in (0,1,2):
            return (16 if selector==29 else 19),(0x50,0x70,0x40)[variation]
        if selector==41 and variation==0:
            return 11,1
        if selector==42 and variation==0:
            return 21,0x20
        if selector == 39 and variation in (0, 1, 2):
            return 23, (0x20, 0x10, 0x30)[variation]
        if selector in (46, 47) and variation in (0, 1, 2):
            return 31, (1, 2, 3)[variation] | (4 if selector == 46 else 0)
        return None
