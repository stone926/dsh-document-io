import re
import unicodedata
from .omml_latex import latex_text
from .latex_readability import normalize_latex, root_index

PROFILE = "word-eq-static-v2"
REFERENCE = "https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/1ed1a602-444f-40a4-a056-47f49f911a0a"


def classify_field(instruction):
    match = re.match(r"\s*([A-Za-z]+|=)", instruction)
    name = match.group(1).upper() if match else ""
    classes = {"EQ": "math", "=": "numbering", "SEQ": "numbering", "AUTONUM": "numbering",
               "AUTONUMLGL": "numbering", "AUTONUMOUT": "numbering", "PAGE": "numbering", "NUMPAGES": "numbering",
               "REF": "cross-reference", "PAGEREF": "cross-reference", "NOTEREF": "cross-reference",
               "INCLUDETEXT": "external", "INCLUDEPICTURE": "external", "DDE": "external", "DDEAUTO": "external",
               "LINK": "external", "DATABASE": "external", "RD": "external",
               "DATE": "date", "TIME": "date", "CREATEDATE": "date", "SAVEDATE": "date", "PRINTDATE": "date",
               "QUOTE": "literal"}
    return dict(fieldType=name, fieldClass=classes.get(name, "unknown"))


class EqUnsupported(ValueError):
    def __init__(self, code, message, offset):
        super().__init__(message)
        self.code, self.offset = code, offset


class Parser:
    def __init__(self, source, start):
        self.source, self.index, self.nodes = source, start, 0
        self.literal_escape_positions = set()

    def fail(self, code, message):
        raise EqUnsupported(code, message, self.index)

    def spaces(self):
        while self.index < len(self.source) and self.source[self.index].isspace():
            self.index += 1

    def sequence(self, depth=0, grouped=False, array_literals=False):
        if depth > 32:
            self.fail("EQ_DEPTH_LIMIT", "EQ nesting exceeds the static profile depth budget.")
        items, literal, positions = [], [], []
        parentheses = 0
        def flush():
            if literal:
                items.append(dict(kind="literal", text="".join(literal), positions=list(positions)))
                literal.clear()
                positions.clear()
        while self.index < len(self.source):
            c = self.source[self.index]
            if grouped and c in ",;)" and not parentheses:
                break
            if c in "()":
                if not array_literals or c == ")" and not parentheses:
                    self.fail("EQ_UNESCAPED_PARENTHESIS", "Literal parentheses must be escaped outside array labels.")
                parentheses += 1 if c == "(" else -1
                if parentheses > 32:
                    self.fail("EQ_DEPTH_LIMIT", "EQ array label nesting exceeds the static profile depth budget.")
            if parentheses and c in ",;":
                self.fail("EQ_SEPARATOR_AMBIGUOUS", "Separators within array label parentheses must be escaped.")
            if c != "\\":
                literal.append(c)
                positions.append(self.index)
                self.index += 1
                continue
            if self.index + 1 < len(self.source) and self.source[self.index + 1] in "\\(),;":
                self.literal_escape_positions.add(self.index)
                literal.append(self.source[self.index + 1])
                positions.append(self.index + 1)
                self.index += 2
                continue
            flush()
            items.append(self.command(depth + 1))
        flush()
        if parentheses:
            self.fail("EQ_UNESCAPED_PARENTHESIS", "Array label parentheses are unbalanced.")
        if items and items[0]["kind"] == "literal":
            node = items[0]
            count = len(node["text"]) - len(node["text"].lstrip())
            node["text"], node["positions"] = node["text"][count:], node["positions"][count:]
        if items and items[-1]["kind"] == "literal":
            node = items[-1]
            count = len(node["text"].rstrip())
            node["text"], node["positions"] = node["text"][:count], node["positions"][:count]
        return items

    def command(self, depth):
        self.nodes += 1
        if self.nodes > 4096:
            self.fail("EQ_NODE_LIMIT", "EQ switches exceed the static profile node budget.")
        match = re.match(r"\\([A-Za-z]+)", self.source[self.index:])
        if not match:
            self.fail("EQ_SWITCH_INVALID", "Invalid EQ switch.")
        name = match.group(1).lower()
        self.index += len(match.group())
        if name not in {"f", "r", "x", "o", "s", "a", "b"}:
            self.fail("EQ_SWITCH_UNSUPPORTED", "Unsupported EQ switch: \\" + name)
        options = []
        self.spaces()
        while self.index < len(self.source) and self.source[self.index] == "\\":
            match = re.match(r"\\([A-Za-z]+)(-?\d+)?", self.source[self.index:])
            if not match:
                self.fail("EQ_OPTION_INVALID", "Invalid EQ switch option.")
            option = (match.group(1).lower(), match.group(2))
            options.append(option)
            self.index += len(match.group())
            if name == "b" and option[0] in {"lc", "rc", "bc"}:
                if option[1] is not None or self.source[self.index:self.index + 1] != "\\" or self.index + 1 >= len(self.source):
                    self.fail("EQ_BRACKET_CHARACTER_INVALID", "EQ bracket character requires one escaped source character.")
                options[-1] = (option[0], self.source[self.index + 1])
                self.index += 2
            self.spaces()
        if self.index >= len(self.source) or self.source[self.index] != "(":
            self.fail("EQ_ARGUMENTS_MISSING", "EQ switch requires parenthesized source arguments.")
        self.index += 1
        arguments, separators = [], set()
        while True:
            arguments.append(self.sequence(depth, grouped=True, array_literals=name == "a"))
            if self.index >= len(self.source):
                self.fail("EQ_ARGUMENTS_UNTERMINATED", "EQ arguments have no closing delimiter.")
            c = self.source[self.index]
            self.index += 1
            if c == ")":
                break
            separators.add(c)
        if len(separators) > 1:
            self.fail("EQ_SEPARATOR_AMBIGUOUS", "Mixed EQ argument separators require source locale evidence.")
        return dict(kind=name, options=options, arguments=arguments)


def literal(nodes):
    return "".join(n["text"] for n in nodes).strip() if all(n["kind"] == "literal" for n in nodes) else None


def render(nodes, styles=None):
    styles = styles or {}
    def recurse(value):
        return render(value, styles)
    def source_script(value):
        if literal(value) in (None, ""):
            return None
        found = {styles.get(p, {}).get("vertAlign", "baseline") for n in value for c, p in zip(n["text"], n["positions"]) if not c.isspace()}
        return next(iter(found)) if len(found) == 1 else None
    result = []
    for node in nodes:
        kind = node["kind"]
        if kind == "literal":
            groups = []
            for c, p in zip(node["text"], node["positions"]):
                style = styles.get(p, {})
                if str(style.get("position", "0")) not in ("0", "None", ""):
                    raise EqUnsupported("EQ_TEXT_POSITION_UNSUPPORTED", "Explicit run displacement is not inferred as a mathematical script.", p)
                script = style.get("vertAlign", "baseline")
                if script not in {"baseline", "superscript", "subscript"}:
                    raise EqUnsupported("EQ_TEXT_STYLE_UNSUPPORTED", "Unknown instruction run script style.", p)
                if groups and groups[-1][0] == script:
                    groups[-1][1].append(c)
                else:
                    groups.append([script, [c]])
            for script, chars in groups:
                value = "".join(chars)
                if script == "baseline":
                    result.append(latex_text(value))
                else:
                    result.append(("{}" if not result else "") + ("^" if script == "superscript" else "_") + "{" + latex_text(value) + "}")
            continue
        args, options = node["arguments"], node["options"]
        def fail(message):
            raise EqUnsupported("EQ_PATTERN_UNSUPPORTED", message, 0)
        if kind == "f" and not options and len(args) == 2 and all(literal(a) != "" for a in args):
            result.append(r"\frac{" + recurse(args[0]) + "}{" + recurse(args[1]) + "}")
        elif kind == "r" and not options and len(args) in {1, 2}:
            index, body = (None, args[0]) if len(args) == 1 else (args[0], args[1])
            if literal(body) == "":
                fail("Empty EQ radicand.")
            result.append(r"\sqrt" + (root_index(recurse(index)) if index and literal(index) != "" else "") + "{" + recurse(body) + "}")
        elif kind == "x" and options == [("to", None)] and len(args) == 1 and literal(args[0]) != "":
            result.append(r"\overline{" + recurse(args[0]) + "}")
        elif kind == "a":
            selected = {}
            for option, value in options:
                if option in selected or option not in {"al", "ac", "ar", "co", "vs", "hs"}:
                    fail("EQ array options are unsupported or repeated.")
                if option in {"al", "ac", "ar"} and value is not None or option in {"co", "vs", "hs"} and (value is None or len(value) > 3 or not 0 <= int(value) <= 127):
                    fail("EQ array option requires a bounded source value.")
                selected[option] = value
            if sum(k in selected for k in ("al", "ac", "ar")) > 1:
                fail("EQ array alignment options conflict.")
            columns = int(selected.get("co") or 1)
            if columns < 1 or len(args) % columns or any(literal(a) == "" for a in args):
                fail("EQ array requires nonempty cells and complete rows.")
            cells = [recurse(a) for a in args]
            alignment = "l" if "al" in selected else "r" if "ar" in selected else "c"
            rows = [" & ".join(cells[i:i + columns]) for i in range(0, len(cells), columns)]
            result.append(r"\begin{array}{" + alignment * columns + "}" + r" \\ ".join(rows) + r"\end{array}")
        elif kind == "b" and len(args) == 1 and literal(args[0]) != "":
            selected = {}
            for option, value in options:
                if option in selected or option not in {"lc", "rc", "bc"} or value not in {"(", ")", "[", "]", "{", "}", "|", " "}:
                    fail("EQ bracket options or characters are outside the static profile.")
                selected[option] = value
            if "bc" in selected and len(selected) != 1:
                fail("EQ bracket options conflict.")
            if selected and "bc" not in selected and set(selected) != {"lc", "rc"}:
                fail("A single-sided EQ bracket option requires verified defaults for the opposite side.")
            left = selected.get("lc", selected.get("bc", "("))
            right = selected.get("rc", {"(": ")", "[": "]", "{": "}"}.get(left, left))
            delimiters = {" ": ".", "{": r"\{", "}": r"\}"}
            result.append(r"\left" + delimiters.get(left, left) + recurse(args[0]) + r"\right" + delimiters.get(right, right))
        elif kind == "o" and options == [("al", None)] and len(args) == 2 and {source_script(a) for a in args} == {"superscript", "subscript"}:
            for a in args:
                for n in a:
                    if any(str(styles.get(p, {}).get("position", "0")) not in ("0", "None", "") for p in n["positions"]):
                        fail("EQ script overstrike contains additional run displacement.")
            scripts = {source_script(a): latex_text(literal(a)) for a in args}
            result.append("{}^{" + scripts["superscript"] + "}_{" + scripts["subscript"] + "}")
        elif kind == "o" and options in ([], [("ac", None)]) and len(args) == 2:
            accents = [n for n in args[1] if n["kind"] != "literal" or n["text"].strip()]
            if len(accents) != 1 or accents[0]["kind"] != "s" or literal(args[0]) == "":
                fail("Only the centered base/raised-arrow EQ overstrike pattern is admitted.")
            accent = accents[0]
            if len(accent["arguments"]) != 1 or literal(accent["arguments"][0]) != "→" or len(accent["options"]) != 1:
                fail("EQ overstrike accent is outside the raised-arrow profile.")
            option, points = accent["options"][0]
            if option != "up" or points is not None and (len(points) > 3 or not 1 <= int(points) <= 127):
                fail("EQ arrow must use a positive bounded upward offset.")
            result.append(r"\overrightarrow{" + recurse(args[0]) + "}")
        else:
            fail("EQ switch options or argument structure are outside the static profile: " + kind)
    return "".join(result)


def convert_eq(instruction, instruction_runs=None):
    provenance = dict(backend="word-eq-static-latex", profile=PROFILE, activation="none", reference=REFERENCE,
                      correctness="not-independently-verified", layout="not-reconstructed")
    result = dict(status="partial", sourceText=instruction.strip(), diagnostics=[], provenance=provenance)
    try:
        match = re.match(r"\s*EQ\b", instruction, re.I)
        if not match:
            raise EqUnsupported("EQ_FIELD_TYPE_INVALID", "Instruction is not an EQ field.", 0)
        if len(instruction) > 65536:
            raise EqUnsupported("EQ_LENGTH_LIMIT", "EQ instruction exceeds the static interpretation character budget.", 0)
        if any(0xE000 <= ord(c) <= 0xF8FF or 0xF0000 <= ord(c) <= 0x10FFFD or unicodedata.category(c) in {"Cc", "Cs", "Cf"} and c not in "\t\r\n" for c in instruction):
            raise EqUnsupported("EQ_CHARACTER_UNRESOLVED", "EQ contains unresolved private-use or control characters.", 0)
        styles = {}
        if instruction_runs:
            provenance["instructionStyleSource"] = "source-run-character-ranges"
        previous = 0
        for run in instruction_runs or []:
            start, end = run.get("start"), run.get("end")
            if not isinstance(start, int) or not isinstance(end, int) or start != previous or not start <= end <= len(instruction):
                raise EqUnsupported("EQ_STYLE_SPAN_INVALID", "Instruction run ranges must cover the source in order.", previous)
            styles.update((p, run.get("style", {})) for p in range(start, end))
            previous = end
        if instruction_runs and previous != len(instruction):
            raise EqUnsupported("EQ_STYLE_SPAN_INVALID", "Instruction run ranges do not cover the complete source.", previous)
        parser = Parser(instruction, match.end())
        nodes = parser.sequence()
        def literal_positions(values):
            for node in values:
                if node["kind"] == "literal":
                    yield from node["positions"]
                else:
                    for argument in node["arguments"]:
                        yield from literal_positions(argument)
        content_positions = set(literal_positions(nodes)) | parser.literal_escape_positions
        if any(p not in content_positions and not instruction[p].isspace() and (
                style.get("vertAlign", "baseline") != "baseline" or str(style.get("position", "0")) not in ("0", "None", ""))
                for p, style in styles.items()):
            raise EqUnsupported("EQ_STRUCTURE_STYLE_UNSUPPORTED", "Run scripts or displacement on structural instruction characters require additional source interpretation.", 0)
        value = render(nodes, styles).strip()
        if not value:
            raise EqUnsupported("EQ_CONTENT_EMPTY", "EQ instruction contains no displayed source content.", match.end())
        readable = normalize_latex(value)
        provenance["readability"] = readable["provenance"]
        result.update(status="converted", text=readable["text"])
    except EqUnsupported as error:
        result["diagnostics"].append(dict(code=error.code, message=str(error), offset=error.offset))
    return result
