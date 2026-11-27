from collections import Counter
from dataclasses import dataclass
from hashlib import sha256
import re

VERSION = "latex-readability-v2"
FUNCTIONS = frozenset("sin cos tan cot sec csc sinh cosh tanh coth arcsin arccos arctan log ln exp lim limsup liminf max min sup inf det gcd ker dim arg deg hom Pr".split())
SYMBOL_TERMINATORS = FUNCTIONS | frozenset("alpha beta gamma delta epsilon varepsilon zeta eta theta vartheta iota kappa lambda mu nu xi pi varpi rho varrho sigma varsigma tau upsilon phi varphi chi psi omega Gamma Delta Theta Lambda Xi Pi Sigma Upsilon Phi Psi Omega leq geq neq approx cong equiv propto in notin ni subset supset subseteq supseteq cup cap emptyset forall exists neg wedge vee oplus otimes perp parallel mid infty partial nabla to leftarrow leftrightarrow Rightarrow Leftarrow Leftrightarrow mapsto uparrow downarrow ldots cdots vdots ddots aleph hbar ell Re Im angle times cdot pm mp div ast ll gg".split())
INFIX_SYMBOLS = frozenset("leq geq neq approx cong equiv propto in notin ni subset supset subseteq supseteq cup cap wedge vee oplus otimes perp parallel mid to leftarrow leftrightarrow Rightarrow Leftarrow Leftrightarrow mapsto times cdot pm mp div ast ll gg".split())
MATH_ARGUMENTS = frozenset("frac sqrt overset underset overline underline overbrace underbrace widehat widetilde hat tilde dot ddot dddot ddddot vec overrightarrow overleftarrow overleftrightarrow underrightarrow underleftarrow underleftrightarrow boxed phantom mathbf mathit mathbb mathcal mathfrak mathtt mathsf boldsymbol".split())
KNOWN_COMMANDS = SYMBOL_TERMINATORS | MATH_ARGUMENTS | FUNCTIONS | frozenset("text mathrm operatorname begin end left right middle limits nolimits sum prod coprod int iint iiint oint bigcup bigcap bigvee bigwedge bigoplus bigotimes prime frown leftharpoonup rightharpoonup rightleftarrows leftrightarrows rightleftharpoons leftrightharpoons lvert rvert Vert langle rangle lfloor rfloor lceil rceil lbrack rbrack quad qquad mspace hspace not backslash textbackslash textasciicircum textasciitilde sim".split())
MATH_ENVIRONMENTS = frozenset("matrix gathered aligned alignedat array split cases pmatrix bmatrix Bmatrix vmatrix Vmatrix smallmatrix equation equation* eqnarray eqnarray* align align* gather gather* multline multline*".split())
MARKER = re.compile(r"\[(?:(?:OMML|MTEF|AxMath|AXMATH|EQ|unresolved)\b|未解码)")
SINGLE_SCRIPT_ATOM = re.compile(r"[A-Za-z0-9]\Z")


def script_base(text):
    return text if SINGLE_SCRIPT_ATOM.fullmatch(text) else "{" + text + "}"


def root_index(text):
    return "[" + script_base(text) + "]"


def math_fence(left, body, right):
    left_separator = " " if left.startswith("\\") and left[-1:].isalpha() else ""
    right_separator = " " if right.startswith("\\") and right[-1:].isalpha() else ""
    return r"\left" + left + left_separator + body + r"\right" + right + right_separator


@dataclass
class Token:
    kind: str
    text: str
    children: list | None = None


def _previous_nonspace(tokens, index):
    index -= 1
    while index >= 0 and tokens[index].kind == "raw" and not tokens[index].text.strip():
        index -= 1
    return tokens[index] if index >= 0 else None


def _tokens(text):
    position, count = 0, 0

    def sequence(depth=0):
        nonlocal position, count
        if depth > 128:
            raise ValueError("nesting-budget")
        result = []
        while position < len(text):
            start = position
            char = text[position]
            if char == "}":
                if not depth:
                    raise ValueError("unbalanced-braces")
                position += 1
                return result
            if char == "%":
                raise ValueError("unsupported-comment")
            if char == "{":
                position += 1
                children = sequence(depth + 1)
                previous = _previous_nonspace(result, len(result))
                if (previous and previous.kind == "command" and previous.text in {"begin", "end"}
                        and text[start + 1:position - 1] not in MATH_ENVIRONMENTS):
                    raise ValueError("unsupported-environment")
                result.append(Token("group", text[start:position], children))
            elif char == "\\":
                position += 1
                if position == len(text):
                    raise ValueError("unfinished-escape")
                if text[position].isascii() and text[position].isalpha():
                    while position < len(text) and text[position].isascii() and text[position].isalpha():
                        position += 1
                    name = text[start + 1:position]
                    if name in {"verb", "def", "newcommand", "catcode", "csname"}:
                        raise ValueError("unsupported-lexical-command")
                    if name not in KNOWN_COMMANDS:
                        raise ValueError("unknown-command")
                    result.append(Token("command", name))
                else:
                    position += 1
                    result.append(Token("escape", text[start:position]))
            else:
                while position < len(text) and text[position] not in "{}\\%":
                    position += 1
                result.append(Token("raw", text[start:position]))
            count += 1
            if count > 100000:
                raise ValueError("token-budget")
        if depth:
            raise ValueError("unbalanced-braces")
        return result

    return sequence()


def _literal(group, style):
    if MARKER.search(group.text):
        return False
    if style == "mathrm":
        return all(token.kind == "raw" and all(char.isalnum() for char in token.text)
                   for token in group.children) and bool(group.children)
    return bool(group.children) and all(token.kind == "raw" and not any(char in token.text for char in "$_^&") or token.kind == "escape" and token.text in
                                       {r"\{", r"\}", r"\_", r"\%", r"\&", r"\#", r"\$"}
                                       for token in group.children)


def normalize_latex(text):
    evidence = dict(version=VERSION, inputSha256=sha256(text.encode()).hexdigest(), changes={})
    if len(text) > 1_000_000:
        evidence.update(status="skipped", reason="text-budget")
        return dict(text=text, provenance=evidence)
    try:
        tokens = _tokens(text)
    except ValueError as error:
        evidence.update(status="skipped", reason=str(error))
        return dict(text=text, provenance=evidence)
    changes = Counter()
    simplify_scripts = not re.search(r"\\begin\s*\{(?:array|alignedat)\}", text)

    def opaque_argument(tokens, index):
        previous = _previous_nonspace(tokens, index)
        if (previous and previous.kind == "raw" and previous.text.strip() == "*"
                and index >= 2):
            previous = _previous_nonspace(tokens, index - 1)
        return previous and previous.kind == "command" and previous.text not in MATH_ARGUMENTS

    def script_atom(group):
        depth = 1
        while len(group.children) == 1 and group.children[0].kind == "group":
            group = group.children[0]
            depth += 1
        body = group.text[1:-1]
        return (body, depth) if SINGLE_SCRIPT_ATOM.fullmatch(body) else (None, 0)

    def scripted(tokens, index):
        while index < len(tokens):
            token = tokens[index]
            if token.kind == "raw" and not token.text.strip() or token.kind == "command" and token.text in {"limits", "nolimits"}:
                index += 1
            else:
                break
        return index < len(tokens) and tokens[index].kind == "raw" and tokens[index].text.lstrip().startswith(("_", "^", "'"))

    def render(tokens):
        result, index = [], 0
        while index < len(tokens):
            token = tokens[index]
            if token.kind == "command" and token.text in {"text", "mathrm"} and index + 1 < len(tokens) and tokens[index + 1].kind == "group":
                style, group = token.text, tokens[index + 1]
                body, end = group.text[1:-1], index + 2
                if (style == "mathrm" and len(group.children) == 2
                        and group.children[0].kind == "command" and group.children[0].text in SYMBOL_TERMINATORS
                        and group.children[1].kind == "group" and not group.children[1].children):
                    body = "\\" + group.children[0].text
                    changes["remove-symbol-terminator"] += 1
                if _literal(group, style) and not scripted(tokens, end):
                    while (end + 1 < len(tokens) and tokens[end].kind == "command" and tokens[end].text == style
                           and tokens[end + 1].kind == "group" and _literal(tokens[end + 1], style)
                           and not scripted(tokens, end + 2)):
                        body += tokens[end + 1].text[1:-1]
                        end += 2
                        changes["merge-" + style] += 1
                result.append("\\" + style + "{" + body + "}")
                index = end
                continue
            if (token.kind == "command" and token.text in SYMBOL_TERMINATORS and index + 1 < len(tokens)
                    and tokens[index + 1].kind == "group" and not tokens[index + 1].children
                    and not scripted(tokens, index + 2)):
                following = tokens[index + 2] if index + 2 < len(tokens) else None
                if (token.text in INFIX_SYMBOLS and following and following.kind == "raw"
                        and following.text[:1].isascii() and following.text[:1].isalpha()):
                    result.append("\\" + token.text + " ")
                    index += 2
                    changes["replace-infix-terminator"] += 1
                    continue
                if not (following and following.kind == "raw" and
                        (following.text[:1].isalpha() or not following.text[:1].isascii())):
                    result.append("\\" + token.text)
                    index += 2
                    changes["remove-symbol-terminator"] += 1
                    continue
            if token.kind == "group":
                previous = tokens[index - 1] if index else None
                atom, depth = script_atom(token)
                following = tokens[index + 1] if index + 1 < len(tokens) else None
                adjacent = (following and following.kind == "raw" and following.text
                            and (following.text[0].isalnum() or not following.text[0].isascii()
                                 or re.match(r"\.[0-9]", following.text)))
                if (simplify_scripts and previous and previous.kind == "raw"
                        and previous.text.rstrip().endswith(("_", "^"))
                        and atom is not None):
                    result.append("{" + atom + "}" if adjacent else atom)
                    changes["remove-single-script-braces"] += depth - bool(adjacent)
                else:
                    result.append(token.text if opaque_argument(tokens, index) else "{" + render(token.children) + "}")
            else:
                result.append("\\" + token.text if token.kind == "command" else token.text)
            index += 1
        return "".join(result)

    output = render(tokens)
    evidence.update(status="applied" if output != text else "unchanged", changes={key: count for key, count in changes.items() if count})
    return dict(text=output, provenance=evidence)
