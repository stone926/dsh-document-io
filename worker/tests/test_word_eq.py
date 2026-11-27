import pytest
from dsh_document_worker.word_eq import classify_field, convert_eq


@pytest.mark.parametrize("instruction", [r"EQ \b\lc\{(x)", r"EQ \b\rc\)(x)"])
def test_single_sided_bracket_defaults_remain_unverified(instruction):
    result = convert_eq(instruction)
    assert result["status"] == "partial"
    assert "text" not in result
    assert result["diagnostics"][0]["code"] == "EQ_PATTERN_UNSUPPORTED"


@pytest.mark.parametrize("instruction,expected", [
    (r" EQ \f(1,2) ", r"\frac{1}{2}"),
    (r"eq \F(1;\r(3,x))", r"\frac{1}{\sqrt[3]{x}}"),
    (r"EQ \r(n],x)", r"\sqrt[{n]}]{x}"),
    (r"EQ \r(x)", r"\sqrt{x}"),
    (r"EQ \r(,a+b)", r"\sqrt{a+b}"),
    (r"EQ \x\to(z)", r"\overline{z}"),
    (r"EQ \o(AB,\s\up6(→))", r"\overrightarrow{AB}"),
    (r"EQ \o\ac(v,\s\up(→))", r"\overrightarrow{v}"),
    (r"EQ \a\vs4\al\co1(x,y)", r"\begin{array}{l}x \\ y\end{array}"),
    (r"EQ \a\co2\ar\hs4(a,b,c,d)", r"\begin{array}{rr}a & b \\ c & d\end{array}"),
    (r"EQ \b\lc\(\rc\)(\a\vs4\al\co1(1－\f(1,i)))", r"\left(\begin{array}{l}1－\frac{1}{i}\end{array}\right)"),
    (r"EQ \b\lc\{\rc\ (\a\al(实数(b＝0),虚数(b≠0)))", r"\left\{\begin{array}{l}\text{实数}(b＝0) \\ \text{虚数}(b\neq0)\end{array}\right."),
])
def test_exact_source_structures(instruction, expected):
    value = convert_eq(instruction)
    assert value["status"] == "converted"
    assert value["text"] == expected
    assert value["diagnostics"] == []
    assert value["sourceText"] == instruction.strip()
    assert value["provenance"]["activation"] == "none"


def test_eq_readability_keeps_original_instruction_and_structural_grouping():
    instruction = "EQ \\f(α,β+中文)"
    result = convert_eq(instruction)
    assert result["text"] == r"\frac{\alpha}{\beta+\text{中文}}"
    assert result["sourceText"] == instruction
    assert result["provenance"]["readability"]["version"] == "latex-readability-v2"


@pytest.mark.parametrize("instruction", [
    r"EQ \unknown(x)", r"EQ \f(x)", r"EQ \f(,x)", r"EQ \f(1,2",
    r"EQ \o(x,y)", r"EQ \o\al(x,\s\up6(→))", r"EQ \o(x,\s\do6(→))",
    r"EQ \o(x,\s\up0(→))", r"EQ \o(x,\s\up6(¯))", r"EQ \s\up6(2)",
    r"EQ \x\to\bo(z)", r"EQ \x(z)", r"EQ \a\co2(x,y,z)",
    r"EQ \a\co0(x)", r"EQ \a\vs128(x)", r"EQ \a\vs-1(x)", r"EQ \a\al\ar(x)",
    r"EQ \a\co1\co2(x,y)", r"EQ \a(x,)", r"EQ \b\lc\q(x)",
    r"EQ \b(x,y)", r"EQ \b\lc\(\bc\[(x)", r"EQ \a(label(x,y)",
    r"EQ \o\al(n,1)",
    r"EQ \f(1,2;3)", r"EQ \f((x),y)", "EQ \uf001", "EQ",
    "EQ " + r"\r(" * 34 + "x" + ")" * 34,
    "EQ \\o(x,\\s\\up" + "9" * 4500 + "(→))", "EQ x\u200ey",
])
def test_uninterpreted_source_is_preserved_without_candidate_math(instruction):
    value = convert_eq(instruction)
    assert value["status"] == "partial"
    assert "text" not in value
    assert value["sourceText"] == instruction.strip()
    assert value["diagnostics"]


def test_literal_tex_commands_are_not_admitted_as_commands():
    value = convert_eq(r"EQ \input(secret)")
    assert value["status"] == "partial"
    literal = convert_eq(r"EQ \f(\,\(\),2)")
    assert literal["status"] == "converted"
    assert literal["text"] == r"\frac{,()}{2}"


@pytest.mark.parametrize("instruction,kind,name", [
    (" eq \\f(1,2)", "math", "EQ"), ("= 1 \\* GB3", "numbering", "="),
    ("REF x", "cross-reference", "REF"), ("DDEAUTO shell", "external", "DDEAUTO"),
    ("INCLUDETEXT x", "external", "INCLUDETEXT"), ("DATE", "date", "DATE"),
    ("unknown x", "unknown", "UNKNOWN"),
    ("QUOTE", "literal", "QUOTE"),
])
def test_field_classification_is_metadata_only(instruction, kind, name):
    assert classify_field(instruction) == dict(fieldClass=kind, fieldType=name)


def styled_overstrike(instruction, first="superscript", second="subscript"):
    start = instruction.index("(") + 1
    separator = instruction.index(",")
    end = instruction.index(")")
    return [dict(start=0, end=start, style={}), dict(start=start, end=separator, style={"vertAlign": first}),
            dict(start=separator, end=separator + 1, style={}), dict(start=separator + 1, end=end, style={"vertAlign": second}),
            dict(start=end, end=len(instruction), style={})]


@pytest.mark.parametrize("instruction,first,second", [(r"EQ \o\al(n,1)", "superscript", "subscript"), (r"EQ \o\al(1,n)", "subscript", "superscript")])
def test_overstrike_scripts_require_source_run_styles(instruction, first, second):
    assert convert_eq(instruction)["status"] == "partial"
    value = convert_eq(instruction, styled_overstrike(instruction, first, second))
    assert value["status"] == "converted"
    assert value["text"] == "{}^n_1"


def test_source_style_ranges_and_offsets_are_not_guessed():
    instruction = r"EQ \o\al(n,1)"
    runs = styled_overstrike(instruction)
    runs[1]["style"]["position"] = "2"
    assert convert_eq(instruction, runs)["status"] == "partial"
    runs[1]["start"] += 1
    assert convert_eq(instruction, runs)["diagnostics"][0]["code"] == "EQ_STYLE_SPAN_INVALID"
    assert convert_eq(instruction, styled_overstrike(instruction, "superscript", "superscript"))["status"] == "partial"


def test_instruction_scripts_inside_fraction_preserve_the_source_scope():
    instruction = r"EQ \f(i2,1)"
    index = instruction.index("2")
    runs = [dict(start=0, end=index, style={}), dict(start=index, end=index + 1, style={"vertAlign": "superscript"}),
            dict(start=index + 1, end=len(instruction), style={})]
    value = convert_eq(instruction, runs)
    assert value["text"] == r"\frac{i^2}{1}"


def test_styling_structural_instruction_characters_is_not_flattened():
    instruction = r"EQ \f(1,2)"
    value = convert_eq(instruction, [dict(start=0, end=len(instruction), style={"vertAlign": "superscript"})])
    assert value["status"] == "partial"
    assert value["diagnostics"][0]["code"] == "EQ_STRUCTURE_STYLE_UNSUPPORTED"


def test_corpus_nested_classification_array_keeps_every_branch_and_label():
    instruction = r"eq \b\lc\{\rc\ (\a\vs4\al\co1(实数(b＝0),虚数(b≠0)\b\lc\{\rc\ (\a\vs4\al\co1(纯虚数(a＝0),非纯虚数(a≠0)))))"
    value = convert_eq(instruction)
    assert value["status"] == "converted"
    assert value["text"] == (r"\left\{\begin{array}{l}\text{实数}(b＝0) \\ \text{虚数}(b\neq0)"
        r"\left\{\begin{array}{l}\text{纯虚数}(a＝0) \\ \text{非纯虚数}(a\neq0)\end{array}\right.\end{array}\right.")
