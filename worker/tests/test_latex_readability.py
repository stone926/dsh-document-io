import pytest

from dsh_document_worker.latex_readability import normalize_latex, script_base, root_index, math_fence, VERSION


@pytest.mark.parametrize("source,expected", [
    (r"\mathrm{c}\mathrm{o}\mathrm{s}", r"\mathrm{cos}"),
    (r"\text{汉}\text{字}", r"\text{汉字}"),
    (r"\text{a\{}\text{\}b}", r"\text{a\{\}b}"),
    (r"\frac{\mathrm{a}\mathrm{b}}{\text{长}\text{度}}", r"\frac{\mathrm{ab}}{\text{长度}}"),
    (r"\alpha{}+\beta{}=\pi{}", r"\alpha+\beta=\pi"),
    (r"\sin{}37°", r"\sin37°"),
    (r"\mathrm{a}\mathrm{b}\mathrm{c}^{2}", r"\mathrm{ab}\mathrm{c}^2"),
    (r"z_{1}", r"z_1"), (r"x^{2}", r"x^2"), (r"x_{i}^{n}", r"x_i^n"),
    (r"z_{{{1}}}", r"z_1"), (r"z_{{1}}2", r"z_{1}2"),
    (r"x^{y_{1}}", r"x^{y_1}"), (r"x_{i_{j}}+z_{2}", r"x_{i_j}+z_2"),
    (r"z_ {1}", r"z_ 1"), (r"x_{i} y^{2}", r"x_i y^2"),
    (r"\sum_{i=1}^{n}x_{i}", r"\sum_{i=1}^{n}x_i"),
    (r"\frac{x_{1}}{y^{2}}", r"\frac{x_1}{y^2}"),
    (r"\sqrt[{n_{1}}]{x^{2}}", r"\sqrt[{n_1}]{x^2}"),
    (r"\begin{matrix}x_{1}&x_{2}\\x_{3}&x_{4}\end{matrix}", r"\begin{matrix}x_1&x_2\\x_3&x_4\end{matrix}"),
    (r"\mathrm{a}\mathrm{b}_{x}", r"\mathrm{a}\mathrm{b}_x"),
    (r"\mathrm{a}\mathrm{b} ^{x}", r"\mathrm{a}\mathrm{b} ^x"),
    (r"\mathrm{a}\mathrm{b}\limits_{x}", r"\mathrm{a}\mathrm{b}\limits_x"),
    (r"\text{甲}\text{乙}_{x}", r"\text{甲}\text{乙}_x"),
    (r"\alpha{}_{x}", r"\alpha{}_x"),
    (r"z_1\pm{}z_2=(a\pm{}c)+(b\pm{}d)i", r"z_1\pm z_2=(a\pm c)+(b\pm d)i"),
    (r"\Delta>0\Leftrightarrow{}m^{2}<4", r"\Delta>0\Leftrightarrow m^2<4"),
    (r"a\mp{}b\in{}R", r"a\mp b\in R"),
    (r"\mathrm{\pi{}}", r"\mathrm{\pi}"),
    (r"\mathrm{\pi{}}^{2}", r"\mathrm{\pi}^2"),
    (r"{\mathrm{\pi{}}}^{2}", r"{\mathrm{\pi}}^2"),
])
def test_counted_safe_cleanup_is_idempotent(source, expected):
    result = normalize_latex(source)
    assert result["text"] == expected
    assert result["provenance"]["version"] == VERSION
    assert result["provenance"]["changes"] and result["provenance"]["status"] == "applied"
    assert normalize_latex(expected)["text"] == expected


@pytest.mark.parametrize("source", [
    r"\mathrm{a}\mathrm{b}'",
    r"\alpha{}E", r"\alpha{}ο", r"\alpha{}汉", "\\alpha{}\u0301", r"\alpha{}'",
    r"\text{a{\text{b}}}\text{c}", r"\mathrm{a+}\mathrm{b}",
    r"\text{[MTEF missing slot]}\text{字}", r"\text{[OMML unknown]}\text{字}",
    r"\text{[AxMath unsupported]}\text{字}", r"\text{汉}\text{[EQ unknown]}",
    r"\text{a}\mathrm{b}", r"\text{a} \text{b}",
    r"\left. x\right.", r"\left( x\right)", r"\hat{}\sqrt{}\text{}",
    r"{}^{235}_{\mspace{6mu}\,92}\mathrm{U}",
    r"\overset{c}{\leftrightarrow}", r"\underset{d}{\rightleftarrows}",
    r"\custom{a}{\text{汉}\text{字}}", r"\text{$x$}\text{y}",
    r"\text{a}\text{b", r"\alpha{}%comment", r"\verb|{a}|",
    r"\begin{verbatim}\mathrm{a}\mathrm{b}\end{verbatim}",
    r"x_{12}", r"x_{ij}", r"x^{n+1}", r"x_{}", r"x^{}", r"{}_{12}",
    r"x_{\alpha}", r"x^{\prime}", r"x_{\neq}", r"x_{\notin}", r"x_{\sin}",
    r"x_{\mathbf{i}}", r"x_{\text{1}}", r"x_{i\,}", r"x_{ 1 }", r"x_{汉}",
    r"x^{+}", r"x_{]}", r"x_{1}2", r"x^{2}n", r"x_{i}j", "x_{i}\u0301", r"x^{2}.5",
    r"x\_{1}", r"x\^{2}", r"\frac{1}{2}", r"\sqrt[{3}]{x}",
    r"{x+y}^{2}z", r"\text{$x_{1}$}", r"\text {$x_{1}$}",
    r"\mathrm {x_{1}}", r"\operatorname {x_{1}}", r"\operatorname* {x_{1}}",
    r"\begin{array}{c@{x_{1}}}y_{2}\end{array}",
    r"\begin {array}[t]{c@{$x_{1}$}}y_{2}\end{array}",
    r"\begin{alignedat}{1}x_{2}\end{alignedat}",
    r"\begin {verbatim}x_{1}\end {verbatim}", r"\begin {notknown}x_{1}\end {notknown}",
    r"z_1\pm{}_{12}z_2", r"z_1\pm{}'z_2", r"\Leftrightarrow{}\limits_{12}x",
    r"\pm{}ο", r"\Leftrightarrow{}汉", "\\pm{}\u0301",
    r"\mathrm{\pi{}_{12}}", r"\mathrm{\pi{}'}", r"\mathrm{\pi{}x}",
    r"\mathrm{\sqrt{}}", r"\mathrm{\custom{}}", r"\text{\pi{}}",
    r"0.66\mspace{6mu}\mathrm{eV}", r"\leftarrow-\to",
])
def test_semantic_and_lexical_boundaries_stay_exact(source):
    assert normalize_latex(source)["text"] == source


def test_bounded_input_and_depth_stay_exact():
    for source in ("a" * 1_000_001, "{" * 129 + "x" + "}" * 129):
        result = normalize_latex(source)
        assert result["text"] == source and result["provenance"]["status"] == "skipped"


def test_script_cleanup_records_removed_groups_and_preserves_evidence():
    result = normalize_latex(r"x_{{1}}+y^{2}+z_{12}+z_{1}2")
    assert result["text"] == r"x_1+y^2+z_{12}+z_{1}2"
    assert result["provenance"]["changes"] == {"remove-single-script-braces": 3}
    assert normalize_latex(result["text"])["provenance"]["changes"] == {}


def test_infix_separator_keeps_command_tokens_and_style_script_nuclei():
    source = r"z_1\pm{}z_2\Leftrightarrow{}\mathrm{\pi{}}_{12}+{\mathrm{\pi{}}}^{2}"
    result = normalize_latex(source)
    assert result["text"] == r"z_1\pm z_2\Leftrightarrow\mathrm{\pi}_{12}+{\mathrm{\pi}}^2"
    assert result["provenance"]["changes"] == {
        "replace-infix-terminator": 1, "remove-symbol-terminator": 3,
        "remove-single-script-braces": 1,
    }
    assert normalize_latex(result["text"])["text"] == result["text"]


@pytest.mark.parametrize("source,expected", [
    ("x", "x"), ("1", "1"), ("", "{}"), ("xy", "{xy}"),
    ("x+y", "{x+y}"), ("x_1", "{x_1}"), ("x'", "{x'}"),
    (r"\alpha{}", r"{\alpha{}}"), (r"\mathbf{x}", r"{\mathbf{x}}"),
])
def test_source_defined_base_only_ungroups_single_ordinary_atom(source, expected):
    assert script_base(source) == expected


@pytest.mark.parametrize("source,expected", [("3", "[3]"), ("n", "[n]"),
    ("12", "[{12}]"), ("n+1", "[{n+1}]"), ("n]", "[{n]}]"),
    (r"\text{[EQ unknown]}", r"[{\text{[EQ unknown]}}]"),
])
def test_source_defined_root_index_keeps_optional_argument_boundary(source, expected):
    assert root_index(source) == expected


def test_fences_remove_only_generated_spaces_and_keep_command_boundaries():
    assert math_fence("(", r"x\,y", ")") == r"\left(x\,y\right)"
    assert math_fence(r"\{", "x", r"\}") == r"\left\{x\right\}"
    assert math_fence(r"\langle", "x", r"\rangle") + "y" == r"\left\langle x\right\rangle y"


def test_word_fingerprint_hashes_the_readability_module_and_the_math_converters():
    from hashlib import sha256
    from pathlib import Path
    import dsh_document_worker.latex_readability as readability
    from dsh_document_worker.word_protocol import health
    word = health()["word"]
    assert word["mathHealth"]["backend"] == "omml-latex"
    assert word["mathHealth"]["state"] == word["mathHealth"]["textFallback"]["state"] == "ready"
    modules = word["modules"]
    assert {"latex_readability.py", "omml_latex.py", "symbol_maps.py", "word_mtef.py", "word_eq.py",
            "word_axmath.py"} <= set(modules)
    assert modules["latex_readability.py"] == sha256(Path(readability.__file__).read_bytes()).hexdigest()


@pytest.mark.parametrize("source,expected", [
    (r"S_{A}=st\sum_{i=1}^{r} {x}", r"S_A=st\sum_{i=1}^r {x}"),
    (r"\alpha{}x", r"\alpha{}x"), (r"\alpha{}+\beta{}", r"\alpha+\beta"),
    (r"\boldsymbol{\alpha{}}", r"\boldsymbol{\alpha}"),
    (r"\mathrm{U}\to{}\mathrm{T}\mathrm{h}", r"\mathrm{U}\to\mathrm{Th}"), (r"\to{}x", r"\to x"),
])
def test_converter_output_without_italic_wrappers_or_limit_placement_stays_bound(source, expected):
    assert normalize_latex(source)["text"] == expected
