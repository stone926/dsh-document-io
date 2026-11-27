import pytest

from dsh_document_worker.omml_latex import convert_omml, latex_text, M_NAMES, W_NAMES, W14_NAME


M = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def test_declared_symbol_run_decodes_before_latex_and_keeps_evidence():
    word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    source = f'<m:oMath xmlns:m="{M}" xmlns:w="{word}"><m:r><w:rPr><w:rFonts w:ascii="SymbolMT" w:hAnsi="SymbolMT"/></w:rPr><m:t>\uf0ce\uf0cd\uf0ec</m:t></m:r></m:oMath>'
    result = convert_omml(source)
    assert result["text"] == r"\in\subseteq{}⎧"
    assert result["diagnostics"] == []
    assert len(result["provenance"]["symbolMappings"]) == 3
    assert result["provenance"]["symbolMappings"][2]["component"] is True


def test_unresolved_pua_and_empty_source_have_distinct_reasons():
    unresolved = convert_omml(f'<m:oMath xmlns:m="{M}"><m:r><m:t>\uf779</m:t></m:r></m:oMath>')
    assert unresolved["text"] == r"\text{[U+F779]}"
    assert unresolved["diagnostics"][0]["code"] == "SYMBOL_PUA_UNMAPPED"
    empty = convert_omml(f'<m:oMath xmlns:m="{M}"><m:r><m:t/></m:r></m:oMath>')
    assert empty["text"] == r"\text{[OMML source empty]}"
    assert empty["diagnostics"][0]["reason"] == "source-has-no-equation-content"


def test_unicode_divides_glyph_is_supported_as_an_explicit_absolute_value_delimiter():
    xml=f'<m:oMath xmlns:m="{M}"><m:d><m:dPr><m:begChr m:val="∣"/><m:endChr m:val="∣"/></m:dPr><m:e><m:r><m:t>z</m:t></m:r></m:e></m:d></m:oMath>'
    result=convert_omml(xml)
    assert result['text']==r'\left|z\right|'


def test_split_function_name_runs_use_structural_function_evidence():
    name = ''.join('<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>'+c+'</m:t></m:r>' for c in 'cos')
    source = '<m:func><m:fName>'+name+'</m:fName><m:e><m:r><m:t>x</m:t></m:r></m:e></m:func>'
    result = convert(source)
    assert result['text'] == r'\cos {x}' and result['sourceCoverage'] == 'accounted'
    result = convert(name)
    assert result['text'] == r'\mathrm{cos}'
    assert result['provenance']['readability']['changes'] == {'merge-mathrm': 2}


def test_adjacent_omml_prose_merges_without_changing_partial_markers():
    result = convert('<m:r><m:t>汉</m:t></m:r><m:r><m:t>字</m:t></m:r>')
    assert result['text'] == r'\text{汉字}'
    assert result['sourceCoverage']=='accounted' and not result['diagnostics']


def test_fullwidth_parentheses_and_combining_overline_preserve_boolean_structure():
    complement = '<m:acc><m:accPr><m:chr m:val="\u0305"/></m:accPr><m:e>' + run("A+B") + '</m:e></m:acc>'
    source = '<m:d><m:dPr><m:begChr m:val="（"/><m:endChr m:val="）"/></m:dPr><m:e>' + complement + '</m:e></m:d>'
    result = convert(source)
    assert result["text"] == r"\left(\overline{A+B}\right)"
    assert result["sourceCoverage"] == "accounted" and not result["diagnostics"]
    assert any("Fullwidth delimiter" in note for note in result["provenance"]["layoutNotes"])


def styled_run(fill, word_namespace=None):
    word_namespace = word_namespace or sorted(W_NAMES)[0]
    return f'<m:r xmlns:w="{word_namespace}" xmlns:w14="{W14_NAME}"><w:rPr>{fill}</w:rPr><m:t>x</m:t></m:r>'


@pytest.mark.parametrize("word_namespace", sorted(W_NAMES))
@pytest.mark.parametrize("fill", [
    '<w14:textFill><w14:solidFill><w14:schemeClr w14:val="tx1"/></w14:solidFill></w14:textFill>',
    '<w14:textFill><w14:solidFill><w14:srgbClr w14:val="1A2b3C"/></w14:solidFill></w14:textFill>',
    '<w14:textFill><w14:solidFill/></w14:textFill>',
    '<w14:textFill/>',
])
def test_word_run_solid_fill_is_source_retained_appearance(fill, word_namespace):
    result = convert(styled_run(fill, word_namespace))
    assert result["text"] == "x"
    assert result["sourceCoverage"] == "accounted" and not result["diagnostics"]
    assert any("Word 2010 text fill" in note for note in result["provenance"]["layoutNotes"])
    assert result["provenance"]["wordRunAppearance"][0]["paths"] == [[0, 0, 0]]
    assert "textFill" in result["provenance"]["wordRunAppearance"][0]["sourceXml"]


def test_word_control_run_solid_fill_is_appearance_context():
    fill = '<w14:textFill><w14:solidFill><w14:schemeClr w14:val="accent2"/></w14:solidFill></w14:textFill>'
    source = f'<m:acc><m:accPr><m:ctrlPr xmlns:w="{sorted(W_NAMES)[0]}" xmlns:w14="{W14_NAME}"><w:rPr>{fill}</w:rPr></m:ctrlPr></m:accPr><m:e>{run("x")}</m:e></m:acc>'
    result = convert(source)
    assert result["text"] == r"\widehat{x}"
    assert result["sourceCoverage"] == "accounted" and not result["diagnostics"]


def test_identical_word_fill_metadata_is_deduplicated_with_all_source_paths():
    fill = '<w14:textFill><w14:solidFill><w14:schemeClr w14:val="tx1"/></w14:solidFill></w14:textFill>'
    result = convert(styled_run(fill) + styled_run(fill))
    assert result["text"] == "xx" and result["sourceCoverage"] == "accounted"
    records = result["provenance"]["wordRunAppearance"]
    assert len(records) == 1 and records[0]["paths"] == [[0, 0, 0], [1, 0, 0]]
    assert len(result["provenance"]["layoutNotes"]) == 5


@pytest.mark.parametrize("fill,needle,literal", [
    ('<w14:textFill><w14:solidFill><w14:schemeClr w14:val="unknown"/></w14:solidFill></w14:textFill>', "unsupported Word fill color schemeClr", ""),
    ('<w14:textFill><w14:solidFill><w14:schemeClr val="tx1"/></w14:solidFill></w14:textFill>', "unsupported Word fill color schemeClr", ""),
    ('<w14:textFill extra="unexpected"><w14:solidFill/></w14:textFill>', "unsupported attributes on Word fill textFill", ""),
    ('<w14:textFill><w14:solidFill/><w14:solidFill/></w14:textFill>', "duplicate Word fill choice textFill", ""),
    ('<w14:textFill><w14:solidFill><w14:schemeClr w14:val="tx1"><w14:future>SECRET</w14:future></w14:schemeClr></w14:solidFill></w14:textFill>', "unsupported Word fill schemeClr/future", "SECRET"),
    ('<w14:textFill><w14:solidFill><w14:schemeClr w14:val="tx1">SECRET</w14:schemeClr></w14:solidFill></w14:textFill>', "unexpected XML text", "SECRET"),
    ('<w14:textFill><w14:solidFill><w14:schemeClr w14:val="tx1"/>SECRET</w14:solidFill></w14:textFill>', "unexpected XML tail text", "SECRET"),
    ('<w14:textFill><w14:solidFill><m:r><m:t>SECRET</m:t></m:r></w14:solidFill></w14:textFill>', "unsupported Word fill solidFill/r", "SECRET"),
    ('<w14:textFill><w14:solidFill><schemeClr xmlns="urn:foreign" val="tx1">SECRET</schemeClr></w14:solidFill></w14:textFill>', "unsupported Word fill solidFill/schemeClr", "SECRET"),
])
def test_word_fill_unexpected_content_remains_visible_and_source_bound(fill, needle, literal):
    result = convert(styled_run(fill))
    assert result["sourceCoverage"] == "partial"
    assert needle in result["text"] and literal in result["text"]
    assert any(d["message"] == needle and d["sourceXml"] and isinstance(d["path"], list) for d in result["diagnostics"])


@pytest.mark.parametrize("wrapper", ["{fill}", "<m:r>{fill}<m:t>x</m:t></m:r>", "<m:r><m:rPr>{fill}</m:rPr><m:t>x</m:t></m:r>", "<w:rPr>{fill}</w:rPr>"])
def test_word_fill_names_are_not_recognized_outside_word_run_properties(wrapper):
    fill = f'<w14:textFill xmlns:w14="{W14_NAME}"><w14:solidFill><w14:schemeClr w14:val="tx1"/></w14:solidFill></w14:textFill>'
    source = f'<m:oMath xmlns:m="{M}" xmlns:w="{sorted(W_NAMES)[0]}">{wrapper.format(fill=fill)}</m:oMath>'
    result = convert_omml(source)
    assert result["sourceCoverage"] == "partial"
    assert "textFill" in result["text"]


def test_foreign_text_fill_name_is_not_accepted_in_word_run_properties():
    fill = '<textFill xmlns="urn:foreign"><solidFill><schemeClr val="tx1"/></solidFill></textFill>'
    result = convert(styled_run(fill))
    assert result["sourceCoverage"] == "partial" and "uninterpreted textFill" in result["text"]


def run(text):
    return "<m:r><m:t>" + text + "</m:t></m:r>"


def convert(xml, namespace=M):
    return convert_omml(f'<m:oMath xmlns:m="{namespace}">{xml}</m:oMath>')


@pytest.mark.parametrize("namespace", sorted(M_NAMES))
def test_nested_fraction_scripts_radical_and_strict_namespace(namespace):
    source = "<m:f><m:num><m:sSup><m:e>" + run("x") + "</m:e><m:sup>" + run("2") + "</m:sup></m:sSup></m:num><m:den><m:rad><m:deg>" + run("3") + "</m:deg><m:e>" + run("y") + "</m:e></m:rad></m:den></m:f>"
    result = convert(source, namespace)
    assert result["text"] == r"\frac{x^2}{\sqrt[3]{y}}"
    assert result["diagnostics"] == []
    assert result["sourceCoverage"] == "accounted"


@pytest.mark.parametrize("base,expected", [("z", "z_1"), ("xy", "{xy}_1"), ("x'", "{x'}_1")])
def test_source_script_base_retains_compound_binding(base, expected):
    result = convert(f'<m:sSub><m:e>{run(base)}</m:e><m:sub>{run("1")}</m:sub></m:sSub>')
    assert result["text"] == expected
    assert result["sourceCoverage"] == "accounted"


def test_nested_source_scripts_retain_outer_base_group():
    inner = f'<m:sSub><m:e>{run("z")}</m:e><m:sub>{run("1")}</m:sub></m:sSub>'
    result = convert(f'<m:sSup><m:e>{inner}</m:e><m:sup>{run("2")}</m:sup></m:sSup>')
    assert result["text"] == "{z_1}^2"


def test_named_source_delimiters_do_not_absorb_adjacent_variables():
    source = f'<m:d><m:dPr><m:begChr m:val="⟨"/><m:endChr m:val="⟩"/></m:dPr><m:e>{run("x")}</m:e></m:d>{run("y")}'
    result = convert(source)
    assert result["text"] == r"\left\langle x\right\rangle y"
    assert result["sourceCoverage"] == "accounted"


@pytest.mark.parametrize("kind,expected", [("bar", r"\frac{n}{k}"), ("noBar", r"\genfrac{}{}{0pt}{}{n}{k}"), ("lin", "{n}/{k}"), ("skw", r"{}^n\! / \!{}_k")])
def test_fraction_types(kind, expected):
    result = convert(f'<m:f><m:fPr><m:type m:val="{kind}"/></m:fPr><m:num>{run("n")}</m:num><m:den>{run("k")}</m:den></m:f>')
    assert result["text"] == expected
    assert not result["diagnostics"]


def test_hidden_degree_and_nary_limits_obey_source_visibility():
    result = convert(f'<m:rad><m:radPr><m:degHide/></m:radPr><m:deg>{run("3")}</m:deg><m:e>{run("x")}</m:e></m:rad>')
    assert result["text"] == r"\sqrt{x}"
    assert not result["diagnostics"]
    result = convert(f'<m:nary><m:naryPr><m:chr m:val="∑"/><m:subHide/><m:supHide/></m:naryPr><m:sub>{run("i=1")}</m:sub><m:sup>{run("n")}</m:sup><m:e>{run("x")}</m:e></m:nary>')
    assert result["text"] == r"\sum {x}"
    assert not result["diagnostics"]


def test_hidden_script_and_visible_degree_markup_are_not_lossy():
    result = convert(f'<m:sSub><m:sSubPr><m:subHide m:val="1"/></m:sSubPr><m:e>{run("A")}</m:e><m:sub>{run("hidden")}</m:sub></m:sSub>')
    assert result["text"] == "A"
    assert not result["diagnostics"]
    result = convert(f'<m:rad><m:radPr><m:degHide/></m:radPr><m:deg m:val="3"/><m:e>{run("x")}</m:e></m:rad>')
    assert result["text"] == r"\sqrt{x}"
    assert not result["diagnostics"]


@pytest.mark.parametrize("placement", [None, "subSup", "undOvr"])
def test_nary_limits_are_scripts_without_a_placement_command(placement):
    properties = '<m:chr m:val="∑"/>' + (f'<m:limLoc m:val="{placement}"/>' if placement else "")
    source = (f'<m:nary><m:naryPr>{properties}</m:naryPr><m:sub>{run("i=1")}</m:sub><m:sup>{run("n")}</m:sup>'
              f'<m:e>{run("x")}</m:e></m:nary>')
    result = convert(source)
    assert result["text"] == r"\sum_{i=1}^n {x}"
    assert "limits" not in result["text"]
    assert not result["diagnostics"]
    notes = result["provenance"]["layoutNotes"]
    assert any(f"naryPr/limLoc={placement}:" in note for note in notes) == bool(placement)


def test_union_nary_uses_large_operator_without_display_limit_placement():
    source = f'<m:nary><m:naryPr><m:chr m:val="∪"/></m:naryPr><m:e>{run("A")}</m:e></m:nary>'
    result = convert_omml(f'<m:oMathPara xmlns:m="{M}"><m:oMath>{source}</m:oMath></m:oMathPara>')
    assert result["text"] == r"\bigcup {A}"
    assert not result["diagnostics"]


def test_delimiter_multiple_arguments_and_absent_end_character():
    source = f'<m:d><m:dPr><m:begChr m:val="{{"/><m:endChr/><m:sepChr m:val=";"/></m:dPr><m:e>{run("x")}</m:e><m:e>{run("y")}</m:e></m:d>'
    assert convert(source)["text"] == r"\left\{x;y\right."


def test_matrix_and_equation_arrays_keep_rows_and_cells():
    source = f'<m:d><m:dPr><m:begChr m:val="["/><m:endChr m:val="]"/></m:dPr><m:e><m:m><m:mr><m:e>{run("a")}</m:e><m:e>{run("b")}</m:e></m:mr><m:mr><m:e>{run("c")}</m:e><m:e>{run("d")}</m:e></m:mr></m:m></m:e></m:d>'
    assert convert(source)["text"] == r"\left[\begin{matrix}a & b \\ c & d\end{matrix}\right]"
    assert convert(f'<m:eqArr><m:e>{run("a=b")}</m:e><m:e>{run("c=d")}</m:e></m:eqArr>')["text"] == r"\begin{gathered}a=b \\ c=d\end{gathered}"


@pytest.mark.parametrize("source,expected", [
    (f'<m:acc><m:e>{run("x")}</m:e></m:acc>', r"\widehat{x}"),
    (f'<m:acc><m:accPr><m:chr m:val="⃗"/></m:accPr><m:e>{run("x")}</m:e></m:acc>', r"\vec{x}"),
    (f'<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>{run("x")}</m:e></m:bar>', r"\overline{x}"),
    (f'<m:groupChr><m:e>{run("x+y")}</m:e></m:groupChr>', r"\underbrace{x+y}"),
    (f'<m:sPre><m:sub>{run("i")}</m:sub><m:sup>{run("j")}</m:sup><m:e>{run("x")}</m:e></m:sPre>', r"{}_i^j{x}"),
    (f'<m:limLow><m:e>{run("lim")}</m:e><m:lim>{run("n→∞")}</m:lim></m:limLow>', r"\underset{n\to\infty}{lim}"),
    (f'<m:borderBox><m:e>{run("x")}</m:e></m:borderBox>', r"\boxed{x}"),
    (f'<m:phant><m:e>{run("x")}</m:e></m:phant>', r"{x}"),
    (f'<m:phant><m:phantPr><m:show m:val="0"/></m:phantPr><m:e>{run("x")}</m:e></m:phant>', r"\phantom{x}"),
])
def test_common_decorations_and_scripts(source, expected):
    result = convert(source)
    assert result["text"] == expected
    assert not result["diagnostics"]


@pytest.mark.parametrize("properties,expected", [("", r"\overline{x}"), ("<m:barPr/>", r"\underline{x}"), ("<m:barPr><m:pos/></m:barPr>", r"\underline{x}")])
def test_bar_container_presence_has_distinct_specification_defaults(properties, expected):
    assert convert(f'<m:bar>{properties}<m:e>{run("x")}</m:e></m:bar>')["text"] == expected


@pytest.mark.parametrize("name,expected", [("sin", r"\sin {x}"), ("exp", r"\exp {x}"), ("custom", r"\operatorname{custom} {x}")])
def test_functions_do_not_insert_extra_parentheses(name, expected):
    result = convert(f'<m:func><m:fName>{run(name)}</m:fName><m:e>{run("x")}</m:e></m:func>')
    assert result["text"] == expected
    assert not result["diagnostics"]


def test_function_name_style_and_normal_text_do_not_depend_on_other_diagnostics():
    source = '<m:func><m:fName><m:r><m:rPr><m:sty m:val="b"/></m:rPr><m:t>sin</m:t></m:r></m:fName><m:e>' + run("x") + '</m:e></m:func>'
    assert convert(source)["text"] == r"\mathbf{sin} {x}"
    source = '<m:future/>' + '<m:r><m:rPr><m:nor/></m:rPr><m:t>ordinary text</m:t></m:r>'
    assert r"\text{ordinary text}" in convert(source)["text"]


@pytest.mark.parametrize("property,expected", [('m:sty m:val="b"', r"\mathbf{x}"), ('m:sty m:val="p"', r"\mathrm{x}"), ('m:scr m:val="double-struck"', r"\mathbb{x}"), ('m:nor', r"\text{x}")])
def test_math_run_styles(property, expected):
    result = convert(f'<m:r><m:rPr><{property}/></m:rPr><m:t>x</m:t></m:r>')
    assert result["text"] == expected
    assert not result["diagnostics"]


def test_unicode_symbols_cjk_and_tex_injection_are_escaped():
    assert latex_text("ℱ⊆ℝ") == r"\mathcal{F}\subseteq{}\mathbb{R}"
    assert latex_text("α+β=中文") == r"\alpha{}+\beta{}=\text{中文}"
    assert latex_text(r"\input{bad}_%&#$") == r"\backslash{}input\{bad\}\_\%\&\#\$"
    assert latex_text("𝐀+𝑥") == r"\mathbf{A}+x"
    result = convert(run("a\uf779b"))
    assert r"\text{[U+F779]}" in result["text"]
    assert result["diagnostics"][0]["code"] == "SYMBOL_PUA_UNMAPPED"


ITALIC_S, ITALIC_A, ITALIC_X = "\U0001d446", "\U0001d434", "\U0001d465"
ITALIC_ALPHA, ITALIC_BETA, PLANCK_H = "\U0001d6fc", "\U0001d6fd", chr(0x210e)


@pytest.mark.parametrize("source,expected", [
    (ITALIC_S, "S"), ("\U0001d44e\U0001d44f", "ab"),
    (ITALIC_ALPHA, r"\alpha{}"), (ITALIC_ALPHA + ITALIC_X, r"\alpha{}x"), ("\U0001d6e4", r"\Gamma{}"),
    ("\U0001d499", r"\boldsymbol{x}"), ("\U0001d736", r"\boldsymbol{\alpha{}}"),
    (PLANCK_H, "h"), ("\U0001d460\U0001d461" + PLANCK_H, "sth"),
])
def test_serif_italic_alphanumerics_emit_their_base_without_a_font_wrapper(source, expected):
    assert latex_text(source) == expected
    assert "mathit" not in latex_text(source)


@pytest.mark.parametrize("source,expected", [
    ("\U0001d400", r"\mathbf{A}"), ("\U0001d6a8", r"\mathbf{" + chr(0x391) + "}"),
    ("\U0001d538", r"\mathbb{A}"), ("\U0001d49c", r"\mathcal{A}"), ("\U0001d4d0", r"\boldsymbol{\mathcal{A}}"),
    ("\U0001d504", r"\mathfrak{A}"), ("\U0001d56c", r"\boldsymbol{\mathfrak{A}}"),
    ("\U0001d68a", r"\mathtt{a}"), ("\U0001d5ba", r"\mathsf{a}"), ("\U0001d622", r"\mathsf{a}"),
    ("\U0001d5ee", r"\boldsymbol{\mathsf{a}}"), ("\U0001d656", r"\boldsymbol{\mathsf{a}}"),
    (chr(0x210f), r"\hbar{}"), (chr(0x211d), r"\mathbb{R}"),
])
def test_other_alphanumeric_families_keep_their_font_command(source, expected):
    assert latex_text(source) == expected


def test_italic_alphanumeric_runs_convert_to_plain_identifiers_and_scripts():
    script = f"<m:sSub><m:e>{run(ITALIC_S)}</m:e><m:sub>{run(ITALIC_A)}</m:sub></m:sSub>"
    assert convert(script)["text"] == "S_A"
    assert convert(run(ITALIC_ALPHA + ITALIC_X))["text"] == r"\alpha{}x"
    assert convert(run(ITALIC_ALPHA + "+" + ITALIC_BETA))["text"] == r"\alpha+\beta"
    assert convert(run("\U0001d460\U0001d461" + PLANCK_H))["text"] == "sth"
    assert convert(run("\U0001d499"))["text"] == r"\boldsymbol{x}"
    upright = '<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>eV</m:t></m:r>'
    assert convert(run("\U0001d438") + upright)["text"] == r"E\mathrm{eV}"


def test_degree_sign_preserves_raised_unicode_glyph_and_macro_boundaries():
    assert latex_text("30°") == "30°"
    assert convert(run("30°"))["text"] == "30°"
    assert latex_text("Δ") + latex_text("E") == r"\Delta{}E"
    assert convert(run("ω") + run("r"))["text"] == r"\omega{}r"


@pytest.mark.parametrize("source,needle", [
    ('<m:future foo="1">before<m:r><m:t>x</m:t></m:r>after</m:future>', "uninterpreted future"),
    (f'<m:f><m:num>{run("x")}</m:num></m:f>', "missing den"),
    (f'<m:f><m:num>{run("a")}</m:num><m:num>{run("b")}</m:num><m:den>{run("c")}</m:den></m:f>', "duplicate num"),
    (f'<m:rad><m:radPr><m:degHide m:val="nonsense"/></m:radPr><m:e>{run("x")}</m:e></m:rad>', "unsupported property degHide"),
    (f'<m:r><m:rPr><m:future m:val="value"/></m:rPr><m:t>x</m:t></m:r>', "unsupported rPr/future"),
    (f'<m:rad><m:radPr><m:subHide/></m:radPr><m:e>{run("x")}</m:e></m:rad>', "unsupported radPr/subHide"),
    ('<m:r><m:t>a<m:future><m:t>b</m:t></m:future>c</m:t></m:r>', "child inside math text"),
])
def test_unknown_or_invalid_source_is_visible_and_source_bound(source, needle):
    result = convert(source)
    assert needle in result["text"]
    assert result["sourceCoverage"] == "partial"
    assert result["diagnostics"]
    for diagnostic in result["diagnostics"]:
        assert isinstance(diagnostic["path"], list)
        assert diagnostic["sourceXml"]


def test_matrix_literal_text_tails_and_unequal_rows_are_not_lost():
    source = f'<m:m><m:mr>ROW_LITERAL<m:e>{run("a")}</m:e></m:mr>ROW_TAIL<m:mr><m:e>{run("b")}</m:e><m:e>{run("c")}</m:e></m:mr></m:m>'
    result = convert(source)
    assert "ROW\\_LITERAL" in result["text"] and "ROW\\_TAIL" in result["text"]
    assert "ragged matrix rows" in result["text"]
    assert result["sourceCoverage"] == "partial"


def test_foreign_namespaces_are_not_interpreted_as_omml():
    result = convert('<f xmlns="urn:foreign"><num>x</num><den>y</den></f>')
    assert r"\frac" not in result["text"]
    assert "uninterpreted f" in result["text"] and "x" in result["text"] and "y" in result["text"]


@pytest.mark.parametrize("source", ['<!DOCTYPE x [<!ENTITY y "x">]><m:oMath xmlns:m="' + M + '">&y;</m:oMath>', '<not-math/>'])
def test_unsafe_or_nonmath_xml_is_rejected(source):
    with pytest.raises(Exception):
        convert_omml(source)
