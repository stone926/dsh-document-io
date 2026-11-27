from base64 import b64encode
import hashlib
from io import BytesIO
import json
from pathlib import Path
import subprocess
import sys
import struct

import pytest

from dsh_document_worker import word_materializers as wm, symbol_maps
from dsh_document_worker.omml_latex import parse_omml


M = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def graph_object(kind, source_id="source-1", **attrs):
    return {"sourceId": source_id, "kind": kind, "route": "body/equations/1",
            "attributes": {"disposition": "unresolved", **attrs},
            "representationIds": [], "issueIds": []}


def graph(*objects):
    return {"objects": list(objects), "representations": [], "issues": []}


def equation(xml, source_id="equation-1", **attrs):
    obj = graph_object("equation", source_id, **attrs)
    obj["sourceXml"] = f'<m:oMath xmlns:m="{M}">{xml}</m:oMath>'
    return obj


def reading(value, obj):
    return next(rep for rep in value["representations"]
                if rep.get("role") == "reading" and rep["sourceId"] == obj["sourceId"])


def metafile_bytes(width=1000, height=500, *, emf=False):
    if emf:
        return struct.pack("<II8i4s", 1, 88, 0, 0, width, height,
                           0, 0, width * 2540 // 100, height * 2540 // 100, b" EMF") + bytes(44)
    header = struct.pack("<IHhhhhHI", 0x9AC6CDD7, 0, 0, 0, width, height, 1000, 0)
    checksum = 0
    for word in struct.unpack("<10H", header):
        checksum ^= word
    records = (struct.pack("<IHhh", 5, 0x020B, 0, 0)
               + struct.pack("<IHhh", 5, 0x020C, height, width)
               + struct.pack("<IHhhhh", 7, 0x041B, height, width, 0, 0)
               + struct.pack("<IH", 3, 0))
    return header + struct.pack("<H", checksum) + struct.pack("<HHHIHIH", 1, 9, 0x300, 9 + len(records) // 2, 0, 7, 0) + records


def standard_wmf_records(records, *, inside_padding=0, outside_padding=0):
    assert inside_padding % 2 == 0
    stream=b''.join(struct.pack('<IH',3+len(params)//2,function)+params for function,params in records)
    maximum=max(3+len(params)//2 for _,params in records)
    header=struct.pack('<HHHIHIH',1,9,0x300,9+(len(stream)+inside_padding)//2,0,maximum,0)
    return header+stream+bytes(inside_padding+outside_padding)


@pytest.fixture
def metafile_renderer(monkeypatch):
    from PIL import Image, WmfImagePlugin
    calls = []

    class Renderer:
        def open(self, image):
            pass

        def load(self, image):
            calls.append(dict(size=image.size, dpi=image.info["dpi"]))
            return Image.new("RGB", image.size, "red")

    monkeypatch.setattr(WmfImagePlugin, "_handler", Renderer())
    return calls


@pytest.mark.parametrize("emf,source_size,source_dpi", [(False, (72, 36), 72), (True, (100, 50), 100)])
def test_metafile_is_rerendered_at_explicit_resolution(metafile_renderer, emf, source_size, source_dpi):
    from PIL import Image
    data = metafile_bytes(100, 50, emf=True) if emf else metafile_bytes()
    result = wm.materialize_static_image(data, {})
    assert (result["width"], result["height"]) == (300, 150)
    assert metafile_renderer[0]["size"] == (300, 150)
    with Image.open(BytesIO(result["data"])) as output:
        assert output.size == (300, 150) and output.getpixel((0, 0)) == (255, 0, 0)
    evidence = result["provenance"]
    assert evidence["sourceFormat"] == ("EMF" if emf else "WMF")
    assert (evidence["sourceWidth"], evidence["sourceHeight"]) == source_size
    assert evidence["sourceDpi"] == source_dpi
    assert evidence["sourceBytes"] == len(data) and evidence["sourceSha256"] == hashlib.sha256(data).hexdigest()
    assert evidence["rasterization"]["dpiX"] == evidence["rasterization"]["dpiY"] == 300
    assert evidence["rasterization"]["budgetLimited"] is False


@pytest.mark.parametrize("emf,geometry,limits,expected", [
    (False, (31, 27), {"maxImageDimension": 17, "maxImagePixels": 255}, (17, 14)),
    (True, (30000, 1), {"maxImageDimension": 8192, "maxImagePixels": 10}, (10, 1)),
])
def test_metafile_plan_matches_node_with_public_decoder_interface(
        monkeypatch, metafile_renderer, emf, geometry, limits, expected):
    from PIL import Image

    original_open = Image.open

    class PublicMetafile:
        def __init__(self, image):
            self.image = image

        def __getattr__(self, name):
            if name.startswith("_"):
                raise AttributeError(name)
            return getattr(self.image, name)

        def __enter__(self):
            self.image.__enter__()
            return self

        def __exit__(self, *error):
            return self.image.__exit__(*error)

    def open_image(*args, **kwargs):
        image = original_open(*args, **kwargs)
        return PublicMetafile(image) if image.format == "WMF" else image

    monkeypatch.setattr(Image, "open", open_image)
    data = metafile_bytes(*geometry, emf=emf)
    result = wm.materialize_static_image(data, limits)
    source = json.dumps(dict(data=b64encode(data).decode("ascii"), limits=limits))
    planned = subprocess.run(["node", "--input-type=module", "--eval", """
        import { readFileSync } from 'node:fs';
        import { planWordImage } from './dist/word-images.js';
        const { data, limits } = JSON.parse(readFileSync(0, 'utf8'));
        process.stdout.write(JSON.stringify(await planWordImage(Buffer.from(data, 'base64'), limits, true)));
    """], cwd=Path(__file__).resolve().parents[2], input=source, text=True, capture_output=True, check=True, timeout=30)
    plan = json.loads(planned.stdout)
    assert plan["status"] == "ready"
    assert (result["width"], result["height"]) == (plan["width"], plan["height"]) == expected
    assert metafile_renderer[0]["size"] == expected
    with Image.open(BytesIO(result["data"])) as output:
        assert output.size == expected
    assert result["provenance"]["rasterization"] == plan["provenance"]["rasterization"]


def test_tiny_ole_metafile_preview_renders_minimum_long_edge(metafile_renderer):
    result = wm.materialize_static_image(metafile_bytes(180, 170), {})
    assert (result["provenance"]["sourceWidth"], result["provenance"]["sourceHeight"]) == (12, 12)
    assert result["width"] == 256 and result["height"] == 241
    assert metafile_renderer[0]["size"] == (256, 241)
    assert result["provenance"]["rasterization"]["dpiX"] > 300


@pytest.mark.parametrize("config", [
    {"maxImageDimension": 80}, {"maxImagePixels": 1000},
    {"maxImageDimension": 20, "maxImagePixels": 100},
])
def test_metafile_budget_limits_native_render_allocation(metafile_renderer, config):
    result = wm.materialize_static_image(metafile_bytes(), config)
    size = result["width"], result["height"]
    assert max(size) <= config.get("maxImageDimension", 8192)
    assert size[0] * size[1] <= config.get("maxImagePixels", 40000000)
    assert metafile_renderer[0]["size"] == size
    assert result["provenance"]["rasterization"]["budgetLimited"] is True


def test_very_thin_vector_obeys_area_budget_after_minimum_short_edge(metafile_renderer):
    result = wm.materialize_static_image(metafile_bytes(30000, 1, emf=True), {"maxImagePixels": 10})
    assert metafile_renderer[0]["size"] == (10, 1)
    assert result["width"] * result["height"] == 10


def test_bitmap_preserves_pixels_and_palette_transparency():
    from PIL import Image
    source = Image.new("P", (21, 11))
    source.putpalette([255, 0, 0, 0, 255, 0] + [0] * 762)
    source.putpixel((1, 1), 1)
    buffer = BytesIO()
    source.save(buffer, format="PNG", transparency=0)
    result = wm.materialize_static_image(buffer.getvalue(), {})
    with Image.open(BytesIO(result["data"])) as output:
        assert output.size == source.size
        assert output.getpixel((0, 0)) == (255, 0, 0, 0)
        assert output.getpixel((1, 1)) == (0, 255, 0, 255)
    assert result["provenance"]["isVector"] is False
    assert "rasterization" not in result["provenance"]


@pytest.mark.parametrize("format", ["PNG", "JPEG", "TIFF"])
def test_bitmap_formats_preserve_full_decoded_pixel_grid(format):
    from PIL import Image
    buffer = BytesIO()
    Image.new("RGB", (600, 310), "blue").save(buffer, format=format)
    data = buffer.getvalue()
    result = wm.materialize_static_image(data, {})
    with Image.open(BytesIO(data)) as source, Image.open(BytesIO(result["data"])) as output:
        assert output.size == source.size == (600, 310)
        assert output.tobytes() == source.convert("RGB").tobytes()
    assert result["provenance"]["sourceFormat"] == format


def test_missing_metafile_renderer_does_not_substitute_low_quality_preview(monkeypatch):
    from PIL import WmfImagePlugin
    monkeypatch.setattr(WmfImagePlugin, "_handler", None)
    with pytest.raises(OSError, match="cannot find loader"):
        wm.materialize_static_image(metafile_bytes(), {})


def test_static_image_failure_identifies_metafile_renderer_boundary(monkeypatch):
    from PIL import WmfImagePlugin
    monkeypatch.setattr(WmfImagePlugin, "_handler", None)
    data=metafile_bytes()
    with pytest.raises(OSError) as caught:
        wm.materialize_static_image(data,{})
    detail=wm.static_image_failure(data,caught.value)
    assert detail['sourceFormat']=='WMF'
    assert detail['failureStage']=='decode'
    assert detail['failureReason']=='metafile-renderer-unavailable'
    assert detail['sourceBytes']==len(data)
    assert detail['sourceSha256']==hashlib.sha256(data).hexdigest()


def test_static_image_failure_keeps_unknown_input_and_private_exception_text_bounded():
    detail=wm.static_image_failure(b'not an image', OSError('C:/private/credential'))
    assert detail['sourceFormat'] is None
    assert detail['failureStage']=='identify'
    assert detail['failureReason']=='format-unrecognized-or-invalid'
    assert 'private' not in str(detail)


def test_standard_wmf_uses_verified_logical_frame_without_inventing_physical_dpi(metafile_renderer):
    data=metafile_bytes()[22:]
    result=wm.materialize_static_image(data,{})
    assert (result['width'],result['height'])==(1024,512)
    evidence=result['provenance']
    assert evidence['sourceFormat']=='WMF'
    assert evidence['sourceContainer']=='standard-wmf'
    assert evidence['sourceDimensionsBasis']=='wmf-window-logical-units'
    assert evidence['sourceWidth']==1000 and evidence['sourceHeight']==500
    assert evidence['sourceSha256']==hashlib.sha256(data).hexdigest()
    assert evidence['rasterization']['logicalBounds']==[0,0,1000,500]
    assert evidence['rasterization']['policy']==wm.WORD_STANDARD_WMF_POLICY
    assert 'sourceDpi' not in evidence and 'dpiX' not in evidence['rasterization']


def test_standard_wmf_budget_is_applied_before_native_allocation(metafile_renderer):
    result=wm.materialize_static_image(metafile_bytes()[22:],{'maxImagePixels':200,'maxImageDimension':30})
    size=metafile_renderer[0]['size']
    assert size[0]*size[1]<=200 and max(size)<=30
    assert result['provenance']['rasterization']['budgetLimited']


@pytest.mark.parametrize('mutation', ['truncated','record-size','missing-frame','changed-frame','missing-eof','trailing-data'])
def test_standard_wmf_rejects_unverified_records_or_frame_before_native_render(metafile_renderer,mutation):
    data=bytearray(metafile_bytes()[22:])
    if mutation=='truncated':data=data[:-2]
    elif mutation=='record-size':struct.pack_into('<I',data,18,0xFFFFFFFF)
    elif mutation=='missing-frame':struct.pack_into('<H',data,32,0x0102)
    elif mutation=='changed-frame':
        struct.pack_into('<H',data,22,0x020C)
    elif mutation=='missing-eof':struct.pack_into('<H',data,len(data)-2,0x0102)
    else:
        data+=b'bad!'
        struct.pack_into('<I',data,6,len(data)//2)
    with pytest.raises(ValueError):wm.materialize_static_image(bytes(data),{})
    assert not metafile_renderer


def test_standard_wmf_accepts_only_bounded_zero_padding_outside_declared_stream(metafile_renderer):
    data=metafile_bytes()[22:]+b'\0'*200
    result=wm.materialize_static_image(data,{})
    assert result['provenance']['sourceBytes']==len(data)
    assert result['provenance']['rasterization']['ignoredTrailingZeroPaddingBytes']==200
    with pytest.raises(ValueError,match='trailing data'):
        wm.materialize_static_image(data+b'X',{})


def test_standard_wmf_late_first_origin_cannot_reframe_already_drawn_pixels(metafile_renderer):
    extent=(0x020C,struct.pack('<hh',500,1000))
    rectangle=(0x041B,struct.pack('<hhhh',400,900,0,0))
    origin=(0x020B,struct.pack('<hh',100,100))
    data=standard_wmf_records([extent,rectangle,origin,rectangle,(0,b'')])
    with pytest.raises(ValueError,match='origin changes'):
        wm.materialize_static_image(data,{})
    assert not metafile_renderer


def test_standard_wmf_origin_can_be_initialized_before_any_drawing(metafile_renderer):
    data=standard_wmf_records([(0x020C,struct.pack('<hh',500,1000)),
                              (0x020B,struct.pack('<hh',100,100)),
                              (0x041B,struct.pack('<hhhh',400,900,100,100)),(0,b'')])
    result=wm.materialize_static_image(data,{})
    assert result['provenance']['rasterization']['logicalBounds']==[100,100,1100,600]


@pytest.mark.parametrize('function,params',[
    (0x0211,struct.pack('<hh',10,10)),
    (0x0203,struct.pack('<h',7)),
    (0x030B,struct.pack('<hh',10,10)),
    (0x030C,struct.pack('<hh',10,10)),
    (0x0726,struct.pack('<HH',9,0)),
    (0x0127,struct.pack('<h',-1)),
    (0x0149,struct.pack('<h',1)),
])
def test_standard_wmf_mapping_and_aliased_function_types_are_gated_before_native_render(metafile_renderer,function,params):
    data=standard_wmf_records([(0x020B,struct.pack('<hh',0,0)),
                              (0x020C,struct.pack('<hh',500,1000)),
                              (function,params),(0x041B,struct.pack('<hhhh',400,900,0,0)),(0,b'')])
    with pytest.raises(ValueError,match='mapping changes|noncanonical type'):
        wm.materialize_static_image(data,{})
    assert not metafile_renderer


@pytest.mark.parametrize('inside,outside',[(2*1024*1024,0),(600*1024,600*1024)])
def test_standard_wmf_eof_padding_has_one_total_budget_inside_and_outside_declared_size(metafile_renderer,inside,outside):
    records=[(0x020B,struct.pack('<hh',0,0)),(0x020C,struct.pack('<hh',500,1000)),(0,b'')]
    data=standard_wmf_records(records,inside_padding=inside,outside_padding=outside)
    with pytest.raises(ValueError,match='total byte budget'):
        wm.materialize_static_image(data,{})
    assert not metafile_renderer


def test_standard_wmf_eof_padding_within_combined_budget_records_both_locations(metafile_renderer):
    records=[(0x020B,struct.pack('<hh',0,0)),(0x020C,struct.pack('<hh',500,1000)),(0,b'')]
    data=standard_wmf_records(records,inside_padding=256,outside_padding=768)
    result=wm.materialize_static_image(data,{})
    assert result['provenance']['rasterization']['ignoredTrailingZeroPaddingBytes']==1024


@pytest.mark.parametrize("config", [{"maxImagePixels": 200}, {"maxImageDimension": 20}, {"maxImageBytes": 1}])
def test_bitmap_over_budget_fails_instead_of_resizing(config):
    from PIL import Image
    buffer = BytesIO()
    Image.new("RGB", (21, 11), "red").save(buffer, format="PNG")
    with pytest.raises(wm.DocumentError, match="budget exceeded") as caught:
        wm.materialize_static_image(buffer.getvalue(), config)
    assert caught.value.code == "DOCUMENT_TOO_LARGE"


@pytest.mark.parametrize('standard',[False,True])
def test_native_windows_metafile_renderer_draws_at_planned_resolution(standard):
    from PIL import Image, WmfImagePlugin
    if not hasattr(Image.core, "drawwmf") or WmfImagePlugin._handler is None:
        pytest.skip("Pillow native Windows WMF renderer is unavailable")
    data=metafile_bytes()[22:] if standard else metafile_bytes()
    result = wm.materialize_static_image(data, {})
    with Image.open(BytesIO(result["data"])) as output:
        assert output.size == ((1024,512) if standard else (300,150))
        assert len(output.getcolors(output.width * output.height)) > 1


def test_symbol_mapping_matches_locked_reportlab_snapshot():
    from reportlab.pdfbase._fontdata_enc_symbol import SymbolEncoding
    from reportlab.pdfbase._glyphlist import _glyphname2unicode
    expected = {index: chr(_glyphname2unicode[name]) for index, name in enumerate(SymbolEncoding)
                if name in _glyphname2unicode and not symbol_maps.is_pua(chr(_glyphname2unicode[name]))}
    from dsh_document_worker.symbol_maps import SYMBOL_TECHNICAL_GLYPHS
    for byte, (glyph, value) in SYMBOL_TECHNICAL_GLYPHS.items():
        assert SymbolEncoding[byte] == glyph
        expected[byte] = value
    assert symbol_maps.SYMBOL_BYTES == expected


@pytest.mark.parametrize("font,code,text", [
    ("Symbol", "F0CD", "⊆"), ("symbol", "00C5", "⊕"),
    ("Symbol", "6EB6", "溶"), ("Wingdings 2", "F043", "\U0001F449"),
    ("Wingdings", "F043", "\U0001F44D"), ("Wingdings", "F0FC", "✓"),
    ("Wingdings", "F0FE", "\U0001F5F9"), ("Wingdings", "00FC", "✓"),
    ("wingdings 3", "F021", "⭠"), ("Wingdings 2", "F050", "\U0001F5F8"),
    ("Webdings", "F079", None), ("My Symbol", "F0CD", None),
    ("Symbol", "F0E6", "⎛"), ("Symbol", "D800", None),
    ("Wingdings", "F0FF", None), ("Wingdings", "F07F", None),
])
def test_symbol_exact_encoding_scope(font, code, text):
    result, evidence = symbol_maps.decode_symbol(font, code)
    assert result == text
    if code == "6EB6":
        assert evidence["encodingReduction"] == "none"
        assert evidence["basis"] == "source-unicode-codepoint"
    elif text is not None:
        assert evidence["mappedByte"] == int(code[-2:], 16)
        if str(font).casefold() == "symbol":
            assert evidence["mapVersion"] == symbol_maps.SYMBOL_MAP_VERSION
        else:
            assert evidence["mapVersion"].startswith("unicode-n4115-n4384-")


def test_wingdings_tables_are_locked_verified_snapshots():
    snapshots = [(symbol_maps.WINGDINGS_BYTES, 222, 0x20, 0xFE, "unicode-n4115-n4384-wingdings-v1"),
                 (symbol_maps.WINGDINGS_2_BYTES, 217, 0x20, 0xF9, "unicode-n4115-n4384-wingdings2-v1"),
                 (symbol_maps.WINGDINGS_3_BYTES, 208, 0x20, 0xF0, "unicode-n4115-n4384-wingdings3-v1")]
    for table, count, low, high, version in snapshots:
        assert len(table) == count and min(table) == low and max(table) == high
        assert 0x7F not in table
        assert all(low <= byte <= high for byte in table)
        assert all(not symbol_maps.is_pua(char) for char in table.values())
    assert symbol_maps.WINGDINGS_BYTES[0xFC] == "✓" and symbol_maps.WINGDINGS_BYTES[0xFB] == "\U0001F5F6"
    assert symbol_maps.WINGDINGS_BYTES[0x43] == "\U0001F44D" and symbol_maps.WINGDINGS_2_BYTES[0x43] == "\U0001F449"
    assert symbol_maps.WINGDINGS_BYTES[0x48] == "\U0001F597" and symbol_maps.WINGDINGS_3_BYTES[0x21] == "⭠"
    dispatch = symbol_maps.SYMBOL_FONT_TABLES
    assert dispatch["symbol"]["bytes"] is symbol_maps.SYMBOL_BYTES
    assert dispatch["wingdings"]["bytes"][0x43] == "\U0001F44D"
    assert dispatch["wingdings 2"]["bytes"][0x43] == "\U0001F449"
    assert dispatch["wingdings"]["mapVersion"] == "unicode-n4115-n4384-wingdings-v1"
    assert dispatch["wingdings 2"]["mapVersion"] == "unicode-n4115-n4384-wingdings2-v1"
    assert dispatch["wingdings 3"]["mapVersion"] == "unicode-n4115-n4384-wingdings3-v1"


def test_builtin_latex_preserves_source_text():
    obj = equation("<m:r><m:t>x</m:t></m:r>")
    value = graph(obj)
    wm._materialize_math(value, obj)
    assert reading(value, obj)["admission"] == "accepted"
    assert reading(value, obj)["kind"] == "latex"
    assert reading(value, obj)["text"] == "x"
    assert reading(value, obj)["sourceCoverage"] == "accounted"
    assert value["issues"] == []
    source_text = next(rep for rep in value["representations"] if rep["role"] == "source-text")
    assert source_text["kind"] == "text" and source_text["text"] == "x"


def test_known_error_preserves_a_rejected_candidate_and_reads_the_source_text():
    obj = equation("<m:r><m:t>x</m:t></m:r>", knownError=True)
    value = graph(obj)
    wm._materialize_math(value, obj)
    rep = reading(value, obj)
    assert rep["kind"] == "text" and rep["text"] == "x"
    assert rep["admission"] == "accepted" and rep["sourceCoverage"] == "partial"
    assert rep["correctness"] == "not-independently-verified"
    assert rep["provenance"]["reason"] == "MATH_KNOWN_ERROR"
    assert obj["attributes"]["disposition"] == "unresolved"
    candidate = next(rep for rep in value["representations"] if rep["role"] == "candidate")
    assert candidate["admission"] == "rejected" and candidate["correctness"] == "known-error"
    assert candidate["sourceId"] == obj["sourceId"]
    assert [issue["code"] for issue in value["issues"]] == ["MATH_KNOWN_ERROR"]


def test_equal_formula_outputs_bind_to_distinct_source_ids():
    source = "<m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f>"
    objects = [equation(source, "first"), equation(source, "second")]
    value = graph(*objects)
    for obj in value["objects"]:
        wm._materialize_math(value, obj)
    assert [rep["text"] for rep in value["representations"] if rep["role"] == "reading"] == [r"\frac{a}{b}"] * 2
    assert [rep["id"] for rep in value["representations"] if rep["role"] == "reading"] == [
        "first:representation:reading", "second:representation:reading",
    ]


def test_builtin_latex_converts_nested_structure_and_keeps_source_reading():
    source = '<m:f><m:num><m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:num><m:den><m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg><m:r><m:t>3</m:t></m:r></m:deg><m:e><m:r><m:t>y</m:t></m:r></m:e></m:rad></m:den></m:f>'
    obj = equation(source)
    obj["locator"] = {"part": "word/document.xml", "nodePath": [0, 1, 2]}
    value = graph(obj)
    wm._materialize_math(value, obj)
    rep = reading(value, obj)
    assert rep["kind"] == "latex" and rep["text"] == r"\frac{x^2}{\sqrt{y}}"
    assert rep["admission"] == "accepted"
    assert rep["provenance"]["backend"] == "omml-latex"
    assert value["issues"] == []
    assert next(rep for rep in value["representations"] if rep["role"] == "source-text")["text"] == "((x)^{2})/(sqrt(y))"


def test_unknown_math_structure_preserves_text_and_identifies_uninterpreted_source():
    obj = equation('<m:future foo="1"><m:r><m:t>before</m:t></m:r><m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:future>')
    value = graph(obj)
    wm._materialize_math(value, obj)
    rep = reading(value, obj)
    assert r"\text{[OMML uninterpreted future]}beforex^2" in rep["text"]
    assert rep["sourceCoverage"] == "partial"
    assert obj["attributes"]["disposition"] == "unresolved"
    assert "MATH_SOURCE_UNSUPPORTED" in {i["code"] for i in value["issues"]}
    issue = value["issues"][0]
    assert issue["sourceId"] == obj["sourceId"]
    assert issue["details"]["diagnostics"][0]["sourceXml"]


def test_builtin_conversion_budget_falls_back_to_source_text():
    nested = "<m:e>" * 130 + "<m:r><m:t>x+1</m:t></m:r>" + "</m:e>" * 130
    obj = equation(nested)
    value = graph(obj)
    wm._materialize_math(value, obj)
    rep = reading(value, obj)
    assert rep["kind"] == "text" and rep["text"] == "[OMML nesting limit: x+1]"
    assert rep["sourceCoverage"] == "partial"
    assert rep["sourceId"] == obj["sourceId"]
    assert rep["provenance"]["reason"] == "MATH_CONVERSION_FAILED"
    assert obj["attributes"]["disposition"] == "unresolved"
    assert value["issues"][0]["message"] == "OMML nesting exceeds the conversion budget"


@pytest.mark.parametrize("source_xml", ["<m:oMath>", "<root>" + "x" * 1_000_000 + "</root>"],
                         ids=["malformed", "oversized"])
def test_invalid_or_oversized_equation_has_a_blocked_reading(source_xml):
    obj = equation("")
    obj["sourceXml"] = source_xml
    value = graph(obj)
    wm._materialize_math(value, obj)
    rep = reading(value, obj)
    assert rep["status"] == "blocked" and rep["admission"] == "rejected"
    assert rep["sourceCoverage"] == "unknown"
    assert "text" not in rep
    assert value["issues"][0]["code"] == "MATH_SOURCE_INVALID"
    assert value["issues"][0]["sourceId"] == obj["sourceId"]


def test_unknown_child_inside_math_text_is_not_discarded():
    source = equation('<m:r><m:t>a<m:future><m:t>b</m:t></m:future>c</m:t></m:r>')["sourceXml"]
    result = wm.recursive_math_text(parse_omml(source))
    assert result["text"] == 'a[OMML future: b][OMML XML text: c]'
    assert result["limitations"]


def test_matrix_row_literal_and_tail_remain_visible_with_partial_coverage():
    obj = equation('<m:m><m:mr>ROW_LITERAL<m:e><m:r><m:t>a</m:t></m:r></m:e></m:mr>ROW_TAIL</m:m>')
    value = graph(obj)
    wm._materialize_math(value, obj)
    rep = reading(value, obj)
    assert 'ROW\\_LITERAL' in rep["text"] and 'ROW\\_TAIL' in rep["text"]
    assert r'\begin{matrix}' in rep["text"]
    assert rep["sourceCoverage"] == "partial"
    assert obj["attributes"]["disposition"] == "unresolved"
    assert rep["provenance"]["limitations"] == ["unexpected XML tail text", "unexpected XML text"]
    issue = next(i for i in value["issues"] if i["code"] == "MATH_SOURCE_UNSUPPORTED")
    assert issue["sourceId"] == obj["sourceId"] and issue["details"]["diagnostics"]


@pytest.mark.parametrize("source,expected", [
    ('<m:f><m:fPr><m:type m:val="noBar"/></m:fPr><m:num><m:r><m:t>n</m:t></m:r></m:num><m:den><m:r><m:t>k</m:t></m:r></m:den></m:f>', 'stack(n; k)'),
    ('<m:nary><m:naryPr><m:chr m:val="∑"/><m:subHide m:val="1"/><m:supHide m:val="1"/></m:naryPr><m:sub><m:r><m:t>i=1</m:t></m:r></m:sub><m:sup><m:r><m:t>n</m:t></m:r></m:sup><m:e><m:r><m:t>x</m:t></m:r></m:e></m:nary>', '∑(x)'),
    ('<m:f><m:num><m:r><m:t>x</m:t></m:r></m:num></m:f>', '(x)/([OMML missing den])'),
    ('<m:r><m:t>x\uf779y</m:t></m:r>', 'x[U+F779]y'),
    ('<m:d><m:dPr><m:begChr m:val="["/><m:endChr m:val="]"/><m:sepChr m:val=";"/></m:dPr><m:e><m:r><m:t>a</m:t></m:r></m:e><m:e><m:r><m:t>b</m:t></m:r></m:e></m:d>', '[a;b]'),
    ('<m:m><m:mr><m:e><m:r><m:t>a</m:t></m:r></m:e><m:e><m:r><m:t>b</m:t></m:r></m:e></m:mr><m:mr><m:e><m:r><m:t>c</m:t></m:r></m:e></m:mr></m:m>', 'matrix[a, b; c]'),
])
def test_recursive_math_handles_source_visibility_and_structures(source, expected):
    assert wm.recursive_math_text(parse_omml(equation(source)["sourceXml"]))["text"] == expected


@pytest.mark.parametrize("source,expected", [
    ("<m:r><m:t>ℱ</m:t></m:r>", r"\mathcal{F}"),
    ("<m:func><m:fName><m:r><m:t>exp</m:t></m:r></m:fName><m:e><m:r><m:t>(</m:t></m:r></m:e></m:func><m:r><m:t>ilθ)</m:t></m:r>", r"\exp {(}il\theta)"),
    ("<m:func><m:fName><m:r><m:t>exp</m:t></m:r></m:fName><m:e><m:r><m:t>(</m:t></m:r></m:e></m:func><m:r><m:t>-ilθ)</m:t></m:r>", r"\exp {(}-il\theta)"),
])
def test_builtin_conversion_preserves_script_and_split_exponential(source, expected):
    obj = equation(source)
    value = graph(obj)
    wm._materialize_math(value, obj)
    rep = reading(value, obj)
    assert rep["text"] == expected
    assert rep["admission"] == "accepted" and rep["sourceCoverage"] == "accounted"
    assert rep["correctness"] == "not-independently-verified"
