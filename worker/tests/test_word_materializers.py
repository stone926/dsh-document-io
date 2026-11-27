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


def metafile_bytes(width=1000, height=500, *, emf=False):
    if emf:
        header = bytearray(88)
        rectangle = struct.pack("<II4i", 43, 24, 0, 0, width, height)
        end = struct.pack("<IIIII", 14, 20, 0, 16, 20)
        struct.pack_into("<II8i4sIII", header, 0, 1, len(header), 0, 0, width, height,
                         0, 0, width * 2540 // 100, height * 2540 // 100, b" EMF",
                         0x10000, len(header) + len(rectangle) + len(end), 3)
        return bytes(header) + rectangle + end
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
    pillow = dict(result["provenance"]["rasterization"])
    node = dict(plan["provenance"]["rasterization"])
    assert pillow.pop("backend") == "pillow-wmf"
    assert node.pop("backend") == "windows-gdiplus"
    assert pillow == node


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
