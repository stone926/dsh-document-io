import ast
import errno
import io
import json
import os
import subprocess
import sys
from pathlib import Path
from types import SimpleNamespace

import pytest

from dsh_document_worker.errors import DocumentError
from dsh_document_worker.exhaustion import handling_memory_exhaustion, memory_exhausted
from dsh_document_worker.pptx_charts import chart_title
from dsh_document_worker.pptx_text import ListStyles

PACKAGE = Path(__file__).resolve().parents[1] / "dsh_document_worker"


def _lxml_failure(action):
    from lxml import etree
    with pytest.raises(etree.LxmlError) as caught:
        action(etree)
    return caught.value


def _iterate(etree, data):
    for _ in etree.iterparse(io.BytesIO(data), events=("start", "end")):
        pass


def test_a_failed_allocation_is_recognized_in_every_form_a_library_reports_it():
    from lxml import etree
    from xml.etree import ElementTree

    assert memory_exhausted(MemoryError())
    assert memory_exhausted(OSError(errno.ENOMEM, "Cannot allocate memory"))
    assert memory_exhausted(etree.XMLSyntaxError("Memory allocation failed : xmlSAX2Characters, line 2, column 1117", 2, 2, 1117))
    assert memory_exhausted(etree.XMLSyntaxError("xmlSAX2StartElementNs, line 1, column 3185656", 2, 1, 3185656))
    assert memory_exhausted(etree.XMLSyntaxError(None, 1, 0, 0))
    exhausted = ElementTree.ParseError("out of memory: line 1, column 0")
    exhausted.code, exhausted.position = 1, (1, 0)
    assert memory_exhausted(exhausted)


@pytest.mark.skipif(os.name != "nt", reason="the commit limit is a Windows error code")
def test_an_exhausted_commit_limit_is_a_failed_allocation():
    import ctypes
    assert memory_exhausted(OSError(errno.EINVAL, "The paging file is too small for this operation to complete", None, 1455))
    assert not memory_exhausted(OSError(errno.EINVAL, "The parameter is incorrect", None, 87))
    assert memory_exhausted(ImportError(f"DLL load failed while importing _extra: {ctypes.FormatError(1455)}"))
    assert not memory_exhausted(ImportError(f"DLL load failed while importing _extra: {ctypes.FormatError(126)}"))


def test_a_native_module_that_cannot_be_mapped_for_lack_of_memory_is_a_failed_allocation():
    assert memory_exhausted(ImportError(f"libxml2.so: failed to map segment from shared object: {os.strerror(errno.ENOMEM)}"))
    assert not memory_exhausted(ModuleNotFoundError("No module named 'lxml'"))
    try:
        try:
            raise ImportError(f"cannot load library: {os.strerror(errno.ENOMEM)}")
        except ImportError as error:
            raise DocumentError("DOCUMENT_BACKEND_UNAVAILABLE", "Presentation parsing dependencies are missing; run document setup.") from error
    except DocumentError as unavailable:
        assert memory_exhausted(unavailable)


@pytest.mark.parametrize('encoder', (False, True))
def test_pillow_allocation_error_is_not_a_damaged_picture(monkeypatch, encoder):
    from PIL import Image, ImageFile
    from dsh_document_worker import pptx_pictures

    original = io.BytesIO()
    Image.new('RGB', (2, 2)).save(original, format='JPEG')
    failure = ImageFile._get_oserror(-9, encoder=encoder)
    assert memory_exhausted(failure)
    assert not memory_exhausted(ImageFile._get_oserror(-2, encoder=encoder))

    def failed(*args, **kwargs):
        raise failure

    if encoder:
        monkeypatch.setattr(pptx_pictures, '_encode', failed)
    else:
        monkeypatch.setattr(Image, 'open', failed)
    with pytest.raises(OSError) as caught:
        pptx_pictures.picture_png(original.getvalue(), {})
    assert caught.value is failure


def test_properties_of_the_document_are_not_memory_exhaustion():
    from xml.etree import ElementTree

    parser = lambda etree: etree.XMLParser(resolve_entities=False, no_network=True)
    huge = _lxml_failure(lambda etree: _iterate(etree, b"<a>" + b"x" * 12_000_000 + b"</a>"))
    assert huge.code == 2 and "huge text node" in huge.msg and not memory_exhausted(huge)
    for data in (b"", b"<a><b>", b"<a></b>", b"<a b=\"" + b"x" * 12_000_000 + b"\"/>", b"<a>" * 300 + b"</a>" * 300):
        assert not memory_exhausted(_lxml_failure(lambda etree: etree.fromstring(data, parser(etree))))
    empty = _lxml_failure(lambda etree: _iterate(etree, b""))
    assert empty.code == 1 and empty.msg and not memory_exhausted(empty)
    with pytest.raises(ElementTree.ParseError) as malformed:
        ElementTree.fromstring("<a><b></a>")
    assert malformed.value.code != 1 and not memory_exhausted(malformed.value)
    assert not memory_exhausted(FileNotFoundError(errno.ENOENT, "No such file or directory"))
    assert not memory_exhausted(OSError('invalid header: out of memory when reading image file'))
    assert not memory_exhausted(DocumentError("DOCUMENT_TOO_LARGE", "Word XML node budget exceeded."))
    assert not memory_exhausted(None)


def test_exhaustion_is_found_through_every_link_of_the_error_chain():
    def wrapped(link):
        try:
            try:
                raise MemoryError
            except Exception as error:
                link(error)
        except Exception as outer:
            return outer

    def from_cause(error):
        raise DocumentError("DOCUMENT_CORRUPT", "The parser reported a corrupt document.") from error

    def from_none(error):
        raise DocumentError("DOCUMENT_PARSE_FAILED", "The parser failed.") from None

    def while_handling(error):
        raise ValueError("a library error raised while unwinding")

    for link in (from_cause, from_none, while_handling):
        outer = wrapped(link)
        assert not isinstance(outer, MemoryError) and memory_exhausted(outer)
        try:
            raise DocumentError(outer.code if isinstance(outer, DocumentError) else "DOCUMENT_CORRUPT", str(outer)) from outer
        except DocumentError as twice:
            assert memory_exhausted(twice)
    first, second = ValueError("first"), ValueError("second")
    first.__context__, second.__context__ = second, first
    assert not memory_exhausted(first)


def test_a_handler_asks_about_the_exception_it_is_handling():
    assert not handling_memory_exhaustion()
    try:
        raise KeyError("missing part")
    except KeyError:
        assert not handling_memory_exhaustion()
    try:
        raise MemoryError
    except MemoryError:
        assert handling_memory_exhaustion()
    assert not handling_memory_exhaustion()


def _run_worker(tmp_path, body, frames):
    script = f"""
import dsh_document_worker.__main__ as worker
from dsh_document_worker.errors import DocumentError
def fail(backend, request, root):
{body}
worker.dispatch = fail
worker.main()
"""
    env = dict(os.environ, DSH_DOCUMENT_WORKER_ROOT=str(tmp_path), PYTHONPATH=str(PACKAGE.parent))
    lines = "".join(json.dumps(dict(protocolVersion=3, id=identity, op="health")) + "\n" for identity in frames)
    result = subprocess.run([sys.executable, "-c", script], input=lines, text=True, encoding="utf-8",
                            stdout=subprocess.PIPE, stderr=subprocess.PIPE, env=env, timeout=60)
    return result, [json.loads(line) for line in result.stdout.splitlines()]


@pytest.mark.parametrize("origin, wrapping", [
    ("MemoryError()", 'raise DocumentError("DOCUMENT_CORRUPT", "The parser reported a corrupt document.") from error'),
    ("MemoryError()", 'raise DocumentError("DOCUMENT_PARSE_FAILED", "The parser failed.") from None'),
    ("MemoryError()", 'raise ValueError("a library error raised while unwinding")'),
    ('__import__("lxml.etree").etree.XMLSyntaxError("Memory allocation failed : xmlSAX2AttributeNs, line 2, column 1248", 2, 2, 1248)',
     'raise DocumentError("DOCUMENT_CORRUPT", "The presentation package could not be read; it may be corrupt.", "parse") from error'),
    ('__import__("lxml.etree").etree.XMLSyntaxError(None, 1, 0, 0)',
     'raise DocumentError("DOCUMENT_CORRUPT", "The presentation package could not be read; it may be corrupt.", "parse") from error'),
])
def test_exhaustion_a_parser_reported_as_a_document_failure_retires_the_worker(tmp_path, origin, wrapping):
    result, replies = _run_worker(tmp_path, f"""
    try:
        try:
            raise {origin}
        except Exception as error:
            {wrapping}
    except DocumentError as outer:
        raise DocumentError(outer.code, str(outer)) from outer
""", ("first", "queued"))
    assert result.returncode == 3, result.stderr
    assert [reply["id"] for reply in replies] == ["first"]
    assert replies[0]["retireWorker"] is True
    assert replies[0]["error"] == dict(code="DOCUMENT_TOO_LARGE", message="The document worker ran out of memory.",
                                       stage="worker", reason="memory-exhausted", retryable=True)


def test_a_document_failure_without_exhaustion_keeps_its_code_and_the_worker(tmp_path):
    result, replies = _run_worker(tmp_path, """
    try:
        raise KeyError("missing stream")
    except Exception as error:
        raise DocumentError("DOCUMENT_CORRUPT", "The container is corrupt.", reason="fixture") from error
""", ("first", "second"))
    assert result.returncode == 0, result.stderr
    assert [reply["id"] for reply in replies] == ["first", "second"]
    assert all("retireWorker" not in reply and reply["error"]["code"] == "DOCUMENT_CORRUPT" and reply["error"]["reason"] == "fixture" for reply in replies)


def test_an_unreadable_part_is_skipped_but_an_exhausted_parse_is_not(tmp_path):
    from lxml import etree
    from dsh_document_worker import pptx_compat

    def comments(failure):
        class Archive:
            def namelist(self):
                return []

            def read(self, name):
                raise failure
        return pptx_compat._part_slides(Archive())

    assert comments(KeyError("ppt/presentation.xml")) == {}
    assert comments(etree.XMLSyntaxError("Opening and ending tag mismatch: a line 1 and b, line 1, column 8", 76, 1, 8)) == {}
    with pytest.raises(etree.XMLSyntaxError):
        comments(etree.XMLSyntaxError("Memory allocation failed : xmlSAX2Characters, line 2, column 1117", 2, 2, 1117))


def property_failure(name, failure, **values):
    class Part(SimpleNamespace):
        def __getattr__(self, attr):
            if attr == name:
                raise failure
            raise AttributeError(attr)
    return Part(**values)


def test_presentation_chart_title_only_falls_back_for_a_non_exhaustion_error():
    error = ValueError("Chart title is unavailable")
    chart = property_failure("chart_title", error, has_title=True)
    assert chart_title(chart) == ""
    error.__cause__ = MemoryError()
    with pytest.raises(ValueError) as caught:
        chart_title(chart)
    assert caught.value is error


@pytest.mark.parametrize("read, attribute", [
    pytest.param(lambda part: ListStyles(None)._placeholder(part), "is_placeholder", id="shape"),
    pytest.param(lambda part: ListStyles(part)._layout_placeholder(SimpleNamespace(idx=1)), "slide_layout", id="layout"),
    pytest.param(lambda part: ListStyles(None)._master_style(part), "type", id="placeholder-type"),
    pytest.param(lambda part: ListStyles(part)._master_style(SimpleNamespace(type=None)), "slide_layout", id="master-styles"),
    pytest.param(lambda part: ListStyles(part)._master_placeholder(SimpleNamespace(type=None)), "slide_layout", id="master-placeholder"),
])
def test_presentation_list_styles_only_fall_back_for_a_non_exhaustion_error(read, attribute):
    error = ValueError("Placeholder property is unavailable")
    part = property_failure(attribute, error)
    assert read(part) is None
    error.__cause__ = MemoryError()
    with pytest.raises(ValueError) as caught:
        read(part)
    assert caught.value is error


ABSORBING = {None, "BaseException", "Exception", "LxmlError", "LxmlSyntaxError", "XMLSyntaxError", "ParseError", "ExpatError",
             "OSError", "DocumentError", "ImportError", "MemoryError"}
CLASSIFIERS = {("__main__.py", "main"), ("__main__.py", "_release_request_memory")}


def _caught(node):
    if node is None:
        return {None}
    if isinstance(node, ast.Tuple):
        return set().union(*(_caught(item) for item in node.elts))
    return {node.id if isinstance(node, ast.Name) else node.attr if isinstance(node, ast.Attribute) else ast.dump(node)}


def _asks_first(handler):
    first = handler.body[0]
    return (isinstance(first, ast.If) and isinstance(first.test, ast.Call) and isinstance(first.test.func, ast.Name)
            and first.test.func.id == "handling_memory_exhaustion" and not first.orelse
            and len(first.body) == 1 and isinstance(first.body[0], ast.Raise) and first.body[0].exc is None)


def test_every_handler_that_continues_asks_first_whether_memory_ran_out():
    open_handlers = []
    for path in sorted(PACKAGE.glob("*.py")):
        tree = ast.parse(path.read_text(encoding="utf-8"))
        owners = {}
        for function in ast.walk(tree):
            if isinstance(function, (ast.FunctionDef, ast.AsyncFunctionDef)):
                for node in ast.walk(function):
                    if isinstance(node, ast.ExceptHandler):
                        owners.setdefault(node, function.name)
        for node in ast.walk(tree):
            if not isinstance(node, ast.ExceptHandler) or not _caught(node.type) & ABSORBING:
                continue
            if isinstance(node.body[-1], ast.Raise) or (path.name, owners.get(node)) in CLASSIFIERS:
                continue
            if not _asks_first(node):
                open_handlers.append(f"{path.name}:{node.lineno}")
    assert open_handlers == []
