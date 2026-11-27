import json
import os
from pathlib import Path
import subprocess
import sys
import zipfile
import pytest
from dsh_document_worker.errors import DocumentError
from dsh_document_worker.validation import inspect_source
from dsh_document_worker.worker_input import controlled_path


def test_signatures_and_limits(documents, config):
    info = inspect_source(documents["pptx"], "pptx", config)
    assert info["pageCount"] == 3 and info["hiddenSlides"] == [2]
    assert inspect_source(documents["docx"], "docx", config)["pageCount"] is None
    with pytest.raises(DocumentError, match="signature"):
        inspect_source(documents["docx"], "pptx", config)
    with pytest.raises(DocumentError) as error:
        inspect_source(documents["docx"], "docx", dict(config, maxInputBytes=1))
    assert error.value.code == "DOCUMENT_TOO_LARGE"


def test_presentation_slide_budget_truncates_the_recorded_prefix(documents, config):
    info = inspect_source(documents["pptx"], "pptx", dict(config, maxDocumentPages=2))
    assert info["pageCount"] == 2 and info["slideCount"] == 2
    assert info["liveSlideCount"] == 3 and info["truncatedSlideCount"] == 1
    assert info["pageMapping"] == "truncated" and info["hiddenSlides"] == [2]
    assert any("3 source slides" in warning for warning in info["warnings"])
    whole = inspect_source(documents["pptx"], "pptx", config)
    assert whole["liveSlideCount"] == 3 and whole["truncatedSlideCount"] == 0
    assert whole["pageMapping"] == "source-order-verified"


def test_zip_bomb_and_traversal(tmp_path, config):
    source = tmp_path / "bad.docx"
    with zipfile.ZipFile(source, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("../word/document.xml", "bad")
    with pytest.raises(DocumentError) as error:
        inspect_source(source, "docx", config)
    assert error.value.code == "DOCUMENT_CORRUPT"
    with zipfile.ZipFile(source, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("word/document.xml", "a" * 1_000_000)
    with pytest.raises(DocumentError) as error:
        inspect_source(source, "docx", config)
    assert error.value.code == "DOCUMENT_TOO_LARGE"


def test_external_office_relationship_does_not_gate_metadata(documents, config, tmp_path):
    source = tmp_path / "external.docx"
    with zipfile.ZipFile(documents["docx"]) as original, zipfile.ZipFile(source, "w") as target:
        for entry in original.infolist():
            value = original.read(entry.filename)
            if entry.filename == "word/_rels/document.xml.rels":
                value = value.replace(b"</Relationships>", b'<Relationship Id="remote-fixture" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" TargetMode="External" Target="https://example.invalid/image.png"/></Relationships>')
            target.writestr(entry, value)
    info = inspect_source(source, "docx", config)
    assert info["format"] == "docx" and "officeSafe" not in info
    assert "externalRelationships" not in info


def test_private_path(tmp_path):
    with pytest.raises(DocumentError):
        controlled_path(str(tmp_path.parent / "outside"), tmp_path)


@pytest.mark.parametrize("parts", [("INCLUDE", 'TEXT "relative-resource.txt"'), ("DDE", 'AUTO application topic item'), ("LI", 'NK Excel.Sheet.8 relative.xls item')])
def test_split_word_resource_fields_do_not_gate_metadata(documents, tmp_path, config, parts):
    source = tmp_path / "split-active-field.docx"
    from xml.sax.saxutils import escape
    instruction = "".join(f'<w:r><w:instrText xml:space="preserve">{escape(part)}</w:instrText></w:r>' for part in parts)
    document = ('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>'
                '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' + instruction +
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Stored result</w:t></w:r>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:body></w:document>')
    with zipfile.ZipFile(documents["docx"]) as original, zipfile.ZipFile(source, "w") as target:
        for entry in original.infolist():
            target.writestr(entry.filename, document.encode() if entry.filename == "word/document.xml" else original.read(entry.filename))
    info = inspect_source(source, "docx", config)
    assert info["format"] == "docx"
    assert "dde" not in info and "officeSafe" not in info
    with zipfile.ZipFile(source) as archive:
        assert archive.read("word/document.xml") == document.encode()


def test_internal_hyperlink_fragment_resolves_to_owning_part(documents, tmp_path, config):
    source = tmp_path / "bookmark.docx"
    with zipfile.ZipFile(documents["docx"]) as original, zipfile.ZipFile(source, "w") as target:
        for entry in original.infolist():
            value = original.read(entry.filename)
            if entry.filename == "word/_rels/document.xml.rels":
                value = value.replace(b"</Relationships>", b'<Relationship Id="bookmark" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="#bookmark-in-this-document"/></Relationships>')
            target.writestr(entry.filename, value)
    info = inspect_source(source, "docx", config)
    assert info["format"] == "docx" and "officeSafe" not in info


def test_parser_fingerprint_changes_with_presentation_settings(backend, config):
    health = backend.health(config)
    assert health["versions"]["python-pptx"]
    assert health["parseFingerprint"] != backend.health(dict(config, maxImageBytes=1024))["parseFingerprint"]
    assert health["parseFingerprint"] != backend.health(dict(config, maxLineChars=1000))["parseFingerprint"]
    for key in ("maxInputBytes", "maxArchiveEntries", "maxUncompressedBytes", "maxXmlBytes"):
        assert health["parseFingerprint"] != backend.health(config | {key: 1024})["parseFingerprint"]
    assert health["parseFingerprint"] == backend.health(dict(config, parseTimeoutMs=1))["parseFingerprint"]


def test_offline_dns_and_socket_calls_are_denied_without_resolving(monkeypatch):
    import socket
    from dsh_document_worker.__main__ import enable_offline
    called = []
    monkeypatch.setattr(socket, "getaddrinfo", lambda *args: called.append(args))
    enable_offline()
    for function, args in ((socket.getaddrinfo, ("example.invalid", 443)),
                           (socket.gethostbyname, ("example.invalid",)),
                           (socket.gethostbyname_ex, ("example.invalid",)),
                           (socket.getnameinfo, (("127.0.0.1", 443), 0)),
                           (socket.create_connection, (("example.invalid", 443),))):
        with pytest.raises(OSError, match="network is disabled"):
            function(*args)
    assert not called


@pytest.mark.skipif(os.name != "nt", reason="Windows JobObject containment; POSIX supervisor owns process group")
def test_job_object_kills_descendant_on_abrupt_python_exit(tmp_path):
    import psutil
    import time
    worker = Path(__file__).resolve().parents[1]
    marker = tmp_path / "owned-child.json"
    helper = tmp_path / "crash-owner.py"
    helper.write_text(
        "import os,sys,subprocess,json\n"
        "from pathlib import Path\n"
        "from dsh_document_worker.process_owner import initialize_process_owner\n"
        "assert initialize_process_owner()\n"
        "child=subprocess.Popen([sys.executable,'-c','import time;time.sleep(120)'])\n"
        "Path(sys.argv[1]).write_text(json.dumps({'pid':child.pid}))\n"
        "os._exit(17)\n", encoding="utf-8")
    process = subprocess.run([sys.executable, str(helper), str(marker)], env=dict(os.environ, PYTHONPATH=str(worker)), timeout=15)
    assert process.returncode == 17
    pid = json.loads(marker.read_text())["pid"]
    deadline = time.monotonic() + 5
    while psutil.pid_exists(pid) and time.monotonic() < deadline:
        time.sleep(.1)
    assert not psutil.pid_exists(pid), "Owned child survived abrupt worker exit"


def test_real_presentation_parse_is_deterministic(documents, backend, config, tmp_path):
    out = tmp_path / "pptx-parse"
    first = backend.parse(documents["pptx"], "pptx", out, config)
    original = (out / "view.txt").read_bytes()
    second = backend.parse(documents["pptx"], "pptx", out, config)
    assert original == (out / "view.txt").read_bytes()
    assert first == second
    text = original.decode()
    index = json.loads((out / "line-index.json").read_text(encoding="utf-8"))
    assert len(text.splitlines()) == index["totalLines"]
    assert all(len(line.encode("utf-16-le")) // 2 <= 2000 for line in text.splitlines())
    assert first["pageCount"] == 3
    assert "Slide 2 hidden" in text


def test_structural_parse_rejects_formats_with_their_own_reading_operations(documents, backend, config, tmp_path):
    for fmt in ("pdf", "docx", "xlsx"):
        with pytest.raises(DocumentError) as error:
            backend.parse(documents.get(fmt, tmp_path / "file.xlsx"), fmt, tmp_path / "unsupported", config)
        assert error.value.code == "DOCUMENT_UNSUPPORTED_FORMAT"
    assert not (tmp_path / "unsupported").exists()


def test_jsonl_protocol_is_bounded_private_and_persistent(tmp_path):
    requests = [dict(protocolVersion=3, id=n, op="health", format="doc") for n in (1, 2)]
    process = subprocess.run([sys.executable, "-m", "dsh_document_worker"],
                             cwd=Path(__file__).resolve().parents[1], env=dict(os.environ, DSH_DOCUMENT_WORKER_ROOT=str(tmp_path)),
                             input="\n".join(json.dumps(request) for request in requests) + "\n", capture_output=True, text=True, timeout=30)
    assert process.returncode == 0
    responses = [json.loads(frame) for frame in process.stdout.splitlines()]
    assert [response["id"] for response in responses] == [1, 2]
    assert all(response["ok"] for response in responses)
    assert str(tmp_path) not in process.stdout
    oversized = subprocess.run([sys.executable, "-m", "dsh_document_worker"],
                              cwd=Path(__file__).resolve().parents[1], env=dict(os.environ, DSH_DOCUMENT_WORKER_ROOT=str(tmp_path)),
                              input="x" * 65537 + "\n", capture_output=True, text=True, timeout=30)
    assert oversized.returncode == 2
    assert json.loads(oversized.stdout)["error"]["code"] == "DOCUMENT_PROTOCOL_ERROR"


def test_unparsed_graphics_and_object_parts_remain_original_for_native_import(documents, tmp_path, config):
    source = tmp_path / 'graphics.docx'
    with zipfile.ZipFile(documents['docx']) as original, zipfile.ZipFile(source, 'w') as output:
        for entry in original.infolist():
            output.writestr(entry, original.read(entry.filename))
        output.writestr('word/media/active.svg', '<svg xmlns="http://www.w3.org/2000/svg" onload="original()"><script>original()</script><image href="file:///original.png"/></svg>')
        output.writestr('word/embeddings/object.bin', b'original OLE bytes')
        output.writestr('custom/optional.xml', b'not parseable XML')
    before = source.read_bytes()
    assert inspect_source(source, 'docx', config)['format'] == 'docx'
    assert source.read_bytes() == before


def test_pptx_metadata_failure_is_visible_without_blocking_native_import(documents, tmp_path, config):
    source = tmp_path / 'damaged-slide-metadata.pptx'
    with zipfile.ZipFile(documents['pptx']) as original, zipfile.ZipFile(source, 'w') as output:
        for entry in original.infolist():
            output.writestr(entry, b'<not-parsed>' if entry.filename == 'ppt/slides/slide2.xml' else original.read(entry.filename))
    result = inspect_source(source, 'pptx', config)
    assert result['format'] == 'pptx' and result['pageMapping'] == 'unavailable'
    assert result['pageCount'] is None and result['hiddenSlides'] == [] and result['warnings']
