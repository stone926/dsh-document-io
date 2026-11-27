import json


def test_poisoned_worker_flags_retirement_and_exits_before_next_frame(tmp_path):
    import os
    import subprocess
    import sys
    from pathlib import Path
    script = '''
import dsh_document_worker.__main__ as worker
def fail(backend, request, root):
    raise MemoryError
worker.dispatch = fail
worker.main()
'''
    env = dict(os.environ, DSH_DOCUMENT_WORKER_ROOT=str(tmp_path),
               PYTHONPATH=str(Path(__file__).resolve().parents[1]))
    frames = "\n".join(json.dumps(dict(protocolVersion=3, id=identity, op="health")) for identity in ("first", "queued")) + "\n"
    result = subprocess.run([sys.executable, "-c", script], input=frames, text=True, encoding="utf-8",
                            stdout=subprocess.PIPE, stderr=subprocess.PIPE, env=env, timeout=30)
    assert result.returncode == 3
    replies = [json.loads(frame) for frame in result.stdout.splitlines()]
    assert len(replies) == 1 and replies[0]["id"] == "first"
    assert replies[0]["retireWorker"] is True and replies[0]["ok"] is False
    assert replies[0]["error"]["code"] == "DOCUMENT_TOO_LARGE"
    assert replies[0]["error"]["reason"] == "memory-exhausted"


def test_ppt_actual_notes_and_numeric_body_are_preserved(backend, config, tmp_path):
    from pptx import Presentation
    source = tmp_path / "notes.pptx"
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[1])
    slide.shapes.title.text = "A slide"
    slide.placeholders[1].text = "2"
    slide.notes_slide.notes_text_frame.text = "Speaker note with source content"
    presentation.save(source)
    out = tmp_path / "notes"
    result = backend.parse(source, "pptx", out, config)
    text = (out / "view.txt").read_text(encoding="utf-8")
    assert "[notes] Speaker note with source content" in text
    assert any(line.strip().endswith("2") for line in text.splitlines()) and result["coverage"]["notes"] == "extracted"
    assert "notes excluded" not in " ".join(result["warnings"]).lower()
