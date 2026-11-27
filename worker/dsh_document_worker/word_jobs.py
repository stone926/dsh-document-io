from contextlib import nullcontext
from io import BytesIO
import hashlib
import json
import re

from .errors import DocumentError
from .exhaustion import handling_memory_exhaustion

JOB_SCHEMA = "word-math-jobs-v1"
RESULT_SCHEMA = "word-math-results-v1"
PAYLOAD_FILE = "math-payloads.bin"
EQUATION_PROG_IDS = {"equation.3", "equation.dsmt4", "equation.axmath"}


def embedded_object_type(payload):
    import olefile
    from .word_protocol import _compobj_prog_id
    if len(payload) > 8 * 1024 * 1024:
        return dict(probeStatus="metadata-budget-exceeded")
    try:
        with olefile.OleFileIO(BytesIO(payload), write_mode=False, raise_defects=olefile.DEFECT_FATAL) as ole:
            result = dict(probeStatus="cfb-metadata", hasEquationNative=bool(ole.exists("Equation Native")),
                          rootClsid=ole.root.clsid)
            if ole.exists("\x01CompObj") and ole.get_size("\x01CompObj") <= 16384:
                prog_id = _compobj_prog_id(ole.openstream("\x01CompObj").read(16385))
                if prog_id:
                    result["compObjProgId"] = prog_id
            return result
    except Exception as error:
        if handling_memory_exhaustion():
            raise
        return dict(probeStatus="cfb-metadata-unavailable", errorType=type(error).__name__)


def _equation(job):
    from .word_materializers import _materialize_math
    attributes = {}
    if job.get("knownError"):
        attributes["knownError"] = True
    obj = dict(sourceId=job["sourceId"], kind="equation", route=job.get("route"), locator=job.get("locator") or {},
               attributes=attributes, sourceXml=job["sourceXml"],
               issueIds=[f"@{index}" for index in range(job.get("issueCount", 0))], representationIds=[])
    graph = dict(issues=[], representations=[])
    _materialize_math(graph, obj)
    return dict(issues=graph["issues"], representations=graph["representations"], issueIds=obj["issueIds"],
                attributes={key: attributes[key] for key in ("mathProfile", "disposition") if key in attributes})


def _eq_field(job):
    from .word_eq import convert_eq
    converted = convert_eq(job["instruction"], job.get("runs"))
    if job.get("structureUnresolved"):
        converted.update(status="partial")
        converted.pop("text", None)
        converted["diagnostics"].append(dict(
            code="EQ_FIELD_STRUCTURE_UNRESOLVED",
            message="Nontext instruction content, nested fields or uncertain field boundaries remain source evidence; the assembled text is incomplete.",
            offset=0))
    return converted


def _embedded(job, payloads):
    from .omml_latex import latex_text
    prog_id, target, size, offset = job.get("progId"), job.get("target"), job.get("bytes"), job.get("offset")
    payload = None
    if isinstance(offset, int) and isinstance(size, int) and payloads is not None:
        payloads.seek(offset)
        payload = payloads.read(size)
        if len(payload) != size:
            raise DocumentError("DOCUMENT_WORKER_PROTOCOL", "Word mathematics request names bytes outside its payload file.")
    axmath = (prog_id or "").casefold() == "equation.axmath"
    is_equation = (prog_id or "").casefold() in EQUATION_PROG_IDS
    type_evidence, issue, incomplete = {}, None, False
    try:
        if size is None:
            raise DocumentError("MTEF_SOURCE_UNAVAILABLE" if is_equation else "EMBEDDED_OBJECT_SOURCE_UNAVAILABLE",
                                "The embedded object has no local package payload")
        if not is_equation:
            type_evidence = embedded_object_type(payload) if payload is not None else dict(probeStatus="metadata-budget-exceeded")
            is_equation = type_evidence.get("hasEquationNative") is True
        if not is_equation:
            raise DocumentError("EMBEDDED_OBJECT_UNINTERPRETED",
                                "No static semantic decoder is registered for this embedded object type")
        if axmath:
            from .word_axmath import AxMathError, decode_axmath
            if payload is None:
                raise AxMathError("Embedded AxMath object exceeds the 8 MB budget", code="AXMATH_BUDGET_EXCEEDED")
            result = decode_axmath(payload)
        else:
            from .word_mtef import MtefError, decode_equation_native
            if payload is None:
                raise MtefError("Embedded object exceeds the 8 MB interpretation budget", code="MTEF_BUDGET_EXCEEDED")
            result = decode_equation_native(payload)
        result["provenance"]["part"] = target
        result = dict(part=target, progId=prog_id, **result)
        formula = result["text"]
        if result["diagnostics"]:
            formula = re.sub(r"\\text\{\[MTEF[^}]*\]\}", "", formula).strip() or result["text"]
            incomplete = True
            issue = dict(code="EMBEDDED_MATH_PARTIAL",
                         message="Embedded equation conversion is partial; visible LaTeX markers and saved previews retain the unresolved source scope.",
                         details=dict(part=target, stream=result["provenance"].get("stream"),
                                      diagnostics=result["diagnostics"], provenance=result["provenance"]))
    except Exception as error:
        if handling_memory_exhaustion():
            raise
        incomplete = True
        code = getattr(error, "code", "AXMATH_DECODE_FAILED" if axmath else "MTEF_DECODE_FAILED")
        result = dict(part=target, progId=prog_id, status="unavailable", code=code, errorType=type(error).__name__,
                      message=str(error)[:500], offset=getattr(error, "offset", None))
        if axmath:
            result.update(format="AxMath Contents")
        issue = dict(code="EMBEDDED_OBJECT_UNINTERPRETED" if code == "MTEF_STREAM_MISSING" or not is_equation else "EMBEDDED_MATH_DECODE_FAILED",
                     message=f"Embedded object {prog_id or 'unknown type'}: {code}: {str(error)[:300]}. Saved preview and original package remain available.",
                     details=result)
        formula = r"\text{[" + latex_text(code) + "]}"
    if type_evidence:
        result["typeEvidence"] = type_evidence
    return dict(result=result, isEquation=is_equation, formula=formula, issue=issue, incomplete=incomplete)


def run_math(source, output, config):
    if source.stat().st_size > config.get("maxArtifactBytes", 256 * 1024**2):
        raise DocumentError("DOCUMENT_TOO_LARGE", "Word mathematics request exceeds its byte budget.")
    with source.open(encoding="utf8") as stream:
        job = json.load(stream)
    if not isinstance(job, dict) or job.get("schema") != JOB_SCHEMA:
        raise DocumentError("DOCUMENT_WORKER_PROTOCOL", "Invalid Word mathematics request.")
    result = dict(schema=RESULT_SCHEMA,
                  equations=[_equation(item) for item in job.get("equations", [])],
                  eqFields=[_eq_field(item) for item in job.get("eqFields", [])])
    payload_file = source.with_name(PAYLOAD_FILE)
    with (payload_file.open("rb") if payload_file.is_file() else nullcontext()) as payloads:
        result["embedded"] = [_embedded(item, payloads) for item in job.get("embedded", [])]
    output.mkdir(parents=True, exist_ok=True)
    (output / "math-results.json").write_text(json.dumps(result, ensure_ascii=False, separators=(",", ":")), encoding="utf8")
    return dict(artifacts=dict(results="math-results.json"))


def render_image(source, output, config):
    from .word_materializers import materialize_static_image
    limit = config.get("maxArtifactBytes", 256 * 1024**2)
    if source.stat().st_size > limit:
        raise DocumentError("DOCUMENT_TOO_LARGE", "Word image exceeds its byte budget.")
    data = source.read_bytes()
    try:
        image = materialize_static_image(data, config)
    except DocumentError:
        raise
    except Exception as error:
        if handling_memory_exhaustion():
            raise
        raise DocumentError("DOCUMENT_RENDER_FAILED", "Saved image is not safely decodable by the static image backend.",
                            "render", reason="word-image-undecodable") from error
    output.mkdir(parents=True, exist_ok=True)
    (output / "image.png").write_bytes(image["data"])
    return dict(artifacts=dict(image="image.png"), width=image["width"], height=image["height"],
                sha256=hashlib.sha256(image["data"]).hexdigest(), provenance=image["provenance"])
