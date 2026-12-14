"""Read one local, self-contained slide through PPT Master's public library."""
import base64
import contextlib
import io
import json
from pathlib import Path
import sys
import xml.etree.ElementTree as ET


def reject():
    raise SystemExit(42)


def check_page(path):
    raw = path.read_text(encoding="utf-8")
    if "<!DOCTYPE" in raw.upper() or "<!ENTITY" in raw.upper():
        reject()
    try:
        root = ET.fromstring(raw)
    except ET.ParseError:
        reject()
    if root.tag.rsplit("}", 1)[-1] != "svg":
        reject()
    if root.get("viewBox", "").replace(",", " ").split() != ["0", "0", "1280", "720"]:
        reject()
    # The studio accepts flat artwork and inline raster assets. Never resolve
    # paths, linked slides, scripts or external resources from an imported SVG.
    for node in root.iter():
        tag = node.tag.rsplit("}", 1)[-1]
        if tag not in {
            "svg", "g", "text", "tspan", "rect", "path", "circle", "line",
            "ellipse", "polygon", "polyline", "image", "defs", "clipPath",
            "linearGradient", "radialGradient", "stop", "title", "desc",
        }:
            reject()
        for key, value in node.attrib.items():
            key = key.rsplit("}", 1)[-1].lower()
            if key in {"data-pptx-bounds", "data-pptx-page-role", "data-pptx-role"}:
                continue
            if key.startswith(("data-pptx-", "data-icon", "on")) or key in {"src", "base"}:
                reject()
            if key == "href":
                if tag != "image" or not value.startswith(("data:image/png;base64,", "data:image/jpeg;base64,")):
                    reject()
            elif "url(" in value.lower() and not value.strip().startswith("url(#"):
                reject()


def export_page():
    skill, filename, number, count = sys.argv[1:]
    path = Path(filename)
    sys.path.insert(0, str(Path(skill) / "scripts"))
    from attribution_guard import require_skill_integrity
    require_skill_integrity()
    from svg_to_pptx import convert_svg_to_slide_shapes
    check_page(path)
    trace = []
    xml, media, rels, _, parts, _ = convert_svg_to_slide_shapes(
        path, resource_root=path.parent, slide_num=int(number),
        slide_count=int(count), trace_out=trace,
    )
    if parts or any(not r["type"].endswith("/image") for r in rels):
        reject()
    if not trace or trace[0]["summary"]["skipped"] or not trace[0]["summary"]["converted"]:
        reject()
    return {
        "xml": xml, "rels": rels,
        "media": {key: base64.b64encode(data).decode("ascii") for key, data in media.items()},
    }


with contextlib.redirect_stdout(io.StringIO()):
    result = export_page()
sys.stdout.buffer.write(json.dumps(result, ensure_ascii=False).encode("utf-8"))
