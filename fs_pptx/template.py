"""Loading and inspecting corporate PowerPoint templates (.pptx / .potx)."""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

from pptx import Presentation
from pptx.util import Emu

_TEMPLATE_CT = "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
_PRESENTATION_CT = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"


def open_template(path: str | Path):
    """Open a .pptx or .potx file as a python-pptx ``Presentation``.

    python-pptx refuses .potx files because the main part has the *template*
    content type. We patch ``[Content_Types].xml`` in memory so the template
    opens as a normal presentation; the file on disk is never touched.
    """
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(path)

    with zipfile.ZipFile(path) as zin:
        content_types = zin.read("[Content_Types].xml")
        if _TEMPLATE_CT.encode() not in content_types:
            return Presentation(str(path))

        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "[Content_Types].xml":
                    data = data.replace(_TEMPLATE_CT.encode(), _PRESENTATION_CT.encode())
                zout.writestr(item, data)
    buf.seek(0)
    return Presentation(buf)


def remove_all_slides(prs) -> int:
    """Delete every slide in ``prs`` (sample slides shipped with a template).

    Layouts, masters and the theme are kept. Returns the number removed.
    """
    sld_id_lst = prs.slides._sldIdLst
    removed = 0
    for sld_id in list(sld_id_lst):
        r_id = sld_id.rId
        sld_id_lst.remove(sld_id)
        prs.part.drop_rel(r_id)
        removed += 1
    return removed


def _inches(emu) -> float:
    return round(Emu(emu).inches, 2) if emu is not None else float("nan")


def describe_layouts(prs) -> list[dict]:
    """Return a structured description of every layout and its placeholders."""
    out = []
    for master_idx, master in enumerate(prs.slide_masters):
        for layout_idx, layout in enumerate(master.slide_layouts):
            phs = []
            for ph in layout.placeholders:
                pf = ph.placeholder_format
                phs.append(
                    {
                        "idx": pf.idx,
                        "type": pf.type.name if pf.type is not None else "UNKNOWN",
                        "name": ph.name,
                        "left": _inches(ph.left),
                        "top": _inches(ph.top),
                        "width": _inches(ph.width),
                        "height": _inches(ph.height),
                    }
                )
            out.append(
                {
                    "master": master_idx,
                    "index": layout_idx,
                    "name": layout.name,
                    "placeholders": phs,
                }
            )
    return out


def format_layouts(prs) -> str:
    """Human-readable layout report (used by ``python -m fs_pptx inspect``)."""
    lines = [
        f"Slide size: {_inches(prs.slide_width)} x {_inches(prs.slide_height)} in",
        f"Existing slides: {len(prs.slides)}",
        "",
    ]
    for lay in describe_layouts(prs):
        lines.append(f"[master {lay['master']} / layout {lay['index']}] {lay['name']!r}")
        if not lay["placeholders"]:
            lines.append("    (no placeholders)")
        for ph in lay["placeholders"]:
            lines.append(
                f"    idx={ph['idx']:<3} {ph['type']:<13} {ph['name']!r:<32} "
                f"at ({ph['left']}, {ph['top']}) size {ph['width']} x {ph['height']} in"
            )
        lines.append("")
    return "\n".join(lines)
