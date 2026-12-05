"""Shared docx XML/ZIP I/O and paragraph span helpers."""

from __future__ import annotations

import os
import re
import tempfile
import zipfile

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

_CURRENCY_RE = re.compile(r"^\d+(?:\.\d+)?\s+[^=+\-*/^_{}()<>\\]")


def is_likely_currency(tex: str) -> bool:
    """Mirror convert.ps1's Test-LikelyCurrency for text between two ``$``.

    ``$100 to $200`` must stay prose; ``$x + 1$`` must stay a formula.
    """
    if not tex:
        return True
    if tex[0].isspace() or tex[-1].isspace():
        return True
    return bool(_CURRENCY_RE.match(tex))


def read_docx_items(path: str) -> dict[str, bytes]:
    """Read all ZIP entries from a .docx archive."""
    with zipfile.ZipFile(path) as zin:
        return {name: zin.read(name) for name in zin.namelist()}


def write_docx_atomic(path: str, items: dict[str, bytes]) -> None:
    """Write ZIP entries to ``path`` atomically via a temporary sibling file."""
    abs_path = os.path.abspath(path)
    parent = os.path.dirname(abs_path) or "."
    os.makedirs(parent, exist_ok=True)
    fd, tmp_path = tempfile.mkstemp(prefix=".docx2mt_", suffix=".docx", dir=parent)
    os.close(fd)
    try:
        with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for name, data in items.items():
                zout.writestr(name, data)
        os.replace(tmp_path, abs_path)
    except Exception:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass
        raise


def para_w_text(p) -> str:
    """Concatenate visible w:t text within a paragraph element."""
    return "".join(t.text or "" for t in p.iter(f"{{{W_NS}}}t"))


def is_in_table(el) -> bool:
    """Return True if ``el`` resides inside a Word table cell (w:tc)."""
    tc_tag = f"{{{W_NS}}}tc"
    parent = el.getparent()
    while parent is not None:
        if parent.tag == tc_tag:
            return True
        parent = parent.getparent()
    return False


def replace_para_span(p, start: int, end: int, new: str) -> bool:
    """Replace the character span [start, end) of a paragraph's w:t text.

    Preserves run formatting (w:rPr) even when the span crosses multiple w:r
    runs, and sets xml:space="preserve" on modified w:t nodes.
    """
    nodes = []
    pos = 0
    for t in p.iter(f"{{{W_NS}}}t"):
        txt = t.text or ""
        nodes.append((t, pos, txt))
        pos += len(txt)
    if not nodes:
        return False

    i = j = None
    for idx, (_, off, txt) in enumerate(nodes):
        if i is None and off <= start < off + len(txt):
            i = idx
        if off < end <= off + len(txt):
            j = idx
            break
    if i is None or j is None:
        return False

    ti, oi, si = nodes[i]
    tj, oj, sj = nodes[j]
    prefix = si[:start - oi]
    suffix = sj[end - oj:]
    if i == j:
        ti.text = prefix + new + suffix
        ti.set(XML_SPACE, "preserve")
    else:
        ti.text = prefix + new
        ti.set(XML_SPACE, "preserve")
        for k in range(i + 1, j):
            nodes[k][0].text = ""
        tj.text = suffix
        tj.set(XML_SPACE, "preserve")
    return True
