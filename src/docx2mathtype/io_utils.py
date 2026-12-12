"""Shared docx XML/ZIP I/O, style metadata, and paragraph span helpers."""

from __future__ import annotations

import os
import re
import tempfile
import time
import zipfile

from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
O_NS = "urn:schemas-microsoft-com:office:office"
V_NS = "urn:schemas-microsoft-com:vml"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# Matches display ($$...$$, \[...\]) and inline (\(...\), $...$) formulas.
# Groups: 1=$$, 2=\[...\], 3=\(...\), 4=$...$
FORMULA_RE = re.compile(
    r"\$\$(.+?)\$\$|\\\[(.+?)\\\]|\\\((.+?)\\\)|(?<!\\)\$(?!\$)([^$]+?)(?<!\\)\$",
    re.S,
)

_CURRENCY_RE = re.compile(r"^\d+(?:\.\d+)?\s+[^=+\-*/^_{}()<>\\]")

DEFAULT_H1_STYLES = {"Heading1", "Heading 1", "1", "标题 1", "标题1"}
DEFAULT_CODE_STYLE_NAMES = {
    "code",
    "sourcecode",
    "source code",
    "codeblock",
    "code block",
    "verbatim",
    "verbatimchar",
    "codechar",
    "htmlpreformatted",
    "html preformatted",
    "listing",
    "代码块",
    "代码",
}

_DIRECT_TEXT_SKIP_LOCALNAMES = {"Fallback", "txbxContent", "p"}


def local_name(el) -> str:
    tag = el.tag
    if not isinstance(tag, str):
        return ""
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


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
        for attempt in range(5):
            try:
                os.replace(tmp_path, abs_path)
                break
            except PermissionError:
                if attempt == 4:
                    raise
                time.sleep(0.05 * (attempt + 1))
    except Exception:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass
        raise


def in_mc_fallback(el) -> bool:
    """Return True if ``el`` is inside an ``mc:Fallback`` subtree."""
    parent = el.getparent()
    while parent is not None:
        if local_name(parent) == "Fallback":
            return True
        parent = parent.getparent()
    return False


def is_in_table(el) -> bool:
    """Return True if ``el`` resides inside a Word table cell (w:tc)."""
    tc_tag = f"{{{W_NS}}}tc"
    parent = el.getparent()
    while parent is not None:
        if parent.tag == tc_tag:
            return True
        parent = parent.getparent()
    return False


def is_in_textbox(el) -> bool:
    """Return True if ``el`` resides inside a text box (w:txbxContent)."""
    tb_tag = f"{{{W_NS}}}txbxContent"
    parent = el.getparent()
    while parent is not None:
        if parent.tag == tb_tag:
            return True
        parent = parent.getparent()
    return False


def is_in_toc_sdt(el) -> bool:
    """Return True if ``el`` is inside a Table-of-Contents <w:sdt> control."""
    sdt_tag = f"{{{W_NS}}}sdt"
    parent = el.getparent()
    while parent is not None:
        if parent.tag == sdt_tag:
            sdt_pr = parent.find(f"{{{W_NS}}}sdtPr")
            if sdt_pr is not None:
                for node in sdt_pr.iter():
                    ln = local_name(node)
                    if ln in ("docPartGallery", "alias", "tag"):
                        val = (node.get(f"{{{W_NS}}}val") or "").lower()
                        if "table of contents" in val or val == "toc" or "目录" in val:
                            return True
        parent = parent.getparent()
    return False


def _iter_direct_descendants(p, target_tags: tuple[str, ...]):
    """Yield descendants of paragraph ``p`` without crossing Fallback or nested paragraphs."""
    stack = list(reversed(list(p)))
    while stack:
        node = stack.pop()
        ln = local_name(node)
        if ln in _DIRECT_TEXT_SKIP_LOCALNAMES:
            continue
        if node.tag in target_tags:
            yield node
        else:
            children = list(node)
            if children:
                stack.extend(reversed(children))


def iter_para_w_t(p):
    """Yield direct ``w:t`` elements belonging to paragraph ``p`` (excluding textboxes/Fallback)."""
    yield from _iter_direct_descendants(p, (f"{{{W_NS}}}t",))


def para_w_text(p) -> str:
    """Concatenate direct visible ``w:t`` text within a paragraph element."""
    return "".join(t.text or "" for t in iter_para_w_t(p))


def is_mathtype_object(obj_el) -> bool:
    """Return True if a ``w:object`` represents a MathType equation (not Excel/Visio)."""
    ole_els = [n for n in obj_el.iter() if local_name(n) == "OLEObject"]
    if not ole_els:
        # Lightweight test fixtures sometimes use bare <w:object/>
        return True
    for ole in ole_els:
        prog = ole.get("ProgID")
        if prog is None:
            return True
        if prog.startswith("Equation.DSMT"):
            return True
    return False


def iter_para_mathtype_objects(p):
    """Yield direct MathType ``w:object`` elements in paragraph ``p``."""
    for obj in _iter_direct_descendants(p, (f"{{{W_NS}}}object",)):
        if is_mathtype_object(obj):
            yield obj


def has_mathtype_object(p) -> bool:
    """Return True if paragraph ``p`` directly contains a MathType object."""
    return any(True for _ in iter_para_mathtype_objects(p))


def has_direct_omath(p) -> bool:
    """Return True if paragraph ``p`` directly contains an ``m:oMath`` outside Fallback."""
    return any(True for _ in _iter_direct_descendants(p, (f"{{{M_NS}}}oMath",)))


def has_non_equation_media(p) -> bool:
    """Return True if paragraph ``p`` contains an image/drawing/non-MathType OLE object."""
    for node in _iter_direct_descendants(
        p, (f"{{{W_NS}}}drawing", f"{{{W_NS}}}pict", f"{{{W_NS}}}object")
    ):
        if node.tag == f"{{{W_NS}}}object":
            if not is_mathtype_object(node):
                return True
        else:
            return True
    return False


def para_style_id(p) -> str:
    ppr = p.find(f"{{{W_NS}}}pPr")
    if ppr is None:
        return ""
    ps = ppr.find(f"{{{W_NS}}}pStyle")
    return ps.get(f"{{{W_NS}}}val", "") if ps is not None else ""


def collect_style_metadata(items: dict[str, bytes]) -> dict:
    """Parse ``word/styles.xml`` for Heading 1, lower headings, TOC, code, and exact spacing."""
    meta = {
        "h1_styles": set(DEFAULT_H1_STYLES),
        "lower_heading_styles": set(),
        "toc_styles": set(),
        "code_styles": set(),
        "exact_spacing_styles": {},
        "default_style_id": None,
    }
    raw = items.get("word/styles.xml")
    if not raw:
        return meta
    try:
        sroot = etree.fromstring(raw)
    except Exception:
        return meta

    styles_by_id: dict[str, dict] = {}
    for st in sroot.findall(f"{{{W_NS}}}style"):
        if st.get(f"{{{W_NS}}}type") != "paragraph":
            continue
        sid = st.get(f"{{{W_NS}}}styleId") or ""
        if not sid:
            continue
        if st.get(f"{{{W_NS}}}default") in ("1", "true", "True"):
            meta["default_style_id"] = sid
        name_el = st.find(f"{{{W_NS}}}name")
        name = (name_el.get(f"{{{W_NS}}}val") or "") if name_el is not None else ""
        based_el = st.find(f"{{{W_NS}}}basedOn")
        based_on = (based_el.get(f"{{{W_NS}}}val") or "") if based_el is not None else ""

        ppr = st.find(f"{{{W_NS}}}pPr")
        outline_lvl = None
        line_rule = None
        line_val = None
        if ppr is not None:
            ol = ppr.find(f"{{{W_NS}}}outlineLvl")
            if ol is not None:
                try:
                    outline_lvl = int(ol.get(f"{{{W_NS}}}val", ""))
                except ValueError:
                    pass
            sp = ppr.find(f"{{{W_NS}}}spacing")
            if sp is not None:
                lr = sp.get(f"{{{W_NS}}}lineRule")
                lv = sp.get(f"{{{W_NS}}}line")
                if lr is not None:
                    line_rule = lr
                if lv is not None:
                    line_val = lv

        styles_by_id[sid] = {
            "name": name,
            "based_on": based_on,
            "outline_lvl": outline_lvl,
            "line_rule": line_rule,
            "line_val": line_val,
        }

    for sid, info in styles_by_id.items():
        sid_low = sid.strip().lower()
        name_low = info["name"].strip().lower()

        if (
            sid_low.startswith("toc")
            or name_low.startswith("toc")
            or "目录" in sid_low
            or "目录" in name_low
        ):
            meta["toc_styles"].add(sid)

        if sid_low in DEFAULT_CODE_STYLE_NAMES or name_low in DEFAULT_CODE_STYLE_NAMES:
            meta["code_styles"].add(sid)

        # Walk basedOn chain with cycle protection
        eff_outline = info["outline_lvl"]
        eff_rule = info["line_rule"]
        eff_line = info["line_val"]
        cur = info["based_on"]
        seen = {sid}
        while cur and cur not in seen and cur in styles_by_id:
            seen.add(cur)
            parent_info = styles_by_id[cur]
            if eff_outline is None and parent_info["outline_lvl"] is not None:
                eff_outline = parent_info["outline_lvl"]
            if eff_rule is None and parent_info["line_rule"] is not None:
                eff_rule = parent_info["line_rule"]
            if eff_line is None and parent_info["line_val"] is not None:
                eff_line = parent_info["line_val"]
            if cur in meta["code_styles"]:
                meta["code_styles"].add(sid)
            cur = parent_info["based_on"]

        if eff_outline == 0 or name_low in ("heading 1", "标题 1", "标题1"):
            meta["h1_styles"].add(sid)
        elif eff_outline is not None and eff_outline >= 1:
            meta["lower_heading_styles"].add(sid)
        elif re.match(r"^(?:heading\s*[2-9]|标题\s*[2-9])$", name_low):
            meta["lower_heading_styles"].add(sid)

        if eff_rule == "exact":
            meta["exact_spacing_styles"][sid] = eff_line or "400"

    return meta


def is_code_paragraph(p, style_meta: dict | None = None) -> bool:
    """Return True if paragraph ``p`` uses an explicit code/verbatim style."""
    sid = para_style_id(p)
    if sid:
        if sid.strip().lower() in DEFAULT_CODE_STYLE_NAMES:
            return True
        if style_meta and sid in style_meta.get("code_styles", ()):
            return True
    # Also detect paragraphs where every non-empty run uses a Verbatim/Code rStyle
    non_empty_runs = 0
    code_runs = 0
    for r in _iter_direct_descendants(p, (f"{{{W_NS}}}r",)):
        txt = "".join(t.text or "" for t in r.findall(f"{{{W_NS}}}t"))
        if not txt.strip():
            continue
        non_empty_runs += 1
        rpr = r.find(f"{{{W_NS}}}rPr")
        rs = rpr.find(f"{{{W_NS}}}rStyle") if rpr is not None else None
        rval = (rs.get(f"{{{W_NS}}}val") or "").strip().lower() if rs is not None else ""
        if rval in DEFAULT_CODE_STYLE_NAMES:
            code_runs += 1
    return non_empty_runs > 0 and code_runs == non_empty_runs


def effective_exact_line_spacing(p, style_meta: dict | None = None) -> str | None:
    """Return the ``w:line`` value if ``p`` has effective ``lineRule='exact'``, else None."""
    ppr = p.find(f"{{{W_NS}}}pPr")
    if ppr is not None:
        sp = ppr.find(f"{{{W_NS}}}spacing")
        if sp is not None:
            lr = sp.get(f"{{{W_NS}}}lineRule")
            if lr is not None:
                return (sp.get(f"{{{W_NS}}}line") or "400") if lr == "exact" else None
    if not style_meta:
        return None
    exact_map = style_meta.get("exact_spacing_styles") or {}
    sid = para_style_id(p) or style_meta.get("default_style_id")
    if sid and sid in exact_map:
        return exact_map[sid]
    return None


def replace_para_span(p, start: int, end: int, new: str) -> bool:
    """Replace the character span [start, end) of a paragraph's direct w:t text.

    Preserves run formatting (w:rPr) even when the span crosses multiple w:r
    runs, and sets xml:space="preserve" on modified w:t nodes.
    """
    nodes = []
    pos = 0
    for t in iter_para_w_t(p):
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
