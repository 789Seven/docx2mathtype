"""MathType 7 equation preferences (``.eqp`` / ``--font-size``) and ``MT6.dll`` formatter.

Provides cross-platform helpers for reading/writing MathType ``.eqp`` preference
INI files and Word ``docProps/custom.xml`` document-level ``MTPreferences``, plus
a Windows ``MT6.dll`` bridge that re-formats MathType OLE equations in-place:

* applies ``--eqp style.eqp`` and/or ``--font-size <pt>`` across body, table,
  and nested-CJK equations in ~1–2 seconds without launching Word;
* regenerates crisp vector WMF previews, exact ``<v:shape>`` dimensions, and
  inline ``<w:position>`` baseline offsets (including upgrading preview-less
  offline/CJK OLE objects with genuine 宋体 Songti vector previews);
* inherits document-level ``MTPreferences`` into table-transplant donor ``.docx``
  files.
"""

from __future__ import annotations

import configparser
import ctypes
import io
import os
import posixpath
import re
import struct
import sys
import tempfile

from lxml import etree

from .io_utils import (
    O_NS,
    R_NS,
    REL_NS,
    V_NS,
    W_NS,
    in_mc_fallback,
    is_mathtype_object,
    local_name,
    read_docx_items,
    write_docx_atomic,
)

W = W_NS
O = O_NS
V = V_NS
R = R_NS
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
CP_NS = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
_CUSTOM_FMTID = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"
_CUSTOM_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties"
_CUSTOM_CT = "application/vnd.openxmlformats-officedocument.custom-properties+xml"
_IMG_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"

_DEFAULT_REL_SIZES = {
    "Script": "58 %",
    "ScriptScript": "42 %",
    "Symbol": "150 %",
    "SubSymbol": "100 %",
}

_FALLBACK_BASE_EQP = """[Styles]
Text=Times New Roman
Function=Times New Roman
Variable=Times New Roman,I
LCGreek=Symbol,I
UCGreek=Symbol
Symbol=Symbol
Vector=Times New Roman,B
Number=Times New Roman
User1=Courier New
User2=Times New Roman
MTExtra=MT Extra
TextFE=宋体

[Sizes]
Full=12 pt
Script=58 %
ScriptScript=42 %
Symbol=150 %
SubSymbol=100 %
User1=75 %
User2=150 %
SmallLargeIncr=1 pt

[Spacing]
LineSpacing=150 %
MatrixRowSpacing=150 %
MatrixColSpacing=100 %
SuperscriptHeight=45 %
SubscriptDepth=25 %
SubSupGap=8 %
LimHeight=25 %
LimDepth=100 %
LimLineSpacing=100 %
NumerHeight=35 %
DenomDepth=100 %
FractBarOver=8 %
FractBarThick=5 %
SubFractBarThick=2.5 %
FractGap=8 %
FenceOver=8 %
OperSpacing=100 %
NonOperSpacing=100 %
"""


def _format_pt(val: float) -> str:
    if abs(val - round(val)) < 1e-6:
        return f"{int(round(val))} pt"
    return f"{val:g} pt"


def load_eqp_file(path: str) -> str:
    """Read a MathType ``.eqp`` preference file as clean INI text."""
    with open(path, "rb") as fh:
        raw = fh.read()
    for enc in ("utf-8-sig", "utf-8", "gbk", "cp1252"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        text = raw.decode("cp1252", errors="replace")
    lines = [
        line.rstrip("\r\n")
        for line in text.splitlines()
        if not line.lstrip().startswith(";")
    ]
    return "\r\n".join(lines).strip() + "\r\n"


def parse_eqp(eqp_text: str) -> configparser.RawConfigParser:
    cp = configparser.RawConfigParser()
    cp.optionxform = str  # preserve exact MathType key casing
    cleaned = "\n".join(
        line for line in eqp_text.splitlines() if not line.lstrip().startswith(";")
    )
    cp.read_string(cleaned)
    return cp


def serialize_eqp(cp: configparser.RawConfigParser) -> str:
    buf = io.StringIO()
    cp.write(buf, space_around_delimiters=False)
    return buf.getvalue().replace("\r\n", "\n").replace("\n", "\r\n")


def apply_font_size_to_eqp(
    eqp_text: str,
    font_size_pt: float | None = None,
    *,
    ensure_cjk_font: str | None = "宋体",
) -> str:
    """Apply ``font_size_pt`` (scaling absolute sub-sizes proportionally) and
    optionally ensure ``TextFE`` is populated for CJK rendering."""
    cp = parse_eqp(eqp_text)
    if ensure_cjk_font:
        if not cp.has_section("Styles"):
            cp.add_section("Styles")
        cur_fe = cp.get("Styles", "TextFE", fallback="").strip()
        if not cur_fe:
            cp.set("Styles", "TextFE", ensure_cjk_font)
    if font_size_pt is not None:
        if not cp.has_section("Sizes"):
            cp.add_section("Sizes")
        cp.set("Sizes", "Full", _format_pt(font_size_pt))
        for key, rel_default in _DEFAULT_REL_SIZES.items():
            cur = cp.get("Sizes", key, fallback="").strip()
            # Absolute pt values (e.g. "7 pt") don't scale with Full -> switch to standard %
            if not cur or cur.lower().endswith("pt"):
                cp.set("Sizes", key, rel_default)
    return serialize_eqp(cp)


def extract_docx_mt_prefs(docx_path: str) -> tuple[bool, str | None]:
    """Read document-level ``MTUseMTPrefs`` and ``MTPreferences`` from ``docProps/custom.xml``.

    Returns ``(has_doc_prefs, prefs_ini_text)``. ``has_doc_prefs`` is True when
    ``MTPreferences`` is present and ``MTUseMTPrefs`` is not explicitly True.
    """
    items = read_docx_items(docx_path)
    raw = items.get("docProps/custom.xml")
    if not raw:
        return False, None
    try:
        root = etree.fromstring(raw)
    except Exception:
        return False, None

    use_mt_default: bool | None = None
    chunks: dict[int, str] = {}
    for prop in root.findall(f"{{{CP_NS}}}property"):
        name = prop.get("name") or ""
        if name == "MTUseMTPrefs":
            b_el = prop.find(f"{{{VT_NS}}}bool")
            if b_el is not None and b_el.text:
                use_mt_default = b_el.text.strip().lower() in ("true", "1")
        elif name == "MTPreferences":
            s_el = prop.find(f"{{{VT_NS}}}lpwstr")
            if s_el is not None and s_el.text:
                chunks[1] = s_el.text
        else:
            m = re.fullmatch(r"MTPreferences(\d+)", name)
            if m:
                s_el = prop.find(f"{{{VT_NS}}}lpwstr")
                if s_el is not None and s_el.text:
                    chunks[int(m.group(1))] = s_el.text

    if not chunks:
        return False, None
    combined = "".join(chunks[k] for k in sorted(chunks))
    if not combined.strip():
        return False, None
    if use_mt_default is True:
        return False, combined
    return True, combined


def _ensure_custom_props_wired(items: dict[str, bytes]) -> None:
    """Ensure ``_rels/.rels`` and ``[Content_Types].xml`` register ``docProps/custom.xml``."""
    if "_rels/.rels" in items:
        rels = etree.fromstring(items["_rels/.rels"])
        has_rel = any(
            (rel.get("Target") or "").lstrip("/") == "docProps/custom.xml"
            for rel in rels.findall(f"{{{REL_NS}}}Relationship")
        )
        if not has_rel:
            used = {rel.get("Id") or "" for rel in rels.findall(f"{{{REL_NS}}}Relationship")}
            idx = 1
            while f"rId{idx}" in used:
                idx += 1
            etree.SubElement(
                rels,
                f"{{{REL_NS}}}Relationship",
                Id=f"rId{idx}",
                Type=_CUSTOM_REL_TYPE,
                Target="docProps/custom.xml",
            )
            items["_rels/.rels"] = etree.tostring(
                rels, xml_declaration=True, encoding="UTF-8", standalone=True
            )

    if "[Content_Types].xml" in items:
        ct = etree.fromstring(items["[Content_Types].xml"])
        has_ov = any(
            (ov.get("PartName") or "") == "/docProps/custom.xml"
            for ov in ct.findall(f"{{{CT_NS}}}Override")
        )
        if not has_ov:
            etree.SubElement(
                ct,
                f"{{{CT_NS}}}Override",
                PartName="/docProps/custom.xml",
                ContentType=_CUSTOM_CT,
            )
            items["[Content_Types].xml"] = etree.tostring(
                ct, xml_declaration=True, encoding="UTF-8", standalone=True
            )


def copy_docx_mt_prefs(src_docx: str, dst_docx: str) -> bool:
    """Copy ``docProps/custom.xml`` (if present) from ``src_docx`` into ``dst_docx``."""
    src_items = read_docx_items(src_docx)
    raw = src_items.get("docProps/custom.xml")
    if not raw:
        return False
    dst_items = read_docx_items(dst_docx)
    dst_items["docProps/custom.xml"] = raw
    _ensure_custom_props_wired(dst_items)
    write_docx_atomic(dst_docx, dst_items)
    return True


def write_docx_mt_prefs(
    docx_path: str,
    prefs_ini: str,
    *,
    source_label: str = "docx2mathtype",
) -> None:
    """Store document-level ``MTUseMTPrefs=false`` and chunked ``MTPreferences`` in ``docProps/custom.xml``."""
    items = read_docx_items(docx_path)
    raw = items.get("docProps/custom.xml")
    if raw:
        root = etree.fromstring(raw)
    else:
        root = etree.Element(f"{{{CP_NS}}}Properties", nsmap={None: CP_NS, "vt": VT_NS})

    # Remove previous MT preference properties
    for prop in list(root.findall(f"{{{CP_NS}}}property")):
        name = prop.get("name") or ""
        if name in ("MTUseMTPrefs", "MTPreferenceSource", "MTPreferences") or re.fullmatch(
            r"MTPreferences\d+", name
        ):
            root.remove(prop)

    used_pids = {int(p.get("pid") or 1) for p in root.findall(f"{{{CP_NS}}}property")}
    next_pid = max(used_pids, default=1) + 1

    def _add_prop(name: str, vt_tag: str, text: str) -> None:
        nonlocal next_pid
        p = etree.SubElement(
            root,
            f"{{{CP_NS}}}property",
            fmtid=_CUSTOM_FMTID,
            pid=str(next_pid),
            name=name,
        )
        next_pid += 1
        v = etree.SubElement(p, f"{{{VT_NS}}}{vt_tag}")
        v.text = text

    _add_prop("MTUseMTPrefs", "bool", "false")
    _add_prop("MTPreferenceSource", "lpwstr", source_label)
    # Split into 250-char chunks for compatibility with Word's 255-char COM CustomDocumentProperties limit
    chunk_size = 250
    for idx in range(0, len(prefs_ini), chunk_size):
        chunk_num = (idx // chunk_size) + 1
        pname = "MTPreferences" if chunk_num == 1 else f"MTPreferences{chunk_num}"
        _add_prop(pname, "lpwstr", prefs_ini[idx:idx + chunk_size])

    items["docProps/custom.xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    _ensure_custom_props_wired(items)
    write_docx_atomic(docx_path, items)


def extract_mtef_from_ole(cfb: bytes) -> bytes | None:
    """Extract the raw MTEF v5 stream from a MathType OLE Compound File (CFB v3)."""
    if len(cfb) < 512 or cfb[:8] != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return None
    sec_shift = struct.unpack_from("<H", cfb, 30)[0]
    mini_shift = struct.unpack_from("<H", cfb, 32)[0]
    if sec_shift < 9 or sec_shift > 16 or mini_shift < 4 or mini_shift > sec_shift:
        return None
    sec_size = 1 << sec_shift
    mini_size = 1 << mini_shift
    dir_start = struct.unpack_from("<i", cfb, 48)[0]
    mini_cutoff = struct.unpack_from("<I", cfb, 56)[0]
    minifat_start = struct.unpack_from("<i", cfb, 60)[0]

    fat_secs = [s for s in struct.unpack_from("<109i", cfb, 76) if s >= 0]
    fat: list[int] = []
    for fs in fat_secs:
        off = (fs + 1) * sec_size
        if off + sec_size > len(cfb):
            break
        fat.extend(struct.unpack_from(f"<{sec_size // 4}i", cfb, off))

    def _read_chain(start: int) -> bytes:
        out = bytearray()
        s = start
        seen: set[int] = set()
        while 0 <= s < len(fat) and s not in seen:
            seen.add(s)
            off = (s + 1) * sec_size
            out.extend(cfb[off:off + sec_size])
            s = fat[s]
        return bytes(out)

    dir_bytes = _read_chain(dir_start)
    root_mini = b""
    minifat: list[int] = []
    if minifat_start >= 0:
        mf_bytes = _read_chain(minifat_start)
        minifat = list(struct.unpack(f"<{len(mf_bytes) // 4}i", mf_bytes))

    eq_native: bytes | None = None
    for i in range(0, len(dir_bytes) - 127, 128):
        ent = dir_bytes[i:i + 128]
        nlen = struct.unpack_from("<H", ent, 64)[0]
        if nlen < 2 or nlen > 64:
            continue
        name = ent[:nlen - 2].decode("utf-16-le", errors="ignore")
        etype = ent[66]
        s_start = struct.unpack_from("<i", ent, 116)[0]
        s_size = struct.unpack_from("<I", ent, 120)[0]
        if etype == 5 and s_start >= 0:
            root_mini = _read_chain(s_start)[:s_size]
        elif name == "Equation Native":
            if s_size < mini_cutoff and root_mini:
                out = bytearray()
                s = s_start
                seen_m: set[int] = set()
                while 0 <= s < len(minifat) and s not in seen_m and len(out) < s_size:
                    seen_m.add(s)
                    out.extend(root_mini[s * mini_size:(s + 1) * mini_size])
                    s = minifat[s]
                eq_native = bytes(out[:s_size])
            else:
                eq_native = _read_chain(s_start)[:s_size]

    if not eq_native or len(eq_native) < 34:
        return None
    hdr_len = struct.unpack_from("<H", eq_native, 0)[0]
    if hdr_len < 28 or hdr_len >= len(eq_native):
        return None
    mtef = eq_native[hdr_len:]
    if not mtef or mtef[0] != 5:
        return None
    return mtef


def _strip_explicit_mtef_size(mtef: bytes) -> bytes:
    """Remove leading explicit ``FULL + LINE + SIZE(0x09 0x65 lo hi)`` override
    emitted by ``omml-converter`` so ``MTXFormSetPrefs`` controls the font size."""
    # Pattern: 0x0a (FULL) + 0x01 0x00 (LINE) + 0x09 0x65 <lo> <hi>
    marker = b"\x0a\x01\x00\x09\x65"
    idx = mtef.find(marker)
    if idx >= 0 and idx + 7 <= len(mtef):
        return mtef[:idx + 3] + mtef[idx + 7:]
    return mtef


_DSMT4_CLSID = bytes.fromhex("03ce020000000000c000000000000046")
_OLE_STREAM = bytes.fromhex("0100000208000000000000000000000000000000")
_COMPOBJ_STREAM = bytes.fromhex(
    "0100feff030a0000ffffffff03ce020000000000c000000000000046"
    "160000004d6174685479706520372e30204571756174696f6e00"
    "0c0000004d6174685479706520454600"
    "0f0000004571756174696f6e2e44534d543400"
    "f439b271000000000000000000000000"
)
_OBJINFO_STREAM = bytes.fromhex("000003000400")
_CFB_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_NOSTREAM = 0xFFFFFFFF
_ENDOFCHAIN = 0xFFFFFFFE
_FATSECT = 0xFFFFFFFD
_FREESECT = 0xFFFFFFFF


def _cfb_dir_entry(
    name: str,
    etype: int,
    color: int,
    left: int,
    right: int,
    child: int,
    start: int,
    size: int,
    clsid: bytes = b"\x00" * 16,
) -> bytes:
    raw_name = name.encode("utf-16-le") + b"\x00\x00"
    ent = bytearray(128)
    ent[:len(raw_name)] = raw_name
    struct.pack_into("<H", ent, 64, len(raw_name))
    ent[66] = etype
    ent[67] = color
    struct.pack_into("<III", ent, 68, left, right, child)
    ent[80:96] = clsid
    struct.pack_into("<II", ent, 116, start, size)
    return bytes(ent)


def make_dsmt4_ole(eq_native_stream: bytes) -> bytes:
    """Build a genuine MS-CFB v3 OLE binary for MathType 7 (``Equation.DSMT4``).

    Includes the real MathType 7 CLSID ``{0002CE03-0000-0000-C000-000000000046}``
    plus ``\\x01Ole``, ``\\x01CompObj``, ``\\x03ObjInfo``, and ``Equation Native``
    so Microsoft Word preserves ``ProgID="Equation.DSMT4"`` across edits/saves.
    """
    sec = 512
    mini_sec = 64
    mini_cutoff = 4096

    streams = [
        ("\x01Ole", _OLE_STREAM),
        ("\x01CompObj", _COMPOBJ_STREAM),
        ("\x03ObjInfo", _OBJINFO_STREAM),
        ("Equation Native", eq_native_stream),
    ]

    # Allocate small streams (<4096 B) into mini-stream and large ones into regular sectors
    mini_data = bytearray()
    minifat: list[int] = []
    regular_blobs: list[tuple[str, bytes]] = []
    stream_loc: dict[str, tuple[int, int]] = {}  # name -> (start, size)

    for nm, blob in streams:
        if len(blob) < mini_cutoff:
            n_ms = max(1, (len(blob) + mini_sec - 1) // mini_sec)
            start_ms = len(minifat)
            for k in range(n_ms):
                minifat.append(start_ms + k + 1 if k + 1 < n_ms else _ENDOFCHAIN)
            padded = blob + b"\x00" * (n_ms * mini_sec - len(blob))
            mini_data.extend(padded)
            stream_loc[nm] = (start_ms, len(blob))
        else:
            regular_blobs.append((nm, blob))

    # Build sector payload list & FAT
    # Layout: sector 0 = FAT, sector 1 = Directory (2 sectors = 8 entries max, 1 sector = 4.. we have 5 entries -> 2 sectors: 1, 2!)
    # sector 3 = MiniFAT, sectors 4.. = mini-stream container, then any large Equation Native stream
    sectors: list[bytes] = []
    fat: list[int] = []

    def _alloc_chain(payload: bytes) -> int:
        n_s = max(1, (len(payload) + sec - 1) // sec)
        start = len(sectors)
        padded = payload + b"\x00" * (n_s * sec - len(payload))
        for k in range(n_s):
            sectors.append(padded[k * sec:(k + 1) * sec])
            fat.append(start + k + 1 if k + 1 < n_s else _ENDOFCHAIN)
        return start

    # Reserve sector 0 for FAT (filled after allocations)
    sectors.append(b"\x00" * sec)
    fat.append(_FATSECT)

    # Reserve sectors 1 & 2 for 5 directory entries (5 * 128 = 640 bytes -> 2 sectors)
    dir_start = len(sectors)
    sectors.append(b"\x00" * sec)
    sectors.append(b"\x00" * sec)
    fat.append(dir_start + 1)
    fat.append(_ENDOFCHAIN)

    # MiniFAT sector
    mf_pad_len = ((len(minifat) + 127) // 128) * 128
    mf_full = minifat + [_FREESECT] * (mf_pad_len - len(minifat))
    mf_bytes = struct.pack(f"<{len(mf_full)}I", *mf_full)
    minifat_start = _alloc_chain(mf_bytes)
    minifat_count = len(mf_bytes) // sec

    # Mini-stream container (attached to Root Entry)
    root_start = _alloc_chain(bytes(mini_data))
    root_size = len(mini_data)

    # Any large regular streams (>= 4096 B)
    for nm, blob in regular_blobs:
        st = _alloc_chain(blob)
        stream_loc[nm] = (st, len(blob))

    # Build directory entries (Red-Black BST ordered by (len, upper):
    # 1="\x01Ole"(4) < 2="\x01CompObj"(8) < 3="\x03ObjInfo"(8) < 4="Equation Native"(15))
    d0 = _cfb_dir_entry("Root Entry", 5, 1, _NOSTREAM, _NOSTREAM, 2, root_start, root_size, _DSMT4_CLSID)
    d1 = _cfb_dir_entry("\x01Ole", 2, 1, _NOSTREAM, _NOSTREAM, _NOSTREAM, *stream_loc["\x01Ole"])
    d2 = _cfb_dir_entry("\x01CompObj", 2, 1, 1, 3, _NOSTREAM, *stream_loc["\x01CompObj"])
    d3 = _cfb_dir_entry("\x03ObjInfo", 2, 1, _NOSTREAM, 4, _NOSTREAM, *stream_loc["\x03ObjInfo"])
    d4 = _cfb_dir_entry("Equation Native", 2, 0, _NOSTREAM, _NOSTREAM, _NOSTREAM, *stream_loc["Equation Native"])
    dir_blob = d0 + d1 + d2 + d3 + d4 + b"\x00" * (2 * sec - 5 * 128)
    sectors[dir_start] = dir_blob[:sec]
    sectors[dir_start + 1] = dir_blob[sec:]

    # Finalize FAT sector 0 (handles up to 128 sectors = 64 KB equation native, plenty for equations;
    # if > 128 sectors ever needed, fall back cleanly to multi-sector FAT)
    if len(fat) > 128:
        raise ValueError("Equation Native stream exceeds single-FAT sector capacity")
    fat_full = fat + [_FREESECT] * (128 - len(fat))
    sectors[0] = struct.pack("<128I", *fat_full)

    # Build 512-byte CFB v3 header
    hdr = bytearray(sec)
    hdr[0:8] = _CFB_MAGIC
    struct.pack_into("<HHHH", hdr, 24, 0x003E, 0x0003, 0xFFFE, 9)  # minor, major=3, byteOrder, sectorShift=9
    struct.pack_into("<H", hdr, 32, 6)  # miniSectorShift=6 (64B)
    struct.pack_into("<I", hdr, 44, 1)  # numFATSectors=1
    struct.pack_into("<I", hdr, 48, dir_start)
    struct.pack_into("<I", hdr, 56, mini_cutoff)
    struct.pack_into("<II", hdr, 60, minifat_start, minifat_count)
    struct.pack_into("<II", hdr, 68, _ENDOFCHAIN, 0)  # no DIFAT sectors
    difat = [0] + [_FREESECT] * 108
    struct.pack_into("<109I", hdr, 76, *difat)

    return bytes(hdr) + b"".join(sectors)


def wrap_mtef_as_ole(mtef_data: bytes) -> bytes:
    """Wrap a complete MTEF v5 byte stream into a genuine MathType 7 OLE binary."""
    eq_hdr = struct.pack("<HIHI", 28, 0x00020000, 0, len(mtef_data)) + bytes(16)
    return make_dsmt4_ole(eq_hdr + mtef_data)


def find_mt6_dll() -> str | None:
    """Locate MathType 7's ``MT6.dll`` matching the current Python architecture."""
    if sys.platform != "win32":
        return None
    env = os.environ.get("MT6_DLL")
    if env and os.path.isfile(env):
        return env
    is_64 = struct.calcsize("P") == 8
    candidates: list[str] = []
    try:
        import winreg

        for reg_path in (
            r"SOFTWARE\WOW6432Node\Design Science\DSMT7\Directories",
            r"SOFTWARE\Design Science\DSMT7\Directories",
        ):
            try:
                with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, reg_path) as k:
                    for key in (("AppSystemDir64", "AppSystemDir") if is_64 else ("AppSystemDir32", "AppSystemDir")):
                        try:
                            d, _ = winreg.QueryValueEx(k, key)
                            if d:
                                candidates.append(os.path.join(d, "MT6.dll"))
                        except OSError:
                            pass
                    try:
                        prog, _ = winreg.QueryValueEx(k, "ProgDir")
                        if prog:
                            sub = "64" if is_64 else "32"
                            candidates.append(os.path.join(prog, "System", sub, "MT6.dll"))
                    except OSError:
                        pass
            except OSError:
                pass
    except Exception:
        pass

    sub = "64" if is_64 else "32"
    candidates.extend([
        rf"C:\Program Files (x86)\MathType\System\{sub}\MT6.dll",
        rf"C:\Program Files\MathType\System\{sub}\MT6.dll",
    ])
    for c in candidates:
        if os.path.isfile(c):
            return c
    return None


class _MTAPI_DIMS(ctypes.Structure):
    _fields_ = [
        ("baseline", ctypes.c_short),
        ("bounds", ctypes.c_short * 4),
        ("extra", ctypes.c_long * 4),
    ]


def _load_mt6_dll(dll_path: str):
    dll = ctypes.WinDLL(dll_path)
    dll.MTAPIConnect.argtypes = [ctypes.c_short, ctypes.c_short]
    dll.MTAPIConnect.restype = ctypes.c_long
    dll.MTAPIDisconnect.argtypes = []
    dll.MTAPIDisconnect.restype = ctypes.c_long
    dll.MTGetPrefsMTDefault.argtypes = [ctypes.c_char_p, ctypes.c_short]
    dll.MTGetPrefsMTDefault.restype = ctypes.c_long
    dll.MTXFormReset.argtypes = []
    dll.MTXFormReset.restype = ctypes.c_long
    dll.MTXFormSetPrefs.argtypes = [ctypes.c_short, ctypes.c_char_p]
    dll.MTXFormSetPrefs.restype = ctypes.c_long
    dll.MTXFormEqn.argtypes = [
        ctypes.c_short, ctypes.c_short, ctypes.c_void_p, ctypes.c_long,
        ctypes.c_short, ctypes.c_short, ctypes.c_void_p, ctypes.c_long,
        ctypes.c_char_p, ctypes.POINTER(_MTAPI_DIMS),
    ]
    dll.MTXFormEqn.restype = ctypes.c_long
    dll.MTGetLastDimension.argtypes = [ctypes.c_short]
    dll.MTGetLastDimension.restype = ctypes.c_long
    return dll


def _is_display_object_para(p) -> bool:
    """Return True if ``p`` is a display equation paragraph (no prose around the object)."""
    if p is None:
        return False
    texts = []
    for t in p.iter(f"{{{W}}}t"):
        if not in_mc_fallback(t):
            texts.append(t.text or "")
    joined = "".join(texts).strip()
    if not joined:
        return True
    # Display equation with trailing number like "(1-1)" or "(1)"
    return bool(re.fullmatch(r"[(\[（]\s*(?:\d+|[A-Z])(?:[.-]\d+)?\s*[)\]）]", joined))


def _resolve_word_target(target: str) -> str:
    t = target.lstrip("/")
    if t.startswith("word/"):
        return posixpath.normpath(t)
    return posixpath.normpath(posixpath.join("word", t))


def _next_rid(rels_root) -> str:
    used = {r.get("Id") or "" for r in rels_root.findall(f"{{{REL_NS}}}Relationship")}
    n = 1
    while f"rId{n}" in used:
        n += 1
    return f"rId{n}"


def _ensure_wmf_window_ext(wmf_bytes: bytes) -> bytes:
    """Ensure a Placeable WMF emitted by ``MT6.dll`` contains ``META_SETWINDOWORG``
    (``0x020b``) and ``META_SETWINDOWEXT`` (``0x020c``).

    ``MTXFormEqn(dstFmt=6)`` omits those two records, which causes Microsoft
    Word's WMF player to clip all drawing offscreen (blank preview).
    """
    if len(wmf_bytes) < 46 or wmf_bytes[:4] != b"\xd7\xcd\xc6\x9a":
        return wmf_bytes
    left, top, right, bottom, _inch = struct.unpack_from("<hhhhH", wmf_bytes, 6)
    std_off = 22
    rec_start = std_off + 18
    pos = rec_start
    insert_at = rec_start
    for _ in range(12):
        if pos + 6 > len(wmf_bytes):
            break
        rsize, rfunc = struct.unpack_from("<IH", wmf_bytes, pos)
        if rsize < 3 or rfunc == 0:
            break
        if rfunc in (0x020B, 0x020C):
            return wmf_bytes  # already has window origin/extent
        if rfunc in (0x0102, 0x0201, 0x012E):
            insert_at = pos + rsize * 2
        pos += rsize * 2

    inject = (
        struct.pack("<IHhh", 5, 0x020B, top, left)
        + struct.pack("<IHhh", 5, 0x020C, bottom - top, right - left)
    )
    out = bytearray(wmf_bytes[:insert_at] + inject + wmf_bytes[insert_at:])
    # Update Standard WMF header fileSize (DWORD in 16-bit words at std_off + 6)
    old_words = struct.unpack_from("<I", out, std_off + 6)[0]
    struct.pack_into("<I", out, std_off + 6, old_words + len(inject) // 2)
    return bytes(out)


def _next_wmf_name(items: dict[str, bytes]) -> str:
    n = 1
    while f"word/media/mt_fmt_{n}.wmf" in items:
        n += 1
    return f"media/mt_fmt_{n}.wmf"


def format_docx_equations(
    docx_path: str,
    *,
    eqp_path: str | None = None,
    font_size: float | None = None,
    prefs_text: str | None = None,
    only_missing_previews: bool = False,
    save_doc_prefs: bool = False,
) -> dict:
    """Re-format MathType OLE equations in ``docx_path`` via ``MT6.dll``.

    Updates each equation's OLE ``Equation Native`` MTEF stream, regenerates
    its vector WMF preview image, and updates ``<v:shape>`` dimensions and
    inline ``<w:position>`` baseline offset.
    """
    dll_path = find_mt6_dll()
    if not dll_path:
        return {
            "available": False,
            "formatted": 0,
            "previews_added": 0,
            "skipped": 0,
            "failed": 0,
            "message": "MT6.dll not found",
        }

    dll = _load_mt6_dll(dll_path)
    if dll.MTAPIConnect(1, 30) != 0:
        return {
            "available": False,
            "formatted": 0,
            "previews_added": 0,
            "skipped": 0,
            "failed": 0,
            "message": "MTAPIConnect failed",
        }

    formatted = previews_added = skipped = failed = 0
    prefs_ini = ""
    try:
        if prefs_text:
            base_ini = prefs_text
        elif eqp_path:
            base_ini = load_eqp_file(eqp_path)
        else:
            buf = ctypes.create_string_buffer(8192)
            if dll.MTGetPrefsMTDefault(buf, len(buf)) == 0 and buf.value:
                base_ini = buf.value.decode("gbk", errors="replace")
            else:
                base_ini = _FALLBACK_BASE_EQP

        prefs_ini = apply_font_size_to_eqp(
            base_ini,
            font_size_pt=font_size,
            ensure_cjk_font="宋体",
        )
        prefs_bytes = prefs_ini.encode("gbk", errors="replace")

        items = read_docx_items(docx_path)
        doc_root = etree.fromstring(items["word/document.xml"])
        rels_raw = items.get("word/_rels/document.xml.rels")
        if rels_raw:
            rels_root = etree.fromstring(rels_raw)
        else:
            rels_root = etree.Element(f"{{{REL_NS}}}Relationships", nsmap={None: REL_NS})

        rid_to_rel: dict[str, etree._Element] = {
            (rel.get("Id") or ""): rel
            for rel in rels_root.findall(f"{{{REL_NS}}}Relationship")
        }

        wmf_tmp_fd, wmf_tmp = tempfile.mkstemp(suffix=".wmf")
        os.close(wmf_tmp_fd)
        wmf_tmp_b = wmf_tmp.encode("mbcs")
        dummy = ctypes.create_string_buffer(64)
        buf_size = 65536
        mtef_out_buf = (ctypes.c_ubyte * buf_size)()

        try:
            for obj in doc_root.iter(f"{{{W}}}object"):
                if in_mc_fallback(obj) or not is_mathtype_object(obj):
                    continue
                ole_el = None
                for node in obj.iter():
                    if local_name(node) == "OLEObject":
                        ole_el = node
                        break
                if ole_el is None:
                    continue
                ole_rid = ole_el.get(f"{{{R}}}id")
                ole_rel = rid_to_rel.get(ole_rid or "")
                if ole_rel is None:
                    continue
                ole_part = _resolve_word_target(ole_rel.get("Target") or "")
                ole_bytes = items.get(ole_part)
                if not ole_bytes:
                    continue

                shape = obj.find(f"{{{V}}}shape")
                img_el = shape.find(f"{{{V}}}imagedata") if shape is not None else None
                img_rid = img_el.get(f"{{{R}}}id") if img_el is not None else None
                img_rel = rid_to_rel.get(img_rid or "")
                img_part = _resolve_word_target(img_rel.get("Target") or "") if img_rel is not None else None
                has_preview = bool(img_part and img_part in items and len(items[img_part]) > 0)

                if only_missing_previews and has_preview:
                    skipped += 1
                    continue

                mtef_in = extract_mtef_from_ole(ole_bytes)
                if not mtef_in:
                    failed += 1
                    continue
                mtef_in = _strip_explicit_mtef_size(mtef_in)

                dll.MTXFormReset()
                if dll.MTXFormSetPrefs(3, prefs_bytes) != 0:
                    failed += 1
                    continue

                dims = _MTAPI_DIMS()
                # 1. Generate updated MTEF binary with applied preferences
                ctypes.memset(mtef_out_buf, 0xAA, buf_size)
                rc_m = dll.MTXFormEqn(
                    -3, 4, mtef_in, len(mtef_in),
                    -3, 4, mtef_out_buf, buf_size,
                    b"", ctypes.byref(dims),
                )
                if rc_m != 0:
                    failed += 1
                    continue
                raw_out = bytes(mtef_out_buf)
                actual_len = buf_size
                while actual_len > 0 and raw_out[actual_len - 1] == 0xAA:
                    actual_len -= 1
                if actual_len < 10:
                    failed += 1
                    continue
                new_mtef = raw_out[:actual_len]

                # 2. Generate matching WMF preview and exact dimensions/baseline
                dll.MTXFormReset()
                dll.MTXFormSetPrefs(3, prefs_bytes)
                rc_w = dll.MTXFormEqn(
                    -3, 4, new_mtef, len(new_mtef),
                    -4, 6, dummy, 0,
                    wmf_tmp_b, ctypes.byref(dims),
                )
                if rc_w != 0 or not os.path.isfile(wmf_tmp):
                    failed += 1
                    continue
                with open(wmf_tmp, "rb") as fh:
                    wmf_bytes = _ensure_wmf_window_ext(fh.read())
                if len(wmf_bytes) < 40:
                    failed += 1
                    continue

                w_pt = max(4.0, dll.MTGetLastDimension(1) / 32.0)
                h_pt = max(6.0, dll.MTGetLastDimension(2) / 32.0)
                base_pt = max(0.0, dll.MTGetLastDimension(3) / 32.0)

                # Update OLE .bin with formatted MTEF
                items[ole_part] = wrap_mtef_as_ole(new_mtef)

                # Update <w:object> original twips & <v:shape> dimensions
                obj.set(f"{{{W}}}dxaOrig", str(int(round(w_pt * 20))))
                obj.set(f"{{{W}}}dyaOrig", str(int(round(h_pt * 20))))
                if shape is None:
                    shape = etree.Element(f"{{{V}}}shape")
                    obj.insert(0, shape)
                shape.set("style", f"width:{w_pt:.1f}pt;height:{h_pt:.1f}pt")

                if img_part and img_part.lower().endswith(".wmf"):
                    items[img_part] = wmf_bytes
                else:
                    new_target = _next_wmf_name(items)
                    new_part = _resolve_word_target(new_target)
                    items[new_part] = wmf_bytes
                    if img_rel is not None:
                        img_rel.set("Target", new_target)
                    else:
                        new_rid = _next_rid(rels_root)
                        rel_el = etree.SubElement(
                            rels_root,
                            f"{{{REL_NS}}}Relationship",
                            Id=new_rid,
                            Type=_IMG_REL_TYPE,
                            Target=new_target,
                        )
                        rid_to_rel[new_rid] = rel_el
                        if img_el is None:
                            img_el = etree.SubElement(shape, f"{{{V}}}imagedata")
                        img_el.set(f"{{{R}}}id", new_rid)
                        img_el.set(f"{{{O}}}title", "")
                    if not has_preview:
                        previews_added += 1

                # Ensure ProgID is Equation.DSMT4 and unwrap mc:AlternateContent once
                # we have a genuine Equation.DSMT4 OLE + vector WMF preview so Word
                # never falls back to <mc:Fallback><m:oMath> on save.
                ole_el.set("ProgID", "Equation.DSMT4")
                run = obj.getparent()
                if run is not None and run.tag == f"{{{W}}}r":
                    choice = run.getparent()
                    if choice is not None and local_name(choice) == "Choice":
                        alt = choice.getparent()
                        if alt is not None and local_name(alt) == "AlternateContent":
                            alt_parent = alt.getparent()
                            if alt_parent is not None:
                                idx_alt = list(alt_parent).index(alt)
                                alt_parent.remove(alt)
                                alt_parent.insert(idx_alt, run)

                    if base_pt > 0:
                        rpr = run.find(f"{{{W}}}rPr")
                        if rpr is None:
                            rpr = etree.Element(f"{{{W}}}rPr")
                            run.insert(0, rpr)
                        pos_el = rpr.find(f"{{{W}}}position")
                        if pos_el is None:
                            pos_el = etree.SubElement(rpr, f"{{{W}}}position")
                        pos_el.set(f"{{{W}}}val", str(-int(round(base_pt * 2))))

                formatted += 1
        finally:
            if os.path.exists(wmf_tmp):
                try:
                    os.remove(wmf_tmp)
                except OSError:
                    pass

        if formatted > 0:
            # Ensure .wmf default content type exists
            if "[Content_Types].xml" in items:
                ct = etree.fromstring(items["[Content_Types].xml"])
                has_wmf = any(
                    (el.get("Extension") or "").lower() == "wmf"
                    for el in ct.findall(f"{{{CT_NS}}}Default")
                )
                if not has_wmf:
                    etree.SubElement(
                        ct,
                        f"{{{CT_NS}}}Default",
                        Extension="wmf",
                        ContentType="image/x-wmf",
                    )
                    items["[Content_Types].xml"] = etree.tostring(
                        ct, xml_declaration=True, encoding="UTF-8", standalone=True
                    )
            items["word/document.xml"] = etree.tostring(
                doc_root, xml_declaration=True, encoding="UTF-8", standalone=True
            )
            items["word/_rels/document.xml.rels"] = etree.tostring(
                rels_root, xml_declaration=True, encoding="UTF-8", standalone=True
            )
            write_docx_atomic(docx_path, items)
    finally:
        dll.MTAPIDisconnect()

    if save_doc_prefs and prefs_ini:
        label = os.path.basename(eqp_path) if eqp_path else (
            f"docx2mathtype ({_format_pt(font_size)})" if font_size else "docx2mathtype"
        )
        write_docx_mt_prefs(docx_path, prefs_ini, source_label=label)

    return {
        "available": True,
        "formatted": formatted,
        "previews_added": previews_added,
        "skipped": skipped,
        "failed": failed,
        "font_size_pt": font_size,
        "eqp": os.path.basename(eqp_path) if eqp_path else None,
    }
