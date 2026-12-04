#!/usr/bin/env python3
"""Read-only OOXML (.docx, .pptx, .xlsx) text and metadata extractor.

Outputs UTF-8 JSON Lines (JSONL) to stdout.
Requires Python >= 3.8 and uses only the Python standard library.
No network access and no filesystem writes.

坐标语法以 SKILL.md §10 为准。
"""

import io
import json
import lzma
import posixpath
import re
import sys
import urllib.parse
import xml.etree.ElementTree as ET
import zipfile
import zlib
from pathlib import Path
from typing import Dict, Iterable, Iterator, List, NamedTuple, Optional, Sequence, Set, Tuple, Union

SUPPORTED_EXTENSIONS = (".docx", ".pptx", ".xlsx")
OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
DEFAULT_MAX_ZIP_ENTRIES = 2000
DEFAULT_MAX_PART_BYTES = 50 * 1024 * 1024
DEFAULT_MAX_TOTAL_BYTES = 100 * 1024 * 1024
READ_CHUNK_BYTES = 65536
ARCHIVE_ERRORS = (zipfile.BadZipFile, zipfile.LargeZipFile, zlib.error, lzma.LZMAError, RuntimeError, OSError, EOFError)
DC_NS = "http://purl.org/dc/elements/1.1/"
CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
CORE_FIELDS: Sequence[Tuple[str, str, str]] = (
    (DC_NS, "creator", "dc:creator"), (CP_NS, "lastModifiedBy", "cp:lastModifiedBy"),
    (DC_NS, "title", "dc:title"), (DC_NS, "subject", "dc:subject"), (DC_NS, "description", "dc:description"),
    (CP_NS, "keywords", "cp:keywords"), (CP_NS, "category", "cp:category"), (CP_NS, "contentStatus", "cp:contentStatus"),
)
APP_FIELDS = ("Application", "Company", "Template", "Manager", "PresentationFormat", "HyperlinkBase")
CUSTOM_TEXT_TYPES: Set[str] = {"lpwstr", "lpstr", "bstr"}
EXCLUDED_TIME_PROPS: Set[str] = {
    "created", "modified", "lastprinted", "totaltime", "edittime", "editingtime", "createddate", "modifieddate"
}
NOTES_SKIP_PH: Set[str] = {"sldNum", "hdr", "ftr", "dt", "sldImg"}
DOCX_UNWRAP: Set[str] = {"customXml", "smartTag", "ins", "moveTo"}
DOCX_SKIP_NOTES: Set[str] = {"separator", "continuationseparator", "continuationnotice"}
DOCX_RUN_TOKENS: Dict[str, str] = {"tab": "\t", "br": "\n", "cr": "\n", "noBreakHyphen": "-", "softHyphen": "\u00ad"}
_CELL_REF_RE = re.compile(r"^([A-Za-z]+)([0-9]+)$")
_NUM_RE = re.compile(r"([0-9]+)")


class ExtractionError(Exception):
    """Raised when input is unsupported, unreadable, corrupted, or unsafe."""


class ZipLimits(NamedTuple):
    max_entries: int = DEFAULT_MAX_ZIP_ENTRIES
    max_part_bytes: int = DEFAULT_MAX_PART_BYTES
    max_total_bytes: int = DEFAULT_MAX_TOTAL_BYTES


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[1] if "}" in tag else tag
def _child(elem: Optional[ET.Element], name: str) -> Optional[ET.Element]:
    return next((s for s in elem if _local(s.tag) == name), None) if elem is not None else None
def _children(elem: ET.Element, name: str) -> List[ET.Element]:
    return [s for s in elem if _local(s.tag) == name]
def _get_rel_id(elem: ET.Element) -> str:
    return next((v for k, v in elem.attrib.items() if _local(k) == "id" and "relationships" in k), "")
def _ooxml_bool(elem: Optional[ET.Element]) -> bool:
    return False if elem is None else next((v.strip().lower() not in ("0", "false", "off") for k, v in elem.attrib.items() if _local(k) == "val"), True)
def _is_hidden(val: Optional[str]) -> bool:
    return val is not None and val.strip().lower() in ("1", "true", "on")
def _has_text(text: str) -> bool:
    return text.strip(" \t\r\n") != ""
def _natural_key(text: str) -> List[Union[int, str]]:
    return [int(p) if i % 2 == 1 else p.lower() for i, p in enumerate(_NUM_RE.split(text))]
def _rel_matches(rel_type: str, suffix: str) -> bool:
    return rel_type.lower().replace("-", "").endswith(suffix.lower().replace("-", ""))

def _rec(kind: str, text: str, loc: Optional[str] = None, hidden: bool = False, locked: bool = False) -> Dict[str, object]:
    out: Dict[str, object] = {"kind": kind}
    if loc is not None:
        out["loc"] = loc
    out["text"] = text
    if locked:
        out["locked"] = True
    if hidden:
        out["hidden"] = True
    return out

def _select_alternate(elem: ET.Element) -> List[ET.Element]:
    """Select active branch of mc:AlternateContent (Choice first, else Fallback)."""
    node = _child(elem, "Choice")
    if node is None:
        node = _child(elem, "Fallback")
    return list(node) if node is not None else []

def _iter_mc(nodes: Iterable[ET.Element], tags: Set[str]) -> Iterator[ET.Element]:
    for child in nodes:
        name = _local(child.tag)
        if name == "AlternateContent":
            yield from _iter_mc(_select_alternate(child), tags)
        elif name in tags:
            yield child
        else:
            yield from _iter_mc(child, tags)

def _cnvpr_info(elem: ET.Element, nv_tag: str, parent_hidden: bool) -> Tuple[str, str, bool]:
    cnvpr = _child(_child(elem, nv_tag), "cNvPr")
    if cnvpr is None:
        return "", "", parent_hidden
    return " ".join(cnvpr.attrib.get("name", "").split()), cnvpr.attrib.get("descr", "").strip(" \t\r\n"), parent_hidden or _is_hidden(cnvpr.attrib.get("hidden"))

def _reject_doctype(raw: bytes, member_name: str) -> None:
    low = raw.lower()
    if b"<!doctype" in low or b"<!entity" in low:
        raise ExtractionError("Security error: forbidden XML declaration in %s" % member_name)
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")) or b"\x00" in raw[:4096]:
        for enc in ("utf-16", "utf-16-le", "utf-16-be"):
            dec = raw.decode(enc, errors="ignore").lower()
            if "<!doctype" in dec or "<!entity" in dec:
                raise ExtractionError("Security error: forbidden XML declaration in %s" % member_name)

def _norm_path(base_part: str, target: str) -> Optional[str]:
    cleaned = target.replace("\\", "/").strip()
    if not cleaned:
        return None
    base_dir = posixpath.dirname(base_part)
    norm = posixpath.normpath(cleaned.lstrip("/") if cleaned.startswith("/") else (posixpath.join(base_dir, cleaned) if base_dir else cleaned)).lstrip("/")
    return None if (not norm or norm in (".", "..") or norm.startswith("../")) else norm


class SafeZipReader:
    """Read-only OOXML archive reader enforcing zip-bomb and XML safety guards."""

    def __init__(self, zf: zipfile.ZipFile, limits: Optional[ZipLimits] = None) -> None:
        self._zf = zf
        self.limits = limits if limits is not None else ZipLimits()
        self.total_bytes_read = 0
        infos = zf.infolist()
        if len(infos) > self.limits.max_entries:
            raise ExtractionError("Archive exceeds entry limit (%d > %d)" % (len(infos), self.limits.max_entries))
        self._exact: Dict[str, zipfile.ZipInfo] = {}
        self._lower: Dict[str, zipfile.ZipInfo] = {}
        for info in infos:
            norm = info.filename.replace("\\", "/").lstrip("/")
            self._exact[norm] = info
            self._lower.setdefault(norm.lower(), info)

    def resolve_member(self, path: str) -> Optional[str]:
        norm = path.replace("\\", "/").lstrip("/")
        unq = urllib.parse.unquote(norm)
        for cand in (norm, unq):
            if cand in self._exact:
                return cand
        info = self._lower.get(norm.lower()) or self._lower.get(unq.lower())
        return info.filename.replace("\\", "/").lstrip("/") if info is not None else None

    def read_bytes(self, path: str) -> bytes:
        member = self.resolve_member(path)
        if member is None:
            raise KeyError(path)
        info = self._exact[member]
        if info.flag_bits & 0x1:
            raise ExtractionError("Encrypted archive entry is not supported: %s" % member)

        def _check(part_b: int, total_b: int) -> None:
            if part_b > self.limits.max_part_bytes:
                raise ExtractionError("Part exceeds size limit (%d bytes): %s" % (self.limits.max_part_bytes, member))
            if total_b > self.limits.max_total_bytes:
                raise ExtractionError("Archive exceeds total read limit (%d bytes)" % self.limits.max_total_bytes)

        _check(info.file_size, self.total_bytes_read + info.file_size)
        chunks: List[bytes] = []
        part_bytes = 0
        try:
            with self._zf.open(info, "r") as stream:
                for chunk in iter(lambda: stream.read(READ_CHUNK_BYTES), b""):
                    part_bytes += len(chunk)
                    self.total_bytes_read += len(chunk)
                    _check(part_bytes, self.total_bytes_read)
                    chunks.append(chunk)
        except ExtractionError:
            raise
        except ARCHIVE_ERRORS as exc:
            raise ExtractionError("Failed to read archive member %s: %s" % (member, exc))
        return b"".join(chunks)

    def read_xml(self, path: str) -> ET.Element:
        member = self.resolve_member(path)
        if member is None:
            raise KeyError(path)
        raw = self.read_bytes(member)
        _reject_doctype(raw, member)
        try:
            return ET.fromstring(raw)
        except (ET.ParseError, ValueError, LookupError) as exc:
            raise ExtractionError("Malformed XML in %s: %s" % (member, exc))
    def read_xml_optional(self, path: str) -> Optional[ET.Element]:
        return self.read_xml(path) if self.resolve_member(path) is not None else None
    def read_rels(self, part_path: str) -> Dict[str, Tuple[str, str]]:
        dname, bname = posixpath.dirname(part_path), posixpath.basename(part_path)
        rels_path = "_rels/.rels" if not part_path else ("%s/_rels/%s.rels" % (dname, bname) if dname else "_rels/%s.rels" % bname)
        root = self.read_xml_optional(rels_path)
        rels: Dict[str, Tuple[str, str]] = {}
        for child in (_children(root, "Relationship") if root is not None else ()):
            if child.attrib.get("TargetMode", "").lower() != "external":
                rid, target = child.attrib.get("Id", ""), child.attrib.get("Target", "")
                resolved = _norm_path(part_path, target) if rid and target else None
                if resolved is not None:
                    rels[rid] = (child.attrib.get("Type", ""), resolved)
        return rels
    def find_rels(self, rels: Dict[str, Tuple[str, str]], suffix: str) -> List[str]:
        return sorted({res for rt, tgt in rels.values() if _rel_matches(rt, suffix) for res in (self.resolve_member(tgt),) if res}, key=_natural_key)
    def find_rel(self, rels: Dict[str, Tuple[str, str]], suffix: str, default_path: str) -> Optional[str]:
        found = self.find_rels(rels, suffix)
        return found[0] if found else self.resolve_member(default_path)


# --- Metadata (yielded before body/slide/sheet records) ---

def _extract_metadata(reader: SafeZipReader, root_rels: Dict[str, Tuple[str, str]]) -> Iterator[Dict[str, object]]:
    core_path = reader.find_rel(root_rels, "/metadata/core-properties", "docProps/core.xml")
    if core_path is not None:
        core_root = reader.read_xml(core_path)
        for uri, tag_local, display in CORE_FIELDS:
            found = core_root.find("{%s}%s" % (uri, tag_local))
            elem = found if found is not None else _child(core_root, tag_local)
            if elem is not None and elem.text and elem.text.strip():
                yield _rec("meta", elem.text.strip(), "元数据 %s %s" % (core_path, display))
    app_path = reader.find_rel(root_rels, "/relationships/extended-properties", "docProps/app.xml")
    if app_path is not None:
        by_local = {_local(c.tag): c for c in reversed(list(reader.read_xml(app_path)))}
        for field in APP_FIELDS:
            elem = by_local.get(field)
            if elem is not None and elem.text and elem.text.strip():
                yield _rec("meta", elem.text.strip(), "元数据 %s %s" % (app_path, field))
    custom_path = reader.find_rel(root_rels, "/relationships/custom-properties", "docProps/custom.xml")
    if custom_path is not None:
        for prop in _children(reader.read_xml(custom_path), "property"):
            pname = " ".join(prop.attrib.get("name", "").split())
            if not pname or pname.lower().replace(" ", "").replace("_", "").replace("-", "") in EXCLUDED_TIME_PROPS:
                continue
            for val_el in prop:
                if _local(val_el.tag).lower() in CUSTOM_TEXT_TYPES and val_el.text and val_el.text.strip():
                    yield _rec("meta", val_el.text.strip(), "元数据 %s %s" % (custom_path, pname))
                break


# --- DOCX extraction ---

DOCX_MEDIA_CONTAINERS: Set[str] = {"inline", "anchor", "wgp", "grpSp", "wsp", "pic"}

def _docx_node_hidden(elem: ET.Element, cur_h: bool) -> bool:
    if cur_h:
        return True
    for tag in ("docPr", "cNvPr"):
        node = _child(elem, tag)
        if node is not None and _is_hidden(node.attrib.get("hidden")):
            return True
    for nv in ("nvPicPr", "nvGrpSpPr", "nvSpPr"):
        cnv = _child(_child(elem, nv), "cNvPr")
        if cnv is not None and _is_hidden(cnv.attrib.get("hidden")):
            return True
    return False

def _collect_docx_drawing(
    drawing: ET.Element, hidden: bool, boxes: Optional[List[Tuple[ET.Element, bool]]], alts: List[Tuple[str, bool]]
) -> None:
    seen_idx: Dict[str, int] = {}
    def _walk(nodes: Iterable[ET.Element], cur_h: bool) -> None:
        for ch in nodes:
            name = _local(ch.tag)
            if name == "AlternateContent":
                _walk(_select_alternate(ch), cur_h)
            elif name == "txbxContent":
                if boxes is not None:
                    boxes.append((ch, cur_h))
            elif name not in ("del", "moveFrom", "rPr", "pPr"):
                next_h = _docx_node_hidden(ch, cur_h) if name in DOCX_MEDIA_CONTAINERS else cur_h
                raw = ch.attrib.get("descr", "") if name in ("docPr", "cNvPr") else (ch.attrib.get("alt", "") if name == "shape" else "")
                cleaned = raw.strip(" \t\r\n")
                if _has_text(cleaned):
                    alt_h = next_h or _is_hidden(ch.attrib.get("hidden"))
                    if cleaned not in seen_idx:
                        seen_idx[cleaned] = len(alts)
                        alts.append((cleaned, alt_h))
                    elif alt_h:
                        alts[seen_idx[cleaned]] = (cleaned, True)
                _walk(ch, next_h)
    _walk(drawing, hidden)

def _extract_docx_para(p_elem: ET.Element, collect_boxes: bool = True) -> Tuple[str, bool, List[Tuple[ET.Element, bool]], List[Tuple[str, bool]]]:
    pieces: List[str] = []
    hidden_flag = [False]
    boxes: Optional[List[Tuple[ET.Element, bool]]] = [] if collect_boxes else None
    alts: List[Tuple[str, bool]] = []

    def _walk(nodes: Iterable[ET.Element], r_hidden: bool = False) -> None:
        for ch in nodes:
            name = _local(ch.tag)
            if name == "r":
                rpr = _child(ch, "rPr")
                is_h = rpr is not None and any(_local(p.tag) in ("vanish", "webHidden") and _ooxml_bool(p) for p in rpr)
                rparts: List[str] = []
                for sub in ch:
                    sn = _local(sub.tag)
                    if sn == "t" and sub.text:
                        rparts.append(sub.text)
                    elif sn in DOCX_RUN_TOKENS:
                        rparts.append(DOCX_RUN_TOKENS[sn])
                    elif sn in ("drawing", "pict", "object", "AlternateContent", "txbxContent"):
                        _walk((sub,), is_h)
                if rparts:
                    pieces.append("".join(rparts))
                    if is_h:
                        hidden_flag[0] = True
            elif name == "AlternateContent":
                _walk(_select_alternate(ch), r_hidden)
            elif name in ("ins", "hyperlink", "smartTag", "fldSimple", "customXml", "moveTo"):
                _walk(ch, r_hidden)
            elif name == "sdt":
                sdt_c = _child(ch, "sdtContent")
                if sdt_c is not None:
                    _walk(sdt_c, r_hidden)
            elif name in ("drawing", "pict", "object"):
                _collect_docx_drawing(ch, r_hidden, boxes, alts)
            elif name == "txbxContent" and boxes is not None:
                boxes.append((ch, r_hidden))

    _walk(p_elem)
    return "".join(pieces), hidden_flag[0], (boxes if boxes is not None else []), alts

def _iter_docx_nodes(nodes: Iterable[ET.Element], tags: Set[str]) -> Iterator[ET.Element]:
    for ch in nodes:
        name = _local(ch.tag)
        if name in tags:
            yield ch
        elif name == "sdt":
            sdt_c = _child(ch, "sdtContent")
            if sdt_c is not None:
                yield from _iter_docx_nodes(sdt_c, tags)
        elif name in DOCX_UNWRAP or name == "AlternateContent":
            yield from _iter_docx_nodes(_select_alternate(ch) if name == "AlternateContent" else ch, tags)

def _iter_docx_all_paras(container: ET.Element, collect_boxes: bool = True) -> Iterator[Tuple[str, bool, List[Tuple[ET.Element, bool]], List[Tuple[str, bool]]]]:
    for blk in _iter_docx_nodes(container, {"p", "tbl"}):
        if _local(blk.tag) == "p":
            yield _extract_docx_para(blk, collect_boxes)
        else:
            for row in _iter_docx_nodes(blk, {"tr"}):
                for cell in _iter_docx_nodes(row, {"tc"}):
                    yield from _iter_docx_all_paras(cell, collect_boxes)

def _emit_docx_container(
    root: ET.Element, label: str, ckey: str, counters: Dict[str, int], collect_boxes: bool, parent_hidden: bool = False
) -> Iterator[Dict[str, object]]:
    paras, boxes, alts = [], [], []
    for text, is_h, p_boxes, p_alts in _iter_docx_all_paras(root, collect_boxes):
        if _has_text(text):
            paras.append((text, parent_hidden or is_h))
        boxes.extend((b, parent_hidden or bh) for b, bh in p_boxes)
        alts.extend((a, parent_hidden or ah) for a, ah in p_alts)
    if paras:
        counters[ckey] += 1
        for p_idx, (text, is_h) in enumerate(paras, start=1):
            yield _rec("text", text, "%s %d 段 %d" % (label, counters[ckey], p_idx), hidden=is_h)
    yield from _emit_docx_media(alts, boxes, counters)

def _emit_docx_media(alts: Sequence[Tuple[str, bool]], boxes: Sequence[Tuple[ET.Element, bool]], counters: Dict[str, int]) -> Iterator[Dict[str, object]]:
    for alt_text, is_h in alts:
        counters["alt"] += 1
        yield _rec("text", alt_text, "图片 %d 替代文本" % counters["alt"], hidden=is_h)
    for txbx, box_h in boxes:
        yield from _emit_docx_container(txbx, "文本框", "textbox", counters, False, parent_hidden=box_h)

def _emit_docx_table(tbl: ET.Element, counters: Dict[str, int]) -> Iterator[Dict[str, object]]:
    counters["table"] += 1
    t_idx = counters["table"]
    for r_idx, row in enumerate(_iter_docx_nodes(tbl, {"tr"}), start=1):
        for c_idx, tc in enumerate(_iter_docx_nodes(row, {"tc"}), start=1):
            p_idx = 0
            for blk in _iter_docx_nodes(tc, {"p", "tbl"}):
                if _local(blk.tag) == "p":
                    text, is_h, boxes, alts = _extract_docx_para(blk, True)
                    if _has_text(text):
                        p_idx += 1
                        yield _rec("text", text, "表 %d R%dC%d 段 %d" % (t_idx, r_idx, c_idx, p_idx), hidden=is_h)
                    yield from _emit_docx_media(alts, boxes, counters)
                else:
                    yield from _emit_docx_table(blk, counters)

def _extract_docx(reader: SafeZipReader, root_rels: Dict[str, Tuple[str, str]]) -> Iterator[Dict[str, object]]:
    doc_path = reader.find_rel(root_rels, "/relationships/officeDocument", "word/document.xml")
    if doc_path is None:
        raise ExtractionError("Invalid .docx archive: missing word/document.xml")
    doc_root = reader.read_xml(doc_path)
    body = _child(doc_root, "body")
    if body is None:
        raise ExtractionError("Invalid .docx document: missing <w:body>")
    doc_rels = reader.read_rels(doc_path)
    yield from _extract_metadata(reader, root_rels)

    counters = {k: 0 for k in ("para", "table", "textbox", "alt", "header", "footer", "footnote", "comment")}
    for blk in _iter_docx_nodes(body, {"p", "tbl"}):
        if _local(blk.tag) == "p":
            text, is_h, boxes, alts = _extract_docx_para(blk, True)
            if _has_text(text):
                counters["para"] += 1
                yield _rec("text", text, "段落 %d" % counters["para"], hidden=is_h)
            yield from _emit_docx_media(alts, boxes, counters)
        else:
            yield from _emit_docx_table(blk, counters)

    for ref_tag, suffix, label, ckey in (
        ("headerReference", "/relationships/header", "页眉", "header"),
        ("footerReference", "/relationships/footer", "页脚", "footer"),
    ):
        ref_paths = [
            reader.resolve_member(doc_rels[rid][1])
            for e in _iter_mc(doc_root, {ref_tag})
            for rid in (_get_rel_id(e),) if rid in doc_rels
        ]
        ordered = list(dict.fromkeys(p for p in ref_paths + reader.find_rels(doc_rels, suffix) if p))
        for part_path in ordered:
            yield from _emit_docx_container(reader.read_xml(part_path), label, ckey, counters, True)

    for suffix, default_p, item_tag, label, ckey in (
        ("/relationships/footnotes", "word/footnotes.xml", "footnote", "脚注", "footnote"),
        ("/relationships/endnotes", "word/endnotes.xml", "endnote", "脚注", "footnote"),
        ("/relationships/comments", "word/comments.xml", "comment", "批注", "comment"),
    ):
        part_path = reader.find_rel(doc_rels, suffix, default_p)
        if part_path is None:
            continue
        for item in _children(reader.read_xml(part_path), item_tag):
            if next((v.lower() for k, v in item.attrib.items() if _local(k) == "type"), "") in DOCX_SKIP_NOTES:
                continue
            texts, any_h = [], False
            for text, is_h, _, _ in _iter_docx_all_paras(item, collect_boxes=False):
                if _has_text(text):
                    texts.append(text)
                    any_h = any_h or is_h
            if texts:
                counters[ckey] += 1
                yield _rec("text", "\n".join(texts), "%s %d" % (label, counters[ckey]), hidden=any_h)


# --- PPTX extraction ---

def _extract_txbody(txbody: Optional[ET.Element]) -> List[str]:
    paras: List[str] = []
    for p_el in (_children(txbody, "p") if txbody is not None else ()):
        parts: List[str] = []
        for ch in p_el:
            nm = _local(ch.tag)
            if nm in ("r", "fld"):
                parts.extend(t.text for t in _children(ch, "t") if t.text)
            elif nm in ("br", "tab"):
                parts.append("\n" if nm == "br" else "\t")
        txt = "".join(parts)
        if _has_text(txt):
            paras.append(txt)
    return paras

def _walk_pptx_sptree(nodes: Iterable[ET.Element], s_idx: int, parent_h: bool, counters: Dict[str, int]) -> Iterator[Dict[str, object]]:
    for ch in nodes:
        nm = _local(ch.tag)
        if nm == "AlternateContent":
            yield from _walk_pptx_sptree(_select_alternate(ch), s_idx, parent_h, counters)
        elif nm == "sp":
            paras = _extract_txbody(_child(ch, "txBody"))
            if not paras:
                continue
            counters["shape"] += 1
            sname, _, is_h = _cnvpr_info(ch, "nvSpPr", parent_h)
            for p_idx, txt in enumerate(paras, start=1):
                loc = ("幻灯片 %d · 形状 %d「%s」· 段 %d" % (s_idx, counters["shape"], sname, p_idx) if sname
                       else "幻灯片 %d · 形状 %d · 段 %d" % (s_idx, counters["shape"], p_idx))
                yield _rec("text", txt, loc, hidden=is_h)
        elif nm == "pic":
            _, descr, is_h = _cnvpr_info(ch, "nvPicPr", parent_h)
            if _has_text(descr):
                counters["alt"] += 1
                yield _rec("text", descr, "幻灯片 %d · 图片 %d 替代文本" % (s_idx, counters["alt"]), hidden=is_h)
        elif nm == "grpSp":
            _, _, grp_h = _cnvpr_info(ch, "nvGrpSpPr", parent_h)
            yield from _walk_pptx_sptree(ch, s_idx, grp_h, counters)
        elif nm == "graphicFrame":
            _, _, frame_h = _cnvpr_info(ch, "nvGraphicFramePr", parent_h)
            for tbl in _iter_mc(ch, {"tbl"}):
                counters["table"] += 1
                for r_idx, tr in enumerate(_children(tbl, "tr"), start=1):
                    for c_idx, tc in enumerate(_children(tr, "tc"), start=1):
                        for p_idx, txt in enumerate(_extract_txbody(_child(tc, "txBody")), start=1):
                            yield _rec("text", txt, "幻灯片 %d · 表 %d R%dC%d 段 %d" % (s_idx, counters["table"], r_idx, c_idx, p_idx), hidden=frame_h)

def _walk_pptx_notes(nodes: Iterable[ET.Element], s_idx: int, parent_h: bool, counter: List[int]) -> Iterator[Dict[str, object]]:
    for ch in nodes:
        nm = _local(ch.tag)
        if nm == "AlternateContent":
            yield from _walk_pptx_notes(_select_alternate(ch), s_idx, parent_h, counter)
        elif nm == "grpSp":
            _, _, grp_h = _cnvpr_info(ch, "nvGrpSpPr", parent_h)
            yield from _walk_pptx_notes(ch, s_idx, grp_h, counter)
        elif nm == "sp":
            ph = _child(_child(_child(ch, "nvSpPr"), "nvPr"), "ph")
            if ph is None or ph.attrib.get("type", "") not in NOTES_SKIP_PH:
                _, _, is_h = _cnvpr_info(ch, "nvSpPr", parent_h)
                for txt in _extract_txbody(_child(ch, "txBody")):
                    counter[0] += 1
                    yield _rec("text", txt, "幻灯片 %d · 备注 · 段 %d" % (s_idx, counter[0]), hidden=is_h)

def _extract_pptx(reader: SafeZipReader, root_rels: Dict[str, Tuple[str, str]]) -> Iterator[Dict[str, object]]:
    pres_path = reader.find_rel(root_rels, "/relationships/officeDocument", "ppt/presentation.xml")
    if pres_path is None:
        raise ExtractionError("Invalid .pptx archive: missing ppt/presentation.xml")
    pres_root = reader.read_xml(pres_path)
    pres_rels = reader.read_rels(pres_path)
    yield from _extract_metadata(reader, root_rels)

    slide_targets: List[str] = []
    sld_lst = _child(pres_root, "sldIdLst")
    for sld_id in (_children(sld_lst, "sldId") if sld_lst is not None else ()):
        rid = _get_rel_id(sld_id)
        if rid and rid in pres_rels:
            res = reader.resolve_member(pres_rels[rid][1])
            if res is not None:
                slide_targets.append(res)
            else:
                yield _rec("notice", "Skipped missing slide target: %s" % pres_rels[rid][1])
        else:
            yield _rec("notice", "Skipped slide without valid relationship: %s" % (rid or "<missing>"))
    if not slide_targets:
        yield _rec("notice", "Presentation contains no slides")

    for s_idx, slide_path in enumerate(slide_targets, start=1):
        slide_root = reader.read_xml(slide_path)
        show = slide_root.attrib.get("show")
        s_h = show is not None and show.strip().lower() in ("0", "false", "off")
        sptree = _child(_child(slide_root, "cSld"), "spTree")
        if sptree is not None:
            yield from _walk_pptx_sptree(sptree, s_idx, s_h, {"shape": 0, "table": 0, "alt": 0})
        slide_rels = reader.read_rels(slide_path)
        notes = reader.find_rels(slide_rels, "/notesslide")
        ntree = _child(_child(reader.read_xml(notes[0]), "cSld"), "spTree") if notes else None
        if ntree is not None:
            yield from _walk_pptx_notes(ntree, s_idx, s_h, [0])
        cm_idx = 0
        for cm_path in reader.find_rels(slide_rels, "/comments"):
            for cm in _iter_mc(reader.read_xml(cm_path), {"cm"}):
                t_el = _child(cm, "text")
                cm_txt = t_el.text if (t_el is not None and t_el.text and _has_text(t_el.text)) else "\n".join(_extract_txbody(_child(cm, "txBody")))
                if _has_text(cm_txt):
                    cm_idx += 1
                    yield _rec("text", cm_txt, "幻灯片 %d · 批注 %d" % (s_idx, cm_idx), hidden=s_h)
                reply_lst = _child(cm, "replyLst")
                if reply_lst is not None:
                    for rep in _iter_mc(reply_lst, {"reply"}):
                        rt_el = _child(rep, "text")
                        rep_txt = rt_el.text if (rt_el is not None and rt_el.text and _has_text(rt_el.text)) else "\n".join(_extract_txbody(_child(rep, "txBody")))
                        if _has_text(rep_txt):
                            cm_idx += 1
                            yield _rec("text", rep_txt, "幻灯片 %d · 批注 %d" % (s_idx, cm_idx), hidden=s_h)


# --- XLSX extraction ---

def _col_to_index(letters: str) -> int:
    res = 0
    for ch in letters.upper():
        res = res * 26 + ord(ch) - 64
    return res
def _index_to_col(idx: int) -> str:
    chars: List[str] = []
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        chars.append(chr(65 + rem))
    return "".join(reversed(chars))
def _quote_sheet(name: str) -> str:
    return "'%s'" % name.replace("'", "''") if any(c in name for c in (" ", "\t", "!", "'")) else name

def _xlsx_rich_text(elem: Optional[ET.Element]) -> str:
    parts: List[str] = []
    for ch in (elem if elem is not None else ()):
        nm = _local(ch.tag)
        if nm == "t" and ch.text:
            parts.append(ch.text)
        elif nm == "r":
            parts.extend(t.text for t in _children(ch, "t") if t.text)
    return "".join(parts)

def _walk_xlsx_drawing_alts(nodes: Iterable[ET.Element], inh_h: bool) -> Iterator[Tuple[str, bool]]:
    for ch in nodes:
        nm = _local(ch.tag)
        if nm == "AlternateContent":
            yield from _walk_xlsx_drawing_alts(_select_alternate(ch), inh_h)
        elif nm == "grpSp":
            _, _, g_h = _cnvpr_info(ch, "nvGrpSpPr", inh_h)
            yield from _walk_xlsx_drawing_alts(ch, g_h)
        elif nm == "cNvPr":
            descr = ch.attrib.get("descr", "").strip(" \t\r\n")
            if _has_text(descr):
                yield (descr, inh_h or _is_hidden(ch.attrib.get("hidden")))
        else:
            yield from _walk_xlsx_drawing_alts(ch, inh_h)

def _extract_xlsx(reader: SafeZipReader, root_rels: Dict[str, Tuple[str, str]]) -> Iterator[Dict[str, object]]:
    wb_path = reader.find_rel(root_rels, "/relationships/officeDocument", "xl/workbook.xml")
    if wb_path is None:
        raise ExtractionError("Invalid .xlsx archive: missing xl/workbook.xml")
    sheets_el = _child(reader.read_xml(wb_path), "sheets")
    if sheets_el is None:
        raise ExtractionError("Invalid .xlsx workbook: missing <sheets>")
    wb_rels = reader.read_rels(wb_path)
    yield from _extract_metadata(reader, root_rels)

    ss_path = reader.find_rel(wb_rels, "/relationships/sharedStrings", "xl/sharedStrings.xml")
    shared = [_xlsx_rich_text(si) for si in _children(reader.read_xml(ss_path), "si")] if ss_path else []

    sheet_entries: List[Tuple[str, str, bool]] = []
    for sh in _children(sheets_el, "sheet"):
        name = sh.attrib.get("name", "")
        is_h = sh.attrib.get("state", "visible").strip().lower() in ("hidden", "veryhidden")
        rid = _get_rel_id(sh)
        rel_type, target = wb_rels.get(rid, ("", ""))
        if not target:
            yield _rec("notice", "Skipped sheet without valid relationship: %s" % name)
        elif not _rel_matches(rel_type, "/worksheet"):
            yield _rec("notice", "Skipped non-worksheet tab '%s' (%s)" % (name, target))
        else:
            res = reader.resolve_member(target)
            if res is None:
                yield _rec("notice", "Skipped missing worksheet target for '%s': %s" % (name, target))
            else:
                sheet_entries.append((name, res, is_h))

    for sheet_name, sheet_path, s_h in sheet_entries:
        s_label = _quote_sheet(sheet_name)
        s_data = _child(reader.read_xml(sheet_path), "sheetData")
        prev_row = 0
        for row_el in (_children(s_data, "row") if s_data is not None else ()):
            r_attr = row_el.attrib.get("r", "")
            row_num = int(r_attr) if (r_attr.isascii() and r_attr.isdigit()) else prev_row + 1
            prev_row, prev_col = row_num, 0
            for cell in _children(row_el, "c"):
                ref = cell.attrib.get("r", "").strip()
                m = _CELL_REF_RE.match(ref) if ref else None
                col_num, cref = (_col_to_index(m.group(1)), "%s%s" % (m.group(1).upper(), m.group(2))) if m else (prev_col + 1, "%s%d" % (_index_to_col(prev_col + 1), row_num))
                prev_col = col_num
                ctype = cell.attrib.get("t", "")
                f_el, v_el, is_el = _child(cell, "f"), _child(cell, "v"), _child(cell, "is")
                loc = "%s!%s" % (s_label, cref)
                v_raw = v_el.text if (v_el is not None and v_el.text is not None) else ""
                val_txt = ""
                if ctype == "inlineStr":
                    val_txt = _xlsx_rich_text(is_el)
                elif ctype == "s":
                    v_s = v_raw.strip()
                    if v_s.isascii() and v_s.isdigit():
                        idx = int(v_s)
                        if 0 <= idx < len(shared):
                            val_txt = shared[idx]
                        else:
                            yield _rec("notice", "Out-of-range shared string index %d at %s" % (idx, loc))
                elif ctype == "b":
                    val_txt = {"1": "TRUE", "0": "FALSE"}.get(v_raw.strip(), v_raw.strip())
                else:
                    val_txt = v_raw
                if f_el is not None:
                    f_raw = (f_el.text or "").strip().lstrip("=")
                    hv = _has_text(val_txt)
                    disp = "%s (=%s)" % (val_txt, f_raw) if (hv and f_raw) else ("=%s" % f_raw if f_raw else ("%s (=formula)" % val_txt if hv else "=formula"))
                    yield _rec("text", disp, loc, hidden=s_h, locked=True)
                elif _has_text(val_txt):
                    yield _rec("text", val_txt, loc, hidden=s_h, locked=ctype not in ("s", "inlineStr", "str"))

        sheet_rels = reader.read_rels(sheet_path)
        def _cm_text(el: ET.Element) -> str:
            t_el = _child(el, "text")
            rich = _xlsx_rich_text(t_el)
            return rich if rich else ((t_el.text or "") if t_el is not None else "")
        threaded: Dict[str, List[str]] = {}
        for cm_path in reader.find_rels(sheet_rels, "/threadedcomment"):
            for cm in _children(reader.read_xml(cm_path), "threadedComment"):
                ref, cm_txt = cm.attrib.get("ref", "").strip().upper(), _cm_text(cm)
                if ref and _has_text(cm_txt):
                    threaded.setdefault(ref, []).append(cm_txt)
        for cm_path in reader.find_rels(sheet_rels, "/comments"):
            cm_list = _child(reader.read_xml(cm_path), "commentList")
            for cm in (_children(cm_list, "comment") if cm_list is not None else ()):
                ref = cm.attrib.get("ref", "").strip().upper()
                if ref and ref not in threaded:
                    cm_txt = _cm_text(cm)
                    if _has_text(cm_txt):
                        yield _rec("text", cm_txt, "%s!%s 批注" % (s_label, ref), hidden=s_h)
        for ref, texts in threaded.items():
            yield _rec("text", "\n".join(texts), "%s!%s 批注" % (s_label, ref), hidden=s_h)
        alt_idx = 0
        for dr_path in reader.find_rels(sheet_rels, "/drawing"):
            for alt_txt, is_h in _walk_xlsx_drawing_alts(reader.read_xml(dr_path), s_h):
                alt_idx += 1
                yield _rec("text", alt_txt, "%s 图片 %d 替代文本" % (s_label, alt_idx), hidden=is_h)


# --- Entrypoints & CLI ---

def extract_from_stream(stream: io.BufferedIOBase, ext: str, limits: Optional[ZipLimits] = None) -> List[Dict[str, object]]:
    dispatch = {".docx": _extract_docx, ".pptx": _extract_pptx, ".xlsx": _extract_xlsx}
    fn = dispatch.get(ext.lower())
    if fn is None:
        raise ExtractionError("Unsupported extension '%s' (supported: %s)" % (ext, ", ".join(SUPPORTED_EXTENSIONS)))
    pos = stream.tell()
    hdr = stream.read(8)
    stream.seek(pos)
    if hdr.startswith(OLE2_MAGIC):
        raise ExtractionError("File appears to be encrypted or an OLE2 binary document, not readable OOXML")
    try:
        zf = zipfile.ZipFile(stream, mode="r")
    except ARCHIVE_ERRORS as exc:
        raise ExtractionError("Not a valid OOXML zip archive: %s" % exc)
    with zf:
        reader = SafeZipReader(zf, limits=limits)
        reader.read_xml_optional("[Content_Types].xml")
        return list(fn(reader, reader.read_rels("")))

def extract_file(file_path: Path, limits: Optional[ZipLimits] = None) -> List[Dict[str, object]]:
    ext = file_path.suffix.lower()
    if ext not in SUPPORTED_EXTENSIONS:
        raise ExtractionError("Unsupported file extension '%s' for %s" % (ext or "<none>", file_path))
    if not file_path.is_file():
        raise ExtractionError("Readable file not found: %s" % file_path)
    try:
        with file_path.open("rb") as fh:
            return extract_from_stream(fh, ext, limits=limits)
    except ExtractionError:
        raise
    except OSError as exc:
        raise ExtractionError("Unable to read file %s: %s" % (file_path, exc))


# --- In-memory self-test suite (zero disk writes) ---

def _zip_bytes(entries: Dict[str, Union[str, bytes]]) -> io.BytesIO:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name, content in entries.items():
            zf.writestr(name, content.encode("utf-8") if isinstance(content, str) else content)
    buf.seek(0)
    return buf
def _rels_xml(items: Sequence[Tuple[str, str, str]]) -> str:
    return '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">%s</Relationships>' % (
        "".join('<Relationship Id="%s" Type="%s" Target="%s"/>' % it for it in items)
    )
def _assert_err(fn, label: str) -> None:
    try:
        fn()
    except ExtractionError:
        return
    raise AssertionError("Expected ExtractionError for: %s" % label)

def _run_self_test() -> int:
    t_r, m_r = lambda loc, txt, **kw: _rec("text", txt, loc, **kw), lambda loc, txt: _rec("meta", txt, loc)
    rb, sr = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/", "http://purl.oclc.org/ooxml/officeDocument/relationships/"
    wm, pm = "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "http://schemas.openxmlformats.org/presentationml/2006/main"
    am, sm, mc = "http://schemas.openxmlformats.org/drawingml/2006/main", "http://schemas.openxmlformats.org/spreadsheetml/2006/main", "http://schemas.openxmlformats.org/markup-compatibility/2006"
    wp, ap = lambda s: "<w:p><w:r><w:t>%s</w:t></w:r></w:p>" % s, lambda s: "<a:p><a:r><a:t>%s</a:t></a:r></a:p>" % s
    core_xml = lambda b: '<cp:coreProperties xmlns:cp="%s" xmlns:dc="%s" xmlns:dcterms="http://purl.org/dc/terms/">%s</cp:coreProperties>' % (CP_NS, DC_NS, b)

    # 1. DOCX
    doc_xml = (
        '<w:document xmlns:w="%s" xmlns:r="%s" xmlns:mc="%s" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"><w:body>'
        '<w:p><w:r><w:t>第一段</w:t><w:tab/><w:t>含\u200b零宽</w:t><w:br/><w:t>换行</w:t></w:r><w:ins w:id="1"><w:r><w:t>修订插入</w:t></w:r></w:ins><w:del w:id="2"><w:r><w:delText>已删</w:delText></w:r></w:del></w:p>'
        '<w:p/><w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>隐藏提示</w:t></w:r></w:p><w:p><w:r><w:rPr><w:vanish w:val="false"/></w:rPr><w:t>可见段落</w:t></w:r>'
        '<w:r><w:drawing><wp:inline><wp:docPr id="1" descr="营收柱图"/><pic:pic><pic:nvPicPr><pic:cNvPr id="0" descr="营收柱图"/></pic:nvPicPr></pic:pic></wp:inline></w:drawing></w:r>'
        '<w:r><w:drawing><wp:inline><wp:docPr id="7" descr="隐藏柱图" hidden="1"/></wp:inline></w:drawing></w:r>'
        '<w:r><w:drawing><wp:inline><wp:docPr id="8" descr="隐蔽子图"/><pic:pic><pic:nvPicPr><pic:cNvPr id="8" descr="隐蔽子图" hidden="1"/></pic:nvPicPr></pic:pic></wp:inline></w:drawing></w:r>'
        '<w:r><w:pict><v:shape alt="VML示意图"/></w:pict></w:r><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wps:txbx><w:txbxContent>%s</w:txbxContent></wps:txbx></w:drawing></mc:Choice>'
        '<mc:Fallback><w:pict><w:txbxContent>%s</w:txbxContent></w:pict></mc:Fallback></mc:AlternateContent></w:r>'
        '<w:r><w:rPr><w:vanish/></w:rPr><w:drawing><wps:wsp><wps:txbx><w:txbxContent>%s</w:txbxContent></wps:txbx></wps:wsp></w:drawing></w:r>'
        '<w:r><w:drawing><wp:inline><wp:docPr id="9" hidden="1"/><wps:wsp><wps:txbx><w:txbxContent>%s</w:txbxContent></wps:txbx></wps:wsp></wp:inline></w:drawing></w:r></w:p>'
        '<w:tbl><w:tr><w:tc><w:p/></w:tc><w:tc>%s</w:tc></w:tr><w:tr><w:tc>%s%s</w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl>'
        '<w:sdt><w:sdtContent>%s</w:sdtContent></w:sdt><w:sectPr><w:headerReference r:id="rH"/><w:footerReference r:id="rF"/></w:sectPr></w:body></w:document>'
        % (wm, rb.rstrip("/"), mc, wp("文本框首段"), wp("文本框首段"), wp("隐蔽文本框"), wp("隐藏图框文本"), wp("单元格B1"), wp("A2段1"), wp("A2段2"), wp("控件段落"))
    )
    docx_res = extract_from_stream(_zip_bytes({
        "_rels/.rels": _rels_xml([("rD", sr + "officeDocument", "word/document.xml"), ("rA", sr + "extendedProperties", "props/ext.xml"), ("rC", sr + "customProperties", "props/cust.xml")]),
        "word/document.xml": doc_xml,
        "word/_rels/document.xml.rels": _rels_xml([("rH", rb + "header", "header1.xml"), ("rF", rb + "footer", "footer1.xml"), ("rFn", rb + "footnotes", "footnotes.xml"), ("rCm", rb + "comments", "comments.xml")]),
        "word/header1.xml": '<w:hdr xmlns:w="%s">%s</w:hdr>' % (wm, wp("页眉内容")), "word/footer1.xml": '<w:ftr xmlns:w="%s">%s</w:ftr>' % (wm, wp("页脚内容")),
        "word/footnotes.xml": '<w:footnotes xmlns:w="%s"><w:footnote w:type="separator" w:id="-1">%s</w:footnote><w:footnote w:id="1">%s</w:footnote></w:footnotes>' % (wm, wp("---"), wp("脚注说明")),
        "word/comments.xml": '<w:comments xmlns:w="%s"><w:comment w:id="0">%s</w:comment></w:comments>' % (wm, wp("批注意见")),
        "docProps/core.xml": core_xml("<dc:creator>python-docx</dc:creator><dc:title>测试报告</dc:title><dcterms:created>2026-01-01T00:00:00Z</dcterms:created><cp:lastPrinted>2026-01-03T00:00:00Z</cp:lastPrinted>"),
        "props/ext.xml": '<Properties xmlns="http://purl.oclc.org/ooxml/officeDocument/extendedProperties"><Application>OpenAI Export</Application><TotalTime>42</TotalTime></Properties>',
        "props/cust.xml": '<Properties xmlns="http://purl.oclc.org/ooxml/officeDocument/customProperties" xmlns:vt="http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes"><property pid="2" name="Generator"><vt:lpwstr>CustomBot</vt:lpwstr></property><property pid="3" name="Stamp"><vt:filetime>2026-01-01T00:00:00Z</vt:filetime></property><property pid="4" name="Created Date"><vt:lpwstr>2026-01-01</vt:lpwstr></property><property pid="5" name="Total Time"><vt:lpwstr>15</vt:lpwstr></property></Properties>',
    }), ".docx")
    assert docx_res == [
        m_r("元数据 docProps/core.xml dc:creator", "python-docx"), m_r("元数据 docProps/core.xml dc:title", "测试报告"), m_r("元数据 props/ext.xml Application", "OpenAI Export"), m_r("元数据 props/cust.xml Generator", "CustomBot"),
        t_r("段落 1", "第一段\t含\u200b零宽\n换行修订插入"), t_r("段落 2", "隐藏提示", hidden=True), t_r("段落 3", "可见段落"),
        t_r("图片 1 替代文本", "营收柱图"), t_r("图片 2 替代文本", "隐藏柱图", hidden=True), t_r("图片 3 替代文本", "隐蔽子图", hidden=True), t_r("图片 4 替代文本", "VML示意图"),
        t_r("文本框 1 段 1", "文本框首段"), t_r("文本框 2 段 1", "隐蔽文本框", hidden=True), t_r("文本框 3 段 1", "隐藏图框文本", hidden=True),
        t_r("表 1 R1C2 段 1", "单元格B1"), t_r("表 1 R2C1 段 1", "A2段1"), t_r("表 1 R2C1 段 2", "A2段2"), t_r("段落 4", "控件段落"),
        t_r("页眉 1 段 1", "页眉内容"), t_r("页脚 1 段 1", "页脚内容"), t_r("脚注 1", "脚注说明"), t_r("批注 1", "批注意见"),
    ], "DOCX mismatch: %r" % (docx_res,)

    # 2. PPTX
    ph = 'xmlns:p="%s" xmlns:a="%s" xmlns:mc="%s"' % (pm, am, mc)
    p188 = "http://schemas.microsoft.com/office/powerpoint/2018/8/main"
    pptx_res = extract_from_stream(_zip_bytes({
        "ppt/presentation.xml": '<p:presentation xmlns:p="%s" xmlns:r="%s"><p:sldIdLst><p:sldId id="1" r:id="r10"/><p:sldId id="2" r:id="r2"/><p:sldId id="3" r:id="r1"/><p:sldId id="4" r:id="rBad"/><p:sldId id="5"/></p:sldIdLst></p:presentation>' % (pm, rb.rstrip("/")),
        "ppt/_rels/presentation.xml.rels": _rels_xml([("r1", rb + "slide", "slides/slide1.xml"), ("r2", rb + "slide", "slides/slide2.xml"), ("r10", rb + "slide", "slides/slide10.xml")]),
        "ppt/slides/slide10.xml": '<p:sld %s><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="标题 1"/></p:nvSpPr><p:txBody>%s%s</p:txBody></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="" hidden="1"/></p:nvSpPr><p:txBody>%s</p:txBody></p:sp><p:pic><p:nvPicPr><p:cNvPr id="4" name="P1" descr="架构图"/></p:nvPicPr></p:pic></p:spTree></p:cSld></p:sld>' % (ph, ap("首页标题"), ap("副标题"), ap("隐藏无名框")),
        "ppt/slides/_rels/slide10.xml.rels": _rels_xml([("rN", rb + "notesSlide", "../notesSlides/notesSlide10.xml"), ("rC", rb + "comments", "../comments/comment10.xml"), ("rMC", "http://schemas.microsoft.com/office/2018/10/relationships/comments", "../comments/modernComment10.xml")]),
        "ppt/notesSlides/notesSlide10.xml": '<p:notes %s><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2"/><p:nvPr><p:ph type="sldNum"/></p:nvPr></p:nvSpPr><p:txBody>%s</p:txBody></p:sp><mc:AlternateContent><mc:Choice Requires="p14"><p:sp><p:nvSpPr><p:cNvPr id="3"/><p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr><p:txBody>%s</p:txBody></p:sp></mc:Choice><mc:Fallback><p:sp><p:nvSpPr><p:cNvPr id="3"/><p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr><p:txBody>%s</p:txBody></p:sp></mc:Fallback></mc:AlternateContent><p:sp><p:nvSpPr><p:cNvPr id="4" hidden="1"/></p:nvSpPr><p:txBody>%s</p:txBody></p:sp><p:grpSp><p:nvGrpSpPr><p:cNvPr id="5" hidden="1"/></p:nvGrpSpPr><p:sp><p:nvSpPr><p:cNvPr id="6"/></p:nvSpPr><p:txBody>%s</p:txBody></p:sp></p:grpSp></p:spTree></p:cSld></p:notes>' % (ph, ap("1"), ap("演讲者备注"), ap("重复备注"), ap("隐藏备注框"), ap("隐藏组备注")),
        "ppt/comments/comment10.xml": '<p:cmLst xmlns:p="%s"><p:cm idx="1"><p:text>核实首页口径</p:text></p:cm></p:cmLst>' % pm,
        "ppt/comments/modernComment10.xml": '<p188:cmLst xmlns:p188="%s" xmlns:a="%s"><p188:cm id="1"><p188:txBody>%s</p188:txBody><p188:replyLst><p188:reply id="2"><p188:txBody>%s</p188:txBody></p188:reply></p188:replyLst></p188:cm></p188:cmLst>' % (p188, am, ap("现代主批注"), ap("现代批注回复")),
        "ppt/slides/slide2.xml": '<p:sld %s><p:cSld><p:spTree><p:grpSp><p:sp><p:nvSpPr><p:cNvPr id="4" name="组合项"/></p:nvSpPr><p:txBody>%s</p:txBody></p:sp></p:grpSp><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="5" name="T1"/></p:nvGraphicFramePr><mc:AlternateContent><mc:Choice Requires="a14"><a:tbl><a:tr><a:tc><a:txBody>%s</a:txBody></a:tc><a:tc><a:txBody>%s</a:txBody></a:tc></a:tr></a:tbl></mc:Choice><mc:Fallback><a:tbl><a:tr><a:tc><a:txBody>%s</a:txBody></a:tc></a:tr></a:tbl></mc:Fallback></mc:AlternateContent></p:graphicFrame></p:spTree></p:cSld></p:sld>' % (ph, ap("组内文字"), ap("表头"), ap("数值"), ap("重复表")),
        "ppt/slides/slide1.xml": '<p:sld show="0" %s><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="6" name="隐藏页"/></p:nvSpPr><p:txBody>%s</p:txBody></p:sp></p:spTree></p:cSld></p:sld>' % (ph, ap("附录页")),
        "docProps/core.xml": core_xml("<dc:creator>PptxGenJS</dc:creator>"),
    }), ".pptx")
    assert pptx_res == [
        m_r("元数据 docProps/core.xml dc:creator", "PptxGenJS"),
        _rec("notice", "Skipped slide without valid relationship: rBad"), _rec("notice", "Skipped slide without valid relationship: <missing>"),
        t_r("幻灯片 1 · 形状 1「标题 1」· 段 1", "首页标题"), t_r("幻灯片 1 · 形状 1「标题 1」· 段 2", "副标题"),
        t_r("幻灯片 1 · 形状 2 · 段 1", "隐藏无名框", hidden=True), t_r("幻灯片 1 · 图片 1 替代文本", "架构图"),
        t_r("幻灯片 1 · 备注 · 段 1", "演讲者备注"), t_r("幻灯片 1 · 备注 · 段 2", "隐藏备注框", hidden=True), t_r("幻灯片 1 · 备注 · 段 3", "隐藏组备注", hidden=True),
        t_r("幻灯片 1 · 批注 1", "核实首页口径"), t_r("幻灯片 1 · 批注 2", "现代主批注"), t_r("幻灯片 1 · 批注 3", "现代批注回复"),
        t_r("幻灯片 2 · 形状 1「组合项」· 段 1", "组内文字"), t_r("幻灯片 2 · 表 1 R1C1 段 1", "表头"),
        t_r("幻灯片 2 · 表 1 R1C2 段 1", "数值"), t_r("幻灯片 3 · 形状 1「隐藏页」· 段 1", "附录页", hidden=True),
    ], "PPTX mismatch: %r" % (pptx_res,)

    # 3. XLSX
    dr = lambda alt: '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><xdr:twoCellAnchor><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" descr="%s"/></xdr:nvPicPr></xdr:pic></xdr:twoCellAnchor></xdr:wsDr>' % alt
    sh = lambda body: '<worksheet xmlns="%s"><sheetData>%s</sheetData></worksheet>' % (sm, body)
    xlsx_res = extract_from_stream(_zip_bytes({
        "xl/workbook.xml": '<workbook xmlns="%s" xmlns:r="%s"><sheets><sheet name="Sheet1" sheetId="1" r:id="r1"/><sheet name="Q1 \'Sales\'! Plan" sheetId="2" r:id="r2"/><sheet name="HiddenTab" sheetId="3" state="hidden" r:id="r3"/><sheet name="SecretTab" sheetId="4" state="veryHidden" r:id="r4"/></sheets></workbook>' % (sm, rb.rstrip("/")),
        "xl/_rels/workbook.xml.rels": _rels_xml([("r1", rb + "worksheet", "worksheets/sheet1.xml"), ("r2", rb + "worksheet", "/xl/worksheets/sheet2.xml"), ("r3", rb + "worksheet", "worksheets/sheet3.xml"), ("r4", rb + "worksheet", "worksheets/sheet4.xml"), ("rSS", rb + "sharedStrings", "sharedStrings.xml")]),
        "xl/sharedStrings.xml": '<sst xmlns="%s"><si><r><t>共享</t></r><r><t>文本</t></r><rPh sb="0" eb="2"><t>注音</t></rPh></si></sst>' % sm,
        "xl/worksheets/sheet1.xml": sh('<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="inlineStr"><is><t>内联文本</t></is></c><c r="C1" s="1"/></row><row r="2"><c r="A2"><v>42</v></c><c r="B2"><f>SUM(A2:A2)</f><v>42</v></c><c r="C2" t="str"><f>CONCAT("a","b")</f><v>ab</v></c><c r="D2"><f t="shared" si="0"/><v>84</v></c></row><row><c t="b"><v>1</v></c><c t="e"><v>#REF!</v></c></row><row r="²"><c t="s"><v>²</v></c><c t="inlineStr"><is><t>顺延行</t></is></c></row>'),
        "xl/worksheets/_rels/sheet1.xml.rels": _rels_xml([("rC", rb + "comments", "../comments1.xml"), ("rTC", "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment", "../threadedComments/tc1.xml"), ("rDr", rb + "drawing", "../drawings/drawing1.xml")]),
        "xl/comments1.xml": '<comments xmlns="%s"><commentList><comment ref="A1"><text><r><t>常规批注内容</t></r></text></comment><comment ref="B1"><text><t>[Threaded comment] mirror</t></text></comment></commentList></comments>' % sm,
        "xl/threadedComments/tc1.xml": '<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="B1"><text>线索批注</text></threadedComment><threadedComment ref="B1"><text>线索回复</text></threadedComment></ThreadedComments>',
        "xl/drawings/drawing1.xml": dr("趋势图"), "xl/worksheets/sheet2.xml": sh('<row r="7"><c r="B7" t="inlineStr"><is><t>含引号表名</t></is></c></row>'),
        "xl/worksheets/sheet3.xml": sh('<row r="1"><c r="A1" t="inlineStr"><is><t>隐藏表</t></is></c></row>'), "xl/worksheets/_rels/sheet3.xml.rels": _rels_xml([("rDr3", rb + "drawing", "../drawings/drawing3.xml")]),
        "xl/drawings/drawing3.xml": dr("隐藏表附图"), "xl/worksheets/sheet4.xml": sh('<row r="1"><c r="A1" t="inlineStr"><is><t>深度隐藏</t></is></c></row>'),
        "docProps/core.xml": core_xml("<dc:creator>openpyxl</dc:creator>"),
    }), ".xlsx")
    assert xlsx_res == [
        m_r("元数据 docProps/core.xml dc:creator", "openpyxl"), t_r("Sheet1!A1", "共享文本"), t_r("Sheet1!B1", "内联文本"), t_r("Sheet1!A2", "42", locked=True),
        t_r("Sheet1!B2", "42 (=SUM(A2:A2))", locked=True), t_r("Sheet1!C2", 'ab (=CONCAT("a","b"))', locked=True), t_r("Sheet1!D2", "84 (=formula)", locked=True),
        t_r("Sheet1!A3", "TRUE", locked=True), t_r("Sheet1!B3", "#REF!", locked=True), t_r("Sheet1!B4", "顺延行"),
        t_r("Sheet1!A1 批注", "常规批注内容"), t_r("Sheet1!B1 批注", "线索批注\n线索回复"),
        t_r("Sheet1 图片 1 替代文本", "趋势图"), t_r("'Q1 ''Sales''! Plan'!B7", "含引号表名"), t_r("HiddenTab!A1", "隐藏表", hidden=True),
        t_r("HiddenTab 图片 1 替代文本", "隐藏表附图", hidden=True), t_r("SecretTab!A1", "深度隐藏", hidden=True),
    ], "XLSX mismatch: %r" % (xlsx_res,)

    # 4. Security & archive error handling
    assert (DEFAULT_MAX_ZIP_ENTRIES, DEFAULT_MAX_PART_BYTES, DEFAULT_MAX_TOTAL_BYTES) == (2000, 50 * 1024 * 1024, 100 * 1024 * 1024)
    big_xml = '<w:document xmlns:w="%s"><w:body>%s</w:body></w:document>' % (wm, wp("%s"))
    corrupt = bytearray(_zip_bytes({"word/document.xml": "<w:document>" + ("X" * 2048) + "</w:document>"}).getvalue())
    with zipfile.ZipFile(io.BytesIO(corrupt), "r") as zf:
        inf = zf.getinfo("word/document.xml")
        off = inf.header_offset + 30 + len(inf.filename) + len(inf.extra)
    corrupt[off + 2] ^= 0xFF
    corrupt[off + 5] ^= 0xFF
    for label, stream, ext, lim in (
        ("unsupported ext", io.BytesIO(b"x"), ".pdf", None), ("corrupted zip", io.BytesIO(b"bad"), ".docx", None),
        ("OLE2", io.BytesIO(OLE2_MAGIC + b"\x00" * 32), ".docx", None), ("corrupted deflate", io.BytesIO(bytes(corrupt)), ".docx", None),
        ("utf8 doctype", _zip_bytes({"word/document.xml": "<!doctype x><w:document/>"}), ".docx", None),
        ("utf16 doctype", _zip_bytes({"word/document.xml": '<?xml version="1.0"?><!DOCTYPE x><w:document/>'.encode("utf-16")}), ".docx", None),
        ("ct doctype", _zip_bytes({"[Content_Types].xml": "<!DOCTYPE Types><Types/>", "word/document.xml": "<w:document/>"}), ".docx", None),
        ("unknown xml enc", _zip_bytes({"word/document.xml": b'<?xml version="1.0" encoding="unknown-enc"?><w:document/>'}), ".docx", None),
        ("multibyte xml enc", _zip_bytes({"word/document.xml": b'<?xml version="1.0" encoding="gbk"?><w:document/>'}), ".docx", None),
        ("entry cap", _zip_bytes({"e%d.txt" % i: "x" for i in range(12)}), ".docx", ZipLimits(max_entries=10)),
        ("part cap", _zip_bytes({"word/document.xml": big_xml % ("A" * 4096)}), ".docx", ZipLimits(max_part_bytes=1024, max_total_bytes=8192)),
        ("total cap", _zip_bytes({"word/document.xml": big_xml % ("B" * 600), "docProps/core.xml": core_xml("<dc:description>%s</dc:description>" % ("C" * 600))}), ".docx", ZipLimits(max_part_bytes=1000, max_total_bytes=1000)),
    ):
        _assert_err(lambda s=stream, e=ext, l=lim: extract_from_stream(s, e, l), label)
    with zipfile.ZipFile(_zip_bytes({"word/document.xml": big_xml % ("Z" * 4096)}), "r") as zf:
        rdr = SafeZipReader(zf, ZipLimits(max_part_bytes=1024, max_total_bytes=8192))
        rdr._exact["word/document.xml"].file_size = 16
        _assert_err(lambda: rdr.read_bytes("word/document.xml"), "spoofed file_size")
        rdr._exact["word/document.xml"].flag_bits |= 0x1
        _assert_err(lambda: rdr.read_bytes("word/document.xml"), "encrypted entry")
    assert sorted(["word/header10.xml", "word/header1\u06622.xml", "word/header2.xml", "word/header1\u00b22.xml"], key=_natural_key) == [
        "word/header1\u00b22.xml", "word/header1\u06622.xml", "word/header2.xml", "word/header10.xml"
    ]
    sample = t_r("段落 1", "中文测试\u200b", hidden=True)
    assert json.loads(json.dumps(sample, ensure_ascii=False)) == sample
    sys.stdout.write("self-test passed: docx, pptx, xlsx, metadata, and security checks ok\n")
    return 0


def main(argv: Sequence[str]) -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")
    if len(argv) != 2 or (argv[1].startswith("-") and argv[1] != "--self-test"):
        sys.stderr.write("Usage: python -B extract_office.py <file.docx|file.pptx|file.xlsx> | --self-test\n")
        return 2
    try:
        if argv[1] == "--self-test":
            return _run_self_test()
        for record in extract_file(Path(argv[1])):
            sys.stdout.write(json.dumps(record, ensure_ascii=False) + "\n")
    except BrokenPipeError:
        return 0
    except ExtractionError as exc:
        sys.stderr.write("Error: %s\n" % exc)
        return 2
    except Exception as exc:
        sys.stderr.write("Unexpected error: %s\n" % exc)
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
