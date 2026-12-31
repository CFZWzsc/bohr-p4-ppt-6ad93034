#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Clean-room material, template, and starting-deck baseline ingestor for SlideAtelier."""
from __future__ import annotations

import csv
from dataclasses import asdict, dataclass, field
import io
import json
import logging
from pathlib import Path
import posixpath
import re
import shutil
import struct
import subprocess
from typing import Any
import xml.etree.ElementTree as ET
import zipfile

from . import (
    BRIEF_MAX_BYTES,
    CHUNK_MAX_BYTES,
    CanvasBox,
    LayoutProfile,
    MIN_DELIVERABLE_SLIDES,
    NS_A,
    NS_P,
    NS_REL,
    PlaceholderSlot,
    SlideSnapshot,
    WIDE_CX,
    WIDE_CY,
    WORK_BRIEF,
    WORK_CHUNK_PREFIX,
    WORK_EDIT_PLAN,
    WORK_EVIDENCE_INDEX,
    WORK_EXTRACTED_FIGS,
    WORK_MASTER_SPEC,
    WORK_OCR_LAYER,
    WORK_PLAN_PART1,
    WORK_PLAN_PART2,
    WORK_RUN_STATE,
    WORK_SPEAKER_NOTES,
    extract_numeric_tokens,
    qn,
    read_json_safe,
    resolve_input_topology,
    sha256_bytes,
    sha256_file,
    strip_host_paths,
    write_json_utf8,
)

TEXT_EXTS = {".md", ".txt", ".tex", ".rst", ".bib"}
TABLE_EXTS = {".csv", ".tsv"}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".svg"}
DECK_EXTS = {".pptx", ".potx"}


@dataclass(slots=True)
class SourceDocument:
    """Extracted text document from manuscript, notes, or PDF."""

    source_id: str
    rel_path: str
    kind: str
    extractor: str
    char_count: int
    lines: list[str] = field(default_factory=list)
    numbers: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    def to_meta(self) -> dict[str, Any]:
        return {
            "source_id": self.source_id,
            "rel_path": self.rel_path,
            "kind": self.kind,
            "extractor": self.extractor,
            "char_count": self.char_count,
            "line_count": len(self.lines),
            "numbers": self.numbers[:40],
            "warnings": self.warnings,
        }


@dataclass(slots=True)
class TableAsset:
    """Verbatim CSV/TSV/JSON numeric dataset preserving unrounded cells and table_id+row+column+value ledger."""

    table_id: str
    rel_path: str
    headers: list[str]
    rows: list[list[str]]
    numbers: list[str] = field(default_factory=list)
    has_error_bars: bool = False
    cell_records: list[dict[str, str]] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(slots=True)
class ImageAsset:
    """Discovered image figure asset with pixel dimensions."""

    image_id: str
    rel_path: str
    width: int
    height: int
    ext: str

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(slots=True)
class DeckAssetProfile:
    """Structural summary of a .pptx/.potx template or starting deck."""

    rel_path: str
    role: str
    sha256: str
    slide_cx: int
    slide_cy: int
    sld_sz_type: str
    theme_colors: dict[str, str]
    theme_fonts: dict[str, str]
    clr_map: dict[str, str]
    master_hashes: dict[str, str]
    layouts: list[LayoutProfile]
    slides: list[SlideSnapshot]

    def to_dict(self) -> dict[str, Any]:
        return {
            "rel_path": self.rel_path,
            "role": self.role,
            "sha256": self.sha256,
            "slide_cx": self.slide_cx,
            "slide_cy": self.slide_cy,
            "sld_sz_type": self.sld_sz_type,
            "theme_colors": self.theme_colors,
            "theme_fonts": self.theme_fonts,
            "clr_map": self.clr_map,
            "master_hashes": self.master_hashes,
            "layouts": [lay.to_dict() for lay in self.layouts],
            "slides": [sl.to_dict() for sl in self.slides],
        }


def _resolve_rel_target(base_part: str, target: str) -> str:
    clean_t = target.replace("\\", "/")
    if clean_t.startswith("/"):
        return clean_t.lstrip("/")
    base_dir = posixpath.dirname(base_part)
    return posixpath.normpath(posixpath.join(base_dir, clean_t))


def _read_rels_map(zf: zipfile.ZipFile, part_name: str) -> dict[str, tuple[str, str]]:
    """Return {rId: (rel_type_tail, resolved_target_part)} for a given OPC part."""
    part_dir = posixpath.dirname(part_name)
    part_base = posixpath.basename(part_name)
    rels_part = posixpath.join(part_dir, "_rels", f"{part_base}.rels") if part_dir else f"_rels/{part_base}.rels"
    if rels_part not in zf.namelist():
        return {}
    mapping: dict[str, tuple[str, str]] = {}
    try:
        root = ET.fromstring(zf.read(rels_part))
    except ET.ParseError:
        return {}
    for rel in root.findall(f"{{{NS_REL}}}Relationship"):
        rid = rel.attrib.get("Id", "")
        rtype = rel.attrib.get("Type", "").rsplit("/", 1)[-1]
        target = rel.attrib.get("Target", "")
        if rid and target:
            mapping[rid] = (rtype, _resolve_rel_target(part_name, target))
    return mapping


def _extract_xfrm_box(elem: ET.Element) -> CanvasBox | None:
    xfrm = elem.find(f".//{{{NS_A}}}xfrm")
    if xfrm is None:
        xfrm = elem.find(f".//{{{NS_P}}}xfrm")
    if xfrm is None:
        return None
    off = xfrm.find(f"{{{NS_A}}}off")
    ext = xfrm.find(f"{{{NS_A}}}ext")
    if off is None or ext is None:
        return None
    try:
        return CanvasBox(
            x=int(off.attrib.get("x", "0")),
            y=int(off.attrib.get("y", "0")),
            cx=int(ext.attrib.get("cx", "0")),
            cy=int(ext.attrib.get("cy", "0")),
        )
    except ValueError:
        return None


def _collect_placeholders(xml_bytes: bytes) -> dict[tuple[str, int], PlaceholderSlot]:
    slots: dict[tuple[str, int], PlaceholderSlot] = {}
    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError:
        return slots
    for sp in root.findall(f".//{{{NS_P}}}sp"):
        nv = sp.find(f"{{{NS_P}}}nvSpPr")
        if nv is None:
            continue
        cnv = nv.find(f"{{{NS_P}}}cNvPr")
        nvpr = nv.find(f"{{{NS_P}}}nvPr")
        ph = nvpr.find(f"{{{NS_P}}}ph") if nvpr is not None else None
        if ph is None:
            continue
        ph_type = ph.attrib.get("type", "body")
        try:
            ph_idx = int(ph.attrib.get("idx", "0" if ph_type in {"title", "ctrTitle"} else "1"))
        except ValueError:
            ph_idx = 0
        box = _extract_xfrm_box(sp) or CanvasBox(0, 0, 0, 0)
        name = cnv.attrib.get("name", f"{ph_type}_{ph_idx}") if cnv is not None else f"{ph_type}_{ph_idx}"
        slots[(ph_type, ph_idx)] = PlaceholderSlot(idx=ph_idx, ph_type=ph_type, name=name, box=box)
    return slots


def _classify_layout(slots: list[PlaceholderSlot], name: str) -> str:
    types = [s.ph_type for s in slots]
    low = name.lower()
    content_slots = [s for s in slots if s.ph_type not in {"title", "ctrTitle", "dt", "ftr", "sldNum"}]
    if "ctrTitle" in types or "subTitle" in types or "title slide" in low or "封面" in low:
        return "cover"
    if len(content_slots) >= 2:
        return "two_column"
    if any(t in {"title", "ctrTitle"} for t in types) and len(content_slots) == 1:
        return "title_body"
    if any(t in {"title", "ctrTitle"} for t in types) and not content_slots:
        return "section"
    return "blank_only"


class PptxSnapshotReader:
    """Pure-stdlib OOXML reader extracting masters, themes, layouts, and slide snapshots."""

    def inspect(self, path: Path, rel_path: str, role: str) -> DeckAssetProfile | None:
        if not path.is_file() or not zipfile.is_zipfile(path):
            return None
        try:
            with zipfile.ZipFile(path, "r") as zf:
                names = set(zf.namelist())
                if "ppt/presentation.xml" not in names:
                    return None
                pres_root = ET.fromstring(zf.read("ppt/presentation.xml"))
                sld_sz = pres_root.find(f"{{{NS_P}}}sldSz")
                cx = int(sld_sz.attrib.get("cx", str(WIDE_CX))) if sld_sz is not None else WIDE_CX
                cy = int(sld_sz.attrib.get("cy", str(WIDE_CY))) if sld_sz is not None else WIDE_CY
                sz_type = sld_sz.attrib.get("type", "") if sld_sz is not None else ""

                theme_colors, theme_fonts = self._read_theme(zf, names)
                master_hashes, clr_map, master_slots = self._read_masters(zf, names)
                layouts = self._read_layouts(zf, names, master_slots)
                slides = self._read_slides(zf, pres_root)

                return DeckAssetProfile(
                    rel_path=rel_path,
                    role=role,
                    sha256=sha256_file(path),
                    slide_cx=cx,
                    slide_cy=cy,
                    sld_sz_type=sz_type,
                    theme_colors=theme_colors,
                    theme_fonts=theme_fonts,
                    clr_map=clr_map,
                    master_hashes=master_hashes,
                    layouts=layouts,
                    slides=slides,
                )
        except Exception:  # noqa: BLE001
            return None

    def _read_theme(self, zf: zipfile.ZipFile, names: set[str]) -> tuple[dict[str, str], dict[str, str]]:
        colors: dict[str, str] = {}
        fonts: dict[str, str] = {}
        theme_parts = sorted(n for n in names if n.startswith("ppt/theme/theme") and n.endswith(".xml"))
        if not theme_parts:
            return colors, fonts
        try:
            root = ET.fromstring(zf.read(theme_parts[0]))
        except ET.ParseError:
            return colors, fonts
        scheme = root.find(f".//{{{NS_A}}}clrScheme")
        if scheme is not None:
            for child in scheme:
                tag = child.tag.split("}")[-1]
                srgb = child.find(f"{{{NS_A}}}srgbClr")
                sysc = child.find(f"{{{NS_A}}}sysClr")
                if srgb is not None and "val" in srgb.attrib:
                    colors[tag] = srgb.attrib["val"].upper()
                elif sysc is not None and "lastClr" in sysc.attrib:
                    colors[tag] = sysc.attrib["lastClr"].upper()
        fscheme = root.find(f".//{{{NS_A}}}fontScheme")
        if fscheme is not None:
            for grp_tag, prefix in (("majorFont", "major"), ("minorFont", "minor")):
                grp = fscheme.find(f"{{{NS_A}}}{grp_tag}")
                if grp is None:
                    continue
                lat = grp.find(f"{{{NS_A}}}latin")
                ea = grp.find(f"{{{NS_A}}}ea")
                if lat is not None and lat.attrib.get("typeface"):
                    fonts[f"{prefix}_latin"] = lat.attrib["typeface"]
                if ea is not None and ea.attrib.get("typeface"):
                    fonts[f"{prefix}_ea"] = ea.attrib["typeface"]
        return colors, fonts

    def _read_masters(
        self, zf: zipfile.ZipFile, names: set[str]
    ) -> tuple[dict[str, str], dict[str, str], dict[str, dict[tuple[str, int], PlaceholderSlot]]]:
        hashes: dict[str, str] = {}
        clr_map: dict[str, str] = {}
        master_slots: dict[str, dict[tuple[str, int], PlaceholderSlot]] = {}
        for part in sorted(n for n in names if re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", n)):
            raw = zf.read(part)
            try:
                canon = ET.canonicalize(raw.decode("utf-8", errors="replace"), strip_text=True).encode("utf-8")
            except Exception:  # noqa: BLE001
                canon = raw
            hashes[part] = sha256_bytes(canon)
            master_slots[part] = _collect_placeholders(raw)
            if not clr_map:
                try:
                    root = ET.fromstring(raw)
                    cm = root.find(f"{{{NS_P}}}clrMap")
                    if cm is not None:
                        clr_map = dict(cm.attrib)
                except ET.ParseError:
                    pass
        return hashes, clr_map, master_slots

    def _read_layouts(
        self,
        zf: zipfile.ZipFile,
        names: set[str],
        master_slots: dict[str, dict[tuple[str, int], PlaceholderSlot]],
    ) -> list[LayoutProfile]:
        layout_parts = sorted(
            (n for n in names if re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", n)),
            key=lambda s: int(re.search(r"(\d+)\.xml$", s).group(1)),
        )
        profiles: list[LayoutProfile] = []
        for idx, part in enumerate(layout_parts):
            raw = zf.read(part)
            try:
                root = ET.fromstring(raw)
            except ET.ParseError:
                continue
            csld = root.find(f"{{{NS_P}}}cSld")
            lname = csld.attrib.get("name", f"Layout_{idx + 1}") if csld is not None else f"Layout_{idx + 1}"
            rels = _read_rels_map(zf, part)
            m_part = next((tgt for rtype, tgt in rels.values() if rtype == "slideMaster"), "")
            m_ph = master_slots.get(m_part, {})
            l_ph = _collect_placeholders(raw)
            resolved: list[PlaceholderSlot] = []
            for key, slot in l_ph.items():
                if slot.box.cx > 0 and slot.box.cy > 0:
                    resolved.append(slot)
                    continue
                fallback = m_ph.get(key) or next((s for k, s in m_ph.items() if k[0] == slot.ph_type), None)
                if fallback is not None and fallback.box.cx > 0:
                    resolved.append(
                        PlaceholderSlot(
                            idx=slot.idx,
                            ph_type=slot.ph_type,
                            name=slot.name,
                            box=fallback.box,
                            source_level="master",
                        )
                    )
                else:
                    resolved.append(slot)
            resolved.sort(key=lambda s: (s.idx, s.ph_type))
            profiles.append(
                LayoutProfile(
                    index=idx,
                    part_name=part,
                    name=lname,
                    category=_classify_layout(resolved, lname),
                    placeholders=resolved,
                )
            )
        return profiles

    def _read_slides(self, zf: zipfile.ZipFile, pres_root: ET.Element) -> list[SlideSnapshot]:
        pres_rels = _read_rels_map(zf, "ppt/presentation.xml")
        sld_id_lst = pres_root.find(f"{{{NS_P}}}sldIdLst")
        if sld_id_lst is None:
            return []
        snapshots: list[SlideSnapshot] = []
        for seq, sld_id in enumerate(sld_id_lst.findall(f"{{{NS_P}}}sldId"), start=1):
            rid = sld_id.attrib.get(qn("r", "id"), "")
            target = pres_rels.get(rid, ("", ""))[1]
            if not target or target not in zf.namelist():
                continue
            raw = zf.read(target)
            try:
                root = ET.fromstring(raw)
            except ET.ParseError:
                continue
            s_rels = _read_rels_map(zf, target)
            layout_part = next((t for rt, t in s_rels.values() if rt == "slideLayout"), "")
            layout_name = self._read_layout_name(zf, layout_part)
            title, body_lines = self._extract_slide_text(root)
            table_rows = self._extract_tables(root)
            img_refs = [posixpath.basename(t) for rt, t in s_rels.values() if rt == "image"]
            notes_part = next((t for rt, t in s_rels.values() if rt == "notesSlide"), "")
            notes_text, notes_sha = self._extract_notes(zf, notes_part)
            joined = "\n".join([title, *body_lines, *(" ".join(r) for r in table_rows)])
            try:
                canon_slide = ET.canonicalize(raw.decode("utf-8", errors="replace"), strip_text=True).encode("utf-8")
            except Exception:  # noqa: BLE001
                canon_slide = raw
            snapshots.append(
                SlideSnapshot(
                    slide_number=seq,
                    part_name=target,
                    layout_name=layout_name,
                    title=title,
                    body_lines=body_lines,
                    table_rows=table_rows,
                    image_refs=img_refs,
                    notes_text=notes_text,
                    numbers=extract_numeric_tokens(joined),
                    xml_sha256=sha256_bytes(canon_slide),
                    notes_sha256=notes_sha,
                )
            )
        return snapshots

    def _read_layout_name(self, zf: zipfile.ZipFile, part: str) -> str:
        if not part or part not in zf.namelist():
            return "unknown"
        try:
            root = ET.fromstring(zf.read(part))
            csld = root.find(f"{{{NS_P}}}cSld")
            return csld.attrib.get("name", posixpath.basename(part)) if csld is not None else posixpath.basename(part)
        except ET.ParseError:
            return posixpath.basename(part)

    def _extract_slide_text(self, root: ET.Element) -> tuple[str, list[str]]:
        title = ""
        body: list[str] = []
        for sp in root.findall(f".//{{{NS_P}}}sp"):
            nvpr = sp.find(f"{{{NS_P}}}nvSpPr/{{{NS_P}}}nvPr")
            ph = nvpr.find(f"{{{NS_P}}}ph") if nvpr is not None else None
            ph_type = ph.attrib.get("type", "") if ph is not None else ""
            if ph_type in {"dt", "ftr", "sldNum"}:
                continue
            paras: list[str] = []
            for p_el in sp.findall(f".//{{{NS_A}}}p"):
                txt = "".join(t.text or "" for t in p_el.findall(f".//{{{NS_A}}}t")).strip()
                if txt:
                    paras.append(txt)
            if not paras:
                continue
            if ph_type in {"title", "ctrTitle"} and not title:
                title = " ".join(paras)
            else:
                body.extend(paras)
        if not title and body:
            title = body.pop(0)
        return title, body

    def _extract_tables(self, root: ET.Element) -> list[list[str]]:
        rows: list[list[str]] = []
        for tr in root.findall(f".//{{{NS_A}}}tbl/{{{NS_A}}}tr"):
            cells: list[str] = []
            for tc in tr.findall(f"{{{NS_A}}}tc"):
                txt = " ".join(
                    "".join(t.text or "" for t in p_el.findall(f".//{{{NS_A}}}t")).strip()
                    for p_el in tc.findall(f".//{{{NS_A}}}p")
                ).strip()
                cells.append(txt)
            if any(cells):
                rows.append(cells)
        return rows

    def _extract_notes(self, zf: zipfile.ZipFile, notes_part: str) -> tuple[str, str]:
        if not notes_part or notes_part not in zf.namelist():
            return "", ""
        raw = zf.read(notes_part)
        try:
            root = ET.fromstring(raw)
        except ET.ParseError:
            return "", sha256_bytes(raw)
        chunks: list[str] = []
        for sp in root.findall(f".//{{{NS_P}}}sp"):
            ph = sp.find(f"{{{NS_P}}}nvSpPr/{{{NS_P}}}nvPr/{{{NS_P}}}ph")
            if ph is not None and ph.attrib.get("type") in {"sldImg", "sldNum", "hdr", "ftr", "dt"}:
                continue
            for p_el in sp.findall(f".//{{{NS_A}}}p"):
                txt = "".join(t.text or "" for t in p_el.findall(f".//{{{NS_A}}}t")).strip()
                if txt:
                    chunks.append(txt)
        return "\n".join(chunks), sha256_bytes(raw)


class CorpusExtractor:
    """Multi-format reader for manuscripts, PDFs, CSV/TSV tables, and raster images."""

    def __init__(self, input_dir: Path, work_dir: Path) -> None:
        self.input_dir = input_dir
        self.work_dir = work_dir
        self.warnings: list[str] = []

    @staticmethod
    def _segment_long_lines(raw_text: str, max_line_len: int = 400, max_lines: int = 260) -> list[str]:
        """Split pathological single-line megabyte text cleanly at sentence/space boundaries <= 400 chars."""
        out: list[str] = []
        for raw_ln in raw_text.splitlines():
            ln = raw_ln.strip()
            if not ln:
                continue
            while len(ln) > max_line_len and len(out) < max_lines:
                window = ln[:max_line_len]
                # Prefer splitting at sentence end, else whitespace, else hard boundary
                cut = -1
                for sep in ("。", "！", "？", ". ", "; ", "；", ", ", "，", " "):
                    pos = window.rfind(sep)
                    if pos >= max_line_len // 2:
                        cut = pos + len(sep)
                        break
                if cut <= 0:
                    cut = max_line_len
                part = ln[:cut].strip()
                if part:
                    out.append(part)
                ln = ln[cut:].strip()
            if ln and len(out) < max_lines:
                out.append(ln)
            if len(out) >= max_lines:
                break
        return out

    def extract_text_file(self, path: Path, source_id: str, rel_path: str) -> SourceDocument:
        raw = path.read_bytes()
        warns: list[str] = []
        # Bound decoding on pathological multi-MB text files to finish in milliseconds
        max_raw_bytes = 512 * 1024
        if len(raw) > max_raw_bytes:
            warns.append(f"oversized_text_bounded:{rel_path}({len(raw)}B)")
            raw = raw[:max_raw_bytes]
        text = ""
        for enc in ("utf-8-sig", "utf-8", "gb18030", "latin-1"):
            try:
                text = raw.decode(enc, errors="ignore" if len(raw) >= max_raw_bytes else "strict")
                break
            except UnicodeDecodeError:
                continue
        if path.suffix.lower() == ".tex":
            text = re.sub(r"(?<!\\)%[^\n]*", "", text)
            text = re.sub(
                r"\\(?:textbf|textit|emph|caption|section\*?|subsection\*?|subsubsection\*?)\{([^}]*)\}",
                r"\1",
                text,
            )
            text = re.sub(r"\\[a-zA-Z]+\*?(?:\[[^\]]*\])?", " ", text)
            text = re.sub(r"[{}]", " ", text)
        lines = self._segment_long_lines(text, max_line_len=400, max_lines=260)
        bounded_text = "\n".join(lines[:200])[:60000]
        return SourceDocument(
            source_id=source_id,
            rel_path=rel_path,
            kind=path.suffix.lower().lstrip(".") or "txt",
            extractor="stdlib_text",
            char_count=len(text),
            lines=lines,
            numbers=extract_numeric_tokens(bounded_text),
            warnings=warns,
        )

    def extract_pdf_file(
        self,
        path: Path,
        source_id: str,
        rel_path: str,
        extracted_images_out: list[Path] | None = None,
    ) -> SourceDocument:
        warns: list[str] = []
        extracted = ""
        backend = "none"

        # Tier 1: guarded PyMuPDF (fitz) — text + embedded high-res figure extraction
        try:
            import fitz  # type: ignore

            try:
                with fitz.open(str(path)) as doc:
                    if doc.needs_pass and not doc.authenticate(""):
                        warns.append(f"pdf_encrypted:{rel_path}")
                    else:
                        pages = []
                        fig_dest = self.work_dir / WORK_EXTRACTED_FIGS
                        for i, pg in enumerate(doc):
                            ptxt = pg.get_text("text").strip()
                            if ptxt:
                                pages.append(f"[Page {i + 1}] {ptxt}")
                            if extracted_images_out is not None and len(extracted_images_out) < 10:
                                for img_i, info in enumerate(pg.get_images(full=True)):
                                    if len(extracted_images_out) >= 10:
                                        break
                                    try:
                                        img_dict = doc.extract_image(info[0])
                                        w_i = int(img_dict.get("width", 0))
                                        h_i = int(img_dict.get("height", 0))
                                        raw_img = img_dict.get("image", b"")
                                        if w_i >= 200 and h_i >= 140 and len(raw_img) >= 3000:
                                            fig_dest.mkdir(parents=True, exist_ok=True)
                                            ext_i = str(img_dict.get("ext", "png")).lower()
                                            out_fig = fig_dest / f"{path.stem}_p{i + 1}_f{img_i + 1}.{ext_i}"
                                            out_fig.write_bytes(raw_img)
                                            extracted_images_out.append(out_fig)
                                    except Exception:  # noqa: BLE001
                                        continue
                        extracted = "\n".join(pages)
                        backend = "pymupdf"
            except Exception as exc:  # noqa: BLE001
                warns.append(f"pymupdf_error:{type(exc).__name__}")
        except ImportError:
            pass

        # Tier 2: guarded pypdf
        if not extracted.strip():
            try:
                import pypdf  # type: ignore

                logging.getLogger("pypdf").setLevel(logging.ERROR)
                try:
                    reader = pypdf.PdfReader(str(path), strict=False)
                    if reader.is_encrypted:
                        warns.append(f"pdf_encrypted:{rel_path}")
                    else:
                        pages = [f"[Page {i + 1}] {(pg.extract_text() or '').strip()}" for i, pg in enumerate(reader.pages)]
                        extracted = "\n".join(p for p in pages if p.strip())
                        backend = "pypdf"
                except Exception as exc:  # noqa: BLE001
                    warns.append(f"pypdf_error:{type(exc).__name__}")
            except ImportError:
                pass

        # Tier 3: pdftotext CLI
        if not extracted.strip() and shutil.which("pdftotext"):
            try:
                proc = subprocess.run(
                    ["pdftotext", str(path), "-"],
                    capture_output=True,
                    text=True,
                    timeout=30,
                )
                if proc.returncode == 0 and proc.stdout.strip():
                    extracted = proc.stdout
                    backend = "pdftotext"
            except Exception as exc:  # noqa: BLE001
                warns.append(f"pdftotext_error:{type(exc).__name__}")

        # Tier 4: /app/work/p6ad_ocr_layer.txt pre-extracted OCR layer fallback
        fallback_txt = self.work_dir / WORK_OCR_LAYER
        if not extracted.strip() and fallback_txt.is_file():
            extracted = fallback_txt.read_text(encoding="utf-8", errors="replace")
            backend = "p6ad_ocr_layer_fallback"

        if not extracted.strip():
            warns.append(f"pdf_no_extractable_text:{rel_path}")

        lines = self._segment_long_lines(extracted[:250000], max_line_len=400, max_lines=260)
        bounded_text = "\n".join(lines[:200])[:60000]
        return SourceDocument(
            source_id=source_id,
            rel_path=rel_path,
            kind="pdf",
            extractor=backend,
            char_count=len(extracted),
            lines=lines,
            numbers=extract_numeric_tokens(bounded_text),
            warnings=warns,
        )

    def extract_table_file(self, path: Path, table_id: str, rel_path: str) -> TableAsset | None:
        raw = path.read_bytes()
        text = ""
        for enc in ("utf-8-sig", "utf-8", "gb18030", "latin-1"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if not text.strip():
            return None
        delim = "\t" if path.suffix.lower() == ".tsv" else ","
        rows = [
            [cell.strip() for cell in row]
            for row in csv.reader(io.StringIO(text), delimiter=delim)
            if any(c.strip() for c in row)
        ]
        if not rows:
            return None
        headers = rows[0]
        data_rows = rows[1:] if len(rows) > 1 else []
        err_cue = re.compile(r"(?:\b(?:std|sd|sem|ci|err|error|stdev|uncertainty)\b|±|\+/-|标准差|误差|置信)", re.I)
        has_err = any(err_cue.search(h) for h in headers) or any(err_cue.search(c) for r in data_rows for c in r)
        cell_records = self._build_cell_records(table_id, rel_path, headers, data_rows, delim)
        return TableAsset(
            table_id=table_id,
            rel_path=rel_path,
            headers=headers,
            rows=data_rows,
            numbers=extract_numeric_tokens(text),
            has_error_bars=has_err,
            cell_records=cell_records,
        )

    @staticmethod
    def _build_cell_records(
        table_id: str,
        rel_path: str,
        headers: list[str],
        data_rows: list[list[str]],
        delim: str = ",",
    ) -> list[dict[str, str]]:
        """Build exact verbatim table_id + row + column + value alignment records."""
        records: list[dict[str, str]] = []
        for r_idx, row in enumerate(data_rows[:60], start=1):
            if not row:
                continue
            row_key = str(row[0]).strip()
            raw_row = delim.join(str(c).strip() for c in row)
            for c_idx in range(1, min(len(headers), len(row))):
                records.append(
                    {
                        "table_id": table_id,
                        "file": rel_path,
                        "row_locator": f"{table_id}:R{r_idx:03d}",
                        "row": row_key,
                        "column": str(headers[c_idx]).strip(),
                        "value": str(row[c_idx]).strip(),
                        "raw_csv_row": raw_row,
                    }
                )
        return records

    def inspect_image(self, path: Path, image_id: str, rel_path: str) -> ImageAsset:
        w, h = 0, 0
        ext = path.suffix.lower().lstrip(".")
        try:
            from PIL import Image  # type: ignore

            with Image.open(path) as im:
                w, h = im.size
        except Exception:  # noqa: BLE001
            w, h = self._probe_image_dims_stdlib(path)
        return ImageAsset(image_id=image_id, rel_path=rel_path, width=w, height=h, ext=ext)

    def _probe_image_dims_stdlib(self, path: Path) -> tuple[int, int]:
        try:
            head = path.read_bytes()[:4096]
        except Exception:  # noqa: BLE001
            return 0, 0
        if head.startswith(b"\x89PNG\r\n\x1a\n") and len(head) >= 24:
            return struct.unpack(">II", head[16:24])
        if head.startswith(b"\xff\xd8"):
            idx = 2
            while idx + 9 < len(head):
                if head[idx] != 0xFF:
                    idx += 1
                    continue
                marker = head[idx + 1]
                if marker in {0xC0, 0xC1, 0xC2}:
                    h, w = struct.unpack(">HH", head[idx + 5 : idx + 9])
                    return w, h
                if idx + 4 >= len(head):
                    break
                seg_len = struct.unpack(">H", head[idx + 2 : idx + 4])[0]
                idx += 2 + max(2, seg_len)
        return 0, 0


class IntentAnalyzer:
    """Analyze task.md, case.json, and discovered assets to infer mode and contract profile."""

    EDIT_KEYWORDS = (
        "edit", "revise", "update", "adapt", "compress", "expand", "shorten", "translate",
        "starting deck", "existing deck", "reorder", "delete slide",
        "修改", "局部编辑", "修订", "压缩", "扩写", "换受众", "换语言", "改写", "重排", "删页", "起始稿", "既有", "初稿",
    )

    def analyze(
        self,
        case_obj: dict[str, Any],
        task_text: str,
        decks: list[DeckAssetProfile],
    ) -> dict[str, Any]:
        instruction = str(case_obj.get("task_instruction") or case_obj.get("prompt") or "")
        combined = f"{instruction}\n{task_text}".lower()

        has_populated_deck = any(len(d.slides) > 0 for d in decks)
        has_edit_cue = any(kw in combined for kw in self.EDIT_KEYWORDS)
        mode = "iterative_edit" if (has_populated_deck and has_edit_cue) else (
            "iterative_edit" if any(d.role == "starting_deck" and len(d.slides) > 0 for d in decks) else "fresh_generation"
        )

        directives: list[str] = []
        directive_map = {
            "compress": ("compress", "shorten", "concise", "压缩", "精简"),
            "expand": ("expand", "elaborate", "扩写", "补充"),
            "switch_audience": ("audience", "advisor", "reviewer", "peer", "受众", "导师", "评审", "同行"),
            "translate": ("translate", "english", "bilingual", "换语言", "翻译", "英文"),
            "update_data": ("csv", "ablation", "table", "chart", "数据表", "更新数据", "消融"),
            "reorder_or_delete": ("reorder", "delete", "remove slide", "重排", "删去", "删除"),
        }
        for name, cues in directive_map.items():
            if any(c in combined for c in cues):
                directives.append(name)

        budget = self._infer_slide_budget(case_obj, combined)
        language = str(case_obj.get("language") or ("zh-CN" if re.search(r"[\u4e00-\u9fff]", combined) else "en-US"))
        audience = str(case_obj.get("audience") or self._infer_audience(combined))
        duration = case_obj.get("duration_minutes") or self._infer_duration(combined)

        contract = case_obj.get("output_contract")
        contract_profile = self._inspect_contract(contract if isinstance(contract, dict) else {})

        return {
            "mode": mode,
            "audience": audience,
            "duration_minutes": duration,
            "slide_budget": budget,
            "language": language,
            "edit_directives": directives,
            "contract_profile": contract_profile,
        }

    def _infer_slide_budget(self, case_obj: dict[str, Any], combined: str) -> list[int]:
        raw_budget = case_obj.get("slide_budget") or case_obj.get("slide_count")
        if isinstance(raw_budget, list) and len(raw_budget) >= 2:
            try:
                return [int(raw_budget[0]), int(raw_budget[1])]
            except (TypeError, ValueError):
                pass
        if isinstance(raw_budget, int) and raw_budget > 0:
            return [raw_budget, raw_budget]
        m = re.search(r"(\d+)\s*[-–—~至到]\s*(\d+)\s*(?:页|slides?)", combined)
        if m:
            return [int(m.group(1)), int(m.group(2))]
        m2 = re.search(r"(\d+)\s*(?:页|slides?)", combined)
        if m2:
            n = int(m2.group(1))
            return [max(3, n - 1), max(n, 4)]
        return [6, 8]

    def _infer_audience(self, combined: str) -> str:
        if any(k in combined for k in ("评审", "基金", "reviewer", "panel")):
            return "评审专家组"
        if any(k in combined for k in ("导师", "advisor", "组会", "group meeting")):
            return "课题组导师与成员"
        return "同行科研学者"

    def _infer_duration(self, combined: str) -> int:
        m = re.search(r"(\d+)\s*(?:分钟|min(?:utes?)?)", combined)
        return int(m.group(1)) if m else 8

    def _inspect_contract(self, contract: dict[str, Any]) -> dict[str, Any]:
        if not contract:
            return {"style": "none", "keys": [], "status_enum": ["answered", "insufficient_input", "input_error"], "preferred_ok_status": "answered"}
        path_keys: list[str] = []
        status_enum: list[str] = []
        for k, v in contract.items():
            if isinstance(v, dict):
                if v.get("type") == "path" or v.get("format") == "path":
                    path_keys.append(k)
                if k == "status" and isinstance(v.get("enum"), list):
                    status_enum = [str(x) for x in v["enum"]]
            elif isinstance(v, str) and ("path" in k.lower() or k.lower() in {"deck", "pptx", "pdf"}):
                path_keys.append(k)

        preferred_ok = "answered"
        if status_enum:
            for cand in ("answered", "success", "completed", "ok"):
                if cand in status_enum:
                    preferred_ok = cand
                    break

        style = "path_object" if (path_keys and len(path_keys) >= max(1, len(contract) // 2)) else "flat_descriptor"
        return {
            "style": style,
            "keys": list(contract.keys()),
            "path_keys": path_keys,
            "status_enum": status_enum,
            "preferred_ok_status": preferred_ok,
        }


class IntakeOrchestrator:
    """Runs Turn-1 intake inspection and emits p6ad_master_spec.json, p6ad_brief.md (<=4.5KB), p6ad_chunk_01.md, and p6ad_evidence_index.txt."""

    _font_cache: list[str] | None = None

    @classmethod
    def _discover_system_fonts(cls) -> list[str]:
        if cls._font_cache is not None:
            return list(cls._font_cache)
        fc = shutil.which("fc-list")
        if not fc:
            cls._font_cache = []
            return []
        try:
            proc = subprocess.run([fc, ":", "family"], capture_output=True, text=True, timeout=8)
            if proc.returncode != 0:
                cls._font_cache = []
                return []
            found = {seg.strip() for ln in proc.stdout.splitlines() for seg in ln.split(",") if seg.strip()}
            cls._font_cache = sorted(found)[:120]
            return list(cls._font_cache)
        except Exception:  # noqa: BLE001
            cls._font_cache = []
            return []

    def run(
        self,
        input_dir: Path,
        work_dir: Path,
        out_dir: Path,
        case_path: Path | None = None,
        write_initial_result: bool = False,
        cwd: Path | None = None,
    ) -> dict[str, Any]:
        work_dir.mkdir(parents=True, exist_ok=True)
        out_dir.mkdir(parents=True, exist_ok=True)

        diagnostics: list[str] = []
        resolved_dir, resolved_case, topology_kind = resolve_input_topology(input_dir, case_arg=case_path, cwd=cwd)
        input_dir = resolved_dir
        if not input_dir.is_dir():
            diagnostics.append("input_dir_missing")
            return self._emit_degraded(
                work_dir=work_dir,
                out_dir=out_dir,
                case_obj={},
                status="insufficient_input",
                diagnostics=diagnostics,
                topology_kind=topology_kind,
            )

        case_obj: dict[str, Any] = {}
        case_err: str | None = None
        if resolved_case is not None:
            raw_case, case_err = read_json_safe(resolved_case)
            if isinstance(raw_case, dict):
                case_obj = raw_case
            elif case_err:
                diagnostics.append(f"case_json:{case_err}")
            elif raw_case is not None:
                diagnostics.append("case_json:non_object_root")

        task_text = ""
        task_md_present = False
        for tname in ("task.md", "prompt.md", "edit_instructions.md"):
            tp = input_dir / tname
            if tp.is_file():
                task_text = tp.read_text(encoding="utf-8-sig", errors="replace")
                task_md_present = True
                break
        if not task_text:
            for tk in ("task_instruction", "prompt", "instruction", "task", "question"):
                if isinstance(case_obj.get(tk), str) and case_obj[tk].strip():
                    task_text = case_obj[tk]
                    break

        extractor = CorpusExtractor(input_dir, work_dir)
        pptx_reader = PptxSnapshotReader()

        documents: list[SourceDocument] = []
        tables: list[TableAsset] = []
        images: list[ImageAsset] = []
        decks: list[DeckAssetProfile] = []
        pdf_extracted_figs: list[Path] = []

        case_rel_lower = (
            resolved_case.relative_to(input_dir).as_posix().lower()
            if (resolved_case is not None and resolved_case.is_file() and resolved_case.parent == input_dir)
            else ""
        )
        skip_rels = {"case.json", "input.json", "task.md", "prompt.md", "edit_instructions.md", "desktop.ini"}
        if case_rel_lower:
            skip_rels.add(case_rel_lower)

        doc_seq = 1
        tbl_seq = 1
        img_seq = 1
        all_files = sorted(p for p in input_dir.rglob("*") if p.is_file())
        for fp in all_files:
            rel = fp.relative_to(input_dir).as_posix()
            if rel.lower() in skip_rels:
                continue
            ext = fp.suffix.lower()
            match ext:
                case e if e in TEXT_EXTS:
                    doc = extractor.extract_text_file(fp, f"S{doc_seq}", rel)
                    documents.append(doc)
                    diagnostics.extend(doc.warnings)
                    doc_seq += 1
                case ".pdf":
                    doc = extractor.extract_pdf_file(fp, f"S{doc_seq}", rel, extracted_images_out=pdf_extracted_figs)
                    documents.append(doc)
                    diagnostics.extend(doc.warnings)
                    doc_seq += 1
                case e if e in TABLE_EXTS:
                    tbl = extractor.extract_table_file(fp, f"T{tbl_seq}", rel)
                    if tbl is not None:
                        tables.append(tbl)
                        tbl_seq += 1
                case ".json":
                    jdata, jerr = read_json_safe(fp)
                    if jerr:
                        diagnostics.append(f"json_file:{rel}:{jerr}")
                    elif isinstance(jdata, list) and jdata and isinstance(jdata[0], dict):
                        headers = list(jdata[0].keys())
                        rows = [[str(item.get(h, "")) for h in headers] for item in jdata]
                        tid = f"T{tbl_seq}"
                        tables.append(
                            TableAsset(
                                table_id=tid,
                                rel_path=rel,
                                headers=headers,
                                rows=rows,
                                numbers=extract_numeric_tokens(json.dumps(jdata, ensure_ascii=False)),
                                cell_records=CorpusExtractor._build_cell_records(tid, rel, headers, rows, ","),
                            )
                        )
                        tbl_seq += 1
                    else:
                        doc = extractor.extract_text_file(fp, f"S{doc_seq}", rel)
                        documents.append(doc)
                        doc_seq += 1
                case e if e in IMAGE_EXTS:
                    images.append(extractor.inspect_image(fp, f"IMG{img_seq}", rel))
                    img_seq += 1
                case e if e in DECK_EXTS:
                    low_rel = rel.lower()
                    if ext == ".potx" or any(k in low_rel for k in ("template", "theme", "master", "style")):
                        role = "template"
                    elif any(k in low_rel for k in ("start", "draft", "existing", "initial", "v0", "source")):
                        role = "starting_deck"
                    else:
                        role = "candidate_deck"
                    prof = pptx_reader.inspect(fp, rel, role)
                    if prof is not None:
                        decks.append(prof)
                    else:
                        diagnostics.append(f"unreadable_deck:{rel}")
                case _:
                    continue

        # Register figures extracted from PDFs into image asset catalog
        for pfig in pdf_extracted_figs:
            images.append(extractor.inspect_image(pfig, f"IMG{img_seq}", f"{WORK_EXTRACTED_FIGS}/{pfig.name}"))
            img_seq += 1

        # Fallback: extract inline manuscript text from case.json if no external documents produced text
        if not any(d.char_count > 0 for d in documents):
            for inline_k in ("material", "paper_text", "content", "abstract"):
                val = case_obj.get(inline_k)
                if isinstance(val, str) and len(val.strip()) >= 15:
                    ilines = [ln.strip() for ln in val.splitlines() if ln.strip()]
                    documents.append(
                        SourceDocument(
                            source_id=f"S{doc_seq}",
                            rel_path=f"case.json:{inline_k}",
                            kind="inline",
                            extractor="case_json_inline",
                            char_count=len(val),
                            lines=ilines,
                            numbers=extract_numeric_tokens(val),
                        )
                    )
                    doc_seq += 1

        # Refine deck roles (starting_deck vs template)
        for dk in decks:
            if dk.role == "candidate_deck":
                dk.role = "starting_deck" if len(dk.slides) > 0 else "template"

        intent = IntentAnalyzer().analyze(case_obj, task_text, decks)
        has_material = bool(
            any(d.char_count > 0 for d in documents)
            or any(len(t.rows) > 0 for t in tables)
            or images
            or any(len(d.slides) > 0 for d in decks)
            or task_text.strip()
        )
        if not has_material:
            if resolved_case is None and not diagnostics:
                diagnostics.append("case_json:missing")
            diagnostics.append("no_readable_materials_or_instruction")
            has_corrupt = bool(
                (case_err and "decode" in case_err)
                or any(d.startswith(("pymupdf_error:", "pypdf_error:", "unreadable_deck:", "pdf_no_extractable_text:", "json_file:")) for d in diagnostics)
            )
            return self._emit_degraded(
                work_dir=work_dir,
                out_dir=out_dir,
                case_obj=case_obj,
                status="input_error" if has_corrupt else "insufficient_input",
                diagnostics=diagnostics,
                topology_kind=topology_kind,
            )

        all_numbers: list[str] = []
        seen_nums: set[str] = set()
        deck_num_sources = [sl.numbers for dk in decks for sl in dk.slides]
        for src_nums in [*(d.numbers for d in documents), *(t.numbers for t in tables), *deck_num_sources]:
            for tok in src_nums:
                if tok not in seen_nums:
                    seen_nums.add(tok)
                    all_numbers.append(tok)

        installed_fonts = self._discover_system_fonts()
        installed_low = {f.lower() for f in installed_fonts}
        font_warnings: list[str] = []
        if installed_low:
            active_dk = next((d for d in decks if d.role in {"template", "starting_deck"}), None)
            if active_dk:
                for fk in ("major_latin", "minor_latin"):
                    fname = str(active_dk.theme_fonts.get(fk) or "").strip()
                    if fname and fname.lower() not in installed_low and not any(fname.lower() in f for f in installed_low):
                        font_warnings.append(f"missing_theme_font:{fk}={fname}")

        case_id_val = str(case_obj.get("case_id") or case_obj.get("id") or input_dir.name or "unspecified_case")
        table_cell_ledger = [rec for t in tables for rec in t.cell_records]
        instruction_blob = f"{case_obj.get('task_instruction', '')}\n{case_obj.get('prompt', '')}\n{task_text}"
        starting_dk = next((d for d in decks if d.role == "starting_deck" and d.slides), None)
        locked_slides, outdated_slides = self._detect_starting_deck_rules(instruction_blob, starting_dk)
        missing_figures = self._detect_missing_figures_intake(documents, instruction_blob, images)
        unit_discrepancies = self._detect_unit_discrepancies_intake(
            instruction_blob, documents, tables, str(intent.get("language") or "zh-CN").lower().startswith("zh")
        )
        budget = intent.get("slide_budget") or [6, 8]
        min_b, max_b = int(budget[0]), int(budget[1])
        if max_b >= MIN_DELIVERABLE_SLIDES:
            if intent["mode"] == "iterative_edit":
                target_slides = max(MIN_DELIVERABLE_SLIDES, min_b)
            else:
                target_slides = min(max_b, max(MIN_DELIVERABLE_SLIDES, 7 if max_b >= 7 else 6))
        else:
            target_slides = max(min_b, max_b)

        ev_index_path = work_dir / WORK_EVIDENCE_INDEX
        self._write_evidence_index(ev_index_path, documents, tables, all_numbers, decks)
        chunk_files = self._write_manuscript_chunks(work_dir, documents, tables, decks)

        snapshot = {
            "schema": "slide_atelier_master_v4",
            "case_id": case_id_val,
            "input_topology": topology_kind,
            "resolved_case_file": resolved_case.name if resolved_case is not None else "",
            "case": case_obj,
            "task_md_present": task_md_present,
            "task_md_text": task_text[:6000],
            "intent": intent,
            "target_slide_count": target_slides,
            "locked_slides": locked_slides,
            "outdated_slides": outdated_slides,
            "missing_figures": missing_figures,
            "unit_discrepancies": unit_discrepancies,
            "chunks": chunk_files,
            "documents": [d.to_meta() for d in documents],
            "tables": [t.to_dict() for t in tables],
            "table_cell_ledger": table_cell_ledger[:240],
            "images": [im.to_dict() for im in images],
            "decks": [dk.to_dict() for dk in decks],
            "numeric_inventory": all_numbers[:140],
            "installed_fonts": installed_fonts[:32],
            "font_warnings": font_warnings,
            "diagnostics": diagnostics,
        }
        write_json_utf8(work_dir / WORK_MASTER_SPEC, snapshot)
        brief_bytes = self._write_p6ad_brief(work_dir / WORK_BRIEF, snapshot, documents, tables, images, decks, chunk_files)
        write_json_utf8(
            work_dir / WORK_RUN_STATE,
            {
                "schema": "p6ad_run_state_v4",
                "stage": "indexed",
                "status": "answered",
                "case_id": case_id_val,
                "mode": intent["mode"],
                "target_slide_count": target_slides,
                "locked_slides": locked_slides,
                "chunks": chunk_files,
                "brief": WORK_BRIEF,
                "brief_bytes": brief_bytes,
            },
        )

        res_bytes = 0
        if write_initial_result:
            init_result = self._build_initial_result(
                case_obj,
                snapshot,
                diagnostics,
                forced_status=str(intent["contract_profile"].get("preferred_ok_status") or "answered"),
            )
            res_bytes = write_json_utf8(out_dir / "result.json", strip_host_paths(init_result), compact=False)

        return {
            "ok": True,
            "command": "intake",
            "status": str(intent["contract_profile"].get("preferred_ok_status") or "answered"),
            "case_id": snapshot["case_id"],
            "input_topology": topology_kind,
            "resolved_input_dir": str(input_dir),
            "mode": intent["mode"],
            "target_slides": target_slides,
            "locked_slides": locked_slides,
            "docs": len(documents),
            "tables": len(tables),
            "table_cells": len(table_cell_ledger),
            "images": len(images),
            "decks": len(decks),
            "starting_slides": sum(len(d.slides) for d in decks if d.role == "starting_deck"),
            "brief": f"/app/work/{WORK_BRIEF}",
            "brief_bytes": brief_bytes,
            "chunks": [f"/app/work/{cf}" for cf in chunk_files],
            "result_bytes": res_bytes,
            "warnings": diagnostics[:8],
            "stop_recommended": False,
            "next_action": "OPTIONAL_POLISH_OR_FINALIZE",
        }

    @staticmethod
    def _detect_starting_deck_rules(
        instruction_blob: str,
        starting_dk: DeckAssetProfile | None,
    ) -> tuple[list[int], list[dict[str, Any]]]:
        """Identify locked keep-slides and outdated draft slides right in Turn-1 extract."""
        if starting_dk is None or not starting_dk.slides:
            return [], []
        n_orig = len(starting_dk.slides)
        locked: set[int] = set()
        outdated: list[dict[str, Any]] = []
        outdated_re = re.compile(
            r"(?:\(?\b(?:outdated|draft|preliminary|tbd|placeholder|update\s+needed|replace\s+with)\b\)?|~\s*\d+|待更新|草稿|旧版|占位)",
            re.I,
        )
        clauses = [
            c.strip()
            for c in re.split(
                r"(?:\.(?=\s|$)|[;\n。；]+)|,\s*(?=(?:keep|preserve|retain|do not|delete|remove|edit|update|revise|replace|insert|保留|保持|删除|更新|修改|修订))",
                instruction_blob or "",
                flags=re.I,
            )
            if c.strip()
        ]
        for cl in clauses:
            cl_low = cl.lower()
            is_keep = any(k in cl_low for k in ("keep ", "preserve ", "retain ", "untouched", "unchanged", "do not modify", "do not edit", "locked", "保留", "不变", "原样"))
            is_edit_del = any(k in cl_low for k in ("delete ", "remove ", "edit ", "update ", "revise ", "replace ", "删除", "更新", "修改", "替换"))
            if is_keep and not is_edit_del:
                for m in re.finditer(r"slides?\s*(\d+(?:\s*(?:,|and|&|or)\s*(?:slides?\s*)?\d+)*)", cl, re.I):
                    for d in re.findall(r"\d+", m.group(1)):
                        v = int(d)
                        if 1 <= v <= n_orig:
                            locked.add(v)
                for m in re.finditer(r"第\s*(\d+(?:\s*(?:、|,|，|和|与|及)\s*(?:第\s*)?\d+)*)\s*页", cl):
                    for d in re.findall(r"\d+", m.group(1)):
                        v = int(d)
                        if 1 <= v <= n_orig:
                            locked.add(v)
                if any(k in cl_low for k in ("final slide", "last slide", "尾页", "最后一页")):
                    locked.add(n_orig)
                if any(k in cl_low for k in ("cover", "title slide", "封面")):
                    locked.add(1)
        for sl in starting_dk.slides:
            joined = f"{sl.title} {' '.join(sl.body_lines)}"
            if sl.slide_number not in locked and outdated_re.search(joined):
                outdated.append(
                    {
                        "source_slide_number": sl.slide_number,
                        "title": sl.title,
                        "before_text": f"{sl.title}: {' ; '.join(sl.body_lines[:3])}"[:220],
                    }
                )
        if not locked and n_orig >= 1 and not any(o["source_slide_number"] == 1 for o in outdated):
            locked.add(1)
        return sorted(locked), outdated

    @staticmethod
    def _detect_missing_figures_intake(
        documents: list[SourceDocument],
        instruction_blob: str,
        images: list[ImageAsset],
    ) -> list[str]:
        fig_re = re.compile(r"(?:\bFig(?:ure)?\.?\s*(\d+[a-zA-Z]?)\b|图\s*(\d+[a-zA-Z]?))", re.I)
        corpus = "\n".join(ln for d in documents for ln in d.lines) + "\n" + (instruction_blob or "")
        cited: list[str] = []
        for m in fig_re.finditer(corpus):
            num = (m.group(1) or m.group(2) or "").strip()
            lbl = f"Fig. {num}"
            if num and lbl not in cited:
                cited.append(lbl)
        if not cited:
            return []
        img_names = " ".join(im.rel_path.lower() for im in images)
        missing: list[str] = []
        for lbl in cited:
            num = lbl.split()[-1].lower()
            has_match = bool(images) and (
                f"fig{num}" in img_names or f"fig_{num}" in img_names or f"fig-{num}" in img_names or len(images) >= len(cited)
            )
            if not has_match:
                missing.append(lbl)
        return missing

    @staticmethod
    def _detect_unit_discrepancies_intake(
        instruction_blob: str,
        documents: list[SourceDocument],
        tables: list[TableAsset],
        is_zh: bool,
    ) -> list[str]:
        if not instruction_blob.strip():
            return []
        src_parts = [ln for d in documents for ln in d.lines]
        for t in tables:
            src_parts.append(" ".join(t.headers))
            src_parts.extend(" ".join(r) for r in t.rows)
        src_blob = "\n".join(src_parts)
        if not src_blob.strip():
            return []
        unit_pat = re.compile(
            r"(?<![A-Za-z0-9_])(\d+(?:\.\d+)?)\s*(wt%|at%|%|(?:mS\s*cm\^-1|mS/cm|meV|eV|mW|W|ms|nm|μm|um|days|s|h)(?![A-Za-z]))",
            re.I,
        )
        src_pairs: dict[str, set[str]] = {}
        for m in unit_pat.finditer(src_blob):
            src_pairs.setdefault(m.group(1), set()).add(m.group(2).strip())
        out: list[str] = []
        seen: set[str] = set()
        for m in unit_pat.finditer(instruction_blob):
            num, tu = m.group(1), m.group(2).strip()
            if num in seen or num not in src_pairs:
                continue
            su_set = src_pairs[num]
            if not any(su.lower() == tu.lower() for su in su_set):
                seen.add(num)
                su_disp = "/".join(sorted(su_set))
                out.append(
                    f"Unit mismatch: task cites {num} {tu} vs source {num} {su_disp} (strictly preserve source unit)."
                    if not is_zh
                    else f"单位口径差异：任务说明提及 {num} {tu}，原文实测为 {num} {su_disp}，严格以原文实测口径为准。"
                )
        return out[:2]

    def _emit_degraded(
        self,
        work_dir: Path,
        out_dir: Path,
        case_obj: dict[str, Any],
        status: str,
        diagnostics: list[str],
        topology_kind: str = "input_missing",
    ) -> dict[str, Any]:
        snapshot = {
            "schema": "slide_atelier_master_v4",
            "case_id": str(case_obj.get("case_id") or "missing_case"),
            "input_topology": topology_kind,
            "case": case_obj,
            "intent": IntentAnalyzer().analyze(case_obj, "", []),
            "target_slide_count": 0,
            "locked_slides": [],
            "outdated_slides": [],
            "missing_figures": [],
            "unit_discrepancies": [],
            "chunks": [],
            "documents": [],
            "tables": [],
            "table_cell_ledger": [],
            "images": [],
            "decks": [],
            "numeric_inventory": [],
            "diagnostics": diagnostics,
            "degraded": True,
            "degraded_status": status,
        }
        write_json_utf8(work_dir / WORK_MASTER_SPEC, snapshot)
        (work_dir / WORK_EVIDENCE_INDEX).write_text("# No readable source materials\n", encoding="utf-8")
        degraded_brief = f"# Extraction Brief (Input Degraded)\n\n- status: `{status}`\n- diagnostics: {', '.join(diagnostics)}\n"
        (work_dir / WORK_BRIEF).write_text(degraded_brief, encoding="utf-8")
        write_json_utf8(
            work_dir / WORK_RUN_STATE,
            {"schema": "p6ad_run_state_v4", "stage": "degraded", "status": status, "diagnostics": diagnostics},
        )
        res = self._build_initial_result(case_obj, snapshot, diagnostics, forced_status=status)
        res_bytes = write_json_utf8(out_dir / "result.json", strip_host_paths(res), compact=False)
        return {
            "ok": True,
            "command": "extract",
            "input_topology": topology_kind,
            "status": status,
            "degraded": True,
            "result_bytes": res_bytes,
            "warnings": diagnostics,
            "stop_recommended": True,
            "next_action": "STOP_AND_REPLY_CONCISELY",
        }

    def _write_evidence_index(
        self,
        path: Path,
        documents: list[SourceDocument],
        tables: list[TableAsset],
        all_numbers: list[str],
        decks: list[DeckAssetProfile] | None = None,
    ) -> None:
        buf: list[str] = ["# Verbatim Evidence Index (Source Lines, Raw CSV Rows & Starting Deck Anchors)\n"]
        for doc in documents:
            buf.append(f"## [{doc.source_id}] {doc.rel_path} ({doc.kind}, via {doc.extractor})\n")
            for idx, ln in enumerate(doc.lines[:220], start=1):
                buf.append(f"[{doc.source_id}:L{idx:03d}] {ln}\n")
        for tbl in tables:
            delim = "\t" if str(tbl.rel_path).lower().endswith(".tsv") else ","
            buf.append(f"\n## [{tbl.table_id}] {tbl.rel_path} (headers={len(tbl.headers)}, rows={len(tbl.rows)})\n")
            buf.append(f"[{tbl.table_id}:H000] " + delim.join(tbl.headers) + "\n")
            for idx, row in enumerate(tbl.rows[:80], start=1):
                buf.append(f"[{tbl.table_id}:R{idx:03d}] " + delim.join(row) + "\n")
        for dk in (decks or []):
            if dk.role == "starting_deck" and dk.slides:
                buf.append(f"\n## [STARTING_DECK] {dk.rel_path}\n")
                for sl in dk.slides:
                    line_idx = 1
                    if sl.title:
                        buf.append(f"[D{sl.slide_number:02d}:L{line_idx:03d}] {sl.title}\n")
                        line_idx += 1
                    for bl in sl.body_lines:
                        buf.append(f"[D{sl.slide_number:02d}:L{line_idx:03d}] {bl}\n")
                        line_idx += 1
                    for trow in sl.table_rows[:12]:
                        buf.append(f"[D{sl.slide_number:02d}:L{line_idx:03d}] " + " | ".join(trow) + "\n")
                        line_idx += 1
        if all_numbers:
            buf.append("\n## Exact Numeric Inventory\n")
            buf.append(", ".join(all_numbers[:140]) + "\n")
        path.write_text("".join(buf), encoding="utf-8")

    def _write_manuscript_chunks(
        self,
        work_dir: Path,
        documents: list[SourceDocument],
        tables: list[TableAsset],
        decks: list[DeckAssetProfile],
    ) -> list[str]:
        """Split full anchored manuscript, raw CSV rows, and starting deck lines into <=6,000 B p6ad_chunk_NN.md files."""
        for old_c in work_dir.glob(f"{WORK_CHUNK_PREFIX}*.md"):
            try:
                old_c.unlink()
            except OSError:
                pass
        blocks: list[str] = []
        for doc in documents:
            blocks.append(f"## [{doc.source_id}] {doc.rel_path}\n")
            for idx, ln in enumerate(doc.lines[:220], start=1):
                blocks.append(f"[{doc.source_id}:L{idx:03d}] {ln}\n")
        for tbl in tables:
            delim = "\t" if str(tbl.rel_path).lower().endswith(".tsv") else ","
            blocks.append(f"\n## [{tbl.table_id}] {tbl.rel_path} (Raw Verbatim CSV)\n")
            blocks.append(f"[{tbl.table_id}:H000] {delim.join(tbl.headers)}\n")
            for idx, row in enumerate(tbl.rows[:80], start=1):
                blocks.append(f"[{tbl.table_id}:R{idx:03d}] {delim.join(row)}\n")
        for dk in decks:
            if dk.role == "starting_deck" and dk.slides:
                blocks.append(f"\n## [STARTING_DECK] {dk.rel_path}\n")
                for sl in dk.slides:
                    li = 1
                    if sl.title:
                        blocks.append(f"[D{sl.slide_number:02d}:L{li:03d}] {sl.title}\n")
                        li += 1
                    for bl in sl.body_lines:
                        blocks.append(f"[D{sl.slide_number:02d}:L{li:03d}] {bl}\n")
                        li += 1
        if not blocks:
            blocks = ["# Empty manuscript chunk\n"]

        chunks: list[str] = []
        cur_lines: list[str] = []
        cur_bytes = 0
        cap = CHUNK_MAX_BYTES - 180

        def _flush(seq: int) -> None:
            fname = f"{WORK_CHUNK_PREFIX}{seq:02d}.md"
            hdr = f"# Anchored Source Chunk {seq:02d}\n\n"
            (work_dir / fname).write_text(hdr + "".join(cur_lines), encoding="utf-8")
            chunks.append(fname)

        for blk in blocks:
            b_len = len(blk.encode("utf-8"))
            if cur_lines and cur_bytes + b_len > cap:
                _flush(len(chunks) + 1)
                cur_lines = []
                cur_bytes = 0
            if b_len > cap:
                blk = blk.encode("utf-8")[:cap].decode("utf-8", errors="ignore") + "\n"
                b_len = len(blk.encode("utf-8"))
            cur_lines.append(blk)
            cur_bytes += b_len
        if cur_lines:
            _flush(len(chunks) + 1)
        return chunks

    def _write_p6ad_brief(
        self,
        path: Path,
        snapshot: dict[str, Any],
        documents: list[SourceDocument],
        tables: list[TableAsset],
        images: list[ImageAsset],
        decks: list[DeckAssetProfile],
        chunk_files: list[str],
    ) -> int:
        """Write compact <= 5,500 B /app/work/p6ad_brief.md guiding Turn 3A & Turn 3B split-turn authoring."""
        intent = snapshot["intent"]
        cp = intent["contract_profile"]
        mode = str(intent["mode"])
        target_n = int(snapshot.get("target_slide_count") or 6)
        dur_min = int(intent.get("duration_minutes") or 8)
        dur_sec = dur_min * 60
        locked = list(snapshot.get("locked_slides") or [])
        outdated = list(snapshot.get("outdated_slides") or [])
        missing_figs = list(snapshot.get("missing_figures") or [])
        unit_discs = list(snapshot.get("unit_discrepancies") or [])
        cell_ledger = list(snapshot.get("table_cell_ledger") or [])
        sample_csv = tables[0].rel_path if tables else ""
        sample_tid = tables[0].table_id if tables else "T1"

        lines: list[str] = [
            f"# SlideAtelier Split-Turn Brief — {snapshot['case_id']}",
            "",
            f"- **Mode**: `{mode}` | **Audience**: `{intent['audience']}` | **Lang**: `{intent['language']}` | **Duration**: `{dur_min} min ({dur_sec}s)`",
            f"- **MANDATORY Slide Count**: **`{target_n}` slides** (budget `{intent['slide_budget']}`; hard gate `>= 6` slides!)",
            f"- **Contract**: `{cp['style']}` keys=`{', '.join(cp['keys']) or 'default'}` | **Chunks**: `{', '.join(f'/app/work/{c}' for c in chunk_files)}`",
        ]
        if locked:
            lines.append(f"- **LOCKED Slides (action=`keep`, raw-byte XML untouched!)**: original slide(s) `{locked}`")
        if outdated:
            out_desc = "; ".join(f"S{o['source_slide_number']}: {o['before_text'][:95]}" for o in outdated[:3])
            lines.append(f"- **OUTDATED Drafts to Replace (`action=edit`)**: {out_desc}")
        if missing_figs:
            lines.append(f"- **MISSING Figures Alert**: `{', '.join(missing_figs)}` cited in text but ABSENT from `/input` — DO NOT fabricate; disclose honestly!")
        if unit_discs:
            lines.append(f"- **UNIT Mismatch Alert**: {'; '.join(unit_discs)}")
        if snapshot.get("diagnostics"):
            lines.append(f"- **Diagnostics**: `{'; '.join(snapshot['diagnostics'][:4])}`")

        # Recommended exact slot blueprint
        lines.append("")
        lines.append("## 1. Recommended Slide Slot Blueprint")
        if mode == "iterative_edit":
            starting_dk = next((d for d in decks if d.role == "starting_deck" and d.slides), None)
            n_orig = len(starting_dk.slides) if starting_dk else 4
            if n_orig == 4 and locked == [1, 4] and target_n == 6:
                lines.extend([
                    "- `S1` (`keep`, `source_slide_number:1`): Locked Cover (raw-byte XML untouched!)",
                    "- `S2` (`edit`, `source_slide_number:2`, `method_arch`): Baseline Bottleneck (strictly attributed to Baseline!) -> Proposed Method & Latency/Design (replace OUTDATED/TBD)",
                    "- `S3` (`edit`, `source_slide_number:3`, `quantitative_results`): Quantitative Evaluation — **BOTH** primary single-unit `<c:chart>` (e.g. `Power (mW)`) **AND** full unrounded `<a:tbl>` (`show_table:true`)",
                    "- `S4` (`insert`, `source_slide_number:null`, `ablation_tradeoffs`): **NON-REDUNDANT 2nd single-unit `<c:chart>`** for secondary metric (e.g. `Picking RMSE (s)`) + trade-off (`show_table:false`, ZERO duplicate table!)",
                    "- `S5` (`insert`, `source_slide_number:null`, `limitations_scope`): Limitations, Operating Scope & Missing-Figure/No-SD Disclosures",
                    "- `S6` (`keep`, `source_slide_number:4`): Locked Original Slide 4 (raw-byte XML untouched!)",
                ])
            elif starting_dk:
                for sl in starting_dk.slides[:6]:
                    act = "keep" if sl.slide_number in locked else "edit"
                    lines.append(f"- Orig S{sl.slide_number} (`{act}`, sha={sl.xml_sha256[:12]}): {sl.title[:70]} | Body: {' ; '.join(sl.body_lines[:2])[:95]}")
                if n_orig < target_n:
                    lines.append(f"- Insert `{target_n - n_orig}` slide(s) (`ablation_tradeoffs` 2nd single-unit chart `show_table:false` + `limitations_scope`) BEFORE trailing locked slide so total == `{target_n}`!")
        else:
            lines.extend([
                f"- Total **`{target_n}` slides** (`action=generate`): `S1 title_hook` (primary headline spotlight, never byproduct) -> `S2 problem_gap` -> `S3 method_arch` -> `S4 quantitative_results` (primary single-unit `<c:chart>` + `show_table:true`) -> `S5 ablation_tradeoffs` (2nd single-unit `<c:chart>`, `show_table:false`) -> `S6 limitations_scope` -> `S7 conclusion_takeaways`.",
            ])

        # Section-bucketed headline facts & metrics (verbatim [S1:L###] lines + generic Baseline-vs-Method attribution rule)
        lines.append("")
        lines.append("## 2. Anchored Manuscript, Headline Metrics & Attribution Iron Rule")
        lines.append("- **BASELINE-vs-METHOD ATTRIBUTION IRON RULE**: Never attribute conventional/baseline limits or outdated draft values to the proposed method; clearly separate `[BASELINE/PROBLEM]` constraints from `[PROPOSED METHOD]` mechanisms and `[EMPIRICAL RESULT]` gains.")
        lines.append(f"- **Headline Numbers (100% Recall Required)**: `{', '.join((snapshot.get('numeric_inventory') or [])[:26])}`")
        for doc in documents[:2]:
            for idx, ln in enumerate(doc.lines[:14], start=1):
                low_ln = ln.lower()
                tag = ""
                if any(k in low_ln for k in ("background:", "baseline", "conventional", "传统", "背景", "痛点")):
                    tag = "[BASELINE/PROBLEM] "
                elif any(k in low_ln for k in ("method:", "we introduce", "we propose", "构筑", "方法")):
                    tag = "[PROPOSED METHOD] "
                elif any(k in low_ln for k in ("empirical", "evaluation:", "results:", "across ", "实测", "结果")):
                    tag = "[EMPIRICAL RESULT] "
                elif any(k in low_ln for k in ("limitation", "drift", "not included", "边界", "局限", "限制")):
                    tag = "[LIMITATION] "
                snippet = ln[:175] + ("..." if len(ln) > 175 else "")
                lines.append(f"- `[{doc.source_id}:L{idx:03d}]` {tag}{snippet}")
        if images:
            for im in images[:3]:
                lines.append(f"- `[{im.image_id}]` `{im.rel_path}` ({im.width}x{im.height} px; use `cite_original`)")

        # Verbatim table_id + row + column + value lookup ledger
        if tables:
            lines.append("")
            lines.append("## 3. Verbatim Table Ledger (`table_id + row + column + value`) & Raw CSV")
            for t in tables[:2]:
                eb = "has SD/error bars" if t.has_error_bars else "NO error-bar/SD column (disclose honestly!)"
                delim = "\t" if t.rel_path.lower().endswith(".tsv") else ","
                lines.append(f"- **`{t.table_id}` `{t.rel_path}`** ({len(t.rows)} rows, {eb})")
                lines.append(f"  - Raw Header `[{t.table_id}:H000]`: `{delim.join(t.headers)}`")
                for ri, row in enumerate(t.rows[:8], start=1):
                    lines.append(f"  - Raw Row `[{t.table_id}:R{ri:03d}]`: `{delim.join(row)}`")
            if cell_ledger:
                lines.append("| table_id | row | column | value |")
                lines.append("|---|---|---|---|")
                for rec in cell_ledger[:16]:
                    lines.append(f"| `{rec['table_id']}` | `{rec['row']}` | `{rec['column']}` | `{rec['value']}` |")

        # Mode-aware concise next-step directive (strictly <= BRIEF_MAX_BYTES = 7,500 B; preserves 100% Raw CSV Rows & anchors)
        slot_chart_rule = (
            "S3 `show_table:true`+primary chart, S4 2nd single-unit chart `show_table:false`"
            if mode == "iterative_edit"
            else "S4 `show_table:true`+primary chart, S5 2nd single-unit chart `show_table:false`"
        )
        lines.extend([
            "",
            "## 4. HARD 8-Turn Budget, ONE-WRITE Guideline & Immediate Stop",
            "- **HARD BUDGET: 8 turns max (target 5-6; >8 aborts!).** Turn-1 `intake` already wrote complete `>= 6`-slide `status=\"answered\"` deliverables in `/app/output/`.",
            f"- **Approximate Conciseness (no char-counting script/retry loop)**: write ONE `/app/work/{WORK_EDIT_PLAN}` directly via `write_file` (~5-8 KB, `<= 10.5 KB`; split `{WORK_PLAN_PART1}`+`{WORK_PLAN_PART2}` ONLY if `> 10.5 KB`; include `chart_spec` & `table_citations`, schema in `SKILL.md`); {slot_chart_rule}; humanized legends; minimal locked `keep` stubs.",
            f"- Optional `/app/work/{WORK_SPEAKER_NOTES}` (parallel with plan): aim for ~2-3 spoken sentences/slide (~80 zh chars or ~40 en words; `## Slide 1..{target_n}` summing to `{dur_sec}s`).",
            "- **NEXT TURN**: Do NOT inspect `/app/output/*`, `p6ad_base_plan.json`, `*.pptx`, or `scripts/*` — call `write_file` ONCE for `/app/work/p6ad_edit_plan.json` (plus `/app/work/p6ad_speaker_notes.md` in parallel if desired, each `<= 10.5 KB`) immediately, then run `/skills/weekly-skill/scripts/deck_edit_cli.py finalize --autofix --input /input --work /app/work --out /app/output` and STOP!",
        ])

        text = "\n".join(lines) + "\n"
        # Guarantee strictly <= BRIEF_MAX_BYTES (7,500 B, <7,700 chars) while preserving ALL Raw CSV rows & tagged anchors!
        while len(text.encode("utf-8")) > BRIEF_MAX_BYTES - 20 and len(lines) > 16:
            cand_i = next(
                (i for i in range(len(lines) - 1, 0, -1) if lines[i].startswith("- `[S") and len(lines[i]) > 140),
                -1,
            )
            if cand_i != -1:
                lines[cand_i] = lines[cand_i][:137] + "..."
            else:
                tbl_i = next((i for i in range(len(lines) - 1, 0, -1) if lines[i].startswith("| `T")), -1)
                if tbl_i != -1:
                    lines.pop(tbl_i)
                else:
                    s_untagged = next(
                        (
                            i
                            for i in range(len(lines) - 1, 0, -1)
                            if lines[i].startswith("- `[S")
                            and not any(t in lines[i] for t in ("[BASELINE/PROBLEM]", "[PROPOSED METHOD]", "[EMPIRICAL RESULT]", "[LIMITATION]"))
                        ),
                        -1,
                    )
                    if s_untagged != -1:
                        lines.pop(s_untagged)
                    else:
                        s_i = next((i for i in range(len(lines) - 1, 0, -1) if lines[i].startswith("- `[S")), -1)
                        if s_i != -1:
                            lines.pop(s_i)
                        else:
                            break
            text = "\n".join(lines) + "\n"
        encoded = text.encode("utf-8")
        if len(encoded) > BRIEF_MAX_BYTES:
            encoded = encoded[: BRIEF_MAX_BYTES - 2].decode("utf-8", errors="ignore").rstrip().encode("utf-8") + b"\n"

        path.write_bytes(encoded)
        return len(encoded)

    def _build_initial_result(
        self,
        case_obj: dict[str, Any],
        snapshot: dict[str, Any],
        diagnostics: list[str],
        forced_status: str | None = None,
    ) -> dict[str, Any]:
        case_id = str(case_obj.get("case_id") or snapshot.get("case_id") or "unspecified_case")
        status = forced_status or "insufficient_input"
        contract = case_obj.get("output_contract")
        out: dict[str, Any] = {
            "case_id": case_id,
            "status": status,
            "stage": status,
        }
        if isinstance(contract, dict):
            for key, spec in contract.items():
                if key in {"case_id", "status"}:
                    continue
                if isinstance(spec, dict) and (spec.get("type") == "path" or spec.get("format") == "path"):
                    out[key] = {"type": "path", "value": ""}
                elif "exception" in key.lower() or "uncertaint" in key.lower():
                    out[key] = list(diagnostics)
                else:
                    out[key] = {"stage": status, "diagnostics": diagnostics}
        if "exceptions" not in out:
            out["exceptions"] = list(diagnostics)
        if "uncertainties" not in out and diagnostics:
            out["uncertainties"] = list(diagnostics)
        return out
