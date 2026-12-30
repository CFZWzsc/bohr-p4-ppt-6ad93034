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
    CanvasBox,
    LayoutProfile,
    NS_A,
    NS_P,
    NS_REL,
    PlaceholderSlot,
    SlideSnapshot,
    WIDE_CX,
    WIDE_CY,
    extract_numeric_tokens,
    qn,
    read_json_safe,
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
    """Verbatim CSV/TSV/JSON numeric dataset preserving unrounded cells."""

    table_id: str
    rel_path: str
    headers: list[str]
    rows: list[list[str]]
    numbers: list[str] = field(default_factory=list)
    has_error_bars: bool = False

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
                        fig_dest = self.work_dir / "extracted_figs"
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

        # Tier 4: /app/work/material_text.txt pre-extracted OCR layer fallback
        fallback_txt = self.work_dir / "material_text.txt"
        if not extracted.strip() and fallback_txt.is_file():
            extracted = fallback_txt.read_text(encoding="utf-8", errors="replace")
            backend = "material_text_fallback"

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
        return TableAsset(
            table_id=table_id,
            rel_path=rel_path,
            headers=headers,
            rows=data_rows,
            numbers=extract_numeric_tokens(text),
            has_error_bars=has_err,
        )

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
            return {"style": "none", "keys": [], "status_enum": ["success", "insufficient_input"], "preferred_ok_status": "success"}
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
    """Runs one-shot intake inspection and writes work_brief.md, evidence_ledger.txt, baseline_snapshot.json."""

    @staticmethod
    def _discover_system_fonts() -> list[str]:
        fc = shutil.which("fc-list")
        if not fc:
            return []
        try:
            proc = subprocess.run([fc, ":", "family"], capture_output=True, text=True, timeout=8)
            if proc.returncode != 0:
                return []
            found = {seg.strip() for ln in proc.stdout.splitlines() for seg in ln.split(",") if seg.strip()}
            return sorted(found)[:120]
        except Exception:  # noqa: BLE001
            return []

    def run(self, input_dir: Path, work_dir: Path, out_dir: Path) -> dict[str, Any]:
        work_dir.mkdir(parents=True, exist_ok=True)
        out_dir.mkdir(parents=True, exist_ok=True)

        diagnostics: list[str] = []
        case_path = input_dir if input_dir.is_file() else (input_dir / "case.json")
        if input_dir.is_file():
            input_dir = input_dir.parent
        if not input_dir.is_dir():
            diagnostics.append("input_dir_missing")
            return self._emit_degraded(
                work_dir=work_dir,
                out_dir=out_dir,
                case_obj={},
                status="insufficient_input",
                diagnostics=diagnostics,
            )

        raw_case, case_err = read_json_safe(case_path)
        case_obj: dict[str, Any] = raw_case if isinstance(raw_case, dict) else {}
        if case_err:
            diagnostics.append(f"case_json:{case_err}")

        task_text = ""
        task_md_present = False
        for tname in ("task.md", "prompt.md", "edit_instructions.md"):
            tp = input_dir / tname
            if tp.is_file():
                task_text = tp.read_text(encoding="utf-8-sig", errors="replace")
                task_md_present = True
                break
        if not task_text and isinstance(case_obj.get("task_instruction"), str):
            task_text = case_obj["task_instruction"]
        elif not task_text and isinstance(case_obj.get("prompt"), str):
            task_text = case_obj["prompt"]

        extractor = CorpusExtractor(input_dir, work_dir)
        pptx_reader = PptxSnapshotReader()

        documents: list[SourceDocument] = []
        tables: list[TableAsset] = []
        images: list[ImageAsset] = []
        decks: list[DeckAssetProfile] = []
        pdf_extracted_figs: list[Path] = []

        doc_seq = 1
        tbl_seq = 1
        img_seq = 1
        all_files = sorted(p for p in input_dir.rglob("*") if p.is_file())
        for fp in all_files:
            rel = fp.relative_to(input_dir).as_posix()
            if rel.lower() in {"case.json", "task.md", "prompt.md", "edit_instructions.md", "desktop.ini"}:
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
                        tables.append(
                            TableAsset(
                                table_id=f"T{tbl_seq}",
                                rel_path=rel,
                                headers=headers,
                                rows=rows,
                                numbers=extract_numeric_tokens(json.dumps(jdata, ensure_ascii=False)),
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
            images.append(extractor.inspect_image(pfig, f"IMG{img_seq}", f"extracted_figs/{pfig.name}"))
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
            or tables
            or any(len(d.slides) > 0 for d in decks)
            or str(case_obj.get("task_instruction") or case_obj.get("prompt") or "").strip()
        )
        if not has_material:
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
        snapshot = {
            "schema": "slide_atelier_baseline_v2",
            "case_id": case_id_val,
            "case": case_obj,
            "task_md_present": task_md_present,
            "task_md_text": task_text[:6000],
            "intent": intent,
            "documents": [d.to_meta() for d in documents],
            "tables": [t.to_dict() for t in tables],
            "images": [im.to_dict() for im in images],
            "decks": [dk.to_dict() for dk in decks],
            "numeric_inventory": all_numbers[:140],
            "installed_fonts": installed_fonts[:32],
            "font_warnings": font_warnings,
            "diagnostics": diagnostics,
        }
        write_json_utf8(work_dir / "baseline_snapshot.json", snapshot)
        self._write_evidence_ledger(work_dir / "evidence_ledger.txt", documents, tables, all_numbers, decks)
        self._write_work_brief(work_dir / "work_brief.md", snapshot, documents, tables, images, decks)

        # Write safe initial fallback result.json so output contract is valid immediately
        init_result = self._build_initial_result(case_obj, snapshot, diagnostics)
        res_bytes = write_json_utf8(out_dir / "result.json", strip_host_paths(init_result), compact=False)

        return {
            "ok": True,
            "command": "intake",
            "case_id": snapshot["case_id"],
            "mode": intent["mode"],
            "docs": len(documents),
            "tables": len(tables),
            "images": len(images),
            "decks": len(decks),
            "starting_slides": sum(len(d.slides) for d in decks if d.role == "starting_deck"),
            "result_bytes": res_bytes,
            "warnings": diagnostics[:8],
        }

    def _emit_degraded(
        self,
        work_dir: Path,
        out_dir: Path,
        case_obj: dict[str, Any],
        status: str,
        diagnostics: list[str],
    ) -> dict[str, Any]:
        snapshot = {
            "schema": "slide_atelier_baseline_v1",
            "case_id": str(case_obj.get("case_id") or "missing_case"),
            "case": case_obj,
            "intent": IntentAnalyzer().analyze(case_obj, "", []),
            "documents": [],
            "tables": [],
            "images": [],
            "decks": [],
            "numeric_inventory": [],
            "diagnostics": diagnostics,
            "degraded": True,
            "degraded_status": status,
        }
        write_json_utf8(work_dir / "baseline_snapshot.json", snapshot)
        (work_dir / "evidence_ledger.txt").write_text("# No readable source materials\n", encoding="utf-8")
        (work_dir / "work_brief.md").write_text(
            f"# 工作简报（输入不足）\n\n- 状态：`{status}`\n- 诊断：{', '.join(diagnostics)}\n",
            encoding="utf-8",
        )
        res = self._build_initial_result(case_obj, snapshot, diagnostics, forced_status=status)
        res_bytes = write_json_utf8(out_dir / "result.json", strip_host_paths(res), compact=False)
        return {
            "ok": True,
            "command": "intake",
            "status": status,
            "degraded": True,
            "result_bytes": res_bytes,
            "warnings": diagnostics,
            "stop_recommended": True,
        }

    def _write_evidence_ledger(
        self,
        path: Path,
        documents: list[SourceDocument],
        tables: list[TableAsset],
        all_numbers: list[str],
        decks: list[DeckAssetProfile] | None = None,
    ) -> None:
        buf: list[str] = ["# Evidence Ledger (Verbatim Source Lines, Starting Deck Text & Numeric Inventory)\n"]
        for doc in documents:
            buf.append(f"## [{doc.source_id}] {doc.rel_path} ({doc.kind}, via {doc.extractor})\n")
            for idx, ln in enumerate(doc.lines[:220], start=1):
                buf.append(f"[{doc.source_id}:L{idx:03d}] {ln}\n")
        for tbl in tables:
            buf.append(f"\n## [{tbl.table_id}] {tbl.rel_path} (headers={len(tbl.headers)}, rows={len(tbl.rows)})\n")
            buf.append(f"[{tbl.table_id}:H000] " + " | ".join(tbl.headers) + "\n")
            for idx, row in enumerate(tbl.rows[:80], start=1):
                buf.append(f"[{tbl.table_id}:R{idx:03d}] " + " | ".join(row) + "\n")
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

    def _write_work_brief(
        self,
        path: Path,
        snapshot: dict[str, Any],
        documents: list[SourceDocument],
        tables: list[TableAsset],
        images: list[ImageAsset],
        decks: list[DeckAssetProfile],
    ) -> None:
        intent = snapshot["intent"]
        cp = intent["contract_profile"]
        raw_contract = snapshot.get("case", {}).get("output_contract")
        lines = [
            f"# SlideAtelier 体检简报 — {snapshot['case_id']}",
            "",
            "> **防空转指令**：下方已完整内嵌起始稿全部未截断页标题/要点/讲稿、`output_contract` 原文、完整 CSV 单元格数据、检测图像路径与 `slide_plan.json` 全部字段模板（含 `table_source`/`table_spec`/`chart_spec` 与 `keep`/`edit`/`insert`/`delete`）——**下一回合请直接写出 `/app/work/slide_plan.json`，严禁通过 Shell 探查 `baseline_snapshot.json` 或翻阅 `scripts/*.py`！**",
            "",
            "## 1. 任务识别与完整契约",
            f"- **运行模式**：`{intent['mode']}`（编辑指令：`{', '.join(intent['edit_directives']) or 'fresh_build'}`）",
            f"- **受众 / 时长 / 页数 / 语言**：{intent['audience']} | {intent['duration_minutes']} min | {intent['slide_budget']} 页 | {intent['language']}",
            f"- **output_contract 风格**：`{cp['style']}`，推荐成功态 `status`：`\"{cp['preferred_ok_status']}\"`",
            f"- **契约顶层键**：`{', '.join(cp['keys']) or '(default schema)'}`",
        ]
        if isinstance(raw_contract, dict) and raw_contract:
            lines.extend([
                "- **逐字 `output_contract` 原文**：",
                "```json",
                json.dumps(raw_contract, ensure_ascii=False, indent=2),
                "```",
            ])
        if snapshot.get("diagnostics"):
            lines.append(f"- **输入解析诊断告警**：`{'; '.join(snapshot['diagnostics'])}`（须诚实写入 `uncertainties`/`exceptions`）")
        if snapshot.get("font_warnings"):
            lines.append(f"- **容器字体覆盖提示**：`{'; '.join(snapshot['font_warnings'])}`（须在导出核验与报告中诚实标注）")
        lines.append(
            "- **视觉密度与对比度硬闸门**：**所有页面（含结论页与总结页）严格控制 `<= 4` 条精炼要点（单页加权词数 `<= 95`）**，严禁单页堆砌 6–8 条要点，单页有效元素面积占比 `<= 0.72`、主张式完整标题、零半词截断，正文/表头/图表标签 WCAG 2.1 对比度恒 `>= 4.5:1`。"
        )

        lines.append("\n## 2. 已解析材料与完整 CSV 数值表")
        for d in documents:
            lines.append(f"- `{d.source_id}` `{d.rel_path}`：{d.char_count} 字符，{len(d.lines)} 行，数字样本 {d.numbers[:8]}")
        for t in tables:
            err_note = "含误差棒/标准差列" if t.has_error_bars else "无误差棒/标准差列（严禁凭空编造误差棒，须在报告与 uncertainties 诚实披露）"
            lines.append(f"- `{t.table_id}` `{t.rel_path}`（{len(t.rows)} 行，{err_note}；建议在成稿中**同时包含**原生可编辑 `<c:chart>` 图表与全量未舍入 `<a:tbl>` 数据表）：")
            lines.append("  | " + " | ".join(t.headers) + " |")
            lines.append("  | " + " | ".join("---" for _ in t.headers) + " |")
            for row in t.rows[:30]:
                lines.append("  | " + " | ".join(row) + " |")
        for im in images:
            lines.append(f"- `{im.image_id}` `{im.rel_path}`（{im.width}x{im.height} px；无底表位图须 `cite_original` 锁纵横比原样嵌入）")

        if decks:
            lines.append("\n## 3. 模板版式与起始演示稿全量逐页快照（未截断）")
            for dk in decks:
                lines.append(
                    f"- `{dk.rel_path}`（角色：`{dk.role}`，画布 `{dk.slide_cx}x{dk.slide_cy}` EMU，版式 {len(dk.layouts)} 个，现有页 {len(dk.slides)} 页，SHA `{dk.sha256}`）"
                )
                for lay in dk.layouts[:10]:
                    phs = ", ".join(f"{p.ph_type}[idx={p.idx}]" for p in lay.placeholders)
                    lines.append(f"  - Layout[{lay.index}] `{lay.name}` ({lay.category}): {phs}")
                for sl in dk.slides:
                    lines.append(f"  - **Slide {sl.slide_number}** (`{sl.layout_name}`) 完整标题：{sl.title}")
                    if sl.body_lines:
                        for bi, bl in enumerate(sl.body_lines, start=1):
                            lines.append(f"    - 要点 {bi}：{bl}")
                    if sl.table_rows:
                        lines.append(f"    - 原有表格（{len(sl.table_rows)} 行）：" + " ; ".join(" | ".join(r) for r in sl.table_rows[:6]))
                    if sl.image_refs:
                        lines.append(f"    - 原有配图：{', '.join(sl.image_refs)}")
                    lines.append(f"    - 完整讲稿备注：{sl.notes_text or '(空)'}")

        sample_csv = tables[0].rel_path if tables else ""
        lines.extend(
            [
                "",
                "## 4. `/app/work/slide_plan.json` 完整架构模板（含原生表格 `table_source`/`table_spec`、原生图表 `chart_spec` 与迭代动作）",
                "- **编辑动作说明**：`keep`（原样零漂移保留，必填 `source_slide_number`）、`edit`（原位更新目标页槽位，必填 `source_slide_number`）、`insert`（沿原母版插入新页，`source_slide_number: null`）、`delete`（把被删原始页号填入 `deleted_slides`）；新建模式统一填 `generate`。",
                "- **视觉双绑定、单轴同量纲与真实引用铁律**：含 CSV 时，可在结果页配 `table_source`/`table_spec` 渲染全量未舍入 `<a:tbl>`，并配 `chart_spec` 渲染原生可编辑 `<c:chart>`；**严禁在同一单轴图上混画异单位（如 `mW` 与 `s`、`%` 与 `umol`）或量级差 `>10x` 的序列**（辅量纲列仅保留在配对原生表格中）；**若原文未定义 `Fig. 1`，严禁在 `exhibit_ref` 凭空杜撰 `Fig. 1`**（CSV 衍生图表请填真实文件名 + `(Native Table & Chart)`，如 `benchmark_ablation.csv (Native Table & Chart)`）；`text_only` 无图页 `exhibit_kind` 一律填 `narrative_synthesis`；每页正文严格 `<= 4` 条凝练要点。",
                "```json",
                json.dumps(
                    {
                        "mode": intent["mode"],
                        "language": intent["language"],
                        "audience": intent["audience"],
                        "summary": "一句话概述本稿核心论证主线",
                        "slides": [
                            {
                                "slide_number": 1,
                                "role": "title_hook",
                                "action": "keep" if intent["mode"] == "iterative_edit" else "generate",
                                "source_slide_number": 1 if intent["mode"] == "iterative_edit" else None,
                                "title": "完整主张型标题（严禁截断）",
                                "subtitle": "副标题或汇报元信息",
                                "bullets": ["凝练要点1（<=4条，保留精确数字与单位）"],
                                "visual_mode": "text_only|redraw_from_data|cite_original",
                                "exhibit_kind": "narrative_synthesis|data_table|experimental_result|schematic_diagram|prior_work_baseline",
                                "exhibit_ref": f"{sample_csv} (Native Table & Chart)" if sample_csv else "",
                                "table_source": sample_csv,
                                "table_spec": {"headers": ["Col1", "Col2"], "rows": [["A", "1.0"]], "caption": f"Source: {sample_csv or 'data.csv'}"},
                                "chart_spec": {"chart_type": "bar", "title": "定量性能对比", "source_ref": sample_csv, "categories": ["SampleA", "SampleB"], "series": [{"name": "Metric", "values": [87.4, 53.2]}]},
                                "image_path": images[0].rel_path if images else "",
                                "speaker_notes": "非复读式中文口播稿：含承上启下过渡、口头强调与答辩追问佐证",
                                "provenance": [{"source_id": "S1", "locator": "S1:L001", "quote": "直接抄自 evidence_ledger.txt 的逐字原句"}],
                                "edit_rationale": "本次修改/编排理由",
                            }
                        ],
                        "deleted_slides": [],
                        "uncertainties": [],
                    },
                    ensure_ascii=False,
                    indent=2,
                ),
                "```",
                "",
                "> **下一步行动**：请立即写出 `/app/work/slide_plan.json`（每页含结论/总结页均严守 `<= 4` 条精炼要点、`<= 95` 加权词），随后直接调用 `python3 -B /skills/weekly-skill/scripts/deck_edit_cli.py finalize --input /input --work /app/work --out /app/output --autofix` 一步完成成稿、碰撞/视觉密度/对比度修复、渲染预览、与终版页数/SHA 严格对齐的 `evidence-and-diff-report.md` 及终审！",
            ]
        )
        path.write_text("\n".join(lines) + "\n", encoding="utf-8")

    def _build_initial_result(
        self,
        case_obj: dict[str, Any],
        snapshot: dict[str, Any],
        diagnostics: list[str],
        forced_status: str | None = None,
    ) -> dict[str, Any]:
        case_id = str(case_obj.get("case_id") or snapshot.get("case_id") or "unspecified_case")
        status = forced_status or "intake_ready"
        contract = case_obj.get("output_contract")
        out: dict[str, Any] = {"case_id": case_id, "status": status}
        if isinstance(contract, dict):
            for key, spec in contract.items():
                if key in {"case_id", "status"}:
                    continue
                if isinstance(spec, dict) and (spec.get("type") == "path" or spec.get("format") == "path"):
                    out[key] = ""
                elif "exception" in key.lower() or "uncertaint" in key.lower():
                    out[key] = list(diagnostics)
                else:
                    out[key] = {"stage": status, "diagnostics": diagnostics}
        if "exceptions" not in out:
            out["exceptions"] = list(diagnostics)
        if "uncertainties" not in out and diagnostics:
            out["uncertainties"] = list(diagnostics)
        return out
