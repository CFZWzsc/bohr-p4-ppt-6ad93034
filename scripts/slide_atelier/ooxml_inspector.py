#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Independent OOXML ZIP read-back verifier, slide->layout->master xfrm resolver, and AABB/WCAG autofixer."""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
import re
from typing import Any
import xml.etree.ElementTree as ET
import zipfile

from . import (
    AuditFinding,
    CanvasBox,
    EMU_PER_IN,
    MAX_BULLETS_PER_SLIDE,
    MAX_SLIDE_AREA_OCCUPANCY,
    MAX_WORDS_PER_SLIDE,
    MIN_FONT_PT,
    MIN_WCAG_BODY_CONTRAST,
    MIN_WCAG_LARGE_CONTRAST,
    NS_A,
    NS_C,
    NS_P,
    NS_R,
    WIDE_CX,
    WIDE_CY,
    has_mid_word_truncation,
    qn,
    weighted_word_count,
)
from .context_ingestor import _collect_placeholders, _extract_xfrm_box, _read_rels_map
from .slot_composer import NotesSynthesizer, TextFitCalculator

for _pfx, _uri in (
    ("a", NS_A),
    ("c", NS_C),
    ("p", NS_P),
    ("r", NS_R),
):
    ET.register_namespace(_pfx, _uri)


def _hex_to_rgb(hex_str: str) -> tuple[int, int, int]:
    clean = re.sub(r"[^0-9A-Fa-f]", "", hex_str or "")
    if len(clean) != 6:
        return (26, 32, 44)
    return (int(clean[0:2], 16), int(clean[2:4], 16), int(clean[4:6], 16))


def _srgb_channel_lum(c: int) -> float:
    s = c / 255.0
    return (s / 12.92) if s <= 0.03928 else ((s + 0.055) / 1.055) ** 2.4


def relative_luminance(rgb: tuple[int, int, int]) -> float:
    return (
        0.2126 * _srgb_channel_lum(rgb[0])
        + 0.7152 * _srgb_channel_lum(rgb[1])
        + 0.0722 * _srgb_channel_lum(rgb[2])
    )


def wcag_contrast_ratio(rgb_a: tuple[int, int, int], rgb_b: tuple[int, int, int]) -> float:
    la = relative_luminance(rgb_a)
    lb = relative_luminance(rgb_b)
    hi, lo = (la, lb) if la >= lb else (lb, la)
    return (hi + 0.05) / (lo + 0.05)


class ThemeColorResolver:
    """Resolves theme clrScheme + slideMaster clrMap + DrawingML solidFill to RGB."""

    def __init__(self, theme_colors: dict[str, str], clr_map: dict[str, str]) -> None:
        self.theme_colors = {k: v.upper() for k, v in theme_colors.items()}
        self.clr_map = dict(clr_map)
        self.theme_colors.setdefault("dk1", "1A202C")
        self.theme_colors.setdefault("lt1", "FFFFFF")
        self.theme_colors.setdefault("dk2", "1B365D")
        self.theme_colors.setdefault("lt2", "F2F5F9")
        self.clr_map.setdefault("bg1", "lt1")
        self.clr_map.setdefault("tx1", "dk1")
        self.clr_map.setdefault("bg2", "lt2")
        self.clr_map.setdefault("tx2", "dk2")

    def resolve_solid_fill(self, container: ET.Element | None, default_hex: str) -> tuple[int, int, int]:
        if container is None:
            return _hex_to_rgb(default_hex)
        fill = container.find(f"{{{NS_A}}}solidFill")
        if fill is None:
            return _hex_to_rgb(default_hex)
        srgb = fill.find(f"{{{NS_A}}}srgbClr")
        if srgb is not None and "val" in srgb.attrib:
            rgb = _hex_to_rgb(srgb.attrib["val"])
            return self._apply_modifiers(rgb, srgb)
        sch = fill.find(f"{{{NS_A}}}schemeClr")
        if sch is not None and "val" in sch.attrib:
            key = sch.attrib["val"]
            mapped = self.clr_map.get(key, key)
            hex_val = self.theme_colors.get(mapped, default_hex)
            rgb = _hex_to_rgb(hex_val)
            return self._apply_modifiers(rgb, sch)
        return _hex_to_rgb(default_hex)

    @staticmethod
    def _apply_modifiers(rgb: tuple[int, int, int], color_el: ET.Element) -> tuple[int, int, int]:
        r, g, b = float(rgb[0]), float(rgb[1]), float(rgb[2])
        for mod in color_el:
            tag = mod.tag.split("}")[-1]
            try:
                val = int(mod.attrib.get("val", "100000")) / 100000.0
            except ValueError:
                continue
            match tag:
                case "tint":
                    r = r * val + 255.0 * (1.0 - val)
                    g = g * val + 255.0 * (1.0 - val)
                    b = b * val + 255.0 * (1.0 - val)
                case "shade":
                    r *= val
                    g *= val
                    b *= val
                case "lumMod":
                    r *= val
                    g *= val
                    b *= val
                case "lumOff":
                    r += 255.0 * val
                    g += 255.0 * val
                    b += 255.0 * val
                case _:
                    pass
        return (
            max(0, min(255, int(round(r)))),
            max(0, min(255, int(round(g)))),
            max(0, min(255, int(round(b)))),
        )


@dataclass(slots=True)
class SceneElement:
    """Resolved foreground element on a slide after slide->layout->master xfrm lookup."""

    kind: str  # sp | table | chart | pic
    xml_el: ET.Element
    box: CanvasBox
    ph_type: str
    ph_idx: int | None
    is_bare_txbox: bool
    is_footer: bool
    text_lines: list[str]
    table_rows: list[list[str]] = field(default_factory=list)
    min_font_pt: float = 16.0
    bg_rgb: tuple[int, int, int] = (255, 255, 255)


class XfrmChainResolver:
    """Resolves full <a:xfrm> inheritance chain slide -> slideLayout -> slideMaster."""

    def __init__(self, zf: zipfile.ZipFile) -> None:
        self.master_ph: dict[str, dict[tuple[str, int], CanvasBox]] = {}
        self.layout_ph: dict[str, dict[tuple[str, int], CanvasBox]] = {}
        self.layout_master: dict[str, str] = {}
        names = set(zf.namelist())
        for mp in sorted(n for n in names if re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", n)):
            slots = _collect_placeholders(zf.read(mp))
            self.master_ph[mp] = {k: v.box for k, v in slots.items() if v.box.cx > 0 and v.box.cy > 0}
        for lp in sorted(n for n in names if re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", n)):
            slots = _collect_placeholders(zf.read(lp))
            self.layout_ph[lp] = {k: v.box for k, v in slots.items() if v.box.cx > 0 and v.box.cy > 0}
            rels = _read_rels_map(zf, lp)
            self.layout_master[lp] = next((t for rt, t in rels.values() if rt == "slideMaster"), "")

    def resolve_box(self, elem: ET.Element, layout_part: str, ph_type: str, ph_idx: int | None) -> CanvasBox:
        direct = _extract_xfrm_box(elem)
        if direct is not None and direct.cx > 0 and direct.cy > 0:
            return direct
        lmap = self.layout_ph.get(layout_part, {})
        mmap = self.master_ph.get(self.layout_master.get(layout_part, ""), {})
        idx_val = ph_idx if ph_idx is not None else (0 if ph_type in {"title", "ctrTitle"} else 1)
        for table in (lmap, mmap):
            if (ph_type, idx_val) in table:
                return table[(ph_type, idx_val)]
            for (kt, ki), box in table.items():
                if ph_idx is not None and ki == ph_idx:
                    return box
            for (kt, _), box in table.items():
                if kt == ph_type:
                    return box
        return direct or CanvasBox(0, 0, 0, 0)


def _set_element_xfrm(elem: ET.Element, box: CanvasBox) -> None:
    """Write resolved CanvasBox coordinates back into <p:spPr>/<a:xfrm> or <p:xfrm>."""
    if elem.tag == qn("p", "graphicFrame"):
        xfrm = elem.find(f"{{{NS_P}}}xfrm")
        if xfrm is None:
            xfrm = ET.SubElement(elem, qn("p", "xfrm"))
    else:
        sp_pr = elem.find(f"{{{NS_P}}}spPr")
        if sp_pr is None:
            sp_pr = ET.SubElement(elem, qn("p", "spPr"))
        xfrm = sp_pr.find(f"{{{NS_A}}}xfrm")
        if xfrm is None:
            xfrm = ET.Element(qn("a", "xfrm"))
            sp_pr.insert(0, xfrm)
    off = xfrm.find(f"{{{NS_A}}}off")
    if off is None:
        off = ET.SubElement(xfrm, qn("a", "off"))
    ext = xfrm.find(f"{{{NS_A}}}ext")
    if ext is None:
        ext = ET.SubElement(xfrm, qn("a", "ext"))
    off.attrib["x"] = str(int(box.x))
    off.attrib["y"] = str(int(box.y))
    ext.attrib["cx"] = str(int(box.cx))
    ext.attrib["cy"] = str(int(box.cy))


class GeometryRepulsionSolver:
    """Clamps OOB shapes/footers and separates 2D AABB overlapping boxes cleanly within canvas."""

    @staticmethod
    def resolve_slide_geometry(
        elements: list[SceneElement],
        sld_cx: int,
        sld_cy: int,
    ) -> tuple[int, int]:
        """Returns (oob_fixes, overlap_fixes) applied directly to elements' XML."""
        margin_x = int(0.25 * EMU_PER_IN)
        margin_y = int(0.15 * EMU_PER_IN)
        oob_fixes = 0
        overlap_fixes = 0

        # 1. Clamp any OOB element (including footers!) strictly inside canvas
        for el in elements:
            b = el.box
            if b.cx <= 0 or b.cy <= 0:
                continue
            if b.x < 0 or b.y < 0 or b.right > sld_cx or b.bottom > sld_cy:
                clamped = b.clamped(sld_cx, sld_cy, margin=margin_y if el.is_footer else margin_x)
                el.box = clamped
                _set_element_xfrm(el.xml_el, clamped)
                oob_fixes += 1

        # 2. Iterative 2D AABB repulsion among foreground non-footer content boxes
        fg = [
            el
            for el in elements
            if not el.is_footer
            and el.box.cx > 0
            and el.box.cy > 0
            and el.box.area < int(sld_cx * sld_cy * 0.85)
        ]
        gap = int(0.14 * EMU_PER_IN)
        for _ in range(14):
            moved = False
            for i in range(len(fg)):
                for j in range(i + 1, len(fg)):
                    a, b = fg[i], fg[j]
                    if a.box.intersection_area(b.box) <= 0:
                        continue
                    ox = min(a.box.right, b.box.right) - max(a.box.x, b.box.x)
                    oy = min(a.box.bottom, b.box.bottom) - max(a.box.y, b.box.y)
                    # Prefer separating along smaller penetration axis
                    if oy <= ox:
                        top_el, bot_el = (a, b) if a.box.y <= b.box.y else (b, a)
                        new_y = top_el.box.bottom + gap
                        avail_h = (sld_cy - margin_y) - new_y
                        if avail_h >= int(1.0 * EMU_PER_IN):
                            new_cy = min(bot_el.box.cy, avail_h)
                            bot_el.box = CanvasBox(bot_el.box.x, new_y, bot_el.box.cx, new_cy)
                            _set_element_xfrm(bot_el.xml_el, bot_el.box)
                        else:
                            # Compress top_el slightly upward and place bot_el below
                            half_cut = (oy + gap) // 2 + 1
                            top_el.box = CanvasBox(
                                top_el.box.x,
                                top_el.box.y,
                                top_el.box.cx,
                                max(int(0.6 * EMU_PER_IN), top_el.box.cy - half_cut),
                            )
                            new_y2 = top_el.box.bottom + gap
                            bot_el.box = CanvasBox(
                                bot_el.box.x,
                                new_y2,
                                bot_el.box.cx,
                                max(int(0.6 * EMU_PER_IN), min(bot_el.box.cy, sld_cy - margin_y - new_y2)),
                            )
                            _set_element_xfrm(top_el.xml_el, top_el.box)
                            _set_element_xfrm(bot_el.xml_el, bot_el.box)
                    else:
                        left_el, right_el = (a, b) if a.box.x <= b.box.x else (b, a)
                        total_w = sld_cx - 2 * margin_x - gap
                        lw = max(int(2.2 * EMU_PER_IN), int(total_w * 0.45))
                        rw = max(int(2.2 * EMU_PER_IN), total_w - lw)
                        left_el.box = CanvasBox(margin_x, left_el.box.y, lw, left_el.box.cy)
                        right_el.box = CanvasBox(margin_x + lw + gap, right_el.box.y, rw, right_el.box.cy)
                        _set_element_xfrm(left_el.xml_el, left_el.box)
                        _set_element_xfrm(right_el.xml_el, right_el.box)
                    overlap_fixes += 1
                    moved = True
            if not moved:
                break

        return oob_fixes, overlap_fixes


class SlideVisualDensityAuditor:
    """Computes effective slide visual area occupancy, title quality, and chart/table WCAG 2.1 contrast."""

    _GENERIC_TITLE_RE = re.compile(
        r"^(?:introduction|background|method|methods|methodology|results|discussion|conclusion|conclusions|"
        r"summary|overview|abstract|appendix|references|slide\s*\d+|"
        r"引言|背景|研究背景|方法|实验|结果|实验结果|讨论|结论|总结|概述|附录|参考文献)$",
        re.IGNORECASE,
    )

    @classmethod
    def is_generic_stub_title(cls, title: str) -> bool:
        clean = re.sub(r"\s+", " ", (title or "").strip())
        if len(clean) < 4:
            return True
        return bool(cls._GENERIC_TITLE_RE.match(clean))

    @staticmethod
    def compute_area_occupancy(
        elements: list[SceneElement],
        sld_cx: int,
        sld_cy: int,
        est_height_fn: Any,
    ) -> float:
        """Compute union foreground area occupancy on a 60x34 canvas grid using rendered text footprints."""
        cols, rows = 60, 34
        grid = bytearray(cols * rows)
        cx_safe = max(1, sld_cx)
        cy_safe = max(1, sld_cy)

        for el in elements:
            if el.is_footer or el.box.cx <= 0 or el.box.cy <= 0:
                continue
            bx, by, bcx, bcy = el.box.x, el.box.y, el.box.cx, el.box.cy
            if el.kind == "sp":
                if not el.text_lines:
                    continue
                eff_pt = max(MIN_FONT_PT, el.min_font_pt)
                est_h = int(est_height_fn(el, eff_pt))
                bcy = min(bcy, max(int(0.32 * EMU_PER_IN), est_h + int(0.14 * EMU_PER_IN)))
            c0 = max(0, min(cols, int(bx * cols / cx_safe)))
            c1 = max(0, min(cols, int((bx + bcx) * cols / cx_safe + 0.999)))
            r0 = max(0, min(rows, int(by * rows / cy_safe)))
            r1 = max(0, min(rows, int((by + bcy) * rows / cy_safe + 0.999)))
            for rr in range(r0, r1):
                base = rr * cols
                for cc in range(c0, c1):
                    grid[base + cc] = 1
        return round(sum(grid) / float(cols * rows), 4)

    @staticmethod
    def _chart_bg_rgb(croot: ET.Element, theme: ThemeColorResolver, slide_bg: tuple[int, int, int]) -> tuple[int, int, int]:
        sp_pr = croot.find(f"{{{NS_C}}}spPr")
        if sp_pr is not None and sp_pr.find(f"{{{NS_A}}}solidFill") is not None:
            return theme.resolve_solid_fill(sp_pr, "FFFFFF")
        return slide_bg

    @classmethod
    def fix_chart_xml(
        cls,
        raw_xml: bytes,
        theme: ThemeColorResolver,
        slide_bg: tuple[int, int, int],
    ) -> tuple[bytes, bool]:
        try:
            croot = ET.fromstring(raw_xml)
        except ET.ParseError:
            return raw_xml, False
        dirty = False
        bg_rgb = cls._chart_bg_rgb(croot, theme, slide_bg)
        safe_hex = "1A202C" if relative_luminance(bg_rgb) >= 0.4 else "FFFFFF"
        for tag in ("rPr", "defRPr"):
            for rpr in croot.findall(f".//{{{NS_A}}}{tag}"):
                if "sz" in rpr.attrib:
                    try:
                        if int(rpr.attrib["sz"]) < 1300:
                            rpr.attrib["sz"] = "1300"
                            dirty = True
                    except ValueError:
                        pass
                sf = rpr.find(f"{{{NS_A}}}solidFill")
                if sf is not None:
                    fg = theme.resolve_solid_fill(rpr, safe_hex)
                    if wcag_contrast_ratio(fg, bg_rgb) < MIN_WCAG_BODY_CONTRAST:
                        for ch in list(sf):
                            sf.remove(ch)
                        ET.SubElement(sf, qn("a", "srgbClr"), {"val": safe_hex})
                        dirty = True
        if not dirty:
            return raw_xml, False
        return ET.tostring(croot, encoding="utf-8", xml_declaration=True), True

    @classmethod
    def audit_chart_xml(
        cls,
        raw_xml: bytes,
        theme: ThemeColorResolver,
        slide_bg: tuple[int, int, int],
    ) -> tuple[int, float, int]:
        """Return (contrast_violations, min_contrast_ratio, font_floor_violations) for one chart part."""
        try:
            croot = ET.fromstring(raw_xml)
        except ET.ParseError:
            return 0, 21.0, 0
        bg_rgb = cls._chart_bg_rgb(croot, theme, slide_bg)
        default_ink_hex = theme.theme_colors.get(theme.clr_map.get("tx1", "dk1"), "1A202C")
        min_cr = wcag_contrast_ratio(_hex_to_rgb(default_ink_hex), bg_rgb)
        c_viols = 0
        f_viols = 0
        for tag in ("rPr", "defRPr"):
            for rpr in croot.findall(f".//{{{NS_A}}}{tag}"):
                if "sz" in rpr.attrib:
                    try:
                        if int(rpr.attrib["sz"]) < 1300:
                            f_viols += 1
                    except ValueError:
                        pass
                sf = rpr.find(f"{{{NS_A}}}solidFill")
                if sf is not None:
                    fg = theme.resolve_solid_fill(rpr, default_ink_hex)
                    cr = wcag_contrast_ratio(fg, bg_rgb)
                    if cr < min_cr:
                        min_cr = cr
                    if cr < MIN_WCAG_BODY_CONTRAST:
                        c_viols += 1
        return c_viols, min_cr, f_viols


class OoxmlAuditEngine:
    """Independent ZIP XML auditor + deterministic autofix engine."""

    def inspect_and_fix(
        self,
        pptx_path: Path,
        baseline_snapshot: dict[str, Any] | None = None,
        blueprint: dict[str, Any] | None = None,
        autofix: bool = True,
    ) -> dict[str, Any]:
        if not pptx_path.is_file() or not zipfile.is_zipfile(pptx_path):
            return {
                "ok": False,
                "error": "invalid_or_missing_pptx",
                "metrics": {},
                "findings": [AuditFinding("A00_MISSING_PPTX", "error", None, "deck.pptx missing or corrupt").to_dict()],
            }

        keep_slides = self._extract_keep_slide_numbers(blueprint)
        if autofix:
            self._apply_autofix_pass(pptx_path, keep_slides, blueprint)

        report = self._run_readback_audit(pptx_path, baseline_snapshot, blueprint)
        report["python_pptx_roundtrip_ok"] = self._check_python_pptx_roundtrip(pptx_path)
        return report

    @staticmethod
    def _extract_keep_slide_numbers(blueprint: dict[str, Any] | None) -> set[int]:
        if not isinstance(blueprint, dict):
            return set()
        return {
            int(s["slide_number"])
            for s in (blueprint.get("slides") or [])
            if isinstance(s, dict) and str(s.get("action", "")).lower() == "keep" and s.get("slide_number")
        }

    def _parse_theme_from_zip(self, zf: zipfile.ZipFile) -> ThemeColorResolver:
        names = set(zf.namelist())
        tcolors: dict[str, str] = {}
        clr_map: dict[str, str] = {}
        tparts = sorted(n for n in names if n.startswith("ppt/theme/theme") and n.endswith(".xml"))
        if tparts:
            try:
                troot = ET.fromstring(zf.read(tparts[0]))
                scheme = troot.find(f".//{{{NS_A}}}clrScheme")
                if scheme is not None:
                    for ch in scheme:
                        tag = ch.tag.split("}")[-1]
                        srgb = ch.find(f"{{{NS_A}}}srgbClr")
                        sysc = ch.find(f"{{{NS_A}}}sysClr")
                        if srgb is not None and "val" in srgb.attrib:
                            tcolors[tag] = srgb.attrib["val"]
                        elif sysc is not None and "lastClr" in sysc.attrib:
                            tcolors[tag] = sysc.attrib["lastClr"]
            except ET.ParseError:
                pass
        mparts = sorted(n for n in names if re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", n))
        if mparts:
            try:
                mroot = ET.fromstring(zf.read(mparts[0]))
                cm = mroot.find(f"{{{NS_P}}}clrMap")
                if cm is not None:
                    clr_map = dict(cm.attrib)
            except ET.ParseError:
                pass
        return ThemeColorResolver(tcolors, clr_map)

    def _collect_scene_elements(
        self,
        slide_root: ET.Element,
        layout_part: str,
        resolver: XfrmChainResolver,
        theme: ThemeColorResolver,
        slide_bg_rgb: tuple[int, int, int],
    ) -> list[SceneElement]:
        out: list[SceneElement] = []
        sp_tree = slide_root.find(f"{{{NS_P}}}cSld/{{{NS_P}}}spTree")
        if sp_tree is None:
            return out

        for child in list(sp_tree):
            tag = child.tag
            if tag == qn("p", "sp"):
                nv = child.find(f"{{{NS_P}}}nvSpPr")
                cnv_sp = nv.find(f"{{{NS_P}}}cNvSpPr") if nv is not None else None
                nvpr = nv.find(f"{{{NS_P}}}nvPr") if nv is not None else None
                ph = nvpr.find(f"{{{NS_P}}}ph") if nvpr is not None else None
                ph_type = ph.attrib.get("type", "body") if ph is not None else ""
                ph_idx: int | None = None
                if ph is not None:
                    try:
                        ph_idx = int(ph.attrib.get("idx", "0" if ph_type in {"title", "ctrTitle"} else "1"))
                    except ValueError:
                        ph_idx = 0
                is_txbox = (cnv_sp is not None and cnv_sp.attrib.get("txBox") == "1" and ph is None)
                is_footer = ph_type in {"dt", "ftr", "sldNum"}
                lines = [
                    "".join(t.text or "" for t in p.findall(f".//{{{NS_A}}}t")).strip()
                    for p in child.findall(f".//{{{NS_A}}}p")
                ]
                lines = [ln for ln in lines if ln]
                if not lines and ph is None:
                    continue
                box = resolver.resolve_box(child, layout_part, ph_type, ph_idx)
                sp_pr = child.find(f"{{{NS_P}}}spPr")
                bg = theme.resolve_solid_fill(sp_pr, "FFFFFF") if (sp_pr is not None and sp_pr.find(f"{{{NS_A}}}solidFill") is not None) else slide_bg_rgb
                sizes = []
                for rpr in child.findall(f".//{{{NS_A}}}rPr"):
                    if "sz" in rpr.attrib:
                        try:
                            sizes.append(int(rpr.attrib["sz"]) / 100.0)
                        except ValueError:
                            pass
                out.append(
                    SceneElement(
                        kind="sp",
                        xml_el=child,
                        box=box,
                        ph_type=ph_type,
                        ph_idx=ph_idx,
                        is_bare_txbox=is_txbox and bool(lines) and not is_footer,
                        is_footer=is_footer,
                        text_lines=lines,
                        min_font_pt=min(sizes) if sizes else 16.0,
                        bg_rgb=bg,
                    )
                )
            elif tag == qn("p", "graphicFrame"):
                box = resolver.resolve_box(child, layout_part, "obj", None)
                tbl = child.find(f".//{{{NS_A}}}tbl")
                if tbl is not None:
                    trows: list[list[str]] = []
                    for tr in tbl.findall(f"{{{NS_A}}}tr"):
                        row_vals = [
                            " ".join("".join(t.text or "" for t in p.findall(f".//{{{NS_A}}}t")).strip() for p in tc.findall(f".//{{{NS_A}}}p")).strip()
                            for tc in tr.findall(f"{{{NS_A}}}tc")
                        ]
                        if any(row_vals):
                            trows.append(row_vals)
                    out.append(
                        SceneElement(
                            kind="table",
                            xml_el=child,
                            box=box,
                            ph_type="tbl",
                            ph_idx=None,
                            is_bare_txbox=False,
                            is_footer=False,
                            text_lines=[],
                            table_rows=trows,
                            bg_rgb=slide_bg_rgb,
                        )
                    )
                else:
                    out.append(
                        SceneElement(
                            kind="chart",
                            xml_el=child,
                            box=box,
                            ph_type="chart",
                            ph_idx=None,
                            is_bare_txbox=False,
                            is_footer=False,
                            text_lines=["[Native Chart]"],
                            bg_rgb=slide_bg_rgb,
                        )
                    )
            elif tag == qn("p", "pic"):
                box = resolver.resolve_box(child, layout_part, "pic", None)
                out.append(
                    SceneElement(
                        kind="pic",
                        xml_el=child,
                        box=box,
                        ph_type="pic",
                        ph_idx=None,
                        is_bare_txbox=False,
                        is_footer=False,
                        text_lines=["[Embedded Image]"],
                        bg_rgb=slide_bg_rgb,
                    )
                )
        return out

    def _resolve_slide_bg(self, slide_root: ET.Element, theme: ThemeColorResolver) -> tuple[int, int, int]:
        bg_pr = slide_root.find(f"{{{NS_P}}}cSld/{{{NS_P}}}bg/{{{NS_P}}}bgPr")
        if bg_pr is not None:
            return theme.resolve_solid_fill(bg_pr, theme.theme_colors.get("lt1", "FFFFFF"))
        return theme.resolve_solid_fill(None, theme.theme_colors.get(theme.clr_map.get("bg1", "lt1"), "FFFFFF"))

    @staticmethod
    def _extract_qa_tail(note: str) -> str:
        m = re.search(r"(?:Q&A\s*defense\s*:|答辩预案\s*：)\s*(.+)$", note or "", re.I | re.DOTALL)
        if not m:
            return ""
        tail = re.sub(r"\s+", " ", m.group(1)).strip()
        return tail.lower() if len(tail) >= 18 else ""

    @staticmethod
    def _is_mid_sentence_note(note: str) -> bool:
        s = (note or "").strip()
        if not s:
            return False
        if re.search(r"[.!?。！？]$", s):
            return False
        return bool(
            re.search(
                r"\b(?:in|of|the|a|an|to|for|with|and|or|from|at|by|on|as|that|which|before|after|under|via)\s*$",
                s,
                re.I,
            )
            or has_mid_word_truncation(s)
        )

    @staticmethod
    def _repair_truncated_line(text: str) -> str:
        s = (text or "").strip()
        if not s or not has_mid_word_truncation(s):
            return s
        # Strip unclosed trailing bracket segment (e.g. "（Fig." or "（合成演")
        s = re.sub(r"[\(\[（【][^\)\]）】]*$", "", s).strip()
        # Strip abrupt trailing ellipsis after alphanumeric/CJK char
        s = re.sub(r"(?:\.\.\.|…)+\s*$", "", s).strip()
        s = s.rstrip(",;:，；：-—")
        return s

    def _apply_autofix_pass(
        self,
        pptx_path: Path,
        keep_slides: set[int],
        blueprint: dict[str, Any] | None,
    ) -> None:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            parts = {n: zf.read(n) for n in zf.namelist()}
            resolver = XfrmChainResolver(zf)
            theme = self._parse_theme_from_zip(zf)
            pres_rels = _read_rels_map(zf, "ppt/presentation.xml")

            pres_root = ET.fromstring(parts["ppt/presentation.xml"])
            pres_dirty = False
            sld_sz = pres_root.find(f"{{{NS_P}}}sldSz")
            sld_cx = int(sld_sz.attrib.get("cx", str(WIDE_CX))) if sld_sz is not None else WIDE_CX
            sld_cy = int(sld_sz.attrib.get("cy", str(WIDE_CY))) if sld_sz is not None else WIDE_CY
            if sld_sz is not None and sld_sz.attrib.get("type") == "screen4x3" and sld_cx / max(sld_cy, 1) >= 1.5:
                del sld_sz.attrib["type"]
                pres_dirty = True

            sld_id_lst = pres_root.find(f"{{{NS_P}}}sldIdLst")
            sld_ids = list(sld_id_lst.findall(f"{{{NS_P}}}sldId")) if sld_id_lst is not None else []
            seen_notes: set[str] = set()
            seen_qa_tails: set[str] = set()

            for seq, sld_id in enumerate(sld_ids, start=1):
                rid = sld_id.attrib.get(qn("r", "id"), "")
                spart = pres_rels.get(rid, ("", ""))[1]
                if not spart or spart not in parts:
                    continue
                if seq in keep_slides:
                    continue
                sroot = ET.fromstring(parts[spart])
                srels = _read_rels_map(zf, spart)
                lpart = next((t for rt, t in srels.values() if rt == "slideLayout"), "")
                slide_bg = self._resolve_slide_bg(sroot, theme)
                elems = self._collect_scene_elements(sroot, lpart, resolver, theme, slide_bg)

                dirty = False
                # Fix 1: Eliminate bare body txBox by binding to <p:ph type="body"/>
                next_ph_idx = 10
                for el in elems:
                    if el.is_bare_txbox:
                        nv = el.xml_el.find(f"{{{NS_P}}}nvSpPr")
                        if nv is not None:
                            cnv_sp = nv.find(f"{{{NS_P}}}cNvSpPr")
                            if cnv_sp is not None and "txBox" in cnv_sp.attrib:
                                del cnv_sp.attrib["txBox"]
                            nvpr = nv.find(f"{{{NS_P}}}nvPr")
                            if nvpr is None:
                                nvpr = ET.SubElement(nv, qn("p", "nvPr"))
                            if nvpr.find(f"{{{NS_P}}}ph") is None:
                                ET.SubElement(nvpr, qn("p", "ph"), {"type": "body", "idx": str(next_ph_idx)})
                                next_ph_idx += 1
                            dirty = True

                # Fix 2: OOB clamping & 2D AABB repulsion
                oob_f, ov_f = GeometryRepulsionSolver.resolve_slide_geometry(elems, sld_cx, sld_cy)
                if oob_f > 0 or ov_f > 0:
                    dirty = True

                # Fix 3: Font floor >= 13 pt, deterministic A06 text-wrap overflow remediation, and WCAG >= 4.5:1 contrast
                for el in elems:
                    if el.kind == "sp" and not el.is_footer:
                        if self._fix_text_and_contrast(el, theme, elems, sld_cy):
                            dirty = True
                    elif el.kind == "table":
                        if self._fix_table_contrast_and_font(el.xml_el, theme):
                            dirty = True

                # Fix 3b: Chart XML label/title WCAG >= 4.5:1 contrast & >= 13 pt font floor
                for rtype, cpart in srels.values():
                    if rtype == "chart" and cpart in parts:
                        fixed_chart, c_dirty = SlideVisualDensityAuditor.fix_chart_xml(parts[cpart], theme, slide_bg)
                        if c_dirty:
                            parts[cpart] = fixed_chart

                # Fix 3c: Visual density occupancy guard (step down oversized body fonts if occupancy > 0.72)
                occ_now = SlideVisualDensityAuditor.compute_area_occupancy(
                    elems, sld_cx, sld_cy, self._estimate_element_height
                )
                if occ_now > MAX_SLIDE_AREA_OCCUPANCY:
                    for el in elems:
                        if el.kind == "sp" and not el.is_footer and el.ph_type not in {"title", "ctrTitle"}:
                            for rpr in el.xml_el.findall(f".//{{{NS_A}}}rPr"):
                                try:
                                    cur_s = int(rpr.attrib.get("sz", "1600"))
                                except ValueError:
                                    cur_s = 1600
                                if cur_s > 1300:
                                    rpr.attrib["sz"] = "1300"
                                    el.min_font_pt = MIN_FONT_PT
                                    dirty = True

                if dirty:
                    parts[spart] = ET.tostring(sroot, encoding="utf-8", xml_declaration=True)

                # Fix 4: Notes uniqueness, complete-sentence ending, and distinct Q&A tails
                npart = next((t for rt, t in srels.values() if rt == "notesSlide"), "")
                if npart and npart in parts:
                    nroot = ET.fromstring(parts[npart])
                    ntext = self._read_notes_root_text(nroot)
                    body_lines = [ln for el in elems if el.kind == "sp" and not el.is_footer and el.ph_type not in {"title", "ctrTitle"} for ln in el.text_lines]
                    body_txt = "\n".join(body_lines)
                    title_txt = next((el.text_lines[0] for el in elems if el.ph_type in {"title", "ctrTitle"} and el.text_lines), f"Slide {seq}")
                    qa_tail = self._extract_qa_tail(ntext)
                    qa_dup = bool(qa_tail and qa_tail in seen_qa_tails)
                    mid_cut = self._is_mid_sentence_note(ntext)
                    if (
                        not ntext.strip()
                        or ntext.strip() in seen_notes
                        or NotesSynthesizer.is_too_similar_to_body(ntext, body_txt, body_lines)
                    ):
                        full_title = NotesSynthesizer._clean_phrase(title_txt)
                        is_zh_note = bool(re.search(r"[\u4e00-\u9fff]", full_title + body_txt))
                        clean_t = NotesSynthesizer._strip_draft_tags(full_title)
                        if is_zh_note:
                            fresh_note = f"【预计 45 秒】第 {seq} 页讲解重点：结合原文证据阐释“{clean_t}”的核心量化依据。答辩预案：针对第 {seq} 页主张，可直接对照页级溯源表与原始实验数据作答。"
                        else:
                            fresh_note = f"[~45s] Slide {seq} talking point: Explain the verified evidence behind {clean_t}. Q&A defense: For Slide {seq} claims, cite the matched evidence locator and unrounded measurements."
                        if fresh_note in seen_notes:
                            fresh_note = f"{fresh_note} (Slide {seq}.)"
                        self._replace_notes_text(nroot, fresh_note)
                        parts[npart] = ET.tostring(nroot, encoding="utf-8", xml_declaration=True)
                        seen_notes.add(fresh_note)
                        new_tail = self._extract_qa_tail(fresh_note)
                        if new_tail:
                            seen_qa_tails.add(new_tail)
                    elif qa_dup or mid_cut:
                        is_zh_note = bool(re.search(r"[\u4e00-\u9fff]", ntext))
                        base_part = re.split(r"(?:Q&A\s*defense\s*:|答辩预案\s*：)", ntext, maxsplit=1, flags=re.I)[0].strip()
                        base_part = NotesSynthesizer._clean_complete_sentence(base_part, is_zh_note)
                        clean_t = NotesSynthesizer._strip_draft_tags(NotesSynthesizer._clean_phrase(title_txt))
                        if is_zh_note:
                            uniq_qa = f"针对第 {seq} 页“{clean_t[:22]}”，可回溯对应页级证据编号与实测记录回应评审追问。"
                            repaired = f"{base_part} 答辩预案：{uniq_qa}"
                        else:
                            uniq_qa = f"For Slide {seq} ({clean_t[:36]}), reference the matched provenance locator and exact unrounded figures."
                            repaired = f"{base_part} Q&A defense: {uniq_qa}"
                        self._replace_notes_text(nroot, repaired)
                        parts[npart] = ET.tostring(nroot, encoding="utf-8", xml_declaration=True)
                        seen_notes.add(repaired)
                        new_tail = self._extract_qa_tail(repaired)
                        if new_tail:
                            seen_qa_tails.add(new_tail)
                    else:
                        seen_notes.add(ntext.strip())
                        if qa_tail:
                            seen_qa_tails.add(qa_tail)

            if pres_dirty:
                parts["ppt/presentation.xml"] = ET.tostring(pres_root, encoding="utf-8", xml_declaration=True)

        with zipfile.ZipFile(pptx_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for name, raw in parts.items():
                zout.writestr(name, raw)

    @staticmethod
    def _estimate_element_height(el: SceneElement, font_pt: float) -> int:
        if not el.text_lines or el.box.cx <= 0:
            return 0
        if el.ph_type in {"title", "ctrTitle"}:
            lines = sum(TextFitCalculator.estimate_lines(t, el.box.cx, font_pt) for t in el.text_lines)
            return int(lines * font_pt * 1.25 * 12700)
        return TextFitCalculator.estimate_bullets_height(el.text_lines, el.box.cx, font_pt)

    def _fix_text_and_contrast(
        self,
        el: SceneElement,
        theme: ThemeColorResolver,
        all_elems: list[SceneElement],
        sld_cy: int,
    ) -> bool:
        dirty = False
        bg_lum = relative_luminance(el.bg_rgb)
        safe_hex = "1A202C" if bg_lum >= 0.4 else "FFFFFF"

        # 0. Deterministic A12_TEXT_TRUNCATION repair on <a:p> paragraphs (unclosed brackets / mid-word ellipsis)
        repaired_lines: list[str] = []
        any_trunc_fixed = False
        for p_el in el.xml_el.findall(f".//{{{NS_A}}}p"):
            t_nodes = p_el.findall(f".//{{{NS_A}}}t")
            p_txt = "".join(t.text or "" for t in t_nodes).strip()
            if not p_txt:
                continue
            if has_mid_word_truncation(p_txt):
                fixed_p = self._repair_truncated_line(p_txt)
                if fixed_p and fixed_p != p_txt and t_nodes:
                    t_nodes[0].text = fixed_p
                    for extra_t in t_nodes[1:]:
                        extra_t.text = ""
                    repaired_lines.append(fixed_p)
                    any_trunc_fixed = True
                    dirty = True
                    continue
            repaired_lines.append(p_txt)
        if any_trunc_fixed:
            el.text_lines = repaired_lines

        # 1. Deterministic A06_TEXT_OVERFLOW remediation: font step-down (>=13 pt) + safe box height expansion
        stepdown_sz: int | None = None
        if el.text_lines and el.box.cx > 0 and el.box.cy > 0:
            cur_pt = max(MIN_FONT_PT, el.min_font_pt)
            est_h = self._estimate_element_height(el, cur_pt)
            if est_h > el.box.cy * 1.02:
                ladder = (22.0, 20.0, 18.0, 16.0, 15.0, 14.0, 13.0)
                chosen_pt = MIN_FONT_PT
                for cand in ladder:
                    if cand <= cur_pt and self._estimate_element_height(el, cand) <= el.box.cy * 1.02:
                        chosen_pt = cand
                        break
                stepdown_sz = int(chosen_pt * 100)
                el.min_font_pt = chosen_pt

                # If still overflowing even at 13 pt, safely expand height without overlapping lower elements or footer margin
                need_h = self._estimate_element_height(el, chosen_pt)
                if need_h > el.box.cy * 1.02:
                    margin_bot = int(0.32 * EMU_PER_IN)
                    gap = int(0.12 * EMU_PER_IN)
                    max_bottom = sld_cy - margin_bot
                    for other in all_elems:
                        if other is el or other.box.cx <= 0 or other.box.cy <= 0:
                            continue
                        horiz_overlap = min(el.box.right, other.box.right) > max(el.box.x, other.box.x)
                        if horiz_overlap and other.box.y >= el.box.y:
                            max_bottom = min(max_bottom, other.box.y - gap)
                    avail_h = max_bottom - el.box.y
                    if avail_h > el.box.cy:
                        new_cy = min(avail_h, int(need_h * 1.05))
                        el.box = CanvasBox(el.box.x, el.box.y, el.box.cx, new_cy)
                        _set_element_xfrm(el.xml_el, el.box)
                        dirty = True

        # Ensure every <a:r> carries <a:rPr> when applying font stepdown
        if stepdown_sz is not None:
            for r_el in el.xml_el.findall(f".//{{{NS_A}}}r"):
                rpr = r_el.find(f"{{{NS_A}}}rPr")
                if rpr is None:
                    rpr = ET.Element(qn("a", "rPr"), {"lang": "zh-CN", "sz": str(stepdown_sz)})
                    r_el.insert(0, rpr)
                    dirty = True
                else:
                    try:
                        cur_sz = int(rpr.attrib.get("sz", str(stepdown_sz + 100)))
                    except ValueError:
                        cur_sz = stepdown_sz + 100
                    if cur_sz > stepdown_sz:
                        rpr.attrib["sz"] = str(stepdown_sz)
                        dirty = True

        for rpr in el.xml_el.findall(f".//{{{NS_A}}}rPr"):
            # Enforce font floor >= 13 pt
            if "sz" in rpr.attrib:
                try:
                    cur_sz = int(rpr.attrib["sz"])
                    if cur_sz < 1300:
                        rpr.attrib["sz"] = "1300"
                        dirty = True
                except ValueError:
                    pass
            # Enforce WCAG 2.1 contrast on explicit solidFill
            sf = rpr.find(f"{{{NS_A}}}solidFill")
            if sf is not None:
                fg_rgb = theme.resolve_solid_fill(rpr, safe_hex)
                is_large = (int(rpr.attrib.get("sz", "1600")) >= 1800 and rpr.attrib.get("b") == "1")
                min_cr = 3.0 if is_large else 4.5
                if wcag_contrast_ratio(fg_rgb, el.bg_rgb) < min_cr:
                    for ch in list(sf):
                        sf.remove(ch)
                    ET.SubElement(sf, qn("a", "srgbClr"), {"val": safe_hex})
                    dirty = True
        return dirty

    def _fix_table_contrast_and_font(self, gf_el: ET.Element, theme: ThemeColorResolver) -> bool:
        dirty = False
        for tc in gf_el.findall(f".//{{{NS_A}}}tc"):
            tc_pr = tc.find(f"{{{NS_A}}}tcPr")
            cell_bg = theme.resolve_solid_fill(tc_pr, "FFFFFF")
            safe_hex = "1A202C" if relative_luminance(cell_bg) >= 0.4 else "FFFFFF"
            for rpr in tc.findall(f".//{{{NS_A}}}rPr"):
                if "sz" in rpr.attrib:
                    try:
                        if int(rpr.attrib["sz"]) < 1300:
                            rpr.attrib["sz"] = "1300"
                            dirty = True
                    except ValueError:
                        pass
                sf = rpr.find(f"{{{NS_A}}}solidFill")
                if sf is not None:
                    fg = theme.resolve_solid_fill(rpr, safe_hex)
                    if wcag_contrast_ratio(fg, cell_bg) < 4.5:
                        for ch in list(sf):
                            sf.remove(ch)
                        ET.SubElement(sf, qn("a", "srgbClr"), {"val": safe_hex})
                        dirty = True
        return dirty

    @staticmethod
    def _read_notes_root_text(nroot: ET.Element) -> str:
        chunks: list[str] = []
        for sp in nroot.findall(f".//{{{NS_P}}}sp"):
            ph = sp.find(f"{{{NS_P}}}nvSpPr/{{{NS_P}}}nvPr/{{{NS_P}}}ph")
            if ph is not None and ph.attrib.get("type") in {"sldImg", "sldNum", "hdr", "ftr", "dt"}:
                continue
            for p in sp.findall(f".//{{{NS_A}}}p"):
                txt = "".join(t.text or "" for t in p.findall(f".//{{{NS_A}}}t")).strip()
                if txt:
                    chunks.append(txt)
        return "\n".join(chunks)

    @staticmethod
    def _replace_notes_text(nroot: ET.Element, new_text: str) -> None:
        for sp in nroot.findall(f".//{{{NS_P}}}sp"):
            ph = sp.find(f"{{{NS_P}}}nvSpPr/{{{NS_P}}}nvPr/{{{NS_P}}}ph")
            if ph is not None and ph.attrib.get("type") in {"sldImg", "sldNum", "hdr", "ftr", "dt"}:
                continue
            tx = sp.find(f"{{{NS_P}}}txBody")
            if tx is None:
                continue
            for p in list(tx.findall(f"{{{NS_A}}}p")):
                tx.remove(p)
            p = ET.SubElement(tx, qn("a", "p"))
            r = ET.SubElement(p, qn("a", "r"))
            ET.SubElement(r, qn("a", "rPr"), {"lang": "zh-CN", "sz": "1200"})
            t = ET.SubElement(r, qn("a", "t"))
            t.text = new_text
            return

    def _run_readback_audit(
        self,
        pptx_path: Path,
        baseline_snapshot: dict[str, Any] | None,
        blueprint: dict[str, Any] | None,
    ) -> dict[str, Any]:
        findings: list[AuditFinding] = []
        metrics: dict[str, Any] = {
            "slide_count": 0,
            "blank_slides": 0,
            "bare_txbox": 0,
            "screen4x3_conflict": 0,
            "footer_oob": 0,
            "canvas_oob": 0,
            "aabb_overlaps": 0,
            "text_overflows": 0,
            "font_floor_violations": 0,
            "wcag_violations": 0,
            "table_contrast_violations": 0,
            "chart_contrast_violations": 0,
            "min_wcag_contrast_ratio": 21.0,
            "dup_notes": 0,
            "notes_body_copy_violations": 0,
            "native_tables": 0,
            "native_charts": 0,
            "embedded_images": 0,
            "missing_media": 0,
            "ph_bound_shapes": 0,
            "total_text_shapes": 0,
            "untouched_drift": 0,
            "max_bullets_on_slide": 0,
            "max_words_on_slide": 0,
            "max_slide_area_occupancy": 0.0,
            "bullet_density_violations": 0,
            "word_density_violations": 0,
            "occupancy_violations": 0,
            "truncation_violations": 0,
            "generic_title_warnings": 0,
            "visual_density_ok": True,
        }
        bp_by_num: dict[int, dict[str, Any]] = {}
        if isinstance(blueprint, dict):
            for bs in blueprint.get("slides") or []:
                if isinstance(bs, dict) and bs.get("slide_number"):
                    bp_by_num[int(bs["slide_number"])] = bs

        with zipfile.ZipFile(pptx_path, "r") as zf:
            names_set = set(zf.namelist())
            resolver = XfrmChainResolver(zf)
            theme = self._parse_theme_from_zip(zf)
            default_ink_rgb = _hex_to_rgb(theme.theme_colors.get(theme.clr_map.get("tx1", "dk1"), "1A202C"))
            pres_rels = _read_rels_map(zf, "ppt/presentation.xml")
            pres_root = ET.fromstring(zf.read("ppt/presentation.xml"))
            sld_sz = pres_root.find(f"{{{NS_P}}}sldSz")
            sld_cx = int(sld_sz.attrib.get("cx", str(WIDE_CX))) if sld_sz is not None else WIDE_CX
            sld_cy = int(sld_sz.attrib.get("cy", str(WIDE_CY))) if sld_sz is not None else WIDE_CY

            if sld_sz is not None and sld_sz.attrib.get("type") == "screen4x3" and sld_cx / max(sld_cy, 1) >= 1.5:
                metrics["screen4x3_conflict"] = 1
                findings.append(AuditFinding("A03_SCREEN4X3_CONFLICT", "error", None, "16:9 sldSz retains conflicting type='screen4x3'"))

            sld_id_lst = pres_root.find(f"{{{NS_P}}}sldIdLst")
            sld_ids = list(sld_id_lst.findall(f"{{{NS_P}}}sldId")) if sld_id_lst is not None else []
            metrics["slide_count"] = len(sld_ids)

            seen_notes: set[str] = set()
            seen_qa_tails: set[str] = set()
            for seq, sld_id in enumerate(sld_ids, start=1):
                rid = sld_id.attrib.get(qn("r", "id"), "")
                spart = pres_rels.get(rid, ("", ""))[1]
                if not spart or spart not in names_set:
                    metrics["blank_slides"] += 1
                    findings.append(AuditFinding("A01_MISSING_SLIDE_PART", "error", seq, f"Missing slide part {spart}"))
                    continue

                sroot = ET.fromstring(zf.read(spart))
                srels = _read_rels_map(zf, spart)
                lpart = next((t for rt, t in srels.values() if rt == "slideLayout"), "")
                slide_bg = self._resolve_slide_bg(sroot, theme)
                elems = self._collect_scene_elements(sroot, lpart, resolver, theme, slide_bg)

                # Verify embedded image relationships exist inside ZIP archive
                for blip in sroot.findall(f".//{{{NS_A}}}blip"):
                    embed_rid = blip.attrib.get(qn("r", "embed"), "")
                    if embed_rid:
                        tgt = srels.get(embed_rid, ("", ""))[1]
                        if not tgt or tgt not in names_set:
                            metrics["missing_media"] += 1
                            findings.append(AuditFinding("A08_MISSING_MEDIA", "error", seq, f"Missing embedded media {embed_rid}"))

                non_footer = [e for e in elems if not e.is_footer]
                if not non_footer:
                    metrics["blank_slides"] += 1
                    findings.append(AuditFinding("A01_BLANK_SLIDE", "error", seq, "Slide has zero visible content elements"))

                slide_title_lines: list[str] = []
                slide_body_lines: list[str] = []

                for el in elems:
                    if el.kind == "table":
                        metrics["native_tables"] += 1
                        # Audit every table header and body cell WCAG 2.1 >= 4.5:1 contrast & >= 13 pt floor
                        for tc in el.xml_el.findall(f".//{{{NS_A}}}tc"):
                            tc_pr = tc.find(f"{{{NS_A}}}tcPr")
                            cell_bg = theme.resolve_solid_fill(tc_pr, "FFFFFF")
                            rprs = tc.findall(f".//{{{NS_A}}}rPr")
                            if not rprs:
                                cell_cr = wcag_contrast_ratio(default_ink_rgb, cell_bg)
                                metrics["min_wcag_contrast_ratio"] = min(metrics["min_wcag_contrast_ratio"], cell_cr)
                                if cell_cr < MIN_WCAG_BODY_CONTRAST:
                                    metrics["table_contrast_violations"] += 1
                                    metrics["wcag_violations"] += 1
                                    findings.append(AuditFinding("A07_TABLE_WCAG_CONTRAST", "error", seq, f"Table cell WCAG contrast {cell_cr:.2f} < 4.5:1"))
                            for rpr in rprs:
                                if "sz" in rpr.attrib:
                                    try:
                                        if int(rpr.attrib["sz"]) < 1300:
                                            metrics["font_floor_violations"] += 1
                                            findings.append(AuditFinding("A06_TABLE_FONT_FLOOR", "error", seq, "Table cell font < 13pt"))
                                    except ValueError:
                                        pass
                                fg = theme.resolve_solid_fill(rpr, theme.theme_colors.get(theme.clr_map.get("tx1", "dk1"), "1A202C"))
                                cell_cr = wcag_contrast_ratio(fg, cell_bg)
                                metrics["min_wcag_contrast_ratio"] = min(metrics["min_wcag_contrast_ratio"], cell_cr)
                                if cell_cr < MIN_WCAG_BODY_CONTRAST:
                                    metrics["table_contrast_violations"] += 1
                                    metrics["wcag_violations"] += 1
                                    findings.append(AuditFinding("A07_TABLE_WCAG_CONTRAST", "error", seq, f"Table cell WCAG contrast {cell_cr:.2f} < 4.5:1"))
                    elif el.kind == "chart":
                        metrics["native_charts"] += 1
                    elif el.kind == "pic":
                        metrics["embedded_images"] += 1
                    if el.is_bare_txbox:
                        metrics["bare_txbox"] += 1
                        findings.append(AuditFinding("A02_BARE_TXBOX", "error", seq, "Bare body txBox='1' without <p:ph> binding"))
                    if el.box.cx > 0 and el.box.cy > 0:
                        if el.box.x < 0 or el.box.y < 0 or el.box.right > sld_cx or el.box.bottom > sld_cy:
                            if el.is_footer:
                                metrics["footer_oob"] += 1
                                findings.append(AuditFinding("A04_FOOTER_OOB", "error", seq, f"Footer box out of canvas bounds: {el.box.to_dict()}"))
                            else:
                                metrics["canvas_oob"] += 1
                                findings.append(AuditFinding("A04_CANVAS_OOB", "error", seq, f"Shape box out of canvas bounds: {el.box.to_dict()}"))
                    if el.kind == "sp" and not el.is_footer:
                        metrics["total_text_shapes"] += 1
                        if not el.is_bare_txbox:
                            metrics["ph_bound_shapes"] += 1
                        if el.ph_type in {"title", "ctrTitle"}:
                            slide_title_lines.extend(el.text_lines)
                        else:
                            slide_body_lines.extend(el.text_lines)
                        if el.min_font_pt < MIN_FONT_PT - 0.1:
                            metrics["font_floor_violations"] += 1
                            findings.append(AuditFinding("A06_FONT_FLOOR", "error", seq, f"Font size {el.min_font_pt:.1f}pt < 13pt"))
                        if el.text_lines and el.box.cx > 0 and el.box.cy > 0:
                            est_h = self._estimate_element_height(el, max(MIN_FONT_PT, el.min_font_pt))
                            if est_h > el.box.cy * 1.15:
                                metrics["text_overflows"] += 1
                                findings.append(AuditFinding("A06_TEXT_OVERFLOW", "warning", seq, f"Estimated text height exceeds placeholder ({est_h} > {el.box.cy})"))
                        rprs_sp = el.xml_el.findall(f".//{{{NS_A}}}rPr")
                        checked_any_rpr = False
                        for rpr in rprs_sp:
                            if rpr.find(f"{{{NS_A}}}solidFill") is not None:
                                checked_any_rpr = True
                                fg = theme.resolve_solid_fill(rpr, "1A202C")
                                is_large = (int(rpr.attrib.get("sz", "1600")) >= 1800 and rpr.attrib.get("b") == "1")
                                min_cr = MIN_WCAG_LARGE_CONTRAST if is_large else MIN_WCAG_BODY_CONTRAST
                                cr = wcag_contrast_ratio(fg, el.bg_rgb)
                                metrics["min_wcag_contrast_ratio"] = min(metrics["min_wcag_contrast_ratio"], cr)
                                if cr < min_cr:
                                    metrics["wcag_violations"] += 1
                                    findings.append(AuditFinding("A07_WCAG_CONTRAST", "error", seq, f"WCAG contrast {cr:.2f} < {min_cr}:1"))
                        if not checked_any_rpr and el.text_lines:
                            cr_def = wcag_contrast_ratio(default_ink_rgb, el.bg_rgb)
                            metrics["min_wcag_contrast_ratio"] = min(metrics["min_wcag_contrast_ratio"], cr_def)
                            if cr_def < MIN_WCAG_BODY_CONTRAST:
                                metrics["wcag_violations"] += 1
                                findings.append(AuditFinding("A07_WCAG_CONTRAST", "error", seq, f"Inherited text WCAG contrast {cr_def:.2f} < 4.5:1"))

                # Audit linked chart XML parts for WCAG >= 4.5:1 contrast & >= 13 pt font floor
                for rtype, cpart in srels.values():
                    if rtype == "chart" and cpart in names_set:
                        c_viols, c_min_cr, c_fviols = SlideVisualDensityAuditor.audit_chart_xml(
                            zf.read(cpart), theme, slide_bg
                        )
                        metrics["min_wcag_contrast_ratio"] = min(metrics["min_wcag_contrast_ratio"], c_min_cr)
                        if c_viols > 0:
                            metrics["chart_contrast_violations"] += c_viols
                            metrics["wcag_violations"] += c_viols
                            findings.append(AuditFinding("A07_CHART_WCAG_CONTRAST", "error", seq, f"Chart label/title WCAG contrast {c_min_cr:.2f} < 4.5:1"))
                        if c_fviols > 0:
                            metrics["font_floor_violations"] += c_fviols
                            findings.append(AuditFinding("A06_CHART_FONT_FLOOR", "error", seq, f"Chart label font < 13pt ({c_fviols} runs)"))

                # Per-slide Visual Density & Assertion-Evidence Gate
                bp_meta = bp_by_num.get(seq, {})
                is_keep_sl = str(bp_meta.get("action") or "").lower() == "keep"
                is_cover_sl = str(bp_meta.get("role") or "").lower() in {"title_hook", "title", "cover"}
                bullet_cap = MAX_BULLETS_PER_SLIDE
                b_cnt = len(slide_body_lines)
                w_cnt = weighted_word_count(" ".join([*slide_title_lines, *slide_body_lines]))
                occ_ratio = SlideVisualDensityAuditor.compute_area_occupancy(
                    elems, sld_cx, sld_cy, self._estimate_element_height
                )
                metrics["max_bullets_on_slide"] = max(metrics["max_bullets_on_slide"], b_cnt)
                metrics["max_words_on_slide"] = max(metrics["max_words_on_slide"], w_cnt)
                metrics["max_slide_area_occupancy"] = max(metrics["max_slide_area_occupancy"], occ_ratio)

                if not is_keep_sl:
                    if b_cnt > bullet_cap:
                        metrics["bullet_density_violations"] += 1
                        findings.append(AuditFinding("A10_BULLET_DENSITY", "warning", seq, f"Bullet count {b_cnt} > {bullet_cap}"))
                    if w_cnt > MAX_WORDS_PER_SLIDE:
                        metrics["word_density_violations"] += 1
                        findings.append(AuditFinding("A10_WORD_DENSITY", "warning", seq, f"Weighted slide words {w_cnt} > {MAX_WORDS_PER_SLIDE}"))
                    if occ_ratio > MAX_SLIDE_AREA_OCCUPANCY:
                        metrics["occupancy_violations"] += 1
                        findings.append(AuditFinding("A10_AREA_OCCUPANCY", "warning", seq, f"Slide area occupancy {occ_ratio:.2f} > {MAX_SLIDE_AREA_OCCUPANCY:.2f}"))
                    for line_chk in [*slide_title_lines, *slide_body_lines]:
                        if has_mid_word_truncation(line_chk):
                            metrics["truncation_violations"] += 1
                            findings.append(AuditFinding("A12_TEXT_TRUNCATION", "warning", seq, f"Abrupt mid-word/ellipsis truncation detected: {line_chk[-24:]}"))
                    title_joined = " ".join(slide_title_lines).strip()
                    if not is_cover_sl and title_joined and SlideVisualDensityAuditor.is_generic_stub_title(title_joined):
                        metrics["generic_title_warnings"] += 1
                        findings.append(AuditFinding("A11_GENERIC_TITLE", "warning", seq, f"Generic stub title lacks Assertion-Evidence claim: '{title_joined}'"))

                # Pairwise 2D AABB overlap check among foreground content boxes
                fg = [e for e in non_footer if e.box.cx > 0 and e.box.cy > 0 and e.box.area < int(sld_cx * sld_cy * 0.85)]
                for i in range(len(fg)):
                    for j in range(i + 1, len(fg)):
                        if fg[i].box.intersection_area(fg[j].box) > 0:
                            metrics["aabb_overlaps"] += 1
                            findings.append(
                                AuditFinding(
                                    "A05_AABB_OVERLAP",
                                    "error",
                                    seq,
                                    f"2D AABB overlap between {fg[i].kind} and {fg[j].kind}",
                                )
                            )

                # Speaker notes uniqueness, Q&A distinctiveness, complete-sentence, and separation check
                npart = next((t for rt, t in srels.values() if rt == "notesSlide"), "")
                ntext = ""
                if npart and npart in zf.namelist():
                    ntext = self._read_notes_root_text(ET.fromstring(zf.read(npart)))
                body_lines_chk = [
                    ln for el in non_footer if el.kind == "sp" and el.ph_type not in {"title", "ctrTitle"} for ln in el.text_lines
                ]
                body_joined = "\n".join(body_lines_chk)
                qa_tail_chk = self._extract_qa_tail(ntext)
                is_keep_slide = str((bp_by_num.get(seq) or {}).get("action") or "").lower() == "keep"
                if not ntext.strip():
                    if not is_keep_slide:
                        metrics["dup_notes"] += 1
                        findings.append(AuditFinding("A08_DUP_OR_EMPTY_NOTES", "warning", seq, "Missing or duplicate speaker notes"))
                elif ntext.strip() in seen_notes:
                    metrics["dup_notes"] += 1
                    findings.append(AuditFinding("A08_DUP_OR_EMPTY_NOTES", "warning", seq, "Missing or duplicate speaker notes"))
                else:
                    seen_notes.add(ntext.strip())
                    if qa_tail_chk and qa_tail_chk in seen_qa_tails:
                        metrics["dup_notes"] += 1
                        findings.append(AuditFinding("A08_DUP_QA_NOTES", "warning", seq, "Repeated Q&A defense block across slides"))
                    elif self._is_mid_sentence_note(ntext):
                        metrics["dup_notes"] += 1
                        findings.append(AuditFinding("A08_TRUNCATED_NOTES", "warning", seq, "Speaker note ends mid-sentence"))
                    if qa_tail_chk:
                        seen_qa_tails.add(qa_tail_chk)
                    if NotesSynthesizer.is_too_similar_to_body(ntext, body_joined, body_lines_chk):
                        metrics["notes_body_copy_violations"] += 1
                        findings.append(AuditFinding("A08_NOTES_COPY_BODY", "warning", seq, "Speaker notes overly overlap slide body text"))

        # Check untouched keep-slide drift vs baseline snapshot
        if isinstance(baseline_snapshot, dict) and isinstance(blueprint, dict):
            from .context_ingestor import PptxSnapshotReader

            cur_prof = PptxSnapshotReader().inspect(pptx_path, "deck.pptx", "audited")
            base_deck = next((d for d in (baseline_snapshot.get("decks") or []) if d.get("role") == "starting_deck"), None)
            if cur_prof and base_deck:
                base_by_num = {int(s["slide_number"]): s for s in (base_deck.get("slides") or [])}
                cur_by_num = {s.slide_number: s for s in cur_prof.slides}
                for sl_spec in blueprint.get("slides") or []:
                    if str(sl_spec.get("action", "")).lower() != "keep":
                        continue
                    s_num = sl_spec.get("source_slide_number")
                    d_num = sl_spec.get("slide_number")
                    if s_num in base_by_num and d_num in cur_by_num:
                        b_sl = base_by_num[s_num]
                        c_sl = cur_by_num[d_num]
                        if b_sl.get("title") != c_sl.title or b_sl.get("body_lines") != c_sl.body_lines:
                            metrics["untouched_drift"] += 1
                            findings.append(AuditFinding("A09_UNTOUCHED_DRIFT", "error", d_num, f"Keep slide {s_num} drifted"))

        metrics["min_wcag_contrast_ratio"] = round(float(metrics["min_wcag_contrast_ratio"]), 2)
        metrics["max_slide_area_occupancy"] = round(float(metrics["max_slide_area_occupancy"]), 4)
        metrics["visual_density_ok"] = (
            metrics["bullet_density_violations"] == 0
            and metrics["word_density_violations"] == 0
            and metrics["occupancy_violations"] == 0
            and metrics["truncation_violations"] == 0
        )

        hard_fail = (
            metrics["slide_count"] == 0
            or metrics["blank_slides"] > 0
            or metrics["bare_txbox"] > 0
            or metrics["screen4x3_conflict"] > 0
            or metrics["footer_oob"] > 0
            or metrics["canvas_oob"] > 0
            or metrics["aabb_overlaps"] > 0
            or metrics["wcag_violations"] > 0
            or metrics["table_contrast_violations"] > 0
            or metrics["chart_contrast_violations"] > 0
            or metrics["missing_media"] > 0
            or metrics["untouched_drift"] > 0
        )
        return {
            "ok": not hard_fail,
            "metrics": metrics,
            "findings": [f.to_dict() for f in findings],
        }

    @staticmethod
    def _check_python_pptx_roundtrip(pptx_path: Path) -> bool | None:
        try:
            from pptx import Presentation  # type: ignore

            prs = Presentation(str(pptx_path))
            return len(prs.slides) > 0
        except ImportError:
            return None
        except Exception:  # noqa: BLE001
            return False

    @staticmethod
    def _parse_chart_xml_data(raw_xml: bytes) -> dict[str, Any]:
        """Extract chart type, title, category labels, and exact series values directly from ppt/charts/chartN.xml."""
        try:
            croot = ET.fromstring(raw_xml)
        except ET.ParseError:
            return {}
        is_line = (
            croot.find(f".//{{{NS_C}}}lineChart") is not None
            or croot.find(f".//{{{NS_C}}}scatterChart") is not None
            or croot.find(f".//{{{NS_C}}}areaChart") is not None
        )
        chart_type = "line" if is_line else "bar"
        title_parts = [
            "".join(t.text or "" for t in p.findall(f".//{{{NS_A}}}t")).strip()
            for p in croot.findall(f".//{{{NS_C}}}title//{{{NS_A}}}p")
        ]
        chart_title = " ".join(tp for tp in title_parts if tp).strip()

        categories: list[str] = []
        series_out: list[dict[str, Any]] = []
        for ser_i, ser in enumerate(croot.findall(f".//{{{NS_C}}}ser")):
            # Series name
            s_name = ""
            tx_pts = ser.findall(f"{{{NS_C}}}tx//{{{NS_C}}}v")
            if tx_pts and tx_pts[0].text:
                s_name = tx_pts[0].text.strip()
            if not s_name:
                s_name = f"Series {ser_i + 1}"

            # Categories (capture from first series that provides cat or xVal)
            if not categories:
                cat_pairs: list[tuple[int, str]] = []
                cat_pts = ser.findall(f"{{{NS_C}}}cat//{{{NS_C}}}pt") or ser.findall(f"{{{NS_C}}}xVal//{{{NS_C}}}pt")
                for pt in cat_pts:
                    vel = pt.find(f"{{{NS_C}}}v")
                    if vel is not None and vel.text is not None:
                        try:
                            idx = int(pt.attrib.get("idx", str(len(cat_pairs))))
                        except ValueError:
                            idx = len(cat_pairs)
                        cat_pairs.append((idx, vel.text.strip()))
                cat_pairs.sort(key=lambda pair: pair[0])
                categories = [lbl for _, lbl in cat_pairs]

            # Values (val or yVal)
            val_pairs: list[tuple[int, float, str]] = []
            val_pts = ser.findall(f"{{{NS_C}}}val//{{{NS_C}}}pt") or ser.findall(f"{{{NS_C}}}yVal//{{{NS_C}}}pt")
            for pt in val_pts:
                vel = pt.find(f"{{{NS_C}}}v")
                if vel is not None and vel.text is not None:
                    raw_s = vel.text.strip()
                    try:
                        fval = float(raw_s)
                        idx = int(pt.attrib.get("idx", str(len(val_pairs))))
                        val_pairs.append((idx, fval, raw_s))
                    except ValueError:
                        continue
            val_pairs.sort(key=lambda pair: pair[0])
            if val_pairs:
                series_out.append(
                    {
                        "name": s_name,
                        "values": [v for _, v, _ in val_pairs],
                        "raw_values": [rs for _, _, rs in val_pairs],
                    }
                )

        if not categories and series_out:
            first_ser = series_out[0]
            categories = [f"C{i + 1}" for i in range(len(first_ser["values"]))]
        return {
            "chart_type": chart_type,
            "title": chart_title,
            "categories": categories,
            "series": series_out,
        }

    def extract_render_scene(self, pptx_path: Path) -> dict[str, Any]:
        """Extract resolved canvas size, theme palette, chart XML series data, and media refs for preview rendering."""
        scenes: list[dict[str, Any]] = []
        with zipfile.ZipFile(pptx_path, "r") as zf:
            names_set = set(zf.namelist())
            resolver = XfrmChainResolver(zf)
            theme = self._parse_theme_from_zip(zf)
            pres_rels = _read_rels_map(zf, "ppt/presentation.xml")
            pres_root = ET.fromstring(zf.read("ppt/presentation.xml"))
            sld_sz = pres_root.find(f"{{{NS_P}}}sldSz")
            sld_cx = int(sld_sz.attrib.get("cx", str(WIDE_CX))) if sld_sz is not None else WIDE_CX
            sld_cy = int(sld_sz.attrib.get("cy", str(WIDE_CY))) if sld_sz is not None else WIDE_CY
            sld_id_lst = pres_root.find(f"{{{NS_P}}}sldIdLst")
            sld_ids = list(sld_id_lst.findall(f"{{{NS_P}}}sldId")) if sld_id_lst is not None else []
            for seq, sld_id in enumerate(sld_ids, start=1):
                rid = sld_id.attrib.get(qn("r", "id"), "")
                spart = pres_rels.get(rid, ("", ""))[1]
                if not spart or spart not in names_set:
                    continue
                sroot = ET.fromstring(zf.read(spart))
                srels = _read_rels_map(zf, spart)
                lpart = next((t for rt, t in srels.values() if rt == "slideLayout"), "")
                bg = self._resolve_slide_bg(sroot, theme)
                elems = self._collect_scene_elements(sroot, lpart, resolver, theme, bg)
                rendered_elems: list[dict[str, Any]] = []
                for e in elems:
                    if e.is_footer:
                        continue
                    item_dict: dict[str, Any] = {
                        "kind": e.kind,
                        "ph_type": e.ph_type,
                        "box": e.box.to_dict(),
                        "text_lines": e.text_lines,
                        "table_rows": e.table_rows,
                        "min_font_pt": e.min_font_pt,
                    }
                    if e.kind == "chart":
                        c_el = e.xml_el.find(f".//{{{NS_C}}}chart")
                        c_rid = c_el.attrib.get(qn("r", "id"), "") if c_el is not None else ""
                        c_part = srels.get(c_rid, ("", ""))[1]
                        if c_part and c_part in names_set:
                            item_dict["chart_data"] = self._parse_chart_xml_data(zf.read(c_part))
                    elif e.kind == "pic":
                        blip = e.xml_el.find(f".//{{{NS_A}}}blip")
                        b_rid = blip.attrib.get(qn("r", "embed"), "") if blip is not None else ""
                        m_part = srels.get(b_rid, ("", ""))[1]
                        if m_part and m_part in names_set:
                            item_dict["media_part"] = m_part
                    rendered_elems.append(item_dict)
                scenes.append(
                    {
                        "slide_number": seq,
                        "bg_rgb": bg,
                        "accent_rgb": _hex_to_rgb(theme.theme_colors.get("accent1", "1B365D")),
                        "elements": rendered_elems,
                    }
                )
        return {"slide_cx": sld_cx, "slide_cy": sld_cy, "slides": scenes}
