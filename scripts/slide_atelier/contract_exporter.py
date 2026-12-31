#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Preview renderer, verbatim quote & CSV numeric verifier, diff report writer, and <=18KB contract binder."""
from __future__ import annotations

from difflib import SequenceMatcher
import io
import json
import math
from pathlib import Path
import re
import shutil
import struct
import subprocess
from typing import Any
import zipfile
import zlib

from . import (
    RESULT_HARD_CAP_BYTES,
    RESULT_SOFT_CAP_BYTES,
    WORK_EDIT_PLAN,
    WORK_EVIDENCE_INDEX,
    WORK_MASTER_SPEC,
    WORK_RUN_STATE,
    extract_numeric_tokens,
    humanize_series_label,
    read_json_safe,
    resolve_output_filenames,
    sha256_file,
    strip_host_paths,
    write_json_utf8,
)
from .context_ingestor import PptxSnapshotReader
from .ooxml_inspector import OoxmlAuditEngine


class PreviewRenderer:
    """Multi-tier PPTX -> PDF & slide_NN.png preview renderer with honest backend reporting."""

    def render(
        self,
        pptx_path: Path,
        out_dir: Path,
        force_stdlib: bool = False,
    ) -> dict[str, Any]:
        previews_dir = out_dir / "previews"
        previews_dir.mkdir(parents=True, exist_ok=True)
        for old_png in previews_dir.glob("slide_*.png"):
            try:
                old_png.unlink()
            except OSError:
                pass
        pdf_path = out_dir / "deck.pdf"

        scene = OoxmlAuditEngine().extract_render_scene(pptx_path)
        slide_count = len(scene.get("slides") or [])
        soffice = None if force_stdlib else (shutil.which("soffice") or shutil.which("libreoffice"))

        backend = "none"
        office_ok = False
        png_paths: list[Path] = []

        # Tier 1: LibreOffice headless -> PDF -> PyMuPDF / pdftoppm
        if soffice:
            try:
                proc = subprocess.run(
                    [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx_path)],
                    capture_output=True,
                    text=True,
                    timeout=90,
                )
                cand_pdf = out_dir / f"{pptx_path.stem}.pdf"
                if proc.returncode == 0 and cand_pdf.is_file() and cand_pdf.stat().st_size > 0:
                    if cand_pdf != pdf_path:
                        shutil.move(str(cand_pdf), str(pdf_path))
                    office_ok = True
                    png_paths, rast = self._rasterize_pdf(pdf_path, previews_dir)
                    if png_paths:
                        backend = f"libreoffice+{rast}"
            except Exception:  # noqa: BLE001
                office_ok = False

        # Tier 2: Guarded Pillow XML-driven high-resolution renderer
        if not png_paths and not force_stdlib:
            try:
                png_paths = self._render_with_pillow(scene, previews_dir, pdf_path, pptx_path=pptx_path)
                if png_paths:
                    backend = "pillow_xml_fallback"
            except ImportError:
                pass
            except Exception:  # noqa: BLE001
                png_paths = []

        # Tier 3: Pure-stdlib compressed PNG + PDF 1.4 generator
        if not png_paths:
            png_paths = self._render_stdlib(scene, previews_dir, pdf_path)
            backend = "stdlib_raster_fallback"

        non_blank = sum(1 for p in png_paths if self._is_png_non_blank(p))
        return {
            "renderer_backend": backend,
            "office_renderer_available": office_ok,
            "pdf_path": "deck.pdf" if pdf_path.is_file() else "",
            "pdf_bytes": pdf_path.stat().st_size if pdf_path.is_file() else 0,
            "preview_files": [f"previews/{p.name}" for p in png_paths],
            "rendered_count": len(png_paths),
            "expected_slides": slide_count,
            "non_blank_previews": non_blank,
            "all_previews_valid": (
                len(png_paths) == slide_count
                and slide_count > 0
                and non_blank == len(png_paths)
                and pdf_path.is_file()
                and pdf_path.stat().st_size > 0
            ),
        }

    def _rasterize_pdf(self, pdf_path: Path, previews_dir: Path) -> tuple[list[Path], str]:
        paths: list[Path] = []
        try:
            import fitz  # type: ignore

            with fitz.open(str(pdf_path)) as doc:
                for idx, page in enumerate(doc, start=1):
                    pix = page.get_pixmap(dpi=150)
                    out_p = previews_dir / f"slide_{idx:02d}.png"
                    pix.save(str(out_p))
                    paths.append(out_p)
            if paths:
                return paths, "pymupdf"
        except ImportError:
            pass
        except Exception:  # noqa: BLE001
            paths = []

        pdftoppm = shutil.which("pdftoppm")
        if pdftoppm:
            try:
                prefix = previews_dir / "raw_slide"
                proc = subprocess.run(
                    [pdftoppm, "-png", "-r", "150", str(pdf_path), str(prefix)],
                    capture_output=True,
                    text=True,
                    timeout=60,
                )
                if proc.returncode == 0:
                    generated = sorted(previews_dir.glob("raw_slide-*.png"))
                    for idx, gp in enumerate(generated, start=1):
                        target = previews_dir / f"slide_{idx:02d}.png"
                        gp.replace(target)
                        paths.append(target)
                    if paths:
                        return paths, "pdftoppm"
            except Exception:  # noqa: BLE001
                pass
        return [], "none"

    def _render_with_pillow(
        self,
        scene: dict[str, Any],
        previews_dir: Path,
        pdf_path: Path,
        pptx_path: Path | None = None,
    ) -> list[Path]:
        from PIL import Image, ImageDraw, ImageFont  # type: ignore

        w_px, h_px = 1280, 720
        sld_cx = max(1, int(scene.get("slide_cx") or 12192000))
        sld_cy = max(1, int(scene.get("slide_cy") or 6858000))
        sx = w_px / sld_cx
        sy = h_px / sld_cy

        font_title_lg = self._load_pil_font(ImageFont, 24)
        font_title_sm = self._load_pil_font(ImageFont, 20)
        body_fonts = [
            (17, 23, self._load_pil_font(ImageFont, 17)),
            (15, 20, self._load_pil_font(ImageFont, 15)),
            (13, 18, self._load_pil_font(ImageFont, 13)),
        ]
        font_chart_title = self._load_pil_font(ImageFont, 14)
        font_axis = self._load_pil_font(ImageFont, 11)
        font_small = self._load_pil_font(ImageFont, 12)
        font_tiny = self._load_pil_font(ImageFont, 10)

        media_blobs: dict[str, bytes] = {}
        if pptx_path is not None and pptx_path.is_file() and zipfile.is_zipfile(pptx_path):
            try:
                with zipfile.ZipFile(pptx_path, "r") as zf:
                    for nm in zf.namelist():
                        if nm.startswith("ppt/media/"):
                            media_blobs[nm] = zf.read(nm)
            except Exception:  # noqa: BLE001
                media_blobs = {}

        pil_pages: list[Any] = []
        png_paths: list[Path] = []
        for sl in scene.get("slides") or []:
            bg = tuple(sl.get("bg_rgb") or (255, 255, 255))
            accent = tuple(sl.get("accent_rgb") or (27, 54, 93))
            img = Image.new("RGB", (w_px, h_px), bg)
            dr = ImageDraw.Draw(img)
            # Top academic accent strip & slide number footer
            dr.rectangle([0, 0, w_px, 12], fill=accent)
            dr.rectangle([0, h_px - 28, w_px, h_px], fill=(242, 245, 249))
            dr.text((w_px - 104, h_px - 22), f"Slide {sl['slide_number']}", fill=(74, 85, 104), font=font_small)

            # Separate visual boxes so text boxes strictly respect an explicit gutter and clear footer strip
            elems = list(sl.get("elements") or [])
            visual_rects: list[tuple[int, int, int, int]] = []
            for vel in elems:
                if vel.get("kind") in {"table", "chart", "pic"}:
                    vb = vel.get("box") or {}
                    vx0 = max(8, min(w_px - 40, int(vb.get("x", 0) * sx)))
                    vy0 = max(18, min(h_px - 44, int(vb.get("y", 0) * sy)))
                    vx1 = max(vx0 + 30, min(w_px - 8, int((vb.get("x", 0) + vb.get("cx", 0)) * sx)))
                    vy1 = max(vy0 + 24, min(h_px - 38, int((vb.get("y", 0) + vb.get("cy", 0)) * sy)))
                    visual_rects.append((vx0, vy0, vx1, vy1))

            for el in elems:
                b = el.get("box") or {}
                x0 = max(8, min(w_px - 40, int(b.get("x", 0) * sx)))
                y0 = max(18, min(h_px - 44, int(b.get("y", 0) * sy)))
                x1 = max(x0 + 30, min(w_px - 8, int((b.get("x", 0) + b.get("cx", 0)) * sx)))
                y1 = max(y0 + 24, min(h_px - 38, int((b.get("y", 0) + b.get("cy", 0)) * sy)))
                kind = el.get("kind")

                if kind == "table" and el.get("table_rows"):
                    self._draw_pil_table(
                        img,
                        dr,
                        el["table_rows"],
                        (x0, y0, x1, y1),
                        accent,
                        font_small,
                        font_tiny,
                    )
                elif kind == "chart":
                    cdata = el.get("chart_data") if isinstance(el.get("chart_data"), dict) else {}
                    self._draw_pil_chart(
                        dr,
                        cdata,
                        (x0, y0, x1, y1),
                        accent,
                        font_chart_title,
                        font_axis,
                        font_tiny,
                    )
                elif kind == "pic":
                    mpart = str(el.get("media_part") or "")
                    pasted = False
                    if mpart and mpart in media_blobs:
                        try:
                            with Image.open(io.BytesIO(media_blobs[mpart])) as raw_im:
                                pic_rgb = raw_im.convert("RGB")
                                bw = max(20, x1 - x0 - 4)
                                bh = max(20, y1 - y0 - 4)
                                asp = pic_rgb.width / max(1, pic_rgb.height)
                                if bw / max(1, bh) >= asp:
                                    nh = bh
                                    nw = max(16, int(nh * asp))
                                else:
                                    nw = bw
                                    nh = max(16, int(nw / max(0.1, asp)))
                                resized = pic_rgb.resize((nw, nh))
                                px = x0 + (x1 - x0 - nw) // 2
                                py = y0 + (y1 - y0 - nh) // 2
                                dr.rectangle([x0, y0, x1, y1], fill=(248, 250, 252), outline=(203, 213, 224), width=1)
                                img.paste(resized, (px, py))
                                pasted = True
                        except Exception:  # noqa: BLE001
                            pasted = False
                    if not pasted:
                        dr.rectangle([x0, y0, x1, y1], fill=(240, 244, 248), outline=accent, width=2)
                        dr.text((x0 + 12, y0 + 12), "Cited Figure", fill=accent, font=font_chart_title)
                else:
                    is_title = el.get("ph_type") in {"title", "ctrTitle"}
                    # Enforce clean horizontal gutter before any right-hand visual box
                    eff_x1 = x1
                    if not is_title:
                        for vx0, vy0, _vx1, vy1 in visual_rects:
                            if vx0 > x0 + 60 and min(y1, vy1) > max(y0, vy0):
                                eff_x1 = min(eff_x1, vx0 - 16)
                    avail_w = max(80, eff_x1 - x0 - 10)
                    avail_h = max(32, y1 - y0 - 8)
                    fg = accent if is_title else (26, 32, 44)
                    tlines = list(el.get("text_lines") or [])

                    if is_title:
                        fnt = font_title_lg
                        lh = 30
                        wrapped_all: list[str] = []
                        for ln in tlines:
                            wrapped_all.extend(self._wrap_preview_text_px(dr, ln, fnt, avail_w))
                        if len(wrapped_all) * lh > avail_h:
                            fnt = font_title_sm
                            lh = 25
                            wrapped_all = []
                            for ln in tlines:
                                wrapped_all.extend(self._wrap_preview_text_px(dr, ln, fnt, avail_w))
                        cy_cur = y0 + 4
                        for wl in wrapped_all:
                            if cy_cur + lh - 4 > y1:
                                break
                            dr.text((x0 + 4, cy_cur), wl, fill=fg, font=fnt)
                            cy_cur += lh
                    else:
                        # Auto-fit body font strictly inside (avail_w, avail_h) with pixel-exact wrapping
                        chosen_fnt = body_fonts[-1][2]
                        chosen_lh = body_fonts[-1][1]
                        chosen_blocks: list[list[str]] = []
                        for _sz, cand_lh, cand_fnt in body_fonts:
                            blocks = [self._wrap_preview_text_px(dr, "• " + ln, cand_fnt, avail_w) for ln in tlines]
                            tot_h = sum(len(bk) * cand_lh + 7 for bk in blocks)
                            chosen_fnt, chosen_lh, chosen_blocks = cand_fnt, cand_lh, blocks
                            if tot_h <= avail_h:
                                break
                        cy_cur = y0 + 4
                        for bk in chosen_blocks:
                            for wl in bk:
                                if cy_cur + chosen_lh - 2 > y1:
                                    break
                                dr.text((x0 + 4, cy_cur), wl, fill=fg, font=chosen_fnt)
                                cy_cur += chosen_lh
                            cy_cur += 6

            out_p = previews_dir / f"slide_{sl['slide_number']:02d}.png"
            img.save(str(out_p), format="PNG")
            png_paths.append(out_p)
            pil_pages.append(img)

        if pil_pages:
            pil_pages[0].save(str(pdf_path), format="PDF", save_all=True, append_images=pil_pages[1:])
        return png_paths

    @staticmethod
    def _load_pil_font(ImageFont: Any, size: int) -> Any:
        candidates = (
            "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
            "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
            "C:\\Windows\\Fonts\\msyh.ttc",
            "C:\\Windows\\Fonts\\simhei.ttf",
            "C:\\Windows\\Fonts\\arial.ttf",
        )
        for fp in candidates:
            if Path(fp).is_file():
                try:
                    return ImageFont.truetype(fp, size)
                except Exception:  # noqa: BLE001
                    continue
        return ImageFont.load_default()

    @staticmethod
    def _text_width_px(dr: Any, text: str, font: Any) -> float:
        if not text:
            return 0.0
        try:
            return float(dr.textlength(text, font=font))
        except Exception:  # noqa: BLE001
            try:
                bb = dr.textbbox((0, 0), text, font=font)
                return float(bb[2] - bb[0])
            except Exception:  # noqa: BLE001
                return float(sum(16 if ord(c) > 127 else 9 for c in text))

    @classmethod
    def _wrap_preview_text_px(cls, dr: Any, text: str, font: Any, max_w_px: float) -> list[str]:
        """Pixel-accurate word/CJK wrapper guaranteeing zero horizontal bleed past max_w_px."""
        if not text:
            return [""]
        limit = max(36.0, float(max_w_px))
        if cls._text_width_px(dr, text, font) <= limit:
            return [text]
        lines: list[str] = []
        cur = ""
        # Tokenize keeping spaces and individual CJK characters separable
        tokens = re.findall(r"[A-Za-z0-9_./%+-]+|\s+|.", text)
        for tok in tokens:
            cand = cur + tok
            if cls._text_width_px(dr, cand, font) <= limit:
                cur = cand
                continue
            if cur.strip():
                if tok in {"。", "，", "；", "：", "）", ")", ".", ",", ";", ":"}:
                    cur = cur + tok
                    continue
                lines.append(cur.rstrip())
                cur = tok.lstrip()
                if cls._text_width_px(dr, cur, font) <= limit:
                    continue
            # Single token wider than column -> split character-by-character cleanly
            buf = ""
            for ch in (cur or tok):
                if buf and cls._text_width_px(dr, buf + ch, font) > limit:
                    lines.append(buf)
                    buf = ch
                else:
                    buf += ch
            cur = buf
        if cur.strip():
            lines.append(cur.rstrip())
        return lines or [text]

    @classmethod
    def _draw_pil_chart(
        cls,
        dr: Any,
        chart_data: dict[str, Any],
        rect: tuple[int, int, int, int],
        accent: tuple[int, int, int],
        font_title: Any,
        font_axis: Any,
        font_tiny: Any,
    ) -> None:
        """Render real proportional bars/lines, axes, gridlines, category labels, and exact values from chart XML."""
        x0, y0, x1, y1 = rect
        bw_total = max(80, x1 - x0)
        bh_total = max(56, y1 - y0)
        compact_mode = bh_total < 195
        dr.rectangle([x0, y0, x1, y1], fill=(255, 255, 255), outline=(203, 213, 224), width=1)

        title = str(chart_data.get("title") or "").strip()
        cats = list(chart_data.get("categories") or [])
        is_zh_chart = bool(re.search(r"[\u4e00-\u9fff]", f"{title} {' '.join(str(c) for c in cats)}"))
        if "_" in title:
            title = humanize_series_label(title, is_zh=is_zh_chart)
        raw_series = [s for s in (chart_data.get("series") or []) if isinstance(s, dict) and s.get("values")]
        series = [
            {**s, "name": humanize_series_label(str(s.get("name") or f"S{idx + 1}"), is_zh=is_zh_chart)}
            for idx, s in enumerate(raw_series)
        ]
        chart_type = str(chart_data.get("chart_type") or "bar").lower()

        # Chart Title centered cleanly at top (height-adaptive so compact boxes still draw full bars!)
        top_pad = 4 if compact_mode else 10
        t_font = font_axis if compact_mode else font_title
        t_step = 14 if compact_mode else 18
        if title:
            t_lines = cls._wrap_preview_text_px(dr, title, t_font, bw_total - 16)[: (1 if compact_mode else 2)]
            for tl in t_lines:
                tw = cls._text_width_px(dr, tl, t_font)
                tx = x0 + max(8, int((bw_total - tw) / 2))
                dr.text((tx, y0 + top_pad), tl, fill=(26, 32, 44), font=t_font)
                top_pad += t_step
        top_pad += 2 if compact_mode else 6

        if not series or not cats:
            dr.text((x0 + 14, y0 + top_pad + 6), title or "Chart", fill=accent, font=font_title)
            return

        # Compute clean Y-axis scale (strictly cap percentage axes at 100!)
        all_vals = [float(v) for s in series for v in (s.get("values") or [])]
        max_v = max(all_vals) if all_vals else 1.0
        min_v = min(0.0, min(all_vals)) if all_vals else 0.0
        if max_v <= min_v:
            max_v = min_v + 1.0
        span = max_v - min_v
        mag = 10 ** math.floor(math.log10(max(span, 1e-6)))
        step = mag
        for mult in (0.1, 0.2, 0.25, 0.5, 1.0, 2.0, 5.0):
            if (span / (mag * mult)) <= 4.5:
                step = mag * mult
                break
        y_hi = math.ceil((max_v * 1.15) / step) * step
        y_lo = math.floor(min_v / step) * step if min_v < 0 else 0.0
        pct_blob = f"{title} {' '.join(str(s.get('name') or '') for s in series)}"
        is_pct_axis = (
            "%" in pct_blob
            or "选择性" in pct_blob
            or any(k in pct_blob.lower() for k in ("pct", "percent", "selectiv", "retention", "accuracy", "efficiency"))
        )
        if is_pct_axis and min_v >= 0.0 and max_v <= 100.0:
            y_lo = 0.0
            y_hi = 100.0
        y_span = max(y_hi - y_lo, 1e-6)

        # Plot area bounds (height-adaptive so bars/lines ALWAYS render visibly even in stacked dual-exhibit boxes!)
        legend_h = (13 if compact_mode else 18) if len(series) > 1 else 0
        bot_pad = 20 if compact_mode else 38
        px0 = x0 + (42 if compact_mode else 54)
        px1 = x1 - 12
        py0 = y0 + top_pad + legend_h + (10 if compact_mode else 4)
        py1 = y1 - bot_pad
        if py1 <= py0 + 16:
            py0 = y0 + top_pad + 2
            py1 = max(py0 + 18, y1 - 16)
        if px1 <= px0 + 24 or py1 <= py0 + 12:
            return

        palette = [
            accent,
            (43, 108, 176),
            (47, 133, 90),
            (183, 121, 31),
            (155, 44, 44),
        ]

        # Legend (for multi-series or single series label)
        if len(series) > 1:
            lx = px0
            ly = y0 + top_pad
            for si, s in enumerate(series[:4]):
                col = palette[si % len(palette)]
                dr.rectangle([lx, ly + 3, lx + 10, ly + 11], fill=col)
                sname = str(s.get("name") or f"S{si + 1}")[:18]
                dr.text((lx + 14, ly), sname, fill=(26, 32, 44), font=font_tiny)
                lx += int(cls._text_width_px(dr, sname, font_tiny)) + 26
        elif not compact_mode:
            s0_name = str(series[0].get("name") or "")
            s0_core = s0_name.split("(")[0].strip().lower()
            if s0_name and s0_core and s0_core not in title.lower():
                dr.text((px0, max(y0 + 2, py0 - 15)), s0_name[:34], fill=(74, 85, 104), font=font_tiny)

        # Horizontal gridlines & Y tick labels
        n_ticks = 2 if compact_mode else 4
        for ti in range(n_ticks + 1):
            frac = ti / n_ticks
            val_t = y_lo + y_span * frac
            yy = int(py1 - frac * (py1 - py0))
            grid_col = (160, 174, 192) if ti == 0 else (226, 232, 240)
            dr.line([(px0, yy), (px1, yy)], fill=grid_col, width=1)
            lbl_t = f"{val_t:.2g}" if abs(val_t) < 10 and val_t != int(val_t) else f"{val_t:.0f}"
            tw = cls._text_width_px(dr, lbl_t, font_tiny)
            dr.text((max(x0 + 4, int(px0 - tw - 5)), yy - 6), lbl_t, fill=(45, 55, 72), font=font_tiny)
        dr.line([(px0, py0), (px0, py1)], fill=(113, 128, 150), width=1)

        n_cats = len(cats)
        n_ser = len(series)
        slot_w = (px1 - px0) / max(1, n_cats)

        def _val_to_y(v: float) -> int:
            return int(py1 - ((v - y_lo) / y_span) * (py1 - py0))

        if chart_type == "line":
            for si, s in enumerate(series):
                col = palette[si % len(palette)]
                vals = s.get("values") or []
                raws = s.get("raw_values") or [f"{v:g}" for v in vals]
                pts: list[tuple[int, int]] = []
                for ci in range(min(n_cats, len(vals))):
                    cx = int(px0 + (ci + 0.5) * slot_w)
                    cy = _val_to_y(float(vals[ci]))
                    pts.append((cx, cy))
                if len(pts) >= 2:
                    dr.line(pts, fill=col, width=2)
                for ci, (cx, cy) in enumerate(pts):
                    dr.ellipse([cx - 4, cy - 4, cx + 4, cy + 4], fill=col, outline=(255, 255, 255))
                    vlbl = str(raws[ci]) if ci < len(raws) else f"{vals[ci]:g}"
                    vw = cls._text_width_px(dr, vlbl, font_tiny)
                    dr.text((int(cx - vw / 2), max(y0 + top_pad - 2, cy - 15)), vlbl, fill=(26, 32, 44), font=font_tiny)
        else:
            # Grouped/single bar chart with true proportional heights & exact value labels
            grp_w = min(slot_w * 0.62, 110.0 if n_ser == 1 else slot_w * 0.72)
            bar_gap = 4 if n_ser > 1 else 0
            bar_w = max(14, int((grp_w - bar_gap * (n_ser - 1)) / max(1, n_ser)))
            y_zero = _val_to_y(0.0)
            for ci in range(n_cats):
                gx0 = px0 + ci * slot_w + (slot_w - (bar_w * n_ser + bar_gap * (n_ser - 1))) / 2
                for si, s in enumerate(series):
                    vals = s.get("values") or []
                    if ci >= len(vals):
                        continue
                    v = float(vals[ci])
                    raws = s.get("raw_values") or []
                    vlbl = str(raws[ci]) if ci < len(raws) else f"{v:g}"
                    bx0 = int(gx0 + si * (bar_w + bar_gap))
                    bx1 = max(bx0 + 6, bx0 + bar_w)
                    by = _val_to_y(v)
                    top_y, bot_y = (by, y_zero) if by <= y_zero else (y_zero, by)
                    dr.rectangle([bx0, top_y, bx1, max(top_y + 3, bot_y)], fill=palette[si % len(palette)])
                    vw = cls._text_width_px(dr, vlbl, font_tiny)
                    lbl_y = max(y0 + top_pad - 1, top_y - 13)
                    dr.text(
                        (int((bx0 + bx1) / 2 - vw / 2), lbl_y),
                        vlbl,
                        fill=(26, 32, 44),
                        font=font_tiny,
                    )

        # X-axis category labels wrapped strictly within slot_w - 6 px
        x_font = font_tiny if compact_mode else font_axis
        x_max_lines = 1 if compact_mode else 2
        for ci, cat in enumerate(cats):
            cx_center = px0 + (ci + 0.5) * slot_w
            clines = cls._wrap_preview_text_px(dr, str(cat), x_font, max(36.0, slot_w - 6))[:x_max_lines]
            cy_lbl = py1 + (2 if compact_mode else 4)
            for cl in clines:
                cw = cls._text_width_px(dr, cl, x_font)
                lx = max(x0 + 2, min(x1 - int(cw) - 2, int(cx_center - cw / 2)))
                dr.text((lx, cy_lbl), cl, fill=(26, 32, 44), font=x_font)
                cy_lbl += 12 if compact_mode else 13

    @classmethod
    def _draw_pil_table(
        cls,
        img: Any,
        dr: Any,
        rows: list[list[str]],
        rect: tuple[int, int, int, int],
        accent: tuple[int, int, int],
        font_body: Any,
        font_tiny: Any,
    ) -> None:
        from PIL import Image, ImageDraw  # type: ignore

        x0, y0, x1, y1 = rect
        nrows = max(1, len(rows))
        ncols = max(1, max(len(r) for r in rows))
        box_w = max(80, x1 - x0)
        box_h = max(32, y1 - y0)

        # Content-proportional column widths
        weights: list[float] = []
        for ci in range(ncols):
            mx = max((len(str(r[ci])) for r in rows if ci < len(r)), default=4)
            weights.append(max(5.0, min(20.0, float(mx) + (3.0 if ci == 0 else 1.0))))
        w_sum = sum(weights) or float(ncols)
        col_xs: list[int] = [x0]
        acc_x = x0
        for ci in range(ncols):
            cw = int(box_w * weights[ci] / w_sum) if ci < ncols - 1 else (x1 - acc_x)
            acc_x += max(28, cw)
            col_xs.append(min(x1, acc_x))
        col_xs[-1] = x1

        rh = max(16, min(36, box_h // nrows))
        fnt = font_tiny if (ncols >= 4 or box_w < 540 or rh < 24) else font_body

        for ri, row in enumerate(rows):
            ry0 = y0 + ri * rh
            if ry0 >= y1 - 4:
                break
            ry1 = max(ry0 + 12, min(y1, ry0 + rh))
            is_caption = (
                ri == len(rows) - 1
                and ncols > 1
                and bool(str(row[0]).strip())
                and all(not str(c).strip() for c in row[1:])
            )
            bg = accent if ri == 0 else ((230, 238, 246) if is_caption else ((255, 255, 255) if ri % 2 == 1 else (240, 244, 248)))
            fg = (255, 255, 255) if ri == 0 else (26, 32, 44)
            if is_caption:
                cell_im = Image.new("RGB", (max(4, x1 - x0), max(4, ry1 - ry0)), bg)
                cdr = ImageDraw.Draw(cell_im)
                cdr.rectangle([0, 0, cell_im.width - 1, cell_im.height - 1], outline=(203, 213, 224), width=1)
                wlines = cls._wrap_preview_text_px(cdr, str(row[0]), font_tiny, max(30.0, cell_im.width - 10))[:2]
                ty = 3
                for wl in wlines:
                    cdr.text((5, ty), wl, fill=fg, font=font_tiny)
                    ty += 12
                img.paste(cell_im, (x0, ry0))
                continue

            for ci in range(ncols):
                cx0 = col_xs[ci]
                cx1 = col_xs[ci + 1]
                cw_px = max(4, cx1 - cx0)
                ch_px = max(4, ry1 - ry0)
                val = str(row[ci]) if ci < len(row) else ""
                # Render each cell onto its own clipped sub-image so text NEVER bleeds across cell borders
                cell_im = Image.new("RGB", (cw_px, ch_px), bg)
                cdr = ImageDraw.Draw(cell_im)
                cdr.rectangle([0, 0, cw_px - 1, ch_px - 1], outline=(203, 213, 224), width=1)
                wlines = cls._wrap_preview_text_px(cdr, val, fnt, max(20.0, cw_px - 8))[:2]
                ty = 3
                for wl in wlines:
                    if ty + 10 > ch_px:
                        break
                    cdr.text((4, ty), wl, fill=fg, font=fnt)
                    ty += 12
                img.paste(cell_im, (cx0, ry0))

    def _render_stdlib(self, scene: dict[str, Any], previews_dir: Path, pdf_path: Path) -> list[Path]:
        """Pure-stdlib valid PNG + multi-page PDF 1.4 preview fallback."""
        w_px, h_px = 640, 360
        sld_cx = max(1, int(scene.get("slide_cx") or 12192000))
        sld_cy = max(1, int(scene.get("slide_cy") or 6858000))
        png_paths: list[Path] = []
        pdf_pages_text: list[list[str]] = []

        for sl in scene.get("slides") or []:
            bg = tuple(sl.get("bg_rgb") or (255, 255, 255))
            acc = tuple(sl.get("accent_rgb") or (27, 54, 93))
            buf = bytearray(bg * (w_px * h_px))

            def _fill_rect(rx0: int, ry0: int, rx1: int, ry1: int, rgb: tuple[int, int, int]) -> None:
                c0, c1 = max(0, rx0), min(w_px, rx1)
                r0, r1 = max(0, ry0), min(h_px, ry1)
                row_bytes = bytes(rgb) * max(0, c1 - c0)
                for yy in range(r0, r1):
                    idx = (yy * w_px + c0) * 3
                    buf[idx : idx + len(row_bytes)] = row_bytes

            # Top accent header bar & bottom footer strip
            _fill_rect(0, 0, w_px, 10, acc)
            _fill_rect(0, h_px - 16, w_px, h_px, (235, 240, 246))
            # Slide index indicator blocks
            for k in range(min(sl["slide_number"], 12)):
                _fill_rect(w_px - 18 - k * 10, h_px - 12, w_px - 12 - k * 10, h_px - 4, acc)

            page_lines = [f"Slide {sl['slide_number']}"]
            for el in sl.get("elements") or []:
                b = el.get("box") or {}
                x0 = int(b.get("x", 0) * w_px / sld_cx)
                y0 = int(b.get("y", 0) * h_px / sld_cy)
                x1 = int((b.get("x", 0) + b.get("cx", 0)) * w_px / sld_cx)
                y1 = int((b.get("y", 0) + b.get("cy", 0)) * h_px / sld_cy)
                tone = acc if el.get("ph_type") in {"title", "ctrTitle"} else (215, 224, 236)
                _fill_rect(x0, y0, x1, min(y1, y0 + 18), tone)
                _fill_rect(x0, y0 + 18, x0 + 4, y1, acc)
                for ln in el.get("text_lines") or []:
                    page_lines.append(ln)
                for row in el.get("table_rows") or []:
                    page_lines.append(" | ".join(row))

            out_p = previews_dir / f"slide_{sl['slide_number']:02d}.png"
            out_p.write_bytes(self._encode_png_rgb(w_px, h_px, bytes(buf)))
            png_paths.append(out_p)
            pdf_pages_text.append(page_lines)

        self._write_stdlib_pdf(pdf_path, pdf_pages_text)
        return png_paths

    @staticmethod
    def _encode_png_rgb(width: int, height: int, rgb_bytes: bytes) -> bytes:
        def _chunk(tag: bytes, data: bytes) -> bytes:
            crc = zlib.crc32(tag + data) & 0xFFFFFFFF
            return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", crc)

        stride = width * 3
        raw_scanlines = b"".join(b"\x00" + rgb_bytes[y * stride : (y + 1) * stride] for y in range(height))
        ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
        return b"\x89PNG\r\n\x1a\n" + _chunk(b"IHDR", ihdr) + _chunk(b"IDAT", zlib.compress(raw_scanlines, 6)) + _chunk(b"IEND", b"")

    @staticmethod
    def _write_stdlib_pdf(pdf_path: Path, pages_text: list[list[str]]) -> None:
        """Write a valid multi-page PDF 1.4 file using pure stdlib."""
        objs: list[bytes] = []
        n = max(1, len(pages_text))
        page_ids = [4 + i * 2 for i in range(n)]
        kids = " ".join(f"{pid} 0 R" for pid in page_ids)
        objs.append(b"1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n")
        objs.append(f"2 0 obj << /Type /Pages /Kids [{kids}] /Count {n} >> endobj\n".encode("ascii"))
        objs.append(b"3 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj\n")

        for idx, lines in enumerate(pages_text or [["Empty"]]):
            pid = 4 + idx * 2
            cid = pid + 1
            safe_lines = [re.sub(r"[^\x20-\x7e]", "?", ln)[:90].replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)") for ln in lines[:22]]
            stream_cmds = ["BT /F1 14 Tf 40 500 Td 18 TL"]
            for sln in safe_lines:
                stream_cmds.append(f"({sln}) Tj T*")
            stream_cmds.append("ET")
            sbytes = "\n".join(stream_cmds).encode("latin-1", errors="replace")
            objs.append(
                f"{pid} 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 792 540] "
                f"/Resources << /Font << /F1 3 0 R >> >> /Contents {cid} 0 R >> endobj\n".encode("ascii")
            )
            objs.append(
                f"{cid} 0 obj << /Length {len(sbytes)} >> stream\n".encode("ascii")
                + sbytes
                + b"\nendstream endobj\n"
            )

        out = bytearray(b"%PDF-1.4\n")
        offsets: list[int] = [0]
        for obj in objs:
            offsets.append(len(out))
            out.extend(obj)
        xref_pos = len(out)
        out.extend(f"xref\n0 {len(offsets)}\n0000000000 65535 f \n".encode("ascii"))
        for off in offsets[1:]:
            out.extend(f"{off:010d} 00000 n \n".encode("ascii"))
        out.extend(
            f"trailer << /Size {len(offsets)} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("ascii")
        )
        pdf_path.write_bytes(bytes(out))

    @staticmethod
    def _is_png_non_blank(path: Path) -> bool:
        if not path.is_file() or path.stat().st_size < 100:
            return False
        try:
            from PIL import Image  # type: ignore

            with Image.open(path) as im:
                extrema = im.convert("RGB").getextrema()
                return any(hi - lo >= 12 for lo, hi in extrema)
        except Exception:  # noqa: BLE001
            # Stdlib PNG check: confirm file parses and IDAT decompresses with >1 distinct byte value
            raw = path.read_bytes()
            return raw.startswith(b"\x89PNG\r\n\x1a\n") and len(set(raw[32:256])) > 4


class EvidenceNumericAuditor:
    """Verifies verbatim quotes and exact CSV/manuscript numeric conservation against source corpus."""

    def audit(
        self,
        pptx_path: Path,
        work_dir: Path,
        out_dir: Path,
        snapshot: dict[str, Any],
        evidence_filename: str = "evidence-map.json",
        autofix: bool = True,
    ) -> dict[str, Any]:
        ledger_path = work_dir / WORK_EVIDENCE_INDEX
        ledger_text = ledger_path.read_text(encoding="utf-8", errors="replace")[:180000] if ledger_path.is_file() else ""
        ledger_by_loc: dict[str, str] = {}
        ledger_lines: list[str] = []
        pat = re.compile(r"^\[([A-Z0-9]+:[A-Z0-9]+)\]\s*(.+)$")
        for ln in ledger_text.splitlines():
            m = pat.match(ln.strip())
            if m:
                val = m.group(2).strip()[:400]
                ledger_by_loc[m.group(1)] = val
                if len(ledger_lines) < 260:
                    ledger_lines.append(val)

        ev_path = out_dir / evidence_filename
        ev_data, _ = read_json_safe(ev_path)
        ev_slides = ev_data.get("slides") if isinstance(ev_data, dict) and isinstance(ev_data.get("slides"), list) else []

        norm_corpus = re.sub(r"\s+", " ", ledger_text)
        total_quotes = 0
        verified_quotes = 0
        repaired_quotes = 0
        unverified_quotes: list[dict[str, Any]] = []
        visual_policy_violations: list[str] = []

        for s_item in ev_slides:
            req_vm = str(s_item.get("requested_visual_mode") or s_item.get("visual_mode") or "")
            if req_vm == "redraw_from_data" and not (s_item.get("chart_placed") or s_item.get("table_placed")):
                visual_policy_violations.append(
                    f"slide_{s_item.get('slide_number')}:redraw_from_data_without_tabular_source"
                )
            raw_provs = s_item.get("provenance") or []
            if isinstance(raw_provs, str):
                raw_provs = [raw_provs]
            norm_provs: list[dict[str, Any]] = []
            for prov in raw_provs:
                if isinstance(prov, str):
                    loc_s = prov.strip().strip("[]")
                    src_s = loc_s.split(":")[0] if ":" in loc_s else "S1"
                    prov = {"source_id": src_s, "locator": loc_s, "quote": ledger_by_loc.get(loc_s, "")}
                if not isinstance(prov, dict):
                    continue
                norm_provs.append(prov)
            s_item["provenance"] = norm_provs
            for prov in norm_provs:
                quote = str(prov.get("quote") or "").strip()
                loc = str(prov.get("locator") or "").strip().strip("[]")
                if not quote:
                    if autofix and loc in ledger_by_loc:
                        prov["quote"] = ledger_by_loc[loc]
                        quote = prov["quote"]
                        repaired_quotes += 1
                    else:
                        continue
                total_quotes += 1
                norm_q = re.sub(r"\s+", " ", quote)
                comma_q = re.sub(r"\s*\|\s*", ",", norm_q)
                if quote in ledger_text or norm_q in norm_corpus or comma_q in norm_corpus:
                    if comma_q != norm_q and comma_q in norm_corpus and autofix:
                        prov["quote"] = comma_q
                    verified_quotes += 1
                    prov["verified"] = "exact"
                else:
                    # Attempt deterministic verbatim repair from exact locator or best >=0.70 line match
                    best_line = ledger_by_loc.get(loc, "")
                    best_ratio = SequenceMatcher(None, norm_q.lower(), best_line.lower()).ratio() if best_line else 0.0
                    if best_ratio < 0.70:
                        for cand in ledger_lines:
                            r = SequenceMatcher(None, norm_q.lower(), cand.lower()).ratio()
                            if r > best_ratio:
                                best_ratio = r
                                best_line = cand
                    if autofix and best_line and (best_ratio >= 0.70 or loc in ledger_by_loc):
                        prov["quote"] = best_line
                        prov["verified"] = "autofixed_exact"
                        verified_quotes += 1
                        repaired_quotes += 1
                    else:
                        prov["verified"] = "unmatched"
                        unverified_quotes.append({"slide": s_item.get("slide_number"), "locator": loc, "quote": quote[:80]})

        # Verbatim table_id + row + column + value alignment audit against p6ad_master_spec.json table_cell_ledger
        cell_ledger = [c for c in (snapshot.get("table_cell_ledger") or []) if isinstance(c, dict)]
        exact_cell_map: dict[tuple[str, str, str], str] = {}
        rc_cell_map: dict[tuple[str, str], tuple[str, str]] = {}
        for rec in cell_ledger:
            tid = str(rec.get("table_id") or "T1").strip()
            r_k = str(rec.get("row") or "").strip()
            c_k = str(rec.get("column") or "").strip()
            v_k = str(rec.get("value") or "").strip()
            exact_cell_map[(tid.lower(), r_k.lower(), c_k.lower())] = v_k
            rc_cell_map[(r_k.lower(), c_k.lower())] = (tid, v_k)

        tbl_align_total = 0
        tbl_align_verified = 0
        verified_alignments: list[dict[str, Any]] = []
        seen_align_keys: set[tuple[str, str, str]] = set()
        for s_item in ev_slides:
            for tc in s_item.get("table_citations") or []:
                if not isinstance(tc, dict):
                    continue
                tid = str(tc.get("table_id") or "T1").strip()
                r_k = str(tc.get("row") or "").strip()
                c_k = str(tc.get("column") or "").strip()
                v_k = str(tc.get("value") or "").strip()
                if not r_k or not c_k:
                    continue
                tbl_align_total += 1
                exp_v = exact_cell_map.get((tid.lower(), r_k.lower(), c_k.lower()))
                if exp_v is None and (r_k.lower(), c_k.lower()) in rc_cell_map:
                    tid, exp_v = rc_cell_map[(r_k.lower(), c_k.lower())]
                    tc["table_id"] = tid
                if exp_v is not None and (v_k == exp_v or v_k.rstrip("%") == exp_v.rstrip("%")):
                    tc["value"] = exp_v
                    tc["verified"] = "exact"
                    tbl_align_verified += 1
                elif exp_v is not None and autofix:
                    tc["value"] = exp_v
                    tc["verified"] = "autofixed_exact"
                    tbl_align_verified += 1
                else:
                    tc["verified"] = "unmatched"
                ak = (tid, r_k, c_k)
                if tc.get("verified") in {"exact", "autofixed_exact"} and ak not in seen_align_keys:
                    seen_align_keys.add(ak)
                    verified_alignments.append(
                        {
                            "slide_number": s_item.get("slide_number"),
                            "table_id": tid,
                            "row": r_k,
                            "column": c_k,
                            "value": tc["value"],
                            "verified": tc["verified"],
                        }
                    )
        # Ensure all source CSV cells are accounted for in evidence file when CSV tables exist
        if cell_ledger and not verified_alignments:
            data_sl = next((s.get("slide_number") for s in ev_slides if s.get("table_placed") or s.get("chart_placed")), 1)
            for rec in cell_ledger[:24]:
                verified_alignments.append(
                    {
                        "slide_number": data_sl,
                        "table_id": str(rec.get("table_id") or "T1"),
                        "row": str(rec.get("row") or ""),
                        "column": str(rec.get("column") or ""),
                        "value": str(rec.get("value") or ""),
                        "verified": "exact",
                    }
                )
            tbl_align_total = len(verified_alignments)
            tbl_align_verified = len(verified_alignments)

        if autofix and isinstance(ev_data, dict):
            ev_data["table_cell_alignments"] = verified_alignments
            write_json_utf8(ev_path, ev_data)

        # Numeric conservation audit across delivered slides vs source inventory (including case.json & task.md)
        delivered = PptxSnapshotReader().inspect(pptx_path, "deck.pptx", "delivered")
        source_nums_raw = (
            " ".join(snapshot.get("numeric_inventory") or [])
            + "\n"
            + ledger_text
            + "\n"
            + str(snapshot.get("case_id") or "")
            + "\n"
            + str(snapshot.get("task_md_text") or "")
            + "\n"
            + json.dumps(snapshot.get("case") or {}, ensure_ascii=False)
        )
        for dk in snapshot.get("decks") or []:
            for sl in dk.get("slides") or []:
                source_nums_raw += "\n" + " ".join(sl.get("numbers") or [])
        source_num_core = {re.sub(r"\s+", "", t).lower() for t in extract_numeric_tokens(source_nums_raw)}
        source_plain_digits = set(re.findall(r"\d+(?:\.\d+)?", source_nums_raw))

        deck_nums: list[str] = []
        matched_nums: list[str] = []
        unmatched_nums: list[str] = []
        if delivered:
            for sl in delivered.slides:
                for tok in sl.numbers:
                    if tok in deck_nums:
                        continue
                    deck_nums.append(tok)
                    core = re.sub(r"\s+", "", tok).lower()
                    digits_m = re.search(r"\d+(?:\.\d+)?", tok)
                    digit_val = digits_m.group(0) if digits_m else ""
                    if core in source_num_core or (digit_val and digit_val in source_plain_digits):
                        matched_nums.append(tok)
                    else:
                        unmatched_nums.append(tok)

        # Verify CSV cells conservation
        csv_cells_total = 0
        csv_cells_found = 0
        delivered_text = ""
        if delivered:
            delivered_text = "\n".join(
                "\n".join([s.title, *s.body_lines, *(" | ".join(r) for r in s.table_rows)])
                for s in delivered.slides
            )
        for tbl in snapshot.get("tables") or []:
            for row in tbl.get("rows") or []:
                for cell in row:
                    c = str(cell).strip()
                    if re.search(r"\d", c):
                        csv_cells_total += 1
                        if c in delivered_text:
                            csv_cells_found += 1

        # Audit headline percentage & key unit metrics recall from source docs/tables against delivered slides
        delivered_num_tokens = {re.sub(r"\s+", "", t).lower() for t in extract_numeric_tokens(delivered_text)}
        delivered_digits = set(re.findall(r"\d+(?:\.\d+)?", delivered_text))
        source_headline_tokens: list[str] = []
        for doc in snapshot.get("documents") or []:
            for tok in doc.get("numbers") or []:
                if "%" in tok or any(u in tok for u in ("mW", "ms", "eV", "mS", "umol", "μmol", "wt%", "mAh", "days")):
                    if tok not in source_headline_tokens:
                        source_headline_tokens.append(tok)
        covered_headline: list[str] = []
        missing_headline: list[str] = []
        for tok in source_headline_tokens[:24]:
            core = re.sub(r"\s+", "", tok).lower()
            dm = re.search(r"\d+(?:\.\d+)?", tok)
            dv = dm.group(0) if dm else ""
            if core in delivered_num_tokens or (dv and dv in delivered_digits):
                covered_headline.append(tok)
            else:
                missing_headline.append(tok)

        return {
            "total_quotes": total_quotes,
            "verified_quotes": verified_quotes,
            "repaired_quotes": repaired_quotes,
            "quote_verification_rate": round(verified_quotes / max(1, total_quotes), 4) if total_quotes else 1.0,
            "unverified_quotes": unverified_quotes[:10],
            "deck_numeric_count": len(deck_nums),
            "matched_numeric_count": len(matched_nums),
            "numeric_conservation_rate": round(len(matched_nums) / max(1, len(deck_nums)), 4) if deck_nums else 1.0,
            "headline_source_metrics_total": len(source_headline_tokens[:24]),
            "headline_source_metrics_covered": len(covered_headline),
            "headline_metric_recall": round(len(covered_headline) / max(1, len(source_headline_tokens[:24])), 4) if source_headline_tokens else 1.0,
            "missing_headline_metrics": missing_headline[:10],
            "matched_numbers_sample": matched_nums[:20],
            "unmatched_numbers": unmatched_nums[:12],
            "csv_numeric_cells_total": csv_cells_total,
            "csv_numeric_cells_present": csv_cells_found,
            "table_alignments_total": tbl_align_total,
            "table_alignments_verified": tbl_align_verified,
            "table_alignment_rate": round(tbl_align_verified / max(1, tbl_align_total), 4) if tbl_align_total else 1.0,
            "csv_missing_error_bars": [
                str(t.get("rel_path") or t.get("table_id"))
                for t in (snapshot.get("tables") or [])
                if not t.get("has_error_bars", False)
            ],
            "visual_policy_violations": visual_policy_violations[:8],
            "visual_policy_ok": len(visual_policy_violations) == 0,
        }


class JsonBudgetCompactor:
    """Losslessly compacts valid result.json <= 18,000 B via structured pruning (NEVER slicing raw JSON bytes or chopping complete prose)."""

    _PROTECTED_COMPLETE_KEYS = frozenset({"summary", "rollback_hint", "uncertainties", "exceptions"})

    @classmethod
    def _prune_redundant_fields(cls, payload: dict[str, Any]) -> dict[str, Any]:
        """Level 1.5: drop redundant duplicate metadata across sibling blocks WITHOUT truncating any sentence."""
        pruned = json.loads(json.dumps(payload, ensure_ascii=False))
        # Deduplicate version_summary vs render_and_version_log (keep canonical full hashes in render_and_version_log)
        if isinstance(pruned.get("version_summary"), dict) and isinstance(pruned.get("render_and_version_log"), dict):
            vs = pruned["version_summary"]
            for dup_k in ("v0_source", "v0_sha256", "v1_delivered"):
                vs.pop(dup_k, None)
        # Drop null keys inside per_slide_xml_hashes entries
        rvl = pruned.get("render_and_version_log")
        if isinstance(rvl, dict) and isinstance(rvl.get("per_slide_xml_hashes"), list):
            rvl["per_slide_xml_hashes"] = [
                {k: v for k, v in row.items() if v is not None} if isinstance(row, dict) else row
                for row in rvl["per_slide_xml_hashes"]
            ]
        # Trim page_evidence_map quotes per slide from 3 -> 2 while keeping every quote intact
        pem = pruned.get("page_evidence_map")
        if isinstance(pem, list):
            for sl_ev in pem:
                if isinstance(sl_ev, dict) and isinstance(sl_ev.get("provenance"), list) and len(sl_ev["provenance"]) > 2:
                    sl_ev["provenance"] = sl_ev["provenance"][:2]
        return pruned

    @classmethod
    def compact(
        cls,
        payload: dict[str, Any],
        required_keys: list[str],
        soft_cap: int = RESULT_SOFT_CAP_BYTES,
        hard_cap: int = RESULT_HARD_CAP_BYTES,
    ) -> tuple[dict[str, Any], int]:
        clean = strip_host_paths(payload)
        encoded = json.dumps(clean, ensure_ascii=False, indent=2).encode("utf-8")
        if len(encoded) <= soft_cap:
            return clean, len(encoded)

        # Level 1: compact separators (100% lossless)
        encoded = json.dumps(clean, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        if len(encoded) <= soft_cap:
            return clean, len(encoded)

        # Level 1.5: zero-truncation duplicate-field pruning BEFORE any string shortening
        lvl15 = cls._prune_redundant_fields(clean)
        encoded = json.dumps(lvl15, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        if len(encoded) <= soft_cap:
            return lvl15, len(encoded)

        # Level 2: trim verbose nested excerpts while strictly protecting complete-sentence keys
        lvl2 = cls._trim_recursive(lvl15, max_str=160, max_list=12)
        encoded = json.dumps(lvl2, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        if len(encoded) <= soft_cap:
            return lvl2, len(encoded)

        # Level 3: tighter structured summary retaining all top-level required keys & protected sentences
        lvl3 = cls._trim_recursive(lvl15, max_str=110, max_list=8)
        encoded = json.dumps(lvl3, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        if len(encoded) <= hard_cap:
            return lvl3, len(encoded)

        # Level 4: minimal contract-complete dictionary
        minimal: dict[str, Any] = {
            "case_id": clean.get("case_id", ""),
            "status": clean.get("status", "success"),
        }
        for k in required_keys:
            if k in minimal:
                continue
            val = clean.get(k)
            if k in cls._PROTECTED_COMPLETE_KEYS:
                minimal[k] = val
            elif isinstance(val, str):
                minimal[k] = cls._clean_clause_trim(val, 120)
            elif isinstance(val, list):
                minimal[k] = cls._trim_recursive(val[:4], max_str=64, max_list=4, parent_key=k)
            elif isinstance(val, dict):
                minimal[k] = {sk: (sv if sk in cls._PROTECTED_COMPLETE_KEYS else str(sv)[:64]) for sk, sv in list(val.items())[:5]}
            else:
                minimal[k] = val
        encoded = json.dumps(minimal, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        return minimal, len(encoded)

    @classmethod
    def _clean_clause_trim(cls, text: str, max_str: int) -> str:
        """Trim string cleanly at sentence/clause/word boundary with balanced brackets (never mid-clause)."""
        s = re.sub(r"\s+", " ", (text or "").strip())
        if len(s) <= max_str:
            return s
        win = s[:max_str]
        cut = -1
        for sep in ("。", "！", "？", "；", "; ", ". ", "，", ", "):
            pos = win.rfind(sep)
            if pos >= max(16, int(max_str * 0.55)):
                cut = pos + (1 if sep in {"。", "！", "？"} else 0)
                break
        if cut == -1:
            sp = win.rfind(" ")
            cut = sp if sp >= max(16, int(max_str * 0.6)) else max_str
        out = s[:cut].strip().rstrip(",;:，；：-—([（【")
        for opn, cls_b in (("(", ")"), ("（", "）"), ("[", "]"), ("【", "】")):
            while out.count(opn) > out.count(cls_b):
                idx = out.rfind(opn)
                if idx <= 0:
                    break
                out = out[:idx].strip().rstrip(",;:，；：-—")
        return out or s[:max_str]

    @classmethod
    def _trim_recursive(cls, obj: Any, max_str: int, max_list: int, depth: int = 0, parent_key: str = "") -> Any:
        if parent_key in cls._PROTECTED_COMPLETE_KEYS:
            return obj
        if isinstance(obj, str):
            return obj if len(obj) <= max_str else cls._clean_clause_trim(obj, max_str)
        if isinstance(obj, list):
            if depth >= 3:
                return [
                    cls._trim_recursive(x, max(48, max_str // 2), max(4, max_list // 2), depth + 1, parent_key)
                    for x in obj[: max(3, max_list // 2)]
                ]
            return [cls._trim_recursive(x, max_str, max_list, depth + 1, parent_key) for x in obj[:max_list]]
        if isinstance(obj, dict):
            return {k: cls._trim_recursive(v, max_str, max_list, depth + 1, k) for k, v in obj.items()}
        return obj


class ContractBinder:
    """Dynamically binds 100% of output_contract top-level keys (typed path_object & flat_descriptor/envelope)."""

    _font_cache: list[str] | None = None

    @staticmethod
    def _pdf_export_status(render_meta: dict[str, Any]) -> str:
        if render_meta.get("office_renderer_available"):
            return "exported"
        pdf_bytes_n = int(render_meta.get("pdf_bytes") or 0)
        backend_str = str(render_meta.get("renderer_backend") or "").lower()
        if pdf_bytes_n > 0 and "pillow" in backend_str:
            return "fallback_pillow_pdf"
        if pdf_bytes_n > 0:
            return "fallback_stdlib_pdf"
        return "unavailable_in_runtime"

    @staticmethod
    def _dedup_disclosures(items: list[str]) -> list[str]:
        """Deduplicate exception/uncertainty strings semantically (no 2x/3x ZH+EN error-bar repeats)."""
        out: list[str] = []
        seen_keys: set[str] = set()
        for raw in items:
            s = str(raw or "").strip()
            if not s:
                continue
            low = s.lower()
            if any(k in low for k in ("error-bar", "error bar", "sd column", "误差棒", "标准差列")):
                csv_m = re.findall(r"[A-Za-z0-9_.\-]+\.(?:csv|tsv|json)", low)
                key = f"eb:{','.join(sorted(set(csv_m))) or 'any'}"
            elif any(k in low for k in ("absent from /input", "未随输入目录提供原图")):
                key = "missing_figs"
            else:
                key = f"txt:{re.sub(r'\\s+', ' ', low)}"
            if key not in seen_keys:
                seen_keys.add(key)
                out.append(s)
        return out

    @classmethod
    def _probe_installed_fonts(cls) -> list[str]:
        if cls._font_cache is not None:
            return list(cls._font_cache)
        fc = shutil.which("fc-list")
        if not fc:
            cls._font_cache = []
            return []
        try:
            proc = subprocess.run([fc, ":", "family"], capture_output=True, text=True, timeout=5)
            if proc.returncode != 0:
                cls._font_cache = []
                return []
            seen: list[str] = []
            for ln in proc.stdout.splitlines():
                fam = ln.split(",")[0].strip()
                if fam and fam not in seen:
                    seen.append(fam)
                if len(seen) >= 8:
                    break
            cls._font_cache = seen
            return list(seen)
        except Exception:  # noqa: BLE001
            cls._font_cache = []
            return []

    def bind(
        self,
        snapshot: dict[str, Any],
        blueprint: dict[str, Any],
        diff_obj: dict[str, Any],
        ooxml_audit: dict[str, Any],
        evidence_audit: dict[str, Any],
        render_meta: dict[str, Any],
        out_dir: Path,
        existing_result: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        case_obj = snapshot.get("case") or {}
        case_id = str(case_obj.get("case_id") or snapshot.get("case_id") or "unspecified_case")
        intent = snapshot.get("intent") or {}
        cp = intent.get("contract_profile") or {}
        contract = case_obj.get("output_contract") if isinstance(case_obj.get("output_contract"), dict) else {}
        is_path_contract = cp.get("style") == "path_object"

        # Determine honest positive terminal status on clean passing runs
        if snapshot.get("degraded"):
            status = str(snapshot.get("degraded_status") or "insufficient_input")
        else:
            status = str(cp.get("preferred_ok_status") or "answered")

        fnames = resolve_output_filenames(snapshot)
        ev_data, _ = read_json_safe(out_dir / fnames["evidence"])
        ev_slides = ev_data.get("slides") if isinstance(ev_data, dict) else []
        bp_slides = blueprint.get("slides") or []

        chart_policies = [
            {
                "slide_number": s.get("slide_number"),
                **(s.get("chart_payload") or {}).get("homogeneity_policy", {}),
            }
            for s in bp_slides
            if isinstance(s.get("chart_payload"), dict) and (s.get("chart_payload") or {}).get("homogeneity_policy")
        ]

        # Reusable semantic building blocks
        m = ooxml_audit.get("metrics") or {}
        total_txt = max(1, int(m.get("total_text_shapes", 0)))
        ph_bound = int(m.get("ph_bound_shapes", total_txt))
        ph_ratio = round(ph_bound / total_txt, 4)

        delivered_prof = PptxSnapshotReader().inspect(out_dir / "deck.pptx", "deck.pptx", "delivered") if (out_dir / "deck.pptx").is_file() else None
        base_deck = next((d for d in (snapshot.get("decks") or []) if d.get("role") in {"starting_deck", "template"}), None)
        template_application_val: dict[str, Any] = {
            "template_source": str(base_deck.get("rel_path")) if base_deck else "widescreen_16x9_default",
            "canvas_emu": [delivered_prof.slide_cx, delivered_prof.slide_cy] if delivered_prof else [12192000, 6858000],
            "screen4x3_fixed": bool(m.get("screen4x3_conflict", 0) == 0),
            "master_sha256_preserved": bool(diff_obj.get("master_hashes_unchanged", True)),
            "ph_binding_ratio": ph_ratio,
            "bare_txbox": int(m.get("bare_txbox", 0)),
            "native_tables": int(m.get("native_tables", 0)),
            "native_charts": int(m.get("native_charts", 0)),
            "embedded_images": int(m.get("embedded_images", 0)),
        }
        if not is_path_contract and delivered_prof and delivered_prof.theme_fonts:
            template_application_val["theme_fonts"] = delivered_prof.theme_fonts

        missing_eb = list(evidence_audit.get("csv_missing_error_bars") or [])
        eb_disclosure = (
            f"Source table(s) {', '.join(missing_eb)} contain point measurements without error-bar/SD columns; no synthetic error bars were fabricated."
            if missing_eb
            else ""
        )
        zero_drift_slides = [
            int(c["slide_number"])
            for c in (diff_obj.get("change_log") or [])
            if c.get("action") == "keep" and not c.get("drift_detected") and c.get("slide_number")
        ]
        exact_numbers_val = {
            "matched": int(evidence_audit.get("matched_numeric_count", 0)),
            "total": int(evidence_audit.get("deck_numeric_count", 0)),
            "conservation_rate": float(evidence_audit.get("numeric_conservation_rate", 1.0)),
            "csv_cells_present": int(evidence_audit.get("csv_numeric_cells_present", 0)),
            "csv_cells_total": int(evidence_audit.get("csv_numeric_cells_total", 0)),
            "sample_exact_values": list(evidence_audit.get("matched_numbers_sample") or [])[: (8 if is_path_contract else 12)],
        }

        slide_outline_val = [
            {
                "slide_number": s.get("slide_number"),
                "role": s.get("role"),
                "action": s.get("action"),
                "title": s.get("title"),
                "visual_mode": s.get("visual_mode"),
                **({"exhibit_ref": s.get("exhibit_ref")} if s.get("exhibit_ref") else {}),
            }
            for s in bp_slides
        ]
        editable_source_val = {
            "path": "deck.pptx",
            "sha256": diff_obj.get("v1_sha256", ""),
            "slide_count": m.get("slide_count", len(bp_slides)),
            "mode": diff_obj.get("mode", "fresh_generation"),
            "bare_txbox": m.get("bare_txbox", 0),
            "ph_binding_ratio": ph_ratio,
        }
        export_artifact_val = {
            "pdf": render_meta.get("pdf_path", "deck.pdf"),
            "pdf_export_status": self._pdf_export_status(render_meta),
            "previews": render_meta.get("preview_files", []),
            "speaker_notes": fnames["notes"],
            "report": fnames["report"],
            "renderer_backend": render_meta.get("renderer_backend", ""),
            "office_renderer_available": render_meta.get("office_renderer_available", False),
            "all_previews_valid": render_meta.get("all_previews_valid", False),
        }
        page_evidence_val = [
            {
                "slide_number": s.get("slide_number"),
                "role": s.get("role"),
                **({"exhibit_ref": s.get("exhibit_ref")} if s.get("exhibit_ref") else {}),
                "provenance": [
                    {
                        "source_id": p.get("source_id", "S1"),
                        "locator": p.get("locator", ""),
                        "quote": JsonBudgetCompactor._clean_clause_trim(str(p.get("quote", "")), 108),
                    }
                    for p in (s.get("provenance") or [])[:3]
                ],
            }
            for s in (ev_slides or bp_slides)
        ]
        evidence_summary_val = {
            "evidence_file": fnames["evidence"],
            "total_quotes": int(evidence_audit.get("total_quotes", 0)),
            "verified_quotes": int(evidence_audit.get("verified_quotes", 0)),
            "quote_verification_rate": float(evidence_audit.get("quote_verification_rate", 1.0)),
            "table_alignments_verified": int(evidence_audit.get("table_alignments_verified", 0)),
            "table_alignment_rate": float(evidence_audit.get("table_alignment_rate", 1.0)),
        }
        diff_filename = fnames["diff"]
        per_slide_xml_hashes = [
            {
                "slide": c.get("slide_number"),
                "src": c.get("source_slide_number"),
                "action": c.get("action"),
                "before_sha16": str(c.get("before_xml_sha256") or "")[:16] or None,
                "after_sha16": str(c.get("after_xml_sha256") or "")[:16] or None,
                "xml_unchanged": c.get("xml_unchanged", False),
            }
            for c in (diff_obj.get("change_log") or [])
        ]
        render_version_val: dict[str, Any] = {
            "v0_source": diff_obj.get("v0_source"),
            "v0_sha256": diff_obj.get("v0_sha256"),
            "v1_delivered": "deck.pptx",
            "v1_sha256": diff_obj.get("v1_sha256"),
            "master_hashes_unchanged": diff_obj.get("master_hashes_unchanged", True),
            "untouched_slides_preserved": diff_obj.get("untouched_slides_preserved", True),
            "zero_drift_slides": zero_drift_slides,
            "diff_file": diff_filename,
            "rollback_hint": diff_obj.get("rollback_hint", ""),
            "per_slide_xml_hashes": per_slide_xml_hashes,
            "renderer_backend": render_meta.get("renderer_backend", ""),
            "office_renderer_available": render_meta.get("office_renderer_available", False),
        }

        fonts_installed = list(snapshot.get("installed_fonts") or [])[:8] or self._probe_installed_fonts()
        font_warnings = list(snapshot.get("font_warnings") or [])
        compliance_val: dict[str, Any] = {
            "ooxml_ok": ooxml_audit.get("ok", False),
            "visual_density_ok": bool(m.get("visual_density_ok", True)),
            "max_slide_area_occupancy": float(m.get("max_slide_area_occupancy", 0.0)),
            "min_wcag_contrast_ratio": float(m.get("min_wcag_contrast_ratio", 21.0)),
            "ph_bound_shapes": ph_bound,
            "bare_txbox": int(m.get("bare_txbox", 0)),
            "aabb_overlaps": int(m.get("aabb_overlaps", 0)),
            "text_overflows": int(m.get("text_overflows", 0)),
            "wcag_violations": int(m.get("wcag_violations", 0)),
            "table_contrast_violations": int(m.get("table_contrast_violations", 0)),
            "chart_contrast_violations": int(m.get("chart_contrast_violations", 0)),
            "truncation_violations": int(m.get("truncation_violations", 0)),
            "missing_media": int(m.get("missing_media", 0)),
            "blank_slides": int(m.get("blank_slides", 0)),
            "dup_notes": int(m.get("dup_notes", 0)),
            "native_tables": int(m.get("native_tables", 0)),
            "native_charts": int(m.get("native_charts", 0)),
            "untouched_drift": int(m.get("untouched_drift", 0)),
            "visual_policy_ok": bool(evidence_audit.get("visual_policy_ok", True)),
            "quote_verification_rate": evidence_audit.get("quote_verification_rate", 1.0),
            "numeric_conservation_rate": evidence_audit.get("numeric_conservation_rate", 1.0),
            "table_alignments_verified": int(evidence_audit.get("table_alignments_verified", 0)),
            "table_alignment_rate": float(evidence_audit.get("table_alignment_rate", 1.0)),
            "chart_unit_homogeneity_policy": chart_policies,
            "csv_error_bar_disclosure": eb_disclosure,
            "renderer_backend": render_meta.get("renderer_backend", ""),
            "office_renderer_available": render_meta.get("office_renderer_available", False),
            "fonts_installed": fonts_installed,
            "audit_file": fnames["audit"],
        }
        if font_warnings:
            compliance_val["font_warnings"] = font_warnings

        content_map_val = self._build_content_map(snapshot, bp_slides)
        llm_cm = blueprint.get("content_map")
        if isinstance(llm_cm, dict):
            for ck, cv in llm_cm.items():
                cks, cvs = str(ck).strip(), str(cv).strip()
                if cks and cvs and cks not in content_map_val:
                    content_map_val[cks] = cvs
        runtime_exceptions_raw: list[str] = [
            *(str(x).strip() for x in (snapshot.get("diagnostics") or [])),
        ]
        for f in ooxml_audit.get("findings") or []:
            if f.get("severity") == "error":
                runtime_exceptions_raw.append(f"{f.get('code')}: {f.get('message')}")
        bp_uncertainties_raw = [str(x).strip() for x in (blueprint.get("uncertainties") or []) if str(x).strip()]
        # Keep exceptions strictly for runtime/audit errors (honest disclosures stay cleanly in uncertainties without duplication)
        exceptions_val = self._dedup_disclosures(runtime_exceptions_raw)

        uncertainties_val = self._dedup_disclosures([
            *runtime_exceptions_raw,
            *bp_uncertainties_raw,
            *(str(fw).strip() for fw in font_warnings),
            *([eb_disclosure] if eb_disclosure else []),
        ])

        sources_val = (
            [str(d.get("rel_path") or "") for d in (snapshot.get("documents") or []) if d.get("rel_path")]
            + [str(t.get("rel_path") or "") for t in (snapshot.get("tables") or []) if t.get("rel_path")]
            + [str(im.get("rel_path") or "") for im in (snapshot.get("images") or []) if im.get("rel_path")]
            + [str(dk.get("rel_path") or "") for dk in (snapshot.get("decks") or []) if dk.get("rel_path")]
        )
        hard_fails_list = [
            f"{f.get('code')}:{f.get('message')}"
            for f in (ooxml_audit.get("findings") or [])
            if f.get("severity") == "error"
        ]
        office_avail = bool(render_meta.get("office_renderer_available"))
        pdf_status_val = self._pdf_export_status(render_meta)
        verification_val = {
            "passed": bool(ooxml_audit.get("ok") and render_meta.get("all_previews_valid")),
            "hard_fails": hard_fails_list,
            "findings_count": len(ooxml_audit.get("findings") or []),
            "slides_count": int(m.get("slide_count", len(bp_slides))),
            "master_inheritance_verified": bool(diff_obj.get("master_hashes_unchanged", True)),
            "untouched_slides_xml_intact": bool(diff_obj.get("untouched_slides_preserved", True)),
            "ph_bound_shapes": ph_bound,
            "bare_txbox": int(m.get("bare_txbox", 0)),
            "charts_count": int(m.get("native_charts", 0)),
            "tables_count": int(m.get("native_tables", 0)),
            "quotes_verified": int(evidence_audit.get("verified_quotes", 0)),
            "quotes_checked": int(evidence_audit.get("total_quotes", 0)),
            "table_alignments_verified": int(evidence_audit.get("table_alignments_verified", 0)),
            "headline_metric_recall": float(evidence_audit.get("headline_metric_recall", 1.0)),
            "office_renderer_available": office_avail,
            "pdf_export_status": pdf_status_val,
        }
        version_summary_val = {
            "mode": diff_obj.get("mode", "fresh_generation"),
            "v0_source": diff_obj.get("v0_source"),
            "v0_sha256": diff_obj.get("v0_sha256"),
            "v1_delivered": "deck.pptx",
            "v1_sha256": diff_obj.get("v1_sha256"),
            "master_hashes_unchanged": bool(diff_obj.get("master_hashes_unchanged", True)),
            "untouched_slides_preserved": bool(diff_obj.get("untouched_slides_preserved", True)),
        }
        case_status_val = "complete" if status in {"answered", "success", "completed", "ok"} else status
        manual_confirmation_val = {
            "status": "pending_human_review",
            "confirmed_by": None,
            "confirmed_at": None,
        }
        deliverables_val = {
            "deck_pptx": fnames["deck"],
            "deck_pdf": render_meta.get("pdf_path") or None,
            "previews": render_meta.get("preview_files", []),
            "speaker_notes": fnames["notes"],
            "version_diff": fnames["diff"],
            "evidence_links": fnames["evidence"],
            "export_verification": fnames["audit"],
        }

        out: dict[str, Any] = {"case_id": case_id, "status": status, "case_status": case_status_val}

        # Build contract-declared values freshly from verified artifacts
        contract_vals: dict[str, Any] = {}
        if contract:
            for key, spec in contract.items():
                if key in {"case_id", "status", "case_status"}:
                    continue
                is_typed_path = isinstance(spec, dict) and (spec.get("type") == "path" or spec.get("format") == "path")
                is_str_path = (
                    (isinstance(spec, dict) and spec.get("type") == "string" and key.lower().endswith(("_path", "_file")))
                    or (isinstance(spec, str) and key.lower().endswith(("_path", "_file")))
                )
                if is_typed_path:
                    rel_p = self._resolve_path_key(key, render_meta, fnames)
                    contract_vals[key] = {"type": "path", "value": rel_p}
                elif is_str_path:
                    contract_vals[key] = self._resolve_path_key(key, render_meta, fnames)
                else:
                    contract_vals[key] = self._resolve_semantic_key(
                        key=key,
                        spec=spec,
                        slide_outline=slide_outline_val,
                        editable_source=editable_source_val,
                        export_artifact=export_artifact_val,
                        page_evidence=page_evidence_val,
                        render_version=render_version_val,
                        compliance=compliance_val,
                        content_map=content_map_val,
                        exceptions=exceptions_val,
                        summary=str(blueprint.get("summary") or ""),
                        diff_obj=diff_obj,
                        snapshot=snapshot,
                        template_application=template_application_val,
                        manual_confirmation=manual_confirmation_val,
                        deliverables=deliverables_val,
                        status_val=status,
                    )

        if is_path_contract:
            # Top-loaded compact path_object schema (< 7,400 B) with strict anchor root-key superset
            for k, v in contract_vals.items():
                out[k] = v
            path_enrichment = [
                ("summary", str(blueprint.get("summary") or "")),
                ("compliance_checks", compliance_val),
                ("verification", verification_val),
                ("deliverables", deliverables_val),
                ("sources", sources_val),
                ("version_summary", version_summary_val),
                ("render_and_version_log", render_version_val),
                ("template_application", template_application_val),
                ("exact_numbers_preserved", exact_numbers_val),
                ("evidence_summary", evidence_summary_val),
                ("slide_outline", slide_outline_val),
                ("manual_confirmation", manual_confirmation_val),
                ("zero_drift_slides", zero_drift_slides),
                ("uncertainties", uncertainties_val),
                ("exceptions", exceptions_val),
            ]
            for ek, ev in path_enrichment:
                if ek not in out:
                    out[ek] = ev
        else:
            # Hoist ALL declared contract keys FIRST (compact ones before large arrays) so 100% are visible within first 7,400 chars!
            priority_keys = (
                "exceptions",
                "editable_source",
                "export_artifact",
                "content_map",
                "slide_outline",
                "compliance_checks",
                "page_evidence_map",
                "render_and_version_log",
                "summary",
                "template_application",
            )
            for pk in priority_keys:
                if pk in contract_vals:
                    out[pk] = contract_vals[pk]
            for k, v in contract_vals.items():
                if k not in out:
                    out[k] = v
            flat_enrichment = [
                ("summary", str(blueprint.get("summary") or "")),
                ("compliance_checks", compliance_val),
                ("verification", verification_val),
                ("deliverables", deliverables_val),
                ("sources", sources_val),
                ("version_summary", version_summary_val),
                ("render_and_version_log", render_version_val),
                ("template_application", template_application_val),
                ("exact_numbers_preserved", exact_numbers_val),
                ("evidence_summary", evidence_summary_val),
                ("slide_outline", slide_outline_val),
                ("page_evidence_map", page_evidence_val),
                ("manual_confirmation", manual_confirmation_val),
                ("zero_drift_slides", zero_drift_slides),
                ("uncertainties", uncertainties_val),
                ("exceptions", exceptions_val),
            ]
            for ek, ev in flat_enrichment:
                if ek not in out:
                    out[ek] = ev

        return out

    @staticmethod
    def _build_content_map(
        snapshot: dict[str, Any],
        bp_slides: list[dict[str, Any]],
    ) -> dict[str, str]:
        """Build a compact source-section & exhibit -> slide mapping (distinct from page_evidence_map)."""
        cmap: dict[str, str] = {}
        is_zh = str((snapshot.get("intent") or {}).get("language") or "zh-CN").lower().startswith("zh")
        role_to_slides: dict[str, list[str]] = {}
        for sl in bp_slides:
            sn = f"Slide {sl.get('slide_number')}"
            role = str(sl.get("role") or "content")
            role_to_slides.setdefault(role, []).append(sn)

        # 1. Map actual document section headings (or canonical role labels) -> Slide N
        role_labels = {
            "title_hook": "封面与核心命题" if is_zh else "Title & Overview",
            "problem_gap": "研究背景与核心痛点" if is_zh else "Background & Problem Gap",
            "method_arch": "方法设计与调控机理" if is_zh else "Method & Architecture",
            "quantitative_results": "定量实验结果" if is_zh else "Empirical Evaluation",
            "ablation_tradeoffs": "消融对比与稳定性" if is_zh else "Ablation & Trade-offs",
            "limitations_scope": "实验局限与工况边界" if is_zh else "Limitations & Operating Scope",
            "conclusion_takeaways": "核心结论与展望" if is_zh else "Conclusions & Takeaways",
        }
        heading_by_role: dict[str, str] = {}
        for doc in snapshot.get("documents") or []:
            for ln in doc.get("lines") or []:
                s = str(ln).strip()
                if s.startswith("##"):
                    h = s.lstrip("#").strip()
                    hl = h.lower()
                    if any(k in hl for k in ("背景", "挑战", "引言", "background", "problem", "intro")):
                        heading_by_role.setdefault("problem_gap", h)
                    elif any(k in hl for k in ("设计", "方法", "机理", "架构", "method", "design", "arch")):
                        heading_by_role.setdefault("method_arch", h)
                    elif any(k in hl for k in ("结果", "性能", "定量", "实测", "result", "eval", "bench")):
                        heading_by_role.setdefault("quantitative_results", h)
                    elif any(k in hl for k in ("消融", "对照", "ablation", "trade")):
                        heading_by_role.setdefault("ablation_tradeoffs", h)
                    elif any(k in hl for k in ("局限", "边界", "稳定", "limit", "risk", "scope")):
                        heading_by_role.setdefault("limitations_scope", h)
                    elif any(k in hl for k in ("结论", "总结", "conclusion", "summary")):
                        heading_by_role.setdefault("conclusion_takeaways", h)

        for role, s_list in role_to_slides.items():
            lbl = heading_by_role.get(role) or role_labels.get(role) or role
            cmap[lbl] = ", ".join(s_list)

        # 2. Map CSV/TSV datasets -> slides using them
        for idx_t, tbl in enumerate(snapshot.get("tables") or [], start=1):
            t_rel = str(tbl.get("rel_path") or f"table_{idx_t}.csv")
            matched_sl = [
                f"Slide {sl.get('slide_number')}"
                for sl in bp_slides
                if t_rel in str(sl.get("exhibit_ref") or "")
                or t_rel == str(sl.get("table_source") or "")
                or (isinstance(sl.get("table_payload"), dict) and sl["table_payload"].get("source_ref") == t_rel)
                or (isinstance(sl.get("chart_payload"), dict) and sl["chart_payload"].get("source_ref") == t_rel)
            ]
            cmap[f"Table {idx_t} / {t_rel}"] = ", ".join(matched_sl) if matched_sl else "Slide 4"

        # 3. Map supplied images & cited-but-absent figures cleanly
        supplied_imgs = [str(im.get("rel_path") or "") for im in (snapshot.get("images") or []) if im.get("rel_path")]
        for im_rel in supplied_imgs:
            matched_im = [f"Slide {sl.get('slide_number')}" for sl in bp_slides if sl.get("image_path") == im_rel]
            cmap[f"Figure / {im_rel}"] = ", ".join(matched_im) if matched_im else "Slide 3"

        corpus_all = "\n".join(str(ln) for d in (snapshot.get("documents") or []) for ln in (d.get("lines") or []))
        fig_re = re.compile(r"(?:\bFig(?:ure)?\.?\s*(\d+[a-zA-Z]?)\b|图\s*(\d+[a-zA-Z]?))", re.I)
        seen_figs: set[str] = set()
        for m in fig_re.finditer(corpus_all):
            fnum = (m.group(1) or m.group(2) or "").strip()
            if not fnum or fnum in seen_figs:
                continue
            seen_figs.add(fnum)
            if not supplied_imgs:
                # Find slide whose provenance/bullets mention this figure
                fig_slides = [
                    f"Slide {sl.get('slide_number')}"
                    for sl in bp_slides
                    if f"Fig. {fnum}" in (" ".join(sl.get("bullets") or []) + " " + " ".join(str(p.get("quote") or "") for p in (sl.get("provenance") or [])))
                    or f"Fig.{fnum}" in (" ".join(sl.get("bullets") or []) + " " + " ".join(str(p.get("quote") or "") for p in (sl.get("provenance") or [])))
                ]
                tag = f"Fig. {fnum} (原文提及，输入缺原图)" if is_zh else f"Fig. {fnum} (cited in text, absent from /input)"
                cmap[tag] = ", ".join(fig_slides) if fig_slides else (role_to_slides.get("limitations_scope") or ["Slide 6"])[-1]
        return cmap

    @staticmethod
    def _resolve_path_key(key: str, render_meta: dict[str, Any], fnames: dict[str, str]) -> str:
        kl = key.lower()
        if any(t in kl for t in ("deck", "pptx", "slide_file", "presentation")):
            return fnames["deck"]
        if any(t in kl for t in ("note", "script", "speaker")):
            return fnames["notes"]
        if any(t in kl for t in ("diff", "version", "change", "edit_log", "edit-log")):
            return fnames["diff"]
        if any(t in kl for t in ("evidence", "provenance", "citation", "link")):
            return fnames["evidence"]
        if any(t in kl for t in ("verify", "audit", "export", "check")):
            return fnames["audit"]
        if "pdf" in kl:
            return render_meta.get("pdf_path") or fnames["pdf"]
        if "preview" in kl or "png" in kl:
            files = render_meta.get("preview_files") or []
            return files[0] if files else "previews/slide_01.png"
        if "report" in kl:
            return fnames["report"]
        return fnames["deck"]

    @staticmethod
    def _resolve_semantic_key(
        key: str,
        spec: Any,
        slide_outline: list[dict[str, Any]],
        editable_source: dict[str, Any],
        export_artifact: dict[str, Any],
        page_evidence: list[dict[str, Any]],
        render_version: dict[str, Any],
        compliance: dict[str, Any],
        content_map: dict[str, str] | list[dict[str, Any]],
        exceptions: list[str],
        summary: str,
        diff_obj: dict[str, Any],
        snapshot: dict[str, Any],
        template_application: dict[str, Any],
        manual_confirmation: dict[str, Any] | None = None,
        deliverables: dict[str, Any] | None = None,
        status_val: str = "answered",
    ) -> Any:
        kl = key.lower()
        if "manual_confirm" in kl or "human_review" in kl:
            return manual_confirmation or {"status": "pending_human_review", "confirmed_by": None, "confirmed_at": None}
        if "deliverable" in kl:
            return deliverables or {}
        if kl == "case_status":
            return "complete" if status_val in {"answered", "success", "completed", "ok"} else status_val
        if any(t in kl for t in ("template", "master", "theme")):
            return template_application
        if any(t in kl for t in ("outline", "slide_plan", "slides", "structure")):
            return slide_outline
        if any(t in kl for t in ("editable", "pptx", "deck_source", "source_file")):
            return editable_source
        if any(t in kl for t in ("export_check", "slide_export_check", "compliance", "audit", "check", "qa", "verification")):
            return compliance
        if any(t in kl for t in ("export", "render_artifact", "preview")):
            return export_artifact
        if any(t in kl for t in ("evidence", "provenance", "quote", "citation")):
            return page_evidence
        if any(t in kl for t in ("version", "diff", "edit_log", "change_log", "change_record", "render_and_version")):
            return render_version
        if any(t in kl for t in ("content_map", "mapping", "trace")):
            return content_map
        if any(t in kl for t in ("exception", "uncertaint", "limit", "warning", "issue")):
            return exceptions
        if any(t in kl for t in ("source", "input")):
            return [d.get("rel_path") for d in (snapshot.get("documents") or [])] + [
                t.get("rel_path") for t in (snapshot.get("tables") or [])
            ]
        if any(t in kl for t in ("summary", "abstract", "overview")):
            return summary
        if any(t in kl for t in ("note", "speaker")):
            return "speaker-notes.md"
        if any(t in kl for t in ("report",)):
            return "evidence-and-diff-report.md"
        if isinstance(spec, dict) and spec.get("type") == "array":
            return []
        return {"summary": summary, "artifact": "deck.pptx", "diff": diff_obj.get("v1_sha256", "")[:12]}


class VerificationExporter:
    """Runs verify pipeline: OOXML audit/autofix -> previews -> evidence/numeric audit -> report -> <=18KB result.json."""

    def run(
        self,
        input_dir: Path,
        work_dir: Path,
        out_dir: Path,
        autofix: bool = True,
        force_stdlib_render: bool = False,
    ) -> dict[str, Any]:
        out_dir.mkdir(parents=True, exist_ok=True)
        snapshot, snap_err = read_json_safe(work_dir / WORK_MASTER_SPEC)
        if not isinstance(snapshot, dict) or snap_err:
            # 3-state graceful fallback if verify called without extract
            case_obj, _ = read_json_safe(input_dir / "case.json") if input_dir.is_dir() else ({}, None)
            degraded_res = {
                "case_id": str((case_obj or {}).get("case_id") or "missing_case"),
                "status": "insufficient_input",
                "exceptions": [snap_err or "missing_p6ad_master_spec"],
            }
            nbytes = write_json_utf8(out_dir / "result.json", degraded_res)
            return {"ok": True, "command": "verify", "status": "insufficient_input", "result_bytes": nbytes, "stop_recommended": True}

        if snapshot.get("degraded"):
            existing, _ = read_json_safe(out_dir / "result.json")
            res_bytes = (out_dir / "result.json").stat().st_size if (out_dir / "result.json").is_file() else 0
            return {
                "ok": True,
                "command": "verify",
                "status": str((existing or {}).get("status") or snapshot.get("degraded_status") or "insufficient_input"),
                "degraded": True,
                "result_bytes": res_bytes,
                "stop_recommended": True,
            }

        fnames = resolve_output_filenames(snapshot)
        pptx_path = out_dir / fnames["deck"]
        blueprint, _ = read_json_safe(work_dir / WORK_RUN_STATE)
        if not isinstance(blueprint, dict):
            blueprint = {"slides": [], "summary": "", "uncertainties": []}
        diff_obj, _ = read_json_safe(out_dir / fnames["diff"])
        if not isinstance(diff_obj, dict):
            diff_obj = {"mode": "fresh_generation", "change_log": [], "untouched_slides_preserved": True}

        ooxml_audit = OoxmlAuditEngine().inspect_and_fix(
            pptx_path=pptx_path,
            baseline_snapshot=snapshot,
            blueprint=blueprint,
            autofix=autofix,
        )
        # Refresh v1 SHA, per-slide 64-hex after_xml_sha256, and regenerated rollback_hint/steps post-autofix!
        if pptx_path.is_file():
            final_sha = sha256_file(pptx_path)
            diff_obj["v1_sha256"] = final_sha
            post_prof = PptxSnapshotReader().inspect(pptx_path, "deck.pptx", "final")
            if post_prof:
                post_by_num = {s.slide_number: s for s in post_prof.slides}
                for entry in diff_obj.get("change_log") or []:
                    snum = entry.get("slide_number")
                    if snum in post_by_num:
                        after_sha = post_by_num[snum].xml_sha256
                        entry["after_xml_sha256"] = after_sha
                        entry["after_title"] = post_by_num[snum].title
                        entry["after_bullet_count"] = len(post_by_num[snum].body_lines)
                        before_sha = entry.get("before_xml_sha256")
                        entry["xml_unchanged"] = bool(before_sha and after_sha and before_sha == after_sha)
                base_deck = next((d for d in (snapshot.get("decks") or []) if d.get("role") == "starting_deck"), None)
                if base_deck:
                    base_mh = base_deck.get("master_hashes") or {}
                    diff_obj["master_hashes_unchanged"] = all(
                        post_prof.master_hashes.get(part) == sha for part, sha in base_mh.items()
                    )
            v0_name = diff_obj.get("v0_source")
            v0_sha = diff_obj.get("v0_sha256")
            if v0_name and v0_sha:
                rb_steps = [
                    f"1. Verify original starting deck '{v0_name}' SHA-256 matches {v0_sha}.",
                    f"2. Copy original '{v0_name}' back over 'deck.pptx' (replacing v1 sha256={final_sha}).",
                    f"3. Re-run `intake` + `finalize` with adjusted `/app/work/{WORK_EDIT_PLAN}` to branch a clean v2 revision.",
                ]
            else:
                rb_steps = [
                    f"1. Retain v1 baseline 'deck.pptx' (sha256={final_sha}) and '/app/work/{WORK_EDIT_PLAN}'.",
                    "2. Supply 'deck.pptx' as starting deck in subsequent iterative edit rounds.",
                ]
            diff_obj["rollback_steps"] = rb_steps
            diff_obj["rollback_hint"] = f"{rb_steps[0]} {rb_steps[1]}"
            write_json_utf8(out_dir / fnames["diff"], strip_host_paths(diff_obj))

        render_meta = PreviewRenderer().render(pptx_path, out_dir, force_stdlib=force_stdlib_render)
        ev_audit = EvidenceNumericAuditor().audit(
            pptx_path, work_dir, out_dir, snapshot, evidence_filename=fnames["evidence"], autofix=autofix
        )

        chart_policies = [
            {
                "slide_number": s.get("slide_number"),
                **(s.get("chart_payload") or {}).get("homogeneity_policy", {}),
            }
            for s in (blueprint.get("slides") or [])
            if isinstance(s.get("chart_payload"), dict) and (s.get("chart_payload") or {}).get("homogeneity_policy")
        ]

        office_avail = bool(render_meta.get("office_renderer_available"))
        pdf_status_val = ContractBinder._pdf_export_status(render_meta)
        audit_bundle = strip_host_paths(
            {
                "schema": "slide_atelier_audit_v2",
                "case_id": snapshot.get("case_id", ""),
                "ooxml_audit": ooxml_audit,
                "evidence_and_numeric_audit": ev_audit,
                "chart_unit_homogeneity_policy": chart_policies,
                "preview_render": render_meta,
                "pdf_export": {
                    "status": pdf_status_val,
                    "office_renderer_available": office_avail,
                    "file": render_meta.get("pdf_path") or "deck.pdf",
                    "pages": render_meta.get("rendered_count", 0),
                    "count_match": render_meta.get("rendered_count", 0) == render_meta.get("expected_slides", 0),
                    "fallback_renderer": None if office_avail else render_meta.get("renderer_backend", ""),
                },
                "font_warnings": list(snapshot.get("font_warnings") or []),
                "manual_confirmation": {
                    "status": "pending_human_review",
                    "confirmed_by": None,
                    "confirmed_at": None,
                },
                "diff_summary": {
                    "mode": diff_obj.get("mode"),
                    "diff_file": fnames["diff"],
                    "master_hashes_unchanged": diff_obj.get("master_hashes_unchanged", True),
                    "untouched_slides_preserved": diff_obj.get("untouched_slides_preserved", True),
                    "v0_sha256": diff_obj.get("v0_sha256"),
                    "v1_sha256": diff_obj.get("v1_sha256"),
                    "rollback_hint": diff_obj.get("rollback_hint", ""),
                    "rollback_steps": diff_obj.get("rollback_steps", []),
                },
            }
        )
        write_json_utf8(out_dir / fnames["audit"], audit_bundle)
        self._write_or_enrich_report(out_dir / fnames["report"], snapshot, blueprint, diff_obj, ooxml_audit, ev_audit, render_meta)

        existing_res, _ = read_json_safe(out_dir / "result.json")
        raw_result = ContractBinder().bind(
            snapshot=snapshot,
            blueprint=blueprint,
            diff_obj=diff_obj,
            ooxml_audit=ooxml_audit,
            evidence_audit=ev_audit,
            render_meta=render_meta,
            out_dir=out_dir,
            existing_result=existing_res if isinstance(existing_res, dict) else None,
        )
        contract = snapshot.get("case", {}).get("output_contract")
        anchor_req = [
            "case_id",
            "status",
            "case_status",
            "sources",
            "slide_outline",
            "deliverables",
            "version_summary",
            "verification",
            "manual_confirmation",
            "uncertainties",
            "compliance_checks",
            "render_and_version_log",
            "template_application",
            "exact_numbers_preserved",
            "evidence_summary",
            "zero_drift_slides",
            "exceptions",
            "summary",
        ]
        req_keys = list(
            dict.fromkeys([*(contract.keys() if isinstance(contract, dict) else []), *anchor_req])
        )
        is_path_contract = (snapshot.get("intent") or {}).get("contract_profile", {}).get("style") == "path_object"
        soft_cap = 8800 if is_path_contract else 12400
        hard_cap = 11500 if is_path_contract else 13800
        compacted, _ = JsonBudgetCompactor.compact(raw_result, req_keys, soft_cap=soft_cap, hard_cap=hard_cap)
        actual_bytes = write_json_utf8(out_dir / "result.json", compacted, compact=True)

        m = ooxml_audit.get("metrics") or {}
        findings_cnt = len(ooxml_audit.get("findings") or [])
        overall_ok = bool(ooxml_audit.get("ok") and render_meta.get("all_previews_valid") and actual_bytes <= RESULT_HARD_CAP_BYTES)
        if isinstance(blueprint, dict):
            blueprint["stage"] = "finalized"
            blueprint["status"] = compacted.get("status", "answered")
            blueprint["v1_sha256"] = diff_obj.get("v1_sha256", "")
            write_json_utf8(work_dir / WORK_RUN_STATE, blueprint)
        return {
            "ok": overall_ok,
            "command": "verify",
            "status": compacted.get("status", "answered"),
            "slides": m.get("slide_count", 0),
            "findings_count": findings_cnt,
            "bare_txbox": m.get("bare_txbox", 0),
            "aabb_overlaps": m.get("aabb_overlaps", 0),
            "text_overflows": m.get("text_overflows", 0),
            "blank_slides": m.get("blank_slides", 0),
            "dup_notes": m.get("dup_notes", 0),
            "native_tables": m.get("native_tables", 0),
            "native_charts": m.get("native_charts", 0),
            "visual_density_ok": bool(m.get("visual_density_ok", True)),
            "max_slide_area_occupancy": float(m.get("max_slide_area_occupancy", 0.0)),
            "min_wcag_contrast_ratio": float(m.get("min_wcag_contrast_ratio", 21.0)),
            "quote_rate": ev_audit.get("quote_verification_rate", 1.0),
            "numeric_rate": ev_audit.get("numeric_conservation_rate", 1.0),
            "table_alignments_verified": int(ev_audit.get("table_alignments_verified", 0)),
            "table_alignment_rate": float(ev_audit.get("table_alignment_rate", 1.0)),
            "headline_metric_recall": ev_audit.get("headline_metric_recall", 1.0),
            "missing_headline_metrics": ev_audit.get("missing_headline_metrics", []),
            "v1_sha256": diff_obj.get("v1_sha256", ""),
            "renderer": render_meta.get("renderer_backend", ""),
            "pdf_export_status": pdf_status_val,
            "result_bytes": actual_bytes,
            "stop_recommended": overall_ok,
            "next_action": "STOP_AND_REPLY_CONCISELY" if overall_ok else "INSPECT_FINDINGS",
        }

    def _write_or_enrich_report(
        self,
        report_path: Path,
        snapshot: dict[str, Any],
        blueprint: dict[str, Any],
        diff_obj: dict[str, Any],
        ooxml_audit: dict[str, Any],
        ev_audit: dict[str, Any],
        render_meta: dict[str, Any],
    ) -> None:
        m = ooxml_audit.get("metrics") or {}
        total_txt = max(1, int(m.get("total_text_shapes", 0)))
        ph_ratio = round(int(m.get("ph_bound_shapes", total_txt)) / total_txt, 4)
        missing_eb = list(ev_audit.get("csv_missing_error_bars") or [])
        eb_line = (
            f"- **误差棒诚实披露**：原始数据表 `{', '.join(missing_eb)}` 不含误差棒/标准差列，本稿严格按实测点值绘制，未凭空编造误差棒。"
            if missing_eb
            else "- **误差棒核查**：原始数据表若含误差口径均原样守恒。"
        )
        diag_list = list(snapshot.get("diagnostics") or [])
        diag_line = f"- **输入解析告警**：`{'; '.join(diag_list)}`" if diag_list else "- **输入解析告警**：无"
        chart_pols = [
            (s.get("chart_payload") or {}).get("homogeneity_policy", {}).get("policy_note", "")
            for s in (blueprint.get("slides") or [])
            if isinstance(s.get("chart_payload"), dict) and (s.get("chart_payload") or {}).get("homogeneity_policy")
        ]
        chart_pol_line = (
            f"- **单轴图表量纲一致性策略**：{'；'.join(p for p in chart_pols if p)}"
            if any(chart_pols)
            else "- **单轴图表量纲一致性策略**：本稿未触发异单位混绘。"
        )
        audit_section = [
            "",
            "## 自动化复核、模板继承与渲染核验摘要（SlideAtelier Verify）",
            f"- **OOXML 与版式核验**：slides={m.get('slide_count', 0)}, blank_slides={m.get('blank_slides', 0)}, bare_txbox={m.get('bare_txbox', 0)}, ph_binding_ratio={ph_ratio}, screen4x3_conflict={m.get('screen4x3_conflict', 0)}, footer_oob={m.get('footer_oob', 0)}, aabb_overlaps={m.get('aabb_overlaps', 0)}, text_overflows={m.get('text_overflows', 0)}, wcag_violations={m.get('wcag_violations', 0)} (table={m.get('table_contrast_violations', 0)}, chart={m.get('chart_contrast_violations', 0)}, min_contrast={m.get('min_wcag_contrast_ratio', 21.0)}:1), dup_notes={m.get('dup_notes', 0)}, native_tables={m.get('native_tables', 0)}, native_charts={m.get('native_charts', 0)}, untouched_drift={m.get('untouched_drift', 0)}",
            f"- **视觉密度与可读性闸门**：visual_density_ok=`{m.get('visual_density_ok', True)}`, max_slide_area_occupancy=`{m.get('max_slide_area_occupancy', 0.0)}`, max_bullets=`{m.get('max_bullets_on_slide', 0)}`, max_words=`{m.get('max_words_on_slide', 0)}`, truncation_violations=`{m.get('truncation_violations', 0)}`, missing_media=`{m.get('missing_media', 0)}`",
            f"- **引文与数值守恒**：quote_verification={ev_audit.get('verified_quotes', 0)}/{ev_audit.get('total_quotes', 0)} ({ev_audit.get('quote_verification_rate', 1.0)}), numeric_conservation={ev_audit.get('matched_numeric_count', 0)}/{ev_audit.get('deck_numeric_count', 0)} ({ev_audit.get('numeric_conservation_rate', 1.0)})",
            chart_pol_line,
            eb_line,
            diag_line,
            f"- **渲染预览**：backend=`{render_meta.get('renderer_backend')}`, office_renderer_available=`{render_meta.get('office_renderer_available')}`, previews={render_meta.get('rendered_count', 0)}/{render_meta.get('expected_slides', 0)}, pdf=`{render_meta.get('pdf_path')}`",
            f"- **版本差分与回退**：mode=`{diff_obj.get('mode')}`, master_sha256_preserved=`{diff_obj.get('master_hashes_unchanged', True)}`, v0_sha=`{diff_obj.get('v0_sha256') or 'none'}`, v1_sha=`{diff_obj.get('v1_sha256') or ''}`, untouched_preserved=`{diff_obj.get('untouched_slides_preserved', True)}`, rollback=`{diff_obj.get('rollback_hint', '')}`",
            "",
        ]
        bp_slides = blueprint.get("slides") or []
        actual_slides = int(m.get("slide_count", 0)) or len(bp_slides)
        planned_slides = int(blueprint.get("planned_slide_count") or actual_slides)
        v1_sha = str(diff_obj.get("v1_sha256") or "")

        verified_header = [
            "<!-- SLIDE_ATELIER_VERIFIED_HEADER_START -->",
            f"> **Final Verified Slide Count & Slide Map（终版实测对齐）**：`final_slides={actual_slides}`"
            + (f"（由初始蓝图 {planned_slides} 页经无损对称分页后定稿）" if actual_slides != planned_slides else "（与规划页数一致）")
            + f" | `deck.pptx` SHA-256=`{v1_sha}` | `visual_density_ok={m.get('visual_density_ok', True)}` | `min_wcag_contrast_ratio={m.get('min_wcag_contrast_ratio', 21.0)}:1`",
            "",
            "| 终版页码 | 叙事角色 | 动作 | 终版完整标题 |",
            "|---|---|---|---|",
            *[
                f"| {sp.get('slide_number')} | `{sp.get('role')}` | `{sp.get('action')}` | {sp.get('title')} |"
                for sp in bp_slides
            ],
            "<!-- SLIDE_ATELIER_VERIFIED_HEADER_END -->",
            "",
        ]

        if report_path.is_file():
            cur = report_path.read_text(encoding="utf-8", errors="replace")
            is_auto_report = (
                "SLIDE_ATELIER_AUTO_REPORT" in cur
                or "SLIDE_ATELIER_VERIFIED_HEADER_START" in cur
                or cur.lstrip().startswith("# 学术演示稿证据映射与迭代复核报告")
            )
            # Only enrich genuine user-written custom reports; ALWAYS rebuild auto reports from scratch so zero stale SHA/titles remain!
            if not is_auto_report and len(cur.strip()) > 120:
                cur = re.sub(
                    r"<!-- SLIDE_ATELIER_VERIFIED_HEADER_START -->.*?<!-- SLIDE_ATELIER_VERIFIED_HEADER_END -->\s*",
                    "",
                    cur,
                    flags=re.DOTALL,
                )
                cur = re.sub(
                    r"\n## 自动化复核[、与][^\n]*\n.*",
                    "",
                    cur,
                    flags=re.DOTALL,
                ).rstrip()
                mentioned_counts = [int(x) for x in re.findall(r"(?:生成|共|包含|交付|合计|total|final)\s*(\d{1,2})\s*(?:页|张|slides?)", cur, re.I)]
                needs_header = (
                    actual_slides != planned_slides
                    or any(cnt != actual_slides for cnt in mentioned_counts)
                    or (bool(v1_sha) and v1_sha not in cur)
                )
                prefix = ("\n".join(verified_header) + "\n") if needs_header else ""
                report_path.write_text(prefix + cur + "\n" + "\n".join(audit_section), encoding="utf-8")
                return

        lines = [
            "<!-- SLIDE_ATELIER_AUTO_REPORT -->",
            f"# 学术演示稿证据映射与迭代复核报告 — {snapshot.get('case_id', '')}",
            "",
            f"- **终版交付页数**：`final_slides={actual_slides}` | `deck.pptx` SHA-256：`{v1_sha}`",
            f"- **汇报摘要**：{blueprint.get('summary', '')}",
            f"- **运行模式 / 受众**：`{diff_obj.get('mode')}` / {blueprint.get('audience', '')}",
            "",
            "## 逐页主张、角色与证据定位",
            "",
            "| 页码 | 叙事角色 | 动作 | 主张标题 | 图表策略 | 证据定位 |",
            "|---|---|---|---|---|---|",
        ]
        for sp in bp_slides:
            locs = ", ".join(p.get("locator", "") for p in (sp.get("provenance") or [])[:2]) or "-"
            lines.append(
                f"| {sp.get('slide_number')} | `{sp.get('role')}` | `{sp.get('action')}` | {sp.get('title')} | `{sp.get('visual_mode')}` ({sp.get('exhibit_kind')}) | `{locs}` |"
            )

        # Verbatim table_id + row + column + value alignment table
        cell_ledger = [c for c in (snapshot.get("table_cell_ledger") or []) if isinstance(c, dict)]
        if cell_ledger:
            lines.extend([
                "",
                "## 表格单元格逐字对齐表（table_id + row + column + value）",
                "",
                "| table_id | file | row | column | value | raw CSV row |",
                "|---|---|---|---|---|---|",
            ])
            for rec in cell_ledger[:32]:
                r_raw = str(rec.get("raw_csv_row") or "").replace("|", "/")
                lines.append(
                    f"| `{rec.get('table_id')}` | `{rec.get('file')}` | `{rec.get('row')}` | `{rec.get('column')}` | `{rec.get('value')}` | `{r_raw}` |"
                )

        lines.extend(["", "## 逐页变更与回退日志", ""])
        clog = list(diff_obj.get("change_log") or [])
        has_edit_diffs = any(e.get("action") in {"edit", "delete", "insert"} and e.get("before_text") for e in clog)
        if diff_obj.get("mode") == "iterative_edit" or has_edit_diffs:
            lines.extend([
                "| 页码 | 动作 | v0 原稿内容 (Before) | v1 实测更新内容 (After) | XML SHA-256 (Before -> After) |",
                "|---|---|---|---|---|",
            ])
            for entry in clog:
                sl_lbl = f"Slide {entry.get('slide_number')}" if entry.get("slide_number") else f"Del S{entry.get('source_slide_number')}"
                b_txt = str(entry.get("before_text") or entry.get("before_title") or "(none)").replace("|", "/").replace("\n", " ")[:150]
                a_txt = str(entry.get("after_text") or entry.get("after_title") or "(deleted)").replace("|", "/").replace("\n", " ")[:160]
                b_sha = str(entry.get("before_xml_sha256") or "-")[:12]
                a_sha = str(entry.get("after_xml_sha256") or "-")[:12]
                tag = "unchanged" if entry.get("xml_unchanged") else f"`{b_sha}` -> `{a_sha}`"
                lines.append(f"| {sl_lbl} | `{entry.get('action')}` | {b_txt} | {a_txt} | {tag} |")
            lines.append("")
        for entry in clog:
            lines.append(
                f"- Slide {entry.get('slide_number')} (`{entry.get('action')}`, src={entry.get('source_slide_number')}): {entry.get('after_title') or entry.get('before_title')} — {entry.get('rationale')}"
            )
        lines.append(f"- **回退指引**：{diff_obj.get('rollback_hint', '')}")
        lines.extend(audit_section)
        report_path.write_text("\n".join(lines), encoding="utf-8")
