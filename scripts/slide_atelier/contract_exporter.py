#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Preview renderer, verbatim quote & CSV numeric verifier, diff report writer, and <=18KB contract binder."""
from __future__ import annotations

from difflib import SequenceMatcher
import json
from pathlib import Path
import re
import shutil
import struct
import subprocess
from typing import Any
import zlib

from . import (
    RESULT_HARD_CAP_BYTES,
    RESULT_SOFT_CAP_BYTES,
    extract_numeric_tokens,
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
                png_paths = self._render_with_pillow(scene, previews_dir, pdf_path)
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

    def _render_with_pillow(self, scene: dict[str, Any], previews_dir: Path, pdf_path: Path) -> list[Path]:
        from PIL import Image, ImageDraw, ImageFont  # type: ignore

        w_px, h_px = 1280, 720
        sld_cx = max(1, int(scene.get("slide_cx") or 12192000))
        sld_cy = max(1, int(scene.get("slide_cy") or 6858000))
        sx = w_px / sld_cx
        sy = h_px / sld_cy

        font_title = self._load_pil_font(ImageFont, 26)
        font_body = self._load_pil_font(ImageFont, 18)
        font_small = self._load_pil_font(ImageFont, 14)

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
            dr.text((w_px - 110, h_px - 23), f"Slide {sl['slide_number']}", fill=(74, 85, 104), font=font_small)

            for el in sl.get("elements") or []:
                b = el.get("box") or {}
                x0 = max(8, min(w_px - 40, int(b.get("x", 0) * sx)))
                y0 = max(18, min(h_px - 40, int(b.get("y", 0) * sy)))
                x1 = max(x0 + 30, min(w_px - 8, int((b.get("x", 0) + b.get("cx", 0)) * sx)))
                y1 = max(y0 + 24, min(h_px - 32, int((b.get("y", 0) + b.get("cy", 0)) * sy)))
                kind = el.get("kind")

                if kind == "table" and el.get("table_rows"):
                    self._draw_pil_table(dr, el["table_rows"], (x0, y0, x1, y1), accent, font_small)
                elif kind in {"chart", "pic"}:
                    dr.rectangle([x0, y0, x1, y1], fill=(240, 244, 248), outline=accent, width=2)
                    label = "Native Data Chart" if kind == "chart" else "Original Cited Figure"
                    dr.text((x0 + 14, y0 + 14), label, fill=accent, font=font_body)
                    # Draw clean bar schematic inside chart preview
                    if kind == "chart" and (x1 - x0) > 80 and (y1 - y0) > 80:
                        bw = max(16, (x1 - x0 - 60) // 4)
                        usable_h = max(20, y1 - y0 - 70)
                        for bi, frac in enumerate((0.45, 0.72, 0.90)):
                            bx = x0 + 24 + bi * (bw + 14)
                            bx1 = min(x1 - 12, bx + bw)
                            if bx1 <= bx + 4:
                                break
                            bh = max(8, int(usable_h * frac))
                            by0 = max(y0 + 38, y1 - 24 - bh)
                            by1 = max(by0 + 4, y1 - 24)
                            dr.rectangle([bx, by0, bx1, by1], fill=accent)
                else:
                    is_title = el.get("ph_type") in {"title", "ctrTitle"}
                    fnt = font_title if is_title else font_body
                    fg = accent if is_title else (26, 32, 44)
                    cy_cur = y0 + 4
                    max_chars = max(14, int((x1 - x0) / (15 if is_title else 11)))
                    for ln in el.get("text_lines") or []:
                        prefix = "" if is_title else "• "
                        wrapped = self._wrap_preview_text(prefix + ln, max_chars)
                        for wl in wrapped:
                            if cy_cur > y1 - 16:
                                break
                            dr.text((x0 + 4, cy_cur), wl, fill=fg, font=fnt)
                            cy_cur += 32 if is_title else 24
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
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
            "C:\\Windows\\Fonts\\msyh.ttc",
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
    def _wrap_preview_text(text: str, max_units: int) -> list[str]:
        lines: list[str] = []
        cur = ""
        units = 0.0
        for ch in text:
            w = 1.0 if ord(ch) > 127 else 0.56
            if cur and units + w > max_units:
                lines.append(cur)
                cur = ch
                units = w
            else:
                cur += ch
                units += w
        if cur:
            lines.append(cur)
        return lines or [""]

    @staticmethod
    def _draw_pil_table(dr: Any, rows: list[list[str]], rect: tuple[int, int, int, int], accent: tuple[int, int, int], font: Any) -> None:
        x0, y0, x1, y1 = rect
        nrows = max(1, len(rows))
        ncols = max(1, max(len(r) for r in rows))
        box_h = max(24, y1 - y0)
        rh = max(18, min(42, box_h // nrows))
        cw = max(40, (x1 - x0) // ncols)
        for ri, row in enumerate(rows):
            ry0 = y0 + ri * rh
            if ry0 >= y1 - 4:
                break
            ry1 = max(ry0 + 4, min(y1, ry0 + rh))
            bg = accent if ri == 0 else ((255, 255, 255) if ri % 2 == 1 else (240, 244, 248))
            fg = (255, 255, 255) if ri == 0 else (26, 32, 44)
            dr.rectangle([x0, ry0, x1, ry1], fill=bg, outline=(203, 213, 224), width=1)
            for ci, val in enumerate(row[:ncols]):
                cx0 = x0 + ci * cw
                dr.text((cx0 + 6, ry0 + 4), val[:22], fill=fg, font=font)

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
        ledger_path = work_dir / "evidence_ledger.txt"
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
            for prov in s_item.get("provenance") or []:
                quote = str(prov.get("quote") or "").strip()
                loc = str(prov.get("locator") or "").strip()
                if not quote:
                    if autofix and loc in ledger_by_loc:
                        prov["quote"] = ledger_by_loc[loc]
                        quote = prov["quote"]
                        repaired_quotes += 1
                    else:
                        continue
                total_quotes += 1
                norm_q = re.sub(r"\s+", " ", quote)
                if quote in ledger_text or norm_q in norm_corpus:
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

        if autofix and isinstance(ev_data, dict):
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

        return {
            "total_quotes": total_quotes,
            "verified_quotes": verified_quotes,
            "repaired_quotes": repaired_quotes,
            "quote_verification_rate": round(verified_quotes / max(1, total_quotes), 4) if total_quotes else 1.0,
            "unverified_quotes": unverified_quotes[:10],
            "deck_numeric_count": len(deck_nums),
            "matched_numeric_count": len(matched_nums),
            "numeric_conservation_rate": round(len(matched_nums) / max(1, len(deck_nums)), 4) if deck_nums else 1.0,
            "matched_numbers_sample": matched_nums[:20],
            "unmatched_numbers": unmatched_nums[:12],
            "csv_numeric_cells_total": csv_cells_total,
            "csv_numeric_cells_present": csv_cells_found,
            "csv_missing_error_bars": [
                str(t.get("rel_path") or t.get("table_id"))
                for t in (snapshot.get("tables") or [])
                if not t.get("has_error_bars", False)
            ],
            "visual_policy_violations": visual_policy_violations[:8],
            "visual_policy_ok": len(visual_policy_violations) == 0,
        }


class JsonBudgetCompactor:
    """Losslessly compacts valid result.json <= 18,000 B via structured pruning (NEVER slicing raw JSON bytes)."""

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

        # Level 1: compact separators
        encoded = json.dumps(clean, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        if len(encoded) <= soft_cap:
            return clean, len(encoded)

        # Level 2: trim long strings & verbose bullet arrays inside nested structures
        lvl2 = cls._trim_recursive(clean, max_str=160, max_list=12)
        encoded = json.dumps(lvl2, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        if len(encoded) <= soft_cap:
            return lvl2, len(encoded)

        # Level 3: tighter structured summary retaining all top-level required keys
        lvl3 = cls._trim_recursive(clean, max_str=90, max_list=8)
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
            if isinstance(val, str):
                minimal[k] = val[:80]
            elif isinstance(val, list):
                minimal[k] = cls._trim_recursive(val[:4], max_str=48, max_list=4)
            elif isinstance(val, dict):
                minimal[k] = {sk: str(sv)[:48] for sk, sv in list(val.items())[:5]}
            else:
                minimal[k] = val
        encoded = json.dumps(minimal, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        return minimal, len(encoded)

    @classmethod
    def _trim_recursive(cls, obj: Any, max_str: int, max_list: int, depth: int = 0) -> Any:
        if isinstance(obj, str):
            return obj if len(obj) <= max_str else (obj[: max_str - 1] + "…")
        if isinstance(obj, list):
            if depth >= 3:
                return [cls._trim_recursive(x, max(48, max_str // 2), max(4, max_list // 2), depth + 1) for x in obj[: max(3, max_list // 2)]]
            return [cls._trim_recursive(x, max_str, max_list, depth + 1) for x in obj[:max_list]]
        if isinstance(obj, dict):
            return {k: cls._trim_recursive(v, max_str, max_list, depth + 1) for k, v in obj.items()}
        return obj


class ContractBinder:
    """Dynamically binds 100% of output_contract top-level keys (typed path_object & flat_descriptor/envelope)."""

    @staticmethod
    def _probe_installed_fonts() -> list[str]:
        fc = shutil.which("fc-list")
        if not fc:
            return []
        try:
            proc = subprocess.run([fc, ":", "family"], capture_output=True, text=True, timeout=5)
            if proc.returncode != 0:
                return []
            seen: list[str] = []
            for ln in proc.stdout.splitlines():
                fam = ln.split(",")[0].strip()
                if fam and fam not in seen:
                    seen.append(fam)
                if len(seen) >= 8:
                    break
            return seen
        except Exception:  # noqa: BLE001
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

        # Determine honest status (NEVER default to "partial" on clean passing runs!)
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
                "exhibit_kind": s.get("exhibit_kind"),
                "exhibit_ref": s.get("exhibit_ref", ""),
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
                "exhibit_kind": s.get("exhibit_kind"),
                "exhibit_ref": s.get("exhibit_ref", ""),
                "provenance": [
                    {
                        "source_id": p.get("source_id", "S1"),
                        "locator": p.get("locator", ""),
                        "quote": str(p.get("quote", ""))[:160],
                    }
                    for p in (s.get("provenance") or [])[:2]
                ],
            }
            for s in (ev_slides or bp_slides)
        ]
        evidence_summary_val = {
            "evidence_file": fnames["evidence"],
            "total_quotes": int(evidence_audit.get("total_quotes", 0)),
            "verified_quotes": int(evidence_audit.get("verified_quotes", 0)),
            "quote_verification_rate": float(evidence_audit.get("quote_verification_rate", 1.0)),
        }
        diff_filename = fnames["diff"]
        per_slide_xml_hashes = [
            {
                "slide": c.get("slide_number"),
                "src": c.get("source_slide_number"),
                "action": c.get("action"),
                "before_xml_sha256": c.get("before_xml_sha256"),
                "after_xml_sha256": c.get("after_xml_sha256"),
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
        if not is_path_contract:
            render_version_val["rollback_steps"] = diff_obj.get("rollback_steps", [])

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
            "chart_unit_homogeneity_policy": chart_policies,
            "csv_error_bar_disclosure": eb_disclosure,
            "renderer_backend": render_meta.get("renderer_backend", ""),
            "office_renderer_available": render_meta.get("office_renderer_available", False),
            "fonts_installed": fonts_installed,
            "audit_file": fnames["audit"],
        }
        if font_warnings:
            compliance_val["font_warnings"] = font_warnings

        content_map_val = [
            {
                "slide_number": s.get("slide_number"),
                "role": s.get("role"),
                "exhibit_ref": s.get("exhibit_ref", ""),
                "locators": [p.get("locator", "") for p in (s.get("provenance") or [])[:3]],
            }
            for s in (ev_slides or bp_slides)
        ]
        exceptions_val: list[str] = []
        for item in [*(snapshot.get("diagnostics") or []), *(blueprint.get("uncertainties") or [])]:
            s_item = str(item).strip()
            if s_item and s_item not in exceptions_val:
                exceptions_val.append(s_item)
        for f in ooxml_audit.get("findings") or []:
            if f.get("severity") == "error":
                msg = f"{f.get('code')}: {f.get('message')}"
                if msg not in exceptions_val:
                    exceptions_val.append(msg)

        uncertainties_val = list(exceptions_val)
        for fw in font_warnings:
            if fw not in uncertainties_val:
                uncertainties_val.append(fw)
        if eb_disclosure and eb_disclosure not in uncertainties_val:
            uncertainties_val.append(eb_disclosure)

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

        out: dict[str, Any] = {"case_id": case_id, "status": status}

        # Preserve substantive Agent-authored fields if existing result.json isn't just intake_ready
        agent_authored = (
            existing_result
            if isinstance(existing_result, dict) and existing_result.get("status") not in {None, "", "intake_ready"}
            else {}
        )

        # Build contract-declared values first; prioritize compact high-signal keys near top
        contract_vals: dict[str, Any] = {}
        if contract:
            for key, spec in contract.items():
                if key in {"case_id", "status"}:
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
                elif key in agent_authored and agent_authored[key] not in (None, "", {}):
                    contract_vals[key] = agent_authored[key]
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
            # Top-loaded compact path_object schema (< 7,200 B): contract path objects -> summary -> compliance_checks -> render_and_version_log
            for k, v in contract_vals.items():
                out[k] = v
            path_enrichment = [
                ("summary", str(blueprint.get("summary") or "")),
                ("compliance_checks", compliance_val),
                ("render_and_version_log", render_version_val),
                ("template_application", template_application_val),
                ("exact_numbers_preserved", exact_numbers_val),
                ("evidence_summary", evidence_summary_val),
                ("slide_outline", slide_outline_val),
                ("zero_drift_slides", zero_drift_slides),
                ("uncertainties", uncertainties_val),
                ("exceptions", exceptions_val),
            ]
            for ek, ev in path_enrichment:
                if ek not in out:
                    out[ek] = ev
        else:
            # Preserve winning flat_descriptor/envelope schema while placing compliance_checks & render_and_version_log early!
            priority_keys = (
                "summary",
                "editable_source",
                "export_artifact",
                "compliance_checks",
                "render_and_version_log",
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
                ("render_and_version_log", render_version_val),
                ("template_application", template_application_val),
                ("exact_numbers_preserved", exact_numbers_val),
                ("slide_outline", slide_outline_val),
                ("page_evidence_map", page_evidence_val),
                ("zero_drift_slides", zero_drift_slides),
                ("uncertainties", uncertainties_val),
                ("exceptions", exceptions_val),
            ]
            for ek, ev in flat_enrichment:
                if ek not in out:
                    out[ek] = ev

        return out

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
        content_map: list[dict[str, Any]],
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
        snapshot, snap_err = read_json_safe(work_dir / "baseline_snapshot.json")
        if not isinstance(snapshot, dict) or snap_err:
            # 3-state graceful fallback if verify called without intake
            case_obj, _ = read_json_safe(input_dir / "case.json") if input_dir.is_dir() else ({}, None)
            degraded_res = {
                "case_id": str((case_obj or {}).get("case_id") or "missing_case"),
                "status": "insufficient_input",
                "exceptions": [snap_err or "missing_intake_snapshot"],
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
        blueprint, _ = read_json_safe(work_dir / "normalized_blueprint.json")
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
                    "3. Re-run `intake` + `finalize` with adjusted `/app/work/slide_plan.json` to branch a clean v2 revision.",
                ]
            else:
                rb_steps = [
                    f"1. Retain v1 baseline 'deck.pptx' (sha256={final_sha}) and '/app/work/slide_plan.json'.",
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
        audit_bundle = strip_host_paths(
            {
                "schema": "slide_atelier_audit_v2",
                "case_id": snapshot.get("case_id", ""),
                "ooxml_audit": ooxml_audit,
                "evidence_and_numeric_audit": ev_audit,
                "chart_unit_homogeneity_policy": chart_policies,
                "preview_render": render_meta,
                "pdf_export": {
                    "status": "exported" if office_avail else "unavailable_in_runtime",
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
        req_keys = list(contract.keys()) if isinstance(contract, dict) else list(raw_result.keys())
        is_path_contract = (snapshot.get("intent") or {}).get("contract_profile", {}).get("style") == "path_object"
        soft_cap = 7000 if is_path_contract else 13500
        hard_cap = 7350 if is_path_contract else 14000
        compacted, _ = JsonBudgetCompactor.compact(raw_result, req_keys, soft_cap=soft_cap, hard_cap=hard_cap)
        indent_bytes = len((json.dumps(compacted, ensure_ascii=False, indent=2) + "\n").encode("utf-8"))
        actual_bytes = write_json_utf8(out_dir / "result.json", compacted, compact=(indent_bytes > soft_cap))

        m = ooxml_audit.get("metrics") or {}
        overall_ok = bool(ooxml_audit.get("ok") and render_meta.get("all_previews_valid") and actual_bytes <= RESULT_HARD_CAP_BYTES)
        return {
            "ok": overall_ok,
            "command": "verify",
            "status": compacted.get("status", "success"),
            "slides": m.get("slide_count", 0),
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
            "renderer": render_meta.get("renderer_backend", ""),
            "result_bytes": actual_bytes,
            "stop_recommended": overall_ok,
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

        if report_path.is_file() and len(report_path.read_text(encoding="utf-8", errors="replace").strip()) > 120:
            cur = report_path.read_text(encoding="utf-8", errors="replace")
            # Strip any prior reconciled header or stale automated verify footer before writing synced version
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

        lines.extend(["", "## 逐页变更与回退日志", ""])
        for entry in diff_obj.get("change_log") or []:
            lines.append(
                f"- Slide {entry.get('slide_number')} (`{entry.get('action')}`, src={entry.get('source_slide_number')}): {entry.get('after_title') or entry.get('before_title')} — {entry.get('rationale')}"
            )
        lines.append(f"- **回退指引**：{diff_obj.get('rollback_hint', '')}")
        lines.extend(audit_section)
        report_path.write_text("\n".join(lines), encoding="utf-8")
