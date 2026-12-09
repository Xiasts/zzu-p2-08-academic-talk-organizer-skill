#!/usr/bin/env python3
"""Unified zero-import pure-CLI PPT Geometry Eye, PDF Figure Extractor, Theme/Keepout Inspector & Validator for Family B 06-09 (v5.0)."""

from __future__ import annotations

import argparse
import importlib.util
import io
import json
import re
import shutil
import statistics
import subprocess
import sys
import warnings
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

sys.dont_write_bytecode = True

KEY_TOKEN_RE = re.compile(
    r"(?:\b(?:Fig(?:ure)?\.?\s*\d+[A-Za-z]?|Table\s*\d+|Eq\.?\s*\d+)\b|[pn]\s*[=<>≤≥]\s*\d+(?:\.\d+)?|\b\d+(?:\.\d+)?\s*%)",
    re.I,
)


def _import_pymupdf():
    try:
        import pymupdf  # type: ignore

        return pymupdf
    except Exception:
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                import fitz as pymupdf  # type: ignore

            return pymupdf
        except Exception:
            return None


def probe_module(name: str) -> Dict[str, Any]:
    if name == "pymupdf":
        mod = _import_pymupdf()
        return {"available": mod is not None, "version": getattr(mod, "__version__", None) if mod else None}
    spec = importlib.util.find_spec(name)
    if spec is None:
        return {"available": False, "version": None}
    ver = None
    try:
        mod = __import__(name)
        ver = getattr(mod, "__version__", None)
    except Exception:
        pass
    return {"available": True, "version": ver}


def detect_cjk_fonts() -> List[str]:
    fonts: List[str] = []
    if shutil.which("fc-list"):
        try:
            out = subprocess.check_output(["fc-list", ":lang=zh", "family"], text=True, timeout=5)
            fonts.extend(sorted({ln.split(",")[0].strip() for ln in out.splitlines() if ln.strip()}))
        except Exception:
            pass
    try:
        from matplotlib import font_manager  # type: ignore

        keys = ("cjk", "wenquanyi", "noto sans sc", "yahei", "simhei", "pingfang", "source han", "heiti")
        for f in font_manager.fontManager.ttflist:
            if any(k in f.name.lower() for k in keys) and f.name not in fonts:
                fonts.append(f.name)
    except Exception:
        pass
    return fonts


def _emu_to_in(v: Optional[int]) -> Optional[float]:
    return round(v / 914400.0, 3) if isinstance(v, int) else None


def _emu_to_pt(v: Optional[int]) -> Optional[float]:
    return round(v / 12700.0, 2) if isinstance(v, int) else None


def _contains_cjk(text: str) -> bool:
    return any("\u4e00" <= ch <= "\u9fff" for ch in text)


def _extract_theme_xml(pptx_path: Path) -> Dict[str, Any]:
    colors, fonts = {}, {}
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            tfiles = sorted(n for n in zf.namelist() if re.match(r"ppt/theme/theme\d*\.xml$", n))
            if not tfiles:
                return {"colors": colors, "fonts": fonts}
            root = ET.fromstring(zf.read(tfiles[0]))
            ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
            for tag in ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"):
                el = root.find(f".//a:clrScheme/a:{tag}", ns)
                if el is not None:
                    srgb, sysc = el.find("a:srgbClr", ns), el.find("a:sysClr", ns)
                    if srgb is not None and srgb.attrib.get("val"):
                        colors[tag] = "#" + srgb.attrib["val"]
                    elif sysc is not None and sysc.attrib.get("lastClr"):
                        colors[tag] = "#" + sysc.attrib["lastClr"]
            for sec in ("majorFont", "minorFont"):
                lat = root.find(f".//a:fontScheme/a:{sec}/a:latin", ns)
                ea = root.find(f".//a:fontScheme/a:{sec}/a:ea", ns)
                if lat is not None and lat.attrib.get("typeface"):
                    fonts[f"{sec}_latin"] = lat.attrib["typeface"]
                if ea is not None and ea.attrib.get("typeface"):
                    fonts[f"{sec}_ea"] = ea.attrib["typeface"]
    except Exception:
        pass
    return {"colors": colors, "fonts": fonts}


def _collect_keep_out_zones(prs: Any) -> List[Dict[str, Any]]:
    zones: List[Dict[str, Any]] = []
    seen: Set[Tuple[float, float, float, float]] = set()
    sources = [("master", m.shapes) for m in prs.slide_masters] + [(f"layout:{l.name}", l.shapes) for l in prs.slide_layouts]
    sw_pt = _emu_to_pt(prs.slide_width) or 960.0
    sh_pt = _emu_to_pt(prs.slide_height) or 540.0
    for src_label, shapes in sources:
        for sh in shapes:
            try:
                if sh.is_placeholder:
                    continue
            except Exception:
                pass
            l_pt, t_pt, w_pt, h_pt = _emu_to_pt(getattr(sh, "left", None)), _emu_to_pt(getattr(sh, "top", None)), _emu_to_pt(getattr(sh, "width", None)), _emu_to_pt(getattr(sh, "height", None))
            if None in (l_pt, t_pt, w_pt, h_pt):
                continue
            assert l_pt is not None and t_pt is not None and w_pt is not None and h_pt is not None
            if w_pt * h_pt > 0.70 * sw_pt * sh_pt or w_pt <= 1.0 or h_pt <= 1.0:
                continue
            key = (round(l_pt, 1), round(t_pt, 1), round(w_pt, 1), round(h_pt, 1))
            if key in seen:
                continue
            seen.add(key)
            zones.append({"source": src_label, "name": getattr(sh, "name", "decor"), "bbox_pt": [l_pt, t_pt, round(l_pt + w_pt, 2), round(t_pt + h_pt, 2)]})
    return zones[:20]


def _extract_key_tokens(texts: List[str]) -> List[str]:
    found, seen = [], set()
    for t in texts:
        for m in KEY_TOKEN_RE.findall(t):
            norm = re.sub(r"\s+", " ", m.strip())
            if norm not in seen:
                seen.add(norm)
                found.append(norm)
    return found


def _inventory_deck(prs: Any) -> Dict[str, Any]:
    slides_inv, all_texts = [], []
    for s_idx, sl in enumerate(prs.slides, start=1):
        title = sl.shapes.title.text.strip() if sl.shapes.title else ""
        texts = [sh.text_frame.text.strip() for sh in sl.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
        all_texts.extend(texts)
        notes = ""
        try:
            if sl.has_notes_slide:
                notes = sl.notes_slide.notes_text_frame.text.strip()
        except Exception:
            pass
        slides_inv.append({
            "slide_number": s_idx,
            "layout_name": sl.slide_layout.name,
            "title": title[:120],
            "shape_count": len(sl.shapes),
            "key_tokens": _extract_key_tokens(texts)[:12],
            "has_notes": bool(notes),
        })
    return {"slide_count": len(slides_inv), "all_key_tokens": _extract_key_tokens(all_texts), "slides": slides_inv}


def cmd_env_check(_: argparse.Namespace) -> int:
    print(json.dumps({
        "command": "env-check",
        "python_version": sys.version.split()[0],
        "python_libs": {m: probe_module(m) for m in ("pptx", "pymupdf", "pdfplumber", "PIL", "lxml")},
        "cli_tools": {t: bool(shutil.which(t)) for t in ("soffice", "libreoffice", "pdftoppm", "pdftotext", "fc-list")},
        "cjk_fonts": detect_cjk_fonts(),
    }, ensure_ascii=False, indent=2))
    return 0


def cmd_extract_pdf_figures(args: argparse.Namespace) -> int:
    pdf_p, out_dir = Path(args.pdf), Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    if not pdf_p.is_file():
        print(json.dumps({"command": "extract-pdf-figures", "error": f"pdf_not_found: {pdf_p}"}, ensure_ascii=False, indent=2))
        return 0
    pymupdf = _import_pymupdf()
    if pymupdf is None:
        print(json.dumps({"command": "extract-pdf-figures", "error": "pymupdf_unavailable"}, ensure_ascii=False, indent=2))
        return 0
    doc = pymupdf.open(str(pdf_p))
    extracted, seen_xrefs = [], set()
    for pno, page in enumerate(doc, start=1):
        for idx, info in enumerate(page.get_images(full=True)):
            xref = info[0]
            if xref in seen_xrefs:
                continue
            seen_xrefs.add(xref)
            pix = pymupdf.Pixmap(doc, xref)
            if pix.width < args.min_px or pix.height < args.min_px:
                pix = None
                continue
            if pix.n - pix.alpha > 3:
                pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
            out_f = out_dir / f"page{pno}_fig{idx}_{pix.width}x{pix.height}.png"
            pix.save(str(out_f))
            extracted.append({"file": str(out_f), "page": pno, "width_px": pix.width, "height_px": pix.height, "aspect_ratio": round(pix.width / max(1, pix.height), 4)})
            pix = None
    doc.close()
    print(json.dumps({"command": "extract-pdf-figures", "pdf": str(pdf_p), "count": len(extracted), "figures": extracted}, ensure_ascii=False, indent=2))
    return 0


def cmd_deep_inspect(args: argparse.Namespace) -> int:
    pptx_p = Path(args.pptx)
    if not pptx_p.is_file():
        print(json.dumps({"command": "deep-inspect", "error": f"file_not_found: {pptx_p}"}, ensure_ascii=False, indent=2))
        return 0
    from pptx import Presentation  # type: ignore

    prs = Presentation(str(pptx_p))
    layouts = []
    for idx, lay in enumerate(prs.slide_layouts):
        layouts.append({
            "layout_idx": idx,
            "name": lay.name,
            "placeholders": [{"idx": ph.placeholder_format.idx, "type": str(ph.placeholder_format.type), "name": ph.name, "left_in": _emu_to_in(ph.left), "top_in": _emu_to_in(ph.top), "width_in": _emu_to_in(ph.width), "height_in": _emu_to_in(ph.height)} for ph in lay.placeholders],
        })
    starting_inv = _inventory_deck(Presentation(str(args.starting))) if args.starting and Path(args.starting).is_file() else None
    print(json.dumps({
        "command": "deep-inspect",
        "file": str(pptx_p),
        "slide_width_in": _emu_to_in(prs.slide_width),
        "slide_height_in": _emu_to_in(prs.slide_height),
        "theme": _extract_theme_xml(pptx_p),
        "keep_out_zones": _collect_keep_out_zones(prs),
        "layouts": layouts,
        "template_existing_slides": _inventory_deck(prs),
        "starting_deck_inventory": starting_inv,
    }, ensure_ascii=False, indent=2))
    return 0


def _overlap_ratio(a: Tuple[float, float, float, float], b: Tuple[float, float, float, float]) -> float:
    ix, iy = min(a[2], b[2]) - max(a[0], b[0]), min(a[3], b[3]) - max(a[1], b[1])
    if ix <= 4.0 or iy <= 2.5:
        return 0.0
    return (ix * iy) / min(max(1.0, (a[2] - a[0]) * (a[3] - a[1])), max(1.0, (b[2] - b[0]) * (b[3] - b[1])))


def _inspect_rendered_pdf(pdf_path: Path, expected_slides: int, keep_out_zones: List[Dict[str, Any]]) -> Dict[str, Any]:
    pymupdf = _import_pymupdf()
    if pymupdf is None:
        return {"inspected": False, "reason": "pymupdf_unavailable"}
    doc = pymupdf.open(str(pdf_path))
    overlaps, overflows, keepout_hits = [], [], []
    fonts: Set[str] = set()
    page_count = len(doc)
    for pidx, page in enumerate(doc, start=1):
        pw, ph = float(page.rect.width), float(page.rect.height)
        for f in page.get_fonts(full=False):
            if len(f) >= 4 and f[3]:
                fonts.add(str(f[3]).split("+")[-1])
        boxes: List[Tuple[Tuple[float, float, float, float], str]] = []
        for blk in page.get_text("dict").get("blocks", []):
            if blk.get("type") != 0:
                continue
            for ln in blk.get("lines", []):
                txt = re.sub(r"\s+", " ", "".join(sp.get("text", "") for sp in ln.get("spans", [])).strip())
                if len(txt) < 2:
                    continue
                lb = ln.get("bbox")
                if not lb or len(lb) < 4:
                    continue
                b = (float(lb[0]), float(lb[1]), float(lb[2]), float(lb[3]))
                boxes.append((b, txt))
                edges = []
                if b[0] < 2.0:
                    edges.append("left")
                if b[1] < 2.0:
                    edges.append("top")
                if b[2] > pw - 2.0:
                    edges.append(f"right(+{b[2]-pw:.1f}pt)")
                if b[3] > ph - 2.0:
                    edges.append(f"bottom(+{b[3]-ph:.1f}pt)")
                if edges:
                    overflows.append({"page": pidx, "edges": edges, "bbox": [round(v, 1) for v in b], "text": txt[:50]})
                for kz in keep_out_zones:
                    if _overlap_ratio(b, tuple(kz["bbox_pt"])) > 0.15:  # type: ignore[arg-type]
                        keepout_hits.append({"page": pidx, "keepout": kz["name"], "text": txt[:50]})
        for i in range(len(boxes)):
            for j in range(i + 1, len(boxes)):
                ratio = _overlap_ratio(boxes[i][0], boxes[j][0])
                if ratio > 0.08:
                    overlaps.append({"page": pidx, "ratio": round(ratio, 3), "a": boxes[i][1][:35], "b": boxes[j][1][:35]})
    doc.close()
    return {
        "inspected": True,
        "pdf_page_count": page_count,
        "page_count_matches_pptx": page_count == expected_slides,
        "embedded_fonts": sorted(fonts)[:16],
        "pdf_text_overlaps": overlaps[:15],
        "pdf_boundary_overflows": overflows[:15],
        "pdf_keepout_collisions": keepout_hits[:10],
    }


def cmd_render_and_see(args: argparse.Namespace) -> int:
    pptx_p, out_dir = Path(args.pptx), Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    issues, warnings = [], []
    if not pptx_p.is_file():
        print(json.dumps({"command": "render-and-see", "passed": False, "issues": [f"file_not_found: {pptx_p}"]}, ensure_ascii=False, indent=2))
        return 0

    from pptx import Presentation  # type: ignore
    from pptx.enum.shapes import MSO_SHAPE_TYPE  # type: ignore
    from pptx.oxml.ns import qn  # type: ignore

    prs = Presentation(str(pptx_p))
    tpl_prs = Presentation(str(args.template)) if args.template and Path(args.template).is_file() else None
    keep_out_zones = _collect_keep_out_zones(tpl_prs or prs)
    if tpl_prs is not None and (prs.slide_width != tpl_prs.slide_width or prs.slide_height != tpl_prs.slide_height):
        issues.append("slide_dimensions_mismatch_with_template")

    pdf_p = Path(args.pdf) if args.pdf else (out_dir / f"{pptx_p.stem}.pdf")
    rendered_now = False
    if not args.pdf:
        soffice, pdftoppm = shutil.which("soffice") or shutil.which("libreoffice"), shutil.which("pdftoppm")
        if soffice and pdftoppm:
            try:
                subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx_p)], check=True, capture_output=True, timeout=90)
                if pdf_p.is_file():
                    subprocess.run([pdftoppm, "-png", "-r", str(args.dpi), str(pdf_p), str(out_dir / "slide")], check=True, capture_output=True, timeout=90)
                    rendered_now = True
            except Exception as exc:
                warnings.append(f"render_failed: {exc}")
        else:
            warnings.append("soffice_or_pdftoppm_not_available")

    non_blank, unused_phs, notes_cnt, cjk_missing_ea = 0, 0, 0, 0
    max_dist_pct = 0.0
    title_tops: List[float] = []
    for s_idx, sl in enumerate(prs.slides, start=1):
        if "blank" not in (sl.slide_layout.name or "").lower():
            non_blank += 1
        if sl.shapes.title and sl.shapes.title.top is not None and s_idx > 1:
            t_in = _emu_to_in(sl.shapes.title.top)
            if t_in is not None:
                title_tops.append(t_in)
        try:
            if sl.has_notes_slide and sl.notes_slide.notes_text_frame.text.strip():
                notes_cnt += 1
        except Exception:
            pass
        for ph in sl.placeholders:
            if ph.has_text_frame and not ph.text_frame.text.strip():
                unused_phs += 1
        for sh in sl.shapes:
            if sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        if r.text.strip() and _contains_cjk(r.text):
                            rPr = r._r.find(qn("a:rPr"))
                            if rPr is None or rPr.find(qn("a:ea")) is None:
                                cjk_missing_ea += 1
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    from PIL import Image  # type: ignore

                    with Image.open(io.BytesIO(sh.image.blob)) as im:
                        nat = im.width / max(1, im.height)
                    ren = (sh.width or 1) / max(1, sh.height or 1)
                    pct = abs(ren - nat) / nat * 100.0
                    max_dist_pct = max(max_dist_pct, pct)
                    if pct > 5.0:
                        issues.append(f"picture_aspect_distortion_gt_5pct: Slide {s_idx} {pct:.2f}%")
                except Exception:
                    pass

    missing_tokens: List[str] = []
    if args.starting and Path(args.starting).is_file():
        st_inv = _inventory_deck(Presentation(str(args.starting)))
        out_corpus = re.sub(r"\s+", " ", "\n".join(sh.text_frame.text for sl in prs.slides for sh in sl.shapes if sh.has_text_frame)).lower()
        for tok in st_inv["all_key_tokens"]:
            if re.sub(r"\s+", " ", tok).lower() not in out_corpus:
                missing_tokens.append(tok)
        if missing_tokens:
            issues.append(f"missing_starting_deck_tokens: {missing_tokens}")

    pdf_eye = _inspect_rendered_pdf(pdf_p, len(prs.slides), keep_out_zones) if pdf_p.is_file() else None
    if pdf_eye and pdf_eye.get("pdf_text_overlaps"):
        issues.append(f"pdf_text_overlaps: {len(pdf_eye['pdf_text_overlaps'])}")
    if pdf_eye and pdf_eye.get("pdf_boundary_overflows"):
        issues.append(f"pdf_boundary_overflows: {len(pdf_eye['pdf_boundary_overflows'])}")
    if pdf_eye and pdf_eye.get("pdf_keepout_collisions"):
        warnings.append(f"pdf_keepout_collisions: {len(pdf_eye['pdf_keepout_collisions'])}")
    if pdf_eye and pdf_eye.get("inspected") and not pdf_eye.get("page_count_matches_pptx"):
        issues.append("pdf_page_count_mismatch")

    pngs = sorted(out_dir.glob("*.png"))
    blank_pngs: List[str] = []
    if pngs:
        try:
            from PIL import Image, ImageStat  # type: ignore

            for png in pngs:
                with Image.open(png) as im:
                    if sum(ImageStat.Stat(im.convert("RGB")).stddev) / 3.0 < 1.2:
                        blank_pngs.append(png.name)
        except Exception:
            pass
    if blank_pngs:
        issues.append(f"blank_preview_pngs: {blank_pngs}")
    if unused_phs > 0:
        issues.append(f"unused_empty_placeholders_remaining: {unused_phs}")
    if cjk_missing_ea > 0:
        warnings.append(f"cjk_runs_missing_a_ea: {cjk_missing_ea}")

    sc = len(prs.slides)
    drift = round(max(title_tops) - min(title_tops), 3) if len(title_tops) >= 2 else 0.0
    print(json.dumps({
        "command": "render-and-see",
        "slide_count": sc,
        "rendered_now": rendered_now,
        "master_inheritance_ratio": round(non_blank / sc, 3) if sc else 0.0,
        "unused_placeholders": unused_phs,
        "max_aspect_distortion_pct": round(max_dist_pct, 3),
        "ea_font_ok": cjk_missing_ea == 0,
        "notes_coverage": round(notes_cnt / sc, 3) if sc else 0.0,
        "title_vertical_drift_in": drift,
        "missing_source_tokens": missing_tokens,
        "pdf_geometry_eye": pdf_eye,
        "blank_pngs": blank_pngs,
        "warnings": warnings,
        "issues": issues,
        "passed": len(issues) == 0,
    }, ensure_ascii=False, indent=2))
    return 0


def cmd_diff(args: argparse.Namespace) -> int:
    b_p, a_p = Path(args.before), Path(args.after)
    if not b_p.is_file() or not a_p.is_file():
        print(json.dumps({"command": "diff", "error": "missing_before_or_after_pptx"}, ensure_ascii=False, indent=2))
        return 0
    from pptx import Presentation  # type: ignore

    print(json.dumps({"command": "diff", "before": _inventory_deck(Presentation(str(b_p))), "after": _inventory_deck(Presentation(str(a_p)))}, ensure_ascii=False, indent=2))
    return 0


def extract_contract_keys(contract: Any) -> List[str]:
    if isinstance(contract, dict):
        if isinstance(contract.get("required_fields"), list):
            return [str(x) for x in contract["required_fields"]]
        if isinstance(contract.get("fields"), dict):
            return [str(k) for k in contract["fields"].keys()]
        if isinstance(contract.get("fields"), list):
            return [str(x) for x in contract["fields"]]
        return [str(k) for k in contract.keys() if k not in ("description", "notes", "format")]
    if isinstance(contract, list):
        return [str(x) for x in contract]
    return []


def cmd_validate(args: argparse.Namespace) -> int:
    issues, warnings = [], []
    res_p, case_p = Path(args.result), Path(args.case)
    res_obj: Dict[str, Any] = {}
    case_obj: Dict[str, Any] = {}
    if res_p.is_file():
        try:
            res_obj = json.loads(res_p.read_text(encoding="utf-8"))
        except Exception as exc:
            issues.append(f"invalid_result_json: {exc}")
    else:
        issues.append(f"missing_result_json: {res_p}")
    if case_p.is_file():
        try:
            case_obj = json.loads(case_p.read_text(encoding="utf-8"))
        except Exception as exc:
            warnings.append(f"invalid_case_json: {exc}")
    if case_obj.get("case_id") and res_obj.get("case_id") != case_obj.get("case_id"):
        issues.append("case_id_mismatch")
    missing = [k for k in extract_contract_keys(case_obj.get("output_contract")) if k not in res_obj]
    if missing:
        issues.append(f"missing_output_contract_keys: {missing}")
    print(json.dumps({"command": "validate", "missing_contract_keys": missing, "warnings": warnings, "issues": issues, "valid": len(issues) == 0}, ensure_ascii=False, indent=2))
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="Unified pure-CLI PPT Geometry Eye for Family B (v5.0)")
    sub = p.add_subparsers(dest="subcmd", required=True)
    sub.add_parser("env-check").set_defaults(func=cmd_env_check)
    ex = sub.add_parser("extract-pdf-figures")
    ex.add_argument("--pdf", required=True)
    ex.add_argument("--out-dir", required=True)
    ex.add_argument("--min-px", type=int, default=80)
    ex.set_defaults(func=cmd_extract_pdf_figures)
    di = sub.add_parser("deep-inspect")
    di.add_argument("--pptx", required=True)
    di.add_argument("--starting", default=None)
    di.set_defaults(func=cmd_deep_inspect)
    rs = sub.add_parser("render-and-see")
    rs.add_argument("--pptx", required=True)
    rs.add_argument("--out-dir", required=True)
    rs.add_argument("--template", default=None)
    rs.add_argument("--starting", default=None)
    rs.add_argument("--pdf", default=None)
    rs.add_argument("--dpi", type=int, default=150)
    rs.set_defaults(func=cmd_render_and_see)
    df = sub.add_parser("diff")
    df.add_argument("--before", required=True)
    df.add_argument("--after", required=True)
    df.set_defaults(func=cmd_diff)
    va = sub.add_parser("validate")
    va.add_argument("--result", required=True)
    va.add_argument("--case", required=True)
    va.add_argument("--output-dir", default=None)
    va.set_defaults(func=cmd_validate)
    return p


def main() -> int:
    args = build_parser().parse_args()
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
