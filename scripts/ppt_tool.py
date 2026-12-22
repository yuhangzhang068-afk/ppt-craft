#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ppt_tool.py — ppt-craft 通用辅助 CLI 工具
子命令：
  inspect   解析 PPTX 模板版式、占位符坐标、主题与真实 layout RGB 配色
  audit     自动审计页数、事实清单、残留占位词、禁用蓝色系、最小字号与照片占位
  render    自动生成项目内 fonts.conf 映射中文字体并导出高清逐页预览 PNG
  trim-bg   对纯白底辅助插图做平滑透明去底并紧裁多余白边
"""

import argparse
import glob
import json
import os
import re
import shutil
import subprocess
import sys
import xml.etree.ElementTree as ET
import zipfile


def _ensure_parent(path):
    parent = os.path.dirname(os.path.abspath(path))
    if parent:
        os.makedirs(parent, exist_ok=True)


def _write_json(path, data):
    _ensure_parent(path)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


# ---------------------------------------------------------------------------
# Subcommand 1: inspect
# ---------------------------------------------------------------------------
def cmd_inspect(args):
    from pptx import Presentation

    prs = Presentation(args.pptx)
    report = {
        "file": os.path.abspath(args.pptx),
        "slide_width_in": round(prs.slide_width.inches, 3),
        "slide_height_in": round(prs.slide_height.inches, 3),
        "num_slides": len(prs.slides),
        "masters": [],
        "slides": [],
        "theme_colors": {},
        "theme_fonts": {},
        "layout_xml_styles": {},
    }

    for mi, master in enumerate(prs.slide_masters):
        layouts = []
        for li, lay in enumerate(master.slide_layouts):
            phs = []
            for p in lay.placeholders:
                phs.append({
                    "idx": p.placeholder_format.idx,
                    "type": str(p.placeholder_format.type),
                    "name": p.name,
                    "left_in": round(p.left.inches, 2),
                    "top_in": round(p.top.inches, 2),
                    "width_in": round(p.width.inches, 2),
                    "height_in": round(p.height.inches, 2),
                })
            layouts.append({"index": li, "name": lay.name, "placeholders": phs})
        report["masters"].append({"index": mi, "layouts": layouts})

    for si, slide in enumerate(prs.slides, 1):
        texts = []
        for sh in slide.shapes:
            if sh.has_text_frame:
                t = sh.text_frame.text.strip().replace("\n", " / ")
                if t:
                    texts.append({
                        "name": sh.name,
                        "is_placeholder": sh.is_placeholder,
                        "ph_idx": sh.placeholder_format.idx if sh.is_placeholder else None,
                        "pos_in": [round(sh.left.inches, 2), round(sh.top.inches, 2),
                                   round(sh.width.inches, 2), round(sh.height.inches, 2)],
                        "text": t[:120],
                    })
        report["slides"].append({
            "slide": si,
            "layout": slide.slide_layout.name,
            "shape_count": len(slide.shapes),
            "text_shapes": texts,
        })

    # Inspect theme1.xml and slideLayouts/*.xml for true rendered palette & fonts
    with zipfile.ZipFile(args.pptx) as z:
        names = sorted(z.namelist())
        if "ppt/theme/theme1.xml" in names:
            root = ET.fromstring(z.read("ppt/theme/theme1.xml"))
            color_tags = ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3",
                          "accent4", "accent5", "accent6", "hlink", "folHlink")
            for el in root.iter():
                tag = el.tag.split("}")[-1]
                if tag in color_tags:
                    vals = [(c.tag.split("}")[-1], c.attrib.get("val") or c.attrib.get("lastClr"))
                            for c in el]
                    report["theme_colors"][tag] = vals
                elif tag in ("majorFont", "minorFont"):
                    fdict = {}
                    for c in el:
                        ct = c.tag.split("}")[-1]
                        if ct in ("latin", "ea", "cs"):
                            fdict[ct] = c.attrib.get("typeface", "")
                    report["theme_fonts"][tag] = fdict

        for fn in names:
            if re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", fn):
                root = ET.fromstring(z.read(fn))
                colors = sorted({el.attrib["val"].upper() for el in root.iter()
                                 if el.tag.endswith("srgbClr") and "val" in el.attrib})
                fonts = sorted({(el.tag.split("}")[-1], el.attrib["typeface"])
                                for el in root.iter()
                                if el.tag.split("}")[-1] in ("latin", "ea")
                                and el.attrib.get("typeface")})
                if colors or fonts:
                    report["layout_xml_styles"][os.path.basename(fn)] = {
                        "srgb_colors": colors,
                        "fonts": fonts,
                    }

    _write_json(args.output, report)
    layout_colors = sorted({c for v in report["layout_xml_styles"].values() for c in v["srgb_colors"]})
    print(f"Inspected: {report['num_slides']} slides, {report['slide_width_in']}x{report['slide_height_in']} in")
    print(f"Layout RGB colors: {layout_colors[:16]}")
    print(f"Written to: {args.output}")


# ---------------------------------------------------------------------------
# Subcommand 2: audit
# ---------------------------------------------------------------------------
DEFAULT_LEFTOVERS = ["202X", "姓 名", "单击此处", "编辑母版", "Lorem ipsum", "[TBD"]


def cmd_audit(args):
    from pptx import Presentation

    prs = Presentation(args.pptx)
    per_slide_text = []
    min_fonts = {}
    pic_counts = {}
    photo_slots = {}

    for si, slide in enumerate(prs.slides, 1):
        chunks = []
        min_pt = 999.0
        pics = 0
        slots = 0
        for sh in slide.shapes:
            if sh.shape_type == 13:  # PICTURE
                pics += 1
            if sh.has_text_frame:
                raw = sh.text_frame.text.strip()
                if raw:
                    chunks.append(raw.replace("\n", ""))
                    if "照片占位" in raw or "建议插入照片" in raw:
                        slots += 1
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        if r.font.size and r.text.strip():
                            pt = r.font.size.pt
                            if pt < min_pt and "占位" not in r.text and "替换" not in r.text:
                                min_pt = pt
        per_slide_text.append(" | ".join(chunks))
        min_fonts[str(si)] = None if min_pt == 999.0 else round(min_pt, 1)
        pic_counts[str(si)] = pics
        photo_slots[str(si)] = slots

    issues = []
    missing_facts = []
    expected_slides = None

    if args.facts:
        with open(args.facts, "r", encoding="utf-8") as f:
            facts = json.load(f)
        expected_slides = facts.get("expected_slides")
        if expected_slides is not None and len(prs.slides) != expected_slides:
            issues.append(f"Slide count mismatch: got {len(prs.slides)}, expected {expected_slides}")
        for snum_str, terms in facts.get("per_slide", {}).items():
            idx = int(snum_str) - 1
            if idx < 0 or idx >= len(per_slide_text):
                missing_facts.append({"slide": int(snum_str), "term": "<slide missing>"})
                continue
            txt = per_slide_text[idx]
            for term in terms:
                if term.replace("\n", "") not in txt:
                    missing_facts.append({"slide": int(snum_str), "term": term})
        if missing_facts:
            issues.append(f"Missing {len(missing_facts)} required fact(s)")

    leftovers = []
    bad_terms = list(DEFAULT_LEFTOVERS)
    for si, txt in enumerate(per_slide_text, 1):
        for term in bad_terms:
            if term in txt:
                leftovers.append({"slide": si, "term": term})
    if leftovers:
        issues.append(f"Found {len(leftovers)} leftover placeholder string(s)")

    blue_hits = []
    if args.forbid_blue:
        with zipfile.ZipFile(args.pptx) as z:
            for fn in sorted(z.namelist()):
                if re.match(r"ppt/slides/slide\d+\.xml$", fn):
                    root = ET.fromstring(z.read(fn))
                    for el in root.iter():
                        if el.tag.endswith("srgbClr"):
                            val = el.attrib.get("val", "").upper()
                            if len(val) == 6:
                                r, g, b = int(val[0:2], 16), int(val[2:4], 16), int(val[4:6], 16)
                                if b - max(r, g) >= 25:
                                    blue_hits.append({"part": os.path.basename(fn), "rgb": val})
        if blue_hits:
            issues.append(f"Found {len(blue_hits)} bluish RGB color(s)")

    small_font_slides = []
    if args.min_font is not None:
        for k, v in min_fonts.items():
            if v is not None and v < args.min_font:
                small_font_slides.append({"slide": int(k), "min_pt": v})

    report = {
        "file": os.path.abspath(args.pptx),
        "num_slides": len(prs.slides),
        "expected_slides": expected_slides,
        "missing_facts": missing_facts,
        "leftovers": leftovers,
        "blue_hits": blue_hits,
        "min_fonts_pt": min_fonts,
        "below_min_font": small_font_slides,
        "picture_counts": pic_counts,
        "photo_slot_counts": photo_slots,
        "passed": len(issues) == 0,
        "issues": issues,
    }
    _write_json(args.output, report)

    status = "PASS" if report["passed"] else "FAIL"
    print(f"Audit [{status}]: {report['num_slides']} slides | missing_facts={len(missing_facts)} "
          f"| leftovers={len(leftovers)} | blue_hits={len(blue_hits)} | below_min_font={len(small_font_slides)}")
    print(f"Written to: {args.output}")
    if args.strict and not report["passed"]:
        sys.exit(1)


# ---------------------------------------------------------------------------
# Subcommand 3: render
# ---------------------------------------------------------------------------
def _parse_slide_selection(spec, total):
    if not spec:
        return list(range(1, total + 1))
    result = set()
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            for n in range(int(a), int(b) + 1):
                if 1 <= n <= total:
                    result.add(n)
        else:
            n = int(part)
            if 1 <= n <= total:
                result.add(n)
    return sorted(result)


def cmd_render(args):
    import pymupdf

    soffice = shutil.which("soffice") or os.path.expanduser("~/.local/bin/soffice")
    if not soffice or not os.path.exists(soffice):
        print("Error: LibreOffice (soffice) not found in PATH or ~/.local/bin/soffice", file=sys.stderr)
        sys.exit(1)

    outdir = os.path.abspath(args.outdir)
    os.makedirs(outdir, exist_ok=True)

    # Create local fontconfig mapping Windows Chinese fonts to installed macOS/Linux font
    ea_font = args.ea_font
    aliases = [
        "微软雅黑", "Microsoft YaHei", "Microsoft YaHei UI",
        "黑体", "SimHei", "等线", "DengXian", "等线 Light",
        "思源黑体", "Source Han Sans SC", "Noto Sans CJK SC",
    ]
    alias_xml = "\n".join(
        f'  <alias><family>{fam}</family><prefer><family>{ea_font}</family></prefer></alias>'
        for fam in aliases
    )
    fonts_conf = os.path.join(outdir, "fonts.conf")
    with open(fonts_conf, "w", encoding="utf-8") as f:
        f.write(
            '<?xml version="1.0"?>\n'
            '<!DOCTYPE fontconfig SYSTEM "fonts.dtd">\n'
            '<fontconfig>\n'
            '  <include ignore_missing="yes">/opt/homebrew/etc/fonts/fonts.conf</include>\n'
            '  <include ignore_missing="yes">/usr/local/etc/fonts/fonts.conf</include>\n'
            '  <dir>/System/Library/Fonts</dir>\n'
            '  <dir>/Library/Fonts</dir>\n'
            f'{alias_xml}\n'
            '</fontconfig>\n'
        )

    # Clean previous PDF of same basename
    stem = os.path.splitext(os.path.basename(args.pptx))[0]
    expected_pdf = os.path.join(outdir, f"{stem}.pdf")
    if os.path.exists(expected_pdf):
        os.remove(expected_pdf)

    env = os.environ.copy()
    env["FONTCONFIG_FILE"] = fonts_conf
    proc = subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", outdir, os.path.abspath(args.pptx)],
        env=env, capture_output=True, text=True,
    )
    if proc.returncode != 0:
        print(f"Error: soffice failed (code {proc.returncode}):\n{proc.stderr}", file=sys.stderr)
        sys.exit(1)

    pdf_path = expected_pdf
    if not os.path.exists(pdf_path):
        pdfs = sorted(glob.glob(os.path.join(outdir, "*.pdf")), key=os.path.getmtime, reverse=True)
        if not pdfs:
            print("Error: No PDF generated by LibreOffice", file=sys.stderr)
            sys.exit(1)
        pdf_path = pdfs[0]

    doc = pymupdf.open(pdf_path)
    pages = _parse_slide_selection(args.slides, len(doc))
    written = []
    for pnum in pages:
        pix = doc[pnum - 1].get_pixmap(dpi=args.dpi)
        png_path = os.path.join(outdir, f"slide_{pnum:02d}.png")
        pix.save(png_path)
        written.append(png_path)

    print(f"Rendered {len(written)}/{len(doc)} slide(s) at {args.dpi} DPI to: {outdir}")
    for wp in written:
        print(f"  {wp}")


# ---------------------------------------------------------------------------
# Subcommand 4: trim-bg
# ---------------------------------------------------------------------------
def cmd_trim_bg(args):
    import numpy as np
    from PIL import Image

    im = Image.open(args.image).convert("RGB")
    arr = np.array(im, dtype=float)
    dist = np.sqrt(((255.0 - arr) ** 2).sum(axis=2))
    mask = dist > args.dist_thresh
    ys, xs = np.where(mask)
    if len(ys) == 0:
        print("Error: Image appears entirely white under dist_thresh", file=sys.stderr)
        sys.exit(1)

    pad = args.pad
    y0, y1 = max(0, int(ys.min()) - pad), min(arr.shape[0], int(ys.max()) + pad)
    x0, x1 = max(0, int(xs.min()) - pad), min(arr.shape[1], int(xs.max()) + pad)

    alpha = np.clip((dist - args.alpha_low) / max(1.0, args.alpha_span), 0.0, 1.0)
    rgba = np.zeros((arr.shape[0], arr.shape[1], 4), dtype=np.uint8)
    rgba[:, :, :3] = arr.astype(np.uint8)
    rgba[:, :, 3] = (alpha * 255.0).astype(np.uint8)

    out_im = Image.fromarray(rgba).crop((x0, y0, x1, y1))
    _ensure_parent(args.output)
    out_im.save(args.output)
    print(f"Trimmed {im.size} -> {out_im.size} RGBA PNG: {args.output}")


# ---------------------------------------------------------------------------
# CLI Entry
# ---------------------------------------------------------------------------
def main():
    parser = argparse.ArgumentParser(description="ppt-craft PPTX inspect / audit / render / trim-bg CLI")
    sub = parser.add_subparsers(dest="command", required=True)

    p_ins = sub.add_parser("inspect", help="Inspect template layouts, placeholders, colors, and fonts")
    p_ins.add_argument("pptx", help="Path to PPTX file")
    p_ins.add_argument("--output", required=True, help="Output JSON path")
    p_ins.set_defaults(func=cmd_inspect)

    p_aud = sub.add_parser("audit", help="Audit slide count, facts, leftovers, colors, and font sizes")
    p_aud.add_argument("pptx", help="Path to PPTX file")
    p_aud.add_argument("--output", required=True, help="Output JSON path")
    p_aud.add_argument("--facts", help="Optional JSON file with expected_slides and per_slide terms")
    p_aud.add_argument("--forbid-blue", action="store_true", help="Flag strongly bluish RGB colors in slides")
    p_aud.add_argument("--min-font", type=float, default=10.5, help="Minimum readable font size threshold (pt)")
    p_aud.add_argument("--strict", action="store_true", help="Exit 1 if any issue is found")
    p_aud.set_defaults(func=cmd_audit)

    p_ren = sub.add_parser("render", help="Render PPTX slides to PNG with CJK fontconfig mapping")
    p_ren.add_argument("pptx", help="Path to PPTX file")
    p_ren.add_argument("--outdir", required=True, help="Directory for PDF, fonts.conf, and PNG outputs")
    p_ren.add_argument("--dpi", type=int, default=150, help="PNG render DPI (default: 150)")
    p_ren.add_argument("--slides", help="Optional slide filter, e.g. '1,3-5'")
    p_ren.add_argument("--ea-font", default="Hiragino Sans GB", help="Installed CJK font alias target")
    p_ren.set_defaults(func=cmd_render)

    p_trm = sub.add_parser("trim-bg", help="Make pure-white background transparent and crop excess margin")
    p_trm.add_argument("image", help="Input JPG/PNG image")
    p_trm.add_argument("--output", required=True, help="Output RGBA PNG path")
    p_trm.add_argument("--dist-thresh", type=float, default=20.0, help="White distance threshold for crop bbox")
    p_trm.add_argument("--alpha-low", type=float, default=7.0, help="Distance below which alpha is 0")
    p_trm.add_argument("--alpha-span", type=float, default=18.0, help="Ramp width from transparent to opaque")
    p_trm.add_argument("--pad", type=int, default=14, help="Padding pixels around cropped bbox")
    p_trm.set_defaults(func=cmd_trim_bg)

    args = parser.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
