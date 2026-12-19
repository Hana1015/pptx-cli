"""Minimal, Freehand-inspired CLI for writing and faithfully rendering PPTX files."""

from __future__ import annotations

import argparse
import json
import sys
import tempfile
from pathlib import Path

from pptx_cli.data.blank_template import create_blank_package
from pptx_cli.package import PptxPackage
from pptx_cli.render.browser import render_html_jobs_to_png
from pptx_cli.render.html_builder import SlideHtmlBuilder
from pptx_cli.units import parse_slide_spec
from pptx_cli.writer import (
    add_image,
    add_shape,
    add_table,
    add_text,
    apply_patch,
    delete_element,
    format_inspect_text,
    inspect_presentation,
    set_pos,
    set_text,
    slide_add,
    slide_clone,
    slide_delete,
    slide_move,
    xml_get,
    xml_list,
    xml_set,
    xml_xpath,
)

_TOP_HELP = """\
pptx-cli — minimal PPTX writer and standalone near-faithful renderer

Usage:
  pptx-cli create  <file.pptx> [--ratio 16:9|4:3]
  pptx-cli inspect <file.pptx> [slide] [--json]
  pptx-cli render  <file.pptx> [-s SPEC] [-o PATH] [-w PX] [--grid [COLS]] [--html]
  pptx-cli slide   <file.pptx> <add|clone|delete|move> ...
  pptx-cli edit    <file.pptx> <add-text|add-shape|add-image|add-table|set-text|set-pos|delete|patch> ...
  pptx-cli xml     <file.pptx> <list|get|set|xpath> ...
"""


def _parse_adj(raw: str | None) -> dict[str, int] | None:
    if not raw:
        return None
    out: dict[str, int] = {}
    for pair in raw.split(","):
        if "=" in pair:
            k, v = pair.split("=", 1)
            out[k.strip()] = int(v.strip())
    return out


def _parse_crop(raw: str | None) -> tuple[float, float, float, float] | None:
    if not raw:
        return None
    vals = [float(x.strip()) for x in raw.split(",")]
    if len(vals) != 4:
        raise ValueError("--crop requires 4 comma-separated fractions: l,t,r,b")
    return (vals[0], vals[1], vals[2], vals[3])


def _parse_cell(raw: str | None) -> tuple[int, int] | None:
    if not raw:
        return None
    parts = [int(x.strip()) for x in raw.split(",")]
    if len(parts) != 2:
        raise ValueError("--cell requires r,c (1-based)")
    return (parts[0], parts[1])


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="pptx-cli",
        usage=_TOP_HELP,
        formatter_class=argparse.RawDescriptionHelpFormatter,
        add_help=True,
    )
    sub = parser.add_subparsers(dest="cmd")

    # create
    p_create = sub.add_parser("create", help="Create a blank PPTX file")
    p_create.add_argument("file")
    p_create.add_argument("--ratio", choices=["16:9", "4:3"], default="16:9")

    # inspect
    p_ins = sub.add_parser("inspect", help="Inspect slides or elements on a slide")
    p_ins.add_argument("file")
    p_ins.add_argument("slide", nargs="?", type=int)
    p_ins.add_argument("--json", action="store_true")

    # render
    p_ren = sub.add_parser("render", help="Render slides to PNG or HTML")
    p_ren.add_argument("file")
    p_ren.add_argument("-s", "--slides", default="all", help="Slide spec, e.g. '3', '3-4', '1,3-5'")
    p_ren.add_argument("-o", "--out", default=None, help="Output PNG/HTML file or directory")
    p_ren.add_argument("-w", "--width", type=int, default=1920, help="Target PNG width in pixels")
    p_ren.add_argument("--grid", nargs="?", const=2, type=int, default=None, help="Render contact sheet with N columns")
    p_ren.add_argument("--html", action="store_true", help="Output standalone HTML without browser")
    p_ren.add_argument("--browser", default=None, help="Explicit Chrome/Edge/Chromium path")

    # slide
    p_sld = sub.add_parser("slide", help="Add, clone, delete, or reorder slides")
    p_sld.add_argument("file")
    s_sub = p_sld.add_subparsers(dest="action", required=True)
    sa = s_sub.add_parser("add")
    sa.add_argument("--layout", type=int, default=1)
    sa.add_argument("--after", type=int, default=None)
    sc = s_sub.add_parser("clone")
    sc.add_argument("num", type=int)
    sc.add_argument("--after", type=int, default=None)
    sd = s_sub.add_parser("delete")
    sd.add_argument("num", type=int)
    sm = s_sub.add_parser("move")
    sm.add_argument("src", type=int)
    sm.add_argument("dst", type=int)

    # edit
    p_ed = sub.add_parser("edit", help="Add, modify, delete, or batch-patch slide elements")
    p_ed.add_argument("file")
    e_sub = p_ed.add_subparsers(dest="action", required=True)

    et = e_sub.add_parser("add-text")
    et.add_argument("slide", type=int)
    et.add_argument("--text", required=True)
    et.add_argument("--x", required=True)
    et.add_argument("--y", required=True)
    et.add_argument("--w", required=True)
    et.add_argument("--h", required=True)
    et.add_argument("--font", default="Arial")
    et.add_argument("--size", type=float, default=18.0)
    et.add_argument("--color", default="000000")
    et.add_argument("--bold", action="store_true")
    et.add_argument("--italic", action="store_true")
    et.add_argument("--align", choices=["l", "ctr", "r", "just"], default="l")
    et.add_argument("--valign", choices=["t", "ctr", "b"], default="t")
    et.add_argument("--rot", type=float, default=0.0)
    et.add_argument("--fill", default=None)
    et.add_argument("--wrap", choices=["square", "none"], default="square")
    et.add_argument("--name", default=None)

    es = e_sub.add_parser("add-shape")
    es.add_argument("slide", type=int)
    es.add_argument("--preset", required=True)
    es.add_argument("--x", required=True)
    es.add_argument("--y", required=True)
    es.add_argument("--w", required=True)
    es.add_argument("--h", required=True)
    es.add_argument("--fill", default=None)
    es.add_argument("--stroke", default="000000")
    es.add_argument("--stroke-w", type=float, default=1.5)
    es.add_argument("--rot", type=float, default=0.0)
    es.add_argument("--adj", default=None)
    es.add_argument("--text", default=None)
    es.add_argument("--font", default="Arial")
    es.add_argument("--size", type=float, default=16.0)
    es.add_argument("--color", default="000000")
    es.add_argument("--name", default=None)

    ei = e_sub.add_parser("add-image")
    ei.add_argument("slide", type=int)
    ei.add_argument("--src", required=True)
    ei.add_argument("--x", required=True)
    ei.add_argument("--y", required=True)
    ei.add_argument("--w", default=None)
    ei.add_argument("--h", default=None)
    ei.add_argument("--crop", default=None)
    ei.add_argument("--rot", type=float, default=0.0)
    ei.add_argument("--name", default=None)

    etb = e_sub.add_parser("add-table")
    etb.add_argument("slide", type=int)
    etb.add_argument("--data", required=True)
    etb.add_argument("--x", required=True)
    etb.add_argument("--y", required=True)
    etb.add_argument("--w", required=True)
    etb.add_argument("--h", default=None)
    etb.add_argument("--font", default="Arial")
    etb.add_argument("--size", type=float, default=14.0)
    etb.add_argument("--border", default="000000")
    etb.add_argument("--header-fill", default=None)
    etb.add_argument("--name", default=None)

    est = e_sub.add_parser("set-text")
    est.add_argument("slide", type=int)
    est.add_argument("target")
    est.add_argument("--text", required=True)
    est.add_argument("--cell", default=None)

    esp = e_sub.add_parser("set-pos")
    esp.add_argument("slide", type=int)
    esp.add_argument("target")
    esp.add_argument("--x", default=None)
    esp.add_argument("--y", default=None)
    esp.add_argument("--w", default=None)
    esp.add_argument("--h", default=None)
    esp.add_argument("--rot", type=float, default=None)

    edl = e_sub.add_parser("delete")
    edl.add_argument("slide", type=int)
    edl.add_argument("target")

    epa = e_sub.add_parser("patch")
    epa.add_argument("spec", help="Path to JSON ops file or '-' for stdin")

    # xml
    p_xml = sub.add_parser("xml", help="Inspect or safely replace raw OOXML parts")
    p_xml.add_argument("file")
    x_sub = p_xml.add_subparsers(dest="action", required=True)
    x_sub.add_parser("list")
    xg = x_sub.add_parser("get")
    xg.add_argument("part")
    xs = x_sub.add_parser("set")
    xs.add_argument("part")
    xs.add_argument("input", nargs="?", default="-", help="XML file path or '-' for stdin")
    xx = x_sub.add_parser("xpath")
    xx.add_argument("part")
    xx.add_argument("expr")

    return parser


def _cmd_render(args: argparse.Namespace) -> int:
    pkg = PptxPackage.open(args.file)
    total = len(pkg.slide_paths())
    slide_nums = parse_slide_spec(args.slides, total)
    if not slide_nums:
        raise ValueError(f"No valid slides matched spec {args.slides!r} (deck has {total})")

    builder = SlideHtmlBuilder(pkg)
    out_arg = Path(args.out) if args.out else Path(args.file).with_suffix("")

    if args.grid is not None:
        doc, gw, gh = builder.build_grid_html(slide_nums, cols=args.grid)
        if args.html:
            dest = out_arg if out_arg.suffix.lower() == ".html" else out_arg / "grid.html"
            dest.parent.mkdir(parents=True, exist_ok=True)
            dest.write_text(doc, encoding="utf-8")
            print(dest)
            return 0
        dest = out_arg if out_arg.suffix.lower() == ".png" else out_arg / "grid.png"
        dpr = max(1.0, args.width / gw)
        with tempfile.TemporaryDirectory(prefix="pptx_cli_html_") as td:
            hp = Path(td) / "grid.html"
            hp.write_text(doc, encoding="utf-8")
            backend = render_html_jobs_to_png([(hp, dest, gw, gh, dpr)], browser_path=args.browser)
        print(f"{dest} ({backend})")
        return 0

    if args.html:
        if len(slide_nums) == 1 and out_arg.suffix.lower() == ".html":
            out_arg.parent.mkdir(parents=True, exist_ok=True)
            out_arg.write_text(builder.build_slide_html(slide_nums[0]), encoding="utf-8")
            print(out_arg)
        else:
            out_arg.mkdir(parents=True, exist_ok=True)
            for s in slide_nums:
                dest = out_arg / f"slide_{s:03d}.html"
                dest.write_text(builder.build_slide_html(s), encoding="utf-8")
                print(dest)
        return 0

    dpr = max(0.25, args.width / builder.css_w)
    single_file = len(slide_nums) == 1 and out_arg.suffix.lower() == ".png"
    with tempfile.TemporaryDirectory(prefix="pptx_cli_html_") as td:
        jobs: list[tuple[Path, Path, int, int, float]] = []
        for s in slide_nums:
            hp = Path(td) / f"slide_{s:03d}.html"
            hp.write_text(builder.build_slide_html(s), encoding="utf-8")
            dest = out_arg if single_file else out_arg / f"slide_{s:03d}.png"
            jobs.append((hp, dest, int(round(builder.css_w)), int(round(builder.css_h)), dpr))
        backend = render_html_jobs_to_png(jobs, browser_path=args.browser)
        for _hp, dest, _cw, _ch, _d in jobs:
            print(f"{dest} ({backend})")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = _build_parser()
    args = parser.parse_args(argv)
    if not args.cmd:
        print(_TOP_HELP, end="")
        return 0

    try:
        if args.cmd == "create":
            pkg = create_blank_package(ratio=args.ratio)
            saved = pkg.save(args.file)
            print(f"Created {saved} ({args.ratio})")
            return 0

        if args.cmd == "inspect":
            pkg = PptxPackage.open(args.file)
            info = inspect_presentation(pkg, slide_num=args.slide)
            print(json.dumps(info, indent=2, ensure_ascii=False) if args.json else format_inspect_text(info))
            return 0

        if args.cmd == "render":
            return _cmd_render(args)

        if args.cmd == "slide":
            pkg = PptxPackage.open(args.file)
            if args.action == "add":
                n = slide_add(pkg, layout_num=args.layout, after=args.after)
                pkg.save()
                print(f"Added slide {n}")
            elif args.action == "clone":
                n = slide_clone(pkg, args.num, after=args.after)
                pkg.save()
                print(f"Cloned slide {args.num} -> {n}")
            elif args.action == "delete":
                removed = slide_delete(pkg, args.num)
                pkg.save()
                print(f"Deleted slide {args.num} ({removed})")
            elif args.action == "move":
                slide_move(pkg, args.src, args.dst)
                pkg.save()
                print(f"Moved slide {args.src} -> {args.dst}")
            return 0

        if args.cmd == "edit":
            pkg = PptxPackage.open(args.file)
            if args.action == "add-text":
                sid = add_text(
                    pkg, args.slide, text=args.text, x=args.x, y=args.y, w=args.w, h=args.h,
                    font=args.font, size_pt=args.size, color=args.color, bold=args.bold,
                    italic=args.italic, align=args.align, valign=args.valign,
                    rot_deg=args.rot, fill=args.fill, wrap=args.wrap, name=args.name,
                )
                print(f"Added text id={sid}")
            elif args.action == "add-shape":
                sid = add_shape(
                    pkg, args.slide, preset=args.preset, x=args.x, y=args.y, w=args.w, h=args.h,
                    fill=args.fill, stroke=args.stroke, stroke_pt=args.stroke_w, rot_deg=args.rot,
                    adj=_parse_adj(args.adj), text=args.text, font=args.font, size_pt=args.size,
                    color=args.color, name=args.name,
                )
                print(f"Added shape id={sid}")
            elif args.action == "add-image":
                sid = add_image(
                    pkg, args.slide, src=args.src, x=args.x, y=args.y, w=args.w, h=args.h,
                    crop=_parse_crop(args.crop), rot_deg=args.rot, name=args.name,
                )
                print(f"Added image id={sid}")
            elif args.action == "add-table":
                sid = add_table(
                    pkg, args.slide, data=args.data, x=args.x, y=args.y, w=args.w, h=args.h,
                    font=args.font, size_pt=args.size, border_color=args.border,
                    header_fill=args.header_fill, name=args.name,
                )
                print(f"Added table id={sid}")
            elif args.action == "set-text":
                set_text(pkg, args.slide, args.target, args.text, cell=_parse_cell(args.cell))
                print("Updated text")
            elif args.action == "set-pos":
                set_pos(pkg, args.slide, args.target, x=args.x, y=args.y, w=args.w, h=args.h, rot_deg=args.rot)
                print("Updated position")
            elif args.action == "delete":
                delete_element(pkg, args.slide, args.target)
                print("Deleted element")
            elif args.action == "patch":
                raw = sys.stdin.read() if args.spec == "-" else Path(args.spec).read_text(encoding="utf-8")
                ops = json.loads(raw)
                if not isinstance(ops, list):
                    raise ValueError("Patch JSON must be a list of operation objects")
                for line in apply_patch(pkg, ops):
                    print(line)
            pkg.save()
            return 0

        if args.cmd == "xml":
            pkg = PptxPackage.open(args.file)
            if args.action == "list":
                for p in xml_list(pkg):
                    print(p)
            elif args.action == "get":
                sys.stdout.write(xml_get(pkg, args.part))
            elif args.action == "set":
                content = sys.stdin.read() if args.input == "-" else Path(args.input).read_text(encoding="utf-8")
                part = xml_set(pkg, args.part, content)
                pkg.save()
                print(f"Updated {part}")
            elif args.action == "xpath":
                for m in xml_xpath(pkg, args.part, args.expr):
                    print(m)
            return 0

    except Exception as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1
    return 0
