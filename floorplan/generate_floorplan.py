#!/usr/bin/env python3
"""NOC floorplan for a Muse-legal 2 mm x 1 mm die.

X = 2 mm, Y = 1 mm, area 2.00 mm^2, aspect ratio 2.
Two flying-cap groups fit side by side. Four do not.
"""

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

# Muse 65 nm shared block: Y is 1, 2 or 3 mm; X >= 0.6 mm; AR <= 3.
# This die is X = 2 mm, Y = 1 mm.
DIE_W = 2000
DIE_H = 1000
SEAL = 12
PAD_TO_SEAL = 10  # placeholder for the pad-to-seal minimum
PAD_RADIAL = 60
PAD_TANG = 72
PAD_PITCH = 100
CORNER = 110

# True 0201 landing and FET sizes, micrometers.
PAD = 60
PITCH = 72
FET_W = 110
FET_1V_H = 230
FET_2V_H = 460
CAP_L = 600
CAP_W = 300


def rgb(value):
    value = value.lstrip("#")
    return RGBColor(int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16))


def true_tile():
    """One CF in true micrometers. Origin is the top-left of the tile."""
    shapes = []

    def add(x, y, w, h, fill, text="", size=11, line="222222", name="", dashed=False, weight=False):
        shapes.append(
            dict(x=x, y=y, w=w, h=h, fill=fill, text=text, size=size, line=line, name=name, dashed=dashed, weight=weight)
        )

    x_outer = 0
    x_inner = FET_W + 10
    x_pad = x_inner + FET_W + 8
    span = 4 * PITCH + PAD
    x_right = x_pad + span + 8
    tile_w = x_right + FET_W
    # Two 460 µm FETs with a 4 µm gap set the height. The 0201 pad stack fits inside it.
    tile_h = FET_2V_H + 4 + FET_2V_H

    p_rows = [(0, "wb"), (72, "wb"), (144, "smt"), (216, "smt")]
    n_rows = [(594, "smt"), (666, "smt"), (738, "wb"), (810, "wb")]

    add(x_inner, 0, FET_W, FET_2V_H, "F3E0C0", "S1\n2V", 14, name="S1", weight=True)
    add(x_inner, FET_2V_H / 2, FET_W, 3, "333333", line="333333", name="S1-mid")
    add(x_right, 0, FET_W, FET_2V_H, "F3E0C0", "S2\n2V", 14, name="S2", weight=True)
    add(x_right, FET_2V_H / 2, FET_W, 3, "333333", line="333333", name="S2-mid")
    add(x_inner, 464, FET_W, FET_2V_H, "F3E0C0", "S4\n2V", 14, name="S4", weight=True)
    add(x_inner, 464 + FET_2V_H / 2, FET_W, 3, "333333", line="333333", name="S4-mid")
    add(x_outer, 180, FET_W, FET_1V_H, "FFFFFF", "S3\n1V", 14, name="S3", weight=True)
    add(x_outer, 590, FET_W, FET_1V_H, "FFFFFF", "S5\n1V", 14, name="S5", weight=True)
    add(x_right, 590, FET_W, FET_1V_H, "FFFFFF", "S6\n1V", 14, name="S6", weight=True)

    for top, kind in p_rows + n_rows:
        fill = "D08A45" if kind == "smt" else "F3E2B0"
        for col in range(5):
            add(x_pad + col * PITCH, top, PAD, PAD, fill, line="333333", name=f"{kind}-{col}")

    add(x_pad + 24, 126, CAP_W, CAP_L, None, "", line="2D6A45", dashed=True, name="0201")
    shapes.append(dict(x=x_pad, y=150, w=span, h=40, fill=None, text="P", size=16, line=None, name="Ptag", dashed=False, weight=True))
    shapes.append(dict(x=x_pad, y=600, w=span, h=40, fill=None, text="N", size=16, line=None, name="Ntag", dashed=False, weight=True))
    return shapes, tile_w, tile_h, x_pad


def build():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.slides.add_slide(prs.slide_layouts[6])
    prs.slides.add_slide(prs.slide_layouts[6])
    slide1 = prs.slides[0]
    slide2 = prs.slides[1]

    draw_chip(slide1)
    draw_true_tile(slide2)
    return prs


def draw_chip(slide):
    plot_w = 8.2
    scale = plot_w / DIE_W
    ox, oy = 0.22, 0.35

    def X(um):
        return Inches(ox + um * scale)

    def Y(um):
        return Inches(oy + um * scale)

    def box(x, y, w, h, fill, text="", size=9, line="222222", name="", dashed=False, bold=False, font="111111"):
        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, X(x), Y(y), X(w) - X(0), Y(h) - Y(0))
        shape.name = name or (text[:20] if text else "shape")
        if fill is None:
            shape.fill.background()
        else:
            shape.fill.solid()
            shape.fill.fore_color.rgb = rgb(fill)
        if line is None:
            shape.line.fill.background()
        else:
            shape.line.color.rgb = rgb(line)
            shape.line.width = Pt(0.6)
            if dashed:
                shape.line.dash_style = 4
        write(shape, text, size, bold, font)
        return shape

    box(0, 0, DIE_W, DIE_H, "FBF8F2", name="die", line="111111")
    box(0, 0, DIE_W, SEAL, "2A2A2A", name="seal-top", line="2A2A2A")
    box(0, DIE_H - SEAL, DIE_W, SEAL, "2A2A2A", name="seal-bot", line="2A2A2A")
    box(0, 0, SEAL, DIE_H, "2A2A2A", name="seal-left", line="2A2A2A")
    box(DIE_W - SEAL, 0, SEAL, DIE_H, "2A2A2A", name="seal-right", line="2A2A2A")
    corners(slide, X, Y)

    pad_outer = SEAL + PAD_TO_SEAL
    left_names = ["AVDD", "CLK", "EN", "VREF", "DT", "PH", "MODE", "VIN"]
    right_names = ["PGND", "VH", "VM", "VL", "HM_H", "HM_M", "ML_M", "ML_L", "LDO", "GND"]
    for i, cy in enumerate(edge_centers(DIE_H)):
        box(pad_outer, cy - PAD_TANG / 2, PAD_RADIAL, PAD_TANG, "F4EAD2", left_names[i % len(left_names)], 7, name=f"pad-left-{i}")
        box(DIE_W - pad_outer - PAD_RADIAL, cy - PAD_TANG / 2, PAD_RADIAL, PAD_TANG, "F4EAD2", right_names[i % len(right_names)], 7, name=f"pad-right-{i}")

    tiles, tile_w, tile_h, x_pad = true_tile()
    side = pad_outer + PAD_RADIAL + 8
    gap = 100
    pair_w = tile_w * 2 + gap
    y0 = (DIE_H - tile_h) / 2
    x0 = side + (DIE_W - 2 * side - pair_w) / 2
    caps = [(0, "CF1", "VC1", "VLH", "C44747"), (1, "CF2", "VC2", "", "888888")]
    span = 4 * PITCH + PAD
    for index, cf, vc, tag, tag_color in caps:
        oy = y0
        ox = x0 + index * (tile_w + gap)
        for item in tiles:
            if item["name"] in ("Ptag", "Ntag"):
                continue
            text = cf if item["name"] == "0201" else item["text"]
            box(
                ox + item["x"],
                oy + item["y"],
                item["w"],
                item["h"],
                item["fill"],
                text,
                8 if item["w"] > 80 else 6,
                item["line"] or "222222",
                name=f"{cf}-{item['name']}",
                dashed=item["dashed"],
                bold=item["weight"],
            )
        box(ox + x_pad, oy + 145, span, 36, None, f"{vc}P", 10, line=None, bold=True, name=f"{cf}-P")
        box(ox + x_pad, oy + 590, span, 36, None, f"{vc}N", 10, line=None, bold=True, name=f"{cf}-N")
        if tag:
            box(ox + 2, oy + 2, 70, 22, tag_color, tag, 9, line=tag_color, font="FFFFFF", bold=True, name=f"{cf}-tag")

    notes = slide.shapes.add_textbox(Inches(8.55), Inches(0.35), Inches(4.5), Inches(6.8))
    write_lines(
        notes,
        [
            ("X = 2 mm，Y = 1 mm", 18, True),
            ("含 seal ring，面积 2.00 mm²，长宽比 2。符合 Muse 65 nm：Y 为 1 mm，X = 2 mm ≥ 0.6 mm，AR = 2。", 13, False),
            ("左右短边有打线 pad，外沿距 seal ring 内沿 10 µm。上下长边只有 seal ring。Y 只有 1 mm，再加一排 60 µm 的 pad，924 µm 高的这一组就放不进去。10 µm 和 seal 宽 12 µm 是占位。", 13, False),
            ("CF1（VLH）和 CF2 按真实尺寸横排放。S1 在 P 左边，S2 在 P 右边；S4 在 N 左边靠焊盘，S5 在 S4 外面，S6 在 N 右边。S3 在左列空档，位置未指定。", 13, False),
            ("四组仍然放不进。一组约 0.70 × 0.92 mm。X 方向去掉左右 pad 后约 1.82 mm，只能横放两组。Y 方向 1 mm 放不了第二排。", 13, False),
            ("换成 01005 也放不下四组。高度由两颗 460 µm 的 2V 管决定，电容缩短省不掉。01005 本体宽 0.20 mm，这排 0.348 mm 的焊盘也盖不住。", 13, False),
        ],
    )


def draw_true_tile(slide):
    tiles, tile_w, tile_h, x_pad = true_tile()
    scale = 6.3 / tile_h
    ox, oy = 0.35, 0.55

    def X(um):
        return Inches(ox + um * scale)

    def Y(um):
        return Inches(oy + um * scale)

    title = slide.shapes.add_textbox(Inches(0.35), Inches(0.12), Inches(8), Inches(0.38))
    write_box(title, "单颗 CF 真实尺寸（µm）。四颗都按这个邻接关系摆。", 16, True)

    for item in tiles:
        if item["fill"] is None and not item["text"] and item["line"] is None:
            continue
        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, X(item["x"]), Y(item["y"]), X(item["w"]) - X(0), Y(item["h"]) - Y(0))
        shape.name = "true-" + item["name"]
        if item["fill"] is None:
            shape.fill.background()
        else:
            shape.fill.solid()
            shape.fill.fore_color.rgb = rgb(item["fill"])
        if item["line"] is None:
            shape.line.fill.background()
        else:
            shape.line.color.rgb = rgb(item["line"])
            shape.line.width = Pt(0.8)
            if item["dashed"]:
                shape.line.dash_style = 4
        if item.get("midline"):
            mid = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE,
                X(item["x"]),
                Y(item["y"] + item["h"] / 2),
                X(item["w"]) - X(0),
                Inches(0.01),
            )
            mid.fill.solid()
            mid.fill.fore_color.rgb = rgb("333333")
            mid.line.fill.background()
            mid.name = shape.name + "-mid"
        write(shape, item["text"], item["size"], item["weight"], "111111")

    notes = slide.shapes.add_textbox(Inches(8.4), Inches(0.55), Inches(4.6), Inches(6.5))
    write_lines(
        notes,
        [
            ("真实尺寸", 18, True),
            (f"整组外形 {tile_w:.0f} × {tile_h:.0f} µm。", 14, False),
            ("P 阵列在上，N 阵列在下。每端 8 排里的 4 排：外两排打线，里两排焊接。左右各 5 个 60 µm 焊盘，pitch 72 µm。", 13, False),
            ("S1 贴着 P 的左边，S2 贴着 P 的右边。S4 贴着 N 的左边，S5 在 S4 外面，S6 贴着 N 的右边。", 13, False),
            ("S1、S2、S4 是 2V 堆叠，110×460，中间一条线是串联。S3、S5、S6 是 1V，110×230。", 13, False),
            ("虚线是 0201 本体 600×300。焊接盘按电极 150 µm 来摆。", 13, False),
            ("S3 不在你指定的边上，先放在左列中间，拖走即可。", 13, False),
            ("一颗 704 × 924 µm。X = 2 mm、Y = 1 mm 的芯片横着只能放两颗，竖着放不了第二排。", 13, False),
        ],
    )


def corners(slide, X, Y):
    k = 70
    specs = [
        (0, 0, [(k, 0), (0, k)]),
        (DIE_W, 0, [(-k, 0), (0, k)]),
        (0, DIE_H, [(k, 0), (0, -k)]),
        (DIE_W, DIE_H, [(-k, 0), (0, -k)]),
    ]
    for x0, y0, pts in specs:
        builder = slide.shapes.build_freeform(X(x0), Y(y0))
        builder.add_line_segments([(X(x0 + dx), Y(y0 + dy)) for dx, dy in pts], close=True)
        shape = builder.convert_to_shape()
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb("7AA57A")
        shape.line.color.rgb = rgb("2D5A32")
        shape.name = "corner"


def edge_centers(length):
    margin = CORNER + PAD_TANG / 2
    usable = length - 2 * margin
    count = int(usable // PAD_PITCH)
    span = count * PAD_PITCH
    start = (length - span) / 2 + PAD_PITCH / 2
    return [start + i * PAD_PITCH for i in range(count)]


def write(shape, text, size, bold, font):
    frame = shape.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.auto_size = None
    frame.margin_left = Emu(20000)
    frame.margin_right = Emu(20000)
    frame.margin_top = Emu(10000)
    frame.margin_bottom = Emu(10000)
    body = frame._txBody.find(qn("a:bodyPr"))
    body.set("anchor", "ctr")
    lines = text.split("\n") if text else [""]
    for i, line in enumerate(lines):
        p = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        p.text = line
        p.alignment = PP_ALIGN.CENTER
        p.font.size = Pt(size)
        p.font.bold = bold
        p.font.name = "Microsoft YaHei"
        p.font.color.rgb = rgb(font)
        p.space_before = Pt(0)
        p.space_after = Pt(0)


def write_box(shape, text, size, bold):
    write(shape, text, size, bold, "111111")


def write_lines(shape, lines):
    frame = shape.text_frame
    frame.word_wrap = True
    for i, (text, size, bold) in enumerate(lines):
        p = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        p.text = text
        p.font.size = Pt(size)
        p.font.bold = bold
        p.font.name = "Microsoft YaHei"
        p.font.color.rgb = rgb("1A1A1A")
        p.space_after = Pt(8)


if __name__ == "__main__":
    prs = build()
    out = "/agent/repos/Mike/floorplan/noc_floorplan.pptx"
    prs.save(out)
    print(out)
