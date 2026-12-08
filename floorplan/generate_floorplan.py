#!/usr/bin/env python3
"""Preliminary NOC floorplan.

Die area is exactly 2.00 mm^2 including the seal ring.
Four flying caps use the same neighbor pattern. Real pad and FET
sizes do not fit in that area; slide 1 is the packed 2 mm^2 view,
slide 2 is one capacitor at true micrometers.
"""

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

# Die including seal ring. 1600 * 1250 = 2_000_000 µm^2.
DIE_W = 1600
DIE_H = 1250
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
    x_right = x_pad + (4 * PITCH + PAD) + 8
    tile_w = x_right + FET_W

    # Pad rows. y is the top of each 60 µm pad. Two wirebond rows, then two solder rows,
    # ceramic gap, then the mirror at the other terminal.
    p_rows = [(92, "wb"), (164, "wb"), (236, "smt"), (308, "smt")]
    n_rows = [(686, "smt"), (758, "smt"), (830, "wb"), (902, "wb")]

    add(x_inner, 0, FET_W, FET_2V_H, "F3E0C0", "S1\n2V", 14, name="S1", weight=True)
    add(x_inner, FET_2V_H / 2, FET_W, 3, "333333", line="333333", name="S1-mid")
    add(x_right, 0, FET_W, FET_2V_H, "F3E0C0", "S2\n2V", 14, name="S2", weight=True)
    add(x_right, FET_2V_H / 2, FET_W, 3, "333333", line="333333", name="S2-mid")
    add(x_inner, 594, FET_W, FET_2V_H, "F3E0C0", "S4\n2V", 14, name="S4", weight=True)
    add(x_inner, 594 + FET_2V_H / 2, FET_W, 3, "333333", line="333333", name="S4-mid")
    add(x_outer, 240, FET_W, FET_1V_H, "FFFFFF", "S3\n1V", 14, name="S3", weight=True)
    add(x_outer, 709, FET_W, FET_1V_H, "FFFFFF", "S5\n1V", 14, name="S5", weight=True)
    add(x_right, 709, FET_W, FET_1V_H, "FFFFFF", "S6\n1V", 14, name="S6", weight=True)

    for top, kind in p_rows + n_rows:
        fill = "D08A45" if kind == "smt" else "F3E2B0"
        for col in range(5):
            add(x_pad + col * PITCH, top, PAD, PAD, fill, line="333333", name=f"{kind}-{col}")

    add(x_pad + 24, 227, CAP_W, CAP_L, None, "", line="2D6A45", dashed=True, name="0201")
    span = 4 * PITCH + PAD
    shapes.append(dict(x=x_pad, y=248, w=span, h=44, fill=None, text="P", size=18, line=None, name="Ptag", dashed=False, weight=True))
    shapes.append(dict(x=x_pad, y=748, w=span, h=44, fill=None, text="N", size=18, line=None, name="Ntag", dashed=False, weight=True))
    return shapes, tile_w, 1054, x_pad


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
    plot_h = 6.15
    scale = plot_h / DIE_H  # inches per µm
    ox, oy = 0.28, 0.28

    def X(um):
        return Inches(ox + um * scale)

    def Y(um):
        return Inches(oy + um * scale)

    def box(x, y, w, h, fill, text="", size=9, line="222222", name="", dashed=False, bold=False, font="111111"):
        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, X(x), Y(y), X(w) - X(0), Y(h) - Y(0))
        shape.name = name or text[:20]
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
                shape.line.dash_style = 4  # dash
        write(shape, text, size, bold, font)
        return shape

    # Die and seal ring.
    box(0, 0, DIE_W, DIE_H, "FBF8F2", name="die", line="111111")
    box(0, 0, DIE_W, SEAL, "2A2A2A", name="seal-top", line="2A2A2A")
    box(0, DIE_H - SEAL, DIE_W, SEAL, "2A2A2A", name="seal-bot", line="2A2A2A")
    box(0, 0, SEAL, DIE_H, "2A2A2A", name="seal-left", line="2A2A2A")
    box(DIE_W - SEAL, 0, SEAL, DIE_H, "2A2A2A", name="seal-right", line="2A2A2A")
    corners(slide, X, Y)

    pad_outer = SEAL + PAD_TO_SEAL
    centers_x = edge_centers(DIE_W)
    centers_y = edge_centers(DIE_H)
    top_names = ["VIN", "VH", "VM", "VL", "VOUT"]
    bot_names = ["PGND", "AGND"]
    left_names = ["AVDD", "CLK", "EN", "VREF", "DT", "PH", "MODE"]
    right_names = ["HM_H", "HM_M", "ML_M", "ML_L", "LDO", "GND"]
    for i, cx in enumerate(centers_x):
        box(cx - PAD_TANG / 2, pad_outer, PAD_TANG, PAD_RADIAL, "F4EAD2", top_names[i % len(top_names)], 7, name=f"pad-top-{i}")
        box(cx - PAD_TANG / 2, DIE_H - pad_outer - PAD_RADIAL, PAD_TANG, PAD_RADIAL, "F4EAD2", bot_names[i % len(bot_names)], 7, name=f"pad-bot-{i}")
    for i, cy in enumerate(centers_y):
        box(pad_outer, cy - PAD_TANG / 2, PAD_RADIAL, PAD_TANG, "F4EAD2", left_names[i % len(left_names)], 7, name=f"pad-left-{i}")
        box(DIE_W - pad_outer - PAD_RADIAL, cy - PAD_TANG / 2, PAD_RADIAL, PAD_TANG, "F4EAD2", right_names[i % len(right_names)], 7, name=f"pad-right-{i}")

    core = pad_outer + PAD_RADIAL + 8
    core_w = DIE_W - 2 * core
    core_h = DIE_H - 2 * core
    ldo_w = 196
    gut = 6
    cf_w = core_w - ldo_w - 8
    cell_w = (cf_w - gut) / 2
    cell_h = (core_h - gut) / 2
    tiles, tile_w, tile_h, x_pad = true_tile()
    caps = [
        (0, 0, "CF1", "VC1", "VLH", "C44747"),
        (1, 0, "CF2", "VC2", "", "888888"),
        (0, 1, "CF3", "VC3", "VLM", "2F66B5"),
        (1, 1, "CF4", "VC4", "", "888888"),
    ]
    for col, row, cf, vc, tag, tag_color in caps:
        ox = core + col * (cell_w + gut)
        oy = core + row * (cell_h + gut)
        box(ox, oy, cell_w, cell_h, "F7F6F2", name=cf, line="888888")
        sx = cell_w / tile_w
        sy = cell_h / tile_h
        for item in tiles:
            if item["name"] in ("Ptag", "Ntag"):
                continue
            text = item["text"]
            if item["name"] == "0201":
                text = cf
            box(
                ox + item["x"] * sx,
                oy + item["y"] * sy,
                item["w"] * sx,
                item["h"] * sy,
                item["fill"],
                text,
                7 if item["w"] > 80 else 6,
                item["line"] or "222222",
                name=f"{cf}-{item['name']}",
                dashed=item["dashed"],
                bold=item["weight"],
            )
        span = 4 * PITCH + PAD
        box(ox + x_pad * sx, oy + 250 * sy, span * sx, 80 * sy, None, f"{vc}P", 9, line=None, bold=True, name=f"{cf}-P")
        box(ox + x_pad * sx, oy + 740 * sy, span * sx, 80 * sy, None, f"{vc}N", 9, line=None, bold=True, name=f"{cf}-N")
        if tag:
            box(ox + 4, oy + 4, 46, 16, tag_color, tag, 8, line=tag_color, font="FFFFFF", bold=True, name=f"{cf}-tag")

    lx = core + cf_w + 8
    draw_ldo(box, lx, core, ldo_w, core_h)

    notes = slide.shapes.add_textbox(Inches(8.55), Inches(0.28), Inches(4.5), Inches(6.9))
    notes.name = "notes"
    frame = notes.text_frame
    frame.word_wrap = True
    lines = [
        ("2.00 mm² 初稿", 18, True),
        ("含 seal ring：1600 × 1250 µm。", 13, False),
        ("外围 pad 的外沿距 seal ring 内沿 10 µm，按最小间距贴边。这个 10 µm 是占位，换成手册里的最小 DRC。seal ring 宽 12 µm。", 12, False),
        ("四颗电容都是同一摆法：S1 在 P 阵列左边，S2 在右边；S4 在 N 阵列左边靠焊盘，S5 在 S4 外侧，S6 在 N 阵列右边。S3 先放在左边空档，图上标了 1V，位置还没指定。", 12, False),
        ("上排 CF1、CF2 给 VLH，CF1 标了 VLH。下排 CF3、CF4 给 VLM，CF3 标了 VLM。", 12, False),
        ("真实一颗：焊盘 60 µm、pitch 72 µm、一排 348 µm；1V 管 110×230；2V 管 110×460；0201 为 600×300。这样四组加上围边大约 3.7 mm²，装不进 2 mm²。这一页为了放进芯片，把每组纵向压短了。真实单颗在第 2 页。", 12, False),
        ("右边 LDO、nch25、四个 ShuntReg 和 250 pF 都是占位。nch25 只有一颗。改块的位置直接拖。", 12, False),
    ]
    for i, (text, size, bold) in enumerate(lines):
        p = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        p.text = text
        p.font.size = Pt(size)
        p.font.bold = bold
        p.font.name = "Microsoft YaHei"
        p.font.color.rgb = rgb("1A1A1A")
        p.space_after = Pt(8)


def draw_ldo(box, x, y, w, h):
    box(x, y, w, h, "F8F6F0", name="ldo-column")
    gap = 6
    y0 = y + 6
    box(x + 6, y0, w - 12, 70, "E5F0E2", "LDO\nctrl", 9, name="ldo-ctrl", bold=True)
    y0 += 76
    box(x + 6, y0, w - 12, 110, "F3E6C4", "nch25\n×1", 10, name="nch25", bold=True)
    y0 += 116
    rails = ["HM_H pch", "HM_M nch", "ML_M pch", "ML_L nch"]
    each = 36
    for name in rails:
        box(x + 6, y0, w - 12, each - 4, "E5F0E2", name, 8, name=name)
        y0 += each
    y0 += 4
    left_h = y + h - y0 - 6
    cap_h = max(28, (left_h - 3 * gap) / 2)
    labels = ["250p VH–HH", "250p HM–VM", "250p VM–ML", "250p LL–VL"]
    for i, label in enumerate(labels):
        cx = x + 6 + (i % 2) * ((w - 16) / 2 + 2)
        cy = y0 + (i // 2) * (cap_h + gap)
        box(cx, cy, (w - 18) / 2, cap_h, "D7E4F2", label, 7, name=label)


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
        if item["fill"] is None and not item["text"]:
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
            ("四组按这个尺寸并排，含 12 µm seal ring 和贴边 pad，芯片大约 3.7 mm²。2 mm² 那一页是压进框里的相对位置。", 13, False),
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
