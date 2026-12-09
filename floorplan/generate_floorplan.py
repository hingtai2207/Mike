#!/usr/bin/env python3
"""NOC floorplan for a Muse-legal 2 mm x 1 mm die.

X = 2 mm, Y = 1 mm, area 2.00 mm^2, aspect ratio 2.
Two flying-cap groups fit side by side. Four do not.
"""

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from lxml import etree
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

# Muse 65 nm shared block: Y is 1, 2 or 3 mm; X >= 0.6 mm; AR <= 3.
# This die is X = 2 mm, Y = 1 mm.
DIE_W = 2000
DIE_H = 1000
# Inches per micrometre. Page 1 draws the 2 mm die at this scale.
# Later pages use the same number, so a copied shape lands at the same size.
INCH_PER_UM = 8.2 / DIE_W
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
    blank = prs.slide_layouts[6]
    draw_chip(prs.slides.add_slide(blank))
    draw_transistors(prs.slides.add_slide(blank))
    draw_mlcc_plates(prs.slides.add_slide(blank))
    draw_bond_pads(prs.slides.add_slide(blank))
    draw_mlcc_01005(prs.slides.add_slide(blank))
    return prs


def draw_chip(slide):
    plot_w = INCH_PER_UM * DIE_W
    scale = INCH_PER_UM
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
    # Pads on the four edges stop where the perpendicular pad row begins,
    # so the corners do not stack two pads on top of each other.
    inner = pad_outer + PAD_RADIAL
    half = PAD_TANG / 2

    def centers_along(length):
        first = inner + half
        last = length - inner - half
        span = last - first
        count = int(span // PAD_PITCH) + 1
        used = (count - 1) * PAD_PITCH
        start = first + (span - used) / 2
        return [start + i * PAD_PITCH for i in range(count)]

    top_names = ["VIN", "VH", "VM", "VL", "VOUT"]
    bot_names = ["PGND", "AGND"]
    left_names = ["AVDD", "CLK", "EN", "VREF", "DT", "PH", "MODE"]
    right_names = ["HM_H", "HM_M", "ML_M", "ML_L", "LDO", "GND"]
    for i, cx in enumerate(centers_along(DIE_W)):
        box(cx - half, pad_outer, PAD_TANG, PAD_RADIAL, "F4EAD2", top_names[i % len(top_names)], 7, name=f"pad-top-{i}")
        box(cx - half, DIE_H - pad_outer - PAD_RADIAL, PAD_TANG, PAD_RADIAL, "F4EAD2", bot_names[i % len(bot_names)], 7, name=f"pad-bot-{i}")
    for i, cy in enumerate(centers_along(DIE_H)):
        box(pad_outer, cy - half, PAD_RADIAL, PAD_TANG, "F4EAD2", left_names[i % len(left_names)], 7, name=f"pad-left-{i}")
        box(DIE_W - pad_outer - PAD_RADIAL, cy - half, PAD_RADIAL, PAD_TANG, "F4EAD2", right_names[i % len(right_names)], 7, name=f"pad-right-{i}")

    notes = slide.shapes.add_textbox(Inches(8.55), Inches(0.35), Inches(4.5), Inches(6.8))
    write_lines(
        notes,
        [
            ("X = 2 mm，Y = 1 mm", 18, True),
            ("含 seal ring，面积 2.00 mm²。后面几页的管子、MLCC 盘子和 PAD 与这一页同一比例，复制过来就是芯片上的大小。", 13, False),
            ("四边都摆了 pad，外沿距 seal ring 内沿 10 µm。pitch 100 µm，拐角留出相邻那一排 pad 的位置，避免叠在一起。10 µm 和 seal 宽 12 µm 是占位。", 13, False),
            ("2V 有两套：230×220 µm 和 110×440 µm。1V 是 110×230 µm，2.5V 是 500×110 µm。宽在前，高在后。", 13, False),
            ("第 2 页是这三种管子。第 3 页是 4 个 0201 盘子。第 4 页是 PAD。第 5 页是 4 个 01005 盘子。都是整组拖动。", 13, False),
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


def um(value):
    return Inches(value * INCH_PER_UM)


def part_box(slide, x_um, y_um, w_um, h_um, fill, text, size=12, line="222222", name="", dashed=False, bold=True):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, um(x_um), um(y_um), um(w_um), um(h_um))
    shape.name = name or text[:24]
    if fill is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(fill)
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = rgb(line)
        shape.line.width = Pt(0.75)
        if dashed:
            shape.line.dash_style = 4
    write(shape, text, size, bold, "111111")
    return shape


def group_shapes(slide, shapes, name):
    """Make one draggable group. Child coordinates become relative to the group."""
    elements = [shape._element for shape in shapes]
    offs = []
    for element in elements:
        off = element.find(".//" + qn("a:off"))
        ext = element.find(".//" + qn("a:ext"))
        offs.append((int(off.get("x")), int(off.get("y")), int(ext.get("cx")), int(ext.get("cy")), off))
    min_x = min(item[0] for item in offs)
    min_y = min(item[1] for item in offs)
    max_x = max(item[0] + item[2] for item in offs)
    max_y = max(item[1] + item[3] for item in offs)
    sp_tree = slide.shapes._spTree
    for element in elements:
        sp_tree.remove(element)
    for x, y, _cx, _cy, off in offs:
        off.set("x", str(x - min_x))
        off.set("y", str(y - min_y))
    group = etree.Element(qn("p:grpSp"))
    nv = etree.SubElement(group, qn("p:nvGrpSpPr"))
    c_nv_pr = etree.SubElement(nv, qn("p:cNvPr"))
    used = [int(node.get("id")) for node in sp_tree.iter(qn("p:cNvPr")) if node.get("id")]
    c_nv_pr.set("id", str(max(used, default=1) + 1))
    c_nv_pr.set("name", name)
    etree.SubElement(nv, qn("p:cNvGrpSpPr"))
    etree.SubElement(nv, qn("p:nvPr"))
    grp_pr = etree.SubElement(group, qn("p:grpSpPr"))
    xfrm = etree.SubElement(grp_pr, qn("a:xfrm"))
    off = etree.SubElement(xfrm, qn("a:off"))
    off.set("x", str(min_x))
    off.set("y", str(min_y))
    ext = etree.SubElement(xfrm, qn("a:ext"))
    ext.set("cx", str(max_x - min_x))
    ext.set("cy", str(max_y - min_y))
    ch_off = etree.SubElement(xfrm, qn("a:chOff"))
    ch_off.set("x", "0")
    ch_off.set("y", "0")
    ch_ext = etree.SubElement(xfrm, qn("a:chExt"))
    ch_ext.set("cx", str(max_x - min_x))
    ch_ext.set("cy", str(max_y - min_y))
    for element in elements:
        group.append(element)
    sp_tree.append(group)


def slide_title(slide, text):
    box = slide.shapes.add_textbox(Inches(0.3), Inches(0.12), Inches(12.5), Inches(0.4))
    write(box, text, 16, True, "111111")


def draw_transistors(slide):
    slide_title(slide, "和第一页同一比例。点一个，复制到第一页，大小不用改。宽 × 高。")
    caption = slide.shapes.add_textbox(um(40), um(80), um(1600), um(70))
    write(caption, "2V   230 µm × 220 µm", 16, True, "111111")
    for index in range(6):
        part_box(slide, 40 + index * 280, 170, 230, 220, "F3E0C0", "2V", 16, name=f"fet-2v-{index}")
    caption = slide.shapes.add_textbox(um(40), um(430), um(1600), um(70))
    write(caption, "1V   110 µm × 230 µm", 16, True, "111111")
    for index in range(10):
        part_box(slide, 40 + index * 160, 520, 110, 230, "FFFFFF", "1V", 14, name=f"fet-1v-{index}")
    caption = slide.shapes.add_textbox(um(40), um(800), um(1600), um(70))
    write(caption, "2.5V   500 µm × 110 µm", 16, True, "111111")
    for index in range(2):
        part_box(slide, 40 + index * 580, 890, 500, 110, "F3E6C4", "2.5V", 16, name=f"fet-25-{index}")
    caption = slide.shapes.add_textbox(um(40), um(1060), um(1600), um(70))
    write(caption, "2V   110 µm × 440 µm", 16, True, "111111")
    for index in range(6):
        part_box(slide, 40 + index * 160, 1150, 110, 440, "F3E0C0", "2V", 14, name=f"fet-2v-tall-{index}")


def mlcc_plate(slide, origin_x, origin_y, name):
    """0201 landing: 5 pads at 72 µm, four rows each end. One group."""
    made = []
    rows = [(0, "wb"), (72, "wb"), (144, "smt"), (216, "smt"), (594, "smt"), (666, "smt"), (738, "wb"), (810, "wb")]
    for top, kind in rows:
        fill = "D08A45" if kind == "smt" else "F3E2B0"
        for col in range(5):
            made.append(part_box(
                slide, origin_x + col * PITCH, origin_y + top, PAD, PAD, fill, "", 8,
                name=f"{name}-{kind}-{col}",
            ))
    made.append(part_box(
        slide, origin_x + 24, origin_y + 126, CAP_W, CAP_L, None, "0201", 12,
        line="2D6A45", dashed=True, name=f"{name}-body",
    ))
    made.append(part_box(
        slide, origin_x, origin_y + 150, 4 * PITCH + PAD, 36, None, "P", 12, line=None, name=f"{name}-P",
    ))
    made.append(part_box(
        slide, origin_x, origin_y + 600, 4 * PITCH + PAD, 36, None, "N", 12, line=None, name=f"{name}-N",
    ))
    group_shapes(slide, made, name)


def mlcc_plate_01005(slide, origin_x, origin_y, name):
    """01005 landing. Body 400×200, electrode 100 µm, so one solder row."""
    made = []
    span = 2 * PITCH + PAD
    rows = [(0, "wb"), (72, "wb"), (144, "smt"), (444, "smt"), (516, "wb"), (588, "wb")]
    for top, kind in rows:
        fill = "D08A45" if kind == "smt" else "F3E2B0"
        for col in range(3):
            made.append(part_box(
                slide, origin_x + col * PITCH, origin_y + top, PAD, PAD, fill, "", 8,
                name=f"{name}-{kind}-{col}",
            ))
    made.append(part_box(
        slide, origin_x + 2, origin_y + 124, 200, 400, None, "01005", 12,
        line="2D6A45", dashed=True, name=f"{name}-body",
    ))
    made.append(part_box(
        slide, origin_x, origin_y + 148, span, 32, None, "P", 12, line=None, name=f"{name}-P",
    ))
    made.append(part_box(
        slide, origin_x, origin_y + 448, span, 32, None, "N", 12, line=None, name=f"{name}-N",
    ))
    group_shapes(slide, made, name)


def draw_mlcc_01005(slide):
    slide_title(slide, "01005 盘子，和第一页同一比例。整组拖动。橙是焊接，浅黄是打线。")
    note = slide.shapes.add_textbox(um(40), um(70), um(2200), um(80))
    write(note, "本体 400×200 µm，电极 100 µm。宽度放 3 个 60 µm 焊盘，pitch 72 µm，一排 204 µm。每端一排焊接、两排打线。", 14, False, "111111")
    for index in range(4):
        mlcc_plate_01005(slide, 40 + index * 280, 180, f"MLCC01005-{index + 1}")


def draw_mlcc_plates(slide):
    slide_title(slide, "0201 放置盘子，和第一页同一比例。一排 5 个 60 µm、pitch 72 µm。橙是焊接，浅黄是打线。整组拖动。")
    for index in range(4):
        mlcc_plate(slide, 40 + index * 420, 160, f"MLCC-{index + 1}")


def draw_bond_pads(slide):
    slide_title(slide, "PAD，和第一页左右短边同一比例。径向 60 µm，切向 72 µm。外沿距 seal ring 内沿 10 µm。")
    for index in range(12):
        col = index % 6
        row = index // 6
        part_box(
            slide, 40 + col * 120, 200 + row * 140, PAD_RADIAL, PAD_TANG,
            "F4EAD2", "PAD", 10, name=f"bond-{index}",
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
