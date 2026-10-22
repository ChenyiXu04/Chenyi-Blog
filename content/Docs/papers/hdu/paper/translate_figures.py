# -*- coding: utf-8 -*-
"""把正文插图中的英文标注换成中文，保留原图中的重建结果和曲线。"""

import os
from collections import defaultdict

import pymupdf
from PIL import Image, ImageDraw, ImageFont

ROOT = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(os.path.dirname(ROOT), "longdpm")
OUT = os.path.join(ROOT, "正文图片-中文")
FONT_PATH = "/System/Library/Fonts/Hiragino Sans GB.ttc"
ZOOM = 2.4

# 与正文用词一致。方法名 V-DPM、LongDPM、VGGT 保持原文。
LINE_ZH = {
    "Static-only; Motion-inconsistent": "仅静态，运动不一致",
    "Short-range; Unscalable": "短程，难以扩展",
    "Long Sequences": "长序列",
    "3D Reconstruction": "三维重建",
    "Feedforwad": "前馈式",
    "4D Reconstruction": "四维重建",
    "chunk": "片段",
    "Static-scene video": "静态场景视频",
    "Chunk-Wise Alignment": "分块对齐",
    "Static Point Map": "静态点图",
    "VGGT Backbone": "VGGT 主干",
    "Time-variant Point Maps": "时变点图",
    "Time-synchronised Point Maps": "同步点图",
    "Dynamic-scene video": "动态场景视频",
    "Static Anchoring": "静态锚点",
    "Vit Encoder": "ViT 编码器",
    "Decoding Heads": "解码头",
    "Alternating Attention": "交替注意力",
    "3D Point Tracking Model": "三维点跟踪模型",
    "Chunk": "片段",
    "Static-Aware Overlap Abstraction": "静态感知\n重叠抽象",
    "Trajectory Association": "轨迹关联",
    "Dynamic Fusion": "动态融合",
    "Memory: V-DPM": "显存：V-DPM",
    "Memory: LongDPM": "显存：LongDPM",
    "Time: V-DPM": "时间：V-DPM",
    "Time: LongDPM": "时间：LongDPM",
    "Limit 36GB": "上限 36GB",
    "Number of Input Views": "输入视图数量",
    "GPU Usage (GB)": "显存（GB）",
    "Time (s)": "时间（秒）",
    "chunk 1": "片段 1",
    "chunk n": "片段 n",
    "Input Video": "输入视频",
    "Overlap Registration": "重叠配准",
    "Base-Window": "基线窗口",
    "Ours w/o Global Aligning": "本文（无全局对齐）",
}


def rgb(value):
    return ((value >> 16) & 255, (value >> 8) & 255, value & 255)


def dist(a, b):
    return abs(a[0] - b[0]) + abs(a[1] - b[1]) + abs(a[2] - b[2])


def union_bbox(spans):
    return (
        min(s["bbox"][0] for s in spans),
        min(s["bbox"][1] for s in spans),
        max(s["bbox"][2] for s in spans),
        max(s["bbox"][3] for s in spans),
    )


def join_text(spans):
    return " ".join(s["text"].strip() for s in spans if s["text"].strip()).replace("  ", " ")


def collect_spans(page):
    spans = []
    for block in page.get_text("dict")["blocks"]:
        if block.get("type") != 0:
            continue
        for line in block["lines"]:
            direction = line.get("dir", (1, 0))
            for span in line["spans"]:
                text = span["text"].strip()
                if not text:
                    continue
                spans.append(
                    {
                        "text": text,
                        "bbox": span["bbox"],
                        "color": rgb(span["color"]),
                        "dir": direction,
                        "size": span["size"],
                    }
                )
    return spans


def cluster_horizontal(spans):
    """同一行、从左到右紧挨着的文字才合成一条标注。"""
    def mid_y(span):
        return (span["bbox"][1] + span["bbox"][3]) / 2

    rows = []
    ordered = sorted(spans, key=lambda s: (round(mid_y(s), 0), s["bbox"][0]))
    for span in ordered:
        if rows:
            prev = rows[-1][-1]
            same_band = abs(mid_y(span) - mid_y(prev)) < 5
            gap = span["bbox"][0] - prev["bbox"][2]
            if same_band and -1 <= gap < 16:
                rows[-1].append(span)
                continue
        rows.append([span])
    return rows


def cluster_vertical(spans):
    """自下而上书写的标签，按从下到上的顺序拼回原文。"""
    groups = []
    ordered = sorted(spans, key=lambda s: (round(s["bbox"][0], 0), -s["bbox"][1]))
    for span in ordered:
        if groups:
            prev = groups[-1][-1]
            same_x = abs(span["bbox"][0] - prev["bbox"][0]) < 10
            gap = prev["bbox"][1] - span["bbox"][3]
            if same_x and -2 <= gap < 20:
                groups[-1].append(span)
                continue
        groups.append([span])
    return groups


def ink_ratio(image, rect, color):
    x0, y0, x1, y1 = rect
    if x1 <= x0 or y1 <= y0:
        return 0
    crop = image.crop((x0, y0, x1, y1))
    pixels = crop.getdata()
    hit = sum(1 for p in pixels if dist(p, color) < 120)
    return hit / max(1, len(list(crop.getdata())) if False else crop.size[0] * crop.size[1])


def erase(image, rect, color, pad=2):
    x0 = max(0, int(rect[0]) - pad)
    y0 = max(0, int(rect[1]) - pad)
    x1 = min(image.width, int(rect[2]) + pad)
    y1 = min(image.height, int(rect[3]) + pad)
    pixels = image.load()
    bins = defaultdict(int)
    for y in range(y0, y1):
        for x in range(x0, x1):
            p = pixels[x, y]
            if dist(p, color) > 90:
                bins[(p[0] // 8 * 8, p[1] // 8 * 8, p[2] // 8 * 8)] += 1
    bg = max(bins, key=bins.get) if bins else (255, 255, 255)
    for y in range(y0, y1):
        for x in range(x0, x1):
            # 连同抗锯齿边缘一起抹掉，避免英文残影。
            if dist(pixels[x, y], color) < 280 or dist(pixels[x, y], bg) > 28:
                pixels[x, y] = bg
    return bg


def fit_font(text, max_w, max_h, start):
    size = max(8, int(start))
    font = ImageFont.truetype(FONT_PATH, size, index=2)
    draw_box = ImageDraw.Draw(Image.new("RGB", (1, 1)))
    while size > 8:
        font = ImageFont.truetype(FONT_PATH, size, index=2)
        box = draw_box.textbbox((0, 0), text.replace("\n", ""), font=font)
        width = box[2] - box[0]
        height = box[3] - box[1]
        lines = text.split("\n")
        if len(lines) > 1:
            width = max(draw_box.textbbox((0, 0), line, font=font)[2] for line in lines)
            height = height * len(lines) + size * 0.25 * (len(lines) - 1)
        if width <= max_w and height <= max_h:
            return font
        size -= 1
    return font


def draw_centered(image, rect, text, color, font_size):
    draw = ImageDraw.Draw(image)
    font = fit_font(text, rect[2] - rect[0], rect[3] - rect[1], font_size)
    lines = text.split("\n")
    boxes = [draw.textbbox((0, 0), line, font=font) for line in lines]
    widths = [b[2] - b[0] for b in boxes]
    heights = [b[3] - b[1] for b in boxes]
    gap = font.size * 0.2
    total_h = sum(heights) + gap * (len(lines) - 1)
    y = rect[1] + (rect[3] - rect[1] - total_h) / 2
    for line, box, width, height in zip(lines, boxes, widths, heights):
        x = rect[0] + (rect[2] - rect[0] - width) / 2 - box[0]
        draw.text((x, y - box[1]), line, font=font, fill=color)
        y += height + gap


def draw_rotated(image, rect, text, color, font_size, upward=True):
    """坐标轴文字沿原方向书写：upward 为自下而上。"""
    max_len = rect[3] - rect[1]
    max_thick = rect[2] - rect[0]
    font = fit_font(text, max_len * 0.96, max_thick * 0.92, font_size)
    probe = ImageDraw.Draw(Image.new("RGB", (1, 1)))
    box = probe.textbbox((0, 0), text, font=font)
    tw, th = box[2] - box[0], box[3] - box[1]
    layer = Image.new("RGBA", (tw + 8, th + 8), (0, 0, 0, 0))
    ImageDraw.Draw(layer).text((4 - box[0], 4 - box[1]), text, font=font, fill=color + (255,))
    layer = layer.rotate(90 if upward else -90, expand=True, resample=Image.Resampling.BICUBIC)
    x = int(rect[0] + (rect[2] - rect[0] - layer.width) / 2)
    y = int(rect[1] + (rect[3] - rect[1] - layer.height) / 2)
    image.paste(layer, (x, y), layer)


def draw_bicolor(image, rect, left, right, left_color, right_color, font_size):
    text = left + "，" + right
    font = fit_font(text, rect[2] - rect[0], rect[3] - rect[1], font_size)
    draw = ImageDraw.Draw(image)
    left_box = draw.textbbox((0, 0), left + "，", font=font)
    right_box = draw.textbbox((0, 0), right, font=font)
    width = (left_box[2] - left_box[0]) + (right_box[2] - right_box[0])
    height = max(left_box[3] - left_box[1], right_box[3] - right_box[1])
    x = rect[0] + (rect[2] - rect[0] - width) / 2
    y = rect[1] + (rect[3] - rect[1] - height) / 2 - left_box[1]
    draw.text((x, y), left + "，", font=font, fill=left_color)
    draw.text((x + left_box[2] - left_box[0], y), right, font=font, fill=right_color)


def expanded(bbox, dx=0.8, dy=0.5):
    rect = pymupdf.Rect(bbox)
    rect.x0 -= dx
    rect.y0 -= dy
    rect.x1 += dx
    rect.y1 += dy
    return rect


def scale_rect(bbox, zoom):
    return tuple(v * zoom for v in bbox)


STACKS = [
    ("Time-variant", "Point Maps", "时变点图"),
    ("Time-synchronised", "Point Maps", "同步点图"),
    ("Decoding", "Heads", "解码头"),
    ("Alternating", "Attention", "交替注意力"),
    ("Static", "Anchoring", "静态锚点"),
    ("Static-Aware", "Overlap Abstraction", "静态感知\n重叠抽象"),
]


def overlap_ratio(a, b):
    left = max(a[0], b[0])
    right = min(a[2], b[2])
    if right <= left:
        return 0
    return (right - left) / max(1, min(a[2] - a[0], b[2] - b[0]))


def take_stacks(spans):
    """把同一色块里上下两行英文收成一条中文。"""
    used = set()
    groups = []
    for top_text, bottom_text, zh in STACKS:
        tops = [s for s in spans if s["text"] == top_text and id(s) not in used]
        bottoms = [s for s in spans if s["text"] == bottom_text and id(s) not in used]
        for top in tops:
            below = [
                b for b in bottoms
                if b["bbox"][1] >= top["bbox"][1] - 1
                and b["bbox"][1] - top["bbox"][3] < top["size"] * 1.4
                and overlap_ratio(top["bbox"], b["bbox"]) > 0.45
            ]
            if not below:
                continue
            bottom = min(below, key=lambda b: b["bbox"][1])
            used.add(id(top))
            used.add(id(bottom))
            groups.append(([top, bottom], zh))
    remain = [s for s in spans if id(s) not in used]
    return groups, remain


def translate_page(pdf_name, out_name):
    src = pymupdf.open(os.path.join(SRC, pdf_name))
    page = src[0]
    spans = collect_spans(page)
    stacked, spans = take_stacks(spans)
    drop = []
    jobs = []

    def queue(group, kind, payload, size, color):
        for span in group:
            drop.append(expanded(span["bbox"]))
        jobs.append((scale_rect(union_bbox(group), ZOOM), kind, payload, size * ZOOM, color))

    for group, zh in stacked:
        queue(group, "text", zh, group[0]["size"] * 0.92, group[0]["color"])
    horizontal = [s for s in spans if abs(s["dir"][1]) < 0.2]
    vertical = [s for s in spans if abs(s["dir"][1]) >= 0.2]

    for row in cluster_horizontal(horizontal):
        key = " ".join(join_text(row).split())
        if key in {"(a)", "(b)", "(c) LongDPM", "..."} or key.replace(" ", "").isdigit():
            continue
        if key.startswith("Dynamic-aware"):
            queue(row, "bicolor", None, row[0]["size"] * 0.92, row[0]["color"])
            continue
        zh = LINE_ZH.get(key)
        if zh is None:
            continue
        queue(row, "text", zh, row[0]["size"] * 0.95, row[0]["color"])

    for group in cluster_vertical(vertical):
        key = " ".join(join_text(group).split())
        if key == "...":
            for span in group:
                drop.append(expanded(span["bbox"], 1.2, 1.2))
            continue
        zh = LINE_ZH.get(key)
        if zh is None:
            continue
        kind = "stack" if zh == "动态融合" else "up"
        queue(group, kind, "动\n态\n融\n合" if kind == "stack" else zh, group[0]["size"] * 0.9, group[0]["color"])

    for rect in drop:
        page.add_redact_annot(rect)
    page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE, graphics=pymupdf.PDF_REDACT_LINE_ART_NONE)
    pix = page.get_pixmap(matrix=pymupdf.Matrix(ZOOM, ZOOM), alpha=False)
    image = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    for rect, kind, payload, size, color in jobs:
        if kind == "bicolor":
            draw_bicolor(image, rect, "动态感知", "长程一致", (0x2E, 0x54, 0xA1), (0xC6, 0x5F, 0x10), size)
        elif kind == "up":
            draw_rotated(image, rect, payload, color, size, upward=True)
        else:
            draw_centered(image, rect, payload, color, size)

    os.makedirs(OUT, exist_ok=True)
    path = os.path.join(OUT, out_name)
    image.save(path, quality=92, optimize=True)
    print(out_name, image.size)
    src.close()
    return path


def main():
    translate_page("teaser.pdf", "图1-1_长程动态重建问题.jpg")
    translate_page("pipeline.pdf", "图3-1_方法总体流程.jpg")
    translate_page("table.pdf", "图4-1_显存与运行时间.jpg")
    translate_page("comparison.pdf", "图4-2_跨片段重建对比.jpg")


if __name__ == "__main__":
    main()
