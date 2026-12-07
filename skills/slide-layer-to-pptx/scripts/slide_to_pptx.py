#!/usr/bin/env python3
"""不可编辑 PPT 图片 / PDF 转可编辑 .pptx 核心工具。

支持六类子命令：
  1. pdf-to-images    : 将多页 PDF 渲染为高清 PNG 图片
  2. ocr              : 用纯 CPU 本地 RapidOCR 快速提取文字与归一化坐标到 texts.json
  3. extract-elements : 从白底/浅底无字底图中自动抠出独立照片与彩色图标并回填底图
  4. from-layers      : 从 Seedream 元数据目录 / PSD 文件 / 透明 PNG 文件夹组装 .pptx（0 接口费）
  5. from-clean-bg    : 从干净无字底图 + texts.json（或 --auto-ocr）+ 可选 --extract-elements 组装 .pptx
  6. ark-run          : 调用火山方舟 Doubao-Seedream-5.5（仅从环境变量 ARK_API_KEY 读取密钥）
"""

from __future__ import annotations

__version__ = "0.2.0"

import argparse
import base64
import io
import json
import os
import re
import shutil
import subprocess
import sys
import time
from pathlib import Path
from typing import Any

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt


DEFAULT_ARK_MODEL = "doubao-seedream-5-5-261028"
DEFAULT_ARK_REGION = "cn-beijing"
DEFAULT_LAYER_PROMPT = (
    "将背景、插画主体、图标与文字彻底拆分为独立透明图层，"
    "不要把图标和文字合并在同一图层，并保留完整文字边缘避免裁切。"
)
DEFAULT_CLEAN_BG_PROMPT = (
    "精确清除图片中的所有中英文文字、数字标注以及右下角平台水印（如 NotebookLM），"
    "用周围原本的背景颜色和纹理自然无痕填补文字区域；"
    "完整保留所有插画、图标、卡片边框、分割线、颜色、构图与清晰度，不要新增无关元素。"
)
WATERMARK_KEYWORDS = ("notebooklm", "水印", "watermark")
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp"}

# 公开实测参考单价（元），仅用于 --dry-run 粗略提醒，以火山方舟控制台实时账单为准
EST_PRICE_PER_LAYER_LOW = 0.135
EST_PRICE_CLEAN_LOW = 0.14
EST_PRICE_CLEAN_HIGH = 0.28


def natural_sort_key(path: Path) -> list[Any]:
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", path.name)]


def parse_hex_color(hex_str: str | None) -> RGBColor:
    if not hex_str:
        return RGBColor(0x1F, 0x23, 0x29)
    s = hex_str.strip().lstrip("#")
    if len(s) == 3:
        s = "".join(c * 2 for c in s)
    if len(s) == 6:
        try:
            return RGBColor(int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))
        except ValueError:
            pass
    return RGBColor(0x1F, 0x23, 0x29)


def map_font_name(similar: str | None, default_font: str) -> str:
    if not similar:
        return default_font
    fallback_set = {
        "MiSans",
        "Noto Sans SC",
        "Source Han Sans",
        "Source Han Sans CN",
        "Alibaba PuHuiTi",
        "Calibri",
        "Rubik",
        "Inter",
        "Arial",
        "Helvetica",
    }
    return default_font if similar in fallback_set else similar


def set_run_fonts(run, font_name: str) -> None:
    """同时写入 latin / ea / cs 字体，防止中文在 WPS/PowerPoint/QuickLook 中回退为宋体。"""
    run.font.name = font_name
    r_pr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = r_pr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            r_pr.append(el)
        el.set("typeface", font_name)


def parse_alignment(align: str | None):
    m = (align or "left").strip().lower()
    if m == "center":
        return PP_ALIGN.CENTER
    if m == "right":
        return PP_ALIGN.RIGHT
    return PP_ALIGN.LEFT


def is_watermark_layer(name: str, bbox: list[float] | None, base_w: int, base_h: int) -> bool:
    """仅识别画面四角的小面积平台水印/角标，避免误删正文里的「去水印」等功能卡片。"""
    low = (name or "").lower()
    if not any(k in low for k in WATERMARK_KEYWORDS):
        return False
    # 若正文在讨论“去水印 / de-watermarking”，直接跳过
    if "去水印" in low or "de-watermark" in low:
        return False
    if bbox and len(bbox) == 4:
        x1, y1, x2, y2 = [float(v) for v in bbox]
        area_ratio = max(0.0, (x2 - x1) * (y2 - y1)) / max(1.0, float(base_w * base_h))
        in_bottom_corner = y1 >= base_h * 0.78 and (x1 >= base_w * 0.70 or x2 <= base_w * 0.30)
        in_top_corner = y2 <= base_h * 0.22 and (x1 >= base_w * 0.70 or x2 <= base_w * 0.30)
        return area_ratio <= 0.05 and (in_bottom_corner or in_top_corner)
    return any(tok in low for tok in ("_watermark", "-watermark", "角标", "品牌标识")) or low in ("watermark", "水印", "notebooklm")


def trim_transparent_and_check_clip(
    img: Image.Image,
    abs_bbox: list[float],
    base_w: int,
    base_h: int,
    alpha_threshold: int = 10,
) -> tuple[Image.Image, tuple[float, float, float, float], list[str]] | None:
    """裁掉 RGBA 四周透明空白并同步映射回底图坐标，同时检测是否紧贴边界（疑似裁切）。"""
    rgba = img.convert("RGBA")
    alpha = rgba.getchannel("A")
    mask = alpha.point(lambda a: 255 if a > alpha_threshold else 0)
    nz = mask.getbbox()
    if not nz:
        return None
    cx1, cy1, cx2, cy2 = nz

    bx1, by1, bx2, by2 = [float(v) for v in abs_bbox]
    bw = max(1.0, bx2 - bx1)
    bh = max(1.0, by2 - by1)

    # 检测内容是否直接顶到图层内部边缘，且该边缘并不在整张幻灯片画布边缘（常见于模型 bbox 偏窄切字）
    clipped_sides: list[str] = []
    if cx1 <= 1 and bx1 > 4:
        clipped_sides.append("左")
    if cx2 >= rgba.width - 1 and bx2 < base_w - 4:
        clipped_sides.append("右")
    if cy1 <= 1 and by1 > 4:
        clipped_sides.append("上")
    if cy2 >= rgba.height - 1 and by2 < base_h - 4:
        clipped_sides.append("下")

    cropped = rgba.crop((cx1, cy1, cx2, cy2))
    nx1 = bx1 + (cx1 / rgba.width) * bw
    ny1 = by1 + (cy1 / rgba.height) * bh
    nx2 = bx1 + (cx2 / rgba.width) * bw
    ny2 = by1 + (cy2 / rgba.height) * bh
    return cropped, (nx1, ny1, nx2, ny2), clipped_sides


def add_rgba_picture(
    slide,
    im: Image.Image,
    abs_bbox: list[float],
    base_w: int,
    base_h: int,
    slide_w_in: float,
    slide_h_in: float,
    shape_name: str,
    warnings: list[str] | None = None,
) -> bool:
    res = trim_transparent_and_check_clip(im, abs_bbox, base_w, base_h)
    if res is None:
        return False
    cropped, (x1, y1, x2, y2), clipped_sides = res
    if clipped_sides and warnings is not None:
        sides = "、".join(clipped_sides)
        warnings.append(f"图层「{shape_name}」像素紧贴{sides}边界，可能存在轻微裁切，建议人工复核。")

    buf = io.BytesIO()
    cropped.save(buf, format="PNG")
    buf.seek(0)
    pic = slide.shapes.add_picture(
        buf,
        Inches(x1 / base_w * slide_w_in),
        Inches(y1 / base_h * slide_h_in),
        width=Inches(max(1.0, x2 - x1) / base_w * slide_w_in),
        height=Inches(max(1.0, y2 - y1) / base_h * slide_h_in),
    )
    pic.name = shape_name[:60]
    return True


def add_textbox_runs(
    slide,
    bbox_px: list[float],
    runs: list[dict[str, Any]],
    base_w: int,
    base_h: int,
    slide_w_in: float,
    slide_h_in: float,
    default_font: str,
    shape_name: str,
    align: str = "left",
    rotation: float = 0.0,
) -> None:
    x1, y1, x2, y2 = [float(v) for v in bbox_px]
    bw = max(4.0, x2 - x1)
    bh = max(4.0, y2 - y1)
    slide_h_pt = slide_h_in * 72.0

    # 预留少量宽高余量，减少跨系统字体度量差异引起的意外折行
    pad_x = max(8.0, bw * 0.08)
    pad_y = max(4.0, bh * 0.14)
    if align == "center":
        left_px = max(0.0, x1 - pad_x * 0.5)
    elif align == "right":
        left_px = max(0.0, x1 - pad_x)
    else:
        left_px = max(0.0, x1 - 2.0)

    tb = slide.shapes.add_textbox(
        Inches(left_px / base_w * slide_w_in),
        Inches(max(0.0, y1 - pad_y * 0.5) / base_h * slide_h_in),
        Inches((bw + pad_x) / base_w * slide_w_in),
        Inches((bh + pad_y) / base_h * slide_h_in),
    )
    tb.name = shape_name[:60]
    if rotation:
        tb.rotation = float(rotation)

    tf = tb.text_frame
    tf.word_wrap = False
    tf.margin_left = Pt(0)
    tf.margin_right = Pt(0)
    tf.margin_top = Pt(0)
    tf.margin_bottom = Pt(0)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE

    p = tf.paragraphs[0]
    p.alignment = parse_alignment(align)
    p.space_before = Pt(0)
    p.space_after = Pt(0)

    for rd in runs:
        r = p.add_run()
        r.text = str(rd.get("text", ""))
        fname = map_font_name(rd.get("font"), default_font)
        set_run_fonts(r, fname)
        fs_px = rd.get("font_size_px")
        if fs_px is not None:
            pt_val = float(fs_px) * slide_h_pt / base_h * 0.90
        else:
            # 按相对画布行高分段估算：大标题略增系数防止偏小，密集小字保持紧凑
            rel_h = bh / max(1.0, float(base_h))
            if rel_h >= 0.045:
                coef = 0.84
            elif rel_h >= 0.028:
                coef = 0.77
            else:
                coef = 0.70
            pt_val = bh * slide_h_pt / base_h * coef
        r.font.size = Pt(round(max(6.0, pt_val), 1))
        r.font.bold = bool(rd.get("bold", False))
        r.font.italic = bool(rd.get("italic", False))
        r.font.underline = bool(rd.get("underline", False))
        r.font.color.rgb = parse_hex_color(rd.get("color"))


def add_texts_json_to_slide(
    slide,
    texts_data: dict[str, Any],
    base_w: int,
    base_h: int,
    slide_w_in: float,
    slide_h_in: float,
    cli_default_font: str,
) -> int:
    coord_mode = (texts_data.get("coord_mode") or "normalized_1000").strip().lower()
    default_font = texts_data.get("default_font") or cli_default_font
    count = 0
    for idx, line in enumerate(texts_data.get("lines") or []):
        bbox = line.get("bbox")
        if not bbox or len(bbox) != 4:
            continue
        x1, y1, x2, y2 = [float(v) for v in bbox]
        if coord_mode == "normalized_1000":
            bbox_px = [x1 / 1000.0 * base_w, y1 / 1000.0 * base_h, x2 / 1000.0 * base_w, y2 / 1000.0 * base_h]
        elif coord_mode == "normalized_1":
            bbox_px = [x1 * base_w, y1 * base_h, x2 * base_w, y2 * base_h]
        else:
            bbox_px = [x1, y1, x2, y2]

        runs_raw = line.get("runs")
        if runs_raw:
            runs = runs_raw
        else:
            txt = line.get("text", "")
            if not str(txt).strip():
                continue
            runs = [
                {
                    "text": txt,
                    "color": line.get("color"),
                    "bold": line.get("bold", False),
                    "italic": line.get("italic", False),
                    "underline": line.get("underline", False),
                    "font_size_px": line.get("font_size_px"),
                    "font": line.get("font"),
                }
            ]

        add_textbox_runs(
            slide=slide,
            bbox_px=bbox_px,
            runs=runs,
            base_w=base_w,
            base_h=base_h,
            slide_w_in=slide_w_in,
            slide_h_in=slide_h_in,
            default_font=default_font,
            shape_name=f"文本_{idx + 1}",
            align=line.get("align", "left"),
            rotation=float(line.get("rotation", 0.0) or 0.0),
        )
        count += 1
    return count


def _pil_rgb_pixels(im: Image.Image) -> list[tuple[int, int, int]]:
    if hasattr(im, "get_flattened_data"):
        return list(im.get_flattened_data())
    return list(im.getdata())


def sample_text_style(
    img: Image.Image,
    bbox_px: list[float],
    base_h: int,
    clean_bg_img: Image.Image | None = None,
) -> tuple[str, bool]:
    """采样文字框内前景色并基于笔画密度/相对行高启发式估算是否加粗。"""
    rgb = img.convert("RGB")
    x1 = max(0, int(bbox_px[0]))
    y1 = max(0, int(bbox_px[1]))
    x2 = min(rgb.width, int(bbox_px[2]))
    y2 = min(rgb.height, int(bbox_px[3]))
    if x2 <= x1 or y2 <= y1:
        return "#1F2329", False

    # 优先直接从无字底图同位置读取真实背景色（100% 不受超粗大标题笔画或窄深色胶囊边界影响）
    if clean_bg_img is not None:
        cw_bg, ch_bg = clean_bg_img.size
        bx1 = max(0, int(x1 / max(1, rgb.width) * cw_bg))
        by1 = max(0, int(y1 / max(1, rgb.height) * ch_bg))
        bx2 = min(cw_bg, max(bx1 + 1, int(x2 / max(1, rgb.width) * cw_bg)))
        by2 = min(ch_bg, max(by1 + 1, int(y2 / max(1, rgb.height) * ch_bg)))
        bpatch = clean_bg_img.crop((bx1, by1, bx2, by2))
        bpatch.thumbnail((60, 24))
        bpx = _pil_rgb_pixels(bpatch)
        bg = tuple(sorted(c[i] for c in bpx)[len(bpx) // 2] for i in range(3)) if bpx else (255.0, 255.0, 255.0)
    else:
        # 无底图时优先取文字框左右外侧条带（同一横行胶囊内，既不撞笔画也不越出胶囊上下边）
        side_px: list[tuple[int, int, int]] = []
        pad_lr = max(4, min(14, int((y2 - y1) * 0.25)))
        for sx1, sx2 in ((max(0, x1 - pad_lr), max(0, x1 - 1)), (min(rgb.width, x2 + 1), min(rgb.width, x2 + pad_lr))):
            if sx2 > sx1:
                st = rgb.crop((sx1, y1, sx2, y2))
                st.thumbnail((12, 32))
                side_px.extend(_pil_rgb_pixels(st))
        if len(side_px) >= 8:
            bg = tuple(sorted(c[i] for c in side_px)[len(side_px) // 2] for i in range(3))
        else:
            bg = (255.0, 255.0, 255.0)

    crop = rgb.crop((x1, y1, x2, y2))
    crop.thumbnail((120, 48))
    px = _pil_rgb_pixels(crop)
    if not px:
        return "#1F2329", False

    dists = [((c[0] - bg[0]) ** 2 + (c[1] - bg[1]) ** 2 + (c[2] - bg[2]) ** 2) ** 0.5 for c in px]
    paired = sorted(zip(dists, px), key=lambda t: t[0], reverse=True)
    top_k = [c for _, c in paired[: max(1, len(paired) // 14)]]
    fg = tuple(int(sum(c[i] for c in top_k) / len(top_k)) for i in range(3))
    hex_color = f"#{fg[0]:02X}{fg[1]:02X}{fg[2]:02X}"

    max_d = paired[0][0]
    stroke_ratio = sum(1 for d in dists if d >= max(28.0, max_d * 0.45)) / max(1, len(dists))
    rel_h = (y2 - y1) / max(1.0, float(base_h))
    bg_luma = 0.299 * bg[0] + 0.587 * bg[1] + 0.114 * bg[2]
    fg_luma = 0.299 * fg[0] + 0.587 * fg[1] + 0.114 * fg[2]
    is_bold = bool(rel_h >= 0.042 or stroke_ratio >= 0.30 or (bg_luma < 120 and fg_luma > 200))
    return hex_color, is_bold


def run_local_rapidocr(
    image_path: Path,
    default_font: str,
    drop_watermark: bool = True,
    min_score: float = 0.50,
    clean_bg_path: Path | None = None,
) -> dict[str, Any]:
    """使用纯 CPU 离线 RapidOCR 提取全页文字与 normalized_1000 归一化坐标（跨分辨率自适应）。"""
    im = Image.open(image_path).convert("RGB")
    clean_bg_im = Image.open(clean_bg_path).convert("RGB") if (clean_bg_path and clean_bg_path.exists() and clean_bg_path.resolve() != image_path.resolve()) else None
    w, h = im.size
    raw_entries: list[tuple[Any, str, float]] = []

    used_legacy = False
    try:
        from rapidocr_onnxruntime import RapidOCR  # type: ignore

        engine = RapidOCR()
        result, _ = engine(str(image_path))
        for entry in result or []:
            box, txt, score = entry
            raw_entries.append((box, str(txt), float(score)))
        used_legacy = True
    except ImportError:
        pass

    if not used_legacy:
        try:
            from rapidocr import RapidOCR as RapidOCRv3  # type: ignore

            engine = RapidOCRv3()
            out = engine(str(image_path))
            boxes = getattr(out, "boxes", None) or []
            txts = getattr(out, "txts", None) or []
            scores = getattr(out, "scores", None) or []
            for box, txt, score in zip(boxes, txts, scores):
                raw_entries.append((box, str(txt), float(score)))
        except ImportError as exc:
            raise RuntimeError(
                "未安装离线文字识别依赖。请运行 `pip install rapidocr-onnxruntime`（纯 CPU，无需显卡），"
                "或改用 `--texts texts.json` 传入文字标注文件。"
            ) from exc

    lines: list[dict[str, Any]] = []
    for box, txt, score in raw_entries:
        txt_clean = txt.strip()
        if not txt_clean or score < min_score:
            continue
        xs = [float(pt[0]) for pt in box]
        ys = [float(pt[1]) for pt in box]
        bbox_px = [min(xs), min(ys), max(xs), max(ys)]
        if drop_watermark and is_watermark_layer(txt_clean, bbox_px, w, h):
            continue
        color, is_bold = sample_text_style(im, bbox_px, h, clean_bg_img=clean_bg_im)
        norm_bbox = [
            round(bbox_px[0] / w * 1000.0, 2),
            round(bbox_px[1] / h * 1000.0, 2),
            round(bbox_px[2] / w * 1000.0, 2),
            round(bbox_px[3] / h * 1000.0, 2),
        ]
        lines.append(
            {
                "text": txt_clean,
                "bbox": norm_bbox,
                "color": color,
                "bold": is_bold,
                "align": "left",
                "score": round(score, 3),
            }
        )

    # 按自上而下、从左到右的阅读顺序排序
    lines.sort(key=lambda item: (round(item["bbox"][1] / 12.0), item["bbox"][0]))
    return {
        "coord_mode": "normalized_1000",
        "source_size": [w, h],
        "default_font": default_font,
        "lines": lines,
    }


def _texts_to_pixel_boxes(texts_data: dict[str, Any] | None, w: int, h: int) -> list[dict[str, Any]]:
    if not texts_data:
        return []
    mode = (texts_data.get("coord_mode") or "normalized_1000").strip().lower()
    out: list[dict[str, Any]] = []
    for line in texts_data.get("lines") or []:
        bb = line.get("bbox")
        if not bb or len(bb) != 4:
            continue
        x1, y1, x2, y2 = [float(v) for v in bb]
        if mode == "normalized_1000":
            bpx = [x1 / 1000.0 * w, y1 / 1000.0 * h, x2 / 1000.0 * w, y2 / 1000.0 * h]
        elif mode == "normalized_1":
            bpx = [x1 * w, y1 * h, x2 * w, y2 * h]
        else:
            bpx = [x1, y1, x2, y2]
        c = parse_hex_color(line.get("color"))
        luma = 0.299 * c[0] + 0.587 * c[1] + 0.114 * c[2]
        out.append({"bbox": bpx, "text": str(line.get("text", "")).strip(), "is_light": luma > 180})
    return out


def _inpaint_rect_from_border(rgb_arr, x1: int, y1: int, x2: int, y2: int, bg_rgb, bg_tol: float) -> None:
    """用目标框四周干净背景环带的中位数做平滑双线性插值回填，兼容纯白底与浅灰渐变底。"""
    import numpy as np  # type: ignore

    h, w, _ = rgb_arr.shape
    rx1, ry1 = max(0, x1), max(0, y1)
    rx2, ry2 = min(w, x2), min(h, y2)
    if rx2 <= rx1 or ry2 <= ry1:
        return

    def clean_median(patch):
        if patch.size == 0:
            return bg_rgb
        flat = patch.reshape(-1, 3).astype(np.float32)
        diff = np.max(np.abs(flat - bg_rgb[None, :]), axis=1)
        good = flat[diff <= max(bg_tol * 1.4, 28.0)]
        if len(good) >= 6:
            return np.median(good, axis=0)
        return bg_rgb

    ring = 5
    top_c = clean_median(rgb_arr[max(0, ry1 - ring):ry1, rx1:rx2])
    bot_c = clean_median(rgb_arr[ry2:min(h, ry2 + ring), rx1:rx2])
    left_c = clean_median(rgb_arr[ry1:ry2, max(0, rx1 - ring):rx1])
    right_c = clean_median(rgb_arr[ry1:ry2, rx2:min(w, rx2 + ring)])

    rh, rw = ry2 - ry1, rx2 - rx1
    ty = np.linspace(0.0, 1.0, rh, dtype=np.float32)[:, None, None]
    tx = np.linspace(0.0, 1.0, rw, dtype=np.float32)[None, :, None]
    fill_v = top_c[None, None, :] * (1.0 - ty) + bot_c[None, None, :] * ty
    fill_h = left_c[None, None, :] * (1.0 - tx) + right_c[None, None, :] * tx
    fill = np.clip(0.5 * (fill_v + fill_h), 0, 255).astype(np.uint8)
    rgb_arr[ry1:ry2, rx1:rx2] = fill


def extract_visual_elements(
    bg_path: Path,
    out_dir: Path,
    texts_data: dict[str, Any] | None = None,
    bg_tol: int = 24,
    min_size: int = 0,
    merge_gap: int = 0,
    keep_solid_bars: bool = True,
    make_contact_sheet: bool = False,
) -> dict[str, Any]:
    """从浅底/白底无字底图中自动抠出独立照片与彩色图标（纯 CPU，零显卡），并平滑回填底图。"""
    try:
        import cv2  # type: ignore
        import numpy as np  # type: ignore
    except ImportError as exc:
        raise RuntimeError(
            "自动抠图元需要 numpy 与 opencv-python-headless（安装 `pip install rapidocr-onnxruntime` 会一并带入）。"
        ) from exc

    t0 = time.time()
    out_dir.mkdir(parents=True, exist_ok=True)
    elem_dir = out_dir / "elements"
    elem_dir.mkdir(exist_ok=True)

    pil_bg = Image.open(bg_path).convert("RGB")
    rgb = np.array(pil_bg)
    h, w, _ = rgb.shape

    # 1. 估计全局浅底主背景色（取四边高亮像素中位数）
    border = np.concatenate([rgb[0, :], rgb[-1, :], rgb[:, 0], rgb[:, -1]], axis=0).astype(np.float32)
    luma_b = 0.299 * border[:, 0] + 0.587 * border[:, 1] + 0.114 * border[:, 2]
    bright = border[luma_b >= np.percentile(luma_b, 40)]
    bg_rgb = np.median(bright if len(bright) > 0 else border, axis=0).astype(np.float32)
    if float(np.mean(bg_rgb)) < 165.0:
        # 深色复杂背景不强行做白底抠图，避免误伤
        out_base = out_dir / "base_without_elements.png"
        pil_bg.save(out_base)
        return {
            "base_image": str(out_base),
            "base_size": [w, h],
            "elements": [],
            "elapsed_sec": round(time.time() - t0, 3),
            "warning": "检测到非浅色背景底图，已跳过自动连通域抠图（建议改用分层模型拆层）。",
        }

    # 2. 前景掩码（与全局背景色最大通道差 > bg_tol）
    dist = np.max(np.abs(rgb.astype(np.float32) - bg_rgb[None, None, :]), axis=2)
    fg = (dist > float(bg_tol)).astype(np.uint8) * 255

    # 3. 剥离大空心卡片外框、极细分割线与连接线（完整归还底图，不伤小图标）
    n_cc, labels, stats, _ = cv2.connectedComponentsWithStats(fg, connectivity=8)
    clean_fg = fg.copy()
    for cid in range(1, n_cc):
        cx, cy, cw, ch, area = [int(v) for v in stats[cid]]
        box_area = max(1, cw * ch)
        fill = area / box_area
        aspect = max(cw, ch) / max(1, min(cw, ch))
        # 超大空心容器（卡片框、底部长条框）
        if (cw > w * 0.12 and ch > h * 0.10 and fill < 0.16) or (cw > w * 0.60 and fill < 0.25):
            clean_fg[labels == cid] = 0
            continue
        # 极细直线/分隔线
        if min(cw, ch) <= max(4, int(min(w, h) * 0.0045)) and aspect >= 8.0:
            clean_fg[labels == cid] = 0
            continue
        # 极浅灰细边框残留（边缘几乎无饱和度且很细）
        if cw > w * 0.08 and ch > h * 0.06 and fill < 0.08:
            clean_fg[labels == cid] = 0

    # 4. 先在 3x3 开运算后的 thick_fg 上断开 1~2px 细灰连接线/边框，精准识别并剔除深色标题胶囊与纯色标签底块
    tboxes = _texts_to_pixel_boxes(texts_data, w, h)
    thick_fg = cv2.morphologyEx(clean_fg, cv2.MORPH_OPEN, np.ones((3, 3), np.uint8))
    nt, tlabels, tstats, _ = cv2.connectedComponentsWithStats(thick_fg, connectivity=8)
    protected_bar_mask = np.zeros_like(clean_fg)
    for cid in range(1, nt):
        cx, cy, cw, ch, area = [int(v) for v in tstats[cid]]
        if area < 160:
            continue
        fill = area / max(1, cw * ch)
        aspect = max(cw, ch) / max(1, min(cw, ch))
        cm = tlabels == cid
        cpx = rgb[cm].astype(np.float32)
        cstd = float(np.mean(np.std(cpx, axis=0)))

        holds_light_text = False
        for tb in tboxes:
            tx1, ty1, tx2, ty2 = tb["bbox"]
            tcx, tcy = 0.5 * (tx1 + tx2), 0.5 * (ty1 + ty2)
            if cx - 10 <= tcx <= cx + cw + 10 and cy - 10 <= tcy <= cy + ch + 10 and tb["is_light"]:
                holds_light_text = True
                break

        is_solid_bar = keep_solid_bars and float(np.mean(cpx)) < 205.0 and cstd < 18.0 and fill > 0.72 and (
            aspect >= 2.2 or (cw > w * 0.032 and ch > h * 0.050 and aspect <= 2.2)
        )
        if (holds_light_text and cstd < 48.0) or is_solid_bar:
            protected_bar_mask[cm] = 255

    if np.any(protected_bar_mask):
        # 剔除深色胶囊本身（略扩 3px 清抗锯齿边缘）
        bar_dil = cv2.dilate(protected_bar_mask, np.ones((7, 7), np.uint8), iterations=1)
        clean_fg[bar_dil > 0] = 0

    # 4.2 再次剔除断开后暴露出来的极细浅灰边框、连接线、序号空心圆圈与极淡纯色底框
    n_cc2, labels2, stats2, _ = cv2.connectedComponentsWithStats(clean_fg, connectivity=8)
    bar_near = cv2.dilate(protected_bar_mask, np.ones((15, 15), np.uint8), iterations=1) if np.any(protected_bar_mask) else None
    for cid in range(1, n_cc2):
        cx, cy, cw, ch, area = [int(v) for v in stats2[cid]]
        if area < 40:
            clean_fg[labels2 == cid] = 0
            continue
        fill = area / max(1, cw * ch)
        aspect = max(cw, ch) / max(1, min(cw, ch))
        comp_mask = labels2 == cid
        comp_px = rgb[comp_mask].astype(np.float32)
        color_std = float(np.mean(np.std(comp_px, axis=0)))

        # 断开胶囊后残留的极细直线/箭头连线
        if min(cw, ch) <= max(4, int(min(w, h) * 0.005)) and aspect >= 5.0:
            clean_fg[comp_mask] = 0
            continue
        # 紧贴深色胶囊的空心圆角矩形框（如“融资含义”右侧浅色框）或序号空心圆圈
        if bar_near is not None and np.any((bar_near > 0) & comp_mask):
            if fill < 0.30 and (cw > w * 0.05 or (0.65 <= aspect <= 1.45 and max(cw, ch) < min(w, h) * 0.11)):
                clean_fg[comp_mask] = 0
                continue
            if color_std < 22.0 and fill < 0.45 and min(cw, ch) <= max(8, int(min(w, h) * 0.012)):
                clean_fg[comp_mask] = 0
                continue
        # 含单字数字 1~5 的空心圆圈
        holds_single_digit = False
        for tb in tboxes:
            tx1, ty1, tx2, ty2 = tb["bbox"]
            tcx, tcy = 0.5 * (tx1 + tx2), 0.5 * (ty1 + ty2)
            if cx - 8 <= tcx <= cx + cw + 8 and cy - 8 <= tcy <= cy + ch + 8:
                if len(tb["text"]) <= 2 and tb["text"].isdigit():
                    holds_single_digit = True
                    break
        if holds_single_digit and color_std < 38.0 and max(cw, ch) < min(w, h) * 0.12:
            clean_fg[comp_mask] = 0
            continue
        # 极淡填充纯色底框（接近背景色、方差极小）
        mean_diff = float(np.max(np.abs(np.mean(comp_px, axis=0) - bg_rgb)))
        if color_std < 12.0 and mean_diff < bg_tol * 1.55 and fill > 0.50 and cw > w * 0.05:
            clean_fg[comp_mask] = 0
            continue
        # 断开后仍呈极空心低方差单色细边矩形的容器框（避免误伤含白底屏/白车的实景照片）
        if color_std < 18.0 and cw > w * 0.08 and ch > h * 0.05 and fill < 0.12:
            clean_fg[comp_mask] = 0

    # 5. 轻微膨胀聚类：把单个图标的分离小部件（船上烟囱、火箭尾焰、工厂烟雾）聚成一个图元
    gap = merge_gap if merge_gap > 0 else max(3, int(round(w * 0.0038)))
    kernel = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (gap * 2 + 1, gap * 2 + 1))
    merged = cv2.dilate(clean_fg, kernel, iterations=1)

    n_grp, glabels, gstats, _ = cv2.connectedComponentsWithStats(merged, connectivity=8)
    min_px = min_size if min_size > 0 else max(26, int(round(min(w, h) * 0.032)))

    rebuilt_bg = rgb.copy()
    elements: list[dict[str, Any]] = []
    candidates: list[tuple[int, int, int, int, int]] = []

    for gid in range(1, n_grp):
        gx, gy, gw, gh, _ = [int(v) for v in gstats[gid]]
        # 回缩到原始 clean_fg 的紧致外接框
        sub_fg = (clean_fg[gy:gy + gh, gx:gx + gw] > 0) & (glabels[gy:gy + gh, gx:gx + gw] == gid)
        ys, xs = np.where(sub_fg)
        if len(xs) == 0:
            continue
        x1 = gx + int(xs.min())
        y1 = gy + int(ys.min())
        x2 = gx + int(xs.max()) + 1
        y2 = gy + int(ys.max()) + 1
        ew, eh = x2 - x1, y2 - y1
        if max(ew, eh) < min_px or (ew * eh) < (min_px * min_px * 0.55):
            continue
        # 过滤掉极细小杂点或仍残留的超长横线
        if min(ew, eh) <= 6:
            continue
        # 跳过纯白内部仅剩单色细空环的序号圈（若未传入 texts 时的额外保护）
        if 0.85 <= ew / max(1, eh) <= 1.18 and ew < w * 0.045:
            patch_l = rgb[y1:y2, min(w - 1, x2 + 4)]
            if patch_l.size > 0 and float(np.mean(patch_l)) < 135.0:
                continue
        candidates.append((y1, x1, x2, y2, gid))

    # 按自上而下、从左到右排序
    candidates.sort(key=lambda t: (t[0] // max(1, h // 12), t[1]))

    for idx, (y1, x1, x2, y2, _gid) in enumerate(candidates, start=1):
        pad = 2
        px1, py1 = max(0, x1 - pad), max(0, y1 - pad)
        px2, py2 = min(w, x2 + pad), min(h, y2 + pad)
        patch = rgb[py1:py2, px1:px2].copy()
        ph, pw, _ = patch.shape

        # 估计裁片外围局部背景色
        pb = np.concatenate([patch[0, :], patch[-1, :], patch[:, 0], patch[:, -1]], axis=0).astype(np.float32)
        pdist = np.max(np.abs(pb - bg_rgb[None, :]), axis=1)
        local_bg = np.median(pb[pdist <= max(bg_tol * 1.5, 32.0)], axis=0) if np.any(pdist <= max(bg_tol * 1.5, 32.0)) else bg_rgb

        # 判断图元类型：照片/复杂插画 vs 扁平图标
        p_diff = np.max(np.abs(patch.astype(np.float32) - local_bg[None, None, :]), axis=2)
        fg_vals = patch[p_diff > bg_tol].astype(np.float32)
        color_std = float(np.mean(np.std(fg_vals, axis=0))) if len(fg_vals) > 0 else 0.0
        area_ratio = (pw * ph) / float(w * h)
        is_photo = bool((area_ratio >= 0.0085 and color_std >= 28.0) or area_ratio >= 0.025)

        # 仅从外围 4 边做 floodFill，严格保护照片/图标内部白色（白车、白云、手机屏、火箭壳）
        bg_like = (p_diff <= max(18.0, bg_tol * 0.92)).astype(np.uint8)
        padded = np.pad(bg_like, 1, mode="constant", constant_values=1)
        ff_mask = np.zeros((ph + 4, pw + 4), dtype=np.uint8)
        cv2.floodFill(padded, ff_mask, (0, 0), 2)
        ext_bg = (padded[1:-1, 1:-1] == 2)

        # 扁平小图标把内部封闭的纯白背景孔洞也变透明（如地球/盾牌/扳手/圆圈内部）
        if not is_photo and color_std < 36.0 and area_ratio < 0.008:
            # 仅透明化非常接近背景色的封闭纯白孔洞（避免误透浅蓝/浅灰填色）
            inner_white = p_diff <= 14.0
            bg_mask = ext_bg | inner_white
        else:
            bg_mask = ext_bg

        # 抗锯齿柔边：紧邻背景的 1px 过渡像素按色差映射 alpha
        alpha = np.where(bg_mask, 0, 255).astype(np.uint8)
        edge_dil = cv2.dilate(bg_mask.astype(np.uint8), np.ones((3, 3), np.uint8), iterations=1).astype(bool)
        transition = edge_dil & (~bg_mask) & (p_diff < bg_tol * 2.2)
        if np.any(transition):
            soft = np.clip((p_diff[transition] - 10.0) / max(10.0, bg_tol * 1.8) * 255.0, 0, 255).astype(np.uint8)
            alpha[transition] = soft

        rgba_patch = np.dstack([patch, alpha])
        kind = "photo" if is_photo else "icon"
        fname = f"elem_{idx:02d}_{kind}.png"
        Image.fromarray(rgba_patch, mode="RGBA").save(elem_dir / fname, format="PNG")

        # 回填底图（仅抹掉实际抠出图元的外框范围）
        _inpaint_rect_from_border(rebuilt_bg, px1, py1, px2, py2, local_bg, float(bg_tol))

        elements.append(
            {
                "index": idx,
                "kind": kind,
                "file": f"elements/{fname}",
                "bbox": [px1, py1, px2, py2],
                "bbox_norm_1000": [
                    round(px1 / w * 1000.0, 2),
                    round(py1 / h * 1000.0, 2),
                    round(px2 / w * 1000.0, 2),
                    round(py2 / h * 1000.0, 2),
                ],
                "size": [pw, ph],
            }
        )

    out_base = out_dir / "base_without_elements.png"
    Image.fromarray(rebuilt_bg, mode="RGB").save(out_base, format="PNG")

    result = {
        "source_bg": str(bg_path),
        "base_image": str(out_base),
        "base_size": [w, h],
        "elements_count": len(elements),
        "photos_count": sum(1 for e in elements if e["kind"] == "photo"),
        "icons_count": sum(1 for e in elements if e["kind"] == "icon"),
        "elapsed_sec": round(time.time() - t0, 3),
        "elements": elements,
    }
    manifest_path = out_dir / "elements_manifest.json"
    manifest_path.write_text(json.dumps(result, indent=2, ensure_ascii=False), encoding="utf-8")

    if make_contact_sheet and elements:
        from PIL import ImageDraw, ImageFont

        cols = 5
        rows = (len(elements) + cols - 1) // cols
        cw, ch, gap_px = 260, 190, 12
        sheet = Image.new("RGB", (cols * (cw + gap_px) + gap_px, rows * (ch + gap_px) + gap_px), (28, 32, 40))
        draw = ImageDraw.Draw(sheet)
        font = ImageFont.load_default()
        for i, el in enumerate(elements):
            r, c = divmod(i, cols)
            sx, sy = gap_px + c * (cw + gap_px), gap_px + r * (ch + gap_px)
            bh_box = ch - 26
            chk = Image.new("RGB", (cw, bh_box), (226, 230, 235))
            cd = ImageDraw.Draw(chk)
            for yy in range(0, bh_box, 14):
                for xx in range(0, cw, 14):
                    if (xx // 14 + yy // 14) % 2 == 1:
                        cd.rectangle([xx, yy, xx + 13, yy + 13], fill=(198, 203, 210))
            im_el = Image.open(out_dir / el["file"]).convert("RGBA")
            sc = min((cw - 12) / max(1, im_el.width), (bh_box - 12) / max(1, im_el.height))
            nw, nh = max(1, int(im_el.width * sc)), max(1, int(im_el.height * sc))
            res_el = im_el.resize((nw, nh), Image.Resampling.LANCZOS)
            chk.paste(res_el, ((cw - nw) // 2, (bh_box - nh) // 2), res_el)
            sheet.paste(chk, (sx, sy))
            draw.rectangle([sx, sy + bh_box, sx + cw, sy + ch], fill=(18, 21, 27))
            draw.text((sx + 6, sy + bh_box + 7), f"#{el['index']} [{el['kind']}] {el['size'][0]}x{el['size'][1]}", fill=(238, 242, 246), font=font)
        cs_path = out_dir / "elements_contact_sheet.png"
        sheet.save(cs_path)
        result["contact_sheet"] = str(cs_path)

    return result


def cmd_ocr(args: argparse.Namespace) -> int:
    t0 = time.time()
    data = run_local_rapidocr(args.image, args.font, drop_watermark=args.drop_watermark, min_score=args.min_score)
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"RapidOCR 完成（耗时 {time.time() - t0:.2f}s）：识别 {len(data['lines'])} 行文字 -> {args.out}")
    return 0


def cmd_extract_elements(args: argparse.Namespace) -> int:
    tdata = json.loads(args.texts.read_text(encoding="utf-8")) if args.texts else None
    res = extract_visual_elements(
        bg_path=args.bg,
        out_dir=args.out,
        texts_data=tdata,
        bg_tol=args.bg_tol,
        min_size=args.min_size,
        merge_gap=args.merge_gap,
        keep_solid_bars=not args.include_solid_bars,
        make_contact_sheet=args.contact_sheet,
    )
    if res.get("warning"):
        print(f"提示：{res['warning']}")
    print(
        f"图元抠图完成（耗时 {res['elapsed_sec']}s）：共 {res.get('elements_count', 0)} 个"
        f"（照片/插画 {res.get('photos_count', 0)} 个，图标 {res.get('icons_count', 0)} 个）-> {args.out}"
    )
    if res.get("contact_sheet"):
        print(f"总览拼图：{res['contact_sheet']}")
    return 0


def init_presentation(base_w: int, base_h: int, slide_w_in: float = 13.333) -> tuple[Presentation, float, float]:
    prs = Presentation()
    slide_h_in = round(slide_w_in * base_h / base_w, 4)
    prs.slide_width = Inches(slide_w_in)
    prs.slide_height = Inches(slide_h_in)
    return prs, slide_w_in, slide_h_in


def add_seedream_dir_to_prs(
    prs: Presentation,
    slide_w_in: float,
    slide_h_in: float,
    layer_dir: Path,
    default_font: str,
    drop_watermark: bool,
    with_bitmap_backup: bool,
    extra_texts: dict[str, Any] | None,
) -> dict[str, Any]:
    meta_path = layer_dir / "response_meta.json"
    layers_dir = layer_dir / "layers"
    meta = json.loads(meta_path.read_text(encoding="utf-8"))
    items = sorted(meta.get("data", []), key=lambda x: x.get("z_index", 0))
    if not items:
        raise ValueError(f"{meta_path} 中未找到图层 data")

    base_z = items[0].get("z_index", 0)
    base_path = layers_dir / f"layer_{base_z:02d}.png"
    base_im = Image.open(base_path)
    base_w, base_h = base_im.size
    blank = prs.slide_layouts[6]

    warnings: list[str] = []
    text_boxes = 0
    img_layers = 0
    dropped_wm = 0

    s1 = prs.slides.add_slide(blank)
    bg = s1.shapes.add_picture(str(base_path), Inches(0), Inches(0), width=Inches(slide_w_in), height=Inches(slide_h_in))
    bg.name = "背景底图_z0"

    for pos, item in enumerate(items[1:], start=1):
        z = item.get("z_index", pos)
        name = item.get("name") or f"图层_{z}"
        bbox = (item.get("bounding_box") or {}).get("absolute")
        if drop_watermark and is_watermark_layer(name, bbox, base_w, base_h):
            dropped_wm += 1
            continue

        tr_lines = (item.get("text_recognition") or {}).get("lines") or []
        if tr_lines and extra_texts is None:
            for li, line in enumerate(tr_lines):
                lb = (line.get("unrotated_bounding_box") or line.get("bounding_box") or {}).get("absolute")
                if not lb or len(lb) != 4:
                    continue
                runs = []
                for rd in line.get("runs") or []:
                    st = rd.get("style") or {}
                    runs.append(
                        {
                            "text": rd.get("text", ""),
                            "font": st.get("similar_font_family"),
                            "font_size_px": st.get("font_size"),
                            "color": st.get("foreground_color"),
                            "bold": st.get("bold", False),
                            "italic": st.get("italic", False),
                            "underline": st.get("underline", False),
                        }
                    )
                add_textbox_runs(
                    slide=s1,
                    bbox_px=lb,
                    runs=runs,
                    base_w=base_w,
                    base_h=base_h,
                    slide_w_in=slide_w_in,
                    slide_h_in=slide_h_in,
                    default_font=default_font,
                    shape_name=f"文本_z{z}_{li + 1}",
                    rotation=float(line.get("rotation_angle") or 0.0),
                )
                text_boxes += 1
        elif bbox and len(bbox) == 4:
            # 查找对应 PNG（兼容按索引或 z_index 命名）
            lpath = layers_dir / f"layer_{z:02d}.png"
            if not lpath.exists():
                lpath = layers_dir / f"layer_{pos:02d}.png"
            if lpath.exists():
                with Image.open(lpath) as lim:
                    if add_rgba_picture(s1, lim, bbox, base_w, base_h, slide_w_in, slide_h_in, f"z{z}_{name}", warnings):
                        img_layers += 1

    if extra_texts is not None:
        text_boxes += add_texts_json_to_slide(s1, extra_texts, base_w, base_h, slide_w_in, slide_h_in, default_font)

    if with_bitmap_backup:
        s2 = prs.slides.add_slide(blank)
        bg2 = s2.shapes.add_picture(str(base_path), Inches(0), Inches(0), width=Inches(slide_w_in), height=Inches(slide_h_in))
        bg2.name = "背景底图_z0"
        for pos, item in enumerate(items[1:], start=1):
            z = item.get("z_index", pos)
            name = item.get("name") or f"图层_{z}"
            bbox = (item.get("bounding_box") or {}).get("absolute")
            if not bbox or len(bbox) != 4:
                continue
            lpath = layers_dir / f"layer_{z:02d}.png"
            if not lpath.exists():
                lpath = layers_dir / f"layer_{pos:02d}.png"
            if lpath.exists():
                with Image.open(lpath) as lim:
                    add_rgba_picture(s2, lim, bbox, base_w, base_h, slide_w_in, slide_h_in, f"z{z}_{name}", None)

    return {
        "source": str(layer_dir),
        "base_size": f"{base_w}x{base_h}",
        "text_boxes": text_boxes,
        "image_layers": img_layers,
        "dropped_watermarks": dropped_wm,
        "warnings": warnings,
    }


def add_psd_to_prs(
    psd_path: Path,
    default_font: str,
    drop_watermark: bool,
    extra_texts: dict[str, Any] | None,
) -> tuple[Presentation, dict[str, Any]]:
    try:
        from psd_tools import PSDImage  # type: ignore
    except ImportError as exc:
        raise RuntimeError("读取 .psd 需要安装 psd-tools：请运行 `pip install psd-tools`。") from exc

    psd = PSDImage.open(psd_path)
    base_w, base_h = psd.width, psd.height
    prs, slide_w_in, slide_h_in = init_presentation(base_w, base_h)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    text_boxes = 0
    img_layers = 0
    dropped_wm = 0
    warnings: list[str] = []

    def walk(container):
        nonlocal text_boxes, img_layers, dropped_wm
        for layer in container:
            if not layer.is_visible():
                continue
            if layer.is_group():
                walk(layer)
                continue
            bbox = list(layer.bbox)
            if len(bbox) != 4 or bbox[2] <= bbox[0] or bbox[3] <= bbox[1]:
                continue
            name = layer.name or "PSD图层"
            if drop_watermark and is_watermark_layer(name, bbox, base_w, base_h):
                dropped_wm += 1
                continue
            if layer.kind == "type" and getattr(layer, "text", "").strip() and extra_texts is None:
                add_textbox_runs(
                    slide=slide,
                    bbox_px=bbox,
                    runs=[{"text": layer.text.replace("\r", "\n"), "color": "#1F2329"}],
                    base_w=base_w,
                    base_h=base_h,
                    slide_w_in=slide_w_in,
                    slide_h_in=slide_h_in,
                    default_font=default_font,
                    shape_name=f"文本_{name}",
                )
                text_boxes += 1
            else:
                pil_im = layer.topil()
                if pil_im is not None:
                    if add_rgba_picture(slide, pil_im, bbox, base_w, base_h, slide_w_in, slide_h_in, name, warnings):
                        img_layers += 1

    walk(psd)
    if extra_texts is not None:
        text_boxes += add_texts_json_to_slide(slide, extra_texts, base_w, base_h, slide_w_in, slide_h_in, default_font)

    return prs, {
        "source": str(psd_path),
        "base_size": f"{base_w}x{base_h}",
        "text_boxes": text_boxes,
        "image_layers": img_layers,
        "dropped_watermarks": dropped_wm,
        "warnings": warnings,
    }


def add_png_folder_to_prs(
    folder: Path,
    default_font: str,
    drop_watermark: bool,
    extra_texts: dict[str, Any] | None,
) -> tuple[Presentation, dict[str, Any]]:
    imgs = sorted([p for p in folder.iterdir() if p.is_file() and p.suffix.lower() in IMAGE_EXTS], key=natural_sort_key)
    if not imgs:
        raise ValueError(f"文件夹中未找到图片文件：{folder}")

    base_im = Image.open(imgs[0])
    base_w, base_h = base_im.size
    prs, slide_w_in, slide_h_in = init_presentation(base_w, base_h)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    bg = slide.shapes.add_picture(str(imgs[0]), Inches(0), Inches(0), width=Inches(slide_w_in), height=Inches(slide_h_in))
    bg.name = f"底图_{imgs[0].stem}"[:60]

    img_layers = 0
    dropped_wm = 0
    warnings: list[str] = []
    for p in imgs[1:]:
        if drop_watermark and is_watermark_layer(p.stem, None, base_w, base_h):
            dropped_wm += 1
            continue
        with Image.open(p) as lim:
            if add_rgba_picture(slide, lim, [0, 0, base_w, base_h], base_w, base_h, slide_w_in, slide_h_in, p.stem, warnings):
                img_layers += 1

    text_boxes = 0
    if extra_texts is not None:
        text_boxes = add_texts_json_to_slide(slide, extra_texts, base_w, base_h, slide_w_in, slide_h_in, default_font)

    return prs, {
        "source": str(folder),
        "base_size": f"{base_w}x{base_h}",
        "text_boxes": text_boxes,
        "image_layers": img_layers,
        "dropped_watermarks": dropped_wm,
        "warnings": warnings,
    }


def cmd_pdf_to_images(args: argparse.Namespace) -> int:
    pdf_path: Path = args.pdf
    out_dir: Path = args.out
    max_width: int = args.max_width
    dpi: int = args.dpi
    out_dir.mkdir(parents=True, exist_ok=True)

    saved: list[Path] = []
    # 1) pypdfium2
    try:
        import pypdfium2 as pdfium  # type: ignore

        doc = pdfium.PdfDocument(str(pdf_path))
        scale = dpi / 72.0
        for i in range(len(doc)):
            page = doc[i]
            pil_im = page.render(scale=scale).to_pil().convert("RGB")
            if max_width and pil_im.width > max_width:
                pil_im = pil_im.resize((max_width, int(pil_im.height * max_width / pil_im.width)), Image.Resampling.LANCZOS)
            p = out_dir / f"page_{i + 1:03d}.png"
            pil_im.save(p, format="PNG")
            saved.append(p)
    except ImportError:
        pass

    # 2) PyMuPDF (fitz)
    if not saved:
        try:
            import fitz  # type: ignore

            doc = fitz.open(str(pdf_path))
            for i, page in enumerate(doc):
                pix = page.get_pixmap(dpi=dpi)
                pil_im = Image.open(io.BytesIO(pix.tobytes("png"))).convert("RGB")
                if max_width and pil_im.width > max_width:
                    pil_im = pil_im.resize((max_width, int(pil_im.height * max_width / pil_im.width)), Image.Resampling.LANCZOS)
                p = out_dir / f"page_{i + 1:03d}.png"
                pil_im.save(p, format="PNG")
                saved.append(p)
        except ImportError:
            pass

    # 3) pdftoppm (poppler)
    if not saved and shutil.which("pdftoppm"):
        prefix = out_dir / "page"
        subprocess.run(["pdftoppm", "-png", "-r", str(dpi), str(pdf_path), str(prefix)], check=True)
        for idx, p in enumerate(sorted(out_dir.glob("page-*.png"), key=natural_sort_key), start=1):
            with Image.open(p) as im:
                rgb = im.convert("RGB")
                if max_width and rgb.width > max_width:
                    rgb = rgb.resize((max_width, int(rgb.height * max_width / rgb.width)), Image.Resampling.LANCZOS)
                np = out_dir / f"page_{idx:03d}.png"
                rgb.save(np, format="PNG")
            if p != np:
                p.unlink(missing_ok=True)
            saved.append(np)

    if not saved:
        print(
            "错误：未找到可用的 PDF 渲染工具。请安装任一依赖：`pip install pypdfium2`（推荐，轻量跨平台）"
            "或 `pip install pymupdf`，或安装系统命令 `pdftoppm`。",
            file=sys.stderr,
        )
        return 2

    print(f"已导出 {len(saved)} 页图片至：{out_dir}")
    for p in saved:
        with Image.open(p) as im:
            print(f"  - {p.name} ({im.width}x{im.height})")
    return 0


def cmd_from_layers(args: argparse.Namespace) -> int:
    src: Path = args.input
    out_pptx: Path = args.out
    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    extra_texts = json.loads(args.texts.read_text(encoding="utf-8")) if args.texts else None

    reports: list[dict[str, Any]] = []
    if src.is_file() and src.suffix.lower() == ".psd":
        prs, rep = add_psd_to_prs(src, args.font, args.drop_watermark, extra_texts)
        reports.append(rep)
    elif src.is_dir() and (src / "response_meta.json").exists():
        meta = json.loads((src / "response_meta.json").read_text(encoding="utf-8"))
        first_z = sorted(meta["data"], key=lambda x: x.get("z_index", 0))[0].get("z_index", 0)
        with Image.open(src / "layers" / f"layer_{first_z:02d}.png") as bim:
            prs, sw, sh = init_presentation(bim.width, bim.height)
        reports.append(
            add_seedream_dir_to_prs(prs, sw, sh, src, args.font, args.drop_watermark, args.with_bitmap_backup, extra_texts)
        )
    elif src.is_dir():
        sub_seedream = sorted(
            [d for d in src.iterdir() if d.is_dir() and (d / "response_meta.json").exists()],
            key=natural_sort_key,
        )
        if sub_seedream:
            meta0 = json.loads((sub_seedream[0] / "response_meta.json").read_text(encoding="utf-8"))
            fz = sorted(meta0["data"], key=lambda x: x.get("z_index", 0))[0].get("z_index", 0)
            with Image.open(sub_seedream[0] / "layers" / f"layer_{fz:02d}.png") as bim:
                prs, sw, sh = init_presentation(bim.width, bim.height)
            for sd in sub_seedream:
                reports.append(
                    add_seedream_dir_to_prs(prs, sw, sh, sd, args.font, args.drop_watermark, args.with_bitmap_backup, None)
                )
        else:
            prs, rep = add_png_folder_to_prs(src, args.font, args.drop_watermark, extra_texts)
            reports.append(rep)
    else:
        print(f"错误：不支持的输入路径 {src}", file=sys.stderr)
        return 2

    prs.save(str(out_pptx))
    print_summary(out_pptx, len(prs.slides), reports)
    return 0


def cmd_from_clean_bg(args: argparse.Namespace) -> int:
    out_pptx: Path = args.out
    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    specs: list[dict[str, Any]] = []
    default_font = args.font

    if args.manifest:
        mdata = json.loads(args.manifest.read_text(encoding="utf-8"))
        default_font = mdata.get("default_font") or default_font
        base_dir = args.manifest.parent
        for item in mdata.get("slides") or []:
            specs.append(
                {
                    "bg": (base_dir / item["bg"]).resolve(),
                    "texts": (base_dir / item["texts"]).resolve() if item.get("texts") else None,
                    "source_for_ocr": (base_dir / item["source"]).resolve() if item.get("source") else None,
                    "extra_layers": (base_dir / item["extra_layers"]).resolve() if item.get("extra_layers") else None,
                }
            )
    else:
        if not args.bg:
            print("错误：必须提供 --bg 或 --manifest", file=sys.stderr)
            return 2
        specs.append(
            {
                "bg": args.bg,
                "texts": args.texts,
                "source_for_ocr": args.source_image,
                "extra_layers": args.extra_layers,
            }
        )

    if not specs:
        print("错误：没有待组装的页面", file=sys.stderr)
        return 2

    with Image.open(specs[0]["bg"]) as bim0:
        prs, sw, sh = init_presentation(bim0.width, bim0.height)

    blank = prs.slide_layouts[6]
    reports: list[dict[str, Any]] = []
    for idx_s, spec in enumerate(specs, start=1):
        bg_path: Path = spec["bg"]
        with Image.open(bg_path) as bim:
            bw, bh = bim.size
        slide = prs.slides.add_slide(blank)

        warnings: list[str] = []
        tdata: dict[str, Any] | None = None
        texts_path: Path | None = spec["texts"]
        if texts_path and texts_path.exists():
            tdata = json.loads(texts_path.read_text(encoding="utf-8"))
        elif args.auto_ocr:
            ocr_target = spec["source_for_ocr"] or bg_path
            tdata = run_local_rapidocr(
                ocr_target,
                default_font,
                drop_watermark=getattr(args, "drop_watermark", True),
                clean_bg_path=bg_path if spec["source_for_ocr"] else None,
            )
            save_ocr = getattr(args, "save_ocr", None)
            if save_ocr and len(specs) == 1:
                save_ocr.parent.mkdir(parents=True, exist_ok=True)
                save_ocr.write_text(json.dumps(tdata, indent=2, ensure_ascii=False), encoding="utf-8")

        actual_bg_path = bg_path
        extracted_elements: list[dict[str, Any]] = []
        ext_dir: Path | None = None
        if getattr(args, "extract_elements", False):
            ext_root = getattr(args, "extract_out", None) or (out_pptx.parent / f"{out_pptx.stem}_elements")
            ext_dir = ext_root if len(specs) == 1 else (ext_root / f"page_{idx_s:03d}")
            ext_res = extract_visual_elements(
                bg_path=bg_path,
                out_dir=ext_dir,
                texts_data=tdata,
                bg_tol=getattr(args, "bg_tol", 24),
                min_size=getattr(args, "min_size", 0),
                merge_gap=getattr(args, "merge_gap", 0),
                make_contact_sheet=getattr(args, "contact_sheet", False),
            )
            actual_bg_path = Path(ext_res["base_image"])
            extracted_elements = ext_res.get("elements") or []
            if ext_res.get("warning"):
                warnings.append(ext_res["warning"])

        bg_shape = slide.shapes.add_picture(str(actual_bg_path), Inches(0), Inches(0), width=Inches(sw), height=Inches(sh))
        bg_shape.name = f"无字底图_{bg_path.stem}"[:60]

        img_layers = 0
        if ext_dir and extracted_elements:
            for el in extracted_elements:
                ep = ext_dir / el["file"]
                if ep.exists():
                    with Image.open(ep) as eim:
                        if add_rgba_picture(slide, eim, el["bbox"], bw, bh, sw, sh, f"{el['kind']}_{el['index']:02d}", None):
                            img_layers += 1

        extra_dir: Path | None = spec["extra_layers"]
        if extra_dir and extra_dir.is_dir():
            for ep in sorted([p for p in extra_dir.iterdir() if p.is_file() and p.suffix.lower() in IMAGE_EXTS], key=natural_sort_key):
                with Image.open(ep) as eim:
                    if add_rgba_picture(slide, eim, [0, 0, bw, bh], bw, bh, sw, sh, ep.stem, warnings):
                        img_layers += 1

        text_boxes = 0
        if tdata is not None:
            text_boxes = add_texts_json_to_slide(slide, tdata, bw, bh, sw, sh, default_font)
        else:
            warnings.append("未提供 texts.json 且未开启 --auto-ocr，本页仅包含底图/附加图层。")

        reports.append(
            {
                "source": str(bg_path),
                "base_size": f"{bw}x{bh}",
                "text_boxes": text_boxes,
                "image_layers": img_layers,
                "dropped_watermarks": 0,
                "warnings": warnings,
            }
        )

    prs.save(str(out_pptx))
    print_summary(out_pptx, len(prs.slides), reports)
    return 0


def encode_image_resized(path: Path, max_width: int) -> tuple[str, tuple[int, int]]:
    im = Image.open(path).convert("RGB")
    if max_width and im.width > max_width:
        im = im.resize((max_width, int(im.height * max_width / im.width)), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    im.save(buf, format="JPEG", quality=92)
    b64 = base64.b64encode(buf.getvalue()).decode("ascii")
    return f"data:image/jpeg;base64,{b64}", im.size


def cmd_ark_run(args: argparse.Namespace) -> int:
    src: Path = args.input
    if src.is_dir():
        pages = sorted([p for p in src.iterdir() if p.is_file() and p.suffix.lower() in IMAGE_EXTS], key=natural_sort_key)
    elif src.is_file():
        pages = [src]
    else:
        print(f"错误：找不到输入路径 {src}", file=sys.stderr)
        return 2

    if not pages:
        print("错误：输入目录中没有图片文件", file=sys.stderr)
        return 2

    n_pages = len(pages)
    if args.mode == "clean-text":
        est_imgs = n_pages
        est_cost = f"约 {n_pages * EST_PRICE_CLEAN_LOW:.2f}～{n_pages * EST_PRICE_CLEAN_HIGH:.2f} 元"
    else:
        est_imgs = n_pages * args.max_images
        est_cost = f"上限约 {est_imgs * EST_PRICE_PER_LAYER_LOW:.2f} 元（按实际输出图层数多退少补）"

    print(f"[预检] 模式={args.mode} | 模型={args.model} | 地域={args.region}")
    print(f"[预检] 待处理页数={n_pages} | 最大宽={args.max_width}px | 预估最多输出图={est_imgs} 张 | 参考费用={est_cost}")
    if args.dry_run:
        for p in pages:
            with Image.open(p) as im:
                tw = min(im.width, args.max_width) if args.max_width else im.width
                th = int(im.height * tw / im.width)
                print(f"  - {p.name}: {im.width}x{im.height} -> {tw}x{th} ({tw * th / 1e6:.2f}MP)")
        print("[预检完成] 未发送任何网络请求，零扣费。确认后去掉 --dry-run 执行。")
        return 0

    api_key = os.environ.get("ARK_API_KEY", "").strip()
    if not api_key:
        print("错误：未检测到环境变量 ARK_API_KEY。请先在终端设置后再运行。", file=sys.stderr)
        return 2

    try:
        import requests  # type: ignore
    except ImportError:
        print("错误：调用火山方舟接口需要 requests：请运行 `pip install requests`。", file=sys.stderr)
        return 2

    api_url = f"https://ark.{args.region}.volces.com/api/v3/images/generations"
    headers = {"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"}
    out_dir: Path = args.out_dir
    out_dir.mkdir(parents=True, exist_ok=True)

    total_usage = {"input_images": 0, "generated_images": 0}
    manifest_slides: list[dict[str, Any]] = []

    for idx, img_path in enumerate(pages, start=1):
        page_dir = out_dir / f"page_{idx:03d}"
        page_dir.mkdir(parents=True, exist_ok=True)
        data_uri, (w, h) = encode_image_resized(img_path, args.max_width)
        print(f"({idx}/{n_pages}) 处理 {img_path.name} ({w}x{h}, {w * h / 1e6:.2f}MP)...")

        if args.mode == "layered":
            payload: dict[str, Any] = {
                "model": args.model,
                "prompt": args.prompt if args.prompt is not None else DEFAULT_LAYER_PROMPT,
                "image": data_uri,
                "layer_decomposition": True,
                "layer_decomposition_options": {
                    "max_images": args.max_images,
                    "text_recognition": True,
                },
                "size": args.size,
                "output_format": "png",
                "response_format": "b64_json",
                "watermark": False,
            }
        else:
            payload = {
                "model": args.model,
                "prompt": args.prompt if args.prompt is not None else DEFAULT_CLEAN_BG_PROMPT,
                "image": data_uri,
                "size": args.size,
                "output_format": "png",
                "response_format": "b64_json",
                "watermark": False,
            }

        t0 = time.time()
        resp = requests.post(api_url, headers=headers, json=payload, timeout=args.timeout)
        elapsed = time.time() - t0
        if resp.status_code != 200:
            err_file = page_dir / "error_response.txt"
            err_file.write_text(resp.text, encoding="utf-8")
            print(f"  失败 HTTP {resp.status_code} ({elapsed:.1f}s)，详情见 {err_file}", file=sys.stderr)
            return 1

        raw = resp.json()
        usage = raw.get("usage") or {}
        total_usage["input_images"] += int(usage.get("input_images", 1))
        total_usage["generated_images"] += int(usage.get("generated_images", len(raw.get("data") or [])))
        print(f"  成功 ({elapsed:.1f}s) | 返回图片={len(raw.get('data') or [])} | usage={json.dumps(usage, ensure_ascii=False)}")

        meta = json.loads(json.dumps(raw))
        layers_dir = page_dir / "layers"
        layers_dir.mkdir(exist_ok=True)
        for li, item in enumerate(raw.get("data") or []):
            b64 = item.get("b64_json")
            url = item.get("url")
            target = (page_dir / "clean_bg.png") if args.mode == "clean-text" and li == 0 else (layers_dir / f"layer_{li:02d}.png")
            if b64:
                raw_bytes = base64.b64decode(b64)
                target.write_bytes(raw_bytes)
                with Image.open(io.BytesIO(raw_bytes)) as sim:
                    meta["data"][li]["b64_json"] = f"<saved:{target.name}, {sim.width}x{sim.height}, mode={sim.mode}>"
            elif url:
                r_img = requests.get(url, timeout=60)
                if r_img.ok:
                    target.write_bytes(r_img.content)
                    meta["data"][li]["_saved"] = target.name

        (page_dir / "response_meta.json").write_text(json.dumps(meta, indent=2, ensure_ascii=False), encoding="utf-8")
        if args.mode == "clean-text":
            manifest_slides.append({"bg": str((page_dir / "clean_bg.png").relative_to(out_dir)), "source": str(img_path.resolve())})

    print(f"[累计用量] input_images={total_usage['input_images']}, generated_images={total_usage['generated_images']}（请以控制台实时账单为准）")

    if args.pptx:
        if args.mode == "layered":
            ns = argparse.Namespace(
                input=out_dir if n_pages > 1 else (out_dir / "page_001"),
                out=args.pptx,
                font=args.font,
                drop_watermark=args.drop_watermark,
                with_bitmap_backup=args.with_bitmap_backup,
                texts=None,
            )
            return cmd_from_layers(ns)
        else:
            manifest_path = out_dir / "manifest.json"
            manifest_path.write_text(json.dumps({"default_font": args.font, "slides": manifest_slides}, indent=2, ensure_ascii=False), encoding="utf-8")
            if args.auto_ocr:
                ns = argparse.Namespace(
                    manifest=manifest_path,
                    bg=None,
                    texts=None,
                    source_image=None,
                    extra_layers=None,
                    out=args.pptx,
                    font=args.font,
                    auto_ocr=True,
                    drop_watermark=args.drop_watermark,
                    save_ocr=None,
                    extract_elements=args.extract_elements,
                    extract_out=out_dir / "extracted_elements",
                    bg_tol=24,
                    min_size=0,
                    merge_gap=0,
                    contact_sheet=False,
                )
                return cmd_from_clean_bg(ns)
            print(f"已生成干净无字底图与清单 {manifest_path}；补齐各页 texts.json 后运行 `from-clean-bg --manifest {manifest_path} --out {args.pptx}` 即可完成组装。")
    return 0


def print_summary(out_pptx: Path, total_slides: int, reports: list[dict[str, Any]]) -> None:
    print(f"已生成可编辑 PPTX：{out_pptx}（共 {total_slides} 页）")
    all_warnings: list[str] = []
    for i, rep in enumerate(reports, start=1):
        print(
            f"  第 {i} 组 [{Path(rep['source']).name}] ({rep['base_size']})："
            f"原生文本框 {rep['text_boxes']} 个 | 透明图层 {rep['image_layers']} 个"
            + (f" | 已剔除水印 {rep['dropped_watermarks']} 个" if rep["dropped_watermarks"] else "")
        )
        for w in rep["warnings"]:
            all_warnings.append(f"[第 {i} 组] {w}")
    if all_warnings:
        print("质量自检告警：")
        for w in all_warnings:
            print(f"  ! {w}")


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="不可编辑 PPT 图片/PDF 转可编辑 .pptx")
    p.add_argument("-V", "--version", action="version", version=f"slide-layer-to-pptx {__version__}")
    sub = p.add_subparsers(dest="cmd", required=True)

    sp_pdf = sub.add_parser("pdf-to-images", help="将 PDF 逐页导出为高清 PNG")
    sp_pdf.add_argument("pdf", type=Path, help="输入 PDF 文件")
    sp_pdf.add_argument("--out", type=Path, required=True, help="输出图片目录")
    sp_pdf.add_argument("--dpi", type=int, default=200, help="渲染 DPI（默认 200）")
    sp_pdf.add_argument("--max-width", type=int, default=1920, help="最大宽度像素（默认 1920）")
    sp_pdf.set_defaults(func=cmd_pdf_to_images)

    sp_ocr = sub.add_parser("ocr", help="纯 CPU 本地 RapidOCR 提取全页文字与归一化坐标")
    sp_ocr.add_argument("image", type=Path, help="原始含字图片路径")
    sp_ocr.add_argument("--out", type=Path, required=True, help="输出 texts.json 路径")
    sp_ocr.add_argument("--font", default="PingFang SC", help="默认中文字体")
    sp_ocr.add_argument("--min-score", type=float, default=0.50, help="最低识别置信度（默认 0.50）")
    sp_ocr.add_argument("--keep-watermark", action="store_false", dest="drop_watermark", default=True, help="保留角落水印文字")
    sp_ocr.set_defaults(func=cmd_ocr)

    sp_ext = sub.add_parser("extract-elements", help="从白底/浅底无字底图中自动抠出照片与彩色图标")
    sp_ext.add_argument("bg", type=Path, help="干净无字底图路径")
    sp_ext.add_argument("--out", type=Path, required=True, help="输出目录（含回填底图、elements/ 与清单）")
    sp_ext.add_argument("--texts", type=Path, help="可选：texts.json，用于保护浅色文字下方的深色标题栏与序号圈")
    sp_ext.add_argument("--bg-tol", type=int, default=24, help="背景色差阈值（默认 24）")
    sp_ext.add_argument("--min-size", type=int, default=0, help="最小图元边长像素（0=自动按分辨率推算）")
    sp_ext.add_argument("--merge-gap", type=int, default=0, help="相邻部件合并半径像素（0=自动）")
    sp_ext.add_argument("--include-solid-bars", action="store_true", help="连同纯色实心标题胶囊一并抠出")
    sp_ext.add_argument("--contact-sheet", action="store_true", help="额外生成棋盘格图元总览拼图")
    sp_ext.set_defaults(func=cmd_extract_elements)

    sp_lay = sub.add_parser("from-layers", help="从拆层目录 / PSD / 透明 PNG 文件夹组装 .pptx")
    sp_lay.add_argument("input", type=Path, help="Seedream 目录、多页父目录、.psd 文件或透明 PNG 文件夹")
    sp_lay.add_argument("--out", type=Path, required=True, help="输出 .pptx 路径")
    sp_lay.add_argument("--font", default="PingFang SC", help="默认中文字体（Windows 可用 Microsoft YaHei）")
    sp_lay.add_argument("--texts", type=Path, help="可选：外部 texts.json 覆盖/补充原生文本框")
    sp_lay.add_argument("--drop-watermark", action="store_true", help="自动剔除 NotebookLM 等角落水印层")
    sp_lay.add_argument("--with-bitmap-backup", action="store_true", help="附加纯透明图层对照页（仅 Seedream 目录）")
    sp_lay.set_defaults(func=cmd_from_layers)

    sp_bg = sub.add_parser("from-clean-bg", help="从干净无字底图 + texts.json（或 --auto-ocr）组装 .pptx")
    sp_bg.add_argument("--bg", type=Path, help="单页无字底图路径")
    sp_bg.add_argument("--texts", type=Path, help="单页 texts.json 路径")
    sp_bg.add_argument("--source-image", type=Path, help="可选：原始含字图片（--auto-ocr 时强烈建议传入）")
    sp_bg.add_argument("--extra-layers", type=Path, help="可选：同尺寸透明插画/图标图层目录")
    sp_bg.add_argument("--manifest", type=Path, help="多页批量 manifest.json 路径")
    sp_bg.add_argument("--out", type=Path, required=True, help="输出 .pptx 路径")
    sp_bg.add_argument("--font", default="PingFang SC", help="默认中文字体")
    sp_bg.add_argument("--auto-ocr", action="store_true", help="未提供 texts.json 时调用纯 CPU 本地 RapidOCR")
    sp_bg.add_argument("--save-ocr", type=Path, help="可选：将 --auto-ocr 提取结果顺手保存为 texts.json")
    sp_bg.add_argument("--keep-watermark", action="store_false", dest="drop_watermark", default=True, help="OCR 时保留角落水印文字")
    sp_bg.add_argument("--extract-elements", action="store_true", help="自动从浅底无字底图中抠出照片与彩色图标为独立图层")
    sp_bg.add_argument("--extract-out", type=Path, help="可选：自动抠图中间产物保存目录")
    sp_bg.add_argument("--bg-tol", type=int, default=24, help="自动抠图背景色差阈值（默认 24）")
    sp_bg.add_argument("--min-size", type=int, default=0, help="自动抠图最小图元边长像素（0=自动）")
    sp_bg.add_argument("--merge-gap", type=int, default=0, help="自动抠图相邻部件合并半径像素（0=自动）")
    sp_bg.add_argument("--contact-sheet", action="store_true", help="自动抠图时额外生成棋盘格总览拼图")
    sp_bg.set_defaults(func=cmd_from_clean_bg)

    sp_ark = sub.add_parser("ark-run", help="调用火山方舟 Seedream 5.5（需环境变量 ARK_API_KEY）")
    sp_ark.add_argument("input", type=Path, help="单张图片或图片目录")
    sp_ark.add_argument("--out-dir", type=Path, required=True, help="中间结果输出目录")
    sp_ark.add_argument("--pptx", type=Path, help="可选：顺便生成 .pptx 路径")
    sp_ark.add_argument("--mode", choices=["clean-text", "layered"], default="clean-text", help="默认省钱改字档 clean-text")
    sp_ark.add_argument("--model", default=DEFAULT_ARK_MODEL, help="模型 ID 或 ep- 接入点")
    sp_ark.add_argument("--region", default=DEFAULT_ARK_REGION, help="地域（cn-beijing / cn-shanghai）")
    sp_ark.add_argument("--max-images", type=int, default=16, help="layered 模式最大输出图数（含底图）")
    sp_ark.add_argument("--max-width", type=int, default=1920, help="输入缩放最大宽度（默认 1920 控像素档位）")
    sp_ark.add_argument("--size", default="auto", help="输出分辨率档位")
    sp_ark.add_argument("--prompt", default=None, help="自定义提示词（不传则使用内置默认提示词）")
    sp_ark.add_argument("--font", default="PingFang SC", help="默认中文字体")
    sp_ark.add_argument("--drop-watermark", action="store_true", help="自动剔除水印层")
    sp_ark.add_argument("--with-bitmap-backup", action="store_true", help="附加纯图层对照页")
    sp_ark.add_argument("--auto-ocr", action="store_true", help="clean-text 模式自动跑本地 RapidOCR 组装")
    sp_ark.add_argument("--extract-elements", action="store_true", help="clean-text 模式顺手自动抠出浅底照片与图标")
    sp_ark.add_argument("--timeout", type=int, default=240, help="单页请求超时秒数")
    sp_ark.add_argument("--dry-run", action="store_true", help="仅预估张数与费用，不发网络请求")
    sp_ark.set_defaults(func=cmd_ark_run)

    return p


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    try:
        return args.func(args)
    except Exception as exc:
        print(f"执行出错：{exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
