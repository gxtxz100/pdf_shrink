#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成 Windows (.ico)、macOS (.icns) 及 GUI 运行时窗口图标 (.png)。"""

from __future__ import annotations

import math
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from PIL import Image, ImageChops, ImageDraw, ImageFilter

ROOT = Path(__file__).resolve().parent.parent
MASTER_ICON = ROOT / "icons" / "app_icon_master.png"
ASSETS_DIR = ROOT / "assets"


def _eval_cubic(
    p0: tuple[float, float],
    p1: tuple[float, float],
    p2: tuple[float, float],
    p3: tuple[float, float],
    steps: int = 32,
) -> list[tuple[float, float]]:
    pts: list[tuple[float, float]] = []
    for i in range(steps + 1):
        t = i / steps
        u = 1.0 - t
        x = u**3 * p0[0] + 3 * u**2 * t * p1[0] + 3 * u * t**2 * p2[0] + t**3 * p3[0]
        y = u**3 * p0[1] + 3 * u**2 * t * p1[1] + 3 * u * t**2 * p2[1] + t**3 * p3[1]
        pts.append((x, y))
    return pts


def _apple_squircle_points(
    cx: float, cy: float, half: float, corner_ratio: float = 0.225
) -> list[tuple[float, float]]:
    """生成贴合 Apple macOS Big Sur/Sequoia 规范的连续曲率圆角矩形（直边 + 连续曲率平滑圆角）。"""
    side = half * 2.0
    r = side * corner_ratio
    # 标准圆角四分之一圆弧控制点比例为 0.5523；连续曲率略微延展切点 (1.14*r) 并保持饱满拐角 (k = 0.63*ext)
    ext = min(half * 0.90, r * 1.14)
    k = ext * 0.63

    x0, y0 = cx - half, cy - half
    x1, y1 = cx + half, cy + half

    pts: list[tuple[float, float]] = []
    # Top-right corner
    pts.extend(
        _eval_cubic(
            (x1 - ext, y0),
            (x1 - ext + k, y0),
            (x1, y0 + ext - k),
            (x1, y0 + ext),
        )
    )
    # Bottom-right corner
    pts.extend(
        _eval_cubic(
            (x1, y1 - ext),
            (x1, y1 - ext + k),
            (x1 - ext + k, y1),
            (x1 - ext, y1),
        )
    )
    # Bottom-left corner
    pts.extend(
        _eval_cubic(
            (x0 + ext, y1),
            (x0 + ext - k, y1),
            (x0, y1 - ext + k),
            (x0, y1 - ext),
        )
    )
    # Top-left corner
    pts.extend(
        _eval_cubic(
            (x0, y0 + ext),
            (x0, y0 + ext - k),
            (x0 + ext - k, y0),
            (x0 + ext, y0),
        )
    )
    return pts


def _make_squircle_mask(size: int, half: float, corner_ratio: float = 0.225) -> Image.Image:
    """2× 超采样抗锯齿连续圆角蒙版。"""
    scale = 2
    big = size * scale
    mask = Image.new("L", (big, big), 0)
    draw = ImageDraw.Draw(mask)
    pts = _apple_squircle_points(big / 2.0, big / 2.0, half * scale, corner_ratio=corner_ratio)
    draw.polygon(pts, fill=255)
    return mask.resize((size, size), Image.Resampling.LANCZOS)


def _make_rim_highlight(size: int, half: float, corner_ratio: float = 0.225) -> Image.Image:
    """为图标边缘叠加极淡的顶部高光描边，使深浅色 Dock/任务栏下边界都清晰。"""
    scale = 2
    big = size * scale
    outer = Image.new("L", (big, big), 0)
    inner = Image.new("L", (big, big), 0)
    ImageDraw.Draw(outer).polygon(
        _apple_squircle_points(big / 2.0, big / 2.0, half * scale, corner_ratio=corner_ratio),
        fill=255,
    )
    ImageDraw.Draw(inner).polygon(
        _apple_squircle_points(big / 2.0, big / 2.0, (half - 2.2) * scale, corner_ratio=corner_ratio),
        fill=255,
    )
    ring = ImageChops.subtract(outer, inner).resize((size, size), Image.Resampling.LANCZOS)

    # 顶部高光稍亮、底部渐隐
    grad = Image.new("L", (1, size), 0)
    gpx = grad.load()
    for y in range(size):
        t = y / max(size - 1, 1)
        val = int(max(18, round(86 * (1.0 - t) ** 1.4)))
        gpx[0, y] = val
    grad_full = grad.resize((size, size), Image.Resampling.BILINEAR)
    alpha = ImageChops.multiply(ring, grad_full)

    rim = Image.new("RGBA", (size, size), (255, 255, 255, 0))
    rim.putalpha(alpha)
    return rim


def _draw_fallback_master(size: int = 1024) -> Image.Image:
    """若主源图缺失时的程序化兜底图标（深蓝渐变 + 折角文档 + PDF 徽标 + 向内双箭头）。"""
    img = Image.new("RGBA", (size, size), (12, 52, 138, 255))
    # 垂直深蓝渐变
    grad = Image.new("RGB", (1, size))
    gpx = grad.load()
    for y in range(size):
        t = y / max(size - 1, 1)
        r = int(8 + 20 * t)
        g = int(42 + 46 * t)
        b = int(128 + 68 * t)
        gpx[0, y] = (r, g, b)
    img.paste(grad.resize((size, size), Image.Resampling.BILINEAR).convert("RGBA"))
    draw = ImageDraw.Draw(img)

    doc_l, doc_t = int(size * 0.22), int(size * 0.16)
    doc_r, doc_b = int(size * 0.78), int(size * 0.84)
    fold = int(size * 0.14)
    draw.polygon(
        [(doc_l, doc_t), (doc_r - fold, doc_t), (doc_r, doc_t + fold), (doc_r, doc_b), (doc_l, doc_b)],
        fill=(255, 255, 255, 255),
    )
    draw.polygon(
        [(doc_r - fold, doc_t), (doc_r - fold, doc_t + fold), (doc_r, doc_t + fold)],
        fill=(210, 220, 232, 255),
    )
    draw.rounded_rectangle(
        [int(size * 0.27), int(size * 0.25), int(size * 0.56), int(size * 0.39)],
        radius=int(size * 0.045),
        fill=(206, 20, 32, 255),
    )
    cx, cy = int(size * 0.50), int(size * 0.62)
    arrow_c = (28, 100, 228, 255)
    stroke = int(size * 0.045)
    draw.line([(int(size * 0.30), cy), (cx - int(size * 0.07), cy)], fill=arrow_c, width=stroke)
    draw.polygon(
        [(cx - int(size * 0.03), cy), (cx - int(size * 0.11), cy - int(size * 0.07)), (cx - int(size * 0.11), cy + int(size * 0.07))],
        fill=arrow_c,
    )
    draw.line([(int(size * 0.70), cy), (cx + int(size * 0.07), cy)], fill=arrow_c, width=stroke)
    draw.polygon(
        [(cx + int(size * 0.03), cy), (cx + int(size * 0.11), cy - int(size * 0.07)), (cx + int(size * 0.11), cy + int(size * 0.07))],
        fill=arrow_c,
    )
    draw.rounded_rectangle(
        [cx - int(size * 0.012), cy - int(size * 0.10), cx + int(size * 0.012), cy + int(size * 0.10)],
        radius=int(size * 0.006),
        fill=arrow_c,
    )
    return img


def _load_master_cropped() -> Image.Image:
    """加载主源图并做轻微居中裁切，让文档主体在图标中更有视觉张力。"""
    if MASTER_ICON.is_file():
        raw = Image.open(MASTER_ICON).convert("RGBA")
        w, h = raw.size
        # 保留 88% 中心区域（略向上微调让底部纸张阴影居中平衡）
        crop_side = int(min(w, h) * 0.88)
        cx = w * 0.50
        cy = h * 0.492
        left = max(0, min(w - crop_side, int(round(cx - crop_side / 2))))
        top = max(0, min(h - crop_side, int(round(cy - crop_side / 2))))
        return raw.crop((left, top, left + crop_side, top + crop_side))
    return _draw_fallback_master(1024)


def compose_platform_icon(
    master: Image.Image,
    *,
    canvas_size: int = 1024,
    body_ratio: float = 0.805,
    corner_ratio: float = 0.225,
    shadow_offset_y: int = 14,
    shadow_blur: int = 22,
    shadow_alpha: int = 76,
) -> Image.Image:
    """将全幅主图合成为带 Apple/Fluent 连续圆角、柔和阴影与边缘高光的平台图标。"""
    body_size = int(round(canvas_size * body_ratio))
    half = body_size / 2.0

    # 将主图缩放到贴合主体区域尺寸，再放入画布中心
    artwork = master.resize((body_size, body_size), Image.Resampling.LANCZOS)
    art_layer = Image.new("RGBA", (canvas_size, canvas_size), (0, 0, 0, 0))
    offset = (canvas_size - body_size) // 2
    art_layer.paste(artwork, (offset, offset))

    mask = _make_squircle_mask(canvas_size, half, corner_ratio=corner_ratio)

    # 1. 柔和外阴影
    canvas = Image.new("RGBA", (canvas_size, canvas_size), (0, 0, 0, 0))
    if shadow_alpha > 0:
        shadow_mask = mask.filter(ImageFilter.GaussianBlur(radius=shadow_blur))
        shadow_alpha_img = shadow_mask.point(lambda p: int(p * shadow_alpha / 255))
        shadow_layer = Image.new("RGBA", (canvas_size, canvas_size), (6, 18, 48, 255))
        shadow_layer.putalpha(shadow_alpha_img)
        shifted = Image.new("RGBA", (canvas_size, canvas_size), (0, 0, 0, 0))
        shifted.paste(shadow_layer, (0, shadow_offset_y))
        canvas = Image.alpha_composite(canvas, shifted)

    # 2. 连续圆角主体
    clipped = Image.new("RGBA", (canvas_size, canvas_size), (0, 0, 0, 0))
    clipped.paste(art_layer, (0, 0), mask)
    canvas = Image.alpha_composite(canvas, clipped)

    # 3. 精致内边缘高光
    rim = _make_rim_highlight(canvas_size, half, corner_ratio=corner_ratio)
    canvas = Image.alpha_composite(canvas, rim)
    return canvas


def _save_macos_icns(macos_1024: Image.Image, out_path: Path) -> None:
    """在 macOS 上通过 iconutil 生成完整 10 规格 Retina .icns，其余平台用 Pillow 写出。"""
    iconutil = shutil.which("iconutil")
    if sys.platform == "darwin" and iconutil:
        specs = [
            ("icon_16x16.png", 16),
            ("icon_16x16@2x.png", 32),
            ("icon_32x32.png", 32),
            ("icon_32x32@2x.png", 64),
            ("icon_128x128.png", 128),
            ("icon_128x128@2x.png", 256),
            ("icon_256x256.png", 256),
            ("icon_256x256@2x.png", 512),
            ("icon_512x512.png", 512),
            ("icon_512x512@2x.png", 1024),
        ]
        with tempfile.TemporaryDirectory(prefix="pdf_shrink_iconset_") as td:
            iconset = Path(td) / "AppIcon.iconset"
            iconset.mkdir()
            for name, px in specs:
                resized = (
                    macos_1024
                    if px == macos_1024.width
                    else macos_1024.resize((px, px), Image.Resampling.LANCZOS)
                )
                resized.save(iconset / name, format="PNG")
            subprocess.run(
                [iconutil, "-c", "icns", str(iconset), "-o", str(out_path)],
                check=True,
            )
        return

    macos_1024.save(
        out_path,
        format="ICNS",
        sizes=[
            (16, 16),
            (32, 32),
            (64, 64),
            (128, 128),
            (256, 256),
            (512, 512),
            (1024, 1024),
        ],
    )


def main() -> None:
    ASSETS_DIR.mkdir(parents=True, exist_ok=True)
    master = _load_master_cropped()

    # macOS: 严格遵循 Apple HIG 824/1024 (≈80.5%) 安全区比例与 22.5% 连续圆角 + 柔和 Dock 阴影
    macos_icon = compose_platform_icon(
        master,
        canvas_size=1024,
        body_ratio=0.805,
        corner_ratio=0.225,
        shadow_offset_y=14,
        shadow_blur=22,
        shadow_alpha=76,
    )
    _save_macos_icns(macos_icon, ASSETS_DIR / "icon.icns")

    # Windows: Fluent 风格饱满圆角方标，确保 16px/32px 任务栏与资源管理器足够醒目
    win_icon = compose_platform_icon(
        master,
        canvas_size=1024,
        body_ratio=0.92,
        corner_ratio=0.18,
        shadow_offset_y=8,
        shadow_blur=14,
        shadow_alpha=48,
    )
    win_icon.save(
        ASSETS_DIR / "icon.ico",
        format="ICO",
        sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)],
    )

    # 运行时窗口图标 PNG（256x256）
    runtime_src = macos_icon if sys.platform == "darwin" else win_icon
    runtime_src.resize((256, 256), Image.Resampling.LANCZOS).save(
        ASSETS_DIR / "icon_app.png", format="PNG", optimize=True
    )

    print(f"Icons generated in {ASSETS_DIR} (source: {'master' if MASTER_ICON.is_file() else 'fallback'})")


if __name__ == "__main__":
    main()
