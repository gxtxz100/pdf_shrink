#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF Shrink — 轻量 PDF 压缩工具
支持命令行与图形界面，支持拖入文件/文件夹，在体积与清晰度之间可调。

Copyright © 2026 唐学智 版权所有
"""

from __future__ import annotations

import argparse
import ctypes
import ctypes.util
import io
import json
import os
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import traceback
from dataclasses import dataclass, fields, replace
from pathlib import Path
from typing import Callable, Iterable, Optional

try:
    import pymupdf
except ImportError:
    print("缺少依赖 pymupdf，请先执行: pip install -r requirements.txt")
    sys.exit(1)

try:
    from PIL import Image
except ImportError:
    print("缺少依赖 Pillow，请先执行: pip install -r requirements.txt")
    sys.exit(1)


APP_NAME = "PDF Shrink"
APP_VERSION = "1.6.0"
APP_EDITION = "广西瀛桂律师事务所专用版"
APP_AUTHOR = "唐学智"
APP_COPYRIGHT = "Copyright © 2026 唐学智 版权所有"
PREFS_PATH = Path.home() / ".pdf_shrink_prefs.json"

IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".webp", ".tif", ".tiff", ".bmp", ".gif"}
OFFICE_EXTENSIONS = {".doc", ".docx", ".odt", ".rtf"}

# 统一列表中的条目类型
KIND_PDF = "pdf"
KIND_IMAGE = "image"
KIND_OFFICE = "office"
KIND_OTHER = "other"
KIND_LABELS = {
    KIND_PDF: "PDF",
    KIND_IMAGE: "图片",
    KIND_OFFICE: "Word",
    KIND_OTHER: "文件",
}


def path_kind(path: str | Path) -> str:
    suf = Path(path).suffix.lower()
    if suf == ".pdf":
        return KIND_PDF
    if suf in IMAGE_EXTENSIONS:
        return KIND_IMAGE
    if suf in OFFICE_EXTENSIONS:
        return KIND_OFFICE
    return KIND_OTHER

# 预设：名称 -> (jpeg质量, 目标DPI, 说明)
# none = 不压缩画质（自动切到 security 模式），避免一打开就压画质超出需求
PRESETS = {
    "none": (95, 300, "不压缩画质，适合只改密码 / 加页码 / 整理页面"),
    "extreme": (35, 96, "极致压缩，适合仅需可读的存档"),
    "high": (55, 120, "高压缩，日常分享够用"),
    "balanced": (72, 150, "平衡（推荐），清晰度与体积兼顾"),
    "quality": (85, 200, "高质量，适合打印预览"),
    "print": (92, 300, "印刷级，尽量保留细节"),
}

PRESET_LABELS = {
    "none": "不压缩",
    "extreme": "极致压缩",
    "high": "高压缩",
    "balanced": "平衡（推荐）",
    "quality": "高质量",
    "print": "印刷级",
}

# 输出安全策略
SECURITY_REMOVE = "remove"  # 移除打开密码与权限限制
SECURITY_KEEP = "keep"  # 尽量保留原加密状态
SECURITY_SET = "set"  # 为输出设置新的打开密码

SECURITY_LABELS = {
    SECURITY_REMOVE: "移除密码与权限限制",
    SECURITY_KEEP: "保留原文件密码",
    SECURITY_SET: "设置新密码",
}

OUT_DIR_PLACEHOLDER = "留空则默认输出到源文件所在目录"

# 判断是否拥有打印/修改/复制/批注等核心权限
_CORE_PERMISSIONS = (
    pymupdf.PDF_PERM_PRINT
    | pymupdf.PDF_PERM_MODIFY
    | pymupdf.PDF_PERM_COPY
    | pymupdf.PDF_PERM_ANNOTATE
)


@dataclass
class CompressOptions:
    quality: int = 72
    dpi: int = 150
    mode: str = "smart"  # smart | rebuild | security
    grayscale: bool = False
    remove_metadata: bool = True
    page_from: Optional[int] = None  # 1-based inclusive
    page_to: Optional[int] = None
    password: str = ""  # 打开加密原 PDF 的密码（非输出密码）
    security: str = SECURITY_REMOVE  # remove | keep | set
    new_password: str = ""  # security=set 时的输出打开密码
    allow_print: bool = True  # security=set 时是否允许打印
    allow_copy: bool = True  # security=set 时是否允许复制
    target_size_mb: Optional[float] = None  # 目标体积（MB），自动尝试更强压缩
    overwrite: bool = False  # 用结果覆盖原文件
    backup: bool = True  # 覆盖前备份为 .bak
    remove_blank_pages: bool = False
    rotate: int = 0  # 0/90/180/270，对选定页追加旋转
    header_text: str = ""  # 支持 {page} {total} {name}
    footer_text: str = ""
    add_page_numbers: bool = False  # 等价于 footer_text="{page}/{total}"


@dataclass
class PdfSecurityInfo:
    needs_password: bool = False
    has_encryption: bool = False
    has_restrictions: bool = False
    label: str = ""  # "", "需密码", "权限限制"


@dataclass
class CompressResult:
    input_path: Path
    output_path: Path
    pages: int
    original_size: int
    compressed_size: int
    skipped: bool = False
    message: str = ""
    security_note: str = ""

    @property
    def ratio(self) -> float:
        if self.original_size <= 0:
            return 0.0
        return 1.0 - (self.compressed_size / self.original_size)

    @property
    def saved(self) -> int:
        return max(0, self.original_size - self.compressed_size)


def human_size(num: int) -> str:
    units = ["B", "KB", "MB", "GB"]
    size = float(num)
    for unit in units:
        if size < 1024 or unit == units[-1]:
            if unit == "B":
                return f"{int(size)} {unit}"
            return f"{size:.2f} {unit}"
        size /= 1024
    return f"{num} B"


def apply_preset(name: str) -> tuple[int, int]:
    if name not in PRESETS:
        raise ValueError(f"未知预设: {name}，可选: {', '.join(PRESETS)}")
    quality, dpi, _ = PRESETS[name]
    return quality, dpi


class PasswordRequiredError(ValueError):
    """源 PDF 需要打开密码，但当前密码为空或错误。"""

    def __init__(self, path: Path, wrong_password: bool = False):
        self.path = Path(path)
        self.wrong_password = wrong_password
        if wrong_password:
            msg = f"密码不正确: {self.path.name}"
        else:
            msg = f"PDF 已加密，请提供打开密码: {self.path.name}"
        super().__init__(msg)


def _has_full_permissions(permissions: int) -> bool:
    return (permissions & _CORE_PERMISSIONS) == _CORE_PERMISSIONS


def _open_doc(path: Path, password: str = "") -> pymupdf.Document:
    doc = pymupdf.open(path)
    if doc.needs_pass:
        if not password:
            doc.close()
            raise PasswordRequiredError(path, wrong_password=False)
        auth = doc.authenticate(password)
        if not auth:
            doc.close()
            raise PasswordRequiredError(path, wrong_password=True)
    return doc


def inspect_pdf_security(path: str | Path, password: str = "") -> PdfSecurityInfo:
    """快速检测 PDF 是否需要打开密码、是否有加密/权限限制（不抛异常）。"""
    path = Path(path)
    try:
        doc = pymupdf.open(path)
    except Exception:
        return PdfSecurityInfo()

    try:
        if doc.needs_pass:
            if password and doc.authenticate(password):
                restricted = not _has_full_permissions(doc.permissions)
                return PdfSecurityInfo(
                    needs_password=True,
                    has_encryption=True,
                    has_restrictions=restricted,
                    label="需密码",
                )
            return PdfSecurityInfo(
                needs_password=True,
                has_encryption=True,
                has_restrictions=False,
                label="需密码",
            )

        enc = (doc.metadata or {}).get("encryption")
        has_enc = bool(enc)
        restricted = has_enc and not _has_full_permissions(doc.permissions)
        if restricted:
            return PdfSecurityInfo(
                needs_password=False,
                has_encryption=True,
                has_restrictions=True,
                label="权限限制",
            )
        if has_enc:
            return PdfSecurityInfo(
                needs_password=False,
                has_encryption=True,
                has_restrictions=False,
                label="已加密",
            )
        return PdfSecurityInfo()
    except Exception:
        return PdfSecurityInfo()
    finally:
        doc.close()


def _page_range(doc: pymupdf.Document, options: CompressOptions) -> range:
    total = doc.page_count
    start = (options.page_from or 1) - 1
    end = options.page_to or total
    start = max(0, min(start, total - 1))
    end = max(start + 1, min(end, total))
    return range(start, end)


def _page_range_changed(doc: pymupdf.Document, options: CompressOptions) -> bool:
    pages = list(_page_range(doc, options))
    return len(pages) != doc.page_count


def _set_permissions_flags(allow_print: bool, allow_copy: bool) -> int:
    perms = (
        pymupdf.PDF_PERM_ACCESSIBILITY
        | pymupdf.PDF_PERM_ANNOTATE
        | pymupdf.PDF_PERM_FORM
        | pymupdf.PDF_PERM_ASSEMBLE
        | pymupdf.PDF_PERM_MODIFY
    )
    if allow_print:
        perms |= pymupdf.PDF_PERM_PRINT | pymupdf.PDF_PERM_PRINT_HQ
    if allow_copy:
        perms |= pymupdf.PDF_PERM_COPY
    return perms


def _save_encryption_kwargs(
    options: CompressOptions,
    *,
    source_had_encryption: bool,
    can_keep_inplace: bool,
    open_password: str,
) -> tuple[dict, str]:
    """
    返回 (save 关键字参数, 安全处理说明)。
    can_keep_inplace=True 表示正在对原文档就地保存，可用 PDF_ENCRYPT_KEEP。
    """
    security = options.security or SECURITY_REMOVE

    if security == SECURITY_SET:
        new_pw = options.new_password or ""
        if not new_pw:
            raise ValueError("已选择「设置新密码」，但未填写输出密码")
        perms = _set_permissions_flags(options.allow_print, options.allow_copy)
        # owner 必须与 user 不同，否则用打开密码认证后会获得全部权限，
        # 「允许打印/复制」勾选将形同虚设。
        owner_pw = new_pw + "\x1fpdfshrink-owner"
        note = "已为输出文件设置打开密码（AES-256）"
        if not options.allow_print or not options.allow_copy:
            denied = []
            if not options.allow_print:
                denied.append("打印")
            if not options.allow_copy:
                denied.append("复制")
            note += f"（已限制：{'/'.join(denied)}）"
        return (
            {
                "encryption": pymupdf.PDF_ENCRYPT_AES_256,
                "user_pw": new_pw,
                "owner_pw": owner_pw,
                "permissions": perms,
            },
            note,
        )

    if security == SECURITY_KEEP:
        if can_keep_inplace and source_had_encryption:
            return (
                {"encryption": pymupdf.PDF_ENCRYPT_KEEP},
                "已保留原文件加密状态",
            )
        if open_password:
            # 重建/拷贝页面后无法使用 KEEP，用已知打开密码重新加密
            return (
                {
                    "encryption": pymupdf.PDF_ENCRYPT_AES_256,
                    "user_pw": open_password,
                    "owner_pw": open_password,
                    "permissions": _set_permissions_flags(True, True),
                },
                "已用原打开密码重新加密输出（重建模式下无法原样保留权限密码）",
            )
        if source_had_encryption:
            return (
                {"encryption": pymupdf.PDF_ENCRYPT_NONE},
                "原文件仅有权限限制且无打开密码，重建后无法保留限制，已输出无限制文件",
            )
        return ({"encryption": pymupdf.PDF_ENCRYPT_NONE}, "原文件无加密，输出保持无密码")

    # remove
    if source_had_encryption:
        return (
            {"encryption": pymupdf.PDF_ENCRYPT_NONE},
            "已移除打开密码与权限限制",
        )
    return ({"encryption": pymupdf.PDF_ENCRYPT_NONE}, "原文件无加密")


def _pil_to_jpeg_bytes(img: Image.Image, quality: int, grayscale: bool) -> bytes:
    if grayscale:
        img = img.convert("L")
    elif img.mode not in ("RGB", "L"):
        img = img.convert("RGB")
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=quality, optimize=True)
    return buf.getvalue()


def _downsample_size(
    width: int,
    height: int,
    dpi: int,
    page_width_inch: float,
    page_height_inch: float,
) -> tuple[int, int]:
    """按目标 DPI 估算图像最大像素尺寸。"""
    target_w = max(1, int(page_width_inch * dpi))
    target_h = max(1, int(page_height_inch * dpi))
    if width <= target_w and height <= target_h:
        return width, height
    scale = min(target_w / width, target_h / height)
    return max(1, int(width * scale)), max(1, int(height * scale))


def _compress_images_on_page(page: pymupdf.Page, options: CompressOptions) -> int:
    """就地压缩页面中的图像，返回替换次数。"""
    replaced = 0
    seen: set[int] = set()
    rect = page.rect
    page_w_in = rect.width / 72.0
    page_h_in = rect.height / 72.0

    for info in page.get_images(full=True):
        xref = info[0]
        if xref in seen:
            continue
        seen.add(xref)

        try:
            pix = pymupdf.Pixmap(page.parent, xref)
        except Exception:
            continue

        try:
            if pix.n - pix.alpha > 3:  # CMYK 等
                pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
            if pix.alpha:
                pix = pymupdf.Pixmap(pix, 0)  # 去 alpha

            mode = "RGB" if pix.n >= 3 else "L"
            img = Image.frombytes(mode, (pix.width, pix.height), pix.samples)
            new_w, new_h = _downsample_size(
                pix.width, pix.height, options.dpi, page_w_in, page_h_in
            )
            if (new_w, new_h) != (pix.width, pix.height):
                img = img.resize((new_w, new_h), Image.Resampling.LANCZOS)

            jpeg_bytes = _pil_to_jpeg_bytes(img, options.quality, options.grayscale)
            try:
                old_size = len(page.parent.xref_stream_raw(xref) or b"")
            except Exception:
                old_size = len(jpeg_bytes) + 1

            if len(jpeg_bytes) < old_size or options.grayscale:
                # replace_image 会正确更新 /Filter 等字典项
                page.replace_image(xref, stream=jpeg_bytes)
                replaced += 1
        except Exception:
            continue
        finally:
            pix = None
    return replaced


def _rebuild_from_pages(
    doc: pymupdf.Document,
    options: CompressOptions,
    progress: Optional[Callable[[float, str], None]],
) -> pymupdf.Document:
    """将页面栅格化后重建 PDF（适合扫描件）。"""
    out = pymupdf.open()
    pages = list(_page_range(doc, options))
    total = len(pages)
    zoom = options.dpi / 72.0
    matrix = pymupdf.Matrix(zoom, zoom)

    for i, page_no in enumerate(pages):
        page = doc[page_no]
        pix = page.get_pixmap(matrix=matrix, alpha=False)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        jpeg_bytes = _pil_to_jpeg_bytes(img, options.quality, options.grayscale)

        # 页面物理尺寸保持原样
        new_page = out.new_page(width=page.rect.width, height=page.rect.height)
        new_page.insert_image(new_page.rect, stream=jpeg_bytes)

        if progress:
            progress((i + 1) / total, f"重绘页面 {i + 1}/{total}")

    return out


def _strip_metadata(doc: pymupdf.Document) -> None:
    doc.set_metadata({})
    try:
        doc.del_xml_metadata()
    except Exception:
        pass


def _is_blank_page(page: pymupdf.Page, white_ratio: float = 0.995) -> bool:
    """粗略判断空白页：无文字且低分辨率灰度图近白像素占比过高则视为空白。"""
    try:
        text = (page.get_text("text") or "").strip()
        if text:
            return False
        pix = page.get_pixmap(matrix=pymupdf.Matrix(0.25, 0.25), colorspace=pymupdf.csGRAY)
        samples = pix.samples
        if not samples:
            return True
        near_white = sum(1 for b in samples if b >= 250)
        return (near_white / len(samples)) >= white_ratio
    except Exception:
        return False


def _format_label(template: str, page_no: int, total: int, doc_name: str) -> str:
    return (
        (template or "")
        .replace("{page}", str(page_no))
        .replace("{total}", str(total))
        .replace("{name}", doc_name)
    )


# 可嵌入的系统中文字体（按体积/兼容性优先）。
# 注意：MuPDF 内置 china-ss 不会把字形嵌入文件，macOS 预览等阅读器常显示为空白。
_CJK_FONT_CANDIDATES = [
    # macOS
    "/System/Library/Fonts/Supplemental/Songti.ttc",
    "/System/Library/Fonts/STHeiti Light.ttc",
    "/System/Library/Fonts/PingFang.ttc",
    "/Library/Fonts/Arial Unicode.ttf",
    "/System/Library/Fonts/Supplemental/Arial Unicode.ttf",
    # Windows
    "C:/Windows/Fonts/msyh.ttc",
    "C:/Windows/Fonts/msyh.ttf",
    "C:/Windows/Fonts/simhei.ttf",
    "C:/Windows/Fonts/simsun.ttc",
    "C:/Windows/Fonts/simsun.ttf",
    # Linux
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc",
    "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
    "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
]


def _find_cjk_fontfile() -> Optional[str]:
    for path in _CJK_FONT_CANDIDATES:
        if Path(path).is_file():
            return path
    return None


def _insert_label_textbox(
    page: pymupdf.Page,
    box: pymupdf.Rect,
    text: str,
    *,
    fontfile: Optional[str],
    fontname: str,
) -> bool:
    """在指定区域居中写入页眉/页脚；优先嵌入真实中文字体。"""
    if not text:
        return False
    color = (0.15, 0.15, 0.15)

    def _try(fontsize: float, **kwargs) -> bool:
        try:
            rc = page.insert_textbox(
                box,
                text,
                fontsize=fontsize,
                color=color,
                align=pymupdf.TEXT_ALIGN_CENTER,
                overlay=True,
                **kwargs,
            )
            return rc >= 0
        except Exception:
            return False

    # 1) 嵌入系统字体（可被预览.app / Adobe / 浏览器正常显示）
    if fontfile:
        for fontsize in (11, 10, 9, 8):
            if _try(fontsize, fontfile=fontfile, fontname=fontname):
                return True

    # 2) 回退内置 CJK（不嵌入字形，部分阅读器可能空白，仅作兜底）
    for fontsize in (11, 10, 9, 8):
        if _try(fontsize, fontname="china-ss"):
            return True
        if _try(fontsize, fontname="china-s"):
            return True

    # 3) 最后兜底
    return _try(9)


def _draw_label_band(page: pymupdf.Page, band_rect: pymupdf.Rect) -> None:
    """先铺白底再写字，避免扫描件深色背景把页眉页脚「吃掉」。"""
    try:
        page.draw_rect(
            band_rect,
            color=(0.75, 0.75, 0.75),
            fill=(1, 1, 1),
            width=0.4,
            overlay=True,
        )
    except Exception:
        pass


def _apply_header_footer(
    doc: pymupdf.Document,
    header: str = "",
    footer: str = "",
    doc_name: str = "",
) -> int:
    """写入页眉页脚，返回成功写入的次数。写入后调用方应 subset_fonts。"""
    total = doc.page_count
    fontfile = _find_cjk_fontfile()
    fontname = "pdfshrink-cjk"
    wrote = 0
    for i in range(total):
        page = doc[i]
        # 使用可见区域（已考虑 CropBox）
        rect = page.rect
        band = min(40, max(28, rect.height * 0.05))
        text_margin_x = min(40, max(16, rect.width * 0.04))

        if header:
            text = _format_label(header, i + 1, total, doc_name)
            band_rect = pymupdf.Rect(0, 0, rect.width, band)
            text_box = pymupdf.Rect(
                text_margin_x,
                4,
                rect.width - text_margin_x,
                band - 3,
            )
            _draw_label_band(page, band_rect)
            if _insert_label_textbox(
                page, text_box, text, fontfile=fontfile, fontname=fontname
            ):
                wrote += 1

        if footer:
            text = _format_label(footer, i + 1, total, doc_name)
            band_rect = pymupdf.Rect(0, rect.height - band, rect.width, rect.height)
            text_box = pymupdf.Rect(
                text_margin_x,
                rect.height - band + 3,
                rect.width - text_margin_x,
                rect.height - 4,
            )
            _draw_label_band(page, band_rect)
            if _insert_label_textbox(
                page, text_box, text, fontfile=fontfile, fontname=fontname
            ):
                wrote += 1
    return wrote


def _subset_fonts_safe(doc: pymupdf.Document) -> None:
    """子集化嵌入字体，避免每个 PDF 被系统字体撑到数 MB。"""
    try:
        doc.subset_fonts()
    except Exception:
        try:
            # 旧版 API 兼容
            doc.subset_fonts(verbose=False)  # type: ignore[call-arg]
        except Exception:
            pass


def _overwrite_with_backup(
    original: Path, new_file: Path, backup: bool = True
) -> Path:
    """用 new_file 覆盖 original；可选先备份为 .pdf.bak。返回最终路径（原路径）。"""
    original = original.resolve()
    new_file = new_file.resolve()
    if original == new_file:
        return original
    if backup:
        bak = original.with_name(original.name + ".bak")
        if bak.exists():
            idx = 2
            while True:
                cand = original.with_name(f"{original.name}.bak{idx}")
                if not cand.exists():
                    bak = cand
                    break
                idx += 1
        shutil.copy2(original, bak)
    shutil.move(str(new_file), str(original))
    return original


def _default_suffix(options: CompressOptions) -> str:
    page_ops = bool(
        (options.header_text or "").strip()
        or (options.footer_text or "").strip()
        or options.add_page_numbers
        or options.remove_blank_pages
        or int(options.rotate or 0)
    )
    if options.mode == "security":
        if page_ops and options.security != SECURITY_SET:
            # 整理页码场景用更直观的后缀，避免被误当成「只去密码」的 _unlocked
            return "_paged"
        if options.security == SECURITY_SET:
            return "_encrypted"
        if options.security == SECURITY_REMOVE:
            return "_unlocked"
        return "_secured"
    if page_ops:
        return "_compressed_paged"
    return "_compressed"


def compress_pdf(
    input_path: str | Path,
    output_path: str | Path | None = None,
    options: Optional[CompressOptions] = None,
    progress: Optional[Callable[[float, str], None]] = None,
) -> CompressResult:
    """压缩单个 PDF。未指定 output_path 时默认输出到源文件所在目录。"""
    options = options or CompressOptions()
    if options.security not in (SECURITY_REMOVE, SECURITY_KEEP, SECURITY_SET):
        raise ValueError(f"未知安全策略: {options.security}")
    if options.mode not in ("smart", "rebuild", "security"):
        raise ValueError(f"未知模式: {options.mode}")
    if options.security == SECURITY_SET and not options.new_password:
        raise ValueError("已选择「设置新密码」，但未填写输出密码")

    input_path = Path(input_path).expanduser().resolve()
    if not input_path.is_file():
        raise FileNotFoundError(f"找不到文件: {input_path}")
    if input_path.suffix.lower() != ".pdf":
        raise ValueError(f"不是 PDF 文件: {input_path}")

    if output_path is None:
        output_path = input_path.with_name(
            f"{input_path.stem}{_default_suffix(options)}.pdf"
        )
    else:
        output_path = Path(output_path).expanduser().resolve()

    output_path.parent.mkdir(parents=True, exist_ok=True)
    original_size = input_path.stat().st_size
    open_password = options.password or ""

    if progress:
        progress(0.02, "打开文档…")

    src = _open_doc(input_path, open_password)
    out_doc: Optional[pymupdf.Document] = None
    close_out_separately = False
    try:
        # 认证后才能可靠读取 encryption / permissions
        meta_enc = (src.metadata or {}).get("encryption")
        source_had_encryption = bool(meta_enc) or bool(src.needs_pass)
        source_had_restrictions = source_had_encryption and not _has_full_permissions(
            src.permissions
        )
        page_count_before = src.page_count
        range_changed = _page_range_changed(src, options)
        rotate_deg = int(options.rotate or 0) % 360
        if rotate_deg not in (0, 90, 180, 270):
            raise ValueError("旋转角度仅支持 0 / 90 / 180 / 270")

        footer = options.footer_text or ""
        if options.add_page_numbers and not footer:
            footer = "{page}/{total}"
        header = options.header_text or ""
        want_labels = bool(header or footer)

        # 是否必须写出新文件（即使体积未变小也不能回退复制原文件）
        must_rewrite = (
            options.mode == "security"
            or options.mode == "rebuild"
            or options.grayscale
            or range_changed
            or options.security == SECURITY_SET
            or options.remove_blank_pages
            or rotate_deg != 0
            or want_labels
            or bool(options.target_size_mb)
            or options.overwrite
            or (
                options.security == SECURITY_REMOVE
                and (source_had_encryption or source_had_restrictions)
            )
        )

        inplace = False  # 是否对 src 就地修改后保存（可完美 KEEP）

        if options.mode == "rebuild":
            if progress:
                progress(0.05, "栅格化重建…")
            out_doc = _rebuild_from_pages(src, options, progress)
            close_out_separately = True
        elif options.mode == "security":
            if progress:
                progress(0.05, "处理密码/权限…")
            if range_changed:
                pages = list(_page_range(src, options))
                src.select(pages)
            out_doc = src
            inplace = True
            if progress:
                progress(0.70, "准备写入…")
        else:
            # smart：就地压缩图像，保留书签/目录，并支持 ENCRYPT_KEEP
            if progress:
                progress(0.05, "智能压缩图像…")
            if range_changed:
                pages = list(_page_range(src, options))
                src.select(pages)
            out_doc = src
            inplace = True
            total = out_doc.page_count
            for i in range(total):
                _compress_images_on_page(out_doc[i], options)
                if progress:
                    progress(
                        0.05 + 0.55 * (i + 1) / max(total, 1),
                        f"压缩页面 {i + 1}/{total}",
                    )

        assert out_doc is not None

        # 去空白页（在压缩后的文档上执行，避免空白页仍占体积）
        if options.remove_blank_pages:
            if progress:
                progress(0.62, "去除空白页…")
            kept = [
                i
                for i in range(out_doc.page_count)
                if not _is_blank_page(out_doc[i])
            ]
            if not kept:
                raise ValueError("去除空白页后没有剩余页面")
            if len(kept) != out_doc.page_count:
                out_doc.select(kept)
                # select 后若仍是 src，KEEP 仍可用
            must_rewrite = True

        if rotate_deg:
            if progress:
                progress(0.68, f"旋转页面 {rotate_deg}°…")
            for i in range(out_doc.page_count):
                page = out_doc[i]
                page.set_rotation((page.rotation + rotate_deg) % 360)
            must_rewrite = True

        label_note = ""
        if want_labels:
            if progress:
                progress(0.75, "添加页眉/页脚…")
            wrote = _apply_header_footer(
                out_doc,
                header=header,
                footer=footer,
                doc_name=input_path.stem,
            )
            _subset_fonts_safe(out_doc)
            if wrote <= 0:
                raise RuntimeError(
                    "页眉/页脚写入失败：本机未找到可用中文字体。"
                    "请安装「宋体/黑体/微软雅黑」或 Noto CJK 后重试。"
                )
            label_note = f"已添加页眉/页脚（{wrote} 处）"
            # 标注会改内容；若需 KEEP 仍可就地保存
            must_rewrite = True

        if options.remove_metadata:
            _strip_metadata(out_doc)

        enc_kwargs, security_note = _save_encryption_kwargs(
            options,
            source_had_encryption=source_had_encryption,
            can_keep_inplace=inplace,
            open_password=open_password,
        )

        pages_written = out_doc.page_count
        tmp_path = output_path.with_suffix(output_path.suffix + ".tmp")
        if progress:
            progress(0.92, "写入文件…")

        out_doc.save(
            tmp_path.as_posix(),
            garbage=4,
            deflate=True,
            clean=True,
            pretty=False,
            **enc_kwargs,
        )
        if close_out_separately:
            out_doc.close()
            out_doc = None

        compressed_size = tmp_path.stat().st_size
        can_skip_copy = (
            compressed_size >= original_size
            and options.mode == "smart"
            and not must_rewrite
        )
        if can_skip_copy:
            tmp_path.unlink(missing_ok=True)
            if input_path.resolve() != output_path.resolve():
                shutil.copy2(input_path, output_path)
            if progress:
                progress(1.0, "已跳过（压缩后未变小）")
            return CompressResult(
                input_path=input_path,
                output_path=output_path
                if input_path.resolve() != output_path.resolve()
                else input_path,
                pages=page_count_before,
                original_size=original_size,
                compressed_size=original_size,
                skipped=True,
                message="压缩后体积未减小，已保留原文件内容",
                security_note="已原样保留（含原加密状态）",
            )

        tmp_path.replace(output_path)

        final_path = output_path
        extra_notes: list[str] = []
        if security_note:
            extra_notes.append(security_note)
        if label_note:
            extra_notes.append(label_note)

        if options.overwrite:
            final_path = _overwrite_with_backup(
                input_path, output_path, backup=options.backup
            )
            extra_notes.append(
                "已覆盖原文件" + ("（已备份 .bak）" if options.backup else "")
            )

        if progress:
            progress(1.0, "完成")

        msg = "安全处理完成" if options.mode == "security" else "压缩成功"
        return CompressResult(
            input_path=input_path,
            output_path=final_path,
            pages=pages_written,
            original_size=original_size,
            compressed_size=final_path.stat().st_size,
            message=msg,
            security_note="；".join(extra_notes),
        )
    finally:
        if close_out_separately and out_doc is not None:
            try:
                out_doc.close()
            except Exception:
                pass
        src.close()


def collect_pdfs(paths: Iterable[str | Path], recursive: bool = False) -> list[Path]:
    """收集路径列表中的所有 PDF 文件（大小写不敏感，跳过隐藏的 ._ 文件）。"""
    files: list[Path] = []
    for p in paths:
        path = Path(p).expanduser().resolve()
        if path.is_file() and path.suffix.lower() == ".pdf" and not path.name.startswith("._"):
            files.append(path)
        elif path.is_dir():
            iterator = path.rglob("*") if recursive else path.iterdir()
            matched = sorted(
                item
                for item in iterator
                if item.is_file()
                and item.suffix.lower() == ".pdf"
                and not item.name.startswith("._")
            )
            files.extend(matched)

    seen = set()
    unique: list[Path] = []
    for f in files:
        key = f.resolve()
        if key not in seen:
            seen.add(key)
            unique.append(f)
    return unique


def _strip_known_suffixes(stem: str) -> str:
    """去掉已有的工具后缀，避免出现 *_paged_paged.pdf。"""
    known = (
        "_compressed_paged",
        "_compressed",
        "_unlocked",
        "_encrypted",
        "_secured",
        "_paged",
    )
    changed = True
    while changed:
        changed = False
        for s in known:
            if stem.endswith(s):
                stem = stem[: -len(s)]
                changed = True
                break
    return stem or "output"


def default_output_for(
    input_path: Path,
    output_dir: Optional[Path],
    suffix: str = "_compressed",
    used_outputs: Optional[set[Path]] = None,
) -> Path:
    """计算输出路径：output_dir 为 None 时默认输出到源文件所在目录。"""
    if output_dir:
        output_dir = output_dir.expanduser().resolve()
        output_dir.mkdir(parents=True, exist_ok=True)
        base_dir = output_dir
    else:
        base_dir = input_path.parent

    stem = _strip_known_suffixes(input_path.stem)
    candidate = base_dir / f"{stem}{suffix}.pdf"
    if used_outputs is not None:
        idx = 2
        while candidate.resolve() in used_outputs:
            candidate = base_dir / f"{stem}{suffix}_{idx}.pdf"
            idx += 1
        used_outputs.add(candidate.resolve())
    return candidate


def load_prefs() -> dict:
    try:
        if PREFS_PATH.is_file():
            data = json.loads(PREFS_PATH.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                # 密码永不落盘
                data.pop("password", None)
                data.pop("new_password", None)
                data.pop("open_password", None)
                return data
    except Exception:
        pass
    return {}


def save_prefs(data: dict) -> None:
    try:
        clean = {
            k: v
            for k, v in data.items()
            if k
            not in {
                "password",
                "new_password",
                "open_password",
                "new_password2",
            }
        }
        PREFS_PATH.write_text(
            json.dumps(clean, ensure_ascii=False, indent=2), encoding="utf-8"
        )
    except Exception:
        pass


def render_page_preview(
    path: str | Path,
    page_index: int = 0,
    password: str = "",
    max_side: int = 280,
) -> Image.Image:
    """渲染某一页为预览缩略图。"""
    path = Path(path)
    doc = _open_doc(path, password)
    try:
        if page_index < 0 or page_index >= doc.page_count:
            page_index = 0
        page = doc[page_index]
        zoom = max_side / max(page.rect.width, page.rect.height)
        zoom = max(0.15, min(zoom, 2.0))
        pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
        return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    finally:
        doc.close()


def merge_pdfs(
    input_paths: Iterable[str | Path],
    output_path: str | Path,
    password: str = "",
    passwords: Optional[dict[Path, str]] = None,
    progress: Optional[Callable[[float, str], None]] = None,
) -> Path:
    """按顺序合并多个 PDF。"""
    paths = [Path(p).expanduser().resolve() for p in input_paths]
    if len(paths) < 1:
        raise ValueError("请至少选择一个 PDF 进行合并")
    output_path = Path(output_path).expanduser().resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    passwords = passwords or {}

    out = pymupdf.open()
    try:
        total = len(paths)
        for i, path in enumerate(paths):
            if progress:
                progress(i / max(total, 1), f"合并 {path.name}")
            pw = passwords.get(path, password)
            src = _open_doc(path, pw)
            try:
                out.insert_pdf(src)
            finally:
                src.close()
        tmp = output_path.with_suffix(output_path.suffix + ".tmp")
        out.save(tmp.as_posix(), garbage=4, deflate=True, clean=True)
        tmp.replace(output_path)
        if progress:
            progress(1.0, "合并完成")
        return output_path
    finally:
        out.close()


_PAGE_TOKEN_RE = re.compile(r"^\d+(?:[-—–～~至到]\d*)?$")
_UNSAFE_FILENAME_RE = re.compile(r'[\\/:*?"<>|\n\r\t]+')


def _is_page_token(token: str) -> bool:
    return bool(token) and bool(_PAGE_TOKEN_RE.match(token.strip()))


def parse_pages_expr(expr: str, total: int) -> list[int]:
    """把「1-3, 5, 8-」解析为 1-based 页码列表（保序、去重）。"""
    if total < 1:
        raise ValueError("PDF 没有页面")
    text = (expr or "").strip()
    if not text:
        return []
    text = (
        text.replace("—", "-")
        .replace("–", "-")
        .replace("～", "-")
        .replace("~", "-")
        .replace("至", "-")
        .replace("到", "-")
    )
    pages: list[int] = []
    seen: set[int] = set()
    for raw in re.split(r"[,，、;；\s]+", text):
        raw = raw.strip()
        if not raw:
            continue
        if "-" in raw:
            left, right = raw.split("-", 1)
            if not left.strip().isdigit():
                raise ValueError(f"无法识别页码「{raw}」")
            start = int(left.strip())
            if right.strip():
                if not right.strip().isdigit():
                    raise ValueError(f"无法识别页码「{raw}」")
                end = int(right.strip())
            else:
                end = total
            if start < 1 or end < 1:
                raise ValueError("页码从 1 开始")
            if start > end:
                start, end = end, start
            if start > total:
                raise ValueError(f"起始页 {start} 超出总页数 {total}")
            end = min(end, total)
            for page in range(start, end + 1):
                if page not in seen:
                    pages.append(page)
                    seen.add(page)
            continue
        if not raw.isdigit():
            raise ValueError(f"无法识别页码「{raw}」")
        page = int(raw)
        if page < 1 or page > total:
            raise ValueError(f"第 {page} 页不存在（共 {total} 页）")
        if page not in seen:
            pages.append(page)
            seen.add(page)
    return pages


def parse_named_split_spec(spec: str, total: int) -> list[tuple[list[int], str]]:
    """
    手动拆分方案：每行（或分号）一份。
    例：
      1-8 封面
      9-15,18 证据
      16-
    """
    parts: list[tuple[list[int], str]] = []
    for raw_line in re.split(r"[\n;；]+", spec or ""):
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue
        tokens = line.split()
        page_bits: list[str] = []
        name_bits: list[str] = []
        taking_pages = True
        for tok in tokens:
            pieces = [p for p in re.split(r"[,，、]+", tok) if p]
            if taking_pages and pieces and all(_is_page_token(p) for p in pieces):
                page_bits.extend(pieces)
            else:
                taking_pages = False
                name_bits.append(tok)
        if not page_bits:
            raise ValueError(f"这一行没有页码：{line}")
        pages = parse_pages_expr(",".join(page_bits), total)
        if not pages:
            raise ValueError(f"这一行没有有效页码：{line}")
        parts.append((pages, " ".join(name_bits).strip()))
    if not parts:
        raise ValueError("请至少指定一段页码")
    return parts


def parse_split_after(spec: str, total: int) -> list[tuple[list[int], str]]:
    """在指定页之后切开，例如 8,15 → 1-8 / 9-15 / 16-末页。"""
    nums: list[int] = []
    for raw in re.split(r"[,，、;；\s]+", (spec or "").strip()):
        if not raw:
            continue
        if not raw.isdigit():
            raise ValueError(f"切开位置请填写页码数字，不能是「{raw}」")
        page = int(raw)
        if page < 1 or page > total:
            raise ValueError(f"第 {page} 页不存在（共 {total} 页）")
        nums.append(page)
    if not nums:
        raise ValueError("请填写要切开的页码，例如：8, 15")
    cuts = sorted({n for n in nums if n < total})
    if not cuts:
        raise ValueError("切开位置不能只写最后一页")
    edges = [0] + cuts + [total]
    parts: list[tuple[list[int], str]] = []
    for i in range(len(edges) - 1):
        start, end = edges[i] + 1, edges[i + 1]
        parts.append((list(range(start, end + 1)), ""))
    return parts


def add_leftover_split_part(
    parts: list[tuple[list[int], str]], total: int
) -> list[tuple[list[int], str]]:
    covered: set[int] = set()
    for pages, _name in parts:
        covered.update(pages)
    rest = [p for p in range(1, total + 1) if p not in covered]
    if rest:
        return list(parts) + [(rest, "剩余")]
    return list(parts)


def describe_pages(pages: list[int]) -> str:
    """把 [1,2,3,5,8,9] 显示成「1-3, 5, 8-9」。"""
    if not pages:
        return "（无）"
    runs: list[str] = []
    start = prev = pages[0]
    for page in pages[1:]:
        if page == prev + 1:
            prev = page
            continue
        runs.append(f"{start}-{prev}" if start != prev else str(start))
        start = prev = page
    runs.append(f"{start}-{prev}" if start != prev else str(start))
    return ", ".join(runs)


def _safe_filename_part(name: str) -> str:
    cleaned = _UNSAFE_FILENAME_RE.sub("_", name or "").strip(" ._")
    return cleaned[:40]


def _insert_selected_pages(
    dest: pymupdf.Document, src: pymupdf.Document, pages: list[int]
) -> None:
    """按 1-based 页码插入，连续页合并为一次 insert_pdf。"""
    i = 0
    while i < len(pages):
        j = i
        while j + 1 < len(pages) and pages[j + 1] == pages[j] + 1:
            j += 1
        dest.insert_pdf(src, from_page=pages[i] - 1, to_page=pages[j] - 1)
        i = j + 1


def _split_output_path(
    output_dir: Path,
    stem: str,
    pages: list[int],
    name: str,
    used: set[Path],
) -> Path:
    first, last = pages[0], pages[-1]
    contiguous = pages == list(range(first, last + 1))
    page_tag = f"p{first}-{last}" if contiguous else f"p{first}等{len(pages)}页"
    extra = f"_{_safe_filename_part(name)}" if _safe_filename_part(name) else ""
    candidate = output_dir / f"{stem}{extra}_{page_tag}.pdf"
    idx = 2
    while candidate.resolve() in used:
        candidate = output_dir / f"{stem}{extra}_{page_tag}_{idx}.pdf"
        idx += 1
    used.add(candidate.resolve())
    return candidate


def split_pdf(
    input_path: str | Path,
    output_dir: str | Path | None = None,
    *,
    password: str = "",
    pages_per_file: Optional[int] = None,
    ranges: Optional[list[tuple[int, int]]] = None,
    parts: Optional[list[tuple[list[int], str]]] = None,
    include_leftover: bool = False,
    progress: Optional[Callable[[float, str], None]] = None,
) -> list[Path]:
    """
    拆分 PDF。
    - pages_per_file: 每份 N 页
    - ranges: 显式页码范围列表（1-based inclusive），如 [(1,3), (4,10)]
    - parts: 手动方案，每项为 (1-based 页码列表, 可选文件名)
    三者必选其一。
    """
    input_path = Path(input_path).expanduser().resolve()
    if output_dir is None:
        output_dir = input_path.parent
    else:
        output_dir = Path(output_dir).expanduser().resolve()
        output_dir.mkdir(parents=True, exist_ok=True)

    src = _open_doc(input_path, password)
    outputs: list[Path] = []
    try:
        total_pages = src.page_count
        jobs: list[tuple[list[int], str]] = []
        if parts:
            jobs = [(list(pages), name or "") for pages, name in parts if pages]
        elif ranges:
            for a, b in ranges:
                start = max(1, a)
                end = min(total_pages, b)
                if start <= end:
                    jobs.append((list(range(start, end + 1)), ""))
        elif pages_per_file and pages_per_file > 0:
            n = pages_per_file
            for start in range(1, total_pages + 1, n):
                jobs.append((list(range(start, min(start + n - 1, total_pages) + 1)), ""))
        else:
            raise ValueError("请指定 pages_per_file、ranges 或手动页码方案")

        if include_leftover:
            jobs = add_leftover_split_part(jobs, total_pages)
        if not jobs:
            raise ValueError("没有可拆出的页面")

        used: set[Path] = set()
        for idx, (pages, name) in enumerate(jobs, 1):
            cleaned: list[int] = []
            seen: set[int] = set()
            for page in pages:
                if page < 1 or page > total_pages:
                    raise ValueError(f"第 {page} 页不存在（共 {total_pages} 页）")
                if page not in seen:
                    cleaned.append(page)
                    seen.add(page)
            if not cleaned:
                continue
            label = describe_pages(cleaned)
            if progress:
                progress((idx - 1) / max(len(jobs), 1), f"拆分 {label}")
            out = pymupdf.open()
            try:
                _insert_selected_pages(out, src, cleaned)
                out_path = _split_output_path(
                    output_dir, input_path.stem, cleaned, name, used
                )
                tmp = out_path.with_suffix(out_path.suffix + ".tmp")
                out.save(tmp.as_posix(), garbage=4, deflate=True, clean=True)
                tmp.replace(out_path)
                outputs.append(out_path)
            finally:
                out.close()
        if progress:
            progress(1.0, f"拆分完成（{len(outputs)} 个文件）")
        return outputs
    finally:
        src.close()


def images_to_pdf(
    image_paths: Iterable[str | Path],
    output_path: str | Path,
    progress: Optional[Callable[[float, str], None]] = None,
) -> Path:
    """将图片按顺序合成一个 PDF（每图一页，按图片像素尺寸换算点）。"""
    paths = [Path(p).expanduser().resolve() for p in image_paths]
    if not paths:
        raise ValueError("请选择至少一张图片")
    output_path = Path(output_path).expanduser().resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)

    doc = pymupdf.open()
    try:
        total = len(paths)
        for i, path in enumerate(paths):
            if progress:
                progress(i / max(total, 1), f"加入图片 {path.name}")
            if path.suffix.lower() not in IMAGE_EXTENSIONS:
                raise ValueError(f"不支持的图片格式: {path.name}")
            img = Image.open(path)
            if img.mode in ("RGBA", "P"):
                img = img.convert("RGB")
            elif img.mode != "RGB":
                img = img.convert("RGB")
            w_px, h_px = img.size
            # 假设 150 DPI 换算到 PDF 点
            w_pt = w_px * 72 / 150
            h_pt = h_px * 72 / 150
            page = doc.new_page(width=w_pt, height=h_pt)
            buf = io.BytesIO()
            img.save(buf, format="JPEG", quality=90, optimize=True)
            page.insert_image(page.rect, stream=buf.getvalue())
        tmp = output_path.with_suffix(output_path.suffix + ".tmp")
        doc.save(tmp.as_posix(), garbage=4, deflate=True)
        tmp.replace(output_path)
        if progress:
            progress(1.0, "图片转 PDF 完成")
        return output_path
    finally:
        doc.close()


def _find_libreoffice() -> Optional[str]:
    candidates = [
        "soffice",
        "libreoffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for c in candidates:
        if os.path.sep in c or c.endswith(".exe"):
            if Path(c).exists():
                return c
        else:
            found = shutil.which(c)
            if found:
                return found
    return None


def office_to_pdf(
    input_path: str | Path,
    output_path: str | Path | None = None,
    progress: Optional[Callable[[float, str], None]] = None,
) -> Path:
    """
    将 Word/ODT/RTF 转为 PDF。
    优先使用本机 LibreOffice；macOS/Windows 若装有 Microsoft Word 也可尝试自动化。
    """
    input_path = Path(input_path).expanduser().resolve()
    if input_path.suffix.lower() not in OFFICE_EXTENSIONS:
        raise ValueError(f"不支持的办公文档格式: {input_path.suffix}")
    if output_path is None:
        output_path = input_path.with_suffix(".pdf")
    else:
        output_path = Path(output_path).expanduser().resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)

    if progress:
        progress(0.05, "转换办公文档…")

    soffice = _find_libreoffice()
    if soffice:
        with tempfile.TemporaryDirectory() as td:
            cmd = [
                soffice,
                "--headless",
                "--nologo",
                "--nofirststartwizard",
                "--convert-to",
                "pdf",
                "--outdir",
                td,
                str(input_path),
            ]
            proc = subprocess.run(
                cmd, capture_output=True, text=True, timeout=180
            )
            produced = Path(td) / f"{input_path.stem}.pdf"
            if proc.returncode != 0 or not produced.exists():
                err = (proc.stderr or proc.stdout or "").strip()
                raise RuntimeError(f"LibreOffice 转换失败: {err or '未知错误'}")
            shutil.copy2(produced, output_path)
        if progress:
            progress(1.0, "转换完成")
        return output_path

    # Microsoft Word 自动化兜底
    if sys.platform == "darwin":
        script = f'''
        set inFile to POSIX file "{input_path.as_posix()}"
        set outFile to POSIX file "{output_path.as_posix()}"
        tell application "Microsoft Word"
          activate
          open inFile
          set theDoc to active document
          save as theDoc file name outFile file format format PDF
          close theDoc saving no
        end tell
        '''
        try:
            proc = subprocess.run(
                ["osascript", "-e", script],
                capture_output=True,
                text=True,
                timeout=180,
            )
            if proc.returncode == 0 and output_path.exists():
                if progress:
                    progress(1.0, "转换完成")
                return output_path
        except Exception:
            pass

    if sys.platform.startswith("win"):
        try:
            import win32com.client  # type: ignore

            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            try:
                doc = word.Documents.Open(str(input_path))
                doc.SaveAs(str(output_path), FileFormat=17)  # wdFormatPDF
                doc.Close(False)
            finally:
                word.Quit()
            if output_path.exists():
                if progress:
                    progress(1.0, "转换完成")
                return output_path
        except Exception:
            pass

    raise RuntimeError(
        "未找到可用的 Word/LibreOffice 转换方式。\n"
        "请安装 LibreOffice（推荐）或 Microsoft Word 后重试。"
    )


def compress_pdf_to_target(
    input_path: str | Path,
    output_path: str | Path | None = None,
    options: Optional[CompressOptions] = None,
    progress: Optional[Callable[[float, str], None]] = None,
) -> CompressResult:
    """按目标体积自动降档尝试压缩；达不到则返回体积最小的一次结果。"""
    options = options or CompressOptions()
    if not options.target_size_mb or options.target_size_mb <= 0:
        return compress_pdf(input_path, output_path, options, progress)

    target_bytes = int(options.target_size_mb * 1024 * 1024)
    input_path = Path(input_path).expanduser().resolve()
    if output_path is None:
        output_path = input_path.with_name(
            f"{input_path.stem}{_default_suffix(options)}.pdf"
        )
    else:
        output_path = Path(output_path).expanduser().resolve()

    ladder: list[tuple[str, int, int, str]] = []
    seen: set[tuple[int, int, str]] = set()

    def add_step(label: str, q: int, d: int, mode: str) -> None:
        key = (q, d, mode)
        if key not in seen:
            seen.add(key)
            ladder.append((label, q, d, mode))

    add_step("当前设置", options.quality, options.dpi, options.mode)
    for name in ("balanced", "high", "extreme"):
        q, d, _ = PRESETS[name]
        add_step(name, q, d, "smart")
    for name in ("high", "extreme"):
        q, d, _ = PRESETS[name]
        add_step(f"{name}+rebuild", q, d, "rebuild")

    best: Optional[CompressResult] = None
    best_tmp: Optional[Path] = None
    work_dir = Path(tempfile.mkdtemp(prefix="pdf_shrink_target_"))
    try:
        total = len(ladder)
        for i, (label, q, d, mode) in enumerate(ladder):
            if options.mode == "security":
                # 仅处理密码时不做体积阶梯
                break
            trial_opts = CompressOptions(**{
                f.name: getattr(options, f.name) for f in fields(options)
            })
            trial_opts.quality = q
            trial_opts.dpi = d
            trial_opts.mode = mode
            trial_opts.target_size_mb = None  # 避免递归
            trial_opts.overwrite = False
            trial_out = work_dir / f"trial_{i}.pdf"

            def _p(ratio: float, msg: str, index=i, name=label) -> None:
                if progress:
                    overall = (index + ratio) / total
                    progress(overall, f"目标体积尝试 [{name}] {msg}")

            result = compress_pdf(input_path, trial_out, trial_opts, progress=_p)
            if best is None or result.compressed_size < best.compressed_size:
                if best_tmp and best_tmp.exists():
                    best_tmp.unlink(missing_ok=True)
                keep = work_dir / f"best_{i}.pdf"
                if trial_out.exists():
                    trial_out.replace(keep)
                    best_tmp = keep
                    best = CompressResult(
                        input_path=result.input_path,
                        output_path=keep,
                        pages=result.pages,
                        original_size=result.original_size,
                        compressed_size=result.compressed_size,
                        skipped=result.skipped,
                        message=result.message,
                        security_note=result.security_note,
                    )
            elif trial_out.exists():
                trial_out.unlink(missing_ok=True)

            if best and best.compressed_size <= target_bytes:
                break

        if best is None or best_tmp is None or not best_tmp.exists():
            # 回退普通压缩
            return compress_pdf(input_path, output_path, options, progress)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(best_tmp, output_path)
        final_path = output_path
        note = best.security_note or ""
        if best.compressed_size <= target_bytes:
            msg = f"已压到目标体积 ≤ {options.target_size_mb:g} MB"
        else:
            msg = (
                f"未能压到 ≤ {options.target_size_mb:g} MB，"
                f"已输出最小结果 {human_size(best.compressed_size)}"
            )
            note = (note + "；" if note else "") + "未达目标体积"

        if options.overwrite:
            final_path = _overwrite_with_backup(
                input_path, output_path, backup=options.backup
            )
            note = (note + "；" if note else "") + (
                "已覆盖原文件" + ("（已备份 .bak）" if options.backup else "")
            )

        if progress:
            progress(1.0, msg)

        return CompressResult(
            input_path=input_path,
            output_path=final_path,
            pages=best.pages,
            original_size=best.original_size,
            compressed_size=final_path.stat().st_size,
            skipped=False,
            message=msg,
            security_note=note,
        )
    finally:
        shutil.rmtree(work_dir, ignore_errors=True)


def collect_convertible(
    paths: Iterable[str | Path], recursive: bool = False
) -> tuple[list[Path], list[Path]]:
    """收集图片与办公文档，返回 (images, office_docs)。"""
    images: list[Path] = []
    office: list[Path] = []
    for p in paths:
        path = Path(p).expanduser().resolve()
        candidates: list[Path] = []
        if path.is_file():
            candidates = [path]
        elif path.is_dir():
            it = path.rglob("*") if recursive else path.iterdir()
            candidates = [x for x in it if x.is_file()]
        for item in candidates:
            if item.name.startswith("._"):
                continue
            suf = item.suffix.lower()
            if suf in IMAGE_EXTENSIONS:
                images.append(item)
            elif suf in OFFICE_EXTENSIONS:
                office.append(item)
    # 去重保序
    def uniq(items: list[Path]) -> list[Path]:
        seen = set()
        out: list[Path] = []
        for x in items:
            k = x.resolve()
            if k not in seen:
                seen.add(k)
                out.append(x)
        return out

    return uniq(images), uniq(office)


def _open_in_file_manager(path: Path) -> None:
    target = path if path.is_dir() else path.parent
    if not target.exists():
        return
    try:
        if sys.platform == "darwin":
            subprocess.Popen(["open", str(target)])
        elif sys.platform.startswith("win"):
            os.startfile(str(target))  # type: ignore[attr-defined]
        else:
            subprocess.Popen(["xdg-open", str(target)])
    except Exception:
        pass


def _reveal_in_file_manager(path: Path) -> None:
    """在文件管理器中选中并显示该文件（macOS: open -R；Windows: explorer /select）。"""
    path = Path(path)
    if not path.exists():
        if path.parent.exists():
            _open_in_file_manager(path.parent)
        return
    try:
        if sys.platform == "darwin":
            subprocess.Popen(["open", "-R", str(path)])
        elif sys.platform.startswith("win"):
            subprocess.Popen(["explorer", "/select,", str(path)])
        else:
            _open_in_file_manager(path if path.is_dir() else path.parent)
    except Exception:
        pass


def estimate_pdf_is_scan(
    path: str | Path, password: str = "", sample_pages: int = 3
) -> bool:
    """
    粗判是否像扫描件：抽样页几乎无文字且有图/整页图像感。
    无法打开或需密码且当前密码不对时返回 False（不误判）。
    """
    path = Path(path)
    try:
        doc = _open_doc(path, password)
    except Exception:
        return False
    try:
        if doc.page_count <= 0:
            return False
        n = min(doc.page_count, max(1, sample_pages))
        votes = 0
        for i in range(n):
            page = doc.load_page(i)
            text = (page.get_text("text") or "").strip()
            # 去掉空白后仍很少字，且有嵌入图 → 更像扫描/拍照页
            text_len = len(re.sub(r"\s+", "", text))
            try:
                img_n = len(page.get_images(full=True))
            except Exception:
                img_n = 0
            if text_len < 30 and img_n >= 1:
                votes += 1
            elif text_len < 8:
                votes += 1
        return votes >= max(1, (n + 1) // 2)
    except Exception:
        return False
    finally:
        doc.close()


# 手动拆分：诉讼常用命名模板（页码需按实际卷宗改）
DOCKET_SPLIT_TEMPLATES: dict[str, str] = {
    "诉讼卷宗": (
        "1-1 封面\n"
        "2-5 起诉状\n"
        "6-20 证据\n"
        "21-22 授权委托书\n"
        "23- 其他材料\n"
    ),
    "证据分册": (
        "1-3 证据1\n"
        "4-8 证据2\n"
        "9-12 证据3\n"
        "13- 证据4\n"
    ),
    "申请执行": (
        "1-1 封面\n"
        "2-4 申请执行书\n"
        "5-10 生效法律文书\n"
        "11- 证据材料\n"
    ),
}


def normalize_recent_dirs(raw: object, limit: int = 5) -> list[str]:
    if not isinstance(raw, list):
        return []
    out: list[str] = []
    seen: set[str] = set()
    for item in raw:
        s = str(item or "").strip()
        if not s or s in seen:
            continue
        seen.add(s)
        out.append(s)
        if len(out) >= limit:
            break
    return out


# ---------------------------------------------------------------------------
# macOS 原生拖放支持（零额外依赖，直接挂接 AppKit TKContentView）
# ---------------------------------------------------------------------------

_MACOS_DND_INSTALLED = False
_MACOS_DND_HANDLERS: dict[int, dict[str, Callable]] = {}
_MACOS_DND_KEEPALIVE: list[object] = []


def _install_macos_dnd(
    root,
    on_drop: Callable[[list[str]], None],
    on_drag_enter: Optional[Callable[[], None]] = None,
    on_drag_leave: Optional[Callable[[], None]] = None,
) -> bool:
    """为 macOS Tkinter 窗口注册原生文件/文件夹拖放支持。"""
    global _MACOS_DND_INSTALLED
    if sys.platform != "darwin":
        return False

    try:
        objc_path = ctypes.util.find_library("objc") or "/usr/lib/libobjc.A.dylib"
        appkit_path = (
            ctypes.util.find_library("AppKit")
            or "/System/Library/Frameworks/AppKit.framework/AppKit"
        )
        foundation_path = (
            ctypes.util.find_library("Foundation")
            or "/System/Library/Frameworks/Foundation.framework/Foundation"
        )
        objc = ctypes.cdll.LoadLibrary(objc_path)
        appkit = ctypes.cdll.LoadLibrary(appkit_path)
        ctypes.cdll.LoadLibrary(foundation_path)

        objc.objc_getClass.argtypes = [ctypes.c_char_p]
        objc.objc_getClass.restype = ctypes.c_void_p
        objc.sel_registerName.argtypes = [ctypes.c_char_p]
        objc.sel_registerName.restype = ctypes.c_void_p
        objc.object_getClassName.argtypes = [ctypes.c_void_p]
        objc.object_getClassName.restype = ctypes.c_char_p
        objc.class_addMethod.argtypes = [
            ctypes.c_void_p,
            ctypes.c_void_p,
            ctypes.c_void_p,
            ctypes.c_char_p,
        ]
        objc.class_addMethod.restype = ctypes.c_bool

        send_p = ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(
            ("objc_msgSend", objc)
        )
        send_p_p = ctypes.CFUNCTYPE(
            ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p
        )(("objc_msgSend", objc))
        send_p_p_p = ctypes.CFUNCTYPE(
            ctypes.c_void_p,
            ctypes.c_void_p,
            ctypes.c_void_p,
            ctypes.c_void_p,
            ctypes.c_void_p,
        )(("objc_msgSend", objc))
        send_p_s = ctypes.CFUNCTYPE(
            ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_char_p
        )(("objc_msgSend", objc))
        send_p_b = ctypes.CFUNCTYPE(
            ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_bool
        )(("objc_msgSend", objc))
        send_b_p_p = ctypes.CFUNCTYPE(
            ctypes.c_bool,
            ctypes.c_void_p,
            ctypes.c_void_p,
            ctypes.c_void_p,
            ctypes.c_void_p,
        )(("objc_msgSend", objc))
        send_s = ctypes.CFUNCTYPE(ctypes.c_char_p, ctypes.c_void_p, ctypes.c_void_p)(
            ("objc_msgSend", objc)
        )
        send_l = ctypes.CFUNCTYPE(ctypes.c_long, ctypes.c_void_p, ctypes.c_void_p)(
            ("objc_msgSend", objc)
        )
        send_p_l = ctypes.CFUNCTYPE(
            ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_long
        )(("objc_msgSend", objc))
        send_v_p = ctypes.CFUNCTYPE(
            None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p
        )(("objc_msgSend", objc))

        def sel(name: bytes) -> int:
            return objc.sel_registerName(name)

        def nsstr(text: str) -> int:
            NSString = objc.objc_getClass(b"NSString")
            return send_p_s(NSString, sel(b"stringWithUTF8String:"), text.encode("utf-8"))

        NSURL = objc.objc_getClass(b"NSURL")
        NSArray = objc.objc_getClass(b"NSArray")
        NSMutableArray = objc.objc_getClass(b"NSMutableArray")
        NSDictionary = objc.objc_getClass(b"NSDictionary")
        NSNumber = objc.objc_getClass(b"NSNumber")

        file_url_type = ctypes.c_void_p.in_dll(appkit, "NSPasteboardTypeFileURL").value
        file_only_key = ctypes.c_void_p.in_dll(
            appkit, "NSPasteboardURLReadingFileURLsOnlyKey"
        ).value

        def _pb_has_files(pb: int) -> bool:
            if not pb:
                return False
            try:
                yes_num = send_p_b(NSNumber, sel(b"numberWithBool:"), True)
                opts = send_p_p_p(
                    NSDictionary, sel(b"dictionaryWithObject:forKey:"), yes_num, file_only_key
                )
                cls_arr = send_p_p(NSArray, sel(b"arrayWithObject:"), NSURL)
                if send_b_p_p(pb, sel(b"canReadObjectForClasses:options:"), cls_arr, opts):
                    return True
                legacy = send_p_p(
                    pb, sel(b"propertyListForType:"), nsstr("NSFilenamesPboardType")
                )
                return bool(legacy and send_l(legacy, sel(b"count")) > 0)
            except Exception:
                return False

        def _extract_paths(sender: int) -> list[str]:
            paths: list[str] = []
            try:
                pb = send_p(sender, sel(b"draggingPasteboard"))
                if not pb:
                    return paths
                yes_num = send_p_b(NSNumber, sel(b"numberWithBool:"), True)
                opts = send_p_p_p(
                    NSDictionary, sel(b"dictionaryWithObject:forKey:"), yes_num, file_only_key
                )
                cls_arr = send_p_p(NSArray, sel(b"arrayWithObject:"), NSURL)
                urls = send_p_p_p(
                    pb, sel(b"readObjectsForClasses:options:"), cls_arr, opts
                )
                if urls:
                    count = send_l(urls, sel(b"count"))
                    for i in range(count):
                        url = send_p_l(urls, sel(b"objectAtIndex:"), i)
                        file_url = send_p(url, sel(b"filePathURL")) or url
                        path_ns = send_p(file_url, sel(b"path"))
                        if path_ns:
                            raw = send_s(path_ns, sel(b"UTF8String"))
                            if raw:
                                paths.append(raw.decode("utf-8", errors="surrogateescape"))

                if not paths:
                    legacy = send_p_p(
                        pb, sel(b"propertyListForType:"), nsstr("NSFilenamesPboardType")
                    )
                    if legacy:
                        count = send_l(legacy, sel(b"count"))
                        for i in range(count):
                            item = send_p_l(legacy, sel(b"objectAtIndex:"), i)
                            raw = send_s(item, sel(b"UTF8String"))
                            if raw:
                                paths.append(raw.decode("utf-8", errors="surrogateescape"))
            except Exception:
                pass
            return paths

        if not _MACOS_DND_INSTALLED:
            TKContentView = objc.objc_getClass(b"TKContentView")
            if not TKContentView:
                return False

            DRAG_OP_CB = ctypes.CFUNCTYPE(
                ctypes.c_ulong, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p
            )
            BOOL_CB = ctypes.CFUNCTYPE(
                ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p
            )
            VOID_CB = ctypes.CFUNCTYPE(
                None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p
            )

            def _dragging_entered(self_ptr, _cmd, sender):
                try:
                    handler = _MACOS_DND_HANDLERS.get(int(self_ptr or 0))
                    if not handler:
                        return 0
                    pb = send_p(sender, sel(b"draggingPasteboard"))
                    valid = _pb_has_files(pb)
                    handler["drag_valid"] = valid
                    if not valid:
                        return 0
                    # 严禁在 AppKit ctypes 回调里直接调用任何 Tkinter/Tcl 方法（否则会破坏 _tkinter 的 tstate 导致 SIGABRT）
                    # 仅向纯 Python 队列投递事件，由主循环定时器安全消费
                    handler["queue"].put(("enter", None))
                    return 1  # NSDragOperationCopy
                except Exception:
                    return 0

            def _dragging_updated(self_ptr, _cmd, sender):
                try:
                    handler = _MACOS_DND_HANDLERS.get(int(self_ptr or 0))
                    if not handler:
                        return 0
                    return 1 if handler.get("drag_valid") else 0
                except Exception:
                    return 0

            def _dragging_exited(self_ptr, _cmd, _sender):
                try:
                    handler = _MACOS_DND_HANDLERS.get(int(self_ptr or 0))
                    if handler:
                        handler["drag_valid"] = False
                        handler["queue"].put(("leave", None))
                except Exception:
                    pass

            def _dragging_ended(self_ptr, _cmd, _sender):
                try:
                    handler = _MACOS_DND_HANDLERS.get(int(self_ptr or 0))
                    if handler:
                        handler["drag_valid"] = False
                        handler["queue"].put(("leave", None))
                except Exception:
                    pass

            def _prepare_drag(self_ptr, _cmd, _sender):
                try:
                    handler = _MACOS_DND_HANDLERS.get(int(self_ptr or 0))
                    return bool(handler and handler.get("drag_valid"))
                except Exception:
                    return False

            def _perform_drag(self_ptr, _cmd, sender):
                try:
                    handler = _MACOS_DND_HANDLERS.get(int(self_ptr or 0))
                    if not handler:
                        return False
                    handler["drag_valid"] = False
                    handler["queue"].put(("leave", None))
                    dropped = _extract_paths(sender)
                    if not dropped:
                        return False
                    handler["queue"].put(("drop", dropped))
                    return True
                except Exception:
                    return False

            cb_entered = DRAG_OP_CB(_dragging_entered)
            cb_updated = DRAG_OP_CB(_dragging_updated)
            cb_exited = VOID_CB(_dragging_exited)
            cb_ended = VOID_CB(_dragging_ended)
            cb_prepare = BOOL_CB(_prepare_drag)
            cb_perform = BOOL_CB(_perform_drag)
            _MACOS_DND_KEEPALIVE.extend(
                [cb_entered, cb_updated, cb_exited, cb_ended, cb_prepare, cb_perform]
            )

            objc.class_addMethod(
                TKContentView,
                sel(b"draggingEntered:"),
                ctypes.cast(cb_entered, ctypes.c_void_p),
                b"Q@:@",
            )
            objc.class_addMethod(
                TKContentView,
                sel(b"draggingUpdated:"),
                ctypes.cast(cb_updated, ctypes.c_void_p),
                b"Q@:@",
            )
            objc.class_addMethod(
                TKContentView,
                sel(b"draggingExited:"),
                ctypes.cast(cb_exited, ctypes.c_void_p),
                b"v@:@",
            )
            objc.class_addMethod(
                TKContentView,
                sel(b"draggingEnded:"),
                ctypes.cast(cb_ended, ctypes.c_void_p),
                b"v@:@",
            )
            objc.class_addMethod(
                TKContentView,
                sel(b"prepareForDragOperation:"),
                ctypes.cast(cb_prepare, ctypes.c_void_p),
                b"B@:@",
            )
            objc.class_addMethod(
                TKContentView,
                sel(b"performDragOperation:"),
                ctypes.cast(cb_perform, ctypes.c_void_p),
                b"B@:@",
            )
            _MACOS_DND_INSTALLED = True

        # 找到当前 Tk 窗口对应的 TKContentView 并注册拖放类型
        root.update_idletasks()
        root.update()

        NSApplication = objc.objc_getClass(b"NSApplication")
        app = send_p(NSApplication, sel(b"sharedApplication"))
        wins = send_p(app, sel(b"windows"))
        win_count = send_l(wins, sel(b"count")) if wins else 0

        target_title = root.title()
        target_cv = None
        fallback_cv = None
        for i in range(win_count):
            win = send_p_l(wins, sel(b"objectAtIndex:"), i)
            cv = send_p(win, sel(b"contentView"))
            if not cv:
                continue
            if objc.object_getClassName(cv) != b"TKContentView":
                continue
            if fallback_cv is None:
                fallback_cv = cv
            title_ns = send_p(win, sel(b"title"))
            if title_ns:
                raw_title = send_s(title_ns, sel(b"UTF8String"))
                if raw_title and raw_title.decode("utf-8", errors="ignore") == target_title:
                    target_cv = cv
                    break

        cv = target_cv or fallback_cv
        if not cv:
            return False

        types_arr = send_p(NSMutableArray, sel(b"array"))
        send_v_p(types_arr, sel(b"addObject:"), file_url_type)
        send_v_p(types_arr, sel(b"addObject:"), nsstr("NSFilenamesPboardType"))
        send_v_p(cv, sel(b"registerForDraggedTypes:"), types_arr)

        event_queue: queue.SimpleQueue[tuple[str, object]] = queue.SimpleQueue()
        cv_key = int(cv)
        _MACOS_DND_HANDLERS[cv_key] = {
            "queue": event_queue,
            "drag_valid": False,
        }

        alive = True

        def _poll_dnd_queue() -> None:
            if not alive:
                return
            try:
                while True:
                    kind, payload = event_queue.get_nowait()
                    if kind == "enter" and on_drag_enter:
                        on_drag_enter()
                    elif kind == "leave" and on_drag_leave:
                        on_drag_leave()
                    elif kind == "drop" and isinstance(payload, list):
                        on_drop(payload)
            except queue.Empty:
                pass
            except Exception:
                pass
            try:
                if alive and root.winfo_exists():
                    root.after(40, _poll_dnd_queue)
            except Exception:
                pass

        def _on_destroy(event) -> None:
            nonlocal alive
            if event.widget is root:
                alive = False
                _MACOS_DND_HANDLERS.pop(cv_key, None)

        root.bind("<Destroy>", _on_destroy, add="+")
        root.after(40, _poll_dnd_queue)

        # 同时支持将文件拖到程序坞图标打开
        try:
            root.createcommand(
                "::tk::mac::OpenDocument",
                lambda *args: event_queue.put(("drop", list(args))),
            )
        except Exception:
            pass

        return True
    except Exception:
        return False


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="pdf_shrink",
        description=f"{APP_NAME} v{APP_VERSION} — 压缩 PDF，兼顾清晰度（{APP_COPYRIGHT}）",
    )
    parser.add_argument("inputs", nargs="*", help="PDF 文件或目录")
    parser.add_argument("-o", "--output", help="输出文件（单文件）或输出目录（批量）；留空则输出到源文件目录")
    parser.add_argument(
        "-p",
        "--preset",
        choices=list(PRESETS.keys()),
        default="balanced",
        help="压缩预设（默认 balanced）",
    )
    parser.add_argument("-q", "--quality", type=int, help="JPEG 质量 1-95（覆盖预设）")
    parser.add_argument("--dpi", type=int, help="目标 DPI（覆盖预设）")
    parser.add_argument(
        "-m",
        "--mode",
        choices=["smart", "rebuild", "security"],
        default=None,
        help="smart=智能压缩图像；rebuild=整页重绘；security=仅处理密码/权限（不压缩画质）。"
        "省略时：--preset none 自动用 security，其余默认 smart",
    )
    parser.add_argument("-g", "--grayscale", action="store_true", help="转为灰度以进一步减小体积")
    parser.add_argument("--keep-metadata", action="store_true", help="保留元数据")
    parser.add_argument("--from-page", type=int, dest="page_from", help="起始页（从 1 开始）")
    parser.add_argument("--to-page", type=int, dest="page_to", help="结束页（含）")
    parser.add_argument(
        "--password",
        default="",
        help="打开加密原 PDF 的密码（不是给输出设置密码）",
    )
    parser.add_argument(
        "--security",
        choices=[SECURITY_REMOVE, SECURITY_KEEP, SECURITY_SET],
        default=SECURITY_REMOVE,
        help="输出安全策略：remove=移除密码与限制（默认）；keep=保留原加密；set=设置新密码",
    )
    parser.add_argument(
        "--set-password",
        default="",
        help="为输出 PDF 设置打开密码（需配合 --security set）",
    )
    parser.add_argument(
        "--deny-print",
        action="store_true",
        help="设置新密码时禁止打印（仅 --security set）",
    )
    parser.add_argument(
        "--deny-copy",
        action="store_true",
        help="设置新密码时禁止复制（仅 --security set）",
    )
    parser.add_argument(
        "--target-mb",
        type=float,
        default=None,
        help="目标体积（MB），自动尝试更强压缩档位",
    )
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="用结果覆盖原文件",
    )
    parser.add_argument(
        "--no-backup",
        action="store_true",
        help="覆盖原文件时不生成 .bak 备份",
    )
    parser.add_argument(
        "--remove-blank",
        action="store_true",
        help="去除空白页",
    )
    parser.add_argument(
        "--rotate",
        type=int,
        choices=[0, 90, 180, 270],
        default=0,
        help="页面旋转角度",
    )
    parser.add_argument("--header", default="", help="页眉文本，可用 {page}{total}{name}")
    parser.add_argument("--footer", default="", help="页脚文本，可用 {page}{total}{name}")
    parser.add_argument(
        "--page-numbers",
        action="store_true",
        help="添加页码（页脚 {page}/{total}）",
    )
    parser.add_argument(
        "--merge",
        metavar="OUTPUT",
        help="将输入的多个 PDF 合并为指定输出文件",
    )
    parser.add_argument(
        "--split-every",
        type=int,
        metavar="N",
        help="按每 N 页拆分 PDF",
    )
    parser.add_argument(
        "--split-ranges",
        metavar="SPEC",
        help='按页码手动拆分，例如 "1-8;9-15 证据;16-"',
    )
    parser.add_argument(
        "--split-after",
        metavar="PAGES",
        help='在指定页之后切开，例如 "8,15"',
    )
    parser.add_argument(
        "--split-extract",
        metavar="PAGES",
        help='抽取指定页到一个文件，例如 "1-3,7,10-12"',
    )
    parser.add_argument(
        "--images-to-pdf",
        metavar="OUTPUT",
        help="将输入图片合并为 PDF",
    )
    parser.add_argument(
        "--office-to-pdf",
        action="store_true",
        help="将 Word/ODT/RTF 转为 PDF（需本机 LibreOffice 或 Word）",
    )
    parser.add_argument("-r", "--recursive", action="store_true", help="递归扫描目录中的 PDF")
    parser.add_argument(
        "--suffix",
        default="",
        help="批量输出文件名后缀（默认按模式自动：_compressed / _unlocked / _encrypted）",
    )
    parser.add_argument("--gui", action="store_true", help="启动图形界面")
    parser.add_argument(
        "-v",
        "--version",
        action="version",
        version=f"%(prog)s {APP_VERSION} — {APP_COPYRIGHT}",
    )
    return parser


def _cli_progress(ratio: float, msg: str) -> None:
    bar_len = 24
    filled = int(bar_len * ratio)
    bar = "█" * filled + "░" * (bar_len - filled)
    print(f"\r  [{bar}] {ratio * 100:5.1f}%  {msg}   ", end="", flush=True)


def run_cli(args: argparse.Namespace) -> int:
    # ---- 特殊任务：合并 / 拆分 / 图片转PDF / Office转PDF ----
    if args.images_to_pdf:
        images, _ = collect_convertible(args.inputs, recursive=args.recursive)
        if not images:
            print("未找到图片文件。")
            return 1
        out = Path(args.images_to_pdf).expanduser()
        try:
            result = images_to_pdf(images, out, progress=_cli_progress)
            print()
            print(f"  → 已生成: {result}")
            return 0
        except Exception as e:
            print()
            print(f"  ✗ 失败: {e}")
            return 1

    if args.office_to_pdf:
        _, office_docs = collect_convertible(args.inputs, recursive=args.recursive)
        if not office_docs:
            print("未找到 Word/ODT/RTF 文件。")
            return 1
        for doc in office_docs:
            out = Path(args.output).expanduser() if args.output and len(office_docs) == 1 else doc.with_suffix(".pdf")
            print(f"转换: {doc.name}")
            try:
                result = office_to_pdf(doc, out, progress=_cli_progress)
                print()
                print(f"  → {result}")
            except Exception as e:
                print()
                print(f"  ✗ 失败: {e}")
                return 1
        return 0

    if args.merge:
        pdfs = collect_pdfs(args.inputs, recursive=args.recursive)
        if len(pdfs) < 1:
            print("未找到可合并的 PDF。")
            return 1
        out = Path(args.merge).expanduser()
        try:
            result = merge_pdfs(
                pdfs, out, password=args.password or "", progress=_cli_progress
            )
            print()
            print(f"  → 已合并 {len(pdfs)} 个文件 → {result}")
            return 0
        except Exception as e:
            print()
            print(f"  ✗ 失败: {e}")
            return 1

    split_modes = [
        bool(args.split_every),
        bool(args.split_ranges),
        bool(args.split_after),
        bool(args.split_extract),
    ]
    if sum(split_modes) > 1:
        print("请只选择一种拆分方式：--split-every / --split-ranges / --split-after / --split-extract")
        return 1
    if any(split_modes):
        pdfs = collect_pdfs(args.inputs, recursive=args.recursive)
        if not pdfs:
            print("未找到 PDF 文件。")
            return 1
        out_dir = Path(args.output).expanduser() if args.output else None
        for pdf in pdfs:
            print(f"拆分: {pdf.name}")
            try:
                kwargs: dict = {
                    "password": args.password or "",
                    "progress": _cli_progress,
                }
                if args.split_every:
                    kwargs["pages_per_file"] = args.split_every
                else:
                    src = _open_doc(pdf, args.password or "")
                    try:
                        total = src.page_count
                    finally:
                        src.close()
                    if args.split_ranges:
                        kwargs["parts"] = parse_named_split_spec(args.split_ranges, total)
                    elif args.split_after:
                        kwargs["parts"] = parse_split_after(args.split_after, total)
                    else:
                        pages = parse_pages_expr(args.split_extract, total)
                        if not pages:
                            raise ValueError("抽取页码为空")
                        kwargs["parts"] = [(pages, "摘录")]
                outs = split_pdf(pdf, out_dir or pdf.parent, **kwargs)
                print()
                print(f"  → {len(outs)} 个文件")
                for p in outs:
                    print(f"    {p}")
            except Exception as e:
                print()
                print(f"  ✗ 失败: {e}")
                return 1
        return 0

    quality, dpi = apply_preset(args.preset)
    if args.quality is not None:
        quality = max(1, min(95, args.quality))
    if args.dpi is not None:
        dpi = max(36, min(600, args.dpi))

    # --preset none 默认不压画质；其它预设默认 smart。显式 -m 优先。
    mode = args.mode or ("security" if args.preset == "none" else "smart")

    security = args.security or SECURITY_REMOVE
    new_password = args.set_password or ""
    if security == SECURITY_SET and not new_password:
        print("错误: 使用 --security set 时必须通过 --set-password 指定输出密码。")
        return 1
    if new_password and security != SECURITY_SET:
        security = SECURITY_SET

    options = CompressOptions(
        quality=quality,
        dpi=dpi,
        mode=mode,
        grayscale=args.grayscale,
        remove_metadata=not args.keep_metadata,
        page_from=args.page_from,
        page_to=args.page_to,
        password=args.password or "",
        security=security,
        new_password=new_password,
        allow_print=not args.deny_print,
        allow_copy=not args.deny_copy,
        target_size_mb=args.target_mb,
        overwrite=bool(args.overwrite),
        backup=not bool(args.no_backup),
        remove_blank_pages=bool(args.remove_blank),
        rotate=int(args.rotate or 0),
        header_text=args.header or "",
        footer_text=args.footer or "",
        add_page_numbers=bool(args.page_numbers),
    )
    suffix = args.suffix or _default_suffix(options)

    pdfs = collect_pdfs(args.inputs, recursive=args.recursive)
    if not pdfs:
        print("未找到 PDF 文件。可使用 --gui 打开图形界面，或传入文件路径。")
        return 1

    output_arg = Path(args.output).expanduser() if args.output else None
    results: list[CompressResult] = []
    used_outputs: set[Path] = set()
    compress_fn = (
        compress_pdf_to_target if options.target_size_mb else compress_pdf
    )

    for idx, pdf in enumerate(pdfs, 1):
        if options.overwrite:
            # 先写到临时名，compress 内部再覆盖
            out = default_output_for(
                pdf,
                output_arg if output_arg and output_arg.suffix.lower() != ".pdf" else (output_arg.parent if output_arg else None),
                suffix=suffix + "_tmp",
                used_outputs=used_outputs,
            )
        elif len(pdfs) == 1 and output_arg and output_arg.suffix.lower() == ".pdf":
            out = output_arg
        else:
            if output_arg is None:
                out_dir = None
            elif output_arg.suffix.lower() == ".pdf":
                out_dir = output_arg.parent
            else:
                out_dir = output_arg
            out = default_output_for(
                pdf, out_dir, suffix=suffix, used_outputs=used_outputs
            )

        print(f"[{idx}/{len(pdfs)}] {pdf.name}")

        try:
            result = compress_fn(pdf, out, options, progress=_cli_progress)
            print()
            results.append(result)
            if result.skipped:
                print(f"  → 跳过: {result.message}")
            else:
                print(
                    f"  → {human_size(result.original_size)} → {human_size(result.compressed_size)} "
                    f"(减小 {result.ratio * 100:.1f}%) → {result.output_path}"
                )
            if result.security_note:
                print(f"  → 安全: {result.security_note}")
            if result.message and not result.skipped:
                print(f"  → {result.message}")
        except Exception as e:
            print()
            print(f"  ✗ 失败: {e}")
            return 1

    if len(results) > 1:
        total_in = sum(r.original_size for r in results)
        total_out = sum(r.compressed_size for r in results)
        print("-" * 40)
        print(
            f"合计: {len(results)} 个文件，{human_size(total_in)} → {human_size(total_out)} "
            f"(减小 {(1 - total_out / total_in) * 100 if total_in else 0:.1f}%)"
        )
    return 0


# ---------------------------------------------------------------------------
# GUI
# ---------------------------------------------------------------------------


def run_gui(initial_files: Optional[list[str]] = None) -> int:
    if sys.platform.startswith("win"):
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)  # type: ignore[attr-defined]
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()  # type: ignore[attr-defined]
            except Exception:
                pass

    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    # 非 macOS 若装有 tkinterdnd2 则自动启用跨平台拖放
    tkdnd_mod = None
    if sys.platform != "darwin":
        try:
            import tkinterdnd2 as tkdnd_mod  # type: ignore[import-not-found]
        except Exception:
            tkdnd_mod = None

    root = tkdnd_mod.Tk() if tkdnd_mod else tk.Tk()
    root.title(f"{APP_NAME} v{APP_VERSION} — {APP_EDITION}")
    root.minsize(780, 780)
    root.geometry("900x860")

    # 设置窗口图标（打包后的 macOS .app 已由系统原生加载 1024px .icns，避免被小图覆盖）
    if sys.platform != "darwin" or not getattr(sys, "frozen", False):
        try:
            base_dir = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
            for cand in (
                base_dir / "assets" / "icon_app.png",
                Path(__file__).resolve().parent / "assets" / "icon_app.png",
                base_dir / "icons" / "app_icon_master.png",
            ):
                if cand.is_file():
                    icon_img = tk.PhotoImage(file=str(cand))
                    root.iconphoto(True, icon_img)
                    root._app_icon_img = icon_img  # type: ignore[attr-defined]
                    break
        except Exception:
            pass

    def show_about() -> None:
        messagebox.showinfo(
            f"关于 {APP_NAME}",
            f"{APP_NAME} v{APP_VERSION}\n"
            f"{APP_EDITION}\n\n"
            "轻量 PDF 工具：压缩、合并拆分、去空白页、旋转、页码、\n"
            "图片/Word 转 PDF，以及密码移除/保留/设置。\n"
            "主按钮随页签切换；拖入后可选意图。\n"
            "统一待处理列表（PDF/图片/Word）；扫描件建议、最近案件目录、拆分卷宗模板。\n\n"
            f"{APP_COPYRIGHT}\n"
            f"作者：{APP_AUTHOR}｜保留所有权利。",
            parent=root,
        )

    if sys.platform == "darwin":
        try:
            root.createcommand("tkAboutDialog", show_about)
        except Exception:
            pass

    files: list[Path] = []  # 统一列表：PDF / 图片 / Word
    file_security: dict[Path, PdfSecurityInfo] = {}
    remembered_passwords: list[str] = []  # 会话内记住的打开密码（不落盘）
    last_output_dir: Optional[Path] = None
    last_output_files: list[Path] = []  # 最近一次成功产出，供「打开结果位置」
    busy = tk.BooleanVar(value=False)
    prefs = load_prefs()
    recent_dirs: list[str] = normalize_recent_dirs(prefs.get("recent_dirs"))

    def iter_pdfs() -> list[Path]:
        return [p for p in files if path_kind(p) == KIND_PDF]

    def iter_images() -> list[Path]:
        return [p for p in files if path_kind(p) == KIND_IMAGE]

    def iter_office_docs() -> list[Path]:
        return [p for p in files if path_kind(p) == KIND_OFFICE]

    def remove_paths_from_list(paths: Iterable[Path | str]) -> None:
        drop = {Path(p).resolve() for p in paths}
        if not drop:
            return
        kept: list[Path] = []
        for f in files:
            if f.resolve() in drop:
                file_security.pop(f, None)
            else:
                kept.append(f)
        files[:] = kept
        refresh_list()

    main = ttk.Frame(root, padding=12)
    main.pack(fill=tk.BOTH, expand=True)

    # =======================================================================
    # 布局策略：先 pack 底部固定区（版权栏 -> 操作栏 -> 进度日志 -> 选项），
    # 再 pack 顶部可伸缩的文件列表区，确保「开始压缩」按钮与版权声明永不被遮挡。
    # =======================================================================

    # ---- 0. 底部版权栏 ----
    footer_wrap = ttk.Frame(main)
    footer_wrap.pack(side=tk.BOTTOM, fill=tk.X, pady=(8, 0))
    ttk.Separator(footer_wrap, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(0, 6))

    footer_row = ttk.Frame(footer_wrap)
    footer_row.pack(fill=tk.X)
    ttk.Label(
        footer_row,
        text=f"{APP_EDITION}  v{APP_VERSION}",
        foreground="#888888",
        font=("", 10),
    ).pack(side=tk.LEFT)

    copyright_lbl = ttk.Label(
        footer_row,
        text=f"{APP_COPYRIGHT}（保留所有权利）",
        foreground="#666666",
        font=("", 10),
        cursor="pointinghand" if sys.platform == "darwin" else "hand2",
    )
    copyright_lbl.pack(side=tk.RIGHT)
    copyright_lbl.bind("<Button-1>", lambda _e: show_about())

    # ---- 1. 底部操作栏（永远固定在窗口底部可见）----
    action_row = ttk.Frame(main)
    action_row.pack(side=tk.BOTTOM, fill=tk.X, pady=(10, 0))

    action_left = ttk.Frame(action_row)
    action_left.pack(side=tk.LEFT, fill=tk.X, expand=True)
    summary_var = tk.StringVar(value="将执行：压缩（当前页签）")
    tip_var = tk.StringVar(value="未设输出目录时，默认保存到源文件所在目录")
    summary_label = ttk.Label(
        action_left, textvariable=summary_var, foreground="#1D4ED8"
    )
    summary_label.pack(anchor=tk.W)
    tip_label = ttk.Label(action_left, textvariable=tip_var, foreground="#666666")
    tip_label.pack(anchor=tk.W)

    # 底栏只保留：主操作 + 打开结果位置（关窗即可退出；预览对比在压缩页）
    start_btn = ttk.Button(action_row, text="开始压缩", default="active", width=16)
    start_btn.pack(side=tk.RIGHT)

    result_btn = ttk.Button(
        action_row, text="打开结果位置", state=tk.DISABLED, width=12
    )
    result_btn.pack(side=tk.RIGHT, padx=(0, 8))

    # ---- 2. 进度与日志 ----
    prog_frame = ttk.Frame(main)
    prog_frame.pack(side=tk.BOTTOM, fill=tk.X, pady=(8, 0))

    prog = ttk.Progressbar(prog_frame, mode="determinate", maximum=100)
    prog.pack(fill=tk.X, pady=(0, 4))

    status_var = tk.StringVar(
        value="就绪。拖入文件后可选下方意图，或切换页签只用其中一项功能。"
    )
    ttk.Label(prog_frame, textvariable=status_var).pack(anchor=tk.W)

    log_wrap = ttk.Frame(prog_frame)
    log_wrap.pack(fill=tk.X, pady=(4, 0))
    log = tk.Text(log_wrap, height=5, wrap=tk.WORD, state=tk.DISABLED)
    log_scroll = ttk.Scrollbar(log_wrap, orient=tk.VERTICAL, command=log.yview)
    log.configure(yscrollcommand=log_scroll.set)
    log.pack(side=tk.LEFT, fill=tk.X, expand=True)
    log_scroll.pack(side=tk.RIGHT, fill=tk.Y)

    # ---- 3. 功能选项（多页签）----
    notebook = ttk.Notebook(main)
    notebook.pack(side=tk.BOTTOM, fill=tk.X, pady=(8, 0))

    tab_compress = ttk.Frame(notebook, padding=8)
    tab_merge = ttk.Frame(notebook, padding=8)
    tab_tools = ttk.Frame(notebook, padding=8)
    tab_convert = ttk.Frame(notebook, padding=8)
    notebook.add(tab_compress, text="压缩与安全")
    notebook.add(tab_merge, text="合并 / 拆分")
    notebook.add(tab_tools, text="整理与页码")
    notebook.add(tab_convert, text="图片 / Word 转 PDF")

    TAB_KEYS = ("compress", "merge", "tools", "convert")

    def current_tab_key() -> str:
        try:
            return TAB_KEYS[notebook.index(notebook.select())]
        except Exception:
            return "compress"

    def update_primary_action() -> None:
        """按当前页签刷新主按钮文案、任务摘要与提示（实现见后文赋值）。"""
        impl = globals_ui.get("update_primary_action_impl")
        if callable(impl):
            impl()

    def refresh_intent_chips() -> None:
        impl = globals_ui.get("refresh_intent_chips_impl")
        if callable(impl):
            impl()

    def run_primary_action(_event=None) -> None:
        impl = globals_ui.get("run_primary_action_impl")
        if callable(impl):
            impl()

    globals_ui: dict[str, object] = {}

    opt = tab_compress  # 兼容后续打包到压缩页

    preset_keys = list(PRESETS.keys())
    preset_items = [f"{k} — {PRESET_LABELS[k]}" for k in preset_keys]
    _saved_preset = str(prefs.get("preset", "balanced"))
    if _saved_preset not in preset_keys:
        _saved_preset = "balanced"
    preset_key_var = tk.StringVar(value=_saved_preset)
    _preset_idx = preset_keys.index(_saved_preset)
    preset_display_var = tk.StringVar(value=preset_items[_preset_idx])
    # 不压缩预设对应 security 模式；其余保持 prefs / 默认 smart
    _default_mode = "security" if _saved_preset == "none" else "smart"
    _saved_mode = str(prefs.get("mode", _default_mode))
    if _saved_preset == "none":
        _saved_mode = "security"
    elif _saved_mode not in ("smart", "rebuild", "security"):
        _saved_mode = "smart"
    mode_var = tk.StringVar(value=_saved_mode)
    quality_var = tk.IntVar(value=int(prefs.get("quality", 72)))
    dpi_var = tk.IntVar(value=int(prefs.get("dpi", 150)))
    gray_var = tk.BooleanVar(value=bool(prefs.get("grayscale", False)))
    meta_var = tk.BooleanVar(value=bool(prefs.get("remove_metadata", True)))
    open_password_var = tk.StringVar(value="")
    show_open_pw_var = tk.BooleanVar(value=False)
    # 涉密更稳妥：默认「保留原文件密码」；「去掉密码」意图会显式切到移除
    _saved_security = str(prefs.get("security", SECURITY_KEEP))
    if _saved_security not in (SECURITY_REMOVE, SECURITY_KEEP, SECURITY_SET):
        _saved_security = SECURITY_KEEP
    security_var = tk.StringVar(value=_saved_security)
    new_password_var = tk.StringVar(value="")
    new_password2_var = tk.StringVar(value="")
    show_new_pw_var = tk.BooleanVar(value=False)
    allow_print_var = tk.BooleanVar(value=True)
    allow_copy_var = tk.BooleanVar(value=True)
    out_dir_var = tk.StringVar(value="")
    out_dir_is_placeholder = True
    page_from_var = tk.StringVar(value="")
    page_to_var = tk.StringVar(value="")
    target_mb_var = tk.StringVar(value=str(prefs.get("target_mb", "")))
    target_enable_var = tk.BooleanVar(value=bool(prefs.get("target_enable", False)))
    overwrite_var = tk.BooleanVar(value=bool(prefs.get("overwrite", False)))
    backup_var = tk.BooleanVar(value=bool(prefs.get("backup", True)))
    # 默认不把「整理与页码」绑进压缩，避免只用压缩时被顺带改页面
    apply_tools_with_compress_var = tk.BooleanVar(
        value=bool(prefs.get("apply_tools_with_compress", False))
    )
    remove_blank_var = tk.BooleanVar(value=bool(prefs.get("remove_blank", False)))
    rotate_var = tk.StringVar(value=str(prefs.get("rotate", "0")))
    header_enable_var = tk.BooleanVar(value=bool(prefs.get("header_enable", False)))
    header_var = tk.StringVar(value=str(prefs.get("header", "")))
    footer_var = tk.StringVar(value=str(prefs.get("footer", "")))
    # 页码样式：none / simple / cn / dash / custom
    page_num_style_var = tk.StringVar(value=str(prefs.get("page_num_style", "none")))
    if prefs.get("page_numbers") and page_num_style_var.get() == "none":
        page_num_style_var.set("cn")
    split_every_var = tk.StringVar(value=str(prefs.get("split_every", "1")))

    ROTATE_LABELS = [
        ("不旋转", "0"),
        ("顺时针转 90°", "90"),
        ("上下颠倒 180°", "180"),
        ("逆时针转 90°", "270"),
    ]
    rotate_label_to_value = {lab: val for lab, val in ROTATE_LABELS}
    rotate_value_to_label = {val: lab for lab, val in ROTATE_LABELS}
    rotate_display_var = tk.StringVar(
        value=rotate_value_to_label.get(rotate_var.get(), "不旋转")
    )

    PAGE_NUM_STYLES = [
        ("none", "不添加页码", ""),
        ("simple", "简式：1 / 10", "{page} / {total}"),
        ("cn", "中文：第 1 页 / 共 10 页", "第 {page} 页 / 共 {total} 页"),
        ("dash", "居中短横：- 1 -", "- {page} -"),
        ("custom", "自定义页脚…", None),
    ]
    page_num_labels = [lab for _k, lab, _t in PAGE_NUM_STYLES]
    page_num_key_by_label = {lab: key for key, lab, _t in PAGE_NUM_STYLES}
    page_num_template_by_key = {key: tmpl for key, _lab, tmpl in PAGE_NUM_STYLES}
    _pn_key = page_num_style_var.get()
    _pn_lab = next(
        (lab for key, lab, _t in PAGE_NUM_STYLES if key == _pn_key),
        page_num_labels[0],
    )
    page_num_display_var = tk.StringVar(value=_pn_lab)
    page_preview_var = tk.StringVar(value="")

    row1 = ttk.Frame(opt)
    row1.pack(fill=tk.X)
    ttk.Label(row1, text="预设:").pack(side=tk.LEFT)
    preset_combo = ttk.Combobox(
        row1,
        textvariable=preset_display_var,
        values=preset_items,
        state="readonly",
        width=22,
    )
    preset_combo.pack(side=tk.LEFT, padx=(4, 6))

    preset_hint = tk.StringVar(value=PRESETS.get(preset_key_var.get(), PRESETS["balanced"])[2])
    ttk.Label(row1, textvariable=preset_hint, foreground="#555555").pack(
        side=tk.LEFT, padx=(4, 0)
    )

    def on_preset_selected(_event=None) -> None:
        idx = preset_combo.current()
        if not (0 <= idx < len(preset_keys)):
            return
        key = preset_keys[idx]
        preset_key_var.set(key)
        q, d, desc = PRESETS[key]
        quality_var.set(q)
        dpi_var.set(d)
        preset_hint.set(desc)
        # 「不压缩」自动切到不压画质模式；选其它压缩档则退出该模式
        if key == "none":
            mode_var.set("security")
        elif mode_var.get() == "security":
            mode_var.set("smart")

    preset_combo.bind("<<ComboboxSelected>>", on_preset_selected)
    preset_combo.current(_preset_idx)

    row2 = ttk.Frame(opt)
    row2.pack(fill=tk.X, pady=(6, 0))
    ttk.Label(row2, text="模式:").pack(side=tk.LEFT)
    ttk.Radiobutton(
        row2, text="智能压缩（保留可选中文字）", variable=mode_var, value="smart"
    ).pack(side=tk.LEFT, padx=(4, 10))
    ttk.Radiobutton(
        row2, text="整页重绘（扫描件）", variable=mode_var, value="rebuild"
    ).pack(side=tk.LEFT, padx=(0, 10))
    ttk.Radiobutton(
        row2, text="仅处理密码（不压缩画质）", variable=mode_var, value="security"
    ).pack(side=tk.LEFT)

    row3 = ttk.Frame(opt)
    row3.pack(fill=tk.X, pady=(6, 0))
    ttk.Label(row3, text="JPEG 质量:").pack(side=tk.LEFT)
    quality_spin = ttk.Spinbox(row3, from_=1, to=95, textvariable=quality_var, width=5)
    quality_spin.pack(side=tk.LEFT, padx=(4, 14))
    ttk.Label(row3, text="DPI:").pack(side=tk.LEFT)
    dpi_spin = ttk.Spinbox(row3, from_=36, to=600, textvariable=dpi_var, width=5)
    dpi_spin.pack(side=tk.LEFT, padx=(4, 14))
    gray_chk = ttk.Checkbutton(row3, text="灰度", variable=gray_var)
    gray_chk.pack(side=tk.LEFT, padx=(0, 12))
    ttk.Checkbutton(row3, text="清除元数据", variable=meta_var).pack(
        side=tk.LEFT, padx=(0, 14)
    )

    row3b = ttk.Frame(opt)
    row3b.pack(fill=tk.X, pady=(6, 0))
    ttk.Label(row3b, text="页码范围:").pack(side=tk.LEFT)
    ttk.Entry(row3b, textvariable=page_from_var, width=5).pack(side=tk.LEFT, padx=(4, 2))
    ttk.Label(row3b, text="—").pack(side=tk.LEFT)
    ttk.Entry(row3b, textvariable=page_to_var, width=5).pack(side=tk.LEFT, padx=(2, 8))
    ttk.Label(row3b, text="（留空=全部）", foreground="#666666").pack(side=tk.LEFT, padx=(0, 12))
    ttk.Checkbutton(
        row3b, text="目标体积", variable=target_enable_var
    ).pack(side=tk.LEFT)
    ttk.Entry(row3b, textvariable=target_mb_var, width=6).pack(side=tk.LEFT, padx=(4, 2))
    ttk.Label(row3b, text="MB").pack(side=tk.LEFT, padx=(0, 12))
    ttk.Checkbutton(row3b, text="覆盖原文件", variable=overwrite_var).pack(side=tk.LEFT)
    ttk.Checkbutton(row3b, text="备份.bak", variable=backup_var).pack(
        side=tk.LEFT, padx=(8, 0)
    )

    row3c = ttk.Frame(opt)
    row3c.pack(fill=tk.X, pady=(6, 0))
    ttk.Checkbutton(
        row3c,
        text="同时应用「整理与页码」中的设置（页眉/页码/去空白/旋转）",
        variable=apply_tools_with_compress_var,
        command=lambda: update_primary_action(),
    ).pack(side=tk.LEFT)
    ttk.Label(
        row3c,
        text="默认不勾选，避免只想压缩时被顺带改页面",
        foreground="#888888",
    ).pack(side=tk.LEFT, padx=(10, 0))

    # ---- 安全选项 ----
    sec = ttk.LabelFrame(opt, text="密码与安全", padding=6)
    sec.pack(fill=tk.X, pady=(8, 0))

    sec_row1 = ttk.Frame(sec)
    sec_row1.pack(fill=tk.X)
    ttk.Label(sec_row1, text="打开密码:").pack(side=tk.LEFT)
    open_pw_entry = ttk.Entry(
        sec_row1, textvariable=open_password_var, show="*", width=14
    )
    open_pw_entry.pack(side=tk.LEFT, padx=(4, 4))

    def toggle_open_pw_visibility() -> None:
        open_pw_entry.configure(show="" if show_open_pw_var.get() else "*")

    ttk.Checkbutton(
        sec_row1,
        text="显示",
        variable=show_open_pw_var,
        command=toggle_open_pw_visibility,
    ).pack(side=tk.LEFT, padx=(0, 12))
    ttk.Label(
        sec_row1,
        text="（仅用于解锁已加密的原 PDF，不会写入输出）",
        foreground="#666666",
    ).pack(side=tk.LEFT)

    sec_row2 = ttk.Frame(sec)
    sec_row2.pack(fill=tk.X, pady=(6, 0))
    ttk.Label(sec_row2, text="输出安全:").pack(side=tk.LEFT)
    security_keys = [SECURITY_REMOVE, SECURITY_KEEP, SECURITY_SET]
    security_items = [SECURITY_LABELS[k] for k in security_keys]
    _sec_idx = (
        security_keys.index(security_var.get())
        if security_var.get() in security_keys
        else 0
    )
    security_display_var = tk.StringVar(value=security_items[_sec_idx])
    security_combo = ttk.Combobox(
        sec_row2,
        textvariable=security_display_var,
        values=security_items,
        state="readonly",
        width=22,
    )
    security_combo.pack(side=tk.LEFT, padx=(4, 8))
    security_combo.current(_sec_idx)

    security_hint = tk.StringVar(
        value="尽量保留原打开密码与权限限制（涉密文件推荐）"
    )
    ttk.Label(sec_row2, textvariable=security_hint, foreground="#555555").pack(
        side=tk.LEFT
    )
    security_warn_var = tk.StringVar(value="")
    security_warn_label = ttk.Label(
        sec, textvariable=security_warn_var, foreground="#B45309"
    )

    set_pw_frame = ttk.Frame(sec)

    set_pw_row = ttk.Frame(set_pw_frame)
    set_pw_row.pack(fill=tk.X)
    ttk.Label(set_pw_row, text="新密码:").pack(side=tk.LEFT)
    new_pw_entry = ttk.Entry(set_pw_row, textvariable=new_password_var, show="*", width=14)
    new_pw_entry.pack(side=tk.LEFT, padx=(4, 8))
    ttk.Label(set_pw_row, text="确认:").pack(side=tk.LEFT)
    new_pw2_entry = ttk.Entry(
        set_pw_row, textvariable=new_password2_var, show="*", width=14
    )
    new_pw2_entry.pack(side=tk.LEFT, padx=(4, 8))

    def toggle_new_pw_visibility() -> None:
        show = "" if show_new_pw_var.get() else "*"
        new_pw_entry.configure(show=show)
        new_pw2_entry.configure(show=show)

    ttk.Checkbutton(
        set_pw_row,
        text="显示",
        variable=show_new_pw_var,
        command=toggle_new_pw_visibility,
    ).pack(side=tk.LEFT, padx=(0, 10))
    ttk.Checkbutton(set_pw_row, text="允许打印", variable=allow_print_var).pack(
        side=tk.LEFT, padx=(0, 8)
    )
    ttk.Checkbutton(set_pw_row, text="允许复制", variable=allow_copy_var).pack(
        side=tk.LEFT
    )

    def list_has_sensitive_pdfs() -> bool:
        for f in iter_pdfs():
            info = file_security.get(f) or PdfSecurityInfo()
            if info.needs_password or info.has_encryption or info.has_restrictions:
                return True
        return False

    def refresh_security_warning() -> None:
        if security_var.get() == SECURITY_REMOVE and list_has_sensitive_pdfs():
            security_warn_var.set(
                "列表中有加密/权限受限文件：当前为「移除密码」。涉密材料请改回「保留」，"
                "或仅在确认可明文分享时继续。"
            )
            security_warn_label.pack(fill=tk.X, pady=(4, 0))
        else:
            security_warn_var.set("")
            security_warn_label.pack_forget()

    def set_security_policy(key: str, *, announce: str = "") -> None:
        if key not in security_keys:
            return
        security_var.set(key)
        try:
            security_combo.current(security_keys.index(key))
        except Exception:
            pass
        on_security_selected()
        if announce:
            status_var.set(announce)
            log_line(announce)

    def on_security_selected(_event=None) -> None:
        idx = security_combo.current()
        if not (0 <= idx < len(security_keys)):
            return
        key = security_keys[idx]
        security_var.set(key)
        if key == SECURITY_REMOVE:
            security_hint.set("压缩后输出无密码、无打印/复制限制的文件（适合分享）")
            set_pw_frame.pack_forget()
        elif key == SECURITY_KEEP:
            security_hint.set("尽量保留原打开密码与权限限制（涉密文件推荐）")
            set_pw_frame.pack_forget()
        else:
            security_hint.set("为输出文件设置新的打开密码（AES-256）")
            set_pw_frame.pack(fill=tk.X, pady=(6, 0))
        refresh_security_warning()
        update_primary_action()

    security_combo.bind("<<ComboboxSelected>>", on_security_selected)
    on_security_selected()

    def on_mode_changed(*_args) -> None:
        is_security = mode_var.get() == "security"
        state = tk.DISABLED if is_security else tk.NORMAL
        # 预设下拉始终可点（含「不压缩」）；仅禁用质量/DPI/灰度
        for w in (quality_spin, dpi_spin, gray_chk):
            try:
                w.configure(state=state)
            except Exception:
                pass
        try:
            preset_combo.configure(state="readonly")
        except Exception:
            pass
        # 模式与预设互相呼应，避免「预设写着不压缩、模式却在压」或反过来
        if is_security and preset_key_var.get() != "none":
            preset_key_var.set("none")
            preset_hint.set(PRESETS["none"][2])
            try:
                preset_combo.current(preset_keys.index("none"))
            except Exception:
                pass
        elif (not is_security) and preset_key_var.get() == "none":
            preset_key_var.set("balanced")
            q, d, desc = PRESETS["balanced"]
            quality_var.set(q)
            dpi_var.set(d)
            preset_hint.set(desc)
            try:
                preset_combo.current(preset_keys.index("balanced"))
            except Exception:
                pass
        update_primary_action()

    mode_var.trace_add("write", on_mode_changed)
    # 初始同步放到主流程绑定完成后，见文末 update_primary_action_impl

    row4 = ttk.Frame(opt)
    row4.pack(fill=tk.X, pady=(6, 0))
    ttk.Label(row4, text="输出目录:").pack(side=tk.LEFT)

    out_entry = tk.Entry(row4, textvariable=out_dir_var)
    out_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4)
    default_entry_fg = out_entry.cget("foreground")

    def show_out_placeholder() -> None:
        nonlocal out_dir_is_placeholder
        out_dir_is_placeholder = True
        out_dir_var.set(OUT_DIR_PLACEHOLDER)
        out_entry.configure(foreground="#888888")

    def clear_out_placeholder() -> None:
        nonlocal out_dir_is_placeholder
        if out_dir_is_placeholder:
            out_dir_is_placeholder = False
            out_dir_var.set("")
            out_entry.configure(foreground=default_entry_fg)

    def get_selected_out_dir() -> Optional[Path]:
        if out_dir_is_placeholder:
            return None
        raw = out_dir_var.get().strip()
        if not raw or raw == OUT_DIR_PLACEHOLDER:
            return None
        return Path(raw).expanduser()

    def on_out_focus_in(_event=None) -> None:
        clear_out_placeholder()

    def on_out_focus_out(_event=None) -> None:
        if not out_dir_var.get().strip():
            show_out_placeholder()

    out_entry.bind("<FocusIn>", on_out_focus_in)
    out_entry.bind("<FocusOut>", on_out_focus_out)
    saved_out = str(prefs.get("out_dir", "") or "")
    if saved_out:
        out_dir_is_placeholder = False
        out_dir_var.set(saved_out)
        out_entry.configure(foreground=default_entry_fg)
    else:
        show_out_placeholder()

    def remember_recent_dir(path: Path | str | None) -> None:
        if not path:
            return
        try:
            p = Path(path).expanduser().resolve()
        except Exception:
            return
        if not p.is_dir():
            p = p.parent if p.parent.is_dir() else p
        if not p.is_dir():
            return
        s = str(p)
        recent_dirs[:] = [s] + [x for x in recent_dirs if x != s]
        recent_dirs[:] = recent_dirs[:5]
        refresh_recent_dirs_menu()

    def apply_out_dir(path: str) -> None:
        nonlocal out_dir_is_placeholder
        out_dir_is_placeholder = False
        out_dir_var.set(path)
        out_entry.configure(foreground=default_entry_fg)
        remember_recent_dir(path)
        status_var.set(f"输出目录已设为：{path}")

    def choose_out_dir() -> None:
        d = filedialog.askdirectory(title="选择输出目录 / 案件文件夹")
        if d:
            apply_out_dir(d)

    def reset_out_dir() -> None:
        show_out_placeholder()

    def refresh_recent_dirs_menu() -> None:
        recent_menu.delete(0, tk.END)
        valid = [d for d in recent_dirs if Path(d).is_dir()]
        if not valid:
            recent_menu.add_command(label="（暂无记录）", state=tk.DISABLED)
            return
        for d in valid:
            label = d if len(d) <= 48 else "…" + d[-47:]
            recent_menu.add_command(
                label=label, command=lambda path=d: apply_out_dir(path)
            )

    ttk.Button(row4, text="浏览…", command=choose_out_dir).pack(side=tk.LEFT, padx=(0, 4))
    ttk.Button(row4, text="默认(源目录)", command=reset_out_dir).pack(
        side=tk.LEFT, padx=(0, 4)
    )
    recent_menubtn = ttk.Menubutton(row4, text="最近案件目录")
    recent_menu = tk.Menu(recent_menubtn, tearoff=0)
    recent_menubtn["menu"] = recent_menu
    recent_menubtn.pack(side=tk.LEFT, padx=(0, 8))
    refresh_recent_dirs_menu()
    preview_btn = ttk.Button(row4, text="预览对比", width=10)
    preview_btn.pack(side=tk.LEFT)
    ttk.Label(
        row4,
        text="试压第 1 页，不保存",
        foreground="#888888",
    ).pack(side=tk.LEFT, padx=(6, 0))

    # ---- 合并/拆分页 ----
    ttk.Label(
        tab_merge,
        text="合并：按上方列表顺序合成一个 PDF（本页时底部主按钮即「合并」）。"
        "可用列表旁「上移/下移」或拖拽调整顺序。拆分请用本页按钮。",
        foreground="#555555",
        wraplength=820,
    ).pack(anchor=tk.W)
    merge_row = ttk.Frame(tab_merge)
    merge_row.pack(fill=tk.X, pady=(10, 0))
    merge_btn = ttk.Button(merge_row, text="合并列表中的 PDF…")
    merge_btn.pack(side=tk.LEFT)
    ttk.Label(
        merge_row,
        text="顺序 = 合并后页序",
        foreground="#888888",
    ).pack(side=tk.LEFT, padx=(10, 0))

    split_box = ttk.LabelFrame(tab_merge, text="拆分", padding=8)
    split_box.pack(fill=tk.X, pady=(10, 0))
    split_row = ttk.Frame(split_box)
    split_row.pack(fill=tk.X)
    ttk.Label(split_row, text="每").pack(side=tk.LEFT)
    ttk.Entry(split_row, textvariable=split_every_var, width=5).pack(side=tk.LEFT, padx=(4, 2))
    ttk.Label(split_row, text="页切开").pack(side=tk.LEFT, padx=(0, 8))
    split_btn = ttk.Button(split_row, text="等页拆分")
    split_btn.pack(side=tk.LEFT)
    split_manual_btn = ttk.Button(split_row, text="手动指定页码拆分…")
    split_manual_btn.pack(side=tk.LEFT, padx=(10, 0))
    ttk.Label(
        split_box,
        text="手动拆分可按范围各成一份、在指定页后切开，或把若干页抽成一个文件。",
        foreground="#666666",
        wraplength=800,
    ).pack(anchor=tk.W, pady=(6, 0))

    # ---- 页面工具页（与压缩解耦：默认互不影响）----
    ttk.Label(
        tab_tools,
        text="整理扫描件、加页码时用本页。底部主按钮在本页时会变成「开始整理」，"
        "只处理页面、不压画质。压缩时默认不会带上这里的选项，除非在「压缩与安全」勾选「同时应用」。",
        foreground="#555555",
        wraplength=840,
    ).pack(anchor=tk.W)

    tidy_box = ttk.LabelFrame(tab_tools, text="① 页面整理", padding=8)
    tidy_box.pack(fill=tk.X, pady=(8, 0))
    tidy_row = ttk.Frame(tidy_box)
    tidy_row.pack(fill=tk.X)
    ttk.Checkbutton(
        tidy_row,
        text="去掉空白页（扫描件里多出来的白页）",
        variable=remove_blank_var,
    ).pack(side=tk.LEFT, padx=(0, 18))
    ttk.Label(tidy_row, text="整本旋转:").pack(side=tk.LEFT)
    rotate_combo = ttk.Combobox(
        tidy_row,
        textvariable=rotate_display_var,
        values=[lab for lab, _v in ROTATE_LABELS],
        state="readonly",
        width=16,
    )
    rotate_combo.pack(side=tk.LEFT, padx=(4, 0))

    def on_rotate_selected(_event=None) -> None:
        rotate_var.set(rotate_label_to_value.get(rotate_display_var.get(), "0"))

    rotate_combo.bind("<<ComboboxSelected>>", on_rotate_selected)

    stamp_box = ttk.LabelFrame(tab_tools, text="② 页码与页眉", padding=8)
    stamp_box.pack(fill=tk.X, pady=(8, 0))

    pn_row = ttk.Frame(stamp_box)
    pn_row.pack(fill=tk.X)
    ttk.Label(pn_row, text="页码样式:").pack(side=tk.LEFT)
    page_num_combo = ttk.Combobox(
        pn_row,
        textvariable=page_num_display_var,
        values=page_num_labels,
        state="readonly",
        width=28,
    )
    page_num_combo.pack(side=tk.LEFT, padx=(4, 10))

    # 固定占位容器，避免“自定义页脚”显示时跑到预览下方
    custom_footer_slot = ttk.Frame(stamp_box)
    custom_footer_slot.pack(fill=tk.X)
    custom_footer_row = ttk.Frame(custom_footer_slot)
    ttk.Label(custom_footer_row, text="自定义页脚:").pack(side=tk.LEFT)
    custom_footer_entry = ttk.Entry(custom_footer_row, textvariable=footer_var)
    custom_footer_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4)
    insert_btns = ttk.Frame(custom_footer_row)
    insert_btns.pack(side=tk.LEFT)

    def _insert_footer_token(token: str) -> None:
        custom_footer_entry.insert(tk.INSERT, token)
        update_page_preview()

    ttk.Button(
        insert_btns, text="页码", width=5, command=lambda: _insert_footer_token("{page}")
    ).pack(side=tk.LEFT, padx=1)
    ttk.Button(
        insert_btns, text="总页", width=5, command=lambda: _insert_footer_token("{total}")
    ).pack(side=tk.LEFT, padx=1)
    ttk.Button(
        insert_btns, text="文件名", width=6, command=lambda: _insert_footer_token("{name}")
    ).pack(side=tk.LEFT, padx=1)

    header_row = ttk.Frame(stamp_box)
    header_row.pack(fill=tk.X, pady=(8, 0))
    ttk.Checkbutton(
        header_row, text="添加页眉", variable=header_enable_var, command=lambda: sync_header_ui()
    ).pack(side=tk.LEFT)
    header_entry = ttk.Entry(header_row, textvariable=header_var)
    header_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4)

    header_quick = ttk.Frame(stamp_box)
    header_quick.pack(fill=tk.X, pady=(4, 0))
    ttk.Label(header_quick, text="常用页眉:", foreground="#666666").pack(side=tk.LEFT)

    def _set_header_preset(text: str) -> None:
        header_enable_var.set(True)
        header_var.set(text)
        sync_header_ui()
        update_page_preview()

    for label, value in (
        ("律所名", "广西瀛桂律师事务所"),
        ("文件名", "{name}"),
        ("密件", "密件 · 仅供本案使用"),
    ):
        ttk.Button(
            header_quick,
            text=label,
            width=8,
            command=lambda v=value: _set_header_preset(v),
        ).pack(side=tk.LEFT, padx=2)

    preview_row = ttk.Frame(stamp_box)
    preview_row.pack(fill=tk.X, pady=(8, 0))
    ttk.Label(preview_row, text="效果预览:", foreground="#555555").pack(side=tk.LEFT)
    ttk.Label(
        preview_row, textvariable=page_preview_var, foreground="#1D4ED8"
    ).pack(side=tk.LEFT, padx=(6, 0))

    def _sync_page_num_style_from_display() -> None:
        """防止 Combobox 只改了显示值、未触发事件导致样式不同步。"""
        lab = page_num_display_var.get()
        key = page_num_key_by_label.get(lab)
        if key:
            page_num_style_var.set(key)

    def _resolve_footer_template() -> str:
        _sync_page_num_style_from_display()
        key = page_num_style_var.get() or "none"
        if key == "none":
            return ""
        if key == "custom":
            return footer_var.get()
        return page_num_template_by_key.get(key) or ""

    def _resolve_header_text() -> str:
        # 严格尊重「添加页眉」勾选：默认不添加，未勾选即使输入框有缓存文字也不写入
        if not header_enable_var.get():
            return ""
        return header_var.get()

    def update_page_preview(*_args) -> None:
        sample_name = next(
            (p.stem for p in files if path_kind(p) == KIND_PDF),
            files[0].stem if files else "证据目录",
        )
        header_txt = header_var.get() if header_enable_var.get() else ""
        footer_txt = _resolve_footer_template()
        parts = []
        if header_txt:
            parts.append(
                "页眉「"
                + _format_label(header_txt, 3, 12, sample_name)
                + "」"
            )
        if footer_txt:
            parts.append(
                "页脚「"
                + _format_label(footer_txt, 3, 12, sample_name)
                + "」"
            )
        if not parts:
            page_preview_var.set("（当前不添加页眉/页码）")
        else:
            page_preview_var.set("　·　".join(parts) + "　（示例第3/12页）")

    def sync_header_ui() -> None:
        header_entry.configure(
            state=tk.NORMAL if header_enable_var.get() else tk.DISABLED
        )
        update_page_preview()

    def on_page_num_selected(_event=None) -> None:
        lab = page_num_display_var.get()
        key = page_num_key_by_label.get(lab, "none")
        page_num_style_var.set(key)
        tmpl = page_num_template_by_key.get(key)
        if key == "custom":
            custom_footer_row.pack(fill=tk.X, pady=(6, 0))
            if not footer_var.get().strip():
                footer_var.set("第 {page} 页 / 共 {total} 页")
        else:
            custom_footer_row.pack_forget()
            if tmpl:
                footer_var.set(tmpl)
            elif key == "none":
                footer_var.set("")
        update_page_preview()


    page_num_combo.bind("<<ComboboxSelected>>", on_page_num_selected)
    header_var.trace_add("write", lambda *_: update_page_preview())
    footer_var.trace_add("write", lambda *_: update_page_preview())
    on_page_num_selected()
    sync_header_ui()

    tools_action = ttk.Frame(tab_tools)
    tools_action.pack(fill=tk.X, pady=(10, 0))
    tools_apply_btn = ttk.Button(
        tools_action, text="开始整理（不压缩画质）", width=22
    )
    tools_apply_btn.pack(side=tk.LEFT)
    ttk.Label(
        tools_action,
        text="与底部主按钮相同：只做本页勾选项，不改变清晰度。",
        foreground="#666666",
    ).pack(side=tk.LEFT, padx=(10, 0))

    # ---- 转换页（与上方统一列表共用，不再单独占一份列表）----
    ttk.Label(
        tab_convert,
        text="图片/Word 与 PDF 都在上方同一列表（带类型标记）。"
        "本页只负责转换；Word 需本机安装 LibreOffice 或 Microsoft Word。"
        "本页时底部主按钮为「开始转换」。",
        foreground="#555555",
        wraplength=820,
    ).pack(anchor=tk.W)
    convert_row = ttk.Frame(tab_convert)
    convert_row.pack(fill=tk.X, pady=(10, 0))
    convert_btn = ttk.Button(convert_row, text="添加图片/Word…")
    convert_btn.pack(side=tk.LEFT)
    images_pdf_btn = ttk.Button(convert_row, text="图片 → 合并为 PDF")
    images_pdf_btn.pack(side=tk.LEFT, padx=(8, 0))
    office_pdf_btn = ttk.Button(convert_row, text="Word → PDF")
    office_pdf_btn.pack(side=tk.LEFT, padx=(8, 0))
    convert_summary_var = tk.StringVar(value="上方列表中暂无图片或 Word")
    ttk.Label(
        tab_convert, textvariable=convert_summary_var, foreground="#555555"
    ).pack(anchor=tk.W, pady=(10, 0))
    ttk.Label(
        tab_convert,
        text="转换生成的 PDF 会回到上方列表，可接着压缩或合并。",
        foreground="#888888",
    ).pack(anchor=tk.W, pady=(4, 0))

    # ---- 4. 顶部：统一待处理列表（可伸缩，支持直接拖入）----
    file_frame = ttk.LabelFrame(
        main, text="待处理文件（PDF / 图片 / Word，可拖入文件夹）", padding=8
    )
    file_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

    # 拖放高亮边框容器
    drop_border = tk.Frame(file_frame, bg="#C8CDD5", padx=2, pady=2)
    drop_border.pack(fill=tk.BOTH, expand=True)

    list_inner = tk.Frame(drop_border)
    list_inner.pack(fill=tk.BOTH, expand=True)

    listbox = tk.Listbox(
        list_inner,
        selectmode=tk.EXTENDED,
        height=7,
        borderwidth=0,
        highlightthickness=0,
    )
    list_bg = listbox.cget("background")
    list_inner.configure(bg=list_bg)
    scroll = ttk.Scrollbar(list_inner, orient=tk.VERTICAL, command=listbox.yview)
    listbox.configure(yscrollcommand=scroll.set)
    listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    scroll.pack(side=tk.RIGHT, fill=tk.Y)

    # 空列表时的居中拖放引导提示
    empty_hint = tk.Label(
        list_inner,
        text="将 PDF / 图片 / Word 或文件夹拖到此处\n"
        "全部进入同一列表（带类型标记），拖入后可选「接下来想做什么」",
        fg="#888888",
        bg=list_bg,
        justify=tk.CENTER,
    )

    # 拖动经过时的醒目提示条
    drag_banner = tk.Label(
        list_inner,
        text="松开鼠标，添加到待处理列表",
        fg="#1D4ED8",
        bg="#DBEAFE",
        font=("", 12, "bold"),
        pady=8,
    )

    btn_row = ttk.Frame(file_frame)
    btn_row.pack(fill=tk.X, pady=(8, 0))

    count_var = tk.StringVar(value="共 0 个文件")

    def log_line(text: str) -> None:
        log.configure(state=tk.NORMAL)
        log.insert(tk.END, text + "\n")
        log.see(tk.END)
        log.configure(state=tk.DISABLED)

    def refresh_convert_summary() -> None:
        n_img = len(iter_images())
        n_doc = len(iter_office_docs())
        if n_img or n_doc:
            bits = []
            if n_img:
                bits.append(f"{n_img} 张图片")
            if n_doc:
                bits.append(f"{n_doc} 个 Word/文档")
            convert_summary_var.set(
                "上方列表待转换：" + "、".join(bits) + "（与 PDF 在同一列表）"
            )
        else:
            convert_summary_var.set("上方列表中暂无图片或 Word（可点「添加图片/Word…」）")

    def refresh_list() -> None:
        listbox.delete(0, tk.END)
        total_bytes = 0
        locked = 0
        restricted = 0
        n_pdf = n_img = n_doc = 0
        for f in files:
            kind = path_kind(f)
            if kind == KIND_PDF:
                n_pdf += 1
            elif kind == KIND_IMAGE:
                n_img += 1
            elif kind == KIND_OFFICE:
                n_doc += 1
            if f.exists():
                sz = f.stat().st_size
                total_bytes += sz
                size_str = human_size(sz)
            else:
                size_str = "?"
            kind_badge = KIND_LABELS.get(kind, "文件")
            sec_badge = ""
            if kind == KIND_PDF:
                info = file_security.get(f) or PdfSecurityInfo()
                if info.label:
                    sec_badge = f"[{info.label}] "
                if info.needs_password:
                    locked += 1
                elif info.has_restrictions:
                    restricted += 1
            listbox.insert(
                tk.END,
                f"[{kind_badge}] {sec_badge}{f.name}  ({size_str})  —  {f.parent}",
            )

        if files:
            empty_hint.place_forget()
            bits = []
            if n_pdf:
                bits.append(f"{n_pdf} 个 PDF")
            if n_img:
                bits.append(f"{n_img} 张图")
            if n_doc:
                bits.append(f"{n_doc} 个 Word")
            if locked:
                bits.append(f"{locked} 个需密码")
            if restricted:
                bits.append(f"{restricted} 个有权限限制")
            type_bits = "，".join(bits)
            count_var.set(
                f"共 {len(files)} 个（{human_size(total_bytes)}"
                + (f"；{type_bits}" if type_bits else "")
                + "）"
            )
        else:
            empty_hint.place(relx=0.5, rely=0.5, anchor=tk.CENTER)
            count_var.set("共 0 个文件")
        refresh_convert_summary()
        refresh_result_btn_state()
        try:
            update_page_preview()
        except Exception:
            pass
        try:
            refresh_security_warning()
        except Exception:
            pass
        update_primary_action()
        refresh_intent_chips()

    def add_paths(
        raw_paths: Iterable[str | Path],
        source: str = "添加",
        *,
        auto_hints: bool = True,
    ) -> dict:
        empty = {
            "added": 0,
            "convert_added": 0,
            "duplicates": 0,
            "new_pdfs": [],
            "dirs": [],
        }
        if busy.get():
            status_var.set("正在处理中，请稍后再添加文件。")
            return empty
        added_pdf = 0
        convert_added = 0
        duplicates = 0
        existing = {f.resolve() for f in files}
        new_pdfs: list[Path] = []
        scanned_dirs: list[Path] = []

        def _append_item(item: Path, *, as_pdf: bool) -> None:
            nonlocal added_pdf, convert_added, duplicates
            key = item.resolve()
            if key in existing:
                duplicates += 1
                return
            files.append(item)
            existing.add(key)
            if as_pdf:
                new_pdfs.append(item)
                added_pdf += 1
            else:
                convert_added += 1

        for raw in raw_paths:
            p = Path(raw).expanduser()
            if not p.exists():
                continue
            p = p.resolve()
            if p.is_dir():
                scanned_dirs.append(p)
                for pdf in collect_pdfs([p], recursive=True):
                    _append_item(pdf, as_pdf=True)
                imgs, docs = collect_convertible([p], recursive=True)
                for item in imgs + docs:
                    _append_item(item.resolve(), as_pdf=False)
            elif p.is_file() and p.name.startswith("._"):
                continue
            elif p.is_file() and path_kind(p) == KIND_PDF:
                _append_item(p, as_pdf=True)
            elif p.is_file() and path_kind(p) in (KIND_IMAGE, KIND_OFFICE):
                _append_item(p, as_pdf=False)

        for pdf in new_pdfs:
            file_security[pdf] = inspect_pdf_security(pdf)

        refresh_list()
        if convert_added and not added_pdf:
            try:
                notebook.select(tab_convert)
            except Exception:
                pass
        parts: list[str] = []
        if added_pdf:
            parts.append(f"已{source} {added_pdf} 个 PDF")
        if convert_added:
            parts.append(f"已{source} {convert_added} 个图片/文档")
        if duplicates:
            parts.append(f"跳过 {duplicates} 个重复文件")
        need_pw = sum(
            1 for p in new_pdfs if (file_security.get(p) or PdfSecurityInfo()).needs_password
        )
        if need_pw:
            parts.append(f"其中 {need_pw} 个需要打开密码")

        # 涉密默认更稳妥：新加入加密/受限文件且当前为「移除」时，自动改为「保留」
        sensitive_new = [
            p
            for p in new_pdfs
            if (file_security.get(p) or PdfSecurityInfo()).needs_password
            or (file_security.get(p) or PdfSecurityInfo()).has_encryption
            or (file_security.get(p) or PdfSecurityInfo()).has_restrictions
        ]
        if auto_hints and sensitive_new and security_var.get() == SECURITY_REMOVE:
            set_security_policy(
                SECURITY_KEEP,
                announce=(
                    f"检测到 {len(sensitive_new)} 个加密/受限 PDF，"
                    "已自动改为「保留原文件密码」（涉密更稳妥）。"
                    "若确认可明文分享，请手动改回「移除」或点意图「去掉密码」。"
                ),
            )
            parts.append("已改输出安全为「保留密码」")

        if parts:
            msg = "，".join(parts) + "。"
            status_var.set(msg)
            log_line(msg)
        refresh_security_warning()

        # 扫描件粗判：多数像扫描且当前为智能压缩时，询问是否切到整页重绘
        if auto_hints and new_pdfs and mode_var.get() == "smart":
            scan_hits = [
                p
                for p in new_pdfs
                if estimate_pdf_is_scan(p, open_password_var.get())
            ]
            if scan_hits and len(scan_hits) >= max(1, (len(new_pdfs) + 1) // 2):
                names = "、".join(p.name for p in scan_hits[:3])
                more = f" 等 {len(scan_hits)} 个" if len(scan_hits) > 3 else ""
                if messagebox.askyesno(
                    APP_NAME,
                    f"检测到可能是扫描件：{names}{more}。\n\n"
                    "建议改用「整页重绘（扫描件）」模式，压缩效果通常更好。\n"
                    "是否现在切换？",
                ):
                    mode_var.set("rebuild")
                    log_line("已按建议切换为「整页重绘（扫描件）」模式。")
                else:
                    log_line(
                        f"扫描件建议：{len(scan_hits)} 个文件像扫描件，仍使用智能压缩。"
                    )

        if added_pdf or convert_added:
            refresh_intent_chips()
            update_primary_action()

        return {
            "added": added_pdf,
            "convert_added": convert_added,
            "duplicates": duplicates,
            "new_pdfs": list(new_pdfs),
            "dirs": list(scanned_dirs),
        }

    def describe_immediate_action() -> str:
        tab = current_tab_key()
        if tab == "merge":
            return "合并列表中的 PDF（将按文件名排序）"
        if tab == "tools":
            return "整理列表中的 PDF（不压缩画质，使用当前整理选项）"
        if tab == "convert":
            return ""
        preset_lab = PRESET_LABELS.get(preset_key_var.get(), preset_key_var.get())
        return (
            f"按当前压缩设置处理（预设：{preset_lab}；"
            f"安全：{SECURITY_LABELS.get(security_var.get(), '')}）"
        )

    def run_immediate_batch(*, prefer_out_dir: Optional[str] = None) -> None:
        """对当前列表按页签主操作立即处理（由「添加文件夹后询问」触发）。"""
        if busy.get():
            return
        tab = current_tab_key()
        if tab == "convert":
            messagebox.showinfo(
                APP_NAME,
                "当前在「图片 / Word 转 PDF」页。请先切到压缩/整理/合并页，或只用本页转换按钮。",
            )
            return
        if not iter_pdfs():
            messagebox.showinfo(APP_NAME, "列表中没有 PDF，请先添加或转换。")
            return
        if prefer_out_dir:
            apply_out_dir(prefer_out_dir)
            remember_recent_dir(prefer_out_dir)
        files.sort(key=lambda p: (path_kind(p) != KIND_PDF, p.name.lower()))
        refresh_list()
        log_line("已按类型与文件名排序，开始立即处理…")
        if tab == "merge":
            notebook.select(tab_merge)
            update_primary_action()
            if len(iter_pdfs()) >= 2:
                run_merge()
            else:
                messagebox.showinfo(APP_NAME, "合并至少需要 2 个 PDF。")
            return
        if tab == "tools":
            notebook.select(tab_tools)
            update_primary_action()
            apply_page_tools_only()
            return
        notebook.select(tab_compress)
        update_primary_action()
        start_compress()

    def maybe_offer_immediate_process(info: dict) -> None:
        """从文件夹加入 PDF 后，询问是否立即按当前设置处理。"""
        added = int(info.get("added") or 0)
        dirs = list(info.get("dirs") or [])
        if added < 1 or not dirs or busy.get():
            return
        action = describe_immediate_action()
        if not action:
            return
        folder = str(dirs[0])
        out_tip = f"\n· 若选择立即处理，输出目录将设为：\n  {folder}"
        if messagebox.askyesno(
            APP_NAME,
            f"已加入 {added} 个 PDF。\n\n"
            f"是否立即按当前设置开始处理？\n"
            f"· {action}{out_tip}\n\n"
            "选「否」则只加入列表，稍后手动处理。",
        ):
            run_immediate_batch(prefer_out_dir=folder)

    def add_files() -> None:
        paths = filedialog.askopenfilenames(
            title="选择 PDF",
            filetypes=[("PDF 文件", "*.pdf *.PDF"), ("所有文件", "*.*")],
        )
        if paths:
            add_paths(paths, source="添加")

    def add_folder() -> None:
        folder = filedialog.askdirectory(title="选择包含 PDF 的文件夹")
        if not folder:
            return
        info = add_paths([folder], source="扫描添加")
        if int(info.get("added") or 0) <= 0 and int(info.get("convert_added") or 0) <= 0:
            messagebox.showinfo(APP_NAME, "该文件夹下没有找到 PDF / 图片 / Word。")
            return
        maybe_offer_immediate_process(info)

    def remove_selected() -> None:
        selected = list(listbox.curselection())
        for i in reversed(selected):
            removed = files.pop(i)
            file_security.pop(removed, None)
        refresh_list()

    def clear_files() -> None:
        files.clear()
        file_security.clear()
        refresh_list()

    def on_drag_enter() -> None:
        drop_border.configure(bg="#2563EB")
        drag_banner.place(relx=0.5, rely=0.14, anchor=tk.CENTER, relwidth=0.92)

    def on_drag_leave() -> None:
        drop_border.configure(bg="#C8CDD5")
        drag_banner.place_forget()

    def on_drop_paths(paths: list[str]) -> None:
        on_drag_leave()
        info = add_paths(paths, source="拖入")
        maybe_offer_immediate_process(info)

    listbox.bind("<BackSpace>", lambda _e: remove_selected())
    listbox.bind("<Delete>", lambda _e: remove_selected())

    def move_selected(delta: int) -> None:
        sel = list(listbox.curselection())
        if not sel:
            return
        # 保持相对顺序整体平移
        if delta < 0:
            for i in sel:
                j = i + delta
                if j < 0 or j in sel:
                    continue
                files[i], files[j] = files[j], files[i]
        else:
            for i in reversed(sel):
                j = i + delta
                if j >= len(files) or j in sel:
                    continue
                files[i], files[j] = files[j], files[i]
        refresh_list()
        new_sel = [min(max(0, i + delta), len(files) - 1) for i in sel]
        listbox.selection_clear(0, tk.END)
        for i in new_sel:
            listbox.selection_set(i)
        if new_sel:
            listbox.see(new_sel[0])

    _drag_index: dict[str, Optional[int]] = {"i": None}

    def on_list_drag_start(event) -> None:
        _drag_index["i"] = listbox.nearest(event.y)

    def on_list_drag_motion(event) -> None:
        i = _drag_index["i"]
        if i is None or not files:
            return
        j = listbox.nearest(event.y)
        j = max(0, min(j, len(files) - 1))
        if j == i:
            return
        files.insert(j, files.pop(i))
        _drag_index["i"] = j
        refresh_list()
        listbox.selection_clear(0, tk.END)
        listbox.selection_set(j)
        listbox.activate(j)

    def on_list_drag_end(_event=None) -> None:
        _drag_index["i"] = None

    listbox.bind("<ButtonPress-1>", on_list_drag_start, add="+")
    listbox.bind("<B1-Motion>", on_list_drag_motion, add="+")
    listbox.bind("<ButtonRelease-1>", on_list_drag_end, add="+")
    listbox.bind("<Alt-Up>", lambda _e: move_selected(-1))
    listbox.bind("<Alt-Down>", lambda _e: move_selected(1))

    add_file_btn = ttk.Button(btn_row, text="添加文件", command=add_files)
    add_file_btn.pack(side=tk.LEFT, padx=(0, 6))
    add_dir_btn = ttk.Button(btn_row, text="添加文件夹", command=add_folder)
    add_dir_btn.pack(side=tk.LEFT, padx=(0, 6))
    rm_btn = ttk.Button(btn_row, text="移除选中", command=remove_selected)
    rm_btn.pack(side=tk.LEFT, padx=(0, 6))
    clear_btn = ttk.Button(btn_row, text="清空", command=clear_files)
    clear_btn.pack(side=tk.LEFT, padx=(0, 6))
    up_btn = ttk.Button(btn_row, text="上移", width=4, command=lambda: move_selected(-1))
    up_btn.pack(side=tk.LEFT, padx=(0, 4))
    down_btn = ttk.Button(btn_row, text="下移", width=4, command=lambda: move_selected(1))
    down_btn.pack(side=tk.LEFT)
    ttk.Label(btn_row, textvariable=count_var, foreground="#555555").pack(side=tk.RIGHT)

    def refresh_result_btn_state() -> None:
        has_result = bool(last_output_files) or (
            last_output_dir is not None and last_output_dir.exists()
        )
        chosen = get_selected_out_dir()
        has_out = bool(chosen and chosen.exists())
        has_src = bool(files)
        if busy.get():
            result_btn.configure(state=tk.DISABLED)
        elif has_result or has_out or has_src:
            result_btn.configure(state=tk.NORMAL)
        else:
            result_btn.configure(state=tk.DISABLED)

    def open_result_location() -> None:
        """优先定位最近生成的文件；否则打开输出目录 / 源文件目录。"""
        if last_output_files:
            target = last_output_files[0]
            if target.exists():
                _reveal_in_file_manager(target)
                return
        if last_output_dir and last_output_dir.exists():
            _open_in_file_manager(last_output_dir)
            return
        chosen = get_selected_out_dir()
        if chosen and chosen.exists():
            _open_in_file_manager(chosen)
            return
        if files:
            _open_in_file_manager(files[0].parent)
            return
        messagebox.showinfo(APP_NAME, "还没有可打开的结果或输出目录。")

    def require_pdfs(min_count: int = 1) -> list[Path]:
        pdfs = iter_pdfs()
        if len(pdfs) < min_count:
            tip = "请先在上方列表添加 PDF。" if min_count <= 1 else f"至少需要 {min_count} 个 PDF。"
            messagebox.showinfo(APP_NAME, tip)
            return []
        return pdfs

    def persist_prefs() -> None:
        out = get_selected_out_dir()
        save_prefs(
            {
                "preset": preset_key_var.get(),
                "mode": mode_var.get(),
                "quality": int(quality_var.get() or 72),
                "dpi": int(dpi_var.get() or 150),
                "grayscale": bool(gray_var.get()),
                "remove_metadata": bool(meta_var.get()),
                "security": security_var.get(),
                "target_enable": bool(target_enable_var.get()),
                "target_mb": target_mb_var.get(),
                "overwrite": bool(overwrite_var.get()),
                "backup": bool(backup_var.get()),
                "remove_blank": bool(remove_blank_var.get()),
                "rotate": rotate_var.get(),
                "header_enable": bool(header_enable_var.get()),
                "header": header_var.get(),
                "footer": footer_var.get(),
                "page_num_style": page_num_style_var.get(),
                "apply_tools_with_compress": bool(apply_tools_with_compress_var.get()),
                "split_every": split_every_var.get(),
                "out_dir": str(out) if out else "",
                "recent_dirs": list(recent_dirs),
            }
        )

    def set_busy(flag: bool) -> None:
        busy.set(flag)
        state = tk.DISABLED if flag else tk.NORMAL
        for btn in (
            add_file_btn,
            add_dir_btn,
            rm_btn,
            clear_btn,
            up_btn,
            down_btn,
            start_btn,
            preview_btn,
            result_btn,
            merge_btn,
            split_btn,
            split_manual_btn,
            convert_btn,
            images_pdf_btn,
            office_pdf_btn,
            tools_apply_btn,
        ):
            btn.configure(state=state)
        chips = globals_ui.get("intent_chip_btns")
        if isinstance(chips, dict):
            for btn in chips.values():
                try:
                    btn.configure(state=state)
                except Exception:
                    pass
        if not flag:
            refresh_result_btn_state()
        update_primary_action()

    def remember_outputs(paths: Iterable[Path | str]) -> None:
        nonlocal last_output_dir
        outs = [Path(p) for p in paths if p]
        if not outs:
            return
        last_output_files.clear()
        last_output_files.extend(outs)
        last_output_dir = outs[0].parent if outs[0].is_file() else outs[0]
        remember_recent_dir(last_output_dir)
        refresh_result_btn_state()

    def offer_reveal_after_done(summary: str, outputs: list[Path]) -> None:
        remember_outputs(outputs)
        if not outputs:
            messagebox.showinfo(APP_NAME, summary)
            return
        show = messagebox.askyesno(
            APP_NAME,
            f"{summary}\n\n是否在访达/资源管理器中显示生成的文件？",
        )
        if show:
            _reveal_in_file_manager(outputs[0])

    def ask_open_password(pdf: Path, wrong: bool = False) -> tuple[Optional[str], bool]:
        """
        弹窗询问打开密码。
        返回 (password 或 None, remember_for_rest)。
        None 表示跳过该文件；空字符串且用户点取消则跳过。
        """
        dlg = tk.Toplevel(root)
        dlg.title("需要打开密码")
        dlg.transient(root)
        dlg.grab_set()
        dlg.resizable(False, False)

        tip = (
            f"密码不正确，请重新输入：\n{pdf.name}"
            if wrong
            else f"该 PDF 已加密，请输入打开密码：\n{pdf.name}"
        )
        ttk.Label(dlg, text=tip, justify=tk.LEFT).pack(
            padx=16, pady=(14, 8), anchor=tk.W
        )

        pw_var = tk.StringVar(value="")
        remember_var = tk.BooleanVar(value=True)
        result: dict[str, object] = {"password": None, "remember": True, "action": "skip"}

        entry = ttk.Entry(dlg, textvariable=pw_var, show="*", width=28)
        entry.pack(padx=16, fill=tk.X)
        entry.focus_set()

        ttk.Checkbutton(
            dlg, text="记住此密码并尝试用于后续加密文件", variable=remember_var
        ).pack(padx=16, pady=(8, 4), anchor=tk.W)

        btn_row = ttk.Frame(dlg)
        btn_row.pack(fill=tk.X, padx=16, pady=(8, 14))

        def finish(action: str) -> None:
            result["action"] = action
            result["password"] = pw_var.get()  # 不 strip，保留原样
            result["remember"] = bool(remember_var.get())
            dlg.destroy()

        ttk.Button(btn_row, text="跳过此文件", command=lambda: finish("skip")).pack(
            side=tk.LEFT
        )
        ttk.Button(btn_row, text="取消任务", command=lambda: finish("cancel")).pack(
            side=tk.LEFT, padx=(8, 0)
        )
        ttk.Button(btn_row, text="继续", command=lambda: finish("ok")).pack(side=tk.RIGHT)

        dlg.bind("<Return>", lambda _e: finish("ok"))
        dlg.bind("<Escape>", lambda _e: finish("skip"))

        # 居中到主窗口
        dlg.update_idletasks()
        try:
            x = root.winfo_rootx() + (root.winfo_width() - dlg.winfo_width()) // 2
            y = root.winfo_rooty() + (root.winfo_height() - dlg.winfo_height()) // 3
            dlg.geometry(f"+{x}+{y}")
        except Exception:
            pass

        root.wait_window(dlg)

        action = str(result.get("action") or "skip")
        if action == "cancel":
            return None, False  # 特殊：调用方用 sentinel
        if action != "ok":
            return "", False  # 空串表示跳过
        pw = str(result.get("password") or "")
        if not pw:
            return "", False
        return pw, bool(result.get("remember"))

    def start_compress(*, force_page_tools: Optional[bool] = None) -> None:
        """压缩/安全处理。默认不带整理页选项；force_page_tools 或勾选「同时应用」时才带上。"""
        nonlocal last_output_dir
        if busy.get():
            return
        work_list = require_pdfs(1)
        if not work_list:
            return

        mode = mode_var.get()
        security = security_var.get() or SECURITY_REMOVE
        new_pw = new_password_var.get()  # 不 strip
        if security == SECURITY_SET:
            if not new_pw:
                messagebox.showerror(APP_NAME, "请填写输出文件的新密码。")
                return
            if new_pw != new_password2_var.get():
                messagebox.showerror(APP_NAME, "两次输入的新密码不一致。")
                return

        try:
            q_val = max(1, min(95, int(quality_var.get())))
            dpi_val = max(36, min(600, int(dpi_var.get())))
        except Exception:
            messagebox.showerror(APP_NAME, "质量或 DPI 请输入有效整数。")
            return

        page_from = None
        page_to = None
        try:
            if page_from_var.get().strip():
                page_from = max(1, int(page_from_var.get().strip()))
            if page_to_var.get().strip():
                page_to = max(1, int(page_to_var.get().strip()))
        except Exception:
            messagebox.showerror(APP_NAME, "页码范围请输入有效整数。")
            return

        target_mb = None
        if target_enable_var.get():
            try:
                target_mb = float(target_mb_var.get().strip())
                if target_mb <= 0:
                    raise ValueError
            except Exception:
                messagebox.showerror(APP_NAME, "目标体积请输入大于 0 的数字（单位 MB）。")
                return

        use_page_tools = (
            True
            if force_page_tools is True
            else False
            if force_page_tools is False
            else bool(apply_tools_with_compress_var.get())
        )
        if use_page_tools:
            try:
                rotate_val = int(rotate_var.get() or 0)
            except Exception:
                rotate_val = 0
            footer_text = _resolve_footer_template()
            header_text = _resolve_header_text()
            remove_blank = bool(remove_blank_var.get())
            if header_text or footer_text:
                log_line(
                    f"将写入页眉/页脚：页眉={header_text or '（无）'}；"
                    f"页脚={footer_text or '（无）'}"
                )
        else:
            rotate_val = 0
            footer_text = ""
            header_text = ""
            remove_blank = False

        base_options = CompressOptions(
            quality=q_val,
            dpi=dpi_val,
            mode=mode,
            grayscale=bool(gray_var.get()) if mode != "security" else False,
            remove_metadata=bool(meta_var.get()),
            page_from=page_from,
            page_to=page_to,
            password=open_password_var.get(),  # 不 strip
            security=security,
            new_password=new_pw,
            allow_print=bool(allow_print_var.get()),
            allow_copy=bool(allow_copy_var.get()),
            target_size_mb=target_mb,
            overwrite=bool(overwrite_var.get()),
            backup=bool(backup_var.get()),
            remove_blank_pages=remove_blank,
            rotate=rotate_val,
            header_text=header_text,
            footer_text=footer_text,
            add_page_numbers=False,  # 已由 footer_text 表达
        )
        out_dir = get_selected_out_dir()  # 未填则为 None -> 默认源文件所在目录
        suffix = _default_suffix(base_options)
        compress_fn = (
            compress_pdf_to_target if base_options.target_size_mb else compress_pdf
        )
        persist_prefs()

        set_busy(True)
        prog.configure(value=0)
        log_line(
            f"安全策略：{SECURITY_LABELS.get(security, security)}；模式：{mode}"
        )
        if out_dir is None:
            log_line("输出目录：默认（各源文件所在目录）")
        else:
            log_line(f"输出目录：{out_dir}")

        worker_queue: queue.SimpleQueue[tuple[str, object]] = queue.SimpleQueue()
        password_response: queue.SimpleQueue[tuple[Optional[str], bool, str]] = (
            queue.SimpleQueue()
        )

        def poll_worker_queue() -> None:
            done = False
            try:
                while True:
                    kind, payload = worker_queue.get_nowait()
                    if kind == "progress":
                        val, text = payload  # type: ignore[misc]
                        prog.configure(value=val)
                        status_var.set(text)
                    elif kind == "log":
                        log_line(str(payload))
                    elif kind == "need_password":
                        pdf_path, wrong = payload  # type: ignore[misc]
                        pw, remember = ask_open_password(
                            Path(pdf_path), wrong=bool(wrong)
                        )
                        if pw is None:
                            # 取消任务
                            password_response.put((None, False, "cancel"))
                        elif pw == "":
                            password_response.put(("", False, "skip"))
                        else:
                            if remember and pw not in remembered_passwords:
                                remembered_passwords.append(pw)
                            open_password_var.set(pw)
                            password_response.put((pw, remember, "ok"))
                    elif kind == "done":
                        if isinstance(payload, tuple) and len(payload) == 2:
                            summary, outs = payload  # type: ignore[misc]
                            summary_s = str(summary)
                            out_list = [Path(p) for p in (outs or [])]  # type: ignore[misc]
                        else:
                            summary_s = str(payload)
                            out_list = []
                        status_var.set(summary_s)
                        log_line(summary_s)
                        prog.configure(value=100)
                        set_busy(False)
                        offer_reveal_after_done(summary_s, out_list)
                        done = True
                    elif kind == "error":
                        log_line(str(payload))
                        set_busy(False)
                        messagebox.showerror(APP_NAME, "发生错误，详见日志。")
                        done = True
            except queue.Empty:
                pass
            if not done:
                try:
                    if root.winfo_exists():
                        root.after(40, poll_worker_queue)
                except Exception:
                    pass

        def resolve_password(pdf: Path, current: str) -> tuple[Optional[str], str]:
            """
            尝试当前密码与会话记住的密码；仍失败则请求 UI 弹窗。
            返回 (password 或 None, action) action: ok|skip|cancel
            """
            candidates: list[str] = []
            if current:
                candidates.append(current)
            for pw in remembered_passwords:
                if pw and pw not in candidates:
                    candidates.append(pw)

            for pw in candidates:
                try:
                    doc = _open_doc(pdf, pw)
                    doc.close()
                    return pw, "ok"
                except PasswordRequiredError:
                    continue
                except Exception:
                    break

            # 需要弹窗；循环直到成功、跳过或取消
            wrong = bool(candidates)
            while True:
                worker_queue.put(("need_password", (str(pdf), wrong)))
                pw, _remember, action = password_response.get()
                if action == "cancel":
                    return None, "cancel"
                if action == "skip" or not pw:
                    return None, "skip"
                try:
                    doc = _open_doc(pdf, pw)
                    doc.close()
                    return pw, "ok"
                except PasswordRequiredError:
                    wrong = True
                    continue
                except Exception as e:
                    worker_queue.put(("log", f"  打开失败 — {e}"))
                    return None, "skip"

        def worker() -> None:
            nonlocal last_output_dir
            total = len(work_list)
            ok = 0
            total_in = 0
            total_out = 0
            used_outputs: set[Path] = set()
            first_out_dir: Optional[Path] = None
            ok_outputs: list[Path] = []
            cancelled = False

            try:
                for i, pdf in enumerate(work_list):
                    out = default_output_for(
                        pdf, out_dir, suffix=suffix, used_outputs=used_outputs
                    )
                    if first_out_dir is None:
                        first_out_dir = out.parent

                    def progress(ratio: float, msg: str, index=i, path=pdf) -> None:
                        overall = (index + ratio) / total * 100
                        worker_queue.put(
                            (
                                "progress",
                                (overall, f"[{index + 1}/{total}] {path.name}: {msg}"),
                            )
                        )

                    worker_queue.put(("log", f"开始: {pdf.name}"))

                    info = file_security.get(pdf) or inspect_pdf_security(pdf)
                    file_pw = base_options.password
                    if info.needs_password:
                        pw, action = resolve_password(pdf, file_pw)
                        if action == "cancel":
                            cancelled = True
                            worker_queue.put(("log", "  已取消后续任务"))
                            break
                        if action == "skip" or pw is None:
                            worker_queue.put(("log", "  已跳过（未提供密码）"))
                            continue
                        file_pw = pw

                    # 必须完整复制 base_options：此前漏传 header/footer/rotate 等，
                    # 会导致确认框显示有页眉页脚，实际输出却没有。
                    options = replace(base_options, password=file_pw or "")

                    try:
                        result = compress_fn(pdf, out, options, progress=progress)
                        total_in += result.original_size
                        total_out += result.compressed_size
                        ok += 1
                        ok_outputs.append(Path(result.output_path))
                        if result.skipped:
                            tip = f"  跳过 — {result.message}\n  输出: {result.output_path}"
                        else:
                            tip = (
                                f"  完成 — {human_size(result.original_size)} → "
                                f"{human_size(result.compressed_size)} "
                                f"(减小 {result.ratio * 100:.1f}%)\n"
                                f"  输出: {result.output_path}"
                            )
                            if result.message and result.message not in (
                                "压缩成功",
                                "安全处理完成",
                            ):
                                tip += f"\n  {result.message}"
                        if result.security_note:
                            tip += f"\n  安全: {result.security_note}"
                        worker_queue.put(("log", tip))
                    except PasswordRequiredError as e:
                        # 预先检测可能漏检，再请求一次密码后重试
                        pw, action = resolve_password(pdf, file_pw)
                        if action == "cancel":
                            cancelled = True
                            worker_queue.put(("log", "  已取消后续任务"))
                            break
                        if action == "skip" or pw is None:
                            worker_queue.put(("log", f"  失败 — {e}"))
                            continue
                        options.password = pw
                        try:
                            result = compress_fn(pdf, out, options, progress=progress)
                            total_in += result.original_size
                            total_out += result.compressed_size
                            ok += 1
                            ok_outputs.append(Path(result.output_path))
                            tip = (
                                f"  完成 — {human_size(result.original_size)} → "
                                f"{human_size(result.compressed_size)} "
                                f"(减小 {result.ratio * 100:.1f}%)\n"
                                f"  输出: {result.output_path}"
                            )
                            if result.security_note:
                                tip += f"\n  安全: {result.security_note}"
                            worker_queue.put(("log", tip))
                        except Exception as e2:
                            worker_queue.put(("log", f"  失败 — {e2}"))
                    except Exception as e:
                        worker_queue.put(("log", f"  失败 — {e}"))

                last_output_dir = out_dir or first_out_dir
                prefix = "已取消。" if cancelled else "全部完成。"
                summary = (
                    f"{prefix}{ok}/{total} 成功。"
                    f"总体积 {human_size(total_in)} → {human_size(total_out)}"
                    + (
                        f"（减小 {(1 - total_out / total_in) * 100:.1f}%）"
                        if total_in
                        else ""
                    )
                )
                worker_queue.put(("done", (summary, ok_outputs)))
            except Exception:
                worker_queue.put(("error", traceback.format_exc()))

        if out_dir is not None:
            remember_recent_dir(out_dir)
        root.after(40, poll_worker_queue)
        threading.Thread(target=worker, daemon=True).start()

    def show_preview_compare() -> None:
        pdfs = require_pdfs(1)
        if not pdfs:
            return
        pdf = pdfs[0]
        try:
            from PIL import ImageTk
        except Exception:
            messagebox.showerror(APP_NAME, "预览需要 Pillow 支持。")
            return

        dlg = tk.Toplevel(root)
        dlg.title(f"预览对比 — {pdf.name}")
        dlg.transient(root)
        dlg.geometry("720x420")

        left = ttk.LabelFrame(dlg, text="原文件第 1 页", padding=6)
        left.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=8, pady=8)
        right = ttk.LabelFrame(dlg, text="试压后第 1 页", padding=6)
        right.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=8, pady=8)
        status = ttk.Label(dlg, text="正在生成预览…")
        status.pack(side=tk.BOTTOM, fill=tk.X, padx=8, pady=(0, 8))

        photos: list[object] = []

        def _show(img: Image.Image, parent) -> None:
            tk_img = ImageTk.PhotoImage(img)
            photos.append(tk_img)
            lbl = tk.Label(parent, image=tk_img)
            lbl.pack(expand=True)

        def worker() -> None:
            try:
                before = render_page_preview(
                    pdf, 0, open_password_var.get(), max_side=300
                )
                tmp_dir = Path(tempfile.mkdtemp(prefix="pdf_shrink_preview_"))
                try:
                    trial = tmp_dir / "trial.pdf"
                    opts = CompressOptions(
                        quality=max(1, min(95, int(quality_var.get()))),
                        dpi=max(36, min(600, int(dpi_var.get()))),
                        mode=mode_var.get() if mode_var.get() != "security" else "smart",
                        grayscale=bool(gray_var.get()),
                        remove_metadata=True,
                        password=open_password_var.get(),
                        security=SECURITY_REMOVE,
                        page_from=1,
                        page_to=1,
                    )
                    compress_pdf(pdf, trial, opts)
                    after = render_page_preview(trial, 0, max_side=300)
                finally:
                    shutil.rmtree(tmp_dir, ignore_errors=True)

                def ui() -> None:
                    _show(before, left)
                    _show(after, right)
                    status.configure(
                        text="左侧原图，右侧为按当前质量/DPI 试压第 1 页的效果（不会保存）。"
                    )

                root.after(0, ui)
            except Exception as e:
                root.after(
                    0,
                    lambda: (
                        status.configure(text=f"预览失败: {e}"),
                        messagebox.showerror(APP_NAME, f"预览失败: {e}", parent=dlg),
                    ),
                )

        threading.Thread(target=worker, daemon=True).start()

    def run_merge() -> None:
        pdfs = require_pdfs(2)
        if not pdfs:
            return
        out = filedialog.asksaveasfilename(
            title="保存合并后的 PDF",
            defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf")],
            initialfile="merged.pdf",
        )
        if not out:
            return
        set_busy(True)
        n_files = len(pdfs)

        def worker() -> None:
            try:
                result = merge_pdfs(
                    pdfs,
                    out,
                    password=open_password_var.get(),
                    progress=lambda r, m: worker_queue_put_progress(r, m),
                )
                out_path = Path(result)

                def done_ui() -> None:
                    set_busy(False)
                    log_line(f"合并完成 → {out_path}")
                    status_var.set(f"合并完成：{out_path}")
                    offer_reveal_after_done(
                        f"已按列表顺序合并 {n_files} 个文件。", [out_path]
                    )

                root.after(0, done_ui)
            except Exception as e:
                root.after(
                    0,
                    lambda: (
                        set_busy(False),
                        log_line(f"合并失败 — {e}"),
                        messagebox.showerror(APP_NAME, str(e)),
                    ),
                )

        def worker_queue_put_progress(ratio: float, msg: str) -> None:
            root.after(0, lambda: status_var.set(msg))

        threading.Thread(target=worker, daemon=True).start()

    def run_split() -> None:
        pdf = current_split_pdf()
        if pdf is None:
            messagebox.showinfo(APP_NAME, "请先添加要拆分的 PDF。")
            return
        try:
            n = max(1, int(split_every_var.get().strip()))
        except Exception:
            messagebox.showerror(APP_NAME, "每份页数请输入正整数。")
            return
        out_dir = get_selected_out_dir() or pdf.parent
        set_busy(True)

        def worker() -> None:
            try:
                outs = split_pdf(
                    pdf,
                    out_dir,
                    password=open_password_var.get(),
                    pages_per_file=n,
                    progress=lambda r, m: root.after(0, lambda: status_var.set(m)),
                )
                def done_ui() -> None:
                    set_busy(False)
                    log_line(f"拆分完成：{len(outs)} 个文件 → {out_dir}")
                    status_var.set(f"拆分完成：{len(outs)} 个文件")
                    offer_reveal_after_done(
                        f"已拆分为 {len(outs)} 个文件。\n目录：{out_dir}",
                        list(outs),
                    )

                root.after(0, done_ui)
            except Exception as e:
                root.after(
                    0,
                    lambda: (
                        set_busy(False),
                        log_line(f"拆分失败 — {e}"),
                        messagebox.showerror(APP_NAME, str(e)),
                    ),
                )

        threading.Thread(target=worker, daemon=True).start()

    def current_split_pdf() -> Optional[Path]:
        pdfs = iter_pdfs()
        if not pdfs:
            return None
        selected = list(listbox.curselection())
        for i in selected:
            if 0 <= i < len(files) and path_kind(files[i]) == KIND_PDF:
                return files[i]
        return pdfs[0]

    def execute_split_parts(pdf: Path, parts: list[tuple[list[int], str]]) -> None:
        out_dir = get_selected_out_dir() or pdf.parent
        set_busy(True)

        def worker() -> None:
            try:
                outs = split_pdf(
                    pdf,
                    out_dir,
                    password=open_password_var.get(),
                    parts=parts,
                    progress=lambda r, m: root.after(0, lambda: status_var.set(m)),
                )
                def done_ui() -> None:
                    set_busy(False)
                    log_line(f"拆分完成：{len(outs)} 个文件 → {out_dir}")
                    status_var.set(f"拆分完成：{len(outs)} 个文件")
                    offer_reveal_after_done(
                        f"已拆分为 {len(outs)} 个文件。\n目录：{out_dir}",
                        list(outs),
                    )

                root.after(0, done_ui)
            except Exception as e:
                root.after(
                    0,
                    lambda: (
                        set_busy(False),
                        log_line(f"拆分失败 — {e}"),
                        messagebox.showerror(APP_NAME, str(e)),
                    ),
                )

        threading.Thread(target=worker, daemon=True).start()

    def open_manual_split_dialog() -> None:
        pdf = current_split_pdf()
        if pdf is None:
            messagebox.showinfo(APP_NAME, "请先添加要拆分的 PDF。")
            return
        try:
            doc = _open_doc(pdf, open_password_var.get())
            try:
                total = doc.page_count
            finally:
                doc.close()
        except PasswordRequiredError as e:
            messagebox.showerror(
                APP_NAME,
                f"{e}\n请先在「压缩与安全」页填写打开密码。",
            )
            return
        except Exception as e:
            messagebox.showerror(APP_NAME, f"无法打开 PDF：{e}")
            return

        dlg = tk.Toplevel(root)
        dlg.title("手动拆分 PDF")
        dlg.transient(root)
        dlg.resizable(True, True)
        dlg.minsize(560, 520)

        ttk.Label(
            dlg,
            text=f"{pdf.name}\n共 {total} 页。请选择拆法并指定页码。",
            justify=tk.LEFT,
        ).pack(anchor=tk.W, padx=16, pady=(14, 8))

        mode_var_dlg = tk.StringVar(value="ranges")
        leftover_var = tk.BooleanVar(value=False)

        mode_box = ttk.Frame(dlg)
        mode_box.pack(fill=tk.X, padx=16)
        ttk.Radiobutton(
            mode_box, text="按范围各成一份", variable=mode_var_dlg, value="ranges"
        ).pack(anchor=tk.W)
        ttk.Radiobutton(
            mode_box, text="在指定页之后切开", variable=mode_var_dlg, value="after"
        ).pack(anchor=tk.W)
        ttk.Radiobutton(
            mode_box, text="抽取若干页到一个文件", variable=mode_var_dlg, value="extract"
        ).pack(anchor=tk.W)

        body = ttk.Frame(dlg)
        body.pack(fill=tk.BOTH, expand=True, padx=16, pady=(8, 0))

        ranges_frame = ttk.Frame(body)
        ttk.Label(
            ranges_frame,
            text="每行一份。页码后可写文件名。例：\n1-8 封面\n9-20 证据\n21-  附件（「21-」表示到末页）",
            foreground="#555555",
            justify=tk.LEFT,
        ).pack(anchor=tk.W)
        tmpl_row = ttk.Frame(ranges_frame)
        tmpl_row.pack(fill=tk.X, pady=(6, 0))
        ttk.Label(tmpl_row, text="卷宗模板:", foreground="#666666").pack(side=tk.LEFT)
        ranges_text = tk.Text(ranges_frame, height=7, wrap=tk.WORD)
        ranges_text.pack(fill=tk.BOTH, expand=True, pady=(4, 0))
        if total >= 2:
            mid = max(1, total // 2)
            ranges_text.insert("1.0", f"1-{mid}\n{mid + 1}-\n")

        after_frame = ttk.Frame(body)
        ttk.Label(
            after_frame,
            text="在这些页的后面切开（逗号分隔）。例如 8, 15 会得到：1-8、9-15、16-末页。",
            foreground="#555555",
            wraplength=500,
            justify=tk.LEFT,
        ).pack(anchor=tk.W)
        after_var = tk.StringVar(value="")
        ttk.Entry(after_frame, textvariable=after_var).pack(fill=tk.X, pady=(6, 0))

        extract_frame = ttk.Frame(body)
        ttk.Label(
            extract_frame,
            text="要抽出的页，可跳页、可乱序。例如：1-3, 7, 10-12",
            foreground="#555555",
            wraplength=500,
            justify=tk.LEFT,
        ).pack(anchor=tk.W)
        extract_var = tk.StringVar(value="")
        ttk.Entry(extract_frame, textvariable=extract_var).pack(fill=tk.X, pady=(6, 0))
        extract_name_row = ttk.Frame(extract_frame)
        extract_name_row.pack(fill=tk.X, pady=(8, 0))
        ttk.Label(extract_name_row, text="输出文件名（可选）:").pack(side=tk.LEFT)
        extract_name_var = tk.StringVar(value="摘录")
        ttk.Entry(extract_name_row, textvariable=extract_name_var, width=18).pack(
            side=tk.LEFT, padx=(6, 0)
        )

        leftover_chk = ttk.Checkbutton(
            dlg, text="未指定的页另存为「剩余」", variable=leftover_var
        )
        leftover_chk.pack(anchor=tk.W, padx=16, pady=(8, 0))

        ttk.Label(dlg, text="拆分预览").pack(anchor=tk.W, padx=16, pady=(10, 0))
        preview = tk.Listbox(dlg, height=7)
        preview.pack(fill=tk.BOTH, expand=True, padx=16, pady=(4, 0))
        warn_var = tk.StringVar(value="")
        ttk.Label(dlg, textvariable=warn_var, foreground="#a15c00", wraplength=500).pack(
            anchor=tk.W, padx=16, pady=(4, 0)
        )

        frames = {
            "ranges": ranges_frame,
            "after": after_frame,
            "extract": extract_frame,
        }

        def current_parts() -> list[tuple[list[int], str]]:
            mode = mode_var_dlg.get()
            if mode == "ranges":
                parts = parse_named_split_spec(ranges_text.get("1.0", "end"), total)
            elif mode == "after":
                parts = parse_split_after(after_var.get(), total)
            else:
                pages = parse_pages_expr(extract_var.get(), total)
                if not pages:
                    raise ValueError("请填写要抽取的页码")
                parts = [(pages, extract_name_var.get().strip() or "摘录")]
            if leftover_var.get() and mode != "after":
                parts = add_leftover_split_part(parts, total)
            return parts

        def refresh_preview(_event=None) -> None:
            preview.delete(0, tk.END)
            warn_var.set("")
            try:
                parts = current_parts()
            except Exception as e:
                preview.insert(tk.END, f"无法预览：{e}")
                return
            covered: set[int] = set()
            overlap = False
            for i, (pages, name) in enumerate(parts, 1):
                if any(p in covered for p in pages):
                    overlap = True
                covered.update(pages)
                label = name or f"第 {i} 份"
                preview.insert(
                    tk.END,
                    f"{i}. {label}　{describe_pages(pages)}　（{len(pages)} 页）",
                )
            missing = [p for p in range(1, total + 1) if p not in covered]
            notes = []
            if missing and mode_var_dlg.get() != "extract":
                notes.append(f"未覆盖：{describe_pages(missing)}")
            elif missing:
                notes.append(f"未抽取：{describe_pages(missing)}")
            if overlap:
                notes.append("有页面出现在多份中（将分别写入各文件）")
            warn_var.set("；".join(notes))

        def show_mode() -> None:
            for frame in frames.values():
                frame.pack_forget()
            frames[mode_var_dlg.get()].pack(fill=tk.BOTH, expand=True)
            leftover_chk.configure(
                state=tk.DISABLED if mode_var_dlg.get() == "after" else tk.NORMAL
            )
            if mode_var_dlg.get() == "after":
                leftover_var.set(False)
            refresh_preview()

        for rb in mode_box.winfo_children():
            rb.configure(command=show_mode)

        ranges_text.bind("<KeyRelease>", refresh_preview)
        after_var.trace_add("write", lambda *_a: refresh_preview())
        extract_var.trace_add("write", lambda *_a: refresh_preview())
        extract_name_var.trace_add("write", lambda *_a: refresh_preview())
        leftover_var.trace_add("write", lambda *_a: refresh_preview())

        def apply_split_template(name: str) -> None:
            text = DOCKET_SPLIT_TEMPLATES.get(name, "")
            if not text:
                return
            mode_var_dlg.set("ranges")
            show_mode()
            ranges_text.delete("1.0", tk.END)
            ranges_text.insert("1.0", text)
            warn_var.set(
                f"已填入「{name}」模板（示例页码，请按本文件共 {total} 页自行改准）"
            )
            refresh_preview()

        for tmpl_name in DOCKET_SPLIT_TEMPLATES:
            ttk.Button(
                tmpl_row,
                text=tmpl_name,
                width=10,
                command=lambda n=tmpl_name: apply_split_template(n),
            ).pack(side=tk.LEFT, padx=(4, 0))

        btn_row = ttk.Frame(dlg)
        btn_row.pack(fill=tk.X, padx=16, pady=(10, 14))

        def do_split() -> None:
            try:
                parts = current_parts()
            except Exception as e:
                messagebox.showerror(APP_NAME, str(e), parent=dlg)
                return
            dlg.destroy()
            execute_split_parts(pdf, parts)

        ttk.Button(btn_row, text="取消", command=dlg.destroy).pack(side=tk.LEFT)
        ttk.Button(btn_row, text="开始拆分", command=do_split).pack(side=tk.RIGHT)

        dlg.bind("<Escape>", lambda _e: dlg.destroy())
        show_mode()
        dlg.update_idletasks()
        try:
            x = root.winfo_rootx() + (root.winfo_width() - dlg.winfo_width()) // 2
            y = root.winfo_rooty() + (root.winfo_height() - dlg.winfo_height()) // 3
            dlg.geometry(f"+{x}+{y}")
        except Exception:
            pass
        dlg.grab_set()
        dlg.focus_set()

    def add_convert_files() -> None:
        paths = filedialog.askopenfilenames(
            title="选择图片或 Word 文档",
            filetypes=[
                ("图片与文档", "*.jpg *.jpeg *.png *.webp *.tif *.tiff *.bmp *.gif *.doc *.docx *.odt *.rtf"),
                ("图片", "*.jpg *.jpeg *.png *.webp *.tif *.tiff *.bmp *.gif"),
                ("Word/ODT", "*.doc *.docx *.odt *.rtf"),
                ("所有文件", "*.*"),
            ],
        )
        if paths:
            add_paths(paths, source="添加")

    def run_images_to_pdf() -> None:
        imgs = iter_images()
        if not imgs:
            messagebox.showinfo(APP_NAME, "上方列表中没有图片。")
            return
        out = filedialog.asksaveasfilename(
            title="保存图片合并 PDF",
            defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf")],
            initialfile="images.pdf",
        )
        if not out:
            return
        set_busy(True)

        def worker() -> None:
            try:
                result = images_to_pdf(
                    imgs, out, progress=lambda r, m: root.after(0, lambda: status_var.set(m))
                )

                def done_ui() -> None:
                    set_busy(False)
                    remove_paths_from_list(imgs)
                    add_paths([result], source="转换加入")
                    log_line(f"图片转 PDF 完成 → {result}")
                    offer_reveal_after_done(f"已生成：{result}", [Path(result)])

                root.after(0, done_ui)
            except Exception as e:
                root.after(
                    0,
                    lambda: (
                        set_busy(False),
                        messagebox.showerror(APP_NAME, str(e)),
                    ),
                )

        threading.Thread(target=worker, daemon=True).start()

    def run_office_to_pdf() -> None:
        docs = iter_office_docs()
        if not docs:
            messagebox.showinfo(APP_NAME, "上方列表中没有 Word/ODT/RTF 文件。")
            return
        set_busy(True)

        def worker() -> None:
            ok_paths: list[Path] = []
            ok_sources: list[Path] = []
            errors: list[str] = []
            for doc in docs:
                try:
                    out_dir = get_selected_out_dir() or doc.parent
                    out = out_dir / f"{doc.stem}.pdf"
                    root.after(0, lambda d=doc: status_var.set(f"转换 {d.name}…"))
                    result = office_to_pdf(doc, out)
                    ok_paths.append(result)
                    ok_sources.append(doc)
                except Exception as e:
                    errors.append(f"{doc.name}: {e}")

            def done() -> None:
                set_busy(False)
                if ok_sources:
                    remove_paths_from_list(ok_sources)
                if ok_paths:
                    add_paths(ok_paths, source="转换加入")
                    log_line(f"Word 转 PDF 完成 {len(ok_paths)} 个")
                msg = f"成功 {len(ok_paths)} 个。"
                if errors:
                    msg += "\n失败：\n" + "\n".join(errors[:5])
                if ok_paths:
                    offer_reveal_after_done(msg, list(ok_paths))
                else:
                    messagebox.showinfo(APP_NAME, msg)

            root.after(0, done)

        threading.Thread(target=worker, daemon=True).start()

    def apply_page_tools_only() -> None:
        """只做页面整理/页码，不压缩画质。"""
        has_rotate = False
        try:
            has_rotate = int(rotate_var.get() or 0) != 0
        except Exception:
            has_rotate = False
        footer_text = _resolve_footer_template()
        header_text = _resolve_header_text()
        if not (
            remove_blank_var.get()
            or has_rotate
            or bool(footer_text.strip())
            or bool(header_text.strip())
        ):
            messagebox.showinfo(
                APP_NAME,
                "请先选择要做的处理：\n"
                "· 去掉空白页\n"
                "· 整本旋转\n"
                "· 在「页码样式」里选一种页码（不要留在「不添加页码」）\n"
                "· 勾选「添加页眉」或点常用页眉",
            )
            return
        if not require_pdfs(1):
            return
        tips = []
        if header_text.strip():
            tips.append(f"页眉：{header_text}")
        if footer_text.strip():
            tips.append(f"页脚：{footer_text}")
        if remove_blank_var.get():
            tips.append("去除空白页")
        if has_rotate:
            tips.append(f"旋转 {rotate_var.get()}°")
        tips.append("输出文件名带 _paged.pdf（不会改原文件，除非勾选了覆盖）")
        if not messagebox.askokcancel(
            APP_NAME,
            "即将处理列表中的 PDF：\n\n"
            + "\n".join(f"· {t}" for t in tips)
            + "\n\n请在完成后打开带 _paged 的新文件查看。",
        ):
            return
        mode_var.set("security")
        log_line("页面工具：已切换为「不压缩画质」模式，开始处理…")
        start_compress(force_page_tools=True)

    def _describe_page_tools() -> list[str]:
        bits: list[str] = []
        if remove_blank_var.get():
            bits.append("去空白页")
        try:
            if int(rotate_var.get() or 0) != 0:
                bits.append(f"旋转{rotate_var.get()}°")
        except Exception:
            pass
        header_text = _resolve_header_text()
        footer_text = _resolve_footer_template()
        if header_text.strip():
            bits.append("页眉")
        if footer_text.strip():
            bits.append("页码/页脚")
        return bits

    def run_convert_primary() -> None:
        imgs = iter_images()
        docs = iter_office_docs()
        if not imgs and not docs:
            messagebox.showinfo(APP_NAME, "请先在上方列表添加图片或 Word。")
            return
        if imgs and not docs:
            run_images_to_pdf()
        elif docs and not imgs:
            run_office_to_pdf()
        else:
            messagebox.showinfo(
                APP_NAME,
                "列表里既有图片又有 Word，请用本页「图片 → 合并为 PDF」"
                "或「Word → PDF」分别转换，以免混在一起。",
            )

    def update_primary_action_impl() -> None:
        tab = current_tab_key()
        n_pdf = len(iter_pdfs())
        n_img = len(iter_images())
        n_doc = len(iter_office_docs())
        cn = n_img + n_doc
        is_security = mode_var.get() == "security"

        if tab == "compress":
            if is_security:
                start_btn.configure(text=f"开始处理 ({n_pdf})" if n_pdf else "开始处理")
                tip_var.set("不压缩画质：适合去密码、加页码前的安全处理；默认后缀 _unlocked/_encrypted")
            else:
                start_btn.configure(text=f"开始压缩 ({n_pdf})" if n_pdf else "开始压缩")
                tip_var.set("未设输出目录时，默认保存到源文件所在目录；只处理列表中的 PDF")
            preset_lab = PRESET_LABELS.get(preset_key_var.get(), preset_key_var.get())
            parts = [
                "不压缩画质" if is_security else f"压缩·{preset_lab}",
                SECURITY_LABELS.get(security_var.get(), ""),
            ]
            if apply_tools_with_compress_var.get():
                tools_bits = _describe_page_tools()
                parts.append(
                    "兼整理：" + "、".join(tools_bits) if tools_bits else "兼整理（尚未勾选具体项）"
                )
            else:
                parts.append("不加页眉/页码")
            if target_enable_var.get() and target_mb_var.get().strip():
                parts.append(f"目标≤{target_mb_var.get().strip()}MB")
            summary_var.set("将执行：" + " · ".join(p for p in parts if p))
        elif tab == "merge":
            start_btn.configure(text=f"合并 PDF ({n_pdf})" if n_pdf else "合并 PDF")
            tip_var.set("主按钮合并列表中的 PDF；拆分请用本页按钮；可用上移/下移调序")
            summary_var.set(
                f"将执行：按列表顺序合并 {n_pdf} 个 PDF"
                if n_pdf
                else "将执行：合并（请先添加至少 2 个 PDF）"
            )
        elif tab == "tools":
            start_btn.configure(text=f"开始整理 ({n_pdf})" if n_pdf else "开始整理")
            tip_var.set("只做本页勾选的去空白/旋转/页眉页码，不改变清晰度")
            tools_bits = _describe_page_tools()
            summary_var.set(
                "将执行：整理 · " + ("、".join(tools_bits) if tools_bits else "（请先勾选要做的项）")
            )
        else:  # convert
            start_btn.configure(
                text=f"开始转换 ({cn})" if cn else "开始转换"
            )
            tip_var.set("主按钮转换上方列表中的图片/Word；混在一起时请用本页分按钮")
            if cn == 0:
                summary_var.set("将执行：转换（请先添加图片或 Word）")
            elif n_img and n_doc:
                summary_var.set(f"待转换：{n_img} 张图 + {n_doc} 个文档（请用本页分按钮）")
            elif n_img:
                summary_var.set(f"将执行：图片合并为 PDF（{n_img} 张）")
            else:
                summary_var.set(f"将执行：Word 转 PDF（{n_doc} 个）")
        refresh_result_btn_state()

    def run_primary_action_impl() -> None:
        if busy.get():
            return
        tab = current_tab_key()
        if tab == "compress":
            start_compress()
        elif tab == "merge":
            run_merge()
        elif tab == "tools":
            apply_page_tools_only()
        else:
            run_convert_primary()

    def intent_goto_compress(preset: Optional[str] = None) -> None:
        notebook.select(tab_compress)
        if preset and preset in PRESETS:
            try:
                preset_combo.current(preset_keys.index(preset))
                on_preset_selected()
            except Exception:
                pass
        update_primary_action()

    def intent_compress() -> None:
        # 压小一点：若当前是「不压缩」则落到推荐档
        target = "balanced" if preset_key_var.get() == "none" else preset_key_var.get()
        if target == "none":
            target = "balanced"
        intent_goto_compress(target)

    def intent_merge() -> None:
        notebook.select(tab_merge)
        update_primary_action()
        if len(iter_pdfs()) >= 2:
            status_var.set("已切换到合并：确认 PDF 顺序后点底部「合并 PDF」。")
        else:
            status_var.set("合并至少需要 2 个 PDF，请再添加文件。")

    def intent_tools() -> None:
        notebook.select(tab_tools)
        update_primary_action()
        status_var.set("已切换到整理与页码：勾选要做的项后点「开始整理」。")

    def intent_unlock() -> None:
        notebook.select(tab_compress)
        try:
            preset_combo.current(preset_keys.index("none"))
            on_preset_selected()
        except Exception:
            mode_var.set("security")
        # 明确意图：去掉密码（用户主动选择后才移除）
        set_security_policy(
            SECURITY_REMOVE,
            announce="已设为「不压缩 + 移除密码」。请确认可明文分享后，点底部「开始处理」。",
        )
        update_primary_action()

    def intent_convert() -> None:
        notebook.select(tab_convert)
        update_primary_action()
        status_var.set("已切换到转换：点底部「开始转换」或本页按钮。")

    # 意图芯片：加在文件列表按钮行下方（无文件时隐藏整行）
    intent_wrap = ttk.Frame(file_frame)
    intent_title = ttk.Label(
        intent_wrap, text="接下来想做什么：", foreground="#555555"
    )
    intent_chips_row = ttk.Frame(intent_wrap)
    intent_chip_btns: dict[str, ttk.Button] = {}
    for key, label, cmd in (
        ("compress", "压小一点", intent_compress),
        ("merge", "合并这些", intent_merge),
        ("tools", "加页码/整理", intent_tools),
        ("unlock", "去掉密码", intent_unlock),
        ("convert", "转成 PDF", intent_convert),
    ):
        btn = ttk.Button(intent_chips_row, text=label, command=cmd, width=12)
        intent_chip_btns[key] = btn

    def refresh_intent_chips_impl() -> None:
        for child in intent_chips_row.winfo_children():
            child.pack_forget()
        pdfs = iter_pdfs()
        convertibles = iter_images() + iter_office_docs()
        show = bool(files)
        if not show:
            intent_wrap.pack_forget()
            return
        intent_wrap.pack(fill=tk.X, pady=(8, 0))
        intent_title.pack(side=tk.LEFT, padx=(0, 6))
        intent_chips_row.pack(side=tk.LEFT, fill=tk.X, expand=True)
        order: list[str] = []
        if pdfs:
            order.append("compress")
            if len(pdfs) >= 2:
                order.append("merge")
            order.append("tools")
            if any(
                (file_security.get(f) or PdfSecurityInfo()).needs_password
                or (file_security.get(f) or PdfSecurityInfo()).has_restrictions
                or (file_security.get(f) or PdfSecurityInfo()).has_encryption
                for f in pdfs
            ):
                order.append("unlock")
        if convertibles:
            order.append("convert")
        if not order and files:
            order.append("compress")
        for key in order:
            btn = intent_chip_btns.get(key)
            if btn is not None:
                btn.pack(side=tk.LEFT, padx=(0, 6))

    def on_tab_changed(_event=None) -> None:
        update_primary_action()

    globals_ui["update_primary_action_impl"] = update_primary_action_impl
    globals_ui["refresh_intent_chips_impl"] = refresh_intent_chips_impl
    globals_ui["run_primary_action_impl"] = run_primary_action_impl
    globals_ui["intent_chip_btns"] = intent_chip_btns

    # 选项变化时刷新任务摘要
    for var in (
        preset_key_var,
        security_var,
        target_enable_var,
        target_mb_var,
        apply_tools_with_compress_var,
        remove_blank_var,
        rotate_var,
        header_enable_var,
        header_var,
        page_num_style_var,
        footer_var,
    ):
        try:
            var.trace_add("write", lambda *_: update_primary_action())
        except Exception:
            pass

    notebook.bind("<<NotebookTabChanged>>", on_tab_changed)
    on_mode_changed()
    update_primary_action()
    refresh_intent_chips()

    start_btn.configure(command=run_primary_action)
    result_btn.configure(command=open_result_location)
    preview_btn.configure(command=show_preview_compare)
    merge_btn.configure(command=run_merge)
    split_btn.configure(command=run_split)
    split_manual_btn.configure(command=open_manual_split_dialog)
    convert_btn.configure(command=add_convert_files)
    images_pdf_btn.configure(command=run_images_to_pdf)
    office_pdf_btn.configure(command=run_office_to_pdf)
    tools_apply_btn.configure(command=apply_page_tools_only)
    root.bind("<Command-Return>", run_primary_action)
    root.bind("<Control-Return>", run_primary_action)
    root.protocol("WM_DELETE_WINDOW", lambda: (persist_prefs(), root.destroy()))

    refresh_list()

    # 启用拖放
    dnd_ok = False
    if sys.platform == "darwin":
        dnd_ok = _install_macos_dnd(
            root,
            on_drop=on_drop_paths,
            on_drag_enter=on_drag_enter,
            on_drag_leave=on_drag_leave,
        )
    elif tkdnd_mod is not None:
        try:
            root.drop_target_register(tkdnd_mod.DND_FILES)  # type: ignore[attr-defined]
            root.dnd_bind(  # type: ignore[attr-defined]
                "<<Drop>>",
                lambda e: on_drop_paths(list(root.tk.splitlist(e.data))),
            )
            root.dnd_bind("<<DropEnter>>", lambda _e: on_drag_enter())  # type: ignore[attr-defined]
            root.dnd_bind("<<DropLeave>>", lambda _e: on_drag_leave())  # type: ignore[attr-defined]
            dnd_ok = True
        except Exception:
            dnd_ok = False

    if not dnd_ok:
        empty_hint.configure(
            text="请点击下方「添加文件」或「添加文件夹」添加 PDF"
        )

    if initial_files:
        root.after(50, lambda paths=list(initial_files): add_paths(paths, source="添加"))

    if sys.platform == "darwin":
        def _bring_to_front() -> None:
            try:
                root.deiconify()
                root.lift()
                root.focus_force()
            except Exception:
                pass

        try:
            root.createcommand("::tk::mac::ReopenApplication", _bring_to_front)
        except Exception:
            pass
        root.after(60, _bring_to_front)

    root.mainloop()
    return 0


def _strip_macos_launch_args(argv: list[str]) -> list[str]:
    """过滤 macOS LaunchServices 启动 .app 时可能注入的系统参数。"""
    cleaned: list[str] = []
    i = 0
    while i < len(argv):
        arg = argv[i]
        if arg.startswith("-psn_"):
            i += 1
            continue
        if (
            sys.platform == "darwin"
            and getattr(sys, "frozen", False)
            and (arg.startswith("-NS") or arg.startswith("-Apple"))
        ):
            # macOS 用户默认参数通常以 "-Key Value" 成对出现
            i += 2 if (i + 1 < len(argv) and not argv[i + 1].startswith("-")) else 1
            continue
        cleaned.append(arg)
        i += 1
    return cleaned


def main(argv: Optional[list[str]] = None) -> int:
    raw_argv = _strip_macos_launch_args(list(sys.argv[1:] if argv is None else argv))

    parser = build_parser()
    args = parser.parse_args(raw_argv)

    # 打包版无控制台窗口时（如直接把文件拖到 .exe / .app 图标上），在图形界面中打开
    if getattr(sys, "frozen", False) and sys.stdout is None:
        return run_gui(initial_files=args.inputs or None)

    special_cli = bool(
        args.merge
        or args.split_every
        or args.split_ranges
        or args.split_after
        or args.split_extract
        or args.images_to_pdf
        or args.office_to_pdf
    )
    if args.gui or not args.inputs:
        return run_gui(initial_files=args.inputs or None)

    # 右键「打开方式」传入图片/Word 且未指定 CLI 专用参数时，走图形界面
    if not special_cli:
        pdfs = collect_pdfs(args.inputs, recursive=args.recursive)
        images, office = collect_convertible(args.inputs, recursive=args.recursive)
        if not pdfs and (images or office):
            return run_gui(initial_files=args.inputs or None)

    return run_cli(args)


if __name__ == "__main__":
    sys.exit(main())
