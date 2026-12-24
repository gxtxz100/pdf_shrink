#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF律卷王 · 文书减容 — 轻量 PDF 压缩工具
支持命令行与图形界面，支持拖入文件/文件夹，在体积与清晰度之间可调。

Copyright © 2026 唐学智 版权所有
"""

from __future__ import annotations

import argparse
import ctypes
import ctypes.util
import hashlib
import io
import json
import math
import os
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import webbrowser
from urllib.parse import unquote, urlparse
from dataclasses import dataclass, fields, replace
from pathlib import Path
from typing import Callable, Iterable, Optional

from license_core import (
    LICENSE_DEFAULT_EXPIRY,
    LICENSE_PATH,
    LicenseState,
    activate_license as _activate_license_core,
    evaluate_license,
    get_machine_id,
    license_blocks_processing,
    load_license_file,
    make_license_code,
    save_license_file,
    verify_license_code,
)
import ai_assistant

try:
    import pymupdf
except ImportError:
    print("缺少依赖 pymupdf，请先执行: pip install -r requirements.txt")
    sys.exit(1)

try:
    from PIL import Image, ImageDraw, ImageEnhance, ImageFilter, ImageMath, ImageOps
except ImportError:
    print("缺少依赖 Pillow，请先执行: pip install -r requirements.txt")
    sys.exit(1)

# Pillow 9 用 Image.BILINEAR；10+ 用 Image.Resampling.BILINEAR
_PIL_BILINEAR = getattr(getattr(Image, "Resampling", Image), "BILINEAR", Image.BILINEAR)
_PIL_BICUBIC = getattr(getattr(Image, "Resampling", Image), "BICUBIC", Image.BICUBIC)
_PIL_PERSPECTIVE = getattr(
    getattr(Image, "Transform", Image), "PERSPECTIVE", Image.PERSPECTIVE
)
_PIL_ROTATE_90 = getattr(getattr(Image, "Transpose", Image), "ROTATE_90", None)
_PIL_ROTATE_270 = getattr(getattr(Image, "Transpose", Image), "ROTATE_270", None)

# 翻拍整理效果。智能增强对标扫描全能王「增强并锐化 + 去阴影」，并保留印章颜色。
SCAN_LOOK_CHOICES: tuple[tuple[str, str], ...] = (
    ("magic", "智能增强"),
    ("bright", "增亮"),
    ("bw", "黑白"),
    ("gray", "省墨"),
    ("geom", "只校正"),
)


@dataclass
class ScanTune:
    """翻拍整理的手工参数。

    crop 为原图比例 (左, 上, 右, 下)，None 表示按纸色自动裁。
    quad 为四角比例，顺序左上、右上、右下、左下。有 quad 时按四角拉正，斜拍也能贴边。
    """

    crop: Optional[tuple[float, float, float, float]] = None
    quad: Optional[
        tuple[
            tuple[float, float],
            tuple[float, float],
            tuple[float, float],
            tuple[float, float],
        ]
    ] = None
    whiten: int = 86
    lines: int = 80
    crease: int = 72
    sharp: int = 40
    turns: int = 0

    def clamped(self) -> "ScanTune":
        def pct(value: object) -> int:
            try:
                num = int(value)  # type: ignore[arg-type]
            except (TypeError, ValueError):
                num = 0
            return max(0, min(100, num))

        crop = self.crop
        if crop is not None and len(crop) == 4:
            left, top, right, bottom = (float(v) for v in crop)
            left = min(max(0.0, left), 0.85)
            top = min(max(0.0, top), 0.85)
            right = min(max(left + 0.12, right), 1.0)
            bottom = min(max(top + 0.12, bottom), 1.0)
            crop = (left, top, right, bottom)
        else:
            crop = None
        quad = _normalize_quad(self.quad)
        try:
            turns = int(self.turns) % 4
        except (TypeError, ValueError):
            turns = 0
        return ScanTune(
            crop=crop,
            quad=quad,
            whiten=pct(self.whiten),
            lines=pct(self.lines),
            crease=pct(self.crease),
            sharp=pct(self.sharp),
            turns=turns,
        )


APP_NAME = "PDF律卷王 · 文书减容"
APP_BUNDLE_NAME = "PDF律卷王"
APP_VERSION = "2.4.0"
APP_EDITION = "广西瀛桂律师事务所专用版"
APP_AUTHOR = "唐学智"
APP_COPYRIGHT = "Copyright © 2026 唐学智 版权所有"
PREFS_PATH = Path.home() / ".pdf_shrink_prefs.json"

# 偏好分层：
# - 习惯类（压缩参数、输出路径、模板/配方等）跨会话记住
# - 案件类字段（案号、当事人、页眉页脚等）每次启动清空，避免串案
# - 危险开关（覆盖原文件、脱敏、加水印等）每次启动回到安全默认
CASE_PREF_KEYS = frozenset(
    {
        "case_no",
        "party",
        "header",
        "footer",
        "footer_even",
        "watermark",
        "redact_keywords",
        "rotate_pages",
    }
)
# 启动时强制使用的安全默认值（不恢复上次状态）
SESSION_SAFE_DEFAULTS: dict[str, object] = {
    "overwrite": False,
    "apply_tools_with_compress": False,
    "remove_blank": False,
    "header_enable": False,
    "watermark_enable": False,
    "edge_enable": False,
    "redact": False,
    "rename_inplace": False,
    "security": "keep",  # 与 SECURITY_KEEP 一致；常量定义在后，此处用字面量
    "ocr": False,
    "deskew": False,
    "crop": False,
    "rotate": "0",
}
PASSWORD_PREF_KEYS = frozenset(
    {"password", "new_password", "open_password", "new_password2"}
)


def activate_license(code: str, user_name: str = "") -> LicenseState:
    """校验注册码并绑定当前机器。"""
    return _activate_license_core(code, user_name=user_name, app_version=APP_VERSION)


IMAGE_EXTENSIONS = {
    ".jpg",
    ".jpeg",
    ".png",
    ".webp",
    ".tif",
    ".tiff",
    ".bmp",
    ".gif",
    ".heic",
    ".heif",
}
OFFICE_EXTENSIONS = {
    ".doc",
    ".docx",
    ".odt",
    ".rtf",
    ".xls",
    ".xlsx",
    ".csv",
    ".ppt",
    ".pptx",
}

# 统一列表中的条目类型
KIND_PDF = "pdf"
KIND_IMAGE = "image"
KIND_OFFICE = "office"
KIND_OTHER = "other"
KIND_LABELS = {
    KIND_PDF: "PDF",
    KIND_IMAGE: "图片",
    KIND_OFFICE: "文档",
    KIND_OTHER: "文件",
}

_HEIF_BRANDS = {
    b"heic",
    b"heix",
    b"hevc",
    b"hevx",
    b"heim",
    b"heis",
    b"mif1",
    b"msf1",
    b"avif",
}
_heif_opener_ready: dict[str, bool] = {"tried": False, "ok": False}


def _file_is_heif(path: Path) -> bool:
    """扩展名常被写成 .jpeg，但内容仍是 iPhone 的 HEIC。"""
    try:
        with open(path, "rb") as handle:
            head = handle.read(16)
    except OSError:
        return False
    return len(head) >= 12 and head[4:8] == b"ftyp" and head[8:12] in _HEIF_BRANDS


def _ensure_heif_opener() -> bool:
    if _heif_opener_ready["tried"]:
        return _heif_opener_ready["ok"]
    _heif_opener_ready["tried"] = True
    try:
        import pillow_heif

        pillow_heif.register_heif_opener()
        _heif_opener_ready["ok"] = True
    except Exception:
        _heif_opener_ready["ok"] = False
    return _heif_opener_ready["ok"]


def _oriented_copy(image: Image.Image) -> Image.Image:
    try:
        oriented = ImageOps.exif_transpose(image)
    except Exception:
        oriented = image
    if oriented is None:
        oriented = image
    return oriented.copy()


def _open_image_via_sips(path: Path) -> Image.Image:
    sips = shutil.which("sips") or "/usr/bin/sips"
    if not Path(sips).is_file():
        raise ValueError(f"无法读取 {path.name}：系统里没有 sips，不能解码 HEIC。")
    with tempfile.TemporaryDirectory(prefix="pdf_shrink_heif_") as folder:
        dest = Path(folder) / "decoded.jpg"
        proc = subprocess.run(
            [sips, "-s", "format", "jpeg", str(path), "--out", str(dest)],
            capture_output=True,
            text=True,
            timeout=120,
        )
        if proc.returncode != 0 or not dest.is_file() or dest.stat().st_size < 32:
            detail = (proc.stderr or proc.stdout or "").strip().splitlines()
            tail = detail[-1] if detail else "sips 转换失败"
            raise ValueError(f"无法读取 {path.name}：{tail}")
        with Image.open(dest) as image:
            image.load()
            return _oriented_copy(image)


def open_user_image(path: str | Path) -> Image.Image:
    """打开用户图片。文件名是 .jpeg、内容是 HEIC 时也能读。"""
    src = Path(path)
    heif = _file_is_heif(src)
    if heif:
        _ensure_heif_opener()
    try:
        with Image.open(src) as image:
            image.load()
            return _oriented_copy(image)
    except Exception as exc:
        unidentified = type(exc).__name__ == "UnidentifiedImageError" or (
            "cannot identify image file" in str(exc)
        )
        if not heif and not unidentified:
            raise
        if sys.platform == "darwin":
            try:
                return _open_image_via_sips(src)
            except Exception as sips_exc:
                if heif:
                    raise sips_exc from exc
        if heif:
            raise ValueError(
                f"{src.name} 是 HEIC 照片，当前环境读不了。"
                "请在手机相册用「最兼容」导出 JPEG。"
            ) from exc
        raise


# 仅 Microsoft Word 自动化较稳妥的格式；Excel/PPT/ODT 等优先依赖 LibreOffice
WORD_AUTOMATION_EXTENSIONS = {".doc", ".docx", ".rtf"}


def kind_badge_for(path: str | Path) -> str:
    suf = Path(path).suffix.lower()
    if suf in {".xls", ".xlsx", ".csv"}:
        return "表格"
    if suf in {".ppt", ".pptx"}:
        return "幻灯片"
    return KIND_LABELS.get(path_kind(path), "文件")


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

# 常见发送/上传体积档（MB）
SIZE_TARGETS = {
    "wechat": (20, "微信发送 ≤20MB"),
    "court": (10, "网上立案 ≤10MB"),
    "mail": (8, "邮件附件 ≤8MB"),
    "arb": (20, "仲裁/检察上传 ≤20MB"),
}

# 电子送达默认配方（律所常用）
SERVICE_EXPORT_DEFAULTS = {
    "target_mb": 10.0,
    "watermark": "仅供本案电子送达",
    "name_template": "{seq}_{case}_{name}",
    "security": "remove",
}

_OCR_READY_CACHE: Optional[tuple[bool, str]] = None

# 按文件名关键词排列案卷（长词优先匹配，避免「证据」抢在「证据目录」前）
CASE_ORDER_TEMPLATES: dict[str, str] = {
    "民事起诉材料": "封面\n起诉状\n当事人\n证据目录\n证据\n授权\n送达\n其他",
    "申请执行材料": "封面\n申请执行\n生效\n身份\n授权\n送达\n证据",
    "证据册": "封面\n证据目录\n证据",
}

_RE_ID_CARD = re.compile(
    r"(?<!\d)[1-9]\d{5}(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx](?!\d)"
)
_RE_MOBILE = re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")
_RE_BANK = re.compile(r"(?<!\d)\d{16,19}(?!\d)")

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
    header_text: str = ""  # 支持 {page} {total} {name} {case} {party}
    footer_text: str = ""
    add_page_numbers: bool = False  # 等价于 footer_text="{page}/{total}"
    page_number_start: int = 1  # 首页显示页码（分册连续编号）
    footer_even_text: str = ""  # 偶数页页脚；空则与奇数页相同
    case_no: str = ""
    party: str = ""
    binding_mm: float = 0  # 装订边内缩：奇数页左侧、偶数页右侧
    watermark_text: str = ""
    edge_stamp: bool = False
    edge_stamp_text: str = ""
    ocr: bool = False
    redact: bool = False
    redact_id: bool = True
    redact_phone: bool = True
    redact_bank: bool = False
    redact_keywords: str = ""
    deskew: bool = False
    crop_edges: bool = False
    rotate_pages: str = ""  # 如 2:90,5:180（1 起始页:角度）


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
    source_pages: int = 0
    warnings: str = ""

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
    if total <= 0:
        raise ValueError("这份 PDF 没有页面，无法按页码范围处理")
    start_1 = options.page_from
    end_1 = options.page_to
    if start_1 is not None:
        if start_1 < 1:
            raise ValueError("起始页必须从 1 开始")
        if start_1 > total:
            raise ValueError(f"起始页 {start_1} 超出总页数 {total}")
    if end_1 is not None:
        if end_1 < 1:
            raise ValueError("结束页必须从 1 开始")
        if end_1 > total:
            raise ValueError(f"结束页 {end_1} 超出总页数 {total}")
    if start_1 is not None and end_1 is not None and start_1 > end_1:
        raise ValueError(f"起始页 {start_1} 不能大于结束页 {end_1}")
    start = (start_1 or 1) - 1
    end = end_1 or total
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
        # owner 必须与 user 不同；长度须 ≤40（MuPDF 限制），故用摘要派生。
        owner_pw = hashlib.sha256(
            ("pdfshrink-owner\x1f" + new_pw).encode("utf-8", errors="ignore")
        ).hexdigest()[:32]
        if len(new_pw) > 40:
            raise ValueError("打开密码最长 40 个字符（PDF 规范限制）")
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
        _normalize_page_boxes(page)
        pix = page.get_pixmap(matrix=matrix, alpha=False)
        try:
            img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            jpeg_bytes = _pil_to_jpeg_bytes(img, options.quality, options.grayscale)
            # 页面物理尺寸保持原样
            new_page = out.new_page(width=page.rect.width, height=page.rect.height)
            new_page.insert_image(new_page.rect, stream=jpeg_bytes)
        finally:
            try:
                pix = None
            except Exception:
                pass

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


def _format_label(
    template: str,
    page_no: int,
    total: int,
    doc_name: str,
    case_no: str = "",
    party: str = "",
) -> str:
    return (
        (template or "")
        .replace("{page}", str(page_no))
        .replace("{total}", str(total))
        .replace("{name}", doc_name)
        .replace("{case}", case_no or "")
        .replace("{party}", party or "")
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
    *,
    page_start: int = 1,
    footer_even: str = "",
    case_no: str = "",
    party: str = "",
    binding_mm: float = 0,
) -> int:
    """写入页眉页脚，返回成功写入的次数。写入后调用方应 subset_fonts。"""
    total = doc.page_count
    first_no = page_start if page_start and page_start >= 1 else 1
    last_no = first_no + total - 1
    bind_pt = max(0.0, float(binding_mm or 0)) * 72.0 / 25.4
    fontfile = _find_cjk_fontfile()
    fontname = "pdfshrink-cjk"
    wrote = 0
    for i in range(total):
        page = doc[i]
        # 使用可见区域（已考虑 CropBox）
        rect = page.rect
        band = min(40, max(28, rect.height * 0.05))
        text_margin_x = min(40, max(16, rect.width * 0.04))
        display_no = first_no + i
        is_odd = ((i + 1) % 2) == 1
        extra_left = bind_pt if is_odd else 0.0
        extra_right = 0.0 if is_odd else bind_pt
        left = text_margin_x + extra_left
        right = rect.width - text_margin_x - extra_right
        if right - left < 40:
            left, right = text_margin_x, rect.width - text_margin_x

        if header:
            text = _format_label(header, display_no, last_no, doc_name, case_no, party)
            band_rect = pymupdf.Rect(0, 0, rect.width, band)
            text_box = pymupdf.Rect(left, 4, right, band - 3)
            _draw_label_band(page, band_rect)
            if _insert_label_textbox(
                page, text_box, text, fontfile=fontfile, fontname=fontname
            ):
                wrote += 1

        foot = footer
        if (not is_odd) and (footer_even or "").strip():
            foot = footer_even
        if foot:
            text = _format_label(foot, display_no, last_no, doc_name, case_no, party)
            band_rect = pymupdf.Rect(0, rect.height - band, rect.width, rect.height)
            text_box = pymupdf.Rect(left, rect.height - band + 3, right, rect.height - 4)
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
    original = original.expanduser().resolve()
    new_file = new_file.expanduser().resolve()
    if original == new_file:
        # 调用方应避免把结果直接写到源路径；此处再兜一层，避免跳过备份。
        raise RuntimeError(
            "内部错误：覆盖写入时源文件与结果路径相同，已中止以免损坏原件"
        )
    if not new_file.is_file():
        raise FileNotFoundError(f"找不到待覆盖写入的结果文件: {new_file}")
    if backup and original.is_file():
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
    os.replace(str(new_file), str(original))
    return original


def _unique_output_path(
    candidate: Path,
    *,
    avoid: Optional[set[Path]] = None,
    also_avoid_existing: bool = True,
) -> Path:
    """生成不与 avoid / 磁盘已有文件冲突的路径。"""
    avoid = avoid or set()
    path = candidate
    stem = candidate.stem
    suffix = candidate.suffix
    parent = candidate.parent
    idx = 2
    while True:
        resolved = path.resolve()
        exists_conflict = also_avoid_existing and path.exists()
        batch_conflict = resolved in avoid
        if not exists_conflict and not batch_conflict:
            avoid.add(resolved)
            return path
        path = parent / f"{stem}_{idx}{suffix}"
        idx += 1


def _verify_written_pdf(
    path: Path,
    *,
    password: str = "",
    expect_pages: Optional[int] = None,
) -> None:
    """保存后回读校验：能打开、页数合理、首页可渲染。"""
    path = Path(path)
    if not path.is_file() or path.stat().st_size < 64:
        raise RuntimeError("写出的 PDF 无效或过小")
    doc = pymupdf.open(path.as_posix())
    try:
        if doc.needs_pass:
            ok = doc.authenticate(password or "")
            if not ok:
                raise RuntimeError("加密后的 PDF 无法用设定的打开密码打开")
        if doc.page_count <= 0:
            raise RuntimeError("写出的 PDF 没有页面")
        if expect_pages is not None and doc.page_count != expect_pages:
            raise RuntimeError(
                f"写出页数异常（期望 {expect_pages}，实际 {doc.page_count}）"
            )
        pix = doc[0].get_pixmap(matrix=pymupdf.Matrix(0.15, 0.15), alpha=False)
        if pix.width < 1 or pix.height < 1:
            raise RuntimeError("写出的 PDF 首页无法渲染（可能已损坏）")
        try:
            pix = None
        except Exception:
            pass
    finally:
        doc.close()


def _default_suffix(options: CompressOptions) -> str:
    page_ops = bool(
        (options.header_text or "").strip()
        or (options.footer_text or "").strip()
        or options.add_page_numbers
        or options.remove_blank_pages
        or int(options.rotate or 0)
        or (options.watermark_text or "").strip()
        or options.edge_stamp
        or options.ocr
        or options.redact
        or options.deskew
        or options.crop_edges
        or (options.rotate_pages or "").strip()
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
    tmp_path: Optional[Path] = None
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
        lawyer_requested = bool(
            (options.watermark_text or "").strip()
            or options.edge_stamp
            or options.ocr
            or options.redact
            or options.deskew
            or options.crop_edges
            or (options.rotate_pages or "").strip()
        )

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
            or lawyer_requested
            or bool(options.target_size_mb)
            or options.overwrite
            or (
                options.security == SECURITY_REMOVE
                and (source_had_encryption or source_had_restrictions)
            )
        )

        inplace = False  # 是否对 src 就地修改后保存（可完美 KEEP）
        # OCR/脱敏需看清原图：有这些需求时，智能压缩延后到识别涂黑之后
        defer_image_compress = options.mode not in ("rebuild", "security") and (
            options.ocr or options.redact
        )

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
            if range_changed:
                pages = list(_page_range(src, options))
                src.select(pages)
            out_doc = src
            inplace = True
            if not defer_image_compress:
                if progress:
                    progress(0.05, "智能压缩图像…")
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

        enhance_notes = _enhance_before_labels(out_doc, options, progress)

        # 脱敏会把扫描图展开成巨大未压缩图；办案/security 也需事后压回 JPEG
        need_post_image_compress = defer_image_compress or (
            options.mode == "security" and options.redact
        )
        if need_post_image_compress:
            if progress:
                progress(0.78, "压缩图像…" if defer_image_compress else "脱敏后压缩图像…")
            # 办案页默认不伤画质：用较高 JPEG 质量收体积
            post_opts = options
            if options.mode == "security" and options.redact and not defer_image_compress:
                post_opts = replace(
                    options, quality=max(int(options.quality or 72), 88)
                )
            total = out_doc.page_count
            for i in range(total):
                _compress_images_on_page(out_doc[i], post_opts)
                if progress:
                    progress(
                        0.78 + 0.08 * (i + 1) / max(total, 1),
                        f"压缩页面 {i + 1}/{total}",
                    )

        label_note = ""
        if want_labels:
            if progress:
                progress(0.75, "添加页眉/页脚…")
            wrote = _apply_header_footer(
                out_doc,
                header=header,
                footer=footer,
                doc_name=input_path.stem,
                page_start=int(options.page_number_start or 1),
                footer_even=options.footer_even_text or "",
                case_no=options.case_no or "",
                party=options.party or "",
                binding_mm=float(options.binding_mm or 0),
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

        enhance_notes.extend(_enhance_after_labels(out_doc, options, input_path.stem, progress))

        if options.remove_metadata:
            _strip_metadata(out_doc)

        enc_kwargs, security_note = _save_encryption_kwargs(
            options,
            source_had_encryption=source_had_encryption,
            can_keep_inplace=inplace,
            open_password=open_password,
        )

        pages_written = out_doc.page_count
        # 绝不直接写到源文件路径上，避免失败时毁掉唯一副本
        if output_path.resolve() == input_path.resolve():
            output_path = default_output_for(
                input_path,
                output_path.parent,
                suffix=_default_suffix(options),
            )
        tmp_path = output_path.with_suffix(output_path.suffix + ".tmp")
        if progress:
            progress(0.92, "写入文件…")

        try:
            out_doc.save(
                tmp_path.as_posix(),
                garbage=4,
                deflate=True,
                clean=True,
                pretty=False,
                **enc_kwargs,
            )
        except Exception:
            tmp_path.unlink(missing_ok=True)
            raise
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
            source_pages=page_count_before,
        )

        verify_password = ""
        if options.security == SECURITY_SET:
            verify_password = options.new_password or ""
        elif options.security == SECURITY_KEEP:
            verify_password = open_password
        try:
            _verify_written_pdf(
                tmp_path,
                password=verify_password,
                expect_pages=pages_written,
            )
        except Exception:
            tmp_path.unlink(missing_ok=True)
            raise

        os.replace(str(tmp_path), str(output_path))

        final_path = output_path
        extra_notes: list[str] = []
        if security_note:
            extra_notes.append(security_note)
        if label_note:
            extra_notes.append(label_note)
        extra_notes.extend(enhance_notes)
        warnings: list[str] = []
        if range_changed:
            extra_notes.append(
                f"页码范围输出 {pages_written} 页（原 {page_count_before} 页）"
            )
        elif options.remove_blank_pages and pages_written != page_count_before:
            extra_notes.append(
                f"去掉空白页 {page_count_before - pages_written} 页"
            )
        elif pages_written != page_count_before:
            warnings.append(
                f"页数不一致（{page_count_before} → {pages_written}）"
            )
            extra_notes.append(warnings[-1])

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
            source_pages=page_count_before,
            warnings="；".join(warnings),
        )
    finally:
        if tmp_path is not None:
            try:
                tmp_path.unlink(missing_ok=True)
            except Exception:
                pass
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
    """计算输出路径：output_dir 为 None 时默认输出到源文件所在目录。

    保证：不直接等于源文件路径；不静默覆盖磁盘上已有同名文件。
    """
    input_path = Path(input_path).expanduser().resolve()
    if output_dir:
        output_dir = output_dir.expanduser().resolve()
        output_dir.mkdir(parents=True, exist_ok=True)
        base_dir = output_dir
    else:
        base_dir = input_path.parent

    stem = _strip_known_suffixes(input_path.stem)
    candidate = base_dir / f"{stem}{suffix}.pdf"
    avoid: set[Path] = set(used_outputs or set())
    avoid.add(input_path.resolve())
    # 若候选名与源文件相同（如再压 *_compressed.pdf），强制改名
    if candidate.resolve() == input_path.resolve():
        candidate = base_dir / f"{stem}{suffix}_out.pdf"
    path = _unique_output_path(
        candidate, avoid=avoid, also_avoid_existing=True
    )
    if used_outputs is not None:
        used_outputs.add(path.resolve())
    return path


def _scrub_pref_value(value: object) -> object:
    """递归剔除案件字段与密码（含 recipes 内嵌），避免串案/泄密。"""
    if isinstance(value, dict):
        cleaned: dict = {}
        for key, item in value.items():
            if key in CASE_PREF_KEYS or key in PASSWORD_PREF_KEYS:
                continue
            cleaned[key] = _scrub_pref_value(item)
        return cleaned
    if isinstance(value, list):
        return [_scrub_pref_value(v) for v in value]
    return value


def load_prefs() -> dict:
    try:
        if PREFS_PATH.is_file():
            data = json.loads(PREFS_PATH.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                scrubbed = _scrub_pref_value(data)
                if not isinstance(scrubbed, dict):
                    return {}
                # 顶层危险开关仍不跨会话恢复；配方内可保留（仅主动套用时生效）
                for key in SESSION_SAFE_DEFAULTS:
                    scrubbed.pop(key, None)
                return scrubbed
    except Exception:
        pass
    return {}


def save_prefs(data: dict) -> None:
    try:
        clean = _scrub_pref_value(data)
        if not isinstance(clean, dict):
            return
        for key in SESSION_SAFE_DEFAULTS:
            clean.pop(key, None)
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
    *,
    add_outline: bool = False,
    add_toc: bool = False,
    toc_title: str = "目录",
    notes: Optional[list[str]] = None,
) -> Path:
    """按顺序合并多个 PDF。可选生成书签，以及文首目录页。"""
    paths = [Path(p).expanduser().resolve() for p in input_paths]
    if len(paths) < 1:
        raise ValueError("请至少选择一个 PDF 进行合并")
    output_path = Path(output_path).expanduser().resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    passwords = passwords or {}

    out = pymupdf.open()
    entries: list[tuple[str, int, int]] = []
    expected = 0
    try:
        total = len(paths)
        for i, path in enumerate(paths):
            if progress:
                progress(i / max(total, 1), f"合并 {path.name}")
            pw = passwords.get(path, password)
            src = _open_doc(path, pw)
            try:
                start = out.page_count
                count = src.page_count
                out.insert_pdf(src)
                entries.append((path.stem, start, count))
                expected += count
            finally:
                src.close()

        toc_pages = 0
        if add_toc:
            if progress:
                progress(0.92, "生成目录页…")
            toc_doc = _build_toc_document(entries, toc_title or "目录")
            try:
                toc_pages = toc_doc.page_count
                out.insert_pdf(toc_doc, start_at=0)
            finally:
                toc_doc.close()

        if add_outline or add_toc:
            toc: list[list] = []
            if toc_pages:
                toc.append([1, toc_title or "目录", 1])
            for name, start, _count in entries:
                toc.append([1, name, start + 1 + toc_pages])
            try:
                out.set_toc(toc)
            except Exception:
                if notes is not None:
                    notes.append("书签写入失败，目录页仍已生成" if toc_pages else "书签写入失败")

        if notes is not None:
            if out.page_count != expected + toc_pages:
                notes.append(
                    f"合并页数核对不一致：期望 {expected + toc_pages} 页，实际 {out.page_count} 页"
                )
            else:
                notes.append(
                    f"页数核对通过：{len(paths)} 个文件共 {expected} 页"
                    + (f"，另加目录 {toc_pages} 页" if toc_pages else "")
                )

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


def _safe_filename_part(name: str, limit: int = 40) -> str:
    cleaned = _UNSAFE_FILENAME_RE.sub("_", name or "").strip(" ._")
    return cleaned[:limit]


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
    path = _unique_output_path(candidate, avoid=used, also_avoid_existing=True)
    return path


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
    *,
    layout: str = "single",
    split_long: bool = True,
) -> Path:
    """将图片按顺序合成 PDF。layout=grid2 时按 A4 四宫格排版；过长截图可自动分页。"""
    paths = [Path(p).expanduser().resolve() for p in image_paths]
    if not paths:
        raise ValueError("请选择至少一张图片")
    output_path = Path(output_path).expanduser().resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    if layout not in ("single", "grid2"):
        raise ValueError("图片排版仅支持 single 或 grid2")

    pieces: list[tuple[Image.Image, str]] = []
    total = len(paths)
    for i, path in enumerate(paths):
        if progress:
            progress(i / max(total, 1), f"加入图片 {path.name}")
        if path.suffix.lower() not in IMAGE_EXTENSIONS:
            raise ValueError(f"不支持的图片格式: {path.name}")
        img = open_user_image(path)
        if img.mode != "RGB":
            img = img.convert("RGB")
        slices = _slice_long_image(img) if split_long else [img]
        for piece in slices:
            pieces.append((piece.copy() if piece is img else piece, "a4" if len(slices) > 1 else "native"))
        try:
            img.close()
        except Exception:
            pass

    if output_path.exists():
        output_path = _unique_output_path(output_path, also_avoid_existing=True)

    doc = pymupdf.open()
    tmp: Optional[Path] = None
    try:
        if layout == "grid2" and len(pieces) >= 2:
            _pack_images_grid(doc, [img for img, _kind in pieces])
        else:
            for img, kind in pieces:
                if kind == "a4":
                    _add_fitted_image_page(doc, img)
                else:
                    _add_native_image_page(doc, img)
        tmp = output_path.with_suffix(output_path.suffix + ".tmp")
        doc.save(tmp.as_posix(), garbage=4, deflate=True)
        os.replace(str(tmp), str(output_path))
        tmp = None
        if progress:
            progress(1.0, "图片转 PDF 完成")
        return output_path
    finally:
        if tmp is not None:
            try:
                tmp.unlink(missing_ok=True)
            except Exception:
                pass
        doc.close()
        for img, _kind in pieces:
            try:
                img.close()
            except Exception:
                pass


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


_OFFICE_CONVERTER_CACHE: Optional[tuple[str, str]] = None


def _microsoft_word_available() -> bool:
    """粗检本机是否可能用 Word 自动化（不实际启动 Word）。"""
    if sys.platform == "darwin":
        app = Path("/Applications/Microsoft Word.app")
        return app.exists()
    if sys.platform.startswith("win"):
        try:
            import win32com.client  # type: ignore  # noqa: F401

            return True
        except Exception:
            # 常见安装路径兜底
            for cand in (
                r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE",
                r"C:\Program Files (x86)\Microsoft Office\root\Office16\WINWORD.EXE",
                r"C:\Program Files\Microsoft Office\Office16\WINWORD.EXE",
            ):
                if Path(cand).exists():
                    return True
    return False


def check_office_converter(force: bool = False) -> tuple[str, str]:
    """
    检测办公文档转 PDF 能力。
    返回 (level, tip)：
      full = LibreOffice 可用（Word/Excel/PPT 均可）
      word = 仅 Microsoft Word 自动化（建议只转 Word）
      none = 未找到可用引擎
    """
    global _OFFICE_CONVERTER_CACHE
    if _OFFICE_CONVERTER_CACHE is not None and not force:
        return _OFFICE_CONVERTER_CACHE
    soffice = _find_libreoffice()
    if soffice:
        _OFFICE_CONVERTER_CACHE = (
            "full",
            f"转换引擎可用：LibreOffice（{soffice}）。支持 Word / Excel / PPT。",
        )
        return _OFFICE_CONVERTER_CACHE
    if _microsoft_word_available():
        _OFFICE_CONVERTER_CACHE = (
            "word",
            "仅检测到 Microsoft Word：可转 Word（.doc/.docx/.rtf）。"
            "Excel / PPT / ODT 请再安装 LibreOffice（免费，推荐）。",
        )
        return _OFFICE_CONVERTER_CACHE
    _OFFICE_CONVERTER_CACHE = (
        "none",
        "未检测到转换引擎。请安装 LibreOffice（推荐，可转 Word/Excel/PPT）；"
        "若只转 Word，也可安装 Microsoft Word。",
    )
    return _OFFICE_CONVERTER_CACHE


def office_converter_tip_for_files(paths: Iterable[str | Path]) -> str:
    """针对待转文件给出更具体的引擎提示；空串表示可继续。"""
    level, tip = check_office_converter()
    if level == "full":
        return ""
    need_libre = False
    word_like = False
    for raw in paths:
        suf = Path(raw).suffix.lower()
        if suf in WORD_AUTOMATION_EXTENSIONS:
            word_like = True
        elif suf in OFFICE_EXTENSIONS:
            need_libre = True
    if level == "none":
        return tip
    if need_libre:
        return (
            "列表中含 Excel / PPT / ODT 等文件，当前只有 Microsoft Word，无法可靠转换。"
            "请安装 LibreOffice 后重试。"
        )
    if word_like:
        return ""  # Word 兜底可试
    return tip


def office_to_pdf(
    input_path: str | Path,
    output_path: str | Path | None = None,
    progress: Optional[Callable[[float, str], None]] = None,
) -> Path:
    """
    将 Word / Excel / PPT 等转为 PDF。
    优先使用本机 LibreOffice；无 LibreOffice 时，Word 类文件可尝试 Microsoft Word 自动化。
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
    suf = input_path.suffix.lower()
    if not soffice and suf not in WORD_AUTOMATION_EXTENSIONS:
        raise RuntimeError(
            f"「{input_path.name}」需要 LibreOffice 才能转为 PDF。\n"
            "当前未检测到 LibreOffice。"
            "请安装后再试（仅安装 Microsoft Word 不足以转换 Excel / PPT）。"
        )

    if soffice:
        with tempfile.TemporaryDirectory() as td:
            # 独立用户配置，避免与已打开的 LibreOffice 抢锁
            profile = Path(td) / "lo_profile"
            profile.mkdir(parents=True, exist_ok=True)
            profile_uri = profile.resolve().as_uri()
            cmd = [
                soffice,
                "--headless",
                "--nologo",
                "--nofirststartwizard",
                f"-env:UserInstallation={profile_uri}",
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

    # Microsoft Word 自动化兜底（仅 Word 类格式）
    if sys.platform == "darwin":
        # 用 quoted form，避免路径含引号/空格时脚本注入或失败；按打开返回的文档保存
        script = f'''
        set inPOSIX to {json.dumps(input_path.as_posix())}
        set outPOSIX to {json.dumps(output_path.as_posix())}
        tell application "Microsoft Word"
          set theDoc to open file name inPOSIX
          save as theDoc file name outPOSIX file format format PDF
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
        word = None
        created_word = False
        try:
            import win32com.client  # type: ignore

            # DispatchEx 新建实例，避免 Quit 掉用户正在用的 Word
            try:
                word = win32com.client.DispatchEx("Word.Application")
                created_word = True
            except Exception:
                word = win32com.client.Dispatch("Word.Application")
                created_word = False
            word.Visible = False
            doc = word.Documents.Open(str(input_path))
            try:
                doc.SaveAs(str(output_path), FileFormat=17)  # wdFormatPDF
            finally:
                doc.Close(False)
            if output_path.exists():
                if progress:
                    progress(1.0, "转换完成")
                return output_path
        except Exception:
            pass
        finally:
            if word is not None and created_word:
                try:
                    word.Quit()
                except Exception:
                    pass

    raise RuntimeError(
        "未找到可用的办公文档转换方式。\n"
        "请安装 LibreOffice（推荐，可转 Word / Excel / PPT）；"
        "若只转 Word，也可安装 Microsoft Word 后重试。"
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
                        source_pages=result.source_pages,
                        warnings=result.warnings,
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
            source_pages=best.source_pages,
            warnings=best.warnings,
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
            # /select, 必须与路径连成同一参数，否则资源管理器常忽略选中
            subprocess.Popen(["explorer", f"/select,{path}"])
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
        # 新版 Tk 的 TKContentView 可能已从 NSView 继承拖放方法；add 失败时必须 replace
        objc.class_replaceMethod.argtypes = [
            ctypes.c_void_p,
            ctypes.c_void_p,
            ctypes.c_void_p,
            ctypes.c_char_p,
        ]
        objc.class_replaceMethod.restype = ctypes.c_void_p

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

        def _pb_type_names(pb: int) -> list[str]:
            names: list[str] = []
            try:
                types = send_p(pb, sel(b"types"))
                count = send_l(types, sel(b"count")) if types else 0
                for i in range(count):
                    item = send_p_l(types, sel(b"objectAtIndex:"), i)
                    raw = send_s(item, sel(b"UTF8String")) if item else None
                    if raw:
                        names.append(raw.decode("utf-8", errors="ignore"))
            except Exception:
                return names
            return names

        def _pb_accepts_file_drag(pb: int) -> bool:
            """
            鼠标拖放在 draggingEntered 时就能读到文件 URL。
            触控板拖放经常只先放上类型（含 promised-file-url），路径要到松手才写上。
            这时若返回拒绝，系统不会再调用 performDragOperation。
            """
            if not pb:
                return False
            if _pb_has_files(pb):
                return True
            names = [name.lower() for name in _pb_type_names(pb)]
            if not names:
                return True
            plain = (
                "public.utf8-plain-text",
                "public.utf16-plain-text",
                "public.rtf",
                "nstextpboardtype",
                "nsstringpboardtype",
            )
            if all(any(mark in name for mark in plain) for name in names):
                return False
            return True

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
                    for type_name in (
                        "public.file-url",
                        "com.apple.pasteboard.promised-file-url",
                        "text/uri-list",
                    ):
                        text_ns = send_p_p(pb, sel(b"stringForType:"), nsstr(type_name))
                        raw = send_s(text_ns, sel(b"UTF8String")) if text_ns else None
                        if not raw:
                            continue
                        text = raw.decode("utf-8", errors="surrogateescape").strip()
                        for line in text.splitlines():
                            line = line.strip()
                            if line.startswith("file://"):
                                paths.append(unquote(urlparse(line).path))
                            elif line.startswith("/"):
                                paths.append(line)
                    if paths:
                        return paths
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
                    valid = _pb_accepts_file_drag(pb)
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
                    # 触控板拖进来时，文件 URL 可能比 entered 晚一拍才出现
                    pb = send_p(sender, sel(b"draggingPasteboard"))
                    valid = _pb_accepts_file_drag(pb)
                    handler["drag_valid"] = valid
                    return 1 if valid else 0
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

            def _prepare_drag(self_ptr, _cmd, sender):
                try:
                    handler = _MACOS_DND_HANDLERS.get(int(self_ptr or 0))
                    if not handler:
                        return False
                    pb = send_p(sender, sel(b"draggingPasteboard"))
                    valid = _pb_accepts_file_drag(pb) or bool(_extract_paths(sender))
                    handler["drag_valid"] = valid
                    return bool(valid)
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

            def _install_method(selector: bytes, imp, types: bytes) -> None:
                sel_ptr = sel(selector)
                imp_ptr = ctypes.cast(imp, ctypes.c_void_p)
                # 优先 add；若方法已在本类存在则 replace，确保覆盖 NSView 默认「拒绝拖放」
                if not objc.class_addMethod(TKContentView, sel_ptr, imp_ptr, types):
                    objc.class_replaceMethod(TKContentView, sel_ptr, imp_ptr, types)

            # 拖放操作返回 NSUInteger → Q；BOOL 在 ObjC 编码里是 c（signed char）
            _install_method(b"draggingEntered:", cb_entered, b"Q@:@")
            _install_method(b"draggingUpdated:", cb_updated, b"Q@:@")
            _install_method(b"draggingExited:", cb_exited, b"v@:@")
            _install_method(b"draggingEnded:", cb_ended, b"v@:@")
            _install_method(b"prepareForDragOperation:", cb_prepare, b"c@:@")
            _install_method(b"performDragOperation:", cb_perform, b"c@:@")
            _MACOS_DND_INSTALLED = True

        # 找到当前 Tk 窗口对应的 TKContentView 并注册拖放类型
        root.update_idletasks()
        root.update()

        NSApplication = objc.objc_getClass(b"NSApplication")
        app = send_p(NSApplication, sel(b"sharedApplication"))
        wins = send_p(app, sel(b"windows"))
        win_count = send_l(wins, sel(b"count")) if wins else 0

        def _find_tk_content_view(view: int) -> Optional[int]:
            if not view:
                return None
            try:
                name = objc.object_getClassName(view) or b""
                if name == b"TKContentView":
                    return view
                subs = send_p(view, sel(b"subviews"))
                count = send_l(subs, sel(b"count")) if subs else 0
                for j in range(count):
                    hit = _find_tk_content_view(send_p_l(subs, sel(b"objectAtIndex:"), j))
                    if hit:
                        return hit
            except Exception:
                return None
            return None

        target_title = root.title()
        target_cv = None
        fallback_cv = None
        for i in range(win_count):
            win = send_p_l(wins, sel(b"objectAtIndex:"), i)
            cv = _find_tk_content_view(send_p(win, sel(b"contentView")))
            if not cv:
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
        send_v_p(types_arr, sel(b"addObject:"), nsstr("public.file-url"))
        # 触控板从访达拖文件时，松手前往往只有 promised file URL
        send_v_p(types_arr, sel(b"addObject:"), nsstr("com.apple.pasteboard.promised-file-url"))
        send_v_p(types_arr, sel(b"addObject:"), nsstr("NSPromiseContentsPboardType"))
        send_v_p(types_arr, sel(b"addObject:"), nsstr("public.url"))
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


def parse_page_rotations(spec: str) -> dict[int, int]:
    """解析「2:90,5:180」为 {页码: 角度}。空串返回空字典。"""
    text = (spec or "").strip()
    if not text:
        return {}
    mapping: dict[int, int] = {}
    for raw in re.split(r"[,，;；\s]+", text):
        if not raw:
            continue
        matched = re.fullmatch(r"(\d+)\s*[:=]\s*(0|90|180|270)", raw)
        if not matched:
            raise ValueError(f"单页旋转无法识别「{raw}」，请写成 2:90,5:180")
        mapping[int(matched.group(1))] = int(matched.group(2))
    return mapping


def keywords_from_template(text: str) -> list[str]:
    words: list[str] = []
    for line in (text or "").splitlines():
        item = line.strip()
        if item and not item.startswith("#"):
            words.append(item)
    return words


def order_paths_by_keywords(paths: Iterable[Path], keywords: list[str]) -> list[Path]:
    """按关键词把文件排到对应区段，未命中的保持原相对顺序并放在最后。"""
    items = list(paths)
    if not keywords:
        return items
    ranked = sorted(
        [(i, kw) for i, kw in enumerate(keywords) if kw],
        key=lambda pair: len(pair[1]),
        reverse=True,
    )
    buckets: dict[int, list[Path]] = {i: [] for i, _kw in enumerate(keywords)}
    rest: list[Path] = []
    for path in items:
        hit = None
        stem = path.stem
        for index, word in ranked:
            if word in stem:
                hit = index
                break
        if hit is None:
            rest.append(path)
        else:
            buckets[hit].append(path)
    ordered: list[Path] = []
    for index in range(len(keywords)):
        ordered.extend(buckets.get(index, []))
    ordered.extend(rest)
    return ordered


def render_name_template(
    template: str,
    *,
    seq: int,
    total: int,
    name: str,
    case_no: str = "",
    party: str = "",
    prefix: str = "",
) -> str:
    text = (template or "{seq}_{name}").strip() or "{seq}_{name}"
    repl = {
        "{seq}": f"{seq:02d}",
        "{n}": str(seq),
        "{total}": str(total),
        "{name}": name,
        "{case}": case_no or "",
        "{party}": party or "",
        "{prefix}": prefix or "",
    }
    for key, value in repl.items():
        text = text.replace(key, value)
    cleaned = _safe_filename_part(text, 80)
    return cleaned or f"{seq:02d}_{_safe_filename_part(name, 40)}"


def _unique_target(target: Path, src: Path, used: set[Path]) -> Path:
    candidate = target
    index = 2
    while candidate.resolve() in used or (
        candidate.exists() and candidate.resolve() != src.resolve()
    ):
        candidate = target.with_name(f"{target.stem}_{index}{target.suffix}")
        index += 1
    used.add(candidate.resolve())
    return candidate


def export_renamed_copies(
    paths: Iterable[str | Path],
    dest_dir: str | Path,
    template: str,
    *,
    case_no: str = "",
    party: str = "",
    prefix: str = "",
    inplace: bool = False,
) -> list[Path]:
    """按模板编号。默认复制为新文件；inplace 时直接改原文件名。"""
    sources = [Path(p).expanduser().resolve() for p in paths]
    if not sources:
        raise ValueError("没有可编号的文件")
    dest = Path(dest_dir).expanduser().resolve()
    if not inplace:
        dest.mkdir(parents=True, exist_ok=True)
    used: set[Path] = set()
    plans: list[tuple[Path, Path]] = []
    total = len(sources)
    for index, src in enumerate(sources, 1):
        stem = render_name_template(
            template,
            seq=index,
            total=total,
            name=_strip_known_suffixes(src.stem),
            case_no=case_no,
            party=party,
            prefix=prefix,
        )
        filename = f"{stem}{src.suffix.lower()}"
        folder = src.parent if inplace else dest
        target = _unique_target(folder / filename, src, used)
        plans.append((src, target))

    if not inplace:
        outputs: list[Path] = []
        for src, target in plans:
            if src.resolve() == target.resolve():
                outputs.append(src)
                continue
            shutil.copy2(src, target)
            outputs.append(target)
        return outputs

    staged: list[tuple[Path, Path, Path]] = []  # tmp, target, original
    try:
        for src, target in plans:
            if src.resolve() == target.resolve():
                staged.append((target, target, src))
                continue
            tmp = src.with_name(src.name + ".renaming")
            bump = 2
            while tmp.exists():
                tmp = src.with_name(f"{src.name}.renaming{bump}")
                bump += 1
            src.rename(tmp)
            staged.append((tmp, target, src))
        outputs: list[Path] = []
        for tmp, target, _original in staged:
            if tmp.resolve() != target.resolve():
                target.parent.mkdir(parents=True, exist_ok=True)
                if target.exists() and target.resolve() != tmp.resolve():
                    target = _unique_output_path(target, also_avoid_existing=True)
                tmp.rename(target)
            outputs.append(target)
        return outputs
    except Exception:
        # 回滚：把已改成 .renaming 的文件尽量改回原名
        for tmp, _target, original in reversed(staged):
            try:
                if tmp.exists() and tmp.resolve() != original.resolve():
                    if not original.exists():
                        tmp.rename(original)
            except Exception:
                pass
        raise


def rename_single_output(
    path: Path,
    seq: int,
    total: int,
    src: Path,
    template: str,
    case_no: str = "",
    party: str = "",
) -> Path:
    stem = render_name_template(
        template,
        seq=seq,
        total=total,
        name=_strip_known_suffixes(src.stem),
        case_no=case_no,
        party=party,
    )
    target = _unique_target(path.with_name(f"{stem}{path.suffix.lower()}"), path, set())
    if target.resolve() == path.resolve():
        return path
    path.replace(target)
    return target


def coverage_warning(parts: list[tuple[list[int], str]], total: int) -> str:
    covered: set[int] = set()
    for pages, _name in parts:
        covered.update(pages)
    missing = [page for page in range(1, total + 1) if page not in covered]
    if not missing:
        return ""
    return f"有 {len(missing)} 页未包含：{describe_pages(missing)}"


def write_process_report(
    rows: list[dict],
    dest_dir: str | Path,
    title: str = "处理报告",
    *,
    also_txt: bool = False,
) -> Path:
    """写出处理报告 PDF。默认只生成 PDF；also_txt=True 时另存同名 txt。"""
    dest = Path(dest_dir).expanduser().resolve()
    dest.mkdir(parents=True, exist_ok=True)
    stamp = time.strftime("%Y%m%d_%H%M%S")
    pdf_path = dest / f"处理报告_{stamp}.pdf"
    lines = [
        f"{APP_NAME} {title}",
        time.strftime("%Y-%m-%d %H:%M:%S"),
        "",
    ]
    for index, row in enumerate(rows, 1):
        lines.append(
            f"{index}. {row.get('name', '')}  "
            f"{row.get('src_pages', '?')}页→{row.get('out_pages', '?')}页  "
            f"{human_size(int(row.get('src_size') or 0))}→{human_size(int(row.get('out_size') or 0))}"
        )
        if row.get("output"):
            lines.append(f"    输出：{row.get('output')}")
        if row.get("note"):
            lines.append(f"    说明：{row.get('note')}")
        if row.get("warning"):
            lines.append(f"    核对：{row.get('warning')}")
    if not rows:
        lines.append("（没有成功条目）")
    if also_txt:
        (dest / f"处理报告_{stamp}.txt").write_text(
            "\n".join(lines) + "\n", encoding="utf-8"
        )

    fontfile = _find_cjk_fontfile()
    doc = pymupdf.open()
    try:
        page_w, page_h = 595.0, 842.0

        def flush(block: list[str]) -> None:
            if not block:
                return
            page = doc.new_page(width=page_w, height=page_h)
            body = "\n".join(block)
            kwargs = {"fontsize": 10, "align": pymupdf.TEXT_ALIGN_LEFT}
            if fontfile:
                kwargs["fontfile"] = fontfile
                kwargs["fontname"] = "pdfshrink-cjk"
            else:
                kwargs["fontname"] = "china-ss"
            page.insert_textbox(
                pymupdf.Rect(36, 36, page_w - 36, page_h - 36),
                body,
                **kwargs,
            )

        # 每页大约 42 行
        bucket: list[str] = []
        for line in lines:
            bucket.append(line)
            if len(bucket) >= 42:
                flush(bucket)
                bucket = []
        flush(bucket)
        if doc.page_count == 0:
            flush(["（空报告）"])
        _subset_fonts_safe(doc)
        doc.save(pdf_path.as_posix(), garbage=4, deflate=True)
    finally:
        doc.close()
    return pdf_path


def _estimate_skew_deg(page: pymupdf.Page) -> float:
    """用投影方差估计小角度倾斜（约 ±4°）。"""
    import math

    pix = page.get_pixmap(matrix=pymupdf.Matrix(0.18, 0.18), colorspace=pymupdf.csGRAY, alpha=False)
    width, height = pix.width, pix.height
    if width < 24 or height < 24:
        return 0.0
    raw = pix.samples
    best_angle = 0.0
    best_score = -1.0
    cx, cy = width / 2.0, height / 2.0
    for step in range(-8, 9):
        angle = step * 0.5
        rad = math.radians(angle)
        cos_a, sin_a = math.cos(rad), math.sin(rad)
        hist = [0] * height
        for y in range(0, height, 2):
            row = y * width
            for x in range(0, width, 2):
                if raw[row + x] < 170:
                    yr = (x - cx) * sin_a + (y - cy) * cos_a + cy
                    yi = int(yr)
                    if 0 <= yi < height:
                        hist[yi] += 1
        mean = sum(hist) / height
        score = sum((value - mean) * (value - mean) for value in hist)
        if score > best_score:
            best_score = score
            best_angle = angle
    return best_angle


def _is_cropbox_error(exc: BaseException) -> bool:
    msg = str(exc).lower()
    return "cropbox" in msg and "mediabox" in msg


def _normalize_page_boxes(page: pymupdf.Page) -> bool:
    """确保 CropBox ⊆ MediaBox，修复浮点/旋转导致 OCR、脱敏失败的页面。"""
    try:
        mb = pymupdf.Rect(page.mediabox)
        if mb.is_empty or mb.width < 1 or mb.height < 1:
            return False
        cb = pymupdf.Rect(page.cropbox)
        fixed = cb & mb
        # 向内收敛半个点，避免浮点边界触发 “CropBox not in MediaBox”
        inset = 0.5
        fixed = pymupdf.Rect(
            min(max(fixed.x0, mb.x0) + inset, mb.x1 - inset),
            min(max(fixed.y0, mb.y0) + inset, mb.y1 - inset),
            max(min(fixed.x1, mb.x1) - inset, mb.x0 + inset),
            max(min(fixed.y1, mb.y1) - inset, mb.y0 + inset),
        )
        if fixed.width < 2 or fixed.height < 2:
            fixed = pymupdf.Rect(
                mb.x0 + inset,
                mb.y0 + inset,
                mb.x1 - inset,
                mb.y1 - inset,
            )
        # 已足够接近则不动
        if (
            abs(fixed.x0 - cb.x0) < 0.2
            and abs(fixed.y0 - cb.y0) < 0.2
            and abs(fixed.x1 - cb.x1) < 0.2
            and abs(fixed.y1 - cb.y1) < 0.2
            and fixed.x0 >= mb.x0 - 1e-3
            and fixed.y0 >= mb.y0 - 1e-3
            and fixed.x1 <= mb.x1 + 1e-3
            and fixed.y1 <= mb.y1 + 1e-3
        ):
            return False
        page.set_cropbox(fixed)
        return True
    except Exception:
        try:
            mb = pymupdf.Rect(page.mediabox)
            inset = 0.5
            page.set_cropbox(
                pymupdf.Rect(mb.x0 + inset, mb.y0 + inset, mb.x1 - inset, mb.y1 - inset)
            )
            return True
        except Exception:
            return False


def _safe_set_cropbox(page: pymupdf.Page, rect: pymupdf.Rect) -> bool:
    """在 MediaBox 坐标系下安全设置 CropBox（避免旋转页用 page.rect 直接 set）。"""
    try:
        mb = pymupdf.Rect(page.mediabox)
        cb = pymupdf.Rect(page.cropbox)
        vis = page.rect
        if vis.width < 1 or vis.height < 1 or cb.width < 1 or cb.height < 1:
            return False
        # 把「可见区域 page.rect 上的裁切框」按比例映射到未旋转的 CropBox
        fx0 = (rect.x0 - vis.x0) / vis.width
        fy0 = (rect.y0 - vis.y0) / vis.height
        fx1 = (rect.x1 - vis.x0) / vis.width
        fy1 = (rect.y1 - vis.y0) / vis.height
        mapped = pymupdf.Rect(
            cb.x0 + fx0 * cb.width,
            cb.y0 + fy0 * cb.height,
            cb.x0 + fx1 * cb.width,
            cb.y0 + fy1 * cb.height,
        )
        mapped = mapped & mb & cb
        inset = 0.5
        mapped = pymupdf.Rect(
            round(max(mapped.x0, mb.x0) + inset, 2),
            round(max(mapped.y0, mb.y0) + inset, 2),
            round(min(mapped.x1, mb.x1) - inset, 2),
            round(min(mapped.y1, mb.y1) - inset, 2),
        )
        if mapped.width < 20 or mapped.height < 20:
            return False
        page.set_cropbox(mapped)
        return True
    except Exception as exc:
        if _is_cropbox_error(exc):
            _normalize_page_boxes(page)
            return False
        return False


def _deskew_document(doc: pymupdf.Document, dpi: int) -> int:
    changed = 0
    index = 0
    dpi = max(72, min(int(dpi or 120), 200))
    while index < doc.page_count:
        page = doc[index]
        _normalize_page_boxes(page)
        # 文字版页面跳过纠偏，显著加快大卷宗
        if not _page_looks_scanned(page):
            index += 1
            continue
        angle = _estimate_skew_deg(page)
        if abs(angle) < 0.4:
            index += 1
            continue
        matrix = pymupdf.Matrix(dpi / 72.0, dpi / 72.0).prerotate(-angle)
        pix = page.get_pixmap(matrix=matrix, alpha=False)
        try:
            width_pt = pix.width * 72.0 / dpi
            height_pt = pix.height * 72.0 / dpi
            new_page = doc.new_page(width=width_pt, height=height_pt)
            new_page.insert_image(new_page.rect, pixmap=pix)
        finally:
            try:
                pix = None
            except Exception:
                pass
        doc.move_page(new_page.number, index)
        doc.delete_page(index + 1)
        changed += 1
        index += 1
    return changed


def _autocrop_page(page: pymupdf.Page) -> bool:
    _normalize_page_boxes(page)
    matrix = pymupdf.Matrix(0.12, 0.12)
    try:
        pix = page.get_pixmap(matrix=matrix, colorspace=pymupdf.csGRAY, alpha=False)
    except Exception as exc:
        if _is_cropbox_error(exc):
            _normalize_page_boxes(page)
            try:
                pix = page.get_pixmap(matrix=matrix, colorspace=pymupdf.csGRAY, alpha=False)
            except Exception:
                return False
        else:
            return False
    try:
        width, height = pix.width, pix.height
        if width < 8 or height < 8:
            return False
        raw = pix.samples
        rows = [
            y for y in range(height) if any(raw[y * width + x] < 248 for x in range(width))
        ]
        if not rows:
            return False
        y0, y1 = rows[0], rows[-1]
        cols = [
            x
            for x in range(width)
            if any(raw[y * width + x] < 248 for y in range(y0, y1 + 1))
        ]
        if not cols:
            return False
        rect = page.rect
        sx = rect.width / width
        sy = rect.height / height
        pad = 4.0
        box = pymupdf.Rect(
            max(rect.x0, rect.x0 + cols[0] * sx - pad),
            max(rect.y0, rect.y0 + rows[0] * sy - pad),
            min(rect.x1, rect.x0 + (cols[-1] + 1) * sx + pad),
            min(rect.y1, rect.y0 + (rows[-1] + 1) * sy + pad),
        )
        if box.width < 20 or box.height < 20:
            return False
        if (
            box.x0 - rect.x0 < 8
            and box.y0 - rect.y0 < 8
            and rect.x1 - box.x1 < 8
            and rect.y1 - box.y1 < 8
        ):
            return False
        return _safe_set_cropbox(page, box)
    finally:
        try:
            pix = None
        except Exception:
            pass


def _apply_rotate_map(doc: pymupdf.Document, spec: str) -> int:
    mapping = parse_page_rotations(spec)
    applied = 0
    for page_no, degrees in mapping.items():
        if degrees % 360 == 0:
            continue
        if page_no < 1 or page_no > doc.page_count:
            raise ValueError(f"单页旋转：第 {page_no} 页不存在（共 {doc.page_count} 页）")
        page = doc[page_no - 1]
        page.set_rotation((page.rotation + degrees) % 360)
        applied += 1
    return applied


def check_ocr_dependency(force: bool = False) -> tuple[bool, str]:
    """检测本机 Tesseract 与 chi_sim。结果缓存；force=True 时重检。"""
    global _OCR_READY_CACHE
    if _OCR_READY_CACHE is not None and not force:
        return _OCR_READY_CACHE
    exe = shutil.which("tesseract")
    if not exe:
        for cand in (
            "/usr/local/bin/tesseract",
            "/opt/homebrew/bin/tesseract",
            r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        ):
            if Path(cand).exists():
                exe = cand
                break
    if not exe:
        _OCR_READY_CACHE = (
            False,
            "未找到 Tesseract。macOS 可用 brew install tesseract tesseract-lang；"
            "Windows 请安装 Tesseract-OCR 并勾选中文简体。",
        )
        return _OCR_READY_CACHE
    try:
        proc = subprocess.run(
            [exe, "--list-langs"],
            capture_output=True,
            text=True,
            timeout=20,
        )
        langs = (proc.stdout or "") + "\n" + (proc.stderr or "")
    except Exception as exc:
        _OCR_READY_CACHE = (False, f"无法运行 Tesseract：{exc}")
        return _OCR_READY_CACHE
    if "chi_sim" not in langs:
        _OCR_READY_CACHE = (
            False,
            f"已找到 Tesseract（{exe}），但缺少中文语言包 chi_sim。"
            "请安装 tesseract-lang 或补充 tessdata。",
        )
        return _OCR_READY_CACHE
    _OCR_READY_CACHE = (True, f"OCR 可用：{exe}（含 chi_sim）")
    return _OCR_READY_CACHE


PHONE_INBOX_DIRNAME = "PDF律卷王-手机传入"


def _user_documents_dir() -> Path:
    """
    跨平台「文档」目录。
    - Windows：优先系统「文档」已知文件夹（中文系统也是文档，不是写死 Documents）
    - macOS/Linux：~/Documents，其次 ~/文档
    """
    if sys.platform.startswith("win"):
        try:
            buf = ctypes.create_unicode_buffer(260)
            # CSIDL_PERSONAL = 5 → 当前用户「文档」
            if ctypes.windll.shell32.SHGetFolderPathW(None, 5, None, 0, buf) == 0:
                p = Path(buf.value)
                if str(p).strip():
                    return p
        except Exception:
            pass
        for cand in (
            Path(os.environ.get("USERPROFILE", str(Path.home()))) / "Documents",
            Path.home() / "Documents",
            Path.home() / "文档",
        ):
            if cand.is_dir():
                return cand
        return Path(os.environ.get("USERPROFILE", str(Path.home())))
    for cand in (Path.home() / "Documents", Path.home() / "文档"):
        if cand.is_dir():
            return cand
    return Path.home()


def phone_inbox_dir() -> Path:
    """手机传入默认收件夹：各系统「文档」下的 PDF律卷王-手机传入。"""
    return _user_documents_dir() / PHONE_INBOX_DIRNAME


def phone_inbox_howto_text(folder: Optional[Path] = None) -> str:
    """按当前操作系统生成收件夹使用说明。"""
    target = Path(folder) if folder else phone_inbox_dir()
    if sys.platform.startswith("win"):
        transfer = (
            "推荐传法（Windows）：\n"
            "1) 微信 / QQ 电脑版：手机发图到「文件传输助手」，另存到本文件夹\n"
            "2) 数据线：手机设为文件传输，把相册照片复制到本文件夹\n"
            "3) 附近共享 / 蓝牙 / 网盘（百度网盘、OneDrive 等）同步后拷入本文件夹\n"
            "4) 同一局域网：用共享文件夹或手机「无线传文件」类 App 传到本机后再放入\n"
        )
        open_tip = "在资源管理器中打开本文件夹即可粘贴文件。"
    elif sys.platform == "darwin":
        transfer = (
            "推荐传法（macOS）：\n"
            "1) iPhone：隔空投送（AirDrop）到本机，文件常在「下载」；再拖入本文件夹\n"
            "2) 微信 / QQ 电脑版：接收图片后另存到本文件夹\n"
            "3) iCloud 云盘 / 照片：在访达中复制到本文件夹\n"
            "4) Android：数据线、附近共享或网盘同步到本文件夹\n"
        )
        open_tip = "在访达中打开本文件夹即可拖入文件。"
    else:
        transfer = (
            "推荐传法：\n"
            "1) 微信 / QQ 电脑版另存图片到本文件夹\n"
            "2) 数据线或网盘同步后拷入本文件夹\n"
            "3) 局域网共享 / 蓝牙传输到本机后再放入\n"
        )
        open_tip = "用文件管理器打开本文件夹即可放入文件。"
    return (
        "【PDF律卷王 · 手机传入收件夹】\n"
        f"{APP_COPYRIGHT}\n\n"
        f"本机路径：\n{target}\n\n"
        "把手机拍的材料放到本文件夹，再在软件里点「从收件夹导入」。\n"
        f"{open_tip}\n\n"
        f"{transfer}\n"
        "导入后建议先点「一键整理翻拍件」，再 OCR / 脱敏 / 送达导出。\n"
    )


def ensure_phone_inbox() -> Path:
    """创建收件夹并写入/刷新简短使用说明（随系统区分传法）。"""
    folder = phone_inbox_dir()
    folder.mkdir(parents=True, exist_ok=True)
    tip = folder / "使用说明.txt"
    text = phone_inbox_howto_text(folder)
    try:
        # 路径或系统说明变更时覆盖，便于从 Mac 说明迁到 Windows
        if (not tip.exists()) or tip.read_text(encoding="utf-8") != text:
            tip.write_text(text, encoding="utf-8")
    except Exception:
        try:
            tip.write_text(text, encoding="utf-8")
        except Exception:
            pass
    return folder


def list_phone_inbox_files(folder: Optional[Path] = None) -> list[Path]:
    """列出收件夹中可导入的图片/PDF（跳过说明文件）。"""
    root = Path(folder) if folder else phone_inbox_dir()
    if not root.is_dir():
        return []
    out: list[Path] = []
    for path in sorted(root.iterdir(), key=lambda p: p.stat().st_mtime, reverse=True):
        if not path.is_file():
            continue
        if path.name.startswith(".") or path.name == "使用说明.txt":
            continue
        suf = path.suffix.lower()
        if suf == ".pdf" or suf in IMAGE_EXTENSIONS:
            out.append(path)
    return out


def ocr_install_plan() -> dict[str, object]:
    """返回当前平台的 OCR 安装说明与可执行动作。"""
    ok, tip = check_ocr_dependency(force=True)
    brew = shutil.which("brew")
    if sys.platform == "darwin":
        cmd = "brew install tesseract tesseract-lang"
        return {
            "ok": ok,
            "status": tip,
            "title": "macOS：用 Homebrew 安装 Tesseract + 中文包",
            "commands": [cmd],
            "can_auto_install": bool(brew),
            "auto_label": "一键 brew 安装",
            "help_url": "https://formulae.brew.sh/formula/tesseract",
            "notes": (
                "若提示未找到 brew，请先安装 Homebrew：https://brew.sh\n"
                "安装完成后点「重新检测」。"
            ),
        }
    if sys.platform.startswith("win"):
        return {
            "ok": ok,
            "status": tip,
            "title": "Windows：安装 Tesseract-OCR（勾选中文简体）",
            "commands": [
                "下载安装包后运行，组件里勾选 Chinese - Simplified (chi_sim)",
                "默认路径通常为 C:\\Program Files\\Tesseract-OCR\\",
            ],
            "can_auto_install": False,
            "auto_label": "",
            "help_url": "https://github.com/UB-Mannheim/tesseract/wiki",
            "notes": (
                "推荐 UB Mannheim 安装包。安装后若仍检测失败，可将安装目录加入 PATH，"
                "或重启本软件后再点「重新检测」。"
            ),
        }
    return {
        "ok": ok,
        "status": tip,
        "title": "Linux：用包管理器安装 tesseract 与 chi_sim",
        "commands": [
            "sudo apt install tesseract-ocr tesseract-ocr-chi-sim",
            "# 或：sudo dnf install tesseract tesseract-langpack-chi_sim",
        ],
        "can_auto_install": False,
        "auto_label": "",
        "help_url": "https://tesseract-ocr.github.io/tessdoc/Installation.html",
        "notes": "安装完成后点「重新检测」。",
    }


def try_auto_install_tesseract(
    progress: Optional[Callable[[float, str], None]] = None,
) -> tuple[bool, str]:
    """尝试自动安装（目前仅 macOS + Homebrew）。"""
    if sys.platform != "darwin":
        return False, "当前系统请按界面说明手动安装。"
    brew = shutil.which("brew")
    if not brew:
        return False, "未找到 Homebrew。请先安装：https://brew.sh"
    if progress:
        progress(0.1, "brew install tesseract…")
    try:
        proc = subprocess.run(
            [brew, "install", "tesseract", "tesseract-lang"],
            capture_output=True,
            text=True,
            timeout=1800,
        )
    except subprocess.TimeoutExpired:
        return False, "安装超时。请在「终端」手动执行：brew install tesseract tesseract-lang"
    except Exception as exc:
        return False, f"安装失败：{exc}"
    log = ((proc.stdout or "") + "\n" + (proc.stderr or "")).strip()
    if progress:
        progress(0.9, "检测 OCR…")
    ok, tip = check_ocr_dependency(force=True)
    if ok:
        return True, tip
    detail = log[-800:] if log else tip
    return False, f"安装命令已结束，但仍未就绪。\n{tip}\n\n{detail}"


def _enhance_scan_image(img: Image.Image) -> Image.Image:
    """翻拍件增强：自动对比度 + 轻度锐化提亮（保留印章色彩）。"""
    out = img.convert("RGB")
    out = ImageOps.autocontrast(out, cutoff=1)
    out = ImageEnhance.Contrast(out).enhance(1.28)
    out = ImageEnhance.Brightness(out).enhance(1.06)
    out = ImageEnhance.Sharpness(out).enhance(1.4)
    return out


def _detect_paper_bbox_px(
    img: Image.Image, *, thr: int = 145
) -> Optional[tuple[int, int, int, int]]:
    """在深色背景上找浅色纸张外接框（像素坐标）。"""
    gray = img.convert("L")
    w, h = gray.size
    if w < 32 or h < 32:
        return None
    scale = max(1, max(w, h) // 900)
    small = gray.resize((max(8, w // scale), max(8, h // scale)))
    sw, sh = small.size
    raw = small.tobytes()
    rows = [
        y
        for y in range(sh)
        if any(raw[y * sw + x] >= thr for x in range(0, sw, 2))
    ]
    if not rows:
        return None
    y0, y1 = rows[0], rows[-1]
    cols = [
        x
        for x in range(sw)
        if any(raw[y * sw + x] >= thr for y in range(y0, y1 + 1, 2))
    ]
    if not cols:
        return None
    x0, x1 = cols[0], cols[-1]
    # 纸张占比过小/过大则认为不可靠
    area = (x1 - x0 + 1) * (y1 - y0 + 1)
    if area < sw * sh * 0.18 or area > sw * sh * 0.98:
        return None
    pad = max(2, int(min(sw, sh) * 0.012))
    bx0 = max(0, (x0 - pad) * scale)
    by0 = max(0, (y0 - pad) * scale)
    bx1 = min(w, (x1 + 1 + pad) * scale)
    by1 = min(h, (y1 + 1 + pad) * scale)
    if bx1 - bx0 < 40 or by1 - by0 < 40:
        return None
    return bx0, by0, bx1, by1


def _estimate_skew_deg_from_image(img: Image.Image) -> float:
    """粗估图片倾斜角（度），范围约 ±8°。"""
    gray = img.convert("L")
    w, h = gray.size
    limit = 360
    scale = max(1.0, max(w, h) / limit)
    sw, sh = max(16, int(w / scale)), max(16, int(h / scale))
    small = gray.resize((sw, sh), _PIL_BILINEAR)
    thr = 168

    def score(angle: float) -> float:
        rot = small if angle == 0 else small.rotate(angle, resample=_PIL_BILINEAR, fillcolor=255)
        data = rot.tobytes()
        try:
            import numpy as np

            arr = np.frombuffer(data, dtype=np.uint8).reshape(sh, sw)
            counts = np.count_nonzero(arr[:, ::2] < thr, axis=1)
            return float(counts.var())
        except Exception:
            row_sums = [
                sum(1 for x in range(0, sw, 2) if data[y * sw + x] < thr) for y in range(sh)
            ]
            mean = sum(row_sums) / max(len(row_sums), 1)
            return sum((v - mean) ** 2 for v in row_sums) / max(len(row_sums), 1)

    best_angle = 0.0
    best_score = -1.0
    for angle in range(-8, 9):
        var = score(float(angle))
        if var > best_score:
            best_score = var
            best_angle = float(angle)
    fine_best = best_angle
    for tenths in range(-4, 5):
        angle = best_angle + tenths / 10.0
        if angle < -8 or angle > 8:
            continue
        var = score(angle)
        if var > best_score:
            best_score = var
            fine_best = angle
    if abs(fine_best) < 0.35:
        return 0.0
    return max(-8.0, min(8.0, fine_best))


def _magic_y_lut() -> list[int]:
    """把纸色推白，文字略压深，中间调（印章亮度）尽量不动。"""
    lut: list[int] = []
    for i in range(256):
        if i < 72:
            lut.append(int(i * 0.90))
        elif i < 152:
            lut.append(i)
        elif i < 208:
            t = (i - 152) / 56.0
            lut.append(int(152 + t * 88))
        else:
            t = (i - 208) / 47.0
            lut.append(min(255, int(240 + t * 15)))
    return lut


_MAGIC_Y_LUT = _magic_y_lut()


def _otsu_threshold(hist: list[int]) -> int:
    total = sum(hist)
    if total <= 0:
        return 128
    sum_all = sum(i * hist[i] for i in range(256))
    sum_b = 0
    w_b = 0
    best_var = -1.0
    thr = 128
    for i, count in enumerate(hist):
        w_b += count
        if w_b == 0:
            continue
        w_f = total - w_b
        if w_f == 0:
            break
        sum_b += i * count
        mean_b = sum_b / w_b
        mean_f = (sum_all - sum_b) / w_f
        var = w_b * w_f * (mean_b - mean_f) ** 2
        if var > best_var:
            best_var = var
            thr = i
    return thr


def _largest_bright_corners(
    mask: bytearray, w: int, h: int
) -> Optional[tuple[tuple[int, int], tuple[int, int], tuple[int, int], tuple[int, int], int]]:
    """最大亮色连通域的四角：左上、右上、右下、左下。"""
    visited = bytearray(w * h)
    best_area = 0
    best = None
    for start, val in enumerate(mask):
        if val < 128 or visited[start]:
            continue
        stack = [start]
        visited[start] = 1
        area = 0
        min_s = 10**9
        max_s = -1
        min_d = 10**9
        max_d = -10**9
        tl = tr = br = bl = (0, 0)
        while stack:
            i = stack.pop()
            y, x = divmod(i, w)
            area += 1
            sxy = x + y
            dxy = x - y
            if sxy < min_s:
                min_s = sxy
                tl = (x, y)
            if sxy > max_s:
                max_s = sxy
                br = (x, y)
            if dxy > max_d:
                max_d = dxy
                tr = (x, y)
            if dxy < min_d:
                min_d = dxy
                bl = (x, y)
            if x > 0:
                j = i - 1
                if not visited[j] and mask[j] >= 128:
                    visited[j] = 1
                    stack.append(j)
            if x + 1 < w:
                j = i + 1
                if not visited[j] and mask[j] >= 128:
                    visited[j] = 1
                    stack.append(j)
            if y > 0:
                j = i - w
                if not visited[j] and mask[j] >= 128:
                    visited[j] = 1
                    stack.append(j)
            if y + 1 < h:
                j = i + w
                if not visited[j] and mask[j] >= 128:
                    visited[j] = 1
                    stack.append(j)
        if area > best_area:
            best_area = area
            best = (tl, tr, br, bl, area)
    return best


def _paper_mask_threshold(raw: bytes, sw: int, sh: int) -> Optional[int]:
    """用画面边缘（桌面）和中心（纸张）的亮度差定阈值。纸边贴满画面时返回 None。"""
    band = max(2, int(min(sw, sh) * 0.07))
    border: list[int] = []
    center: list[int] = []
    cx0, cx1 = sw // 5, sw * 4 // 5
    cy0, cy1 = sh // 5, sh * 4 // 5
    for y in range(0, sh, 2):
        row = y * sw
        for x in range(0, sw, 2):
            p = raw[row + x]
            if x < band or y < band or x >= sw - band or y >= sh - band:
                border.append(p)
            elif cx0 <= x < cx1 and cy0 <= y < cy1:
                center.append(p)
    if len(border) < 16 or len(center) < 16:
        return None
    border.sort()
    center.sort()
    # 边缘取偏暗的一档，避免纸张已经贴到某一边时把阈值抬得太高
    b_ref = border[len(border) // 5]
    c_ref = center[len(center) // 2]
    if c_ref < b_ref + 16:
        return None
    return int(b_ref + 0.40 * (c_ref - b_ref))


def _quad_area(pts: list[tuple[float, float]]) -> float:
    area = 0.0
    for i in range(4):
        x1, y1 = pts[i]
        x2, y2 = pts[(i + 1) % 4]
        area += x1 * y2 - x2 * y1
    return abs(area) * 0.5


def _quad_is_convex(pts: list[tuple[float, float]]) -> bool:
    signs: list[float] = []
    for i in range(4):
        x1, y1 = pts[i]
        x2, y2 = pts[(i + 1) % 4]
        x3, y3 = pts[(i + 2) % 4]
        cross = (x2 - x1) * (y3 - y2) - (y2 - y1) * (x3 - x2)
        if abs(cross) < 1e-3:
            return False
        signs.append(cross)
    return all(s > 0 for s in signs) or all(s < 0 for s in signs)


def _corner_angle_deg(
    a: tuple[float, float], b: tuple[float, float], c: tuple[float, float]
) -> float:
    v1 = (a[0] - b[0], a[1] - b[1])
    v2 = (c[0] - b[0], c[1] - b[1])
    n1 = math.hypot(v1[0], v1[1])
    n2 = math.hypot(v2[0], v2[1])
    if n1 < 1e-6 or n2 < 1e-6:
        return 0.0
    cos = max(-1.0, min(1.0, (v1[0] * v2[0] + v1[1] * v2[1]) / (n1 * n2)))
    return math.degrees(math.acos(cos))


def _quad_acceptable(quad: list[tuple[float, float]], w: int, h: int) -> bool:
    if len(quad) != 4 or w < 16 or h < 16:
        return False
    min_side = min(w, h)
    for i in range(4):
        for j in range(i + 1, 4):
            if math.hypot(quad[i][0] - quad[j][0], quad[i][1] - quad[j][1]) < min_side * 0.12:
                return False
    if not _quad_is_convex(quad):
        return False
    area = _quad_area(quad)
    if area < w * h * 0.12 or area > w * h * 0.97:
        return False
    for i in range(4):
        ang = _corner_angle_deg(quad[(i - 1) % 4], quad[i], quad[(i + 1) % 4])
        if ang < 36 or ang > 150:
            return False
    return True


def _quad_hugs_frame(quad: list[tuple[float, float]], w: int, h: int) -> bool:
    """四角贴着照片外框，说明把桌面也收进来了，不能拿来拉正。"""
    margin = 0.025 * max(w, h)
    near = 0
    for x, y in quad:
        if x <= margin or y <= margin or x >= w - 1 - margin or y >= h - 1 - margin:
            near += 1
    return near >= 3


def _downscale_gray(img: Image.Image, long_side: int = 480) -> tuple[bytes, int, int, float, float]:
    w, h = img.size
    scale = max(w, h) / float(long_side)
    if scale < 1:
        scale = 1.0
    sw = max(48, int(round(w / scale)))
    sh = max(48, int(round(h / scale)))
    small = img.convert("L").resize((sw, sh), _PIL_BILINEAR)
    try:
        small = small.filter(ImageFilter.GaussianBlur(radius=1.05))
    except Exception:
        pass
    return small.tobytes(), sw, sh, w / sw, h / sh


def _gradient_mag(raw: bytes, sw: int, sh: int) -> bytearray:
    mag = bytearray(sw * sh)
    for y in range(1, sh - 1):
        row = y * sw
        for x in range(1, sw - 1):
            i = row + x
            gx = abs(raw[i + 1] - raw[i - 1])
            gy = abs(raw[i + sw] - raw[i - sw])
            mag[i] = min(255, gx + gy)
    return mag


def _edge_threshold(mag: bytearray) -> int:
    hist = [0] * 256
    for v in mag:
        hist[v] += 1
    total = sum(hist)
    need = total * 0.82
    acc = 0
    thr = 24
    for i, count in enumerate(hist):
        acc += count
        if acc >= need:
            thr = i
            break
    return max(16, min(thr, 70))


def _dominant_edge_points(
    pts: list[tuple[float, float]], vertical: bool
) -> list[tuple[float, float]]:
    """去掉桌面、横线造成的离群点，只留最集中的那一段纸边。"""
    if len(pts) < 6:
        return pts
    coord = 0 if vertical else 1
    bin_size = 8.0
    bins: dict[int, list[tuple[float, float]]] = {}
    for p in pts:
        key = int(p[coord] // bin_size)
        bins.setdefault(key, []).append(p)
    best: list[tuple[float, float]] = []
    for key in bins:
        group: list[tuple[float, float]] = []
        for delta in range(-3, 4):
            group.extend(bins.get(key + delta, []))
        if len(group) > len(best):
            best = group
    return best or pts


def _fit_edge_line(
    pts: list[tuple[float, float]], vertical: bool
) -> Optional[tuple[float, float]]:
    """竖边拟合 x = a*y + b，横边拟合 y = a*x + b。返回 (a, b)。"""
    pts = _dominant_edge_points(pts, vertical)
    if len(pts) < 6:
        return None
    if vertical:
        indep = [p[1] for p in pts]
        dep = [p[0] for p in pts]
    else:
        indep = [p[0] for p in pts]
        dep = [p[1] for p in pts]
    n = float(len(pts))
    mean_i = sum(indep) / n
    mean_d = sum(dep) / n
    var_i = sum((v - mean_i) ** 2 for v in indep)
    if var_i < 1e-3:
        # 边几乎与坐标轴垂直，退化为常数
        return (0.0, mean_d)
    cov = sum((indep[i] - mean_i) * (dep[i] - mean_d) for i in range(len(pts)))
    a = cov / var_i
    b = mean_d - a * mean_i
    resid = [abs(dep[i] - (a * indep[i] + b)) for i in range(len(pts))]
    order = sorted(range(len(pts)), key=lambda i: resid[i])
    keep_n = max(6, int(len(pts) * 0.8))
    kept = [pts[i] for i in order[:keep_n]]
    if len(kept) < len(pts):
        indep = [p[1] if vertical else p[0] for p in kept]
        dep = [p[0] if vertical else p[1] for p in kept]
        n = float(len(kept))
        mean_i = sum(indep) / n
        mean_d = sum(dep) / n
        var_i = sum((v - mean_i) ** 2 for v in indep)
        if var_i < 1e-3:
            return (0.0, mean_d)
        cov = sum((indep[i] - mean_i) * (dep[i] - mean_d) for i in range(len(kept)))
        a = cov / var_i
        b = mean_d - a * mean_i
        resid = [abs(dep[i] - (a * indep[i] + b)) for i in range(len(kept))]
    resid.sort()
    if resid[len(resid) // 2] > 12:
        return None
    return (a, b)


def _intersect_edges(
    left: tuple[float, float],
    right: tuple[float, float],
    top: tuple[float, float],
    bottom: tuple[float, float],
) -> Optional[list[tuple[float, float]]]:
    """left/right: x=a*y+b；top/bottom: y=a*x+b。顺序：左上、右上、右下、左下。"""

    def cross(vert: tuple[float, float], horiz: tuple[float, float]) -> Optional[tuple[float, float]]:
        av, bv = vert
        ah, bh = horiz
        denom = 1.0 - av * ah
        if abs(denom) < 1e-4:
            return None
        x = (av * bh + bv) / denom
        y = ah * x + bh
        return x, y

    tl = cross(left, top)
    tr = cross(right, top)
    br = cross(right, bottom)
    bl = cross(left, bottom)
    if not all((tl, tr, br, bl)):
        return None
    return [tl, tr, br, bl]  # type: ignore[list-item]


def _edge_document_quad(
    raw: bytes, mag: bytearray, sw: int, sh: int, thr: int
) -> Optional[list[tuple[float, float]]]:
    """从照片四边向内找纸张边界，避开纸面内部的横线。"""

    def scan(side: str) -> list[tuple[float, float]]:
        pts: list[tuple[float, float]] = []
        if side in ("left", "right"):
            y0, y1 = int(sh * 0.12), int(sh * 0.88)
            step = max(1, sh // 36)
            inward_limit = int(sw * 0.46)
            for y in range(y0, y1, step):
                xs = range(2, inward_limit) if side == "left" else range(sw - 3, sw - inward_limit, -1)
                for x in xs:
                    i = y * sw + x
                    if mag[i] < thr:
                        continue
                    if side == "left" and raw[i + 2] + 6 < raw[max(0, i - 2)]:
                        continue
                    if side == "right" and raw[i - 2] + 6 < raw[min(sw * sh - 1, i + 2)]:
                        continue
                    # 进入纸张：沿扫描方向再往里应更亮
                    if side == "left" and raw[min(sw * sh - 1, i + 3)] < raw[i] - 4:
                        continue
                    if side == "right" and raw[max(0, i - 3)] < raw[i] - 4:
                        continue
                    pts.append((float(x), float(y)))
                    break
        else:
            x0, x1 = int(sw * 0.12), int(sw * 0.88)
            step = max(1, sw // 36)
            inward_limit = int(sh * 0.46)
            for x in range(x0, x1, step):
                ys = range(2, inward_limit) if side == "top" else range(sh - 3, sh - inward_limit, -1)
                for y in ys:
                    i = y * sw + x
                    if mag[i] < thr:
                        continue
                    if side == "top" and raw[min(sw * sh - 1, i + 3 * sw)] < raw[i] - 4:
                        continue
                    if side == "bottom" and raw[max(0, i - 3 * sw)] < raw[i] - 4:
                        continue
                    pts.append((float(x), float(y)))
                    break
        return pts

    left = _fit_edge_line(scan("left"), True)
    right = _fit_edge_line(scan("right"), True)
    top = _fit_edge_line(scan("top"), False)
    bottom = _fit_edge_line(scan("bottom"), False)
    if not all((left, right, top, bottom)):
        return None
    return _intersect_edges(left, right, top, bottom)  # type: ignore[arg-type]


def _brightness_document_quad(
    raw: bytes, sw: int, sh: int
) -> Optional[list[tuple[float, float]]]:
    thr = _paper_mask_threshold(raw, sw, sh)
    if thr is None:
        return None
    mask = bytearray(sw * sh)
    for i, p in enumerate(raw):
        if p >= thr:
            mask[i] = 255
    found = _largest_bright_corners(mask, sw, sh)
    if not found:
        return None
    tl, tr, br, bl, area = found
    if area < sw * sh * 0.12 or area > sw * sh * 0.92:
        return None
    return [
        (float(tl[0]), float(tl[1])),
        (float(tr[0]), float(tr[1])),
        (float(br[0]), float(br[1])),
        (float(bl[0]), float(bl[1])),
    ]


def _detect_document_quad(img: Image.Image) -> Optional[list[tuple[float, float]]]:
    """
    找纸张四角（原图像素，顺序：左上、右上、右下、左下）。
    先沿照片边缘找纸边，浅色桌面也能用；亮度法只作兜底。
    """
    w, h = img.size
    if w < 80 or h < 80:
        return None
    # 只在纸和背景亮度差得开时用四角。浅色桌面会被收进纸里，拉正后字会被拉斜。
    raw, sw, sh, sx, sy = _downscale_gray(img)
    small_quad = _brightness_document_quad(raw, sw, sh)
    if not small_quad:
        return None
    quad = [(x * sx, y * sy) for x, y in small_quad]
    if _quad_hugs_frame(quad, w, h) or not _quad_acceptable(quad, w, h):
        return None
    return quad


def _quad_nearly_axis_aligned(
    quad: list[tuple[float, float]], size: tuple[int, int], *, tol_ratio: float = 0.025
) -> bool:
    w, h = size
    xs = [p[0] for p in quad]
    ys = [p[1] for p in quad]
    x0, x1 = min(xs), max(xs)
    y0, y1 = min(ys), max(ys)
    corners = ((x0, y0), (x1, y0), (x1, y1), (x0, y1))
    tol = tol_ratio * max(w, h)
    for px, py in quad:
        if min(math.hypot(px - cx, py - cy) for cx, cy in corners) > tol:
            return False
    return True


def _quad_crop_box(
    quad: list[tuple[float, float]], size: tuple[int, int], *, pad_ratio: float = 0.006
) -> Optional[tuple[int, int, int, int]]:
    w, h = size
    xs = [p[0] for p in quad]
    ys = [p[1] for p in quad]
    pad = max(1, int(min(w, h) * pad_ratio))
    x0 = max(0, int(math.floor(min(xs))) - pad)
    y0 = max(0, int(math.floor(min(ys))) - pad)
    x1 = min(w, int(math.ceil(max(xs))) + pad)
    y1 = min(h, int(math.ceil(max(ys))) + pad)
    if x1 - x0 < 40 or y1 - y0 < 40:
        return None
    return x0, y0, x1, y1


def _inset_quad(
    quad: list[tuple[float, float]], ratio: float = 0.012
) -> list[tuple[float, float]]:
    cx = sum(p[0] for p in quad) / 4.0
    cy = sum(p[1] for p in quad) / 4.0
    return [(x + (cx - x) * ratio, y + (cy - y) * ratio) for x, y in quad]


def _solve_linear_8(rows: list[list[float]]) -> Optional[list[float]]:
    n = 8
    m = [row[:] for row in rows]
    for col in range(n):
        pivot = max(range(col, n), key=lambda r: abs(m[r][col]))
        if abs(m[pivot][col]) < 1e-8:
            return None
        if pivot != col:
            m[col], m[pivot] = m[pivot], m[col]
        div = m[col][col]
        for j in range(col, n + 1):
            m[col][j] /= div
        for r in range(n):
            if r == col:
                continue
            factor = m[r][col]
            if factor == 0.0:
                continue
            for j in range(col, n + 1):
                m[r][j] -= factor * m[col][j]
    return [m[i][n] for i in range(n)]


def _perspective_coeffs(
    src: list[tuple[float, float]], dst_w: int, dst_h: int
) -> Optional[list[float]]:
    """Pillow 透视系数：输出像素映射回输入四角。src 顺序为左上、右上、右下、左下。"""
    dest = (
        (0.0, 0.0),
        (float(dst_w - 1), 0.0),
        (float(dst_w - 1), float(dst_h - 1)),
        (0.0, float(dst_h - 1)),
    )
    rows: list[list[float]] = []
    for (u, v), (x, y) in zip(src, dest):
        rows.append([x, y, 1.0, 0.0, 0.0, 0.0, -u * x, -u * y, u])
        rows.append([0.0, 0.0, 0.0, x, y, 1.0, -v * x, -v * y, v])
    return _solve_linear_8(rows)


def _point_in_quad(x: float, y: float, pts: list[tuple[float, float]]) -> bool:
    inside = False
    j = len(pts) - 1
    for i, (xi, yi) in enumerate(pts):
        xj, yj = pts[j]
        if ((yi > y) != (yj > y)) and (
            x < (xj - xi) * (y - yi) / ((yj - yi) or 1e-12) + xi
        ):
            inside = not inside
        j = i
    return inside


def _rect_to_quad(
    crop: tuple[float, float, float, float],
) -> tuple[tuple[float, float], tuple[float, float], tuple[float, float], tuple[float, float]]:
    left, top, right, bottom = crop
    return ((left, top), (right, top), (right, bottom), (left, bottom))


def _quad_to_fractions(
    quad: list[tuple[float, float]] | tuple[tuple[float, float], ...],
    size: tuple[int, int],
) -> tuple[tuple[float, float], tuple[float, float], tuple[float, float], tuple[float, float]]:
    w, h = size
    return tuple(
        (
            min(1.0, max(0.0, float(x) / max(w, 1))),
            min(1.0, max(0.0, float(y) / max(h, 1))),
        )
        for x, y in quad
    )  # type: ignore[return-value]


def _manual_quad_ok(pts: list[tuple[float, float]]) -> bool:
    """手工四角：允许贴满画面，但必须是还能拉正的凸四边形。"""
    if len(pts) != 4:
        return False
    for i in range(4):
        for j in range(i + 1, 4):
            if math.hypot(pts[i][0] - pts[j][0], pts[i][1] - pts[j][1]) < 0.08:
                return False
    if not _quad_is_convex(pts):
        return False
    if _quad_area(pts) < 0.08:
        return False
    for i in range(4):
        ang = _corner_angle_deg(pts[(i - 1) % 4], pts[i], pts[(i + 1) % 4])
        if ang < 20 or ang > 160:
            return False
    return True


def _normalize_quad(quad: object) -> Optional[
    tuple[tuple[float, float], tuple[float, float], tuple[float, float], tuple[float, float]]
]:
    if not isinstance(quad, (tuple, list)) or len(quad) != 4:
        return None
    pts: list[tuple[float, float]] = []
    for point in quad:
        if not isinstance(point, (tuple, list)) or len(point) != 2:
            return None
        try:
            x = float(point[0])
            y = float(point[1])
        except (TypeError, ValueError):
            return None
        pts.append((min(1.0, max(0.0, x)), min(1.0, max(0.0, y))))
    if not _manual_quad_ok(pts):
        return None
    return (pts[0], pts[1], pts[2], pts[3])


def _warp_document(
    img: Image.Image, quad: list[tuple[float, float]], *, inset: float = 0.004
) -> Image.Image:
    src = _inset_quad(quad, inset) if inset else list(quad)
    tl, tr, br, bl = src
    top = math.hypot(tr[0] - tl[0], tr[1] - tl[1])
    bottom = math.hypot(br[0] - bl[0], br[1] - bl[1])
    left = math.hypot(bl[0] - tl[0], bl[1] - tl[1])
    right = math.hypot(br[0] - tr[0], br[1] - tr[1])
    width = int(round(max(top, bottom)))
    height = int(round(max(left, right)))
    width = max(32, min(width, 8000))
    height = max(32, min(height, 8000))
    if width < 32 or height < 32 or width / height > 8 or height / width > 8:
        raise ValueError("纸张四角不可靠")
    coeffs = _perspective_coeffs([tl, tr, br, bl], width, height)
    if not coeffs or len(coeffs) != 8:
        raise ValueError("无法计算透视")
    return img.transform(
        (width, height),
        _PIL_PERSPECTIVE,
        coeffs,
        resample=_PIL_BICUBIC,
        fillcolor=(255, 255, 255),
    )


def _text_line_profile(img: Image.Image) -> tuple[float, int]:
    """返回 (行投影方差, 水平文字行峰数)。纸张外轮廓只有一两条峰，真文字行会有很多峰。"""
    gray = img.convert("L")
    w, h = gray.size
    if w < 16 or h < 16:
        return 0.0, 0
    scale = max(1, max(w, h) // 360)
    sw, sh = max(16, w // scale), max(16, h // scale)
    small = gray.resize((sw, sh), _PIL_BILINEAR)
    raw = small.tobytes()
    thr = 150
    rows: list[int] = []
    dark = 0
    total = 0
    for y in range(sh):
        base = y * sw
        count = 0
        for x in range(0, sw, 2):
            total += 1
            if raw[base + x] < thr:
                count += 1
                dark += 1
        rows.append(count)
    if total <= 0:
        return 0.0, 0
    ratio = dark / total
    if ratio < 0.02 or ratio > 0.55:
        return 0.0, 0
    mean = sum(rows) / len(rows)
    score = sum((v - mean) ** 2 for v in rows) / len(rows)
    peaks = 0
    for i in range(1, len(rows) - 1):
        if (
            rows[i] >= rows[i - 1]
            and rows[i] > rows[i + 1]
            and rows[i] > mean * 1.2
            and rows[i] >= 2
        ):
            peaks += 1
    return score, peaks


def _text_line_score(img: Image.Image) -> float:
    """文字行越水平，按行统计的暗像素方差越大。无明显文字时返回 0。"""
    return _text_line_profile(img)[0]


def _maybe_upright(img: Image.Image) -> tuple[Image.Image, int]:
    """文字明显横竖颠倒时转 90° 或 270°。180° 不猜，避免把文书倒过来。"""
    thumb = img.copy()
    thumb.thumbnail((420, 420), _PIL_BILINEAR)
    base, base_peaks = _text_line_profile(thumb)
    best_deg = 0
    best = base
    best_peaks = base_peaks
    for deg in (90, 270):
        turned = thumb.rotate(deg, expand=True, fillcolor=(255, 255, 255))
        score, peaks = _text_line_profile(turned)
        if score > best and peaks >= best_peaks:
            best = score
            best_peaks = peaks
            best_deg = deg
    # 必须真的出现多条水平文字行。只凭方差会把「竖放的纸张轮廓」误转 90°。
    if best_deg == 0 or best < 8 or best_peaks < 6:
        return img, 0
    if best_peaks < base_peaks + 2:
        return img, 0
    if base > 0 and best < base * 1.45:
        return img, 0
    # rotate(90/270) 为逆时针，与 Transpose.ROTATE_90 / ROTATE_270 一致
    transpose = _PIL_ROTATE_90 if best_deg == 90 else _PIL_ROTATE_270
    if transpose is not None:
        return img.transpose(transpose), best_deg
    return (
        img.rotate(best_deg, resample=_PIL_BICUBIC, expand=True, fillcolor=(255, 255, 255)),
        best_deg,
    )


def _trim_white_margins(img: Image.Image, *, thr: int = 248, max_frac: float = 0.08) -> Image.Image:
    """去掉旋转扩边留下的纯白边，不裁进正文。"""
    gray = img.convert("L")
    w, h = gray.size
    if w < 48 or h < 48:
        return img
    scale = max(1, max(w, h) // 480)
    sw, sh = max(16, w // scale), max(16, h // scale)
    raw = gray.resize((sw, sh), _PIL_BILINEAR).tobytes()

    def row_white(y: int) -> bool:
        base = y * sw
        white = sum(1 for x in range(sw) if raw[base + x] >= thr)
        return white >= sw * 0.985

    def col_white(x: int) -> bool:
        white = sum(1 for y in range(sh) if raw[y * sw + x] >= thr)
        return white >= sh * 0.985

    top = 0
    while top < sh * max_frac and row_white(top):
        top += 1
    bottom = sh - 1
    while bottom > sh * (1 - max_frac) and row_white(bottom):
        bottom -= 1
    left = 0
    while left < sw * max_frac and col_white(left):
        left += 1
    right = sw - 1
    while right > sw * (1 - max_frac) and col_white(right):
        right -= 1
    if bottom - top < sh * 0.6 or right - left < sw * 0.6:
        return img
    if top == 0 and left == 0 and bottom >= sh - 1 and right >= sw - 1:
        return img
    return img.crop(
        (
            max(0, left * scale),
            max(0, top * scale),
            min(w, (right + 1) * scale),
            min(h, (bottom + 1) * scale),
        )
    )


def _flatten_document_lighting(
    img: Image.Image, *, gain: float = 236.0, illum_floor: int = 40
) -> Image.Image:
    """按纸面亮度场把阴影抬平。文字是细暗线，不会被当成阴影。"""
    rgb = img.convert("RGB")
    w, h = rgb.size
    if w < 16 or h < 16:
        return rgb
    lum = rgb.convert("L")
    dw = max(8, w // 36)
    dh = max(8, h // 36)
    illum = lum.resize((dw, dh), _PIL_BILINEAR)
    try:
        illum = illum.filter(ImageFilter.MaxFilter(3))
    except Exception:
        pass
    illum = illum.resize((w, h), _PIL_BILINEAR)
    floor = max(16, min(int(illum_floor), 120))
    illum = illum.point([floor if i < floor else i for i in range(256)])
    # ImageMath 只能用整数去填图，小数增益会在创建常量图时失败
    expr = f"convert(a * {int(round(gain))} / b, 'L')"
    channels = [
        ImageMath.unsafe_eval(expr, a=ch, b=illum) for ch in rgb.split()
    ]
    return Image.merge("RGB", tuple(channels))


def _whiten_paper_keep_color(img: Image.Image) -> Image.Image:
    y, cb, cr = img.convert("YCbCr").split()
    y = y.point(_MAGIC_Y_LUT)
    return Image.merge("YCbCr", (y, cb, cr)).convert("RGB")


def _to_document_bw(img: Image.Image) -> Image.Image:
    gray = ImageOps.autocontrast(img.convert("L"), cutoff=1)
    hist = gray.histogram()
    hist = hist[:256] if len(hist) > 256 else hist + [0] * (256 - len(hist))
    thr = _otsu_threshold(hist)
    lo = max(0, thr - 16)
    hi = min(255, thr + 20)
    span = max(1, hi - lo)
    lut = []
    for i in range(256):
        if i <= lo:
            lut.append(0)
        elif i >= hi:
            lut.append(255)
        else:
            lut.append(int((i - lo) * 255 / span))
    return gray.point(lut).convert("RGB")


def _smooth_series(values: list[float], radius: int) -> list[float]:
    if radius <= 0 or len(values) < 3:
        return list(values)
    out: list[float] = []
    n = len(values)
    for i in range(n):
        a = max(0, i - radius)
        b = min(n, i + radius + 1)
        out.append(sum(values[a:b]) / (b - a))
    return out


def _longest_run(values: list[float], threshold: float, gap_frac: float = 0.05) -> Optional[tuple[int, int]]:
    n = len(values)
    if n < 8:
        return None
    max_gap = max(3, int(n * gap_frac))
    best: Optional[tuple[int, int]] = None
    i = 0
    while i < n:
        if values[i] < threshold:
            i += 1
            continue
        j = i
        gaps = 0
        last = i
        while j < n:
            if values[j] >= threshold:
                last = j
                gaps = 0
                j += 1
            else:
                gaps += 1
                if gaps > max_gap:
                    break
                j += 1
        if best is None or last - i > best[1] - best[0]:
            best = (i, last)
        i = last + 1
    return best


def _grow_run(
    values: list[float], start: int, end: int, floor: float, hole_frac: float = 0.07
) -> tuple[int, int]:
    """从高置信纸区向外扩。中间允许一小段阴影，避免把签名裁掉。"""
    n = len(values)
    max_hole = max(4, int(n * hole_frac))

    def step(i: int, delta: int) -> int:
        while 0 < i < n - 1:
            nxt = i + delta
            if values[nxt] >= floor:
                i = nxt
                continue
            j = nxt
            hole = 0
            while 0 <= j < n and values[j] < floor and hole < max_hole:
                j += delta
                hole += 1
            if 0 <= j < n and values[j] >= floor:
                i = j
                continue
            break
        return i

    return step(start, -1), step(end, 1)


def _rotate_quarters(img: Image.Image, turns: int) -> Image.Image:
    """顺时针转 90° 的倍数。"""
    turns = int(turns) % 4
    if turns == 0:
        return img
    rotate_180 = getattr(getattr(Image, "Transpose", Image), "ROTATE_180", None)
    if turns == 1 and _PIL_ROTATE_270 is not None:
        return img.transpose(_PIL_ROTATE_270)
    if turns == 3 and _PIL_ROTATE_90 is not None:
        return img.transpose(_PIL_ROTATE_90)
    if turns == 2 and rotate_180 is not None:
        return img.transpose(rotate_180)
    return img.rotate(90 * turns, expand=True, fillcolor=(255, 255, 255))


def _paper_color_bbox(img: Image.Image) -> Optional[tuple[int, int, int, int]]:
    """
    按纸色和桌面的色差找信纸。边缘若仍是桌面就往里收，
    纸下沿的阴影里如果还有字，则把签名留在框内。
    """
    rgb = img.convert("RGB")
    w, h = rgb.size
    if w < 80 or h < 80:
        return None
    scale = max(1, max(w, h) // 480)
    sw, sh = max(32, w // scale), max(32, h // scale)
    small = rgb.resize((sw, sh), _PIL_BILINEAR)
    raw = small.tobytes()
    band = max(2, int(min(sw, sh) * 0.06))
    border: list[tuple[int, int, int]] = []
    center: list[tuple[int, int, int]] = []
    for y in range(0, sh, 2):
        for x in range(0, sw, 2):
            i = (y * sw + x) * 3
            pix = (raw[i], raw[i + 1], raw[i + 2])
            if x < band or y < band or x >= sw - band or y >= sh - band:
                border.append(pix)
            elif sw // 5 <= x < sw * 4 // 5 and sh // 6 <= y < sh * 5 // 6:
                center.append(pix)
    if len(border) < 12 or len(center) < 12:
        return None

    def med(pts: list[tuple[int, int, int]]) -> tuple[int, int, int]:
        return tuple(sorted(p[k] for p in pts)[len(pts) // 2] for k in range(3))  # type: ignore[return-value]

    bg = med(border)
    paper = med(center)

    def dist(a: tuple[int, int, int], b: tuple[int, int, int]) -> int:
        return abs(a[0] - b[0]) + abs(a[1] - b[1]) + abs(a[2] - b[2])

    if dist(bg, paper) < 12:
        return None
    small_px = small.load()
    mask = bytearray(sw * sh)
    ink_rows = [0] * sh
    for y in range(sh):
        ink = 0
        for x in range(sw):
            r, g, b = small_px[x, y]
            if r + g + b < 260:
                ink += 1
            if dist((r, g, b), paper) + 6 < dist((r, g, b), bg):
                mask[y * sw + x] = 1
        ink_rows[y] = ink
    ys = [y for y in range(sh) if sum(mask[y * sw:(y + 1) * sw]) > sw * 0.18]
    xs = [
        x
        for x in range(sw)
        if sum(mask[y * sw + x] for y in range(sh)) > sh * 0.12
    ]
    if len(ys) < 8 or len(xs) < 8:
        return None
    y0, y1 = ys[0], ys[-1]
    x0, x1 = xs[0], xs[-1]
    limit = min(sh - 1, y1 + int(sh * 0.22))
    y = y1 + 1
    while y <= limit:
        paperish = sum(mask[y * sw:(y + 1) * sw]) > sw * 0.05
        has_ink = ink_rows[y] > sw * 0.01
        if paperish or has_ink:
            y1 = y
            y += 1
            continue
        if y + 4 <= limit and any(
            ink_rows[y + k] > sw * 0.01
            or sum(mask[(y + k) * sw:(y + k + 1) * sw]) > sw * 0.05
            for k in range(1, 5)
        ):
            y += 1
            continue
        break

    def rim_is_desk(horizontal: bool, pos: int) -> bool:
        bg_n = ink = n = 0
        if horizontal:
            coords = ((x, pos) for x in range(max(0, x0), min(sw, x1)))
        else:
            coords = ((pos, yy) for yy in range(max(0, y0), min(sh, y1)))
        for xx, yy in coords:
            r, g, b = small_px[xx, yy]
            n += 1
            if r + g + b < 280:
                ink += 1
            if dist((r, g, b), bg) + 4 < dist((r, g, b), paper):
                bg_n += 1
        return n > 8 and bg_n / n > 0.62 and ink / n < 0.03

    for _ in range(int(sh * 0.16)):
        if y0 < y1 - 8 and rim_is_desk(True, y0):
            y0 += 1
        else:
            break
    for _ in range(int(sh * 0.08)):
        if y1 > y0 + 8 and rim_is_desk(True, y1):
            y1 -= 1
        else:
            break
    for _ in range(int(sw * 0.16)):
        if x0 < x1 - 8 and rim_is_desk(False, x0):
            x0 += 1
        else:
            break
    for _ in range(int(sw * 0.16)):
        if x1 > x0 + 8 and rim_is_desk(False, x1):
            x1 -= 1
        else:
            break
    x0 = max(0, x0 - 2)
    y0 = max(0, y0 - 2)
    x1 = min(sw - 1, x1 + 2)
    y1 = min(sh - 1, y1 + max(2, int(sh * 0.035)))
    if x1 - x0 < sw * 0.35 or y1 - y0 < sh * 0.35:
        return None
    box = (
        int(x0 * scale),
        int(y0 * scale),
        min(w, int((x1 + 1) * scale)),
        min(h, int((y1 + 1) * scale)),
    )
    if box[2] - box[0] < 40 or box[3] - box[1] < 40:
        return None
    if (box[2] - box[0]) * (box[3] - box[1]) > w * h * 0.98:
        return None
    return box


def _fractions_to_box(
    crop: tuple[float, float, float, float], size: tuple[int, int]
) -> tuple[int, int, int, int]:
    w, h = size
    left, top, right, bottom = crop
    x0 = max(0, min(w - 2, int(round(left * w))))
    y0 = max(0, min(h - 2, int(round(top * h))))
    x1 = max(x0 + 2, min(w, int(round(right * w))))
    y1 = max(y0 + 2, min(h, int(round(bottom * h))))
    return x0, y0, x1, y1


def _box_to_fractions(
    box: tuple[int, int, int, int], size: tuple[int, int]
) -> tuple[float, float, float, float]:
    w, h = size
    x0, y0, x1, y1 = box
    return (
        max(0.0, x0 / max(w, 1)),
        max(0.0, y0 / max(h, 1)),
        min(1.0, x1 / max(w, 1)),
        min(1.0, y1 / max(h, 1)),
    )


def _ruling_line_bands(img: Image.Image, strength: int) -> list[tuple[int, int]]:
    """在页边空白处找淡红横格线，再按间距补上被字挡住的那几条。"""
    rgb = img.convert("RGB")
    w, h = rgb.size
    if w < 40 or h < 40 or strength <= 0:
        return []
    scale = max(1, max(w, h) // 900)
    sw, sh = max(40, w // scale), max(40, h // scale)
    small = rgb.resize((sw, sh), _PIL_BILINEAR)
    raw = small.tobytes()
    x_left0, x_left1 = int(sw * 0.05), int(sw * 0.22)
    x_right0, x_right1 = int(sw * 0.78), int(sw * 0.96)
    xs = list(range(x_left0, max(x_left0 + 1, x_left1))) + list(
        range(x_right0, max(x_right0 + 1, x_right1))
    )
    scores = [0.0] * sh
    for y in range(sh):
        acc = 0.0
        n = 0
        base = y * sw * 3
        for x in xs:
            i = base + x * 3
            r, g, b = raw[i], raw[i + 1], raw[i + 2]
            if r + g + b < 260:
                continue
            acc += (r - g) * 1.25 + (r - b) * 0.35
            n += 1
        if n >= max(4, len(xs) * 0.35):
            scores[y] = acc / n
    resid = [0.0] * sh
    radius = 8
    for i in range(sh):
        a = max(0, i - radius)
        b = min(sh, i + radius + 1)
        chunk = sorted(scores[j] for j in range(a, b) if scores[j] > 0)
        if not chunk:
            continue
        resid[i] = scores[i] - chunk[len(chunk) // 3]
    min_peak = max(0.35, 1.35 - strength / 90.0)
    rows: list[int] = []
    for y in range(2, sh - 2):
        if resid[y] >= min_peak and resid[y] >= resid[y - 1] and resid[y] > resid[y + 1]:
            rows.append(y)
    bands: list[list[int]] = []
    for y in rows:
        if bands and y <= bands[-1][1] + 2:
            bands[-1][1] = y
        else:
            bands.append([y, y])
    bands = [b for b in bands if b[1] - b[0] <= 4]
    centers = [(b[0] + b[1]) // 2 for b in bands]
    gaps = [
        centers[i + 1] - centers[i]
        for i in range(len(centers) - 1)
        if 8 <= centers[i + 1] - centers[i] <= 42
    ]
    if len(gaps) >= 3 and centers:
        gaps.sort()
        period = gaps[len(gaps) // 2]
        phase = centers[len(centers) // 2]
        filled: list[list[int]] = []
        y = phase
        while y > 2:
            y -= period
        y += period
        while y < sh - 2:
            if resid[y] > min_peak * 0.45 or max(resid[max(0, y - 1): y + 2]) > min_peak * 0.45:
                filled.append([max(0, y - 1), min(sh - 1, y + 1)])
            y += period
        if len(filled) > len(bands):
            bands = filled
    out: list[tuple[int, int]] = []
    for a, b in bands:
        y0 = max(0, a * scale - 1)
        y1 = min(h - 1, (b + 1) * scale + 1)
        if y1 >= y0:
            out.append((y0, y1))
    return out


def _remove_ruling_lines(img: Image.Image, strength: int) -> Image.Image:
    """只替换亮且偏红的细格线像素。暗笔画和厚红章不动。"""
    strength = max(0, min(100, int(strength)))
    if strength <= 0:
        return img
    rgb = img.convert("RGB")
    bands = _ruling_line_bands(rgb, strength)
    if not bands:
        return img
    px = rgb.load()
    w, h = rgb.size
    need = max(2, int(11 - strength * 0.08))
    blend = 0.45 + 0.5 * (strength / 100.0)
    for y0, y1 in bands:
        for y in range(y0, y1 + 1):
            for x in range(w):
                r, g, b = px[x, y]
                lum = r + g + b
                if lum < 360:
                    continue
                if r > g + 36 and lum < 520:
                    continue
                if (r - g) < need and (r - b) < need:
                    continue
                donors: list[tuple[int, int, int]] = []
                for dy in (-8, -7, 7, 8):
                    yy = y + dy
                    if yy < 0 or yy >= h:
                        continue
                    sample = px[x, yy]
                    if sample[0] + sample[1] + sample[2] > 340 and sample[0] - sample[1] < need + 2:
                        donors.append(sample)
                    if len(donors) >= 2:
                        break
                if not donors:
                    continue
                nr = sum(p[0] for p in donors) // len(donors)
                ng = sum(p[1] for p in donors) // len(donors)
                nb = sum(p[2] for p in donors) // len(donors)
                px[x, y] = (
                    int(r * (1 - blend) + nr * blend),
                    int(g * (1 - blend) + ng * blend),
                    int(b * (1 - blend) + nb * blend),
                )
    return rgb


def _lift_creases(img: Image.Image, strength: int) -> Image.Image:
    """把窄折痕抬向旁边纸色。细笔画窄于取样块，不会被当成折痕。"""
    strength = max(0, min(100, int(strength)))
    if strength <= 0:
        return img.convert("RGB")
    rgb = img.convert("RGB")
    lum = rgb.convert("L")
    w, h = lum.size
    if w < 24 or h < 24:
        return rgb
    dw, dh = max(16, w // 36), max(16, h // 36)
    illum = lum.resize((dw, dh), _PIL_BILINEAR)
    try:
        illum = illum.filter(ImageFilter.MaxFilter(3))
        wide = illum.filter(ImageFilter.MaxFilter(5))
    except Exception:
        wide = illum
    illum = Image.blend(illum, wide, strength / 100.0)
    illum = illum.resize((w, h), _PIL_BILINEAR)
    illum = illum.point(lambda i: 46 if i < 46 else i)
    channels = [
        ImageMath.unsafe_eval("convert(a * 226 / b, 'L')", a=ch, b=illum)
        for ch in rgb.split()
    ]
    lifted = Image.merge("RGB", tuple(channels))
    return Image.blend(rgb, lifted, 0.35 + 0.55 * (strength / 100.0))


def _whiten_document(img: Image.Image, strength: int) -> Image.Image:
    """把接近纸色的亮像素推白，暗字留住。红章亮度多在纸色以下，颜色留在色度里。"""
    strength = max(0, min(100, int(strength)))
    if strength <= 0:
        return img.convert("RGB")
    y, cb, cr = img.convert("YCbCr").split()
    hist = y.histogram()
    hist = hist[:256] if len(hist) > 256 else hist + [0] * (256 - len(hist))
    total = sum(hist)
    acc = 0
    paper = 200
    if total > 0:
        for i, count in enumerate(hist):
            acc += count
            if acc >= total * 0.56:
                paper = i
                break
    push = 0.42 + 0.5 * (strength / 100.0)
    lut: list[int] = []
    for i in range(256):
        if i >= paper - 5:
            lut.append(min(255, int(i + (255 - i) * push)))
        elif i < 90:
            lut.append(max(0, int(i * (1 - 0.06 * strength / 100.0))))
        else:
            lut.append(i)
    return Image.merge("YCbCr", (y.point(lut), cb, cr)).convert("RGB")


def _flatten_scan_lighting(img: Image.Image, crease: int) -> Image.Image:
    """用比笔画宽的亮度块把阴影和折痕抬平。"""
    rgb = img.convert("RGB")
    crease = max(0, min(100, int(crease)))
    lum = rgb.convert("L")
    w, h = lum.size
    if w < 24 or h < 24 or crease <= 0:
        return rgb
    divisor = 32 - int(crease * 0.16)
    divisor = max(12, divisor)
    dw, dh = max(10, w // divisor), max(10, h // divisor)
    illum = lum.resize((dw, dh), _PIL_BILINEAR)
    radius = 3 if crease < 55 else 7
    try:
        illum = illum.filter(ImageFilter.MaxFilter(radius))
    except Exception:
        pass
    illum = illum.resize((w, h), _PIL_BILINEAR)
    illum = illum.point(lambda i: 48 if i < 48 else i)
    gain = 236 + int(crease * 0.14)
    channels = [
        ImageMath.unsafe_eval(f"convert(a * {gain} / b, 'L')", a=ch, b=illum)
        for ch in rgb.split()
    ]
    return Image.merge("RGB", tuple(channels))


def _wipe_light_rules(img: Image.Image, strength: int) -> Image.Image:
    """亮且比上下更红的像素换成旁边纸色。暗字和深色红章留着。"""
    strength = max(0, min(100, int(strength)))
    if strength <= 0:
        return img
    rgb = img.convert("RGB")
    w, h = rgb.size
    if w < 20 or h < 24:
        return rgb
    try:
        import numpy as np
    except ImportError:
        return _wipe_light_rules_slow(rgb, strength, w, h)
    src = np.asarray(rgb, dtype=np.int16)
    gap = 8 if h > 400 else 5
    red_need = max(2, int(8 - strength * 0.06))
    out = src.copy()
    for y in range(gap, h - gap):
        row = out[y]
        up = out[y - gap]
        down = out[y + gap]
        r = row[:, 0]
        g = row[:, 1]
        b = row[:, 2]
        total = r + g + b
        rg = r - g
        up_sum = up[:, 0] + up[:, 1] + up[:, 2]
        down_sum = down[:, 0] + down[:, 1] + down[:, 2]
        mask = total >= 470
        mask &= (rg >= red_need) | ((r - b) >= red_need)
        mask &= ~((r > g + 42) & (total < 560))
        mask &= (up_sum >= 450) & (down_sum >= 450)
        mask &= (rg > (up[:, 0] - up[:, 1] + 2)) | (rg > (down[:, 0] - down[:, 1] + 2))
        if not mask.any():
            continue
        out[y, mask] = (up[mask].astype(np.int16) + down[mask]) // 2
    return Image.fromarray(out.astype(np.uint8), "RGB")


def _wipe_light_rules_slow(
    rgb: Image.Image, strength: int, w: int, h: int
) -> Image.Image:
    px = rgb.load()
    gap = 8 if h > 400 else 5
    red_need = max(2, int(8 - strength * 0.06))
    for y in range(gap, h - gap):
        for x in range(w):
            r, g, b = px[x, y]
            if r + g + b < 470:
                continue
            if (r - g) < red_need and (r - b) < red_need:
                continue
            if r > g + 42 and r + g + b < 560:
                continue
            up = px[x, y - gap]
            down = px[x, y + gap]
            if up[0] + up[1] + up[2] < 450 or down[0] + down[1] + down[2] < 450:
                continue
            if (r - g) <= (up[0] - up[1]) + 2 and (r - g) <= (down[0] - down[1]) + 2:
                continue
            px[x, y] = (
                (up[0] + down[0]) // 2,
                (up[1] + down[1]) // 2,
                (up[2] + down[2]) // 2,
            )
    return rgb


def _levels_whiten(img: Image.Image, strength: int) -> Image.Image:
    """把纸面色阶拉到白，字压暗，亮处的偏色收成中性。"""
    strength = max(0, min(100, int(strength)))
    if strength <= 0:
        return img.convert("RGB")
    y, cb, cr = img.convert("YCbCr").split()
    hist = y.histogram()
    hist = hist[:256] if len(hist) > 256 else hist + [0] * (256 - len(hist))
    total = sum(hist)
    if total <= 0:
        return img.convert("RGB")
    acc = 0
    black = 40
    for i, count in enumerate(hist):
        acc += count
        if acc >= total * 0.04:
            black = min(i, 96)
            break
    below = sum(hist[:248]) or 1
    acc = 0
    white = 210
    for i, count in enumerate(hist[:248]):
        acc += count
        if acc >= below * 0.62:
            white = max(i, black + 24)
            break
    # 强度低时白点往上收，避免整页一下变成纯白
    white = int(white + (255 - white) * (1 - strength / 100.0) * 0.45)
    scale = 255.0 / max(1, white - black)
    lut = [max(0, min(255, int((i - black) * scale))) for i in range(256)]
    y2 = y.point(lut)
    factor = y2.point([255 if i < 145 else 14 for i in range(256)])
    cb2 = ImageMath.unsafe_eval("convert(128 + (a - 128) * b / 255, 'L')", a=cb, b=factor)
    cr2 = ImageMath.unsafe_eval("convert(128 + (a - 128) * b / 255, 'L')", a=cr, b=factor)
    out = Image.merge("YCbCr", (y2, cb2, cr2)).convert("RGB")
    if strength >= 100:
        return out
    return Image.blend(img.convert("RGB"), out, 0.55 + 0.45 * strength / 100.0)


def _sharpen_scan(img: Image.Image, sharp: int) -> Image.Image:
    sharp = max(0, min(100, int(sharp)))
    if sharp <= 0:
        return img
    return ImageEnhance.Sharpness(img).enhance(1.0 + sharp / 100.0 * 1.25)


def _apply_scan_look(
    img: Image.Image, mode: str, tune: Optional[ScanTune] = None
) -> tuple[Image.Image, str]:
    tune = (tune or ScanTune()).clamped()
    if mode == "geom":
        return img, "已只做拉正纠偏"
    work = img.convert("RGB")
    notes: list[str] = []
    if tune.crease > 0:
        work = _flatten_scan_lighting(work, tune.crease)
        notes.append("已去折痕")
    if tune.lines > 0:
        work = _wipe_light_rules(work, tune.lines)
        notes.append("已去格线")
    if mode == "gray":
        gray = ImageOps.grayscale(work)
        gray = ImageOps.autocontrast(gray, cutoff=1)
        gray = _sharpen_scan(gray, tune.sharp)
        return gray.convert("RGB"), "已转为省墨灰度"
    if mode == "bw":
        bw = _to_document_bw(work)
        bw = _sharpen_scan(bw, tune.sharp)
        return bw, "已转为黑白"
    if mode == "bright":
        work = ImageEnhance.Brightness(work).enhance(1.06)
        work = ImageEnhance.Contrast(work).enhance(1.06)
        if tune.whiten > 0:
            work = _levels_whiten(work, max(30, tune.whiten - 20))
            notes.append("已增亮")
        if tune.lines > 0:
            work = _wipe_light_rules(work, tune.lines)
        work = _sharpen_scan(work, tune.sharp)
        if tune.sharp > 0:
            notes.append("已锐化")
        return work, "、".join(notes) if notes else "已增亮"
    if tune.whiten > 0:
        work = _levels_whiten(work, tune.whiten)
        notes.append("已将纸面推白")
    if tune.lines > 0:
        work = _wipe_light_rules(work, tune.lines)
    work = _sharpen_scan(work, tune.sharp)
    if tune.sharp > 0:
        notes.append("已锐化")
    return work, "、".join(notes) if notes else "已增强"


def _normalize_scan_mode(mode: str) -> str:
    allowed = {key for key, _label in SCAN_LOOK_CHOICES}
    return mode if mode in allowed else "magic"


def _geometry_scan_image(
    img: Image.Image, tune: Optional[ScanTune] = None
) -> tuple[Image.Image, list[str]]:
    """按手工裁边或纸色裁边，深色背景上再尝试四角拉正，最后小幅纠偏。"""
    notes: list[str] = []
    tune = (tune or ScanTune()).clamped()
    try:
        src = ImageOps.exif_transpose(img)
    except Exception:
        src = img
    work = src.convert("RGB")
    if tune.turns:
        work = _rotate_quarters(work, tune.turns)
        notes.append(f"已旋转 {90 * tune.turns}°")
    manual_quad = tune.quad
    manual = tune.crop
    if manual_quad is not None:
        w, h = work.size
        pts = [(x * w, y * h) for x, y in manual_quad]
        try:
            if _quad_nearly_axis_aligned(pts, work.size):
                box = _quad_crop_box(pts, work.size, pad_ratio=0.0)
                if box is None:
                    raise ValueError("四角太靠近")
                work = work.crop(box)
                notes.append("已按手工裁边")
            else:
                work = _warp_document(work, pts, inset=0.0)
                notes.append("已按四角拉正")
        except Exception:
            box = _quad_crop_box(pts, work.size, pad_ratio=0.0)
            if box is None:
                raise
            work = work.crop(box)
            notes.append("已按外接矩形裁边")
    elif manual is not None:
        box = _fractions_to_box(manual, work.size)
        work = work.crop(box)
        notes.append("已按手工裁边")
    else:
        color_box = None
        try:
            color_box = _paper_color_bbox(work)
        except Exception:
            color_box = None
        if color_box is not None:
            work = work.crop(color_box)
            notes.append("已按纸色裁边")
        else:
            quad: Optional[list[tuple[float, float]]] = None
            try:
                quad = _detect_document_quad(work)
            except Exception:
                quad = None
            warped = False
            if quad is not None and _quad_nearly_axis_aligned(quad, work.size):
                box = _quad_crop_box(quad, work.size)
                if box is not None:
                    work = work.crop(box)
                    notes.append("已裁纸边")
                    warped = True
            elif quad is not None:
                try:
                    work = _warp_document(work, quad)
                    notes.append("已透视拉正")
                    warped = True
                except Exception:
                    quad = None
            if not warped and quad is None:
                box = _detect_paper_bbox_px(work)
                if box is not None:
                    work = work.crop(box)
                    notes.append("已裁纸边")
    return work, notes


def prepare_phone_scan_image(
    img: Image.Image,
    mode: str = "magic",
    tune: Optional[ScanTune] = None,
) -> tuple[Image.Image, list[str]]:
    """
    单张翻拍图：裁边 → 纠偏 → 去折痕、去格线、纸面推白。
    mode：magic 智能增强 / bright 增亮 / bw 黑白 / gray 省墨 / geom 只校正。
    tune.crop 为手工裁边比例；为 None 时按纸色自动裁。
    返回 (结果图, 步骤说明)。
    """
    mode = _normalize_scan_mode(mode)
    tune = (tune or ScanTune()).clamped()
    work, notes = _geometry_scan_image(img, tune)
    try:
        work, look_note = _apply_scan_look(work, mode, tune)
    except Exception:
        work = _enhance_scan_image(work)
        look_note = "已增强对比度"
    notes.append(look_note)
    return work, notes


def _replace_page_with_image(
    doc: pymupdf.Document, page_index: int, img: Image.Image, *, dpi: int = 150
) -> None:
    """用图像替换指定页（清除旋转，按可见尺寸重建）。"""
    dpi = max(100, min(int(dpi or 150), 220))
    page = doc[page_index]
    vis_w, vis_h = page.rect.width, page.rect.height
    # 按图像纵横比适配页面，避免强行拉伸
    img_rgb = img.convert("RGB")
    iw, ih = img_rgb.size
    if iw < 1 or ih < 1:
        return
    page_ratio = vis_w / max(vis_h, 1)
    img_ratio = iw / max(ih, 1)
    if img_ratio >= page_ratio:
        width_pt = vis_w
        height_pt = vis_w / img_ratio
    else:
        height_pt = vis_h
        width_pt = vis_h * img_ratio
    buf = io.BytesIO()
    img_rgb.save(buf, format="JPEG", quality=90, optimize=True)
    jpeg = buf.getvalue()
    new_page = doc.new_page(pno=page_index + 1, width=width_pt, height=height_pt)
    new_page.insert_image(new_page.rect, stream=jpeg)
    doc.delete_page(page_index)


def enhance_phone_scan_pdf(
    path: str | Path,
    output_path: Optional[str | Path] = None,
    password: str = "",
    *,
    dpi: int = 160,
    mode: str = "magic",
    tune: Optional[ScanTune] = None,
    progress: Optional[Callable[[float, str], None]] = None,
) -> tuple[Path, list[str]]:
    """
    整理翻拍 PDF：逐页拉正/纠偏/增强，输出 *_整理.pdf。
    返回 (输出路径, 说明)。
    """
    path = Path(path).expanduser().resolve()
    if path.suffix.lower() != ".pdf":
        raise ValueError("enhance_phone_scan_pdf 仅接受 PDF")
    out = (
        Path(output_path).expanduser().resolve()
        if output_path
        else path.with_name(f"{path.stem}_整理.pdf")
    )
    if out.exists() and out.resolve() != path.resolve():
        out = _unique_output_path(out, also_avoid_existing=True)
    notes: list[str] = []
    doc = _open_doc(path, password)
    try:
        total = doc.page_count
        changed = 0
        for i in range(total):
            if progress:
                progress((i + 0.2) / max(total, 1), f"整理翻拍件 {i + 1}/{total}")
            page = doc[i]
            _normalize_page_boxes(page)
            # 文字版跳过，避免误伤
            if not _page_looks_scanned(page) and len(
                re.sub(r"\s+", "", page.get_text("text") or "")
            ) >= 80:
                continue
            zoom = max(dpi, 120) / 72.0
            try:
                pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
            except Exception as exc:
                if _is_cropbox_error(exc):
                    _normalize_page_boxes(page)
                    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
                else:
                    notes.append(f"第 {i + 1} 页跳过：{exc}")
                    continue
            img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            prepared, step_notes = prepare_phone_scan_image(img, mode=mode, tune=tune)
            _replace_page_with_image(doc, i, prepared, dpi=dpi)
            changed += 1
            for s in step_notes:
                tag = f"第{i + 1}页{s}"
                if tag not in notes:
                    notes.append(tag)
        if changed <= 0:
            raise ValueError("未找到可整理的扫描/翻拍页（或已是清晰文字版）")
        tmp = out.with_suffix(out.suffix + ".tmp")
        doc.save(tmp.as_posix(), garbage=4, deflate=True)
        os.replace(str(tmp), str(out))
        if progress:
            progress(1.0, "翻拍整理完成")
        notes.insert(0, f"已整理 {changed}/{total} 页")
        return out, notes
    finally:
        doc.close()


def enhance_phone_scan_file(
    path: str | Path,
    output_path: Optional[str | Path] = None,
    password: str = "",
    *,
    dpi: int = 160,
    mode: str = "magic",
    tune: Optional[ScanTune] = None,
    progress: Optional[Callable[[float, str], None]] = None,
) -> tuple[Path, list[str]]:
    """整理翻拍图片或 PDF，统一输出 PDF。"""
    path = Path(path).expanduser().resolve()
    suf = path.suffix.lower()
    if suf in IMAGE_EXTENSIONS:
        if progress:
            progress(0.2, f"处理图片 {path.name}")
        prepared, step_notes = prepare_phone_scan_image(
            open_user_image(path), mode=mode, tune=tune
        )
        out = (
            Path(output_path).expanduser().resolve()
            if output_path
            else path.with_name(f"{path.stem}_整理.pdf")
        )
        if out.suffix.lower() != ".pdf":
            out = out.with_suffix(".pdf")
        if out.exists():
            out = _unique_output_path(out, also_avoid_existing=True)
        # 单图直接成页
        doc = pymupdf.open()
        try:
            w_pt = prepared.width * 72.0 / max(dpi, 120)
            h_pt = prepared.height * 72.0 / max(dpi, 120)
            # 限制过大页面
            max_side = 900
            scale = min(1.0, max_side / max(w_pt, h_pt))
            page = doc.new_page(width=w_pt * scale, height=h_pt * scale)
            buf = io.BytesIO()
            prepared.convert("RGB").save(buf, format="JPEG", quality=90, optimize=True)
            page.insert_image(page.rect, stream=buf.getvalue())
            tmp = out.with_suffix(out.suffix + ".tmp")
            doc.save(tmp.as_posix(), garbage=4, deflate=True)
            os.replace(str(tmp), str(out))
        finally:
            doc.close()
        if progress:
            progress(1.0, "图片整理完成")
        return out, ["图片已整理成 PDF"] + step_notes
    if suf == ".pdf":
        return enhance_phone_scan_pdf(
            path,
            output_path=output_path,
            password=password,
            dpi=dpi,
            mode=mode,
            tune=tune,
            progress=progress,
        )
    raise ValueError(f"不支持的文件类型：{path.name}")


def normalize_size_targets(raw: object) -> dict[str, tuple[float, str]]:
    """合并内置体积档与用户自定义；key -> (mb, label)。"""
    merged: dict[str, tuple[float, str]] = dict(SIZE_TARGETS)

    def put(key: str, mb: float, label: str) -> None:
        k = (key or "").strip()
        if not k or mb <= 0:
            return
        merged[k] = (mb, (label or f"{k} ≤{mb:g}MB").strip())

    if isinstance(raw, dict):
        for key, value in raw.items():
            if isinstance(value, dict):
                try:
                    put(
                        str(key),
                        float(value.get("mb")),
                        str(value.get("label") or ""),
                    )
                except Exception:
                    continue
            elif isinstance(value, (list, tuple)) and len(value) >= 2:
                try:
                    put(str(key), float(value[0]), str(value[1]))
                except Exception:
                    continue
    elif isinstance(raw, list):
        for item in raw:
            if not isinstance(item, dict):
                continue
            try:
                put(
                    str(item.get("key") or item.get("label") or ""),
                    float(item.get("mb")),
                    str(item.get("label") or ""),
                )
            except Exception:
                continue
    return merged


def is_custom_size_target(
    key: str, targets: dict[str, tuple[float, str]]
) -> bool:
    """内置档不可删；自定义或被改写过的档视为可删。"""
    if key not in SIZE_TARGETS:
        return True
    return targets.get(key) != SIZE_TARGETS[key]


def size_targets_for_prefs(targets: dict[str, tuple[float, str]]) -> dict[str, dict]:
    custom: dict[str, dict] = {}
    for key, (mb, label) in targets.items():
        if not is_custom_size_target(key, targets):
            continue
        custom[key] = {"mb": mb, "label": label}
    return custom


def remove_size_target(
    targets: dict[str, tuple[float, str]], key: str
) -> bool:
    """删除自定义体积档。若删的是被改写的内置档，则恢复默认。返回是否有变化。"""
    if key not in targets:
        return False
    if not is_custom_size_target(key, targets):
        return False
    if key in SIZE_TARGETS:
        targets[key] = SIZE_TARGETS[key]
    else:
        targets.pop(key, None)
    return True


def case_output_folder(
    base: Optional[Path],
    case_no: str = "",
    party: str = "",
    fallback_parent: Optional[Path] = None,
) -> Path:
    """生成本案输出目录：优先案号_当事人，否则「本案输出」。"""
    root = base or fallback_parent or Path.cwd()
    label = "_".join(x for x in (case_no.strip(), party.strip()) if x) or "本案输出"
    folder = root / _safe_filename_part(label, 60)
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def _page_looks_scanned(page: pymupdf.Page) -> bool:
    text_len = len(re.sub(r"\s+", "", page.get_text("text") or ""))
    if text_len >= 40:
        return False
    try:
        imgs = len(page.get_images(full=True))
    except Exception:
        imgs = 0
    return text_len < 40 and (imgs >= 1 or text_len < 8)


def find_redact_hits_on_page(
    page: pymupdf.Page, options: CompressOptions
) -> list[tuple[str, pymupdf.Rect]]:
    """查找脱敏命中，不涂黑。返回 [(snippet, rect), ...]。"""
    _normalize_page_boxes(page)
    patterns: list[tuple[str, re.Pattern[str]]] = []
    if options.redact_id:
        patterns.append(("身份证", _RE_ID_CARD))
    if options.redact_phone:
        patterns.append(("手机", _RE_MOBILE))
    if options.redact_bank:
        patterns.append(("银行卡", _RE_BANK))
    hits: list[tuple[str, pymupdf.Rect]] = []
    seen: set[tuple[float, float, float, float]] = set()

    def add_hit(label: str, rect: pymupdf.Rect) -> None:
        key = (round(rect.x0, 1), round(rect.y0, 1), round(rect.x1, 1), round(rect.y1, 1))
        if key in seen:
            return
        seen.add(key)
        hits.append((label, rect))

    for word in _redact_keywords(options.redact_keywords):
        try:
            # search_for 给的是关键词本身的框，不会把「高级人民法院」整段涂掉
            for rect in page.search_for(word):
                add_hit(word, rect)
        except Exception:
            continue
        # 文本字典仅补 search_for 漏掉的「整段≈关键词」OCR 碎片；
        # 禁止用单字/短碎片命中，也禁止用整行长 span 代替精框
        try:
            data = page.get_text("dict") or {}
            for block in data.get("blocks", []):
                for line in block.get("lines", []):
                    spans = line.get("spans") or []
                    for span in spans:
                        st = re.sub(r"\s+", "", str(span.get("text") or ""))
                        bbox = span.get("bbox")
                        if not st or not bbox:
                            continue
                        # 长 span 里包含关键词：交给 search_for，这里不再整框涂黑
                        if word in st and len(st) > len(word) + 1:
                            continue
                        if st == word or _keyword_matches_ocr_text(word, st):
                            # 再次拒绝明显短于关键词的碎片（双保险）
                            if len(st) < max(2, len(word) - 1):
                                continue
                            add_hit(word, pymupdf.Rect(bbox))
        except Exception:
            pass
    text = page.get_text("text") or ""
    for kind, pattern in patterns:
        for match in pattern.finditer(text):
            snippet = match.group()
            try:
                for rect in page.search_for(snippet):
                    add_hit(f"{kind}:{snippet}", rect)
            except Exception:
                continue
    return hits


def preview_redact_hits(
    path: str | Path,
    options: CompressOptions,
    password: str = "",
    *,
    max_hits: int = 80,
    sample_pages: int = 0,
) -> tuple[list[str], int, bool]:
    """
    预览脱敏命中（与正式涂黑同一套规则，扫描件会临时 OCR，不写回文件）。
    返回 (描述行, 命中数, 是否像扫描件且几乎无文字命中)。
    """
    path = Path(path)
    doc = _open_doc(path, password or options.password or "")
    try:
        lines: list[str] = []
        total_hits = 0
        scan_votes = 0
        ocr_used = False
        ocr_failed = False
        pages = list(range(doc.page_count))
        if sample_pages and sample_pages > 0:
            pages = pages[:sample_pages]

        # 与正式脱敏一致：勾了 OCR，或扫描件自动补识别
        want_ocr = bool(options.ocr)
        if not want_ocr:
            probe = pages[: min(5, len(pages))]
            scan_like = sum(1 for i in probe if _page_looks_scanned(doc[i]))
            if scan_like >= max(1, (len(probe) + 1) // 2):
                want_ocr = True
        ocr_ok = False
        if want_ocr:
            ocr_ok, _tip = check_ocr_dependency()
            if not ocr_ok:
                ocr_failed = True

        for i in pages:
            page = doc[i]
            scanned = _page_looks_scanned(page)
            if scanned:
                scan_votes += 1
            page_hits = find_redact_hits_on_page(page, options)
            # 扫描件 / 文字层命中空：光栅 OCR 词框预览（与 _redact_page 同源）
            if ocr_ok and (scanned or not page_hits):
                try:
                    dpi = max(200, min(int(options.dpi or 220), 300))
                    words = _raster_ocr_words(page, lang="chi_sim+eng", dpi=dpi)
                    ocr_used = True
                    if words:
                        page_hits = page_hits + find_redact_hits_from_ocr_words(
                            words, options, page_rect=page.rect
                        )
                except Exception:
                    ocr_failed = True
            # 同页同标签去重
            dedup: list[tuple[str, pymupdf.Rect]] = []
            seen_keys: set[tuple[str, float, float, float, float]] = set()
            for label, rect in page_hits:
                key = (
                    label,
                    round(rect.x0, 1),
                    round(rect.y0, 1),
                    round(rect.x1, 1),
                    round(rect.y1, 1),
                )
                if key in seen_keys:
                    continue
                seen_keys.add(key)
                dedup.append((label, rect))
            total_hits += len(dedup)
            for label, _rect in dedup:
                if len(lines) < max_hits:
                    shown = label if len(label) <= 36 else label[:33] + "…"
                    lines.append(f"第 {i + 1} 页　{shown}")
        maybe_scan = (
            doc.page_count > 0
            and total_hits == 0
            and scan_votes >= max(1, (min(len(pages), 3) + 1) // 2)
            and not ocr_used
        )
        if total_hits == 0 and ocr_used and not lines:
            tip = "已 OCR，仍未命中；请确认「额外词」或换更清晰原件"
            if ocr_failed:
                tip = "OCR 未完整完成，请检查 Tesseract / chi_sim"
            lines.append(tip)
        elif total_hits == 0 and ocr_failed and not lines:
            lines.append("无法 OCR（请安装 Tesseract 及 chi_sim）")
        return lines, total_hits, maybe_scan
    finally:
        doc.close()


@dataclass
class OcrWord:
    text: str
    rect: pymupdf.Rect
    conf: float
    block_num: int = 0
    line_num: int = 0


def _tesseract_executable() -> Optional[str]:
    ok, tip = check_ocr_dependency()
    if not ok:
        return None
    # tip 形如「OCR 可用：/path（含 chi_sim）」
    exe = shutil.which("tesseract")
    if exe:
        return exe
    for cand in (
        "/usr/local/bin/tesseract",
        "/opt/homebrew/bin/tesseract",
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
    ):
        if Path(cand).exists():
            return cand
    return None


def _enhance_ocr_image(img: "Image.Image") -> "Image.Image":
    """提升手机翻拍/扫描件对比度，便于 Tesseract 认中文。"""
    gray = img.convert("L")
    gray = ImageOps.autocontrast(gray)
    gray = ImageEnhance.Contrast(gray).enhance(1.55)
    gray = ImageEnhance.Sharpness(gray).enhance(1.8)
    return gray


def _raster_ocr_region(
    page: pymupdf.Page,
    clip: pymupdf.Rect,
    *,
    exe: str,
    lang: str,
    dpi: int,
    conf_min: float = 30.0,
    block_offset: int = 0,
) -> list[OcrWord]:
    """对页面某一可见区域做 Tesseract TSV 识别，坐标映射回 page.rect。"""
    clip = pymupdf.Rect(clip) & page.rect
    if clip.is_empty or clip.width < 8 or clip.height < 8:
        return []
    dpi = max(180, min(int(dpi or 240), 360))
    zoom = dpi / 72.0
    try:
        pix = page.get_pixmap(
            matrix=pymupdf.Matrix(zoom, zoom), clip=clip, alpha=False
        )
    except Exception as exc:
        if _is_cropbox_error(exc):
            _normalize_page_boxes(page)
            pix = page.get_pixmap(
                matrix=pymupdf.Matrix(zoom, zoom), clip=clip, alpha=False
            )
        else:
            return []
    words: list[OcrWord] = []
    with tempfile.TemporaryDirectory(prefix="pdf_shrink_ocr_") as td:
        raw_path = Path(td) / "region.png"
        enh_path = Path(td) / "region_enh.png"
        pix.save(raw_path.as_posix())
        try:
            pix = None
        except Exception:
            pass
        try:
            with Image.open(raw_path) as im:
                _enhance_ocr_image(im).save(enh_path)
        except Exception:
            enh_path = raw_path
        tsv = ""
        for psm in ("6", "4"):
            try:
                proc = subprocess.run(
                    [
                        exe,
                        str(enh_path),
                        "stdout",
                        "-l",
                        lang,
                        "--psm",
                        psm,
                        "tsv",
                    ],
                    capture_output=True,
                    text=True,
                    timeout=180,
                )
            except Exception:
                continue
            if proc.returncode == 0 and (proc.stdout or "").strip():
                tsv = proc.stdout or ""
                break
        if not tsv:
            return []
        for row in tsv.splitlines()[1:]:
            parts = row.split("\t")
            if len(parts) < 12:
                continue
            try:
                if int(parts[0]) != 5:
                    continue
            except Exception:
                continue
            text = (parts[11] or "").strip()
            if not text:
                continue
            try:
                conf = float(parts[10])
            except Exception:
                conf = -1.0
            if conf < conf_min:
                continue
            try:
                left, top, width, height = map(int, parts[6:10])
                block_num, line_num = int(parts[2]), int(parts[4])
            except Exception:
                continue
            if width < 1 or height < 1:
                continue
            rect = pymupdf.Rect(
                clip.x0 + left / zoom,
                clip.y0 + top / zoom,
                clip.x0 + (left + width) / zoom,
                clip.y0 + (top + height) / zoom,
            )
            clipped = rect & page.rect
            if clipped.is_empty or clipped.width < 0.5 or clipped.height < 0.5:
                continue
            words.append(
                OcrWord(
                    text=text,
                    rect=clipped,
                    conf=conf,
                    block_num=block_num + block_offset,
                    line_num=line_num,
                )
            )
    return words


def _merge_ocr_words(parts: list[list[OcrWord]]) -> list[OcrWord]:
    """合并多轮 OCR 词框，按位置去重（保留置信度更高者）。"""
    merged: list[OcrWord] = []
    for group in parts:
        for word in group:
            replaced = False
            for i, old in enumerate(merged):
                inter = word.rect & old.rect
                if inter.is_empty:
                    continue
                # 显著重叠则视为同一处
                if inter.get_area() >= 0.45 * min(word.rect.get_area(), old.rect.get_area()):
                    if word.conf >= old.conf:
                        merged[i] = word
                    replaced = True
                    break
            if not replaced:
                merged.append(word)
    return merged


def _raster_ocr_words(
    page: pymupdf.Page,
    *,
    lang: str = "chi_sim+eng",
    dpi: int = 240,
) -> list[OcrWord]:
    """
    按页面可见方向渲染后交给 Tesseract（TSV 词框）。
    全页 + 页眉区二次识别：检验单/表单上的姓名常在顶部，全页识别容易被表格噪声淹没。
    """
    _normalize_page_boxes(page)
    exe = _tesseract_executable()
    if not exe:
        raise RuntimeError("未找到可用的 Tesseract")
    page_rect = page.rect
    full = _raster_ocr_region(
        page, page_rect, exe=exe, lang=lang, dpi=dpi, conf_min=35, block_offset=0
    )
    # 页眉带（含姓名/病历号）用更高 DPI、更低置信度门槛
    header = pymupdf.Rect(
        page_rect.x0,
        page_rect.y0,
        page_rect.x1,
        page_rect.y0 + page_rect.height * 0.34,
    )
    header_words = _raster_ocr_region(
        page,
        header,
        exe=exe,
        lang=lang,
        dpi=min(340, max(dpi, 280)),
        conf_min=25,
        block_offset=1000,
    )
    # 左上角再加一轮，专攻「姓名：xxx」
    corner = pymupdf.Rect(
        page_rect.x0,
        page_rect.y0,
        page_rect.x0 + page_rect.width * 0.58,
        page_rect.y0 + page_rect.height * 0.28,
    )
    corner_words = _raster_ocr_region(
        page,
        corner,
        exe=exe,
        lang="chi_sim+eng",
        dpi=min(360, max(dpi, 300)),
        conf_min=20,
        block_offset=2000,
    )
    words = _merge_ocr_words([full, header_words, corner_words])
    if not words and not full and not header_words and not corner_words:
        raise RuntimeError("OCR 识别失败：无输出")
    return words


def _ocr_page(page: pymupdf.Page, lang: str, dpi: int) -> tuple[int, list[OcrWord]]:
    """识别并写入不可见文字层。返回 (写入次数, OCR 词框)。"""
    _normalize_page_boxes(page)
    plain = re.sub(r"\s+", "", page.get_text("text") or "")
    # 已有较完整可选文字时仍做光栅 OCR，便于脱敏命中扫描图上的姓名等
    force = len(plain) < 40
    if not force and not _page_looks_scanned(page):
        return 0, []
    try:
        words = _raster_ocr_words(page, lang=lang, dpi=dpi)
    except Exception as exc:
        message = str(exc).lower()
        if any(key in message for key in ("tesseract", "tessdata", "language")):
            raise RuntimeError(
                "OCR 需要本机安装 Tesseract，并包含中文语言包 chi_sim。"
            ) from exc
        raise RuntimeError(f"OCR 失败：{exc}") from exc
    if not words:
        return 0, []

    fontfile = _find_cjk_fontfile()
    wrote = 0
    for word in words:
        text = word.text
        box = word.rect
        fontsize = max(6.0, min(box.height * 0.9, 22.0))
        # 略放大涂黑/检索框，避免贴边漏字
        insert_pt = pymupdf.Point(box.x0, min(box.y1 - 1, page.rect.y1 - 1))
        kwargs = {
            "fontsize": fontsize,
            "render_mode": 3,
            "overlay": True,
        }
        ok = False
        if fontfile:
            try:
                page.insert_text(
                    insert_pt,
                    text,
                    fontfile=fontfile,
                    fontname="pdfshrink-ocr",
                    **kwargs,
                )
                ok = True
            except Exception:
                ok = False
        if not ok:
            try:
                page.insert_text(
                    insert_pt,
                    text,
                    fontname="china-ss",
                    **kwargs,
                )
                ok = True
            except Exception:
                ok = False
        if ok:
            wrote += 1
    return wrote, words


def _redact_keywords(raw: str) -> list[str]:
    words: list[str] = []
    for part in re.split(r"[,，、;；\n]+", raw or ""):
        word = part.strip()
        if len(word) >= 2:
            words.append(word)
    return words


def _clip_rect_to_page(page: pymupdf.Page, rect: pymupdf.Rect) -> Optional[pymupdf.Rect]:
    clipped = pymupdf.Rect(rect) & page.rect
    if clipped.is_empty or clipped.width < 0.5 or clipped.height < 0.5:
        return None
    return clipped


def _page_write_rect(page: pymupdf.Page, rect: pymupdf.Rect) -> pymupdf.Rect:
    """
    将 page.rect（可见）坐标转为写入内容流时实际生效的坐标。

    手机翻拍 PDF 常带 /Rotate 90：get_pixmap / OCR 用可见坐标，但
    draw_rect、insert_textbox、apply_redactions(images=PIXELS) 按未旋转
    MediaBox 落笔。不做 derotation 会出现「逻辑已写入、画面没有」。
    """
    rect = pymupdf.Rect(rect)
    if not page.rotation:
        return rect
    try:
        return rect * page.derotation_matrix
    except Exception:
        return rect


def _redact_annot_rect(page: pymupdf.Page, rect: pymupdf.Rect) -> pymupdf.Rect:
    """脱敏标注坐标：同 `_page_write_rect`。"""
    return _page_write_rect(page, rect)


def _edit_distance(a: str, b: str) -> int:
    if a == b:
        return 0
    if not a:
        return len(b)
    if not b:
        return len(a)
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(
                min(
                    prev[j] + 1,
                    cur[j - 1] + 1,
                    prev[j - 1] + (0 if ca == cb else 1),
                )
            )
        prev = cur
    return prev[-1]


def _keyword_matches_ocr_text(keyword: str, text: str) -> bool:
    """
    OCR 碎片与额外词是否算同一目标。

    注意：禁止「法」命中「法院」、「唐」命中「唐学智」——
    仅允许接近整词长度的漏字/错字（如「灿华」≈「王灿华」）。
    """
    if not keyword or not text:
        return False
    kw = re.sub(r"\s+", "", keyword)
    tx = re.sub(r"\s+", "", text)
    if not kw or not tx:
        return False
    if kw == tx:
        return True
    # 至少保留关键词的 len-1 且不少于 2 字，才允许子串互认
    min_keep = max(2, len(kw) - 1)
    if len(tx) >= min_keep and tx in kw:
        return True
    # 整词被包在更长 OCR 串里（调用方若只要精框，应再用 search/下标切）
    if len(kw) >= 2 and kw in tx:
        return True
    # 中文短词允许 1 字误差（翻拍「灿」→「州」），长度须接近
    if (
        len(kw) >= 2
        and len(kw) <= 8
        and len(tx) >= min_keep
        and abs(len(kw) - len(tx)) <= 1
        and _edit_distance(kw, tx) <= 1
    ):
        return True
    return False


def _snap_degenerate_ocr_rect(
    rect: pymupdf.Rect, page_rect: pymupdf.Rect
) -> pymupdf.Rect:
    """
    仅修正塌缩/细线状 OCR 单字框（贴原中心补成近似方块）。
    不按姓名字数向左右估宽外扩。
    """
    rect = pymupdf.Rect(rect)
    h = max(rect.height, 1.0)
    # 宽远小于字高：Tesseract 常见把笔画收成竖线
    if rect.width < max(1.2, h * 0.4):
        cx = (rect.x0 + rect.x1) / 2.0
        half = h * 0.42
        rect = pymupdf.Rect(cx - half, rect.y0, cx + half, rect.y1)
    if rect.height < max(1.0, rect.width * 0.35):
        cy = (rect.y0 + rect.y1) / 2.0
        half = max(rect.width, h, 4.0) * 0.5
        rect = pymupdf.Rect(rect.x0, cy - half, rect.x1, cy + half)
    return rect & page_rect


def _union_rects(rects: list[pymupdf.Rect]) -> Optional[pymupdf.Rect]:
    if not rects:
        return None
    out = pymupdf.Rect(rects[0])
    for r in rects[1:]:
        out |= r
    return out


def _ocr_cover_span(
    line_words: list[OcrWord],
    start: int,
    end: int,
    page_rect: Optional[pymupdf.Rect] = None,
) -> Optional[pymupdf.Rect]:
    """把 joined 字符串下标 [start,end) 精确映射回 OCR 词框并集。"""
    if end <= start:
        return None
    cursor = 0
    cover: list[pymupdf.Rect] = []
    for w in line_words:
        w0, w1 = cursor, cursor + len(w.text)
        if w1 > start and w0 < end:
            # 词内只命中部分字时，按比例切分框，避免整词放大涂黑
            box = pymupdf.Rect(w.rect)
            n = max(len(w.text), 1)
            if n > 1 and (w0 < start or w1 > end) and box.width > 1:
                left = max(start - w0, 0) / n
                right = min(end - w0, n) / n
                box = pymupdf.Rect(
                    box.x0 + box.width * left,
                    box.y0,
                    box.x0 + box.width * right,
                    box.y1,
                )
            if page_rect is not None:
                box = _snap_degenerate_ocr_rect(box, page_rect)
            cover.append(box)
        cursor = w1
        if cursor >= end:
            break
    return _union_rects(cover)


def find_redact_hits_from_ocr_words(
    words: list[OcrWord],
    options: CompressOptions,
    page_rect: Optional[pymupdf.Rect] = None,
) -> list[tuple[str, pymupdf.Rect]]:
    """直接在 OCR 词框上匹配脱敏规则（不依赖 insert_text 后再 search_for）。"""
    if not words:
        return []
    if page_rect is None:
        page_rect = pymupdf.Rect(0, 0, 9999, 9999)
        for w in words:
            page_rect |= w.rect
    hits: list[tuple[str, pymupdf.Rect]] = []

    def add(label: str, rect: pymupdf.Rect) -> None:
        rect = _snap_degenerate_ocr_rect(rect, page_rect)
        if rect.is_empty or rect.width < 0.5 or rect.height < 0.5:
            return
        # 仅合并几乎贴在一起的同标签框（重叠或缝隙 < 2pt）
        for i, (old_label, old_rect) in enumerate(hits):
            if old_label != label:
                continue
            same_band = abs(
                (old_rect.y0 + old_rect.y1) / 2 - (rect.y0 + rect.y1) / 2
            ) < max(old_rect.height, rect.height) * 0.6
            gap = max(0.0, max(old_rect.x0, rect.x0) - min(old_rect.x1, rect.x1))
            if same_band and gap < 2.0:
                hits[i] = (label, old_rect | rect)
                return
        hits.append((label, rect))

    patterns: list[tuple[str, re.Pattern[str]]] = []
    if options.redact_id:
        patterns.append(("身份证", _RE_ID_CARD))
    if options.redact_phone:
        patterns.append(("手机", _RE_MOBILE))
    if options.redact_bank:
        patterns.append(("银行卡", _RE_BANK))

    # 按几何行聚类（比 Tesseract line_num 更稳，多轮 OCR block 不一致）
    sorted_words = sorted(words, key=lambda w: (round(w.rect.y0 / 6.0), w.rect.x0))
    rows: list[list[OcrWord]] = []
    for w in sorted_words:
        placed = False
        for row in rows:
            ref = row[0].rect
            if abs((ref.y0 + ref.y1) / 2 - (w.rect.y0 + w.rect.y1) / 2) <= max(
                ref.height, w.rect.height
            ) * 0.7:
                row.append(w)
                placed = True
                break
        if not placed:
            rows.append([w])

    for line_words in rows:
        line_words.sort(key=lambda w: w.rect.x0)
        joined = "".join(w.text for w in line_words)
        for kind, pattern in patterns:
            for match in pattern.finditer(joined):
                rect = _ocr_cover_span(
                    line_words, match.start(), match.end(), page_rect
                )
                if rect is not None:
                    add(f"{kind}:{match.group()}", rect)
        for keyword in _redact_keywords(options.redact_keywords):
            # 1) 整词精确落在 joined 里：按下标精切
            start = 0
            while True:
                idx = joined.find(keyword, start)
                if idx < 0:
                    break
                rect = _ocr_cover_span(
                    line_words, idx, idx + len(keyword), page_rect
                )
                if rect is not None:
                    add(keyword, rect)
                start = idx + max(len(keyword), 1)
            # 2) 相邻 OCR 碎片拼出关键词：只并集实际命中的词框
            for i, w in enumerate(line_words):
                wt = re.sub(r"\s+", "", w.text or "")
                if wt == keyword or (
                    len(wt) >= max(2, len(keyword) - 1)
                    and _keyword_matches_ocr_text(keyword, wt)
                ):
                    if keyword in wt and len(wt) > len(keyword):
                        rel = wt.find(keyword)
                        cut = _ocr_cover_span(
                            [w], rel, rel + len(keyword), page_rect
                        )
                        if cut is not None:
                            add(keyword, cut)
                    else:
                        add(keyword, pymupdf.Rect(w.rect))
                acc = ""
                cover: list[pymupdf.Rect] = []
                for j in range(i, min(i + 8, len(line_words))):
                    if j > i:
                        gap = line_words[j].rect.x0 - cover[-1].x1
                        if gap > max(line_words[j].rect.height, 10) * 1.2:
                            break
                    piece = re.sub(r"\s+", "", line_words[j].text or "")
                    acc += piece
                    cover.append(
                        _snap_degenerate_ocr_rect(
                            pymupdf.Rect(line_words[j].rect), page_rect
                        )
                    )
                    if len(acc) > len(keyword) + 2:
                        break
                    # 必须整词出现，或接近整词长度的模糊匹配（禁止单字触发）
                    exact = keyword in acc
                    fuzzy = (
                        not exact
                        and len(acc) >= max(2, len(keyword) - 1)
                        and _keyword_matches_ocr_text(keyword, acc)
                    )
                    if not exact and not fuzzy:
                        continue
                    if exact:
                        rel = acc.find(keyword)
                        cut = _ocr_cover_span(
                            line_words[i : j + 1],
                            rel,
                            rel + len(keyword),
                            page_rect,
                        )
                        if cut is not None:
                            add(keyword, cut)
                        else:
                            u = _union_rects(cover)
                            if u is not None:
                                add(keyword, u)
                    else:
                        # 「灿华」≈「王灿华」：仅并入已拼上的框；左侧前缀须 OCR 真有该字
                        u = _union_rects(cover)
                        if u is not None and acc in keyword and len(acc) < len(keyword):
                            missing = keyword[: len(keyword) - len(acc)]
                            for k in range(i - 1, max(-1, i - 4), -1):
                                left = line_words[k]
                                gap = u.x0 - left.rect.x1
                                if gap > max(u.height, left.rect.height) * 1.2:
                                    break
                                lt = re.sub(r"\s+", "", left.text or "")
                                if lt and (lt == missing or missing.endswith(lt)):
                                    u |= _snap_degenerate_ocr_rect(
                                        pymupdf.Rect(left.rect), page_rect
                                    )
                                    missing = missing[
                                        : max(0, len(missing) - len(lt))
                                    ]
                                    if not missing:
                                        break
                        if u is not None:
                            add(keyword, u)
                    break
    return hits


def _merge_precise_redact_hits(
    hits: list[tuple[str, pymupdf.Rect]],
) -> list[tuple[str, pymupdf.Rect]]:
    """同标签、几乎相接的框才合并（精准涂黑，不跨空拉开大）。"""
    merged: list[tuple[str, pymupdf.Rect]] = []
    for label, rect in hits:
        placed = False
        for i, (old_label, old_rect) in enumerate(merged):
            if old_label != label:
                continue
            if abs((old_rect.y0 + old_rect.y1) / 2 - (rect.y0 + rect.y1) / 2) < max(
                old_rect.height, rect.height, 6
            ) * 0.7:
                gap = max(0.0, max(old_rect.x0, rect.x0) - min(old_rect.x1, rect.x1))
                if gap < 2.5:
                    merged[i] = (label, old_rect | rect)
                    placed = True
                    break
        if not placed:
            merged.append((label, rect))
    return merged


def _burn_redact_rects_on_scanned_page(
    page: pymupdf.Page, rects: list[pymupdf.Rect], *, dpi: int = 160
) -> int:
    """
    扫描/旋转页：按可见坐标把黑块烧进像素，再整页替换为图像。
    避免 apply_redactions + /Rotate 错位、白边、涂大块。
    """
    if not rects:
        return 0
    dpi = max(120, min(int(dpi or 160), 220))
    zoom = dpi / 72.0
    try:
        pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
    except Exception as exc:
        if _is_cropbox_error(exc):
            _normalize_page_boxes(page)
            pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
        else:
            raise
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    draw = ImageDraw.Draw(img)
    painted = 0
    for rect in rects:
        x0 = max(0, int(rect.x0 * zoom))
        y0 = max(0, int(rect.y0 * zoom))
        x1 = min(img.width, int(math.ceil(rect.x1 * zoom)))
        y1 = min(img.height, int(math.ceil(rect.y1 * zoom)))
        if x1 - x0 < 1 or y1 - y0 < 1:
            continue
        draw.rectangle([x0, y0, x1 - 1, y1 - 1], fill=(0, 0, 0))
        painted += 1
    if not painted:
        return 0
    # 用可见尺寸重建无旋转页，保证黑块与画面 1:1
    vis = pymupdf.Rect(page.rect)
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=92, optimize=True)
    jpeg = buf.getvalue()
    doc = page.parent
    pno = page.number
    # 先插新页再删旧页，保留文档内顺序
    new_page = doc.new_page(pno=pno + 1, width=vis.width, height=vis.height)
    new_page.insert_image(new_page.rect, stream=jpeg)
    doc.delete_page(pno)
    return painted


def _redact_page(
    page: pymupdf.Page,
    options: CompressOptions,
    ocr_words: Optional[list[OcrWord]] = None,
) -> int:
    _normalize_page_boxes(page)
    # 扫描/旋转页：只用 OCR 词框（文字层 search_for 框常偏大、错位）
    scanned_like = bool(page.rotation) or _page_looks_scanned(page)
    hits: list[tuple[str, pymupdf.Rect]] = []
    if ocr_words and scanned_like:
        hits = find_redact_hits_from_ocr_words(
            ocr_words, options, page_rect=page.rect
        )
    else:
        hits = find_redact_hits_on_page(page, options)
        if ocr_words:
            hits.extend(
                find_redact_hits_from_ocr_words(
                    ocr_words, options, page_rect=page.rect
                )
            )
    if not hits:
        return 0
    merged = _merge_precise_redact_hits(hits)
    # 仅留极少防锯齿边，不按字数外扩
    pad = 0.5
    precise_rects: list[pymupdf.Rect] = []
    for _label, rect in merged:
        clipped = _clip_rect_to_page(page, rect)
        if clipped is None:
            continue
        clipped = pymupdf.Rect(
            clipped.x0 - pad,
            clipped.y0 - pad,
            clipped.x1 + pad,
            clipped.y1 + pad,
        ) & page.rect
        if clipped.width < 1.0 or clipped.height < 1.0:
            continue
        precise_rects.append(clipped)
    if not precise_rects:
        return 0

    # 扫描件或带旋转：烧像素（坐标与预览一致，最精准）
    if page.rotation or _page_looks_scanned(page):
        try:
            return _burn_redact_rects_on_scanned_page(
                page,
                precise_rects,
                dpi=max(140, min(int(options.dpi or 160), 200)),
            )
        except Exception as exc:
            raise RuntimeError(f"脱敏失败：{exc}") from exc

    applied = 0
    for clipped in precise_rects:
        try:
            page.add_redact_annot(clipped, fill=(0, 0, 0))
            applied += 1
        except Exception:
            continue
    if not applied:
        return 0
    try:
        page.apply_redactions(
            images=pymupdf.PDF_REDACT_IMAGE_PIXELS,
            graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
            text=pymupdf.PDF_REDACT_TEXT_REMOVE,
        )
    except Exception as exc:
        if _is_cropbox_error(exc):
            _normalize_page_boxes(page)
            page.apply_redactions(
                images=pymupdf.PDF_REDACT_IMAGE_PIXELS,
                text=pymupdf.PDF_REDACT_TEXT_REMOVE,
            )
        else:
            raise RuntimeError(f"脱敏失败：{exc}") from exc
    return applied


def _apply_watermark(doc: pymupdf.Document, text: str, doc_name: str, case_no: str, party: str) -> None:
    shown = _format_label(text, 1, max(doc.page_count, 1), doc_name, case_no, party).strip()
    if not shown:
        return
    if len(shown) > 48:
        shown = shown[:48]
    fontfile = _find_cjk_fontfile()
    for page in doc:
        rect = page.rect
        cx, cy = rect.width / 2.0, rect.height / 2.0
        fontsize = min(28.0, max(14.0, rect.width / 22.0))
        box_vis = pymupdf.Rect(
            rect.width * 0.1, cy - fontsize, rect.width * 0.9, cy + fontsize
        )
        box = _page_write_rect(page, box_vis)
        # morph 旋转中心也要落到写入坐标系
        center = pymupdf.Point(cx, cy)
        if page.rotation:
            try:
                center = center * page.derotation_matrix
            except Exception:
                pass
        kwargs = {
            "fontsize": fontsize,
            "color": (0.72, 0.12, 0.12),
            "align": pymupdf.TEXT_ALIGN_CENTER,
            "overlay": True,
            "fill_opacity": 0.18,
            "morph": (center, pymupdf.Matrix(1, 1).prerotate(-32)),
        }
        if fontfile:
            kwargs["fontfile"] = fontfile
            kwargs["fontname"] = "pdfshrink-cjk"
        else:
            kwargs["fontname"] = "china-ss"
        try:
            page.insert_textbox(box, shown, **kwargs)
        except Exception:
            continue


def _apply_edge_stamp(doc: pymupdf.Document, text: str, doc_name: str, case_no: str, party: str) -> None:
    label = _format_label(text or "骑缝", 1, max(doc.page_count, 1), doc_name, case_no, party).strip() or "骑缝"
    chars = list(label)
    fontfile = _find_cjk_fontfile()
    stroke = (0.65, 0.12, 0.12)
    fill = (1.0, 0.95, 0.95)
    for index, page in enumerate(doc):
        rect = page.rect
        # 可见坐标系：贴在右缘（装订翻阅侧）
        band_vis = pymupdf.Rect(
            rect.x1 - 22, rect.y0 + 28, rect.x1 - 3, rect.y1 - 28
        )
        if band_vis.height < 20 or band_vis.width < 4:
            continue
        band = _page_write_rect(page, band_vis)
        try:
            page.draw_rect(
                band,
                color=stroke,
                fill=fill,
                width=0.7,
                overlay=True,
            )
        except Exception:
            continue
        char = chars[index % len(chars)]
        page_no = str(index + 1)
        # 旋转页 derotation 后条带横躺：单行横写，显示时仍在右侧竖条里
        landscape_band = band.width >= band.height * 1.3
        if landscape_band:
            shown = f"{char}{page_no}"
            fontsize = max(6.0, min(12.0, band.height * 0.7))
            try:
                kwargs = {
                    "fontsize": fontsize,
                    "color": stroke,
                    "align": pymupdf.TEXT_ALIGN_CENTER,
                    "overlay": True,
                }
                if fontfile:
                    kwargs["fontfile"] = fontfile
                    kwargs["fontname"] = f"pdfshrink-edge-{index}"
                else:
                    kwargs["fontname"] = "china-ss"
                page.insert_textbox(band, shown, **kwargs)
            except Exception:
                pass
        else:
            _insert_label_textbox(
                page,
                band,
                f"{char}\n{page_no}",
                fontfile=fontfile,
                fontname="pdfshrink-cjk",
            )


def _enhance_before_labels(
    doc: pymupdf.Document,
    options: CompressOptions,
    progress: Optional[Callable[[float, str], None]] = None,
) -> list[str]:
    notes: list[str] = []
    # 先统一修页面框，避免后续 OCR/脱敏触发 CropBox not in MediaBox
    fixed_boxes = 0
    for i in range(doc.page_count):
        if _normalize_page_boxes(doc[i]):
            fixed_boxes += 1
    if fixed_boxes:
        notes.append(f"已修正页面框 {fixed_boxes} 页")

    if (options.rotate_pages or "").strip():
        if progress:
            progress(0.66, "按页旋转…")
        count = _apply_rotate_map(doc, options.rotate_pages)
        if count:
            notes.append(f"单页旋转 {count} 页")
    if options.deskew:
        if progress:
            progress(0.68, "纠正倾斜…")
        count = _deskew_document(doc, options.dpi)
        if count:
            notes.append(f"已纠偏 {count} 页")
    if options.crop_edges:
        if progress:
            progress(0.7, "裁去页边…")
        count = 0
        for i in range(doc.page_count):
            page = doc[i]
            if not _page_looks_scanned(page):
                continue
            if _autocrop_page(page):
                count += 1
            if progress and (i % 5 == 0 or i + 1 == doc.page_count):
                progress(0.7, f"裁去页边 {i + 1}/{doc.page_count}")
        if count:
            notes.append(f"已裁边 {count} 页")

    need_ocr = bool(options.ocr)
    # 脱敏扫描件若未勾 OCR，自动补一层识别，否则几乎涂不到
    auto_ocr_for_redact = False
    if options.redact and not options.ocr:
        scan_like = sum(
            1 for i in range(min(doc.page_count, 5)) if _page_looks_scanned(doc[i])
        )
        if scan_like >= max(1, (min(doc.page_count, 5) + 1) // 2):
            need_ocr = True
            auto_ocr_for_redact = True

    page_ocr_words: dict[int, list[OcrWord]] = {}
    if need_ocr:
        ok, tip = check_ocr_dependency()
        if not ok:
            if options.ocr:
                raise RuntimeError(tip)
            notes.append(f"脱敏跳过自动 OCR：{tip}")
            need_ocr = False
        else:
            if progress:
                progress(0.72, "识别文字层…" + ("（脱敏前）" if auto_ocr_for_redact else ""))
            # 翻拍件适当提高 DPI；光栅 OCR 自带增强
            dpi = max(200, min(int(options.dpi or 220), 300))
            written = 0
            scanned = 0
            failed = 0
            for i in range(doc.page_count):
                page = doc[i]
                if not _page_looks_scanned(page):
                    if progress and (i % 5 == 0 or i + 1 == doc.page_count):
                        progress(
                            0.72,
                            f"识别文字层 {i + 1}/{doc.page_count}（跳过文字页）",
                        )
                    continue
                scanned += 1
                try:
                    n_wrote, words = _ocr_page(page, "chi_sim+eng", dpi)
                    written += n_wrote
                    if words:
                        page_ocr_words[i] = words
                except Exception as exc:
                    failed += 1
                    if options.ocr and failed <= 3:
                        notes.append(f"第 {i + 1} 页 OCR 跳过：{exc}")
                    # 自动 OCR 失败不致命，继续脱敏
                    if options.ocr and failed > max(3, scanned // 2):
                        raise
                if progress:
                    progress(0.72, f"识别文字层 {i + 1}/{doc.page_count}")
            if written:
                prefix = "脱敏前自动 OCR" if auto_ocr_for_redact else "OCR"
                notes.append(f"{prefix} 写入 {written} 处（扫描页 {scanned}）")
            elif scanned:
                notes.append(
                    f"{'自动 OCR' if auto_ocr_for_redact else 'OCR'} 未写出文字"
                    f"（已检查扫描页 {scanned}"
                    + (f"，失败 {failed} 页" if failed else "")
                    + "）"
                )
            else:
                notes.append("OCR 跳过：未见明显扫描页")

    if options.redact:
        if progress:
            progress(0.74, "脱敏涂黑…")
        hits = 0
        redact_fail = 0
        for i in range(doc.page_count):
            try:
                hits += _redact_page(
                    doc[i], options, ocr_words=page_ocr_words.get(i)
                )
            except Exception as exc:
                redact_fail += 1
                if redact_fail <= 3:
                    notes.append(f"第 {i + 1} 页脱敏跳过：{exc}")
        if hits:
            notes.append(f"已涂黑 {hits} 处")
        else:
            kw = _redact_keywords(options.redact_keywords)
            if not kw and not (
                options.redact_id or options.redact_phone or options.redact_bank
            ):
                tip = "请勾选身份证/手机/银行卡，或在「额外词」填写姓名等"
            elif not kw:
                tip = (
                    "未命中身份证/手机/银行卡；涂姓名请在「额外词」填写，如：王灿华"
                    if need_ocr
                    else "扫描件请勾选 OCR，姓名等请写入「额外词」"
                )
            else:
                tip = (
                    "已尝试 OCR，仍未命中额外词（翻拍模糊时识别可能有偏差，可换近拍/更高清）"
                    if need_ocr
                    else "未在文字层找到额外词，扫描件请同时勾选 OCR"
                )
            notes.append(f"未发现可涂黑的文字（{tip}）")
        if redact_fail:
            notes.append(f"脱敏跳过 {redact_fail} 页")
    return notes


def _enhance_after_labels(
    doc: pymupdf.Document,
    options: CompressOptions,
    doc_name: str,
    progress: Optional[Callable[[float, str], None]] = None,
) -> list[str]:
    notes: list[str] = []
    if (options.watermark_text or "").strip():
        if progress:
            progress(0.8, "添加水印…")
        _apply_watermark(doc, options.watermark_text, doc_name, options.case_no, options.party)
        notes.append("已加水印")
    if options.edge_stamp:
        if progress:
            progress(0.84, "添加骑缝条…")
        _apply_edge_stamp(
            doc,
            options.edge_stamp_text or "瀛桂",
            doc_name,
            options.case_no,
            options.party,
        )
        notes.append("已加骑缝条")
    return notes


def _textbox_cjk(page: pymupdf.Page, rect: pymupdf.Rect, text: str, fontsize: float, align: int) -> None:
    fontfile = _find_cjk_fontfile()
    kwargs: dict = {
        "fontsize": fontsize,
        "align": align,
        "color": (0.1, 0.1, 0.1),
    }
    if fontfile:
        kwargs["fontfile"] = fontfile
        kwargs["fontname"] = "pdfshrink-cjk"
    else:
        kwargs["fontname"] = "china-ss"
    page.insert_textbox(rect, text, **kwargs)


def _build_toc_document(entries: list[tuple[str, int, int]], title: str) -> pymupdf.Document:
    """目录页码按「插入文首之后」的实际页码书写。"""
    per_page = 26
    provisional = max(1, (max(len(entries), 1) + per_page - 1) // per_page)
    lines: list[str] = []
    for index, (name, start, count) in enumerate(entries, 1):
        first = start + 1 + provisional
        last = start + count + provisional
        span = str(first) if first == last else f"{first}-{last}"
        lines.append(f"{index}. {name}    第 {span} 页")
    # 行数变化不会增加页数档位时，provisional 即最终目录页数
    page_count = max(1, (len(lines) + per_page - 1) // per_page)
    if page_count != provisional:
        lines = []
        for index, (name, start, count) in enumerate(entries, 1):
            first = start + 1 + page_count
            last = start + count + page_count
            span = str(first) if first == last else f"{first}-{last}"
            lines.append(f"{index}. {name}    第 {span} 页")
        page_count = max(1, (len(lines) + per_page - 1) // per_page)

    doc = pymupdf.open()
    chunks = [lines[i : i + per_page] for i in range(0, len(lines), per_page)] or [["（空）"]]
    for page_index, chunk in enumerate(chunks):
        page = doc.new_page(width=595, height=842)
        if page_index == 0:
            _textbox_cjk(page, pymupdf.Rect(48, 36, 547, 70), title or "目录", 18, pymupdf.TEXT_ALIGN_CENTER)
            top = 84.0
        else:
            top = 48.0
        for line in chunk:
            _textbox_cjk(page, pymupdf.Rect(48, top, 547, top + 22), line, 11, pymupdf.TEXT_ALIGN_LEFT)
            top += 24
    _subset_fonts_safe(doc)
    return doc


def _slice_long_image(img: Image.Image) -> list[Image.Image]:
    width, height = img.size
    if width <= 0 or height / max(width, 1) <= 2.2:
        return [img]
    slice_height = max(1, int(width * 1.414))
    pieces: list[Image.Image] = []
    top = 0
    while top < height:
        pieces.append(img.crop((0, top, width, min(height, top + slice_height))))
        top += slice_height
    return pieces or [img]


def _jpeg_bytes(img: Image.Image, quality: int = 90) -> bytes:
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=quality, optimize=True)
    return buf.getvalue()


def _add_native_image_page(doc: pymupdf.Document, img: Image.Image) -> None:
    width_px, height_px = img.size
    page = doc.new_page(width=width_px * 72 / 150, height=height_px * 72 / 150)
    page.insert_image(page.rect, stream=_jpeg_bytes(img))


def _add_fitted_image_page(doc: pymupdf.Document, img: Image.Image) -> None:
    page = doc.new_page(width=595, height=842)
    margin = 18.0
    box = pymupdf.Rect(margin, margin, page.rect.width - margin, page.rect.height - margin)
    width_px, height_px = img.size
    scale = min(box.width / max(width_px, 1), box.height / max(height_px, 1))
    draw_w, draw_h = width_px * scale, height_px * scale
    x0 = box.x0 + (box.width - draw_w) / 2
    y0 = box.y0 + (box.height - draw_h) / 2
    page.insert_image(pymupdf.Rect(x0, y0, x0 + draw_w, y0 + draw_h), stream=_jpeg_bytes(img))


def _pack_images_grid(doc: pymupdf.Document, images: list[Image.Image]) -> None:
    margin, gap = 18.0, 8.0
    cell_w = (595 - margin * 2 - gap) / 2
    cell_h = (842 - margin * 2 - gap) / 2
    slots = (
        (margin, margin),
        (margin + cell_w + gap, margin),
        (margin, margin + cell_h + gap),
        (margin + cell_w + gap, margin + cell_h + gap),
    )
    page = None
    for index, img in enumerate(images):
        slot = index % 4
        if slot == 0:
            page = doc.new_page(width=595, height=842)
        assert page is not None
        x0, y0 = slots[slot]
        box = pymupdf.Rect(x0, y0, x0 + cell_w, y0 + cell_h)
        width_px, height_px = img.size
        scale = min(box.width / max(width_px, 1), box.height / max(height_px, 1))
        draw_w, draw_h = width_px * scale, height_px * scale
        left = box.x0 + (box.width - draw_w) / 2
        top = box.y0 + (box.height - draw_h) / 2
        page.insert_image(
            pymupdf.Rect(left, top, left + draw_w, top + draw_h),
            stream=_jpeg_bytes(img, 85),
        )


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
        "--image-layout",
        choices=["single", "grid2"],
        default="single",
        help="图片排版：single=一图一页；grid2=A4 四宫格",
    )
    parser.add_argument(
        "--no-split-long",
        action="store_true",
        help="长截图不再自动按页切开",
    )
    parser.add_argument(
        "--office-to-pdf",
        action="store_true",
        help="将 Word/Excel/PPT 转为 PDF（需本机 LibreOffice 或 Word）",
    )
    parser.add_argument("--toc", action="store_true", help="合并时在文首生成目录页")
    parser.add_argument("--outline", action="store_true", help="合并时按文件名写入书签")
    parser.add_argument(
        "--target-preset",
        choices=list(SIZE_TARGETS.keys()),
        help="体积档：wechat=20MB，court=10MB，mail=8MB，arb=20MB",
    )
    parser.add_argument("--case-no", default="", help="案号，可用于页眉模板 {case}")
    parser.add_argument("--party", default="", help="当事人，可用于模板 {party}")
    parser.add_argument("--page-start", type=int, default=1, help="首页显示页码，用于分册连续编号")
    parser.add_argument("--footer-even", default="", help="偶数页页脚，空则与奇数页相同")
    parser.add_argument("--binding-mm", type=float, default=0, help="装订边内缩毫米数")
    parser.add_argument("--watermark", default="", help="斜向水印文字，支持 {case} {party} {name}")
    parser.add_argument("--edge-stamp", default="", help="右侧骑缝条文案，例如：瀛桂")
    parser.add_argument("--ocr", action="store_true", help="为扫描页添加可检索文字层（需 Tesseract）")
    parser.add_argument("--redact", action="store_true", help="涂黑身份证号、手机号及 --redact-words")
    parser.add_argument("--redact-bank", action="store_true", help="连同银行卡号一起涂黑")
    parser.add_argument("--redact-words", default="", help="额外涂黑关键词，逗号分隔")
    parser.add_argument("--deskew", action="store_true", help="纠正扫描页小角度倾斜")
    parser.add_argument("--crop", action="store_true", help="裁去页边空白")
    parser.add_argument("--rotate-pages", default="", help='单页旋转，如 "2:90,5:180"')
    parser.add_argument(
        "--rename-template",
        default="",
        help="文件名模板，可用 {seq} {name} {case} {party}",
    )
    parser.add_argument("--rename-only", action="store_true", help="只按模板编号另存，不压缩")
    parser.add_argument("--rename-inplace", action="store_true", help="编号时直接改原文件名")
    parser.add_argument(
        "--order-template",
        default="",
        help="处理前按案卷关键词排序，如：民事起诉材料",
    )
    parser.add_argument("--report", action="store_true", help="完成后写处理报告 PDF")
    parser.add_argument(
        "--service",
        action="store_true",
        help="电子送达导出：移除密码、压到网上立案体积、加水印并写报告",
    )
    parser.add_argument("-r", "--recursive", action="store_true", help="递归扫描目录中的 PDF")
    parser.add_argument(
        "--suffix",
        default="",
        help="批量输出文件名后缀（默认按模式自动：_compressed / _unlocked / _encrypted）",
    )
    parser.add_argument("--gui", action="store_true", help="启动图形界面")
    parser.add_argument(
        "--ai-self-check",
        action="store_true",
        help="检查 AI 助手环境（Claude Code、内置 skill、DeepSeek API Key）",
    )
    parser.add_argument(
        "--run-legal-script",
        nargs=argparse.REMAINDER,
        help=argparse.SUPPRESS,
    )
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
    blocked = license_blocks_processing()
    if blocked:
        print(f"授权校验失败：{blocked}")
        print("请先在图形界面激活注册码，或联系管理员发放一人一码。")
        return 2

    def ordered(paths: list[Path]) -> list[Path]:
        name = (args.order_template or "").strip()
        if not name:
            return paths
        text = CASE_ORDER_TEMPLATES.get(name)
        if not text:
            known = "、".join(CASE_ORDER_TEMPLATES)
            raise ValueError(f"未知案卷顺序模板「{name}」。可选：{known}")
        return order_paths_by_keywords(paths, keywords_from_template(text))

    if args.rename_only:
        raw_files: list[Path] = []
        for raw in args.inputs:
            path = Path(raw).expanduser().resolve()
            if path.is_file():
                raw_files.append(path)
            elif path.is_dir():
                iterator = path.rglob("*") if args.recursive else path.iterdir()
                raw_files.extend(item for item in iterator if item.is_file() and not item.name.startswith("._"))
        if not raw_files:
            print("没有可编号的文件。")
            return 1
        dest = Path(args.output).expanduser() if args.output else raw_files[0].parent
        try:
            outs = export_renamed_copies(
                ordered(raw_files),
                dest,
                args.rename_template or "{seq}_{name}",
                case_no=args.case_no or "",
                party=args.party or "",
                inplace=bool(args.rename_inplace),
            )
        except Exception as e:
            print(f"  ✗ 失败: {e}")
            return 1
        print(f"已编号 {len(outs)} 个文件")
        for path in outs:
            print(f"  {path}")
        return 0

    if args.service:
        args.security = SECURITY_REMOVE
        if not (args.watermark or "").strip():
            args.watermark = "仅供本案电子送达"
        if args.target_mb is None and not args.target_preset:
            args.target_preset = "court"
        args.report = True
    if args.target_preset:
        preset_mb = SIZE_TARGETS[args.target_preset][0]
        if args.target_mb is None:
            args.target_mb = float(preset_mb)

    # ---- 特殊任务：合并 / 拆分 / 图片转PDF / Office转PDF ----
    if args.images_to_pdf:
        images, _ = collect_convertible(args.inputs, recursive=args.recursive)
        if not images:
            print("未找到图片文件。")
            return 1
        out = Path(args.images_to_pdf).expanduser()
        try:
            result = images_to_pdf(
                ordered(images),
                out,
                progress=_cli_progress,
                layout=args.image_layout or "single",
                split_long=not bool(args.no_split_long),
            )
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
            print("未找到 Word / Excel / PPT 等办公文档。")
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
        pdfs = ordered(collect_pdfs(args.inputs, recursive=args.recursive))
        if len(pdfs) < 1:
            print("未找到可合并的 PDF。")
            return 1
        out = Path(args.merge).expanduser()
        notes: list[str] = []
        try:
            result = merge_pdfs(
                pdfs,
                out,
                password=args.password or "",
                progress=_cli_progress,
                add_outline=bool(args.outline or args.toc),
                add_toc=bool(args.toc),
                notes=notes,
            )
            print()
            print(f"  → 已合并 {len(pdfs)} 个文件 → {result}")
            for note in notes:
                print(f"  → {note}")
            if args.report:
                report_path = write_process_report(
                    [
                        {
                            "name": "合并",
                            "src_pages": "",
                            "out_pages": "",
                            "src_size": sum(p.stat().st_size for p in pdfs),
                            "out_size": result.stat().st_size,
                            "output": str(result),
                            "note": "；".join(notes),
                        }
                    ],
                    result.parent,
                    title="合并报告",
                )
                print(f"  → 报告 {report_path}")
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
                if not args.split_every:
                    warn = coverage_warning(kwargs["parts"], total)
                    if warn:
                        print(f"  ! {warn}")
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
        page_number_start=max(1, int(args.page_start or 1)),
        footer_even_text=args.footer_even or "",
        case_no=args.case_no or "",
        party=args.party or "",
        binding_mm=max(0.0, float(args.binding_mm or 0)),
        watermark_text=args.watermark or "",
        edge_stamp=bool((args.edge_stamp or "").strip()),
        edge_stamp_text=args.edge_stamp or "",
        ocr=bool(args.ocr),
        redact=bool(args.redact or args.redact_bank or (args.redact_words or "").strip()),
        redact_id=True,
        redact_phone=True,
        redact_bank=bool(args.redact_bank),
        redact_keywords=args.redact_words or "",
        deskew=bool(args.deskew),
        crop_edges=bool(args.crop),
        rotate_pages=args.rotate_pages or "",
    )
    if (args.rotate_pages or "").strip():
        parse_page_rotations(args.rotate_pages)
    suffix = args.suffix or _default_suffix(options)

    pdfs = ordered(collect_pdfs(args.inputs, recursive=args.recursive))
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
            if args.rename_template:
                renamed = rename_single_output(
                    Path(result.output_path),
                    idx,
                    len(pdfs),
                    pdf,
                    args.rename_template,
                    args.case_no or "",
                    args.party or "",
                )
                result.output_path = renamed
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
    if args.report and results:
        report_dir = results[0].output_path.parent
        rows = [
            {
                "name": item.input_path.name,
                "src_pages": item.source_pages or item.pages,
                "out_pages": item.pages,
                "src_size": item.original_size,
                "out_size": item.compressed_size,
                "output": str(item.output_path),
                "note": item.security_note,
                "warning": item.warnings,
            }
            for item in results
        ]
        report_path = write_process_report(rows, report_dir)
        print(f"报告: {report_path}")
    return 0


# ---------------------------------------------------------------------------
# GUI
# ---------------------------------------------------------------------------


def _screen_work_area(root) -> tuple[int, int]:
    """估算去掉菜单栏 / 标题栏 / Dock·任务栏后的可用客户区。"""
    sw = max(640, int(root.winfo_screenwidth()))
    sh = max(480, int(root.winfo_screenheight()))
    if sys.platform == "darwin":
        margin_x, margin_y = 24, 110
    elif sys.platform.startswith("win"):
        margin_x, margin_y = 32, 96
    else:
        margin_x, margin_y = 24, 80
    return max(600, sw - margin_x), max(480, sh - margin_y)


def _apply_startup_geometry(root, preferred: tuple[int, int] = (960, 980)) -> dict:
    """按屏幕夹紧初始窗口，避免笔记本上顶出屏幕。"""
    root.update_idletasks()
    avail_w, avail_h = _screen_work_area(root)
    pref_w, pref_h = preferred
    win_w = min(pref_w, avail_w)
    win_h = min(pref_h, avail_h)
    min_w = 720 if avail_w >= 760 else max(600, avail_w)
    min_h = 560 if avail_h >= 600 else max(480, avail_h)
    root.minsize(min_w, min_h)
    sw = int(root.winfo_screenwidth())
    sh = int(root.winfo_screenheight())
    x = max(0, (sw - win_w) // 2)
    y = max(16, min(max(0, (sh - win_h) // 5), max(0, sh - win_h - 24)))
    root.geometry(f"{win_w}x{win_h}+{x}+{y}")
    return {
        "avail_w": avail_w,
        "avail_h": avail_h,
        "win_w": win_w,
        "win_h": win_h,
        "compact": avail_h < 820,
        "very_compact": avail_h < 680,
    }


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
    from tkinter import filedialog, messagebox, simpledialog, ttk

    # 非 macOS 若装有 tkinterdnd2 则自动启用跨平台拖放
    tkdnd_mod = None
    if sys.platform != "darwin":
        try:
            import tkinterdnd2 as tkdnd_mod  # type: ignore[import-not-found]
        except Exception:
            tkdnd_mod = None

    root = tkdnd_mod.Tk() if tkdnd_mod else tk.Tk()
    root.title(f"{APP_NAME} v{APP_VERSION} — {APP_EDITION}")
    layout_info = _apply_startup_geometry(root)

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

    license_state = evaluate_license()
    license_banner_var = tk.StringVar(value=license_state.banner)

    def refresh_license_state() -> LicenseState:
        nonlocal license_state
        license_state = evaluate_license()
        license_banner_var.set(license_state.banner)
        return license_state

    def show_about() -> None:
        st = refresh_license_state()
        lic_lines = [
            f"授权状态：{st.banner}",
            f"本机编号：{get_machine_id()}",
        ]
        if st.user_id:
            lic_lines.insert(0, f"用户编号：{st.user_id}")
        messagebox.showinfo(
            f"关于 {APP_NAME}",
            f"{APP_NAME} v{APP_VERSION}\n"
            f"{APP_EDITION}\n\n"
            "轻量 PDF 工具：压缩、合并拆分、页码、水印、脱敏、OCR、\n"
            "证据目录与书签、批量编号、电子送达导出。\n"
            "图片 / Word / Excel / PPT 可转 PDF（推荐安装 LibreOffice）。\n"
            "办案页可分组折叠、记配方、脱敏预览、本案归集与电子送达一键导出。\n"
            "AI 助手页可填写 DeepSeek API Key，调用本机 AI 运行环境与内置律师助手起草文书。\n\n"
            + "\n".join(lic_lines)
            + "\n\n"
            f"{APP_COPYRIGHT}\n"
            f"作者：{APP_AUTHOR}｜保留所有权利。",
            parent=root,
        )

    if sys.platform == "darwin":
        try:
            root.createcommand("tkAboutDialog", show_about)
        except Exception:
            pass

    files: list[Path] = []  # 统一列表：PDF / 图片 / 办公文档
    file_security: dict[Path, PdfSecurityInfo] = {}
    remembered_passwords: list[str] = []  # 会话内记住的打开密码（不落盘）
    last_output_dir: Optional[Path] = None
    last_output_files: list[Path] = []  # 最近一次成功产出，供「打开结果位置」
    busy = tk.BooleanVar(value=False)
    prefs = load_prefs()
    recent_dirs: list[str] = normalize_recent_dirs(prefs.get("recent_dirs"))
    extra_busy_buttons: list = []
    split_templates: dict[str, str] = dict(DOCKET_SPLIT_TEMPLATES)
    custom_splits = prefs.get("split_templates")
    if isinstance(custom_splits, dict):
        for key, value in custom_splits.items():
            if str(key).strip() and isinstance(value, str) and value.strip():
                split_templates[str(key).strip()] = value
    case_orders: dict[str, str] = dict(CASE_ORDER_TEMPLATES)
    custom_orders = prefs.get("case_orders")
    if isinstance(custom_orders, dict):
        for key, value in custom_orders.items():
            if str(key).strip() and isinstance(value, str) and value.strip():
                case_orders[str(key).strip()] = value
    recipes: dict[str, dict] = {}
    raw_recipes = prefs.get("recipes")
    if isinstance(raw_recipes, dict):
        for key, value in raw_recipes.items():
            if str(key).strip() and isinstance(value, dict):
                recipes[str(key).strip()] = value
    size_targets: dict[str, tuple[float, str]] = normalize_size_targets(
        prefs.get("size_targets")
    )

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
    # 再 pack 顶部可伸缩的文件列表区，确保「开始」按钮与版权声明永不被遮挡。
    # 选项页可滚动；窗口高度不足时压缩选项区高度，优先保证列表可拖文件。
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

    license_btn = ttk.Button(footer_row, text="激活授权", width=10)
    license_btn.pack(side=tk.RIGHT, padx=(8, 0))

    copyright_lbl = ttk.Label(
        footer_row,
        text=f"{APP_COPYRIGHT}（保留所有权利）",
        foreground="#666666",
        font=("", 10),
        cursor="pointinghand" if sys.platform == "darwin" else "hand2",
    )
    copyright_lbl.pack(side=tk.RIGHT)
    copyright_lbl.bind("<Button-1>", lambda _e: show_about())

    license_banner_lbl = ttk.Label(
        footer_wrap,
        textvariable=license_banner_var,
        foreground="#B45309",
        font=("", 10),
    )
    license_banner_lbl.pack(fill=tk.X, pady=(4, 0))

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
        value="就绪。把文件拖到上方列表，在下方页签里选择要做的事。"
    )
    ttk.Label(prog_frame, textvariable=status_var).pack(anchor=tk.W)

    log_wrap = ttk.Frame(prog_frame)
    _log_lines = 2 if layout_info.get("very_compact") else (3 if layout_info.get("compact") else 5)
    log = tk.Text(log_wrap, height=_log_lines, wrap=tk.WORD, state=tk.DISABLED)
    log_scroll = ttk.Scrollbar(log_wrap, orient=tk.VERTICAL, command=log.yview)
    log.configure(yscrollcommand=log_scroll.set)
    log.pack(side=tk.LEFT, fill=tk.X, expand=True)
    log_scroll.pack(side=tk.RIGHT, fill=tk.Y)
    # 小屏默认收起日志，有输出或开始处理后再展开，优先给文件列表留空
    log_panel = {"mapped": False}
    _layout_api: dict[str, Callable] = {}

    def show_log_panel() -> None:
        if log_panel["mapped"]:
            return
        log_wrap.pack(fill=tk.X, pady=(4, 0))
        log_panel["mapped"] = True
        refresh = _layout_api.get("refresh")
        if callable(refresh):
            try:
                root.after_idle(refresh)
            except Exception:
                pass

    if not layout_info.get("compact"):
        log_wrap.pack(fill=tk.X, pady=(4, 0))
        log_panel["mapped"] = True

    # ---- 3. 功能选项（多页签，内容可滚动）----
    notebook = ttk.Notebook(main)
    notebook.pack(side=tk.BOTTOM, fill=tk.X, pady=(8, 0))

    try:
        _style = ttk.Style(root)
        _canvas_bg = _style.lookup("TFrame", "background") or ""
        if not _canvas_bg or str(_canvas_bg).startswith("System"):
            _canvas_bg = "#F5F5F7" if sys.platform == "darwin" else "#F0F0F0"
    except Exception:
        _canvas_bg = "#F0F0F0"

    scroll_tab_canvases: list[tk.Canvas] = []
    scroll_tab_bodies: list[ttk.Frame] = []
    wrap_labels: list[ttk.Label] = []

    def add_scrollable_tab(title: str) -> ttk.Frame:
        """Notebook 页：外层 Canvas + 滚动条，返回可往里塞控件的 body。"""
        page = ttk.Frame(notebook)
        notebook.add(page, text=title)
        _init_opt_h = (
            220
            if layout_info.get("very_compact")
            else (280 if layout_info.get("compact") else 380)
        )
        canvas = tk.Canvas(
            page,
            highlightthickness=0,
            borderwidth=0,
            background=_canvas_bg,
            height=_init_opt_h,
        )
        vsb = ttk.Scrollbar(page, orient=tk.VERTICAL, command=canvas.yview)
        body = ttk.Frame(canvas, padding=8)
        body_id = canvas.create_window((0, 0), window=body, anchor=tk.NW)

        def _sync_scroll(_event=None) -> None:
            canvas.configure(scrollregion=canvas.bbox("all"))
            bbox = canvas.bbox("all")
            need = int(bbox[3] - bbox[1]) if bbox else 0
            view_h = max(1, int(canvas.winfo_height()))
            if need > view_h + 2:
                if not vsb.winfo_ismapped():
                    vsb.pack(side=tk.RIGHT, fill=tk.Y)
            else:
                if vsb.winfo_ismapped():
                    vsb.pack_forget()

        def _sync_width(event) -> None:
            canvas.itemconfigure(body_id, width=max(1, int(event.width)))
            _sync_scroll()

        body.bind("<Configure>", _sync_scroll)
        canvas.bind("<Configure>", _sync_width)
        canvas.configure(yscrollcommand=vsb.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        def _on_mousewheel(event) -> str | None:
            delta = 0
            if getattr(event, "delta", 0):
                # macOS / Windows
                delta = -1 if event.delta > 0 else 1
                if sys.platform.startswith("win"):
                    delta = int(-event.delta / 120)
            elif getattr(event, "num", None) == 4:
                delta = -1
            elif getattr(event, "num", None) == 5:
                delta = 1
            if delta:
                canvas.yview_scroll(delta, "units")
                return "break"
            return None

        def _bind_wheel(_event=None) -> None:
            canvas.bind_all("<MouseWheel>", _on_mousewheel)
            canvas.bind_all("<Button-4>", _on_mousewheel)
            canvas.bind_all("<Button-5>", _on_mousewheel)

        def _unbind_wheel(_event=None) -> None:
            canvas.unbind_all("<MouseWheel>")
            canvas.unbind_all("<Button-4>")
            canvas.unbind_all("<Button-5>")

        for w in (canvas, body, page):
            w.bind("<Enter>", _bind_wheel)
            w.bind("<Leave>", _unbind_wheel)

        scroll_tab_canvases.append(canvas)
        scroll_tab_bodies.append(body)
        return body

    tab_compress = add_scrollable_tab("压缩与安全")
    tab_merge = add_scrollable_tab("合并 / 拆分")
    tab_tools = add_scrollable_tab("整理与页码")
    tab_lawyer = add_scrollable_tab("办案")
    tab_convert = add_scrollable_tab("图片 / 办公文档")
    tab_ai = add_scrollable_tab("AI 助手")

    TAB_KEYS = ("compress", "merge", "tools", "lawyer", "convert", "ai")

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
    # 密码策略每次启动回到「保留」；去掉/重设密码需当次显式选择（可用配方一键套用）
    security_var = tk.StringVar(value=SECURITY_KEEP)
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
    # 危险开关：不跨会话恢复，避免误覆盖/误脱敏/误加水印
    overwrite_var = tk.BooleanVar(value=False)
    backup_var = tk.BooleanVar(value=bool(prefs.get("backup", True)))
    apply_tools_with_compress_var = tk.BooleanVar(value=False)
    remove_blank_var = tk.BooleanVar(value=False)
    rotate_var = tk.StringVar(value="0")
    header_enable_var = tk.BooleanVar(value=False)
    # 案件类文案：每次启动清空，防止串到下一案
    header_var = tk.StringVar(value="")
    footer_var = tk.StringVar(value="")
    # 页码样式：none / simple / cn / dash / custom
    page_num_style_var = tk.StringVar(value=str(prefs.get("page_num_style", "none")))
    if prefs.get("page_numbers") and page_num_style_var.get() == "none":
        page_num_style_var.set("cn")
    split_every_var = tk.StringVar(value=str(prefs.get("split_every", "1")))
    case_no_var = tk.StringVar(value="")
    party_var = tk.StringVar(value="")
    page_start_var = tk.StringVar(value=str(prefs.get("page_start", "1")))
    binding_mm_var = tk.StringVar(value=str(prefs.get("binding_mm", "0")))
    footer_even_var = tk.StringVar(value="")
    watermark_enable_var = tk.BooleanVar(value=False)
    watermark_var = tk.StringVar(value="仅供本案使用")
    edge_enable_var = tk.BooleanVar(value=False)
    edge_text_var = tk.StringVar(value=str(prefs.get("edge_text", "瀛桂")))
    # OCR/纠偏/裁边每次启动关闭，避免无确认就改页面
    ocr_var = tk.BooleanVar(value=False)
    redact_var = tk.BooleanVar(value=False)
    # 脱敏勾选项本身是习惯（开启脱敏后常用哪些），但「是否脱敏」每次关闭
    redact_id_var = tk.BooleanVar(value=bool(prefs.get("redact_id", True)))
    redact_phone_var = tk.BooleanVar(value=bool(prefs.get("redact_phone", True)))
    redact_bank_var = tk.BooleanVar(value=bool(prefs.get("redact_bank", False)))
    redact_keywords_var = tk.StringVar(value="")
    deskew_var = tk.BooleanVar(value=False)
    crop_var = tk.BooleanVar(value=False)
    rotate_pages_var = tk.StringVar(value="")
    report_var = tk.BooleanVar(value=bool(prefs.get("report", True)))
    name_template_var = tk.StringVar(value=str(prefs.get("name_template", "")))
    rename_inplace_var = tk.BooleanVar(value=False)
    merge_toc_var = tk.BooleanVar(value=bool(prefs.get("merge_toc", False)))
    merge_outline_var = tk.BooleanVar(value=bool(prefs.get("merge_outline", True)))
    image_layout_var = tk.StringVar(value=str(prefs.get("image_layout", "single")))
    split_long_var = tk.BooleanVar(value=bool(prefs.get("split_long", True)))
    case_order_var = tk.StringVar(value=str(prefs.get("case_order", "民事起诉材料")))
    recipe_name_var = tk.StringVar(value="")
    # 默认不自动建「本案输出」，避免与「默认到源目录」提示冲突
    case_folder_var = tk.BooleanVar(value=False)
    selected_only_var = tk.BooleanVar(value=bool(prefs.get("selected_only", False)))
    redact_preview_var = tk.BooleanVar(value=bool(prefs.get("redact_preview", True)))
    ocr_status_var = tk.StringVar(value="")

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

    size_row = ttk.Frame(opt)
    size_row.pack(fill=tk.X, pady=(6, 0))
    ttk.Label(size_row, text="上传档:").pack(side=tk.LEFT)
    size_btns_frame = ttk.Frame(size_row)
    size_btns_frame.pack(side=tk.LEFT, fill=tk.X)

    def apply_size_target(mb: float, label: str) -> None:
        target_enable_var.set(True)
        target_mb_var.set(str(mb).rstrip("0").rstrip(".") if isinstance(mb, float) else str(mb))
        # 去掉多余小数位：10.0 -> 10
        target_mb_var.set(f"{float(mb):g}")
        if mode_var.get() == "security":
            mode_var.set("smart")
        status_var.set(f"已设目标体积：{label}")
        update_primary_action()

    def refresh_size_target_buttons() -> None:
        for child in size_btns_frame.winfo_children():
            child.destroy()
        # 内置在前，自定义在后，避免按钮顺序乱跳
        ordered_keys = [k for k in SIZE_TARGETS if k in size_targets]
        ordered_keys.extend(
            k for k in size_targets if k not in SIZE_TARGETS
        )
        for _key in ordered_keys:
            _mb, _label = size_targets[_key]
            btn = ttk.Button(
                size_btns_frame,
                text=_label,
                command=lambda mb=_mb, label=_label: apply_size_target(mb, label),
            )
            btn.pack(side=tk.LEFT, padx=(4, 0))
            extra_busy_buttons.append(btn)

    def manage_size_targets() -> None:
        """新增 / 删除自定义体积档。内置档不可删。"""
        dlg = tk.Toplevel(root)
        dlg.title("管理体积档")
        dlg.transient(root)
        dlg.grab_set()
        dlg.minsize(420, 320)
        ttk.Label(
            dlg,
            text="内置档（微信/立案等）固定保留。这里只管理你添加的自定义档。",
            wraplength=390,
            foreground="#555555",
        ).pack(anchor=tk.W, padx=14, pady=(12, 6))

        list_box = tk.Listbox(dlg, height=10)
        list_box.pack(fill=tk.BOTH, expand=True, padx=14)

        # key 与列表行对应
        rows: list[str] = []

        def reload_list() -> None:
            list_box.delete(0, tk.END)
            rows.clear()
            customs = [
                (k, size_targets[k])
                for k in size_targets
                if is_custom_size_target(k, size_targets)
            ]
            if not customs:
                list_box.insert(tk.END, "（暂无自定义体积档）")
                return
            for key, (mb, label) in customs:
                rows.append(key)
                list_box.insert(tk.END, f"{label}　（{mb:g} MB）")

        def add_one() -> None:
            label = simpledialog.askstring(
                "添加体积档", "名称（如：本院立案）", parent=dlg
            )
            if not label or not label.strip():
                return
            mb_raw = simpledialog.askstring(
                "添加体积档", "上限 MB（如 15）", parent=dlg
            )
            try:
                mb = float((mb_raw or "").strip())
                if mb <= 0:
                    raise ValueError
            except Exception:
                messagebox.showerror(APP_NAME, "请填写大于 0 的体积上限。", parent=dlg)
                return
            key = f"custom_{_safe_filename_part(label, 20)}_{mb:g}"
            # 避免同名键互相覆盖时无感知：同 label+mb 则覆盖更新
            size_targets[key] = (mb, f"{label.strip()} ≤{mb:g}MB")
            refresh_size_target_buttons()
            apply_size_target(mb, size_targets[key][1])
            persist_prefs()
            reload_list()
            status_var.set(f"已添加体积档：{size_targets[key][1]}")

        def delete_selected() -> None:
            selected = list(list_box.curselection())
            if not selected or not rows:
                messagebox.showinfo(APP_NAME, "请先选中要删除的自定义体积档。", parent=dlg)
                return
            keys = [rows[i] for i in selected if 0 <= i < len(rows)]
            if not keys:
                return
            names = "、".join(size_targets[k][1] for k in keys if k in size_targets)
            if not messagebox.askyesno(
                APP_NAME, f"确定删除以下自定义体积档？\n{names}", parent=dlg
            ):
                return
            changed = False
            for key in keys:
                if remove_size_target(size_targets, key):
                    changed = True
            if changed:
                refresh_size_target_buttons()
                persist_prefs()
                reload_list()
                status_var.set("已删除自定义体积档。")

        def clear_all_custom() -> None:
            customs = [k for k in list(size_targets) if is_custom_size_target(k, size_targets)]
            if not customs:
                messagebox.showinfo(APP_NAME, "当前没有可清空的自定义体积档。", parent=dlg)
                return
            if not messagebox.askyesno(
                APP_NAME,
                f"确定清空全部 {len(customs)} 个自定义体积档？内置档不受影响。",
                parent=dlg,
            ):
                return
            for key in customs:
                remove_size_target(size_targets, key)
            refresh_size_target_buttons()
            persist_prefs()
            reload_list()
            status_var.set("已清空自定义体积档。")

        btn_row = ttk.Frame(dlg)
        btn_row.pack(fill=tk.X, padx=14, pady=(8, 12))
        ttk.Button(btn_row, text="添加…", command=add_one).pack(side=tk.LEFT)
        ttk.Button(btn_row, text="删除选中", command=delete_selected).pack(
            side=tk.LEFT, padx=(6, 0)
        )
        ttk.Button(btn_row, text="清空自定义", command=clear_all_custom).pack(
            side=tk.LEFT, padx=(6, 0)
        )
        ttk.Button(btn_row, text="关闭", command=dlg.destroy).pack(side=tk.RIGHT)
        reload_list()
        dlg.bind("<Escape>", lambda _e: dlg.destroy())
        dlg.update_idletasks()
        try:
            x = root.winfo_rootx() + (root.winfo_width() - dlg.winfo_width()) // 2
            y = root.winfo_rooty() + (root.winfo_height() - dlg.winfo_height()) // 3
            dlg.geometry(f"+{x}+{y}")
        except Exception:
            pass

    refresh_size_target_buttons()
    custom_size_btn = ttk.Button(size_row, text="管理…", command=manage_size_targets)
    custom_size_btn.pack(side=tk.LEFT, padx=(6, 0))
    extra_busy_buttons.append(custom_size_btn)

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

    def track_wrap_label(lbl: ttk.Label) -> ttk.Label:
        wrap_labels.append(lbl)
        return lbl

    # ---- 合并/拆分页 ----
    track_wrap_label(
        ttk.Label(
            tab_merge,
            text="合并：按上方列表顺序合成一个 PDF（本页时底部主按钮即「合并」）。"
            "可用列表旁「上移/下移」或拖拽调整顺序。拆分请用本页按钮。",
            foreground="#555555",
            wraplength=820,
        )
    ).pack(anchor=tk.W)
    merge_row = ttk.Frame(tab_merge)
    merge_row.pack(fill=tk.X, pady=(10, 0))
    merge_btn = ttk.Button(merge_row, text="合并列表中的 PDF…")
    merge_btn.pack(side=tk.LEFT)
    ttk.Checkbutton(merge_row, text="书签", variable=merge_outline_var).pack(side=tk.LEFT, padx=(10, 0))
    ttk.Checkbutton(merge_row, text="文首目录", variable=merge_toc_var).pack(side=tk.LEFT, padx=(8, 0))
    ttk.Label(
        merge_row,
        text="顺序 = 合并后页序",
        foreground="#888888",
    ).pack(side=tk.LEFT, padx=(10, 0))

    thumb_row = ttk.Frame(tab_merge)
    thumb_row.pack(fill=tk.X, pady=(8, 0))
    merge_thumb = ttk.Label(thumb_row, text="选中列表中的 PDF，这里显示首页，便于核对合并顺序。")
    merge_thumb.pack(side=tk.LEFT, anchor=tk.N)
    merge_thumb_photo: dict[str, object] = {}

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
    track_wrap_label(
        ttk.Label(
            split_box,
            text="手动拆分可按范围各成一份、在指定页后切开，或把若干页抽成一个文件。",
            foreground="#666666",
            wraplength=800,
        )
    ).pack(anchor=tk.W, pady=(6, 0))

    # ---- 页面工具页（与压缩解耦：默认互不影响）----
    track_wrap_label(
        ttk.Label(
            tab_tools,
            text="整理扫描件、加页码时用本页。底部主按钮在本页时会变成「开始整理」，"
            "只处理页面、不压画质。压缩时默认不会带上这里的选项，除非在「压缩与安全」勾选「同时应用」。",
            foreground="#555555",
            wraplength=840,
        )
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
    ttk.Button(
        insert_btns, text="案号", width=5, command=lambda: _insert_footer_token("{case}")
    ).pack(side=tk.LEFT, padx=1)
    ttk.Button(
        insert_btns, text="当事人", width=6, command=lambda: _insert_footer_token("{party}")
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
        ("案号", "{case}  {name}"),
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
        case_no = case_no_var.get().strip()
        party = party_var.get().strip()
        try:
            start_no = max(1, int(page_start_var.get().strip() or "1"))
        except Exception:
            start_no = 1
        parts = []
        if header_txt:
            parts.append(
                "页眉「"
                + _format_label(header_txt, start_no + 2, start_no + 11, sample_name, case_no, party)
                + "」"
            )
        if footer_txt:
            parts.append(
                "页脚「"
                + _format_label(footer_txt, start_no + 2, start_no + 11, sample_name, case_no, party)
                + "」"
            )
        even = footer_even_var.get().strip()
        if even:
            parts.append(
                "偶数页「"
                + _format_label(even, start_no + 3, start_no + 11, sample_name, case_no, party)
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
    track_wrap_label(
        ttk.Label(
            tab_convert,
            text="图片、Word / Excel / PPT 与 PDF 都在上方同一列表（带类型标记）。"
            "本页只负责转换；底部主按钮为「开始转换」。",
            foreground="#555555",
            wraplength=820,
        )
    ).pack(anchor=tk.W)
    convert_row = ttk.Frame(tab_convert)
    convert_row.pack(fill=tk.X, pady=(10, 0))
    convert_btn = ttk.Button(convert_row, text="添加图片/文档…")
    convert_btn.pack(side=tk.LEFT)
    images_pdf_btn = ttk.Button(convert_row, text="图片 → 合并为 PDF")
    images_pdf_btn.pack(side=tk.LEFT, padx=(8, 0))
    office_pdf_btn = ttk.Button(convert_row, text="办公文档 → PDF")
    office_pdf_btn.pack(side=tk.LEFT, padx=(8, 0))
    ttk.Label(convert_row, text="排版").pack(side=tk.LEFT, padx=(12, 0))
    ttk.Radiobutton(convert_row, text="一图一页", variable=image_layout_var, value="single").pack(side=tk.LEFT)
    ttk.Radiobutton(convert_row, text="A4 四宫格", variable=image_layout_var, value="grid2").pack(side=tk.LEFT, padx=(4, 0))
    ttk.Checkbutton(convert_row, text="长截图自动分页", variable=split_long_var).pack(side=tk.LEFT, padx=(8, 0))
    convert_summary_var = tk.StringVar(value="上方列表中暂无图片或办公文档")
    ttk.Label(
        tab_convert, textvariable=convert_summary_var, foreground="#555555"
    ).pack(anchor=tk.W, pady=(10, 0))
    office_engine_var = tk.StringVar(value="")
    office_engine_label = track_wrap_label(
        ttk.Label(
            tab_convert, textvariable=office_engine_var, foreground="#666666", wraplength=820
        )
    )
    office_engine_label.pack(anchor=tk.W, pady=(4, 0))
    track_wrap_label(
        ttk.Label(
            tab_convert,
            text="Word / Excel / PPT 推荐安装 LibreOffice（免费）。"
            "仅装 Microsoft Word 时，一般只能转 Word。"
            "转换生成的 PDF 会回到上方列表，可接着压缩或合并。",
            foreground="#888888",
            wraplength=820,
        )
    ).pack(anchor=tk.W, pady=(4, 0))

    # ---- AI 助手页 ----
    track_wrap_label(
        ttk.Label(
            tab_ai,
            text="通过 DeepSeek API 起草法律文书。"
            "已内置律师助手 skill。首次使用请填写 DeepSeek API Key；"
            "可再配置北大法宝、聚法等法律检索 MCP。"
            "卷宗内容会发送到 DeepSeek，检索词会发送到已接入的数据库，请勿处理不宜外传的材料。",
            foreground="#555555",
            wraplength=820,
        )
    ).pack(anchor=tk.W)
    ai_status_var = tk.StringVar(value="正在检查 AI 助手环境…")
    ttk.Label(tab_ai, textvariable=ai_status_var, foreground="#1D4ED8").pack(
        anchor=tk.W, pady=(8, 0)
    )
    ai_key_row = ttk.Frame(tab_ai)
    ai_key_row.pack(fill=tk.X, pady=(8, 0))
    ai_set_key_btn = ttk.Button(ai_key_row, text="填写 / 更换 API Key")
    ai_set_key_btn.pack(side=tk.LEFT)
    ai_clear_key_btn = ttk.Button(ai_key_row, text="清除 Key")
    ai_clear_key_btn.pack(side=tk.LEFT, padx=(6, 0))
    ai_open_key_btn = ttk.Button(ai_key_row, text="打开 DeepSeek 开放平台")
    ai_open_key_btn.pack(side=tk.LEFT, padx=(6, 0))
    ai_stop_btn = ttk.Button(ai_key_row, text="停止", state=tk.DISABLED)
    ai_stop_btn.pack(side=tk.LEFT, padx=(6, 0))
    ai_mcp_row = ttk.Frame(tab_ai)
    ai_mcp_row.pack(fill=tk.X, pady=(6, 0))
    ai_mcp_btn = ttk.Button(ai_mcp_row, text="配置法律检索 MCP")
    ai_mcp_btn.pack(side=tk.LEFT)
    ai_pkulaw_btn = ttk.Button(ai_mcp_row, text="打开法宝控制台")
    ai_pkulaw_btn.pack(side=tk.LEFT, padx=(6, 0))
    ai_jufa_btn = ttk.Button(ai_mcp_row, text="打开聚法平台")
    ai_jufa_btn.pack(side=tk.LEFT, padx=(6, 0))
    ai_include_files_var = tk.BooleanVar(value=True)
    ttk.Checkbutton(
        tab_ai,
        text="把上方列表中的文件交给助手（会复制到本次会话并抽取 PDF 文本）",
        variable=ai_include_files_var,
    ).pack(anchor=tk.W, pady=(8, 0))
    ttk.Label(tab_ai, text="要助手做什么").pack(anchor=tk.W, pady=(8, 0))
    ai_prompt = tk.Text(tab_ai, height=4, wrap=tk.WORD)
    ai_prompt.pack(fill=tk.X, pady=(4, 0))
    ai_prompt.insert(
        "1.0",
        "请根据案件材料起草一份法律文书。先说明文书类型和需要补充的事实。",
    )
    ttk.Label(tab_ai, text="助手回复").pack(anchor=tk.W, pady=(8, 0))
    ai_reply = tk.Text(tab_ai, height=7, wrap=tk.WORD, state=tk.DISABLED)
    ai_reply.pack(fill=tk.X, pady=(4, 0))
    extra_busy_buttons.extend(
        [
            ai_set_key_btn,
            ai_clear_key_btn,
            ai_open_key_btn,
            ai_mcp_btn,
            ai_pkulaw_btn,
            ai_jufa_btn,
        ]
    )
    ai_job_holder: dict[str, object] = {"job": None}

    def _ai_gui_text(text: str) -> str:
        cleaned = str(text or "")
        for old in ("Claude Code", "claude code", "Claude-Code", "claude-code"):
            cleaned = cleaned.replace(old, "本机 AI 运行环境")
        return cleaned

    def set_ai_reply(text: str) -> None:
        ai_reply.configure(state=tk.NORMAL)
        ai_reply.delete("1.0", tk.END)
        ai_reply.insert("1.0", _ai_gui_text(text))
        ai_reply.configure(state=tk.DISABLED)

    def refresh_ai_status() -> None:
        try:
            st = ai_assistant.runtime_status()
        except Exception as exc:
            ai_status_var.set(f"AI 助手环境检查失败：{exc}")
            return
        bits = [
            "本机 AI 运行环境已就绪" if st.claude_path else "未找到本机 AI 运行环境",
            "律师助手 skill 已就绪" if st.skill_ready else "skill 未就绪",
            "API Key " + ai_assistant.mask_api_key(ai_assistant.get_api_key()),
        ]
        mcp_bits = ai_assistant.mcp_status_bits()
        bits.append("MCP " + ("、".join(mcp_bits) if mcp_bits else "未配置"))
        ai_status_var.set(" · ".join(bits))

    def prompt_ai_api_key() -> bool:
        dlg = tk.Toplevel(root)
        dlg.title("DeepSeek API Key")
        dlg.transient(root)
        dlg.resizable(False, False)
        frm = ttk.Frame(dlg, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)
        ttk.Label(
            frm,
            text="请输入 DeepSeek API Key。Key 只保存在本机用户目录，不会写入安装包。",
            wraplength=420,
        ).pack(anchor=tk.W)
        key_var = tk.StringVar(value=ai_assistant.get_api_key())
        entry = ttk.Entry(frm, textvariable=key_var, width=52, show="*")
        entry.pack(fill=tk.X, pady=(8, 0))
        show_var = tk.BooleanVar(value=False)

        def toggle_show() -> None:
            entry.configure(show="" if show_var.get() else "*")

        ttk.Checkbutton(frm, text="显示 Key", variable=show_var, command=toggle_show).pack(
            anchor=tk.W, pady=(6, 0)
        )
        result = {"ok": False}

        def save_and_close() -> None:
            key = key_var.get().strip()
            if not key:
                messagebox.showinfo(APP_NAME, "请填写 DeepSeek API Key。", parent=dlg)
                return
            ai_assistant.set_api_key(key)
            result["ok"] = True
            dlg.destroy()

        btns = ttk.Frame(frm)
        btns.pack(fill=tk.X, pady=(12, 0))
        ttk.Button(btns, text="保存", command=save_and_close).pack(side=tk.RIGHT)
        ttk.Button(btns, text="取消", command=dlg.destroy).pack(side=tk.RIGHT, padx=(0, 8))
        entry.focus_set()
        dlg.grab_set()
        root.wait_window(dlg)
        refresh_ai_status()
        return bool(result["ok"] and ai_assistant.get_api_key())

    def clear_ai_api_key() -> None:
        if not ai_assistant.get_api_key():
            messagebox.showinfo(APP_NAME, "当前没有已保存的 API Key。")
            return
        if messagebox.askyesno(APP_NAME, "确定清除本机保存的 DeepSeek API Key？"):
            ai_assistant.set_api_key("")
            refresh_ai_status()

    def open_deepseek_platform() -> None:
        webbrowser.open(ai_assistant.DEEPSEEK_KEY_URL)

    def open_pkulaw_console() -> None:
        webbrowser.open(ai_assistant.PKULAW_CONSOLE_URL)

    def open_jufa_profile() -> None:
        webbrowser.open(ai_assistant.JUFA_PROFILE_URL)

    def prompt_ai_mcp_settings() -> None:
        cfg = ai_assistant.get_mcp_settings()
        dlg = tk.Toplevel(root)
        dlg.title("法律检索 MCP")
        dlg.transient(root)
        dlg.resizable(True, True)
        frm = ttk.Frame(dlg, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)
        ttk.Label(
            frm,
            text="填写你自己的北大法宝 Token 或聚法 API Key。凭证只保存在本机，不会写入安装包。",
            wraplength=520,
        ).pack(anchor=tk.W)

        pkulaw_enable = tk.BooleanVar(value=bool(cfg.get("pkulaw_enabled")))
        ttk.Checkbutton(frm, text="启用北大法宝 MCP", variable=pkulaw_enable).pack(
            anchor=tk.W, pady=(10, 0)
        )
        ttk.Label(frm, text="北大法宝 Token").pack(anchor=tk.W, pady=(6, 0))
        pkulaw_token = tk.StringVar(value=str(cfg.get("pkulaw_token") or ""))
        pkulaw_entry = ttk.Entry(frm, textvariable=pkulaw_token, width=62, show="*")
        pkulaw_entry.pack(fill=tk.X)
        ttk.Label(frm, text="北大法宝服务地址（一般保持默认综合检索地址）").pack(
            anchor=tk.W, pady=(6, 0)
        )
        pkulaw_url = tk.StringVar(value=str(cfg.get("pkulaw_url") or ai_assistant.PKULAW_DEFAULT_URL))
        ttk.Entry(frm, textvariable=pkulaw_url, width=62).pack(fill=tk.X)

        jufa_enable = tk.BooleanVar(value=bool(cfg.get("jufa_enabled")))
        ttk.Checkbutton(frm, text="启用聚法 MCP", variable=jufa_enable).pack(
            anchor=tk.W, pady=(12, 0)
        )
        ttk.Label(frm, text="聚法 API Key").pack(anchor=tk.W, pady=(6, 0))
        jufa_key = tk.StringVar(value=str(cfg.get("jufa_api_key") or ""))
        jufa_entry = ttk.Entry(frm, textvariable=jufa_key, width=62, show="*")
        jufa_entry.pack(fill=tk.X)
        jufa_all = tk.BooleanVar(value=bool(cfg.get("jufa_all_servers")))
        ttk.Checkbutton(
            frm,
            text="同时接入聚法其余服务（企业、检察文书、开庭公告等）",
            variable=jufa_all,
        ).pack(anchor=tk.W, pady=(6, 0))

        show_secret = tk.BooleanVar(value=False)

        def toggle_secret() -> None:
            shown = "" if show_secret.get() else "*"
            pkulaw_entry.configure(show=shown)
            jufa_entry.configure(show=shown)

        ttk.Checkbutton(
            frm, text="显示 Token / Key", variable=show_secret, command=toggle_secret
        ).pack(anchor=tk.W, pady=(8, 0))

        ttk.Label(
            frm,
            text="自定义 MCP JSON（可选，可粘贴其他数据库的 mcpServers 配置）",
        ).pack(anchor=tk.W, pady=(10, 0))
        custom_box = tk.Text(frm, height=6, wrap=tk.WORD)
        custom_box.pack(fill=tk.BOTH, expand=True, pady=(4, 0))
        custom_box.insert("1.0", str(cfg.get("custom_mcp_json") or ""))

        def save_and_close() -> None:
            payload = {
                "pkulaw_enabled": bool(pkulaw_enable.get()),
                "pkulaw_token": pkulaw_token.get().strip(),
                "pkulaw_url": pkulaw_url.get().strip(),
                "jufa_enabled": bool(jufa_enable.get()),
                "jufa_api_key": jufa_key.get().strip(),
                "jufa_all_servers": bool(jufa_all.get()),
                "custom_mcp_json": custom_box.get("1.0", tk.END).strip(),
            }
            if payload["pkulaw_enabled"] and not payload["pkulaw_token"]:
                messagebox.showinfo(APP_NAME, "已勾选北大法宝，请填写 Token。", parent=dlg)
                return
            if payload["jufa_enabled"] and not payload["jufa_api_key"]:
                messagebox.showinfo(APP_NAME, "已勾选聚法，请填写 API Key。", parent=dlg)
                return
            try:
                ai_assistant.save_mcp_settings(payload)
                ai_assistant.write_mcp_config_file()
            except ValueError as exc:
                messagebox.showerror(APP_NAME, str(exc), parent=dlg)
                return
            dlg.destroy()
            refresh_ai_status()
            update_primary_action()

        btns = ttk.Frame(frm)
        btns.pack(fill=tk.X, pady=(12, 0))
        ttk.Button(btns, text="保存", command=save_and_close).pack(side=tk.RIGHT)
        ttk.Button(btns, text="取消", command=dlg.destroy).pack(side=tk.RIGHT, padx=(0, 8))
        dlg.grab_set()
        pkulaw_entry.focus_set()

    def stop_ai_assistant() -> None:
        job = ai_job_holder.get("job")
        cancel = getattr(job, "cancel", None)
        if callable(cancel):
            cancel()
            status_var.set("正在停止 AI 助手…")

    def refresh_office_engine_tip(force: bool = False) -> None:
        level, tip = check_office_converter(force=force)
        office_engine_var.set(tip)
        try:
            office_engine_label.configure(
                foreground="#166534" if level == "full" else ("#B45309" if level == "word" else "#B91C1C")
            )
        except Exception:
            pass

    refresh_office_engine_tip()

    _layout_resize_job: dict[str, str | None] = {"id": None}
    layout_state: dict[str, bool] = {"scan_open": False}

    def refresh_adaptive_layout(_event=None) -> None:
        """按当前窗口高度夹紧选项区，保证文件列表与底栏始终够用。"""
        try:
            if not root.winfo_exists():
                return
            root.update_idletasks()
            win_h = max(1, int(root.winfo_height()))
            win_w = max(1, int(root.winfo_width()))
            chrome = 0
            for part in (footer_wrap, action_row, prog_frame):
                try:
                    chrome += max(0, int(part.winfo_height()))
                except Exception:
                    pass
            # 列表区（含添加按钮行）最低高度：矮屏也要能舒服拖文件
            if win_h < 640:
                list_floor = 175
            elif win_h < 720:
                list_floor = 185
            elif win_h < 860:
                list_floor = 200
            else:
                list_floor = 220
            # 翻拍预览展开时，把列表区抬高，给画布和滑杆留位置；选项区可以滚动
            if layout_state.get("scan_open"):
                list_floor = max(list_floor, 430 if win_h >= 800 else 380)
            notebook_chrome = 36
            pad = 24
            remaining = win_h - chrome - notebook_chrome - pad
            # 选项区最多吃剩余空间的约一半；空间不够时允许低于 opt_min，靠页内滚动
            opt_min = 110 if win_h < 640 else 120
            opt_budget = min(int(remaining * 0.50), 500)
            opt_budget = min(opt_budget, max(80, remaining - list_floor))
            if remaining - list_floor >= opt_min:
                opt_budget = max(opt_min, opt_budget)
            else:
                opt_budget = max(80, remaining - list_floor)
            if layout_state.get("scan_open"):
                # 预览展开时选项区让出高度，保证画布不是一条细缝
                opt_budget = min(opt_budget, 200 if win_h >= 800 else 150)
            for body, canvas in zip(scroll_tab_bodies, scroll_tab_canvases):
                try:
                    need = max(1, int(body.winfo_reqheight()))
                except Exception:
                    need = opt_budget
                canvas.configure(height=max(80, min(need, opt_budget)))
            wrap_w = max(360, win_w - 80)
            for lbl in wrap_labels:
                try:
                    lbl.configure(wraplength=wrap_w)
                except Exception:
                    pass
            try:
                if win_h < 700:
                    log.configure(height=2)
                elif win_h < 820:
                    log.configure(height=3)
                else:
                    log.configure(height=5)
            except Exception:
                pass
            fit_scan = _layout_api.get("fit_scan")
            if callable(fit_scan):
                fit_scan()
        except Exception:
            pass

    def schedule_adaptive_layout(_event=None) -> None:
        job = _layout_resize_job.get("id")
        if job:
            try:
                root.after_cancel(job)
            except Exception:
                pass
        _layout_resize_job["id"] = root.after(80, refresh_adaptive_layout)

    _layout_api["refresh"] = refresh_adaptive_layout

    # ---- 办案页（分组折叠）----
    track_wrap_label(
        ttk.Label(
            tab_lawyer,
            text="办案选项会叠加到压缩与「开始整理」。本页主按钮不压缩画质。"
            "可只处理列表选中项，结果可归集到本案文件夹。",
            foreground="#555555",
            wraplength=860,
        )
    ).pack(anchor=tk.W)

    def make_collapsible(parent, title: str, *, expanded: bool = True):
        wrap = ttk.Frame(parent)
        wrap.pack(fill=tk.X, pady=(6, 0))
        state = {"open": expanded}
        body = ttk.Frame(wrap, padding=(8, 4, 4, 4))
        head = ttk.Button(wrap)

        def toggle(_event=None) -> None:
            state["open"] = not state["open"]
            if state["open"]:
                head.configure(text=f"▼ {title}")
                body.pack(fill=tk.X)
            else:
                head.configure(text=f"▶ {title}")
                body.pack_forget()
            root.after_idle(refresh_adaptive_layout)

        head.configure(
            text=f"▼ {title}" if expanded else f"▶ {title}",
            command=toggle,
        )
        head.pack(fill=tk.X)
        if expanded:
            body.pack(fill=tk.X)
        return body

    common_box = make_collapsible(tab_lawyer, "常用：送达 / 水印 / 编号 / 归集", expanded=True)
    law1 = ttk.Frame(common_box)
    law1.pack(fill=tk.X)
    ttk.Label(law1, text="案号").pack(side=tk.LEFT)
    ttk.Entry(law1, textvariable=case_no_var, width=18).pack(side=tk.LEFT, padx=(4, 8))
    ttk.Label(law1, text="当事人").pack(side=tk.LEFT)
    ttk.Entry(law1, textvariable=party_var, width=14).pack(side=tk.LEFT, padx=(4, 8))
    ttk.Checkbutton(law1, text="输出到本案文件夹", variable=case_folder_var).pack(
        side=tk.LEFT, padx=(8, 0)
    )
    ttk.Checkbutton(law1, text="仅处理选中项", variable=selected_only_var).pack(
        side=tk.LEFT, padx=(8, 0)
    )
    law2 = ttk.Frame(common_box)
    law2.pack(fill=tk.X, pady=(4, 0))
    ttk.Checkbutton(law2, text="水印", variable=watermark_enable_var).pack(side=tk.LEFT)
    ttk.Entry(law2, textvariable=watermark_var, width=28).pack(side=tk.LEFT, padx=(4, 8))
    ttk.Checkbutton(law2, text="骑缝条", variable=edge_enable_var).pack(side=tk.LEFT)
    ttk.Entry(law2, textvariable=edge_text_var, width=10).pack(side=tk.LEFT, padx=(4, 8))
    ttk.Checkbutton(law2, text="处理报告", variable=report_var).pack(side=tk.LEFT)
    law5 = ttk.Frame(common_box)
    law5.pack(fill=tk.X, pady=(4, 0))
    ttk.Label(law5, text="编号模板").pack(side=tk.LEFT)
    ttk.Entry(law5, textvariable=name_template_var, width=22).pack(side=tk.LEFT, padx=(4, 6))
    ttk.Label(law5, text="{seq}{name}{case}{party}", foreground="#888888").pack(side=tk.LEFT)
    ttk.Checkbutton(law5, text="直接改原名", variable=rename_inplace_var).pack(
        side=tk.LEFT, padx=(8, 0)
    )

    sensitive_box = make_collapsible(tab_lawyer, "敏感：OCR / 脱敏", expanded=True)
    law3 = ttk.Frame(sensitive_box)
    law3.pack(fill=tk.X)

    def on_ocr_toggled(*_args) -> None:
        if not ocr_var.get():
            ocr_status_var.set("")
            return
        ok, tip = check_ocr_dependency()
        ocr_status_var.set(tip)
        if not ok:
            ocr_var.set(False)
            if messagebox.askyesno(
                APP_NAME,
                tip + "\n\n是否打开「安装 OCR」向导？",
            ):
                show_ocr_install_dialog()

    ttk.Checkbutton(
        law3, text="OCR 文字层", variable=ocr_var, command=on_ocr_toggled
    ).pack(side=tk.LEFT)
    ocr_setup_btn = ttk.Button(law3, text="安装 OCR…", width=10)
    ocr_setup_btn.pack(side=tk.LEFT, padx=(6, 0))
    ttk.Checkbutton(law3, text="脱敏涂黑", variable=redact_var).pack(side=tk.LEFT, padx=(8, 0))
    ttk.Checkbutton(law3, text="涂前预览", variable=redact_preview_var).pack(
        side=tk.LEFT, padx=(6, 0)
    )
    ttk.Checkbutton(law3, text="身份证", variable=redact_id_var).pack(side=tk.LEFT, padx=(6, 0))
    ttk.Checkbutton(law3, text="手机", variable=redact_phone_var).pack(side=tk.LEFT, padx=(4, 0))
    ttk.Checkbutton(law3, text="银行卡", variable=redact_bank_var).pack(side=tk.LEFT, padx=(4, 0))
    law3b = ttk.Frame(sensitive_box)
    law3b.pack(fill=tk.X, pady=(4, 0))
    ttk.Label(law3b, text="额外词").pack(side=tk.LEFT)
    ttk.Entry(law3b, textvariable=redact_keywords_var, width=28).pack(side=tk.LEFT, padx=(4, 8))
    redact_preview_btn = ttk.Button(law3b, text="预览脱敏命中")
    redact_preview_btn.pack(side=tk.LEFT)
    ttk.Label(sensitive_box, textvariable=ocr_status_var, foreground="#666666").pack(
        anchor=tk.W, pady=(2, 0)
    )

    intake_box = make_collapsible(
        tab_lawyer, "进料：翻拍整理 / 手机传入", expanded=True
    )
    intake_row = ttk.Frame(intake_box)
    intake_row.pack(fill=tk.X)
    enhance_scan_btn = ttk.Button(intake_row, text="一键整理翻拍件")
    enhance_scan_btn.pack(side=tk.LEFT)
    scan_preview_btn = ttk.Button(intake_row, text="看翻拍效果")
    scan_preview_btn.pack(side=tk.LEFT, padx=(6, 0))
    inbox_open_btn = ttk.Button(intake_row, text="打开收件夹")
    inbox_open_btn.pack(side=tk.LEFT, padx=(6, 0))
    inbox_import_btn = ttk.Button(intake_row, text="从收件夹导入")
    inbox_import_btn.pack(side=tk.LEFT, padx=(6, 0))
    _inbox_hint = (
        "微信/数据线存到「文档\\PDF律卷王-手机传入」，点导入。"
        "选中图片，或点「看翻拍效果」，右侧才出现预览，可拖边框裁边。"
        if sys.platform.startswith("win")
        else "隔空投送/微信存到「文档/PDF律卷王-手机传入」，点导入。"
        "选中图片，或点「看翻拍效果」，右侧才出现预览，可拖边框裁边。"
    )
    track_wrap_label(
        ttk.Label(
            intake_box,
            text=_inbox_hint,
            foreground="#666666",
            wraplength=860,
        )
    ).pack(anchor=tk.W, pady=(4, 0))
    inbox_status_var = tk.StringVar(value="")
    ttk.Label(intake_box, textvariable=inbox_status_var, foreground="#555555").pack(
        anchor=tk.W, pady=(2, 0)
    )

    tweak_box = make_collapsible(tab_lawyer, "页面微调：纠偏 / 裁边 / 分册页码", expanded=False)
    law4 = ttk.Frame(tweak_box)
    law4.pack(fill=tk.X)
    ttk.Checkbutton(law4, text="纠偏（仅扫描页）", variable=deskew_var).pack(side=tk.LEFT)
    ttk.Checkbutton(law4, text="裁边（仅扫描页）", variable=crop_var).pack(
        side=tk.LEFT, padx=(8, 0)
    )
    ttk.Label(law4, text="单页旋转").pack(side=tk.LEFT, padx=(10, 0))
    ttk.Entry(law4, textvariable=rotate_pages_var, width=16).pack(side=tk.LEFT, padx=(4, 0))
    ttk.Label(law4, text="如 2:90,5:180", foreground="#888888").pack(side=tk.LEFT, padx=(4, 0))
    law4b = ttk.Frame(tweak_box)
    law4b.pack(fill=tk.X, pady=(4, 0))
    ttk.Label(law4b, text="页码从").pack(side=tk.LEFT)
    ttk.Entry(law4b, textvariable=page_start_var, width=5).pack(side=tk.LEFT, padx=(4, 8))
    ttk.Label(law4b, text="装订边 mm").pack(side=tk.LEFT)
    ttk.Entry(law4b, textvariable=binding_mm_var, width=4).pack(side=tk.LEFT, padx=(4, 8))
    ttk.Label(law4b, text="偶数页脚").pack(side=tk.LEFT)
    ttk.Entry(law4b, textvariable=footer_even_var, width=18).pack(side=tk.LEFT, padx=(4, 0))

    def lawyer_option_kwargs() -> dict:
        try:
            page_start = int((page_start_var.get() or "1").strip() or "1")
        except Exception as exc:
            raise ValueError("「页码从」请填写正整数。") from exc
        if page_start < 1:
            raise ValueError("「页码从」请填写正整数。")
        try:
            binding = float((binding_mm_var.get() or "0").strip() or "0")
        except Exception as exc:
            raise ValueError("装订边请填写数字。") from exc
        if binding < 0:
            raise ValueError("装订边不能为负数。")
        spec = rotate_pages_var.get().strip()
        if spec:
            parse_page_rotations(spec)
        if ocr_var.get():
            ok, tip = check_ocr_dependency()
            if not ok:
                raise ValueError(tip)
        return {
            "page_number_start": page_start,
            "footer_even_text": footer_even_var.get(),
            "case_no": case_no_var.get().strip(),
            "party": party_var.get().strip(),
            "binding_mm": binding,
            "watermark_text": watermark_var.get().strip() if watermark_enable_var.get() else "",
            "edge_stamp": bool(edge_enable_var.get()),
            "edge_stamp_text": edge_text_var.get().strip() or "瀛桂",
            "ocr": bool(ocr_var.get()),
            "redact": bool(redact_var.get()),
            "redact_id": bool(redact_id_var.get()),
            "redact_phone": bool(redact_phone_var.get()),
            "redact_bank": bool(redact_bank_var.get()),
            "redact_keywords": redact_keywords_var.get(),
            "deskew": bool(deskew_var.get()),
            "crop_edges": bool(crop_var.get()),
            "rotate_pages": spec,
        }

    law_actions = ttk.Frame(tab_lawyer)
    law_actions.pack(fill=tk.X, pady=(8, 0))
    service_btn = ttk.Button(law_actions, text="电子送达导出")
    service_btn.pack(side=tk.LEFT)
    rename_btn = ttk.Button(law_actions, text="批量编号另存")
    rename_btn.pack(side=tk.LEFT, padx=(6, 0))
    order_btn = ttk.Button(law_actions, text="按案卷顺序排列")
    order_btn.pack(side=tk.LEFT, padx=(6, 0))
    order_names = list(case_orders.keys()) or ["民事起诉材料"]
    if case_order_var.get() not in case_orders and order_names:
        case_order_var.set(order_names[0])
    order_combo = ttk.Combobox(
        law_actions, textvariable=case_order_var, values=order_names, width=14, state="readonly"
    )
    order_combo.pack(side=tk.LEFT, padx=(6, 0))
    for _btn in (
        service_btn,
        rename_btn,
        order_btn,
        redact_preview_btn,
        ocr_setup_btn,
        enhance_scan_btn,
        scan_preview_btn,
        inbox_open_btn,
        inbox_import_btn,
    ):
        extra_busy_buttons.append(_btn)

    law6 = ttk.Frame(tab_lawyer)
    law6.pack(fill=tk.X, pady=(6, 0))
    recipe_save_btn = ttk.Button(law6, text="记住配方")
    recipe_save_btn.pack(side=tk.LEFT)
    recipe_apply_btn = ttk.Button(law6, text="套用配方并处理")
    recipe_apply_btn.pack(side=tk.LEFT, padx=(6, 0))
    recipe_combo = ttk.Combobox(law6, width=16, state="readonly")
    recipe_combo.pack(side=tk.LEFT, padx=(6, 0))
    ttk.Entry(law6, textvariable=recipe_name_var, width=12).pack(side=tk.LEFT, padx=(6, 0))
    ttk.Label(law6, text="新配方名", foreground="#888888").pack(side=tk.LEFT, padx=(4, 0))
    extra_busy_buttons.extend([recipe_save_btn, recipe_apply_btn])

    # ---- 4. 顶部：统一待处理列表（可伸缩，支持直接拖入）----
    file_frame = ttk.LabelFrame(
        main, text="待处理文件（PDF / 图片 / Word·Excel·PPT，可拖入文件夹）", padding=8
    )
    file_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

    # 按钮行先占住底部，避免被右侧预览的高度挤出窗口
    list_bottom = ttk.Frame(file_frame)
    list_bottom.pack(side=tk.BOTTOM, fill=tk.X)

    content_row = ttk.Frame(file_frame)
    content_row.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

    # 拖放高亮边框容器
    drop_border = tk.Frame(content_row, bg="#C8CDD5", padx=2, pady=2)
    drop_border.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

    scan_col = ttk.LabelFrame(content_row, text="翻拍预览", padding=4)
    # 滑杆和按钮先占底部，画布只吃剩下的高度，避免把「清空 / 上移」挤没
    scan_controls = ttk.Frame(scan_col)
    scan_controls.pack(side=tk.BOTTOM, fill=tk.X)
    scan_canvas = tk.Canvas(
        scan_col,
        width=268,
        height=160,
        highlightthickness=1,
        highlightbackground="#C8CDD5",
        bg="#F4F5F7",
        cursor="crosshair",
    )
    scan_canvas.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
    scan_note_var = tk.StringVar(value="")
    scan_effect_lbl = ttk.Label(scan_controls)
    scan_whiten_var = tk.IntVar(value=86)
    scan_lines_var = tk.IntVar(value=80)
    scan_crease_var = tk.IntVar(value=72)
    scan_sharp_var = tk.IntVar(value=40)
    scan_mode_var = tk.StringVar(value="magic")
    scan_mode_label = tk.StringVar(value="智能增强")

    def _scan_scale_at(row: int, col: int, caption: str, variable: tk.IntVar) -> None:
        ttk.Label(scale_grid, text=caption).grid(row=row, column=col, sticky=tk.W)
        ttk.Scale(
            scale_grid,
            from_=0,
            to=100,
            variable=variable,
            command=lambda _v: schedule_scan_effect(),
        ).grid(row=row, column=col + 1, sticky=tk.EW, padx=(2, 6))

    scale_grid = ttk.Frame(scan_controls)
    scale_grid.pack(fill=tk.X, pady=(2, 0))
    scale_grid.columnconfigure(1, weight=1)
    scale_grid.columnconfigure(3, weight=1)
    _scan_scale_at(0, 0, "去格线", scan_lines_var)
    _scan_scale_at(0, 2, "纸面变白", scan_whiten_var)
    _scan_scale_at(1, 0, "去折痕", scan_crease_var)
    _scan_scale_at(1, 2, "锐化", scan_sharp_var)
    mode_row = ttk.Frame(scan_controls)
    mode_row.pack(fill=tk.X, pady=(4, 0))
    ttk.Label(mode_row, text="效果", width=8).pack(side=tk.LEFT)
    scan_mode_box = ttk.Combobox(
        mode_row,
        textvariable=scan_mode_label,
        values=[label for _key, label in SCAN_LOOK_CHOICES],
        width=10,
        state="readonly",
    )
    scan_mode_box.pack(side=tk.LEFT, fill=tk.X, expand=True)
    scan_btn_row = ttk.Frame(scan_controls)
    scan_btn_row.pack(fill=tk.X, pady=(6, 0))
    scan_crop_btn = ttk.Button(scan_btn_row, text="调整裁边")
    scan_crop_btn.pack(side=tk.LEFT)
    scan_left_btn = ttk.Button(scan_btn_row, text="左转", width=4)
    scan_left_btn.pack(side=tk.LEFT, padx=(4, 0))
    scan_right_btn = ttk.Button(scan_btn_row, text="右转", width=4)
    scan_right_btn.pack(side=tk.LEFT, padx=(4, 0))
    scan_go_btn = ttk.Button(scan_btn_row, text="按此整理")
    scan_go_btn.pack(side=tk.RIGHT)
    scan_hide_btn = ttk.Button(scan_btn_row, text="收起", width=4)
    scan_hide_btn.pack(side=tk.RIGHT, padx=(0, 4))
    extra_busy_buttons.extend(
        [scan_crop_btn, scan_left_btn, scan_right_btn, scan_go_btn, scan_hide_btn]
    )

    list_inner = tk.Frame(drop_border)
    list_inner.pack(fill=tk.BOTH, expand=True)

    _list_rows = 4 if layout_info.get("very_compact") else (5 if layout_info.get("compact") else 7)
    listbox = tk.Listbox(
        list_inner,
        selectmode=tk.EXTENDED,
        height=_list_rows,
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
        text="将 PDF / 图片 / Word·Excel·PPT 或文件夹拖到此处\n"
        "全部进入同一列表（带类型标记），在下方页签选择要做的事",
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

    scan_user_quads: dict[
        str,
        tuple[
            tuple[float, float],
            tuple[float, float],
            tuple[float, float],
            tuple[float, float],
        ],
    ] = {}
    scan_turns: dict[str, int] = {}
    scan_view: dict[str, object] = {
        "path": None,
        "image": None,
        "photo": None,
        "effect": None,
        "scale": 1.0,
        "ox": 0,
        "oy": 0,
        "quad": ((0.0, 0.0), (1.0, 0.0), (1.0, 1.0), (0.0, 1.0)),
        "auto": (0.0, 0.0, 1.0, 1.0),
        "drag": None,
        "token": 0,
        "effect_job": None,
        "show": "result",
        "result_image": None,
    }

    def _scan_key(path: Path) -> str:
        try:
            return str(path.resolve())
        except Exception:
            return str(path)

    def _current_scan_mode() -> str:
        label = scan_mode_label.get()
        for key, text in SCAN_LOOK_CHOICES:
            if text == label:
                return key
        return _normalize_scan_mode(scan_mode_var.get())

    def current_scan_tune(path: Optional[Path] = None) -> ScanTune:
        quad = None
        key = ""
        if path is not None:
            key = _scan_key(path)
            if scan_view.get("path") == key:
                quad = _normalize_quad(scan_view.get("quad"))
            elif key in scan_user_quads:
                quad = _normalize_quad(scan_user_quads[key])
        return ScanTune(
            quad=quad,
            whiten=int(scan_whiten_var.get()),
            lines=int(scan_lines_var.get()),
            crease=int(scan_crease_var.get()),
            sharp=int(scan_sharp_var.get()),
            turns=int(scan_turns.get(key, 0)) if path is not None else 0,
        ).clamped()

    def _scan_target() -> Optional[Path]:
        try:
            selected = [files[i] for i in listbox.curselection() if 0 <= i < len(files)]
        except Exception:
            selected = []
        pool = selected or list(files)
        for path in pool:
            kind = path_kind(path)
            if kind in (KIND_IMAGE, KIND_PDF):
                return path
        return None

    def _load_scan_rgb(path: Path, password: str = "") -> Image.Image:
        if path.suffix.lower() in IMAGE_EXTENSIONS:
            rgb = open_user_image(path).convert("RGB")
        else:
            doc = _open_doc(path, password)
            try:
                if doc.page_count < 1:
                    raise ValueError("PDF 没有页面")
                pix = doc[0].get_pixmap(matrix=pymupdf.Matrix(1.35, 1.35), alpha=False)
                rgb = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            finally:
                doc.close()
        rgb.thumbnail((1400, 1400), _PIL_BICUBIC)
        return rgb

    def _scan_quad() -> tuple[
        tuple[float, float],
        tuple[float, float],
        tuple[float, float],
        tuple[float, float],
    ]:
        quad = _normalize_quad(scan_view.get("quad"))
        if quad is None:
            return ((0.0, 0.0), (1.0, 0.0), (1.0, 1.0), (0.0, 1.0))
        return quad

    def _scan_layout() -> Optional[tuple[float, float, float, float, float]]:
        image = scan_view.get("image")
        if not isinstance(image, Image.Image):
            return None
        cw = max(1, int(scan_canvas.winfo_width() or scan_canvas.cget("width")))
        ch = max(1, int(scan_canvas.winfo_height() or scan_canvas.cget("height")))
        iw, ih = image.size
        scale = min((cw - 16) / max(iw, 1), (ch - 16) / max(ih, 1))
        scale = max(0.01, scale)
        dw, dh = max(1.0, iw * scale), max(1.0, ih * scale)
        ox = (cw - dw) / 2
        oy = (ch - dh) / 2
        scan_view["scale"] = scale
        scan_view["ox"] = ox
        scan_view["oy"] = oy
        return scale, ox, oy, dw, dh

    def _quad_screen(
        quad: tuple[tuple[float, float], ...],
    ) -> list[tuple[float, float]]:
        fit = scan_view.get("fit")
        if isinstance(fit, tuple) and len(fit) == 4:
            ox, oy, dw, dh = fit
            return [(ox + x * dw, oy + y * dh) for x, y in quad]
        layout = _scan_layout()
        if layout is None:
            return []
        _scale, ox, oy, dw, dh = layout
        return [(ox + x * dw, oy + y * dh) for x, y in quad]

    def _draw_scan_crop() -> None:
        image = scan_view.get("image")
        if not isinstance(image, Image.Image):
            scan_canvas.delete("all")
            scan_canvas.create_text(
                134,
                int(scan_canvas.cget("height")) // 2,
                text="选中列表里的图片\n或扫描 PDF",
                fill="#888888",
                justify=tk.CENTER,
            )
            return
        layout = _scan_layout()
        if layout is None:
            return
        _scale, ox, oy, dw, dh = layout
        shown = image.resize((max(1, int(dw)), max(1, int(dh))), _PIL_BILINEAR)
        from PIL import ImageTk

        photo = ImageTk.PhotoImage(shown)
        scan_view["photo"] = photo
        scan_canvas.delete("all")
        scan_canvas.create_image(ox, oy, image=photo, anchor=tk.NW, tags="scanphoto")
        scan_view["fit"] = (ox, oy, dw, dh)
        _draw_scan_overlay()

    def _draw_scan_overlay() -> None:
        fit = scan_view.get("fit")
        if not isinstance(fit, tuple) or len(fit) != 4:
            _draw_scan_crop()
            return
        ox, oy, dw, dh = fit
        scan_canvas.delete("overlay")
        screen = [
            (ox + x * dw, oy + y * dh) for x, y in _scan_quad()
        ]
        if len(screen) != 4:
            return
        flat: list[float] = []
        for px, py in screen:
            flat.extend((px, py))
        scan_canvas.create_polygon(
            *flat, outline="white", fill="", width=4, tags="overlay"
        )
        scan_canvas.create_polygon(
            *flat, outline="#DC2626", fill="", width=2, tags="overlay"
        )
        for index, (px, py) in enumerate(screen):
            nxt = screen[(index + 1) % 4]
            mx, my = (px + nxt[0]) / 2, (py + nxt[1]) / 2
            scan_canvas.create_oval(
                mx - 4, my - 4, mx + 4, my + 4, fill="white", outline="#DC2626", tags="overlay"
            )
            scan_canvas.create_oval(
                px - 6, py - 6, px + 6, py + 6, fill="#DC2626", outline="white", tags="overlay"
            )

    def _hit_scan_quad(x: float, y: float) -> Optional[tuple[str, int]]:
        screen = _quad_screen(_scan_quad())
        if len(screen) != 4:
            return None
        for index, (px, py) in enumerate(screen):
            if math.hypot(x - px, y - py) <= 12:
                return ("corner", index)
        for index, (px, py) in enumerate(screen):
            nxt = screen[(index + 1) % 4]
            mx, my = (px + nxt[0]) / 2, (py + nxt[1]) / 2
            if math.hypot(x - mx, y - my) <= 10:
                return ("edge", index)
        if _point_in_quad(x, y, screen):
            return ("move", 0)
        return None

    def _shift_quad(
        quad: tuple[tuple[float, float], ...],
        indexes: tuple[int, ...],
        dx: float,
        dy: float,
    ) -> tuple[tuple[float, float], tuple[float, float], tuple[float, float], tuple[float, float]]:
        limited_x = dx
        limited_y = dy
        for index in indexes:
            x, y = quad[index]
            if limited_x > 0:
                limited_x = min(limited_x, 1.0 - x)
            else:
                limited_x = max(limited_x, -x)
            if limited_y > 0:
                limited_y = min(limited_y, 1.0 - y)
            else:
                limited_y = max(limited_y, -y)
        moved = [list(point) for point in quad]
        for index in indexes:
            moved[index][0] += limited_x
            moved[index][1] += limited_y
        return (
            (moved[0][0], moved[0][1]),
            (moved[1][0], moved[1][1]),
            (moved[2][0], moved[2][1]),
            (moved[3][0], moved[3][1]),
        )

    def _on_scan_press(event) -> None:
        if scan_view.get("show") != "crop":
            return
        hit = _hit_scan_quad(event.x, event.y)
        if hit is None:
            return
        scan_view["drag"] = (hit[0], hit[1], event.x, event.y, _scan_quad())

    def _on_scan_drag(event) -> None:
        drag = scan_view.get("drag")
        image = scan_view.get("image")
        if not isinstance(drag, tuple) or len(drag) != 5 or not isinstance(image, Image.Image):
            return
        kind, index, x0, y0, origin = drag
        fit = scan_view.get("fit")
        if not isinstance(fit, tuple) or len(fit) != 4 or not isinstance(origin, tuple):
            return
        _ox, _oy, dw, dh = fit
        dx = (event.x - x0) / max(dw, 1)
        dy = (event.y - y0) / max(dh, 1)
        if kind == "move":
            moved = _shift_quad(origin, (0, 1, 2, 3), dx, dy)
        elif kind == "edge":
            moved = _shift_quad(origin, (int(index), (int(index) + 1) % 4), dx, dy)
        else:
            moved = _shift_quad(origin, (int(index),), dx, dy)
        if _normalize_quad(moved) is None:
            return
        scan_view["quad"] = moved
        _draw_scan_overlay()

    def _quad_changed(a: object, b: object) -> bool:
        left = _normalize_quad(a)
        right = _normalize_quad(b)
        if left is None or right is None:
            return left != right
        return any(
            abs(p[axis] - q[axis]) > 0.008 for p, q in zip(left, right) for axis in (0, 1)
        )

    def _on_scan_release(_event=None) -> None:
        if not scan_view.get("drag"):
            return
        scan_view["drag"] = None
        key = scan_view.get("path")
        quad = _normalize_quad(scan_view.get("quad"))
        auto = scan_view.get("auto")
        if isinstance(key, str) and quad is not None:
            if _quad_changed(quad, auto):
                scan_user_quads[key] = quad
            elif key in scan_user_quads:
                scan_user_quads.pop(key, None)

    def _fit_on_scan_canvas(image: Image.Image):
        from PIL import ImageTk

        cw = max(1, int(scan_canvas.winfo_width() or scan_canvas.cget("width")))
        ch = max(1, int(scan_canvas.winfo_height() or scan_canvas.cget("height")))
        iw, ih = image.size
        scale = min((cw - 12) / max(iw, 1), (ch - 12) / max(ih, 1))
        scale = max(0.01, scale)
        dw, dh = max(1, int(iw * scale)), max(1, int(ih * scale))
        shown = image.resize((dw, dh), _PIL_BILINEAR)
        photo = ImageTk.PhotoImage(shown)
        scan_view["photo"] = photo
        scan_canvas.delete("all")
        scan_canvas.create_image((cw - dw) // 2, (ch - dh) // 2, image=photo, anchor=tk.NW)
        return dw, dh, (cw - dw) // 2, (ch - dh) // 2, scale

    def _draw_scan_result() -> None:
        image = scan_view.get("result_image")
        if not isinstance(image, Image.Image):
            scan_canvas.delete("all")
            scan_canvas.create_text(
                134,
                int(scan_canvas.cget("height")) // 2,
                text="正在生成整理结果…",
                fill="#888888",
            )
            return
        _fit_on_scan_canvas(image)

    def schedule_scan_effect() -> None:
        job = scan_view.get("effect_job")
        if job:
            try:
                root.after_cancel(job)  # type: ignore[arg-type]
            except Exception:
                pass
        scan_view["effect_job"] = root.after(220, _run_scan_effect)

    def _run_scan_effect() -> None:
        image = scan_view.get("image")
        if not isinstance(image, Image.Image):
            scan_effect_lbl.configure(image="", text="整理效果会显示在这里")
            return
        token = int(scan_view.get("token") or 0) + 1
        scan_view["token"] = token
        tune = ScanTune(
            quad=_normalize_quad(scan_view.get("quad")),
            whiten=int(scan_whiten_var.get()),
            lines=int(scan_lines_var.get()),
            crease=int(scan_crease_var.get()),
            sharp=int(scan_sharp_var.get()),
            turns=0,
        ).clamped()
        mode = _current_scan_mode()
        scan_mode_var.set(mode)
        sample = image.copy()

        def work() -> None:
            try:
                sample.thumbnail((720, 720), _PIL_BILINEAR)
                out, notes = prepare_phone_scan_image(sample, mode, tune)
            except Exception as exc:
                def fail() -> None:
                    if scan_view.get("token") == token:
                        scan_note_var.set(f"预览失败：{exc}")
                root.after(0, fail)
                return

            def apply() -> None:
                if scan_view.get("token") != token:
                    return
                scan_view["result_image"] = out
                scan_view["effect_notes"] = notes
                if scan_view.get("show") == "crop":
                    return
                _draw_scan_result()
                hint = "、".join(notes[:4])
                scan_note_var.set("这是整理结果。要改纸边点「调整裁边」。 " + hint)

            root.after(0, apply)

        threading.Thread(target=work, daemon=True).start()

    def _auto_scan_quad(rgb: Image.Image) -> tuple[
        tuple[float, float],
        tuple[float, float],
        tuple[float, float],
        tuple[float, float],
    ]:
        detected = None
        try:
            detected = _detect_document_quad(rgb)
        except Exception:
            detected = None
        if detected:
            quad = _normalize_quad(_quad_to_fractions(detected, rgb.size))
            if quad is not None:
                return quad
        try:
            box = _paper_color_bbox(rgb)
        except Exception:
            box = None
        frac = _box_to_fractions(box, rgb.size) if box else (0.0, 0.0, 1.0, 1.0)
        return _rect_to_quad(frac)

    def update_scan_preview(*_args) -> None:
        if not layout_state.get("scan_open"):
            return
        path = _scan_target()
        if path is None:
            scan_view["path"] = None
            scan_view["image"] = None
            scan_view["token"] = int(scan_view.get("token") or 0) + 1
            scan_view["result_image"] = None
            _draw_scan_crop()
            scan_note_var.set("选中图片或扫描 PDF，这里直接看整理结果。")
            return
        key = _scan_key(path)
        if scan_view.get("path") == key and isinstance(scan_view.get("image"), Image.Image):
            if scan_view.get("show") == "crop":
                _draw_scan_crop()
            else:
                _draw_scan_result()
            return
        token = int(scan_view.get("token") or 0) + 1
        scan_view["token"] = token
        scan_note_var.set(f"正在读取 {path.name} …")
        password = open_password_var.get()
        turns = int(scan_turns.get(key, 0))

        def work() -> None:
            try:
                rgb = _rotate_quarters(_load_scan_rgb(path, password), turns)
                auto = _auto_scan_quad(rgb)
            except Exception as exc:
                def fail() -> None:
                    if scan_view.get("token") == token:
                        scan_note_var.set(f"无法预览：{exc}")
                root.after(0, fail)
                return

            def apply() -> None:
                if scan_view.get("token") != token:
                    return
                saved = _normalize_quad(scan_user_quads.get(key))
                scan_view["path"] = key
                scan_view["image"] = rgb
                scan_view["auto"] = auto
                scan_view["quad"] = saved or auto
                scan_view["result_image"] = None
                if scan_view.get("show") == "crop":
                    _draw_scan_crop()
                else:
                    _draw_scan_result()
                schedule_scan_effect()

            root.after(0, apply)

        threading.Thread(target=work, daemon=True).start()

    scan_hold: dict[str, object] = {"pinned": False, "dismissed": None}

    def _selection_paths() -> list[Path]:
        try:
            return [files[i] for i in listbox.curselection() if 0 <= i < len(files)]
        except Exception:
            return []

    def _selection_key() -> tuple[str, ...]:
        return tuple(_scan_key(p) for p in _selection_paths())

    def fit_scan_canvas() -> None:
        if not layout_state.get("scan_open"):
            return
        try:
            if not isinstance(scan_view.get("image"), Image.Image):
                _draw_scan_crop()
            elif scan_view.get("show") == "crop":
                _draw_scan_crop()
            else:
                _draw_scan_result()
        except Exception:
            pass

    _layout_api["fit_scan"] = fit_scan_canvas

    def set_scan_panel(show: bool) -> None:
        show = bool(show)
        mapped = bool(scan_col.winfo_ismapped())
        layout_state["scan_open"] = show
        try:
            scan_preview_btn.configure(text="收起预览" if show else "看翻拍效果")
        except Exception:
            pass
        if show and not mapped:
            scan_col.pack(side=tk.RIGHT, fill=tk.Y, padx=(8, 0))
        elif not show and mapped:
            scan_col.pack_forget()
        if show != mapped:
            refresh_adaptive_layout()
            root.after_idle(fit_scan_canvas)
        if show:
            update_scan_preview()

    def sync_scan_panel(_event=None, *, force: str | None = None) -> None:
        """翻拍预览只在整理翻拍件时出现。force 为 open / close 时来自按钮。"""
        if force == "open":
            scan_hold["pinned"] = True
            scan_hold["dismissed"] = None
            set_scan_panel(True)
            return
        if force == "close":
            scan_hold["pinned"] = False
            scan_hold["dismissed"] = _selection_key()
            set_scan_panel(False)
            return
        if scan_hold.get("pinned"):
            set_scan_panel(True)
            return
        selected = _selection_paths()
        if not selected:
            if not layout_state.get("scan_open"):
                return
            has_image = any(path_kind(p) == KIND_IMAGE for p in files)
            if has_image:
                update_scan_preview()
            else:
                set_scan_panel(False)
            return
        if any(path_kind(p) == KIND_IMAGE for p in selected):
            if scan_hold.get("dismissed") == _selection_key():
                return
            scan_hold["dismissed"] = None
            set_scan_panel(True)
            return
        set_scan_panel(False)

    def toggle_scan_from_intake() -> None:
        if layout_state.get("scan_open"):
            sync_scan_panel(force="close")
        else:
            sync_scan_panel(force="open")

    def reset_scan_crop() -> None:
        key = scan_view.get("path")
        auto = _normalize_quad(scan_view.get("auto"))
        if isinstance(key, str):
            scan_user_quads.pop(key, None)
        if auto is not None:
            scan_view["quad"] = auto
            if scan_view.get("show") == "crop":
                _draw_scan_crop()
            schedule_scan_effect()

    def toggle_scan_crop() -> None:
        scan_view["show"] = "crop" if scan_view.get("show") != "crop" else "result"
        if scan_view.get("show") == "crop":
            scan_crop_btn.configure(text="看效果")
            _draw_scan_crop()
            scan_note_var.set("拖红点贴住纸的四角。拖白点移动整条边，拖框内整体移动。")
        else:
            scan_crop_btn.configure(text="调整裁边")
            schedule_scan_effect()
            _draw_scan_result()

    def rotate_scan(delta: int) -> None:
        key = scan_view.get("path")
        if not isinstance(key, str):
            return
        scan_turns[key] = (int(scan_turns.get(key, 0)) + int(delta)) % 4
        scan_user_quads.pop(key, None)
        scan_view["path"] = None
        scan_view["image"] = None
        update_scan_preview()

    def _on_scan_mode(_event=None) -> None:
        scan_mode_var.set(_current_scan_mode())
        schedule_scan_effect()

    scan_canvas.bind("<ButtonPress-1>", _on_scan_press)
    scan_canvas.bind("<B1-Motion>", _on_scan_drag)
    scan_canvas.bind("<ButtonRelease-1>", _on_scan_release)
    def _on_scan_canvas_configure(_event=None) -> None:
        if scan_view.get("drag"):
            return
        if scan_view.get("show") == "crop":
            _draw_scan_crop()
        else:
            _draw_scan_result()

    scan_canvas.bind("<Configure>", _on_scan_canvas_configure)
    scan_crop_btn.configure(command=toggle_scan_crop)
    scan_left_btn.configure(command=lambda: rotate_scan(-1))
    scan_right_btn.configure(command=lambda: rotate_scan(1))
    scan_mode_box.bind("<<ComboboxSelected>>", _on_scan_mode)

    btn_row = ttk.Frame(list_bottom)
    btn_row.pack(fill=tk.X, pady=(8, 0))

    count_var = tk.StringVar(value="共 0 个文件")

    def log_line(text: str) -> None:
        show_log_panel()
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
                bits.append(f"{n_doc} 个办公文档")
            convert_summary_var.set(
                "上方列表待转换：" + "、".join(bits) + "（与 PDF 在同一列表）"
            )
        else:
            convert_summary_var.set(
                "上方列表中暂无图片或办公文档（可点「添加图片/文档…」）"
            )
        try:
            refresh_office_engine_tip()
        except Exception:
            pass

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
            kind_badge = kind_badge_for(f)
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
                bits.append(f"{n_doc} 个文档")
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
            sync_scan_panel()
        except Exception:
            pass
        try:
            refresh_security_warning()
        except Exception:
            pass
        update_primary_action()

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
                    "若确认可明文分享，请在「压缩与安全」里改回「移除密码与权限限制」。"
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
        if tab == "ai":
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
                "当前在「图片 / 办公文档」页。请先切到压缩/整理/合并/办案页，或只用本页转换按钮。",
            )
            return
        if tab == "ai":
            messagebox.showinfo(
                APP_NAME,
                "当前在「AI 助手」页。请填写需求后点底部「询问助手」。",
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
            messagebox.showinfo(APP_NAME, "该文件夹下没有找到 PDF / 图片 / 办公文档。")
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

    def snapshot_recipe() -> dict:
        return {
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
            "case_no": case_no_var.get(),
            "party": party_var.get(),
            "page_start": page_start_var.get(),
            "binding_mm": binding_mm_var.get(),
            "footer_even": footer_even_var.get(),
            "watermark_enable": bool(watermark_enable_var.get()),
            "watermark": watermark_var.get(),
            "edge_enable": bool(edge_enable_var.get()),
            "edge_text": edge_text_var.get(),
            "ocr": bool(ocr_var.get()),
            "redact": bool(redact_var.get()),
            "redact_id": bool(redact_id_var.get()),
            "redact_phone": bool(redact_phone_var.get()),
            "redact_bank": bool(redact_bank_var.get()),
            "redact_keywords": redact_keywords_var.get(),
            "deskew": bool(deskew_var.get()),
            "crop": bool(crop_var.get()),
            "rotate_pages": rotate_pages_var.get(),
            "report": bool(report_var.get()),
            "case_folder": bool(case_folder_var.get()),
            "selected_only": bool(selected_only_var.get()),
            "redact_preview": bool(redact_preview_var.get()),
        }

    def apply_recipe(data: dict) -> None:
        preset = str(data.get("preset") or "balanced")
        if preset in preset_keys:
            preset_combo.current(preset_keys.index(preset))
            on_preset_selected()
        if data.get("mode") in ("smart", "rebuild", "security"):
            mode_var.set(str(data["mode"]))
        for var, key, cast in (
            (quality_var, "quality", int),
            (dpi_var, "dpi", int),
        ):
            if key in data:
                try:
                    var.set(cast(data[key]))
                except Exception:
                    pass
        gray_var.set(bool(data.get("grayscale", gray_var.get())))
        meta_var.set(bool(data.get("remove_metadata", meta_var.get())))
        security = str(data.get("security") or security_var.get())
        if security in (SECURITY_REMOVE, SECURITY_KEEP, SECURITY_SET):
            set_security_policy(security)
        target_enable_var.set(bool(data.get("target_enable", False)))
        target_mb_var.set(str(data.get("target_mb", "")))
        overwrite_var.set(bool(data.get("overwrite", False)))
        backup_var.set(bool(data.get("backup", True)))
        remove_blank_var.set(bool(data.get("remove_blank", False)))
        rotate_var.set(str(data.get("rotate", "0")))
        rotate_display_var.set(rotate_value_to_label.get(rotate_var.get(), "不旋转"))
        header_enable_var.set(bool(data.get("header_enable", False)))
        header_var.set(str(data.get("header", "")))
        footer_var.set(str(data.get("footer", "")))
        page_num_style_var.set(str(data.get("page_num_style", "none")))
        for key, lab, _tmpl in PAGE_NUM_STYLES:
            if key == page_num_style_var.get():
                page_num_display_var.set(lab)
                break
        on_page_num_selected()
        sync_header_ui()
        apply_tools_with_compress_var.set(bool(data.get("apply_tools_with_compress", False)))
        case_no_var.set(str(data.get("case_no", "")))
        party_var.set(str(data.get("party", "")))
        page_start_var.set(str(data.get("page_start", "1")))
        binding_mm_var.set(str(data.get("binding_mm", "0")))
        footer_even_var.set(str(data.get("footer_even", "")))
        watermark_enable_var.set(bool(data.get("watermark_enable", False)))
        watermark_var.set(str(data.get("watermark", watermark_var.get())))
        edge_enable_var.set(bool(data.get("edge_enable", False)))
        edge_text_var.set(str(data.get("edge_text", edge_text_var.get())))
        ocr_var.set(bool(data.get("ocr", False)))
        redact_var.set(bool(data.get("redact", False)))
        redact_id_var.set(bool(data.get("redact_id", True)))
        redact_phone_var.set(bool(data.get("redact_phone", True)))
        redact_bank_var.set(bool(data.get("redact_bank", False)))
        redact_keywords_var.set(str(data.get("redact_keywords", "")))
        deskew_var.set(bool(data.get("deskew", False)))
        crop_var.set(bool(data.get("crop", False)))
        rotate_pages_var.set(str(data.get("rotate_pages", "")))
        report_var.set(bool(data.get("report", True)))
        case_folder_var.set(bool(data.get("case_folder", case_folder_var.get())))
        selected_only_var.set(bool(data.get("selected_only", False)))
        redact_preview_var.set(bool(data.get("redact_preview", True)))
        update_primary_action()

    def refresh_recipe_combo() -> None:
        names = list(recipes.keys())
        recipe_combo.configure(values=names)
        if names and recipe_combo.get() not in names:
            recipe_combo.set(names[0])

    def persist_prefs() -> None:
        """只持久化习惯类设置；案件字段与危险开关由 save_prefs 统一剔除。"""
        out = get_selected_out_dir()
        save_prefs(
            {
                # 压缩 / 输出习惯
                "preset": preset_key_var.get(),
                "mode": mode_var.get(),
                "quality": int(quality_var.get() or 72),
                "dpi": int(dpi_var.get() or 150),
                "grayscale": bool(gray_var.get()),
                "remove_metadata": bool(meta_var.get()),
                "target_enable": bool(target_enable_var.get()),
                "target_mb": target_mb_var.get(),
                "backup": bool(backup_var.get()),
                "rotate": rotate_var.get(),
                "page_num_style": page_num_style_var.get(),
                "split_every": split_every_var.get(),
                "out_dir": str(out) if out else "",
                "recent_dirs": list(recent_dirs),
                "page_start": page_start_var.get(),
                "binding_mm": binding_mm_var.get(),
                "edge_text": edge_text_var.get(),
                "ocr": bool(ocr_var.get()),
                "redact_id": bool(redact_id_var.get()),
                "redact_phone": bool(redact_phone_var.get()),
                "redact_bank": bool(redact_bank_var.get()),
                "deskew": bool(deskew_var.get()),
                "crop": bool(crop_var.get()),
                "report": bool(report_var.get()),
                "name_template": name_template_var.get(),
                "merge_toc": bool(merge_toc_var.get()),
                "merge_outline": bool(merge_outline_var.get()),
                "image_layout": image_layout_var.get(),
                "split_long": bool(split_long_var.get()),
                "case_order": case_order_var.get(),
                "case_orders": dict(case_orders),
                "case_folder": bool(case_folder_var.get()),
                "selected_only": bool(selected_only_var.get()),
                "redact_preview": bool(redact_preview_var.get()),
                "size_targets": size_targets_for_prefs(size_targets),
                "split_templates": {
                    key: value
                    for key, value in split_templates.items()
                    if DOCKET_SPLIT_TEMPLATES.get(key) != value
                },
                # 配方仅主动套用；落盘前会剔除案件字段/密码
                "recipes": dict(recipes),
            }
        )

    # 处理类按钮：未授权或到期后禁用；浏览/添加文件仍可用
    process_buttons: list = []

    def apply_license_controls() -> None:
        st = refresh_license_state()
        if st.status == "active":
            license_banner_lbl.configure(foreground="#047857")
            license_btn.configure(text="授权信息")
        elif st.status == "expired":
            license_banner_lbl.configure(foreground="#B45309")
            license_btn.configure(text="续期激活")
        else:
            license_banner_lbl.configure(foreground="#B45309")
            license_btn.configure(text="激活授权")
        if busy.get():
            return
        proc_state = tk.NORMAL if st.can_process else tk.DISABLED
        for btn in process_buttons:
            try:
                btn.configure(state=proc_state)
            except Exception:
                pass

    def ensure_can_process(action: str = "处理") -> bool:
        st = refresh_license_state()
        if st.can_process:
            return True
        tip = st.message or st.banner
        go = messagebox.askyesno(
            APP_NAME,
            f"当前无法{action}。\n\n{tip}\n\n是否打开激活窗口？",
            parent=root,
        )
        if go:
            show_license_dialog()
        return False

    def show_license_dialog(force: bool = False) -> None:
        """激活 / 查看授权。force=True 时用于首次启动引导。"""
        dlg = tk.Toplevel(root)
        dlg.title("授权激活 — 一人一码")
        dlg.transient(root)
        dlg.grab_set()
        dlg.minsize(460, 320)
        body = ttk.Frame(dlg, padding=14)
        body.pack(fill=tk.BOTH, expand=True)

        st0 = refresh_license_state()
        ttk.Label(
            body,
            text="本软件限瀛桂律所内部使用。每人一枚注册码，激活后绑定本机；"
            f"默认试用至 {LICENSE_DEFAULT_EXPIRY}。到期后仍可浏览，不可压缩/处理。",
            wraplength=420,
        ).pack(anchor=tk.W)

        mid_var = tk.StringVar(value=get_machine_id())
        name_var = tk.StringVar(value=st0.user_name or "")
        code_var = tk.StringVar(value="")
        status_line = tk.StringVar(value=st0.banner)

        form = ttk.Frame(body)
        form.pack(fill=tk.X, pady=(12, 0))
        ttk.Label(form, text="本机编号").grid(row=0, column=0, sticky=tk.W, pady=4)
        mid_entry = ttk.Entry(form, textvariable=mid_var, width=36, state="readonly")
        mid_entry.grid(row=0, column=1, sticky=tk.W, padx=(8, 0), pady=4)

        def copy_machine_id() -> None:
            try:
                root.clipboard_clear()
                root.clipboard_append(mid_var.get())
                messagebox.showinfo(APP_NAME, "本机编号已复制。", parent=dlg)
            except Exception as exc:
                messagebox.showerror(APP_NAME, str(exc), parent=dlg)

        ttk.Button(form, text="复制", width=6, command=copy_machine_id).grid(
            row=0, column=2, padx=(6, 0)
        )
        ttk.Label(form, text="使用人").grid(row=1, column=0, sticky=tk.W, pady=4)
        ttk.Entry(form, textvariable=name_var, width=36).grid(
            row=1, column=1, columnspan=2, sticky=tk.W, padx=(8, 0), pady=4
        )
        ttk.Label(form, text="注册码").grid(row=2, column=0, sticky=tk.W, pady=4)
        ttk.Entry(form, textvariable=code_var, width=36).grid(
            row=2, column=1, columnspan=2, sticky=tk.W, padx=(8, 0), pady=4
        )
        ttk.Label(
            body,
            textvariable=status_line,
            foreground="#B45309",
            wraplength=420,
        ).pack(anchor=tk.W, pady=(10, 0))

        btn_row = ttk.Frame(body)
        btn_row.pack(fill=tk.X, pady=(14, 0))

        def do_activate() -> None:
            try:
                st = activate_license(code_var.get(), name_var.get())
            except ValueError as exc:
                messagebox.showerror(APP_NAME, str(exc), parent=dlg)
                return
            except Exception as exc:
                messagebox.showerror(APP_NAME, f"激活失败：{exc}", parent=dlg)
                return
            refresh_license_state()
            apply_license_controls()
            update_primary_action()
            status_line.set(st.banner)
            if st.can_process:
                messagebox.showinfo(
                    APP_NAME,
                    f"激活成功。\n用户：{st.user_name or st.user_id}\n"
                    f"有效期至：{st.expiry}\n已绑定本机。",
                    parent=dlg,
                )
                dlg.destroy()
                reinstall_macos_dnd()
            elif st.status == "expired":
                messagebox.showwarning(
                    APP_NAME,
                    f"注册码有效但已到期（{st.expiry}）。\n可浏览，不可处理。请联系管理员续期。",
                    parent=dlg,
                )
            else:
                messagebox.showwarning(APP_NAME, st.message or st.banner, parent=dlg)

        def do_close() -> None:
            refresh_license_state()
            apply_license_controls()
            dlg.destroy()
            reinstall_macos_dnd()

        ttk.Button(btn_row, text="激活并绑定本机", command=do_activate).pack(
            side=tk.RIGHT
        )
        close_txt = "稍后浏览" if force and not st0.can_process else "关闭"
        ttk.Button(btn_row, text=close_txt, command=do_close).pack(
            side=tk.RIGHT, padx=(0, 8)
        )
        dlg.protocol("WM_DELETE_WINDOW", do_close)
        try:
            dlg.wait_visibility()
            dlg.focus_force()
        except Exception:
            pass

    def set_busy(flag: bool) -> None:
        busy.set(flag)
        if flag:
            show_log_panel()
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
        for btn in extra_busy_buttons:
            try:
                btn.configure(state=state)
            except Exception:
                pass
        try:
            license_btn.configure(state=tk.NORMAL)
        except Exception:
            pass
        if not flag:
            refresh_result_btn_state()
            apply_license_controls()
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

    def selected_pdfs_or_all() -> list[Path]:
        pdfs = iter_pdfs()
        if not selected_only_var.get():
            return pdfs
        chosen: list[Path] = []
        for index in listbox.curselection():
            if 0 <= index < len(files) and path_kind(files[index]) == KIND_PDF:
                chosen.append(files[index])
        # 勾选了「仅处理选中项」却未选中时，绝不回退成全部，避免误伤
        return chosen

    def resolve_effective_out_dir() -> Optional[Path]:
        base = get_selected_out_dir()
        if not case_folder_var.get():
            return base
        fallback = files[0].parent if files else Path.cwd()
        return case_output_folder(
            base,
            case_no_var.get(),
            party_var.get(),
            fallback_parent=fallback,
        )

    def show_redact_preview_dialog(paths: list[Path], options: CompressOptions) -> bool:
        """预览脱敏命中；返回是否继续。"""
        dlg = tk.Toplevel(root)
        dlg.title("脱敏预览")
        dlg.transient(root)
        dlg.grab_set()
        dlg.minsize(520, 420)
        ttk.Label(
            dlg,
            text="以下为即将涂黑的命中。涂黑写入新文件后不可还原。扫描件预览会临时 OCR，稍等片刻。",
            wraplength=480,
        ).pack(anchor=tk.W, padx=14, pady=(12, 6))
        list_box = tk.Listbox(dlg, height=16)
        list_box.pack(fill=tk.BOTH, expand=True, padx=14)
        warn_var = tk.StringVar(value="正在识别，请稍候…")
        ttk.Label(dlg, textvariable=warn_var, foreground="#B45309", wraplength=480).pack(
            anchor=tk.W, padx=14, pady=(4, 0)
        )
        row = ttk.Frame(dlg)
        row.pack(fill=tk.X, padx=14, pady=12)
        result = {"ok": False, "total_hits": 0, "scan_warn": False}
        btn_cancel = ttk.Button(row, text="取消", command=dlg.destroy)
        btn_cancel.pack(side=tk.LEFT)
        btn_ok = ttk.Button(row, text="确认涂黑", state=tk.DISABLED)
        btn_ok.pack(side=tk.RIGHT)
        btn_ocr = ttk.Button(row, text="勾选 OCR 并继续", state=tk.DISABLED)
        dlg.update_idletasks()

        def accept() -> None:
            if result["total_hits"] == 0 and not messagebox.askyesno(
                APP_NAME, "没有发现可涂黑内容，仍要继续处理吗？", parent=dlg
            ):
                return
            result["ok"] = True
            dlg.destroy()

        def enable_ocr_and_ok() -> None:
            ocr_var.set(True)
            on_ocr_toggled()
            if ocr_var.get():
                result["ok"] = True
                dlg.destroy()

        def fill_preview() -> None:
            total_hits = 0
            scan_warn = False
            try:
                root.config(cursor="watch")
                dlg.config(cursor="watch")
            except Exception:
                pass
            for pdf in paths[:8]:
                list_box.insert(tk.END, f"—— {pdf.name}（识别中…）——")
                list_box.see(tk.END)
                dlg.update_idletasks()
                idx = list_box.size() - 1
                try:
                    lines, hits, maybe_scan = preview_redact_hits(
                        pdf, options, open_password_var.get()
                    )
                except Exception as exc:
                    list_box.delete(idx)
                    list_box.insert(tk.END, f"{pdf.name}　无法预览：{exc}")
                    continue
                total_hits += hits
                scan_warn = scan_warn or maybe_scan
                list_box.delete(idx)
                list_box.insert(tk.END, f"—— {pdf.name}（{hits} 处）——")
                if not lines:
                    list_box.insert(tk.END, "　（未发现可涂黑文字）")
                else:
                    for line in lines:
                        list_box.insert(tk.END, "　" + line)
            if len(paths) > 8:
                list_box.insert(tk.END, f"……另有 {len(paths) - 8} 个文件未展开预览")
            tips = []
            if total_hits == 0:
                tips.append("当前未发现命中。涂姓名请确认「额外词」已填写。")
            if scan_warn and not options.ocr:
                tips.append("部分文件像扫描件且几乎无文字命中，建议先勾选 OCR 再脱敏。")
            warn_var.set(" ".join(tips) if tips else f"共 {total_hits} 处命中。")
            result["total_hits"] = total_hits
            result["scan_warn"] = scan_warn
            btn_ok.configure(state=tk.NORMAL, command=accept)
            if scan_warn and not options.ocr:
                btn_ocr.configure(state=tk.NORMAL, command=enable_ocr_and_ok)
                btn_ocr.pack(side=tk.RIGHT, padx=(8, 0))
            try:
                root.config(cursor="")
                dlg.config(cursor="")
            except Exception:
                pass

        # 稍延后执行，让「识别中」先画出来
        dlg.after(80, fill_preview)
        dlg.wait_window()
        return bool(result["ok"])

    def start_compress(
        *,
        force_page_tools: Optional[bool] = None,
        confirmed: bool = False,
        output_template: str = "",
    ) -> None:
        """压缩/安全处理。默认不带整理页选项；force_page_tools 或勾选「同时应用」时才带上。"""
        nonlocal last_output_dir
        if busy.get():
            return
        if not ensure_can_process("压缩/处理"):
            return
        work_list = selected_pdfs_or_all()
        if not work_list:
            tip = "请先在上方列表添加 PDF。"
            if selected_only_var.get():
                tip = "「仅处理选中项」已勾选，但当前没有选中的 PDF。"
            messagebox.showinfo(APP_NAME, tip)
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

        try:
            lawyer_opts = lawyer_option_kwargs()
        except ValueError as exc:
            messagebox.showerror(APP_NAME, str(exc))
            return

        if not confirmed:
            if overwrite_var.get():
                backup_tip = (
                    "覆盖前会先生成 .bak 备份。"
                    if backup_var.get()
                    else "未勾选备份，原文件会被替换。"
                )
                if not messagebox.askyesno(
                    APP_NAME,
                    "即将覆盖原文件。\n" + backup_tip + "\n确定继续？",
                ):
                    return
            if security == SECURITY_REMOVE and list_has_sensitive_pdfs():
                if not messagebox.askyesno(
                    APP_NAME,
                    "列表里有加密或限制权限的 PDF，当前会去掉密码后再输出。\n"
                    "只有确认可以明文传阅时才继续。",
                ):
                    return
            if lawyer_opts.get("redact"):
                preview_opts = CompressOptions(
                    password=open_password_var.get(),
                    redact=True,
                    redact_id=bool(lawyer_opts.get("redact_id", True)),
                    redact_phone=bool(lawyer_opts.get("redact_phone", True)),
                    redact_bank=bool(lawyer_opts.get("redact_bank", False)),
                    redact_keywords=str(lawyer_opts.get("redact_keywords") or ""),
                    ocr=bool(lawyer_opts.get("ocr", False)),
                )
                if redact_preview_var.get():
                    if not show_redact_preview_dialog(work_list, preview_opts):
                        return
                    # 预览里可能勾选了 OCR
                    try:
                        lawyer_opts = lawyer_option_kwargs()
                    except ValueError as exc:
                        messagebox.showerror(APP_NAME, str(exc))
                        return
                elif not messagebox.askyesno(
                    APP_NAME,
                    "脱敏涂黑写进新文件后不能还原。\n"
                    "未勾选「覆盖原文件」时，原件仍会保留。确定涂黑？",
                ):
                    return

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
            **lawyer_opts,
        )
        out_dir = resolve_effective_out_dir()
        if case_folder_var.get() and out_dir is not None:
            log_line(f"本案输出目录：{out_dir}")
        suffix = _default_suffix(base_options)
        compress_fn = (
            compress_pdf_to_target if base_options.target_size_mb else compress_pdf
        )
        persist_prefs()

        # 主线程预先抄出，避免工作线程直接读 Tk 变量
        want_report = bool(report_var.get())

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
            report_rows: list[dict] = []

            def absorb(result: CompressResult, seq: int, src: Path) -> CompressResult:
                if output_template:
                    try:
                        result.output_path = rename_single_output(
                            Path(result.output_path),
                            seq,
                            total,
                            src,
                            output_template,
                            base_options.case_no,
                            base_options.party,
                        )
                    except Exception as exc:
                        worker_queue.put(("log", f"  编号失败 — {exc}"))
                report_rows.append(
                    {
                        "name": src.name,
                        "src_pages": result.source_pages or result.pages,
                        "out_pages": result.pages,
                        "src_size": result.original_size,
                        "out_size": result.compressed_size,
                        "output": str(result.output_path),
                        "note": result.security_note,
                        "warning": result.warnings,
                    }
                )
                return result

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
                        result = absorb(
                            compress_fn(pdf, out, options, progress=progress),
                            i + 1,
                            pdf,
                        )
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
                            result = absorb(
                                compress_fn(pdf, out, options, progress=progress),
                                i + 1,
                                pdf,
                            )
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
                if want_report and report_rows and last_output_dir:
                    try:
                        report_path = write_process_report(report_rows, last_output_dir)
                        ok_outputs.append(report_path)
                        summary += " 已生成处理报告。"
                    except Exception as exc:
                        summary += f" 报告未写成：{exc}"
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
        preview_password = open_password_var.get()
        preview_quality = max(1, min(95, int(quality_var.get() or 72)))
        preview_dpi = max(36, min(600, int(dpi_var.get() or 150)))
        preview_mode = mode_var.get() if mode_var.get() != "security" else "smart"
        preview_gray = bool(gray_var.get())

        def _show(img: Image.Image, parent) -> None:
            tk_img = ImageTk.PhotoImage(img)
            photos.append(tk_img)
            lbl = tk.Label(parent, image=tk_img)
            lbl.pack(expand=True)

        def worker() -> None:
            try:
                before = render_page_preview(
                    pdf, 0, preview_password, max_side=300
                )
                tmp_dir = Path(tempfile.mkdtemp(prefix="pdf_shrink_preview_"))
                try:
                    trial = tmp_dir / "trial.pdf"
                    opts = CompressOptions(
                        quality=preview_quality,
                        dpi=preview_dpi,
                        mode=preview_mode,
                        grayscale=preview_gray,
                        remove_metadata=True,
                        password=preview_password,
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
        if not ensure_can_process("合并"):
            return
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
        merge_password = open_password_var.get()
        merge_add_outline = bool(merge_outline_var.get() or merge_toc_var.get())
        merge_add_toc = bool(merge_toc_var.get())
        merge_want_report = bool(report_var.get())
        # 合并前在主线程解开各文件密码（支持会话内记住的多密码）
        for pdf in pdfs:
            info = file_security.get(pdf) or inspect_pdf_security(pdf)
            if not info.needs_password:
                continue
            unlocked = False
            candidates = [merge_password] + [
                p for p in remembered_passwords if p and p != merge_password
            ]
            for cand in candidates:
                try:
                    _open_doc(pdf, cand or "").close()
                    merge_password = cand or ""
                    unlocked = True
                    break
                except PasswordRequiredError:
                    continue
                except Exception:
                    break
            if unlocked:
                continue
            pw, remember = ask_open_password(pdf, wrong=bool(candidates and candidates[0]))
            if pw is None:
                set_busy(False)
                return
            if pw == "":
                set_busy(False)
                messagebox.showinfo(
                    APP_NAME, f"已跳过需密码的文件，合并取消：{pdf.name}"
                )
                return
            if remember and pw not in remembered_passwords:
                remembered_passwords.append(pw)
            merge_password = pw
            open_password_var.set(pw)

        def worker() -> None:
            try:
                notes: list[str] = []
                result = merge_pdfs(
                    pdfs,
                    out,
                    password=merge_password,
                    progress=lambda r, m: worker_queue_put_progress(r, m),
                    add_outline=merge_add_outline,
                    add_toc=merge_add_toc,
                    notes=notes,
                )
                out_path = Path(result)
                outputs = [out_path]
                if merge_want_report:
                    try:
                        report_path = write_process_report(
                            [
                                {
                                    "name": "合并",
                                    "src_pages": "",
                                    "out_pages": "",
                                    "src_size": sum(p.stat().st_size for p in pdfs),
                                    "out_size": out_path.stat().st_size,
                                    "output": str(out_path),
                                    "note": "；".join(notes),
                                }
                            ],
                            out_path.parent,
                            title="合并报告",
                        )
                        outputs.append(report_path)
                    except Exception as exc:
                        notes.append(f"报告未写成：{exc}")

                def done_ui() -> None:
                    set_busy(False)
                    detail = ("\n" + "\n".join(notes)) if notes else ""
                    log_line(f"合并完成 → {out_path}{detail}")
                    status_var.set(f"合并完成：{out_path}")
                    offer_reveal_after_done(
                        f"已按列表顺序合并 {n_files} 个文件。{detail}", outputs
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
            root.after(0, lambda m=msg: status_var.set(m))

        threading.Thread(target=worker, daemon=True).start()

    def run_split() -> None:
        if not ensure_can_process("拆分"):
            return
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
        split_password = open_password_var.get()
        info = file_security.get(pdf) or inspect_pdf_security(pdf)
        if info.needs_password:
            unlocked = False
            for cand in [split_password] + [
                p for p in remembered_passwords if p and p != split_password
            ]:
                try:
                    _open_doc(pdf, cand or "").close()
                    split_password = cand or ""
                    unlocked = True
                    break
                except PasswordRequiredError:
                    continue
                except Exception:
                    break
            if not unlocked:
                pw, remember = ask_open_password(pdf, wrong=bool(split_password))
                if pw is None or pw == "":
                    return
                if remember and pw not in remembered_passwords:
                    remembered_passwords.append(pw)
                split_password = pw
                open_password_var.set(pw)
        set_busy(True)

        def worker() -> None:
            try:
                outs = split_pdf(
                    pdf,
                    out_dir,
                    password=split_password,
                    pages_per_file=n,
                    progress=lambda r, m: root.after(
                        0, lambda msg=m: status_var.set(msg)
                    ),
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
        split_password = open_password_var.get()
        set_busy(True)

        def worker() -> None:
            try:
                outs = split_pdf(
                    pdf,
                    out_dir,
                    password=split_password,
                    parts=parts,
                    progress=lambda r, m: root.after(
                        0, lambda msg=m: status_var.set(msg)
                    ),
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
        if not ensure_can_process("拆分"):
            return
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
            text = split_templates.get(name) or DOCKET_SPLIT_TEMPLATES.get(name, "")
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

        def save_split_template() -> None:
            name = simpledialog.askstring("保存拆分模板", "模板名称：", parent=dlg)
            if not name or not name.strip():
                return
            text = ranges_text.get("1.0", "end").strip()
            if not text:
                messagebox.showinfo(APP_NAME, "请先填写页码方案。", parent=dlg)
                return
            split_templates[name.strip()] = text + "\n"
            persist_prefs()
            ttk.Button(
                tmpl_row,
                text=name.strip(),
                width=10,
                command=lambda n=name.strip(): apply_split_template(n),
            ).pack(side=tk.LEFT, padx=(4, 0))

        for tmpl_name in split_templates:
            ttk.Button(
                tmpl_row,
                text=tmpl_name,
                width=10,
                command=lambda n=tmpl_name: apply_split_template(n),
            ).pack(side=tk.LEFT, padx=(4, 0))
        ttk.Button(tmpl_row, text="存为模板", command=save_split_template).pack(
            side=tk.LEFT, padx=(4, 0)
        )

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
            title="选择图片或办公文档（Word / Excel / PPT）",
            filetypes=[
                ("图片与文档", "*.jpg *.jpeg *.png *.webp *.tif *.tiff *.bmp *.gif *.heic *.heif *.doc *.docx *.odt *.rtf *.xls *.xlsx *.csv *.ppt *.pptx"),
                ("图片", "*.jpg *.jpeg *.png *.webp *.tif *.tiff *.bmp *.gif *.heic *.heif"),
                ("办公文档", "*.doc *.docx *.odt *.rtf *.xls *.xlsx *.csv *.ppt *.pptx"),
                ("所有文件", "*.*"),
            ],
        )
        if paths:
            add_paths(paths, source="添加")

    def run_images_to_pdf() -> None:
        if not ensure_can_process("转换"):
            return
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
                    imgs,
                    out,
                    progress=lambda r, m: root.after(0, lambda: status_var.set(m)),
                    layout=image_layout_var.get() or "single",
                    split_long=bool(split_long_var.get()),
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
        if not ensure_can_process("转换"):
            return
        docs = iter_office_docs()
        if not docs:
            messagebox.showinfo(
                APP_NAME, "上方列表中没有 Word / Excel / PPT 等办公文档。"
            )
            return
        tip = office_converter_tip_for_files(docs)
        if tip:
            level, _engine_tip = check_office_converter()
            if level == "none" or any(
                p.suffix.lower() not in WORD_AUTOMATION_EXTENSIONS for p in docs
            ):
                messagebox.showerror(APP_NAME, tip)
                refresh_office_engine_tip(force=True)
                return
            if not messagebox.askyesno(
                APP_NAME,
                tip + "\n\n列表里的 Word 仍可尝试转换，是否继续？",
            ):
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
                refresh_office_engine_tip(force=True)
                if ok_sources:
                    remove_paths_from_list(ok_sources)
                if ok_paths:
                    add_paths(ok_paths, source="转换加入")
                    log_line(f"办公文档转 PDF 完成 {len(ok_paths)} 个")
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
        if not ensure_can_process("整理"):
            return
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
            messagebox.showinfo(APP_NAME, "请先在上方列表添加图片或办公文档。")
            return
        if imgs and not docs:
            run_images_to_pdf()
        elif docs and not imgs:
            run_office_to_pdf()
        else:
            messagebox.showinfo(
                APP_NAME,
                "列表里既有图片又有办公文档，请用本页「图片 → 合并为 PDF」"
                "或「办公文档 → PDF」分别转换，以免混在一起。",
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
        elif tab == "lawyer":
            n_work = len(selected_pdfs_or_all()) if files else 0
            start_btn.configure(text=f"办案处理 ({n_work})" if n_work else "办案处理")
            tip_var.set("不压缩画质。可勾选「仅处理选中项」；结果可归集到本案文件夹")
            bits = []
            if watermark_enable_var.get():
                bits.append("水印")
            if edge_enable_var.get():
                bits.append("骑缝")
            if ocr_var.get():
                bits.append("OCR")
            if redact_var.get():
                bits.append("脱敏" + ("预览" if redact_preview_var.get() else ""))
            if deskew_var.get():
                bits.append("纠偏")
            if crop_var.get():
                bits.append("裁边")
            if rotate_pages_var.get().strip():
                bits.append("单页旋转")
            bits.extend(_describe_page_tools())
            if case_folder_var.get():
                bits.append("本案文件夹")
            if selected_only_var.get():
                bits.append("仅选中项")
            summary_var.set("将执行：办案 · " + ("、".join(bits) if bits else "（请先勾选要做的项）"))
        elif tab == "convert":
            start_btn.configure(
                text=f"开始转换 ({cn})" if cn else "开始转换"
            )
            level, engine_tip = check_office_converter()
            if level == "full":
                tip_var.set("可转 Word / Excel / PPT（已检测到 LibreOffice）；混在一起时请用本页分按钮")
            elif level == "word":
                tip_var.set("当前仅 Word 可转；Excel / PPT 请安装 LibreOffice。混档时请用本页分按钮")
            else:
                tip_var.set("未检测到转换引擎：请先安装 LibreOffice（推荐）后再转办公文档")
            if cn == 0:
                summary_var.set("将执行：转换（请先添加图片或办公文档）")
            elif n_img and n_doc:
                summary_var.set(f"待转换：{n_img} 张图 + {n_doc} 个文档（请用本页分按钮）")
            elif n_img:
                layout = "四宫格" if image_layout_var.get() == "grid2" else "一图一页"
                summary_var.set(f"将执行：图片合并为 PDF（{n_img} 张，{layout}）")
            else:
                summary_var.set(f"将执行：办公文档转 PDF（{n_doc} 个）")
            office_engine_var.set(engine_tip)
        elif tab == "ai":
            start_btn.configure(text="询问助手")
            tip_var.set("使用 DeepSeek 起草文书；可配置北大法宝、聚法 MCP 做检索核验")
            n_files = len(files) if ai_include_files_var.get() else 0
            key_ok = bool(ai_assistant.get_api_key())
            mcp_bits = ai_assistant.mcp_status_bits()
            summary_var.set(
                "将执行：AI 助手"
                + (f" · 附带 {n_files} 个文件" if n_files else " · 不附带列表文件")
                + ("" if key_ok else " · 需先填写 API Key")
                + ((" · MCP " + "、".join(mcp_bits)) if mcp_bits else "")
            )
            refresh_ai_status()
        refresh_result_btn_state()

    def run_ai_assistant() -> None:
        if busy.get():
            return
        if not ensure_can_process("使用 AI 助手"):
            return
        request = ai_prompt.get("1.0", tk.END).strip()
        if not request:
            messagebox.showinfo(APP_NAME, "请先填写要助手做的事。")
            return
        if not ai_assistant.get_api_key() and not prompt_ai_api_key():
            return
        if not ai_assistant.privacy_acked():
            ok = messagebox.askyesno(
                APP_NAME,
                "AI 助手会把你填写的需求和所选案件材料发送到 DeepSeek。\n"
                "若已配置法律检索 MCP，检索词还会发送到对应数据库。\n"
                "请确认这些材料可以离开本机。\n\n是否继续？",
            )
            if not ok:
                return
            ai_assistant.set_privacy_acked(True)
        st = ai_assistant.runtime_status()
        if not st.claude_path:
            messagebox.showerror(
                APP_NAME,
                "未找到本机 AI 运行环境。\n\n"
                "请先完成本机 AI 组件安装，然后重新打开本程序。",
            )
            return
        if not st.skill_ready:
            messagebox.showerror(APP_NAME, "律师助手 skill 未能准备好，请检查程序是否完整。")
            return
        include_files = bool(ai_include_files_var.get())
        materials = list(files) if include_files else []
        if include_files and not materials:
            if not messagebox.askyesno(
                APP_NAME,
                "已勾选把列表文件交给助手，但当前列表是空的。\n"
                "是否仍继续，仅根据你填写的需求作答？",
            ):
                return
        passwords: list[str] = []
        current_pw = open_password_var.get()
        if current_pw:
            passwords.append(current_pw)
        for item in remembered_passwords:
            if item and item not in passwords:
                passwords.append(item)
        if materials:
            kept: list[Path] = []
            for path in materials:
                if path.suffix.lower() != ".pdf":
                    kept.append(path)
                    continue
                info = file_security.get(path) or inspect_pdf_security(path)
                if not info.needs_password:
                    kept.append(path)
                    continue
                unlocked = False
                for cand in passwords:
                    try:
                        _open_doc(path, cand).close()
                        unlocked = True
                        break
                    except PasswordRequiredError:
                        continue
                    except Exception:
                        break
                if unlocked:
                    kept.append(path)
                    continue
                pw, remember = ask_open_password(path, wrong=bool(passwords))
                if pw is None:
                    return
                if pw == "":
                    log_line("AI 助手跳过需密码文件：" + path.name)
                    continue
                if remember and pw not in remembered_passwords:
                    remembered_passwords.append(pw)
                if pw not in passwords:
                    passwords.append(pw)
                open_password_var.set(pw)
                kept.append(path)
            materials = kept
        out_dir = ai_assistant.default_output_dir(get_selected_out_dir(), materials)
        job = ai_assistant.AiJob()
        ai_job_holder["job"] = job
        set_busy(True)
        ai_stop_btn.configure(state=tk.NORMAL)
        prog.configure(mode="indeterminate")
        prog.start(12)
        status_var.set("AI 助手正在工作…")
        set_ai_reply("正在处理，请稍候。较长文书可能需要几分钟。")
        log_line("AI 助手开始工作。输出目录：" + str(out_dir))

        def on_progress(msg: str) -> None:
            shown = _ai_gui_text(msg)

            def apply(m: str = shown) -> None:
                status_var.set(m[:80])
                log_line(m)
                set_ai_reply("正在处理，请稍候。较长文书可能需要几分钟。\n" + m)

            root.after(0, apply)

        def worker() -> None:
            result = job.run(
                request,
                materials,
                out_dir,
                password=open_password_var.get(),
                passwords=passwords,
                on_progress=on_progress,
            )

            def done() -> None:
                try:
                    prog.stop()
                except Exception:
                    pass
                prog.configure(mode="determinate")
                prog["value"] = 0
                ai_stop_btn.configure(state=tk.DISABLED)
                ai_job_holder["job"] = None
                set_busy(False)
                reply_text = result.reply or result.error or "没有返回内容。"
                usage_text = ai_assistant.format_token_usage(result.usage)
                if usage_text:
                    reply_text = reply_text.rstrip() + "\n\n" + usage_text
                set_ai_reply(reply_text)
                if result.outputs:
                    remember_outputs(result.outputs)
                elif result.output_dir:
                    remember_outputs([result.output_dir])
                if result.ok:
                    status_var.set("AI 助手已完成。")
                    log_line("AI 助手完成。")
                    if result.outputs:
                        offer_reveal_after_done(
                            "AI 助手已完成，生成 "
                            + str(len(result.outputs))
                            + " 个文件。",
                            result.outputs,
                        )
                    else:
                        messagebox.showinfo(APP_NAME, "AI 助手已完成。请查看本页回复。")
                else:
                    status_var.set("AI 助手未完成。")
                    err_text = _ai_gui_text(result.error or "未知错误")
                    log_line("AI 助手失败：" + err_text)
                    messagebox.showerror(
                        APP_NAME,
                        (result.error and err_text or "AI 助手运行失败。")[:1500],
                    )

            root.after(0, done)

        threading.Thread(target=worker, daemon=True).start()

    def run_primary_action_impl() -> None:
        if busy.get():
            return
        if not ensure_can_process("执行当前操作"):
            return
        tab = current_tab_key()
        if tab == "compress":
            start_compress()
        elif tab == "merge":
            run_merge()
        elif tab == "tools":
            apply_page_tools_only()
        elif tab == "lawyer":
            run_lawyer_primary()
        elif tab == "ai":
            run_ai_assistant()
        else:
            run_convert_primary()

    def run_lawyer_primary() -> None:
        mode_var.set("security")
        log_line("办案处理：不压缩画质，按办案页选项整理。")
        start_compress(force_page_tools=True)

    def run_service_export() -> None:
        if not ensure_can_process("电子送达导出"):
            return
        if not selected_pdfs_or_all():
            messagebox.showinfo(APP_NAME, "请先添加要导出的 PDF。")
            return
        mb = float(SERVICE_EXPORT_DEFAULTS["target_mb"])
        wm = str(SERVICE_EXPORT_DEFAULTS["watermark"])
        tmpl = name_template_var.get().strip() or str(
            SERVICE_EXPORT_DEFAULTS["name_template"]
        )
        if not messagebox.askyesno(
            APP_NAME,
            "电子送达导出（律所默认配方）：\n"
            f"· 压到 ≤ {mb:g} MB（网上立案）\n"
            "· 去掉打开密码\n"
            f"· 水印：{wm}\n"
            f"· 编号：{tmpl}\n"
            "· 写入本案文件夹并生成处理报告\n\n确定继续？",
        ):
            return
        target_enable_var.set(True)
        target_mb_var.set(f"{mb:g}")
        set_security_policy(SECURITY_REMOVE)
        if mode_var.get() == "security":
            mode_var.set("smart")
        watermark_enable_var.set(True)
        watermark_var.set(wm)
        report_var.set(True)
        case_folder_var.set(True)
        if not name_template_var.get().strip():
            name_template_var.set(tmpl)
        # 送达材料通常不再二次脱敏预览打断；若已勾选脱敏仍走预览
        start_compress(
            confirmed=not bool(redact_var.get()),
            output_template=tmpl,
        )

    def run_batch_rename() -> None:
        if not ensure_can_process("批量编号"):
            return
        if not files:
            messagebox.showinfo(APP_NAME, "请先添加要编号的文件。")
            return
        inplace = bool(rename_inplace_var.get())
        if not messagebox.askyesno(
            APP_NAME,
            "将按编号模板直接修改原文件名。"
            if inplace
            else "将按编号模板复制为新文件，原文件保留。",
        ):
            return
        dest = resolve_effective_out_dir() or files[0].parent
        template = name_template_var.get().strip() or "{seq}_{case}_{name}"
        work = list(files)
        if selected_only_var.get():
            selected = [
                files[i]
                for i in listbox.curselection()
                if 0 <= i < len(files)
            ]
            if not selected:
                messagebox.showinfo(
                    APP_NAME, "「仅处理选中项」已勾选，但当前没有选中的文件。"
                )
                return
            work = selected
        try:
            outs = export_renamed_copies(
                work,
                dest,
                template,
                case_no=case_no_var.get().strip(),
                party=party_var.get().strip(),
                inplace=inplace,
            )
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))
            return
        if inplace:
            files[:] = outs
            file_security.clear()
            for path in outs:
                if path_kind(path) == KIND_PDF:
                    file_security[path] = inspect_pdf_security(path)
            refresh_list()
        log_line(f"已编号 {len(outs)} 个文件")
        offer_reveal_after_done(f"已编号 {len(outs)} 个文件。", outs)

    def run_case_order() -> None:
        if not files:
            messagebox.showinfo(APP_NAME, "请先添加文件。")
            return
        raw = case_orders.get(case_order_var.get(), "")
        if "\n" not in raw:
            raw = raw.replace("，", "\n").replace(",", "\n")
        keywords = keywords_from_template(raw)
        if not keywords:
            messagebox.showinfo(APP_NAME, "这个顺序模板是空的。")
            return
        files[:] = order_paths_by_keywords(files, keywords)
        refresh_list()
        status_var.set("已按「" + case_order_var.get() + "」重排，未匹配的文件留在后面。")

    def save_case_order() -> None:
        name = simpledialog.askstring("保存案卷顺序", "模板名称：", parent=root)
        if not name or not name.strip():
            return
        body = simpledialog.askstring(
            "保存案卷顺序",
            "关键词用逗号分隔，靠前的先排：",
            initialvalue="封面,起诉状,证据目录,证据,授权,送达",
            parent=root,
        )
        if not body or not body.strip():
            return
        case_orders[name.strip()] = body.replace("，", "\n").replace(",", "\n")
        order_combo.configure(values=list(case_orders.keys()))
        case_order_var.set(name.strip())
        persist_prefs()
        status_var.set(f"已保存案卷顺序「{name.strip()}」")

    def save_named_recipe() -> None:
        name = recipe_name_var.get().strip() or "上次"
        recipes[name] = snapshot_recipe()
        refresh_recipe_combo()
        recipe_combo.set(name)
        persist_prefs()
        status_var.set(f"已记住配方「{name}」")

    def apply_named_recipe() -> None:
        name = recipe_combo.get().strip()
        data = recipes.get(name) if name else None
        if not isinstance(data, dict):
            messagebox.showinfo(APP_NAME, "还没有可套用的配方。请先点「记住配方」。")
            return
        apply_recipe(data)
        status_var.set("已套用配方。")
        if iter_pdfs() and messagebox.askyesno(APP_NAME, "现在就按该配方处理列表中的 PDF？"):
            if ensure_can_process("按配方处理"):
                start_compress()

    def update_merge_thumb(_event=None) -> None:
        if current_tab_key() != "merge":
            return
        selected = list(listbox.curselection())
        path = None
        for index in selected:
            if 0 <= index < len(files) and path_kind(files[index]) == KIND_PDF:
                path = files[index]
                break
        if path is None:
            merge_thumb.configure(image="", text="选中列表中的 PDF，这里显示首页。")
            return
        try:
            from PIL import ImageTk

            image = render_page_preview(path, password=open_password_var.get(), max_side=150)
            photo = ImageTk.PhotoImage(image)
            merge_thumb_photo["img"] = photo
            merge_thumb.configure(image=photo, text="")
        except PasswordRequiredError:
            merge_thumb.configure(image="", text="这份 PDF 需要打开密码，填好后再预览。")
        except Exception as exc:
            merge_thumb.configure(image="", text=f"无法预览：{exc}")

    def on_tab_changed(_event=None) -> None:
        update_primary_action()
        if current_tab_key() == "merge":
            update_merge_thumb()
        if current_tab_key() == "convert":
            refresh_office_engine_tip()
        if current_tab_key() == "ai":
            refresh_ai_status()

    globals_ui["update_primary_action_impl"] = update_primary_action_impl
    globals_ui["run_primary_action_impl"] = run_primary_action_impl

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
        watermark_enable_var,
        edge_enable_var,
        ocr_var,
        redact_var,
        deskew_var,
        crop_var,
        report_var,
        merge_toc_var,
        merge_outline_var,
        image_layout_var,
        case_folder_var,
        selected_only_var,
        redact_preview_var,
        ai_include_files_var,
    ):
        try:
            var.trace_add("write", lambda *_: update_primary_action())
        except Exception:
            pass

    notebook.bind("<<NotebookTabChanged>>", on_tab_changed)
    on_mode_changed()
    update_primary_action()

    start_btn.configure(command=run_primary_action)
    result_btn.configure(command=open_result_location)
    preview_btn.configure(command=show_preview_compare)
    merge_btn.configure(command=run_merge)
    split_btn.configure(command=run_split)
    split_manual_btn.configure(command=open_manual_split_dialog)
    convert_btn.configure(command=add_convert_files)
    images_pdf_btn.configure(command=run_images_to_pdf)
    office_pdf_btn.configure(command=run_office_to_pdf)
    ai_set_key_btn.configure(command=prompt_ai_api_key)
    ai_clear_key_btn.configure(command=clear_ai_api_key)
    ai_open_key_btn.configure(command=open_deepseek_platform)
    ai_mcp_btn.configure(command=prompt_ai_mcp_settings)
    ai_pkulaw_btn.configure(command=open_pkulaw_console)
    ai_jufa_btn.configure(command=open_jufa_profile)
    ai_stop_btn.configure(command=stop_ai_assistant)
    refresh_ai_status()
    tools_apply_btn.configure(command=apply_page_tools_only)
    root.bind("<Command-Return>", run_primary_action)
    root.bind("<Control-Return>", run_primary_action)
    def on_close_window() -> None:
        if busy.get():
            messagebox.showinfo(
                APP_NAME,
                "正在处理中，请等待完成后再关闭。\n强行关闭可能导致输出文件不完整。",
                parent=root,
            )
            return
        try:
            persist_prefs()
        except Exception:
            pass
        root.destroy()

    root.protocol("WM_DELETE_WINDOW", on_close_window)

    refresh_list()

    # 启用拖放（macOS 在授权弹窗关闭后再补注册一次，避免被模态框打断）
    dnd_state = {"ok": False}

    def reinstall_macos_dnd() -> None:
        if sys.platform != "darwin":
            return
        try:
            ok = _install_macos_dnd(
                root,
                on_drop=on_drop_paths,
                on_drag_enter=on_drag_enter,
                on_drag_leave=on_drag_leave,
            )
            dnd_state["ok"] = bool(ok)
            if ok:
                empty_hint.configure(
                    text="将 PDF / 图片 / Word·Excel·PPT 或文件夹拖到此处\n"
                    "全部进入同一列表（带类型标记），在下方页签选择要做的事"
                )
            else:
                empty_hint.configure(
                    text="请点击下方「添加文件」或「添加文件夹」添加 PDF"
                )
        except Exception:
            dnd_state["ok"] = False

    if sys.platform == "darwin":
        reinstall_macos_dnd()
    elif tkdnd_mod is not None:
        try:
            root.drop_target_register(tkdnd_mod.DND_FILES)  # type: ignore[attr-defined]
            root.dnd_bind(  # type: ignore[attr-defined]
                "<<Drop>>",
                lambda e: on_drop_paths(list(root.tk.splitlist(e.data))),
            )
            root.dnd_bind("<<DropEnter>>", lambda _e: on_drag_enter())  # type: ignore[attr-defined]
            root.dnd_bind("<<DropLeave>>", lambda _e: on_drag_leave())  # type: ignore[attr-defined]
            dnd_state["ok"] = True
        except Exception:
            dnd_state["ok"] = False

    if not dnd_state["ok"] and sys.platform != "darwin":
        empty_hint.configure(
            text="请点击下方「添加文件」或「添加文件夹」添加 PDF"
        )
    elif sys.platform == "darwin" and not dnd_state["ok"]:
        empty_hint.configure(
            text="请点击下方「添加文件」或「添加文件夹」添加 PDF"
        )

    def run_redact_preview_only() -> None:
        paths = selected_pdfs_or_all()
        if not paths:
            messagebox.showinfo(APP_NAME, "请先添加 PDF。")
            return
        try:
            opts = CompressOptions(
                password=open_password_var.get(),
                redact=True,
                redact_id=bool(redact_id_var.get()),
                redact_phone=bool(redact_phone_var.get()),
                redact_bank=bool(redact_bank_var.get()),
                redact_keywords=redact_keywords_var.get(),
                ocr=bool(ocr_var.get()),
            )
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))
            return
        show_redact_preview_dialog(paths, opts)

    def show_ocr_install_dialog() -> None:
        """OCR 安装引导 + 自检。"""
        dlg = tk.Toplevel(root)
        dlg.title("安装 OCR（Tesseract）")
        dlg.transient(root)
        dlg.grab_set()
        dlg.minsize(520, 360)
        status_var = tk.StringVar(value="")
        body = ttk.Frame(dlg, padding=14)
        body.pack(fill=tk.BOTH, expand=True)
        ttk.Label(body, textvariable=status_var, wraplength=480).pack(anchor=tk.W)
        tip_box = tk.Text(body, height=12, wrap=tk.WORD)
        tip_box.pack(fill=tk.BOTH, expand=True, pady=(8, 0))
        tip_box.configure(state=tk.DISABLED)
        btn_row = ttk.Frame(body)
        btn_row.pack(fill=tk.X, pady=(10, 0))

        def refresh_plan() -> dict:
            plan = ocr_install_plan()
            status_var.set(
                ("✓ " if plan.get("ok") else "✗ ") + str(plan.get("status") or "")
            )
            lines = [
                str(plan.get("title") or ""),
                "",
                "安装命令 / 步骤：",
            ]
            for cmd in plan.get("commands") or []:
                lines.append(f"  {cmd}")
            notes = str(plan.get("notes") or "").strip()
            if notes:
                lines.extend(["", notes])
            tip_box.configure(state=tk.NORMAL)
            tip_box.delete("1.0", tk.END)
            tip_box.insert(tk.END, "\n".join(lines))
            tip_box.configure(state=tk.DISABLED)
            auto_btn.configure(
                state=(tk.NORMAL if plan.get("can_auto_install") else tk.DISABLED)
            )
            if plan.get("ok"):
                ocr_status_var.set(str(plan.get("status") or ""))
            return plan

        def copy_cmds() -> None:
            plan = ocr_install_plan()
            text = "\n".join(str(c) for c in (plan.get("commands") or []))
            try:
                root.clipboard_clear()
                root.clipboard_append(text)
                messagebox.showinfo(APP_NAME, "已复制安装命令到剪贴板。", parent=dlg)
            except Exception as exc:
                messagebox.showerror(APP_NAME, str(exc), parent=dlg)

        def open_help() -> None:
            plan = ocr_install_plan()
            url = str(plan.get("help_url") or "").strip()
            if url:
                webbrowser.open(url)

        def do_auto() -> None:
            if busy.get():
                return

            def work() -> None:
                try:
                    ok, msg = try_auto_install_tesseract(
                        progress=lambda _p, m: root.after(
                            0, lambda: status_var.set(m)
                        )
                    )
                except Exception as exc:
                    ok, msg = False, str(exc)

                def done() -> None:
                    set_busy(False)
                    refresh_plan()
                    if ok:
                        messagebox.showinfo(APP_NAME, msg, parent=dlg)
                    else:
                        messagebox.showwarning(APP_NAME, msg, parent=dlg)

                root.after(0, done)

            set_busy(True)
            status_var.set("正在安装，请稍候（可能需要几分钟）…")
            threading.Thread(target=work, daemon=True).start()

        ttk.Button(btn_row, text="重新检测", command=refresh_plan).pack(side=tk.LEFT)
        ttk.Button(btn_row, text="复制命令", command=copy_cmds).pack(side=tk.LEFT, padx=(6, 0))
        ttk.Button(btn_row, text="打开说明页", command=open_help).pack(
            side=tk.LEFT, padx=(6, 0)
        )
        auto_btn = ttk.Button(btn_row, text="一键安装", command=do_auto)
        auto_btn.pack(side=tk.LEFT, padx=(6, 0))
        ttk.Button(btn_row, text="关闭", command=dlg.destroy).pack(side=tk.RIGHT)
        refresh_plan()

    def selected_scan_sources() -> list[Path]:
        """列表选中项；无选中则全部。仅 PDF/图片。"""
        sel = list(listbox.curselection())
        pool = [files[i] for i in sel] if sel else list(files)
        out: list[Path] = []
        for p in pool:
            suf = p.suffix.lower()
            if suf == ".pdf" or suf in IMAGE_EXTENSIONS:
                out.append(p)
        return out

    def run_enhance_phone_scans() -> None:
        if not ensure_can_process("整理翻拍件"):
            return
        paths = selected_scan_sources()
        if not paths:
            messagebox.showinfo(APP_NAME, "请先添加翻拍 PDF 或图片。")
            return
        if busy.get():
            return
        chosen_mode = _normalize_scan_mode(_current_scan_mode())
        tunes = {_scan_key(src): current_scan_tune(src) for src in paths}

        def work() -> None:
            outputs: list[Path] = []
            errors: list[str] = []
            total = len(paths)
            for i, src in enumerate(paths):
                try:

                    def _prog(p: float, msg: str, _i=i, _t=total) -> None:
                        val = int(100 * (_i + max(0.0, min(p, 1.0))) / max(_t, 1))

                        def ui() -> None:
                            prog.configure(value=val)
                            status_var.set(msg)

                        root.after(0, ui)

                    out, notes = enhance_phone_scan_file(
                        src,
                        password=open_password_var.get(),
                        progress=_prog,
                        mode=chosen_mode,
                        tune=tunes.get(_scan_key(src)),
                    )
                    outputs.append(out)
                    log_line(f"翻拍整理：{src.name} → {out.name}（{'；'.join(notes[:6])}）")
                except Exception as exc:
                    errors.append(f"{src.name}：{exc}")
                    log_line(f"翻拍整理失败：{src.name} — {exc}")

            def done() -> None:
                set_busy(False)
                for out in outputs:
                    if out not in files:
                        files.append(out)
                if outputs:
                    last_output_files.clear()
                    last_output_files.extend(outputs)
                    result_btn.configure(state=tk.NORMAL)
                refresh_list()
                msg = f"完成 {len(outputs)}/{total}。"
                if errors:
                    msg += "\n失败：\n" + "\n".join(errors[:6])
                messagebox.showinfo(APP_NAME, msg)

            root.after(0, done)

        set_busy(True)
        status_var.set("正在整理翻拍件…")
        threading.Thread(target=work, daemon=True).start()

    def refresh_inbox_status() -> None:
        folder = ensure_phone_inbox()
        items = list_phone_inbox_files(folder)
        inbox_status_var.set(f"收件夹：{folder}　（{len(items)} 个可导入）")

    def open_phone_inbox() -> None:
        folder = ensure_phone_inbox()
        refresh_inbox_status()
        try:
            if sys.platform == "darwin":
                subprocess.Popen(["open", str(folder)])
            elif sys.platform.startswith("win"):
                os.startfile(str(folder))  # type: ignore[attr-defined]
            else:
                subprocess.Popen(["xdg-open", str(folder)])
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"无法打开收件夹：{exc}")
            return
        if sys.platform.startswith("win"):
            how = (
                "请用微信/QQ 电脑版另存、数据线拷贝或网盘同步，"
                "把手机照片放进此文件夹，再点「从收件夹导入」。"
            )
        elif sys.platform == "darwin":
            how = (
                "请用隔空投送 / 微信电脑版 / 网盘，把手机照片存入此文件夹，"
                "再点「从收件夹导入」。"
            )
        else:
            how = "请把手机照片拷入此文件夹，再点「从收件夹导入」。"
        messagebox.showinfo(
            APP_NAME,
            f"已打开收件夹：\n{folder}\n\n{how}",
        )

    def import_from_phone_inbox() -> None:
        folder = ensure_phone_inbox()
        items = list_phone_inbox_files(folder)
        refresh_inbox_status()
        if not items:
            messagebox.showinfo(
                APP_NAME,
                f"收件夹里还没有图片/PDF。\n\n路径：\n{folder}",
            )
            return
        # 默认只导入尚未在列表中的
        existing = {p.resolve() for p in files}
        fresh = [p for p in items if p.resolve() not in existing]
        if not fresh:
            if messagebox.askyesno(
                APP_NAME,
                f"收件夹 {len(items)} 个文件均已在列表中。\n是否仍全部再加入？",
            ):
                fresh = items
            else:
                return
        info = add_paths([str(p) for p in fresh], source="收件夹")
        refresh_inbox_status()
        n = int(info.get("added") or 0) + int(info.get("convert_added") or 0)
        log_line(f"从收件夹导入 {n} 个文件：{folder}")
        if n:
            fresh_keys = {p.resolve() for p in fresh}
            listbox.selection_clear(0, tk.END)
            for i, p in enumerate(files):
                if p.resolve() in fresh_keys:
                    listbox.selection_set(i)
            if any(path_kind(p) == KIND_IMAGE for p in fresh):
                sync_scan_panel()
        if n and messagebox.askyesno(
            APP_NAME,
            f"已导入 {n} 个文件。\n是否立即「一键整理翻拍件」？",
        ):
            run_enhance_phone_scans()

    service_btn.configure(command=run_service_export)
    rename_btn.configure(command=run_batch_rename)
    order_btn.configure(command=run_case_order)
    redact_preview_btn.configure(command=run_redact_preview_only)
    ocr_setup_btn.configure(command=show_ocr_install_dialog)
    enhance_scan_btn.configure(command=run_enhance_phone_scans)
    scan_preview_btn.configure(command=toggle_scan_from_intake)
    scan_hide_btn.configure(command=lambda: sync_scan_panel(force="close"))
    scan_go_btn.configure(command=run_enhance_phone_scans)
    inbox_open_btn.configure(command=open_phone_inbox)
    inbox_import_btn.configure(command=import_from_phone_inbox)
    refresh_inbox_status()
    recipe_save_btn.configure(command=save_named_recipe)
    recipe_apply_btn.configure(command=apply_named_recipe)
    order_save_btn = ttk.Button(law6, text="存顺序", command=save_case_order)
    order_save_btn.pack(side=tk.LEFT, padx=(6, 0))
    extra_busy_buttons.append(order_save_btn)
    refresh_recipe_combo()
    listbox.bind("<<ListboxSelect>>", update_merge_thumb, add="+")
    listbox.bind("<<ListboxSelect>>", sync_scan_panel, add="+")

    process_buttons.extend(
        [
            start_btn,
            merge_btn,
            split_btn,
            split_manual_btn,
            images_pdf_btn,
            office_pdf_btn,
            tools_apply_btn,
            service_btn,
            rename_btn,
            recipe_apply_btn,
            enhance_scan_btn,
        ]
    )
    license_btn.configure(command=lambda: show_license_dialog(False))
    apply_license_controls()
    if license_state.status != "active":
        root.after(180, lambda: show_license_dialog(force=True))

    if initial_files:
        root.after(50, lambda paths=list(initial_files): add_paths(paths, source="添加"))

    # 窗口缩放 / 切页签时重算选项区高度与文案折行
    root.bind("<Configure>", schedule_adaptive_layout)
    notebook.bind("<<NotebookTabChanged>>", lambda _e: root.after_idle(refresh_adaptive_layout))
    root.after(120, refresh_adaptive_layout)
    root.after(360, refresh_adaptive_layout)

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


def _restore_cli_stdio() -> None:
    """窗口版打包程序被当作命令行调用时，尽量接回标准输入输出。"""
    if sys.stdout is not None and sys.stderr is not None and sys.stdin is not None:
        return
    if sys.platform == "win32":
        try:
            import ctypes
            import msvcrt

            kernel32 = ctypes.windll.kernel32
            kernel32.AttachConsole(-1)
            mapping = (
                (-10, "stdin", "r"),
                (-11, "stdout", "w"),
                (-12, "stderr", "w"),
            )
            for handle_id, attr, mode in mapping:
                if getattr(sys, attr) is not None:
                    continue
                handle = kernel32.GetStdHandle(handle_id)
                if not handle or handle == -1:
                    continue
                fd = msvcrt.open_osfhandle(handle, 0)
                setattr(
                    sys,
                    attr,
                    os.fdopen(fd, mode, encoding="utf-8", errors="replace"),
                )
        except Exception:
            pass
    for attr, mode in (("stdin", "r"), ("stdout", "w"), ("stderr", "w")):
        if getattr(sys, attr) is not None:
            continue
        try:
            fd = {"stdin": 0, "stdout": 1, "stderr": 2}[attr]
            setattr(sys, attr, os.fdopen(fd, mode, encoding="utf-8", errors="replace", closefd=False))
        except Exception:
            pass


def main(argv: Optional[list[str]] = None) -> int:
    raw_argv = _strip_macos_launch_args(list(sys.argv[1:] if argv is None else argv))
    if getattr(sys, "frozen", False) and raw_argv and str(raw_argv[0]).startswith("-"):
        _restore_cli_stdio()
    if raw_argv and raw_argv[0] == "--run-legal-script":
        if sys.stdout is None:
            sys.stdout = open(os.devnull, "w", encoding="utf-8")
        if sys.stderr is None:
            sys.stderr = open(os.devnull, "w", encoding="utf-8")
        return ai_assistant.run_legal_script(raw_argv[1:])
    parser = build_parser()
    args = parser.parse_args(raw_argv)

    if getattr(args, "ai_self_check", False):
        _restore_cli_stdio()
        print(ai_assistant.self_check_text())
        return 0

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
        or args.rename_only
        or args.service
        or args.report
        or args.ocr
        or args.redact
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
