#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF律卷王 离线授权核心（一人一码 + 到期日 + 本机绑定）。
主程序与发码工具共用，勿单独改密钥。
"""

from __future__ import annotations

import hashlib
import hmac
import json
import os
import re
import subprocess
import sys
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Optional

LICENSE_PATH = Path.home() / ".pdf_shrink_license.json"
LICENSE_DEFAULT_EXPIRY = "2027-03-01"
_LICENSE_SECRET = hashlib.sha256(
    b"YingGui-PDFJuanWang-License-v1-TangXuezhi-2026"
).digest()


@dataclass
class LicenseState:
    """本地授权状态。can_process=False 时仍可打开界面查看列表/预览。"""

    status: str  # active | expired | missing | mismatch | invalid
    can_process: bool
    user_id: str = ""
    user_name: str = ""
    expiry: str = ""
    machine_id: str = ""
    message: str = ""

    @property
    def banner(self) -> str:
        if self.status == "active":
            name = self.user_name or self.user_id or "已授权"
            return f"已授权：{name} · 有效期至 {self.expiry}"
        if self.status == "expired":
            name = self.user_name or self.user_id or "用户"
            return f"已到期（{name} · {self.expiry}）：可浏览，不可压缩/处理"
        if self.status == "mismatch":
            return "本机与注册码绑定不符，请重新激活或联系管理员"
        if self.status == "invalid":
            return self.message or "授权无效，请重新激活"
        return "未激活：可浏览文件，处理功能需注册码"


def get_machine_id() -> str:
    """生成稳定的本机指纹（脱敏哈希，用于本地绑定）。"""
    raw = ""
    try:
        if sys.platform == "darwin":
            out = subprocess.check_output(
                ["ioreg", "-rd1", "-c", "IOPlatformExpertDevice"],
                text=True,
                stderr=subprocess.DEVNULL,
                timeout=8,
            )
            m = re.search(r'"IOPlatformUUID"\s*=\s*"([^"]+)"', out)
            if m:
                raw = m.group(1).strip()
        elif sys.platform == "win32":
            import winreg  # type: ignore[import-not-found]

            key = winreg.OpenKey(
                winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Cryptography"
            )
            try:
                val, _ = winreg.QueryValueEx(key, "MachineGuid")
                raw = str(val).strip()
            finally:
                winreg.CloseKey(key)
        else:
            for cand in (
                Path("/etc/machine-id"),
                Path("/var/lib/dbus/machine-id"),
            ):
                if cand.is_file():
                    raw = cand.read_text(encoding="utf-8", errors="ignore").strip()
                    if raw:
                        break
    except Exception:
        raw = ""
    if not raw:
        try:
            import uuid

            raw = f"node-{uuid.getnode()}"
        except Exception:
            raw = (
                f"host-{os.environ.get('COMPUTERNAME') or os.environ.get('HOSTNAME') or 'unknown'}"
            )
    return hashlib.sha256(f"pdfshrink-machine|{raw}".encode("utf-8")).hexdigest()[
        :16
    ].upper()


def normalize_license_user(user_id: str) -> str:
    s = re.sub(r"[^A-Za-z0-9]", "", (user_id or "").strip()).upper()
    if not s or len(s) > 20:
        raise ValueError("用户编号须为 1–20 位字母或数字（建议用工号或姓名拼音）")
    return s


def normalize_license_expiry(expiry: str) -> str:
    s = (expiry or "").strip().replace("/", "-")
    if re.fullmatch(r"\d{8}", s):
        s = f"{s[:4]}-{s[4:6]}-{s[6:8]}"
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", s):
        raise ValueError("到期日格式应为 YYYY-MM-DD")
    try:
        date.fromisoformat(s)
    except ValueError as exc:
        raise ValueError(f"到期日无效：{s}") from exc
    return s


def make_license_code(
    user_id: str, expiry: str = LICENSE_DEFAULT_EXPIRY
) -> str:
    """生成一人一码注册码（含用户编号与到期日签名）。"""
    uid = normalize_license_user(user_id)
    exp = normalize_license_expiry(expiry)
    exp_compact = exp.replace("-", "")
    digest = hmac.new(
        _LICENSE_SECRET, f"{uid}|{exp_compact}".encode("utf-8"), hashlib.sha256
    ).hexdigest()[:10].upper()
    return f"YG-{uid}-{exp_compact}-{digest}"


def verify_license_code(code: str) -> tuple[str, str]:
    """校验注册码，返回 (user_id, expiry YYYY-MM-DD)。"""
    raw = re.sub(r"[\s　]", "", (code or "")).upper()
    m = re.fullmatch(r"YG-([A-Z0-9]{1,20})-(\d{8})-([A-F0-9]{10})", raw)
    if not m:
        raise ValueError(
            "注册码格式不正确。示例：YG-ZS001-20270301-XXXXXXXXXX"
        )
    uid, exp_compact, sig = m.group(1), m.group(2), m.group(3)
    expect = hmac.new(
        _LICENSE_SECRET,
        f"{uid}|{exp_compact}".encode("utf-8"),
        hashlib.sha256,
    ).hexdigest()[:10].upper()
    if not hmac.compare_digest(expect, sig):
        raise ValueError("注册码无效（签名不匹配）")
    expiry = normalize_license_expiry(exp_compact)
    return uid, expiry


def load_license_file() -> dict:
    try:
        if LICENSE_PATH.is_file():
            data = json.loads(LICENSE_PATH.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return data
    except Exception:
        pass
    return {}


def save_license_file(data: dict) -> None:
    LICENSE_PATH.write_text(
        json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def clear_license_file() -> None:
    try:
        if LICENSE_PATH.is_file():
            LICENSE_PATH.unlink()
    except Exception:
        pass


def evaluate_license(data: Optional[dict] = None) -> LicenseState:
    """读取并评估本地授权（含机器绑定与到期日）。"""
    payload = data if isinstance(data, dict) else load_license_file()
    if not payload:
        return LicenseState(
            status="missing",
            can_process=False,
            message="尚未激活。请输入管理员发放的一人一码注册码。",
        )
    code = str(payload.get("code") or "").strip()
    stored_machine = str(payload.get("machine_id") or "").strip().upper()
    user_name = str(payload.get("user_name") or "").strip()
    current_machine = get_machine_id()
    try:
        uid, expiry = verify_license_code(code)
    except ValueError as exc:
        return LicenseState(
            status="invalid",
            can_process=False,
            user_name=user_name,
            message=str(exc),
        )
    if stored_machine and stored_machine != current_machine:
        return LicenseState(
            status="mismatch",
            can_process=False,
            user_id=uid,
            user_name=user_name or uid,
            expiry=expiry,
            machine_id=current_machine,
            message="注册码已绑定其他电脑。请在原电脑使用，或联系管理员重新激活。",
        )
    if date.today() > date.fromisoformat(expiry):
        return LicenseState(
            status="expired",
            can_process=False,
            user_id=uid,
            user_name=user_name or uid,
            expiry=expiry,
            machine_id=current_machine,
            message=f"授权已于 {expiry} 到期。可继续浏览，不可压缩或处理。",
        )
    return LicenseState(
        status="active",
        can_process=True,
        user_id=uid,
        user_name=user_name or uid,
        expiry=expiry,
        machine_id=current_machine,
        message=f"已授权至 {expiry}",
    )


def activate_license(
    code: str, user_name: str = "", app_version: str = ""
) -> LicenseState:
    """校验注册码并绑定当前机器。"""
    uid, expiry = verify_license_code(code)
    mid = get_machine_id()
    name = (user_name or "").strip() or uid
    raw_code = re.sub(r"[\s　]", "", code).upper()
    payload = {
        "user_id": uid,
        "user_name": name,
        "expiry": expiry,
        "code": raw_code,
        "machine_id": mid,
        "activated_at": datetime.now().isoformat(timespec="seconds"),
        "app_version": app_version or "",
    }
    save_license_file(payload)
    return evaluate_license(payload)


def license_blocks_processing(state: Optional[LicenseState] = None) -> str:
    """若不可处理则返回提示文案，否则空字符串。"""
    st = state if state is not None else evaluate_license()
    if st.can_process:
        return ""
    return st.message or st.banner
