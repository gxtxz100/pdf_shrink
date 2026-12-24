#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""PDF律卷王 AI 助手：DeepSeek API Key + 本机 Claude Code + 内置律师助手 skill。"""

from __future__ import annotations

import hashlib
import json
import os
import queue
import shlex
import shutil
import signal
import stat
import subprocess
import sys
import threading
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Iterable, Optional, Sequence

AI_PREFS_PATH = Path.home() / ".pdf_shrink_ai.json"
AI_HOME = Path.home() / ".pdf_lvjuanwang_ai"
CLAUDE_CONFIG_DIR = AI_HOME / "claude"
PLUGIN_DIR = AI_HOME / "plugin"
SKILL_NAME = "legal-assistant"
PLUGIN_NAME = "pdf-lvjuanwang"
DEEPSEEK_BASE_URL = "https://api.deepseek.com/anthropic"
DEEPSEEK_MODEL = "deepseek-flash[1m]"
DEEPSEEK_KEY_URL = "https://platform.deepseek.com/api_keys"
DEFAULT_TIMEOUT_SEC = 12 * 60
MCP_CONFIG_PATH = AI_HOME / "mcp.json"
SKILL_STAMP_PATH = CLAUDE_CONFIG_DIR / "skills" / ".legal-assistant.stamp"
_SKILL_LOCK = threading.Lock()
LEGAL_SCRIPT_NAMES = frozenset({"create_legal_document.py", "format_document.py"})
PKULAW_DEFAULT_URL = "https://apim-gateway.pkulaw.com/mcp-law-agg/mcp"
PKULAW_CONSOLE_URL = "https://mcp.pkulaw.com/console"
JUFA_PROFILE_URL = "https://www.jufaai.com/agent/profile"
JUFA_CORE_SERVERS: tuple[tuple[str, str], ...] = (
    ("jufa-case", "https://www.jufaai.com/mcp/case"),
    ("jufa-law", "https://www.jufaai.com/mcp/law"),
)
JUFA_EXTRA_SERVERS: tuple[tuple[str, str], ...] = (
    ("jufa-jcws", "https://www.jufaai.com/mcp/jcws"),
    ("jufa-contract", "https://www.jufaai.com/mcp/contract"),
    ("jufa-tender", "https://www.jufaai.com/mcp/tender"),
    ("jufa-company", "https://www.jufaai.com/mcp/company"),
    ("jufa-trademark", "https://www.jufaai.com/mcp/trademark"),
    ("jufa-dishonest", "https://www.jufaai.com/mcp/dishonest"),
    ("jufa-patent", "https://www.jufaai.com/mcp/patent"),
    ("jufa-auction", "https://www.jufaai.com/mcp/auction"),
    ("jufa-court", "https://www.jufaai.com/mcp/court"),
    ("jufa-penalty", "https://www.jufaai.com/mcp/penalty"),
)

ProgressCb = Callable[[str], None]


@dataclass
class AiRuntimeStatus:
    claude_path: Optional[Path]
    skill_src: Optional[Path]
    skill_ready: bool
    has_api_key: bool
    python_path: Optional[str]
    notes: list[str] = field(default_factory=list)

    @property
    def ready(self) -> bool:
        return bool(self.claude_path and self.skill_ready and self.has_api_key)


@dataclass
class TokenUsage:
    input_tokens: int = 0
    output_tokens: int = 0
    cache_read_tokens: int = 0
    cache_creation_tokens: int = 0
    thinking_tokens: int = 0

    @property
    def total(self) -> int:
        return (
            self.input_tokens
            + self.output_tokens
            + self.cache_read_tokens
            + self.cache_creation_tokens
        )

    def add(self, other: "TokenUsage") -> None:
        self.input_tokens += other.input_tokens
        self.output_tokens += other.output_tokens
        self.cache_read_tokens += other.cache_read_tokens
        self.cache_creation_tokens += other.cache_creation_tokens
        self.thinking_tokens += other.thinking_tokens


@dataclass
class AiRunResult:
    ok: bool
    reply: str
    output_dir: Path
    outputs: list[Path]
    error: str = ""
    session_dir: Optional[Path] = None
    usage: Optional[TokenUsage] = None


def app_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(getattr(sys, "_MEIPASS", Path(sys.executable).resolve().parent))
    return Path(__file__).resolve().parent


def _skill_search_roots() -> list[Path]:
    roots: list[Path] = [app_base_dir(), Path(__file__).resolve().parent]
    if getattr(sys, "frozen", False):
        exe = Path(sys.executable).resolve()
        roots.extend(
            [
                exe.parent,
                exe.parent / "_internal",
                exe.parent.parent / "Resources",
                exe.parent.parent / "Frameworks",
                exe.parent.parent / "Resources" / "_internal",
            ]
        )
    seen: set[str] = set()
    unique: list[Path] = []
    for root in roots:
        key = str(root)
        if key in seen:
            continue
        seen.add(key)
        unique.append(root)
    return unique


def bundled_skill_dir() -> Optional[Path]:
    for root in _skill_search_roots():
        path = root / "skills" / SKILL_NAME
        if (path / "SKILL.md").is_file():
            return path
    return None


def load_ai_prefs() -> dict:
    try:
        if AI_PREFS_PATH.is_file():
            data = json.loads(AI_PREFS_PATH.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return data
    except Exception:
        pass
    return {}


def save_ai_prefs(data: dict) -> None:
    AI_PREFS_PATH.write_text(
        json.dumps(data, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    try:
        os.chmod(AI_PREFS_PATH, stat.S_IRUSR | stat.S_IWUSR)
    except Exception:
        pass


def get_api_key() -> str:
    return str(load_ai_prefs().get("deepseek_api_key") or "").strip()


def set_api_key(key: str) -> None:
    data = load_ai_prefs()
    cleaned = (key or "").strip()
    if cleaned:
        data["deepseek_api_key"] = cleaned
    else:
        data.pop("deepseek_api_key", None)
    save_ai_prefs(data)


def privacy_acked() -> bool:
    return bool(load_ai_prefs().get("privacy_acked"))


def set_privacy_acked(flag: bool = True) -> None:
    data = load_ai_prefs()
    data["privacy_acked"] = bool(flag)
    save_ai_prefs(data)


def mask_api_key(key: str) -> str:
    text = (key or "").strip()
    if not text:
        return "未设置"
    if len(text) <= 8:
        return "已设置"
    return text[:3] + "…" + text[-4:]


def _strip_bearer(token: str) -> str:
    text = (token or "").strip()
    if text.lower().startswith("bearer "):
        return text[7:].strip()
    return text


def default_mcp_settings() -> dict:
    return {
        "pkulaw_enabled": False,
        "pkulaw_token": "",
        "pkulaw_url": PKULAW_DEFAULT_URL,
        "jufa_enabled": False,
        "jufa_api_key": "",
        "jufa_all_servers": False,
        "custom_mcp_json": "",
    }


def get_mcp_settings() -> dict:
    data = default_mcp_settings()
    raw = load_ai_prefs().get("mcp")
    if isinstance(raw, dict):
        for key in data:
            if key in raw:
                data[key] = raw[key]
    data["pkulaw_enabled"] = bool(data.get("pkulaw_enabled"))
    data["jufa_enabled"] = bool(data.get("jufa_enabled"))
    data["jufa_all_servers"] = bool(data.get("jufa_all_servers"))
    data["pkulaw_token"] = _strip_bearer(str(data.get("pkulaw_token") or ""))
    data["jufa_api_key"] = _strip_bearer(str(data.get("jufa_api_key") or ""))
    url = str(data.get("pkulaw_url") or "").strip() or PKULAW_DEFAULT_URL
    data["pkulaw_url"] = url
    data["custom_mcp_json"] = str(data.get("custom_mcp_json") or "")
    return data


def save_mcp_settings(settings: dict) -> None:
    cleaned = default_mcp_settings()
    cleaned.update(settings or {})
    cleaned["pkulaw_enabled"] = bool(cleaned.get("pkulaw_enabled"))
    cleaned["jufa_enabled"] = bool(cleaned.get("jufa_enabled"))
    cleaned["jufa_all_servers"] = bool(cleaned.get("jufa_all_servers"))
    cleaned["pkulaw_token"] = _strip_bearer(str(cleaned.get("pkulaw_token") or ""))
    cleaned["jufa_api_key"] = _strip_bearer(str(cleaned.get("jufa_api_key") or ""))
    cleaned["pkulaw_url"] = str(cleaned.get("pkulaw_url") or "").strip() or PKULAW_DEFAULT_URL
    cleaned["custom_mcp_json"] = str(cleaned.get("custom_mcp_json") or "").strip()
    if cleaned["custom_mcp_json"]:
        parse_custom_mcp_servers(cleaned["custom_mcp_json"])
    data = load_ai_prefs()
    data["mcp"] = cleaned
    save_ai_prefs(data)


def parse_custom_mcp_servers(text: str) -> dict:
    raw = (text or "").strip()
    if not raw:
        return {}
    try:
        parsed = json.loads(raw)
    except json.JSONDecodeError as exc:
        raise ValueError(f"自定义 MCP JSON 无法解析：{exc}") from exc
    if not isinstance(parsed, dict):
        raise ValueError("自定义 MCP JSON 必须是对象。")
    servers = parsed.get("mcpServers", parsed)
    if not isinstance(servers, dict):
        raise ValueError("自定义 MCP JSON 中的 mcpServers 必须是对象。")
    cleaned: dict = {}
    for name, conf in servers.items():
        key = str(name).strip()
        if not key or not isinstance(conf, dict):
            continue
        cleaned[key] = normalize_mcp_server(conf)
    return cleaned


def normalize_mcp_server(conf: dict) -> dict:
    item = dict(conf)
    kind = str(item.get("type") or "").strip().lower()
    if kind in {"streamable-http", "streamable_http"}:
        item["type"] = "http"
        kind = "http"
    if item.get("url") and not kind and not item.get("command"):
        item["type"] = "http"
    return item


def _http_mcp_server(url: str, token: str) -> dict:
    return {
        "type": "http",
        "url": url,
        "headers": {"Authorization": f"Bearer {token}"},
    }


def build_mcp_servers(settings: Optional[dict] = None) -> dict:
    cfg = settings or get_mcp_settings()
    servers: dict = {}
    if cfg.get("pkulaw_enabled") and cfg.get("pkulaw_token"):
        servers["pkulaw-search"] = _http_mcp_server(
            str(cfg.get("pkulaw_url") or PKULAW_DEFAULT_URL),
            str(cfg["pkulaw_token"]),
        )
    if cfg.get("jufa_enabled") and cfg.get("jufa_api_key"):
        pairs = list(JUFA_CORE_SERVERS)
        if cfg.get("jufa_all_servers"):
            pairs.extend(JUFA_EXTRA_SERVERS)
        for name, url in pairs:
            servers[name] = _http_mcp_server(url, str(cfg["jufa_api_key"]))
    custom = parse_custom_mcp_servers(str(cfg.get("custom_mcp_json") or ""))
    for name, conf in custom.items():
        if name not in servers:
            servers[name] = normalize_mcp_server(conf)
    return servers


def write_mcp_config_file(settings: Optional[dict] = None) -> Optional[Path]:
    servers = build_mcp_servers(settings)
    if not servers:
        if MCP_CONFIG_PATH.exists():
            try:
                MCP_CONFIG_PATH.unlink()
            except OSError:
                pass
        return None
    AI_HOME.mkdir(parents=True, exist_ok=True)
    MCP_CONFIG_PATH.write_text(
        json.dumps({"mcpServers": servers}, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    try:
        os.chmod(MCP_CONFIG_PATH, stat.S_IRUSR | stat.S_IWUSR)
    except Exception:
        pass
    return MCP_CONFIG_PATH


def mcp_status_bits(settings: Optional[dict] = None) -> list[str]:
    cfg = settings or get_mcp_settings()
    bits: list[str] = []
    if cfg.get("pkulaw_enabled") and cfg.get("pkulaw_token"):
        bits.append("北大法宝")
    if cfg.get("jufa_enabled") and cfg.get("jufa_api_key"):
        bits.append("聚法" + ("全部" if cfg.get("jufa_all_servers") else "案例/法规"))
    custom = str(cfg.get("custom_mcp_json") or "").strip()
    if custom:
        try:
            extra = parse_custom_mcp_servers(custom)
            if extra:
                bits.append(f"自定义 {len(extra)} 项")
        except ValueError:
            bits.append("自定义 MCP 无效")
    return bits


def mcp_allowed_tools(servers: dict) -> list[str]:
    tools: list[str] = []
    for name in servers:
        safe = "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in str(name))
        tools.append(f"mcp__{safe}__*")
    return tools


def find_claude_bin() -> Optional[Path]:
    names = ["claude"]
    if sys.platform.startswith("win"):
        names = ["claude.exe", "claude.cmd", "claude"]
    search_dirs: list[Path] = []
    path_env = os.environ.get("PATH") or ""
    for part in path_env.split(os.pathsep):
        if part.strip():
            search_dirs.append(Path(part.strip()))
    home = Path.home()
    extra = [
        home / ".local" / "bin",
        home / ".claude" / "local",
        Path("/usr/local/bin"),
        Path("/opt/homebrew/bin"),
        home / "AppData" / "Roaming" / "npm",
        home / "AppData" / "Local" / "npm",
        Path(os.environ.get("APPDATA") or "") / "npm",
    ]
    search_dirs.extend(extra)
    seen: set[str] = set()
    for folder in search_dirs:
        try:
            folder = folder.expanduser()
        except Exception:
            continue
        key = str(folder)
        if not key or key in seen:
            continue
        seen.add(key)
        for name in names:
            cand = folder / name
            if cand.is_file():
                return cand
    which = shutil.which("claude")
    if which:
        return Path(which)
    return None


def find_python_for_scripts() -> Optional[str]:
    return sys.executable


def skill_runner_argv() -> list[str]:
    if getattr(sys, "frozen", False):
        return [sys.executable, "--run-legal-script"]
    app = Path(__file__).resolve().parent / "pdf_shrink.py"
    return [sys.executable, str(app), "--run-legal-script"]


def write_skill_launcher(session_dir: Path) -> Path:
    argv = skill_runner_argv()
    if sys.platform.startswith("win"):
        launcher = session_dir / "run_legal_skill.bat"
        quoted = " ".join(f'"{part}"' for part in argv)
        launcher.write_text(f"@echo off\r\n{quoted} %*\r\n", encoding="utf-8")
        return launcher
    launcher = session_dir / "run_legal_skill"
    quoted = " ".join(shlex.quote(part) for part in argv)
    launcher.write_text(f"#!/bin/sh\nexec {quoted} \"$@\"\n", encoding="utf-8")
    launcher.chmod(0o755)
    return launcher


def run_legal_script(argv: Sequence[str]) -> int:
    import runpy

    if not argv:
        print("用法: --run-legal-script <脚本名> [参数...]")
        return 2
    name = Path(str(argv[0])).name
    if name not in LEGAL_SCRIPT_NAMES:
        print("不支持的脚本:", name)
        return 2
    skill = bundled_skill_dir()
    if skill is None:
        print("未找到内置律师助手 skill。")
        return 2
    script = skill / "scripts" / name
    if not script.is_file():
        print("未找到脚本:", script)
        return 2
    sys.argv = [str(script), *[str(x) for x in argv[1:]]]
    try:
        runpy.run_path(str(script), run_name="__main__")
    except SystemExit as exc:
        code = exc.code
        if code is None:
            return 0
        if isinstance(code, int):
            return code
        return 1
    return 0


def _skill_fingerprint(src: Path) -> str:
    parts: list[str] = []
    for path in sorted(src.rglob("*")):
        if not path.is_file():
            continue
        if path.name == ".DS_Store" or path.suffix == ".pyc" or "__pycache__" in path.parts:
            continue
        st = path.stat()
        parts.append(f"{path.relative_to(src).as_posix()}:{st.st_mtime_ns}:{st.st_size}")
    return hashlib.sha256("\n".join(parts).encode("utf-8")).hexdigest()


def _copy_skill_tree(src: Path, dest: Path) -> None:
    dest.parent.mkdir(parents=True, exist_ok=True)
    tmp = dest.parent / f".{dest.name}.tmp"
    if tmp.exists():
        shutil.rmtree(tmp)
    shutil.copytree(
        src,
        tmp,
        ignore=shutil.ignore_patterns(".DS_Store", "__pycache__", "*.pyc"),
    )
    backup = dest.parent / f".{dest.name}.bak"
    if backup.exists():
        shutil.rmtree(backup)
    if dest.exists():
        dest.rename(backup)
    tmp.rename(dest)
    if backup.exists():
        shutil.rmtree(backup)


def prepare_skill_plugin(*, force: bool = False) -> Path:
    """把内置 skill 装成会话插件。受限模式下只有 --plugin-dir 能注册该技能。"""
    src = bundled_skill_dir()
    if src is None:
        raise FileNotFoundError("未找到内置律师助手 skill（skills/legal-assistant）。")
    PLUGIN_DIR.mkdir(parents=True, exist_ok=True)
    manifest_dir = PLUGIN_DIR / ".claude-plugin"
    manifest_dir.mkdir(parents=True, exist_ok=True)
    manifest = {
        "name": PLUGIN_NAME,
        "version": "1.0.0",
        "description": "PDF律卷王内置律师助手",
    }
    (manifest_dir / "plugin.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    dest = PLUGIN_DIR / "skills" / SKILL_NAME
    if force or not dest.joinpath("SKILL.md").is_file():
        _copy_skill_tree(src, dest)
    elif _skill_fingerprint(src) != _skill_fingerprint(dest):
        _copy_skill_tree(src, dest)
    return PLUGIN_DIR


def prepare_claude_home(*, force: bool = False) -> Path:
    """把内置 skill 安装到独立配置目录，避免改动用户自己的 ~/.claude。"""
    src = bundled_skill_dir()
    if src is None:
        raise FileNotFoundError("未找到内置律师助手 skill（skills/legal-assistant）。")
    with _SKILL_LOCK:
        CLAUDE_CONFIG_DIR.mkdir(parents=True, exist_ok=True)
        skill_dest = CLAUDE_CONFIG_DIR / "skills" / SKILL_NAME
        fingerprint = _skill_fingerprint(src)
        stamp_ok = (
            skill_dest.joinpath("SKILL.md").is_file()
            and SKILL_STAMP_PATH.is_file()
            and SKILL_STAMP_PATH.read_text(encoding="utf-8").strip() == fingerprint
        )
        if force or not stamp_ok:
            _copy_skill_tree(src, skill_dest)
            SKILL_STAMP_PATH.write_text(fingerprint + "\n", encoding="utf-8")
        prepare_skill_plugin(force=force or not stamp_ok)
        settings = {
            "env": {
                "CLAUDE_CODE_DISABLE_NONESSENTIAL_TRAFFIC": "1",
            }
        }
        settings_path = CLAUDE_CONFIG_DIR / "settings.json"
        settings_path.write_text(
            json.dumps(settings, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        return skill_dest


def runtime_status() -> AiRuntimeStatus:
    notes: list[str] = []
    claude = find_claude_bin()
    if claude is None:
        notes.append("未找到本机 AI 运行环境。请先安装后再使用 AI 助手。")
    skill_src = bundled_skill_dir()
    skill_ready = False
    if skill_src is None:
        notes.append("程序内未找到律师助手 skill。")
    else:
        try:
            prepare_claude_home()
            skill_ready = (CLAUDE_CONFIG_DIR / "skills" / SKILL_NAME / "SKILL.md").is_file()
        except Exception as exc:
            notes.append(f"准备 skill 失败：{exc}")
    key = get_api_key()
    if not key:
        notes.append("尚未填写 DeepSeek API Key。")
    python_path = find_python_for_scripts()
    if not python_path:
        notes.append("未找到 Python，生成 Word 文书时可能失败。")
    return AiRuntimeStatus(
        claude_path=claude,
        skill_src=skill_src,
        skill_ready=skill_ready,
        has_api_key=bool(key),
        python_path=python_path,
        notes=notes,
    )


def _safe_stem(name: str) -> str:
    cleaned = "".join(ch if ch.isalnum() or ch in "-_." else "_" for ch in name)
    return cleaned.strip("._") or "material"


def _password_candidates(passwords: Optional[Sequence[str]] = None, password: str = "") -> list[str]:
    found: list[str] = []
    for item in [password, *(passwords or [])]:
        text = str(item or "")
        if text and text not in found:
            found.append(text)
    return found


def _unlock_pdf(doc, passwords: Sequence[str]) -> bool:
    if not (doc.is_encrypted or doc.needs_pass):
        return True
    for item in passwords:
        try:
            if doc.authenticate(item):
                return True
        except Exception:
            continue
    return False


def extract_pdf_text(
    path: Path,
    password: str = "",
    passwords: Optional[Sequence[str]] = None,
) -> tuple[str, str]:
    """返回 (文本, 说明)。扫描件可能几乎没有文字。"""
    try:
        import pymupdf
    except ImportError:
        return "", "缺少 pymupdf，无法抽取 PDF 文本。"
    try:
        doc = pymupdf.open(path)
    except Exception as exc:
        return "", f"无法打开：{exc}"
    try:
        if not _unlock_pdf(doc, _password_candidates(passwords, password)):
            return "", "PDF 有打开密码，未能抽取文本。"
        parts: list[str] = []
        empty_pages = 0
        for i, page in enumerate(doc, start=1):
            text = (page.get_text("text") or "").strip()
            if not text:
                empty_pages += 1
            parts.append(f"===== 第 {i} 页 =====\n{text}")
        note = ""
        if empty_pages:
            note = (
                f"{empty_pages}/{doc.page_count} 页几乎没有可抽取文字，可能是扫描件。"
                "请直接阅读 PDF 副本，由助手自行判断如何处理。"
            )
        return "\n\n".join(parts).strip(), note
    finally:
        doc.close()


def copy_pdf_into_session(
    path: Path,
    dest: Path,
    passwords: Sequence[str],
) -> str:
    """把 PDF 复制到会话目录；能打开时尽量存成无密码副本，便于后续阅读。"""
    try:
        import pymupdf
    except ImportError:
        shutil.copy2(path, dest)
        return "已复制原 PDF。"
    try:
        doc = pymupdf.open(path)
    except Exception:
        shutil.copy2(path, dest)
        return "已复制原 PDF。"
    try:
        if not _unlock_pdf(doc, passwords):
            shutil.copy2(path, dest)
            return "PDF 有打开密码，已复制原文件，但未能解密。"
        dest.parent.mkdir(parents=True, exist_ok=True)
        doc.save(dest, encryption=pymupdf.PDF_ENCRYPT_NONE)
        return ""
    except Exception:
        shutil.copy2(path, dest)
        return "已复制原 PDF。"
    finally:
        doc.close()


def _new_session_dir() -> Path:
    root = AI_HOME / "sessions"
    root.mkdir(parents=True, exist_ok=True)
    for _ in range(20):
        stamp = time.strftime("%Y%m%d-%H%M%S") + f"-{os.getpid()}-{time.time_ns() % 100000}"
        session_dir = root / stamp
        try:
            session_dir.mkdir(parents=False, exist_ok=False)
            return session_dir
        except FileExistsError:
            time.sleep(0.01)
    raise RuntimeError("无法创建 AI 会话目录。")


def prepare_session(
    user_request: str,
    materials: Iterable[Path],
    output_dir: Path,
    *,
    password: str = "",
    passwords: Optional[Sequence[str]] = None,
) -> tuple[Path, list[str]]:
    session_dir = _new_session_dir()
    materials_dir = session_dir / "materials"
    materials_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)
    write_skill_launcher(session_dir)
    secret_list = _password_candidates(passwords, password)

    notes: list[str] = []
    material_lines: list[str] = []
    used_names: set[str] = set()
    copied = 0
    for raw in materials:
        path = Path(raw).expanduser()
        if not path.is_file():
            notes.append(f"跳过不存在的文件：{path}")
            continue
        stem = _safe_stem(path.stem)
        name = stem
        n = 2
        while name.lower() in used_names:
            name = f"{stem}_{n}"
            n += 1
        used_names.add(name.lower())
        suffix = path.suffix.lower()
        material_lines.append(f"- 材料：{name}{suffix or ''}")
        if suffix == ".pdf":
            pdf_dest = materials_dir / f"{name}.pdf"
            copy_note = copy_pdf_into_session(path, pdf_dest, secret_list)
            if copy_note:
                notes.append(f"{path.name}：{copy_note}")
            text, note = extract_pdf_text(path, passwords=secret_list)
            txt_path = materials_dir / f"{name}.txt"
            header = f"来源材料：{name}.pdf\n"
            if note:
                header += f"说明：{note}\n"
                notes.append(f"{path.name}：{note}")
            txt_path.write_text(header + "\n" + (text or "（未能抽取到文本）") + "\n", encoding="utf-8")
            material_lines.append(f"  PDF 副本：materials/{name}.pdf")
            material_lines.append(f"  抽取文本：materials/{name}.txt")
            copied += 1
        else:
            dest = materials_dir / f"{name}{path.suffix}"
            try:
                shutil.copy2(path, dest)
                material_lines.append(f"  副本：materials/{dest.name}")
                copied += 1
            except Exception as exc:
                notes.append(f"复制 {path.name} 失败：{exc}")

    if materials and copied == 0:
        notes.append("列表中的文件都没能复制进本次会话。")
    materials_block = "\n".join(material_lines) if material_lines else "（本次没有附带案件材料）"
    mcp_bits = mcp_status_bits()
    if mcp_bits:
        mcp_block = (
            "本次已接入法律检索 MCP：" + "、".join(mcp_bits) + "。\n"
            "检索法条、案例、核验效力时，优先调用这些 MCP 工具，不要只凭记忆引用。\n"
            "正式引用前尽量读取详情，核对法规名称、条文、案号、法院、日期和效力状态。\n"
            "MCP 没有返回或无法核验的内容，必须明确标注未能核验，不要编造。"
        )
    else:
        mcp_block = (
            "本次没有接入北大法宝或聚法 MCP。\n"
            "引用法条和案例时必须尽量通过公开来源核验；无法核验的内容要明确标注，不要编造。"
        )
    runner = r".\run_legal_skill.bat" if sys.platform.startswith("win") else "./run_legal_skill"
    claude_md = f"""# PDF律卷王 AI 助手工作说明

你正在 PDF律卷王 中协助律师办案。必须使用已注册的 legal-assistant 技能（律师助手）。

## 本次任务

{user_request.strip()}

## 案件材料

{materials_block}

请先阅读 `materials/` 目录中的文本和副本，再检索、起草。不要改写 `materials/` 中的材料。
只能使用本会话目录和输出目录中的文件。禁止搜索、列举或读取这两个目录以外的路径，禁止使用 mdfind、locate 或全盘 find。

## 材料阅读

- 优先使用已经抽取的文本，以及可直接阅读的 Word / PDF / 图片。
- 扫描件没有抽出文字时，直接阅读 `materials/` 中的 PDF 或图片副本，由你自行判断如何处理。
- 不要调用本机 OCR，不要使用 tesseract，也不要用 strings、tail 去拆 PDF。
- 读不到的内容必须在最终回复中说明，不要编造卷宗内容。

## 法律检索

{mcp_block}

## 输出要求

- 需要交付的 Word 文书一律保存到：`{output_dir}`
- 中间草稿请放在当前会话目录，不要把 draft 文件当作最终交付。
- 生成公文格式 Word 时，只使用下面的启动命令：
  `{runner} create_legal_document.py` <文书类型> <内容JSON> <输出docx>
  `{runner} format_document.py` <输入docx> <输出docx>
- 先查看模板：`{runner} create_legal_document.py --list`
- 工作过程中的 JSON 草稿可放在当前会话目录。
- 最终回复用中文，说明做了什么、生成了哪些文件、哪些法条或案例未能核验，以及哪些扫描件未能读出内容。
- 只在本会话目录和上述输出目录内写文件。
"""
    (session_dir / "CLAUDE.md").write_text(claude_md, encoding="utf-8")
    (session_dir / "output").mkdir(exist_ok=True)
    return session_dir, notes


def _claude_env(api_key: str) -> dict[str, str]:
    env = os.environ.copy()
    env["ANTHROPIC_BASE_URL"] = DEEPSEEK_BASE_URL
    env["ANTHROPIC_AUTH_TOKEN"] = api_key
    env["ANTHROPIC_API_KEY"] = api_key
    env["ANTHROPIC_MODEL"] = DEEPSEEK_MODEL
    env["ANTHROPIC_DEFAULT_OPUS_MODEL"] = DEEPSEEK_MODEL
    env["ANTHROPIC_DEFAULT_SONNET_MODEL"] = DEEPSEEK_MODEL
    env["ANTHROPIC_DEFAULT_HAIKU_MODEL"] = "deepseek-flash"
    env["CLAUDE_CODE_SUBAGENT_MODEL"] = "deepseek-flash"
    env["CLAUDE_CODE_EFFORT_LEVEL"] = "max"
    env["CLAUDE_CODE_AUTO_COMPACT_WINDOW"] = "786432"
    env["CLAUDE_CODE_DISABLE_NONESSENTIAL_TRAFFIC"] = "1"
    env["CLAUDE_CONFIG_DIR"] = str(CLAUDE_CONFIG_DIR)
    extra_bins = [
        str(Path.home() / ".local" / "bin"),
        "/usr/local/bin",
        "/opt/homebrew/bin",
    ]
    env["PATH"] = os.pathsep.join(extra_bins + [env.get("PATH") or ""])
    return env


def _as_int(value: object) -> int:
    try:
        return max(0, int(value or 0))
    except (TypeError, ValueError):
        return 0


def usage_from_mapping(data: object) -> TokenUsage:
    if not isinstance(data, dict):
        return TokenUsage()
    details = data.get("output_tokens_details")
    if not isinstance(details, dict):
        details = {}
    return TokenUsage(
        input_tokens=_as_int(data.get("input_tokens", data.get("inputTokens"))),
        output_tokens=_as_int(data.get("output_tokens", data.get("outputTokens"))),
        cache_read_tokens=_as_int(
            data.get("cache_read_input_tokens", data.get("cacheReadInputTokens"))
        ),
        cache_creation_tokens=_as_int(
            data.get("cache_creation_input_tokens", data.get("cacheCreationInputTokens"))
        ),
        thinking_tokens=_as_int(details.get("thinking_tokens", data.get("thinkingTokens"))),
    )


def usage_from_result(obj: dict) -> TokenUsage:
    usage = usage_from_mapping(obj.get("usage"))
    if usage.total:
        return usage
    model_usage = obj.get("modelUsage")
    if isinstance(model_usage, dict):
        total = TokenUsage()
        for item in model_usage.values():
            total.add(usage_from_mapping(item))
        if total.total:
            return total
    return usage


def describe_tool_progress(block: dict) -> str:
    name = str(block.get("name") or "")
    payload = block.get("input") if isinstance(block.get("input"), dict) else {}
    if name == "Skill":
        return "正在加载律师助手技能…"
    if name == "Read":
        return "正在阅读：" + Path(str(payload.get("file_path") or "材料")).name
    if name in {"Write", "Edit"}:
        return "正在写入文书…"
    if name in {"Glob", "Grep"}:
        return "正在查找会话中的材料…"
    if name.startswith("mcp__"):
        return "正在检索法律法规…"
    if name == "Bash":
        command = str(payload.get("command") or "")
        if "run_legal_skill" in command:
            return "正在生成 Word 文书…"
        return "正在处理案件材料…"
    if name:
        return "正在继续处理…"
    return ""


def _is_noisy_runtime_warning(text: str) -> bool:
    lowered = text.lower()
    return (
        "no stdin data received" in lowered
        or "unrecognized_model" in lowered
        or "if piping from a slow command" in lowered
    )


def format_token_usage(usage: Optional[TokenUsage]) -> str:
    if usage is None or usage.total <= 0:
        return ""
    parts = [
        f"输入 {usage.input_tokens:,}",
        f"输出 {usage.output_tokens:,}",
    ]
    if usage.thinking_tokens:
        parts[-1] += f"（含思考 {usage.thinking_tokens:,}）"
    cache = usage.cache_read_tokens + usage.cache_creation_tokens
    if cache:
        parts.append(f"缓存 {cache:,}")
    parts.append(f"合计 {usage.total:,}")
    return "本次消耗 token：" + "，".join(parts)


def _extract_stream_text(obj: dict) -> str:
    kind = str(obj.get("type") or "")
    if kind == "assistant":
        message = obj.get("message") or {}
        content = message.get("content") if isinstance(message, dict) else None
        texts: list[str] = []
        if isinstance(content, list):
            for block in content:
                if isinstance(block, dict) and block.get("type") == "text":
                    text = str(block.get("text") or "").strip()
                    if text:
                        texts.append(text)
        elif isinstance(content, str) and content.strip():
            texts.append(content.strip())
        return "\n".join(texts)
    if kind == "result":
        result = obj.get("result")
        if isinstance(result, str):
            return result.strip()
    if kind == "content_block_delta":
        delta = obj.get("delta") or {}
        if isinstance(delta, dict) and delta.get("type") == "text_delta":
            return str(delta.get("text") or "")
    return ""


def _is_draft_output(path: Path) -> bool:
    stem = path.stem.lower()
    return stem.startswith("draft") or stem.endswith("_draft") or "draft_" in stem


def collect_outputs(output_dir: Path, since_ts: float) -> list[Path]:
    found: list[Path] = []
    if not output_dir.is_dir():
        return found
    for path in output_dir.rglob("*"):
        if not path.is_file():
            continue
        if path.suffix.lower() not in {".docx", ".doc"}:
            continue
        try:
            if path.stat().st_mtime + 1 < since_ts:
                continue
        except OSError:
            continue
        found.append(path)
    found.sort(key=lambda p: (_is_draft_output(p), -p.stat().st_mtime, p.name.lower()))
    return found


class AiJob:
    """可取消的 Claude Code 后台任务。"""

    def __init__(self) -> None:
        self._proc: Optional[subprocess.Popen] = None
        self._lock = threading.Lock()
        self.cancelled = False

    def cancel(self) -> None:
        self.cancelled = True
        with self._lock:
            proc = self._proc
        if proc and proc.poll() is None:
            try:
                if sys.platform.startswith("win"):
                    proc.terminate()
                else:
                    os.killpg(proc.pid, signal.SIGTERM)
            except Exception:
                try:
                    proc.terminate()
                except Exception:
                    pass

    def run(
        self,
        user_request: str,
        materials: Iterable[Path],
        output_dir: Path,
        *,
        password: str = "",
        passwords: Optional[Sequence[str]] = None,
        timeout_sec: int = DEFAULT_TIMEOUT_SEC,
        on_progress: Optional[ProgressCb] = None,
    ) -> AiRunResult:
        def progress(msg: str) -> None:
            if on_progress:
                on_progress(msg)

        api_key = get_api_key()
        if not api_key:
            return AiRunResult(False, "", output_dir, [], "尚未填写 DeepSeek API Key。")
        claude = find_claude_bin()
        if claude is None:
            return AiRunResult(
                False,
                "",
                output_dir,
                [],
                "未找到本机 AI 运行环境。请先完成本机 AI 组件安装。",
            )
        try:
            skill_dir = prepare_claude_home()
            plugin_dir = prepare_skill_plugin()
        except Exception as exc:
            return AiRunResult(False, "", output_dir, [], str(exc))

        session_dir, notes = prepare_session(
            user_request,
            materials,
            output_dir,
            password=password,
            passwords=passwords,
        )
        for note in notes:
            progress(note)

        mcp_servers = build_mcp_servers()
        mcp_config = write_mcp_config_file()
        launcher = session_dir / (
            "run_legal_skill.bat" if sys.platform.startswith("win") else "run_legal_skill"
        )
        allowed = [
            "Read",
            "Write",
            "Edit",
            "Glob",
            "Grep",
            "Skill",
            "ToolSearch",
            "WebSearch",
            "WebFetch",
            "Bash(./run_legal_skill *)",
            "Bash(run_legal_skill *)",
            "Bash(./run_legal_skill.bat *)",
            "Bash(run_legal_skill.bat *)",
            f"Bash({launcher} *)",
        ]
        allowed.extend(mcp_allowed_tools(mcp_servers))
        prompt = (
            "请立即使用已注册的 legal-assistant 技能完成本次任务。"
            "先阅读当前目录 CLAUDE.md 与 materials/ 中的案件材料，"
            f"把需要交付的 Word 保存到 {output_dir} 。"
            "不要搜索本会话目录和输出目录以外的文件。"
            "优先使用已抽取文本；扫描件请直接阅读 PDF 或图片副本，不要调用本机 OCR。"
            "完成后用中文汇报结果。"
        )
        if mcp_servers:
            prompt += "检索和核验法条、案例时优先使用已接入的法律检索 MCP。"
            progress("已接入法律检索 MCP：" + "、".join(mcp_status_bits()))
        cmd = [
            str(claude),
            "-p",
            prompt,
            "--restricted",
            "--tools",
            "Read,Write,Edit,Glob,Grep,Bash,Skill,ToolSearch,WebSearch,WebFetch",
            "--output-format",
            "stream-json",
            "--verbose",
            "--permission-mode",
            "dontAsk",
            "--permission-prompts",
            "none",
            "--allowedTools",
            ",".join(allowed),
            "--disallowedTools",
            "Bash(tesseract *),Bash(strings *),Bash(tail *),Bash(python *),Bash(python3 *),Bash(mdfind *),Bash(find *)",
            "--plugin-dir",
            str(plugin_dir),
            "--add-dir",
            str(session_dir),
            "--add-dir",
            str(skill_dir),
            "--add-dir",
            str(plugin_dir),
            "--add-dir",
            str(output_dir),
        ]
        if mcp_config is not None:
            cmd.extend(["--mcp-config", str(mcp_config), "--strict-mcp-config"])
        progress("正在启动 AI 助手…")
        started = time.time()
        reply_chunks: list[str] = []
        last_assistant = ""
        final_reply = ""
        usage = TokenUsage()
        seen_usage_ids: set[str] = set()
        stderr_chunks: list[str] = []
        try:
            proc = subprocess.Popen(
                cmd,
                cwd=str(session_dir),
                env=_claude_env(api_key),
                stdin=subprocess.DEVNULL,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                encoding="utf-8",
                errors="replace",
                bufsize=1,
                start_new_session=not sys.platform.startswith("win"),
            )
        except Exception as exc:
            return AiRunResult(False, "", output_dir, [], f"无法启动 AI 助手：{exc}")

        with self._lock:
            self._proc = proc

        def _read_stderr() -> None:
            if not proc.stderr:
                return
            for line in proc.stderr:
                stderr_chunks.append(line)
                text = line.strip()
                if text and not _is_noisy_runtime_warning(text):
                    progress(text[:300])

        err_thread = threading.Thread(target=_read_stderr, daemon=True)
        err_thread.start()

        stdout_q: queue.Queue[Optional[str]] = queue.Queue()

        def _read_stdout() -> None:
            try:
                if proc.stdout is None:
                    return
                for line in proc.stdout:
                    stdout_q.put(line)
            finally:
                stdout_q.put(None)

        out_thread = threading.Thread(target=_read_stdout, daemon=True)
        out_thread.start()
        last_progress_at = time.time()

        def note_progress(msg: str) -> None:
            nonlocal last_progress_at
            last_progress_at = time.time()
            progress(msg)

        try:
            while True:
                if self.cancelled:
                    self.cancel()
                    break
                if timeout_sec and (time.time() - started) > timeout_sec:
                    self.cancel()
                    return AiRunResult(
                        False,
                        (final_reply or last_assistant or "\n".join(reply_chunks)).strip(),
                        output_dir,
                        collect_outputs(output_dir, started),
                        f"超过 {timeout_sec // 60} 分钟仍未完成，已停止。",
                        session_dir,
                        usage,
                    )
                try:
                    line = stdout_q.get(timeout=1.0)
                except queue.Empty:
                    if time.time() - last_progress_at >= 8:
                        elapsed = int(time.time() - started)
                        note_progress(f"仍在处理，已用时 {elapsed} 秒…")
                    continue
                if line is None:
                    break
                raw = line.strip()
                if not raw:
                    continue
                try:
                    obj = json.loads(raw)
                except json.JSONDecodeError:
                    reply_chunks.append(raw)
                    note_progress(raw[:300])
                    continue
                if not isinstance(obj, dict):
                    continue
                text = _extract_stream_text(obj)
                kind = str(obj.get("type") or "")
                if kind == "result":
                    if text:
                        final_reply = text
                    result_usage = usage_from_result(obj)
                    if result_usage.total:
                        usage = result_usage
                elif kind == "assistant":
                    message = obj.get("message") if isinstance(obj.get("message"), dict) else {}
                    msg_id = str(message.get("id") or obj.get("uuid") or "")
                    msg_usage = usage_from_mapping(message.get("usage") or obj.get("usage"))
                    if msg_id and msg_id not in seen_usage_ids and msg_usage.total:
                        seen_usage_ids.add(msg_id)
                        usage.add(msg_usage)
                    content = message.get("content") if isinstance(message, dict) else None
                    if isinstance(content, list):
                        for block in content:
                            if isinstance(block, dict) and block.get("type") == "tool_use":
                                tip = describe_tool_progress(block)
                                if tip:
                                    note_progress(tip)
                    if text:
                        last_assistant = text
                        preview = text.replace("\n", " ").strip()
                        if preview:
                            note_progress(preview[:160])
                elif kind == "content_block_delta" and text:
                    last_assistant += text
            remain = 60.0
            if timeout_sec:
                remain = max(45.0, timeout_sec - (time.time() - started) + 45.0)
            code = proc.wait(timeout=remain)
        except Exception as exc:
            self.cancel()
            return AiRunResult(
                False,
                (final_reply or last_assistant or "\n".join(reply_chunks)).strip(),
                output_dir,
                collect_outputs(output_dir, started),
                f"运行 AI 助手时出错：{exc}",
                session_dir,
                usage,
            )
        finally:
            with self._lock:
                self._proc = None

        reply = (final_reply or last_assistant or "\n".join(reply_chunks)).strip()
        outputs = collect_outputs(output_dir, started)
        session_outputs = collect_outputs(session_dir / "output", started)
        session_outputs.extend(
            p
            for p in collect_outputs(session_dir, started)
            if p.suffix.lower() in {".docx", ".doc"} and p not in session_outputs
        )
        for path in session_outputs:
            if path not in outputs:
                dest = output_dir / path.name
                try:
                    if path.resolve() != dest.resolve():
                        shutil.copy2(path, dest)
                        outputs.append(dest)
                except Exception:
                    outputs.append(path)

        if self.cancelled:
            return AiRunResult(False, reply, output_dir, outputs, "已停止。", session_dir, usage)
        if code != 0:
            err = "".join(stderr_chunks).strip() or reply or f"AI 助手退出码 {code}"
            return AiRunResult(False, reply, output_dir, outputs, err[:2000], session_dir, usage)
        if not reply:
            reply = "助手已完成，但没有返回文字说明。请查看输出目录中的文件。"
        return AiRunResult(True, reply, output_dir, outputs, "", session_dir, usage)


def default_output_dir(preferred: Optional[Path], materials: Iterable[Path]) -> Path:
    if preferred:
        path = Path(preferred).expanduser()
        path.mkdir(parents=True, exist_ok=True)
        return path
    for item in materials:
        parent = Path(item).expanduser().resolve().parent
        if parent.is_dir():
            dest = parent / "PDF律卷王-AI文书"
            dest.mkdir(parents=True, exist_ok=True)
            return dest
    dest = AI_HOME / "output"
    dest.mkdir(parents=True, exist_ok=True)
    return dest


def self_check_text() -> str:
    st = runtime_status()
    lines = [
        f"Claude Code：{st.claude_path or '未找到'}",
        f"内置 skill：{st.skill_src or '未找到'}",
        f"skill 已就绪：{'是' if st.skill_ready else '否'}",
        f"DeepSeek API Key：{mask_api_key(get_api_key())}",
        f"脚本用 Python：{st.python_path or '未找到'}",
        f"独立配置目录：{CLAUDE_CONFIG_DIR}",
        "法律检索 MCP：" + ("、".join(mcp_status_bits()) or "未配置"),
    ]
    lines.extend(st.notes)
    return "\n".join(lines)
