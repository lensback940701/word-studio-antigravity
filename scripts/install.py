#!/usr/bin/env python3
"""Shared reversible installer. Run through install.ps1 or install.sh."""
from __future__ import annotations

import argparse
from datetime import datetime, timezone
import json
import os
from pathlib import Path
import shutil
import stat
import subprocess
import sys
import uuid

ROOT = Path(__file__).resolve().parent.parent
PLUGIN_NAME = "word-studio"
IGNORE = shutil.ignore_patterns(
    ".git", ".venv", "node_modules", "__pycache__", "*.pyc", ".DS_Store", "data"
)


def is_reparse_point(path: Path) -> bool:
    """Detect Windows junctions on Python 3.10/3.11 as well as newer versions."""
    try:
        attributes = getattr(path.lstat(), "st_file_attributes", 0)
    except FileNotFoundError:
        return False
    return bool(attributes & getattr(stat, "FILE_ATTRIBUTE_REPARSE_POINT", 0x400))


def validate_target(target: Path, source: Path, *, uninstall: bool = False) -> Path:
    """Refuse broad paths, source-tree overlap, links, unrelated directories."""
    raw = target.expanduser().absolute()
    for part in (raw, *raw.parents):
        if part.is_symlink() or is_reparse_point(part):
            raise ValueError(f"安装目录及其父目录不能是符号链接或目录联接: {part}")
    resolved = raw.resolve()
    source = source.resolve()
    home = Path.home().resolve()
    forbidden = {home, Path(resolved.anchor), source, source.parent}
    if resolved in forbidden or resolved in home.parents:
        raise ValueError(f"拒绝使用过于宽泛的安装目录: {resolved}")
    if source.is_relative_to(resolved) or resolved.is_relative_to(source):
        raise ValueError("安装目录不能与源文件目录重叠。")
    if resolved.exists():
        if not resolved.is_dir():
            raise ValueError(f"安装路径不是目录: {resolved}")
        manifest = resolved / "plugin.json"
        if any(resolved.iterdir()):
            try:
                identity = json.loads(manifest.read_text(encoding="utf-8"))
            except (OSError, ValueError):
                raise ValueError(f"目录包含其他文件，且不是已安装的 Word Studio: {resolved}") from None
            if not isinstance(identity, dict) or identity.get("name") != PLUGIN_NAME:
                raise ValueError(f"拒绝覆盖或删除其他插件目录: {resolved}")
        elif uninstall:
            raise ValueError(f"空目录不是已安装的 Word Studio: {resolved}")
    return resolved


def write_config(target: Path, venv_python: Path) -> None:
    config = {"mcpServers": {"word_studio": {
        "command": str(venv_python),
        "args": ["${PLUGIN_ROOT}/server/server.py", "--data-dir=${PLUGIN_DATA}"],
    }}}
    (target / "mcp_config.json").write_text(
        json.dumps(config, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )


def run_checked(args: list[str]) -> None:
    # Paths are passed as arguments, never interpolated into executable code.
    subprocess.run(args, check=True)


def install(target: Path, source: Path, *, use_china_mirror: bool = False) -> Path | None:
    source = source.resolve()
    manifest = json.loads((source / "plugin.json").read_text(encoding="utf-8"))
    if manifest.get("name") != PLUGIN_NAME:
        raise ValueError("源文件不是 Word Studio 插件。请完整解压后重试。")
    for required in ("requirements.txt", "server/server.py", "ui/dist/app.html"):
        if not (source / required).is_file():
            raise ValueError(f"缺少必要文件: {required}。请完整解压后重试。")
    target = validate_target(target, source)
    target.parent.mkdir(parents=True, exist_ok=True)
    backup: Path | None = None
    if target.exists():
        stamp = datetime.now(timezone.utc).strftime("%Y%m%d-%H%M%S")
        # Keep plugin manifests outside Antigravity's immediate discovery folder.
        backup_root = (
            target.parent.parent / "word-studio-backups"
            if target.parent.name == "plugins"
            else target.parent / ".word-studio-backups"
        )
        if backup_root.is_symlink() or is_reparse_point(backup_root):
            raise ValueError(f"备份目录不能是符号链接或目录联接: {backup_root}")
        backup_root.mkdir(parents=True, exist_ok=True)
        backup = backup_root / f"{target.name}.backup-{stamp}-{uuid.uuid4().hex[:6]}"
        target.rename(backup)
    try:
        print(f"[1/4] 复制插件到 {target}", flush=True)
        shutil.copytree(source, target, ignore=IGNORE)
        if backup and (backup / "data").is_dir() and not (backup / "data").is_symlink():
            shutil.copytree(backup / "data", target / "data")
        venv = target / ".venv"
        print("[2/4] 创建独立 Python 环境并安装依赖…", flush=True)
        run_checked([sys.executable, "-m", "venv", str(venv)])
        python_bin = venv / ("Scripts/python.exe" if os.name == "nt" else "bin/python")
        pip_args = [str(python_bin), "-m", "pip", "install", "--disable-pip-version-check",
                    "-r", str(target / "requirements.txt")]
        if use_china_mirror:
            pip_args.extend(["--index-url", "https://pypi.tuna.tsinghua.edu.cn/simple"])
        run_checked(pip_args)
        print("[3/4] 生成本机配置…", flush=True)
        write_config(target, python_bin)
        print("[4/4] 检查服务导入和前端文件…", flush=True)
        check = (
            "import sys,pathlib; p=pathlib.Path(sys.argv[1]); "
            "sys.path.insert(0,str(p/'server')); "
            "import mcp,lxml,word_com,docx_offline,server; "
            "assert (p/'ui/dist/app.html').is_file(); "
            "print('SELF_CHECK_OK')"
        )
        run_checked([str(python_bin), "-c", check, str(target)])
    except BaseException as install_error:
        try:
            if target.exists():
                shutil.rmtree(target)
            if backup and backup.exists():
                backup.rename(target)
        except OSError as rollback_error:
            location = f"原安装备份仍在: {backup}" if backup else f"新安装残留目录: {target}"
            raise RuntimeError(
                f"安装失败 ({install_error})，自动恢复也失败 ({rollback_error})。"
                f"{location}。请停止占用插件的 MCP 服务后恢复。"
            ) from install_error
        raise
    return backup


def uninstall(target: Path, source: Path) -> None:
    target = validate_target(target, source, uninstall=True)
    if not target.exists():
        print(f"未找到已安装的 Word Studio: {target}")
        return
    shutil.rmtree(target)
    print(f"Word Studio 已卸载: {target}")
    print("请刷新或重启 Antigravity。插件外的 Word 文档与升级备份不会被删除。")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="安装或卸载 Word Studio for Antigravity")
    parser.add_argument("legacy_target", nargs="?", help="可选安装目录（兼容旧版）")
    parser.add_argument("--target-dir", type=Path, help="安装目录")
    parser.add_argument("--use-china-mirror", action="store_true", help="使用清华 PyPI 镜像")
    parser.add_argument("--uninstall", action="store_true", help="卸载已验证的 Word Studio 目录")
    args = parser.parse_args(argv)
    if sys.version_info < (3, 10):
        parser.error("需要 Python 3.10 或以上版本。")
    if args.target_dir and args.legacy_target:
        parser.error("安装目录只能指定一次。")
    target = args.target_dir or Path(args.legacy_target or Path.home() / ".gemini/config/plugins/word-studio")
    try:
        if args.uninstall:
            uninstall(target, ROOT / "plugin")
        else:
            backup = install(target, ROOT / "plugin", use_china_mirror=args.use_china_mirror)
            print("\nWord Studio 安装成功！")
            print(f"安装目录: {target.expanduser().absolute()}")
            if backup:
                print(f"旧版本备份: {backup}")
            print("请刷新或重启 Antigravity，再打开 Word Studio。")
            print("自检验证了依赖和服务导入；Word 实时联动需在 Windows 桌面版 Word 中验证。")
    except (Exception, KeyboardInterrupt) as exc:
        print(f"\n操作失败: {exc}", file=sys.stderr)
        print("若为升级操作，已尝试恢复原安装。请按上方错误处理后重试。", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
