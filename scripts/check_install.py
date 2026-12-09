"""Exercise the real platform wrapper in a disposable path with tricky characters."""
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile


def main():
    root = Path(__file__).resolve().parents[1]
    with tempfile.TemporaryDirectory(prefix="word-studio-smoke-") as temporary:
        target = Path(temporary).resolve() / "Word Studio's 测试"
        if os.name == "nt":
            command = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                       str(root / "install.ps1"), "-PythonExe", sys.executable,
                       "-TargetDir", str(target)]
            remove_flag = "-Uninstall"
        else:
            command = ["bash", str(root / "install.sh"), "--target-dir", str(target)]
            remove_flag = "--uninstall"
        env = {**os.environ, "WORD_STUDIO_PYTHON": sys.executable, "PYTHONUTF8": "1"}
        subprocess.run(command, env=env, check=True)
        config = json.loads((target / "mcp_config.json").read_text(encoding="utf-8"))
        assert Path(config["mcpServers"]["word_studio"]["command"]).is_file()
        assert not (target / "ui/node_modules").exists()
        assert (target / "ui/dist/app.html").is_file()
        assert (target / "LICENSE").is_file()
        subprocess.run(command + [remove_flag], env=env, check=True)
        assert not target.exists(), "Uninstall left the installed plugin behind"
        print("INSTALL_SMOKE_OK")


if __name__ == "__main__":
    main()
