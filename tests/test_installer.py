"""Installer regressions: path handling, safe deletion and failed-upgrade recovery."""
import importlib.util
import json
from pathlib import Path
import subprocess
import tempfile
import unittest
from types import SimpleNamespace
from unittest.mock import patch


ROOT = Path(__file__).resolve().parents[1]
spec = importlib.util.spec_from_file_location("word_studio_installer", ROOT / "scripts/install.py")
installer = importlib.util.module_from_spec(spec)
spec.loader.exec_module(installer)


class InstallerTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.base = Path(self.temp.name).resolve()
        self.source = self.base / "source" / "plugin"
        self.source.mkdir(parents=True)
        (self.source / "plugin.json").write_text('{"name":"word-studio","version":"1.0.1"}')
        for name in ("requirements.txt", "server/server.py", "ui/dist/app.html"):
            path = self.source / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text("fixture", encoding="utf-8")
        self.target = self.base / "word studio's 测试"

    def test_unrelated_nonempty_directory_is_never_overwritten_or_removed(self):
        self.target.mkdir()
        valuable = self.target / "research.txt"
        valuable.write_text("keep")
        for uninstall in (False, True):
            with self.assertRaises(ValueError):
                installer.validate_target(self.target, self.source, uninstall=uninstall)
        self.assertEqual(valuable.read_text(), "keep")

    def test_home_root_and_source_overlap_are_rejected(self):
        for target in (Path.home(), Path(self.base.anchor), self.source,
                       self.source.parent, self.source / "nested", self.base):
            with self.subTest(target=target), self.assertRaises(ValueError):
                installer.validate_target(target, self.source)

    def test_different_plugin_and_malformed_manifest_are_rejected(self):
        self.target.mkdir()
        for contents in ('{"name":"different-plugin"}', "[]", "broken"):
            (self.target / "plugin.json").write_text(contents)
            with self.assertRaises(ValueError):
                installer.uninstall(self.target, self.source)
            self.assertTrue(self.target.exists())

    def test_symlink_target_is_rejected(self):
        real = self.base / "real"
        real.mkdir()
        try:
            self.target.symlink_to(real, target_is_directory=True)
        except (OSError, NotImplementedError):
            self.skipTest("Symlink creation is unavailable on this system")
        with self.assertRaises(ValueError):
            installer.validate_target(self.target, self.source)
        self.assertTrue(real.exists())

    def test_windows_reparse_flag_detected_without_is_junction_api(self):
        fake = SimpleNamespace(lstat=lambda: SimpleNamespace(st_file_attributes=0x400))
        self.assertTrue(installer.is_reparse_point(fake))
        ordinary = SimpleNamespace(lstat=lambda: SimpleNamespace(st_file_attributes=0x20))
        self.assertFalse(installer.is_reparse_point(ordinary))

    def test_configuration_escapes_paths_without_changing_them(self):
        self.target.mkdir()
        executable = self.target / 'a "quoted" folder' / "python"
        installer.write_config(self.target, executable)
        config = json.loads((self.target / "mcp_config.json").read_text(encoding="utf-8"))
        entry = config["mcpServers"]["word_studio"]
        self.assertEqual(entry["command"], str(executable))
        self.assertEqual(entry["args"], ["${PLUGIN_ROOT}/server/server.py", "--data-dir=${PLUGIN_DATA}"])

    def test_failure_restores_original_installation_and_state(self):
        self.target.mkdir()
        (self.target / "plugin.json").write_text('{"name":"word-studio","version":"1.0.0"}')
        (self.target / "old.txt").write_text("old code")
        (self.target / "data").mkdir()
        (self.target / "data/recent.json").write_text('["original.docx"]')
        with patch.object(installer, "run_checked", side_effect=subprocess.CalledProcessError(1, "pip")):
            with self.assertRaises(subprocess.CalledProcessError):
                installer.install(self.target, self.source)
        self.assertEqual((self.target / "old.txt").read_text(), "old code")
        self.assertEqual((self.target / "data/recent.json").read_text(), '["original.docx"]')
        self.assertEqual(list(self.base.rglob("*.backup-*")), [])

    def test_failed_new_install_does_not_leave_broken_plugin(self):
        with patch.object(installer, "run_checked", side_effect=RuntimeError("dependency failure")):
            with self.assertRaises(RuntimeError):
                installer.install(self.target, self.source)
        self.assertFalse(self.target.exists())

    def test_failed_rollback_preserves_and_reports_backup(self):
        self.target.mkdir()
        (self.target / "plugin.json").write_text('{"name":"word-studio","version":"1.0.0"}')
        (self.target / "original.txt").write_text("recoverable")
        with patch.object(installer, "run_checked", side_effect=RuntimeError("pip failed")), \
             patch.object(installer.shutil, "rmtree", side_effect=PermissionError("file locked")):
            with self.assertRaises(RuntimeError) as raised:
                installer.install(self.target, self.source)
        backups = list(self.base.rglob("*.backup-*"))
        self.assertEqual(len(backups), 1)
        self.assertIn(str(backups[0]), str(raised.exception))
        self.assertEqual((backups[0] / "original.txt").read_text(), "recoverable")

    def test_upgrade_retains_backup_and_local_state(self):
        self.target.mkdir()
        (self.target / "plugin.json").write_text('{"name":"word-studio","version":"1.0.0"}')
        (self.target / "data").mkdir()
        (self.target / "data/recent.json").write_text("[]")
        (self.source / "ui/node_modules").mkdir()
        (self.source / "ui/node_modules/ignored").write_text("build dependency")
        with patch.object(installer, "run_checked") as run:
            backup = installer.install(self.target, self.source)
        self.assertTrue(backup.is_dir())
        self.assertEqual(json.loads((backup / "plugin.json").read_text())["version"], "1.0.0")
        self.assertTrue((self.target / "data/recent.json").exists())
        self.assertFalse((self.target / "ui/node_modules").exists())
        # The argument remains data, even with apostrophes or non-ASCII text.
        self.assertEqual(run.call_args_list[-1].args[0][-1], str(self.target))
        self.assertNotIn(str(self.target), run.call_args_list[-1].args[0][-2])

    def test_only_explicit_mirror_option_changes_package_index(self):
        with patch.object(installer, "run_checked") as run:
            installer.install(self.target, self.source, use_china_mirror=True)
        pip_args = run.call_args_list[1].args[0]
        self.assertIn("--index-url", pip_args)
        self.assertEqual(pip_args[-1], "https://pypi.tuna.tsinghua.edu.cn/simple")

    def test_upgrade_backup_stays_outside_plugin_discovery_directory(self):
        target = self.base / "config/plugins/word-studio"
        target.mkdir(parents=True)
        (target / "plugin.json").write_text('{"name":"word-studio"}')
        with patch.object(installer, "run_checked"):
            backup = installer.install(target, self.source)
        self.assertFalse(backup.is_relative_to(target.parent))
        self.assertTrue((backup / "plugin.json").is_file())
        self.assertEqual(list(target.parent.iterdir()), [target])

    def test_uninstall_removes_only_the_identified_installation(self):
        self.target.mkdir()
        (self.target / "plugin.json").write_text('{"name":"word-studio"}')
        document = self.base / "keep.docx"
        document.write_bytes(b"user document")
        installer.uninstall(self.target, self.source)
        self.assertFalse(self.target.exists())
        self.assertEqual(document.read_bytes(), b"user document")


if __name__ == "__main__":
    unittest.main()
