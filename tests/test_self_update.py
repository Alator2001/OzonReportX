import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from scripts import self_update  # noqa: E402


def release(tag: str, assets: list[str]) -> dict:
    return {"tag_name": tag, "name": f"OzonReportX {tag}", "body": "", "html_url": "https://example/rel",
            "assets": [{"name": name, "browser_download_url": f"https://example/{name}", "size": 10,
                        "digest": "sha256:abc"} for name in assets]}


class CheckTests(unittest.TestCase):
    def run_check(self, data: dict, current: str = "3.7.1", suffix: str = "-macOS-arm64.zip") -> dict:
        response = mock.Mock(json=mock.Mock(return_value=data), raise_for_status=mock.Mock())
        with mock.patch.object(self_update.requests, "get", return_value=response), \
                mock.patch.object(self_update, "current_version", return_value=current), \
                mock.patch.object(self_update, "asset_suffix", return_value=suffix):
            return self_update.check()

    def test_newer_release_with_asset_for_this_system(self):
        info = self.run_check(release("3.8.0", ["OzonReportX-3.8.0-Windows.zip", "OzonReportX-3.8.0-macOS-arm64.zip"]))
        self.assertTrue(info["available"])
        self.assertEqual(info["asset"]["name"], "OzonReportX-3.8.0-macOS-arm64.zip")
        self.assertEqual(info["asset"]["sha256"], "abc")

    def test_asset_not_built_yet_is_not_available(self):
        info = self.run_check(release("3.8.0", ["OzonReportX-3.8.0-Windows.zip"]))
        self.assertFalse(info["available"])
        self.assertIn("ещё готовится", info["message"])

    def test_same_or_older_version_is_not_an_update(self):
        self.assertFalse(self.run_check(release("3.7.1", ["OzonReportX-3.7.1-macOS-arm64.zip"]))["available"])
        self.assertFalse(self.run_check(release("3.7.0", ["OzonReportX-3.7.0-macOS-arm64.zip"]))["available"])

    def test_version_compare_is_numeric(self):
        self.assertTrue(self_update.is_newer("3.10.0", "3.9.0"))
        self.assertFalse(self_update.is_newer("garbage", "3.9.0"))


class PendingAndInstallTests(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        self.patches = [mock.patch.object(self_update, "UPDATES_DIR", self.tmp / "updates"),
                        mock.patch.object(self_update, "PENDING_FILE", self.tmp / "updates" / "pending.json")]
        for patch in self.patches:
            patch.start()
        (self.tmp / "updates").mkdir()

    def tearDown(self):
        for patch in self.patches:
            patch.stop()

    def test_pending_only_when_newer_and_present(self):
        new_app = self.tmp / "OzonReportX.app"
        new_app.mkdir()
        self_update.PENDING_FILE.write_text(json.dumps({"version": "3.8.0", "path": str(new_app)}), encoding="utf-8")
        with mock.patch.object(self_update, "current_version", return_value="3.7.1"):
            self.assertEqual(self_update.pending()["version"], "3.8.0")
        with mock.patch.object(self_update, "current_version", return_value="3.8.0"):
            self.assertIsNone(self_update.pending())
        new_app.rmdir()
        with mock.patch.object(self_update, "current_version", return_value="3.7.1"):
            self.assertIsNone(self_update.pending())

    def test_refuses_when_data_folder_is_inside_the_app(self):
        app = self.tmp / "OzonReportX.app"
        (app / "data").mkdir(parents=True)
        with mock.patch.object(self_update, "install_target", return_value=app), \
                mock.patch.object(self_update, "DATA_ROOT", app / "data"):
            self.assertIn("внутри приложения", self_update.can_install())

    def test_data_folder_outside_the_app_is_fine(self):
        app = self.tmp / "dist" / "OzonReportX.app"
        app.mkdir(parents=True)
        with mock.patch.object(self_update, "install_target", return_value=app), \
                mock.patch.object(self_update, "DATA_ROOT", self.tmp):
            self.assertIsNone(self_update.can_install())

    @unittest.skipIf(sys.platform == "win32", "сценарий для macOS")
    def test_installer_waits_backs_up_and_reopens(self):
        app, new = self.tmp / "OzonReportX.app", self.tmp / "new" / "OzonReportX.app"
        script = self_update._installer_script(new, app, self.tmp / "updates" / "previous" / "OzonReportX.app", 4242).read_text()
        self.assertIn("kill -0 4242", script)
        self.assertLess(script.index(f'mv "{app}"'), script.index(f'mv "{new}" "{app}"'))
        self.assertIn(f'open "{app}"', script)
        self.assertIn("старая возвращена", script)

    @unittest.skipIf(sys.platform == "win32", "сценарий для macOS")
    def test_installer_replaces_app_and_keeps_data(self):
        """Настоящий прогон установщика: старая версия уходит в резерв, новая встаёт на место, данные рядом целы."""
        app, new = self.tmp / "dist" / "OzonReportX.app", self.tmp / "updates" / "3.8.0" / "OzonReportX.app"
        (app / "Contents").mkdir(parents=True)
        (app / "Contents" / "old.txt").write_text("old")
        (new / "Contents").mkdir(parents=True)
        (new / "Contents" / "new.txt").write_text("new")
        data = self.tmp / "costs.xlsx"
        data.write_text("my data")
        backup = self.tmp / "updates" / "previous" / "OzonReportX.app"
        backup.parent.mkdir(parents=True)
        self_update.PENDING_FILE.write_text("{}", encoding="utf-8")
        script = self_update._installer_script(new, app, backup, 999999).read_text()
        script = script.replace(f'open "{app}"', "true")  # не открывать ничего в тесте
        import subprocess
        subprocess.run(["/bin/bash", "-c", script], check=True, timeout=30)
        self.assertTrue((app / "Contents" / "new.txt").exists())
        self.assertTrue((backup / "Contents" / "old.txt").exists())
        self.assertEqual(data.read_text(), "my data")
        self.assertFalse(self_update.PENDING_FILE.exists())


if __name__ == "__main__":
    unittest.main()
