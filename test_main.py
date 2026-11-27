"""Unit tests for PicPickUpdater."""

from pathlib import Path
import sys
import tempfile
import unittest
from unittest import mock

import main


class VersionTests(unittest.TestCase):
    def test_compare_versions_equal_with_trailing_zero(self) -> None:
        self.assertEqual(main.compare_versions("7.7.0.0", "7.7.0"), 0)

    def test_compare_versions_older_and_newer(self) -> None:
        self.assertEqual(main.compare_versions("7.2.8.0", "7.7.0"), -1)
        self.assertEqual(main.compare_versions("7.10.0.0", "7.7.0"), 1)
        self.assertEqual(main.compare_versions("8.0.0", "7.7.0"), 1)

    def test_extract_version_from_url(self) -> None:
        url = "https://download.picpick.net/7.7.0/picpick_inst.exe"
        self.assertEqual(main.extract_version_from_url(url), "7.7.0")

    def test_extract_version_from_url_invalid(self) -> None:
        with self.assertRaises(ValueError):
            main.extract_version_from_url("https://download.picpick.net/latest/picpick_inst.exe")


class HtmlParserTests(unittest.TestCase):
    def test_parse_download_page_dwstart(self) -> None:
        html = """
        <html><body>
          <a id="dwstart" href="https://download.picpick.net/7.7.0/picpick_inst.exe">Download</a>
        </body></html>
        """
        version, url = main.parse_download_page(html)
        self.assertEqual(version, "7.7.0")
        self.assertEqual(url, "https://download.picpick.net/7.7.0/picpick_inst.exe")

    def test_parse_download_page_fallback_relative_link(self) -> None:
        html = '<a href="/downloads/7.6.1/picpick_inst.exe">Mirror</a>'
        version, url = main.parse_download_page(html, base_url="https://picpick.app/en/download/free")
        self.assertEqual(version, "7.6.1")
        self.assertEqual(url, "https://picpick.app/downloads/7.6.1/picpick_inst.exe")

    def test_parse_download_page_missing_link(self) -> None:
        with self.assertRaises(RuntimeError):
            main.parse_download_page("<html><body>No link here</body></html>")


class CliTests(unittest.TestCase):
    def test_main_check_update_available(self) -> None:
        with (
            mock.patch.object(main, "find_picpick_exe", return_value=Path("C:/PicPick/picpick.exe")),
            mock.patch.object(main, "get_file_version", return_value="7.2.8.0"),
            mock.patch.object(
                main,
                "fetch_latest_release",
                return_value=("7.7.0", "https://download.picpick.net/7.7.0/picpick_inst.exe"),
            ),
        ):
            code = main.main(["--check"])
        self.assertEqual(code, 0)

    def test_main_dry_run_skips_download(self) -> None:
        with (
            mock.patch.object(main, "find_picpick_exe", return_value=Path("C:/PicPick/picpick.exe")),
            mock.patch.object(main, "get_file_version", return_value="7.2.8.0"),
            mock.patch.object(
                main,
                "fetch_latest_release",
                return_value=("7.7.0", "https://download.picpick.net/7.7.0/picpick_inst.exe"),
            ),
            mock.patch.object(main, "download_installer") as mock_dl,
        ):
            code = main.main(["--dry-run"])
        self.assertEqual(code, 0)
        mock_dl.assert_not_called()

    def test_main_newer_local_version_skips_downgrade(self) -> None:
        with (
            mock.patch.object(main, "find_picpick_exe", return_value=Path("C:/PicPick/picpick.exe")),
            mock.patch.object(main, "get_file_version", return_value="7.8.0.0"),
            mock.patch.object(
                main,
                "fetch_latest_release",
                return_value=("7.7.0", "https://download.picpick.net/7.7.0/picpick_inst.exe"),
            ),
            mock.patch.object(main, "download_installer") as mock_dl,
        ):
            code = main.main([])
        self.assertEqual(code, 0)
        mock_dl.assert_not_called()

    def test_main_missing_installation_without_install_flag(self) -> None:
        with mock.patch.object(main, "find_picpick_exe", return_value=None):
            code = main.main(["--check"])
        self.assertEqual(code, 1)

    def test_main_closes_and_relaunches_running_picpick(self) -> None:
        exe = Path("C:/PicPick/picpick.exe")
        with (
            mock.patch.object(main, "find_picpick_exe", return_value=exe),
            mock.patch.object(main, "get_file_version", return_value="7.2.8.0"),
            mock.patch.object(
                main,
                "fetch_latest_release",
                return_value=("7.7.0", "https://download.picpick.net/7.7.0/picpick_inst.exe"),
            ),
            mock.patch.object(main, "is_process_running", return_value=True),
            mock.patch.object(main, "stop_process") as mock_stop,
            mock.patch.object(main, "download_installer", return_value=Path("C:/tmp/picpick_inst.exe")),
            mock.patch.object(main, "run_silent_installer") as mock_install,
            mock.patch.object(main, "relaunch_app") as mock_relaunch,
            mock.patch.object(Path, "is_file", return_value=True),
        ):
            code = main.main([])
        self.assertEqual(code, 0)
        mock_stop.assert_any_call("picpick.exe")
        mock_stop.assert_any_call("picpick_uploader.exe")
        mock_install.assert_called_once()
        mock_relaunch.assert_called_once_with(exe)

    @unittest.skipUnless(sys.platform == "win32", "Windows-only UAC elevation test")
    def test_run_silent_installer_requests_elevation_when_not_admin(self) -> None:
        installer = Path("C:/tmp/picpick_inst.exe")
        with (
            mock.patch.object(main, "is_admin", return_value=False),
            mock.patch.object(main, "_run_elevated_installer") as mock_elevated,
            mock.patch.object(main.subprocess, "run") as mock_run,
        ):
            main.run_silent_installer(installer)
        mock_elevated.assert_called_once_with(installer, ["/S"])
        mock_run.assert_not_called()

    def test_run_silent_installer_runs_directly_when_admin(self) -> None:
        installer = Path("C:/tmp/picpick_inst.exe")
        with (
            mock.patch.object(main, "is_admin", return_value=True),
            mock.patch.object(main, "_run_elevated_installer") as mock_elevated,
            mock.patch.object(main.subprocess, "run") as mock_run,
        ):
            main.run_silent_installer(installer)
        mock_run.assert_called_once_with([str(installer), "/S"], check=True)
        mock_elevated.assert_not_called()

    def test_run_silent_installer_falls_back_to_interactive_on_exit_2(self) -> None:
        installer = Path("C:/tmp/picpick_inst.exe")
        with mock.patch.object(
            main,
            "_run_installer_with_args",
            side_effect=[main.subprocess.CalledProcessError(2, [str(installer), "/S"]), None],
        ) as mock_runner:
            main.run_silent_installer(installer, allow_interactive_fallback=True)
        self.assertEqual(
            mock_runner.call_args_list,
            [mock.call(installer, ["/S"]), mock.call(installer, [])],
        )

    def test_download_installer_resumes_truncated_transfer(self) -> None:
        class FakeResponse:
            def __init__(self, data: bytes, status: int, content_length: int) -> None:
                self._data = data
                self._pos = 0
                self.status = status
                self.headers = {"Content-Length": str(content_length)}

            def read(self, size: int = -1) -> bytes:
                if self._pos >= len(self._data):
                    return b""
                end = len(self._data) if size < 0 else self._pos + size
                chunk = self._data[self._pos : end]
                self._pos += len(chunk)
                return chunk

            def __enter__(self) -> "FakeResponse":
                return self

            def __exit__(self, *args: object) -> None:
                return None

        responses = [
            FakeResponse(b"hello ", status=200, content_length=11),
            FakeResponse(b"world", status=206, content_length=5),
        ]
        with (
            tempfile.TemporaryDirectory() as tmp_dir,
            mock.patch.object(main.urllib.request, "urlopen", side_effect=responses),
        ):
            out = main.download_installer("https://example.com/picpick_inst.exe", Path(tmp_dir))
            self.assertEqual(out.read_bytes(), b"hello world")


@unittest.skipUnless(sys.platform == "win32", "Windows-only PE version test")
class WindowsFileVersionTests(unittest.TestCase):
    def test_get_file_version_python_exe(self) -> None:
        version = main.get_file_version(Path(sys.executable))
        parts = main.parse_version(version)
        self.assertEqual(len(parts), 4)
        self.assertGreaterEqual(parts[0], 3)


if __name__ == "__main__":
    unittest.main()
