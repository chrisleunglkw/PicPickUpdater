"""PicPickUpdater: Check for and silently install PicPick updates on Windows."""

from __future__ import annotations

import argparse
import ctypes
from ctypes import wintypes
from html.parser import HTMLParser
import logging
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.parse
import urllib.request

if sys.platform == "win32":
    import winreg
else:
    winreg = None  # type: ignore[assignment]

DOWNLOAD_PAGE = "https://picpick.app/en/download/free"
USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
)
VERSION_RE = re.compile(r"/(\d+(?:\.\d+)+)/")

logger = logging.getLogger("picpick_updater")


class _DownloadLinkParser(HTMLParser):
    """Extract the PicPick installer download URL from the download page."""

    def __init__(self) -> None:
        super().__init__()
        self.dwstart_href: str | None = None
        self.fallback_href: str | None = None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag.lower() != "a":
            return
        attr_map = dict(attrs)
        href = attr_map.get("href")
        if not href:
            return
        if attr_map.get("id") == "dwstart" and self.dwstart_href is None:
            self.dwstart_href = href
        elif href.lower().endswith(".exe") and "picpick" in href.lower() and self.fallback_href is None:
            self.fallback_href = href

    @property
    def download_url(self) -> str | None:
        return self.dwstart_href or self.fallback_href


class _VSFixedFileInfo(ctypes.Structure):
    _fields_ = [
        ("dwSignature", wintypes.DWORD),
        ("dwStrucVersion", wintypes.DWORD),
        ("dwFileVersionMS", wintypes.DWORD),
        ("dwFileVersionLS", wintypes.DWORD),
        ("dwProductVersionMS", wintypes.DWORD),
        ("dwProductVersionLS", wintypes.DWORD),
        ("dwFileFlagsMask", wintypes.DWORD),
        ("dwFileFlags", wintypes.DWORD),
        ("dwFileOS", wintypes.DWORD),
        ("dwFileType", wintypes.DWORD),
        ("dwFileSubtype", wintypes.DWORD),
        ("dwFileDateMS", wintypes.DWORD),
        ("dwFileDateLS", wintypes.DWORD),
    ]


class _ShellExecuteInfoW(ctypes.Structure):
    _fields_ = [
        ("cbSize", wintypes.DWORD),
        ("fMask", wintypes.ULONG),
        ("hwnd", wintypes.HWND),
        ("lpVerb", wintypes.LPCWSTR),
        ("lpFile", wintypes.LPCWSTR),
        ("lpParameters", wintypes.LPCWSTR),
        ("lpDirectory", wintypes.LPCWSTR),
        ("nShow", ctypes.c_int),
        ("hInstApp", wintypes.HINSTANCE),
        ("lpIDList", ctypes.c_void_p),
        ("lpClass", wintypes.LPCWSTR),
        ("hkeyClass", wintypes.HKEY),
        ("dwHotKey", wintypes.DWORD),
        ("hIconOrMonitor", wintypes.HANDLE),
        ("hProcess", wintypes.HANDLE),
    ]


def parse_version(version_str: str) -> tuple[int, ...]:
    """Parse a dotted version string like '7.7.0' into a comparable integer tuple."""
    parts = [int(part) for part in version_str.strip().split(".")]
    if not parts:
        raise ValueError(f"Invalid version string: {version_str!r}")
    return tuple(parts)


def compare_versions(current: str, latest: str) -> int:
    """Compare two version strings. Returns -1 if current < latest, 0 if equal, 1 if current > latest."""
    cur_parts = list(parse_version(current))
    lat_parts = list(parse_version(latest))
    max_len = max(len(cur_parts), len(lat_parts))
    cur_parts.extend([0] * (max_len - len(cur_parts)))
    lat_parts.extend([0] * (max_len - len(lat_parts)))
    if cur_parts < lat_parts:
        return -1
    if cur_parts > lat_parts:
        return 1
    return 0


def get_file_version(path: Path) -> str:
    """Read the Windows PE file version (major.minor.patch.build) using ctypes."""
    if sys.platform != "win32":
        raise RuntimeError("Reading PE file versions is only supported on Windows.")
    if not path.is_file():
        raise FileNotFoundError(f"Executable not found: {path}")

    version_dll = ctypes.WinDLL("version", use_last_error=True)
    handle = wintypes.DWORD(0)
    path_str = str(path)
    size = version_dll.GetFileVersionInfoSizeW(path_str, ctypes.byref(handle))
    if size == 0:
        raise ctypes.WinError(ctypes.get_last_error())

    buf = ctypes.create_string_buffer(size)
    if not version_dll.GetFileVersionInfoW(path_str, 0, size, buf):
        raise ctypes.WinError(ctypes.get_last_error())

    ptr = ctypes.c_void_p()
    length = wintypes.UINT(0)
    if not version_dll.VerQueryValueW(buf, "\\", ctypes.byref(ptr), ctypes.byref(length)):
        raise ctypes.WinError(ctypes.get_last_error())

    info = ctypes.cast(ptr, ctypes.POINTER(_VSFixedFileInfo)).contents
    ms = info.dwFileVersionMS
    ls = info.dwFileVersionLS
    return f"{(ms >> 16) & 0xFFFF}.{ms & 0xFFFF}.{(ls >> 16) & 0xFFFF}.{ls & 0xFFFF}"


def _find_from_registry() -> Path | None:
    """Search Windows Uninstall registry keys for PicPick's installation path."""
    if winreg is None:
        return None

    uninstall_roots = [
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"),
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall"),
        (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"),
    ]
    for hive, subkey_path in uninstall_roots:
        try:
            with winreg.OpenKey(hive, subkey_path) as root_key:
                num_subkeys = winreg.QueryInfoKey(root_key)[0]
                for idx in range(num_subkeys):
                    try:
                        name = winreg.EnumKey(root_key, idx)
                        with winreg.OpenKey(root_key, name) as app_key:
                            display_name, _ = winreg.QueryValueEx(app_key, "DisplayName")
                            if "picpick" not in str(display_name).lower():
                                continue
                            for value_name in ("InstallLocation", "DisplayIcon"):
                                try:
                                    raw_val, _ = winreg.QueryValueEx(app_key, value_name)
                                    cleaned = str(raw_val).strip().strip('"').split(",")[0]
                                    candidate = Path(cleaned)
                                    if candidate.is_dir():
                                        candidate = candidate / "picpick.exe"
                                    if candidate.is_file():
                                        return candidate
                                except OSError:
                                    continue
                    except OSError:
                        continue
        except OSError:
            continue
    return None


def find_picpick_exe(explicit_path: str | None = None) -> Path | None:
    """Locate picpick.exe via explicit path, Windows Registry, or common install directories."""
    if explicit_path:
        path = Path(explicit_path)
        if not path.is_file():
            raise FileNotFoundError(f"Specified PicPick executable not found: {path}")
        return path

    reg_path = _find_from_registry()
    if reg_path is not None:
        return reg_path

    candidates = [
        Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")) / "PicPick" / "picpick.exe",
        Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "PicPick" / "picpick.exe",
        Path(os.environ.get("LOCALAPPDATA", "")) / "Programs" / "PicPick" / "picpick.exe",
    ]
    for candidate in candidates:
        if candidate.is_file():
            return candidate
    return None


def extract_version_from_url(exe_url: str) -> str:
    """Extract the semantic version from a PicPick installer URL."""
    parsed = urllib.parse.urlparse(exe_url)
    match = VERSION_RE.search(parsed.path)
    if not match:
        raise ValueError(f"Could not extract version from download URL: {exe_url}")
    return match.group(1)


def parse_download_page(html: str, base_url: str = DOWNLOAD_PAGE) -> tuple[str, str]:
    """Parse the PicPick download page HTML and return (latest_version, installer_url)."""
    parser = _DownloadLinkParser()
    parser.feed(html)
    if not parser.download_url:
        raise RuntimeError("Could not find the PicPick download link on the page.")
    exe_url = urllib.parse.urljoin(base_url, parser.download_url)
    latest_version = extract_version_from_url(exe_url)
    return latest_version, exe_url


def fetch_latest_release(download_page: str = DOWNLOAD_PAGE, timeout: int = 15) -> tuple[str, str]:
    """Fetch the PicPick download page and return (latest_version, installer_url)."""
    req = urllib.request.Request(download_page, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        charset = resp.headers.get_content_charset() or "utf-8"
        html = resp.read().decode(charset, errors="replace")
    return parse_download_page(html, base_url=download_page)


def download_installer(
    exe_url: str, dest_dir: Path, timeout: int = 120, max_retries: int = 5
) -> Path:
    """Download the installer into dest_dir, resuming truncated transfers and verifying size."""
    filename = Path(urllib.parse.urlparse(exe_url).path).name or "picpick_inst.exe"
    dest_path = dest_dir / filename
    expected_size: int | None = None
    downloaded = 0

    for attempt in range(max_retries + 1):
        headers = {"User-Agent": USER_AGENT}
        mode = "wb"
        if downloaded > 0:
            headers["Range"] = f"bytes={downloaded}-"
            mode = "ab"

        req = urllib.request.Request(exe_url, headers=headers)
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            status = getattr(resp, "status", 200)
            if downloaded > 0 and status != 206:
                # Server ignored Range; restart from byte 0.
                downloaded = 0
                mode = "wb"
            content_length = resp.headers.get("Content-Length")
            if content_length is not None and content_length.isdigit():
                length_val = int(content_length)
                if mode == "wb":
                    expected_size = length_val
                elif expected_size is None:
                    expected_size = downloaded + length_val

            with dest_path.open(mode) as out_file:
                while True:
                    chunk = resp.read(65536)
                    if not chunk:
                        break
                    out_file.write(chunk)
                    downloaded += len(chunk)

        if expected_size is None or downloaded >= expected_size:
            break
        logger.warning(
            "Download interrupted (%d / %d bytes); resuming (attempt %d/%d)...",
            downloaded,
            expected_size,
            attempt + 1,
            max_retries,
        )

    actual_size = dest_path.stat().st_size if dest_path.is_file() else 0
    if actual_size == 0:
        raise RuntimeError(f"Downloaded installer is missing or empty: {dest_path}")
    if expected_size is not None and actual_size != expected_size:
        raise RuntimeError(
            f"Incomplete installer download: got {actual_size} bytes, expected {expected_size} bytes."
        )
    return dest_path


def is_process_running(exe_name: str = "picpick.exe") -> bool:
    """Return True if a process with exe_name is currently running on Windows."""
    if sys.platform != "win32":
        return False
    result = subprocess.run(
        ["tasklist", "/FI", f"IMAGENAME eq {exe_name}", "/FO", "CSV", "/NH"],
        capture_output=True,
        text=True,
        check=False,
    )
    return exe_name.lower() in result.stdout.lower()


def stop_process(exe_name: str = "picpick.exe", timeout: float = 5.0) -> None:
    """Gracefully close exe_name, force-terminating if it does not exit within timeout."""
    if sys.platform != "win32" or not is_process_running(exe_name):
        return
    subprocess.run(["taskkill", "/IM", exe_name], capture_output=True, text=True, check=False)
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if not is_process_running(exe_name):
            return
        time.sleep(0.25)
    subprocess.run(["taskkill", "/IM", exe_name, "/F"], capture_output=True, text=True, check=False)
    time.sleep(0.5)
    if is_process_running(exe_name):
        raise RuntimeError(f"Could not close running {exe_name}. Please close it manually and retry.")


def relaunch_app(exe_path: Path) -> None:
    """Launch exe_path detached so the updater can exit immediately."""
    creationflags = getattr(subprocess, "DETACHED_PROCESS", 0) | getattr(
        subprocess, "CREATE_NEW_PROCESS_GROUP", 0
    )
    subprocess.Popen(
        [str(exe_path)],
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        creationflags=creationflags,
    )


def is_admin() -> bool:
    """Return True if the current process has Administrator privileges on Windows."""
    if sys.platform != "win32":
        return False
    return bool(ctypes.windll.shell32.IsUserAnAdmin())


def _run_elevated_installer(installer_path: Path, args: list[str]) -> None:
    """Launch installer_path with UAC elevation and wait for its exit code."""
    see_mask_nocloseprocess = 0x00000040
    infinite = 0xFFFFFFFF
    sw_show = 1
    sw_hide = 0

    sei = _ShellExecuteInfoW()
    sei.cbSize = ctypes.sizeof(_ShellExecuteInfoW)
    sei.fMask = see_mask_nocloseprocess
    sei.lpVerb = "runas"
    sei.lpFile = str(installer_path)
    sei.lpParameters = subprocess.list2cmdline(args) if args else None
    sei.lpDirectory = str(installer_path.parent)
    sei.nShow = sw_hide if "/S" in args else sw_show

    shell32 = ctypes.WinDLL("shell32", use_last_error=True)
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)

    if not shell32.ShellExecuteExW(ctypes.byref(sei)):
        err = ctypes.get_last_error()
        if err == 1223:  # ERROR_CANCELLED
            raise PermissionError("Administrator permission (UAC) was cancelled by the user.")
        raise ctypes.WinError(err)

    if not sei.hProcess:
        return

    try:
        kernel32.WaitForSingleObject(sei.hProcess, infinite)
        exit_code = wintypes.DWORD(0)
        if not kernel32.GetExitCodeProcess(sei.hProcess, ctypes.byref(exit_code)):
            raise ctypes.WinError(ctypes.get_last_error())
        if exit_code.value != 0:
            raise subprocess.CalledProcessError(exit_code.value, [str(installer_path), *args])
    finally:
        kernel32.CloseHandle(sei.hProcess)


def _run_installer_with_args(installer_path: Path, args: list[str]) -> None:
    """Run installer_path with args, requesting UAC elevation if not running as admin."""
    if sys.platform == "win32" and not is_admin():
        logger.info("Requesting administrator privileges (UAC) for installer...")
        _run_elevated_installer(installer_path, args)
        return

    try:
        subprocess.run([str(installer_path), *args], check=True)
    except OSError as exc:
        if getattr(exc, "winerror", None) == 740:
            logger.info("Requesting administrator privileges (UAC) for installer...")
            _run_elevated_installer(installer_path, args)
            return
        raise


def run_silent_installer(installer_path: Path, *, allow_interactive_fallback: bool = True) -> None:
    """Run the PicPick installer silently (/S), falling back to GUI mode if /S aborts."""
    try:
        _run_installer_with_args(installer_path, ["/S"])
    except subprocess.CalledProcessError as exc:
        if exc.returncode == 2 and allow_interactive_fallback:
            logger.warning(
                "Silent install (/S) was aborted by the PicPick installer (exit code 2). "
                "Launching the interactive installer instead..."
            )
            _run_installer_with_args(installer_path, [])
            return
        raise


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Check for and install PicPick updates.")
    parser.add_argument(
        "--check",
        action="store_true",
        help="Check current and latest versions without downloading or installing.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Show the update actions that would be taken without executing them.",
    )
    parser.add_argument(
        "--install",
        action="store_true",
        help="Install PicPick even if it is not currently installed.",
    )
    parser.add_argument(
        "--exe-path",
        help="Explicit path to picpick.exe (skips auto-detection).",
    )
    parser.add_argument(
        "--no-close",
        action="store_true",
        help="Do not automatically close a running picpick.exe before updating.",
    )
    parser.add_argument(
        "--no-relaunch",
        action="store_true",
        help="Do not relaunch picpick.exe after updating if it was running.",
    )
    parser.add_argument(
        "--silent-only",
        action="store_true",
        help="Fail instead of falling back to the interactive installer if /S aborts.",
    )
    parser.add_argument(
        "-v",
        "--verbose",
        action="store_true",
        help="Enable verbose debug logging.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_arg_parser().parse_args(argv)
    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.INFO,
        format="%(message)s",
    )

    try:
        exe_path = find_picpick_exe(args.exe_path)
    except FileNotFoundError as exc:
        logger.error("%s", exc)
        return 1

    current_version: str | None = None
    if exe_path is not None:
        current_version = get_file_version(exe_path)
        logger.info("Installed PicPick: %s (version %s)", exe_path, current_version)
    elif args.install:
        logger.info("PicPick is not currently installed; will perform a fresh install.")
    else:
        logger.error(
            "PicPick installation not found. Pass --exe-path to specify picpick.exe "
            "or --install to install it."
        )
        return 1

    logger.info("Checking for latest PicPick version...")
    try:
        latest_version, exe_url = fetch_latest_release()
    except (urllib.error.URLError, ValueError, RuntimeError) as exc:
        logger.error("Failed to check latest version: %s", exc)
        return 1

    logger.info("Latest PicPick version: %s (%s)", latest_version, exe_url)

    if current_version is not None:
        cmp = compare_versions(current_version, latest_version)
        if cmp == 0:
            logger.info("PicPick is already up to date.")
            return 0
        if cmp > 0:
            logger.info(
                "Installed version (%s) is newer than the website version (%s); skipping.",
                current_version,
                latest_version,
            )
            return 0

    if args.check:
        logger.info("Update available: %s -> %s", current_version or "not installed", latest_version)
        return 0

    if args.dry_run:
        logger.info("[dry-run] Would download %s and run silent installer (/S).", exe_url)
        return 0

    was_running = is_process_running("picpick.exe")
    if was_running:
        if args.no_close:
            logger.warning(
                "picpick.exe is currently running. The silent installer may abort if files are locked."
            )
        else:
            logger.info("Closing running picpick.exe before updating...")
            try:
                stop_process("picpick.exe")
                stop_process("picpick_uploader.exe")
            except RuntimeError as exc:
                logger.error("%s", exc)
                return 1

    with tempfile.TemporaryDirectory(prefix="picpick_updater_") as tmp_dir:
        logger.info("Downloading %s...", exe_url)
        installer_path = download_installer(exe_url, Path(tmp_dir))
        logger.info("Running silent installer %s...", installer_path.name)
        try:
            run_silent_installer(
                installer_path,
                allow_interactive_fallback=not args.silent_only,
            )
        except (PermissionError, subprocess.CalledProcessError) as exc:
            logger.error("Installation failed: %s", exc)
            return 1

    if was_running and not args.no_close and not args.no_relaunch:
        relaunch_path = exe_path or find_picpick_exe(args.exe_path)
        if relaunch_path is not None and relaunch_path.is_file():
            logger.info("Relaunching %s...", relaunch_path)
            relaunch_app(relaunch_path)

    logger.info("PicPick successfully updated to %s.", latest_version)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
