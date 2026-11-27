# PicPickUpdater

Lightweight Windows utility to check for and silently install [PicPick](https://picpick.app/) updates using only the Python standard library.

## Features

- **Zero third-party dependencies** (no Selenium, Edge WebDriver, `wget`, `psutil`, or `pywin32` required).
- **Auto-detects PicPick** via Windows Uninstall registry keys and standard install directories (`Program Files (x86)`, `Program Files`, `%LOCALAPPDATA%\Programs`).
- **Safe version comparison** using parsed numeric version tuples (`7.2.8.0` vs `7.7.0`) so newer local builds are never downgraded.
- **Clean temporary download & silent install** using `tempfile.TemporaryDirectory` and `subprocess.run(..., check=True)`.
- **Handles running PicPick automatically** by gracefully closing `picpick.exe` before updating and relaunching it afterward (opt-out with `--no-close` / `--no-relaunch`).
- **Automatic UAC elevation & interactive fallback**: requests elevation when needed and falls back to the GUI installer if the PicPick Free installer aborts `/S` (opt-out with `--silent-only`).
- **CLI flags** for checking, dry-running, custom paths, and fresh installs.

## Usage

```powershell
# Check installed vs. latest version without downloading
python main.py --check

# Preview update actions without downloading or installing
python main.py --dry-run

# Download and silently install update (run as Administrator if PicPick is in Program Files)
python main.py

# Specify a custom picpick.exe path
python main.py --exe-path "D:\Tools\PicPick\picpick.exe"

# Install PicPick even if it is not currently installed
python main.py --install
```

## Running Tests

```powershell
python -m unittest -v
```
