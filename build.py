"""
Build script — packages converter.py into a standalone executable via PyInstaller.

Usage:
    python build.py

On Windows  → dist/MDConverter.exe
On macOS    → dist/MDConverter.app
"""

import argparse
import os
import plistlib
import sys
import subprocess
from pathlib import Path


ROOT = Path(__file__).resolve().parent


def _icon_args() -> list:
    if sys.platform == "darwin":
        icon_path = ROOT / "assets" / "icon.icns"
    elif sys.platform == "win32":
        icon_path = ROOT / "assets" / "icon.ico"
    else:
        icon_path = ROOT / "assets" / "icon.png"

    args = []
    if icon_path.exists():
        args.extend(["--icon", str(icon_path)])
    return args


def _data_args() -> list:
    icon_png = ROOT / "assets" / "icon.png"
    if not icon_png.exists():
        return []
    return ["--add-data", f"{icon_png}{os.pathsep}assets"]


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", type=Path, default=Path("dist"))
    parser.add_argument("--work-dir", type=Path, default=Path("build"))
    args = parser.parse_args()
    output_dir = args.output_dir.resolve()
    work_root = args.work_dir.resolve()
    spec_dir = work_root / "spec"
    spec_dir.mkdir(parents=True, exist_ok=True)
    script = ROOT / "converter.py"
    if not script.exists():
        print(f"ERROR: converter.py not found at {script}")
        sys.exit(1)

    # Common PyInstaller flags (platform-specific packaging added below)
    base_flags = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm", "--clean",
        "--windowed",
        "--name", "MDConverter",
        "--distpath", str(output_dir),
        "--workpath", str(work_root / "work"),
        "--specpath", str(spec_dir),
        "--hidden-import=tkinterdnd2",
    ]
    base_flags.extend(_icon_args())
    base_flags.extend(_data_args())

    if sys.platform == "win32":
        print("Detected platform: Windows")
        print("Building MDConverter.exe ...")
        # --onefile → a single portable .exe; --windowed hides the console
        cmd = base_flags + ["--onefile", str(script)]
        expected_output = output_dir / "MDConverter.exe"

    elif sys.platform == "darwin":
        print("Detected platform: macOS")
        print("Building MDConverter.app ...")
        # IMPORTANT: use --onedir (the default), NOT --onefile, on macOS.
        # A --onefile --windowed bundle re-extracts to a temp dir on every
        # launch and spawns a second process — which causes the "nothing
        # happens on the first double-click" delay and the duplicate Dock
        # icon. A --onedir .app launches directly, fast, with one icon.
        cmd = base_flags + ["--osx-bundle-identifier", "com.mdconverter.app",
                            str(script)]
        expected_output = output_dir / "MDConverter.app"

    else:
        print(f"Detected platform: Linux ({sys.platform})")
        print("Building MDConverter (ELF binary) ...")
        # --windowed is not meaningful on Linux; ship a single-file binary
        cmd = [c for c in base_flags if c != "--windowed"]
        cmd += ["--onefile", str(script)]
        expected_output = output_dir / "MDConverter"

    print(f"\nRunning: {' '.join(str(c) for c in cmd)}\n")
    result = subprocess.run(cmd)

    if result.returncode != 0:
        print("\nBUILD FAILED — check the output above for details.")
        sys.exit(result.returncode)

    output = expected_output.resolve()
    if not output.exists():
        print(f"\nBuild appeared to succeed but output not found at: {output}")
        print("Check the dist/ folder manually.")
        return

    # On macOS, apply an ad-hoc code signature. An unsigned .app is treated as
    # "broken" by Gatekeeper (needs right-click → Open, sometimes several
    # tries); an ad-hoc signature makes it launch normally on this machine.
    if sys.platform == "darwin":
        info = output / "Contents" / "Info.plist"
        metadata = plistlib.loads(info.read_bytes())
        metadata["CFBundleShortVersionString"] = metadata["CFBundleVersion"] = "0.1.1"
        info.write_bytes(plistlib.dumps(metadata))
        print("\nApplying ad-hoc code signature ...")
        sign = subprocess.run(
            ["codesign", "--force", "--deep", "--sign", "-", str(output)]
        )
        if sign.returncode != 0:
            print("Warning: ad-hoc signing failed (the app still runs, but "
                  "may need right-click → Open on first launch).")

    print(f"\nBuild successful!")
    print(f"Output: {output}")


if __name__ == "__main__":
    main()
