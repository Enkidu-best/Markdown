"""
Build script — packages converter.py into a standalone executable via PyInstaller.

Usage:
    python build.py

On Windows  → dist/MDConverter.exe
On macOS    → dist/MDConverter.app
"""

import sys
import subprocess
from pathlib import Path


def main():
    script = Path(__file__).parent / "converter.py"
    if not script.exists():
        print(f"ERROR: converter.py not found at {script}")
        sys.exit(1)

    # Common PyInstaller flags
    base_flags = [
        sys.executable, "-m", "PyInstaller",
        "--onefile",
        "--windowed",
        "--name", "MDConverter",
        "--hidden-import=tkinterdnd2",
        str(script),
    ]

    if sys.platform == "win32":
        print("Detected platform: Windows")
        print("Building MDConverter.exe ...")
        cmd = base_flags  # --windowed suppresses the console on Windows
        expected_output = Path("dist") / "MDConverter.exe"

    elif sys.platform == "darwin":
        print("Detected platform: macOS")
        print("Building MDConverter.app ...")
        cmd = base_flags  # --windowed produces a .app bundle on macOS
        expected_output = Path("dist") / "MDConverter.app"

    else:
        print(f"Detected platform: Linux ({sys.platform})")
        print("Building MDConverter (ELF binary) ...")
        # Remove --windowed on Linux (not a meaningful flag there)
        cmd = [c for c in base_flags if c != "--windowed"]
        expected_output = Path("dist") / "MDConverter"

    print(f"\nRunning: {' '.join(str(c) for c in cmd)}\n")
    result = subprocess.run(cmd)

    if result.returncode != 0:
        print("\nBUILD FAILED — check the output above for details.")
        sys.exit(result.returncode)

    output = expected_output.resolve()
    if output.exists():
        print(f"\nBuild successful!")
        print(f"Output: {output}")
    else:
        print(f"\nBuild appeared to succeed but output not found at: {output}")
        print("Check the dist/ folder manually.")


if __name__ == "__main__":
    main()
