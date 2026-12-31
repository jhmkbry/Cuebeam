"""Build the Cuebeam Windows installer.

Run from the project folder with:
    python build_exe.py
"""

from pathlib import Path
import shutil
import subprocess
import sys


PROJECT_ROOT = Path(__file__).resolve().parent
PACKAGE_FILE = PROJECT_ROOT / "package.json"
RELEASE_FILE = PROJECT_ROOT / "release" / "Cuebeam-1.0.0-x64.exe"


def main() -> int:
    if shutil.which("npm") is None:
        print("Error: npm was not found on PATH.")
        return 1

    if not PACKAGE_FILE.exists():
        print(f"Error: package.json was not found in {PROJECT_ROOT}")
        return 1

    print("Building Cuebeam Windows installer...")
    npm_command = "npm.cmd" if sys.platform == "win32" else "npm"
    result = subprocess.run(
        [npm_command, "run", "dist"],
        cwd=PROJECT_ROOT,
        check=False,
    )

    if result.returncode != 0:
        print(f"Build failed with exit code {result.returncode}.")
        return result.returncode

    installers = sorted((PROJECT_ROOT / "release").glob("Cuebeam-*.exe"))
    if installers:
        print("Build complete:")
        for installer in installers:
            print(f"  {installer}")
    else:
        print("Build completed, but no Cuebeam installer was found in release/.")
        return 1

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
