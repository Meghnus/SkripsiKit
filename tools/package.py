"""Create dist/SkripsiKit-portable.zip, dist/SkripsiKit-source-<version>.zip (the paid Source Code add-on,
SkripsiKit Source Code Licence) and, if Inno Setup is installed, dist/SkripsiKit-Setup.exe."""
import re
import shutil
import subprocess
import zipfile
from pathlib import Path

import vbalock

ROOT = Path(__file__).resolve().parents[1]
DIST = ROOT / "dist"
USER_EYD_FILES = {"kamus-saya.tsv", "kandidat.tsv"}
ISCC_CANDIDATES = [
    Path(r"C:\Program Files (x86)\Inno Setup 6\ISCC.exe"),
    Path.home() / "AppData/Local/Programs/Inno Setup 6/ISCC.exe",
]


def locked_dotm() -> Path:
    """dist/locked/SkripsiKit.dotm: VBA project locked for viewing (password in .superpowers/vba-password.txt
    or env SK_VBA_PASSWORD) and the Windows user name scrubbed. dist/SkripsiKit.dotm stays unlocked for tests."""
    dst = DIST / "locked" / "SkripsiKit.dotm"
    dst.parent.mkdir(parents=True, exist_ok=True)
    vbalock.make_locked_dotm(DIST / "SkripsiKit.dotm", dst)
    return dst


def portable_zip() -> Path:
    out = DIST / "SkripsiKit-portable.zip"
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        z.write(locked_dotm(), "SkripsiKit/SkripsiKit.dotm")
        for name in ("install.ps1", "uninstall.ps1", "install.bat", "uninstall.bat", "eyd-lex-clean.ps1"):
            z.write(ROOT / "installer" / name, f"SkripsiKit/{name}")
        for html in sorted((ROOT / "docs" / "panduan").glob("*.html")) + sorted((ROOT / "docs" / "panduan").glob("*.pdf")):
            z.write(html, f"SkripsiKit/docs/{html.name}")
        # EYD data next to install.ps1 (it copies eyd\ to %APPDATA%\SkripsiKit\eyd); the user's own
        # kamus-saya.tsv / kandidat.tsv are never shipped
        for f in sorted((ROOT / "data" / "eyd").iterdir()):
            if f.is_file() and f.name not in USER_EYD_FILES:
                z.write(f, f"SkripsiKit/eyd/{f.name}")
        z.write(ROOT / "LICENSE-APP.txt", "SkripsiKit/LICENSE.txt")
        z.write(ROOT / "NOTICE.md", "SkripsiKit/NOTICE.md")
    return out


def app_version() -> str:
    m = re.search(r'#define AppVersion "([^"]+)"', (ROOT / "installer" / "SkripsiKit.iss").read_text(encoding="utf-8"))
    return m.group(1) if m else "0.0.0"


def source_zip(ref: str = "HEAD") -> Path:
    """Every tracked file of commit ref (git archive: no working-tree changes, nothing git-ignored such as
    .superpowers/ or dist/) under SkripsiKit-source-<version>/. LICENSE at its root is the source licence."""
    version = app_version()
    DIST.mkdir(exist_ok=True)
    out = DIST / f"SkripsiKit-source-{version}.zip"
    dirty = subprocess.run(["git", "status", "--porcelain", "--untracked-files=no"], cwd=ROOT,
                           capture_output=True, text=True, check=True).stdout.strip()
    if dirty and ref == "HEAD":
        print("warning: uncommitted changes are not in the source zip")
    subprocess.run(["git", "archive", "--format=zip", f"--prefix=SkripsiKit-source-{version}/",
                    "-o", str(out), ref], cwd=ROOT, check=True)
    return out


def setup_exe() -> Path | None:
    iscc = next((p for p in ISCC_CANDIDATES if p.exists()), None) or (
        Path(shutil.which("iscc")) if shutil.which("iscc") else None)
    if iscc is None:
        print("Inno Setup not found - skipping SkripsiKit-Setup.exe")
        return None
    subprocess.run([str(iscc), f"/DDotmPath={locked_dotm()}", str(ROOT / "installer" / "SkripsiKit.iss")], check=True)
    return DIST / "SkripsiKit-Setup.exe"


if __name__ == "__main__":
    print(portable_zip())
    print(source_zip())
    print(setup_exe())
