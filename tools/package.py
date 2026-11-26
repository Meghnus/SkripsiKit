"""Create dist/SkripsiKit-portable.zip and, if Inno Setup is installed, dist/SkripsiKit-Setup.exe."""
import shutil
import subprocess
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DIST = ROOT / "dist"
USER_EYD_FILES = {"kamus-saya.tsv", "kandidat.tsv"}
ISCC_CANDIDATES = [
    Path(r"C:\Program Files (x86)\Inno Setup 6\ISCC.exe"),
    Path.home() / "AppData/Local/Programs/Inno Setup 6/ISCC.exe",
]


def portable_zip() -> Path:
    out = DIST / "SkripsiKit-portable.zip"
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        z.write(DIST / "SkripsiKit.dotm", "SkripsiKit/SkripsiKit.dotm")
        for name in ("install.ps1", "uninstall.ps1", "install.bat", "uninstall.bat", "eyd-lex-clean.ps1"):
            z.write(ROOT / "installer" / name, f"SkripsiKit/{name}")
        for html in (ROOT / "docs" / "panduan").glob("*.html"):
            z.write(html, f"SkripsiKit/docs/{html.name}")
        # EYD data next to install.ps1 (it copies eyd\ to %APPDATA%\SkripsiKit\eyd); the user's own
        # kamus-saya.tsv / kandidat.tsv are never shipped
        for f in sorted((ROOT / "data" / "eyd").iterdir()):
            if f.is_file() and f.name not in USER_EYD_FILES:
                z.write(f, f"SkripsiKit/eyd/{f.name}")
        z.write(ROOT / "LICENSE", "SkripsiKit/LICENSE.txt")
        z.write(ROOT / "NOTICE.md", "SkripsiKit/NOTICE.md")
    return out


def setup_exe() -> Path | None:
    iscc = next((p for p in ISCC_CANDIDATES if p.exists()), None) or (
        Path(shutil.which("iscc")) if shutil.which("iscc") else None)
    if iscc is None:
        print("Inno Setup not found - skipping SkripsiKit-Setup.exe")
        return None
    subprocess.run([str(iscc), str(ROOT / "installer" / "SkripsiKit.iss")], check=True)
    return DIST / "SkripsiKit-Setup.exe"


if __name__ == "__main__":
    print(portable_zip())
    print(setup_exe())
