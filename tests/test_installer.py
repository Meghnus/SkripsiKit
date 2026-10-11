import os
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

from conftest import ROOT

PS = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File"]
REAL_ROOTS = [Path(os.environ["APPDATA"]).resolve()] if os.environ.get("APPDATA") else []


def _guard(args):
    """Safety: never run install/uninstall against the real %APPDATA% locations."""
    args = list(args)
    for flag in ("-StartupDir", "-HomeDir"):
        assert flag in args, f"{flag} must be passed explicitly (default path would hit the real %APPDATA%)"
        p = Path(args[args.index(flag) + 1]).resolve()
        for real in REAL_ROOTS:
            assert real not in p.parents and p != real, f"{flag} points into real APPDATA: {p}"


def ps(script, *args, **kw):
    _guard(args)
    return subprocess.run(PS + [str(ROOT / "installer" / script), *args], capture_output=True, text=True, **kw)


def test_guard_rejects_default_paths():
    import pytest
    with pytest.raises(AssertionError):
        _guard(["-Force"])
    if REAL_ROOTS:
        with pytest.raises(AssertionError):
            _guard(["-StartupDir", str(REAL_ROOTS[0] / "Microsoft" / "Word" / "STARTUP"),
                    "-HomeDir", str(REAL_ROOTS[0] / "SkripsiKit")])


def test_install_and_uninstall_keep_settings(tmp_path):
    startup, home = tmp_path / "STARTUP", tmp_path / "SkripsiKit"
    r = ps("install.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force")
    assert r.returncode == 0, r.stdout + r.stderr
    assert (startup / "SkripsiKit.dotm").exists()
    assert (home / "docs" / "cara-pakai.html").exists()
    (home / "settings.json").write_text("{}", encoding="utf-8")
    r = ps("uninstall.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-KeepSettings", "-Force")
    assert r.returncode == 0
    assert not (startup / "SkripsiKit.dotm").exists()
    assert (home / "settings.json").exists()


def test_uninstall_remove_settings(tmp_path):
    startup, home = tmp_path / "STARTUP", tmp_path / "SkripsiKit"
    ps("install.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force")
    r = ps("uninstall.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-RemoveSettings", "-Force")
    assert r.returncode == 0
    assert not home.exists()


def test_uninstall_touches_only_skripsikit(tmp_path):
    startup, home = tmp_path / "STARTUP", tmp_path / "SkripsiKit"
    ps("install.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force")
    (startup / "Normal.dotm").write_bytes(b"normal")
    (startup / "Other.dotm").write_bytes(b"other")
    r = ps("uninstall.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-RemoveSettings", "-Force")
    assert r.returncode == 0
    assert (startup / "Normal.dotm").read_bytes() == b"normal"
    assert (startup / "Other.dotm").read_bytes() == b"other"
    assert not (startup / "SkripsiKit.dotm").exists()


def test_uninstall_prompt_answers(tmp_path):
    startup, home = tmp_path / "STARTUP", tmp_path / "SkripsiKit"
    for answer, kept in (("y", False), ("ya", False), ("n", True), ("", True), ("zzz", True)):
        ps("install.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force")
        r = ps("uninstall.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force",
               input=answer + "\n")
        assert r.returncode == 0, r.stdout + r.stderr
        assert home.exists() == kept, answer
        shutil.rmtree(home, ignore_errors=True)
        assert not (startup / "SkripsiKit.dotm").exists()


def test_uninstall_closed_stdin_keeps_settings(tmp_path):
    startup, home = tmp_path / "STARTUP", tmp_path / "SkripsiKit"
    ps("install.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force")
    r = ps("uninstall.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force",
           stdin=subprocess.DEVNULL)
    assert r.returncode == 0, r.stdout + r.stderr
    assert home.exists()


def test_uninstall_refuses_wrong_homedir(tmp_path):
    startup = tmp_path / "STARTUP"
    other = tmp_path / "other"
    other.mkdir()
    (other / "sentinel.txt").write_text("x")
    ps("install.ps1", "-StartupDir", str(startup), "-HomeDir", str(tmp_path / "SkripsiKit"), "-Force")
    for bad in (str(other), "", str(tmp_path.anchor), str(tmp_path)):
        r = ps("uninstall.ps1", "-StartupDir", str(startup), "-HomeDir", bad, "-RemoveSettings", "-Force")
        assert r.returncode != 0, bad
        assert (other / "sentinel.txt").exists()
        assert (startup / "SkripsiKit.dotm").exists(), "nothing may be deleted on refusal"
        assert tmp_path.exists()


def test_uninstall_removes_named_skripsikit_dir(tmp_path):
    startup, home = tmp_path / "STARTUP", tmp_path / "skripsikit"
    ps("install.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force")
    r = ps("uninstall.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-RemoveSettings", "-Force")
    assert r.returncode == 0, r.stdout + r.stderr
    assert not home.exists()


def _run_with_fake_word(script, tmp_path):
    """Run a script with Get-Process shadowed so that 'Word is running' regardless of owner's state."""
    startup, home = tmp_path / "STARTUP", tmp_path / "SkripsiKit"
    _guard(["-StartupDir", str(startup), "-HomeDir", str(home)])
    cmd = ("function Get-Process { 'fake-word' }; "
           f"& '{ROOT / 'installer' / script}' -StartupDir '{startup}' -HomeDir '{home}'; exit $LASTEXITCODE")
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", cmd],
                       capture_output=True, text=True)
    return r, startup, home


def test_install_refuses_when_word_running(tmp_path):
    r, startup, home = _run_with_fake_word("install.ps1", tmp_path)
    assert r.returncode == 2, r.stdout + r.stderr
    assert not startup.exists() and not home.exists()


def test_uninstall_refuses_when_word_running(tmp_path):
    startup, home = tmp_path / "STARTUP", tmp_path / "SkripsiKit"
    ps("install.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force")
    r, _, _ = _run_with_fake_word("uninstall.ps1", tmp_path)
    assert r.returncode == 2, r.stdout + r.stderr
    assert (startup / "SkripsiKit.dotm").exists()


def test_scripts_are_ascii_and_bat_wrappers():
    for n in ("install.ps1", "uninstall.ps1", "install.bat", "uninstall.bat"):
        (ROOT / "installer" / n).read_bytes().decode("ascii")
    assert "uninstall.ps1" in (ROOT / "installer" / "uninstall.bat").read_text()


def test_portable_zip_contents():
    subprocess.run([sys.executable, str(ROOT / "tools" / "package.py")], check=True)
    with zipfile.ZipFile(ROOT / "dist" / "SkripsiKit-portable.zip") as z:
        names = set(z.namelist())
    for n in ["SkripsiKit/SkripsiKit.dotm", "SkripsiKit/install.bat", "SkripsiKit/uninstall.bat",
              "SkripsiKit/install.ps1", "SkripsiKit/uninstall.ps1", "SkripsiKit/LICENSE.txt"]:
        assert n in names


def test_portable_install_from_unzipped_folder(tmp_path):
    subprocess.run([sys.executable, str(ROOT / "tools" / "package.py")], check=True)
    with zipfile.ZipFile(ROOT / "dist" / "SkripsiKit-portable.zip") as z:
        z.extractall(tmp_path / "x")
    script = tmp_path / "x" / "SkripsiKit" / "install.ps1"
    startup = tmp_path / "STARTUP"
    args = ["-StartupDir", str(startup), "-HomeDir", str(tmp_path / "h"), "-Force"]
    _guard(args)
    r = subprocess.run(PS + [str(script), *args], capture_output=True, text=True)
    assert r.returncode == 0, r.stdout + r.stderr
    assert (startup / "SkripsiKit.dotm").exists()


def _expected_startup_dir():
    import winreg
    for v in ("16.0", "15.0", "14.0", "12.0"):
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, rf"Software\Microsoft\Office\{v}\Word\Options") as k:
                val = winreg.QueryValueEx(k, "STARTUP-PATH")[0]
        except OSError:
            continue
        if val:
            return os.path.expandvars(val).rstrip("\\")
    return str(Path(os.environ["APPDATA"]) / "Microsoft" / "Word" / "STARTUP")


def test_startup_dir_follows_word_setting():
    """M17 (read-only): the scripts' default Startup folder is Word's STARTUP-PATH when set."""
    import re
    for script in ("install.ps1", "uninstall.ps1"):
        text = (ROOT / "installer" / script).read_text(encoding="utf-8")
        func = re.search(r"function Get-WordStartupDir \{.*?\n\}\n", text.replace("\r\n", "\n"), re.S).group(0)
        assert "[string]$StartupDir = ''" in text
        r = subprocess.run(["powershell", "-NoProfile", "-Command", func + "\nGet-WordStartupDir"],
                           capture_output=True, text=True, timeout=60)
        assert r.stdout.strip().lower() == _expected_startup_dir().lower(), (script, r.stdout, r.stderr)
    iss = (ROOT / "installer" / "SkripsiKit.iss").read_text(encoding="utf-8")
    assert 'DestDir: "{code:WordStartupDir}"' in iss and "function WordStartupDir(Param: String): String;" in iss
