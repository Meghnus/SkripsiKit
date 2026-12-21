import hashlib
import json
import os
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest

from conftest import ROOT

PS = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File"]
REAL_ROOTS = [Path(os.environ["APPDATA"]).resolve()] if os.environ.get("APPDATA") else []
REAL_LEX = (REAL_ROOTS[0] / "Microsoft" / "UProof" / "ExcludeDictionaryID0421.lex") if REAL_ROOTS else None
EYD_DATA = ROOT / "data" / "eyd"
USER_FILES = ("kamus-saya.tsv", "kandidat.tsv")   # the user's own EYD files: never shipped, never overwritten


def _guard(args, script="install.ps1"):
    """Safety: never run install/uninstall against the real %APPDATA% locations. uninstall.ps1 also
    cleans Word's exclusion dictionary, so it must get an explicit -LexPath outside the real %APPDATA%
    (F39: the real ExcludeDictionaryID0421.lex is never written by a test)."""
    args = list(args)
    flags = ["-StartupDir", "-HomeDir"]
    if Path(script).name.lower() == "uninstall.ps1":
        flags.append("-LexPath")
    for flag in flags:
        assert flag in args, f"{flag} must be passed explicitly (default path would hit the real %APPDATA%)"
        p = Path(args[args.index(flag) + 1]).resolve()
        for real in REAL_ROOTS:
            assert real not in p.parents and p != real, f"{flag} points into real APPDATA: {p}"
        if flag == "-LexPath" and REAL_LEX is not None:
            assert p != REAL_LEX.resolve(), f"-LexPath is the real exclusion dictionary: {p}"


def ps(script, *args, **kw):
    _guard(args, script)
    return subprocess.run(PS + [str(ROOT / "installer" / script), *args], capture_output=True, text=True, **kw)


def _real_lex_state():
    if REAL_LEX is None or not REAL_LEX.exists():
        return None
    return hashlib.sha256(REAL_LEX.read_bytes()).hexdigest()


_REAL_LEX_AT_START = []


@pytest.fixture(scope="module", autouse=True)
def _real_lex_untouched():
    """F39: the real exclusion dictionary (or its absence) is the same before and after this module."""
    before = _real_lex_state()
    _REAL_LEX_AT_START.append(before)
    yield
    assert _real_lex_state() == before, "test_installer.py changed the real ExcludeDictionaryID0421.lex"


def _lex_bytes(lines, eol="\r\n", trail=True):
    text = eol.join(lines) + (eol if trail and lines else "")
    return b"\xff\xfe" + text.encode("utf-16-le")


def _write_settings(home, owned, created=False):
    home.mkdir(parents=True, exist_ok=True)
    (home / "settings.json").write_text(
        json.dumps({"eyd": {"lexOwned": owned, "lexCreated": created}}), encoding="utf-8")


def test_guard_rejects_default_paths():
    with pytest.raises(AssertionError):
        _guard(["-Force"])
    if REAL_ROOTS:
        with pytest.raises(AssertionError):
            _guard(["-StartupDir", str(REAL_ROOTS[0] / "Microsoft" / "Word" / "STARTUP"),
                    "-HomeDir", str(REAL_ROOTS[0] / "SkripsiKit")])


def test_guard_rejects_real_lex_path(tmp_path):
    base = ["-StartupDir", str(tmp_path / "STARTUP"), "-HomeDir", str(tmp_path / "SkripsiKit")]
    _guard(base, "install.ps1")                       # install.ps1 never touches the .lex
    with pytest.raises(AssertionError):
        _guard(base, "uninstall.ps1")                 # no -LexPath: the default is the real file
    _guard(base + ["-LexPath", str(tmp_path / "x.lex")], "uninstall.ps1")
    if REAL_LEX is not None:
        with pytest.raises(AssertionError):
            _guard(base + ["-LexPath", str(REAL_LEX)], "uninstall.ps1")
        with pytest.raises(AssertionError):
            _guard(base + ["-LexPath", str(REAL_ROOTS[0] / "other.lex")], "uninstall.ps1")


def test_install_and_uninstall_keep_settings(tmp_path):
    startup, home = tmp_path / "STARTUP", tmp_path / "SkripsiKit"
    r = ps("install.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force")
    assert r.returncode == 0, r.stdout + r.stderr
    assert (startup / "SkripsiKit.dotm").exists()
    assert (home / "docs" / "cara-pakai.html").exists()
    (home / "settings.json").write_text("{}", encoding="utf-8")
    r = ps("uninstall.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-KeepSettings", "-Force",
           "-LexPath", str(tmp_path / "x.lex"))
    assert r.returncode == 0
    assert not (startup / "SkripsiKit.dotm").exists()
    assert (home / "settings.json").exists()


def test_uninstall_remove_settings(tmp_path):
    startup, home = tmp_path / "STARTUP", tmp_path / "SkripsiKit"
    ps("install.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force")
    r = ps("uninstall.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-RemoveSettings", "-Force",
           "-LexPath", str(tmp_path / "x.lex"))
    assert r.returncode == 0
    assert not home.exists()


def test_uninstall_touches_only_skripsikit(tmp_path):
    startup, home = tmp_path / "STARTUP", tmp_path / "SkripsiKit"
    ps("install.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force")
    (startup / "Normal.dotm").write_bytes(b"normal")
    (startup / "Other.dotm").write_bytes(b"other")
    r = ps("uninstall.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-RemoveSettings", "-Force",
           "-LexPath", str(tmp_path / "x.lex"))
    assert r.returncode == 0
    assert (startup / "Normal.dotm").read_bytes() == b"normal"
    assert (startup / "Other.dotm").read_bytes() == b"other"
    assert not (startup / "SkripsiKit.dotm").exists()


def test_uninstall_prompt_answers(tmp_path):
    startup, home = tmp_path / "STARTUP", tmp_path / "SkripsiKit"
    for answer, kept in (("y", False), ("ya", False), ("n", True), ("", True), ("zzz", True)):
        ps("install.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force")
        r = ps("uninstall.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force",
               "-LexPath", str(tmp_path / "x.lex"), input=answer + "\n")
        assert r.returncode == 0, r.stdout + r.stderr
        assert home.exists() == kept, answer
        shutil.rmtree(home, ignore_errors=True)
        assert not (startup / "SkripsiKit.dotm").exists()


def test_uninstall_closed_stdin_keeps_settings(tmp_path):
    startup, home = tmp_path / "STARTUP", tmp_path / "SkripsiKit"
    ps("install.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force")
    r = ps("uninstall.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force",
           "-LexPath", str(tmp_path / "x.lex"), stdin=subprocess.DEVNULL)
    assert r.returncode == 0, r.stdout + r.stderr
    assert home.exists()


def test_uninstall_refuses_wrong_homedir(tmp_path):
    startup = tmp_path / "STARTUP"
    other = tmp_path / "other"
    other.mkdir()
    (other / "sentinel.txt").write_text("x")
    ps("install.ps1", "-StartupDir", str(startup), "-HomeDir", str(tmp_path / "SkripsiKit"), "-Force")
    for bad in (str(other), "", str(tmp_path.anchor), str(tmp_path)):
        r = ps("uninstall.ps1", "-StartupDir", str(startup), "-HomeDir", bad, "-RemoveSettings", "-Force",
               "-LexPath", str(tmp_path / "x.lex"))
        assert r.returncode != 0, bad
        assert (other / "sentinel.txt").exists()
        assert (startup / "SkripsiKit.dotm").exists(), "nothing may be deleted on refusal"
        assert tmp_path.exists()


def test_uninstall_removes_named_skripsikit_dir(tmp_path):
    startup, home = tmp_path / "STARTUP", tmp_path / "skripsikit"
    ps("install.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force")
    r = ps("uninstall.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-RemoveSettings", "-Force",
           "-LexPath", str(tmp_path / "x.lex"))
    assert r.returncode == 0, r.stdout + r.stderr
    assert not home.exists()


def _run_with_fake_word(script, tmp_path):
    """Run a script with Get-Process shadowed so that 'Word is running' regardless of owner's state."""
    startup, home, lex = tmp_path / "STARTUP", tmp_path / "SkripsiKit", tmp_path / "x.lex"
    _guard(["-StartupDir", str(startup), "-HomeDir", str(home), "-LexPath", str(lex)], script)
    extra = f" -LexPath '{lex}'" if script == "uninstall.ps1" else ""
    cmd = ("function Get-Process { 'fake-word' }; "
           f"& '{ROOT / 'installer' / script}' -StartupDir '{startup}' -HomeDir '{home}'{extra}; exit $LASTEXITCODE")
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
    _write_settings(home, ["dimana"])
    lex = tmp_path / "x.lex"
    lex.write_bytes(_lex_bytes(["dimana"]))
    r, _, _ = _run_with_fake_word("uninstall.ps1", tmp_path)
    assert r.returncode == 2, r.stdout + r.stderr
    assert (startup / "SkripsiKit.dotm").exists()
    assert lex.read_bytes() == _lex_bytes(["dimana"]), "nothing is cleaned while Word is open"


def test_scripts_are_ascii_and_bat_wrappers():
    for n in ("install.ps1", "uninstall.ps1", "install.bat", "uninstall.bat", "eyd-lex-clean.ps1"):
        (ROOT / "installer" / n).read_bytes().decode("ascii")
    assert "uninstall.ps1" in (ROOT / "installer" / "uninstall.bat").read_text()


def test_portable_zip_contents():
    subprocess.run([sys.executable, str(ROOT / "tools" / "package.py")], check=True)
    with zipfile.ZipFile(ROOT / "dist" / "SkripsiKit-portable.zip") as z:
        names = set(z.namelist())
    for n in ["SkripsiKit/SkripsiKit.dotm", "SkripsiKit/install.bat", "SkripsiKit/uninstall.bat",
              "SkripsiKit/install.ps1", "SkripsiKit/uninstall.ps1", "SkripsiKit/LICENSE.txt",
              "SkripsiKit/NOTICE.md"]:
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
    assert (tmp_path / "h" / "eyd" / "rules.json").read_bytes() == (EYD_DATA / "rules.json").read_bytes()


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


# ---------------------------------------------------------------- EYD data and the .lex cleaner (Task 33)
def _shipped_eyd_files():
    return sorted(p.name for p in EYD_DATA.iterdir() if p.is_file() and p.name not in USER_FILES)


def test_portable_zip_contains_eyd_data():
    subprocess.run([sys.executable, str(ROOT / "tools" / "package.py")], check=True)
    with zipfile.ZipFile(ROOT / "dist" / "SkripsiKit-portable.zip") as z:
        names = set(z.namelist())
        assert "SkripsiKit/eyd-lex-clean.ps1" in names
        for n in _shipped_eyd_files():
            assert z.read(f"SkripsiKit/eyd/{n}") == (EYD_DATA / n).read_bytes(), n
    for n in ("rules.json", "baku.tsv", "LICENSE-DATA.md", "LICENSE-hunspell-id.txt", "LICENSE-SCOWL.txt"):
        assert f"SkripsiKit/eyd/{n}" in names
    assert not [n for n in names if Path(n).name in USER_FILES]


def test_install_copies_eyd_keeps_kamus_saya(tmp_path):
    # a portable folder that (wrongly) carries the user's own files: install.ps1 still never copies them
    pkg = tmp_path / "pkg"
    (pkg / "eyd").mkdir(parents=True)
    shutil.copy2(ROOT / "installer" / "install.ps1", pkg / "install.ps1")
    (pkg / "SkripsiKit.dotm").write_bytes(b"dotm")
    (pkg / "eyd" / "rules.json").write_bytes(b'{"new": 1}')
    (pkg / "eyd" / "baku.tsv").write_bytes(b"# new\n")
    for n in USER_FILES:
        (pkg / "eyd" / n).write_bytes(b"shipped " + n.encode())
    startup, home = tmp_path / "STARTUP", tmp_path / "SkripsiKit"
    (home / "eyd").mkdir(parents=True)
    (home / "eyd" / "rules.json").write_bytes(b'{"old": 1}')
    (home / "eyd" / "kamus-saya.tsv").write_bytes(b"kata\nsaya\n")
    args = ["-StartupDir", str(startup), "-HomeDir", str(home), "-Force"]
    _guard(args, "install.ps1")
    r = subprocess.run(PS + [str(pkg / "install.ps1"), *args], capture_output=True, text=True)
    assert r.returncode == 0, r.stdout + r.stderr
    assert (home / "eyd" / "rules.json").read_bytes() == b'{"new": 1}'       # shipped data is updated
    assert (home / "eyd" / "baku.tsv").read_bytes() == b"# new\n"
    assert (home / "eyd" / "kamus-saya.tsv").read_bytes() == b"kata\nsaya\n"  # the user's list stays
    assert not (home / "eyd" / "kandidat.tsv").exists()

    # from the repo (data\eyd next to installer\): every shipped data file lands in <home>\eyd
    startup2, home2 = tmp_path / "STARTUP2", tmp_path / "b" / "SkripsiKit"
    (home2 / "eyd").mkdir(parents=True)
    (home2 / "eyd" / "kamus-saya.tsv").write_bytes(b"kata\nmilik\n")
    (home2 / "eyd" / "kandidat.tsv").write_bytes(b"kata\ncalon\n")
    r = ps("install.ps1", "-StartupDir", str(startup2), "-HomeDir", str(home2), "-Force")
    assert r.returncode == 0, r.stdout + r.stderr
    for n in _shipped_eyd_files():
        assert (home2 / "eyd" / n).read_bytes() == (EYD_DATA / n).read_bytes(), n
    assert (home2 / "eyd" / "kamus-saya.tsv").read_bytes() == b"kata\nmilik\n"
    assert (home2 / "eyd" / "kandidat.tsv").read_bytes() == b"kata\ncalon\n"


def test_uninstall_cleans_owned_lex_entries(tmp_path):
    startup, home, lex = tmp_path / "STARTUP", tmp_path / "SkripsiKit", tmp_path / "UProof" / "x.lex"
    lex.parent.mkdir()
    ps("install.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force")
    _write_settings(home, ["dimana", "Dimana"])
    lex.write_bytes(_lex_bytes(["punyaku", "dimana", "Dimana", "lain"]))
    r = ps("uninstall.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-KeepSettings", "-Force",
           "-LexPath", str(lex))
    assert r.returncode == 0, r.stdout + r.stderr
    assert lex.read_bytes() == _lex_bytes(["punyaku", "lain"])
    assert (home / "settings.json").exists()

    # order: the cleaner runs before the settings (which name the owned entries) are removed
    ps("install.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force")
    _write_settings(home, ["dimana"])
    lex.write_bytes(_lex_bytes(["punyaku", "dimana"]))
    r = ps("uninstall.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-RemoveSettings", "-Force",
           "-LexPath", str(lex))
    assert r.returncode == 0, r.stdout + r.stderr
    assert lex.read_bytes() == _lex_bytes(["punyaku"])
    assert not home.exists() and not (startup / "SkripsiKit.dotm").exists()

    # a file SkripsiKit created that holds only its own entries goes away
    ps("install.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force")
    _write_settings(home, ["dimana"], created=True)
    lex.write_bytes(_lex_bytes(["dimana"]))
    r = ps("uninstall.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-KeepSettings", "-Force",
           "-LexPath", str(lex))
    assert r.returncode == 0, r.stdout + r.stderr
    assert not lex.exists()

    # a file without owned entries is not written at all (F39)
    other = tmp_path / "UProof" / "y.lex"
    other.write_bytes(_lex_bytes(["punyaku"]))
    before = other.stat().st_mtime_ns
    ps("install.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force")
    r = ps("uninstall.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-KeepSettings", "-Force",
           "-LexPath", str(other))
    assert r.returncode == 0, r.stdout + r.stderr
    assert other.read_bytes() == _lex_bytes(["punyaku"]) and other.stat().st_mtime_ns == before


@pytest.mark.parametrize("cleaner", ["throws", "exitcode", "missing"])
def test_uninstall_keeps_settings_when_lex_clean_fails(tmp_path, cleaner):
    """Without a cleaned .lex the settings (the list of owned entries) stay, so a later uninstall can retry."""
    pkg = tmp_path / "pkg"
    pkg.mkdir()
    shutil.copy2(ROOT / "installer" / "uninstall.ps1", pkg / "uninstall.ps1")
    if cleaner == "throws":       # a terminating error under the inherited Stop preference: the catch branch
        (pkg / "eyd-lex-clean.ps1").write_text("Write-Error 'boom'\r\nexit 1\r\n", encoding="ascii")
    if cleaner == "exitcode":     # a plain non-zero exit: the $LASTEXITCODE branch
        (pkg / "eyd-lex-clean.ps1").write_text("exit 3\r\n", encoding="ascii")
    startup, home, lex = tmp_path / "STARTUP", tmp_path / "SkripsiKit", tmp_path / "x.lex"
    startup.mkdir()
    (startup / "SkripsiKit.dotm").write_bytes(b"dotm")
    _write_settings(home, ["dimana"])
    lex.write_bytes(_lex_bytes(["dimana"]))
    args = ["-StartupDir", str(startup), "-HomeDir", str(home), "-RemoveSettings", "-Force", "-LexPath", str(lex)]
    _guard(args, "uninstall.ps1")
    r = subprocess.run(PS + [str(pkg / "uninstall.ps1"), *args], capture_output=True, text=True)
    assert r.returncode == 0, r.stdout + r.stderr
    assert not (startup / "SkripsiKit.dotm").exists()
    assert (home / "settings.json").exists(), r.stdout
    assert lex.read_bytes() == _lex_bytes(["dimana"])


def test_iss_ships_eyd_and_cleans_lex():
    import re
    iss = (ROOT / "installer" / "SkripsiKit.iss").read_text(encoding="utf-8")
    lines = [ln.strip() for ln in iss.splitlines()]
    eyd = [ln for ln in lines if ln.startswith('Source: "..\\data\\eyd\\*"')]
    assert len(eyd) == 1 and 'DestDir: "{app}\\eyd"' in eyd[0] and "ignoreversion" in eyd[0]
    for n in USER_FILES:
        assert n in eyd[0], "the user's own files are excluded from [Files]"
    assert any(ln.startswith('Source: "eyd-lex-clean.ps1"; DestDir: "{app}"') for ln in lines)
    # review M1: no [UninstallRun] (Inno ignores its exit code); [Code] runs the cleaner with Exec instead
    assert "[UninstallRun]" not in iss
    norm = re.sub(r"\s+", " ", iss.split("[Code]", 1)[1])
    func = re.search(r"function RunLexCleaner\(\): Boolean; (.*?) end; procedure", norm).group(1)
    assert "Exec(ExpandConstant('{sys}\\WindowsPowerShell\\v1.0\\powershell.exe')" in func   # M6
    assert "'-NoProfile -ExecutionPolicy Bypass -File \"' + Script + '\" -SettingsPath \"' + " \
           "ExpandConstant('{app}\\settings.json') + '\"'" in func                             # M5
    assert "Script := ExpandConstant('{app}\\eyd-lex-clean.ps1');" in func
    assert "SW_HIDE, ewWaitUntilTerminated, ResultCode) then Result := (ResultCode = 0);" in func
    proc = re.search(r"procedure CurUninstallStepChanged\(CurUninstallStep: TUninstallStep\); begin (.*) end;",
                     norm).group(1)
    # order: the cleaner runs at usUninstall, before Inno removes any file; settings only at usPostUninstall
    assert proc.startswith("if CurUninstallStep = usUninstall then LexCleanOk := RunLexCleaner(); ")
    post = re.fullmatch(r".*?if CurUninstallStep = usPostUninstall then begin (.*) end;", proc).group(1)
    assert post.startswith("if not LexCleanOk then ")
    assert post.index("else if MsgBox('Hapus juga pengaturan") < post.index("DelTree(")
    assert iss.count("DelTree(") == 1 and norm.index("DelTree(") > norm.index("usPostUninstall then")


def test_kept_settings_no_longer_claim_cleaned_entries(tmp_path):
    """Review M2: after a clean, settings kept by the uninstall list no owned entry; everything else stays."""
    startup, home, lex = tmp_path / "STARTUP", tmp_path / "SkripsiKit", tmp_path / "x.lex"
    tpl = ('{\r\n  "enabled": true,\r\n  "lang": "caf\\u00e9 \\"q\\"",\r\n  "eyd": {\r\n    "live": true,\r\n'
           '    "lexOwned": [\r\n      %s\r\n    ],\r\n    "lexCreated": %s,\r\n    "lexConsent": "ya"\r\n  }\r\n}')
    owned = '"dimana",\r\n      "Dimana",\r\n      "a\\"b"'
    cases = [
        # (lex lines, created, lex after, created after, utf-8 BOM)
        (["punyaku", "dimana", "Dimana"], "true", ["punyaku"], "true", False),
        (["dimana", "Dimana"], "true", None, "false", True),
        (["punyaku"], "false", ["punyaku"], "false", False),        # stale ownership: .lex untouched
    ]
    for lines, created, after, created_after, bom in cases:
        ps("install.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-Force")
        raw = (tpl % (owned, created)).encode("utf-8")
        (home / "settings.json").write_bytes((b"\xef\xbb\xbf" if bom else b"") + raw)
        lex.write_bytes(_lex_bytes(lines))
        mtime = lex.stat().st_mtime_ns
        r = ps("uninstall.ps1", "-StartupDir", str(startup), "-HomeDir", str(home), "-KeepSettings", "-Force",
               "-LexPath", str(lex))
        assert r.returncode == 0, r.stdout + r.stderr
        if after is None:
            assert not lex.exists()
        else:
            assert lex.read_bytes() == _lex_bytes(after)
            if after == lines:
                assert lex.stat().st_mtime_ns == mtime
        want = (tpl % ("", created_after)).replace("[\r\n      \r\n    ]", "[]").encode("utf-8")
        assert (home / "settings.json").read_bytes() == (b"\xef\xbb\xbf" if bom else b"") + want, lines
        assert json.loads(want)["eyd"]["lexOwned"] == []
        assert not list(home.glob("*.tmp"))


def test_existing_uninstall_tests_leave_real_lex_untouched():
    """F39 (last in this module): the real .lex sha256, or its absence, is what it was at module start."""
    assert _REAL_LEX_AT_START, "module fixture did not run"
    assert _real_lex_state() == _REAL_LEX_AT_START[0]


def test_source_zip_carries_the_source_licence_and_no_private_folders():
    """The source zip: tracked files only, source licence at the root, both licences named; the only PDF is the
    generated user guide (docs/panduan), never a thesis or a downloaded guideline."""
    import importlib.util
    spec = importlib.util.spec_from_file_location("package", ROOT / "tools" / "package.py")
    package = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(package)
    out = package.source_zip()
    with zipfile.ZipFile(out) as z:
        names = z.namelist()
        top = names[0]
        assert top == f"SkripsiKit-source-{package.app_version()}/"
        assert z.read(top + "LICENSE").decode("utf-8").startswith("LISENSI KODE SUMBER SKRIPSIKIT")
        assert "PolyForm Noncommercial" in z.read(top + "LICENSE-APP.txt").decode("utf-8")
        assert top + "NOTICE.md" in names
    assert not [n for n in names if "/.superpowers/" in n or "/dist/" in n or n.endswith(".docx")
                or (n.endswith(".pdf") and n != top + "docs/panduan/cara-pakai.pdf")]
