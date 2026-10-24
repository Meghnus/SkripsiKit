"""Build a spike probe template (a small .dotm) with the SkripsiKit build machinery.

    python docs/research/eyd/spikes/probes/make_probe.py OUT.dotm MODULE.bas [MODULE.cls ...] [FORM.json ...]
                                                          [--ribbon CUSTOMUI.xml] [--ribbon14 CUSTOMUI14.xml]

* .bas / .cls arguments are VBA modules; they are normalised like tools/build.py does (ASCII, CRLF).
* .json arguments are form layouts in the src/forms format (name, caption, width, height, controls,
  code in the sibling .vba file); a probe with no form passes none, so the build call is exactly
  `_build_in_word(modules, [], out)`.
* The build runs in a private hidden Word through tools/build.py::_build_in_word (VBOM guard
  included: AccessVBOM is restored afterwards).
* The macro table is ALWAYS injected (tools/build.py::inject_macro_table): without it Word often runs
  no AutoExec and no OnTime target, and a spike would wrongly conclude that ticks are not delivered.
* --ribbon XML is injected with tools/build.py::inject_ribbon: customUI/customUI.xml, 2006 relationship
  (the 2006/01 part, as the product build does).
* --ribbon14 XML is added as customUI/customUI14.xml with the 2007 relationship type (the 2009/07 part that
  Word 2010+ reads; Spike 2). Both options together give a template with both parts.

The probe is a finding tool, not product code: nothing here is shipped. Probes load the result into a
shell-started Word with AddIns.Add(path, True), unload it the same way and call _forget_addin.
"""
from __future__ import annotations

import argparse
import sys
import tempfile
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[5]
sys.path.insert(0, str(ROOT / "tools"))
import pythoncom  # noqa: E402

import build  # noqa: E402  (tools/build.py)
from wordsession import LeftoverGuard  # noqa: E402

UI14_REL = ('<Relationship Id="skCustomUI14" '
            'Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" '
            'Target="customUI/customUI14.xml"/>')


def inject_ribbon14(dotm: Path, xml_path: Path) -> None:
    """Add the 2009/07 part (customUI/customUI14.xml) and its 2007 relationship (Spike 2)."""
    tmp = dotm.with_suffix(".tmp14")
    with zipfile.ZipFile(dotm) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename == "customUI/customUI14.xml":
                continue
            data = zin.read(item.filename)
            if item.filename == "_rels/.rels":
                text = data.decode("utf-8")
                if "skCustomUI14" not in text:
                    text = text.replace("</Relationships>", UI14_REL + "</Relationships>")
                data = text.encode("utf-8")
            zout.writestr(item, data)
        zout.writestr("customUI/customUI14.xml", xml_path.read_bytes())
    tmp.replace(dotm)


def make_probe(out: Path, sources: list[Path], ribbon: Path | None = None,
               ribbon14: Path | None = None) -> Path:
    out = out.resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    if out.exists():
        out.unlink()
    layouts = [s for s in sources if s.suffix.lower() == ".json"]
    code = [s for s in sources if s.suffix.lower() in (".bas", ".cls")]
    other = [s for s in sources if s not in layouts and s not in code]
    if other:
        raise SystemExit(f"make_probe: unknown source type {other}")
    if not code:
        raise SystemExit("make_probe: at least one .bas/.cls module is needed")
    # _build_in_word rewrites build/gen/references.txt; keep the product build's copy as it was
    refs_old = build.REFS_FILE.read_bytes() if build.REFS_FILE.exists() else None
    build.REFS_FILE.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="sk-probe-") as tmp:
        modules = [build.normalize_module(s, Path(tmp)) for s in code]
        pythoncom.CoInitialize()
        try:
            build._build_in_word(modules, layouts, out)
        finally:
            if refs_old is None:
                build.REFS_FILE.unlink(missing_ok=True)
            else:
                build.REFS_FILE.write_bytes(refs_old)
        build.inject_macro_table(out, modules)
    if ribbon is not None:
        build.inject_ribbon(out, ribbon)
    if ribbon14 is not None:
        inject_ribbon14(out, ribbon14)
    return out


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("out", type=Path)
    ap.add_argument("sources", type=Path, nargs="+")
    ap.add_argument("--ribbon", type=Path)
    ap.add_argument("--ribbon14", type=Path)
    a = ap.parse_args(argv)
    with LeftoverGuard("make_probe"):
        print(make_probe(a.out, [s.resolve() for s in a.sources], a.ribbon, a.ribbon14))
    return 0


if __name__ == "__main__":
    sys.exit(main())
