"""Task 7: rules.json schema (pure Python, no Word).

The validator below knows every key of the schema in the plan (Task 7). The families (Tasks 9, 12-21)
add rules to data/eyd/rules.json; this file guards their shape, order and scope.
Run with `python -m pytest -q tests/test_eyd_schema.py`.
"""
import copy
import json
import re
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data" / "eyd"
RULES = DATA / "rules.json"
LICENCE = ("Copyright (c) 2026 Meghnus. PolyForm Noncommercial 1.0.0 atau lisensi komersial dari pemilik; "
           "lihat data/eyd/LICENSE-DATA.md.")

TOP_KEYS = {"version", "eydBase", "licence", "settings", "lists", "rules"}
SETTING_KEYS = {"englishRatio", "shortParaWords", "ignoreContext", "dataHintCount", "dataHintRatio",
                "dataHintMinWords"}
RULE_KEYS = {"id", "category", "group", "eyd", "zones", "message", "patterns", "native", "messages",
             "note", "contested", "defaultOff", "demoted", "lexical"}
PATTERN_KEYS = {"match", "notBefore", "notAfter", "before", "span", "fix", "category", "categoryFrom",
                "confirmLexicon", "requireConfirm", "message"}
PRED_KEYS = {"k", "eq", "in", "notIn", "like", "notLike", "case", "minLen", "maxLen", "tab", "nbsp",
             "bos", "notBos", "lex", "eng", "split", "phrase", "opt"}
SPLIT_KEYS = {"head", "sep", "tail", "pun", "nya"}
KINDS = {"w", "n", "p", "s", "x", "u", "a", "*"}
CASES = {"lower", "upper1", "upper", "notLower"}
CATEGORIES = {"A", "B", "C"}
GROUPS = {"tidakBaku", "kataDepan", "penulisanKata", "tandaBaca", "hurufKapital", "angka", "hurufMiring"}
ZONES = {"isi", "poin", "judul", "keterangan", "tabel", "catatan"}
CAPTURES = {str(i) for i in range(1, 10)} | {"h", "t", "ph"}
NATIVE_CAPTURES = {"stem", "digits"}
DEL_FIX = "{del}"      # M4: a fix that is exactly this deletes the span (suggestion "")
MODIFIER = re.compile(r"^(lower|upper1|nodot|replace:[^:{}]+:[^:{}]*)$")
TEMPLATE = re.compile(r"\{([^{}]*)\}")

# Scope (plan "Tasks 12-21" headings + Task 9): family -> ids in catalogue order.
FAMILIES = {
    "T9 spasi": ["SP-01", "SP-02", "SP-03", "SP-04", "TKR-01"],
    "T12 judul": ["TT-06", "TT-10", "HK-21"],
    "T13 koma": ["TK-01", "TK-02", "TK-02b", "TK-03", "TK-04", "TK-04b", "TK-05", "TK-05b", "TD-01", "TD-03"],
    "T14 di/ke": ["KD-01", "KD-02", "KT-01"],
    "T15 gabungan": ["KT-02", "KT-06", "KT-08", "KT-09", "KT-10", "KT-11"],
    "T16 partikel": ["PR-02", "SA-04a", "SA-04b", "SA-05", "SA-07", "SA-08"],
    "T17 angka": ["AB-01", "AB-03", "AB-04", "AB-06", "AB-07", "AB-08", "AB-11"],
    "T18 kapital": ["HK-07a", "HK-11", "HK-11b", "HK-13", "HK-20"],
    "T19 leksikal": ["LX-A", "LX-B", "LX-R", "US-01", "US-03", "US-08", "HM-03"],
    "T20 meN-": ["MF-01", "MF-02"],
    "T21 konsonan": ["LX-K"],
}
SCOPE = [i for ids in FAMILIES.values() for i in ids]
# P12 order (plan, line before Task 12). A "*" group expands in catalogue order (the row order of
# docs/research/eyd/aturan-eyd-v.md, not the family order above). The plan's line omits TD-03;
# ruling (Task 13 hand-off): TD-03 comes right after TD-01.
ORDER = ["KT-08", "KT-09", "KT-10", "KT-11", "KT-02", "LX-A", "LX-B", "LX-R", "KD-01", "KD-02", "KT-01",
         "KT-06", "PR-02", "SA-*", "MF-02", "MF-01", "US-*", "HK-*", "AB-*", "TT-*", "TK-*", "TD-01", "TD-03",
         "SP-*", "TKR-01", "LX-K", "HM-03"]
CONTESTED = {"HK-21": "T12", "AB-06": "T17", "US-08": "T19"}
CATALOGUE = ROOT / "docs" / "research" / "eyd" / "aturan-eyd-v.md"


def catalogue_ids():
    """Rule ids in the row order of the catalogue tables."""
    ids = []
    for line in CATALOGUE.read_text(encoding="utf-8").splitlines():
        m = re.match(r"^\|\s*([A-Z]{2,3}-[0-9A-Z]{1,3}[a-z]?)\s*\|", line)
        if m and m.group(1) not in ids:
            ids.append(m.group(1))
    return ids


def group_members(item):
    prefix = item[:-1]
    return [i for i in SCOPE if i.startswith(prefix) and not (prefix == "TK-" and i.startswith("TKR"))]


def full_order():
    cat = catalogue_ids()
    out = []
    for item in ORDER:
        if item.endswith("*"):
            members = group_members(item)
            assert set(members) <= set(cat), f"{item}: not in the catalogue: {sorted(set(members) - set(cat))}"
            out += sorted(members, key=cat.index)
        else:
            out.append(item)
    return out


def test_full_order_groups_follow_catalogue():
    cat = catalogue_ids()
    order = full_order()
    assert order.index("HK-20") < order.index("HK-21")
    for item in ORDER:
        if item.endswith("*"):
            members = [i for i in order if i in group_members(item)]
            assert members == sorted(members, key=cat.index), item
            pos = [order.index(i) for i in members]
            assert pos == list(range(pos[0], pos[0] + len(pos))), f"{item}: group not contiguous"


# ---------- TSV and list refs ----------

def tsv_header_rows(stem):
    p = DATA / f"{stem}.tsv"
    if not p.exists():
        return None, None
    lines = [ln for ln in p.read_text(encoding="utf-8").split("\n") if ln.strip() and not ln.startswith("#")]
    head = lines[0].rstrip("\r").split("\t")
    rows = [dict(zip(head, ln.rstrip("\r").split("\t"))) for ln in lines[1:]]
    return head, rows


REF = re.compile(r"^@([A-Za-z0-9_-]+)(?::([A-Za-z_]+)(?:>([A-Za-z_]+))?)?(?:\?(.*))?$")


def check_ref(ref, lists, errors, where, depth=0):
    if not isinstance(ref, str) or not ref.startswith("@"):
        errors.append(f"{where}: not a list ref: {ref!r}")
        return
    m = REF.match(ref)
    if not m:
        errors.append(f"{where}: bad list ref {ref!r}")
        return
    name, col, col2, query = m.groups()
    if col is None and query is None and name in lists:
        val = lists[name]
        if isinstance(val, str):
            if depth > 4:
                errors.append(f"{where}: list ref loop at {ref!r}")
            else:
                check_ref(val, lists, errors, f"{where}->{name}", depth + 1)
        return
    head, rows = tsv_header_rows(name)
    if head is None:
        errors.append(f"{where}: {ref!r}: no list or data/eyd/{name}.tsv")
        return
    for c in (col, col2):
        if c is not None and c not in head:
            errors.append(f"{where}: {ref!r}: no column {c!r} in {name}.tsv")
    if query:
        for part in query.split("&"):
            if "=" not in part:
                errors.append(f"{where}: {ref!r}: bad filter {part!r}")
                continue
            k, v = part.split("=", 1)
            if k == "categoryCol":
                if col2 is None:
                    errors.append(f"{where}: {ref!r}: categoryCol only on a map list")
                if v not in head:
                    errors.append(f"{where}: {ref!r}: no column {v!r} in {name}.tsv")
                continue
            if k not in head:
                errors.append(f"{where}: {ref!r}: no column {k!r} in {name}.tsv")
                continue
            wanted = {x.lower() for x in v.split("|")}
            if not any(r.get(k, "").strip().lower() in wanted for r in rows):
                errors.append(f"{where}: {ref!r}: filter {part!r} matches no row")


def is_ref(v):
    return isinstance(v, str) and v.startswith("@")


def check_str_or_list(v, errors, where):
    if isinstance(v, str):
        return
    if not (isinstance(v, list) and v and all(isinstance(x, str) and x for x in v)):
        errors.append(f"{where}: must be a string or a non-empty string array")


def check_list_ref_or_array(v, lists, errors, where, allow_star=False):
    if allow_star and v == "*":
        return
    if is_ref(v):
        check_ref(v, lists, errors, where)
    elif not (isinstance(v, list) and v and all(isinstance(x, str) and x for x in v)):
        errors.append(f"{where}: must be a list ref or a non-empty string array")


def check_predicate(p, lists, errors, where):
    if not isinstance(p, dict):
        errors.append(f"{where}: predicate must be an object")
        return
    for key in p:
        if key not in PRED_KEYS:
            errors.append(f"{where}: unknown predicate key {key!r}")
    k = p.get("k", "w")
    if k not in KINDS:
        errors.append(f"{where}: unknown kind {k!r}")
    if "eq" in p:
        check_str_or_list(p["eq"], errors, f"{where}.eq")
    for key in ("in", "notIn", "phrase"):
        if key in p:
            check_ref(p[key], lists, errors, f"{where}.{key}")
    for key in ("like", "notLike"):
        if key in p:
            check_str_or_list(p[key], errors, f"{where}.{key}")
    if "case" in p and p["case"] not in CASES:
        errors.append(f"{where}: unknown case {p['case']!r}")
    for key in ("minLen", "maxLen"):
        if key in p and not (isinstance(p[key], int) and not isinstance(p[key], bool) and p[key] >= 0):
            errors.append(f"{where}.{key}: must be an integer >= 0")
    for key in ("tab", "nbsp"):
        if key in p:
            if not isinstance(p[key], bool):
                errors.append(f"{where}.{key}: must be true/false")
            if k != "s":
                errors.append(f"{where}.{key}: only for k='s'")
    for key in ("bos", "notBos", "lex", "eng"):
        if key in p and not isinstance(p[key], bool):
            errors.append(f"{where}.{key}: must be true/false")
    if "opt" in p and p["opt"] not in (0, 1):
        errors.append(f"{where}.opt: must be 0 or 1")
    if "split" in p:
        s = p["split"]
        if not isinstance(s, dict):
            errors.append(f"{where}.split: must be an object")
        else:
            for key in s:
                if key not in SPLIT_KEYS:
                    errors.append(f"{where}.split: unknown key {key!r}")
            if "head" not in s or "tail" not in s:
                errors.append(f"{where}.split: needs head and tail")
            if "head" in s:
                check_list_ref_or_array(s["head"], lists, errors, f"{where}.split.head")
            if "tail" in s:
                check_list_ref_or_array(s["tail"], lists, errors, f"{where}.split.tail", allow_star=True)
            if s.get("sep", "") not in ("", "-"):
                errors.append(f"{where}.split.sep: must be '' or '-'")
            for flag in ("pun", "nya"):
                if flag in s and not isinstance(s[flag], bool):
                    errors.append(f"{where}.split.{flag}: must be true/false")


def check_template(text, lists, native, errors, where, extra=()):
    for tok in TEMPLATE.findall(text):
        if tok.startswith("map:"):
            parts = tok.split(":")
            if len(parts) != 3 or parts[2] not in CAPTURES | NATIVE_CAPTURES:
                errors.append(f"{where}: bad map token {{{tok}}}")
            else:
                check_ref("@" + parts[1], lists, errors, f"{where} {{{tok}}}")
            continue
        name, _, mod = tok.partition(":")
        allowed = CAPTURES | set(extra) | (NATIVE_CAPTURES if native else set())
        if name not in allowed:
            errors.append(f"{where}: unknown template token {{{tok}}}")
        if mod and not MODIFIER.match(mod):
            errors.append(f"{where}: unknown modifier in {{{tok}}}")


def check_pattern(pat, lists, native, errors, where, messages=()):
    if not isinstance(pat, dict):
        errors.append(f"{where}: pattern must be an object")
        return
    for key in pat:
        if key not in PATTERN_KEYS:
            errors.append(f"{where}: unknown pattern key {key!r}")
    match = pat.get("match")
    if not (isinstance(match, list) and match):
        errors.append(f"{where}: match must be a non-empty array")
        match = []
    for i, p in enumerate(match):
        check_predicate(p, lists, errors, f"{where}.match[{i}]")
    for key in ("notBefore", "notAfter", "before"):
        if key in pat:
            if not (isinstance(pat[key], list) and pat[key]):
                errors.append(f"{where}.{key}: must be a non-empty predicate array")
            else:
                for i, p in enumerate(pat[key]):
                    check_predicate(p, lists, errors, f"{where}.{key}[{i}]")
    if "span" in pat:
        sp = pat["span"]
        if not (isinstance(sp, list) and len(sp) == 2 and all(isinstance(x, int) for x in sp)
                and 1 <= sp[0] <= sp[1] <= max(len(match), 1)):
            errors.append(f"{where}.span: must be [from, to] inside the match (1-based)")
    if "fix" in pat:
        fix = pat["fix"]
        fixes = [fix] if isinstance(fix, str) else fix
        if not (isinstance(fixes, list) and all(isinstance(f, str) for f in fixes)):
            errors.append(f"{where}.fix: must be a string or a string array")
        else:
            for f in fixes:
                if f == DEL_FIX:
                    continue
                if DEL_FIX in f:
                    errors.append(f"{where}.fix: {DEL_FIX} must be the whole fix")
                    continue
                check_template(f, lists, native, errors, f"{where}.fix")
    if "category" in pat and pat["category"] not in CATEGORIES:
        errors.append(f"{where}.category: {pat['category']!r} not in A/B/C")
    if "categoryFrom" in pat and pat["categoryFrom"] != "row":
        errors.append(f"{where}.categoryFrom: must be 'row'")
    if "confirmLexicon" in pat:
        cl = pat["confirmLexicon"]
        if is_ref(cl):
            check_ref(cl, lists, errors, f"{where}.confirmLexicon")
        elif cl is not True:
            errors.append(f"{where}.confirmLexicon: must be true or a list ref")
    if "message" in pat:
        if not (isinstance(pat["message"], str) and pat["message"] in messages):
            errors.append(f"{where}.message: must name a key of the rule's messages")
    if "requireConfirm" in pat:
        if pat["requireConfirm"] is not True:
            errors.append(f"{where}.requireConfirm: must be true")
        if "confirmLexicon" not in pat:
            errors.append(f"{where}.requireConfirm: needs confirmLexicon")


def validate(doc):
    """Return a list of error strings; empty means valid."""
    errors = []
    if not isinstance(doc, dict):
        return ["top level must be an object"]
    for key in doc:
        if key not in TOP_KEYS:
            errors.append(f"unknown top-level key {key!r}")
    for key in ("version", "eydBase", "licence", "lists", "rules"):
        if key not in doc:
            errors.append(f"missing top-level key {key!r}")
    if not (isinstance(doc.get("version"), int) and doc.get("version", 0) >= 1):
        errors.append("version must be an integer >= 1")
    if not str(doc.get("eydBase", "")).startswith("https://ejaan.kemendikdasmen.go.id/eyd/"):
        errors.append("eydBase must be the EYD V base URL")
    settings = doc.get("settings", {})
    if not isinstance(settings, dict):
        errors.append("settings must be an object")
        settings = {}
    for key, val in settings.items():
        if key not in SETTING_KEYS:
            errors.append(f"unknown settings key {key!r}")
        elif isinstance(val, bool) or not isinstance(val, (int, float)):
            errors.append(f"settings.{key} must be a number")
    lists = doc.get("lists", {})
    if not isinstance(lists, dict):
        errors.append("lists must be an object")
        lists = {}
    for name, val in lists.items():
        if not re.match(r"^[A-Za-z][A-Za-z0-9_]*$", name):
            errors.append(f"lists: bad name {name!r}")
        if isinstance(val, str):
            check_ref(val, lists, errors, f"lists.{name}")
        elif not (isinstance(val, list) and val and all(isinstance(x, str) and x.strip() for x in val)):
            errors.append(f"lists.{name}: must be a ref or a non-empty string array")
    rules = doc.get("rules", [])
    if not isinstance(rules, list):
        errors.append("rules must be an array")
        rules = []
    seen = set()
    for n, r in enumerate(rules):
        where = f"rules[{n}]"
        if not isinstance(r, dict):
            errors.append(f"{where}: must be an object")
            continue
        rid = r.get("id")
        where = f"rules[{n}] {rid}"
        for key in r:
            if key not in RULE_KEYS:
                errors.append(f"{where}: unknown rule key {key!r}")
        if not (isinstance(rid, str) and re.match(r"^[A-Z]{2,3}-[0-9A-Z]{1,3}[a-z]?$", rid)):
            errors.append(f"{where}: bad id")
        if rid in seen:
            errors.append(f"{where}: duplicate id")
        seen.add(rid)
        if r.get("category") not in CATEGORIES:
            errors.append(f"{where}: category must be A/B/C")
        if r.get("group") not in GROUPS:
            errors.append(f"{where}: unknown group {r.get('group')!r}")
        if not (isinstance(r.get("eyd"), str) and r["eyd"].strip()):
            errors.append(f"{where}: eyd path must be non-empty")
        if not (isinstance(r.get("message"), str) and r["message"].strip()):
            errors.append(f"{where}: message must be non-empty")
        zones = r.get("zones", ["isi", "poin", "catatan", "tabel"])
        if not (isinstance(zones, list) and zones and set(zones) <= ZONES):
            errors.append(f"{where}: zones must be a non-empty subset of {sorted(ZONES)}")
        native = r.get("native")
        if native is not None and not (isinstance(native, str) and re.match(r"^[A-Za-z0-9_]+$", native)):
            errors.append(f"{where}: native must be a VBA-safe name")
        if "patterns" not in r and native is None:
            errors.append(f"{where}: needs patterns and/or native")
        pats = r.get("patterns", [])
        if "patterns" in r and not (isinstance(pats, list) and pats):
            errors.append(f"{where}: patterns must be a non-empty array")
            pats = []
        for i, pat in enumerate(pats):
            check_pattern(pat, lists, native is not None, errors, f"{where}.patterns[{i}]",
                          r.get("messages") or {})
        msgs = {"message": r.get("message", "")}
        if "messages" in r:
            if not (isinstance(r["messages"], dict) and r["messages"]
                    and all(isinstance(v, str) and v.strip() for v in r["messages"].values())):
                errors.append(f"{where}: messages must map names to non-empty strings")
            else:
                msgs.update({f"messages.{k}": v for k, v in r["messages"].items()})
        for key, text in msgs.items():
            if isinstance(text, str):
                check_template(text, lists, native is not None, errors, f"{where}.{key}",
                               extra=("teks", "saran"))
        for key in ("contested", "defaultOff", "lexical"):
            if key in r and not isinstance(r[key], bool):
                errors.append(f"{where}.{key}: must be true/false")
        if "note" in r and not isinstance(r["note"], str):
            errors.append(f"{where}.note: must be a string")
        if "demoted" in r and not (isinstance(r["demoted"], str) and r["demoted"]):
            errors.append(f"{where}.demoted: must be a non-empty string")
    return errors


def load_rules():
    return json.loads(RULES.read_text(encoding="utf-8"))


def rule_ids():
    return [r["id"] for r in load_rules()["rules"]]


# A rule set that uses every key of the schema (plan Task 7, F25).
FIXTURE = {
    "version": 1, "eydBase": "https://ejaan.kemendikdasmen.go.id/eyd/", "licence": LICENCE,
    "settings": {"englishRatio": 0.6, "shortParaWords": 8, "ignoreContext": 20,
                 "dataHintCount": 3, "dataHintRatio": 0.3, "dataHintMinWords": 15},
    "lists": {"agama": ["islam", "kristen"], "kdTempat": "@kata-depan:kata?jenis=tertutup",
              "gab11": "@gabungan:salah>benar?aturan=KT-11&categoryCol=kategori", "alias": "@kdTempat",
              "kd": "@kata-depan"},
    "rules": [
        {"id": "KD-01", "category": "A", "group": "kataDepan", "eyd": "penulisan-kata/kata-depan/",
         "zones": ["isi", "poin", "catatan", "tabel", "judul", "keterangan"],
         "message": "Kata depan {h} ditulis terpisah dari kata yang mengikutinya.",
         "note": "contoh untuk pemelihara",
         "patterns": [{"match": [{"k": "w", "split": {"head": ["di", "ke", "dari"], "tail": "@kdTempat",
                                                         "pun": True},
                                  "notIn": "@kata-depan:kata?jenis=kecuali"}],
                       "fix": "{h} {t}"},
                      {"match": [{"split": {"head": "@agama", "sep": "-", "tail": "*"}}],
                       "fix": ["{h:upper1}-{t}", "{1:replace:kw:ku}"], "confirmLexicon": "@kd",
                       "requireConfirm": True}]},
        {"id": "KT-11", "category": "B", "group": "penulisanKata", "eyd": "penulisan-kata/gabungan-kata/",
         "message": "Tulis {saran}.",
         "patterns": [{"match": [{"phrase": "@gab11"}], "fix": "{map:gab11:ph}", "categoryFrom": "row",
                       "before": [{"k": "s", "tab": False, "nbsp": False}],
                       "notBefore": [{"k": "p", "eq": ["(", "["]}], "notAfter": [{"k": "*", "opt": 1}],
                       "span": [1, 1], "category": "C"}]},
        {"id": "MF-01", "category": "B", "group": "tidakBaku", "eyd": "penulisan-kata/kata-turunan/",
         "native": "MF01", "message": "Imbuhan meN-/peN- meluluhkan k, p, t, s: {saran}.",
         "messages": {"tanpaKbbi": "Bentuk {teks} tidak ada di daftar."},
         "patterns": [{"match": [{"k": "w", "like": ["me*", "pe*"], "notLike": "mem*", "case": "lower",
                                  "minLen": 4, "maxLen": 30, "bos": False, "notBos": True, "lex": False}],
                       "fix": "{stem:lower}{digits:nodot}", "confirmLexicon": True}]},
        {"id": "HK-21", "category": "B", "group": "hurufKapital", "eyd": "huruf-kapital/",
         "zones": ["judul"], "message": "Judul: {1}.", "contested": True, "defaultOff": True,
         "demoted": "gerbang 2026-11-01",
         "patterns": [{"match": [{"k": "w", "case": "upper1", "eq": "dan"}, {"k": "s"}, {"k": "n"}],
                       "fix": ""}]},
        {"id": "SA-07", "category": "B", "group": "penulisanKata", "eyd": "penulisan-kata/singkatan-dan-akronim/",
         "zones": ["isi", "catatan"], "message": "Sitasi halaman.",
         "messages": {"spasi": "Tambahkan spasi.", "hal": "Gunakan hlm."},
         "patterns": [{"match": [{"k": "w", "eq": "hlm"}, {"k": "p", "eq": "."}, {"k": "n"}], "message": "spasi"},
                      {"match": [{"k": "w", "eq": "hal"}, {"k": "p", "eq": "."}, {"k": "n"}]}]},
    ],
}


# ---------- tests ----------

def test_validator_accepts_full_schema_fixture():
    assert validate(FIXTURE) == []


@pytest.mark.parametrize("mutate, needle", [
    (lambda d: d["rules"][0].update(colour="red"), "unknown rule key 'colour'"),
    (lambda d: d["rules"][0]["patterns"][0].update(after=[{"k": "s"}]), "unknown pattern key 'after'"),
    (lambda d: d["rules"][0]["patterns"][0]["match"][0].update(regex="x"), "unknown predicate key 'regex'"),
    (lambda d: d["rules"][0]["patterns"][0]["match"][0]["split"].update(mid="x"), "unknown key 'mid'"),
    (lambda d: d.update(extra=1), "unknown top-level key 'extra'"),
    (lambda d: d["settings"].update(englishMinWords=3), "unknown settings key"),
    (lambda d: d["rules"][1].update(id="KD-01"), "duplicate id"),
    (lambda d: d["rules"][1].update(category="D"), "category must be A/B/C"),
    (lambda d: d["rules"][1].update(eyd=""), "eyd path must be non-empty"),
    (lambda d: d["rules"][1].update(message=" "), "message must be non-empty"),
    (lambda d: d["lists"].update(kdTempat="@kata-depan:kata?jenis=tidakada"), "matches no row"),
    (lambda d: d["lists"].update(kdTempat="@tidakada"), "no list or data/eyd/tidakada.tsv"),
    (lambda d: d["lists"].update(gab11="@gabungan:salah>betul"), "no column 'betul'"),
    (lambda d: d["rules"][0]["patterns"][0].update(fix="{x}"), "unknown template token"),
    (lambda d: d["rules"][0]["patterns"][0].update(fix="{stem}"), "unknown template token"),
    (lambda d: d["rules"][0]["patterns"][0].update(fix="{h:shout}"), "unknown modifier"),
    (lambda d: d["rules"][0]["patterns"][0]["match"][0].update(tab=True), "only for k='s'"),
    (lambda d: d["rules"][1]["patterns"][0].update(categoryFrom="list"), "categoryFrom"),
    (lambda d: d["rules"][1]["patterns"][0].update(span=[1, 3]), "span"),
    (lambda d: d["rules"][1].update(zones=["isi", "lampiran"]), "zones"),
    (lambda d: d["rules"][0]["patterns"][0].update(fix="a{del}"), "must be the whole fix"),
    (lambda d: d["rules"][0]["patterns"][1].update(requireConfirm=False), "requireConfirm: must be true"),
    (lambda d: d["rules"][0]["patterns"][1].pop("confirmLexicon"), "requireConfirm: needs confirmLexicon"),
    (lambda d: d["rules"][3].pop("patterns"), "needs patterns and/or native"),
    (lambda d: d["rules"][-1]["patterns"][0].update(message="tidakada"), "must name a key of the rule's messages"),
    (lambda d: d["rules"][0]["patterns"][0].update(message="spasi"), "must name a key of the rule's messages"),
])
def test_validator_rejects(mutate, needle):
    bad = copy.deepcopy(FIXTURE)
    mutate(bad)
    errors = validate(bad)
    assert any(needle in e for e in errors), errors


def test_rules_json_valid():
    doc = load_rules()
    assert validate(doc) == []
    assert doc["version"] >= 1
    assert set(doc["settings"]) == SETTING_KEYS               # F26: key `settings`, no englishMinWords


def test_scope_rules_present():
    ids = rule_ids()
    assert not set(ids) - set(SCOPE), f"ids outside the v1 scope: {sorted(set(ids) - set(SCOPE))}"
    skipped = []
    for fam, want in FAMILIES.items():
        have = [i for i in want if i in ids]
        if not have:
            skipped.append(fam)
            continue
        assert have == [i for i in want if i in have] and set(have) == set(want), \
            f"{fam}: incomplete, missing {sorted(set(want) - set(have))}"
    if skipped:
        pytest.skip("families not added yet: " + ", ".join(skipped))
    assert sorted(ids) == sorted(SCOPE)


def test_messages_short():
    kbbi_label = re.compile(r"(^|\s)(n|v|adv|pron|num|ki|cak|ark|kl|ling)\s\S", re.I)
    for r in load_rules()["rules"]:
        texts = [r["message"]] + list(r.get("messages", {}).values())
        for t in texts:
            assert len(t) <= 160, (r["id"], t)
            assert "bentuk tidak baku dari" not in t.lower(), (r["id"], t)
            assert "KBBI VI:" not in t, (r["id"], t)
            assert not kbbi_label.search(t), (r["id"], t)


def test_contested_rules_never_A():
    rules = {r["id"]: r for r in load_rules()["rules"]}
    for rid, r in rules.items():
        if r.get("contested"):
            assert r["category"] in {"B", "C"}, rid
            for p in r.get("patterns", []):
                assert p.get("category", "B") in {"B", "C"}, rid
    missing = []
    for rid, task in CONTESTED.items():
        if rid not in rules:
            missing.append(f"{rid} ({task})")
            continue
        assert rules[rid].get("contested") is True, rid
    if missing:
        pytest.skip("contested rules not added yet: " + ", ".join(missing))


def test_rule_order_compound_before_lexical():
    ids = rule_ids()
    order = full_order()
    assert len(order) == len(SCOPE) and set(order) == set(SCOPE)
    present = [i for i in ids if i in order]
    assert present == [i for i in order if i in present], "rules.json order differs from the P12 list"
    if "LX-A" in ids:
        for rid in ("KT-02", "KT-08", "KT-09", "KT-10", "KT-11"):
            if rid in ids:
                assert ids.index(rid) < ids.index("LX-A"), rid
    if len(present) < len(order):
        pytest.skip(f"{len(order) - len(present)} ids not added yet")


CAT_RANK = {"A": 3, "B": 2, "C": 1}


def test_categories_follow_catalogue():
    """M1 (Task 13): the corpus runs with Saran lanjutan on and never compares kategori, so this guards
    it: each rule's category equals the catalogue's Kat. column (rows whose cell is not a plain A, B
    or C are skipped), and a pattern-level category may only lower it."""
    kat = {}
    for line in CATALOGUE.read_text(encoding="utf-8").splitlines():
        m = re.match(r"^\|\s*([A-Z]{2,3}-[0-9A-Z]{1,3}[a-z]?)\s*\|", line)
        if m and m.group(1) not in kat:
            kat[m.group(1)] = [c.strip() for c in line.split("|")][3]
    bad = []
    for r in load_rules()["rules"]:
        want = kat.get(r["id"], "")
        if want in CAT_RANK and r["category"] != want:
            bad.append(f"{r['id']}: rules.json {r['category']}, catalogue {want}")
        for p in r.get("patterns", []):
            if "category" in p and CAT_RANK[p["category"]] > CAT_RANK[r["category"]]:
                bad.append(f"{r['id']}: a pattern raises {r['category']} to {p['category']}")
    assert not bad, "\n".join(bad)


def test_licence_key_present():
    assert load_rules()["licence"] == LICENCE
