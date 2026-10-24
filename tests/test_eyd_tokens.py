"""Task 8: EYD normaliser and tokenizer (modEydScan), driven through SK_EYD_Tokens.

JSON per token: k (w n p s x u a), t, s (raw start), n (raw length; the count for space tokens),
f (flags), b (1 = sentence start).
"""
import json

import pytest

UPPER1, ALLCAPS, ABBR, DIGIT, TAB, NBSP = 1, 2, 4, 8, 16, 32


def toks(word, text):
    return json.loads(word.Run("SK_EYD_Tokens", text) or "[]")


def texts(word, text):
    return [t["t"] for t in toks(word, text)]


@pytest.mark.parametrize("text, want", [
    ("Rina, S.Pd. menulis", ["Rina", ",", " ", "S.Pd.", " ", "menulis"]),
    ("anak2 1990an", ["anak2", " ", "1990", "an"]),
    ("Qur'an non-formal", ["Qur'an", " ", "non-formal"]),
    ("Ph.D. dan A.H. di sini", ["Ph.D.", " ", "dan", " ", "A.H.", " ", "di", " ", "sini"]),
    ("", []),
])
def test_token_texts(word, text, want):
    assert texts(word, text) == want


def test_url_keeps_trailing_dot(word):
    t = toks(word, "lihat https://doi.org/10.1/x.")
    assert [(x["k"], x["t"]) for x in t] == [("w", "lihat"), ("s", " "), ("u", "https://doi.org/10.1/x.")]


@pytest.mark.parametrize("run", ["www.contoh.ac.id", "doi:10.1234/abc", "10.1234/abc.def", "rina@mail.com"])
def test_url_kinds(word, run):
    t = toks(word, "lihat " + run)
    assert [(x["k"], x["t"]) for x in t][-1] == ("u", run)


def test_numbers(word):
    t = toks(word, "13.000 dan 3,45 pada 10:30 bab 4.1")
    assert [x["t"] for x in t if x["k"] == "n"] == ["13.000", "3,45", "10:30", "4.1"]
    t = toks(word, "ada 5, 6.")
    assert [x["t"] for x in t if x["k"] == "n"] == ["5", "6"]


def test_flags_digit_and_case(word):
    t = toks(word, "anak2 S1 Rina NASA")
    w = [x for x in t if x["k"] == "w"]
    assert w[0]["f"] & DIGIT and w[1]["f"] & DIGIT and not w[2]["f"] & DIGIT
    assert w[2]["f"] & UPPER1 and not w[2]["f"] & ALLCAPS
    assert w[3]["f"] & ALLCAPS and not w[3]["f"] & UPPER1


def test_arabic_and_object_char(word):
    t = toks(word, "a القرآن ￼ b")
    assert [x["k"] for x in t] == ["w", "s", "a", "s", "x", "s", "w"]


def test_curly_quotes_and_nbsp_map_back(word):
    raw = "“data” tinggi ‘x’"
    t = toks(word, raw)
    assert [x["t"] for x in t] == ['"', "data", '"', " ", "tinggi", " ", "'", "x", "'"]
    assert raw[t[1]["s"]:t[1]["s"] + t[1]["n"]] == "data"
    assert (t[0]["s"], t[0]["n"]) == (0, 1) and (t[2]["s"], t[2]["n"]) == (5, 1)


def test_removed_chars_leave_a_gap(word):
    raw = "ke­las\x1f baru"
    t = toks(word, raw)
    assert [x["t"] for x in t] == ["kelas", " ", "baru"]
    assert (t[0]["s"], t[0]["n"]) == (0, 6)
    assert t[2]["s"] == 8
    t = toks(word, "a\x1eb")
    assert [x["t"] for x in t] == ["a-b"]


def test_ellipsis_char_maps(word):
    raw = "ada… lalu"
    t = toks(word, raw)
    assert [x["t"] for x in t] == ["ada", ".", ".", ".", " ", "lalu"]
    for x in t[1:4]:
        assert (x["s"], x["n"]) == (3, 1)
    assert t[5]["s"] == 5


def test_sentence_start_after_abbreviation(word):
    def starts(text):
        return {x["t"]: x["b"] for x in toks(word, text) if x["k"] == "w"}
    assert starts("dkk. kemudian")["kemudian"] == 0          # singkatan-titik
    assert starts("S.Pd. kemudian")["kemudian"] == 0         # EF_ABBR
    assert starts("A. Rahman")["Rahman"] == 0                # single capital
    assert starts("data. Kemudian")["Kemudian"] == 1
    assert starts("Apa? Kemudian ini! Lalu")["Kemudian"] == 1
    assert starts("Apa? Kemudian ini! Lalu")["Lalu"] == 1
    assert starts("  Awal kalimat")["Awal"] == 1             # paragraph start after spaces
    assert starts("kata kedua")["kedua"] == 0


@pytest.mark.parametrize("text, want", [("s.d tahun 2020", "s.d"), ("a.n Rina", "a.n")])
def test_dotted_abbreviation_without_final_dot(word, text, want):
    first = toks(word, text)[0]
    assert (first["k"], first["t"]) == ("w", want)
    assert first["f"] & ABBR


def test_abbr_flag_on_full_form(word):
    first = toks(word, "S.Pd. x")[0]
    assert first["t"] == "S.Pd." and first["f"] & ABBR
    assert not toks(word, "data. x")[0]["f"] & ABBR


def test_tab_is_own_space_token(word):
    t = toks(word, "Nama\t\t: Rina")
    assert [x["t"] for x in t] == ["Nama", "\t\t", ":", " ", "Rina"]
    assert t[1]["k"] == "s" and t[1]["f"] & TAB and t[1]["n"] == 2
    t = toks(word, "a \tb")
    assert [x["t"] for x in t] == ["a", " ", "\t", "b"]
    assert not t[1]["f"] & TAB and t[2]["f"] & TAB


def test_nbsp_flagged(word):
    t = toks(word, "5 kg")
    assert t[1]["k"] == "s" and t[1]["t"] == " " and t[1]["f"] & NBSP
    t = toks(word, "5 kg")
    assert not t[1]["f"] & NBSP
    t = toks(word, "5 kg")
    assert t[1]["f"] & NBSP
    t = toks(word, "a   b")                              # one run, flagged, n = count
    assert t[1]["n"] == 3 and t[1]["f"] & NBSP


def test_accented_capital_is_a_letter(word):
    t = toks(word, "Éric menulis Über")
    assert [x["t"] for x in t] == ["Éric", " ", "menulis", " ", "Über"]
    assert t[0]["k"] == "w" and t[0]["f"] & UPPER1
    t = toks(word, "3×4 6÷2")
    assert [x["t"] for x in t if x["k"] == "p"] == ["×", "÷"]


@pytest.mark.parametrize("text, want", [
    ("ini.Itu", ["ini", ".", "Itu"]),
    ("di.Itu", ["di", ".", "Itu"]),
    ("data.Kemudian", ["data", ".", "Kemudian"]),
    ("Kata.Berikut", ["Kata", ".", "Berikut"]),
])
def test_missing_space_after_period_is_not_abbreviation(word, text, want):
    t = toks(word, text)
    assert [x["t"] for x in t] == want
    assert not any(x["f"] & ABBR for x in t)


def test_nbsp_flag_does_not_leak_between_calls(word):
    run = lambda p, q: json.loads(word.Run("SK_EYD_TokensAfter", p, q) or "[]")
    t = run("5 kg", "5 kg")                    # earlier nbsp must not flag a plain space
    assert not t[1]["f"] & NBSP
    t = run("5 kg", "7 kg")                    # earlier plain text must not hide the flag
    assert t[1]["f"] & NBSP
    t = run("x y", "5 kg  ")
    assert not t[1]["f"] & NBSP and t[3]["f"] & NBSP
