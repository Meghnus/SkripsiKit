from conftest import run  # noqa: F401


def test_utf8_roundtrip(word, tmp_path):
    s = "Café – ✓ ẞ"
    p = str(tmp_path / "u.txt")
    word.Run("WriteTextUtf8", p, s)
    raw = (tmp_path / "u.txt").read_bytes()
    assert not raw.startswith(b"\xef\xbb\xbf")
    assert raw.decode("utf-8") == s
    assert word.Run("ReadTextUtf8", p) == s


def test_utf8_empty(word, tmp_path):
    p = str(tmp_path / "e.txt")
    word.Run("WriteTextUtf8", p, "")
    assert (tmp_path / "e.txt").read_bytes() == b""
    assert word.Run("ReadTextUtf8", p) == ""
