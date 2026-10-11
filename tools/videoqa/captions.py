"""Burn the chapter captions (work/captions.json: [start, end, text] in seconds of the raw video) into
the recording with an ASS subtitle file.   python captions.py work/video/pass1-raw.mp4 work/captions.json out.mp4
"""
from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

FFMPEG = r"C:\ProgramData\chocolatey\bin\ffmpeg.exe"


def ts(t: float) -> str:
    t = max(t, 0)
    h, r = divmod(t, 3600)
    m, s = divmod(r, 60)
    return f"{int(h)}:{int(m):02d}:{s:05.2f}"


def make_ass(caps, path: Path, offset=0.0, w=1920, h=1130):
    head = f"""[Script Info]
ScriptType: v4.00+
PlayResX: {w}
PlayResY: {h}
WrapStyle: 0

[V4+ Styles]
Format: Name, Fontname, Fontsize, PrimaryColour, SecondaryColour, OutlineColour, BackColour, Bold, Italic, Underline, StrikeOut, ScaleX, ScaleY, Spacing, Angle, BorderStyle, Outline, Shadow, Alignment, MarginL, MarginR, MarginV, Encoding
Style: Cap,Segoe UI,40,&H00FFFFFF,&H00FFFFFF,&H00402010,&HB0000000,1,0,0,0,100,100,0,0,3,10,0,2,60,60,30,1

[Events]
Format: Layer, Start, End, Style, Name, MarginL, MarginR, MarginV, Effect, Text
"""
    lines = []
    for start, end, text in caps:
        if end - start < 0.8:
            end = start + 0.8
        safe = text.replace("{", "(").replace("}", ")").replace(chr(10), "\\N")
        lines.append(f"Dialogue: 0,{ts(start + offset)},{ts(end + offset)},Cap,,0,0,0,,{safe}")
    path.write_text(head + "\n".join(lines) + "\n", encoding="utf-8")


def burn(raw: Path, caps_json: Path, out: Path, offset=0.0):
    caps = json.loads(caps_json.read_text(encoding="utf-8"))
    ass = raw.parent / "captions.ass"
    make_ass(caps, ass, offset)
    cmd = [FFMPEG, "-y", "-hide_banner", "-loglevel", "error", "-i", raw.name, "-vf", "crop=1920:1130:0:0,subtitles=captions.ass",
           "-c:v", "libx264", "-preset", "medium", "-crf", "23", "-pix_fmt", "yuv420p", "-movflags", "+faststart",
           out.name]
    r = subprocess.run(cmd, cwd=raw.parent, capture_output=True, text=True)
    if r.returncode:
        raise SystemExit(r.stderr)
    return out


if __name__ == "__main__":
    raw, caps, out = (Path(a) for a in sys.argv[1:4])
    burn(raw.resolve(), caps.resolve(), out.resolve(), float(sys.argv[4]) if len(sys.argv) > 4 else 0.0)
