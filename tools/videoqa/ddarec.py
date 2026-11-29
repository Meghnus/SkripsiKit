"""Smoother screen recorder for the affiliate clips. On this laptop gdigrab reaches only about 12 fps at
1920x1128 (Word busy makes it worse); ddagrab gives a fixed frame rate, so under load its timeline drifts
from real time (fewer frames than seconds) and beats no longer match. gdigrab of a narrower strip keeps
wall-clock timestamps and about 25 fps: x 300..1700 of the Word window holds the page, the dialogs and the
SkripsiKit ribbon groups.

Same interface as vq.Recorder; x in the video = screen x - STRIP_X. ffmpeg's errors go to <file>.log.
"""
from __future__ import annotations

import subprocess
import time
from pathlib import Path

FFMPEG = r"C:\ProgramData\chocolatey\bin\ffmpeg.exe"
STRIP_X, STRIP_W = 300, 1400


class DdaRecorder:
    def __init__(self, path: Path, fps: int = 30, region=None):
        self.path, self.fps, self.region = Path(path), fps, region
        self.proc = None
        self.t0 = None
        self.log = None

    def start(self):
        self.path.parent.mkdir(parents=True, exist_ok=True)
        if self.path.exists():
            self.path.unlink()
        x, y, w, h = self.region or (0, 0, 1920, 1128)
        x, w = x + STRIP_X, min(STRIP_W, w - STRIP_X)
        cmd = [FFMPEG, "-y", "-hide_banner", "-loglevel", "error", "-f", "gdigrab", "-framerate", str(self.fps),
               "-draw_mouse", "1", "-offset_x", str(x), "-offset_y", str(y), "-video_size", f"{w - w % 2}x{h - h % 2}",
               "-i", "desktop", "-c:v", "libx264", "-preset", "ultrafast", "-crf", "16", "-pix_fmt", "yuv420p",
               "-f", "matroska", "-flush_packets", "1", str(self.path)]
        self.log = open(self.path.with_suffix(".log"), "wb")
        self.proc = subprocess.Popen(cmd, stdin=subprocess.PIPE, stdout=subprocess.DEVNULL, stderr=self.log)
        for _ in range(200):
            if self.path.exists() and self.path.stat().st_size > 0:
                break
            time.sleep(0.05)
        self.t0 = time.time()
        return self

    def now(self) -> float:
        return time.time() - self.t0 if self.t0 else 0.0

    def stop(self):
        if not self.proc:
            return
        try:
            self.proc.stdin.write(b"q")
            self.proc.stdin.flush()
            self.proc.wait(timeout=60)
        except Exception:  # noqa: BLE001
            self.proc.kill()
        self.proc = None
        self.log.close()
