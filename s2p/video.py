"""Optional MP4 export: PPTX -> PDF (LibreOffice) -> PNG per slide -> ffmpeg with per-slide audio."""
from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

SOFFICE_MAC = "/Applications/LibreOffice.app/Contents/MacOS/soffice"


def _soffice() -> str:
    for c in (shutil.which("soffice"), shutil.which("libreoffice"), SOFFICE_MAC):
        if c and Path(c).exists():
            return c
    raise SystemExit("LibreOffice not found. Install with: brew install --cask libreoffice")


def export_mp4(pptx: Path, audio: list[tuple[Path | None, float]], out: Path,
               silent_s: float = 4.0, width: int = 1920) -> None:
    ff = shutil.which("ffmpeg")
    pdftoppm = shutil.which("pdftoppm")
    if not ff:
        raise SystemExit("ffmpeg not found: brew install ffmpeg")
    if not pdftoppm:
        raise SystemExit("pdftoppm not found: brew install poppler")
    with tempfile.TemporaryDirectory() as td:
        td = Path(td)
        print("  [video] rendering slides with LibreOffice", file=sys.stderr)
        subprocess.run([_soffice(), "--headless", "--convert-to", "pdf", "--outdir", str(td), str(pptx)],
                       check=True, capture_output=True)
        pdf = td / (pptx.stem + ".pdf")
        subprocess.run([pdftoppm, "-png", "-scale-to-x", str(width), "-scale-to-y", "-1",
                        str(pdf), str(td / "s")], check=True)
        pngs = sorted(td.glob("s-*.png"))
        if len(pngs) != len(audio):
            print(f"  warning: {len(pngs)} rendered slides vs {len(audio)} audio tracks", file=sys.stderr)
        segs = []
        for i, png in enumerate(pngs):
            mp3, dur = audio[i] if i < len(audio) else (None, 0.0)
            seg = td / f"seg{i:03d}.mp4"
            vf = "scale=trunc(iw/2)*2:trunc(ih/2)*2,format=yuv420p"
            if mp3:
                cmd = [ff, "-y", "-loglevel", "error", "-loop", "1", "-i", str(png), "-i", str(mp3),
                       "-af", "apad=pad_dur=0.8", "-c:v", "libx264", "-tune", "stillimage", "-r", "25",
                       "-c:a", "aac", "-b:a", "160k", "-ar", "48000", "-ac", "2", "-vf", vf,
                       "-t", f"{dur + 0.8:.2f}", str(seg)]
            else:
                cmd = [ff, "-y", "-loglevel", "error", "-loop", "1", "-i", str(png),
                       "-f", "lavfi", "-i", "anullsrc=r=48000:cl=stereo", "-c:v", "libx264",
                       "-tune", "stillimage", "-r", "25", "-c:a", "aac", "-vf", vf,
                       "-t", str(silent_s), str(seg)]
            subprocess.run(cmd, check=True)
            segs.append(seg)
        lst = td / "list.txt"
        lst.write_text("".join(f"file '{p}'\n" for p in segs))
        subprocess.run([ff, "-y", "-loglevel", "error", "-f", "concat", "-safe", "0", "-i", str(lst),
                        "-c", "copy", "-movflags", "+faststart", str(out)], check=True)
