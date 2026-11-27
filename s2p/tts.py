"""Offline text-to-speech with British voices.

Engines:
  kokoro  Kokoro-82M (Apache-2.0), lang_code 'b' = British English.
          Voices: bf_emma, bf_isabella, bf_alice, bf_lily, bm_george, bm_lewis, bm_daniel, bm_fable
  say     macOS built-in `say` (Daniel = en_GB male, Serena/Kate/Stephanie = en_GB female
          if installed in System Settings > Accessibility > Spoken Content).
  none    no audio.

All engines write MP3 via ffmpeg. Audio is cached by (engine, voice, speed, text) hash, so
re-running after editing one slide only re-synthesises that slide.
"""
from __future__ import annotations

import hashlib
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

KOKORO_BRITISH = ["bf_emma", "bf_isabella", "bf_alice", "bf_lily",
                  "bm_george", "bm_lewis", "bm_daniel", "bm_fable"]


def load_pronunciations(path: Path | None) -> dict[str, str]:
    if not path or not path.exists():
        return {}
    d = json.loads(path.read_text(encoding="utf-8"))
    return {k: v for k, v in d.items() if not k.startswith("_")}


def prepare_text(text: str, pron: dict[str, str]) -> str:
    text = re.sub(r"[*_#`>•]+", " ", text)          # stray markdown
    for k in sorted(pron, key=len, reverse=True):   # longest first
        text = re.sub(rf"(?<![\w.]){re.escape(k)}(?![\w])", pron[k], text)
    text = re.sub(r"₹\s?([\d,.]+)\s*(lakh|crore)?", lambda m: f"{m[1]} {m[2] + ' ' if m[2] else ''}rupees", text)
    text = re.sub(r"\$([\d,.]+)\s?([KkMm])\b", lambda m: f"{m[1]} {'thousand' if m[2] in 'Kk' else 'million'} dollars", text)
    text = re.sub(r"\$([\d,.]+)", r"\1 dollars", text)
    text = text.replace("&", " and ").replace("%", " per cent")
    return re.sub(r"\s+", " ", text).strip()


def _ffmpeg() -> str:
    exe = shutil.which("ffmpeg")
    if not exe:
        raise SystemExit("ffmpeg not found. Install it with: brew install ffmpeg")
    return exe


def to_mp3(src: Path, dst: Path, bitrate: str = "128k") -> None:
    subprocess.run([_ffmpeg(), "-y", "-loglevel", "error", "-i", str(src),
                    "-ac", "1", "-codec:a", "libmp3lame", "-b:a", bitrate, str(dst)], check=True)


def duration_s(path: Path) -> float:
    exe = shutil.which("ffprobe")
    if not exe:
        return 0.0
    out = subprocess.run([exe, "-v", "error", "-show_entries", "format=duration",
                          "-of", "default=nw=1:nk=1", str(path)], capture_output=True, text=True)
    try:
        return float(out.stdout.strip())
    except ValueError:
        return 0.0


class KokoroTTS:
    name = "kokoro"

    def __init__(self, voice: str = "bf_emma", speed: float = 1.0):
        if voice not in KOKORO_BRITISH:
            print(f"  warning: '{voice}' is not a British Kokoro voice; options: {KOKORO_BRITISH}",
                  file=sys.stderr)
        os.environ.setdefault("PYTORCH_ENABLE_MPS_FALLBACK", "1")
        import numpy as np  # noqa: F401
        import soundfile  # noqa: F401
        from kokoro import KPipeline  # first run downloads ~330 MB from Hugging Face, then offline
        self.pipe = KPipeline(lang_code="b", repo_id="hexgrad/Kokoro-82M")
        self.voice, self.speed = voice, speed

    def synth(self, text: str, out_mp3: Path) -> None:
        import numpy as np
        import soundfile as sf
        parts = [a for _, _, a in self.pipe(text, voice=self.voice, speed=self.speed,
                                             split_pattern=r"(?<=[.!?])\s+")]
        if not parts:
            raise RuntimeError("Kokoro returned no audio")
        gap = np.zeros(int(24000 * 0.25), dtype=np.float32)  # short pause between sentences
        audio = np.concatenate([x for p in parts for x in (np.asarray(p, dtype=np.float32), gap)])
        with tempfile.TemporaryDirectory() as td:
            wav = Path(td) / "a.wav"
            sf.write(wav, audio, 24000)
            to_mp3(wav, out_mp3)


class SayTTS:
    name = "say"

    def __init__(self, voice: str = "Daniel", rate: int = 175):
        if platform.system() != "Darwin" or not shutil.which("say"):
            raise RuntimeError("macOS `say` is only available on a Mac")
        self.voice, self.rate = voice, rate

    def synth(self, text: str, out_mp3: Path) -> None:
        with tempfile.TemporaryDirectory() as td:
            aiff = Path(td) / "a.aiff"
            subprocess.run(["say", "-v", self.voice, "-r", str(self.rate), "-o", str(aiff), text],
                           check=True)
            to_mp3(aiff, out_mp3)


def make_engine(engine: str, voice: str, speed: float):
    """Return a TTS engine; 'auto' tries Kokoro then macOS say."""
    if engine == "none":
        return None
    if engine in ("kokoro", "auto"):
        try:
            return KokoroTTS(voice if voice in KOKORO_BRITISH else "bf_emma", speed)
        except Exception as e:  # missing package / espeak / download failure
            if engine == "kokoro":
                raise
            print(f"  Kokoro unavailable ({e}); falling back to macOS say", file=sys.stderr)
    if voice in KOKORO_BRITISH:  # map Kokoro gender to an installed British `say` voice
        voice = pick_say_voice(female=voice.startswith("bf_"))
    return SayTTS(voice, int(175 * speed))


def pick_say_voice(female: bool) -> str:
    try:
        listing = subprocess.run(["say", "-v", "?"], capture_output=True, text=True).stdout
    except OSError:
        return "Daniel"
    gb = [l.split("  ")[0].strip() for l in listing.splitlines() if "en_GB" in l]
    prefs = ["Serena", "Kate", "Stephanie", "Martha"] if female else ["Daniel", "Oliver", "Arthur"]
    for p in prefs:
        if any(v.startswith(p) for v in gb):
            return next(v for v in gb if v.startswith(p))
    return "Daniel"


class AudioCache:
    def __init__(self, folder: Path, engine, pron: dict[str, str]):
        self.folder, self.engine, self.pron = folder, engine, pron
        folder.mkdir(parents=True, exist_ok=True)

    def get(self, text: str, label: str) -> Path | None:
        if not self.engine or not text.strip():
            return None
        spoken = prepare_text(text, self.pron)
        key = hashlib.sha1(json.dumps([self.engine.name, self.engine.voice,
                                       getattr(self.engine, "speed", getattr(self.engine, "rate", 1)),
                                       spoken]).encode()).hexdigest()[:12]
        out = self.folder / f"{label}_{key}.mp3"
        if not out.exists():
            self.engine.synth(spoken, out)
        return out
