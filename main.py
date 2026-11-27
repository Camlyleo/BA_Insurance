#!/usr/bin/env python3
"""script2ppt - turn an English teaching script into a narrated PPTX (British voice), offline.

Examples
  python main.py samples/ba_insurance_script.txt
  python main.py my_script.txt --voice bm_george --model qwen2.5:14b
  python main.py my_script.txt --template templates/brand.pptx --mp4
  python main.py --from-json output/my_script/deck.json      # rebuild after editing the JSON
"""
from __future__ import annotations

import argparse
import sys
import time
from pathlib import Path

from s2p.deck import load_deck, save_deck
from s2p.llm import HeuristicBackend, OllamaBackend
from s2p.pptx_builder import DeckBuilder, Theme
from s2p.tts import KOKORO_BRITISH, AudioCache, duration_s, load_pronunciations, make_engine

ROOT = Path(__file__).resolve().parent


def parse_args(argv=None):
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("script", nargs="?", type=Path, help="plain-text (.txt/.md) teaching script")
    p.add_argument("--from-json", type=Path, help="skip the LLM and build from an existing deck.json")
    p.add_argument("-o", "--out", type=Path, help="output folder (default: output/<script name>)")
    g = p.add_argument_group("content (LLM)")
    g.add_argument("--llm", choices=["ollama", "heuristic"], default="ollama",
                   help="'heuristic' = no LLM, for quick pipeline tests")
    g.add_argument("--model", default="qwen2.5:7b", help="Ollama model, e.g. qwen2.5:14b, llama3.1:8b")
    g.add_argument("--ollama-host", default="http://localhost:11434")
    g.add_argument("--num-ctx", type=int, default=6144, help="context window (lower = less RAM; 6144 suits 8 GB)")
    g.add_argument("--chunk-words", type=int, default=1000, help="script words per LLM call")
    g.add_argument("--quiz", type=int, default=5, help="number of quiz questions")
    g.add_argument("--lang", choices=["en", "vi"], default="en",
                   help="language of SLIDE TEXT (narration is always British English)")
    g = p.add_argument_group("voice (TTS)")
    g.add_argument("--tts", choices=["auto", "kokoro", "say", "none"], default="auto")
    g.add_argument("--voice", default="bm_george",
                   help=f"Kokoro: {', '.join(KOKORO_BRITISH)}; say: Daniel, Serena, Kate ...")
    g.add_argument("--speed", type=float, default=1.0, help="speech speed, e.g. 0.9 or 1.1")
    g.add_argument("--pronunciations", type=Path, default=ROOT / "pronunciations.json")
    g = p.add_argument_group("slides")
    g.add_argument("--template", type=Path, help=".pptx/.potx with real layouts (Title Only / Title and Content); otherwise the built-in style is used")
    g.add_argument("--primary", default="14213D", help="primary colour (hex)")
    g.add_argument("--accent", default="1F7A63", help="accent colour (hex)")
    g.add_argument("--font", default="Be Vietnam Pro", help="falls back to the system font if not installed")
    g.add_argument("--no-autoplay", action="store_true", help="audio plays on click instead of automatically")
    g.add_argument("--auto-advance", action="store_true", help="advance slide when its audio ends")
    g.add_argument("--mp4", action="store_true", help="also export an MP4 (needs LibreOffice, ffmpeg, poppler)")
    a = p.parse_args(argv)
    if not a.script and not a.from_json:
        p.error("give a script file or --from-json")
    return a


def main(argv=None) -> int:
    a = parse_args(argv)
    t0 = time.time()
    if a.script:
        stem = a.script.stem
    else:  # output/<name>/deck.json -> <name>; samples/foo.deck.json -> foo
        stem = a.from_json.parent.name if a.from_json.stem == "deck" else a.from_json.name.split(".")[0]
    out = a.out or ROOT / "output" / stem
    out.mkdir(parents=True, exist_ok=True)

    # 1. content
    if a.from_json:
        deck = load_deck(a.from_json)
        print(f"[1/4] Loaded {len(deck['slides'])} slides from {a.from_json}")
    else:
        text = a.script.read_text(encoding="utf-8")
        print(f"[1/4] Structuring {len(text.split())} words with "
              f"{a.model if a.llm == 'ollama' else 'heuristic parser'}")
        backend = (OllamaBackend(a.model, a.ollama_host, a.num_ctx, lang=a.lang) if a.llm == "ollama"
                   else HeuristicBackend())
        deck = backend.build(text, n_quiz=a.quiz, max_words=a.chunk_words)
        save_deck(deck, out / "deck.json")
        print(f"      {len(deck['slides'])} slides -> {out / 'deck.json'} (edit it and rerun with --from-json)")

    # 2. audio
    engine = make_engine(a.tts, a.voice, a.speed)
    audio: dict[int, tuple[Path, float]] = {}
    if engine:
        print(f"[2/4] Narrating with {engine.name} / {engine.voice}")
        cache = AudioCache(out / "audio", engine, load_pronunciations(a.pronunciations))
        for i, s in enumerate(deck["slides"]):
            mp3 = cache.get(s.get("narration", ""), f"slide{i + 1:02d}")
            if mp3:
                audio[i] = (mp3, duration_s(mp3))
                print(f"      slide {i + 1:>2}/{len(deck['slides'])}  {audio[i][1]:5.1f}s", end="\r")
        total = sum(d for _, d in audio.values())
        print(f"      {len(audio)} clips, {total / 60:.1f} min of narration" + " " * 20)
    else:
        print("[2/4] Audio skipped (--tts none)")

    # 3. pptx
    pptx = out / f"{stem}.pptx"
    print(f"[3/4] Building {pptx.name}")
    DeckBuilder(a.template, Theme(primary=a.primary, accent=a.accent, font=a.font),
                autoplay=not a.no_autoplay, auto_advance=a.auto_advance, lang=a.lang).build(deck, audio, pptx)

    # 4. video
    if a.mp4:
        from s2p.video import export_mp4
        mp4 = out / f"{stem}.mp4"
        print(f"[4/4] Exporting {mp4.name}")
        export_mp4(pptx, [audio.get(i, (None, 0.0)) for i in range(len(deck["slides"]))], mp4)
    else:
        print("[4/4] MP4 skipped (add --mp4)")
    print(f"Done in {time.time() - t0:.0f}s -> {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
