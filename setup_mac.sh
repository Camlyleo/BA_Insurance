#!/usr/bin/env bash
# One-time setup for macOS (Apple Silicon). Safe to re-run.
set -euo pipefail
cd "$(dirname "$0")"

if ! command -v brew >/dev/null; then
  echo "==> Installing Homebrew"
  /bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"
  eval "$(/opt/homebrew/bin/brew shellenv)"
fi

echo "==> Installing Python 3.11, ffmpeg, espeak-ng, Ollama, font"
brew install python@3.11 ffmpeg espeak-ng
brew list --cask ollama >/dev/null 2>&1 || brew install --cask ollama
brew list --cask font-be-vietnam-pro >/dev/null 2>&1 || brew install --cask font-be-vietnam-pro || true

echo "==> Creating virtual environment (.venv)"
[ -d .venv ] || "$(brew --prefix python@3.11)/bin/python3.11" -m venv .venv
./.venv/bin/pip install --upgrade pip
./.venv/bin/pip install -r requirements.txt

echo "==> Starting Ollama and pulling qwen2.5:7b (~4.7 GB, one time)"
pgrep -x ollama >/dev/null || (open -a Ollama || (ollama serve >/dev/null 2>&1 &)) ; sleep 5
ollama pull qwen2.5:7b

echo "==> Warming up Kokoro (downloads ~330 MB voice model, one time)"
./.venv/bin/python - <<'PY'
from pathlib import Path
from s2p.tts import KokoroTTS
KokoroTTS("bm_george").synth("Setup complete. Your British narrator is ready.", Path("setup_test.mp3"))
print("OK -> setup_test.mp3")
PY
afplay setup_test.mp3 || true
echo
echo "All set. Try:"
echo "  source .venv/bin/activate"
echo "  python main.py samples/insurance_industry_foundation.txt"
