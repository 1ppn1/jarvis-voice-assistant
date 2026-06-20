# Jarvis Voice Assistant

A voice-activated AI assistant that listens for **"Hey Jarvis"** or **"Oi Jarvis"**, transcribes your speech in real-time, and sends queries to either **[opencode](https://opencode.ai)** (online) or **[Ollama](https://ollama.com)** (offline/local).

## Features

- **Wake word activation** — Say "Hey Jarvis" or "Oi Jarvis" to start
- **Live transcription** — Words appear as you speak (typing effect)
- **Two AI backends:**
  - **Online mode** (default) — Uses [opencode](https://opencode.ai) CLI
  - **Local mode** — Press `L` to switch, uses Ollama with your local models (fully offline)
- **Text-to-speech** — Reads responses aloud using Windows SAPI (Portuguese voice)
- **Wake word / deactivation** — Say "Goodbye Jarvis" to stop, wake word to resume
- **Microphone pause** — Press `SPACE` while speaking to mute

## Requirements

- **Python 3.10+**
- **Windows** (uses `msvcrt` and `win32com` SAPI — no Linux/macOS support yet)
- **Optional:** [Ollama](https://ollama.com) for local mode
- **Optional:** [opencode](https://opencode.ai) for online mode (`npm install -g opencode-ai`)

## Installation

```bash
pip install -r requirements.txt
```

If `pyaudio` fails on Windows:

```bash
pip install pipwin
pipwin install pyaudio
```

### Vosk (for offline speech recognition — recommended)

1. `pip install vosk`
2. Download the Portuguese small model: [vosk-model-small-pt-0.3.zip](https://alphacephei.com/vosk/models/vosk-model-small-pt-0.3.zip)
3. Extract it as `vosk-model/` in the same folder as `jarvis.py`

### Ollama (for local AI)

1. Install from [ollama.com](https://ollama.com)
2. Pull a model: `ollama pull gemma2:2b`

### opencode (for online AI)

```bash
npm install -g opencode-ai
```

## Usage

```bash
python jarvis.py
```

### Controls

| Action | How |
|--------|-----|
| Activate | Say **"Hey Jarvis"** or **"Oi Jarvis"** |
| Speak a query | Just talk — words appear live, auto-sends on silence |
| Pause mic | Press **SPACE** |
| Local mode | Press **L** during conversation |
| Online mode | Press **O** during conversation |
| Deactivate | Say **"Goodbye Jarvis"** |
| Quit | `Ctrl+C` |

## How it works

1. Jarvis sleeps until it hears the wake word
2. On activation, it greets you and opens a listening session
3. Speech is transcribed live using **Google Speech Recognition** (online) or **Vosk** (local mode)
4. After 2 seconds of silence, the full text is sent to opencode or Ollama
5. The response is read aloud via Windows TTS
6. Say "Goodbye Jarvis" to return to wake word listening

## License

MIT
