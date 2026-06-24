# Presentation Voice Reader

A voice-cloning tool that reads your PowerPoint slide notes aloud in your own voice, routed into Microsoft Teams (or any video call app) so it sounds like your real microphone.

Built on [F5-TTS](https://github.com/SWivid/F5-TTS) for voice cloning and VB-Audio Virtual Cable (Windows) / BlackHole (Mac) for audio routing.

![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue)
![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20macOS-lightgrey)

---

## How it works

```
PowerPoint notes → F5-TTS (your cloned voice) → virtual audio cable → Teams microphone input
```

You record a 6–10 second voice sample once. The app clones your voice and uses it to read your slide notes aloud. During a call, Teams sees the virtual audio cable as your microphone, so your audience hears your cloned voice reading the notes.

---

## Requirements

### GPU (strongly recommended)

F5-TTS generation is very slow on CPU. A dedicated GPU dramatically improves generation time.

- **Windows:** NVIDIA GPU with CUDA support
- **Mac:** Apple Silicon (M1/M2/M3/M4) — uses MPS acceleration. Intel Macs will fall back to CPU (slow but functional).

### Virtual audio cable

This is what routes the TTS audio into Teams as a microphone input.

- **Windows:** [VB-Audio Virtual Cable](https://vb-audio.com/Cable/) (free)
- **Mac:** [BlackHole](https://existinglarry.github.io/BlackHole/) (free, open source) — install the 2-channel version

---

## Installation

### Windows

**1. Install Python 3.10 or later**

Download from [python.org](https://www.python.org/downloads/). During install, check "Add Python to PATH".

**2. Install VB-Audio Virtual Cable**

Download and install from [vb-audio.com/Cable](https://vb-audio.com/Cable/). Restart your computer after installing.

**3. Create a virtual environment and install dependencies**

Open a terminal and run:

```bat
python -m venv venv
venv\Scripts\activate
pip install -r requirements.txt
```

**4. Install PyTorch with CUDA**

Visit [pytorch.org/get-started](https://pytorch.org/get-started/locally/) and select your CUDA version to get the right install command. Example for CUDA 12.1:

```bat
pip install torch torchvision torchaudio --index-url https://download.pytorch.org/whl/cu121
```

**5. Run the app**

```bat
venv\Scripts\activate
python VoiceReader.py
```

---

### macOS

**1. Install Python 3.10 or later**

Using Homebrew (recommended):

```bash
brew install python@3.11
```

Or download from [python.org](https://www.python.org/downloads/).

**2. Install BlackHole**

Download BlackHole 2ch from [existinglarry.github.io/BlackHole](https://existinglarry.github.io/BlackHole/) and run the installer.

After installing, open **Audio MIDI Setup** (search in Spotlight) and verify "BlackHole 2ch" appears in the device list.

**3. Create a multi-output device (so you can hear audio while it plays to Teams)**

In Audio MIDI Setup:
1. Click the **+** button → "Create Multi-Output Device"
2. Check both **BlackHole 2ch** and your speakers/headphones
3. Name it something like "VoiceReader Output"

Use "BlackHole 2ch" as your Teams mic input, and "VoiceReader Output" as the TTS output in the app — this way you'll hear it through your speakers AND Teams will receive it.

**4. Create a virtual environment and install dependencies**

```bash
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

PyTorch with MPS support is included in the standard macOS wheel — no special install needed.

**5. Run the app**

```bash
source venv/bin/activate
python VoiceReader.py
```

> **Tkinter on Mac:** If you get a Tkinter error, install it via Homebrew: `brew install python-tk@3.11`

---

## First-time setup

### 1. Record your voice sample

In the **Voice Setup** tab:

1. Select your microphone from the **Recording mic** dropdown
2. Click **⏺ Record** and speak 6–10 seconds naturally — 1–2 sentences at your normal presentation pace
3. Click **⏹ Stop**
4. In the **Reference text** box, type the **exact words** you just said, word for word

> **Critical:** The reference text must match your recording exactly. Any mismatch reduces voice clone quality.

### 2. Configure audio devices

| Setting | What to set it to |
|---------|------------------|
| **TTS output (Teams mic)** | CABLE Input (Windows) or BlackHole 2ch (Mac) |
| **Your real mic (for questions)** | Your actual microphone |
| **Play to** | Your speakers/headphones for testing; switch to the virtual cable when presenting |

### 3. Configure Teams

In Teams Settings → Devices → Microphone:
- **Windows:** Set to "CABLE Output (VB-Audio Virtual Cable)"
- **Mac:** Set to "BlackHole 2ch"

### 4. Test your voice clone

Click **🧪 Test Voice Clone** to hear a sample phrase in your cloned voice. If it sounds like you, you're ready.

---

## Using the app

1. Click **📂 Load PowerPoint** and open your `.pptx` file
2. Navigate slides with the sidebar or **◀ ▶** buttons (or arrow keys)
3. Click **🎙 Generate Voice** to generate audio for the current slide, or **⚡ Generate All Slides** to batch-generate everything upfront
4. Press **▶ Play** (or Space) to play the current slide's audio — it goes to Teams through the virtual cable
5. During Q&A, click **🎤 Switch to Live Mic** — then switch Teams to your real microphone so you can answer live

### Keyboard shortcuts

| Key | Action |
|-----|--------|
| `←` / `→` | Previous / next slide |
| `Enter` | Generate voice for current slide |
| `Space` | Play current slide |

---

## Tips for best voice quality

- **Record 6–10 seconds** — recordings longer than 12 seconds will cause garbled output (a hard limit in F5-TTS internals)
- **Quiet room** — no AC hum, echo, background music, or noise
- **Reference text must match exactly** — word for word, including punctuation cadence
- **Speak at your normal presentation pace** — don't read slowly or rush
- **No filler words** — "um", "uh", etc. in the reference recording will be reproduced in the clone

---

## Troubleshooting

**Audio plays at 2× speed**

The app generates audio at 48 kHz internally to match WASAPI device requirements. If you have an old generated file from a previous version (generated at 24 kHz), regenerate those slides.

**Garbled audio / sounds like the reference recording**

Your reference recording is too long. Re-record a 6–10 second clip and update the reference text. The app will warn you if the recording exceeds 12 seconds.

**F5-TTS model fails to load**

- Windows: Verify PyTorch is installed with CUDA support — run `python -c "import torch; print(torch.cuda.is_available())"`
- Mac: Run `python -c "import torch; print(torch.backends.mps.is_available())"` — should print `True` on Apple Silicon

**Teams doesn't hear anything**

Verify Teams is set to use the virtual cable as its microphone input (not your real mic). After changing the Teams device setting, mute and unmute yourself to refresh the audio stream.

**No virtual cable device in the dropdown**

- Windows: Reinstall VB-Audio Virtual Cable and restart
- Mac: Reinstall BlackHole and check Audio MIDI Setup

---

## File locations

| Platform | App data location |
|----------|------------------|
| Windows | `%LOCALAPPDATA%\VoiceReader\` |
| macOS | `~/Library/Application Support/VoiceReader/` |

The app saves `config.json`, `reference.wav`, and `output/slide_NNN.wav` files there.

---

## Dependencies

See `requirements.txt`. Key packages:

| Package | Purpose |
|---------|---------|
| `f5-tts` | Voice cloning model |
| `customtkinter` | Dark-theme GUI |
| `sounddevice` | Audio I/O |
| `soundfile` | WAV read/write |
| `python-pptx` | PowerPoint notes extraction |
| `numpy` | Audio processing / resampling |
