"""
Presentation Voice Reader
F5-TTS powered PowerPoint notes reader for Microsoft Teams.
"""

import os
import re
import json
import platform
import threading
import tkinter as tk
from pathlib import Path
import numpy as np

import customtkinter as ctk
from tkinter import filedialog, messagebox
import sounddevice as sd
import soundfile as sf
from pptx import Presentation as PPTXPresentation

# ── Paths ──────────────────────────────────────────────────────────────────────
if platform.system() == "Darwin":
    APP_DIR = Path.home() / "Library" / "Application Support" / "VoiceReader"
elif platform.system() == "Windows":
    APP_DIR = Path.home() / "AppData" / "Local" / "VoiceReader"
else:
    APP_DIR = Path.home() / ".voicereader"

OUTPUT_DIR = APP_DIR / "output"
CONFIG_FILE = APP_DIR / "config.json"
REF_AUDIO_DEFAULT = APP_DIR / "reference.wav"
APP_DIR.mkdir(parents=True, exist_ok=True)
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")


# ── Helpers ────────────────────────────────────────────────────────────────────
def clean_notes(text: str) -> str:
    """Prepare PowerPoint notes text for natural TTS speech."""
    skip = {"click to edit", "click to add notes", "type the notes here"}
    # Strip content inside brackets before line processing
    text = re.sub(r"\[.*?\]", "", text)   # [annotations], [source: x], [IMAGE]
    text = re.sub(r"\{.*?\}", "", text)   # {internal notes}
    lines = []
    for line in text.splitlines():
        line = line.strip()
        if not line or any(s in line.lower() for s in skip):
            continue
        line = re.sub(r"^[•\-\*\·]\s*", "", line)
        lines.append(line)
    result = ". ".join(lines)
    result = re.sub(r"\s+", " ", result)
    result = re.sub(r"\.\s*\.", ".", result)
    return result.strip()


def load_config():
    if CONFIG_FILE.exists():
        try:
            return json.loads(CONFIG_FILE.read_text())
        except Exception:
            pass
    return {}


def save_config(data: dict):
    CONFIG_FILE.write_text(json.dumps(data, indent=2))


def _dedup_devices(devices: list) -> list:
    """Return deduplicated device list, preferring WASAPI (full names, best quality)."""
    wasapi_devs = []
    fallback_devs = []
    for idx, d in devices:
        hostapi = sd.query_hostapis(d["hostapi"])["name"]
        if "WASAPI" in hostapi:
            wasapi_devs.append((idx, d["name"]))
        else:
            fallback_devs.append((idx, d["name"]))

    if wasapi_devs:
        seen: set[str] = set()
        result = []
        for idx, name in wasapi_devs:
            if name not in seen:
                seen.add(name)
                result.append((idx, name))
        return result

    seen = set()
    result = []
    for idx, name in fallback_devs:
        if name not in seen:
            seen.add(name)
            result.append((idx, name))
    return result


def get_output_devices():
    try:
        raw = [(i, d) for i, d in enumerate(sd.query_devices())
               if d["max_output_channels"] > 0]
        return _dedup_devices(raw)
    except Exception:
        return [(0, "Default")]


def get_input_devices():
    try:
        raw = [(i, d) for i, d in enumerate(sd.query_devices())
               if d["max_input_channels"] > 0]
        return _dedup_devices(raw)
    except Exception:
        return [(0, "Default")]


def device_index_for_name(name: str):
    try:
        for i, d in enumerate(sd.query_devices()):
            if d["name"] == name and d["max_output_channels"] > 0:
                return i
    except Exception:
        pass
    return None


def play_audio(audio: np.ndarray, sr: int, device=None):
    """Play audio. TTS audio is pre-normalised to 48 kHz at generation time."""
    audio = np.asarray(audio, dtype=np.float32).squeeze()
    sd.play(audio, sr, device=device)


# ── Main App ───────────────────────────────────────────────────────────────────
class VoiceReaderApp(ctk.CTk):

    def __init__(self):
        super().__init__()
        self.title("Presentation Voice Reader")
        self.geometry("1300x860")
        self.minsize(1050, 720)

        # ── State ──
        self.slides: list[dict] = []
        self.current_idx: int = 0
        self.tts_model = None
        self.tts_ready = False
        self.is_generating = False
        self.is_recording = False
        self.is_playing = False
        self.record_buffer: list = []
        self.record_stream = None
        self.generated: dict[int, tuple] = {}   # idx → (audio_np, sr)
        self.mic_is_real = False                 # True = real mic active in Teams
        cfg = load_config()

        # ── StringVars ──
        self.ref_audio_var   = tk.StringVar(value=cfg.get("ref_audio", ""))
        self.real_mic_var    = tk.StringVar(value=cfg.get("real_mic", ""))
        self.record_mic_var  = tk.StringVar(value=cfg.get("record_mic", ""))
        self.output_dev_var  = tk.StringVar(value=cfg.get("output_device", ""))
        self.monitor_dev_var = tk.StringVar(value=cfg.get("monitor_device", ""))

        self._build_ui(cfg)
        self._load_tts_async()

        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.bind("<Left>",  lambda _: self.prev_slide())
        self.bind("<Right>", lambda _: self.next_slide())
        self.bind("<Return>", lambda _: self.generate_current())
        self.bind("<space>",  lambda _: self.play_current())

    # ── UI Construction ────────────────────────────────────────────────────────
    def _build_ui(self, cfg):
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self._build_sidebar()
        self._build_main(cfg)
        self._build_statusbar()

    def _build_sidebar(self):
        sb = ctk.CTkFrame(self, width=270, corner_radius=0)
        sb.grid(row=0, column=0, rowspan=2, sticky="nsew")
        sb.grid_rowconfigure(3, weight=1)
        sb.grid_propagate(False)
        sb.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(sb, text="🎙 Voice Reader",
                     font=ctk.CTkFont(size=18, weight="bold")).grid(
            row=0, column=0, padx=20, pady=(20, 10))

        ctk.CTkButton(sb, text="📂  Load PowerPoint", height=38,
                      command=self.load_pptx).grid(
            row=1, column=0, padx=14, pady=(0, 6), sticky="ew")

        ctk.CTkButton(sb, text="⚡  Generate All Slides", height=38,
                      fg_color="#1a5c38", hover_color="#217048",
                      command=self.generate_all).grid(
            row=2, column=0, padx=14, pady=(0, 10), sticky="ew")

        scroll = ctk.CTkScrollableFrame(sb, label_text="Slides")
        scroll.grid(row=3, column=0, padx=8, pady=4, sticky="nsew")
        scroll.grid_columnconfigure(0, weight=1)
        self.slide_list_frame = scroll
        self.slide_buttons: list[ctk.CTkButton] = []

    def _build_main(self, cfg):
        main = ctk.CTkFrame(self, corner_radius=0)
        main.grid(row=0, column=1, sticky="nsew")
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(1, weight=1)

        # ── Top nav bar ──
        nav = ctk.CTkFrame(main, fg_color="transparent")
        nav.grid(row=0, column=0, sticky="ew", padx=20, pady=(14, 0))
        nav.grid_columnconfigure(1, weight=1)

        self.slide_label = ctk.CTkLabel(nav, text="No presentation loaded",
                                        font=ctk.CTkFont(size=14, weight="bold"))
        self.slide_label.grid(row=0, column=0, sticky="w")

        nav_btns = ctk.CTkFrame(nav, fg_color="transparent")
        nav_btns.grid(row=0, column=2, sticky="e")
        ctk.CTkButton(nav_btns, text="◀  Prev", width=85,
                      command=self.prev_slide).grid(row=0, column=0, padx=3)
        ctk.CTkButton(nav_btns, text="Next  ▶", width=85,
                      command=self.next_slide).grid(row=0, column=1, padx=3)

        # ── Tabs ──
        tabs = ctk.CTkTabview(main)
        tabs.grid(row=1, column=0, sticky="nsew", padx=14, pady=8)
        self._build_notes_tab(tabs.add("📄  Slide Notes"))
        self._build_voice_tab(tabs.add("🎤  Voice Setup"), cfg)

        # ── Playback bar ──
        self._build_playback_bar(main)

    def _build_notes_tab(self, parent):
        parent.grid_columnconfigure(0, weight=1)
        parent.grid_rowconfigure(0, weight=1)

        self.notes_text = ctk.CTkTextbox(parent, font=ctk.CTkFont(size=14), wrap="word")
        self.notes_text.grid(row=0, column=0, sticky="nsew")

        ctk.CTkLabel(parent,
                     text="💡  Notes are editable — your edits are used for generation",
                     text_color="gray", font=ctk.CTkFont(size=11)).grid(
            row=1, column=0, sticky="w", pady=(4, 0))

    def _build_voice_tab(self, parent, cfg):
        parent.grid_columnconfigure(1, weight=1)

        row = 0

        # ── Reference audio ──
        ctk.CTkLabel(parent, text="Reference Voice Sample",
                     font=ctk.CTkFont(size=13, weight="bold")).grid(
            row=row, column=0, columnspan=3, sticky="w", pady=(10, 6))
        row += 1

        ctk.CTkLabel(parent, text="Audio file:").grid(
            row=row, column=0, sticky="w", padx=(0, 10))
        ctk.CTkEntry(parent, textvariable=self.ref_audio_var, width=340).grid(
            row=row, column=1, sticky="ew", padx=(0, 8))
        bf = ctk.CTkFrame(parent, fg_color="transparent")
        bf.grid(row=row, column=2, sticky="w")
        ctk.CTkButton(bf, text="Browse", width=80,
                      command=self.browse_ref_audio).grid(row=0, column=0, padx=2)
        self.record_btn = ctk.CTkButton(
            bf, text="⏺  Record", width=100,
            fg_color="#8b1a1a", hover_color="#a52020",
            command=self.toggle_recording)
        self.record_btn.grid(row=0, column=1, padx=2)
        self.play_ref_btn = ctk.CTkButton(
            bf, text="▶  Play Sample", width=120,
            fg_color="#1a3a1a", hover_color="#205020",
            command=self.play_ref_audio)
        self.play_ref_btn.grid(row=0, column=2, padx=2)
        row += 1

        # ── Recording mic dropdown ──
        ctk.CTkLabel(parent, text="Recording mic:").grid(
            row=row, column=0, sticky="w", padx=(0, 10), pady=(8, 0))
        rec_input_devs = get_input_devices()
        rec_input_names = [d[1] for d in rec_input_devs]
        if not self.record_mic_var.get() and rec_input_names:
            default_rec = next(
                (n for n in rec_input_names if "CABLE" not in n.upper() and "VIRTUAL" not in n.upper()),
                rec_input_names[0])
            self.record_mic_var.set(default_rec)
        self.record_mic_combo = ctk.CTkComboBox(
            parent, values=rec_input_names, variable=self.record_mic_var, width=380)
        self.record_mic_combo.grid(row=row, column=1, columnspan=2, sticky="w", pady=(8, 0))
        row += 1

        # Level meter row
        ctk.CTkLabel(parent, text="Mic level:").grid(
            row=row, column=0, sticky="w", padx=(0, 10), pady=(6, 0))
        meter_frame = ctk.CTkFrame(parent, fg_color="transparent")
        meter_frame.grid(row=row, column=1, columnspan=2, sticky="w", pady=(6, 0))
        self.level_meter = ctk.CTkProgressBar(meter_frame, width=280, height=18,
                                               progress_color="#555555")
        self.level_meter.set(0)
        self.level_meter.grid(row=0, column=0, padx=(0, 8))
        self.level_label = ctk.CTkLabel(meter_frame, text="",
                                         font=ctk.CTkFont(size=11), width=80)
        self.level_label.grid(row=0, column=1, sticky="w")
        row += 1

        ctk.CTkLabel(parent, text="Reference text:").grid(
            row=row, column=0, sticky="nw", padx=(0, 10), pady=(10, 0))
        self.ref_text_box = ctk.CTkTextbox(parent, height=90, wrap="word")
        self.ref_text_box.grid(row=row, column=1, columnspan=2, sticky="ew", pady=(10, 0))
        if cfg.get("ref_text"):
            self.ref_text_box.insert("1.0", cfg["ref_text"])
        row += 1

        test_row = ctk.CTkFrame(parent, fg_color="transparent")
        test_row.grid(row=row, column=0, columnspan=3, sticky="w", pady=(8, 0))
        self.test_clone_btn = ctk.CTkButton(
            test_row, text="🧪  Test Voice Clone", width=190, height=34,
            fg_color="#1a2a4a", hover_color="#1e3a62",
            command=self.test_voice_clone)
        self.test_clone_btn.grid(row=0, column=0, padx=(0, 10))
        ctk.CTkLabel(test_row,
                     text="Generates a short test phrase so you can hear if your voice clone sounds right",
                     text_color="gray", font=ctk.CTkFont(size=11)).grid(
            row=0, column=1, sticky="w")
        row += 1

        # ── Tips ──
        tips = (
            "💡  Best voice match tips:\n"
            "  • Record 6–10 seconds of yourself speaking — longer than 12s breaks the model\n"
            "  • Record in a quiet room — no AC, echo, background noise, or music\n"
            "  • The reference text must match your recording EXACTLY, word for word\n"
            "  • Speak clearly at your normal presentation pace, no filler words ('um', 'uh')\n"
            "  • After recording, click 'Test Voice Clone' to verify before presenting"
        )
        tip_frame = ctk.CTkFrame(parent, fg_color="#161f16")
        tip_frame.grid(row=row, column=0, columnspan=3, sticky="ew", pady=(14, 0))
        ctk.CTkLabel(tip_frame, text=tips, justify="left",
                     font=ctk.CTkFont(size=11), text_color="#80c080",
                     wraplength=680).grid(row=0, column=0, padx=14, pady=10, sticky="w")
        row += 1

        # ── Audio devices ──
        ctk.CTkLabel(parent, text="Audio Devices",
                     font=ctk.CTkFont(size=13, weight="bold")).grid(
            row=row, column=0, columnspan=3, sticky="w", pady=(20, 6))
        row += 1

        devices = get_output_devices()
        device_names = [d[1] for d in devices]
        if not self.output_dev_var.get() and device_names:
            default_out = next(
                (n for n in device_names if "CABLE INPUT" in n.upper() or "BLACKHOLE" in n.upper()),
                device_names[0])
            self.output_dev_var.set(default_out)

        ctk.CTkLabel(parent, text="TTS output\n(Teams mic):").grid(
            row=row, column=0, sticky="w", padx=(0, 10))
        ctk.CTkComboBox(parent, values=device_names,
                        variable=self.output_dev_var, width=380).grid(
            row=row, column=1, columnspan=2, sticky="w")
        row += 1

        ctk.CTkLabel(parent,
                     text="⚠  Windows: set 'CABLE Input (VB-Audio)'  |  Mac: set 'BlackHole 2ch'\n"
                          "    Then set that device as your mic input in Teams",
                     text_color="#ffaa44", font=ctk.CTkFont(size=11)).grid(
            row=row, column=1, columnspan=2, sticky="w", pady=(3, 0))
        row += 1

        ctk.CTkLabel(parent, text="Your real mic\n(for questions):").grid(
            row=row, column=0, sticky="w", padx=(0, 10), pady=(10, 0))
        input_devices = get_input_devices()
        input_names = [d[1] for d in input_devices]
        if not self.real_mic_var.get() and input_names:
            default_mic = next(
                (n for n in input_names if "CABLE" not in n.upper()
                 and "VIRTUAL" not in n.upper() and "BLACKHOLE" not in n.upper()),
                input_names[0])
            self.real_mic_var.set(default_mic)
        ctk.CTkComboBox(parent, values=input_names,
                        variable=self.real_mic_var, width=380).grid(
            row=row, column=1, columnspan=2, sticky="w", pady=(10, 0))
        row += 1

        ctk.CTkLabel(parent,
                     text="⚠  Set your actual microphone here — used when you toggle to 'Live Mic'",
                     text_color="#ffaa44", font=ctk.CTkFont(size=11)).grid(
            row=row, column=1, columnspan=2, sticky="w", pady=(3, 0))

    def _build_playback_bar(self, parent):
        bar = ctk.CTkFrame(parent)
        bar.grid(row=2, column=0, sticky="ew", padx=14, pady=(0, 14))
        bar.grid_columnconfigure(5, weight=1)

        self.gen_btn = ctk.CTkButton(
            bar, text="🎙  Generate Voice", width=170, height=44,
            font=ctk.CTkFont(size=14, weight="bold"),
            command=self.generate_current)
        self.gen_btn.grid(row=0, column=0, padx=(10, 5), pady=10)

        self.play_btn = ctk.CTkButton(
            bar, text="▶  Play", width=100, height=44,
            font=ctk.CTkFont(size=14),
            fg_color="#1a5c38", hover_color="#217048",
            state="disabled", command=self.play_current)
        self.play_btn.grid(row=0, column=1, padx=5, pady=10)

        self.stop_btn = ctk.CTkButton(
            bar, text="⏹  Stop", width=90, height=44,
            font=ctk.CTkFont(size=14),
            fg_color="#5c1a1a", hover_color="#702121",
            state="disabled", command=self.stop_playback)
        self.stop_btn.grid(row=0, column=2, padx=5, pady=10)

        # ── Live mic toggle ──
        sep = ctk.CTkFrame(bar, width=2, height=44, fg_color="#333355")
        sep.grid(row=0, column=3, padx=10)

        self.mic_toggle_btn = ctk.CTkButton(
            bar, text="🎤  Switch to Live Mic", width=180, height=44,
            font=ctk.CTkFont(size=13, weight="bold"),
            fg_color="#3a3a00", hover_color="#555500",
            command=self.toggle_mic)
        self.mic_toggle_btn.grid(row=0, column=4, padx=5, pady=10)

        self.mic_status_label = ctk.CTkLabel(
            bar, text="● TTS active",
            text_color="#44aa44", font=ctk.CTkFont(size=11))
        self.mic_status_label.grid(row=0, column=5, padx=(2, 10), sticky="w")

        # ── Speed ──
        speed_frame = ctk.CTkFrame(bar, fg_color="transparent")
        speed_frame.grid(row=0, column=6, padx=(10, 5))
        ctk.CTkLabel(speed_frame, text="Speed:").grid(row=0, column=0, padx=(0, 4))
        self.speed_var = tk.DoubleVar(value=1.0)
        ctk.CTkSlider(speed_frame, from_=0.7, to=1.3,
                      variable=self.speed_var, width=110).grid(row=0, column=1)
        self.speed_lbl = ctk.CTkLabel(speed_frame, text="1.0×", width=38)
        self.speed_lbl.grid(row=0, column=2, padx=(4, 0))
        self.speed_var.trace_add("write",
            lambda *_: self.speed_lbl.configure(text=f"{self.speed_var.get():.1f}×"))

        # ── Model status ──
        self.model_lbl = ctk.CTkLabel(
            bar, text="⏳ Loading F5-TTS…",
            text_color="#ffaa44", font=ctk.CTkFont(size=11))
        self.model_lbl.grid(row=0, column=7, padx=(5, 14), sticky="e")

        # ── Play-to device selector (row 1) ──
        play_to_frame = ctk.CTkFrame(bar, fg_color="transparent")
        play_to_frame.grid(row=1, column=0, columnspan=3, sticky="w", padx=10, pady=(0, 8))
        ctk.CTkLabel(play_to_frame, text="Play to:",
                     font=ctk.CTkFont(size=11)).grid(row=0, column=0, padx=(0, 6))
        play_out_devs = get_output_devices()
        play_out_names = [d[1] for d in play_out_devs]
        if not self.monitor_dev_var.get() and play_out_names:
            default_mon = next(
                (n for n in play_out_names if "CABLE" not in n.upper()
                 and "VIRTUAL" not in n.upper() and "BLACKHOLE" not in n.upper()),
                play_out_names[0])
            self.monitor_dev_var.set(default_mon)
        ctk.CTkComboBox(play_to_frame, values=play_out_names,
                        variable=self.monitor_dev_var, width=280,
                        font=ctk.CTkFont(size=11)).grid(row=0, column=1)
        ctk.CTkLabel(play_to_frame,
                     text="← set to your speakers for testing, virtual cable device when presenting",
                     text_color="gray", font=ctk.CTkFont(size=10)).grid(
            row=0, column=2, padx=(8, 0))

    def _build_statusbar(self):
        bar = ctk.CTkFrame(self, height=28, corner_radius=0, fg_color="#111122")
        bar.grid(row=1, column=0, columnspan=2, sticky="ew")
        bar.grid_columnconfigure(0, weight=1)
        self.status_lbl = ctk.CTkLabel(
            bar, text="Ready — load a PowerPoint to get started",
            font=ctk.CTkFont(size=11))
        self.status_lbl.grid(row=0, column=0, padx=15, sticky="w")
        self.progress = ctk.CTkProgressBar(bar, width=180, height=10)
        self.progress.grid(row=0, column=1, padx=15)
        self.progress.set(0)

    # ── TTS ────────────────────────────────────────────────────────────────────
    def _load_tts_async(self):
        def _run():
            try:
                self.set_status("Loading F5-TTS model…")
                from f5_tts.api import F5TTS
                self.tts_model = F5TTS()
                self.tts_ready = True
                self.after(0, lambda: self.model_lbl.configure(
                    text="✅ F5-TTS ready", text_color="#44ff88"))
                self.set_status("F5-TTS model loaded ✓  Ready to generate")
            except Exception as e:
                self.after(0, lambda: self.model_lbl.configure(
                    text=f"❌ {e}", text_color="#ff4444"))
                self.set_status(f"Model load failed: {e}")
        threading.Thread(target=_run, daemon=True).start()

    def _check_ready(self) -> bool:
        if not self.tts_ready:
            messagebox.showwarning("Not Ready", "F5-TTS is still loading. Please wait a moment.")
            return False
        ref_path = self.ref_audio_var.get()
        if not ref_path or not Path(ref_path).exists():
            messagebox.showwarning("No Voice Sample",
                "Please select or record a reference audio file in the Voice Setup tab.")
            return False
        try:
            info = sf.info(ref_path)
            dur = info.frames / info.samplerate
            if dur > 12:
                messagebox.showwarning(
                    "Reference Audio Too Long",
                    f"Your reference recording is {dur:.0f} seconds.\n\n"
                    "F5-TTS requires 6–10 seconds maximum.\n"
                    "Longer recordings cause garbled, low-quality output.\n\n"
                    "Please re-record a shorter clip (1–2 sentences only)\n"
                    "and update the reference text to match exactly.")
                return False
        except Exception:
            pass
        if not self.ref_text_box.get("1.0", "end").strip():
            messagebox.showwarning("No Reference Text",
                "Please enter the exact text you said in the reference recording.")
            return False
        return True

    def generate_current(self):
        if not self._check_ready():
            return
        notes = self.notes_text.get("1.0", "end").strip()
        if not notes:
            messagebox.showwarning("Empty Notes", "This slide has no notes to read.")
            return
        if self.is_generating:
            return
        ref_text = self.ref_text_box.get("1.0", "end").strip()
        threading.Thread(target=self._gen_worker,
                         args=(self.current_idx, notes, False, ref_text), daemon=True).start()

    def generate_all(self):
        if not self._check_ready() or not self.slides:
            return
        if self.is_generating:
            return
        ref_text = self.ref_text_box.get("1.0", "end").strip()
        def _run():
            total = sum(1 for s in self.slides if s["notes"])
            done = 0
            for i, slide in enumerate(self.slides):
                if not slide["notes"]:
                    continue
                self.after(0, lambda i=i: self._select_slide(i))
                self.set_status(f"Generating slide {i+1}/{len(self.slides)}…")
                self.after(0, lambda p=done/max(total,1): self.progress.set(p))
                self._gen_worker(i, slide["notes"], batch=True, ref_text=ref_text)
                done += 1
            self.after(0, lambda: self.progress.set(0))
            self.set_status(f"All {done} slides generated ✓")
        threading.Thread(target=_run, daemon=True).start()

    def _gen_worker(self, idx: int, text: str, batch: bool = False, ref_text: str = ""):
        self.is_generating = True
        if not batch:
            self.after(0, lambda: self.gen_btn.configure(
                state="disabled", text="⏳ Generating…"))
            self.after(0, lambda: self.progress.set(0.4))
        try:
            gen_text = clean_notes(text)
            preview = gen_text[:80] + ("…" if len(gen_text) > 80 else "")
            self.set_status(f"Generating slide {idx+1}: \"{preview}\"")
            audio, sr, _ = self.tts_model.infer(
                ref_file=self.ref_audio_var.get(),
                ref_text=ref_text,
                gen_text=gen_text,
                seed=-1,
                speed=self.speed_var.get(),
                nfe_step=64,
                cfg_strength=2.5,
                cross_fade_duration=0.15,
            )
            if audio is None:
                self.set_status("Generation failed: no audio returned — re-record reference as 6–10s clip")
                return
            # Normalise to float32 mono
            audio = np.asarray(audio, dtype=np.float32).squeeze()
            # Resample to 48 kHz so playback never has to convert
            PLAY_SR = 48000
            if sr != PLAY_SR:
                new_len = int(round(len(audio) * PLAY_SR / sr))
                audio = np.interp(
                    np.linspace(0, len(audio) - 1, new_len),
                    np.arange(len(audio)),
                    audio
                ).astype(np.float32)
                sr = PLAY_SR
            # Add trailing silence so audio doesn't cut off on the last word
            silence = np.zeros(int(sr * 0.6), dtype=np.float32)
            audio = np.concatenate([audio, silence])
            self.generated[idx] = (audio, sr)
            out = OUTPUT_DIR / f"slide_{idx+1:03d}.wav"
            sf.write(str(out), audio, sr)
            dur = len(audio) / sr
            if idx == self.current_idx:
                self.after(0, lambda: self.play_btn.configure(state="normal"))
            self._mark_slide_done(idx)
            self.set_status(f"Slide {idx+1} generated ✓  {dur:.1f}s  —  \"{preview}\"")
        except Exception as e:
            self.set_status(f"Generation error on slide {idx+1}: {e}")
        finally:
            self.is_generating = False
            if not batch:
                self.after(0, lambda: self.gen_btn.configure(
                    state="normal", text="🎙  Generate Voice"))
                self.after(0, lambda: self.progress.set(0))

    # ── Playback ───────────────────────────────────────────────────────────────
    def play_current(self):
        if self.current_idx not in self.generated:
            return
        if self.is_playing:
            self.stop_playback()
            return
        play_idx = self.current_idx
        audio, sr = self.generated[play_idx]
        dev = device_index_for_name(self.monitor_dev_var.get())
        dur = len(audio) / sr
        self.set_status(f"Playing slide {play_idx+1}  ({dur:.1f}s)")
        def _play():
            self.is_playing = True
            self.after(0, lambda: self.play_btn.configure(text="⏸  Pause"))
            self.after(0, lambda: self.stop_btn.configure(state="normal"))
            try:
                play_audio(audio, sr, device=dev)
                sd.wait()
            except Exception as e:
                self.set_status(f"Playback error: {e}")
            finally:
                self.is_playing = False
                self.after(0, lambda: self.play_btn.configure(text="▶  Play"))
                self.after(0, lambda: self.stop_btn.configure(state="disabled"))
        threading.Thread(target=_play, daemon=True).start()

    def stop_playback(self):
        sd.stop()
        self.is_playing = False
        self.play_btn.configure(text="▶  Play")
        self.stop_btn.configure(state="disabled")

    # ── Live mic toggle ────────────────────────────────────────────────────────
    def toggle_mic(self):
        self.mic_is_real = not self.mic_is_real

        if self.mic_is_real:
            sd.stop()
            self.mic_toggle_btn.configure(
                text="🔊  Switch to TTS", fg_color="#1a3a5c", hover_color="#215080")
            self.mic_status_label.configure(
                text="● Live mic active", text_color="#ffaa44")
            self.set_status(
                "Live mic mode — speak normally. Teams must have your real mic selected.")
            messagebox.showinfo(
                "Live Mic Mode",
                "TTS output paused.\n\n"
                "To speak live:\n"
                "1. In Teams, switch your mic to your real microphone\n"
                "2. Unmute yourself\n\n"
                "Click 'Switch to TTS' when done answering.")
        else:
            self.mic_toggle_btn.configure(
                text="🎤  Switch to Live Mic", fg_color="#3a3a00", hover_color="#555500")
            self.mic_status_label.configure(
                text="● TTS active", text_color="#44aa44")
            self.set_status(
                "TTS mode — press Play or Generate to continue presenting.")
            messagebox.showinfo(
                "TTS Mode",
                "Switched back to TTS mode.\n\n"
                "In Teams, switch your mic back to your virtual cable device\n"
                "and mute/unmute to refresh.")

    # ── PowerPoint ─────────────────────────────────────────────────────────────
    def load_pptx(self):
        path = filedialog.askopenfilename(
            title="Open PowerPoint",
            filetypes=[("PowerPoint", "*.pptx"), ("All files", "*.*")])
        if not path:
            return
        try:
            prs = PPTXPresentation(path)
            self.slides = []
            for i, slide in enumerate(prs.slides):
                notes = ""
                try:
                    if slide.has_notes_slide:
                        raw = slide.notes_slide.notes_text_frame.text.strip()
                        notes = clean_notes(raw)
                except Exception:
                    pass
                title = f"Slide {i+1}"
                try:
                    if slide.shapes.title and slide.shapes.title.text:
                        title = slide.shapes.title.text.strip()[:45]
                except Exception:
                    pass
                self.slides.append({"title": title, "notes": notes})
            self.generated.clear()
            self._populate_slide_list()
            self._select_slide(0)
            self.set_status(
                f"Loaded: {Path(path).name}  —  {len(self.slides)} slides, "
                f"{sum(1 for s in self.slides if s['notes'])} with notes")
        except Exception as e:
            import traceback
            detail = traceback.format_exc()
            messagebox.showerror("Load Error",
                f"Failed to open PowerPoint:\n{e}\n\n"
                f"File: {path}\n\n"
                f"Details:\n{detail[-600:]}")

    def _populate_slide_list(self):
        for btn in self.slide_buttons:
            btn.destroy()
        self.slide_buttons = []
        for i, slide in enumerate(self.slides):
            icon = "○" if not slide["notes"] else "●"
            label = f"{icon}  {i+1}.  {slide['title']}"
            btn = ctk.CTkButton(
                self.slide_list_frame, text=label, anchor="w",
                fg_color="transparent",
                text_color=("gray20", "gray85"),
                hover_color=("gray70", "gray30"),
                height=30, font=ctk.CTkFont(size=12),
                command=lambda i=i: self._select_slide(i))
            btn.grid(row=i, column=0, sticky="ew", pady=1)
            self.slide_buttons.append(btn)

    def _select_slide(self, idx: int):
        if not self.slides or not 0 <= idx < len(self.slides):
            return
        for i, btn in enumerate(self.slide_buttons):
            btn.configure(fg_color="#1e3a5f" if i == idx else "transparent")
        self.current_idx = idx
        slide = self.slides[idx]
        self.notes_text.delete("1.0", "end")
        self.notes_text.insert("1.0", slide["notes"])
        self.slide_label.configure(
            text=f"Slide {idx+1} of {len(self.slides)}  —  {slide['title']}")
        self.play_btn.configure(
            state="normal" if idx in self.generated else "disabled")

    def _mark_slide_done(self, idx: int):
        if 0 <= idx < len(self.slide_buttons):
            slide = self.slides[idx]
            label = f"✅  {idx+1}.  {slide['title']}"
            self.after(0, lambda: self.slide_buttons[idx].configure(text=label))

    def prev_slide(self):
        if self.current_idx > 0:
            self._select_slide(self.current_idx - 1)

    def next_slide(self):
        if self.current_idx < len(self.slides) - 1:
            self._select_slide(self.current_idx + 1)

    # ── Recording ──────────────────────────────────────────────────────────────
    def play_ref_audio(self):
        path = self.ref_audio_var.get()
        if not path or not Path(path).exists():
            messagebox.showwarning("No Audio",
                "No reference audio file found.\nRecord one first or browse for a file.")
            return
        def _play():
            try:
                data, sr = sf.read(path)
                dev = device_index_for_name(self.monitor_dev_var.get())
                play_audio(data, sr, device=dev)
                sd.wait()
                self.set_status("Playback complete")
            except Exception as e:
                self.set_status(f"Playback error: {e}")
        self.set_status("Playing reference audio…")
        threading.Thread(target=_play, daemon=True).start()

    def test_voice_clone(self):
        if not self._check_ready():
            return
        self.test_clone_btn.configure(state="disabled", text="⏳  Generating test…")
        self.set_status("Generating test phrase to verify voice clone…")
        def _run():
            try:
                ref_text = self.ref_text_box.get("1.0", "end").strip()
                audio, sr, _ = self.tts_model.infer(
                    ref_file=self.ref_audio_var.get(),
                    ref_text=ref_text,
                    gen_text="Hello, this is a test of my cloned voice. If this sounds like me, the setup is working correctly.",
                    seed=42,
                    speed=self.speed_var.get(),
                    nfe_step=64,
                    cfg_strength=2.5,
                    cross_fade_duration=0.15,
                )
                self.set_status("Test generated — playing back…")
                dev = device_index_for_name(self.monitor_dev_var.get())
                play_audio(audio, sr, device=dev)
                sd.wait()
                self.set_status("Voice clone test complete ✓  If it sounded like you, you're all set!")
            except Exception as e:
                self.set_status(f"Voice clone test failed: {e}")
            finally:
                self.after(0, lambda: self.test_clone_btn.configure(
                    state="normal", text="🧪  Test Voice Clone"))
        threading.Thread(target=_run, daemon=True).start()

    def browse_ref_audio(self):
        path = filedialog.askopenfilename(
            title="Select Reference Audio",
            filetypes=[("Audio", "*.wav *.mp3 *.flac *.m4a *.ogg"), ("All", "*.*")])
        if path:
            self.ref_audio_var.set(path)
            self._save_now()

    def toggle_recording(self):
        if self.is_recording:
            self._stop_recording()
        else:
            self._start_recording()

    def _start_recording(self):
        self.is_recording = True
        self.record_buffer = []
        self.record_btn.configure(text="⏹  Stop", fg_color="#cc0000", hover_color="#ee0000")
        self.set_status("🔴  Recording — speak now…")
        self._update_level_meter()

        def callback(indata, frames, time_info, status):
            self.record_buffer.append(indata.copy())
            rms = float(np.sqrt(np.mean(indata ** 2)))
            self._current_level = min(rms * 10, 1.0)

        self._current_level = 0.0
        input_dev = None
        record_sr = 48000
        try:
            mic_name = self.record_mic_var.get()
            for i, d in enumerate(sd.query_devices()):
                if d["name"] == mic_name and d["max_input_channels"] > 0:
                    input_dev = i
                    record_sr = int(d["default_samplerate"])
                    break
        except Exception:
            pass
        self._record_samplerate = record_sr
        self.record_stream = sd.InputStream(
            samplerate=record_sr, channels=1, dtype=np.float32,
            device=input_dev, callback=callback)
        self.record_stream.start()

    def _update_level_meter(self):
        if not self.is_recording:
            self.level_meter.set(0)
            self.level_label.configure(text="")
            return
        level = getattr(self, "_current_level", 0.0)
        self.level_meter.set(level)
        if level < 0.1:
            color, txt = "#555555", "Too quiet"
        elif level < 0.6:
            color, txt = "#44aa44", "Good level ✓"
        elif level < 0.85:
            color, txt = "#aaaa00", "Loud"
        else:
            color, txt = "#cc2222", "Clipping!"
        self.level_meter.configure(progress_color=color)
        self.level_label.configure(text=txt)
        self.after(50, self._update_level_meter)

    def _stop_recording(self):
        self.is_recording = False
        if self.record_stream:
            self.record_stream.stop()
            self.record_stream.close()
            self.record_stream = None
        self.record_btn.configure(
            text="⏺  Record", fg_color="#8b1a1a", hover_color="#a52020")
        if self.record_buffer:
            audio = np.concatenate(self.record_buffer, axis=0)
            sr = getattr(self, "_record_samplerate", 48000)
            sf.write(str(REF_AUDIO_DEFAULT), audio, sr)
            self.ref_audio_var.set(str(REF_AUDIO_DEFAULT))
            self._save_now()
            dur = len(audio) / sr
            self.set_status(f"Recorded {dur:.1f}s → {REF_AUDIO_DEFAULT.name}")
            messagebox.showinfo("Recording Saved",
                f"Saved {dur:.1f} seconds to:\n{REF_AUDIO_DEFAULT}\n\n"
                "Now type the EXACT words you just said into the\n"
                "'Reference Text' box — this is critical for voice quality.")

    # ── Persistence ────────────────────────────────────────────────────────────
    def _current_config(self) -> dict:
        return {
            "ref_audio":      self.ref_audio_var.get(),
            "ref_text":       self.ref_text_box.get("1.0", "end").strip(),
            "output_device":  self.output_dev_var.get(),
            "real_mic":       self.real_mic_var.get(),
            "record_mic":     self.record_mic_var.get(),
            "monitor_device": self.monitor_dev_var.get(),
        }

    def _save_now(self):
        try:
            save_config(self._current_config())
        except Exception as e:
            self.set_status(f"Warning: could not save settings — {e}")

    def _on_close(self):
        self._save_now()
        sd.stop()
        self.destroy()

    def set_status(self, msg: str):
        self.after(0, lambda: self.status_lbl.configure(text=msg))


# ── Entry point ────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    app = VoiceReaderApp()
    app.mainloop()
