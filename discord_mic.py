#!/usr/bin/env python3
"""Discord Mic -- type, and it speaks into Discord as a microphone.

One window, one cable, no companion apps. On first run it offers to install the
VB-Cable virtual audio driver (bundled inside this exe); after that, whatever you
type is spoken into the cable's playback endpoint, and Discord records the
cable's output endpoint as a microphone.

    text -> SAPI renders a WAV -> played to "CABLE Input"  [playback]
    Discord mic  <-  "CABLE Output"                        [recording]

Why render-then-play instead of letting SAPI talk to the device directly: SAPI's
live audio output depends on an interactive audio session and fails with
0x80045063 in a service/SSH context, and it gives no control over the endpoint.
Rendering a WAV and pushing it through PortAudio to a named device works
everywhere and keeps the door open for other TTS engines.
"""
import ctypes
import json
import os
import queue
import subprocess
import sys
import tempfile
import threading
import time
import tkinter as tk
import wave
from tkinter import messagebox, ttk

import numpy as np
import sounddevice as sd
import win32com.client

APP = "Discord Mic"
APP_DIR = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "DiscordMic")
CFG_PATH = os.path.join(APP_DIR, "settings.json")
INSTALL_LOG = os.path.join(APP_DIR, "install.log")
INSTALL_RESULT = os.path.join(APP_DIR, "install.result")

DRIVER_INF = "vbMmeCable64_win7.inf"
CABLE_HINTS = ("vb-audio", "cable")
SAFT_24K_16B_MONO = 26


# ---------------------------------------------------------------- resources
def base_dir():
    """Folder holding bundled data (PyInstaller temp dir when frozen)."""
    if getattr(sys, "frozen", False):
        return getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def resource(*parts):
    return os.path.join(base_dir(), *parts)


# ---------------------------------------------------------------- settings
def load_cfg():
    try:
        with open(CFG_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_cfg(cfg):
    try:
        os.makedirs(APP_DIR, exist_ok=True)
        with open(CFG_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg, f, indent=2)
    except Exception:
        pass


# ---------------------------------------------------------------- devices
def cable_devices():
    """(playback_index, recording_index) for the virtual cable, either may be None."""
    play = rec = None
    try:
        for i, d in enumerate(sd.query_devices()):
            name = d["name"].lower()
            if not any(h in name for h in CABLE_HINTS):
                continue
            if d["max_output_channels"] > 0 and play is None:
                play = i
            if d["max_input_channels"] > 0 and rec is None:
                rec = i
    except Exception:
        pass
    return play, rec


def cable_installed(fresh=False):
    """Is the cable's recording endpoint present?

    PortAudio caches its device list at init, so a driver installed while the app
    is running is invisible until the list is rebuilt -- without `fresh`, an
    install reports failure even though the endpoints exist.
    """
    if fresh:
        try:
            sd._terminate()
            sd._initialize()
        except Exception:
            pass
    return cable_devices()[1] is not None


# ---------------------------------------------------------------- TTS
def sapi_voice():
    return win32com.client.Dispatch("SAPI.SpVoice")


def list_voices():
    try:
        v = sapi_voice()
        vs = v.GetVoices()
        # the app offers the first two system voices only
        return [vs.Item(i).GetDescription() for i in range(min(2, vs.Count))]
    except Exception:
        return []


def render_wav(text, path, voice_index=0, rate=0, volume=100):
    """Render text to a 24 kHz mono WAV with SAPI. Returns the path."""
    voice = sapi_voice()
    vs = voice.GetVoices()
    if 0 <= voice_index < vs.Count:
        voice.Voice = vs.Item(voice_index)
    voice.Rate = max(-10, min(10, int(rate)))
    voice.Volume = max(0, min(100, int(volume)))

    stream = win32com.client.Dispatch("SAPI.SpFileStream")
    fmt = win32com.client.Dispatch("SAPI.SpAudioFormat")
    fmt.Type = SAFT_24K_16B_MONO
    stream.Format = fmt
    stream.Open(path, 3, False)  # 3 = SSFMCreateForWrite
    try:
        voice.AudioOutputStream = stream
        voice.Speak(text, 0)  # synchronous
    finally:
        stream.Close()
    return path



def fit_rate(audio, sr, target):
    """Linear-interpolate a mono buffer to another sample rate.

    The cable runs at 44.1 kHz, most speakers at 44.1 or 48 kHz, and SAPI can
    only render up to 24 kHz -- so each device gets the buffer at its own native
    rate instead of hoping PortAudio resamples. Linear interpolation is inaudible
    for speech at these ratios.
    """
    sr, target = float(sr), float(target)
    if audio.size == 0 or abs(sr - target) < 1:
        return audio
    n = max(1, int(round(audio.size * target / sr)))
    return np.interp(np.linspace(0, audio.size - 1, n),
                     np.arange(audio.size), audio).astype(np.float32)


def is_cable(name):
    return any(h in name.lower() for h in CABLE_HINTS)


def monitor_device(cfg, cable_play):
    """Where to echo the speech so the user hears it too.

    An explicit pick wins; otherwise the Windows default output -- but never the
    cable itself, which would just feed the mic back into itself.
    """
    chosen = cfg.get("monitor_dev")
    try:
        if chosen is not None and int(chosen) >= 0:
            d = sd.query_devices(int(chosen))
            if d["max_output_channels"] > 0 and not is_cable(d["name"]):
                return int(chosen)
    except Exception:
        pass
    try:
        d = sd.default.device[1]
        if d is not None and int(d) >= 0:
            d = int(d)
            info = sd.query_devices(d)
            if info["max_output_channels"] > 0 and not is_cable(info["name"]):
                return d
    except Exception:
        pass
    for i, d in enumerate(sd.query_devices()):
        if d["max_output_channels"] > 0 and not is_cable(d["name"]):
            return i
    return None


def output_choices():
    """[(index, label)] of real playback devices, deduped, preferring WASAPI."""
    try:
        apis = [a["name"] for a in sd.query_hostapis()]
    except Exception:
        apis = []
    best = {}
    for i, d in enumerate(sd.query_devices()):
        if d["max_output_channels"] < 1 or is_cable(d["name"]):
            continue
        api = apis[d["hostapi"]] if d["hostapi"] < len(apis) else "?"
        low = api.lower()
        score = 2 if "wasapi" in low else (1 if "wdm-ks" in low else 0)
        key = d["name"].strip()
        if key not in best or score > best[key][2]:
            best[key] = (i, "%s  [%s]" % (key, api), score)
    return sorted([(i, lab) for i, lab, _ in best.values()], key=lambda t: t[1].lower())


def play_to_devices(audio, sr, targets):
    """Play one buffer to several devices concurrently. targets = [(index, gain)].

    Streams are opened before a barrier so both start together even though the
    devices run at different sample rates; otherwise the speaker copy would trail
    the cable copy by the stream-open latency.
    """
    errors = []
    if not targets:
        return errors
    barrier = threading.Barrier(len(targets))

    def run(dev, gain):
        try:
            try:
                rate = int(sd.query_devices(dev)["default_samplerate"])
            except Exception:
                rate = int(sr)
            if rate <= 0:
                rate = int(sr)
            data = np.clip(fit_rate(audio, sr, rate) * float(gain), -1.0, 1.0)
            stream = sd.OutputStream(samplerate=rate, channels=1, dtype="float32",
                                     device=dev)
            stream.start()
            try:
                try:
                    barrier.wait(timeout=5)
                except Exception:
                    pass
                stream.write(data.reshape(-1, 1).astype("float32"))
            finally:
                stream.stop()
                stream.close()
        except Exception as e:
            errors.append("%s (%s)" % (e, sd.query_devices(dev)["name"]))
            try:
                barrier.abort()
            except Exception:
                pass

    threads = [threading.Thread(target=run, args=t) for t in targets]
    for t in threads:
        t.start()
    for t in threads:
        t.join()
    return errors



def synthesize(text, cfg, wav_path):
    """Text -> (audio, sample_rate) through the selected Windows voice."""
    idx = int(cfg.get("voice_index", 0))
    render_wav(text, wav_path, idx, int(cfg.get("rate", 0)), int(cfg.get("volume", 100)))
    return load_wav(wav_path)


def load_wav(path):
    with wave.open(path, "rb") as w:
        sr, ch = w.getframerate(), w.getnchannels()
        raw = w.readframes(w.getnframes())
    audio = np.frombuffer(raw, dtype=np.int16).astype(np.float32) / 32768.0
    if ch > 1:
        audio = audio.reshape(-1, ch).mean(axis=1)
    return audio, sr


# ---------------------------------------------------------------- driver install
def _run(args):
    try:
        p = subprocess.run(args, capture_output=True, text=True, timeout=180)
        return p.returncode, (p.stdout or "") + (p.stderr or "")
    except Exception as e:
        return -1, str(e)


def do_install():
    """Install the bundled VB-Cable driver. Must run elevated.

    All three steps matter: Windows refuses a package whose catalog signer is not
    in Trusted Publishers ("publisher ... has not yet been established as
    trusted"), pnputil only stages the package, and the vendor setup is what
    creates the root-enumerated device node. The vendor window stays open after a
    successful install, so it gets killed once the endpoints appear.
    """
    os.makedirs(APP_DIR, exist_ok=True)
    lines = []

    def log(msg):
        lines.append(str(msg))
        try:
            with open(INSTALL_LOG, "w", encoding="utf-8") as f:
                f.write("\n".join(lines))
        except Exception:
            pass

    drv = resource("vbcable")
    inf = os.path.join(drv, DRIVER_INF)
    setup = os.path.join(drv, "VBCABLE_Setup_x64.exe")
    cer = resource("vbaudio_signer.cer")

    if not os.path.exists(inf):
        log("bundled driver missing: %s" % inf)
        return False

    log("1/3 trusting catalog signer")
    if os.path.exists(cer):
        rc, out = _run(["certutil", "-addstore", "-f", "TrustedPublisher", cer])
        log("   certutil rc=%s %s" % (rc, out.strip()[:300]))

    log("2/3 staging driver package")
    rc, out = _run(["pnputil", "/add-driver", inf, "/install"])
    log("   pnputil rc=%s %s" % (rc, out.strip()[:400]))

    log("3/3 creating the device")
    proc = None
    try:
        proc = subprocess.Popen([setup, "-i"])
    except Exception as e:
        log("   setup failed to start: %s" % e)

    ok = False
    for _ in range(45):
        time.sleep(1.0)
        if cable_installed(fresh=True):
            ok = True
            break
    if proc and proc.poll() is None:
        subprocess.run(["taskkill", "/PID", str(proc.pid), "/F"], capture_output=True)
    log("   cable present: %s" % ok)
    return ok


def relaunch_elevated(arg):
    """Re-run this exe as admin (one UAC prompt) to install the driver."""
    if getattr(sys, "frozen", False):
        exe, params = sys.executable, arg
    else:
        exe = sys.executable
        params = '"%s" %s' % (os.path.abspath(__file__), arg)
    try:
        return ctypes.windll.shell32.ShellExecuteW(None, "runas", exe, params, None, 1) > 32
    except Exception:
        return False


# ---------------------------------------------------------------- UI
class App:
    def __init__(self, root):
        self.root = root
        self.cfg = load_cfg()
        self.q = queue.Queue()
        self.history = list(self.cfg.get("history", []))[-50:]
        self.hist_pos = len(self.history)
        self.play_dev = None
        self.rec_dev = None
        self.tmp = tempfile.mkdtemp(prefix="discordmic_")

        root.title(APP)
        root.overrideredirect(True)
        root.attributes("-topmost", True)
        root.attributes("-alpha", float(self.cfg.get("alpha", 0.96)))
        root.configure(bg="#15181d")
        root.geometry("%dx%d+%d+%d" % (int(self.cfg.get("w", 470)), int(self.cfg.get("h", 104)),
                                       int(self.cfg.get("x", 60)), int(self.cfg.get("y", 60))))

        bar = tk.Frame(root, bg="#1e232b", height=24)
        bar.pack(fill="x")
        bar.pack_propagate(False)
        title = tk.Label(bar, text="  Discord Mic", bg="#1e232b", fg="#8b98a8",
                         font=("Segoe UI", 9))
        title.pack(side="left")
        for glyph, cmd in (("✕", self.quit), ("⚙", self.open_settings)):
            lbl = tk.Label(bar, text=glyph, bg="#1e232b", fg="#8b98a8",
                           font=("Segoe UI", 10), cursor="hand2")
            lbl.pack(side="right", padx=6)
            lbl.bind("<Button-1>", lambda e, c=cmd: c())
        for wdg in (bar, title):
            wdg.bind("<Button-1>", self.drag_start)
            wdg.bind("<B1-Motion>", self.drag_move)

        body = tk.Frame(root, bg="#15181d")
        body.pack(fill="both", expand=True, padx=8, pady=6)

        self.entry = tk.Entry(body, bg="#0f1216", fg="#e6edf3", insertbackground="#e6edf3",
                              relief="flat", font=("Segoe UI", 12), highlightthickness=1,
                              highlightbackground="#2b323c", highlightcolor="#3d7eff")
        self.entry.pack(side="left", fill="both", expand=True, ipady=5)
        self.entry.bind("<Return>", self.submit)
        self.entry.bind("<Escape>", lambda e: self.entry.delete(0, "end"))
        self.entry.bind("<Up>", self.hist_prev)
        self.entry.bind("<Down>", self.hist_next)

        tk.Button(body, text="Send", command=self.submit, bg="#3d7eff", fg="white",
                  relief="flat", font=("Segoe UI", 10, "bold"), cursor="hand2",
                  activebackground="#2f66d8", activeforeground="white",
                  padx=14).pack(side="left", padx=(6, 0))

        self.status = tk.Label(root, text="", bg="#15181d", fg="#6f7c8c",
                               font=("Segoe UI", 8), anchor="w")
        self.status.pack(fill="x", padx=10, pady=(0, 4))

        threading.Thread(target=self.speaker_loop, daemon=True).start()
        self.entry.focus_force()
        self.set_status("starting…")
        self.root.after(400, self.boot)

    # ---- window plumbing
    def drag_start(self, e):
        self._dx, self._dy = e.x_root - self.root.winfo_x(), e.y_root - self.root.winfo_y()

    def drag_move(self, e):
        self.root.geometry("+%d+%d" % (e.x_root - self._dx, e.y_root - self._dy))

    def quit(self):
        self.cfg.update({"x": self.root.winfo_x(), "y": self.root.winfo_y(),
                         "w": self.root.winfo_width(), "h": self.root.winfo_height(),
                         "history": self.history[-50:]})
        save_cfg(self.cfg)
        self.q.put(None)
        self.root.destroy()

    def set_status(self, text, color="#6f7c8c"):
        def apply():
            try:
                self.status.configure(text=text, fg=color)
            except Exception:
                pass
        try:
            self.root.after(0, apply)
        except Exception:
            pass

    # ---- first run
    def boot(self):
        play, rec = cable_devices()
        if rec is not None:
            self.play_dev, self.rec_dev = play, rec
            self.set_status("ready — set Discord's mic to CABLE Output", "#5cc98a")
            return
        self.set_status("virtual microphone not installed", "#e0a33e")
        ans = messagebox.askyesno(
            APP,
            "Discord Mic needs a virtual microphone driver (VB-Cable) to appear as "
            "a mic in Discord.\n\nIt is bundled with this app — nothing to download.\n\n"
            "Install it now? Windows will ask for administrator permission once.")
        if not ans:
            self.set_status("no virtual mic — audio goes to your default device", "#e0a33e")
            return
        self.install_with_prompt()

    def install_with_prompt(self):
        self.set_status("installing virtual microphone…", "#e0a33e")
        try:
            if os.path.exists(INSTALL_RESULT):
                os.remove(INSTALL_RESULT)
        except Exception:
            pass
        if not relaunch_elevated("--install-driver"):
            messagebox.showerror(APP, "Could not start the installer as administrator.")
            self.set_status("install cancelled", "#d05c5c")
            return
        threading.Thread(target=self.wait_install, daemon=True).start()

    def wait_install(self):
        ok = False
        for _ in range(150):
            time.sleep(1.0)
            if os.path.exists(INSTALL_RESULT):
                try:
                    with open(INSTALL_RESULT, "r", encoding="utf-8") as f:
                        ok = json.load(f).get("ok", False)
                except Exception:
                    ok = False
                break
        if not ok:
            ok = cable_installed(fresh=True)
        if ok:
            play, rec = cable_devices()
            self.play_dev, self.rec_dev = play, rec
            self.set_status("virtual mic installed", "#5cc98a")
            self.root.after(300, lambda: messagebox.showinfo(
                APP,
                "Virtual microphone installed.\n\nIn Discord: User Settings → Voice & "
                "Video → Input Device → choose\n\n    CABLE Output (VB-Audio Virtual Cable)\n\n"
                "Then type here and press Enter."))
        else:
            self.set_status("install failed — see install.log", "#d05c5c")

    # ---- speaking
    def speaker_loop(self):
        import pythoncom
        pythoncom.CoInitialize()
        path = os.path.join(self.tmp, "say.wav")
        while True:
            item = self.q.get()
            if item is None:
                break
            text = item
            self.set_status("speaking…", "#3d7eff")
            try:
                audio, sr = synthesize(text, self.cfg, path)
                if audio.size == 0:
                    raise RuntimeError("empty audio")
                dev = self.play_dev
                if dev is None:
                    dev, _ = cable_devices()
                targets = []
                if dev is not None:
                    targets.append((dev, 1.0))  # always full volume into Discord
                mon = None
                if self.cfg.get("monitor", True):
                    mon = monitor_device(self.cfg, dev)
                    if mon is not None and mon != dev:
                        gain = max(0, min(100, int(self.cfg.get("monitor_vol", 100)))) / 100.0
                        targets.append((mon, gain))
                    else:
                        mon = None
                if not targets:
                    raise RuntimeError("no output device")
                errors = play_to_devices(audio, sr, targets)
                if errors:
                    raise RuntimeError(errors[0])
            except Exception as e:
                self.set_status("speak failed: %s" % e, "#d05c5c")
                continue
            where = "mic + speakers" if mon is not None else "mic"
            self.set_status("ready — %s" % where, "#5cc98a")

    def submit(self, event=None):
        text = self.entry.get().strip()
        if not text:
            return "break"
        self.entry.delete(0, "end")
        if not self.history or self.history[-1] != text:
            self.history.append(text)
            self.cfg["history"] = self.history[-50:]
            save_cfg(self.cfg)
        self.hist_pos = len(self.history)
        self.q.put(text)
        return "break"

    def hist_prev(self, event=None):
        if not self.history:
            return "break"
        self.hist_pos = max(0, self.hist_pos - 1)
        self.entry.delete(0, "end")
        self.entry.insert(0, self.history[self.hist_pos])
        return "break"

    def hist_next(self, event=None):
        if not self.history:
            return "break"
        self.hist_pos = min(len(self.history), self.hist_pos + 1)
        self.entry.delete(0, "end")
        if self.hist_pos < len(self.history):
            self.entry.insert(0, self.history[self.hist_pos])
        return "break"

    # ---- settings
    def open_settings(self):
        win = tk.Toplevel(self.root, bg="#15181d")
        win.title("Settings")
        win.attributes("-topmost", True)
        win.geometry("400x360+%d+%d" % (self.root.winfo_x() + 40, self.root.winfo_y() + 110))
        win.configure(padx=12, pady=12)

        labels = list_voices()
        tk.Label(win, text="Voice", bg="#15181d", fg="#8b98a8",
                 font=("Segoe UI", 9)).grid(row=0, column=0, sticky="w")
        combo = ttk.Combobox(win, values=labels, state="readonly", width=34)
        idx = int(self.cfg.get("voice_index", 0))
        if labels:
            combo.current(idx if 0 <= idx < len(labels) else 0)
        combo.grid(row=0, column=1, pady=6, sticky="ew")

        tk.Label(win, text="Rate", bg="#15181d", fg="#8b98a8",
                 font=("Segoe UI", 9)).grid(row=1, column=0, sticky="w")
        rate = tk.Scale(win, from_=-10, to=10, orient="horizontal", bg="#15181d",
                        fg="#e6edf3", highlightthickness=0, troughcolor="#0f1216", length=230)
        rate.set(int(self.cfg.get("rate", 0)))
        rate.grid(row=1, column=1, sticky="ew")

        tk.Label(win, text="Volume", bg="#15181d", fg="#8b98a8",
                 font=("Segoe UI", 9)).grid(row=2, column=0, sticky="w")
        vol = tk.Scale(win, from_=0, to=100, orient="horizontal", bg="#15181d",
                       fg="#e6edf3", highlightthickness=0, troughcolor="#0f1216", length=230)
        vol.set(int(self.cfg.get("volume", 100)))
        vol.grid(row=2, column=1, sticky="ew")

        tk.Label(win, text="Also play to", bg="#15181d", fg="#8b98a8",
                 font=("Segoe UI", 9)).grid(row=3, column=0, sticky="w")
        choices = output_choices()
        labels = ["System default"] + [lab for _, lab in choices]
        mon = ttk.Combobox(win, values=labels, state="readonly", width=34)
        cur = self.cfg.get("monitor_dev")
        mon.current(0)
        if cur is not None:
            for n, (idx, _lab) in enumerate(choices, start=1):
                if idx == int(cur):
                    mon.current(n)
                    break
        mon.grid(row=3, column=1, pady=6, sticky="ew")

        tk.Label(win, text="Speaker vol", bg="#15181d", fg="#8b98a8",
                 font=("Segoe UI", 9)).grid(row=4, column=0, sticky="w")
        mvol = tk.Scale(win, from_=0, to=100, orient="horizontal", bg="#15181d",
                        fg="#e6edf3", highlightthickness=0, troughcolor="#0f1216", length=230)
        mvol.set(int(self.cfg.get("monitor_vol", 100)))
        mvol.grid(row=4, column=1, sticky="ew")

        echo = tk.BooleanVar(value=bool(self.cfg.get("monitor", True)))
        tk.Checkbutton(win, text="Hear it through my speakers while it goes to Discord",
                       variable=echo, bg="#15181d", fg="#8b98a8", selectcolor="#0f1216",
                       activebackground="#15181d", activeforeground="#e6edf3",
                       font=("Segoe UI", 9), anchor="w"
                       ).grid(row=5, column=0, columnspan=2, sticky="w", pady=(4, 0))

        tk.Label(win, text="Mic out: CABLE Input (VB-Audio Virtual Cable)",
                 bg="#15181d", fg="#6f7c8c", font=("Segoe UI", 8),
                 wraplength=330, justify="left").grid(row=6, column=0, columnspan=2,
                                                      sticky="w", pady=(8, 0))

        def collect():
            self.cfg["voice_index"] = combo.current() if combo.current() >= 0 else 0
            self.cfg.pop("voice", None)
            self.cfg["rate"] = int(rate.get())
            self.cfg["volume"] = int(vol.get())
            self.cfg["monitor"] = bool(echo.get())
            self.cfg["monitor_vol"] = int(mvol.get())
            sel = mon.current()
            self.cfg["monitor_dev"] = None if sel <= 0 else choices[sel - 1][0]
            save_cfg(self.cfg)

        row = tk.Frame(win, bg="#15181d")
        row.grid(row=7, column=0, columnspan=2, sticky="e", pady=(12, 0))
        tk.Button(row, text="Test", relief="flat", padx=12, bg="#232a33", fg="#e6edf3",
                  command=lambda: (collect(), self.q.put("This is how I sound in Discord."))
                  ).pack(side="left", padx=6)
        tk.Button(row, text="Save", relief="flat", padx=12, bg="#3d7eff", fg="white",
                  command=lambda: (collect(), win.destroy())).pack(side="left")
        win.columnconfigure(1, weight=1)


def selftest():
    """Headless check of the frozen build; writes JSON because a --windowed exe
    has no console to print to."""
    res = {}
    try:
        play, rec = cable_devices()
        res.update(play_dev=play, rec_dev=rec, voices=list_voices())
        cfg = load_cfg()
        wav = os.path.join(APP_DIR, "selftest.wav")
        t0 = time.time()
        audio, sr = synthesize("Self test one two three.", cfg, wav)
        res["render_ms"] = int((time.time() - t0) * 1000)
        res.update(samples=int(audio.size), sample_rate=sr)

        captured = {}
        if play is not None and rec is not None:
            # Read an explicit zero-filled buffer instead of sd.rec(): sd.rec
            # preallocates with np.empty, so anything the stream never wrote
            # stays garbage and can come back as NaN, which looks like silence.
            total = int((audio.size / sr + 1.5) * 44100)

            def record():
                buf = np.zeros((total, 1), dtype="float32")
                got = 0
                try:
                    with sd.InputStream(samplerate=44100, channels=1, dtype="float32",
                                        device=rec) as stream:
                        while got < total:
                            chunk, _ = stream.read(min(4096, total - got))
                            n = chunk.shape[0]
                            buf[got:got + n] = chunk
                            got += n
                except Exception as e:
                    captured["error"] = "%s: %s" % (type(e).__name__, e)
                captured["d"] = buf
                captured["got"] = got

            th = threading.Thread(target=record)
            th.start()
            time.sleep(0.4)
            targets = [(play, 1.0)]
            mon = monitor_device({}, play)
            if mon is not None and mon != play:
                targets.append((mon, 1.0))
            res["monitor_dev"] = mon
            if mon is not None:
                try:
                    res["monitor_name"] = sd.query_devices(mon)["name"]
                except Exception:
                    pass
            errs = play_to_devices(audio, sr, targets)
            res["play_errors"] = errs
            th.join()
            d = np.nan_to_num(captured["d"].flatten())
            res["cable_peak"] = round(float(np.max(np.abs(d))), 4)
            res["captured_frames"] = captured.get("got", 0)
            if "error" in captured:
                res["capture_error"] = captured["error"]
        res["ok"] = res.get("cable_peak", 0) > 0.02
    except Exception as e:
        res["error"] = "%s: %s" % (type(e).__name__, e)
        res["ok"] = False
    try:
        with open(os.path.join(APP_DIR, "selftest.json"), "w", encoding="utf-8") as f:
            json.dump(res, f, indent=2)
    except Exception:
        pass
    return 0 if res.get("ok") else 1


def main():
    os.makedirs(APP_DIR, exist_ok=True)

    if "--selftest" in sys.argv:
        sys.exit(selftest())

    if "--install-driver" in sys.argv:
        ok = False
        try:
            ok = do_install()
        finally:
            try:
                with open(INSTALL_RESULT, "w", encoding="utf-8") as f:
                    json.dump({"ok": bool(ok), "when": time.time()}, f)
            except Exception:
                pass
        sys.exit(0 if ok else 1)

    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
