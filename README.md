# Discord Mic

Type it, and Discord hears it.

A small Windows app that turns typed text into a microphone in Discord. One window, no companion
apps, no second computer — the virtual cable it needs is bundled inside the app.

## How it works

A virtual cable is a pair of audio devices: whatever is played into its input comes out of its
output, and Discord records that output as a microphone.

```
you type  ->  Windows SAPI renders a WAV  ->  played to CABLE Input  ->  Discord reads CABLE Output
```

Rendering to a file first, instead of letting the speech engine talk to a device directly, is
deliberate: live SAPI output depends on an interactive audio session and fails with `0x80045063`
outside one, and it gives no control over which endpoint is used. Rendering then playing through
PortAudio works everywhere and leaves room for other speech engines later.

## Features

- **A text bar, not a console.** Type, press Enter, it is spoken. `Esc` clears the box; Up and Down
  walk back through the last 50 lines.
- **Voice, rate and volume.** Pick an installed Windows voice, set rate −10…10 and volume 0…100, with
  a Test button.
- **Hear it yourself too.** Optionally play each line to your speakers as well as the cable, on its
  own volume.
- **The driver comes with it.** VB-Cable is bundled; the first run offers to install it.
- **Frameless and always on top.** Drag it by its header; it remembers position and size.
- **Status you can act on.** The line under the box says whether the cable is ready, missing, or
  whether audio is going to your default device instead.

## First run

1. Start the app. If the virtual cable is missing, it asks once to install it (bundled, no download).
2. Approve the single admin prompt — installing an audio driver is the only step that needs it.
3. Discord → User Settings → Voice & Video → Input Device → **CABLE Output (VB-Audio Virtual Cable)**.
4. Type a line and press Enter.

The app is not code-signed, so SmartScreen may warn on first launch: **More info → Run anyway**.

## Requirements

- Windows 10 or 11, 64-bit
- Discord
- VB-Cable (bundled)
- Admin rights once, for the driver

## Building

```powershell
pip install pyinstaller comtypes sounddevice numpy
.\build.ps1
```

## Files

| Path | What it is |
| --- | --- |
| `discord_mic.py` | The whole app: window, speech rendering, playback, settings |
| `build.ps1` | PyInstaller build, bundles the VB-Cable installer |
| `docs/` | The project page served by GitHub Pages |

---

MIT-style freeware: do what you like with it.