# LNXEmuVB6

**Pure VB6** emulator for the **Atari Lynx**.

LNXEmuVB6 emulates the Atari Lynx hardware in Visual Basic 6 and wraps it in a modern in-game shell. It includes a 65C02 CPU core, Mikey timers/IRQ/UART/display/audio, Suzy math and sprite hardware, cartridge EEPROM support, stereo audio output, save states and a remappable input system.

> **BIOS and game ROMs are not distributed publicly.** The Atari boot ROM (`bios\lynxboot.img`) and cartridge images in `roms\` are copyrighted and tracked only in this private repository; exclude them from public releases. Boot-ROM selection tries the official Atari dump first, then Orion, and finally falls back to the original MIT-licensed clean-room BIOS embedded in `modLnxBios.bas`.

## Screenshots

| California Games | RetroUI Menu |
|---|---|
| ![California Games](screen1.png) | ![RetroUI Menu](screen2.png) |

| Electrocop | Gauntlet - The Third Encounter |
|---|---|
| ![Electrocop](screen3.png) | ![Gauntlet - The Third Encounter](screen4.png) |

## Features

- **Atari Lynx hardware emulation**
  - 65C02 CPU with all 256 opcode slots, IRQ/NMI/BRK/RTI, BCD ADC/SBC and STP/WAI. Passes Klaus Dormann's 6502 functional test.
  - 64 KiB linear RAM with `$FFF9` overlay control, boot ROM at `$FE00`, and separate CPU-visible/DMA memory paths.
  - Mikey timers 0-7, linked timer chains, IRQ masking, UART transmit/receive with ComLynx loopback, display timing, palette, I/O ports and four-channel LFSR/integrator audio.
  - Suzy multiply/divide, packed/literal/absolute-literal sprite decoding, scaling, stretching, tilting, quadrants, superclip, collisions, all eight sprite types, SCB chaining and sprite-loop guard.
  - 160x102 4-bpp framebuffer capture with 12-bit palette expansion, automatic rotation (Auto/0/90/270 degrees), 32-bpp DIB presentation, bilinear filtering and configurable background color.
  - Standard 64-byte `LYNX` cartridge headers, raw headerless 128/256/512 KiB+ images, single-entry ZIP loading in memory, banked serial shift-register interface, AUDIN alternate banks, SRAM and EEPROM persistence.
  - 93C46/56/66/76/86 EEPROM support with save-file persistence (`saves\<game>.eep`).
  - Boot ROM selection: explicit Boot Image → official Atari dump → Orion → embedded MIT-licensed clean-room BIOS, plus a **System > Use Embedded BIOS** override.

- **RetroUI VB6 v2.0.0 in-game shell**
  - Seven-page 320x240 menu: Main, State, Video, Audio, Input, System and UI.
  - Fixed 60 Hz host tick with exact `16,000,000 / 60` guest cycles per frame and remainder carry.
  - Adapter-owned screen rotation: Auto, 0, 90 and 270 degrees.
  - Fullscreen, always-on-top, bilinear filter, background RGB controls, configurable HUD/OSD, notifications, mouse pointer auto-hide and window placement memory.
  - Copy Media Hash action: MD5 of the loaded, unzipped cartridge payload.
  - Remappable keyboard and gamepad bindings, system hotkeys and five save-state slots with quick save/load and auto-resume.
  - BMP screenshots and INI settings stored in `LNXEmuVB6.ini`.

- **Audio**
  - 44,100 Hz stereo 16-bit core ring and cycle-integrated box-filter mixer with fixed four-channel headroom.
  - `waveOut` streaming with an 8-block prebuffered queue, non-blocking mute, volume control, device error handling and offline WAV export.
  - Backlog trimming only after genuine host stalls, with a short fade into the new head to avoid splice clicks.

- **Input**
  - Rebindable keyboard controls for D-pad, A/B, Option 1/2 and Pause.
  - Optional first `winmm` gamepad, disabled by default and enabled from **System > Gamepad**.
  - Rotation-aware D-pad mapping.

- **Diagnostics**
  - Included headless executable for deterministic frames, screenshots, WAV export, scripted input, save-state split tests, CPU/EEPROM/UI tests and memory dumps.
  - Hardware regression checks for page-mode, timers, audio and UART suites.

## Requirements

- Windows with the Visual Basic 6 runtime (`msvbvm60.dll`) to run the included executable.
- Microsoft Visual Basic 6.0 (SP6) to build from source.
- No external boot ROM is required: the emulator prefers the official Atari dump at `bios\lynxboot.img` (MD5 `fcd403db69f54290b51035d82f835e7b`), then Orion at `bios\orion\orion-lynx-boot.img` (MD5 `62c2887f2b48ebe61a20f7001131bc4e`), then the embedded clean-room BIOS in `modLnxBios.bas` (source in `bios\own\`, MD5 `823a7d640c2297e4a3c24e5d2717301d`). See [Boot ROM Selection](#boot-rom-selection).
- Your own legally obtained cartridge images. The clean-room boot ROM in `bios\own\` and `modLnxBios.bas` is original MIT-licensed code, not an Atari BIOS.

Settings are stored in `LNXEmuVB6.ini` beside the executable. Save states, EEPROM saves and auto-resume data go to `saves\`; screenshots go to `screenshots\`.

## Running

```text
LNXEmuVB6.exe
LNXEmuVB6.exe "roms\game.zip"
LNXEmuVB6.exe "roms\game.lnx" /mute
LNXEmuVB6.exe "roms\game.bin" /noaudio
```

The first non-option argument is the cartridge path. Supported options:

- `/mute`: start muted.
- `/noaudio`: disable audio output.

Without a cartridge the window opens into the RetroUI menu. Use **Open Media** (default `F10`) or press `Esc` to open the menu; accepted cartridge formats include `.lnx`, `.o`, `.bin` and `.zip` (raw headerless images are supported directly).

The GUI's **System > Use Embedded BIOS** option forces the embedded clean-room image (default Off).

## Boot ROM Selection

No external BIOS file is required. In automatic mode the emulator checks candidates in this order:

1. Explicit **System > Boot Image** choice (or saved `BootImage` path / headless `/bios:` path)
2. Official Atari dump at `bios\lynxboot.img` — MD5 `fcd403db69f54290b51035d82f835e7b`, CRC32 `0D973C9D`
3. Orion replacement at `bios\lynxboot-orion.img` — MD5 `62c2887f2b48ebe61a20f7001131bc4e`, CRC32 `DD83AD59`
4. Embedded clean-room BIOS in `modLnxBios.bas` — MD5 `823a7d640c2297e4a3c24e5d2717301d`, CRC32 `E2D50A4D`

Automatic file candidates must be exactly 512 bytes and match their expected CRC32; missing or invalid candidates are skipped. The embedded clean image is compiled directly into `modLnxBios.bas` as a byte table and copied into `gBios` without runtime hex decoding or CRC validation.

### Use Embedded BIOS

**System > Use Embedded BIOS** is an `On`/`Off` toggle:

- Default: **Off**, persisted as `UseEmbeddedBios` in `LNXEmuVB6.ini`.
- **On:** ignores all BIOS files and any saved Boot Image path, and always uses the embedded clean-room BIOS from `modLnxBios.bas`.
- **Off:** restores the normal selection order above.
- Selecting a new **Boot Image** while the toggle is On loads the chosen file, automatically turns **Use Embedded BIOS** Off, and saves both settings.
- Toggling the option with a cartridge loaded reloads the selected BIOS and resets the current machine.
- Cancelling the Boot Image dialog or choosing an invalid file leaves the current mode unchanged.

The headless executable has no GUI toggle: when `/bios:` is omitted it uses the automatic file order (official → Orion → embedded); `/bios:"path"` forces a specific file.

The embedded clean-room replacement boots faster than the Atari boot ROM, so timing-dependent screen hashes differ. The default locked regression hashes use the Atari dump; pass `-CleanBaseline` when testing the clean BIOS image.

## Controls

### Keyboard

| Action | Default key |
|---|---|
| D-pad | Arrow keys (mapped to follow screen rotation) |
| Button A | `X` |
| Button B | `C` |
| Option 1 | `1` |
| Option 2 | `2` |
| Pause | `Return` |

All nine Lynx controls can be rebound on the **Input** page.

### Gamepad

Gamepad support is **off by default**. Enable it from **System > Gamepad**. The first `winmm` gamepad controls Player 1:

| Control | Default mapping |
|---|---|
| D-pad | POV hat / left stick / axes |
| Button A | Fire button 1 |
| Button B | Fire button 2 |
| Option 1 / Option 2 / Pause | Buttons 3 / 4 / 5 |

Gamepad bindings can also be reassigned on the **Input** page.

### Hotkeys

| Key | Action |
|---|---|
| `Esc` | Open/close the in-game menu (default, rebindable) |
| `F1` | Toggle info overlay |
| `F2` | Pause / resume |
| `F3` | Step one frame while paused |
| `F4` | Reset emulator |
| `F5` / `F6` | Quick save / load slot 1 |
| `F7` | Mute / unmute |
| `F8` / `F9` | Volume up / down |
| `F10` | Open Media |
| `F11` | Toggle fullscreen |
| `F12` | Save BMP screenshot |
| `Alt+Enter` | Fullscreen fallback (fixed) |
| `Alt+F4` | Exit (fixed) |

System hotkeys can be remapped on the **UI** page. `Alt+Enter` and `Alt+F4` remain fixed.

In-game menu keys: `Up`/`Down` move, `Left`/`Right` change values or tabs, `Return`/`Space` activate, `Tab`/`Shift+Tab` change page, `PgUp`/`PgDn`/`Home`/`End` scroll, and `Esc` goes back or closes the menu.

## RetroUI in-game menu

Press `Esc` during gameplay. The menu pauses emulation and dims a 320x240 snapshot of the current game frame.

| Page | Contents |
|---|---|
| Main | Resume, Reset, Open Media, Screenshot, Exit |
| State | Slot 1-5 selector, Save State, Load State |
| Video | Fullscreen, Always-on-Top, Bilinear Filter, Rotation (Auto / 0 / 90 / 270 degrees) |
| Audio | Sound/mute, Volume 0-100% (default 50%) |
| Input | D-pad x4, Button A, Button B, Option 1, Option 2, Pause, Reset Defaults |
| System | Gamepad, Pause On Focus Loss, Mouse Pointer, Copy Media Hash, Boot Image loader, Use Embedded BIOS (On/Off) |
| UI | Info Overlay, Overlay Mode, Overlay Corner, Notifications, Background RGB, remappable system hotkeys, Reset Hotkeys |

Fresh INI defaults: Gamepad Off, Use Embedded BIOS Off, Info Overlay Off, Overlay Mode Clear, Volume 50%. **Copy Media Hash** copies the MD5 of the loaded unzipped cartridge payload.

## Supported Cartridge Formats

- `.lnx` images with a standard 64-byte `LYNX` header.
- Raw headerless `.lnx`, `.o` and `.bin` images (the boot ROM decrypts commercial raw images).
- `.zip` archives containing a usable `.lnx`, `.bin` or `.rom` entry; cartridge payloads are extracted in memory.
- Raw images from 128/256/512 KiB and other supported bank geometries; small raw homebrew/prototype images are padded into a 64 KiB bank 0.
- EEPROM titles persist their data to `saves\<game>.eep`.
- Rotation defaults for raw rotated titles are built in; any title can be rotated manually from **Video > Rotation**.

## Save States and Settings

- Five save slots plus quick save/load slot 1 (`F5`/`F6`) and auto-resume on exit.
- Save states include CPU, RAM, scheduler, cartridge banks/shift state, Mikey, Suzy, EEPROM and the captured framebuffer.
- State files are versioned and tied to cartridge CRC; loading a state for a different cartridge is rejected.
- Settings, window placement, bindings, hotkeys and last media are stored in `LNXEmuVB6.ini`.

## Building from Source

Requirements: Microsoft Visual Basic 6.0 with Service Pack 6.

1. Open `LNXEmuVB6.vbp` in the Visual Basic 6 IDE.
2. Choose **File -> Make LNXEmuVB6.exe** and save the executable.
3. Place a supported Atari boot ROM at `bios\lynxboot.img` if desired; otherwise the emulator falls back to `bios\orion\orion-lynx-boot.img` and then the embedded `modLnxBios.bas` clean-room image. A specific image can be loaded from **System > Boot Image**; enabling **System > Use Embedded BIOS** forces the embedded clean image instead.
4. Supply your own cartridge images in `roms\` and launch the emulator.

To build the headless diagnostic executable, open `LNXEmuVB6_headless.vbp` and choose **File -> Make LNXEmuVB6_headless.exe**.

The projects contain all required modules and form resources. No additional components or references need to be added.

## Project Layout

| File(s) | Purpose |
|---|---|
| `LNXEmuVB6.vbp`, `LNXEmuVB6_headless.vbp` | Windowed emulator and headless diagnostic projects |
| `modLnxCpu.bas`, `modLnxCpuOps.bas` | 65C02 CPU core and generated opcode dispatch |
| `modLnxBus.bas`, `modLnxCart.bas` | Memory map, boot ROM, cartridge banks, headers, SRAM and rotation defaults |
| `modLnxMikey.bas`, `modLnxSuzy.bas` | Mikey timers/IRQ/UART/display/audio and Suzy math/sprite engine |
| `modLnxVideo.bas`, `modLnxAudio.bas`, `modLnxSound.bas` | Frame capture/rotation, stereo mixer and `waveOut` playback |
| `modLnxEeprom.bas`, `modLnxState.bas` | EEPROM persistence and versioned save states |
| `modLnxInput.bas` | Keyboard/gamepad mapping and rotation-aware D-pad |
| `modLnxEmu.bas`, `modLnxGlobals.bas`, `modLnxUtil.bas`, `modLnxPlatform.bas` | Machine lifecycle, cartridge loading, shared state, helpers and platform declarations |
| `modLnxBios.bas` | Embedded 512-byte clean-room boot ROM and automatic boot ROM fallback order |
| `modEmuAdapter.bas` | RetroUI emulator adapter: media, rotation, audio, state, menu items and media hash |
| `modRetroUI.bas`, `modUiIcons.bas`, `modUiFontHex.bas`, `RetroUI.icons` | RetroUI VB6 v2.0.0 shell, menu, input bindings, video presentation and generated assets |
| `frmMain.frm`, `frmMain.frx`, `modMain.bas` | Shell form resources and entry point |
| `modLnxTestMain.bas`, `modLnxUiHost.bas` | Headless diagnostic/test driver (not linked into the windowed build) |
| `CZipFile.cls` | Pure-VB6 ZIP reader |
| `bios\own\` | Original MIT-licensed clean-room boot ROM source, 512-byte image, license and WLA-DX build helper |
| `LICENSE` | MIT license, attribution and bundled UI version manifest |

## Tests and Diagnostics

The automated regression suite covers the 65C02 functional test, EEPROM protocol, keyboard mappings, RetroUI page snapshots, cartridge title frames, scripted input, save-state split runs, audio accounting/WAV output and the public hardware test suites.

Some checks require user-supplied files that are not part of this project:

- A supported Atari boot ROM at `bios\lynxboot.img` for the default locked cartridge/title, input, save-state and audio regression hashes.
- Cartridge images in `roms\` for the title, input, audio and cartridge-corpus checks.

Useful headless diagnostic modes:

```text
LNXEmuVB6_headless.exe /cart:"roms\game.zip" /bios:bios\lynxboot.img
    /frames:300 /ppm:frame.ppm /wav:audio.wav /out:status.txt

LNXEmuVB6_headless.exe /mode:cputest /bin:tests\assets\6502_functional_test.bin
LNXEmuVB6_headless.exe /mode:inputtest
LNXEmuVB6_headless.exe /mode:soundtest
LNXEmuVB6_headless.exe /mode:eetest
LNXEmuVB6_headless.exe /mode:uitest /ppm:tests\out\ui
LNXEmuVB6_headless.exe /mode:audiotest /cart:"roms\game.zip"
```

## Credits

- **EBArtSoft@** - project author and VB6 implementation.
- **RetroUI VB6** - MIT-licensed UI shell by EBArtSoft@ (v2.0.0).
- **OpenCode + DeepSeek V4.1 Flash 1214** - AI development assistant for implementation, refactoring, testing and documentation.
- **Handy** - Atari Lynx emulator by Keith Wilkins (zlib licence). CPU opcode table, Mikey, Suzy, cartridge and EEPROM behaviour are independently reimplemented in VB6 from the Handy/libretro-handy reference. See `NOTICE.md`.
- **Clean-room boot ROM** - original MIT-licensed 512-byte Atari Lynx boot ROM replacement written for this project (`bios\own\`, embedded at runtime in `modLnxBios.bas`). It implements the standard `$FE00` block-select and `$FE4A` frame-loader entry points without Atari boot code, tables, palette or artwork.
- **CZipFile.cls** - pure-VB6 ZIP reader adapted from the GGEmuVB6 project.
- **Klaus Dormann** - 6502/65C02 functional test suite (GPL; used as an external test asset only).
- **Atari Lynx Hardware Tests** by drhelius - public hardware test ROMs (used as external test assets only).
- **Gearlynx** by drhelius - used as a documentation/behavioural reference (GPL-3.0; no code copied into this project).

Atari Lynx and all game titles are trademarks of their respective owners. This is an independent preservation/development project and is not affiliated with or endorsed by Atari or any rights holder.

## License and Notices

LNXEmuVB6 is distributed under the **MIT License**. See [LICENSE](LICENSE) for the full license text.

Third-party components and attribution are documented in [NOTICE.md](NOTICE.md). RetroUI is distributed under the MIT licence; its embedded 8x8 "Public Pixel" font is by GGBotNet (CC0 1.0). See `RetroUI-VERSION.txt` for the bundled RetroUI file hashes. The bundled clean-room boot ROM is original MIT-licensed code (Copyright (c) 2026 EBArtSoft@); the image source is in `bios\own\` and the runtime copy is embedded in `modLnxBios.bas`.

Atari BIOS files and game ROMs remain the property of their respective copyright owners and must be excluded from public distributions. The bundled clean-room replacement contains no Atari boot-ROM data.

<br/>

> [!IMPORTANT]
> Distributed VB6 executables may appear as viruses; simply let your antivirus software remove them and compile the project you need from Visual Studio. Never trust a .EXE from an unknown source.
<br/>

> [!CAUTION]
> This project has not been tested over a sufficient period of time or number of game sessions to guarantee an authentic experience; nor was it designed for that purpose. It was created primarily for fun and quick, casual play. If, however, you notice an error, please report it.
<br/>

> [!NOTE]
> This is a fan/educational project, not an official release, and is not affiliated with or endorsed by real device rights holders. Enjoy.
