# Notices and attribution

## LNXEmuVB6

LNXEmuVB6 is distributed under the MIT License (Copyright (c) 2026 EBArtSoft@).
See `LICENSE` for the full license text. Third-party components remain under
their respective licenses as listed below.

## Clean-room boot ROM replacement

`bios\own\lynxboot_clean.img` and `bios\own\lynxboot_clean.s` are an original
MIT-licensed implementation written for LNXEmuVB6 (Copyright (c) 2026
EBArtSoft@). The runtime copy is embedded in `modLnxBios.bas`. They contain no
Atari boot-ROM code, tables, palette or artwork. The implementation supplies
the standard cartridge block-select and frame-load entry points and uses the
published 51-byte public cartridge-decryption modulus (a required mathematical
constant). See `bios\own\LICENSE`. The GUI's **System > Use Embedded BIOS**
toggle can force this embedded image while ignoring all BIOS files.

## Handy - Atari Lynx emulator

LNXEmuVB6's 65C02 opcode table, Mikey, Suzy, cartridge and EEPROM models are
VB6 reimplementations of behaviour documented in the Handy source code.

```
Handy - An Atari Lynx Emulator
Copyright (c) 2004 K. Wilkins

This software is provided 'as-is', without any express or implied warranty.
In no event will the authors be held liable for any damages arising from the
use of this software.

Permission is granted to anyone to use this software for any purpose,
including commercial applications, and to alter it and redistribute it
freely, subject to the following restrictions:

1. The origin of this software must not be misrepresented; you must not
   claim that you wrote the original software. If you use this software
   in a product, an acknowledgment in the product documentation would be
   appreciated but is not required.

2. Altered source versions must be plainly marked as such, and must not
   be misrepresented as being the original software.

3. This notice may not be removed or altered from any source distribution.
```

Reference sources consulted: Handy 0.95 / libretro-handy core (`c65c02.h`,
`c6502mak.h`, `mikie.cpp`, `susie.cpp`, `cart.cpp`, `memmap.cpp`, `eeprom.cpp`,
`system.cpp`).

## RetroUI VB6 v2.0.0

LNXEmuVB6 includes the RetroUI VB6 v2.0.0 application shell (`modRetroUI.bas`)
and generated assets (`modUiIcons.bas`, `modUiFontHex.bas`, `RetroUI.icons`).
RetroUI is MIT licensed (Copyright (c) 2026 EBArtSoft). Its embedded 8x8
"Public Pixel" glyphs are by GGBotNet (CC0 1.0). See `RetroUI-VERSION.txt` for
the copied-file hashes.

## CZipFile.cls

The pure-VB6 ZIP reader is adapted from the GGEmuVB6 project (`CZipFile.cls`).
It is used only to extract cartridge entries in memory.

## Test assets (not part of the executable)

- **Klaus Dormann 6502/65C02 functional tests** - used as an external test
  asset under `tests\assets\`; not linked into the emulator.
- **Atari Lynx Hardware Tests** (`github.com/drhelius/lynx-tests`) - public
  hardware test ROMs used as external test assets.
- **Gearlynx** (`github.com/drhelius/Gearlynx`) - consulted as behavioural and
  hardware documentation, and for the small factual title-rotation/EEPROM
  reference list. Gearlynx is GPL-3.0; no Gearlynx source code is included in
  or linked into this project.

## Atari firmware and cartridges

This private development repository tracks local Atari BIOS dumps and
cartridge images under `bios\` and `roms\`. Those files are copyrighted, are
not covered by the project's MIT license, and must be excluded from public
distributions. The clean-room replacement under `bios\own\` is original
MIT-licensed code (Copyright (c) 2026 EBArtSoft@), contains no Atari ROM data,
and uses the published 51-byte public cartridge-decryption modulus required
for compatibility.
