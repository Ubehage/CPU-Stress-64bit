# CPU-Stress-64bit (v1.5.5)

A small, **portable** CPU stress tool for 64-bit Windows and Linux, with full control over each logical processor.

It is [CPU-Stress](https://github.com/Ubehage/CPU-Stress) as native 64-bit programs, built with
[UBE-Basic](https://github.com/Ubehage/UBE-Basic). It works the same way and has the same version number.

---

## Screenshots

### Windows

![CPU-Stress-64bit on Windows](./screenshot-windows.png)

### Linux

![CPU-Stress-64bit on Linux](./screenshot-linux.png)

### The script editor

![The script editor with a 64-bit script](./screenshot-script.png)

---

## Features

- One stress process per logical processor: click a processor's bar to start or stop it.
- "Engage All Cores" and "Stop all stressers" for all of them at once.
- A load graph for each processor, which can be turned off.
- The window stays usable at 100% load.
- All stress processes end when the main window closes, or is killed.
- They stop when the PC goes to sleep, and go on when it wakes up.
- Your own stress code: write a small assembly script in the built-in editor and run it instead of the built-in code.
- **Portable:** one file per system, nothing to install.

On Linux the file must be allowed to run: `chmod +x CPU-Stress-64bit`.

---

## Scripts

The "Script..." button opens an editor for your own stress code: a short piece of x86-64 assembly that every stressed
processor runs in a loop. Scripts are plain text files (`.ucs`). Scripts made for the 32-bit CPU-Stress work here too.

Two rules keep a script from doing anything but load the CPU:

- **Registers and numbers only.** No memory access (`[...]`), no stack.
- **Straight on only.** No jumps, calls or interrupts. CPU-Stress adds the loop itself.

```
; Comments start with a semicolon.
ms 150                       ; how long one run lasts before CPU-Stress looks for a Stop (1 to 2000)

init:                        ; runs once: build your start values here
  mov rax, 0x3FF8000000000000  ; 1.5 as a 64-bit float
  movq xmm8, rax
  punpcklqdq xmm8, xmm8
  movapd xmm9, xmm8

loop:                        ; runs again and again
  mulpd xmm10, xmm8
  addpd xmm11, xmm9
```

- Registers:
  - `rax` `rcx` `rdx` `rbx` `rsi` `rdi` `r8`-`r15`, and their 32-bit halves `eax` ... `edi`, `r8d`-`r15d`
  - `xmm0`-`xmm15`, `ymm0`-`ymm15`, `st0`-`st7`
  - `cl` as a shift count
- Numbers are decimal, or hexadecimal with `0x`.
- Instructions: the register forms of the integer, bit-manipulation, x87, SSE to SSE4.2, AES, AVX, AVX2 and FMA
  instructions. The editor tells you when it does not know an instruction or refuses one (for example `div`, which would
  stop the program on a division by zero), and when your CPU lacks what the script needs.
- "Check" looks for errors, "Use this script" runs it on all processors, "Use built-in" goes back to the built-in stress
  code. A high `ms` value makes Stop slower, because a processor cannot stop in the middle of a run.
- A script that ends up with zeros, infinities or NaN in its registers makes the CPU work less: give each register a
  sensible start value in the `init` section.
- **A different script per processor:** right-click a processor's bar and choose "Built-in", one of the loaded scripts or
  "Open script...". Bars that run a script get a small blue "S". Up to 16 scripts can be loaded at the same time.

---

## Safety notice

- This program makes the CPU work as hard as it can, for as long as you let it.
- Long use can cause thermal throttling, instability or hardware damage. Use it at your own risk.
- Best used on test machines, in virtual machines, or on a PC whose temperatures you watch.

---

## Windows and Linux

| | Windows | Linux |
|---|---|---|
| Needs | 64-bit Windows | 64-bit Linux with X11 (or XWayland) and glibc 2.34 or newer |
| Tested on | Windows 10 | Linux Mint (Cinnamon) |

On Windows it shares its settings (window position and size, options) with the 32-bit CPU-Stress. Both can run at the same time.

---

## Changes

(1.5.5):
- First 64-bit version: the same program as CPU-Stress 1.5.5, for Windows and Linux.
- Scripts can use the 64-bit registers, `r8`-`r15`, `xmm8`-`xmm15` and `ymm8`-`ymm15`.

---

## License

[MIT License](LICENSE)  
Copyright © Ubehage

---

## Credits

Created by Ubehage  
[GitHub Profile](https://github.com/Ubehage)
