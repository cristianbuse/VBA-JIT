# VBA-JIT

A single-module, pure-VBA runtime JIT compiler ([`src/LibNativeJIT.bas`](src/LibNativeJIT.bas)) that compiles live VBA procedures (`.bas`, `.cls`, and document modules) directly to native x64/x86 machine code inside your Office process.

- **Single drop-in file** — just import `src/LibNativeJIT.bas`. No external DLLs, COM add-ins, or build tools.
- **No code changes required** — compile your existing classes, standard modules, or entire project at runtime.
- **Zero trust settings needed** — does **not** require *"Trust access to the VBA project object model"*.
- **Safe fallback** — any procedure with an active breakpoint (`F9`), `Stop` statement, or unsupported construct stays safely on standard VBA without affecting the rest of your project.

> **API Reference:** See **[API.md](API.md)** for all methods, options, return types, and examples.

---

## Platform Support

| Host | Status |
| :--- | :--- |
| **Windows 64-bit Office (x64)** | **Supported & tested** (Excel, Word & PowerPoint x64 live-verified: `730/730` Excel assertions, zero-leak 5-cycle VBE Reset & `F8` Step-Into safety, live Word/PowerPoint host-OM + multi-suite parity & zero-leak Reset checks, and large production workbook parity across 29 sheets / `666,316` non-empty cells bit-for-bit exact) |
| **Windows 32-bit Office (x86 / x32)** | **Supported & tested** (Excel, Word & PowerPoint x32 live-verified: `701/701` Excel assertions, zero-leak VBE Reset & `F8` Step-Into safety, live Word/PowerPoint host smoke pass, and 85k-line production workbook parity at `98.17%` compile coverage) |
| **macOS (`#If Mac`)** | Not supported — all API calls safely no-op and fall back to standard VBA. |

---

## Quick Start

1. Download [`src/LibNativeJIT.bas`](src/LibNativeJIT.bas) and import it into your VBA project (**File -> Import File...** in the VBA Editor).
2. Compile your whole project — or just the hot modules/classes you care about:

### Compile the Entire Project (Lazy by Default on x64, Eager on x32)
```vb
' On x64, arms the project in milliseconds and compiles each procedure on first call
' (on x32, compiles all eligible procedures eagerly upfront):
LibNativeJIT.CompileProject

' Restore everything back to standard VBA at any time:
LibNativeJIT.UncompileProject
```

### Compile a Specific Class or Standard `.bas` Module
```vb
' Compile a class (patches the shared VTable for all current and future instances)
Dim calc As New FastMath
LibNativeJIT.Compile calc

' Or compile a class by name before instantiating it
LibNativeJIT.CompileClass "FastMath"

' Compile a standard .bas module (Public and Private procedures)
LibNativeJIT.CompileModule "MatrixOps"

' Optional: opt into unchecked math for extra speed on verified numeric loops
LibNativeJIT.Compile calc, uncheckedMath:=True
```

### Check What Compiled
```vb
' Print a summary of compiled vs. fallback procedures across the project
Debug.Print LibNativeJIT.AuditProject()

' Or inspect a single class/module in detail
Dim rep As JITClassReport
rep = LibNativeJIT.CompileEx(New FastMath)
Debug.Print rep.compiledCount & " / " & rep.totalMethods & " compiled"
```

For full details on all 29 public methods & properties, `JITClassReport`, native Win32 callbacks, and diagnostics, see **[API.md](API.md)**.

---

## When Does It Help?

`LibNativeJIT` removes the VBE7 P-Code interpreter overhead and auto-vectorizes hot numeric loops (using SSE2, AVX, AVX2, and FMA3 when available on your CPU).

- **Biggest speedups (5x – 200x+):** tight math/simulation loops, typed 1D/2D/3D array and matrix operations, sorting, hashing, string/CSV parsing, UDT processing, and repeated Win32 `Declare` API calls.
- **Modest speedups (~15% – 25%):** workloads where most wall-clock time is spent outside VBA bytecode — e.g., Excel's native worksheet recalculation engine, frequent COM calls (`Range`, `Worksheet`), or heavy `Variant`/`String` allocation churn.

---

## Benchmark Highlights (64-Bit Excel on Windows x64)

| Workload | Standard VBA | `LibNativeJIT` | Speedup |
| :--- | ---: | ---: | ---: |
| Win32 `Declare` loop (`500,000` `MulDiv` calls) | `364.2 ms` | `1.48 ms` | **246x** |
| 1D `Byte()` sum (`200,000` bytes, AVX2) | `1.46 ms` | `0.008 ms` | **192x** |
| 1D `Double()` dot product (`200,000` elems, AVX+FMA3) | `3.78 ms` | `0.085 ms` | **44x** |
| UTF-16 CSV lexer (`80,422` chars, fused `AscW(Mid$)`) | `7.41 ms` | `0.25 ms` | **30x** |
| 2D matrix multiply (`100 x 100` `Double`, checked) | `26.24 ms` | `0.93 ms` | **28x** |
| Mandelbrot `200 x 200 x 150` (unchecked / checked) | `88.63 ms` | `4.33 / 6.11 ms` | **20.5x / 14.5x** |
| Direct `.cls -> .bas` calls (`500,000` calls, inlined) | `20.51 ms` | `1.71 ms` | **12x** |
| Vector hypotenuse (`100,000` `Double`, inline SSE2 `Sqr`) | `6.26 ms` | `0.66 ms` | **9.5x** |
| Excel `Range.Value2` 2D grid (`20,000` mixed cells) | `3.14 ms` | `0.39 ms` | **8.0x** |
| ShellSort (`40,000` `Double`s in-place) | `53.88 ms` | `7.45 ms` | **7.2x** |
| Recursive QuickSort (`50,000` `Double`s) | `27.54 ms` | `5.22 ms` | **5.3x** |

## Benchmark Highlights (32-Bit Excel on Windows x86)

| Workload | Standard VBA | `LibNativeJIT` | Speedup |
| :--- | ---: | ---: | ---: |
| 1D `Double()` dot product (`200,000` elems, 4-wide SIMD) | `2.45 ms` | `0.052 ms` | **47.0x** |
| UTF-16 CSV lexer (`80,422` chars, fused `AscW(Mid$)`) | `13.00 ms` | `0.305 ms` | **42.6x** |
| `.bas` 1D `Double()` dot product (`200,000` elems, SIMD) | `2.28 ms` | `0.059 ms` | **39.0x** |
| Direct `.cls -> .bas` calls (`500,000` calls, inlined) | `25.32 ms` | `0.845 ms` | **29.9x** |
| 2D matrix multiply (`100 x 100` `Double`, checked) | `24.00 ms` | `1.102 ms` | **21.8x** |
| Vector hypotenuse (`100,000` `Double`, inline SSE2 `Sqr`) | `17.85 ms` | `1.382 ms` | **12.9x** |
| Mandelbrot `200 x 200 x 150` (unchecked / checked) | `93.86 ms` | `8.13 / 9.15 ms` | **11.5x / 10.3x** |
| UDT particle physics (`50,000` UDTs, Friend JIT) | `6.40 ms` | `0.736 ms` | **8.7x** |
| Collatz `1..100,000` (`Long` branching loop) | `286.71 ms` | `33.27 ms` | **8.6x** |
| Excel `Range.Value2` 2D grid (`20,000` mixed cells) | `5.04 ms` | `0.797 ms` | **6.3x** |
| ShellSort (`40,000` `Double`s in-place) | `48.39 ms` | `8.94 ms` | **5.4x** |
| Recursive QuickSort (`50,000` `Double`s) | `28.70 ms` | `5.68 ms` | **5.1x** |
| Win32 `Declare` loop (`500,000` `MulDiv` calls) | `11.07 ms` | `2.95 ms` | **3.8x** |

---

## Supported VBA Features

- **Data types:** `Byte`, `Integer`, `Long`, `LongLong`, `Single`, `Double`, `Currency`, `Date`, `Boolean`, `String`, `Variant`, `Object`, `Collection`, User-Defined Types (UDTs), `Enum`s, and 1D/2D/3D static & dynamic arrays (`ReDim`, `ReDim Preserve`, `Erase`, `LBound`, `UBound`).
- **Language & OOP:** `For`/`Next`, `For Each`, `Do`/`Loop`, `While`/`Wend`, `Select Case`, `GoTo`, `With`, `On Error Resume Next` / `On Error GoTo`, `Err.Raise`, `Public`/`Private`/`Friend` procedures, `Property Get`/`Let`/`Set`, `Optional`, `ParamArray`, recursion, `Class_Initialize`, and `Class_Terminate`.
- **Intrinsics & interop:** String, math, date/time, financial, and classic File I/O intrinsics, COM/Office object calls (Excel, Word, PowerPoint, etc. — early- and late-bound), Win32 `Declare` calls (including ANSI string/UDT marshaling and `Err.LastDllError`), `VarPtr`/`StrPtr`/`ObjPtr`/`AddressOf`, and VBE-reset-safe native callbacks.
- **Debugging & safety:** Full VBA overflow/bounds/division-by-zero checks in default mode, `F8` Step-Into safety, automatic restoration on VBE **End / Reset**, and strict W^X (`PAGE_EXECUTE_READ`) code memory.

### Intentional Fallbacks (Stay on Standard VBA)
- Procedures containing an active `F9` debugger breakpoint or `Stop` statement (so debugging works normally).
- Simple `Public` class field accessors (already native inside VBE7).
- Floating-point (`Single`/`Double`) methods on pre-SSE2 32-bit CPUs.

---

## Security & Enterprise AV Note

`LibNativeJIT` declares only **4 `kernel32` bootstrap APIs** (`VirtualAlloc`, `VirtualProtect`, `GetModuleHandleW`, `GetProcAddress` — zero `user32`, `oleaut32`, or `Rtl*` `Declare` statements) and routes all other Win32 & COM calls through a single strict-W^X (`PAGE_READWRITE` -> `PAGE_EXECUTE_READ`) 4 KB `FastCallPage` thunk reused cleanly across VBE resets. Like any runtime JIT compiler, it inspects in-process VBE7 structures and allocates executable memory, so strict corporate antivirus or EDR rules may still flag `kernel32` declarations or dynamic code execution in Office documents.

---

## Credits & License

- Developed with **Gemini Carbon & Neon** (Google Antigravity).
- Zero-trust `.bas` `ITypeLib` / `IVBEComponent` discovery technique inspired by [Greedquest/vbInvoke](https://github.com/Greedquest/vbInvoke).
- Licensed under the [MIT License](LICENSE).
