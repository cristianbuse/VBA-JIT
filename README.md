# VBA-JIT

A single-module, pure-VBA runtime JIT compiler ([`src/LibNativeJIT.bas`](src/LibNativeJIT.bas)) that compiles live VBA procedures (`.bas`, `.cls`, and document modules) directly to native x64/x86 machine code inside your Office process.

- **Single drop-in file** — just import `src/LibNativeJIT.bas`. No external DLLs, COM add-ins, or build tools.
- **No code changes required** — compile your existing classes, standard modules, or entire project at runtime.
- **Zero trust settings needed** — does **not** require *"Trust access to the VBA project object model"*.
- **Safe fallback** — any procedure with an active breakpoint (`F9`), `Stop` statement, or unsupported construct stays safely on standard VBA without affecting the rest of your project.

> **Documentation:** See **[API.md](API.md)** for all methods, options, return types, and examples, and the **[Interactive Architecture Diagram](https://cristianbuse.github.io/VBA-JIT/architecture.html)** ([source](docs/architecture.html)) for a visual guide to the JIT compilation pipeline, Lazy/Eager dispatch, and W^X / VBE-Reset safety architecture.

---

## Platform Support

| Host | Status |
| :--- | :--- |
| **Windows 64-bit Office (x64)** | **Supported & tested** (Excel, Word & PowerPoint x64 live-verified across all 12 automated suites in both **Lazy** and **Eager** modes: sub-100 ms cold `CompileProject` lazy arming (`~31–90 ms`) and `~2.1 s` cold / `~1.35 s` warm single-pass self-hosted Eager compilation on a 15 MB / 85k-LOC workbook, `765/765` core Excel assertions + W^X/`__chkstk`/Reset/`F8`/Break-Mode audits + `10/10` cross-arch previews, `520` passing regression tests (`0` failures) including `39/39` crash-isolation, `36/36` `OANOCACHE=1` + `HeapWalk` zero-leak checks & `40/40` class-startup VTable checks, `59,095`-case operator/type/conversion matrix (**`0` diffs / `0` ULP** across Checked & Unchecked), `182`-case call-ABI matrix across Eager & Lazy (`0` diffs, `ABI_SENTINEL=OK:True`), `12/12` early-bound COM reference & `CompileOnDemand`/`BackgroundCompile` mode checks, `37`-group MS-VBAL & twinBASIC/RDCore edge-case differential suite (`0` diffs, including `116k+` Binary & Text `Like` patterns), `300`-proc adversarial fuzzer across Eager & Lazy (`0` diffs / `0` ref leaks), **91/91 real-world open-source VBA libraries** (`stdVBA`, `VBA-FastDictionary`, `VBA-FastJSON`, `VBA-ArrayTools`, `VBA-StringBuffer`, `VBA-KeyedCollection`, `VBSpeed-Shootout`, `ROneCOne`, `ReDim`, and 80+ `awesome-vba` repositories) with `0` diffs across Plain/Eager/Lazy, live Word/PowerPoint host smoke pass, and full production workbook parity across `30` sheets / `3,715,349` cells (`0` diffs, `40.8–42.0M` native hits) + all `57` ribbon controls in Baseline, Lazy & Eager (`0` failures)) |
| **Windows 32-bit Office (x86 / x32)** | **Supported & tested** (Excel, Word & PowerPoint x32 live-verified across all 12 automated suites in both **Lazy** and **Eager** modes: fast cold/warm `CompileProject` lazy arming (`~55–234 ms` cold / `3–4 ms` warm) and `~9.1–9.5 s` self-hosted single-pass eager compile on a 15 MB / 85k-LOC workbook, `747/747` core Excel assertions + W^X/`__chkstk`/Reset/`F8`/Break-Mode audits + `10/10` cross-arch `archX64` codegen previews, `501` passing regression tests (`0` failures) including `39/39` crash-isolation, `36/36` `SetOaNoCache` + `HeapWalk` zero-leak checks & `40/40` class-startup VTable checks, `50,827`-case operator matrix (`0` diffs / `0` ULP), `178`-case call-ABI matrix across Eager & Lazy (`0` diffs), `12/12` early-bound COM reference & `CompileOnDemand`/`BackgroundCompile` mode checks, `37`-group MS-VBAL edge-case suite (`0` diffs), `300`-proc adversarial fuzzer in Eager & Lazy (`0` diffs / `0` ref leaks), **91/91 real-world open-source VBA libraries** (`83` x32-compatible bit-exact PASS + `8` Win64-only skips, `VBSpeed-Shootout 194.6x`, `Battleship-OOP 68.6x`, `0` diffs), live Word/PowerPoint host smoke pass, and full production workbook parity across `30` sheets / `3,715,349` cells (`0` diffs, `42.1–43.7M` native hits) + all `57` ribbon controls in Baseline, Lazy & Eager (`0` failures)) |
| **macOS (`#If Mac`)** | Not supported — all API calls safely no-op and fall back to standard VBA. |

---

## Quick Start

1. Download [`src/LibNativeJIT.bas`](src/LibNativeJIT.bas) and import it into your VBA project (**File -> Import File...** in the VBA Editor).
2. Compile your whole project — or just the hot modules/classes you care about:

### Compile the Entire Project (Lazy by Default on Both x64 and x32)
```vb
' Arms the project in milliseconds (~50-100 ms even on 85k-LOC workbooks)
' and compiles each procedure on its first call (both x64 and x32):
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

- **Biggest speedups (5x – 200x+):** tight math/simulation loops (with 256-bit AVX general expression-tree auto-vectorization for `Double()` and `Single()` loops, 16-slot register promotion, 2-deep register stack, Granlund-Montgomery constant `\`/`Mod`, and self tail-recursion-to-loop elimination), typed 1D/2D/3D array, stencil `a(i +/- c)`, and hoisted 2D `Range.Value2` Variant-grid loops (with hoisted array descriptors and bounds-check elimination), dense integer `Select Case` jump tables, sorting, hashing, string/CSV parsing, UDT processing, and repeated Win32 `Declare` API calls.
- **Accelerated `Variant`, `String`, `Collection`, and `Dictionary` paths:** inline `{Integer, Long, Double}` Variant arithmetic/bitwise/comparisons, single-bitmask `VariantClear`/`VariantCopy`, inline 0-DLL-call `VarDefaultGet`, in-place `SysReAllocStringLen` string append & multi-part concat, 64B stack-allocated short `BSTR`s (`Trim$`/`UCase$`/`LCase$` ASCII fast paths), 16B SSE2 `BSTR` equality and 8-wide SSE2 `InStr` (binary + zero-alloc ASCII `vbTextCompare`), polymorphic `(pVTable, dispid)` late-bound inline caches, and direct `VBA.Collection` & `Scripting.Dictionary` VTable fast paths.
- **Modest speedups (~15% – 25%):** workloads dominated outside VBA bytecode — e.g., Excel's native worksheet recalculation engine or heavy external COM object-model chatter (`Range`, `Worksheet`).

---

## Compiler Architecture & Optimization Highlights

> **How it works (visual guide):** Open the **[Interactive Architecture Diagram](https://cristianbuse.github.io/VBA-JIT/architecture.html)** ([local HTML](docs/architecture.html)) for an interactive diagram of the 7-stage compilation pipeline, Lazy vs. Eager dispatch & Break-Mode safety, and W^X / SEH / VBE-Reset recovery.

`LibNativeJIT` is a full single-module P-Code-to-native optimizing JIT targeting both **x64** and **x86** with shared IR analysis and architecture-specific code generation:

- **Sub-100 ms Lazy On-Demand Compilation (x64 & x32):** Native W^X arming and dispatch kernels arm entire projects in milliseconds (`~31–47 ms` on x64 and `~55–207 ms` on x32 for an 85k-LOC / 163-component workbook; `~3–4 ms` warm) and compile each procedure on its first call, with live `ModuleCtx` global-table dereferencing across VBE7 reallocations and full optimization parity (cross-module leaf inlining and `ByRef` hoisting) in lazy mode.
- **Fast Single-Pass Eager Compilation & 5-Stage Win64 Self-Hosting:** Project-wide single-pass `.bas` indirect-call linking (`pProjSlots`), retained `ITypeLib` compilation, `O(N)` CFG/regalloc passes, and cross-module COM/host-singleton caches accelerate Eager `CompileProject` on both x64 and x32. On Win64, a strict-W^X 5-stage self-host bootstrap compiles `405` hot `LibNativeJIT` passes alongside `18` direct native `pLeafPage` memory/emitter micro-stubs (`423` native compiler procedures total) and `256 KB` arena blocks, cutting full Eager compilation of an 85k-LOC / 3,072-proc workbook from `~10.4 s` down to **`~2.6 s` cold / `~1.35 s` warm** (`0.44 ms/proc`) while restoring every self-hosted stub cleanly on VBE Reset.
- **256-Bit AVX / AVX2 / FMA3 Auto-Vectorization:** General expression-tree loop auto-vectorizer covering arbitrary `Double()` (4-wide, both **0-ULP Checked** and Unchecked) and `Single()` (8-wide) array loops, plus specialized AVX2 16-wide `Byte()` sums, SSE2 `Long()` reductions, hardware FMA3 `vfmadd231pd`/`vfmadd231ps` dot products, and automatic `VZEROUPPER` transitions.
- **Register Allocation, Stack & Strength Reduction:** 16-slot register promotion (`XMM12..XMM15` on x64 with full SEH `UNWIND_INFO`), promoted scalar return slots / `ByVal` parameters / `Me`, 2-deep volatile register evaluation stack (`NOS`), compile-time `Long` constant folding, Granlund-Montgomery signed constant `\` & `Mod` (eliminating `idiv`), immediate `Long` ALU & `cmp`+`jcc` / bit-test `(x And mask) = 0` branch fusion, exact IEEE power-of-2 float division to reciprocal multiplication, deferred floating-point infinity checks, self tail-recursion-to-loop elimination (TCO) for `.bas` and `.cls`, RIP-relative / arena FP constant pools, and `O(log N)` IR lookup / `O(N)` loop-depth analysis.
- **Array, Variant, String & COM Fast Paths:** Hoisted `SAFEARRAY` descriptors and bounds-check elimination (BCE) for 1D/2D/3D, local-array, stencil `a(i +/- c)`, and 2D `Range.Value2` Variant-grid (`0x200C`/`0x600C`) loops with out-of-line cold error stubs; inline `{Integer, Long, Double}` Variant arithmetic/bitwise/comparisons, single-bitmask `VariantClear`/`VariantCopy`, and 0-DLL-call `VarDefaultGet`; in-place `SysReAllocStringLen` append & multi-part concat, 64B stack-allocated short `BSTR`s (`Left$`/`Right$`/`Mid$`/`Chr$`/`CStr`/`Trim$`/`UCase$`/`LCase$` with ASCII fast paths), 16B SSE2 `BSTR` equality, and 8-wide SSE2 `InStr` (binary + zero-alloc ASCII `vbTextCompare`); polymorphic `(pVTable, dispid)` late-bound inline caches, direct `VBA.Collection` & `Scripting.Dictionary` VTable fast paths, and O(1) bounds-checked jump tables for dense integer `Select Case` blocks.
- **Compact Shared-Runtime Codegen (`-40%` Code Size):** Per-arena strict-W^X `RuntimeHelperPage` hosting **19 shared dual-arch native helpers** (Variant copy/assign/move/clear/arith/compare, BSTR copy/free/compare, IDispatch invoke, SAFEARRAY element boxing, Variant unboxing, literal BSTR boxing) with Win64 SEH `RUNTIME_FUNCTION` unwind tables, per-method x64 RIP-relative call pointer pools (`FF 15`), per-method shared cold error tail stubs, per-basic-block known-empty temp `Variant` elision, and statement-level fast local `Err.Number` dispatch (bypassing `ErrObject::Raise` roundtrips for `On Error Resume Next` / `On Error GoTo` guards that only inspect `Err.Number`).
- **Fail-Safe Verification & Host Protection:** Pre-publish CFG & codegen invariant validator (balanced eval stack, in-bounds jumps/fixups, verified managed-slot init/cleanup — safely falling back any failing procedure to plain VBA), strict W^X (`PAGE_EXECUTE_READ`) code pages, paired immutable-code / mutable-data callback pages, TEB thread-ID cross-thread callback refusal guard, per-frame `__chkstk` stack-overflow probes (`Err 28`), and `EbMode=2` Break-Mode / Debug safety across eager and lazy frames.

---

## Benchmark Highlights (64-Bit Excel on Windows x64)

| Workload | Standard VBA | `LibNativeJIT` | Speedup |
| :--- | ---: | ---: | ---: |
| Win32 `Declare` loop (`500,000` `MulDiv` calls) | `360.99 ms` | `1.441 ms` | **250.5x** |
| 1D `Byte()` sum (`200,000` bytes, AVX2) | `1.497 ms` | `0.009 ms` | **166.4x** |
| 2D matrix row-dot (`48 x 48` `Double`, SIMD) | `2.374 ms` | `0.042 ms` | **56.1x** |
| `.bas` 1D `Double()` dot product (`200,000` elems, AVX+FMA3) | `4.17 ms` | `0.082 ms` | **50.9x** |
| 1D `Double()` dot product (`200,000` elems, AVX+FMA3) | `3.32 ms` | `0.067 ms` | **49.2x** |
| 1D `Single()` dot product (`100,000` elems, 8-wide AVX) | `1.639 ms` | `0.034 ms` | **48.2x** |
| Cross-module leaf inline (`200,000` calls) | `39.29 ms` | `0.901 ms` | **43.6x** |
| Vector hypotenuse (`100,000` `Double`, 0-ULP Checked AVX) | `6.72 ms` | `0.164 ms` | **41.0x** |
| UTF-16 CSV lexer (`80,422` chars, fused `AscW(Mid$)`) | `7.49 ms` | `0.236 ms` | **31.8x** |
| 2D matrix multiply (`100 x 100` `Double`, checked) | `25.75 ms` | `0.863 ms` | **29.8x** |
| Mandelbrot `200 x 200 x 150` (checked / unchecked) | `81.22 ms` | `4.18 / 4.19 ms` | **19.5x / 19.4x** |
| Direct `.cls -> .bas` calls (`500,000` calls, inlined) | `19.87 ms` | `1.596 ms` | **12.4x** |
| Collatz `1..100,000` (`Long` branching loop) | `236.52 ms` | `21.55 ms` | **11.0x** |
| UDT particle physics (`50,000` UDTs, Friend JIT) | `4.91 ms` | `0.473 ms` | **10.4x** |
| ShellSort (`40,000` `Double`s in-place) | `50.41 ms` | `7.489 ms` | **6.7x** |
| Excel `Range.Value2` 2D grid (`20,000` mixed cells) | `2.22 ms` | `0.281 ms` | **7.9x** |
| Real-world OSS VBA (`stdVBA` `stdArray`/`stdLambda`/`stdEnumerator`, 64-bit) | `27.07 ms` | `6.46 ms` | **4.2x** |
| Real-world OSS VBA (`VBA-FastDictionary`, 64-bit) | `11.13 ms` | `2.90 ms` | **3.8x** |
| Real-world OSS VBA (`VBA-KeyedCollection`, 64-bit) | `12.06 ms` | `3.10 ms` | **3.9x** |
| Real-world OSS VBA (`VBA-FastJSON`, 64-bit) | `20.09 ms` | `6.75 ms` | **3.0x** |
| Real-world OSS VBA (`VBA-ArrayTools` / `stdRegex`, 64-bit) | `5.71 / 27.43 ms` | `2.81 / 17.22 ms` | **2.0x / 1.6x** |
| Recursive QuickSort (`50,000` `Double`s) | `26.95 ms` | `4.712 ms` | **5.7x** |

## Benchmark Highlights (32-Bit Excel on Windows x86)

| Workload | Standard VBA | `LibNativeJIT` | Speedup |
| :--- | ---: | ---: | ---: |
| Vector hypotenuse (`100,000` `Double`, 0-ULP Checked AVX) | `17.41 ms` | `0.232 ms` | **75.1x** |
| `.bas` 1D `Double()` dot product (`200,000` elems, SIMD) | `2.89 ms` | `0.051 ms` | **56.5x** |
| UTF-16 CSV lexer (`80,422` chars, fused `AscW(Mid$)`) | `13.53 ms` | `0.296 ms` | **45.7x** |
| 1D `Double()` dot product (`200,000` elems, 4-wide SIMD) | `2.57 ms` | `0.058 ms` | **44.3x** |
| Direct `.cls -> .bas` calls (`500,000` calls, inlined) | `28.71 ms` | `0.998 ms` | **28.8x** |
| 2D matrix multiply (`100 x 100` `Double`, checked) | `27.56 ms` | `1.182 ms` | **23.3x** |
| Mandelbrot `200 x 200 x 150` (unchecked / checked) | `77.96 ms` | `7.31 / 8.34 ms` | **10.7x / 9.3x** |
| Collatz `1..100,000` (`Long` branching loop) | `293.28 ms` | `35.12 ms` | **8.4x** |
| Excel `Range.Value2` 2D grid (`20,000` mixed cells) | `4.83 ms` | `0.637 ms` | **7.6x** |
| ShellSort (`40,000` `Double`s in-place) | `57.76 ms` | `9.88 ms` | **5.8x** |
| Recursive QuickSort (`50,000` `Double`s) | `29.63 ms` | `5.49 ms` | **5.4x** |
| UDT particle physics (`50,000` UDTs, Friend JIT) | `6.45 ms` | `1.30 ms` | **5.0x** |
| Win32 `Declare` loop (`500,000` `MulDiv` calls) | `10.54 ms` | `2.89 ms` | **3.6x** |

---

## Supported VBA Features

- **Data types:** `Byte`, `Integer`, `Long`, `LongLong`, `Single`, `Double`, `Currency`, `Date`, `Boolean`, `String`, `Variant`, `Object`, `Collection`, User-Defined Types (UDTs), `Enum`s, and 1D/2D/3D static & dynamic arrays (`ReDim`, `ReDim Preserve`, `Erase`, `LBound`, `UBound`).
- **Language & OOP:** `For`/`Next`, `For Each`, `Do`/`Loop`, `While`/`Wend`, `Select Case` (including O(1) bounds-checked jump tables for dense integer cases), `GoTo`, `With`, `On Error Resume Next` / `On Error GoTo`, `Err.Raise`, `Public`/`Private`/`Friend` procedures, `Property Get`/`Let`/`Set`, `Optional`, `ParamArray`, recursion, and `Class_Terminate`.
- **Intrinsics & interop:** String, math, date/time, financial, and classic File I/O intrinsics, COM/Office object calls (Excel, Word, PowerPoint, etc. — early- and late-bound with polymorphic `(pVTable, dispid)` inline caches, plus direct `VBA.Collection` & `Scripting.Dictionary` VTable dispatch), Win32 `Declare` calls (including ANSI string/UDT marshaling and `Err.LastDllError`), `VarPtr`/`StrPtr`/`ObjPtr`/`AddressOf`, and reset- & thread-safe native callbacks.
- **Debugging & safety:** Full VBA overflow/bounds/division-by-zero checks and per-frame `__chkstk` stack-overflow probes in default mode, pre-publish CFG & codegen invariant validation, per-project isolated arenas, `F8` Step-Into & Break-Mode (`EbMode=2`) safety, automatic restoration on VBE **End / Reset**, strict W^X (`PAGE_EXECUTE_READ`) code memory, paired immutable-code / mutable-data callback pages, and TEB thread-ID cross-thread callback refusal guards.

### Intentional Fallbacks (Stay on Standard VBA)
- Procedures containing an active `F9` debugger breakpoint or `Stop` statement (so debugging works normally).
- `Class_Initialize` constructors and `RaiseEvent` handlers with `ByRef` parameters (kept on VBE7 for exact COM construction/event semantics).
- Simple `Public` class field accessors (already native inside VBE7).
- Floating-point (`Single`/`Double`) methods on pre-SSE2 32-bit CPUs.

---

## Security & Enterprise AV Note

`LibNativeJIT` declares only **4 `kernel32` bootstrap APIs** (`VirtualAlloc`, `VirtualProtect`, `GetModuleHandleW`, `GetProcAddress` — zero `user32`, `oleaut32`, or `Rtl*` `Declare` statements) and routes all other Win32 & COM calls through a single strict-W^X (`PAGE_READWRITE` -> `PAGE_EXECUTE_READ`) 4 KB `FastCallPage` thunk reused cleanly across VBE resets. Like any runtime JIT compiler, it inspects in-process VBE7 structures and allocates executable memory, so strict corporate antivirus or EDR rules may still flag `kernel32` declarations or dynamic code execution in Office documents.

---

## Credits & License

- Developed with **Gemini Carbon & Neon** (Google Antigravity).
- Zero-trust `.bas` `ITypeLib` / `IVBEComponent` discovery technique inspired by [Greedquest/vbInvoke](https://github.com/Greedquest/vbInvoke).
- Variant/String fast paths, W^X paired callback page architecture, TEB thread-ID callback guard, and differential/heap-walk verification techniques inspired by [wqweto/VeryBasic](https://github.com/wqweto/VeryBasic).
- Licensed under the [MIT License](LICENSE).
