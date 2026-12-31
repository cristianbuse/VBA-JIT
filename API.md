# LibNativeJIT API Reference

Complete reference for all public procedures, properties, types, and enums in [`src/LibNativeJIT.bas`](src/LibNativeJIT.bas).

> **Platform & Bootstrap Note:** Windows **64-bit Office (x64)** and **32-bit Office (x86 / x32)** are both live-tested and supported across **Excel, Word, and PowerPoint**. `LibNativeJIT` uses only **4 `kernel32` bootstrap `Declare` statements** (`VirtualAlloc`, `VirtualProtect`, `GetModuleHandleW`, `GetProcAddress`) and dispatches all remaining Win32, COM, anchor-window, and batched W^X publish/patch operations through a single persistent strict-W^X 4 KB `FastCallPage` thunk (with zero leaked pages across VBE End/Reset). On macOS (`#If Mac`), all methods safely no-op.

---

## Contents

- [Project-Wide Compilation](#project-wide-compilation)
- [Class Compilation (By Instance)](#class-compilation-by-instance)
- [Class Compilation (By Name)](#class-compilation-by-name)
- [Standard `.bas` Module Compilation](#standard-bas-module-compilation)
- [Reset-Safe Native Callbacks](#reset-safe-native-callbacks)
- [Profiling, Inspection & Diagnostics](#profiling-inspection--diagnostics)
- [Public Types & Enums](#public-types--enums)

---

## Project-Wide Compilation

### `CompileProject`
```vb
Public Function CompileProject( _
    Optional ByVal uncheckedMath As Boolean = False, _
    Optional ByVal contextObject As Object = Nothing, _
    Optional ByVal excludeModulesCsv As String = "", _
    Optional ByVal includeDocuments As Boolean = True, _
    Optional ByVal includeClasses As Boolean = True, _
    Optional ByVal lazy As Boolean = True) As Long
```
Compiles (or lazily arms) all eligible modules and classes in the VBA project. Each VBA project maintains its own isolated JIT arena, and Office document modules (`ThisWorkbook`, individual sheets, `ThisDocument`, etc.) are compiled and cached independently by name.

| Parameter | Default | Description |
| :--- | :--- | :--- |
| `uncheckedMath` | `False` | When `False`, preserves standard VBA overflow/bounds/division-by-zero checks. Set `True` for wrapping integer math and unchecked floating-point loops. |
| `contextObject` | `Nothing` | Optional object belonging to the target VBA project (useful when compiling from an add-in into another workbook/document/presentation). Defaults to `Nothing`, which auto-discovers the host VBA project across Excel, Word, and PowerPoint. |
| `excludeModulesCsv` | `""` | Comma-separated list of module or class names to skip (case-insensitive), e.g. `"LegacyMod,DebugHelper"`. `LibNativeJIT` always skips itself automatically. |
| `includeDocuments` | `True` | Include Office document modules (`ThisWorkbook`, worksheet modules, `ThisDocument`, etc.). |
| `includeClasses` | `True` | Include `.cls` class modules and UserForms. |
| `lazy` | `True` | When `True`, arms procedures in milliseconds (`~31–100 ms` even on 85k-LOC workbooks) and compiles each procedure on its first call on **both x64 and x32**; set `False` to run fast single-pass eager compilation upfront (`~2.6 s` cold / `~1.35 s` warm on x64 for an 85k-LOC / 3,072-proc workbook). |

**Returns:** Total number of procedures compiled (or armed when `lazy:=True`).

```vb
' Fast lazy startup across the whole workbook, skipping one module:
Dim armed As Long
armed = LibNativeJIT.CompileProject(excludeModulesCsv:="LegacyTools")
```

---

### `UncompileProject`
```vb
Public Function UncompileProject() As Long
```
Restores all JIT-compiled or lazily armed `.bas` modules, `.cls` classes, and document modules back to standard VBE7 execution and clears internal caches.

**Returns:** Number of procedures restored.

---

### `AuditProject`
```vb
Public Function AuditProject( _
    Optional ByVal contextObject As Object = Nothing, _
    Optional ByVal includeClasses As Boolean = True, _
    Optional ByVal includeDocuments As Boolean = False, _
    Optional ByVal forceCompileLazy As Boolean = False, _
    Optional ByVal includeAddresses As Boolean = False) As String
```
Returns a human-readable diagnostic report listing compiled procedures, fallback reasons, and native hit counts across the project.

| Parameter | Default | Description |
| :--- | :--- | :--- |
| `contextObject` | `Nothing` | Optional target project object. |
| `includeClasses` | `True` | Include class modules in the report. |
| `includeDocuments` | `False` | Include document modules (`ThisWorkbook`, sheets, `ThisDocument`, etc.). |
| `forceCompileLazy` | `False` | If `True`, forces any still-armed lazy procedures to compile immediately (preserving the project's `uncheckedMath` setting) so you can see their compile status or fallback reason. |
| `includeAddresses` | `False` | If `True`, appends `ADDR|<Mod.Proc>|<startHex>|<endHex>|<vbeGateHex>` lines for native crash-symbol resolution. |

```vb
Debug.Print LibNativeJIT.AuditProject(forceCompileLazy:=True)
```

---

## Class Compilation (By Instance)

### `Compile`
```vb
Public Function Compile( _
    ByVal instance As Object, _
    Optional ByVal uncheckedMath As Boolean = False) As Long
```
JIT-compiles all eligible methods of `instance`'s class and patches its shared COM VTable (affecting all current and future instances of that class).

**Returns:** Number of methods compiled.

```vb
Dim math As New MyMath
Dim n As Long
n = LibNativeJIT.Compile(math)
```

---

### `CompileEx`
```vb
Public Function CompileEx( _
    ByVal instance As Object, _
    Optional ByVal uncheckedMath As Boolean = False) As JITClassReport
```
Same as `Compile`, but returns a detailed [`JITClassReport`](#jitclassreport) with per-method status, code sizes, and fallback reasons.

```vb
Dim rep As JITClassReport
rep = LibNativeJIT.CompileEx(New MyMath)
Dim i As Long
For i = 0 To rep.totalMethods - 1
    Debug.Print rep.methods(i).methodName, rep.methods(i).statusText
Next i
```

---

### `Uncompile`
```vb
Public Function Uncompile(ByVal instance As Object) As Long
```
Restores all patched VTable slots of `instance`'s class back to their original VBE7 stubs.

**Returns:** Number of methods restored.

---

### `IsCompiled`
```vb
Public Function IsCompiled( _
    ByVal instance As Object, _
    Optional ByVal methodName As String = "") As Boolean
```
Checks whether `instance`'s class has compiled methods. If `methodName` is provided, checks that specific method; otherwise returns `True` if at least one method on the class is compiled.

---

## Class Compilation (By Name)

Use these when you want to compile or restore a class by name without creating an instance first.

### `CompileClass`
```vb
Public Function CompileClass( _
    ByVal className As String, _
    Optional ByVal uncheckedMath As Boolean = False, _
    Optional ByVal contextObject As Object = Nothing) As Long
```
Compiles all eligible methods of the named class module. **Returns:** Number of methods compiled.

---

### `CompileClassEx`
```vb
Public Function CompileClassEx( _
    ByVal className As String, _
    Optional ByVal uncheckedMath As Boolean = False, _
    Optional ByVal contextObject As Object = Nothing) As JITClassReport
```
Same as `CompileClass`, returning a full [`JITClassReport`](#jitclassreport).

---

### `UncompileClass`
```vb
Public Function UncompileClass( _
    ByVal className As String, _
    Optional ByVal contextObject As Object = Nothing) As Long
```
Restores the named class back to standard VBE7 execution. **Returns:** Number of methods restored.

---

### `IsClassCompiled`
```vb
Public Function IsClassCompiled( _
    ByVal className As String, _
    Optional ByVal methodName As String = "", _
    Optional ByVal contextObject As Object = Nothing) As Boolean
```
Returns `True` if the named class (or specific `methodName`) is currently JIT-compiled.

---

## Standard `.bas` Module Compilation

### `CompileModule`
```vb
Public Function CompileModule( _
    ByVal moduleName As String, _
    Optional ByVal uncheckedMath As Boolean = False, _
    Optional ByVal contextObject As Object = Nothing) As Long
```
Compiles all eligible `Public` and `Private` procedures in a standard `.bas` module. **Returns:** Number of procedures compiled.

```vb
LibNativeJIT.CompileModule "FastOps"
```

---

### `CompileModuleEx`
```vb
Public Function CompileModuleEx( _
    ByVal moduleName As String, _
    Optional ByVal uncheckedMath As Boolean = False, _
    Optional ByVal contextObject As Object = Nothing) As JITClassReport
```
Same as `CompileModule`, returning a full [`JITClassReport`](#jitclassreport).

---

### `UncompileModule`
```vb
Public Function UncompileModule(ByVal moduleName As String) As Long
```
Restores all compiled procedures in the named `.bas` module back to standard VBE7 execution. **Returns:** Number of procedures restored.

---

### `IsModuleCompiled`
```vb
Public Function IsModuleCompiled( _
    ByVal moduleName As String, _
    Optional ByVal procName As String = "") As Boolean
```
Returns `True` if the named `.bas` module (or specific `procName`) is currently JIT-compiled.

---

## Reset-Safe Native Callbacks

Create native function pointers suitable for Win32 APIs (such as `EnumWindows`, `SetTimer`, `qsort`, or subclassing) with built-in host protection:

- **VBE Reset/End safety:** checks `EbMode` on entry and returns `defaultReturnOnReset` instead of crashing the Office host after the VBA project resets.
- **Cross-thread refusal guard:** compares the calling thread ID directly from the TEB (`gs:[0x48]` on x64, `fs:[0x24]` on x86) against the VBA STA thread ID; calls arriving from background worker threads immediately return `defaultReturnOnReset` without entering VBA/JIT code.
- **Paired W^X pages & dynamic growth:** allocates paired 4 KB immutable `PAGE_EXECUTE_READ` entry-stub pages and 4 KB `PAGE_READWRITE` control-block data pages (growing dynamically across pages with zero per-callback `VirtualProtect` churn), holding a COM reference on every bound class instance until `FreeCallback` is called.

### `CreateCallback`
```vb
Public Function CreateCallback( _
    ByVal instance As Object, _
    ByVal methodName As String, _
    Optional ByVal defaultReturnOnReset As LongPtr = 0, _
    Optional ByVal cdeclX86 As Boolean = False) As LongPtr
```
Creates a native callback thunk bound to a compiled class method on `instance`.

| Parameter | Default | Description |
| :--- | :--- | :--- |
| `instance` | *(required)* | Object instance whose method will receive the callback. |
| `methodName` | *(required)* | Name of the compiled method on `instance`. |
| `defaultReturnOnReset` | `0` | Value returned automatically if the callback fires after a VBE Reset/End. |
| `cdeclX86` | `False` | On 32-bit x86, set `True` for `cdecl` callers (such as CRT `qsort`); default is `stdcall`. |

**Returns:** Native function pointer (`LongPtr`), or `0` on failure.

---

### `CreateModuleCallback`
```vb
Public Function CreateModuleCallback( _
    ByVal moduleName As String, _
    ByVal procName As String, _
    Optional ByVal defaultReturnOnReset As LongPtr = 0, _
    Optional ByVal cdeclX86 As Boolean = False, _
    Optional ByVal contextObject As Object = Nothing) As LongPtr
```
Creates a reset-safe native callback pointer for a compiled `.bas` procedure (works for both `Public` and `Private` procedures).

**Returns:** Native function pointer (`LongPtr`), or `0` on failure.

---

### `FreeCallback`
```vb
Public Function FreeCallback(ByVal pCallback As LongPtr) As Boolean
```
Disarms and frees a callback thunk previously returned by `CreateCallback` or `CreateModuleCallback`. **Returns:** `True` if freed.

---

## Profiling, Inspection & Diagnostics

### `GetHitCount` / `ResetHitCounts`
```vb
Public Function GetHitCount( _
    ByVal moduleOrClassName As String, _
    Optional ByVal methodName As String = "") As Long

Public Sub ResetHitCounts()
```
`GetHitCount` returns how many times a compiled procedure (or all procedures in a module/class when `methodName = ""`) has executed natively. Useful for confirming that a hot function is actually running native code rather than falling back to VBE7. `ResetHitCounts` zeroes all counters.

---

### `DisassembleIR` / `DisassembleModuleIR`
```vb
Public Function DisassembleIR( _
    ByVal instance As Object, _
    Optional ByVal methodName As String = "") As String

Public Function DisassembleModuleIR( _
    ByVal moduleName As String, _
    Optional ByVal procName As String = "", _
    Optional ByVal contextObject As Object = Nothing) As String
```
Returns a readable listing of the decoded intermediate representation (IR) for a class or `.bas` module (or a single method/procedure when specified). Works even if the module has not been compiled yet.

---

### `CompilePreviewBytes` / `CompileModulePreviewBytes`
```vb
Public Function CompilePreviewBytes( _
    ByVal instance As Object, _
    ByVal methodName As String, _
    ByVal targetArch As JITArch, _
    Optional ByVal uncheckedMath As Boolean = False, _
    Optional ByVal matchOVft As Long = 0) As Byte()

Public Function CompileModulePreviewBytes( _
    ByVal moduleName As String, _
    ByVal procName As String, _
    ByVal targetArch As JITArch, _
    Optional ByVal uncheckedMath As Boolean = False, _
    Optional ByVal contextObject As Object = Nothing) As Byte()
```
Generates raw x64 or x86 machine-code bytes for a method/procedure **without** patching any live VTable or stub (and works even on modules that have not been compiled yet). Handy for inspecting emitted machine code or cross-checking x86/x64 output from either host architecture.

---

### `Version` & `LastCompileError`
```vb
Public Function Version() As String
Public Property Get LastCompileError() As String
```
- `Version()` returns the `LibNativeJIT` version string (e.g. `"LibNativeJIT 2.0 (2026-12-28)"`).
- `LastCompileError` returns the most recent compile error or fallback diagnostic message (empty string if none).

---

### CPU Feature Queries
```vb
Public Function HostSupportsAvx() As Boolean
Public Function HostSupportsAvx2() As Boolean
Public Function HostSupportsFma3() As Boolean
```
Reports whether the current CPU + OS combination supports AVX, AVX2, and FMA3 instructions for loop auto-vectorization.

---

## Public Types & Enums

### `JITArch`
```vb
Public Enum JITArch
    archAuto = 0
    archX86 = 1
    archX64 = 2
End Enum
```
Target architecture selector for `CompilePreviewBytes` and `CompileModulePreviewBytes`.

### `JITClassReport`
```vb
Public Type JITClassReport
    typeNameStr As String          ' Class or .bas module name
    pVTable As LongPtr             ' Class VTable pointer (0 for .bas modules)
    totalMethods As Long           ' Total methods/procedures inspected
    compiledCount As Long          ' Number compiled to native code
    fallbackCount As Long          ' Number kept on standard VBA
    wasCached As Boolean           ' True if already compiled before this call
    methods() As JITMethodReport   ' 0-based array of per-method details
End Type
```

### `JITMethodReport`
```vb
Public Type JITMethodReport
    methodName As String           ' Procedure or property name
    slotIndex As Long              ' VTable slot index (or proc index for .bas)
    oVft As Long                   ' VTable byte offset
    isCompiled As Boolean          ' True if running native machine code
    hasBreakpoint As Boolean       ' True if an F9 breakpoint or Stop was detected
    nativeAddress As LongPtr       ' Address of emitted native entry point
    nativeCodeSize As Long         ' Emitted machine code size in bytes
    nativeHitCount As Long         ' Number of native executions recorded
    originalStub As LongPtr        ' Original VBE7 stub address
    statusText As String           ' Human-readable status or fallback reason
    irDisassembly As String        ' Optional IR dump
End Type
```
