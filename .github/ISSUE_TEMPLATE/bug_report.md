---
name: Bug report
about: Report a crash, wrong result, or unexpected fallback in LibNativeJIT.bas
title: "[Bug] "
labels: bug
assignees: ''
---

### Environment
- **Office host & bitness:** (e.g. Excel 64-bit / Excel 32-bit / Word / PowerPoint / Access)
- **Office version & build:** (File -> Account -> About Excel, e.g. `Version 2502 Build 18526.20168`)
- **Windows version:** (e.g. Windows 11 24H2)
- **LibNativeJIT version:** (output of `?LibNativeJIT.Version()`)
- **Compile mode:** (Eager / Lazy, Checked / Unchecked math)

### Expected vs. Actual Behavior
- **Plain VBA (`UncompileProject`):**
- **JIT-compiled (`CompileProject` / `CompileModule` / `CompileClass`):** (wrong result, unexpected `Err.Number`, or Office host crash)

### Minimal Reproduction
Please paste the smallest standalone `.bas` / `.cls` snippet (or attach a stripped `.xlsm` workbook) that reproduces the issue:

```vba
Option Explicit

Public Sub Repro()
    ' ...
End Sub
```

### Diagnostics
If the crash or mismatch occurs after `CompileProject`, please include the output of:
```vba
Debug.Print LibNativeJIT.AuditProject(ThisWorkbook, True, True, False, False)
```
and, if applicable, the compile report for the affected module or class (`CompileModuleEx` / `CompileClassEx`).
