# VBA Build_02_Plans_V28 review & fixes

This note captures the immediate compile/runtime issues in the provided `Build_02_Plans_V28` procedure and the specific fixes to apply.

## Compile-time issues under `Option Explicit`

1. **Undeclared loop variables**
   - `i` and `r` are used in multiple `For` loops but never declared. Under `Option Explicit` this is a compile error.
   - **Fix:** add `Dim i As Long, r As Long` near the top of `Build_02_Plans_V28`.

2. **Undefined `ClearFilters` call**
   - At the end of the procedure, `ClearFilters loOut` is called, but only `V28_ClearFilters` is defined in this module.
   - **Fix:** replace `ClearFilters loOut` with `V28_ClearFilters loOut`.

## Logic concern (likely bug)

3. **`% of total assets` uses plan total**
   - The `oPctTotal` calculation currently uses `planTot` (plan-level total) instead of a grand total across all plans, producing the same value as `% Assets in Plan`.
   - **Fix (if intended to be portfolio total):** compute a `grandTot` once (sum all `MarketValue`), and use `mvHold / grandTot` for `oPctTotal`.

## Suggested patch (minimal changes)

```vb
' Add declarations near top of Build_02_Plans_V28
Dim i As Long, r As Long

' ...

' Replace at end of Build_02_Plans_V28
V28_ClearFilters loOut
```

If you want the `% of total assets` fix, add a `grandTot` accumulator and update the calculation:

```vb
Dim grandTot As Double: grandTot = 0#
For i = 1 To nHold
    grandTot = grandTot + V28_ToDouble(hArr(i, hMV))
Next i

' later in loop
If oPctTotal > 0 Then
    If grandTot > 0 Then outArr(i, oPctTotal) = mvHold / grandTot Else outArr(i, oPctTotal) = 0#
End If
```
