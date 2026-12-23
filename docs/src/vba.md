# Coming from VBA

If you have written Excel macros, you already know most of LiveExcel.

| VBA | LiveExcel |
|---|---|
| `Range("A1").Value = 5` | `h.Range("A1").Value = 5` |
| `Set r = Range("A1")` | `r = h.Range("A1")` |
| `Cells(Rows.Count, 1).End(xlUp).Row` | `h.Cells(h.Rows.Count, 1).End(xlUp).Row` |
| `r.Sort Key1:=r, Order1:=xlDescending` | `r.Sort(Key1=r, Order1=xlDescending)` |
| `r.Address(False, False)` | `r.Address(false, false)` |
| `ActiveWorkbook.Save` | `xl.ActiveWorkbook.Save()` |
| `Dim x As Double` | `x::Float64 = 0` |
| `Debug.Print x` | `println(x)` |
| `IsEmpty(r.Value)` | `ismissing(r.Value)` |
| `Worksheet_Change` | `on_change(f, r)` |
| `For Each s In Worksheets` | `for s in wb.Worksheets` |

## Differences

- **Every object has its owner.** There is no implicit active sheet: write `h.Range`, not `Range`.
- **Methods always take parentheses.** `wb.Save` alone does not save; LiveExcel warns you about it.
- **`.Value` is always written.** Julia has no default property when assigning.
- **There is no `With`.** Keep the object instead:

```julia
f = h.Range("A1").Font
f.Bold = true
f.Size = 14
```

- **Text uses double quotes and `\` is special in it.** Write Windows paths as `raw"C:\reports\sales.xlsx"`.
- **`RGB(r, g, b)` is not included.** Use Excel's named colors, such as `rgbRed`, or `r + 256g + 65536b`.
