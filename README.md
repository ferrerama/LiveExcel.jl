# LiveExcel.jl

Drive a running Excel from Julia, with the same syntax as VBA.
Julia does the math and Excel shows the results.

It talks to Excel directly over COM, with `ccall`: no Python, no PowerShell.
Windows only, with Excel installed. Needs Julia 1.10 or newer.

If you have written Excel macros, you already know how to use it.

## Installation

With the repo cloned, from Julia:

```julia
using Pkg
Pkg.develop(path="path/to/LiveExcel.jl")
```

`DataFrames` is optional: if you load it, its tables can be written directly.

## Usage

```julia
using LiveExcel, DataFrames

xl = excel()                    # the running Excel; starts it if there is none
h  = xl.ActiveSheet
# or the workbook of a file, opened or created if needed:
h  = workbook(joinpath(@__DIR__, "sales.xlsx")).Worksheets(1)

h.Range("A1").Value = 3.5
h.Range("A1").Font.Bold = true
h.Range("D1").Formula = "=SUM(A1:B3)"
h.Range("A1").Offset(1, 0).Value
```

Reading and writing whole tables:

```julia
put(h.Range("A1"), df)          # DataFrame, matrix or vector (as a column)
df = DataFrame(table(h.Range("A1")))    # the table around A1
m  = h.Range("A2:C100").Value   # a matrix
```

Constants (`xlUp`, `rgbRed`...) and named arguments are the ones from VBA:

```julia
h.Cells(h.Rows.Count, 1).End(xlUp).Row
h.Range("A1:B3").Sort(Key1=h.Range("A1"), Order1=xlDescending)
h.Range("A1").Interior.Color = rgbRed
h.Range("A1").Address(false, false)     # "A1"
```

| Function | What for |
|---|---|
| `excel()` | The running Excel, or a new one if there is none; `excel(new=true)` starts another, hidden |
| `workbook(path)` | The workbook of a file: uses it, opens it or creates it |
| `put(range, data)` | Writes a table, matrix or vector starting at that cell |
| `table(range)` | Reads a table, with the first row as names |
| `on_change(f, range)` | Calls `f` when the range changes |
| `getprop(object, :Property, ...)` | A property with optional arguments |
| `constant(:xlUp)` | A constant given its name; in code, just write `xlUp` |
| `omitted` | Skips an optional argument |

Everything else is Excel's own properties and methods, with their usual names.

## Recalculating on its own: `on_change`

```julia
v = on_change(h.Range("B1:B5")) do x
    h.Range("D1").Value = sum(skipmissing(x))
end
```

Every time `B1:B5` changes, by hand or through a formula, Excel notifies Julia and the function runs.
Several changes in quick succession may arrive together, always with the latest value.

- Julia must stay open; a program that does not leave the console open ends with `wait(v)`.
- `close(v)` stops watching. Watching the same range again, in the same console,
  replaces the previous watcher. Two open Julia consoles both watch.
- If the function fails, it shows the error and keeps watching.
- When the workbook is closed or the sheet deleted, it stops watching by itself.
- The function may write to the range it watches: its own changes do not call it again,
  not even through a formula. What someone types by hand meanwhile does count.
- Two watchers that write to each other can go around in circles, as in VBA.

## Differences from VBA

- Methods always take parentheses: `wb.Save()`. Without them it does not run, and you get a warning.
- `.Value` is always written: Julia has no default property when assigning.
- There is no `With`: keep the object, `f = r.Font`, and use `f.Bold = true`.
- An empty cell is `missing`, a date is a `DateTime` and an error is an `ExcelError` (`#N/A`).
- `NaN` and `Inf` do not exist in Excel: they become `#NUM!`.
- Of Excel's events, only change notifications are available, with `on_change`.

Passing a whole matrix at once is much faster than going cell by cell.

## When Excel is closed

If you close Excel with the X while the Julia console is still open, Excel stays hidden in memory.
`excel()` and `workbook()` show it again; it ends when Julia does.

## Tests

`test/runtests.jl` starts its own Excel and closes it at the end.
The busy-Excel test is skipped if another Excel is already open.
