# User manual

## Installation

```julia
using Pkg
Pkg.add(url = "https://github.com/ferrerama/LiveExcel.jl", rev = "v0.3.0")
```

Without `rev`, it follows the development version on `main`.

## Connecting to Excel

```julia
using LiveExcel

xl = excel()                # the running Excel; starts it if there is none
h = xl.ActiveSheet          # the sheet you are looking at
```

To work with a file, use [`workbook`](@ref).
It uses the workbook if it is already open, opens it if it exists, and creates it if it does not:

```julia
wb = workbook(joinpath(@__DIR__, "sales.xlsx"))
h = wb.Worksheets(1)
h = wb.Worksheets("January")
```

`excel(new=true)` starts a separate, hidden Excel, useful for unattended work:

```julia
xl = excel(new=true)
wb = xl.Workbooks.Add()
wb.Worksheets(1).Range("A1").Value = "Done by Julia"
wb.SaveAs(raw"C:\reports\out.xlsx")
wb.Close(false)
xl.Quit()
```

## Reading and writing cells

```julia
h.Range("A1").Value = 3.5
h.Range("A2").Value = "text"
h.Range("A3").Value = Date(2026, 12, 31)        # using Dates
h.Range("A4").Formula = "=A1*2"

x = h.Range("A4").Value                         # 7.0
h.Cells(5, 1).Value = x
h.Range("A1").Offset(1, 0).Value                # "text"
```

What each value becomes in Julia:

| In the cell | In Julia |
|---|---|
| Number | `Float64` |
| Text | `String` |
| `TRUE`, `FALSE` | `Bool` |
| Date | `DateTime` |
| Empty | `missing` |
| Error, such as `#N/A` | [`ExcelError`](@ref) |

Excel has no `NaN` or `Inf`: they are written as `#NUM!`.

Variables can be declared with their type, as with `Dim`:

```julia
amount::Float64 = h.Range("B1").Value           # an error if the cell has text or is empty
```

## Ranges and tables

A range of several cells is a matrix.
Passing it whole is much faster than going cell by cell:

```julia
m = h.Range("A1:C100").Value
h.Range("E1:G100").Value = 2 .* m
```

[`put`](@ref) writes a matrix, a vector or a table without having to work out the size of the range, and [`table`](@ref) reads a table with its first row as names:

```julia
using DataFrames

df = DataFrame(Month = ["Jan", "Feb"], Sales = [1200.0, 1350.0])
put(h.Range("A1"), df)
put(h.Range("E1"), df; header = false)
put(h.Range("H1"), [1, 2, 3])                   # a vector is a column

df = DataFrame(table(h.Range("A1")))            # the whole table around A1
```

`DataFrames` is optional. Any package that uses `Tables.jl`, such as `CSV`, works the same way.

## Formats, sorting and charts

Everything else is Excel's own object model, with its usual names, constants and named arguments:

```julia
h.Range("A1:B1").Font.Bold = true
h.Range("A1:B1").Interior.Color = rgbLightBlue
h.Range("B2:B3").NumberFormat = "#,##0.00"
h.Columns("A:B").AutoFit()

last = h.Cells(h.Rows.Count, 1).End(xlUp).Row
h.Range("A1:B3").Sort(Key1 = h.Range("B1"), Order1 = xlDescending, Header = xlYes)

chart = h.ChartObjects().Add(300, 10, 360, 220).Chart
chart.ChartType = xlColumnClustered
chart.SetSourceData(h.Range("A1:B3"))
```

Several separate ranges are written with a comma, as in VBA, whatever list separator Windows uses:

```julia
h.Range("A1,C1:C5").Font.Bold = true
```

Excel's worksheet functions are available too:

```julia
xl.WorksheetFunction.Max(h.Range("B2:B3"))
```

To skip an optional argument given by position, use [`omitted`](@ref).

In the Julia console, `h.Range("A1").` followed by the Tab key lists the available properties and methods.

## Reacting to changes on the sheet

[`on_change`](@ref) calls a function every time a range changes, by hand or through a formula:

```julia
v = on_change(h.Range("B1:B5")) do x
    h.Range("D1").Value = sum(skipmissing(x))
end
```

- `x` is the new value of the range: a matrix, or a single value if it is one cell.
- Julia must stay open. A script run on its own ends with `wait(v)`.
- `close(v)` stops watching. Watching the same range again replaces the previous watcher.
- If the function fails, the error is shown and it keeps watching.
- The function may write to the range it watches: its own changes do not call it again.
- What you type is never overwritten by an old result: if the watched range changes while the function works, the function stops before writing there and runs again with the new value.
- Two watchers that write to each other's range can go around in circles.
- It stops by itself when the workbook is closed or the sheet is deleted.

## Saving and closing

```julia
wb.Save()
wb.SaveAs(raw"C:\reports\sales.xlsx"; FileFormat = xlOpenXMLWorkbook)
h.ExportAsFixedFormat(xlTypePDF, raw"C:\reports\sales.pdf")
wb.Close(false)                                 # false: without saving
```

## Closed files

To change data in a file without opening it on screen, use [`workbook`](@ref) with a `do` block.
It opens the file, or creates it, runs the block, saves and closes:

```julia
workbook("sales.xlsx") do wb
    wb.Worksheets(1).Range("B2").Value = 1500
end

total = workbook(wb -> wb.Worksheets(1).Range("B10").Value, "sales.xlsx")
```

- It returns what the block returns. Take out values, not ranges: the workbook is closed at the end.
- If the block fails, nothing is saved.
- If another program changes the file meanwhile, its changes are kept: `workbook` gives an error and saves nothing.
- If the file is already open in the running Excel, the block works on it there. It is saved, along with any change you had pending, and stays open.

If Excel is installed, a hidden Excel edits the `.xlsx`, and everything in this manual is available.

### Without Excel

If Excel is not installed, or with `use_excel = false`, LiveExcel edits `.xlsx` and `.xlsm` files itself, on Windows, Linux and macOS:

```julia
workbook("sales.xlsx"; use_excel = false) do wb
    h = wb.Worksheets("January")
    put(h.Range("A1"), df)
    h.Range("D2:D50").Formula = "=B2*C2"
end
```

- It reads and writes values and formulas, with `Range`, `Cells`, `Offset`, `Resize`, `End`, `CurrentRegion`, `UsedRange`, [`put`](@ref) and [`table`](@ref). The formats, charts and everything else in the file are kept.
- Excel calculates the formulas when it opens the file. Until then, after a change, reading the result of a formula gives an error; before any change, it gives the last result saved.
- Text stays as text: `"00123"` is not turned into a number.
- Formats, new sheets, charts, sorting and the rest need Excel, and say so with an error.

### CSV files

LiveExcel always edits `.csv` files itself. Only the cells you write change; the rest of the file stays as it was, including codes such as `00123`, long numbers and dates.

- It recognizes commas, semicolons and tabs, decimal commas, and UTF-8 or Windows-1252 text.
- A value in quotes is text. Dates are read and written like `2026-03-04`.
- A `.csv` has a single sheet, `wb.Worksheets(1)`, and cannot hold formulas.

## When something goes wrong

| Message | What it means |
|---|---|
| `Range has no member "Valeu"` | The name does not exist in Excel; check the spelling. |
| `Save did not run: it is missing its parentheses` | A method was written without `()`. |
| `Excel rejected the operation or its arguments` | For example, a range that does not exist or a protected sheet. |
| `is busy; is a cell being edited or a dialog open?` | Excel was waiting for the user. Press Esc in Excel and try again. |

Errors that come from Excel are [`COMError`](@ref).

If you close Excel while Julia is still open, Excel stays hidden in memory.
`excel()` and `workbook()` show it again, and it ends when Julia does.
