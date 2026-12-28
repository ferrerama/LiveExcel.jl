# LiveExcel.jl

[![docs stable](https://img.shields.io/badge/docs-stable-blue.svg)](https://ferrerama.github.io/LiveExcel.jl/stable/)
[![docs dev](https://img.shields.io/badge/docs-dev-blue.svg)](https://ferrerama.github.io/LiveExcel.jl/dev/)
[![CI](https://github.com/ferrerama/LiveExcel.jl/actions/workflows/CI.yml/badge.svg)](https://github.com/ferrerama/LiveExcel.jl/actions/workflows/CI.yml)
[![Aqua QA](https://raw.githubusercontent.com/JuliaTesting/Aqua.jl/master/badge.svg)](https://github.com/JuliaTesting/Aqua.jl)
[![License: PolyForm Noncommercial](https://img.shields.io/badge/License-PolyForm%20Noncommercial-orange.svg)](LICENSE)
[![Julia](https://img.shields.io/badge/Julia-1.10%2B-9558B2?logo=julia)](https://julialang.org)

Drive a running Excel from Julia, with the same syntax as VBA.
Julia does the math and Excel shows the results.
For C++, see [LiveExcel-cpp](https://github.com/ferrerama/LiveExcel-cpp).

If you have written Excel macros, you already know how to use it:

```julia
using LiveExcel

xl = excel()                            # the running Excel; starts it if there is none
h = xl.ActiveSheet

h.Range("A1:A3").Value = [10, 20, 30]
h.Range("A4").Formula = "=SUM(A1:A3)"
h.Range("A4").Font.Bold = true
h.Cells(h.Rows.Count, 1).End(xlUp).Row  # 4
```

And the sheet can call Julia back:

```julia
v = on_change(h.Range("A1:A3")) do x    # runs every time the range changes
    h.Range("C1").Value = maximum(skipmissing(x))
end
```

## Installation

LiveExcel.jl needs Windows, desktop Excel and Julia 1.10 or newer. Only [closed files](#also-closed-files) can be edited without Excel. It is installed from GitHub:

```julia
using Pkg
Pkg.add(url = "https://github.com/ferrerama/LiveExcel.jl", rev = "v0.3.0")
```

Without `rev`, it follows the development version on `main`.
Releases and their changes are listed in [CHANGELOG.md](CHANGELOG.md).

It talks to Excel directly over COM. Its only dependencies, `Dates` and `Zlib_jll`, come with Julia.

## Functions

| Function | What for |
|---|---|
| `excel()` | The running Excel, or a new one if there is none |
| `workbook(path)` | The workbook of a file: uses it, opens it or creates it |
| `workbook(f, path)` | Edits a closed file, with or without Excel installed |
| `put(range, data)` | Writes a `DataFrame`, matrix or vector starting at that cell |
| `table(range)` | Reads a table, with the first row as names |
| `on_change(f, range)` | Calls `f` when the range changes |

Everything else is Excel's own object model, with its usual names and constants.

## Documentation

- [User manual](docs/src/manual.md)
- [Example: a company valuation](docs/src/examples.md)
- [Coming from VBA](docs/src/vba.md)

## Application: a live company valuation

[`examples/valuation.jl`](examples/valuation.jl) combines LiveExcel.jl with [CorporateValuation.jl](https://github.com/ferrerama/CorporateValuation.jl).
The assumptions, in blue, are typed in Excel. Julia computes the forecast, the cost of capital, the DCF and the value per share, and updates everything on every change.

![Company valuation in Excel, calculated by Julia](docs/src/assets/valuation.png)

To present a valuation as a PDF report instead, see [juliaMd](https://github.com/ferrerama/juliaMd) (written in Markdown) or [juliatex](https://github.com/ferrerama/juliaTex) (in LaTeX).

## Also: closed files

LiveExcel.jl is made for a live Excel. When all you need is to change some data in a file, `workbook` with a `do` block edits it without opening it on screen:

```julia
workbook("sales.xlsx") do wb                    # or "sales.csv"
    wb.Worksheets(1).Range("B2").Value = 1500
end
```

This works even without Excel installed, also on Linux and macOS, for the values and formulas of `.xlsx`, `.xlsm` and `.csv` files.
See [Closed files](docs/src/manual.md#Closed-files) in the manual.

## Running the tests

```julia
using Pkg
Pkg.test("LiveExcel")
```

GitHub's runners do not have Excel. There, CI checks on Linux and Windows that the package loads and that closed files are edited, and tests the COM layer with another Windows object.
The tests that drive Excel run on any computer that has it installed.

## License

Free to use, study and modify for any noncommercial purpose (personal use, research, teaching, nonprofits, government). Selling it, or using it in a commercial product or service, is not allowed without a separate license from the author. See the [PolyForm Noncommercial License 1.0.0](LICENSE).
