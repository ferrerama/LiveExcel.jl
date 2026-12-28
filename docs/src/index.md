# LiveExcel.jl

Drive a running Excel from Julia, with the same syntax as VBA.
Julia does the math and Excel shows the results.
For C++, see [LiveExcel-cpp](https://github.com/ferrerama/LiveExcel-cpp).

```julia
using LiveExcel

xl = excel()                            # the running Excel; starts it if there is none
h = xl.ActiveSheet
h.Range("A1:A3").Value = [10, 20, 30]
h.Range("A4").Formula = "=SUM(A1:A3)"
h.Range("A4").Value                     # 60.0
h.Range("A4").Font.Bold = true
```

- [User manual](manual.md): every feature, step by step.
- [Example](examples.md): a company valuation that recalculates live, with CorporateValuation.jl.
- [Coming from VBA](vba.md): what is the same and what is not.
- [Reference](reference.md): the functions of the package.

## Requirements

Windows, desktop Excel and Julia 1.10 or newer.
On other systems `excel()` gives an error, but [closed files](manual.md#Closed-files) can be edited.

It talks to Excel directly over COM, with `ccall`.
Its only dependencies, `Dates` and `Zlib_jll`, come with Julia.
