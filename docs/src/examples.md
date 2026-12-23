# Examples

Both examples are complete files in the [`examples`](https://github.com/ferrerama/LiveExcel.jl/tree/main/examples) folder.
Download one and run it from the Julia console with `include("loan.jl")`.
It creates its workbook next to it and keeps watching the sheet while the console is open.

## Loan schedule

Type the amount, the rate or the months in Excel and Julia rebuilds the table.

```julia
# Loan schedule: type the inputs in Excel and Julia recalculates the table.
# The first run creates loan.xlsx next to this file; later runs keep what you changed.
using LiveExcel, DataFrames

function schedule(amount, rate, months)
    i = rate / 12
    payment = i == 0 ? amount / months : amount * i / (1 - (1 + i)^-months)
    df = DataFrame(Month=Int[], Payment=Float64[], Interest=Float64[], Principal=Float64[],
        Balance=Float64[])
    balance = amount
    for month in 1:Int(months)
        interest = balance * i
        principal = payment - interest
        balance -= principal
        push!(df, (month, payment, interest, principal, balance))
    end
    df
end

h = workbook(joinpath(@__DIR__, "loan.xlsx")).Worksheets(1)

if ismissing(h.Range("A1").Value)
    h.Range("A1:B3").Value = ["Amount" 100_000; "Annual rate" 0.12; "Months" 12]
    h.Range("B1").NumberFormat = "#,##0.00"
    h.Range("B2").NumberFormat = "0.00%"
    h.Range("E:H").NumberFormat = "#,##0.00"
    h.Range("A1:A3").Font.Bold = true
    h.Range("D1:H1").Font.Bold = true
    h.Range("A:H").ColumnWidth = 13
end

function recalculate(inputs)
    any(ismissing, inputs) && return            # an input is empty: wait for it
    h.Range("D:H").ClearContents()
    put(h.Range("D1"), schedule(inputs...))
end

recalculate(h.Range("B1:B3").Value)
v = on_change(recalculate, h.Range("B1:B3"))    # close(v) stops it
```

With the initial inputs, the payment is 8,884.88 and the balance after month 12 is zero.

## Company valuation with CorporateFinance.jl

[CorporateFinance.jl](https://github.com/ferrerama/CorporateFinance.jl) goes from the cost of capital to the equity value of a company.
Here the assumptions live in Excel, where they are easy to review and change, and the valuation is done by tested Julia functions.

```julia
using Pkg
Pkg.add(url = "https://github.com/ferrerama/CorporateFinance.jl")
```

```julia
# Company valuation: Excel holds the assumptions, CorporateFinance.jl does the valuation.
# Change any input on the sheet and the results, the sensitivity table and the chart follow.
#   Pkg.add(url="https://github.com/ferrerama/CorporateFinance.jl")
using LiveExcel, CorporateFinance

h = workbook(joinpath(@__DIR__, "valuation.xlsx")).Worksheets(1)

if ismissing(h.Range("A1").Value)
    h.Range("A1:B11").Value = [
        "Risk-free rate" 0.04
        "Comparable beta" 1.3
        "Comparable D/E" 1.0
        "Equity risk premium" 0.055
        "Country risk premium" 0.02
        "Cost of debt" 0.06
        "Tax rate" 0.30
        "Equity" 800_000
        "Debt" 200_000
        "Cash" 30_000
        "Long-term growth" 0.02
    ]
    h.Range("A13:F13").Value = ["" "Year 1" "Year 2" "Year 3" "Year 4" "Year 5"]
    h.Range("A14:F14").Value = ["Free cash flow" 120_000 135_000 150_000 160_000 170_000]
    h.Range("D1:D4").Value = ["Cost of equity", "WACC", "Enterprise value", "Equity value"]

    h.Range("B1,B4:B7,B11,E1:E2,A18:A20,B17:D17").NumberFormat = "0.00%"
    h.Range("B8:B10,B14:F14,E3:E4,B18:D20").NumberFormat = "#,##0"
    h.Range("D1:E4,A13:F13,A16").Font.Bold = true
    h.Range("B13:F13").HorizontalAlignment = xlRight
    h.Range("A:A").ColumnWidth = 22
    h.Range("B:F").ColumnWidth = 16

    chart = h.ChartObjects().Add(h.Range("A22").Left, h.Range("A22").Top, 480, 220).Chart
    chart.ChartType = xlColumnClustered
    chart.SetSourceData(h.Range("A13:F14"))
end

function revalue(_)
    inputs = h.Range("B1:B11").Value
    fcf = h.Range("B14:F14").Value
    (any(ismissing, inputs) || any(ismissing, fcf)) && return
    rf, beta, de, erp, crp, kd, tax, E, D, cash, g = inputs

    unlevered = unlever_beta(beta = beta, tax = tax, E = 1.0, D = de)
    levered = relever_beta(beta = unlevered, tax = tax, E = E, D = D)
    ke = capm(rf = rf, beta = levered, erp = erp, crp = crp)
    w = wacc(ke = ke, kd = kd, tax = tax, E = E, D = D)
    ev = dcf_valuation(vec(fcf); wacc = w, g = g).enterprise_value
    h.Range("E1:E4").Value = [ke, w, ev, equity_value(ev = ev, debt = D, cash = cash)]

    waccs = w .+ [-0.01, 0, 0.01]
    gs = g .+ [-0.005, 0, 0.005]
    h.Range("A16").Value = "Enterprise value: WACC by growth"
    h.Range("B17:D17").Value = permutedims(gs)
    h.Range("A18:A20").Value = waccs
    h.Range("B18:D20").Value = dcf_sensitivity(vec(fcf); waccs = waccs, gs = gs)
end

revalue(nothing)
v1 = on_change(revalue, h.Range("B1:B11"))      # assumptions
v2 = on_change(revalue, h.Range("B14:F14"))     # cash flows
```

The sheet after the first run:

![Company valuation in Excel, calculated by Julia](assets/valuation.png)

Each cell of the lower table is the enterprise value for a WACC (rows) and a long-term growth rate (columns).
Change the growth rate or a cash flow and everything is updated at once.
