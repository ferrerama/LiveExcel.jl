# Example: a company valuation

[CorporateValuation.jl](https://github.com/ferrerama/CorporateValuation.jl) goes from the cost of capital to the equity value of a company.
With LiveExcel, the assumptions stay in Excel, where they are easy to review and discuss, and the calculations are done by tested Julia functions.

![Company valuation in Excel, calculated by Julia](assets/valuation.png)

The blue numbers are the assumptions.
Change any of them and Julia updates the forecast, the value per share, the sensitivity table and the chart.

## Running it

```julia
using Pkg
Pkg.add(url = "https://github.com/ferrerama/LiveExcel.jl")
Pkg.add(url = "https://github.com/ferrerama/CorporateValuation.jl")
```

Download [`valuation.jl`](https://github.com/ferrerama/LiveExcel.jl/blob/main/examples/valuation.jl) and run it from the Julia console:

```julia
include("valuation.jl")
```

The first run creates `valuation.xlsx` next to it; later runs keep the assumptions you changed.
It watches the sheet while the console is open. `close(v1)` and `close(v2)` stop it.

## How it works

1. `build_sheet` writes the labels, the initial assumptions, the formats and the chart, with the same objects as VBA.
2. `forecast` turns the assumptions of each year into free cash flows. It is plain Julia: it knows nothing about Excel.
3. `value_company` calls `unlever_beta`, `relever_beta`, `capm`, `wacc`, `dcf_valuation`, `equity_value` and `dcf_sensitivity`, and writes the results.
4. `on_change` calls `update` every time an assumption changes.

If an assumption makes no sense, such as a growth rate above the WACC, CorporateValuation.jl rejects it: the error is shown in Julia and the sheet keeps the last valid results.

## The code

```julia
# Company valuation: Excel holds the assumptions, CorporateValuation.jl does the valuation.
# Change any blue number on the sheet and the forecast, the value per share, the sensitivity
# table and the chart are updated.
#
#   using Pkg
#   Pkg.add(url = "https://github.com/ferrerama/CorporateValuation.jl")
using LiveExcel, CorporateValuation

h = workbook(joinpath(@__DIR__, "valuation.xlsx")).Worksheets(1)

"Writes the labels, the initial assumptions, the formats and the chart."
function build_sheet()
    h.Range("A1").Value = "Company valuation"
    h.Range("A3").Value = "Assumptions"
    h.Range("A4:B16").Value = [
        "Risk-free rate" 0.04
        "Comparable beta" 1.3
        "Comparable D/E" 1.0
        "Equity risk premium" 0.055
        "Country risk premium" 0.02
        "Cost of debt" 0.06
        "Tax rate" 0.30
        "Debt / total capital" 0.20
        "Long-term growth" 0.02
        "Current revenue" 1_000_000
        "Debt" 200_000
        "Cash" 30_000
        "Shares" 100_000
    ]
    h.Range("D3:I3").Value = ["Forecast" "Year 1" "Year 2" "Year 3" "Year 4" "Year 5"]
    h.Range("D4:I8").Value = [
        "Revenue growth" 0.08 0.07 0.06 0.05 0.04
        "EBITDA margin" 0.22 0.225 0.23 0.235 0.24
        "Depreciation / revenue" 0.04 0.04 0.04 0.04 0.04
        "Capex / revenue" 0.05 0.05 0.045 0.045 0.045
        "Working capital / new revenue" 0.10 0.10 0.10 0.10 0.10
    ]
    h.Range("D10:D15").Value = ["Revenue", "EBITDA", "Taxes", "Capex", "Working capital", "Free cash flow"]
    h.Range("D17").Value = "Results"
    h.Range("D18:D23").Value = ["Cost of equity", "WACC", "Enterprise value", "Equity value",
        "Value per share", "Terminal value / EV"]
    h.Range("F17").Value = "Value per share: WACC by growth"
    h.Range("K3:N3").Value = ["Bridge" "Base" "Value" "Subtract"]
    h.Range("K4:K9").Value = ["PV of forecast", "PV of terminal", "Enterprise value", "Debt",
        "Cash", "Equity value"]

    h.Application.ActiveWindow.DisplayGridlines = false
    h.Range("A1").Font.Size = 16
    h.Range("A1,D15:I15,D22:E22").Font.Bold = true
    titles = h.Range("A3:B3,D3:I3,D17:I17")
    titles.Font.Bold = true
    titles.Font.Color = rgbWhite
    titles.Interior.Color = rgbDarkSlateGray
    h.Range("E3:I3").HorizontalAlignment = xlRight
    h.Range("B4:B16,E4:I8").Font.Color = rgbBlue             # blue: what you can change
    h.Range("B4,B7:B12,E4:I8,E18:E19,E23,G18:I18,F19:F21").NumberFormat = "0.0%"
    h.Range("B13:B16,E10:I15,E20:E21,L4:N9").NumberFormat = "#,##0"
    h.Range("B5:B6,E22,G19:I21").NumberFormat = "0.00"
    h.Range("D15:I15").Borders(xlEdgeTop).LineStyle = xlContinuous
    h.Range("A:A,D:D").ColumnWidth = 28
    h.Range("B:B,E:I").ColumnWidth = 12
    h.Range("C:C").ColumnWidth = 3

    place = h.Range("A25:I42")
    chart = h.ChartObjects().Add(place.Left, place.Top, place.Width, place.Height).Chart
    chart.ChartType = xlColumnStacked
    chart.SetSourceData(h.Range("K3:N9"), xlColumns)
    chart.HasTitle = true
    chart.ChartTitle.Text = "From the forecast to the equity value"
    chart.HasLegend = false
    chart.ChartGroups(1).GapWidth = 60
    chart.SeriesCollection(1).Format.Fill.Visible = false    # the base only lifts the others
    chart.SeriesCollection(2).Format.Fill.ForeColor.RGB = rgbDarkSlateGray
    chart.SeriesCollection(3).Format.Fill.ForeColor.RGB = rgbIndianRed
end

"The forecast of each year: revenue, EBITDA, taxes, capex, working capital and free cash flow."
function forecast(revenue0, tax, assumptions)
    growth, margin, depreciation, capex, working_capital = eachrow(assumptions)
    revenue = revenue0 .* cumprod(1 .+ growth)
    added = revenue .- [revenue0; revenue[1:end-1]]
    ebitda = margin .* revenue
    taxes = tax .* (ebitda .- depreciation .* revenue)
    investment = capex .* revenue
    working = working_capital .* added
    fcf = ebitda .- taxes .- investment .- working
    permutedims([revenue ebitda -taxes -investment -working fcf])
end

"Reads the assumptions, values the company and writes the results."
function update(_ = nothing)
    inputs = h.Range("B4:B16").Value
    years = h.Range("E4:I8").Value
    any(ismissing, inputs) || any(ismissing, years) || value_company(inputs, years)
end

function value_company(inputs, years)
    rf, beta, de, erp, crp, kd, tax, weight, g, revenue, debt, cash, shares = inputs
    flows = forecast(revenue, tax, years)
    fcf = flows[end, :]

    asset_beta = unlever_beta(beta = beta, tax = tax, E = 1, D = de)
    equity_beta = relever_beta(beta = asset_beta, tax = tax, E = 1 - weight, D = weight)
    ke = capm(rf = rf, beta = equity_beta, erp = erp, crp = crp)
    w = wacc(ke = ke, kd = kd, tax = tax, E = 1 - weight, D = weight)
    dcf = dcf_valuation(fcf; wacc = w, g = g)
    ev = dcf.enterprise_value
    equity = equity_value(ev = ev, debt = debt, cash = cash)

    h.Range("E10:I15").Value = flows
    h.Range("E18:E23").Value = [ke, w, ev, equity, equity / shares, dcf.pv_terminal / ev]

    waccs = w .+ [-0.01, 0, 0.01]
    growths = g .+ [-0.005, 0, 0.005]
    values = dcf_sensitivity(fcf; waccs = waccs, gs = growths)
    h.Range("G18:I18").Value = permutedims(growths)
    h.Range("F19:F21").Value = waccs
    h.Range("G19:I21").Value = (values .- debt .+ cash) ./ shares

    h.Range("L4:N9").Value = [
        0 dcf.pv_fcf 0
        dcf.pv_fcf dcf.pv_terminal 0
        0 ev 0
        ev-debt 0 debt
        ev-debt cash 0
        0 equity 0
    ]
end

ismissing(h.Range("A1").Value) && build_sheet()
update()
v1 = on_change(update, h.Range("B4:B16"))       # assumptions
v2 = on_change(update, h.Range("E4:I8"))        # forecast
```
