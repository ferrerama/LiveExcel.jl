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
