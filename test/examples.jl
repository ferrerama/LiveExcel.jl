# Runs the examples from a temporary folder, as a user would.

"Runs `f(module, sheet)` after the example, and then closes its workbook."
function run_example(f, name)
    mktempdir() do dir
        file = joinpath(dir, name)
        cp(joinpath(@__DIR__, "..", "examples", name), file)
        m = Module()
        Base.include(m, file)
        h = @eval m h
        xl = h.Application
        try
            f(m, h)
        finally
            foreach(close, collect(values(LiveExcel.WATCHERS)))
            h.Parent.Close(false)
            xl.Workbooks.Count == 0 && xl.Quit()
        end
    end
end

"Waits up to 10 s for `f` to be true."
function eventually(f)
    t = time()
    while !f() && time() - t < 10
        sleep(0.05)
    end
    f()
end

@testset "loan example" begin
    run_example("loan.jl") do m, h
        @test h.Range("D1:H1").Value == ["Month" "Payment" "Interest" "Principal" "Balance"]
        @test h.Range("E2").Value ≈ 8884.88 atol = 0.01
        @test h.Cells(h.Rows.Count, 4).End(xlUp).Row == 13
        @test abs(h.Range("H13").Value) < 1e-6
        h.Range("B3").Value = 24                        # as if typed on the sheet
        @test eventually(() -> h.Range("D25").Value === 24.0)
        h.Range("B2").Value = 0                         # without interest
        @test eventually(() -> h.Range("E2").Value ≈ 100_000 / 24)
    end
end

# CorporateFinance.jl is not a dependency: this runs only where it is installed.
if Base.find_package("CorporateFinance") !== nothing
    @testset "valuation example" begin
        run_example("valuation.jl") do m, h
            ke, w, ev, equity = h.Range("E1:E4").Value
            @test equity ≈ ev - 200_000 + 30_000
            @test h.Range("C19").Value ≈ ev             # the center of the sensitivity table
            @test h.Range("B18").Value > h.Range("B20").Value
            @test h.ChartObjects().Count == 1
            h.Range("B11").Value = 0.03                 # more growth
            @test eventually(() -> h.Range("E3").Value > ev)
            grown = h.Range("E3").Value
            h.Range("F14").Value = 200_000              # more cash flow
            @test eventually(() -> h.Range("E3").Value > grown)
        end
    end
end
