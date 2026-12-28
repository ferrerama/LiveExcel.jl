# Runs the example from a temporary folder, as a user would.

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

# CorporateValuation.jl is not a dependency: this runs only where it is installed.
if Base.find_package("CorporateValuation") !== nothing
    @testset "valuation example" begin
        run_example("valuation.jl") do m, h
            # The value per share, calculated again by hand.
            fcf = vec(h.Range("E15:I15").Value)
            ke = 0.04 + 1.3 / 1.7 * (1 + 0.7 * 0.25) * 0.055 + 0.02
            w = 0.8 * ke + 0.2 * 0.06 * 0.7
            ev = sum(fcf ./ (1 + w) .^ (1:5)) + fcf[5] * 1.02 / (w - 0.02) / (1 + w)^5
            @test fcf[1] ≈ 237_600 - 0.3 * (237_600 - 43_200) - 54_000 - 8_000
            @test h.Range("E18:E21").Value ≈ [ke, w, ev, ev - 170_000]
            @test h.Range("E22").Value ≈ (ev - 170_000) / 100_000
            @test h.Range("H20").Value ≈ h.Range("E22").Value       # center of the table
            @test h.ChartObjects().Count == 1

            share() = h.Range("E22").Value
            before = share()
            h.Range("B12").Value = 0.03                             # more growth
            @test eventually(() -> share() > before)
            before = share()
            h.Range("I5").Value = 0.20                              # less margin in year 5
            @test eventually(() -> share() < before)

            # An impossible growth is rejected and the results stay.
            before = share()
            h.Range("B12").Value = 0.50                             # shows an error in the console
            sleep(2)
            @test share() == before
            h.Range("B12").Value = 0.02                             # and it keeps working
            @test eventually(() -> share() < before)
        end
    end
end
