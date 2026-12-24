# What must work on any system: the package loads everywhere, even if Excel is only on Windows.
using DataFrames, Dates

@testset "constants" begin
    @test xlUp === -4162
    @test constant(:xlUp) === xlUp
    @test rgbRed === 255
    @test_throws ErrorException constant(:xlNoSuchThing)
    @test_throws ErrorException constant(:excel)
end

@testset "tables to matrices" begin
    df = DataFrame(month=[1, 2], sales=[10.5, missing])
    @test isequal(LiveExcel.to_matrix(df, true), Any["month" "sales"; 1 10.5; 2 missing])
    @test isequal(LiveExcel.to_matrix(df, false), Any[1 10.5; 2 missing])
    @test_throws ErrorException LiveExcel.to_matrix(1 + 2im, true)
    @test LiveExcel.is_rowtable([(a=1, b=2)])
    @test !LiveExcel.is_rowtable([1, 2])
end

@testset "error values" begin
    @test string(ExcelError(2042)) == "#N/A"
    @test string(ExcelError(1)) == "#ERROR 1"
    @test sprint(showerror, COMError(0x800a03ec, "rejected")) == "Excel: rejected (0x800a03ec)"
end

@testset "every function has a docstring" begin
    documented = Set(b.var for b in keys(Base.Docs.meta(LiveExcel)))
    own(x) = (x isa Function || x isa Type && !(x isa Union)) && parentmodule(x) === LiveExcel
    missing_docs = [name for name in names(LiveExcel; all=true)
                    if !startswith(String(name), '#') && !(name in (:eval, :include, :__init__)) &&
                    own(getfield(LiveExcel, name)) && !(name in documented)]
    @test missing_docs == Symbol[]
    @test :omitted in documented
end

Sys.iswindows() || @testset "outside Windows" begin
    @test_throws "only works on Windows" excel()
    @test_throws "only works on Windows" workbook("sales.xlsx")
end
