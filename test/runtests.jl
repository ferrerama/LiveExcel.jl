using Aqua
using LiveExcel
using Test

@testset "LiveExcel.jl" begin
    @testset "Aqua" begin
        Aqua.test_all(LiveExcel)
    end

    include("files.jl")                                 # any system, without Excel
    include("package.jl")                               # any system
    Sys.iswindows() && include("com.jl")                # Windows, without Excel
    if LiveExcel.has_excel()
        include("excel.jl")
        include("examples.jl")
    else
        @info "Excel is not installed: the tests that need it are skipped"
    end
end
