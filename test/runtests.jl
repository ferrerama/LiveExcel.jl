using Aqua
using LiveExcel
using Test

"Whether Excel is installed. GitHub runners do not have it."
function has_excel()
    Sys.iswindows() || return false
    LiveExcel.init_com()
    try
        LiveExcel.excel_clsid()
        true
    catch e
        e isa COMError || rethrow()
        false
    end
end

@testset "LiveExcel.jl" begin
    @testset "Aqua" begin
        Aqua.test_all(LiveExcel)
    end

    include("package.jl")                               # any system
    Sys.iswindows() && include("com.jl")                # Windows, without Excel
    if has_excel()
        include("excel.jl")
        include("examples.jl")
    else
        @info "Excel is not installed: the tests that need it are skipped"
    end
end
