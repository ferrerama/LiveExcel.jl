# The COM layer without Excel, with an object that every Windows has: Scripting.Dictionary.
using Dates
using LiveExcel: ExcelObject, GUID, IID_IDispatch, IID_NULL, check, clear_any, from_variant,
    init_com, isbusy, to_variant

"The value after going to a VARIANT and back."
function roundtrip(x)
    v = to_variant(x)
    try
        from_variant(v)
    finally
        clear_any(v)
    end
end

function dictionary()
    init_com()
    clsid, p = Ref(IID_NULL), Ref{Ptr{Cvoid}}(C_NULL)
    check(ccall((:CLSIDFromProgID, "ole32"), stdcall, Int32, (Cwstring, Ptr{GUID}),
        "Scripting.Dictionary", clsid))
    check(ccall((:CoCreateInstance, "ole32"), stdcall, Int32,
        (Ptr{GUID}, Ptr{Cvoid}, UInt32, Ptr{GUID}, Ptr{Ptr{Cvoid}}),
        clsid, C_NULL, 1, Ref(IID_IDispatch), p))
    ExcelObject(p[])
end

@testset "VARIANT" begin
    for x in (3.5, -7, 1e12, true, false, "ñandú €😀", "", DateTime(2026, 12, 22, 10, 30))
        @test roundtrip(x) == x
    end
    @test roundtrip(missing) === missing
    @test roundtrip(nothing) === missing
    @test roundtrip(omitted) === missing
    @test roundtrip(Date(2026, 1, 31)) == DateTime(2026, 1, 31)
    @test roundtrip(typemax(Int32) + 1) == 2.0^31
    @test roundtrip(NaN) == roundtrip(Inf) == ExcelError(2036)
    @test roundtrip([1.0 2 3; 4 5 6]) == [1.0 2 3; 4 5 6]
    @test isequal(roundtrip(Any["a" 1; missing true]), Any["a" 1; missing true])
    @test roundtrip([1.0, 2.0]) == [1.0; 2.0;;]             # a vector is a column
    @test_throws ErrorException to_variant(1 + 2im)
    @test_throws ErrorException to_variant(Matrix{Float64}(undef, 0, 2))
    @test_throws ErrorException to_variant(reshape(Any[1, [2, 3]], 1, 2))
end

@testset "objects" begin
    d = dictionary()
    d.Add("a", 1)
    d.Add("b", 2.5)
    @test d.Count == 2
    @test d.count == 2                                      # case does not matter, as in VBA
    @test d.Exists("a") === true
    @test d.Item("b") == d("b") == d["b"] == 2.5
    @test d.Keys() == ["a", "b"]
    @test :Count in propertynames(d)
    @test_throws COMError d.Add("a", 3)                     # repeated key
    @test_throws ErrorException d.Nothing_like_this
    @test_throws ErrorException (d.Count = 3)               # read-only
    d.RemoveAll()
    d.CompareMode = 1
    @test d.CompareMode == 1
    d.Add("key", "x")
    @test d.Exists("KEY")
end

@testset "missing parentheses" begin
    d = dictionary()
    d.Add("a", 1)
    sleep(2.2)                                              # lets the previous check finish
    @test_logs (:warn, r"RemoveAll did not run") (d.RemoveAll; sleep(2.2))
    @test d.Count == 1
    @test_logs (d.RemoveAll(); sleep(2.2))
    @test d.Count == 0
end

@testset "busy" begin
    @test isbusy(0x800ac472 % Int32)
    @test !isbusy(Int32(0))
end

@testset "memory" begin
    d = dictionary()
    for i in 1:5000
        d.Add(string(i), i)
    end
    GC.gc()
    @test d.Count == 5000 && d.Item("4999") == 4999
end
