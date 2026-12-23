# Rewrites src/constants.jl with the constants of the installed Excel:
#   julia --project=<environment with LiveExcel> gen/constants.jl
# Only needed if a new version of Excel adds constants.
using LiveExcel
using LiveExcel: Variant, type_attributes, field, type_info_ptr, vmethod, name_of, check,
    out_ptr, release, from_variant

function read_constants(o)
    d = Dict{String,Int}()
    ti = type_info_ptr(o)
    r, idx = Ref{Ptr{Cvoid}}(C_NULL), Ref{UInt32}(0)
    check(ccall(vmethod(ti, 18), stdcall, Int32,
        (Ptr{Cvoid}, Ptr{Ptr{Cvoid}}, Ptr{UInt32}), ti, r, idx))
    release(ti)
    lib = r[]
    for i in 0:ccall(vmethod(lib, 3), stdcall, UInt32, (Ptr{Cvoid},), lib)-1
        kind = Ref{Int32}(0)
        ccall(vmethod(lib, 5), stdcall, Int32, (Ptr{Cvoid}, UInt32, Ptr{Int32}), lib, i, kind)
        kind[] == 0 || continue        # enumerations only
        t = out_ptr(lib, 4, i)
        for k in 0:type_attributes(t).nvars-1
            v = out_ptr(t, 6, k)
            n = name_of(t, field(Int32, v, 0))
            x = from_variant(unsafe_load(field(Ptr{Variant}, v, 16)))
            get!(d, n, x) == x || error("$n has two values")
            ccall(vmethod(t, 21), stdcall, Cvoid, (Ptr{Cvoid}, Ptr{Cvoid}), t, v)
        end
        release(t)
    end
    release(lib)
    filter!(p -> !startswith(first(p), '_'), d)     # the hidden ones
end

xl = excel(new=true)
try
    d = read_constants(xl)
    open(joinpath(@__DIR__, "..", "src", "constantes.jl"), "w") do io
        println(io, "# The constants of Excel $(xl.Version), written by gen/constants.jl: do not edit by hand.\n")
        for n in sort!(collect(keys(d)))
            println(io, "export $n; const $n = $(d[n])")
        end
    end
    println(length(d), " constantes")
finally
    xl.Quit()
end
