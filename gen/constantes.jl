# Vuelve a escribir src/constantes.jl con las constantes del Excel instalado:
#   julia --project=<entorno con ExcelVivo> gen/constantes.jl
# Solo hace falta si una versión nueva de Excel agrega constantes.
using ExcelVivo
using ExcelVivo: Variant, atributos, campo, info_tipo, metodo, nombre_de, revisar,
    salida, soltar, valor

function leer_constantes(o)
    d = Dict{String,Int}()
    ti = info_tipo(o)
    r, idx = Ref{Ptr{Cvoid}}(C_NULL), Ref{UInt32}(0)
    revisar(ccall(metodo(ti, 18), stdcall, Int32,
        (Ptr{Cvoid}, Ptr{Ptr{Cvoid}}, Ptr{UInt32}), ti, r, idx))
    soltar(ti)
    lib = r[]
    for i in 0:ccall(metodo(lib, 3), stdcall, UInt32, (Ptr{Cvoid},), lib)-1
        clase = Ref{Int32}(0)
        ccall(metodo(lib, 5), stdcall, Int32, (Ptr{Cvoid}, UInt32, Ptr{Int32}), lib, i, clase)
        clase[] == 0 || continue        # solo las enumeraciones
        t = salida(lib, 4, i)
        for k in 0:atributos(t).variables-1
            v = salida(t, 6, k)
            n = nombre_de(t, campo(Int32, v, 0))
            x = valor(unsafe_load(campo(Ptr{Variant}, v, 16)))
            get!(d, n, x) == x || error("$n tiene dos valores")
            ccall(metodo(t, 21), stdcall, Cvoid, (Ptr{Cvoid}, Ptr{Cvoid}), t, v)
        end
        soltar(t)
    end
    soltar(lib)
    filter!(p -> !startswith(first(p), '_'), d)     # las ocultas
end

xl = excel(nuevo=true)
try
    d = leer_constantes(xl)
    open(joinpath(@__DIR__, "..", "src", "constantes.jl"), "w") do io
        println(io, "# Las constantes de Excel $(xl.Version), escritas por gen/constantes.jl: no editar a mano.\n")
        for n in sort!(collect(keys(d)))
            println(io, "export $n; const $n = $(d[n])")
        end
    end
    println(length(d), " constantes")
finally
    xl.Quit()
end
