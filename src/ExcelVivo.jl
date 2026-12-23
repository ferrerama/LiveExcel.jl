"Maneja un Excel abierto desde Julia por COM, sin Python ni PowerShell."
module ExcelVivo

using Dates

export excel, libro, poner, tabla, pedir, al_cambiar, constante, omitido, ErrorExcel, ErrorCOM

# ---------------------------------------------------------------- tipos de Windows

struct GUID
    a::UInt32
    b::UInt16
    c::UInt16
    d::NTuple{8,UInt8}
end

const IID_NULO = GUID(0, 0, 0, ntuple(_ -> 0x00, 8))
const IID_IDispatch = GUID(0x00020400, 0, 0, (0xC0, 0, 0, 0, 0, 0, 0, 0x46))

"El VARIANT de COM en 64 bits: el tipo y 16 bytes de contenido."
struct Variant
    vt::UInt16
    r1::UInt16
    r2::UInt16
    r3::UInt16
    x::UInt64
    y::UInt64
end
Variant(vt, x=UInt64(0)) = Variant(vt, 0, 0, 0, x, 0)

struct DispParams
    args::Ptr{Variant}
    nombrados::Ptr{Int32}
    n::UInt32
    nnombrados::UInt32
end

struct ExcepInfo
    codigo::UInt16
    reservado::UInt16
    fuente::Ptr{UInt16}
    descripcion::Ptr{UInt16}
    ayuda::Ptr{UInt16}
    contexto::UInt32
    p1::Ptr{Cvoid}
    p2::Ptr{Cvoid}
    scode::Int32
end

struct Limite
    n::UInt32
    base::Int32
end

const VT_EMPTY, VT_NULL, VT_I2, VT_I4, VT_R4, VT_R8 = 0x0000, 0x0001, 0x0002, 0x0003, 0x0004, 0x0005
const VT_CY, VT_DATE, VT_BSTR, VT_DISPATCH, VT_ERROR = 0x0006, 0x0007, 0x0008, 0x0009, 0x000a
const VT_BOOL, VT_VARIANT, VT_UNKNOWN, VT_DECIMAL = 0x000b, 0x000c, 0x000d, 0x000e
const VT_I1, VT_UI1, VT_UI2, VT_UI4, VT_I8, VT_UI8 = 0x0010, 0x0011, 0x0012, 0x0013, 0x0014, 0x0015
const VT_INT, VT_UINT, VT_PTR, VT_ARRAY, VT_BYREF = 0x0016, 0x0017, 0x001a, 0x2000, 0x4000

const METODO, LEER, PONER, PONERREF = 0x0001, 0x0002, 0x0004, 0x0008

# ---------------------------------------------------------------- errores

struct ErrorCOM <: Exception
    codigo::UInt32
    mensaje::String
end
Base.showerror(io::IO, e::ErrorCOM) =
    print(io, "Excel: ", e.mensaje, " (0x", string(e.codigo; base=16, pad=8), ")")

"Lo que hay en una celda con error, como `#N/A`."
struct ErrorExcel
    codigo::Int
end
const ERRORES = Dict(2000 => "#NULL!", 2007 => "#DIV/0!", 2015 => "#VALUE!", 2023 => "#REF!",
    2029 => "#NAME?", 2036 => "#NUM!", 2042 => "#N/A", 2045 => "#SPILL!", 2050 => "#CALC!")
Base.show(io::IO, e::ErrorExcel) = print(io, get(ERRORES, e.codigo, "#ERROR $(e.codigo)"))

function texto_error(hr)
    buf = Vector{UInt16}(undef, 1024)
    n = ccall((:FormatMessageW, "kernel32"), stdcall, UInt32,
        (UInt32, Ptr{Cvoid}, UInt32, UInt32, Ptr{UInt16}, UInt32, Ptr{Cvoid}),
        0x1200, C_NULL, hr, 0, buf, length(buf), C_NULL)
    n == 0 ? "error de COM" : strip(transcode(String, buf[1:n]))
end

falla(hr) = throw(ErrorCOM(hr % UInt32, texto_error(hr % UInt32)))
revisar(hr) = hr < 0 ? falla(hr) : hr

# ---------------------------------------------------------------- llamadas por la vtable

"Dirección del método `i` (desde 0) de una interfaz COM."
metodo(p::Ptr{Cvoid}, i) = unsafe_load(unsafe_load(Ptr{Ptr{Ptr{Cvoid}}}(p)), i + 1)
soltar(p::Ptr{Cvoid}) =
    p == C_NULL || ccall(metodo(p, 2), stdcall, UInt32, (Ptr{Cvoid},), p)

liberar_bstr(p) = ccall((:SysFreeString, "oleaut32"), stdcall, Cvoid, (Ptr{UInt16},), p)
function leer_bstr(p::Ptr{UInt16})
    p == C_NULL && return ""
    n = ccall((:SysStringLen, "oleaut32"), stdcall, UInt32, (Ptr{UInt16},), p)
    transcode(String, unsafe_wrap(Array, p, n))
end
function crear_bstr(s::AbstractString)
    u = transcode(UInt16, String(s))
    p = ccall((:SysAllocStringLen, "oleaut32"), stdcall, Ptr{UInt16},
        (Ptr{UInt16}, UInt32), u, length(u))
    p == C_NULL ? throw(OutOfMemoryError()) : p
end

# ---------------------------------------------------------------- objetos

"Un miembro (propiedad o método) según la biblioteca de tipos."
struct Miembro
    nombre::String
    id::Int32
    clases::UInt16      # METODO | LEER | PONER | PONERREF
    obligatorios::Int
    parametros::Int
    objeto::Bool        # si al leerlo regresa un objeto
end

struct Tipo
    nombre::String
    miembros::Dict{String,Miembro}
end

"Un objeto de Excel: un libro, una hoja, un rango..."
mutable struct Objeto
    ptr::Ptr{Cvoid}
    tipo::Union{Nothing,Tipo}
    origen::Any         # (padre, miembro) si el miembro acepta argumentos: r.Offset(1, 0)
    function Objeto(ptr)
        ptr == C_NULL && error("Excel regresó un objeto vacío")
        finalizer(o -> soltar(getfield(o, :ptr)), new(ptr, nothing, nothing))
    end
end

"Un método, o una propiedad que necesita argumentos, en espera de sus paréntesis."
mutable struct Pendiente
    const objeto::Objeto
    const miembro::Miembro
    const creado::Float64
    usado::Bool
    function Pendiente(o, m)
        p = new(o, m, time(), false)
        # A una propiedad sin paréntesis no le pasa nada; un método se quedaría sin hacer.
        m.clases & LEER == 0 && esperar_parentesis(p)
        p
    end
end

# En VBA `wb.Save` guarda; aquí le faltan los paréntesis y no haría nada. Julia no avisa,
# así que se anota cada método y, si en un segundo nadie lo llamó, se dice.
const ESPERANDO = Pendiente[]
const CANDADO = ReentrantLock()
const RELOJ = Ref(false)        # si ya hay una revisión programada

function esperar_parentesis(p)
    lock(CANDADO) do
        push!(ESPERANDO, p)
        RELOJ[] || (RELOJ[] = true; Timer(_ -> revisar_parentesis(), 1))
    end
end

function usar(p::Pendiente)
    getfield(p, :usado) && return
    setfield!(p, :usado, true)
    getfield(p, :miembro).clases & LEER == 0 || return
    lock(CANDADO) do
        i = findlast(q -> q === p, ESPERANDO)
        i === nothing || deleteat!(ESPERANDO, i)
    end
end

function revisar_parentesis(; todos=false)
    olvidados = lock(CANDADO) do
        viejo(p) = todos || time() - getfield(p, :creado) >= 0.9
        x = filter(viejo, ESPERANDO)
        filter!(!viejo, ESPERANDO)
        RELOJ[] = !isempty(ESPERANDO)
        RELOJ[] && Timer(_ -> revisar_parentesis(), 1)
        x
    end
    for p in olvidados
        n = getfield(p, :miembro).nombre
        @warn "$n no se ejecutó: le faltan los paréntesis, $n()" _module = nothing _file = nothing _line = nothing
    end
end

struct Omitido end
"Argumento opcional que se salta: `h.Range(\"A1\").Sort(omitido, ...)`."
const omitido = Omitido()

# ---------------------------------------------------------------- Julia -> VARIANT

const DIA_CERO = DateTime(1899, 12, 30)
const MS_DIA = 86_400_000

bits(x::Float64) = reinterpret(UInt64, x)
variante(x::Variant) = x
variante(::Union{Nothing,Missing}) = Variant(VT_EMPTY)
variante(::Omitido) = Variant(VT_ERROR, UInt64(0x80020004))
variante(x::Bool) = Variant(VT_BOOL, x ? UInt64(0xffff) : UInt64(0))
variante(x::Integer) = typemin(Int32) <= x <= typemax(Int32) ?
    Variant(VT_I4, UInt64(reinterpret(UInt32, Int32(x)))) : variante(Float64(x))
# NaN e Inf no caben en una celda: quedan como #NUM!
variante(x::Real) = (f = Float64(x); isfinite(f) ? Variant(VT_R8, bits(f)) : variante(ErrorExcel(2036)))
variante(x::DateTime) = Variant(VT_DATE, bits(Dates.value(x - DIA_CERO) / MS_DIA))
variante(x::Date) = variante(DateTime(x))
variante(x::Time) = Variant(VT_DATE, bits(Dates.value(x) / 8.64e13))
variante(x::Union{AbstractString,Symbol,AbstractChar}) =
    Variant(VT_BSTR, UInt64(UInt(crear_bstr(string(x)))))
variante(x::ErrorExcel) = Variant(VT_ERROR, UInt64(0x800a0000 + x.codigo))
variante(x::Objeto) = Variant(VT_DISPATCH, UInt64(UInt(getfield(x, :ptr))))
variante(x::Pendiente) = (usar(x); error("a $(x.miembro.nombre) le faltan sus paréntesis"))
variante(x::AbstractVector) = variante(reshape(x, :, 1))      # un vector es una columna
variante(x) = error("no sé pasar a Excel un valor de tipo $(typeof(x))")

function variante(m::AbstractMatrix)
    isempty(m) && error("no se puede pasar a Excel una matriz vacía")
    numeros = eltype(m) <: AbstractFloat && all(isfinite, m)
    vt = numeros ? VT_R8 : VT_VARIANT
    lim = [Limite(size(m, 1), 1), Limite(size(m, 2), 1)]
    sa = ccall((:SafeArrayCreate, "oleaut32"), stdcall, Ptr{Cvoid},
        (UInt16, UInt32, Ptr{Limite}), vt, 2, lim)
    sa == C_NULL && throw(OutOfMemoryError())
    try
        # Los dos guardan por columnas: se copia en el mismo orden.
        numeros ? llenar(sa, Float64, m) : llenar(sa, Variant, m)
    catch
        ccall((:SafeArrayDestroy, "oleaut32"), stdcall, Int32, (Ptr{Cvoid},), sa)
        rethrow()
    end
    Variant(VT_ARRAY | vt, UInt64(UInt(sa)))
end

celda(::Type{Float64}, x) = Float64(x)
celda(::Type{Variant}, x) = variante(x)
celda(::Type{Variant}, ::Union{Objeto,AbstractArray}) =
    error("una celda no puede llevar un objeto ni otra matriz")

function con_datos(f, sa)
    p = Ref{Ptr{Cvoid}}(C_NULL)
    revisar(ccall((:SafeArrayAccessData, "oleaut32"), stdcall, Int32,
        (Ptr{Cvoid}, Ptr{Ptr{Cvoid}}), sa, p))
    try
        f(p[])
    finally
        ccall((:SafeArrayUnaccessData, "oleaut32"), stdcall, Int32, (Ptr{Cvoid},), sa)
    end
end
llenar(sa, ::Type{T}, m) where {T} = con_datos(sa) do p
    for (i, x) in enumerate(m)
        unsafe_store!(Ptr{T}(p), celda(T, x), i)
    end
end

"Suelta lo que creó `variante`; los objetos no, porque son de quien los pasó."
function limpiar(v::Variant)
    (v.vt == VT_BSTR || v.vt & VT_ARRAY != 0) || return
    limpiar_todo(v)
end
limpiar_todo(v::Variant) =
    ccall((:VariantClear, "oleaut32"), stdcall, Int32, (Ptr{Variant},), Ref(v))

# ---------------------------------------------------------------- VARIANT -> Julia

function fecha(x::Float64)
    DIA_CERO + Millisecond(round(Int, x * MS_DIA))
end

"Valor de Julia de un VARIANT. `propio`: si el objeto que trae pasa a ser nuestro."
function valor(v::Variant; propio=true)
    vt, x = v.vt, v.x
    vt == VT_R8 && return reinterpret(Float64, x)
    vt == VT_BSTR && return leer_bstr(Ptr{UInt16}(UInt(x)))
    (vt == VT_EMPTY || vt == VT_NULL) && return missing
    vt == VT_BOOL && return x % UInt16 != 0
    (vt == VT_I4 || vt == VT_INT) && return Int(x % Int32)
    vt == VT_I2 && return Int(x % Int16)
    vt == VT_DATE && return fecha(reinterpret(Float64, x))
    vt == VT_CY && return (x % Int64) / 10_000
    if vt == VT_ERROR
        return x % UInt32 == 0x80020004 ? missing : ErrorExcel(Int(x % UInt16))
    end
    if vt == VT_DISPATCH
        x == 0 && return nothing
        p = Ptr{Cvoid}(UInt(x))
        propio || ccall(metodo(p, 1), stdcall, UInt32, (Ptr{Cvoid},), p)
        return Objeto(p)
    end
    vt == VT_R4 && return Float64(reinterpret(Float32, x % UInt32))
    vt == VT_I1 && return Int(x % Int8)
    vt == VT_UI1 && return Int(x % UInt8)
    vt == VT_UI2 && return Int(x % UInt16)
    (vt == VT_UI4 || vt == VT_UINT) && return Int(x % UInt32)
    vt == VT_I8 && return x % Int64
    vt == VT_UI8 && return x
    vt & VT_ARRAY != 0 && vt & VT_BYREF == 0 && return matriz(Ptr{Cvoid}(UInt(x)), vt & 0x0fff)
    error("tipo de COM sin convertir: 0x$(string(vt; base=16))")
end

function matriz(sa, vt)
    nd = ccall((:SafeArrayGetDim, "oleaut32"), stdcall, UInt32, (Ptr{Cvoid},), sa)
    dims = map(1:nd) do d
        a, b = Ref{Int32}(0), Ref{Int32}(0)
        revisar(ccall((:SafeArrayGetLBound, "oleaut32"), stdcall, Int32,
            (Ptr{Cvoid}, UInt32, Ptr{Int32}), sa, d, a))
        revisar(ccall((:SafeArrayGetUBound, "oleaut32"), stdcall, Int32,
            (Ptr{Cvoid}, UInt32, Ptr{Int32}), sa, d, b))
        Int(b[] - a[] + 1)
    end
    con_datos(sa) do p
        n = prod(dims)
        if vt == VT_VARIANT
            q = Ptr{Variant}(p)
            datos = Any[valor(unsafe_load(q, i); propio=false) for i in 1:n]
            reshape(identity.(datos), dims...)      # identity. ajusta el tipo: Float64, String...
        elseif vt == VT_R8
            reshape([unsafe_load(Ptr{Float64}(p), i) for i in 1:n], dims...)
        else
            error("matriz de COM sin convertir: 0x$(string(vt; base=16))")
        end
    end
end

# ---------------------------------------------------------------- Invoke

"Segundos que se espera a un Excel ocupado (por ejemplo, con una celda en edición)."
const ESPERA = Ref(10.0)

# Rechazada, reintentar más tarde, y la que da Excel mientras se edita una celda.
ocupado(hr) = hr % UInt32 in (0x80010001, 0x8001010a, 0x800ac472)

"Repite `f` mientras Excel esté ocupado; `f` regresa el código de COM y lo que haga falta."
function insistir(f)
    limite = time() + ESPERA[]
    while true
        r = f()
        ocupado(first(r)) || return r
        time() < limite || throw(ErrorCOM(first(r) % UInt32,
            "está ocupado; ¿hay una celda en edición o un aviso abierto?"))
        sleep(0.05)
    end
end

function invocar(o::Objeto, id, clase, args, ids=Int32[]; nombre="")
    # COM quiere los argumentos al revés y los que llevan nombre al principio.
    vs = Variant[]
    try
        for a in args
            push!(vs, variante(a))
        end
        hr, res, desc = insistir() do
            hr, res, ex = GC.@preserve o args invocar_una(getfield(o, :ptr), id, clase, vs, ids)
            desc = leer_bstr(ex.descripcion)
            foreach(liberar_bstr, (ex.fuente, ex.descripcion, ex.ayuda))
            hr % UInt32 == 0x80020009 ? ex.scode : hr, res, desc    # DISP_E_EXCEPTION
        end
        hr >= 0 && return entregar(res)
        texto = !isempty(desc) ? desc : hr % UInt32 == 0x800a03ec ?
            "Excel no aceptó la operación o sus argumentos" : texto_error(hr % UInt32)
        throw(ErrorCOM(hr % UInt32, isempty(nombre) ? texto : "$nombre: $texto"))
    finally
        foreach(limpiar, vs)
    end
end

function entregar(v::Variant)
    v.vt == VT_DISPATCH && return valor(v)      # el objeto pasa a ser nuestro
    try
        valor(v)
    finally
        limpiar_todo(v)
    end
end

"""
Deja correr al recolector de memoria mientras Excel responde. Sin esto habría bloqueo mutuo:
Excel espera a que Julia atienda un evento, y Julia, a que Excel termine esta llamada.
La llamada debe llevar solo punteros y números ya preparados.
"""
macro sin_frenar(llamada)
    quote
        estado = ccall(:jl_gc_safe_enter, Int8, ())
        r = $(esc(llamada))
        ccall(:jl_gc_safe_leave, Cvoid, (Int8,), estado)
        r
    end
end

function invocar_una(ptr, id, clase, vs, ids)
    res = Ref(Variant(VT_EMPTY))
    ex = Ref(ExcepInfo(0, 0, C_NULL, C_NULL, C_NULL, 0, C_NULL, C_NULL, 0))
    malo, iid = Ref{UInt32}(0), Ref(IID_NULO)
    dp = Ref(DispParams(pointer(vs), pointer(ids), length(vs), length(ids)))
    GC.@preserve vs ids res ex malo iid dp begin
        f, i, c = metodo(ptr, 6), Int32(id), UInt16(clase)
        p1, p2 = Base.unsafe_convert(Ptr{GUID}, iid), Base.unsafe_convert(Ptr{DispParams}, dp)
        p3, p4 = Base.unsafe_convert(Ptr{Variant}, res), Base.unsafe_convert(Ptr{ExcepInfo}, ex)
        p5 = Base.unsafe_convert(Ptr{UInt32}, malo)
        yo = get(task_local_storage(), :ExcelVivo, C_NULL)      # ver eventos.jl
        marcar_propia(Ptr{Oyente}(yo))
        hr = @sin_frenar ccall(f, stdcall, Int32,
            (Ptr{Cvoid}, Int32, Ptr{GUID}, UInt32, UInt16, Ptr{DispParams}, Ptr{Variant},
                Ptr{ExcepInfo}, Ptr{UInt32}),
            ptr, i, p1, 0x00000409, c, p2, p3, p4, p5)
        desmarcar_propia(Ptr{Oyente}(yo))
    end
    hr, res[], ex[]
end

"Números internos de un miembro y de sus argumentos con nombre."
function identificar(o::Objeto, nombres)
    textos = [push!(transcode(UInt16, String(n)), 0x0000) for n in nombres]
    ids = zeros(Int32, length(textos))
    p = getfield(o, :ptr)
    hr = GC.@preserve textos o insistir() do
        ps = [pointer(t) for t in textos]
        ccall(metodo(p, 5), stdcall, Int32,
            (Ptr{Cvoid}, Ptr{GUID}, Ptr{Ptr{UInt16}}, UInt32, UInt32, Ptr{Int32}),
            p, Ref(IID_NULO), ps, length(ps), 1033, ids)
    end
    hr >= 0 && return ids
    hr % UInt32 == 0x80020006 || falla(hr)
    malos = [String(n) for (n, i) in zip(nombres, ids) if i == -1]
    error("Excel no conoce $(join(malos, ", ")) en $(join(nombres, ", "))")
end

function llamar(o::Objeto, m::Miembro, args, kw)
    clase = m.clases & (METODO | LEER)
    isempty(kw) && return invocar(o, m.id, clase, reverse(args); m.nombre)
    ids = identificar(o, (m.nombre, keys(kw)...))[2:end]
    invocar(o, m.id, clase, (values(values(kw))..., reverse(args)...), ids; m.nombre)
end

# ---------------------------------------------------------------- biblioteca de tipos

const TIPOS = Dict{GUID,Tipo}()

function salida(p::Ptr{Cvoid}, i, args...)
    r = Ref{Ptr{Cvoid}}(C_NULL)
    hr = if isempty(args)
        ccall(metodo(p, i), stdcall, Int32, (Ptr{Cvoid}, Ptr{Ptr{Cvoid}}), p, r)
    else
        ccall(metodo(p, i), stdcall, Int32, (Ptr{Cvoid}, UInt32, Ptr{Ptr{Cvoid}}), p, args[1], r)
    end
    revisar(hr)
    r[]
end
campo(T, p, d) = unsafe_load(Ptr{T}(p + d))

function info_tipo(o::Objeto)
    p, r = getfield(o, :ptr), Ref{Ptr{Cvoid}}(C_NULL)
    revisar(insistir(() -> ccall(metodo(p, 4), stdcall, Int32,
        (Ptr{Cvoid}, UInt32, UInt32, Ptr{Ptr{Cvoid}}), p, 0, 1033, r)))
    r[]
end

function nombre_de(ti, id)
    r = Ref{Ptr{UInt16}}(C_NULL)
    revisar(ccall(metodo(ti, 12), stdcall, Int32,
        (Ptr{Cvoid}, Int32, Ptr{Ptr{UInt16}}, Ptr{Cvoid}, Ptr{Cvoid}, Ptr{Cvoid}),
        ti, id, r, C_NULL, C_NULL, C_NULL))
    s = leer_bstr(r[])
    liberar_bstr(r[])
    s
end

"Datos generales de un tipo: identificador, clase, cuántas funciones y cuántas variables."
function atributos(ti)
    a = salida(ti, 3)
    r = (guid=campo(GUID, a, 0), clase=campo(Int32, a, 44),
        funciones=Int(campo(UInt16, a, 48)), variables=Int(campo(UInt16, a, 50)))
    ccall(metodo(ti, 19), stdcall, Cvoid, (Ptr{Cvoid}, Ptr{Cvoid}), ti, a)
    r
end

function leer_miembro(ti, i)
    f = salida(ti, 5, i)
    try
        id = campo(Int32, f, 0)
        params = campo(Ptr{Cvoid}, f, 16)
        n = Int(campo(Int16, f, 36))
        opcionales = count(k -> campo(UInt16, params + 32k, 24) & 0x30 != 0, 0:n-1)
        vt = campo(UInt16, f, 56)
        Miembro(nombre_de(ti, id), id, campo(Int32, f, 28) % UInt16, n - opcionales, n,
            vt == VT_DISPATCH || vt == VT_PTR)
    finally
        ccall(metodo(ti, 20), stdcall, Cvoid, (Ptr{Cvoid}, Ptr{Cvoid}), ti, f)
    end
end

function leer_tipo(ti, funciones)
    d = Dict{String,Miembro}()
    for i in 0:funciones-1
        m = leer_miembro(ti, i)
        k = lowercase(m.nombre)
        v = get(d, k, nothing)
        # Leer y poner vienen por separado: se juntan, con los parámetros de la lectura.
        d[k] = v === nothing ? m :
            (m.clases & (LEER | METODO) != 0 ?
                Miembro(m.nombre, m.id, m.clases | v.clases, m.obligatorios, m.parametros, m.objeto) :
                Miembro(v.nombre, v.id, m.clases | v.clases, v.obligatorios, v.parametros, v.objeto))
    end
    Tipo(lstrip(nombre_de(ti, -1), '_'), d)
end

function tipo(o::Objeto)
    t = getfield(o, :tipo)
    t === nothing || return t
    ti = GC.@preserve o info_tipo(o)
    try
        a = atributos(ti)
        t = get!(() -> leer_tipo(ti, a.funciones), TIPOS, a.guid)
    finally
        soltar(ti)
    end
    setfield!(o, :tipo, t)
end

# xlUp, xlDescending, rgbRed...: con su nombre, como en VBA.
include("constantes.jl")

"""
    constante(:xlUp)

El valor de una constante a partir de su nombre. Para escribirla en el código basta `xlUp`.
"""
constante(s::Symbol) = occursin(r"^(xl|rgb|mso)[A-Z0-9]", String(s)) && isdefined(ExcelVivo, s) ?
    getfield(ExcelVivo, s)::Int : error("Excel no tiene la constante $s")

# ---------------------------------------------------------------- la sintaxis de VBA

function miembro(o::Objeto, s::Symbol)
    t = tipo(o)
    get(t.miembros, lowercase(String(s))) do
        # Lo que no está en la biblioteca, como los controles de una hoja.
        try
            Miembro(String(s), only(identificar(o, (s,))), LEER | PONER, 0, 0, false)
        catch e
            e isa ErrorException || rethrow()
            error("$(t.nombre) no tiene «$s»")
        end
    end
end

function Base.getproperty(o::Objeto, s::Symbol)
    m = miembro(o, s)
    (m.clases & LEER == 0 || m.obligatorios > 0) && return Pendiente(o, m)
    v = llamar(o, m, (), (;))
    # r.Offset ya es un rango, pero r.Offset(1, 0) debe volver a preguntarle a r.
    v isa Objeto && m.parametros > 0 && setfield!(v, :origen, (o, m))
    v isa String && m.nombre in ("Address", "AddressLocal") ? Direccion(v, o, m) : v
end

"El texto de `r.Address`, que también acepta argumentos: `r.Address(false, false)`."
struct Direccion <: AbstractString
    texto::String
    objeto::Objeto
    miembro::Miembro
end
(d::Direccion)(args...; kw...) = llamar(d.objeto, d.miembro, args, kw)
Base.ncodeunits(d::Direccion) = ncodeunits(d.texto)
Base.codeunit(d::Direccion) = codeunit(d.texto)
Base.codeunit(d::Direccion, i::Integer) = codeunit(d.texto, i)
Base.isvalid(d::Direccion, i::Integer) = isvalid(d.texto, i)
Base.iterate(d::Direccion, i::Integer=1) = iterate(d.texto, i)
Base.String(d::Direccion) = d.texto

function Base.setproperty!(o::Objeto, s::Symbol, v)
    m = miembro(o, s)
    m.clases & (PONER | PONERREF) == 0 && error("$(tipo(o).nombre).$(m.nombre) es de solo lectura")
    clase = m.clases & PONER != 0 ? PONER : PONERREF
    invocar(o, m.id, clase, (v,), Int32[-3]; m.nombre)
    v
end

(p::Pendiente)(args...; kw...) = (usar(p); llamar(p.objeto, p.miembro, args, kw))
Base.getproperty(p::Pendiente, s::Symbol) = s in (:objeto, :miembro) ? getfield(p, s) :
    error("a $(getfield(p, :miembro).nombre) le faltan sus paréntesis antes de .$s")

"Con argumentos y sin nombre: la propiedad por omisión, como `wb.Worksheets(\"Hoja1\")`."
function (o::Objeto)(args...; kw...)
    isempty(args) && isempty(kw) && return o
    origen = getfield(o, :origen)
    origen === nothing || return llamar(origen[1], origen[2], args, kw)
    llamar(o, Miembro(tipo(o).nombre, 0, METODO | LEER, 0, 0, false), args, kw)
end

Base.getindex(x::Union{Objeto,Pendiente}, i...) = x(i...)
Base.setindex!(x::Union{Objeto,Pendiente}, v, i...) = (x(i...).Value = v)
Base.length(o::Objeto) = o.Count
Base.iterate(o::Objeto, i=1) = i > length(o) ? nothing : (o(i), i + 1)
Base.eltype(::Type{Objeto}) = Any

Base.propertynames(o::Objeto, privado::Bool=false) =
    sort!([Symbol(m.nombre) for m in values(tipo(o).miembros)])
Base.show(io::IO, o::Objeto) = print(io, "Excel.", tipo(o).nombre)
Base.show(io::IO, p::Pendiente) = print(io, "Excel.", tipo(p.objeto).nombre, ".", p.miembro.nombre, "(…)")

# ---------------------------------------------------------------- datos completos

"""
    poner(rango, datos; encabezado=true)

Escribe una matriz, un vector (como columna) o una tabla (`DataFrame`) desde la primera
celda de `rango`, y regresa el rango que ocupó. `encabezado` solo cuenta en las tablas.
"""
poner(r::Objeto, x; encabezado=true) = poner(r, a_matriz(x, encabezado))
poner(r::Objeto, x::AbstractVector; encabezado=true) =
    es_tabla(x) ? poner(r, a_matriz(x, encabezado)) : poner(r, reshape(x, :, 1))
function poner(r::Objeto, m::AbstractMatrix; encabezado=true)
    destino = r.Cells(1, 1).Resize(size(m)...)
    destino.Value = m
    destino
end

"Matriz de una tabla; la define la extensión de Tables."
function a_matriz end
es_tabla(x) = eltype(x) <: NamedTuple       # las filas de Tables.rowtable

"""
    tabla(rango)

Las columnas de `rango`, con la primera fila como nombres: `DataFrame(tabla(r))`.
Con una sola celda toma toda la tabla que la rodea (`CurrentRegion`).
"""
function tabla(r::Objeto)
    r.CountLarge == 1 && (r = r.CurrentRegion)
    m = r.Value
    m isa AbstractMatrix && size(m, 1) > 1 || error("una tabla necesita nombres y al menos una fila")
    nombres = [nombre_columna(m[1, j], j) for j in axes(m, 2)]
    allunique(nombres) || error("hay nombres de columna repetidos: $(join(nombres, ", "))")
    NamedTuple{Tuple(nombres)}(Tuple(identity.(m[2:end, j]) for j in axes(m, 2)))
end
nombre_columna(::Missing, j) = Symbol("Columna", j)
nombre_columna(x::Float64, _) = Symbol(isinteger(x) ? Int(x) : x)
nombre_columna(x, _) = Symbol(x)

"""
    pedir(objeto, :Propiedad, argumentos...)

Una propiedad con argumentos opcionales, cuando sin ellos ya regresa su valor:
`pedir(xl, :International, xlDecimalSeparator)`. `r.Address(false, false)` no lo necesita.
"""
pedir(o::Objeto, s::Symbol, args...; kw...) = llamar(o, miembro(o, s), args, kw)

# ---------------------------------------------------------------- encontrar Excel

function iniciar_com()
    # MTA: sirve desde cualquier hilo de Julia, también cuando el recolector suelta objetos.
    hr = ccall((:CoInitializeEx, "ole32"), stdcall, Int32, (Ptr{Cvoid}, UInt32), C_NULL, 0)
    hr % UInt32 == 0x80010106 || revisar(hr)
end

function clase_excel()
    g = Ref(IID_NULO)
    revisar(ccall((:CLSIDFromProgID, "ole32"), stdcall, Int32, (Cwstring, Ptr{GUID}),
        "Excel.Application", g))
    g[]
end

buscar(padre, clase, tras=C_NULL) = ccall((:FindWindowExW, "user32"), stdcall, Ptr{Cvoid},
    (Ptr{Cvoid}, Ptr{Cvoid}, Cwstring, Ptr{Cvoid}), padre, tras, clase, C_NULL)

"El Excel dueño de una ventana principal, o `nothing` si no tiene libros abiertos."
function desde_ventana(w)
    libro = buscar(buscar(w, "XLDESK"), "EXCEL7")
    libro == C_NULL && return nothing
    r = Ref{Ptr{Cvoid}}(C_NULL)
    hr = ccall((:AccessibleObjectFromWindow, "oleacc"), stdcall, Int32,
        (Ptr{Cvoid}, UInt32, Ptr{GUID}, Ptr{Ptr{Cvoid}}), libro, 0xfffffff0, Ref(IID_IDispatch), r)
    hr < 0 || r[] == C_NULL ? nothing : Objeto(r[]).Application
end

"El Excel que ya está abierto, o `nothing`."
function activo()
    r = Ref{Ptr{Cvoid}}(C_NULL)
    hr = ccall((:GetActiveObject, "oleaut32"), stdcall, Int32,
        (Ptr{GUID}, Ptr{Cvoid}, Ptr{Ptr{Cvoid}}), Ref(clase_excel()), C_NULL, r)
    if hr >= 0
        d = Ref{Ptr{Cvoid}}(C_NULL)
        hr = ccall(metodo(r[], 0), stdcall, Int32,
            (Ptr{Cvoid}, Ptr{GUID}, Ptr{Ptr{Cvoid}}), r[], Ref(IID_IDispatch), d)
        soltar(r[])
        hr >= 0 && return Objeto(d[])
    end
    # Recién abierto no aparece en la lista de COM hasta perder el foco: se busca su ventana.
    w = buscar(C_NULL, "XLMAIN")
    while w != C_NULL
        x = desde_ventana(w)
        x === nothing || return x
        w = buscar(C_NULL, "XLMAIN", w)
    end
    nothing
end

function abrir()
    r = Ref{Ptr{Cvoid}}(C_NULL)
    revisar(ccall((:CoCreateInstance, "ole32"), stdcall, Int32,
        (Ptr{GUID}, Ptr{Cvoid}, UInt32, Ptr{GUID}, Ptr{Ptr{Cvoid}}),
        Ref(clase_excel()), C_NULL, 4, Ref(IID_IDispatch), r))
    Objeto(r[])
end

"""
    excel(; nuevo=false)

El Excel que está abierto; si no hay ninguno, lo abre con un libro en blanco.
Con `nuevo=true` abre otro, aparte y oculto (`xl.Visible = true`).
"""
excel(; nuevo=false) = obtener(nuevo, true)

function obtener(nuevo, en_blanco)
    Sys.iswindows() || error("ExcelVivo solo funciona en Windows, con Excel instalado")
    iniciar_com()
    xl = nuevo ? abrir() : activo()
    if !nuevo && (xl === nothing || !xl.Visible)
        # Oculto y sin libros: es el que cerraste con la X mientras Julia lo usaba, y sirve.
        # Oculto y con libros es de otro programa: no se toca.
        (xl === nothing || xl.Workbooks.Count > 0) && (xl = abrir())
        # UserControl: queda abierto al salir de Julia, como si lo abrieras a mano.
        xl.Visible = true
        xl.UserControl = true
        en_blanco && xl.Workbooks.Add()
    end
    xl
end

"""
    libro(joinpath(@__DIR__, "ventas.xlsx"))

El libro de ese archivo: lo usa si ya está abierto, lo abre si existe y, si no, lo crea.
También abre Excel si hace falta.
"""
function libro(ruta; xl=obtener(false, false))
    ruta = replace(abspath(ruta), '/' => '\\')
    for wb in xl.Workbooks
        lowercase(wb.FullName) == lowercase(ruta) && return wb
    end
    isfile(ruta) && return xl.Workbooks.Open(ruta)
    wb = xl.Workbooks.Add()
    wb.SaveAs(ruta; FileFormat=xlOpenXMLWorkbook)
    wb
end


# ---------------------------------------------------------------- eventos

include("eventos.jl")

end
