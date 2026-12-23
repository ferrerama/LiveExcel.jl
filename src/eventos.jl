# Eventos: Excel llama a un objeto COM hecho aquí cada vez que cambia una hoja.
#
# La llamada llega por un hilo de Windows ajeno a Julia y Excel se queda esperando a que
# termine. Por eso solo despierta a una tarea de Julia (uv_async_send) y regresa; la tarea
# lee el rango y, si cambió, llama a la función del usuario.
#
# Si el cambio lo causó esa misma función, no se avisa: se llamaría a sí misma sin fin. Para
# saberlo, COM da a cada llamada un identificador de origen, y el evento que provoca una
# llamada nuestra trae el mismo. Lo que alguien escriba a mano mientras tanto trae otro.

const IID_IUnknown = GUID(0, 0, 0, (0xC0, 0, 0, 0, 0, 0, 0, 0x46))
const IID_HojaEventos = GUID(0x00024411, 0, 0, (0xC0, 0, 0, 0, 0, 0, 0, 0x46))
const IID_Conexiones = GUID(0xB196B284, 0xBAB4, 0x101A,
    (0xB6, 0x9C, 0x00, 0xAA, 0x00, 0x34, 0x1D, 0x07))

const CAMBIO, CALCULO = Int32(0x609), Int32(0x117)      # Worksheet_Change y _Calculate

"Lo que Excel ve como nuestro objeto: la vtable, y detrás lo que usa el evento."
struct Oyente
    vtable::Ptr{Ptr{Cvoid}}
    aviso::Ptr{Cvoid}       # a quién despertar
    ajenos::Int             # cambios que no causó la función del usuario
    propia::GUID            # origen de la llamada en curso de esa función, o nulo
    origen::GUID            # origen del evento que llega
end
lugar_de(yo, campo::Symbol) = (i = Base.fieldindex(Oyente, campo);
    Ptr{fieldtype(Oyente, i)}(yo + fieldoffset(Oyente, i)))
origen_actual(p::Ptr{GUID}) =
    ccall((:CoGetCurrentLogicalThreadId, "ole32"), stdcall, Int32, (Ptr{GUID},), p)

"Marca la llamada a Excel como hecha por la función de un vigilante."
function marcar_propia(yo::Ptr{Oyente})
    yo == C_NULL || origen_actual(lugar_de(yo, :propia))
    nothing
end
function desmarcar_propia(yo::Ptr{Oyente})
    yo == C_NULL || unsafe_store!(lugar_de(yo, :propia), IID_NULO)
    nothing
end

# Estas siete funciones no reservan memoria ni llaman a Excel. El objeto no se libera
# (56 bytes por vigilante), así que contar referencias no hace falta.
function oyente_interfaz(yo::Ptr{Cvoid}, iid::Ptr{GUID}, r::Ptr{Ptr{Cvoid}})::Int32
    g = unsafe_load(iid)
    si = g === IID_IUnknown || g === IID_IDispatch || g === IID_HojaEventos
    unsafe_store!(r, si ? yo : C_NULL)
    si ? Int32(0) : 0x80004002 % Int32
end
oyente_referencia(::Ptr{Cvoid})::UInt32 = UInt32(1)
function oyente_cuantos(::Ptr{Cvoid}, n::Ptr{UInt32})::Int32
    unsafe_store!(n, UInt32(0))
    Int32(0)
end
oyente_tipo(::Ptr{Cvoid}, ::UInt32, ::UInt32, ::Ptr{Cvoid})::Int32 = 0x80004001 % Int32
oyente_nombres(::Ptr{Cvoid}, ::Ptr{Cvoid}, ::Ptr{Cvoid}, ::UInt32, ::UInt32, ::Ptr{Cvoid})::Int32 =
    0x80004001 % Int32
function oyente_evento(yo::Ptr{Cvoid}, id::Int32, ::Ptr{Cvoid}, ::UInt32, ::UInt16,
    ::Ptr{Cvoid}, ::Ptr{Cvoid}, ::Ptr{Cvoid}, ::Ptr{Cvoid})::Int32
    if id == CAMBIO || id == CALCULO
        origen_actual(lugar_de(yo, :origen))
        o = unsafe_load(Ptr{Oyente}(yo))
        o.origen === o.propia && return Int32(0)
        unsafe_store!(lugar_de(yo, :ajenos), o.ajenos + 1)
        ccall(:uv_async_send, Int32, (Ptr{Cvoid},), o.aviso)
    end
    Int32(0)
end

const VTABLE = Ref{Ptr{Ptr{Cvoid}}}(C_NULL)
function vtable()
    VTABLE[] == C_NULL || return VTABLE[]
    p = Ptr{Ptr{Cvoid}}(Libc.malloc(7 * sizeof(Ptr{Cvoid})))
    ref = @cfunction(oyente_referencia, UInt32, (Ptr{Cvoid},))
    fs = (@cfunction(oyente_interfaz, Int32, (Ptr{Cvoid}, Ptr{GUID}, Ptr{Ptr{Cvoid}})), ref, ref,
        @cfunction(oyente_cuantos, Int32, (Ptr{Cvoid}, Ptr{UInt32})),
        @cfunction(oyente_tipo, Int32, (Ptr{Cvoid}, UInt32, UInt32, Ptr{Cvoid})),
        @cfunction(oyente_nombres, Int32,
            (Ptr{Cvoid}, Ptr{Cvoid}, Ptr{Cvoid}, UInt32, UInt32, Ptr{Cvoid})),
        @cfunction(oyente_evento, Int32, (Ptr{Cvoid}, Int32, Ptr{Cvoid}, UInt32, UInt16,
            Ptr{Cvoid}, Ptr{Cvoid}, Ptr{Cvoid}, Ptr{Cvoid})))
    for (i, f) in enumerate(fs)
        unsafe_store!(p, f, i)
    end
    VTABLE[] = p
end

"Lo que regresa `al_cambiar`: `close(v)` deja de vigilar y `wait(v)` espera a que termine."
mutable struct Vigilante
    lugar::String
    aviso::Base.AsyncCondition
    punto::Ptr{Cvoid}       # la conexión con la hoja
    recibo::UInt32
    yo::Ptr{Oyente}
    tarea::Task
    function Vigilante(lugar)
        aviso = Base.AsyncCondition()
        yo = Ptr{Oyente}(Libc.malloc(sizeof(Oyente)))
        unsafe_store!(yo, Oyente(vtable(), aviso.handle, 0, IID_NULO, IID_NULO))
        new(lugar, aviso, C_NULL, 0, yo)
    end
end
const VIGILANTES = Dict{String,Vigilante}()

function conectar(v::Vigilante, hoja::Objeto)
    c, p, recibo = Ref{Ptr{Cvoid}}(C_NULL), Ref{Ptr{Cvoid}}(C_NULL), Ref{UInt32}(0)
    h = getfield(hoja, :ptr)
    GC.@preserve hoja revisar(insistir(() -> ccall(metodo(h, 0), stdcall, Int32,
        (Ptr{Cvoid}, Ptr{GUID}, Ptr{Ptr{Cvoid}}), h, Ref(IID_Conexiones), c)))
    hr = insistir(() -> ccall(metodo(c[], 4), stdcall, Int32,
        (Ptr{Cvoid}, Ptr{GUID}, Ptr{Ptr{Cvoid}}), c[], Ref(IID_HojaEventos), p))
    soltar(c[])
    revisar(hr)
    yo = v.yo
    GC.@preserve recibo begin
        f, q, r = metodo(p[], 5), p[], Base.unsafe_convert(Ptr{UInt32}, recibo)
        hr = insistir(() -> @sin_frenar ccall(f, stdcall, Int32,
            (Ptr{Cvoid}, Ptr{Cvoid}, Ptr{UInt32}), q, yo, r))
    end
    hr < 0 && soltar(p[])
    revisar(hr)
    v.punto, v.recibo = p[], recibo[]
end

"""
    al_cambiar(f, rango)

Llama a `f(valor)` cada vez que cambia el valor de `rango`, también si es por una fórmula.

    al_cambiar(h.Range("B1:B5")) do x
        h.Range("D1").Value = sum(skipmissing(x))
    end

Funciona mientras Julia siga abierta; en un programa suelto, termina con `wait(...)`.
Volver a vigilar el mismo rango reemplaza al anterior.

`f` puede escribir en el rango que vigila: sus propios cambios no la vuelven a llamar.
"""
function al_cambiar(f, r::Objeto)
    lugar = pedir(r, :Address, External=true)
    haskey(VIGILANTES, lugar) && close(VIGILANTES[lugar])
    v = Vigilante(lugar)
    anterior = r.Value
    try
        conectar(v, r.Worksheet)
    catch
        close(v.aviso)
        rethrow()
    end
    VIGILANTES[lugar] = v
    v.tarea = @async vigilar(f, v, r, anterior)
    @async revisar_cierre(v, r)
    v
end

function vigilar(f, v, r, anterior)
    pendiente = false
    while isopen(v)
        try
            pendiente ? sleep(0.2) : wait(v.aviso)
            pendiente = false
            ajenos = unsafe_load(lugar_de(v.yo, :ajenos))
            nuevo = r.Value
            isequal(nuevo, anterior) && continue
            anterior = nuevo
            try
                task_local_storage(() -> Base.invokelatest(f, nuevo), :ExcelVivo, v.yo)
            finally
                # Lo que f cambió en el rango ya está visto, salvo que alguien más escribiera.
                x = r.Value
                unsafe_load(lugar_de(v.yo, :ajenos)) == ajenos && (anterior = x)
            end
        catch e
            isopen(v) || break
            if e isa ErrorCOM && ocupado(e.codigo)
                # Alguien está escribiendo en otra celda: se repite cuando acabe.
                pendiente, anterior = true, Omitido()
            elseif e isa ErrorCOM && desconectado(r)
                close(v)
            else
                @error "al_cambiar $(v.lugar)" exception = (e, catch_backtrace())
            end
        end
    end
end

"Si ya no existe el rango: se cerró Excel o el libro, o se borró la hoja."
function desconectado(r)
    try
        r.Row
        false
    catch e
        e isa ErrorCOM && !ocupado(e.codigo)
    end
end

"Al cerrar un libro no llega ningún aviso: se pregunta cada 2 s si el rango sigue ahí."
function revisar_cierre(v, r)
    while (sleep(2); isopen(v))
        desconectado(r) || continue
        @info "Se cerró $(v.lugar): ya no se vigila"
        close(v)
    end
end

Base.isopen(v::Vigilante) = isopen(v.aviso)
Base.wait(v::Vigilante) = wait(v.tarea)
Base.show(io::IO, v::Vigilante) =
    print(io, isopen(v) ? "Vigilando " : "Sin vigilar ", v.lugar)
function Base.close(v::Vigilante)
    p, v.punto = v.punto, C_NULL
    if p != C_NULL
        f, n = metodo(p, 6), v.recibo       # Unadvise; si Excel ya se cerró, falla sin daño
        @sin_frenar ccall(f, stdcall, Int32, (Ptr{Cvoid}, UInt32), p, n)
        soltar(p)
    end
    get(VIGILANTES, v.lugar, nothing) === v && delete!(VIGILANTES, v.lugar)
    close(v.aviso)
end

__init__() = atexit() do
    revisar_parentesis(todos=true)
    foreach(close, collect(values(VIGILANTES)))
end
