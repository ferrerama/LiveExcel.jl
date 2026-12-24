# Events: Excel calls a COM object made here every time a sheet changes.
#
# The call arrives on a Windows thread foreign to Julia, and Excel waits for it to finish.
# So it only wakes up a Julia task (uv_async_send) and returns; the task reads the range
# and, if it changed, calls the user's function.
#
# If that same function caused the change, it is not notified: it would call itself forever.
# To know, COM gives each call an identifier of its origin, and an event caused by a call of
# ours carries the same one. What someone types by hand meanwhile carries another.

const IID_IUnknown = GUID(0, 0, 0, (0xC0, 0, 0, 0, 0, 0, 0, 0x46))
const IID_SheetEvents = GUID(0x00024411, 0, 0, (0xC0, 0, 0, 0, 0, 0, 0, 0x46))
const IID_Connections = GUID(0xB196B284, 0xBAB4, 0x101A,
    (0xB6, 0x9C, 0x00, 0xAA, 0x00, 0x34, 0x1D, 0x07))

const CHANGE, CALCULATE = Int32(0x609), Int32(0x117)      # Worksheet_Change and _Calculate

"What Excel sees as our object: the vtable, followed by what the event uses."
struct Sink
    vtable::Ptr{Ptr{Cvoid}}
    wakeup::Ptr{Cvoid}       # whom to wake up
    foreign::Int             # changes not caused by the user's function
    own::GUID            # origin of that function's call in progress, or null
    origin::GUID            # origin of the incoming event
end
"Pointer to one field of a `Sink`."
field_ptr(self, field::Symbol) = (i = Base.fieldindex(Sink, field);
    Ptr{fieldtype(Sink, i)}(self + fieldoffset(Sink, i)))
"Writes at `p` the identifier of the call in progress."
current_origin(p::Ptr{GUID}) =
    ccall((:CoGetCurrentLogicalThreadId, "ole32"), stdcall, Int32, (Ptr{GUID},), p)

"Marks the call to Excel as made by a watcher's function."
function mark_own(self::Ptr{Sink})
    self == C_NULL || current_origin(field_ptr(self, :own))
    nothing
end
"Ends what `mark_own` started."
function unmark_own(self::Ptr{Sink})
    self == C_NULL || unsafe_store!(field_ptr(self, :own), IID_NULL)
    nothing
end

# These seven functions allocate no memory and do not call Excel. The object is never freed
# (56 bytes per watcher), so there is no need to count references.
"`QueryInterface`: accepts only the interfaces of a sheet's events."
function sink_query(self::Ptr{Cvoid}, iid::Ptr{GUID}, r::Ptr{Ptr{Cvoid}})::Int32
    g = unsafe_load(iid)
    ok = g === IID_IUnknown || g === IID_IDispatch || g === IID_SheetEvents
    unsafe_store!(r, ok ? self : C_NULL)
    ok ? Int32(0) : 0x80004002 % Int32
end
"`AddRef` and `Release`: the object is never freed, so they do not count."
sink_addref(::Ptr{Cvoid})::UInt32 = UInt32(1)
"`GetTypeInfoCount`: there is no type information."
function sink_count(::Ptr{Cvoid}, n::Ptr{UInt32})::Int32
    unsafe_store!(n, UInt32(0))
    Int32(0)
end
"`GetTypeInfo`: not implemented."
sink_typeinfo(::Ptr{Cvoid}, ::UInt32, ::UInt32, ::Ptr{Cvoid})::Int32 = 0x80004001 % Int32
"`GetIDsOfNames`: not implemented."
sink_names(::Ptr{Cvoid}, ::Ptr{Cvoid}, ::Ptr{Cvoid}, ::UInt32, ::UInt32, ::Ptr{Cvoid})::Int32 =
    0x80004001 % Int32
"`Invoke`: Excel reports an event, and the Julia task wakes up if the change is foreign."
function sink_invoke(self::Ptr{Cvoid}, id::Int32, ::Ptr{Cvoid}, ::UInt32, ::UInt16,
    ::Ptr{Cvoid}, ::Ptr{Cvoid}, ::Ptr{Cvoid}, ::Ptr{Cvoid})::Int32
    if id == CHANGE || id == CALCULATE
        current_origin(field_ptr(self, :origin))
        o = unsafe_load(Ptr{Sink}(self))
        o.origin === o.own && return Int32(0)
        unsafe_store!(field_ptr(self, :foreign), o.foreign + 1)
        ccall(:uv_async_send, Int32, (Ptr{Cvoid},), o.wakeup)
    end
    Int32(0)
end

const VTABLE = Ref{Ptr{Ptr{Cvoid}}}(C_NULL)
"The table of functions Excel calls, created once."
function vtable()
    VTABLE[] == C_NULL || return VTABLE[]
    p = Ptr{Ptr{Cvoid}}(Libc.malloc(7 * sizeof(Ptr{Cvoid})))
    ref = @cfunction(sink_addref, UInt32, (Ptr{Cvoid},))
    fs = (@cfunction(sink_query, Int32, (Ptr{Cvoid}, Ptr{GUID}, Ptr{Ptr{Cvoid}})), ref, ref,
        @cfunction(sink_count, Int32, (Ptr{Cvoid}, Ptr{UInt32})),
        @cfunction(sink_typeinfo, Int32, (Ptr{Cvoid}, UInt32, UInt32, Ptr{Cvoid})),
        @cfunction(sink_names, Int32,
            (Ptr{Cvoid}, Ptr{Cvoid}, Ptr{Cvoid}, UInt32, UInt32, Ptr{Cvoid})),
        @cfunction(sink_invoke, Int32, (Ptr{Cvoid}, Int32, Ptr{Cvoid}, UInt32, UInt16,
            Ptr{Cvoid}, Ptr{Cvoid}, Ptr{Cvoid}, Ptr{Cvoid})))
    for (i, f) in enumerate(fs)
        unsafe_store!(p, f, i)
    end
    VTABLE[] = p
end

# While the function of a watcher works, someone may type in the range it watches. If the
# function then wrote there, what they typed would be lost. So before each of its writes on
# that range we look whether it changed; if it did, the function stops and runs again.

"The watched range while its function works, and what it is expected to hold."
mutable struct InputGuard
    const range::ExcelObject
    const self::Ptr{Sink}
    foreign::Int            # changes made by others when `value` was read
    value::Any
end

"Stops the function of a watcher when the range it watches has a newer value."
struct InputChanged <: Exception end
Base.showerror(io::IO, ::InputChanged) =
    print(io, "the watched range changed while the function was working; it runs again with the new value")

"How many changes made by others a watcher has seen."
foreign_changes(self) = unsafe_load(field_ptr(self, :foreign))

"The guard of the watched range, if this call may write on it from the function of a watcher."
function input_guard(o::ExcelObject, kind)
    guard = get(task_local_storage(), :LiveExcelInput, nothing)
    guard === nothing && return nothing
    kind & (PUT | PUTREF) != 0 || kind == METHOD || return nothing
    typeinfo(o).name == "Range" || return nothing
    try
        guard.range.Application.Intersect(o, guard.range) === nothing ? nothing : guard
    catch e
        e isa COMError && !isbusy(e.code) || rethrow()
        nothing                                     # on another sheet
    end
end

"Throws if the watched range does not hold what it is expected to."
function check_input(g::InputGuard)
    n = foreign_changes(g.self)
    n == g.foreign && return
    isequal(g.range.Value, g.value) || throw(InputChanged())
    g.foreign = n
    nothing
end

"Notes what the function itself wrote on the range it watches."
function wrote_input(g::InputGuard)
    x = g.range.Value
    # If someone else wrote at the same time, it stays as it was: the next write will notice.
    foreign_changes(g.self) == g.foreign && (g.value = x)
    nothing
end

"What `on_change` returns: `close(v)` stops watching and `wait(v)` waits for it to end."
mutable struct Watcher
    place::String
    wakeup::Base.AsyncCondition
    point::Ptr{Cvoid}       # the connection to the sheet
    cookie::UInt32
    self::Ptr{Sink}
    task::Task
    function Watcher(place)
        wakeup = Base.AsyncCondition()
        self = Ptr{Sink}(Libc.malloc(sizeof(Sink)))
        unsafe_store!(self, Sink(vtable(), wakeup.handle, 0, IID_NULL, IID_NULL))
        new(place, wakeup, C_NULL, 0, self)
    end
end
const WATCHERS = Dict{String,Watcher}()

"Subscribes a watcher to the events of a sheet."
function connect(v::Watcher, sheet::ExcelObject)
    c, p, cookie = Ref{Ptr{Cvoid}}(C_NULL), Ref{Ptr{Cvoid}}(C_NULL), Ref{UInt32}(0)
    h = getfield(sheet, :ptr)
    GC.@preserve sheet check(retry_busy(() -> ccall(vmethod(h, 0), stdcall, Int32,
        (Ptr{Cvoid}, Ptr{GUID}, Ptr{Ptr{Cvoid}}), h, Ref(IID_Connections), c)))
    hr = retry_busy(() -> ccall(vmethod(c[], 4), stdcall, Int32,
        (Ptr{Cvoid}, Ptr{GUID}, Ptr{Ptr{Cvoid}}), c[], Ref(IID_SheetEvents), p))
    release(c[])
    check(hr)
    self = v.self
    GC.@preserve cookie begin
        f, q, r = vmethod(p[], 5), p[], Base.unsafe_convert(Ptr{UInt32}, cookie)
        hr = retry_busy(() -> @gc_safe ccall(f, stdcall, Int32,
            (Ptr{Cvoid}, Ptr{Cvoid}, Ptr{UInt32}), q, self, r))
    end
    hr < 0 && release(p[])
    check(hr)
    v.point, v.cookie = p[], cookie[]
end

"""
    on_change(f, range)

Calls `f(value)` every time the value of `range` changes, also when a formula changes it.

    on_change(h.Range("B1:B5")) do x
        h.Range("D1").Value = sum(skipmissing(x))
    end

Works while Julia stays open; in a standalone program, end with `wait(...)`.
Watching the same range again replaces the previous watcher.

`f` may write to the range it watches: its own changes do not call it again. If someone changes
the range while `f` works, `f` does not write over it: it stops there and runs again with the new value.
"""
function on_change(f, r::ExcelObject)
    place = getprop(r, :Address, External=true)
    haskey(WATCHERS, place) && close(WATCHERS[place])
    v = Watcher(place)
    previous = r.Value
    try
        connect(v, r.Worksheet)
    catch
        close(v.wakeup)
        rethrow()
    end
    WATCHERS[place] = v
    v.task = @async watch(f, v, r, previous)
    @async watch_closing(v, r)
    v
end

"The task of a watcher: waits for changes, reads the range and calls `f`."
function watch(f, v, r, previous)
    retry = false
    while isopen(v)
        try
            retry ? sleep(0.2) : wait(v.wakeup)
            retry = false
            foreign = foreign_changes(v.self)
            new = r.Value
            isequal(new, previous) && continue
            previous = new
            guard = InputGuard(r, v.self, foreign, new)
            try
                task_local_storage(:LiveExcel, v.self) do
                    task_local_storage(() -> Base.invokelatest(f, new), :LiveExcelInput, guard)
                end
            finally
                # What f changed in the range is already seen. If someone else wrote meanwhile,
                # only what f wrote itself: any other value is new.
                x = r.Value
                previous = foreign_changes(v.self) == foreign ? x : guard.value
            end
        catch e
            isopen(v) || break
            if e isa InputChanged || e isa COMError && isbusy(e.code)
                # Someone changed the range, or is typing in another cell: try again.
                retry, previous = true, Omitted()
            elseif e isa COMError && isgone(r)
                close(v)
            else
                @error "on_change $(v.place)" exception = (e, catch_backtrace())
            end
        end
    end
end

"Whether the range is gone: Excel or the workbook was closed, or the sheet deleted."
function isgone(r)
    try
        r.Row
        false
    catch e
        e isa COMError && !isbusy(e.code)
    end
end

"Closing a workbook sends no notice: every 2 s we ask whether the range is still there."
function watch_closing(v, r)
    while (sleep(2); isopen(v))
        isgone(r) || continue
        @info "$(v.place) was closed: no longer watched"
        close(v)
    end
end

"Whether it is still watching."
Base.isopen(v::Watcher) = isopen(v.wakeup)
"Waits until it stops watching."
Base.wait(v::Watcher) = wait(v.task)
Base.show(io::IO, v::Watcher) =
    print(io, isopen(v) ? "Watching " : "Not watching ", v.place)
"Stops watching. Closing it twice does no harm."
function Base.close(v::Watcher)
    p, v.point = v.point, C_NULL
    if p != C_NULL
        f, n = vmethod(p, 6), v.cookie       # Unadvise; if Excel is already closed, fails harmlessly
        @gc_safe ccall(f, stdcall, Int32, (Ptr{Cvoid}, UInt32), p, n)
        release(p)
    end
    get(WATCHERS, v.place, nothing) === v && delete!(WATCHERS, v.place)
    close(v.wakeup)
end

__init__() = atexit() do
    check_uncalled(force=true)
    foreach(close, collect(values(WATCHERS)))
end
