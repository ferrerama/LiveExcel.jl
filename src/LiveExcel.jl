"Drive a running Excel from Julia over COM, without Python or PowerShell."
module LiveExcel

using Dates
using Zlib_jll: libz

export excel, workbook, put, table, getprop, on_change, constant, omitted, ExcelError, COMError

# ---------------------------------------------------------------- Windows types

"A COM identifier: 16 bytes that name an interface or a class."
struct GUID
    a::UInt32
    b::UInt16
    c::UInt16
    d::NTuple{8,UInt8}
end

const IID_NULL = GUID(0, 0, 0, ntuple(_ -> 0x00, 8))
const IID_IDispatch = GUID(0x00020400, 0, 0, (0xC0, 0, 0, 0, 0, 0, 0, 0x46))

"The 64-bit COM VARIANT: a type and 16 bytes of content."
struct Variant
    vt::UInt16
    r1::UInt16
    r2::UInt16
    r3::UInt16
    x::UInt64
    y::UInt64
end
Variant(vt, x=UInt64(0)) = Variant(vt, 0, 0, 0, x, 0)

"The arguments of a call to `Invoke`, as COM expects them."
struct DispParams
    args::Ptr{Variant}
    named::Ptr{Int32}
    n::UInt32
    nnamed::UInt32
end

"The details of an error raised by the object that was called."
struct ExcepInfo
    code::UInt16
    reserved::UInt16
    source::Ptr{UInt16}
    description::Ptr{UInt16}
    help::Ptr{UInt16}
    context::UInt32
    p1::Ptr{Cvoid}
    p2::Ptr{Cvoid}
    scode::Int32
end

"Size and first index of one dimension of a COM array."
struct Bound
    n::UInt32
    base::Int32
end

const VT_EMPTY, VT_NULL, VT_I2, VT_I4, VT_R4, VT_R8 = 0x0000, 0x0001, 0x0002, 0x0003, 0x0004, 0x0005
const VT_CY, VT_DATE, VT_BSTR, VT_DISPATCH, VT_ERROR = 0x0006, 0x0007, 0x0008, 0x0009, 0x000a
const VT_BOOL, VT_VARIANT, VT_UNKNOWN, VT_DECIMAL = 0x000b, 0x000c, 0x000d, 0x000e
const VT_I1, VT_UI1, VT_UI2, VT_UI4, VT_I8, VT_UI8 = 0x0010, 0x0011, 0x0012, 0x0013, 0x0014, 0x0015
const VT_INT, VT_UINT, VT_PTR, VT_ARRAY, VT_BYREF = 0x0016, 0x0017, 0x001a, 0x2000, 0x4000

const METHOD, GET, PUT, PUTREF = 0x0001, 0x0002, 0x0004, 0x0008

# ---------------------------------------------------------------- errors

"An error returned by Excel or by COM, with its code and its message."
struct COMError <: Exception
    code::UInt32
    message::String
end
Base.showerror(io::IO, e::COMError) =
    print(io, "Excel: ", e.message, " (0x", string(e.code; base=16, pad=8), ")")

"What a cell with an error holds, such as `#N/A`."
struct ExcelError
    code::Int
end
const ERROR_TEXTS = Dict(2000 => "#NULL!", 2007 => "#DIV/0!", 2015 => "#VALUE!", 2023 => "#REF!",
    2029 => "#NAME?", 2036 => "#NUM!", 2042 => "#N/A", 2045 => "#SPILL!", 2050 => "#CALC!")
Base.show(io::IO, e::ExcelError) = print(io, get(ERROR_TEXTS, e.code, "#ERROR $(e.code)"))

"The message Windows has for an error code."
function error_text(hr)
    buf = Vector{UInt16}(undef, 1024)
    n = ccall((:FormatMessageW, "kernel32"), stdcall, UInt32,
        (UInt32, Ptr{Cvoid}, UInt32, UInt32, Ptr{UInt16}, UInt32, Ptr{Cvoid}),
        0x1200, C_NULL, hr, 0, buf, length(buf), C_NULL)
    n == 0 ? "COM error" : strip(transcode(String, buf[1:n]))
end

"Throws the [`COMError`](@ref) of an error code."
fail(hr) = throw(COMError(hr % UInt32, error_text(hr % UInt32)))
"Returns the code of a COM call, or throws if it is an error."
check(hr) = hr < 0 ? fail(hr) : hr

# ---------------------------------------------------------------- calls through the vtable

"Address of method `i` (from 0) of a COM interface."
vmethod(p::Ptr{Cvoid}, i) = unsafe_load(unsafe_load(Ptr{Ptr{Ptr{Cvoid}}}(p)), i + 1)
"Releases a COM interface; a null pointer is ignored."
release(p::Ptr{Cvoid}) =
    p == C_NULL || ccall(vmethod(p, 2), stdcall, UInt32, (Ptr{Cvoid},), p)

"Frees a COM string."
free_bstr(p) = ccall((:SysFreeString, "oleaut32"), stdcall, Cvoid, (Ptr{UInt16},), p)
"Reads a COM string as a `String`, without freeing it."
function read_bstr(p::Ptr{UInt16})
    p == C_NULL && return ""
    n = ccall((:SysStringLen, "oleaut32"), stdcall, UInt32, (Ptr{UInt16},), p)
    transcode(String, unsafe_wrap(Array, p, n))
end
"Creates a COM string; whoever receives it must free it."
function make_bstr(s::AbstractString)
    u = transcode(UInt16, String(s))
    p = ccall((:SysAllocStringLen, "oleaut32"), stdcall, Ptr{UInt16},
        (Ptr{UInt16}, UInt32), u, length(u))
    p == C_NULL ? throw(OutOfMemoryError()) : p
end

# ---------------------------------------------------------------- objects

"A member (property or method) according to the type library."
struct Member
    name::String
    id::Int32
    kinds::UInt16      # METHOD | GET | PUT | PUTREF
    required::Int
    nparams::Int
    object::Bool        # whether reading it returns an object
end

"The name and the members of a kind of object, by lowercase name."
struct TypeInfo
    name::String
    members::Dict{String,Member}
end

"An Excel object: a workbook, a sheet, a range..."
mutable struct ExcelObject
    ptr::Ptr{Cvoid}
    typeinfo::Union{Nothing,TypeInfo}
    origin::Any         # (parent, member) if the member takes arguments: r.Offset(1, 0)
    function ExcelObject(ptr)
        ptr == C_NULL && error("Excel returned an empty object")
        finalizer(o -> release(getfield(o, :ptr)), new(ptr, nothing, nothing))
    end
end

"A method, or a property that needs arguments, waiting for its parentheses."
mutable struct Pending
    const object::ExcelObject
    const member::Member
    const created::Float64
    used::Bool
    function Pending(o, m)
        p = new(o, m, time(), false)
        # A property without parentheses is harmless; a method would silently not run.
        m.kinds & GET == 0 && expect_call(p)
        p
    end
end

# In VBA `wb.Save` saves; here it lacks the parentheses and would do nothing. Julia does not
# warn, so each method is noted and, if nobody calls it within a second, we say so.
const UNCALLED = Pending[]
const UNCALLED_LOCK = ReentrantLock()
const CHECK_SCHEDULED = Ref(false)        # whether a check is already scheduled

"Notes a method that still has to be called, and schedules the check."
function expect_call(p)
    lock(UNCALLED_LOCK) do
        push!(UNCALLED, p)
        CHECK_SCHEDULED[] || (CHECK_SCHEDULED[] = true; Timer(_ -> check_uncalled(), 1))
    end
end

"Removes a method from the ones waiting for their parentheses."
function mark_called(p::Pending)
    getfield(p, :used) && return
    setfield!(p, :used, true)
    getfield(p, :member).kinds & GET == 0 || return
    lock(UNCALLED_LOCK) do
        i = findlast(q -> q === p, UNCALLED)
        i === nothing || deleteat!(UNCALLED, i)
    end
end

"Warns about the methods nobody called. With `force=true`, also the most recent ones."
function check_uncalled(; force=false)
    forgotten = lock(UNCALLED_LOCK) do
        old(p) = force || time() - getfield(p, :created) >= 0.9
        x = filter(old, UNCALLED)
        filter!(!old, UNCALLED)
        CHECK_SCHEDULED[] = !isempty(UNCALLED)
        CHECK_SCHEDULED[] && Timer(_ -> check_uncalled(), 1)
        x
    end
    for p in forgotten
        n = getfield(p, :member).name
        @warn "$n did not run: it is missing its parentheses, $n()" _module = nothing _file = nothing _line = nothing
    end
end

"The type of [`omitted`](@ref)."
struct Omitted end
"Skips an optional argument: `h.Range(\"A1\").Sort(omitted, ...)`."
const omitted = Omitted()

# ---------------------------------------------------------------- Julia -> VARIANT

const DAY_ZERO = DateTime(1899, 12, 30)
const MS_PER_DAY = 86_400_000

"The 8 bytes of a number, as they go inside a VARIANT."
bits(x::Float64) = reinterpret(UInt64, x)
"The VARIANT of a Julia value. Free it with `clear_variant`."
to_variant(x::Variant) = x
to_variant(::Union{Nothing,Missing}) = Variant(VT_EMPTY)
to_variant(::Omitted) = Variant(VT_ERROR, UInt64(0x80020004))
to_variant(x::Bool) = Variant(VT_BOOL, x ? UInt64(0xffff) : UInt64(0))
to_variant(x::Integer) = typemin(Int32) <= x <= typemax(Int32) ?
    Variant(VT_I4, UInt64(reinterpret(UInt32, Int32(x)))) : to_variant(Float64(x))
# NaN and Inf do not fit in a cell: they become #NUM!
to_variant(x::Real) = (f = Float64(x); isfinite(f) ? Variant(VT_R8, bits(f)) : to_variant(ExcelError(2036)))
to_variant(x::DateTime) = Variant(VT_DATE, bits(Dates.value(x - DAY_ZERO) / MS_PER_DAY))
to_variant(x::Date) = to_variant(DateTime(x))
to_variant(x::Time) = Variant(VT_DATE, bits(Dates.value(x) / 8.64e13))
to_variant(x::Union{AbstractString,Symbol,AbstractChar}) =
    Variant(VT_BSTR, UInt64(UInt(make_bstr(string(x)))))
to_variant(x::ExcelError) = Variant(VT_ERROR, UInt64(0x800a0000 + x.code))
to_variant(x::ExcelObject) = Variant(VT_DISPATCH, UInt64(UInt(getfield(x, :ptr))))
to_variant(x::Pending) = (mark_called(x); error("$(x.member.name) is missing its parentheses"))
to_variant(x::AbstractVector) = to_variant(reshape(x, :, 1))      # a vector is a column
to_variant(x) = error("cannot pass a value of type $(typeof(x)) to Excel")

"A matrix goes as a COM array: of numbers if it can, of VARIANTs if not."
function to_variant(m::AbstractMatrix)
    isempty(m) && error("cannot pass an empty matrix to Excel")
    numeric = eltype(m) <: AbstractFloat && all(isfinite, m)
    vt = numeric ? VT_R8 : VT_VARIANT
    lim = [Bound(size(m, 1), 1), Bound(size(m, 2), 1)]
    sa = ccall((:SafeArrayCreate, "oleaut32"), stdcall, Ptr{Cvoid},
        (UInt16, UInt32, Ptr{Bound}), vt, 2, lim)
    sa == C_NULL && throw(OutOfMemoryError())
    try
        # Both store by columns: copied in the same order.
        numeric ? fill_array(sa, Float64, m) : fill_array(sa, Variant, m)
    catch
        ccall((:SafeArrayDestroy, "oleaut32"), stdcall, Int32, (Ptr{Cvoid},), sa)
        rethrow()
    end
    Variant(VT_ARRAY | vt, UInt64(UInt(sa)))
end

"An element of a matrix, converted to the type of the COM array."
to_cell(::Type{Float64}, x) = Float64(x)
to_cell(::Type{Variant}, x) = to_variant(x)
to_cell(::Type{Variant}, ::Union{ExcelObject,AbstractArray}) =
    error("a cell cannot hold an object or another matrix")

"Calls `f` with a pointer to the data of a COM array, locked meanwhile."
function with_data(f, sa)
    p = Ref{Ptr{Cvoid}}(C_NULL)
    check(ccall((:SafeArrayAccessData, "oleaut32"), stdcall, Int32,
        (Ptr{Cvoid}, Ptr{Ptr{Cvoid}}), sa, p))
    try
        f(p[])
    finally
        ccall((:SafeArrayUnaccessData, "oleaut32"), stdcall, Int32, (Ptr{Cvoid},), sa)
    end
end
"Copies a matrix into a COM array."
fill_array(sa, ::Type{T}, m) where {T} = with_data(sa) do p
    for (i, x) in enumerate(m)
        unsafe_store!(Ptr{T}(p), to_cell(T, x), i)
    end
end

"Frees what `to_variant` created; not the objects, which belong to whoever passed them."
function clear_variant(v::Variant)
    (v.vt == VT_BSTR || v.vt & VT_ARRAY != 0) || return
    clear_any(v)
end
"Frees the content of a VARIANT, whatever it is."
clear_any(v::Variant) =
    ccall((:VariantClear, "oleaut32"), stdcall, Int32, (Ptr{Variant},), Ref(v))

# ---------------------------------------------------------------- VARIANT -> Julia

"The `DateTime` of an Excel date, which counts days since 1899-12-30."
function to_datetime(x::Float64)
    DAY_ZERO + Millisecond(round(Int, x * MS_PER_DAY))
end

"Julia value of a VARIANT. `owned`: whether the object it carries becomes ours."
function from_variant(v::Variant; owned=true)
    vt, x = v.vt, v.x
    vt == VT_R8 && return reinterpret(Float64, x)
    vt == VT_BSTR && return read_bstr(Ptr{UInt16}(UInt(x)))
    (vt == VT_EMPTY || vt == VT_NULL) && return missing
    vt == VT_BOOL && return x % UInt16 != 0
    (vt == VT_I4 || vt == VT_INT) && return Int(x % Int32)
    vt == VT_I2 && return Int(x % Int16)
    vt == VT_DATE && return to_datetime(reinterpret(Float64, x))
    vt == VT_CY && return (x % Int64) / 10_000
    if vt == VT_ERROR
        return x % UInt32 == 0x80020004 ? missing : ExcelError(Int(x % UInt16))
    end
    if vt == VT_DISPATCH
        x == 0 && return nothing
        p = Ptr{Cvoid}(UInt(x))
        owned || ccall(vmethod(p, 1), stdcall, UInt32, (Ptr{Cvoid},), p)
        return ExcelObject(p)
    end
    vt == VT_R4 && return Float64(reinterpret(Float32, x % UInt32))
    vt == VT_I1 && return Int(x % Int8)
    vt == VT_UI1 && return Int(x % UInt8)
    vt == VT_UI2 && return Int(x % UInt16)
    (vt == VT_UI4 || vt == VT_UINT) && return Int(x % UInt32)
    vt == VT_I8 && return x % Int64
    vt == VT_UI8 && return x
    vt & VT_ARRAY != 0 && vt & VT_BYREF == 0 && return from_array(Ptr{Cvoid}(UInt(x)), vt & 0x0fff)
    error("unsupported COM type: 0x$(string(vt; base=16))")
end

"The Julia array of a COM array, with the narrowest element type."
function from_array(sa, vt)
    nd = ccall((:SafeArrayGetDim, "oleaut32"), stdcall, UInt32, (Ptr{Cvoid},), sa)
    dims = map(1:nd) do d
        a, b = Ref{Int32}(0), Ref{Int32}(0)
        check(ccall((:SafeArrayGetLBound, "oleaut32"), stdcall, Int32,
            (Ptr{Cvoid}, UInt32, Ptr{Int32}), sa, d, a))
        check(ccall((:SafeArrayGetUBound, "oleaut32"), stdcall, Int32,
            (Ptr{Cvoid}, UInt32, Ptr{Int32}), sa, d, b))
        Int(b[] - a[] + 1)
    end
    with_data(sa) do p
        n = prod(dims)
        if vt == VT_VARIANT
            q = Ptr{Variant}(p)
            data = Any[from_variant(unsafe_load(q, i); owned=false) for i in 1:n]
            reshape(identity.(data), dims...)      # identity. narrows the type: Float64, String...
        elseif vt == VT_R8
            reshape([unsafe_load(Ptr{Float64}(p), i) for i in 1:n], dims...)
        else
            error("unsupported COM array: 0x$(string(vt; base=16))")
        end
    end
end

# ---------------------------------------------------------------- Invoke

"Seconds to wait for a busy Excel (for example, with a cell being edited)."
const BUSY_TIMEOUT = Ref(10.0)

# Rejected, retry later, and the one Excel gives while a cell is being edited.
"Whether an error code means that Excel is busy and the call can be repeated."
isbusy(hr) = hr % UInt32 in (0x80010001, 0x8001010a, 0x800ac472)

"Repeats `f` while Excel is busy; `f` returns the COM code and whatever else is needed."
function retry_busy(f)
    deadline = time() + BUSY_TIMEOUT[]
    while true
        r = f()
        isbusy(first(r)) || return r
        time() < deadline || throw(COMError(first(r) % UInt32,
            "is busy; is a cell being edited or a dialog open?"))
        sleep(0.05)
    end
end

"Calls a member of an object by its number, waiting if Excel is busy."
function invoke_member(o::ExcelObject, id, kind, args, ids=Int32[]; name="")
    # COM wants the arguments reversed and the named ones first.
    vs = Variant[]
    try
        for a in args
            push!(vs, to_variant(a))
        end
        guard = input_guard(o, kind)                # see events.jl
        hr, res, desc = retry_busy() do
            guard === nothing || check_input(guard)
            hr, res, ex = GC.@preserve o args invoke_once(getfield(o, :ptr), id, kind, vs, ids)
            desc = read_bstr(ex.description)
            foreach(free_bstr, (ex.source, ex.description, ex.help))
            hr % UInt32 == 0x80020009 ? ex.scode : hr, res, desc    # DISP_E_EXCEPTION
        end
        guard === nothing || hr < 0 || wrote_input(guard)
        hr >= 0 && return deliver(res)
        text = !isempty(desc) ? desc : hr % UInt32 == 0x800a03ec ?
            "Excel rejected the operation or its arguments" : error_text(hr % UInt32)
        throw(COMError(hr % UInt32, isempty(name) ? text : "$name: $text"))
    finally
        foreach(clear_variant, vs)
    end
end

"The Julia value of a result, freeing what COM returned."
function deliver(v::Variant)
    v.vt == VT_DISPATCH && return from_variant(v)      # the object becomes ours
    try
        from_variant(v)
    finally
        clear_any(v)
    end
end

"""
Lets the garbage collector run while Excel answers. Without this there would be a deadlock:
Excel waits for Julia to handle an event, and Julia for Excel to finish this call.
The call must take only pointers and numbers prepared beforehand.
"""
macro gc_safe(call)
    quote
        state = ccall(:jl_gc_safe_enter, Int8, ())
        r = $(esc(call))
        ccall(:jl_gc_safe_leave, Cvoid, (Int8,), state)
        r
    end
end

"One call to `Invoke`. Returns the code, the result and the error details."
function invoke_once(ptr, id, kind, vs, ids)
    res = Ref(Variant(VT_EMPTY))
    ex = Ref(ExcepInfo(0, 0, C_NULL, C_NULL, C_NULL, 0, C_NULL, C_NULL, 0))
    badarg, iid = Ref{UInt32}(0), Ref(IID_NULL)
    dp = Ref(DispParams(pointer(vs), pointer(ids), length(vs), length(ids)))
    GC.@preserve vs ids res ex badarg iid dp begin
        f, i, c = vmethod(ptr, 6), Int32(id), UInt16(kind)
        p1, p2 = Base.unsafe_convert(Ptr{GUID}, iid), Base.unsafe_convert(Ptr{DispParams}, dp)
        p3, p4 = Base.unsafe_convert(Ptr{Variant}, res), Base.unsafe_convert(Ptr{ExcepInfo}, ex)
        p5 = Base.unsafe_convert(Ptr{UInt32}, badarg)
        self = get(task_local_storage(), :LiveExcel, C_NULL)      # see events.jl
        mark_own(Ptr{Sink}(self))
        hr = @gc_safe ccall(f, stdcall, Int32,
            (Ptr{Cvoid}, Int32, Ptr{GUID}, UInt32, UInt16, Ptr{DispParams}, Ptr{Variant},
                Ptr{ExcepInfo}, Ptr{UInt32}),
            ptr, i, p1, 0x00000409, c, p2, p3, p4, p5)
        unmark_own(Ptr{Sink}(self))
    end
    hr, res[], ex[]
end

"Internal numbers of a member and of its named arguments."
function dispids(o::ExcelObject, names)
    texts = [push!(transcode(UInt16, String(n)), 0x0000) for n in names]
    ids = zeros(Int32, length(texts))
    p = getfield(o, :ptr)
    hr = GC.@preserve texts o retry_busy() do
        ps = [pointer(t) for t in texts]
        ccall(vmethod(p, 5), stdcall, Int32,
            (Ptr{Cvoid}, Ptr{GUID}, Ptr{Ptr{UInt16}}, UInt32, UInt32, Ptr{Int32}),
            p, Ref(IID_NULL), ps, length(ps), 1033, ids)
    end
    hr >= 0 && return ids
    hr % UInt32 == 0x80020006 || fail(hr)
    unknown = [String(n) for (n, i) in zip(names, ids) if i == -1]
    error("Excel does not know $(join(unknown, ", ")) in $(join(names, ", "))")
end

"""
In VBA `Range("A1,C1:C5")` always takes a comma. Over COM, Excel expects the list separator of
Windows, which in many countries is `;`, so the comma is replaced. Commas inside a quoted sheet
name are left alone.
"""
function local_ranges(o::ExcelObject, text::AbstractString)
    ',' in text || return text
    separator = getprop(o.Application, :International, xlListSeparator)
    parts = split(text, '\''; keepempty=true)
    join((isodd(i) ? replace(p, "," => separator) : p for (i, p) in enumerate(parts)), '\'')
end
local_ranges(::ExcelObject, x) = x

"Calls a member with positional and named arguments."
function call_member(o::ExcelObject, m::Member, args, kw)
    m.name == "Range" && (args = map(a -> local_ranges(o, a), args))
    kind = m.kinds & (METHOD | GET)
    isempty(kw) && return invoke_member(o, m.id, kind, reverse(args); m.name)
    ids = dispids(o, (m.name, keys(kw)...))[2:end]
    invoke_member(o, m.id, kind, (values(values(kw))..., reverse(args)...), ids; m.name)
end

# ---------------------------------------------------------------- type library

const TYPES = Dict{GUID,TypeInfo}()

"Calls method `i` of an interface that returns a pointer in its last argument."
function out_ptr(p::Ptr{Cvoid}, i, args...)
    r = Ref{Ptr{Cvoid}}(C_NULL)
    hr = if isempty(args)
        ccall(vmethod(p, i), stdcall, Int32, (Ptr{Cvoid}, Ptr{Ptr{Cvoid}}), p, r)
    else
        ccall(vmethod(p, i), stdcall, Int32, (Ptr{Cvoid}, UInt32, Ptr{Ptr{Cvoid}}), p, args[1], r)
    end
    check(hr)
    r[]
end
"Reads a `T` at `d` bytes from a pointer: a field of a C structure."
field(T, p, d) = unsafe_load(Ptr{T}(p + d))

"The type information (`ITypeInfo`) of an object."
function type_info_ptr(o::ExcelObject)
    p, r = getfield(o, :ptr), Ref{Ptr{Cvoid}}(C_NULL)
    check(retry_busy(() -> ccall(vmethod(p, 4), stdcall, Int32,
        (Ptr{Cvoid}, UInt32, UInt32, Ptr{Ptr{Cvoid}}), p, 0, 1033, r)))
    r[]
end

"The name of a member, or of the type itself with `id = -1`."
function name_of(ti, id)
    r = Ref{Ptr{UInt16}}(C_NULL)
    check(ccall(vmethod(ti, 12), stdcall, Int32,
        (Ptr{Cvoid}, Int32, Ptr{Ptr{UInt16}}, Ptr{Cvoid}, Ptr{Cvoid}, Ptr{Cvoid}),
        ti, id, r, C_NULL, C_NULL, C_NULL))
    s = read_bstr(r[])
    free_bstr(r[])
    s
end

"General data of a type: identifier, kind, number of functions and of nvars."
function type_attributes(ti)
    a = out_ptr(ti, 3)
    r = (guid=field(GUID, a, 0), kind=field(Int32, a, 44),
        nfuncs=Int(field(UInt16, a, 48)), nvars=Int(field(UInt16, a, 50)))
    ccall(vmethod(ti, 19), stdcall, Cvoid, (Ptr{Cvoid}, Ptr{Cvoid}), ti, a)
    r
end

"Reads function `i` of a type as a `Member`."
function read_member(ti, i)
    f = out_ptr(ti, 5, i)
    try
        id = field(Int32, f, 0)
        paramdescs = field(Ptr{Cvoid}, f, 16)
        n = Int(field(Int16, f, 36))
        optional = count(k -> field(UInt16, paramdescs + 32k, 24) & 0x30 != 0, 0:n-1)
        vt = field(UInt16, f, 56)
        Member(name_of(ti, id), id, field(Int32, f, 28) % UInt16, n - optional, n,
            vt == VT_DISPATCH || vt == VT_PTR)
    finally
        ccall(vmethod(ti, 20), stdcall, Cvoid, (Ptr{Cvoid}, Ptr{Cvoid}), ti, f)
    end
end

"Reads all the members of a type."
function read_type(ti, nfuncs)
    d = Dict{String,Member}()
    for i in 0:nfuncs-1
        m = read_member(ti, i)
        k = lowercase(m.name)
        v = get(d, k, nothing)
        # Get and put come separately: they are merged, with the parameters of the get.
        d[k] = v === nothing ? m :
            (m.kinds & (GET | METHOD) != 0 ?
                Member(m.name, m.id, m.kinds | v.kinds, m.required, m.nparams, m.object) :
                Member(v.name, v.id, m.kinds | v.kinds, v.required, v.nparams, v.object))
    end
    TypeInfo(lstrip(name_of(ti, -1), '_'), d)
end

"The type of an object. It is read once and kept, because reading it is slow."
function typeinfo(o::ExcelObject)
    t = getfield(o, :typeinfo)
    t === nothing || return t
    ti = GC.@preserve o type_info_ptr(o)
    try
        a = type_attributes(ti)
        t = get!(() -> read_type(ti, a.nfuncs), TYPES, a.guid)
    finally
        release(ti)
    end
    setfield!(o, :typeinfo, t)
end

# xlUp, xlDescending, rgbRed...: by name, as in VBA.
include("constants.jl")

"""
    constant(:xlUp)

The value of a constant given its name. In code, just write `xlUp`.
"""
constant(s::Symbol) = occursin(r"^(xl|rgb|mso)[A-Z0-9]", String(s)) && isdefined(LiveExcel, s) ?
    getfield(LiveExcel, s)::Int : error("Excel has no constant $s")

# ---------------------------------------------------------------- the VBA syntax

"Finds a member by name, ignoring case as VBA does."
function member(o::ExcelObject, s::Symbol)
    t = typeinfo(o)
    get(t.members, lowercase(String(s))) do
        # What is not in the library, such as the controls on a sheet.
        try
            Member(String(s), only(dispids(o, (s,))), GET | PUT, 0, 0, false)
        catch e
            e isa ErrorException || rethrow()
            error("$(t.name) has no member \"$s\"")
        end
    end
end

"Reads a property, as in `r.Value`. A method waits for its parentheses."
function Base.getproperty(o::ExcelObject, s::Symbol)
    m = member(o, s)
    (m.kinds & GET == 0 || m.required > 0) && return Pending(o, m)
    v = call_member(o, m, (), (;))
    # r.Offset is already a range, but r.Offset(1, 0) must ask r again.
    v isa ExcelObject && m.nparams > 0 && setfield!(v, :origin, (o, m))
    v isa String && m.name in ("Address", "AddressLocal") ? AddressText(v, o, m) : v
end

"The text of `r.Address`, which also takes arguments: `r.Address(false, false)`."
struct AddressText{O,M} <: AbstractString
    text::String
    object::O
    member::M
end
(d::AddressText)(args...; kw...) = call_member(d.object, d.member, args, kw)
Base.ncodeunits(d::AddressText) = ncodeunits(d.text)
Base.codeunit(d::AddressText) = codeunit(d.text)
Base.codeunit(d::AddressText, i::Integer) = codeunit(d.text, i)
Base.isvalid(d::AddressText, i::Integer) = isvalid(d.text, i)
Base.iterate(d::AddressText, i::Integer=1) = iterate(d.text, i)
Base.String(d::AddressText) = d.text

"Assigns a property, as in `r.Value = 5`."
function Base.setproperty!(o::ExcelObject, s::Symbol, v)
    m = member(o, s)
    m.kinds & (PUT | PUTREF) == 0 && error("$(typeinfo(o).name).$(m.name) is read-only")
    kind = m.kinds & PUT != 0 ? PUT : PUTREF
    invoke_member(o, m.id, kind, (v,), Int32[-3]; m.name)
    v
end

(p::Pending)(args...; kw...) = (mark_called(p); call_member(p.object, p.member, args, kw))
Base.getproperty(p::Pending, s::Symbol) = s in (:object, :member) ? getfield(p, s) :
    error("$(getfield(p, :member).name) is missing its parentheses before .$s")

"With arguments and no name: the default property, as in `wb.Worksheets(\"Sheet1\")`."
function (o::ExcelObject)(args...; kw...)
    isempty(args) && isempty(kw) && return o
    origin = getfield(o, :origin)
    origin === nothing || return call_member(origin[1], origin[2], args, kw)
    call_member(o, Member(typeinfo(o).name, 0, METHOD | GET, 0, 0, false), args, kw)
end

Base.getindex(x::Union{ExcelObject,Pending}, i...) = x(i...)
Base.setindex!(x::Union{ExcelObject,Pending}, v, i...) = (x(i...).Value = v)
Base.length(o::ExcelObject) = o.Count
Base.iterate(o::ExcelObject, i=1) = i > length(o) ? nothing : (o(i), i + 1)
Base.eltype(::Type{ExcelObject}) = Any

Base.propertynames(o::ExcelObject, private::Bool=false) =
    sort!([Symbol(m.name) for m in values(typeinfo(o).members)])
Base.show(io::IO, o::ExcelObject) = print(io, "Excel.", typeinfo(o).name)
Base.show(io::IO, p::Pending) = print(io, "Excel.", typeinfo(p.object).name, ".", p.member.name, "(…)")

# ---------------------------------------------------------------- closed files

include("files.jl")

# ---------------------------------------------------------------- whole data

"A range, of Excel or of a file."
const AnyRange = Union{ExcelObject,FileRange}

"""
    put(range, data; header=true)

Writes a matrix, a vector (as a column) or a table (`DataFrame`) starting at the first cell
of `range`, and returns the range it filled. `header` only matters for tables.
"""
put(r::AnyRange, x; header=true) = put(r, to_matrix(x, header))
put(r::AnyRange, x::AbstractVector; header=true) =
    is_rowtable(x) ? put(r, to_matrix(x, header)) : put(r, reshape(x, :, 1))
"Writes a matrix starting at the first cell of a range."
function put(r::AnyRange, m::AbstractMatrix; header=true)
    target = r.Cells(1, 1).Resize(size(m)...)
    target.Value = m
    target
end

"Matrix of a table; defined by the Tables extension."
function to_matrix end
"Whether a vector is a table given by rows, and not a column of values."
is_rowtable(x) = eltype(x) <: NamedTuple       # the rows of Tables.rowtable

"""
    table(range)

The columns of `range`, with the first row as names: `DataFrame(table(r))`.
A single cell takes the whole table around it (`CurrentRegion`).
"""
function table(r::AnyRange)
    r.CountLarge == 1 && (r = r.CurrentRegion)
    m = r.Value
    m isa AbstractMatrix && size(m, 1) > 1 || error("a table needs names and at least one row")
    names = [column_name(m[1, j], j) for j in axes(m, 2)]
    allunique(names) || error("repeated column names: $(join(names, ", "))")
    NamedTuple{Tuple(names)}(Tuple(identity.(m[2:end, j]) for j in axes(m, 2)))
end
"The name of a column from its header; an empty one is numbered."
column_name(::Missing, j) = Symbol("Column", j)
column_name(x::Float64, _) = Symbol(isinteger(x) ? Int(x) : x)
column_name(x, _) = Symbol(x)

"""
    getprop(object, :Property, arguments...)

A property with optional arguments, when without them it already returns its value:
`getprop(xl, :International, xlDecimalSeparator)`. `r.Address(false, false)` does not need it.
"""
getprop(o::ExcelObject, s::Symbol, args...; kw...) = call_member(o, member(o, s), args, kw)

# ---------------------------------------------------------------- finding Excel

"Prepares COM in the current thread."
function init_com()
    # MTA: works from any Julia thread, also when the garbage collector releases objects.
    hr = ccall((:CoInitializeEx, "ole32"), stdcall, Int32, (Ptr{Cvoid}, UInt32), C_NULL, 0)
    hr % UInt32 == 0x80010106 || check(hr)
end

"The class identifier of Excel. It fails if Excel is not installed."
function excel_clsid()
    g = Ref(IID_NULL)
    check(ccall((:CLSIDFromProgID, "ole32"), stdcall, Int32, (Cwstring, Ptr{GUID}),
        "Excel.Application", g))
    g[]
end

"The next window of a class inside another, or null."
find_window(parent, kind, after=C_NULL) = ccall((:FindWindowExW, "user32"), stdcall, Ptr{Cvoid},
    (Ptr{Cvoid}, Ptr{Cvoid}, Cwstring, Ptr{Cvoid}), parent, after, kind, C_NULL)

"The Excel that owns a main window, or `nothing` if it has no open workbooks."
function from_window(w)
    workbook = find_window(find_window(w, "XLDESK"), "EXCEL7")
    workbook == C_NULL && return nothing
    r = Ref{Ptr{Cvoid}}(C_NULL)
    hr = ccall((:AccessibleObjectFromWindow, "oleacc"), stdcall, Int32,
        (Ptr{Cvoid}, UInt32, Ptr{GUID}, Ptr{Ptr{Cvoid}}), workbook, 0xfffffff0, Ref(IID_IDispatch), r)
    hr < 0 || r[] == C_NULL ? nothing : ExcelObject(r[]).Application
end

"The Excel that is already running, or `nothing`."
function running()
    r = Ref{Ptr{Cvoid}}(C_NULL)
    hr = ccall((:GetActiveObject, "oleaut32"), stdcall, Int32,
        (Ptr{GUID}, Ptr{Cvoid}, Ptr{Ptr{Cvoid}}), Ref(excel_clsid()), C_NULL, r)
    if hr >= 0
        d = Ref{Ptr{Cvoid}}(C_NULL)
        hr = ccall(vmethod(r[], 0), stdcall, Int32,
            (Ptr{Cvoid}, Ptr{GUID}, Ptr{Ptr{Cvoid}}), r[], Ref(IID_IDispatch), d)
        release(r[])
        hr >= 0 && return ExcelObject(d[])
    end
    # Just opened, it is not in COM's list until it loses focus: look for its window.
    w = find_window(C_NULL, "XLMAIN")
    while w != C_NULL
        x = from_window(w)
        x === nothing || return x
        w = find_window(C_NULL, "XLMAIN", w)
    end
    nothing
end

"Starts a new Excel, hidden."
function launch()
    r = Ref{Ptr{Cvoid}}(C_NULL)
    check(ccall((:CoCreateInstance, "ole32"), stdcall, Int32,
        (Ptr{GUID}, Ptr{Cvoid}, UInt32, Ptr{GUID}, Ptr{Ptr{Cvoid}}),
        Ref(excel_clsid()), C_NULL, 4, Ref(IID_IDispatch), r))
    ExcelObject(r[])
end

"""
    excel(; new=false)

The running Excel; if there is none, starts it with a blank workbook.
With `new=true` it starts another one, separate and hidden (`xl.Visible = true`).
"""
excel(; new=false) = get_excel(new, true)

"The Excel for [`excel`](@ref) and [`workbook`](@ref), which decide if it needs a blank workbook."
function get_excel(new, blank)
    Sys.iswindows() || error("LiveExcel only works on Windows, with Excel installed")
    init_com()
    xl = new ? launch() : running()
    if !new && (xl === nothing || !xl.Visible)
        # Hidden and without workbooks: the one closed with the X while Julia was using it; reuse it.
        # Hidden and with workbooks belongs to another program: leave it alone.
        (xl === nothing || xl.Workbooks.Count > 0) && (xl = launch())
        # UserControl: stays open when Julia exits, as if opened by hand.
        xl.Visible = true
        xl.UserControl = true
        blank && xl.Workbooks.Add()
    end
    xl
end

"""
    workbook(joinpath(@__DIR__, "sales.xlsx"))

The workbook of that file: uses it if already open, opens it if it exists, creates it if not.
Also starts Excel if needed.
"""
function workbook(path; xl=get_excel(false, false))
    path = windows_path(path)
    wb = find_open(xl, path)
    wb === nothing || return wb
    isfile(path) && return xl.Workbooks.Open(path)
    wb = xl.Workbooks.Add()
    wb.SaveAs(path; FileFormat=file_format(path))
    wb
end

"""
    workbook("sales.xlsx") do wb
        wb.Worksheets(1).Range("A1").Value = 5
    end

Edits a closed file: opens it, or creates it, runs the function, saves and closes.
Returns what the function returns. If the function fails, nothing is saved.

- `.xlsx` and other Excel files: with a hidden Excel, if it is installed. If not, or with
  `use_excel=false`, LiveExcel edits the file itself, on any system: values and formulas of
  `.xlsx` and `.xlsm` files.
- `.csv`: LiveExcel always edits it itself, and only what is written changes.

If the workbook is already open in the running Excel, the function works on it there; it is
saved and stays open.
"""
function workbook(f::Function, path; use_excel=has_excel())
    path = windows_path(path)
    if use_excel
        Sys.iswindows() || error("LiveExcel only works on Windows, with Excel installed")
        init_com()
        xl = running()
        wb = xl === nothing ? nothing : find_open(xl, path)
        if wb !== nothing
            result = f(wb)
            wb.Save()
            return result
        end
    end
    if !use_excel || file_format(path) == xlCSVUTF8
        wb = open_file(path)
        result = f(wb)
        wb.Save()
        return result
    end
    try
        in_hidden_excel(xl -> edit_file(f, xl, path))
    finally
        GC.gc()                                     # Excel ends when its objects are released
    end
end

"Whether Excel is installed."
function has_excel()
    Sys.iswindows() || return false
    init_com()
    try
        excel_clsid()
        true
    catch e
        e isa COMError || rethrow()
        false
    end
end

"Runs `f` with a new hidden Excel, and quits it."
@noinline function in_hidden_excel(f)
    xl = launch()
    try
        xl.DisplayAlerts = false                    # nobody is there to answer
        f(xl)
    finally
        xl.Quit()
    end
end

"Opens or creates a file in a hidden Excel, runs `f` on it and saves it."
function edit_file(f, xl, path)
    exists = isfile(path)
    wb = exists ? xl.Workbooks.Open(path) : xl.Workbooks.Add()
    try
        wb.ReadOnly && error("$path is read-only or open in another program")
        result = f(wb)
        if !exists
            isfile(path) && error("$path was created by another program meanwhile; nothing was saved")
            wb.SaveAs(path; FileFormat=file_format(path))
        elseif !wb.Saved
            wb.Save()
        end
        result
    finally
        wb.Close(false)
    end
end

"The full path of a file, as Excel writes it."
windows_path(path) = Sys.iswindows() ? replace(abspath(path), '/' => '\\') : abspath(path)

"The workbook of a path among those open in `xl`, or `nothing`."
function find_open(xl, path)
    for wb in xl.Workbooks
        lowercase(wb.FullName) == lowercase(path) && return wb
    end
    nothing
end

"The format in which a file is saved, by its extension."
file_format(path) = get(Dict(".csv" => xlCSVUTF8, ".xlsm" => xlOpenXMLWorkbookMacroEnabled,
    ".xlsb" => xlExcel12, ".xls" => xlExcel8), lowercase(splitext(path)[2]), xlOpenXMLWorkbook)

# ---------------------------------------------------------------- events

include("events.jl")

end
