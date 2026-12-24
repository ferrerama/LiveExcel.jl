# Reading and writing ZIP files, which is what an .xlsx is. Only zlib is needed; Julia includes it.

"A file inside a ZIP, still compressed."
struct ZipEntry
    name::String
    method::UInt16              # 0: as is; 8: deflate
    crc::UInt32
    size::Int                   # uncompressed
    data::Vector{UInt8}
end

"The state of zlib (`z_stream`)."
mutable struct ZStream
    next_in::Ptr{UInt8}
    avail_in::Cuint
    total_in::Culong
    next_out::Ptr{UInt8}
    avail_out::Cuint
    total_out::Culong
    msg::Ptr{UInt8}
    state::Ptr{Cvoid}
    zalloc::Ptr{Cvoid}
    zfree::Ptr{Cvoid}
    opaque::Ptr{Cvoid}
    data_type::Cint
    adler::Culong
    reserved::Culong
    ZStream() = new(C_NULL, 0, 0, C_NULL, 0, 0, C_NULL, C_NULL, C_NULL, C_NULL, C_NULL, 0, 0, 0)
end

"The checksum that a ZIP keeps of each file."
crc32(data) = ccall((:crc32, libz), Culong, (Culong, Ptr{UInt8}, Cuint), 0, data, length(data)) % UInt32

"Decompresses `size` bytes."
function inflate(data, size)
    out, z = Vector{UInt8}(undef, size + 1), ZStream()     # one spare byte: never an empty buffer
    GC.@preserve data out begin
        z.next_in, z.avail_in = pointer(data), length(data)
        z.next_out, z.avail_out = pointer(out), length(out)
        ccall((:inflateInit2_, libz), Cint, (Ref{ZStream}, Cint, Cstring, Cint),
            z, -15, "1", sizeof(ZStream)) == 0 || error("zlib could not start")
        r = ccall((:inflate, libz), Cint, (Ref{ZStream}, Cint), z, 4)
        n = z.total_out
        ccall((:inflateEnd, libz), Cint, (Ref{ZStream},), z)
        r == 1 && n == size || error("the file is damaged")
    end
    resize!(out, size)
end

"Compresses data into an entry of a ZIP."
function ZipEntry(name, content)
    data = Vector{UInt8}(content)
    n = Ref{Culong}(ccall((:compressBound, libz), Culong, (Culong,), length(data)))
    out = Vector{UInt8}(undef, n[])
    ccall((:compress, libz), Cint, (Ptr{UInt8}, Ref{Culong}, Ptr{UInt8}, Culong),
        out, n, data, length(data)) == 0 || error("zlib could not compress")
    # zlib adds 2 bytes before and 4 after, which a ZIP does not have.
    ZipEntry(name, 8, crc32(data), length(data), out[3:n[]-4])
end

"The uncompressed content of an entry."
function content(e::ZipEntry)
    e.method in (0, 8) || error("$(e.name) uses an unsupported compression")
    data = e.method == 0 ? copy(e.data) : inflate(e.data, e.size)
    crc32(data) == e.crc || error("$(e.name) is damaged")
    data
end

"The entries of a ZIP file."
function read_zip(b::Vector{UInt8})
    num(T, i) = sum(T(b[i+k]) << 8k for k in 0:sizeof(T)-1) % T       # i: from 1
    last = findlast(UInt8[0x50, 0x4b, 5, 6], b)
    last === nothing && error("it is not an .xlsx file, or it has a password")
    n, p = num(UInt16, first(last) + 10), num(UInt32, first(last) + 16)
    (n == 0xffff || p == 0xffffffff) && error("the file is too large")
    p = Int(p) + 1
    map(1:n) do _
        num(UInt32, p) == 0x02014b50 || error("the file is damaged")
        num(UInt16, p + 8) & 1 == 0 || error("the file has a password")
        csize, len = Int(num(UInt32, p + 20)), Int(num(UInt16, p + 28))
        q = Int(num(UInt32, p + 42)) + 1
        start = q + 30 + num(UInt16, q + 26) + num(UInt16, q + 28)
        e = ZipEntry(String(b[p+46:p+45+len]), num(UInt16, p + 10), num(UInt32, p + 16),
            Int(num(UInt32, p + 24)), b[start:start+csize-1])
        p += 46 + len + num(UInt16, p + 30) + num(UInt16, p + 32)
        e
    end
end

"The bytes of a ZIP file with those entries."
function zip_bytes(entries)
    io, central = IOBuffer(), IOBuffer()
    for e in entries
        offset = position(io)
        # Version, flags (names in UTF-8), method, time, date (1980-01-01), checksum and sizes.
        common = (UInt16(20), 0x0800, e.method, 0x0000, 0x0021, e.crc,
            UInt32(length(e.data)), UInt32(e.size), UInt16(sizeof(e.name)), 0x0000)
        foreach(x -> write(io, htol(x)), (0x04034b50, common...))
        write(io, e.name, e.data)
        foreach(x -> write(central, htol(x)),
            (0x02014b50, UInt16(20), common..., 0x0000, 0x0000, 0x0000, 0x00000000, UInt32(offset)))
        write(central, e.name)
    end
    offset, n, dir = position(io), UInt16(length(entries)), take!(central)
    write(io, dir)
    foreach(x -> write(io, htol(x)),
        (0x06054b50, 0x0000, 0x0000, n, n, UInt32(length(dir)), UInt32(offset), 0x0000))
    take!(io)
end
