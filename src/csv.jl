# CSV files, without Excel. Each field keeps its original text: only what is written changes.

"A line of a CSV: the text of its fields, quotes included, and how it ends."
mutable struct CsvLine
    fields::Vector{String}
    ending::String
end

"A CSV file, which is a book with a single sheet."
mutable struct CsvBook
    const path::String
    const lines::Vector{CsvLine}
    const separator::Char
    const decimal::Char
    const ending::String
    const encoding::Symbol          # :utf8, :utf8mark or :windows
    edited::Bool
    fingerprint::Union{Nothing,UInt}    # of the file when it was read
end

# Windows-1252, which many programs use for CSV: the bytes 0x80 to 0x9f.
const WINDOWS_CHARS = collect("€\u81‚ƒ„…†‡ˆ‰Š‹Œ\u8dŽ\u8f\u90‘’“”•–—˜™š›œ\u9džŸ")

"The text of a byte string in Windows-1252."
from_windows(b) = join(0x80 <= x <= 0x9f ? WINDOWS_CHARS[x-0x7f] : Char(x) for x in b)
"The bytes of a text in Windows-1252."
to_windows(s) = map(collect(s)) do c
    i = findfirst(==(c), WINDOWS_CHARS)
    i !== nothing ? UInt8(0x7f + i) : c <= 'ÿ' && !('\u80' <= c <= '\u9f') ? UInt8(c) :
        error("the file is in Windows-1252, which does not have the character '$c'")
end

"Reads a CSV file; if it does not exist, an empty one."
function CsvBook(path)
    isfile(path) || return CsvBook(path, CsvLine[], ',', '.', "\r\n", :utf8mark, true, nothing)
    b = read(path)
    original = hash(b)                                # before String, which empties the bytes
    0x00 in b && error("$path is not in UTF-8 or Windows-1252")
    encoding = !isvalid(String, b) ? :windows : first(b, 3) == [0xef, 0xbb, 0xbf] ? :utf8mark : :utf8
    s = encoding == :windows ? from_windows(b) : String(encoding == :utf8 ? b : b[4:end])
    separator = find_separator(s)
    lines = split_csv(s, separator)
    ending = isempty(lines) || lines[1].ending == "" ? "\r\n" : lines[1].ending
    # With semicolons the decimal mark is usually a comma: it is, if some number has it.
    has(re) = any(f -> occursin(re, f), Iterators.flatten(l.fields for l in lines))
    comma = separator != ',' && has(r"^-?\d+,\d+$") && !has(r"^-?\d+\.\d+$")
    CsvBook(path, lines, separator, comma ? ',' : '.', ending, encoding, false, original)
end

"The separator of a CSV: the most frequent one in its first line, outside quotes."
function find_separator(s)
    counts, quoted = Dict(',' => 0, ';' => 0, '\t' => 0), false
    for c in s
        c == '"' && (quoted = !quoted)
        quoted && continue
        c in "\r\n" && break
        haskey(counts, c) && (counts[c] += 1)
    end
    n = maximum(values(counts))
    first(c for c in (',', ';', '\t') if counts[c] == n)
end

"Splits the text of a CSV into lines and fields."
function split_csv(s, separator)
    lines, fields = CsvLine[], String[]
    b, sep = codeunits(s), UInt8(separator)
    i, start, n, quoted = 1, 1, length(b), false
    field(stop) = String(b[start:stop])
    while i <= n
        c = b[i]
        if quoted
            c == UInt8('"') && (quoted = false)     # a double quote closes and opens again
        elseif c == UInt8('"') && (i == start || b[i-1] == UInt8('"') && b[start] == UInt8('"'))
            quoted = true
        elseif c == sep
            push!(fields, field(i - 1))
            start = i + 1
        elseif c == UInt8('\n') || c == UInt8('\r')
            push!(fields, field(i - 1))
            crlf = c == UInt8('\r') && i < n && b[i+1] == UInt8('\n')
            push!(lines, CsvLine(fields, crlf ? "\r\n" : string(Char(c))))
            i += crlf
            start, fields = i + 1, String[]
        end
        i += 1
    end
    quoted && error("the CSV has quotes that are never closed")
    if start <= n || !isempty(fields)
        push!(lines, CsvLine(push!(fields, field(n)), ""))
    end
    lines
end

"The value of a field. What would not be written the same way, such as `00123`, is text."
function csv_value(s, decimal)
    s == "" && return missing
    startswith(s, '"') && return replace(chop(s; head=1, tail=endswith(s, '"') ? 1 : 0), "\"\"" => "\"")
    s in ("TRUE", "true") && return true
    s in ("FALSE", "false") && return false
    t = decimal == ',' ? replace(s, ',' => '.', '.' => ',') : s
    if occursin(r"^-?(0|[1-9]\d*)(\.\d+)?([eE][+-]?\d+)?$", t) && count(isdigit, t) <= 17
        return parse(Float64, t)
    end
    if occursin(r"^\d{4}-\d\d-\d\d([T ]\d\d:\d\d(:\d\d(\.\d{1,3})?)?)?$", s)
        d = tryparse(DateTime, replace(s, ' ' => 'T'))
        d === nothing || return d
    end
    String(s)
end

"The text of a value in a CSV."
csv_text(::Missing, b) = ""
csv_text(x::Bool, b) = x ? "TRUE" : "FALSE"
csv_text(x::Integer, b) = string(x)
csv_text(x::Float64, b) = replace(number_text(x), '.' => b.decimal)
csv_text(x::ExcelError, b) = string(x)
csv_text(x::Date, b) = string(x)
csv_text(x::DateTime, b) = x == DateTime(Date(x)) ? string(Date(x)) : string(x)
csv_text(x::Time, b) = string(x)
function csv_text(s::String, b)
    # In quotes if it needs them, or if without them it would be read as something else.
    plain = !any(c -> c == b.separator || c in "\"\r\n", s) && (s == "" || isequal(csv_value(s, b.decimal), s))
    plain ? s : string('"', replace(s, "\"" => "\"\""), '"')
end

sheet_names(b::CsvBook) = [splitext(basename(b.path))[1]]
get_sheet(b::CsvBook, i) = b
book_of(b::CsvBook) = b
filled(b::CsvBook, i, j) = i <= length(b.lines) && j <= length(b.lines[i].fields) && b.lines[i].fields[j] != ""
filled_cells(b::CsvBook) = ((i, j) for (i, l) in enumerate(b.lines) for (j, f) in enumerate(l.fields) if f != "")
get_value(b::CsvBook, i, j) = filled(b, i, j) ? csv_value(b.lines[i].fields[j], b.decimal) : missing
get_formula(b::CsvBook, i, j) = filled(b, i, j) ? b.lines[i].fields[j] : ""
set_formula!(::CsvBook, i, j, s) = error("a .csv file cannot hold formulas")
function set_value!(b::CsvBook, i, j, x)
    text = csv_text(x, b)
    b.edited = true
    text == "" && !filled(b, i, j) && return
    while length(b.lines) < i
        isempty(b.lines) || b.lines[end].ending != "" || (b.lines[end].ending = b.ending)
        push!(b.lines, CsvLine([""], b.ending))
    end
    fields = b.lines[i].fields
    while length(fields) < j
        push!(fields, "")
    end
    fields[j] = text
end

function save_book(b::CsvBook)
    b.edited || return
    s = join(join(l.fields, b.separator) * l.ending for l in b.lines)
    write_file(b, b.encoding == :windows ? to_windows(s) :
        Vector{UInt8}(b.encoding == :utf8mark ? "\ufeff" * s : s))
end
