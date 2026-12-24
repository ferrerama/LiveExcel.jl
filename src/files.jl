# Closed files, without Excel: the same syntax for values and formulas.

# ---------------------------------------------------------------- addresses and formulas

const MAX_ROW, MAX_COL = 1_048_576, 16_384

"The number of a column from its letters."
column_number(s) = foldl((n, c) -> 26n + (uppercase(c) - 'A' + 1), s; init=0)
column_number(j::Integer) = Int(j)
"The letters of a column from its number."
column_letters(j) = j == 0 ? "" : column_letters((j - 1) ÷ 26) * ('A' + (j - 1) % 26)
"The name of a cell, such as `B5`."
cell_name(i, j) = string(column_letters(j), i)

"First row, first column, last row and last column of an address such as `A1:C5`."
function parse_address(s)
    m = match(r"^\$?([A-Za-z]{1,3})\$?(\d{1,7})(?::\$?([A-Za-z]{1,3})\$?(\d{1,7}))?$", s)
    m === nothing && error("\"$s\" needs Excel: without it, ranges are written like A1 or A1:C5")
    i, j = parse(Int, m[2]), column_number(m[1])
    k, l = m[3] === nothing ? (i, j) : (parse(Int, m[4]), column_number(m[3]))
    b = (min(i, k), min(j, l), max(i, k), max(j, l))
    b[1] >= 1 && b[3] <= MAX_ROW && b[4] <= MAX_COL || error("\"$s\" is outside the sheet")
    b
end

# What is copied as is (texts, sheet names, columns of tables), and then the references.
const FORMULA_PIECES = r"\"(?:[^\"]|\"\")*\"|'(?:[^']|'')*'|\[[^\]]*\]|(?<![\w.\\$])(?:\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d{1,7}:\$?\d{1,7}|\$?[A-Za-z]{1,3}\$?\d{1,7})(?![\w.(!])"

"Moves the relative references of a formula, as when copying it to another cell."
function shift_formula(f, di, dj)
    di == dj == 0 && return String(f)
    replace(f, FORMULA_PIECES => function (piece)
        piece[1] in "\"'[" && return piece
        parts = map(split(piece, ':')) do x
            m = match(r"^(\$?)([A-Za-z]*)(\$?)(\d*)$", x)
            colfix, rowfix = m[1] != "", m[3] != "" || m[2] == "" && m[1] != ""
            j = m[2] == "" ? 1 : column_number(m[2])
            j > MAX_COL && return x                 # a name, not a column
            j += m[2] == "" || colfix ? 0 : dj
            i = m[4] == "" ? 1 : parse(Int, m[4]) + (rowfix ? 0 : di)
            1 <= i <= MAX_ROW && 1 <= j <= MAX_COL || return "#REF!"
            string(m[1], m[2] == "" ? "" : column_letters(j), m[3], m[4] == "" ? "" : i)
        end
        "#REF!" in parts ? "#REF!" : join(parts, ':')
    end)
end

# Functions newer than the format, which it keeps with a prefix.
const NEW_FUNCTIONS = r"(?<![\w.])(XLOOKUP|XMATCH|IFS|SWITCH|MAXIFS|MINIFS|TEXTJOIN|CONCAT|IFNA|DAYS|XOR)(?=\()"i
const ARRAY_FUNCTIONS = r"(?<![\w.])(FILTER|SORT|SORTBY|UNIQUE|SEQUENCE|RANDARRAY|LET|LAMBDA|MAP|REDUCE|SCAN|BYROW|BYCOL|MAKEARRAY|VSTACK|HSTACK|TOROW|TOCOL|WRAPROWS|WRAPCOLS|TAKE|DROP|CHOOSEROWS|CHOOSECOLS|EXPAND|TEXTSPLIT|GROUPBY|PIVOTBY)\("i

"The formula as the file keeps it, without the `=`. Rejects what Excel could not open."
function check_formula(f)
    f = String(chopprefix(f, "="))
    code = replace(f, r"\"(?:[^\"]|\"\")*\"|'(?:[^']|'')*'" => "0")
    occursin(r"[\"']", code) && error("the formula =$f has quotes that are never closed")
    depth = 0
    for c in code
        depth += c == '(' ? 1 : c == ')' ? -1 : 0
        depth < 0 && break
    end
    depth == 0 || error("the parentheses of the formula =$f do not match")
    occursin(';', replace(code, r"\{[^}]*\}" => "")) &&
        error("the formula =$f must separate its arguments with commas, as in English")
    m = match(ARRAY_FUNCTIONS, code)
    m === nothing || error("a formula with $(uppercase(m[1])) needs Excel")
    # Only outside texts and sheet names.
    replace(f, r"\"(?:[^\"]|\"\")*\"|'(?:[^']|'')*'|[^\"']+" =>
        x -> x[1] in "\"'" ? x : replace(x, NEW_FUNCTIONS => y -> "_xlfn." * uppercase(y)))
end

"The text of a number, with all its digits."
number_text(x::Float64) = isinteger(x) && abs(x) < 1e15 ? string(Int(x)) : string(x)

"A value as it can be kept in a file."
to_file(::Union{Nothing,Missing}) = missing
to_file(x::Union{Bool,Date,DateTime,Time,ExcelError}) = x
to_file(x::Integer) = x
to_file(x::Real) = (f = Float64(x); isfinite(f) ? f : ExcelError(2036))
to_file(x::Union{AbstractString,Symbol,AbstractChar}) = String(string(x))
to_file(x) = error("cannot write a value of type $(typeof(x)) in a cell")

"What identifies the content of a file, to know whether it changed; `nothing` if there is no file."
fingerprint(path) = isfile(path) ? hash(read(path)) : nothing

"Saves the bytes of a file, unless another program changed it since it was read."
function write_file(b, bytes)
    path = ispath(b.path) ? realpath(b.path) : b.path
    temporary = tempname(dirname(path); cleanup=false)
    try
        fingerprint(path) == b.fingerprint ||
            error("$path was changed by another program meanwhile; nothing was saved")
        isfile(path) && close(open(path, "r+"))     # fails if it cannot be written
        # In another file first and then in its place, so a failure never leaves it half written.
        write(temporary, bytes)
        isfile(path) && chmod(temporary, filemode(path) & 0o777)
        ccall(:jl_fs_rename, Int32, (Cstring, Cstring), temporary, path) == 0 ||
            error("$path could not be saved: it is read-only or open in another program")
    catch e
        rm(temporary; force=true)
        e isa SystemError || e isa Base.IOError || rethrow()
        error("$path could not be saved: it is read-only or open in another program")
    end
    b.fingerprint = hash(bytes)
    nothing
end

# ---------------------------------------------------------------- what each kind of file defines

"The names of the sheets of a file."
function sheet_names end
"A sheet of a file, by number."
function get_sheet end
"The file that a sheet belongs to."
function book_of end
"Whether a cell has something."
function filled end
"The row and column of every cell that has something."
function filled_cells end
"The value of a cell."
function get_value end
"The formula of a cell, or its value as text."
function get_formula end
"Writes a value in a cell."
function set_value! end
"Writes a formula in a cell."
function set_formula! end
"Saves a file, if something in it changed."
function save_book end

# ---------------------------------------------------------------- the objects

"A workbook read from a file, without Excel."
struct FileWorkbook
    data::Any
end
"The sheets of a [`FileWorkbook`](@ref)."
struct FileSheets
    data::Any
end
"A sheet of a file."
struct FileSheet
    data::Any
end
"A range of a file: first row, first column, last row and last column."
struct FileRange
    data::Any
    box::NTuple{4,Int}
    function FileRange(data, box)
        1 <= box[1] <= box[3] <= MAX_ROW && 1 <= box[2] <= box[4] <= MAX_COL ||
            error("the range is outside the sheet")
        new(data, box)
    end
end
"The cells of a sheet or of a range, by row and column."
struct FileCells
    data::Any
    box::NTuple{4,Int}
end

const FileObject = Union{FileWorkbook,FileSheets,FileSheet,FileRange,FileCells}

"What is inside an object of a file."
data(o) = getfield(o, :data)
"The limits of a range of a file."
box(o) = getfield(o, :box)

"Opens a `.csv`, `.xlsx` or `.xlsm` file without Excel."
function open_file(path)
    kind = lowercase(splitext(path)[2])
    kind == ".csv" && return FileWorkbook(CsvBook(path))
    kind in (".xlsx", ".xlsm") && return FileWorkbook(XlsxBook(path))
    error("a \"$kind\" file needs Excel; without it, .xlsx, .xlsm and .csv files can be edited")
end

"Reports something that only Excel can do."
needs_excel(what, s) = error("$what.$s needs Excel: in a closed file there are only values and formulas")

"The sheet with that number or name."
function find_sheet(d, k)
    names = sheet_names(d)
    i = k isa Integer ? k : findfirst(n -> lowercase(n) == lowercase(k), names)
    i !== nothing && 1 <= i <= length(names) || error("there is no sheet $(repr(k))")
    FileSheet(get_sheet(d, i))
end
(s::FileSheets)(k) = find_sheet(data(s), k)
Base.getindex(s::FileSheets, k) = s(k)
Base.length(s::FileSheets) = length(sheet_names(data(s)))
Base.iterate(s::FileSheets, i=1) = i > length(s) ? nothing : (s(i), i + 1)
Base.eltype(::Type{FileSheets}) = FileSheet

function Base.getproperty(o::FileSheets, s::Symbol)
    lowercase(String(s)) == "count" ? length(o) : needs_excel("Worksheets", s)
end

function Base.getproperty(o::FileWorkbook, s::Symbol)
    d, k = data(o), lowercase(String(s))
    k in ("worksheets", "sheets") ? FileSheets(d) :
    k == "activesheet" ? find_sheet(d, 1) :
    k == "name" ? basename(d.path) :
    k == "fullname" ? d.path :
    k == "path" ? dirname(d.path) :
    k == "save" ? () -> save_book(d) : needs_excel("Workbook", s)
end

"The name of a sheet of a file."
sheet_name(d) = d isa CsvBook ? only(sheet_names(d)) : d.name

function Base.getproperty(o::FileSheet, s::Symbol)
    d, k = data(o), lowercase(String(s))
    k == "range" ? (a, b=a) -> file_range(d, a, b) :
    k == "cells" ? FileCells(d, (1, 1, MAX_ROW, MAX_COL)) :
    k == "name" ? sheet_name(d) :
    k == "parent" ? FileWorkbook(book_of(d)) :
    k == "usedrange" ? used_range(d) :
    k == "rows" ? (Count=MAX_ROW,) :
    k == "columns" ? (Count=MAX_COL,) : needs_excel("Worksheet", s)
end

"The range between two corners, each an address or a range."
function file_range(d, a, b)
    x, y = map(c -> c isa FileRange ? box(c) : parse_address(c), (a, b))
    FileRange(d, (min(x[1], y[1]), min(x[2], y[2]), max(x[3], y[3]), max(x[4], y[4])))
end

"The range with everything that is written in a sheet."
function used_range(d)
    b = (MAX_ROW, MAX_COL, 0, 0)
    for (i, j) in filled_cells(d)
        b = (min(b[1], i), min(b[2], j), max(b[3], i), max(b[4], j))
    end
    FileRange(d, b[3] == 0 ? (1, 1, 1, 1) : b)
end

"The table around a range: up to the first empty rows and columns."
function current_region(d, (i1, j1, i2, j2))
    any_filled(is, js) = any(filled(d, i, j) for i in is, j in js if i >= 1 && j >= 1)
    while true
        before = (i1, j1, i2, j2)
        while any_filled(i2+1, j1-1:j2+1); i2 += 1; end
        while any_filled(i1-1, j1-1:j2+1); i1 -= 1; end
        while any_filled(i1-1:i2+1, j2+1); j2 += 1; end
        while any_filled(i1-1:i2+1, j1-1); j1 -= 1; end
        before == (i1, j1, i2, j2) && return FileRange(d, before)
    end
end

"The last cell in a direction, as Ctrl and an arrow in Excel."
function range_end(d, i, j, direction)
    di, dj = direction == xlUp ? (-1, 0) : direction == xlDown ? (1, 0) :
        direction == xlToLeft ? (0, -1) : direction == xlToRight ? (0, 1) :
        error("End takes xlUp, xlDown, xlToLeft or xlToRight")
    inside(i, j) = 1 <= i <= MAX_ROW && 1 <= j <= MAX_COL
    full(i, j) = inside(i, j) && filled(d, i, j)
    run = full(i, j) && full(i + di, j + dj)        # inside a block: up to where it ends
    while inside(i + di, j + dj)
        run && !full(i + di, j + dj) && break
        i, j = i + di, j + dj
        !run && full(i, j) && break
    end
    FileRange(d, (i, j, i, j))
end

function (c::FileCells)(i::Integer, j=nothing)
    i1, j1, i2, j2 = box(c)
    # With a single number, they are counted by rows.
    j === nothing && ((i, j) = fldmod1(i, j2 - j1 + 1))
    i, j = i1 + i - 1, j1 + column_number(j) - 1
    FileRange(data(c), (i, j, i, j))
end
Base.getindex(c::FileCells, i...) = c(i...)
Base.setindex!(c::FileCells, v, i...) = (c(i...).Value = v)
Base.getproperty(::FileCells, s::Symbol) = needs_excel("Cells", s)

"Reads something from each cell: a value if there is one cell, a matrix if there are more."
function read_cells(f, d, (i1, j1, i2, j2))
    i1 == i2 && j1 == j2 && return f(d, i1, j1)
    identity.(Any[f(d, i, j) for i in i1:i2, j in j1:j2])
end

function Base.getproperty(o::FileRange, s::Symbol)
    d, b, k = data(o), box(o), lowercase(String(s))
    m, n = b[3] - b[1] + 1, b[4] - b[2] + 1
    k == "value" ? read_cells(get_value, d, b) :
    k == "formula" ? read_cells(get_formula, d, b) :
    k == "row" ? b[1] :
    k == "column" ? b[2] :
    k in ("count", "countlarge") ? m * n :
    k == "rows" ? (Count=m,) :
    k == "columns" ? (Count=n,) :
    k == "cells" ? FileCells(d, b) :
    k in ("worksheet", "parent") ? FileSheet(d) :
    k == "address" ? AddressText(range_address(b, true, true), o, nothing) :
    k == "offset" ? (i=0, j=0) -> FileRange(d, b .+ (i, j, i, j)) :
    k == "resize" ? (r=m, c=n) -> FileRange(d, (b[1], b[2], b[1] + r - 1, b[2] + c - 1)) :
    k == "currentregion" ? current_region(d, b) :
    k == "end" ? x -> range_end(d, b[1], b[2], x) :
    k == "clearcontents" ? () -> (write_cells(d, b, missing); nothing) : needs_excel("Range", s)
end

"The address of a range, with or without `\$`."
function range_address(b, rowabs, colabs)
    name(i, j) = string(colabs ? "\$" : "", column_letters(j), rowabs ? "\$" : "", i)
    b[1] == b[3] && b[2] == b[4] ? name(b[1], b[2]) : name(b[1], b[2]) * ":" * name(b[3], b[4])
end
# r.Address(false, false)
call_member(o::FileRange, ::Nothing, args, kw) =
    ((r, c) -> range_address(box(o), r, c))(get(args, 1, get(kw, :RowAbsolute, true)),
        get(args, 2, get(kw, :ColumnAbsolute, true)))

"Writes a value in all the cells of a range, or a matrix of the same size."
function write_cells(d, (i1, j1, i2, j2), x)
    x isa AbstractVector && (x = reshape(x, :, 1))
    if x isa AbstractMatrix
        size(x) == (i2 - i1 + 1, j2 - j1 + 1) ||
            error("the data is $(join(size(x), "×")) and the range $(i2 - i1 + 1)×$(j2 - j1 + 1)")
        values = map(to_file, x)                    # all of them first: it is all or nothing
        for j in axes(values, 2), i in axes(values, 1)
            write_cell(d, i1 + i - 1, j1 + j - 1, values[i, j], 0, 0)
        end
    else
        v = to_file(x)
        for j in j1:j2, i in i1:i2
            write_cell(d, i, j, v, i - i1, j - j1)
        end
    end
end
"Writes a value in a cell; in an .xlsx, a text that starts with `=` is a formula."
function write_cell(d, i, j, v, di, dj)
    if v isa String && !(d isa CsvBook) && startswith(v, '=') && length(v) > 1
        set_formula!(d, i, j, shift_formula(v, di, dj))
    else
        set_value!(d, i, j, v)
    end
end

function Base.setproperty!(o::FileRange, s::Symbol, v)
    k = lowercase(String(s))
    k in ("value", "formula") || needs_excel("Range", s)
    data(o) isa CsvBook && k == "formula" && set_formula!(data(o), 0, 0, v)
    write_cells(data(o), box(o), v isa FileRange ? v.Value : v)
    v
end
Base.setproperty!(o::Union{FileWorkbook,FileSheets,FileSheet,FileCells}, s::Symbol, v) =
    needs_excel(chopprefix(string(nameof(typeof(o))), "File"), s)

Base.propertynames(::FileWorkbook, private::Bool=false) = (:ActiveSheet, :FullName, :Name, :Path, :Save, :Sheets, :Worksheets)
Base.propertynames(::FileSheets, private::Bool=false) = (:Count,)
Base.propertynames(::FileCells, private::Bool=false) = ()
Base.propertynames(::FileSheet, private::Bool=false) = (:Cells, :Columns, :Name, :Parent, :Range, :Rows, :UsedRange)
Base.propertynames(::FileRange, private::Bool=false) = (:Address, :Cells, :ClearContents, :Column, :Columns, :Count,
    :CountLarge, :CurrentRegion, :End, :Formula, :Offset, :Parent, :Resize, :Row, :Rows, :Value, :Worksheet)
Base.show(io::IO, o::FileObject) = print(io, nameof(typeof(o)))
Base.show(io::IO, o::FileRange) = print(io, "FileRange(", range_address(box(o), false, false), ")")

include("zip.jl")
include("csv.jl")
include("xlsx.jl")
