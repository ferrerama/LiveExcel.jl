# .xlsx files, without Excel. Only the XML of the cells that are written changes; formats, charts
# and everything else is kept as it was.

# ---------------------------------------------------------------- XML

"A tag of an XML, and where it is in the text."
struct Tag
    name::SubString{String}         # without prefix
    attributes::SubString{String}
    kind::Symbol                    # :open, :close or :empty
    start::Int
    stop::Int
end

"The next tag from byte `i`, or `nothing`."
function next_tag(s::String, i)
    b, n = codeunits(s), ncodeunits(s)
    while true
        i = findnext(==(UInt8('<')), b, i)
        i === nothing && return nothing
        skip = startswith(SubString(s, i), "<!--") ? "-->" :
            startswith(SubString(s, i), "<![CDATA[") ? "]]>" : b[i+1] in b"?!" ? ">" : ""
        skip == "" && break
        i = last(findnext(skip, s, i)) + 1
    end
    j, mark = i + 1, 0x00
    while b[j] != UInt8('>') || mark != 0
        mark == 0 ? (b[j] in b"\"'" && (mark = b[j])) : (b[j] == mark && (mark = 0x00))
        j += 1
    end
    closing, empty = b[i+1] == UInt8('/'), b[j-1] == UInt8('/')
    from = i + 1 + closing
    k = from
    while k < j && !(b[k] in b" \t\r\n/")
        k += 1
    end
    colon = findfirst(==(UInt8(':')), view(b, from:k-1))     # only in the name, not in the whole text
    colon === nothing || (from += colon)
    Tag(SubString(s, from, prevind(s, k)), k < j - empty ? SubString(s, k, prevind(s, j - empty)) : SubString(""),
        closing ? :close : empty ? :empty : :open, i, j)
end

"The first tag with that name, opening an element, or `nothing`."
function find_tag(s, name, i=1)
    t = next_tag(s, i)
    while t !== nothing && (t.name != name || t.kind == :close)
        t = next_tag(s, t.stop + 1)
    end
    t
end

"The tag that closes an element; the same tag if it is empty."
function closing_tag(s, t::Tag)
    t.kind == :empty && return t
    depth, x = 1, t
    while depth > 0
        x = next_tag(s, x.stop + 1)
        x === nothing && error("the file has a damaged XML")
        x.name == t.name && (depth += x.kind == :open ? 1 : x.kind == :close ? -1 : 0)
    end
    x
end

"The text between the start and the end of an element."
function inside(s, t::Tag, e=closing_tag(s, t))
    t.kind == :empty ? "" : String(SubString(s, t.stop + 1, prevind(s, e.start)))
end

"All the elements with that name, as `(tag, text inside)`."
function elements(s, name)
    r, t = Tuple{Tag,String}[], find_tag(s, name)
    while t !== nothing
        e = closing_tag(s, t)
        push!(r, (t, inside(s, t, e)))
        t = find_tag(s, name, e.stop + 1)
    end
    r
end

"The attributes of a tag, with their text as it is in the XML."
attributes(t) = Dict{String,String}(m[1] => m[2] !== nothing ? m[2] : replace(m[3], '"' => "&quot;")
    for m in eachmatch(r"([\w:.-]+)\s*=\s*(?:\"([^\"]*)\"|'([^']*)')", t))
attributes(t::Tag) = attributes(t.attributes)
"The attributes as they are written in a tag."
attribute_text(d) = join(" $k=\"$(d[k])\"" for k in sort!(collect(keys(d))))
"Whether an attribute is true."
istrue(d, k) = get(d, k, "0") in ("1", "true")

"Text of an XML, with its special characters."
function decode(s)
    occursin('&', s) || occursin("]]>", s) || return String(s)
    s = replace(s, r"<!\[CDATA\[(.*?)\]\]>"s => m -> encode(m[10:end-3]))
    replace(s, r"&(#x[0-9a-fA-F]+|#\d+|\w+);" => function (m)
        k = m[2:end-1]
        startswith(k, "#x") ? string(Char(parse(UInt32, k[3:end]; base=16))) :
        startswith(k, "#") ? string(Char(parse(UInt32, k[2:end]))) :
        get(Dict("lt" => "<", "gt" => ">", "amp" => "&", "quot" => "\"", "apos" => "'"), k, m)
    end)
end
"Text ready to go inside an XML."
encode(s) = replace(s, "&" => "&amp;", "<" => "&lt;", ">" => "&gt;", "\"" => "&quot;")

"The text of a cell, from its XML: Excel writes control characters as `_x000D_`."
cell_text(s) = replace(decode(s), r"_x[0-9a-fA-F]{4}_" => m -> string(Char(parse(UInt32, m[3:6]; base=16))))
"The XML of the text of a cell."
function encode_cell(s)
    s = replace(s, r"_(?=x[0-9a-fA-F]{4}_)" => "_x005F_")
    encode(replace(s, r"[\x00-\x08\x0b-\x1f]" => m -> "_x$(uppercase(string(UInt32(m[1]); base=16, pad=4)))_"))
end

"The text of a string that may have several formats, without the phonetic guides."
function rich_text(s)
    io, t = IOBuffer(), next_tag(s, 1)
    while t !== nothing
        e = t
        if t.kind == :open && t.name in ("rPh", "t")
            e = closing_tag(s, t)
            t.name == "t" && print(io, cell_text(inside(s, t, e)))
        end
        t = next_tag(s, e.stop + 1)
    end
    String(take!(io))
end

# ---------------------------------------------------------------- the file

"A cell of an .xlsx."
mutable struct XlsxCell
    style::Int
    kind::String                        # the attribute t
    value::Union{Nothing,String}
    formula::Union{Nothing,String}      # without the =
    fattributes::Dict{String,String}    # those of the formula
    extra::Dict{String,String}          # other attributes of the cell
    raw::Union{Nothing,String}          # its original XML, while nobody changes it
end

"A row of a sheet: its attributes, its cells by column, and any other XML."
struct XlsxRow
    attributes::Dict{String,String}
    cells::Dict{Int,XlsxCell}
    rest::String
end

"An .xlsx file."
mutable struct XlsxBook
    const path::String
    const entries::Vector{ZipEntry}
    const parts::Dict{String,String}        # the parts already read or changed
    const main::String                      # the name of the part of the workbook
    const relations::Dict{String,Tuple{String,String}}
    const sheets::Vector{Any}
    const date1904::Bool
    strings::Union{Nothing,Vector{String}}
    styles::Union{Nothing,Vector{String}}   # the XML of each cell style
    formats::Dict{Int,String}               # the custom number formats
    edited::Bool
    fingerprint::Union{Nothing,UInt}        # of the file when it was read
end

"A sheet of an .xlsx. Its cells are read the first time they are needed."
mutable struct XlsxSheet
    const book::XlsxBook
    const name::String
    const part::String
    loaded::Bool
    edited::Bool
    head::String                            # the XML before and after the cells
    tail::String
    prefix::String
    rows::Dict{Int,XlsxRow}
    columns::Vector{Tuple{UnitRange{Int},Int}}      # the style of whole columns
    shared::Dict{String,Tuple{Int,Int}}     # where each shared formula is written
    arrays::Vector{NTuple{4,Int}}           # ranges of array formulas
    locked::Vector{NTuple{4,Int}}           # headers and totals of tables
    XlsxSheet(book, name, part) = new(book, name, part, false, false, "", "", "", Dict(), [], Dict(), [], [])
end

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
const RELATIONS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
const XML = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"

"The parts of an empty workbook with one sheet."
function empty_xlsx(path)
    kind = "application/vnd.openxmlformats-officedocument.spreadsheetml."
    package = "http://schemas.openxmlformats.org/package/2006/"
    book = lowercase(splitext(path)[2]) == ".xlsm" ? "application/vnd.ms-excel.sheet.macroEnabled." : kind * "sheet."
    ["[Content_Types].xml" => """$XML<Types xmlns="$(package)content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="$(book)main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="$(kind)worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="$(kind)styles+xml"/></Types>""",
        "_rels/.rels" => """$XML<Relationships xmlns="$(package)relationships"><Relationship Id="rId1" Type="$RELATIONS/officeDocument" Target="xl/workbook.xml"/></Relationships>""",
        "xl/workbook.xml" => """$XML<workbook xmlns="$MAIN" xmlns:r="$RELATIONS"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>""",
        "xl/_rels/workbook.xml.rels" => """$XML<Relationships xmlns="$(package)relationships"><Relationship Id="rId1" Type="$RELATIONS/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="$RELATIONS/styles" Target="styles.xml"/></Relationships>""",
        "xl/styles.xml" => """$XML<styleSheet xmlns="$MAIN"><fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>""",
        "xl/worksheets/sheet1.xml" => """$XML<worksheet xmlns="$MAIN"><sheetData/></worksheet>"""]
end

"Reads an .xlsx file; if it does not exist, an empty one."
function XlsxBook(path)
    bytes = isfile(path) ? read(path) : nothing
    new = bytes === nothing
    entries = new ? [ZipEntry(k, v) for (k, v) in empty_xlsx(path)] : read_zip(bytes)
    parts = Dict{String,String}()
    main = first(target for (kind, target) in values(read_relations(entries, parts, "")) if kind == "officeDocument")
    s = read_part(entries, parts, main)
    properties = find_tag(s, "workbookPr")
    b = XlsxBook(path, entries, parts, main, read_relations(entries, parts, main), [],
        properties !== nothing && istrue(attributes(properties), "date1904"), nothing, nothing, Dict(), new, new ? nothing : hash(bytes))
    for (t, _) in elements(s, "sheet")
        d = attributes(t)
        id = first(v for (k, v) in d if endswith(k, ":id"))
        kind, part = b.relations[id]
        kind == "worksheet" && push!(b.sheets, XlsxSheet(b, decode(d["name"]), part))
    end
    b
end

"The text of a part of the file."
read_part(entries, parts, name) = get!(parts, name) do
    i = findfirst(e -> e.name == name, entries)
    i === nothing && error("the file does not have the part $name")
    s = String(content(entries[i]))
    isvalid(s) && !occursin('\0', s) || error("the part $name is not in UTF-8")
    String(chopprefix(s, "\ufeff"))
end
read_part(b::XlsxBook, name) = read_part(b.entries, b.parts, name)

"The name of the part with the relations of another."
relations_name(part) = (i = something(findlast('/', part), 0); part[1:i] * "_rels/" * part[i+1:end] * ".rels")

"What a part refers to: the kind and the name of each part, by identifier."
function read_relations(entries, parts, part)
    name, r = relations_name(part), Dict{String,Tuple{String,String}}()
    any(e -> e.name == name, entries) || return r
    folder = split(part, '/')[1:end-1]
    for (t, _) in elements(read_part(entries, parts, name), "Relationship")
        d = attributes(t)
        get(d, "TargetMode", "") == "External" && continue
        target = decode(d["Target"])
        path = startswith(target, '/') ? SubString{String}[] : copy(folder)
        for x in split(target, '/'; keepempty=false)
            x == ".." ? pop!(path) : x == "." || push!(path, x)
        end
        r[d["Id"]] = (last(split(d["Type"], '/')), join(path, '/'))
    end
    r
end

"The name of the part of a kind that the workbook refers to, or `nothing`."
function part_of(b::XlsxBook, kind)
    for (k, name) in values(b.relations)
        k == kind && return name
    end
    nothing
end

"The text that several cells share, by position."
function shared_strings(b::XlsxBook)
    b.strings === nothing || return b.strings
    name = part_of(b, "sharedStrings")
    b.strings = name === nothing ? String[] : [rich_text(x) for (_, x) in elements(read_part(b, name), "si")]
end

# ---------------------------------------------------------------- styles

"The XML of the style of each cell; also reads the number formats."
function cell_styles(b::XlsxBook)
    b.styles === nothing || return b.styles
    name = part_of(b, "styles")
    name === nothing && return b.styles = String[]
    s = read_part(b, name)
    t = find_tag(s, "numFmts")
    if t !== nothing
        for (x, _) in elements(inside(s, t), "numFmt")
            d = attributes(x)
            b.formats[parse(Int, d["numFmtId"])] = decode(d["formatCode"])
        end
    end
    t = find_tag(s, "cellXfs")
    t === nothing && return b.styles = String[]
    x = inside(s, t)
    b.styles = [x[e.start:closing_tag(x, e).stop] for (e, _) in elements(x, "xf")]
end

"The number format of a style."
function number_format(b, style)
    styles = cell_styles(b)
    style < length(styles) || return 0
    parse(Int, get(attributes(next_tag(styles[style+1], 1)), "numFmtId", "0"))
end

"Whether the numbers with that style are shown as dates."
function is_date(b, style)
    id = number_format(b, style)
    haskey(b.formats, id) || return id in 14:22 || id in 27:36 || id in 45:47 || id in 50:58
    code = replace(b.formats[id], r"\"[^\"]*\"|\\.|_.|\*.|\[(?![hms]+\])[^\]]*\]"i => "", r"general"i => "")
    occursin(r"[ymdhs]"i, code)
end

"The style equal to another but with a date format; it is added if there is none."
function date_style(b, style, id)
    number_format(b, style) == 0 || return style        # the cell already has its own format
    styles = cell_styles(b)
    isempty(styles) && error("the file has no styles: a date cannot be written")
    xml = styles[style+1]
    t = next_tag(xml, 1)
    d = attributes(t)
    d["numFmtId"], d["applyNumberFormat"] = string(id), "1"
    name = match(r"^<([\w:]+)", xml)[1]
    new = "<$name$(attribute_text(d))$(t.kind == :empty ? "/>" : ">")$(xml[t.stop+1:end])"
    i = findfirst(==(new), styles)
    i === nothing || return i - 1
    push!(styles, new)
    part = part_of(b, "styles")
    s = read_part(b, part)
    t = find_tag(s, "cellXfs")
    e = closing_tag(s, t)
    d = attributes(t)
    d["count"] = string(length(styles))
    open = match(r"^<[\w:]+", s[t.start:t.stop]).match
    b.parts[part] = string(s[1:t.start-1], open, attribute_text(d), ">", s[t.stop+1:prevind(s, e.start)], new, s[e.start:end])
    length(styles) - 1
end

# ---------------------------------------------------------------- cells

"Reads the cells of a sheet, if they are not read yet."
function load!(s::XlsxSheet)
    s.loaded && return s
    x = read_part(s.book, s.part)
    t = find_tag(x, "sheetData")
    t === nothing && error("the sheet $(s.name) has no cells")
    e = closing_tag(x, t)
    s.head, s.tail = x[1:prevind(x, t.start)], x[nextind(x, e.stop):end]
    s.prefix = match(r"^<((?:\w+:)?)", x[t.start:t.stop])[1]
    for (c, _) in elements(s.head, "col")
        d = attributes(c)
        haskey(d, "style") && push!(s.columns, (parse(Int, d["min"]):parse(Int, d["max"]), parse(Int, d["style"])))
    end
    i, stop, row = t.stop + 1, e.start, 0
    while t.kind == :open
        r = next_tag(x, i)
        r.start >= stop && break
        d = attributes(r)
        row = haskey(d, "r") ? parse(Int, d["r"]) : row + 1
        close = r.kind == :empty ? r : read_row!(s, x, r, row, d)
        r.kind == :empty && (s.rows[row] = XlsxRow(d, Dict(), ""))
        i = close.stop + 1
    end
    for (kind, part) in values(read_relations(s.book.entries, s.book.parts, s.part))
        kind == "table" || continue
        d = attributes(find_tag(read_part(s.book, part), "table"))
        i1, j1, i2, j2 = parse_address(d["ref"])
        get(d, "headerRowCount", "1") == "0" || push!(s.locked, (i1, j1, i1, j2))
        get(d, "totalsRowCount", "0") == "0" || push!(s.locked, (i2, j1, i2, j2))
    end
    s.loaded = true
    s
end

"Reads a row and returns the tag that closes it."
function read_row!(s, x, t, row, d)
    cells, rest, col = Dict{Int,XlsxCell}(), IOBuffer(), 0
    t = next_tag(x, t.stop + 1)
    while !(t.kind == :close && t.name == "row")
        e = closing_tag(x, t)
        if t.name == "c"
            a = attributes(t)
            col = haskey(a, "r") ? parse_address(a["r"])[2] : col + 1
            cells[col] = read_cell(s, x, t, e, a, row, col)
        else
            print(rest, SubString(x, t.start, e.stop))
        end
        t = next_tag(x, e.stop + 1)
    end
    s.rows[row] = XlsxRow(d, cells, String(take!(rest)))
    t
end

"Reads a cell."
function read_cell(s, x, t, e, a, row, col)
    raw = x[t.start:e.stop]
    haskey(a, "r") || (raw = replace(raw, r"^<[\w:]+" => m -> "$m r=\"$(cell_name(row, col))\""; count=1))
    c = XlsxCell(parse(Int, get(a, "s", "0")), get(a, "t", "n"), nothing, nothing, Dict(),
        filter(p -> !(p.first in ("r", "s", "t")), a), raw)
    t.kind == :empty && return c
    y = next_tag(x, t.stop + 1)
    while y.start < e.start
        z = closing_tag(x, y)
        if y.name == "v"
            c.value = c.kind == "str" ? cell_text(inside(x, y, z)) : decode(inside(x, y, z))
        elseif y.name == "is"
            c.value = rich_text(inside(x, y, z))
        elseif y.name == "f"
            c.formula, c.fattributes = decode(inside(x, y, z)), attributes(y)
            kind, ref = get(c.fattributes, "t", ""), get(c.fattributes, "ref", "")
            kind == "shared" && c.formula != "" && (s.shared[c.fattributes["si"]] = (row, col))
            kind in ("array", "dataTable") && ref != "" && push!(s.arrays, parse_address(ref))
        end
        y = next_tag(x, z.stop + 1)
    end
    c
end

"Whether a cell is inside any of those ranges."
within(boxes, i, j) = any(b -> b[1] <= i <= b[3] && b[2] <= j <= b[4], boxes)
"The cell of a row and a column, or `nothing`."
function find_cell(s::XlsxSheet, i, j)
    r = get(load!(s).rows, i, nothing)
    r === nothing ? nothing : get(r.cells, j, nothing)
end

sheet_names(b::XlsxBook) = [s.name for s in b.sheets]
get_sheet(b::XlsxBook, i) = b.sheets[i]
book_of(s::XlsxSheet) = s.book
"Whether a cell has something, a value or a formula."
has_content(c) = c !== nothing && (c.value !== nothing || c.formula !== nothing)
filled(s::XlsxSheet, i, j) = has_content(find_cell(s, i, j))
filled_cells(s::XlsxSheet) = ((i, j) for (i, r) in load!(s).rows for (j, c) in r.cells if has_content(c))

function get_value(s::XlsxSheet, i, j)
    c = find_cell(s, i, j)
    c === nothing && return missing
    if (c.formula !== nothing || within(s.arrays, i, j)) && (s.book.edited || c.value === nothing)
        error("$(cell_name(i, j)) has a formula that Excel calculates when it opens the file")
    end
    v = c.value
    v === nothing && return missing
    c.kind == "s" && return shared_strings(s.book)[parse(Int, v)+1]
    c.kind in ("str", "inlineStr") && return v
    c.kind == "b" && return v == "1" || v == "true"
    c.kind == "d" && return DateTime(first(rstrip(v, 'Z'), 23))
    if c.kind == "e"
        for (code, text) in ERROR_TEXTS
            text == v && return ExcelError(code)
        end
        return ExcelError(2015)
    end
    v == "" && return missing
    x = parse(Float64, v)
    is_date(s.book, c.style) ? to_datetime(x + 1462 * s.book.date1904) : x
end

"The formula of a cell; if it repeats the one of another cell, with its references moved."
function own_formula(s, c, i, j)
    get(c.fattributes, "t", "") == "shared" && c.formula == "" || return c.formula
    a, b = s.shared[c.fattributes["si"]]
    shift_formula(find_cell(s, a, b).formula, i - a, j - b)
end

function get_formula(s::XlsxSheet, i, j)
    c = find_cell(s, i, j)
    c === nothing && return ""
    c.formula === nothing || return "=" * replace(own_formula(s, c, i, j), r"_xlfn\.|_xlws\.|_xlpm\." => "")
    x = get_value(s, i, j)
    x === missing ? "" : x isa Float64 ? number_text(x) : x isa Bool ? uppercase(string(x)) :
        x isa DateTime ? c.value : string(x)
end

"The cell to write in, after checking that it can be changed; it is created if there is none."
function writable!(s::XlsxSheet, i, j)
    load!(s)
    name = cell_name(i, j)
    t = find_tag(s.tail, "sheetProtection")
    t !== nothing && istrue(attributes(t), "sheet") && error("the sheet $(s.name) is protected")
    within(s.arrays, i, j) && error("$name is part of an array formula: changing it needs Excel")
    within(s.locked, i, j) && error("$name is the header or total of a table: changing it needs Excel")
    r = get!(() -> XlsxRow(Dict(), Dict(), ""), s.rows, i)
    c = get!(() -> XlsxCell(default_style(s, r, j), "n", nothing, nothing, Dict(), Dict(), nothing), r.cells, j)
    if get(c.fattributes, "t", "") == "shared"
        si = c.fattributes["si"]
        get(s.shared, si, nothing) == (i, j) && unshare!(s, si)
    end
    s.edited = s.book.edited = true
    c.raw, c.formula, c.value, c.kind = nothing, nothing, nothing, "n"
    c.fattributes, c.extra = Dict(), Dict()
    c
end

"The style of a new cell: the one of its row or of its column."
function default_style(s, r, j)
    istrue(r.attributes, "customFormat") && return parse(Int, get(r.attributes, "s", "0"))
    for (cols, style) in s.columns
        j in cols && return style
    end
    0
end

"Writes in each cell its own formula, instead of a shared one."
function unshare!(s, si)
    cells = [(c, own_formula(s, c, i, j)) for (i, r) in s.rows for (j, c) in r.cells
             if get(c.fattributes, "t", "") == "shared" && c.fattributes["si"] == si]
    for (c, f) in cells
        c.formula, c.fattributes, c.raw = f, Dict(), nothing
    end
    delete!(s.shared, si)
end

function set_value!(s::XlsxSheet, i, j, x)
    x isa String && length(x) > 32767 && error("a cell cannot hold more than 32767 characters")
    c = writable!(s, i, j)
    if x isa Bool
        c.kind, c.value = "b", x ? "1" : "0"
    elseif x isa Real
        c.value = number_text(Float64(x))
    elseif x isa String
        c.kind, c.value = "inlineStr", x
    elseif x isa ExcelError
        c.kind, c.value = "e", string(x)
    elseif x isa Time
        c.value = number_text(Dates.value(x) / 8.64e13)
        c.style = date_style(s.book, c.style, 21)
    elseif x isa Union{Date,DateTime}
        d = DateTime(x)
        c.value = number_text(Dates.value(d - DAY_ZERO) / MS_PER_DAY - 1462 * s.book.date1904)
        c.style = date_style(s.book, c.style, d == DateTime(Date(d)) ? 14 : 22)
    end
end

function set_formula!(s::XlsxSheet, i, j, f)
    f = check_formula(f)
    writable!(s, i, j).formula = f
end

"The XML of a cell."
function cell_xml(s, c, i, j)
    c.raw === nothing || return c.raw
    p, d = s.prefix, copy(c.extra)
    d["r"] = cell_name(i, j)
    c.style == 0 || (d["s"] = string(c.style))
    body = if c.formula !== nothing
        "<$(p)f$(attribute_text(c.fattributes))>$(encode(c.formula))</$(p)f>"
    elseif c.value === nothing
        ""
    elseif c.kind == "inlineStr"
        d["t"] = c.kind
        "<$(p)is><$(p)t xml:space=\"preserve\">$(encode_cell(c.value))</$(p)t></$(p)is>"
    else
        c.kind == "n" || (d["t"] = c.kind)
        "<$(p)v>$(encode(c.value))</$(p)v>"
    end
    "<$(p)c$(attribute_text(d))>$body</$(p)c>"
end

"The XML of a sheet."
function sheet_xml(s::XlsxSheet)
    io, p = IOBuffer(), s.prefix
    t = find_tag(s.head, "dimension")           # optional; Excel works it out again
    print(io, t === nothing ? s.head : s.head[1:prevind(s.head, t.start)] * s.head[closing_tag(s.head, t).stop+1:end])
    print(io, "<$(p)sheetData>")
    for i in sort!(collect(keys(s.rows)))
        r = s.rows[i]
        d = filter(x -> x.first != "spans", r.attributes)
        d["r"] = string(i)
        print(io, "<$(p)row$(attribute_text(d))>")
        for j in sort!(collect(keys(r.cells)))
            print(io, cell_xml(s, r.cells[j], i, j))
        end
        print(io, r.rest, "</$(p)row>")
    end
    print(io, "</$(p)sheetData>", s.tail)
    String(take!(io))
end

# ---------------------------------------------------------------- saving

"Removes the results of the formulas of a sheet, which are no longer valid. Says if it has any."
function forget_results!(s::XlsxSheet)
    s.loaded || occursin(r"<(\w+:)?f[\s>/]", read_part(s.book, s.part)) || return false
    found = false
    for (i, r) in load!(s).rows, (j, c) in r.cells
        if c.formula !== nothing
            c.raw, c.value, c.kind = nothing, nothing, "n"
            delete!(c.extra, "vm")
        elseif within(s.arrays, i, j)
            c.raw, c.value, c.kind = nothing, nothing, "n"
        else
            continue
        end
        found = s.edited = true
    end
    found
end

"Removes from a part the elements that contain a text."
function remove_elements!(b, part, name, text)
    s = read_part(b, part)
    for (t, _) in reverse(elements(s, name))
        occursin(text, t.attributes) && (s = s[1:prevind(s, t.start)] * s[closing_tag(s, t).stop+1:end])
    end
    b.parts[part] = s
end

"Asks Excel to calculate everything when it opens the file."
function calculate_on_open!(b)
    s = b.parts[b.main]
    t = find_tag(s, "calcPr")
    if t !== nothing
        d = attributes(t)
        d["fullCalcOnLoad"] = "1"
        name = match(r"^<[\w:]+", s[t.start:t.stop]).match
        b.parts[b.main] = string(s[1:prevind(s, t.start)], name, attribute_text(d), "/>", s[closing_tag(s, t).stop+1:end])
    else
        # The order of the elements matters: it goes after the last of these.
        ts = filter(!isnothing, [find_tag(s, n) for n in ("sheets", "functionGroups", "externalReferences", "definedNames")])
        prefix = match(r"^<((?:\w+:)?)", s[ts[1].start:ts[1].stop])[1]
        i = maximum(closing_tag(s, t).stop for t in ts)
        b.parts[b.main] = string(s[1:i], "<$(prefix)calcPr fullCalcOnLoad=\"1\"/>", s[i+1:end])
    end
end

function save_book(b::XlsxBook)
    b.edited || return
    any([forget_results!(s) for s in b.sheets]) && calculate_on_open!(b)
    for s in b.sheets
        s.edited && (b.parts[s.part] = sheet_xml(s))
    end
    # The order in which Excel calculated the formulas; it makes it again.
    chain = part_of(b, "calcChain")
    if chain !== nothing
        filter!(e -> e.name != chain, b.entries)
        delete!(b.parts, chain)
        remove_elements!(b, "[Content_Types].xml", "Override", "/$chain")
        remove_elements!(b, relations_name(b.main), "Relationship", "/calcChain")
        filter!(p -> p.second[1] != "calcChain", b.relations)
    end
    for (i, e) in enumerate(b.entries)
        haskey(b.parts, e.name) || continue
        # What is the same as before stays compressed as it was.
        data = b.parts[e.name]
        crc32(codeunits(data)) == e.crc || (b.entries[i] = ZipEntry(e.name, codeunits(data)))
    end
    write_file(b, zip_bytes(b.entries))
end
