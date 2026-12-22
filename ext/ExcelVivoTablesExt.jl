"Se carga sola con DataFrames, CSV o cualquier paquete que use Tables."
module ExcelVivoTablesExt

using ExcelVivo, Tables

function ExcelVivo.a_matriz(t, encabezado::Bool)
    Tables.istable(t) || error("no sé pasar a Excel un valor de tipo $(typeof(t))")
    cols = Tables.columns(t)
    nombres = Tables.columnnames(cols)
    e = Int(encabezado)
    m = Matrix{Any}(missing, Tables.rowcount(cols) + e, length(nombres))
    for (j, n) in enumerate(nombres)
        encabezado && (m[1, j] = String(n))
        for (i, x) in enumerate(Tables.getcolumn(cols, n))
            m[i+e, j] = x
        end
    end
    m
end

end
