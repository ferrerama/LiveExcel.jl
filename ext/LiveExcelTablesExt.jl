"Loaded automatically with DataFrames, CSV or any package that uses Tables."
module LiveExcelTablesExt

using LiveExcel, Tables

function LiveExcel.to_matrix(t, header::Bool)
    Tables.istable(t) || error("cannot pass a value of type $(typeof(t)) to Excel")
    cols = Tables.columns(t)
    names = Tables.columnnames(cols)
    e = Int(header)
    m = Matrix{Any}(missing, Tables.rowcount(cols) + e, length(names))
    for (j, n) in enumerate(names)
        header && (m[1, j] = String(n))
        for (i, x) in enumerate(Tables.getcolumn(cols, n))
            m[i+e, j] = x
        end
    end
    m
end

end
