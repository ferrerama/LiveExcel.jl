# ExcelVivo.jl

Maneja un Excel abierto desde Julia, con la misma sintaxis que VBA.
Julia calcula y Excel muestra los resultados.

Habla con Excel directamente por COM, con `ccall`: no usa Python ni PowerShell.
Solo funciona en Windows, con Excel instalado.

## Uso

```julia
using ExcelVivo, DataFrames

xl = excel()                    # el Excel abierto; excel(nuevo=true) abre otro, oculto
h  = xl.ActiveSheet

h.Range("A1").Value = 3.5
h.Range("A1").Font.Bold = true
h.Range("D1").Formula = "=SUM(A1:B3)"
h.Range("A1").Offset(1, 0).Value
```

Leer y escribir datos completos:

```julia
poner(h.Range("A1"), df)        # DataFrame, matriz o vector (como columna)
df = DataFrame(tabla(h.Range("A1")))    # la tabla que rodea a A1
m  = h.Range("A2:C100").Value   # una matriz
```

Las constantes y los argumentos con nombre son los de VBA:

```julia
h.Cells(h.Rows.Count, 1).End(constante(:xlUp)).Row
h.Range("A1:B3").Sort(Key1=h.Range("A1"), Order1=constante(:xlDescending))
```

## Diferencias con VBA

- Los métodos siempre llevan paréntesis: `wb.Save()`.
- `r.Address` ya regresa el texto; con argumentos es `pedir(r, :Address, false, false)`.
- Una celda vacía es `missing`, una fecha es `DateTime` y un error es `ErrorExcel` (`#N/A`).
- `NaN` e `Inf` no existen en Excel: quedan como `#NUM!`.
- Excel no avisa a Julia de los cambios (sin eventos): se ven al volver a leer.

Es mucho más rápido pasar una matriz de una vez que ir celda por celda.

## Pruebas

`test/runtests.jl` abre un Excel propio y lo cierra al terminar.
La prueba de Excel ocupado se salta si ya hay otro Excel abierto.
