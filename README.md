# ExcelVivo.jl

Maneja un Excel abierto desde Julia, con la misma sintaxis que VBA.
Julia calcula y Excel muestra los resultados.

Habla con Excel directamente por COM, con `ccall`: no usa Python ni PowerShell.
Solo funciona en Windows, con Excel instalado. Necesita Julia 1.10 o más nueva.

## Instalación

Con el repo clonado, desde Julia:

```julia
using Pkg
Pkg.develop(path="ruta/a/ExcelVivo.jl")
```

`DataFrames` es opcional: si lo cargas, sus tablas se escriben directamente.

## Uso

```julia
using ExcelVivo, DataFrames

xl = excel()                    # el Excel abierto; si no hay, lo abre
h  = xl.ActiveSheet
# o el libro de un archivo, que se abre o se crea si hace falta:
h  = libro(joinpath(@__DIR__, "ventas.xlsx")).Worksheets(1)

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

Las constantes (`xlUp`, `rgbRed`...) y los argumentos con nombre son los de VBA:

```julia
h.Cells(h.Rows.Count, 1).End(xlUp).Row
h.Range("A1:B3").Sort(Key1=h.Range("A1"), Order1=xlDescending)
h.Range("A1").Interior.Color = rgbRed
h.Range("A1").Address(false, false)     # "A1"
```

| Función | Para qué |
|---|---|
| `excel()` | El Excel abierto, o uno nuevo si no hay; `excel(nuevo=true)` abre otro, oculto |
| `libro(ruta)` | El libro de un archivo: lo usa, lo abre o lo crea |
| `poner(rango, datos)` | Escribe una tabla, matriz o vector desde esa celda |
| `tabla(rango)` | Lee una tabla, con la primera fila como nombres |
| `al_cambiar(f, rango)` | Llama a `f` cuando cambia el rango |
| `pedir(objeto, :Propiedad, ...)` | Una propiedad con argumentos opcionales |
| `constante(:xlUp)` | Una constante a partir de su nombre; en el código basta `xlUp` |
| `omitido` | Un argumento opcional que se salta |

Lo demás son las propiedades y métodos de Excel, con su nombre de siempre.

## Recalcular solo: `al_cambiar`

```julia
v = al_cambiar(h.Range("B1:B5")) do x
    h.Range("D1").Value = sum(skipmissing(x))
end
```

Cada vez que cambia `B1:B5`, a mano o por una fórmula, Excel avisa y Julia corre la función.
Varios cambios muy seguidos pueden llegar juntos, siempre con el último valor.

- Julia debe seguir abierta; un programa que no deja la consola abierta termina con `wait(v)`.
- `close(v)` deja de vigilar. Vigilar de nuevo el mismo rango, en la misma consola,
  reemplaza al anterior. Dos consolas de Julia abiertas vigilan las dos.
- Si la función falla, muestra el error y sigue vigilando.
- Al cerrar el libro o borrar la hoja, deja de vigilar solo.
- La función puede escribir en el rango que vigila: sus propios cambios no la vuelven a llamar,
  tampoco a través de una fórmula. Lo que alguien escriba a mano mientras tanto sí cuenta.
- Dos vigilantes que se escriben el uno al otro sí pueden dar vueltas, como en VBA.

## Diferencias con VBA

- Los métodos siempre llevan paréntesis: `wb.Save()`. Si faltan, no se ejecuta y sale un aviso.
- `.Value` siempre se escribe: Julia no tiene propiedad por omisión al asignar.
- No hay `With`: se guarda el objeto, `f = r.Font`, y se usa `f.Bold = true`.
- Una celda vacía es `missing`, una fecha es `DateTime` y un error es `ErrorExcel` (`#N/A`).
- `NaN` e `Inf` no existen en Excel: quedan como `#NUM!`.
- De los eventos de Excel solo hay avisos de cambio, con `al_cambiar`.

Es mucho más rápido pasar una matriz de una vez que ir celda por celda.

## Al cerrar Excel

Si cierras Excel con la X y la consola de Julia sigue abierta, Excel queda oculto en memoria.
`excel()` y `libro()` lo vuelven a mostrar; al cerrar Julia, termina.

## Pruebas

`test/runtests.jl` abre un Excel propio y lo cierra al terminar.
La prueba de Excel ocupado se salta si ya hay otro Excel abierto.
