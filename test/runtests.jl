# Usa un Excel propio, aparte del que esté abierto, y lo cierra al terminar.
using ExcelVivo, DataFrames, Dates, Test

ExcelVivo.iniciar_com()
otro_abierto = ExcelVivo.buscar(C_NULL, "XLMAIN") != C_NULL
xl = excel(nuevo=true)
try
    xl.DisplayAlerts = false
    wb = xl.Workbooks.Add()
    h = wb.Worksheets(1)
    @testset "ExcelVivo" begin
        @testset "valores" begin
            c = h.Range("A1")
            for v in (3.5, "ñandú €😀", true, false, DateTime(2026, 12, 22, 10, 30), 1e12, -7)
                c.Clear(); c.Value = v
                @test c.Value == v
            end
            c.Clear(); @test c.Value === missing
            c.Value = Date(2026, 12, 22); @test c.Value == DateTime(2026, 12, 22)
            c.Clear(); c.Formula = "=NA()"; @test c.Value == ErrorExcel(2042); @test string(c.Value) == "#N/A"
            c.Value = NaN; @test c.Value == ErrorExcel(2036)
            c.Clear(); c.NumberFormat = "\$#,##0.00"; c.Value = 12.5; @test c.Value == 12.5
            c.Clear()
        end
        @testset "matrices" begin
            m = [1.0 2 3; 4 5 6]
            h.Range("B2:D3").Value = m
            @test h.Range("B2:D3").Value == m
            @test h.Range("B2:D3").Value isa Matrix{Float64}
            @test h.Range("D2").Value == 3 && h.Range("B3").Value == 4
            x = Any["Total" 1; missing Date(2026, 1, 2); true "fin"]
            h.Range("F1").Resize(3, 2).Value = x
            y = h.Range("F1:G3").Value
            @test isequal(y, Any["Total" 1.0; missing DateTime(2026, 1, 2); true "fin"])
            h.Range("I1:I3").Value = [10, 20, 30]
            @test h.Range("I1:I3").Value == [10.0 20 30]'
        end
        @testset "como VBA" begin
            r = h.Range("B2")
            @test r.Offset(1, 0).Value == 4
            @test r.Offset(1, 2).Address == "\$D\$3"
            @test h.Cells(3, 4).Value == 6
            h.Cells(5, 2).Value = 9; @test h.Range("B5").Value == 9
            h.Cells[6, 2] = 8; @test h.Range("B6").Value == 8
            r.Font.Bold = true; @test r.Font.Bold === true
            r.Interior.Color = 255; @test r.Interior.Color == 255
            h.Range("K1").Formula = "=SUM(B2:D3)"; @test h.Range("K1").Value == 21
            @test xl.WorksheetFunction.Max(h.Range("B2:D3")) == 6
            @test h.Cells(h.Rows.Count, 9).End(xlUp).Row == 3
            h.Name = "Datos"; @test wb.Worksheets("Datos").Name == "Datos"
            wb.Worksheets.Add(After=wb.Worksheets(1)).Name = "Otra"
            @test [s.Name for s in wb.Worksheets][1:2] == ["Datos", "Otra"]
            h.Range("I1:I3").Sort(Key1=h.Range("I1"), Order1=xlDescending)
            @test h.Range("I1:I3").Value == [30.0 20 10]'
            g = h.ChartObjects().Add(300, 10, 250, 150).Chart
            g.ChartType = xlLine; g.SetSourceData(h.Range("I1:I3"))
            @test h.ChartObjects().Count == 1
            @test :Value in propertynames(r)
        end
        @testset "aún más como VBA" begin
            r = h.Range("B2:D4")
            @test r.Address(false, false) == "B2:D4" && r.Address(RowAbsolute=false) == "\$B2:\$D4"
            s::String = r.Address
            @test s == "\$B\$2:\$D\$4" == "$(r.Address)" && length(r.Address) == 9
            @test r.Address in Set([s]) && h.Range(r.Address).Count == 9
            @test xlUp === -4162 && constante(:xlUp) === xlUp
            @test_throws ErrorException constante(:xlNoExiste)
            @test_throws ErrorException constante(:excel)
            r.Interior.Color = rgbRed; @test r.Interior.Color == 255
            @test pedir(xl, :International, xlDecimalSeparator) isa String
            # Sin paréntesis no se ejecuta, y avisa. Antes se deja acabar la revisión anterior.
            c = h.Range("Q1"); c.Value = 1; sleep(2.2)
            @test_logs (:warn, r"ClearContents no se ejecutó") (c.ClearContents; sleep(2.2))
            @test c.Value == 1
            @test_logs (c.ClearContents(); c.Font; h.Range; sleep(2.2))
            @test c.Value === missing
            @test isempty(ExcelVivo.ESPERANDO)
        end
        @testset "errores" begin
            @test_throws ErrorCOM h.Range("esto no es")
            @test_throws ErrorException h.Rango
            @test_throws ErrorException (h.Range("A1").Value = 1 + 2im)
            @test_throws ErrorException (h.Range("A1").Row = 3)
        end
        @testset "guardar" begin
            mktempdir() do d
                f = joinpath(d, "salida.xlsx")
                wb.SaveCopyAs(f)
                @test isfile(f)
                g = joinpath(d, "nuevo.xlsx")
                a = libro(g; xl); @test isfile(g)               # lo crea
                a.Worksheets(1).Range("A1").Value = 5
                n = xl.Workbooks.Count
                @test libro(g; xl).Worksheets(1).Range("A1").Value == 5 && xl.Workbooks.Count == n
                a.Close(true)
                b = libro(g; xl)                                # lo abre
                @test b.Worksheets(1).Range("A1").Value == 5
                b.Close(false)
            end
        end
        @testset "tablas" begin
            t = wb.Worksheets("Otra")
            df = DataFrame(fecha=[Date(2026, 1, 31), Date(2026, 2, 28)], ventas=[10.5, missing],
                zona=["Norte", "Sur"])
            r = poner(t.Range("B2"), df)
            @test pedir(r, :Address, false, false) == "B2:D4"
            v = DataFrame(tabla(t.Range("C3")))
            @test names(v) == names(df)
            @test Date.(v.fecha) == df.fecha && isequal(v.ventas, df.ventas) && v.zona == df.zona
            @test pedir(poner(t.Range("H1"), df; encabezado=false), :Address, false, false) == "H1:J2"
            @test poner(t.Range("L1"), [1, 2, 3]).Value == [1.0 2 3]'
            @test poner(t.Range("N1"), [(a=1, b=2)]).Value == ["a" "b"; 1.0 2.0]
            @test_throws ErrorException poner(t.Range("P1"), 1 + 2im)
            t.Range("R1:S1").Value = ["x" "x"]; t.Range("R2:S2").Value = [1 2]
            @test_throws ErrorException tabla(t.Range("R1:S2"))
        end
        @testset "eventos" begin
            espera(f) = (t = time(); while !f() && time() - t < 5; sleep(0.01); end; f())
            e = wb.Worksheets.Add(); r = e.Range("B1:B3"); d = e.Range("D1")
            veces = Ref(0)
            v = al_cambiar(x -> (veces[] += 1; d.Value = sum(skipmissing(x))), r)
            e.Range("B2").Value = 5
            @test espera(() -> d.Value === 5.0)
            n = veces[]; e.Range("A9").Value = 1; sleep(0.3)
            @test veces[] == n                          # otra celda no avisa
            e.Range("B3").Formula = "=A9*2"; e.Range("A9").Value = 10
            @test espera(() -> d.Value === 25.0)        # por fórmula
            for i in 1:1000                             # sin bloqueo con el recolector
                e.Range("B1").Value = i
                i % 50 == 0 && (GC.gc(false); yield())
            end
            @test espera(() -> d.Value === 1025.0)
            v2 = al_cambiar(identity, r)
            @test !isopen(v) && isopen(v2)              # el mismo rango: reemplaza
            close(v2); @test !isopen(v2)
            v3 = al_cambiar(identity, r); e.Delete()
            @test espera(() -> !isopen(v3))             # se borró la hoja
            wait(v3); @test isempty(ExcelVivo.VIGILANTES)
        end
        @testset "sin ciclos" begin
            e = wb.Worksheets.Add(); a = e.Range("A1"); b = e.Range("B1"); c = e.Range("C1:C2")
            espera(f) = (t = time(); while !f() && time() - t < 5; sleep(0.01); end; f())
            quieto(n) = (sleep(0.6); n[])
            # Escribe en su propio rango un valor distinto cada vez.
            n = Ref(0); v = al_cambiar(x -> (n[] += 1; a.Value = x + 1), a)
            a.Value = 10; @test espera(() -> a.Value === 11.0); @test quieto(n) == 1
            a.Value = 20; @test espera(() -> a.Value === 21.0); @test quieto(n) == 2
            e.Range("Z1").Value = 1; @test quieto(n) == 2
            a.Value = 11; @test espera(() -> a.Value === 12.0); @test quieto(n) == 3
            close(v)
            # Ciclo por una fórmula: C2 depende de D1, y la función escribe D1.
            e.Range("C2").Formula = "=D1+1"
            m = Ref(0); v = al_cambiar(x -> (m[] += 1; e.Range("D1").Value = sum(skipmissing(x))), c)
            e.Range("C1").Value = 5; @test espera(() -> m[] == 1); @test quieto(m) == 1
            close(v)
            # Alguien escribe mientras la función trabaja: ese cambio no se pierde.
            vistos = []; v = al_cambiar(b) do x
                push!(vistos, x); b.Value = x * 100; sleep(0.5)
            end
            b.Value = 1; espera(() -> b.Value === 100.0); b.Value = 2
            @test espera(() -> b.Value === 200.0); sleep(0.8)
            @test vistos == [1.0, 2.0]
            # Si la función falla después de escribir, tampoco se repite.
            close(v); k = Ref(0)
            @test_logs (:error,) match_mode = :any begin
                v = al_cambiar(x -> (k[] += 1; b.Value = x + 1; error("a propósito")), b)
                b.Value = 7; espera(() -> k[] == 1); sleep(0.6)
            end
            @test k[] == 1 && b.Value == 8
            close(v)
        end
        @testset "memoria" begin
            for _ in 1:3000; h.Range("A1").Font; end
            GC.gc(); GC.gc(); @test h.Range("B2").Value == 1
        end
        @testset "buscar por ventana" begin
            xl.Visible = true
            y = ExcelVivo.desde_ventana(Ptr{Cvoid}(xl.Hwnd))
            @test y !== nothing && y.Hwnd == xl.Hwnd
        end
        # Con otro Excel abierto, excel() podría engancharse a ese: no se prueba.
        otro_abierto || @testset "abierto y ocupado" begin
            @test excel().Hwnd == xl.Hwnd
            w = ExcelVivo.buscar(ExcelVivo.buscar(Ptr{Cvoid}(xl.Hwnd), "XLDESK"), "EXCEL7")
            tecla(k) = ccall((:PostMessageW, "user32"), stdcall, Int32,
                (Ptr{Cvoid}, UInt32, UInt, Int), w, 0x100, k, 0)
            h.Activate(); c = h.Range("M1")
            tecla(0x71); sleep(0.7)                     # F2: entra a editar la celda
            ExcelVivo.ESPERA[] = 0.5
            @test_throws ErrorCOM c.Value = 5
            ExcelVivo.ESPERA[] = 10.0
            @async (sleep(1); tecla(0x1B))              # Esc
            c.Value = 7
            @test c.Value == 7
        end
    end
    wb.Close(false)
finally
    xl.Quit()
end
