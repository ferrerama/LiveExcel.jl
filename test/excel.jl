# Needs Excel. Uses its own, apart from any already open, and closes it at the end.
using LiveExcel, DataFrames, Dates, Test

LiveExcel.init_com()
other_open = LiveExcel.find_window(C_NULL, "XLMAIN") != C_NULL
xl = excel(new=true)
try
    xl.DisplayAlerts = false
    wb = xl.Workbooks.Add()
    h = wb.Worksheets(1)
    @testset "Excel" begin
        @testset "values" begin
            c = h.Range("A1")
            for v in (3.5, "ñandú €😀", true, false, DateTime(2026, 12, 22, 10, 30), 1e12, -7)
                c.Clear(); c.Value = v
                @test c.Value == v
            end
            c.Clear(); @test c.Value === missing
            c.Value = Date(2026, 12, 22); @test c.Value == DateTime(2026, 12, 22)
            c.Clear(); c.Formula = "=NA()"; @test c.Value == ExcelError(2042); @test string(c.Value) == "#N/A"
            c.Value = NaN; @test c.Value == ExcelError(2036)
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
        @testset "like VBA" begin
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
            h.Name = "Data"; @test wb.Worksheets("Data").Name == "Data"
            wb.Worksheets.Add(After=wb.Worksheets(1)).Name = "Other"
            @test [s.Name for s in wb.Worksheets][1:2] == ["Data", "Other"]
            h.Range("I1:I3").Sort(Key1=h.Range("I1"), Order1=xlDescending)
            @test h.Range("I1:I3").Value == [30.0 20 10]'
            g = h.ChartObjects().Add(300, 10, 250, 150).Chart
            g.ChartType = xlLine; g.SetSourceData(h.Range("I1:I3"))
            @test h.ChartObjects().Count == 1
            @test :Value in propertynames(r)
        end
        @testset "even more like VBA" begin
            r = h.Range("B2:D4")
            @test r.Address(false, false) == "B2:D4" && r.Address(RowAbsolute=false) == "\$B2:\$D4"
            s::String = r.Address
            @test s == "\$B\$2:\$D\$4" == "$(r.Address)" && length(r.Address) == 9
            @test r.Address in Set([s]) && h.Range(r.Address).Count == 9
            @test xlUp === -4162 && constant(:xlUp) === xlUp
            @test_throws ErrorException constant(:xlNoSuchThing)
            @test_throws ErrorException constant(:excel)
            r.Interior.Color = rgbRed; @test r.Interior.Color == 255
            @test getprop(xl, :International, xlDecimalSeparator) isa String
            # Without parentheses it does not run, and warns. First let the previous check finish.
            c = h.Range("Q1"); c.Value = 1; sleep(2.2)
            @test_logs (:warn, r"ClearContents did not run") (c.ClearContents; sleep(2.2))
            @test c.Value == 1
            @test_logs (c.ClearContents(); c.Font; h.Range; sleep(2.2))
            @test c.Value === missing
            @test isempty(LiveExcel.UNCALLED)
        end
        @testset "more of the object model" begin
            s = wb.Worksheets.Add(); s.Name = "Model"
            s.Range("A1").Formula = "=IF(1>0,2.5,3)"            # formulas are always in English
            @test s.Range("A1").Value == 2.5 && s.Range("A1").HasFormula === true
            u = xl.Union(s.Range("B1"), s.Range("D1:D3")); u.Value = 1
            @test u.Areas.Count == 2 && xl.WorksheetFunction.Sum(u) == 4
s.Range("N1,P1:P3").Value = 2; @test xl.WorksheetFunction.Sum(s.Range("N1,P1:P3")) == 8
q = wb.Worksheets.Add(); q.Name = "a,b"; q.Range("A1").Value = 7
@test xl.Range("'a,b'!A1").Value == 7               # a comma in the name of the sheet
@test xl.Range("'a,b'!A1,'a,b'!C1").Areas.Count == 2; q.Delete()
@test [c.Address(false, false) for c in s.Range("D1:D3")] == ["D1", "D2", "D3"]
            s.Range("F1").Value = [Date(2026, 1, 31), Date(2026, 2, 28)][1]
            @test s.Range("F1").Value == DateTime(2026, 1, 31)
            s.Range("F2").Value = "31.5"; @test s.Range("F2").Value == 31.5     # as if typed
            s.Range("G1:G4").Value = [3, 1, 4, 1]
            s.Range("G1:G4").Sort(s.Range("G1"), xlAscending, omitted, omitted, omitted, omitted, omitted, xlNo)
            @test vec(s.Range("G1:G4").Value) == [1, 1, 3, 4]
            s.Range("G1:G4").Replace(What=1, Replacement=9, LookAt=xlWhole)
            @test vec(s.Range("G1:G4").Value) == [9, 9, 3, 4]
            s.Rows(1).Insert(); @test s.Range("G2").Value == 9
            s.Range("A1").AddComment("note"); @test s.Range("A1").Comment.Text() == "note"
            s.Range("H1").Value = "tilde ñ 😀"; @test s.Range("H1").Characters(1, 5).Text == "tilde"
            @test s.Range("A9").Value === missing && s.Range("A1:B2").Find("nothing") === nothing
            m = rand(2000, 20); s.Range("J1").Resize(2000, 20).Value = m
            @test s.Range("J1").Resize(2000, 20).Value == m
            s.Protect("x"); @test_throws COMError s.Range("A1").Value = 1; s.Unprotect("x")
            s.Range("A1").Value = 1; @test s.Range("A1").Value == 1
            s.Delete()
        end
        @testset "errors" begin
            @test_throws COMError h.Range("not a range")
            @test_throws ErrorException h.Rnge
            @test_throws ErrorException (h.Range("A1").Value = 1 + 2im)
            @test_throws ErrorException (h.Range("A1").Row = 3)
        end
        @testset "saving" begin
            mktempdir() do d
                f = joinpath(d, "out_ptr.xlsx")
                wb.SaveCopyAs(f)
                @test isfile(f)
                g = joinpath(d, "new.xlsx")
                a = workbook(g; xl); @test isfile(g)               # creates it
                a.Worksheets(1).Range("A1").Value = 5
                n = xl.Workbooks.Count
                @test workbook(g; xl).Worksheets(1).Range("A1").Value == 5 && xl.Workbooks.Count == n
                a.Close(true)
                b = workbook(g; xl)                                # opens it
                @test b.Worksheets(1).Range("A1").Value == 5
                b.Close(false)
            end
        end
        @testset "closed files" begin
            mktempdir() do d
                f = joinpath(d, "closed.xlsx")
                @test workbook(b -> (b.Worksheets(1).Range("A1").Value = 5; "done"), f) == "done"
                workbook(b -> b.Worksheets(1).Range("A2").Formula = "=A1*2", f)
                @test workbook(b -> b.Worksheets(1).Range("A2").Value, f) == 10
                before = read(f)
                @test_throws "on purpose" workbook(f) do b
                    b.Worksheets(1).Range("A1").Value = 6
                    error("on purpose")
                end
                @test read(f) == before                             # a failure saves nothing
                @test_throws "on purpose" workbook(b -> error("on purpose"), joinpath(d, "no.xlsx"))
                @test !isfile(joinpath(d, "no.xlsx"))
                chmod(f, 0o444)
                @test_throws "read-only" workbook(b -> 1, f)
                chmod(f, 0o666)

                c = joinpath(d, "data.csv")
                write(c, "código,n\nñandú €,1\n")                  # UTF-8 without mark
                before = read(c)
                @test workbook(b -> b.Worksheets(1).Range("A2").Value, c) == "ñandú €"
                @test read(c) == before                             # only read: not touched
                workbook(b -> b.Worksheets(1).Range("B2").Value = 2.5, c)
                @test read(c, String) == "código,n\nñandú €,2.5\n"
                workbook(b -> b.Worksheets(1).Range("B2").Value = 3, c)
                @test read(c, String) == "código,n\nñandú €,3\n"
                g = joinpath(d, "new.csv")
                workbook(b -> put(b.Worksheets(1).Range("A1"), ["ñ" 1; "b" 2]), g)
                @test read(g, String) == "\ufeffñ,1\r\nb,2\r\n"
            end
        end
        @testset "files edited without Excel" begin
            mktempdir() do d
                f = joinpath(d, "full.xlsx")
                a = xl.Workbooks.Add(); s = a.Worksheets(1); s.Name = "Año & más"
                put(s.Range("A1"), DataFrame(name=["a", "ñ €", "c"], n=[1.5, 2, 3], day=fill(Date(2026, 3, 4), 3)))
                s.Range("D2:D4").Formula = "=B2*2"                  # a shared formula
                s.Range("D5").Formula = "=SUM(D2:D4)"
                s.Range("A1").Font.Bold = true; s.Range("B2").Interior.Color = rgbRed
                s.Range("B2").NumberFormat = "0.00"; s.Columns(8).Font.Italic = true
                s.Range("A2").Characters(1, 1).Font.Color = rgbRed
                g = s.ChartObjects().Add(300, 10, 250, 150).Chart; g.SetSourceData(s.Range("B1:B4"))
                s.Range("F1:F3").Value = ["k", 1, 2]
                s.ListObjects.Add(xlSrcRange, s.Range("F1:F3"), omitted, xlYes)
                s.Range("H1:H2").FormulaArray = "=B2:B3*2"
                a.Names.Add(Name="rate", RefersTo="=0.5")
                a.Worksheets.Add(After=s).Range("A1").Formula = "='Año & más'!D5*rate"
                a.SaveAs(f; FileFormat=xlOpenXMLWorkbook); a.Close(false)

                before = read(f)
                workbook(f; use_excel=false) do b
                    w = b.Worksheets("Año & más")
                    @test w.Range("A2:D2").Value == ["a" 1.5 DateTime(2026, 3, 4) 3.0]
                    @test w.Range("A3").Value == "ñ €" && w.Range("D5").Value == 13 && w.Range("H1").Value == 3
                    @test w.Range("D4").Formula == "=B4*2" && b.Worksheets(2).Range("A1").Value == 6.5
                end
                @test read(f) == before
                workbook(f; use_excel=false) do b
                    w = b.Worksheets(1)
                    w.Range("B2").Value = 10
                    w.Range("D2").Value = 7                         # where the shared formula was
                    w.Range("A8").Value = "nuevo"; w.Range("B8").Value = Date(2026, 12, 31)
                    w.Range("H9").Value = 1
                    w.Range("J1").Formula = "=IFS(B2>5,\"yes\",TRUE,\"no\")"
                    @test_throws "table" w.Range("F1").Value = "z"
                    @test_throws "array" w.Range("H2").Value = 1
                end
                # Excel opens it without repairing it, calculates it, and everything is still there.
                a = xl.Workbooks.Open(f); s = a.Worksheets(1)
                @test vec(s.Range("D2:D5").Value) == [7, 4, 6, 17] && s.Range("D3").Formula == "=B3*2"
                @test a.Worksheets(2).Range("A1").Value == 8.5 && s.Range("J1").Value == "yes"
                @test vec(s.Range("H1:H2").Value) == [20, 4]
                @test s.Range("B2").Value == 10 && s.Range("B2").Interior.Color == rgbRed && s.Range("B2").Text == "10.00"
                @test s.Range("A8").Value == "nuevo" && s.Range("B8").Value == DateTime(2026, 12, 31)
                @test s.Range("A1").Font.Bold === true && s.Range("H9").Font.Italic === true
                @test s.Range("A2").Characters(1, 1).Font.Color == rgbRed
                @test s.ChartObjects().Count == 1 && s.ListObjects.Count == 1
                a.Close(false)

                n = joinpath(d, "new.xlsx")
                workbook(n; use_excel=false) do b
                    w = b.Worksheets(1)
                    w.Range("A1:A3").Value = Any[1, "00123", " x\n& <"]
                    w.Range("A4").Formula = "=A1+1"; w.Range("A5").Value = Date(2026, 1, 2); w.Range("A6").Value = NaN
                    w.Range("A7").Value = Time(6)
                end
                a = xl.Workbooks.Open(n)
                @test vec(a.Worksheets(1).Range("A1:A6").Value) == [1, "00123", " x\n& <", 2, DateTime(2026, 1, 2), ExcelError(2036)]
                @test a.Worksheets(1).Range("A7").Value2 == 0.25
                a.Close(false)
                m = joinpath(d, "new.xlsm")
                workbook(b -> b.Worksheets(1).Range("A1").Value = 1, m; use_excel=false)
                a = xl.Workbooks.Open(m); @test a.Worksheets(1).Range("A1").Value == 1
                @test_throws "open in another program" workbook(b -> b.Worksheets(1).Range("A1").Value = 2, m; use_excel=false)
                a.Close(false)
            end
        end
        @testset "tables" begin
            t = wb.Worksheets("Other")
            df = DataFrame(date=[Date(2026, 1, 31), Date(2026, 2, 28)], sales=[10.5, missing],
                region=["Norte", "Sur"])
            r = put(t.Range("B2"), df)
            @test getprop(r, :Address, false, false) == "B2:D4"
            v = DataFrame(table(t.Range("C3")))
            @test names(v) == names(df)
            @test Date.(v.date) == df.date && isequal(v.sales, df.sales) && v.region == df.region
            @test getprop(put(t.Range("H1"), df; header=false), :Address, false, false) == "H1:J2"
            @test put(t.Range("L1"), [1, 2, 3]).Value == [1.0 2 3]'
            @test put(t.Range("N1"), [(a=1, b=2)]).Value == ["a" "b"; 1.0 2.0]
            @test_throws ErrorException put(t.Range("P1"), 1 + 2im)
            t.Range("R1:S1").Value = ["x" "x"]; t.Range("R2:S2").Value = [1 2]
            @test_throws ErrorException table(t.Range("R1:S2"))
        end
        @testset "events" begin
            wait_until(f) = (t = time(); while !f() && time() - t < 5; sleep(0.01); end; f())
            e = wb.Worksheets.Add(); r = e.Range("B1:B3"); d = e.Range("D1")
            calls = Ref(0)
            v = on_change(x -> (calls[] += 1; d.Value = sum(skipmissing(x))), r)
            e.Range("B2").Value = 5
            @test wait_until(() -> d.Value === 5.0)
            n = calls[]; e.Range("A9").Value = 1; sleep(0.3)
            @test calls[] == n                          # another cell does not notify
            e.Range("B3").Formula = "=A9*2"; e.Range("A9").Value = 10
            @test wait_until(() -> d.Value === 25.0)        # through a formula
            for i in 1:1000                             # no deadlock with the garbage collector
                e.Range("B1").Value = i
                i % 50 == 0 && (GC.gc(false); yield())
            end
            @test wait_until(() -> d.Value === 1025.0)
            v2 = on_change(identity, r)
            @test !isopen(v) && isopen(v2)              # same range: replaces
            close(v2); @test !isopen(v2)
            v3 = on_change(identity, r); e.Delete()
            @test wait_until(() -> !isopen(v3))             # the sheet was deleted
            wait(v3); @test isempty(LiveExcel.WATCHERS)
        end
        @testset "no loops" begin
            e = wb.Worksheets.Add(); a = e.Range("A1"); b = e.Range("B1"); c = e.Range("C1:C2")
            wait_until(f) = (t = time(); while !f() && time() - t < 5; sleep(0.01); end; f())
            settled(n) = (sleep(0.6); n[])
            # Writes a different value to its own range every time.
            n = Ref(0); v = on_change(x -> (n[] += 1; a.Value = x + 1), a)
            a.Value = 10; @test wait_until(() -> a.Value === 11.0); @test settled(n) == 1
            a.Value = 20; @test wait_until(() -> a.Value === 21.0); @test settled(n) == 2
            e.Range("Z1").Value = 1; @test settled(n) == 2
            a.Value = 11; @test wait_until(() -> a.Value === 12.0); @test settled(n) == 3
            close(v)
            # Loop through a formula: C2 depends on D1, and the function writes D1.
            e.Range("C2").Formula = "=D1+1"
            m = Ref(0); v = on_change(x -> (m[] += 1; e.Range("D1").Value = sum(skipmissing(x))), c)
            e.Range("C1").Value = 5; @test wait_until(() -> m[] == 1); @test settled(m) == 1
            close(v)
            # Someone writes while the function works: that change is not lost.
            seen = []; v = on_change(b) do x
                push!(seen, x); b.Value = x * 100; sleep(0.5)
            end
            b.Value = 1; wait_until(() -> b.Value === 100.0); b.Value = 2
            @test wait_until(() -> b.Value === 200.0); sleep(0.8)
            @test seen == [1.0, 2.0]
            # If the function fails after writing, it is not repeated either.
            close(v); k = Ref(0)
            @test_logs (:error,) match_mode = :any begin
                v = on_change(x -> (k[] += 1; b.Value = x + 1; error("on purpose")), b)
                b.Value = 7; wait_until(() -> k[] == 1); sleep(0.6)
            end
            @test k[] == 1 && b.Value == 8
            close(v)
        end
        @testset "what the user types is not overwritten" begin
            e = wb.Worksheets.Add(); b = e.Range("B1:B2"); one = e.Range("B1")
            settle(f) = (t = time(); while !f() && time() - t < 5; sleep(0.02); end; sleep(0.5); f())
            # Someone changes the range while the function works, before it writes there.
            seen, ends = [], Ref(0)
            v = on_change(b) do x
                push!(seen, x[1]); sleep(0.6)
                put(one, [x[1] * 100, 0]); e.Range("D1").Value = x[1]; ends[] += 1
            end
            one.Value = 1; sleep(0.3); one.Value = 2
            @test settle(() -> one.Value === 200.0)
            @test seen == [1, 2] && ends[] == 1 && e.Range("D1").Value == 2
            # Changes in other cells neither stop it nor are lost, not even if it writes twice.
            empty!(seen); close(v)
            v = on_change(one) do x
                push!(seen, x); one.Value = x + 1; sleep(0.6); one.Value = x + 2
            end
            one.Value = 10; sleep(0.3); e.Range("F1").Value = "typed"
            @test settle(() -> one.Value === 12.0)
            @test seen == [10] && e.Range("F1").Value == "typed"
            # Between its two writes too.
            empty!(seen); one.Value = 20; sleep(0.3); one.Value = 30
            @test settle(() -> one.Value === 32.0) && seen == [20, 30]
            close(v)
        end
        @testset "put only touches its range" begin
            e = wb.Worksheets.Add(); e.Range("A1:F6").Value = fill(9.0, 6, 6)
            put(e.Range("B2"), [1 2; 3 4])
            m = fill(9.0, 6, 6); m[2:3, 2:3] = [1 2; 3 4]
            @test e.Range("A1:F6").Value == m
        end
        @testset "a file created meanwhile" begin
            mktempdir() do d
                f = joinpath(d, "new.xlsx")
                @test_throws "created by another program" workbook(b -> write(f, "mine"), f)
                @test read(f, String) == "mine"
            end
        end
        @testset "memory" begin
            for _ in 1:3000; h.Range("A1").Font; end
            GC.gc(); GC.gc(); @test h.Range("B2").Value == 1
        end
        @testset "find by window" begin
            xl.Visible = true
            y = LiveExcel.from_window(Ptr{Cvoid}(xl.Hwnd))
            @test y !== nothing && y.Hwnd == xl.Hwnd
        end
        # With another Excel open, excel() could attach to that one: not tested.
        other_open || @testset "running and busy" begin
            @test excel().Hwnd == xl.Hwnd
            mktempdir() do d                          # already open: works on it and leaves it open
                a = workbook(joinpath(d, "open.xlsx"); xl)
                workbook(b -> b.Worksheets(1).Range("A1").Value = 5, joinpath(d, "open.xlsx"))
                @test a.Worksheets(1).Range("A1").Value == 5 && a.Saved
                a.Close(false)
            end
            w = LiveExcel.find_window(LiveExcel.find_window(Ptr{Cvoid}(xl.Hwnd), "XLDESK"), "EXCEL7")
            key(k) = ccall((:PostMessageW, "user32"), stdcall, Int32,
                (Ptr{Cvoid}, UInt32, UInt, Int), w, 0x100, k, 0)
            h.Activate(); c = h.Range("M1")
            # Someone is typing in the cell when the function writes on it.
            c.Select(); seen = []
            v = on_change(x -> (push!(seen, x); sleep(1); c.Value = x * 100), c)
            c.Value = 1; sleep(0.4)
            ccall((:PostMessageW, "user32"), stdcall, Int32, (Ptr{Cvoid}, UInt32, UInt, Int), w, 0x102, UInt('7'), 0)
            sleep(1.5); key(0x0d); sleep(3)
            @test seen == [1, 7] && c.Value == 700
            close(v); c.Select()
            key(0x71); sleep(0.7)                     # F2: starts editing the cell
            LiveExcel.BUSY_TIMEOUT[] = 0.5
            @test_throws COMError c.Value = 5
            LiveExcel.BUSY_TIMEOUT[] = 10.0
            @async (sleep(1); key(0x1B))              # Esc
            c.Value = 7
            @test c.Value == 7
        end
    end
    wb.Close(false)
finally
    xl.Quit()
end
