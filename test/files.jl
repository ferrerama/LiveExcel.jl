# Closed files without Excel: must work on any system.
using DataFrames, Dates, Random
using LiveExcel: ZipEntry, content, read_zip, zip_bytes

"Edits a file without Excel, on any computer."
edit(f, path) = workbook(f, path; use_excel=false)

@testset "csv" begin
    mktempdir() do d
        c = joinpath(d, "data.csv")
        # Only what is written changes.
        original = "code,name,big,date\n00123,\"ñandú, €\",1234567890123,2026-03-04\n7,\"say \"\"hi\"\"\",1.50,x\n"
        write(c, original)
        edit(c) do wb
            h = wb.Worksheets(1)
            @test h.Name == "data" && wb.Worksheets.Count == 1
            @test isequal(h.Range("A2:D2").Value, Any["00123" "ñandú, €" 1234567890123.0 DateTime(2026, 3, 4)])
            @test h.Range("B3").Value == "say \"hi\"" && h.Range("C3").Value == 1.5
            @test h.Range("Z9").Value === missing
        end
        @test read(c, String) == original
        edit(wb -> wb.Worksheets(1).Range("D3").Value = "a,b", c)
        @test read(c, String) == replace(original, ",x\n" => ",\"a,b\"\n")
        edit(wb -> wb.Worksheets(1).Range("B5").Value = "007", c)
        @test endswith(read(c, String), "\"a,b\"\n\n,007\n")
        @test_throws "formulas" edit(wb -> wb.Worksheets(1).Range("A1").Formula = "=1", c)
        @test_throws "needs Excel" edit(wb -> wb.Worksheets(1).Range("A1").Font, c)

        # What is written is read the same.
        values = Any["123" 123 true; "=A1" -0.5 missing; "2026-01-02" Date(2026, 1, 2) "l1\nl2"; "" 1e20 "TRUE"]
        n = joinpath(d, "new.csv")
        edit(wb -> put(wb.Worksheets(1).Range("A1"), values), n)
        @test startswith(read(n, String), "\ufeff\"123\",123,TRUE\r\n")
        edit(n) do wb
            x = wb.Worksheets(1).Range("A1:C4").Value
            @test isequal(x, Any["123" 123.0 true; "=A1" -0.5 missing; "2026-01-02" DateTime(2026, 1, 2) "l1\nl2"; missing 1e20 "TRUE"])
        end

        # Semicolons with decimal commas, no final line end, and Windows-1252.
        write(c, vcat(Vector{UInt8}("a;pre"), 0xe7, Vector{UInt8}("o\r\n1;2,5")))
        edit(c) do wb
            h = wb.Worksheets(1)
            @test h.Range("B1").Value == "preço" && h.Range("B2").Value == 2.5
            h.Range("B3").Value = 3.25
            h.Range("A3").Value = "€"
        end
        @test read(c) == vcat(Vector{UInt8}("a;pre"), 0xe7, Vector{UInt8}("o\r\n1;2,5\r\n"), 0x80, Vector{UInt8}(";3,25\r\n"))
        @test_throws "Windows-1252" edit(wb -> wb.Worksheets(1).Range("A1").Value = "😀", c)
        write(c, "a,\"b\n"); @test_throws "never closed" edit(identity, c)
    end
end

@testset "xlsx" begin
    mktempdir() do d
        f = joinpath(d, "new.xlsx")
        df = DataFrame(date=[Date(2026, 1, 31), Date(2026, 2, 28)], sales=[10.5, missing], region=["Norte", "Sur & <Este>"])
        r = edit(f) do wb
            h = wb.Worksheets(1)
            t = put(h.Range("B2"), df)
            @test t.Address(false, false) == "B2:D4" && t.Address == "\$B\$2:\$D\$4"
            h.Range("F1:F3").Value = [1, 2, 3]
            h.Range("G1:G3").Formula = "=F1*\$F\$1"
            h.Range("H1").Value = true
            h.Range("H2").Value = DateTime(2026, 3, 4, 10, 30)
            h.Range("H3").Value = NaN
            h.Range("H4").Value = " _x0041_ \r\n\t"
            h.Cells(5, "H").Value = "00123"
            h.Cells[6, 8] = 1 // 4
            "done"
        end
        @test r == "done"
        edit(f) do wb
            h = wb.Worksheets("sheet1")
            v = DataFrame(table(h.Range("C3")))
            @test Date.(v.date) == df.date && isequal(v.sales, df.sales) && v.region == df.region
            @test h.Range("F1:F3").Value == [1.0; 2; 3;;]
            @test h.Range("G1:G3").Formula == ["=F1*\$F\$1"; "=F2*\$F\$1"; "=F3*\$F\$1";;]
            @test_throws "calculates" h.Range("G1").Value
            @test vec(h.Range("H1:H6").Value) == [true, DateTime(2026, 3, 4, 10, 30), ExcelError(2036), " _x0041_ \r\n\t", "00123", 0.25]
            @test h.UsedRange.Address == "\$B\$1:\$H\$6"
            @test h.Cells(h.Rows.Count, 6).End(xlUp).Row == 3
            @test h.Range("F1").End(xlDown).Row == 3 && h.Range("B2").End(xlToRight).Column == 4
            @test h.Range("F1").Offset(1, 0).Value == 2 && h.Range("F1").Resize(2, 1).Count == 2
            @test [s.Name for s in wb.Worksheets] == ["Sheet1"]
        end

        before = read(f)
        @test_throws "on purpose" edit(wb -> (wb.Worksheets(1).Range("A1").Value = 1; error("on purpose")), f)
        edit(wb -> wb.Worksheets(1).Range("F1").Value, f)
        @test read(f) == before                         # neither a failure nor reading touch it
        edit(wb -> wb.Worksheets(1).Range("F1:F3").ClearContents(), f)
        @test edit(wb -> wb.Worksheets(1).Range("F1").Value, f) === missing

        wrong(g, text) = @test_throws text edit(wb -> g(wb.Worksheets(1).Range("A1")), f)
        wrong(c -> c.Font, "needs Excel")
        wrong(c -> c.Formula = "=SUM(A2;A3)", "commas")
        wrong(c -> c.Formula = "=SUM(A2", "parentheses")
        wrong(c -> c.Formula = "=UNIQUE(A2:A3)", "needs Excel")
        wrong(c -> c.Value = [1 2; 3 4], "2×2")
        wrong(c -> c.Value = 1 + 2im, "cannot write")
        wrong(c -> c.Offset(-1, 0), "outside")
        @test_throws "no sheet" edit(wb -> wb.Worksheets("x"), f)
        @test_throws "needs Excel" edit(identity, joinpath(d, "old.xls"))
        write(f, "not a zip"); @test_throws "not an .xlsx" edit(identity, f)
    end
end

@testset "nothing is overwritten" begin
    mktempdir() do d
        for name in ("a.csv", "a.xlsx")
            f = joinpath(d, name)
            set(cell, x) = edit(wb -> wb.Worksheets(1).Range(cell).Value = x, f)
            set("A1", 1)
            # Another program saves the file while we edit it: what it wrote stays.
            @test_throws "changed by another program" edit(f) do wb
                wb.Worksheets(1).Range("B1").Value = 2
                set("C1", 3)
            end
            @test isequal(edit(wb -> wb.Worksheets(1).Range("A1:C1").Value, f), [1 missing 3])
            # The same if it creates it.
            rm(f)
            @test_throws "changed by another program" edit(f) do wb
                wb.Worksheets(1).Range("A1").Value = 2
                set("A1", 5)
            end
            @test edit(wb -> wb.Worksheets(1).Range("A1").Value, f) == 5
            # Saving halfway is not a change made by others.
            edit(f) do wb
                wb.Worksheets(1).Range("A1").Value = 6; wb.Save()
                wb.Worksheets(1).Range("A2").Value = 7
            end
            @test edit(wb -> wb.Worksheets(1).Range("A1:A2").Value, f) == [6; 7;;]
            # If it cannot be saved, the file stays as it was.
            before = read(f)
            chmod(f, 0o444)
            @test_throws "read-only" set("A1", 8)
            chmod(f, 0o666)
            @test read(f) == before
            @test all(in(("a.csv", "a.xlsx")), readdir(d))     # no temporary files left

            # Many writes of any size: every cell has the last thing written on it, and only that.
            rng, model = MersenneTwister(1), Matrix{Any}(missing, 30, 30)
            rm(f)
            for _ in 1:8
                edit(f) do wb
                    h = wb.Worksheets(1)
                    for _ in 1:15
                        i, j, m, n = rand(rng, 1:24), rand(rng, 1:24), rand(rng, 1:6), rand(rng, 1:6)
                        x = Any[rand(rng, Any[missing, "00$k", "a,\"b\"\n$k", k + 0.5, isodd(k)]) for k in reshape(1:m*n, m, n)]
                        put(h.Cells(i, j), x)
                        model[i:i+m-1, j:j+n-1] = x
                    end
                end
                @test isequal(edit(wb -> wb.Worksheets(1).Range("A1:AD30").Value, f), model)
            end
        end
    end
end

@testset "formulas" begin
    shift(f) = LiveExcel.shift_formula(f, 2, 1)
    @test shift("A1+\$A1+A\$1+\$A\$1") == "B3+\$A3+B\$1+\$A\$1"
    @test shift("SUM(A1:B2)&\"A1\"&'A1 b'!C3&S1!C3") == "SUM(B3:C4)&\"A1\"&'A1 b'!D5&S1!D5"
    @test shift("LOG10(Z9)+T[A1]+rate_A1+A:B+1:2+\$3:3") == "LOG10(AA11)+T[A1]+rate_A1+B:C+3:4+\$3:5"
    @test LiveExcel.shift_formula("A1", -1, 0) == "#REF!"
    @test LiveExcel.check_formula("=xlookup(A1,B:B,C:C)&\"IFS(\"") == "_xlfn.XLOOKUP(A1,B:B,C:C)&\"IFS(\""
end

@testset "zip" begin

    x = [ZipEntry("a.xml", "ñ"^10_000), ZipEntry("empty", "")]
    y = read_zip(zip_bytes(x))
    @test [e.name for e in y] == ["a.xml", "empty"]
    @test content(y[1]) == Vector{UInt8}("ñ"^10_000) && isempty(content(y[2]))
end
