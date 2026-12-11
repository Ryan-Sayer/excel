using ExcelRs;
using Xunit;

namespace ExcelRs.Tests;

// Made-up data only.
public class RoundTripTests
{
    private static Workbook WriteAndOpen(Action<Writer> build, FileFormat format = FileFormat.Xlsx)
    {
        using var w = new Writer();
        build(w);
        return Workbook.Open(w.ToBytes(format));
    }

    [Fact]
    public void EveryKindOfValueComesBack()
    {
        using var book = WriteAndOpen(w =>
        {
            var s = w.AddSheet("Data");
            s.Write(0, 0, 1.5).Write(0, 1, "héllo ✓").Write(0, 2, true).Write(0, 3, new DateTime(2026, 11, 1, 18, 30, 0));
            s.Write(0, 4, CellError.NotAvailable).Write(0, 5, new DateOnly(2024, 2, 29)).Write(0, 6, 42);
        });
        Assert.Equal(new[] { "Data" }, book.SheetNames);
        var d = book.ReadSheet();
        Assert.Equal(1.5, d.GetDouble(0, 0));
        Assert.Equal("héllo ✓", d.GetString(0, 1));
        Assert.True(d.GetBoolean(0, 2));
        Assert.Equal(CellKind.Date, d.GetKind(0, 3));
        Assert.Equal(new DateTime(2026, 11, 1, 18, 30, 0), d.GetDateTime(0, 3));
        Assert.Equal(CellError.NotAvailable, d.GetError(0, 4));
        Assert.Equal(new DateTime(2024, 2, 29), d[0, 5]);
        Assert.Equal(42.0, d["G1"]);
        Assert.Null(d[5, 5]);
        Assert.Equal(CellKind.Empty, d.GetKind(100, 100));
    }

    [Fact]
    public void PositionsAreTheSheetsOwn()
    {
        using var book = WriteAndOpen(w => w.AddSheet("S").Write(2, 2, "C3").Write(4, 3, 7.0));
        var d = book.ReadSheet("S");
        Assert.Equal((2, 2, 4, 3), (d.FirstRow, d.FirstColumn, d.LastRow, d.LastColumn));
        Assert.Equal("C3", d.GetString(2, 2));
        Assert.Equal(7.0, d.GetDouble(4, 3));
        var grid = d.ToArray();
        Assert.Equal(5, grid.GetLength(0));
        Assert.Equal(4, grid.GetLength(1));
        Assert.Equal("C3", grid[2, 2]);
    }

    [Fact]
    public void ManyCellsAndRepeatedTextSurviveBatching()
    {
        const int rows = 50_000;
        using var book = WriteAndOpen(w =>
        {
            var s = w.AddSheet("Big");
            for (int r = 0; r < rows; r++)
            {
                s.Write(r, 0, r);
                s.Write(r, 1, "name " + (r % 100));
                s.Write(r, 2, "unique " + r);
            }
        });
        var d = book.ReadSheet();
        Assert.Equal(rows, d.RowCount);
        Assert.Equal(49_999.0, d.GetDouble(rows - 1, 0));
        Assert.Equal("name 99", d.GetString(rows - 1, 1));
        Assert.Equal("unique 12345", d.GetString(12345, 2));
        // One string per shared text.
        Assert.Same(d.GetString(0, 1), d.GetString(100, 1));

        using var reader = book.ReadRows();
        int seen = 0;
        double sum = 0;
        while (reader.Read())
        {
            Assert.Equal(seen, reader.RowIndex);
            sum += reader.GetDouble(0);
            if (seen == 777) Assert.Equal("unique 777", reader.GetString(2));
            seen++;
        }
        Assert.Equal(rows, seen);
        Assert.Equal((double)rows * (rows - 1) / 2, sum);
    }

    [Fact]
    public void RowReaderSkipsEmptyRowsAndEnumerateRowsFillsThem()
    {
        using var book = WriteAndOpen(w => w.AddSheet("S").Write(0, 0, "a").Write(3, 2, 5.0));
        using (var r = book.ReadRows("S"))
        {
            Assert.True(r.Read());
            Assert.Equal(0, r.RowIndex);
            Assert.Equal(1, r.FieldCount);
            Assert.True(r.Read());
            Assert.Equal(3, r.RowIndex);
            Assert.Equal(3, r.FieldCount);
            Assert.True(r.IsEmpty(0));
            Assert.Equal(5.0, r.GetValue(2));
            Assert.False(r.Read());
        }
        var all = book.EnumerateRows("S").ToList();
        Assert.Equal(4, all.Count);
        Assert.Empty(all[1]);
        Assert.Equal(new object?[] { null, null, 5.0 }, all[3]);
    }

    [Fact]
    public void AreaReadsOnlyThatRectangle()
    {
        using var book = WriteAndOpen(w =>
        {
            var s = w.AddSheet("S");
            for (int r = 0; r < 10; r++)
                for (int c = 0; c < 10; c++)
                    s.Write(r, c, r * 10 + c);
        });
        var d = book.ReadSheet("S", area: "C3:D4");
        Assert.Equal(22.0, d.GetDouble(2, 2));
        Assert.Equal(33.0, d.GetDouble(3, 3));
        Assert.Null(d[0, 0]);
        Assert.Null(d[4, 4]);
    }

    [Fact]
    public void FormulasAndTables()
    {
        using var book = WriteAndOpen(w =>
        {
            var s = w.AddSheet("T");
            s.Write(0, 0, "Item").Write(0, 1, "Qty").Write(0, 2, "Price").Write(0, 3, "Total");
            s.Write(1, 0, "Pen").Write(1, 1, 2).Write(1, 2, 3.5);
            s.Write(2, 0, "Ink").Write(2, 1, 1).Write(2, 2, 10.0);
            s.AddTable("A1:D3", "Sales", new[] { new TableColumn("Item"), new TableColumn("Qty"), new TableColumn("Price"), new TableColumn("Total", "=[@Qty]*[@Price]") });
            s.Formula(4, 1, "=SUM(B2:B3)", result: 3.0);
        });
        var t = Assert.Single(book.Tables());
        Assert.Equal("Sales", t.Name);
        Assert.Equal("A1:D3", t.Area.ToString());
        Assert.Equal(new[] { "Item", "Qty", "Price", "Total" }, t.Columns);
        var table = book.ReadTable("Sales");
        Assert.Equal("Ink", table.GetString(2, 0));
        var withFormulas = book.ReadSheet("T", formulas: true);
        Assert.Equal("=SUM(B2:B3)", withFormulas.GetFormula(4, 1));
        Assert.Equal(3.0, withFormulas.GetDouble(4, 1));
    }

    [Fact]
    public void FormatsMergesAndSheetSettingsSave()
    {
        using var book = WriteAndOpen(w =>
        {
            var bold = w.AddFormat(new FormatOptions { Bold = true, Fill = 0xFFEE00, NumberFormat = "#,##0.00", Border = BorderStyle.Thin, Align = HorizontalAlignment.Center });
            var s = w.AddSheet("F");
            s.Write(0, 0, 1234.5, bold).Merge("A3:C3").FreezePanes(1, 0).SetColumnWidth(0, 20).AutoFilter("A1:C2").SetTabColor(0x1F4E79);
            w.DefineName("Rate", "=F!$A$1");
            w.Title = "Made-up";
        });
        Assert.Equal("A3:C3", Assert.Single(book.MergedCells("F")).ToString());
        Assert.Contains(book.DefinedNames, n => n.Name == "Rate");
    }

    [Theory]
    [InlineData(FileFormat.Xls)]
    [InlineData(FileFormat.Ods)]
    [InlineData(FileFormat.Csv)]
    public void OtherFormatsRoundTrip(FileFormat format)
    {
        using var book = WriteAndOpen(w => w.AddSheet("S").Write(0, 0, "x").Write(1, 1, 2.5), format);
        Assert.Equal(format, book.Format);
        var d = book.ReadSheet();
        Assert.Equal("x", d.GetString(0, 0));
        Assert.Equal(2.5, d.GetDouble(1, 1));
    }

    [Fact]
    public void PasswordsLockAndUnlock()
    {
        using var w = new Writer();
        w.AddSheet("S").Write(0, 0, "secret");
        byte[] locked = w.ToBytes(password: "pa55");
        Assert.Throws<PasswordRequiredException>(() => Workbook.Open(locked));
        Assert.Throws<WrongPasswordException>(() => Workbook.Open(locked, "nope"));
        using var book = Workbook.Open(locked, "pa55");
        Assert.Equal("secret", book.ReadSheet().GetString(0, 0));
    }

    [Fact]
    public void ErrorsBecomeExceptions()
    {
        using var book = WriteAndOpen(w => w.AddSheet("S"));
        Assert.Throws<SheetNotFoundException>(() => book.ReadSheet("Nope"));
        Assert.Throws<SheetNotFoundException>(() => book.ReadSheet(3));
        Assert.ThrowsAny<ExcelException>(() => Workbook.Open(new byte[] { 1, 2, 3 }));
        Assert.Throws<FileNotFoundException>(() => Workbook.Open("does-not-exist.xlsx")).GetType();
        using var w = new Writer();
        w.AddSheet("A");
        Assert.ThrowsAny<Exception>(() => w.AddSheet("A"));
        w.ToBytes();
        Assert.Throws<InvalidOperationException>(() => w.ToBytes());
    }

    [Fact]
    public void EditorSetsCellsAndAppendsToTables()
    {
        byte[] original;
        using (var w = new Writer())
        {
            var s = w.AddSheet("T");
            s.Write(0, 0, "Item").Write(0, 1, "Qty");
            s.Write(1, 0, "Pen").Write(1, 1, 2);
            s.AddTable("A1:B2", "Stock", "Item", "Qty");
            original = w.ToBytes();
        }
        using var e = Editor.Open(original);
        Assert.False(e.HasPassword);
        e.SetCell("T", "D1", "note").SetCell("T", 5, 0, 99.0);
        e.Append("Stock", new Dictionary<string, object?> { ["Item"] = "Ink", ["qty"] = 7 });
        using var book = Workbook.Open(e.ToBytes());
        var d = book.ReadSheet("T");
        Assert.Equal("note", d.GetString(0, 3));
        Assert.Equal(99.0, d.GetDouble(5, 0));
        Assert.Equal("Ink", d.GetString(2, 0));
        Assert.Equal(7.0, d.GetDouble(2, 1));
        Assert.Equal("A1:B3", book.Tables()[0].Area.ToString());
    }

    [Fact]
    public void FilesOnDisk()
    {
        string path = Path.Combine(Path.GetTempPath(), $"excelrs-{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var w = new Writer())
            {
                w.AddSheet("Ünïcode").Write("B2", "ok");
                w.Save(path);
            }
            using var book = Workbook.Open(path);
            Assert.Equal("Ünïcode", book.Sheets[0].Name);
            Assert.Equal("ok", book.ReadSheet(0)["B2"]);
            using var fs = File.OpenRead(path);
            using var again = Workbook.Open(fs);
            Assert.Equal(FileFormat.Xlsx, again.Format);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(1.0, 1900, 1, 1)]
    [InlineData(59.0, 1900, 2, 28)]
    [InlineData(61.0, 1900, 3, 1)]
    [InlineData(46327.0, 2026, 11, 1)]
    public void DatesMatchExcel(double serial, int y, int m, int d)
    {
        Assert.Equal(new DateTime(y, m, d), ExcelDate.FromSerial(serial));
        Assert.Equal(serial, ExcelDate.ToSerial(new DateTime(y, m, d)));
    }

    [Fact]
    public void DataTableTakesHeadingsAndColumnTypes()
    {
        using var book = WriteAndOpen(w =>
        {
            var s = w.AddSheet("S");
            s.WriteRow(0, 0, new object?[] { "Name", "Qty", "When", "Mixed", null });
            s.WriteRow(1, 0, new object?[] { "Pen", 2, new DateTime(2026, 1, 2), "x", true });
            s.WriteRow(2, 0, new object?[] { "Ink", null, new DateTime(2026, 1, 3), 5, false });
        });
        var t = book.ReadSheet().ToDataTable();
        Assert.Equal(new[] { "Name", "Qty", "When", "Mixed", "Column5" }, t.Columns.Cast<System.Data.DataColumn>().Select(c => c.ColumnName));
        Assert.Equal(typeof(double), t.Columns["Qty"]!.DataType);
        Assert.Equal(typeof(DateTime), t.Columns["When"]!.DataType);
        Assert.Equal(typeof(object), t.Columns["Mixed"]!.DataType);
        Assert.Equal(typeof(bool), t.Columns[4].DataType);
        Assert.Equal(2, t.Rows.Count);
        Assert.Equal(DBNull.Value, t.Rows[1]["Qty"]);
        Assert.Equal("Ink", t.Rows[1]["Name"]);
    }

    [Fact]
    public void CellNames()
    {
        Assert.Equal("A1", Cells.Name(0, 0));
        Assert.Equal("AA10", Cells.Name(9, 26));
        Assert.Equal((9, 26), Cells.Parse("$AA$10"));
        Assert.Equal("XFD1048576", Cells.Name(1_048_575, 16_383));
        Assert.Equal("#DIV/0!", CellError.Div0.ToText());
    }
}
