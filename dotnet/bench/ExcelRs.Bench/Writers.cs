using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeOpenXml;

namespace ExcelRs.Bench;

/// <summary>
/// One way per library to write the made-up table (a heading row, then the data, dates with a date
/// format) to an .xlsx file, written the way that library's docs suggest for speed.
/// </summary>
public static class Writers
{
    private static readonly Dictionary<string, Action<string, Data>> All = new()
    {
        ["excelrs"] = ExcelRsWrite,
        ["spreadcheetah"] = SpreadCheetahWrite,
        ["largexlsx"] = LargeXlsxWrite,
        ["miniexcel"] = MiniExcelWrite,
        ["openxml-sax"] = OpenXmlSax,
        ["closedxml"] = ClosedXmlWrite,
        ["epplus"] = EpPlusWrite,
        ["npoi-sxssf"] = NpoiWrite,
    };

    public static IEnumerable<string> Names => All.Keys;

    public static void Write(string lib, string path, Data data) =>
        (All.TryGetValue(lib, out var f) ? f : throw new ArgumentException($"no writer {lib}"))(path, data);

    private static void ExcelRsWrite(string path, Data d)
    {
        using var w = new Writer();
        var date = w.AddFormat(new FormatOptions { NumberFormat = "yyyy-mm-dd" });
        var s = w.AddSheet("Data");
        for (int c = 0; c < Data.Columns; c++) s.Write(0, c, Data.Headings[c]);
        for (int r = 0; r < d.Rows; r++)
        {
            int row = r + 1;
            s.Write(row, 0, r + 1);
            s.Write(row, 1, d.Amount[r]);
            s.Write(row, 2, d.Category[r]);
            s.Write(row, 3, d.Description[r]);
            s.Write(row, 4, d.Date[r], date);
            s.Write(row, 5, d.Active[r]);
            s.Write(row, 6, d.Qty[r]);
            s.Write(row, 7, d.Price[r]);
            s.Write(row, 8, d.Region[r]);
            s.Write(row, 9, d.Score[r]);
        }
        w.Save(path);
    }

    private static void SpreadCheetahWrite(string path, Data d) => SpreadCheetahAsync(path, d).GetAwaiter().GetResult();

    private static async Task SpreadCheetahAsync(string path, Data d)
    {
        await using var stream = File.Create(path);
        await using var sheet = await SpreadCheetah.Spreadsheet.CreateNewAsync(stream);
        await sheet.StartWorksheetAsync("Data");
        var dateStyle = sheet.AddStyle(new SpreadCheetah.Styling.Style { Format = SpreadCheetah.Styling.NumberFormat.Custom("yyyy-mm-dd") });
        var cells = new SpreadCheetah.DataCell[Data.Columns];
        for (int c = 0; c < Data.Columns; c++) cells[c] = new SpreadCheetah.DataCell(Data.Headings[c]);
        await sheet.AddRowAsync(cells);
        var styled = new SpreadCheetah.StyledCell[Data.Columns];
        for (int r = 0; r < d.Rows; r++)
        {
            styled[0] = new SpreadCheetah.StyledCell(r + 1, null);
            styled[1] = new SpreadCheetah.StyledCell(d.Amount[r], null);
            styled[2] = new SpreadCheetah.StyledCell(d.Category[r], null);
            styled[3] = new SpreadCheetah.StyledCell(d.Description[r], null);
            styled[4] = new SpreadCheetah.StyledCell(d.Date[r], dateStyle);
            styled[5] = new SpreadCheetah.StyledCell(d.Active[r], null);
            styled[6] = new SpreadCheetah.StyledCell(d.Qty[r], null);
            styled[7] = new SpreadCheetah.StyledCell(d.Price[r], null);
            styled[8] = new SpreadCheetah.StyledCell(d.Region[r], null);
            styled[9] = new SpreadCheetah.StyledCell(d.Score[r], null);
            await sheet.AddRowAsync(styled);
        }
        await sheet.FinishAsync();
    }

    private static void LargeXlsxWrite(string path, Data d)
    {
        using var stream = File.Create(path);
        using var x = new LargeXlsx.XlsxWriter(stream);
        var date = LargeXlsx.XlsxStyle.Default.With(new LargeXlsx.XlsxNumberFormat("yyyy-mm-dd"));
        x.BeginWorksheet("Data").BeginRow();
        foreach (string h in Data.Headings) x.Write(h);
        for (int r = 0; r < d.Rows; r++)
        {
            x.BeginRow()
                .Write(r + 1).Write(d.Amount[r]).Write(d.Category[r]).Write(d.Description[r])
                .Write(d.Date[r], date).Write(d.Active[r]).Write(d.Qty[r]).Write(d.Price[r]).Write(d.Region[r]).Write(d.Score[r]);
        }
    }

    private static void MiniExcelWrite(string path, Data d)
    {
        // MiniExcel writes a heading row from the dictionary keys.
        IEnumerable<Dictionary<string, object>> Rows()
        {
            for (int r = 0; r < d.Rows; r++)
            {
                var row = new Dictionary<string, object>(Data.Columns);
                for (int c = 0; c < Data.Columns; c++) row[Data.Headings[c]] = d.Cell(r, c);
                yield return row;
            }
        }
        if (File.Exists(path)) File.Delete(path);
        MiniExcelLibs.MiniExcel.SaveAs(path, Rows());
    }

    private static void ClosedXmlWrite(string path, Data d)
    {
        using var book = new ClosedXML.Excel.XLWorkbook();
        var ws = book.AddWorksheet("Data");
        for (int c = 0; c < Data.Columns; c++) ws.Cell(1, c + 1).Value = Data.Headings[c];
        for (int r = 0; r < d.Rows; r++)
        {
            int row = r + 2;
            ws.Cell(row, 1).Value = r + 1;
            ws.Cell(row, 2).Value = d.Amount[r];
            ws.Cell(row, 3).Value = d.Category[r];
            ws.Cell(row, 4).Value = d.Description[r];
            ws.Cell(row, 5).Value = d.Date[r];
            ws.Cell(row, 6).Value = d.Active[r];
            ws.Cell(row, 7).Value = d.Qty[r];
            ws.Cell(row, 8).Value = d.Price[r];
            ws.Cell(row, 9).Value = d.Region[r];
            ws.Cell(row, 10).Value = d.Score[r];
        }
        ws.Column(5).Style.NumberFormat.Format = "yyyy-mm-dd";
        book.SaveAs(path);
    }

    private static void EpPlusWrite(string path, Data d)
    {
        using var package = new ExcelPackage();
        var ws = package.Workbook.Worksheets.Add("Data");
        var rows = new List<object[]>(d.Rows + 1) { Data.Headings.Cast<object>().ToArray() };
        for (int r = 0; r < d.Rows; r++)
        {
            var row = new object[Data.Columns];
            for (int c = 0; c < Data.Columns; c++) row[c] = d.Cell(r, c);
            rows.Add(row);
        }
        ws.Cells[1, 1].LoadFromArrays(rows);
        ws.Column(5).Style.Numberformat.Format = "yyyy-mm-dd";
        package.SaveAs(new FileInfo(path));
    }

    private static void NpoiWrite(string path, Data d)
    {
        // SXSSF: NPOI's streaming writer for big sheets.
        var book = new NPOI.XSSF.Streaming.SXSSFWorkbook(100);
        var sheet = book.CreateSheet("Data");
        var dateStyle = book.CreateCellStyle();
        dateStyle.DataFormat = book.CreateDataFormat().GetFormat("yyyy-mm-dd");
        var head = sheet.CreateRow(0);
        for (int c = 0; c < Data.Columns; c++) head.CreateCell(c).SetCellValue(Data.Headings[c]);
        for (int r = 0; r < d.Rows; r++)
        {
            var row = sheet.CreateRow(r + 1);
            row.CreateCell(0).SetCellValue(r + 1);
            row.CreateCell(1).SetCellValue(d.Amount[r]);
            row.CreateCell(2).SetCellValue(d.Category[r]);
            row.CreateCell(3).SetCellValue(d.Description[r]);
            var dc = row.CreateCell(4);
            dc.SetCellValue(d.Date[r]);
            dc.CellStyle = dateStyle;
            row.CreateCell(5).SetCellValue(d.Active[r]);
            row.CreateCell(6).SetCellValue(d.Qty[r]);
            row.CreateCell(7).SetCellValue(d.Price[r]);
            row.CreateCell(8).SetCellValue(d.Region[r]);
            row.CreateCell(9).SetCellValue(d.Score[r]);
        }
        using (var fs = File.Create(path)) book.Write(fs);
        book.Dispose();
    }

    /// <summary>The Open XML SDK's forward-only writer, by hand, with inline strings.</summary>
    private static void OpenXmlSax(string path, Data d)
    {
        using var doc = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook);
        var wbPart = doc.AddWorkbookPart();
        wbPart.Workbook = new DocumentFormat.OpenXml.Spreadsheet.Workbook();
        var stylesPart = wbPart.AddNewPart<WorkbookStylesPart>();
        stylesPart.Stylesheet = new Stylesheet(
            new NumberingFormats(new NumberingFormat { NumberFormatId = 164, FormatCode = "yyyy-mm-dd" }) { Count = 1 },
            new Fonts(new Font()) { Count = 1 },
            new Fills(new Fill(new PatternFill { PatternType = PatternValues.None }), new Fill(new PatternFill { PatternType = PatternValues.Gray125 })) { Count = 2 },
            new Borders(new Border()) { Count = 1 },
            new CellFormats(new CellFormat(), new CellFormat { NumberFormatId = 164, ApplyNumberFormat = true }) { Count = 2 });
        var wsPart = wbPart.AddNewPart<WorksheetPart>();
        using (var w = OpenXmlWriter.Create(wsPart))
        {
            w.WriteStartElement(new DocumentFormat.OpenXml.Spreadsheet.Worksheet());
            w.WriteStartElement(new DocumentFormat.OpenXml.Spreadsheet.SheetData());
            void Text(string s)
            {
                w.WriteStartElement(new Cell { DataType = CellValues.InlineString });
                w.WriteElement(new InlineString(new Text(s)));
                w.WriteEndElement();
            }
            void Num(double v, uint style = 0)
            {
                var cell = new Cell();
                if (style != 0) cell.StyleIndex = style;
                w.WriteStartElement(cell);
                w.WriteElement(new CellValue(v));
                w.WriteEndElement();
            }
            w.WriteStartElement(new Row());
            foreach (string h in Data.Headings) Text(h);
            w.WriteEndElement();
            for (int r = 0; r < d.Rows; r++)
            {
                w.WriteStartElement(new Row());
                Num(r + 1);
                Num(d.Amount[r]);
                Text(d.Category[r]);
                Text(d.Description[r]);
                Num(d.Date[r].ToOADate(), 1);
                w.WriteStartElement(new Cell { DataType = CellValues.Boolean });
                w.WriteElement(new CellValue(d.Active[r] ? "1" : "0"));
                w.WriteEndElement();
                Num(d.Qty[r]);
                Num(d.Price[r]);
                Text(d.Region[r]);
                Num(d.Score[r]);
                w.WriteEndElement();
            }
            w.WriteEndElement();
            w.WriteEndElement();
        }
        wbPart.Workbook.AppendChild(new Sheets(new Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = 1, Name = "Data" }));
        wbPart.Workbook.Save();
    }
}
