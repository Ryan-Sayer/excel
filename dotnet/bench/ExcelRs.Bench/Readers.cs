using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using ExcelDataReader;
using OfficeOpenXml;

namespace ExcelRs.Bench;

/// <summary>
/// One way per library to read every cell of the first sheet into .NET values, written the way that
/// library's docs suggest for speed.
/// </summary>
public static class Readers
{
    private static readonly Dictionary<string, Func<string, Sums>> All = new()
    {
        ["excelrs"] = ExcelRsSheet,
        ["excelrs-rows"] = ExcelRsRows,
        ["exceldatareader"] = ExcelDataReaderRead,
        ["sylvan"] = Sylvan,
        ["miniexcel"] = MiniExcelRead,
        ["closedxml"] = ClosedXml,
        ["epplus"] = EpPlus,
        ["npoi"] = Npoi,
        ["openxml-sax"] = OpenXmlSax,
    };

    public static IEnumerable<string> Names => All.Keys;

    public static Func<string, Sums> Get(string name) => All.TryGetValue(name, out var f) ? f : throw new ArgumentException($"no reader {name}");

    /// <summary>ExcelRs: the whole sheet in one call, then typed getters.</summary>
    private static Sums ExcelRsSheet(string path)
    {
        var s = new Sums();
        using var book = Workbook.Open(path);
        var d = book.ReadSheet(0);
        for (int r = d.FirstRow; r <= d.LastRow; r++)
            for (int c = d.FirstColumn; c <= d.LastColumn; c++)
                switch (d.GetKind(r, c))
                {
                    case CellKind.Number: s.Number(d.GetDouble(r, c)); break;
                    case CellKind.Text: s.Text(d.GetString(r, c)!); break;
                    case CellKind.Date: s.Date(d.GetDateTime(r, c)); break;
                    case CellKind.Boolean: s.Bool(d.GetBoolean(r, c)); break;
                }
        return s;
    }

    /// <summary>ExcelRs: streaming rows.</summary>
    private static Sums ExcelRsRows(string path)
    {
        var s = new Sums();
        using var book = Workbook.Open(path);
        using var rows = book.ReadRows(0);
        while (rows.Read())
            for (int c = 0; c < rows.FieldCount; c++)
                switch (rows.GetKind(c))
                {
                    case CellKind.Number: s.Number(rows.GetDouble(c)); break;
                    case CellKind.Text: s.Text(rows.GetString(c)!); break;
                    case CellKind.Date: s.Date(rows.GetDateTime(c)); break;
                    case CellKind.Boolean: s.Bool(rows.GetBoolean(c)); break;
                }
        return s;
    }

    private static Sums ExcelDataReaderRead(string path)
    {
        var s = new Sums();
        using var stream = File.OpenRead(path);
        using var reader = ExcelReaderFactory.CreateReader(stream);
        while (reader.Read())
            for (int c = 0; c < reader.FieldCount; c++)
                s.Value(reader.GetValue(c));
        return s;
    }

    private static Sums Sylvan(string path)
    {
        var s = new Sums();
        using var edr = global::Sylvan.Data.Excel.ExcelDataReader.Create(path, new global::Sylvan.Data.Excel.ExcelDataReaderOptions { Schema = global::Sylvan.Data.Excel.ExcelSchema.NoHeaders });
        while (edr.Read())
            for (int c = 0; c < edr.RowFieldCount; c++)
                switch (edr.GetExcelDataType(c))
                {
                    // Sylvan reports date cells as numbers; a Sylvan user knows column 4 holds dates.
                    case global::Sylvan.Data.Excel.ExcelDataType.Numeric when c == 4 && edr.RowNumber > 1: s.Date(edr.GetDateTime(c)); break;
                    case global::Sylvan.Data.Excel.ExcelDataType.Numeric: s.Number(edr.GetDouble(c)); break;
                    case global::Sylvan.Data.Excel.ExcelDataType.String: s.Text(edr.GetString(c)); break;
                    case global::Sylvan.Data.Excel.ExcelDataType.DateTime: s.Date(edr.GetDateTime(c)); break;
                    case global::Sylvan.Data.Excel.ExcelDataType.Boolean: s.Bool(edr.GetBoolean(c)); break;
                }
        return s;
    }

    private static Sums MiniExcelRead(string path)
    {
        var s = new Sums();
        foreach (IDictionary<string, object?> row in MiniExcelLibs.MiniExcel.Query(path, useHeaderRow: false))
            foreach (var v in row.Values)
                s.Value(v);
        return s;
    }

    private static Sums ClosedXml(string path)
    {
        var s = new Sums();
        using var book = new ClosedXML.Excel.XLWorkbook(path);
        foreach (var cell in book.Worksheet(1).CellsUsed())
        {
            var v = cell.Value;
            switch (v.Type)
            {
                case ClosedXML.Excel.XLDataType.Number: s.Number(v.GetNumber()); break;
                case ClosedXML.Excel.XLDataType.Text: s.Text(v.GetText()); break;
                case ClosedXML.Excel.XLDataType.DateTime: s.Date(v.GetDateTime()); break;
                case ClosedXML.Excel.XLDataType.Boolean: s.Bool(v.GetBoolean()); break;
            }
        }
        return s;
    }

    private static Sums EpPlus(string path)
    {
        var s = new Sums();
        using var package = new ExcelPackage(new FileInfo(path));
        var ws = package.Workbook.Worksheets[0];
        var dim = ws.Dimension;
        // The whole sheet's values in one array (EPPlus's quickest way). Dates come back as numbers, so
        // a number's style says whether it is a date; that answer is kept per style.
        var values = (object?[,])ws.Cells[dim.Address].Value;
        var styleIsDate = new Dictionary<int, bool>();
        for (int r = 0; r < values.GetLength(0); r++)
            for (int c = 0; c < values.GetLength(1); c++)
            {
                object? v = values[r, c];
                if (v is double d)
                {
                    var cell = ws.Cells[dim.Start.Row + r, dim.Start.Column + c];
                    int style = cell.StyleID;
                    if (!styleIsDate.TryGetValue(style, out bool isDate))
                    {
                        var nf = cell.Style.Numberformat;
                        isDate = (nf.NumFmtID >= 14 && nf.NumFmtID <= 22) || nf.Format.Contains("yy");
                        styleIsDate[style] = isDate;
                    }
                    if (isDate) s.Date(DateTime.FromOADate(d));
                    else s.Number(d);
                }
                else s.Value(v);
            }
        return s;
    }

    private static Sums Npoi(string path)
    {
        var s = new Sums();
        using var stream = File.OpenRead(path);
        NPOI.SS.UserModel.IWorkbook book = NPOI.SS.UserModel.WorkbookFactory.Create(stream);
        var sheet = book.GetSheetAt(0);
        for (int r = sheet.FirstRowNum; r <= sheet.LastRowNum; r++)
        {
            var row = sheet.GetRow(r);
            if (row is null) continue;
            foreach (var cell in row.Cells)
            {
                switch (cell.CellType)
                {
                    case NPOI.SS.UserModel.CellType.Numeric:
                        if (NPOI.SS.UserModel.DateUtil.IsCellDateFormatted(cell)) s.Date(cell.DateCellValue!.Value);
                        else s.Number(cell.NumericCellValue);
                        break;
                    case NPOI.SS.UserModel.CellType.String: s.Text(cell.StringCellValue); break;
                    case NPOI.SS.UserModel.CellType.Boolean: s.Bool(cell.BooleanCellValue); break;
                }
            }
        }
        book.Close();
        return s;
    }

    /// <summary>The Open XML SDK's forward-only SAX reader, by hand: shared strings and date styles looked up ourselves.</summary>
    private static Sums OpenXmlSax(string path)
    {
        var s = new Sums();
        using var doc = SpreadsheetDocument.Open(path, false);
        var wbPart = doc.WorkbookPart!;
        var strings = wbPart.SharedStringTablePart?.SharedStringTable.Elements<SharedStringItem>().Select(i => i.InnerText).ToArray() ?? Array.Empty<string>();
        // Which style numbers are dates: built-in date formats 14-22 and custom ones with y/d in them.
        var styles = wbPart.WorkbookStylesPart?.Stylesheet;
        var custom = styles?.NumberingFormats?.Elements<NumberingFormat>().ToDictionary(n => n.NumberFormatId!.Value, n => n.FormatCode!.Value!) ?? new();
        var isDate = styles?.CellFormats?.Elements<CellFormat>().Select(cf =>
        {
            uint id = cf.NumberFormatId?.Value ?? 0;
            return (id >= 14 && id <= 22) || (custom.TryGetValue(id, out var code) && (code.Contains('y') || code.Contains('d')));
        }).ToArray() ?? Array.Empty<bool>();
        var sheetId = wbPart.Workbook.Sheets!.Elements<Sheet>().First().Id!.Value!;
        var part = (WorksheetPart)wbPart.GetPartById(sheetId);
        using var reader = OpenXmlReader.Create(part);
        while (reader.Read())
        {
            if (reader.ElementType != typeof(Cell) || !reader.IsStartElement) continue;
            var cell = (Cell)reader.LoadCurrentElement()!;
            string? text = cell.CellValue?.Text;
            if (text is null && cell.InlineString is null) continue;
            var t = cell.DataType?.Value;
            if (t == CellValues.SharedString) s.Text(strings[int.Parse(text!)]);
            else if (t == CellValues.InlineString) s.Text(cell.InlineString!.InnerText);
            else if (t == CellValues.String) s.Text(text!);
            else if (t == CellValues.Boolean) s.Bool(text == "1");
            else if (t == CellValues.Error) { }
            else
            {
                double v = double.Parse(text!, System.Globalization.CultureInfo.InvariantCulture);
                uint style = cell.StyleIndex?.Value ?? 0;
                if (style < isDate.Length && isDate[style]) s.Date(DateTime.FromOADate(v));
                else s.Number(v);
            }
        }
        return s;
    }
}
