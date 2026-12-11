using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace ExcelRs;

/// <summary>How text lines up across a cell.</summary>
public enum HorizontalAlignment
{
    /// <summary>Left.</summary>
    Left = 0,
    /// <summary>Centred.</summary>
    Center = 1,
    /// <summary>Right.</summary>
    Right = 2,
    /// <summary>Repeated to fill the cell.</summary>
    Fill = 3,
    /// <summary>Justified.</summary>
    Justify = 4,
    /// <summary>Centred across the selection.</summary>
    CenterAcross = 5,
}

/// <summary>How text lines up down a cell.</summary>
public enum VerticalAlignment
{
    /// <summary>Top.</summary>
    Top = 0,
    /// <summary>Centred.</summary>
    Center = 1,
    /// <summary>Bottom.</summary>
    Bottom = 2,
}

/// <summary>A border line.</summary>
public enum BorderStyle
{
    /// <summary>Thin.</summary>
    Thin = 0,
    /// <summary>Medium.</summary>
    Medium = 1,
    /// <summary>Thick.</summary>
    Thick = 2,
    /// <summary>Dashed.</summary>
    Dashed = 3,
    /// <summary>Dotted.</summary>
    Dotted = 4,
    /// <summary>Double.</summary>
    Double = 5,
    /// <summary>Hairline.</summary>
    Hair = 6,
}

/// <summary>
/// What a cell format looks like, for <see cref="Writer.AddFormat"/>. Colours are <c>0xRRGGBB</c>.
/// </summary>
public sealed record FormatOptions
{
    /// <summary>Bold text.</summary>
    public bool Bold { get; init; }
    /// <summary>Italic text.</summary>
    public bool Italic { get; init; }
    /// <summary>Underlined text.</summary>
    public bool Underline { get; init; }
    /// <summary>Struck-out text.</summary>
    public bool Strikeout { get; init; }
    /// <summary>Wrap long text onto more lines.</summary>
    public bool Wrap { get; init; }
    /// <summary>The font, such as <c>"Arial"</c>.</summary>
    public string? Font { get; init; }
    /// <summary>The font size in points.</summary>
    public double? FontSize { get; init; }
    /// <summary>The text colour.</summary>
    public int? FontColor { get; init; }
    /// <summary>The background colour.</summary>
    public int? Fill { get; init; }
    /// <summary>An Excel number format such as <c>"#,##0.00"</c> or <c>"dd mmm yyyy"</c>.</summary>
    public string? NumberFormat { get; init; }
    /// <summary>Horizontal alignment.</summary>
    public HorizontalAlignment? Align { get; init; }
    /// <summary>Vertical alignment.</summary>
    public VerticalAlignment? VerticalAlign { get; init; }
    /// <summary>Indent level.</summary>
    public int? Indent { get; init; }
    /// <summary>A border all round.</summary>
    public BorderStyle? Border { get; init; }
    /// <summary>A border on the top edge.</summary>
    public BorderStyle? BorderTop { get; init; }
    /// <summary>A border on the bottom edge.</summary>
    public BorderStyle? BorderBottom { get; init; }
    /// <summary>A border on the left edge.</summary>
    public BorderStyle? BorderLeft { get; init; }
    /// <summary>A border on the right edge.</summary>
    public BorderStyle? BorderRight { get; init; }
    /// <summary>The borders' colour.</summary>
    public int? BorderColor { get; init; }
}

/// <summary>A cell format made by <see cref="Writer.AddFormat"/>. Pass it when writing cells.</summary>
public sealed class Format
{
    internal readonly uint Id;
    internal readonly Writer Owner;

    internal Format(uint id, Writer owner)
    {
        Id = id;
        Owner = owner;
    }
}

/// <summary>A column of a table written with <c>Worksheet.AddTable</c>.</summary>
/// <param name="Heading">The heading.</param>
/// <param name="Formula">For a calculated column, the formula every row takes, such as <c>=[@Qty]*[@Price]</c>.</param>
/// <param name="Format">The format of the column's cells.</param>
public sealed record TableColumn(string Heading, string? Formula = null, Format? Format = null);

/// <summary>
/// A workbook being written. Add sheets, write cells, then <see cref="Save(string, string?)"/> or
/// <see cref="ToBytes"/> once.
/// </summary>
/// <remarks>
/// Cells are gathered here and handed to the native writer in large batches, so writing a cell is a
/// few array stores, not a call across to native code. Not thread-safe. Dispose it if you don't save.
/// </remarks>
public sealed unsafe class Writer : IDisposable
{
    private const int BatchCells = 1 << 14;

    internal readonly WriterHandle Handle;
    private readonly List<Worksheet> _sheets = new();

    // The pending batch: one sheet at a time.
    private uint _batchSheet = uint.MaxValue;
    private int _count;
    private readonly uint[] _rows = new uint[BatchCells];
    private readonly ushort[] _cols = new ushort[BatchCells];
    private readonly byte[] _kinds = new byte[BatchCells];
    private readonly double[] _values = new double[BatchCells];
    private readonly uint[] _formats = new uint[BatchCells];
    private byte[] _text = new byte[1 << 16];
    private int _textLen;
    private readonly uint[] _textEnds = new uint[BatchCells];
    private int _textCount;
    private bool _saved;

    /// <summary>Starts an empty workbook.</summary>
    public Writer() => Handle = new WriterHandle(Native.excel_writer_new());

    /// <summary>The sheets added so far.</summary>
    public IReadOnlyList<Worksheet> Sheets => _sheets;

    /// <summary>Adds a sheet. Names are up to 31 characters and must be unique.</summary>
    public Worksheet AddSheet(string name)
    {
        CheckOpen();
        Span<byte> s = stackalloc byte[128];
        using var n = new Utf8(name, s);
        uint id;
        fixed (byte* p = n.Bytes) Native.Check(Native.excel_writer_add_sheet(Handle, p, n.Length, out id));
        var sheet = new Worksheet(this, id, name);
        _sheets.Add(sheet);
        return sheet;
    }

    /// <summary>A sheet added earlier, by name (any case).</summary>
    public Worksheet Sheet(string name) =>
        _sheets.Find(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase))
        ?? throw new SheetNotFoundException($"no sheet is called \"{name}\"");

    /// <summary>Makes a cell format to pass when writing cells.</summary>
    public Format AddFormat(FormatOptions options)
    {
        ArgumentNullException.ThrowIfNull(options);
        Span<byte> s1 = stackalloc byte[64], s2 = stackalloc byte[128];
        using var font = new Utf8(options.Font, s1);
        using var num = new Utf8(options.NumberFormat, s2);
        uint id;
        fixed (byte* pf = font.Bytes, pn = num.Bytes)
        {
            var spec = new Native.FormatSpec
            {
                Flags = (options.Bold ? 1u : 0) | (options.Italic ? 2u : 0) | (options.Underline ? 4u : 0) | (options.Strikeout ? 8u : 0) | (options.Wrap ? 16u : 0),
                Font = font.IsNull ? null : pf,
                FontLen = font.Length,
                FontSize = options.FontSize ?? double.NaN,
                FontColor = options.FontColor ?? -1,
                Fill = options.Fill ?? -1,
                NumFormat = num.IsNull ? null : pn,
                NumFormatLen = num.Length,
                Align = options.Align is { } a ? (int)a : -1,
                VAlign = options.VerticalAlign is { } v ? (int)v : -1,
                Indent = options.Indent ?? -1,
                Border = options.Border is { } b ? (int)b : -1,
                BorderTop = options.BorderTop is { } bt ? (int)bt : -1,
                BorderBottom = options.BorderBottom is { } bb ? (int)bb : -1,
                BorderLeft = options.BorderLeft is { } bl ? (int)bl : -1,
                BorderRight = options.BorderRight is { } br ? (int)br : -1,
                BorderColor = options.BorderColor ?? -1,
            };
            Native.Check(Native.excel_writer_add_format(Handle, &spec, out id));
        }
        return new Format(id, this);
    }

    /// <summary>Defines a workbook name, such as <c>DefineName("Rates", "=Data!$B$2:$B$9")</c>.</summary>
    public void DefineName(string name, string refersTo) => BookSet(0, name, refersTo);

    /// <summary>Sets the title shown in the file's properties.</summary>
    public string Title { set => BookSet(1, value, null); }

    /// <summary>Sets the author shown in the file's properties.</summary>
    public string Author { set => BookSet(2, value, null); }

    /// <summary>Sets the company shown in the file's properties.</summary>
    public string Company { set => BookSet(3, value, null); }

    private void BookSet(int what, string a, string? b)
    {
        CheckOpen();
        Flush();
        Span<byte> s1 = stackalloc byte[256], s2 = stackalloc byte[256];
        using var ua = new Utf8(a, s1);
        using var ub = new Utf8(b, s2);
        fixed (byte* pa = ua.Bytes, pb = ub.Bytes)
            Native.Check(Native.excel_writer_book_set(Handle, what, pa, ua.Length, ub.IsNull ? null : pb, ub.Length));
    }

    /// <summary>
    /// Writes the workbook to a file. The format follows the extension: <c>.xlsx</c>/<c>.xlsm</c>,
    /// <c>.xls</c>, <c>.ods</c> or <c>.csv</c> (CSV needs a single sheet). A <paramref name="password"/>
    /// encrypts an <c>.xlsx</c> so Excel asks for it. A writer saves once.
    /// </summary>
    public void Save(string path, string? password = null) => Save(path, FormatFor(path), password);

    /// <summary>Writes the workbook to a file in the format given.</summary>
    public void Save(string path, FileFormat format, string? password = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        Finish(Path.GetFullPath(path), format, password);
    }

    /// <summary>Writes the workbook to a stream.</summary>
    public void Save(Stream stream, FileFormat format = FileFormat.Xlsx, string? password = null) =>
        stream.Write(ToBytes(format, password));

    /// <summary>The workbook as bytes. A writer saves once.</summary>
    public byte[] ToBytes(FileFormat format = FileFormat.Xlsx, string? password = null) => Finish(null, format, password)!;

    private byte[]? Finish(string? path, FileFormat format, string? password)
    {
        CheckOpen();
        Flush();
        Span<byte> s1 = stackalloc byte[512], s2 = stackalloc byte[128];
        using var p = new Utf8(path, s1);
        using var pw = new Utf8(password, s2);
        nint blob;
        fixed (byte* pp = p.Bytes, ppw = pw.Bytes)
            Native.Check(Native.excel_writer_save(Handle, p.IsNull ? null : pp, p.Length, (int)format, pw.IsNull ? null : ppw, pw.Length, out blob));
        _saved = true;
        return path is null ? Native.TakeBlob(blob) : null;
    }

    private static FileFormat FormatFor(string path) => Path.GetExtension(path).ToLowerInvariant() switch
    {
        ".xls" => FileFormat.Xls,
        ".ods" => FileFormat.Ods,
        ".csv" => FileFormat.Csv,
        _ => FileFormat.Xlsx,
    };

    internal void CheckOpen()
    {
        if (_saved) throw new InvalidOperationException("this writer has already been saved; make a new one");
        ObjectDisposedException.ThrowIf(Handle.IsClosed, this);
    }

    internal uint FormatId(Format? f)
    {
        if (f is null) return uint.MaxValue;
        if (!ReferenceEquals(f.Owner, this)) throw new ArgumentException("that format belongs to a different writer");
        return f.Id;
    }

    // --- the batch ---------------------------------------------------------------------------------

    internal void Add(uint sheet, int row, int col, byte kind, double value, Format? format)
    {
        if (_batchSheet != sheet || _count == BatchCells) Switch(sheet);
        CheckCell(row, col);
        int i = _count++;
        _rows[i] = (uint)row;
        _cols[i] = (ushort)col;
        _kinds[i] = kind;
        _values[i] = value;
        _formats[i] = FormatId(format);
    }

    internal void AddText(uint sheet, int row, int col, string text, Format? format)
    {
        if (_batchSheet != sheet || _count == BatchCells) Switch(sheet);
        CheckCell(row, col);
        int max = Encoding.UTF8.GetMaxByteCount(text.Length);
        if (_textLen + max > _text.Length)
        {
            if (_textLen > 0 && max <= _text.Length)
            {
                Flush();
                _batchSheet = sheet;
            }
            else if (max > _text.Length)
            {
                Flush();
                _batchSheet = sheet;
                _text = new byte[max];
            }
        }
        _textLen += Encoding.UTF8.GetBytes(text, _text.AsSpan(_textLen));
        _textEnds[_textCount++] = (uint)_textLen;
        int i = _count++;
        _rows[i] = (uint)row;
        _cols[i] = (ushort)col;
        _kinds[i] = (byte)CellKind.Text;
        _values[i] = 0;
        _formats[i] = FormatId(format);
    }

    private static void CheckCell(int row, int col)
    {
        if ((uint)row >= 1_048_576) throw new ArgumentOutOfRangeException(nameof(row), row, "rows go from 0 to 1,048,575");
        if ((uint)col >= 16_384) throw new ArgumentOutOfRangeException(nameof(col), col, "columns go from 0 to 16,383");
    }

    private void Switch(uint sheet)
    {
        CheckOpen();
        Flush();
        _batchSheet = sheet;
    }

    /// <summary>Hands the pending cells to the native writer.</summary>
    internal void Flush()
    {
        if (_count == 0) return;
        int count = _count;
        _count = 0;
        int textLen = _textLen, textCount = _textCount;
        _textLen = 0;
        _textCount = 0;
        fixed (uint* pr = _rows, pf = _formats, pe = _textEnds)
        fixed (ushort* pc = _cols)
        fixed (byte* pk = _kinds, pt = _text)
        fixed (double* pv = _values)
            Native.Check(Native.excel_writer_write_cells(Handle, _batchSheet, (nuint)count, pr, pc, pk, pv, pf, pt, (nuint)textLen, pe, (nuint)textCount));
    }

    /// <summary>Frees the writer without saving.</summary>
    public void Dispose() => Handle.Dispose();
}

/// <summary>
/// A sheet of a <see cref="Writer"/>, from <see cref="Writer.AddSheet"/>. Rows and columns count from 0:
/// <c>(0, 0)</c> is A1.
/// </summary>
public sealed unsafe class Worksheet
{
    private readonly Writer _w;
    internal readonly uint Id;

    internal Worksheet(Writer w, uint id, string name)
    {
        _w = w;
        Id = id;
        Name = name;
    }

    /// <summary>The sheet's name.</summary>
    public string Name { get; }

    /// <summary>Writes a number.</summary>
    public Worksheet Write(int row, int col, double value, Format? format = null)
    {
        if (!double.IsFinite(value)) throw new ArgumentException("Excel cannot store infinity or NaN", nameof(value));
        _w.Add(Id, row, col, (byte)CellKind.Number, value, format);
        return this;
    }

    /// <summary>Writes a number.</summary>
    public Worksheet Write(int row, int col, int value, Format? format = null) => Write(row, col, (double)value, format);

    /// <summary>Writes a number.</summary>
    public Worksheet Write(int row, int col, long value, Format? format = null) => Write(row, col, (double)value, format);

    /// <summary>Writes a number (as a double, which is what Excel stores).</summary>
    public Worksheet Write(int row, int col, decimal value, Format? format = null) => Write(row, col, (double)value, format);

    /// <summary>Writes text (null leaves the cell blank). Text starting with <c>=</c> is text: use <see cref="Formula"/> for formulas.</summary>
    public Worksheet Write(int row, int col, string? value, Format? format = null)
    {
        if (value is null) _w.Add(Id, row, col, (byte)CellKind.Empty, 0, format);
        else _w.AddText(Id, row, col, value, format);
        return this;
    }

    /// <summary>Writes TRUE or FALSE.</summary>
    public Worksheet Write(int row, int col, bool value, Format? format = null)
    {
        _w.Add(Id, row, col, (byte)CellKind.Boolean, value ? 1 : 0, format);
        return this;
    }

    /// <summary>Writes a date (with its time, if it has one). Without a format it gets <c>yyyy-mm-dd</c> or <c>yyyy-mm-dd hh:mm:ss</c>.</summary>
    public Worksheet Write(int row, int col, DateTime value, Format? format = null)
    {
        _w.Add(Id, row, col, value.TimeOfDay == TimeSpan.Zero ? (byte)4 : (byte)6, ExcelDate.ToSerial(value), format);
        return this;
    }

    /// <summary>Writes a date. Without a format it gets <c>yyyy-mm-dd</c>.</summary>
    public Worksheet Write(int row, int col, DateOnly value, Format? format = null)
    {
        _w.Add(Id, row, col, 4, ExcelDate.ToSerial(value), format);
        return this;
    }

    /// <summary>Writes a time of day. Without a format it gets <c>hh:mm:ss</c>.</summary>
    public Worksheet Write(int row, int col, TimeOnly value, Format? format = null)
    {
        _w.Add(Id, row, col, 7, ExcelDate.ToSerial(value), format);
        return this;
    }

    /// <summary>Writes an error value such as <c>#N/A</c>.</summary>
    public Worksheet Write(int row, int col, CellError value, Format? format = null)
    {
        _w.Add(Id, row, col, (byte)CellKind.Error, (byte)value, format);
        return this;
    }

    /// <summary>
    /// Writes any value: null, a number type, string, bool, <see cref="DateTime"/>,
    /// <see cref="DateOnly"/>, <see cref="TimeOnly"/>, <see cref="TimeSpan"/> (as a time),
    /// <see cref="CellError"/>, or <see cref="ExcelRs.Formula"/>.
    /// </summary>
    public Worksheet Write(int row, int col, object? value, Format? format = null) => value switch
    {
        null => Write(row, col, (string?)null, format),
        string s => Write(row, col, s, format),
        double d => Write(row, col, d, format),
        int i => Write(row, col, (double)i, format),
        long l => Write(row, col, (double)l, format),
        bool b => Write(row, col, b, format),
        DateTime dt => Write(row, col, dt, format),
        DateOnly d => Write(row, col, d, format),
        TimeOnly t => Write(row, col, t, format),
        TimeSpan ts => WriteTime(row, col, ts, format),
        CellError e => Write(row, col, e, format),
        Formula f => Formula(row, col, f.Text, format),
        decimal m => Write(row, col, (double)m, format),
        float f => Write(row, col, (double)f, format),
        short s => Write(row, col, (double)s, format),
        byte b => Write(row, col, (double)b, format),
        uint u => Write(row, col, (double)u, format),
        ulong u => Write(row, col, (double)u, format),
        DateTimeOffset dto => Write(row, col, dto.DateTime, format),
        IConvertible c => Write(row, col, c.ToDouble(System.Globalization.CultureInfo.InvariantCulture), format),
        _ => throw new ArgumentException($"cannot write a {value.GetType().Name} to a cell", nameof(value)),
    };

    private Worksheet WriteTime(int row, int col, TimeSpan value, Format? format)
    {
        _w.Add(Id, row, col, 7, ExcelDate.ToSerial(value), format);
        return this;
    }

    /// <summary>Writes a value to a cell given by name, such as <c>"B2"</c>.</summary>
    public Worksheet Write(string cell, object? value, Format? format = null)
    {
        var (r, c) = Cells.Parse(cell);
        return Write(r, c, value, format);
    }

    /// <summary>Writes values left to right from <c>(row, col)</c>.</summary>
    public Worksheet WriteRow(int row, int col, ReadOnlySpan<object?> values, Format? format = null)
    {
        for (int i = 0; i < values.Length; i++) Write(row, col + i, values[i], format);
        return this;
    }

    /// <summary>Writes numbers left to right from <c>(row, col)</c>.</summary>
    public Worksheet WriteRow(int row, int col, ReadOnlySpan<double> values, Format? format = null)
    {
        for (int i = 0; i < values.Length; i++) Write(row, col + i, values[i], format);
        return this;
    }

    /// <summary>Writes values top to bottom from <c>(row, col)</c>.</summary>
    public Worksheet WriteColumn(int row, int col, ReadOnlySpan<object?> values, Format? format = null)
    {
        for (int i = 0; i < values.Length; i++) Write(row + i, col, values[i], format);
        return this;
    }

    /// <summary>Writes a grid with its top-left at <c>(row, col)</c>.</summary>
    public Worksheet WriteRows(int row, int col, IEnumerable<IEnumerable<object?>> rows, Format? format = null)
    {
        int r = row;
        foreach (var values in rows)
        {
            int c = col;
            foreach (object? v in values) Write(r, c++, v, format);
            r++;
        }
        return this;
    }

    /// <summary>
    /// Writes a formula as typed in Excel, such as <c>=SUM(A1:A9)</c> or <c>=XLOOKUP(…)</c>. Give
    /// <paramref name="result"/> to store its value for readers that don't calculate; Excel works it
    /// out on opening either way.
    /// </summary>
    public Worksheet Formula(int row, int col, string formula, Format? format = null, object? result = null)
    {
        _w.CheckOpen();
        _w.Flush();
        (byte kind, double value, string? text) = result switch
        {
            null => ((byte)0, 0.0, (string?)null),
            string s => ((byte)CellKind.Text, 0.0, s),
            bool b => ((byte)CellKind.Boolean, b ? 1.0 : 0.0, null),
            CellError e => ((byte)CellKind.Error, (double)(byte)e, null),
            DateTime d => ((byte)CellKind.Date, ExcelDate.ToSerial(d), null),
            IConvertible c => ((byte)CellKind.Number, c.ToDouble(System.Globalization.CultureInfo.InvariantCulture), null),
            _ => throw new ArgumentException("a formula's result is a number, text, bool, DateTime or CellError", nameof(result)),
        };
        Span<byte> s1 = stackalloc byte[512], s2 = stackalloc byte[256];
        using var f = new Utf8(formula, s1);
        using var t = new Utf8(text, s2);
        fixed (byte* pf = f.Bytes, pt = t.Bytes)
            Native.Check(Native.excel_writer_formula(_w.Handle, Id, (uint)row, (ushort)col, pf, f.Length, _w.FormatId(format), 0, kind, value, t.IsNull ? null : pt, t.Length));
        return this;
    }

    /// <summary>Writes a formula that spills as a dynamic array, such as <c>=A1:A3*2</c>.</summary>
    public Worksheet DynamicFormula(int row, int col, string formula, Format? format = null)
    {
        _w.CheckOpen();
        _w.Flush();
        Span<byte> s1 = stackalloc byte[512];
        using var f = new Utf8(formula, s1);
        fixed (byte* pf = f.Bytes)
            Native.Check(Native.excel_writer_formula(_w.Handle, Id, (uint)row, (ushort)col, pf, f.Length, _w.FormatId(format), 1, 0, 0, null, 0));
        return this;
    }

    private Worksheet Set(int what, uint a = 0, uint b = 0, uint c = 0, double x = 0)
    {
        _w.CheckOpen();
        _w.Flush();
        Native.Check(Native.excel_writer_sheet_set(_w.Handle, Id, what, a, b, c, x));
        return this;
    }

    /// <summary>Sets the width (in characters) of column <paramref name="col"/>, or of columns <paramref name="col"/> to <paramref name="last"/>.</summary>
    public Worksheet SetColumnWidth(int col, double width, int? last = null) => Set(0, (uint)col, (uint)(last ?? col), 0, width);

    /// <summary>Sets a row's height in points.</summary>
    public Worksheet SetRowHeight(int row, double points) => Set(1, (uint)row, 0, 0, points);

    /// <summary>Freezes the rows above <paramref name="row"/> and the columns left of <paramref name="col"/>.</summary>
    public Worksheet FreezePanes(int row, int col) => Set(2, (uint)row, (uint)col);

    /// <summary>Sets the zoom, 10 to 400 percent.</summary>
    public Worksheet SetZoom(int percent) => Set(3, (uint)percent);

    /// <summary>Colours the sheet's tab (<c>0xRRGGBB</c>).</summary>
    public Worksheet SetTabColor(int rgb) => Set(4, (uint)rgb);

    /// <summary>Hides the sheet's tab.</summary>
    public Worksheet Hide() => Set(5);

    /// <summary>Hides the gridlines.</summary>
    public Worksheet HideGridlines() => Set(6);

    /// <summary>Hides column <paramref name="col"/>, or columns <paramref name="col"/> to <paramref name="last"/>.</summary>
    public Worksheet HideColumns(int col, int? last = null) => Set(7, (uint)col, (uint)(last ?? col));

    /// <summary>Hides a row.</summary>
    public Worksheet HideRow(int row) => Set(8, (uint)row);

    /// <summary>Gives column <paramref name="col"/> (to <paramref name="last"/>) a format for its empty cells.</summary>
    public Worksheet SetColumnFormat(int col, Format format, int? last = null) => Set(9, (uint)col, (uint)(last ?? col), _w.FormatId(format));

    /// <summary>Makes this the sheet shown when the file opens.</summary>
    public Worksheet Activate() => Set(10);

    /// <summary>Protects the sheet (no password) so cells can't be edited.</summary>
    public Worksheet Protect() => Set(11);

    private Worksheet Area(int what, string area)
    {
        _w.CheckOpen();
        _w.Flush();
        Span<byte> s = stackalloc byte[64];
        using var a = new Utf8(area, s);
        fixed (byte* pa = a.Bytes) Native.Check(Native.excel_writer_sheet_area(_w.Handle, Id, what, pa, a.Length));
        return this;
    }

    /// <summary>Merges an area such as <c>"A1:C1"</c>.</summary>
    public Worksheet Merge(string area) => Area(0, area);

    /// <summary>Puts filter buttons on the first row of an area such as <c>"A1:D100"</c>.</summary>
    public Worksheet AutoFilter(string area) => Area(1, area);

    /// <summary>
    /// Makes the area (header row included, such as <c>"A1:D20"</c>) an Excel table. Write the data
    /// first or after; the headings come from <paramref name="columns"/>.
    /// </summary>
    public Worksheet AddTable(string area, string name, IEnumerable<TableColumn> columns, string? style = null, bool filter = true)
    {
        _w.CheckOpen();
        _w.Flush();
        var cols = new List<TableColumn>(columns);
        var enc = new BlobWriter().U32((uint)cols.Count);
        foreach (var c in cols) enc.Str(c.Heading).Str(c.Formula).U32(_w.FormatId(c.Format));
        Span<byte> s1 = stackalloc byte[64], s2 = stackalloc byte[256], s3 = stackalloc byte[64];
        using var a = new Utf8(area, s1);
        using var n = new Utf8(name, s2);
        using var st = new Utf8(style, s3);
        ReadOnlySpan<byte> colBytes = enc.Span;
        fixed (byte* pa = a.Bytes, pn = n.Bytes, ps = st.Bytes, pc = colBytes)
            Native.Check(Native.excel_writer_add_table(_w.Handle, Id, pa, a.Length, pn, n.Length, pc, (nuint)colBytes.Length, st.IsNull ? null : ps, st.Length, filter ? 1 : 0));
        return this;
    }

    /// <summary>Makes an area an Excel table with these headings.</summary>
    public Worksheet AddTable(string area, string name, params string[] headings) =>
        AddTable(area, name, Array.ConvertAll(headings, h => new TableColumn(h)));
}
