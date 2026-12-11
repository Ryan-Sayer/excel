using System;
using System.Collections.Generic;
using System.IO;

namespace ExcelRs;

/// <summary>
/// A workbook opened for reading: <c>.xlsx</c>, <c>.xlsm</c>, <c>.xlsb</c>, <c>.xls</c> (Excel 5.0 to
/// 2003), <c>.ods</c> or CSV/TSV. The format is worked out from the contents, not the name. The file
/// is read into memory when opened; sheets are parsed when you ask for them.
/// </summary>
/// <remarks>Safe to read from several threads at once. Dispose it to free its memory straight away.</remarks>
public sealed unsafe class Workbook : IDisposable
{
    private readonly BookHandle _handle;
    private readonly SheetInfo[] _sheets;
    private readonly DefinedName[] _names;

    private Workbook(nint handle)
    {
        _handle = new BookHandle(handle);
        Native.Check(Native.excel_book_info(_handle, out nint blob));
        var r = new BlobReader(Native.TakeBlob(blob));
        Format = (FileFormat)r.U32();
        Is1904 = r.U32() != 0;
        _sheets = new SheetInfo[r.U32()];
        for (int i = 0; i < _sheets.Length; i++)
            _sheets[i] = new SheetInfo(r.Str(), (SheetVisibility)r.U32(), (SheetKind)r.U32());
        _names = new DefinedName[r.U32()];
        for (int i = 0; i < _names.Length; i++)
        {
            string name = r.Str(), refersTo = r.Str();
            int sheet = r.I32();
            _names[i] = new DefinedName(name, refersTo, sheet < 0 ? null : sheet, r.U32() != 0);
        }
    }

    /// <summary>Opens a workbook file. Pass <paramref name="password"/> for an encrypted one.</summary>
    /// <exception cref="PasswordRequiredException">The file is encrypted and no password was given.</exception>
    /// <exception cref="WrongPasswordException">The password does not open it.</exception>
    public static Workbook Open(string path, string? password = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        Span<byte> s1 = stackalloc byte[512], s2 = stackalloc byte[256];
        using var p = new Utf8(Path.GetFullPath(path), s1);
        using var pw = new Utf8(password, s2);
        nint h;
        fixed (byte* pp = p.Bytes, ppw = pw.Bytes)
            Native.Check(Native.excel_book_open(pp, p.Length, null, 0, pw.IsNull ? null : ppw, pw.Length, out h));
        return new Workbook(h);
    }

    /// <summary>Opens a workbook from its bytes.</summary>
    public static Workbook Open(ReadOnlySpan<byte> data, string? password = null)
    {
        Span<byte> s2 = stackalloc byte[256];
        using var pw = new Utf8(password, s2);
        nint h;
        fixed (byte* pd = data, ppw = pw.Bytes)
            Native.Check(Native.excel_book_open(null, 0, pd, (nuint)data.Length, pw.IsNull ? null : ppw, pw.Length, out h));
        return new Workbook(h);
    }

    /// <summary>Opens a workbook from a stream, read to its end.</summary>
    public static Workbook Open(Stream stream, string? password = null)
    {
        ArgumentNullException.ThrowIfNull(stream);
        if (stream is MemoryStream ms && ms.TryGetBuffer(out ArraySegment<byte> seg))
            return Open(seg.AsSpan((int)ms.Position), password);
        using var copy = new MemoryStream();
        stream.CopyTo(copy);
        return Open(copy.GetBuffer().AsSpan(0, (int)copy.Length), password);
    }

    /// <summary>The kind of file this is, from its contents.</summary>
    public FileFormat Format { get; }

    /// <summary>True when the workbook counts dates from 1904 (old Mac workbooks). Dates are converted for you.</summary>
    public bool Is1904 { get; }

    /// <summary>Every sheet, in tab order (hidden ones too).</summary>
    public IReadOnlyList<SheetInfo> Sheets => _sheets;

    /// <summary>Every sheet's name, in tab order.</summary>
    public IReadOnlyList<string> SheetNames => Array.ConvertAll(_sheets, s => s.Name);

    /// <summary>The defined names (Formulas › Name Manager).</summary>
    public IReadOnlyList<DefinedName> DefinedNames => _names;

    private string NameOf(int index)
    {
        if ((uint)index >= (uint)_sheets.Length)
            throw new SheetNotFoundException($"there is no sheet {index}; the workbook has {_sheets.Length}");
        return _sheets[index].Name;
    }

    private string FirstSheet() => _sheets.Length > 0 ? _sheets[0].Name : throw new SheetNotFoundException("the workbook has no sheets");

    /// <summary>
    /// Reads a whole sheet into memory in one go (the first sheet when <paramref name="sheet"/> is
    /// null). Give <paramref name="area"/>, such as <c>"C3:F20"</c>, to read only that rectangle. With
    /// <paramref name="formulas"/> the formulas are kept too, for <see cref="SheetData.GetFormula"/>.
    /// </summary>
    public SheetData ReadSheet(string? sheet = null, string? area = null, bool formulas = false) =>
        Read(sheet ?? FirstSheet(), area, table: false, formulas);

    /// <summary>Reads a sheet by its position: 0 is the first tab.</summary>
    public SheetData ReadSheet(int index, string? area = null, bool formulas = false) => Read(NameOf(index), area, table: false, formulas);

    /// <summary>Reads a table's cells by its name, header row (and any totals row) included.</summary>
    public SheetData ReadTable(string name) => Read(name, null, table: true, formulas: false);

    private SheetData Read(string name, string? area, bool table, bool formulas)
    {
        Span<byte> s1 = stackalloc byte[256], s2 = stackalloc byte[64];
        using var n = new Utf8(name, s1);
        using var a = new Utf8(area, s2);
        nint sheet;
        Native.SheetShape shape;
        fixed (byte* pn = n.Bytes, pa = a.Bytes)
            Native.Check(Native.excel_sheet_read(_handle, pn, n.Length, a.IsNull ? null : pa, a.Length, table ? 1 : 0, formulas ? 1 : 0, out sheet, out shape));
        try
        {
            return SheetData.Fill(sheet, shape, formulas, Is1904);
        }
        finally
        {
            Native.excel_sheet_free(sheet);
        }
    }

    /// <summary>
    /// Reads a sheet row by row without holding it all in memory: the fast way through a big sheet.
    /// Dispose the reader when done.
    /// </summary>
    public RowReader ReadRows(string? sheet = null)
    {
        Span<byte> s1 = stackalloc byte[256];
        using var n = new Utf8(sheet ?? FirstSheet(), s1);
        nint h;
        fixed (byte* pn = n.Bytes)
            Native.Check(Native.excel_rows_open(_handle, pn, n.Length, out h));
        return new RowReader(new RowsHandle(h), Is1904);
    }

    /// <summary>Reads a sheet row by row, by its position.</summary>
    public RowReader ReadRows(int index) => ReadRows(NameOf(index));

    /// <summary>
    /// Each row of a sheet as an array of values from column A to its last cell. Rows with no cells
    /// come as empty arrays, so the n-th array is row n+1 of the sheet. Values are as
    /// <see cref="SheetData.GetValue"/> gives them.
    /// </summary>
    public IEnumerable<object?[]> EnumerateRows(string? sheet = null)
    {
        using RowReader rows = ReadRows(sheet);
        int next = 0;
        while (rows.Read())
        {
            for (; next < rows.RowIndex; next++) yield return Array.Empty<object?>();
            var values = new object?[rows.FieldCount];
            for (int c = 0; c < values.Length; c++) values[c] = rows.GetValue(c);
            next++;
            yield return values;
        }
    }

    /// <summary>The tables (Insert › Table) in the workbook. <c>.xls</c>, <c>.ods</c> and CSV files have none.</summary>
    public IReadOnlyList<TableInfo> Tables()
    {
        Native.Check(Native.excel_book_tables(_handle, out nint blob));
        return ReadTables(Native.TakeBlob(blob));
    }

    internal static TableInfo[] ReadTables(byte[] bytes)
    {
        var r = new BlobReader(bytes);
        var tables = new TableInfo[r.U32()];
        for (int i = 0; i < tables.Length; i++)
        {
            string name = r.Str(), sheet = r.Str();
            CellRange area = r.Area();
            int header = (int)r.U32(), totals = (int)r.U32();
            var cols = new string[r.U32()];
            for (int c = 0; c < cols.Length; c++) cols[c] = r.Str();
            tables[i] = new TableInfo(name, sheet, area, cols, header, totals);
        }
        return tables;
    }

    /// <summary>The merged areas on a sheet.</summary>
    public IReadOnlyList<CellRange> MergedCells(string? sheet = null)
    {
        Span<byte> s1 = stackalloc byte[256];
        using var n = new Utf8(sheet ?? FirstSheet(), s1);
        nint blob;
        fixed (byte* pn = n.Bytes)
            Native.Check(Native.excel_book_merged(_handle, pn, n.Length, out blob));
        var r = new BlobReader(Native.TakeBlob(blob));
        var areas = new CellRange[r.U32()];
        for (int i = 0; i < areas.Length; i++) areas[i] = r.Area();
        return areas;
    }

    /// <summary>Frees the workbook's memory.</summary>
    public void Dispose() => _handle.Dispose();
}
