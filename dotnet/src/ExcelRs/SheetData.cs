using System;
using System.Collections.Generic;
using System.Text;

namespace ExcelRs;

/// <summary>
/// A sheet's cells, read into memory by <see cref="Workbook.ReadSheet(string?, string?, bool)"/>.
/// Positions are the sheet's own, zero-based: <c>(0, 0)</c> is A1 whatever area was read, and a
/// position outside the data is empty.
/// </summary>
/// <remarks>
/// Cells are held as compact arrays, not objects: the typed getters (<see cref="GetDouble"/>,
/// <see cref="GetString"/>, …) allocate nothing but the strings they return, and text that repeats in
/// the workbook becomes one .NET string however many cells hold it. Safe to read from many threads.
/// </remarks>
public sealed class SheetData
{
    private readonly byte[] _kinds;
    private readonly double[] _values;
    private readonly int[]? _formulas;
    private readonly byte[] _text;
    private readonly int[] _ends;
    private readonly string?[] _strings;
    private readonly bool _date1904;

    private SheetData(int firstRow, int firstCol, int rows, int cols, byte[] kinds, double[] values, int[]? formulas, byte[] text, int[] ends, bool date1904)
    {
        FirstRow = firstRow;
        FirstColumn = firstCol;
        RowCount = rows;
        ColumnCount = cols;
        _kinds = kinds;
        _values = values;
        _formulas = formulas;
        _text = text;
        _ends = ends;
        _strings = new string?[ends.Length];
        _date1904 = date1904;
    }

    internal static unsafe SheetData Fill(nint sheet, Native.SheetShape shape, bool withFormulas, bool date1904)
    {
        long n = (long)shape.Rows * shape.Cols;
        if (n > Array.MaxLength) throw new ExcelException($"the sheet has {n} cells, more than .NET can hold in one array; use ReadRows");
        var kinds = GC.AllocateUninitializedArray<byte>((int)n);
        var values = GC.AllocateUninitializedArray<double>((int)n);
        int[]? formulas = withFormulas ? GC.AllocateUninitializedArray<int>((int)n) : null;
        fixed (byte* pk = kinds)
        fixed (double* pv = values)
        fixed (int* pf = formulas)
            Native.Check(Native.excel_sheet_fill(sheet, pk, pv, pf, (nuint)n));
        Native.Check(Native.excel_sheet_strings(sheet, out Native.StringsOut s));
        byte[] text = new ReadOnlySpan<byte>(s.Bytes, (int)s.BytesLen).ToArray();
        int[] ends = new ReadOnlySpan<int>(s.Ends, (int)s.Count).ToArray();
        return new SheetData((int)shape.FirstRow, (int)shape.FirstCol, (int)shape.Rows, (int)shape.Cols, kinds, values, formulas, text, ends, date1904);
    }

    /// <summary>The first row holding data (zero-based); 0 for an empty sheet.</summary>
    public int FirstRow { get; }

    /// <summary>The first column holding data (zero-based); 0 for an empty sheet.</summary>
    public int FirstColumn { get; }

    /// <summary>How many rows the data spans, from <see cref="FirstRow"/>.</summary>
    public int RowCount { get; }

    /// <summary>How many columns the data spans, from <see cref="FirstColumn"/>.</summary>
    public int ColumnCount { get; }

    /// <summary>The last row holding data (zero-based); -1 for an empty sheet.</summary>
    public int LastRow => RowCount == 0 ? -1 : FirstRow + RowCount - 1;

    /// <summary>The last column holding data (zero-based); -1 for an empty sheet.</summary>
    public int LastColumn => ColumnCount == 0 ? -1 : FirstColumn + ColumnCount - 1;

    /// <summary>The area the data covers, or null for an empty sheet.</summary>
    public CellRange? Area => RowCount == 0 ? null : new CellRange(FirstRow, FirstColumn, LastRow, LastColumn);

    private int Index(int row, int col)
    {
        uint r = (uint)(row - FirstRow), c = (uint)(col - FirstColumn);
        return r < (uint)RowCount && c < (uint)ColumnCount ? (int)(r * (uint)ColumnCount + c) : -1;
    }

    /// <summary>What the cell holds.</summary>
    public CellKind GetKind(int row, int col)
    {
        int i = Index(row, col);
        return i < 0 ? CellKind.Empty : (CellKind)_kinds[i];
    }

    /// <summary>True when the cell holds nothing.</summary>
    public bool IsEmpty(int row, int col) => GetKind(row, col) == CellKind.Empty;

    /// <summary>
    /// The cell's number: a number, a date's serial, 1 or 0 for TRUE/FALSE. Throws for text, errors and
    /// empty cells; <see cref="TryGetDouble"/> doesn't.
    /// </summary>
    public double GetDouble(int row, int col) =>
        TryGetDouble(row, col, out double v) ? v : throw Wrong(row, col, "a number");

    /// <summary>The cell's number, if it holds a number, date or TRUE/FALSE.</summary>
    public bool TryGetDouble(int row, int col, out double value)
    {
        int i = Index(row, col);
        if (i >= 0 && (CellKind)_kinds[i] is CellKind.Number or CellKind.Date or CellKind.Boolean)
        {
            value = _values[i];
            return true;
        }
        value = 0;
        return false;
    }

    /// <summary>The cell's text, or null when it isn't text.</summary>
    public string? GetString(int row, int col)
    {
        int i = Index(row, col);
        return i >= 0 && _kinds[i] == (byte)CellKind.Text ? Str((int)_values[i]) : null;
    }

    /// <summary>The cell's TRUE/FALSE. Throws for anything else.</summary>
    public bool GetBoolean(int row, int col)
    {
        int i = Index(row, col);
        return i >= 0 && _kinds[i] == (byte)CellKind.Boolean ? _values[i] != 0 : throw Wrong(row, col, "TRUE or FALSE");
    }

    /// <summary>The cell's date and time. Works on date cells and plain numbers; throws for anything else.</summary>
    public DateTime GetDateTime(int row, int col)
    {
        int i = Index(row, col);
        if (i >= 0 && (CellKind)_kinds[i] is CellKind.Date or CellKind.Number)
            return ExcelDate.FromSerial(_values[i], _date1904);
        throw Wrong(row, col, "a date");
    }

    /// <summary>The cell's error, or null when it isn't one.</summary>
    public CellError? GetError(int row, int col)
    {
        int i = Index(row, col);
        return i >= 0 && _kinds[i] == (byte)CellKind.Error ? (CellError)(byte)_values[i] : null;
    }

    /// <summary>
    /// The cell's formula as Excel shows it (starting with <c>=</c>), or null. Only sheets read with
    /// <c>formulas: true</c> have them.
    /// </summary>
    public string? GetFormula(int row, int col)
    {
        int i = Index(row, col);
        if (i < 0 || _formulas is null || _formulas[i] < 0) return null;
        return Str(_formulas[i]);
    }

    /// <summary>
    /// The cell as an object: null, <see cref="double"/>, <see cref="string"/>, <see cref="bool"/>,
    /// <see cref="DateTime"/> or <see cref="CellError"/>. A formula cell gives its last calculated
    /// value. A date too far out for <see cref="DateTime"/> stays a double.
    /// </summary>
    public object? GetValue(int row, int col)
    {
        int i = Index(row, col);
        return i < 0 ? null : Box(i);
    }

    /// <summary>The cell as an object, as <see cref="GetValue"/>.</summary>
    public object? this[int row, int col] => GetValue(row, col);

    /// <summary>The cell named, such as <c>"B2"</c>, as <see cref="GetValue"/>.</summary>
    public object? this[string cell]
    {
        get
        {
            var (r, c) = Cells.Parse(cell);
            return GetValue(r, c);
        }
    }

    private object? Box(int i) => (CellKind)_kinds[i] switch
    {
        CellKind.Empty => null,
        CellKind.Number => _values[i],
        CellKind.Text => Str((int)_values[i]),
        CellKind.Boolean => _values[i] != 0,
        CellKind.Date => ExcelDate.TryFromSerial(_values[i], _date1904, out DateTime d) ? d : _values[i],
        _ => (CellError)(byte)_values[i],
    };

    private string Str(int index)
    {
        string? s = _strings[index];
        if (s is null)
        {
            int start = index == 0 ? 0 : _ends[index - 1];
            s = Encoding.UTF8.GetString(_text, start, _ends[index] - start);
            _strings[index] = s;
        }
        return s;
    }

    /// <summary>
    /// The cells as a grid from A1 to the last row and column holding data, as
    /// <see cref="GetValue"/> gives them: <c>grid[0, 0]</c> is A1.
    /// </summary>
    public object?[,] ToArray()
    {
        var grid = new object?[LastRow + 1, LastColumn + 1];
        for (int r = 0; r < RowCount; r++)
            for (int c = 0; c < ColumnCount; c++)
                grid[FirstRow + r, FirstColumn + c] = Box(r * ColumnCount + c);
        return grid;
    }

    /// <summary>Each row from the first holding data, as values from <see cref="FirstColumn"/> to <see cref="LastColumn"/>.</summary>
    public IEnumerable<object?[]> Rows()
    {
        for (int r = 0; r < RowCount; r++)
        {
            var row = new object?[ColumnCount];
            for (int c = 0; c < ColumnCount; c++) row[c] = Box(r * ColumnCount + c);
            yield return row;
        }
    }

    /// <summary>
    /// The data as a <see cref="System.Data.DataTable"/>, its first row the column names when
    /// <paramref name="header"/> is true (blank or repeated names get <c>Column1</c>, <c>Column2</c>, …).
    /// Each column gets one type: double for numbers, DateTime for dates, bool for TRUE/FALSE, string
    /// for text; a column mixing kinds is object. Empty cells are DBNull.
    /// </summary>
    public System.Data.DataTable ToDataTable(bool header = true)
    {
        var table = new System.Data.DataTable();
        int firstData = header ? 1 : 0;
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (int c = 0; c < ColumnCount; c++)
        {
            string? name = header && RowCount > 0 ? GetValue(FirstRow, FirstColumn + c)?.ToString() : null;
            if (string.IsNullOrWhiteSpace(name) || !used.Add(name))
            {
                int n = c + 1;
                do name = "Column" + n++; while (!used.Add(name));
            }
            CellKind kind = CellKind.Empty;
            bool mixed = false;
            for (int r = firstData; r < RowCount && !mixed; r++)
            {
                var k = (CellKind)_kinds[r * ColumnCount + c];
                if (k == CellKind.Empty) continue;
                if (kind == CellKind.Empty) kind = k;
                else if (k != kind) mixed = true;
            }
            Type type = mixed ? typeof(object) : kind switch
            {
                CellKind.Number => typeof(double),
                CellKind.Date => typeof(DateTime),
                CellKind.Boolean => typeof(bool),
                CellKind.Text => typeof(string),
                _ => typeof(object),
            };
            table.Columns.Add(name, type);
        }
        table.BeginLoadData();
        var values = new object[ColumnCount];
        for (int r = firstData; r < RowCount; r++)
        {
            for (int c = 0; c < ColumnCount; c++)
            {
                object? v = Box(r * ColumnCount + c);
                // A date too far out for DateTime stays a double, which a DateTime column can't take.
                values[c] = v is null || (v is double && table.Columns[c].DataType == typeof(DateTime)) ? DBNull.Value : v;
            }
            table.Rows.Add(values);
        }
        table.EndLoadData();
        return table;
    }

    private InvalidCastException Wrong(int row, int col, string wanted) =>
        new($"{Cells.Name(row, col)} holds {Describe(GetKind(row, col))}, not {wanted}");

    internal static string Describe(CellKind k) => k switch
    {
        CellKind.Empty => "nothing",
        CellKind.Number => "a number",
        CellKind.Text => "text",
        CellKind.Boolean => "TRUE/FALSE",
        CellKind.Date => "a date",
        _ => "an error",
    };
}
