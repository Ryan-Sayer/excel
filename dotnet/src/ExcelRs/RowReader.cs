using System;
using System.Text;

namespace ExcelRs;

/// <summary>
/// Reads a sheet one row at a time, from <see cref="Workbook.ReadRows(string?)"/>. Call
/// <see cref="Read"/> to move to each row, then the getters with a zero-based column.
/// </summary>
/// <remarks>
/// Rows come in batches from the native reader, and the getters read straight from its memory: nothing
/// is allocated per cell except the strings you ask for. Rows with no cells are skipped;
/// <see cref="RowIndex"/> says which row you are on. Not thread-safe; dispose it when done.
/// </remarks>
public sealed unsafe class RowReader : IDisposable
{
    private const int BatchCells = 1 << 16;

    private readonly RowsHandle _handle;
    private readonly bool _date1904;
    private Native.RowBatch _batch;
    private int _row = -1;
    private int _start, _end;
    /// <summary>Column → position in the batch for the current row, or -1.</summary>
    private int[] _map = new int[64];
    private int _fieldCount;
    private bool _done;

    internal RowReader(RowsHandle handle, bool date1904)
    {
        _handle = handle;
        _date1904 = date1904;
        Array.Fill(_map, -1);
    }

    /// <summary>The sheet row you are on, zero-based (row 1 in Excel is 0).</summary>
    public int RowIndex { get; private set; } = -1;

    /// <summary>The number of columns up to and including the row's last cell with something in it.</summary>
    public int FieldCount => _fieldCount;

    /// <summary>Moves to the next row with cells; false at the end of the sheet.</summary>
    public bool Read()
    {
        // Clear the previous row's columns from the map.
        for (int i = _start; i < _end; i++) _map[_batch.Cols[i]] = -1;
        if (_done) return false;
        _row++;
        if (_row >= (int)_batch.Rows)
        {
            Native.Check(Native.excel_rows_next(_handle, BatchCells, out _batch));
            _row = 0;
            if (_batch.Rows == 0)
            {
                _done = true;
                _start = _end = 0;
                _fieldCount = 0;
                return false;
            }
        }
        _start = _row == 0 ? 0 : (int)_batch.RowEnd[_row - 1];
        _end = (int)_batch.RowEnd[_row];
        RowIndex = (int)_batch.RowIndex[_row];
        int last = _end > _start ? _batch.Cols[_end - 1] : -1;
        _fieldCount = last + 1;
        if (last >= _map.Length)
        {
            int old = _map.Length;
            Array.Resize(ref _map, Math.Max(last + 1, old * 2));
            _map.AsSpan(old).Fill(-1);
        }
        for (int i = _start; i < _end; i++) _map[_batch.Cols[i]] = i;
        return true;
    }

    private int At(int col) => (uint)col < (uint)_fieldCount ? _map[col] : -1;

    /// <summary>What the cell in this column holds.</summary>
    public CellKind GetKind(int col)
    {
        int i = At(col);
        return i < 0 ? CellKind.Empty : (CellKind)_batch.Kinds[i];
    }

    /// <summary>True when the cell is empty.</summary>
    public bool IsEmpty(int col) => At(col) < 0;

    /// <summary>The cell's number (a number, a date's serial, or 1/0 for TRUE/FALSE). Throws for anything else.</summary>
    public double GetDouble(int col) => TryGetDouble(col, out double v) ? v : throw Wrong(col, "a number");

    /// <summary>The cell's number, if it holds a number, a date or TRUE/FALSE.</summary>
    public bool TryGetDouble(int col, out double value)
    {
        int i = At(col);
        if (i >= 0 && (CellKind)_batch.Kinds[i] is CellKind.Number or CellKind.Date or CellKind.Boolean)
        {
            value = _batch.Values[i];
            return true;
        }
        value = 0;
        return false;
    }

    /// <summary>The cell's text, or null when it isn't text. Makes a new string each call.</summary>
    public string? GetString(int col)
    {
        int i = At(col);
        if (i < 0 || _batch.Kinds[i] != (byte)CellKind.Text) return null;
        int s = (int)_batch.Values[i];
        int start = s == 0 ? 0 : (int)_batch.Strings.Ends[s - 1];
        return Encoding.UTF8.GetString(_batch.Strings.Bytes + start, (int)_batch.Strings.Ends[s] - start);
    }

    /// <summary>The cell's text as UTF-8 bytes, without making a string. Valid until the next <see cref="Read"/>; empty when it isn't text.</summary>
    public ReadOnlySpan<byte> GetUtf8(int col)
    {
        int i = At(col);
        if (i < 0 || _batch.Kinds[i] != (byte)CellKind.Text) return default;
        int s = (int)_batch.Values[i];
        int start = s == 0 ? 0 : (int)_batch.Strings.Ends[s - 1];
        return new ReadOnlySpan<byte>(_batch.Strings.Bytes + start, (int)_batch.Strings.Ends[s] - start);
    }

    /// <summary>The cell's TRUE/FALSE. Throws for anything else.</summary>
    public bool GetBoolean(int col)
    {
        int i = At(col);
        return i >= 0 && _batch.Kinds[i] == (byte)CellKind.Boolean ? _batch.Values[i] != 0 : throw Wrong(col, "TRUE or FALSE");
    }

    /// <summary>The cell's date and time; works on date cells and plain numbers.</summary>
    public DateTime GetDateTime(int col)
    {
        int i = At(col);
        if (i >= 0 && (CellKind)_batch.Kinds[i] is CellKind.Date or CellKind.Number)
            return ExcelDate.FromSerial(_batch.Values[i], _date1904);
        throw Wrong(col, "a date");
    }

    /// <summary>The cell's error, or null.</summary>
    public CellError? GetError(int col)
    {
        int i = At(col);
        return i >= 0 && _batch.Kinds[i] == (byte)CellKind.Error ? (CellError)(byte)_batch.Values[i] : null;
    }

    /// <summary>The cell as an object, as <see cref="SheetData.GetValue"/> gives it.</summary>
    public object? GetValue(int col)
    {
        int i = At(col);
        if (i < 0) return null;
        double v = _batch.Values[i];
        return (CellKind)_batch.Kinds[i] switch
        {
            CellKind.Number => v,
            CellKind.Text => GetString(col),
            CellKind.Boolean => v != 0,
            CellKind.Date => ExcelDate.TryFromSerial(v, _date1904, out DateTime d) ? d : v,
            CellKind.Error => (CellError)(byte)v,
            _ => null,
        };
    }

    /// <summary>The row's values from column A to its last cell.</summary>
    public object?[] GetValues()
    {
        var values = new object?[_fieldCount];
        for (int c = 0; c < values.Length; c++) values[c] = GetValue(c);
        return values;
    }

    private InvalidCastException Wrong(int col, string wanted) =>
        new($"{Cells.Name(RowIndex, col)} holds {SheetData.Describe(GetKind(col))}, not {wanted}");

    /// <summary>Frees the reader.</summary>
    public void Dispose()
    {
        _done = true;
        _batch = default;
        _start = _end = 0;
        _handle.Dispose();
    }
}
