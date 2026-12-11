using System;
using System.Collections.Generic;
using System.IO;

namespace ExcelRs;

/// <summary>
/// A workbook opened to change in place: append rows to tables and set cells, keeping everything else
/// in the file exactly as it was (formats, charts, macros, pivot tables). Only <c>.xlsx</c> and
/// <c>.xlsm</c> files can be edited.
/// </summary>
/// <remarks>
/// Nothing changes until you save. A workbook opened with a password is locked with it again on saving,
/// unless you call <see cref="RemovePassword"/>.
/// </remarks>
public sealed unsafe class Editor : IDisposable
{
    private readonly EditorHandle _handle;

    private Editor(nint h) => _handle = new EditorHandle(h);

    /// <summary>Opens a workbook file for editing.</summary>
    public static Editor Open(string path, string? password = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        Span<byte> s1 = stackalloc byte[512], s2 = stackalloc byte[128];
        using var p = new Utf8(Path.GetFullPath(path), s1);
        using var pw = new Utf8(password, s2);
        nint h;
        fixed (byte* pp = p.Bytes, ppw = pw.Bytes)
            Native.Check(Native.excel_editor_open(pp, p.Length, null, 0, pw.IsNull ? null : ppw, pw.Length, out h));
        return new Editor(h);
    }

    /// <summary>Opens a workbook from its bytes for editing.</summary>
    public static Editor Open(ReadOnlySpan<byte> data, string? password = null)
    {
        Span<byte> s2 = stackalloc byte[128];
        using var pw = new Utf8(password, s2);
        nint h;
        fixed (byte* pd = data, ppw = pw.Bytes)
            Native.Check(Native.excel_editor_open(null, 0, pd, (nuint)data.Length, pw.IsNull ? null : ppw, pw.Length, out h));
        return new Editor(h);
    }

    /// <summary>The tables as they were when the file was opened.</summary>
    public IReadOnlyList<TableInfo> Tables()
    {
        Native.Check(Native.excel_editor_tables(_handle, out nint blob));
        return Workbook.ReadTables(Native.TakeBlob(blob));
    }

    /// <summary>True when the workbook was opened with a password (and will be locked with it again).</summary>
    public bool HasPassword => Native.excel_editor_has_password(_handle) != 0;

    /// <summary>Saves without a password from now on.</summary>
    public void RemovePassword() => Native.Check(Native.excel_editor_remove_password(_handle));

    private static (byte Kind, double Value, string? Text) Split(object? value) => value switch
    {
        null => (0, 0, null),
        string s => (2, 0, s),
        bool b => (3, b ? 1 : 0, null),
        DateTime d => (4, ExcelDate.ToSerial(d), null),
        DateOnly d => (4, ExcelDate.ToSerial(d), null),
        TimeOnly t => (4, ExcelDate.ToSerial(t), null),
        Formula f => (8, 0, f.Text),
        IConvertible c => (1, c.ToDouble(System.Globalization.CultureInfo.InvariantCulture), null),
        _ => throw new ArgumentException($"cannot write a {value.GetType().Name} to a cell", nameof(value)),
    };

    /// <summary>
    /// Sets one cell, keeping its format. The value is null (empties it), a number, string, bool,
    /// <see cref="DateTime"/> (written as a number: give the cell a date format) or <see cref="Formula"/>.
    /// </summary>
    public Editor SetCell(string sheet, int row, int col, object? value)
    {
        var (kind, v, text) = Split(value);
        Span<byte> s1 = stackalloc byte[128], s2 = stackalloc byte[256];
        using var sh = new Utf8(sheet, s1);
        using var t = new Utf8(text, s2);
        fixed (byte* ps = sh.Bytes, pt = t.Bytes)
            Native.Check(Native.excel_editor_set_cell(_handle, ps, sh.Length, (uint)row, (ushort)col, kind, v, t.IsNull ? null : pt, t.Length));
        return this;
    }

    /// <summary>Sets the cell named, such as <c>"B2"</c>.</summary>
    public Editor SetCell(string sheet, string cell, object? value)
    {
        var (r, c) = Cells.Parse(cell);
        return SetCell(sheet, r, c, value);
    }

    /// <summary>
    /// Adds a row to the bottom of a table. <paramref name="row"/> maps column headings (any case) to
    /// values; columns left out take the column's calculated formula, or stay empty. New cells take the
    /// style of the row above, and the table grows to take the row in.
    /// </summary>
    public Editor Append(string table, IReadOnlyDictionary<string, object?> row) => AppendRows(table, new[] { row });

    /// <summary>Adds several rows to a table, in order.</summary>
    public Editor AppendRows(string table, IEnumerable<IReadOnlyDictionary<string, object?>> rows)
    {
        var list = new List<IReadOnlyDictionary<string, object?>>(rows);
        var enc = new BlobWriter().U32((uint)list.Count);
        foreach (var row in list)
        {
            enc.U32((uint)row.Count);
            foreach (var (heading, value) in row)
            {
                var (kind, v, text) = Split(value);
                enc.Str(heading).U8(kind).F64(v).Str(text);
            }
        }
        Span<byte> s1 = stackalloc byte[256];
        using var t = new Utf8(table, s1);
        ReadOnlySpan<byte> bytes = enc.Span;
        fixed (byte* pt = t.Bytes, pr = bytes)
            Native.Check(Native.excel_editor_append(_handle, pt, t.Length, pr, (nuint)bytes.Length));
        return this;
    }

    /// <summary>Saves to a file. A <paramref name="password"/> locks it with that password.</summary>
    public void Save(string path, string? password = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        SaveTo(Path.GetFullPath(path), password);
    }

    /// <summary>The edited workbook as bytes.</summary>
    public byte[] ToBytes(string? password = null) => SaveTo(null, password)!;

    private byte[]? SaveTo(string? path, string? password)
    {
        Span<byte> s1 = stackalloc byte[512], s2 = stackalloc byte[128];
        using var p = new Utf8(path, s1);
        using var pw = new Utf8(password, s2);
        nint blob;
        fixed (byte* pp = p.Bytes, ppw = pw.Bytes)
            Native.Check(Native.excel_editor_save(_handle, p.IsNull ? null : pp, p.Length, pw.IsNull ? null : ppw, pw.Length, out blob));
        return path is null ? Native.TakeBlob(blob) : null;
    }

    /// <summary>Frees the editor.</summary>
    public void Dispose() => _handle.Dispose();
}
