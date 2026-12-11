using System;
using System.Runtime.InteropServices;
using System.Text;

namespace ExcelRs;

/// <summary>The calls into the native library (dotnet/native in the repository).</summary>
internal static unsafe partial class Native
{
    private const string Lib = "excel_native";

    // Every handle is an opaque pointer owned by a SafeHandle (or a try/finally) on this side.

    [LibraryImport(Lib)] internal static partial nuint excel_last_error(byte* buf, nuint cap);
    [LibraryImport(Lib)] internal static partial uint excel_native_version();

    [LibraryImport(Lib)] internal static partial byte* excel_blob_data(nint blob, out nuint len);
    [LibraryImport(Lib)] internal static partial void excel_blob_free(nint blob);

    [LibraryImport(Lib)]
    internal static partial int excel_book_open(byte* path, nuint pathLen, byte* data, nuint dataLen, byte* password, nuint passwordLen, out nint book);
    [LibraryImport(Lib)] internal static partial void excel_book_free(nint book);
    [LibraryImport(Lib)] internal static partial int excel_book_info(BookHandle book, out nint blob);
    [LibraryImport(Lib)] internal static partial int excel_book_tables(BookHandle book, out nint blob);
    [LibraryImport(Lib)] internal static partial int excel_book_merged(BookHandle book, byte* sheet, nuint sheetLen, out nint blob);

    [LibraryImport(Lib)]
    internal static partial int excel_sheet_read(BookHandle book, byte* name, nuint nameLen, byte* area, nuint areaLen, int table, int formulas, out nint sheet, out SheetShape shape);
    [LibraryImport(Lib)] internal static partial int excel_sheet_fill(nint sheet, byte* kinds, double* values, int* formulas, nuint len);
    [LibraryImport(Lib)] internal static partial int excel_sheet_strings(nint sheet, out StringsOut strings);
    [LibraryImport(Lib)] internal static partial int excel_sheet_is_1904(nint sheet);
    [LibraryImport(Lib)] internal static partial void excel_sheet_free(nint sheet);

    [LibraryImport(Lib)] internal static partial int excel_rows_open(BookHandle book, byte* name, nuint nameLen, out nint reader);
    [LibraryImport(Lib)] internal static partial int excel_rows_next(RowsHandle reader, nuint maxCells, out RowBatch batch);
    [LibraryImport(Lib)] internal static partial void excel_rows_free(nint reader);

    [LibraryImport(Lib)] internal static partial nint excel_writer_new();
    [LibraryImport(Lib)] internal static partial void excel_writer_free(nint writer);
    [LibraryImport(Lib)] internal static partial int excel_writer_add_sheet(WriterHandle w, byte* name, nuint nameLen, out uint id);
    [LibraryImport(Lib)] internal static partial int excel_writer_add_format(WriterHandle w, FormatSpec* spec, out uint id);
    [LibraryImport(Lib)]
    internal static partial int excel_writer_write_cells(WriterHandle w, uint sheet, nuint count, uint* rows, ushort* cols, byte* kinds, double* values, uint* formats, byte* text, nuint textLen, uint* textEnds, nuint textCount);
    [LibraryImport(Lib)]
    internal static partial int excel_writer_formula(WriterHandle w, uint sheet, uint row, ushort col, byte* formula, nuint formulaLen, uint format, int dynamic, byte kind, double value, byte* text, nuint textLen);
    [LibraryImport(Lib)] internal static partial int excel_writer_sheet_set(WriterHandle w, uint sheet, int what, uint a, uint b, uint c, double x);
    [LibraryImport(Lib)] internal static partial int excel_writer_sheet_area(WriterHandle w, uint sheet, int what, byte* area, nuint areaLen);
    [LibraryImport(Lib)]
    internal static partial int excel_writer_add_table(WriterHandle w, uint sheet, byte* area, nuint areaLen, byte* name, nuint nameLen, byte* columns, nuint columnsLen, byte* style, nuint styleLen, int filter);
    [LibraryImport(Lib)] internal static partial int excel_writer_book_set(WriterHandle w, int what, byte* a, nuint aLen, byte* b, nuint bLen);
    [LibraryImport(Lib)]
    internal static partial int excel_writer_save(WriterHandle w, byte* path, nuint pathLen, int format, byte* password, nuint passwordLen, out nint blob);

    [LibraryImport(Lib)]
    internal static partial int excel_editor_open(byte* path, nuint pathLen, byte* data, nuint dataLen, byte* password, nuint passwordLen, out nint editor);
    [LibraryImport(Lib)] internal static partial void excel_editor_free(nint editor);
    [LibraryImport(Lib)]
    internal static partial int excel_editor_set_cell(EditorHandle e, byte* sheet, nuint sheetLen, uint row, ushort col, byte kind, double value, byte* text, nuint textLen);
    [LibraryImport(Lib)] internal static partial int excel_editor_append(EditorHandle e, byte* table, nuint tableLen, byte* rows, nuint rowsLen);
    [LibraryImport(Lib)] internal static partial int excel_editor_tables(EditorHandle e, out nint blob);
    [LibraryImport(Lib)] internal static partial int excel_editor_has_password(EditorHandle e);
    [LibraryImport(Lib)] internal static partial int excel_editor_remove_password(EditorHandle e);
    [LibraryImport(Lib)]
    internal static partial int excel_editor_save(EditorHandle e, byte* path, nuint pathLen, byte* password, nuint passwordLen, out nint blob);

    [StructLayout(LayoutKind.Sequential)]
    internal struct SheetShape
    {
        public uint FirstRow, FirstCol, Rows, Cols;
    }

    [StructLayout(LayoutKind.Sequential)]
    internal struct StringsOut
    {
        public byte* Bytes;
        public nuint BytesLen;
        public uint* Ends;
        public nuint Count;
    }

    [StructLayout(LayoutKind.Sequential)]
    internal struct RowBatch
    {
        public nuint Rows;
        public uint* RowIndex;
        public uint* RowEnd;
        public nuint Cells;
        public ushort* Cols;
        public byte* Kinds;
        public double* Values;
        public StringsOut Strings;
    }

    [StructLayout(LayoutKind.Sequential)]
    internal struct FormatSpec
    {
        public uint Flags;
        public byte* Font;
        public nuint FontLen;
        public double FontSize;
        public int FontColor;
        public int Fill;
        public byte* NumFormat;
        public nuint NumFormatLen;
        public int Align;
        public int VAlign;
        public int Indent;
        public int Border;
        public int BorderTop;
        public int BorderBottom;
        public int BorderLeft;
        public int BorderRight;
        public int BorderColor;
    }

    /// <summary>Throws the exception for a failed call's status.</summary>
    internal static void Check(int status)
    {
        if (status != 0) Throw(status);
    }

    private static void Throw(int status)
    {
        string message = LastError();
        throw status switch
        {
            2 => new System.IO.IOException(message),
            3 => new SheetNotFoundException(message),
            4 => new PasswordRequiredException(message),
            5 => new WrongPasswordException(message),
            6 => new ArgumentException(message),
            8 => new System.IO.FileNotFoundException(message),
            _ => new ExcelException(message),
        };
    }

    private static string LastError()
    {
        Span<byte> buf = stackalloc byte[512];
        nuint n;
        fixed (byte* p = buf) n = excel_last_error(p, (nuint)buf.Length);
        if ((int)n <= buf.Length) return Encoding.UTF8.GetString(buf[..(int)n]);
        var big = new byte[(int)n];
        fixed (byte* p = big) excel_last_error(p, n);
        return Encoding.UTF8.GetString(big);
    }

    /// <summary>Copies a blob's bytes out and frees it.</summary>
    internal static byte[] TakeBlob(nint blob)
    {
        try
        {
            byte* p = excel_blob_data(blob, out nuint len);
            return new ReadOnlySpan<byte>(p, (int)len).ToArray();
        }
        finally
        {
            excel_blob_free(blob);
        }
    }
}

/// <summary>Text as UTF-8 for a native call, on the stack when short.</summary>
internal ref struct Utf8
{
    private byte[]? _rented;
    public readonly Span<byte> Bytes;
    public readonly bool IsNull;

    public Utf8(string? s, Span<byte> scratch)
    {
        _rented = null;
        IsNull = s is null;
        if (s is null)
        {
            Bytes = default;
            return;
        }
        int max = Encoding.UTF8.GetMaxByteCount(s.Length);
        Span<byte> target = max <= scratch.Length ? scratch : (_rented = System.Buffers.ArrayPool<byte>.Shared.Rent(max));
        int n = Encoding.UTF8.GetBytes(s, target);
        Bytes = target[..n];
    }

    public readonly nuint Length => (nuint)Bytes.Length;

    public void Dispose()
    {
        if (_rented is not null) System.Buffers.ArrayPool<byte>.Shared.Return(_rented);
        _rented = null;
    }
}

/// <summary>Reads the simple records native blobs carry.</summary>
internal ref struct BlobReader
{
    private ReadOnlySpan<byte> _rest;

    public BlobReader(ReadOnlySpan<byte> bytes) => _rest = bytes;

    public uint U32()
    {
        uint v = System.Buffers.Binary.BinaryPrimitives.ReadUInt32LittleEndian(_rest);
        _rest = _rest[4..];
        return v;
    }

    public int I32() => (int)U32();

    public string Str()
    {
        int n = (int)U32();
        string s = Encoding.UTF8.GetString(_rest[..n]);
        _rest = _rest[n..];
        return s;
    }

    public CellRange Area() => new((int)U32(), (int)U32(), (int)U32(), (int)U32());
}

/// <summary>Builds the simple records native calls read.</summary>
internal sealed class BlobWriter
{
    private readonly System.IO.MemoryStream _ms = new();

    public BlobWriter U32(uint v)
    {
        Span<byte> b = stackalloc byte[4];
        System.Buffers.Binary.BinaryPrimitives.WriteUInt32LittleEndian(b, v);
        _ms.Write(b);
        return this;
    }

    public BlobWriter U8(byte v)
    {
        _ms.WriteByte(v);
        return this;
    }

    public BlobWriter F64(double v)
    {
        Span<byte> b = stackalloc byte[8];
        System.Buffers.Binary.BinaryPrimitives.WriteDoubleLittleEndian(b, v);
        _ms.Write(b);
        return this;
    }

    public BlobWriter Str(string? s)
    {
        s ??= "";
        byte[] bytes = Encoding.UTF8.GetBytes(s);
        U32((uint)bytes.Length);
        _ms.Write(bytes);
        return this;
    }

    public ReadOnlySpan<byte> Span => _ms.GetBuffer().AsSpan(0, (int)_ms.Length);
}

internal sealed class BookHandle : SafeHandle
{
    public BookHandle() : base(0, true) { }
    internal BookHandle(nint h) : base(0, true) => SetHandle(h);
    public override bool IsInvalid => handle == 0;
    protected override bool ReleaseHandle()
    {
        Native.excel_book_free(handle);
        return true;
    }
}

internal sealed class RowsHandle : SafeHandle
{
    public RowsHandle() : base(0, true) { }
    internal RowsHandle(nint h) : base(0, true) => SetHandle(h);
    public override bool IsInvalid => handle == 0;
    protected override bool ReleaseHandle()
    {
        Native.excel_rows_free(handle);
        return true;
    }
}

internal sealed class WriterHandle : SafeHandle
{
    public WriterHandle() : base(0, true) { }
    internal WriterHandle(nint h) : base(0, true) => SetHandle(h);
    public override bool IsInvalid => handle == 0;
    protected override bool ReleaseHandle()
    {
        Native.excel_writer_free(handle);
        return true;
    }
}

internal sealed class EditorHandle : SafeHandle
{
    public EditorHandle() : base(0, true) { }
    internal EditorHandle(nint h) : base(0, true) => SetHandle(h);
    public override bool IsInvalid => handle == 0;
    protected override bool ReleaseHandle()
    {
        Native.excel_editor_free(handle);
        return true;
    }
}
