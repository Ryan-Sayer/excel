using System;
using System.Collections.Generic;

namespace ExcelRs;

/// <summary>Something about a workbook went wrong.</summary>
public class ExcelException : Exception
{
    /// <summary>Makes one with a message.</summary>
    public ExcelException(string message) : base(message) { }
}

/// <summary>No sheet or table has that name or position.</summary>
public sealed class SheetNotFoundException : ExcelException
{
    /// <summary>Makes one with a message.</summary>
    public SheetNotFoundException(string message) : base(message) { }
}

/// <summary>The workbook is encrypted: open it with a password.</summary>
public sealed class PasswordRequiredException : ExcelException
{
    /// <summary>Makes one with a message.</summary>
    public PasswordRequiredException(string message) : base(message) { }
}

/// <summary>The password does not open the workbook.</summary>
public sealed class WrongPasswordException : ExcelException
{
    /// <summary>Makes one with a message.</summary>
    public WrongPasswordException(string message) : base(message) { }
}

/// <summary>What a cell holds.</summary>
public enum CellKind : byte
{
    /// <summary>Nothing.</summary>
    Empty = 0,
    /// <summary>A number.</summary>
    Number = 1,
    /// <summary>Text.</summary>
    Text = 2,
    /// <summary>TRUE or FALSE.</summary>
    Boolean = 3,
    /// <summary>A date, time or both: a number with a date format.</summary>
    Date = 4,
    /// <summary>An error such as <c>#N/A</c>.</summary>
    Error = 5,
}

/// <summary>An error value in a cell. <see cref="CellErrors.ToText"/> gives the text Excel shows.</summary>
public enum CellError : byte
{
    /// <summary><c>#NULL!</c></summary>
    Null,
    /// <summary><c>#DIV/0!</c></summary>
    Div0,
    /// <summary><c>#VALUE!</c></summary>
    Value,
    /// <summary><c>#REF!</c></summary>
    Ref,
    /// <summary><c>#NAME?</c></summary>
    Name,
    /// <summary><c>#NUM!</c></summary>
    Num,
    /// <summary><c>#N/A</c></summary>
    NotAvailable,
    /// <summary><c>#GETTING_DATA</c></summary>
    GettingData,
    /// <summary><c>#SPILL!</c></summary>
    Spill,
    /// <summary><c>#CALC!</c></summary>
    Calc,
    /// <summary><c>#FIELD!</c></summary>
    Field,
    /// <summary><c>#BLOCKED!</c></summary>
    Blocked,
    /// <summary><c>#CONNECT!</c></summary>
    Connect,
    /// <summary><c>#BUSY!</c></summary>
    Busy,
    /// <summary><c>#UNKNOWN!</c></summary>
    Unknown,
    /// <summary><c>#EXTERNAL!</c></summary>
    External,
    /// <summary><c>#PYTHON!</c></summary>
    Python,
}

/// <summary>Helpers for <see cref="CellError"/>.</summary>
public static class CellErrors
{
    private static readonly string[] Texts =
    {
        "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA", "#SPILL!", "#CALC!",
        "#FIELD!", "#BLOCKED!", "#CONNECT!", "#BUSY!", "#UNKNOWN!", "#EXTERNAL!", "#PYTHON!",
    };

    /// <summary>The text Excel shows, such as <c>#N/A</c>.</summary>
    public static string ToText(this CellError e) => (uint)e < Texts.Length ? Texts[(int)e] : "#UNKNOWN!";

    /// <summary>Reads the text Excel shows (<c>#N/A</c>) back into the error.</summary>
    public static bool TryParse(string text, out CellError error)
    {
        int i = Array.IndexOf(Texts, text.ToUpperInvariant());
        error = (CellError)Math.Max(i, 0);
        return i >= 0;
    }
}

/// <summary>The kind of file a workbook is, worked out from its contents.</summary>
public enum FileFormat
{
    /// <summary>.xlsx or .xlsm.</summary>
    Xlsx = 0,
    /// <summary>.xls (Excel 5.0 to 2003).</summary>
    Xls = 1,
    /// <summary>CSV or TSV text.</summary>
    Csv = 2,
    /// <summary>.xlsb.</summary>
    Xlsb = 3,
    /// <summary>OpenDocument .ods.</summary>
    Ods = 4,
}

/// <summary>Whether a sheet's tab shows.</summary>
public enum SheetVisibility
{
    /// <summary>Shown.</summary>
    Visible,
    /// <summary>Hidden; Excel's Unhide brings it back.</summary>
    Hidden,
    /// <summary>Hidden so that only code can show it.</summary>
    VeryHidden,
}

/// <summary>What a sheet is. Only worksheets have cells.</summary>
public enum SheetKind
{
    /// <summary>A grid of cells.</summary>
    Worksheet,
    /// <summary>A sheet that is one chart.</summary>
    Chart,
    /// <summary>An Excel 5 dialog sheet.</summary>
    Dialog,
    /// <summary>An Excel 4 macro sheet.</summary>
    Macro,
    /// <summary>A VBA module (old .xls files).</summary>
    Module,
}

/// <summary>A sheet's name, visibility and kind.</summary>
public sealed record SheetInfo(string Name, SheetVisibility Visibility, SheetKind Kind);

/// <summary>A defined name (Formulas › Name Manager).</summary>
/// <param name="Name">The name.</param>
/// <param name="RefersTo">What it refers to, such as <c>Data!$B$2:$B$9</c>.</param>
/// <param name="Sheet">The position of the sheet a local name belongs to; null for a workbook name.</param>
/// <param name="Hidden">Whether Excel hides it.</param>
public sealed record DefinedName(string Name, string RefersTo, int? Sheet, bool Hidden);

/// <summary>A rectangle of cells, zero-based and inclusive: A1:B2 is (0, 0, 1, 1).</summary>
public readonly record struct CellRange(int FirstRow, int FirstColumn, int LastRow, int LastColumn)
{
    /// <summary>The area as Excel writes it, such as <c>A1:D20</c>.</summary>
    public override string ToString() =>
        FirstRow == LastRow && FirstColumn == LastColumn
            ? Cells.Name(FirstRow, FirstColumn)
            : Cells.Name(FirstRow, FirstColumn) + ":" + Cells.Name(LastRow, LastColumn);
}

/// <summary>An Excel table (Insert › Table).</summary>
/// <param name="Name">The table's name.</param>
/// <param name="Sheet">The sheet it is on.</param>
/// <param name="Area">The cells it covers, header and totals included.</param>
/// <param name="Columns">The column headings.</param>
/// <param name="HeaderRows">1 when the table has a header row.</param>
/// <param name="TotalsRows">1 when the table has a totals row.</param>
public sealed record TableInfo(string Name, string Sheet, CellRange Area, IReadOnlyList<string> Columns, int HeaderRows, int TotalsRows);

/// <summary>A formula, for <see cref="Editor"/>: the cell gets the formula rather than the text.</summary>
/// <param name="Text">The formula as typed in Excel, such as <c>=SUM(A1:A3)</c>.</param>
public sealed record Formula(string Text);

/// <summary>Cell names: A1 to positions and back.</summary>
public static class Cells
{
    /// <summary>A zero-based column as letters: 0 is A, 26 is AA.</summary>
    public static string ColumnName(int col)
    {
        Span<char> buf = stackalloc char[4];
        int i = buf.Length;
        int n = col + 1;
        while (n > 0)
        {
            int r = (n - 1) % 26;
            buf[--i] = (char)('A' + r);
            n = (n - 1) / 26;
        }
        return new string(buf[i..]);
    }

    /// <summary>A zero-based position as a cell name: (0, 0) is A1.</summary>
    public static string Name(int row, int col) => ColumnName(col) + (row + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>A cell name such as <c>B2</c> as a zero-based (row, column).</summary>
    public static (int Row, int Column) Parse(string cell)
    {
        int i = 0, col = 0;
        string s = cell.Replace("$", "").Trim();
        while (i < s.Length && char.IsAsciiLetter(s[i]))
        {
            col = col * 26 + (char.ToUpperInvariant(s[i]) - 'A' + 1);
            i++;
        }
        if (i == 0 || i == s.Length || !int.TryParse(s.AsSpan(i), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int row) || row < 1)
            throw new ArgumentException($"\"{cell}\" is not a cell name such as \"B2\"", nameof(cell));
        return (row - 1, col - 1);
    }
}

/// <summary>Excel's date numbers: days since 30 December 1899 with the time as the fraction.</summary>
public static class ExcelDate
{
    private static readonly DateTime Epoch1900 = new(1899, 12, 30, 0, 0, 0, DateTimeKind.Unspecified);
    private static readonly DateTime Epoch1904 = new(1904, 1, 1, 0, 0, 0, DateTimeKind.Unspecified);

    /// <summary>
    /// A serial number as a date and time, rounded to the millisecond. Excel's 29 February 1900, which
    /// never existed, is copied as Excel shows it, so dates from 1 March 1900 on match exactly.
    /// </summary>
    public static DateTime FromSerial(double serial, bool date1904 = false)
    {
        if (!TryFromSerial(serial, date1904, out DateTime d))
            throw new ArgumentOutOfRangeException(nameof(serial), serial, "outside the dates .NET can hold");
        return d;
    }

    /// <summary>As <see cref="FromSerial"/>, false for a number outside .NET's dates.</summary>
    public static bool TryFromSerial(double serial, bool date1904, out DateTime value)
    {
        value = default;
        if (double.IsNaN(serial) || serial < -700_000 || serial > 2_958_465) return false;
        double whole = Math.Floor(serial);
        long days = (long)whole;
        long ms = (long)Math.Round((serial - whole) * 86_400_000.0);
        DateTime start;
        if (date1904)
        {
            start = Epoch1904;
        }
        else
        {
            if (days >= 1 && days < 61) days += 1;
            start = Epoch1900;
        }
        long ticks = start.Ticks + days * TimeSpan.TicksPerDay + ms * TimeSpan.TicksPerMillisecond;
        if (ticks < DateTime.MinValue.Ticks || ticks > DateTime.MaxValue.Ticks) return false;
        value = new DateTime(ticks, DateTimeKind.Unspecified);
        return true;
    }

    /// <summary>A date and time as a serial number (the 1900 system, which every new workbook uses).</summary>
    public static double ToSerial(DateTime value)
    {
        long dayTicks = value.Date.Ticks - Epoch1900.Ticks;
        long days = dayTicks / TimeSpan.TicksPerDay;
        if (days < 61) days -= 1;
        return days + value.TimeOfDay.Ticks / (double)TimeSpan.TicksPerDay;
    }

    /// <summary>A date as a serial number.</summary>
    public static double ToSerial(DateOnly value) => ToSerial(value.ToDateTime(TimeOnly.MinValue));

    /// <summary>A time of day as the fraction of a day Excel stores.</summary>
    public static double ToSerial(TimeOnly value) => value.Ticks / (double)TimeSpan.TicksPerDay;

    /// <summary>A duration as days, which Excel shows with a format such as <c>[h]:mm:ss</c>.</summary>
    public static double ToSerial(TimeSpan value) => value.Ticks / (double)TimeSpan.TicksPerDay;
}
