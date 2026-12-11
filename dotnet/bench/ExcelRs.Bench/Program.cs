// Times ExcelRs against other .NET Excel libraries on made-up data.
//
//   dotnet run -c Release -- gen <dir> [rows]          write the made-up workbook (ExcelRs)
//   dotnet run -c Release -- read <lib> <file> [runs]  read every cell of the first sheet
//   dotnet run -c Release -- write <lib> <file> [rows] [runs]
//
// Each command runs in its own process (the bench script starts one per library), does one warm-up
// run, then times `runs` runs and prints: library, median ms, min ms, MB allocated per run, peak
// working set MB, and a checksum so every reader can be seen to read the same cells.

using System.Diagnostics;
using System.Globalization;
using System.Text;

namespace ExcelRs.Bench;

public static class Program
{
    public static int Main(string[] args)
    {
        CultureInfo.DefaultThreadCurrentCulture = CultureInfo.InvariantCulture;
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        OfficeOpenXml.ExcelPackage.LicenseContext = OfficeOpenXml.LicenseContext.NonCommercial;
        switch (args.FirstOrDefault())
        {
            case "gen":
            {
                int rows = args.Length > 2 ? int.Parse(args[2]) : 100_000;
                Directory.CreateDirectory(args[1]);
                string path = Path.Combine(args[1], "made-up.xlsx");
                Writers.Write("excelrs", path, Data.Make(rows));
                Console.WriteLine(path);
                return 0;
            }
            case "read":
            {
                string lib = args[1], file = args[2];
                int runs = args.Length > 3 ? int.Parse(args[3]) : 5;
                var read = Readers.Get(lib);
                return Time(lib, runs, () => read(file).ToString());
            }
            case "write":
            {
                string lib = args[1], file = args[2];
                int rows = args.Length > 3 ? int.Parse(args[3]) : 100_000;
                int runs = args.Length > 4 ? int.Parse(args[4]) : 5;
                var data = Data.Make(rows);
                return Time(lib, runs, () =>
                {
                    Writers.Write(lib, file, data);
                    return $"{new FileInfo(file).Length / 1024} KB";
                });
            }
            default:
                Console.Error.WriteLine("usage: gen <dir> [rows] | read <lib> <file> [runs] | write <lib> <file> [rows] [runs]");
                Console.Error.WriteLine("readers: " + string.Join(", ", Readers.Names));
                Console.Error.WriteLine("writers: " + string.Join(", ", Writers.Names));
                return 2;
        }
    }

    private static int Time(string lib, int runs, Func<string> work)
    {
        string check = work(); // warm-up: JIT, file cache
        var times = new List<double>();
        long allocated = 0;
        for (int i = 0; i < runs; i++)
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
            long before = GC.GetTotalAllocatedBytes(true);
            var sw = Stopwatch.StartNew();
            string c = work();
            sw.Stop();
            allocated += GC.GetTotalAllocatedBytes(true) - before;
            times.Add(sw.Elapsed.TotalMilliseconds);
            if (c != check) throw new Exception($"run {i} read differently: {c} vs {check}");
        }
        times.Sort();
        double median = times[times.Count / 2];
        long peak = Process.GetCurrentProcess().PeakWorkingSet64;
        Console.WriteLine($"{lib}\t{median:F0}\t{times[0]:F0}\t{allocated / runs / 1048576.0:F0}\t{peak / 1048576.0:F0}\t{check}");
        return 0;
    }
}

/// <summary>What every reader adds up, so their results can be compared.</summary>
public struct Sums
{
    public long Cells;
    public double Numbers;
    public long TextChars;
    public long Dates;
    public long Bools;

    public void Number(double v) { Cells++; Numbers += v; }
    public void Text(string s) { Cells++; TextChars += s.Length; }
    public void Date(DateTime d) { Cells++; Dates += d.Ticks / TimeSpan.TicksPerDay; }
    public void Bool(bool b) { Cells++; if (b) Bools++; }

    public void Value(object? v)
    {
        switch (v)
        {
            case null: break;
            case double d: Number(d); break;
            case string s: if (s.Length > 0) Text(s); break;
            case DateTime dt: Date(dt); break;
            case bool b: Bool(b); break;
            case int i: Number(i); break;
            case long l: Number(l); break;
            case decimal m: Number((double)m); break;
            default: Cells++; break;
        }
    }

    public override readonly string ToString() => $"cells={Cells} num={Numbers:F2} chars={TextChars} days={Dates} true={Bools}";
}

/// <summary>The made-up table: 10 columns of numbers, repeated text, unique text, dates and booleans.</summary>
public sealed class Data
{
    public const int Columns = 10;
    public static readonly string[] Headings = { "Id", "Amount", "Category", "Description", "Date", "Active", "Qty", "Price", "Region", "Score" };
    public readonly int Rows;
    public readonly double[] Amount, Price, Score;
    public readonly int[] Qty;
    public readonly string[] Category, Description, Region;
    public readonly DateTime[] Date;
    public readonly bool[] Active;

    private Data(int rows)
    {
        Rows = rows;
        Amount = new double[rows]; Price = new double[rows]; Score = new double[rows]; Qty = new int[rows];
        Category = new string[rows]; Description = new string[rows]; Region = new string[rows];
        Date = new DateTime[rows]; Active = new bool[rows];
        var rng = new Random(12345);
        string[] cats = Enumerable.Range(0, 50).Select(i => $"Category {i:00}").ToArray();
        string[] regions = { "North", "South", "East", "West", "Central", "Coast", "Inland", "Islands" };
        var start = new DateTime(2020, 1, 1);
        for (int r = 0; r < rows; r++)
        {
            Amount[r] = Math.Round(rng.NextDouble() * 10_000, 2);
            Price[r] = Math.Round(rng.NextDouble() * 500, 2);
            Score[r] = rng.NextDouble();
            Qty[r] = rng.Next(1, 1000);
            Category[r] = cats[rng.Next(cats.Length)];
            Description[r] = $"Made-up item {r:000000} with a longer description";
            Region[r] = regions[rng.Next(regions.Length)];
            Date[r] = start.AddDays(rng.Next(0, 2500));
            Active[r] = rng.Next(2) == 0;
        }
    }

    public static Data Make(int rows) => new(rows);

    public object Cell(int r, int c) => c switch
    {
        0 => (double)(r + 1),
        1 => Amount[r],
        2 => Category[r],
        3 => Description[r],
        4 => Date[r],
        5 => Active[r],
        6 => (double)Qty[r],
        7 => Price[r],
        8 => Region[r],
        _ => Score[r],
    };
}
