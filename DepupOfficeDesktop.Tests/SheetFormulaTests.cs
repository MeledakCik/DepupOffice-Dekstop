using System.Globalization;
using DepupOfficeDesktop.Core;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>Port SheetFormulaTest.kt (Android): mesin rumus harus menghitung sama persis di HP dan PC.</summary>
public sealed class SheetFormulaTests
{
    private sealed class Grid(List<List<string>> rows) : FormulaEngine.ISource
    {
        public readonly List<List<string>> M = rows;
        public string? Raw(int r, int c) => r >= 0 && r < M.Count && c >= 0 && c < M[r].Count ? M[r][c] : null;
        public int RowCount() => M.Count;
        public int ColCount() => M.Count == 0 ? 0 : M.Max(x => x.Count);
        public double? Number(string text) =>
            double.TryParse(text.Replace("Rp", "").Replace(".", "").Replace(',', '.').Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : null;
    }

    private static FormulaEngine Eng(params string[][] rows) => new(new Grid(rows.Select(r => r.ToList()).ToList()));
    private static string[] R(params string[] c) => c;

    [Fact]
    public void ArithmeticAndPrecedence()
    {
        var e = Eng(R("2", "3"));
        Assert.Equal(14.0, e.EvalFormula("=A1+B1*4"));
        Assert.Equal(20.0, e.EvalFormula("=(A1+B1)*4"));
        Assert.Equal(8.0, e.EvalFormula("=A1^3"));
        Assert.Equal(0.5, e.EvalFormula("=50%"));
        Assert.Equal("#DIV/0!", e.EvalFormula("=A1/0")!.ToString());
        Assert.Equal("23", e.EvalFormula("=A1&B1"));
        Assert.Equal(true, e.EvalFormula("=A1<B1"));
        Assert.Equal(false, e.EvalFormula("=A1=B1"));
    }

    [Fact]
    public void AggregatesIgnoreTextInRanges()
    {
        var e = Eng(R("Qty"), R("2"), R("x"), R("5"), R(""));
        Assert.Equal(7.0, e.EvalFormula("=SUM(A1:A100)"));
        Assert.Equal(3.5, e.EvalFormula("=AVERAGE(A2:A5)"));
        Assert.Equal(2.0, e.EvalFormula("=COUNT(A1:A5)"));
        Assert.Equal(4.0, e.EvalFormula("=COUNTA(A1:A5)"));
        Assert.Equal(5.0, e.EvalFormula("=MAX(A1:A5)"));
        Assert.Equal(0.0, e.EvalFormula("=SUM(A3)"));   // satu sel teks diabaikan, seperti Excel
    }

    [Fact]
    public void LogicAndText()
    {
        var e = Eng(R("150", "Budi"));
        Assert.Equal("Lulus", e.EvalFormula("=IF(A1>100,\"Lulus\",\"Tidak\")"));
        Assert.Equal("aman", e.EvalFormula("=IFERROR(1/0,\"aman\")"));
        Assert.Equal("Budi Santoso", e.EvalFormula("=CONCAT(B1,\" \",\"Santoso\")"));
        Assert.Equal("BUD", e.EvalFormula("=UPPER(LEFT(B1,3))"));
        Assert.Equal(4.0, e.EvalFormula("=LEN(B1)"));
        Assert.Equal("ud", e.EvalFormula("=MID(B1,2,2)"));
        Assert.Equal(true, e.EvalFormula("=AND(A1>1,B1=\"budi\")"));
        Assert.Equal(true, e.EvalFormula("=ISERROR(1/0)"));
        // cabang yang tidak dipakai tidak dihitung
        Assert.Equal(1.0, e.EvalFormula("=IF(TRUE,1,1/0)"));
    }

    [Fact]
    public void ConditionalAndLookup()
    {
        var e = Eng(R("Apel", "10"), R("Jeruk", "20"), R("Apel", "5"), R("Mangga", "40"));
        Assert.Equal(15.0, e.EvalFormula("=SUMIF(A1:A4,\"Apel\",B1:B4)"));
        Assert.Equal(2.0, e.EvalFormula("=COUNTIF(B1:B4,\">=20\")"));
        Assert.Equal(3.0, e.EvalFormula("=COUNTIF(A1:A4,\"*e*\")"));   // Apel, Jeruk, Apel
        Assert.Equal(20.0, e.EvalFormula("=VLOOKUP(\"jeruk\",A1:B4,2,FALSE)"));
        Assert.Equal("#N/A", e.EvalFormula("=VLOOKUP(\"Nanas\",A1:B4,2,FALSE)")!.ToString());
        Assert.Equal(4.0, e.EvalFormula("=MATCH(\"Mangga\",A1:A4,0)"));
        Assert.Equal(40.0, e.EvalFormula("=INDEX(B1:B4,4)"));
    }

    [Fact]
    public void RoundingAndDates()
    {
        var e = Eng(R("2,345"));
        Assert.Equal(2.35, (double)e.EvalFormula("=ROUND(A1,2)")!, 9);
        Assert.Equal(2.4, (double)e.EvalFormula("=ROUNDUP(A1,1)")!, 9);
        Assert.Equal(2.3, (double)e.EvalFormula("=ROUNDDOWN(A1,1)")!, 9);
        Assert.Equal(45658.0, e.EvalFormula("=DATE(2025,1,1)"));
        Assert.Equal(2025.0, e.EvalFormula("=YEAR(DATE(2025,1,1))"));
        Assert.Equal(12.0, e.EvalFormula("=MONTH(45657)"));
    }

    [Fact]
    public void CellReferencesCyclesAndErrors()
    {
        var e = new FormulaEngine(new Grid(new() { new() { "=B1+1", "=A1+1" }, new() { "=C9", "=FOO(1)" } }));
        Assert.Equal("#SIKLUS!", e.Value(0, 0)!.ToString());
        Assert.Null(e.Value(1, 0));            // sel kosong
        Assert.Equal("#NAME?", e.Value(1, 1)!.ToString());
    }

    [Fact]
    public void LongChainsDoNotOverflow()
    {
        var rows = new List<List<string>> { new() { "1" } };
        for (int i = 1; i < 20_000; i++) rows.Add(new() { $"=A{i}+1" });
        var e = new FormulaEngine(new Grid(rows));
        Assert.Equal(20_000.0, e.Value(19_999, 0));
    }

    [Fact]
    public void SupportedDetection()
    {
        Assert.True(FormulaEngine.Supported("=SUM(A1:A3)+IF(B1>2,1,0)"));
        Assert.False(FormulaEngine.Supported("=XLOOKUP(A1,B:B,C:C)"));
        Assert.False(FormulaEngine.Supported("=Sheet2!A1"));
    }

    // ------------------------------------------------------------------ khusus .NET

    [Fact]
    public void HostileFormulasNeverCrashTheProcess()
    {
        // di .NET stack overflow mematikan proses (tidak bisa ditangkap seperti StackOverflowError JVM)
        var e = Eng(R("1"));
        Assert.Equal("#ERROR!", e.EvalFormula("=" + new string('(', 50_000) + "1" + new string(')', 50_000))!.ToString());
        Assert.Equal(1.0, e.EvalFormula("=" + new string('-', 100) + "1"));
        Assert.Equal("#ERROR!", e.EvalFormula("=" + string.Join("+", Enumerable.Repeat("1", 200_000)))!.ToString() is "#ERROR!" ? "#ERROR!" : "dihitung");
    }

    [Theory]
    [InlineData(0.1 + 0.2, "0.3")]
    [InlineData(1.5, "1.5")]
    [InlineData(-2.25, "-2.25")]
    [InlineData(1e20, "100000000000000000000")]
    [InlineData(0.000012345, "0.000012345")]
    [InlineData(1.0 / 3, "0.333333333333333")]
    public void GeneralFormatMatchesAndroidBigDecimal(double v, string expected) =>
        Assert.Equal(expected, FormulaEngine.FmtGeneral(v));
}
