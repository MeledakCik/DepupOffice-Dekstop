using DepupOfficeDesktop.Core;
using Xunit;

namespace DepupOfficeDesktop.Tests;

public sealed class SpreadsheetExportTests
{
    [Fact]
    public void WorkbookCanReadFormulaAndCachedValue()
    {
        string path = Path.Combine(Path.GetTempPath(), $"sheet_{Guid.NewGuid():N}.xlsx");
        try
        {
            IReadOnlyList<string>[] rows = [["0.5", "1.75", "2.25", " Teks "]];
            var formulas = new Dictionary<(int, int), (string, object?)>
            {
                [(0, 2)] = ("SUM($A$1:B1)", 2.25)
            };
            XlsxWriter.Write(path, "Uji rumus", rows, formulas: formulas);

            var values = Assert.IsType<OfficeReader.Sheet>(OfficeReader.ReadXlsx(path));
            Assert.Equal("2.25", values.Rows[0][2]);
            Assert.Equal(" Teks ", values.Rows[0][3]);
            var editable = Assert.IsType<OfficeReader.Sheet>(OfficeReader.ReadXlsx(path, preserveFormulas: true));
            Assert.Equal("=SUM($A$1:B1)", editable.Rows[0][2]);
        }
        finally { File.Delete(path); }
    }

    /// <summary>Urungkan/Ulangi seperti editor Sheet Android: isi sel, ukuran lembar, dan hasil rumus kembali utuh.</summary>
    [Fact]
    public void UndoRedoRestoresCellsAndFormulaResults()
    {
        Exception? err = null;
        var th = new Thread(() =>
        {
            try
            {
                using var form = new DepupOfficeDesktop.Forms.SheetEditorForm();
                var t = typeof(DepupOfficeDesktop.Forms.SheetEditorForm);
                var any = System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic;
                var matrix = (List<List<DepupOfficeDesktop.Forms.SheetCell>>)t.GetField("_matrix", any)!.GetValue(form)!;
                string Show(int r, int c) => (string)t.GetMethod("DisplayValue", any)!.Invoke(form, new object[] { r, c })!;
                void Push() => t.GetMethod("PushUndo", any)!.Invoke(form, null);
                Assert.False(form.CanUndo);

                Push(); matrix[1][0].ValStr = "7";
                Push(); matrix[1][1].ValStr = "=A2*6";
                Assert.Equal("42", Show(1, 1));
                int rows = matrix.Count;
                Push(); matrix.Add(new() { new("x"), new(""), new(""), new("") });

                form.Undo();
                Assert.Equal(rows, matrix.Count);
                form.Undo();
                Assert.NotEqual("=A2*6", matrix[1][1].ValStr);
                Assert.True(form.CanRedo);
                form.Redo();
                Assert.Equal("=A2*6", matrix[1][1].ValStr);
                Assert.Equal("42", Show(1, 1));
                // perubahan baru menghapus riwayat Ulangi
                Push(); matrix[1][0].ValStr = "1";
                Assert.False(form.CanRedo);
                Assert.Equal("6", Show(1, 1));
            }
            catch (Exception ex) { err = ex; }
        });
        th.SetApartmentState(ApartmentState.STA);
        th.Start(); th.Join();
        if (err != null) throw err;
    }

    /// <summary>
    /// Lembar dari HP (rumus IF/VLOOKUP/SUMIF, hasil teks) dibuka di editor PC: hasilnya sama dengan Android, rumus asing
    /// (XLOOKUP, rujukan lembar lain) diimpor sebagai nilai tersimpannya, dan saat disimpan rumus + hasil teks tetap utuh.
    /// </summary>
    [Fact]
    public void PhoneFormulasCalculateTheSameAndSurviveSaving()
    {
        string path = Path.Combine(Path.GetTempPath(), $"hp_{Guid.NewGuid():N}.xlsx");
        string saved = Path.Combine(Path.GetTempPath(), $"pc_{Guid.NewGuid():N}.xlsx");
        Exception? err = null;
        try
        {
            IReadOnlyList<string>[] rows =
            [
                ["Nama", "Nilai", "Status", "Lain"],
                ["Budi", "150", "", ""],
                ["Sari", "80", "", ""],
                ["Total", "", "", ""],
            ];
            var formulas = new Dictionary<(int, int), (string, object?)>
            {
                [(1, 2)] = ("IF(B2>100,\"Lulus\",\"Tidak\")", "Lulus"),
                [(2, 2)] = ("IF(B3>100,\"Lulus\",\"Tidak\")", "Tidak"),
                [(3, 1)] = ("SUMIF(B2:B3,\">=80\")", 230.0),
                [(3, 2)] = ("VLOOKUP(\"sari\",A2:B3,2,FALSE)", 80.0),
                [(1, 3)] = ("XLOOKUP(A2,A2:A3,B2:B3)", 150.0),     // tidak dikenal mesin DepUp
                [(2, 3)] = ("Sheet2!A1", "dari lembar lain"),
            };
            XlsxWriter.Write(path, "Nilai", rows, formulas: formulas);

            var th = new Thread(() =>
            {
                try
                {
                    using var form = new DepupOfficeDesktop.Forms.SheetEditorForm(path);
                    var any = System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic;
                    string Show(int r, int c) => (string)typeof(DepupOfficeDesktop.Forms.SheetEditorForm).GetMethod("DisplayValue", any)!.Invoke(form, new object[] { r, c })!;
                    Assert.Equal("Lulus", Show(1, 2));
                    Assert.Equal("Tidak", Show(2, 2));
                    Assert.Equal("230", Show(3, 1));
                    Assert.Equal("80", Show(3, 2));
                    Assert.Equal("150", Show(1, 3));
                    Assert.Equal("dari lembar lain", Show(2, 3));

                    // ubah nilai: hasil rumus ikut berubah (cache dibuang)
                    var matrix = (System.Collections.IList)typeof(DepupOfficeDesktop.Forms.SheetEditorForm).GetField("_matrix", any)!.GetValue(form)!;
                    var cell = ((System.Collections.IList)matrix[2]!)[1]!;
                    cell.GetType().GetProperty("ValStr")!.SetValue(cell, "120");
                    Assert.Equal("Lulus", Show(2, 2));
                    Assert.Equal("270", Show(3, 1));

                    var exportRows = typeof(DepupOfficeDesktop.Forms.SheetEditorForm).GetMethod("GetExportRows", any)!.Invoke(form, null)!;
                    var exportFormulas = typeof(DepupOfficeDesktop.Forms.SheetEditorForm).GetMethod("GetExportFormulas", any)!.Invoke(form, null)!;
                    var list = ((List<List<string>>)exportRows).Select(r => (IReadOnlyList<string>)r).ToList();
                    XlsxWriter.Write(saved, "Nilai", list, null, 4, (IReadOnlyDictionary<(int Row, int Column), (string Expression, object? Value)>)exportFormulas);
                }
                catch (Exception ex) { err = ex; }
            });
            th.SetApartmentState(ApartmentState.STA);
            th.Start(); th.Join();
            if (err != null) throw err;

            using var zip = System.IO.Compression.ZipFile.OpenRead(saved);
            using var sr = new StreamReader(zip.GetEntry("xl/worksheets/sheet1.xml")!.Open());
            string xml = sr.ReadToEnd();
            Assert.Contains("t=\"str\"><f>IF(B3&gt;100,&quot;Lulus&quot;,&quot;Tidak&quot;)</f><v>Lulus</v>", xml);
            Assert.Contains("<f>SUMIF(B2:B3,&quot;&gt;=80&quot;)</f><v>270</v>", xml);
            var back = OfficeReader.ReadXlsx(saved)!;
            Assert.Equal("Lulus", back.Rows[2][2]);
        }
        finally { File.Delete(path); File.Delete(saved); }
    }
}
