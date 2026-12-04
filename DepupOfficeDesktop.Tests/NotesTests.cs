using DepupOfficeDesktop.Core;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>Port NotesTest.kt (Android): format JSON catatan harus sama agar bisa dipindah antarperangkat.</summary>
public sealed class NotesTests
{
    private static Note Sample()
    {
        var n = new Note(42, 1000) { Title = "Belanja", Checklist = true, Color = 2, Pinned = true, Updated = 2000 };
        n.Items.AddRange(new[] { new NoteItem("Susu", true), new NoteItem("Roti"), new NoteItem("  ") });
        return n;
    }

    [Fact]
    public void CodecRoundTrip()
    {
        var text = new Note(7) { Body = "Halo\n\"kutip\" & ✓ emoji 😀" };
        var back = NoteCodec.Decode(NoteCodec.Encode(new[] { Sample(), text }));
        Assert.Equal(2, back.Count);
        var a = back[0];
        Assert.Equal(42L, a.Id); Assert.Equal("Belanja", a.Title); Assert.True(a.Checklist);
        Assert.Equal(new[] { ("Susu", true), ("Roti", false), ("  ", false) }, a.Items.Select(i => (i.Text, i.Done)));
        Assert.Equal(2, a.Color); Assert.True(a.Pinned); Assert.Equal(1000L, a.Created); Assert.Equal(2000L, a.Updated);
        Assert.Equal("Halo\n\"kutip\" & ✓ emoji 😀", back[1].Body);
        Assert.False(back[1].Checklist);
    }

    [Fact]
    public void DecodeReadsAndroidJsonSkipsBrokenEntriesAndClampsColor()
    {
        var l = NoteCodec.Decode("""{"v":1,"notes":[{"t":"tanpa id"},{"id":5,"k":99,"c":true,"i":[{"x":"a","d":true}]}]}""");
        Assert.Single(l);
        Assert.Equal(5L, l[0].Id);
        Assert.Equal(NoteColors.All.Length - 1, l[0].Color);
        Assert.Equal(("a", true), (l[0].Items[0].Text, l[0].Items[0].Done));
        Assert.Empty(NoteCodec.Decode("""{"v":1}"""));
    }

    [Theory]
    [InlineData("- [x] Susu", "Susu", true)]
    [InlineData("[X] Roti", "Roti", true)]
    [InlineData("* [ ] Telur", "Telur", false)]
    [InlineData("• Kopi", "Kopi", false)]
    [InlineData("  Teh manis  ", "Teh manis", false)]
    [InlineData("-5 derajat", "-5 derajat", false)]
    public void ParseLineRecognisesBoxesAndBullets(string line, string text, bool done)
    {
        var i = Note.ParseLine(line);
        Assert.Equal((text, done), (i.Text, i.Done));
    }

    [Fact]
    public void TextChecklistConversionAndPlainText()
    {
        var n = new Note(1) { Body = "- [x] Susu\n\n• Roti\nTelur" };
        n.ToChecklist();
        Assert.True(n.Checklist); Assert.Equal("", n.Body);
        Assert.Equal(new[] { ("Susu", true), ("Roti", false), ("Telur", false) }, n.Items.Select(i => (i.Text, i.Done)));
        n.ToText();
        Assert.False(n.Checklist); Assert.Empty(n.Items); Assert.Equal("Susu\nRoti\nTelur", n.Body);

        var s = Sample();
        Assert.Equal((1, 2), s.Progress());
        Assert.False(s.Blank);
        Assert.Equal("Belanja\n\n- [x] Susu\n- [ ] Roti", s.PlainText());
        Assert.True(new Note(4) { Body = " \n " }.Blank);
    }

    [Fact]
    public void HeadlineAndSummary()
    {
        var n = Sample();
        Assert.Equal("Belanja", Notes.Headline(n));
        Assert.Equal("1/2 selesai · Roti", Notes.Summary(n));
        var text = new Note(11) { Body = "Baris pertama\nbaris kedua\n\nketiga" };
        Assert.Equal("Baris pertama", Notes.Headline(text));
        Assert.Equal("baris kedua ketiga", Notes.Summary(text));
        Assert.Equal("Catatan kosong", Notes.Headline(new Note(12)));
        Assert.True(Notes.Matches(text, "KEDUA"));
        Assert.False(Notes.Matches(text, "keempat"));
    }

    [Fact]
    public void StoreSavesSortsAndDeletes()
    {
        var path = Path.Combine(Path.GetTempPath(), $"notes_{Guid.NewGuid():N}.json");
        try
        {
            Notes.UseFileForTests(path);
            var a = new Note(Notes.NewId()) { Title = "A" };
            Notes.Save(a);
            var b = new Note(Notes.NewId()) { Title = "B", Pinned = true };
            Notes.Save(b);
            Assert.Equal(new[] { "B", "A" }, Notes.All().Select(n => n.Title));
            Notes.UseFileForTests(path);   // muat ulang dari disk
            Assert.Equal(2, Notes.Count());
            Notes.Delete(b.Id);
            Assert.Equal(new[] { "A" }, Notes.All().Select(n => n.Title));
        }
        finally { File.Delete(path); Notes.UseFileForTests(null); }
    }

    // ------------------------------------------------------------------ tebal / miring & daftar (Android 30 Nov 2026)

    private static List<int[]> L(params int[][] m) => m.ToList();
    private static IEnumerable<string> Show(IEnumerable<int[]> m) => m.Select(x => string.Join(",", x));

    [Fact]
    public void BoldItalicMarksRoundTripAndAreValidated()
    {
        var n = new Note(3) { Body = "Halo dunia tebal", Marks = L(new[] { 0, 4, Note.BOLD }, new[] { 5, 10, Note.ITALIC | Note.BOLD }) };
        var back = NoteCodec.Decode(NoteCodec.Encode(new[] { n }))[0];
        Assert.Equal(new[] { "0,4,1", "5,10,3" }, Show(back.Marks));
        // rentang di luar isi / gaya tak dikenal dibuang (sama dengan NotesTest.kt)
        var bad = """{"v":1,"notes":[{"id":1,"b":"abc","m":[[0,9,1],[2,1,1],[0,2,8],[0,2,2]]}]}""";
        Assert.Equal(new[] { "0,2,2" }, Show(NoteCodec.Decode(bad)[0].Marks));
        // salinan dalam & daftar centang tanpa format
        var c = n.Copy(); c.Marks[0][1] = 2;
        Assert.Equal(4, n.Marks[0][1]);
        n.ToChecklist(); Assert.Empty(n.Marks);
    }

    [Fact]
    public void MarksJsonMatchesAndroidLayout()
    {
        // Android NoteCodec.toJson: "m" hanya ditulis bila ada format, berupa larik [awal, akhir, gaya]
        var plain = NoteCodec.ToJson(new Note(1) { Body = "x" }).ToJsonString();
        Assert.DoesNotContain("\"m\"", plain);
        var styled = NoteCodec.ToJson(new Note(1) { Body = "xyz", Marks = L(new[] { 1, 3, Note.ITALIC }) }).ToJsonString();
        Assert.Contains("\"m\":[[1,3,2]]", styled);
    }

    [Theory]
    [InlineData("- ", 1, "• ")]
    [InlineData("  * ", 3, "  • ")]
    [InlineData("a- ", 2, null)]
    [InlineData("abc\n- ", 5, "abc\n• ")]
    public void AutoBulletTurnsDashIntoBullet(string text, int space, string? expected)
    {
        var e = NoteText.AutoBullet(text, space);
        Assert.Equal(expected, e is { } ed ? NoteText.Apply(text, new[] { ed }) : null);
    }

    [Theory]
    [InlineData("• susu\n", 6, "• susu\n• ")]
    [InlineData("  • susu\n", 8, "  • susu\n  • ")]
    [InlineData("1. satu\n", 7, "1. satu\n2. ")]
    [InlineData("9) sembilan\n", 11, "9) sembilan\n10) ")]
    [InlineData("• susu\n• \n", 9, "• susu\n")]
    [InlineData("biasa\n", 5, null)]
    public void EnterContinuesOrEndsList(string text, int nl, string? expected)
    {
        var e = NoteText.AutoContinue(text, nl);
        Assert.Equal(expected, e is { } ed ? NoteText.Apply(text, new[] { ed }) : null);
    }

    [Fact]
    public void ToggleListAddsReplacesAndRemoves()
    {
        string t = "satu\ndua\ntiga";
        string bullets = NoteText.Apply(t, NoteText.ToggleList(t, 0, t.Length, false));
        Assert.Equal("• satu\n• dua\n• tiga", bullets);
        string numbers = NoteText.Apply(bullets, NoteText.ToggleList(bullets, 0, bullets.Length, true));
        Assert.Equal("1. satu\n2. dua\n3. tiga", numbers);
        Assert.Equal(t, NoteText.Apply(numbers, NoteText.ToggleList(numbers, 0, numbers.Length, true)));
        // tanpa pilihan: hanya baris kursor
        Assert.Equal("satu\n• dua\ntiga", NoteText.Apply(t, NoteText.ToggleList(t, 6, 6, false)));
    }

    [Fact]
    public void MarksFromStylesMergesRuns()
    {
        Assert.Equal(new[] { "1,3,1", "3,4,3", "5,6,2" }, Show(NoteText.MarksFromStyles(new[] { 0, 1, 1, 3, 0, 2 })));
        Assert.Empty(NoteText.MarksFromStyles(Array.Empty<int>()));
    }

    [Fact]
    public void EditorKeepsAndroidFormattingWhenReopened()
    {
        Exception? err = null;
        var th = new Thread(() =>
        {
            try
            {
                using var box = new DepupOfficeDesktop.Controls.NoteBodyBox(new System.Drawing.Font("Segoe UI", 12f));
                box.CreateControl(); _ = box.Handle;
                var marks = L(new[] { 0, 4, Note.BOLD }, new[] { 5, 10, Note.ITALIC | Note.BOLD }, new[] { 11, 17, Note.ITALIC });
                box.Load("Halo dunia\nmiring", marks);
                Assert.Equal("Halo dunia\nmiring", box.Text);
                Assert.Equal(Show(marks), Show(box.Marks()));
                // tebal untuk "miring": gaya miring tetap ada
                box.Select(11, 6); box.ToggleStyle(Note.BOLD);
                Assert.Equal(new[] { "0,4,1", "5,10,3", "11,17,3" }, Show(box.Marks()));
                // seluruhnya sudah tebal → dilepas
                box.Select(11, 6); box.ToggleStyle(Note.BOLD);
                Assert.Equal(new[] { "0,4,1", "5,10,3", "11,17,2" }, Show(box.Marks()));
                // poin pada baris kedua: awalan polos, format teks ikut bergeser
                box.Select(12, 0); box.ToggleList(false);
                Assert.Equal("Halo dunia\n• miring", box.Text);
                Assert.Equal(new[] { "0,4,1", "5,10,3", "13,19,2" }, Show(box.Marks()));
            }
            catch (Exception ex) { err = ex; }
        });
        th.SetApartmentState(ApartmentState.STA);
        th.Start(); th.Join();
        if (err != null) throw err;
    }
}
