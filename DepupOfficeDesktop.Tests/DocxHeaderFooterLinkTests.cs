using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using DepupOfficeDesktop.Core.Office;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>Header, footer, nomor halaman, dan tautan di mesin editor Word: ditulis ke berkas dan terbaca lagi.</summary>
public sealed class DocxHeaderFooterLinkTests
{
    private const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    internal const string PG = "<w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"708\" w:footer=\"708\"/>";

    internal static string Docx(string body, string sect = PG, string rels = "", params (string Name, string Xml, string Type)[] parts)
    {
        var path = Path.Combine(Path.GetTempPath(), $"hf_{Guid.NewGuid():N}.docx");
        using var z = ZipFile.Open(path, ZipArchiveMode.Create);
        void Put(string n, string x) { using var w = new StreamWriter(z.CreateEntry(n).Open(), new UTF8Encoding(false)); w.Write(x); }
        var ct = new StringBuilder("<?xml version=\"1.0\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>");
        foreach (var p in parts) ct.Append("<Override PartName=\"/word/").Append(p.Name).Append("\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.").Append(p.Type).Append("+xml\"/>");
        Put("[Content_Types].xml", ct.Append("</Types>").ToString());
        Put("_rels/.rels", "<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"r1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Put("word/_rels/document.xml.rels", $"<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">{rels}</Relationships>");
        Put("word/document.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document xmlns:w=\"{W}\" xmlns:r=\"{R}\"><w:body>{body}<w:sectPr>{sect}</w:sectPr></w:body></w:document>");
        foreach (var p in parts) Put("word/" + p.Name, p.Xml);
        return path;
    }

    internal static string Rel(string id, string type, string target, bool external = false) =>
        $"<Relationship Id=\"{id}\" Type=\"{R}/{type}\" Target=\"{target}\"{(external ? " TargetMode=\"External\"" : "")}/>";

    internal static string HfPart(string tag, string inner) =>
        $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:{tag} xmlns:w=\"{W}\" xmlns:r=\"{R}\" xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\">{inner}</w:{tag}>";

    private static string Part(string docx, string name)
    {
        using var z = ZipFile.OpenRead(docx);
        using var r = new StreamReader(z.GetEntry(name)!.Open());
        return r.ReadToEnd();
    }

    private static void AssertAllXmlValid(string docx)
    {
        using var z = ZipFile.OpenRead(docx);
        foreach (var e in z.Entries.Where(x => x.FullName.EndsWith(".xml") || x.FullName.EndsWith(".rels")))
        {
            using var r = new StreamReader(e.Open());
            new XmlDocument().LoadXml(r.ReadToEnd());   // melempar bila XML rusak
        }
    }

    private static void Delete(params string[] files) { foreach (var f in files) try { File.Delete(f); } catch { } }

    [Fact]
    public void NewHeaderAndFooterAreWrittenWithPageFieldsAndReadBack()
    {
        var src = Docx("<w:p><w:r><w:t>Isi</w:t></w:r></w:p>"); var outp = src + ".out.docx"; var again = src + ".again.docx";
        try
        {
            var d = DocxDocument.Open(src)!;
            Assert.Equal(HeaderFooter.None, d.Hf);
            Assert.False(d.HeaderComplex || d.FooterComplex);
            d.Hf = new HeaderFooter(new HfText(Left: "PT Contoh", Right: "Laporan 2026"),
                new HfText(Center: "Halaman " + HeaderFooter.PAGE + " dari " + HeaderFooter.PAGES), SkipFirst: true);
            d.Save(outp);
            AssertAllXmlValid(outp);

            var doc = Part(outp, "word/document.xml");
            var sect = doc[doc.IndexOf("<w:sectPr", StringComparison.Ordinal)..];
            Assert.Equal(2, Regex.Matches(sect, "<w:headerReference").Count);   // default + genap
            Assert.Equal(2, Regex.Matches(sect, "<w:footerReference").Count);
            // urutan skema sectPr: rujukan header/footer dulu, titlePg sesudah pgMar
            Assert.True(sect.IndexOf("<w:footerReference", StringComparison.Ordinal) < sect.IndexOf("<w:pgSz", StringComparison.Ordinal));
            Assert.True(sect.IndexOf("<w:titlePg/>", StringComparison.Ordinal) > sect.IndexOf("<w:pgMar", StringComparison.Ordinal));

            var ct = Part(outp, "[Content_Types].xml");
            Assert.Contains("PartName=\"/word/headerDp1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml\"", ct);
            Assert.Contains("PartName=\"/word/footerDp1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml\"", ct);
            var rels = Part(outp, "word/_rels/document.xml.rels");
            Assert.Contains("relationships/header\" Target=\"headerDp1.xml\"", rels);
            Assert.Contains("relationships/footer\" Target=\"footerDp1.xml\"", rels);

            var footer = Part(outp, "word/footerDp1.xml");
            Assert.Contains("<w:fldSimple w:instr=\" PAGE \">", footer);
            Assert.Contains("<w:fldSimple w:instr=\" NUMPAGES \">", footer);
            Assert.Contains("<w:jc w:val=\"center\"/>", footer);
            var header = Part(outp, "word/headerDp1.xml");
            Assert.Contains("<w:tab w:val=\"right\" w:pos=\"9026\"/>", header);   // kanan = lebar teks halaman A4

            var back = DocxDocument.Open(outp)!;
            Assert.Equal(d.Hf, back.Hf);
            Assert.False(back.HeaderComplex || back.FooterComplex);
            Assert.False(back.HfChanged);

            // pratinjau / cetak / PDF: header tampil dan nomor halaman dihitung
            using (var html = DocxHtml.Render(outp, "x"))
            {
                Assert.Contains("PT Contoh", html.Html);
                Assert.Contains("<span class=\"pg\">", html.Html);
                Assert.Contains("<span class=\"np\">", html.Html);
            }

            // disimpan lagi tanpa ubahan: dokumen sama persis
            back.Save(again);
            Assert.Equal(Part(outp, "word/document.xml"), Part(again, "word/document.xml"));

            // hapus header & tampilkan lagi di halaman pertama
            back.Hf = back.Hf with { Header = new HfText(), SkipFirst = false };
            back.Save(src + ".none.docx");
            var none = Part(src + ".none.docx", "word/document.xml");
            Assert.DoesNotContain("<w:headerReference", none);
            Assert.Contains("<w:footerReference", none);
            Assert.DoesNotContain("<w:titlePg", none);
            var r3 = DocxDocument.Open(src + ".none.docx")!;
            Assert.True(r3.Hf.Header.IsEmpty);
            Assert.False(r3.Hf.SkipFirst);
            Assert.Equal(d.Hf.Footer, r3.Hf.Footer);
        }
        finally { Delete(src, outp, again, src + ".none.docx"); }
    }

    [Fact]
    public void LetterheadHeaderIsKeptUntilReplacedAndSimpleFooterStaysEditable()
    {
        var hdr = HfPart("hdr", "<w:p><w:r><w:drawing><wp:inline><wp:extent cx=\"100\" cy=\"100\"/></wp:inline></w:drawing></w:r><w:r><w:t>PT Kop Surat</w:t></w:r></w:p>");
        var ftr = HfPart("ftr",
            "<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val=\"Page Numbers (Bottom of Page)\"/></w:docPartObj></w:sdtPr><w:sdtContent>" +
            "<w:p><w:pPr><w:pStyle w:val=\"Footer\"/><w:jc w:val=\"center\"/></w:pPr><w:r><w:rPr><w:sz w:val=\"16\"/></w:rPr><w:t xml:space=\"preserve\">Rahasia </w:t></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> PAGE   \\* MERGEFORMAT </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" +
            "<w:r><w:t>3</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p></w:sdtContent></w:sdt><w:p><w:pPr><w:pStyle w:val=\"Footer\"/></w:pPr></w:p>");
        var sect = "<w:headerReference w:type=\"default\" r:id=\"rIdH\"/><w:footerReference w:type=\"default\" r:id=\"rIdF\"/>" + PG;
        var src = Docx("<w:p><w:r><w:t>Isi</w:t></w:r></w:p>", sect, Rel("rIdH", "header", "header1.xml") + Rel("rIdF", "footer", "footer1.xml"),
            ("header1.xml", hdr, "header"), ("footer1.xml", ftr, "footer"));
        var o1 = src + ".1.docx"; var o2 = src + ".2.docx";
        try
        {
            var d = DocxDocument.Open(src)!;
            Assert.True(d.HeaderComplex);
            Assert.True(d.HeaderPicture);
            Assert.True(d.Hf.KeepHeader);
            Assert.Contains("PT Kop Surat", d.HeaderPreview);
            Assert.False(d.FooterComplex);
            Assert.Equal(new HfText(Center: "Rahasia " + HeaderFooter.PAGE), d.Hf.Footer);   // angka tersimpan (3) bukan teks

            // ubah footer saja: kop surat tetap dirujuk apa adanya
            d.Hf = d.Hf with { Footer = new HfText(Left: "Rahasia", Right: HeaderFooter.PAGE) };
            d.Save(o1);
            AssertAllXmlValid(o1);
            var doc1 = Part(o1, "word/document.xml");
            Assert.Contains("r:id=\"rIdH\"", doc1);
            Assert.DoesNotContain("\"rIdF\"", doc1);
            Assert.Contains("<w:sz w:val=\"16\"/>", Part(o1, "word/footerDp1.xml"));   // ukuran huruf footer lama dipakai lagi
            var r1 = DocxDocument.Open(o1)!;
            Assert.True(r1.HeaderComplex);
            Assert.Equal(new HfText(Left: "Rahasia", Right: HeaderFooter.PAGE), r1.Hf.Footer);

            // kop surat diganti teks
            r1.Hf = r1.Hf with { KeepHeader = false, Header = new HfText(Center: "Notulen rapat") };
            r1.Save(o2);
            AssertAllXmlValid(o2);
            Assert.DoesNotContain("\"rIdH\"", Part(o2, "word/document.xml"));
            var r2 = DocxDocument.Open(o2)!;
            Assert.False(r2.HeaderComplex);
            Assert.Equal(new HfText(Center: "Notulen rapat"), r2.Hf.Header);
            Assert.Equal(r1.Hf.Footer, r2.Hf.Footer);
        }
        finally { Delete(src, o1, o2); }
    }

    [Theory]
    [InlineData("<w:p><w:r><w:t>Kiri</w:t></w:r><w:r><w:tab/><w:t>Tengah</w:t></w:r><w:r><w:tab/><w:t>Kanan</w:t></w:r></w:p>", "Kiri|Tengah|Kanan")]
    [InlineData("<w:p><w:pPr><w:tabs><w:tab w:val=\"right\" w:pos=\"9026\"/></w:tabs></w:pPr><w:r><w:t>Kiri</w:t><w:tab/><w:t>Kanan</w:t></w:r></w:p>", "Kiri||Kanan")]
    [InlineData("<w:p><w:r><w:ptab w:relativeTo=\"margin\" w:alignment=\"center\" w:leader=\"none\"/><w:t>Judul</w:t><w:ptab w:relativeTo=\"margin\" w:alignment=\"right\" w:leader=\"none\"/></w:r><w:fldSimple w:instr=\" PAGE \"><w:r><w:t>2</w:t></w:r></w:fldSimple></w:p>", "|Judul|[halaman]")]
    [InlineData("<w:p><w:pPr><w:jc w:val=\"right\"/></w:pPr><w:r><w:t xml:space=\"preserve\">Hal. </w:t></w:r><w:fldSimple w:instr=\"PAGE\"/><w:r><w:t xml:space=\"preserve\"> / </w:t></w:r><w:fldSimple w:instr=\" NUMPAGES \"/></w:p><w:p/>", "||Hal. [halaman] / [jumlah halaman]")]
    [InlineData("<w:p><w:r><w:t>Baris satu</w:t></w:r></w:p><w:p><w:r><w:t>Baris dua</w:t></w:r></w:p>", null)]
    [InlineData("<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Sel</w:t></w:r></w:p></w:tc></w:tr></w:tbl>", null)]
    [InlineData("<w:p><w:hyperlink r:id=\"rId9\"><w:r><w:t>contoh.id</w:t></w:r></w:hyperlink></w:p>", null)]
    [InlineData("<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText>DATE</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>", null)]
    public void HeaderTextIsSplitIntoLeftCenterRightOrMarkedComplex(string inner, string? expected)
    {
        var r = HfParse.Read(HfPart("hdr", inner));
        if (expected == null) { Assert.True(r.Complex); Assert.True(r.Text.IsEmpty); return; }
        Assert.False(r.Complex);
        Assert.Equal(expected, r.Text.Left + "|" + r.Text.Center + "|" + r.Text.Right);
    }

    private const string LinkBody =
        "<w:p><w:r><w:t xml:space=\"preserve\">Kunjungi </w:t></w:r>" +
        "<w:hyperlink r:id=\"rIdL1\" w:history=\"1\"><w:r><w:rPr><w:rStyle w:val=\"Hyperlink\"/></w:rPr><w:t>situs kami</w:t></w:r></w:hyperlink>" +
        "<w:r><w:t xml:space=\"preserve\"> sekarang.</w:t></w:r></w:p>";

    [Fact]
    public void ExistingHyperlinkIsReadRetargetedExtendedAndRemoved()
    {
        var src = Docx(LinkBody, rels: Rel("rIdL1", "hyperlink", "https://contoh.id/", external: true));
        var o1 = src + ".1.docx"; var o2 = src + ".2.docx"; var o3 = src + ".3.docx";
        try
        {
            var d = DocxDocument.Open(src)!;
            var p = d.Body.OfType<EPara>().Single();
            Assert.Equal("Kunjungi situs kami sekarang.", p.Text);
            int a = p.Text.IndexOf("situs", StringComparison.Ordinal), b = a + "situs kami".Length, s = p.Text.IndexOf("sekarang", StringComparison.Ordinal);
            for (int i = 0; i < p.Text.Length; i++) Assert.Equal(i >= a && i < b ? "https://contoh.id/" : null, p.Fmts[i].Link);

            // 1) alamat tautan diganti, dan "sekarang" dijadikan tautan baru
            p.Fmts = p.Fmts.Select((f, i) => i >= a && i < b ? f with { Link = "https://baru.id/" }
                : i >= s && i < s + 8 ? f with { Link = "https://sekarang.id/?a=1&b=2", Color = CharFmt.LINK_COLOR, U = true } : f).ToArray();
            d.Save(o1);
            AssertAllXmlValid(o1);
            Assert.Equal(2, Regex.Matches(Part(o1, "word/document.xml"), "<w:hyperlink").Count);
            var rels1 = Part(o1, "word/_rels/document.xml.rels");
            Assert.Contains("Target=\"https://baru.id/\" TargetMode=\"External\"", rels1);
            Assert.Contains("Target=\"https://sekarang.id/?a=1&amp;b=2\" TargetMode=\"External\"", rels1);
            var r1 = DocxDocument.Open(o1)!;
            var q = r1.Body.OfType<EPara>().Single();
            Assert.Equal(p.Text, q.Text);
            Assert.Equal("https://baru.id/", q.Fmts[a].Link);
            Assert.Equal("https://sekarang.id/?a=1&b=2", q.Fmts[s].Link);
            Assert.Equal(true, q.Fmts[s].U);
            Assert.Null(q.Fmts[s - 1].Link);
            Assert.Null(q.Fmts[^1].Link);

            // 2) mengetik tepat sesudah tautan: teks baru di luar elemen tautan
            q.Text = q.Text.Insert(b, "!!");
            q.Fmts = q.Fmts.Take(b).Concat(Enumerable.Repeat(q.Fmts[b - 1] with { Link = null }, 2)).Concat(q.Fmts.Skip(b)).ToArray();
            r1.Save(o2);
            AssertAllXmlValid(o2);
            var doc2 = Part(o2, "word/document.xml");
            int end = doc2.IndexOf("</w:hyperlink>", StringComparison.Ordinal), bang = doc2.IndexOf("!!", StringComparison.Ordinal);
            Assert.True(end >= 0 && bang > end, doc2);
            var r2 = DocxDocument.Open(o2)!;
            var u = r2.Body.OfType<EPara>().Single();
            Assert.Equal("Kunjungi situs kami!! sekarang.", u.Text);
            Assert.Equal("https://baru.id/", u.Fmts[b - 1].Link);
            Assert.Null(u.Fmts[b].Link);

            // 3) tautan pertama dilepas: teks tetap, elemennya hilang, tautan kedua tetap
            u.Fmts = u.Fmts.Select(f => f.Link == "https://baru.id/" ? f with { Link = null, Color = CharFmt.AUTO, U = false } : f).ToArray();
            r2.Save(o3);
            AssertAllXmlValid(o3);
            Assert.Single(Regex.Matches(Part(o3, "word/document.xml"), "<w:hyperlink"));
            var v = DocxDocument.Open(o3)!.Body.OfType<EPara>().Single();
            Assert.Equal(u.Text, v.Text);
            Assert.All(v.Fmts.Take(b + 2), f => Assert.Null(f.Link));
            Assert.Equal("https://sekarang.id/?a=1&b=2", v.Fmts[v.Text.IndexOf("sekarang", StringComparison.Ordinal)].Link);
        }
        finally { Delete(src, o1, o2, o3); }
    }

    [Fact]
    public void LinksOnPlainTextNewParagraphsAndParagraphStartAreWrapped()
    {
        var src = Docx("<w:p><w:r><w:t>Hubungi kami</w:t></w:r></w:p>" + LinkBody.Replace("Kunjungi ", ""),
            rels: Rel("rIdL1", "hyperlink", "https://contoh.id/", external: true));
        var outp = src + ".out.docx";
        try
        {
            var d = DocxDocument.Open(src)!;
            var ps = d.Body.OfType<EPara>().ToList();
            // teks biasa "kami" jadi tautan email
            ps[0].Fmts = ps[0].Fmts.Select((f, i) => i >= 8 ? f with { Link = "mailto:halo@contoh.id", Color = CharFmt.LINK_COLOR, U = true } : f).ToArray();
            // mengetik di awal paragraf yang diawali tautan: teks baru di depan elemen tautan
            Assert.Equal("situs kami sekarang.", ps[1].Text);
            ps[1].Text = "Lihat " + ps[1].Text;
            ps[1].Fmts = Enumerable.Repeat(CharFmt.EMPTY, 6).Concat(ps[1].Fmts).ToArray();
            // paragraf baru dengan tautan yang sudah ada di dokumen (relasinya dipakai lagi)
            var np = EPara.Blank(ps[0].Origin, ps[0].Pf, CharFmt.EMPTY, "Situs: contoh.id");
            np.Fmts = np.Fmts.Select((f, i) => i >= 7 ? f with { Link = "https://contoh.id/" } : f).ToArray();
            d.Body.Add(np);
            d.Save(outp);
            AssertAllXmlValid(outp);

            Assert.DoesNotContain("rIdDpLink2", Part(outp, "word/_rels/document.xml.rels"));   // hanya satu relasi baru (email)
            var back = DocxDocument.Open(outp)!.Body.OfType<EPara>().ToList();
            Assert.Equal(3, back.Count);
            Assert.Null(back[0].Fmts[7].Link);
            Assert.Equal("mailto:halo@contoh.id", back[0].Fmts[8].Link);
            Assert.Equal("Lihat situs kami sekarang.", back[1].Text);
            Assert.All(back[1].Fmts.Take(6), f => Assert.Null(f.Link));
            Assert.Equal("https://contoh.id/", back[1].Fmts[6].Link);
            Assert.Null(back[2].Fmts[6].Link);
            Assert.Equal("https://contoh.id/", back[2].Fmts[7].Link);
            using var html = DocxHtml.Render(outp, "x");
            Assert.Contains("href=\"mailto:halo@contoh.id\"", html.Html);
        }
        finally { Delete(src, outp); }
    }
}
