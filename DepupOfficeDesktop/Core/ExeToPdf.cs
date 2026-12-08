using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace DepupOfficeDesktop.Core
{
    /// <summary>
    /// EXE → PDF (port ExeToPdf.kt Android v4.1): mengambil kembali PDF yang dibungkus jadi program Windows (.exe) oleh
    /// pengubah "PDF to EXE" (mis. VaySoft). Berkas .exe TIDAK PERNAH dijalankan — hanya dibaca sebagai data.
    /// PDF aslinya tersimpan di ujung berkas (overlay sesudah section PE terakhir), biasanya disamarkan XOR 12 byte.
    /// Urutan: (1) PDF polos di overlay, (2) kunci VaySoft yang dikenal, (3) kunci dipulihkan dari pola tabel xref.
    /// </summary>
    public static class ExeToPdf
    {
        public sealed record Result(byte[] Pdf, string Method, string? KeyHex);

        private const int K = 12;
        private static readonly byte[] VAYSOFT = { 0x00, 0x0B, 0x0C, 0x04, 0x0D, 0x03, 0x04, 0x0B, 0x0C, 0x03, 0x06, 0x02 };
        private static readonly byte[] MAGIC = Encoding.ASCII.GetBytes("%PDF-");
        private static int Mod(int a, int m) { int r = a % m; return r < 0 ? r + m : r; }

        /// <summary>Awal overlay (sesudah section PE terakhir); 0 bila bukan berkas PE.</summary>
        public static int OverlayStart(byte[] d)
        {
            if (d.Length < 0x40 || d[0] != 'M' || d[1] != 'Z') return 0;
            int pe = U32(d, 0x3C);
            if (pe < 0 || pe + 24 > d.Length || d[pe] != 'P' || d[pe + 1] != 'E' || d[pe + 2] != 0 || d[pe + 3] != 0) return 0;
            int nSec = U16(d, pe + 6), opt = U16(d, pe + 20);
            int tab = pe + 24 + opt, end = 0;
            for (int i = 0; i < nSec; i++)
            {
                int s = tab + i * 40;
                if (s + 40 > d.Length) break;
                int size = U32(d, s + 16), raw = U32(d, s + 20);
                if (size >= 0 && raw >= 0) end = Math.Max(end, raw + size);
            }
            return Math.Clamp(end, 0, d.Length);
        }

        public static Result Extract(byte[] data)
        {
            int start = OverlayStart(data);
            var ov = start > 0 && start < data.Length ? data[start..] : data;
            int at = IndexOf(ov, MAGIC, 0);
            if (at >= 0 && Trim(ov[at..]) is { } p) return new Result(p, "PDF tanpa penyamaran", null);
            var vs = Xor(ov, VAYSOFT, 0);
            int vat = IndexOf(vs, MAGIC, 0);
            if (vat >= 0 && Trim(vs[vat..]) is { } p2) return new Result(p2, "Kunci VaySoft", Hex(VAYSOFT));
            var r = Recover(ov);
            if (r != null) return r;
            throw new InvalidOperationException("PDF tidak ditemukan di berkas ini. Mungkin bukan hasil \"PDF to EXE\", atau isinya dikunci kata sandi.");
        }

        // ---------- pemulihan kunci dari tabel xref ----------
        private static readonly int[] KNOWN = { 10, 16, 18, 19 };
        // akhir baris entri xref yang sah: "\r\n", " \n", atau " \r"
        private static readonly int[][] PLAINS = { new[] { 0x20, 0x20, 0x0D, 0x0A }, new[] { 0x20, 0x20, 0x20, 0x0A }, new[] { 0x20, 0x20, 0x20, 0x0D } };

        private static Result? Recover(byte[] d)
        {
            int n = d.Length, stride = 60, minRows = 8, o = 0, tried = 0;
            while (o < n - minRows * stride - 20 && tried < 5000)
            {
                bool ok = true;
                foreach (int p in KNOWN)
                {
                    byte rf = d[o + p];
                    for (int k = 1; k < minRows; k++) if (d[o + p + k * stride] != rf) { ok = false; break; }
                    if (!ok) break;
                }
                if (ok)
                {
                    tried++;
                    foreach (var pl in PLAINS) { var r = TryTable(d, o, pl); if (r != null) return r; }
                }
                o++;
            }
            return null;
        }

        /// <summary>
        /// Baris tabel xref selalu 20 byte: "nnnnnnnnnn ggggg n" + akhir baris. Dari posisi yang pasti (spasi, akhir baris)
        /// didapat sebagian kunci; byte kunci lainnya dipilih hanya bila SEMUA posisi berfase sama di semua baris menjadi
        /// karakter yang sah (angka, 'n'/'f'). Kalau masih ada beberapa kemungkinan, offset objek di tabel harus menunjuk ke
        /// "N G obj". Tidak ada anggapan tentang versi PDF (dulu "%PDF-1." merusak PDF 2.0 di setiap byte ke-12).
        /// </summary>
        private static Result? TryTable(byte[] d, int o, int[] plain)
        {
            var key = new int?[K];
            int rows = 0;
            while (o + rows * 20 + 20 <= d.Length && rows < 60)
            {
                int b = o + rows * 20;
                bool good = true;
                for (int i = 0; i < KNOWN.Length; i++)
                {
                    int ki = Mod(b + KNOWN[i], K), kb = d[b + KNOWN[i]] ^ plain[i];
                    if (key[ki] is { } prev && prev != kb) { good = false; break; }
                    key[ki] = kb;
                }
                if (!good) break;
                rows++;
            }
            if (rows < 3) return null;

            var options = new List<byte>[K];
            for (int ph = 0; ph < K; ph++)
            {
                var list = new List<byte>();
                if (key[ph] is { } known) { if (PhaseFits(d, o, rows, ph, known, plain)) list.Add((byte)known); }
                else for (int k = 0; k < 256; k++) if (PhaseFits(d, o, rows, ph, k, plain)) list.Add((byte)k);
                if (list.Count == 0) return null;      // bukan tabel xref (atau akhir baris jenis lain)
                options[ph] = list;
            }
            long combos = options.Aggregate(1L, (a, l) => a * l.Count);
            if (combos > 256) return null;

            // awal PDF: posisi sebelum tabel yang "%PDF-"-nya cocok untuk salah satu kemungkinan kunci.
            // hit[fase][j][byte] = ada kemungkinan kunci yang mengubah byte itu menjadi MAGIC[j] (tanpa alokasi per byte).
            var hit = new bool[K][][];
            for (int ph = 0; ph < K; ph++)
            {
                hit[ph] = new bool[MAGIC.Length][];
                for (int j = 0; j < MAGIC.Length; j++)
                {
                    hit[ph][j] = new bool[256];
                    foreach (byte k in options[ph]) hit[ph][j][MAGIC[j] ^ k] = true;
                }
            }
            for (int pdfAt = 0; pdfAt + MAGIC.Length <= o; pdfAt++)
            {
                bool maybe = true;
                for (int j = 0; j < MAGIC.Length && maybe; j++) maybe = hit[(pdfAt + j) % K][j][d[pdfAt + j]];
                if (!maybe) continue;
                foreach (var kb in Keys(options))
                {
                    if (!Decodes(d, pdfAt, kb, MAGIC)) continue;
                    if (combos > 1 && !OffsetsPointAtObjects(d, o, rows, kb, pdfAt)) continue;
                    var outB = new byte[d.Length - pdfAt];
                    for (int i = 0; i < outB.Length; i++) outB[i] = (byte)(d[pdfAt + i] ^ kb[Mod(pdfAt + i, K)]);
                    if (Trim(outB) is not { } pdf) continue;
                    var aligned = new byte[K];
                    for (int i = 0; i < K; i++) aligned[i] = kb[Mod(pdfAt + i, K)];
                    return new Result(pdf, "Kunci dipulihkan dari tabel xref", Hex(aligned));
                }
            }
            return null;
        }

        private static bool RowCharOk(int pos, int c, int[] plain) => pos switch
        {
            10 or 16 => c == 0x20,
            17 => c == 'n' || c == 'f',
            18 => c == plain[2],
            19 => c == plain[3],
            _ => c >= '0' && c <= '9',
        };

        /// <summary>Byte kunci <paramref name="k"/> untuk fase <paramref name="ph"/> membuat semua baris tetap sah?</summary>
        private static bool PhaseFits(byte[] d, int o, int rows, int ph, int k, int[] plain)
        {
            for (int r = 0; r < rows; r++)
            {
                int b = o + r * 20;
                for (int pos = Mod(ph - b, K); pos < 20; pos += K)
                    if (!RowCharOk(pos, d[b + pos] ^ k, plain)) return false;
            }
            return true;
        }

        private static IEnumerable<byte[]> Keys(List<byte>[] options)
        {
            var idx = new int[K];
            while (true)
            {
                var kb = new byte[K];
                for (int i = 0; i < K; i++) kb[i] = options[i][idx[i]];
                yield return kb;
                int p = 0;
                while (p < K && ++idx[p] == options[p].Count) { idx[p] = 0; p++; }
                if (p == K) yield break;
            }
        }

        private static bool Decodes(byte[] d, int at, byte[] kb, byte[] word)
        {
            if (at < 0 || at + word.Length > d.Length) return false;
            for (int j = 0; j < word.Length; j++) if ((d[at + j] ^ kb[Mod(at + j, K)]) != word[j]) return false;
            return true;
        }

        /// <summary>Entri 'n' di tabel menunjuk ke "N G obj" (offset dihitung dari awal PDF).</summary>
        private static bool OffsetsPointAtObjects(byte[] d, int o, int rows, byte[] kb, int pdfAt)
        {
            int Dec(long i) => d[i] ^ kb[Mod((int)(i % K), K)];
            static bool Ws(int c) => c is 0x20 or 0x0A or 0x0D or 0x09 or 0x0C or 0x00;
            int seen = 0;
            for (int r = 0; r < rows && seen < 8; r++)
            {
                int b = o + r * 20;
                if (Dec(b + 17) != 'n') continue;
                long off = 0;
                for (int i = 0; i < 10; i++) off = off * 10 + (Dec(b + i) - '0');
                long p = pdfAt + off;
                if (p < 0 || p + 8 > d.Length) return false;
                int n = 0;
                while (p < d.Length && n < 10 && Dec(p) is >= '0' and <= '9') { p++; n++; }
                if (n == 0 || p >= d.Length || !Ws(Dec(p))) return false;
                while (p < d.Length && Ws(Dec(p))) p++;
                n = 0;
                while (p < d.Length && n < 6 && Dec(p) is >= '0' and <= '9') { p++; n++; }
                if (n == 0 || p >= d.Length || !Ws(Dec(p))) return false;
                while (p < d.Length && Ws(Dec(p))) p++;
                if (p + 3 > d.Length || Dec(p) != 'o' || Dec(p + 1) != 'b' || Dec(p + 2) != 'j') return false;
                seen++;
            }
            return seen > 0;
        }

        // ---------- utilitas ----------
        /// <summary>Potong tepat sesudah "%%EOF" terakhir (+ baris barunya).</summary>
        private static byte[]? Trim(byte[] p)
        {
            int eof = LastIndexOf(p, Encoding.ASCII.GetBytes("%%EOF"));
            if (eof < 64) return null;
            int end = eof + 5;
            while (end < p.Length && (p[end] == 0x0A || p[end] == 0x0D)) end++;
            return p[..end];
        }

        private static byte[] Xor(byte[] d, byte[] k, int phase) { var r = new byte[d.Length]; for (int i = 0; i < d.Length; i++) r[i] = (byte)(d[i] ^ k[Mod(i + phase, K)]); return r; }
        private static int IndexOf(byte[] a, byte[] p, int from) => a.AsSpan(Math.Min(from, a.Length)).IndexOf(p) is var i and >= 0 ? i + from : -1;
        private static int LastIndexOf(byte[] a, byte[] p) => a.AsSpan().LastIndexOf(p);
        private static int U16(byte[] d, int o) => o + 2 > d.Length ? 0 : d[o] | (d[o + 1] << 8);
        private static int U32(byte[] d, int o) => o < 0 || o + 4 > d.Length ? -1 : d[o] | (d[o + 1] << 8) | (d[o + 2] << 16) | (d[o + 3] << 24);
        private static string Hex(byte[] b) => Convert.ToHexString(b).ToLowerInvariant();
    }
}
