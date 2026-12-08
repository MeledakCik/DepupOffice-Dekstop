using System;
using System.IO;
using System.IO.Pipes;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace DepupOfficeDesktop.Core
{
    /// <summary>
    /// Satu jendela Depup Office per sesi Windows. Membuka berkas dari Explorer saat aplikasi sudah berjalan mengirim
    /// jalurnya ke jendela yang ada lewat pipa bernama (hanya bisa disambung akun Windows yang sama), lalu proses kedua
    /// selesai. Bila jendela pertama tidak menjawab, proses kedua tetap berjalan sebagai jendela baru.
    /// </summary>
    public sealed class SingleInstance : IDisposable
    {
        private const string Name = "DepupOfficeDesktop.SatuJendela";
        private readonly Mutex? _mutex;
        private readonly CancellationTokenSource _stop = new();

        public bool IsFirst { get; }

        private SingleInstance(Mutex? mutex, bool first) { _mutex = mutex; IsFirst = first; }

        /// <summary>
        /// Nama pipa per akun dan sesi Windows. Hash harus stabil antarproses (string.GetHashCode() diacak tiap proses di .NET,
        /// jadi proses kedua tidak akan menemukan pipa proses pertama).
        /// </summary>
        private static readonly string PipeName = MakePipeName();

        private static string MakePipeName()
        {
            string who = Environment.UserDomainName + "\\" + Environment.UserName;
            string hash = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(Encoding.UTF8.GetBytes(who)))[..16];
            int session;
            using (var p = System.Diagnostics.Process.GetCurrentProcess()) session = p.SessionId;
            return $"{Name}.{hash}.{session}";
        }

        public static SingleInstance Acquire()
        {
            try
            {
                var m = new Mutex(true, @"Local\" + Name, out bool created);
                return new SingleInstance(m, created);
            }
            catch (Exception ex) when (ex is UnauthorizedAccessException or IOException or WaitHandleCannotBeOpenedException)
            {
                return new SingleInstance(null, true);
            }
        }

        /// <summary>Kirim jalur berkas (boleh kosong: cukup tampilkan jendela) ke jendela pertama. true = diterima.</summary>
        public bool Forward(string path)
        {
            AllowSetForegroundWindow(-1);   // ASFW_ANY: jendela pertama boleh maju ke depan
            for (int attempt = 0; attempt < 3; attempt++)
            {
                try
                {
                    using var pipe = new NamedPipeClientStream(".", PipeName, PipeDirection.InOut, PipeOptions.CurrentUserOnly);
                    pipe.Connect(2000);
                    byte[] data = Encoding.UTF8.GetBytes(path);
                    pipe.Write(BitConverter.GetBytes(data.Length));
                    pipe.Write(data);
                    pipe.Flush();
                    return pipe.ReadByte() == 1;   // jawaban dari jendela pertama
                }
                catch (Exception ex) when (ex is TimeoutException or IOException or UnauthorizedAccessException)
                {
                    Thread.Sleep(400);   // jendela pertama mungkin masih memuat
                }
            }
            return false;
        }

        /// <summary>Terima jalur dari proses lain. <paramref name="received"/> dipanggil di utas latar.</summary>
        public void Listen(Action<string> received)
        {
            if (!IsFirst) return;
            var token = _stop.Token;
            Task.Run(async () =>
            {
                while (!token.IsCancellationRequested)
                {
                    try
                    {
                        using var pipe = new NamedPipeServerStream(PipeName, PipeDirection.InOut, 1, PipeTransmissionMode.Byte,
                            PipeOptions.Asynchronous | PipeOptions.CurrentUserOnly);
                        await pipe.WaitForConnectionAsync(token).ConfigureAwait(false);
                        var len = new byte[4];
                        await pipe.ReadExactlyAsync(len, token).ConfigureAwait(false);
                        int n = BitConverter.ToInt32(len, 0);
                        if (n < 0 || n > 32 * 1024) continue;
                        var data = new byte[n];
                        await pipe.ReadExactlyAsync(data, token).ConfigureAwait(false);
                        received(Encoding.UTF8.GetString(data));
                        pipe.WriteByte(1);
                        pipe.Flush();
                    }
                    catch (OperationCanceledException) { return; }
                    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or EndOfStreamException or InvalidOperationException)
                    {
                        await Task.Delay(200, CancellationToken.None).ConfigureAwait(false);
                    }
                }
            }, token);
        }

        public void Dispose()
        {
            _stop.Cancel();
            if (_mutex != null && IsFirst)
            {
                try { _mutex.ReleaseMutex(); } catch (ApplicationException) { }
            }
            _mutex?.Dispose();
            _stop.Dispose();
        }

        [DllImport("user32.dll")]
        private static extern bool AllowSetForegroundWindow(int processId);
    }
}
