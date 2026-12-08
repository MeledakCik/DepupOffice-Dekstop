using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;

namespace DepupOfficeDesktop.Core
{
    /// <summary>
    /// Porting dari VoiceReaderManager.kt:
    /// 100% Offline Document Voice Reader (Text-To-Speech) memakai Windows SAPI 5 bawaan OS
    /// (tanpa paket NuGet eksternal). Dilengkapi dialog kontrol Play, Pause, Resume, Stop,
    /// pilihan kecepatan (0.75x, 1.0x, 1.25x, 1.5x, 2.0x), dan Bahasa (Indonesia & English).
    /// </summary>
    public sealed class VoiceReaderManager : IDisposable
    {
        private List<string> _paragraphs = new();
        private int _currentIndex = 0;
        private bool _isPlaying = false;
        private bool _isPaused = false;
        private float _speechRate = 1.0f;
        private string _langCode = "id-ID";
        private CancellationTokenSource? _cts;
        private dynamic? _activeSpVoice;
        private readonly object _lock = new();

        public event Action<int, int, string>? OnProgressUpdate;
        public event Action<bool, bool>? OnStateChange;

        public void StartReading(string text, string langCode = "id-ID")
        {
            if (string.IsNullOrWhiteSpace(text)) return;
            Stop();
            _langCode = langCode;
            _paragraphs = text.Replace("\r\n", "\n")
                              .Split('\n')
                              .Select(p => p.Trim())
                              .Where(p => !string.IsNullOrWhiteSpace(p))
                              .ToList();
            if (_paragraphs.Count == 0)
                _paragraphs.Add(text.Trim());

            _currentIndex = 0;
            _isPaused = false;
            _isPlaying = true;
            RunSpeechLoop();
        }

        private void RunSpeechLoop()
        {
            _cts?.Cancel();
            _cts = new CancellationTokenSource();
            var token = _cts.Token;

            Task.Run(() =>
            {
                try
                {
                    Type? spType = Type.GetTypeFromProgID("SAPI.SpVoice");
                    if (spType == null)
                    {
                        OnStateChange?.Invoke(false, false);
                        return;
                    }
                    dynamic voice = Activator.CreateInstance(spType)!;
                    lock (_lock) { _activeSpVoice = voice; }

                    while (_currentIndex < _paragraphs.Count && !token.IsCancellationRequested)
                    {
                        string para = _paragraphs[_currentIndex];
                        OnProgressUpdate?.Invoke(_currentIndex + 1, _paragraphs.Count, para);
                        OnStateChange?.Invoke(true, false);

                        // Rate SAPI berkisar -10 s/d +10 (0 = 1.0x)
                        int sapiRate = _speechRate switch
                        {
                            <= 0.75f => -2,
                            <= 1.0f => 0,
                            <= 1.25f => 2,
                            <= 1.5f => 4,
                            _ => 6
                        };
                        try { voice.Rate = sapiRate; } catch { }
                        try
                        {
                            // SVSFlagsAsync = 1, PurgeBeforeSpeak = 2
                            voice.Speak(para, 1);
                            while (!voice.WaitUntilDone(100))
                            {
                                if (token.IsCancellationRequested)
                                {
                                    voice.Speak("", 2);
                                    return;
                                }
                            }
                        }
                        catch { break; }

                        if (token.IsCancellationRequested || _isPaused) return;
                        _currentIndex++;
                    }

                    _isPlaying = false;
                    _isPaused = false;
                    OnStateChange?.Invoke(false, false);
                }
                catch
                {
                    OnStateChange?.Invoke(false, false);
                }
            }, token);
        }

        public void Pause()
        {
            if (!_isPlaying) return;
            _isPaused = true;
            _isPlaying = false;
            _cts?.Cancel();
            lock (_lock)
            {
                try { _activeSpVoice?.Speak("", 2); } catch { }
            }
            OnStateChange?.Invoke(false, true);
        }

        public void Resume()
        {
            if (!_isPaused || _paragraphs.Count == 0) return;
            _isPaused = false;
            _isPlaying = true;
            RunSpeechLoop();
        }

        public void Stop()
        {
            _isPlaying = false;
            _isPaused = false;
            _cts?.Cancel();
            lock (_lock)
            {
                try { _activeSpVoice?.Speak("", 2); } catch { }
            }
            _currentIndex = 0;
            OnStateChange?.Invoke(false, false);
        }

        public void SetSpeechRate(float rate)
        {
            _speechRate = rate;
            lock (_lock)
            {
                if (_activeSpVoice != null)
                {
                    int sapiRate = rate switch
                    {
                        <= 0.75f => -2,
                        <= 1.0f => 0,
                        <= 1.25f => 2,
                        <= 1.5f => 4,
                        _ => 6
                    };
                    try { _activeSpVoice.Rate = sapiRate; } catch { }
                }
            }
        }

        public void SetLanguage(string langCode) => _langCode = langCode;

        public void Dispose() => Stop();

        /// <summary>
        /// Dialog Bacakan: pratinjau paragraf yang sedang dibaca, kecepatan, bahasa suara, Putar/Jeda/Lanjutkan, Berhenti.
        /// Memakai dialog standar aplikasi (ukuran mengikuti skala layar, warna mengikuti tema).
        /// </summary>
        public static void ShowVoiceReaderDialog(Form owner, string title, string contentText)
        {
            if (string.IsNullOrWhiteSpace(contentText))
            {
                Theme.Toast(owner, "Tidak ada teks yang dapat dibacakan");
                return;
            }

            var reader = new VoiceReaderManager();
            var id = System.Globalization.CultureInfo.GetCultureInfo("id-ID");
            string lang = "id-ID";
            bool reading = false, paused = false, stopped = false;

            using var dlg = new Forms.Dlg("Bacakan", title, 540);
            var status = dlg.Label("Siap membacakan dari awal dokumen.", false, Theme.MUTED, 0);
            var box = new CardPanel { CornerRadius = 12, Height = Theme.S(132), BackColor = Theme.SURFACE, Padding = new Padding(Theme.S(14), Theme.S(10), Theme.S(6), Theme.S(10)) };
            var preview = new RichTextBox
            {
                ReadOnly = true, BorderStyle = BorderStyle.None, ScrollBars = RichTextBoxScrollBars.Vertical, DetectUrls = false, TabStop = false,
                BackColor = Theme.SURFACE, ForeColor = Theme.TEXT, Font = Theme.FontBody(10.5f), Dock = DockStyle.Fill,
                Text = contentText.Length > 400 ? contentText[..400].TrimEnd() + "…" : contentText,
            };
            preview.AccessibleName = "Teks yang dibacakan";
            Theme.DarkScrollbars(preview);
            box.Controls.Add(preview);
            dlg.Add(box);

            Segmented Choice(string[] items, int selected)
            {
                var seg = new Segmented
                {
                    Items = items, SelectedIndex = selected, Height = Theme.S(38), Font = Theme.FontLabel(9.5f, FontStyle.Bold),
                    TrackColor = Theme.SURFACE2, ThumbColor = Theme.ACCENT, ThumbTextColor = Theme.ReadableOn(Theme.ACCENT)
                };
                return seg;
            }

            dlg.Label("Kecepatan", true, Theme.TEXT, 12);
            float[] rates = { 0.75f, 1f, 1.25f, 1.5f, 2f };
            var speed = dlg.Add(Choice(rates.Select(r => r.ToString("0.##", id) + "×").ToArray(), 1));
            speed.AccessibleName = "Kecepatan membaca";
            speed.SelectedChanged += i => reader.SetSpeechRate(rates[i]);

            dlg.Label("Bahasa suara", true, Theme.TEXT, 8);
            var language = dlg.Add(Choice(new[] { "Indonesia", "Inggris" }, 0));
            language.AccessibleName = "Bahasa suara";
            language.SelectedChanged += i => { lang = i == 0 ? "id-ID" : "en-US"; reader.SetLanguage(lang); };

            Button play = null!;
            void Sync() { if (!play.IsDisposed) play.Text = paused ? "Lanjutkan" : reading ? "Jeda" : "Putar"; }
            play = dlg.Action("Putar", true, () =>
            {
                if (!reading && !paused) { reading = true; stopped = false; status.Text = "Memulai…"; reader.StartReading(contentText, lang); }
                else if (!paused) { paused = true; reader.Pause(); status.Text = "Dijeda."; }
                else { paused = false; reader.Resume(); }
                Sync();
            });
            dlg.Action("Berhenti", false, () =>
            {
                stopped = true;
                reading = paused = false;
                reader.Stop();
                status.Text = "Dihentikan. Putar untuk mulai lagi dari awal.";
                Sync();
            }, Theme.TEXT);
            dlg.Action("Tutup", false, dlg.Close, Theme.TEXT);

            reader.OnProgressUpdate += (idx, total, text) =>
            {
                if (dlg.IsDisposed || !dlg.IsHandleCreated) return;
                dlg.BeginInvoke(new Action(() =>
                {
                    status.Text = $"Membaca paragraf {idx} dari {total}…";
                    preview.Text = text;
                }));
            };
            reader.OnStateChange += (playing, isPaused) =>
            {
                if (dlg.IsDisposed || !dlg.IsHandleCreated) return;
                dlg.BeginInvoke(new Action(() =>
                {
                    reading = playing || isPaused;
                    paused = isPaused;
                    Sync();
                    if (!playing && !isPaused && !stopped) status.Text = "Selesai membacakan seluruh dokumen.";
                }));
            };

            dlg.FormClosing += (s, e) => reader.Dispose();
            dlg.ShowDialog(owner);
        }
    }
}
