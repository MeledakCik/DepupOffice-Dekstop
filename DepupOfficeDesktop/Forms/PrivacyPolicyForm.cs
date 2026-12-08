using System;
using System.Drawing;
using System.IO;
using System.Net.NetworkInformation;
using System.Threading.Tasks;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace DepupOfficeDesktop.Forms
{
    /// <summary>
    /// Kebijakan privasi: versi terbaru dari situs resmi bila tersambung internet, otomatis beralih ke salinan di komputer
    /// ini (Documents\DepupOffice\privacy.html) bila tidak. Ditampilkan dengan Microsoft Edge WebView2, mesin yang sama
    /// dengan pembaca dokumen Word, jadi halaman tampil rapi dan mengikuti tema terang/gelap aplikasi (kontrol IE lama
    /// berjalan dalam mode IE7 dan tidak bisa menampilkan gayanya). Tautan lain (donasi, email, GitHub) dibuka di
    /// browser atau aplikasi email.
    /// </summary>
    public class PrivacyPolicyForm : Form
    {
        private readonly WebView2 _web;
        private readonly Label _message;
        private Label _status = null!;
        private Button _btnSource = null!;
        private bool _offline;
        private bool _ready;

        private static int S(int v) => Theme.S(v);

        public PrivacyPolicyForm()
        {
            Theme.SetDpi(DeviceDpi);
            Text = "Kebijakan privasi — " + Theme.AppName;
            Size = new Size(S(960), S(760));
            MinimumSize = new Size(S(700), S(480));
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Theme.BG;
            KeyPreview = true;

            PrivacyManager.EnsurePrivacyFileExists();
            _web = new WebView2 { Dock = DockStyle.Fill, DefaultBackgroundColor = Theme.BG, Visible = false };
            _message = new Label
            {
                Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleCenter, Font = Theme.FontBody(11f), ForeColor = Theme.MUTED,
                BackColor = Theme.BG, Text = "Memuat kebijakan privasi…", UseMnemonic = false
            };
            BuildUi();
            Shown += async (s, e) => await ShowPolicyAsync(online: NetworkInterface.GetIsNetworkAvailable());
        }

        protected override void OnHandleCreated(EventArgs e) { base.OnHandleCreated(e); Theme.ApplyWindowChrome(this); }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Escape) { Close(); e.Handled = true; return; }
            base.OnKeyDown(e);
        }

        private void BuildUi()
        {
            var header = new Panel { Dock = DockStyle.Top, Height = S(68), BackColor = Theme.SURFACE };

            var chip = new IconChip { Size = new Size(S(40), S(40)), Radius = S(12), Bg = Theme.SUCCESS_BG, Fg = Theme.SUCCESS, Icon = CardIcon.Shield, Location = new Point(S(18), S(14)) };
            var title = new Label
            {
                Text = "Kebijakan privasi", Font = Theme.FontHead(13f), ForeColor = Theme.TEXT, AutoSize = true, UseMnemonic = false,
                Location = new Point(S(70), S(12))
            };
            _status = new Label
            {
                Text = "Memuat…", Font = Theme.FontBody(9f), ForeColor = Theme.MUTED, AutoEllipsis = true, UseMnemonic = false,
                Location = new Point(S(70), S(38)), Size = new Size(S(320), S(20))
            };

            var actions = new FlowLayoutPanel
            {
                Dock = DockStyle.Right, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false,
                FlowDirection = FlowDirection.RightToLeft, BackColor = Theme.SURFACE, Padding = new Padding(0, S(15), S(14), 0)
            };
            var btnClose = Theme.CreateButton("Tutup", true, Theme.ACCENT, S(38), S(88));
            btnClose.Click += (s, e) => Close();
            var btnBrowser = Theme.CreateButton("Buka di browser", false, Theme.TEXT, S(38));
            btnBrowser.Click += (s, e) => ShellOpen.Open(_offline ? new Uri(PrivacyManager.GetPrivacyHtmlPath()).AbsoluteUri : PrivacyManager.OfficialPrivacyUrl);
            _btnSource = Theme.CreateButton("Versi offline", false, Theme.TEXT, S(38));
            _btnSource.Click += async (s, e) => await ShowPolicyAsync(online: _offline);
            foreach (var b in new Control[] { btnClose, btnBrowser, _btnSource }) b.Margin = new Padding(S(8), 0, 0, 0);
            actions.Controls.AddRange(new Control[] { btnClose, btnBrowser, _btnSource });

            header.Controls.Add(chip);
            header.Controls.Add(title);
            header.Controls.Add(_status);
            header.Controls.Add(actions);
            header.Resize += (s, e) => _status.Width = Math.Max(S(120), actions.Left - _status.Left - S(12));

            Controls.Add(_web);
            Controls.Add(_message);
            Controls.Add(new Panel { Dock = DockStyle.Top, Height = 1, BackColor = Theme.LINE });
            Controls.Add(header);
            AcceptButton = btnClose;
        }

        private async Task<bool> EnsureCoreAsync()
        {
            if (_ready) return true;
            try
            {
                var env = await CoreWebView2Environment.CreateAsync(null, OfficeWebView.UserDataFolder,
                    new CoreWebView2EnvironmentOptions("--disable-features=msSmartScreenProtection"));
                await _web.EnsureCoreWebView2Async(env);
                var core = _web.CoreWebView2;
                try { core.Profile.PreferredColorScheme = Theme.Dark ? CoreWebView2PreferredColorScheme.Dark : CoreWebView2PreferredColorScheme.Light; } catch { }
                core.Settings.AreDevToolsEnabled = false;
                core.Settings.IsStatusBarEnabled = false;
                core.Settings.IsGeneralAutofillEnabled = false;
                core.Settings.IsPasswordAutosaveEnabled = false;
                core.NavigationStarting += (s, e) =>
                {
                    if (IsPolicyPage(e.Uri)) return;
                    e.Cancel = true;
                    OpenExternal(e.Uri);
                };
                core.NewWindowRequested += (s, e) => { e.Handled = true; OpenExternal(e.Uri); };
                core.NavigationCompleted += (s, e) =>
                {
                    if (!e.IsSuccess && !_offline) { _ = ShowPolicyAsync(online: false, fellBack: true); return; }
                    _message.Visible = false;
                    _web.Visible = true;
                };
                _ready = true;
                return true;
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                return false;
            }
        }

        /// <summary>Tampilkan versi daring (situs resmi) atau versi offline (berkas di komputer ini).</summary>
        private async Task ShowPolicyAsync(bool online, bool fellBack = false)
        {
            if (IsDisposed) return;
            _offline = !online;
            _btnSource.Text = _offline ? "Versi terbaru" : "Versi offline";
            _status.Text = _offline
                ? (fellBack ? "Tidak tersambung ke internet · menampilkan salinan di komputer ini" : "Salinan di komputer ini")
                : "Versi terbaru dari " + new Uri(PrivacyManager.OfficialPrivacyUrl).Host;
            if (!await EnsureCoreAsync())
            {
                _web.Visible = false;
                _message.Visible = true;
                _message.Text = "Komponen tampilan Microsoft Edge WebView2 tidak tersedia di PC ini.\nPilih “Buka di browser” untuk membaca kebijakan privasi.";
                return;
            }
            if (IsDisposed) return;
            if (_offline)
            {
                PrivacyManager.EnsurePrivacyFileExists();
                string path = PrivacyManager.GetPrivacyHtmlPath();
                if (File.Exists(path)) _web.CoreWebView2.Navigate(new Uri(path).AbsoluteUri);
                else _web.CoreWebView2.NavigateToString(PrivacyManager.DefaultPrivacyHtmlResource);
            }
            else _web.CoreWebView2.Navigate(PrivacyManager.OfficialPrivacyUrl);
        }

        private static bool IsPolicyPage(string uri)
        {
            if (uri.StartsWith("about:", StringComparison.OrdinalIgnoreCase) || uri.StartsWith("data:", StringComparison.OrdinalIgnoreCase)) return true;
            if (!Uri.TryCreate(uri, UriKind.Absolute, out var u)) return false;
            if (u.IsFile)
                return string.Equals(Path.GetFullPath(u.LocalPath), Path.GetFullPath(PrivacyManager.GetPrivacyHtmlPath()), StringComparison.OrdinalIgnoreCase);
            var official = new Uri(PrivacyManager.OfficialPrivacyUrl);
            return u.Scheme == Uri.UriSchemeHttps && string.Equals(u.Host, official.Host, StringComparison.OrdinalIgnoreCase)
                   && u.AbsolutePath.StartsWith("/office", StringComparison.OrdinalIgnoreCase);
        }

        private static void OpenExternal(string uri)
        {
            if (uri.StartsWith("https://", StringComparison.OrdinalIgnoreCase) || uri.StartsWith("http://", StringComparison.OrdinalIgnoreCase)
                || uri.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase))
                ShellOpen.Open(uri);
        }
    }
}
