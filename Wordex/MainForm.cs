using System.Diagnostics;
using System.Net.Http;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace Wordex;

public sealed class MainForm : Form
{
    private const string WordexUrl = "http://127.0.0.1:8765/";
    private readonly WebView2 webView = new() { Dock = DockStyle.Fill, Visible = false };
    private readonly Label status = new()
    {
        Dock = DockStyle.Fill,
        TextAlign = ContentAlignment.MiddleCenter,
        Text = "Iniciando o Wordex..."
    };
    private readonly CancellationTokenSource closing = new();
    private readonly HttpClient http = new(new HttpClientHandler { UseProxy = false })
    {
        Timeout = TimeSpan.FromSeconds(2)
    };
    private Process? ownedServer;

    private static string SettingsFolder => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Wordex");
    private static string FolderFile => Path.Combine(SettingsFolder, "server-folder.txt");

    public MainForm()
    {
        Text = "Wordex";
        Icon = System.Drawing.Icon.ExtractAssociatedIcon(Application.ExecutablePath);
        WindowState = FormWindowState.Maximized;
        Controls.Add(webView);
        Controls.Add(status);
        Shown += InitializeAsync;
    }

    private static bool ValidFolder(string? folder) =>
        !string.IsNullOrWhiteSpace(folder) &&
        File.Exists(Path.Combine(folder, "wordex.js")) &&
        File.Exists(Path.Combine(folder, "wordex.html")) &&
        File.Exists(Path.Combine(folder, "providers.json"));

    private string? GetServerFolder()
    {
        if (File.Exists(FolderFile))
        {
            string saved = File.ReadAllText(FolderFile).Trim();
            if (ValidFolder(saved)) return saved;
        }
        // Also support putting the executable directly in the existing Wordex folder.
        if (ValidFolder(AppContext.BaseDirectory)) return AppContext.BaseDirectory;

        while (true)
        {
            using var dialog = new FolderBrowserDialog
            {
                Description = "Selecione a pasta do Wordex (wordex.js, wordex.html e providers.json).",
                UseDescriptionForTitle = true,
                ShowNewFolderButton = false
            };
            if (dialog.ShowDialog(this) != DialogResult.OK) return null;
            if (!ValidFolder(dialog.SelectedPath))
            {
                MessageBox.Show(this, "A pasta deve conter wordex.js, wordex.html e providers.json.",
                    "Wordex", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                continue;
            }
            Directory.CreateDirectory(SettingsFolder);
            File.WriteAllText(FolderFile, dialog.SelectedPath);
            return dialog.SelectedPath;
        }
    }

    private async Task<bool> ServerReadyAsync(CancellationToken token)
    {
        try
        {
            using var response = await http.GetAsync(WordexUrl, token);
            if (!response.IsSuccessStatusCode) return false;
            string html = await response.Content.ReadAsStringAsync(token);
            return html.Contains("<title>Wordex", StringComparison.OrdinalIgnoreCase);
        }
        catch (HttpRequestException) { return false; }
        catch (OperationCanceledException) when (!token.IsCancellationRequested) { return false; }
    }

    private void StartServer(string folder)
    {
        var start = new ProcessStartInfo
        {
            FileName = "node.exe",
            WorkingDirectory = folder,
            UseShellExecute = false,
            CreateNoWindow = false
        };
        start.ArgumentList.Add("wordex.js");
        // The existing interactive provider/model selection uses the console.
        // Only suppress the final automatic opening of the editor in Edge.
        start.Environment["WORDEX_DESKTOP"] = "1";
        ownedServer = Process.Start(start) ?? throw new InvalidOperationException("Não foi possível iniciar o Node.js.");
    }

    private async void InitializeAsync(object? sender, EventArgs e)
    {
        var token = closing.Token;
        try
        {
            if (!await ServerReadyAsync(token))
            {
                token.ThrowIfCancellationRequested();
                string? folder = GetServerFolder();
                if (folder == null) { Close(); return; }
                status.Text = "Selecione o provedor e o modelo na janela do servidor.\n\nO Wordex abrirá automaticamente após a configuração.";
                StartServer(folder);
                while (!await ServerReadyAsync(token))
                {
                    token.ThrowIfCancellationRequested();
                    if (ownedServer.HasExited)
                        throw new InvalidOperationException($"O servidor Node.js encerrou antes de iniciar (código {ownedServer.ExitCode}). Verifique a configuração do provedor e tente novamente.");
                    await Task.Delay(750, token);
                }
            }
            token.ThrowIfCancellationRequested();
            status.Text = "Carregando o editor...";
            var environment = await CoreWebView2Environment.CreateAsync(
                userDataFolder: Path.Combine(SettingsFolder, "WebView2"));
            token.ThrowIfCancellationRequested();
            await webView.EnsureCoreWebView2Async(environment);
            token.ThrowIfCancellationRequested();
            webView.CoreWebView2.Settings.AreBrowserAcceleratorKeysEnabled = false;
            webView.CoreWebView2.Settings.HiddenPdfToolbarItems |=
                CoreWebView2PdfToolbarItems.Save | CoreWebView2PdfToolbarItems.SaveAs;
            webView.NavigationCompleted += NavigationCompleted;
            webView.Visible = true;
            webView.BringToFront();
            status.Visible = false;
            webView.CoreWebView2.Navigate(WordexUrl);
            Activate();
        }
        catch (OperationCanceledException) when (token.IsCancellationRequested) { }
        catch (Exception ex)
        {
            if (IsDisposed || Disposing || token.IsCancellationRequested) return;
            MessageBox.Show(this, "Não foi possível iniciar o Wordex.\n\n" + ex.Message,
                "Wordex", MessageBoxButtons.OK, MessageBoxIcon.Error);
            Close();
        }
    }

    private void NavigationCompleted(object? sender, CoreWebView2NavigationCompletedEventArgs e)
    {
        if (e.IsSuccess || webView.Source?.AbsoluteUri != WordexUrl) return;
        var result = MessageBox.Show(this,
            "Não foi possível abrir o Wordex.\n\n" + e.WebErrorStatus,
            "Wordex", MessageBoxButtons.RetryCancel, MessageBoxIcon.Warning);
        if (result == DialogResult.Retry) webView.CoreWebView2.Navigate(WordexUrl);
        else Close();
    }

    protected override void OnFormClosed(FormClosedEventArgs e)
    {
        closing.Cancel();
        // A server started outside this application is never terminated here.
        if (ownedServer != null)
        {
            try { if (!ownedServer.HasExited) ownedServer.Kill(); }
            catch (InvalidOperationException) { }
            catch (System.ComponentModel.Win32Exception) { }
            finally { ownedServer.Dispose(); }
        }
        http.Dispose();
        closing.Dispose();
        base.OnFormClosed(e);
    }
}
