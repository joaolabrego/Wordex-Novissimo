namespace Wordex.LicenseManager;

internal static class Program
{
    [STAThread]
    static void Main()
    {
        ApplicationConfiguration.Initialize();
        try
        {
            using var mutex = new System.Threading.Mutex(true, @"Local\Wordex.LicenseManager", out bool first);
            if (!first) { MessageBox.Show("O emissor já está aberto.", "Wordex"); return; }
            var root = AppContext.BaseDirectory;
            var database = new LicenseDatabase(Path.Combine(root, "licenses.db"));
            using var crypto = new LicenseCrypto(root, database.HasIssued());
            Application.Run(new MainForm(database, crypto));
        }
        catch (Exception ex)
        {
            MessageBox.Show(ex.Message, "Não foi possível iniciar o emissor", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}
