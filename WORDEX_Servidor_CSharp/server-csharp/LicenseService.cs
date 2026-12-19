using System.Management;
using System.Text;
using System.Text.Json;
using Wordex.LicenseManager;

namespace Wordex.Server;

internal sealed record LicenseState(bool valid, string? kind, string? expiration, string message, string? requestCode);

internal sealed class LicenseService
{
    internal const string ExpectedVersion = "v1";
    internal const int MaxLicenseBytes = 101_000;
    private readonly string path;
    private readonly VerifierMaterial material;
    private readonly object gate = new();
    private string? cachedUuid;
    private readonly Func<string> machineUuid;
    private readonly Func<DateOnly> today;

    public LicenseService() : this(AppContext.BaseDirectory, LoadMaterial()) { }

    // Separate constructor permits isolated tests with ephemeral issuer material.
    internal LicenseService(string directory, VerifierMaterial material, Func<string>? machineUuid = null, Func<DateOnly>? today = null)
    {
        path = Path.Combine(directory, "license.txt");
        this.material = material;
        this.machineUuid = machineUuid ?? LocalUuid;
        this.today = today ?? (() => DateOnly.FromDateTime(DateTime.Now));
    }

    private static VerifierMaterial LoadMaterial()
    {
        using var resource = typeof(LicenseService).Assembly.GetManifestResourceStream("Wordex.Server.VerifierMaterial")
            ?? throw new InvalidDataException("Material de verificação não incorporado.");
        return JsonSerializer.Deserialize<VerifierMaterial>(resource)
            ?? throw new InvalidDataException("Material de verificação inválido.");
    }

    private string LocalUuid()
    {
        if (cachedUuid != null) return cachedUuid;
        using var searcher = new ManagementObjectSearcher("SELECT UUID FROM Win32_ComputerSystemProduct");
        using var result = searcher.Get();
        foreach (ManagementObject item in result)
            using (item) { return cachedUuid = LicenseContract.NormalizeUuid(Convert.ToString(item["UUID"]) ?? ""); }
        throw new InvalidDataException("Não foi possível localizar a UUID SMBIOS desta máquina.");
    }

    private string? RequestCode()
    {
        try { return LicenseContract.EncodeRequest(machineUuid()); }
        catch (Exception) { return null; }
    }

    private LicenseState Validate(string text)
    {
        // A licença temporária independe do SMBIOS. As demais usam a UUID local.
        var payload = LicenseContract.ValidateForMachine(text, material, ExpectedVersion, machineUuid, today());
        return new(true, payload.Kind, payload.Expiration, "Licença válida.", null);
    }

    private static string ReadLicense(string file)
    {
        using var stream = File.OpenRead(file);
        if (stream.Length > MaxLicenseBytes) throw new InvalidDataException("Licença muito extensa.");
        using var reader = new StreamReader(stream, Encoding.UTF8, true);
        var chars = new char[MaxLicenseBytes + 1];
        int count = reader.ReadBlock(chars, 0, chars.Length);
        if (count > MaxLicenseBytes) throw new InvalidDataException("Licença muito extensa.");
        return new string(chars, 0, count);
    }

    public LicenseState Status()
    {
        lock (gate)
        {
            try { return Validate(ReadLicense(path)); }
            catch (FileNotFoundException) { return Invalid("Licença não encontrada."); }
            catch (InvalidDataException e) { return Invalid(e.Message); }
            catch (Exception) { return Invalid("Não foi possível validar a licença."); }
        }
    }

    private LicenseState Invalid(string message) => new(false, null, null, message, RequestCode());

    public LicenseState Install(string? text)
    {
        lock (gate)
        {
            if (string.IsNullOrWhiteSpace(text) || Encoding.UTF8.GetByteCount(text) > MaxLicenseBytes)
                return Invalid("Informe uma chave de licença válida.");
            text = text.Trim();
            LicenseState state;
            try { state = Validate(text); }
            catch (InvalidDataException e) { return Invalid(e.Message); }
            catch (Exception) { return Invalid("Não foi possível validar a chave de licença."); }

            // Never replace an existing license unless the candidate passed every check.
            var temporary = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                using (var stream = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    stream.Write(Encoding.UTF8.GetBytes(text));
                    stream.Flush(true);
                }
                File.Move(temporary, path, overwrite: true);
                return state;
            }
            catch (Exception) { return Invalid("Não foi possível salvar license.txt na pasta do executável da API."); }
            finally { try { File.Delete(temporary); } catch { } }
        }
    }
}
