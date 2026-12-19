using System.Management;
using System.Security.Cryptography;
using System.Text.Json;

namespace Wordex.LicenseManager;

internal sealed class LicenseCrypto : IDisposable
{
    private readonly RSA rsa = RSA.Create();
    private readonly byte[] aesKey;
    private sealed record PrivateMaterial(string PrivateKey, string EncryptionKey);
    public LicenseCrypto(string root, bool hasIssued)
    {
        var file = Path.Combine(root, "issuer.keys");
        if (!File.Exists(file))
        {
            if (hasIssued) throw new InvalidOperationException("O banco contém emissões anteriores, mas issuer.keys não foi encontrado. Restaure as chaves originais; não será gerada outra chave automaticamente.");
            rsa.KeySize = 3072;
            aesKey = RandomNumberGenerator.GetBytes(32);
            var data = JsonSerializer.SerializeToUtf8Bytes(new PrivateMaterial(Convert.ToBase64String(rsa.ExportPkcs8PrivateKey()), Convert.ToBase64String(aesKey)));
            try
            {
                var protectedBytes = ProtectedData.Protect(data, null, DataProtectionScope.CurrentUser);
                using var stream = new FileStream(file, FileMode.CreateNew, FileAccess.Write, FileShare.None);
                stream.Write(protectedBytes); stream.Flush(true);
            }
            finally { CryptographicOperations.ZeroMemory(data); }
        }
        else
        {
            var data = ProtectedData.Unprotect(File.ReadAllBytes(file), null, DataProtectionScope.CurrentUser);
            try
            {
                var material = JsonSerializer.Deserialize<PrivateMaterial>(data) ?? throw new InvalidDataException("Chaves inválidas.");
                rsa.ImportPkcs8PrivateKey(Convert.FromBase64String(material.PrivateKey), out _);
                aesKey = Convert.FromBase64String(material.EncryptionKey);
                if (aesKey.Length != 32) throw new InvalidDataException("Chave de criptografia inválida.");
            }
            finally { CryptographicOperations.ZeroMemory(data); }
        }
    }
    public string Issue(LicensePayload p) => LicenseContract.Issue(p, rsa, aesKey);
    public LicensePayload Read(string text) => LicenseContract.Read(text, rsa, aesKey);
    public string VerifierJson() => JsonSerializer.Serialize(new VerifierMaterial(Convert.ToBase64String(rsa.ExportSubjectPublicKeyInfo()), Convert.ToBase64String(aesKey)), new JsonSerializerOptions { WriteIndented = true });
    public static string LocalUuid()
    {
        using var searcher = new ManagementObjectSearcher("SELECT UUID FROM Win32_ComputerSystemProduct");
        using var result = searcher.Get();
        foreach (ManagementObject item in result)
        {
            using (item) { return LicenseContract.NormalizeUuid(Convert.ToString(item["UUID"]) ?? ""); }
        }
        throw new InvalidOperationException("Não foi possível localizar a UUID SMBIOS desta máquina.");
    }
    public void Dispose() { rsa.Dispose(); CryptographicOperations.ZeroMemory(aesKey); }
}
