using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace Wordex.LicenseManager;

// Este arquivo pode ser compartilhado com a API quando ela for integrada.
// A chave de verificação deve ser incorporada à API, não carregada de um arquivo
// controlável pelo cliente. O material privado nunca deve acompanhar a API.
public sealed record LicensePayload(string Version, string Kind, string? UniqueId, int? Sequence, string UUID, string? Expiration);
public sealed record MachineRequest(string UUID);
public sealed record VerifierMaterial(string PublicKey, string EncryptionKey);
public sealed record LicenseEnvelope(string Nonce, string Ciphertext, string Tag, string Signature);

public static class LicenseContract
{
    public const string RequestPrefix = "WXREQ1.";
    public const string LicensePrefix = "WXLIC1.";
    private static readonly byte[] Domain = Encoding.UTF8.GetBytes("WORDEX-LICENSE-WXLIC1");

    public static string NormalizeUuid(string value)
    {
        if (!Guid.TryParse(value.Trim(), out var uuid) || uuid == Guid.Empty ||
            uuid == Guid.Parse("ffffffff-ffff-ffff-ffff-ffffffffffff"))
            throw new InvalidDataException("UUID SMBIOS inválida ou genérica.");
        return uuid.ToString("D").ToUpperInvariant();
    }
    public static string EncodeRequest(string uuid) => RequestPrefix + Encode(JsonSerializer.SerializeToUtf8Bytes(new MachineRequest(NormalizeUuid(uuid))));
    public static string DecodeRequest(string input)
    {
        input = input.Trim();
        if (!input.StartsWith(RequestPrefix, StringComparison.Ordinal))
            throw new InvalidDataException("A chave de identificação deve começar com WXREQ1.");
        var req = JsonSerializer.Deserialize<MachineRequest>(Decode(input[RequestPrefix.Length..])) ?? throw new InvalidDataException("Chave inválida.");
        return NormalizeUuid(req.UUID);
    }
    public static string Encode(byte[] bytes) => Convert.ToBase64String(bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_');
    public static byte[] Decode(string value)
    {
        if (value.Length > 100_000) throw new InvalidDataException("Chave muito extensa.");
        value = value.Replace('-', '+').Replace('_', '/');
        return Convert.FromBase64String(value.PadRight((value.Length + 3) / 4 * 4, '='));
    }
    private static byte[] SignedBytes(byte[] nonce, byte[] cipher, byte[] tag)
        => [.. Domain, .. nonce, .. tag, .. cipher];

    public static string Issue(LicensePayload payload, RSA signingKey, byte[] encryptionKey)
    {
        ValidateShape(payload);
        byte[] plain = JsonSerializer.SerializeToUtf8Bytes(payload);
        byte[] nonce = RandomNumberGenerator.GetBytes(12);
        byte[] cipher = new byte[plain.Length], tag = new byte[16];
        using (var aes = new AesGcm(encryptionKey, 16)) aes.Encrypt(nonce, plain, cipher, tag, Domain);
        var signature = signingKey.SignData(SignedBytes(nonce, cipher, tag), HashAlgorithmName.SHA256, RSASignaturePadding.Pss);
        var envelope = new LicenseEnvelope(Encode(nonce), Encode(cipher), Encode(tag), Encode(signature));
        return LicensePrefix + Encode(JsonSerializer.SerializeToUtf8Bytes(envelope));
    }
    public static LicensePayload Read(string text, RSA publicKey, byte[] encryptionKey)
    {
        text = text.Trim();
        if (!text.StartsWith(LicensePrefix, StringComparison.Ordinal)) throw new InvalidDataException("Formato de licença desconhecido.");
        var env = JsonSerializer.Deserialize<LicenseEnvelope>(Decode(text[LicensePrefix.Length..])) ?? throw new InvalidDataException("Licença vazia.");
        byte[] nonce = Decode(env.Nonce), cipher = Decode(env.Ciphertext), tag = Decode(env.Tag), signature = Decode(env.Signature);
        if (nonce.Length != 12 || tag.Length != 16 || !publicKey.VerifyData(SignedBytes(nonce, cipher, tag), signature, HashAlgorithmName.SHA256, RSASignaturePadding.Pss))
            throw new InvalidDataException("Assinatura da licença inválida.");
        byte[] plain = new byte[cipher.Length];
        using (var aes = new AesGcm(encryptionKey, 16)) aes.Decrypt(nonce, cipher, tag, plain, Domain);
        var payload = JsonSerializer.Deserialize<LicensePayload>(plain) ?? throw new InvalidDataException("Licença vazia.");
        ValidateShape(payload);
        return payload;
    }
    public static void ValidateShape(LicensePayload p)
    {
        if (string.IsNullOrWhiteSpace(p.Version) || p.Version.Length > 25)
            throw new InvalidDataException("Versão inválida.");
        if (p.Kind == "temporary")
        {
            if (p.UUID != "LIBERADO" || p.UniqueId != null || p.Sequence != null ||
                !DateOnly.TryParseExact(p.Expiration, "yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out _))
                throw new InvalidDataException("Licença temporária inválida.");
            return;
        }
        if (NormalizeUuid(p.UUID) != p.UUID || p.Expiration != null)
            throw new InvalidDataException("Vínculo da licença inválido.");
        if (p.Kind == "personal")
        {
            if (p.UniqueId != null || p.Sequence != null) throw new InvalidDataException("Licença pessoal inválida.");
            return;
        }
        if (p.Kind != "first" && p.Kind != "additional") throw new InvalidDataException("Modalidade inválida.");
        if (p.UniqueId == null || p.UniqueId.Length != 32 || !p.UniqueId.All(Uri.IsHexDigit) ||
            p.Sequence == null || p.Sequence < 1 || (p.Kind == "first") != (p.Sequence == 1))
            throw new InvalidDataException("Família ou sequência inválida.");
    }
    // A versão esperada é fixa no binário; UUID é consultada apenas se necessária.
    public static LicensePayload ValidateForMachine(string text, VerifierMaterial material, string expectedVersion, string uuid, DateOnly today)
        => ValidateForMachine(text, material, expectedVersion, () => uuid, today);

    public static LicensePayload ValidateForMachine(string text, VerifierMaterial material, string expectedVersion, Func<string> uuid, DateOnly today)
    {
        using var rsa = RSA.Create();
        rsa.ImportSubjectPublicKeyInfo(Convert.FromBase64String(material.PublicKey), out _);
        var p = Read(text, rsa, Convert.FromBase64String(material.EncryptionKey));
        if (!string.Equals(p.Version, expectedVersion, StringComparison.Ordinal))
            throw new InvalidDataException("Versão de licença inválida.");
        if (p.Kind == "temporary")
        {
            var expiration = DateOnly.ParseExact(p.Expiration!, "yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture);
            if (today > expiration) throw new InvalidDataException("Licença temporária expirada.");
        }
        else if (p.UUID != NormalizeUuid(uuid())) throw new InvalidDataException("Licença pertence a outra máquina.");
        return p;
    }
}
