// Uses a fresh key pair, never the real issuer's private key.
using System.Security.Cryptography;
using System.Text.Json;
using Wordex.LicenseManager;
using Wordex.Server;

var dir = Path.Combine(Path.GetTempPath(), "wordex-license-test-" + Guid.NewGuid().ToString("N"));
Directory.CreateDirectory(dir);
try
{
    using var rsa = RSA.Create(3072);
    var aes = RandomNumberGenerator.GetBytes(32);
    var material = new VerifierMaterial(Convert.ToBase64String(rsa.ExportSubjectPublicKeyInfo()), Convert.ToBase64String(aes));
    const string uuid = "ABCDEFAB-1234-4321-ABCD-ABCD12345678";
    const string other = "11111111-2222-3333-4444-555555555555";
    var date = new DateOnly(2027, 1, 17);
    var service = new LicenseService(dir, material, () => uuid, () => date);
    string Issue(LicensePayload p) => LicenseContract.Issue(p, rsa, aes);
    void Check(bool condition, string label)
    {
        if (!condition) throw new Exception("FALHA: " + label);
        Console.WriteLine("OK " + label);
    }
    var temporary = new LicensePayload("v1", "temporary", null, null, "LIBERADO", "2027-01-17");
    var personal = new LicensePayload("v1", "personal", null, null, uuid, null);
    var first = new LicensePayload("v1", "first", Guid.NewGuid().ToString("N"), 1, uuid, null);
    var additional = first with { Kind = "additional", Sequence = 2 };
    var absent = service.Status();
    Check(!absent.valid && LicenseContract.DecodeRequest(absent.requestCode!) == uuid, "ausente e identificação");
    Check(service.Install(Issue(temporary)).valid, "temporária inclusive no dia de expiração");
    var noUuid = new LicenseService(dir, material, () => throw new InvalidOperationException(), () => date);
    Check(noUuid.Status().valid, "temporária sem WMI");
    date = date.AddDays(1);
    Check(!service.Status().valid, "expiração após a meia-noite");
    date = date.AddDays(-1);
    Check(service.Install(Issue(personal)).valid && service.Status().kind == "personal", "pessoal");
    Check(service.Install(Issue(first)).valid && service.Status().kind == "first", "primeira");
    Check(service.Install(Issue(additional)).valid && service.Status().kind == "additional", "adicional");
    var file = Path.Combine(dir, "license.txt");
    var previous = File.ReadAllText(file);
    Check(!service.Install(Issue(personal with { UUID = other })).valid, "outra máquina");
    Check(!service.Install(Issue(personal with { Version = "v2" })).valid, "versão divergente");
    var env = JsonSerializer.Deserialize<LicenseEnvelope>(LicenseContract.Decode(previous[LicenseContract.LicensePrefix.Length..]))!;
    var signature = LicenseContract.Decode(env.Signature); signature[0] ^= 1;
    var altered = LicenseContract.LicensePrefix + LicenseContract.Encode(JsonSerializer.SerializeToUtf8Bytes(env with { Signature = LicenseContract.Encode(signature) }));
    Check(!service.Install(altered).valid, "assinatura adulterada");
    using var wrong = RSA.Create(3072);
    Check(!service.Install(LicenseContract.Issue(personal, wrong, aes)).valid, "chave de outro emissor");
    Check(!service.Install("WXLIC1.???").valid && !service.Install(new string('x', 101001)).valid, "malformada e limite");
    Check(File.ReadAllText(file) == previous && service.Status().valid, "instalação rejeitada preserva licença anterior");
    Check(!noUuid.Status().valid, "perpétua sem WMI não valida");
    File.Delete(file);
    Check(!service.Status().valid, "remoção revoga autorização das novas solicitações");
}
finally { Directory.Delete(dir, true); }
