using System.Data;
using System.Globalization;
using Microsoft.Data.Sqlite;

namespace Wordex.LicenseManager;

internal sealed class LicenseDatabase
{
    private readonly string connectionString;
    public LicenseDatabase(string path)
    {
        connectionString = new SqliteConnectionStringBuilder { DataSource = path, Mode = SqliteOpenMode.ReadWriteCreate, ForeignKeys = true, DefaultTimeout = 10 }.ToString();
        using var c = Open();
        using var tx = c.BeginTransaction();
        const string schema = """
            CREATE TABLE IF NOT EXISTS Licenses (
              UniqueId TEXT NOT NULL CHECK(length(UniqueId)=32 AND UniqueId NOT GLOB '*[^0-9a-f]*'),
              Sequence INTEGER NOT NULL CHECK(Sequence>=1),
              UUID TEXT NOT NULL COLLATE NOCASE UNIQUE CHECK(length(UUID)=36),
              PRIMARY KEY(UniqueId,Sequence)
            );
            CREATE TABLE IF NOT EXISTS Versions (
              Id INTEGER PRIMARY KEY AUTOINCREMENT,
              Version TEXT NOT NULL UNIQUE CHECK(length(Version) BETWEEN 1 AND 25 AND length(trim(Version))>0),
              IsUsed INTEGER NOT NULL DEFAULT 0 CHECK(IsUsed IN (0,1))
            );
            CREATE TABLE IF NOT EXISTS Parameters (
              Id INTEGER PRIMARY KEY AUTOINCREMENT,
              Name TEXT NOT NULL UNIQUE,
              Type TEXT NOT NULL CHECK(Type IN ('date','time','datetime','string','numeric','boolean')),
              Value TEXT NOT NULL
            );
            CREATE TRIGGER IF NOT EXISTS Versions_ProtectUpdate BEFORE UPDATE ON Versions
              WHEN OLD.IsUsed=1 AND (NEW.Version<>OLD.Version OR NEW.Id<>OLD.Id OR NEW.IsUsed<>1)
              BEGIN SELECT RAISE(ABORT,'Versão já utilizada não pode ser alterada.'); END;
            CREATE TRIGGER IF NOT EXISTS Versions_ProtectDelete BEFORE DELETE ON Versions WHEN OLD.IsUsed=1
              BEGIN SELECT RAISE(ABORT,'Versão já utilizada não pode ser excluída.'); END;
            CREATE TRIGGER IF NOT EXISTS Licenses_Sequence BEFORE INSERT ON Licenses
              WHEN NEW.Sequence<>(SELECT coalesce(max(Sequence),0)+1 FROM Licenses WHERE UniqueId=NEW.UniqueId)
              BEGIN SELECT RAISE(ABORT,'Sequencial inválido.'); END;
            """;
        var created = Scalar(c, tx, "SELECT count(*) FROM sqlite_master WHERE type='table' AND name='Parameters'") is long n && n == 0;
        Exec(c, tx, schema);
        if (created)
        {
            Exec(c, tx, """
                INSERT INTO Versions(Version) VALUES ('v1');
                INSERT INTO Parameters(Name,Type,Value) VALUES
                    ('MaxAdditionalLicenses','numeric','5'),
                    ('FirstLicensePrice','numeric','300'),
                    ('AdditionalLicensePrice','numeric','100');
                """);
        }
        tx.Commit();
    }
    private SqliteConnection Open() { var c = new SqliteConnection(connectionString); c.Open(); return c; }
    private static SqliteCommand Cmd(SqliteConnection c, SqliteTransaction? t, string sql, params (string, object?)[] args)
    {
        var cmd = c.CreateCommand(); cmd.Transaction = t; cmd.CommandText = sql;
        foreach (var (name, value) in args) cmd.Parameters.AddWithValue(name, value ?? DBNull.Value);
        return cmd;
    }
    private static object? Scalar(SqliteConnection c, SqliteTransaction? t, string sql, params (string, object?)[] args)
    { using var cmd = Cmd(c,t,sql,args); return cmd.ExecuteScalar(); }
    private static int Exec(SqliteConnection c, SqliteTransaction? t, string sql, params (string, object?)[] args)
    { using var cmd = Cmd(c,t,sql,args); return cmd.ExecuteNonQuery(); }
    private DataTable Table(string sql)
    {
        using var c = Open(); using var cmd = Cmd(c,null,sql); using var reader = cmd.ExecuteReader();
        var dt = new DataTable(); dt.Load(reader); return dt;
    }
    public DataTable Versions() => Table("SELECT Id,Version,IsUsed FROM Versions ORDER BY Id DESC");
    public DataTable Parameters() => Table("SELECT Id,Name,Type,Value FROM Parameters ORDER BY Id");
    public DataTable Licenses() => Table("SELECT UniqueId,Sequence,UUID FROM Licenses ORDER BY UniqueId,Sequence");
    public bool HasIssued()
    {
        using var c = Open();
        return Convert.ToInt64(Scalar(c,null,"SELECT (SELECT count(*) FROM Licenses)+(SELECT count(*) FROM Versions WHERE IsUsed=1)")) > 0;
    }
    private static string CurrentVersion(SqliteConnection c, SqliteTransaction? t) =>
        Scalar(c,t,"SELECT Version FROM Versions ORDER BY Id DESC LIMIT 1") as string
            ?? throw new InvalidOperationException("Cadastre uma versão antes de emitir.");
    public string CurrentVersion() { using var c = Open(); return CurrentVersion(c,null); }
    private static void MarkUsed(SqliteConnection c, SqliteTransaction t,string v) =>
        Exec(c,t,"UPDATE Versions SET IsUsed=1 WHERE Version=$v",("$v",v));

    public void SaveVersion(long? id, string value)
    {
        value = value.Trim();
        if (value.Length is <1 or >25) throw new InvalidDataException("A versão precisa ter de 1 a 25 caracteres.");
        using var c = Open();
        if (id is null) Exec(c,null,"INSERT INTO Versions(Version) VALUES ($v)",("$v",value));
        else if (Exec(c,null,"UPDATE Versions SET Version=$v WHERE Id=$id AND IsUsed=0",("$id",id),("$v",value)) != 1)
            throw new InvalidOperationException("Versão usada ou não encontrada.");
    }
    public void DeleteVersion(long id)
    {
        using var c = Open();
        if (Exec(c,null,"DELETE FROM Versions WHERE Id=$id AND IsUsed=0",("$id",id)) != 1)
            throw new InvalidOperationException("Versão usada ou não encontrada.");
    }
    public static string Canonical(string type, string value)
    {
        var invariant = CultureInfo.InvariantCulture;
        switch (type)
        {
            case "date": return DateOnly.ParseExact(value,"yyyy-MM-dd",invariant).ToString("yyyy-MM-dd",invariant);
            case "time": return TimeOnly.ParseExact(value,"HH:mm:ss",invariant).ToString("HH:mm:ss",invariant);
            case "datetime": return DateTime.ParseExact(value,"yyyy-MM-dd HH:mm:ss",invariant).ToString("yyyy-MM-dd HH:mm:ss",invariant);
            case "numeric": return decimal.Parse(value,NumberStyles.AllowLeadingSign|NumberStyles.AllowDecimalPoint,invariant).ToString("G29",invariant);
            case "boolean": return value is "0" or "1" ? value : throw new InvalidDataException("Informe 0 ou 1.");
            case "string": return value;
            default: throw new InvalidDataException("Tipo de parâmetro desconhecido.");
        }
    }
    public void UpdateParameter(long id, string value)
    {
        using var c = Open(); using var t = c.BeginTransaction();
        using var cmd = Cmd(c,t,"SELECT Name,Type FROM Parameters WHERE Id=$id",("$id",id));
        string name,type;
        using(var r=cmd.ExecuteReader()) { if (!r.Read()) throw new InvalidOperationException("Parâmetro não encontrado."); name=r.GetString(0); type=r.GetString(1); }
        value = Canonical(type,value);
        if (name == "MaxAdditionalLicenses" && (!int.TryParse(value,NumberStyles.None,CultureInfo.InvariantCulture,out int max) || max<0 || max==int.MaxValue))
            throw new InvalidDataException("O limite deve ser um inteiro não negativo.");
        if ((name is "FirstLicensePrice" or "AdditionalLicensePrice") &&
            (!decimal.TryParse(value,NumberStyles.Number,CultureInfo.InvariantCulture,out var price) || price<0))
            throw new InvalidDataException("O preço deve ser não negativo.");
        Exec(c,t,"UPDATE Parameters SET Value=$v WHERE Id=$id",("$v",value),("$id",id)); t.Commit();
    }
    private static decimal ParamNumber(SqliteConnection c, SqliteTransaction? t, string name)
    {
        var value = Scalar(c,t,"SELECT Value FROM Parameters WHERE Name=$n AND Type='numeric'",("$n",name)) as string
            ?? throw new InvalidOperationException("Parâmetro numérico ausente: "+name);
        if (!decimal.TryParse(value, NumberStyles.AllowLeadingSign|NumberStyles.AllowDecimalPoint,CultureInfo.InvariantCulture,out var n)||n<0)
            throw new InvalidDataException("Parâmetro inválido: "+name);
        return n;
    }
    public decimal Price(bool additional) { using var c=Open(); return ParamNumber(c,null,additional?"AdditionalLicensePrice":"FirstLicensePrice"); }
    private static string NewFamily(SqliteConnection c,SqliteTransaction t)
    {
        for (int i=0;i<10;i++)
        {
            var id=(string)Scalar(c,t,"SELECT lower(hex(randomblob(16)))")!;
            if (Convert.ToInt64(Scalar(c,t,"SELECT count(*) FROM Licenses WHERE UniqueId=$id",("$id",id)))==0) return id;
        }
        throw new InvalidOperationException("Não foi possível gerar identificador único.");
    }
    public string IssueCommercial(LicenseCrypto crypto, string request, string? previous, bool paymentConfirmed, decimal confirmedPrice)
    {
        if (!paymentConfirmed) throw new InvalidOperationException("Confirme primeiro o recebimento do Pix.");
        string uuid = LicenseContract.DecodeRequest(request);
        using var c=Open(); using var t=c.BeginTransaction(deferred:false);
        if (ParamNumber(c,t,previous==null?"FirstLicensePrice":"AdditionalLicensePrice")!=confirmedPrice)
            throw new InvalidOperationException("O preço foi alterado. Atualize a tela e confirme novamente.");
        if (Convert.ToInt64(Scalar(c,t,"SELECT count(*) FROM Licenses WHERE UUID=$u",("$u",uuid)))!=0)
            throw new InvalidOperationException("Máquina já licenciada. Utilize Consultar / Reemitir.");
        string id; int sequence;
        if (previous == null) { id=NewFamily(c,t); sequence=1; }
        else
        {
            var p=crypto.Read(previous);
            if (p.Kind is not ("first" or "additional")) throw new InvalidDataException("A licença informada não é comercial.");
            id=p.UniqueId!;
            var exists=Convert.ToInt64(Scalar(c,t,"SELECT count(*) FROM Licenses WHERE UniqueId=$id AND Sequence=$s AND UUID=$u",("$id",id),("$s",p.Sequence),("$u",p.UUID)));
            if(exists!=1) throw new InvalidOperationException("Licença anterior não consta do banco.");
            var last=Convert.ToInt32(Scalar(c,t,"SELECT MAX(Sequence) FROM Licenses WHERE UniqueId=$id",("$id",id)));
            if (p.Sequence!=last) throw new InvalidOperationException("Informe a última licença emitida dessa família.");
            var max=ParamNumber(c,t,"MaxAdditionalLicenses");
            if (max!=decimal.Truncate(max) || max>=int.MaxValue) throw new InvalidDataException("Limite de adicionais inválido.");
            if (last-1>=max) throw new InvalidOperationException("Essa família atingiu o limite de licenças adicionais.");
            sequence=checked(last+1);
        }
        string version=CurrentVersion(c,t);
        string text=crypto.Issue(new(version,sequence==1?"first":"additional",id,sequence,uuid,null));
        Exec(c,t,"INSERT INTO Licenses(UniqueId,Sequence,UUID) VALUES ($id,$s,$u)",("$id",id),("$s",sequence),("$u",uuid));
        MarkUsed(c,t,version); t.Commit(); return text;
    }
    public string Reissue(LicenseCrypto crypto,string id,int sequence)
    {
        using var c=Open(); using var t=c.BeginTransaction(deferred:false);
        var uuid=Scalar(c,t,"SELECT UUID FROM Licenses WHERE UniqueId=$id AND Sequence=$s",("$id",id),("$s",sequence)) as string
            ?? throw new InvalidOperationException("Licença não encontrada.");
        var version=CurrentVersion(c,t);
        var text=crypto.Issue(new(version,sequence==1?"first":"additional",id,sequence,uuid,null));
        MarkUsed(c,t,version); t.Commit(); return text;
    }
    public string IssueSpecial(LicenseCrypto crypto, bool temporary, DateOnly expiry, string uuid)
    {
        using var c=Open(); using var t=c.BeginTransaction(deferred:false);
        if(temporary && expiry<DateOnly.FromDateTime(DateTime.Today)) throw new InvalidOperationException("A expiração não pode estar no passado.");
        var version=CurrentVersion(c,t);
        var text=crypto.Issue(new(version,temporary?"temporary":"personal",null,null,temporary?"LIBERADO":LicenseContract.NormalizeUuid(uuid),temporary?expiry.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture):null));
        MarkUsed(c,t,version); t.Commit(); return text;
    }
}
