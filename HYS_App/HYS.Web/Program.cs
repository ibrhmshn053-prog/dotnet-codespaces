using System.Collections.Concurrent;
using System.Text.Json;
using Microsoft.Data.Sqlite;
using HYS.Domain.Declarations;
using HYS.Domain.Services;

var builder = WebApplication.CreateBuilder(args);
builder.Services.AddSingleton<CalculationService>();
builder.Services.AddSingleton<HysStore>();

var app = builder.Build();

var html = """
<!doctype html>
<html lang="tr">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>HYS - Harcırah Yönetim Sistemi</title>
  <style>
    :root { --navy:#10243e; --blue:#1d4e89; --panel:#fff; --line:#d8e0e8; --bg:#eef3f8; }
    * { box-sizing:border-box } body { margin:0; font-family:Segoe UI,Arial,sans-serif; background:var(--bg); color:#16202a }
    aside { position:fixed; inset:0 auto 0 0; width:230px; background:var(--navy); color:#fff; padding:24px 16px }
    aside h1 { font-size:18px; margin:0 0 24px } aside a { display:block; color:#dfe9f5; text-decoration:none; padding:10px 12px; border-radius:6px }
    aside a:hover { background:#1b3b60 } main { margin-left:230px; padding:28px }
    .grid { display:grid; grid-template-columns:repeat(4,minmax(220px,1fr)); gap:14px } .card { background:var(--panel); border:1px solid var(--line); border-radius:8px; padding:16px }
    h2,h3 { color:var(--navy) } label { display:block; font-size:13px; margin:8px 0 4px } input,select { width:100%; padding:8px; border:1px solid #bdc8d4; border-radius:5px }
    button { margin-top:14px; border:0; border-radius:5px; padding:9px 14px; background:var(--blue); color:#fff; cursor:pointer }
    #result { margin-top:18px; background:#fff; border-left:4px solid var(--blue); padding:14px; white-space:pre-wrap }
    @media(max-width:1100px){.grid{grid-template-columns:repeat(2,1fr)}} @media(max-width:700px){aside{position:static;width:auto}main{margin-left:0}.grid{grid-template-columns:1fr}}
  </style>
</head>
<body>
<aside><h1>HYS</h1><a href="#beyan">Beyan</a><a href="#sehir-ici">Şehir İçi</a><a href="#sehir-disi">Şehir Dışı</a><a href="#takip">Takip</a><a href="#arsiv">Arşiv</a></aside>
<main>
  <h2 id="beyan">Beyan İşlemleri</h2>
  <form id="beyanForm">
    <label>Beyan türü</label><select name="type"><option value="SehirDisi">Şehir Dışı</option><option value="SehirIci">Şehir İçi</option></select>
    <label>Beyan numarası</label><input name="beyanNo" required>
    <div class="grid" id="people"></div>
    <button type="submit">Beyanı Kaydet</button>
  </form>
  <pre id="result"></pre>
</main>
<script>
const people=document.querySelector('#people');
for(let i=1;i<=4;i++){people.insertAdjacentHTML('beforeend',`
<section class="card"><h3>Personel ${i}</h3>
<label>Sicil</label><input name="sicil${i}">
<label>Ad Soyad</label><input name="ad${i}">
<label>Birlik</label><input name="birlik${i}">
<label>Gündelik</label><input name="gunluk${i}" type="number" min="0" step="0.01">
<label>Başlangıç</label><input name="baslangic${i}" type="date">
<label>Bitiş</label><input name="bitis${i}" type="date">
<label>Yol gidiş</label><input name="yolGidis${i}" type="number" min="0" step="0.01">
<label>Yol dönüş</label><input name="yolDonus${i}" type="number" min="0" step="0.01">
<label>Otel</label><input name="otel${i}" type="number" min="0" step="0.01">
<label>Avans</label><input name="avans${i}" type="number" min="0" step="0.01">
<label>Damga vergisi</label><input name="damga${i}" type="number" min="0" step="0.01">
</section>`)}
document.querySelector('#beyanForm').addEventListener('submit',async e=>{
 e.preventDefault(); const fd=new FormData(e.target);
 const people=[1,2,3,4].map(i=>({
  sicil:fd.get(`sicil${i}`)||'', ad:fd.get(`ad${i}`)||'', birlik:fd.get(`birlik${i}`)||'',
  gunluk:Number(fd.get(`gunluk${i}`)||0), baslangic:fd.get(`baslangic${i}`)||null,
  bitis:fd.get(`bitis${i}`)||null, yolGidis:Number(fd.get(`yolGidis${i}`)||0),
  yolDonus:Number(fd.get(`yolDonus${i}`)||0), otel:Number(fd.get(`otel${i}`)||0),
  avans:Number(fd.get(`avans${i}`)||0), damga:Number(fd.get(`damga${i}`)||0)
 })).filter(p=>p.sicil||p.ad||p.baslangic||p.bitis);
 const res=await fetch('/api/beyan',{method:'POST',headers:{'content-type':'application/json'},body:JSON.stringify({beyanNo:fd.get('beyanNo'),type:fd.get('type'),people})});
 document.querySelector('#result').textContent=JSON.stringify(await res.json(),null,2);
});
</script>
</body></html>
""";

app.MapGet("/", () => Results.Content(html, "text/html"));

app.MapPost("/api/beyan", (HysStore store, CalculationService calculations, BeyanRequest request) =>
{
    if (string.IsNullOrWhiteSpace(request.BeyanNo))
        return Results.BadRequest(new { error = "Beyan numarası zorunludur." });
    if (request.People.Count == 0)
        return Results.BadRequest(new { error = "En az bir personel bulunmalıdır." });
    if (request.People.Count > 4)
        return Results.BadRequest(new { error = "Bir beyanda en fazla dört personel bulunabilir." });

    var beyan = new Beyan
    {
        BeyanNo = request.BeyanNo.Trim(),
        BeyanType = request.Type == "SehirIci" ? BeyanType.SehirIci : BeyanType.SehirDisi
    };
    var results = new List<object>();

    foreach (var personRequest in request.People)
    {
        if (string.IsNullOrWhiteSpace(personRequest.Sicil))
            return Results.BadRequest(new { error = "Her personel için sicil zorunludur." });
        if (!personRequest.Baslangic.HasValue || !personRequest.Bitis.HasValue)
            return Results.BadRequest(new { error = "Görev başlangıç ve bitiş tarihi zorunludur." });

        var detail = new PersonDetail
        {
            Person = new HYS.Domain.Personnel.Person
            {
                Sicil = personRequest.Sicil.Trim(),
                Birlik = personRequest.Birlik?.Trim() ?? "",
                Ad = personRequest.Ad?.Trim() ?? "",
                GunlukTutar = personRequest.Gunluk
            },
            Baslangic = personRequest.Baslangic.Value,
            Bitis = personRequest.Bitis.Value,
            YolGideriGidis = personRequest.YolGidis,
            YolGideriDonus = personRequest.YolDonus,
            OtelUcreti = personRequest.Otel,
            AvansKesintisi = personRequest.Avans,
            DamgaVergisi = personRequest.Damga
        };

        CalculationResult result;
        try { result = calculations.Calculate(detail); }
        catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }

        beyan.PersonDetails.Add(detail);
        results.Add(new
        {
            sicil = detail.Person.Sicil,
            gunSayisi = result.GunSayisi,
            gundelikToplam = result.GundelikToplam,
            yolToplam = result.YolToplam,
            otelToplam = result.OtelToplam,
            araToplam = result.AraToplam,
            netTutar = result.NetTutar
        });
    }

    store.Save(beyan);
    return Results.Ok(new
    {
        id = beyan.Id,
        beyanNo = beyan.BeyanNo,
        status = beyan.Status,
        people = results
    });
});

app.MapGet("/api/beyan", (HysStore store) => Results.Ok(store.List()));

app.Run();

public sealed class HysStore
{
    private readonly string _databasePath;

    public HysStore(IConfiguration configuration, IWebHostEnvironment environment)
    {
        var configuredPath = configuration["HYS_DATABASE"] ?? Path.Combine(environment.ContentRootPath, "hys.db");
        _databasePath = configuredPath;
        Directory.CreateDirectory(Path.GetDirectoryName(_databasePath) ?? environment.ContentRootPath);
        Initialize();
    }

    public void Save(Beyan beyan)
    {
        using var connection = Open();
        using var command = connection.CreateCommand();
        command.CommandText = """
            INSERT OR REPLACE INTO Beyan
            (Id, BeyanNo, BeyanTarihi, BeyanType, Status, Payload)
            VALUES ($id, $no, $date, $type, $status, $payload)
            """;
        command.Parameters.AddWithValue("$id", beyan.Id.ToString());
        command.Parameters.AddWithValue("$no", beyan.BeyanNo);
        command.Parameters.AddWithValue("$date", beyan.BeyanTarihi.ToString("yyyy-MM-dd"));
        command.Parameters.AddWithValue("$type", beyan.BeyanType.ToString());
        command.Parameters.AddWithValue("$status", beyan.Status);
        command.Parameters.AddWithValue("$payload", JsonSerializer.Serialize(beyan.PersonDetails.Select(x => new
        {
            Sicil = x.Person.Sicil,
            Birlik = x.Person.Birlik,
            Ad = x.Person.Ad,
            Gunluk = x.Person.GunlukTutar,
            Baslangic = x.Baslangic,
            Bitis = x.Bitis,
            YolGidis = x.YolGideriGidis,
            YolDonus = x.YolGideriDonus,
            Otel = x.OtelUcreti,
            Avans = x.AvansKesintisi,
            Damga = x.DamgaVergisi
        })));
        command.ExecuteNonQuery();
    }

    public IReadOnlyCollection<object> List()
    {
        using var connection = Open();
        using var command = connection.CreateCommand();
        command.CommandText = "SELECT Id, BeyanNo, Status, Payload FROM Beyan ORDER BY BeyanTarihi DESC";
        var values = new List<object>();
        using var reader = command.ExecuteReader();
        while (reader.Read())
        {
            var payload = JsonSerializer.Deserialize<List<Dictionary<string, JsonElement>>>(reader.GetString(3)) ?? new();
            values.Add(new
            {
                Id = Guid.Parse(reader.GetString(0)),
                BeyanNo = reader.GetString(1),
                Status = reader.GetString(2),
                personCount = payload.Count
            });
        }
        return values;
    }

    private SqliteConnection Open()
    {
        var connection = new SqliteConnection($"Data Source={_databasePath}");
        connection.Open();
        return connection;
    }

    private void Initialize()
    {
        using var connection = Open();
        using var command = connection.CreateCommand();
        command.CommandText = """
            CREATE TABLE IF NOT EXISTS Beyan (
                Id TEXT PRIMARY KEY,
                BeyanNo TEXT NOT NULL UNIQUE,
                BeyanTarihi TEXT NOT NULL,
                BeyanType TEXT NOT NULL,
                Status TEXT NOT NULL,
                Payload TEXT NOT NULL
            );
            """;
        command.ExecuteNonQuery();
    }
}

public sealed class BeyanRequest
{
    public string BeyanNo { get; set; } = "";
    public string Type { get; set; } = "SehirDisi";
    public List<PersonRequest> People { get; set; } = new();
}

public sealed class PersonRequest
{
    public string? Sicil { get; set; }
    public string? Ad { get; set; }
    public string? Birlik { get; set; }
    public decimal Gunluk { get; set; }
    public DateTime? Baslangic { get; set; }
    public DateTime? Bitis { get; set; }
    public decimal YolGidis { get; set; }
    public decimal YolDonus { get; set; }
    public decimal Otel { get; set; }
    public decimal Avans { get; set; }
    public decimal Damga { get; set; }
}
