CREATE TABLE Beyan (
    Id TEXT PRIMARY KEY,
    BeyanNo TEXT NOT NULL UNIQUE,
    BeyanTarihi DATETIME NOT NULL,
    BeyanTuru TEXT NOT NULL,
    Durum TEXT NOT NULL,
    Olusturan TEXT,
    OlusturmaTarihi DATETIME
);

CREATE TABLE BeyanPersonel (
    Id TEXT PRIMARY KEY,
    BeyanId TEXT NOT NULL,
    Sicil TEXT NOT NULL,
    Baslangic DATETIME,
    Bitis DATETIME,
    GidisTarihi DATETIME,
    DonusTarihi DATETIME,
    GidisSaati TEXT,
    DonusSaati TEXT,
    GuzergahGidis TEXT,
    GuzergahDonus TEXT,
    YolGideriGidis CURRENCY,
    YolGideriDonus CURRENCY,
    OtelUcreti CURRENCY,
    AvansKesintisi CURRENCY,
    DamgaVergisi CURRENCY,
    NetTutar CURRENCY,
    OzelAciklama LONGTEXT
);

CREATE TABLE Personel (
    Sicil TEXT PRIMARY KEY,
    Birlik TEXT,
    Rutbe TEXT,
    Ad TEXT,
    Soyad TEXT,
    TCKimlik TEXT,
    IBAN TEXT,
    Derece TEXT,
    EkGostergesi CURRENCY,
    GunlukTutar CURRENCY,
    Aktif YESNO DEFAULT Yes
);

CREATE TABLE Fabrika (
    Id AUTOINCREMENT PRIMARY KEY,
    Kod TEXT NOT NULL UNIQUE,
    Ad TEXT NOT NULL,
    Aktif YESNO DEFAULT Yes
);

CREATE TABLE Rayic (
    Id AUTOINCREMENT PRIMARY KEY,
    Nereden TEXT NOT NULL,
    Nereye TEXT NOT NULL,
    Tutar CURRENCY NOT NULL,
    GecerliTarih DATETIME,
    Aktif YESNO DEFAULT Yes
);

CREATE TABLE Gorev (
    Id TEXT PRIMARY KEY,
    BeyanId TEXT NOT NULL,
    GorevTipi TEXT NOT NULL,
    GorevYeri TEXT,
    Aciklama LONGTEXT
);

CREATE TABLE Otel (
    Id AUTOINCREMENT PRIMARY KEY,
    BeyanPersonelId TEXT,
    OtelAdi TEXT,
    Fiyat CURRENCY,
    GirisTarihi DATETIME,
    CikisTarihi DATETIME
);

CREATE TABLE Bildirim (
    Id TEXT PRIMARY KEY,
    BeyanId TEXT NOT NULL,
    PersonelSicil TEXT NOT NULL,
    BildirimNo TEXT,
    Durum TEXT NOT NULL
);

CREATE TABLE Onay (
    Id AUTOINCREMENT PRIMARY KEY,
    BeyanId TEXT NOT NULL,
    OnayTuru TEXT NOT NULL,
    Onaylayan TEXT,
    OnayTarihi DATETIME,
    Durum TEXT
);

CREATE TABLE BankaListe (
    Id TEXT PRIMARY KEY,
    BeyanId TEXT NOT NULL,
    PersonelSicil TEXT NOT NULL,
    IBAN TEXT,
    NetTutar CURRENCY,
    Durum TEXT
);

CREATE TABLE Saymanlik (
    Id TEXT PRIMARY KEY,
    BeyanId TEXT NOT NULL,
    ListeNo TEXT,
    Durum TEXT
);

CREATE TABLE TeslimSenedi (
    Id TEXT PRIMARY KEY,
    BeyanId TEXT NOT NULL,
    TeslimTarihi DATETIME,
    TeslimAlan TEXT,
    TeslimEden TEXT
);

CREATE TABLE Takip (
    Id AUTOINCREMENT PRIMARY KEY,
    BeyanNo TEXT,
    BeyanTarihi DATETIME,
    Fabrika TEXT,
    PersonelSicil TEXT,
    EvrakKontrolTarihi DATETIME,
    EvrakKontrolYapan TEXT,
    AstsubayKontrolTarihi DATETIME,
    OdemeEmriKesimTarihi DATETIME,
    SaymanligaGonderimTarihi DATETIME,
    OdemeYapildi YESNO,
    Aciklama LONGTEXT
);

CREATE TABLE Evrak (
    Id TEXT PRIMARY KEY,
    BeyanId TEXT,
    PersonelSicil TEXT,
    EvrakTuru TEXT,
    DosyaAdi TEXT,
    YuklemeTarihi DATETIME,
    Surum INTEGER,
    DosyaIcerigi OLEOBJECT
);

CREATE TABLE EvrakArsiv (
    Id TEXT PRIMARY KEY,
    EvrakId TEXT NOT NULL,
    Surum INTEGER NOT NULL,
    ArsivTarihi DATETIME,
    DosyaKonumu TEXT
);

CREATE TABLE OcrKuyruk (
    Id TEXT PRIMARY KEY,
    EvrakId TEXT,
    Durum TEXT,
    OcrMetni LONGTEXT,
    TahminiAlanlar LONGTEXT,
    KullaniciOnayi YESNO,
    HataMetni LONGTEXT
);

CREATE TABLE PersonelHarcirahGecmisi (
    Id TEXT PRIMARY KEY,
    PersonelSicil TEXT NOT NULL,
    BeyanId TEXT NOT NULL,
    Tarih DATETIME,
    BrutTutar CURRENCY,
    Kesinti CURRENCY,
    NetTutar CURRENCY
);

CREATE TABLE IslemGecmisi (
    Id TEXT PRIMARY KEY,
    TabloAdi TEXT NOT NULL,
    KayitId TEXT,
    IslemTuru TEXT,
    Kullanan TEXT,
    IslemTarihi DATETIME,
    EskiDeger LONGTEXT,
    YeniDeger LONGTEXT
);

CREATE TABLE Kullanici (
    KullaniciAdi TEXT PRIMARY KEY,
    AdSoyad TEXT,
    Aktif YESNO DEFAULT Yes,
    SonGirisTarihi DATETIME
);

CREATE TABLE Rol (
    Id AUTOINCREMENT PRIMARY KEY,
    RolAdi TEXT NOT NULL UNIQUE
);

CREATE TABLE KullaniciRol (
    KullaniciAdi TEXT NOT NULL,
    RolId INTEGER NOT NULL,
    PRIMARY KEY (KullaniciAdi, RolId)
);

CREATE TABLE SistemAyar (
    Anahtar TEXT PRIMARY KEY,
    Deger LONGTEXT,
    Guncelleyen TEXT,
    GuncellemeTarihi DATETIME
);

CREATE TABLE HataKaydi (
    Id TEXT PRIMARY KEY,
    Kaynak TEXT,
    Mesaj TEXT,
    Detay LONGTEXT,
    OlusturmaTarihi DATETIME
);
