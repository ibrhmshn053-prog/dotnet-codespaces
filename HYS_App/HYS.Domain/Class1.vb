Namespace Personnel
    Public Class Person
        Public Property Sicil As String
        Public Property Birlik As String
        Public Property Rutbe As String
        Public Property Ad As String
        Public Property Soyad As String
        Public Property TCKimlik As String
        Public Property IBAN As String
        Public Property Derece As String
        Public Property EkGostergesi As Decimal
        Public Property GunlukTutar As Decimal
    End Class
End Namespace

Namespace Declarations
    Public Enum BeyanType
        [SehirDisi] = 1
        [SehirIci] = 2
    End Enum

    Public Class PersonDetail
        Public Property Person As Personnel.Person
        Public Property Baslangic As Date
        Public Property Bitis As Date
        Public Property GidisTarihi As Date
        Public Property DonusTarihi As Date
        Public Property GidisSaati As TimeSpan
        Public Property DonusSaati As TimeSpan
        Public Property GuzergahGidis As String
        Public Property GuzergahDonus As String
        Public Property YolGideriGidis As Decimal
        Public Property YolGideriDonus As Decimal
        Public Property OtelUcreti As Decimal
        Public Property AvansKesintisi As Decimal
        Public Property DamgaVergisi As Decimal
        Public Property OzelAciklama As String
    End Class

    Public Class Beyan
        Public Property Id As Guid = Guid.NewGuid()
        Public Property BeyanNo As String
        Public Property BeyanTarihi As Date = Date.Today
        Public Property BeyanType As BeyanType
        Public Property Status As String = "Taslak"
        Public Property PersonDetails As New List(Of PersonDetail)
    End Class

    Public Class CalculationResult
        Public Property GunSayisi As Integer
        Public Property GundelikToplam As Decimal
        Public Property YolToplam As Decimal
        Public Property OtelToplam As Decimal
        Public Property AraToplam As Decimal
        Public Property TahakkukEden As Decimal
        Public Property NetTutar As Decimal
    End Class
End Namespace

Namespace Services
    Public Class CalculationService
        Public Function Calculate(detail As Declarations.PersonDetail) As Declarations.CalculationResult
            If detail Is Nothing Then Throw New ArgumentNullException(NameOf(detail))

            Dim gunSayisi = (detail.Bitis.Date - detail.Baslangic.Date).Days
            If gunSayisi < 0 Then Throw New ArgumentException("Görev bitiş tarihi başlangıçtan önce olamaz.")
            gunSayisi += 1

            Dim gundelik = detail.Person.GunlukTutar * gunSayisi
            Dim yol = detail.YolGideriGidis + detail.YolGideriDonus
            Dim araToplam = gundelik + yol + detail.OtelUcreti
            Dim net = araToplam - detail.AvansKesintisi - detail.DamgaVergisi

            Return New Declarations.CalculationResult With {
                .GunSayisi = gunSayisi,
                .GundelikToplam = gundelik,
                .YolToplam = yol,
                .OtelToplam = detail.OtelUcreti,
                .AraToplam = araToplam,
                .TahakkukEden = araToplam,
                .NetTutar = If(net < 0D, 0D, net)
            }
        End Function
    End Class
End Namespace
