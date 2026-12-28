using HYS.Domain.Declarations;
using HYS.Domain.Services;

namespace HYS.Tests;

public class CalculationServiceTests
{
    [Fact]
    public void Calculate_ThreeDayDeclaration_ReturnsExpectedTotals()
    {
        var detail = new PersonDetail
        {
            Person = new HYS.Domain.Personnel.Person { GunlukTutar = 1000m },
            Baslangic = new DateTime(2026, 1, 10),
            Bitis = new DateTime(2026, 1, 12),
            YolGideriGidis = 250m,
            YolGideriDonus = 250m,
            OtelUcreti = 400m,
            AvansKesintisi = 500m,
            DamgaVergisi = 50m
        };

        var result = new CalculationService().Calculate(detail);

        Assert.Equal(3, result.GunSayisi);
        Assert.Equal(3000m, result.GundelikToplam);
        Assert.Equal(500m, result.YolToplam);
        Assert.Equal(3900m, result.AraToplam);
        Assert.Equal(3350m, result.NetTutar);
    }

    [Fact]
    public void Calculate_EndBeforeStart_ThrowsArgumentException()
    {
        var detail = new PersonDetail
        {
            Person = new HYS.Domain.Personnel.Person { GunlukTutar = 100m },
            Baslangic = new DateTime(2026, 2, 10),
            Bitis = new DateTime(2026, 2, 9)
        };

        Assert.Throws<ArgumentException>(() => new CalculationService().Calculate(detail));
    }

    [Fact]
    public void Calculate_NegativeNet_ResultIsZero()
    {
        var detail = new PersonDetail
        {
            Person = new HYS.Domain.Personnel.Person { GunlukTutar = 10m },
            Baslangic = new DateTime(2026, 3, 1),
            Bitis = new DateTime(2026, 3, 1),
            AvansKesintisi = 100m
        };

        var result = new CalculationService().Calculate(detail);

        Assert.Equal(0m, result.NetTutar);
    }
}
