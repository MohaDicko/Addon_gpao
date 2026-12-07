using System;
using System.Collections.Generic;
using Gaselia.Gpao.Core.Models;
using Gaselia.Gpao.Core.Services;
using Xunit;

namespace Gaselia.Gpao.Tests
{
    public class ProductionCalculationTests
    {
        private readonly ProductionCalculationService _calc = new ProductionCalculationService();
        private readonly TabVisibilityService _visibility = new TabVisibilityService();

        [Fact]
        public void RG_SP_08_PackagingVariance_PreservesSignAndUsesFloor()
        {
            // floor(159479 / 12) = 13289 ; 13289 - 12973 = +316 packs (perte bout de ligne)
            decimal variance = _calc.CalculatePackagingVariance(159479, 12, 12973);
            Assert.Equal(316m, variance);
        }

        [Fact]
        public void RG_SP_09_NightShiftCrossingMidnight_IncrementsEndDateByOneDay()
        {
            var line = new ProductionLineRef
            {
                Code = "L2",
                ShiftSchedules = new List<ShiftSchedule>
                {
                    new ShiftSchedule { LineCode = "L2", Shift = ShiftType.Nuit, StartTime = new TimeSpan(22, 0, 0), EndTime = new TimeSpan(6, 0, 0) }
                }
            };

            var period = _calc.CalculateShiftPeriod(new DateTime(2026, 7, 31), line, ShiftType.Nuit);

            Assert.NotNull(period);
            Assert.True(period.CrossesMidnight);
            Assert.Equal(new DateTime(2026, 7, 31), period.StartDate);
            Assert.Equal(new DateTime(2026, 8, 1), period.EndDate);
            Assert.Equal(new TimeSpan(22, 0, 0), period.StartTime);
            Assert.Equal(new TimeSpan(6, 0, 0), period.EndTime);
        }

        [Fact]
        public void RG_SP_11_DynamicPlasturgieLabels_AdaptToStorageType()
        {
            var carton = _visibility.GetPlasturgieStorageLabels(StorageType.Carton);
            var caisse = _visibility.GetPlasturgieStorageLabels(StorageType.Caisse);
            var bigBag = _visibility.GetPlasturgieStorageLabels(StorageType.BigBag);

            Assert.Equal("N° 1er carton", carton.FirstLabel);
            Assert.Equal("Nombre de caisses", caisse.CountLabel);
            Assert.Equal("N° dernier big bag", bigBag.LastLabel);
        }

        [Fact]
        public void RG_SP_17_And_18_TrsTrgAndGoodOutputRate_RespectMaterialShortageRule()
        {
            // Quart Matin 07:00 - 15:00 = 480 min (TO)
            var doc = new ProductionTrackingDocument
            {
                DocumentDate = new DateTime(2026, 10, 23),
                ContentTabQuantity = 8000,
                Line = new ProductionLineRef
                {
                    Code = "L2",
                    UnitType = ProductionUnitType.Bg,
                    NominalCadence = 18000, // 300 btle/min
                    BottlesPerPack = 12,
                    PacksPerPalette = 155,
                    ShiftSchedules = new List<ShiftSchedule>
                    {
                        new ShiftSchedule { LineCode = "L2", Shift = ShiftType.Matin, StartTime = new TimeSpan(7, 0, 0), EndTime = new TimeSpan(15, 0, 0) }
                    }
                },
                Item = new ItemMasterRef
                {
                    ItemCode = "BG-30CL",
                    ItemName = "Bubble up Lemon",
                    BottlesPerPack = 12,
                    PacksPerPalette = 155,
                    NetContentMl = 300
                },
                Common = new CommonTrackingData
                {
                    Shift = ShiftType.Matin
                },
                Bg = new BgTrackingData
                {
                    TotalPalettes = 51,   // 51 * 155 = 7905
                    LoosePacks = 95,      // + 95 = 8000 packs = 96 000 btle bonnes
                    ProductionScrapBottles = 300,
                    LabSampleBottles = 0
                },
                Interferences = new List<InterferenceRow>
                {
                    // 30 min Temps non requis
                    new InterferenceRow { LineNum = 1, Machine = "Ligne", StartTime = new TimeSpan(7, 0, 0), EndTime = new TimeSpan(7, 30, 0), Category = InterferenceCategory.TempsNonRequis, Label = "Préventif" },
                    // 30 min Manque matière -> Temps non requis (impacte TRG, pas TRS)
                    new InterferenceRow { LineNum = 2, Machine = "Souffleuse", StartTime = new TimeSpan(8, 0, 0), EndTime = new TimeSpan(8, 30, 0), Category = InterferenceCategory.ManqueMatiere, Label = "Manque préformes" },
                    // 20 min Panne -> Perte de disponibilité
                    new InterferenceRow { LineNum = 3, Machine = "Bouchonneuse", StartTime = new TimeSpan(10, 0, 0), EndTime = new TimeSpan(10, 20, 0), Category = InterferenceCategory.Panne, Label = "Bouchon bloqué", GmaoCallNumber = "GMAO-441" }
                }
            };

            var trs = _calc.RecalculateAll(doc);

            Assert.Equal(8000, doc.Bg.TotalPacks);
            Assert.Equal("Vendredi", doc.Bg.DayName);
            Assert.Equal(480m, trs.OpeningTimeMin);
            Assert.Equal(60m, trs.NonRequiredTimeMin);
            Assert.Equal(30m, trs.MaterialShortageTimeMin);
            Assert.Equal(420m, trs.RequiredTimeMin);
            Assert.Equal(20m, trs.AvailabilityLossMin);
            Assert.Equal(400m, trs.OperatingTimeMin);

            // Quantité bonne = 96 000, Rebut = 300, Produite = 96 300
            // Temps net = 96300 / 18000 * 60 = 321 min
            // Perte qualité = 300 / 18000 * 60 = 1 min
            // Temps utile = 320 min
            Assert.Equal(96000m, trs.GoodQuantityUnits);
            Assert.Equal(96300m, trs.ProducedQuantityUnits);
            Assert.Equal(321m, trs.NetTimeMin);
            Assert.Equal(1m, trs.QualityLossMin);
            Assert.Equal(320m, trs.UsefulTimeMin);
            Assert.Equal(79m, trs.OperatingLossMin);

            // Contrôle Slide 9 : Débit bon global / Cadence nominale = TRG
            // Débit bon = 96000 / 480 * 60 = 12000 btle/h ; 12000 / 18000 = 0.6667 = TRG
            Assert.Equal(12000m, trs.GoodOutputRatePerHour);
            Assert.Equal(Math.Round(12000m / 18000m, 4), trs.Trg);
            Assert.True(trs.Trs > trs.Trg); // Manque matière exclu du TRS mais inclus dans TRG
        }

        [Fact]
        public void Slide8_ChangeoverClassification_DistinguishesFlavorAndFormat()
        {
            var prev = new ItemMasterRef { Format = "30 CL", Flavor = "Pomme" };
            var sameFormatOtherFlavor = new ItemMasterRef { Format = "30 CL", Flavor = "Orange" };
            var otherFormat = new ItemMasterRef { Format = "50 CL", Flavor = "Pomme" };

            Assert.Equal(ChangeoverType.ChangementParfum, _calc.ClassifyChangeover(prev, sameFormatOtherFlavor));
            Assert.Equal(ChangeoverType.ChangementFormat, _calc.ClassifyChangeover(prev, otherFormat));
            Assert.Equal(ChangeoverType.Aucun, _calc.ClassifyChangeover(prev, prev));
        }
    }
}
