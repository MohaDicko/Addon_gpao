using System;
using System.Collections.Generic;
using System.Linq;
using Gaselia.Gpao.Core.Models;
using Gaselia.Gpao.Core.Sap;
using Gaselia.Gpao.Core.Services;
using Xunit;

namespace Gaselia.Gpao.Tests
{
    public class ComprehensiveV3RulesTests
    {
        private readonly ProductionCalculationService _calc = new ProductionCalculationService();
        private readonly ProductionValidationService _validator = new ProductionValidationService();
        private readonly TabVisibilityService _visibility = new TabVisibilityService();

        private static ProductionTrackingDocument CreateBaseBgDoc()
        {
            var line = new ProductionLineRef
            {
                Code = "L4-S1BG35",
                Name = "Ligne 4-BG",
                UnitType = ProductionUnitType.Bg,
                RawLineType = "BG",
                NominalCadence = 36000m,
                NominalMolds = 18,
                NominalValves = 110
            };
            HanaProductionRepository.EnsureDefaultShiftSchedules(line);

            return new ProductionTrackingDocument
            {
                DocNum = 22100,
                DocumentDate = new DateTime(2026, 12, 24),
                ContentTabQuantity = 12973m,
                Line = line,
                ProductionOrder = new ProductionOrderRef
                {
                    DocEntry = 19323,
                    DocNum = 4108,
                    ItemCode = "PDT00078",
                    LineCode = "L4-S1BG35",
                    LineType = "BG",
                    LineFormat = "35CL",
                    NominalCadence = 36000m,
                    NominalMolds = 18,
                    NominalValves = 110,
                    PlannedPreformsQty = 200000m,
                    BomPreformsForReceiptQty = 180000m,
                    BasePreformsPerUnit = 12m,
                    PreformItemName = "PREFORME 35CL 18.7G",
                    CapItemName = "BOUCHON 28MM"
                },
                Item = new ItemMasterRef
                {
                    ItemCode = "PDT00078",
                    ItemName = "YA ORANGE 35 CL X 12",
                    BottlesPerPack = 12,
                    PacksPerPalette = 155,
                    Format = "35CL",
                    NetContentMl = 350m
                },
                Common = new CommonTrackingData
                {
                    Team = "Équipe A",
                    TeamLeaderCode = "366",
                    TeamLeaderName = "IDRISSA KONE",
                    Shift = ShiftType.Nuit,
                    OperatingCadence = 34000m,
                    FunctionalMolds = 18,
                    FunctionalValves = 108,
                    LoadedPreforms = 165000m,
                    BlownPreforms = 164000m,
                    MeterConsumedPreforms = 163130m,
                    FilledBottles = 159479m,
                    BlockedProductPacks = 0m
                },
                Bg = new BgTrackingData
                {
                    BatchNumber = "LOT-2026-12",
                    TotalPalettes = 83, // 83*155 + 108 = 12973
                    LoosePacks = 108,
                    LabSampleBottles = 24,
                    ProductionScrapBottles = 150,
                    ConsumedPreforms = 163130m,
                    ConsumedCaps = 160000m,
                    ConsumedLabels = 159800m,
                    FilledBeverageLiters = 55800m,
                    ConsumedCo2Kg = 310m,
                    ShrinkFilmKg = 45m,
                    StretchFilmKg = 28m,
                    ConsumedGlueUnits = 4m,
                    ScrapPreformsKg = 2.4m,
                    ScrapCapsKg = 0.8m,
                    ScrapEmptyBottlesKg = 1.5m
                }
            };
        }

        [Fact]
        public void RG_BG_02_DuplicateShiftOnSameOrderDate_EmitsConfirmableWarning()
        {
            var doc = CreateBaseBgDoc();
            doc.DuplicateShiftDetected = true;
            _calc.RecalculateAll(doc);

            var res = _validator.Validate(doc);
            Assert.True(res.IsValid);
            Assert.Contains(res.Warnings, w => w.RuleCode == "RG-BG-02");
        }

        [Fact]
        public void RG_BG_03_UnknownTeamLeaderCode_IsBlocked()
        {
            var doc = CreateBaseBgDoc();
            doc.Common.TeamLeaderCode = "99999";
            doc.Common.TeamLeaderName = "";
            _calc.RecalculateAll(doc);

            var res = _validator.Validate(doc);
            Assert.False(res.IsValid);
            Assert.Contains(res.Errors, e => e.RuleCode == "RG-BG-03");
        }

        [Fact]
        public void RG_BG_10_11_ConfigurableMoldsAndValves_WarningWhenUnblocked()
        {
            var doc = CreateBaseBgDoc();
            doc.Common.FunctionalMolds = 20;   // > 18
            doc.Common.FunctionalValves = 115; // > 110
            doc.Parameters.BlockMoldsValvesOverNominal = false;
            _calc.RecalculateAll(doc);

            var res = _validator.Validate(doc);
            Assert.True(res.IsValid, string.Join(" | ", res.Errors.Select(e => e.Message)));
            Assert.Contains(res.Warnings, w => w.RuleCode == "RG-BG-10");
            Assert.Contains(res.Warnings, w => w.RuleCode == "RG-BG-11");
        }

        [Fact]
        public void RG_BG_12_PreformLossTolerance_WarnsAboveThreshold_BlocksAboveBom()
        {
            var doc = CreateBaseBgDoc();
            doc.Parameters.PreformLossTolerancePercent = 5m;
            // 175 000 chargées vs 159 479 soutirées => 8.87% perte > 5% -> alerte RG-BG-12 (non bloquante)
            doc.Common.LoadedPreforms = 175000m;
            _calc.RecalculateAll(doc);

            var warnRes = _validator.Validate(doc);
            Assert.True(warnRes.IsValid, string.Join(" | ", warnRes.Errors.Select(e => e.Message)));
            Assert.Contains(warnRes.Warnings, w => w.RuleCode == "RG-BG-12");

            // 185 000 > 180 000 (plafond nomenclature) -> bloqué RG-SP-03
            doc.Common.LoadedPreforms = 185000m;
            var blockRes = _validator.Validate(doc);
            Assert.False(blockRes.IsValid);
            Assert.Contains(blockRes.Errors, e => e.RuleCode == "RG-SP-03");
        }

        [Fact]
        public void RG_BG_18_PackagingVarianceThreshold_EmitsWarningOnlyAboveThreshold()
        {
            var doc = CreateBaseBgDoc();
            // Ecart = floor(159479/12) - 12973 = 316 packs
            doc.Parameters.BgPackagingVarianceAlertThreshold = 500m;
            _calc.RecalculateAll(doc);
            var noWarn = _validator.Validate(doc);
            Assert.DoesNotContain(noWarn.Warnings, w => w.RuleCode == "RG-BG-18");

            doc.Parameters.BgPackagingVarianceAlertThreshold = 10m;
            var warn = _validator.Validate(doc);
            Assert.Contains(warn.Warnings, w => w.RuleCode == "RG-BG-18");
        }

        [Fact]
        public void RG_BG_34_TotalPackMinusBlockedMustEqualContentQuantity()
        {
            var doc = CreateBaseBgDoc();
            // TotalPack = 83 * 155 + 128 = 12993 ; Blocage = 20 => 12993 - 20 = 12973 == Contenu -> OK
            doc.Bg.LoosePacks = 128;
            doc.Common.BlockedProductPacks = 20m;
            _calc.RecalculateAll(doc);

            var ok = _validator.Validate(doc);
            Assert.True(ok.IsValid, string.Join(" | ", ok.Errors.Select(e => e.Message)));

            // Blocage = 10 => 12993 - 10 = 12983 != 12973 -> bloqué RG-BG-34
            doc.Common.BlockedProductPacks = 10m;
            var ko = _validator.Validate(doc);
            Assert.False(ko.IsValid);
            Assert.Contains(ko.Errors, e => e.RuleCode == "RG-BG-34");
        }

        [Fact]
        public void RG_BG_31_36_37_38_ZeroLabAndScrapValues_AreAllowedWithConfirmableWarnings()
        {
            var doc = CreateBaseBgDoc();
            doc.Bg.LabSampleBottles = 0;
            doc.Bg.ScrapPreformsKg = 0m;
            doc.Bg.ScrapCapsKg = 0m;
            doc.Bg.ScrapEmptyBottlesKg = 0m;
            _calc.RecalculateAll(doc);

            var res = _validator.Validate(doc);
            Assert.True(res.IsValid, string.Join(" | ", res.Errors.Select(e => e.Message)));
            Assert.Contains(res.Warnings, w => w.RuleCode == "RG-BG-35");
            Assert.Contains(res.Warnings, w => w.RuleCode == "RG-BG-36");
            Assert.Contains(res.Warnings, w => w.RuleCode == "RG-BG-37");
            Assert.Contains(res.Warnings, w => w.RuleCode == "RG-BG-38");
        }

        [Fact]
        public void RG_BG_39_To_46_BomMaterialToleranceWarnings_TriggerAsExpected()
        {
            var doc = CreateBaseBgDoc();
            doc.Parameters.BgMaterialTolerancePercent = 5m;
            doc.ProductionOrder.BomBaseQtyByMaterial["PREFORME"] = 13m;  // attendu 168 649 > 163 130
            doc.ProductionOrder.BomBaseQtyByMaterial["ETIQUETTE"] = 13m; // attendu 168 649 > 159 800
            doc.ProductionOrder.BomBaseQtyByMaterial["BOISSON"] = 5m;    // attendu 64 865 > 55 800
            doc.ProductionOrder.BomBaseQtyByMaterial["CO2"] = 0.01m;     // attendu 129.73 vs 310 (> +5%)
            doc.ProductionOrder.BomBaseQtyByMaterial["FILM_RET"] = 0.001m; // attendu 12.97 vs 45
            doc.ProductionOrder.BomBaseQtyByMaterial["FILM_ETI"] = 0.001m; // attendu 12.97 vs 28
            doc.ProductionOrder.BomBaseQtyByMaterial["COLLE"] = 0.001m;    // attendu 12.97 vs 4 (< -5%)
            _calc.RecalculateAll(doc);

            var res = _validator.Validate(doc);
            Assert.True(res.IsValid, string.Join(" | ", res.Errors.Select(e => e.Message)));
            Assert.Contains(res.Warnings, w => w.RuleCode == "RG-BG-39");
            Assert.Contains(res.Warnings, w => w.RuleCode == "RG-BG-41");
            Assert.Contains(res.Warnings, w => w.RuleCode == "RG-BG-42");
            Assert.Contains(res.Warnings, w => w.RuleCode == "RG-BG-43");
            Assert.Contains(res.Warnings, w => w.RuleCode == "RG-BG-44");
            Assert.Contains(res.Warnings, w => w.RuleCode == "RG-BG-45");
            Assert.Contains(res.Warnings, w => w.RuleCode == "RG-BG-46");
        }

        [Fact]
        public void RG_BG_49_50_NightShiftInterferencesCrossingMidnight_ValidateBoundsAndOverlap()
        {
            var doc = CreateBaseBgDoc();
            doc.Common.Shift = ShiftType.Nuit; // 22:00 -> 07:00
            _calc.RecalculateAll(doc);

            // Arrêt traversant minuit (23:30 -> 00:30 = 60 min) + arrêt après minuit (01:00 -> 01:30 = 30 min) : VALIDE
            doc.Interferences.Add(new InterferenceRow
            {
                LineNum = 1,
                Machine = "Souffleuse",
                StartTime = new TimeSpan(23, 30, 0),
                EndTime = new TimeSpan(0, 30, 0),
                Category = InterferenceCategory.Panne,
                Label = "Arrêt minuit"
            });
            doc.Interferences.Add(new InterferenceRow
            {
                LineNum = 2,
                Machine = "Étiqueteuse",
                StartTime = new TimeSpan(1, 0, 0),
                EndTime = new TimeSpan(1, 30, 0),
                Category = InterferenceCategory.Reglage,
                Label = "Réglage"
            });
            _calc.RecalculateAll(doc);
            Assert.Equal(60m, doc.Interferences[0].DurationMinutes);
            Assert.Equal(90m, _calc.RecalculateAll(doc).TotalDowntimeMin);

            var ok = _validator.Validate(doc);
            Assert.True(ok.IsValid, string.Join(" | ", ok.Errors.Select(e => e.Message)));

            // Chevauchement après minuit (00:15 -> 00:45 chevauche 23:30 -> 00:30) : BLOQUÉ RG-BG-50
            doc.Interferences.Add(new InterferenceRow
            {
                LineNum = 3,
                Machine = "Boucheuse",
                StartTime = new TimeSpan(0, 15, 0),
                EndTime = new TimeSpan(0, 45, 0),
                Category = InterferenceCategory.Panne,
                Label = "Chevauchement"
            });
            var ov = _validator.Validate(doc);
            Assert.Contains(ov.Errors, e => e.RuleCode == "RG-BG-50");

            // Arrêt hors quart de nuit (08:00 -> 08:30) : BLOQUÉ RG-BG-49
            doc.Interferences.Clear();
            doc.Interferences.Add(new InterferenceRow
            {
                LineNum = 1,
                Machine = "Souffleuse",
                StartTime = new TimeSpan(8, 0, 0),
                EndTime = new TimeSpan(8, 30, 0),
                Category = InterferenceCategory.Panne,
                Label = "Hors quart nuit"
            });
            var outRes = _validator.Validate(doc);
            Assert.Contains(outRes.Errors, e => e.RuleCode == "RG-BG-49");
        }

        [Fact]
        public void RG_BG_63_BlockedPacksCountedInQualityLoss_WhenParameterEnabled()
        {
            var doc = CreateBaseBgDoc();
            doc.Bg.LoosePacks = 128; // 12993 packs total
            doc.Common.BlockedProductPacks = 20m; // 20 * 12 = 240 bouteilles bloquées

            doc.Parameters.IncludeBlockedPacksInQualityLoss = false;
            var trsExcluded = _calc.RecalculateAll(doc);

            doc.Parameters.IncludeBlockedPacksInQualityLoss = true;
            var trsIncluded = _calc.RecalculateAll(doc);

            Assert.True(trsIncluded.QualityLossMin > trsExcluded.QualityLossMin);
            Assert.True(trsIncluded.GoodQuantityUnits < trsExcluded.GoodQuantityUnits);
        }

        [Fact]
        public void AllUnitTabs_ShowOnlyMatchingUnitTab_NeverSuiviProduction()
        {
            var co2 = _visibility.ResolveForUnit(ProductionUnitType.Co2);
            Assert.True(co2.ShowCo2Tab);
            Assert.False(co2.ShowCommonTab);
            Assert.False(co2.ShowBgTab);
            Assert.False(co2.ShowPlasturgieTab);
            Assert.False(co2.ShowSiroperieTab);

            var plast = _visibility.ResolveForUnit(ProductionUnitType.Plasturgie);
            Assert.True(plast.ShowPlasturgieTab);
            Assert.False(plast.ShowCommonTab);
            Assert.False(plast.ShowBgTab);

            var sir = _visibility.ResolveForUnit(ProductionUnitType.Siroperie);
            Assert.True(sir.ShowSiroperieTab);
            Assert.False(sir.ShowCommonTab);
            Assert.False(sir.ShowBgTab);
        }

        [Fact]
        public void FieldExitWarnings_FireImmediatelyOnInvalidThresholds()
        {
            var doc = CreateBaseBgDoc();
            doc.Common.OperatingCadence = 40000m; // > 36000
            Assert.Equal("RG-SP-01", _validator.GetFieldExitWarning(doc, "tBgCadO")?.RuleCode);

            doc.Common.FunctionalMolds = 25; // > 18
            Assert.Equal("RG-SP-02", _validator.GetFieldExitWarning(doc, "tBgMoulF")?.RuleCode);

            doc.Common.FunctionalValves = 150; // > 110
            Assert.Equal("RG-SP-02", _validator.GetFieldExitWarning(doc, "tBgVanF")?.RuleCode);

            doc.Common.BlownPreforms = 170000m; // >= LoadedPreforms (165000)
            Assert.Equal("RG-SP-04a", _validator.GetFieldExitWarning(doc, "tBgPrfSf")?.RuleCode);

            // Valeurs valides -> aucun avertissement
            var validDoc = CreateBaseBgDoc();
            Assert.True(_validator.GetFieldExitWarning(validDoc, "tBgCadO") == null);
            Assert.True(_validator.GetFieldExitWarning(validDoc, "tBgMoulF") == null);
            Assert.True(_validator.GetFieldExitWarning(validDoc, "tBgVanF") == null);
        }
    }
}
