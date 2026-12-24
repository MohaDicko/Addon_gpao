using System;
using System.Collections.Generic;
using System.Linq;
using Gaselia.Gpao.Core.Models;
using Gaselia.Gpao.Core.Sap;
using Gaselia.Gpao.Core.Services;
using Xunit;

namespace Gaselia.Gpao.Tests
{
    public class BgPhase2RulesTests
    {
        private readonly TabVisibilityService _visibility = new TabVisibilityService();
        private readonly ProductionCalculationService _calculator = new ProductionCalculationService();
        private readonly ProductionValidationService _validator = new ProductionValidationService();

        private sealed class FakeHanaExecutor : IHanaQueryExecutor
        {
            public List<Dictionary<string, object>> Query(string hanaSql)
            {
                if (hanaSql.IndexOf("\"OHEM\"", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return new List<Dictionary<string, object>>
                    {
                        new Dictionary<string, object> { ["FullName"] = "IDRISSA KONE" }
                    };
                }
                return new List<Dictionary<string, object>>();
            }
        }

        private static ProductionTrackingDocument CreateValidBgDocument()
        {
            var line = new ProductionLineRef
            {
                Code = "L4-S1BG35",
                Name = "Ligne 4-BG",
                UnitType = ProductionUnitType.Bg,
                NominalCadence = 36000m,
                NominalMolds = 18,
                NominalValves = 110
            };
            HanaProductionRepository.EnsureDefaultShiftSchedules(line);

            return new ProductionTrackingDocument
            {
                DocNum = 22098,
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
                    Team = "Équipe C",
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
                    TotalPalettes = 83, // 83 * 155 = 12865 + 108 = 12973 == ContentTabQuantity (RG-BG-34)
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
        public void BgVisibility_ShowsOnlyBgTab_HidesSuiviProductionAndOtherUnits()
        {
            var bgCfg = _visibility.ResolveForUnit(ProductionUnitType.Bg);
            Assert.True(bgCfg.ShowBgTab);
            Assert.False(bgCfg.ShowCommonTab);
            Assert.False(bgCfg.ShowCo2Tab);
            Assert.False(bgCfg.ShowPlasturgieTab);
            Assert.False(bgCfg.ShowSiroperieTab);
            Assert.False(bgCfg.ShowConditionnementTab);

            var noneCfg = _visibility.ResolveForUnit(ProductionUnitType.Aucune);
            Assert.False(noneCfg.ShowBgTab);
            Assert.False(noneCfg.ShowCo2Tab);
            Assert.False(noneCfg.ShowPlasturgieTab);
            Assert.False(noneCfg.ShowSiroperieTab);
        }

        [Fact]
        public void BgAutoFill_NightShiftCrossesMidnight_AndComputesTotalConformAndVariance()
        {
            var doc = CreateValidBgDocument();
            _calculator.RecalculateAll(doc);

            // Quart de nuit 22:00 -> 07:00 => Date Fin = Date Début + 1 jour
            Assert.Equal(new DateTime(2026, 12, 24), doc.Common.StartDate.Value);
            Assert.Equal(new DateTime(2026, 12, 25), doc.Common.EndDate.Value);
            Assert.Equal(new TimeSpan(22, 0, 0), doc.Common.StartTime.Value);
            Assert.Equal(new TimeSpan(7, 0, 0), doc.Common.EndTime.Value);

            // Total conforme = quantité Contenu ; Écart = floor(159479 / 12) - 12973 = 13289 - 12973 = 316
            Assert.Equal(12973m, doc.Common.TotalConformEndOfLinePacks);
            Assert.Equal(316m, doc.Common.PackagingVariancePacks);

            // Auto-remplissage paramètres ligne & préforme/bouchon OF
            Assert.Equal("L4-S1BG35", doc.Bg.LineCode);
            Assert.Equal("35CL", doc.Bg.Format);
            Assert.Equal("4108", doc.Bg.ProductionCode);
            Assert.Equal("PREFORME 35CL 18.7G", doc.Bg.PreformType);
            Assert.Equal("BOUCHON 28MM", doc.Bg.CapType);
            Assert.Equal(350m, doc.Bg.NetContentMl);
        }

        [Fact]
        public void BgValidation_AllowsZeroBlocageProduit_BlocksZeroOrMissingBgInputs()
        {
            var doc = CreateValidBgDocument();
            _calculator.RecalculateAll(doc);
            var ok = _validator.Validate(doc);
            Assert.True(ok.IsValid, string.Join(" | ", ok.Errors.Select(e => $"{e.RuleCode}/{e.FieldName}: {e.Message}")));

            // Champ numérique BG à 0 (ex: CO2 sur BG) -> bloqué (RG-BG-43)
            doc.Bg.ConsumedCo2Kg = 0m;
            var koCo2 = _validator.Validate(doc);
            Assert.False(koCo2.IsValid);
            Assert.Contains(koCo2.Errors, e => e.RuleCode == "RG-SP-06" && e.FieldName == "BgCo2Conso");

            // Sur EAU/JUS, CO2 = 0 est accepté (RG-BG-43)
            doc.Line.RawLineType = "EAU";
            var okEau = _validator.Validate(doc);
            Assert.True(okEau.IsValid, string.Join(" | ", okEau.Errors.Select(e => e.Message)));

            // Rebut = 0 est accepté mais déclenche une alerte confirmable (RG-BG-32)
            doc.Bg.ProductionScrapBottles = 0;
            var warnRebut = _validator.Validate(doc);
            Assert.True(warnRebut.IsValid);
            Assert.Contains(warnRebut.Warnings, w => w.RuleCode == "RG-BG-32");
        }

        [Fact]
        public void V3_BgRules_InterferenceOverlap_And_ShiftBounds_And_ConfigurableParams()
        {
            var doc = CreateValidBgDocument();
            doc.Common.Shift = ShiftType.Matin; // 07:00 -> 15:00
            _calculator.RecalculateAll(doc);

            // Arrêt hors du quart (16:00 - 16:30) -> bloqué (RG-BG-49)
            doc.Interferences.Add(new InterferenceRow
            {
                LineNum = 1,
                Machine = "Souffleuse",
                StartTime = new TimeSpan(16, 0, 0),
                EndTime = new TimeSpan(16, 30, 0),
                Category = InterferenceCategory.Panne,
                Label = "Hors quart"
            });
            var outRes = _validator.Validate(doc);
            Assert.Contains(outRes.Errors, e => e.RuleCode == "RG-BG-49");

            // Deux arrêts qui se chevauchent dans le quart (09:00-09:30 et 09:20-09:45) -> bloqué (RG-BG-50)
            doc.Interferences.Clear();
            doc.Interferences.Add(new InterferenceRow { LineNum = 1, Machine = "Souffleuse", StartTime = new TimeSpan(9, 0, 0), EndTime = new TimeSpan(9, 30, 0), Category = InterferenceCategory.Panne, Label = "Arrêt 1" });
            doc.Interferences.Add(new InterferenceRow { LineNum = 2, Machine = "Boucheuse", StartTime = new TimeSpan(9, 20, 0), EndTime = new TimeSpan(9, 45, 0), Category = InterferenceCategory.Reglage, Label = "Arrêt 2" });
            var ovRes = _validator.Validate(doc);
            Assert.Contains(ovRes.Errors, e => e.RuleCode == "RG-BG-50");

            // Paramètre BG_BLOQ_CADENCE = NON : cadence > nominale devient une alerte non bloquante (RG-BG-09)
            doc.Interferences.Clear();
            doc.Common.OperatingCadence = 38000m; // > 36000
            doc.Parameters.BlockCadenceOverNominal = false;
            var cadWarn = _validator.Validate(doc);
            Assert.True(cadWarn.IsValid);
            Assert.Contains(cadWarn.Warnings, w => w.RuleCode == "RG-BG-09");

            // Alerte consommation MP sous la nomenclature (RG-BG-40) & alerte perte opératoire négative / performance > 100% (RG-BG-62/69)
            doc.Common.OperatingCadence = 34000m;
            doc.ProductionOrder.BomBaseQtyByMaterial["BOUCHON"] = 12.5m; // attendu = 12973 * 12.5 = 162162.5 > 160000 saisis
            doc.Line.NominalCadence = 15000m; // cadence nominale basse pour déclencher perf > 100% et perte opératoire < 0
            var bomAndTrsWarn = _validator.Validate(doc);
            Assert.Contains(bomAndTrsWarn.Warnings, w => w.RuleCode == "RG-BG-40");
            Assert.Contains(bomAndTrsWarn.Warnings, w => w.RuleCode == "RG-BG-62");
            Assert.Contains(bomAndTrsWarn.Warnings, w => w.RuleCode == "RG-BG-69");
        }

        [Fact]
        public void GaseliaSchemaMapping_ResolvesUnitTypes_FormatMl_TeamLeader_AndBomPreforms()
        {
            Assert.Equal(ProductionUnitType.Bg, HanaProductionRepository.ParseUnitType("BG"));
            Assert.Equal(ProductionUnitType.Bg, HanaProductionRepository.ParseUnitType("EAU"));
            Assert.Equal(ProductionUnitType.Bg, HanaProductionRepository.ParseUnitType("JUS"));
            Assert.Equal(ProductionUnitType.Plasturgie, HanaProductionRepository.ParseUnitType("PREFORME"));
            Assert.Equal(ProductionUnitType.Plasturgie, HanaProductionRepository.ParseUnitType("BOUCHON"));
            Assert.Equal(ProductionUnitType.Co2, HanaProductionRepository.ParseUnitType("CO2"));
            Assert.Equal(ProductionUnitType.Siroperie, HanaProductionRepository.ParseUnitType("SIROPERIE"));
            Assert.Equal(ProductionUnitType.Aucune, HanaProductionRepository.ParseUnitType(""));

            Assert.Equal(350m, HanaProductionRepository.ParseFormatToMl("35CL"));
            Assert.Equal(1250m, HanaProductionRepository.ParseFormatToMl("1.25L"));
            Assert.Equal(12, HanaProductionRepository.InferBottlesPerPackFromText("35CP12", "YA ORANGE 35 CL X 12"));

            var repo = new HanaProductionRepository(new FakeHanaExecutor());
            Assert.Equal("IDRISSA KONE", repo.GetTeamLeaderName("366"));

            // Nomenclature 1:1 (12 préformes/pack), OF 10 000 packs (120 000 préformes), 2 000 packs déjà fabriqués -> plafond 96 000
            decimal ceiling = HanaProductionRepository.ComputeBomPreformCeiling(120000m, 12m, 10000m, 2000m, 5000m, 12);
            Assert.Equal(96000m, ceiling);
        }
    }
}
