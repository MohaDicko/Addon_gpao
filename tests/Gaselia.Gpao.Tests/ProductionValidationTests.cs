using System;
using System.Collections.Generic;
using System.Linq;
using Gaselia.Gpao.Core.Models;
using Gaselia.Gpao.Core.Services;
using Xunit;

namespace Gaselia.Gpao.Tests
{
    public class ProductionValidationTests
    {
        private readonly ProductionValidationService _validator = new ProductionValidationService();
        private readonly ProductionCalculationService _calculator = new ProductionCalculationService();

        private static ProductionTrackingDocument CreateValidBottlingDocument()
        {
            return new ProductionTrackingDocument
            {
                DocNum = 7687,
                DocumentDate = new DateTime(2026, 7, 31),
                ContentTabQuantity = 12973,
                Line = new ProductionLineRef
                {
                    Code = "L2",
                    Name = "Ligne 2",
                    UnitType = ProductionUnitType.Conditionnement,
                    NominalCadence = 30000,
                    NominalMolds = 20,
                    NominalValves = 110,
                    BottlesPerPack = 12,
                    PacksPerPalette = 155,
                    ShiftSchedules = new List<ShiftSchedule>
                    {
                        new ShiftSchedule { LineCode = "L2", Shift = ShiftType.Matin, StartTime = new TimeSpan(7, 0, 0), EndTime = new TimeSpan(15, 0, 0) },
                        new ShiftSchedule { LineCode = "L2", Shift = ShiftType.ApresMidi, StartTime = new TimeSpan(15, 0, 0), EndTime = new TimeSpan(22, 0, 0) },
                        new ShiftSchedule { LineCode = "L2", Shift = ShiftType.Nuit, StartTime = new TimeSpan(22, 0, 0), EndTime = new TimeSpan(6, 0, 0) }
                    }
                },
                ProductionOrder = new ProductionOrderRef
                {
                    DocEntry = 100,
                    DocNum = 5001,
                    ItemCode = "BG-30CL-LEM",
                    LineCode = "L2",
                    PlannedPreformsQty = 200000,
                    BomPreformsForReceiptQty = 180000
                },
                Item = new ItemMasterRef
                {
                    ItemCode = "BG-30CL-LEM",
                    ItemName = "Bubble up Lemon",
                    BottlesPerPack = 12,
                    PacksPerPalette = 155,
                    Format = "30 CL",
                    Flavor = "Lemon",
                    NetContentMl = 300
                },
                Common = new CommonTrackingData
                {
                    Team = "Equipe C",
                    TeamLeaderCode = "205",
                    TeamLeaderName = "ZAKARIA SOUMAH",
                    Shift = ShiftType.ApresMidi,
                    OperatingCadence = 28000,
                    FunctionalMolds = 18,
                    FunctionalValves = 107,
                    LoadedPreforms = 165000,
                    BlownPreforms = 164000,
                    MeterConsumedPreforms = 163130,
                    FilledBottles = 159479,
                    BlockedProductPacks = 0, // Exception RG-SP-06 : 0 admis
                    TotalConformEndOfLinePacks = 12973
                }
            };
        }

        [Fact]
        public void ValidBottlingDocument_PassesAllChecks()
        {
            var doc = CreateValidBottlingDocument();
            _calculator.RecalculateAll(doc);

            var result = _validator.Validate(doc);

            Assert.True(result.IsValid, string.Join(" | ", result.Errors.Select(e => $"{e.RuleCode}: {e.Message}")));
        }

        [Fact]
        public void Annexe_DocumentExemple7686_DetectsExpectedAnomalies()
        {
            // Reproduction exacte de l'Annexe page 8 du cahier des charges (Document n° 7686)
            var doc = CreateValidBottlingDocument();
            doc.DocNum = 7686;
            doc.Common.LoadedPreforms = 107;
            doc.Common.BlownPreforms = 159697;
            doc.Common.MeterConsumedPreforms = 163130;
            doc.Common.FilledBottles = 159479;
            doc.Common.BlockedProductPacks = 0;

            var result = _validator.Validate(doc);

            Assert.False(result.IsValid);
            Assert.Contains(result.Errors, e => e.RuleCode == "RG-SP-04a");
            Assert.Contains(result.Errors, e => e.RuleCode == "RG-SP-04b");
            Assert.Contains(result.Errors, e => e.RuleCode == "RG-SP-04c");
            Assert.DoesNotContain(result.Errors, e => e.RuleCode == "RG-SP-04d");
            Assert.DoesNotContain(result.Errors, e => e.RuleCode == "RG-SP-06");
        }

        [Fact]
        public void RG_SP_01_OperatingCadenceExceedingNominal_IsBlocked()
        {
            var doc = CreateValidBottlingDocument();
            doc.Common.OperatingCadence = 31000; // > 30000

            var result = _validator.Validate(doc);

            Assert.Contains(result.Errors, e =>
                e.RuleCode == "RG-SP-01" &&
                e.Message == "La cadence opératoire ne peut pas dépasser la cadence nominale de la ligne.");
        }

        [Fact]
        public void RG_SP_02_MoldsAndValvesExceedingNominal_AreBlockedWithExactMessages()
        {
            var doc = CreateValidBottlingDocument();
            doc.Common.FunctionalMolds = 22;  // > 20
            doc.Common.FunctionalValves = 115; // > 110

            var result = _validator.Validate(doc);

            Assert.Contains(result.Errors, e =>
                e.RuleCode == "RG-SP-02" &&
                e.Message == "Le nombre de moules fonctionnels (22) dépasse la capacité nominale de la ligne.");
            Assert.Contains(result.Errors, e =>
                e.RuleCode == "RG-SP-02" &&
                e.Message == "Le nombre de vannes fonctionnelles (115) dépasse la capacité nominale de la ligne.");
        }

        [Fact]
        public void RG_SP_03_LoadedPreformsExceedingOrderOrBom_IsBlocked()
        {
            var doc = CreateValidBottlingDocument();
            doc.Common.LoadedPreforms = 185000; // <= 200000 (OF) mais > 180000 (Nomenclature)

            var result = _validator.Validate(doc);

            Assert.Contains(result.Errors, e => e.RuleCode == "RG-SP-03");
        }

        [Fact]
        public void RG_SP_05_TotalConformPacksExceedingTheoreticalFloor_IsBlocked()
        {
            var doc = CreateValidBottlingDocument();
            // floor(159479 / 12) = 13289 packs max
            doc.ContentTabQuantity = 13290;
            doc.Common.TotalConformEndOfLinePacks = 13290;

            var result = _validator.Validate(doc);

            Assert.Contains(result.Errors, e => e.RuleCode == "RG-SP-05");
        }

        [Fact]
        public void RG_SP_06_ZeroOrMissingRequiredField_IsBlocked_ExceptBlocage()
        {
            var doc = CreateValidBottlingDocument();
            doc.Common.BlockedProductPacks = null; // Facultatif -> OK
            doc.Common.OperatingCadence = 0;       // Interdit -> KO

            var result = _validator.Validate(doc);

            Assert.Contains(result.Errors, e => e.RuleCode == "RG-SP-06" && e.FieldName == "CadenceOperatoire");
            Assert.DoesNotContain(result.Errors, e => e.FieldName == "BlocageProduitPack");
        }

        [Fact]
        public void RG_SP_12_Co2_ValidationAndCalculation()
        {
            var doc = CreateValidBottlingDocument();
            doc.Line.UnitType = ProductionUnitType.Co2;
            doc.Common.Shift = ShiftType.Matin;
            doc.ContentTabQuantity = 195;
            doc.Co2.StartProductionQty = 1240;
            doc.Co2.EndProductionQty = 1440;

            _calculator.RecalculateAll(doc);
            var okResult = _validator.Validate(doc);

            Assert.Equal(200m, doc.Co2.ProducedQty);
            Assert.Equal(195m, doc.Co2.StoredQty);
            Assert.True(okResult.IsValid);

            // Stockée > Produite -> bloqué
            doc.ContentTabQuantity = 210;
            _calculator.RecalculateAll(doc);
            var koResult = _validator.Validate(doc);
            Assert.Contains(koResult.Errors, e => e.RuleCode == "RG-SP-12");

            // Quart Après-Midi interdit pour CO2 (Slide 7)
            doc.Common.Shift = ShiftType.ApresMidi;
            var shiftKo = _validator.Validate(doc);
            Assert.Contains(shiftKo.Errors, e => e.RuleCode == "RG-SP-11" && e.FieldName == "Quart");
        }

        [Fact]
        public void RG_SP_13_Plasturgie_ValidationAndCalculation()
        {
            var doc = CreateValidBottlingDocument();
            doc.Line.UnitType = ProductionUnitType.Plasturgie;
            doc.Line.NominalCadence = 18000;
            doc.ContentTabQuantity = 96000;
            doc.Plasturgie = new PlasturgieTrackingData
            {
                ProductType = PlasturgieProductType.Preforme,
                Color = "Vert",
                Grammage = "18,7 g",
                MaterialBatchNumber = "LOT-0512",
                Storage = StorageType.Carton,
                QtyPerStorageUnit = 1200,
                FirstStorageUnitNumber = 1041,
                LastStorageUnitNumber = 1121,
                OperatingCadence = 17000,
                StartCounter = 452100,
                EndCounter = 548300,
                MaterialPurgeKg = 12.5m,
                ScrapKg = 3.2m,
                SortedProductKg = 1.8m,
                SiloQtyKg = 840m
            };

            _calculator.RecalculateAll(doc);
            var result = _validator.Validate(doc);

            Assert.Equal(80, doc.Plasturgie.StorageUnitCount);
            Assert.Equal(96000m, doc.Plasturgie.ProducedQty);
            Assert.Equal(96000m, doc.Plasturgie.EndOfProductionQty);
            Assert.True(result.IsValid);
        }

        [Fact]
        public void RG_SP_16_Siroperie_BrixAndVolumeControls()
        {
            var doc = CreateValidBottlingDocument();
            doc.Line.UnitType = ProductionUnitType.Siroperie;
            doc.Line.NominalCadence = 12000m;
            doc.Item.TargetBrixMin = 48.0m;
            doc.Item.TargetBrixMax = 49.0m;
            doc.Siroperie = new SiroperieTrackingData
            {
                TankNumber = "Cuve 2",
                SyrupBatchNumber = "SIR-2610",
                SyrupType = SyrupType.Compose,
                SimpleSyrupVolumeL = 6200,
                DilutionWaterVolumeL = 4270,
                FinishedSyrupProducedVolumeL = 10500,
                TransferredVolumeL = 10200,
                TankResidualVolumeL = 200,
                LossesAndPurgesL = 100,
                FinishedSyrupBrix = 48.6m,
            };

            var trs = _calculator.RecalculateAll(doc);
            var valid = _validator.Validate(doc);
            Assert.Equal(10500m, doc.Siroperie.FinishedSyrupProducedVolumeL);
            Assert.True(valid.IsValid, string.Join(" | ", valid.Errors.Select(e => e.Message)));
            Assert.Equal(0, valid.Warnings.Count);
            Assert.Equal(10500m, trs.ProducedQuantityUnits);
            Assert.Equal(10400m, trs.GoodQuantityUnits);
            Assert.Equal(0.5m, trs.QualityLossMin);

            // Brix hors tolérance et volume transféré > volume produit
            doc.Siroperie.FinishedSyrupBrix = 51.0m;
            doc.Siroperie.TransferredVolumeL = 10501m;
            var ko = _validator.Validate(doc);
            Assert.Contains(ko.Errors, e => e.FieldName == "SiroperieVolTransfere");
            Assert.Contains(ko.Warnings, e => e.RuleCode == "RG-SI-25");

            // L'écart de bilan de volume affiche une alerte sans bloquer la validation.
            doc.Siroperie.FinishedSyrupBrix = 48.6m;
            doc.Siroperie.TransferredVolumeL = 10200m;
            doc.Siroperie.TankResidualVolumeL = 100m;
            var mismatch = _validator.Validate(doc);
            Assert.True(mismatch.IsValid);
            Assert.Contains(mismatch.Warnings, e => e.RuleCode == "RG-SI-33");
        }
    }
}
