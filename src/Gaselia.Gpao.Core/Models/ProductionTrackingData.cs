using System;
using System.Collections.Generic;

namespace Gaselia.Gpao.Core.Models
{
    /// <summary>
    /// Ligne du tableau multi-lignes des interférences / arrêts de production (RG-SP-17).
    /// </summary>
    public class InterferenceRow
    {
        public int LineNum { get; set; }
        public string Machine { get; set; } = string.Empty;
        public TimeSpan StartTime { get; set; }
        public TimeSpan EndTime { get; set; }
        public InterferenceCategory Category { get; set; }
        public string Label { get; set; } = string.Empty;

        /// <summary>N° d'appel GMAO (renseigné si Panne avec intervention).</summary>
        public string GmaoCallNumber { get; set; } = string.Empty;

        /// <summary>Durée calculée en minutes (gère le passage de minuit).</summary>
        public decimal DurationMinutes
        {
            get
            {
                var diff = EndTime - StartTime;
                if (diff < TimeSpan.Zero)
                {
                    diff = diff.Add(TimeSpan.FromHours(24));
                }
                return (decimal)diff.TotalMinutes;
            }
        }
    }

    /// <summary>
    /// Socle commun de l'onglet « Suivi Production » (RG-SP-01 à RG-SP-09, RG-SP-12 v3).
    /// </summary>
    public class CommonTrackingData
    {
        public string Team { get; set; } = string.Empty;
        public string TeamLeaderCode { get; set; } = string.Empty;
        public string TeamLeaderName { get; set; } = string.Empty;
        public ShiftType? Shift { get; set; }

        // Alimentés automatiquement (RG-SP-09)
        public DateTime? StartDate { get; set; }
        public TimeSpan? StartTime { get; set; }
        public DateTime? EndDate { get; set; }
        public TimeSpan? EndTime { get; set; }

        // Paramètres et flux (RG-SP-01 à RG-SP-08)
        public decimal? OperatingCadence { get; set; }
        public int? FunctionalMolds { get; set; }
        public int? FunctionalValves { get; set; }
        public decimal? LoadedPreforms { get; set; }
        public decimal? BlownPreforms { get; set; }
        public decimal? MeterConsumedPreforms { get; set; }
        public decimal? FilledBottles { get; set; }

        /// <summary>Seul champ facultatif qui accepte 0 (exception RG-SP-06).</summary>
        public decimal? BlockedProductPacks { get; set; }

        /// <summary>Alimenté automatiquement depuis Quantité (onglet Contenu) (RG-SP-07).</summary>
        public decimal TotalConformEndOfLinePacks { get; set; }

        /// <summary>Champ calculé lecture seule (RG-SP-08).</summary>
        public decimal PackagingVariancePacks { get; set; }
    }

    /// <summary>
    /// Onglet CO2 (RG-SP-12 v1 / RG-SP-13 v3).
    /// </summary>
    public class Co2TrackingData
    {
        public decimal? StartProductionQty { get; set; }
        public decimal? EndProductionQty { get; set; }

        /// <summary>Calculé : Quantité fin - Quantité début.</summary>
        public decimal ProducedQty { get; set; }

        /// <summary>Récupéré automatiquement depuis Quantité (onglet Contenu).</summary>
        public decimal StoredQty { get; set; }

        /// <summary>Cycle de production atelier CO2 (Slide 2 NB).</summary>
        public string ProductionCycle { get; set; } = string.Empty;
    }

    /// <summary>
    /// Onglet Plasturgie (RG-SP-13 v1 / RG-SP-14 v3).
    /// </summary>
    public class PlasturgieTrackingData
    {
        /// <summary>Menu déroulant Type : Bouchon / Préforme (Slide 3).</summary>
        public PlasturgieProductType? ProductType { get; set; }
        public string Color { get; set; } = string.Empty;
        public string Grammage { get; set; } = string.Empty;
        public string MaterialBatchNumber { get; set; } = string.Empty;
        public StorageType? Storage { get; set; }
        public decimal? QtyPerStorageUnit { get; set; }
        public int? FirstStorageUnitNumber { get; set; }
        public int? LastStorageUnitNumber { get; set; }

        // Champs calculés / récupérés
        public int StorageUnitCount { get; set; }
        public decimal ProducedQty { get; set; }
        public decimal EndOfProductionQty { get; set; }

        // Production et performance
        public decimal? OperatingCadence { get; set; }
        public decimal? StartCounter { get; set; }
        public decimal? EndCounter { get; set; }

        // Pertes matière (Kg)
        public decimal? MaterialPurgeKg { get; set; }
        public decimal? ScrapKg { get; set; }
        public decimal? SortedProductKg { get; set; }
        public decimal? SiloQtyKg { get; set; }
    }

    /// <summary>
    /// Onglet BG — Boissons Gazeuses (RG-SP-15 v3 / Slide 4).
    /// </summary>
    public class BgTrackingData
    {
        // Identification du quart
        public string LineCode { get; set; } = string.Empty;
        public string DayName { get; set; } = string.Empty;
        public string ProductionCode { get; set; } = string.Empty;
        public string ProductName { get; set; } = string.Empty;
        public string Format { get; set; } = string.Empty;
        public string PreformType { get; set; } = string.Empty;
        public string CapType { get; set; } = string.Empty;

        // Paramètres de ligne
        public string BatchNumber { get; set; } = string.Empty;
        public decimal? SetCadenceBtlePerHour { get; set; }
        public int? ValveCount { get; set; }
        public int? MoldCount { get; set; }
        public decimal NetContentMl { get; set; }

        // Réalisation du quart
        public int? TotalPalettes { get; set; }
        public int? LoosePacks { get; set; }
        public int? LabSampleBottles { get; set; }
        public int? ProductionScrapBottles { get; set; }

        /// <summary>Calculé : (TotalPalette * NbPacksParPalette) + PackVrac.</summary>
        public int TotalPacks { get; set; }

        // Consommation de matières premières
        public decimal? ConsumedPreforms { get; set; }
        public decimal? ConsumedCaps { get; set; }
        public decimal? ConsumedLabels { get; set; }
        public decimal? FilledBeverageLiters { get; set; }
        public decimal? ConsumedCo2Kg { get; set; }
        public decimal? ShrinkFilmKg { get; set; }
        public decimal? StretchFilmKg { get; set; }
        public decimal? ConsumedGlueUnits { get; set; }

        // Déclaration des déchets de production (Kg)
        public decimal? ScrapPreformsKg { get; set; }
        public decimal? ScrapEmptyBottlesKg { get; set; }
        public decimal? ScrapCapsKg { get; set; }
    }

    /// <summary>
    /// Ligne matière première consommée en Siroperie (liée à la nomenclature + traçabilité lot/péremption, Slide 5).
    /// </summary>
    public class SiroperieMaterialLine
    {
        public string ItemCode { get; set; } = string.Empty;
        public string ItemName { get; set; } = string.Empty;
        public decimal PlannedQty { get; set; }
        public decimal ActualQty { get; set; }
        public string UnitOfMeasure { get; set; } = string.Empty;
        public string BatchReference { get; set; } = string.Empty;
        public DateTime? ExpiryDate { get; set; }
    }

    /// <summary>
    /// Onglet Siroperie (RG-SP-16 v3 / Slide 5 + ajouts métier).
    /// </summary>
    public class SiroperieTrackingData
    {
        // Identification de la préparation
        public string TankNumber { get; set; } = string.Empty;
        public string SyrupBatchNumber { get; set; } = string.Empty;
        public string ProductName { get; set; } = string.Empty;
        public SyrupType? SyrupType { get; set; }

        // Ajouts Slide 5 (traçabilité fabrication)
        public string ManufacturingTeam { get; set; } = string.Empty;
        public ShiftType? ManufacturingShift { get; set; }
        public string TechnicianName { get; set; } = string.Empty;
        public decimal? ManufacturedUnitsCount { get; set; }
        public TimeSpan? ManufacturingStartTime { get; set; }
        public TimeSpan? ManufacturingEndTime { get; set; }
        public TimeSpan? PasteurizationStartTime { get; set; }
        public TimeSpan? PasteurizationEndTime { get; set; }
        public TimeSpan? MixingStartTime { get; set; }
        public TimeSpan? MixingEndTime { get; set; }
        public decimal? FinishedSyrupDensityKgPerL { get; set; }

        // Matières premières consommées (liées à la nomenclature SAP, modifiables)
        public decimal? SugarConsumedKg { get; set; }
        public decimal? TreatedWaterConsumedL { get; set; }
        public decimal? ConcentrateOrAromaKg { get; set; }
        public decimal? AcidifierKg { get; set; }
        public decimal? PreservativeKg { get; set; }
        public decimal? ColorantKg { get; set; }
        public List<SiroperieMaterialLine> MaterialLines { get; set; } = new List<SiroperieMaterialLine>();

        // Paramètres process
        public decimal? SimpleSyrupBrix { get; set; }
        public decimal? FinishedSyrupBrix { get; set; }
        public decimal? FinishedSyrupPh { get; set; }
        public decimal? DissolutionTemperatureC { get; set; }
        public decimal? DissolutionTimeMin { get; set; }

        // Réalisation de la préparation
        public decimal? SimpleSyrupVolumeL { get; set; }
        public decimal? DilutionWaterVolumeL { get; set; }
        public decimal? FinishedSyrupProducedVolumeL { get; set; }
        public decimal? TransferredVolumeL { get; set; }
        public decimal? TankResidualVolumeL { get; set; }
        public decimal? LossesAndPurgesL { get; set; }
    }

    /// <summary>
    /// Document complet « Entrée en stock des produits fabriqués » (OIGN) avec son contexte référentiel.
    /// </summary>
    public class ProductionTrackingDocument
    {
        public int DocNum { get; set; }
        public DateTime DocumentDate { get; set; }

        /// <summary>Quantité déclarée dans l'onglet Contenu (packs pour BG/Cond, kg pour CO2, unités pour Plasturgie).</summary>
        public decimal ContentTabQuantity { get; set; }

        public ProductionLineRef Line { get; set; } = new ProductionLineRef();
        public ProductionOrderRef ProductionOrder { get; set; } = new ProductionOrderRef();
        public ItemMasterRef Item { get; set; } = new ItemMasterRef();
        public GpaoParameters Parameters { get; set; } = new GpaoParameters();
        public bool DuplicateShiftDetected { get; set; }

        public CommonTrackingData Common { get; set; } = new CommonTrackingData();
        public Co2TrackingData Co2 { get; set; } = new Co2TrackingData();
        public PlasturgieTrackingData Plasturgie { get; set; } = new PlasturgieTrackingData();
        public BgTrackingData Bg { get; set; } = new BgTrackingData();
        public SiroperieTrackingData Siroperie { get; set; } = new SiroperieTrackingData();

        public List<InterferenceRow> Interferences { get; set; } = new List<InterferenceRow>();
    }
}
