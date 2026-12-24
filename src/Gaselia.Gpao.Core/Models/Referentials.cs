using System;
using System.Collections.Generic;

namespace Gaselia.Gpao.Core.Models
{
    /// <summary>
    /// Tranche horaire d'un quart pour une ligne de production (Table Ligne OP).
    /// </summary>
    public class ShiftSchedule
    {
        public string LineCode { get; set; } = string.Empty;
        public ShiftType Shift { get; set; }
        public TimeSpan StartTime { get; set; }
        public TimeSpan EndTime { get; set; }
    }

    /// <summary>
    /// Fiche Ligne de production (Section 1.1 & RG-SP-19).
    /// </summary>
    public class ProductionLineRef
    {
        public string Code { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public string RawLineType { get; set; } = string.Empty;
        public ProductionUnitType UnitType { get; set; }

        /// <summary>Cadence nominale (btle/h pour BG/Conditionnement, kg/h pour CO2, pièces/h pour Plasturgie).</summary>
        public decimal NominalCadence { get; set; }

        public int NominalMolds { get; set; }
        public int NominalValves { get; set; }
        public int BottlesPerPack { get; set; }
        public int PacksPerPalette { get; set; }

        public List<ShiftSchedule> ShiftSchedules { get; set; } = new List<ShiftSchedule>();
    }

    /// <summary>
    /// Données article issues de OITM (RG-SP-19).
    /// </summary>
    public class ItemMasterRef
    {
        public string ItemCode { get; set; } = string.Empty;
        public string ItemName { get; set; } = string.Empty;
        public int BottlesPerPack { get; set; }
        public int PacksPerPalette { get; set; }
        public string Format { get; set; } = string.Empty;
        public string Flavor { get; set; } = string.Empty;
        public decimal NetContentMl { get; set; }
        public decimal PreformGrammageGrams { get; set; }

        /// <summary>Tolérance Brix pour la Siroperie (RG-SP-16).</summary>
        public decimal? TargetBrixMin { get; set; }
        public decimal? TargetBrixMax { get; set; }
    }

    /// <summary>
    /// Données reprises de l'Ordre de Production (OWOR + WOR1).
    /// </summary>
    public class ProductionOrderRef
    {
        public int DocEntry { get; set; }
        public int DocNum { get; set; }
        public string ItemCode { get; set; } = string.Empty;
        public string LineCode { get; set; } = string.Empty;
        public int LineDocEntry { get; set; }
        public string LineType { get; set; } = string.Empty;
        public string LineDescription { get; set; } = string.Empty;
        public string LineFormat { get; set; } = string.Empty;
        public decimal NominalCadence { get; set; }
        public int NominalMolds { get; set; }
        public int NominalValves { get; set; }
        public decimal PlannedOrderQty { get; set; }
        public decimal CompletedOrderQty { get; set; }
        public decimal BasePreformsPerUnit { get; set; }
        public string PreformItemName { get; set; } = string.Empty;
        public string CapItemName { get; set; } = string.Empty;

        /// <summary>Quantité totale de préformes planifiée sur l'OF (WOR1).</summary>
        public decimal PlannedPreformsQty { get; set; }

        /// <summary>Quantité de préformes théorique selon la nomenclature et la quantité à fabriquer du document.</summary>
        public decimal BomPreformsForReceiptQty { get; set; }

        /// <summary>Quantité totale de préformes déjà chargées sur les quarts précédents du même OF (RG-BG-12).</summary>
        public decimal AlreadyLoadedPreformsOnOrder { get; set; }

        /// <summary>Quantités de base nomenclature (WOR1.BaseQty) par famille MP (RG-BG-39..46).</summary>
        public Dictionary<string, decimal> BomBaseQtyByMaterial { get; set; } = new Dictionary<string, decimal>(StringComparer.OrdinalIgnoreCase);

        /// <summary>Champs renommés/ajoutés sur OWOR (Slide 6).</summary>
        public DateTime? OpenDate { get; set; }
        public TimeSpan? OpenTime { get; set; }
        public DateTime? EndDate { get; set; }
        public TimeSpan? EndTime { get; set; }
        public ShiftType? Shift { get; set; }
    }

    /// <summary>
    /// Référentiel machine par unité de production (RG-SP-19).
    /// </summary>
    public class MachineRef
    {
        public string Code { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public ProductionUnitType UnitType { get; set; }
    }
}
