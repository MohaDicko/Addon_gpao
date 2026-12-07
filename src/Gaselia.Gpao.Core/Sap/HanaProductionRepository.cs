using System;
using System.Collections.Generic;
using System.Globalization;
using Gaselia.Gpao.Core.Models;

namespace Gaselia.Gpao.Core.Sap
{
    /// <summary>
    /// Abstraction d'exécution de requêtes SAP HANA (implémentée par SAPbobsCOM.Recordset dans l'addon).
    /// </summary>
    public interface IHanaQueryExecutor
    {
        List<Dictionary<string, object>> Query(string hanaSql);
    }

    /// <summary>
    /// Référentiel SAP HANA pour charger les données de l'OF (OWOR/WOR1), Article (OITM),
    /// Fiche Ligne de production (@GAS_LIGNE_PROD) et Table Ligne OP (@GAS_LIGNE_OP).
    /// </summary>
    public class HanaProductionRepository
    {
        private readonly IHanaQueryExecutor _executor;

        public HanaProductionRepository(IHanaQueryExecutor executor)
        {
            _executor = executor ?? throw new ArgumentNullException(nameof(executor));
        }

        public ProductionOrderRef GetProductionOrder(int docEntry, decimal receiptQtyInPacks)
        {
            string sql = $@"
SELECT
    T0.""DocEntry"",
    T0.""DocNum"",
    T0.""ItemCode"",
    IFNULL(T0.""U_GAS_LIGNE"", '') AS ""LineCode"",
    T0.""PlannedQty"",
    T0.""PostDate"" AS ""OpenDate"",
    IFNULL(T0.""U_GAS_H_OUV"", '') AS ""OpenTime"",
    T0.""CloseDate"" AS ""EndDate"",
    IFNULL(T0.""U_GAS_H_FIN"", '') AS ""EndTime"",
    IFNULL(T0.""U_GAS_QUART"", 0) AS ""Shift"",
    IFNULL((
        SELECT SUM(W1.""PlannedQty"")
        FROM ""WOR1"" W1
        INNER JOIN ""OITM"" I1 ON I1.""ItemCode"" = W1.""ItemCode""
        WHERE W1.""DocEntry"" = T0.""DocEntry""
          AND IFNULL(I1.""U_GAS_TYPE_COMP"", '') = 'PREFORME'
    ), 0) AS ""PlannedPreformsQty"",
    IFNULL((
        SELECT SUM(W1.""BaseQty"")
        FROM ""WOR1"" W1
        INNER JOIN ""OITM"" I1 ON I1.""ItemCode"" = W1.""ItemCode""
        WHERE W1.""DocEntry"" = T0.""DocEntry""
          AND IFNULL(I1.""U_GAS_TYPE_COMP"", '') = 'PREFORME'
    ), 0) AS ""BasePreformsPerUnit""
FROM ""OWOR"" T0
WHERE T0.""DocEntry"" = {docEntry}";

            var rows = _executor.Query(sql);
            if (rows.Count == 0) return null;

            var r = rows[0];
            decimal basePerUnit = ToDecimal(r["BasePreformsPerUnit"]);

            return new ProductionOrderRef
            {
                DocEntry = ToInt(r["DocEntry"]),
                DocNum = ToInt(r["DocNum"]),
                ItemCode = Convert.ToString(r["ItemCode"]) ?? string.Empty,
                LineCode = Convert.ToString(r["LineCode"]) ?? string.Empty,
                PlannedPreformsQty = ToDecimal(r["PlannedPreformsQty"]),
                BomPreformsForReceiptQty = basePerUnit * receiptQtyInPacks,
                OpenDate = ToNullableDate(r["OpenDate"]),
                OpenTime = ToNullableTime(r["OpenTime"]),
                EndDate = ToNullableDate(r["EndDate"]),
                EndTime = ToNullableTime(r["EndTime"]),
                Shift = ToNullableShift(r["Shift"])
            };
        }

        public ProductionLineRef GetProductionLine(string lineCode)
        {
            string safeCode = EscapeHanaString(lineCode);
            string lineSql = $@"
SELECT
    ""Code"",
    ""Name"",
    IFNULL(""U_UNIT_TYPE"", 'CONDITIONNEMENT') AS ""UnitType"",
    IFNULL(""U_CAD_NOM"", 0) AS ""NominalCadence"",
    IFNULL(""U_MOULES_NOM"", 0) AS ""NominalMolds"",
    IFNULL(""U_VANNES_NOM"", 0) AS ""NominalValves"",
    IFNULL(""U_BTLE_PACK"", 0) AS ""BottlesPerPack"",
    IFNULL(""U_PACK_PAL"", 0) AS ""PacksPerPalette""
FROM ""@GAS_LIGNE_PROD""
WHERE ""Code"" = '{safeCode}'";

            var rows = _executor.Query(lineSql);
            if (rows.Count == 0) return null;

            var r = rows[0];
            var line = new ProductionLineRef
            {
                Code = Convert.ToString(r["Code"]) ?? string.Empty,
                Name = Convert.ToString(r["Name"]) ?? string.Empty,
                UnitType = ParseUnitType(Convert.ToString(r["UnitType"])),
                NominalCadence = ToDecimal(r["NominalCadence"]),
                NominalMolds = ToInt(r["NominalMolds"]),
                NominalValves = ToInt(r["NominalValves"]),
                BottlesPerPack = ToInt(r["BottlesPerPack"]),
                PacksPerPalette = ToInt(r["PacksPerPalette"])
            };

            string opSql = $@"
SELECT
    ""U_LIGNE"",
    ""U_QUART"",
    ""U_HEURE_DEB"",
    ""U_HEURE_FIN""
FROM ""@GAS_LIGNE_OP""
WHERE ""U_LIGNE"" = '{safeCode}'";

            foreach (var opRow in _executor.Query(opSql))
            {
                var shift = ToNullableShift(opRow["U_QUART"]);
                var start = ToNullableTime(opRow["U_HEURE_DEB"]);
                var end = ToNullableTime(opRow["U_HEURE_FIN"]);
                if (shift.HasValue && start.HasValue && end.HasValue)
                {
                    line.ShiftSchedules.Add(new ShiftSchedule
                    {
                        LineCode = line.Code,
                        Shift = shift.Value,
                        StartTime = start.Value,
                        EndTime = end.Value
                    });
                }
            }

            return line;
        }

        public ItemMasterRef GetItemMaster(string itemCode)
        {
            string safeCode = EscapeHanaString(itemCode);
            string sql = $@"
SELECT
    ""ItemCode"",
    ""ItemName"",
    IFNULL(""U_GAS_BTLE_PK"", 0) AS ""BottlesPerPack"",
    IFNULL(""U_GAS_PK_PAL"", 0) AS ""PacksPerPalette"",
    IFNULL(""U_GAS_FORMAT"", '') AS ""Format"",
    IFNULL(""U_GAS_PARFUM"", '') AS ""Flavor"",
    IFNULL(""U_GAS_CONT_ML"", 0) AS ""NetContentMl"",
    IFNULL(""U_GAS_GRAMMAGE"", 0) AS ""PreformGrammageGrams"",
    ""U_GAS_BRIX_MIN"" AS ""TargetBrixMin"",
    ""U_GAS_BRIX_MAX"" AS ""TargetBrixMax""
FROM ""OITM""
WHERE ""ItemCode"" = '{safeCode}'";

            var rows = _executor.Query(sql);
            if (rows.Count == 0) return null;

            var r = rows[0];
            return new ItemMasterRef
            {
                ItemCode = Convert.ToString(r["ItemCode"]) ?? string.Empty,
                ItemName = Convert.ToString(r["ItemName"]) ?? string.Empty,
                BottlesPerPack = ToInt(r["BottlesPerPack"]),
                PacksPerPalette = ToInt(r["PacksPerPalette"]),
                Format = Convert.ToString(r["Format"]) ?? string.Empty,
                Flavor = Convert.ToString(r["Flavor"]) ?? string.Empty,
                NetContentMl = ToDecimal(r["NetContentMl"]),
                PreformGrammageGrams = ToDecimal(r["PreformGrammageGrams"]),
                TargetBrixMin = ToNullableDecimal(r["TargetBrixMin"]),
                TargetBrixMax = ToNullableDecimal(r["TargetBrixMax"])
            };
        }

        /// <summary>
        /// Récupère les matières premières de la nomenclature des parfums (OITT/ITT1) pour pré-alimenter la Siroperie (Slide 5).
        /// </summary>
        public List<SiroperieMaterialLine> GetSyrupBomMaterials(string syrupItemCode, decimal batchQty)
        {
            string safeCode = EscapeHanaString(syrupItemCode);
            string sql = $@"
SELECT
    T1.""Code"" AS ""ItemCode"",
    T2.""ItemName"",
    T1.""Quantity"" AS ""BaseQty"",
    IFNULL(T2.""InvntryUom"", 'Kg') AS ""Uom""
FROM ""ITT1"" T1
INNER JOIN ""OITM"" T2 ON T2.""ItemCode"" = T1.""Code""
WHERE T1.""Father"" = '{safeCode}'
ORDER BY T1.""ChildNum""";

            var lines = new List<SiroperieMaterialLine>();
            foreach (var r in _executor.Query(sql))
            {
                decimal planned = ToDecimal(r["BaseQty"]) * batchQty;
                lines.Add(new SiroperieMaterialLine
                {
                    ItemCode = Convert.ToString(r["ItemCode"]) ?? string.Empty,
                    ItemName = Convert.ToString(r["ItemName"]) ?? string.Empty,
                    PlannedQty = planned,
                    ActualQty = planned,
                    UnitOfMeasure = Convert.ToString(r["Uom"]) ?? "Kg"
                });
            }
            return lines;
        }

        public List<InterferenceRow> GetInterferencesByOign(int oignDocEntry)
        {
            string sql = $@"
SELECT
    ""U_LINE_NUM"",
    ""U_MACHINE"",
    ""U_HEURE_DEB"",
    ""U_HEURE_FIN"",
    ""U_CATEGORIE"",
    ""U_LIBELLE"",
    ""U_NUM_GMAO""
FROM ""@GAS_SP_INTERF""
WHERE ""U_OIGN_ENTRY"" = {oignDocEntry}
ORDER BY ""U_LINE_NUM""";

            var rows = new List<InterferenceRow>();
            foreach (var r in _executor.Query(sql))
            {
                rows.Add(new InterferenceRow
                {
                    LineNum = ToInt(r["U_LINE_NUM"]),
                    Machine = Convert.ToString(r["U_MACHINE"]) ?? string.Empty,
                    StartTime = ToNullableTime(r["U_HEURE_DEB"]) ?? TimeSpan.Zero,
                    EndTime = ToNullableTime(r["U_HEURE_FIN"]) ?? TimeSpan.Zero,
                    Category = ParseInterferenceCategory(Convert.ToString(r["U_CATEGORIE"])),
                    Label = Convert.ToString(r["U_LIBELLE"]) ?? string.Empty,
                    GmaoCallNumber = Convert.ToString(r["U_NUM_GMAO"]) ?? string.Empty
                });
            }
            return rows;
        }

        public List<SiroperieMaterialLine> GetSiroperieMaterialsByOign(int oignDocEntry)
        {
            string sql = $@"
SELECT
    ""U_ITEM_CODE"",
    ""U_ITEM_NAME"",
    ""U_PLANNED_QTY"",
    ""U_ACTUAL_QTY"",
    ""U_UOM"",
    ""U_LOT_REF"",
    ""U_EXP_DATE""
FROM ""@GAS_SP_SIROP_MP""
WHERE ""U_OIGN_ENTRY"" = {oignDocEntry}
ORDER BY ""U_LINE_NUM""";

            var rows = new List<SiroperieMaterialLine>();
            foreach (var r in _executor.Query(sql))
            {
                rows.Add(new SiroperieMaterialLine
                {
                    ItemCode = Convert.ToString(r["U_ITEM_CODE"]) ?? string.Empty,
                    ItemName = Convert.ToString(r["U_ITEM_NAME"]) ?? string.Empty,
                    PlannedQty = ToDecimal(r["U_PLANNED_QTY"]),
                    ActualQty = ToDecimal(r["U_ACTUAL_QTY"]),
                    UnitOfMeasure = Convert.ToString(r["U_UOM"]) ?? string.Empty,
                    BatchReference = Convert.ToString(r["U_LOT_REF"]) ?? string.Empty,
                    ExpiryDate = ToNullableDate(r["U_EXP_DATE"])
                });
            }
            return rows;
        }

        private static InterferenceCategory ParseInterferenceCategory(string raw)
        {
            switch ((raw ?? string.Empty).Trim().ToUpperInvariant())
            {
                case "1":
                case "TEMPS_NON_REQUIS": return InterferenceCategory.TempsNonRequis;
                case "2":
                case "PANNE": return InterferenceCategory.Panne;
                case "3":
                case "REGLAGE": return InterferenceCategory.Reglage;
                case "4":
                case "CHANGEMENT": return InterferenceCategory.Changement;
                case "5":
                case "ATTENTE": return InterferenceCategory.Attente;
                case "6":
                case "MANQUE_MATIERE": return InterferenceCategory.ManqueMatiere;
                default: return InterferenceCategory.Panne;
            }
        }

        private static string EscapeHanaString(string input) => (input ?? string.Empty).Replace("'", "''");

        private static ProductionUnitType ParseUnitType(string raw)
        {
            switch ((raw ?? string.Empty).Trim().ToUpperInvariant())
            {
                case "CO2": return ProductionUnitType.Co2;
                case "PLASTURGIE": return ProductionUnitType.Plasturgie;
                case "BG": return ProductionUnitType.Bg;
                case "SIROPERIE": return ProductionUnitType.Siroperie;
                default: return ProductionUnitType.Conditionnement;
            }
        }

        private static decimal ToDecimal(object val)
        {
            if (val == null || val == DBNull.Value) return 0m;
            return Convert.ToDecimal(val, CultureInfo.InvariantCulture);
        }

        private static decimal? ToNullableDecimal(object val)
        {
            if (val == null || val == DBNull.Value || string.IsNullOrWhiteSpace(Convert.ToString(val))) return null;
            return Convert.ToDecimal(val, CultureInfo.InvariantCulture);
        }

        private static int ToInt(object val)
        {
            if (val == null || val == DBNull.Value) return 0;
            return Convert.ToInt32(val, CultureInfo.InvariantCulture);
        }

        private static DateTime? ToNullableDate(object val)
        {
            if (val == null || val == DBNull.Value) return null;
            if (val is DateTime dt) return dt;
            return DateTime.TryParse(Convert.ToString(val), out var parsed) ? (DateTime?)parsed : null;
        }

        private static TimeSpan? ToNullableTime(object val)
        {
            if (val == null || val == DBNull.Value) return null;
            string s = Convert.ToString(val)?.Trim();
            if (string.IsNullOrEmpty(s)) return null;
            if (TimeSpan.TryParse(s, out var ts)) return ts;
            // Format SAP B1 HHmm (ex: "0600" ou "1430")
            if (s.Length == 4 && int.TryParse(s.Substring(0, 2), out int h) && int.TryParse(s.Substring(2, 2), out int m))
            {
                return new TimeSpan(h, m, 0);
            }
            return null;
        }

        private static ShiftType? ToNullableShift(object val)
        {
            if (val == null || val == DBNull.Value) return null;
            string s = Convert.ToString(val)?.Trim().ToUpperInvariant();
            if (s == "1" || s == "MATIN" || s == "M") return ShiftType.Matin;
            if (s == "2" || s == "APRES-MIDI" || s == "APRES MIDI" || s == "AM") return ShiftType.ApresMidi;
            if (s == "3" || s == "NUIT" || s == "N") return ShiftType.Nuit;
            return null;
        }
    }
}
