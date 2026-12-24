using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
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
    /// Référentiel SAP HANA connecté aux tables réelles Gasélia :
    /// - OWOR / WOR1 (U_Ligne5, U_CodeLigne, U_Type, U_CadenceStd, U_CodeFormat, U_NbMouleTh, U_NbVanneTh)
    /// - @LIGNE_OP3 & @GAS_LIGNE_OP (Fiche Ligne de production & horaires par quart)
    /// - OITM / @T_CONDITIONNEMENT / @CONDITIONNEMNT (U_Conditionnement, U_Gamme = 'PRF' / 'CPS')
    /// - OHEM / @INFOS_EQUIPE_L (Code Chef Équipe -> Nom Chef Équipe)
    /// </summary>
    public class HanaProductionRepository
    {
        private readonly IHanaQueryExecutor _executor;

        public HanaProductionRepository(IHanaQueryExecutor executor)
        {
            _executor = executor ?? throw new ArgumentNullException(nameof(executor));
        }

        public ProductionOrderRef GetProductionOrder(int docEntry, decimal receiptQtyInPacks, int bottlesPerPack = 0)
        {
            if (docEntry <= 0) return null;
            return QueryProductionOrder($"T0.\"DocEntry\" = {docEntry}", receiptQtyInPacks, bottlesPerPack);
        }

        public ProductionOrderRef GetProductionOrderByDocNum(int docNum, decimal receiptQtyInPacks, int bottlesPerPack = 0)
        {
            if (docNum <= 0) return null;
            return QueryProductionOrder($"T0.\"DocNum\" = {docNum}", receiptQtyInPacks, bottlesPerPack);
        }

        private ProductionOrderRef QueryProductionOrder(string whereClause, decimal receiptQtyInPacks, int bottlesPerPack)
        {
            const string preformPredicate = @"
                (
                    UPPER(IFNULL(I1.""U_Gamme"", '')) = 'PRF'
                    OR UPPER(IFNULL(I1.""U_GAS_TYPE_COMP"", '')) = 'PREFORME'
                    OR UPPER(IFNULL(I1.""ItemName"", '')) LIKE '%PREFORME%'
                    OR UPPER(IFNULL(I1.""ItemName"", '')) LIKE '%PRÉFORME%'
                )";

            const string capPredicate = @"
                (
                    UPPER(IFNULL(I2.""U_Gamme"", '')) = 'CPS'
                    OR UPPER(IFNULL(I2.""U_GAS_TYPE_COMP"", '')) = 'BOUCHON'
                    OR UPPER(IFNULL(I2.""ItemName"", '')) LIKE '%BOUCHON%'
                )";

            string sql = $@"
SELECT TOP 1
    T0.""DocEntry"",
    T0.""DocNum"",
    T0.""ItemCode"",
    IFNULL(T0.""U_CodeLigne"", IFNULL(T0.""U_GAS_LIGNE"", '')) AS ""LineCode"",
    IFNULL(T0.""U_Ligne5"", 0) AS ""LineDocEntry"",
    IFNULL(T0.""U_Type"", '') AS ""LineType"",
    IFNULL(T0.""U_Description"", '') AS ""LineDescription"",
    IFNULL(T0.""U_CodeFormat"", '') AS ""LineFormat"",
    IFNULL(T0.""U_CadenceStd"", 0) AS ""NominalCadence"",
    IFNULL(T0.""U_NbMouleTh"", 0) AS ""NominalMolds"",
    IFNULL(T0.""U_NbVanneTh"", 0) AS ""NominalValves"",
    IFNULL(T0.""PlannedQty"", 0) AS ""PlannedQty"",
    IFNULL(T0.""CmpltQty"", 0) AS ""CmpltQty"",
    T0.""PostDate"" AS ""OpenDate"",
    IFNULL(T0.""U_GAS_H_OUV"", '') AS ""OpenTime"",
    T0.""CloseDate"" AS ""EndDate"",
    IFNULL(T0.""U_GAS_H_FIN"", '') AS ""EndTime"",
    IFNULL(T0.""U_GAS_QUART"", 0) AS ""Shift"",
    IFNULL((
        SELECT SUM(W1.""PlannedQty"")
        FROM ""WOR1"" W1
        INNER JOIN ""OITM"" I1 ON I1.""ItemCode"" = W1.""ItemCode""
        WHERE W1.""DocEntry"" = T0.""DocEntry"" AND {preformPredicate}
    ), 0) AS ""PlannedPreformsQty"",
    IFNULL((
        SELECT SUM(W1.""BaseQty"")
        FROM ""WOR1"" W1
        INNER JOIN ""OITM"" I1 ON I1.""ItemCode"" = W1.""ItemCode""
        WHERE W1.""DocEntry"" = T0.""DocEntry"" AND {preformPredicate}
    ), 0) AS ""BasePreformsPerUnit"",
    IFNULL((
        SELECT MAX(I1.""ItemName"")
        FROM ""WOR1"" W1
        INNER JOIN ""OITM"" I1 ON I1.""ItemCode"" = W1.""ItemCode""
        WHERE W1.""DocEntry"" = T0.""DocEntry"" AND {preformPredicate}
    ), '') AS ""PreformItemName"",
    IFNULL((
        SELECT SUM(IFNULL(H.""U_GAS_PREF_CHARG"", 0))
        FROM ""OIGN"" H
        INNER JOIN ""IGN1"" L ON L.""DocEntry"" = H.""DocEntry""
        WHERE L.""BaseEntry"" = T0.""DocEntry""
          AND L.""BaseType"" = 202
    ), 0) AS ""AlreadyLoadedPreformsOnOrder"",
    IFNULL((
        SELECT MAX(I2.""ItemName"")
        FROM ""WOR1"" W2
        INNER JOIN ""OITM"" I2 ON I2.""ItemCode"" = W2.""ItemCode""
        WHERE W2.""DocEntry"" = T0.""DocEntry"" AND {capPredicate}
    ), '') AS ""CapItemName""
FROM ""OWOR"" T0
WHERE {whereClause}
ORDER BY T0.""DocEntry"" DESC";

            var rows = SafeQuery(sql);
            if (rows.Count == 0) return null;

            var r = rows[0];
            decimal plannedPreforms = ToDecimal(r["PlannedPreformsQty"]);
            decimal basePerUnit = ToDecimal(r["BasePreformsPerUnit"]);
            decimal plannedOrderQty = ToDecimal(r["PlannedQty"]);
            decimal completedOrderQty = ToDecimal(r["CmpltQty"]);

            decimal bomCeiling = ComputeBomPreformCeiling(
                plannedPreforms,
                basePerUnit,
                plannedOrderQty,
                completedOrderQty,
                receiptQtyInPacks,
                bottlesPerPack);

            var orderRef = new ProductionOrderRef
            {
                DocEntry = ToInt(r["DocEntry"]),
                DocNum = ToInt(r["DocNum"]),
                ItemCode = Convert.ToString(r["ItemCode"])?.Trim() ?? string.Empty,
                LineCode = Convert.ToString(r["LineCode"])?.Trim() ?? string.Empty,
                LineDocEntry = ToInt(r["LineDocEntry"]),
                LineType = Convert.ToString(r["LineType"])?.Trim() ?? string.Empty,
                LineDescription = Convert.ToString(r["LineDescription"])?.Trim() ?? string.Empty,
                LineFormat = Convert.ToString(r["LineFormat"])?.Trim() ?? string.Empty,
                NominalCadence = ToDecimal(r["NominalCadence"]),
                NominalMolds = ToInt(r["NominalMolds"]),
                NominalValves = ToInt(r["NominalValves"]),
                PlannedOrderQty = plannedOrderQty,
                CompletedOrderQty = completedOrderQty,
                BasePreformsPerUnit = basePerUnit,
                PreformItemName = Convert.ToString(r["PreformItemName"])?.Trim() ?? string.Empty,
                CapItemName = Convert.ToString(r["CapItemName"])?.Trim() ?? string.Empty,
                PlannedPreformsQty = plannedPreforms,
                AlreadyLoadedPreformsOnOrder = ToDecimal(r["AlreadyLoadedPreformsOnOrder"]),
                BomPreformsForReceiptQty = bomCeiling,
                OpenDate = ToNullableDate(r["OpenDate"]),
                OpenTime = ToNullableTime(r["OpenTime"]),
                EndDate = ToNullableDate(r["EndDate"]),
                EndTime = ToNullableTime(r["EndTime"]),
                Shift = ToNullableShift(r["Shift"])
            };

            LoadOrderBomMaterials(orderRef);
            return orderRef;
        }

        private void LoadOrderBomMaterials(ProductionOrderRef orderRef)
        {
            if (orderRef == null || orderRef.DocEntry <= 0) return;
            string sql = $@"
SELECT IFNULL(I.""U_Gamme"", '') AS ""Gamme"", IFNULL(I.""ItemName"", '') AS ""ItemName"", IFNULL(W.""BaseQty"", 0) AS ""BaseQty""
FROM ""WOR1"" W
INNER JOIN ""OITM"" I ON I.""ItemCode"" = W.""ItemCode""
WHERE W.""DocEntry"" = {orderRef.DocEntry}";

            foreach (var r in SafeQuery(sql))
            {
                decimal baseQty = ToDecimal(r["BaseQty"]);
                if (baseQty <= 0m) continue;
                string gamme = (Convert.ToString(r["Gamme"]) ?? string.Empty).Trim().ToUpperInvariant();
                string name = (Convert.ToString(r["ItemName"]) ?? string.Empty).Trim().ToUpperInvariant();

                string key = null;
                if (gamme == "PRF" || name.Contains("PREFORME") || name.Contains("PRÉFORME")) key = "PREFORME";
                else if (gamme == "CPS" || name.Contains("BOUCHON")) key = "BOUCHON";
                else if (gamme == "CO2" || name.Contains("CO2")) key = "CO2";
                else if (name.Contains("ETIQUETTE") || name.Contains("ÉTIQUETTE")) key = "ETIQUETTE";
                else if (name.Contains("RETRACT") || name.Contains("RÉTRACT")) key = "FILM_RET";
                else if (name.Contains("ETIRAB") || name.Contains("ÉTIRAB")) key = "FILM_ETI";
                else if (name.Contains("COLLE")) key = "COLLE";
                else if (name.Contains("SIROP") || name.Contains("BOISSON")) key = "BOISSON";

                if (key != null)
                {
                    orderRef.BomBaseQtyByMaterial[key] = orderRef.BomBaseQtyByMaterial.TryGetValue(key, out decimal prev)
                        ? prev + baseQty
                        : baseQty;
                }
            }
        }

        /// <summary>
        /// RG-BG-22 / RG-BG-24 : Liste les articles d'une gamme (ex: 'PRF' préformes, 'CPS' bouchons).
        /// </summary>
        public List<string> GetItemsByGamme(string gammeCode, string nameKeywordFallback)
        {
            string safeGamme = EscapeHanaString((gammeCode ?? string.Empty).Trim().ToUpperInvariant());
            string safeKw = EscapeHanaString((nameKeywordFallback ?? string.Empty).Trim().ToUpperInvariant());
            string sql = $@"
SELECT DISTINCT TOP 80 TRIM(IFNULL(""ItemName"", '')) AS ""ItemName""
FROM ""OITM""
WHERE IFNULL(""ItemName"", '') <> ''
  AND (UPPER(IFNULL(""U_Gamme"", '')) = '{safeGamme}'
       OR ('' <> '{safeKw}' AND UPPER(IFNULL(""ItemName"", '')) LIKE '%{safeKw}%'))
ORDER BY ""ItemName""";

            var list = new List<string>();
            foreach (var r in SafeQuery(sql))
            {
                string n = Convert.ToString(r["ItemName"])?.Trim();
                if (!string.IsNullOrEmpty(n))
                {
                    if (n.Length > 50) n = n.Substring(0, 50);
                    if (!list.Contains(n, StringComparer.OrdinalIgnoreCase)) list.Add(n);
                }
            }
            return list;
        }

        /// <summary>
        /// RG-SP-03 : Plafond de préformes tenant compte de l'OF, de la quantité déjà fabriquée (OWOR.CmpltQty)
        /// et du ratio nomenclature (WOR1.BaseQty).
        /// </summary>
        public static decimal ComputeBomPreformCeiling(
            decimal plannedPreforms,
            decimal basePerUnit,
            decimal plannedOrderQty,
            decimal completedOrderQty,
            decimal receiptQtyInPacks,
            int bottlesPerPack)
        {
            if (plannedPreforms <= 0m && basePerUnit <= 0m) return 0m;

            // Préformes restantes disponibles sur l'OF après déduction des quantités déjà fabriquées
            decimal remainingOfPreforms = plannedPreforms;
            if (plannedPreforms > 0m && basePerUnit > 0m && completedOrderQty > 0m)
            {
                decimal remaining = plannedPreforms - (completedOrderQty * basePerUnit);
                if (remaining > 0m) remainingOfPreforms = remaining;
            }

            // Si la nomenclature inclut une tolérance de perte au-dessus du nombre exact de bouteilles par pack,
            // plafonner également au prorata de la quantité déclarée dans l'entrée en stock.
            if (basePerUnit > 0m && receiptQtyInPacks > 0m && bottlesPerPack > 0 && basePerUnit > bottlesPerPack)
            {
                decimal receiptBomAllowance = basePerUnit * receiptQtyInPacks;
                return remainingOfPreforms > 0m
                    ? Math.Min(remainingOfPreforms, receiptBomAllowance)
                    : receiptBomAllowance;
            }

            return remainingOfPreforms;
        }

        public ProductionLineRef GetProductionLine(string lineCode, int lineDocEntry = 0, ProductionOrderRef ofSnapshot = null)
        {
            string safeCode = EscapeHanaString(lineCode);
            ProductionLineRef line = null;

            // 1. Recherche dans la table réelle Gasélia @LIGNE_OP3 (par DocEntry = OWOR.U_Ligne5 ou par U_CodeLigne)
            if (lineDocEntry > 0 || !string.IsNullOrWhiteSpace(safeCode))
            {
                string where = lineDocEntry > 0
                    ? $"\"DocEntry\" = {lineDocEntry}"
                    : $"\"U_CodeLigne\" = '{safeCode}'";

                string ligneOp3Sql = $@"
SELECT TOP 1
    IFNULL(""U_CodeLigne"", '') AS ""Code"",
    IFNULL(""U_Description"", '') AS ""Name"",
    IFNULL(""U_Type"", '') AS ""UnitType"",
    IFNULL(""U_CadenceStd"", 0) AS ""NominalCadence"",
    IFNULL(""U_NbMouleTh"", 0) AS ""NominalMolds"",
    IFNULL(""U_NbVanneTh"", 0) AS ""NominalValves""
FROM ""@LIGNE_OP3""
WHERE {where}
ORDER BY ""DocEntry"" DESC";

                var op3Rows = SafeQuery(ligneOp3Sql);
                if (op3Rows.Count > 0)
                {
                    var r = op3Rows[0];
                    line = new ProductionLineRef
                    {
                        Code = Convert.ToString(r["Code"])?.Trim() ?? string.Empty,
                        Name = Convert.ToString(r["Name"])?.Trim() ?? string.Empty,
                        RawLineType = Convert.ToString(r["UnitType"])?.Trim().ToUpperInvariant() ?? string.Empty,
                        UnitType = ParseUnitType(Convert.ToString(r["UnitType"])),
                        NominalCadence = ToDecimal(r["NominalCadence"]),
                        NominalMolds = ToInt(r["NominalMolds"]),
                        NominalValves = ToInt(r["NominalValves"])
                    };
                }
            }

            // 2. Fallback @GAS_LIGNE_PROD
            if (line == null && !string.IsNullOrWhiteSpace(safeCode))
            {
                string gasSql = $@"
SELECT
    ""Code"",
    ""Name"",
    IFNULL(""U_UNIT_TYPE"", '') AS ""UnitType"",
    IFNULL(""U_CAD_NOM"", 0) AS ""NominalCadence"",
    IFNULL(""U_MOULES_NOM"", 0) AS ""NominalMolds"",
    IFNULL(""U_VANNES_NOM"", 0) AS ""NominalValves"",
    IFNULL(""U_BTLE_PACK"", 0) AS ""BottlesPerPack"",
    IFNULL(""U_PACK_PAL"", 0) AS ""PacksPerPalette""
FROM ""@GAS_LIGNE_PROD""
WHERE ""Code"" = '{safeCode}'";

                var gasRows = SafeQuery(gasSql);
                if (gasRows.Count > 0)
                {
                    var r = gasRows[0];
                    line = new ProductionLineRef
                    {
                        Code = Convert.ToString(r["Code"])?.Trim() ?? string.Empty,
                        Name = Convert.ToString(r["Name"])?.Trim() ?? string.Empty,
                        UnitType = ParseUnitType(Convert.ToString(r["UnitType"])),
                        NominalCadence = ToDecimal(r["NominalCadence"]),
                        NominalMolds = ToInt(r["NominalMolds"]),
                        NominalValves = ToInt(r["NominalValves"]),
                        BottlesPerPack = ToInt(r["BottlesPerPack"]),
                        PacksPerPalette = ToInt(r["PacksPerPalette"])
                    };
                }
            }

            // 3. Superposition des valeurs portées directement par l'Ordre de Production (OWOR)
            if (ofSnapshot != null)
            {
                if (line == null)
                {
                    line = new ProductionLineRef
                    {
                        Code = ofSnapshot.LineCode,
                        Name = ofSnapshot.LineDescription,
                        RawLineType = (ofSnapshot.LineType ?? string.Empty).Trim().ToUpperInvariant(),
                        UnitType = ParseUnitType(ofSnapshot.LineType)
                    };
                }
                else
                {
                    if (!string.IsNullOrWhiteSpace(ofSnapshot.LineCode)) line.Code = ofSnapshot.LineCode;
                    if (!string.IsNullOrWhiteSpace(ofSnapshot.LineDescription)) line.Name = ofSnapshot.LineDescription;
                    if (!string.IsNullOrWhiteSpace(ofSnapshot.LineType))
                    {
                        line.RawLineType = ofSnapshot.LineType.Trim().ToUpperInvariant();
                        line.UnitType = ParseUnitType(ofSnapshot.LineType);
                    }
                }

                if (ofSnapshot.NominalCadence > 0m) line.NominalCadence = ofSnapshot.NominalCadence;
                if (ofSnapshot.NominalMolds > 0) line.NominalMolds = ofSnapshot.NominalMolds;
                if (ofSnapshot.NominalValves > 0) line.NominalValves = ofSnapshot.NominalValves;
            }

            if (line == null)
            {
                return new ProductionLineRef { UnitType = ProductionUnitType.Aucune };
            }

            // 4. Horaires de quart depuis @GAS_LIGNE_OP + valeurs par défaut Gasélia
            LoadShiftSchedules(line);
            return line;
        }

        private void LoadShiftSchedules(ProductionLineRef line)
        {
            string safeCode = EscapeHanaString(line.Code);
            string opSql = $@"
SELECT
    ""U_LIGNE"",
    ""U_QUART"",
    ""U_HEURE_DEB"",
    ""U_HEURE_FIN""
FROM ""@GAS_LIGNE_OP""
WHERE ""U_LIGNE"" IN ('{safeCode}', '*')
ORDER BY CASE WHEN ""U_LIGNE"" = '{safeCode}' THEN 0 ELSE 1 END";

            foreach (var opRow in SafeQuery(opSql))
            {
                var shift = ToNullableShift(opRow["U_QUART"]);
                var start = ToNullableTime(opRow["U_HEURE_DEB"]);
                var end = ToNullableTime(opRow["U_HEURE_FIN"]);
                if (shift.HasValue && start.HasValue && end.HasValue &&
                    !line.ShiftSchedules.Any(s => s.Shift == shift.Value))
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

            // Garantir les tranches horaires standard Gasélia si la ligne n'a pas encore de surcharge dans @GAS_LIGNE_OP
            EnsureDefaultShiftSchedules(line);
        }

        public static void EnsureDefaultShiftSchedules(ProductionLineRef line)
        {
            if (line == null) return;

            if (line.UnitType == ProductionUnitType.Co2)
            {
                AddScheduleIfMissing(line, ShiftType.Matin, new TimeSpan(7, 0, 0), new TimeSpan(19, 0, 0));
                AddScheduleIfMissing(line, ShiftType.Nuit, new TimeSpan(19, 0, 0), new TimeSpan(7, 0, 0));
            }
            else
            {
                AddScheduleIfMissing(line, ShiftType.Matin, new TimeSpan(7, 0, 0), new TimeSpan(15, 0, 0));
                AddScheduleIfMissing(line, ShiftType.ApresMidi, new TimeSpan(15, 0, 0), new TimeSpan(22, 0, 0));
                AddScheduleIfMissing(line, ShiftType.Nuit, new TimeSpan(22, 0, 0), new TimeSpan(7, 0, 0));
            }
        }

        private static void AddScheduleIfMissing(ProductionLineRef line, ShiftType shift, TimeSpan start, TimeSpan end)
        {
            if (!line.ShiftSchedules.Any(s => s.Shift == shift))
            {
                line.ShiftSchedules.Add(new ShiftSchedule
                {
                    LineCode = line.Code,
                    Shift = shift,
                    StartTime = start,
                    EndTime = end
                });
            }
        }

        public ItemMasterRef GetItemMaster(string itemCode, string fallbackFormat = "")
        {
            if (string.IsNullOrWhiteSpace(itemCode)) return null;
            string safeCode = EscapeHanaString(itemCode);

            string sql = $@"
SELECT
    I.""ItemCode"",
    I.""ItemName"",
    IFNULL(I.""U_GAS_BTLE_PK"", 0) AS ""GasBtlePk"",
    IFNULL(I.""U_GAS_PK_PAL"", 0) AS ""GasPkPal"",
    IFNULL(I.""U_GAS_FORMAT"", '') AS ""GasFormat"",
    IFNULL(I.""U_Code_Parfum"", IFNULL(I.""U_GAS_PARFUM"", '')) AS ""Flavor"",
    IFNULL(I.""U_GAS_CONT_ML"", 0) AS ""GasContMl"",
    IFNULL(I.""U_GAS_GRAMMAGE"", 0) AS ""PreformGrammageGrams"",
    I.""U_GAS_BRIX_MIN"" AS ""TargetBrixMin"",
    I.""U_GAS_BRIX_MAX"" AS ""TargetBrixMax"",
    IFNULL(I.""U_Conditionnement"", '') AS ""CondCode"",
    IFNULL(TC.""U_NBRE_BOTTLE"", '') AS ""TcBottles"",
    IFNULL(TC.""U_NBRE_PACK_PALETTE"", 0) AS ""TcPacksPal"",
    IFNULL(TC.""U_Code_Format"", '') AS ""TcFormat"",
    IFNULL(C.""U_Conditionnement"", '') AS ""CondBottles"",
    IFNULL(C.""U_NbrPackPalette"", '') AS ""CondPacksPal"",
    IFNULL(C.""U_Format"", '') AS ""CondFormat""
FROM ""OITM"" I
LEFT JOIN ""@T_CONDITIONNEMENT"" TC ON TC.""Code"" = I.""U_Conditionnement""
LEFT JOIN ""@CONDITIONNEMNT"" C ON C.""Code"" = I.""U_Conditionnement""
WHERE I.""ItemCode"" = '{safeCode}'";

            var rows = SafeQuery(sql);
            if (rows.Count == 0) return null;

            var r = rows[0];
            string itemName = Convert.ToString(r["ItemName"])?.Trim() ?? string.Empty;
            string condCode = Convert.ToString(r["CondCode"])?.Trim() ?? string.Empty;

            int bottlesPerPack = FirstPositiveInt(
                r["GasBtlePk"],
                r["TcBottles"],
                r["CondBottles"]);
            if (bottlesPerPack <= 0)
            {
                bottlesPerPack = InferBottlesPerPackFromText(condCode, itemName);
            }

            int packsPerPalette = FirstPositiveInt(
                r["GasPkPal"],
                r["TcPacksPal"],
                r["CondPacksPal"]);

            string format = FirstNonEmpty(
                Convert.ToString(r["GasFormat"]),
                Convert.ToString(r["TcFormat"]),
                Convert.ToString(r["CondFormat"]),
                fallbackFormat);

            decimal netContentMl = ToDecimal(r["GasContMl"]);
            if (netContentMl <= 0m)
            {
                netContentMl = ParseFormatToMl(format);
            }

            return new ItemMasterRef
            {
                ItemCode = Convert.ToString(r["ItemCode"])?.Trim() ?? string.Empty,
                ItemName = itemName,
                BottlesPerPack = bottlesPerPack,
                PacksPerPalette = packsPerPalette,
                Format = format,
                Flavor = Convert.ToString(r["Flavor"])?.Trim() ?? string.Empty,
                NetContentMl = netContentMl,
                PreformGrammageGrams = ToDecimal(r["PreformGrammageGrams"]),
                TargetBrixMin = ToNullableDecimal(r["TargetBrixMin"]),
                TargetBrixMax = ToNullableDecimal(r["TargetBrixMax"])
            };
        }

        /// <summary>
        /// Recherche le nom complet du Chef d'équipe à partir de son code (OHEM.empID / matricule, fallback @INFOS_EQUIPE_L).
        /// Reproduit la recherche formatée Gasélia GET_NOM_CHEFEQ_SUR_ENTREE sur OHEM.
        /// </summary>
        public string GetTeamLeaderName(string code)
        {
            if (string.IsNullOrWhiteSpace(code)) return string.Empty;
            string trimmed = code.Trim();
            string safe = EscapeHanaString(trimmed);

            string whereOhem = int.TryParse(trimmed, NumberStyles.Integer, CultureInfo.InvariantCulture, out int empId)
                ? $@"""empID"" = {empId} OR IFNULL(""ExtEmpNo"", '') = '{safe}' OR IFNULL(""U_SERH_matrc"", '') = '{safe}'"
                : $@"IFNULL(""ExtEmpNo"", '') = '{safe}' OR IFNULL(""U_SERH_matrc"", '') = '{safe}'";

            string ohemSql = $@"
SELECT TOP 1
    TRIM(IFNULL(""firstName"", '') || ' ' || IFNULL(""lastName"", '')) AS ""FullName""
FROM ""OHEM""
WHERE {whereOhem}";

            var ohemRows = SafeQuery(ohemSql);
            if (ohemRows.Count > 0)
            {
                string name = Convert.ToString(ohemRows[0]["FullName"])?.Trim();
                if (!string.IsNullOrEmpty(name)) return name;
            }

            string eqSql = $@"
SELECT TOP 1 ""U_NomChefEqu"" AS ""FullName""
FROM ""@INFOS_EQUIPE_L""
WHERE CAST(""U_CodeChefEq"" AS NVARCHAR(30)) = '{safe}'
  AND IFNULL(""U_NomChefEqu"", '') <> ''";

            var eqRows = SafeQuery(eqSql);
            if (eqRows.Count > 0)
            {
                return Convert.ToString(eqRows[0]["FullName"])?.Trim() ?? string.Empty;
            }

            return string.Empty;
        }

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
            foreach (var r in SafeQuery(sql))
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
            foreach (var r in SafeQuery(sql))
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
            foreach (var r in SafeQuery(sql))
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

        /// <summary>
        /// Charge la table de paramètres GPAO (@GAS_PARAM) pour rendre les seuils, tolérances et blocages
        /// paramétrables directement dans SAP B1 (Chapitre 2.1 & réunion du 24/12/2026).
        /// </summary>
        public GpaoParameters GetParameters()
        {
            var p = new GpaoParameters();
            string sql = @"SELECT ""Code"", IFNULL(""U_VALEUR"", '') AS ""Val"" FROM ""@GAS_PARAM""";
            foreach (var r in SafeQuery(sql))
            {
                string code = (Convert.ToString(r["Code"]) ?? string.Empty).Trim().ToUpperInvariant();
                string val = (Convert.ToString(r["Val"]) ?? string.Empty).Trim().ToUpperInvariant();
                if (string.IsNullOrEmpty(code) || string.IsNullOrEmpty(val)) continue;

                switch (code)
                {
                    case "BG_BLOQ_CADENCE": p.BlockCadenceOverNominal = val != "NON" && val != "N" && val != "0" && val != "FALSE"; break;
                    case "BG_BLOQ_MOULE_VANNE": p.BlockMoldsValvesOverNominal = val != "NON" && val != "N" && val != "0" && val != "FALSE"; break;
                    case "BG_TOL_PREF_PCT": p.PreformLossTolerancePercent = ToDecimal(val); break;
                    case "BG_BLOQ_PERTE_QUAL": p.IncludeBlockedPacksInQualityLoss = val == "OUI" || val == "Y" || val == "1" || val == "TRUE"; break;
                    case "BG_SEUIL_ECART_PK": p.BgPackagingVarianceAlertThreshold = ToDecimal(val); break;
                    case "BG_TOL_MP_PCT": p.BgMaterialTolerancePercent = ToDecimal(val); break;
                    case "CO2_PERTE_QUAL": p.IncludeCo2VarianceInQualityLoss = val != "NON" && val != "N" && val != "0" && val != "FALSE"; break;
                    case "CO2_SEUIL_PERTE_KG": p.Co2LossAlertThresholdKg = ToDecimal(val); break;
                    case "LOT_PERIME_MODE": p.BlockExpiredBatch = val == "BLOCAGE" || val == "BLOQUANT" || val == "OUI"; break;
                    case "SI_TOL_MP_PCT": p.SiroperieMaterialTolerancePercent = ToDecimal(val); break;
                }
            }
            return p;
        }

        /// <summary>
        /// RG-BG-02 / RG-SI-02 / RG-PL-02 / RG-CO-02 : Vérifie si une entrée en stock existe déjà
        /// pour la même combinaison (Ligne, Date, Quart, OP).
        /// </summary>
        public bool HasDuplicateShiftEntry(string lineCode, DateTime docDate, ShiftType shift, int orderDocEntry, int excludeOignDocEntry = 0)
        {
            if (orderDocEntry <= 0) return false;
            string safeLine = EscapeHanaString(lineCode);
            string dateStr = docDate.ToString("yyyyMMdd", CultureInfo.InvariantCulture);
            int shiftInt = (int)shift;

            string sql = $@"
SELECT COUNT(*) AS ""Cnt""
FROM ""OIGN"" H
INNER JOIN ""IGN1"" L ON L.""DocEntry"" = H.""DocEntry""
WHERE L.""BaseEntry"" = {orderDocEntry}
  AND L.""BaseType"" = 202
  AND IFNULL(H.""U_GAS_QUART"", 0) = {shiftInt}
  AND TO_VARCHAR(H.""DocDate"", 'YYYYMMDD') = '{dateStr}'
  AND ('' = '{safeLine}' OR IFNULL(H.""U_GAS_BG_LIGNE"", '') = '{safeLine}')
  AND H.""DocEntry"" <> {excludeOignDocEntry}";

            var rows = SafeQuery(sql);
            return rows.Count > 0 && ToInt(rows[0]["Cnt"]) > 0;
        }

        /// <summary>
        /// RG-BG-48 / RG-SI-43 / RG-PL-27 / RG-CO-16 : Liste des machines rattachées à la ligne (OINS / @GAS_MACHINE)
        /// + « Ligne entière » pour les pauses et manques matière.
        /// </summary>
        public List<string> GetMachinesForLine(string lineCode, ProductionUnitType unitType)
        {
            var result = new List<string> { "Ligne entière" };
            string safeLine = EscapeHanaString(lineCode);

            if (!string.IsNullOrEmpty(safeLine))
            {
                // Équipements SAP (OINS) rattachés à la ligne si renseignés
                string oinsSql = $@"
SELECT DISTINCT TRIM(IFNULL(""street"", IFNULL(""itemName"", ''))) AS ""Mach""
FROM ""OINS""
WHERE IFNULL(""street"", '') <> ''
  AND (UPPER(IFNULL(""street"", '')) LIKE '%{safeLine.ToUpperInvariant()}%' OR UPPER(IFNULL(""internalSN"", '')) LIKE '%{safeLine.ToUpperInvariant()}%')";
                foreach (var r in SafeQuery(oinsSql))
                {
                    string m = Convert.ToString(r["Mach"])?.Trim();
                    if (!string.IsNullOrEmpty(m) && !result.Contains(m, StringComparer.OrdinalIgnoreCase))
                        result.Add(m);
                }
            }

            if (result.Count == 1)
            {
                string[] defaults = unitType == ProductionUnitType.Co2
                    ? new[] { "Compresseur CO2", "Sécheur", "Groupe froid" }
                    : unitType == ProductionUnitType.Siroperie
                        ? new[] { "Fondeur", "Pasteurisateur", "Cuve mélange", "Pompe transfert" }
                        : unitType == ProductionUnitType.Plasturgie
                            ? new[] { "Presse injection", "Sécheur matière", "Convoyeur", "Refroidisseur" }
                            : new[] { "Souffleuse", "Remplisseuse", "Boucheuse", "Étiqueteuse", "Codeur", "Fardeleuse", "Palettiseur", "Convoyeurs" };
                result.AddRange(defaults);
            }
            return result;
        }

        public static ProductionUnitType ParseUnitType(string raw)
        {
            switch ((raw ?? string.Empty).Trim().ToUpperInvariant())
            {
                case "BG":
                case "BOISSON GAZEUSE":
                case "BOISSONS GAZEUSES":
                case "EAU":
                case "EAU MINERALE":
                case "EAU MINÉRALE":
                case "JUS":
                    return ProductionUnitType.Bg;
                case "CO2":
                case "CO₂":
                    return ProductionUnitType.Co2;
                case "PLASTURGIE":
                case "PL":
                case "PREFORME":
                case "PRÉFORME":
                case "PREFORMES":
                case "BOUCHON":
                case "BOUCHONS":
                    return ProductionUnitType.Plasturgie;
                case "SIROPERIE":
                case "SIROP":
                    return ProductionUnitType.Siroperie;
                case "CONDITIONNEMENT":
                    return ProductionUnitType.Conditionnement;
                default:
                    return ProductionUnitType.Aucune;
            }
        }

        public static decimal ParseFormatToMl(string format)
        {
            if (string.IsNullOrWhiteSpace(format)) return 0m;
            string s = format.Trim().ToUpperInvariant().Replace(" ", "").Replace(",", ".");
            if (s.EndsWith("CL", StringComparison.Ordinal))
            {
                if (decimal.TryParse(s.Substring(0, s.Length - 2), NumberStyles.Any, CultureInfo.InvariantCulture, out decimal cl))
                    return cl * 10m;
            }
            else if (s.EndsWith("ML", StringComparison.Ordinal))
            {
                if (decimal.TryParse(s.Substring(0, s.Length - 2), NumberStyles.Any, CultureInfo.InvariantCulture, out decimal ml))
                    return ml;
            }
            else if (s.EndsWith("L", StringComparison.Ordinal))
            {
                if (decimal.TryParse(s.Substring(0, s.Length - 1), NumberStyles.Any, CultureInfo.InvariantCulture, out decimal l))
                    return l * 1000m;
            }
            return 0m;
        }

        public static int InferBottlesPerPackFromText(string condCode, string itemName)
        {
            if (!string.IsNullOrWhiteSpace(condCode))
            {
                var mCode = Regex.Match(condCode.Trim().ToUpperInvariant(), @"(?:P|C)(\d{1,2})$");
                if (mCode.Success && int.TryParse(mCode.Groups[1].Value, out int b1) && b1 > 0)
                    return b1;
            }
            if (!string.IsNullOrWhiteSpace(itemName))
            {
                var mName = Regex.Match(itemName.ToUpperInvariant(), @"(?:PACK\s+DE\s+|[X\*]\s*)(\d{1,2})\b");
                if (mName.Success && int.TryParse(mName.Groups[1].Value, out int b2) && b2 > 0)
                    return b2;
            }
            return 0;
        }

        private List<Dictionary<string, object>> SafeQuery(string sql)
        {
            try { return _executor.Query(sql) ?? new List<Dictionary<string, object>>(); }
            catch { return new List<Dictionary<string, object>>(); }
        }

        private static string FirstNonEmpty(params string[] candidates)
        {
            foreach (var c in candidates)
            {
                if (!string.IsNullOrWhiteSpace(c)) return c.Trim();
            }
            return string.Empty;
        }

        private static int FirstPositiveInt(params object[] values)
        {
            foreach (var v in values)
            {
                string s = Convert.ToString(v)?.Trim();
                if (!string.IsNullOrEmpty(s) && int.TryParse(s, NumberStyles.Integer, CultureInfo.InvariantCulture, out int n) && n > 0)
                    return n;
            }
            return 0;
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

        private static decimal ToDecimal(object val)
        {
            if (val == null || val == DBNull.Value) return 0m;
            if (val is decimal d) return d;
            string s = Convert.ToString(val, CultureInfo.InvariantCulture)?.Trim();
            if (string.IsNullOrEmpty(s)) return 0m;
            return decimal.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out decimal res) ? res : 0m;
        }

        private static decimal? ToNullableDecimal(object val)
        {
            if (val == null || val == DBNull.Value) return null;
            string s = Convert.ToString(val, CultureInfo.InvariantCulture)?.Trim();
            if (string.IsNullOrWhiteSpace(s)) return null;
            return decimal.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out decimal res) ? (decimal?)res : null;
        }

        private static int ToInt(object val)
        {
            if (val == null || val == DBNull.Value) return 0;
            if (val is int i) return i;
            string s = Convert.ToString(val, CultureInfo.InvariantCulture)?.Trim();
            if (string.IsNullOrEmpty(s)) return 0;
            if (int.TryParse(s, NumberStyles.Integer, CultureInfo.InvariantCulture, out int res)) return res;
            return decimal.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out decimal d) ? (int)d : 0;
        }

        private static DateTime? ToNullableDate(object val)
        {
            if (val == null || val == DBNull.Value) return null;
            if (val is DateTime dt) return dt.Year <= 1900 ? (DateTime?)null : dt;
            return DateTime.TryParse(Convert.ToString(val), out var parsed) && parsed.Year > 1900 ? (DateTime?)parsed : null;
        }

        private static TimeSpan? ToNullableTime(object val)
        {
            if (val == null || val == DBNull.Value) return null;
            string s = Convert.ToString(val)?.Trim();
            if (string.IsNullOrEmpty(s)) return null;
            if (TimeSpan.TryParseExact(s, @"hh\:mm", CultureInfo.InvariantCulture, out var tsExact)) return tsExact;
            if (TimeSpan.TryParse(s, out var ts) && ts.TotalDays < 1) return ts;
            // Format SAP B1 HHmm ou Hmm (ex: "0700", "700", "1430")
            if (s.Length == 3 && int.TryParse(s.Substring(0, 1), out int h3) && int.TryParse(s.Substring(1, 2), out int m3))
                return new TimeSpan(h3, m3, 0);
            if (s.Length == 4 && int.TryParse(s.Substring(0, 2), out int h4) && int.TryParse(s.Substring(2, 2), out int m4))
                return new TimeSpan(h4, m4, 0);
            return null;
        }

        private static ShiftType? ToNullableShift(object val)
        {
            if (val == null || val == DBNull.Value) return null;
            string s = Convert.ToString(val)?.Trim().ToUpperInvariant();
            if (s == "1" || s == "MAT" || s == "MATIN" || s == "M") return ShiftType.Matin;
            if (s == "2" || s == "APM" || s == "APRES-MIDI" || s == "APRES MIDI" || s == "AM") return ShiftType.ApresMidi;
            if (s == "3" || s == "NUI" || s == "NUIT" || s == "N") return ShiftType.Nuit;
            return null;
        }
    }
}
