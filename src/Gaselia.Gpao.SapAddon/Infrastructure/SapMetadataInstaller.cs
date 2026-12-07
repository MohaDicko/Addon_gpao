using System;
using System.Runtime.InteropServices;
using SAPbobsCOM;

namespace Gaselia.Gpao.SapAddon.Infrastructure
{
    /// <summary>
    /// Crée automatiquement l'ensemble des UDT et UDF requis par le cahier des charges (RG-SP-01 à RG-SP-19)
    /// via la DI API SAP Business One (compatible SAP HANA).
    /// </summary>
    public class SapMetadataInstaller
    {
        private readonly Company _company;

        public SapMetadataInstaller(Company company)
        {
            _company = company ?? throw new ArgumentNullException(nameof(company));
        }

        public void EnsureSchemaExists()
        {
            // 1. Tables utilisateurs (UDT) — TableDescription max 30 car. dans SAP B1
            CreateTable("GAS_LIGNE_PROD", "GPAO - Lignes production", BoUTBTableType.bott_NoObject);
            CreateTable("GAS_LIGNE_OP", "GPAO - Horaires Ligne OP", BoUTBTableType.bott_NoObjectAutoIncrement);
            CreateTable("GAS_INTERF_CAT", "GPAO - Catégories arrêts", BoUTBTableType.bott_NoObject);
            CreateTable("GAS_MACHINE", "GPAO - Machines", BoUTBTableType.bott_NoObject);
            CreateTable("GAS_SP_INTERF", "GPAO - Interférences prod", BoUTBTableType.bott_NoObjectAutoIncrement);
            CreateTable("GAS_SP_SIROP_MP", "GPAO - MP Siroperie", BoUTBTableType.bott_NoObjectAutoIncrement);

            // 2. Champs UDT @GAS_LIGNE_PROD (RG-SP-19)
            CreateField("@GAS_LIGNE_PROD", "UNIT_TYPE", "Unité de production", BoFieldTypes.db_Alpha, 20);
            CreateField("@GAS_LIGNE_PROD", "CAD_NOM", "Cadence nominale", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("@GAS_LIGNE_PROD", "MOULES_NOM", "Nb moules nominal", BoFieldTypes.db_Numeric, 10);
            CreateField("@GAS_LIGNE_PROD", "VANNES_NOM", "Nb vannes nominal", BoFieldTypes.db_Numeric, 10);
            CreateField("@GAS_LIGNE_PROD", "BTLE_PACK", "Nb bouteilles par pack", BoFieldTypes.db_Numeric, 10);
            CreateField("@GAS_LIGNE_PROD", "PACK_PAL", "Nb packs par palette", BoFieldTypes.db_Numeric, 10);

            // 3. Champs UDT @GAS_LIGNE_OP (Table Ligne OP - RG-SP-09)
            CreateField("@GAS_LIGNE_OP", "LIGNE", "Code Ligne", BoFieldTypes.db_Alpha, 30);
            CreateField("@GAS_LIGNE_OP", "QUART", "Quart (1=M, 2=AM, 3=N)", BoFieldTypes.db_Numeric, 2);
            CreateField("@GAS_LIGNE_OP", "HEURE_DEB", "Heure début (HH:mm)", BoFieldTypes.db_Alpha, 5);
            CreateField("@GAS_LIGNE_OP", "HEURE_FIN", "Heure fin (HH:mm)", BoFieldTypes.db_Alpha, 5);

            // 4. Champs UDT @GAS_SP_INTERF (Tableau multi-lignes RG-SP-17)
            CreateField("@GAS_SP_INTERF", "OIGN_ENTRY", "DocEntry Entrée stock", BoFieldTypes.db_Numeric, 11);
            CreateField("@GAS_SP_INTERF", "LINE_NUM", "N° Ligne", BoFieldTypes.db_Numeric, 5);
            CreateField("@GAS_SP_INTERF", "MACHINE", "Machine", BoFieldTypes.db_Alpha, 50);
            CreateField("@GAS_SP_INTERF", "HEURE_DEB", "Début (HH:mm)", BoFieldTypes.db_Alpha, 5);
            CreateField("@GAS_SP_INTERF", "HEURE_FIN", "Fin (HH:mm)", BoFieldTypes.db_Alpha, 5);
            CreateField("@GAS_SP_INTERF", "CATEGORIE", "Catégorie interférence", BoFieldTypes.db_Alpha, 25);
            CreateField("@GAS_SP_INTERF", "LIBELLE", "Libellé de l'interférence", BoFieldTypes.db_Alpha, 254);
            CreateField("@GAS_SP_INTERF", "DUREE_MIN", "Durée (Min)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("@GAS_SP_INTERF", "NUM_GMAO", "N° d'appel GMAO", BoFieldTypes.db_Alpha, 30);

            // 5. Champs sur OITM (Articles - RG-SP-19)
            CreateField("OITM", "GAS_BTLE_PK", "Bouteilles par pack", BoFieldTypes.db_Numeric, 10);
            CreateField("OITM", "GAS_PK_PAL", "Packs par palette", BoFieldTypes.db_Numeric, 10);
            CreateField("OITM", "GAS_FORMAT", "Format (ex: 30 CL)", BoFieldTypes.db_Alpha, 30);
            CreateField("OITM", "GAS_PARFUM", "Parfum", BoFieldTypes.db_Alpha, 50);
            CreateField("OITM", "GAS_CONT_ML", "Contenu net (ml)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OITM", "GAS_GRAMMAGE", "Grammage préforme (g)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OITM", "GAS_TYPE_COMP", "Type comp (PREF/BOUCHON)", BoFieldTypes.db_Alpha, 20);
            CreateField("OITM", "GAS_BRIX_MIN", "Brix min tolérance", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OITM", "GAS_BRIX_MAX", "Brix max tolérance", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);

            // 6. Champs sur OWOR (Ordre de production - Slide 6 & 7)
            CreateField("OWOR", "GAS_LIGNE", "Ligne de production", BoFieldTypes.db_Alpha, 30);
            CreateField("OWOR", "GAS_H_OUV", "Heure d'ouverture (HH:mm)", BoFieldTypes.db_Alpha, 5);
            CreateField("OWOR", "GAS_H_FIN", "Heure de fin (HH:mm)", BoFieldTypes.db_Alpha, 5);
            CreateField("OWOR", "GAS_QUART", "Quart (1=M, 2=AM, 3=N)", BoFieldTypes.db_Numeric, 2);

            // 7. Champs sur OIGN (Entrée en stock des produits fabriqués — Socle commun + Unités + TRS/TRG)
            CreateOignFields();
        }

        private void CreateOignFields()
        {
            // Socle commun (RG-SP-01..09)
            CreateField("OIGN", "GAS_EQUIPE", "Équipe", BoFieldTypes.db_Alpha, 30);
            CreateField("OIGN", "GAS_CHEF_EQ", "Code Chef Équipe", BoFieldTypes.db_Alpha, 20);
            CreateField("OIGN", "GAS_NOM_CHEF", "Nom Chef Équipe", BoFieldTypes.db_Alpha, 100);
            CreateField("OIGN", "GAS_QUART", "Quart", BoFieldTypes.db_Numeric, 2);
            CreateField("OIGN", "GAS_DATE_DEB", "Date Début Quart", BoFieldTypes.db_Date, 0);
            CreateField("OIGN", "GAS_HEURE_DEB", "Heure Début Quart", BoFieldTypes.db_Alpha, 5);
            CreateField("OIGN", "GAS_DATE_FIN", "Date Fin Quart", BoFieldTypes.db_Date, 0);
            CreateField("OIGN", "GAS_HEURE_FIN", "Heure Fin Quart", BoFieldTypes.db_Alpha, 5);
            CreateField("OIGN", "GAS_CADENCE_OP", "Cadence Opératoire", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_NB_MOULES", "Nb Moule Fonctionnel", BoFieldTypes.db_Numeric, 10);
            CreateField("OIGN", "GAS_NB_VANNES", "Nb Vanne Fonctionnelle", BoFieldTypes.db_Numeric, 10);
            CreateField("OIGN", "GAS_PREF_CHARG", "Préforme chargée", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_PREF_SOUF", "Préforme soufflée", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_PREF_CONSO", "Préforme conso. compteur", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_BTLE_SOUT", "Bouteille soutirée", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_BLOCAGE_PK", "Blocage Produit (Pack)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_TOT_CONF_PK", "Total Conforme BDL (Pack)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_ECART_PK", "Écart conditionnement (Pk)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);

            // CO2 (RG-SP-12/13)
            CreateField("OIGN", "GAS_CO2_QTE_DEB", "CO2 Qté début production", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_CO2_QTE_FIN", "CO2 Qté fin production", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_CO2_QTE_PRD", "CO2 Qté produite", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_CO2_QTE_STK", "CO2 Qté stockée", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_CO2_CYCLE", "CO2 Cycle de production", BoFieldTypes.db_Alpha, 50);

            // Plasturgie (RG-SP-13/14)
            CreateField("OIGN", "GAS_PL_TYPE", "Plasturgie Type (Bouch/Pref)", BoFieldTypes.db_Alpha, 20);
            CreateField("OIGN", "GAS_PL_COULEUR", "Plasturgie Couleur", BoFieldTypes.db_Alpha, 30);
            CreateField("OIGN", "GAS_PL_GRAMMAGE", "Plasturgie Grammage", BoFieldTypes.db_Alpha, 20);
            CreateField("OIGN", "GAS_PL_LOT_MAT", "Plasturgie N° lot matière", BoFieldTypes.db_Alpha, 50);
            CreateField("OIGN", "GAS_PL_STOCKAGE", "Plasturgie Stockage", BoFieldTypes.db_Alpha, 20);
            CreateField("OIGN", "GAS_PL_QTE_UNIT", "Plasturgie Qté par unité", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_PL_NUM_DEB", "Plasturgie N° 1ère unité", BoFieldTypes.db_Numeric, 11);
            CreateField("OIGN", "GAS_PL_NUM_FIN", "Plasturgie N° dernière unité", BoFieldTypes.db_Numeric, 11);
            CreateField("OIGN", "GAS_PL_NB_UNIT", "Plasturgie Nb unités", BoFieldTypes.db_Numeric, 11);
            CreateField("OIGN", "GAS_PL_QTE_PRD", "Plasturgie Qté produite", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_PL_QTE_FIN", "Plasturgie Qté fin prod", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_PL_CADENCE", "Plasturgie Cadence opératoire", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_PL_CPT_DEB", "Plasturgie Compteur début", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_PL_CPT_FIN", "Plasturgie Compteur fin", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_PL_PURGE_KG", "Plasturgie Purge matière (Kg)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_PL_DECHET_KG", "Plasturgie Déchet (Kg)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_PL_TRIE_KG", "Plasturgie Produit trié (Kg)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_PL_SILO_KG", "Plasturgie Qté silo (Kg)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);

            // BG — Boissons Gazeuses (RG-SP-15)
            CreateField("OIGN", "GAS_BG_CODE_PRD", "BG Code Production", BoFieldTypes.db_Alpha, 30);
            CreateField("OIGN", "GAS_BG_LOT", "BG N° de Lot", BoFieldTypes.db_Alpha, 30);
            CreateField("OIGN", "GAS_BG_PALETTES", "BG Total Palette", BoFieldTypes.db_Numeric, 10);
            CreateField("OIGN", "GAS_BG_VRAC", "BG Pack vrac", BoFieldTypes.db_Numeric, 10);
            CreateField("OIGN", "GAS_BG_LABO", "BG Échantillon Labo (Btle)", BoFieldTypes.db_Numeric, 10);
            CreateField("OIGN", "GAS_BG_REBUT", "BG Rebut production (Btle)", BoFieldTypes.db_Numeric, 10);
            CreateField("OIGN", "GAS_BG_TOT_PK", "BG Total Pack", BoFieldTypes.db_Numeric, 11);

            // Siroperie (RG-SP-16)
            CreateField("OIGN", "GAS_SI_CUVE", "Siroperie N° de cuve", BoFieldTypes.db_Alpha, 20);
            CreateField("OIGN", "GAS_SI_LOT", "Siroperie N° de lot sirop", BoFieldTypes.db_Alpha, 30);
            CreateField("OIGN", "GAS_SI_TYPE", "Siroperie Type sirop", BoFieldTypes.db_Alpha, 20);
            CreateField("OIGN", "GAS_SI_TECH", "Siroperie Technicien", BoFieldTypes.db_Alpha, 60);
            CreateField("OIGN", "GAS_SI_BRIX_S", "Siroperie Brix sirop simple", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_BRIX_F", "Siroperie Brix sirop fini", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_PH", "Siroperie pH sirop fini", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_DENSITE", "Siroperie Densité (kg/L)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_VOL_FIN", "Sirop Volume fini (L)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_VOL_TR", "Sirop Volume transféré (L)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);

            // Indicateurs TRS / TRG / Temps (RG-SP-18)
            CreateField("OIGN", "GAS_TPS_OUV", "Temps d'ouverture TO (Min)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_TPS_ARR", "Temps d'arrêt total (Min)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_TPS_UTILE", "Temps utile (Min)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_PERTE_VIT", "Perte opératoire (Min)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_TRS", "TRS (%)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Percentage);
            CreateField("OIGN", "GAS_TRG", "TRG (%)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Percentage);
            CreateField("OIGN", "GAS_DEBIT_BON", "Débit bon global (u/h)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
        }

        private void CreateTable(string tableName, string description, BoUTBTableType tableType)
        {
            var tableMd = (UserTablesMD)_company.GetBusinessObject(BoObjectTypes.oUserTables);
            try
            {
                if (tableMd.GetByKey(tableName)) return;

                tableMd.TableName = tableName;
                tableMd.TableDescription = Truncate(description, 30);
                tableMd.TableType = tableType;

                int ret = tableMd.Add();
                if (ret != 0)
                {
                    _company.GetLastError(out int code, out string msg);
                    throw new InvalidOperationException($"Erreur création table @{tableName} ({code}) : {msg}");
                }
            }
            finally
            {
                Marshal.ReleaseComObject(tableMd);
                tableMd = null;
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        private void CreateField(
            string tableName,
            string fieldName,
            string description,
            BoFieldTypes fieldType,
            int editSize,
            BoFldSubTypes subType = BoFldSubTypes.st_None)
        {
            if (FieldExists(tableName, fieldName)) return;

            var fieldMd = (UserFieldsMD)_company.GetBusinessObject(BoObjectTypes.oUserFields);
            try
            {
                fieldMd.TableName = tableName;
                fieldMd.Name = fieldName;
                fieldMd.Description = Truncate(description, 30);
                fieldMd.Type = fieldType;
                fieldMd.SubType = subType;
                if (editSize > 0) fieldMd.EditSize = editSize;

                int ret = fieldMd.Add();
                if (ret != 0)
                {
                    _company.GetLastError(out int code, out string msg);
                    throw new InvalidOperationException($"Erreur création champ {tableName}.U_{fieldName} ({code}) : {msg}");
                }
            }
            finally
            {
                Marshal.ReleaseComObject(fieldMd);
                fieldMd = null;
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        private bool FieldExists(string tableName, string fieldName)
        {
            var rs = (Recordset)_company.GetBusinessObject(BoObjectTypes.BoRecordset);
            try
            {
                string sql = $@"SELECT COUNT(*) AS ""Cnt"" FROM ""CUFD"" WHERE ""TableID"" = '{tableName}' AND ""AliasID"" = '{fieldName}'";
                rs.DoQuery(sql);
                return Convert.ToInt32(rs.Fields.Item(0).Value) > 0;
            }
            finally
            {
                Marshal.ReleaseComObject(rs);
                rs = null;
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        private static string Truncate(string value, int maxLength)
        {
            if (string.IsNullOrEmpty(value)) return string.Empty;
            return value.Length <= maxLength ? value : value.Substring(0, maxLength);
        }
    }
}
