using System.Collections.Generic;
using Gaselia.Gpao.Core.Models;

namespace Gaselia.Gpao.Core.Services
{
    /// <summary>
    /// Gère l'affichage conditionnel des onglets, des champs obligatoires et des quarts autorisés
    /// selon l'unité de production (RG-SP-10, RG-SP-11, Slide 7).
    /// </summary>
    public class TabVisibilityService
    {
        public TabVisibilityConfig ResolveForUnit(ProductionUnitType unitType)
        {
            if (unitType == ProductionUnitType.Aucune)
            {
                return new TabVisibilityConfig
                {
                    UnitType = ProductionUnitType.Aucune,
                    ShowCommonTab = false,
                    ShowCo2Tab = false,
                    ShowPlasturgieTab = false,
                    ShowBgTab = false,
                    ShowSiroperieTab = false,
                    ShowConditionnementTab = false,
                    EnableBottlingFlowControls = false,
                    AllowedShifts = GetAllowedShifts(unitType)
                };
            }

            var config = new TabVisibilityConfig
            {
                UnitType = unitType,
                ShowCommonTab = false,
                ShowCo2Tab = unitType == ProductionUnitType.Co2,
                ShowPlasturgieTab = unitType == ProductionUnitType.Plasturgie,
                ShowBgTab = unitType == ProductionUnitType.Bg,
                ShowSiroperieTab = unitType == ProductionUnitType.Siroperie,
                ShowConditionnementTab = false,
                EnableBottlingFlowControls = unitType == ProductionUnitType.Conditionnement || unitType == ProductionUnitType.Bg,
                AllowedShifts = GetAllowedShifts(unitType)
            };

            // Champs communs toujours obligatoires (socle commun)
            config.RequiredFieldIds.Add("U_GAS_EQUIPE");
            config.RequiredFieldIds.Add("U_GAS_CHEF_EQ");
            config.RequiredFieldIds.Add("U_GAS_QUART");

            switch (unitType)
            {
                case ProductionUnitType.Conditionnement:
                    AddBottlingFlowRequiredFields(config.RequiredFieldIds);
                    break;

                case ProductionUnitType.Bg:
                    AddBottlingFlowRequiredFields(config.RequiredFieldIds);
                    config.RequiredFieldIds.Add("U_GAS_BG_CODE_PROD");
                    config.RequiredFieldIds.Add("U_GAS_BG_LOT");
                    config.RequiredFieldIds.Add("U_GAS_BG_CADENCE");
                    config.RequiredFieldIds.Add("U_GAS_BG_VANNES");
                    config.RequiredFieldIds.Add("U_GAS_BG_MOULES");
                    config.RequiredFieldIds.Add("U_GAS_BG_PALETTES");
                    config.RequiredFieldIds.Add("U_GAS_BG_PREF_CONSO");
                    break;

                case ProductionUnitType.Co2:
                    config.RequiredFieldIds.Add("U_GAS_CO2_QTE_DEB");
                    config.RequiredFieldIds.Add("U_GAS_CO2_QTE_FIN");
                    break;

                case ProductionUnitType.Plasturgie:
                    config.RequiredFieldIds.Add("U_GAS_PL_TYPE");
                    config.RequiredFieldIds.Add("U_GAS_PL_COULEUR");
                    config.RequiredFieldIds.Add("U_GAS_PL_GRAMMAGE");
                    config.RequiredFieldIds.Add("U_GAS_PL_LOT_MAT");
                    config.RequiredFieldIds.Add("U_GAS_PL_STOCKAGE");
                    config.RequiredFieldIds.Add("U_GAS_PL_QTE_UNIT");
                    config.RequiredFieldIds.Add("U_GAS_PL_NUM_DEB");
                    config.RequiredFieldIds.Add("U_GAS_PL_NUM_FIN");
                    config.RequiredFieldIds.Add("U_GAS_PL_CADENCE");
                    config.RequiredFieldIds.Add("U_GAS_PL_CPT_DEB");
                    config.RequiredFieldIds.Add("U_GAS_PL_CPT_FIN");
                    config.RequiredFieldIds.Add("U_GAS_PL_PURGE_KG");
                    config.RequiredFieldIds.Add("U_GAS_PL_DECHET_KG");
                    config.RequiredFieldIds.Add("U_GAS_PL_TRIE_KG");
                    config.RequiredFieldIds.Add("U_GAS_PL_SILO_KG");
                    break;

                case ProductionUnitType.Siroperie:
                    config.RequiredFieldIds.Add("U_GAS_SI_CUVE");
                    config.RequiredFieldIds.Add("U_GAS_SI_LOT");
                    config.RequiredFieldIds.Add("U_GAS_SI_TYPE");
                    config.RequiredFieldIds.Add("U_GAS_SI_BRIX_S");
                    config.RequiredFieldIds.Add("U_GAS_SI_BRIX_F");
                    config.RequiredFieldIds.Add("U_GAS_SI_PH");
                    config.RequiredFieldIds.Add("U_GAS_SI_TEMP_DIS");
                    config.RequiredFieldIds.Add("U_GAS_SI_TPS_DIS");
                    config.RequiredFieldIds.Add("U_GAS_SI_VOL_FIN");
                    config.RequiredFieldIds.Add("U_GAS_SI_VOL_TR");
                    break;
            }

            return config;
        }

        /// <summary>
        /// Quarts autorisés par type de production (Slide 7) :
        /// CO2 = 2 quarts (Matin, Nuit) ; Siroperie / Plasturgie / BG / Conditionnement = 3 quarts.
        /// </summary>
        public List<ShiftType> GetAllowedShifts(ProductionUnitType unitType)
        {
            if (unitType == ProductionUnitType.Co2)
            {
                return new List<ShiftType> { ShiftType.Matin, ShiftType.Nuit };
            }

            return new List<ShiftType> { ShiftType.Matin, ShiftType.ApresMidi, ShiftType.Nuit };
        }

        /// <summary>
        /// Libellé dynamique des champs N° 1er / N° dernier / Nombre selon le stockage Plasturgie (RG-SP-13).
        /// </summary>
        public (string FirstLabel, string LastLabel, string CountLabel) GetPlasturgieStorageLabels(StorageType? storageType)
        {
            switch (storageType)
            {
                case StorageType.Carton:
                    return ("N° 1er carton", "N° dernier carton", "Nombre de cartons");
                case StorageType.Caisse:
                    return ("N° 1ère caisse", "N° dernière caisse", "Nombre de caisses");
                case StorageType.BigBag:
                    return ("N° 1er big bag", "N° dernier big bag", "Nombre de big bags");
                default:
                    return ("N° 1er carton / caisse / big bag", "N° dernier carton / caisse / big bag", "Nombre de cartons / caisses / big bag");
            }
        }

        private static void AddBottlingFlowRequiredFields(HashSet<string> fields)
        {
            fields.Add("U_GAS_CADENCE_OP");
            fields.Add("U_GAS_NB_MOULES");
            fields.Add("U_GAS_NB_VANNES");
            fields.Add("U_GAS_PREF_CHARG");
            fields.Add("U_GAS_PREF_SOUF");
            fields.Add("U_GAS_PREF_CONSO");
            fields.Add("U_GAS_BTLE_SOUT");
            // Exception RG-SP-06 : U_GAS_BLOCAGE_PK n'est PAS obligatoire et accepte 0.
        }
    }
}
