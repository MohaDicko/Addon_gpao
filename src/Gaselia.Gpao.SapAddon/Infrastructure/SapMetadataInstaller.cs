using System;
using System.Collections.Generic;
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
        private HashSet<string> _existingTables;
        private HashSet<string> _existingFields;
        private Action<string> _onProgress;

        public SapMetadataInstaller(Company company)
        {
            _company = company ?? throw new ArgumentNullException(nameof(company));
        }

        public void EnsureSchemaExists(Action<string> onProgress = null)
        {
            _onProgress = onProgress;
            _onProgress?.Invoke("GPAO : vérification du schéma UDT/UDF...");
            LoadExistingMetadata();
            // 1. Tables utilisateurs (UDT)
            CreateTable("GAS_PARAM", "GPAO - Paramètres & Seuils", BoUTBTableType.bott_NoObject);
            CreateTable("GAS_LIGNE_PROD", "GPAO - Lignes de production", BoUTBTableType.bott_NoObject);
            CreateTable("GAS_LIGNE_OP", "GPAO - Horaires quarts (Ligne OP)", BoUTBTableType.bott_NoObjectAutoIncrement);
            CreateTable("GAS_INTERF_CAT", "GPAO - Catégories interférences", BoUTBTableType.bott_NoObject);
            CreateTable("GAS_MACHINE", "GPAO - Référentiel machines", BoUTBTableType.bott_NoObject);
            CreateTable("GAS_SP_INTERF", "GPAO - Interférences production", BoUTBTableType.bott_NoObjectAutoIncrement);
            CreateTable("GAS_SP_SIROP_MP", "GPAO - MP Siroperie traçabilité", BoUTBTableType.bott_NoObjectAutoIncrement);

            // 1b. Champs UDT @GAS_PARAM (Paramétrage des blocages, seuils et tolérances — V3 Chap. 2.1)
            CreateField("@GAS_PARAM", "VALEUR", "Valeur paramètre", BoFieldTypes.db_Alpha, 50);
            CreateField("@GAS_PARAM", "COMMENT", "Description / règle", BoFieldTypes.db_Alpha, 200);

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

            // 4b. Champs UDT @GAS_SP_SIROP_MP (Matières premières Siroperie - Slide 5)
            CreateField("@GAS_SP_SIROP_MP", "OIGN_ENTRY", "DocEntry Entrée stock", BoFieldTypes.db_Numeric, 11);
            CreateField("@GAS_SP_SIROP_MP", "LINE_NUM", "N° Ligne", BoFieldTypes.db_Numeric, 5);
            CreateField("@GAS_SP_SIROP_MP", "ITEM_CODE", "Code Article MP", BoFieldTypes.db_Alpha, 50);
            CreateField("@GAS_SP_SIROP_MP", "ITEM_NAME", "Désignation MP", BoFieldTypes.db_Alpha, 100);
            CreateField("@GAS_SP_SIROP_MP", "PLANNED_QTY", "Qté nomenclature", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("@GAS_SP_SIROP_MP", "ACTUAL_QTY", "Qté réelle consommée", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("@GAS_SP_SIROP_MP", "UOM", "Unité", BoFieldTypes.db_Alpha, 20);
            CreateField("@GAS_SP_SIROP_MP", "LOT_REF", "Référence lot MP", BoFieldTypes.db_Alpha, 50);
            CreateField("@GAS_SP_SIROP_MP", "EXP_DATE", "Date péremption", BoFieldTypes.db_Date, 0);

            // 5. Champs sur OITM (Articles - RG-SP-19)
            CreateField("OITM", "GAS_BTLE_PK", "Bouteilles par pack", BoFieldTypes.db_Numeric, 10);
            CreateField("OITM", "GAS_PK_PAL", "Packs par palette", BoFieldTypes.db_Numeric, 10);
            CreateField("OITM", "GAS_FORMAT", "Format (ex: 30 CL)", BoFieldTypes.db_Alpha, 30);
            CreateField("OITM", "GAS_PARFUM", "Parfum", BoFieldTypes.db_Alpha, 50);
            CreateField("OITM", "GAS_CONT_ML", "Contenu net (ml)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OITM", "GAS_GRAMMAGE", "Grammage préforme (g)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OITM", "GAS_TYPE_COMP", "Type composant (PREFORME/BOUCHON)", BoFieldTypes.db_Alpha, 20);
            CreateField("OITM", "GAS_BRIX_MIN", "Brix min tolérance", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OITM", "GAS_BRIX_MAX", "Brix max tolérance", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);

            // 6. Champs sur OWOR (Ordre de production - Slide 6 & 7)
            CreateField("OWOR", "GAS_LIGNE", "Ligne de production", BoFieldTypes.db_Alpha, 30);
            CreateField("OWOR", "GAS_H_OUV", "Heure d'ouverture (HH:mm)", BoFieldTypes.db_Alpha, 5);
            CreateField("OWOR", "GAS_H_FIN", "Heure de fin (HH:mm)", BoFieldTypes.db_Alpha, 5);
            CreateField("OWOR", "GAS_QUART", "Quart (1=Matin, 2=AM, 3=Nuit)", BoFieldTypes.db_Numeric, 2);

            // 7. Champs sur OIGN (Entrée en stock des produits fabriqués — Socle commun + Unités + TRS/TRG)
            _onProgress?.Invoke("GPAO : vérification/création des champs OIGN...");
            CreateOignFields();
            SeedDefaultParameters();
            SeedDefaultShiftSchedules();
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
            CreateField("OIGN", "GAS_TOT_CONF_PK", "Total Conforme Bout de Ligne (Pack)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_ECART_PK", "Écart de conditionnement (Pack)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);

            // CO2 (RG-SP-12/13)
            CreateField("OIGN", "GAS_CO2_QTE_DEB", "CO2 Qté début production", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_CO2_QTE_FIN", "CO2 Qté fin production", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_CO2_QTE_PRD", "CO2 Qté produite", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_CO2_QTE_STK", "CO2 Qté stockée", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_CO2_ECART", "CO2 Écart (Perte CO2)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_CO2_CYCLE", "CO2 Cycle de production", BoFieldTypes.db_Alpha, 50);

            // Plasturgie (RG-SP-13/14)
            CreateField("OIGN", "GAS_PL_TYPE", "Plasturgie Type (Bouchon/Préforme)", BoFieldTypes.db_Alpha, 20);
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

            // BG — Boissons Gazeuses (RG-SP-15 / Slide 4)
            CreateField("OIGN", "GAS_BG_LIGNE", "BG Ligne", BoFieldTypes.db_Alpha, 30);
            CreateField("OIGN", "GAS_BG_JOUR", "BG Jour", BoFieldTypes.db_Alpha, 20);
            CreateField("OIGN", "GAS_BG_CODE_PRD", "BG Code Production", BoFieldTypes.db_Alpha, 30);
            CreateField("OIGN", "GAS_BG_PRODUIT", "BG Produit", BoFieldTypes.db_Alpha, 100);
            CreateField("OIGN", "GAS_BG_FORMAT", "BG Format", BoFieldTypes.db_Alpha, 30);
            CreateField("OIGN", "GAS_BG_PREF_TYP", "BG Type de préforme", BoFieldTypes.db_Alpha, 50);
            CreateField("OIGN", "GAS_BG_BOUC_TYP", "BG Type de bouchon", BoFieldTypes.db_Alpha, 50);
            CreateField("OIGN", "GAS_BG_LOT", "BG N° de Lot", BoFieldTypes.db_Alpha, 30);
            CreateField("OIGN", "GAS_BG_CADENCE", "BG Cadence (btle/h)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_BG_VANNES", "BG Nombre de vannes", BoFieldTypes.db_Numeric, 10);
            CreateField("OIGN", "GAS_BG_MOULES", "BG Nombre de moules", BoFieldTypes.db_Numeric, 10);
            CreateField("OIGN", "GAS_BG_CONT_ML", "BG Contenu net (ml)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_BG_PALETTES", "BG Total Palette", BoFieldTypes.db_Numeric, 10);
            CreateField("OIGN", "GAS_BG_VRAC", "BG Pack vrac", BoFieldTypes.db_Numeric, 10);
            CreateField("OIGN", "GAS_BG_LABO", "BG Échantillon Labo (Btle)", BoFieldTypes.db_Numeric, 10);
            CreateField("OIGN", "GAS_BG_REBUT", "BG Rebut production (Btle)", BoFieldTypes.db_Numeric, 10);
            CreateField("OIGN", "GAS_BG_TOT_PK", "BG Total Pack", BoFieldTypes.db_Numeric, 11);
            CreateField("OIGN", "GAS_BG_PREF_CONSO", "BG Préforme consommée (u)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_BG_BOUC_CONSO", "BG Bouchon consommé (u)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_BG_ETIQ_CONSO", "BG Étiquette consommée (u)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_BG_BOIS_L", "BG Boisson soutirée (L)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_BG_CO2_KG", "BG CO2 consommé (Kg)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_BG_FILM_RET", "BG Film rétractable (Kg)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_BG_FILM_ETI", "BG Film étirable (Kg)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_BG_COLLE_U", "BG Colle consommée (u)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_BG_DEC_PREF", "BG Déchet Préformes (Kg)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_BG_DEC_BVID", "BG Déchet Bouteilles vides (Kg)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_BG_DEC_BOUC", "BG Déchet Bouchons (Kg)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);

            // Siroperie (RG-SP-16 / Slide 5)
            CreateField("OIGN", "GAS_SI_CUVE", "Siroperie N° de cuve", BoFieldTypes.db_Alpha, 20);
            CreateField("OIGN", "GAS_SI_LOT", "Siroperie N° de lot sirop", BoFieldTypes.db_Alpha, 30);
            CreateField("OIGN", "GAS_SI_PRODUIT", "Siroperie Produit", BoFieldTypes.db_Alpha, 100);
            CreateField("OIGN", "GAS_SI_TYPE", "Siroperie Type sirop", BoFieldTypes.db_Alpha, 20);
            CreateField("OIGN", "GAS_SI_EQUIPE", "Siroperie Équipe fabrication", BoFieldTypes.db_Alpha, 30);
            CreateField("OIGN", "GAS_SI_QUART", "Siroperie Quart fabrication", BoFieldTypes.db_Numeric, 2);
            CreateField("OIGN", "GAS_SI_TECH", "Siroperie Technicien", BoFieldTypes.db_Alpha, 60);
            CreateField("OIGN", "GAS_SI_NB_UNIT", "Siroperie Nb cuves fabriquées", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_VOL_FAB", "Siroperie Volume fabriqué (L)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_H_FAB_D", "Siroperie Début fabrication", BoFieldTypes.db_Alpha, 5);
            CreateField("OIGN", "GAS_SI_H_FAB_F", "Siroperie Fin fabrication", BoFieldTypes.db_Alpha, 5);
            CreateField("OIGN", "GAS_SI_H_PAS_D", "Siroperie Début pasteurisation", BoFieldTypes.db_Alpha, 5);
            CreateField("OIGN", "GAS_SI_H_PAS_F", "Siroperie Fin pasteurisation", BoFieldTypes.db_Alpha, 5);
            CreateField("OIGN", "GAS_SI_H_MEL_D", "Siroperie Début mélange", BoFieldTypes.db_Alpha, 5);
            CreateField("OIGN", "GAS_SI_H_MEL_F", "Siroperie Fin mélange", BoFieldTypes.db_Alpha, 5);
            CreateField("OIGN", "GAS_SI_SUCRE", "Siroperie Sucre consommé (Kg)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_EAU_TR", "Siroperie Eau traitée (L)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_CONC", "Siroperie Concentré/Arôme (Kg)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_ACID", "Siroperie Acidifiant (Kg)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_CONS", "Siroperie Conservateur (Kg)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_COLOR", "Siroperie Colorant (Kg)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_BRIX_S", "Siroperie Brix sirop simple", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_BRIX_F", "Siroperie Brix sirop fini", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_PH", "Siroperie pH sirop fini", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_TEMP_DIS", "Siroperie Temp. dissolution (°C)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_TPS_DIS", "Siroperie Temps dissolution (Min)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_DENSITE", "Siroperie Densité (kg/L)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_VOL_SIMP", "Siroperie Volume sirop simple (L)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_VOL_DIL", "Siroperie Eau dilution (L)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_VOL_FIN", "Siroperie Volume fini (L)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_VOL_TR", "Siroperie Volume transféré (L)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_VOL_RES", "Siroperie Volume résiduel cuve (L)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_SI_PERTES", "Siroperie Pertes et purges (L)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);

            // Indicateurs TRS / TRG / Temps (RG-SP-18)
            CreateField("OIGN", "GAS_TPS_OUV", "Temps d'ouverture TO (Min)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_TPS_NREQ", "Temps non requis (Min)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_TPS_MANQ", "Dont manque matière (Min)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_TPS_REQ", "Temps requis (Min)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_PERTE_DISP", "Perte de disponibilité (Min)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_TPS_MARCHE", "Temps de marche (Min)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_TPS_NET", "Temps net (Min)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_TPS_ARR", "Temps d'arrêt total (Min)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_TPS_UTILE", "Temps utile (Min)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_PERTE_VIT", "Perte opératoire / vitesse (Min)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_PERTE_QUAL", "Perte qualité (Min)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_QTE_PROD", "Quantité produite (u)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_QTE_BONNE", "Quantité bonne (u)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
            CreateField("OIGN", "GAS_TX_DISP", "Taux de disponibilité (%)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Percentage);
            CreateField("OIGN", "GAS_TX_PERF", "Taux de performance (%)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Percentage);
            CreateField("OIGN", "GAS_TX_QUAL", "Taux de qualité (%)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Percentage);
            CreateField("OIGN", "GAS_TRS", "TRS (%)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Percentage);
            CreateField("OIGN", "GAS_TRG", "TRG (%)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Percentage);
            CreateField("OIGN", "GAS_DEBIT_BON", "Débit bon global (u/h)", BoFieldTypes.db_Float, 0, BoFldSubTypes.st_Quantity);
        }

        private void LoadExistingMetadata()
        {
            var sw = System.Diagnostics.Stopwatch.StartNew();
            _existingTables = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            _existingFields = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            var rs = (Recordset)_company.GetBusinessObject(BoObjectTypes.BoRecordset);
            try
            {
                rs.DoQuery(@"SELECT ""TableName"" FROM ""OUTB"" WHERE ""TableName"" LIKE 'GAS_%'");
                while (!rs.EoF)
                {
                    string tbl = Convert.ToString(rs.Fields.Item(0).Value)?.Trim();
                    if (!string.IsNullOrEmpty(tbl)) _existingTables.Add(tbl);
                    rs.MoveNext();
                }

                rs.DoQuery(@"SELECT ""TableID"", ""AliasID"" FROM ""CUFD"" WHERE ""TableID"" IN ('OIGN','OWOR','OITM','@GAS_PARAM','@GAS_LIGNE_PROD','@GAS_LIGNE_OP','@GAS_INTERF_CAT','@GAS_MACHINE','@GAS_SP_INTERF','@GAS_SP_SIROP_MP') AND (""AliasID"" LIKE 'GAS_%' OR ""TableID"" LIKE '@GAS_%')");
                while (!rs.EoF)
                {
                    string tid = Convert.ToString(rs.Fields.Item(0).Value)?.Trim();
                    string aid = Convert.ToString(rs.Fields.Item(1).Value)?.Trim();
                    if (!string.IsNullOrEmpty(tid) && !string.IsNullOrEmpty(aid))
                        _existingFields.Add($"{tid}.{aid}");
                    rs.MoveNext();
                }
                sw.Stop();
                GpaoDiagnostics.Log($"[SCHEMA] LoadExistingMetadata: tables={_existingTables.Count}, fields={_existingFields.Count} in {sw.ElapsedMilliseconds} ms");
            }
            finally
            {
                Marshal.ReleaseComObject(rs);
            }
        }

        private void CreateTable(string tableName, string description, BoUTBTableType tableType)
        {
            if (_existingTables != null && _existingTables.Contains(tableName)) return;

            var tableMd = (UserTablesMD)_company.GetBusinessObject(BoObjectTypes.oUserTables);
            try
            {
                if (tableMd.GetByKey(tableName))
                {
                    _existingTables?.Add(tableName);
                    return;
                }

                tableMd.TableName = tableName;
                tableMd.TableDescription = Truncate(description, 30);
                tableMd.TableType = tableType;

                int ret = tableMd.Add();
                if (ret != 0)
                {
                    _company.GetLastError(out int code, out string msg);
                    throw new InvalidOperationException($"Erreur création table @{tableName} ({code}) : {msg}");
                }

                _existingTables?.Add(tableName);
                _onProgress?.Invoke($"GPAO : table @{tableName} créée.");
            }
            finally
            {
                Marshal.ReleaseComObject(tableMd);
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

                _existingFields?.Add($"{tableName}.{fieldName}");
            }
            finally
            {
                Marshal.ReleaseComObject(fieldMd);
            }
        }

        private bool FieldExists(string tableName, string fieldName)
        {
            if (_existingFields != null)
            {
                return _existingFields.Contains($"{tableName}.{fieldName}");
            }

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
            }
        }

        private void SeedDefaultParameters()
        {
            var defaults = new (string Code, string Name, string Val, string Comment)[]
            {
                ("BG_BLOQ_CADENCE", "BG Blocage cadence", "OUI", "RG-BG-09 : OUI=bloquant si cadence opératoire > nominale, NON=alerte"),
                ("BG_BLOQ_MOULE_VANNE", "BG Blocage moules/vannes", "OUI", "RG-BG-10/11 : OUI=bloquant si moules ou vannes > nominal, NON=alerte"),
                ("BG_TOL_PREF_PCT", "BG Tolérance préformes %", "5", "RG-BG-12 : Tolérance % de perte au-dessus de Qté Contenu x nomenclature"),
                ("BG_BLOQ_PERTE_QUAL", "BG Packs bloqués perte qual", "NON", "RG-BG-63/67 : OUI=packs bloqués comptés en perte qualité"),
                ("BG_SEUIL_ECART_PK", "BG Seuil écart cond. (pk)", "50", "RG-BG-18 : Seuil alerte écart de conditionnement en packs"),
                ("BG_TOL_MP_PCT", "BG Tolérance MP %", "10", "RG-BG-43..46 : Tolérance % écart conso CO2, films, colle"),
                ("CO2_PERTE_QUAL", "CO2 Écart en perte qualité", "OUI", "RG-CO-31 : OUI=écart CO2 compté en perte qualité"),
                ("CO2_SEUIL_PERTE_KG", "CO2 Seuil perte (kg)", "10", "RG-CO-14 : Seuil alerte perte CO2 en kg"),
                ("LOT_PERIME_MODE", "Mode lot périmé", "ALERTE", "RG-SI-41/RG-PL-15 : ALERTE ou BLOCAGE"),
                ("SI_TOL_MP_PCT", "Siroperie Tolérance MP %", "10", "RG-SI-38 : Tolérance % conso matières premières")
            };

            var ut = _company.UserTables.Item("GAS_PARAM");
            try
            {
                foreach (var p in defaults)
                {
                    if (ut.GetByKey(p.Code)) continue;
                    ut.Code = p.Code;
                    ut.Name = Truncate(p.Name, 30);
                    ut.UserFields.Fields.Item("U_VALEUR").Value = p.Val;
                    ut.UserFields.Fields.Item("U_COMMENT").Value = p.Comment;
                    ut.Add();
                }
            }
            catch { }
            finally
            {
                Marshal.ReleaseComObject(ut);
            }
        }

        private void SeedDefaultShiftSchedules()
        {
            var rs = (Recordset)_company.GetBusinessObject(BoObjectTypes.BoRecordset);
            var linesToSeed = new List<(string Code, string Type)>();
            try
            {
                rs.DoQuery(@"SELECT COUNT(*) FROM ""@GAS_LIGNE_OP""");
                if (Convert.ToInt32(rs.Fields.Item(0).Value) > 0) return;

                rs.DoQuery(@"SELECT DISTINCT IFNULL(""U_CodeLigne"", '') AS ""Code"", MAX(IFNULL(""U_Type"", '')) AS ""Type"" FROM ""@LIGNE_OP3"" WHERE IFNULL(""U_CodeLigne"", '') <> '' GROUP BY ""U_CodeLigne""");
                while (!rs.EoF)
                {
                    string code = Convert.ToString(rs.Fields.Item(0).Value)?.Trim();
                    string type = Convert.ToString(rs.Fields.Item(1).Value)?.Trim();
                    if (!string.IsNullOrEmpty(code)) linesToSeed.Add((code, type));
                    rs.MoveNext();
                }
            }
            catch
            {
                return;
            }
            finally
            {
                Marshal.ReleaseComObject(rs);
            }

            if (linesToSeed.Count == 0) linesToSeed.Add(("*", "BG"));

            var ut = _company.UserTables.Item("GAS_LIGNE_OP");
            try
            {
                foreach (var (code, type) in linesToSeed)
                {
                    bool isCo2 = string.Equals(type, "CO2", StringComparison.OrdinalIgnoreCase);
                    if (isCo2)
                    {
                        AddShiftScheduleRow(ut, code, 1, "07:00", "19:00");
                        AddShiftScheduleRow(ut, code, 3, "19:00", "07:00");
                    }
                    else
                    {
                        AddShiftScheduleRow(ut, code, 1, "07:00", "15:00");
                        AddShiftScheduleRow(ut, code, 2, "15:00", "22:00");
                        AddShiftScheduleRow(ut, code, 3, "22:00", "07:00");
                    }
                }
            }
            catch { }
            finally
            {
                Marshal.ReleaseComObject(ut);
            }
        }

        private static void AddShiftScheduleRow(UserTable ut, string lineCode, int shift, string start, string end)
        {
            ut.UserFields.Fields.Item("U_LIGNE").Value = lineCode;
            ut.UserFields.Fields.Item("U_QUART").Value = shift;
            ut.UserFields.Fields.Item("U_HEURE_DEB").Value = start;
            ut.UserFields.Fields.Item("U_HEURE_FIN").Value = end;
            ut.Add();
        }

        private static string Truncate(string value, int maxLength)
        {
            if (string.IsNullOrEmpty(value)) return string.Empty;
            return value.Length <= maxLength ? value : value.Substring(0, maxLength);
        }
    }
}
