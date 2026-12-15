using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Xml;
using Gaselia.Gpao.Core.Models;
using Gaselia.Gpao.Core.Sap;
using Gaselia.Gpao.Core.Services;
using SAPbobsCOM;
using SAPbouiCOM;
using Application = SAPbouiCOM.Application;
using Company = SAPbobsCOM.Company;

namespace Gaselia.Gpao.SapAddon.Forms
{
    /// <summary>
    /// Gestionnaire UI API de l'écran « Entrée en stock des produits fabriqués » (FormTypeEx = 65214 / OIGN).
    /// Met en place l'ensemble des onglets, sections, champs et tableaux conformes aux maquettes V3.
    /// </summary>
    public class ReceiptFromProductionFormHandler
    {
        public const string FormTypeEx = "65214";

        // Panes dédiés par onglet (RG-SP-10)
        private const int PaneSuiviProd = 20;
        private const int PaneCo2 = 21;
        private const int PanePlasturgie = 22;
        private const int PaneBg = 23;
        private const int PaneConditionnement = 24;
        private const int PaneSiroperie = 25;

        private const int RowStep = 17;
        private const int SectionGap = 4;

        private readonly Application _sboApp;
        private readonly Company _sboCompany;
        private readonly HanaProductionRepository _repository;
        private readonly TabVisibilityService _visibilityService;
        private readonly ProductionCalculationService _calculationService;
        private readonly ProductionValidationService _validationService;
        private readonly bool _uiOnlyMode;

        public ReceiptFromProductionFormHandler(
            Application sboApp,
            Company sboCompany,
            HanaProductionRepository repository,
            TabVisibilityService visibilityService,
            ProductionCalculationService calculationService,
            ProductionValidationService validationService,
            bool uiOnlyMode = false)
        {
            _sboApp = sboApp;
            _sboCompany = sboCompany;
            _repository = repository;
            _visibilityService = visibilityService;
            _calculationService = calculationService;
            _validationService = validationService;
            _uiOnlyMode = uiOnlyMode;
        }

        public void HandleItemEvent(string formUid, ref ItemEvent pVal, ref bool bubbleEvent)
        {
            if (pVal.EventType == BoEventTypes.et_FORM_LOAD && !pVal.BeforeAction)
            {
                var form = _sboApp.Forms.Item(formUid);
                InitializeCustomTabs(form);
                return;
            }

            // Changement d'onglet personnalisé ou ajout de ligne dans les matrices
            if (pVal.EventType == BoEventTypes.et_ITEM_PRESSED && !pVal.BeforeAction)
            {
                var form = _sboApp.Forms.Item(formUid);
                switch (pVal.ItemUID)
                {
                    case "tabSP": form.PaneLevel = PaneSuiviProd; return;
                    case "tabCO2": form.PaneLevel = PaneCo2; return;
                    case "tabPL": form.PaneLevel = PanePlasturgie; return;
                    case "tabBG": form.PaneLevel = PaneBg; return;
                    case "tabCOND": form.PaneLevel = PaneConditionnement; return;
                    case "tabSIR": form.PaneLevel = PaneSiroperie; return;
                    case "btnAddInt": AddEmptyInterferenceRow(form, "mtxInterf"); return;
                    case "bIntCo2": AddEmptyInterferenceRow(form, "mIntCo2"); return;
                    case "bIntPl": AddEmptyInterferenceRow(form, "mIntPl"); return;
                    case "bIntBg": AddEmptyInterferenceRow(form, "mIntBg"); return;
                    case "bIntSir": AddEmptyInterferenceRow(form, "mIntSir"); return;
                    case "btnAddMp": AddEmptySiropMpRow(form); return;
                }
            }

            if (_uiOnlyMode) return;

            // Recalcul automatique sur modification Quart, Date document, Quantité Contenu, Stockage, Compteurs ou Matrices
            if (!pVal.BeforeAction &&
                (pVal.EventType == BoEventTypes.et_COMBO_SELECT || pVal.EventType == BoEventTypes.et_LOST_FOCUS))
            {
                if (IsRecalculationTriggerItem(pVal.ItemUID))
                {
                    var form = _sboApp.Forms.Item(formUid);
                    if (IsInterferenceMatrix(pVal.ItemUID))
                    {
                        RefreshInterferenceDurations(form, pVal.ItemUID);
                    }
                    ApplyVisibilityFromProductionOrder(form);
                    if (form.Mode == BoFormMode.fm_ADD_MODE || form.Mode == BoFormMode.fm_UPDATE_MODE)
                    {
                        RecalculateForm(form);
                    }
                }
            }

            // Validation bloquante sur clic bouton OK / Ajouter (ItemUID = "1")
            if (pVal.EventType == BoEventTypes.et_ITEM_PRESSED && pVal.BeforeAction && pVal.ItemUID == "1")
            {
                var form = _sboApp.Forms.Item(formUid);
                if (form.Mode == BoFormMode.fm_ADD_MODE || form.Mode == BoFormMode.fm_UPDATE_MODE)
                {
                    var doc = ReadDocumentFromForm(form);
                    var trs = _calculationService.RecalculateAll(doc);
                    WriteCalculatedFieldsToForm(form, doc, trs);

                    var validation = _validationService.Validate(doc);
                    if (!validation.IsValid)
                    {
                        bubbleEvent = false;
                        string firstMsg = validation.Errors[0].Message;
                        _sboApp.StatusBar.SetText(
                            $"[GPAO - {validation.Errors[0].RuleCode}] {firstMsg}",
                            BoMessageTime.bmt_Medium,
                            BoStatusBarMessageType.smt_Error);

                        if (validation.Errors.Count > 1)
                        {
                            string details = string.Join("\n• ", validation.Errors.Select(e => $"[{e.RuleCode}] {e.Message}"));
                            _sboApp.MessageBox($"Validation bloquée ({validation.Errors.Count} anomalies) :\n• {details}");
                        }
                    }
                }
            }
        }

        public void HandleFormDataEvent(ref BusinessObjectInfo boInfo, ref bool bubbleEvent)
        {
            if (_uiOnlyMode || boInfo.BeforeAction || !boInfo.ActionSuccess) return;

            var form = _sboApp.Forms.Item(boInfo.FormUID);
            if (boInfo.EventType == BoEventTypes.et_FORM_DATA_LOAD)
            {
                ApplyVisibilityFromProductionOrder(form);
                LoadMatricesForDocument(form);
            }
            else if (boInfo.EventType == BoEventTypes.et_FORM_DATA_ADD)
            {
                int docEntry = ExtractDocEntryFromObjectKey(boInfo.ObjectKey);
                if (docEntry > 0)
                {
                    PersistMatricesToUdt(form, docEntry);
                }
            }
        }

        private void InitializeCustomTabs(Form form)
        {
            if (ItemExists(form, "tabSP")) return;

            form.Freeze(true);
            try
            {
                string anchorTabUid = FindLastFolderUid(form, "1320002137");
                AddFolderTab(form, "tabSP", "Suivi Prod.", anchorTabUid, 74);
                AddFolderTab(form, "tabCO2", "CO₂", "tabSP", 40);
                AddFolderTab(form, "tabPL", "Plasturgie", "tabCO2", 62);
                AddFolderTab(form, "tabBG", "BG", "tabPL", 36);
                AddFolderTab(form, "tabCOND", "Conditionnement", "tabBG", 88);
                AddFolderTab(form, "tabSIR", "Siroperie", "tabCOND", 60);

                int baseTop = 105;
                int col1 = 15;
                int col2 = 340;
                try
                {
                    var matrix = form.Items.Item("13");
                    baseTop = matrix.Top + 4;
                    col1 = matrix.Left;
                    col2 = col1 + 325;
                }
                catch { }

                BuildCommonTab(form, baseTop, col1, col2);
                BuildCo2Tab(form, baseTop, col1, col2);
                BuildPlasturgieTab(form, baseTop, col1, col2);
                BuildBgTab(form, baseTop, col1, col2);
                BuildSiroperieTab(form, baseTop, col1, col2);
            }
            finally
            {
                form.Freeze(false);
            }
        }

        private void BuildCommonTab(Form form, int top, int col1, int col2)
        {
            const int p = PaneSuiviProd;
            int y = top;

            AddSectionHeader(form, p, "hSp1", "| Identification & paramètres du quart", col1, y);
            y += RowStep;

            AddBoundEdit(form, p, "lEquipe", "tEquipe", "Équipe", "U_GAS_EQUIPE", col1, y);
            AddBoundEdit(form, p, "lCadOp", "tCadOp", "Cadence Opératoire", "U_GAS_CADENCE_OP", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lChefEq", "tChefEq", "Code Chef Équipe", "U_GAS_CHEF_EQ", col1, y);
            AddBoundEdit(form, p, "lNbMoules", "tNbMoules", "Nb Moule Fonctionnel", "U_GAS_NB_MOULES", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lNomChef", "tNomChef", "Nom Chef Équipe", "U_GAS_NOM_CHEF", col1, y);
            AddBoundEdit(form, p, "lNbVannes", "tNbVannes", "Nb Vanne Fonctionnelle", "U_GAS_NB_VANNES", col2, y);
            y += RowStep;

            var cmbQuart = AddBoundCombo(form, p, "lQuart", "cQuart", "Quart", "U_GAS_QUART", col1, y);
            PopulateShiftCombo(cmbQuart, ProductionUnitType.Conditionnement);
            AddBoundEdit(form, p, "lPrefChg", "tPrefChg", "Préforme chargée", "U_GAS_PREF_CHARG", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lDateDeb", "tDateDeb", "Date Début", "U_GAS_DATE_DEB", col1, y, readOnly: true);
            AddBoundEdit(form, p, "lPrefSouf", "tPrefSouf", "Préforme Soufflée", "U_GAS_PREF_SOUF", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lHeureDeb", "tHeureDeb", "Heure Début", "U_GAS_HEURE_DEB", col1, y, readOnly: true);
            AddBoundEdit(form, p, "lPrefCns", "tPrefCns", "Préforme Conso. Compteur", "U_GAS_PREF_CONSO", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lDateFin", "tDateFin", "Date Fin", "U_GAS_DATE_FIN", col1, y, readOnly: true);
            AddBoundEdit(form, p, "lBtleSout", "tBtleSout", "Bouteille Soutirée", "U_GAS_BTLE_SOUT", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lHeureFin", "tHeureFin", "Heure Fin", "U_GAS_HEURE_FIN", col1, y, readOnly: true);
            AddBoundEdit(form, p, "lBlocPk", "tBlocPk", "Blocage Produit (Pack)", "U_GAS_BLOCAGE_PK", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lTotConf", "tTotConf", "Total Conforme (Pack)", "U_GAS_TOT_CONF_PK", col1, y, readOnly: true);
            AddBoundEdit(form, p, "lEcartPk", "tEcartPk", "Écart Conditionnement", "U_GAS_ECART_PK", col2, y, readOnly: true);
            y += RowStep + SectionGap;

            AddSectionHeader(form, p, "hSp2", "| Tableau des interférences (arrêts de production) — multi-lignes", col1, y);
            y += RowStep;
            y = BuildInterferenceMatrix(form, p, "btnAddInt", "mtxInterf", col1, y, 80);
            y += SectionGap;

            AddSectionHeader(form, p, "hSp3", "| Gestion du temps de production & TRS / TRG", col1, y);
            y += RowStep;

            AddBoundEdit(form, p, "lTpsOuv", "tTpsOuv", "Temps d'ouverture (Min)", "U_GAS_TPS_OUV", col1, y, readOnly: true);
            AddBoundEdit(form, p, "lTrs", "tTrs", "TRS (%)", "U_GAS_TRS", col2, y, readOnly: true);
            y += RowStep;

            AddBoundEdit(form, p, "lTpsArr", "tTpsArr", "Temps d'arrêt total (Min)", "U_GAS_TPS_ARR", col1, y, readOnly: true);
            AddBoundEdit(form, p, "lTrg", "tTrg", "TRG (%)", "U_GAS_TRG", col2, y, readOnly: true);
            y += RowStep;

            AddBoundEdit(form, p, "lTpsUtl", "tTpsUtl", "Temps utile (Min)", "U_GAS_TPS_UTILE", col1, y, readOnly: true);
            AddBoundEdit(form, p, "lDebitBon", "tDebitBon", "Débit bon global (u/h)", "U_GAS_DEBIT_BON", col2, y, readOnly: true);
        }

        private void BuildCo2Tab(Form form, int top, int col1, int col2)
        {
            const int p = PaneCo2;
            int y = top;

            AddSectionHeader(form, p, "hCo2_1", "| Socle commun — rappel", col1, y);
            y += RowStep;

            AddBoundEdit(form, p, "lC2Eq", "tC2Eq", "Équipe", "U_GAS_EQUIPE", col1, y);
            var cmbQuart = AddBoundCombo(form, p, "lC2Qrt", "cC2Qrt", "Quart", "U_GAS_QUART", col2, y);
            PopulateShiftCombo(cmbQuart, ProductionUnitType.Co2);
            y += RowStep;

            AddBoundEdit(form, p, "lC2Chef", "tC2Chef", "Nom Chef Équipe", "U_GAS_NOM_CHEF", col1, y);
            AddBoundEdit(form, p, "lC2Cad", "tC2Cad", "Cadence Opératoire", "U_GAS_CADENCE_OP", col2, y);
            y += RowStep + SectionGap;

            AddSectionHeader(form, p, "hCo2_2", "| Relevés de compteur du quart", col1, y);
            y += RowStep;

            AddBoundEdit(form, p, "lCo2Deb", "tCo2Deb", "Qté début production", "U_GAS_CO2_QTE_DEB", col1, y);
            AddBoundEdit(form, p, "lCo2Prd", "tCo2Prd", "Quantité produite", "U_GAS_CO2_QTE_PRD", col2, y, readOnly: true);
            y += RowStep;

            AddBoundEdit(form, p, "lCo2Fin", "tCo2Fin", "Qté fin production", "U_GAS_CO2_QTE_FIN", col1, y);
            AddBoundEdit(form, p, "lCo2Stk", "tCo2Stk", "Quantité stockée", "U_GAS_CO2_QTE_STK", col2, y, readOnly: true);
            y += RowStep;

            AddBoundEdit(form, p, "lCo2Cyc", "tCo2Cyc", "Cycle de production", "U_GAS_CO2_CYCLE", col1, y);
            y += RowStep + SectionGap;

            AddSectionHeader(form, p, "hCo2_3", "| Tableau des interférences (arrêts de production) — multi-lignes", col1, y);
            y += RowStep;
            y = BuildInterferenceMatrix(form, p, "bIntCo2", "mIntCo2", col1, y, 85);
            y += SectionGap;

            y = BuildTimeManagementBlock(form, p, "Co2", col1, col2, y);
        }

        private void BuildPlasturgieTab(Form form, int top, int col1, int col2)
        {
            const int p = PanePlasturgie;
            int y = top;

            AddSectionHeader(form, p, "hPl1", "| Identification et conditionnement", col1, y);
            y += RowStep;

            var cmbType = AddBoundCombo(form, p, "lPlType", "cPlType", "Type (Bouchon/Préforme)", "U_GAS_PL_TYPE", col1, y);
            cmbType.ValidValues.Add("PREFORME", "Préforme");
            cmbType.ValidValues.Add("BOUCHON", "Bouchon");
            AddBoundEdit(form, p, "lPlQteU", "tPlQteU", "Qté par unité stockage", "U_GAS_PL_QTE_UNIT", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lPlCoul", "tPlCoul", "Couleur", "U_GAS_PL_COULEUR", col1, y);
            AddBoundEdit(form, p, "lPlDeb", "tPlDeb", "N° 1er carton/caisse/BB", "U_GAS_PL_NUM_DEB", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lPlGram", "tPlGram", "Grammage", "U_GAS_PL_GRAMMAGE", col1, y);
            AddBoundEdit(form, p, "lPlFin", "tPlFin", "N° dernier carton/caisse/BB", "U_GAS_PL_NUM_FIN", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lPlLot", "tPlLot", "Numéro de lot matière", "U_GAS_PL_LOT_MAT", col1, y);
            var cmbStock = AddBoundCombo(form, p, "lPlStck", "cPlStck", "Stockage", "U_GAS_PL_STOCKAGE", col2, y);
            cmbStock.ValidValues.Add("CARTON", "Carton");
            cmbStock.ValidValues.Add("CAISSE", "Caisse");
            cmbStock.ValidValues.Add("BIGBAG", "Big bag");
            y += RowStep + SectionGap;

            AddSectionHeader(form, p, "hPl2", "| Champs calculés", col1, y);
            y += RowStep;

            AddBoundEdit(form, p, "lPlNb", "tPlNb", "Nombre de cartons/caisses", "U_GAS_PL_NB_UNIT", col1, y, readOnly: true);
            AddBoundEdit(form, p, "lPlPrd", "tPlPrd", "Quantité produite", "U_GAS_PL_QTE_PRD", col2, y, readOnly: true);
            y += RowStep;

            AddBoundEdit(form, p, "lPlQFin", "tPlQFin", "Quantité fin production", "U_GAS_PL_QTE_FIN", col1, y, readOnly: true);
            y += RowStep + SectionGap;

            AddSectionHeader(form, p, "hPl3", "| Production et performance", col1, y);
            y += RowStep;

            AddBoundEdit(form, p, "lPlCad", "tPlCad", "Cadence opératoire", "U_GAS_PL_CADENCE", col1, y);
            AddBoundEdit(form, p, "lPlCptD", "tPlCptD", "Compteur début", "U_GAS_PL_CPT_DEB", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lPlCptF", "tPlCptF", "Compteur fin", "U_GAS_PL_CPT_FIN", col1, y);
            y += RowStep + SectionGap;

            AddSectionHeader(form, p, "hPl4", "| Pertes matière (Kg)", col1, y);
            y += RowStep;

            AddBoundEdit(form, p, "lPlPrg", "tPlPrg", "Purge matière (Kg)", "U_GAS_PL_PURGE_KG", col1, y);
            AddBoundEdit(form, p, "lPlTrie", "tPlTrie", "Produit trié (Kg)", "U_GAS_PL_TRIE_KG", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lPlDech", "tPlDech", "Déchet (Kg)", "U_GAS_PL_DECHET_KG", col1, y);
            AddBoundEdit(form, p, "lPlSilo", "tPlSilo", "Quantité silo (Kg)", "U_GAS_PL_SILO_KG", col2, y);
            y += RowStep + SectionGap;

            AddSectionHeader(form, p, "hPl5", "| Tableau des interférences (arrêts de production) — multi-lignes", col1, y);
            y += RowStep;
            y = BuildInterferenceMatrix(form, p, "bIntPl", "mIntPl", col1, y, 52);
            y += SectionGap;

            BuildTimeManagementBlock(form, p, "Pl", col1, col2, y);
        }

        private void BuildBgTab(Form form, int top, int col1, int col2)
        {
            const int p = PaneBg;
            int y = top;
            int col3 = col2 + 325;

            // Colonne gauche/centre : champs BG (tient en ~360px de haut)
            AddSectionHeader(form, p, "hBg1", "| Identification du quart", col1, y);
            y += RowStep;

            AddBoundEdit(form, p, "lBgLig", "tBgLig", "Ligne", "U_GAS_BG_LIGNE", col1, y);
            AddBoundEdit(form, p, "lBgFmt", "tBgFmt", "Format", "U_GAS_BG_FORMAT", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lBgJour", "tBgJour", "Jour", "U_GAS_BG_JOUR", col1, y, readOnly: true);
            AddBoundEdit(form, p, "lBgPrfT", "tBgPrfT", "Type de préforme", "U_GAS_BG_PREF_TYP", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lBgCode", "tBgCode", "Code Production", "U_GAS_BG_CODE_PRD", col1, y);
            AddBoundEdit(form, p, "lBgBchT", "tBgBchT", "Type de bouchon", "U_GAS_BG_BOUC_TYP", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lBgProd", "tBgProd", "Produit", "U_GAS_BG_PRODUIT", col1, y, readOnly: true);
            y += RowStep + SectionGap;

            AddSectionHeader(form, p, "hBg3", "| Paramètres de ligne", col1, y);
            y += RowStep;

            AddBoundEdit(form, p, "lBgLot", "tBgLot", "N° de Lot", "U_GAS_BG_LOT", col1, y);
            AddBoundEdit(form, p, "lBgMoul", "tBgMoul", "Nombre de moules", "U_GAS_BG_MOULES", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lBgCad", "tBgCad", "Cadence (btle/h)", "U_GAS_BG_CADENCE", col1, y);
            AddBoundEdit(form, p, "lBgCont", "tBgCont", "Contenu net (ml)", "U_GAS_BG_CONT_ML", col2, y, readOnly: true);
            y += RowStep;

            AddBoundEdit(form, p, "lBgVan", "tBgVan", "Nombre de vannes", "U_GAS_BG_VANNES", col1, y);
            y += RowStep + SectionGap;

            AddSectionHeader(form, p, "hBg4", "| Réalisation du quart", col1, y);
            y += RowStep;

            AddBoundEdit(form, p, "lBgPal", "tBgPal", "Total Palette", "U_GAS_BG_PALETTES", col1, y);
            AddBoundEdit(form, p, "lBgReb", "tBgReb", "Rebut production (Btle)", "U_GAS_BG_REBUT", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lBgVrac", "tBgVrac", "Pack vrac", "U_GAS_BG_VRAC", col1, y);
            AddBoundEdit(form, p, "lBgTotP", "tBgTotP", "Total Pack", "U_GAS_BG_TOT_PK", col2, y, readOnly: true);
            y += RowStep;

            AddBoundEdit(form, p, "lBgLabo", "tBgLabo", "Échantillon Labo (Btle)", "U_GAS_BG_LABO", col1, y);
            y += RowStep + SectionGap;

            AddSectionHeader(form, p, "hBg5", "| Consommation de matières premières", col1, y);
            y += RowStep;

            AddBoundEdit(form, p, "lBgPrfC", "tBgPrfC", "Préforme consommée (u)", "U_GAS_BG_PREF_CONSO", col1, y);
            AddBoundEdit(form, p, "lBgCo2", "tBgCo2", "CO2 consommé (Kg)", "U_GAS_BG_CO2_KG", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lBgBchC", "tBgBchC", "Bouchon consommé (u)", "U_GAS_BG_BOUC_CONSO", col1, y);
            AddBoundEdit(form, p, "lBgFlmR", "tBgFlmR", "Film rétractable (Kg)", "U_GAS_BG_FILM_RET", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lBgEtiC", "tBgEtiC", "Étiquette consommée (u)", "U_GAS_BG_ETIQ_CONSO", col1, y);
            AddBoundEdit(form, p, "lBgFlmE", "tBgFlmE", "Film étirable (Kg)", "U_GAS_BG_FILM_ETI", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lBgBois", "tBgBois", "Boisson soutirée (L)", "U_GAS_BG_BOIS_L", col1, y);
            AddBoundEdit(form, p, "lBgColl", "tBgColl", "Colle consommée (u)", "U_GAS_BG_COLLE_U", col2, y);
            y += RowStep + SectionGap;

            AddSectionHeader(form, p, "hBg6", "| Déclaration des déchets de production (Kg)", col1, y);
            y += RowStep;

            AddBoundEdit(form, p, "lBgDecP", "tBgDecP", "Déchet Préformes (Kg)", "U_GAS_BG_DEC_PREF", col1, y);
            AddBoundEdit(form, p, "lBgDecC", "tBgDecC", "Déchet Bouchons (Kg)", "U_GAS_BG_DEC_BOUC", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lBgDecB", "tBgDecB", "Déchet Bouteilles vides (Kg)", "U_GAS_BG_DEC_BVID", col1, y);

            // Colonne droite : Tableau des interférences + Gestion du temps (évite tout débordement vertical)
            int ry = top;
            AddSectionHeader(form, p, "hBg2", "| Tableau des interférences — multi-lignes", col3, ry);
            ry += RowStep;
            ry = BuildInterferenceMatrix(form, p, "bIntBg", "mIntBg", col3, ry, 130, 560);
            ry += SectionGap + 4;

            BuildTimeManagementSingleCol(form, p, "Bg", col3, ry);
        }

        private void BuildSiroperieTab(Form form, int top, int col1, int col2)
        {
            const int p = PaneSiroperie;
            int y = top;
            int col3 = col2 + 325;

            // Colonne gauche/centre : Identification + Paramètres process + Réalisation (~290px de haut)
            AddSectionHeader(form, p, "hSi1", "| Identification de la préparation", col1, y);
            y += RowStep;

            AddBoundEdit(form, p, "lSiCuve", "tSiCuve", "N° de cuve", "U_GAS_SI_CUVE", col1, y);
            AddBoundEdit(form, p, "lSiLot", "tSiLot", "N° de lot sirop", "U_GAS_SI_LOT", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lSiProd", "tSiProd", "Produit", "U_GAS_SI_PRODUIT", col1, y, readOnly: true);
            var cmbType = AddBoundCombo(form, p, "lSiType", "cSiType", "Type de sirop", "U_GAS_SI_TYPE", col2, y);
            cmbType.ValidValues.Add("SIMPLE", "Simple");
            cmbType.ValidValues.Add("COMPOSE", "Composé");
            y += RowStep;

            AddBoundEdit(form, p, "lSiTech", "tSiTech", "Technicien", "U_GAS_SI_TECH", col1, y);
            AddBoundEdit(form, p, "lSiEq", "tSiEq", "Équipe fabrication", "U_GAS_SI_EQUIPE", col2, y);
            y += RowStep;

            var cmbSiQ = AddBoundCombo(form, p, "lSiQrt", "cSiQrt", "Quart fabrication", "U_GAS_SI_QUART", col1, y);
            PopulateShiftCombo(cmbSiQ, ProductionUnitType.Siroperie);
            AddBoundEdit(form, p, "lSiNbU", "tSiNbU", "Nb unités fabriquées", "U_GAS_SI_NB_UNIT", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lSiHFD", "tSiHFD", "Début fabrication", "U_GAS_SI_H_FAB_D", col1, y);
            AddBoundEdit(form, p, "lSiHFF", "tSiHFF", "Fin fabrication", "U_GAS_SI_H_FAB_F", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lSiHPD", "tSiHPD", "Début pasteurisation", "U_GAS_SI_H_PAS_D", col1, y);
            AddBoundEdit(form, p, "lSiHPF", "tSiHPF", "Fin pasteurisation", "U_GAS_SI_H_PAS_F", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lSiHMD", "tSiHMD", "Début mélange", "U_GAS_SI_H_MEL_D", col1, y);
            AddBoundEdit(form, p, "lSiHMF", "tSiHMF", "Fin mélange", "U_GAS_SI_H_MEL_F", col2, y);
            y += RowStep + SectionGap;

            AddSectionHeader(form, p, "hSi3", "| Paramètres process", col1, y);
            y += RowStep;

            AddBoundEdit(form, p, "lSiBrxS", "tSiBrxS", "Brix sirop simple (°Bx)", "U_GAS_SI_BRIX_S", col1, y);
            AddBoundEdit(form, p, "lSiTemp", "tSiTemp", "Temp. dissolution (°C)", "U_GAS_SI_TEMP_DIS", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lSiBrxF", "tSiBrxF", "Brix sirop fini (°Bx)", "U_GAS_SI_BRIX_F", col1, y);
            AddBoundEdit(form, p, "lSiTpsD", "tSiTpsD", "Temps dissolution (Min)", "U_GAS_SI_TPS_DIS", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lSiPh", "tSiPh", "pH sirop fini", "U_GAS_SI_PH", col1, y);
            AddBoundEdit(form, p, "lSiDens", "tSiDens", "Densité sirop fini (kg/L)", "U_GAS_SI_DENSITE", col2, y);
            y += RowStep + SectionGap;

            AddSectionHeader(form, p, "hSi4", "| Réalisation de la préparation", col1, y);
            y += RowStep;

            AddBoundEdit(form, p, "lSiVolS", "tSiVolS", "Vol. sirop simple (L)", "U_GAS_SI_VOL_SIMP", col1, y);
            AddBoundEdit(form, p, "lSiVolT", "tSiVolT", "Volume transféré (L)", "U_GAS_SI_VOL_TR", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lSiEauD", "tSiEauD", "Eau dilution (L)", "U_GAS_SI_VOL_DIL", col1, y);
            AddBoundEdit(form, p, "lSiVRes", "tSiVRes", "Vol. résiduel cuve (L)", "U_GAS_SI_VOL_RES", col2, y);
            y += RowStep;

            AddBoundEdit(form, p, "lSiVolF", "tSiVolF", "Volume sirop fini (L)", "U_GAS_SI_VOL_FIN", col1, y);
            AddBoundEdit(form, p, "lSiPert", "tSiPert", "Pertes et purges (L)", "U_GAS_SI_PERTES", col2, y);

            // Colonne droite : Matières premières + Interférences + Gestion du temps (~330px de haut)
            int ry = top;
            AddSectionHeader(form, p, "hSi2", "| Matières premières consommées (nomenclature & lots)", col3, ry);
            ry += RowStep;
            ry = BuildSiroperieMpMatrix(form, p, col3, ry, 85, 560);
            ry += SectionGap;

            AddSectionHeader(form, p, "hSi5", "| Tableau des interférences — multi-lignes", col3, ry);
            ry += RowStep;
            ry = BuildInterferenceMatrix(form, p, "bIntSir", "mIntSir", col3, ry, 85, 560);
            ry += SectionGap;

            BuildTimeManagementSingleCol(form, p, "Sir", col3, ry);
        }

        private int BuildTimeManagementBlock(Form form, int pane, string prefix, int col1, int col2, int y)
        {
            AddSectionHeader(form, pane, $"hTm{prefix}", "| Gestion du temps de production", col1, y);
            y += RowStep;

            AddBoundEdit(form, pane, $"lTO{prefix}", $"tTO{prefix}", "Temps de fonctionnement (Min)", "U_GAS_TPS_OUV", col1, y, readOnly: true);
            AddBoundEdit(form, pane, $"lTU{prefix}", $"tTU{prefix}", "Temps utile (Min)", "U_GAS_TPS_UTILE", col2, y, readOnly: true);
            y += RowStep;

            AddBoundEdit(form, pane, $"lTA{prefix}", $"tTA{prefix}", "Temps d'arrêt total (Min)", "U_GAS_TPS_ARR", col1, y, readOnly: true);
            AddBoundEdit(form, pane, $"lPV{prefix}", $"tPV{prefix}", "Perte de vitesse (Min)", "U_GAS_PERTE_VIT", col2, y, readOnly: true);
            return y + RowStep;
        }

        private int BuildTimeManagementSingleCol(Form form, int pane, string prefix, int left, int y)
        {
            AddSectionHeader(form, pane, $"hTm{prefix}", "| Gestion du temps de production", left, y);
            y += RowStep;

            AddBoundEdit(form, pane, $"lTO{prefix}", $"tTO{prefix}", "Temps de fonctionnement (Min)", "U_GAS_TPS_OUV", left, y, readOnly: true);
            y += RowStep;
            AddBoundEdit(form, pane, $"lTU{prefix}", $"tTU{prefix}", "Temps utile (Min)", "U_GAS_TPS_UTILE", left, y, readOnly: true);
            y += RowStep;
            AddBoundEdit(form, pane, $"lTA{prefix}", $"tTA{prefix}", "Temps d'arrêt total (Min)", "U_GAS_TPS_ARR", left, y, readOnly: true);
            y += RowStep;
            AddBoundEdit(form, pane, $"lPV{prefix}", $"tPV{prefix}", "Perte de vitesse (Min)", "U_GAS_PERTE_VIT", left, y, readOnly: true);
            return y + RowStep;
        }

        private void ApplyVisibilityFromProductionOrder(Form form)
        {
            var doc = ReadDocumentFromForm(form);
            var cfg = _visibilityService.ResolveForUnit(doc.Line.UnitType);

            SetItemVisible(form, "tabSP", cfg.ShowCommonTab);
            SetItemVisible(form, "tabCO2", cfg.ShowCo2Tab);
            SetItemVisible(form, "tabPL", cfg.ShowPlasturgieTab);
            SetItemVisible(form, "tabBG", cfg.ShowBgTab);
            SetItemVisible(form, "tabCOND", cfg.ShowConditionnementTab);
            SetItemVisible(form, "tabSIR", cfg.ShowSiroperieTab);

            try
            {
                var cmbQuart = (ComboBox)form.Items.Item("cQuart").Specific;
                PopulateShiftCombo(cmbQuart, doc.Line.UnitType);
            }
            catch { }
        }

        private void PopulateShiftCombo(ComboBox combo, ProductionUnitType unitType)
        {
            while (combo.ValidValues.Count > 0)
            {
                combo.ValidValues.Remove(0, BoSearchKey.psk_Index);
            }

            foreach (var shift in _visibilityService.GetAllowedShifts(unitType))
            {
                string label = shift == ShiftType.Matin ? "Matin"
                    : shift == ShiftType.ApresMidi ? "Après-Midi"
                    : "Nuit";
                combo.ValidValues.Add(((int)shift).ToString(), label);
            }
        }

        private void RecalculateForm(Form form)
        {
            var doc = ReadDocumentFromForm(form);
            var trs = _calculationService.RecalculateAll(doc);
            WriteCalculatedFieldsToForm(form, doc, trs);

            if (doc.Line.UnitType == ProductionUnitType.Plasturgie)
            {
                var labels = _visibilityService.GetPlasturgieStorageLabels(doc.Plasturgie.Storage);
                TrySetCaption(form, "lPlDeb", labels.FirstLabel);
                TrySetCaption(form, "lPlFin", labels.LastLabel);
                TrySetCaption(form, "lPlNb", labels.CountLabel);
            }
        }

        private ProductionTrackingDocument ReadDocumentFromForm(Form form)
        {
            var ds = form.DataSources.DBDataSources.Item("OIGN");
            var ign1 = form.DataSources.DBDataSources.Item("IGN1");

            DateTime docDate = ParseSapDate(ds.GetValue("DocDate", 0));
            decimal contentQty = ParseDecimal(ign1.GetValue("Quantity", 0));
            int baseOfEntry = ParseInt(ign1.GetValue("BaseEntry", 0));
            string itemCode = ign1.GetValue("ItemCode", 0)?.Trim() ?? string.Empty;

            var ofRef = baseOfEntry > 0
                ? _repository.GetProductionOrder(baseOfEntry, contentQty) ?? new ProductionOrderRef()
                : new ProductionOrderRef();

            var lineRef = !string.IsNullOrEmpty(ofRef.LineCode)
                ? _repository.GetProductionLine(ofRef.LineCode) ?? new ProductionLineRef()
                : new ProductionLineRef();

            var itemRef = !string.IsNullOrEmpty(itemCode)
                ? _repository.GetItemMaster(itemCode) ?? new ItemMasterRef()
                : new ItemMasterRef();

            return new ProductionTrackingDocument
            {
                DocNum = ParseInt(ds.GetValue("DocNum", 0)),
                DocumentDate = docDate,
                ContentTabQuantity = contentQty,
                ProductionOrder = ofRef,
                Line = lineRef,
                Item = itemRef,
                Common = new CommonTrackingData
                {
                    Team = ds.GetValue("U_GAS_EQUIPE", 0)?.Trim(),
                    TeamLeaderCode = ds.GetValue("U_GAS_CHEF_EQ", 0)?.Trim(),
                    TeamLeaderName = ds.GetValue("U_GAS_NOM_CHEF", 0)?.Trim(),
                    Shift = ParseShift(ds.GetValue("U_GAS_QUART", 0)),
                    OperatingCadence = ParseNullableDecimal(ds.GetValue("U_GAS_CADENCE_OP", 0)),
                    FunctionalMolds = ParseNullableInt(ds.GetValue("U_GAS_NB_MOULES", 0)),
                    FunctionalValves = ParseNullableInt(ds.GetValue("U_GAS_NB_VANNES", 0)),
                    LoadedPreforms = ParseNullableDecimal(ds.GetValue("U_GAS_PREF_CHARG", 0)),
                    BlownPreforms = ParseNullableDecimal(ds.GetValue("U_GAS_PREF_SOUF", 0)),
                    MeterConsumedPreforms = ParseNullableDecimal(ds.GetValue("U_GAS_PREF_CONSO", 0)),
                    FilledBottles = ParseNullableDecimal(ds.GetValue("U_GAS_BTLE_SOUT", 0)),
                    BlockedProductPacks = ParseNullableDecimal(ds.GetValue("U_GAS_BLOCAGE_PK", 0)),
                    TotalConformEndOfLinePacks = contentQty
                },
                Co2 = new Co2TrackingData
                {
                    StartProductionQty = ParseNullableDecimal(ds.GetValue("U_GAS_CO2_QTE_DEB", 0)),
                    EndProductionQty = ParseNullableDecimal(ds.GetValue("U_GAS_CO2_QTE_FIN", 0)),
                    StoredQty = contentQty,
                    ProductionCycle = ds.GetValue("U_GAS_CO2_CYCLE", 0)?.Trim()
                },
                Plasturgie = new PlasturgieTrackingData
                {
                    ProductType = ParsePlasturgieType(ds.GetValue("U_GAS_PL_TYPE", 0)),
                    Color = ds.GetValue("U_GAS_PL_COULEUR", 0)?.Trim(),
                    Grammage = ds.GetValue("U_GAS_PL_GRAMMAGE", 0)?.Trim(),
                    MaterialBatchNumber = ds.GetValue("U_GAS_PL_LOT_MAT", 0)?.Trim(),
                    Storage = ParseStorageType(ds.GetValue("U_GAS_PL_STOCKAGE", 0)),
                    QtyPerStorageUnit = ParseNullableDecimal(ds.GetValue("U_GAS_PL_QTE_UNIT", 0)),
                    FirstStorageUnitNumber = ParseNullableInt(ds.GetValue("U_GAS_PL_NUM_DEB", 0)),
                    LastStorageUnitNumber = ParseNullableInt(ds.GetValue("U_GAS_PL_NUM_FIN", 0)),
                    EndOfProductionQty = contentQty,
                    OperatingCadence = ParseNullableDecimal(ds.GetValue("U_GAS_PL_CADENCE", 0)),
                    StartCounter = ParseNullableDecimal(ds.GetValue("U_GAS_PL_CPT_DEB", 0)),
                    EndCounter = ParseNullableDecimal(ds.GetValue("U_GAS_PL_CPT_FIN", 0)),
                    MaterialPurgeKg = ParseNullableDecimal(ds.GetValue("U_GAS_PL_PURGE_KG", 0)),
                    ScrapKg = ParseNullableDecimal(ds.GetValue("U_GAS_PL_DECHET_KG", 0)),
                    SortedProductKg = ParseNullableDecimal(ds.GetValue("U_GAS_PL_TRIE_KG", 0)),
                    SiloQtyKg = ParseNullableDecimal(ds.GetValue("U_GAS_PL_SILO_KG", 0))
                },
                Bg = new BgTrackingData
                {
                    LineCode = !string.IsNullOrEmpty(ds.GetValue("U_GAS_BG_LIGNE", 0)?.Trim()) ? ds.GetValue("U_GAS_BG_LIGNE", 0).Trim() : lineRef.Code,
                    DayName = ds.GetValue("U_GAS_BG_JOUR", 0)?.Trim(),
                    ProductionCode = ds.GetValue("U_GAS_BG_CODE_PRD", 0)?.Trim(),
                    ProductName = !string.IsNullOrEmpty(ds.GetValue("U_GAS_BG_PRODUIT", 0)?.Trim()) ? ds.GetValue("U_GAS_BG_PRODUIT", 0).Trim() : itemRef.ItemName,
                    Format = !string.IsNullOrEmpty(ds.GetValue("U_GAS_BG_FORMAT", 0)?.Trim()) ? ds.GetValue("U_GAS_BG_FORMAT", 0).Trim() : itemRef.Format,
                    PreformType = ds.GetValue("U_GAS_BG_PREF_TYP", 0)?.Trim(),
                    CapType = ds.GetValue("U_GAS_BG_BOUC_TYP", 0)?.Trim(),
                    BatchNumber = ds.GetValue("U_GAS_BG_LOT", 0)?.Trim(),
                    SetCadenceBtlePerHour = ParseNullableDecimal(ds.GetValue("U_GAS_BG_CADENCE", 0)),
                    ValveCount = ParseNullableInt(ds.GetValue("U_GAS_BG_VANNES", 0)),
                    MoldCount = ParseNullableInt(ds.GetValue("U_GAS_BG_MOULES", 0)),
                    NetContentMl = itemRef.NetContentMl,
                    TotalPalettes = ParseNullableInt(ds.GetValue("U_GAS_BG_PALETTES", 0)),
                    LoosePacks = ParseNullableInt(ds.GetValue("U_GAS_BG_VRAC", 0)),
                    LabSampleBottles = ParseNullableInt(ds.GetValue("U_GAS_BG_LABO", 0)),
                    ProductionScrapBottles = ParseNullableInt(ds.GetValue("U_GAS_BG_REBUT", 0)),
                    ConsumedPreforms = ParseNullableDecimal(ds.GetValue("U_GAS_BG_PREF_CONSO", 0)),
                    ConsumedCaps = ParseNullableDecimal(ds.GetValue("U_GAS_BG_BOUC_CONSO", 0)),
                    ConsumedLabels = ParseNullableDecimal(ds.GetValue("U_GAS_BG_ETIQ_CONSO", 0)),
                    FilledBeverageLiters = ParseNullableDecimal(ds.GetValue("U_GAS_BG_BOIS_L", 0)),
                    ConsumedCo2Kg = ParseNullableDecimal(ds.GetValue("U_GAS_BG_CO2_KG", 0)),
                    ShrinkFilmKg = ParseNullableDecimal(ds.GetValue("U_GAS_BG_FILM_RET", 0)),
                    StretchFilmKg = ParseNullableDecimal(ds.GetValue("U_GAS_BG_FILM_ETI", 0)),
                    ConsumedGlueUnits = ParseNullableDecimal(ds.GetValue("U_GAS_BG_COLLE_U", 0)),
                    ScrapPreformsKg = ParseNullableDecimal(ds.GetValue("U_GAS_BG_DEC_PREF", 0)),
                    ScrapEmptyBottlesKg = ParseNullableDecimal(ds.GetValue("U_GAS_BG_DEC_BVID", 0)),
                    ScrapCapsKg = ParseNullableDecimal(ds.GetValue("U_GAS_BG_DEC_BOUC", 0))
                },
                Siroperie = new SiroperieTrackingData
                {
                    TankNumber = ds.GetValue("U_GAS_SI_CUVE", 0)?.Trim(),
                    SyrupBatchNumber = ds.GetValue("U_GAS_SI_LOT", 0)?.Trim(),
                    ProductName = !string.IsNullOrEmpty(ds.GetValue("U_GAS_SI_PRODUIT", 0)?.Trim()) ? ds.GetValue("U_GAS_SI_PRODUIT", 0).Trim() : itemRef.ItemName,
                    SyrupType = ParseSyrupType(ds.GetValue("U_GAS_SI_TYPE", 0)),
                    ManufacturingTeam = ds.GetValue("U_GAS_SI_EQUIPE", 0)?.Trim(),
                    TechnicianName = ds.GetValue("U_GAS_SI_TECH", 0)?.Trim(),
                    SugarConsumedKg = ParseNullableDecimal(ds.GetValue("U_GAS_SI_SUCRE", 0)),
                    TreatedWaterConsumedL = ParseNullableDecimal(ds.GetValue("U_GAS_SI_EAU_TR", 0)),
                    ConcentrateOrAromaKg = ParseNullableDecimal(ds.GetValue("U_GAS_SI_CONC", 0)),
                    AcidifierKg = ParseNullableDecimal(ds.GetValue("U_GAS_SI_ACID", 0)),
                    PreservativeKg = ParseNullableDecimal(ds.GetValue("U_GAS_SI_CONS", 0)),
                    ColorantKg = ParseNullableDecimal(ds.GetValue("U_GAS_SI_COLOR", 0)),
                    SimpleSyrupBrix = ParseNullableDecimal(ds.GetValue("U_GAS_SI_BRIX_S", 0)),
                    FinishedSyrupBrix = ParseNullableDecimal(ds.GetValue("U_GAS_SI_BRIX_F", 0)),
                    FinishedSyrupPh = ParseNullableDecimal(ds.GetValue("U_GAS_SI_PH", 0)),
                    DissolutionTemperatureC = ParseNullableDecimal(ds.GetValue("U_GAS_SI_TEMP_DIS", 0)),
                    DissolutionTimeMin = ParseNullableDecimal(ds.GetValue("U_GAS_SI_TPS_DIS", 0)),
                    FinishedSyrupDensityKgPerL = ParseNullableDecimal(ds.GetValue("U_GAS_SI_DENSITE", 0)),
                    SimpleSyrupVolumeL = ParseNullableDecimal(ds.GetValue("U_GAS_SI_VOL_SIMP", 0)),
                    DilutionWaterVolumeL = ParseNullableDecimal(ds.GetValue("U_GAS_SI_VOL_DIL", 0)),
                    FinishedSyrupProducedVolumeL = ParseNullableDecimal(ds.GetValue("U_GAS_SI_VOL_FIN", 0)),
                    TransferredVolumeL = ParseNullableDecimal(ds.GetValue("U_GAS_SI_VOL_TR", 0)),
                    TankResidualVolumeL = ParseNullableDecimal(ds.GetValue("U_GAS_SI_VOL_RES", 0)),
                    LossesAndPurgesL = ParseNullableDecimal(ds.GetValue("U_GAS_SI_PERTES", 0)),
                    MaterialLines = ReadSiroperieMpFromMatrix(form)
                },
                Interferences = ReadInterferencesFromMatrix(form)
            };
        }

        private void WriteCalculatedFieldsToForm(Form form, ProductionTrackingDocument doc, TrsTrgResult trs)
        {
            var ds = form.DataSources.DBDataSources.Item("OIGN");

            if (doc.Common.StartDate.HasValue)
                ds.SetValue("U_GAS_DATE_DEB", 0, doc.Common.StartDate.Value.ToString("yyyyMMdd"));
            if (doc.Common.StartTime.HasValue)
                ds.SetValue("U_GAS_HEURE_DEB", 0, doc.Common.StartTime.Value.ToString(@"hh\:mm"));
            if (doc.Common.EndDate.HasValue)
                ds.SetValue("U_GAS_DATE_FIN", 0, doc.Common.EndDate.Value.ToString("yyyyMMdd"));
            if (doc.Common.EndTime.HasValue)
                ds.SetValue("U_GAS_HEURE_FIN", 0, doc.Common.EndTime.Value.ToString(@"hh\:mm"));

            ds.SetValue("U_GAS_TOT_CONF_PK", 0, doc.Common.TotalConformEndOfLinePacks.ToString(CultureInfo.InvariantCulture));
            ds.SetValue("U_GAS_ECART_PK", 0, doc.Common.PackagingVariancePacks.ToString(CultureInfo.InvariantCulture));

            // CO2
            ds.SetValue("U_GAS_CO2_QTE_PRD", 0, doc.Co2.ProducedQty.ToString(CultureInfo.InvariantCulture));
            ds.SetValue("U_GAS_CO2_QTE_STK", 0, doc.Co2.StoredQty.ToString(CultureInfo.InvariantCulture));

            // Plasturgie
            ds.SetValue("U_GAS_PL_NB_UNIT", 0, doc.Plasturgie.StorageUnitCount.ToString(CultureInfo.InvariantCulture));
            ds.SetValue("U_GAS_PL_QTE_PRD", 0, doc.Plasturgie.ProducedQty.ToString(CultureInfo.InvariantCulture));
            ds.SetValue("U_GAS_PL_QTE_FIN", 0, doc.Plasturgie.EndOfProductionQty.ToString(CultureInfo.InvariantCulture));

            // BG
            if (!string.IsNullOrEmpty(doc.Bg.DayName))
                ds.SetValue("U_GAS_BG_JOUR", 0, doc.Bg.DayName);
            if (!string.IsNullOrEmpty(doc.Bg.ProductName))
                ds.SetValue("U_GAS_BG_PRODUIT", 0, doc.Bg.ProductName);
            ds.SetValue("U_GAS_BG_CONT_ML", 0, doc.Bg.NetContentMl.ToString(CultureInfo.InvariantCulture));
            ds.SetValue("U_GAS_BG_TOT_PK", 0, doc.Bg.TotalPacks.ToString(CultureInfo.InvariantCulture));

            // Siroperie
            if (!string.IsNullOrEmpty(doc.Siroperie.ProductName))
                ds.SetValue("U_GAS_SI_PRODUIT", 0, doc.Siroperie.ProductName);
            if (doc.Siroperie.FinishedSyrupProducedVolumeL.HasValue)
                ds.SetValue("U_GAS_SI_VOL_FIN", 0, doc.Siroperie.FinishedSyrupProducedVolumeL.Value.ToString(CultureInfo.InvariantCulture));

            // TRS / TRG
            ds.SetValue("U_GAS_TPS_OUV", 0, trs.OpeningTimeMin.ToString(CultureInfo.InvariantCulture));
            ds.SetValue("U_GAS_TPS_ARR", 0, trs.TotalDowntimeMin.ToString(CultureInfo.InvariantCulture));
            ds.SetValue("U_GAS_TPS_UTILE", 0, trs.UsefulTimeMin.ToString(CultureInfo.InvariantCulture));
            ds.SetValue("U_GAS_PERTE_VIT", 0, trs.OperatingLossMin.ToString(CultureInfo.InvariantCulture));
            ds.SetValue("U_GAS_TRS", 0, (trs.Trs * 100m).ToString(CultureInfo.InvariantCulture));
            ds.SetValue("U_GAS_TRG", 0, (trs.Trg * 100m).ToString(CultureInfo.InvariantCulture));
            ds.SetValue("U_GAS_DEBIT_BON", 0, trs.GoodOutputRatePerHour.ToString(CultureInfo.InvariantCulture));
        }

        private static bool IsInterferenceMatrix(string itemUid) =>
            itemUid == "mtxInterf" || itemUid == "mIntCo2" || itemUid == "mIntPl" || itemUid == "mIntBg" || itemUid == "mIntSir";

        private static bool IsRecalculationTriggerItem(string itemUid) =>
            itemUid == "13" || itemUid == "9" || itemUid == "10" ||
            itemUid == "cQuart" || itemUid == "cC2Qrt" || itemUid == "tBtleSout" || IsInterferenceMatrix(itemUid) ||
            itemUid == "cPlStck" || itemUid == "tPlDeb" || itemUid == "tPlFin" || itemUid == "tPlQteU" ||
            itemUid == "tCo2Deb" || itemUid == "tCo2Fin" ||
            itemUid == "tBgPal" || itemUid == "tBgVrac" || itemUid == "tBgLabo" || itemUid == "tBgReb" ||
            itemUid == "tSiVolS" || itemUid == "tSiEauD" || itemUid == "tSiPert";

        private static string FindLastFolderUid(Form form, string preferredUid)
        {
            try
            {
                var pref = form.Items.Item(preferredUid);
                if (pref != null && pref.Type == BoFormItemTypes.it_FOLDER)
                    return preferredUid;
            }
            catch { }

            string bestUid = preferredUid;
            int maxRight = -1;
            for (int i = 0; i < form.Items.Count; i++)
            {
                var it = form.Items.Item(i);
                if (it.Type == BoFormItemTypes.it_FOLDER && it.Visible && (it.Left + it.Width) > maxRight)
                {
                    maxRight = it.Left + it.Width;
                    bestUid = it.UniqueID;
                }
            }
            return bestUid;
        }

        private static void AddFolderTab(Form form, string uid, string caption, string groupWithUid, int width = 85)
        {
            var refItem = form.Items.Item(groupWithUid);
            var item = form.Items.Add(uid, BoFormItemTypes.it_FOLDER);
            item.Top = refItem.Top;
            item.Height = refItem.Height;
            item.Left = refItem.Left + refItem.Width;
            item.Width = width;
            var folder = (Folder)item.Specific;
            folder.Caption = caption;
            folder.GroupWith(groupWithUid);
        }

        private static void AddSectionHeader(Form form, int pane, string uid, string title, int left, int top)
        {
            var item = form.Items.Add(uid, BoFormItemTypes.it_STATIC);
            item.FromPane = pane;
            item.ToPane = pane;
            item.Left = left;
            item.Top = top;
            item.Width = 520;
            item.Height = 15;
            item.TextStyle = 1; // Bold
            ((StaticText)item.Specific).Caption = title;
        }

        private static EditText AddBoundEdit(
            Form form,
            int pane,
            string lblUid,
            string txtUid,
            string caption,
            string udfAlias,
            int left,
            int top,
            bool readOnly = false)
        {
            var lblItem = form.Items.Add(lblUid, BoFormItemTypes.it_STATIC);
            lblItem.FromPane = pane;
            lblItem.ToPane = pane;
            lblItem.Left = left;
            lblItem.Top = top;
            lblItem.Width = 175;
            lblItem.Height = 14;
            ((StaticText)lblItem.Specific).Caption = caption;

            var txtItem = form.Items.Add(txtUid, BoFormItemTypes.it_EDIT);
            txtItem.FromPane = pane;
            txtItem.ToPane = pane;
            txtItem.Left = left + 180;
            txtItem.Top = top;
            txtItem.Width = 130;
            txtItem.Height = 14;
            txtItem.Enabled = !readOnly;

            var edit = (EditText)txtItem.Specific;
            edit.DataBind.SetBound(true, "OIGN", udfAlias);
            return edit;
        }

        private static ComboBox AddBoundCombo(
            Form form,
            int pane,
            string lblUid,
            string cmbUid,
            string caption,
            string udfAlias,
            int left,
            int top)
        {
            var lblItem = form.Items.Add(lblUid, BoFormItemTypes.it_STATIC);
            lblItem.FromPane = pane;
            lblItem.ToPane = pane;
            lblItem.Left = left;
            lblItem.Top = top;
            lblItem.Width = 175;
            lblItem.Height = 14;
            ((StaticText)lblItem.Specific).Caption = caption;

            var cmbItem = form.Items.Add(cmbUid, BoFormItemTypes.it_COMBO_BOX);
            cmbItem.FromPane = pane;
            cmbItem.ToPane = pane;
            cmbItem.Left = left + 180;
            cmbItem.Top = top;
            cmbItem.Width = 130;
            cmbItem.Height = 14;

            var combo = (ComboBox)cmbItem.Specific;
            combo.DataBind.SetBound(true, "OIGN", udfAlias);
            return combo;
        }

        private static int BuildInterferenceMatrix(Form form, int pane, string btnUid, string mtxUid, int left, int top, int height, int width = 640)
        {
            EnsureUserDataSource(form, "udIntLine", BoDataType.dt_SHORT_NUMBER, 5);
            EnsureUserDataSource(form, "udIntMach", BoDataType.dt_SHORT_TEXT, 50);
            EnsureUserDataSource(form, "udIntDeb", BoDataType.dt_SHORT_TEXT, 5);
            EnsureUserDataSource(form, "udIntFin", BoDataType.dt_SHORT_TEXT, 5);
            EnsureUserDataSource(form, "udIntCat", BoDataType.dt_SHORT_TEXT, 25);
            EnsureUserDataSource(form, "udIntLib", BoDataType.dt_SHORT_TEXT, 254);
            EnsureUserDataSource(form, "udIntDur", BoDataType.dt_QUANTITY, 15);
            EnsureUserDataSource(form, "udIntGmao", BoDataType.dt_SHORT_TEXT, 30);

            var btn = form.Items.Add(btnUid, BoFormItemTypes.it_BUTTON);
            btn.FromPane = pane;
            btn.ToPane = pane;
            btn.Left = left;
            btn.Top = top;
            btn.Width = 120;
            btn.Height = 15;
            ((Button)btn.Specific).Caption = "+ Interférence";

            var mtxItem = form.Items.Add(mtxUid, BoFormItemTypes.it_MATRIX);
            mtxItem.FromPane = pane;
            mtxItem.ToPane = pane;
            mtxItem.Left = left;
            mtxItem.Top = top + 18;
            mtxItem.Width = width;
            mtxItem.Height = height;

            var mtx = (Matrix)mtxItem.Specific;
            AddMatrixCol(mtx, "colLine", "#", 25, "udIntLine", BoFormItemTypes.it_EDIT, editable: false);
            AddMatrixCol(mtx, "colMach", "Machine", 95, "udIntMach", BoFormItemTypes.it_EDIT, editable: true);
            AddMatrixCol(mtx, "colDeb", "Début", 45, "udIntDeb", BoFormItemTypes.it_EDIT, editable: true);
            AddMatrixCol(mtx, "colFin", "Fin", 45, "udIntFin", BoFormItemTypes.it_EDIT, editable: true);
            var catCol = AddMatrixCol(mtx, "colCat", "Catégorie", 100, "udIntCat", BoFormItemTypes.it_COMBO_BOX, editable: true);
            catCol.ValidValues.Add("1", "Temps non requis");
            catCol.ValidValues.Add("2", "Panne");
            catCol.ValidValues.Add("3", "Réglage");
            catCol.ValidValues.Add("4", "Changement");
            catCol.ValidValues.Add("5", "Attente");
            catCol.ValidValues.Add("6", "Manque matière");
            AddMatrixCol(mtx, "colLib", "Libellé", 160, "udIntLib", BoFormItemTypes.it_EDIT, editable: true);
            AddMatrixCol(mtx, "colDur", "Durée", 45, "udIntDur", BoFormItemTypes.it_EDIT, editable: false);
            AddMatrixCol(mtx, "colGmao", "N° GMAO", 60, "udIntGmao", BoFormItemTypes.it_EDIT, editable: true);

            return top + 18 + height;
        }

        private static int BuildSiroperieMpMatrix(Form form, int pane, int left, int top, int height, int width = 560)
        {
            EnsureUserDataSource(form, "udMpCode", BoDataType.dt_SHORT_TEXT, 50);
            EnsureUserDataSource(form, "udMpName", BoDataType.dt_SHORT_TEXT, 100);
            EnsureUserDataSource(form, "udMpPlan", BoDataType.dt_QUANTITY, 15);
            EnsureUserDataSource(form, "udMpAct", BoDataType.dt_QUANTITY, 15);
            EnsureUserDataSource(form, "udMpUom", BoDataType.dt_SHORT_TEXT, 20);
            EnsureUserDataSource(form, "udMpLot", BoDataType.dt_SHORT_TEXT, 50);
            EnsureUserDataSource(form, "udMpExp", BoDataType.dt_DATE, 10);

            var btn = form.Items.Add("btnAddMp", BoFormItemTypes.it_BUTTON);
            btn.FromPane = pane;
            btn.ToPane = pane;
            btn.Left = left;
            btn.Top = top;
            btn.Width = 120;
            btn.Height = 15;
            ((Button)btn.Specific).Caption = "+ Matière 1ère";

            var mtxItem = form.Items.Add("mtxSiMp", BoFormItemTypes.it_MATRIX);
            mtxItem.FromPane = pane;
            mtxItem.ToPane = pane;
            mtxItem.Left = left;
            mtxItem.Top = top + 18;
            mtxItem.Width = width;
            mtxItem.Height = height;

            var mtx = (Matrix)mtxItem.Specific;
            AddMatrixCol(mtx, "colMpCd", "Article", 75, "udMpCode", BoFormItemTypes.it_EDIT, editable: true);
            AddMatrixCol(mtx, "colMpNm", "Désignation", 130, "udMpName", BoFormItemTypes.it_EDIT, editable: true);
            AddMatrixCol(mtx, "colMpPl", "Qté Nom.", 65, "udMpPlan", BoFormItemTypes.it_EDIT, editable: false);
            AddMatrixCol(mtx, "colMpAc", "Qté Réelle", 65, "udMpAct", BoFormItemTypes.it_EDIT, editable: true);
            AddMatrixCol(mtx, "colMpUm", "UdM", 40, "udMpUom", BoFormItemTypes.it_EDIT, editable: true);
            AddMatrixCol(mtx, "colMpLt", "N° Lot MP", 90, "udMpLot", BoFormItemTypes.it_EDIT, editable: true);
            AddMatrixCol(mtx, "colMpEx", "Péremption", 75, "udMpExp", BoFormItemTypes.it_EDIT, editable: true);

            return top + 18 + height;
        }

        private static void EnsureUserDataSource(Form form, string uid, BoDataType type, int length)
        {
            try
            {
                form.DataSources.UserDataSources.Add(uid, type, length);
            }
            catch { }
        }

        private static Column AddMatrixCol(
            Matrix mtx,
            string colUid,
            string title,
            int width,
            string udUid,
            BoFormItemTypes colType,
            bool editable)
        {
            var col = mtx.Columns.Add(colUid, colType);
            col.TitleObject.Caption = title;
            col.Width = width;
            col.Editable = editable;
            col.DataBind.SetBound(true, "", udUid);
            return col;
        }

        private static void AddEmptyInterferenceRow(Form form, string mtxUid)
        {
            var mtx = (Matrix)form.Items.Item(mtxUid).Specific;
            mtx.FlushToDataSource();
            int nextLine = mtx.RowCount + 1;
            form.DataSources.UserDataSources.Item("udIntLine").Value = nextLine.ToString(CultureInfo.InvariantCulture);
            form.DataSources.UserDataSources.Item("udIntMach").Value = string.Empty;
            form.DataSources.UserDataSources.Item("udIntDeb").Value = string.Empty;
            form.DataSources.UserDataSources.Item("udIntFin").Value = string.Empty;
            form.DataSources.UserDataSources.Item("udIntCat").Value = "2";
            form.DataSources.UserDataSources.Item("udIntLib").Value = string.Empty;
            form.DataSources.UserDataSources.Item("udIntDur").Value = "0";
            form.DataSources.UserDataSources.Item("udIntGmao").Value = string.Empty;
            mtx.AddRow();
        }

        private static void AddEmptySiropMpRow(Form form)
        {
            var mtx = (Matrix)form.Items.Item("mtxSiMp").Specific;
            mtx.FlushToDataSource();
            form.DataSources.UserDataSources.Item("udMpCode").Value = string.Empty;
            form.DataSources.UserDataSources.Item("udMpName").Value = string.Empty;
            form.DataSources.UserDataSources.Item("udMpPlan").Value = "0";
            form.DataSources.UserDataSources.Item("udMpAct").Value = "0";
            form.DataSources.UserDataSources.Item("udMpUom").Value = "Kg";
            form.DataSources.UserDataSources.Item("udMpLot").Value = string.Empty;
            form.DataSources.UserDataSources.Item("udMpExp").Value = string.Empty;
            mtx.AddRow();
        }

        private static void RefreshInterferenceDurations(Form form, string mtxUid)
        {
            try
            {
                var mtx = (Matrix)form.Items.Item(mtxUid).Specific;
                for (int i = 1; i <= mtx.RowCount; i++)
                {
                    string deb = ((EditText)mtx.Columns.Item("colDeb").Cells.Item(i).Specific).Value?.Trim();
                    string fin = ((EditText)mtx.Columns.Item("colFin").Cells.Item(i).Specific).Value?.Trim();
                    if (TryParseTime(deb, out var tsDeb) && TryParseTime(fin, out var tsFin))
                    {
                        var diff = tsFin - tsDeb;
                        if (diff < TimeSpan.Zero) diff = diff.Add(TimeSpan.FromHours(24));
                        ((EditText)mtx.Columns.Item("colDur").Cells.Item(i).Specific).Value =
                            ((decimal)diff.TotalMinutes).ToString("0.##", CultureInfo.InvariantCulture);
                    }
                }
            }
            catch { }
        }

        private static List<InterferenceRow> ReadInterferencesFromMatrix(Form form)
        {
            string activeMtx = "mtxInterf";
            switch (form.PaneLevel)
            {
                case PaneCo2: activeMtx = "mIntCo2"; break;
                case PanePlasturgie: activeMtx = "mIntPl"; break;
                case PaneBg: activeMtx = "mIntBg"; break;
                case PaneSiroperie: activeMtx = "mIntSir"; break;
            }

            var list = new List<InterferenceRow>();
            try
            {
                var mtx = (Matrix)form.Items.Item(activeMtx).Specific;
                for (int i = 1; i <= mtx.RowCount; i++)
                {
                    string mach = ((EditText)mtx.Columns.Item("colMach").Cells.Item(i).Specific).Value?.Trim() ?? string.Empty;
                    string deb = ((EditText)mtx.Columns.Item("colDeb").Cells.Item(i).Specific).Value?.Trim();
                    string fin = ((EditText)mtx.Columns.Item("colFin").Cells.Item(i).Specific).Value?.Trim();
                    string catRaw = ((ComboBox)mtx.Columns.Item("colCat").Cells.Item(i).Specific).Selected?.Value ?? "2";
                    string lib = ((EditText)mtx.Columns.Item("colLib").Cells.Item(i).Specific).Value?.Trim() ?? string.Empty;
                    string gmao = ((EditText)mtx.Columns.Item("colGmao").Cells.Item(i).Specific).Value?.Trim() ?? string.Empty;

                    if (string.IsNullOrEmpty(mach) && string.IsNullOrEmpty(lib)) continue;

                    TryParseTime(deb, out var tsDeb);
                    TryParseTime(fin, out var tsFin);
                    int.TryParse(catRaw, out int catInt);
                    var cat = Enum.IsDefined(typeof(InterferenceCategory), catInt)
                        ? (InterferenceCategory)catInt
                        : InterferenceCategory.Panne;

                    list.Add(new InterferenceRow
                    {
                        LineNum = i,
                        Machine = mach,
                        StartTime = tsDeb,
                        EndTime = tsFin,
                        Category = cat,
                        Label = lib,
                        GmaoCallNumber = gmao
                    });
                }
            }
            catch { }
            return list;
        }

        private static List<SiroperieMaterialLine> ReadSiroperieMpFromMatrix(Form form)
        {
            var list = new List<SiroperieMaterialLine>();
            try
            {
                var mtx = (Matrix)form.Items.Item("mtxSiMp").Specific;
                for (int i = 1; i <= mtx.RowCount; i++)
                {
                    string code = ((EditText)mtx.Columns.Item("colMpCd").Cells.Item(i).Specific).Value?.Trim() ?? string.Empty;
                    if (string.IsNullOrEmpty(code)) continue;

                    string name = ((EditText)mtx.Columns.Item("colMpNm").Cells.Item(i).Specific).Value?.Trim() ?? string.Empty;
                    decimal plan = ParseDecimal(((EditText)mtx.Columns.Item("colMpPl").Cells.Item(i).Specific).Value);
                    decimal act = ParseDecimal(((EditText)mtx.Columns.Item("colMpAc").Cells.Item(i).Specific).Value);
                    string uom = ((EditText)mtx.Columns.Item("colMpUm").Cells.Item(i).Specific).Value?.Trim() ?? "Kg";
                    string lot = ((EditText)mtx.Columns.Item("colMpLt").Cells.Item(i).Specific).Value?.Trim() ?? string.Empty;
                    string expRaw = ((EditText)mtx.Columns.Item("colMpEx").Cells.Item(i).Specific).Value?.Trim();

                    DateTime? exp = DateTime.TryParseExact(expRaw, "yyyyMMdd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt)
                        ? (DateTime?)dt
                        : null;

                    list.Add(new SiroperieMaterialLine
                    {
                        ItemCode = code,
                        ItemName = name,
                        PlannedQty = plan,
                        ActualQty = act,
                        UnitOfMeasure = uom,
                        BatchReference = lot,
                        ExpiryDate = exp
                    });
                }
            }
            catch { }
            return list;
        }

        private void LoadMatricesForDocument(Form form)
        {
            try
            {
                var ds = form.DataSources.DBDataSources.Item("OIGN");
                int docEntry = ParseInt(ds.GetValue("DocEntry", 0));

                var interferences = docEntry > 0 ? _repository.GetInterferencesByOign(docEntry) : new List<InterferenceRow>();
                foreach (string mtxUid in new[] { "mtxInterf", "mIntCo2", "mIntPl", "mIntBg", "mIntSir" })
                {
                    var mtxInt = (Matrix)form.Items.Item(mtxUid).Specific;
                    mtxInt.Clear();
                    foreach (var row in interferences)
                    {
                        form.DataSources.UserDataSources.Item("udIntLine").Value = row.LineNum.ToString(CultureInfo.InvariantCulture);
                        form.DataSources.UserDataSources.Item("udIntMach").Value = row.Machine;
                        form.DataSources.UserDataSources.Item("udIntDeb").Value = row.StartTime.ToString(@"hh\:mm");
                        form.DataSources.UserDataSources.Item("udIntFin").Value = row.EndTime.ToString(@"hh\:mm");
                        form.DataSources.UserDataSources.Item("udIntCat").Value = ((int)row.Category).ToString(CultureInfo.InvariantCulture);
                        form.DataSources.UserDataSources.Item("udIntLib").Value = row.Label;
                        form.DataSources.UserDataSources.Item("udIntDur").Value = row.DurationMinutes.ToString("0.##", CultureInfo.InvariantCulture);
                        form.DataSources.UserDataSources.Item("udIntGmao").Value = row.GmaoCallNumber;
                        mtxInt.AddRow();
                    }
                }

                var mtxMp = (Matrix)form.Items.Item("mtxSiMp").Specific;
                mtxMp.Clear();
                List<SiroperieMaterialLine> mpRows = docEntry > 0
                    ? _repository.GetSiroperieMaterialsByOign(docEntry)
                    : new List<SiroperieMaterialLine>();

                if (mpRows.Count == 0)
                {
                    var ign1 = form.DataSources.DBDataSources.Item("IGN1");
                    string itemCode = ign1.GetValue("ItemCode", 0)?.Trim();
                    decimal qty = ParseDecimal(ign1.GetValue("Quantity", 0));
                    if (!string.IsNullOrEmpty(itemCode))
                    {
                        mpRows = _repository.GetSyrupBomMaterials(itemCode, qty > 0 ? qty : 1m);
                    }
                }

                foreach (var mp in mpRows)
                {
                    form.DataSources.UserDataSources.Item("udMpCode").Value = mp.ItemCode;
                    form.DataSources.UserDataSources.Item("udMpName").Value = mp.ItemName;
                    form.DataSources.UserDataSources.Item("udMpPlan").Value = mp.PlannedQty.ToString("0.##", CultureInfo.InvariantCulture);
                    form.DataSources.UserDataSources.Item("udMpAct").Value = mp.ActualQty.ToString("0.##", CultureInfo.InvariantCulture);
                    form.DataSources.UserDataSources.Item("udMpUom").Value = mp.UnitOfMeasure;
                    form.DataSources.UserDataSources.Item("udMpLot").Value = mp.BatchReference;
                    form.DataSources.UserDataSources.Item("udMpExp").Value = mp.ExpiryDate?.ToString("yyyyMMdd") ?? string.Empty;
                    mtxMp.AddRow();
                }
            }
            catch { }
        }

        private void PersistMatricesToUdt(Form form, int docEntry)
        {
            var interferences = ReadInterferencesFromMatrix(form);
            if (interferences.Count > 0)
            {
                var utInt = _sboCompany.UserTables.Item("GAS_SP_INTERF");
                try
                {
                    foreach (var row in interferences)
                    {
                        utInt.UserFields.Fields.Item("U_OIGN_ENTRY").Value = docEntry;
                        utInt.UserFields.Fields.Item("U_LINE_NUM").Value = row.LineNum;
                        utInt.UserFields.Fields.Item("U_MACHINE").Value = row.Machine;
                        utInt.UserFields.Fields.Item("U_HEURE_DEB").Value = row.StartTime.ToString(@"hh\:mm");
                        utInt.UserFields.Fields.Item("U_HEURE_FIN").Value = row.EndTime.ToString(@"hh\:mm");
                        utInt.UserFields.Fields.Item("U_CATEGORIE").Value = MapCategoryCode(row.Category);
                        utInt.UserFields.Fields.Item("U_LIBELLE").Value = row.Label;
                        utInt.UserFields.Fields.Item("U_DUREE_MIN").Value = (double)row.DurationMinutes;
                        utInt.UserFields.Fields.Item("U_NUM_GMAO").Value = row.GmaoCallNumber;
                        utInt.Add();
                    }
                }
                finally
                {
                    Marshal.ReleaseComObject(utInt);
                }
            }

            var mpLines = ReadSiroperieMpFromMatrix(form);
            if (mpLines.Count > 0)
            {
                var utMp = _sboCompany.UserTables.Item("GAS_SP_SIROP_MP");
                try
                {
                    int lineNum = 1;
                    foreach (var mp in mpLines)
                    {
                        utMp.UserFields.Fields.Item("U_OIGN_ENTRY").Value = docEntry;
                        utMp.UserFields.Fields.Item("U_LINE_NUM").Value = lineNum++;
                        utMp.UserFields.Fields.Item("U_ITEM_CODE").Value = mp.ItemCode;
                        utMp.UserFields.Fields.Item("U_ITEM_NAME").Value = mp.ItemName;
                        utMp.UserFields.Fields.Item("U_PLANNED_QTY").Value = (double)mp.PlannedQty;
                        utMp.UserFields.Fields.Item("U_ACTUAL_QTY").Value = (double)mp.ActualQty;
                        utMp.UserFields.Fields.Item("U_UOM").Value = mp.UnitOfMeasure;
                        utMp.UserFields.Fields.Item("U_LOT_REF").Value = mp.BatchReference;
                        if (mp.ExpiryDate.HasValue)
                            utMp.UserFields.Fields.Item("U_EXP_DATE").Value = mp.ExpiryDate.Value;
                        utMp.Add();
                    }
                }
                finally
                {
                    Marshal.ReleaseComObject(utMp);
                }
            }
        }

        private static string MapCategoryCode(InterferenceCategory cat)
        {
            switch (cat)
            {
                case InterferenceCategory.TempsNonRequis: return "TEMPS_NON_REQUIS";
                case InterferenceCategory.Panne: return "PANNE";
                case InterferenceCategory.Reglage: return "REGLAGE";
                case InterferenceCategory.Changement: return "CHANGEMENT";
                case InterferenceCategory.Attente: return "ATTENTE";
                case InterferenceCategory.ManqueMatiere: return "MANQUE_MATIERE";
                default: return "PANNE";
            }
        }

        private static int ExtractDocEntryFromObjectKey(string objectKeyXml)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(objectKeyXml)) return 0;
                var xml = new XmlDocument();
                xml.LoadXml(objectKeyXml);
                var node = xml.SelectSingleNode("//DocEntry");
                return node != null && int.TryParse(node.InnerText, out int id) ? id : 0;
            }
            catch { return 0; }
        }

        private static bool TryParseTime(string raw, out TimeSpan ts)
        {
            ts = TimeSpan.Zero;
            if (string.IsNullOrWhiteSpace(raw)) return false;
            return TimeSpan.TryParseExact(raw.Trim(), @"hh\:mm", CultureInfo.InvariantCulture, out ts)
                || TimeSpan.TryParse(raw.Trim(), out ts);
        }

        private static bool ItemExists(Form form, string itemUid)
        {
            try
            {
                var _ = form.Items.Item(itemUid);
                return true;
            }
            catch
            {
                return false;
            }
        }

        private static void SetItemVisible(Form form, string itemUid, bool visible)
        {
            try { form.Items.Item(itemUid).Visible = visible; } catch { }
        }

        private static void TrySetCaption(Form form, string itemUid, string caption)
        {
            try { ((StaticText)form.Items.Item(itemUid).Specific).Caption = caption; } catch { }
        }

        private static DateTime ParseSapDate(string sapYyyyMmDd) =>
            DateTime.TryParseExact(sapYyyyMmDd?.Trim(), "yyyyMMdd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt)
                ? dt
                : DateTime.Today;

        private static decimal ParseDecimal(string raw) =>
            decimal.TryParse(raw?.Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out var v) ? v : 0m;

        private static decimal? ParseNullableDecimal(string raw) =>
            decimal.TryParse(raw?.Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out var v) ? (decimal?)v : null;

        private static int ParseInt(string raw) =>
            int.TryParse(raw?.Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out var v) ? v : 0;

        private static int? ParseNullableInt(string raw) =>
            int.TryParse(raw?.Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out var v) ? (int?)v : null;

        private static ShiftType? ParseShift(string raw)
        {
            if (int.TryParse(raw?.Trim(), out int code) && Enum.IsDefined(typeof(ShiftType), code))
                return (ShiftType)code;
            return null;
        }

        private static PlasturgieProductType? ParsePlasturgieType(string raw)
        {
            switch ((raw ?? string.Empty).Trim().ToUpperInvariant())
            {
                case "PREFORME": return PlasturgieProductType.Preforme;
                case "BOUCHON": return PlasturgieProductType.Bouchon;
                default: return null;
            }
        }

        private static StorageType? ParseStorageType(string raw)
        {
            switch ((raw ?? string.Empty).Trim().ToUpperInvariant())
            {
                case "CARTON": return StorageType.Carton;
                case "CAISSE": return StorageType.Caisse;
                case "BIGBAG": return StorageType.BigBag;
                default: return null;
            }
        }

        private static SyrupType? ParseSyrupType(string raw)
        {
            switch ((raw ?? string.Empty).Trim().ToUpperInvariant())
            {
                case "SIMPLE": return SyrupType.Simple;
                case "COMPOSE": return SyrupType.Compose;
                default: return null;
            }
        }
    }
}
