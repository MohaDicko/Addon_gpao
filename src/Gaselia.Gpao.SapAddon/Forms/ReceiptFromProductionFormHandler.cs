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
    /// Implémente les onglets dédiés (RG-SP-10/11), les champs de saisie et calculés par unité,
    /// les recalculs temps réel (RG-SP-07..09, 12..18) et la validation bloquante au clic sur OK (RG-SP-01..06, 12..17).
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

        private readonly Application _sboApp;
        private readonly Company _sboCompany;
        private readonly HanaProductionRepository _repository;
        private readonly TabVisibilityService _visibilityService;
        private readonly ProductionCalculationService _calculationService;
        private readonly ProductionValidationService _validationService;

        public ReceiptFromProductionFormHandler(
            Application sboApp,
            Company sboCompany,
            HanaProductionRepository repository,
            TabVisibilityService visibilityService,
            ProductionCalculationService calculationService,
            ProductionValidationService validationService)
        {
            _sboApp = sboApp;
            _sboCompany = sboCompany;
            _repository = repository;
            _visibilityService = visibilityService;
            _calculationService = calculationService;
            _validationService = validationService;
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
                    case "btnAddInt": AddEmptyInterferenceRow(form); return;
                    case "btnAddMp": AddEmptySiropMpRow(form); return;
                }
            }

            // Recalcul automatique sur modification Quart, Date document, Quantité Contenu, Stockage, Compteurs ou Matrices
            if (!pVal.BeforeAction &&
                (pVal.EventType == BoEventTypes.et_COMBO_SELECT || pVal.EventType == BoEventTypes.et_LOST_FOCUS))
            {
                if (IsRecalculationTriggerItem(pVal.ItemUID))
                {
                    var form = _sboApp.Forms.Item(formUid);
                    if (pVal.ItemUID == "mtxInterf")
                    {
                        RefreshInterferenceDurations(form);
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
            if (boInfo.BeforeAction || !boInfo.ActionSuccess) return;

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
            form.Freeze(true);
            try
            {
                string anchorTabUid = FindLastFolderUid(form, "1320002137");
                AddFolderTab(form, "tabSP", "Suivi Production", anchorTabUid);
                AddFolderTab(form, "tabCO2", "CO₂", "tabSP");
                AddFolderTab(form, "tabPL", "Plasturgie", "tabCO2");
                AddFolderTab(form, "tabBG", "BG", "tabPL");
                AddFolderTab(form, "tabCOND", "Conditionnement", "tabBG");
                AddFolderTab(form, "tabSIR", "Siroperie", "tabCOND");

                // Point d'ancrage sous la zone d'onglets (référence : matrice Contenu UID "13")
                int baseTop = 105;
                int leftCol1 = 15;
                int leftCol2 = 320;
                try
                {
                    var matrix = form.Items.Item("13");
                    baseTop = matrix.Top + 4;
                    leftCol1 = matrix.Left;
                    leftCol2 = matrix.Left + 310;
                }
                catch { /* Fallback coordonnées par défaut */ }

                BuildCommonTab(form, baseTop, leftCol1, leftCol2);
                BuildCo2Tab(form, baseTop, leftCol1, leftCol2);
                BuildPlasturgieTab(form, baseTop, leftCol1, leftCol2);
                BuildBgTab(form, baseTop, leftCol1, leftCol2);
                BuildSiroperieTab(form, baseTop, leftCol1, leftCol2);
            }
            finally
            {
                form.Freeze(false);
            }
        }

        private void BuildCommonTab(Form form, int top, int col1, int col2)
        {
            const int p = PaneSuiviProd;
            int r = 0;

            AddBoundEdit(form, p, "lblEquipe", "txtEquipe", "Équipe", "U_GAS_EQUIPE", col1, top + r * 18);
            AddBoundEdit(form, p, "lblCadOp", "txtCadOp", "Cadence Opératoire", "U_GAS_CADENCE_OP", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblChefEq", "txtChefEq", "Code Chef Équipe", "U_GAS_CHEF_EQ", col1, top + r * 18);
            AddBoundEdit(form, p, "lblNbMoules", "txtNbMoules", "Nb Moule Fonctionnel", "U_GAS_NB_MOULES", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblNomChef", "txtNomChef", "Nom Chef Équipe", "U_GAS_NOM_CHEF", col1, top + r * 18);
            AddBoundEdit(form, p, "lblNbVannes", "txtNbVannes", "Nb Vanne Fonctionnelle", "U_GAS_NB_VANNES", col2, top + r * 18);
            r++;

            var cmbQuart = AddBoundCombo(form, p, "lblQuart", "cmbQuart", "Quart", "U_GAS_QUART", col1, top + r * 18);
            PopulateShiftCombo(cmbQuart, ProductionUnitType.Conditionnement);
            AddBoundEdit(form, p, "lblPrefCharg", "txtPrefCharg", "Préforme chargée", "U_GAS_PREF_CHARG", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblDateDeb", "txtDateDeb", "Date Début", "U_GAS_DATE_DEB", col1, top + r * 18, readOnly: true);
            AddBoundEdit(form, p, "lblPrefSouf", "txtPrefSouf", "Préforme Soufflée", "U_GAS_PREF_SOUF", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblHeureDeb", "txtHeureDeb", "Heure Début", "U_GAS_HEURE_DEB", col1, top + r * 18, readOnly: true);
            AddBoundEdit(form, p, "lblPrefConso", "txtPrefConso", "Préforme Conso. Compteur", "U_GAS_PREF_CONSO", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblDateFin", "txtDateFin", "Date Fin", "U_GAS_DATE_FIN", col1, top + r * 18, readOnly: true);
            AddBoundEdit(form, p, "lblBtleSout", "txtBtleSout", "Bouteille Soutirée", "U_GAS_BTLE_SOUT", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblHeureFin", "txtHeureFin", "Heure Fin", "U_GAS_HEURE_FIN", col1, top + r * 18, readOnly: true);
            AddBoundEdit(form, p, "lblBlocPk", "txtBlocPk", "Blocage Produit (Pack)", "U_GAS_BLOCAGE_PK", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblTotConf", "txtTotConf", "Total Conforme (Pack)", "U_GAS_TOT_CONF_PK", col1, top + r * 18, readOnly: true);
            AddBoundEdit(form, p, "lblEcartPk", "txtEcartPk", "Écart Conditionnement", "U_GAS_ECART_PK", col2, top + r * 18, readOnly: true);
            r++;

            // Indicateurs TRS / TRG (RG-SP-18)
            AddBoundEdit(form, p, "lblTpsOuv", "txtTpsOuv", "Temps ouverture (Min)", "U_GAS_TPS_OUV", col1, top + r * 18, readOnly: true);
            AddBoundEdit(form, p, "lblTrs", "txtTrs", "TRS (%)", "U_GAS_TRS", col2, top + r * 18, readOnly: true);
            r++;

            AddBoundEdit(form, p, "lblTpsArr", "txtTpsArr", "Temps arrêt total (Min)", "U_GAS_TPS_ARR", col1, top + r * 18, readOnly: true);
            AddBoundEdit(form, p, "lblTrg", "txtTrg", "TRG (%)", "U_GAS_TRG", col2, top + r * 18, readOnly: true);
            r++;

            AddBoundEdit(form, p, "lblTpsUtile", "txtTpsUtile", "Temps utile (Min)", "U_GAS_TPS_UTILE", col1, top + r * 18, readOnly: true);
            AddBoundEdit(form, p, "lblDebitBon", "txtDebitBon", "Débit bon (u/h)", "U_GAS_DEBIT_BON", col2, top + r * 18, readOnly: true);
            r++;

            BuildInterferenceMatrix(form, p, col1, top + r * 18 + 4);
        }

        private void BuildCo2Tab(Form form, int top, int col1, int col2)
        {
            const int p = PaneCo2;
            AddBoundEdit(form, p, "lblCo2Deb", "txtCo2Deb", "Qté début production", "U_GAS_CO2_QTE_DEB", col1, top);
            AddBoundEdit(form, p, "lblCo2Prd", "txtCo2Prd", "Quantité produite", "U_GAS_CO2_QTE_PRD", col2, top, readOnly: true);

            AddBoundEdit(form, p, "lblCo2Fin", "txtCo2Fin", "Qté fin production", "U_GAS_CO2_QTE_FIN", col1, top + 18);
            AddBoundEdit(form, p, "lblCo2Stk", "txtCo2Stk", "Quantité stockée", "U_GAS_CO2_QTE_STK", col2, top + 18, readOnly: true);

            AddBoundEdit(form, p, "lblCo2Cyc", "txtCo2Cyc", "Cycle de production", "U_GAS_CO2_CYCLE", col1, top + 36);
        }

        private void BuildPlasturgieTab(Form form, int top, int col1, int col2)
        {
            const int p = PanePlasturgie;
            int r = 0;

            var cmbType = AddBoundCombo(form, p, "lblPlType", "cmbPlType", "Type", "U_GAS_PL_TYPE", col1, top + r * 18);
            cmbType.ValidValues.Add("PREFORME", "Préforme");
            cmbType.ValidValues.Add("BOUCHON", "Bouchon");
            AddBoundEdit(form, p, "lblPlQteU", "txtPlQteU", "Qté par unité", "U_GAS_PL_QTE_UNIT", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblPlCoul", "txtPlCoul", "Couleur", "U_GAS_PL_COULEUR", col1, top + r * 18);
            AddBoundEdit(form, p, "lblPlDeb", "txtPlDeb", "N° 1ère unité", "U_GAS_PL_NUM_DEB", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblPlGram", "txtPlGram", "Grammage", "U_GAS_PL_GRAMMAGE", col1, top + r * 18);
            AddBoundEdit(form, p, "lblPlFin", "txtPlFin", "N° dernière unité", "U_GAS_PL_NUM_FIN", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblPlLot", "txtPlLot", "N° lot matière", "U_GAS_PL_LOT_MAT", col1, top + r * 18);
            AddBoundEdit(form, p, "lblPlNb", "txtPlNb", "Nb unités", "U_GAS_PL_NB_UNIT", col2, top + r * 18, readOnly: true);
            r++;

            var cmbStock = AddBoundCombo(form, p, "lblPlStock", "cmbPlStock", "Stockage", "U_GAS_PL_STOCKAGE", col1, top + r * 18);
            cmbStock.ValidValues.Add("CARTON", "Carton");
            cmbStock.ValidValues.Add("CAISSE", "Caisse");
            cmbStock.ValidValues.Add("BIGBAG", "Big bag");
            AddBoundEdit(form, p, "lblPlPrd", "txtPlPrd", "Quantité produite", "U_GAS_PL_QTE_PRD", col2, top + r * 18, readOnly: true);
            r++;

            AddBoundEdit(form, p, "lblPlCad", "txtPlCad", "Cadence opératoire", "U_GAS_PL_CADENCE", col1, top + r * 18);
            AddBoundEdit(form, p, "lblPlQteFin", "txtPlQteFin", "Qté fin production", "U_GAS_PL_QTE_FIN", col2, top + r * 18, readOnly: true);
            r++;

            AddBoundEdit(form, p, "lblPlCptD", "txtPlCptD", "Compteur début", "U_GAS_PL_CPT_DEB", col1, top + r * 18);
            AddBoundEdit(form, p, "lblPlCptF", "txtPlCptF", "Compteur fin", "U_GAS_PL_CPT_FIN", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblPlPurge", "txtPlPurge", "Purge matière (Kg)", "U_GAS_PL_PURGE_KG", col1, top + r * 18);
            AddBoundEdit(form, p, "lblPlTrie", "txtPlTrie", "Produit trié (Kg)", "U_GAS_PL_TRIE_KG", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblPlDech", "txtPlDech", "Déchet (Kg)", "U_GAS_PL_DECHET_KG", col1, top + r * 18);
            AddBoundEdit(form, p, "lblPlSilo", "txtPlSilo", "Quantité silo (Kg)", "U_GAS_PL_SILO_KG", col2, top + r * 18);
        }

        private void BuildBgTab(Form form, int top, int col1, int col2)
        {
            const int p = PaneBg;
            int r = 0;

            AddBoundEdit(form, p, "lblBgLigne", "txtBgLigne", "Ligne", "U_GAS_BG_LIGNE", col1, top + r * 18);
            AddBoundEdit(form, p, "lblBgFormat", "txtBgFormat", "Format", "U_GAS_BG_FORMAT", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblBgJour", "txtBgJour", "Jour", "U_GAS_BG_JOUR", col1, top + r * 18, readOnly: true);
            AddBoundEdit(form, p, "lblBgPrefT", "txtBgPrefT", "Type préforme", "U_GAS_BG_PREF_TYP", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblBgCode", "txtBgCode", "Code Production", "U_GAS_BG_CODE_PRD", col1, top + r * 18);
            AddBoundEdit(form, p, "lblBgBoucT", "txtBgBoucT", "Type bouchon", "U_GAS_BG_BOUC_TYP", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblBgProd", "txtBgProd", "Produit", "U_GAS_BG_PRODUIT", col1, top + r * 18, readOnly: true);
            AddBoundEdit(form, p, "lblBgLot", "txtBgLot", "N° de Lot", "U_GAS_BG_LOT", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblBgCad", "txtBgCad", "Cadence (btle/h)", "U_GAS_BG_CADENCE", col1, top + r * 18);
            AddBoundEdit(form, p, "lblBgMoules", "txtBgMoules", "Nb moules", "U_GAS_BG_MOULES", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblBgVannes", "txtBgVannes", "Nb vannes", "U_GAS_BG_VANNES", col1, top + r * 18);
            AddBoundEdit(form, p, "lblBgCont", "txtBgCont", "Contenu net (ml)", "U_GAS_BG_CONT_ML", col2, top + r * 18, readOnly: true);
            r++;

            AddBoundEdit(form, p, "lblBgPal", "txtBgPal", "Total Palette", "U_GAS_BG_PALETTES", col1, top + r * 18);
            AddBoundEdit(form, p, "lblBgRebut", "txtBgRebut", "Rebut prod. (Btle)", "U_GAS_BG_REBUT", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblBgVrac", "txtBgVrac", "Pack vrac", "U_GAS_BG_VRAC", col1, top + r * 18);
            AddBoundEdit(form, p, "lblBgTotPk", "txtBgTotPk", "Total Pack", "U_GAS_BG_TOT_PK", col2, top + r * 18, readOnly: true);
            r++;

            AddBoundEdit(form, p, "lblBgLabo", "txtBgLabo", "Échant. Labo (Btle)", "U_GAS_BG_LABO", col1, top + r * 18);
            AddBoundEdit(form, p, "lblBgPrefC", "txtBgPrefC", "Préforme conso. (u)", "U_GAS_BG_PREF_CONSO", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblBgBoucC", "txtBgBoucC", "Bouchon conso. (u)", "U_GAS_BG_BOUC_CONSO", col1, top + r * 18);
            AddBoundEdit(form, p, "lblBgCo2", "txtBgCo2", "CO2 conso. (Kg)", "U_GAS_BG_CO2_KG", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblBgEtiqC", "txtBgEtiqC", "Étiquette conso. (u)", "U_GAS_BG_ETIQ_CONSO", col1, top + r * 18);
            AddBoundEdit(form, p, "lblBgFilmR", "txtBgFilmR", "Film rétract. (Kg)", "U_GAS_BG_FILM_RET", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblBgBois", "txtBgBois", "Boisson soutirée (L)", "U_GAS_BG_BOIS_L", col1, top + r * 18);
            AddBoundEdit(form, p, "lblBgFilmE", "txtBgFilmE", "Film étirable (Kg)", "U_GAS_BG_FILM_ETI", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblBgColle", "txtBgColle", "Colle conso. (u)", "U_GAS_BG_COLLE_U", col1, top + r * 18);
            AddBoundEdit(form, p, "lblBgDecP", "txtBgDecP", "Déchet Préformes (Kg)", "U_GAS_BG_DEC_PREF", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblBgDecB", "txtBgDecB", "Déchet Bouteilles (Kg)", "U_GAS_BG_DEC_BVID", col1, top + r * 18);
            AddBoundEdit(form, p, "lblBgDecC", "txtBgDecC", "Déchet Bouchons (Kg)", "U_GAS_BG_DEC_BOUC", col2, top + r * 18);
        }

        private void BuildSiroperieTab(Form form, int top, int col1, int col2)
        {
            const int p = PaneSiroperie;
            int r = 0;

            AddBoundEdit(form, p, "lblSiCuve", "txtSiCuve", "N° de cuve", "U_GAS_SI_CUVE", col1, top + r * 18);
            AddBoundEdit(form, p, "lblSiLot", "txtSiLot", "N° de lot sirop", "U_GAS_SI_LOT", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblSiProd", "txtSiProd", "Produit", "U_GAS_SI_PRODUIT", col1, top + r * 18, readOnly: true);
            var cmbType = AddBoundCombo(form, p, "lblSiType", "cmbSiType", "Type de sirop", "U_GAS_SI_TYPE", col2, top + r * 18);
            cmbType.ValidValues.Add("SIMPLE", "Simple");
            cmbType.ValidValues.Add("COMPOSE", "Composé");
            r++;

            AddBoundEdit(form, p, "lblSiTech", "txtSiTech", "Technicien", "U_GAS_SI_TECH", col1, top + r * 18);
            AddBoundEdit(form, p, "lblSiEq", "txtSiEq", "Équipe fabrication", "U_GAS_SI_EQUIPE", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblSiSucre", "txtSiSucre", "Sucre conso. (Kg)", "U_GAS_SI_SUCRE", col1, top + r * 18);
            AddBoundEdit(form, p, "lblSiAcid", "txtSiAcid", "Acidifiant (Kg)", "U_GAS_SI_ACID", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblSiEau", "txtSiEau", "Eau traitée (L)", "U_GAS_SI_EAU_TR", col1, top + r * 18);
            AddBoundEdit(form, p, "lblSiCons", "txtSiCons", "Conservateur (Kg)", "U_GAS_SI_CONS", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblSiConc", "txtSiConc", "Concentré/Arôme (Kg)", "U_GAS_SI_CONC", col1, top + r * 18);
            AddBoundEdit(form, p, "lblSiColor", "txtSiColor", "Colorant (Kg)", "U_GAS_SI_COLOR", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblSiBrixS", "txtSiBrixS", "Brix sirop simple", "U_GAS_SI_BRIX_S", col1, top + r * 18);
            AddBoundEdit(form, p, "lblSiTemp", "txtSiTemp", "Temp. dissolution (°C)", "U_GAS_SI_TEMP_DIS", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblSiBrixF", "txtSiBrixF", "Brix sirop fini", "U_GAS_SI_BRIX_F", col1, top + r * 18);
            AddBoundEdit(form, p, "lblSiTpsD", "txtSiTpsD", "Temps dissolution (Min)", "U_GAS_SI_TPS_DIS", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblSiPh", "txtSiPh", "pH sirop fini", "U_GAS_SI_PH", col1, top + r * 18);
            AddBoundEdit(form, p, "lblSiDens", "txtSiDens", "Densité (kg/L)", "U_GAS_SI_DENSITE", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblSiVolS", "txtSiVolS", "Vol. sirop simple (L)", "U_GAS_SI_VOL_SIMP", col1, top + r * 18);
            AddBoundEdit(form, p, "lblSiVolTr", "txtSiVolTr", "Volume transféré (L)", "U_GAS_SI_VOL_TR", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblSiEauD", "txtSiEauD", "Eau dilution (L)", "U_GAS_SI_VOL_DIL", col1, top + r * 18);
            AddBoundEdit(form, p, "lblSiVolRes", "txtSiVolRes", "Vol. résiduel cuve (L)", "U_GAS_SI_VOL_RES", col2, top + r * 18);
            r++;

            AddBoundEdit(form, p, "lblSiVolF", "txtSiVolF", "Volume sirop fini (L)", "U_GAS_SI_VOL_FIN", col1, top + r * 18);
            AddBoundEdit(form, p, "lblSiPert", "txtSiPert", "Pertes et purges (L)", "U_GAS_SI_PERTES", col2, top + r * 18);
            r++;

            BuildSiroperieMpMatrix(form, p, col1, top + r * 18 + 4);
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
                var cmbQuart = (ComboBox)form.Items.Item("cmbQuart").Specific;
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
                TrySetCaption(form, "lblPlDeb", labels.FirstLabel);
                TrySetCaption(form, "lblPlFin", labels.LastLabel);
                TrySetCaption(form, "lblPlNb", labels.CountLabel);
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

        private static bool IsRecalculationTriggerItem(string itemUid) =>
            itemUid == "13" || itemUid == "9" || itemUid == "10" || // Matrix Contenu / Dates document
            itemUid == "cmbQuart" || itemUid == "txtBtleSout" || itemUid == "mtxInterf" ||
            itemUid == "cmbPlStock" || itemUid == "txtPlDeb" || itemUid == "txtPlFin" || itemUid == "txtPlQteU" ||
            itemUid == "txtCo2Deb" || itemUid == "txtCo2Fin" ||
            itemUid == "txtBgPal" || itemUid == "txtBgVrac" || itemUid == "txtBgLabo" || itemUid == "txtBgRebut" ||
            itemUid == "txtSiVolS" || itemUid == "txtSiEauD" || itemUid == "txtSiPert";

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

        private static void AddFolderTab(Form form, string uid, string caption, string groupWithUid)
        {
            var refItem = form.Items.Item(groupWithUid);
            var item = form.Items.Add(uid, BoFormItemTypes.it_FOLDER);
            item.Top = refItem.Top;
            item.Height = refItem.Height;
            item.Left = refItem.Left + refItem.Width;
            item.Width = 95;
            var folder = (Folder)item.Specific;
            folder.Caption = caption;
            folder.GroupWith(groupWithUid);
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
            lblItem.Width = 145;
            lblItem.Height = 14;
            ((StaticText)lblItem.Specific).Caption = caption;

            var txtItem = form.Items.Add(txtUid, BoFormItemTypes.it_EDIT);
            txtItem.FromPane = pane;
            txtItem.ToPane = pane;
            txtItem.Left = left + 150;
            txtItem.Top = top;
            txtItem.Width = 135;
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
            lblItem.Width = 145;
            lblItem.Height = 14;
            ((StaticText)lblItem.Specific).Caption = caption;

            var cmbItem = form.Items.Add(cmbUid, BoFormItemTypes.it_COMBO_BOX);
            cmbItem.FromPane = pane;
            cmbItem.ToPane = pane;
            cmbItem.Left = left + 150;
            cmbItem.Top = top;
            cmbItem.Width = 135;
            cmbItem.Height = 14;

            var combo = (ComboBox)cmbItem.Specific;
            combo.DataBind.SetBound(true, "OIGN", udfAlias);
            return combo;
        }

        private static void BuildInterferenceMatrix(Form form, int pane, int left, int top)
        {
            EnsureUserDataSource(form, "udIntLine", BoDataType.dt_SHORT_NUMBER, 5);
            EnsureUserDataSource(form, "udIntMach", BoDataType.dt_SHORT_TEXT, 50);
            EnsureUserDataSource(form, "udIntDeb", BoDataType.dt_SHORT_TEXT, 5);
            EnsureUserDataSource(form, "udIntFin", BoDataType.dt_SHORT_TEXT, 5);
            EnsureUserDataSource(form, "udIntCat", BoDataType.dt_SHORT_TEXT, 25);
            EnsureUserDataSource(form, "udIntLib", BoDataType.dt_SHORT_TEXT, 254);
            EnsureUserDataSource(form, "udIntDur", BoDataType.dt_QUANTITY, 15);
            EnsureUserDataSource(form, "udIntGmao", BoDataType.dt_SHORT_TEXT, 30);

            var btn = form.Items.Add("btnAddInt", BoFormItemTypes.it_BUTTON);
            btn.FromPane = pane;
            btn.ToPane = pane;
            btn.Left = left;
            btn.Top = top;
            btn.Width = 120;
            btn.Height = 16;
            ((Button)btn.Specific).Caption = "+ Interférence";

            var mtxItem = form.Items.Add("mtxInterf", BoFormItemTypes.it_MATRIX);
            mtxItem.FromPane = pane;
            mtxItem.ToPane = pane;
            mtxItem.Left = left;
            mtxItem.Top = top + 20;
            mtxItem.Width = 595;
            mtxItem.Height = 95;

            var mtx = (Matrix)mtxItem.Specific;
            AddMatrixCol(mtx, "colLine", "#", 30, "udIntLine", BoFormItemTypes.it_EDIT, editable: false);
            AddMatrixCol(mtx, "colMach", "Machine", 95, "udIntMach", BoFormItemTypes.it_EDIT, editable: true);
            AddMatrixCol(mtx, "colDeb", "Début", 50, "udIntDeb", BoFormItemTypes.it_EDIT, editable: true);
            AddMatrixCol(mtx, "colFin", "Fin", 50, "udIntFin", BoFormItemTypes.it_EDIT, editable: true);
            var catCol = AddMatrixCol(mtx, "colCat", "Catégorie", 105, "udIntCat", BoFormItemTypes.it_COMBO_BOX, editable: true);
            catCol.ValidValues.Add("1", "Temps non requis");
            catCol.ValidValues.Add("2", "Panne");
            catCol.ValidValues.Add("3", "Réglage");
            catCol.ValidValues.Add("4", "Changement");
            catCol.ValidValues.Add("5", "Attente");
            catCol.ValidValues.Add("6", "Manque matière");
            AddMatrixCol(mtx, "colLib", "Libellé", 135, "udIntLib", BoFormItemTypes.it_EDIT, editable: true);
            AddMatrixCol(mtx, "colDur", "Durée (Min)", 55, "udIntDur", BoFormItemTypes.it_EDIT, editable: false);
            AddMatrixCol(mtx, "colGmao", "N° GMAO", 70, "udIntGmao", BoFormItemTypes.it_EDIT, editable: true);
        }

        private static void BuildSiroperieMpMatrix(Form form, int pane, int left, int top)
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
            btn.Height = 16;
            ((Button)btn.Specific).Caption = "+ Matière 1ère";

            var mtxItem = form.Items.Add("mtxSiropMp", BoFormItemTypes.it_MATRIX);
            mtxItem.FromPane = pane;
            mtxItem.ToPane = pane;
            mtxItem.Left = left;
            mtxItem.Top = top + 20;
            mtxItem.Width = 595;
            mtxItem.Height = 95;

            var mtx = (Matrix)mtxItem.Specific;
            AddMatrixCol(mtx, "colMpCd", "Article", 80, "udMpCode", BoFormItemTypes.it_EDIT, editable: true);
            AddMatrixCol(mtx, "colMpNm", "Désignation", 145, "udMpName", BoFormItemTypes.it_EDIT, editable: true);
            AddMatrixCol(mtx, "colMpPl", "Qté Nomencl.", 70, "udMpPlan", BoFormItemTypes.it_EDIT, editable: false);
            AddMatrixCol(mtx, "colMpAc", "Qté Réelle", 70, "udMpAct", BoFormItemTypes.it_EDIT, editable: true);
            AddMatrixCol(mtx, "colMpUm", "UdM", 45, "udMpUom", BoFormItemTypes.it_EDIT, editable: true);
            AddMatrixCol(mtx, "colMpLt", "N° Lot MP", 95, "udMpLot", BoFormItemTypes.it_EDIT, editable: true);
            AddMatrixCol(mtx, "colMpEx", "Péremption", 80, "udMpExp", BoFormItemTypes.it_EDIT, editable: true);
        }

        private static void EnsureUserDataSource(Form form, string uid, BoDataType type, int length)
        {
            try
            {
                form.DataSources.UserDataSources.Add(uid, type, length);
            }
            catch { /* Déjà existant */ }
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

        private static void AddEmptyInterferenceRow(Form form)
        {
            var mtx = (Matrix)form.Items.Item("mtxInterf").Specific;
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
            var mtx = (Matrix)form.Items.Item("mtxSiropMp").Specific;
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

        private static void RefreshInterferenceDurations(Form form)
        {
            try
            {
                var mtx = (Matrix)form.Items.Item("mtxInterf").Specific;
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
            var list = new List<InterferenceRow>();
            try
            {
                var mtx = (Matrix)form.Items.Item("mtxInterf").Specific;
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
                var mtx = (Matrix)form.Items.Item("mtxSiropMp").Specific;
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

                var mtxInt = (Matrix)form.Items.Item("mtxInterf").Specific;
                mtxInt.Clear();
                if (docEntry > 0)
                {
                    foreach (var row in _repository.GetInterferencesByOign(docEntry))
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

                var mtxMp = (Matrix)form.Items.Item("mtxSiropMp").Specific;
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
