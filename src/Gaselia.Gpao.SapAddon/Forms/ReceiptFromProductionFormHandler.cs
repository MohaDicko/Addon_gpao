using System;
using System.Globalization;
using System.Linq;
using Gaselia.Gpao.Core.Models;
using Gaselia.Gpao.Core.Sap;
using Gaselia.Gpao.Core.Services;
using SAPbouiCOM;

namespace Gaselia.Gpao.SapAddon.Forms
{
    /// <summary>
    /// Gestionnaire UI API de l'écran « Entrée en stock des produits fabriqués » (FormTypeEx = 65214 / OIGN).
    /// Implémente les onglets dédiés (RG-SP-10/11), les recalculs temps réel (RG-SP-07..09, 12..18)
    /// et la validation bloquante au clic sur OK (RG-SP-01..06, 12..17).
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
        private readonly HanaProductionRepository _repository;
        private readonly TabVisibilityService _visibilityService;
        private readonly ProductionCalculationService _calculationService;
        private readonly ProductionValidationService _validationService;

        public ReceiptFromProductionFormHandler(
            Application sboApp,
            HanaProductionRepository repository,
            TabVisibilityService visibilityService,
            ProductionCalculationService calculationService,
            ProductionValidationService validationService)
        {
            _sboApp = sboApp;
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

            // Changement d'onglet personnalisé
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
                }
            }

            // Recalcul automatique sur modification Quart, Date document, Quantité Contenu, Stockage ou Compteurs
            if (!pVal.BeforeAction &&
                (pVal.EventType == BoEventTypes.et_COMBO_SELECT || pVal.EventType == BoEventTypes.et_LOST_FOCUS))
            {
                if (IsRecalculationTriggerItem(pVal.ItemUID))
                {
                    var form = _sboApp.Forms.Item(formUid);
                    RecalculateForm(form);
                }
            }

            // Validation bloquante sur clic bouton OK / Ajouter (ItemUID = "1")
            if (pVal.EventType == BoEventTypes.et_ITEM_PRESSED && pVal.BeforeAction && pVal.ItemUID == "1")
            {
                var form = _sboApp.Forms.Item(formUid);
                if (form.Mode == BoFormMode.fm_ADD_MODE || form.Mode == BoFormMode.fm_UPDATE_MODE)
                {
                    var doc = ReadDocumentFromForm(form);
                    _calculationService.RecalculateAll(doc);
                    WriteCalculatedFieldsToForm(form, doc, _calculationService.CalculateTrsTrg(doc));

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
            if (boInfo.EventType == BoEventTypes.et_FORM_DATA_LOAD && !boInfo.BeforeAction && boInfo.ActionSuccess)
            {
                var form = _sboApp.Forms.Item(boInfo.FormUID);
                ApplyVisibilityFromProductionOrder(form);
            }
        }

        private void InitializeCustomTabs(Form form)
        {
            form.Freeze(true);
            try
            {
                AddFolderTab(form, "tabSP", "Suivi Production", "1320002137");
                AddFolderTab(form, "tabCO2", "CO₂", "tabSP");
                AddFolderTab(form, "tabPL", "Plasturgie", "tabCO2");
                AddFolderTab(form, "tabBG", "BG", "tabPL");
                AddFolderTab(form, "tabCOND", "Conditionnement", "tabBG");
                AddFolderTab(form, "tabSIR", "Siroperie", "tabCOND");

                // Les champs calculés RG-SP-07, RG-SP-08, RG-SP-09 sont affichés grisés en lecture seule
                SetItemReadOnly(form, "txtDateDeb");
                SetItemReadOnly(form, "txtHeureDeb");
                SetItemReadOnly(form, "txtDateFin");
                SetItemReadOnly(form, "txtHeureFin");
                SetItemReadOnly(form, "txtTotConf");
                SetItemReadOnly(form, "txtEcartPk");
            }
            finally
            {
                form.Freeze(false);
            }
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
        }

        private void RecalculateForm(Form form)
        {
            var doc = ReadDocumentFromForm(form);
            var trs = _calculationService.RecalculateAll(doc);
            WriteCalculatedFieldsToForm(form, doc, trs);

            // Mise à jour dynamique des libellés Plasturgie (Carton / Caisse / Big bag)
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
                }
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
            itemUid == "cmbQuart" || itemUid == "txtBtleSout" ||
            itemUid == "cmbPlStock" || itemUid == "txtPlDeb" || itemUid == "txtPlFin" || itemUid == "txtPlQteU" ||
            itemUid == "txtCo2Deb" || itemUid == "txtCo2Fin";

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

        private static void SetItemReadOnly(Form form, string itemUid)
        {
            try { form.Items.Item(itemUid).Enabled = false; } catch { /* Item non encore créé sur maquette */ }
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
    }
}
