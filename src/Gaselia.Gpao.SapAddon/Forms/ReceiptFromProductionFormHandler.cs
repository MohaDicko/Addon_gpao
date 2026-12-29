using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security;
using System.Text;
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
        private const int PaneCo2 = 21;
        private const int PanePlasturgie = 22;
        private const int PaneBg = 23;
        private const int PaneSiroperie = 25;

        private const int RowStep = 15;
        private const int SectionGap = 2;
        private const int LabelWidth = 180;
        private const int EditOffset = 184;
        private const int EditWidth = 105;
        private const int ColGap = 298;

        private readonly Application _sboApp;
        private readonly Func<Company> _companyProvider;
        private readonly HanaProductionRepository _repository;
        private readonly TabVisibilityService _visibilityService;
        private readonly ProductionCalculationService _calculationService;
        private readonly ProductionValidationService _validationService;
        private readonly bool _uiOnlyMode;
        private readonly Dictionary<string, (int Width, int Height)> _lastFormSizes = new Dictionary<string, (int Width, int Height)>();
        private readonly Dictionary<string, HashSet<int>> _builtPanes = new Dictionary<string, HashSet<int>>();
        private readonly Dictionary<string, FormSessionState> _formSessions = new Dictionary<string, FormSessionState>();
        private static string _cachedAnchorFolderUid;
        private static bool _mtx13ColsResolved;
        private static string _colOrderDocNumUid;
        private static string _colBaseEntryUid;
        private static string _colItemCodeUid;
        private static string _colQuantityUid;
        private static string _taxDateItemUid;

        private sealed class FormSessionState
        {
            public int CachedBaseEntry = -1;
            public int CachedOrderDocNum = -1;
            public string CachedItemCode = string.Empty;
            public decimal LastContentQty = -1m;
            public string LastDocDateRaw = string.Empty;
            public string LastLeaderCode = null;
            public string CachedLeaderName = string.Empty;
            public ProductionOrderRef OrderRef = new ProductionOrderRef();
            public ProductionLineRef LineRef = new ProductionLineRef { UnitType = ProductionUnitType.Aucune };
            public ItemMasterRef ItemRef = new ItemMasterRef();
            public GpaoParameters Parameters = new GpaoParameters();
            public bool ParametersLoaded;
            public ProductionUnitType? AppliedUnitVisibility;
        }

        [ThreadStatic]
        private static StringBuilder _batchItemsXml;
        [ThreadStatic]
        private static List<Action> _postBatchActions;

        private static readonly Dictionary<(int Pane, string UdfAlias), string> _udfToItemUid =
            new Dictionary<(int Pane, string UdfAlias), string>();
        private readonly HashSet<string> _writingForms = new HashSet<string>();

        public ReceiptFromProductionFormHandler(
            Application sboApp,
            Func<Company> companyProvider,
            HanaProductionRepository repository,
            TabVisibilityService visibilityService,
            ProductionCalculationService calculationService,
            ProductionValidationService validationService,
            bool uiOnlyMode = false)
        {
            _sboApp = sboApp;
            _companyProvider = companyProvider;
            _repository = repository;
            _visibilityService = visibilityService;
            _calculationService = calculationService;
            _validationService = validationService;
            _uiOnlyMode = uiOnlyMode;
        }

        public void HandleItemEvent(string formUid, ref ItemEvent pVal, ref bool bubbleEvent)
        {
            if (_writingForms.Contains(formUid)) return;

            if (pVal.EventType == BoEventTypes.et_FORM_LOAD && pVal.BeforeAction)
            {
                GpaoDiagnostics.MarkFormLoadBefore(formUid, FormTypeEx);
                return;
            }

            if (pVal.EventType == BoEventTypes.et_FORM_LOAD && !pVal.BeforeAction)
            {
                long sapInternalMs = GpaoDiagnostics.ElapsedSinceFormLoadBefore(formUid);
                var sw = Stopwatch.StartNew();
                var form = _sboApp.Forms.Item(formUid);
                InitializeCustomTabs(form);
                sw.Stop();
                GpaoDiagnostics.Log($"[OIGN 65214 LOAD] SAP_internal={sapInternalMs}ms | GPAO_total={sw.ElapsedMilliseconds}ms");
                return;
            }

            if (pVal.EventType == BoEventTypes.et_FORM_RESIZE && !pVal.BeforeAction)
            {
                var sw = Stopwatch.StartNew();
                var form = _sboApp.Forms.Item(formUid);
                RelayoutCustomTabs(form);
                sw.Stop();
                if (sw.ElapsedMilliseconds > 5)
                    GpaoDiagnostics.Log($"[OIGN 65214 RESIZE] form={formUid} in {sw.ElapsedMilliseconds}ms");
                return;
            }

            if (pVal.EventType == BoEventTypes.et_FORM_CLOSE && !pVal.BeforeAction)
            {
                _lastFormSizes.Remove(formUid);
                _builtPanes.Remove(formUid);
                _formSessions.Remove(formUid);
                return;
            }

            // Changement d'onglet personnalisé ou ajout de ligne dans les matrices
            if (pVal.EventType == BoEventTypes.et_ITEM_PRESSED && !pVal.BeforeAction)
            {
                var form = _sboApp.Forms.Item(formUid);
                switch (pVal.ItemUID)
                {
                    case "tabCO2": ActivateCustomTab(form, PaneCo2); return;
                    case "tabPL": ActivateCustomTab(form, PanePlasturgie); return;
                    case "tabBG": ActivateCustomTab(form, PaneBg); return;
                    case "tabSIR": ActivateCustomTab(form, PaneSiroperie); return;
                    case "bIntCo2": AddEmptyInterferenceRow(form, "mIntCo2"); return;
                    case "bIntPl": AddEmptyInterferenceRow(form, "mIntPl"); return;
                    case "bIntBg": AddEmptyInterferenceRow(form, "mIntBg"); return;
                    case "bIntSir": AddEmptyInterferenceRow(form, "mIntSir"); return;
                    case "btnAddMp": AddEmptySiropMpRow(form); return;
                }
            }

            if (_uiOnlyMode) return;

            // Détection immédiate du choix d'un Ordre de production (retour de la popup SAP B1)
            if (pVal.EventType == BoEventTypes.et_FORM_ACTIVATE && !pVal.BeforeAction)
            {
                var form = _sboApp.Forms.Item(formUid);
                SyncReferentialsAndVisibility(form, forceReload: false);
                return;
            }

            // Recalcul automatique sur modification Quart, Chef d'équipe, Date document, Quantité Contenu, Bouteilles soutirées, Stockage, Compteurs ou Matrices
            if (!pVal.BeforeAction &&
                (pVal.EventType == BoEventTypes.et_COMBO_SELECT ||
                 pVal.EventType == BoEventTypes.et_LOST_FOCUS))
            {
                var form = _sboApp.Forms.Item(formUid);
                if (IsTeamLeaderCodeItem(pVal.ItemUID))
                {
                    ResolveAndWriteTeamLeaderName(form);
                }

                if (IsRecalculationTriggerItem(pVal.ItemUID))
                {
                    if (IsInterferenceMatrix(pVal.ItemUID))
                    {
                        RefreshInterferenceDurations(form, pVal.ItemUID);
                    }
                    SyncReferentialsAndVisibility(form, forceReload: false);
                    if (form.Mode == BoFormMode.fm_ADD_MODE || form.Mode == BoFormMode.fm_UPDATE_MODE)
                    {
                        RecalculateForm(form);
                    }
                }
                else
                {
                    // Vérifier en <0.5ms si un OF ou une quantité Contenus vient d'être renseigné
                    SyncReferentialsAndVisibility(form, forceReload: false);
                }

                if (pVal.EventType == BoEventTypes.et_LOST_FOCUS &&
                    (form.Mode == BoFormMode.fm_ADD_MODE || form.Mode == BoFormMode.fm_UPDATE_MODE) &&
                    IsFieldExitWarningItem(pVal.ItemUID))
                {
                    var doc = ReadDocumentFromForm(form);
                    var warn = _validationService.GetFieldExitWarning(doc, pVal.ItemUID);
                    if (warn != null)
                    {
                        try
                        {
                            _sboApp.StatusBar.SetText(
                                $"[GPAO - {warn.RuleCode}] Attention : {warn.Message}",
                                BoMessageTime.bmt_Medium,
                                BoStatusBarMessageType.smt_Warning);
                        }
                        catch { }
                    }
                }
            }

            // Validation bloquante sur clic bouton Créer / OK (ItemUID = "1")
            if (pVal.EventType == BoEventTypes.et_ITEM_PRESSED && pVal.BeforeAction && pVal.ItemUID == "1")
            {
                var form = _sboApp.Forms.Item(formUid);
                if (form.Mode == BoFormMode.fm_ADD_MODE || form.Mode == BoFormMode.fm_UPDATE_MODE)
                {
                    SyncReferentialsAndVisibility(form, forceReload: true);
                    ResolveAndWriteTeamLeaderName(form);

                    var doc = ReadDocumentFromForm(form);
                    if (_repository != null && doc.Common.Shift.HasValue && doc.ProductionOrder.DocEntry > 0)
                    {
                        int currentOignEntry = ParseInt(form.DataSources.DBDataSources.Item("OIGN").GetValue("DocEntry", 0));
                        doc.DuplicateShiftDetected = _repository.HasDuplicateShiftEntry(
                            doc.Line?.Code ?? string.Empty,
                            doc.DocumentDate,
                            doc.Common.Shift.Value,
                            doc.ProductionOrder.DocEntry,
                            currentOignEntry);
                    }
                    var trs = _calculationService.RecalculateAll(doc);
                    WriteCalculatedFieldsToForm(form, doc, trs);

                    var validation = _validationService.Validate(doc);
                    if (!validation.IsValid)
                    {
                        bubbleEvent = false;
                        EnsureActiveUnitTabVisibleOnError(form, doc.Line?.UnitType ?? ProductionUnitType.Aucune);

                        string firstMsg = validation.Errors[0].Message;
                        _sboApp.StatusBar.SetText(
                            $"[GPAO - {validation.Errors[0].RuleCode}] {firstMsg}",
                            BoMessageTime.bmt_Medium,
                            BoStatusBarMessageType.smt_Error);

                        var topErrors = validation.Errors.Take(10).Select(e => $"[{e.RuleCode}] {e.Message}");
                        string suffix = validation.Errors.Count > 10
                            ? $"\n... et {validation.Errors.Count - 10} autre(s) champ(s) à compléter."
                            : string.Empty;
                        _sboApp.MessageBox(
                            $"Validation GPAO bloquée ({validation.Errors.Count} anomalie(s)) :\n\n• " +
                            string.Join("\n• ", topErrors) +
                            suffix);
                    }
                    else if (validation.Warnings.Count > 0)
                    {
                        var warnings = validation.Warnings
                            .Select(w => $"[{w.RuleCode}] {w.Message}");
                        int answer = _sboApp.MessageBox(
                            $"Alerte GPAO ({validation.Warnings.Count} avertissement(s)) :\n\n• " +
                            string.Join("\n• ", warnings) +
                            "\n\nContinuer malgré cet écart ?",
                            2,
                            "Continuer",
                            "Annuler");
                        if (answer != 1)
                        {
                            bubbleEvent = false;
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
                SyncReferentialsAndVisibility(form, forceReload: true);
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
            if (ItemExists(form, "tabCO2")) return;

            form.Freeze(true);
            try
            {
                HideLegacySuiviProductionTab(form);
                string anchorTabUid = FindStandardAnchorFolderUid(form, "1320002137");
                AddFolderTab(form, "tabCO2", "CO₂", anchorTabUid, 48);
                AddFolderTab(form, "tabPL", "Plasturgie", "tabCO2", 68);
                AddFolderTab(form, "tabBG", "BG", "tabPL", 46);
                AddFolderTab(form, "tabSIR", "Siroperie", "tabBG", 64);

                _builtPanes[form.UniqueID] = new HashSet<int>();
                _formSessions[form.UniqueID] = new FormSessionState();

                if (!_uiOnlyMode)
                {
                    // Masquer tous les onglets métiers tant qu'aucun OF n'est sélectionné
                    ApplyTabBarVisibility(form, ProductionUnitType.Aucune);
                }

                try
                {
                    var matrix = form.Items.Item("13");
                    _lastFormSizes[form.UniqueID] = (matrix.Width, matrix.Height);
                }
                catch { }
            }
            finally
            {
                form.Freeze(false);
            }
        }

        private void EnsurePaneBuilt(Form form, int pane)
        {
            if (!_builtPanes.TryGetValue(form.UniqueID, out var panes))
            {
                panes = new HashSet<int>();
                _builtPanes[form.UniqueID] = panes;
            }

            if (panes.Contains(pane)) return;

            if (ItemExists(form, GetPaneMarkerUid(pane)))
            {
                panes.Add(pane);
                return;
            }

            form.Freeze(true);
            try
            {
                BuildOrUpdatePanes(form, new[] { pane }, createMissing: true);
                panes.Add(pane);
            }
            finally
            {
                form.Freeze(false);
            }
        }

        private void ActivateCustomTab(Form form, int pane)
        {
            if (!_builtPanes.TryGetValue(form.UniqueID, out var panes))
            {
                panes = new HashSet<int>();
                _builtPanes[form.UniqueID] = panes;
            }

            if (!panes.Contains(pane))
            {
                if (ItemExists(form, GetPaneMarkerUid(pane)))
                {
                    panes.Add(pane);
                    form.PaneLevel = pane;
                    return;
                }

                var sw = Stopwatch.StartNew();
                form.Freeze(true);
                try
                {
                    BuildOrUpdatePanes(form, new[] { pane }, createMissing: true);
                    panes.Add(pane);
                    form.PaneLevel = pane;

                    if (!_uiOnlyMode)
                    {
                        int docEntry = ParseInt(form.DataSources.DBDataSources.Item("OIGN").GetValue("DocEntry", 0));
                        if (docEntry > 0)
                        {
                            LoadMatricesForDocument(form);
                        }
                        else
                        {
                            RecalculateForm(form);
                        }
                    }
                }
                finally
                {
                    form.Freeze(false);
                }
                sw.Stop();
                GpaoDiagnostics.Log($"[OIGN TAB INIT] form={form.UniqueID} pane={pane} built in {sw.ElapsedMilliseconds}ms");
            }
            else
            {
                form.PaneLevel = pane;
                if (!_uiOnlyMode && (form.Mode == BoFormMode.fm_ADD_MODE || form.Mode == BoFormMode.fm_UPDATE_MODE))
                {
                    RecalculateForm(form);
                }
            }
        }

        private void RelayoutCustomTabs(Form form)
        {
            HideLegacySuiviProductionTab(form);
            if (!_builtPanes.TryGetValue(form.UniqueID, out var panes) || panes.Count == 0) return;
            if (!ItemExists(form, "tabCO2")) return;

            try
            {
                var matrix = form.Items.Item("13");
                if (_lastFormSizes.TryGetValue(form.UniqueID, out var prev) &&
                    Math.Abs(prev.Width - matrix.Width) < 2 &&
                    Math.Abs(prev.Height - matrix.Height) < 2)
                {
                    return;
                }
                _lastFormSizes[form.UniqueID] = (matrix.Width, matrix.Height);
            }
            catch { }

            form.Freeze(true);
            try
            {
                BuildOrUpdatePanes(form, panes, createMissing: false);
            }
            finally
            {
                form.Freeze(false);
            }
        }

        private void BuildOrUpdatePanes(Form form, IEnumerable<int> panesToProcess, bool createMissing)
        {
            int baseTop = 105;
            int col1 = 15;
            int areaWidth = 1200;
            int areaHeight = 340;
            try
            {
                var matrix = form.Items.Item("13");
                baseTop = matrix.Top + 4;
                col1 = matrix.Left + 4;
                areaWidth = Math.Max(900, matrix.Width - 16);
                areaHeight = Math.Max(310, matrix.Height - 10);
            }
            catch { }

            int col2 = col1 + ColGap;
            int col3 = col2 + ColGap + 15;
            int rightWidth = Math.Max(520, areaWidth - (col3 - col1));

            var paneList = panesToProcess.ToList();
            _batchItemsXml = new StringBuilder(16384);
            _postBatchActions = new List<Action>();
            try
            {
                foreach (int pane in paneList)
                {
                    InvokePaneBuilder(form, pane, createMissing, baseTop, col1, col2, col3, rightWidth, areaHeight);
                }

                if (_batchItemsXml.Length > 0)
                {
                    string actionType = createMissing ? "add" : "update";
                    string xml = $"<?xml version=\"1.0\" encoding=\"UTF-16\"?><Application><forms><action type=\"update\"><form uid=\"{XmlEsc(form.UniqueID)}\"><items><action type=\"{actionType}\">{_batchItemsXml}</action></items></form></action></forms></Application>";
                    var swBatch = Stopwatch.StartNew();
                    _sboApp.LoadBatchActions(ref xml);
                    swBatch.Stop();

                    if (createMissing)
                    {
                        string markerUid = GetPaneMarkerUid(paneList[0]);
                        if (!ItemExists(form, markerUid))
                        {
                            string errXml = string.Empty;
                            try { errXml = _sboApp.GetLastBatchResults(); } catch { }
                            GpaoDiagnostics.Log($"[OIGN BATCH FALLBACK] LoadBatchActions rejected ({swBatch.ElapsedMilliseconds}ms): {errXml}");
                            _batchItemsXml = null;
                            _postBatchActions = null;
                            foreach (int pane in paneList)
                            {
                                InvokePaneBuilder(form, pane, true, baseTop, col1, col2, col3, rightWidth, areaHeight);
                            }
                            return;
                        }
                    }
                    GpaoDiagnostics.Log($"[OIGN BATCH {actionType.ToUpperInvariant()}] panes={string.Join(",", paneList)} LoadBatchActions={swBatch.ElapsedMilliseconds}ms");
                }

                var actions = _postBatchActions;
                _batchItemsXml = null;
                _postBatchActions = null;
                if (actions != null)
                {
                    foreach (var act in actions) act();
                }
                if (createMissing)
                {
                    foreach (int pane in paneList) PopulatePaneComboValues(form, pane);
                }
            }
            finally
            {
                _batchItemsXml = null;
                _postBatchActions = null;
            }
        }

        private void InvokePaneBuilder(Form form, int pane, bool createMissing, int baseTop, int col1, int col2, int col3, int rightWidth, int areaHeight)
        {
            switch (pane)
            {
                case PaneCo2: BuildCo2Tab(form, createMissing, baseTop, col1, col2, col3, rightWidth, areaHeight); break;
                case PanePlasturgie: BuildPlasturgieTab(form, createMissing, baseTop, col1, col2, col3, rightWidth, areaHeight); break;
                case PaneBg: BuildBgTab(form, createMissing, baseTop, col1, col2, col3, rightWidth, areaHeight); break;
                case PaneSiroperie: BuildSiroperieTab(form, createMissing, baseTop, col1, col2, col3, rightWidth, areaHeight); break;
            }
        }

        private static string GetPaneMarkerUid(int pane)
        {
            switch (pane)
            {
                case PaneCo2: return "lCo2Deb";
                case PanePlasturgie: return "lPlType";
                case PaneBg: return "hBgCm";
                case PaneSiroperie: return "hSi1";
                default: return "tabCO2";
            }
        }

        private void PopulatePaneComboValues(Form form, int pane)
        {
            string pfx = pane == PaneCo2 ? "Co2" : pane == PanePlasturgie ? "Pl" : pane == PaneBg ? "Bg" : "Sir";
            var unit = pane == PaneCo2 ? ProductionUnitType.Co2
                : pane == PanePlasturgie ? ProductionUnitType.Plasturgie
                : pane == PaneBg ? ProductionUnitType.Bg
                : ProductionUnitType.Siroperie;

            TryPopulateCombo(form, $"cEq{pfx}", new[] { ("Équipe A", "Équipe A"), ("Équipe B", "Équipe B"), ("Équipe C", "Équipe C"), ("Équipe D", "Équipe D") });
            try
            {
                var cmbQr = (ComboBox)form.Items.Item($"cQr{pfx}").Specific;
                if (cmbQr.ValidValues.Count == 0) PopulateShiftCombo(cmbQr, unit);
            }
            catch { }

            if (pane == PaneBg)
            {
                var session = GetOrCreateSession(form);
                if (_repository != null)
                {
                    var preforms = _repository.GetItemsByGamme("PRF", "PREFORME");
                    if (!string.IsNullOrWhiteSpace(session.OrderRef?.PreformItemName))
                    {
                        string pf = session.OrderRef.PreformItemName.Length > 50 ? session.OrderRef.PreformItemName.Substring(0, 50) : session.OrderRef.PreformItemName;
                        if (!preforms.Contains(pf, StringComparer.OrdinalIgnoreCase)) preforms.Insert(0, pf);
                    }
                    TryPopulateCombo(form, "cBgPrfT", preforms.Select(x => (x, x)));

                    var caps = _repository.GetItemsByGamme("CPS", "BOUCHON");
                    if (!string.IsNullOrWhiteSpace(session.OrderRef?.CapItemName))
                    {
                        string cp = session.OrderRef.CapItemName.Length > 50 ? session.OrderRef.CapItemName.Substring(0, 50) : session.OrderRef.CapItemName;
                        if (!caps.Contains(cp, StringComparer.OrdinalIgnoreCase)) caps.Insert(0, cp);
                    }
                    TryPopulateCombo(form, "cBgBchT", caps.Select(x => (x, x)));
                }
                PopulateInterferenceMachineCombo(form, "mIntBg", session.LineRef?.Code ?? string.Empty, ProductionUnitType.Bg);
            }
            else if (pane == PaneCo2)
            {
                var session = GetOrCreateSession(form);
                PopulateInterferenceMachineCombo(form, "mIntCo2", session.LineRef?.Code ?? string.Empty, ProductionUnitType.Co2);
            }
            else if (pane == PanePlasturgie)
            {
                TryPopulateCombo(form, "cPlType", new[] { ("PREFORME", "Préforme"), ("BOUCHON", "Bouchon") });
                TryPopulateCombo(form, "cPlCoul", new[] { "TRANSPARENT", "BLEU", "BLANC", "ROUGE", "VERT", "NOIR", "JAUNE", "ORANGE", "AUTRE" }.Select(c => (c, c)));
                TryPopulateCombo(form, "cPlGram", new[] { "14g", "16.5g", "18g", "18.7g", "21g", "24g", "28g", "32g", "38g", "2.2g", "2.5g", "3.0g" }.Select(g => (g, g)));
                TryPopulateCombo(form, "cPlStck", new[] { ("CARTON", "Carton"), ("CAISSE", "Caisse"), ("BIGBAG", "Big bag") });
                var session = GetOrCreateSession(form);
                PopulateInterferenceMachineCombo(form, "mIntPl", session.LineRef?.Code ?? string.Empty, ProductionUnitType.Plasturgie);
            }
            else if (pane == PaneSiroperie)
            {
                var session = GetOrCreateSession(form);
                PopulateInterferenceMachineCombo(form, "mIntSir", session.LineRef?.Code ?? string.Empty, ProductionUnitType.Siroperie);
            }
        }

        private void PopulateInterferenceMachineCombo(Form form, string mtxUid, string lineCode, ProductionUnitType unitType)
        {
            if (!ItemExists(form, mtxUid)) return;
            try
            {
                var mtx = (Matrix)form.Items.Item(mtxUid).Specific;
                var colMach = mtx.Columns.Item("colMach");
                while (colMach.ValidValues.Count > 0)
                    colMach.ValidValues.Remove(0, BoSearchKey.psk_Index);

                var machines = _repository != null
                    ? _repository.GetMachinesForLine(lineCode, unitType)
                    : new List<string> { "Ligne entière" };
                foreach (var m in machines)
                {
                    string v = m.Length > 50 ? m.Substring(0, 50) : m;
                    colMach.ValidValues.Add(v, v);
                }
            }
            catch { }
        }

        private static void TryPopulateCombo(Form form, string cmbUid, IEnumerable<(string Val, string Desc)> values)
        {
            try
            {
                var cmb = (ComboBox)form.Items.Item(cmbUid).Specific;
                if (cmb.ValidValues.Count > 0) return;
                foreach (var (v, d) in values) cmb.ValidValues.Add(v, d);
            }
            catch { }
        }

        private static string XmlEsc(string s) => SecurityElement.Escape(s ?? string.Empty);

        private int PlaceCommonBaseBlock(Form form, bool createMissing, int pane, string prefix, ProductionUnitType unitType, int col1, int col2, int y, bool includeHeader = true, int rowStep = RowStep)
        {
            if (includeHeader)
            {
                PlaceHeader(form, createMissing, pane, $"hCm{prefix}", "| Socle commun", col1, y);
                y += rowStep;
            }

            var cmbEq = PlaceCombo(form, createMissing, pane, $"lEq{prefix}", $"cEq{prefix}", "Équipe", "U_GAS_EQUIPE", col1, y);
            if (createMissing && cmbEq != null)
            {
                foreach (var eq in new[] { "Équipe A", "Équipe B", "Équipe C", "Équipe D" })
                    cmbEq.ValidValues.Add(eq, eq);
            }
            var cmbQr = PlaceCombo(form, createMissing, pane, $"lQr{prefix}", $"cQr{prefix}", "Quart", "U_GAS_QUART", col2, y);
            if (createMissing && cmbQr != null) PopulateShiftCombo(cmbQr, unitType);
            y += rowStep;

            PlaceEdit(form, createMissing, pane, $"lCE{prefix}", $"tCE{prefix}", "Code Chef Équipe", "U_GAS_CHEF_EQ", col1, y);
            PlaceEdit(form, createMissing, pane, $"lNE{prefix}", $"tNE{prefix}", "Nom Chef Équipe", "U_GAS_NOM_CHEF", col2, y, readOnly: true);
            y += rowStep;

            PlaceEdit(form, createMissing, pane, $"lDD{prefix}", $"tDD{prefix}", "Date Début", "U_GAS_DATE_DEB", col1, y, readOnly: true);
            PlaceEdit(form, createMissing, pane, $"lHD{prefix}", $"tHD{prefix}", "Heure Début", "U_GAS_HEURE_DEB", col2, y, readOnly: true);
            y += rowStep;

            PlaceEdit(form, createMissing, pane, $"lDF{prefix}", $"tDF{prefix}", "Date Fin", "U_GAS_DATE_FIN", col1, y, readOnly: true);
            PlaceEdit(form, createMissing, pane, $"lHF{prefix}", $"tHF{prefix}", "Heure Fin", "U_GAS_HEURE_FIN", col2, y, readOnly: true);
            return y + rowStep;
        }

        private void BuildCo2Tab(Form form, bool createMissing, int top, int col1, int col2, int col3, int rightWidth, int areaHeight)
        {
            const int p = PaneCo2;
            int y = PlaceCommonBaseBlock(form, createMissing, p, "Co2", ProductionUnitType.Co2, col1, col2, top);
            y += SectionGap;

            PlaceHeader(form, createMissing, p, "hCo2_2", "| Relevés de compteur du quart", col1, y);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lCo2Deb", "tCo2Deb", "Qté début production", "U_GAS_CO2_QTE_DEB", col1, y);
            PlaceEdit(form, createMissing, p, "lCo2Prd", "tCo2Prd", "Quantité produite", "U_GAS_CO2_QTE_PRD", col2, y, readOnly: true);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lCo2Fin", "tCo2Fin", "Qté fin production", "U_GAS_CO2_QTE_FIN", col1, y);
            PlaceEdit(form, createMissing, p, "lCo2Stk", "tCo2Stk", "Quantité stockée", "U_GAS_CO2_QTE_STK", col2, y, readOnly: true);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lCo2Cyc", "tCo2Cyc", "Cycle de production", "U_GAS_CO2_CYCLE", col1, y);
            PlaceEdit(form, createMissing, p, "lCo2Ecr", "tCo2Ecr", "Écart (Perte CO₂)", "U_GAS_CO2_ECART", col2, y, readOnly: true);

            // Colonne droite : Tableau des interférences + Bloc Temps & TRS/TRG complet
            int ry = top;
            PlaceHeader(form, createMissing, p, "hCo2_3", "| Tableau des interférences (arrêts de production) — multi-lignes", col3, ry);
            ry += RowStep;
            int mtxH = Math.Max(95, areaHeight - 205);
            ry = PlaceInterferenceMatrix(form, createMissing, p, "bIntCo2", "mIntCo2", col3, ry, mtxH, rightWidth);
            ry += SectionGap;

            PlaceFullTrsBlock(form, createMissing, p, "Co2", col3, col3 + ColGap, ry);
        }

        private void BuildPlasturgieTab(Form form, bool createMissing, int top, int col1, int col2, int col3, int rightWidth, int areaHeight)
        {
            const int p = PanePlasturgie;
            int y = PlaceCommonBaseBlock(form, createMissing, p, "Pl", ProductionUnitType.Plasturgie, col1, col2, top);
            y += SectionGap;

            PlaceHeader(form, createMissing, p, "hPl1", "| Identification et conditionnement", col1, y);
            y += RowStep;

            var cmbType = PlaceCombo(form, createMissing, p, "lPlType", "cPlType", "Type (Bouchon/Préforme)", "U_GAS_PL_TYPE", col1, y);
            if (createMissing && cmbType != null)
            {
                cmbType.ValidValues.Add("PREFORME", "Préforme");
                cmbType.ValidValues.Add("BOUCHON", "Bouchon");
            }
            PlaceEdit(form, createMissing, p, "lPlQteU", "tPlQteU", "Qté par unité stockage", "U_GAS_PL_QTE_UNIT", col2, y);
            y += RowStep;

            var cmbCoul = PlaceCombo(form, createMissing, p, "lPlCoul", "cPlCoul", "Couleur", "U_GAS_PL_COULEUR", col1, y);
            if (createMissing && cmbCoul != null)
            {
                foreach (var c in new[] { "TRANSPARENT", "BLEU", "BLANC", "ROUGE", "VERT", "NOIR", "JAUNE", "ORANGE", "AUTRE" })
                    cmbCoul.ValidValues.Add(c, c);
            }
            PlaceEdit(form, createMissing, p, "lPlDeb", "tPlDeb", "N° 1er carton/caisse/BB", "U_GAS_PL_NUM_DEB", col2, y);
            y += RowStep;

            var cmbGram = PlaceCombo(form, createMissing, p, "lPlGram", "cPlGram", "Grammage", "U_GAS_PL_GRAMMAGE", col1, y);
            if (createMissing && cmbGram != null)
            {
                foreach (var g in new[] { "14g", "16.5g", "18g", "18.7g", "21g", "24g", "28g", "32g", "38g", "2.2g", "2.5g", "3.0g" })
                    cmbGram.ValidValues.Add(g, g);
            }
            PlaceEdit(form, createMissing, p, "lPlFin", "tPlFin", "N° dernier carton/caisse/BB", "U_GAS_PL_NUM_FIN", col2, y);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lPlLot", "tPlLot", "Numéro de lot matière", "U_GAS_PL_LOT_MAT", col1, y);
            var cmbStock = PlaceCombo(form, createMissing, p, "lPlStck", "cPlStck", "Stockage", "U_GAS_PL_STOCKAGE", col2, y);
            if (createMissing && cmbStock != null)
            {
                cmbStock.ValidValues.Add("CARTON", "Carton");
                cmbStock.ValidValues.Add("CAISSE", "Caisse");
                cmbStock.ValidValues.Add("BIGBAG", "Big bag");
            }
            y += RowStep + SectionGap;

            PlaceHeader(form, createMissing, p, "hPl2", "| Champs calculés", col1, y);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lPlNb", "tPlNb", "Nombre de cartons/caisses", "U_GAS_PL_NB_UNIT", col1, y, readOnly: true);
            PlaceEdit(form, createMissing, p, "lPlPrd", "tPlPrd", "Quantité produite", "U_GAS_PL_QTE_PRD", col2, y, readOnly: true);
            y += RowStep + SectionGap;

            PlaceHeader(form, createMissing, p, "hPl3", "| Production et performance", col1, y);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lPlCad", "tPlCad", "Cadence opératoire", "U_GAS_PL_CADENCE", col1, y);
            PlaceEdit(form, createMissing, p, "lPlCptD", "tPlCptD", "Compteur début", "U_GAS_PL_CPT_DEB", col2, y);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lPlCptF", "tPlCptF", "Compteur fin", "U_GAS_PL_CPT_FIN", col1, y);
            y += RowStep + SectionGap;

            PlaceHeader(form, createMissing, p, "hPl4", "| Pertes matière (Kg)", col1, y);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lPlPrg", "tPlPrg", "Purge matière (Kg)", "U_GAS_PL_PURGE_KG", col1, y);
            PlaceEdit(form, createMissing, p, "lPlTrie", "tPlTrie", "Produit trié (Kg)", "U_GAS_PL_TRIE_KG", col2, y);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lPlDech", "tPlDech", "Déchet (Kg)", "U_GAS_PL_DECHET_KG", col1, y);
            PlaceEdit(form, createMissing, p, "lPlSilo", "tPlSilo", "Quantité silo (Kg)", "U_GAS_PL_SILO_KG", col2, y);

            // Colonne droite : Tableau des interférences + Bloc Temps & TRS/TRG complet
            int ry = top;
            PlaceHeader(form, createMissing, p, "hPl5", "| Tableau des interférences (arrêts de production) — multi-lignes", col3, ry);
            ry += RowStep;
            int mtxH = Math.Max(95, areaHeight - 205);
            ry = PlaceInterferenceMatrix(form, createMissing, p, "bIntPl", "mIntPl", col3, ry, mtxH, rightWidth);
            ry += SectionGap;

            PlaceFullTrsBlock(form, createMissing, p, "Pl", col3, col3 + ColGap, ry);
        }

        private void BuildBgTab(Form form, bool createMissing, int top, int col1, int col2, int col3, int rightWidth, int areaHeight)
        {
            const int p = PaneBg;
            const int bgRightStep = 14;
            int y = top;

            // V3 Section 2.3 : séparation en deux blocs distincts (Socle commun + Suivi du conditionnement)
            PlaceHeader(form, createMissing, p, "hBgCm", "| Socle commun", col1, y);
            y += RowStep;
            y = PlaceCommonBaseBlock(form, createMissing, p, "Bg", ProductionUnitType.Bg, col1, col2, y, includeHeader: false, rowStep: bgRightStep);

            PlaceHeader(form, createMissing, p, "hBgCnd", "| Suivi du conditionnement", col1, y);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lBgCadO", "tBgCadO", "Cadence Opératoire", "U_GAS_CADENCE_OP", col1, y);
            PlaceEdit(form, createMissing, p, "lBgMoulF", "tBgMoulF", "Nb Moule Fonctionnel", "U_GAS_NB_MOULES", col2, y);
            y += bgRightStep;

            PlaceEdit(form, createMissing, p, "lBgVanF", "tBgVanF", "Nb Vanne Fonctionnelle", "U_GAS_NB_VANNES", col1, y);
            PlaceEdit(form, createMissing, p, "lBgPrfCh", "tBgPrfCh", "Préforme chargée", "U_GAS_PREF_CHARG", col2, y);
            y += bgRightStep;

            PlaceEdit(form, createMissing, p, "lBgPrfSf", "tBgPrfSf", "Préforme Soufflée", "U_GAS_PREF_SOUF", col1, y);
            PlaceEdit(form, createMissing, p, "lBgPrfCn", "tBgPrfCn", "Préforme Conso. Compteur", "U_GAS_PREF_CONSO", col2, y);
            y += bgRightStep;

            PlaceEdit(form, createMissing, p, "lBgBtlS", "tBgBtlS", "Bouteille Soutirée", "U_GAS_BTLE_SOUT", col1, y);
            PlaceEdit(form, createMissing, p, "lBgBlcP", "tBgBlcP", "Blocage Produit (Pack)", "U_GAS_BLOCAGE_PK", col2, y);
            y += bgRightStep;

            PlaceEdit(form, createMissing, p, "lBgTotCf", "tBgTotCf", "Total Conforme (Pack)", "U_GAS_TOT_CONF_PK", col1, y, readOnly: true);
            PlaceEdit(form, createMissing, p, "lBgEcrP", "tBgEcrP", "Écart conditionnement (Pack)", "U_GAS_ECART_PK", col2, y, readOnly: true);
            y += bgRightStep + SectionGap;

            // Identification du quart + Paramètres de ligne
            PlaceHeader(form, createMissing, p, "hBg1", "| Identification du quart & paramètres ligne", col1, y);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lBgLig", "tBgLig", "Ligne", "U_GAS_BG_LIGNE", col1, y, readOnly: true);
            PlaceEdit(form, createMissing, p, "lBgFmt", "tBgFmt", "Format", "U_GAS_BG_FORMAT", col2, y, readOnly: true);
            y += bgRightStep;

            PlaceEdit(form, createMissing, p, "lBgJour", "tBgJour", "Jour", "U_GAS_BG_JOUR", col1, y, readOnly: true);
            PlaceCombo(form, createMissing, p, "lBgPrfT", "cBgPrfT", "Type de préforme", "U_GAS_BG_PREF_TYP", col2, y);
            y += bgRightStep;

            PlaceEdit(form, createMissing, p, "lBgCode", "tBgCode", "Code Production", "U_GAS_BG_CODE_PRD", col1, y, readOnly: true);
            PlaceCombo(form, createMissing, p, "lBgBchT", "cBgBchT", "Type de bouchon", "U_GAS_BG_BOUC_TYP", col2, y);
            y += bgRightStep;

            PlaceEdit(form, createMissing, p, "lBgProd", "tBgProd", "Produit", "U_GAS_BG_PRODUIT", col1, y, readOnly: true);
            PlaceEdit(form, createMissing, p, "lBgLot", "tBgLot", "N° de Lot", "U_GAS_BG_LOT", col2, y);
            y += bgRightStep;

            PlaceEdit(form, createMissing, p, "lBgCad", "tBgCad", "Cadence (btle/h)", "U_GAS_BG_CADENCE", col1, y, readOnly: true);
            PlaceEdit(form, createMissing, p, "lBgMoul", "tBgMoul", "Nombre de moules", "U_GAS_BG_MOULES", col2, y, readOnly: true);
            y += bgRightStep;

            PlaceEdit(form, createMissing, p, "lBgVan", "tBgVan", "Nombre de vannes", "U_GAS_BG_VANNES", col1, y, readOnly: true);
            PlaceEdit(form, createMissing, p, "lBgCont", "tBgCont", "Contenu net (ml)", "U_GAS_BG_CONT_ML", col2, y, readOnly: true);
            y += bgRightStep + SectionGap;

            PlaceHeader(form, createMissing, p, "hBg4", "| Réalisation & déchets (Kg)", col1, y);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lBgPal", "tBgPal", "Total Palette", "U_GAS_BG_PALETTES", col1, y);
            PlaceEdit(form, createMissing, p, "lBgReb", "tBgReb", "Rebut production (Btle)", "U_GAS_BG_REBUT", col2, y);
            y += bgRightStep;

            PlaceEdit(form, createMissing, p, "lBgVrac", "tBgVrac", "Pack vrac", "U_GAS_BG_VRAC", col1, y);
            PlaceEdit(form, createMissing, p, "lBgTotP", "tBgTotP", "Total Pack", "U_GAS_BG_TOT_PK", col2, y, readOnly: true);
            y += bgRightStep;

            PlaceEdit(form, createMissing, p, "lBgLabo", "tBgLabo", "Échantillon Labo (Btle)", "U_GAS_BG_LABO", col1, y);
            PlaceEdit(form, createMissing, p, "lBgDecP", "tBgDecP", "Déchet Préformes (Kg)", "U_GAS_BG_DEC_PREF", col2, y);
            y += bgRightStep;

            PlaceEdit(form, createMissing, p, "lBgDecC", "tBgDecC", "Déchet Bouchons (Kg)", "U_GAS_BG_DEC_BOUC", col1, y);
            PlaceEdit(form, createMissing, p, "lBgDecB", "tBgDecB", "Déchet Bouteilles vides (Kg)", "U_GAS_BG_DEC_BVID", col2, y);

            // Colonne droite : Consommation MP + Interférences (7 colonnes, sans N° GMAO) + Bloc Temps & TRS/TRG complet
            int ry = top;
            PlaceHeader(form, createMissing, p, "hBg5", "| Consommation de matières premières", col3, ry);
            ry += RowStep;

            PlaceEdit(form, createMissing, p, "lBgPrfC", "tBgPrfC", "Préforme consommée (u)", "U_GAS_BG_PREF_CONSO", col3, ry);
            PlaceEdit(form, createMissing, p, "lBgCo2", "tBgCo2", "CO2 consommé (Kg)", "U_GAS_BG_CO2_KG", col3 + ColGap, ry);
            ry += bgRightStep;

            PlaceEdit(form, createMissing, p, "lBgBchC", "tBgBchC", "Bouchon consommé (u)", "U_GAS_BG_BOUC_CONSO", col3, ry);
            PlaceEdit(form, createMissing, p, "lBgFlmR", "tBgFlmR", "Film rétractable (Kg)", "U_GAS_BG_FILM_RET", col3 + ColGap, ry);
            ry += bgRightStep;

            PlaceEdit(form, createMissing, p, "lBgEtiC", "tBgEtiC", "Étiquette consommée (u)", "U_GAS_BG_ETIQ_CONSO", col3, ry);
            PlaceEdit(form, createMissing, p, "lBgFlmE", "tBgFlmE", "Film étirable (Kg)", "U_GAS_BG_FILM_ETI", col3 + ColGap, ry);
            ry += bgRightStep;

            PlaceEdit(form, createMissing, p, "lBgBois", "tBgBois", "Boisson soutirée (L)", "U_GAS_BG_BOIS_L", col3, ry);
            PlaceEdit(form, createMissing, p, "lBgColl", "tBgColl", "Colle consommée (u)", "U_GAS_BG_COLLE_U", col3 + ColGap, ry);
            ry += bgRightStep + SectionGap;

            PlaceHeader(form, createMissing, p, "hBg2", "| Tableau des interférences — multi-lignes", col3, ry);
            ry += RowStep;
            int mtxH = Math.Max(54, areaHeight - 280);
            ry = PlaceInterferenceMatrix(form, createMissing, p, "bIntBg", "mIntBg", col3, ry, mtxH, rightWidth, includeGmao: false);
            ry += SectionGap;

            PlaceFullTrsBlock(form, createMissing, p, "Bg", col3, col3 + ColGap, ry, bgRightStep);
        }

        private void BuildSiroperieTab(Form form, bool createMissing, int top, int col1, int col2, int col3, int rightWidth, int areaHeight)
        {
            const int p = PaneSiroperie;
            int y = PlaceCommonBaseBlock(form, createMissing, p, "Sir", ProductionUnitType.Siroperie, col1, col2, top);
            y += SectionGap;

            // V3 Section 2.3 & 4.1 : retrait Type de sirop, Technicien, Équipe fab., Quart fab. ; ajout Nb cuves + Volume fabriqué (L)
            PlaceHeader(form, createMissing, p, "hSi1", "| Identification de la préparation", col1, y);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lSiCuve", "tSiCuve", "N° de cuve", "U_GAS_SI_CUVE", col1, y, readOnly: true);
            PlaceEdit(form, createMissing, p, "lSiLot", "tSiLot", "N° de lot sirop", "U_GAS_SI_LOT", col2, y);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lSiProd", "tSiProd", "Produit", "U_GAS_SI_PRODUIT", col1, y, readOnly: true);
            PlaceEdit(form, createMissing, p, "lSiNbU", "tSiNbU", "Nb cuves fabriquées", "U_GAS_SI_NB_UNIT", col2, y);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lSiVolFb", "tSiVolFb", "Volume fabriqué (L)", "U_GAS_SI_VOL_FAB", col1, y, readOnly: true);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lSiHFD", "tSiHFD", "Début fabrication", "U_GAS_SI_H_FAB_D", col1, y);
            PlaceEdit(form, createMissing, p, "lSiHFF", "tSiHFF", "Fin fabrication", "U_GAS_SI_H_FAB_F", col2, y);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lSiHPD", "tSiHPD", "Début pasteurisation", "U_GAS_SI_H_PAS_D", col1, y);
            PlaceEdit(form, createMissing, p, "lSiHPF", "tSiHPF", "Fin pasteurisation", "U_GAS_SI_H_PAS_F", col2, y);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lSiHMD", "tSiHMD", "Début mélange", "U_GAS_SI_H_MEL_D", col1, y);
            PlaceEdit(form, createMissing, p, "lSiHMF", "tSiHMF", "Fin mélange", "U_GAS_SI_H_MEL_F", col2, y);
            y += RowStep + SectionGap;

            PlaceHeader(form, createMissing, p, "hSi3", "| Paramètres process", col1, y);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lSiBrxS", "tSiBrxS", "Brix sirop simple (°Bx)", "U_GAS_SI_BRIX_S", col1, y);
            PlaceEdit(form, createMissing, p, "lSiTemp", "tSiTemp", "Temp. dissolution (°C)", "U_GAS_SI_TEMP_DIS", col2, y);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lSiBrxF", "tSiBrxF", "Brix sirop fini (°Bx)", "U_GAS_SI_BRIX_F", col1, y);
            PlaceEdit(form, createMissing, p, "lSiTpsD", "tSiTpsD", "Temps dissolution (Min)", "U_GAS_SI_TPS_DIS", col2, y);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lSiPh", "tSiPh", "pH sirop fini", "U_GAS_SI_PH", col1, y);
            PlaceEdit(form, createMissing, p, "lSiDens", "tSiDens", "Densité sirop fini (kg/L)", "U_GAS_SI_DENSITE", col2, y);
            y += RowStep + SectionGap;

            PlaceHeader(form, createMissing, p, "hSi4", "| Réalisation de la préparation", col1, y);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lSiVolS", "tSiVolS", "Vol. sirop simple (L)", "U_GAS_SI_VOL_SIMP", col1, y);
            PlaceEdit(form, createMissing, p, "lSiVolT", "tSiVolT", "Volume transféré (L)", "U_GAS_SI_VOL_TR", col2, y);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lSiEauD", "tSiEauD", "Eau dilution (L)", "U_GAS_SI_VOL_DIL", col1, y);
            PlaceEdit(form, createMissing, p, "lSiVRes", "tSiVRes", "Vol. résiduel cuve (L)", "U_GAS_SI_VOL_RES", col2, y);
            y += RowStep;

            PlaceEdit(form, createMissing, p, "lSiVolF", "tSiVolF", "Volume sirop fini (L)", "U_GAS_SI_VOL_FIN", col1, y);
            PlaceEdit(form, createMissing, p, "lSiPert", "tSiPert", "Pertes et purges (L)", "U_GAS_SI_PERTES", col2, y);

            // Colonne droite : Matières premières + Interférences (7 colonnes, sans N° GMAO) + Bloc Temps & TRS/TRG complet
            int ry = top;
            const int bgRightStep = 14;
            int eachMtxH = Math.Max(50, (areaHeight - 230) / 2);
            PlaceHeader(form, createMissing, p, "hSi2", "| Matières premières consommées (nomenclature & lots)", col3, ry);
            ry += RowStep;
            ry = PlaceSiroperieMpMatrix(form, createMissing, p, col3, ry, eachMtxH, rightWidth);
            ry += SectionGap;

            PlaceHeader(form, createMissing, p, "hSi5", "| Tableau des interférences — multi-lignes", col3, ry);
            ry += RowStep;
            ry = PlaceInterferenceMatrix(form, createMissing, p, "bIntSir", "mIntSir", col3, ry, eachMtxH, rightWidth, includeGmao: false);
            ry += SectionGap;

            PlaceFullTrsBlock(form, createMissing, p, "Sir", col3, col3 + ColGap, ry, bgRightStep);
        }

        private int PlaceFullTrsBlock(Form form, bool createMissing, int pane, string prefix, int col1, int col2, int y, int step = RowStep)
        {
            PlaceHeader(form, createMissing, pane, $"hTm{prefix}", "| Gestion du temps de production & TRS / TRG", col1, y);
            y += RowStep;

            PlaceEdit(form, createMissing, pane, $"lTO{prefix}", $"tTO{prefix}", "Temps d'ouverture (Min)", "U_GAS_TPS_OUV", col1, y, readOnly: true);
            PlaceEdit(form, createMissing, pane, $"lTN{prefix}", $"tTN{prefix}", "Temps non requis (Min)", "U_GAS_TPS_NREQ", col2, y, readOnly: true);
            y += step;

            PlaceEdit(form, createMissing, pane, $"lMM{prefix}", $"tMM{prefix}", "Dont manque matière (Min)", "U_GAS_TPS_MANQ", col1, y, readOnly: true);
            PlaceEdit(form, createMissing, pane, $"lTR{prefix}", $"tTR{prefix}", "Temps requis (Min)", "U_GAS_TPS_REQ", col2, y, readOnly: true);
            y += step;

            PlaceEdit(form, createMissing, pane, $"lPD{prefix}", $"tPD{prefix}", "Perte de disponibilité (Min)", "U_GAS_PERTE_DISP", col1, y, readOnly: true);
            PlaceEdit(form, createMissing, pane, $"lTM{prefix}", $"tTM{prefix}", "Temps de marche (Min)", "U_GAS_TPS_MARCHE", col2, y, readOnly: true);
            y += step;

            PlaceEdit(form, createMissing, pane, $"lNT{prefix}", $"tNT{prefix}", "Temps net (Min)", "U_GAS_TPS_NET", col1, y, readOnly: true);
            PlaceEdit(form, createMissing, pane, $"lPV{prefix}", $"tPV{prefix}", "Perte opératoire (Min)", "U_GAS_PERTE_VIT", col2, y, readOnly: true);
            y += step;

            PlaceEdit(form, createMissing, pane, $"lPQ{prefix}", $"tPQ{prefix}", "Perte qualité (Min)", "U_GAS_PERTE_QUAL", col1, y, readOnly: true);
            PlaceEdit(form, createMissing, pane, $"lTU{prefix}", $"tTU{prefix}", "Temps utile (Min)", "U_GAS_TPS_UTILE", col2, y, readOnly: true);
            y += step;

            PlaceEdit(form, createMissing, pane, $"lTA{prefix}", $"tTA{prefix}", "Temps d'arrêt total (Min)", "U_GAS_TPS_ARR", col1, y, readOnly: true);
            PlaceEdit(form, createMissing, pane, $"lQP{prefix}", $"tQP{prefix}", "Quantité produite (u)", "U_GAS_QTE_PROD", col2, y, readOnly: true);
            y += step;

            PlaceEdit(form, createMissing, pane, $"lQB{prefix}", $"tQB{prefix}", "Quantité bonne (u)", "U_GAS_QTE_BONNE", col1, y, readOnly: true);
            PlaceEdit(form, createMissing, pane, $"lTD{prefix}", $"tTD{prefix}", "Taux de disponibilité (%)", "U_GAS_TX_DISP", col2, y, readOnly: true);
            y += step;

            PlaceEdit(form, createMissing, pane, $"lTP{prefix}", $"tTP{prefix}", "Taux de performance (%)", "U_GAS_TX_PERF", col1, y, readOnly: true);
            PlaceEdit(form, createMissing, pane, $"lTQ{prefix}", $"tTQ{prefix}", "Taux de qualité (%)", "U_GAS_TX_QUAL", col2, y, readOnly: true);
            y += step;

            PlaceEdit(form, createMissing, pane, $"lRS{prefix}", $"tRS{prefix}", "TRS (%)", "U_GAS_TRS", col1, y, readOnly: true);
            PlaceEdit(form, createMissing, pane, $"lRG{prefix}", $"tRG{prefix}", "TRG (%)", "U_GAS_TRG", col2, y, readOnly: true);
            y += step;

            PlaceEdit(form, createMissing, pane, $"lDB{prefix}", $"tDB{prefix}", "Débit bon global (u/h)", "U_GAS_DEBIT_BON", col1, y, readOnly: true);
            return y + step;
        }

        private FormSessionState GetOrCreateSession(Form form)
        {
            if (!_formSessions.TryGetValue(form.UniqueID, out var state))
            {
                state = new FormSessionState();
                _formSessions[form.UniqueID] = state;
            }
            return state;
        }

        private static void HideLegacySuiviProductionTab(Form form)
        {
            foreach (string uid in new[] { "uaf_0", "uaf_1" })
            {
                try
                {
                    var it = form.Items.Item(uid);
                    if (it != null && it.Type == BoFormItemTypes.it_FOLDER && it.Visible)
                    {
                        it.Visible = false;
                    }
                }
                catch { }
            }
        }

        private void ApplyTabBarVisibility(Form form, ProductionUnitType unitType)
        {
            HideLegacySuiviProductionTab(form);
            var cfg = _visibilityService.ResolveForUnit(unitType);

            var tabs = new (string Uid, bool Visible, int Width, int Pane)[]
            {
                ("tabCO2", cfg.ShowCo2Tab, 48, PaneCo2),
                ("tabPL", cfg.ShowPlasturgieTab, 68, PanePlasturgie),
                ("tabBG", cfg.ShowBgTab, 46, PaneBg),
                ("tabSIR", cfg.ShowSiroperieTab, 64, PaneSiroperie)
            };

            // Si l'utilisateur était sur un onglet personnalisé qui devient masqué, revenir sur Contenus (Pane 1)
            foreach (var t in tabs)
            {
                if (!t.Visible && form.PaneLevel == t.Pane)
                {
                    form.PaneLevel = 1;
                    try { ((Folder)form.Items.Item("112").Specific).Select(); } catch { }
                    break;
                }
            }

            int nextLeft = -1;
            try
            {
                string anchorUid = FindStandardAnchorFolderUid(form, "1320002137");
                var anchor = form.Items.Item(anchorUid);
                nextLeft = anchor.Left + anchor.Width;
            }
            catch { }

            foreach (var t in tabs)
            {
                try
                {
                    var it = form.Items.Item(t.Uid);
                    it.Visible = t.Visible;
                    if (t.Visible && nextLeft > 0)
                    {
                        it.Left = nextLeft;
                        it.Width = t.Width;
                        nextLeft += t.Width;
                    }
                }
                catch { }
            }

            string qrtUid = unitType == ProductionUnitType.Co2 ? "cQrCo2"
                : unitType == ProductionUnitType.Plasturgie ? "cQrPl"
                : unitType == ProductionUnitType.Bg ? "cQrBg"
                : unitType == ProductionUnitType.Siroperie ? "cQrSir"
                : null;
            if (!string.IsNullOrEmpty(qrtUid) && ItemExists(form, qrtUid))
            {
                try
                {
                    var cmb = (ComboBox)form.Items.Item(qrtUid).Specific;
                    PopulateShiftCombo(cmb, unitType);
                }
                catch { }
            }

            GetOrCreateSession(form).AppliedUnitVisibility = unitType;
        }

        private void EnsureActiveUnitTabVisibleOnError(Form form, ProductionUnitType unitType)
        {
            int targetPane = 0;
            string tabUid = null;
            switch (unitType)
            {
                case ProductionUnitType.Co2: targetPane = PaneCo2; tabUid = "tabCO2"; break;
                case ProductionUnitType.Plasturgie: targetPane = PanePlasturgie; tabUid = "tabPL"; break;
                case ProductionUnitType.Bg: targetPane = PaneBg; tabUid = "tabBG"; break;
                case ProductionUnitType.Siroperie: targetPane = PaneSiroperie; tabUid = "tabSIR"; break;
            }

            if (targetPane > 0 && form.PaneLevel != targetPane)
            {
                ActivateCustomTab(form, targetPane);
                if (!string.IsNullOrEmpty(tabUid) && ItemExists(form, tabUid))
                {
                    try { ((Folder)form.Items.Item(tabUid).Specific).Select(); } catch { }
                }
            }
        }

        private void ResolveAndWriteTeamLeaderName(Form form)
        {
            if (_repository == null) return;
            var ds = form.DataSources.DBDataSources.Item("OIGN");
            var session = GetOrCreateSession(form);

            string activeEditUid = form.PaneLevel == PaneCo2 ? "tCECo2"
                : form.PaneLevel == PanePlasturgie ? "tCEPl"
                : form.PaneLevel == PaneBg ? "tCEBg"
                : form.PaneLevel == PaneSiroperie ? "tCESir"
                : null;

            string code = null;
            if (!string.IsNullOrEmpty(activeEditUid) && ItemExists(form, activeEditUid))
            {
                try { code = ((EditText)form.Items.Item(activeEditUid).Specific).Value?.Trim(); }
                catch { }
            }
            if (code == null)
            {
                code = ds.GetValue("U_GAS_CHEF_EQ", 0)?.Trim() ?? string.Empty;
            }

            if (!string.Equals(session.LastLeaderCode, code, StringComparison.OrdinalIgnoreCase))
            {
                session.LastLeaderCode = code;
                session.CachedLeaderName = string.IsNullOrEmpty(code)
                    ? string.Empty
                    : (_repository.GetTeamLeaderName(code) ?? string.Empty);

                if (!string.IsNullOrEmpty(code) && string.IsNullOrEmpty(session.CachedLeaderName))
                {
                    try
                    {
                        _sboApp.StatusBar.SetText(
                            $"[GPAO] Code Chef Équipe '{code}' introuvable dans le référentiel employés (OHEM).",
                            BoMessageTime.bmt_Short,
                            BoStatusBarMessageType.smt_Warning);
                    }
                    catch { }
                }
            }

            int targetPane = form.PaneLevel >= PaneCo2 ? form.PaneLevel : GetPaneForUnit(session.LineRef?.UnitType ?? ProductionUnitType.Aucune);
            if (targetPane > 0 && !_writingForms.Contains(form.UniqueID))
            {
                _writingForms.Add(form.UniqueID);
                form.Freeze(true);
                try
                {
                    SetBoundItemValue(form, targetPane, "U_GAS_NOM_CHEF", session.CachedLeaderName);
                }
                finally
                {
                    form.Freeze(false);
                    _writingForms.Remove(form.UniqueID);
                }
            }
            TryFormUpdate(form);
        }

        private void SyncReferentialsAndVisibility(Form form, bool forceReload)
        {
            var session = GetOrCreateSession(form);
            var (baseEntry, orderDocNum, itemCode, contentQty, docDateRaw) = ReadLiveContentSummary(form);

            bool ofOrItemChanged = forceReload ||
                baseEntry != session.CachedBaseEntry ||
                orderDocNum != session.CachedOrderDocNum ||
                !string.Equals(itemCode, session.CachedItemCode, StringComparison.OrdinalIgnoreCase);

            bool qtyOrDateChanged = contentQty != session.LastContentQty ||
                !string.Equals(docDateRaw, session.LastDocDateRaw, StringComparison.Ordinal);

            if (!ofOrItemChanged && !qtyOrDateChanged)
            {
                return;
            }

            if (ofOrItemChanged && _repository != null)
            {
                var itemRef = !string.IsNullOrEmpty(itemCode)
                    ? _repository.GetItemMaster(itemCode)
                    : null;

                int bppHint = itemRef?.BottlesPerPack ?? 0;
                ProductionOrderRef ofRef = null;
                if (baseEntry > 0)
                {
                    ofRef = _repository.GetProductionOrder(baseEntry, contentQty, bppHint);
                }
                else if (orderDocNum > 0)
                {
                    ofRef = _repository.GetProductionOrderByDocNum(orderDocNum, contentQty, bppHint);
                }
                ofRef = ofRef ?? new ProductionOrderRef();

                if (itemRef == null && !string.IsNullOrEmpty(ofRef.ItemCode))
                {
                    itemRef = _repository.GetItemMaster(ofRef.ItemCode, ofRef.LineFormat);
                    if (string.IsNullOrEmpty(itemCode)) itemCode = ofRef.ItemCode;
                }
                itemRef = itemRef ?? new ItemMasterRef();

                if (string.IsNullOrEmpty(itemRef.Format) && !string.IsNullOrEmpty(ofRef.LineFormat))
                {
                    itemRef.Format = ofRef.LineFormat;
                }
                if (itemRef.NetContentMl <= 0m && !string.IsNullOrEmpty(itemRef.Format))
                {
                    itemRef.NetContentMl = HanaProductionRepository.ParseFormatToMl(itemRef.Format);
                }
                if (itemRef.BottlesPerPack > 0 && bppHint == 0 && (ofRef.PlannedPreformsQty > 0m || ofRef.BasePreformsPerUnit > 0m))
                {
                    ofRef.BomPreformsForReceiptQty = HanaProductionRepository.ComputeBomPreformCeiling(
                        ofRef.PlannedPreformsQty,
                        ofRef.BasePreformsPerUnit,
                        ofRef.PlannedOrderQty,
                        ofRef.CompletedOrderQty,
                        contentQty,
                        itemRef.BottlesPerPack);
                }

                ProductionLineRef lineRef;
                if (ofRef.LineDocEntry > 0 || !string.IsNullOrEmpty(ofRef.LineCode))
                {
                    lineRef = _repository.GetProductionLine(ofRef.LineCode, ofRef.LineDocEntry, ofRef)
                        ?? new ProductionLineRef { UnitType = ProductionUnitType.Aucune };
                }
                else
                {
                    string savedLine = form.DataSources.DBDataSources.Item("OIGN").GetValue("U_GAS_BG_LIGNE", 0)?.Trim();
                    lineRef = !string.IsNullOrEmpty(savedLine)
                        ? (_repository.GetProductionLine(savedLine) ?? new ProductionLineRef { UnitType = ProductionUnitType.Aucune })
                        : new ProductionLineRef { UnitType = ProductionUnitType.Aucune };
                }

                session.CachedBaseEntry = baseEntry;
                session.CachedOrderDocNum = orderDocNum;
                session.CachedItemCode = itemCode ?? string.Empty;
                session.OrderRef = ofRef;
                session.LineRef = lineRef;
                session.ItemRef = itemRef;
            }
            else if (qtyOrDateChanged)
            {
                int bpp = session.ItemRef?.BottlesPerPack > 0 ? session.ItemRef.BottlesPerPack : (session.LineRef?.BottlesPerPack ?? 0);
                session.OrderRef.BomPreformsForReceiptQty = HanaProductionRepository.ComputeBomPreformCeiling(
                    session.OrderRef.PlannedPreformsQty,
                    session.OrderRef.BasePreformsPerUnit,
                    session.OrderRef.PlannedOrderQty,
                    session.OrderRef.CompletedOrderQty,
                    contentQty,
                    bpp);
            }

            session.LastContentQty = contentQty;
            session.LastDocDateRaw = docDateRaw ?? string.Empty;

            var targetUnit = session.LineRef?.UnitType ?? ProductionUnitType.Aucune;
            if (forceReload || session.AppliedUnitVisibility != targetUnit)
            {
                ApplyTabBarVisibility(form, targetUnit);
            }

            if (targetUnit != ProductionUnitType.Aucune && (form.Mode == BoFormMode.fm_ADD_MODE || form.Mode == BoFormMode.fm_UPDATE_MODE))
            {
                int targetPane = targetUnit == ProductionUnitType.Co2 ? PaneCo2
                    : targetUnit == ProductionUnitType.Plasturgie ? PanePlasturgie
                    : targetUnit == ProductionUnitType.Bg ? PaneBg
                    : targetUnit == ProductionUnitType.Siroperie ? PaneSiroperie
                    : 0;
                if (targetPane > 0)
                {
                    EnsurePaneBuilt(form, targetPane);
                }
                RecalculateForm(form);
            }
        }

        private static (int BaseEntry, int OrderDocNum, string ItemCode, decimal ContentQty, string DocDateRaw) ReadLiveContentSummary(Form form)
        {
            var ds = form.DataSources.DBDataSources.Item("OIGN");
            var ign1 = form.DataSources.DBDataSources.Item("IGN1");

            ResolveSystemFormBindingsOnce(form);

            string docDateRaw = null;
            if (!string.IsNullOrEmpty(_taxDateItemUid))
            {
                try { docDateRaw = ((EditText)form.Items.Item(_taxDateItemUid).Specific).Value?.Trim(); }
                catch { }
            }
            if (string.IsNullOrEmpty(docDateRaw)) docDateRaw = ds.GetValue("TaxDate", 0)?.Trim();
            if (string.IsNullOrEmpty(docDateRaw) && ItemExists(form, "9"))
            {
                try { docDateRaw = ((EditText)form.Items.Item("9").Specific).Value?.Trim(); }
                catch { }
            }
            if (string.IsNullOrEmpty(docDateRaw)) docDateRaw = ds.GetValue("DocDate", 0)?.Trim() ?? string.Empty;

            int baseEntry = ParseInt(ign1.GetValue("BaseEntry", 0));
            int orderDocNum = ParseInt(ign1.GetValue("BaseRef", 0));
            string itemCode = ign1.GetValue("ItemCode", 0)?.Trim() ?? string.Empty;
            decimal contentQty = ParseDecimal(ign1.GetValue("Quantity", 0));

            try
            {
                var mtx = (Matrix)form.Items.Item("13").Specific;
                int rowCount = mtx.RowCount;
                if (rowCount >= 1)
                {
                    if (!string.IsNullOrEmpty(_colOrderDocNumUid))
                    {
                        int liveDocNum = ParseInt(ReadMatrixCellString(mtx, _colOrderDocNumUid, 1));
                        if (liveDocNum > 0) orderDocNum = liveDocNum;
                    }
                    if (!string.IsNullOrEmpty(_colBaseEntryUid))
                    {
                        int liveBase = ParseInt(ReadMatrixCellString(mtx, _colBaseEntryUid, 1));
                        if (liveBase > 0) baseEntry = liveBase;
                    }
                    if (!string.IsNullOrEmpty(_colItemCodeUid))
                    {
                        string liveItem = ReadMatrixCellString(mtx, _colItemCodeUid, 1);
                        if (!string.IsNullOrEmpty(liveItem)) itemCode = liveItem;
                    }
                    if (!string.IsNullOrEmpty(_colQuantityUid))
                    {
                        decimal sumQty = 0m;
                        bool anyQty = false;
                        for (int r = 1; r <= rowCount; r++)
                        {
                            string rOrder = !string.IsNullOrEmpty(_colOrderDocNumUid) ? ReadMatrixCellString(mtx, _colOrderDocNumUid, r) : string.Empty;
                            string rItem = !string.IsNullOrEmpty(_colItemCodeUid) ? ReadMatrixCellString(mtx, _colItemCodeUid, r) : string.Empty;
                            if (string.IsNullOrEmpty(rOrder) && string.IsNullOrEmpty(rItem)) continue;

                            string qStr = ReadMatrixCellString(mtx, _colQuantityUid, r);
                            if (!string.IsNullOrEmpty(qStr))
                            {
                                sumQty += ParseDecimal(qStr);
                                anyQty = true;
                            }
                        }
                        if (anyQty) contentQty = sumQty;
                    }
                }
            }
            catch { }

            return (baseEntry, orderDocNum, itemCode, contentQty, docDateRaw);
        }

        private static string ReadMatrixCellString(Matrix mtx, string colUid, int row)
        {
            try { return ((EditText)mtx.Columns.Item(colUid).Cells.Item(row).Specific).Value?.Trim() ?? string.Empty; }
            catch { return string.Empty; }
        }

        private static void ResolveSystemFormBindingsOnce(Form form)
        {
            if (_mtx13ColsResolved) return;

            try
            {
                var mtx = (Matrix)form.Items.Item("13").Specific;
                int colCount = mtx.Columns.Count;
                for (int i = 0; i < colCount; i++)
                {
                    try
                    {
                        var col = mtx.Columns.Item(i);
                        string uid = col.UniqueID;
                        if (uid == "61") _colOrderDocNumUid = "61";

                        string table = col.DataBind?.TableName ?? string.Empty;
                        string alias = col.DataBind?.Alias ?? string.Empty;
                        if (!string.Equals(table, "IGN1", StringComparison.OrdinalIgnoreCase)) continue;

                        if (string.Equals(alias, "BaseEntry", StringComparison.OrdinalIgnoreCase))
                            _colBaseEntryUid = uid;
                        else if (string.Equals(alias, "BaseRef", StringComparison.OrdinalIgnoreCase) && string.IsNullOrEmpty(_colOrderDocNumUid))
                            _colOrderDocNumUid = uid;
                        else if (string.Equals(alias, "ItemCode", StringComparison.OrdinalIgnoreCase))
                            _colItemCodeUid = uid;
                        else if (string.Equals(alias, "Quantity", StringComparison.OrdinalIgnoreCase))
                            _colQuantityUid = uid;
                    }
                    catch { }
                }
                _mtx13ColsResolved = true;
            }
            catch { }

            if (string.IsNullOrEmpty(_taxDateItemUid))
            {
                foreach (string candidate in new[] { "38", "46", "10" })
                {
                    try
                    {
                        var it = form.Items.Item(candidate);
                        if (it.Type == BoFormItemTypes.it_EDIT)
                        {
                            var ed = (EditText)it.Specific;
                            if (string.Equals(ed.DataBind?.TableName, "OIGN", StringComparison.OrdinalIgnoreCase) &&
                                string.Equals(ed.DataBind?.Alias, "TaxDate", StringComparison.OrdinalIgnoreCase))
                            {
                                _taxDateItemUid = candidate;
                                break;
                            }
                        }
                    }
                    catch { }
                }
            }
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
            var session = GetOrCreateSession(form);
            var (_, _, _, contentQty, docDateRaw) = ReadLiveContentSummary(form);

            DateTime docDate = ParseSapDate(docDateRaw);
            var ofRef = session.OrderRef ?? new ProductionOrderRef();
            var lineRef = session.LineRef ?? new ProductionLineRef { UnitType = ProductionUnitType.Aucune };
            var itemRef = session.ItemRef ?? new ItemMasterRef();

            string chefCode = ds.GetValue("U_GAS_CHEF_EQ", 0)?.Trim() ?? string.Empty;
            string chefName = ds.GetValue("U_GAS_NOM_CHEF", 0)?.Trim() ?? string.Empty;
            if (!string.IsNullOrEmpty(chefCode) && string.IsNullOrEmpty(chefName) && _repository != null)
            {
                chefName = _repository.GetTeamLeaderName(chefCode) ?? string.Empty;
            }

            if (!session.ParametersLoaded && _repository != null)
            {
                session.Parameters = _repository.GetParameters();
                session.ParametersLoaded = true;
            }

            return new ProductionTrackingDocument
            {
                DocNum = ParseInt(ds.GetValue("DocNum", 0)),
                DocumentDate = docDate,
                ContentTabQuantity = contentQty,
                ProductionOrder = ofRef,
                Line = lineRef,
                Item = itemRef,
                Parameters = session.Parameters ?? new GpaoParameters(),
                Common = new CommonTrackingData
                {
                    Team = ds.GetValue("U_GAS_EQUIPE", 0)?.Trim(),
                    TeamLeaderCode = chefCode,
                    TeamLeaderName = chefName,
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
                    LineCode = !string.IsNullOrEmpty(lineRef.Code) ? lineRef.Code : (ds.GetValue("U_GAS_BG_LIGNE", 0)?.Trim() ?? string.Empty),
                    DayName = ds.GetValue("U_GAS_BG_JOUR", 0)?.Trim(),
                    ProductionCode = ds.GetValue("U_GAS_BG_CODE_PRD", 0)?.Trim(),
                    ProductName = !string.IsNullOrEmpty(itemRef.ItemName) ? itemRef.ItemName : (ds.GetValue("U_GAS_BG_PRODUIT", 0)?.Trim() ?? string.Empty),
                    Format = !string.IsNullOrEmpty(itemRef.Format) ? itemRef.Format : (ds.GetValue("U_GAS_BG_FORMAT", 0)?.Trim() ?? string.Empty),
                    PreformType = ds.GetValue("U_GAS_BG_PREF_TYP", 0)?.Trim(),
                    CapType = ds.GetValue("U_GAS_BG_BOUC_TYP", 0)?.Trim(),
                    BatchNumber = ds.GetValue("U_GAS_BG_LOT", 0)?.Trim(),
                    SetCadenceBtlePerHour = lineRef.NominalCadence > 0m ? lineRef.NominalCadence : ParseNullableDecimal(ds.GetValue("U_GAS_BG_CADENCE", 0)),
                    ValveCount = lineRef.NominalValves > 0 ? lineRef.NominalValves : ParseNullableInt(ds.GetValue("U_GAS_BG_VANNES", 0)),
                    MoldCount = lineRef.NominalMolds > 0 ? lineRef.NominalMolds : ParseNullableInt(ds.GetValue("U_GAS_BG_MOULES", 0)),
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
                    ProductName = !string.IsNullOrEmpty(itemRef.ItemName) ? itemRef.ItemName : (ds.GetValue("U_GAS_SI_PRODUIT", 0)?.Trim() ?? string.Empty),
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
                    MaterialLines = lineRef.UnitType == ProductionUnitType.Siroperie ? ReadSiroperieMpFromMatrix(form) : new List<SiroperieMaterialLine>()
                },
                Interferences = ReadInterferencesFromMatrix(form, lineRef.UnitType)
            };
        }

        private static int GetPaneForUnit(ProductionUnitType unitType) =>
            unitType == ProductionUnitType.Co2 ? PaneCo2
            : unitType == ProductionUnitType.Plasturgie ? PanePlasturgie
            : unitType == ProductionUnitType.Bg ? PaneBg
            : unitType == ProductionUnitType.Siroperie ? PaneSiroperie
            : 0;

        private void WriteCalculatedFieldsToForm(Form form, ProductionTrackingDocument doc, TrsTrgResult trs)
        {
            var unitType = doc.Line?.UnitType ?? ProductionUnitType.Aucune;
            int targetPane = GetPaneForUnit(unitType);
            if (targetPane <= 0) return;

            EnsurePaneBuilt(form, targetPane);

            if (_writingForms.Contains(form.UniqueID)) return;
            _writingForms.Add(form.UniqueID);

            var ds = form.DataSources.DBDataSources.Item("OIGN");
            int savedPane = form.PaneLevel;
            form.Freeze(true);
            try
            {
                if (savedPane != targetPane)
                    form.PaneLevel = targetPane;

                if (!string.IsNullOrEmpty(doc.Common.TeamLeaderName))
                    SetBoundItemValue(form, targetPane, "U_GAS_NOM_CHEF", doc.Common.TeamLeaderName);

                if (doc.Common.StartDate.HasValue)
                    SetBoundItemValue(form, targetPane, "U_GAS_DATE_DEB", doc.Common.StartDate.Value.ToString("yyyyMMdd"));
                SetBoundItemValue(form, targetPane, "U_GAS_HEURE_DEB", doc.Common.StartTime.HasValue ? doc.Common.StartTime.Value.ToString(@"hh\:mm") : string.Empty);

                if (doc.Common.EndDate.HasValue)
                    SetBoundItemValue(form, targetPane, "U_GAS_DATE_FIN", doc.Common.EndDate.Value.ToString("yyyyMMdd"));
                SetBoundItemValue(form, targetPane, "U_GAS_HEURE_FIN", doc.Common.EndTime.HasValue ? doc.Common.EndTime.Value.ToString(@"hh\:mm") : string.Empty);

                if (unitType == ProductionUnitType.Bg || unitType == ProductionUnitType.Conditionnement)
                {
                    SetBoundItemValue(form, targetPane, "U_GAS_TOT_CONF_PK", doc.Common.TotalConformEndOfLinePacks.ToString(CultureInfo.InvariantCulture));
                    SetBoundItemValue(form, targetPane, "U_GAS_ECART_PK", doc.Common.PackagingVariancePacks.ToString(CultureInfo.InvariantCulture));
                }

                if (unitType == ProductionUnitType.Co2)
                {
                    SetBoundItemValue(form, targetPane, "U_GAS_CO2_QTE_PRD", doc.Co2.ProducedQty.ToString(CultureInfo.InvariantCulture));
                    SetBoundItemValue(form, targetPane, "U_GAS_CO2_QTE_STK", doc.Co2.StoredQty.ToString(CultureInfo.InvariantCulture));
                    SetBoundItemValue(form, targetPane, "U_GAS_CO2_ECART", (doc.Co2.ProducedQty - doc.Co2.StoredQty).ToString(CultureInfo.InvariantCulture));
                }
                else if (unitType == ProductionUnitType.Plasturgie)
                {
                    SetBoundItemValue(form, targetPane, "U_GAS_PL_NB_UNIT", doc.Plasturgie.StorageUnitCount.ToString(CultureInfo.InvariantCulture));
                    SetBoundItemValue(form, targetPane, "U_GAS_PL_QTE_PRD", doc.Plasturgie.ProducedQty.ToString(CultureInfo.InvariantCulture));
                    SetBoundItemValue(form, targetPane, "U_GAS_PL_QTE_FIN", doc.Plasturgie.EndOfProductionQty.ToString(CultureInfo.InvariantCulture));
                }
                else if (unitType == ProductionUnitType.Bg)
                {
                    SetBoundItemValue(form, targetPane, "U_GAS_BG_LIGNE", doc.Bg.LineCode ?? string.Empty);
                    SetBoundItemValue(form, targetPane, "U_GAS_BG_FORMAT", doc.Bg.Format ?? string.Empty);
                    SetBoundItemValue(form, targetPane, "U_GAS_BG_JOUR", doc.Bg.DayName ?? string.Empty);
                    SetBoundItemValue(form, targetPane, "U_GAS_BG_PRODUIT", doc.Bg.ProductName ?? string.Empty);
                    if (!string.IsNullOrEmpty(doc.Bg.ProductionCode) && string.IsNullOrWhiteSpace(SafeGetDsValue(ds, "U_GAS_BG_CODE_PRD")))
                        SetBoundItemValue(form, targetPane, "U_GAS_BG_CODE_PRD", doc.Bg.ProductionCode);
                    if (!string.IsNullOrEmpty(doc.Bg.PreformType) && string.IsNullOrWhiteSpace(SafeGetDsValue(ds, "U_GAS_BG_PREF_TYP")))
                        SetBoundItemValue(form, targetPane, "U_GAS_BG_PREF_TYP", doc.Bg.PreformType);
                    if (!string.IsNullOrEmpty(doc.Bg.CapType) && string.IsNullOrWhiteSpace(SafeGetDsValue(ds, "U_GAS_BG_BOUC_TYP")))
                        SetBoundItemValue(form, targetPane, "U_GAS_BG_BOUC_TYP", doc.Bg.CapType);
                    if (doc.Bg.SetCadenceBtlePerHour.HasValue)
                        SetBoundItemValue(form, targetPane, "U_GAS_BG_CADENCE", doc.Bg.SetCadenceBtlePerHour.Value.ToString(CultureInfo.InvariantCulture));
                    if (doc.Bg.MoldCount.HasValue)
                        SetBoundItemValue(form, targetPane, "U_GAS_BG_MOULES", doc.Bg.MoldCount.Value.ToString(CultureInfo.InvariantCulture));
                    if (doc.Bg.ValveCount.HasValue)
                        SetBoundItemValue(form, targetPane, "U_GAS_BG_VANNES", doc.Bg.ValveCount.Value.ToString(CultureInfo.InvariantCulture));
                    SetBoundItemValue(form, targetPane, "U_GAS_BG_CONT_ML", doc.Bg.NetContentMl.ToString(CultureInfo.InvariantCulture));
                    SetBoundItemValue(form, targetPane, "U_GAS_BG_TOT_PK", doc.Bg.TotalPacks.ToString(CultureInfo.InvariantCulture));
                }
                else if (unitType == ProductionUnitType.Siroperie)
                {
                    if (!string.IsNullOrEmpty(doc.Siroperie.TankNumber))
                        SetBoundItemValue(form, targetPane, "U_GAS_SI_CUVE", doc.Siroperie.TankNumber);
                    if (!string.IsNullOrEmpty(doc.Siroperie.ProductName))
                        SetBoundItemValue(form, targetPane, "U_GAS_SI_PRODUIT", doc.Siroperie.ProductName);
                    if (doc.Siroperie.FinishedSyrupProducedVolumeL.HasValue)
                    {
                        string volStr = doc.Siroperie.FinishedSyrupProducedVolumeL.Value.ToString(CultureInfo.InvariantCulture);
                        SetBoundItemValue(form, targetPane, "U_GAS_SI_VOL_FIN", volStr);
                        SetBoundItemValue(form, targetPane, "U_GAS_SI_VOL_FAB", volStr);
                    }
                }

                // TRS / TRG
                SetBoundItemValue(form, targetPane, "U_GAS_TPS_OUV", trs.OpeningTimeMin.ToString(CultureInfo.InvariantCulture));
                SetBoundItemValue(form, targetPane, "U_GAS_TPS_NREQ", trs.NonRequiredTimeMin.ToString(CultureInfo.InvariantCulture));
                SetBoundItemValue(form, targetPane, "U_GAS_TPS_MANQ", trs.MaterialShortageTimeMin.ToString(CultureInfo.InvariantCulture));
                SetBoundItemValue(form, targetPane, "U_GAS_TPS_REQ", trs.RequiredTimeMin.ToString(CultureInfo.InvariantCulture));
                SetBoundItemValue(form, targetPane, "U_GAS_PERTE_DISP", trs.AvailabilityLossMin.ToString(CultureInfo.InvariantCulture));
                SetBoundItemValue(form, targetPane, "U_GAS_TPS_MARCHE", trs.OperatingTimeMin.ToString(CultureInfo.InvariantCulture));
                SetBoundItemValue(form, targetPane, "U_GAS_TPS_NET", trs.NetTimeMin.ToString(CultureInfo.InvariantCulture));
                SetBoundItemValue(form, targetPane, "U_GAS_TPS_ARR", trs.TotalDowntimeMin.ToString(CultureInfo.InvariantCulture));
                SetBoundItemValue(form, targetPane, "U_GAS_TPS_UTILE", trs.UsefulTimeMin.ToString(CultureInfo.InvariantCulture));
                SetBoundItemValue(form, targetPane, "U_GAS_PERTE_VIT", trs.OperatingLossMin.ToString(CultureInfo.InvariantCulture));
                SetBoundItemValue(form, targetPane, "U_GAS_PERTE_QUAL", trs.QualityLossMin.ToString(CultureInfo.InvariantCulture));
                SetBoundItemValue(form, targetPane, "U_GAS_QTE_PROD", trs.ProducedQuantityUnits.ToString(CultureInfo.InvariantCulture));
                SetBoundItemValue(form, targetPane, "U_GAS_QTE_BONNE", trs.GoodQuantityUnits.ToString(CultureInfo.InvariantCulture));
                SetBoundItemValue(form, targetPane, "U_GAS_TX_DISP", (trs.AvailabilityRate * 100m).ToString(CultureInfo.InvariantCulture));
                SetBoundItemValue(form, targetPane, "U_GAS_TX_PERF", (trs.PerformanceRate * 100m).ToString(CultureInfo.InvariantCulture));
                SetBoundItemValue(form, targetPane, "U_GAS_TX_QUAL", (trs.QualityRate * 100m).ToString(CultureInfo.InvariantCulture));
                SetBoundItemValue(form, targetPane, "U_GAS_TRS", (trs.Trs * 100m).ToString(CultureInfo.InvariantCulture));
                SetBoundItemValue(form, targetPane, "U_GAS_TRG", (trs.Trg * 100m).ToString(CultureInfo.InvariantCulture));
                SetBoundItemValue(form, targetPane, "U_GAS_DEBIT_BON", trs.GoodOutputRatePerHour.ToString(CultureInfo.InvariantCulture));

                if (form.PaneLevel != savedPane)
                    form.PaneLevel = savedPane;
            }
            finally
            {
                form.Freeze(false);
                _writingForms.Remove(form.UniqueID);
            }

            TryFormUpdate(form);
        }

        private static void SetBoundItemValue(Form form, int pane, string udfAlias, string value)
        {
            if (!_udfToItemUid.TryGetValue((pane, udfAlias), out string itemUid)) return;
            try
            {
                var item = form.Items.Item(itemUid);
                string newVal = value ?? string.Empty;
                if (item.Type == BoFormItemTypes.it_EDIT)
                {
                    var edit = (EditText)item.Specific;
                    if (string.Equals(edit.Value ?? string.Empty, newVal, StringComparison.Ordinal))
                        return;

                    bool wasEnabled = item.Enabled;
                    if (!wasEnabled) item.Enabled = true;
                    try { edit.Value = newVal; }
                    finally { if (!wasEnabled) try { item.Enabled = false; } catch { } }
                }
                else if (item.Type == BoFormItemTypes.it_COMBO_BOX && !string.IsNullOrEmpty(newVal))
                {
                    var combo = (ComboBox)item.Specific;
                    string current = combo.Selected?.Value ?? string.Empty;
                    if (string.Equals(current, newVal, StringComparison.OrdinalIgnoreCase))
                        return;

                    bool wasEnabled = item.Enabled;
                    if (!wasEnabled) item.Enabled = true;
                    try { combo.Select(newVal, BoSearchKey.psk_ByValue); }
                    catch { }
                    finally { if (!wasEnabled) try { item.Enabled = false; } catch { } }
                }
            }
            catch { }
        }

        private static string SafeGetDsValue(DBDataSource ds, string field)
        {
            try { return ds.GetValue(field, 0)?.Trim() ?? string.Empty; }
            catch { return string.Empty; }
        }

        private static void TryFormUpdate(Form form)
        {
            try { form.Update(); } catch { }
        }

        private static bool IsTeamLeaderCodeItem(string itemUid) =>
            itemUid == "tCECo2" || itemUid == "tCEPl" || itemUid == "tCEBg" || itemUid == "tCESir";

        private static bool IsInterferenceMatrix(string itemUid) =>
            itemUid == "mIntCo2" || itemUid == "mIntPl" || itemUid == "mIntBg" || itemUid == "mIntSir";

        private static bool IsFieldExitWarningItem(string itemUid) =>
            itemUid == "tBgCadO" || itemUid == "tBgMoulF" || itemUid == "tBgVanF" ||
            itemUid == "tBgPrfCh" || itemUid == "tBgPrfSf" || itemUid == "tBgPrfCn" ||
            itemUid == "tBgBtlS" || itemUid == "tBgBlcP" || itemUid == "tBgPal" || itemUid == "tBgVrac" ||
            itemUid == "tCo2Fin" || itemUid == "tPlCad" || itemUid == "tPlCptF" ||
            itemUid == "tSiVolT" || itemUid == "tSiBrxF";

        private static bool IsRecalculationTriggerItem(string itemUid) =>
            itemUid == "13" || itemUid == "9" || itemUid == "10" || itemUid == "38" || itemUid == "46" ||
            itemUid == "cQrCo2" || itemUid == "cQrPl" || itemUid == "cQrBg" || itemUid == "cQrSir" ||
            IsTeamLeaderCodeItem(itemUid) || IsInterferenceMatrix(itemUid) ||
            itemUid == "tBgBtlS" || itemUid == "tBgCadO" ||
            itemUid == "tBgPal" || itemUid == "tBgVrac" || itemUid == "tBgLabo" || itemUid == "tBgReb" ||
            itemUid == "cPlStck" || itemUid == "tPlDeb" || itemUid == "tPlFin" || itemUid == "tPlQteU" ||
            itemUid == "tCo2Deb" || itemUid == "tCo2Fin" ||
            itemUid == "tSiVolS" || itemUid == "tSiEauD" || itemUid == "tSiPert";

        private static string FindStandardAnchorFolderUid(Form form, string preferredUid)
        {
            if (!string.IsNullOrEmpty(_cachedAnchorFolderUid))
            {
                try
                {
                    var cached = form.Items.Item(_cachedAnchorFolderUid);
                    if (cached != null && cached.Type == BoFormItemTypes.it_FOLDER)
                        return _cachedAnchorFolderUid;
                }
                catch { }
            }

            foreach (string candidate in new[] { preferredUid, "1320002138", "255000008", "112", "57" })
            {
                try
                {
                    var pref = form.Items.Item(candidate);
                    if (pref != null && pref.Type == BoFormItemTypes.it_FOLDER)
                    {
                        _cachedAnchorFolderUid = candidate;
                        return candidate;
                    }
                }
                catch { }
            }

            string bestUid = preferredUid;
            int maxRight = -1;
            for (int i = 0; i < form.Items.Count; i++)
            {
                var it = form.Items.Item(i);
                if (it.Type == BoFormItemTypes.it_FOLDER &&
                    it.Visible &&
                    !it.UniqueID.StartsWith("uaf_", StringComparison.OrdinalIgnoreCase) &&
                    (it.Left + it.Width) > maxRight)
                {
                    maxRight = it.Left + it.Width;
                    bestUid = it.UniqueID;
                }
            }
            _cachedAnchorFolderUid = bestUid;
            GpaoDiagnostics.Log($"[OIGN FOLDER ANCHOR] discovered={bestUid}");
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

        private static void PlaceHeader(Form form, bool createMissing, int pane, string uid, string title, int left, int top, bool bold = true)
        {
            if (_batchItemsXml != null)
            {
                if (createMissing)
                {
                    int ts = bold ? 1 : 0;
                    _batchItemsXml.Append($"<item uid=\"{XmlEsc(uid)}\" type=\"{(int)BoFormItemTypes.it_STATIC}\" left=\"{left}\" tab_order=\"0\" width=\"520\" top=\"{top}\" height=\"15\" visible=\"1\" enabled=\"1\" from_pane=\"{pane}\" to_pane=\"{pane}\" disp_desc=\"0\" right_just=\"0\" description=\"\" linkto=\"\" forecolor=\"-1\" backcolor=\"-1\" text_style=\"{ts}\" font_size=\"-1\" supp_zeros=\"0\" AffectsFormMode=\"0\"><specific caption=\"{XmlEsc(title)}\" /></item>");
                }
                else
                {
                    _batchItemsXml.Append($"<item uid=\"{XmlEsc(uid)}\" left=\"{left}\" top=\"{top}\" width=\"520\" height=\"15\" />");
                }
                return;
            }

            Item item;
            if (createMissing)
            {
                item = form.Items.Add(uid, BoFormItemTypes.it_STATIC);
                item.FromPane = pane;
                item.ToPane = pane;
                if (bold) item.TextStyle = 1; // Bold
                ((StaticText)item.Specific).Caption = title;
            }
            else
            {
                item = form.Items.Item(uid);
            }
            item.Left = left;
            item.Top = top;
            item.Width = 520;
            item.Height = 15;
        }

        private static EditText PlaceEdit(
            Form form,
            bool createMissing,
            int pane,
            string lblUid,
            string txtUid,
            string caption,
            string udfAlias,
            int left,
            int top,
            bool readOnly = false)
        {
            _udfToItemUid[(pane, udfAlias)] = txtUid;
            if (_batchItemsXml != null)
            {
                if (createMissing)
                {
                    int en = readOnly ? 0 : 1;
                    _batchItemsXml.Append($"<item uid=\"{XmlEsc(lblUid)}\" type=\"{(int)BoFormItemTypes.it_STATIC}\" left=\"{left}\" tab_order=\"0\" width=\"{LabelWidth}\" top=\"{top}\" height=\"14\" visible=\"1\" enabled=\"1\" from_pane=\"{pane}\" to_pane=\"{pane}\" disp_desc=\"0\" right_just=\"0\" description=\"\" linkto=\"\" forecolor=\"-1\" backcolor=\"-1\" text_style=\"0\" font_size=\"-1\" supp_zeros=\"0\" AffectsFormMode=\"0\"><specific caption=\"{XmlEsc(caption)}\" /></item>");
                    _batchItemsXml.Append($"<item uid=\"{XmlEsc(txtUid)}\" type=\"{(int)BoFormItemTypes.it_EDIT}\" left=\"{left + EditOffset}\" tab_order=\"0\" width=\"{EditWidth}\" top=\"{top}\" height=\"14\" visible=\"1\" enabled=\"{en}\" from_pane=\"{pane}\" to_pane=\"{pane}\" disp_desc=\"0\" right_just=\"0\" description=\"\" linkto=\"\" forecolor=\"-1\" backcolor=\"-1\" text_style=\"0\" font_size=\"-1\" supp_zeros=\"0\" AffectsFormMode=\"1\"><specific TabOrder=\"0\"><databind databound=\"1\" table=\"OIGN\" alias=\"{XmlEsc(udfAlias)}\" /></specific></item>");
                }
                else
                {
                    _batchItemsXml.Append($"<item uid=\"{XmlEsc(lblUid)}\" left=\"{left}\" top=\"{top}\" width=\"{LabelWidth}\" height=\"14\" />");
                    _batchItemsXml.Append($"<item uid=\"{XmlEsc(txtUid)}\" left=\"{left + EditOffset}\" top=\"{top}\" width=\"{EditWidth}\" height=\"14\" />");
                }
                return null;
            }

            Item lblItem;
            Item txtItem;
            if (createMissing)
            {
                lblItem = form.Items.Add(lblUid, BoFormItemTypes.it_STATIC);
                lblItem.FromPane = pane;
                lblItem.ToPane = pane;
                ((StaticText)lblItem.Specific).Caption = caption;

                txtItem = form.Items.Add(txtUid, BoFormItemTypes.it_EDIT);
                txtItem.FromPane = pane;
                txtItem.ToPane = pane;
                txtItem.Enabled = !readOnly;
            }
            else
            {
                lblItem = form.Items.Item(lblUid);
                txtItem = form.Items.Item(txtUid);
            }

            lblItem.Left = left;
            lblItem.Top = top;
            lblItem.Width = LabelWidth;
            lblItem.Height = 14;

            txtItem.Left = left + EditOffset;
            txtItem.Top = top;
            txtItem.Width = EditWidth;
            txtItem.Height = 14;

            var edit = (EditText)txtItem.Specific;
            if (createMissing) edit.DataBind.SetBound(true, "OIGN", udfAlias);
            return edit;
        }

        private static ComboBox PlaceCombo(
            Form form,
            bool createMissing,
            int pane,
            string lblUid,
            string cmbUid,
            string caption,
            string udfAlias,
            int left,
            int top)
        {
            _udfToItemUid[(pane, udfAlias)] = cmbUid;
            if (_batchItemsXml != null)
            {
                if (createMissing)
                {
                    _batchItemsXml.Append($"<item uid=\"{XmlEsc(lblUid)}\" type=\"{(int)BoFormItemTypes.it_STATIC}\" left=\"{left}\" tab_order=\"0\" width=\"{LabelWidth}\" top=\"{top}\" height=\"14\" visible=\"1\" enabled=\"1\" from_pane=\"{pane}\" to_pane=\"{pane}\" disp_desc=\"0\" right_just=\"0\" description=\"\" linkto=\"\" forecolor=\"-1\" backcolor=\"-1\" text_style=\"0\" font_size=\"-1\" supp_zeros=\"0\" AffectsFormMode=\"0\"><specific caption=\"{XmlEsc(caption)}\" /></item>");
                    _batchItemsXml.Append($"<item uid=\"{XmlEsc(cmbUid)}\" type=\"{(int)BoFormItemTypes.it_COMBO_BOX}\" left=\"{left + EditOffset}\" tab_order=\"0\" width=\"{EditWidth}\" top=\"{top}\" height=\"14\" visible=\"1\" enabled=\"1\" from_pane=\"{pane}\" to_pane=\"{pane}\" disp_desc=\"1\" right_just=\"0\" description=\"\" linkto=\"\" forecolor=\"-1\" backcolor=\"-1\" text_style=\"0\" font_size=\"-1\" supp_zeros=\"0\" AffectsFormMode=\"1\"><specific TabOrder=\"0\"><databind databound=\"1\" table=\"OIGN\" alias=\"{XmlEsc(udfAlias)}\" /></specific></item>");
                }
                else
                {
                    _batchItemsXml.Append($"<item uid=\"{XmlEsc(lblUid)}\" left=\"{left}\" top=\"{top}\" width=\"{LabelWidth}\" height=\"14\" />");
                    _batchItemsXml.Append($"<item uid=\"{XmlEsc(cmbUid)}\" left=\"{left + EditOffset}\" top=\"{top}\" width=\"{EditWidth}\" height=\"14\" />");
                }
                return null;
            }

            Item lblItem;
            Item cmbItem;
            if (createMissing)
            {
                lblItem = form.Items.Add(lblUid, BoFormItemTypes.it_STATIC);
                lblItem.FromPane = pane;
                lblItem.ToPane = pane;
                ((StaticText)lblItem.Specific).Caption = caption;

                cmbItem = form.Items.Add(cmbUid, BoFormItemTypes.it_COMBO_BOX);
                cmbItem.FromPane = pane;
                cmbItem.ToPane = pane;
            }
            else
            {
                lblItem = form.Items.Item(lblUid);
                cmbItem = form.Items.Item(cmbUid);
            }

            lblItem.Left = left;
            lblItem.Top = top;
            lblItem.Width = LabelWidth;
            lblItem.Height = 14;

            cmbItem.Left = left + EditOffset;
            cmbItem.Top = top;
            cmbItem.Width = EditWidth;
            cmbItem.Height = 14;

            var combo = (ComboBox)cmbItem.Specific;
            if (createMissing) combo.DataBind.SetBound(true, "OIGN", udfAlias);
            return combo;
        }

        private static int PlaceInterferenceMatrix(Form form, bool createMissing, int pane, string btnUid, string mtxUid, int left, int top, int height, int width, bool includeGmao = true)
        {
            if (_batchItemsXml != null)
            {
                int libW = Math.Max(150, width - (includeGmao ? 500 : 415));
                if (createMissing)
                {
                    _postBatchActions?.Add(() => PlaceInterferenceMatrix(form, true, pane, btnUid, mtxUid, left, top, height, width, includeGmao));
                }
                else
                {
                    _batchItemsXml.Append($"<item uid=\"{XmlEsc(btnUid)}\" left=\"{left}\" top=\"{top}\" width=\"120\" height=\"15\" />");
                    _batchItemsXml.Append($"<item uid=\"{XmlEsc(mtxUid)}\" left=\"{left}\" top=\"{top + 18}\" width=\"{width}\" height=\"{height}\" />");
                    _postBatchActions?.Add(() => { try { ((Matrix)form.Items.Item(mtxUid).Specific).Columns.Item("colLib").Width = libW; } catch { } });
                }
                return top + 18 + height;
            }
            Item btn;
            Item mtxItem;
            if (createMissing)
            {
                EnsureUserDataSource(form, "udIntLine", BoDataType.dt_SHORT_NUMBER, 5);
                EnsureUserDataSource(form, "udIntMach", BoDataType.dt_SHORT_TEXT, 50);
                EnsureUserDataSource(form, "udIntDeb", BoDataType.dt_SHORT_TEXT, 5);
                EnsureUserDataSource(form, "udIntFin", BoDataType.dt_SHORT_TEXT, 5);
                EnsureUserDataSource(form, "udIntCat", BoDataType.dt_SHORT_TEXT, 25);
                EnsureUserDataSource(form, "udIntLib", BoDataType.dt_SHORT_TEXT, 254);
                EnsureUserDataSource(form, "udIntDur", BoDataType.dt_QUANTITY, 15);
                if (includeGmao) EnsureUserDataSource(form, "udIntGmao", BoDataType.dt_SHORT_TEXT, 30);

                btn = form.Items.Add(btnUid, BoFormItemTypes.it_BUTTON);
                btn.FromPane = pane;
                btn.ToPane = pane;
                ((Button)btn.Specific).Caption = "+ Interférence";

                mtxItem = form.Items.Add(mtxUid, BoFormItemTypes.it_MATRIX);
                mtxItem.FromPane = pane;
                mtxItem.ToPane = pane;
            }
            else
            {
                btn = form.Items.Item(btnUid);
                mtxItem = form.Items.Item(mtxUid);
            }

            btn.Left = left;
            btn.Top = top;
            btn.Width = 120;
            btn.Height = 15;

            mtxItem.Left = left;
            mtxItem.Top = top + 18;
            mtxItem.Width = width;
            mtxItem.Height = height;

            var mtx = (Matrix)mtxItem.Specific;
            int libWidth = Math.Max(150, width - (includeGmao ? 500 : 415));
            if (createMissing)
            {
                AddMatrixCol(mtx, "colLine", "#", 25, "udIntLine", BoFormItemTypes.it_EDIT, editable: false);
                AddMatrixCol(mtx, "colMach", "Machine", 110, "udIntMach", BoFormItemTypes.it_COMBO_BOX, editable: true);
                AddMatrixCol(mtx, "colDeb", "Début", 55, "udIntDeb", BoFormItemTypes.it_EDIT, editable: true);
                AddMatrixCol(mtx, "colFin", "Fin", 55, "udIntFin", BoFormItemTypes.it_EDIT, editable: true);
                var catCol = AddMatrixCol(mtx, "colCat", "Catégorie", 110, "udIntCat", BoFormItemTypes.it_COMBO_BOX, editable: true);
                catCol.ValidValues.Add("1", "Temps non requis");
                catCol.ValidValues.Add("2", "Panne");
                catCol.ValidValues.Add("3", "Réglage");
                catCol.ValidValues.Add("4", "Changement");
                catCol.ValidValues.Add("5", "Attente");
                catCol.ValidValues.Add("6", "Manque matière");
                AddMatrixCol(mtx, "colLib", "Libellé", libWidth, "udIntLib", BoFormItemTypes.it_EDIT, editable: true);
                AddMatrixCol(mtx, "colDur", "Durée", 55, "udIntDur", BoFormItemTypes.it_EDIT, editable: false);
                if (includeGmao)
                    AddMatrixCol(mtx, "colGmao", "N° GMAO", 85, "udIntGmao", BoFormItemTypes.it_EDIT, editable: true);
            }
            else
            {
                try { mtx.Columns.Item("colLib").Width = libWidth; } catch { }
            }

            return top + 18 + height;
        }

        private static int PlaceSiroperieMpMatrix(Form form, bool createMissing, int pane, int left, int top, int height, int width)
        {
            if (_batchItemsXml != null)
            {
                int desigW = Math.Max(130, width - 472);
                if (createMissing)
                {
                    _postBatchActions?.Add(() => PlaceSiroperieMpMatrix(form, true, pane, left, top, height, width));
                }
                else
                {
                    _batchItemsXml.Append($"<item uid=\"btnAddMp\" left=\"{left}\" top=\"{top}\" width=\"120\" height=\"15\" />");
                    _batchItemsXml.Append($"<item uid=\"mtxSiMp\" left=\"{left}\" top=\"{top + 18}\" width=\"{width}\" height=\"{height}\" />");
                    _postBatchActions?.Add(() => { try { ((Matrix)form.Items.Item("mtxSiMp").Specific).Columns.Item("colMpNm").Width = desigW; } catch { } });
                }
                return top + 18 + height;
            }
            Item btn;
            Item mtxItem;
            if (createMissing)
            {
                EnsureUserDataSource(form, "udMpCode", BoDataType.dt_SHORT_TEXT, 50);
                EnsureUserDataSource(form, "udMpName", BoDataType.dt_SHORT_TEXT, 100);
                EnsureUserDataSource(form, "udMpPlan", BoDataType.dt_QUANTITY, 15);
                EnsureUserDataSource(form, "udMpAct", BoDataType.dt_QUANTITY, 15);
                EnsureUserDataSource(form, "udMpUom", BoDataType.dt_SHORT_TEXT, 20);
                EnsureUserDataSource(form, "udMpLot", BoDataType.dt_SHORT_TEXT, 50);
                EnsureUserDataSource(form, "udMpExp", BoDataType.dt_DATE, 10);

                btn = form.Items.Add("btnAddMp", BoFormItemTypes.it_BUTTON);
                btn.FromPane = pane;
                btn.ToPane = pane;
                ((Button)btn.Specific).Caption = "+ Matière 1ère";

                mtxItem = form.Items.Add("mtxSiMp", BoFormItemTypes.it_MATRIX);
                mtxItem.FromPane = pane;
                mtxItem.ToPane = pane;
            }
            else
            {
                btn = form.Items.Item("btnAddMp");
                mtxItem = form.Items.Item("mtxSiMp");
            }

            btn.Left = left;
            btn.Top = top;
            btn.Width = 120;
            btn.Height = 15;

            mtxItem.Left = left;
            mtxItem.Top = top + 18;
            mtxItem.Width = width;
            mtxItem.Height = height;

            var mtx = (Matrix)mtxItem.Specific;
            int desigWidth = Math.Max(130, width - 472);
            if (createMissing)
            {
                AddMatrixCol(mtx, "colMpCd", "Article", 80, "udMpCode", BoFormItemTypes.it_EDIT, editable: true);
                AddMatrixCol(mtx, "colMpNm", "Désignation", desigWidth, "udMpName", BoFormItemTypes.it_EDIT, editable: true);
                AddMatrixCol(mtx, "colMpPl", "Qté Nom.", 70, "udMpPlan", BoFormItemTypes.it_EDIT, editable: false);
                AddMatrixCol(mtx, "colMpAc", "Qté Réelle", 75, "udMpAct", BoFormItemTypes.it_EDIT, editable: true);
                AddMatrixCol(mtx, "colMpUm", "UdM", 45, "udMpUom", BoFormItemTypes.it_EDIT, editable: true);
                AddMatrixCol(mtx, "colMpLt", "N° Lot MP", 95, "udMpLot", BoFormItemTypes.it_EDIT, editable: true);
                AddMatrixCol(mtx, "colMpEx", "Péremption", 92, "udMpExp", BoFormItemTypes.it_EDIT, editable: true);
            }
            else
            {
                try { mtx.Columns.Item("colMpNm").Width = desigWidth; } catch { }
            }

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
            try { form.DataSources.UserDataSources.Item("udIntGmao").Value = string.Empty; } catch { }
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

        private static List<InterferenceRow> ReadInterferencesFromMatrix(Form form, ProductionUnitType unitType)
        {
            string activeMtx = null;
            switch (unitType)
            {
                case ProductionUnitType.Co2: activeMtx = "mIntCo2"; break;
                case ProductionUnitType.Plasturgie: activeMtx = "mIntPl"; break;
                case ProductionUnitType.Bg: activeMtx = "mIntBg"; break;
                case ProductionUnitType.Siroperie: activeMtx = "mIntSir"; break;
            }
            if (string.IsNullOrEmpty(activeMtx))
            {
                switch (form.PaneLevel)
                {
                    case PaneCo2: activeMtx = "mIntCo2"; break;
                    case PanePlasturgie: activeMtx = "mIntPl"; break;
                    case PaneBg: activeMtx = "mIntBg"; break;
                    case PaneSiroperie: activeMtx = "mIntSir"; break;
                }
            }

            var list = new List<InterferenceRow>();
            if (string.IsNullOrEmpty(activeMtx) || !ItemExists(form, activeMtx)) return list;
            try
            {
                var mtx = (Matrix)form.Items.Item(activeMtx).Specific;
                for (int i = 1; i <= mtx.RowCount; i++)
                {
                    string mach = string.Empty;
                    try { mach = ((ComboBox)mtx.Columns.Item("colMach").Cells.Item(i).Specific).Selected?.Value?.Trim() ?? string.Empty; }
                    catch
                    {
                        try { mach = ((EditText)mtx.Columns.Item("colMach").Cells.Item(i).Specific).Value?.Trim() ?? string.Empty; } catch { }
                    }
                    string deb = ((EditText)mtx.Columns.Item("colDeb").Cells.Item(i).Specific).Value?.Trim();
                    string fin = ((EditText)mtx.Columns.Item("colFin").Cells.Item(i).Specific).Value?.Trim();
                    string catRaw = ((ComboBox)mtx.Columns.Item("colCat").Cells.Item(i).Specific).Selected?.Value ?? "2";
                    string lib = ((EditText)mtx.Columns.Item("colLib").Cells.Item(i).Specific).Value?.Trim() ?? string.Empty;
                    string gmao = string.Empty;
                    try { gmao = ((EditText)mtx.Columns.Item("colGmao").Cells.Item(i).Specific).Value?.Trim() ?? string.Empty; } catch { }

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
            if (!ItemExists(form, "mtxSiMp")) return list;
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
            if (_repository == null) return;
            try
            {
                var ds = form.DataSources.DBDataSources.Item("OIGN");
                int docEntry = ParseInt(ds.GetValue("DocEntry", 0));

                var interferences = docEntry > 0 ? _repository.GetInterferencesByOign(docEntry) : new List<InterferenceRow>();
                foreach (string mtxUid in new[] { "mIntCo2", "mIntPl", "mIntBg", "mIntSir" })
                {
                    if (!ItemExists(form, mtxUid)) continue;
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
                        try { form.DataSources.UserDataSources.Item("udIntGmao").Value = row.GmaoCallNumber; } catch { }
                        mtxInt.AddRow();
                    }
                }

                if (!ItemExists(form, "mtxSiMp")) return;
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
            var company = _companyProvider?.Invoke();
            if (company == null) return;

            var unitType = GetOrCreateSession(form).LineRef?.UnitType ?? ProductionUnitType.Aucune;
            var interferences = ReadInterferencesFromMatrix(form, unitType);
            if (interferences.Count > 0)
            {
                var utInt = company.UserTables.Item("GAS_SP_INTERF");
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
                var utMp = company.UserTables.Item("GAS_SP_SIROP_MP");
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

        private static string NormalizeSapNumber(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
            string s = raw.Trim()
                .Replace(" ", string.Empty)
                .Replace("\u00A0", string.Empty)
                .Replace("\u202F", string.Empty);

            int lastComma = s.LastIndexOf(',');
            int lastDot = s.LastIndexOf('.');
            if (lastComma >= 0 && lastDot >= 0)
            {
                if (lastComma > lastDot)
                    s = s.Replace(".", string.Empty).Replace(',', '.');
                else
                    s = s.Replace(",", string.Empty);
            }
            else if (lastComma >= 0)
            {
                s = s.Replace(',', '.');
            }
            return s;
        }

        private static decimal ParseDecimal(string raw)
        {
            string norm = NormalizeSapNumber(raw);
            return decimal.TryParse(norm, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var v)
                ? v
                : 0m;
        }

        private static decimal? ParseNullableDecimal(string raw)
        {
            string norm = NormalizeSapNumber(raw);
            if (string.IsNullOrEmpty(norm)) return null;
            return decimal.TryParse(norm, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var v)
                ? (decimal?)v
                : null;
        }

        private static int ParseInt(string raw) =>
            (int)Math.Truncate(ParseDecimal(raw));

        private static int? ParseNullableInt(string raw)
        {
            var d = ParseNullableDecimal(raw);
            return d.HasValue ? (int?)Math.Truncate(d.Value) : null;
        }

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
