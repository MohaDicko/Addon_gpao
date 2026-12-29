using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using Gaselia.Gpao.Core.Models;
using Gaselia.Gpao.Core.Sap;
using Gaselia.Gpao.Core.Services;
using SAPbouiCOM;

namespace Gaselia.Gpao.SapAddon.Forms
{
    /// <summary>
    /// Gestionnaire UI API de l'écran « Ordre de production » (FormTypeEx = 65211 / OWOR).
    /// Applique les demandes des Slides 6 & 7 :
    /// - Renommer « Date de lancement » en « Date d'ouverture »
    /// - Renommer « Date de clôture réelle » en « Date de fin »
    /// - Ajouter « Heure d'ouverture » et « Heure de fin » sans chevaucher les champs de droite.
    /// </summary>
    public class ProductionOrderFormHandler
    {
        public const string FormTypeEx = "65211";

        private readonly Application _sboApp;
        private readonly TabVisibilityService _visibilityService;
        private readonly HanaProductionRepository _repository;
        private readonly bool _uiOnlyMode;
        private readonly Dictionary<string, (int Width, int Height)> _lastFormSizes = new Dictionary<string, (int Width, int Height)>();
        private static bool _uidsLoaded;
        private static string _cachedStartLabelUid;
        private static string _cachedCloseLabelUid;
        private static string _cachedUomLabelUid;
        private static string _cachedUomEditUid;
        private static string _cachedCalcLabelUid;
        private static string _cachedUpdateBtnUid;

        public ProductionOrderFormHandler(
            Application sboApp,
            TabVisibilityService visibilityService,
            HanaProductionRepository repository = null,
            bool uiOnlyMode = false)
        {
            _sboApp = sboApp;
            _visibilityService = visibilityService;
            _repository = repository;
            _uiOnlyMode = uiOnlyMode;
        }

        public void HandleItemEvent(string formUid, ref ItemEvent pVal, ref bool bubbleEvent)
        {
            if (pVal.EventType == BoEventTypes.et_FORM_LOAD && pVal.BeforeAction)
            {
                GpaoDiagnostics.MarkFormLoadBefore(formUid, FormTypeEx);
                return;
            }

            if (pVal.EventType == BoEventTypes.et_FORM_LOAD && !pVal.BeforeAction)
            {
                long sapInternalMs = GpaoDiagnostics.ElapsedSinceFormLoadBefore(formUid);
                var swTotal = Stopwatch.StartNew();
                var swStep = Stopwatch.StartNew();
                var form = _sboApp.Forms.Item(formUid);
                long getFormMs = swStep.ElapsedMilliseconds;

                ApplyOrderCustomizations(form, out string detailTiming);
                swTotal.Stop();

                string summary = $"[OWOR 65211 LOAD] SAP_internal={sapInternalMs}ms | GPAO_total={swTotal.ElapsedMilliseconds}ms (GetForm={getFormMs}ms, {detailTiming})";
                GpaoDiagnostics.Log(summary);
            }
            else if (pVal.EventType == BoEventTypes.et_FORM_RESIZE && !pVal.BeforeAction)
            {
                var sw = Stopwatch.StartNew();
                var form = _sboApp.Forms.Item(formUid);
                bool didWork = LayoutOrderCustomFields(form);
                sw.Stop();
                GpaoDiagnostics.Log($"[OWOR 65211 RESIZE] form={formUid} applied={didWork} in {sw.ElapsedMilliseconds}ms");
            }
            else if (pVal.EventType == BoEventTypes.et_VALIDATE && pVal.BeforeAction &&
                     (pVal.ItemUID == "txtHOuv" || pVal.ItemUID == "txtHFin"))
            {
                var form = _sboApp.Forms.Item(formUid);
                string label = pVal.ItemUID == "txtHOuv" ? "Heure d'ouverture" : "Heure de fin";
                if (!ValidateAndNormalizeTimeEdit(form, pVal.ItemUID, label))
                {
                    bubbleEvent = false;
                }
            }
            else if (pVal.EventType == BoEventTypes.et_ITEM_PRESSED && pVal.BeforeAction && pVal.ItemUID == "1")
            {
                var form = _sboApp.Forms.Item(formUid);
                if (form.Mode == BoFormMode.fm_ADD_MODE || form.Mode == BoFormMode.fm_UPDATE_MODE)
                {
                    if (!ValidateAndNormalizeTimeEdit(form, "txtHOuv", "Heure d'ouverture") ||
                        !ValidateAndNormalizeTimeEdit(form, "txtHFin", "Heure de fin"))
                    {
                        bubbleEvent = false;
                    }
                }
            }
        }

        private bool ValidateAndNormalizeTimeEdit(Form form, string itemUid, string label)
        {
            if (!ItemExists(form, itemUid)) return true;
            try
            {
                var edit = (EditText)form.Items.Item(itemUid).Specific;
                string raw = edit.Value?.Trim() ?? string.Empty;
                if (string.IsNullOrEmpty(raw)) return true;

                if (TryNormalizeTimeHHmm(raw, out string normalized))
                {
                    if (!string.Equals(raw, normalized, StringComparison.Ordinal))
                    {
                        edit.Value = normalized;
                    }
                    return true;
                }

                _sboApp.StatusBar.SetText(
                    $"[GPAO] {label} invalide (« {raw} »). Format attendu : HH:mm (00:00 à 23:59, ex. 07:00).",
                    BoMessageTime.bmt_Medium,
                    BoStatusBarMessageType.smt_Error);
                return false;
            }
            catch
            {
                return true;
            }
        }

        public static bool TryNormalizeTimeHHmm(string raw, out string normalized)
        {
            normalized = string.Empty;
            if (string.IsNullOrWhiteSpace(raw)) return true;

            string s = raw.Trim().Replace('h', ':').Replace('H', ':');
            int hours, minutes;

            if (s.Contains(":"))
            {
                var parts = s.Split(':');
                if (parts.Length != 2) return false;
                if (!int.TryParse(parts[0], out hours) || !int.TryParse(parts[1], out minutes)) return false;
            }
            else if (s.Length == 4 && int.TryParse(s.Substring(0, 2), out hours) && int.TryParse(s.Substring(2, 2), out minutes))
            {
                // ex: 0730 -> 07:30
            }
            else if (s.Length == 3 && int.TryParse(s.Substring(0, 1), out hours) && int.TryParse(s.Substring(1, 2), out minutes))
            {
                // ex: 730 -> 07:30
            }
            else
            {
                return false;
            }

            if (hours < 0 || hours > 23 || minutes < 0 || minutes > 59) return false;
            normalized = $"{hours:00}:{minutes:00}";
            return true;
        }

        private void ApplyOrderCustomizations(Form form, out string detailTiming)
        {
            var sw = Stopwatch.StartNew();
            if (ItemExists(form, "txtHOuv"))
            {
                long existsMs = sw.ElapsedMilliseconds;
                LayoutOrderCustomFields(form);
                detailTiming = $"AlreadyExists={existsMs}ms, Relayout={sw.ElapsedMilliseconds - existsMs}ms";
                return;
            }
            long checkExistsMs = sw.ElapsedMilliseconds;

            sw.Restart();
            form.Freeze(true);
            long freezeOnMs = sw.ElapsedMilliseconds;
            long renameMs = 0, anchorMs = 0, addFieldsMs = 0, freezeOffMs = 0;
            try
            {
                // Renommage instantané par UIDs candidats ciblés (<5 ms)
                sw.Restart();
                RenameOrderDateLabelsFast(form);
                renameMs = sw.ElapsedMilliseconds;

                sw.Restart();
                var (colLeft, baseTop, rowStep) = ComputeOrderAnchor(form);
                anchorMs = sw.ElapsedMilliseconds;

                sw.Restart();
                AddBoundEditText(form, "lblHOuv", "txtHOuv", "Heure d'ouverture", "U_GAS_H_OUV", colLeft, baseTop);
                AddBoundEditText(form, "lblHFin", "txtHFin", "Heure de fin", "U_GAS_H_FIN", colLeft, baseTop + rowStep);
                addFieldsMs = sw.ElapsedMilliseconds;

                try { _lastFormSizes[form.UniqueID] = (form.Width, form.Height); } catch { }
            }
            finally
            {
                sw.Restart();
                form.Freeze(false);
                freezeOffMs = sw.ElapsedMilliseconds;
            }
            detailTiming = $"CheckExists={checkExistsMs}ms, FreezeOn={freezeOnMs}ms, Rename={renameMs}ms, Anchor={anchorMs}ms, AddFields={addFieldsMs}ms, FreezeOff={freezeOffMs}ms";
        }

        private bool LayoutOrderCustomFields(Form form)
        {
            if (!ItemExists(form, "txtHOuv")) return false;

            try
            {
                if (_lastFormSizes.TryGetValue(form.UniqueID, out var prev) &&
                    Math.Abs(prev.Width - form.Width) < 2 &&
                    Math.Abs(prev.Height - form.Height) < 2)
                {
                    return false;
                }
                _lastFormSizes[form.UniqueID] = (form.Width, form.Height);
            }
            catch { }

            form.Freeze(true);
            try
            {
                var (colLeft, baseTop, rowStep) = ComputeOrderAnchor(form);
                SetItemRect(form, "lblHOuv", colLeft, baseTop, 118, 14);
                SetItemRect(form, "txtHOuv", colLeft + 122, baseTop, 90, 14);
                SetItemRect(form, "lblHFin", colLeft, baseTop + rowStep, 118, 14);
                SetItemRect(form, "txtHFin", colLeft + 122, baseTop + rowStep, 90, 14);
            }
            finally
            {
                form.Freeze(false);
            }
            return true;
        }

        private static (int ColLeft, int BaseTop, int RowStep) ComputeOrderAnchor(Form form)
        {
            int colLeft = 360;
            int baseTop = 112;
            int rowStep = 16;
            try
            {
                var leftAnchor = form.Items.Item("6");   // N° produit
                var statusItem = form.Items.Item("10");  // Statut (ligne 2)
                int step = leftAnchor.Top - statusItem.Top;
                if (step >= 14 && step <= 24) rowStep = step;

                int rightEdge = leftAnchor.Left + leftAnchor.Width;
                if (!string.IsNullOrEmpty(_cachedUpdateBtnUid))
                {
                    try
                    {
                        var updBtn = form.Items.Item(_cachedUpdateBtnUid);
                        if (updBtn.Left + updBtn.Width > rightEdge)
                            rightEdge = updBtn.Left + updBtn.Width;
                    }
                    catch { }
                }

                colLeft = rightEdge + 24;
                // Aligné exactement à côté de « Calcul date acheminement / À la date de début » (6 lignes sous Statut)
                baseTop = statusItem.Top + (6 * rowStep);
            }
            catch { }
            return (colLeft, baseTop, rowStep);
        }

        private static bool ItemExists(Form form, string itemUid)
        {
            try { var _ = form.Items.Item(itemUid); return true; }
            catch { return false; }
        }

        private static void SetItemRect(Form form, string itemUid, int left, int top, int width, int height)
        {
            try
            {
                var it = form.Items.Item(itemUid);
                it.Left = left;
                it.Top = top;
                it.Width = width;
                it.Height = height;
            }
            catch { }
        }

        private static void RenameOrderDateLabelsFast(Form form)
        {
            string stampFile = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "gpao-owor-uids.stamp");
            if (!_uidsLoaded && File.Exists(stampFile))
            {
                try
                {
                    var parts = File.ReadAllText(stampFile).Split('|');
                    if (parts.Length >= 6)
                    {
                        _cachedStartLabelUid = parts[0].Trim();
                        _cachedCloseLabelUid = parts[1].Trim();
                        _cachedUomLabelUid = parts[2].Trim();
                        _cachedUomEditUid = parts[3].Trim();
                        _cachedCalcLabelUid = parts[4].Trim();
                        _cachedUpdateBtnUid = parts[5].Trim();
                        _uidsLoaded = true;
                    }
                }
                catch { }
            }

            if (_uidsLoaded)
            {
                ApplyCachedStandardLabelFixes(form);
                return;
            }

            // Découverte unique au tout premier lancement puis mise en cache disque permanente
            _cachedStartLabelUid = string.Empty;
            _cachedCloseLabelUid = string.Empty;
            _cachedUomLabelUid = string.Empty;
            _cachedUomEditUid = string.Empty;
            _cachedCalcLabelUid = string.Empty;
            _cachedUpdateBtnUid = string.Empty;

            int uomLblTop = -1;
            int uomLblRight = -1;
            int count = form.Items.Count;
            for (int idx = 0; idx < count; idx++)
            {
                try
                {
                    var it = form.Items.Item(idx);
                    if (it.Type == BoFormItemTypes.it_STATIC)
                    {
                        string caption = ((StaticText)it.Specific).Caption;
                        if (string.IsNullOrEmpty(caption)) continue;

                        if (caption.IndexOf("lancement", StringComparison.OrdinalIgnoreCase) >= 0)
                            _cachedStartLabelUid = it.UniqueID;
                        else if (caption.IndexOf("clôture", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                 caption.IndexOf("cloture", StringComparison.OrdinalIgnoreCase) >= 0)
                            _cachedCloseLabelUid = it.UniqueID;
                        else if (caption.IndexOf("Nom unit", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            _cachedUomLabelUid = it.UniqueID;
                            uomLblTop = it.Top;
                            uomLblRight = it.Left + it.Width;
                        }
                        else if (caption.IndexOf("achemin", StringComparison.OrdinalIgnoreCase) >= 0)
                            _cachedCalcLabelUid = it.UniqueID;
                    }
                    else if (it.Type == BoFormItemTypes.it_BUTTON)
                    {
                        string caption = ((Button)it.Specific).Caption;
                        if (!string.IsNullOrEmpty(caption) && caption.IndexOf("Mettre", StringComparison.OrdinalIgnoreCase) >= 0)
                            _cachedUpdateBtnUid = it.UniqueID;
                    }
                }
                catch { }
            }

            if (uomLblTop >= 0)
            {
                for (int idx = 0; idx < count; idx++)
                {
                    try
                    {
                        var it = form.Items.Item(idx);
                        if (it.Type == BoFormItemTypes.it_EDIT &&
                            Math.Abs(it.Top - uomLblTop) <= 3 &&
                            it.Left >= uomLblRight - 25 &&
                            it.Left <= uomLblRight + 40)
                        {
                            _cachedUomEditUid = it.UniqueID;
                            break;
                        }
                    }
                    catch { }
                }
            }

            _uidsLoaded = true;
            try
            {
                File.WriteAllText(
                    stampFile,
                    $"{_cachedStartLabelUid}|{_cachedCloseLabelUid}|{_cachedUomLabelUid}|{_cachedUomEditUid}|{_cachedCalcLabelUid}|{_cachedUpdateBtnUid}");
            }
            catch { }

            ApplyCachedStandardLabelFixes(form);
            GpaoDiagnostics.Log($"  [OWOR UIDS CACHED] start='{_cachedStartLabelUid}', close='{_cachedCloseLabelUid}', uom='{_cachedUomLabelUid}'/'{_cachedUomEditUid}', calc='{_cachedCalcLabelUid}', upd='{_cachedUpdateBtnUid}'");
        }

        private static void ApplyCachedStandardLabelFixes(Form form)
        {
            if (!string.IsNullOrEmpty(_cachedStartLabelUid))
                TrySetStaticCaption(form, _cachedStartLabelUid, "Date d'ouverture");
            if (!string.IsNullOrEmpty(_cachedCloseLabelUid))
                TrySetStaticCaption(form, _cachedCloseLabelUid, "Date de fin");
            if (!string.IsNullOrEmpty(_cachedCalcLabelUid))
                TrySetStaticCaption(form, _cachedCalcLabelUid, "Calcul date acheminement");

            // Élargir « Nom unité de mesure » + décaler son champ gris de +38px pour qu'il ne soit plus masqué
            if (!string.IsNullOrEmpty(_cachedUomLabelUid))
            {
                try
                {
                    var lbl = form.Items.Item(_cachedUomLabelUid);
                    lbl.Width = lbl.Width + 38;
                }
                catch { }
            }
            if (!string.IsNullOrEmpty(_cachedUomEditUid))
            {
                try
                {
                    var ed = form.Items.Item(_cachedUomEditUid);
                    ed.Left = ed.Left + 38;
                }
                catch { }
            }

            // Élargir le bouton « Mettre à jour maintenant... » de +38px pour afficher le texte complet
            if (!string.IsNullOrEmpty(_cachedUpdateBtnUid))
            {
                try
                {
                    var btn = form.Items.Item(_cachedUpdateBtnUid);
                    btn.Width = btn.Width + 38;
                }
                catch { }
            }
        }

        private static void TrySetStaticCaption(Form form, string uid, string newCaption)
        {
            try { ((StaticText)form.Items.Item(uid).Specific).Caption = newCaption; }
            catch { }
        }

        private static bool TryRenameMatchingUid(Form form, string uid, string keyword, string newCaption)
        {
            try
            {
                var it = form.Items.Item(uid);
                if (it.Type != BoFormItemTypes.it_STATIC) return false;
                var st = (StaticText)it.Specific;
                if (string.IsNullOrEmpty(st.Caption)) return false;
                if (st.Caption.IndexOf(keyword, StringComparison.OrdinalIgnoreCase) >= 0 ||
                    string.Equals(st.Caption, newCaption, StringComparison.OrdinalIgnoreCase))
                {
                    st.Caption = newCaption;
                    return true;
                }
            }
            catch { }
            return false;
        }

        private static void AddBoundEditText(Form form, string lblUid, string txtUid, string caption, string udfAlias, int left, int top)
        {
            try
            {
                var lbl = form.Items.Add(lblUid, BoFormItemTypes.it_STATIC);
                lbl.Top = top;
                lbl.Left = left;
                lbl.Width = 118;
                lbl.Height = 14;
                ((StaticText)lbl.Specific).Caption = caption;

                var txt = form.Items.Add(txtUid, BoFormItemTypes.it_EDIT);
                txt.Top = top;
                txt.Left = left + 122;
                txt.Width = 90;
                txt.Height = 14;
                ((EditText)txt.Specific).DataBind.SetBound(true, "OWOR", udfAlias);
            }
            catch { }
        }
    }
}
