using System;
using System.Collections.Generic;
using System.Xml;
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
            if (pVal.EventType == BoEventTypes.et_FORM_LOAD && !pVal.BeforeAction)
            {
                var form = _sboApp.Forms.Item(formUid);
                ApplyOrderCustomizations(form);
            }
            else if (pVal.EventType == BoEventTypes.et_FORM_RESIZE && !pVal.BeforeAction)
            {
                var form = _sboApp.Forms.Item(formUid);
                LayoutOrderCustomFields(form);
            }
        }

        private void ApplyOrderCustomizations(Form form)
        {
            if (ItemExists(form, "txtHOuv"))
            {
                LayoutOrderCustomFields(form);
                return;
            }

            form.Freeze(true);
            try
            {
                // Renommage instantané via GetAsXML() (1 seul appel COM au lieu de boucler sur tous les items)
                RenameOrderDateLabelsViaXml(form);

                var (colLeft, baseTop) = ComputeOrderAnchor(form);
                AddBoundEditText(form, "lblHOuv", "txtHOuv", "Heure d'ouverture", "U_GAS_H_OUV", colLeft, baseTop);
                AddBoundEditText(form, "lblHFin", "txtHFin", "Heure de fin", "U_GAS_H_FIN", colLeft, baseTop + 18);
            }
            finally
            {
                form.Freeze(false);
            }
        }

        private void LayoutOrderCustomFields(Form form)
        {
            if (!ItemExists(form, "txtHOuv")) return;

            try
            {
                if (_lastFormSizes.TryGetValue(form.UniqueID, out var prev) &&
                    Math.Abs(prev.Width - form.Width) < 2 &&
                    Math.Abs(prev.Height - form.Height) < 2)
                {
                    return;
                }
                _lastFormSizes[form.UniqueID] = (form.Width, form.Height);
            }
            catch { }

            form.Freeze(true);
            try
            {
                var (colLeft, baseTop) = ComputeOrderAnchor(form);
                SetItemRect(form, "lblHOuv", colLeft, baseTop, 110, 14);
                SetItemRect(form, "txtHOuv", colLeft + 115, baseTop, 90, 14);
                SetItemRect(form, "lblHFin", colLeft, baseTop + 18, 110, 14);
                SetItemRect(form, "txtHFin", colLeft + 115, baseTop + 18, 90, 14);
            }
            finally
            {
                form.Freeze(false);
            }
        }

        private static (int ColLeft, int BaseTop) ComputeOrderAnchor(Form form)
        {
            int colLeft = 360;
            int baseTop = 14;
            try
            {
                var leftAnchor = form.Items.Item("6");
                colLeft = leftAnchor.Left + leftAnchor.Width + 20;
                baseTop = form.Items.Item("10").Top;
            }
            catch { }
            return (colLeft, baseTop);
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

        private static void RenameOrderDateLabelsViaXml(Form form)
        {
            try
            {
                var doc = new XmlDocument();
                doc.LoadXml(form.GetAsXML());
                var nodes = doc.SelectNodes("//item[@type='8']"); // it_STATIC = 8
                if (nodes == null) return;

                foreach (XmlNode itemNode in nodes)
                {
                    string uid = itemNode.Attributes?["uid"]?.Value;
                    string caption = itemNode.SelectSingleNode("specific")?.Attributes?["caption"]?.Value;
                    if (string.IsNullOrEmpty(uid) || string.IsNullOrEmpty(caption)) continue;

                    if (caption.IndexOf("lancement", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        ((StaticText)form.Items.Item(uid).Specific).Caption = "Date d'ouverture";
                    }
                    else if (caption.IndexOf("clôture", StringComparison.OrdinalIgnoreCase) >= 0 ||
                             caption.IndexOf("cloture", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        ((StaticText)form.Items.Item(uid).Specific).Caption = "Date de fin";
                    }
                }
            }
            catch { }
        }

        private static void AddBoundEditText(Form form, string lblUid, string txtUid, string caption, string udfAlias, int left, int top)
        {
            try
            {
                var lbl = form.Items.Add(lblUid, BoFormItemTypes.it_STATIC);
                lbl.Top = top;
                lbl.Left = left;
                lbl.Width = 110;
                lbl.Height = 14;
                ((StaticText)lbl.Specific).Caption = caption;

                var txt = form.Items.Add(txtUid, BoFormItemTypes.it_EDIT);
                txt.Top = top;
                txt.Left = left + 115;
                txt.Width = 90;
                txt.Height = 14;
                ((EditText)txt.Specific).DataBind.SetBound(true, "OWOR", udfAlias);
            }
            catch { }
        }
    }
}
