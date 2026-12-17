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
    /// - Ajouter « Heure d'ouverture », « Heure de fin » et « Quart » (filtré selon le type de production).
    /// </summary>
    public class ProductionOrderFormHandler
    {
        public const string FormTypeEx = "65211";

        private readonly Application _sboApp;
        private readonly TabVisibilityService _visibilityService;
        private readonly HanaProductionRepository _repository;
        private readonly bool _uiOnlyMode;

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
                RefreshAllowedShiftsFromLine(form);
            }
            else if (!_uiOnlyMode && pVal.EventType == BoEventTypes.et_LOST_FOCUS && !pVal.BeforeAction && pVal.ItemUID == "txtLigne")
            {
                var form = _sboApp.Forms.Item(formUid);
                RefreshAllowedShiftsFromLine(form);
            }
        }

        private void ApplyOrderCustomizations(Form form)
        {
            try { var _ = form.Items.Item("txtLigne"); return; } catch { }

            form.Freeze(true);
            try
            {
                // Renommage des libellés standards SAP B1 sur OWOR (Slide 6)
                TryRenameStaticText(form, "25", "Date d'ouverture");
                TryRenameStaticText(form, "27", "Date de fin");
                TryRenameStaticByCaption(form, "lancement", "Date d'ouverture");
                TryRenameStaticByCaption(form, "clôture", "Date de fin");
                TryRenameStaticByCaption(form, "cloture", "Date de fin");

                // Ajout Ligne de production, Heure d'ouverture, Heure de fin et Quart juste à droite de la colonne gauche (zone vide)
                int colLeft = 435;
                int baseTop = 14;
                try
                {
                    var leftAnchor = form.Items.Item("6");
                    colLeft = leftAnchor.Left + leftAnchor.Width + 25;
                    baseTop = form.Items.Item("10").Top;
                }
                catch { }

                AddBoundEditText(form, "lblLigne", "txtLigne", "Ligne de production", "U_GAS_LIGNE", colLeft, baseTop);
                AddBoundEditText(form, "lblHOuv", "txtHOuv", "Heure d'ouverture", "U_GAS_H_OUV", colLeft, baseTop + 18);
                AddBoundEditText(form, "lblHFin", "txtHFin", "Heure de fin", "U_GAS_H_FIN", colLeft, baseTop + 36);
                AddShiftCombo(form, "lblQuart", "cmbQuart", "Quart", "U_GAS_QUART", colLeft, baseTop + 54);
            }
            finally
            {
                form.Freeze(false);
            }
        }

        private void RefreshAllowedShiftsFromLine(Form form)
        {
            try
            {
                var unitType = ProductionUnitType.Conditionnement;
                if (!_uiOnlyMode && _repository != null)
                {
                    var ds = form.DataSources.DBDataSources.Item("OWOR");
                    string lineCode = ds.GetValue("U_GAS_LIGNE", 0)?.Trim();
                    if (!string.IsNullOrEmpty(lineCode))
                    {
                        var line = _repository.GetProductionLine(lineCode);
                        if (line != null) unitType = line.UnitType;
                    }
                }

                var combo = (ComboBox)form.Items.Item("cmbQuart").Specific;
                PopulateAllowedShifts(combo, unitType);
            }
            catch { }
        }

        public void PopulateAllowedShifts(ComboBox combo, ProductionUnitType unitType)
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

        private static void TryRenameStaticText(Form form, string itemUid, string newCaption)
        {
            try
            {
                ((StaticText)form.Items.Item(itemUid).Specific).Caption = newCaption;
            }
            catch
            {
                // UID peut varier selon version/localisation SAP B1
            }
        }

        private static void TryRenameStaticByCaption(Form form, string keyword, string newCaption)
        {
            try
            {
                for (int i = 0; i < form.Items.Count; i++)
                {
                    var it = form.Items.Item(i);
                    if (it.Type == BoFormItemTypes.it_STATIC)
                    {
                        var st = (StaticText)it.Specific;
                        if (!string.IsNullOrEmpty(st.Caption) &&
                            st.Caption.IndexOf(keyword, System.StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            st.Caption = newCaption;
                        }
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
                lbl.Width = 125;
                lbl.Height = 14;
                ((StaticText)lbl.Specific).Caption = caption;

                var txt = form.Items.Add(txtUid, BoFormItemTypes.it_EDIT);
                txt.Top = top;
                txt.Left = left + 130;
                txt.Width = 110;
                txt.Height = 14;
                ((EditText)txt.Specific).DataBind.SetBound(true, "OWOR", udfAlias);
            }
            catch { }
        }

        private static void AddShiftCombo(Form form, string lblUid, string cmbUid, string caption, string udfAlias, int left, int top)
        {
            try
            {
                var lbl = form.Items.Add(lblUid, BoFormItemTypes.it_STATIC);
                lbl.Top = top;
                lbl.Left = left;
                lbl.Width = 125;
                lbl.Height = 14;
                ((StaticText)lbl.Specific).Caption = caption;

                var cmb = form.Items.Add(cmbUid, BoFormItemTypes.it_COMBO_BOX);
                cmb.Top = top;
                cmb.Left = left + 130;
                cmb.Width = 110;
                cmb.Height = 14;
                ((ComboBox)cmb.Specific).DataBind.SetBound(true, "OWOR", udfAlias);
            }
            catch { }
        }
    }
}
