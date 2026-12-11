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
            form.Freeze(true);
            try
            {
                // Renommage des libellés standards SAP B1 sur OWOR (Slide 6)
                TryRenameStaticText(form, "25", "Date d'ouverture");
                TryRenameStaticText(form, "27", "Date de fin");

                // Ajout Ligne de production, Heure d'ouverture, Heure de fin et Quart liés aux UDF OWOR
                AddBoundEditText(form, "lblLigne", "txtLigne", "Ligne de production", "U_GAS_LIGNE", 26, -20);
                AddBoundEditText(form, "lblHOuv", "txtHOuv", "Heure d'ouverture", "U_GAS_H_OUV", 26, 20);
                AddBoundEditText(form, "lblHFin", "txtHFin", "Heure de fin", "U_GAS_H_FIN", 28, 20);
                AddShiftCombo(form, "lblQuart", "cmbQuart", "Quart", "U_GAS_QUART", 28, 40);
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

        private static void AddBoundEditText(Form form, string lblUid, string txtUid, string caption, string udfAlias, int anchorUid, int topOffset)
        {
            try
            {
                var anchor = form.Items.Item(anchorUid.ToString());
                var lbl = form.Items.Add(lblUid, BoFormItemTypes.it_STATIC);
                lbl.Top = anchor.Top + topOffset;
                lbl.Left = anchor.Left - 110;
                lbl.Width = 105;
                lbl.Height = 14;
                ((StaticText)lbl.Specific).Caption = caption;

                var txt = form.Items.Add(txtUid, BoFormItemTypes.it_EDIT);
                txt.Top = anchor.Top + topOffset;
                txt.Left = anchor.Left;
                txt.Width = anchor.Width;
                txt.Height = 14;
                ((EditText)txt.Specific).DataBind.SetBound(true, "OWOR", udfAlias);
            }
            catch { }
        }

        private static void AddShiftCombo(Form form, string lblUid, string cmbUid, string caption, string udfAlias, int anchorUid, int topOffset)
        {
            try
            {
                var anchor = form.Items.Item(anchorUid.ToString());
                var lbl = form.Items.Add(lblUid, BoFormItemTypes.it_STATIC);
                lbl.Top = anchor.Top + topOffset;
                lbl.Left = anchor.Left - 110;
                lbl.Width = 105;
                lbl.Height = 14;
                ((StaticText)lbl.Specific).Caption = caption;

                var cmb = form.Items.Add(cmbUid, BoFormItemTypes.it_COMBO_BOX);
                cmb.Top = anchor.Top + topOffset;
                cmb.Left = anchor.Left;
                cmb.Width = anchor.Width;
                cmb.Height = 14;
                ((ComboBox)cmb.Specific).DataBind.SetBound(true, "OWOR", udfAlias);
            }
            catch { }
        }
    }
}
