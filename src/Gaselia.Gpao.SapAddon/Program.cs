using System;
using System.Windows.Forms;
using Gaselia.Gpao.Core.Sap;
using Gaselia.Gpao.Core.Services;
using Gaselia.Gpao.SapAddon.Forms;
using Gaselia.Gpao.SapAddon.Infrastructure;
using SAPbobsCOM;
using SAPbouiCOM;
using Application = SAPbouiCOM.Application;
using Company = SAPbobsCOM.Company;

namespace Gaselia.Gpao.SapAddon
{
    internal static class Program
    {
        // V1 : uniquement onglets, champs et tableaux (sans contrôle, calcul ni requête HANA)
        private const bool UiOnlyV1Mode = true;

        private static Application _sboApp;
        private static Company _sboCompany;
        private static ReceiptFromProductionFormHandler _receiptHandler;
        private static ProductionOrderFormHandler _poHandler;

        [STAThread]
        private static void Main(string[] args)
        {
            try
            {
                ConnectToSapB1(args);

                var repository = new HanaProductionRepository(new SapHanaQueryExecutor(_sboCompany));
                var visibilityService = new TabVisibilityService();
                var calculationService = new ProductionCalculationService();
                var validationService = new ProductionValidationService(visibilityService);

                _receiptHandler = new ReceiptFromProductionFormHandler(
                    _sboApp, _sboCompany, repository, visibilityService, calculationService, validationService, UiOnlyV1Mode);
                _poHandler = new ProductionOrderFormHandler(_sboApp, visibilityService, repository, UiOnlyV1Mode);

                ApplyEventFilters();
                _sboApp.AppEvent += OnAppEvent;
                _sboApp.ItemEvent += OnItemEvent;
                _sboApp.FormDataEvent += OnFormDataEvent;

                _sboApp.StatusBar.SetText(
                    "Addon GPAO Gasélia (Suivi Production RG-SP-01..19) démarré avec succès.",
                    BoMessageTime.bmt_Short,
                    BoStatusBarMessageType.smt_Success);

                // Initialisation UDT/UDF différée juste après le démarrage pour éviter le timeout/freeze Extension Manager
                var initTimer = new System.Windows.Forms.Timer { Interval = 500 };
                initTimer.Tick += (_, __) =>
                {
                    initTimer.Stop();
                    initTimer.Dispose();
                    try
                    {
                        var installer = new SapMetadataInstaller(_sboCompany);
                        installer.EnsureSchemaExists(msg =>
                        {
                            try { _sboApp.StatusBar.SetText(msg, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Warning); }
                            catch { }
                        });
                        _sboApp.StatusBar.SetText(
                            "Addon GPAO Gasélia : schéma UDT/UDF prêt.",
                            BoMessageTime.bmt_Short,
                            BoStatusBarMessageType.smt_Success);
                    }
                    catch (Exception ex)
                    {
                        try
                        {
                            _sboApp.StatusBar.SetText(
                                $"[GPAO] Init schéma interrompue : {ex.Message}",
                                BoMessageTime.bmt_Long,
                                BoStatusBarMessageType.smt_Error);
                        }
                        catch { }
                    }
                };
                initTimer.Start();

                System.Windows.Forms.Application.Run();
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"Erreur fatale au démarrage de l'addon GPAO : {ex.Message}",
                    "Addon GPAO Gasélia",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        private static void ConnectToSapB1(string[] args)
        {
            var guiApi = new SboGuiApi();
            string connStr = args.Length > 0
                ? args[0]
                : "0030002C0030002C00530041005000420044005F00440061007400650076002C0050004C006F006D0056004900490056";

            guiApi.Connect(connStr);
            _sboApp = guiApi.GetApplication(-1);

            _sboCompany = (Company)_sboApp.Company.GetDICompany();
            if (!_sboCompany.Connected)
            {
                throw new InvalidOperationException("Impossible d'obtenir la connexion DI API via Single Sign-On.");
            }
        }

        private static void ApplyEventFilters()
        {
            var filters = new EventFilters();

            var loadFilter = filters.Add(BoEventTypes.et_FORM_LOAD);
            loadFilter.AddEx(ReceiptFromProductionFormHandler.FormTypeEx);
            loadFilter.AddEx(ProductionOrderFormHandler.FormTypeEx);

            var resizeFilter = filters.Add(BoEventTypes.et_FORM_RESIZE);
            resizeFilter.AddEx(ReceiptFromProductionFormHandler.FormTypeEx);
            resizeFilter.AddEx(ProductionOrderFormHandler.FormTypeEx);

            var pressFilter = filters.Add(BoEventTypes.et_ITEM_PRESSED);
            pressFilter.AddEx(ReceiptFromProductionFormHandler.FormTypeEx);

            var comboFilter = filters.Add(BoEventTypes.et_COMBO_SELECT);
            comboFilter.AddEx(ReceiptFromProductionFormHandler.FormTypeEx);

            var lostFocusFilter = filters.Add(BoEventTypes.et_LOST_FOCUS);
            lostFocusFilter.AddEx(ReceiptFromProductionFormHandler.FormTypeEx);
            lostFocusFilter.AddEx(ProductionOrderFormHandler.FormTypeEx);

            var dataLoadFilter = filters.Add(BoEventTypes.et_FORM_DATA_LOAD);
            dataLoadFilter.AddEx(ReceiptFromProductionFormHandler.FormTypeEx);

            var dataAddFilter = filters.Add(BoEventTypes.et_FORM_DATA_ADD);
            dataAddFilter.AddEx(ReceiptFromProductionFormHandler.FormTypeEx);

            _sboApp.SetFilter(filters);
        }

        private static void OnItemEvent(string formUid, ref ItemEvent pVal, out bool bubbleEvent)
        {
            bubbleEvent = true;
            try
            {
                if (pVal.FormTypeEx == ReceiptFromProductionFormHandler.FormTypeEx)
                {
                    _receiptHandler.HandleItemEvent(formUid, ref pVal, ref bubbleEvent);
                }
                else if (pVal.FormTypeEx == ProductionOrderFormHandler.FormTypeEx)
                {
                    _poHandler.HandleItemEvent(formUid, ref pVal, ref bubbleEvent);
                }
            }
            catch (Exception ex)
            {
                _sboApp.StatusBar.SetText($"[GPAO] {ex.Message}", BoMessageTime.bmt_Medium, BoStatusBarMessageType.smt_Error);
            }
        }

        private static void OnFormDataEvent(ref BusinessObjectInfo boInfo, out bool bubbleEvent)
        {
            bubbleEvent = true;
            try
            {
                if (boInfo.FormTypeEx == ReceiptFromProductionFormHandler.FormTypeEx)
                {
                    _receiptHandler.HandleFormDataEvent(ref boInfo, ref bubbleEvent);
                }
            }
            catch (Exception ex)
            {
                _sboApp.StatusBar.SetText($"[GPAO] {ex.Message}", BoMessageTime.bmt_Medium, BoStatusBarMessageType.smt_Error);
            }
        }

        private static void OnAppEvent(BoAppEventTypes eventType)
        {
            if (eventType == BoAppEventTypes.aet_ShutDown ||
                eventType == BoAppEventTypes.aet_CompanyChanged ||
                eventType == BoAppEventTypes.aet_ServerTerminition)
            {
                System.Windows.Forms.Application.Exit();
            }
        }
    }
}
