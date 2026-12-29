using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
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
        // Phase 2 : règles de gestion, liaisons SAP HANA, calculs automatiques et validations bloquantes activés
        private const bool UiOnlyV1Mode = false;

        private static Application _sboApp;
        private static Company _sboCompany;
        private static ReceiptFromProductionFormHandler _receiptHandler;
        private static ProductionOrderFormHandler _poHandler;

        private sealed class LazyHanaQueryExecutor : IHanaQueryExecutor
        {
            private readonly Func<Company> _companyFactory;
            private SapHanaQueryExecutor _inner;

            public LazyHanaQueryExecutor(Func<Company> companyFactory)
            {
                _companyFactory = companyFactory;
            }

            public List<Dictionary<string, object>> Query(string hanaSql)
            {
                if (_inner == null)
                {
                    var cmp = _companyFactory();
                    if (cmp == null) return new List<Dictionary<string, object>>();
                    _inner = new SapHanaQueryExecutor(cmp);
                }
                return _inner.Query(hanaSql);
            }

        }

        [STAThread]
        private static void Main(string[] args)
        {
            try
            {
                if (args != null && args.Length > 0 && string.Equals(args[0], "--discover", StringComparison.OrdinalIgnoreCase))
                {
                    RunSchemaDiscovery();
                    return;
                }

                TerminatePreviousInstances();
                GpaoDiagnostics.Init();
                var swBoot = Stopwatch.StartNew();
                string schemaStampPath = ConnectUiApiAndResolveStamp(args, out bool schemaAlreadyStamped);
                GpaoDiagnostics.Log($"[BOOT] ConnectUiApi completed in {swBoot.ElapsedMilliseconds}ms (schemaStamped={schemaAlreadyStamped})");

                var repository = new HanaProductionRepository(new LazyHanaQueryExecutor(EnsureDiCompanyConnected));
                var visibilityService = new TabVisibilityService();
                var calculationService = new ProductionCalculationService();
                var validationService = new ProductionValidationService(visibilityService);

                _receiptHandler = new ReceiptFromProductionFormHandler(
                    _sboApp, EnsureDiCompanyConnected, repository, visibilityService, calculationService, validationService, UiOnlyV1Mode);
                _poHandler = new ProductionOrderFormHandler(_sboApp, visibilityService, repository, UiOnlyV1Mode);

                ApplyEventFilters();
                _sboApp.AppEvent += OnAppEvent;
                _sboApp.MenuEvent += OnMenuEvent;
                _sboApp.ItemEvent += OnItemEvent;
                _sboApp.FormDataEvent += OnFormDataEvent;
                GpaoDiagnostics.Log($"[BOOT] Event handlers & filters registered at {swBoot.ElapsedMilliseconds}ms (Log: {GpaoDiagnostics.LogFilePath})");

                _sboApp.StatusBar.SetText(
                    "Addon GPAO Gasélia démarré avec succès.",
                    BoMessageTime.bmt_Short,
                    BoStatusBarMessageType.smt_Success);

                // Connexion DI API (et vérification unique du schéma UDT/UDF si nécessaire) différée après le démarrage UI
                var initTimer = new System.Windows.Forms.Timer { Interval = 250 };
                initTimer.Tick += (_, __) =>
                {
                    initTimer.Stop();
                    initTimer.Dispose();
                    try
                    {
                        var cmp = EnsureDiCompanyConnected();
                        if (!schemaAlreadyStamped && cmp != null)
                        {
                            var swSchema = Stopwatch.StartNew();
                            GpaoDiagnostics.Log("[SCHEMA] Starting EnsureSchemaExists...");
                            var installer = new SapMetadataInstaller(cmp);
                            installer.EnsureSchemaExists(msg =>
                            {
                                GpaoDiagnostics.Log($"[SCHEMA] {msg}");
                                try { _sboApp.StatusBar.SetText(msg, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Warning); }
                                catch { }
                            });
                            try { File.WriteAllText(schemaStampPath, DateTime.Now.ToString("O")); } catch { }
                            swSchema.Stop();
                            GpaoDiagnostics.Log($"[SCHEMA] EnsureSchemaExists completed in {swSchema.ElapsedMilliseconds}ms (stamp saved)");
                            _sboApp.StatusBar.SetText(
                                $"Addon GPAO Gasélia : schéma et horaires prêts ({swSchema.ElapsedMilliseconds}ms).",
                                BoMessageTime.bmt_Short,
                                BoStatusBarMessageType.smt_Success);
                        }
                    }
                    catch (Exception ex)
                    {
                        GpaoDiagnostics.Log($"[DI/SCHEMA ERROR] {ex}");
                        try
                        {
                            _sboApp.StatusBar.SetText(
                                $"[GPAO] Avertissement DI API : {ex.Message}",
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
                GpaoDiagnostics.Log($"[FATAL] {ex}");
                MessageBox.Show(
                    $"Erreur fatale au démarrage de l'addon GPAO : {ex.Message}",
                    "Addon GPAO Gasélia",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        private static void TerminatePreviousInstances()
        {
            try
            {
                var current = Process.GetCurrentProcess();
                foreach (var proc in Process.GetProcessesByName(current.ProcessName))
                {
                    if (proc.Id != current.Id)
                    {
                        try { proc.Kill(); proc.WaitForExit(1500); } catch { }
                    }
                }

            }
            catch { }
        }

        private static string ConnectUiApiAndResolveStamp(string[] args, out bool schemaAlreadyStamped)
        {
            var sw = Stopwatch.StartNew();
            var guiApi = new SboGuiApi();
            string connStr = args != null && args.Length > 0 && !args[0].StartsWith("--", StringComparison.Ordinal)
                ? args[0]
                : "0030002C0030002C00530041005000420044005F00440061007400650076002C0050004C006F006D0056004900490056";

            guiApi.Connect(connStr);
            _sboApp = guiApi.GetApplication(-1);

            string dbName = "default";
            try { dbName = _sboApp.Company.DatabaseName ?? "default"; } catch { }
            foreach (char c in Path.GetInvalidFileNameChars()) dbName = dbName.Replace(c, '_');
            string stampPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, $"gpao-schema-v6-{dbName}.stamp");
            schemaAlreadyStamped = File.Exists(stampPath);
            GpaoDiagnostics.Log($"[CONNECT] UI API connected to DB='{dbName}' in {sw.ElapsedMilliseconds}ms");
            return stampPath;
        }

        private static Company EnsureDiCompanyConnected()
        {
            if (_sboCompany != null && _sboCompany.Connected)
            {
                return _sboCompany;
            }

            var sw = Stopwatch.StartNew();
            _sboCompany = (Company)_sboApp.Company.GetDICompany();
            GpaoDiagnostics.Log($"[CONNECT] DI API GetDICompany() completed in {sw.ElapsedMilliseconds}ms (Connected={_sboCompany?.Connected})");
            if (_sboCompany == null || !_sboCompany.Connected)
            {
                throw new InvalidOperationException("Impossible d'obtenir la connexion DI API via Single Sign-On.");
            }
            return _sboCompany;
        }

        private static void RunSchemaDiscovery()
        {
            string outPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "gpao-db-schema.txt");
            var sb = new System.Text.StringBuilder();
            ConnectUiApiAndResolveStamp(Array.Empty<string>(), out _);
            var cmp = EnsureDiCompanyConnected();

            sb.AppendLine($"=== SAP B1 DB SCHEMA DISCOVERY ({_sboApp.Company.DatabaseName}) ===");
            var exec = new SapHanaQueryExecutor(cmp);

            sb.AppendLine("\n--- 1. USER TABLES (OUTB) ---");
            foreach (var r in exec.Query(@"SELECT ""TableName"", ""Descr"", ""ObjectType"" FROM ""OUTB"" WHERE ""TableName"" NOT LIKE 'GAS_%' ORDER BY ""TableName"""))
            {
                sb.AppendLine($"@{r["TableName"]} | {r["Descr"]} | Obj={r["ObjectType"]}");
            }

            sb.AppendLine("\n--- 2. USER FIELDS ON OWOR, WOR1, OIGN, IGN1, OITM, OHEM & @TABLES (CUFD) ---");
            string cufdSql = @"
SELECT ""TableID"", ""FieldID"", ""AliasID"", ""Descr"", ""TypeID"", ""RTable""
FROM ""CUFD""
WHERE ""AliasID"" NOT LIKE 'GAS_%'
  AND (""TableID"" IN ('OWOR','WOR1','OIGN','IGN1','OITM','OHEM') OR (""TableID"" LIKE '@%' AND ""TableID"" NOT LIKE '@GAS_%'))
ORDER BY ""TableID"", ""FieldID""";
            foreach (var r in exec.Query(cufdSql))
            {
                sb.AppendLine($"{r["TableID"]}.U_{r["AliasID"]} (Fld={r["FieldID"]}, Type={r["TypeID"]}, RTable={r["RTable"]}) : {r["Descr"]}");
            }

            sb.AppendLine("\n--- 3. VALID VALUES (UFD1) ON OWOR, OIGN, OITM & @TABLES ---");
            string ufd1Sql = @"
SELECT U.""TableID"", C.""AliasID"", U.""FldValue"", U.""Descr""
FROM ""UFD1"" U
INNER JOIN ""CUFD"" C ON C.""TableID"" = U.""TableID"" AND C.""FieldID"" = U.""FieldID""
WHERE C.""AliasID"" NOT LIKE 'GAS_%'
  AND (U.""TableID"" IN ('OWOR','OIGN','OITM') OR (U.""TableID"" LIKE '@%' AND U.""TableID"" NOT LIKE '@GAS_%'))
ORDER BY U.""TableID"", C.""AliasID"", U.""IndexID""";
            foreach (var r in exec.Query(ufd1Sql))
            {
                sb.AppendLine($"{r["TableID"]}.U_{r["AliasID"]} = '{r["FldValue"]}' ({r["Descr"]})");
            }

            File.WriteAllText(outPath, sb.ToString(), System.Text.Encoding.UTF8);
        }

        private static void ApplyEventFilters()
        {
            var filters = new EventFilters();

            filters.Add(BoEventTypes.et_MENU_CLICK);

            var loadFilter = filters.Add(BoEventTypes.et_FORM_LOAD);
            loadFilter.AddEx(ReceiptFromProductionFormHandler.FormTypeEx);
            loadFilter.AddEx(ProductionOrderFormHandler.FormTypeEx);

            var resizeFilter = filters.Add(BoEventTypes.et_FORM_RESIZE);
            resizeFilter.AddEx(ReceiptFromProductionFormHandler.FormTypeEx);
            resizeFilter.AddEx(ProductionOrderFormHandler.FormTypeEx);

            var closeFilter = filters.Add(BoEventTypes.et_FORM_CLOSE);
            closeFilter.AddEx(ReceiptFromProductionFormHandler.FormTypeEx);

            var activateFilter = filters.Add(BoEventTypes.et_FORM_ACTIVATE);
            activateFilter.AddEx(ReceiptFromProductionFormHandler.FormTypeEx);

            var pressFilter = filters.Add(BoEventTypes.et_ITEM_PRESSED);
            pressFilter.AddEx(ReceiptFromProductionFormHandler.FormTypeEx);
            pressFilter.AddEx(ProductionOrderFormHandler.FormTypeEx);

            var comboFilter = filters.Add(BoEventTypes.et_COMBO_SELECT);
            comboFilter.AddEx(ReceiptFromProductionFormHandler.FormTypeEx);

            var lostFocusFilter = filters.Add(BoEventTypes.et_LOST_FOCUS);
            lostFocusFilter.AddEx(ReceiptFromProductionFormHandler.FormTypeEx);

            var validateFilter = filters.Add(BoEventTypes.et_VALIDATE);
            validateFilter.AddEx(ReceiptFromProductionFormHandler.FormTypeEx);
            validateFilter.AddEx(ProductionOrderFormHandler.FormTypeEx);

            var dataLoadFilter = filters.Add(BoEventTypes.et_FORM_DATA_LOAD);
            dataLoadFilter.AddEx(ReceiptFromProductionFormHandler.FormTypeEx);

            var dataAddFilter = filters.Add(BoEventTypes.et_FORM_DATA_ADD);
            dataAddFilter.AddEx(ReceiptFromProductionFormHandler.FormTypeEx);

            _sboApp.SetFilter(filters);
        }

        private static void OnMenuEvent(ref MenuEvent pVal, out bool bubbleEvent)
        {
            bubbleEvent = true;
            if (pVal.BeforeAction)
            {
                GpaoDiagnostics.MarkMenuClick(pVal.MenuUID);
            }
            else
            {
                long elapsed = GpaoDiagnostics.ElapsedSinceMenuClick(pVal.MenuUID);
                if (elapsed >= 0)
                    GpaoDiagnostics.Log($"[MENU DONE] MenuUID={pVal.MenuUID} total={elapsed}ms");
            }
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
                GpaoDiagnostics.Log($"[ITEM_EVENT ERROR] form={formUid} type={pVal.FormTypeEx} ev={pVal.EventType} item={pVal.ItemUID}: {ex}");
                try
                {
                    _sboApp.StatusBar.SetText(
                        $"[GPAO] {ex.Message}",
                        BoMessageTime.bmt_Short,
                        BoStatusBarMessageType.smt_Error);
                }
                catch { }
            }
        }

        private static void OnFormDataEvent(ref BusinessObjectInfo businessObjectInfo, out bool bubbleEvent)
        {
            bubbleEvent = true;
            try
            {
                if (businessObjectInfo.FormTypeEx == ReceiptFromProductionFormHandler.FormTypeEx)
                {
                    _receiptHandler.HandleFormDataEvent(ref businessObjectInfo, ref bubbleEvent);
                }
            }
            catch (Exception ex)
            {
                GpaoDiagnostics.Log($"[FORM_DATA ERROR] form={businessObjectInfo.FormUID} ev={businessObjectInfo.EventType}: {ex}");
                try
                {
                    _sboApp.StatusBar.SetText(
                        $"[GPAO] {ex.Message}",
                        BoMessageTime.bmt_Short,
                        BoStatusBarMessageType.smt_Error);
                }
                catch { }
            }
        }

        private static void OnAppEvent(BoAppEventTypes eventType)
        {
            GpaoDiagnostics.Log($"[APP_EVENT] {eventType}");
            switch (eventType)
            {
                case BoAppEventTypes.aet_ShutDown:
                case BoAppEventTypes.aet_CompanyChanged:
                case BoAppEventTypes.aet_ServerTerminition:
                    try
                    {
                        if (_sboCompany != null && _sboCompany.Connected)
                            _sboCompany.Disconnect();
                    }
                    catch { }
                    System.Windows.Forms.Application.Exit();
                    break;
            }
        }
    }

    public static class GpaoDiagnostics
    {
        private static readonly object Sync = new object();
        private static readonly Dictionary<string, Stopwatch> FormLoadWatches = new Dictionary<string, Stopwatch>();
        private static readonly Dictionary<string, Stopwatch> MenuWatches = new Dictionary<string, Stopwatch>();

        public static string LogFilePath { get; private set; } =
            Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "gpao-diagnostic.log");

        public static void Init()
        {
            try
            {
                File.WriteAllText(LogFilePath, $"=== GPAO Diagnostic Session Started {DateTime.Now:yyyy-MM-dd HH:mm:ss.fff} (PID={Process.GetCurrentProcess().Id}) ==={Environment.NewLine}");
            }
            catch { }
        }

        public static void Log(string message)
        {
            string line = $"[{DateTime.Now:HH:mm:ss.fff}] {message}";
            try
            {
                lock (Sync)
                {
                    File.AppendAllText(LogFilePath, line + Environment.NewLine);
                }
            }
            catch { }
            Trace.WriteLine(line);
        }

        public static void MarkMenuClick(string menuUid)
        {
            Log($"[MENU CLICK] MenuUID={menuUid} (BeforeAction=True)");
            lock (Sync)
            {
                MenuWatches[menuUid] = Stopwatch.StartNew();
            }
        }

        public static long ElapsedSinceMenuClick(string menuUid)
        {
            lock (Sync)
            {
                if (MenuWatches.TryGetValue(menuUid, out var sw))
                {
                    sw.Stop();
                    MenuWatches.Remove(menuUid);
                    return sw.ElapsedMilliseconds;
                }
            }
            return -1;
        }

        public static void MarkFormLoadBefore(string formUid, string formTypeEx)
        {
            Log($"[FORM_LOAD BEFORE] type={formTypeEx} uid={formUid}");
            lock (Sync)
            {
                FormLoadWatches[formUid] = Stopwatch.StartNew();
            }
        }

        public static long ElapsedSinceFormLoadBefore(string formUid)
        {
            lock (Sync)
            {
                if (FormLoadWatches.TryGetValue(formUid, out var sw))
                {
                    sw.Stop();
                    FormLoadWatches.Remove(formUid);
                    return sw.ElapsedMilliseconds;
                }
            }
            return -1;
        }
    }
}
