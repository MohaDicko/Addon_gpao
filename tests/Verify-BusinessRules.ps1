<#
.SYNOPSIS
Compiles Gaselia.Gpao.Core AND Gaselia.Gpao.SapAddon with Roslyn csc.exe (0 errors)
and executes the entire xUnit test suite in tests\Gaselia.Gpao.Tests.
#>
$ErrorActionPreference = "Stop"

$csc = "C:\Program Files\Microsoft Visual Studio\18\Community\MSBuild\Current\Bin\Roslyn\csc.exe"
if (-not (Test-Path $csc)) {
    $csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
}

$outDir = Join-Path $env:TEMP "gpao_verify_build"
if (Test-Path $outDir) { Remove-Item $outDir -Recurse -Force }
New-Item -ItemType Directory -Force -Path $outDir | Out-Null

# 1. Compile Gaselia.Gpao.Core.dll
$coreFiles = Get-ChildItem "src\Gaselia.Gpao.Core" -Filter "*.cs" -Recurse |
    Where-Object { $_.FullName -notmatch '\\(bin|obj)\\' } |
    Select-Object -ExpandProperty FullName
$coreDll = Join-Path $outDir "Gaselia.Gpao.Core.dll"

& $csc /nologo /target:library /langversion:latest /out:$coreDll $coreFiles
if ($LASTEXITCODE -ne 0) { throw "Compilation failed for Gaselia.Gpao.Core" }

# 2. Create SAP B1 COM Interop compile-time stubs & compile Gaselia.Gpao.SapAddon.exe
$sapStubPath = Join-Path $outDir "SapComStubs.cs"
$sapStubCode = @'
using System;

namespace SAPbobsCOM
{
    public enum BoObjectTypes { BoRecordset = 300, oUserTables = 153, oUserFields = 152 }
    public enum BoUTBTableType { bott_NoObject = 0, bott_NoObjectAutoIncrement = 3 }
    public enum BoFieldTypes { db_Alpha = 0, db_Memo = 1, db_Numeric = 2, db_Date = 3, db_Float = 4 }
    public enum BoFldSubTypes { st_None = 0, st_Quantity = 81, st_Percentage = 37 }

    public interface Company
    {
        bool Connected { get; }
        UserTables UserTables { get; }
        object GetBusinessObject(BoObjectTypes objType);
        void GetLastError(out int errCode, out string errMsg);
        void Disconnect();
    }
    public interface UserTables { UserTable Item(object index); }
    public interface UserTable { string Code { get; set; } string Name { get; set; } UserFields UserFields { get; } bool GetByKey(string key); int Add(); }
    public interface UserFields { Fields Fields { get; } }
    public interface Recordset { bool EoF { get; } Fields Fields { get; } void DoQuery(string queryStr); void MoveNext(); }
    public interface Fields { int Count { get; } Field Item(object index); }
    public interface Field { string Name { get; } object Value { get; set; } }
    public interface UserTablesMD
    {
        string TableName { get; set; }
        string TableDescription { get; set; }
        BoUTBTableType TableType { get; set; }
        bool GetByKey(string key);
        int Add();
    }
    public interface UserFieldsMD
    {
        string TableName { get; set; }
        string Name { get; set; }
        string Description { get; set; }
        BoFieldTypes Type { get; set; }
        BoFldSubTypes SubType { get; set; }
        int EditSize { get; set; }
        int Add();
    }
}

namespace SAPbouiCOM
{
    public enum BoMessageTime { bmt_Short = 1, bmt_Medium = 2, bmt_Long = 3 }
    public enum BoStatusBarMessageType { smt_Warning = 1, smt_Error = 2, smt_Success = 3 }
    public enum BoEventTypes
    {
        et_ITEM_PRESSED = 1, et_COMBO_SELECT = 4, et_LOST_FOCUS = 9, et_VALIDATE = 10,
        et_FORM_LOAD = 16, et_FORM_CLOSE = 19, et_FORM_ACTIVATE = 18, et_FORM_RESIZE = 21,
        et_MENU_CLICK = 22, et_CHOOSE_FROM_LIST = 27, et_FORM_DATA_ADD = 32, et_FORM_DATA_LOAD = 33
    }
    public enum BoAppEventTypes { aet_ShutDown = 0, aet_CompanyChanged = 1, aet_ServerTerminition = 3 }
    public enum BoFormMode { fm_FIND_MODE = 0, fm_OK_MODE = 1, fm_UPDATE_MODE = 2, fm_ADD_MODE = 3 }
    public enum BoFormItemTypes { it_BUTTON = 4, it_STATIC = 6, it_EDIT = 16, it_FOLDER = 99, it_COMBO_BOX = 113, it_MATRIX = 127 }
    public enum BoDataType { dt_SHORT_NUMBER = 0, dt_SHORT_TEXT = 2, dt_DATE = 4, dt_QUANTITY = 6 }
    public enum BoSearchKey { psk_ByValue = 0, psk_ByDescription = 1, psk_Index = 2 }

    public delegate void _IApplicationEvents_AppEventEventHandler(BoAppEventTypes EventType);
    public delegate void _IApplicationEvents_MenuEventEventHandler(ref MenuEvent pVal, out bool BubbleEvent);
    public delegate void _IApplicationEvents_ItemEventEventHandler(string FormUID, ref ItemEvent pVal, out bool BubbleEvent);
    public delegate void _IApplicationEvents_FormDataEventEventHandler(ref BusinessObjectInfo BusinessObjectInfo, out bool BubbleEvent);

    public class SboGuiApi
    {
        public void Connect(string ConnectionStr) { }
        public Application GetApplication(int AppId = -1) => null;
    }
    public interface Application
    {
        Company Company { get; }
        Forms Forms { get; }
        StatusBar StatusBar { get; }
        event _IApplicationEvents_AppEventEventHandler AppEvent;
        event _IApplicationEvents_MenuEventEventHandler MenuEvent;
        event _IApplicationEvents_ItemEventEventHandler ItemEvent;
        event _IApplicationEvents_FormDataEventEventHandler FormDataEvent;
        void SetFilter(EventFilters Filter);
        void LoadBatchActions(ref string XmlStr);
        string GetLastBatchResults();
        int MessageBox(string Text, int DefaultBtn = 1, string Btn1Caption = "OK", string Btn2Caption = "", string Btn3Caption = "");
    }
    public interface Company { string DatabaseName { get; } object GetDICompany(); }
    public interface StatusBar { void SetText(string Text, BoMessageTime MessageTime = BoMessageTime.bmt_Long, BoStatusBarMessageType MsgType = BoStatusBarMessageType.smt_Error); }
    public class EventFilters { public EventFilter Add(BoEventTypes EventType) => new EventFilter(); }
    public class EventFilter { public void AddEx(string FormType) { } }
    public struct MenuEvent { public string MenuUID; public bool BeforeAction; }
    public struct ItemEvent { public string FormTypeEx; public string ItemUID; public BoEventTypes EventType; public bool BeforeAction; }
    public struct BusinessObjectInfo { public string FormTypeEx; public string FormUID; public string ObjectKey; public BoEventTypes EventType; public bool BeforeAction; public bool ActionSuccess; }
    public interface Forms { Form Item(object Index); }
    public interface Form
    {
        string UniqueID { get; }
        int PaneLevel { get; set; }
        int Width { get; set; }
        int Height { get; set; }
        BoFormMode Mode { get; }
        Items Items { get; }
        DataSources DataSources { get; }
        void Freeze(bool newVal);
        void Update();
    }
    public interface Items { int Count { get; } Item Item(object Index); Item Add(string UID, BoFormItemTypes Type); }
    public interface Item
    {
        string UniqueID { get; }
        BoFormItemTypes Type { get; }
        int Left { get; set; }
        int Top { get; set; }
        int Width { get; set; }
        int Height { get; set; }
        int FromPane { get; set; }
        int ToPane { get; set; }
        int TextStyle { get; set; }
        bool Visible { get; set; }
        bool Enabled { get; set; }
        object Specific { get; }
    }
    public interface DataSources { DBDataSources DBDataSources { get; } UserDataSources UserDataSources { get; } }
    public interface DBDataSources { DBDataSource Item(object Index); }
    public interface DBDataSource { string GetValue(object Index, int RecordNumber); void SetValue(object Index, int RecordNumber, string Value); }
    public interface UserDataSources { UserDataSource Add(string UID, BoDataType DataType, int Length = 254); UserDataSource Item(object Index); }
    public interface UserDataSource { string Value { get; set; } }
    public interface DataBind { string TableName { get; } string Alias { get; } void SetBound(bool Bound, string TableName, string Alias); }
    public interface StaticText { string Caption { get; set; } }
    public interface Button { string Caption { get; set; } }
    public interface Folder { string Caption { get; set; } void GroupWith(string UID); void Select(); }
    public interface EditText { string Value { get; set; } DataBind DataBind { get; } }
    public interface ComboBox { ValidValues ValidValues { get; } ValidValue Selected { get; } DataBind DataBind { get; } void Select(object Index, BoSearchKey SearchKey); }
    public interface ValidValues { int Count { get; } ValidValue Add(string Value, string Description); void Remove(object Index, BoSearchKey SearchKey); }
    public interface ValidValue { string Value { get; } string Description { get; } }
    public interface Matrix { int RowCount { get; } Columns Columns { get; } void FlushToDataSource(); void AddRow(int RowCount = 1, int Position = -1); void Clear(); }
    public interface Columns { int Count { get; } Column Item(object Index); Column Add(string UID, BoFormItemTypes Type); }
    public interface Column { string UniqueID { get; } ColumnTitle TitleObject { get; } int Width { get; set; } bool Editable { get; set; } DataBind DataBind { get; } ValidValues ValidValues { get; } Cells Cells { get; } }
    public interface ColumnTitle { string Caption { get; set; } }
    public interface Cells { Cell Item(object Index); }
    public interface Cell { object Specific { get; } }
}
'@
[System.IO.File]::WriteAllText($sapStubPath, $sapStubCode, [System.Text.Encoding]::UTF8)
$sapStubDll = Join-Path $outDir "SapComStubs.dll"
& $csc /nologo /target:library /langversion:latest /out:$sapStubDll $sapStubPath
if ($LASTEXITCODE -ne 0) { throw "Compilation failed for SapComStubs" }

$addonFiles = Get-ChildItem "src\Gaselia.Gpao.SapAddon" -Filter "*.cs" -Recurse |
    Where-Object { $_.FullName -notmatch '\\(bin|obj)\\' } |
    Select-Object -ExpandProperty FullName
$addonExe = Join-Path $outDir "Gaselia.Gpao.SapAddon.exe"
& $csc /nologo /target:winexe /platform:x64 /langversion:latest /r:$coreDll /r:$sapStubDll /r:System.Windows.Forms.dll /r:System.Xml.dll /out:$addonExe $addonFiles
if ($LASTEXITCODE -ne 0) { throw "Compilation failed for Gaselia.Gpao.SapAddon" }
Write-Host "PASS: C# compilation verified for Gaselia.Gpao.Core.dll and Gaselia.Gpao.SapAddon.exe (x64)."

# 3. Compile & execute all unit tests in tests\Gaselia.Gpao.Tests
$xunitShimPath = Join-Path $outDir "XunitShim.cs"
$xunitShimCode = @'
using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;

namespace Xunit
{
    [AttributeUsage(AttributeTargets.Method)]
    public sealed class FactAttribute : Attribute { }

    public static class Assert
    {
        public static void Equal<T>(T expected, T actual)
        {
            if (!EqualityComparer<T>.Default.Equals(expected, actual))
                throw new Exception($"Assert.Equal failed: expected '{expected}', actual '{actual}'.");
        }
        public static void True(bool condition, string userMessage = null)
        {
            if (!condition) throw new Exception("Assert.True failed" + (userMessage != null ? ": " + userMessage : "."));
        }
        public static void False(bool condition, string userMessage = null)
        {
            if (condition) throw new Exception("Assert.False failed" + (userMessage != null ? ": " + userMessage : "."));
        }
        public static void NotNull(object obj)
        {
            if (obj == null) throw new Exception("Assert.NotNull failed.");
        }
        public static void Contains<T>(IEnumerable<T> collection, Predicate<T> filter)
        {
            if (collection == null || !collection.Any(x => filter(x)))
                throw new Exception("Assert.Contains failed: no matching element found.");
        }
        public static void DoesNotContain<T>(IEnumerable<T> collection, Predicate<T> filter)
        {
            if (collection != null && collection.Any(x => filter(x)))
                throw new Exception("Assert.DoesNotContain failed: matching element was found.");
        }
    }
}

public static class TestRunnerMain
{
    public static int Main()
    {
        int passed = 0;
        int failed = 0;
        foreach (var type in Assembly.GetExecutingAssembly().GetTypes())
        {
            foreach (var method in type.GetMethods(BindingFlags.Public | BindingFlags.Instance))
            {
                if (method.GetCustomAttribute<Xunit.FactAttribute>() == null) continue;
                try
                {
                    var instance = Activator.CreateInstance(type);
                    method.Invoke(instance, null);
                    passed++;
                }
                catch (TargetInvocationException tie)
                {
                    failed++;
                    Console.Error.WriteLine($"FAIL: {type.Name}.{method.Name} -> {tie.InnerException?.Message ?? tie.Message}");
                }
                catch (Exception ex)
                {
                    failed++;
                    Console.Error.WriteLine($"FAIL: {type.Name}.{method.Name} -> {ex.Message}");
                }
            }
        }
        Console.WriteLine($"PASS: {passed} business-rule unit tests executed ({failed} failed).");
        return failed == 0 ? 0 : 1;
    }
}
'@
[System.IO.File]::WriteAllText($xunitShimPath, $xunitShimCode, [System.Text.Encoding]::UTF8)

$testFiles = @(Get-ChildItem "tests\Gaselia.Gpao.Tests" -Filter "*.cs" -Recurse |
    Where-Object { $_.FullName -notmatch '\\(bin|obj)\\' } |
    Select-Object -ExpandProperty FullName) + @($xunitShimPath)
$testExe = Join-Path $outDir "Gaselia.Gpao.Tests.exe"

& $csc /nologo /target:exe /langversion:latest /r:$coreDll /out:$testExe $testFiles
if ($LASTEXITCODE -ne 0) { throw "Compilation failed for Gaselia.Gpao.Tests" }

& $testExe
if ($LASTEXITCODE -ne 0) { throw "Business-rule unit tests failed!" }
