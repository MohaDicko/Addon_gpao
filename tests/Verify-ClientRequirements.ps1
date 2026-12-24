<#
.SYNOPSIS
Verifies all client requirements (V1 + Maquettes V3 + client feedback 23/12/2026):
1. OWOR (65211): no Ligne/Quart, has Heure d'ouverture/fin, et_FORM_RESIZE layout, GetAsXML (no slow COM loop)
2. OIGN (65214): no tabSP / tabCOND, only CO2/Plasturgie/BG/Siroperie, Equipe as ComboBox, 8 common fields on all 4 tabs
3. BG: includes all 10 conditioning/preform fields
4. CO2/Plasturgie/BG/Siroperie: full TRS/TRG time block + interference matrix; Plasturgie dropdowns & no QTE_FIN
5. Program.cs: SAP B1 EventFilters enabled
6. Metadata: all bound U_GAS_* UDFs exist in SapMetadataInstaller.cs
#>
$ErrorActionPreference = "Stop"

$owor = Get-Content "src\Gaselia.Gpao.SapAddon\Forms\ProductionOrderFormHandler.cs" -Raw
$rfp  = Get-Content "src\Gaselia.Gpao.SapAddon\Forms\ReceiptFromProductionFormHandler.cs" -Raw
$prog = Get-Content "src\Gaselia.Gpao.SapAddon\Program.cs" -Raw
$meta = Get-Content "src\Gaselia.Gpao.SapAddon\Infrastructure\SapMetadataInstaller.cs" -Raw

$failures = [System.Collections.Generic.List[string]]::new()
function Assert-True([bool]$cond, [string]$msg) {
    if (-not $cond) { $failures.Add($msg) }
}

# 1. OWOR (65211)
Assert-True ($owor -notmatch '"txtLigne"' -and $owor -notmatch '"lblLigne"') "OWOR must not contain Ligne de production"
Assert-True ($owor -notmatch '"cmbQuart"' -and $owor -notmatch '"lblQuart"') "OWOR must not contain Quart"
Assert-True ($owor -match '"txtHOuv"' -and $owor -match '"txtHFin"') "OWOR must contain txtHOuv and txtHFin"
Assert-True ($owor -match 'et_FORM_RESIZE') "OWOR must handle et_FORM_RESIZE to prevent overlap"
Assert-True ($owor -match 'RenameOrderDateLabelsFast' -and $owor -match 'gpao-owor-uids\.stamp') "OWOR must use disk-cached RenameOrderDateLabelsFast() for instant label renaming"
Assert-True ($owor -notmatch 'GetAsXML\(\)') "OWOR must not call GetAsXML() (causes 15-20s lag on large system forms)"
Assert-True ($prog -match 'resizeFilter\.AddEx\(ProductionOrderFormHandler\.FormTypeEx\)') "Program.cs EventFilters must include et_FORM_RESIZE for OWOR"

# 2. Tabs & Socle commun
Assert-True ($rfp -notmatch 'AddFolderTab\([^;]+"tabSP"') "tabSP (Suivi Prod.) must be removed"
Assert-True ($rfp -notmatch 'AddFolderTab\([^;]+"tabCOND"') "tabCOND (Conditionnement) must be removed"
foreach ($tab in @("tabCO2", "tabPL", "tabBG", "tabSIR")) {
    Assert-True ($rfp -match "AddFolderTab\([^;]+""$tab""") "Tab $tab must be present"
}
Assert-True ($rfp -match 'PlaceCombo\([^;]+"U_GAS_EQUIPE"') "Equipe must be a ComboBox (PlaceCombo)"
foreach ($udf in @("U_GAS_EQUIPE","U_GAS_QUART","U_GAS_CHEF_EQ","U_GAS_NOM_CHEF","U_GAS_DATE_DEB","U_GAS_HEURE_DEB","U_GAS_DATE_FIN","U_GAS_HEURE_FIN")) {
    Assert-True ($rfp -match "PlaceCommonBaseBlock[\s\S]*?""$udf""") "PlaceCommonBaseBlock must include $udf"
}
foreach ($method in @("BuildCo2Tab","BuildPlasturgieTab","BuildBgTab","BuildSiroperieTab")) {
    Assert-True ($rfp -match "private void $method\([\s\S]*?PlaceCommonBaseBlock\(") "$method must include PlaceCommonBaseBlock"
    Assert-True ($rfp -match "private void $method\([\s\S]*?PlaceFullTrsBlock\(") "$method must include PlaceFullTrsBlock"
}

# 3. BG conditioning fields
$bgBody = [regex]::Match($rfp, 'private void BuildBgTab\([^\)]+\)\s*\{([\s\S]*?)\n        \}').Groups[1].Value
foreach ($udf in @("U_GAS_CADENCE_OP","U_GAS_NB_MOULES","U_GAS_NB_VANNES","U_GAS_PREF_CHARG","U_GAS_PREF_SOUF","U_GAS_PREF_CONSO","U_GAS_BTLE_SOUT","U_GAS_BLOCAGE_PK","U_GAS_TOT_CONF_PK","U_GAS_ECART_PK")) {
    Assert-True ($bgBody -match """$udf""") "BuildBgTab must include $udf"
}

# 4. CO2 & Plasturgie specifics
Assert-True ($rfp -match 'BuildCo2Tab[\s\S]*?"U_GAS_CO2_ECART"') "BuildCo2Tab must include U_GAS_CO2_ECART"
Assert-True ($rfp -match 'BuildCo2Tab[\s\S]*?"mIntCo2"') "BuildCo2Tab must include mIntCo2"
Assert-True ($rfp -match 'PlaceCombo\([^;]+"U_GAS_PL_COULEUR"') "Plasturgie Couleur must be ComboBox"
Assert-True ($rfp -match 'PlaceCombo\([^;]+"U_GAS_PL_GRAMMAGE"') "Plasturgie Grammage must be ComboBox"
$plBody = [regex]::Match($rfp, 'private void BuildPlasturgieTab\([^\)]+\)\s*\{([\s\S]*?)\n        \}').Groups[1].Value
Assert-True ($plBody -notmatch 'U_GAS_PL_QTE_FIN') "BuildPlasturgieTab must not display U_GAS_PL_QTE_FIN"

# 5. EventFilters & Phase 2 Business Rules Active
Assert-True ($prog -match 'ApplyEventFilters\(\)' -and $prog -match '_sboApp\.SetFilter\(') "Program.cs must apply SAP B1 EventFilters"
Assert-True ($prog -match 'private const bool UiOnlyV1Mode = false;') "Program.cs must have UiOnlyV1Mode = false so business rules and validations run"
Assert-True ($prog -match 'BoEventTypes\.et_FORM_ACTIVATE') "Program.cs EventFilters must include et_FORM_ACTIVATE to detect Production Order selection"
Assert-True ($rfp -match 'HideLegacySuiviProductionTab' -and $rfp -match '"uaf_0"') "ReceiptFromProductionFormHandler must hide SAP B1 legacy Suivi Production tab (uaf_0)"
Assert-True ($rfp -match 'PlaceEdit\(form,\s*createMissing,\s*pane,\s*\$"lNE\{prefix\}",\s*\$"tNE\{prefix\}",\s*"Nom Chef Équipe",\s*"U_GAS_NOM_CHEF",\s*col2,\s*y,\s*readOnly:\s*true\)') "Nom Chef Equipe must be readOnly: true"
Assert-True ($rfp -match 'Écart conditionnement \(Pack\)') "BG tab must display Écart conditionnement (Pack) in read-only"

$repo = Get-Content "src\Gaselia.Gpao.Core\Sap\HanaProductionRepository.cs" -Raw
Assert-True ($repo -match '@LIGNE_OP3' -and $repo -match '@T_CONDITIONNEMENT' -and $repo -match 'OHEM' -and $repo -match "U_Gamme") "HanaProductionRepository must bind to Gaselia tables (@LIGNE_OP3, @T_CONDITIONNEMENT, OHEM, OITM.U_Gamme)"

# 6. All bound UDFs exist in SapMetadataInstaller.cs
$oignUdfs = [regex]::Matches($rfp, '"U_(GAS_[^"]+)"') | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique
foreach ($u in $oignUdfs) { Assert-True ($meta -match """$u""") "Missing OIGN UDF in SapMetadataInstaller: $u" }
$oworUdfs = [regex]::Matches($owor, '"U_(GAS_[^"]+)"') | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique
foreach ($u in $oworUdfs) { Assert-True ($meta -match """$u""") "Missing OWOR UDF in SapMetadataInstaller: $u" }

# 7. Verify all ProductionUnitType enum references exist in Enums.cs
$enums = Get-Content "src\Gaselia.Gpao.Core\Models\Enums.cs" -Raw
foreach ($m in [regex]::Matches($rfp, 'ProductionUnitType\.([A-Za-z0-9_]+)')) {
    $val = $m.Groups[1].Value
    Assert-True ($enums -match "\b$val\b") "Unknown ProductionUnitType.$val in ReceiptFromProductionFormHandler.cs"
}

if ($failures.Count -gt 0) {
    $failures | ForEach-Object { Write-Error $_ }
    exit 1
}
Write-Host "PASS: All client requirements verified ($($oignUdfs.Count) OIGN UDFs, $($oworUdfs.Count) OWOR UDFs, 4 tabs, OWOR instant open)."
