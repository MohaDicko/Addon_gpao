<#
.SYNOPSIS
Verifies ReceiptFromProductionFormHandler.cs UI layout geometry before pushing:
- No ItemUID >= 10 chars
- No duplicate ItemUIDs
- No bounding-box overlaps on any pane
- No vertical/horizontal overflow beyond SAP B1 tab area
#>
param(
    [string]$HandlerPath = "src\Gaselia.Gpao.SapAddon\Forms\ReceiptFromProductionFormHandler.cs",
    [int]$AreaWidth = 1440,
    [int]$AreaHeight = 350
)

$ErrorActionPreference = "Stop"
$code = Get-Content $HandlerPath -Raw

# Extract constants
function Get-Const([string]$name, [int]$default) {
    if ($code -match "private const int $name\s*=\s*(\d+);") { return [int]$Matches[1] }
    return $default
}

$RowStep    = Get-Const "RowStep" 17
$SectionGap = Get-Const "SectionGap" 6
$LabelWidth = Get-Const "LabelWidth" 185
$EditOffset = Get-Const "EditOffset" 190
$EditWidth  = Get-Const "EditWidth" 115
$ColGap     = Get-Const "ColGap" 315

$allItems = [System.Collections.Generic.List[object]]::new()
$uids = @{}
$errors = [System.Collections.Generic.List[string]]::new()

function Add-Rect([string]$pane, [string]$uid, [int]$l, [int]$t, [int]$w, [int]$h) {
    if ($uid.Length -ge 10) {
        $errors.Add("ItemUID >= 10 chars: '$uid' ($($uid.Length) chars) on $pane")
    }
    if ($uids.ContainsKey($uid)) {
        $errors.Add("Duplicate ItemUID: '$uid' (already on $($uids[$uid]), repeated on $pane)")
    } else {
        $uids[$uid] = $pane
    }
    $allItems.Add([PSCustomObject]@{
        Pane   = $pane
        Uid    = $uid
        Left   = $l
        Top    = $t
        Right  = $l + $w
        Bottom = $t + $h
        Width  = $w
        Height = $h
    })
}

# Simulate SyncAllTabsLayout coordinates
$baseTop = 105
$col1 = 15
$col2 = $col1 + $ColGap
$col3 = $col2 + $ColGap + 15
$rightWidth = [Math]::Max(520, $AreaWidth - ($col3 - $col1))

# Parse each Build*Tab method body
$tabMethods = @(
    @{ Name = "BuildCo2Tab";            Pane = "CO2" },
    @{ Name = "BuildPlasturgieTab";     Pane = "Plasturgie" },
    @{ Name = "BuildBgTab";             Pane = "BG" },
    @{ Name = "BuildSiroperieTab";      Pane = "Siroperie" }
)

foreach ($tm in $tabMethods) {
    $mPattern = "private void $($tm.Name)\([^\)]+\)\s*\{([\s\S]*?)\n        \}"
    if ($code -notmatch $mPattern) {
        $errors.Add("Method $($tm.Name) not found")
        continue
    }
    $body = $Matches[1]
    $pane = $tm.Pane

    $vars = @{
        "top"        = $baseTop
        "y"          = $baseTop
        "ry"         = $baseTop
        "col1"       = $col1
        "col2"       = $col2
        "col3"       = $col3
        "rightWidth" = $rightWidth
        "areaHeight" = $AreaHeight
    }

    foreach ($rawLine in ($body -split "`n")) {
        $line = $rawLine.Trim()
        if ($line -match '^//') { continue }

        # Simple integer assignments
        if ($line -match '^int\s+mtxH\s*=\s*Math\.Max\((\d+),\s*areaHeight\s*-\s*\(ry\s*-\s*top\)\s*-\s*(\d+)\);') {
            $vars["mtxH"] = [Math]::Max([int]$Matches[1], $AreaHeight - ($vars["ry"] - $baseTop) - [int]$Matches[2])
            continue
        }
        if ($line -match '^int\s+mtxH\s*=\s*Math\.Max\((\d+),\s*areaHeight\s*-\s*(\d+)\);') {
            $vars["mtxH"] = [Math]::Max([int]$Matches[1], $AreaHeight - [int]$Matches[2])
            continue
        }
        if ($line -match '^int\s+eachMtxH\s*=\s*Math\.Max\((\d+),\s*\(areaHeight\s*-\s*(\d+)\)\s*/\s*2\);') {
            $vars["eachMtxH"] = [Math]::Max([int]$Matches[1], [int][Math]::Floor(($AreaHeight - [int]$Matches[2]) / 2))
            continue
        }
        if ($line -match '^const int bgRightStep\s*=\s*(\d+);') {
            $vars["bgRightStep"] = [int]$Matches[1]; continue
        }
        if ($line -match '^(?:int\s+)?(y|ry)\s*=\s*top;') {
            $vars[$Matches[1]] = $baseTop; continue
        }
        if ($line -match '^(y|ry)\s*\+=\s*(RowStep|bgRightStep)\s*\+\s*SectionGap\s*\+\s*(\d+);') {
            $step = if ($Matches[2] -eq "bgRightStep") { $vars["bgRightStep"] } else { $RowStep }
            $vars[$Matches[1]] += $step + $SectionGap + [int]$Matches[3]; continue
        }
        if ($line -match '^(y|ry)\s*\+=\s*(RowStep|bgRightStep)\s*\+\s*SectionGap;') {
            $step = if ($Matches[2] -eq "bgRightStep") { $vars["bgRightStep"] } else { $RowStep }
            $vars[$Matches[1]] += $step + $SectionGap; continue
        }
        if ($line -match '^(y|ry)\s*\+=\s*SectionGap\s*\+\s*(\d+);') {
            $vars[$Matches[1]] += $SectionGap + [int]$Matches[2]; continue
        }
        if ($line -match '^(y|ry)\s*\+=\s*(RowStep|bgRightStep);') {
            $step = if ($Matches[2] -eq "bgRightStep") { $vars["bgRightStep"] } else { $RowStep }
            $vars[$Matches[1]] += $step; continue
        }
        if ($line -match '^(y|ry)\s*\+=\s*SectionGap;') {
            $vars[$Matches[1]] += $SectionGap; continue
        }

        function Eval-Expr([string]$expr) {
            $e = $expr.Trim()
            if ($e -match '^(col1|col2|col3|y|ry|top|mtxH|eachMtxH|rightWidth)$') { return $vars[$e] }
            if ($e -match '^col3\s*\+\s*ColGap$') { return $vars["col3"] + $ColGap }
            if ($e -match '^top\s*\+\s*RowStep\s*\+\s*(\d+)$') { return $baseTop + $RowStep + [int]$Matches[1] }
            if ($e -match '^(\d+)$') { return [int]$Matches[1] }
            throw "Unsupported expr: $e"
        }

        if ($line -match 'PlaceHeader\(form,\s*createMissing,\s*p,\s*"([^"]+)",\s*"[^"]*",\s*([^,]+),\s*([^,\)]+)') {
            $uid = $Matches[1]; $lx = Eval-Expr $Matches[2]; $ty = Eval-Expr $Matches[3]
            Add-Rect $pane $uid $lx $ty 300 15
        }
        elseif ($line -match 'Place(?:Edit|Combo)\([^,]+,\s*createMissing,\s*p,\s*"([^"]+)",\s*"([^"]+)",\s*"[^"]*",\s*"[^"]*",\s*([^,]+),\s*([^,\)]+)') {
            $lUid = $Matches[1]; $tUid = $Matches[2]; $lx = Eval-Expr $Matches[3]; $ty = Eval-Expr $Matches[4]
            Add-Rect $pane $lUid $lx $ty $LabelWidth 14
            Add-Rect $pane $tUid ($lx + $EditOffset) $ty $EditWidth 14
        }
        elseif ($line -match '(?:ry\s*=\s*)?PlaceInterferenceMatrix\(form,\s*createMissing,\s*p,\s*"([^"]+)",\s*"([^"]+)",\s*([^,]+),\s*([^,]+),\s*([^,]+),\s*([^,\)]+)(?:,\s*includeGmao:\s*(?:true|false))?\)') {
            $bUid = $Matches[1]; $mUid = $Matches[2]
            $lx = Eval-Expr $Matches[3]; $ty = Eval-Expr $Matches[4]; $mh = Eval-Expr $Matches[5]; $mw = Eval-Expr $Matches[6]
            if ($mh -lt 50) { $errors.Add("Matrix height < 50px (SAP B1 min clamp risk) on ${pane}: $mUid height=$mh") }
            Add-Rect $pane $bUid $lx $ty 120 15
            Add-Rect $pane $mUid $lx ($ty + 18) $mw $mh
            if ($line -match '^ry\s*=') { $vars["ry"] = $ty + 18 + $mh }
        }
        elseif ($line -match '(?:ry\s*=\s*)?PlaceSiroperieMpMatrix\(form,\s*createMissing,\s*p,\s*([^,]+),\s*([^,]+),\s*([^,]+),\s*([^\)]+)\)') {
            $lx = Eval-Expr $Matches[1]; $ty = Eval-Expr $Matches[2]; $mh = Eval-Expr $Matches[3]; $mw = Eval-Expr $Matches[4]
            if ($mh -lt 50) { $errors.Add("Matrix height < 50px (SAP B1 min clamp risk) on ${pane}: mtxSiMp height=$mh") }
            Add-Rect $pane "btnAddMp" $lx $ty 120 15
            Add-Rect $pane "mtxSiMp" $lx ($ty + 18) $mw $mh
            if ($line -match '^ry\s*=') { $vars["ry"] = $ty + 18 + $mh }
        }
        elseif ($line -match '(?:(y|ry)\s*=\s*)?PlaceCommonBaseBlock\(form,\s*createMissing,\s*p,\s*"([^"]+)",\s*[^,]+,\s*([^,]+),\s*([^,]+),\s*([^,\)]+)(?:,\s*includeHeader:\s*(true|false))?(?:,\s*rowStep:\s*(RowStep|bgRightStep))?\)') {
            $assignVar = $Matches[1]; $pfx = $Matches[2]
            $c1 = Eval-Expr $Matches[3]; $c2 = Eval-Expr $Matches[4]; $ty = Eval-Expr $Matches[5]
            $incHdr = if ($Matches[6] -eq "false") { $false } else { $true }
            $cbStep = if ($Matches[7] -eq "bgRightStep") { $vars["bgRightStep"] } else { $RowStep }
            if ($incHdr) {
                Add-Rect $pane "hCm$pfx" $c1 $ty 300 15
                $ty += $cbStep
            }
            Add-Rect $pane "lEq$pfx" $c1 $ty $LabelWidth 14
            Add-Rect $pane "cEq$pfx" ($c1 + $EditOffset) $ty $EditWidth 14
            Add-Rect $pane "lQr$pfx" $c2 $ty $LabelWidth 14
            Add-Rect $pane "cQr$pfx" ($c2 + $EditOffset) $ty $EditWidth 14
            $ty += $cbStep
            Add-Rect $pane "lCE$pfx" $c1 $ty $LabelWidth 14
            Add-Rect $pane "tCE$pfx" ($c1 + $EditOffset) $ty $EditWidth 14
            Add-Rect $pane "lNE$pfx" $c2 $ty $LabelWidth 14
            Add-Rect $pane "tNE$pfx" ($c2 + $EditOffset) $ty $EditWidth 14
            $ty += $cbStep
            Add-Rect $pane "lDD$pfx" $c1 $ty $LabelWidth 14
            Add-Rect $pane "tDD$pfx" ($c1 + $EditOffset) $ty $EditWidth 14
            Add-Rect $pane "lHD$pfx" $c2 $ty $LabelWidth 14
            Add-Rect $pane "tHD$pfx" ($c2 + $EditOffset) $ty $EditWidth 14
            $ty += $cbStep
            Add-Rect $pane "lDF$pfx" $c1 $ty $LabelWidth 14
            Add-Rect $pane "tDF$pfx" ($c1 + $EditOffset) $ty $EditWidth 14
            Add-Rect $pane "lHF$pfx" $c2 $ty $LabelWidth 14
            Add-Rect $pane "tHF$pfx" ($c2 + $EditOffset) $ty $EditWidth 14
            $ty += $cbStep
            if ($assignVar) { $vars[$assignVar] = $ty }
        }
        elseif ($line -match '(?:(y|ry)\s*=\s*)?PlaceFullTrsBlock\(form,\s*createMissing,\s*p,\s*"([^"]+)",\s*([^,]+),\s*([^,]+),\s*([^,\)]+)(?:,\s*bgRightStep)?\)') {
            $assignVar = $Matches[1]; $pfx = $Matches[2]
            $c1 = Eval-Expr $Matches[3]; $c2 = Eval-Expr $Matches[4]; $ty = Eval-Expr $Matches[5]
            $step = if ($line -match 'bgRightStep\);?$') { $vars["bgRightStep"] } else { $RowStep }
            Add-Rect $pane "hTm$pfx" $c1 $ty 300 15
            $ty += $RowStep
            $pairs = @(
                @("TO", "TN"), @("MM", "TR"), @("PD", "TM"), @("NT", "PV"),
                @("PQ", "TU"), @("TA", "QP"), @("QB", "TD"), @("TP", "TQ"),
                @("RS", "RG")
            )
            foreach ($pair in $pairs) {
                Add-Rect $pane "l$($pair[0])$pfx" $c1 $ty $LabelWidth 14
                Add-Rect $pane "t$($pair[0])$pfx" ($c1 + $EditOffset) $ty $EditWidth 14
                Add-Rect $pane "l$($pair[1])$pfx" $c2 $ty $LabelWidth 14
                Add-Rect $pane "t$($pair[1])$pfx" ($c2 + $EditOffset) $ty $EditWidth 14
                $ty += $step
            }
            Add-Rect $pane "lDB$pfx" $c1 $ty $LabelWidth 14
            Add-Rect $pane "tDB$pfx" ($c1 + $EditOffset) $ty $EditWidth 14
            $ty += $step
            if ($assignVar) { $vars[$assignVar] = $ty }
        }
    }
}

# Check overlaps & bounds per pane
$maxRight = $col1 + $AreaWidth
$maxBottom = $baseTop + $AreaHeight

foreach ($group in ($allItems | Group-Object Pane)) {
    $items = $group.Group
    foreach ($it in $items) {
        if ($it.Right -gt $maxRight) {
            $errors.Add("Horizontal overflow on $($group.Name): $($it.Uid) Right=$($it.Right) > $maxRight")
        }
        if ($it.Bottom -gt $maxBottom) {
            $errors.Add("Vertical overflow on $($group.Name): $($it.Uid) Bottom=$($it.Bottom) > $maxBottom")
        }
    }
    for ($i = 0; $i -lt $items.Count; $i++) {
        for ($j = $i + 1; $j -lt $items.Count; $j++) {
            $a = $items[$i]; $b = $items[$j]
            if ($a.Left -lt $b.Right -and $a.Right -gt $b.Left -and $a.Top -lt $b.Bottom -and $a.Bottom -gt $b.Top) {
                $errors.Add("OVERLAP on $($group.Name): $($a.Uid) [$($a.Left),$($a.Top)-$($a.Right),$($a.Bottom)] vs $($b.Uid) [$($b.Left),$($b.Top)-$($b.Right),$($b.Bottom)]")
            }
        }
    }
}

Write-Host "Checked $($allItems.Count) UI items across $($tabMethods.Count) tabs (area ${AreaWidth}x${AreaHeight})."
if ($errors.Count -gt 0) {
    $errors | ForEach-Object { Write-Error $_ }
    exit 1
}
Write-Host "PASS: 0 overlaps, 0 overflows, 0 duplicate UIDs, 0 UIDs >= 10 chars."
