<#
    STEP 1 - Reads your LIVE Outlook rules and generates:
      - current-rules.csv   (open it in Excel)
      - rules-editor.html   (the editor, just double-click it)

    Read-only. It never modifies anything.

    Run it again whenever you want to refresh, and ALWAYS right before applying
    changes: Outlook syncs rules and their order can change.
#>
param(
    [string]$Folder = $PSScriptRoot
)

$ErrorActionPreference = 'Stop'
if (-not $Folder) { $Folder = (Get-Location).Path }
. (Join-Path $Folder '_common.ps1')

try {
    $ol = New-Object -ComObject Outlook.Application
} catch {
    throw "Could not connect to Outlook. You need classic desktop Outlook installed and configured. The 'new Outlook' app and Outlook on the web do not expose this interface."
}
$ns = $ol.GetNamespace("MAPI")

$all = @()
foreach ($store in @($ns.Stores)) {
    $res = Read-Rules $store
    if (-not $res.Rules.Count) { continue }
    Write-Host ("Store '{0}': {1} rules" -f $store.DisplayName, $res.Rules.Count) -ForegroundColor Cyan
    $all += $res.Rules
}

if (-not $all.Count) { throw "No rules found in any store." }

$csv = Join-Path $Folder 'current-rules.csv'
$all | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8

# --- build the HTML editor ---
$tplPath = Join-Path $Folder 'template.html'
if (-not (Test-Path $tplPath)) { throw "template.html is missing next to this script." }
$json = ($all | Select-Object Id, Order, Name, Store, Enabled, Conditions, Actions |
         ConvertTo-Json -Depth 3 -Compress)
$html = Join-Path $Folder 'rules-editor.html'
(Get-Content $tplPath -Raw -Encoding UTF8).Replace('__DATA__', $json) |
    Set-Content -Path $html -Encoding UTF8

$grp = $all | Group-Object { Get-Fingerprint $_.Name $_.Conditions $_.Actions } | Where-Object Count -gt 1
$extra = if ($grp) { (($grp | Measure-Object Count -Sum).Sum) - @($grp).Count } else { 0 }

Write-Host ""
Write-Host "Rules read ........ $($all.Count)"      -ForegroundColor Green
Write-Host "Duplicate groups .. $(@($grp).Count)"   -ForegroundColor Green
Write-Host "Redundant copies .. $extra"             -ForegroundColor Green
Write-Host ""
Write-Host "CSV   : $csv"
Write-Host "EDITOR: $html   <- double-click to open" -ForegroundColor Yellow
