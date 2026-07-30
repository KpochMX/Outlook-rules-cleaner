<#
    Generates a rules editor filled with MADE-UP data, so you can see how the
    tool works without having Outlook and without touching your real rules.

    Usage:  .\demo\generate-demo.ps1
    Output: demo\demo-editor.html
#>
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$tpl  = Join-Path $root 'template.html'
if (-not (Test-Path $tpl)) { throw "template.html is missing in $root" }

$folders = @(
    '\\Demo Mailbox\Deleted Items',
    '\\Demo Mailbox\Inbox\Reports',
    '\\Demo Mailbox\Inbox\Suppliers',
    '\\Demo Mailbox\Newsletters'
)

# (name, sender, folder index, how many duplicate copies)
$ruleTemplates = @(
    @('Weekly newsletter',     'newsletter@example.test',  3, 4),
    @('System notifications',  'noreply@example.test',     0, 3),
    @('Northern Supplier',     'orders@supplier.test',     2, 2),
    @('Daily reports',         'reports@example.test',     1, 2),
    @('Billing',               'invoices@supplier.test',   2, 1),
    @('Technical support',     'support@example.test',     1, 1),
    @('Delivery alerts',       'alerts@courier.test',      0, 1),
    @('Human resources',       'hr@example.test',          1, 1)
)

$rules = @()
$id = 0
foreach ($t in $ruleTemplates) {
    $name, $sender, $folderIdx, $copies = $t
    for ($c = 1; $c -le $copies; $c++) {
        $id++
        $rules += [pscustomobject]@{
            Id         = $id
            Order      = $id
            Name       = $name
            Store      = 'Demo Mailbox'
            Enabled    = $true
            Conditions = "From: $sender"
            Actions    = "Move to: $($folders[$folderIdx]) | Stop"
        }
    }
}

# a couple of subject-based rules, to show a different condition type
$id++
$rules += [pscustomobject]@{
    Id = $id; Order = $id; Name = 'Urgent orders'; Store = 'Demo Mailbox'; Enabled = $true
    Conditions = 'Subject contains: urgent; high priority'
    Actions    = "Move to: $($folders[2]) | Stop"
}
$id++
$rules += [pscustomobject]@{
    Id = $id; Order = $id; Name = 'Marketing'; Store = 'Demo Mailbox'; Enabled = $false
    Conditions = 'Subject/Body: offer; discount; promotion'
    Actions    = "Move to: $($folders[0])"
}

$json = $rules | ConvertTo-Json -Depth 3 -Compress
$out  = Join-Path $PSScriptRoot 'demo-editor.html'
(Get-Content $tpl -Raw -Encoding UTF8).Replace('__DATA__', $json) | Set-Content -Path $out -Encoding UTF8

$dup = $rules | Group-Object { "$($_.Name)||$($_.Conditions)||$($_.Actions)" } | Where-Object Count -gt 1
Write-Host "Sample rules ..... $($rules.Count)"  -ForegroundColor Green
Write-Host "Duplicate groups . $(@($dup).Count)" -ForegroundColor Green
Write-Host "Redundant copies . $((($dup | Measure-Object Count -Sum).Sum) - @($dup).Count)" -ForegroundColor Green
Write-Host ""
Write-Host "Open: $out" -ForegroundColor Yellow
