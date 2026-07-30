<#
    Shared logic for 1-export.ps1 and 2-apply.ps1.

    IMPORTANT: a rule's "fingerprint" must be computed EXACTLY the same way in
    both scripts, or matching breaks. That is why it lives here and is not
    duplicated.
#>

function Get-Val { param($block) try { & $block } catch { $null } }

# The user's real Downloads folder. Do not assume "$env:USERPROFILE\Downloads":
# some people have moved it to another drive.
function Get-DownloadsFolder {
    $guid = '{374DE290-123F-4565-9164-39C4925E467B}'
    try {
        $v = (Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders' -ErrorAction Stop).$guid
        if ($v) {
            $p = [Environment]::ExpandEnvironmentVariables($v)
            if (Test-Path $p) { return $p }
        }
    } catch { }
    return (Join-Path $env:USERPROFILE 'Downloads')
}

# Normalises lists (addresses, text): drops blanks, lowercases, sorts, dedupes.
# Without this the fingerprint is unstable: COM sometimes returns empty addresses.
function Join-Norm {
    param($list)
    if (-not $list) { return $null }
    $v = @($list | ForEach-Object { "$_".Trim().ToLower() } |
           Where-Object { $_ } | Sort-Object -Unique)
    if (-not $v.Count) { return $null }
    return ($v -join '; ')
}

# Returns @{ Conditions = '...'; Actions = '...' } for a COM rule.
function Get-RuleInfo {
    param($r)

    $cond = @(); $act = @()

    $c = $r.Conditions
    $from = Get-Val { if ($c.From.Enabled) { Join-Norm ($c.From.Recipients | ForEach-Object { $_.Address }) } }
    if ($from) { $cond += "From: $from" }
    $sa = Get-Val { if ($c.SenderAddress.Enabled) { Join-Norm $c.SenderAddress.Address } }
    if ($sa) { $cond += "SenderAddress: $sa" }
    $subj = Get-Val { if ($c.Subject.Enabled) { Join-Norm $c.Subject.Text } }
    if ($subj) { $cond += "Subject contains: $subj" }
    $body = Get-Val { if ($c.Body.Enabled) { Join-Norm $c.Body.Text } }
    if ($body) { $cond += "Body contains: $body" }
    $bs = Get-Val { if ($c.BodyOrSubject.Enabled) { Join-Norm $c.BodyOrSubject.Text } }
    if ($bs) { $cond += "Subject/Body: $bs" }
    $to = Get-Val { if ($c.SentTo.Enabled) { Join-Norm ($c.SentTo.Recipients | ForEach-Object { $_.Address }) } }
    if ($to) { $cond += "Sent to: $to" }
    foreach ($k in 'OnlyToMe','SentToMe','CcMe','ToOrCc','HasAttachment','FromAnyRSSFeed','MeetingInviteOrUpdate') {
        if (Get-Val { $c.$k.Enabled }) { $cond += $k }
    }
    $acct = Get-Val { if ($c.Account.Enabled) { $c.Account.Account.DisplayName } }
    if ($acct) { $cond += "Account: $acct" }

    $a = $r.Actions
    $mv = Get-Val { if ($a.MoveToFolder.Enabled) { $a.MoveToFolder.Folder.FolderPath } }
    if ($mv) { $act += "Move to: $mv" }
    $cp = Get-Val { if ($a.CopyToFolder.Enabled) { $a.CopyToFolder.Folder.FolderPath } }
    if ($cp) { $act += "Copy to: $cp" }
    foreach ($k in 'Delete','DeletePermanently','Stop','MarkAsTask','ClearCategories','DesktopAlert','PlaySound','CC','Forward','ForwardAsAttachment','Redirect','NotifyDelivery','NotifyRead') {
        if (Get-Val { $a.$k.Enabled }) { $act += $k }
    }
    $cat = Get-Val { if ($a.AssignToCategory.Enabled) { Join-Norm $a.AssignToCategory.Categories } }
    if ($cat) { $act += "Category: $cat" }

    return @{ Conditions = ($cond -join ' | '); Actions = ($act -join ' | ') }
}

function Get-Fingerprint {
    param([string]$Name, [string]$Conditions, [string]$Actions)
    return "$Name||$Conditions||$Actions"
}

# Reads every rule in a store.
# Returns @{ Rules = @(...); Collection = <Rules COM object> }
function Read-Rules {
    param($Store)

    # CAREFUL: never obtain the collection through the pipeline (e.g.
    # Get-Val { $Store.GetRules() }). PowerShell unrolls COM collections into an
    # array, and then .Item(n) becomes the array indexer (0-based) instead of the
    # COM one (1-based): everything shifts by one position and the last index
    # throws "Index was outside the bounds of the array". Assign directly.
    $rules = $null
    try { $rules = $Store.GetRules() } catch { return @{ Rules = @(); Collection = $null } }
    if (-not $rules) { return @{ Rules = @(); Collection = $null } }
    $n = 0
    try { $n = [int]$rules.Count } catch { $n = 0 }
    if ($n -lt 1) { return @{ Rules = @(); Collection = $rules } }

    $list = @()
    for ($i = 1; $i -le $n; $i++) {
        $r = $null
        for ($try = 1; $try -le 4 -and -not $r; $try++) {
            try { $r = $rules.Item($i) }
            catch {
                # the COM collection fails intermittently after many reads
                Start-Sleep -Milliseconds (150 * $try)
                try { $rules = $Store.GetRules() } catch {}
            }
        }
        if (-not $r) {
            throw "Could not read rule $i of '$($Store.DisplayName)'. Close and reopen Outlook, then try again."
        }
        $info = Get-RuleInfo $r
        $list += [pscustomobject]@{
            Id         = $i
            Store      = $Store.DisplayName
            Order      = Get-Val { $r.ExecutionOrder }
            Name       = $r.Name
            Enabled    = Get-Val { $r.Enabled }
            Type       = $(if ((Get-Val { $r.RuleType }) -eq 1) { 'Send' } else { 'Receive' })
            Conditions = $info.Conditions
            Actions    = $info.Actions
        }
    }
    return @{ Rules = $list; Collection = $rules }
}
