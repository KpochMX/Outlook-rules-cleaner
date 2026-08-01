<#
    STEP 2 - Applies the plan produced by rules-editor.html to your LIVE rules.

    Usage:
      .\2-apply.ps1              -> DRY RUN: shows what it would do, changes nothing
      .\2-apply.ps1 -Apply       -> actually performs the changes

    BEFORE using -Apply, export a backup from Outlook:
      Home > Rules > Manage Rules & Alerts > Options > Export Rules

    Matching is done by FINGERPRINT (name + conditions + actions), NOT by index:
    indexes shift when rules are deleted and Outlook reorders them on sync.
    If you marked k copies of a rule that exists n times, k are deleted and n-k stay.

    Renames run before deletions, because renaming leaves indexes untouched while
    deleting shifts them. Renaming is reversible: rename it back.
#>
param(
    [string]$Plan,
    [switch]$Apply,
    # By default the LAST copy of a rule is never deleted. Only turn this on if you
    # want to remove obsolete rules entirely, not just prune duplicates.
    [switch]$DeleteWholeGroup
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '_common.ps1')

if (-not $Plan) {
    # Looked up next to the scripts FIRST, so the whole thing stays portable: copy
    # the folder anywhere, drop the plan in it and it runs. Downloads is still
    # searched because that is where browsers save by default.
    #
    # Browsers never overwrite a download either: a second "cleanup-plan.json" is
    # saved as "cleanup-plan(1).json". Opening "cleanup-plan.json" blindly would
    # therefore read the OLDEST plan. The most recent one across both folders wins.
    $searched = @($PSScriptRoot, (Get-DownloadsFolder)) | Where-Object { $_ } | Select-Object -Unique
    $found = @()
    foreach ($dir in $searched) {
        if (-not (Test-Path $dir)) { continue }
        $found += @(Get-ChildItem -LiteralPath $dir -Filter 'cleanup-plan*.json' -File -ErrorAction SilentlyContinue)
    }
    $found = @($found | Sort-Object LastWriteTime -Descending)

    if (-not $found.Count) {
        throw ("No cleanup-plan*.json found in:`n  " + ($searched -join "`n  ") +
               "`n`nDownload one from rules-editor.html and drop it next to these scripts," +
               "`nor pass its path with -Plan.")
    }
    $Plan = $found[0].FullName
    if ($found.Count -gt 1) {
        Write-Host "Found $($found.Count) plans. Using the most recent one:" -ForegroundColor Yellow
        $found | ForEach-Object {
            $mark = if ($_.FullName -eq $Plan) { '  ->' } else { '    ' }
            Write-Host ("{0} {1}  ({2})  [{3}]" -f $mark, $_.Name, $_.LastWriteTime, $_.DirectoryName) -ForegroundColor DarkYellow
        }
        Write-Host "  Delete the old ones to avoid confusion." -ForegroundColor DarkYellow
        Write-Host ""
    }
}
if (-not (Test-Path $Plan)) {
    throw "Plan not found: $Plan`nDownload it from rules-editor.html, or pass a path with -Plan."
}

# A plan older than the last export was almost certainly built from a stale
# browser tab still holding rules that no longer exist.
$exportCsv = Join-Path $PSScriptRoot 'current-rules.csv'
if (Test-Path $exportCsv) {
    if ((Get-Item $Plan).LastWriteTime -lt (Get-Item $exportCsv).LastWriteTime) {
        Write-Host "WARNING: this plan is OLDER than your last export." -ForegroundColor Red
        Write-Host "  It was probably made from a browser tab you did not reload." -ForegroundColor Red
        Write-Host "  Reload rules-editor.html, mark again, and download a fresh plan." -ForegroundColor Red
        Write-Host ""
    }
}
$items = @(Get-Content $Plan -Raw -Encoding UTF8 | ConvertFrom-Json)
if (-not $items.Count) { throw "The plan is empty." }

$toDelete  = @($items | Where-Object Action -eq 'delete')
$toDisable = @($items | Where-Object Action -eq 'disable')
# Renaming is independent from the action: a rule can be renamed and still kept.
# It is dropped for deletions, and a blank or unchanged name is not a rename.
$toRename  = @($items | Where-Object {
    $_.Action -ne 'delete' -and $_.NewName -and
    "$($_.NewName)".Trim() -and "$($_.NewName)".Trim() -ne $_.Name
})
Write-Host "Plan: $($toDelete.Count) to delete, $($toDisable.Count) to disable, $($toRename.Count) to rename." -ForegroundColor Cyan
Write-Host "Source: $Plan" -ForegroundColor DarkGray
if (-not $Apply) {
    Write-Host "*** DRY RUN - nothing will be modified. Use -Apply to execute. ***`n" -ForegroundColor Yellow
}

$ol = New-Object -ComObject Outlook.Application
$ns = $ol.GetNamespace("MAPI")

# Only the stores mentioned by the plan are loaded. A plan can span several
# mailboxes, so looking at the default store alone is not enough.
$storeNames = @($items | ForEach-Object { $_.Store } | Where-Object { $_ } | Sort-Object -Unique)
if (-not $storeNames.Count) { $storeNames = @($ns.DefaultStore.DisplayName) }

$ctx = @{}
foreach ($name in $storeNames) {
    $store = @($ns.Stores) | Where-Object { $_.DisplayName -eq $name } | Select-Object -First 1
    if (-not $store) {
        Write-Host "  ! Store '$name' not found. Its rules are skipped." -ForegroundColor Yellow
        continue
    }
    $res = Read-Rules $store
    $byFp = @{}
    foreach ($v in $res.Rules) {
        $h = Get-Fingerprint $v.Name $v.Conditions $v.Actions
        if (-not $byFp.ContainsKey($h)) { $byFp[$h] = @() }
        $byFp[$h] += $v
    }
    $ctx[$name] = @{ Store = $store; Collection = $res.Collection; ByFp = $byFp; Total = $res.Rules.Count }
    Write-Host "Live rules in '$name': $($res.Rules.Count)"
}
Write-Host ""
if (-not $ctx.Count) { throw "None of the plan's stores exist in this Outlook profile." }

$okDel = 0; $okDis = 0; $okRen = 0; $plannedTotal = 0

foreach ($name in $ctx.Keys) {
    $c     = $ctx[$name]
    $rules = $c.Collection
    $byFp  = $c.ByFp
    # index -> new name, so the delete pass can revalidate against what a rule is
    # called AFTER any rename, not what it was called when the snapshot was taken
    $renamed = @{}

    # --- DISABLE ---
    $dis = @($toDisable | Where-Object { $_.Store -eq $name })
    foreach ($g in ($dis | Group-Object { Get-Fingerprint $_.Name $_.Conditions $_.Actions })) {
        $k = $g.Count
        $cand = @($byFp[$g.Name])
        if ($cand.Count -lt $k) {
            Write-Host "  ! Asked to disable $k of '$($g.Group[0].Name)' but only $($cand.Count) exist. Skipped." -ForegroundColor Yellow
            continue
        }
        foreach ($t in ($cand | Select-Object -First $k)) {
            Write-Host "  disable [idx $($t.Id)] $($t.Name)" -ForegroundColor DarkYellow
            if ($Apply) { $rules.Item($t.Id).Enabled = $false; $okDis++ }
        }
    }

    # --- RENAME ---
    # Done before deleting because renaming does not move indexes and deleting does.
    $ren = @($toRename | Where-Object { $_.Store -eq $name })
    foreach ($g in ($ren | Group-Object { Get-Fingerprint $_.Name $_.Conditions $_.Actions })) {
        $wanted = @($g.Group)
        $cand   = @($byFp[$g.Name])
        if ($cand.Count -lt $wanted.Count) {
            Write-Host "  ! Asked to rename $($wanted.Count) copies of '$($wanted[0].Name)' but only $($cand.Count) exist. Skipped." -ForegroundColor Yellow
            continue
        }
        # identical copies, so pairing them in order is arbitrary but correct
        for ($i = 0; $i -lt $wanted.Count; $i++) {
            $t   = $cand[$i]
            $new = "$($wanted[$i].NewName)".Trim()
            Write-Host ("  RENAME [idx {0}] '{1}' -> '{2}'" -f $t.Id, $t.Name, $new) -ForegroundColor Blue
            if ($Apply) {
                $rules.Item($t.Id).Name = $new
                $renamed[$t.Id] = $new
                $okRen++
            }
        }
    }

    # --- DELETE ---
    $del = @($toDelete | Where-Object { $_.Store -eq $name })
    $targets = @()
    foreach ($g in ($del | Group-Object { Get-Fingerprint $_.Name $_.Conditions $_.Actions })) {
        $k = $g.Count
        $rn = $g.Group[0].Name
        $cand = @($byFp[$g.Name])

        if ($cand.Count -eq 0) {
            Write-Host "  ! No longer exists (stale export?): '$rn'. Skipped." -ForegroundColor Yellow
            continue
        }
        if ($cand.Count -lt $k) {
            Write-Host "  ! Asked to delete $k copies of '$rn' but only $($cand.Count) exist. Group skipped." -ForegroundColor Yellow
            continue
        }
        if ($cand.Count -eq $k -and -not $DeleteWholeGroup) {
            Write-Host "  ! '$rn': this would delete all $k copies, leaving none. SKIPPED." -ForegroundColor Yellow
            Write-Host "    (to remove the rule entirely use -DeleteWholeGroup)" -ForegroundColor DarkYellow
            continue
        }

        # delete the k highest indexes; the first ones survive
        $targets += ($cand | Sort-Object Id -Descending | Select-Object -First $k)
        Write-Host ("  '{0}': {1} live copies, deleting {2}, {3} left" -f `
            $rn, $cand.Count, $k, ($cand.Count - $k)) -ForegroundColor Cyan
    }

    # Highest index first: deleting one shifts every index above it.
    foreach ($t in ($targets | Sort-Object Id -Descending)) {
        $actual = $null
        try { $actual = $rules.Item($t.Id).Name } catch {}
        $expected = if ($renamed.ContainsKey($t.Id)) { $renamed[$t.Id] } else { $t.Name }
        if ($actual -ne $expected) {
            Write-Host "  ! ABORTED at idx $($t.Id): expected '$expected', found '$actual'" -ForegroundColor Red
            continue
        }
        Write-Host "  DELETE [idx $($t.Id)] $($t.Name)" -ForegroundColor Red
        if ($Apply) { $rules.Remove($t.Id); $okDel++ }
    }
    $plannedTotal += $targets.Count

    if ($Apply) { $rules.Save() }
}

Write-Host ""
if ($Apply) {
    Write-Host "Saved. Deleted: $okDel | Disabled: $okDis | Renamed: $okRen" -ForegroundColor Green
    Write-Host "Run 1-export.ps1 again to refresh the editor." -ForegroundColor Green
} else {
    $before = ($ctx.Values | Measure-Object Total -Sum).Sum
    Write-Host "Dry run finished. Nothing was modified." -ForegroundColor Yellow
    Write-Host "Rules: $before -> would leave $($before - $plannedTotal)" -ForegroundColor Yellow
}
