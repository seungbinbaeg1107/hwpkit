<#
.SYNOPSIS
    Hancom Office COM automation for batch find/replace in .hwp documents.

.DESCRIPTION
    Applies a rule set from a JSON file to a copy of a .hwp document, leaving
    the source untouched. Because the edit runs inside Hancom Office itself,
    every style, table and field in the document survives the rewrite.

    Two kinds of edit are supported:

      rules  - plain find/replace applied across the whole document
      walks  - replace the body of a section, located by its heading

    All Korean text lives in the JSON file, never in this script. Windows
    PowerShell 5.1 reads .ps1 files using the system ANSI code page, so
    non-ASCII literals placed here would be mangled before execution.

.PARAMETER Config
    Path to the JSON configuration file. See examples/rules.example.json.

.PARAMETER Log
    Optional path for a tab separated log of every rule that ran.

.EXAMPLE
    .\hwp_replace.ps1 -Config .\examples\rules.example.json -Log .\run.log
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$Config,

    [string]$Log
)

$ErrorActionPreference = 'Stop'

$cfg = Get-Content -LiteralPath $Config -Raw -Encoding UTF8 | ConvertFrom-Json
$entries = New-Object System.Collections.ArrayList

foreach ($required in 'source', 'target') {
    if (-not $cfg.$required) { throw "Config is missing the '$required' field." }
}
if (-not (Test-Path -LiteralPath $cfg.source)) {
    throw "Source document not found: $($cfg.source)"
}

# Never edit in place. The caller keeps a pristine original.
Copy-Item -LiteralPath $cfg.source -Destination $cfg.target -Force

function Find-Anchor {
    param($Hwp, [string]$Text, [int]$Occurrence = 1)

    $null = $Hwp.HAction.Run('MoveDocBegin')
    $found = $false
    for ($i = 1; $i -le $Occurrence; $i++) {
        $set = $Hwp.HParameterSet.HFindReplace
        $Hwp.HAction.GetDefault('RepeatFind', $set.HSet)
        $set.FindString    = $Text
        $set.Direction     = 0
        $set.FindType      = 1
        $set.IgnoreMessage = 1
        $found = $Hwp.HAction.Execute('RepeatFind', $set.HSet)
        if (-not $found) { return $false }
    }
    return $found
}

function Set-ParagraphText {
    param($Hwp, [int]$Skip, [string]$Text)

    for ($i = 0; $i -lt $Skip; $i++) {
        $null = $Hwp.HAction.Run('MoveNextParaBegin')
    }
    $null = $Hwp.HAction.Run('MoveSelParaEnd')
    $null = $Hwp.HAction.Run('Delete')

    $set = $Hwp.HParameterSet.HInsertText
    $Hwp.HAction.GetDefault('InsertText', $set.HSet)
    $set.Text = $Text
    $null = $Hwp.HAction.Execute('InsertText', $set.HSet)
}

$hwp = New-Object -ComObject HWPFrame.HwpObject
try {
    $null = $hwp.RegisterModule('FilePathCheckDLL', 'FilePathCheckerModule')
    $hwp.SetMessageBoxMode(0x00020000)
    $hwp.XHwpWindows.Item(0).Visible = $false

    if (-not $hwp.Open($cfg.target, 'HWP', 'forceopen:true')) {
        throw "Could not open $($cfg.target)"
    }

    # Rules run unconditionally. Do not pre-check hit counts against
    # GetTextFile output: it normalises en dashes to hyphens, so a rule
    # containing U+2013 looks like a miss and would be skipped.
    foreach ($rule in $cfg.rules) {
        $tag = $rule[0]; $find = $rule[1]; $replace = $rule[2]

        # A replacement that contains its own search text re-matches and
        # appends repeatedly. Rewrite the rule so the search text is consumed.
        if ($find -and $replace.Contains($find)) {
            [void]$entries.Add("SKIPPED`t$tag`treplacement contains search text`t$find")
            continue
        }

        $set = $hwp.HParameterSet.HFindReplace
        $hwp.HAction.GetDefault('AllReplace', $set.HSet)
        $set.FindString    = $find
        $set.ReplaceString = $replace
        $set.Direction     = 2
        $set.FindType      = 1
        $set.IgnoreMessage = 1
        $set.ReplaceMode   = 1
        $result = $hwp.HAction.Execute('AllReplace', $set.HSet)
        [void]$entries.Add("RULE`t$tag`t$result`t$find")
    }

    # Walks replace a whole paragraph. Anchor on a heading, then step down.
    # When the same heading also appears in a table of contents, set
    # "occurrence" to 2 so the body copy is the one that gets edited.
    foreach ($walk in $cfg.walks) {
        $occurrence = if ($walk.occurrence) { [int]$walk.occurrence } else { 1 }
        $skip = if ($walk.skip) { [int]$walk.skip } else { 1 }

        if (-not (Find-Anchor -Hwp $hwp -Text $walk.anchor -Occurrence $occurrence)) {
            [void]$entries.Add("WALK-MISS`t$($walk.anchor)")
            continue
        }
        Set-ParagraphText -Hwp $hwp -Skip $skip -Text $walk.text
        [void]$entries.Add("WALK`t$($walk.anchor)`toccurrence=$occurrence skip=$skip")
    }

    if (-not $hwp.SaveAs($cfg.target, 'HWP', '')) {
        throw "Save failed for $($cfg.target)"
    }
    [void]$entries.Add("SAVED`t$($cfg.target)")
}
finally {
    try { $hwp.Clear(3) } catch { }
    try { $hwp.Quit() } catch { }
    if ($Log) { $entries | Out-File -LiteralPath $Log -Encoding utf8 }
}

Write-Output "Wrote $($cfg.target)"
