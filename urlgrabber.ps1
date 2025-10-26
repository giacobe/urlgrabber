<#
.SYNOPSIS
  Export all URL shortcuts in a folder to a single CSV.

.DESCRIPTION
  Reads .url (Internet Shortcut) files and .lnk files (only those whose
  target looks like an http/https URL). Outputs a CSV with filename,
  path, type, URL, description/comment, icon info, and timestamps.
  Also includes the raw file contents for .url files (helpful for auditing).

.PARAMETER Folder
  Folder to scan (non-recursive). Defaults to current directory.

.PARAMETER OutCsv
  Output CSV path. Defaults to '.\shortcuts.csv'.

.PARAMETER Recurse
  If supplied, search subfolders recursively.

.EXAMPLE
  .\Export-UrlShortcuts.ps1 -Folder "C:\Users\me\Desktop\Shortcuts" -OutCsv ".\shortcuts.csv"

.EXAMPLE
  .\Export-UrlShortcuts.ps1 -Recurse
#>

[CmdletBinding()]
param(
  [Parameter(Position=0)]
  [string]$Folder = ".",
  [Parameter(Position=1)]
  [string]$OutCsv = ".\shortcuts.csv",
  [switch]$Recurse
)

function Parse-InternetShortcut {
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )
    $result = [ordered]@{
        URL         = $null
        Description = $null   # sometimes 'Description' or 'Comment'
        IconFile    = $null
        IconIndex   = $null
        RawContent  = $null
    }

    try {
        $raw = Get-Content -LiteralPath $Path -Raw -ErrorAction Stop
        $result.RawContent = $raw
        $inSection = $false
        foreach ($line in ($raw -split "(`r`n|`n|`r)")) {
            if ($line -match '^\s*\[(?<sec>[^\]]+)\]\s*$') {
                $inSection = ($matches.sec -ieq 'InternetShortcut')
                continue
            }
            if (-not $inSection) { continue }

            if ($line -match '^\s*([^=;#]+?)\s*=\s*(.*)\s*$') {
                $key = $matches[1].Trim()
                $val = $matches[2]

                switch -Regex ($key) {
                    '^URL$'          { $result.URL = $val }
                    '^(Description|Comment)$' { $result.Description = $val }
                    '^IconFile$'     { $result.IconFile = $val }
                    '^IconIndex$'    { $result.IconIndex = $val }
                }
            }
        }
    } catch {
        Write-Warning "Failed to read .url file: $Path - $($_.Exception.Message)"
    }
    [pscustomobject]$result
}

# Prepare search options
$gciParams = @{
    LiteralPath = (Resolve-Path -LiteralPath $Folder).Path
    File        = $true
    ErrorAction = 'Stop'
}
if ($Recurse) { $gciParams.Recurse = $true }

$items = @()
try {
    $files = Get-ChildItem @gciParams | Where-Object { $_.Extension -in '.url', '.lnk' }
} catch {
    Write-Error "Could not enumerate files in '$Folder' : $($_.Exception.Message)"
    exit 1
}

# COM object for .lnk parsing (created lazily)
$wsh = $null

foreach ($f in $files) {
    $common = [ordered]@{
        Name          = $f.BaseName
        FileName      = $f.Name
        FilePath      = $f.FullName
        Type          = $f.Extension.ToLowerInvariant().TrimStart('.')
        URL           = $null
        Description   = $null
        IconFile      = $null
        IconIndex     = $null
        DateCreated   = $f.CreationTime
        LastWriteTime = $f.LastWriteTime
        RawContent    = $null
    }

    if ($f.Extension -ieq '.url') {
        $info = Parse-InternetShortcut -Path $f.FullName
        $common.URL         = $info.URL
        $common.Description = $info.Description
        $common.IconFile    = $info.IconFile
        $common.IconIndex   = $info.IconIndex
        $common.RawContent  = $info.RawContent
        $items += [pscustomobject]$common
        continue
    }

    if ($f.Extension -ieq '.lnk') {
        try {
            if (-not $wsh) { $wsh = New-Object -ComObject WScript.Shell }
            $sc = $wsh.CreateShortcut($f.FullName)

            # A .lnk that points to a URL might have the URL in TargetPath or Arguments.
            $candidateTargets = @(
                $sc.TargetPath,
                $sc.Arguments
            ) | Where-Object { $_ -and $_.Trim() -ne '' }

            $url = $candidateTargets | Where-Object { $_ -match '^(https?://|ftp://)' } | Select-Object -First 1

            # Some browser-created shortcuts store the URL in the Description
            if (-not $url -and ($sc.Description -match '^(https?://|ftp://)')) {
                $url = $sc.Description
            }

            $common.URL         = $url
            $common.Description = $sc.Description
            $common.IconFile    = $sc.IconLocation  # may include ",index"
            if ($common.IconFile -match '^(.*?),(.*)$') {
                $common.IconIndex = $matches[2]
                $common.IconFile  = $matches[1]
            }
            # No simple raw content for .lnk; it's a binary shell link. Leave RawContent null.

            # Only include .lnk entries that clearly reference a web URL
            if ($common.URL) {
                $items += [pscustomobject]$common
            }
        } catch {
            Write-Warning "Failed to parse .lnk file: $($f.FullName) - $($_.Exception.Message)"
        }
    }
}

# Write CSV
try {
    if (-not $items) {
        Write-Warning "No URL shortcuts found in '$Folder'."
    }
    $items | Export-Csv -NoTypeInformation -Encoding UTF8 -Path $OutCsv
    Write-Host "Wrote $($items.Count) record(s) to '$OutCsv'."
} catch {
    Write-Error "Failed to write CSV '$OutCsv' : $($_.Exception.Message)"
    exit 1
}
