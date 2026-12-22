#Requires -RunAsAdministrator
<#
.SYNOPSIS
    Installs OutlookAI v2 (ChatGPT OAuth) for all users on RDS / Terminal Server.

.DESCRIPTION
    Phase 1 v2 install:
      - Hardcoded install path: C:\Program Files\OutlookAI
      - Backs up the existing config.xml to C:\ProgramData\OutlookAI\Backups
      - Keeps an existing v2 config.xml as it is; writes the v2 template on a
        fresh install or over a v1 (Claude-era) file
      - Creates the shared OAuth auth directory at C:\ProgramData\OutlookAI
        with Authenticated Users: Modify (accepted shared-credential risk)
      - Renames any per-user v1 (Claude-era) %APPDATA%\OutlookAI\config.xml
        to a backup; per-user v2 settings are kept

    Run as Administrator.

.PARAMETER SourcePath
    Path to the published OutlookAI files (containing OutlookAI.vsto and the
    Application Files folder). Defaults to C:\OutlookAI.

.EXAMPLE
    .\Install-OutlookAI.ps1
#>

param(
    [string]$SourcePath = "C:\OutlookAI"
)

$ErrorActionPreference = "Stop"
$InstallPath        = "C:\Program Files\OutlookAI"
$ProgramDataPath    = "C:\ProgramData\OutlookAI"
$BackupRoot         = Join-Path $ProgramDataPath "Backups"
$NewVersionPath     = $InstallPath + ".new"
$OldVersionPath     = $InstallPath + ".old"
$ConfigFilePath     = Join-Path $InstallPath "config.xml"
$AuthFilePath       = Join-Path $ProgramDataPath "auth.json"
# Invariant, so backup names are Gregorian whatever calendar the admin uses.
$Timestamp          = (Get-Date).ToString("yyyyMMdd-HHmmss", [System.Globalization.CultureInfo]::InvariantCulture)
$UsersRoot          = "C:\Users"

# Cleans every known OutlookAI registration for one Windows user. Designed
# to be called once per user hive (offline-loaded for non-logged-in users,
# directly under HKEY_USERS\<sid> for logged-on ones). Idempotent.
#
# Why all of these?  VSTO's ClickOnceAddInDeploymentManager throws
# AddInAlreadyInstalledException at Outlook startup if any of the following
# point at an older or differently-located manifest than HKLM does:
#   - HKCU\Software\Microsoft\VSTA\Solutions\<guid>          (ClickOnce subscription)
#   - HKCU\Software\Microsoft\VSTO\SolutionMetadata\<guid>   (SolutionId -> addin metadata)
#   - HKCU\Software\Microsoft\VSTO\SolutionMetadata          (URL -> SolutionId map values)
#   - HKCU\Software\Microsoft\VSTO\Security\Inclusion\<guid> (trust list)
#   - HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall\<guid> (Add/Remove Programs)
#   - HKCU\Software\Microsoft\Office\Outlook\Addins\OutlookAI
#   - HKCU\Software\Microsoft\Office\16.0\Outlook\Addins\OutlookAI
#   - HKCU\Software\Microsoft\Office\Outlook\AddinsData\OutlookAI
#   - HKCU\Software\Microsoft\Office\16.0\Outlook\AddinsData\OutlookAI
#   - %LOCALAPPDATA%\Apps\2.0\...\outl..vsto_*               (ClickOnce app cache)
# Even with `|vstolocal` in HKLM, Outlook prefers any matching HKCU entry,
# and any of the VSTA/VSTO state above can re-trigger the ClickOnce path.
function Clean-StaleOutlookAIRegistrations {
    param(
        [Parameter(Mandatory=$true)] [string] $UserRegistryRoot,
        [string] $ProfilePath,
        [string] $VstoInstaller
    )

    function _RemoveKey($path) {
        if (Test-Path $path) {
            try { Remove-Item -Path $path -Recurse -Force -ErrorAction Stop; return $true } catch { return $false }
        }
        return $false
    }

    # 1) Add/Remove Programs subscription (Uninstall key). Run its own
    #    UninstallString first when VSTOInstaller is available; then drop
    #    the registry entry whether or not the helper succeeded.
    $uninstallRoot = "$UserRegistryRoot\Software\Microsoft\Windows\CurrentVersion\Uninstall"
    if (Test-Path $uninstallRoot) {
        Get-ChildItem -Path $uninstallRoot -ErrorAction SilentlyContinue | ForEach-Object {
            $entry = Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue
            if (-not $entry) { return }
            if ($entry.DisplayName -notlike "*OutlookAI*") { return }

            if ($VstoInstaller -and $entry.UninstallString -and $entry.UninstallString -match 'file:[^\s"]+OutlookAI\.vsto') {
                $manifest = $Matches[0]
                Write-Host ("  Uninstalling ClickOnce subscription: {0}" -f $manifest) -ForegroundColor Gray
                & $VstoInstaller /Uninstall $manifest /s 2>$null | Out-Null
            }
            try { Remove-Item -Path $_.PSPath -Recurse -Force -ErrorAction Stop } catch { }
        }
    }

    # 2) VSTA Solutions subscription (the one VerifySolutionCodebaseIsUnchanged
    #    actually checks). Matched by ProductName/Url containing OutlookAI.
    $vstaRoot = "$UserRegistryRoot\Software\Microsoft\VSTA\Solutions"
    if (Test-Path $vstaRoot) {
        Get-ChildItem -Path $vstaRoot -ErrorAction SilentlyContinue | ForEach-Object {
            $entry = Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue
            if ($entry -and ($entry.ProductName -like "*OutlookAI*" -or $entry.Url -like "*OutlookAI*")) {
                Write-Host ("  Removing VSTA subscription: {0}" -f $entry.Url) -ForegroundColor Gray
                Remove-Item -Path $_.PSPath -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
    }

    # 3) VSTO SolutionMetadata: subkeys (SolutionId -> addin name) and
    #    values directly on the parent (URL -> SolutionId map).
    $metaRoot = "$UserRegistryRoot\Software\Microsoft\VSTO\SolutionMetadata"
    if (Test-Path $metaRoot) {
        Get-ChildItem -Path $metaRoot -ErrorAction SilentlyContinue | ForEach-Object {
            $entry = Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue
            if ($entry -and ($entry.addInName -like "*OutlookAI*" -or $entry.friendlyName -like "*OutlookAI*")) {
                Remove-Item -Path $_.PSPath -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
        $metaKey = Get-Item -Path $metaRoot -ErrorAction SilentlyContinue
        if ($metaKey) {
            foreach ($valName in $metaKey.GetValueNames()) {
                if ($valName -like "*OutlookAI*") {
                    Remove-ItemProperty -Path $metaRoot -Name $valName -Force -ErrorAction SilentlyContinue
                }
            }
        }
    }

    # 4) VSTO Security Inclusion list (trust). Stale entries point at moved
    #    build paths and confuse the manifest resolver.
    $inclusionRoot = "$UserRegistryRoot\Software\Microsoft\VSTO\Security\Inclusion"
    if (Test-Path $inclusionRoot) {
        Get-ChildItem -Path $inclusionRoot -ErrorAction SilentlyContinue | ForEach-Object {
            $entry = Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue
            if ($entry -and $entry.Url -like "*OutlookAI*") {
                Remove-Item -Path $_.PSPath -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
    }

    # 5) HKCU Outlook Addin entries (all known variants).
    foreach ($leaf in @(
        "Software\Microsoft\Office\Outlook\Addins\OutlookAI",
        "Software\Microsoft\Office\16.0\Outlook\Addins\OutlookAI",
        "Software\Microsoft\Office\Outlook\AddinsData\OutlookAI",
        "Software\Microsoft\Office\16.0\Outlook\AddinsData\OutlookAI"
    )) {
        _RemoveKey "$UserRegistryRoot\$leaf" | Out-Null
    }

    # 6) Per-user Outlook cache state. These are harmless if left, but Outlook
    #    occasionally surfaces stale ribbon validation results when an addin
    #    is reinstalled with different ribbon XML.
    $loadTimes = "$UserRegistryRoot\Software\Microsoft\Office\16.0\Outlook\AddInLoadTimes"
    if (Test-Path $loadTimes) {
        Remove-ItemProperty -Path $loadTimes -Name "OutlookAI" -Force -ErrorAction SilentlyContinue
    }
    $uiCache = "$UserRegistryRoot\Software\Microsoft\Office\16.0\Common\CustomUIValidationCache"
    if (Test-Path $uiCache) {
        $uiKey = Get-Item -Path $uiCache -ErrorAction SilentlyContinue
        if ($uiKey) {
            foreach ($valName in $uiKey.GetValueNames()) {
                if ($valName -like "OutlookAI*") {
                    Remove-ItemProperty -Path $uiCache -Name $valName -Force -ErrorAction SilentlyContinue
                }
            }
        }
    }

    # 7) ClickOnce app cache directories under this profile.
    if ($ProfilePath) {
        $appsRoot = Join-Path $ProfilePath "AppData\Local\Apps\2.0"
        if (Test-Path $appsRoot) {
            Get-ChildItem -Path $appsRoot -Recurse -Directory -ErrorAction SilentlyContinue |
                Where-Object { $_.Name -like "outl*.vsto*" -or $_.Name -like "OutlookAI*" } |
                ForEach-Object {
                    try { Remove-Item -Path $_.FullName -Recurse -Force -ErrorAction Stop } catch { }
                }
        }
    }
}

# True for a config.xml written by OutlookAI v1 (Claude era): API keys,
# WhisperModel/TranscribeModel or a Claude model, and nothing only v2 writes.
# A file with both kinds counts as v2, so its settings are kept. MaxTokens
# proves nothing: early v2 installers wrote it too. The per-user file v2's
# Settings saves (AdminPassword, Model, ReasoningEffort, ...) is not v1.
function Test-OutlookAIV1Config {
    param([xml]$Xml)
    if ($null -eq $Xml -or $null -eq $Xml.DocumentElement -or $Xml.DocumentElement.Name -ne "Config") {
        return $false
    }
    $root = $Xml.DocumentElement
    foreach ($name in @("CodexAuthPath", "VoiceModel", "ReasoningEffort", "WriteToolsEnabled",
                        "EnabledWriteTools", "MaxBulkExportRows", "ModelCatalogClientVersion")) {
        if ($null -ne $root.SelectSingleNode($name)) { return $false }
    }
    foreach ($name in @("ApiKey", "OpenAIApiKey", "WhisperModel", "TranscribeModel")) {
        if ($null -ne $root.SelectSingleNode($name)) { return $true }
    }
    $model = $root.SelectSingleNode("Model")
    return ($null -ne $model -and $model.InnerText.Trim().StartsWith("claude", [StringComparison]::OrdinalIgnoreCase))
}

# config.xml bytes parsed the way OutlookAI reads the file: its BOM or
# encoding declaration decides the encoding. Throws if it isn't valid XML.
function Read-OutlookAIConfigXml {
    param([byte[]]$Bytes)
    $doc = New-Object System.Xml.XmlDocument
    $doc.XmlResolver = $null
    $doc.Load((New-Object System.IO.MemoryStream -ArgumentList (,$Bytes)))
    return $doc
}

# The Program Files config.xml to write, or $null to keep the existing file
# exactly as it is. An update keeps the admin's v2 file (Model, VoiceModel,
# MaxBulkExportRows, ModelCatalogClientVersion, ...), only adding a missing
# CodexAuthPath, and leaves a file that isn't valid XML alone. A v1 file gets
# the v2 template with its AdminPassword. With no config.xml, the template
# takes what earlier installers carried over from the newest backup
# (-BackupBytes): the AdminPassword and, from a v2 file, Model and
# ModelCatalogClientVersion. Nothing else comes from Backups, which any
# signed-in user can write to.
function Get-OutlookAIGlobalConfig {
    param(
        [AllowNull()][byte[]]$PreviousBytes,
        [AllowNull()][byte[]]$BackupBytes,
        [string]$AuthPath = "C:\ProgramData\OutlookAI\auth.json"
    )
    $carryFrom = $null
    $carryModel = $false
    if ($null -ne $PreviousBytes -and $PreviousBytes.Length -gt 0) {
        try {
            $previous = Read-OutlookAIConfigXml $PreviousBytes
        } catch {
            # OutlookAI can't read it either and runs on its defaults until
            # the admin fixes it, so there is nothing to gain by replacing it.
            Write-Warning "config.xml is not valid XML ($($_.Exception.Message)); leaving it as it is."
            return $null
        }
        if (-not (Test-OutlookAIV1Config $previous)) {
            if ($null -ne $previous.DocumentElement.SelectSingleNode("CodexAuthPath")) {
                return $null
            }
            $node = $previous.CreateElement("CodexAuthPath")
            $node.InnerText = $AuthPath
            [void]$previous.DocumentElement.AppendChild($node)
            return (Format-OutlookAIConfigXml $previous)
        }
        $carryFrom = $previous
    } elseif ($null -ne $BackupBytes -and $BackupBytes.Length -gt 0) {
        try { $carryFrom = Read-OutlookAIConfigXml $BackupBytes } catch { $carryFrom = $null }
        $carryModel = $null -ne $carryFrom -and -not (Test-OutlookAIV1Config $carryFrom)
    }

    $values = [ordered]@{ AdminPassword = "admin"; CodexAuthPath = $AuthPath }
    if ($null -ne $carryFrom -and $carryFrom.DocumentElement.Name -eq "Config") {
        $root = $carryFrom.DocumentElement
        $node = $root.SelectSingleNode("AdminPassword")
        if ($null -ne $node -and -not [string]::IsNullOrWhiteSpace($node.InnerText)) { $values["AdminPassword"] = $node.InnerText }
        if ($carryModel) {
            # Only in the shapes OutlookAI accepts.
            $node = $root.SelectSingleNode("Model")
            if ($null -ne $node -and $node.InnerText.Trim() -match '^[A-Za-z0-9][A-Za-z0-9._:-]{0,99}$') {
                $values["Model"] = $node.InnerText.Trim()
            }
            $node = $root.SelectSingleNode("ModelCatalogClientVersion")
            if ($null -ne $node -and $node.InnerText.Trim() -match '^(rust-)?v?\d{1,9}\.\d{1,9}\.\d{1,9}([-+][0-9A-Za-z.+-]*)?$') {
                $values["ModelCatalogClientVersion"] = $node.InnerText.Trim()
            }
        }
    }

    # Built as a document so every value is escaped, whatever it contains.
    $doc = New-Object System.Xml.XmlDocument
    $configNode = $doc.AppendChild($doc.CreateElement("Config"))
    foreach ($name in $values.Keys) {
        $node = $doc.CreateElement($name)
        $node.InnerText = $values[$name]
        [void]$configNode.AppendChild($node)
    }
    return (Format-OutlookAIConfigXml $doc)
}

# Puts config.xml back when a run stopped while step 5 was swapping in a new
# one: the new file if it is there and complete, otherwise the file it was
# replacing.
function Restore-OutlookAIConfigFile {
    param([string]$Path)
    if (Test-Path -LiteralPath $Path) { return }
    foreach ($candidate in @(($Path + ".new"), ($Path + ".old"))) {
        if (-not (Test-Path -LiteralPath $candidate)) { continue }
        try {
            [void](Read-OutlookAIConfigXml ([System.IO.File]::ReadAllBytes($candidate)))
        } catch {
            continue
        }
        [System.IO.File]::Move($candidate, $Path)
        Write-Host "  Restored $Path from $candidate" -ForegroundColor Yellow
        return
    }
}

# An XML file's elements that name a shipped file, whatever their namespace.
function Get-OutlookAIManifestEntry {
    param([string]$Manifest)
    $doc = New-Object System.Xml.XmlDocument
    $doc.XmlResolver = $null
    try { $doc.Load($Manifest) } catch { throw "$(Split-Path -Leaf $Manifest) is damaged ($($_.Exception.Message))." }
    $doc.SelectNodes("//*[local-name()='dependentAssembly' and @codebase] | //*[local-name()='file' and @name]") | ForEach-Object {
        $name = $_.GetAttribute("codebase")
        if (-not $name) { $name = $_.GetAttribute("name") }
        [pscustomobject]@{ Name = $name; Size = $_.GetAttribute("size") }
    }
}

# Throws unless every file the release's own manifests list is in $Folder at
# its full size. Returns the folder of the version OutlookAI.vsto points at.
function Assert-OutlookAIPayload {
    param([string]$Folder)
    $application = @(Get-OutlookAIManifestEntry (Join-Path $Folder "OutlookAI.vsto"))[0]
    if ($null -eq $application) { throw "OutlookAI.vsto does not name a version." }
    $manifest = Join-Path $Folder $application.Name
    $versionFolder = Split-Path -Parent $manifest

    $expected = @([pscustomobject]@{ Path = $manifest; Size = $application.Size })
    if (Test-Path -LiteralPath $manifest) {
        $files = @(Get-OutlookAIManifestEntry $manifest)
        if ($files.Count -eq 0) { throw "OutlookAI.dll.manifest lists no files." }
        $expected += $files | ForEach-Object {
            [pscustomobject]@{ Path = (Join-Path $versionFolder ($_.Name + ".deploy")); Size = $_.Size }
        }
    }
    foreach ($file in $expected) {
        $name = Split-Path -Leaf $file.Path
        if (-not (Test-Path -LiteralPath $file.Path)) { throw "$name is missing. The download may be incomplete, or antivirus software removed the file." }
        if ($file.Size -and (Get-Item -LiteralPath $file.Path).Length -ne [long]$file.Size) { throw "$name is damaged (wrong size)." }
    }
    return $versionFolder
}

# Copies the release into $To as it will be installed, and checks the copy.
function Copy-OutlookAIPayload {
    param([string]$From, [string]$To)
    if (Test-Path -LiteralPath $To) { Remove-Item -LiteralPath $To -Recurse -Force }
    New-Item -ItemType Directory -Path $To -Force | Out-Null
    Copy-Item -LiteralPath (Join-Path $From "OutlookAI.vsto") -Destination $To -Force
    Copy-Item -LiteralPath (Join-Path $From "Application Files") -Destination $To -Recurse -Force
    $versionFolder = Assert-OutlookAIPayload $To

    # Mirror .deploy artifacts as plain DLLs at the root (mirrors v1 layout).
    Get-ChildItem -LiteralPath $versionFolder -Filter "*.deploy" | ForEach-Object {
        Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $To ($_.Name -replace '\.deploy$', '')) -Force
    }
    Copy-Item -LiteralPath (Join-Path $versionFolder "OutlookAI.dll.manifest") -Destination $To -Force
}

# One rename. Move-Item copies and deletes file by file when a rename fails
# (a file in use), and that can't be undone.
function Move-OutlookAIItem {
    param([Parameter(ValueFromPipeline=$true)]$Item, [string]$To)
    process {
        $target = Join-Path $To $Item.Name
        if ($Item.PSIsContainer) { [System.IO.Directory]::Move($Item.FullName, $target) }
        else { [System.IO.File]::Move($Item.FullName, $target) }
    }
}

# Puts the version that was set aside back. What already came in from the new
# one goes back to $New first.
function Restore-OutlookAIVersion {
    param([string]$Path, [string]$New, [string]$Old)
    if (-not (Test-Path -LiteralPath $Old)) { return }
    New-Item -ItemType Directory -Path $Path, $New -Force | Out-Null
    # OutlookAI.vsto last: while it is missing, the restore is unfinished.
    Get-ChildItem -LiteralPath $Old -Force | Sort-Object { $_.Name -eq "OutlookAI.vsto" } | ForEach-Object {
        $current = Join-Path $Path $_.Name
        if (Test-Path -LiteralPath $current) { Get-Item -LiteralPath $current -Force | Move-OutlookAIItem -To $New }
        $_ | Move-OutlookAIItem -To $Path
    }
}

# Indented XML text without a declaration, the shape this file always had.
function Format-OutlookAIConfigXml {
    param([xml]$Document)
    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Indent = $true
    $settings.OmitXmlDeclaration = $true
    $text = New-Object System.IO.StringWriter
    $writer = [System.Xml.XmlWriter]::Create($text, $settings)
    try { $Document.Save($writer) } finally { $writer.Close() }
    return $text.ToString()
}

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  OutlookAI v2 Installer (ChatGPT OAuth)" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

# --- Admin check ---------------------------------------------------------
$isAdmin = ([Security.Principal.WindowsPrincipal] [Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
    [Security.Principal.WindowsBuiltInRole]::Administrator
)
if (-not $isAdmin) {
    Write-Host "ERROR: This script must be run as Administrator!" -ForegroundColor Red
    exit 1
}

if (!(Test-Path $SourcePath)) {
    Write-Host "ERROR: Source path not found: $SourcePath" -ForegroundColor Red
    exit 1
}

$vstoFile    = Join-Path $SourcePath "OutlookAI.vsto"
$appFilesDir = Join-Path $SourcePath "Application Files"

if (!(Test-Path $vstoFile)) {
    Write-Host "ERROR: OutlookAI.vsto not found in $SourcePath" -ForegroundColor Red
    exit 1
}
if (!(Test-Path $appFilesDir)) {
    Write-Host "ERROR: 'Application Files' folder not found in $SourcePath" -ForegroundColor Red
    exit 1
}

Write-Host "Source : $SourcePath"     -ForegroundColor Gray
Write-Host "Target : $InstallPath"    -ForegroundColor Gray
Write-Host "Auth   : $ProgramDataPath" -ForegroundColor Gray
Write-Host ""

# --- Stage and check the new version -------------------------------------
# Before Outlook is stopped or anything is removed, so a damaged download or
# a full disk leaves the current version installed and working.
Write-Host "Checking the new version..." -ForegroundColor Yellow
if (-not (Test-Path -LiteralPath (Join-Path $InstallPath "OutlookAI.vsto"))) {
    # An earlier run was interrupted between steps 2 and 3.
    try {
        Restore-OutlookAIVersion -Path $InstallPath -New $NewVersionPath -Old $OldVersionPath
    } catch {
        Write-Host "ERROR: An earlier install was interrupted, and the version it set aside in $OldVersionPath can't be put back yet: $($_.Exception.Message)" -ForegroundColor Red
        Write-Host "Close Outlook for every user, then run the installer again." -ForegroundColor Red
        exit 1
    }
}
try {
    Copy-OutlookAIPayload -From $SourcePath -To $NewVersionPath
} catch {
    Write-Host "ERROR: This release can't be installed: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Nothing has been changed. Download the release again, then run the installer again." -ForegroundColor Red
    Remove-Item -LiteralPath $NewVersionPath -Recurse -Force -ErrorAction SilentlyContinue
    exit 1
}
Write-Host "  Done." -ForegroundColor Green

# --- 0. Clean up any stale OutlookAI registrations ----------------------
# A previous OutlookAI install (Visual Studio publish, ClickOnce setup.exe,
# F5/debug deploy, or v1 installer) may have left behind:
#   - HKCU Outlook add-in entry pointing at a stale build path
#   - HKCU\...\Uninstall ClickOnce subscription pointing at an old manifest
#   - %LOCALAPPDATA%\Apps\2.0 cached ClickOnce manifest
# Even with |vstolocal in our HKLM entry, Outlook prefers HKCU and the
# ClickOnce runtime throws AddInAlreadyInstalledException when the cached
# subscription's manifest URL no longer matches the current install path.
#
# This block cleans up every Windows user profile we can see on this
# machine, not just the admin running the installer. ClickOnce state is
# per-user, so cleaning only the admin profile leaves other users broken.
Write-Host "[0/10] Removing stale OutlookAI registrations for all users..." -ForegroundColor Yellow

# Stop Outlook so the cache files aren't locked.
Get-Process OUTLOOK -ErrorAction SilentlyContinue | ForEach-Object {
    Write-Host "  Stopping running Outlook process..." -ForegroundColor Gray
    try { $_ | Stop-Process -Force -ErrorAction Stop } catch { }
}

$vstoInstallerCandidates = @(
    "C:\Program Files\Common Files\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe",
    "C:\Program Files (x86)\Common Files\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe"
)
$vstoInstaller = $vstoInstallerCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1

# Iterate every loadable user hive. Load offline hives, clean, unload.
$userProfiles = Get-ChildItem -Path $UsersRoot -Directory -ErrorAction SilentlyContinue |
    Where-Object { $_.Name -notin @("Public", "Default", "Default User", "All Users") }

foreach ($profile in $userProfiles) {
    $ntuser = Join-Path $profile.FullName "NTUSER.DAT"
    if (!(Test-Path $ntuser)) { continue }

    $hiveName = "OutlookAICleanup_" + $profile.Name
    $loaded = $false
    try {
        # Try to load the offline hive. Fails if the user is logged in (their
        # hive is already mounted under HKEY_USERS\<sid>); in that case we
        # walk HKEY_USERS directly below. Also fails for locked hives.
        $prevEAP = $ErrorActionPreference
        $ErrorActionPreference = 'Continue'
        & reg.exe load "HKU\$hiveName" "$ntuser" 2>$null | Out-Null
        $ErrorActionPreference = $prevEAP
        if ($LASTEXITCODE -eq 0) { $loaded = $true }
    } catch {
        # Swallow: locked hives, access denied, etc. are expected for
        # currently-logged-in users and service accounts.
    }

    if ($loaded) {
        $userRoot = "Registry::HKEY_USERS\$hiveName"
        try {
            Clean-StaleOutlookAIRegistrations -UserRegistryRoot $userRoot -ProfilePath $profile.FullName -VstoInstaller $vstoInstaller
        } catch {
            Write-Host ("  Skipped offline-hive cleanup for {0}: {1}" -f $profile.Name, $_.Exception.Message) -ForegroundColor DarkGray
        } finally {
            $prevEAP = $ErrorActionPreference
            $ErrorActionPreference = 'Continue'
            & reg.exe unload "HKU\$hiveName" 2>$null | Out-Null
            $ErrorActionPreference = $prevEAP
        }
    }
}

# Also clean every currently-loaded HKEY_USERS hive (the admin running this
# script and any other logged-on session). Each iteration is wrapped so a
# single access-denied SID (service accounts we can't read) doesn't kill
# the whole cleanup pass.
Get-ChildItem "Registry::HKEY_USERS" -ErrorAction SilentlyContinue | Where-Object {
    $_.PSChildName -match '^S-1-5-21-' -and $_.PSChildName -notmatch '_Classes$'
} | ForEach-Object {
    $sid = $_.PSChildName
    $userRoot = "Registry::HKEY_USERS\$sid"
    try {
        $profilePath = (Get-ItemProperty -Path "HKLM:\Software\Microsoft\Windows NT\CurrentVersion\ProfileList\$sid" -ErrorAction SilentlyContinue).ProfileImagePath
        Clean-StaleOutlookAIRegistrations -UserRegistryRoot $userRoot -ProfilePath $profilePath -VstoInstaller $vstoInstaller
    } catch {
        Write-Host ("  Skipped live-hive cleanup for {0}: {1}" -f $sid, $_.Exception.Message) -ForegroundColor DarkGray
    }
}

Write-Host "  Done." -ForegroundColor Green

# --- 1. External config backup BEFORE we touch the install dir -----------
Write-Host "[1/10] Backing up any existing config..." -ForegroundColor Yellow
if (!(Test-Path $BackupRoot)) {
    New-Item -ItemType Directory -Path $BackupRoot -Force | Out-Null
}
Restore-OutlookAIConfigFile $ConfigFilePath
$backupTarget = $null
$previousConfigBytes = $null
if (Test-Path $ConfigFilePath) {
    # Read before anything is copied or removed, so a failure stops the
    # install with nothing changed. Step 5 works from these bytes, not from
    # the copy in Backups, which any signed-in user can write to.
    try {
        $previousConfigBytes = [System.IO.File]::ReadAllBytes($ConfigFilePath)
    } catch {
        Write-Host "ERROR: Could not read $ConfigFilePath ($($_.Exception.Message)). Nothing has been changed; run the installer again." -ForegroundColor Red
        exit 1
    }
    $backupTarget = Join-Path $BackupRoot ("config.xml.v1.backup." + $Timestamp)
    Copy-Item -Path $ConfigFilePath -Destination $backupTarget -Force
    Write-Host "  Backed up to $backupTarget" -ForegroundColor Gray
} else {
    Write-Host "  No existing config.xml to back up." -ForegroundColor Gray
}
Write-Host "  Done." -ForegroundColor Green

# --- 2. Set the current version aside ------------------------------------
# config.xml stays in place (step 5 changes it only when needed), so an
# install that stops partway leaves the admin's settings where they were
# and running the installer again keeps them. OutlookAI.vsto goes first and
# comes in last: a folder without it holds an unfinished swap.
Write-Host "[2/10] Setting the current version aside..." -ForegroundColor Yellow
if (Test-Path -LiteralPath $OldVersionPath) { Remove-Item -LiteralPath $OldVersionPath -Recurse -Force }
New-Item -Path $InstallPath, $OldVersionPath -ItemType Directory -Force | Out-Null
try {
    Get-ChildItem -LiteralPath $InstallPath -Force |
        Where-Object { $_.Name -ne "config.xml" } |
        Sort-Object { $_.Name -ne "OutlookAI.vsto" } |
        Move-OutlookAIItem -To $OldVersionPath
} catch {
    $problem = $_.Exception.Message
    Restore-OutlookAIVersion -Path $InstallPath -New $NewVersionPath -Old $OldVersionPath
    throw "The current version is in use and stays installed. Close Outlook for every user, then run the installer again. ($problem)"
}
Write-Host "  Done." -ForegroundColor Green

# --- 3. Move the new version in ------------------------------------------
Write-Host "[3/10] Moving the new version in..." -ForegroundColor Yellow
try {
    Get-ChildItem -LiteralPath $NewVersionPath -Force |
        Sort-Object { $_.Name -eq "OutlookAI.vsto" } |
        Move-OutlookAIItem -To $InstallPath
    [void](Assert-OutlookAIPayload $InstallPath)
} catch {
    $problem = $_.Exception.Message
    # OutlookAI.vsto leaves first here too: without it the next run knows the
    # previous version still has to come back.
    try {
        Get-ChildItem -LiteralPath $InstallPath -Force |
            Where-Object { $_.Name -ne "config.xml" } |
            Sort-Object { $_.Name -ne "OutlookAI.vsto" } |
            Move-OutlookAIItem -To $NewVersionPath
        Restore-OutlookAIVersion -Path $InstallPath -New $NewVersionPath -Old $OldVersionPath
    } catch {
        throw "The new version could not be put in place ($problem), and the previous one can't come back yet ($($_.Exception.Message)). Close Outlook for every user, then run the installer again: it puts the previous version back first."
    }
    throw "The new version could not be put in place, so the previous one is back. Run the installer again. ($problem)"
}
Write-Host "  Done." -ForegroundColor Green

# --- 4. Unblock files ----------------------------------------------------
Write-Host "[4/10] Unblocking files..." -ForegroundColor Yellow
Get-ChildItem -Path $InstallPath -Recurse | Unblock-File -ErrorAction SilentlyContinue
Write-Host "  Done." -ForegroundColor Green

# --- 5. Write v2 config --------------------------------------------------
Write-Host "[5/10] Writing v2 config.xml..." -ForegroundColor Yellow

# An update keeps the admin's config.xml as it is; a fresh install or a v1
# (Claude-era) file gets the v2 template. See Get-OutlookAIGlobalConfig.
$latestBackup = $null
$latestBackupBytes = $null
if ($null -eq $previousConfigBytes) {
    # No config.xml (fresh install, or a reinstall after an uninstall): the
    # newest backup supplies what earlier installers carried over. Newest by
    # write time (a backup keeps config.xml's), not by name: names from
    # before v2.2.1 may use the admin's non-Gregorian calendar.
    $latestBackup = Get-ChildItem -Path $BackupRoot -Filter "config.xml.v1.backup.*" -File -ErrorAction SilentlyContinue |
        Sort-Object LastWriteTime, Name -Descending | Select-Object -First 1
    if ($latestBackup) {
        try {
            $latestBackupBytes = [System.IO.File]::ReadAllBytes($latestBackup.FullName)
            Write-Host "  Carrying over settings from $($latestBackup.Name)." -ForegroundColor Gray
        } catch {
            Write-Host "  Could not read $($latestBackup.Name); using the defaults." -ForegroundColor Yellow
        }
    }
}

try {
    $v2Config = Get-OutlookAIGlobalConfig -PreviousBytes $previousConfigBytes -BackupBytes $latestBackupBytes -AuthPath $AuthFilePath
} catch {
    if ($null -ne $previousConfigBytes) {
        Write-Host "  Could not check config.xml ($($_.Exception.Message)); leaving it as it is." -ForegroundColor Yellow
        $v2Config = $null
    } else {
        Write-Host "  Could not carry over settings from $($latestBackup.Name) ($($_.Exception.Message)); using the defaults." -ForegroundColor Yellow
        $v2Config = Get-OutlookAIGlobalConfig -PreviousBytes $null -BackupBytes $null -AuthPath $AuthFilePath
    }
}

if ($null -eq $v2Config) {
    Write-Host "  Kept the existing $ConfigFilePath" -ForegroundColor Gray
} else {
    # Written beside config.xml and checked first, then swapped in whole, so
    # a failed or interrupted write never leaves a truncated config.xml. The
    # replaced file is kept as config.xml.old until the swap is done, and
    # Restore-OutlookAIConfigFile recovers from a swap that stops halfway.
    $newConfigPath = $ConfigFilePath + ".new"
    [System.IO.File]::WriteAllText($newConfigPath, $v2Config, (New-Object System.Text.UTF8Encoding $true))
    [void](Read-OutlookAIConfigXml ([System.IO.File]::ReadAllBytes($newConfigPath)))
    if (Test-Path -LiteralPath $ConfigFilePath) {
        try {
            [System.IO.File]::Replace($newConfigPath, $ConfigFilePath, $ConfigFilePath + ".old")
            Remove-Item -LiteralPath ($ConfigFilePath + ".old") -Force -ErrorAction SilentlyContinue
            Write-Host "  Wrote $ConfigFilePath" -ForegroundColor Gray
        } catch {
            # For example a read-only config.xml. OutlookAI works with the old
            # file too (CodexAuthPath defaults to the same path), so the
            # install carries on.
            Restore-OutlookAIConfigFile $ConfigFilePath
            Remove-Item -LiteralPath $newConfigPath -Force -ErrorAction SilentlyContinue
            Write-Host "  Could not update $ConfigFilePath ($($_.Exception.Message)); left it in place." -ForegroundColor Yellow
        }
    } else {
        [System.IO.File]::Move($newConfigPath, $ConfigFilePath)
        Write-Host "  Wrote $ConfigFilePath" -ForegroundColor Gray
    }
}
Write-Host "  Done." -ForegroundColor Green

# --- 6. Provision shared OAuth auth folder + ACL -------------------------
Write-Host "[6/10] Provisioning shared OAuth auth folder..." -ForegroundColor Yellow
if (!(Test-Path $ProgramDataPath)) {
    New-Item -ItemType Directory -Path $ProgramDataPath -Force | Out-Null
}

# Shared per-server OAuth: any signed-in user on this server can read/write
# auth.json. This is the accepted Phase 1 trade-off; if trust changes,
# rotate the credential via Settings -> Sign Out + Sign In. The same folder
# holds config.xml, where Settings saves for every user.
# By SID (S-1-5-11 = Authenticated Users): the name differs on non-English Windows.
& icacls.exe $ProgramDataPath /grant "*S-1-5-11:(OI)(CI)M" /T | Out-Null
if ($LASTEXITCODE -eq 0) {
    Write-Host "  Granted Authenticated Users: Modify on $ProgramDataPath" -ForegroundColor Gray
} else {
    Write-Host "  WARNING: could not grant Authenticated Users Modify on $ProgramDataPath (icacls exit $LASTEXITCODE). Sign-in and Settings will fail for users who can't write there." -ForegroundColor Yellow
}
Write-Host "  Done." -ForegroundColor Green

# --- 7. Per-user v1 AppData cleanup --------------------------------------
# Only v1 (Claude-era) files are retired. Per-user files that Settings saved
# before v2.2.2 are kept: OutlookAI still reads them for anything the
# server-wide C:\ProgramData\OutlookAI\config.xml doesn't set.
Write-Host "[7/10] Renaming per-user v1 AppData configs..." -ForegroundColor Yellow
$userProfiles = Get-ChildItem -Path $UsersRoot -Directory -ErrorAction SilentlyContinue |
    Where-Object { $_.Name -notin @("Public", "Default", "Default User", "All Users") }
$renamed = 0
foreach ($profile in $userProfiles) {
    $userConfig = Join-Path $profile.FullName "AppData\Roaming\OutlookAI\config.xml"
    if (Test-Path $userConfig) {
        try {
            $xml = Read-OutlookAIConfigXml ([System.IO.File]::ReadAllBytes($userConfig))
            if (Test-OutlookAIV1Config $xml) {
                $renamed++
                $renamedTarget = "$userConfig.v1.backup.$Timestamp"
                Move-Item -Path $userConfig -Destination $renamedTarget -Force
                Write-Host "  Renamed $userConfig -> $renamedTarget" -ForegroundColor Gray
            }
        } catch {
            Write-Host "  Skipped unreadable per-user config: $userConfig" -ForegroundColor Yellow
        }
    }
}
Write-Host ("  Done ({0} per-user v1 configs renamed)." -f $renamed) -ForegroundColor Green

# --- 8. Microsoft Edge WebView2 Runtime --------------------------------------
# Phase 2 chat surface uses WebView2 (Evergreen). On most modern Windows the
# runtime ships with the OS / is auto-installed by Edge, but on stripped-down
# server images it can be missing. Detect first; only run the bootstrapper
# (vendored alongside the installer as MicrosoftEdgeWebView2Setup.exe) if
# we don't see a version registered. If the bootstrapper isn't shipped with
# this install, the add-in's Chat tab falls back to a friendly "install
# WebView2 runtime" panel - the rest of the add-in (Actions tab, voice,
# Variants tab) keeps working.
Write-Host "[8/10] Ensuring Microsoft Edge WebView2 Runtime present..." -ForegroundColor Yellow
$wv2KeyA = "HKLM:\SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
$wv2KeyB = "HKLM:\SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
$wv2Installed = $false
foreach ($k in @($wv2KeyA, $wv2KeyB)) {
    if (Test-Path $k) {
        $pv = (Get-ItemProperty $k -ErrorAction SilentlyContinue).pv
        if (-not [string]::IsNullOrWhiteSpace($pv)) {
            $wv2Installed = $true
            Write-Host "  WebView2 Runtime detected (version $pv)." -ForegroundColor Gray
            break
        }
    }
}
if (-not $wv2Installed) {
    $bootstrap = Join-Path $SourcePath "MicrosoftEdgeWebView2Setup.exe"
    if (Test-Path $bootstrap) {
        Write-Host "  Installing WebView2 Runtime (silent)..." -ForegroundColor Gray
        try {
            Start-Process -FilePath $bootstrap -ArgumentList "/silent","/install" -Wait
            Write-Host "  WebView2 Runtime installed." -ForegroundColor Gray
        } catch {
            Write-Host "  WARN: WebView2 bootstrapper failed: $_" -ForegroundColor Yellow
            Write-Host "  Chat tab will show the runtime-missing fallback panel." -ForegroundColor Yellow
        }
    } else {
        Write-Host "  WARN: MicrosoftEdgeWebView2Setup.exe missing in $SourcePath." -ForegroundColor Yellow
        Write-Host "  Chat tab will show the runtime-missing fallback panel until WebView2 is installed manually." -ForegroundColor Yellow
        Write-Host "  Download: https://go.microsoft.com/fwlink/p/?LinkId=2124703" -ForegroundColor Yellow
    }
}
Write-Host "  Done." -ForegroundColor Green

# --- 9. VSTO trust + Inclusion List + add-in registration ----------------
Write-Host "[9/10] Configuring VSTO trust & registering add-in..." -ForegroundColor Yellow

$trustPath   = "HKLM:\SOFTWARE\Microsoft\.NETFramework\Security\TrustManager\PromptingLevel"
$trustPath32 = "HKLM:\SOFTWARE\WOW6432Node\Microsoft\.NETFramework\Security\TrustManager\PromptingLevel"
foreach ($path in @($trustPath, $trustPath32)) {
    if (!(Test-Path $path)) { New-Item -Path $path -Force | Out-Null }
    Set-ItemProperty -Path $path -Name "MyComputer"    -Value "Enabled"
    Set-ItemProperty -Path $path -Name "LocalIntranet" -Value "Enabled"
}

$inclusionPath   = "HKLM:\SOFTWARE\Microsoft\VSTO\Security\Inclusion"
$inclusionPath32 = "HKLM:\SOFTWARE\WOW6432Node\Microsoft\VSTO\Security\Inclusion"
foreach ($base in @($inclusionPath, $inclusionPath32)) {
    if (!(Test-Path $base)) { New-Item -Path $base -Force | Out-Null }
    $guid    = [System.Guid]::NewGuid().ToString("B")
    $entry   = Join-Path $base $guid
    New-Item -Path $entry -Force | Out-Null
    Set-ItemProperty -Path $entry -Name "Url"       -Value "file:///C:/Program Files/OutlookAI/OutlookAI.vsto"
    Set-ItemProperty -Path $entry -Name "PublicKey" -Value ""
}

$manifestPath  = "file:///C:/Program Files/OutlookAI/OutlookAI.vsto|vstolocal"
$addinPath     = "HKLM:\SOFTWARE\Microsoft\Office\Outlook\Addins\OutlookAI"
$addinPath32   = "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\Outlook\Addins\OutlookAI"
foreach ($path in @($addinPath, $addinPath32)) {
    if (Test-Path $path) { Remove-Item -Path $path -Force }
    New-Item -Path $path -Force | Out-Null
    Set-ItemProperty -Path $path -Name "Description"  -Value "AI Writing Assistant for Outlook"
    Set-ItemProperty -Path $path -Name "FriendlyName" -Value "OutlookAI"
    Set-ItemProperty -Path $path -Name "LoadBehavior" -Value 3 -Type DWord
    Set-ItemProperty -Path $path -Name "Manifest"     -Value $manifestPath
}

# Prevent Outlook's resiliency detector from auto-disabling OutlookAI
# when a single long operation (e.g. outlook_count_messages on a
# 200-folder mailbox, or a long-running search) takes too much UI-thread
# time. Outlook normally watches add-in event handlers and ribbon click
# response times, and if cumulative latency crosses a threshold it pops
# the "this add-in is slow" prompt + can move the add-in to disabled.
# Setting a DWORD value with the add-in's name under
# Outlook\Resiliency\DoNotDisableAddinList = 1 tells Outlook this add-in
# is sanctioned and must remain enabled regardless of measured slowness.
# Reference:
#   https://learn.microsoft.com/en-us/visualstudio/vsto/how-to-prevent-the-disabling-of-an-office-solution
$resiliencyPath = "HKLM:\SOFTWARE\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList"
try {
    if (!(Test-Path $resiliencyPath)) {
        New-Item -Path $resiliencyPath -Force | Out-Null
    }
    Set-ItemProperty -Path $resiliencyPath -Name "OutlookAI" -Value 1 -Type DWord
    Write-Host "  Registered OutlookAI in DoNotDisableAddinList (auto-disable protected)." -ForegroundColor Gray
} catch {
    Write-Host ("  Could not set DoNotDisableAddinList: {0}" -f $_.Exception.Message) -ForegroundColor DarkYellow
}

Write-Host "  Done." -ForegroundColor Green

# --- 10. Default user profile auto-load ----------------------------------
Write-Host "[10/10] Configuring auto-load for new user profiles..." -ForegroundColor Yellow
$defaultUserPath = "C:\Users\Default\NTUSER.DAT"
$tempKey         = "HKU\DefaultUser"
try {
    reg load $tempKey $defaultUserPath 2>$null
    $defaultAddinPath = "Registry::$tempKey\Software\Microsoft\Office\16.0\Outlook\Addins\OutlookAI"
    if (!(Test-Path $defaultAddinPath)) {
        New-Item -Path $defaultAddinPath -Force | Out-Null
    }
    Set-ItemProperty -Path $defaultAddinPath -Name "LoadBehavior" -Value 3 -Type DWord
    reg unload $tempKey 2>$null
    Write-Host "  Configured default user profile." -ForegroundColor Gray
} catch {
    Write-Host "  Note: could not modify default user profile (may need reboot)." -ForegroundColor Gray
}
Write-Host "  Done." -ForegroundColor Green

# --- 11. Record the installed version ------------------------------------
# Last: the in-app updater takes a matching version.json as proof that the
# whole install succeeded.
# v2.1+ release packages ship a version.json alongside Install-OutlookAI.ps1.
# Copy it into the install dir so the in-app updater knows what is installed.
$stagedVersionJson = Join-Path $SourcePath "version.json"
if (Test-Path $stagedVersionJson) {
    $installedVersionJson = Join-Path $InstallPath "version.json"
    Copy-Item -LiteralPath $stagedVersionJson -Destination $installedVersionJson -Force
    Write-Host "  Wrote $installedVersionJson" -ForegroundColor Gray
} else {
    # Backwards-compatible: older deploy ZIPs do not have version.json. The
    # in-app updater shows "Current: (dev build)" in this case and still
    # allows updates.
    Write-Host "  (no version.json in source path; skipping)" -ForegroundColor Gray
}
Remove-Item -LiteralPath $OldVersionPath, $NewVersionPath -Recurse -Force -ErrorAction SilentlyContinue

Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  Installation Complete!" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "ChatGPT OAuth shared on this server:" -ForegroundColor Yellow
Write-Host "  $AuthFilePath" -ForegroundColor Yellow
Write-Host "  Any signed-in user can read/write this file." -ForegroundColor Yellow
Write-Host "  Only deploy to RDS servers where every interactive user is" -ForegroundColor Yellow
Write-Host "  trusted with the OpenAI / ChatGPT account that signs in." -ForegroundColor Yellow
Write-Host "  To rotate: have an admin open Outlook, click Settings, Sign Out," -ForegroundColor Yellow
Write-Host "  then Sign In again. See Deploy\\README.txt." -ForegroundColor Yellow
Write-Host ""
Write-Host "Users will see 'AI Assistant' on the compose-window ribbon." -ForegroundColor White
Write-Host "First action prompts for ChatGPT sign-in via the local browser." -ForegroundColor White
Write-Host ""
Write-Host "If add-in doesn't auto-load for existing users:" -ForegroundColor Yellow
Write-Host "  - Have user run Enable-OutlookAI-User.ps1, OR"             -ForegroundColor Gray
Write-Host "  - Push it via logon script / GPO."                          -ForegroundColor Gray
Write-Host ""
