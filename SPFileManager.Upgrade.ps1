[CmdletBinding()]
param(
    [switch]$CheckOnly
)

$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.Windows.Forms

$script:AppRoot = $PSScriptRoot
$script:ManifestPath = Join-Path $script:AppRoot "SPFileManager.Manifest.json"
$script:SettingsPath = Join-Path $script:AppRoot "UserSettings.json"
$script:TempRoot = Join-Path ([System.IO.Path]::GetTempPath()) "SPFileManager"
$script:DebugLogPath = Join-Path $script:TempRoot "SPFileManager_debug.txt"
# Disk debug log is off by default. Flip to $true to capture the appendable log.
$script:DebugLogEnabled = $false

function Ensure-Directory {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) {
        New-Item -ItemType Directory -Path $Path -Force | Out-Null
    }
}

function Write-DebugLog {
    param(
        [string]$Message,
        [string]$Level = "INFO"
    )

    if (-not $script:DebugLogEnabled) { return }

    Ensure-Directory -Path (Split-Path -Path $script:DebugLogPath -Parent)
    Add-Content -Path $script:DebugLogPath -Value ("[{0}] [{1}] {2}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $Level.ToUpperInvariant(), $Message)
}

function Assert-ManifestShape {
    param(
        $Manifest,
        [string]$Label
    )

    foreach ($requiredProperty in @("appName", "version", "repoOwner", "repoName", "branch", "files")) {
        if (-not ($Manifest.PSObject.Properties.Name -contains $requiredProperty)) {
            throw "{0} is missing '{1}'." -f $Label, $requiredProperty
        }
    }

    if ([string]::IsNullOrWhiteSpace([string]$Manifest.version)) {
        throw "{0} 'version' field is empty." -f $Label
    }

    $files = @($Manifest.files)
    if ($files.Count -lt 1) {
        throw "{0} 'files' array is empty." -f $Label
    }

    foreach ($coreFile in @("SPFileManager.Manifest.json", "SPFileManager.ps1", "Launch.bat", "SPFileManager.Upgrade.ps1")) {
        if ($files -notcontains $coreFile) {
            throw "{0} 'files' array is missing required entry '{1}'." -f $Label, $coreFile
        }
    }

    if ($files -contains "UserSettings.json") {
        throw "{0} 'files' array must not include 'UserSettings.json' (preserved across upgrades)." -f $Label
    }
}

function Load-Manifest {
    $raw = Get-Content -LiteralPath $script:ManifestPath -Raw -ErrorAction Stop
    $manifest = $raw | ConvertFrom-Json -ErrorAction Stop
    Assert-ManifestShape -Manifest $manifest -Label "Local manifest"
    return $manifest
}

function Compare-VersionStrings {
    param(
        [string]$LeftVersion,
        [string]$RightVersion
    )

    try {
        return ([version]$LeftVersion).CompareTo([version]$RightVersion)
    } catch {
        return [string]::Compare($LeftVersion, $RightVersion, [System.StringComparison]::OrdinalIgnoreCase)
    }
}

function Get-GitHubRawBaseUrl {
    param($Manifest)
    return "https://raw.githubusercontent.com/{0}/{1}/{2}" -f $Manifest.repoOwner, $Manifest.repoName, $Manifest.branch
}

function Get-RemoteJson {
    param([string]$Url)
    $response = Invoke-WebRequest -Uri $Url -UseBasicParsing -ErrorAction Stop
    return $response.Content | ConvertFrom-Json -ErrorAction Stop
}

function Get-FriendlyUpgradeErrorMessage {
    param([string]$ErrorText)

    if ([string]::IsNullOrWhiteSpace($ErrorText)) {
        return "Upgrade failed."
    }

    if ($ErrorText -match "(?i)was empty|empty response|zero bytes") {
        return "A downloaded file was empty. This is usually transient; retry the upgrade, or check network/proxy."
    }

    if ($ErrorText -match "(404|Not Found)") {
        return "Update source is not available yet. Publish the GitHub repo or verify the manifest repo/branch."
    }

    if ($ErrorText -match "(?i)name resolution|could not resolve|no such host") {
        return "Upgrade failed: the update host could not be reached. Check network connectivity."
    }

    if ($ErrorText -match "(?i)ssl|tls|secure channel|trust relationship") {
        return "Upgrade failed during TLS negotiation. If you're behind a TLS-inspecting proxy, that may be the cause."
    }

    if ($ErrorText -match "(?i)401|403|unauthori[sz]ed|forbidden") {
        return "Upgrade source returned an auth error. Check the repo/branch metadata in SPFileManager.Manifest.json."
    }

    return "Upgrade failed: $ErrorText"
}

function Restore-Backups {
    param(
        [string]$BackupRoot,
        [string[]]$Files
    )

    foreach ($file in $Files) {
        $backupFile = Join-Path $BackupRoot $file
        if (Test-Path -LiteralPath $backupFile) {
            try {
                Copy-Item -LiteralPath $backupFile -Destination (Join-Path $script:AppRoot $file) -Force -ErrorAction Stop
            } catch {
                Write-DebugLog -Message ("Rollback restore failed for '{0}': {1}" -f $file, $_.Exception.Message) -Level "ERROR"
            }
        }
    }
}

$backupRoot = $null
$stagingRoot = $null
$filesToUpdate = @()
$replacedFiles = New-Object "System.Collections.Generic.List[string]"

try {
    Ensure-Directory -Path $script:TempRoot
    $localManifest = Load-Manifest
    $baseUrl = Get-GitHubRawBaseUrl -Manifest $localManifest
    $remoteManifestUrl = "{0}/SPFileManager.Manifest.json" -f $baseUrl
    $remoteManifest = Get-RemoteJson -Url $remoteManifestUrl
    Assert-ManifestShape -Manifest $remoteManifest -Label "Remote manifest"
    $remoteBaseUrl = Get-GitHubRawBaseUrl -Manifest $remoteManifest

    if ((Compare-VersionStrings -LeftVersion $remoteManifest.version -RightVersion $localManifest.version) -le 0) {
        if (-not $CheckOnly) {
            [System.Windows.Forms.MessageBox]::Show(
                "You are already running the latest version.",
                "No Updates",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Information
            ) | Out-Null
        }
        exit 0
    }

    if ($CheckOnly) {
        [System.Windows.Forms.MessageBox]::Show(
            ("Update available: {0} -> {1}" -f $localManifest.version, $remoteManifest.version),
            "Update Available",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        ) | Out-Null
        exit 0
    }

    $confirm = [System.Windows.Forms.MessageBox]::Show(
        ("Update available: {0} -> {1}`r`n`r`nInstall now?" -f $localManifest.version, $remoteManifest.version),
        "SharePoint File Manager Upgrade",
        [System.Windows.Forms.MessageBoxButtons]::YesNo,
        [System.Windows.Forms.MessageBoxIcon]::Question
    )

    if ($confirm -ne [System.Windows.Forms.DialogResult]::Yes) {
        exit 0
    }

    $timestamp = Get-Date -Format "yyyyMMdd-HHmmss"
    $backupRoot = Join-Path $script:AppRoot ("backup\{0}" -f $timestamp)
    $stagingRoot = Join-Path $script:TempRoot ("upgrade-{0}" -f $timestamp)
    Ensure-Directory -Path $backupRoot
    Ensure-Directory -Path $stagingRoot

    $filesToUpdate = @($remoteManifest.files | Where-Object { $_ -ne "UserSettings.json" })
    Write-DebugLog -Message ("Updater staging {0} files." -f $filesToUpdate.Count)

    foreach ($file in $filesToUpdate) {
        $sourceUrl = "{0}/{1}" -f $remoteBaseUrl, $file
        $stageFile = Join-Path $stagingRoot $file
        $stageParent = Split-Path -Path $stageFile -Parent
        Ensure-Directory -Path $stageParent

        if (Test-Path -LiteralPath (Join-Path $script:AppRoot $file)) {
            $backupFile = Join-Path $backupRoot $file
            Ensure-Directory -Path (Split-Path -Path $backupFile -Parent)
            Copy-Item -LiteralPath (Join-Path $script:AppRoot $file) -Destination $backupFile -Force
        }

        Invoke-WebRequest -Uri $sourceUrl -OutFile $stageFile -UseBasicParsing -ErrorAction Stop

        if ((Get-Item -LiteralPath $stageFile).Length -le 0) {
            throw "Downloaded file '$file' was empty."
        }
    }

    $orderedFiles = @("Launch.bat", "SPFileManager.Manifest.json", "SPFileManager.ps1")
    $orderedFiles += @($filesToUpdate | Where-Object { $_ -notin @("Launch.bat", "SPFileManager.Manifest.json", "SPFileManager.ps1", "SPFileManager.Upgrade.ps1") })
    $orderedFiles += "SPFileManager.Upgrade.ps1"

    foreach ($file in $orderedFiles) {
        if ($filesToUpdate -contains $file) {
            Copy-Item -LiteralPath (Join-Path $stagingRoot $file) -Destination (Join-Path $script:AppRoot $file) -Force
            $replacedFiles.Add($file)
            Write-DebugLog -Message ("Updated '{0}'." -f $file)
        }
    }

    [System.Windows.Forms.MessageBox]::Show(
        "Upgrade complete. Restart the app to use the new version.",
        "Upgrade Complete",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information
    ) | Out-Null
} catch {
    Write-DebugLog -Message ("Upgrade failed: {0}" -f $_.Exception.Message) -Level "ERROR"
    if ($backupRoot -and (Test-Path -LiteralPath $backupRoot)) {
        Restore-Backups -BackupRoot $backupRoot -Files @($replacedFiles)

        foreach ($file in $replacedFiles) {
            $backupFile = Join-Path $backupRoot $file
            $installedFile = Join-Path $script:AppRoot $file
            if (-not (Test-Path -LiteralPath $backupFile) -and (Test-Path -LiteralPath $installedFile)) {
                try {
                    Remove-Item -LiteralPath $installedFile -Force -ErrorAction Stop
                } catch {
                    Write-DebugLog -Message ("Rollback remove failed for '{0}': {1}" -f $installedFile, $_.Exception.Message) -Level "ERROR"
                }
            }
        }
    }

    [System.Windows.Forms.MessageBox]::Show(
        (Get-FriendlyUpgradeErrorMessage -ErrorText $_.Exception.Message),
        "Upgrade Failed",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    ) | Out-Null
    exit 1
}
