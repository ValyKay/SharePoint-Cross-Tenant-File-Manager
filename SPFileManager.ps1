[CmdletBinding()]
param()

$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

[System.Windows.Forms.Application]::EnableVisualStyles()

$script:AppRoot = $PSScriptRoot
$script:ManifestPath = Join-Path $script:AppRoot "SPFileManager.Manifest.json"
$script:SettingsPath = Join-Path $script:AppRoot "UserSettings.json"
$script:UpgradeScriptPath = Join-Path $script:AppRoot "SPFileManager.Upgrade.ps1"
$script:ReportsPath = Join-Path $script:AppRoot "Reports"
$script:TempRoot = Join-Path ([System.IO.Path]::GetTempPath()) "SPFileManager"
$script:TempSessionsPath = Join-Path $script:TempRoot "Sessions"
$script:DebugLogPath = Join-Path $script:TempRoot "SPFileManager_debug.txt"
# Disk debug log is off by default (avoids leaving a trail under %TEMP%).
# Flip to $true to capture the appendable log at $script:DebugLogPath.
# Console mirroring is unaffected — Launch.bat's console always shows events in real time.
$script:DebugLogEnabled = $false
$script:RequiredPnPVersion = "1.12.0"
$script:Manifest = $null
$script:Settings = $null
$script:Form = $null
$script:Controls = @{}
$script:PaneContexts = @{}
$script:CopyInProgress = $false
$script:LaunchUpdateCheckTimer = $null
$script:CopyTask = $null
$script:UpdateCheckTask = $null
$script:InstanceMutex = $null
$script:OwnsInstanceMutex = $false
$script:ActivePaneId = "Left"
$env:PNPPOWERSHELL_UPDATECHECK = "false"

function Ensure-Directory {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        New-Item -ItemType Directory -Path $Path -Force | Out-Null
    }
}

function Write-DebugLog {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,
        [string]$Level = "INFO"
    )

    $line = "[{0}] [{1}] {2}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $Level.ToUpperInvariant(), $Message

    if ($script:DebugLogEnabled) {
        Ensure-Directory -Path (Split-Path -Path $script:DebugLogPath -Parent)
        Add-Content -Path $script:DebugLogPath -Value $line
    }

    try {
        if ($Level.ToUpperInvariant() -eq "ERROR") {
            [Console]::Error.WriteLine($line)
        } else {
            [Console]::WriteLine($line)
        }
    } catch {
    }
}

function Invoke-SafeDispose {
    param(
        $Target,
        [string]$Label
    )

    if (-not $Target) { return }

    try {
        $Target.Dispose()
    } catch {
        Write-DebugLog -Message ("Dispose failed for {0}: {1}" -f $Label, $_.Exception.Message) -Level "WARN"
    }
}

function Set-GlobalStatus {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,
        [string]$Level = "INFO",
        [switch]$Log
    )

    if ($script:Controls.ContainsKey("StatusLabel") -and $script:Controls.StatusLabel) {
        $script:Controls.StatusLabel.Text = "Status: $Message"
        switch ($Level.ToUpperInvariant()) {
            "ERROR" { $script:Controls.StatusLabel.ForeColor = [System.Drawing.Color]::Firebrick }
            "WARN" { $script:Controls.StatusLabel.ForeColor = [System.Drawing.Color]::DarkGoldenrod }
            default { $script:Controls.StatusLabel.ForeColor = [System.Drawing.Color]::DimGray }
        }
    }

    if ($Log) {
        Write-DebugLog -Message $Message -Level $Level
    }
}

function Get-DefaultSettingsObject {
    return [ordered]@{
        settingsVersion = 1
        checkForUpdatesOnLaunch = $true
        window = [ordered]@{
            left = $null
            top = $null
            width = 1460
            height = 920
            state = "Normal"
        }
    }
}

function Save-JsonFile {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,
        [Parameter(Mandatory = $true)]
        $Data
    )

    $json = $Data | ConvertTo-Json -Depth 8
    [System.IO.File]::WriteAllText($Path, $json, [System.Text.Encoding]::UTF8)
}

function Load-UserSettings {
    $settings = Get-DefaultSettingsObject

    if (-not (Test-Path -LiteralPath $script:SettingsPath)) {
        Save-JsonFile -Path $script:SettingsPath -Data $settings
        return $settings
    }

    try {
        $raw = Get-Content -LiteralPath $script:SettingsPath -Raw -ErrorAction Stop
        $parsed = $raw | ConvertFrom-Json -ErrorAction Stop

        if ($parsed.PSObject.Properties.Name -contains "checkForUpdatesOnLaunch") {
            $value = $parsed.checkForUpdatesOnLaunch
            if ($value -is [bool]) {
                $settings.checkForUpdatesOnLaunch = $value
            } elseif ($value -is [string]) {
                $parsedBool = $false
                if ([bool]::TryParse($value, [ref]$parsedBool)) {
                    $settings.checkForUpdatesOnLaunch = $parsedBool
                } else {
                    Write-DebugLog -Message ("Ignoring invalid checkForUpdatesOnLaunch value '{0}'." -f $value) -Level "WARN"
                }
            }
        }

        if ($parsed.PSObject.Properties.Name -contains "window" -and $parsed.window) {
            foreach ($intField in @("left", "top", "width", "height")) {
                if ($parsed.window.PSObject.Properties.Name -contains $intField) {
                    $rawValue = $parsed.window.$intField
                    if ($null -eq $rawValue) { continue }
                    $parsedInt = 0
                    if ([int]::TryParse([string]$rawValue, [ref]$parsedInt)) {
                        $settings.window[$intField] = $parsedInt
                    } else {
                        Write-DebugLog -Message ("Ignoring invalid window.{0} value '{1}'." -f $intField, $rawValue) -Level "WARN"
                    }
                }
            }

            if ($null -ne $settings.window.width -and $settings.window.width -lt 1200) { $settings.window.width = 1460 }
            if ($null -ne $settings.window.height -and $settings.window.height -lt 720) { $settings.window.height = 920 }

            $screen = [System.Windows.Forms.SystemInformation]::VirtualScreen
            if ($null -ne $settings.window.left) {
                if ($settings.window.left -lt ($screen.Left - 200) -or $settings.window.left -gt ($screen.Right - 200)) {
                    Write-DebugLog -Message ("Window left={0} is outside virtual screen bounds; resetting." -f $settings.window.left) -Level "WARN"
                    $settings.window.left = $null
                }
            }
            if ($null -ne $settings.window.top) {
                if ($settings.window.top -lt ($screen.Top - 200) -or $settings.window.top -gt ($screen.Bottom - 200)) {
                    Write-DebugLog -Message ("Window top={0} is outside virtual screen bounds; resetting." -f $settings.window.top) -Level "WARN"
                    $settings.window.top = $null
                }
            }

            if ($parsed.window.PSObject.Properties.Name -contains "state") {
                $state = [string]$parsed.window.state
                if ($state -in @("Normal", "Maximized")) {
                    $settings.window.state = $state
                } elseif ($state -eq "Minimized") {
                    $settings.window.state = "Normal"
                } else {
                    Write-DebugLog -Message ("Ignoring invalid window.state value '{0}'." -f $state) -Level "WARN"
                }
            }
        }
    } catch {
        Write-DebugLog -Message ("User settings were invalid. Recreating defaults. {0}" -f $_.Exception.Message) -Level "WARN"
        Save-JsonFile -Path $script:SettingsPath -Data $settings
    }

    return $settings
}

function Save-WindowSettings {
    if (-not $script:Settings -or -not $script:Form) {
        return
    }

    $bounds = if ($script:Form.WindowState -eq [System.Windows.Forms.FormWindowState]::Normal) {
        $script:Form.Bounds
    } else {
        $script:Form.RestoreBounds
    }

    $script:Settings.window.left = $bounds.Left
    $script:Settings.window.top = $bounds.Top
    $script:Settings.window.width = $bounds.Width
    $script:Settings.window.height = $bounds.Height
    $script:Settings.window.state = $script:Form.WindowState.ToString()

    Save-JsonFile -Path $script:SettingsPath -Data $script:Settings
}

function Load-Manifest {
    if (-not (Test-Path -LiteralPath $script:ManifestPath)) {
        throw "Manifest file not found at $($script:ManifestPath)"
    }

    $raw = Get-Content -LiteralPath $script:ManifestPath -Raw -ErrorAction Stop
    $manifest = $raw | ConvertFrom-Json -ErrorAction Stop

    foreach ($requiredProperty in @("appName", "version", "repoOwner", "repoName", "branch", "files")) {
        if (-not ($manifest.PSObject.Properties.Name -contains $requiredProperty)) {
            throw "Manifest is missing '$requiredProperty'."
        }
    }

    if ([string]::IsNullOrWhiteSpace([string]$manifest.version)) {
        throw "Manifest 'version' field is empty."
    }

    $manifestFiles = @($manifest.files)
    if ($manifestFiles.Count -lt 1) {
        throw "Manifest 'files' array is empty."
    }

    foreach ($coreFile in @("SPFileManager.Manifest.json", "SPFileManager.ps1", "Launch.bat", "SPFileManager.Upgrade.ps1")) {
        if ($manifestFiles -notcontains $coreFile) {
            throw "Manifest 'files' array is missing required entry '$coreFile'."
        }
    }

    if ($manifestFiles -contains "UserSettings.json") {
        throw "Manifest 'files' array must not include 'UserSettings.json' (preserved across upgrades)."
    }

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
    param(
        [Parameter(Mandatory = $true)]
        $Manifest
    )

    return "https://raw.githubusercontent.com/{0}/{1}/{2}" -f $Manifest.repoOwner, $Manifest.repoName, $Manifest.branch
}

function Get-FriendlyUpdateCheckMessage {
    param(
        [string]$ErrorText
    )

    if ([string]::IsNullOrWhiteSpace($ErrorText)) {
        return "Update check failed."
    }

    if ($ErrorText -match "(404|Not Found)") {
        return "Update source is not available yet. Publish the GitHub repo or verify the manifest repo/branch."
    }

    return "Update check failed: $ErrorText"
}

function Get-RefreshFailureHint {
    param(
        [string]$ErrorText
    )

    if ([string]::IsNullOrWhiteSpace($ErrorText)) {
        return ""
    }

    if ($ErrorText -match "(?i)unauthori[sz]ed|401|token") {
        return "Authentication may have expired. Try Disconnect then Connect."
    }

    if ($ErrorText -match "(?i)throttle|429") {
        return "SharePoint is throttling requests. Wait a minute and retry."
    }

    if ($ErrorText -match "(?i)not found|does not exist|404") {
        return "The folder may have been moved or deleted. Navigate Up and refresh."
    }

    if ($ErrorText -match "(?i)name resolution|could not resolve|network|timeout") {
        return "Check network connectivity."
    }

    return ""
}

function Get-ConnectFailureHint {
    param(
        [string]$ErrorText
    )

    if ([string]::IsNullOrWhiteSpace($ErrorText)) { return "" }

    if ($ErrorText -match "(?i)user (was )?cancel|operation (was )?cancel|closed (the )?browser|window was closed") {
        return "Sign-in was cancelled before completion."
    }

    if ($ErrorText -match "(?i)401|unauthori[sz]ed|access denied|forbidden|AADSTS") {
        return "The account could not access this site. Verify you are signed in to the correct tenant and have at least read access."
    }

    if ($ErrorText -match "(?i)name resolution|could not resolve|no such host|HostNotFound|server was not found|connectfailure") {
        return "The site URL could not be reached. Verify the URL and check network connectivity."
    }

    if ($ErrorText -match "(?i)404|not found") {
        return "The site was not found. Verify the URL and that the site still exists."
    }

    return ""
}

function Get-PnPInstallFailureHint {
    param(
        [string]$ErrorText
    )

    if ([string]::IsNullOrWhiteSpace($ErrorText)) { return "" }

    if ($ErrorText -match "(?i)PSGallery.*not trusted|untrusted repository") {
        return "Run 'Set-PSRepository -Name PSGallery -InstallationPolicy Trusted' in PowerShell first, then retry."
    }

    if ($ErrorText -match "(?i)administrator|access.*denied|unauthori[sz]ed") {
        return "If elevating fails, install manually with 'Install-Module PnP.PowerShell -RequiredVersion 1.12.0 -Scope CurrentUser'."
    }

    if ($ErrorText -match "(?i)TLS|SSL|secure channel|could not create SSL") {
        return "Enable TLS 1.2 for PowerShell: [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; then retry."
    }

    if ($ErrorText -match "(?i)conflict|another version|module.*already.*loaded") {
        return "Close all PowerShell sessions and relaunch via Launch.bat, or remove conflicting module versions with Uninstall-Module."
    }

    return ""
}

function Ensure-RequiredPnPModule {
    $requiredVersion = [version]$script:RequiredPnPVersion
    $module = Get-Module -ListAvailable -Name PnP.PowerShell |
        Where-Object { $_.Version -eq $requiredVersion } |
        Select-Object -First 1

    if (-not $module) {
        $prompt = "PnP.PowerShell $($script:RequiredPnPVersion) is required.`r`n`r`nInstall it now for the current user?"
        $choice = [System.Windows.Forms.MessageBox]::Show(
            $prompt,
            "SharePoint Module Required",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Question
        )

        if ($choice -ne [System.Windows.Forms.DialogResult]::Yes) {
            throw "PnP.PowerShell $($script:RequiredPnPVersion) is required."
        }

        Write-DebugLog -Message ("Installing PnP.PowerShell {0} for CurrentUser." -f $script:RequiredPnPVersion)
        try {
            Install-Module PnP.PowerShell -RequiredVersion $script:RequiredPnPVersion -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
        } catch {
            $hint = Get-PnPInstallFailureHint -ErrorText $_.Exception.Message
            $suffix = if ($hint) { "`r`n`r`n$hint" } else { "" }
            throw ("Install-Module PnP.PowerShell {0} failed: {1}{2}" -f $script:RequiredPnPVersion, $_.Exception.Message, $suffix)
        }

        $module = Get-Module -ListAvailable -Name PnP.PowerShell |
            Where-Object { $_.Version -eq $requiredVersion } |
            Select-Object -First 1

        if (-not $module) {
            throw "PnP.PowerShell $($script:RequiredPnPVersion) could not be found after install."
        }
    }

    try {
        Import-Module PnP.PowerShell -RequiredVersion $script:RequiredPnPVersion -Force -ErrorAction Stop
    } catch {
        $hint = Get-PnPInstallFailureHint -ErrorText $_.Exception.Message
        $suffix = if ($hint) { "`r`n`r`n$hint" } else { "" }
        throw ("Import-Module PnP.PowerShell {0} failed: {1}{2}" -f $script:RequiredPnPVersion, $_.Exception.Message, $suffix)
    }
    Write-DebugLog -Message ("Imported PnP.PowerShell {0}." -f $script:RequiredPnPVersion)
}

function Cleanup-StaleTempSessions {
    Ensure-Directory -Path $script:TempSessionsPath

    Get-ChildItem -LiteralPath $script:TempSessionsPath -Directory -ErrorAction SilentlyContinue | ForEach-Object {
        try {
            Remove-Item -LiteralPath $_.FullName -Recurse -Force -ErrorAction Stop
            Write-DebugLog -Message ("Removed stale temp session '{0}'." -f $_.FullName)
        } catch {
            Write-DebugLog -Message ("Could not remove stale temp session '{0}': {1}" -f $_.FullName, $_.Exception.Message) -Level "WARN"
        }
    }
}

function Enter-SingleInstanceScope {
    $mutexName = "Local\SharePointCrossTenantFileManager"
    $mutex = New-Object System.Threading.Mutex($false, $mutexName)

    try {
        $acquired = $mutex.WaitOne(0, $false)
    } catch [System.Threading.AbandonedMutexException] {
        Write-DebugLog -Message "Acquired instance mutex after abandonment (previous run likely crashed)." -Level "WARN"
        $acquired = $true
    }

    if (-not $acquired) {
        $mutex.Dispose()
        return $false
    }

    $script:InstanceMutex = $mutex
    $script:OwnsInstanceMutex = $true
    return $true
}

function Exit-SingleInstanceScope {
    if ($script:OwnsInstanceMutex -and $script:InstanceMutex) {
        try {
            $script:InstanceMutex.ReleaseMutex()
        } catch {
        }
    }

    if ($script:InstanceMutex) {
        $script:InstanceMutex.Dispose()
    }

    $script:InstanceMutex = $null
    $script:OwnsInstanceMutex = $false
}

function Normalize-ServerRelativeUrl {
    param([string]$Url)

    if ([string]::IsNullOrWhiteSpace($Url)) {
        return "/"
    }

    $normalized = $Url.Trim()
    if (-not $normalized.StartsWith("/")) {
        $normalized = "/$normalized"
    }

    if ($normalized.Length -gt 1) {
        $normalized = $normalized.TrimEnd("/")
    }

    return $normalized
}

function Join-ServerRelativeUrl {
    param(
        [Parameter(Mandatory = $true)]
        [string]$BaseUrl,
        [string]$ChildPath
    )

    $base = Normalize-ServerRelativeUrl -Url $BaseUrl
    if ([string]::IsNullOrWhiteSpace($ChildPath)) {
        return $base
    }

    $segments = $ChildPath.Trim("/") -split "/"
    foreach ($segment in $segments) {
        if ([string]::IsNullOrWhiteSpace($segment)) {
            continue
        }

        if ($base -eq "/") {
            $base = "/$segment"
        } else {
            $base = "$base/$segment"
        }
    }

    return $base
}

function Get-ParentServerRelativeUrl {
    param([string]$Url)

    $normalized = Normalize-ServerRelativeUrl -Url $Url
    if ($normalized -eq "/") {
        return "/"
    }

    $lastSlashIndex = $normalized.LastIndexOf("/")
    if ($lastSlashIndex -le 0) {
        return "/"
    }

    return $normalized.Substring(0, $lastSlashIndex)
}

function Get-RelativePathFromServerRelativeUrl {
    param(
        [Parameter(Mandatory = $true)]
        [string]$BaseUrl,
        [Parameter(Mandatory = $true)]
        [string]$ChildUrl
    )

    $base = Normalize-ServerRelativeUrl -Url $BaseUrl
    $child = Normalize-ServerRelativeUrl -Url $ChildUrl

    if ($child.Equals($base, [System.StringComparison]::OrdinalIgnoreCase)) {
        return ""
    }

    if ($child.StartsWith("$base/", [System.StringComparison]::OrdinalIgnoreCase)) {
        return $child.Substring($base.Length + 1)
    }

    return $child.TrimStart("/")
}

function Convert-ServerRelativeToSiteRelativeUrl {
    param(
        [Parameter(Mandatory = $true)]
        [string]$WebServerRelativeUrl,
        [Parameter(Mandatory = $true)]
        [string]$ServerRelativeUrl
    )

    $webRoot = Normalize-ServerRelativeUrl -Url $WebServerRelativeUrl
    $target = Normalize-ServerRelativeUrl -Url $ServerRelativeUrl

    if ($webRoot -eq "/") {
        return $target.TrimStart("/")
    }

    if ($target.StartsWith("$webRoot/", [System.StringComparison]::OrdinalIgnoreCase)) {
        return $target.Substring($webRoot.Length + 1)
    }

    if ($target.Equals($webRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
        return ""
    }

    return $target.TrimStart("/")
}

function Test-ServerRelativeUrlWithinWebRoot {
    param(
        [Parameter(Mandatory = $true)]
        [string]$WebServerRelativeUrl,
        [Parameter(Mandatory = $true)]
        [string]$TargetServerRelativeUrl
    )

    $webRoot = Normalize-ServerRelativeUrl -Url $WebServerRelativeUrl
    $target = Normalize-ServerRelativeUrl -Url $TargetServerRelativeUrl

    if ($webRoot -eq "/") {
        return $target.StartsWith("/")
    }

    if ($target.Equals($webRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
        return $true
    }

    return $target.StartsWith("$webRoot/", [System.StringComparison]::OrdinalIgnoreCase)
}

function Get-PaneLibraryForServerRelativeUrl {
    param(
        [Parameter(Mandatory = $true)]
        $Pane,
        [Parameter(Mandatory = $true)]
        [string]$ServerRelativeUrl,
        [switch]$RefreshLibraries
    )

    $target = Normalize-ServerRelativeUrl -Url $ServerRelativeUrl
    $libraries = @($Pane.State.Libraries)

    if ($RefreshLibraries -and $Pane.State.Connection) {
        $Pane.State.Libraries = @(Get-VisibleDocumentLibraries -Connection $Pane.State.Connection)
        $libraries = @($Pane.State.Libraries)
    }

    foreach ($library in ($libraries | Sort-Object -Property @{ Expression = { [string]($_.RootFolderUrl).Length } } -Descending)) {
        $libraryRootUrl = Normalize-ServerRelativeUrl -Url $library.RootFolderUrl
        if ($target.Equals($libraryRootUrl, [System.StringComparison]::OrdinalIgnoreCase) -or $target.StartsWith("$libraryRootUrl/", [System.StringComparison]::OrdinalIgnoreCase)) {
            return $library
        }
    }

    return $null
}

function Convert-ForwardSlashPathToLocal {
    param([string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path)) {
        return ""
    }

    return ($Path.Trim("/") -replace "/", [System.IO.Path]::DirectorySeparatorChar)
}

function Get-ParentRelativePath {
    param([string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path)) {
        return ""
    }

    $trimmed = $Path.Trim("/")
    $index = $trimmed.LastIndexOf("/")
    if ($index -lt 0) {
        return ""
    }

    return $trimmed.Substring(0, $index)
}

function Format-ByteSize {
    param($Size)

    if ($null -eq $Size -or $Size -eq "") {
        return ""
    }

    [double]$value = [double]$Size
    $units = @("B", "KB", "MB", "GB", "TB")
    $unitIndex = 0
    while ($value -ge 1024 -and $unitIndex -lt ($units.Length - 1)) {
        $value = $value / 1024
        $unitIndex++
    }

    if ($unitIndex -eq 0) {
        return "{0:N0} {1}" -f $value, $units[$unitIndex]
    }

    return "{0:N1} {1}" -f $value, $units[$unitIndex]
}

function Format-DisplayDate {
    param($Value)

    if ($null -eq $Value -or $Value -eq "") {
        return ""
    }

    try {
        return ([datetime]$Value).ToLocalTime().ToString("yyyy-MM-dd HH:mm")
    } catch {
        return [string]$Value
    }
}

function Get-FriendlyLoginName {
    param([string]$LoginName)

    if ([string]::IsNullOrWhiteSpace($LoginName)) {
        return ""
    }

    $value = $LoginName.Trim()
    if ($value -match "\|membership\|(.+)$") {
        return $Matches[1]
    }

    if ($value -match "\|(.+)$") {
        return $Matches[1]
    }

    return $value
}

function Normalize-LoginName {
    param([string]$LoginName)

    return (Get-FriendlyLoginName -LoginName $LoginName).ToLowerInvariant()
}

function Test-SharePointSiteUrl {
    param([string]$Url)

    if ([string]::IsNullOrWhiteSpace($Url)) {
        return $false
    }

    try {
        $uri = [uri]$Url
        return $uri.IsAbsoluteUri -and $uri.Scheme -eq "https"
    } catch {
        return $false
    }
}

function Test-ErrorIndicatesMissingFile {
    param(
        $Exception
    )

    if (-not $Exception) {
        return $false
    }

    if ($Exception.GetType().Name -eq "ResourceNotFoundException") {
        return $true
    }

    return ([string]$Exception.Message) -match "(?i)(does not exist|could not be found|file not found|FileNotFound)"
}

function Get-SharePointObjectPropertyValue {
    param(
        $Object,
        [string[]]$PropertyNames
    )

    foreach ($propertyName in $PropertyNames) {
        if ($Object -and $Object.PSObject.Properties.Name -contains $propertyName) {
            return $Object.$propertyName
        }
    }

    return $null
}

function Get-SharePointObjectServerRelativeUrl {
    param($Object)

    $value = Get-SharePointObjectPropertyValue -Object $Object -PropertyNames @("ServerRelativeUrl")
    if ($value) {
        return $value
    }

    $serverRelativePath = Get-SharePointObjectPropertyValue -Object $Object -PropertyNames @("ServerRelativePath")
    if ($serverRelativePath -and $serverRelativePath.DecodedUrl) {
        return $serverRelativePath.DecodedUrl
    }

    return $null
}

function Get-SharePointObjectName {
    param($Object)

    return Get-SharePointObjectPropertyValue -Object $Object -PropertyNames @("Name")
}

function Get-SharePointObjectModified {
    param($Object)

    return Get-SharePointObjectPropertyValue -Object $Object -PropertyNames @("TimeLastModified", "Modified")
}

function Get-SharePointObjectLength {
    param($Object)

    return Get-SharePointObjectPropertyValue -Object $Object -PropertyNames @("Length")
}

function New-PaneState {
    param([string]$Role)

    return [ordered]@{
        Role = $Role
        SiteUrl = ""
        SiteTitle = ""
        SiteHost = ""
        SiteServerRelativeUrl = "/"
        Connection = $null
        RawLoginName = ""
        FriendlyLoginName = ""
        NormalizedLogin = ""
        Libraries = @()
        BrowserMode = "Disconnected"
        CurrentLibraryTitle = ""
        CurrentLibraryRootUrl = ""
        CurrentFolderUrl = ""
        PathSegments = @()
        IsBusy = $false
    }
}

function New-PaneContext {
    param([string]$Role)

    return @{
        State = New-PaneState -Role $Role
        Controls = @{}
    }
}

function Get-PaneId {
    param(
        [Parameter(Mandatory = $true)]
        $Pane
    )

    foreach ($paneId in @("Left", "Right")) {
        if ($script:PaneContexts.ContainsKey($paneId) -and [object]::ReferenceEquals($Pane, $script:PaneContexts[$paneId])) {
            return $paneId
        }
    }

    return $null
}

function Get-ActivePane {
    if ($script:ActivePaneId -eq "Right") {
        return $script:PaneContexts.Right
    }

    return $script:PaneContexts.Left
}

function Get-PassivePane {
    if ($script:ActivePaneId -eq "Right") {
        return $script:PaneContexts.Left
    }

    return $script:PaneContexts.Right
}

function Get-CopyPanePair {
    $activePane = Get-ActivePane
    $passivePane = Get-PassivePane

    return [PSCustomObject]@{
        SourcePane = $activePane
        DestinationPane = $passivePane
    }
}

function Get-RawListViewItemMetadata {
    param(
        [Parameter(Mandatory = $true)]
        $ListViewItem
    )

    if ($ListViewItem -and $ListViewItem.Tag) {
        return $ListViewItem.Tag
    }

    return $null
}

function Get-CopyableListViewItemMetadata {
    param(
        [Parameter(Mandatory = $true)]
        $ListViewItem
    )

    $metadata = Get-RawListViewItemMetadata -ListViewItem $ListViewItem
    if ($metadata -and $metadata.Kind -in @("File", "Folder")) {
        return $metadata
    }

    return $null
}

function Update-PaneActivationUi {
    foreach ($paneId in @("Left", "Right")) {
        if (-not $script:PaneContexts.ContainsKey($paneId)) {
            continue
        }

        $pane = $script:PaneContexts[$paneId]
        if (-not $pane -or -not $pane.Controls.GroupBox) {
            continue
        }

        $caption = $pane.State.Role.ToUpperInvariant()
        if ($paneId -eq $script:ActivePaneId) {
            $pane.Controls.GroupBox.Text = "{0} [ACTIVE]" -f $caption
            $pane.Controls.GroupBox.ForeColor = [System.Drawing.Color]::DodgerBlue
        } else {
            $pane.Controls.GroupBox.Text = $caption
            $pane.Controls.GroupBox.ForeColor = [System.Drawing.SystemColors]::ControlText
        }
    }
}

function Set-ActivePane {
    param(
        [Parameter(Mandatory = $true)]
        $Pane
    )

    $paneId = Get-PaneId -Pane $Pane
    if (-not $paneId) {
        return
    }

    if ($script:ActivePaneId -ne $paneId) {
        $script:ActivePaneId = $paneId
        Write-DebugLog -Message ("Active pane set to {0}." -f $Pane.State.Role)
    }

    Update-PaneActivationUi
    Evaluate-UiState
}

function Switch-ActivePane {
    if ($script:ActivePaneId -eq "Right") {
        $script:ActivePaneId = "Left"
    } else {
        $script:ActivePaneId = "Right"
    }

    Write-DebugLog -Message ("Active pane switched to {0}." -f (Get-ActivePane).State.Role)
    Update-PaneActivationUi
    Evaluate-UiState

    $targetPane = Get-ActivePane
    if ($targetPane -and $targetPane.Controls.ListView -and $targetPane.Controls.ListView.Enabled) {
        $targetPane.Controls.ListView.Focus() | Out-Null
    }
}

function Get-CurrentApartmentState {
    try {
        return [Threading.Thread]::CurrentThread.GetApartmentState().ToString()
    } catch {
        return "Unknown"
    }
}

function Reset-PaneState {
    param(
        [Parameter(Mandatory = $true)]
        $Pane
    )

    $role = $Pane.State.Role
    $Pane.State = New-PaneState -Role $role

    if ($Pane.Controls.ContainsKey("ListView") -and $Pane.Controls.ListView) {
        $Pane.Controls.ListView.Items.Clear()
    }

    if ($Pane.Controls.ContainsKey("StatusLabel") -and $Pane.Controls.StatusLabel) {
        $Pane.Controls.StatusLabel.Text = "Not connected"
        $Pane.Controls.StatusLabel.ForeColor = [System.Drawing.Color]::DimGray
    }

    if ($Pane.Controls.ContainsKey("InfoLabel") -and $Pane.Controls.InfoLabel) {
        $Pane.Controls.InfoLabel.Text = "Site: Not connected"
    }

    if ($Pane.Controls.ContainsKey("UserLabel") -and $Pane.Controls.UserLabel) {
        $Pane.Controls.UserLabel.Text = "User:"
    }

    if ($Pane.Controls.ContainsKey("PathLabel") -and $Pane.Controls.PathLabel) {
        $Pane.Controls.PathLabel.Text = "Path: [Disconnected]"
    }
}

function Set-PaneStatus {
    param(
        [Parameter(Mandatory = $true)]
        $Pane,
        [Parameter(Mandatory = $true)]
        [string]$Text,
        [string]$Level = "INFO"
    )

    if (-not $Pane.Controls.StatusLabel) {
        return
    }

    $Pane.Controls.StatusLabel.Text = $Text
    switch ($Level.ToUpperInvariant()) {
        "ERROR" { $Pane.Controls.StatusLabel.ForeColor = [System.Drawing.Color]::Firebrick }
        "WARN" { $Pane.Controls.StatusLabel.ForeColor = [System.Drawing.Color]::DarkGoldenrod }
        "OK" { $Pane.Controls.StatusLabel.ForeColor = [System.Drawing.Color]::DarkGreen }
        default { $Pane.Controls.StatusLabel.ForeColor = [System.Drawing.Color]::DimGray }
    }
}

function Update-PaneInfoLabels {
    param(
        [Parameter(Mandatory = $true)]
        $Pane
    )

    if ($Pane.State.BrowserMode -eq "Disconnected") {
        $Pane.Controls.InfoLabel.Text = "Site: Not connected"
        $Pane.Controls.UserLabel.Text = "User:"
        $Pane.Controls.PathLabel.Text = "Path: [Disconnected]"
        return
    }

    $siteCaption = if ([string]::IsNullOrWhiteSpace($Pane.State.SiteTitle)) {
        $Pane.State.SiteUrl
    } else {
        "{0} ({1})" -f $Pane.State.SiteTitle, $Pane.State.SiteUrl
    }

    $Pane.Controls.InfoLabel.Text = "Site: $siteCaption"
    $Pane.Controls.UserLabel.Text = "User: $($Pane.State.FriendlyLoginName)"
    $Pane.Controls.PathLabel.Text = "Path: $(Get-PaneDisplayPath -Pane $Pane)"
}

function Get-PaneDisplayPath {
    param(
        [Parameter(Mandatory = $true)]
        $Pane
    )

    switch ($Pane.State.BrowserMode) {
        "Disconnected" {
            return "[Disconnected]"
        }
        "LibraryList" {
            return "[Site root]"
        }
        "Folder" {
            if ($Pane.State.PathSegments.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($Pane.State.CurrentLibraryTitle)) {
                return "{0} > {1}" -f $Pane.State.CurrentLibraryTitle, ($Pane.State.PathSegments -join " > ")
            }

            if (-not [string]::IsNullOrWhiteSpace($Pane.State.CurrentLibraryTitle)) {
                return $Pane.State.CurrentLibraryTitle
            }
        }
    }

    return ""
}

function Normalize-ComparableSiteUrl {
    param(
        [string]$Url
    )

    if ([string]::IsNullOrWhiteSpace($Url)) {
        return ""
    }

    try {
        $uri = [uri]$Url.Trim()
        if (-not $uri.IsAbsoluteUri) {
            return $Url.Trim().TrimEnd("/")
        }

        return $uri.AbsoluteUri.TrimEnd("/")
    } catch {
        return $Url.Trim().TrimEnd("/")
    }
}

function Update-PaneConnectButton {
    param(
        [Parameter(Mandatory = $true)]
        $Pane
    )

    if (-not $Pane.Controls.ConnectButton) {
        return
    }

    $isConnected = $Pane.State.BrowserMode -ne "Disconnected"
    $requestedUrl = Normalize-ComparableSiteUrl -Url $Pane.Controls.UrlTextBox.Text
    $connectedUrl = Normalize-ComparableSiteUrl -Url $Pane.State.SiteUrl
    $canReconnect = $isConnected -and -not [string]::Equals($requestedUrl, $connectedUrl, [System.StringComparison]::OrdinalIgnoreCase)

    $Pane.Controls.ConnectButton.Text = $(if ($canReconnect) { "Re-connect" } else { "Connect" })
    $Pane.Controls.ConnectButton.Enabled = (-not $Pane.State.IsBusy) -and (-not $script:CopyInProgress) -and ((-not $isConnected) -or $canReconnect)
}

function Set-PaneBusy {
    param(
        [Parameter(Mandatory = $true)]
        $Pane,
        [bool]$IsBusy
    )

    $Pane.State.IsBusy = $IsBusy
    Evaluate-UiState
}

function Add-BrowserListRow {
    param(
        [Parameter(Mandatory = $true)]
        [System.Windows.Forms.ListView]$ListView,
        [Parameter(Mandatory = $true)]
        $Metadata
    )

    $item = New-Object System.Windows.Forms.ListViewItem($Metadata.DisplayName)
    $null = $item.SubItems.Add($Metadata.TypeLabel)
    $null = $item.SubItems.Add($Metadata.SizeLabel)
    $null = $item.SubItems.Add($Metadata.ModifiedLabel)
    $item.Tag = $Metadata

    if ($Metadata.Kind -eq "Parent") {
        $item.ForeColor = [System.Drawing.Color]::DarkSlateGray
    }

    [void]$ListView.Items.Add($item)
}

function Populate-LibraryList {
    param(
        [Parameter(Mandatory = $true)]
        $Pane
    )

    $Pane.Controls.ListView.BeginUpdate()
    try {
        $Pane.Controls.ListView.Items.Clear()
        foreach ($library in ($Pane.State.Libraries | Sort-Object -Property Title)) {
            Add-BrowserListRow -ListView $Pane.Controls.ListView -Metadata ([PSCustomObject]@{
                Kind = "Library"
                DisplayName = $library.Title
                TypeLabel = "Library"
                SizeLabel = ""
                ModifiedLabel = ""
                ServerRelativeUrl = $library.RootFolderUrl
            })
        }
    } finally {
        $Pane.Controls.ListView.EndUpdate()
    }

    $Pane.State.BrowserMode = "LibraryList"
    $Pane.State.CurrentLibraryTitle = ""
    $Pane.State.CurrentLibraryRootUrl = ""
    $Pane.State.CurrentFolderUrl = ""
    $Pane.State.PathSegments = @()

    Update-PaneInfoLabels -Pane $Pane
    Set-PaneStatus -Pane $Pane -Text "Connected" -Level "OK"
}

function Get-VisibleDocumentLibraries {
    param(
        [Parameter(Mandatory = $true)]
        $Connection
    )

    $results = @()
    Write-DebugLog -Message "Get-PnPList starting for library discovery."
    $lists = Get-PnPList -Connection $Connection -ErrorAction Stop
    Write-DebugLog -Message ("Get-PnPList returned {0} list(s) for library discovery." -f @($lists).Count)

    foreach ($list in $lists) {
        if ($list.BaseTemplate -ne 101 -or $list.Hidden) {
            continue
        }

        Write-DebugLog -Message ("Inspecting library '{0}'." -f $list.Title)
        $rootFolder = $list.RootFolder
        if (-not $rootFolder) {
            Write-DebugLog -Message ("Loading RootFolder for '{0}'." -f $list.Title)
            $rootFolder = Get-PnPProperty -ClientObject $list -Property RootFolder -Connection $Connection
        }

        $results += [PSCustomObject]@{
            Title = $list.Title
            RootFolderUrl = (Normalize-ServerRelativeUrl -Url $rootFolder.ServerRelativeUrl)
        }
    }

    return $results
}

function Load-PaneFolder {
    param(
        [Parameter(Mandatory = $true)]
        $Pane,
        [Parameter(Mandatory = $true)]
        [string]$FolderServerRelativeUrl
    )

    if (-not $Pane.State.Connection) {
        throw "Pane '$($Pane.State.Role)' is not connected."
    }

    $folderUrl = Normalize-ServerRelativeUrl -Url $FolderServerRelativeUrl
    $siteRelativeFolder = Convert-ServerRelativeToSiteRelativeUrl -WebServerRelativeUrl $Pane.State.SiteServerRelativeUrl -ServerRelativeUrl $folderUrl
    $folders = @(Get-PnPFolderItem -FolderSiteRelativeUrl $siteRelativeFolder -ItemType Folder -Connection $Pane.State.Connection -ErrorAction Stop)
    $files = @(Get-PnPFolderItem -FolderSiteRelativeUrl $siteRelativeFolder -ItemType File -Connection $Pane.State.Connection -ErrorAction Stop)
    $pathSegments = @()

    if ($folderUrl -ne $Pane.State.CurrentLibraryRootUrl) {
        $relativePath = Get-RelativePathFromServerRelativeUrl -BaseUrl $Pane.State.CurrentLibraryRootUrl -ChildUrl $folderUrl
        if (-not [string]::IsNullOrWhiteSpace($relativePath)) {
            $pathSegments = @($relativePath.Split("/"))
        }
    }

    $Pane.Controls.ListView.BeginUpdate()
    try {
        $Pane.Controls.ListView.Items.Clear()

        if ($folderUrl -ne $Pane.State.CurrentLibraryRootUrl) {
            Add-BrowserListRow -ListView $Pane.Controls.ListView -Metadata ([PSCustomObject]@{
                Kind = "Parent"
                DisplayName = "[..]"
                TypeLabel = ""
                SizeLabel = ""
                ModifiedLabel = ""
                ServerRelativeUrl = (Get-ParentServerRelativeUrl -Url $folderUrl)
            })
        }

        foreach ($folder in ($folders | Sort-Object -Property @{ Expression = { Get-SharePointObjectName -Object $_ } })) {
            $folderName = Get-SharePointObjectName -Object $folder
            if ($folderUrl -eq $Pane.State.CurrentLibraryRootUrl -and $folderName -eq "Forms") {
                continue
            }

            Add-BrowserListRow -ListView $Pane.Controls.ListView -Metadata ([PSCustomObject]@{
                Kind = "Folder"
                DisplayName = $folderName
                TypeLabel = "Folder"
                SizeLabel = ""
                ModifiedLabel = (Format-DisplayDate -Value (Get-SharePointObjectModified -Object $folder))
                ServerRelativeUrl = (Normalize-ServerRelativeUrl -Url (Get-SharePointObjectServerRelativeUrl -Object $folder))
            })
        }

        foreach ($file in ($files | Sort-Object -Property @{ Expression = { Get-SharePointObjectName -Object $_ } })) {
            $fileName = Get-SharePointObjectName -Object $file
            Add-BrowserListRow -ListView $Pane.Controls.ListView -Metadata ([PSCustomObject]@{
                Kind = "File"
                DisplayName = $fileName
                TypeLabel = "File"
                SizeLabel = (Format-ByteSize -Size (Get-SharePointObjectLength -Object $file))
                ModifiedLabel = (Format-DisplayDate -Value (Get-SharePointObjectModified -Object $file))
                ServerRelativeUrl = (Normalize-ServerRelativeUrl -Url (Get-SharePointObjectServerRelativeUrl -Object $file))
            })
        }
    } finally {
        $Pane.Controls.ListView.EndUpdate()
    }

    $Pane.State.BrowserMode = "Folder"
    $Pane.State.CurrentFolderUrl = $folderUrl
    $Pane.State.PathSegments = $pathSegments
    Update-PaneInfoLabels -Pane $Pane
    Set-PaneStatus -Pane $Pane -Text "Connected" -Level "OK"
}

function Navigate-PaneToFolder {
    param(
        [Parameter(Mandatory = $true)]
        $Pane,
        [Parameter(Mandatory = $true)]
        [string]$FolderServerRelativeUrl,
        [switch]$RefreshLibraries
    )

    if (-not $Pane.State.Connection) {
        throw "Pane '$($Pane.State.Role)' is not connected."
    }

    $targetFolderUrl = Normalize-ServerRelativeUrl -Url $FolderServerRelativeUrl
    if (-not (Test-ServerRelativeUrlWithinWebRoot -WebServerRelativeUrl $Pane.State.SiteServerRelativeUrl -TargetServerRelativeUrl $targetFolderUrl)) {
        throw "Target folder '$targetFolderUrl' is outside the connected site."
    }

    $matchingLibrary = Get-PaneLibraryForServerRelativeUrl -Pane $Pane -ServerRelativeUrl $targetFolderUrl -RefreshLibraries:$RefreshLibraries
    if (-not $matchingLibrary -and -not $RefreshLibraries) {
        $matchingLibrary = Get-PaneLibraryForServerRelativeUrl -Pane $Pane -ServerRelativeUrl $targetFolderUrl -RefreshLibraries
    }

    if (-not $matchingLibrary) {
        throw "Could not find a visible document library for '$targetFolderUrl'."
    }

    $previousLibraryTitle = $Pane.State.CurrentLibraryTitle
    $previousLibraryRootUrl = $Pane.State.CurrentLibraryRootUrl
    $Pane.State.CurrentLibraryTitle = [string]$matchingLibrary.Title
    $Pane.State.CurrentLibraryRootUrl = Normalize-ServerRelativeUrl -Url $matchingLibrary.RootFolderUrl

    try {
        Load-PaneFolder -Pane $Pane -FolderServerRelativeUrl $targetFolderUrl
    } catch {
        $Pane.State.CurrentLibraryTitle = $previousLibraryTitle
        $Pane.State.CurrentLibraryRootUrl = $previousLibraryRootUrl
        throw
    }
}

function Refresh-PaneLocation {
    param(
        [Parameter(Mandatory = $true)]
        $Pane
    )

    if (-not $Pane.State.Connection) {
        return
    }

    $refreshSucceeded = $false

    try {
        Set-PaneBusy -Pane $Pane -IsBusy $true
        Set-PaneStatus -Pane $Pane -Text "Refreshing..." -Level "INFO"
        $Pane.Controls.StatusLabel.Refresh()
        if ($script:Controls.StatusLabel) {
            $script:Controls.StatusLabel.Refresh()
        }

        if ($Pane.State.BrowserMode -eq "LibraryList") {
            $Pane.State.Libraries = Get-VisibleDocumentLibraries -Connection $Pane.State.Connection
            Populate-LibraryList -Pane $Pane
        } elseif ($Pane.State.BrowserMode -eq "Folder") {
            Load-PaneFolder -Pane $Pane -FolderServerRelativeUrl $Pane.State.CurrentFolderUrl
        }

        $refreshSucceeded = $true
    } catch {
        $hint = Get-RefreshFailureHint -ErrorText $_.Exception.Message
        $dialogText = if ([string]::IsNullOrWhiteSpace($hint)) {
            $_.Exception.Message
        } else {
            "{0}`r`n`r`nHint: {1}" -f $_.Exception.Message, $hint
        }

        Set-PaneStatus -Pane $Pane -Text "Refresh failed" -Level "ERROR"
        Set-GlobalStatus -Message ("{0} pane refresh failed: {1}" -f $Pane.State.Role, $_.Exception.Message) -Level "ERROR" -Log
        [System.Windows.Forms.MessageBox]::Show(
            $dialogText,
            "Refresh Failed",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
    } finally {
        Set-PaneBusy -Pane $Pane -IsBusy $false
        Evaluate-UiState
    }

    return $refreshSucceeded
}

function Update-LoginComparisonWarning {
    if (-not $script:Controls.WarningLabel) {
        return
    }

    $sourcePane = $script:PaneContexts.Left
    $destinationPane = $script:PaneContexts.Right

    if ($sourcePane.State.NormalizedLogin -and $destinationPane.State.NormalizedLogin -and $sourcePane.State.NormalizedLogin -ne $destinationPane.State.NormalizedLogin) {
        $script:Controls.WarningLabel.Text = "Warning: left and right panes are connected with different identities."
        $script:Controls.WarningLabel.ForeColor = [System.Drawing.Color]::DarkGoldenrod
    } else {
        $script:Controls.WarningLabel.Text = ""
    }
}

function Connect-Pane {
    param(
        [Parameter(Mandatory = $true)]
        $Pane
    )

    $url = $Pane.Controls.UrlTextBox.Text.Trim()
    if (-not (Test-SharePointSiteUrl -Url $url)) {
        [System.Windows.Forms.MessageBox]::Show(
            "Enter a valid HTTPS SharePoint site URL.",
            "Invalid URL",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        ) | Out-Null
        return
    }

    try {
        Set-PaneBusy -Pane $Pane -IsBusy $true
        Set-PaneStatus -Pane $Pane -Text "Connecting..." -Level "INFO"
        Set-GlobalStatus -Message ("Connecting {0} pane..." -f $Pane.State.Role) -Level "INFO" -Log
        $Pane.Controls.StatusLabel.Refresh()
        if ($script:Controls.StatusLabel) {
            $script:Controls.StatusLabel.Refresh()
        }

        $guidance = "A SharePoint sign-in window should open. Sign in with the account that can access this site. Guest indication is expected for cross-tenant access."
        Set-GlobalStatus -Message $guidance -Level "INFO" -Log
        $Pane.Controls.StatusLabel.Refresh()
        if ($script:Controls.StatusLabel) {
            $script:Controls.StatusLabel.Refresh()
        }
        Write-DebugLog -Message ("Connect-PnPOnline starting for {0}. ApartmentState={1}, Url={2}" -f $Pane.State.Role, (Get-CurrentApartmentState), $url)

        $connection = Connect-PnPOnline -Url $url -UseWebLogin -ReturnConnection -ErrorAction Stop
        Write-DebugLog -Message ("Connect-PnPOnline returned for {0}." -f $Pane.State.Role)

        Set-GlobalStatus -Message ("Connected to {0}. Reading site metadata..." -f $Pane.State.Role.ToLowerInvariant()) -Level "INFO" -Log
        Write-DebugLog -Message ("Get-PnPWeb starting for {0}." -f $Pane.State.Role)
        $web = Get-PnPWeb -Includes Title, ServerRelativeUrl -Connection $connection -ErrorAction Stop
        Write-DebugLog -Message ("Get-PnPWeb returned for {0}. Title='{1}', ServerRelativeUrl='{2}'." -f $Pane.State.Role, $web.Title, $web.ServerRelativeUrl)

        Set-GlobalStatus -Message ("Connected to {0}. Reading current user..." -f $Pane.State.Role.ToLowerInvariant()) -Level "INFO" -Log
        Write-DebugLog -Message ("Get-PnPProperty CurrentUser starting for {0}." -f $Pane.State.Role)
        $currentUser = Get-PnPProperty -ClientObject $web -Property CurrentUser -Connection $connection -ErrorAction Stop
        Write-DebugLog -Message ("Get-PnPProperty CurrentUser returned for {0}. LoginName='{1}'." -f $Pane.State.Role, $currentUser.LoginName)

        Set-GlobalStatus -Message ("Connected to {0}. Discovering libraries..." -f $Pane.State.Role.ToLowerInvariant()) -Level "INFO" -Log
        Write-DebugLog -Message ("Get-VisibleDocumentLibraries starting for {0}." -f $Pane.State.Role)
        $libraries = Get-VisibleDocumentLibraries -Connection $connection
        Write-DebugLog -Message ("Get-VisibleDocumentLibraries returned for {0}. Count={1}." -f $Pane.State.Role, @($libraries).Count)

        $Pane.State.SiteUrl = $url
        $Pane.State.SiteTitle = $web.Title
        $Pane.State.SiteHost = ([uri]$url).Host
        $Pane.State.SiteServerRelativeUrl = Normalize-ServerRelativeUrl -Url $web.ServerRelativeUrl
        $Pane.State.Connection = $connection
        $Pane.State.RawLoginName = $currentUser.LoginName
        $Pane.State.FriendlyLoginName = Get-FriendlyLoginName -LoginName $currentUser.LoginName
        $Pane.State.NormalizedLogin = Normalize-LoginName -LoginName $currentUser.LoginName
        $Pane.State.Libraries = $libraries

        Populate-LibraryList -Pane $Pane
        Update-PaneInfoLabels -Pane $Pane
        Set-PaneStatus -Pane $Pane -Text "Connected" -Level "OK"
        Set-GlobalStatus -Message ("{0} pane connected as {1}." -f $Pane.State.Role, $Pane.State.FriendlyLoginName) -Level "INFO" -Log
    } catch {
        Reset-PaneState -Pane $Pane
        Set-PaneStatus -Pane $Pane -Text "Connection failed" -Level "ERROR"
        Set-GlobalStatus -Message ("{0} pane connection failed: {1}" -f $Pane.State.Role, $_.Exception.Message) -Level "ERROR" -Log
        $hint = Get-ConnectFailureHint -ErrorText $_.Exception.Message
        $messageText = if ($hint) { "{0}`r`n`r`n{1}" -f $hint, $_.Exception.Message } else { $_.Exception.Message }
        [System.Windows.Forms.MessageBox]::Show(
            $messageText,
            "Connection Failed",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
    } finally {
        Update-LoginComparisonWarning
        Set-PaneBusy -Pane $Pane -IsBusy $false
        Evaluate-UiState
    }
}

function Disconnect-Pane {
    param(
        [Parameter(Mandatory = $true)]
        $Pane
    )

    Reset-PaneState -Pane $Pane
    Set-GlobalStatus -Message ("{0} pane disconnected." -f $Pane.State.Role) -Level "INFO" -Log
    Update-LoginComparisonWarning
    Evaluate-UiState
}

function Navigate-UpPane {
    param(
        [Parameter(Mandatory = $true)]
        $Pane
    )

    if ($Pane.State.BrowserMode -eq "LibraryList") {
        return
    }

    if ($Pane.State.BrowserMode -eq "Folder" -and $Pane.State.CurrentFolderUrl -eq $Pane.State.CurrentLibraryRootUrl) {
        Populate-LibraryList -Pane $Pane
        Evaluate-UiState
        return
    }

    if ($Pane.State.BrowserMode -eq "Folder") {
        Refresh-PaneFolderParent -Pane $Pane
    }
}

function Refresh-PaneFolderParent {
    param(
        [Parameter(Mandatory = $true)]
        $Pane
    )

    try {
        Set-PaneBusy -Pane $Pane -IsBusy $true
        Load-PaneFolder -Pane $Pane -FolderServerRelativeUrl (Get-ParentServerRelativeUrl -Url $Pane.State.CurrentFolderUrl)
    } catch {
        Set-PaneStatus -Pane $Pane -Text "Navigation failed" -Level "ERROR"
        Set-GlobalStatus -Message ("{0} pane navigation failed: {1}" -f $Pane.State.Role, $_.Exception.Message) -Level "ERROR" -Log
        [System.Windows.Forms.MessageBox]::Show(
            $_.Exception.Message,
            "Navigation Failed",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
    } finally {
        Set-PaneBusy -Pane $Pane -IsBusy $false
        Evaluate-UiState
    }
}

function Open-BrowserRow {
    param(
        [Parameter(Mandatory = $true)]
        $Pane,
        [Parameter(Mandatory = $true)]
        $Metadata
    )

    try {
        Set-PaneBusy -Pane $Pane -IsBusy $true

        switch ($Metadata.Kind) {
            "Library" {
                $Pane.State.CurrentLibraryTitle = $Metadata.DisplayName
                $Pane.State.CurrentLibraryRootUrl = Normalize-ServerRelativeUrl -Url $Metadata.ServerRelativeUrl
                Load-PaneFolder -Pane $Pane -FolderServerRelativeUrl $Pane.State.CurrentLibraryRootUrl
            }
            "Folder" {
                Load-PaneFolder -Pane $Pane -FolderServerRelativeUrl $Metadata.ServerRelativeUrl
            }
            "Parent" {
                if ($Pane.State.CurrentFolderUrl -eq $Pane.State.CurrentLibraryRootUrl) {
                    Populate-LibraryList -Pane $Pane
                } else {
                    Load-PaneFolder -Pane $Pane -FolderServerRelativeUrl $Metadata.ServerRelativeUrl
                }
            }
        }
    } catch {
        Set-PaneStatus -Pane $Pane -Text "Open failed" -Level "ERROR"
        Set-GlobalStatus -Message ("{0} pane open failed: {1}" -f $Pane.State.Role, $_.Exception.Message) -Level "ERROR" -Log
        [System.Windows.Forms.MessageBox]::Show(
            $_.Exception.Message,
            "Open Failed",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
    } finally {
        Set-PaneBusy -Pane $Pane -IsBusy $false
        Evaluate-UiState
    }
}

function Get-SelectedPaneMetadata {
    param(
        [Parameter(Mandatory = $true)]
        $Pane,
        [switch]$CopyableOnly
    )

    $selected = New-Object "System.Collections.Generic.List[object]"
    $projectItem = {
        param($listViewItem)
        if ($CopyableOnly) {
            Get-CopyableListViewItemMetadata -ListViewItem $listViewItem
        } else {
            Get-RawListViewItemMetadata -ListViewItem $listViewItem
        }
    }.GetNewClosure()

    foreach ($item in $Pane.Controls.ListView.SelectedItems) {
        $metadata = & $projectItem $item
        if ($metadata) {
            $selected.Add($metadata)
        }
    }

    if ($selected.Count -lt 1 -and $Pane.Controls.ListView.FocusedItem -and $Pane.Controls.ListView.FocusedItem.Selected) {
        $focusedMetadata = & $projectItem $Pane.Controls.ListView.FocusedItem
        if ($focusedMetadata) {
            $selected.Add($focusedMetadata)
        }
    }

    return ,$selected.ToArray()
}

function Open-SelectedBrowserRow {
    param(
        [Parameter(Mandatory = $true)]
        $Pane
    )

    $metadata = Get-SelectedPaneMetadata -Pane $Pane | Select-Object -First 1
    if ($metadata -and $metadata.Kind -in @("Library", "Folder", "Parent")) {
        Open-BrowserRow -Pane $Pane -Metadata $metadata
    }
}

function Handle-PaneListKeyDown {
    param(
        [Parameter(Mandatory = $true)]
        $Pane,
        [Parameter(Mandatory = $true)]
        [System.Windows.Forms.KeyEventArgs]$EventArgs
    )

    Set-ActivePane -Pane $Pane

    switch ($EventArgs.KeyCode) {
        ([System.Windows.Forms.Keys]::Enter) {
            Open-SelectedBrowserRow -Pane $Pane
            $EventArgs.Handled = $true
            $EventArgs.SuppressKeyPress = $true
            return
        }
        ([System.Windows.Forms.Keys]::Back) {
            Navigate-UpPane -Pane $Pane
            $EventArgs.Handled = $true
            $EventArgs.SuppressKeyPress = $true
            return
        }
        ([System.Windows.Forms.Keys]::F5) {
            Invoke-CopySelectedItems
            $EventArgs.Handled = $true
            $EventArgs.SuppressKeyPress = $true
            return
        }
        ([System.Windows.Forms.Keys]::Tab) {
            Switch-ActivePane
            $EventArgs.Handled = $true
            $EventArgs.SuppressKeyPress = $true
            return
        }
        ([System.Windows.Forms.Keys]::Up) {
            if ($EventArgs.Alt) {
                Navigate-UpPane -Pane $Pane
                $EventArgs.Handled = $true
                $EventArgs.SuppressKeyPress = $true
                return
            }
        }
    }
}

function Show-OverwriteDialog {
    param(
        [Parameter(Mandatory = $true)]
        [string]$FileName,
        [Parameter(Mandatory = $true)]
        [string]$DestinationFolder
    )

    $dialog = New-Object System.Windows.Forms.Form
    $dialog.Text = "File Exists"
    $dialog.StartPosition = "CenterParent"
    $dialog.Size = New-Object System.Drawing.Size(560, 180)
    $dialog.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $dialog.MaximizeBox = $false
    $dialog.MinimizeBox = $false
    $dialog.ShowInTaskbar = $false
    $dialog.TopMost = $true
    $dialog.ControlBox = $false
    $dialog.KeyPreview = $true

    $dialog.Add_KeyDown({
        if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Escape) {
            $_.Handled = $true
            $_.SuppressKeyPress = $true
        }
    })

    $label = New-Object System.Windows.Forms.Label
    $label.Dock = [System.Windows.Forms.DockStyle]::Top
    $label.Height = 70
    $label.Padding = New-Object System.Windows.Forms.Padding(12, 16, 12, 0)
    $label.Text = ("{0} already exists in:`r`n{1}" -f $FileName, $DestinationFolder)

    $buttonsPanel = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttonsPanel.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $buttonsPanel.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $buttonsPanel.Padding = New-Object System.Windows.Forms.Padding(8)
    $buttonsPanel.Height = 56

    $choices = @(
        @{ Text = "Skip All"; Value = "SkipAll" },
        @{ Text = "Overwrite All"; Value = "OverwriteAll" },
        @{ Text = "Skip"; Value = "Skip" },
        @{ Text = "Overwrite"; Value = "Overwrite" },
        @{ Text = "Cancel Copy"; Value = "Cancel" }
    )

    foreach ($choice in $choices) {
        $button = New-Object System.Windows.Forms.Button
        $button.Text = $choice.Text
        $button.Width = 120
        $button.Height = 28
        $button.Add_Click({
            $dialog.Tag = $this.Tag
            $dialog.DialogResult = [System.Windows.Forms.DialogResult]::OK
            $dialog.Close()
        })
        $button.Tag = $choice.Value
        [void]$buttonsPanel.Controls.Add($button)
    }

    $dialog.Controls.Add($label)
    $dialog.Controls.Add($buttonsPanel)
    [void]$dialog.ShowDialog($script:Form)

    if ($dialog.Tag) {
        return [string]$dialog.Tag
    }

    Write-DebugLog -Message "Overwrite dialog closed without a selected choice; treating as Cancel." -Level "WARN"
    return "Cancel"
}

function Show-CopyDialog {
    param(
        [Parameter(Mandatory = $true)]
        $SourcePane,
        [Parameter(Mandatory = $true)]
        $DestinationPane,
        [Parameter(Mandatory = $true)]
        [int]$SelectedCount
    )

    $dialog = New-Object System.Windows.Forms.Form
    $dialog.Text = "Copy"
    $dialog.StartPosition = "CenterParent"
    $dialog.Size = New-Object System.Drawing.Size(700, 235)
    $dialog.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $dialog.MaximizeBox = $false
    $dialog.MinimizeBox = $false
    $dialog.ShowInTaskbar = $false
    $dialog.TopMost = $true

    $layout = New-Object System.Windows.Forms.TableLayoutPanel
    $layout.Dock = [System.Windows.Forms.DockStyle]::Fill
    $layout.Padding = New-Object System.Windows.Forms.Padding(12)
    $layout.ColumnCount = 1
    $layout.RowCount = 5
    $null = $layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 24)))
    $null = $layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 24)))
    $null = $layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 30)))
    $null = $layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 22)))
    $null = $layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 44)))

    $summaryLabel = New-Object System.Windows.Forms.Label
    $summaryLabel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $summaryLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $summaryLabel.Text = "Copy {0} item(s) from {1} to {2}" -f $SelectedCount, $SourcePane.State.Role.ToUpperInvariant(), $DestinationPane.State.Role.ToUpperInvariant()

    $siteLabel = New-Object System.Windows.Forms.Label
    $siteLabel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $siteLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $siteLabel.Text = "Target site: {0}" -f $DestinationPane.State.SiteUrl

    $pathTextBox = New-Object System.Windows.Forms.TextBox
    $pathTextBox.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pathTextBox.Text = $DestinationPane.State.CurrentFolderUrl

    $errorLabel = New-Object System.Windows.Forms.Label
    $errorLabel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $errorLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $errorLabel.ForeColor = [System.Drawing.Color]::Firebrick

    $buttonsPanel = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttonsPanel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $buttonsPanel.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $buttonsPanel.WrapContents = $false

    $copyButton = New-Object System.Windows.Forms.Button
    $copyButton.Text = "Copy"
    $copyButton.Width = 100

    $cancelButton = New-Object System.Windows.Forms.Button
    $cancelButton.Text = "Cancel"
    $cancelButton.Width = 100
    $cancelButton.Add_Click({
        $dialog.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
        $dialog.Close()
    })

    $copyButton.Add_Click({
        $rawPath = $pathTextBox.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($rawPath)) {
            $errorLabel.Text = "Enter a destination folder path."
            return
        }

        $resolvedPath = if ($rawPath.StartsWith("/")) {
            Normalize-ServerRelativeUrl -Url $rawPath
        } else {
            Join-ServerRelativeUrl -BaseUrl $DestinationPane.State.CurrentFolderUrl -ChildPath $rawPath
        }

        if (-not (Test-ServerRelativeUrlWithinWebRoot -WebServerRelativeUrl $DestinationPane.State.SiteServerRelativeUrl -TargetServerRelativeUrl $resolvedPath)) {
            $errorLabel.Text = "Destination path must stay within the connected site."
            return
        }

        try {
            $targetLibrary = Get-PaneLibraryForServerRelativeUrl -Pane $DestinationPane -ServerRelativeUrl $resolvedPath
            if (-not $targetLibrary) {
                $targetLibrary = Get-PaneLibraryForServerRelativeUrl -Pane $DestinationPane -ServerRelativeUrl $resolvedPath -RefreshLibraries
            }
        } catch {
            $errorLabel.Text = "Could not validate destination: {0}" -f $_.Exception.Message
            Write-DebugLog -Message ("Copy dialog library validation failed: {0}" -f $_.Exception.ToString()) -Level "WARN"
            return
        }

        if (-not $targetLibrary) {
            $errorLabel.Text = "Destination path must point to a visible document library or one of its folders."
            return
        }

        $dialog.Tag = [PSCustomObject]@{
            DestinationFolderUrl = $resolvedPath
            DestinationPathDisplay = $resolvedPath
        }
        $dialog.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $dialog.Close()
    })

    [void]$buttonsPanel.Controls.Add($copyButton)
    [void]$buttonsPanel.Controls.Add($cancelButton)

    [void]$layout.Controls.Add($summaryLabel, 0, 0)
    [void]$layout.Controls.Add($siteLabel, 0, 1)
    [void]$layout.Controls.Add($pathTextBox, 0, 2)
    [void]$layout.Controls.Add($errorLabel, 0, 3)
    [void]$layout.Controls.Add($buttonsPanel, 0, 4)
    [void]$dialog.Controls.Add($layout)

    $dialog.AcceptButton = $copyButton
    $dialog.CancelButton = $cancelButton
    $dialog.Add_Shown({
        $pathTextBox.Focus() | Out-Null
        $pathTextBox.SelectAll()
    })

    [void]$dialog.ShowDialog($script:Form)
    if ($dialog.DialogResult -eq [System.Windows.Forms.DialogResult]::OK -and $dialog.Tag) {
        return $dialog.Tag
    }

    return $null
}

function Update-ProgressDisplay {
    param(
        [int]$Processed,
        [int]$Total,
        [string]$Message
    )

    if ($Total -lt 1) {
        $Total = 1
    }

    $script:Controls.ProgressBar.Maximum = $Total
    $script:Controls.ProgressBar.Value = [Math]::Min($Processed, $Total)
    $script:Controls.ProgressCountLabel.Text = "{0}/{1}" -f $Processed, $Total
    Set-GlobalStatus -Message $Message
    [System.Windows.Forms.Application]::DoEvents()
}

function Write-TransferReport {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ReportPath,
        [Parameter(Mandatory = $true)]
        $SourcePane,
        [Parameter(Mandatory = $true)]
        $DestinationPane,
        [Parameter(Mandatory = $true)]
        [string]$DestinationPathDisplay,
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[string]]$Copied,
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[string]]$Skipped,
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[string]]$Failed,
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[string]]$FailureDetails,
        [string]$Outcome = "Completed"
    )

    Ensure-Directory -Path (Split-Path -Path $ReportPath -Parent)

    $lines = New-Object "System.Collections.Generic.List[string]"

    $lines.Add("SharePoint File Manager Report")
    $lines.Add("==============================")
    $lines.Add("Date/Time   : {0}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"))
    $lines.Add("Operator    : {0}" -f $SourcePane.State.FriendlyLoginName)
    $lines.Add("Source Pane : {0}" -f $SourcePane.State.Role)
    $lines.Add("Source      : {0}" -f $SourcePane.State.SiteUrl)
    $lines.Add("Source Path : {0}" -f (Get-PaneDisplayPath -Pane $SourcePane))
    $lines.Add("Target Pane : {0}" -f $DestinationPane.State.Role)
    $lines.Add("Destination : {0}" -f $DestinationPane.State.SiteUrl)
    $lines.Add("Dest Path   : {0}" -f $DestinationPathDisplay)
    $lines.Add("Outcome     : {0}" -f $Outcome)
    $lines.Add("")

    $lines.Add("Files copied ({0})" -f $Copied.Count)
    $lines.Add("----------------------------------------")
    if ($Copied.Count -gt 0) {
        foreach ($entry in $Copied) {
            $lines.Add("  $entry")
        }
    } else {
        $lines.Add("  (none)")
    }
    $lines.Add("")

    $lines.Add("Files skipped ({0})" -f $Skipped.Count)
    $lines.Add("----------------------------------------")
    if ($Skipped.Count -gt 0) {
        foreach ($entry in $Skipped) {
            $lines.Add("  $entry")
        }
    } else {
        $lines.Add("  (none)")
    }
    $lines.Add("")

    $lines.Add("Failures ({0})" -f $Failed.Count)
    $lines.Add("----------------------------------------")
    if ($FailureDetails.Count -gt 0) {
        foreach ($entry in $FailureDetails) {
            $lines.Add("  $entry")
        }
    } else {
        $lines.Add("  (none)")
    }

    [System.IO.File]::WriteAllLines($ReportPath, $lines, [System.Text.Encoding]::UTF8)
}

function Process-CopyTaskUiQueue {
    param(
        [Parameter(Mandatory = $true)]
        $Task
    )

    while ($Task.EventQueue.Count -gt 0) {
        $event = $Task.EventQueue.Dequeue()
        switch ($event.Type) {
            "Progress" {
                Update-ProgressDisplay -Processed ([int]$event.Data.Processed) -Total ([int]$event.Data.Total) -Message ([string]$event.Data.Message)
            }
            "Log" {
                Write-DebugLog -Message ([string]$event.Data.Message) -Level ([string]$event.Data.Level)
            }
        }
    }
}

function Complete-CopyTask {
    param(
        [Parameter(Mandatory = $true)]
        $Task,
        $WorkerResults,
        [string]$WorkerError
    )

    Process-CopyTaskUiQueue -Task $Task

    $result = $null
    if ($WorkerResults -and $WorkerResults.Count -gt 0) {
        $result = $WorkerResults[0]
    }

    if (-not $result) {
        $result = [PSCustomObject]@{
            Copied = @()
            Skipped = @()
            Failed = @()
            FailureDetails = @()
            WasCancelled = $false
            FatalError = $WorkerError
            ProcessedFiles = 0
            TotalFiles = 0
        }
    }

    $copied = New-Object "System.Collections.Generic.List[string]"
    $skipped = New-Object "System.Collections.Generic.List[string]"
    $failed = New-Object "System.Collections.Generic.List[string]"
    $failureDetails = New-Object "System.Collections.Generic.List[string]"
    foreach ($entry in @($result.Copied)) { $copied.Add([string]$entry) }
    foreach ($entry in @($result.Skipped)) { $skipped.Add([string]$entry) }
    foreach ($entry in @($result.Failed)) { $failed.Add([string]$entry) }
    foreach ($entry in @($result.FailureDetails)) { $failureDetails.Add([string]$entry) }

    if ($WorkerError) {
        $result | Add-Member -NotePropertyName FatalError -NotePropertyValue $WorkerError -Force
    }

    if ($result.FatalError) {
        $failed.Add("[session]")
        $failureDetails.Add([string]$result.FatalError)
    }

    $outcome = if ($result.FatalError) {
        "Aborted"
    } elseif ($result.WasCancelled) {
        "Cancelled"
    } else {
        "Completed"
    }

    $reportWritten = $true
    try {
        Write-TransferReport -ReportPath $Task.ReportPath -SourcePane $Task.SourcePane -DestinationPane $Task.DestinationPane -DestinationPathDisplay $Task.DestinationPathDisplay -Copied $copied -Skipped $skipped -Failed $failed -FailureDetails $failureDetails -Outcome $outcome
    } catch {
        Write-DebugLog -Message ("Failed to write transfer report: {0}" -f $_.Exception.Message) -Level "ERROR"
        $reportWritten = $false
    }

    try {
        if ($Task.PowerShell) {
            $Task.PowerShell.Dispose()
        }
    } catch {
        Write-DebugLog -Message ("Copy task PowerShell dispose failed: {0}" -f $_.Exception.Message) -Level "WARN"
    }

    try {
        if ($Task.Timer) {
            $Task.Timer.Dispose()
        }
    } catch {
        Write-DebugLog -Message ("Copy task timer dispose failed: {0}" -f $_.Exception.Message) -Level "WARN"
    }

    try {
        if ($Task.PromptState -and $Task.PromptState.Event) {
            $Task.PromptState.Event.Dispose()
        }
    } catch {
        Write-DebugLog -Message ("Copy task prompt event dispose failed: {0}" -f $_.Exception.Message) -Level "WARN"
    }

    $script:CopyTask = $null
    $script:CopyInProgress = $false
    Evaluate-UiState

    $destinationSyncFailed = $false
    $destinationTargetUrl = Normalize-ServerRelativeUrl -Url $Task.DestinationFolderUrl
    $currentDestinationUrl = Normalize-ServerRelativeUrl -Url $Task.DestinationPane.State.CurrentFolderUrl

    try {
        if ($Task.DestinationPane.State.BrowserMode -eq "Folder" -and -not $destinationTargetUrl.Equals($currentDestinationUrl, [System.StringComparison]::OrdinalIgnoreCase)) {
            Write-DebugLog -Message ("Navigating {0} pane to copy target '{1}'." -f $Task.DestinationPane.State.Role, $destinationTargetUrl)
            Set-PaneBusy -Pane $Task.DestinationPane -IsBusy $true
            try {
                Navigate-PaneToFolder -Pane $Task.DestinationPane -FolderServerRelativeUrl $destinationTargetUrl
            } finally {
                Set-PaneBusy -Pane $Task.DestinationPane -IsBusy $false
                Evaluate-UiState
            }
        } else {
            Refresh-PaneLocation -Pane $Task.DestinationPane
        }
    } catch {
        $destinationSyncFailed = $true
        Write-DebugLog -Message ("Could not open destination target '{0}' in the {1} pane after copy: {2}" -f $destinationTargetUrl, $Task.DestinationPane.State.Role, $_.Exception.Message) -Level "WARN"
        $refreshSucceeded = Refresh-PaneLocation -Pane $Task.DestinationPane
        if (-not $refreshSucceeded) {
            Write-DebugLog -Message ("Destination pane refresh also failed after copy for target '{0}'." -f $destinationTargetUrl) -Level "ERROR"
            Reset-PaneState -Pane $Task.DestinationPane
            Update-LoginComparisonWarning
            Evaluate-UiState
            [System.Windows.Forms.MessageBox]::Show(
                "Destination pane lost synchronization after copy. Reconnect to continue.",
                "Pane Out Of Sync",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
        }
    }

    $direction = "{0} -> {1}" -f $Task.SourcePane.State.Role.ToUpperInvariant(), $Task.DestinationPane.State.Role.ToUpperInvariant()
    $summary = if ($result.FatalError) {
        "Copy $direction failed before completion. Copied: $($copied.Count), Skipped: $($skipped.Count), Failed: $($failed.Count)"
    } elseif ($result.WasCancelled) {
        "Copy $direction cancelled. Copied: $($copied.Count), Skipped: $($skipped.Count), Failed: $($failed.Count)"
    } else {
        "Copy $direction complete. Copied: $($copied.Count), Skipped: $($skipped.Count), Failed: $($failed.Count)"
    }

    if ($destinationSyncFailed) {
        $summary = "{0} Destination pane could not open the exact target automatically." -f $summary
    }

    $summaryLevel = if ($failed.Count -gt 0 -or $result.FatalError -or $destinationSyncFailed) { "WARN" } else { "INFO" }
    Set-GlobalStatus -Message $summary -Level $summaryLevel -Log
    Update-ProgressDisplay -Processed ([Math]::Max([int]$result.ProcessedFiles, 0)) -Total ([Math]::Max([int]$result.TotalFiles, 1)) -Message $summary

    $reportLine = if ($reportWritten) {
        "Report: {0}" -f $Task.ReportPath
    } elseif ($script:DebugLogEnabled) {
        "Report could not be written. See {0}." -f $script:DebugLogPath
    } else {
        "Report could not be written."
    }
    [System.Windows.Forms.MessageBox]::Show(
        ("{0}`r`n`r`n{1}" -f $summary, $reportLine),
        "Transfer Summary",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information
    ) | Out-Null
}

function Process-CopyTaskTick {
    if (-not $script:CopyTask) {
        return
    }

    $task = $script:CopyTask
    Process-CopyTaskUiQueue -Task $task

    if ($task.PromptState.Pending -and -not $task.PromptVisible) {
        $task.PromptVisible = $true
        try {
            $request = $task.PromptState.Pending
            try {
                $decision = Show-OverwriteDialog -FileName ([string]$request.FileName) -DestinationFolder ([string]$request.DestinationFolder)
            } catch {
                Write-DebugLog -Message ("Overwrite dialog failed: {0}" -f $_.Exception.Message) -Level "ERROR"
                $decision = "Cancel"
                $task.CancelState.Requested = $true
            }
            if ($decision -eq "Cancel") {
                $task.CancelState.Requested = $true
                $task.PromptState.Result = "Cancel"
            } else {
                $task.PromptState.Result = $decision
            }
            $task.PromptState.Pending = $null
        } finally {
            try { $task.PromptState.Event.Set() | Out-Null } catch { }
            $task.PromptVisible = $false
        }
    }

    if (-not $task.Handle.IsCompleted) {
        return
    }

    $task.Timer.Stop()
    Process-CopyTaskUiQueue -Task $task

    $workerResults = $null
    $workerError = $null

    try {
        $workerResults = $task.PowerShell.EndInvoke($task.Handle)
    } catch {
        $workerError = $_.Exception.Message
        Write-DebugLog -Message ("Copy worker failed: {0}" -f $_.Exception.ToString()) -Level "ERROR"
    }

    Complete-CopyTask -Task $task -WorkerResults $workerResults -WorkerError $workerError
}

function Start-CopyTask {
    param(
        [Parameter(Mandatory = $true)]
        $SourcePane,
        [Parameter(Mandatory = $true)]
        $DestinationPane,
        [Parameter(Mandatory = $true)]
        [string]$DestinationFolderUrl,
        [Parameter(Mandatory = $true)]
        [string]$DestinationPathDisplay,
        [Parameter(Mandatory = $true)]
        $SelectedRows
    )

    $sessionStamp = Get-Date -Format "yyyy-MM-dd_HHmmss"
    $sessionTempPath = Join-Path $script:TempSessionsPath $sessionStamp
    $reportPath = Join-Path $script:ReportsPath ("TransferReport_{0}.txt" -f $sessionStamp)
    $eventQueue = [System.Collections.Queue]::Synchronized((New-Object System.Collections.Queue))
    $promptState = [hashtable]::Synchronized(@{
        Pending = $null
        Result = $null
        Event = New-Object System.Threading.AutoResetEvent($false)
    })
    $cancelState = [hashtable]::Synchronized(@{
        Requested = $false
    })

    $workerScript = @'
param(
    $RequiredPnPVersion,
    $SourceConnection,
    $SourceSiteServerRelativeUrl,
    $DestinationConnection,
    $DestinationSiteServerRelativeUrl,
    $DestinationCurrentFolderUrl,
    $SelectedRows,
    $SessionTempPath,
    $EventQueue,
    $PromptState,
    $CancelState
)

$ErrorActionPreference = "Stop"
Import-Module PnP.PowerShell -RequiredVersion $RequiredPnPVersion -Force -ErrorAction Stop

function Ensure-Directory {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) {
        New-Item -ItemType Directory -Path $Path -Force | Out-Null
    }
}

function Normalize-ServerRelativeUrl {
    param([string]$Url)
    if ([string]::IsNullOrWhiteSpace($Url)) {
        return "/"
    }

    $normalized = $Url.Trim()
    if (-not $normalized.StartsWith("/")) {
        $normalized = "/$normalized"
    }

    if ($normalized.Length -gt 1) {
        $normalized = $normalized.TrimEnd("/")
    }

    return $normalized
}

function Join-ServerRelativeUrl {
    param(
        [string]$BaseUrl,
        [string]$ChildPath
    )

    $base = Normalize-ServerRelativeUrl -Url $BaseUrl
    if ([string]::IsNullOrWhiteSpace($ChildPath)) {
        return $base
    }

    foreach ($segment in ($ChildPath.Trim("/") -split "/")) {
        if ([string]::IsNullOrWhiteSpace($segment)) {
            continue
        }

        if ($base -eq "/") {
            $base = "/$segment"
        } else {
            $base = "$base/$segment"
        }
    }

    return $base
}

function Convert-ServerRelativeToSiteRelativeUrl {
    param(
        [string]$WebServerRelativeUrl,
        [string]$ServerRelativeUrl
    )

    $webRoot = Normalize-ServerRelativeUrl -Url $WebServerRelativeUrl
    $target = Normalize-ServerRelativeUrl -Url $ServerRelativeUrl

    if ($webRoot -eq "/") {
        return $target.TrimStart("/")
    }

    if ($target.Equals($webRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
        return ""
    }

    if ($target.StartsWith("$webRoot/", [System.StringComparison]::OrdinalIgnoreCase)) {
        return $target.Substring($webRoot.Length + 1)
    }

    return $target.TrimStart("/")
}

function Get-RelativePathFromServerRelativeUrl {
    param(
        [string]$BaseUrl,
        [string]$ChildUrl
    )

    $base = Normalize-ServerRelativeUrl -Url $BaseUrl
    $child = Normalize-ServerRelativeUrl -Url $ChildUrl

    if ($child.Equals($base, [System.StringComparison]::OrdinalIgnoreCase)) {
        return ""
    }

    if ($child.StartsWith("$base/", [System.StringComparison]::OrdinalIgnoreCase)) {
        return $child.Substring($base.Length + 1)
    }

    return $child.TrimStart("/")
}

function Convert-ForwardSlashPathToLocal {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) {
        return ""
    }

    return ($Path.Trim("/") -replace "/", [System.IO.Path]::DirectorySeparatorChar)
}

function Get-ParentRelativePath {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) {
        return ""
    }

    $trimmed = $Path.Trim("/")
    $index = $trimmed.LastIndexOf("/")
    if ($index -lt 0) {
        return ""
    }

    return $trimmed.Substring(0, $index)
}

function Test-ErrorIndicatesMissingFile {
    param($Exception)

    if (-not $Exception) {
        return $false
    }

    if ($Exception.GetType().Name -eq "ResourceNotFoundException") {
        return $true
    }

    return ([string]$Exception.Message) -match "(?i)(does not exist|could not be found|file not found|FileNotFound)"
}

function Get-SharePointObjectPropertyValue {
    param(
        $Object,
        [string[]]$PropertyNames
    )

    foreach ($propertyName in $PropertyNames) {
        if ($Object -and $Object.PSObject.Properties.Name -contains $propertyName) {
            return $Object.$propertyName
        }
    }

    return $null
}

function Get-SharePointObjectServerRelativeUrl {
    param($Object)

    $value = Get-SharePointObjectPropertyValue -Object $Object -PropertyNames @("ServerRelativeUrl")
    if ($value) {
        return $value
    }

    $serverRelativePath = Get-SharePointObjectPropertyValue -Object $Object -PropertyNames @("ServerRelativePath")
    if ($serverRelativePath -and $serverRelativePath.DecodedUrl) {
        return $serverRelativePath.DecodedUrl
    }

    return $null
}

function Get-SharePointObjectName {
    param($Object)
    return Get-SharePointObjectPropertyValue -Object $Object -PropertyNames @("Name")
}

function Emit-Event {
    param(
        [string]$Type,
        $Data
    )

    $EventQueue.Enqueue([PSCustomObject]@{
        Type = $Type
        Data = $Data
    })
}

function Emit-Progress {
    param(
        [int]$Processed,
        [int]$Total,
        [string]$Message
    )

    Emit-Event -Type "Progress" -Data ([PSCustomObject]@{
        Processed = $Processed
        Total = $Total
        Message = $Message
    })
}

function Emit-Log {
    param(
        [string]$Message,
        [string]$Level = "INFO"
    )

    Emit-Event -Type "Log" -Data ([PSCustomObject]@{
        Message = $Message
        Level = $Level
    })
}

function New-FolderWorkItem {
    param(
        [string]$DestinationFolderUrl,
        [string]$DisplayPath
    )

    return [PSCustomObject]@{
        ItemKind = "Folder"
        DestinationFolderUrl = (Normalize-ServerRelativeUrl -Url $DestinationFolderUrl)
        DisplayPath = $DisplayPath
    }
}

function New-FileWorkItem {
    param(
        [string]$SourceFileUrl,
        [string]$DestinationFolderUrl,
        [string]$RelativePath,
        [string]$DisplayPath,
        [string]$FileName
    )

    return [PSCustomObject]@{
        ItemKind = "File"
        SourceFileUrl = (Normalize-ServerRelativeUrl -Url $SourceFileUrl)
        DestinationFolderUrl = (Normalize-ServerRelativeUrl -Url $DestinationFolderUrl)
        RelativePath = $RelativePath
        DisplayPath = $DisplayPath
        FileName = $FileName
    }
}

function Add-UniqueWorkItem {
    param(
        [hashtable]$Seen,
        [System.Collections.Generic.List[object]]$List,
        [string]$Key,
        $Item
    )

    if (-not $Seen.ContainsKey($Key)) {
        $Seen[$Key] = $true
        $List.Add($Item)
    }
}

function Expand-SelectionToWorkItems {
    $folderItems = New-Object "System.Collections.Generic.List[object]"
    $fileItems = New-Object "System.Collections.Generic.List[object]"
    $expansionFailures = New-Object "System.Collections.Generic.List[object]"
    $seenFolders = @{}
    $seenFiles = @{}

    foreach ($selected in $SelectedRows) {
        try {
            if ($selected.Kind -eq "File") {
                Add-UniqueWorkItem -Seen $seenFiles -List $fileItems -Key $selected.ServerRelativeUrl.ToLowerInvariant() -Item (
                    New-FileWorkItem -SourceFileUrl $selected.ServerRelativeUrl -DestinationFolderUrl $DestinationCurrentFolderUrl -RelativePath $selected.DisplayName -DisplayPath $selected.DisplayName -FileName $selected.DisplayName
                )
                continue
            }

            if ($selected.Kind -ne "Folder") {
                continue
            }

            $selectedFolderUrl = Normalize-ServerRelativeUrl -Url $selected.ServerRelativeUrl
            $destRoot = Join-ServerRelativeUrl -BaseUrl $DestinationCurrentFolderUrl -ChildPath $selected.DisplayName

            Add-UniqueWorkItem -Seen $seenFolders -List $folderItems -Key $destRoot.ToLowerInvariant() -Item (
                New-FolderWorkItem -DestinationFolderUrl $destRoot -DisplayPath $selected.DisplayName
            )

            $siteRelativeFolder = Convert-ServerRelativeToSiteRelativeUrl -WebServerRelativeUrl $SourceSiteServerRelativeUrl -ServerRelativeUrl $selectedFolderUrl
            $subFolders = @(Get-PnPFolderItem -FolderSiteRelativeUrl $siteRelativeFolder -ItemType Folder -Recursive -Connection $SourceConnection -ErrorAction Stop)
            $files = @(Get-PnPFolderItem -FolderSiteRelativeUrl $siteRelativeFolder -ItemType File -Recursive -Connection $SourceConnection -ErrorAction Stop)

            foreach ($subFolder in $subFolders) {
                $subFolderUrl = Normalize-ServerRelativeUrl -Url (Get-SharePointObjectServerRelativeUrl -Object $subFolder)
                $relativeFolderPath = Get-RelativePathFromServerRelativeUrl -BaseUrl $selectedFolderUrl -ChildUrl $subFolderUrl
                if ([string]::IsNullOrWhiteSpace($relativeFolderPath)) {
                    continue
                }

                $destinationFolderUrl = Join-ServerRelativeUrl -BaseUrl $destRoot -ChildPath $relativeFolderPath
                Add-UniqueWorkItem -Seen $seenFolders -List $folderItems -Key $destinationFolderUrl.ToLowerInvariant() -Item (
                    New-FolderWorkItem -DestinationFolderUrl $destinationFolderUrl -DisplayPath ("{0}/{1}" -f $selected.DisplayName, $relativeFolderPath)
                )
            }

            foreach ($file in $files) {
                $fileUrl = Normalize-ServerRelativeUrl -Url (Get-SharePointObjectServerRelativeUrl -Object $file)
                $relativeFilePath = Get-RelativePathFromServerRelativeUrl -BaseUrl $selectedFolderUrl -ChildUrl $fileUrl
                $relativeParent = Get-ParentRelativePath -Path $relativeFilePath
                $destinationFolderUrl = $destRoot
                if (-not [string]::IsNullOrWhiteSpace($relativeParent)) {
                    $destinationFolderUrl = Join-ServerRelativeUrl -BaseUrl $destRoot -ChildPath $relativeParent
                }

                Add-UniqueWorkItem -Seen $seenFiles -List $fileItems -Key $fileUrl.ToLowerInvariant() -Item (
                    New-FileWorkItem -SourceFileUrl $fileUrl -DestinationFolderUrl $destinationFolderUrl -RelativePath ("{0}/{1}" -f $selected.DisplayName, $relativeFilePath) -DisplayPath ("{0}/{1}" -f $selected.DisplayName, $relativeFilePath) -FileName (Get-SharePointObjectName -Object $file)
                )
            }
        } catch {
            Emit-Log -Message ("Could not expand '{0}': {1}" -f $selected.DisplayName, $_.Exception.ToString()) -Level "ERROR"
            $expansionFailures.Add([PSCustomObject]@{
                DisplayName = $selected.DisplayName
                Reason = $_.Exception.Message
            })
        }
    }

    return [PSCustomObject]@{
        FolderItems = $folderItems
        FileItems = $fileItems
        ExpansionFailures = $expansionFailures
    }
}

function Ensure-DestinationFolderExistsInternal {
    param([string]$FolderServerRelativeUrl)

    $folderUrl = Normalize-ServerRelativeUrl -Url $FolderServerRelativeUrl
    $siteRelativePath = Convert-ServerRelativeToSiteRelativeUrl -WebServerRelativeUrl $DestinationSiteServerRelativeUrl -ServerRelativeUrl $folderUrl
    if ([string]::IsNullOrWhiteSpace($siteRelativePath)) {
        return
    }

    Resolve-PnPFolder -SiteRelativePath $siteRelativePath -Connection $DestinationConnection -ErrorAction Stop | Out-Null
}

function Test-DestinationFileExistsInternal {
    param([string]$FileServerRelativeUrl)

    try {
        $null = Get-PnPFile -Url $FileServerRelativeUrl -AsFileObject -Connection $DestinationConnection -ErrorAction Stop
        return $true
    } catch {
        if (Test-ErrorIndicatesMissingFile -Exception $_.Exception) {
            return $false
        }

        throw
    }
}

$copied = New-Object "System.Collections.Generic.List[string]"
$skipped = New-Object "System.Collections.Generic.List[string]"
$failed = New-Object "System.Collections.Generic.List[string]"
$failureDetails = New-Object "System.Collections.Generic.List[string]"
$blockedFolders = New-Object "System.Collections.Generic.List[object]"
$conflictPolicy = "Prompt"
$processedFiles = 0
$totalFiles = 0
$cancelled = $false
$fatalError = $null

try {
    Ensure-Directory -Path $SessionTempPath
    Emit-Progress -Processed 0 -Total 1 -Message "Preparing copy session..."

    $workPlan = Expand-SelectionToWorkItems
    foreach ($failure in $workPlan.ExpansionFailures) {
        $failed.Add($failure.DisplayName)
        $failureDetails.Add("{0} -- expansion failed: {1}" -f $failure.DisplayName, $failure.Reason)
    }
    $totalFiles = [Math]::Max($workPlan.FileItems.Count, 1)
    Emit-Progress -Processed 0 -Total $totalFiles -Message ("Prepared {0} file(s) for copy." -f $workPlan.FileItems.Count)
    Emit-Log -Message ("Copy session started. Selected rows: {0}, file work items: {1}, folder work items: {2}" -f $SelectedRows.Count, $workPlan.FileItems.Count, $workPlan.FolderItems.Count)

    foreach ($folderItem in ($workPlan.FolderItems | Sort-Object -Property @{ Expression = { $_.DestinationFolderUrl.Length } })) {
        if ($CancelState.Requested) {
            $cancelled = $true
            break
        }

        try {
            Ensure-DestinationFolderExistsInternal -FolderServerRelativeUrl $folderItem.DestinationFolderUrl
        } catch {
            $blockedFolders.Add([PSCustomObject]@{
                FolderUrl = $folderItem.DestinationFolderUrl
                Reason = $_.Exception.Message
            })
            $failed.Add($folderItem.DisplayPath)
            $failureDetails.Add("{0} (folder) -- {1}" -f $folderItem.DisplayPath, $_.Exception.Message)
            Emit-Log -Message ("Failed to prepare destination folder '{0}': {1}" -f $folderItem.DestinationFolderUrl, $_.Exception.Message) -Level "ERROR"
        }
    }

    foreach ($fileItem in $workPlan.FileItems) {
        if ($CancelState.Requested) {
            $cancelled = $true
            break
        }

        $destinationFolderUrl = Normalize-ServerRelativeUrl -Url $fileItem.DestinationFolderUrl
        $destinationFileUrl = Join-ServerRelativeUrl -BaseUrl $destinationFolderUrl -ChildPath $fileItem.FileName
        $destinationFolderSiteRelative = Convert-ServerRelativeToSiteRelativeUrl -WebServerRelativeUrl $DestinationSiteServerRelativeUrl -ServerRelativeUrl $destinationFolderUrl
        $blockedFolder = $null

        foreach ($candidate in $blockedFolders) {
            if ($destinationFolderUrl.Equals($candidate.FolderUrl, [System.StringComparison]::OrdinalIgnoreCase) -or $destinationFolderUrl.StartsWith(($candidate.FolderUrl + "/"), [System.StringComparison]::OrdinalIgnoreCase)) {
                $blockedFolder = $candidate
                break
            }
        }

        if ($blockedFolder) {
            $processedFiles++
            $failed.Add($fileItem.DisplayPath)
            $failureDetails.Add("{0} -- destination folder unavailable: {1}" -f $fileItem.DisplayPath, $blockedFolder.Reason)
            Emit-Progress -Processed $processedFiles -Total $totalFiles -Message ("Failed: {0}" -f $fileItem.DisplayPath)
            continue
        }

        try {
            Ensure-DestinationFolderExistsInternal -FolderServerRelativeUrl $destinationFolderUrl

            if (Test-DestinationFileExistsInternal -FileServerRelativeUrl $destinationFileUrl) {
                if ($conflictPolicy -eq "Prompt") {
                    $PromptState.Result = $null
                    $PromptState.Event.Reset()
                    $PromptState.Pending = [PSCustomObject]@{
                        FileName = $fileItem.FileName
                        DestinationFolder = $destinationFolderUrl
                    }
                    while (-not $PromptState.Event.WaitOne(500)) {
                        if ($CancelState.Requested) { break }
                    }
                    if ($CancelState.Requested) {
                        $cancelled = $true
                        break
                    }
                    $decision = [string]$PromptState.Result

                    if ($decision -eq "Cancel") {
                        $cancelled = $true
                        break
                    } elseif ($decision -eq "OverwriteAll") {
                        $conflictPolicy = "OverwriteAll"
                    } elseif ($decision -eq "SkipAll") {
                        $conflictPolicy = "SkipAll"
                        $skipped.Add($fileItem.DisplayPath)
                        $processedFiles++
                        Emit-Progress -Processed $processedFiles -Total $totalFiles -Message ("Skipped: {0}" -f $fileItem.DisplayPath)
                        continue
                    } elseif ($decision -eq "Skip") {
                        $skipped.Add($fileItem.DisplayPath)
                        $processedFiles++
                        Emit-Progress -Processed $processedFiles -Total $totalFiles -Message ("Skipped: {0}" -f $fileItem.DisplayPath)
                        continue
                    }
                } elseif ($conflictPolicy -eq "SkipAll") {
                    $skipped.Add($fileItem.DisplayPath)
                    $processedFiles++
                    Emit-Progress -Processed $processedFiles -Total $totalFiles -Message ("Skipped: {0}" -f $fileItem.DisplayPath)
                    continue
                }
            }

            $localRelativeParent = Convert-ForwardSlashPathToLocal -Path (Get-ParentRelativePath -Path $fileItem.RelativePath)
            $localFolderPath = $SessionTempPath
            if (-not [string]::IsNullOrWhiteSpace($localRelativeParent)) {
                $localFolderPath = Join-Path $SessionTempPath $localRelativeParent
            }

            Ensure-Directory -Path $localFolderPath
            Emit-Progress -Processed $processedFiles -Total $totalFiles -Message ("Downloading: {0}" -f $fileItem.DisplayPath)
            Get-PnPFile -Url $fileItem.SourceFileUrl -Path $localFolderPath -Filename $fileItem.FileName -AsFile -Force -Connection $SourceConnection -ErrorAction Stop

            $localFilePath = Join-Path $localFolderPath $fileItem.FileName
            Emit-Progress -Processed $processedFiles -Total $totalFiles -Message ("Uploading: {0}" -f $fileItem.DisplayPath)
            Add-PnPFile -Path $localFilePath -Folder $destinationFolderSiteRelative -Connection $DestinationConnection -ErrorAction Stop | Out-Null
            Remove-Item -LiteralPath $localFilePath -Force -ErrorAction SilentlyContinue

            $copied.Add($fileItem.DisplayPath)
            $processedFiles++
            Emit-Progress -Processed $processedFiles -Total $totalFiles -Message ("Copied: {0}" -f $fileItem.DisplayPath)
            Emit-Log -Message ("Copied '{0}' to '{1}'." -f $fileItem.SourceFileUrl, $destinationFileUrl)
        } catch {
            $processedFiles++
            $failed.Add($fileItem.DisplayPath)
            $failureDetails.Add("{0} -- {1}" -f $fileItem.DisplayPath, $_.Exception.Message)
            Emit-Progress -Processed $processedFiles -Total $totalFiles -Message ("Failed: {0}" -f $fileItem.DisplayPath)
            Emit-Log -Message ("Failed '{0}': {1}" -f $fileItem.DisplayPath, $_.Exception.Message) -Level "ERROR"
        }
    }

    if ($CancelState.Requested) {
        $cancelled = $true
    }
} catch {
    $fatalError = $_.Exception.Message
    Emit-Log -Message ("Copy session failed during preparation: {0}" -f $_.Exception.ToString()) -Level "ERROR"
} finally {
    try {
        Remove-Item -LiteralPath $SessionTempPath -Recurse -Force -ErrorAction SilentlyContinue
    } catch {
        Emit-Log -Message ("Could not remove temp session folder '{0}': {1}" -f $SessionTempPath, $_.Exception.Message) -Level "WARN"
    }
}

return [PSCustomObject]@{
    Copied = @($copied.ToArray())
    Skipped = @($skipped.ToArray())
    Failed = @($failed.ToArray())
    FailureDetails = @($failureDetails.ToArray())
    WasCancelled = $cancelled
    FatalError = $fatalError
    ProcessedFiles = $processedFiles
    TotalFiles = $totalFiles
}
'@

    try {
        Ensure-Directory -Path $script:ReportsPath
        Write-DebugLog -Message ("Starting copy session {0} -> {1}. Selected rows: {2}. DestinationPath={3}" -f $SourcePane.State.Role, $DestinationPane.State.Role, $SelectedRows.Count, $DestinationFolderUrl)

        $worker = [powershell]::Create()
        $null = $worker.AddScript($workerScript)
        $null = $worker.AddArgument($script:RequiredPnPVersion)
        $null = $worker.AddArgument($SourcePane.State.Connection)
        $null = $worker.AddArgument($SourcePane.State.SiteServerRelativeUrl)
        $null = $worker.AddArgument($DestinationPane.State.Connection)
        $null = $worker.AddArgument($DestinationPane.State.SiteServerRelativeUrl)
        $null = $worker.AddArgument($DestinationFolderUrl)
        $null = $worker.AddArgument(@($SelectedRows))
        $null = $worker.AddArgument($sessionTempPath)
        $null = $worker.AddArgument($eventQueue)
        $null = $worker.AddArgument($promptState)
        $null = $worker.AddArgument($cancelState)

        $handle = $worker.BeginInvoke()
        $timer = New-Object System.Windows.Forms.Timer
        $timer.Interval = 150

        $script:CopyTask = @{
            PowerShell = $worker
            Handle = $handle
            Timer = $timer
            EventQueue = $eventQueue
            PromptState = $promptState
            CancelState = $cancelState
            ReportPath = $reportPath
            SourcePane = $SourcePane
            DestinationPane = $DestinationPane
            DestinationFolderUrl = $DestinationFolderUrl
            DestinationPathDisplay = $DestinationPathDisplay
            PromptVisible = $false
        }

        $timer.Add_Tick({ Process-CopyTaskTick })

        $script:CopyInProgress = $true
        Evaluate-UiState
        Update-ProgressDisplay -Processed 0 -Total 1 -Message "Preparing copy session..."
        $timer.Start()
    } catch {
        if ($worker) {
            try {
                $worker.Dispose()
            } catch {
                Write-DebugLog -Message ("Copy worker dispose failed after start error: {0}" -f $_.Exception.Message) -Level "WARN"
            }
        }

        if ($promptState -and $promptState.Event) {
            try {
                $promptState.Event.Dispose()
            } catch {
                Write-DebugLog -Message ("Copy prompt event dispose failed after start error: {0}" -f $_.Exception.Message) -Level "WARN"
            }
        }

        [System.Windows.Forms.MessageBox]::Show(
            $_.Exception.Message,
            "Could Not Start Copy",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
    }
}

function Invoke-CopySelectedItems {
    if ($script:CopyInProgress) {
        return
    }

    $copyContext = Get-CopyPanePair
    $sourcePane = $copyContext.SourcePane
    $destinationPane = $copyContext.DestinationPane

    if ($sourcePane.State.BrowserMode -ne "Folder" -or $destinationPane.State.BrowserMode -ne "Folder") {
        [System.Windows.Forms.MessageBox]::Show(
            "Open folders in both panes before copying.",
            "Copy Not Ready",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        ) | Out-Null
        return
    }

    $selectedRows = Get-SelectedPaneMetadata -Pane $sourcePane
    $copyableRows = Get-SelectedPaneMetadata -Pane $sourcePane -CopyableOnly

    if ($copyableRows.Count -lt 1) {
        $message = if ($selectedRows.Count -gt 0) {
            "Select a file or folder in the active {0} pane. Library and [..] rows cannot be copied." -f $sourcePane.State.Role.ToLowerInvariant()
        } else {
            "Select at least one file or folder in the active {0} pane." -f $sourcePane.State.Role.ToLowerInvariant()
        }

        [System.Windows.Forms.MessageBox]::Show(
            $message,
            "Nothing Selected",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        ) | Out-Null
        return
    }

    $copyOptions = Show-CopyDialog -SourcePane $sourcePane -DestinationPane $destinationPane -SelectedCount $copyableRows.Count
    if (-not $copyOptions) {
        Set-GlobalStatus -Message "Copy cancelled before start." -Level "INFO" -Log
        return
    }

    Write-DebugLog -Message ("Copy dialog confirmed. Source={0}, Destination={1}, TargetPath={2}, SelectedRows={3}" -f $sourcePane.State.Role, $destinationPane.State.Role, $copyOptions.DestinationFolderUrl, $copyableRows.Count)
    Start-CopyTask -SourcePane $sourcePane -DestinationPane $destinationPane -DestinationFolderUrl ([string]$copyOptions.DestinationFolderUrl) -DestinationPathDisplay ([string]$copyOptions.DestinationPathDisplay) -SelectedRows $copyableRows
}

function Start-UpgradeProcess {
    if (-not (Test-Path -LiteralPath $script:UpgradeScriptPath)) {
        [System.Windows.Forms.MessageBox]::Show(
            "Upgrade script not found.",
            "Update",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        ) | Out-Null
        return
    }

    try {
        Start-Process powershell.exe -WorkingDirectory $script:AppRoot -ArgumentList @(
            "-ExecutionPolicy", "Bypass",
            "-NoProfile",
            "-File", $script:UpgradeScriptPath
        ) | Out-Null
        Set-GlobalStatus -Message "Updater launched." -Level "INFO" -Log
    } catch {
        [System.Windows.Forms.MessageBox]::Show(
            $_.Exception.Message,
            "Could Not Start Updater",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
    }
}

function Complete-UpdateCheckTask {
    param(
        [Parameter(Mandatory = $true)]
        $Task
    )

    $workerResults = $null
    $workerError = $null

    try {
        $workerResults = $Task.PowerShell.EndInvoke($Task.Handle)
    } catch {
        $workerError = $_.Exception.Message
    }

    try {
        $Task.PowerShell.Dispose()
    } catch {
        Write-DebugLog -Message ("Update check PowerShell dispose failed: {0}" -f $_.Exception.Message) -Level "WARN"
    }

    try {
        $Task.Timer.Dispose()
    } catch {
        Write-DebugLog -Message ("Update check timer dispose failed: {0}" -f $_.Exception.Message) -Level "WARN"
    }

    $script:UpdateCheckTask = $null
    Evaluate-UiState

    if ($workerError) {
        $friendlyMessage = Get-FriendlyUpdateCheckMessage -ErrorText $workerError
        $is404 = [bool]($workerError -match "(404|Not Found)")
        $statusLevel = if ($is404) { "INFO" } else { "WARN" }

        if (-not $Task.Silent) {
            [System.Windows.Forms.MessageBox]::Show(
                $friendlyMessage,
                "Update Check Failed",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
        }

        if ($Task.Silent -and $is404) {
            Write-DebugLog -Message $friendlyMessage -Level "INFO"
        } else {
            Set-GlobalStatus -Message $friendlyMessage -Level $statusLevel -Log
        }
        return
    }

    $result = $null
    if ($workerResults -and $workerResults.Count -gt 0) {
        $result = $workerResults[0]
    }

    if (-not $result) {
        Set-GlobalStatus -Message "Update check returned no result." -Level "WARN" -Log
        return
    }

    if ($result.PSObject.Properties.Name -contains "Ok" -and -not $result.Ok) {
        $statusCode = $null
        if ($result.PSObject.Properties.Name -contains "StatusCode" -and $null -ne $result.StatusCode) {
            $statusCode = [int]$result.StatusCode
        }

        $errorType = [string]$result.ErrorType
        $errorText = [string]$result.ErrorText
        $webStatus = ""
        if ($result.PSObject.Properties.Name -contains "WebStatus") {
            $webStatus = [string]$result.WebStatus
        }

        $errorKind = $null
        if ($result.PSObject.Properties.Name -contains "ErrorKind") {
            $errorKind = [string]$result.ErrorKind
        }

        $statusMessage = $null
        $statusLevel = "WARN"

        if ($errorKind -eq "ManifestMalformed") {
            $statusMessage = "Update source returned an invalid manifest: {0}" -f $errorText
        } elseif ($statusCode -eq 404) {
            $statusMessage = "Update source is not yet published (404)."
            $statusLevel = "INFO"
        } elseif ($statusCode -in @(401, 403)) {
            $statusMessage = "Update source returned an auth error; check repo and branch in SPFileManager.Manifest.json."
            $statusLevel = "ERROR"
        } elseif ($statusCode -eq 429 -or $errorText -match "(?i)throttl|too many requests") {
            $statusMessage = "Update check is being throttled. Wait a moment and try again."
        } elseif ($null -eq $statusCode -and ($errorType -match "(?i)json|serialization|reader|parser" -or $errorText -match "(?i)json|unexpected character|invalid json")) {
            $statusMessage = "Update source returned invalid manifest data."
        } elseif ($null -eq $statusCode -and ($webStatus -match "(?i)nameresolutionfailure|connectfailure" -or $errorText -match "(?i)name resolution|could not resolve|no such host")) {
            $statusMessage = "Update check failed because the update host could not be reached."
        } elseif ($null -eq $statusCode -and ($webStatus -match "(?i)securechannelfailure|trustfailure" -or $errorText -match "(?i)ssl|tls|secure channel|trust relationship")) {
            $statusMessage = "Update check failed during TLS negotiation."
        } else {
            $statusMessage = "Update check failed: $errorText"
        }

        if (-not $Task.Silent) {
            [System.Windows.Forms.MessageBox]::Show(
                $statusMessage,
                "Update Check Failed",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
        }

        if ($Task.Silent -and $statusCode -eq 404) {
            Write-DebugLog -Message $statusMessage -Level "INFO"
        } else {
            Set-GlobalStatus -Message $statusMessage -Level $statusLevel -Log
        }
        return
    }

    $comparison = Compare-VersionStrings -LeftVersion $result.Version -RightVersion $script:Manifest.version
    if ($comparison -gt 0) {
        $message = "Update available: {0} -> {1}" -f $script:Manifest.version, $result.Version
        Set-GlobalStatus -Message $message -Level "WARN" -Log

        if (-not $Task.Silent) {
            $response = [System.Windows.Forms.MessageBox]::Show(
                "$message`r`n`r`nLaunch the updater now?",
                "Update Available",
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Information
            )

            if ($response -eq [System.Windows.Forms.DialogResult]::Yes) {
                Start-UpgradeProcess
            }
        }
    } elseif (-not $Task.Silent) {
        [System.Windows.Forms.MessageBox]::Show(
            "You are already running the latest version.",
            "No Updates",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        ) | Out-Null
        Set-GlobalStatus -Message "Already up to date." -Level "INFO" -Log
    }
}

function Process-UpdateCheckTaskTick {
    if (-not $script:UpdateCheckTask) {
        return
    }

    if (-not $script:UpdateCheckTask.Handle.IsCompleted) {
        return
    }

    $script:UpdateCheckTask.Timer.Stop()
    Complete-UpdateCheckTask -Task $script:UpdateCheckTask
}

function Invoke-UpdateCheck {
    param([switch]$Silent)

    if ($script:UpdateCheckTask) {
        return
    }

    try {
        $remoteManifestUrl = "{0}/SPFileManager.Manifest.json" -f (Get-GitHubRawBaseUrl -Manifest $script:Manifest)
        $worker = [powershell]::Create()
        $workerScript = @'
param([string]$Url)
$ErrorActionPreference = "Stop"

$response = $null
try {
    $response = Invoke-WebRequest -Uri $Url -UseBasicParsing -ErrorAction Stop
} catch {
    $statusCode = $null
    if ($_.Exception.Response -and $_.Exception.Response.StatusCode) {
        $statusCode = [int]$_.Exception.Response.StatusCode
    }
    $webStatus = $null
    if ($_.Exception.PSObject.Properties.Name -contains "Status") {
        $webStatus = [string]$_.Exception.Status
    }
    return [PSCustomObject]@{
        Ok = $false
        ErrorKind = "Network"
        StatusCode = $statusCode
        ErrorType = $_.Exception.GetType().FullName
        ErrorText = $_.Exception.Message
        WebStatus = $webStatus
    }
}

try {
    $remoteManifest = $response.Content | ConvertFrom-Json -ErrorAction Stop
} catch {
    return [PSCustomObject]@{
        Ok = $false
        ErrorKind = "ManifestMalformed"
        StatusCode = $null
        ErrorType = $_.Exception.GetType().FullName
        ErrorText = $_.Exception.Message
        WebStatus = $null
    }
}

$version = [string]$remoteManifest.version
if ([string]::IsNullOrWhiteSpace($version)) {
    return [PSCustomObject]@{
        Ok = $false
        ErrorKind = "ManifestMalformed"
        StatusCode = $null
        ErrorType = "MissingVersion"
        ErrorText = "Remote manifest is missing a non-empty 'version' field."
        WebStatus = $null
    }
}

return [PSCustomObject]@{
    Ok = $true
    Version = $version
}
'@

        $null = $worker.AddScript($workerScript).AddArgument($remoteManifestUrl)
        $handle = $worker.BeginInvoke()
        $timer = New-Object System.Windows.Forms.Timer
        $timer.Interval = 150
        $timer.Add_Tick({ Process-UpdateCheckTaskTick })

        $script:UpdateCheckTask = @{
            PowerShell = $worker
            Handle = $handle
            Timer = $timer
            Silent = [bool]$Silent
        }

        $timer.Start()
        if (-not $Silent) {
            Set-GlobalStatus -Message "Checking for updates..." -Level "INFO" -Log
        }
        Evaluate-UiState
    } catch {
        if ($worker) {
            try {
                $worker.Dispose()
            } catch {
                Write-DebugLog -Message ("Update check worker dispose failed after startup error: {0}" -f $_.Exception.Message) -Level "WARN"
            }
        }

        if (-not $Silent) {
            [System.Windows.Forms.MessageBox]::Show(
                $_.Exception.Message,
                "Update Check Failed",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
        }

        Set-GlobalStatus -Message (Get-FriendlyUpdateCheckMessage -ErrorText $_.Exception.Message) -Level $(if ($_.Exception.Message -match "(404|Not Found)") { "INFO" } else { "WARN" }) -Log
    }
}

function Evaluate-UiState {
    $copyContext = Get-CopyPanePair
    $sourcePane = $copyContext.SourcePane
    $destinationPane = $copyContext.DestinationPane
    $selectionCount = (Get-SelectedPaneMetadata -Pane $sourcePane -CopyableOnly).Count

    $canCopy =
        (-not $script:CopyInProgress) -and
        (-not $sourcePane.State.IsBusy) -and
        (-not $destinationPane.State.IsBusy) -and
        $sourcePane.State.Connection -and
        $destinationPane.State.Connection -and
        $sourcePane.State.BrowserMode -eq "Folder" -and
        $destinationPane.State.BrowserMode -eq "Folder" -and
        $selectionCount -gt 0

    if ($script:Controls.CopyButton) {
        $sourceLabel = if ($sourcePane) { $sourcePane.State.Role.ToUpperInvariant() } else { "LEFT" }
        $destinationLabel = if ($destinationPane) { $destinationPane.State.Role.ToUpperInvariant() } else { "RIGHT" }
        if ($sourceLabel -eq "RIGHT" -and $destinationLabel -eq "LEFT") {
            $script:Controls.CopyButton.Text = "<- Copy (F5)"
        } else {
            $script:Controls.CopyButton.Text = "Copy -> (F5)"
        }
    }

    $script:Controls.CopyButton.Enabled = $canCopy
    $script:Controls.CancelButton.Enabled = $script:CopyInProgress
    $script:Controls.CheckUpdatesButton.Enabled = (-not $script:CopyInProgress) -and (-not $script:UpdateCheckTask)

    foreach ($pane in @($sourcePane, $destinationPane)) {
        Update-PaneConnectButton -Pane $pane
        $pane.Controls.DisconnectButton.Enabled = (-not $pane.State.IsBusy) -and (-not $script:CopyInProgress) -and ($pane.State.BrowserMode -ne "Disconnected")
        $pane.Controls.RefreshButton.Enabled = (-not $pane.State.IsBusy) -and (-not $script:CopyInProgress) -and ($pane.State.BrowserMode -ne "Disconnected")
        $pane.Controls.UpButton.Enabled = (-not $pane.State.IsBusy) -and (-not $script:CopyInProgress) -and ($pane.State.BrowserMode -eq "Folder")
        $pane.Controls.UrlTextBox.Enabled = (-not $pane.State.IsBusy) -and (-not $script:CopyInProgress)
        $pane.Controls.ListView.Enabled = (-not $pane.State.IsBusy) -and (-not $script:CopyInProgress)
    }
}

function New-PaneGroup {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Role
    )

    $pane = New-PaneContext -Role $Role

    $groupBox = New-Object System.Windows.Forms.GroupBox
    $groupBox.Text = $Role.ToUpperInvariant()
    $groupBox.Dock = [System.Windows.Forms.DockStyle]::Fill
    $groupBox.Padding = New-Object System.Windows.Forms.Padding(10, 16, 10, 10)

    $layout = New-Object System.Windows.Forms.TableLayoutPanel
    $layout.Dock = [System.Windows.Forms.DockStyle]::Fill
    $layout.ColumnCount = 1
    $layout.RowCount = 6
    $null = $layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 34)))
    $null = $layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 34)))
    $null = $layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 22)))
    $null = $layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 22)))
    $null = $layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 34)))
    $null = $layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))

    $urlLayout = New-Object System.Windows.Forms.TableLayoutPanel
    $urlLayout.Dock = [System.Windows.Forms.DockStyle]::Fill
    $urlLayout.ColumnCount = 2
    $null = $urlLayout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 42)))
    $null = $urlLayout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))

    $urlLabel = New-Object System.Windows.Forms.Label
    $urlLabel.Text = "URL:"
    $urlLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $urlLabel.Dock = [System.Windows.Forms.DockStyle]::Fill

    $urlTextBox = New-Object System.Windows.Forms.TextBox
    $urlTextBox.Dock = [System.Windows.Forms.DockStyle]::Fill

    [void]$urlLayout.Controls.Add($urlLabel, 0, 0)
    [void]$urlLayout.Controls.Add($urlTextBox, 1, 0)

    $actionFlow = New-Object System.Windows.Forms.FlowLayoutPanel
    $actionFlow.Dock = [System.Windows.Forms.DockStyle]::Fill
    $actionFlow.WrapContents = $false
    $actionFlow.AutoScroll = $false

    $connectButton = New-Object System.Windows.Forms.Button
    $connectButton.Text = "Connect"
    $connectButton.Width = 90

    $disconnectButton = New-Object System.Windows.Forms.Button
    $disconnectButton.Text = "Disconnect"
    $disconnectButton.Width = 90

    $statusLabel = New-Object System.Windows.Forms.Label
    $statusLabel.Text = "Not connected"
    $statusLabel.AutoSize = $true
    $statusLabel.Margin = New-Object System.Windows.Forms.Padding(12, 8, 0, 0)
    $statusLabel.ForeColor = [System.Drawing.Color]::DimGray

    [void]$actionFlow.Controls.Add($connectButton)
    [void]$actionFlow.Controls.Add($disconnectButton)
    [void]$actionFlow.Controls.Add($statusLabel)

    $infoLabel = New-Object System.Windows.Forms.Label
    $infoLabel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $infoLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $infoLabel.Text = "Site: Not connected"

    $pathLabel = New-Object System.Windows.Forms.Label
    $pathLabel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pathLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $pathLabel.Text = "Path: [Disconnected]"

    $navLayout = New-Object System.Windows.Forms.FlowLayoutPanel
    $navLayout.Dock = [System.Windows.Forms.DockStyle]::Fill
    $navLayout.WrapContents = $false

    $userLabel = New-Object System.Windows.Forms.Label
    $userLabel.Text = "User:"
    $userLabel.AutoSize = $true
    $userLabel.Margin = New-Object System.Windows.Forms.Padding(0, 8, 16, 0)

    $upButton = New-Object System.Windows.Forms.Button
    $upButton.Text = "Up"
    $upButton.Width = 70

    $refreshButton = New-Object System.Windows.Forms.Button
    $refreshButton.Text = "Refresh"
    $refreshButton.Width = 80

    [void]$navLayout.Controls.Add($userLabel)
    [void]$navLayout.Controls.Add($upButton)
    [void]$navLayout.Controls.Add($refreshButton)

    $listView = New-Object System.Windows.Forms.ListView
    $listView.Dock = [System.Windows.Forms.DockStyle]::Fill
    $listView.View = [System.Windows.Forms.View]::Details
    $listView.FullRowSelect = $true
    $listView.GridLines = $true
    $listView.HideSelection = $false
    $listView.MultiSelect = $true

    [void]$listView.Columns.Add("Name", 290)
    [void]$listView.Columns.Add("Type", 90)
    [void]$listView.Columns.Add("Size", 100)
    [void]$listView.Columns.Add("Modified", 140)

    [void]$layout.Controls.Add($urlLayout, 0, 0)
    [void]$layout.Controls.Add($actionFlow, 0, 1)
    [void]$layout.Controls.Add($infoLabel, 0, 2)
    [void]$layout.Controls.Add($pathLabel, 0, 3)
    [void]$layout.Controls.Add($navLayout, 0, 4)
    [void]$layout.Controls.Add($listView, 0, 5)
    [void]$groupBox.Controls.Add($layout)

    $pane.Controls.GroupBox = $groupBox
    $pane.Controls.UrlTextBox = $urlTextBox
    $pane.Controls.ConnectButton = $connectButton
    $pane.Controls.DisconnectButton = $disconnectButton
    $pane.Controls.StatusLabel = $statusLabel
    $pane.Controls.InfoLabel = $infoLabel
    $pane.Controls.PathLabel = $pathLabel
    $pane.Controls.UserLabel = $userLabel
    $pane.Controls.UpButton = $upButton
    $pane.Controls.RefreshButton = $refreshButton
    $pane.Controls.ListView = $listView

    return $pane
}

function Build-MainForm {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = $script:Manifest.appName
    $form.StartPosition = "CenterScreen"
    $form.MinimumSize = New-Object System.Drawing.Size(1200, 720)
    $form.Size = New-Object System.Drawing.Size([int]$script:Settings.window.width, [int]$script:Settings.window.height)
    $form.KeyPreview = $true

    if ($script:Settings.window.left -ne $null -and $script:Settings.window.top -ne $null) {
        $form.StartPosition = "Manual"
        $form.Left = [int]$script:Settings.window.left
        $form.Top = [int]$script:Settings.window.top
    }

    if ($script:Settings.window.state -eq "Maximized") {
        $form.WindowState = [System.Windows.Forms.FormWindowState]::Maximized
    }

    $root = New-Object System.Windows.Forms.TableLayoutPanel
    $root.Dock = [System.Windows.Forms.DockStyle]::Fill
    $root.ColumnCount = 1
    $root.RowCount = 4
    $null = $root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    $null = $root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 46)))
    $null = $root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 28)))
    $null = $root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 30)))

    $panesLayout = New-Object System.Windows.Forms.TableLayoutPanel
    $panesLayout.Dock = [System.Windows.Forms.DockStyle]::Fill
    $panesLayout.ColumnCount = 2
    $null = $panesLayout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 50)))
    $null = $panesLayout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 50)))

    $sourcePane = New-PaneGroup -Role "Left"
    $destinationPane = New-PaneGroup -Role "Right"
    $script:PaneContexts.Left = $sourcePane
    $script:PaneContexts.Right = $destinationPane

    [void]$panesLayout.Controls.Add($sourcePane.Controls.GroupBox, 0, 0)
    [void]$panesLayout.Controls.Add($destinationPane.Controls.GroupBox, 1, 0)

    $commandPanel = New-Object System.Windows.Forms.TableLayoutPanel
    $commandPanel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $commandPanel.Padding = New-Object System.Windows.Forms.Padding(10, 8, 10, 4)
    $commandPanel.ColumnCount = 3
    $commandPanel.RowCount = 1
    $null = $commandPanel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 50)))
    $null = $commandPanel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 140)))
    $null = $commandPanel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 50)))
    $null = $commandPanel.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))

    $commandLeftPanel = New-Object System.Windows.Forms.FlowLayoutPanel
    $commandLeftPanel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $commandLeftPanel.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $commandLeftPanel.WrapContents = $false
    $commandLeftPanel.Margin = New-Object System.Windows.Forms.Padding(0)

    $commandRightPanel = New-Object System.Windows.Forms.FlowLayoutPanel
    $commandRightPanel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $commandRightPanel.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $commandRightPanel.WrapContents = $false
    $commandRightPanel.Margin = New-Object System.Windows.Forms.Padding(0)

    $copyButton = New-Object System.Windows.Forms.Button
    $copyButton.Text = "Copy -> (F5)"
    $copyButton.Dock = [System.Windows.Forms.DockStyle]::Fill
    $copyButton.Margin = New-Object System.Windows.Forms.Padding(4)

    $cancelButton = New-Object System.Windows.Forms.Button
    $cancelButton.Text = "Cancel"
    $cancelButton.Width = 90

    $checkUpdatesButton = New-Object System.Windows.Forms.Button
    $checkUpdatesButton.Text = "Check for Updates"
    $checkUpdatesButton.Width = 140

    [void]$commandLeftPanel.Controls.Add($checkUpdatesButton)
    [void]$commandRightPanel.Controls.Add($cancelButton)
    [void]$commandPanel.Controls.Add($commandLeftPanel, 0, 0)
    [void]$commandPanel.Controls.Add($copyButton, 1, 0)
    [void]$commandPanel.Controls.Add($commandRightPanel, 2, 0)

    $progressLayout = New-Object System.Windows.Forms.TableLayoutPanel
    $progressLayout.Dock = [System.Windows.Forms.DockStyle]::Fill
    $progressLayout.Padding = New-Object System.Windows.Forms.Padding(10, 0, 10, 0)
    $progressLayout.ColumnCount = 3
    $null = $progressLayout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 70)))
    $null = $progressLayout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    $null = $progressLayout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 80)))

    $progressLabel = New-Object System.Windows.Forms.Label
    $progressLabel.Text = "Progress:"
    $progressLabel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $progressLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft

    $progressBar = New-Object System.Windows.Forms.ProgressBar
    $progressBar.Dock = [System.Windows.Forms.DockStyle]::Fill
    $progressBar.Minimum = 0
    $progressBar.Maximum = 1
    $progressBar.Value = 0

    $progressCountLabel = New-Object System.Windows.Forms.Label
    $progressCountLabel.Text = "0/0"
    $progressCountLabel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $progressCountLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight

    [void]$progressLayout.Controls.Add($progressLabel, 0, 0)
    [void]$progressLayout.Controls.Add($progressBar, 1, 0)
    [void]$progressLayout.Controls.Add($progressCountLabel, 2, 0)

    $statusLayout = New-Object System.Windows.Forms.TableLayoutPanel
    $statusLayout.Dock = [System.Windows.Forms.DockStyle]::Fill
    $statusLayout.Padding = New-Object System.Windows.Forms.Padding(10, 0, 10, 4)
    $statusLayout.ColumnCount = 2
    $null = $statusLayout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    $null = $statusLayout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))

    $statusLabel = New-Object System.Windows.Forms.Label
    $statusLabel.Text = "Status: Ready"
    $statusLabel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $statusLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $statusLabel.ForeColor = [System.Drawing.Color]::DimGray

    $warningLabel = New-Object System.Windows.Forms.Label
    $warningLabel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $warningLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight

    [void]$statusLayout.Controls.Add($statusLabel, 0, 0)
    [void]$statusLayout.Controls.Add($warningLabel, 1, 0)

    [void]$root.Controls.Add($panesLayout, 0, 0)
    [void]$root.Controls.Add($commandPanel, 0, 1)
    [void]$root.Controls.Add($progressLayout, 0, 2)
    [void]$root.Controls.Add($statusLayout, 0, 3)
    [void]$form.Controls.Add($root)

    $script:Controls.CopyButton = $copyButton
    $script:Controls.CancelButton = $cancelButton
    $script:Controls.CheckUpdatesButton = $checkUpdatesButton
    $script:Controls.ProgressBar = $progressBar
    $script:Controls.ProgressCountLabel = $progressCountLabel
    $script:Controls.StatusLabel = $statusLabel
    $script:Controls.WarningLabel = $warningLabel

    $sourcePane.Controls.ConnectButton.Add_Click({ Connect-Pane -Pane $script:PaneContexts.Left })
    $destinationPane.Controls.ConnectButton.Add_Click({ Connect-Pane -Pane $script:PaneContexts.Right })
    $sourcePane.Controls.DisconnectButton.Add_Click({ Disconnect-Pane -Pane $script:PaneContexts.Left })
    $destinationPane.Controls.DisconnectButton.Add_Click({ Disconnect-Pane -Pane $script:PaneContexts.Right })
    $sourcePane.Controls.RefreshButton.Add_Click({ Refresh-PaneLocation -Pane $script:PaneContexts.Left })
    $destinationPane.Controls.RefreshButton.Add_Click({ Refresh-PaneLocation -Pane $script:PaneContexts.Right })
    $sourcePane.Controls.UpButton.Add_Click({ Navigate-UpPane -Pane $script:PaneContexts.Left })
    $destinationPane.Controls.UpButton.Add_Click({ Navigate-UpPane -Pane $script:PaneContexts.Right })

    $sourcePane.Controls.UrlTextBox.Add_Enter({ Set-ActivePane -Pane $script:PaneContexts.Left })
    $destinationPane.Controls.UrlTextBox.Add_Enter({ Set-ActivePane -Pane $script:PaneContexts.Right })
    $sourcePane.Controls.UrlTextBox.Add_TextChanged({ Evaluate-UiState })
    $destinationPane.Controls.UrlTextBox.Add_TextChanged({ Evaluate-UiState })
    $sourcePane.Controls.ConnectButton.Add_Enter({ Set-ActivePane -Pane $script:PaneContexts.Left })
    $destinationPane.Controls.ConnectButton.Add_Enter({ Set-ActivePane -Pane $script:PaneContexts.Right })
    $sourcePane.Controls.DisconnectButton.Add_Enter({ Set-ActivePane -Pane $script:PaneContexts.Left })
    $destinationPane.Controls.DisconnectButton.Add_Enter({ Set-ActivePane -Pane $script:PaneContexts.Right })
    $sourcePane.Controls.UpButton.Add_Enter({ Set-ActivePane -Pane $script:PaneContexts.Left })
    $destinationPane.Controls.UpButton.Add_Enter({ Set-ActivePane -Pane $script:PaneContexts.Right })
    $sourcePane.Controls.RefreshButton.Add_Enter({ Set-ActivePane -Pane $script:PaneContexts.Left })
    $destinationPane.Controls.RefreshButton.Add_Enter({ Set-ActivePane -Pane $script:PaneContexts.Right })
    $sourcePane.Controls.ListView.Add_Enter({ Set-ActivePane -Pane $script:PaneContexts.Left })
    $destinationPane.Controls.ListView.Add_Enter({ Set-ActivePane -Pane $script:PaneContexts.Right })
    $sourcePane.Controls.ListView.Add_MouseDown({ Set-ActivePane -Pane $script:PaneContexts.Left })
    $destinationPane.Controls.ListView.Add_MouseDown({ Set-ActivePane -Pane $script:PaneContexts.Right })

    $sourcePane.Controls.ListView.Add_DoubleClick({
        Set-ActivePane -Pane $script:PaneContexts.Left
        Open-SelectedBrowserRow -Pane $script:PaneContexts.Left
    })

    $destinationPane.Controls.ListView.Add_DoubleClick({
        Set-ActivePane -Pane $script:PaneContexts.Right
        Open-SelectedBrowserRow -Pane $script:PaneContexts.Right
    })

    $sourcePane.Controls.ListView.Add_SelectedIndexChanged({
        if ($script:PaneContexts.Left.Controls.ListView.SelectedItems.Count -gt 0 -or $script:PaneContexts.Left.Controls.ListView.Focused) {
            Set-ActivePane -Pane $script:PaneContexts.Left
        } else {
            Evaluate-UiState
        }
    })
    $destinationPane.Controls.ListView.Add_SelectedIndexChanged({
        if ($script:PaneContexts.Right.Controls.ListView.SelectedItems.Count -gt 0 -or $script:PaneContexts.Right.Controls.ListView.Focused) {
            Set-ActivePane -Pane $script:PaneContexts.Right
        } else {
            Evaluate-UiState
        }
    })
    $sourcePane.Controls.ListView.Add_KeyDown({ Handle-PaneListKeyDown -Pane $script:PaneContexts.Left -EventArgs $_ })
    $destinationPane.Controls.ListView.Add_KeyDown({ Handle-PaneListKeyDown -Pane $script:PaneContexts.Right -EventArgs $_ })
    $copyButton.Add_Click({ Invoke-CopySelectedItems })
    $cancelButton.Add_Click({
        if ($script:CopyInProgress) {
            if ($script:CopyTask -and $script:CopyTask.CancelState) {
                $script:CopyTask.CancelState.Requested = $true
            }
            Set-GlobalStatus -Message "Cancellation requested. The current file will finish first." -Level "WARN" -Log
        }
    })
    $checkUpdatesButton.Add_Click({ Invoke-UpdateCheck })
    $form.Add_KeyDown({
        if ($_.KeyCode -eq [System.Windows.Forms.Keys]::F5) {
            Invoke-CopySelectedItems
            $_.Handled = $true
            $_.SuppressKeyPress = $true
        }
    })

    $form.Add_FormClosing({
        if ($script:LaunchUpdateCheckTimer) {
            try { $script:LaunchUpdateCheckTimer.Stop() } catch { }
            try { $script:LaunchUpdateCheckTimer.Dispose() } catch { }
            $script:LaunchUpdateCheckTimer = $null
        }

        if ($script:CopyInProgress) {
            [System.Windows.Forms.MessageBox]::Show(
                "A copy is in progress. Cancel it first, then close the application.",
                "Copy In Progress",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
            $_.Cancel = $true
            return
        }

        if ($script:UpdateCheckTask) {
            try {
                $script:UpdateCheckTask.Timer.Stop()
            } catch {
                Write-DebugLog -Message ("Shutdown update-check timer stop failed: {0}" -f $_.Exception.Message) -Level "WARN"
            }

            try {
                $script:UpdateCheckTask.PowerShell.Stop()
            } catch {
                Write-DebugLog -Message ("Shutdown update-check worker stop failed: {0}" -f $_.Exception.Message) -Level "WARN"
            }

            try {
                $script:UpdateCheckTask.PowerShell.Dispose()
            } catch {
                Write-DebugLog -Message ("Shutdown update-check worker dispose failed: {0}" -f $_.Exception.Message) -Level "WARN"
            }

            $script:UpdateCheckTask = $null
        }

        Save-WindowSettings
    })

    $script:LaunchUpdateCheckTimer = New-Object System.Windows.Forms.Timer
    $script:LaunchUpdateCheckTimer.Interval = 1500
    $script:LaunchUpdateCheckTimer.Add_Tick({
        $script:LaunchUpdateCheckTimer.Stop()
        if ($script:Settings.checkForUpdatesOnLaunch) {
            Invoke-UpdateCheck -Silent
        }
    })

    $form.Add_Shown({
        $script:LaunchUpdateCheckTimer.Start()
    })

    Reset-PaneState -Pane $sourcePane
    Reset-PaneState -Pane $destinationPane
    Set-ActivePane -Pane $sourcePane

    return $form
}

try {
    if (-not (Enter-SingleInstanceScope)) {
        [System.Windows.Forms.MessageBox]::Show(
            "SharePoint File Manager is already running.",
            "Already Running",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        ) | Out-Null
        exit 1
    }

    Ensure-Directory -Path $script:TempRoot
    Ensure-Directory -Path $script:TempSessionsPath
    Ensure-Directory -Path $script:ReportsPath

    $script:Manifest = Load-Manifest
    $script:Settings = Load-UserSettings
    Cleanup-StaleTempSessions
    Ensure-RequiredPnPModule

    $script:Form = Build-MainForm
    Write-DebugLog -Message ("Startup complete. ApartmentState={0}" -f (Get-CurrentApartmentState))
    Set-GlobalStatus -Message "Ready" -Level "INFO" -Log
    [void]$script:Form.ShowDialog()
} catch {
    Write-DebugLog -Message $_.Exception.ToString() -Level "ERROR"
    [System.Windows.Forms.MessageBox]::Show(
        $_.Exception.Message,
        "SharePoint File Manager",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    ) | Out-Null
    exit 1
} finally {
    Exit-SingleInstanceScope
}
