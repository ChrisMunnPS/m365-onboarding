#Requires -Version 5.1
<#
.SYNOPSIS
    WPF tool for onboarding a new Microsoft 365 user from a config-driven template.

.DESCRIPTION
    Provides a guided, auditable new-user onboarding workflow for helpdesk and IT operations:

      * Loads an admin-maintained JSON configuration (onboarding.config.json) that defines
        locations, usage locations, departments, job titles, username formats, a group catalog,
        optional license aliases/overrides, defaults, requirements and safety settings. Assignable
        licenses are discovered from the connected tenant's subscribed SKUs; no license catalog is
        hard-coded.
      * Fills in as much of the new user as possible automatically: display name, username,
        UPN, mail nickname, usage location, office, company, address, preferred language,
        job title, default licenses and groups. The manager is selected from a live search.
      * Generates username candidates from the configured formats in priority order and
        checks them against Microsoft Entra ID (UPN and mail nickname) with collision handling.
      * Connects to Microsoft Graph with the least-privilege delegated scopes of the selected
        permission profile. Read-only requests User.Read, User.Read.All, Group.Read.All and
        Organization.Read.All. Provisioning adds User.ReadWrite.All, LicenseAssignment.ReadWrite.All
        (tenant licenses are always discovered from the tenant) and GroupMember.ReadWrite.All when
        groups are configured; optional scopes are added only when the matching feature is enabled
        (UserAuthenticationMethod.ReadWrite.All for Temporary Access Pass, User-LifeCycleInfo.ReadWrite.All
        for lifecycle/start-date attributes).
      * Detects the operator's Entra ID roles (direct, group-based, PIM eligible/active,
        administrative-unit scoped and custom roles) on a best-effort, advisory basis. The
        server-side Microsoft Graph authorisation decision is always authoritative; detected
        roles are used to grey out sections the operator cannot use.
      * Validates the complete plan (seats, groups, requirements, password policy, manager,
        domain, scopes and per-operation permission readiness) before anything is created.
        Dry run is enabled by default.
      * Creates the user in Entra ID only after explicit confirmation, assigns the manager,
        licenses and group memberships, optionally creates a Temporary Access Pass (shown once,
        never logged or saved), writes lifecycle/start-date attributes, verifies the result, writes
        an audit log plus a structured JSON run summary, and supports retry with backoff, resuming
        failed post-create steps, copying access from a colleague, CSV bulk onboarding and an
        approval/ticket hand-off (plan export and optional webhook).
      * Restore tab: exports a JSON permissions snapshot for an existing user (direct licenses with
        disabled plans, direct group memberships and manager) and later imports it - or imports the
        onboarding run JSON saved with a completed user creation - to restore that access, for
        example when interns or leavers return. Restore re-enables the account when the source shows
        it enabled, assigns missing direct licenses, adds safe direct groups (skipping dynamic,
        synced and role-assignable groups) and restores the manager. Existing access not in the
        source is never removed. Dry run is enabled by default and live restore requires an explicit
        restore confirmation with the typed target UPN when configured.
      * Writes logs and JSON summaries in year and English month-name folders under the log folder,
        named <username>_onboarding_<culture date>_<HHmm>.log/.json using the target username scheme.
        The date keeps the Windows regional short-date field order with separators removed and pads
        day and month to two digits (for example 2026\December\jdoe_onboarding_29122026_0125.log on
        a UK-region machine, or 2026\December\jdoe_onboarding_12292026_0125.log on a US-region
        machine).
      * Displays a GitHub link in the window header and on the Help & Permissions tab.
      * Ships with a companion WPF configuration editor (setup.ps1) offering tabbed editing,
        JSON preview, validation through this script's -CheckConfig mode and atomic saves.
      * Generates a cryptographically secure memorable temporary password (random dictionary
        words with comma, dash or dot separators, plus a digit and capitals to meet policy) or a
        classic random password. Passwords are never written to the log, JSON summary, settings
        or configuration. The clipboard is cleared automatically.

.PARAMETER ConfigPath
    Path to the onboarding configuration JSON. When omitted the last valid path saved in
    %APPDATA%\M365Onboarding\settings.json is used, falling back to onboarding.config.json
    next to this script.

.PARAMETER LogDirectory
    Folder for logs and JSON run summaries. When omitted the last folder chosen in the window is
    used, falling back to .\Logs next to this script. Artifacts are saved in a year folder with an
    English month-name subfolder and are named <username>_onboarding_<culture date>_<HHmm>.log/.json.
    The date follows the Windows regional short-date field order with separators removed and pads
    day and month to two digits (for example 2026\December\jdoe_onboarding_25122026_0231.log on a
    UK-region machine or 2026\December\jdoe_onboarding_12252026_0231.log on a US-region machine;
    5 December in the US is 12052026). Each create, resume and restore run writes its own per-user
    log and JSON summary with the same base name; the session log uses the signed-in operator name.

.PARAMETER ValidateOnly
    Loads the window XAML, verifies every named control, checks the configuration file, opens
    the worker runspace and verifies function injection, then exits without showing the
    window or writing log files. Intended for build validation and CI.

.PARAMETER CheckConfig
    Validates the configuration file, prints errors and warnings, and exits with code 0
    (valid) or 1 (invalid) without starting the GUI or requiring an STA thread.

.EXAMPLE
    pwsh -STA -File .\M365-Onboarding-GUI.ps1

.EXAMPLE
    powershell.exe -STA -File .\M365-Onboarding-GUI.ps1 -ConfigPath .\onboarding.config.json

.EXAMPLE
    pwsh -File .\M365-Onboarding-GUI.ps1 -CheckConfig -ConfigPath .\onboarding.config.json

.EXAMPLE
    pwsh -STA -File .\M365-Onboarding-GUI.ps1 -ValidateOnly

.NOTES
    Version : 1.6.0
    Requires: Windows PowerShell 5.1+ or PowerShell 7+ (Windows, STA thread)
    Modules : Microsoft.Graph.Authentication (2.x)
    Project : https://github.com/ChrisMunnPS/m365-onboarding

    Microsoft Graph delegated permissions (computed from the permission profile and config):
        Read-only profile:
            User.Read, User.Read.All, Group.Read.All, Organization.Read.All
        Provisioning profile (adds to the read-only profile):
            User.ReadWrite.All
            LicenseAssignment.ReadWrite.All      (always: assignable licenses are discovered from the tenant)
            GroupMember.ReadWrite.All            (only when a group catalog is configured, or when restoring a permission snapshot or onboarding run JSON that contains direct groups)
            UserAuthenticationMethod.ReadWrite.All (only when options.temporaryAccessPass.enabled is true)
            User-LifeCycleInfo.ReadWrite.All     (only when options.lifecycle.enabled is true)

    Endpoint scope validation:
        /me                          User.Read
        /users (read/manager)        User.Read.All / User.ReadWrite.All
        /users (create, manager PUT) User.ReadWrite.All
        /users/{id}/assignLicense    LicenseAssignment.ReadWrite.All
        /users/{id}/authentication/temporaryAccessPassMethods  UserAuthenticationMethod.ReadWrite.All
        /users/{id}/memberOf, assignedLicenses                 User.ReadWrite.All / Directory.Read.All
        /groups, members, roles      Group.Read.All / GroupMember.ReadWrite.All
        /organization, verifiedDomains, /subscribedSkus  Organization.Read.All

    The operator also needs suitable Entra ID directory role permissions (for example
    Global Administrator, User Administrator, License Administrator, Groups Administrator and
    Authentication Administrator for Temporary Access Pass, or equivalent custom role
    permissions). Role detection is advisory; Microsoft Graph always enforces authorisation at
    runtime. PIM eligibility/activation and administrative unit scope checks are attempted
    best-effort and reported when the granted scopes allow.
    No credentials, tokens, TAP values or passwords are persisted by this tool.
#>

[CmdletBinding()]
param(
    [string]$ConfigPath,
    [string]$LogDirectory,
    [switch]$ValidateOnly,
    [switch]$CheckConfig
)

# ---------------------------------------------------------------------------------------------------
# Constants and non-sensitive settings persistence
# ---------------------------------------------------------------------------------------------------
$script:ToolName = 'Microsoft 365 User Onboarding'
$script:ToolVersion = '1.6.0'
$script:ReleaseDate = '2027-01-02'
$script:ProjectUrl = 'https://github.com/ChrisMunnPS/m365-onboarding'
$script:TemporaryAccessPassMinMinutes = 10
$script:TemporaryAccessPassMaxMinutes = 480
$script:SupportedSchemaVersion = '1.0'
$script:MaxUsernameCandidateCount = 80
$script:MinPasswordLength = 8
$script:MaxPasswordLength = 256
$script:SettingsDirectory = $null
$script:SettingsFile = $null
if (-not [string]::IsNullOrWhiteSpace($env:APPDATA)) {
    $script:SettingsDirectory = Join-Path -Path $env:APPDATA -ChildPath 'M365Onboarding'
    $script:SettingsFile = Join-Path -Path $script:SettingsDirectory -ChildPath 'settings.json'
}

function Read-OnboardSettings {
    <# Reads non-sensitive UI preferences (config path, log folder and logo path). Never stores secrets or tokens. #>
    [CmdletBinding()]
    param()
    $defaults = @{ ConfigPath = $null; LogDirectory = $null; LogoPath = $null }
    if (-not $script:SettingsFile) { return $defaults }
    try {
        if (-not (Test-Path -LiteralPath $script:SettingsFile)) { return $defaults }
        $raw = Get-Content -LiteralPath $script:SettingsFile -Raw -Encoding UTF8 -ErrorAction Stop
        if ([string]::IsNullOrWhiteSpace($raw)) { return $defaults }
        $json = $raw | ConvertFrom-Json -ErrorAction Stop
        if ($json.PSObject.Properties['ConfigPath'] -and -not [string]::IsNullOrWhiteSpace([string]$json.ConfigPath)) {
            $defaults.ConfigPath = ([string]$json.ConfigPath).Trim()
        }
        if ($json.PSObject.Properties['LogDirectory'] -and -not [string]::IsNullOrWhiteSpace([string]$json.LogDirectory)) {
            $defaults.LogDirectory = ([string]$json.LogDirectory).Trim()
        }
        if ($json.PSObject.Properties['LogoPath'] -and -not [string]::IsNullOrWhiteSpace([string]$json.LogoPath)) {
            $defaults.LogoPath = ([string]$json.LogoPath).Trim()
        }
    } catch { }
    return $defaults
}

function Save-OnboardSettings {
    <# Persists the config path, log folder and company logo path only. No credentials, tokens or passwords are ever written. #>
    [CmdletBinding()]
    param(
        [string]$ConfigPathValue,
        [string]$LogDirectoryValue,
        [string]$LogoPathValue
    )
    if (-not $script:SettingsFile) { return }
    try {
        if (-not (Test-Path -LiteralPath $script:SettingsDirectory)) {
            $null = New-Item -ItemType Directory -Path $script:SettingsDirectory -Force -ErrorAction Stop
        }
        $logoPath = $LogoPathValue
        if (-not $PSBoundParameters.ContainsKey('LogoPathValue') -and $script:SavedSettings -and $script:SavedSettings.LogoPath) {
            $logoPath = [string]$script:SavedSettings.LogoPath
        }
        $payload = [ordered]@{
            Version      = $script:ToolVersion
            ConfigPath   = if ([string]::IsNullOrWhiteSpace($ConfigPathValue)) { $null } else { $ConfigPathValue }
            LogDirectory = if ([string]::IsNullOrWhiteSpace($LogDirectoryValue)) { $null } else { $LogDirectoryValue }
            LogoPath     = if ([string]::IsNullOrWhiteSpace($logoPath)) { $null } else { $logoPath }
            UpdatedUtc   = (Get-Date).ToUniversalTime().ToString('o')
        }
        $text = $payload | ConvertTo-Json -Depth 4
        [System.IO.File]::WriteAllText($script:SettingsFile, $text, [System.Text.UTF8Encoding]::new($false))
        if ($script:SavedSettings) {
            $script:SavedSettings.LogoPath = if ([string]::IsNullOrWhiteSpace($logoPath)) { $null } else { $logoPath }
        }
    } catch { }
}

$script:SavedSettings = Read-OnboardSettings

if (-not $PSBoundParameters.ContainsKey('ConfigPath')) {
    if ($script:SavedSettings.ConfigPath -and (Test-Path -LiteralPath $script:SavedSettings.ConfigPath)) {
        $ConfigPath = $script:SavedSettings.ConfigPath
    }
}
if ([string]::IsNullOrWhiteSpace($ConfigPath)) {
    $ConfigPath = Join-Path -Path $PSScriptRoot -ChildPath 'onboarding.config.json'
}
if (-not $PSBoundParameters.ContainsKey('LogDirectory')) {
    if ($script:SavedSettings.LogDirectory) { $LogDirectory = $script:SavedSettings.LogDirectory }
}
if ([string]::IsNullOrWhiteSpace($LogDirectory)) {
    $LogDirectory = Join-Path -Path $PSScriptRoot -ChildPath 'Logs'
}

# ---------------------------------------------------------------------------------------------------
# CONFIGURATION FUNCTIONS
# Configuration is data only: it is parsed as JSON, normalized into hashtables and validated.
# Nothing in the configuration file is executed as PowerShell or script code.
# ---------------------------------------------------------------------------------------------------

function Get-OnboardJsonProperty {
    <# Safely reads a property from a PSCustomObject or dictionary, returning a default when absent. #>
    [CmdletBinding()]
    param(
        $Object,
        [Parameter(Mandatory)][string]$Name,
        $Default = $null
    )
    if ($null -eq $Object) { return $Default }
    if ($Object -is [System.Collections.IDictionary]) {
        if ($Object.Contains($Name)) { return $Object[$Name] }
        return $Default
    }
    if ($Object -is [string] -or $Object -is [ValueType] -or $Object -is [System.Collections.IEnumerable]) { return $Default }
    $prop = $Object.PSObject.Properties[$Name]
    if ($null -eq $prop) { return $Default }
    return $prop.Value
}

function Get-OnboardJsonArrayProperty {
    <#
        Reads a property that must behave as a JSON array. Unlike Get-OnboardJsonProperty this
        preserves a single-element array instead of unrolling it to a scalar, so strict array
        shape validation works for one-item arrays.
    #>
    [CmdletBinding()]
    param(
        $Object,
        [Parameter(Mandatory)][string]$Name,
        $Default = @()
    )
    if ($null -eq $Object) { return ,$Default }
    $value = $null
    if ($Object -is [System.Collections.IDictionary]) {
        if (-not $Object.Contains($Name)) { return ,$Default }
        $value = $Object[$Name]
    } else {
        if ($Object -is [string] -or $Object -is [ValueType] -or $Object -is [System.Collections.IEnumerable]) { return ,$Default }
        $prop = $Object.PSObject.Properties[$Name]
        if ($null -eq $prop) { return ,$Default }
        $value = $prop.Value
    }
    if ($null -eq $value) { return ,$Default }
    return ,$value
}

function Test-OnboardJsonObject {
    <# True when the value can act as a JSON object (PSCustomObject or dictionary). #>
    [CmdletBinding()]
    param($Value)
    if ($null -eq $Value) { return $false }
    return ($Value -is [System.Management.Automation.PSCustomObject] -or $Value -is [System.Collections.IDictionary])
}

function ConvertTo-OnboardBoolean {
    <# Converts JSON booleans (and the strings 'true'/'false') without PowerShell's 'false string is true' pitfall. #>
    [CmdletBinding()]
    param($Value, [bool]$Default = $false)
    if ($Value -is [bool]) { return [bool]$Value }
    if ($Value -is [string]) {
        if ($Value -ieq 'true') { return $true }
        if ($Value -ieq 'false') { return $false }
    }
    return $Default
}

function ConvertTo-OnboardText {
    <# Trims a JSON value into a string; null becomes an empty string. #>
    [CmdletBinding()]
    param($Value)
    if ($null -eq $Value) { return '' }
    return ([string]$Value).Trim()
}

function ConvertTo-OnboardStrictInt {
    <# Returns an integer when the value parses exactly, otherwise $null. #>
    [CmdletBinding()]
    param($Value)
    if ($null -eq $Value) { return $null }
    $parsed = 0
    if ([int]::TryParse([string]$Value, [ref]$parsed)) { return $parsed }
    return $null
}

function ConvertTo-OnboardConfig {
    <#
        Validates raw JSON and returns a normalized configuration object.
        Output: PSCustomObject with Ok, Config (normalized hashtable), Errors (string[]) and Warnings (string[]).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][AllowEmptyString()][string]$RawJson,
        [string]$Path = ''
    )

    $errors = [System.Collections.Generic.List[string]]::new()
    $warnings = [System.Collections.Generic.List[string]]::new()

    $invalid = [pscustomobject]@{
        Ok       = $false
        Config   = $null
        Errors   = @('The configuration file is invalid.')
        Warnings = @()
        Path     = $Path
    }

    if ([string]::IsNullOrWhiteSpace($RawJson)) {
        return [pscustomobject]@{ Ok = $false; Config = $null; Errors = @('The configuration file is empty.'); Warnings = @(); Path = $Path }
    }

    $root = $null
    try {
        $root = $RawJson | ConvertFrom-Json -ErrorAction Stop
    } catch {
        return [pscustomobject]@{ Ok = $false; Config = $null; Errors = @(('The configuration file is not valid JSON: {0}' -f $_.Exception.Message)); Warnings = @(); Path = $Path }
    }
    if (-not (Test-OnboardJsonObject $root)) {
        return [pscustomobject]@{ Ok = $false; Config = $null; Errors = @('The configuration root must be a JSON object.'); Warnings = @(); Path = $Path }
    }

    $domainRegex = '^[A-Za-z0-9]([A-Za-z0-9-]*[A-Za-z0-9])?(\.[A-Za-z0-9]([A-Za-z0-9-]*[A-Za-z0-9])?)+$'
    $idRegex = '^[A-Za-z0-9][A-Za-z0-9._-]*$'
    $guidRegex = '^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$'

    # ---- schemaVersion -----------------------------------------------------------------------------
    $schemaVersion = ConvertTo-OnboardText (Get-OnboardJsonProperty $root 'schemaVersion' '')
    if ([string]::IsNullOrWhiteSpace($schemaVersion)) {
        $schemaVersion = $script:SupportedSchemaVersion
        $warnings.Add(('schemaVersion is not set; assuming {0}.' -f $schemaVersion))
    } elseif ($schemaVersion -ne $script:SupportedSchemaVersion) {
        $errors.Add(("schemaVersion '{0}' is not supported by this version of the tool (expected '{1}')." -f $schemaVersion, $script:SupportedSchemaVersion))
    }

    # ---- organization ------------------------------------------------------------------------------
    $orgRaw = Get-OnboardJsonProperty $root 'organization' $null
    if (-not (Test-OnboardJsonObject $orgRaw)) {
        $errors.Add('organization must be a JSON object with at least displayName, defaultDomain and defaultUsageLocation.')
        $orgRaw = $null
    }
    $orgDisplayName = ConvertTo-OnboardText (Get-OnboardJsonProperty $orgRaw 'displayName' '')
    if ([string]::IsNullOrWhiteSpace($orgDisplayName)) { $errors.Add('organization.displayName is required.') }
    $orgCompanyName = ConvertTo-OnboardText (Get-OnboardJsonProperty $orgRaw 'companyName' '')
    if ([string]::IsNullOrWhiteSpace($orgCompanyName)) { $orgCompanyName = $orgDisplayName }
    $defaultDomain = (ConvertTo-OnboardText (Get-OnboardJsonProperty $orgRaw 'defaultDomain' '')).ToLowerInvariant()
    if ([string]::IsNullOrWhiteSpace($defaultDomain)) {
        $errors.Add('organization.defaultDomain is required (for example contoso.com).')
    } elseif ($defaultDomain -notmatch $domainRegex) {
        $errors.Add(("organization.defaultDomain '{0}' is not a valid domain name." -f $defaultDomain))
    }
    $allowedDomains = [System.Collections.Generic.List[string]]::new()
    $allowedDomainsRaw = Get-OnboardJsonArrayProperty $orgRaw 'allowedDomains' @()
    foreach ($item in @($allowedDomainsRaw)) {
        $dom = (ConvertTo-OnboardText $item).ToLowerInvariant()
        if ([string]::IsNullOrWhiteSpace($dom)) { continue }
        if ($dom -notmatch $domainRegex) {
            $errors.Add(("organization.allowedDomains entry '{0}' is not a valid domain name." -f $dom))
            continue
        }
        if (-not ($allowedDomains -contains $dom)) { $allowedDomains.Add($dom) }
    }
    if ($allowedDomains.Count -eq 0) {
        if ($defaultDomain -match $domainRegex) {
            $allowedDomains.Add($defaultDomain)
            $warnings.Add(('organization.allowedDomains is empty; using defaultDomain ({0}) only.' -f $defaultDomain))
        } else {
            $errors.Add('organization.allowedDomains must contain at least one valid domain.')
        }
    } elseif (($defaultDomain -match $domainRegex) -and -not ($allowedDomains -contains $defaultDomain)) {
        $allowedDomains.Insert(0, $defaultDomain)
        $warnings.Add(('organization.defaultDomain ({0}) was added to allowedDomains.' -f $defaultDomain))
    }
    $orgLanguage = ConvertTo-OnboardText (Get-OnboardJsonProperty $orgRaw 'defaultLanguage' 'en-US')
    if ([string]::IsNullOrWhiteSpace($orgLanguage)) { $orgLanguage = 'en-US' }
    $orgLogoPath = ConvertTo-OnboardText (Get-OnboardJsonProperty $orgRaw 'logoPath' '')
    if (-not [string]::IsNullOrWhiteSpace($orgLogoPath)) {
        $logoExt = ''
        try { $logoExt = [System.IO.Path]::GetExtension($orgLogoPath).ToLowerInvariant() } catch { $logoExt = '' }
        if (@('.jpg', '.jpeg', '.png', '.gif') -notcontains $logoExt) {
            $errors.Add("organization.logoPath must be a .jpg, .jpeg, .png or .gif image file.")
            $orgLogoPath = ''
        }
    }

    # ---- usageLocations ----------------------------------------------------------------------------
    $usageList = [System.Collections.Generic.List[object]]::new()
    $usageCodes = [System.Collections.Generic.List[string]]::new()
    $ulRaw = Get-OnboardJsonArrayProperty $root 'usageLocations' @()
    if ($null -ne $ulRaw -and -not ($ulRaw -is [System.Collections.IEnumerable]) -or ($ulRaw -is [string])) {
        $errors.Add('usageLocations must be an array of objects with code and name.')
        $ulRaw = @()
    }
    foreach ($u in @($ulRaw)) {
        if (-not (Test-OnboardJsonObject $u)) { $errors.Add('Each usageLocations entry must be a JSON object.'); continue }
        $code = (ConvertTo-OnboardText (Get-OnboardJsonProperty $u 'code' '')).ToUpperInvariant()
        if ($code -notmatch '^[A-Z]{2}$') {
            $errors.Add(("usageLocations entry has an invalid code '{0}'. Use a two-letter ISO 3166-1 alpha-2 code such as US or GB." -f $code))
            continue
        }
        if ($usageCodes -contains $code) { $errors.Add(("usageLocations contains duplicate code '{0}'." -f $code)); continue }
        $name = ConvertTo-OnboardText (Get-OnboardJsonProperty $u 'name' '')
        if ([string]::IsNullOrWhiteSpace($name)) { $name = $code }
        $isDefault = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $u 'default' $false) $false
        $usageCodes.Add($code)
        $usageList.Add([ordered]@{ code = $code; name = $name; isDefault = $isDefault })
    }
    if ($usageList.Count -eq 0) {
        $errors.Add('usageLocations must contain at least one entry (for example { "code": "US", "name": "United States", "default": true }).')
    } else {
        $defaultCount = @($usageList | Where-Object { $_.isDefault }).Count
        if ($defaultCount -eq 0) {
            $usageList[0].isDefault = $true
            $warnings.Add(('No usageLocations entry is marked as default; using {0}.' -f $usageList[0].code))
        } elseif ($defaultCount -gt 1) {
            $kept = $false
            foreach ($u in $usageList) {
                if ($u.isDefault -and -not $kept) { $kept = $true } elseif ($u.isDefault) { $u.isDefault = $false }
            }
            $warnings.Add('More than one usageLocations entry was marked as default; only the first one is used.')
        }
    }
    $defaultUsageLocation = (ConvertTo-OnboardText (Get-OnboardJsonProperty $orgRaw 'defaultUsageLocation' '')).ToUpperInvariant()
    if ([string]::IsNullOrWhiteSpace($defaultUsageLocation)) {
        if ($usageList.Count -gt 0) {
            $defaultUsageLocation = [string](@($usageList | Where-Object { $_.isDefault })[0].code)
            $warnings.Add(('organization.defaultUsageLocation is not set; using {0}.' -f $defaultUsageLocation))
        }
    } elseif (-not ($usageCodes -contains $defaultUsageLocation)) {
        $errors.Add(("organization.defaultUsageLocation '{0}' is not listed in usageLocations." -f $defaultUsageLocation))
    }

    # ---- username ----------------------------------------------------------------------------------
    $uRaw = Get-OnboardJsonProperty $root 'username' $null
    if (-not (Test-OnboardJsonObject $uRaw)) {
        $errors.Add('username must be a JSON object with a formats array.')
        $uRaw = $null
    }
    $usernameMaxLength = ConvertTo-OnboardStrictInt (Get-OnboardJsonProperty $uRaw 'maxLength' 64)
    if ($null -eq $usernameMaxLength -or $usernameMaxLength -lt 8 -or $usernameMaxLength -gt 64) {
        $errors.Add('username.maxLength must be an integer between 8 and 64 (default 64).')
        $usernameMaxLength = 64
    }
    $usernameLowercase = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $uRaw 'lowercase' $true) $true
    $usernameStripDiacritics = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $uRaw 'stripDiacritics' $true) $true

    $formats = [System.Collections.Generic.List[object]]::new()
    $formatIds = [System.Collections.Generic.List[string]]::new()
    $formatsRaw = Get-OnboardJsonArrayProperty $uRaw 'formats' @()
    if ($null -ne $formatsRaw -and (($formatsRaw -is [string]) -or -not ($formatsRaw -is [System.Collections.IEnumerable]))) {
        $errors.Add('username.formats must be an array of format objects.')
        $formatsRaw = @()
    }
    foreach ($f in @($formatsRaw)) {
        if (-not (Test-OnboardJsonObject $f)) { $errors.Add('Each username.formats entry must be a JSON object.'); continue }
        $enabled = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $f 'enabled' $true) $true
        if (-not $enabled) { continue }
        $fid = ConvertTo-OnboardText (Get-OnboardJsonProperty $f 'id' '')
        $pattern = ConvertTo-OnboardText (Get-OnboardJsonProperty $f 'pattern' '')
        $label = ConvertTo-OnboardText (Get-OnboardJsonProperty $f 'label' '')
        if ([string]::IsNullOrWhiteSpace($fid) -or ($fid -notmatch $idRegex)) {
            $errors.Add(("username format id '{0}' is invalid. Use letters, digits, dots, underscores or hyphens." -f $fid))
            continue
        }
        if ($formatIds -contains $fid) { $errors.Add(("username format id '{0}' is duplicated." -f $fid)); continue }
        if ([string]::IsNullOrWhiteSpace($pattern)) { $errors.Add(("username format '{0}' is missing a pattern." -f $fid)); continue }
        $stripped = $pattern.Replace('{first}', '').Replace('{last}', '').Replace('{f}', '').Replace('{l}', '')
        if ($stripped.Contains('{') -or $stripped.Contains('}')) {
            $errors.Add(("username format '{0}' contains an unknown token '{1}'. Supported tokens: {{first}}, {{last}}, {{f}}, {{l}}." -f $fid, $pattern))
            continue
        }
        if (($pattern -notlike '*{first}*') -and ($pattern -notlike '*{last}*')) {
            $errors.Add(("username format '{0}' must include {{first}} or {{last}}." -f $fid))
            continue
        }
        if ([string]::IsNullOrWhiteSpace($label)) { $label = $pattern }
        $formatIds.Add($fid)
        $formats.Add([ordered]@{ id = $fid; label = $label; pattern = $pattern })
    }
    if ($formats.Count -eq 0) {
        $errors.Add('username.formats must contain at least one enabled, valid format (for example { "id": "flast", "pattern": "{f}{last}" }).')
    }
    $colRaw = Get-OnboardJsonProperty $uRaw 'collision' $null
    $collisionMax = ConvertTo-OnboardStrictInt (Get-OnboardJsonProperty $colRaw 'maxAttempts' 25)
    if ($null -eq $collisionMax -or $collisionMax -lt 1 -or $collisionMax -gt 100) {
        $errors.Add('username.collision.maxAttempts must be an integer between 1 and 100 (default 25).')
        $collisionMax = 25
    }
    $collisionStart = ConvertTo-OnboardStrictInt (Get-OnboardJsonProperty $colRaw 'suffixStart' 1)
    if ($null -eq $collisionStart -or $collisionStart -lt 1 -or $collisionStart -gt 9999) {
        $errors.Add('username.collision.suffixStart must be an integer between 1 and 9999 (default 1).')
        $collisionStart = 1
    }
    $reservedList = [System.Collections.Generic.List[string]]::new()
    $reservedRaw = Get-OnboardJsonArrayProperty $uRaw 'reserved' @()
    foreach ($r in @($reservedRaw)) {
        $rv = (ConvertTo-OnboardText $r).ToLowerInvariant()
        if ([string]::IsNullOrWhiteSpace($rv)) { continue }
        if (-not ($reservedList -contains $rv)) { $reservedList.Add($rv) }
    }

    # ---- licenses catalog --------------------------------------------------------------------------
    $licenses = [System.Collections.Generic.List[object]]::new()
    $licenseKeys = [System.Collections.Generic.List[string]]::new()
    $skuPartOwners = @{}
    $licRaw = Get-OnboardJsonArrayProperty $root 'licenses' @()
    if ($null -ne $licRaw -and (($licRaw -is [string]) -or -not ($licRaw -is [System.Collections.IEnumerable]))) {
        $errors.Add('licenses must be an array of license objects.')
        $licRaw = @()
    }
    foreach ($l in @($licRaw)) {
        if (-not (Test-OnboardJsonObject $l)) { $errors.Add('Each licenses entry must be a JSON object.'); continue }
        $lkey = ConvertTo-OnboardText (Get-OnboardJsonProperty $l 'key' '')
        if ([string]::IsNullOrWhiteSpace($lkey) -or ($lkey -notmatch $idRegex)) {
            $errors.Add(("licenses entry has an invalid key '{0}'." -f $lkey))
            continue
        }
        if ($licenseKeys -contains $lkey) { $errors.Add(("licenses contains duplicate key '{0}'." -f $lkey)); continue }
        $skuPart = (ConvertTo-OnboardText (Get-OnboardJsonProperty $l 'skuPartNumber' '')).ToUpperInvariant()
        if ([string]::IsNullOrWhiteSpace($skuPart)) {
            $errors.Add(("licenses entry '{0}' is missing skuPartNumber (for example SPE_E3)." -f $lkey))
            continue
        }
        $ldisplay = ConvertTo-OnboardText (Get-OnboardJsonProperty $l 'displayName' '')
        if ([string]::IsNullOrWhiteSpace($ldisplay)) { $ldisplay = $skuPart }
        $disabled = [System.Collections.Generic.List[string]]::new()
        $disabledBad = $false
        $disabledPlansRaw = Get-OnboardJsonArrayProperty $l 'disabledPlans' @()
        foreach ($dp in @($disabledPlansRaw)) {
            $dpv = ConvertTo-OnboardText $dp
            if ([string]::IsNullOrWhiteSpace($dpv)) { continue }
            if ($dpv -notmatch $guidRegex) {
                $errors.Add(("licenses entry '{0}' has an invalid disabledPlans GUID '{1}'." -f $lkey, $dpv))
                $disabledBad = $true
            } else {
                $disabled.Add($dpv)
            }
        }
        if ($disabledBad) { continue }
        if ($skuPartOwners.ContainsKey($skuPart)) {
            $errors.Add(("licenses entries '{0}' and '{1}' both use skuPartNumber '{2}'. Use one license key per SKU." -f $skuPartOwners[$skuPart], $lkey, $skuPart))
            continue
        }
        $skuPartOwners[$skuPart] = $lkey
        $licenseKeys.Add($lkey)
        $licenses.Add([ordered]@{ key = $lkey; displayName = $ldisplay; skuPartNumber = $skuPart; disabledPlans = @($disabled) })
    }

    # ---- groups catalog ----------------------------------------------------------------------------
    $groups = [System.Collections.Generic.List[object]]::new()
    $groupKeys = [System.Collections.Generic.List[string]]::new()
    $grpRaw = Get-OnboardJsonArrayProperty $root 'groups' @()
    if ($null -ne $grpRaw -and (($grpRaw -is [string]) -or -not ($grpRaw -is [System.Collections.IEnumerable]))) {
        $errors.Add('groups must be an array of group objects.')
        $grpRaw = @()
    }
    foreach ($g in @($grpRaw)) {
        if (-not (Test-OnboardJsonObject $g)) { $errors.Add('Each groups entry must be a JSON object.'); continue }
        $gkey = ConvertTo-OnboardText (Get-OnboardJsonProperty $g 'key' '')
        if ([string]::IsNullOrWhiteSpace($gkey) -or ($gkey -notmatch $idRegex)) {
            $errors.Add(("groups entry has an invalid key '{0}'." -f $gkey))
            continue
        }
        if ($groupKeys -contains $gkey) { $errors.Add(("groups contains duplicate key '{0}'." -f $gkey)); continue }
        $gdisplay = ConvertTo-OnboardText (Get-OnboardJsonProperty $g 'displayName' '')
        if ([string]::IsNullOrWhiteSpace($gdisplay)) {
            $errors.Add(("groups entry '{0}' is missing displayName." -f $gkey))
            continue
        }
        $gid = ConvertTo-OnboardText (Get-OnboardJsonProperty $g 'id' '')
        if (-not [string]::IsNullOrWhiteSpace($gid) -and ($gid -notmatch $guidRegex)) {
            $errors.Add(("groups entry '{0}' has an invalid id '{1}'. It must be a group object ID (GUID) or empty." -f $gkey, $gid))
            continue
        }
        $groupKeys.Add($gkey)
        $groups.Add([ordered]@{ key = $gkey; displayName = $gdisplay; id = $gid })
    }

    # ---- locations ---------------------------------------------------------------------------------
    $locations = [System.Collections.Generic.List[object]]::new()
    $locationIds = [System.Collections.Generic.List[string]]::new()
    $locRaw = Get-OnboardJsonArrayProperty $root 'locations' @()
    if ($null -ne $locRaw -and (($locRaw -is [string]) -or -not ($locRaw -is [System.Collections.IEnumerable]))) {
        $errors.Add('locations must be an array of location objects.')
        $locRaw = @()
    }
    foreach ($loc in @($locRaw)) {
        if (-not (Test-OnboardJsonObject $loc)) { $errors.Add('Each locations entry must be a JSON object.'); continue }
        $lid = ConvertTo-OnboardText (Get-OnboardJsonProperty $loc 'id' '')
        if ([string]::IsNullOrWhiteSpace($lid) -or ($lid -notmatch $idRegex)) {
            $errors.Add(("locations entry has an invalid id '{0}'." -f $lid)); continue
        }
        if ($locationIds -contains $lid) { $errors.Add(("locations contains duplicate id '{0}'." -f $lid)); continue }
        $lname = ConvertTo-OnboardText (Get-OnboardJsonProperty $loc 'name' '')
        if ([string]::IsNullOrWhiteSpace($lname)) { $errors.Add(("locations entry '{0}' is missing name." -f $lid)); continue }
        $locUsage = (ConvertTo-OnboardText (Get-OnboardJsonProperty $loc 'usageLocation' '')).ToUpperInvariant()
        if ($locUsage -notmatch '^[A-Z]{2}$') {
            $errors.Add(("locations entry '{0}' must define a two-letter usageLocation (for example US)." -f $lid)); continue
        }
        if ($usageCodes.Count -gt 0 -and -not ($usageCodes -contains $locUsage)) {
            $warnings.Add(("locations entry '{0}' uses usageLocation '{1}' which is not listed in usageLocations." -f $lid, $locUsage))
        }
        $locationIds.Add($lid)
        $locations.Add([ordered]@{
                id                = $lid
                name              = $lname
                usageLocation     = $locUsage
                office            = ConvertTo-OnboardText (Get-OnboardJsonProperty $loc 'office' '')
                companyName       = ConvertTo-OnboardText (Get-OnboardJsonProperty $loc 'companyName' '')
                streetAddress     = ConvertTo-OnboardText (Get-OnboardJsonProperty $loc 'streetAddress' '')
                city              = ConvertTo-OnboardText (Get-OnboardJsonProperty $loc 'city' '')
                state             = ConvertTo-OnboardText (Get-OnboardJsonProperty $loc 'state' '')
                postalCode        = ConvertTo-OnboardText (Get-OnboardJsonProperty $loc 'postalCode' '')
                country           = ConvertTo-OnboardText (Get-OnboardJsonProperty $loc 'country' '')
                phone             = ConvertTo-OnboardText (Get-OnboardJsonProperty $loc 'phone' '')
                preferredLanguage = ConvertTo-OnboardText (Get-OnboardJsonProperty $loc 'preferredLanguage' '')
            })
    }
    if ($locations.Count -eq 0) {
        $errors.Add('locations must contain at least one valid location.')
    }

    # ---- departments -------------------------------------------------------------------------------
    $departments = [System.Collections.Generic.List[object]]::new()
    $departmentIds = [System.Collections.Generic.List[string]]::new()
    $departmentNames = [System.Collections.Generic.List[string]]::new()
    $deptRaw = Get-OnboardJsonArrayProperty $root 'departments' @()
    if ($null -ne $deptRaw -and (($deptRaw -is [string]) -or -not ($deptRaw -is [System.Collections.IEnumerable]))) {
        $errors.Add('departments must be an array of department objects.')
        $deptRaw = @()
    }
    foreach ($d in @($deptRaw)) {
        if (-not (Test-OnboardJsonObject $d)) { $errors.Add('Each departments entry must be a JSON object.'); continue }
        $did = ConvertTo-OnboardText (Get-OnboardJsonProperty $d 'id' '')
        if ([string]::IsNullOrWhiteSpace($did) -or ($did -notmatch $idRegex)) {
            $errors.Add(("departments entry has an invalid id '{0}'." -f $did)); continue
        }
        if ($departmentIds -contains $did) { $errors.Add(("departments contains duplicate id '{0}'." -f $did)); continue }
        $dname = ConvertTo-OnboardText (Get-OnboardJsonProperty $d 'name' '')
        if ([string]::IsNullOrWhiteSpace($dname)) { $errors.Add(("departments entry '{0}' is missing name." -f $did)); continue }
        if ($departmentNames -contains $dname) { $errors.Add(("departments contains duplicate name '{0}'." -f $dname)); continue }

        $defaultLoc = ConvertTo-OnboardText (Get-OnboardJsonProperty $d 'defaultLocationId' '')
        if (-not [string]::IsNullOrWhiteSpace($defaultLoc) -and -not ($locationIds -contains $defaultLoc)) {
            $errors.Add(("departments entry '{0}' references unknown defaultLocationId '{1}'." -f $did, $defaultLoc))
            $defaultLoc = ''
        }

        $jobTitles = [System.Collections.Generic.List[string]]::new()
        $jobTitlesRaw = Get-OnboardJsonArrayProperty $d 'jobTitles' @()
        foreach ($jt in @($jobTitlesRaw)) {
            $jtv = ConvertTo-OnboardText $jt
            if ([string]::IsNullOrWhiteSpace($jtv)) { continue }
            if (-not ($jobTitles -contains $jtv)) { $jobTitles.Add($jtv) }
        }
        $defaultTitle = ConvertTo-OnboardText (Get-OnboardJsonProperty $d 'defaultJobTitle' '')
        if (-not [string]::IsNullOrWhiteSpace($defaultTitle)) {
            if (-not ($jobTitles -contains $defaultTitle)) {
                $errors.Add(("departments entry '{0}' defaultJobTitle '{1}' is not listed in its jobTitles." -f $did, $defaultTitle))
            }
        } elseif ($jobTitles.Count -gt 0) {
            $defaultTitle = [string]$jobTitles[0]
        }

        $deptLicenses = [System.Collections.Generic.List[string]]::new()
        $deptLicenseKeysRaw = Get-OnboardJsonArrayProperty $d 'licenseKeys' @()
        foreach ($lk in @($deptLicenseKeysRaw)) {
            $lkv = ConvertTo-OnboardText $lk
            if ([string]::IsNullOrWhiteSpace($lkv)) { continue }
            if (-not ($licenseKeys -contains $lkv)) {
                $errors.Add(("departments entry '{0}' references unknown license key '{1}'." -f $did, $lkv))
                continue
            }
            if (-not ($deptLicenses -contains $lkv)) { $deptLicenses.Add($lkv) }
        }
        # Optional department default licenses by SKU part number (for tenant-discovered licenses).
        $deptLicenseSkus = [System.Collections.Generic.List[string]]::new()
        $deptSkuRaw = Get-OnboardJsonArrayProperty $d 'licenseSkuPartNumbers' @()
        if ($null -ne $deptSkuRaw -and (($deptSkuRaw -is [string]) -or -not ($deptSkuRaw -is [System.Collections.IEnumerable]))) {
            $errors.Add(("departments entry '{0}' licenseSkuPartNumbers must be an array of SKU part numbers." -f $did))
            $deptSkuRaw = @()
        }
        foreach ($lsk in @($deptSkuRaw)) {
            $lskv = (ConvertTo-OnboardText $lsk).ToUpperInvariant()
            if ([string]::IsNullOrWhiteSpace($lskv)) { continue }
            if ($lskv -notmatch '^[A-Z0-9_.-]+$') {
                $errors.Add(("departments entry '{0}' has an invalid licenseSkuPartNumbers value '{1}'." -f $did, $lskv))
                continue
            }
            if (-not ($deptLicenseSkus -contains $lskv)) { $deptLicenseSkus.Add($lskv) }
        }
        $deptGroups = [System.Collections.Generic.List[string]]::new()
        $deptGroupKeysRaw = Get-OnboardJsonArrayProperty $d 'groupKeys' @()
        foreach ($gk in @($deptGroupKeysRaw)) {
            $gkv = ConvertTo-OnboardText $gk
            if ([string]::IsNullOrWhiteSpace($gkv)) { continue }
            if (-not ($groupKeys -contains $gkv)) {
                $errors.Add(("departments entry '{0}' references unknown group key '{1}'." -f $did, $gkv))
                continue
            }
            if (-not ($deptGroups -contains $gkv)) { $deptGroups.Add($gkv) }
        }

        $departmentIds.Add($did)
        $departmentNames.Add($dname)
        $departments.Add([ordered]@{
                id                = $did
                name              = $dname
                defaultLocationId = $defaultLoc
                jobTitles         = @($jobTitles)
                defaultJobTitle   = $defaultTitle
                licenseKeys       = @($deptLicenses)
                licenseSkuPartNumbers = @($deptLicenseSkus)
                groupKeys         = @($deptGroups)
            })
    }
    if ($departments.Count -eq 0) {
        $errors.Add('departments must contain at least one valid department.')
    }

    # ---- defaults ----------------------------------------------------------------------------------
    $defRaw = Get-OnboardJsonProperty $root 'defaults' $null
    if ($null -ne $defRaw -and -not (Test-OnboardJsonObject $defRaw)) {
        $errors.Add('defaults must be a JSON object when present.')
        $defRaw = $null
    }
    $defaultDept = ConvertTo-OnboardText (Get-OnboardJsonProperty $defRaw 'departmentId' '')
    if (-not [string]::IsNullOrWhiteSpace($defaultDept) -and -not ($departmentIds -contains $defaultDept)) {
        $errors.Add(("defaults.departmentId references unknown department '{0}'." -f $defaultDept))
        $defaultDept = ''
    }
    $defaultLoc = ConvertTo-OnboardText (Get-OnboardJsonProperty $defRaw 'locationId' '')
    if (-not [string]::IsNullOrWhiteSpace($defaultLoc) -and -not ($locationIds -contains $defaultLoc)) {
        $errors.Add(("defaults.locationId references unknown location '{0}'." -f $defaultLoc))
        $defaultLoc = ''
    }
    $defaultAccountEnabled = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $defRaw 'accountEnabled' $true) $true

    # ---- requirements ------------------------------------------------------------------------------
    $reqRaw = Get-OnboardJsonProperty $root 'requirements' $null
    if ($null -ne $reqRaw -and -not (Test-OnboardJsonObject $reqRaw)) {
        $errors.Add('requirements must be a JSON object when present.')
        $reqRaw = $null
    }
    $requirements = [ordered]@{
        requireDepartment      = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $reqRaw 'requireDepartment' $true) $true
        requireLocation        = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $reqRaw 'requireLocation' $true) $true
        requireJobTitle        = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $reqRaw 'requireJobTitle' $false) $false
        requireManager         = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $reqRaw 'requireManager' $false) $false
        requireLicense         = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $reqRaw 'requireLicense' $false) $false
        requireAtLeastOneGroup = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $reqRaw 'requireAtLeastOneGroup' $false) $false
    }
    # Licenses are discovered from the connected tenant, so an empty licenses array is valid even
    # when requireLicense is true; the requirement is enforced at plan/run time against the tenant.
    if ($requirements.requireAtLeastOneGroup -and $groups.Count -eq 0) {
        $errors.Add('requirements.requireAtLeastOneGroup is true but the groups catalog is empty.')
    }

    # ---- password ----------------------------------------------------------------------------------
    $pwdRaw = Get-OnboardJsonProperty $root 'password' $null
    if ($null -ne $pwdRaw -and -not (Test-OnboardJsonObject $pwdRaw)) {
        $errors.Add('password must be a JSON object when present.')
        $pwdRaw = $null
    }
    $passwordLength = ConvertTo-OnboardStrictInt (Get-OnboardJsonProperty $pwdRaw 'length' 16)
    if ($null -eq $passwordLength -or $passwordLength -lt 12 -or $passwordLength -gt 64) {
        $errors.Add('password.length must be an integer between 12 and 64 (default 16).')
        $passwordLength = 16
    }
    $passwordRequireChange = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $pwdRaw 'requireChangeNextSignIn' $true) $true
    $passwordStyle = (ConvertTo-OnboardText (Get-OnboardJsonProperty $pwdRaw 'style' 'memorable')).ToLowerInvariant()
    if (@('memorable', 'random') -notcontains $passwordStyle) {
        $errors.Add("password.style must be 'memorable' or 'random' (default memorable).")
        $passwordStyle = 'memorable'
    }
    $passwordWordCount = ConvertTo-OnboardStrictInt (Get-OnboardJsonProperty $pwdRaw 'wordCount' 4)
    if ($null -eq $passwordWordCount -or $passwordWordCount -lt 3 -or $passwordWordCount -gt 8) {
        $errors.Add('password.wordCount must be an integer between 3 and 8 (default 4).')
        $passwordWordCount = 4
    }
    $passwordSeparator = ConvertTo-OnboardText (Get-OnboardJsonProperty $pwdRaw 'separator' '-')
    if (@(',', '-', '.') -notcontains $passwordSeparator) {
        $errors.Add("password.separator must be one of: comma (,), dash (-) or dot (.) (default -).")
        $passwordSeparator = '-'
    }

    # ---- options -----------------------------------------------------------------------------------
    $optRaw = Get-OnboardJsonProperty $root 'options' $null
    if ($null -ne $optRaw -and -not (Test-OnboardJsonObject $optRaw)) {
        $errors.Add('options must be a JSON object when present.')
        $optRaw = $null
    }
    $hideGroupAssignedLicenses = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $optRaw 'hideGroupAssignedLicenses' $false) $false
    $permissionProfile = (ConvertTo-OnboardText (Get-OnboardJsonProperty $optRaw 'permissionProfile' 'provisioning')).ToLowerInvariant()
    if (@('provisioning', 'readonly') -notcontains $permissionProfile) {
        $errors.Add("options.permissionProfile must be 'provisioning' or 'readonly' (default provisioning).")
        $permissionProfile = 'provisioning'
    }
    $contractorRaw = Get-OnboardJsonProperty $optRaw 'contractor' $null
    if ($null -ne $contractorRaw -and -not (Test-OnboardJsonObject $contractorRaw)) {
        $errors.Add('options.contractor must be a JSON object when present.')
        $contractorRaw = $null
    }
    $contractorEnabled = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $contractorRaw 'enabled' $true) $true
    $allGroupKeys = @($groups | ForEach-Object { [string]$_.key })
    $contractorExcludeKeys = [System.Collections.Generic.List[string]]::new()
    $excludeRaw = Get-OnboardJsonArrayProperty $contractorRaw 'excludeGroupKeys' @()
    if ($null -ne $excludeRaw -and (($excludeRaw -is [string]) -or -not ($excludeRaw -is [System.Collections.IEnumerable]))) {
        $errors.Add('options.contractor.excludeGroupKeys must be an array of group keys.')
        $excludeRaw = @()
    }
    foreach ($ek in @($excludeRaw)) {
        $ekey = ConvertTo-OnboardText $ek
        if ([string]::IsNullOrWhiteSpace($ekey)) { continue }
        if ($allGroupKeys -notcontains $ekey) { $errors.Add(("options.contractor.excludeGroupKeys references unknown group key '{0}'." -f $ekey)); continue }
        if (-not $contractorExcludeKeys.Contains($ekey)) { $contractorExcludeKeys.Add($ekey) }
    }
    $contractorExtraKeys = [System.Collections.Generic.List[string]]::new()
    $extraRaw = Get-OnboardJsonArrayProperty $contractorRaw 'extraGroupKeys' @()
    if ($null -ne $extraRaw -and (($extraRaw -is [string]) -or -not ($extraRaw -is [System.Collections.IEnumerable]))) {
        $errors.Add('options.contractor.extraGroupKeys must be an array of group keys.')
        $extraRaw = @()
    }
    foreach ($xk in @($extraRaw)) {
        $xkey = ConvertTo-OnboardText $xk
        if ([string]::IsNullOrWhiteSpace($xkey)) { continue }
        if ($allGroupKeys -notcontains $xkey) { $errors.Add(("options.contractor.extraGroupKeys references unknown group key '{0}'." -f $xkey)); continue }
        if (-not $contractorExtraKeys.Contains($xkey)) { $contractorExtraKeys.Add($xkey) }
    }
    # options.temporaryAccessPass
    $tapRaw = Get-OnboardJsonProperty $optRaw 'temporaryAccessPass' $null
    if ($null -ne $tapRaw -and -not (Test-OnboardJsonObject $tapRaw)) {
        $errors.Add('options.temporaryAccessPass must be a JSON object when present.')
        $tapRaw = $null
    }
    $tapEnabled = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $tapRaw 'enabled' $true) $true
    $tapLifetime = ConvertTo-OnboardStrictInt (Get-OnboardJsonProperty $tapRaw 'defaultLifetimeMinutes' 60)
    if ($null -eq $tapLifetime -or $tapLifetime -lt 10 -or $tapLifetime -gt 480) {
        $errors.Add('options.temporaryAccessPass.defaultLifetimeMinutes must be an integer between 10 and 480 (default 60).')
        $tapLifetime = 60
    }
    $tapOneTime = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $tapRaw 'defaultOneTimeUse' $true) $true

    # options.lifecycle
    $lifeRaw = Get-OnboardJsonProperty $optRaw 'lifecycle' $null
    if ($null -ne $lifeRaw -and -not (Test-OnboardJsonObject $lifeRaw)) {
        $errors.Add('options.lifecycle must be a JSON object when present.')
        $lifeRaw = $null
    }
    $lifecycleEnabled = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $lifeRaw 'enabled' $true) $true

    # options.retry
    $retryRaw = Get-OnboardJsonProperty $optRaw 'retry' $null
    if ($null -ne $retryRaw -and -not (Test-OnboardJsonObject $retryRaw)) {
        $errors.Add('options.retry must be a JSON object when present.')
        $retryRaw = $null
    }
    $retryMaxAttempts = ConvertTo-OnboardStrictInt (Get-OnboardJsonProperty $retryRaw 'maxAttempts' 4)
    if ($null -eq $retryMaxAttempts -or $retryMaxAttempts -lt 1 -or $retryMaxAttempts -gt 10) {
        $errors.Add('options.retry.maxAttempts must be an integer between 1 and 10 (default 4).')
        $retryMaxAttempts = 4
    }
    $retryBaseDelayMs = ConvertTo-OnboardStrictInt (Get-OnboardJsonProperty $retryRaw 'baseDelayMs' 500)
    if ($null -eq $retryBaseDelayMs -or $retryBaseDelayMs -lt 0 -or $retryBaseDelayMs -gt 60000) {
        $errors.Add('options.retry.baseDelayMs must be an integer between 0 and 60000 (default 500).')
        $retryBaseDelayMs = 500
    }
    $retryMaxDelayMs = ConvertTo-OnboardStrictInt (Get-OnboardJsonProperty $retryRaw 'maxDelayMs' 30000)
    if ($null -eq $retryMaxDelayMs -or $retryMaxDelayMs -lt 0 -or $retryMaxDelayMs -gt 300000) {
        $errors.Add('options.retry.maxDelayMs must be an integer between 0 and 300000 (default 30000).')
        $retryMaxDelayMs = 30000
    }
    if ($retryMaxDelayMs -lt $retryBaseDelayMs) { $retryMaxDelayMs = $retryBaseDelayMs }

    # options.copyAccess
    $copyRaw = Get-OnboardJsonProperty $optRaw 'copyAccess' $null
    if ($null -ne $copyRaw -and -not (Test-OnboardJsonObject $copyRaw)) {
        $errors.Add('options.copyAccess must be a JSON object when present.')
        $copyRaw = $null
    }
    $copyEnabled = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $copyRaw 'enabled' $true) $true
    $copyExcludeKeys = [System.Collections.Generic.List[string]]::new()
    $copyExcludeRaw = Get-OnboardJsonArrayProperty $copyRaw 'excludeGroupKeys' @()
    if ($null -ne $copyExcludeRaw -and (($copyExcludeRaw -is [string]) -or -not ($copyExcludeRaw -is [System.Collections.IEnumerable]))) {
        $errors.Add('options.copyAccess.excludeGroupKeys must be an array of group keys.')
        $copyExcludeRaw = @()
    }
    foreach ($ck in @($copyExcludeRaw)) {
        $ckey = ConvertTo-OnboardText $ck
        if ([string]::IsNullOrWhiteSpace($ckey)) { continue }
        if ($allGroupKeys -notcontains $ckey) { $errors.Add(("options.copyAccess.excludeGroupKeys references unknown group key '{0}'." -f $ckey)); continue }
        if (-not $copyExcludeKeys.Contains($ckey)) { $copyExcludeKeys.Add($ckey) }
    }

    # options.approval (ticket reference and optional approval webhook)
    $approvalRaw = Get-OnboardJsonProperty $optRaw 'approval' $null
    if ($null -ne $approvalRaw -and -not (Test-OnboardJsonObject $approvalRaw)) {
        $errors.Add('options.approval must be a JSON object when present.')
        $approvalRaw = $null
    }
    $requireTicket = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $approvalRaw 'requireTicket' $false) $false
    $webhookRaw = Get-OnboardJsonProperty $approvalRaw 'webhook' $null
    if ($null -ne $webhookRaw -and -not (Test-OnboardJsonObject $webhookRaw)) {
        $errors.Add('options.approval.webhook must be a JSON object when present.')
        $webhookRaw = $null
    }
    $webhookEnabled = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $webhookRaw 'enabled' $false) $false
    $webhookUrl = ConvertTo-OnboardText (Get-OnboardJsonProperty $webhookRaw 'url' '')
    if ($webhookEnabled) {
        if ([string]::IsNullOrWhiteSpace($webhookUrl) -or ($webhookUrl -notmatch '^https?://[^\s]+$')) {
            $errors.Add('options.approval.webhook.url must be an absolute http(s) URL when the webhook is enabled.')
        }
    } elseif (-not [string]::IsNullOrWhiteSpace($webhookUrl) -and ($webhookUrl -notmatch '^https?://[^\s]+$')) {
        $errors.Add('options.approval.webhook.url must be an absolute http(s) URL when present.')
    }
    $webhookTimeout = ConvertTo-OnboardStrictInt (Get-OnboardJsonProperty $webhookRaw 'timeoutSeconds' 10)
    if ($null -eq $webhookTimeout -or $webhookTimeout -lt 1 -or $webhookTimeout -gt 60) {
        $errors.Add('options.approval.webhook.timeoutSeconds must be an integer between 1 and 60 (default 10).')
        $webhookTimeout = 10
    }
    $webhookBlock = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $webhookRaw 'blockOnFailure' $false) $false
    $webhookIncludePlan = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $webhookRaw 'includePlan' $true) $true

    $options = [ordered]@{
        permissionProfile          = $permissionProfile
        hideGroupAssignedLicenses  = $hideGroupAssignedLicenses
        contractor                 = [ordered]@{
            enabled         = $contractorEnabled
            excludeGroupKeys = @($contractorExcludeKeys)
            extraGroupKeys   = @($contractorExtraKeys)
        }
        temporaryAccessPass        = [ordered]@{
            enabled                 = $tapEnabled
            defaultLifetimeMinutes  = $tapLifetime
            defaultOneTimeUse       = $tapOneTime
        }
        lifecycle                  = [ordered]@{
            enabled = $lifecycleEnabled
        }
        retry                      = [ordered]@{
            maxAttempts  = $retryMaxAttempts
            baseDelayMs  = $retryBaseDelayMs
            maxDelayMs   = $retryMaxDelayMs
        }
        copyAccess                 = [ordered]@{
            enabled          = $copyEnabled
            excludeGroupKeys = @($copyExcludeKeys)
        }
        approval                   = [ordered]@{
            requireTicket = $requireTicket
            webhook       = [ordered]@{
                enabled         = $webhookEnabled
                url             = $webhookUrl
                timeoutSeconds  = $webhookTimeout
                blockOnFailure  = $webhookBlock
                includePlan     = $webhookIncludePlan
            }
        }
    }

    # ---- safety ------------------------------------------------------------------------------------
    $safetyRaw = Get-OnboardJsonProperty $root 'safety' $null
    if ($null -ne $safetyRaw -and -not (Test-OnboardJsonObject $safetyRaw)) {
        $errors.Add('safety must be a JSON object when present.')
        $safetyRaw = $null
    }
    $maxCreates = ConvertTo-OnboardStrictInt (Get-OnboardJsonProperty $safetyRaw 'maxCreatesPerSession' 20)
    if ($null -eq $maxCreates -or $maxCreates -lt 0 -or $maxCreates -gt 1000) {
        $errors.Add('safety.maxCreatesPerSession must be an integer between 0 and 1000 (0 means no session limit; default 20).')
        $maxCreates = 20
    }
    $safety = [ordered]@{
        dryRunDefault            = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $safetyRaw 'dryRunDefault' $true) $true
        requireTypedConfirmation = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $safetyRaw 'requireTypedConfirmation' $true) $true
        maxCreatesPerSession     = $maxCreates
    }

    # ---- logging -----------------------------------------------------------------------------------
    $logRaw = Get-OnboardJsonProperty $root 'logging' $null
    if ($null -ne $logRaw -and -not (Test-OnboardJsonObject $logRaw)) {
        $errors.Add('logging must be a JSON object when present.')
        $logRaw = $null
    }
    $logging = [ordered]@{
        writeJsonSummary = ConvertTo-OnboardBoolean (Get-OnboardJsonProperty $logRaw 'writeJsonSummary' $true) $true
    }

    $config = [ordered]@{
        schemaVersion  = $schemaVersion
        organization   = [ordered]@{
            displayName          = $orgDisplayName
            companyName          = $orgCompanyName
            defaultDomain        = $defaultDomain
            allowedDomains       = @($allowedDomains)
            defaultUsageLocation = $defaultUsageLocation
            defaultLanguage      = $orgLanguage
            logoPath             = $orgLogoPath
        }
        username       = [ordered]@{
            maxLength       = $usernameMaxLength
            lowercase       = $usernameLowercase
            stripDiacritics = $usernameStripDiacritics
            formats         = @($formats)
            collision       = [ordered]@{ maxAttempts = $collisionMax; suffixStart = $collisionStart }
            reserved        = @($reservedList)
        }
        usageLocations = @($usageList)
        locations      = @($locations)
        departments    = @($departments)
        licenses       = @($licenses)
        groups         = @($groups)
        defaults       = [ordered]@{
            departmentId  = $defaultDept
            locationId    = $defaultLoc
            accountEnabled = $defaultAccountEnabled
        }
        requirements   = $requirements
        password       = [ordered]@{
            length                  = $passwordLength
            requireChangeNextSignIn = $passwordRequireChange
            style                   = $passwordStyle
            wordCount               = $passwordWordCount
            separator               = $passwordSeparator
        }
        options        = $options
        safety         = $safety
        logging        = $logging
    }

    $ok = ($errors.Count -eq 0)
    return [pscustomobject]@{
        Ok       = $ok
        Config   = $(if ($ok) { $config } else { $null })
        Partial  = $config
        Errors   = @($errors)
        Warnings = @($warnings)
        Path     = $Path
    }
}

function Read-OnboardConfig {
    <# Reads and validates a configuration file. Returns Ok, Config, Errors, Warnings, RawJson, Path and LoadedAt. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)

    $resolved = $Path
    try { $resolved = [System.IO.Path]::GetFullPath($Path) } catch { }
    if (-not (Test-Path -LiteralPath $resolved -PathType Leaf)) {
        return [pscustomobject]@{
            Ok       = $false
            Config   = $null
            Partial  = $null
            Errors   = @(("Configuration file not found: {0}" -f $resolved))
            Warnings = @()
            RawJson  = ''
            Path     = $resolved
            LoadedAt = (Get-Date).ToString('o')
        }
    }
    try {
        $raw = Get-Content -LiteralPath $resolved -Raw -Encoding UTF8 -ErrorAction Stop
    } catch {
        return [pscustomobject]@{
            Ok       = $false
            Config   = $null
            Partial  = $null
            Errors   = @(("Configuration file could not be read: {0}" -f $_.Exception.Message))
            Warnings = @()
            RawJson  = ''
            Path     = $resolved
            LoadedAt = (Get-Date).ToString('o')
        }
    }
    $result = ConvertTo-OnboardConfig -RawJson $raw -Path $resolved
    return [pscustomobject]@{
        Ok       = [bool]$result.Ok
        Config   = $result.Config
        Partial  = $result.Partial
        Errors   = @($result.Errors)
        Warnings = @($result.Warnings)
        RawJson  = $raw
        Path     = $resolved
        LoadedAt = (Get-Date).ToString('o')
    }
}

if ($CheckConfig) {
    $checkResult = Read-OnboardConfig -Path $ConfigPath
    if ($checkResult.Ok) {
        Write-Host ("Config OK: {0}" -f $checkResult.Path)
        $cfg = $checkResult.Config
        Write-Host ("  Organization : {0} ({1})" -f $cfg.organization.displayName, $cfg.organization.defaultDomain)
        Write-Host ("  Locations    : {0} | Usage locations: {1} | Departments: {2}" -f @($cfg.locations).Count, @($cfg.usageLocations).Count, @($cfg.departments).Count)
        Write-Host ("  Username     : {0} enabled format(s), suffix attempts: {1}" -f @($cfg.username.formats).Count, $cfg.username.collision.maxAttempts)
        Write-Host ("  Catalogs     : {0} license override(s), {1} group(s); assignable licenses are discovered from the tenant at connect" -f @($cfg.licenses).Count, @($cfg.groups).Count)
        Write-Host ("  Options      : permissionProfile={0}, hideGroupAssignedLicenses={1}, contractorMode={2} (exclude: {3})" -f $cfg.options.permissionProfile, $cfg.options.hideGroupAssignedLicenses, $cfg.options.contractor.enabled, $(if (@($cfg.options.contractor.excludeGroupKeys).Count -gt 0) { @($cfg.options.contractor.excludeGroupKeys) -join ', ' } else { 'none' }))
        Write-Host ("  Features     : temporaryAccessPass={0} (default {1} min, one-time={2}), lifecycle={3}, copyAccess={4}, approvalTicketRequired={5}, approvalWebhook={6}" -f $cfg.options.temporaryAccessPass.enabled, $cfg.options.temporaryAccessPass.defaultLifetimeMinutes, $cfg.options.temporaryAccessPass.defaultOneTimeUse, $cfg.options.lifecycle.enabled, $cfg.options.copyAccess.enabled, $cfg.options.approval.requireTicket, $cfg.options.approval.webhook.enabled)
        Write-Host ("  Password     : style={0}, length={1}, wordCount={2}, separator='{3}'" -f $cfg.password.style, $cfg.password.length, $cfg.password.wordCount, $cfg.password.separator)
        Write-Host ("  Safety       : dryRunDefault={0}, typedConfirmation={1}, maxCreatesPerSession={2}" -f $cfg.safety.dryRunDefault, $cfg.safety.requireTypedConfirmation, $cfg.safety.maxCreatesPerSession)
        foreach ($w in @($checkResult.Warnings)) { Write-Host ("WARN: {0}" -f $w) }
        exit 0
    }
    Write-Host ("Config INVALID: {0}" -f $checkResult.Path)
    foreach ($e in @($checkResult.Errors)) { Write-Host ("ERROR: {0}" -f $e) }
    foreach ($w in @($checkResult.Warnings)) { Write-Host ("WARN: {0}" -f $w) }
    exit 1
}

# ---------------------------------------------------------------------------------------------------
# STA relaunch (WPF requires an STA thread; pwsh defaults to MTA on Windows).
# The caller's execution policy is preserved (no -ExecutionPolicy Bypass).
# ---------------------------------------------------------------------------------------------------
if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -ne [System.Threading.ApartmentState]::STA) {
    if (-not $PSCommandPath) {
        throw 'This script must be launched from a .ps1 file so it can restart itself in STA mode.'
    }
    $hostExe = (Get-Process -Id $PID).Path
    $argList = @('-STA', '-NoProfile', '-File', ('"{0}"' -f $PSCommandPath))
    if ($PSBoundParameters.ContainsKey('ConfigPath')) { $argList += @('-ConfigPath', ('"{0}"' -f $ConfigPath)) }
    if ($PSBoundParameters.ContainsKey('LogDirectory')) { $argList += @('-LogDirectory', ('"{0}"' -f $LogDirectory)) }
    if ($ValidateOnly) { $argList += '-ValidateOnly' }
    $proc = Start-Process -FilePath $hostExe -ArgumentList $argList -PassThru -Wait
    exit $proc.ExitCode
}

# ---------------------------------------------------------------------------------------------------
# PURE HELPER FUNCTIONS (shared by the UI thread, the worker runspace and tests)
# ---------------------------------------------------------------------------------------------------

function Write-OnboardTextFile {
    <# Writes UTF-8 (no BOM) text to a file, creating the parent directory when needed. #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][AllowEmptyString()][string]$Text
    )
    $directory = Split-Path -Parent $Path
    if (-not [string]::IsNullOrWhiteSpace($directory) -and -not (Test-Path -LiteralPath $directory)) {
        $null = New-Item -ItemType Directory -Path $directory -Force -ErrorAction Stop
    }
    [System.IO.File]::WriteAllText($Path, $Text, [System.Text.UTF8Encoding]::new($false))
}

function Get-OnboardErrorText {
    <# Converts an ErrorRecord into a readable single-line message including Microsoft Graph error details. #>
    [CmdletBinding()]
    param($ErrorRecord)

    if ($null -eq $ErrorRecord) { return 'Unknown error.' }
    $msg = ''
    try { $msg = [string]$ErrorRecord.Exception.Message } catch { }
    $details = ''
    try {
        if ($ErrorRecord.ErrorDetails -and $ErrorRecord.ErrorDetails.Message) { $details = [string]$ErrorRecord.ErrorDetails.Message }
    } catch { }
    if ($details) {
        $parsed = $false
        try {
            $json = $details | ConvertFrom-Json -ErrorAction Stop
            $inner = ''
            try { if ($json.error.message) { $inner = [string]$json.error.message } } catch { }
            if ($inner) {
                if ($msg -notlike "*$inner*") { $msg = ('{0} | {1}' -f $msg, $inner) }
                $parsed = $true
            }
        } catch { }
        if (-not $parsed -and ($msg -notlike "*$details*")) {
            $msg = ('{0} | {1}' -f $msg, $details)
        }
    }
    if ([string]::IsNullOrWhiteSpace($msg)) { $msg = [string]$ErrorRecord }
    $msg = ($msg -replace '\s+', ' ').Trim()
    if ($msg.Length -gt 1500) { $msg = $msg.Substring(0, 1500) + '...' }
    return $msg
}

function ConvertTo-OnboardNameToken {
    <#
        Normalizes a name part for username generation: optional diacritic removal, a small set of
        common Latin transliterations, optional lowercasing and removal of non-alphanumeric characters.
    #>
    [CmdletBinding()]
    param(
        [string]$Text,
        [bool]$StripDiacritics = $true,
        [bool]$Lowercase = $true
    )
    if ([string]::IsNullOrWhiteSpace($Text)) { return '' }
    $value = $Text.Trim()
    if ($StripDiacritics) {
        try {
            $decomposed = $value.Normalize([System.Text.NormalizationForm]::FormD)
            $special = @{}
            $special[[string][char]0x00F8] = 'o'   # o with stroke
            $special[[string][char]0x00DF] = 'ss'  # sharp s
            $special[[string][char]0x00E6] = 'ae'  # ae ligature
            $special[[string][char]0x0153] = 'oe'  # oe ligature
            $special[[string][char]0x0142] = 'l'   # l with stroke
            $special[[string][char]0x0111] = 'd'   # d with stroke
            $special[[string][char]0x00F0] = 'd'   # eth
            $special[[string][char]0x00FE] = 'th'  # thorn
            $special[[string][char]0x0131] = 'i'   # dotless i
            $special[[string][char]0x00C6] = 'AE'
            $special[[string][char]0x00D8] = 'O'
            $special[[string][char]0x0152] = 'OE'
            $sb = New-Object System.Text.StringBuilder
            foreach ($ch in $decomposed.ToCharArray()) {
                $category = [System.Globalization.CharUnicodeInfo]::GetUnicodeCategory($ch)
                if ($category -eq [System.Globalization.UnicodeCategory]::NonSpacingMark) { continue }
                $code = [int]$ch
                if ($code -lt 128) {
                    [void]$sb.Append($ch)
                } elseif ($special.ContainsKey([string]$ch)) {
                    [void]$sb.Append([string]$special[[string]$ch])
                }
            }
            $value = $sb.ToString()
        } catch { }
    }
    if ($Lowercase) {
        $value = $value.ToLowerInvariant()
        $value = $value -replace '[^a-z0-9]', ''
    } else {
        $value = $value -replace '[^A-Za-z0-9]', ''
    }
    return $value
}

function Get-OnboardUsernameCandidates {
    <#
        Builds the ordered username candidate list from the enabled formats.
        Order: the base candidate of each enabled format in config order, then numeric suffixes
        (suffixStart .. suffixStart + maxAttempts - 1) across formats in config order. Candidates are
        de-duplicated and capped at $script:MaxUsernameCandidateCount. Pure function (no Graph calls).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Config,
        [string]$FirstName,
        [string]$LastName,
        [string]$FormatId = ''
    )

    $candidates = [System.Collections.Generic.List[object]]::new()
    $empty = [pscustomobject]@{ Candidates = @(); Error = $null }
    if ($null -eq $Config -or $null -eq $Config.username) {
        $empty.Error = 'Configuration is not loaded.'
        return $empty
    }
    $u = $Config.username
    $first = ConvertTo-OnboardNameToken -Text $FirstName -StripDiacritics ([bool]$u.stripDiacritics) -Lowercase ([bool]$u.lowercase)
    $last = ConvertTo-OnboardNameToken -Text $LastName -StripDiacritics ([bool]$u.stripDiacritics) -Lowercase ([bool]$u.lowercase)
    if ([string]::IsNullOrEmpty($first) -or [string]::IsNullOrEmpty($last)) {
        $empty.Error = 'Enter first and last names that each contain at least one letter or number.'
        return $empty
    }

    $formats = @($u.formats)
    if (-not [string]::IsNullOrWhiteSpace($FormatId)) {
        $formats = @($formats | Where-Object { [string]$_.id -ieq $FormatId })
        if ($formats.Count -eq 0) {
            $empty.Error = ("Username format '{0}' is not configured or is disabled." -f $FormatId)
            return $empty
        }
    }

    $fi = $first.Substring(0, 1)
    $li = $last.Substring(0, 1)
    $maxLen = [int]$u.maxLength
    if ($maxLen -lt 8 -or $maxLen -gt 64) { $maxLen = 64 }
    $validPattern = if ([bool]$u.lowercase) { '^[a-z0-9]([a-z0-9._-]*[a-z0-9])?$' } else { '^[A-Za-z0-9]([A-Za-z0-9._-]*[A-Za-z0-9])?$' }
    $trimChars = [char[]]@('.', '-', '_')

    $bases = [System.Collections.Generic.List[object]]::new()
    $seen = @{}
    foreach ($format in $formats) {
        $local = [string]$format.pattern
        $local = $local.Replace('{first}', $first).Replace('{last}', $last).Replace('{f}', $fi).Replace('{l}', $li)
        if ([bool]$u.lowercase) { $local = $local.ToLowerInvariant() }
        $local = $local -replace '\.{2,}', '.' -replace '_{2,}', '_' -replace '-{2,}', '-'
        $local = $local.Trim($trimChars)
        if ($local.Length -gt $maxLen) {
            $local = $local.Substring(0, $maxLen).TrimEnd($trimChars)
        }
        if ([string]::IsNullOrEmpty($local) -or ($local -notmatch $validPattern)) { continue }
        $dedupeKey = $local.ToLowerInvariant()
        if ($seen.ContainsKey($dedupeKey)) { continue }
        $seen[$dedupeKey] = $true
        $entry = [pscustomobject]@{
            LocalPart     = $local
            FormatId      = [string]$format.id
            FormatLabel   = [string]$format.label
            IsSuffix      = $false
            Suffix        = 0
            BaseLocalPart = $local
        }
        $bases.Add($entry)
        $candidates.Add($entry)
        if ($candidates.Count -ge $script:MaxUsernameCandidateCount) { break }
    }

    if ($candidates.Count -gt 0 -and $candidates.Count -lt $script:MaxUsernameCandidateCount) {
        $suffixStart = [int]$u.collision.suffixStart
        $maxAttempts = [int]$u.collision.maxAttempts
        $stop = $false
        for ($n = $suffixStart; $n -lt ($suffixStart + $maxAttempts) -and -not $stop; $n++) {
            $suffix = [string]$n
            foreach ($base in $bases) {
                if ($candidates.Count -ge $script:MaxUsernameCandidateCount) { $stop = $true; break }
                $stem = [string]$base.LocalPart
                $maxStem = $maxLen - $suffix.Length
                if ($maxStem -lt 1) { continue }
                if ($stem.Length -gt $maxStem) { $stem = $stem.Substring(0, $maxStem).TrimEnd($trimChars) }
                if ([string]::IsNullOrEmpty($stem)) { continue }
                $cand = $stem + $suffix
                if ($cand.Length -gt $maxLen) { continue }
                $dedupeKey = $cand.ToLowerInvariant()
                if ($seen.ContainsKey($dedupeKey)) { continue }
                $seen[$dedupeKey] = $true
                $candidates.Add([pscustomobject]@{
                        LocalPart     = $cand
                        FormatId      = [string]$base.FormatId
                        FormatLabel   = [string]$base.FormatLabel
                        IsSuffix      = $true
                        Suffix        = $n
                        BaseLocalPart = [string]$base.LocalPart
                    })
            }
        }
    }

    if ($candidates.Count -eq 0) {
        $empty.Error = 'No username candidates could be generated from the configured formats. Check the username formats and names.'
        return $empty
    }
    return [pscustomobject]@{ Candidates = @($candidates); Error = $null }
}

function Get-OnboardUsernameRequestKey {
    <# Builds the key used to match an availability check result to the current form inputs. #>
    [CmdletBinding()]
    param([string]$FirstName, [string]$LastName, [string]$FormatId = '', [string]$Domain = '')
    return ('{0}|{1}|{2}|{3}' -f (ConvertTo-OnboardText $FirstName).ToLowerInvariant(), (ConvertTo-OnboardText $LastName).ToLowerInvariant(), (ConvertTo-OnboardText $FormatId).ToLowerInvariant(), (ConvertTo-OnboardText $Domain).ToLowerInvariant())
}

function Test-OnboardPasswordPolicy {
    <# Validates a temporary password against the default Entra ID policy (length and 3 of 4 character classes). #>
    [CmdletBinding()]
    param(
        [AllowEmptyString()][string]$Password,
        [int]$MinLength = 8
    )
    $issues = [System.Collections.Generic.List[string]]::new()
    if ($null -eq $Password) { $Password = '' }
    if ($Password.Length -lt $MinLength) { $issues.Add(('at least {0} characters' -f $MinLength)) }
    if ($Password.Length -gt $script:MaxPasswordLength) { $issues.Add(('no more than {0} characters' -f $script:MaxPasswordLength)) }
    $classes = 0
    if ($Password -cmatch '[A-Z]') { $classes++ }
    if ($Password -cmatch '[a-z]') { $classes++ }
    if ($Password -cmatch '[0-9]') { $classes++ }
    if ($Password -cmatch '[^A-Za-z0-9]') { $classes++ }
    if ($classes -lt 3) { $issues.Add('at least 3 of: uppercase letter, lowercase letter, digit, symbol') }
    return [pscustomobject]@{ Ok = ($issues.Count -eq 0); Issues = @($issues) }
}

function Get-OnboardRandomInt {
    <# Returns a cryptographically random integer in [0, MaxExclusive) using rejection sampling (no modulo bias). #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Rng,
        [Parameter(Mandatory)][int]$MaxExclusive
    )
    if ($MaxExclusive -le 1) { return 0 }
    $bytes = New-Object byte[] 4
    $limit = [uint64]([Math]::Floor(4294967296.0 / [double]$MaxExclusive) * [double]$MaxExclusive)
    while ($true) {
        $Rng.GetBytes($bytes)
        $value = [uint64][System.BitConverter]::ToUInt32($bytes, 0)
        if ($value -lt $limit) { return [int]($value % [uint64]$MaxExclusive) }
    }
}

function New-OnboardPassword {
    <# Generates a cryptographically secure random password with all four character classes, avoiding ambiguous characters. #>
    [CmdletBinding()]
    param([int]$Length = 16)
    $upper = 'ABCDEFGHJKLMNPQRSTUVWXYZ'
    $lower = 'abcdefghijkmnopqrstuvwxyz'
    $digit = '23456789'
    $symbol = '!@#$%^&*()-_=+[]{}?'
    $sets = @($upper, $lower, $digit, $symbol)
    $target = [Math]::Max([Math]::Max($Length, $script:MinPasswordLength), $sets.Count)
    if ($target -gt 64) { $target = 64 }
    $rng = [System.Security.Cryptography.RandomNumberGenerator]::Create()
    try {
        $all = ($sets -join '')
        $chars = [System.Collections.Generic.List[char]]::new()
        foreach ($set in $sets) {
            $idx = Get-OnboardRandomInt -Rng $rng -MaxExclusive $set.Length
            $chars.Add([char]$set[$idx])
        }
        while ($chars.Count -lt $target) {
            $idx = Get-OnboardRandomInt -Rng $rng -MaxExclusive $all.Length
            $chars.Add([char]$all[$idx])
        }
        for ($i = $chars.Count - 1; $i -gt 0; $i--) {
            $j = Get-OnboardRandomInt -Rng $rng -MaxExclusive ($i + 1)
            $tmp = $chars[$i]
            $chars[$i] = $chars[$j]
            $chars[$j] = $tmp
        }
        return (-join $chars.ToArray())
    } finally {
        try { $rng.Dispose() } catch { }
    }
}

function New-OnboardMemorablePassword {
    <#
        Generates a memorable temporary password made of safe dictionary words separated by a
        punctuation character, with a random digit appended. Always meets the default policy
        (8+ characters, uppercase + lowercase + digit; plus the separator symbol class).
        Uses the same CSPRNG rejection-sampling helper as New-OnboardPassword.
    #>
    [CmdletBinding()]
    param(
        [int]$WordCount = 4,
        [string]$Separator = '-',
        [int]$MinLength = 12
    )
    $words = @(
        'Amber', 'Anchor', 'Apple', 'Arctic', 'Bamboo', 'Beacon', 'Berry', 'Breeze', 'Bridge', 'Brook',
        'Cactus', 'Canyon', 'Cedar', 'Cherry', 'Circle', 'Clover', 'Comet', 'Copper', 'Coral', 'Cotton',
        'Crystal', 'Daisy', 'Delta', 'Desert', 'Ember', 'Falcon', 'Fern', 'Flame', 'Forest', 'Frost',
        'Garden', 'Ginger', 'Glacier', 'Granite', 'Harbor', 'Hazel', 'Honey', 'Indigo', 'Island', 'Ivory',
        'Jasmine', 'Jasper', 'Jungle', 'Kettle', 'Lantern', 'Lemon', 'Linden', 'Lotus', 'Lunar', 'Magnet',
        'Mango', 'Maple', 'Marble', 'Meadow', 'Melon', 'Meteor', 'Mint', 'Mirror', 'Cloud', 'Noble',
        'North', 'Ocean', 'Olive', 'Onyx', 'Opal', 'Orbit', 'Orchid', 'Otter', 'Palm', 'Panda',
        'Paper', 'Peach', 'Pearl', 'Pebble', 'Pepper', 'Pine', 'Planet', 'Plum', 'Pocket', 'Polar',
        'Poppy', 'Prairie', 'Prism', 'Quartz', 'Quiet', 'Rabbit', 'Rainbow', 'Raven', 'Reef', 'Ribbon',
        'River', 'Robin', 'Rocket', 'Rose', 'Saffron', 'Sage', 'Sailor', 'Sand', 'Sapphire', 'Shadow',
        'Shell', 'Sierra', 'Silver', 'Snow', 'Solar', 'Spark', 'Spice', 'Spring', 'Spruce', 'Star',
        'Steam', 'Stone', 'Storm', 'Sugar', 'Summer', 'Summit', 'Swan', 'Sweet', 'Tiger', 'Timber',
        'Topaz', 'Trail', 'Tulip', 'Tundra', 'Turtle', 'Valley', 'Velvet', 'Violet', 'Walnut', 'Water',
        'Willow', 'Window', 'Winter', 'Wolf', 'Wood', 'Yellow'
    )
    if (@(',', '-', '.') -notcontains $Separator) { $Separator = '-' }
    if ($WordCount -lt 3) { $WordCount = 3 }
    if ($WordCount -gt 8) { $WordCount = 8 }
    if ($MinLength -lt $script:MinPasswordLength) { $MinLength = $script:MinPasswordLength }
    $rng = [System.Security.Cryptography.RandomNumberGenerator]::Create()
    try {
        $picked = [System.Collections.Generic.List[string]]::new()
        $used = [System.Collections.Generic.HashSet[int]]::new()
        $guard = 0
        while ($picked.Count -lt $WordCount -and $guard -lt 500) {
            $guard++
            $idx = Get-OnboardRandomInt -Rng $rng -MaxExclusive $words.Count
            if (-not $used.Add($idx)) { continue }
            $picked.Add($words[$idx])
        }
        $text = ($picked -join $Separator)
        $digit = [string](Get-OnboardRandomInt -Rng $rng -MaxExclusive 10)
        $text = $text + $digit
        while ($text.Length -lt $MinLength) {
            $text = $text + [string](Get-OnboardRandomInt -Rng $rng -MaxExclusive 10)
        }
        if ($text.Length -gt $script:MaxPasswordLength) { $text = $text.Substring(0, $script:MaxPasswordLength) }
        return $text
    } finally {
        try { $rng.Dispose() } catch { }
    }
}

function New-OnboardConfiguredPassword {
    <# Generates a temporary password using the password options from the configuration (memorable or random). #>
    [CmdletBinding()]
    param($Config)
    if ($null -eq $Config -or $null -eq $Config.password) {
        return (New-OnboardMemorablePassword -WordCount 4 -Separator '-')
    }
    $length = [int]$Config.password.length
    if ($length -lt $script:MinPasswordLength) { $length = $script:MinPasswordLength }
    if ($length -gt $script:MaxPasswordLength) { $length = $script:MaxPasswordLength }
    $style = 'memorable'
    try { if ($Config.password.style) { $style = ([string]$Config.password.style).ToLowerInvariant() } } catch { $style = 'memorable' }
    if ($style -eq 'random') {
        return (New-OnboardPassword -Length $length)
    }
    $wordCount = 4
    $separator = '-'
    try { if ($null -ne $Config.password.wordCount) { $wordCount = [int]$Config.password.wordCount } } catch { $wordCount = 4 }
    try { if ($Config.password.separator) { $separator = [string]$Config.password.separator } } catch { $separator = '-' }
    return (New-OnboardMemorablePassword -WordCount $wordCount -Separator $separator -MinLength $length)
}

function Get-OnboardGraphErrorInfo {
    <#
        Extracts a readable message, the Microsoft Graph error code (when present) and a suggested
        remediation from an ErrorRecord. Tokens and passwords are never included.
    #>
    [CmdletBinding()]
    param($ErrorRecord)

    $message = Get-OnboardErrorText -ErrorRecord $ErrorRecord
    $code = ''
    $httpStatus = ''
    if ($null -ne $ErrorRecord) {
        $details = ''
        try { if ($ErrorRecord.ErrorDetails -and $ErrorRecord.ErrorDetails.Message) { $details = [string]$ErrorRecord.ErrorDetails.Message } } catch { }
        if ($details) {
            try {
                $json = $details | ConvertFrom-Json -ErrorAction Stop
                if ($json.error -and $json.error.code) { $code = [string]$json.error.code }
            } catch { }
        }
        try {
            $resp = $ErrorRecord.Exception.Response
            if ($null -ne $resp) {
                if ($resp.StatusCode) { $httpStatus = [string]$resp.StatusCode }
            }
        } catch { }
        if (-not $code) {
            try {
                $inner = $ErrorRecord.Exception.InnerException
                if ($inner -and $inner.Message) {
                    $m = [string]$inner.Message
                    if ($m -match '"code"\s*:\s*"([^"]+)"') { $code = $Matches[1] }
                    if (-not $httpStatus -and $m -match '\b(400|401|403|404|409|429|500|503)\b') { $httpStatus = $Matches[1] }
                }
            } catch { }
        }
    }
    $remediation = ''
    switch -Regex ($code) {
        '^(Authorization_RequestDenied|Authorization_IdentityNotFound|AccessDenied)$' {
            $remediation = "Check the operator's Entra ID directory role (for example User Administrator, License Administrator or Groups Administrator) and that the delegated Graph scope was granted. Disconnect, then Connect again and retry the failed operation."
            break
        }
        '^(Authentication_Required|InvalidAuthenticationToken|InteractionRequired)$' {
            $remediation = 'The Microsoft Graph session is no longer valid. Disconnect and Connect again, then retry the failed operation.'
            break
        }
        '^(Request_BadRequest|BadRequest)$' {
            $remediation = 'One or more request values were rejected by Microsoft Graph. Check the account details and configuration, correct the values and retry the failed step.'
            break
        }
        '^(Request_ResourceNotFound|ResourceNotFound)$' {
            $remediation = 'The referenced directory object was not found. Refresh the connection inventory (Disconnect then Connect) and retry the failed step.'
            break
        }
        '^(Request_Conflict|Conflict|Directory_ObjectNotFound)$' {
            $remediation = 'The change conflicted with the current directory state. Review the object in Microsoft 365 and retry the failed step.'
            break
        }
        '^(Directory_QuotaExceeded)$' {
            $remediation = 'The tenant directory quota has been reached. Remove unused objects or purchase additional licenses, then retry.'
            break
        }
        '^(TooManyRequests|Throttled)$' {
            $remediation = 'Microsoft Graph throttled the request. Wait a moment and retry the failed step.'
            break
        }
    }
    if (-not $remediation) {
        if ($httpStatus -eq '403' -or $message -match 'Forbidden|Authorization_RequestDenied|Insufficient privileges') {
            $remediation = "Microsoft Graph refused the operation (HTTP 403). Check the operator's Entra ID directory role and the delegated scope granted to this session; Disconnect and Connect again, then retry the failed step."
        } elseif ($httpStatus -eq '404') {
            $remediation = 'The referenced object was not found. Refresh the tenant inventory (Disconnect then Connect) and retry the failed step.'
        } elseif ($httpStatus -eq '401') {
            $remediation = 'The Microsoft Graph session is no longer valid. Disconnect and Connect again, then retry the failed step.'
        } elseif ($httpStatus -eq '429') {
            $remediation = 'Microsoft Graph throttled the request. Wait a moment and retry the failed step.'
        } else {
            $remediation = "Check the Microsoft Graph error details, the operator's Entra ID directory role and the delegated scopes, then retry the failed step. The account is not deleted automatically."
        }
    }
    return [pscustomobject]@{
        Code        = $code
        Message     = $message
        HttpStatus  = $httpStatus
        Remediation = $remediation
    }
}

function Get-OnboardCultureDateDigits {
    <#
        Returns the supplied date in the culture's short-date field order with separators removed.
        Day and month are always two digits (dd/MM) and the year is four digits, so a US date such as
        12/5/2026 becomes 12052026 instead of the 7-digit 1252026.
    #>
    [CmdletBinding()]
    param(
        [datetime]$At = (Get-Date),
        [System.Globalization.CultureInfo]$Culture = $null
    )
    if ($null -eq $Culture) { $Culture = [System.Globalization.CultureInfo]::CurrentCulture }
    $dateDigits = ''
    try {
        $pattern = [string]$Culture.DateTimeFormat.ShortDatePattern
        $normalized = [System.Text.StringBuilder]::new()
        $inQuote = $false
        $i = 0
        while ($i -lt $pattern.Length) {
            $ch = $pattern[$i]
            if ($ch -eq "'") {
                if (($i + 1) -lt $pattern.Length -and $pattern[$i + 1] -eq "'") {
                    [void]$normalized.Append("''")
                    $i += 2
                    continue
                }
                $inQuote = -not $inQuote
                [void]$normalized.Append($ch)
                $i++
                continue
            }
            if (-not $inQuote -and $ch -eq '\' -and ($i + 1) -lt $pattern.Length) {
                [void]$normalized.Append($ch)
                [void]$normalized.Append($pattern[$i + 1])
                $i += 2
                continue
            }
            if (-not $inQuote -and ($ch -eq 'd' -or $ch -eq 'M' -or $ch -eq 'y')) {
                $run = 1
                while ((($i + $run) -lt $pattern.Length) -and $pattern[$i + $run] -eq $ch) { $run++ }
                if ($ch -eq 'd') { [void]$normalized.Append('dd') }
                elseif ($ch -eq 'M') { [void]$normalized.Append('MM') }
                else { [void]$normalized.Append('yyyy') }
                $i += $run
                continue
            }
            [void]$normalized.Append($ch)
            $i++
        }
        $dateDigits = $At.ToString($normalized.ToString(), $Culture)
    } catch {
        $dateDigits = $At.ToString('ddMMyyyy', [System.Globalization.CultureInfo]::InvariantCulture)
    }
    $dateDigits = $dateDigits -replace '[^0-9]', ''
    if ([string]::IsNullOrWhiteSpace($dateDigits)) { $dateDigits = $At.ToString('ddMMyyyy', [System.Globalization.CultureInfo]::InvariantCulture) }
    return $dateDigits
}

function Get-OnboardFileToken {
    <# Sanitises a username into a safe file token while preserving dots (for example john.doe). #>
    [CmdletBinding()]
    param([string]$Text, [string]$Fallback = 'user')
    $token = ([string]$Text) -replace '[^A-Za-z0-9._-]', ''
    $token = $token.Trim('.', '-', '_')
    if ([string]::IsNullOrWhiteSpace($token)) { return $Fallback }
    if ($token.Length -gt 64) { $token = $token.Substring(0, 64).TrimEnd('.', '-', '_') }
    if ([string]::IsNullOrWhiteSpace($token)) { return $Fallback }
    return $token
}

function Get-OnboardArtifactFolder {
    <# Returns the culture-independent year and English month-name subfolder (<Directory>\<yyyy>\<MMMM>, for example 2026\December). #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Directory,
        [datetime]$At = (Get-Date)
    )
    $year = $At.ToString('yyyy', [System.Globalization.CultureInfo]::InvariantCulture)
    $month = $At.ToString('MMMM', [System.Globalization.CultureInfo]::InvariantCulture)
    return (Join-Path -Path (Join-Path -Path $Directory -ChildPath $year) -ChildPath $month)
}

function Get-OnboardRunArtifactBasePath {
    <#
        Builds the shared artifact base path (without extension) for one user run:
        <Directory>\<yyyy>\<MMMM>\<username>_onboarding_<culture short-date digits>_<HHmm>
        The culture date follows the supplied culture's short-date field order with two-digit day/month
        and four-digit year and separators removed (for example jdoe_onboarding_25122026_0231 under
        en-GB and jdoe_onboarding_12252026_0231 under en-US; 5 December becomes 05122026 under en-GB
        and 12052026 under en-US). A numeric suffix is added when either the .log or .json artifact exists.
        This function is pure and does not create directories.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Directory,
        [string]$UserName = '',
        [datetime]$At = (Get-Date),
        [System.Globalization.CultureInfo]$Culture = $null
    )
    if ([string]::IsNullOrWhiteSpace($UserName)) {
        try { $UserName = [System.Environment]::UserName } catch { $UserName = $env:USERNAME }
    }
    $token = Get-OnboardFileToken -Text $UserName -Fallback 'user'
    $folder = Get-OnboardArtifactFolder -Directory $Directory -At $At
    $dateDigits = Get-OnboardCultureDateDigits -At $At -Culture $Culture
    $timeDigits = $At.ToString('HHmm', [System.Globalization.CultureInfo]::InvariantCulture)
    $stem = '{0}_onboarding_{1}_{2}' -f $token, $dateDigits, $timeDigits
    $base = Join-Path -Path $folder -ChildPath $stem
    $suffix = 2
    while ((Test-Path -LiteralPath ($base + '.log')) -or (Test-Path -LiteralPath ($base + '.json'))) {
        $base = Join-Path -Path $folder -ChildPath ('{0}_{1}' -f $stem, $suffix)
        $suffix++
    }
    return $base
}

function Get-OnboardLogPath {
    <#
        Builds the region-formatted run log path:
        <Directory>\<yyyy>\<MMMM>\<username>_onboarding_<short date digits>_<HHmm>.log
        (for example Logs\2026\December\jdoe_onboarding_25122026_0231.log on a UK-region machine).
        The date part follows the supplied culture's short-date field order with two-digit day/month
        and four-digit year and separators removed.
        Existence checks cover both the .log and .json artifacts so a run's log and JSON summary
        can share the same base name. Directories are not created by this function.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Directory,
        [string]$UserName = '',
        [datetime]$At = (Get-Date),
        [System.Globalization.CultureInfo]$Culture = $null,
        [string]$Extension = '.log'
    )
    $ext = ([string]$Extension).Trim()
    if ([string]::IsNullOrWhiteSpace($ext)) { $ext = '.log' }
    if (-not $ext.StartsWith('.')) { $ext = '.' + $ext }
    $base = Get-OnboardRunArtifactBasePath -Directory $Directory -UserName $UserName -At $At -Culture $Culture
    return ($base + $ext)
}

function Get-OnboardPermissionSnapshotFileName {
    <# Builds the default snapshot export file name: <username>_permissions_<culture date>_<HHmm>.json. #>
    [CmdletBinding()]
    param(
        [string]$UserName = '',
        [datetime]$At = (Get-Date),
        [System.Globalization.CultureInfo]$Culture = $null
    )
    $token = Get-OnboardFileToken -Text $UserName -Fallback 'user'
    $dateDigits = Get-OnboardCultureDateDigits -At $At -Culture $Culture
    $timeDigits = $At.ToString('HHmm', [System.Globalization.CultureInfo]::InvariantCulture)
    return ('{0}_permissions_{1}_{2}.json' -f $token, $dateDigits, $timeDigits)
}

function ConvertFrom-OnboardRestoreSnapshot {
    <#
        Parses and strictly validates either a permissions snapshot JSON document produced by
        Get-OnboardUserPermissionSnapshot or the JSON run summary saved when a user was created
        (the <username>_onboarding_<culture date>_<HHmm>.json file beside the creation log).
        A completed creation run (Outcome Created or CreatedWithWarnings) is mapped to the
        snapshot shape using its Request and CreatedUser fields. Returns a PSCustomObject with
        Ok, Error and Snapshot. The function is pure and never calls Microsoft Graph, so
        malformed input is rejected before any tenant request is made.
    #>
    [CmdletBinding()]
    param([AllowEmptyString()][AllowNull()][string]$Json)

    $fail = { param([string]$Message) return [pscustomobject]@{ Ok = $false; Error = $Message; Snapshot = $null } }

    if ($null -eq $Json -or [string]::IsNullOrWhiteSpace($Json)) { return (& $fail 'The snapshot JSON is empty.') }
    if ($Json.Length -gt 5242880) { return (& $fail 'The snapshot JSON is larger than 5 MB and was rejected.') }
    $trimmedJson = $Json.TrimStart([char[]]@(0xFEFF, 32, 9, 13, 10))
    if ($trimmedJson.Length -eq 0 -or $trimmedJson[0] -ne '{') { return (& $fail 'The snapshot JSON must contain a single JSON object.') }
    $root = $null
    try { $root = $Json | ConvertFrom-Json -ErrorAction Stop } catch { return (& $fail ('The snapshot file is not valid JSON: {0}' -f (Get-OnboardErrorText $_))) }
    if (-not (Test-OnboardJsonObject $root)) { return (& $fail 'The snapshot JSON must contain a single JSON object.') }

    # ---- Detect the document kind --------------------------------------------------------------------
    # A permissions snapshot has a top-level "User" object. A creation run summary has no top-level
    # "User" but carries the validated request under "Request" and the created account under "CreatedUser".
    $hasTopUser = ($null -ne (Get-OnboardJsonProperty -Object $root -Name 'User' -Default $null))
    $requestRaw = Get-OnboardJsonProperty -Object $root -Name 'Request' -Default $null
    $isRunRecord = $false
    if (-not $hasTopUser -and $null -ne $requestRaw) {
        if (-not (Test-OnboardJsonObject $requestRaw)) { return (& $fail 'The onboarding run JSON is missing a valid "Request" object.') }
        $isRunRecord = $true
    }

    $docLabel = 'snapshot'
    $source = 'PermissionsSnapshot'
    $sourceOutcome = ''
    $sourceRunId = ''
    $licSourceName = 'Licenses'
    $groupSourceName = 'Groups'
    $mgrSourceName = 'Manager'
    $userRaw = $null

    if ($isRunRecord) {
        $docLabel = 'onboarding run JSON'
        $source = 'OnboardingRun'
        $licSourceName = 'Request.Licenses'
        $groupSourceName = 'Request.Groups'
        $mgrSourceName = 'Request.Manager'
        $sourceOutcome = ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $root -Name 'Outcome' -Default '')
        if ($sourceOutcome -notin @('Created', 'CreatedWithWarnings')) {
            if ([string]::IsNullOrWhiteSpace($sourceOutcome)) {
                return (& $fail 'The onboarding run JSON has no Outcome. Only a completed creation run (Outcome "Created" or "CreatedWithWarnings") can be used for restore.')
            }
            return (& $fail ('The onboarding run JSON has Outcome "{0}". Only a completed creation run (Outcome "Created" or "CreatedWithWarnings") records access that was granted; a dry run or failed run cannot be restored.' -f $sourceOutcome))
        }
        $sourceRunId = ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $root -Name 'RunId' -Default '')
        $createdRaw = Get-OnboardJsonProperty -Object $root -Name 'CreatedUser' -Default $null
        $identityRaw = $null
        if (Test-OnboardJsonObject $createdRaw) { $identityRaw = $createdRaw }
        $runUpn = ''
        $runNick = ''
        $runDisplay = ''
        $runId = ''
        if ($null -ne $identityRaw) {
            $runUpn = ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $identityRaw -Name 'userPrincipalName' -Default '')
            $runNick = ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $identityRaw -Name 'mailNickname' -Default '')
            $runDisplay = ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $identityRaw -Name 'displayName' -Default '')
            $runId = ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $identityRaw -Name 'id' -Default '')
        }
        if ([string]::IsNullOrWhiteSpace($runUpn)) { $runUpn = ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $requestRaw -Name 'userPrincipalName' -Default '') }
        if ([string]::IsNullOrWhiteSpace($runNick)) { $runNick = ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $requestRaw -Name 'mailNickname' -Default '') }
        if ([string]::IsNullOrWhiteSpace($runDisplay)) { $runDisplay = ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $requestRaw -Name 'displayName' -Default '') }
        $userRaw = [pscustomobject]@{
            id                = $runId
            displayName       = $runDisplay
            userPrincipalName = $runUpn
            mailNickname      = $runNick
            accountEnabled    = (ConvertTo-OnboardBoolean (Get-OnboardJsonProperty -Object $requestRaw -Name 'accountEnabled' -Default $true) $true)
        }
    } else {
        $userRaw = Get-OnboardJsonProperty -Object $root -Name 'User' -Default $null
    }

    if (-not (Test-OnboardJsonObject $userRaw)) { return (& $fail 'The snapshot is missing a valid "User" object.') }
    $upn = ''
    try { $upn = (ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $userRaw -Name 'userPrincipalName' -Default '')).ToLowerInvariant() } catch { $upn = '' }
    $nick = ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $userRaw -Name 'mailNickname' -Default '')
    if ([string]::IsNullOrWhiteSpace($upn) -and [string]::IsNullOrWhiteSpace($nick)) {
        if ($isRunRecord) { return (& $fail 'The onboarding run JSON must include userPrincipalName or mailNickname in "Request" or "CreatedUser".') }
        return (& $fail 'The snapshot "User" must include userPrincipalName or mailNickname.')
    }
    if (-not [string]::IsNullOrWhiteSpace($upn) -and $upn -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') {
        if ($isRunRecord) { return (& $fail ('The onboarding run JSON userPrincipalName "{0}" is not a valid UPN.' -f $upn)) }
        return (& $fail ('The snapshot userPrincipalName "{0}" is not a valid UPN.' -f $upn))
    }
    $user = [pscustomobject]@{
        Id                = ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $userRaw -Name 'id' -Default '')
        DisplayName       = ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $userRaw -Name 'displayName' -Default '')
        UserPrincipalName = $upn
        MailNickname      = $nick
        AccountEnabled    = (ConvertTo-OnboardBoolean (Get-OnboardJsonProperty -Object $userRaw -Name 'accountEnabled' -Default $true) $true)
    }

    $licOwner = if ($isRunRecord) { $requestRaw } else { $root }
    $licRaw = Get-OnboardJsonArrayProperty -Object $licOwner -Name 'Licenses' -Default @()
    if ($null -eq $licRaw) { $licRaw = @() }
    if ($licRaw -isnot [System.Array]) {
        return (& $fail ('The {0} "{1}" property must be a JSON array.' -f $docLabel, $licSourceName))
    }
    $licenses = [System.Collections.Generic.List[object]]::new()
    $seenLic = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $licIndex = 0
    foreach ($item in @($licRaw)) {
        $licIndex++
        if (-not (Test-OnboardJsonObject $item)) { return (& $fail ('License entry {0} in the {1} must be a JSON object.' -f $licIndex, $docLabel)) }
        $skuId = ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $item -Name 'skuId' -Default '')
        $spn = ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $item -Name 'skuPartNumber' -Default '')
        if ([string]::IsNullOrWhiteSpace($skuId) -and [string]::IsNullOrWhiteSpace($spn)) {
            return (& $fail ('License entry {0} in the {1} must include skuId or skuPartNumber.' -f $licIndex, $docLabel))
        }
        if (-not [string]::IsNullOrWhiteSpace($skuId) -and $skuId -notmatch '^[A-Za-z0-9._-]+$') {
            return (& $fail ('License entry {0} in the {1} has an invalid skuId.' -f $licIndex, $docLabel))
        }
        $dpRaw = Get-OnboardJsonArrayProperty -Object $item -Name 'disabledPlans' -Default @()
        if ($null -eq $dpRaw) { $dpRaw = @() }
        if ($dpRaw -isnot [System.Array]) {
            return (& $fail ('License entry {0} in the {1} has a "disabledPlans" value that is not a JSON array.' -f $licIndex, $docLabel))
        }
        $disabled = [System.Collections.Generic.List[string]]::new()
        foreach ($p in @($dpRaw)) {
            if ($null -eq $p -or -not ($p -is [string])) {
                return (& $fail ('License entry {0} in the {1} contains a disabledPlans value that is not a string.' -f $licIndex, $docLabel))
            }
            $pt = ([string]$p).Trim()
            if ([string]::IsNullOrWhiteSpace($pt)) { continue }
            if (-not $disabled.Contains($pt)) { $disabled.Add($pt) }
        }
        $dedupeKey = if (-not [string]::IsNullOrWhiteSpace($skuId)) { 'id:' + $skuId } else { 'spn:' + $spn }
        if (-not $seenLic.Add($dedupeKey)) {
            return (& $fail ('License entry {0} in the {1} duplicates another entry for {2}.' -f $licIndex, $docLabel, $dedupeKey.Substring($dedupeKey.IndexOf(':') + 1)))
        }
        $licenses.Add([pscustomobject]@{
                SkuId         = $skuId
                SkuPartNumber = $spn
                DisabledPlans = @($disabled)
            })
    }

    $groupOwner = if ($isRunRecord) { $requestRaw } else { $root }
    $groupRaw = Get-OnboardJsonArrayProperty -Object $groupOwner -Name 'Groups' -Default @()
    if ($null -eq $groupRaw) { $groupRaw = @() }
    if ($groupRaw -isnot [System.Array]) {
        return (& $fail ('The {0} "{1}" property must be a JSON array.' -f $docLabel, $groupSourceName))
    }
    $groups = [System.Collections.Generic.List[object]]::new()
    $seenGroup = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $groupIndex = 0
    foreach ($g in @($groupRaw)) {
        $groupIndex++
        if (-not (Test-OnboardJsonObject $g)) { return (& $fail ('Group entry {0} in the {1} must be a JSON object.' -f $groupIndex, $docLabel)) }
        $gid = ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $g -Name 'id' -Default '')
        if ([string]::IsNullOrWhiteSpace($gid)) { return (& $fail ('Group entry {0} in the {1} must include the group id.' -f $groupIndex, $docLabel)) }
        if ($gid -notmatch '^[A-Za-z0-9._-]+$') { return (& $fail ('Group entry {0} in the {1} has an invalid group id.' -f $groupIndex, $docLabel)) }
        if (-not $seenGroup.Add($gid)) { continue }
        $dynRaw = Get-OnboardJsonProperty -Object $g -Name 'isDynamic' -Default $null
        if ($null -eq $dynRaw) { $dynRaw = Get-OnboardJsonProperty -Object $g -Name 'dynamic' -Default $false }
        $syncRaw = Get-OnboardJsonProperty -Object $g -Name 'isSynced' -Default $null
        if ($null -eq $syncRaw) { $syncRaw = Get-OnboardJsonProperty -Object $g -Name 'synced' -Default $false }
        $roleRaw = Get-OnboardJsonProperty -Object $g -Name 'isRoleAssignable' -Default $null
        if ($null -eq $roleRaw) { $roleRaw = Get-OnboardJsonProperty -Object $g -Name 'roleAssignable' -Default $false }
        $groups.Add([pscustomobject]@{
                Id             = $gid
                DisplayName    = ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $g -Name 'displayName' -Default '')
                Dynamic        = (ConvertTo-OnboardBoolean $dynRaw $false)
                Synced         = (ConvertTo-OnboardBoolean $syncRaw $false)
                RoleAssignable = (ConvertTo-OnboardBoolean $roleRaw $false)
            })
    }

    $mgrOwner = if ($isRunRecord) { $requestRaw } else { $root }
    $mgrRaw = Get-OnboardJsonProperty -Object $mgrOwner -Name 'Manager' -Default $null
    $manager = $null
    if ($null -ne $mgrRaw) {
        if (-not (Test-OnboardJsonObject $mgrRaw)) { return (& $fail ('The {0} "{1}" property must be a JSON object or null.' -f $docLabel, $mgrSourceName)) }
        $mgrId = ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $mgrRaw -Name 'id' -Default '')
        if ([string]::IsNullOrWhiteSpace($mgrId)) { return (& $fail ('The {0} "{1}" object must include the manager id.' -f $docLabel, $mgrSourceName)) }
        if ($mgrId -notmatch '^[A-Za-z0-9._-]+$') { return (& $fail ('The {0} "{1}" object has an invalid id.' -f $docLabel, $mgrSourceName)) }
        $manager = [pscustomobject]@{
            Id                = $mgrId
            DisplayName       = ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $mgrRaw -Name 'displayName' -Default '')
            UserPrincipalName = ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $mgrRaw -Name 'userPrincipalName' -Default '')
        }
    }

    $exportedRaw = $null
    if ($isRunRecord) {
        $exportedRaw = Get-OnboardJsonProperty -Object $root -Name 'CompletedAt' -Default ''
        if ([string]::IsNullOrWhiteSpace((ConvertTo-OnboardText $exportedRaw))) { $exportedRaw = Get-OnboardJsonProperty -Object $root -Name 'StartedAt' -Default '' }
    } else {
        $exportedRaw = Get-OnboardJsonProperty -Object $root -Name 'ExportedAt' -Default ''
    }
    $exportedText = ''
    if ($exportedRaw -is [datetime]) { $exportedText = $exportedRaw.ToString('o', [System.Globalization.CultureInfo]::InvariantCulture) }
    else { $exportedText = ConvertTo-OnboardText $exportedRaw }
    $snapshot = [pscustomobject]@{
        Tool          = ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $root -Name 'Tool' -Default '')
        ToolVersion   = ConvertTo-OnboardText (Get-OnboardJsonProperty -Object $root -Name 'ToolVersion' -Default '')
        ExportedAt    = $exportedText
        Source        = $source
        SourceOutcome = $sourceOutcome
        SourceRunId   = $sourceRunId
        User          = $user
        Licenses      = @($licenses)
        Groups        = @($groups)
        Manager       = $manager
    }
    return [pscustomobject]@{ Ok = $true; Error = $null; Snapshot = $snapshot }
}

function Get-OnboardRestoreSnapshotText {
    <# Builds the read-only text preview of a validated permissions snapshot for the Restore tab and dialog. #>
    [CmdletBinding()]
    param($Snapshot)
    if ($null -eq $Snapshot) { return 'No permissions snapshot is loaded.' }
    $lines = [System.Collections.Generic.List[string]]::new()
    $source = ''
    try { if ($null -ne $Snapshot.PSObject.Properties['Source']) { $source = [string]$Snapshot.Source } } catch { $source = '' }
    $isRunRecord = ($source -eq 'OnboardingRun')
    $toolText = if ($Snapshot.Tool) { [string]$Snapshot.Tool } else { 'M365-Onboarding-GUI' }
    $versionText = if ($Snapshot.ToolVersion) { [string]$Snapshot.ToolVersion } else { 'unknown' }
    $lines.Add(('Snapshot tool     : {0} v{1}' -f $toolText, $versionText))
    if ($isRunRecord) {
        $outcomeText = ''
        try { $outcomeText = [string]$Snapshot.SourceOutcome } catch { $outcomeText = '' }
        $runIdText = ''
        try { $runIdText = [string]$Snapshot.SourceRunId } catch { $runIdText = '' }
        $runBits = [System.Collections.Generic.List[string]]::new()
        if ($outcomeText) { $runBits.Add('Outcome ' + $outcomeText) }
        if ($runIdText) { $runBits.Add('run ' + $runIdText) }
        $lines.Add(('Source            : Onboarding creation JSON ({0})' -f $(if ($runBits.Count -gt 0) { $runBits -join '; ' } else { 'creation run record' })))
        $lines.Add(('Recorded at       : {0}' -f $(if ($Snapshot.ExportedAt) { [string]$Snapshot.ExportedAt } else { '(not recorded)' })))
    } else {
        $lines.Add(('Exported at       : {0}' -f $(if ($Snapshot.ExportedAt) { [string]$Snapshot.ExportedAt } else { '(not recorded)' })))
        $lines.Add('Source            : Permissions snapshot')
    }
    $u = $Snapshot.User
    if ($null -ne $u) {
        $userLabel = if ($u.DisplayName) { '{0} <{1}>' -f [string]$u.DisplayName, [string]$u.UserPrincipalName } else { [string]$u.UserPrincipalName }
        if ([string]::IsNullOrWhiteSpace($userLabel)) { $userLabel = [string]$u.MailNickname }
        $lines.Add(('User              : {0}' -f $userLabel))
        if (-not [string]::IsNullOrWhiteSpace([string]$u.MailNickname)) { $lines.Add(('Mail nickname     : {0}' -f [string]$u.MailNickname)) }
        $enabledText = if ([bool]$u.AccountEnabled) { 'Yes (restore re-enables the account if it is disabled)' } else { 'No (snapshot shows a disabled account; restore leaves accountEnabled unchanged)' }
        $lines.Add(('Account enabled   : {0}' -f $enabledText))
    }
    $lines.Add('')
    $lics = @($Snapshot.Licenses)
    $lines.Add(('Direct licenses to restore ({0}):' -f $lics.Count))
    if ($lics.Count -eq 0) { $lines.Add('  (none)') }
    foreach ($l in $lics) {
        if ($null -eq $l) { continue }
        $name = ''
        if (-not [string]::IsNullOrWhiteSpace([string]$l.SkuPartNumber) -and -not [string]::IsNullOrWhiteSpace([string]$l.SkuId)) {
            $name = '{0} ({1})' -f [string]$l.SkuPartNumber, [string]$l.SkuId
        } elseif (-not [string]::IsNullOrWhiteSpace([string]$l.SkuPartNumber)) {
            $name = [string]$l.SkuPartNumber
        } else {
            $name = [string]$l.SkuId
        }
        $disabled = @($l.DisabledPlans)
        if ($disabled.Count -gt 0) { $name += (' | disabled plans: {0}' -f ($disabled -join ', ')) }
        $lines.Add(('  - {0}' -f $name))
    }
    $lines.Add('')
    $grps = @($Snapshot.Groups)
    $lines.Add(('Direct groups to restore ({0}):' -f $grps.Count))
    if ($grps.Count -eq 0) { $lines.Add('  (none)') }
    foreach ($g in $grps) {
        if ($null -eq $g) { continue }
        $flags = [System.Collections.Generic.List[string]]::new()
        if ([bool]$g.Dynamic) { $flags.Add('dynamic membership - cannot be assigned manually; skipped') }
        if ([bool]$g.Synced) { $flags.Add('synced from on-premises AD - skipped') }
        if ([bool]$g.RoleAssignable) { $flags.Add('role-assignable/privileged - skipped') }
        $label = if ($g.DisplayName) { '{0} ({1})' -f [string]$g.DisplayName, [string]$g.Id } else { [string]$g.Id }
        if ($flags.Count -gt 0) { $label += (' [{0}]' -f ($flags -join '; ')) }
        $lines.Add(('  - {0}' -f $label))
    }
    if ($isRunRecord) {
        $lines.Add('')
        $lines.Add('Note: the creation JSON does not record group safety flags; each group is re-checked live before membership is added, and dynamic, synced or role-assignable groups are skipped with a warning.')
    }
    $lines.Add('')
    $mgr = $Snapshot.Manager
    if ($null -ne $mgr) {
        $mgrLabel = ''
        if (-not [string]::IsNullOrWhiteSpace([string]$mgr.DisplayName) -and -not [string]::IsNullOrWhiteSpace([string]$mgr.UserPrincipalName)) {
            $mgrLabel = '{0} <{1}> ({2})' -f [string]$mgr.DisplayName, [string]$mgr.UserPrincipalName, [string]$mgr.Id
        } elseif (-not [string]::IsNullOrWhiteSpace([string]$mgr.DisplayName)) {
            $mgrLabel = '{0} ({1})' -f [string]$mgr.DisplayName, [string]$mgr.Id
        } else {
            $mgrLabel = [string]$mgr.Id
        }
        $lines.Add(('Manager to restore : {0}' -f $mgrLabel))
    } else {
        $lines.Add('Manager to restore : (none in snapshot - the current manager is left unchanged and a warning is recorded)')
    }
    return ($lines -join [Environment]::NewLine)
}

function Get-OnboardRestorePlan {
    <#
        Builds the restore action list from a validated snapshot and the current tenant state.
        Pure function: the worker reads the current user, direct licenses, direct groups,
        enabled state and manager from Microsoft Graph, then passes them here. Actions are
        ordered: enable account, licenses, groups, manager. Items that cannot be restored
        (missing/non-assignable license, no seats, dynamic/synced/role-assignable groups,
        no manager in the snapshot) are reported as warnings and skipped.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Snapshot,
        [AllowEmptyCollection()][object[]]$Catalog = @(),
        [AllowEmptyCollection()][object[]]$CurrentLicenses = @(),
        [AllowEmptyCollection()][object[]]$CurrentGroupIds = @(),
        [bool]$CurrentAccountEnabled = $true,
        [string]$CurrentManagerId = ''
    )

    $actions = [System.Collections.Generic.List[object]]::new()
    $warnings = [System.Collections.Generic.List[string]]::new()
    $catalogList = @($Catalog | Where-Object { $null -ne $_ })
    $user = $Snapshot.User
    $targetUpn = ''
    if ($null -ne $user) { $targetUpn = [string]$user.UserPrincipalName }

    # ---- Account enabled ------------------------------------------------------------------------------
    if (-not $CurrentAccountEnabled) {
        if ($null -eq $user -or [bool]$user.AccountEnabled) {
            $actions.Add([pscustomobject]@{
                    Key           = 'account:enable'
                    Type          = 'EnableAccount'
                    Title         = ('Re-enable the user account {0}' -f $(if ($targetUpn) { $targetUpn } else { [string]$user.MailNickname }))
                    TargetId      = ''
                    DisplayName   = $targetUpn
                    SkuId         = ''
                    SkuPartNumber = ''
                    DisabledPlans = @()
                    Message       = 'Enable accountEnabled.'
                })
        } else {
            $warnings.Add('The snapshot shows the account disabled; accountEnabled was left unchanged.')
        }
    }

    # ---- Direct licenses ------------------------------------------------------------------------------
    foreach ($lic in @($Snapshot.Licenses)) {
        if ($null -eq $lic) { continue }
        $licSkuId = [string]$lic.SkuId
        $licSpn = [string]$lic.SkuPartNumber
        $display = if ($licSpn) { $licSpn } elseif ($licSkuId) { $licSkuId } else { 'license' }
        $entry = $null
        if ($licSkuId) {
            foreach ($c in $catalogList) {
                if (-not [string]::IsNullOrWhiteSpace([string]$c.SkuId) -and ([string]$c.SkuId -ieq $licSkuId)) { $entry = $c; break }
            }
        }
        if ($null -eq $entry -and $licSpn) {
            foreach ($c in $catalogList) {
                if (-not [string]::IsNullOrWhiteSpace([string]$c.SkuPartNumber) -and ([string]$c.SkuPartNumber -ieq $licSpn)) {
                    if ($null -eq $entry -or ([bool]$c.Assignable -and -not [bool]$entry.Assignable)) { $entry = $c }
                }
            }
        }
        if ($null -eq $entry) {
            $warnings.Add(('License {0} was not found in the tenant license catalog and was not restored.' -f $display))
            continue
        }
        if (-not [bool]$entry.Assignable) {
            $detail = ''
            try { $detail = [string]$entry.Detail } catch { $detail = '' }
            $warnings.Add(('License {0} ({1}) is not assignable in this tenant{2} and was not restored.' -f [string]$entry.SkuPartNumber, [string]$entry.DisplayName, $(if ($detail) { ': ' + $detail } else { '' })))
            continue
        }
        $skuId = [string]$entry.SkuId
        if ([string]::IsNullOrWhiteSpace($skuId)) {
            $warnings.Add(('License {0} ({1}) has no assignable SKU id in the tenant and was not restored.' -f [string]$entry.SkuPartNumber, [string]$entry.DisplayName))
            continue
        }
        $current = $null
        foreach ($cl in @($CurrentLicenses)) {
            if ($null -eq $cl) { continue }
            if (-not [string]::IsNullOrWhiteSpace([string]$cl.SkuId) -and ([string]$cl.SkuId -ieq $skuId)) { $current = $cl; break }
            if ($licSpn -and -not [string]::IsNullOrWhiteSpace([string]$cl.SkuPartNumber) -and ([string]$cl.SkuPartNumber -ieq $licSpn)) { $current = $cl; break }
        }
        $desiredRaw = @($lic.DisabledPlans)
        $desiredNorm = (@($desiredRaw | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { ([string]$_).Trim().ToLowerInvariant() } | Sort-Object -Unique) -join ',')
        if ($null -eq $current) {
            $available = 0
            try { $available = [int]$entry.Available } catch { $available = 0 }
            if ($available -lt 1) {
                $warnings.Add(('No available seats for license {0} ({1}); it was not assigned. Free a seat or add licenses in the tenant, then restore again.' -f [string]$entry.SkuPartNumber, [string]$entry.DisplayName))
                continue
            }
            $disabledNote = if ($desiredRaw.Count -gt 0) { ' with disabled plans' } else { '' }
            $actions.Add([pscustomobject]@{
                    Key           = ('license:' + $skuId)
                    Type          = 'AssignLicense'
                    Title         = ('Assign license {0} ({1})' -f [string]$entry.DisplayName, [string]$entry.SkuPartNumber)
                    TargetId      = $skuId
                    DisplayName   = [string]$entry.DisplayName
                    SkuId         = $skuId
                    SkuPartNumber = [string]$entry.SkuPartNumber
                    DisabledPlans = @($desiredRaw)
                    Message       = ('Assign {0} ({1}){2}.' -f [string]$entry.DisplayName, [string]$entry.SkuPartNumber, $disabledNote)
                })
        } else {
            $currentNorm = ''
            try {
                $currentNorm = (@($current.DisabledPlans | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { ([string]$_).Trim().ToLowerInvariant() } | Sort-Object -Unique) -join ',')
            } catch { $currentNorm = '' }
            if ($currentNorm -ne $desiredNorm) {
                $actions.Add([pscustomobject]@{
                        Key           = ('license:' + $skuId)
                        Type          = 'UpdateLicense'
                        Title         = ('Update license {0} ({1}) disabled plans' -f [string]$entry.DisplayName, [string]$entry.SkuPartNumber)
                        TargetId      = $skuId
                        DisplayName   = [string]$entry.DisplayName
                        SkuId         = $skuId
                        SkuPartNumber = [string]$entry.SkuPartNumber
                        DisabledPlans = @($desiredRaw)
                        Message       = ('Update {0} ({1}) so its disabled plans match the snapshot.' -f [string]$entry.DisplayName, [string]$entry.SkuPartNumber)
                    })
            }
        }
    }

    # ---- Direct group memberships ---------------------------------------------------------------------
    $currentGroupSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($cg in @($CurrentGroupIds)) {
        if (-not [string]::IsNullOrWhiteSpace([string]$cg)) { [void]$currentGroupSet.Add(([string]$cg).Trim()) }
    }
    foreach ($g in @($Snapshot.Groups)) {
        if ($null -eq $g) { continue }
        $gid = [string]$g.Id
        $gLabel = if ($g.DisplayName) { [string]$g.DisplayName } else { $gid }
        if ([bool]$g.Dynamic) {
            $warnings.Add(('Group "{0}" ({1}) has dynamic membership and cannot be assigned manually; it was skipped.' -f $gLabel, $gid))
            continue
        }
        if ([bool]$g.Synced) {
            $warnings.Add(('Group "{0}" ({1}) is synchronized from on-premises Active Directory and was skipped.' -f $gLabel, $gid))
            continue
        }
        if ([bool]$g.RoleAssignable) {
            $warnings.Add(('Group "{0}" ({1}) is role-assignable (privileged) and was skipped for safety.' -f $gLabel, $gid))
            continue
        }
        if ($currentGroupSet.Contains($gid)) { continue }
        $actions.Add([pscustomobject]@{
                Key           = ('group:' + $gid)
                Type          = 'AddGroup'
                Title         = ('Add to group {0}' -f $gLabel)
                TargetId      = $gid
                DisplayName   = $gLabel
                SkuId         = ''
                SkuPartNumber = ''
                DisabledPlans = @()
                Message       = ('Add to group {0}.' -f $gLabel)
            })
    }

    # ---- Manager --------------------------------------------------------------------------------------
    $mgr = $Snapshot.Manager
    if ($null -eq $mgr) {
        $warnings.Add('The snapshot does not include a manager; the existing manager (if any) was left unchanged.')
    } elseif ([string]::IsNullOrWhiteSpace([string]$mgr.Id)) {
        $warnings.Add('The snapshot manager entry has no id; the manager was not restored.')
    } elseif (([string]$CurrentManagerId -ine [string]$mgr.Id)) {
        $mgrLabel = ''
        if ($mgr.DisplayName) { $mgrLabel = [string]$mgr.DisplayName } elseif ($mgr.UserPrincipalName) { $mgrLabel = [string]$mgr.UserPrincipalName } else { $mgrLabel = [string]$mgr.Id }
        $actions.Add([pscustomobject]@{
                Key           = 'manager'
                Type          = 'SetManager'
                Title         = ('Restore manager {0}' -f $mgrLabel)
                TargetId      = [string]$mgr.Id
                DisplayName   = $mgrLabel
                SkuId         = ''
                SkuPartNumber = ''
                DisabledPlans = @()
                Message       = ('Restore manager {0}.' -f $mgrLabel)
            })
    }

    return [pscustomobject]@{
        Actions  = @($actions)
        Warnings = @($warnings)
    }
}

function Get-OnboardRestoreSummaryText {
    <# Formats a finished restore result for the result dialog. Contains no secrets. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Result)
    $lines = [System.Collections.Generic.List[string]]::new()
    $outcome = [string]$Result.Outcome
    $headline = 'PERMISSION RESTORE FAILED'
    if ($outcome -eq 'Restored') { $headline = 'PERMISSION RESTORE COMPLETE' }
    elseif ($outcome -eq 'RestoredWithWarnings') { $headline = 'PERMISSION RESTORE COMPLETE WITH WARNINGS' }
    elseif ($outcome -eq 'DryRun') { $headline = 'RESTORE DRY RUN COMPLETE - NO CHANGES WERE MADE' }
    $lines.Add($headline)
    $targetText = ''
    try {
        if ($null -ne $Result.TargetUser) {
            $targetText = '{0} <{1}>' -f [string]$Result.TargetUser.DisplayName, [string]$Result.TargetUser.UserPrincipalName
        }
    } catch { $targetText = '' }
    if ([string]::IsNullOrWhiteSpace($targetText)) {
        try { $targetText = [string]$Result.Request.TargetUserPrincipalName } catch { $targetText = '' }
    }
    $lines.Add(('Target user : {0}' -f $targetText))
    $lines.Add(('Mode        : {0} ({1})' -f [string]$Result.Mode, $(if ([bool]$Result.DryRun) { 'dry run - no changes written' } else { 'live' })))
    $lines.Add(('Outcome     : {0}' -f $outcome))
    try {
        $req = $Result.Request
        if ($null -ne $req) {
            $exp = ''
            try { $exp = [string]$req.SnapshotExportedAt } catch { $exp = '' }
            $src = ''
            try { $src = [string]$req.SnapshotSource } catch { $src = '' }
            if ($src -eq 'OnboardingRun') {
                $outcomeText = ''
                try { $outcomeText = [string]$req.SnapshotOutcome } catch { $outcomeText = '' }
                $lines.Add(('Source      : onboarding creation JSON completed {0} by {1} v{2}{3}' -f $(if ($exp) { $exp } else { '(time not recorded)' }), [string]$req.SnapshotTool, [string]$req.SnapshotToolVersion, $(if ($outcomeText) { ' (Outcome ' + $outcomeText + ')' } else { '' })))
            } elseif ($exp) {
                $lines.Add(('Snapshot    : exported {0} by {1} v{2}' -f $exp, [string]$req.SnapshotTool, [string]$req.SnapshotToolVersion))
            }
            $snapUpn = ''
            try { $snapUpn = [string]$req.SnapshotUserPrincipalName } catch { $snapUpn = '' }
            $lines.Add(('Snapshot UPN: {0}' -f $(if ($snapUpn) { $snapUpn } else { '(none)' })))
        }
    } catch { }
    $lines.Add('')
    $lines.Add('Steps:')
    $steps = @()
    if ($null -ne $Result.Steps) { $steps = @($Result.Steps) }
    if ($steps.Count -eq 0) {
        $lines.Add('  (no changes were required)')
    } else {
        foreach ($st in $steps) {
            if ($null -eq $st) { continue }
            $line = '  [{0}] {1}' -f [string]$st.Status, [string]$st.Title
            if (-not [string]::IsNullOrWhiteSpace([string]$st.Message)) { $line += ' - ' + [string]$st.Message }
            $lines.Add($line)
        }
    }
    $warnings = @()
    if ($null -ne $Result.Warnings) { $warnings = @($Result.Warnings) }
    if ($warnings.Count -gt 0) {
        $lines.Add('')
        $lines.Add('Warnings:')
        foreach ($w in $warnings) { $lines.Add(('  - {0}' -f [string]$w)) }
    }
    $errors = @()
    if ($null -ne $Result.Errors) { $errors = @($Result.Errors) }
    if ($errors.Count -gt 0) {
        $lines.Add('')
        $lines.Add('Errors:')
        foreach ($e in $errors) { $lines.Add(('  - {0}' -f [string]$e)) }
    }
    $lines.Add('')
    $logFile = ''
    try { $logFile = [string]$Result.LogFile } catch { $logFile = '' }
    if ($logFile) { $lines.Add(('Log file    : {0}' -f $logFile)) }
    $summaryPath = ''
    try { $summaryPath = [string]$Result.SummaryPath } catch { $summaryPath = '' }
    if ($summaryPath) { $lines.Add(('Summary JSON: {0}' -f $summaryPath)) }
    return ($lines -join [Environment]::NewLine)
}

function Get-OnboardPermissionProfile {
    <# Returns the configured permission profile: 'provisioning' (default) or 'readonly'. #>
    [CmdletBinding()]
    param($Config)
    if ($null -eq $Config) { return 'provisioning' }
    try {
        if ($Config.options -and $Config.options.permissionProfile) {
            $p = ([string]$Config.options.permissionProfile).ToLowerInvariant()
            if ($p -eq 'readonly') { return 'readonly' }
        }
    } catch { }
    return 'provisioning'
}

function Get-OnboardFeatureOption {
    <# Safely reads a boolean feature toggle from options (for example temporaryAccessPass or lifecycle). Defaults to true. #>
    [CmdletBinding()]
    param($Config, [string]$Name, [bool]$Default = $true)
    if ($null -eq $Config -or [string]::IsNullOrWhiteSpace($Name)) { return $Default }
    try {
        $options = $Config.options
        if ($null -eq $options) { return $Default }
        $section = $options[$Name]
        if ($null -eq $section) { return $Default }
        if ($null -ne $section['enabled']) { return [bool]$section['enabled'] }
    } catch { }
    return $Default
}

function Get-OnboardOperationScopeMap {
    <# Returns the least-privilege delegated scopes required by each workflow operation for a profile. #>
    [CmdletBinding()]
    param($Config, [string]$Profile = '')
    if ([string]::IsNullOrWhiteSpace($Profile)) { $Profile = Get-OnboardPermissionProfile -Config $Config }
    $isReadOnly = ($Profile -eq 'readonly')
    $hasGroups = ($null -ne $Config -and $null -ne $Config.groups -and @($Config.groups).Count -gt 0)
    $tapEnabled = Get-OnboardFeatureOption -Config $Config -Name 'temporaryAccessPass' -Default $true
    $lifecycleEnabled = Get-OnboardFeatureOption -Config $Config -Name 'lifecycle' -Default $true
    if ($isReadOnly) {
        return [ordered]@{
            CreateUser                = @('User.Read', 'User.Read.All')
            AssignManager             = @('User.Read.All')
            AssignLicenses            = @('User.Read.All')
            AddGroupMembership        = @('Group.Read.All')
            VerifyAccount             = @('User.Read.All')
            CreateTemporaryAccessPass = @('User.Read.All')
            WriteLifecycleAttributes  = @('User.Read.All')
        }
    }
    return [ordered]@{
        CreateUser                = @('User.ReadWrite.All')
        AssignManager             = @('User.ReadWrite.All')
        AssignLicenses            = @('LicenseAssignment.ReadWrite.All')
        AddGroupMembership        = @($(if ($hasGroups) { 'GroupMember.ReadWrite.All' } else { @() }))
        VerifyAccount             = @('User.ReadWrite.All')
        CreateTemporaryAccessPass = @($(if ($tapEnabled) { 'UserAuthenticationMethod.ReadWrite.All' } else { @() }))
        WriteLifecycleAttributes  = @('User.ReadWrite.All') + @($(if ($lifecycleEnabled) { 'User-LifeCycleInfo.ReadWrite.All' } else { @() }))
    }
}

function Get-OnboardRequiredScopes {
    <#
        Returns the least-privilege delegated Graph scopes for the supplied configuration and
        permission profile:
          readonly     : User.Read, User.Read.All, Group.Read.All, Organization.Read.All
          provisioning : User.Read, User.ReadWrite.All, Directory.Read.All and
                         LicenseAssignment.ReadWrite.All (assignable licenses are always discovered from
                         the tenant), plus GroupMember.ReadWrite.All when groups are configured,
                         UserAuthenticationMethod.ReadWrite.All when Temporary Access Pass is enabled
                         (options.temporaryAccessPass.enabled, default true) and
                         User-LifeCycleInfo.ReadWrite.All when lifecycle attributes are enabled
                         (options.lifecycle.enabled, default true).
        The default profile is 'provisioning' so existing behaviour is preserved when no
        options.permissionProfile is configured.
    #>
    [CmdletBinding()]
    param($Config, [string]$Profile = '')
    if ([string]::IsNullOrWhiteSpace($Profile)) { $Profile = Get-OnboardPermissionProfile -Config $Config }
    $scopes = [System.Collections.Generic.List[string]]::new()
    if ($Profile -eq 'readonly') {
        $scopes.Add('User.Read')
        $scopes.Add('User.Read.All')
        $scopes.Add('Group.Read.All')
        $scopes.Add('Organization.Read.All')
        return @($scopes)
    }
    $scopes.Add('User.Read')
    $scopes.Add('User.ReadWrite.All')
    $scopes.Add('Directory.Read.All')
    $scopes.Add('LicenseAssignment.ReadWrite.All')
    if ($null -ne $Config) {
        if ($null -ne $Config.groups -and @($Config.groups).Count -gt 0) { $scopes.Add('GroupMember.ReadWrite.All') }
        if (Get-OnboardFeatureOption -Config $Config -Name 'temporaryAccessPass' -Default $true) { $scopes.Add('UserAuthenticationMethod.ReadWrite.All') }
        if (Get-OnboardFeatureOption -Config $Config -Name 'lifecycle' -Default $true) { $scopes.Add('User-LifeCycleInfo.ReadWrite.All') }
    }
    return @($scopes)
}

function Get-OnboardConfigDepartment {
    [CmdletBinding()]
    param($Config, [string]$Id)
    if ($null -eq $Config -or [string]::IsNullOrWhiteSpace($Id)) { return $null }
    foreach ($item in @($Config.departments)) { if ([string]$item.id -ieq $Id) { return $item } }
    return $null
}

function Get-OnboardConfigLocation {
    [CmdletBinding()]
    param($Config, [string]$Id)
    if ($null -eq $Config -or [string]::IsNullOrWhiteSpace($Id)) { return $null }
    foreach ($item in @($Config.locations)) { if ([string]$item.id -ieq $Id) { return $item } }
    return $null
}

function Get-OnboardConfigUsageLocation {
    [CmdletBinding()]
    param($Config, [string]$Code)
    if ($null -eq $Config -or [string]::IsNullOrWhiteSpace($Code)) { return $null }
    foreach ($item in @($Config.usageLocations)) { if ([string]$item.code -ieq $Code) { return $item } }
    return $null
}

function Get-OnboardConfigLicense {
    [CmdletBinding()]
    param($Config, [string]$Key)
    if ($null -eq $Config -or [string]::IsNullOrWhiteSpace($Key)) { return $null }
    foreach ($item in @($Config.licenses)) { if ([string]$item.key -ieq $Key) { return $item } }
    return $null
}

function Get-OnboardConfigGroup {
    [CmdletBinding()]
    param($Config, [string]$Key)
    if ($null -eq $Config -or [string]::IsNullOrWhiteSpace($Key)) { return $null }
    foreach ($item in @($Config.groups)) { if ([string]$item.key -ieq $Key) { return $item } }
    return $null
}

function Get-OnboardConfigFormat {
    [CmdletBinding()]
    param($Config, [string]$Id)
    if ($null -eq $Config -or [string]::IsNullOrWhiteSpace($Id)) { return $null }
    foreach ($item in @($Config.username.formats)) { if ([string]$item.id -ieq $Id) { return $item } }
    return $null
}

function Get-OnboardSkuState {
    <# Resolves a configured SKU part number against the cached tenant subscriptions. Never calls Graph. #>
    [CmdletBinding()]
    param($Sync, [string]$SkuPartNumber)

    $state = [pscustomobject]@{
        SkuPartNumber    = $SkuPartNumber
        Found            = $false
        SkuId            = ''
        SkuIds           = @()
        EnabledSeats     = 0
        Consumed         = 0
        Available        = 0
        CapabilityStatus = ''
        Error            = $null
    }
    if ([string]::IsNullOrWhiteSpace($SkuPartNumber)) { $state.Error = 'No SKU part number is configured.'; return $state }
    if ($null -eq $Sync) { $state.Error = 'Tenant inventory is not available.'; return $state }
    if (-not $Sync.GraphConnected) { $state.Error = 'Connect to Microsoft Graph to check seat availability.'; return $state }
    $tenant = $Sync.Tenant
    if ($null -eq $tenant -or -not $tenant.Loaded) { $state.Error = 'Tenant inventory is not loaded. Reconnect to Microsoft Graph.'; return $state }
    if ($tenant.SkuError) { $state.Error = ('License inventory unavailable: {0}' -f [string]$tenant.SkuError); return $state }

    $matched = @()
    foreach ($s in @($tenant.Skus)) {
        if ($null -eq $s) { continue }
        if ([string]$s.SkuPartNumber -ieq $SkuPartNumber) { $matched += $s }
    }
    if ($matched.Count -eq 0) { $state.Error = ('SKU {0} was not found in the tenant.' -f $SkuPartNumber); return $state }

    $skuIds = [System.Collections.Generic.List[string]]::new()
    foreach ($m in $matched) {
        if (-not $state.CapabilityStatus) { $state.CapabilityStatus = [string]$m.CapabilityStatus }
        if ([string]$m.CapabilityStatus -ieq 'Enabled') {
            $state.Found = $true
            foreach ($sid in @($m.SkuIds)) { if (-not [string]::IsNullOrWhiteSpace([string]$sid) -and -not ($skuIds -contains [string]$sid)) { $skuIds.Add([string]$sid) } }
            $state.EnabledSeats += [int]$m.EnabledSeats
            $state.Consumed += [int]$m.Consumed
        }
    }
    $state.SkuIds = @($skuIds)
    if ($state.Found) {
        if ($state.SkuIds.Count -gt 0) { $state.SkuId = [string]$state.SkuIds[0] }
        $state.Available = [Math]::Max(0, $state.EnabledSeats - $state.Consumed)
    } else {
        $state.Error = ('SKU {0} is present but not enabled (status: {1}).' -f $SkuPartNumber, $state.CapabilityStatus)
    }
    return $state
}

function Get-OnboardAvailableLicenses {
    <#
        Builds the effective catalog of licenses that can be assigned from the connected tenant's
        subscribed SKUs (no hard-coded catalog). Config entries, when present, only supply
        friendly keys, display names and disabled plans and are matched to tenant SKUs by SKU
        part number. Assignable tenant SKUs without a config entry are exposed with a lower-case
        SKU part number as their key (a numeric suffix is added on key collisions). Config
        entries whose SKU is missing or not assignable are returned with Assignable = $false so
        the UI and the plan can explain why. Pure: never calls Graph.
    #>
    [CmdletBinding()]
    param($Config, $Sync)

    $list = [System.Collections.Generic.List[object]]::new()
    $usedKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $configOrder = [System.Collections.Generic.List[object]]::new()
    $configBySku = @{}
    if ($null -ne $Config -and $null -ne $Config.licenses) {
        foreach ($lic in @($Config.licenses)) {
            if ($null -eq $lic) { continue }
            $configOrder.Add($lic)
            $csp = ([string]$lic.skuPartNumber).ToUpperInvariant()
            if (-not [string]::IsNullOrWhiteSpace($csp) -and -not $configBySku.ContainsKey($csp)) { $configBySku[$csp] = $lic }
        }
    }

    $loaded = $false
    $inventoryError = ''
    if ($null -eq $Sync) { $inventoryError = 'Tenant inventory is not available.' }
    elseif (-not $Sync.GraphConnected) { $inventoryError = 'Connect to Microsoft Graph to check seat availability.' }
    elseif ($null -eq $Sync.Tenant -or -not $Sync.Tenant.Loaded) { $inventoryError = 'Tenant inventory is not loaded. Reconnect to Microsoft Graph.' }
    elseif ($Sync.Tenant.SkuError) { $inventoryError = ('License inventory unavailable: {0}' -f [string]$Sync.Tenant.SkuError) }
    else { $loaded = $true }

    $tenantMap = @{}
    if ($loaded) {
        foreach ($s in @($Sync.Tenant.Skus)) {
            if ($null -eq $s) { continue }
            $sp = ([string]$s.SkuPartNumber).ToUpperInvariant()
            if ([string]::IsNullOrWhiteSpace($sp)) { continue }
            if (-not $tenantMap.ContainsKey($sp)) {
                $tenantMap[$sp] = @{
                    SkuPartNumber = $sp
                    SkuIds        = [System.Collections.Generic.List[string]]::new()
                    HasEnabled    = $false
                    EnabledSeats  = 0
                    Consumed      = 0
                    Statuses      = [System.Collections.Generic.List[string]]::new()
                    AppliesToUser = $false
                    HasAppliesTo  = $false
                }
            }
            $entry = $tenantMap[$sp]
            $status = [string]$s.CapabilityStatus
            if (-not [string]::IsNullOrWhiteSpace($status) -and -not ($entry.Statuses -contains $status)) { $entry.Statuses.Add($status) }
            $appliesRaw = @()
            try { $appliesRaw = @($s.AppliesTo) } catch { $appliesRaw = @() }
            $appliesRaw = @($appliesRaw | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
            if ($appliesRaw.Count -gt 0) {
                $entry.HasAppliesTo = $true
                if (@($appliesRaw | Where-Object { [string]$_ -ieq 'User' }).Count -gt 0) { $entry.AppliesToUser = $true }
            }
            if ($status -ieq 'Enabled') {
                $entry.HasEnabled = $true
                $entry.EnabledSeats += [int]$s.EnabledSeats
                $entry.Consumed += [int]$s.Consumed
            }
            $ids = @()
            try { $ids = @($s.SkuIds) } catch { $ids = @() }
            if ($ids.Count -eq 0) {
                try { if ($s.PSObject.Properties['SkuId'] -and -not [string]::IsNullOrWhiteSpace([string]$s.SkuId)) { $ids = @([string]$s.SkuId) } } catch { }
            }
            foreach ($sid in $ids) {
                if (-not [string]::IsNullOrWhiteSpace([string]$sid) -and -not ($entry.SkuIds -contains [string]$sid)) { $entry.SkuIds.Add([string]$sid) }
            }
        }
    }

    $describeAggregate = {
        param($Aggregate)
        if ($null -eq $Aggregate) { return @{ Assignable = $false; Detail = '' } }
        if (-not $Aggregate.HasEnabled) {
            $statusText = if ($Aggregate.Statuses.Count -gt 0) { $Aggregate.Statuses -join ', ' } else { 'unknown' }
            return @{ Assignable = $false; Detail = ('SKU {0} is present but not enabled (status: {1}).' -f $Aggregate.SkuPartNumber, $statusText) }
        }
        if ($Aggregate.HasAppliesTo -and -not $Aggregate.AppliesToUser) {
            return @{ Assignable = $false; Detail = ('SKU {0} is not available for user assignment (AppliesTo does not include User).' -f $Aggregate.SkuPartNumber) }
        }
        if ($Aggregate.SkuIds.Count -eq 0) {
            return @{ Assignable = $false; Detail = ('SKU {0} does not have an assignable SKU id in the tenant.' -f $Aggregate.SkuPartNumber) }
        }
        $availableSeats = [Math]::Max(0, $Aggregate.EnabledSeats - $Aggregate.Consumed)
        return @{ Assignable = $true; Detail = ('{0} of {1} seat(s) available' -f $availableSeats, $Aggregate.EnabledSeats) }
    }

    foreach ($lic in $configOrder) {
        if ($null -eq $lic) { continue }
        $key = [string]$lic.key
        if ([string]::IsNullOrWhiteSpace($key)) { continue }
        if (-not $usedKeys.Add($key)) { continue }
        $sp = ([string]$lic.skuPartNumber).ToUpperInvariant()
        $displayName = [string]$lic.displayName
        if ([string]::IsNullOrWhiteSpace($displayName)) { $displayName = $sp }
        $disabled = @($lic.disabledPlans | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
        $assignable = $false
        $detail = ''
        $skuId = ''
        $enabledSeats = 0
        $consumed = 0
        $status = ''
        if ($loaded) {
            if ($tenantMap.ContainsKey($sp)) {
                $agg = $tenantMap[$sp]
                $info = & $describeAggregate $agg
                $assignable = [bool]$info.Assignable
                $detail = [string]$info.Detail
                $enabledSeats = [int]$agg.EnabledSeats
                $consumed = [int]$agg.Consumed
                if ($assignable -and $agg.SkuIds.Count -gt 0) { $skuId = [string]$agg.SkuIds[0] }
                if ($agg.Statuses.Count -gt 0) { $status = [string]$agg.Statuses[0] }
            } else {
                $detail = ('SKU {0} was not found in the tenant.' -f $sp)
            }
        } else {
            $detail = $inventoryError
        }
        if ($assignable -and $disabled.Count -gt 0) { $detail = ('{0} | {1} disabled plan(s)' -f $detail, $disabled.Count) }
        $list.Add([pscustomobject]@{
                Key              = $key
                DisplayName      = $displayName
                SkuPartNumber    = $sp
                SkuId            = $skuId
                DisabledPlans    = @($disabled)
                EnabledSeats     = $enabledSeats
                Consumed         = $consumed
                Available        = [Math]::Max(0, $enabledSeats - $consumed)
                Assignable       = $assignable
                Source           = $(if ($assignable) { 'tenant' } else { 'config' })
                CapabilityStatus = $status
                Detail           = $detail
            })
    }

    if ($loaded) {
        foreach ($spKey in @($tenantMap.Keys | Sort-Object)) {
            if ($configBySku.ContainsKey($spKey)) { continue }
            $agg = $tenantMap[$spKey]
            $info = & $describeAggregate $agg
            if (-not [bool]$info.Assignable) { continue }
            $base = ([string]$agg.SkuPartNumber).ToLowerInvariant()
            $candidate = $base
            $suffix = 2
            while (-not $usedKeys.Add($candidate)) {
                $candidate = '{0}-{1}' -f $base, $suffix
                $suffix++
            }
            $enabledSeats = [int]$agg.EnabledSeats
            $consumed = [int]$agg.Consumed
            $list.Add([pscustomobject]@{
                    Key              = $candidate
                    DisplayName      = $base
                    SkuPartNumber    = $spKey
                    SkuId            = $(if ($agg.SkuIds.Count -gt 0) { [string]$agg.SkuIds[0] } else { '' })
                    DisabledPlans    = @()
                    EnabledSeats     = $enabledSeats
                    Consumed         = $consumed
                    Available        = [Math]::Max(0, $enabledSeats - $consumed)
                    Assignable       = $true
                    Source           = 'tenant'
                    CapabilityStatus = $(if ($agg.Statuses.Count -gt 0) { [string]$agg.Statuses[0] } else { '' })
                    Detail           = [string]$info.Detail
                })
        }
    }
    return @($list)
}

function Get-OnboardCatalogLicense {
    <# Finds a derived catalog entry by key (case-insensitive), or $null. #>
    [CmdletBinding()]
    param($Catalog, [string]$Key)
    if ($null -eq $Catalog -or [string]::IsNullOrWhiteSpace($Key)) { return $null }
    foreach ($item in @($Catalog)) {
        if ($null -eq $item) { continue }
        if ([string]$item.Key -ieq $Key) { return $item }
    }
    return $null
}

function Get-OnboardDepartmentLicenseKeys {
    <# Returns the effective default license keys for a department from licenseKeys and licenseSkuPartNumbers resolved against the catalog. #>
    [CmdletBinding()]
    param($Department, $Catalog)
    $keys = [System.Collections.Generic.List[string]]::new()
    $seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    if ($null -eq $Department) { return @() }
    try {
        foreach ($k in @($Department.licenseKeys)) {
            if ([string]::IsNullOrWhiteSpace([string]$k)) { continue }
            if ($seen.Add([string]$k)) { $keys.Add([string]$k) }
        }
    } catch { }
    $skus = @()
    try { $skus = @($Department.licenseSkuPartNumbers | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { ([string]$_).ToUpperInvariant() }) } catch { $skus = @() }
    if ($skus.Count -gt 0) {
        foreach ($entry in @($Catalog)) {
            if ($null -eq $entry) { continue }
            if (-not [bool]$entry.Assignable) { continue }
            if ($skus -contains ([string]$entry.SkuPartNumber).ToUpperInvariant()) {
                if ($seen.Add([string]$entry.Key)) { $keys.Add([string]$entry.Key) }
            }
        }
    }
    return @($keys)
}

function Get-OnboardDomainName {
    <# Returns the lower-case domain name from a Graph domain object (the id property is the domain name; name is accepted for older fixtures). #>
    [CmdletBinding()]
    param($Domain)
    if ($null -eq $Domain) { return '' }
    try {
        $id = [string]$Domain.id
        if (-not [string]::IsNullOrWhiteSpace($id)) { return $id.Trim().ToLowerInvariant() }
    } catch { }
    try {
        $name = [string]$Domain.name
        if (-not [string]::IsNullOrWhiteSpace($name)) { return $name.Trim().ToLowerInvariant() }
    } catch { }
    return ''
}

function Test-OnboardUpnFormat {
    <# Simple UPN shape check used by plan/worker validation for user-supplied UPN values (copy access). #>
    [CmdletBinding()]
    param([string]$Upn)
    if ([string]::IsNullOrWhiteSpace($Upn)) { return $false }
    return ($Upn.Trim() -match '^[^@\s]+@[^@\s]+\.[^@\s]+$')
}

function ConvertTo-OnboardLifecycleDate {
    <# Normalises an optional lifecycle date (hire/leave) to an ISO 8601 UTC string. Returns @{ Ok; Value; Error }. #>
    [CmdletBinding()]
    param([string]$Text)
    $result = @{ Ok = $true; Value = ''; Error = '' }
    if ([string]::IsNullOrWhiteSpace($Text)) { return $result }
    $parsed = [datetime]::MinValue
    $styles = [System.Globalization.DateTimeStyles]::AssumeUniversal -bor [System.Globalization.DateTimeStyles]::AdjustToUniversal
    if (-not [datetime]::TryParse($Text.Trim(), [System.Globalization.CultureInfo]::InvariantCulture, $styles, [ref]$parsed)) {
        $result.Ok = $false
        $result.Error = ('"{0}" is not a valid date. Use yyyy-MM-dd or an ISO 8601 date/time.' -f $Text)
        return $result
    }
    $result.Value = $parsed.ToString('yyyy-MM-ddTHH:mm:ssZ', [System.Globalization.CultureInfo]::InvariantCulture)
    return $result
}

function ConvertTo-OnboardOtherMails {
    <# Normalises otherMails input (string separated by comma/semicolon/newline, or array) into a list. Returns @{ Values; Invalid }. #>
    [CmdletBinding()]
    param($InputValue)
    $values = [System.Collections.Generic.List[string]]::new()
    $invalid = [System.Collections.Generic.List[string]]::new()
    $seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $rawItems = [System.Collections.Generic.List[string]]::new()
    if ($null -ne $InputValue) {
        if (($InputValue -is [string]) -or -not ($InputValue -is [System.Collections.IEnumerable])) {
            foreach ($part in ([string]$InputValue -split '[,;\r\n]+')) { $rawItems.Add($part) }
        } else {
            foreach ($item in @($InputValue)) {
                if ($null -eq $item) { continue }
                if ($item -is [string]) {
                    foreach ($part in ($item -split '[,;\r\n]+')) { $rawItems.Add($part) }
                } else {
                    $rawItems.Add([string]$item)
                }
            }
        }
    }
    foreach ($raw in $rawItems) {
        $addr = ([string]$raw).Trim()
        if ([string]::IsNullOrWhiteSpace($addr)) { continue }
        if (-not (Test-OnboardUpnFormat -Upn $addr)) { $invalid.Add($addr); continue }
        if ($seen.Add($addr)) { $values.Add($addr) }
    }
    return @{ Values = @($values); Invalid = @($invalid) }
}

function Get-OnboardTenantGroup {
    <# Returns the cached tenant resolution for a configured group key, or $null. #>
    [CmdletBinding()]
    param($Sync, [string]$Key)
    if ($null -eq $Sync -or [string]::IsNullOrWhiteSpace($Key)) { return $null }
    $tenant = $Sync.Tenant
    if ($null -eq $tenant -or -not $tenant.Loaded) { return $null }
    foreach ($g in @($tenant.Groups)) {
        if ($g -and ([string]$g.Key -ieq $Key)) { return $g }
    }
    return $null
}

function Get-OnboardLicenseDetail {
    <# Human-readable availability text for a configured license, used in checkbox lists. #>
    [CmdletBinding()]
    param($Config, $Sync, $License)
    if ($null -eq $License) { return '' }
    $bits = [System.Collections.Generic.List[string]]::new()
    $bits.Add([string]$License.skuPartNumber)
    $state = Get-OnboardSkuState -Sync $Sync -SkuPartNumber ([string]$License.skuPartNumber)
    if ($state.Error) {
        $bits.Add([string]$state.Error)
    } elseif ($state.Found) {
        $bits.Add(('{0} of {1} seat(s) available' -f $state.Available, $state.EnabledSeats))
    }
    if (@($License.disabledPlans).Count -gt 0) {
        $bits.Add(('{0} disabled plan(s)' -f @($License.disabledPlans).Count))
    }
    return ($bits -join ' | ')
}

function Get-OnboardGroupDetail {
    <# Human-readable resolution text for a configured group, used in checkbox lists. #>
    [CmdletBinding()]
    param($Config, $Sync, $Group)
    if ($null -eq $Group) { return '' }
    if ($null -eq $Sync -or -not $Sync.GraphConnected) { return 'Not checked - connect to Microsoft Graph.' }
    $tenant = $Sync.Tenant
    if ($null -eq $tenant -or -not $tenant.Loaded) { return 'Not checked - tenant inventory is not loaded.' }
    $g = Get-OnboardTenantGroup -Sync $Sync -Key ([string]$Group.key)
    if ($null -eq $g) { return 'Not checked - group resolution has not run.' }
    if (-not $g.Found) {
        $err = if ($g.Error) { [string]$g.Error } else { 'not found in the tenant' }
        return ('Not resolved: {0}' -f $err)
    }
    if ($g.IsDynamic) { return ('Resolved ({0}) | dynamic membership - cannot be assigned manually' -f [string]$g.Id) }
    if ($g.IsSynced) { return ('Resolved ({0}) | synced from on-premises AD - cloud membership may be rejected' -f [string]$g.Id) }
    return ('Resolved ({0})' -f [string]$g.Id)
}

function Resolve-OnboardContractorGroupKeys {
    <#
        Returns the effective group key list. When Contractor is true and the contractor option
        is enabled, excluded groups (for example All Staff) are removed and the configured
        contractor-only extra groups are added. Pure function; de-duplicates case-insensitively.
    #>
    [CmdletBinding()]
    param(
        $Config,
        [string[]]$GroupKeys = @(),
        [bool]$Contractor = $false
    )
    $exclude = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $extra = [System.Collections.Generic.List[string]]::new()
    $apply = $false
    if ($Contractor -and $null -ne $Config) {
        try {
            if ($Config.options -and $Config.options.contractor -and [bool]$Config.options.contractor.enabled) {
                $apply = $true
                foreach ($k in @($Config.options.contractor.excludeGroupKeys)) { if (-not [string]::IsNullOrWhiteSpace([string]$k)) { [void]$exclude.Add([string]$k) } }
                foreach ($k in @($Config.options.contractor.extraGroupKeys)) { if (-not [string]::IsNullOrWhiteSpace([string]$k)) { $extra.Add([string]$k) } }
            }
        } catch { $apply = $false }
    }
    $result = [System.Collections.Generic.List[string]]::new()
    $seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($k in @($GroupKeys)) {
        if ([string]::IsNullOrWhiteSpace([string]$k)) { continue }
        if ($apply -and $exclude.Contains([string]$k)) { continue }
        if ($seen.Add([string]$k)) { $result.Add([string]$k) }
    }
    foreach ($k in $extra) {
        if ($seen.Add($k)) { $result.Add($k) }
    }
    return @($result)
}

function Get-OnboardGroupAssignedSkuPartNumbers {
    <# Returns the SKU part numbers that are assigned to at least one resolved tenant group (group-based licensing). #>
    [CmdletBinding()]
    param($Sync)
    $set = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    if ($null -eq $Sync -or $null -eq $Sync.Tenant) { return @() }
    $tenant = $Sync.Tenant
    try {
        foreach ($sp in @($tenant.GroupAssignedSkuPartNumbers)) {
            if (-not [string]::IsNullOrWhiteSpace([string]$sp)) { [void]$set.Add([string]$sp) }
        }
    } catch { }
    try {
        foreach ($g in @($tenant.Groups)) {
            if ($null -eq $g -or -not $g.Found) { continue }
            foreach ($sp in @($g.AssignedSkuPartNumbers)) {
                if (-not [string]::IsNullOrWhiteSpace([string]$sp)) { [void]$set.Add([string]$sp) }
            }
            foreach ($sid in @($g.AssignedSkuIds)) {
                if ([string]::IsNullOrWhiteSpace([string]$sid)) { continue }
                foreach ($s in @($tenant.Skus)) {
                    if ($null -eq $s) { continue }
                    $ids = @($s.SkuIds)
                    if ($ids -contains [string]$sid) { [void]$set.Add([string]$s.SkuPartNumber) }
                }
            }
        }
    } catch { }
    return @($set)
}

function Get-OnboardHiddenLicenseKeys {
    <#
        When options.hideGroupAssignedLicenses is true, returns the configured license keys whose
        SKU is assigned to a resolved tenant group (so they are granted through group membership
        and are not offered for direct assignment). Otherwise returns an empty array.
    #>
    [CmdletBinding()]
    param($Config, $Sync)
    $hidden = [System.Collections.Generic.List[string]]::new()
    if ($null -eq $Config) { return @() }
    $flag = $false
    try { if ($Config.options) { $flag = [bool]$Config.options.hideGroupAssignedLicenses } } catch { $flag = $false }
    if (-not $flag) { return @() }
    $assigned = @(Get-OnboardGroupAssignedSkuPartNumbers -Sync $Sync)
    if ($assigned.Count -eq 0) { return @() }
    foreach ($lic in @(Get-OnboardAvailableLicenses -Config $Config -Sync $Sync)) {
        if ($null -eq $lic) { continue }
        if ($assigned -contains [string]$lic.SkuPartNumber) { $hidden.Add([string]$lic.Key) }
    }
    return @($hidden)
}

function Get-OnboardOperatorCapabilities {
    <#
        Converts the captured permission snapshot (active roles, PIM eligible/active roles,
        administrative-unit scoped assignments and custom roles) into advisory workflow
        capabilities. Microsoft Graph always enforces authorisation server-side: these flags
        only drive UI greying and guidance, never a security decision.
    #>
    [CmdletBinding()]
    param($Permission, [string]$Profile = '')

    $caps = [ordered]@{
        Profile                 = 'provisioning'
        DetectionStatus         = 'Not connected'
        ActiveRoles             = @()
        EligibleRoles           = @()
        CustomRoles             = @()
        AdministrativeUnitRoles = @()
        RoleAssignableGroups    = @()
        GlobalAdministrator     = $false
        UserAdministrator       = $false
        LicenseAdministrator    = $false
        GroupsAdministrator     = $false
        CanManageUsers          = $true
        CanManageLicenses       = $true
        CanManageGroups         = $true
        Inconclusive            = $true
        Notes                   = @()
    }
    if (-not [string]::IsNullOrWhiteSpace($Profile)) { $caps.Profile = $Profile.ToLowerInvariant() }
    $notes = [System.Collections.Generic.List[string]]::new()
    $activeSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $eligibleSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $allSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $customSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $auList = [System.Collections.Generic.List[object]]::new()

    $graph = $null
    if ($null -ne $Permission) { try { $graph = $Permission.Graph } catch { $graph = $null } }
    if ($null -ne $graph) {
        $caps.DetectionStatus = 'Roles detected (advisory)'
        foreach ($r in @($graph.DirectoryRoles)) { if (-not [string]::IsNullOrWhiteSpace([string]$r)) { [void]$activeSet.Add([string]$r); [void]$allSet.Add([string]$r) } }
        foreach ($r in @($graph.PimActiveRoles)) { if (-not [string]::IsNullOrWhiteSpace([string]$r)) { [void]$activeSet.Add([string]$r); [void]$allSet.Add([string]$r) } }
        foreach ($r in @($graph.PimEligibleRoles)) { if (-not [string]::IsNullOrWhiteSpace([string]$r)) { [void]$eligibleSet.Add([string]$r); [void]$allSet.Add([string]$r) } }
        foreach ($r in @($graph.CustomRoles)) { if (-not [string]::IsNullOrWhiteSpace([string]$r)) { [void]$customSet.Add([string]$r); [void]$allSet.Add([string]$r) } }
        foreach ($a in @($graph.AdministrativeUnitAssignments)) {
            if ($null -eq $a) { continue }
            $roleName = ''
            $scopeText = ''
            try { $roleName = [string]$a.Role } catch { }
            try { $scopeText = [string]$a.Scope } catch { }
            if ([string]::IsNullOrWhiteSpace($roleName)) { continue }
            $auList.Add([pscustomobject]@{ Role = $roleName; Scope = $scopeText })
            [void]$allSet.Add($roleName)
        }
        foreach ($g in @($graph.RoleAssignableGroups)) { if (-not [string]::IsNullOrWhiteSpace([string]$g)) { $caps.RoleAssignableGroups += [string]$g } }
        foreach ($n in @($graph.RoleDetectionNotes)) { if (-not [string]::IsNullOrWhiteSpace([string]$n)) { $notes.Add([string]$n) } }
    }
    $caps.ActiveRoles = @($activeSet)
    $caps.EligibleRoles = @($eligibleSet)
    $caps.CustomRoles = @($customSet)
    $caps.AdministrativeUnitRoles = @($auList)

    if ([string]::IsNullOrWhiteSpace($caps.Profile)) { $caps.Profile = 'provisioning' }
    if ($caps.Profile -eq 'readonly') {
        $caps.CanManageUsers = $false
        $caps.CanManageLicenses = $false
        $caps.CanManageGroups = $false
        $caps.Inconclusive = $false
        $caps.DetectionStatus = 'Read-only permission profile'
        $notes.Add('The read-only permission profile (options.permissionProfile = readonly) does not grant write operations; user creation, license assignment and group membership changes are disabled.')
        $caps.Notes = @($notes)
        return [pscustomobject]$caps
    }
    if ($null -eq $graph) {
        $caps.DetectionStatus = 'Not connected - role checks unavailable (advisory)'
        $caps.Notes = @($notes)
        return [pscustomobject]$caps
    }

    $hasRoleInfo = ($allSet.Count -gt 0)
    $hasCustom = ($customSet.Count -gt 0)
    if (-not $hasRoleInfo) {
        $caps.DetectionStatus = 'No directory roles reported (advisory)'
        $caps.Inconclusive = $true
        $notes.Add('No Entra ID directory roles were reported for the operator. Role detection is advisory only; Microsoft Graph enforces authorisation when each operation runs.')
        $caps.Notes = @($notes)
        return [pscustomobject]$caps
    }
    if ($hasCustom) {
        $notes.Add(('Custom directory role(s) detected ({0}); their permissions cannot be inferred, so all workflow sections remain available and Graph enforces access.' -f (@($customSet) -join ', ')))
    }
    $caps.Inconclusive = $hasCustom
    $caps.GlobalAdministrator = ($activeSet.Contains('Global Administrator') -or $activeSet.Contains('Company Administrator'))
    $caps.UserAdministrator = ($activeSet.Contains('User Administrator'))
    $caps.LicenseAdministrator = ($activeSet.Contains('License Administrator'))
    $caps.GroupsAdministrator = ($activeSet.Contains('Groups Administrator'))

    $caps.CanManageUsers = ($caps.GlobalAdministrator -or $caps.UserAdministrator -or $hasCustom)
    $caps.CanManageLicenses = ($caps.GlobalAdministrator -or $caps.LicenseAdministrator -or $hasCustom)
    $caps.CanManageGroups = ($caps.GlobalAdministrator -or $caps.GroupsAdministrator -or $hasCustom)

    if (-not $caps.CanManageUsers) { $notes.Add('User creation, manager assignment and profile fields require Global Administrator or User Administrator (or an equivalent custom role). This section is greyed out.') }
    if (-not $caps.CanManageLicenses) { $notes.Add('License assignment requires Global Administrator or License Administrator (or an equivalent custom role). License selection is greyed out.') }
    if (-not $caps.CanManageGroups) { $notes.Add('Group membership changes require Global Administrator or Groups Administrator (or an equivalent custom role). Group selection is greyed out.') }
    foreach ($r in @($eligibleSet)) {
        if (-not $activeSet.Contains($r)) { $notes.Add(('PIM-eligible role "{0}" is not currently activated; activate it in Privileged Identity Management if the operation is denied.' -f $r)) }
    }
    if ($auList.Count -gt 0) {
        foreach ($a in $auList) { $notes.Add(('Role "{0}" is scoped to an administrative unit ({1}); permissions apply only to objects in that scope.' -f [string]$a.Role, $(if ([string]::IsNullOrWhiteSpace([string]$a.Scope)) { 'scope not reported' } else { [string]$a.Scope }))) }
    }
    if (@($caps.RoleAssignableGroups).Count -gt 0) {
        $notes.Add(('Role-assignable group membership detected ({0}); group-based role assignments are included in the active role list.' -f (@($caps.RoleAssignableGroups) -join ', ')))
    }
    $notes.Add('Role detection is advisory only. Microsoft Graph enforces authorisation server-side for every operation.')
    $caps.Notes = @($notes)
    return [pscustomobject]$caps
}

function Get-OnboardOperationReadiness {
    <#
        Per-operation permission readiness: explains exactly which workflow operation is blocked
        by the selected permission profile or missing delegated scopes, and how to remediate it.
    #>
    [CmdletBinding()]
    param($Config, $Sync)

    $profile = Get-OnboardPermissionProfile -Config $Config
    $scopeMap = Get-OnboardOperationScopeMap -Config $Config -Profile $profile
    $labels = @{
        CreateUser                = 'Create user account'
        AssignManager             = 'Assign manager'
        AssignLicenses            = 'Assign licenses'
        AddGroupMembership        = 'Add group memberships'
        VerifyAccount             = 'Verify created account'
        CreateTemporaryAccessPass = 'Create Temporary Access Pass'
        WriteLifecycleAttributes  = 'Write lifecycle attributes'
    }
    $connected = ($null -ne $Sync -and [bool]$Sync.GraphConnected)
    $granted = @()
    if ($null -ne $Sync) { try { $granted = @($Sync.GraphScopes) } catch { $granted = @() } }
    $list = [System.Collections.Generic.List[object]]::new()
    foreach ($op in @($scopeMap.Keys)) {
        $required = @($scopeMap[$op] | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
        $missing = @($required | Where-Object { $granted -notcontains $_ })
        $allowed = $true
        $reason = ''
        $remediation = ''
        if ($profile -eq 'readonly') {
            $allowed = $false
            $reason = 'the read-only permission profile (options.permissionProfile = readonly) does not grant write operations'
            $remediation = 'Set options.permissionProfile to "provisioning" in onboarding.config.json, select Reload config, then Disconnect and Connect again.'
        } elseif (-not $connected) {
            $allowed = $false
            $reason = 'not connected to Microsoft Graph'
            $remediation = 'Connect to Microsoft Graph to grant the delegated scopes required for this operation.'
        } elseif ($missing.Count -gt 0) {
            $allowed = $false
            $reason = ('missing required delegated scope(s): {0}' -f ($missing -join ', '))
            $remediation = ('Disconnect, then Connect again so the sign-in requests {0}.' -f ($missing -join ', '))
        }
        $list.Add([pscustomobject]@{
                Operation      = [string]$op
                Label          = [string]$labels[$op]
                RequiredScopes = @($required)
                MissingScopes  = @($missing)
                Allowed        = $allowed
                Reason         = $reason
                Remediation    = $remediation
            })
    }
    return @($list)
}

function Get-OnboardPlan {
    <#
        Builds the full validation plan and preview model from the form state, configuration, shared
        state (tenant cache / scopes / connection) and the username availability check result.
        Pure with respect to the UI and performs no Graph calls.
    #>
    [CmdletBinding()]
    param(
        [hashtable]$Form,
        $Config,
        $Sync,
        $UsernameCheck
    )

    if ($null -eq $Form) { $Form = @{} }
    $errors = [System.Collections.Generic.List[string]]::new()
    $warnings = [System.Collections.Generic.List[string]]::new()
    $steps = [System.Collections.Generic.List[string]]::new()
    $licensesOut = [System.Collections.Generic.List[object]]::new()
    $groupsOut = [System.Collections.Generic.List[object]]::new()
    $identity = [ordered]@{
        FirstName = ''; LastName = ''; DisplayName = ''; Domain = ''; LocalPart = ''; Upn = ''
        MailNickname = ''; FormatId = ''; FormatLabel = ''; Attempts = 0; CollidedCount = 0
    }
    $deptOut = $null; $locOut = $null; $usageOut = $null; $managerOut = $null
    $deptName = ''; $locName = ''; $usageLabel = ''; $jobTitle = ''; $office = ''; $company = ''
    $address = ''; $language = ''; $usageCode = ''
    $customPwd = $false; $pwdLength = 16; $forceChange = $true; $accountEnabled = $true; $dryRun = $false
    $contractor = $false
    $useTemporaryAccessPass = $false; $temporaryAccessPassEnabled = $false; $tapLifetimeMinutes = 60; $tapOneTimeUse = $true
    $lifecycleEnabled = $false
    $employeeId = ''; $employeeType = ''; $employeeHireDate = ''; $employeeLeaveDateTime = ''
    $mobilePhone = ''; $otherMails = @(); $showInAddressList = $true; $hasLifecycleAttributes = $false
    $ticketReference = ''
    $copyAccessEnabled = $false; $copyAccessFromUpn = ''

    if ($null -eq $Config) {
        $errors.Add('Configuration is not loaded. Fix the configuration file and reload it.')
        return [pscustomobject]@{
            Ready = $false; Errors = @($errors); Warnings = @(); Steps = @()
            Identity = [pscustomobject]$identity; Department = $null; Location = $null; UsageLocation = $null; Manager = $null
            DepartmentName = ''; LocationName = ''; UsageLabel = ''; JobTitle = ''; Office = ''; Company = ''
            Address = ''; Language = ''; Licenses = @(); Groups = @()
            Password = @{ Custom = $false; GeneratedLength = 16; ForceChange = $true; Style = 'memorable'; UseTemporaryAccessPass = $false }
            AccountEnabled = $true; DryRun = $false
            Contractor = $false; PermissionProfile = 'provisioning'; HiddenLicenseKeys = @()
            UseTemporaryAccessPass = $false
            TemporaryAccessPass = [pscustomobject]@{ Enabled = $false; Requested = $false; LifetimeMinutes = 60; OneTimeUse = $true; Detail = '' }
            Lifecycle = [pscustomobject]@{ Enabled = $false; Attributes = @() }
            TicketReference = ''; ApprovalRequired = $false
            CopyAccessEnabled = $false; CopyAccessFromUpn = ''
            OperationReadiness = @(); OperatorCapabilities = $null
        }
    }

    $firstName = ConvertTo-OnboardText $Form['FirstName']
    $lastName = ConvertTo-OnboardText $Form['LastName']
    $displayName = ConvertTo-OnboardText $Form['DisplayName']
    $formatId = ConvertTo-OnboardText $Form['FormatId']
    $domain = (ConvertTo-OnboardText $Form['Domain']).ToLowerInvariant()
    if ([string]::IsNullOrWhiteSpace($domain)) { $domain = [string]$Config.organization.defaultDomain }
    $usageCode = (ConvertTo-OnboardText $Form['UsageLocation']).ToUpperInvariant()
    $jobTitle = ConvertTo-OnboardText $Form['JobTitle']
    $dryRun = ConvertTo-OnboardBoolean $Form['DryRun'] ([bool]$Config.safety.dryRunDefault)
    $accountEnabled = ConvertTo-OnboardBoolean $Form['AccountEnabled'] ([bool]$Config.defaults.accountEnabled)
    $forceChange = ConvertTo-OnboardBoolean $Form['ForceChangePassword'] ([bool]$Config.password.requireChangeNextSignIn)
    $customPwd = ConvertTo-OnboardBoolean $Form['CustomPassword'] $false
    $pwdLength = [int]$Config.password.length
    $contractor = ConvertTo-OnboardBoolean $Form['Contractor'] $false
    $contractorApplied = $false
    try {
        if ($contractor -and $Config.options -and $Config.options.contractor -and [bool]$Config.options.contractor.enabled) { $contractorApplied = $true }
    } catch { $contractorApplied = $false }

    # ---- Optional feature options and form fields -----------------------------------------------
    $tapOptionEnabled = Get-OnboardFeatureOption -Config $Config -Name 'temporaryAccessPass' -Default $true
    $tapDefaultLifetime = 60
    $tapDefaultOneTime = $true
    try {
        if ($Config.options -and $Config.options.temporaryAccessPass) {
            if ($null -ne $Config.options.temporaryAccessPass['defaultLifetimeMinutes']) { $tapDefaultLifetime = [int]$Config.options.temporaryAccessPass['defaultLifetimeMinutes'] }
            if ($null -ne $Config.options.temporaryAccessPass['defaultOneTimeUse']) { $tapDefaultOneTime = [bool]$Config.options.temporaryAccessPass['defaultOneTimeUse'] }
        }
    } catch { }
    $lifecycleOptionEnabled = Get-OnboardFeatureOption -Config $Config -Name 'lifecycle' -Default $true
    $lifecycleEnabled = $lifecycleOptionEnabled
    $copyOptionEnabled = Get-OnboardFeatureOption -Config $Config -Name 'copyAccess' -Default $true
    $copyAccessEnabled = $copyOptionEnabled
    $requireTicket = $false
    try { if ($Config.options -and $Config.options.approval) { $requireTicket = [bool]$Config.options.approval['requireTicket'] } } catch { $requireTicket = $false }

    $tapRequested = ConvertTo-OnboardBoolean $Form['UseTemporaryAccessPass'] $false
    $useTemporaryAccessPass = $false
    if ($tapRequested) {
        if (-not $tapOptionEnabled) {
            $errors.Add('Temporary Access Pass is disabled by options.temporaryAccessPass.enabled.')
        } else {
            $useTemporaryAccessPass = $true
        }
        $tapLifetimeMinutes = $tapDefaultLifetime
        $tapLifetimeText = ConvertTo-OnboardText $Form['TemporaryAccessPassLifetimeMinutes']
        if (-not [string]::IsNullOrWhiteSpace($tapLifetimeText)) {
            $parsedLifetime = 0
            if (-not [int]::TryParse($tapLifetimeText, [ref]$parsedLifetime)) {
                $errors.Add('Temporary Access Pass lifetime must be a whole number of minutes.')
            } else {
                $tapLifetimeMinutes = $parsedLifetime
            }
        }
        $minTap = 10; $maxTap = 480
        try { if ($script:TemporaryAccessPassMinMinutes) { $minTap = [int]$script:TemporaryAccessPassMinMinutes } } catch { }
        try { if ($script:TemporaryAccessPassMaxMinutes) { $maxTap = [int]$script:TemporaryAccessPassMaxMinutes } } catch { }
        if ($tapLifetimeMinutes -lt $minTap -or $tapLifetimeMinutes -gt $maxTap) {
            $errors.Add(('Temporary Access Pass lifetime must be between {0} and {1} minutes.' -f $minTap, $maxTap))
        }
        $tapOneTimeUse = ConvertTo-OnboardBoolean $Form['TemporaryAccessPassOneTimeUse'] $tapDefaultOneTime
    }
    $temporaryAccessPassEnabled = $useTemporaryAccessPass

    $lifecycleAttributes = [ordered]@{}
    if ($lifecycleEnabled) {
        $employeeId = ConvertTo-OnboardText $Form['EmployeeId']
        $employeeType = ConvertTo-OnboardText $Form['EmployeeType']
        $mobilePhone = ConvertTo-OnboardText $Form['MobilePhone']
        $hireText = ConvertTo-OnboardText $Form['EmployeeHireDate']
        $leaveText = ConvertTo-OnboardText $Form['EmployeeLeaveDateTime']
        $showInAddressList = ConvertTo-OnboardBoolean $Form['ShowInAddressList'] $true
        if ($employeeId.Length -gt 128) { $errors.Add('Employee ID must be 128 characters or fewer.') }
        if ($employeeType.Length -gt 128) { $errors.Add('Employee type must be 128 characters or fewer.') }
        if ($mobilePhone.Length -gt 64) { $errors.Add('Mobile phone must be 64 characters or fewer.') }
        if (-not [string]::IsNullOrWhiteSpace($employeeId)) { $lifecycleAttributes['employeeId'] = $employeeId }
        if (-not [string]::IsNullOrWhiteSpace($employeeType)) { $lifecycleAttributes['employeeType'] = $employeeType }
        if (-not [string]::IsNullOrWhiteSpace($mobilePhone)) { $lifecycleAttributes['mobilePhone'] = $mobilePhone }
        $hireCheck = ConvertTo-OnboardLifecycleDate -Text $hireText
        if (-not $hireCheck.Ok) { $errors.Add(('Employee hire date: {0}' -f $hireCheck.Error)) }
        elseif ($hireCheck.Value) { $employeeHireDate = $hireCheck.Value; $lifecycleAttributes['employeeHireDate'] = $hireCheck.Value }
        $leaveCheck = ConvertTo-OnboardLifecycleDate -Text $leaveText
        if (-not $leaveCheck.Ok) { $errors.Add(('Employee leave date: {0}' -f $leaveCheck.Error)) }
        elseif ($leaveCheck.Value) { $employeeLeaveDateTime = $leaveCheck.Value; $lifecycleAttributes['employeeLeaveDateTime'] = $leaveCheck.Value }
        $otherMailsCheck = ConvertTo-OnboardOtherMails -InputValue $Form['OtherMails']
        if (@($otherMailsCheck.Invalid).Count -gt 0) {
            $errors.Add(('Other email address(es) are not valid: {0}.' -f (@($otherMailsCheck.Invalid) -join ', ')))
        }
        $otherMails = @($otherMailsCheck.Values)
        if ($otherMails.Count -gt 20) { $errors.Add('Other email addresses: 20 addresses or fewer are allowed.') }
        if ($otherMails.Count -gt 0) { $lifecycleAttributes['otherMails'] = @($otherMails) }
        $lifecycleAttributes['showInAddressList'] = [bool]$showInAddressList
        $hasLifecycleAttributes = ($lifecycleAttributes.Keys.Count -gt 1 -or -not [bool]$showInAddressList)
        if (-not [bool]$showInAddressList) { $warnings.Add('The account will be hidden from the global address list (showInAddressList = false).') }
    }

    $ticketReference = ConvertTo-OnboardText $Form['TicketReference']
    if ($ticketReference.Length -gt 256) { $errors.Add('Approval ticket reference must be 256 characters or fewer.') }
    if ($requireTicket -and [string]::IsNullOrWhiteSpace($ticketReference)) {
        $errors.Add('Enter an approval ticket reference (options.approval.requireTicket is true).')
    }

    $copyAccessFromUpn = (ConvertTo-OnboardText $Form['CopyAccessFromUpn']).ToLowerInvariant()
    if (-not [string]::IsNullOrWhiteSpace($copyAccessFromUpn)) {
        if (-not $copyOptionEnabled) {
            $errors.Add('Copy access is disabled by options.copyAccess.enabled.')
        } elseif (-not (Test-OnboardUpnFormat -Upn $copyAccessFromUpn)) {
            $errors.Add(('Copy access source "{0}" is not a valid user principal name.' -f $copyAccessFromUpn))
        }
    }

    # ---- Names ----
    if ([string]::IsNullOrWhiteSpace($firstName)) { $errors.Add('First name is required.') }
    elseif ($firstName.Length -gt 64) { $errors.Add('First name must be 64 characters or fewer.') }
    if ([string]::IsNullOrWhiteSpace($lastName)) { $errors.Add('Last name is required.') }
    elseif ($lastName.Length -gt 64) { $errors.Add('Last name must be 64 characters or fewer.') }
    if ([string]::IsNullOrWhiteSpace($displayName)) {
        $displayName = ((@($firstName, $lastName) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }) -join ' ')
    }
    if ([string]::IsNullOrWhiteSpace($displayName)) { $errors.Add('Display name is required.') }
    elseif ($displayName.Length -gt 256) { $errors.Add('Display name must be 256 characters or fewer.') }

    $identity.FirstName = $firstName
    $identity.LastName = $lastName
    $identity.DisplayName = $displayName
    $identity.Domain = $domain

    # ---- Connection, tenant and scopes ----
    $connected = ($null -ne $Sync -and [bool]$Sync.GraphConnected)
    if (-not $connected) {
        $errors.Add('Connect to Microsoft Graph before creating a user.')
    } else {
        $tenant = $Sync.Tenant
        if ($null -eq $tenant -or -not $tenant.Loaded) {
            $errors.Add('Tenant inventory is not loaded. Reconnect to Microsoft Graph.')
        }
        $requiredScopes = @(Get-OnboardRequiredScopes -Config $Config)
        $grantedScopes = @()
        try { $grantedScopes = @($Sync.GraphScopes) } catch { $grantedScopes = @() }
        $missingScopes = @($requiredScopes | Where-Object { $grantedScopes -notcontains $_ })
        if ($missingScopes.Count -gt 0) {
            $errors.Add(('The Microsoft Graph session is missing required scope(s): {0}. Disconnect and reconnect to grant them.' -f ($missingScopes -join ', ')))
        }
    }

    # ---- Domain ----
    if ([string]::IsNullOrWhiteSpace($domain)) {
        $errors.Add('No domain is selected.')
    } else {
        if (@($Config.organization.allowedDomains) -notcontains $domain) {
            $errors.Add(("Domain '{0}' is not listed in organization.allowedDomains." -f $domain))
        }
        if ($connected -and $null -ne $Sync.Tenant -and $Sync.Tenant.Loaded) {
            if ($Sync.Tenant.DomainError) {
                $errors.Add(('Domains could not be read from the tenant: {0}' -f [string]$Sync.Tenant.DomainError))
            } else {
                $verifiedDomains = @($Sync.Tenant.Domains | ForEach-Object { Get-OnboardDomainName -Domain $_ } | Where-Object { $_ })
                if ($verifiedDomains -notcontains $domain) {
                    $errors.Add(("Domain '{0}' is not a verified domain in the connected tenant (or is not allowed by the config)." -f $domain))
                }
            }
        }
    }

    # ---- Department ----
    $dept = Get-OnboardConfigDepartment -Config $Config -Id ([string]$Form['DepartmentId'])
    if ($null -eq $dept) {
        if ([bool]$Config.requirements.requireDepartment) { $errors.Add('Select a department.') }
        else { $warnings.Add('No department is selected; department defaults (job title, licenses, groups) were not applied.') }
    } else {
        $deptOut = $dept
        $deptName = [string]$dept.name
    }

    # ---- Location ----
    $loc = Get-OnboardConfigLocation -Config $Config -Id ([string]$Form['LocationId'])
    if ($null -eq $loc) {
        if ([bool]$Config.requirements.requireLocation) { $errors.Add('Select a location.') }
        else { $warnings.Add('No location is selected; office, company and address fields will not be set.') }
    } else {
        $locOut = $loc
        $locName = [string]$loc.name
        $office = [string]$loc.office
        $company = if (-not [string]::IsNullOrWhiteSpace([string]$loc.companyName)) { [string]$loc.companyName } else { [string]$Config.organization.companyName }
        $language = if (-not [string]::IsNullOrWhiteSpace([string]$loc.preferredLanguage)) { [string]$loc.preferredLanguage } else { [string]$Config.organization.defaultLanguage }
        $addrParts = [System.Collections.Generic.List[string]]::new()
        if (-not [string]::IsNullOrWhiteSpace([string]$loc.streetAddress)) { $addrParts.Add([string]$loc.streetAddress) }
        $cityLine = @([string]$loc.city, ((@([string]$loc.state, [string]$loc.postalCode) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }) -join ' ')) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
        if ($cityLine.Count -gt 0) { $addrParts.Add(($cityLine -join ', ')) }
        if (-not [string]::IsNullOrWhiteSpace([string]$loc.country)) { $addrParts.Add([string]$loc.country) }
        $address = ($addrParts -join ', ')
    }

    # ---- Usage location ----
    if ([string]::IsNullOrWhiteSpace($usageCode) -and $null -ne $loc) { $usageCode = [string]$loc.usageLocation }
    $usageDef = Get-OnboardConfigUsageLocation -Config $Config -Code $usageCode
    if ($null -eq $usageDef) {
        $errors.Add('Select a valid usage location (ISO 3166-1 alpha-2 country code such as US or GB).')
    } else {
        $usageOut = $usageDef
        $usageCode = [string]$usageDef.code
        $usageLabel = ('{0} - {1}' -f $usageDef.code, $usageDef.name)
    }

    # ---- Job title ----
    if ([string]::IsNullOrWhiteSpace($jobTitle)) {
        if ([bool]$Config.requirements.requireJobTitle) { $errors.Add('Select or enter a job title.') }
        else { $warnings.Add('No job title is set.') }
    } elseif ($jobTitle.Length -gt 128) {
        $errors.Add('Job title must be 128 characters or fewer.')
    }

    # ---- Manager ----
    $mgr = $Form['Manager']
    if ($null -ne $mgr) {
        $mgrId = ''
        try { $mgrId = [string]$mgr.Id } catch { $mgrId = '' }
        if ([string]::IsNullOrWhiteSpace($mgrId)) {
            $errors.Add('The selected manager is invalid. Search for and select the manager again.')
        } else {
            $managerOut = [ordered]@{
                Id                = $mgrId
                DisplayName       = [string]$mgr.DisplayName
                UserPrincipalName = [string]$mgr.UserPrincipalName
                AccountEnabled    = $true
                UserType          = ''
            }
            try { if ($null -ne $mgr.AccountEnabled) { $managerOut.AccountEnabled = [bool]$mgr.AccountEnabled } } catch { }
            try { if ($null -ne $mgr.UserType) { $managerOut.UserType = [string]$mgr.UserType } } catch { }
            if ([string]::IsNullOrWhiteSpace($managerOut.DisplayName)) { $managerOut.DisplayName = $managerOut.UserPrincipalName }
            if (-not $managerOut.AccountEnabled) { $errors.Add(('The selected manager ({0}) is disabled.' -f $managerOut.DisplayName)) }
            if ($managerOut.UserType -ieq 'Guest') { $warnings.Add(('The selected manager ({0}) is a guest account; verify this is intended.' -f $managerOut.DisplayName)) }
            $steps.Add(('Assign manager {0} ({1})' -f $managerOut.DisplayName, $managerOut.UserPrincipalName))
        }
    } elseif ([bool]$Config.requirements.requireManager) {
        $errors.Add('Select a manager (the configuration requires one).')
    }

    # ---- Username ----
    $checkKey = Get-OnboardUsernameRequestKey -FirstName $firstName -LastName $lastName -FormatId $formatId -Domain $domain
    $checkMatches = ($null -ne $UsernameCheck -and ([string]$UsernameCheck.Key -eq $checkKey))
    if (-not $checkMatches) {
        $errors.Add('Username availability has not been checked for the current name, format and domain.')
    } elseif (-not [bool]$UsernameCheck.Success) {
        $checkError = if ($UsernameCheck.Error) { [string]$UsernameCheck.Error } else { 'No available username could be generated.' }
        $errors.Add($checkError)
    } else {
        $identity.LocalPart = [string]$UsernameCheck.LocalPart
        $identity.Upn = [string]$UsernameCheck.Upn
        $identity.MailNickname = [string]$UsernameCheck.MailNickname
        $identity.FormatId = [string]$UsernameCheck.FormatId
        $identity.FormatLabel = [string]$UsernameCheck.FormatLabel
        $identity.Attempts = [int]$UsernameCheck.Attempts
        $identity.CollidedCount = @($UsernameCheck.Collisions).Count
        $steps.Add(('Create user account "{0}" ({1}) in Entra ID' -f $displayName, $identity.Upn))
    }
    if (-not [string]::IsNullOrWhiteSpace($copyAccessFromUpn) -and -not [string]::IsNullOrWhiteSpace($identity.Upn)) {
        if ($copyAccessFromUpn -ieq $identity.Upn) {
            $errors.Add('Copy access source must be a different user than the account being created.')
        }
    }

    # ---- Licenses ----
    # Group-assigned licenses can be hidden when options.hideGroupAssignedLicenses is enabled:
    # they are granted through group membership and are not assigned directly.
    $hiddenLicenseKeys = @(Get-OnboardHiddenLicenseKeys -Config $Config -Sync $Sync)
    $licenseCatalog = @(Get-OnboardAvailableLicenses -Config $Config -Sync $Sync)
    $requestedLicenses = @($Form['LicenseKeys'] | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { [string]$_ } | Select-Object -Unique)
    $selectedLicenses = @($requestedLicenses | Where-Object { $hiddenLicenseKeys -notcontains $_ })
    foreach ($hk in @($requestedLicenses | Where-Object { $hiddenLicenseKeys -contains $_ })) {
        $hName = $hk
        $hLic = Get-OnboardCatalogLicense -Catalog $licenseCatalog -Key $hk
        if ($null -ne $hLic) { $hName = [string]$hLic.DisplayName }
        $warnings.Add(('License "{0}" ({1}) is assigned through group membership and hidden by options.hideGroupAssignedLicenses; it will not be assigned directly.' -f $hName, $hk))
    }
    $skuNeeded = @{}
    foreach ($lk in $selectedLicenses) {
        $lic = Get-OnboardCatalogLicense -Catalog $licenseCatalog -Key $lk
        if ($null -eq $lic) { $errors.Add(("Selected license key '{0}' is not in the configuration." -f $lk)); continue }
        if (-not [bool]$lic.Assignable) { continue }
        $sp = ([string]$lic.SkuPartNumber).ToUpperInvariant()
        if (-not $skuNeeded.ContainsKey($sp)) { $skuNeeded[$sp] = 0 }
        $skuNeeded[$sp] = [int]$skuNeeded[$sp] + 1
    }
    foreach ($lk in $selectedLicenses) {
        $lic = Get-OnboardCatalogLicense -Catalog $licenseCatalog -Key $lk
        if ($null -eq $lic) { continue }
        $sp = [string]$lic.SkuPartNumber
        $detail = ''
        $availableOk = $false
        if (-not [bool]$lic.Assignable) {
            $detail = [string]$lic.Detail
            if ([string]::IsNullOrWhiteSpace($detail)) { $detail = 'License is not available for assignment.' }
            if ($connected) { $errors.Add(('License "{0}" ({1}): {2}' -f [string]$lic.DisplayName, $sp, $detail)) }
        } else {
            $need = [int]$skuNeeded[($sp.ToUpperInvariant())]
            if ([int]$lic.Available -lt $need) {
                $errors.Add(('License "{0}" ({1}): {2} seat(s) available but {3} needed.' -f [string]$lic.DisplayName, $sp, [int]$lic.Available, $need))
                $detail = ('{0} available but {1} needed' -f [int]$lic.Available, $need)
            } else {
                $availableOk = $true
                $detail = ('{0} of {1} seat(s) available; {2} needed' -f [int]$lic.Available, [int]$lic.EnabledSeats, $need)
            }
        }
        $licensesOut.Add([pscustomobject]@{
                Key           = [string]$lic.Key
                DisplayName   = [string]$lic.DisplayName
                SkuPartNumber = $sp
                DisabledPlans = @($lic.DisabledPlans)
                SkuId         = [string]$lic.SkuId
                Detail        = $detail
                Available     = $availableOk
            })
        if ($availableOk) { $steps.Add(('Assign license {0} ({1})' -f [string]$lic.DisplayName, $sp)) }
    }
    if ($selectedLicenses.Count -eq 0 -and [bool]$Config.requirements.requireLicense) {
        $licenseMessage = 'Select at least one license (the configuration requires a license).'
        if (-not $connected) {
            $licenseMessage += ' Connect to Microsoft Graph to load assignable licenses.'
        } elseif ($null -ne $Sync.Tenant -and $Sync.Tenant.SkuError) {
            $licenseMessage += (' License inventory could not be loaded from Microsoft Graph: {0}' -f [string]$Sync.Tenant.SkuError)
        } elseif ($null -ne $Sync.Tenant -and [bool]$Sync.Tenant.Loaded -and @($licenseCatalog | Where-Object { $null -ne $_ -and [bool]$_.Assignable }).Count -eq 0) {
            $licenseMessage += ' No assignable licenses were found in the connected tenant.'
        }
        $errors.Add($licenseMessage)
    }

    # ---- Groups ----
    # Contractor mode removes excluded groups (for example All Staff) and adds the configured
    # contractor-only groups. Worker-side Invoke-OnboardCreate applies the same rule.
    $requestedGroups = @($Form['GroupKeys'] | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { [string]$_ } | Select-Object -Unique)
    $selectedGroups = @(Resolve-OnboardContractorGroupKeys -Config $Config -GroupKeys $requestedGroups -Contractor $contractor)
    if ($contractorApplied) {
        foreach ($rk in @($requestedGroups | Where-Object { $selectedGroups -notcontains $_ })) {
            $rName = $rk
            $rGrp = Get-OnboardConfigGroup -Config $Config -Key $rk
            if ($null -ne $rGrp) { $rName = [string]$rGrp.displayName }
            $warnings.Add(('Contractor mode: group "{0}" is excluded by options.contractor.excludeGroupKeys and will not be assigned.' -f $rName))
        }
        foreach ($ak in @($selectedGroups | Where-Object { $requestedGroups -notcontains $_ })) {
            $aName = $ak
            $aGrp = Get-OnboardConfigGroup -Config $Config -Key $ak
            if ($null -ne $aGrp) { $aName = [string]$aGrp.displayName }
            $warnings.Add(('Contractor mode: group "{0}" is added by options.contractor.extraGroupKeys.' -f $aName))
        }
    }
    foreach ($gk in $selectedGroups) {
        $cg = Get-OnboardConfigGroup -Config $Config -Key $gk
        if ($null -eq $cg) { $errors.Add(("Selected group key '{0}' is not in the configuration." -f $gk)); continue }
        $gs = Get-OnboardTenantGroup -Sync $Sync -Key $gk
        $detail = ''
        $availableOk = $false
        if ($null -eq $gs) {
            if ($connected) { $errors.Add(('Group "{0}" has not been resolved in the tenant. Reconnect to Microsoft Graph.' -f [string]$cg.displayName)) }
            $detail = 'Not resolved'
        } elseif (-not $gs.Found) {
            $gerr = if ($gs.Error) { [string]$gs.Error } else { 'not found in the tenant' }
            if ($connected) { $errors.Add(('Group "{0}" could not be resolved: {1}' -f [string]$cg.displayName, $gerr)) }
            $detail = $gerr
        } elseif ($gs.IsDynamic) {
            $errors.Add(('Group "{0}" has dynamic membership and cannot be assigned manually.' -f [string]$cg.displayName))
            $detail = 'Dynamic membership - cannot be assigned manually'
        } else {
            $availableOk = $true
            $detail = ('Resolved ({0})' -f [string]$gs.Id)
            if ($gs.NameMismatch) {
                $tenantName = [string]$gs.DisplayName
                if ([string]::IsNullOrWhiteSpace($tenantName)) { $tenantName = '(unknown)' }
                $warnings.Add(('Group key "{0}" resolves by object id to tenant group "{1}", which differs from the configured displayName "{2}".' -f [string]$cg.key, $tenantName, [string]$cg.displayName))
                $detail = $detail + '; tenant display name differs from configuration'
            }
            if ($gs.IsSynced) {
                $warnings.Add(('Group "{0}" is synchronized from on-premises AD; adding a cloud member may be rejected.' -f [string]$cg.displayName))
                $detail = $detail + '; synced from on-premises AD'
            }
            $steps.Add(('Add user to group {0}' -f [string]$cg.displayName))
        }
        $groupsOut.Add([pscustomobject]@{
                Key         = [string]$cg.key
                DisplayName = [string]$cg.displayName
                Id          = $(if ($gs) { [string]$gs.Id } else { '' })
                Detail      = $detail
                Available   = $availableOk
            })
    }
    if ($selectedGroups.Count -eq 0 -and [bool]$Config.requirements.requireAtLeastOneGroup) {
        $errors.Add('Select at least one group (the configuration requires one).')
    }

    if ($hasLifecycleAttributes) {
        $attrNames = @($lifecycleAttributes.Keys)
        $steps.Add(('Write lifecycle attributes ({0})' -f ($attrNames -join ', ')))
    }
    if (-not [string]::IsNullOrWhiteSpace($copyAccessFromUpn)) {
        $steps.Add(('Copy access from colleague {0} (read group memberships and licenses at run time)' -f $copyAccessFromUpn))
    }
    if ($useTemporaryAccessPass -and -not [string]::IsNullOrWhiteSpace($identity.Upn)) {
        $steps.Add(('Create a Temporary Access Pass for {0} (lifetime {1} min, {2})' -f $identity.Upn, $tapLifetimeMinutes, $(if ($tapOneTimeUse) { 'one-time use' } else { 'reusable until expiry' })))
    }
    if (-not [string]::IsNullOrWhiteSpace($identity.Upn)) {
        $steps.Add('Verify the created account and write the audit summary')
    }

    # ---- Password (not required when a Temporary Access Pass is used) ----
    if ($useTemporaryAccessPass) {
        $forceChange = $false
    } else {
        if ($customPwd) {
            $p1 = [string]$Form['CustomPasswordValue']
            $p2 = [string]$Form['ConfirmPassword']
            if ([string]::IsNullOrEmpty($p1)) {
                $errors.Add('Enter a custom temporary password.')
            } else {
                $policy = Test-OnboardPasswordPolicy -Password $p1 -MinLength $script:MinPasswordLength
                if (-not $policy.Ok) { $errors.Add(('Custom temporary password does not meet the policy: {0}.' -f ($policy.Issues -join '; '))) }
                if ($p1 -cne $p2) { $errors.Add('The custom temporary passwords do not match.') }
            }
        } else {
            $generated = [string]$Form['GeneratedPassword']
            if ([string]::IsNullOrEmpty($generated)) {
                $errors.Add('Temporary password has not been generated. Click Regenerate.')
            } else {
                $policy = Test-OnboardPasswordPolicy -Password $generated -MinLength $script:MinPasswordLength
                if (-not $policy.Ok) { $errors.Add(('Generated temporary password does not meet the policy: {0}.' -f ($policy.Issues -join '; '))) }
            }
        }
        if (-not $forceChange) { $warnings.Add('Password change at first sign-in is disabled. Consider requiring a password change.') }
    }
    if (-not $accountEnabled) { $warnings.Add('The account will be created disabled. The new hire cannot sign in until the account is enabled.') }

    # ---- Per-operation permission readiness and advisory role detection -------------------------
    $permissionProfile = Get-OnboardPermissionProfile -Config $Config
    $opReadiness = @(Get-OnboardOperationReadiness -Config $Config -Sync $Sync)
    $capabilities = Get-OnboardOperatorCapabilities -Permission $(if ($null -ne $Sync -and $Sync.Permissions) { $Sync.Permissions } else { $null }) -Profile $permissionProfile
    $neededOps = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    [void]$neededOps.Add('CreateUser')
    [void]$neededOps.Add('VerifyAccount')
    if ($null -ne $managerOut) { [void]$neededOps.Add('AssignManager') }
    if ($selectedLicenses.Count -gt 0 -or -not [string]::IsNullOrWhiteSpace($copyAccessFromUpn)) { [void]$neededOps.Add('AssignLicenses') }
    if ($selectedGroups.Count -gt 0 -or -not [string]::IsNullOrWhiteSpace($copyAccessFromUpn)) { [void]$neededOps.Add('AddGroupMembership') }
    if ($useTemporaryAccessPass) { [void]$neededOps.Add('CreateTemporaryAccessPass') }
    if ($hasLifecycleAttributes) { [void]$neededOps.Add('WriteLifecycleAttributes') }
    foreach ($op in $opReadiness) {
        if ($op.Allowed) { continue }
        if (-not $neededOps.Contains([string]$op.Operation)) { continue }
        if ([string]$op.Reason -eq 'not connected to Microsoft Graph') { continue }
        $errors.Add(('Operation "{0}" is blocked: {1}. {2}' -f [string]$op.Label, [string]$op.Reason, [string]$op.Remediation))
    }

    # ---- Session creation limit ----
    $maxCreates = [int]$Config.safety.maxCreatesPerSession
    $createdCount = 0
    if ($null -ne $Sync) { try { $createdCount = [int]$Sync.CreatedCount } catch { $createdCount = 0 } }
    if (-not $dryRun -and $maxCreates -gt 0 -and $createdCount -ge $maxCreates) {
        $errors.Add(('Session creation limit reached ({0} of {1}). Restart the tool before creating more users.' -f $createdCount, $maxCreates))
    }

    $pwdStyle = 'memorable'
    try { if ($Config.password.style) { $pwdStyle = ([string]$Config.password.style).ToLowerInvariant() } } catch { $pwdStyle = 'memorable' }

    return [pscustomobject]@{
        Ready                = ($errors.Count -eq 0)
        Errors               = @($errors)
        Warnings             = @($warnings)
        Steps                = @($steps)
        Identity             = [pscustomobject]$identity
        Department           = $deptOut
        Location             = $locOut
        UsageLocation        = $usageOut
        Manager              = $(if ($managerOut) { [pscustomobject]$managerOut } else { $null })
        DepartmentName       = $deptName
        DepartmentId         = $(if ($null -ne $dept) { [string]$dept.id } else { '' })
        LocationName         = $locName
        LocationId           = $(if ($null -ne $loc) { [string]$loc.id } else { '' })
        UsageLabel           = $usageLabel
        JobTitle             = $jobTitle
        Office               = $office
        Company              = $company
        Address              = $address
        Language             = $language
        Licenses             = @($licensesOut)
        Groups               = @($groupsOut)
        Password             = @{ Custom = $customPwd; GeneratedLength = $pwdLength; ForceChange = $forceChange; Style = $pwdStyle; UseTemporaryAccessPass = [bool]$useTemporaryAccessPass }
        AccountEnabled       = $accountEnabled
        DryRun               = $dryRun
        Contractor           = [bool]$contractorApplied
        PermissionProfile    = $permissionProfile
        HiddenLicenseKeys    = @($hiddenLicenseKeys)
        UseTemporaryAccessPass = [bool]$useTemporaryAccessPass
        TemporaryAccessPass  = [pscustomobject]@{
            Enabled         = [bool]$useTemporaryAccessPass
            Requested       = [bool]$tapRequested
            OptionEnabled   = [bool]$tapOptionEnabled
            LifetimeMinutes = $tapLifetimeMinutes
            OneTimeUse      = [bool]$tapOneTimeUse
            Detail          = $(if ($useTemporaryAccessPass) { 'Lifetime {0} min, {1}' -f $tapLifetimeMinutes, $(if ($tapOneTimeUse) { 'one-time use' } else { 'reusable until expiry' }) } elseif (-not $tapOptionEnabled) { 'Disabled by options.temporaryAccessPass.enabled' } else { 'Not requested' })
        }
        Lifecycle            = [pscustomobject]@{
            Enabled    = [bool]$lifecycleEnabled
            Attributes = $(if ($lifecycleEnabled -and $hasLifecycleAttributes) { [pscustomobject][ordered]@{ employeeId = $employeeId; employeeType = $employeeType; employeeHireDate = $employeeHireDate; employeeLeaveDateTime = $employeeLeaveDateTime; mobilePhone = $mobilePhone; otherMails = @($otherMails); showInAddressList = [bool]$showInAddressList } } else { $null })
        }
        EmployeeId           = $employeeId
        EmployeeType         = $employeeType
        EmployeeHireDate     = $employeeHireDate
        EmployeeLeaveDateTime = $employeeLeaveDateTime
        MobilePhone          = $mobilePhone
        OtherMails           = @($otherMails)
        ShowInAddressList    = [bool]$showInAddressList
        TicketReference      = $ticketReference
        ApprovalRequired     = [bool]$requireTicket
        CopyAccessEnabled    = [bool]$copyAccessEnabled
        CopyAccessFromUpn    = $copyAccessFromUpn
        OperationReadiness   = @($opReadiness)
        OperatorCapabilities = $capabilities
    }
}

function Get-OnboardPlanText {
    <# Formats a plan object (from Get-OnboardPlan) into the human-readable preview shown in the UI and confirmation dialog. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Plan)

    $nl = [Environment]::NewLine
    $lines = [System.Collections.Generic.List[string]]::new()
    $add = {
        param([string]$Label, $Value)
        $text = [string]$Value
        if ([string]::IsNullOrWhiteSpace($text)) { $text = '(not set)' }
        $lines.Add(('  {0,-15}: {1}' -f $Label, $text))
    }

    $lines.Add('VALIDATION')
    $errCount = @($Plan.Errors).Count
    $warnCount = @($Plan.Warnings).Count
    if ($errCount -eq 0) {
        $lines.Add('  No blocking issues found.')
    } else {
        $lines.Add(('  Blocking issues ({0}):' -f $errCount))
        foreach ($e in @($Plan.Errors)) { $lines.Add(('  - {0}' -f [string]$e)) }
    }
    if ($warnCount -gt 0) {
        $lines.Add(('  Warnings ({0}):' -f $warnCount))
        foreach ($w in @($Plan.Warnings)) { $lines.Add(('  - {0}' -f [string]$w)) }
    }
    $lines.Add('')

    $modeText = if ($Plan.DryRun) { 'DRY RUN - nothing will be changed' } else { 'LIVE - a real account will be created' }
    $lines.Add(('STEPS  ({0})' -f $modeText))
    $stepList = @($Plan.Steps)
    if ($stepList.Count -eq 0) {
        $lines.Add('  (No executable steps yet - resolve the blocking issues first.)')
    } else {
        for ($i = 0; $i -lt $stepList.Count; $i++) {
            $lines.Add(('  {0}. {1}' -f ($i + 1), [string]$stepList[$i]))
        }
    }
    $lines.Add('')

    $lines.Add('IDENTITY')
    $id = $Plan.Identity
    & $add 'Display name' $id.DisplayName
    & $add 'UPN' $(if ($id.Upn) { [string]$id.Upn } else { '(not available yet)' })
    & $add 'Mail nickname' $(if ($id.MailNickname) { [string]$id.MailNickname } else { '(not available yet)' })
    if ($id.Upn) {
        $fmt = [string]$id.FormatLabel
        if ([string]::IsNullOrWhiteSpace($fmt)) { $fmt = [string]$id.FormatId }
        $statusText = ('Available | format: {0} | checked {1} candidate(s)' -f $fmt, [int]$id.Attempts)
        if ([int]$id.CollidedCount -gt 0) { $statusText += (', skipped {0} taken/reserved' -f [int]$id.CollidedCount) }
        & $add 'Username status' $statusText
    } else {
        & $add 'Domain' $id.Domain
    }
    $lines.Add('')

    $lines.Add('ORGANISATION AND MANAGER')
    & $add 'Department' $Plan.DepartmentName
    & $add 'Job title' $Plan.JobTitle
    & $add 'Location' $Plan.LocationName
    & $add 'Usage location' $Plan.UsageLabel
    & $add 'Office' $Plan.Office
    & $add 'Company' $Plan.Company
    & $add 'Address' $Plan.Address
    & $add 'Language' $Plan.Language
    if ($null -ne $Plan.Manager) {
        & $add 'Manager' ('{0} <{1}>' -f $Plan.Manager.DisplayName, $Plan.Manager.UserPrincipalName)
    } else {
        & $add 'Manager' '(none)'
    }
    $lifeInfo = $null
    try { $lifeInfo = $Plan.Lifecycle } catch { $lifeInfo = $null }
    if ($null -ne $lifeInfo -and $null -ne $lifeInfo.Attributes) {
        $la = $lifeInfo.Attributes
        $lifeBits = [System.Collections.Generic.List[string]]::new()
        try { if ($la.employeeId) { $lifeBits.Add(('employeeId={0}' -f [string]$la.employeeId)) } } catch { }
        try { if ($la.employeeType) { $lifeBits.Add(('employeeType={0}' -f [string]$la.employeeType)) } } catch { }
        try { if ($la.employeeHireDate) { $lifeBits.Add(('employeeHireDate={0}' -f [string]$la.employeeHireDate)) } } catch { }
        try { if ($la.employeeLeaveDateTime) { $lifeBits.Add(('employeeLeaveDateTime={0}' -f [string]$la.employeeLeaveDateTime)) } } catch { }
        try { if ($la.mobilePhone) { $lifeBits.Add(('mobilePhone={0}' -f [string]$la.mobilePhone)) } } catch { }
        try { if (@($la.otherMails).Count -gt 0) { $lifeBits.Add(('otherMails={0}' -f (@($la.otherMails) -join ', '))) } } catch { }
        try { if ($null -ne $la.showInAddressList) { $lifeBits.Add(('showInAddressList={0}' -f [string]$la.showInAddressList)) } } catch { }
        & $add 'Lifecycle' ($lifeBits -join '; ')
    }
    $lines.Add('')

    $lines.Add('ACCESS')
    $licList = @($Plan.Licenses)
    if ($licList.Count -eq 0) {
        $lines.Add('  Licenses: (none selected)')
    } else {
        $lines.Add(('  Licenses ({0}):' -f $licList.Count))
        foreach ($l in $licList) {
            $mark = if ($l.Available) { '[x]' } else { '[!]' }
            $lines.Add(('    {0} {1} ({2}) - {3}' -f $mark, [string]$l.DisplayName, [string]$l.SkuPartNumber, [string]$l.Detail))
        }
    }
    $grpList = @($Plan.Groups)
    if ($grpList.Count -eq 0) {
        $lines.Add('  Groups: (none selected)')
    } else {
        $lines.Add(('  Groups ({0}):' -f $grpList.Count))
        foreach ($g in $grpList) {
            $mark = if ($g.Available) { '[x]' } else { '[!]' }
            $lines.Add(('    {0} {1} - {2}' -f $mark, [string]$g.DisplayName, [string]$g.Detail))
        }
    }
    $tapInfo = $null
    try { $tapInfo = $Plan.TemporaryAccessPass } catch { $tapInfo = $null }
    if ($null -ne $tapInfo) {
        $tapText = 'Not requested'
        if ([bool]$tapInfo.Enabled) { $tapText = ('Yes - {0}' -f [string]$tapInfo.Detail) }
        elseif ([bool]$tapInfo.Requested) { $tapText = ('Requested but unavailable - {0}' -f [string]$tapInfo.Detail) }
        & $add 'Temp access pass' $tapText
    }
    $copyUpnText = ''
    try { $copyUpnText = [string]$Plan.CopyAccessFromUpn } catch { $copyUpnText = '' }
    if (-not [string]::IsNullOrWhiteSpace($copyUpnText)) { & $add 'Copy access from' $copyUpnText }
    $profileText = 'provisioning (read/write)'
    try { if ([string]$Plan.PermissionProfile -eq 'readonly') { $profileText = 'readonly (no write operations)' } } catch { }
    & $add 'Permission profile' $profileText
    $hiddenKeys = @()
    try { $hiddenKeys = @($Plan.HiddenLicenseKeys) } catch { $hiddenKeys = @() }
    if ($hiddenKeys.Count -gt 0) { & $add 'Hidden licenses' ('assigned through groups: {0}' -f ($hiddenKeys -join ', ')) }
    $isContractor = $false
    try { $isContractor = [bool]$Plan.Contractor } catch { $isContractor = $false }
    if ($isContractor) { & $add 'Contractor mode' 'On (excluded groups removed, contractor groups added)' }
    $blockedOps = @()
    try { $blockedOps = @($Plan.OperationReadiness | Where-Object { -not $_.Allowed }) } catch { $blockedOps = @() }
    if ($blockedOps.Count -gt 0) {
        $lines.Add(('  Blocked operations ({0}):' -f $blockedOps.Count))
        foreach ($op in $blockedOps) { $lines.Add(('    - {0}: {1}' -f [string]$op.Label, [string]$op.Reason)) }
    }
    $lines.Add('')

    $lines.Add('ACCOUNT AND MODE')
    & $add 'Account enabled' $(if ($Plan.AccountEnabled) { 'Yes' } else { 'No (created disabled)' })
    $useTapText = $false
    try { $useTapText = [bool]$Plan.Password.UseTemporaryAccessPass } catch { $useTapText = $false }
    if ($useTapText) {
        & $add 'Sign-in method' 'Temporary Access Pass (no password is created)'
    } else {
        & $add 'Password change' $(if ($Plan.Password.ForceChange) { 'Required at first sign-in' } else { 'Not required' })
        $pwdStyle = ''
        try { $pwdStyle = [string]$Plan.Password.Style } catch { $pwdStyle = '' }
        if ($Plan.Password.Custom) { & $add 'Temporary password' 'Custom (hidden, never logged)' }
        elseif ($pwdStyle -and $pwdStyle -ne 'memorable') { & $add 'Temporary password' ('Random, {0} characters (hidden, never logged)' -f $Plan.Password.GeneratedLength) }
        else { & $add 'Temporary password' ('Memorable, {0} characters (hidden, never logged)' -f $Plan.Password.GeneratedLength) }
    }
    $ticketText = ''
    try { $ticketText = [string]$Plan.TicketReference } catch { $ticketText = '' }
    if (-not [string]::IsNullOrWhiteSpace($ticketText)) { & $add 'Approval ticket' $ticketText }
    & $add 'Execution mode' $(if ($Plan.DryRun) { 'Dry run - no changes will be written' } else { 'LIVE - writes to the tenant after confirmation' })

    return ($lines -join $nl)
}

function Get-OnboardResultText {
    <# Formats a finished create result (from Invoke-OnboardCreate or Sync.LastResult) for dialogs and the preview card. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Result)
    $nl = [Environment]::NewLine
    $lines = [System.Collections.Generic.List[string]]::new()
    $outcome = [string]$Result.Outcome
    $isResumeResult = ([string]$Result.Mode -eq 'Resume')
    $headline = switch ($outcome) {
        'DryRun' { 'DRY RUN COMPLETE - no changes were made' }
        'Created' { $(if ($isResumeResult) { 'RESUME COMPLETE - all previously failed steps finished' } else { 'USER CREATED SUCCESSFULLY' }) }
        'CreatedWithWarnings' { $(if ($isResumeResult) { 'RESUME COMPLETE - one or more steps still failed' } else { 'USER CREATED - one or more follow-up steps failed' }) }
        default { 'ONBOARDING DID NOT COMPLETE' }
    }
    $lines.Add($headline)
    $lines.Add('')
    $lines.Add(('Run ID       : {0}' -f [string]$Result.RunId))
    $lines.Add(('Mode         : {0}' -f $(if ($Result.Mode) { [string]$Result.Mode } else { 'Unknown' })))
    $lines.Add(('Operator     : {0}' -f [string]$Result.OperatorAccount))
    if ($null -ne $Result.CreatedUser) {
        $lines.Add(('User         : {0} <{1}>' -f [string]$Result.CreatedUser.DisplayName, [string]$Result.CreatedUser.UserPrincipalName))
        $lines.Add(('Object ID    : {0}' -f [string]$Result.CreatedUser.Id))
    } else {
        $u = $Result.Request
        if ($null -ne $u) { $lines.Add(('Requested    : {0} <{1}> (not created)' -f [string]$u.DisplayName, [string]$u.UserPrincipalName)) }
    }
    if ($Result.SummaryPath) { $lines.Add(('Summary      : {0}' -f [string]$Result.SummaryPath)) }
    if ($Result.LogFile) { $lines.Add(('Activity log : {0}' -f [string]$Result.LogFile)) }
    $tapValue = ''
    try {
        if ($Result.TemporaryAccessPass -and $Result.TemporaryAccessPass.Value) { $tapValue = [string]$Result.TemporaryAccessPass.Value }
    } catch { $tapValue = '' }
    if ($tapValue) {
        $lines.Add(('Temp pass    : {0} (shown once - copy it now; never logged or saved)' -f $tapValue))
    }
    $resultTicket = ''
    try { if ($Result.Request -and $Result.Request.TicketReference) { $resultTicket = [string]$Result.Request.TicketReference } } catch { $resultTicket = '' }
    if ($resultTicket) { $lines.Add(('Ticket       : {0}' -f $resultTicket)) }
    $lines.Add('')
    $lines.Add('Steps:')
    foreach ($step in @($Result.Steps)) {
        if ($null -eq $step) { continue }
        $tag = switch ([string]$step.Status) {
            'Success' { '[OK]     ' }
            'DryRun' { '[DRYRUN] ' }
            'Failed' { '[FAILED] ' }
            default { '[?]      ' }
        }
        $dur = ''
        if ($null -ne $step.DurationMs -and [int]$step.DurationMs -gt 0) { $dur = (' ({0} ms)' -f [int]$step.DurationMs) }
        $label = ''
        try { if ($step.Label) { $label = [string]$step.Label } } catch { $label = '' }
        $titleText = [string]$step.Title
        if ($label) { $titleText = ('{0}: {1}' -f $label, $titleText) }
        $lines.Add(('  {0} {1} - {2}{3}' -f $tag, $titleText, [string]$step.Message, $dur))
        if ([string]$step.Status -eq 'Failed') {
            $code = ''; $remediation = ''
            try { if ($step.ErrorCode) { $code = [string]$step.ErrorCode } } catch { }
            try { if ($step.Remediation) { $remediation = [string]$step.Remediation } } catch { }
            if ($code) { $lines.Add(('      Graph error code : {0}' -f $code)) }
            if ($remediation) { $lines.Add(('      Remediation      : {0}' -f $remediation)) }
        }
    }
    if (@($Result.Errors).Count -gt 0) {
        $lines.Add('')
        $lines.Add('Errors:')
        foreach ($e in @($Result.Errors)) { $lines.Add(('  - {0}' -f [string]$e)) }
    }
    return ($lines -join $nl)
}

# ---------------------------------------------------------------------------------------------------
# WORKER FUNCTIONS (executed in the background runspace unless noted)
# ---------------------------------------------------------------------------------------------------

function Write-OnboardLog {
    <#
        Writes an audit entry to the session log file (if configured) and to the UI log queue.
        Safe to call from the UI thread and from the worker runspace. Never pass secrets in -Message or -Data.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet('INFO', 'OK', 'WARN', 'ERROR', 'ACTION', 'PERM', 'DRYRUN', 'STEP', 'PLAN')]
        [Parameter(Position = 0)]
        [string]$Level = 'INFO',

        [Parameter(Position = 1)]
        [string]$Category = 'General',

        [Parameter(Mandatory, Position = 2)]
        [string]$Message,

        [object]$Data
    )

    $syncRef = $null
    if (Get-Variable -Name Sync -Scope Script -ErrorAction SilentlyContinue) { $syncRef = $script:Sync }

    $now = Get-Date
    $line = '{0} [{1}] [{2}] {3}' -f $now.ToString('yyyy-MM-dd HH:mm:ss.fff'), $Level.PadRight(6), $Category, $Message
    if ($null -ne $Data) {
        try { $line += ' :: ' + ($Data | ConvertTo-Json -Depth 6 -Compress) } catch { }
    }

    $logPath = $null
    if ($syncRef -and $syncRef.LogFile) { $logPath = [string]$syncRef.LogFile }
    if ($logPath) {
        $written = $false
        for ($attempt = 1; $attempt -le 4; $attempt++) {
            try {
                $logParent = ''
                try { $logParent = [System.IO.Path]::GetDirectoryName($logPath) } catch { $logParent = '' }
                if ($logParent -and -not (Test-Path -LiteralPath $logParent)) {
                    $null = New-Item -ItemType Directory -Path $logParent -Force -ErrorAction Stop
                }
                Add-Content -LiteralPath $logPath -Value $line -Encoding UTF8 -ErrorAction Stop
                $written = $true
                break
            } catch {
                if ($attempt -lt 4) { Start-Sleep -Milliseconds 35 }
            }
        }
        if (-not $written -and $syncRef -and $syncRef.LogQueue) {
            try {
                $syncRef.LogQueue.Enqueue(@{
                        Timestamp = $now.ToString('o')
                        Level     = 'ERROR'
                        Category  = 'Log'
                        Message   = ('Could not write to log file "{0}".' -f $logPath)
                        Data      = $null
                    })
            } catch { }
        }
    }

    if ($syncRef -and $syncRef.LogQueue) {
        try {
            $syncRef.LogQueue.Enqueue(@{
                    Timestamp = $now.ToString('o')
                    Level     = $Level
                    Category  = $Category
                    Message   = $Message
                    Data      = $Data
                })
        } catch { }
    }
}

function Write-OnboardLogHeader {
    <# Writes the standard session log header to the specified log file. #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$LogFile,
        [string]$Note,
        [string]$GraphModuleVersion
    )

    $windowsUser = ''
    try { $windowsUser = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { $windowsUser = $env:USERNAME }
    $apartment = ''
    try { $apartment = [string][System.Threading.Thread]::CurrentThread.GetApartmentState() } catch { $apartment = 'unknown' }
    $graphText = if ($GraphModuleVersion) { $GraphModuleVersion } else { 'NOT INSTALLED' }
    $scopes = @($script:RequiredGraphScopes)

    $header = [System.Collections.Generic.List[string]]::new()
    $header.Add(('=' * 110))
    $header.Add((' Microsoft 365 User Onboarding Tool v{0}' -f $script:ToolVersion))
    $header.Add((' Session log opened : {0}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')))
    $header.Add((' Workstation       : {0}  |  Windows user: {1}' -f $env:COMPUTERNAME, $windowsUser))
    $header.Add((' PowerShell        : {0} ({1})  |  UI apartment: {2}' -f $PSVersionTable.PSVersion, $PSVersionTable.PSEdition, $apartment))
    $header.Add((' Microsoft.Graph.Authentication : {0}' -f $graphText))
    $header.Add((' Graph delegated scopes required : {0}' -f ($scopes -join ', ')))
    $header.Add(' Entra ID roles      : User Administrator (users and managers), License Administrator (licenses), Groups Administrator (group membership)')
    $header.Add(' Secrets             : Temporary passwords are never written to this log, JSON summaries, settings or config.')
    $header.Add((' Log file : {0}' -f $LogFile))
    if (-not [string]::IsNullOrWhiteSpace($Note)) { $header.Add((' Note     : {0}' -f $Note)) }
    $header.Add(('=' * 110))
    $headerParent = ''
    try { $headerParent = [System.IO.Path]::GetDirectoryName($LogFile) } catch { $headerParent = '' }
    if ($headerParent -and -not (Test-Path -LiteralPath $headerParent)) {
        $null = New-Item -ItemType Directory -Path $headerParent -Force -ErrorAction Stop
    }
    Add-Content -LiteralPath $LogFile -Value @($header) -Encoding UTF8 -ErrorAction Stop
}

function Switch-OnboardRunLog {
    <#
        Switches the active log to a fresh per-run artifact for the target user:
        <LogDirectory>\<yyyy>\<MMMM>\<username>_onboarding_<culture short-date digits>_<HHmm>.log
        Creates the year/month-name folder, writes a fresh log header with an optional run note,
        updates Sync.LogFile and returns the artifact base path (without extension) shared by
        the run log and its JSON summary.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Sync,
        [string]$UserName = '',
        [string]$Note = '',
        [datetime]$At = (Get-Date),
        [System.Globalization.CultureInfo]$Culture = $null
    )
    $dir = ''
    try { $dir = [string]$Sync.LogDirectory } catch { $dir = '' }
    if ([string]::IsNullOrWhiteSpace($dir)) {
        if (Get-Variable -Name LogDirectory -Scope Script -ErrorAction SilentlyContinue) { $dir = [string]$script:LogDirectory }
    }
    if ([string]::IsNullOrWhiteSpace($dir)) { throw 'The log directory is not configured.' }
    $basePath = Get-OnboardRunArtifactBasePath -Directory $dir -UserName $UserName -At $At -Culture $Culture
    $folder = [System.IO.Path]::GetDirectoryName($basePath)
    if ($folder -and -not (Test-Path -LiteralPath $folder)) {
        $null = New-Item -ItemType Directory -Path $folder -Force -ErrorAction Stop
    }
    $logPath = $basePath + '.log'
    $graphText = ''
    if (Get-Variable -Name GraphModuleVersionText -Scope Script -ErrorAction SilentlyContinue) { $graphText = [string]$script:GraphModuleVersionText }
    Write-OnboardLogHeader -LogFile $logPath -Note $Note -GraphModuleVersion $graphText
    $Sync.LogFile = $logPath
    return $basePath
}

function Initialize-OnboardWorker {
    <# Initialises script-scoped worker settings and writes the session log header. #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Sync,
        [Parameter(Mandatory)][string]$LogFile,
        [Parameter(Mandatory)][string]$LogDirectory,
        [Parameter(Mandatory)][string]$ToolVersion,
        [string]$GraphModuleVersion,
        [string]$RequiredGraphScopesCsv
    )

    $script:Sync = $Sync
    $script:LogDirectory = $LogDirectory
    $script:ToolVersion = $ToolVersion
    $script:GraphModuleVersionText = if ($GraphModuleVersion) { $GraphModuleVersion } else { 'NOT INSTALLED' }
    $script:RequiredGraphScopes = @($RequiredGraphScopesCsv -split ',' | Where-Object { $_ })
    $script:MaxUsernameCandidateCount = 80
    $script:MinPasswordLength = 8
    $script:MaxPasswordLength = 256
    $Sync.LogFile = $LogFile
    $Sync.Tenant = @{
        Loaded           = $false
        Domains          = @()
        DomainError      = $null
        Skus             = @()
        SkuError         = $null
        Groups           = @()
        GroupError       = $null
        OrganizationName = ''
        TenantDomain     = ''
        DefaultDomain    = ''
        GroupAssignedSkuPartNumbers = @()
    }

    if (-not (Test-Path -LiteralPath $LogDirectory)) {
        $null = New-Item -ItemType Directory -Path $LogDirectory -Force -ErrorAction Stop
    }

    Write-OnboardLogHeader -LogFile $LogFile -GraphModuleVersion $GraphModuleVersion
}

function Resolve-OnboardGraphUri {
    <#
        Normalises a Microsoft Graph request path or URL so it always includes the API version
        segment (/v1.0 or /beta). Microsoft.Graph.Authentication 2.4x requires an absolute request
        URI including the version; passing a bare path such as '/me' fails with "Invalid version".
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Uri)
    $text = ([string]$Uri).Trim()
    if ([string]::IsNullOrWhiteSpace($text)) { throw 'A Microsoft Graph request URI is required.' }
    $base = 'https://graph.microsoft.com'
    if ($text -match '^https?://') {
        try {
            $parsed = [uri]$text
            $path = $parsed.AbsolutePath
            if ($path -match '(?i)^/(v1\.0|beta)(/|$)') { return $text }
            $prefix = '{0}://{1}' -f $parsed.Scheme, $parsed.Authority
            if ([string]::IsNullOrEmpty($path) -or $path -eq '/') { return ($prefix + '/v1.0' + $parsed.Query) }
            return ($prefix + '/v1.0' + $path + $parsed.Query)
        } catch {
            return $text
        }
    }
    if ($text -match '(?i)^/?(v1\.0|beta)(/|$)') {
        if ($text.StartsWith('/')) { return ($base + $text) }
        return ($base + '/' + $text)
    }
    if ($text.StartsWith('/')) { return ($base + '/v1.0' + $text) }
    return ($base + '/v1.0/' + $text.TrimStart('/'))
}

function Wait-OnboardGraphRetry {
    <# Waits before a Microsoft Graph retry. Kept as a separate function so tests can observe delays without sleeping. #>
    [CmdletBinding()]
    param([int]$Milliseconds = 0)
    if ($Milliseconds -gt 0) { Start-Sleep -Milliseconds $Milliseconds }
}

function Get-OnboardGraphRetryAdvice {
    <#
        Inspects a failed Microsoft Graph call and reports whether it is transient (HTTP 408/425/429/5xx
        or a throttling/transient Graph error code), the HTTP status and any server-requested
        Retry-After delay in milliseconds.
    #>
    [CmdletBinding()]
    param($ErrorRecord)
    $advice = @{ Retryable = $false; HttpStatus = 0; RetryAfterMs = -1; Code = '' }
    if ($null -eq $ErrorRecord) { return $advice }
    $info = Get-OnboardGraphErrorInfo -ErrorRecord $ErrorRecord
    $advice.Code = [string]$info.Code

    $status = 0
    $httpRaw = [string]$info.HttpStatus
    if ($httpRaw -match '(\d{3})') { $status = [int]$Matches[1] }

    $resp = $null
    try { $resp = $ErrorRecord.Exception.Response } catch { $resp = $null }
    if ($null -ne $resp) {
        try { if ($null -ne $resp.StatusCode) { $status = [int]$resp.StatusCode } } catch { }
        # System.Net.Http.Headers.HttpResponseHeaders.RetryAfter
        try {
            $ra = $resp.Headers.RetryAfter
            if ($null -ne $ra) {
                if ($null -ne $ra.Delta) {
                    $ms = [int][Math]::Ceiling($ra.Delta.TotalMilliseconds)
                    if ($ms -ge 0) { $advice.RetryAfterMs = $ms }
                } elseif ($null -ne $ra.Date) {
                    $ms = [int][Math]::Ceiling(($ra.Date - [DateTimeOffset]::UtcNow).TotalMilliseconds)
                    if ($ms -lt 0) { $ms = 0 }
                    $advice.RetryAfterMs = $ms
                }
            }
        } catch { }
        if ($advice.RetryAfterMs -lt 0) {
            try {
                $rawHeader = $null
                $headers = $resp.Headers
                if ($headers -is [System.Collections.IDictionary]) {
                    foreach ($hk in @($headers.Keys)) { if ([string]$hk -ieq 'Retry-After') { $rawHeader = [string]$headers[$hk] } }
                } elseif ($null -ne $headers) {
                    $vals = $headers.GetValues('Retry-After')
                    foreach ($v in @($vals)) { $rawHeader = [string]$v; break }
                }
                if ($rawHeader) {
                    $seconds = 0.0
                    if ([double]::TryParse($rawHeader, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$seconds)) {
                        $advice.RetryAfterMs = [int][Math]::Ceiling([Math]::Max(0.0, $seconds) * 1000.0)
                    } else {
                        $when = [DateTimeOffset]::MinValue
                        if ([DateTimeOffset]::TryParse($rawHeader, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::AssumeUniversal, [ref]$when)) {
                            $ms = [int][Math]::Ceiling(($when - [DateTimeOffset]::UtcNow).TotalMilliseconds)
                            if ($ms -lt 0) { $ms = 0 }
                            $advice.RetryAfterMs = $ms
                        }
                    }
                }
            } catch { }
        }
    }

    # Exception Data (used by tests and by some HTTP stacks) can carry the status and Retry-After directly.
    try {
        $ex = $ErrorRecord.Exception
        if ($null -ne $ex -and $null -ne $ex.Data) {
            foreach ($dk in @($ex.Data.Keys)) {
                $keyText = [string]$dk
                if ($keyText -ieq 'HttpStatus' -or $keyText -ieq 'StatusCode') {
                    $parsedStatus = 0
                    if ([int]::TryParse([string]$ex.Data[$dk], [ref]$parsedStatus)) { $status = $parsedStatus }
                } elseif ($keyText -ieq 'RetryAfterSeconds' -or $keyText -ieq 'RetryAfter' -or $keyText -ieq 'RetryAfterMs') {
                    $raw = [string]$ex.Data[$dk]
                    $seconds = 0.0
                    if ([double]::TryParse($raw, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$seconds)) {
                        $ms = [int][Math]::Ceiling([Math]::Max(0.0, $seconds) * 1000.0)
                        if ($keyText -ieq 'RetryAfterMs') { $ms = [int][Math]::Max(0.0, $seconds) }
                        $advice.RetryAfterMs = $ms
                    } else {
                        $when = [DateTimeOffset]::MinValue
                        if ([DateTimeOffset]::TryParse($raw, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::AssumeUniversal, [ref]$when)) {
                            $ms = [int][Math]::Ceiling(($when - [DateTimeOffset]::UtcNow).TotalMilliseconds)
                            if ($ms -lt 0) { $ms = 0 }
                            $advice.RetryAfterMs = $ms
                        }
                    }
                }
            }
        }
    } catch { }

    # Response bodies sometimes carry retryAfterSeconds alongside the Graph error payload.
    if ($advice.RetryAfterMs -lt 0) {
        try {
            $details = ''
            if ($ErrorRecord.ErrorDetails -and $ErrorRecord.ErrorDetails.Message) { $details = [string]$ErrorRecord.ErrorDetails.Message }
            if ($details -match '"retryAfter(?:Seconds)?"\s*:\s*"?([0-9]+(?:\.[0-9]+)?)"?') {
                $advice.RetryAfterMs = [int][Math]::Ceiling([double]$Matches[1] * 1000.0)
            }
        } catch { }
    }

    # Fall back to status hints found in the exception messages (for example "429 (Too Many Requests)").
    if ($status -eq 0) {
        try {
            $messages = @()
            if ($ErrorRecord.Exception) {
                if ($ErrorRecord.Exception.Message) { $messages += [string]$ErrorRecord.Exception.Message }
                if ($ErrorRecord.Exception.InnerException -and $ErrorRecord.Exception.InnerException.Message) { $messages += [string]$ErrorRecord.Exception.InnerException.Message }
            }
            $all = $messages -join ' '
            if ($all -match '(?i)\b(?:status(?:\s+code)?|HTTP)\D{0,8}(408|425|429|500|502|503|504)\b') { $status = [int]$Matches[1] }
            elseif ($all -match '(?i)\b(408|425|429|500|502|503|504)\s*\((?:Too Many Requests|Request Timeout|Too Early|Internal Server Error|Bad Gateway|Service Unavailable|Gateway Timeout)\)') { $status = [int]$Matches[1] }
        } catch { }
    }

    $advice.HttpStatus = $status
    $retryableStatuses = @(408, 425, 429, 500, 502, 503, 504)
    $retryableCodes = @('TooManyRequests', 'Throttled', 'ServiceUnavailable', 'InternalServerError', 'BadGateway', 'GatewayTimeout', 'RequestTimeout', 'Timeout', 'ActivityLimitReached')
    if ($retryableStatuses -contains $status) { $advice.Retryable = $true }
    elseif ($retryableCodes -contains $advice.Code) { $advice.Retryable = $true }
    return $advice
}

function Invoke-OnboardGraphRequest {
    <#
        Single entry point for every Microsoft Graph request made by the tool. Normalises the request
        URI to an absolute versioned Graph URL (for example '/me' becomes
        'https://graph.microsoft.com/v1.0/me') and retries transient failures (HTTP 429/5xx and
        throttling errors) with exponential backoff, honouring Retry-After when the service sends it.
        Retry settings come from options.retry (maxAttempts, baseDelayMs, maxDelayMs).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Method,
        [Parameter(Mandatory)][string]$Uri,
        [string]$Body,
        [string]$ContentType,
        [hashtable]$Headers,
        [string]$OutputType,
        [switch]$SkipHttpErrorCheck
    )

    $normalizedUri = Resolve-OnboardGraphUri -Uri $Uri

    $maxAttempts = 4
    $baseDelayMs = 500
    $maxDelayMs = 30000
    try {
        $cfg = $null
        if ($script:Sync -and $script:Sync.Config) { $cfg = $script:Sync.Config }
        if ($null -ne $cfg -and $cfg.options -and $cfg.options.retry) {
            $r = $cfg.options.retry
            if ($null -ne $r['maxAttempts']) { $maxAttempts = [int]$r['maxAttempts'] }
            if ($null -ne $r['baseDelayMs']) { $baseDelayMs = [int]$r['baseDelayMs'] }
            if ($null -ne $r['maxDelayMs']) { $maxDelayMs = [int]$r['maxDelayMs'] }
        }
    } catch { }
    if ($maxAttempts -lt 1) { $maxAttempts = 1 }
    if ($maxAttempts -gt 10) { $maxAttempts = 10 }
    if ($baseDelayMs -lt 0) { $baseDelayMs = 0 }
    if ($maxDelayMs -lt $baseDelayMs) { $maxDelayMs = $baseDelayMs }

    $call = @{ Method = $Method; Uri = $normalizedUri; ErrorAction = 'Stop' }
    if ($PSBoundParameters.ContainsKey('Body')) { $call['Body'] = $Body }
    if ($PSBoundParameters.ContainsKey('ContentType')) { $call['ContentType'] = $ContentType }
    if ($PSBoundParameters.ContainsKey('Headers')) { $call['Headers'] = $Headers }
    if ($PSBoundParameters.ContainsKey('OutputType')) { $call['OutputType'] = $OutputType }
    if ($SkipHttpErrorCheck) { $call['SkipHttpErrorCheck'] = $true }

    for ($attempt = 1; ; $attempt++) {
        try {
            return (Invoke-MgGraphRequest @call)
        } catch {
            $errRecord = $_
            $advice = Get-OnboardGraphRetryAdvice -ErrorRecord $errRecord
            if (-not $advice.Retryable -or $attempt -ge $maxAttempts) {
                $PSCmdlet.ThrowTerminatingError($errRecord)
            }
            $delayMs = 0
            if ($advice.RetryAfterMs -ge 0) {
                $delayMs = [int]$advice.RetryAfterMs
                if ($delayMs -gt 300000) { $delayMs = 300000 }
            } else {
                $delayMs = [int]($baseDelayMs * [Math]::Pow(2, $attempt - 1))
                if ($delayMs -gt $maxDelayMs) { $delayMs = $maxDelayMs }
            }
            Write-OnboardLog 'WARN' 'Graph' ('Transient Microsoft Graph failure on {0} {1} (HTTP {2}); retrying in {3} ms (attempt {4} of {5}).' -f $Method, $normalizedUri, $advice.HttpStatus, $delayMs, ($attempt + 1), $maxAttempts)
            Wait-OnboardGraphRetry -Milliseconds $delayMs
        }
    }
}

function Get-OnboardGraphCollection {
    <# Returns all items from a Microsoft Graph collection, following @odata.nextLink paging. #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Uri,
        [int]$MaxPages = 100
    )

    $items = [System.Collections.Generic.List[object]]::new()
    $next = $Uri
    $guard = 0
    while ($next -and $guard -lt $MaxPages) {
        $guard++
        $resp = Invoke-OnboardGraphRequest -Method GET -Uri $next -OutputType PSObject -ErrorAction Stop
        if ($null -eq $resp) { break }
        $values = $null
        try { $values = $resp.value } catch { $values = $null }
        if ($null -ne $values) {
            foreach ($v in @($values)) { $items.Add($v) }
        }
        $next = $null
        try { $next = $resp.'@odata.nextLink' } catch { $next = $null }
    }
    return @($items)
}

function Resolve-OnboardTenantGroup {
    <#
        Resolves one configured group against Microsoft Graph. A configured object id is preferred;
        otherwise the displayName is matched case-insensitively and must be unique.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Group,
        [ValidateSet('ConfiguredId', 'DisplayName')][string]$Mode = 'DisplayName'
    )

    $select = 'id,displayName,groupTypes,membershipRule,onPremisesSyncEnabled,isAssignableToRole,securityEnabled,mailEnabled'
    $result = [pscustomobject]@{
        Key                 = [string]$Group.key
        Id                  = ''
        DisplayName         = ''
        ConfiguredName      = [string]$Group.displayName
        Found               = $false
        Error               = $null
        IsDynamic           = $false
        IsSynced            = $false
        IsRoleAssignable    = $false
        NameMismatch        = $false
        MembershipRule      = $null
        SecurityEnabled     = $null
        MailEnabled         = $null
        AssignedSkuIds      = @()
        AssignedSkuPartNumbers = @()
    }

    try {
        $graphGroup = $null
        if ($Mode -eq 'ConfiguredId') {
            $uri = '/groups/{0}?$select={1}' -f [uri]::EscapeDataString([string]$Group.id), $select
            $graphGroup = Invoke-OnboardGraphRequest -Method GET -Uri $uri -OutputType PSObject -ErrorAction Stop
        } else {
            $safe = ([string]$Group.displayName).Replace("'", "''")
            $filter = "displayName eq '{0}'" -f $safe
            $uri = '/groups?$filter={0}&$select={1}&$top=5' -f [uri]::EscapeDataString($filter), $select
            $resp = Invoke-OnboardGraphRequest -Method GET -Uri $uri -OutputType PSObject -ErrorAction Stop
            $matchedGroups = @()
            foreach ($g in @($resp.value)) {
                if ($null -ne $g -and ([string]$g.displayName) -ieq [string]$Group.displayName) { $matchedGroups += $g }
            }
            if ($matchedGroups.Count -eq 0) {
                $result.Error = ("No group with display name '{0}' was found." -f [string]$Group.displayName)
                return $result
            }
            if ($matchedGroups.Count -gt 1) {
                $ids = @($matchedGroups | ForEach-Object { [string]$_.id }) -join ', '
                $result.Error = ("More than one group is named '{0}' ({1}). Set the group id in the configuration." -f [string]$Group.displayName, $ids)
                return $result
            }
            $graphGroup = $matchedGroups[0]
        }

        if ($null -eq $graphGroup -or [string]::IsNullOrWhiteSpace([string]$graphGroup.id)) {
            $result.Error = 'The group could not be resolved.'
            return $result
        }
        $result.Id = [string]$graphGroup.id
        $result.DisplayName = [string]$graphGroup.displayName
        $result.Found = $true
        $groupTypes = @()
        try { $groupTypes = @($graphGroup.groupTypes) } catch { $groupTypes = @() }
        $rule = ''
        try { if ($graphGroup.membershipRule) { $rule = [string]$graphGroup.membershipRule } } catch { $rule = '' }
        $result.MembershipRule = if ($rule) { $rule } else { $null }
        $result.IsDynamic = (($groupTypes -contains 'DynamicMembership') -or (-not [string]::IsNullOrWhiteSpace($rule)))
        $result.IsSynced = ($null -ne $graphGroup.onPremisesSyncEnabled -and [bool]$graphGroup.onPremisesSyncEnabled)
        try { $result.IsRoleAssignable = ($graphGroup.isAssignableToRole -eq $true) } catch { $result.IsRoleAssignable = $false }
        $result.SecurityEnabled = $graphGroup.securityEnabled
        $result.MailEnabled = $graphGroup.mailEnabled
        if ($Mode -eq 'ConfiguredId' -and ([string]$graphGroup.displayName) -ine [string]$Group.displayName) {
            $result.NameMismatch = $true
        }
        # Group-based licensing: assignedLicenses lists the SKUs granted to members of this group.
        # Read failures are ignored because group-assigned license hiding is optional.
        try {
            $assignedResp = Invoke-OnboardGraphRequest -Method GET -Uri ('/groups/{0}/assignedLicenses' -f [uri]::EscapeDataString([string]$result.Id)) -OutputType PSObject -ErrorAction Stop
            $skuIds = [System.Collections.Generic.List[string]]::new()
            foreach ($al in @($assignedResp.value)) {
                if ($null -eq $al) { continue }
                $sid = [string]$al.skuId
                if (-not [string]::IsNullOrWhiteSpace($sid) -and -not ($skuIds -contains $sid)) { $skuIds.Add($sid) }
            }
            $result.AssignedSkuIds = @($skuIds)
        } catch {
            $result.AssignedSkuIds = @()
        }
    } catch {
        $result.Error = Get-OnboardErrorText $_
    }
    return $result
}

function Get-OnboardPermissionSnapshot {
    <# Captures the operator's Microsoft Graph session, scopes, tenant details and directory roles. #>
    [CmdletBinding()]
    param([hashtable]$Sync)

    $perm = @{
        CapturedAt             = (Get-Date).ToString('o')
        RequiredGraphScopes    = @($script:RequiredGraphScopes)
        Graph                  = @{
            Account               = $null
            DisplayName           = $null
            UserId                = $null
            TenantId              = $null
            TenantName            = $null
            TenantDomain          = $null
            Scopes                = @()
            MissingRequiredScopes = @()
            AuthType              = $null
            AppName               = $null
            DirectoryRoles        = @()
            DirectRoles           = @()
            GroupBasedRoles       = @()
            PimActiveRoles        = @()
            PimEligibleRoles      = @()
            CustomRoles           = @()
            AdministrativeUnitAssignments = @()
            RoleAssignableGroups  = @()
            RoleDetectionNotes    = @()
        }
    }

    try {
        $ctx = Get-MgContext -ErrorAction Stop
        if ($ctx) {
            $perm.Graph.Account = [string]$ctx.Account
            $perm.Graph.TenantId = [string]$ctx.TenantId
            $perm.Graph.Scopes = @($ctx.Scopes)
            $perm.Graph.AuthType = [string]$ctx.AuthType
            $perm.Graph.AppName = [string]$ctx.AppName
            Write-OnboardLog 'PERM' 'Permissions' ('Microsoft Graph operator: {0} | tenant: {1} | auth: {2} | app: {3}' -f $ctx.Account, $ctx.TenantId, $ctx.AuthType, $ctx.AppName)
            Write-OnboardLog 'PERM' 'Permissions' ('Microsoft Graph delegated scopes granted: {0}' -f (@($ctx.Scopes) -join ', '))
            $missing = @($script:RequiredGraphScopes | Where-Object { @($ctx.Scopes) -notcontains $_ })
            $perm.Graph.MissingRequiredScopes = @($missing)
            if ($missing.Count -gt 0) {
                Write-OnboardLog 'WARN' 'Permissions' ('Required Graph scopes NOT granted in this session: {0}' -f ($missing -join ', '))
            } else {
                Write-OnboardLog 'INFO' 'Permissions' 'All required Microsoft Graph delegated scopes are present in the current session.'
            }

            try {
                $me = Invoke-OnboardGraphRequest -Method GET -Uri '/me?$select=id,displayName,userPrincipalName' -OutputType PSObject -ErrorAction Stop
                if ($me) {
                    $perm.Graph.UserId = [string]$me.id
                    $perm.Graph.DisplayName = [string]$me.displayName
                }
            } catch {
                Write-OnboardLog 'WARN' 'Permissions' ('Could not read /me: {0}' -f (Get-OnboardErrorText $_))
            }

            try {
                $orgResp = Invoke-OnboardGraphRequest -Method GET -Uri '/organization?$select=id,displayName,verifiedDomains' -OutputType PSObject -ErrorAction Stop
                $org = @($orgResp.value) | Select-Object -First 1
                if ($org) {
                    $perm.Graph.TenantName = [string]$org.displayName
                    $domains = @($org.verifiedDomains)
                    $initial = @($domains | Where-Object { $_.isInitial } | Select-Object -First 1)
                    if ($initial.Count -eq 0) { $initial = @($domains | Select-Object -First 1) }
                    if ($initial.Count -gt 0) { $perm.Graph.TenantDomain = [string]$initial[0].name }
                    Write-OnboardLog 'PERM' 'Permissions' ('Tenant: {0} ({1}) | initial domain: {2}' -f $perm.Graph.TenantName, $perm.Graph.TenantId, $perm.Graph.TenantDomain)
                }
            } catch {
                Write-OnboardLog 'WARN' 'Permissions' ('Could not read /organization: {0}' -f (Get-OnboardErrorText $_))
            }

            $roleNotes = [System.Collections.Generic.List[string]]::new()
            $roleDefs = @{}
            try {
                $defs = @(Get-OnboardGraphCollection -Uri '/roleManagement/directory/roleDefinitions?$select=id,displayName,isBuiltIn')
                foreach ($d in $defs) {
                    if ($null -eq $d -or [string]::IsNullOrWhiteSpace([string]$d.id)) { continue }
                    $roleDefs[[string]$d.id] = [pscustomobject]@{ Name = [string]$d.displayName; IsBuiltIn = [bool]$d.isBuiltIn }
                }
            } catch {
                $roleNotes.Add(('Could not read directory role definitions: {0}' -f (Get-OnboardErrorText $_)))
            }

            $transitiveRoleObjects = @()
            try {
                $transitiveRoleObjects = @(Get-OnboardGraphCollection -Uri '/me/transitiveMemberOf/microsoft.graph.directoryRole?$select=id,displayName,roleTemplateId')
                $roleNames = @($transitiveRoleObjects | ForEach-Object { [string]$_.displayName } | Where-Object { $_ } | Sort-Object -Unique)
                $perm.Graph.DirectoryRoles = @($roleNames)
            } catch {
                $roleNotes.Add(('Could not read directory roles held by the operator: {0}' -f (Get-OnboardErrorText $_)))
                Write-OnboardLog 'WARN' 'Permissions' ('Could not read directory roles held by the operator: {0}' -f (Get-OnboardErrorText $_))
            }

            try {
                $directRoleObjects = @(Get-OnboardGraphCollection -Uri '/me/memberOf/microsoft.graph.directoryRole?$select=id,displayName,roleTemplateId')
                $directNames = @($directRoleObjects | ForEach-Object { [string]$_.displayName } | Where-Object { $_ } | Sort-Object -Unique)
                $perm.Graph.DirectRoles = @($directNames)
                $perm.Graph.GroupBasedRoles = @($perm.Graph.DirectoryRoles | Where-Object { $directNames -notcontains $_ })
            } catch {
                $roleNotes.Add(('Could not read direct directory role assignments: {0}' -f (Get-OnboardErrorText $_)))
            }

            # Custom (non-built-in) directory roles among the roles held by the operator.
            $customRoles = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            foreach ($r in $transitiveRoleObjects) {
                if ($null -eq $r) { continue }
                $tid = [string]$r.roleTemplateId
                if ($roleDefs.ContainsKey($tid) -and -not $roleDefs[$tid].IsBuiltIn) { [void]$customRoles.Add([string]$r.displayName) }
            }
            $perm.Graph.CustomRoles = @($customRoles)

            try {
                $roleGroups = @(Get-OnboardGraphCollection -Uri '/me/transitiveMemberOf/microsoft.graph.group?$select=id,displayName,isAssignableToRole')
                $rag = @($roleGroups | Where-Object { $null -ne $_ -and $_.isAssignableToRole -eq $true -and -not [string]::IsNullOrWhiteSpace([string]$_.displayName) } | ForEach-Object { [string]$_.displayName } | Sort-Object -Unique)
                $perm.Graph.RoleAssignableGroups = @($rag)
            } catch {
                $roleNotes.Add(('Could not read role-assignable group memberships: {0}' -f (Get-OnboardErrorText $_)))
            }

            $operatorId = [string]$perm.Graph.UserId
            if (-not [string]::IsNullOrWhiteSpace($operatorId)) {
                $principalFilter = [uri]::EscapeDataString(("principalId eq '{0}'" -f $operatorId))
                $mapRoleName = {
                    param($DefinitionId)
                    $did = [string]$DefinitionId
                    if ($roleDefs.ContainsKey($did)) { return [string]$roleDefs[$did].Name }
                    return $did
                }

                # PIM-eligible roles (not active until activated in Privileged Identity Management).
                try {
                    $eligible = @(Get-OnboardGraphCollection -Uri ('/roleManagement/directory/roleEligibilityScheduleInstances?$filter={0}' -f $principalFilter))
                    $eligibleNames = @($eligible | Where-Object { $null -ne $_ } | ForEach-Object { & $mapRoleName $_.roleDefinitionId } | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | Sort-Object -Unique)
                    $perm.Graph.PimEligibleRoles = @($eligibleNames)
                } catch {
                    $roleNotes.Add(('PIM-eligible role schedules were not readable (read-only advisory; RoleEligibilitySchedule.Read.Directory or RoleManagement.Read.Directory may be needed): {0}' -f (Get-OnboardErrorText $_)))
                }

                # PIM active role assignment schedules.
                try {
                    $pimActive = @(Get-OnboardGraphCollection -Uri ('/roleManagement/directory/roleAssignmentScheduleInstances?$filter={0}' -f $principalFilter))
                    $pimNames = @($pimActive | Where-Object { $null -ne $_ } | ForEach-Object { & $mapRoleName $_.roleDefinitionId } | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | Sort-Object -Unique)
                    $perm.Graph.PimActiveRoles = @($pimNames)
                } catch {
                    $roleNotes.Add(('PIM active role schedules were not readable (read-only advisory; RoleManagement.Read.Directory may be needed): {0}' -f (Get-OnboardErrorText $_)))
                }

                # Role assignments scoped to an Administrative Unit rather than tenant-wide.
                try {
                    $assignments = @(Get-OnboardGraphCollection -Uri ('/roleManagement/directory/roleAssignments?$filter={0}' -f $principalFilter))
                    $auList = [System.Collections.Generic.List[object]]::new()
                    $seenAu = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                    foreach ($a in $assignments) {
                        if ($null -eq $a) { continue }
                        $scopeId = [string]$a.directoryScopeId
                        if ([string]::IsNullOrWhiteSpace($scopeId) -or $scopeId -eq '/') { continue }
                        if ($scopeId -notmatch '^/administrativeUnits/(.+)$') { continue }
                        $unitId = $Matches[1]
                        $unitName = $unitId
                        try {
                            $unit = Invoke-OnboardGraphRequest -Method GET -Uri ('/directory/administrativeUnits/{0}?$select=id,displayName' -f [uri]::EscapeDataString($unitId)) -OutputType PSObject -ErrorAction Stop
                            if ($unit -and $unit.displayName) { $unitName = [string]$unit.displayName }
                        } catch { }
                        $roleName = & $mapRoleName $a.roleDefinitionId
                        $dedupe = '{0}|{1}' -f $roleName, $scopeId
                        if ($seenAu.Add($dedupe)) {
                            $auList.Add([pscustomobject]@{ Role = $roleName; Scope = $unitName; ScopeId = $scopeId })
                        }
                    }
                    $perm.Graph.AdministrativeUnitAssignments = @($auList)
                } catch {
                    $roleNotes.Add(('Administrative Unit role assignments were not readable (read-only advisory; RoleManagement.Read.Directory may be needed): {0}' -f (Get-OnboardErrorText $_)))
                }
            } else {
                $roleNotes.Add('PIM and Administrative Unit role checks were skipped because the operator object id could not be read from /me.')
            }
            $perm.Graph.RoleDetectionNotes = @($roleNotes)

            if (@($perm.Graph.DirectoryRoles).Count -gt 0) {
                Write-OnboardLog 'PERM' 'Permissions' ('Entra ID directory roles held by operator: {0}' -f (@($perm.Graph.DirectoryRoles) -join ', '))
            } else {
                Write-OnboardLog 'PERM' 'Permissions' 'Entra ID directory roles held by operator: none reported (the role may still be held via PIM eligibility or the role list could not be read).'
            }
            if (@($perm.Graph.GroupBasedRoles).Count -gt 0) {
                Write-OnboardLog 'PERM' 'Permissions' ('Group-based directory roles detected via role-assignable groups: {0}' -f (@($perm.Graph.GroupBasedRoles) -join ', '))
            }
            if (@($perm.Graph.PimEligibleRoles).Count -gt 0) {
                Write-OnboardLog 'PERM' 'Permissions' ('PIM-eligible directory roles (activate to use): {0}' -f (@($perm.Graph.PimEligibleRoles) -join ', '))
            }
            if (@($perm.Graph.PimActiveRoles).Count -gt 0) {
                Write-OnboardLog 'PERM' 'Permissions' ('PIM active role assignments: {0}' -f (@($perm.Graph.PimActiveRoles) -join ', '))
            }
            if (@($perm.Graph.CustomRoles).Count -gt 0) {
                Write-OnboardLog 'PERM' 'Permissions' ('Custom directory role(s) detected: {0}' -f (@($perm.Graph.CustomRoles) -join ', '))
            }
            if (@($perm.Graph.AdministrativeUnitAssignments).Count -gt 0) {
                Write-OnboardLog 'PERM' 'Permissions' ('Administrative Unit scoped role assignments: {0}' -f ((@($perm.Graph.AdministrativeUnitAssignments) | ForEach-Object { '{0} @ {1}' -f [string]$_.Role, [string]$_.Scope }) -join '; '))
            }
            if (@($perm.Graph.RoleAssignableGroups).Count -gt 0) {
                Write-OnboardLog 'PERM' 'Permissions' ('Role-assignable groups the operator belongs to: {0}' -f (@($perm.Graph.RoleAssignableGroups) -join ', '))
            }
        }
    } catch {
        Write-OnboardLog 'WARN' 'Permissions' ('Could not capture Microsoft Graph permissions: {0}' -f (Get-OnboardErrorText $_))
    }
    return $perm
}

function Connect-OnboardGraph {
    <#
        Connects interactively to Microsoft Graph with the scopes computed from the configuration,
        captures operator permissions and loads the tenant inventory used by validation (domains,
        subscribed SKUs and configured groups). Read-only apart from the sign-in itself.
    #>
    [CmdletBinding()]
    param(
        [hashtable]$Sync,
        [string]$TenantId = ''
    )

    $Sync.LastError = $null
    $Sync.GraphConnected = $false
    $Sync.GraphAccount = $null
    $Sync.GraphTenantId = $null
    $Sync.GraphScopes = @()
    $Sync.GraphProfile = $null
    $Sync.Permissions = $null
    $Sync.Tenant = @{
        Loaded           = $false
        Domains          = @()
        DomainError      = $null
        Skus             = @()
        SkuError         = $null
        Groups           = @()
        GroupError       = $null
        OrganizationName = ''
        TenantDomain     = ''
        DefaultDomain    = ''
        GroupAssignedSkuPartNumbers = @()
    }
    $profile = 'provisioning'

    try {
        $Sync.Status = 'Connecting to Microsoft Graph - complete sign-in in the browser window...'
        Write-OnboardLog 'ACTION' 'Connect' 'Connecting to Microsoft Graph (interactive sign-in)...'

        $module = Get-Module -ListAvailable -Name 'Microsoft.Graph.Authentication' | Sort-Object Version -Descending | Select-Object -First 1
        if (-not $module) {
            throw 'Microsoft.Graph.Authentication is not installed. Run: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser'
        }
        if (-not (Get-Module -Name 'Microsoft.Graph.Authentication')) {
            Import-Module -Name 'Microsoft.Graph.Authentication' -ErrorAction Stop
        }

        $existing = $null
        try { $existing = Get-MgContext -ErrorAction SilentlyContinue } catch { $existing = $null }
        if ($existing) {
            try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch { }
        }

        # Always compute scopes from the configuration currently loaded in shared state so a
        # configuration reload that adds licenses or groups is honored on the next connection.
        # The permission profile selects read-only (no write scopes) or provisioning scopes.
        $profile = Get-OnboardPermissionProfile -Config $Sync.Config
        $requiredScopes = @(Get-OnboardRequiredScopes -Config $Sync.Config -Profile $profile)
        $script:RequiredGraphScopes = $requiredScopes
        $params = @{ Scopes = $requiredScopes; NoWelcome = $true }
        if (-not [string]::IsNullOrWhiteSpace($TenantId)) { $params.TenantId = $TenantId.Trim() }
        Write-OnboardLog 'ACTION' 'Connect' ('Permission profile: {0}. Requesting Microsoft Graph delegated scopes: {1}' -f $profile, ($requiredScopes -join ', '))
        Connect-MgGraph @params | Out-Null

        $ctx = Get-MgContext -ErrorAction Stop
        if (-not $ctx) { throw 'Connect-MgGraph did not return a context.' }

        $Sync.GraphConnected = $true
        $Sync.GraphAccount = [string]$ctx.Account
        $Sync.GraphTenantId = [string]$ctx.TenantId
        $Sync.GraphScopes = @($ctx.Scopes)
        $Sync.GraphProfile = $profile
        Write-OnboardLog 'OK' 'Connect' ('Connected to Microsoft Graph as {0} (tenant {1}, auth {2}, app {3}).' -f $ctx.Account, $ctx.TenantId, $ctx.AuthType, $ctx.AppName)

        $Sync.Permissions = Get-OnboardPermissionSnapshot -Sync $Sync

        $tenant = $Sync.Tenant
        $tenant.Loaded = $true
        if ($Sync.Permissions -and $Sync.Permissions.Graph) {
            $tenant.OrganizationName = [string]$Sync.Permissions.Graph.TenantName
            $tenant.TenantDomain = [string]$Sync.Permissions.Graph.TenantDomain
        }

        # ---- Verified domains --------------------------------------------------------------------
        try {
            $domains = @(Get-OnboardGraphCollection -Uri '/domains?$select=id,isDefault,isInitial,isVerified,authenticationType')
            $tenant.Domains = @($domains)
            $default = @($domains | Where-Object { $_.isDefault -eq $true } | Select-Object -First 1)
            if ($default.Count -gt 0) { $tenant.DefaultDomain = Get-OnboardDomainName -Domain $default[0] }
            Write-OnboardLog 'OK' 'Tenant' ('Verified domains loaded: {0}' -f ((@($domains | ForEach-Object { Get-OnboardDomainName -Domain $_ } | Where-Object { $_ })) -join ', '))
        } catch {
            $tenant.DomainError = Get-OnboardErrorText $_
            Write-OnboardLog 'ERROR' 'Tenant' ('Could not load verified domains: {0}' -f $tenant.DomainError)
        }

        # ---- Subscribed SKUs (license seats) -----------------------------------------------------
        try {
            $skusRaw = @(Get-OnboardGraphCollection -Uri '/subscribedSkus?$select=id,skuId,skuPartNumber,appliesTo,consumedUnits,capabilityStatus,prepaidUnits')
            $grouped = [ordered]@{}
            foreach ($s in $skusRaw) {
                if ($null -eq $s) { continue }
                $part = ([string]$s.skuPartNumber).ToUpperInvariant()
                if ([string]::IsNullOrWhiteSpace($part)) { continue }
                $enabledSeats = 0
                try {
                    if ($null -ne $s.prepaidUnits -and $null -ne $s.prepaidUnits.enabled) { $enabledSeats = [int]$s.prepaidUnits.enabled }
                    elseif ($null -ne $s.enabled) { $enabledSeats = [int]$s.enabled }
                } catch { $enabledSeats = 0 }
                if (-not $grouped.Contains($part)) {
                    $grouped[$part] = @{
                        SkuPartNumber    = $part
                        SkuId            = [string]$s.skuId
                        SkuIds           = [System.Collections.Generic.List[string]]::new()
                        EnabledSeats     = 0
                        Consumed         = 0
                        CapabilityStatus = [string]$s.capabilityStatus
                        AppliesTo        = [string]$s.appliesTo
                    }
                }
                $entry = $grouped[$part]
                if (-not [string]::IsNullOrWhiteSpace([string]$s.skuId) -and -not ($entry.SkuIds -contains [string]$s.skuId)) {
                    $entry.SkuIds.Add([string]$s.skuId)
                }
                if ([string]$s.capabilityStatus -ieq 'Enabled') {
                    $entry.EnabledSeats += $enabledSeats
                    $entry.Consumed += [int]$s.consumedUnits
                }
            }
            $skuList = [System.Collections.Generic.List[object]]::new()
            foreach ($key in $grouped.Keys) {
                $e = $grouped[$key]
                $skuList.Add([pscustomobject]@{
                        SkuPartNumber    = [string]$e.SkuPartNumber
                        SkuId            = [string]$e.SkuId
                        SkuIds           = @($e.SkuIds)
                        EnabledSeats     = [int]$e.EnabledSeats
                        Consumed         = [int]$e.Consumed
                        CapabilityStatus = [string]$e.CapabilityStatus
                        AppliesTo        = [string]$e.AppliesTo
                    })
            }
            $tenant.Skus = @($skuList)
            Write-OnboardLog 'OK' 'Tenant' ('License inventory loaded: {0} SKU part number(s).' -f $skuList.Count)
        } catch {
            $tenant.SkuError = Get-OnboardErrorText $_
            Write-OnboardLog 'ERROR' 'Tenant' ('Could not load subscribed SKUs: {0}' -f $tenant.SkuError)
        }

        # ---- Configured groups -------------------------------------------------------------------
        try {
            $groupResults = [System.Collections.Generic.List[object]]::new()
            $configuredGroups = @()
            if ($Sync.Config -and $Sync.Config.groups) { $configuredGroups = @($Sync.Config.groups) }
            foreach ($cg in $configuredGroups) {
                if ($null -eq $cg) { continue }
                $mode = 'DisplayName'
                if (-not [string]::IsNullOrWhiteSpace([string]$cg.id)) { $mode = 'ConfiguredId' }
                $resolved = Resolve-OnboardTenantGroup -Group $cg -Mode $mode
                $groupResults.Add($resolved)
                if ($resolved.Found) {
                    $extra = ''
                    if ($resolved.IsDynamic) { $extra = ' | dynamic membership' }
                    if ($resolved.IsSynced) { $extra += ' | synced from on-premises AD' }
                    if ($resolved.IsRoleAssignable) { $extra += ' | role-assignable' }
                    if ($resolved.NameMismatch) { $extra += (' | WARNING configured name "{0}" differs from tenant name "{1}"' -f [string]$cg.displayName, $resolved.DisplayName) }
                    Write-OnboardLog 'OK' 'Tenant' ('Group "{0}" resolved to {1} ({2}){3}.' -f [string]$cg.displayName, $resolved.DisplayName, $resolved.Id, $extra)
                } else {
                    Write-OnboardLog 'WARN' 'Tenant' ('Group "{0}" could not be resolved: {1}' -f [string]$cg.displayName, [string]$resolved.Error)
                }
            }
            # Map group-assigned license SKU ids to SKU part numbers so group-based licensing
            # can be detected when options.hideGroupAssignedLicenses is enabled.
            $groupSkuParts = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            $skuList = @($tenant.Skus)
            foreach ($gr in @($groupResults)) {
                if ($null -eq $gr -or -not $gr.Found) { continue }
                $parts = [System.Collections.Generic.List[string]]::new()
                foreach ($sid in @($gr.AssignedSkuIds)) {
                    foreach ($s in $skuList) {
                        if ($null -eq $s) { continue }
                        $ids = @($s.SkuIds)
                        if ($ids -contains [string]$sid) {
                            $part = [string]$s.SkuPartNumber
                            if (-not [string]::IsNullOrWhiteSpace($part) -and -not ($parts -contains $part)) { $parts.Add($part) }
                            [void]$groupSkuParts.Add($part)
                        }
                    }
                }
                $gr.AssignedSkuPartNumbers = @($parts)
            }
            $tenant.GroupAssignedSkuPartNumbers = @($groupSkuParts)
            if ($groupSkuParts.Count -gt 0) {
                Write-OnboardLog 'PERM' 'Tenant' ('Group-based licensing detected: {0}. These licenses can be hidden from direct assignment with options.hideGroupAssignedLicenses.' -f (@($groupSkuParts) -join ', '))
            }
            $tenant.Groups = @($groupResults)
            if ($configuredGroups.Count -gt 0) {
                Write-OnboardLog 'INFO' 'Tenant' ('Configured groups resolved: {0} of {1}.' -f @($groupResults | Where-Object { $_.Found }).Count, $configuredGroups.Count)
            }
        } catch {
            $tenant.GroupError = Get-OnboardErrorText $_
            Write-OnboardLog 'ERROR' 'Tenant' ('Could not resolve configured groups: {0}' -f $tenant.GroupError)
        }

        $Sync.Tenant = $tenant
        Write-OnboardLog 'OK' 'Connect' 'Tenant inventory is ready for validation.'
    } catch {
        $Sync.GraphConnected = $false
        $msg = Get-OnboardErrorText $_
        $Sync.LastError = $msg
        Write-OnboardLog 'ERROR' 'Connect' ('Microsoft Graph connection failed: {0}' -f $msg)
    } finally {
        $Sync.Status = 'Ready.'
    }
}

function Disconnect-OnboardGraph {
    <# Disconnects the Microsoft Graph session and clears tenant/permission data. The session creation counter is retained. #>
    [CmdletBinding()]
    param([hashtable]$Sync)

    try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch { }
    $Sync.GraphConnected = $false
    $Sync.GraphAccount = $null
    $Sync.GraphTenantId = $null
    $Sync.GraphScopes = @()
    $Sync.GraphProfile = $null
    $Sync.Permissions = $null
    $Sync.Tenant = @{
        Loaded = $false; Domains = @(); DomainError = $null; Skus = @(); SkuError = $null
        Groups = @(); GroupError = $null; OrganizationName = ''; TenantDomain = ''; DefaultDomain = ''
        GroupAssignedSkuPartNumbers = @()
    }
    $Sync.LastError = $null
    $Sync.Status = 'Ready.'
    Write-OnboardLog 'INFO' 'Connect' 'Disconnected from Microsoft Graph. Tenant inventory cleared.'
}

function Search-OnboardManagers {
    <#
        Worker entry point for manager search. Uses a contains() advanced query first and falls
        back to startswith() when advanced query capabilities are unavailable.
    #>
    [CmdletBinding()]
    param(
        [hashtable]$Sync,
        [string]$Query,
        [int]$Limit = 8
    )

    $text = ''
    if ($null -ne $Query) { $text = $Query.Trim() }
    if ($Limit -lt 1) { $Limit = 8 }
    if ($Limit -gt 25) { $Limit = 25 }
    $result = [pscustomobject]@{
        Query   = $text
        Results = @()
        Error   = $null
        Filter  = $null
    }
    if ([string]::IsNullOrWhiteSpace($text)) { return $result }
    if (-not $Sync -or -not $Sync.GraphConnected) {
        $result.Error = 'Connect to Microsoft Graph to search for managers.'
        return $result
    }
    if ($text.Length -lt 2) { return $result }

    $safe = $text.Replace("'", "''")
    $select = 'id,displayName,userPrincipalName,mail,jobTitle,department,accountEnabled,userType'
    $fields = @('displayName', 'userPrincipalName', 'mail')
    $containsParts = @($fields | ForEach-Object { "contains($_,'$safe')" })
    $startsWithParts = @($fields | ForEach-Object { "startswith($_,'$safe')" })

    $resp = $null
    $lastError = ''
    try {
        $filter = $containsParts -join ' or '
        $uri = '/users?$filter={0}&$select={1}&$top={2}&$count=true' -f [uri]::EscapeDataString($filter), $select, $Limit
        $resp = Invoke-OnboardGraphRequest -Method GET -Uri $uri -Headers @{ ConsistencyLevel = 'eventual' } -OutputType PSObject -ErrorAction Stop
        $result.Filter = 'contains'
    } catch {
        $lastError = Get-OnboardErrorText $_
        try {
            $filter = $startsWithParts -join ' or '
            $uri = '/users?$filter={0}&$select={1}&$top={2}' -f [uri]::EscapeDataString($filter), $select, $Limit
            $resp = Invoke-OnboardGraphRequest -Method GET -Uri $uri -OutputType PSObject -ErrorAction Stop
            $result.Filter = 'startswith'
            $lastError = ''
        } catch {
            $lastError = Get-OnboardErrorText $_
        }
    }

    if ($lastError) {
        $result.Error = $lastError
        Write-OnboardLog 'WARN' 'Search' ("Manager search for '{0}' failed: {1}" -f $text, $lastError)
        return $result
    }

    $items = [System.Collections.Generic.List[object]]::new()
    foreach ($u in @($resp.value)) {
        if ($null -eq $u) { continue }
        $dn = [string]$u.displayName
        $upn = [string]$u.userPrincipalName
        $mail = if ($u.mail) { [string]$u.mail } else { $null }
        $userType = if ($u.userType) { [string]$u.userType } else { 'Member' }
        $bits = @()
        if ($u.jobTitle) { $bits += [string]$u.jobTitle }
        if ($u.department) { $bits += [string]$u.department }
        if ($mail -and ($mail -ine $upn)) { $bits += $mail }
        if ($userType -ieq 'Guest') { $bits += 'guest account' }
        if ($null -ne $u.accountEnabled -and -not [bool]$u.accountEnabled) { $bits += 'sign-in blocked' }
        $headline = if ($dn -and $upn) { '{0} <{1}>' -f $dn, $upn } elseif ($upn) { $upn } else { $dn }
        $items.Add([pscustomobject]@{
                Id                = [string]$u.id
                DisplayName       = $dn
                UserPrincipalName = $upn
                Mail              = $mail
                JobTitle          = if ($u.jobTitle) { [string]$u.jobTitle } else { $null }
                Department        = if ($u.department) { [string]$u.department } else { $null }
                AccountEnabled    = if ($null -ne $u.accountEnabled) { [bool]$u.accountEnabled } else { $true }
                UserType          = $userType
                Headline          = $headline
                Summary           = ($bits -join ' | ')
            })
    }
    $result.Results = @($items)
    return $result
}

function Test-OnboardExactIdentity {
    <# Checks whether an exact UPN or mail nickname already exists in the tenant. Throws on Graph failure. #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Upn,
        [Parameter(Mandatory)][string]$MailNickname
    )

    $safeUpn = $Upn.Replace("'", "''")
    $safeNick = $MailNickname.Replace("'", "''")
    $filter = "userPrincipalName eq '{0}' or mailNickname eq '{1}'" -f $safeUpn, $safeNick
    $uri = '/users?$filter={0}&$select=id,userPrincipalName,displayName,mailNickname&$top=5' -f [uri]::EscapeDataString($filter)
    $resp = Invoke-OnboardGraphRequest -Method GET -Uri $uri -OutputType PSObject -ErrorAction Stop
    $conflicts = @()
    foreach ($u in @($resp.value)) {
        if ($null -eq $u) { continue }
        $conflicts += [pscustomobject]@{
            Id                = [string]$u.id
            UserPrincipalName = [string]$u.userPrincipalName
            MailNickname      = [string]$u.mailNickname
            DisplayName       = [string]$u.displayName
        }
    }
    return [pscustomobject]@{
        Available = ($conflicts.Count -eq 0)
        Conflicts = @($conflicts)
    }
}

function Test-OnboardUsername {
    <#
        Worker entry point for username availability. Generates candidates from the configured
        formats, skips reserved local parts, then checks UPN and mailNickname against Microsoft Graph
        until the first free candidate is found.
    #>
    [CmdletBinding()]
    param(
        [hashtable]$Sync,
        [Parameter(Mandatory)]$Config,
        [string]$FirstName,
        [string]$LastName,
        [string]$FormatId = '',
        [string]$Domain = '',
        [string]$RequestKey = ''
    )

    $result = [pscustomobject]@{
        Key           = $RequestKey
        Success       = $false
        LocalPart     = ''
        Upn           = ''
        MailNickname  = ''
        FormatId      = ''
        FormatLabel   = ''
        Attempts      = 0
        Collisions    = @()
        Error         = $null
        CheckedAt     = (Get-Date).ToString('o')
        FirstName     = (ConvertTo-OnboardText $FirstName)
        LastName      = (ConvertTo-OnboardText $LastName)
        Domain        = (ConvertTo-OnboardText $Domain).ToLowerInvariant()
    }
    if ($null -eq $Config) { $result.Error = 'Configuration is not loaded.'; return $result }
    if (-not $Sync -or -not $Sync.GraphConnected) {
        $result.Error = 'Connect to Microsoft Graph to check username availability.'
        return $result
    }
    $domainValue = $result.Domain
    if ([string]::IsNullOrWhiteSpace($domainValue)) { $domainValue = ([string]$Config.organization.defaultDomain).ToLowerInvariant() }
    $result.Domain = $domainValue
    if ([string]::IsNullOrWhiteSpace($domainValue)) { $result.Error = 'No domain is configured.'; return $result }

    $generated = Get-OnboardUsernameCandidates -Config $Config -FirstName $FirstName -LastName $LastName -FormatId $FormatId
    if ($generated.Error) { $result.Error = [string]$generated.Error; return $result }

    $reserved = @($Config.username.reserved | ForEach-Object { ([string]$_).ToLowerInvariant() })
    $collisions = [System.Collections.Generic.List[object]]::new()
    $attempts = 0
    foreach ($candidate in @($generated.Candidates)) {
        $attempts++
        $local = [string]$candidate.LocalPart
        $upn = '{0}@{1}' -f $local, $domainValue
        if ($reserved -contains $local.ToLowerInvariant()) {
            $collisions.Add([pscustomobject]@{ LocalPart = $local; Upn = $upn; Reason = 'Reserved by configuration' })
            continue
        }
        try {
            $check = Test-OnboardExactIdentity -Upn $upn -MailNickname $local
        } catch {
            $result.Error = ('Username check failed: {0}' -f (Get-OnboardErrorText $_))
            $result.Attempts = $attempts
            $result.Collisions = @($collisions)
            Write-OnboardLog 'ERROR' 'Username' $result.Error
            return $result
        }
        if ($check.Available) {
            $result.Success = $true
            $result.LocalPart = $local
            $result.Upn = $upn
            $result.MailNickname = $local
            $result.FormatId = [string]$candidate.FormatId
            $result.FormatLabel = [string]$candidate.FormatLabel
            $result.Attempts = $attempts
            $result.Collisions = @($collisions)
            $msg = 'Username available: {0} (format: {1}, checked {2} candidate(s)' -f $upn, [string]$candidate.FormatLabel, $attempts
            if ($collisions.Count -gt 0) { $msg += (', skipped {0} taken/reserved' -f $collisions.Count) }
            $msg += ').'
            Write-OnboardLog 'OK' 'Username' $msg
            return $result
        }
        $collisions.Add([pscustomobject]@{ LocalPart = $local; Upn = $upn; Reason = 'Already exists in the tenant' })
    }

    $result.Attempts = $attempts
    $result.Collisions = @($collisions)
    $result.Error = ('No available username was found after checking {0} candidate(s). Add formats or adjust the collision settings.' -f $attempts)
    Write-OnboardLog 'WARN' 'Username' $result.Error
    return $result
}

function New-OnboardStepResult {
    <# Creates a structured step result record for the execution summary. #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Key,
        [Parameter(Mandatory)][string]$Title,
        [Parameter(Mandatory)][ValidateSet('Success', 'Failed', 'DryRun')][string]$Status,
        [string]$Message = '',
        [int]$DurationMs = 0,
        [string]$Label = '',
        [string]$ErrorCode = '',
        [string]$Remediation = ''
    )
    return [pscustomobject]@{
        Key         = $Key
        Title       = $Title
        Status      = $Status
        Message     = $Message
        DurationMs  = $DurationMs
        Timestamp   = (Get-Date).ToString('o')
        Label       = $Label
        ErrorCode   = $ErrorCode
        Remediation = $Remediation
    }
}

function Get-OnboardSafeFileToken {
    <# Produces a safe file-name token from arbitrary text. #>
    [CmdletBinding()]
    param([string]$Text, [string]$Fallback = 'user')
    $token = ([string]$Text) -replace '[^A-Za-z0-9._-]', ''
    $token = $token.Trim('.', '-', '_')
    if ([string]::IsNullOrWhiteSpace($token)) { return $Fallback }
    if ($token.Length -gt 48) { $token = $token.Substring(0, 48) }
    return $token
}

function Get-OnboardFailureDetails {
    <# Normalises a caught Graph error into message, code, remediation and a single failure line. #>
    [CmdletBinding()]
    param($ErrorRecord)
    $info = Get-OnboardGraphErrorInfo -ErrorRecord $ErrorRecord
    $msg = [string]$info.Message
    $code = [string]$info.Code
    $rem = [string]$info.Remediation
    $text = $msg
    if ($code) { $text = '{0} (Graph error code: {1})' -f $msg, $code }
    if ($rem) { $text = '{0} Remediation: {1}' -f $text, $rem }
    return [pscustomobject]@{ Message = $msg; Code = $code; Remediation = $rem; FailureText = $text }
}

function Add-OnboardStepFailed {
    <# Records a failed step and appends its readable error to the run error list. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$State, [string]$Key, [string]$Title, [int]$DurationMs, $ErrorRecord, [string]$Prefix = '', [string]$Label = '')
    $fail = Get-OnboardFailureDetails -ErrorRecord $ErrorRecord
    if (-not $Label) { $Label = $Title + ' failed' }
    $State.Steps.Add((New-OnboardStepResult -Key $Key -Title $Title -Status 'Failed' -Message $fail.Message -DurationMs $DurationMs -Label $Label -ErrorCode $fail.Code -Remediation $fail.Remediation))
    $line = $fail.FailureText
    if ($Prefix) { $line = '{0}: {1}' -f $Prefix, $fail.FailureText }
    $State.Errors.Add($line)
    $State.FailedStepKeys.Add($Key) | Out-Null
    Write-OnboardLog 'ERROR' 'Onboarding' $line
    return $fail
}

function Test-OnboardStepRequested {
    <# Returns true when a step key should run: RunKeys empty/missing means run all, otherwise the key must be listed. #>
    [CmdletBinding()]
    param([hashtable]$State, [string]$Key)
    $run = $null
    if ($null -ne $State) { try { if ($State.ContainsKey('RunKeys')) { $run = $State['RunKeys'] } } catch { $run = $null } }
    if ($null -eq $run) { return $true }
    $list = @($run | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { [string]$_ })
    if ($list.Count -eq 0) { return $true }
    return ($list -contains $Key)
}

function Invoke-OnboardManagerStep {
    <# Assigns the manager to the created user. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$State)
    $mgr = $State.Manager
    if ($null -eq $mgr) { return }
    $managerId = ''
    try { $managerId = [string]$mgr.Id } catch { $managerId = '' }
    if ([string]::IsNullOrWhiteSpace($managerId)) { return }
    if (-not (Test-OnboardStepRequested -State $State -Key 'manager')) { return }
    $userId = [string]$State.UserId
    $title = 'Assign manager'
    $mgrDisplay = if ($mgr.DisplayName) { [string]$mgr.DisplayName } else { $managerId }
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        $m = Invoke-OnboardGraphRequest -Method GET -Uri ('/users/{0}?$select=id,displayName,userPrincipalName,accountEnabled,userType' -f [uri]::EscapeDataString($managerId)) -OutputType PSObject -ErrorAction Stop
        if ($null -eq $m -or [string]$m.id -ne $managerId) { throw 'The selected manager was not found in the tenant.' }
        if ($null -ne $m.accountEnabled -and -not [bool]$m.accountEnabled) { throw ('The selected manager ({0}) is disabled.' -f [string]$m.displayName) }
        $body = @{ '@odata.id' = ('https://graph.microsoft.com/v1.0/directoryObjects/{0}' -f [uri]::EscapeDataString($managerId)) } | ConvertTo-Json -Compress
        $null = Invoke-OnboardGraphRequest -Method PUT -Uri ('/users/{0}/manager/$ref' -f [uri]::EscapeDataString($userId)) -Body $body -ContentType 'application/json' -ErrorAction Stop
        $sw.Stop()
        $State.Steps.Add((New-OnboardStepResult -Key 'manager' -Title $title -Status 'Success' -Message ('Assigned manager {0}.' -f $mgrDisplay) -DurationMs ([int]$sw.ElapsedMilliseconds) -Label 'Manager assigned'))
        Write-OnboardLog 'OK' 'Onboarding' ('Manager assigned: {0}.' -f $mgrDisplay)
    } catch {
        $sw.Stop()
        $null = Add-OnboardStepFailed -State $State -Key 'manager' -Title $title -DurationMs ([int]$sw.ElapsedMilliseconds) -ErrorRecord $_ -Prefix 'Manager assignment failed' -Label 'Manager assignment failed'
    }
}

function Invoke-OnboardLicenseStep {
    <# Assigns all selected licenses in one assignLicense request. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$State)
    $licenses = @($State.SelectedLicenses)
    if ($licenses.Count -eq 0) { return }
    if (-not (Test-OnboardStepRequested -State $State -Key 'licenses')) { return }
    $userId = [string]$State.UserId
    $title = 'Assign licenses ({0})' -f (($licenses | ForEach-Object { [string]$_.SkuPartNumber }) -join ', ')
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        $addLicenses = @()
        foreach ($lic in $licenses) {
            if ([string]::IsNullOrWhiteSpace([string]$lic.SkuId)) { throw ('License {0} does not have a resolved SKU id.' -f [string]$lic.SkuPartNumber) }
            $addLicenses += [ordered]@{ skuId = [string]$lic.SkuId; disabledPlans = @($lic.DisabledPlans) }
        }
        $body = [ordered]@{ addLicenses = @($addLicenses); removeLicenses = @() } | ConvertTo-Json -Depth 6 -Compress
        $null = Invoke-OnboardGraphRequest -Method POST -Uri ('/users/{0}/assignLicense' -f [uri]::EscapeDataString($userId)) -Body $body -ContentType 'application/json' -ErrorAction Stop
        $sw.Stop()
        $State.Steps.Add((New-OnboardStepResult -Key 'licenses' -Title $title -Status 'Success' -Message 'Licenses assigned; Exchange Online mailbox provisioning starts automatically.' -DurationMs ([int]$sw.ElapsedMilliseconds) -Label 'Licenses assigned'))
        Write-OnboardLog 'OK' 'Onboarding' ('Licenses assigned: {0}.' -f (($licenses | ForEach-Object { [string]$_.DisplayName }) -join ', '))
    } catch {
        $sw.Stop()
        $null = Add-OnboardStepFailed -State $State -Key 'licenses' -Title $title -DurationMs ([int]$sw.ElapsedMilliseconds) -ErrorRecord $_ -Prefix 'License assignment failed' -Label 'License assignment failed'
    }
}

function Invoke-OnboardGroupStep {
    <# Adds the created user to one configured security group. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$State, [Parameter(Mandatory)]$Group)
    $key = 'group:' + [string]$Group.Key
    if (-not (Test-OnboardStepRequested -State $State -Key $key)) { return }
    $userId = [string]$State.UserId
    $title = 'Add user to group {0}' -f [string]$Group.DisplayName
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        $body = @{ '@odata.id' = ('https://graph.microsoft.com/v1.0/directoryObjects/{0}' -f [uri]::EscapeDataString($userId)) } | ConvertTo-Json -Compress
        $null = Invoke-OnboardGraphRequest -Method POST -Uri ('/groups/{0}/members/$ref' -f [uri]::EscapeDataString([string]$Group.Id)) -Body $body -ContentType 'application/json' -ErrorAction Stop
        $sw.Stop()
        $State.Steps.Add((New-OnboardStepResult -Key $key -Title $title -Status 'Success' -Message ('Added to group {0}.' -f [string]$Group.DisplayName) -DurationMs ([int]$sw.ElapsedMilliseconds) -Label 'Group membership added'))
        Write-OnboardLog 'OK' 'Onboarding' ('Group membership added: {0}.' -f [string]$Group.DisplayName)
    } catch {
        $sw.Stop()
        $null = Add-OnboardStepFailed -State $State -Key $key -Title $title -DurationMs ([int]$sw.ElapsedMilliseconds) -ErrorRecord $_ -Prefix ('Adding to group "{0}" failed' -f [string]$Group.DisplayName) -Label 'Group membership failed'
    }
}

function Invoke-OnboardLifecycleStep {
    <# Writes optional employee lifecycle attributes to the created user. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$State)
    $attrs = $State.LifecycleAttributes
    if ($null -eq $attrs) { return }
    $count = @($attrs.Keys).Count
    if ($count -eq 0) { return }
    if (-not (Test-OnboardStepRequested -State $State -Key 'lifecycle')) { return }
    $userId = [string]$State.UserId
    $title = 'Write lifecycle attributes ({0})' -f (@($attrs.Keys) -join ', ')
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        $body = $attrs | ConvertTo-Json -Depth 6 -Compress
        $null = Invoke-OnboardGraphRequest -Method PATCH -Uri ('/users/{0}' -f [uri]::EscapeDataString($userId)) -Body $body -ContentType 'application/json' -ErrorAction Stop
        $sw.Stop()
        $State.Steps.Add((New-OnboardStepResult -Key 'lifecycle' -Title $title -Status 'Success' -Message ('Updated: {0}.' -f (@($attrs.Keys) -join ', ')) -DurationMs ([int]$sw.ElapsedMilliseconds) -Label 'Lifecycle attributes written'))
        Write-OnboardLog 'OK' 'Onboarding' ('Lifecycle attributes updated: {0}.' -f (@($attrs.Keys) -join ', '))
    } catch {
        $sw.Stop()
        $null = Add-OnboardStepFailed -State $State -Key 'lifecycle' -Title $title -DurationMs ([int]$sw.ElapsedMilliseconds) -ErrorRecord $_ -Prefix 'Lifecycle attribute update failed' -Label 'Lifecycle attribute update failed'
    }
}

function Invoke-OnboardTemporaryAccessPassStep {
    <# Creates a Temporary Access Pass for the user. The TAP value is returned once and never logged. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$State)
    $tap = $State.Tap
    if ($null -eq $tap) { return }
    if (-not (Test-OnboardStepRequested -State $State -Key 'tap')) { return }
    $userId = [string]$State.UserId
    $title = 'Create a Temporary Access Pass ({0} min, {1})' -f [int]$tap.LifetimeMinutes, $(if ($tap.OneTimeUse) { 'one-time use' } else { 'reusable until expiry' })
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        $body = [ordered]@{ lifetimeInMinutes = [int]$tap.LifetimeMinutes; isUsableOnce = [bool]$tap.OneTimeUse } | ConvertTo-Json -Compress
        $resp = Invoke-OnboardGraphRequest -Method POST -Uri ('/users/{0}/authentication/temporaryAccessPassMethods' -f [uri]::EscapeDataString($userId)) -Body $body -ContentType 'application/json' -OutputType PSObject -ErrorAction Stop
        $value = ''
        try { if ($resp.temporaryAccessPass) { $value = [string]$resp.temporaryAccessPass } } catch { $value = '' }
        if ([string]::IsNullOrWhiteSpace($value)) { throw 'Microsoft Graph created the Temporary Access Pass but did not return its value.' }
        $sw.Stop()
        $State.Tap.Value = $value
        $State.Tap.Created = $true
        $State.Tap.CreatedAt = (Get-Date).ToString('o')
        $State.Steps.Add((New-OnboardStepResult -Key 'tap' -Title $title -Status 'Success' -Message 'Temporary Access Pass created. The pass value is shown once in this result and is never logged or saved.' -DurationMs ([int]$sw.ElapsedMilliseconds) -Label 'Temporary Access Pass created'))
        Write-OnboardLog 'OK' 'Onboarding' ('Temporary Access Pass created for {0} (lifetime {1} min, one-time use: {2}).' -f [string]$State.ExpectedUpn, [int]$tap.LifetimeMinutes, [bool]$tap.OneTimeUse)
    } catch {
        $sw.Stop()
        $null = Add-OnboardStepFailed -State $State -Key 'tap' -Title $title -DurationMs ([int]$sw.ElapsedMilliseconds) -ErrorRecord $_ -Prefix 'Temporary Access Pass creation failed' -Label 'Temporary Access Pass creation failed'
    }
}

function Invoke-OnboardVerifyStep {
    <# Reads the created user back and checks the identity. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$State)
    if (-not (Test-OnboardStepRequested -State $State -Key 'verify')) { return }
    $userId = [string]$State.UserId
    $expectedUpn = [string]$State.ExpectedUpn
    $title = 'Verify the created account'
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        $verify = Invoke-OnboardGraphRequest -Method GET -Uri ('/users/{0}?$select=id,displayName,userPrincipalName,mailNickname,accountEnabled,usageLocation,jobTitle,department,officeLocation,companyName,preferredLanguage,mail' -f [uri]::EscapeDataString($userId)) -OutputType PSObject -ErrorAction Stop
        if ($null -eq $verify -or [string]$verify.id -ne $userId) { throw 'The created user could not be read back.' }
        if (([string]$verify.userPrincipalName) -ine $expectedUpn) { throw ('Verification returned a different UPN ({0}).' -f [string]$verify.userPrincipalName) }
        $sw.Stop()
        $State.Steps.Add((New-OnboardStepResult -Key 'verify' -Title $title -Status 'Success' -Message ('Verified {0}; accountEnabled={1}; mailbox={2}.' -f [string]$verify.userPrincipalName, [string]$verify.accountEnabled, $(if ($verify.mail) { [string]$verify.mail } else { 'not yet provisioned' })) -DurationMs ([int]$sw.ElapsedMilliseconds) -Label 'Verification passed'))
        Write-OnboardLog 'OK' 'Onboarding' ('Account verified: {0} | mail={1} | accountEnabled={2}.' -f [string]$verify.userPrincipalName, $(if ($verify.mail) { [string]$verify.mail } else { 'pending' }), [string]$verify.accountEnabled)
    } catch {
        $sw.Stop()
        $null = Add-OnboardStepFailed -State $State -Key 'verify' -Title $title -DurationMs ([int]$sw.ElapsedMilliseconds) -ErrorRecord $_ -Prefix 'Verification failed' -Label 'Verification failed'
    }
}

function Invoke-OnboardPostCreateSteps {
    <# Runs the post-create steps (manager, licenses, groups, lifecycle, TAP, verification) against an existing user id. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$State)
    Invoke-OnboardManagerStep -State $State
    Invoke-OnboardLicenseStep -State $State
    foreach ($grp in @($State.SelectedGroups)) { Invoke-OnboardGroupStep -State $State -Group $grp }
    Invoke-OnboardLifecycleStep -State $State
    Invoke-OnboardTemporaryAccessPassStep -State $State
    Invoke-OnboardVerifyStep -State $State
}

function Get-OnboardWebhookConfig {
    <# Returns the approval webhook settings from a config object, or $null when not configured. #>
    [CmdletBinding()]
    param($Config)
    if ($null -eq $Config) { return $null }
    try {
        if ($Config.options -and $Config.options.approval -and $Config.options.approval.webhook) { return $Config.options.approval.webhook }
    } catch { }
    return $null
}

function Invoke-OnboardWebhookNotify {
    <#
        Posts an onboarding event (onboarding.requested / onboarding.completed / onboarding.created_with_warnings /
        onboarding.failed) to the configured approval webhook. Never includes passwords or TAP values and
        never logs the webhook URL. Returns @{ Ok; Error; StatusCode }.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$State, [Parameter(Mandatory)][string]$EventName, [string]$Outcome = '', [string]$TicketReference = '')
    $hook = Get-OnboardWebhookConfig -Config $State.Config
    $enabled = $false
    $url = ''
    $timeout = 10
    $includePlan = $true
    if ($null -ne $hook) {
        try {
            $enabled = [bool]$hook.enabled
            $url = [string]$hook.url
            $timeout = [int]$hook.timeoutSeconds
            $includePlan = [bool]$hook.includePlan
        } catch { $enabled = $false }
    }
    if (-not $enabled -or [string]::IsNullOrWhiteSpace($url)) { return [pscustomobject]@{ Ok = $true; Error = ''; Skipped = $true } }
    if ($timeout -lt 1) { $timeout = 10 }
    if ($timeout -gt 60) { $timeout = 60 }
    $ticketValue = $TicketReference
    if ([string]::IsNullOrWhiteSpace($ticketValue) -and $State.ContainsKey('TicketReference')) { $ticketValue = [string]$State.TicketReference }
    $payload = [ordered]@{
        event           = $EventName
        tool            = 'M365-Onboarding-GUI'
        toolVersion     = [string]$script:ToolVersion
        sentAt          = (Get-Date).ToString('o')
        runId           = [string]$State.RunId
        mode            = [string]$State.Mode
        outcome         = $Outcome
        ticketReference = [string]$ticketValue
        operator        = [string]$State.OperatorAccount
        tenantId        = [string]$State.TenantId
        createdUser     = $State.CreatedUser
        request         = $State.SafeRequest
    }
    if ($includePlan) {
        $planText = ''
        if ($State.ContainsKey('PlanText') -and $State.PlanText) { $planText = [string]$State.PlanText }
        $payload['plan'] = $planText
    }
    $json = $payload | ConvertTo-Json -Depth 10 -Compress
    try {
        $null = Invoke-RestMethod -Method Post -Uri $url -ContentType 'application/json' -Body $json -TimeoutSec $timeout -ErrorAction Stop
        Write-OnboardLog 'OK' 'Webhook' ('Webhook event "{0}" delivered.' -f $EventName)
        return [pscustomobject]@{ Ok = $true; Error = ''; Skipped = $false }
    } catch {
        $text = Get-OnboardErrorText $_
        if ($url) { $text = $text.Replace($url, '[webhook url]') }
        Write-OnboardLog 'WARN' 'Webhook' ('Webhook event "{0}" failed: {1}' -f $EventName, $text)
        return [pscustomobject]@{ Ok = $false; Error = $text; Skipped = $false }
    }
}

function Resolve-OnboardCopyAccess {
    <#
        Reads a colleague's group memberships and direct licenses at run time and maps them to configured
        groups and catalog licenses. Privileged/role-assignable, dynamic, synced and excluded groups are
        skipped, as are hidden or non-catalog licenses. Returns Groups, Licenses, Warnings and SkippedGroups.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Config, [Parameter(Mandatory)]$Sync, [Parameter(Mandatory)][string]$SourceUpn, [string]$NewUpn = '')
    $out = [pscustomobject]@{
        Groups        = @()
        Licenses      = @()
        Warnings      = @()
        SkippedGroups = @()
        SourceUser    = $null
    }
    $warnings = [System.Collections.Generic.List[string]]::new()
    $safeUpn = $SourceUpn.Replace("'", "''")
    $user = Invoke-OnboardGraphRequest -Method GET -Uri ('/users/{0}?$select=id,displayName,userPrincipalName,accountEnabled,userType' -f [uri]::EscapeDataString($SourceUpn)) -OutputType PSObject -ErrorAction Stop
    if ($null -eq $user -or [string]::IsNullOrWhiteSpace([string]$user.id)) { throw ('Source user "{0}" was not found in the tenant.' -f $SourceUpn) }
    $sourceId = [string]$user.id
    $sourceName = if ($user.displayName) { [string]$user.displayName } else { $SourceUpn }
    $out.SourceUser = [pscustomobject]@{ Id = $sourceId; DisplayName = $sourceName; UserPrincipalName = [string]$user.userPrincipalName }

    $catalog = @(Get-OnboardAvailableLicenses -Config $Config -Sync $Sync)
    $hidden = @(Get-OnboardHiddenLicenseKeys -Config $Config -Sync $Sync)
    $excluded = @()
    try { if ($Config.options -and $Config.options.copyAccess) { $excluded = @($Config.options.copyAccess.excludeGroupKeys | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }) } } catch { $excluded = @() }

    $groups = [System.Collections.Generic.List[object]]::new()
    $seenGroup = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $memberOf = @(Get-OnboardGraphCollection -Uri ('/users/{0}/memberOf?$select=id,displayName' -f [uri]::EscapeDataString($sourceId)))
    foreach ($m in @($memberOf)) {
        if ($null -eq $m) { continue }
        $mId = [string]$m.id
        if ([string]::IsNullOrWhiteSpace($mId)) { continue }
        $matchedKey = ''
        $matchedGroup = $null
        foreach ($cg in @($Config.groups)) {
            if ($null -eq $cg) { continue }
            $resolved = Get-OnboardTenantGroup -Sync $Sync -Key ([string]$cg.key)
            if ($null -ne $resolved -and $resolved.Found -and ([string]$resolved.Id -ieq $mId)) {
                $matchedKey = [string]$cg.key
                $matchedGroup = $cg
                break
            }
        }
        if (-not $matchedGroup) {
            Write-OnboardLog 'INFO' 'CopyAccess' ('Source membership "{0}" ({1}) is not a configured group and was not copied.' -f [string]$m.displayName, $mId)
            continue
        }
        $mName = if ($matchedGroup.displayName) { [string]$matchedGroup.displayName } else { [string]$m.displayName }
        if ($excluded -contains $matchedKey) {
            if ($out.SkippedGroups -notcontains $matchedKey) { $out.SkippedGroups += $matchedKey }
            $warnings.Add(('Copy access: group "{0}" ({1}) is excluded by options.copyAccess.excludeGroupKeys and was not copied.' -f $mName, $matchedKey))
            continue
        }
        $resolved = Get-OnboardTenantGroup -Sync $Sync -Key $matchedKey
        if ($null -ne $resolved) {
            if ([bool]$resolved.IsDynamic) {
                if ($out.SkippedGroups -notcontains $matchedKey) { $out.SkippedGroups += $matchedKey }
                $warnings.Add(('Copy access: group "{0}" ({1}) has dynamic membership and cannot be assigned manually; it was not copied.' -f $mName, $matchedKey))
                continue
            }
            if ([bool]$resolved.IsRoleAssignable) {
                if ($out.SkippedGroups -notcontains $matchedKey) { $out.SkippedGroups += $matchedKey }
                $warnings.Add(('Copy access: group "{0}" ({1}) is role-assignable (privileged) and was not copied.' -f $mName, $matchedKey))
                continue
            }
            if ([bool]$resolved.IsSynced) {
                if ($out.SkippedGroups -notcontains $matchedKey) { $out.SkippedGroups += $matchedKey }
                $warnings.Add(('Copy access: group "{0}" ({1}) is synchronized from on-premises AD and was not copied.' -f $mName, $matchedKey))
                continue
            }
        }
        if ($seenGroup.Add($matchedKey)) {
            $groups.Add([pscustomobject]@{ Key = $matchedKey; Id = [string]$mId; DisplayName = $mName; DisabledPlans = @() })
        }
    }
    $out.Groups = @($groups)

    $licenses = [System.Collections.Generic.List[object]]::new()
    $seenSku = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $details = @(Get-OnboardGraphCollection -Uri ('/users/{0}/licenseDetails' -f [uri]::EscapeDataString($sourceId)))
    foreach ($d in @($details)) {
        if ($null -eq $d) { continue }
        $spn = ([string]$d.skuPartNumber).ToUpperInvariant()
        if ([string]::IsNullOrWhiteSpace($spn)) {
            foreach ($t in @($Sync.Tenant.Skus)) { if ([string]$t.SkuIds -contains [string]$d.skuId -or [string]$t.SkuId -eq [string]$d.skuId) { $spn = ([string]$t.SkuPartNumber).ToUpperInvariant(); break } }
        }
        if ([string]::IsNullOrWhiteSpace($spn)) { continue }
        if (-not $seenSku.Add($spn)) { continue }
        $entry = $null
        foreach ($c in $catalog) { if ($null -ne $c -and ([string]$c.SkuPartNumber).ToUpperInvariant() -eq $spn) { $entry = $c; break } }
        if ($null -eq $entry) {
            $warnings.Add(('Copy access: license {0} is not available in the tenant catalog and was not copied.' -f $spn))
            continue
        }
        if ($hidden -contains [string]$entry.Key) {
            $warnings.Add(('Copy access: license "{0}" ({1}) is assigned through group membership and hidden by options.hideGroupAssignedLicenses; it was not copied.' -f [string]$entry.DisplayName, [string]$entry.Key))
            continue
        }
        if (-not [bool]$entry.Assignable) {
            $warnings.Add(('Copy access: license "{0}" ({1}) is not assignable: {2}' -f [string]$entry.DisplayName, [string]$entry.Key, [string]$entry.Detail))
            continue
        }
        $disabled = [System.Collections.Generic.List[string]]::new()
        foreach ($p in @($entry.DisabledPlans)) { if (-not [string]::IsNullOrWhiteSpace([string]$p) -and -not $disabled.Contains([string]$p)) { $disabled.Add([string]$p) } }
        foreach ($p in @($d.disabledPlans)) { if (-not [string]::IsNullOrWhiteSpace([string]$p) -and -not $disabled.Contains([string]$p)) { $disabled.Add([string]$p) } }
        foreach ($sp in @($d.servicePlans)) {
            if ($null -eq $sp) { continue }
            $cap = ''
            try { $cap = [string]$sp.capabilityStatus } catch { $cap = '' }
            $sid = ''
            try { $sid = [string]$sp.servicePlanId } catch { $sid = '' }
            if ($cap -ieq 'Disabled' -and -not [string]::IsNullOrWhiteSpace($sid) -and -not $disabled.Contains($sid)) { $disabled.Add($sid) }
        }
        $licenses.Add([pscustomobject]@{
                Key           = [string]$entry.Key
                DisplayName   = [string]$entry.DisplayName
                SkuPartNumber = [string]$entry.SkuPartNumber
                SkuId         = [string]$entry.SkuId
                DisabledPlans = @($disabled)
            })
    }
    $out.Licenses = @($licenses)
    $out.Warnings = @($warnings)
    return $out
}

function Invoke-OnboardCreate {
    <#
        Validates the request again on the worker side, then creates the user and performs the
        post-create steps (manager, licenses, groups, lifecycle attributes, Temporary Access Pass,
        verification). Dry-run performs validation and read-only lookups only. Passwords and
        Temporary Access Pass values are never written to logs, summaries or saved files.
    #>
    [CmdletBinding()]
    param(
        [hashtable]$Sync,
        [Parameter(Mandatory)][hashtable]$Request
    )

    $script:Sync = $Sync
    $runId = '{0}-{1}' -f (Get-Date).ToString('yyyyMMdd_HHmmss'), ([guid]::NewGuid().ToString('N').Substring(0, 8))
    $startedAt = (Get-Date).ToString('o')
    $steps = [System.Collections.Generic.List[object]]::new()
    $errors = [System.Collections.Generic.List[string]]::new()
    $warnings = [System.Collections.Generic.List[string]]::new()
    $failedKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

    $config = $null
    if ($Sync -and $Sync.Config) { $config = $Sync.Config }
    $operatorAccount = ''
    if ($Sync -and $Sync.GraphAccount) { $operatorAccount = [string]$Sync.GraphAccount }
    $tenantId = ''
    if ($Sync -and $Sync.GraphTenantId) { $tenantId = [string]$Sync.GraphTenantId }

    $dryRun = ConvertTo-OnboardBoolean $Request['DryRun'] $true
    $contractorRequested = ConvertTo-OnboardBoolean $Request['Contractor'] $false
    $requestedUpn = (ConvertTo-OnboardText $Request['Upn']).ToLowerInvariant()
    $displayName = ConvertTo-OnboardText $Request['DisplayName']
    $firstName = ConvertTo-OnboardText $Request['FirstName']
    $lastName = ConvertTo-OnboardText $Request['LastName']
    $localPart = (ConvertTo-OnboardText $Request['LocalPart']).ToLowerInvariant()
    $domain = (ConvertTo-OnboardText $Request['Domain']).ToLowerInvariant()

    # Switch to a per-user run log: <LogDirectory>\<yyyy>\<MMMM>\<username>_onboarding_<culture date>_<HHmm>.log
    $artifactBasePath = ''
    $runLogUser = $localPart
    if ([string]::IsNullOrWhiteSpace($runLogUser) -and $requestedUpn -match '^([^@]+)@') { $runLogUser = $Matches[1] }
    try {
        $runNote = 'Per-user onboarding run log for {0} (mode: {1}).' -f $(if ($requestedUpn) { $requestedUpn } else { 'unknown user' }), $(if ($dryRun) { 'DryRun' } else { 'Live' })
        $artifactBasePath = Switch-OnboardRunLog -Sync $Sync -UserName $runLogUser -Note $runNote
    } catch {
        $warnings.Add(('The per-user run log could not be created: {0}' -f (Get-OnboardErrorText $_)))
    }

    $result = [pscustomobject]@{
        RunId                  = $runId
        StartedAt              = $startedAt
        CompletedAt            = $null
        Outcome                = 'Failed'
        Mode                   = $(if ($dryRun) { 'DryRun' } else { 'Live' })
        DryRun                 = $dryRun
        OperatorAccount        = $operatorAccount
        TenantId               = $tenantId
        Request                = $null
        CreatedUser            = $null
        TemporaryAccessPass    = $null
        Steps                  = @()
        Errors                 = @()
        Warnings               = @()
        SummaryPath            = $null
        ArtifactBasePath       = $artifactBasePath
        ResumedFromRunId       = $null
        ResumedStepKeys        = @()
        LogFile                = $(if ($Sync) { [string]$Sync.LogFile } else { '' })
    }

    $safeRequest = [ordered]@{
        DisplayName                   = $displayName
        FirstName                     = $firstName
        LastName                      = $lastName
        UserPrincipalName             = $requestedUpn
        MailNickname                  = $localPart
        JobTitle                      = (ConvertTo-OnboardText $Request['JobTitle'])
        Department                    = (ConvertTo-OnboardText $Request['Department'])
        UsageLocation                 = (ConvertTo-OnboardText $Request['UsageLocation']).ToUpperInvariant()
        Office                        = (ConvertTo-OnboardText $Request['Office'])
        Company                       = (ConvertTo-OnboardText $Request['Company'])
        PreferredLanguage             = (ConvertTo-OnboardText $Request['PreferredLanguage'])
        Manager                       = $(if ($Request['Manager']) { [ordered]@{ Id = [string]$Request['Manager'].Id; DisplayName = [string]$Request['Manager'].DisplayName; UserPrincipalName = [string]$Request['Manager'].UserPrincipalName } } else { $null })
        Licenses                      = @()
        Groups                        = @()
        AccountEnabled                = (ConvertTo-OnboardBoolean $Request['AccountEnabled'] $true)
        ForceChangePasswordNextSignIn = (ConvertTo-OnboardBoolean $Request['ForceChangePassword'] $true)
        PasswordMode                  = $(if (ConvertTo-OnboardBoolean $Request['CustomPassword'] $false) { 'Custom' } else { 'Generated' })
        Contractor                    = $false
        TicketReference               = (ConvertTo-OnboardText $Request['TicketReference'])
        UseTemporaryAccessPass        = (ConvertTo-OnboardBoolean $Request['UseTemporaryAccessPass'] $false)
        TemporaryAccessPassLifetimeMinutes = 60
        TemporaryAccessPassOneTimeUse = $true
        CopyAccessFromUpn             = (ConvertTo-OnboardText $Request['CopyAccessFromUpn'])
        LifecycleAttributes           = $null
    }
    $result.Request = [pscustomobject]$safeRequest

    $state = @{
        Sync = $Sync; Config = $config; RunId = $runId; Result = $result; SafeRequest = $safeRequest
        Mode = [string]$result.Mode; OperatorAccount = $operatorAccount; TenantId = $tenantId
        Steps = $steps; Errors = $errors; Warnings = $warnings; FailedStepKeys = $failedKeys
        PlanText = [string]$Request['PlanText']; SelectedLicenses = @(); SelectedGroups = @()
        Manager = $Request['Manager']; ManagerId = ''; UserId = ''; ExpectedUpn = $requestedUpn
        DisplayName = $displayName; LifecycleAttributes = $null; Tap = $null; TicketReference = [string]$safeRequest.TicketReference
        CreatedUser = $null; RunKeys = $null
    }

    $createdUser = $null
    $fatal = $false

    try {
        # ---- Server-side validation (never trust UI state) ---------------------------------------
        if ($null -eq $config) { throw 'Configuration is not loaded in the worker.' }
        if (-not $Sync -or -not $Sync.GraphConnected) { throw 'Microsoft Graph is not connected.' }
        if ($Sync.Tenant -eq $null -or -not $Sync.Tenant.Loaded) { throw 'Tenant inventory is not loaded. Reconnect to Microsoft Graph.' }

        $permissionProfile = Get-OnboardPermissionProfile -Config $config
        if ($permissionProfile -eq 'readonly') {
            throw 'The permission profile is read-only (options.permissionProfile = readonly); user creation and other write operations are disabled. Set options.permissionProfile to "provisioning" in onboarding.config.json, reload the configuration, then Disconnect and Connect again.'
        }
        $requiredScopes = @(Get-OnboardRequiredScopes -Config $config -Profile $permissionProfile)
        $granted = @($Sync.GraphScopes)
        $missing = @($requiredScopes | Where-Object { $granted -notcontains $_ })
        if ($missing.Count -gt 0) { throw ('The Microsoft Graph session is missing required scope(s): {0}. Disconnect and reconnect.' -f ($missing -join ', ')) }

        if ([string]::IsNullOrWhiteSpace($displayName)) { throw 'Display name is required.' }
        if ($displayName.Length -gt 256) { throw 'Display name must be 256 characters or fewer.' }
        if ([string]::IsNullOrWhiteSpace($firstName) -or [string]::IsNullOrWhiteSpace($lastName)) { throw 'First name and last name are required.' }
        if ($firstName.Length -gt 64 -or $lastName.Length -gt 64) { throw 'First name and last name must each be 64 characters or fewer.' }
        if ([string]::IsNullOrWhiteSpace($localPart) -or [string]::IsNullOrWhiteSpace($domain)) { throw 'The username or domain is missing.' }
        $expectedUpn = '{0}@{1}' -f $localPart, $domain
        if ($requestedUpn -ne $expectedUpn) { throw 'The UPN in the request does not match the username and domain.' }
        if ($localPart.Length -gt [Math]::Min(64, [int]$config.username.maxLength) -or $localPart -notmatch '^[a-z0-9]([a-z0-9._-]*[a-z0-9])?$') {
            throw ('The username local part "{0}" is not valid.' -f $localPart)
        }
        if ($domain -notmatch '^[a-z0-9]([a-z0-9-]*[a-z0-9])?(\.[a-z0-9]([a-z0-9-]*[a-z0-9])?)+$') { throw 'The domain is not valid.' }
        if (@($config.organization.allowedDomains) -notcontains $domain) { throw ('Domain "{0}" is not listed in organization.allowedDomains.' -f $domain) }
        $verifiedDomains = @($Sync.Tenant.Domains | ForEach-Object { Get-OnboardDomainName -Domain $_ } | Where-Object { $_ })
        if ($verifiedDomains -notcontains $domain) { throw ('Domain "{0}" is not a verified domain in the connected tenant.' -f $domain) }

        $reserved = @($config.username.reserved | ForEach-Object { ([string]$_).ToLowerInvariant() })
        if ($reserved -contains $localPart) { throw ('The username "{0}" is reserved by the configuration.' -f $localPart) }

        $usageCode = (ConvertTo-OnboardText $Request['UsageLocation']).ToUpperInvariant()
        if ([string]::IsNullOrWhiteSpace($usageCode) -or $null -eq (Get-OnboardConfigUsageLocation -Config $config -Code $usageCode)) {
            throw 'A valid usage location is required.'
        }

        $departmentId = ConvertTo-OnboardText $Request['DepartmentId']
        $department = Get-OnboardConfigDepartment -Config $config -Id $departmentId
        $departmentName = ''
        if ($null -eq $department) {
            if (-not [string]::IsNullOrWhiteSpace($departmentId)) { throw ('Department id "{0}" is not defined in the configuration.' -f $departmentId) }
            if ([bool]$config.requirements.requireDepartment) { throw 'A valid department is required by the configuration.' }
        } else {
            $departmentName = [string]$department.name
        }

        $locationId = ConvertTo-OnboardText $Request['LocationId']
        $location = Get-OnboardConfigLocation -Config $config -Id $locationId
        if ($null -eq $location) {
            if (-not [string]::IsNullOrWhiteSpace($locationId)) { throw ('Location id "{0}" is not defined in the configuration.' -f $locationId) }
            if ([bool]$config.requirements.requireLocation) { throw 'A valid location is required by the configuration.' }
        }

        $jobTitle = ConvertTo-OnboardText $Request['JobTitle']
        if ([string]::IsNullOrWhiteSpace($jobTitle)) {
            if ([bool]$config.requirements.requireJobTitle) { throw 'A job title is required by the configuration.' }
        } elseif ($jobTitle.Length -gt 128) {
            throw 'Job title must be 128 characters or fewer.'
        }

        $locOffice = ''; $locCompany = ''; $locStreet = ''; $locCity = ''; $locState = ''; $locPostal = ''; $locCountry = ''; $locPhone = ''; $locLanguage = ''
        if ($null -ne $location) {
            $locOffice = [string]$location.office
            $locCompany = if (-not [string]::IsNullOrWhiteSpace([string]$location.companyName)) { [string]$location.companyName } else { [string]$config.organization.companyName }
            $locStreet = [string]$location.streetAddress
            $locCity = [string]$location.city
            $locState = [string]$location.state
            $locPostal = [string]$location.postalCode
            $locCountry = [string]$location.country
            $locPhone = [string]$location.phone
            $locLanguage = if (-not [string]::IsNullOrWhiteSpace([string]$location.preferredLanguage)) { [string]$location.preferredLanguage } else { [string]$config.organization.defaultLanguage }
        }
        $safeRequest.Department = $departmentName
        $safeRequest.JobTitle = $jobTitle
        $safeRequest.Office = $locOffice
        $safeRequest.Company = $locCompany
        $safeRequest.PreferredLanguage = $locLanguage

        $accountEnabled = ConvertTo-OnboardBoolean $Request['AccountEnabled'] ([bool]$config.defaults.accountEnabled)
        $forceChange = ConvertTo-OnboardBoolean $Request['ForceChangePassword'] ([bool]$config.password.requireChangeNextSignIn)

        # ---- Temporary Access Pass -----------------------------------------------------------------
        $useTap = ConvertTo-OnboardBoolean $Request['UseTemporaryAccessPass'] $false
        $tapOptionEnabled = Get-OnboardFeatureOption -Config $config -Name 'temporaryAccessPass' -Default $true
        $tapDefaultLifetime = 60
        $tapDefaultOneTime = $true
        try {
            if ($config.options -and $config.options.temporaryAccessPass) {
                if ($null -ne $config.options.temporaryAccessPass.defaultLifetimeMinutes) { $tapDefaultLifetime = [int]$config.options.temporaryAccessPass.defaultLifetimeMinutes }
                if ($null -ne $config.options.temporaryAccessPass.defaultOneTimeUse) { $tapDefaultOneTime = [bool]$config.options.temporaryAccessPass.defaultOneTimeUse }
            }
        } catch { }
        $tapLifetime = $tapDefaultLifetime
        $tapRawLifetime = $Request['TemporaryAccessPassLifetimeMinutes']
        if ($null -ne $tapRawLifetime -and -not [string]::IsNullOrWhiteSpace([string]$tapRawLifetime)) {
            $parsedLifetime = 0
            if (-not [int]::TryParse([string]$tapRawLifetime, [ref]$parsedLifetime)) { throw ('Temporary Access Pass lifetime "{0}" is not a whole number of minutes.' -f [string]$tapRawLifetime) }
            $tapLifetime = $parsedLifetime
        }
        $tapOneTime = ConvertTo-OnboardBoolean $Request['TemporaryAccessPassOneTimeUse'] $tapDefaultOneTime
        $tapMinMinutes = 10
        $tapMaxMinutes = 480
        if ($useTap) {
            if (-not $tapOptionEnabled) { throw 'Temporary Access Pass is disabled by options.temporaryAccessPass.enabled.' }
            if ($tapLifetime -lt $tapMinMinutes -or $tapLifetime -gt $tapMaxMinutes) {
                throw ('Temporary Access Pass lifetime must be between {0} and {1} minutes.' -f $tapMinMinutes, $tapMaxMinutes)
            }
        }
        $safeRequest.TemporaryAccessPassLifetimeMinutes = $tapLifetime
        $safeRequest.TemporaryAccessPassOneTimeUse = [bool]$tapOneTime
        $state.Tap = $(if ($useTap) { [pscustomobject]@{ LifetimeMinutes = [int]$tapLifetime; OneTimeUse = [bool]$tapOneTime; Value = ''; Created = $false; CreatedAt = $null } } else { $null })

        if ($useTap) {
            $forceChange = $false
            $safeRequest.PasswordMode = 'TemporaryAccessPass'
            $safeRequest.ForceChangePasswordNextSignIn = $false
        } else {
            $password = [string]$Request['Password']
            if ([string]::IsNullOrEmpty($password)) { throw 'The temporary password is missing from the request.' }
            $policy = Test-OnboardPasswordPolicy -Password $password -MinLength $script:MinPasswordLength
            if (-not $policy.Ok) { throw ('The temporary password does not meet the policy: {0}.' -f ($policy.Issues -join '; ')) }
        }

        # ---- Approval ticket -----------------------------------------------------------------------
        $ticketReference = ConvertTo-OnboardText $Request['TicketReference']
        if ($ticketReference.Length -gt 256) { throw 'Ticket reference must be 256 characters or fewer.' }
        $requireTicket = $false
        try { if ($config.options -and $config.options.approval) { $requireTicket = [bool]$config.options.approval.requireTicket } } catch { $requireTicket = $false }
        if ($requireTicket -and [string]::IsNullOrWhiteSpace($ticketReference)) { throw 'A ticket or approval reference is required by options.approval.requireTicket.' }
        $safeRequest.TicketReference = $ticketReference
        $state.TicketReference = $ticketReference

        # ---- Lifecycle attributes ------------------------------------------------------------------
        $lifecycleEnabled = Get-OnboardFeatureOption -Config $config -Name 'lifecycle' -Default $true
        $lifecycleAttributes = $null
        if ($lifecycleEnabled) {
            $employeeId = ConvertTo-OnboardText $Request['EmployeeId']
            $employeeType = ConvertTo-OnboardText $Request['EmployeeType']
            $employeeHireRaw = ConvertTo-OnboardText $Request['EmployeeHireDate']
            $employeeLeaveRaw = ConvertTo-OnboardText $Request['EmployeeLeaveDateTime']
            $mobilePhone = ConvertTo-OnboardText $Request['MobilePhone']
            $showInAddressList = ConvertTo-OnboardBoolean $Request['ShowInAddressList'] $true
            if ($employeeId.Length -gt 128) { throw 'Employee ID must be 128 characters or fewer.' }
            if ($employeeType.Length -gt 128) { throw 'Employee type must be 128 characters or fewer.' }
            if ($mobilePhone.Length -gt 64) { throw 'Mobile phone must be 64 characters or fewer.' }
            $hireDate = ConvertTo-OnboardLifecycleDate -Text $employeeHireRaw
            if (-not $hireDate.Ok) { throw ('Employee hire date: {0}' -f [string]$hireDate.Error) }
            $leaveDate = ConvertTo-OnboardLifecycleDate -Text $employeeLeaveRaw
            if (-not $leaveDate.Ok) { throw ('Employee leave date: {0}' -f [string]$leaveDate.Error) }
            $otherMailsRaw = $Request['OtherMails']
            $otherMails = @()
            if ($null -ne $otherMailsRaw) {
                $parsedMails = ConvertTo-OnboardOtherMails -InputValue $otherMailsRaw
                if (@($parsedMails.Invalid).Count -gt 0) { throw ('Other email address(es) are not valid: {0}.' -f (@($parsedMails.Invalid) -join ', ')) }
                $otherMails = @($parsedMails.Values)
                if ($otherMails.Count -gt 20) { throw 'Other email addresses must contain 20 addresses or fewer.' }
            }
            $hasLifecycle = (-not [string]::IsNullOrWhiteSpace($employeeId)) -or (-not [string]::IsNullOrWhiteSpace($employeeType)) -or (-not [string]::IsNullOrWhiteSpace([string]$hireDate.Value)) -or (-not [string]::IsNullOrWhiteSpace([string]$leaveDate.Value)) -or (-not [string]::IsNullOrWhiteSpace($mobilePhone)) -or ($otherMails.Count -gt 0) -or (-not $showInAddressList)
            $safeRequest['EmployeeId'] = $employeeId
            $safeRequest['EmployeeType'] = $employeeType
            $safeRequest['EmployeeHireDate'] = [string]$hireDate.Value
            $safeRequest['EmployeeLeaveDateTime'] = [string]$leaveDate.Value
            $safeRequest['MobilePhone'] = $mobilePhone
            $safeRequest['OtherMails'] = @($otherMails)
            $safeRequest['ShowInAddressList'] = [bool]$showInAddressList
            if ($hasLifecycle) {
                $lifecycleAttributes = [ordered]@{}
                if (-not [string]::IsNullOrWhiteSpace($employeeId)) { $lifecycleAttributes['employeeId'] = $employeeId }
                if (-not [string]::IsNullOrWhiteSpace($employeeType)) { $lifecycleAttributes['employeeType'] = $employeeType }
                if (-not [string]::IsNullOrWhiteSpace([string]$hireDate.Value)) { $lifecycleAttributes['employeeHireDate'] = [string]$hireDate.Value }
                if (-not [string]::IsNullOrWhiteSpace([string]$leaveDate.Value)) { $lifecycleAttributes['employeeLeaveDateTime'] = [string]$leaveDate.Value }
                if (-not [string]::IsNullOrWhiteSpace($mobilePhone)) { $lifecycleAttributes['mobilePhone'] = $mobilePhone }
                if ($otherMails.Count -gt 0) { $lifecycleAttributes['otherMails'] = @($otherMails) }
                $lifecycleAttributes['showInAddressList'] = [bool]$showInAddressList
                if (-not $showInAddressList) { $warnings.Add('Show in address list is disabled: this hides the user from the global address list after the account is created.') }
            }
            $safeRequest.LifecycleAttributes = $lifecycleAttributes
        }
        $state.LifecycleAttributes = $lifecycleAttributes

        $manager = $Request['Manager']
        $managerId = ''
        if ($null -ne $manager) {
            $managerId = [string]$manager.Id
            if ([string]::IsNullOrWhiteSpace($managerId)) { throw 'The selected manager is invalid.' }
        } elseif ([bool]$config.requirements.requireManager) {
            throw 'A manager is required by the configuration.'
        }
        $state.ManagerId = $managerId

        $maxCreates = [int]$config.safety.maxCreatesPerSession
        $createdCount = [int]$Sync.CreatedCount
        if (-not $dryRun -and $maxCreates -gt 0 -and $createdCount -ge $maxCreates) {
            throw ('Session creation limit reached ({0} of {1}). Restart the tool before creating more users.' -f $createdCount, $maxCreates)
        }
        if (-not $dryRun -and $config.safety.requireTypedConfirmation) {
            $confirmation = [string]$Request['Confirmation']
            if ([string]::IsNullOrEmpty($confirmation) -or ($confirmation.Trim() -cne $requestedUpn)) {
                throw 'Typed confirmation does not match the UPN exactly. Nothing was created.'
            }
        }

        # Refresh the safe request snapshot with the validated values (TAP mode, lifecycle fields, ticket).
        $result.Request = [pscustomobject]$safeRequest

        # ---- Licenses: derived from the tenant's subscribed SKUs -----------------------------------
        $catalog = @(Get-OnboardAvailableLicenses -Config $config -Sync $Sync)
        $selectedLicenses = [System.Collections.Generic.List[object]]::new()
        $hiddenLicenseKeys = @(Get-OnboardHiddenLicenseKeys -Config $config -Sync $Sync)
        $hiddenSkipped = [System.Collections.Generic.List[string]]::new()
        $seenLicenseKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($lk in @($Request['LicenseKeys'])) {
            $key = ConvertTo-OnboardText $lk
            if ([string]::IsNullOrWhiteSpace($key)) { continue }
            if (-not $seenLicenseKeys.Add($key)) { continue }
            $lic = Get-OnboardCatalogLicense -Catalog $catalog -Key $key
            if ($null -eq $lic) { throw ('License key "{0}" is not in the configuration.' -f $key) }
            if ($hiddenLicenseKeys -contains [string]$lic.Key) { $hiddenSkipped.Add([string]$lic.Key); continue }
            if (-not [bool]$lic.Assignable) { throw ('License {0}: {1}' -f [string]$lic.SkuPartNumber, [string]$lic.Detail) }
            $selectedLicenses.Add([pscustomobject]@{ Key = [string]$lic.Key; DisplayName = [string]$lic.DisplayName; SkuPartNumber = [string]$lic.SkuPartNumber; SkuId = [string]$lic.SkuId; DisabledPlans = @($lic.DisabledPlans); Source = 'selected' })
        }
        foreach ($hk in @($hiddenSkipped)) {
            $hLic = Get-OnboardCatalogLicense -Catalog $catalog -Key $hk
            $hName = if ($null -ne $hLic) { [string]$hLic.DisplayName } else { $hk }
            $hWarning = ('License "{0}" ({1}) is assigned through group membership and hidden by options.hideGroupAssignedLicenses; it was not assigned directly.' -f $hName, $hk)
            if ($warnings -notcontains $hWarning) { $warnings.Add($hWarning) }
            Write-OnboardLog 'INFO' 'Onboarding' $hWarning
        }

        # ---- Copy access from a colleague (resolved at run time) -----------------------------------
        $copyUpn = ConvertTo-OnboardText $Request['CopyAccessFromUpn']
        $copyEnabled = Get-OnboardFeatureOption -Config $config -Name 'copyAccess' -Default $true
        $copyResult = $null
        if (-not [string]::IsNullOrWhiteSpace($copyUpn)) {
            if (-not $copyEnabled) { throw 'Copy access from a colleague is disabled by options.copyAccess.enabled.' }
            if (-not (Test-OnboardUpnFormat -Upn $copyUpn)) { throw ('Copy access source "{0}" is not a valid UPN.' -f $copyUpn) }
            if ($copyUpn -ieq $expectedUpn) { throw 'Copy access source must be a different user than the account being created.' }
            try {
                $copyResult = Resolve-OnboardCopyAccess -Config $config -Sync $Sync -SourceUpn $copyUpn -NewUpn $expectedUpn
            } catch {
                throw ('Copy access from {0} failed: {1}' -f $copyUpn, (Get-OnboardErrorText $_))
            }
            foreach ($cw in @($copyResult.Warnings)) {
                if ($warnings -notcontains [string]$cw) { $warnings.Add([string]$cw) }
                Write-OnboardLog 'INFO' 'CopyAccess' ([string]$cw)
            }
            foreach ($cl in @($copyResult.Licenses)) {
                if ($seenLicenseKeys.Add([string]$cl.Key)) { $selectedLicenses.Add($cl) }
            }
            Write-OnboardLog 'INFO' 'CopyAccess' ('Copied access from {0}: {1} group(s), {2} license(s).' -f $copyUpn, @($copyResult.Groups).Count, @($copyResult.Licenses).Count)
        }
        $safeRequest.CopyAccessFromUpn = $copyUpn

        $neededBySku = @{}
        foreach ($lic in $selectedLicenses) {
            $sp = ([string]$lic.SkuPartNumber).ToUpperInvariant()
            if (-not $neededBySku.ContainsKey($sp)) { $neededBySku[$sp] = 0 }
            $neededBySku[$sp] = [int]$neededBySku[$sp] + 1
        }
        foreach ($sp in @($neededBySku.Keys)) {
            $entry = $null
            foreach ($c in $catalog) { if ($null -ne $c -and ([string]$c.SkuPartNumber).ToUpperInvariant() -eq $sp) { $entry = $c; break } }
            if ($null -eq $entry) { throw ('License {0} was not found in the tenant catalog.' -f $sp) }
            if (-not [bool]$entry.Assignable) { throw ('License {0}: {1}' -f $sp, [string]$entry.Detail) }
            if ([int]$entry.Available -lt [int]$neededBySku[$sp]) {
                throw ('License {0}: {1} seat(s) available but {2} needed.' -f $sp, [int]$entry.Available, [int]$neededBySku[$sp])
            }
        }
        $state.SelectedLicenses = @($selectedLicenses)

        # ---- Groups ---------------------------------------------------------------------------------
        $contractorApplied = $false
        try {
            if ($contractorRequested -and $config.options -and $config.options.contractor -and [bool]$config.options.contractor.enabled) { $contractorApplied = $true }
        } catch { $contractorApplied = $false }
        $result.Request.Contractor = $contractorApplied
        $safeRequest.Contractor = $contractorApplied
        $requestedGroupKeys = @($Request['GroupKeys'] | Where-Object { -not [string]::IsNullOrWhiteSpace((ConvertTo-OnboardText $_)) })
        $effectiveGroupKeys = @(Resolve-OnboardContractorGroupKeys -Config $config -GroupKeys @($Request['GroupKeys']) -Contractor $contractorRequested)
        if ($contractorApplied) {
            Write-OnboardLog 'INFO' 'Onboarding' ('Contractor mode is ON: excluded groups are removed and contractor groups are added (requested {0}, effective {1}).' -f $requestedGroupKeys.Count, $effectiveGroupKeys.Count)
        }
        $selectedGroups = [System.Collections.Generic.List[object]]::new()
        $seenGroupKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($gk in @($effectiveGroupKeys)) {
            $key = ConvertTo-OnboardText $gk
            if ([string]::IsNullOrWhiteSpace($key)) { continue }
            if (-not $seenGroupKeys.Add($key)) { continue }
            $cg = Get-OnboardConfigGroup -Config $config -Key $key
            if ($null -eq $cg) { throw ('Group key "{0}" is not in the configuration.' -f $key) }
            $resolved = Get-OnboardTenantGroup -Sync $Sync -Key $key
            if ($null -eq $resolved) { throw ('Group "{0}" has not been resolved in the tenant. Reconnect to Microsoft Graph.' -f [string]$cg.displayName) }
            if (-not $resolved.Found) { throw ('Group "{0}" could not be resolved: {1}' -f [string]$cg.displayName, [string]$resolved.Error) }
            if ($resolved.IsDynamic) { throw ('Group "{0}" has dynamic membership and cannot be assigned manually.' -f [string]$cg.displayName) }
            $selectedGroups.Add([pscustomobject]@{ Key = [string]$cg.key; Id = [string]$resolved.Id; DisplayName = [string]$cg.displayName; DisabledPlans = @() })
        }
        if ($null -ne $copyResult) {
            foreach ($cgp in @($copyResult.Groups)) {
                if ($seenGroupKeys.Add([string]$cgp.Key)) { $selectedGroups.Add($cgp) }
            }
        }
        $state.SelectedGroups = @($selectedGroups)
        if ($selectedGroups.Count -eq 0 -and [bool]$config.requirements.requireAtLeastOneGroup) { throw 'At least one group is required by the configuration.' }
        if ($selectedLicenses.Count -eq 0 -and [bool]$config.requirements.requireLicense) { throw 'At least one license is required by the configuration.' }

        $result.Request.Licenses = @($selectedLicenses | ForEach-Object {
                [ordered]@{ Key = [string]$_.Key; DisplayName = [string]$_.DisplayName; SkuPartNumber = [string]$_.SkuPartNumber; SkuId = [string]$_.SkuId; DisabledPlans = @($_.DisabledPlans) }
            })
        $result.Request.Groups = @($selectedGroups | ForEach-Object {
                [ordered]@{ Key = [string]$_.Key; Id = [string]$_.Id; DisplayName = [string]$_.DisplayName }
            })
        $safeRequest.Licenses = $result.Request.Licenses
        $safeRequest.Groups = $result.Request.Groups

        # Collision re-check immediately before execution (read-only, also used by dry run).
        $identityCheck = Test-OnboardExactIdentity -Upn $expectedUpn -MailNickname $localPart
        if (-not $identityCheck.Available) {
            $conflict = @($identityCheck.Conflicts)[0]
            throw ('The username "{0}" is already in use (for example by {1}). Run the username check again.' -f $expectedUpn, [string]$conflict.UserPrincipalName)
        }

        Write-OnboardLog 'PLAN' 'Onboarding' ('Starting {0} for {1} <{2}> (run {3}).' -f $result.Mode, $displayName, $expectedUpn, $runId)
        Write-OnboardLog 'INFO' 'Onboarding' ('Requested access: {0} license(s), {1} group(s); manager: {2}; account enabled: {3}; password mode: {4}; TAP: {5}; lifecycle attributes: {6}.' -f $selectedLicenses.Count, $selectedGroups.Count, $(if ($managerId) { $managerId } else { 'none' }), $accountEnabled, [string]$safeRequest.PasswordMode, $useTap, $null -ne $lifecycleAttributes)

        if ($dryRun) {
            $steps.Add((New-OnboardStepResult -Key 'create' -Title ('Create user account "{0}" ({1})' -f $displayName, $expectedUpn) -Status 'DryRun' -Message 'Would create the user in Entra ID. No changes were made.'))
            if ($managerId) {
                $steps.Add((New-OnboardStepResult -Key 'manager' -Title 'Assign manager' -Status 'DryRun' -Message ('Would assign manager {0}.' -f $(if ($manager.DisplayName) { [string]$manager.DisplayName } else { $managerId }))))
            }
            if (-not [string]::IsNullOrWhiteSpace($copyUpn)) {
                $steps.Add((New-OnboardStepResult -Key 'copy' -Title ('Copy access from colleague {0}' -f $copyUpn) -Status 'DryRun' -Message ('Resolved {0} group(s) and {1} license(s) to copy from {2}.' -f @($copyResult.Groups).Count, @($copyResult.Licenses).Count, $copyUpn)))
            }
            foreach ($lic in $selectedLicenses) {
                $steps.Add((New-OnboardStepResult -Key ('license:' + $lic.Key) -Title ('Assign license {0} ({1})' -f $lic.DisplayName, $lic.SkuPartNumber) -Status 'DryRun' -Message 'Would assign the license.'))
            }
            foreach ($grp in $selectedGroups) {
                $steps.Add((New-OnboardStepResult -Key ('group:' + $grp.Key) -Title ('Add user to group {0}' -f $grp.DisplayName) -Status 'DryRun' -Message 'Would add the user to the group.'))
            }
            if ($null -ne $lifecycleAttributes) {
                $steps.Add((New-OnboardStepResult -Key 'lifecycle' -Title ('Write lifecycle attributes ({0})' -f (@($lifecycleAttributes.Keys) -join ', ')) -Status 'DryRun' -Message 'Would update the lifecycle attributes after creation.'))
            }
            if ($useTap) {
                $steps.Add((New-OnboardStepResult -Key 'tap' -Title ('Create a Temporary Access Pass ({0} min, {1})' -f $tapLifetime, $(if ($tapOneTime) { 'one-time use' } else { 'reusable until expiry' })) -Status 'DryRun' -Message 'Would create a Temporary Access Pass (value shown once at run time; never saved).'))
            }
            $steps.Add((New-OnboardStepResult -Key 'verify' -Title 'Verify the created account and write the audit summary' -Status 'DryRun' -Message 'Would verify the account and write a JSON run summary.'))
            foreach ($s in $steps) { Write-OnboardLog 'DRYRUN' 'Onboarding' ('{0} - {1}' -f $s.Title, $s.Message) }
            $result.Outcome = 'DryRun'
            $warnings.Add('Dry run only: no changes were made to the tenant.')
        } else {
            # ---- Optional approval webhook pre-flight ------------------------------------------------
            $hook = Get-OnboardWebhookConfig -Config $config
            $webhookActive = ($null -ne $hook -and [bool]$hook.enabled -and -not [string]::IsNullOrWhiteSpace([string]$hook.url))
            if ($webhookActive) {
                $hookTitle = 'Notify approval webhook (onboarding.requested)'
                $hookRes = Invoke-OnboardWebhookNotify -State $state -EventName 'onboarding.requested' -Outcome 'requested'
                if ($hookRes.Ok) {
                    $steps.Add((New-OnboardStepResult -Key 'webhook:requested' -Title $hookTitle -Status 'Success' -Message 'Approval webhook notified before creation.' -Label 'Approval webhook delivered'))
                } else {
                    $steps.Add((New-OnboardStepResult -Key 'webhook:requested' -Title $hookTitle -Status 'Failed' -Message ([string]$hookRes.Error) -Label 'Approval webhook failed'))
                    [void]$failedKeys.Add('webhook:requested')
                    if ([bool]$hook.blockOnFailure) {
                        $errors.Add(('Approval webhook pre-flight failed: {0}' -f [string]$hookRes.Error))
                        Write-OnboardLog 'ERROR' 'Webhook' 'Approval webhook pre-flight failed and options.approval.webhook.blockOnFailure is true; user creation was aborted.'
                        throw 'Approval webhook pre-flight failed and blockOnFailure is enabled. Nothing was created.'
                    }
                    $warnings.Add(('Approval webhook pre-flight failed: {0} User creation continues because blockOnFailure is false.' -f [string]$hookRes.Error))
                }
            }

            # ---- Step 1: create the user ----------------------------------------------------------
            $body = [ordered]@{
                accountEnabled    = $accountEnabled
                displayName       = $displayName
                mailNickname      = $localPart
                userPrincipalName = $expectedUpn
                givenName         = $firstName
                surname           = $lastName
            }
            if (-not $useTap) {
                $body['passwordProfile'] = [ordered]@{ forceChangePasswordNextSignIn = $forceChange; password = $password }
            }
            $optional = @{
                jobTitle = $jobTitle; department = $departmentName
                usageLocation = $usageCode; officeLocation = $locOffice; companyName = $locCompany
                streetAddress = $locStreet; city = $locCity; state = $locState
                postalCode = $locPostal; country = $locCountry; preferredLanguage = $locLanguage
            }
            foreach ($k in $optional.Keys) { if (-not [string]::IsNullOrWhiteSpace([string]$optional[$k])) { $body[$k] = [string]$optional[$k] } }
            if (-not [string]::IsNullOrWhiteSpace($locPhone)) { $body['businessPhones'] = @($locPhone) }
            $bodyJson = $body | ConvertTo-Json -Depth 8 -Compress

            $createTitle = ('Create user account "{0}" ({1})' -f $displayName, $expectedUpn)
            $sw = [System.Diagnostics.Stopwatch]::StartNew()
            try {
                # The request body is intentionally never logged: it can contain the temporary password.
                $created = Invoke-OnboardGraphRequest -Method POST -Uri '/users' -Body $bodyJson -ContentType 'application/json' -OutputType PSObject -ErrorAction Stop
                $sw.Stop()
                $createdId = ''
                try { $createdId = [string]$created.id } catch { $createdId = '' }
                if ([string]::IsNullOrWhiteSpace($createdId)) { throw 'Microsoft Graph returned a success response without a user id.' }
                $createdUpn = $expectedUpn
                try { if ($created.userPrincipalName) { $createdUpn = [string]$created.userPrincipalName } } catch { }
                $createdUser = [pscustomobject]@{
                    Id                = $createdId
                    DisplayName       = $displayName
                    UserPrincipalName = $createdUpn
                    MailNickname      = $localPart
                }
                $state.UserId = $createdId
                $state.CreatedUser = $createdUser
                $steps.Add((New-OnboardStepResult -Key 'create' -Title $createTitle -Status 'Success' -Message ('Created user {0} in Entra ID.' -f $createdUpn) -DurationMs ([int]$sw.ElapsedMilliseconds) -Label 'User created successfully'))
                Write-OnboardLog 'OK' 'Onboarding' ('User created: {0} <{1}> (object id {2}).' -f $displayName, $createdUpn, $createdId)
            } catch {
                $sw.Stop()
                $details = Get-OnboardFailureDetails -ErrorRecord $_
                $steps.Add((New-OnboardStepResult -Key 'create' -Title $createTitle -Status 'Failed' -Message $details.Message -DurationMs ([int]$sw.ElapsedMilliseconds) -Label 'User creation failed' -ErrorCode $details.Code -Remediation $details.Remediation))
                [void]$failedKeys.Add('create')
                $errors.Add(('Create user failed: {0}' -f $details.FailureText))
                Write-OnboardLog 'ERROR' 'Onboarding' ('Create user failed: {0}' -f $details.FailureText)
                $fatal = $true
            }

            if (-not $fatal -and $null -ne $createdUser) {
                Invoke-OnboardPostCreateSteps -State $state
                $preWebhookOutcome = $(if ($errors.Count -eq 0 -and $failedKeys.Count -eq 0) { 'Created' } else { 'CreatedWithWarnings' })

                # ---- Optional completion webhook ---------------------------------------------------
                if ($webhookActive) {
                    $eventName = if ($preWebhookOutcome -eq 'Created') { 'onboarding.completed' } else { 'onboarding.created_with_warnings' }
                    $hookTitle = 'Notify approval webhook ({0})' -f $eventName
                    $hookRes = Invoke-OnboardWebhookNotify -State $state -EventName $eventName -Outcome $preWebhookOutcome
                    if ($hookRes.Ok) {
                        $steps.Add((New-OnboardStepResult -Key 'webhook:completed' -Title $hookTitle -Status 'Success' -Message 'Completion webhook delivered.' -Label 'Completion webhook delivered'))
                    } else {
                        $steps.Add((New-OnboardStepResult -Key 'webhook:completed' -Title $hookTitle -Status 'Failed' -Message ([string]$hookRes.Error) -Label 'Completion webhook failed'))
                        [void]$failedKeys.Add('webhook:completed')
                        $warnings.Add(('Completion webhook failed: {0}' -f [string]$hookRes.Error))
                    }
                }

                $Sync.CreatedCount = [int]$Sync.CreatedCount + 1
                if ($errors.Count -eq 0 -and $failedKeys.Count -eq 0) {
                    $result.Outcome = 'Created'
                    Write-OnboardLog 'OK' 'Onboarding' ('Onboarding completed successfully for {0} <{1}>.' -f $displayName, $expectedUpn)
                } else {
                    $result.Outcome = 'CreatedWithWarnings'
                    $warnings.Add('The user was created, but one or more follow-up steps failed. The account was NOT deleted automatically; review the failed steps and use Resume failed steps or fix them in Microsoft 365.')
                    Write-OnboardLog 'WARN' 'Onboarding' ('User {0} <{1}> was created, but {2} follow-up step(s) failed. The account was not deleted automatically.' -f $displayName, $expectedUpn, [Math]::Max($errors.Count, $failedKeys.Count))
                }
            } else {
                $result.Outcome = 'Failed'
                if ($webhookActive) {
                    $eventName = 'onboarding.failed'
                    $hookRes = Invoke-OnboardWebhookNotify -State $state -EventName $eventName -Outcome 'Failed'
                    if ($hookRes.Ok) {
                        $steps.Add((New-OnboardStepResult -Key 'webhook:completed' -Title 'Notify approval webhook (onboarding.failed)' -Status 'Success' -Message 'Failure webhook delivered.' -Label 'Failure webhook delivered'))
                    } else {
                        $steps.Add((New-OnboardStepResult -Key 'webhook:completed' -Title 'Notify approval webhook (onboarding.failed)' -Status 'Failed' -Message ([string]$hookRes.Error) -Label 'Failure webhook failed'))
                        $warnings.Add(('Failure webhook failed: {0}' -f [string]$hookRes.Error))
                    }
                }
                Write-OnboardLog 'ERROR' 'Onboarding' ('Onboarding failed before any user was created for {0} <{1}>.' -f $displayName, $expectedUpn)
            }
        }
    } catch {
        $fatal = $true
        $msg = Get-OnboardErrorText $_
        $already = $false
        foreach ($e in $errors) { if ([string]$e -eq $msg) { $already = $true; break } }
        if (-not $already) { $errors.Add($msg) }
        if ($null -eq $createdUser) {
            $result.Outcome = 'Failed'
            Write-OnboardLog 'ERROR' 'Onboarding' ('Validation failed before creating a user: {0}' -f $msg)
        } else {
            $result.Outcome = 'CreatedWithWarnings'
            $warning = 'A post-create failure occurred. The account was NOT deleted automatically.'
            if ($warnings -notcontains $warning) { $warnings.Add($warning) }
            Write-OnboardLog 'ERROR' 'Onboarding' ('Post-create error: {0}' -f $msg)
        }
    }

    if ($null -ne $createdUser -and $null -ne $state.Tap -and $state.Tap.Created) {
        $result.TemporaryAccessPass = [ordered]@{
            Value           = [string]$state.Tap.Value
            LifetimeMinutes = [int]$state.Tap.LifetimeMinutes
            OneTimeUse      = [bool]$state.Tap.OneTimeUse
            CreatedAt       = [string]$state.Tap.CreatedAt
        }
    }
    $result.Steps = @($steps)
    $result.Errors = @($errors)
    $result.Warnings = @($warnings)
    $result.CreatedUser = $createdUser
    $result.CompletedAt = (Get-Date).ToString('o')

    Write-OnboardRunResultSummary -Sync $Sync -Result $result -Config $config

    if ($Sync) {
        $Sync.LastResult = $result
        if ($result.Outcome -eq 'Failed') { $Sync.LastError = ($errors -join ' | ') } else { $Sync.LastError = $null }
        $Sync.Status = 'Ready.'
    }
    return $result
}

function Invoke-OnboardResume {
    <#
        Re-runs only the failed follow-up steps of the most recent live run that created a user.
        Uses the created user id and resolved access stored on Sync.LastResult; no user or password
        is created. A Temporary Access Pass is only issued when the failed TAP step itself is
        resumed, and its value is shown once in the resume result. Returns a result object like
        Invoke-OnboardCreate, or throws when there is nothing to resume.
    #>
    [CmdletBinding()]
    param([hashtable]$Sync)
    if ($null -eq $Sync) { throw 'Microsoft Graph session state is not available.' }
    $last = $null
    try { $last = $Sync.LastResult } catch { $last = $null }
    if ($null -eq $last) { throw 'There is no previous run to resume.' }
    $lastUser = $null
    try { $lastUser = $last.CreatedUser } catch { $lastUser = $null }
    if ($null -eq $lastUser -or [string]::IsNullOrWhiteSpace([string]$lastUser.Id)) { throw 'The last run did not create a user, so there are no follow-up steps to resume.' }
    $lastOutcome = [string]$last.Outcome
    if ($lastOutcome -eq 'Created') { throw 'The last run completed successfully; there are no failed steps to resume.' }
    $failedKeys = [System.Collections.Generic.List[string]]::new()
    $succeededKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($st in @($last.Steps)) {
        if ($null -eq $st) { continue }
        $k = [string]$st.Key
        if ([string]$st.Status -eq 'Failed') { if (-not $failedKeys.Contains($k)) { $failedKeys.Add($k) } }
        elseif ([string]$st.Status -eq 'Success') { [void]$succeededKeys.Add($k) }
    }
    if ($failedKeys.Count -eq 0) { throw 'The last run has no failed steps to resume.' }
    $runKeys = [System.Collections.Generic.List[string]]::new()
    $hasWebhookFailure = $false
    foreach ($k in $failedKeys) {
        if ($k -eq 'webhook:completed' -or $k -eq 'webhook:requested') { $hasWebhookFailure = $true; continue }
        if ($k -eq 'create') { continue }
        if ($k -eq 'manager' -or $k -eq 'licenses' -or $k -eq 'lifecycle' -or $k -eq 'tap' -or $k -eq 'verify' -or $k.StartsWith('group:')) { $runKeys.Add($k) }
    }
    if ($runKeys.Count -eq 0 -and -not $hasWebhookFailure) { throw 'The last run has no resumable failed steps.' }

    $script:Sync = $Sync
    $config = $null
    if ($Sync.Config) { $config = $Sync.Config }
    $runId = '{0}-{1}' -f (Get-Date).ToString('yyyyMMdd_HHmmss'), ([guid]::NewGuid().ToString('N').Substring(0, 8))
    $startedAt = (Get-Date).ToString('o')
    $steps = [System.Collections.Generic.List[object]]::new()
    $errors = [System.Collections.Generic.List[string]]::new()
    $warnings = [System.Collections.Generic.List[string]]::new()
    $failedSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $operatorAccount = ''
    if ($Sync.GraphAccount) { $operatorAccount = [string]$Sync.GraphAccount }
    $tenantId = ''
    if ($Sync.GraphTenantId) { $tenantId = [string]$Sync.GraphTenantId }
    $lastRequest = $last.Request
    $expectedUpn = ''
    if ($null -ne $lastRequest) { $expectedUpn = [string]$lastRequest.UserPrincipalName }
    if ([string]::IsNullOrWhiteSpace($expectedUpn)) { $expectedUpn = [string]$lastUser.UserPrincipalName }
    $displayName = [string]$lastUser.DisplayName

    # Switch to a per-user run log named after the resumed user (same scheme as creation).
    $runLogUser = ''
    try { if ($null -ne $lastRequest) { $runLogUser = [string]$lastRequest.MailNickname } } catch { $runLogUser = '' }
    if ([string]::IsNullOrWhiteSpace($runLogUser) -and $expectedUpn -match '^([^@]+)@') { $runLogUser = $Matches[1] }
    if ([string]::IsNullOrWhiteSpace($runLogUser)) { try { $runLogUser = [string]$lastUser.MailNickname } catch { $runLogUser = '' } }
    $artifactBasePath = ''
    try {
        $artifactBasePath = Switch-OnboardRunLog -Sync $Sync -UserName $runLogUser -Note ('Per-user resume run log for {0} (resumed from {1}).' -f $expectedUpn, [string]$last.RunId)
    } catch {
        $warnings.Add(('The per-user run log could not be created: {0}' -f (Get-OnboardErrorText $_)))
    }

    $result = [pscustomobject]@{
        RunId               = $runId
        StartedAt           = $startedAt
        CompletedAt         = $null
        Outcome             = 'Failed'
        Mode                = 'Resume'
        DryRun              = $false
        OperatorAccount     = $operatorAccount
        TenantId            = $tenantId
        Request             = $lastRequest
        CreatedUser         = $lastUser
        TemporaryAccessPass = $null
        Steps               = @()
        Errors              = @()
        Warnings            = @()
        SummaryPath         = $null
        ArtifactBasePath    = $artifactBasePath
        ResumedFromRunId    = [string]$last.RunId
        ResumedStepKeys     = @($runKeys)
        LogFile             = $(if ($Sync) { [string]$Sync.LogFile } else { '' })
    }

    # Rebuild the resolved access selections from the previous result.
    $selectedLicenses = [System.Collections.Generic.List[object]]::new()
    $selectedGroups = [System.Collections.Generic.List[object]]::new()
    if ($null -ne $lastRequest) {
        foreach ($l in @($lastRequest.Licenses)) {
            if ($null -eq $l) { continue }
            $selectedLicenses.Add([pscustomobject]@{ Key = [string]$l.Key; DisplayName = [string]$l.DisplayName; SkuPartNumber = [string]$l.SkuPartNumber; SkuId = [string]$l.SkuId; DisabledPlans = @($l.DisabledPlans); Source = 'resume' })
        }
        foreach ($g in @($lastRequest.Groups)) {
            if ($null -eq $g) { continue }
            $selectedGroups.Add([pscustomobject]@{ Key = [string]$g.Key; Id = [string]$g.Id; DisplayName = [string]$g.DisplayName; DisabledPlans = @() })
        }
    }
    # If an older summary did not include SkuId, resolve it from the derived tenant catalog.
    $needCatalog = $false
    foreach ($l in $selectedLicenses) { if ([string]::IsNullOrWhiteSpace([string]$l.SkuId)) { $needCatalog = $true } }
    if ($needCatalog) {
        $catalog = @(Get-OnboardAvailableLicenses -Config $config -Sync $Sync)
        foreach ($l in $selectedLicenses) {
            if (-not [string]::IsNullOrWhiteSpace([string]$l.SkuId)) { continue }
            $entry = Get-OnboardCatalogLicense -Catalog $catalog -Key ([string]$l.Key)
            if ($null -ne $entry) { $l.SkuId = [string]$entry.SkuId; if ([string]::IsNullOrWhiteSpace([string]$l.SkuPartNumber)) { $l.SkuPartNumber = [string]$entry.SkuPartNumber } }
        }
    }

    $manager = $null
    $managerId = ''
    if ($null -ne $lastRequest -and $null -ne $lastRequest.Manager) {
        $manager = $lastRequest.Manager
        $managerId = [string]$lastRequest.Manager.Id
    }

    $tap = $null
    if ($null -ne $lastRequest -and $null -ne $lastRequest.UseTemporaryAccessPass -and [bool]$lastRequest.UseTemporaryAccessPass) {
        $tap = [pscustomobject]@{ LifetimeMinutes = [int]$lastRequest.TemporaryAccessPassLifetimeMinutes; OneTimeUse = [bool]$lastRequest.TemporaryAccessPassOneTimeUse; Value = ''; Created = $false; CreatedAt = $null }
    }

    $lifecycleAttributes = $null
    if ($null -ne $lastRequest) {
        $attrs = [ordered]@{}
        $eid = ''; $etype = ''; $ehire = ''; $eleave = ''; $mphone = ''; $mails = @(); $showAddr = $true
        try { $eid = [string]$lastRequest.EmployeeId } catch { }
        try { $etype = [string]$lastRequest.EmployeeType } catch { }
        try { $ehire = [string]$lastRequest.EmployeeHireDate } catch { }
        try { $eleave = [string]$lastRequest.EmployeeLeaveDateTime } catch { }
        try { $mphone = [string]$lastRequest.MobilePhone } catch { }
        try { $mails = @($lastRequest.OtherMails | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }) } catch { $mails = @() }
        try { if ($null -ne $lastRequest.ShowInAddressList) { $showAddr = [bool]$lastRequest.ShowInAddressList } } catch { }
        if (-not [string]::IsNullOrWhiteSpace($eid)) { $attrs['employeeId'] = $eid }
        if (-not [string]::IsNullOrWhiteSpace($etype)) { $attrs['employeeType'] = $etype }
        if (-not [string]::IsNullOrWhiteSpace($ehire)) { $attrs['employeeHireDate'] = $ehire }
        if (-not [string]::IsNullOrWhiteSpace($eleave)) { $attrs['employeeLeaveDateTime'] = $eleave }
        if (-not [string]::IsNullOrWhiteSpace($mphone)) { $attrs['mobilePhone'] = $mphone }
        if ($mails.Count -gt 0) { $attrs['otherMails'] = @($mails) }
        if ($attrs.Count -gt 0 -or -not $showAddr) { $attrs['showInAddressList'] = [bool]$showAddr; $lifecycleAttributes = $attrs }
    }

    $state = @{
        Sync = $Sync; Config = $config; RunId = $runId; Result = $result; SafeRequest = $lastRequest
        Mode = 'Resume'; OperatorAccount = $operatorAccount; TenantId = $tenantId
        Steps = $steps; Errors = $errors; Warnings = $warnings; FailedStepKeys = $failedSet
        PlanText = ''; SelectedLicenses = @($selectedLicenses); SelectedGroups = @($selectedGroups)
        Manager = $manager; ManagerId = $managerId; UserId = [string]$lastUser.Id; ExpectedUpn = $expectedUpn
        DisplayName = $displayName; LifecycleAttributes = $lifecycleAttributes; Tap = $tap
        TicketReference = $(if ($null -ne $lastRequest) { [string]$lastRequest.TicketReference } else { '' })
        CreatedUser = $lastUser; RunKeys = @($runKeys)
    }

    Write-OnboardLog 'PLAN' 'Resume' ('Resuming run {0} for {1} <{2}> (new run {3}); steps: {4}.' -f [string]$last.RunId, $displayName, $expectedUpn, $runId, (@($runKeys) -join ', '))
    try {
        if ($runKeys.Count -gt 0) { Invoke-OnboardPostCreateSteps -State $state }
        $preOutcome = $(if ($errors.Count -eq 0 -and $failedSet.Count -eq 0) { 'Created' } else { 'CreatedWithWarnings' })
        $hook = Get-OnboardWebhookConfig -Config $config
        $webhookActive = ($null -ne $hook -and [bool]$hook.enabled -and -not [string]::IsNullOrWhiteSpace([string]$hook.url))
        if ($webhookActive) {
            $eventName = if ($preOutcome -eq 'Created') { 'onboarding.completed' } else { 'onboarding.created_with_warnings' }
            $hookTitle = 'Notify approval webhook ({0})' -f $eventName
            $hookRes = Invoke-OnboardWebhookNotify -State $state -EventName $eventName -Outcome $preOutcome
            if ($hookRes.Ok) {
                $steps.Add((New-OnboardStepResult -Key 'webhook:completed' -Title $hookTitle -Status 'Success' -Message 'Completion webhook delivered after resume.' -Label 'Completion webhook delivered'))
            } else {
                $steps.Add((New-OnboardStepResult -Key 'webhook:completed' -Title $hookTitle -Status 'Failed' -Message ([string]$hookRes.Error) -Label 'Completion webhook failed'))
                [void]$failedSet.Add('webhook:completed')
                $warnings.Add(('Completion webhook failed: {0}' -f [string]$hookRes.Error))
            }
        }
        if ($errors.Count -eq 0 -and $failedSet.Count -eq 0) {
            $result.Outcome = 'Created'
            Write-OnboardLog 'OK' 'Resume' ('All previously failed steps completed for {0} <{1}>.' -f $displayName, $expectedUpn)
        } else {
            $result.Outcome = 'CreatedWithWarnings'
            $warnings.Add('Resume completed with one or more failed steps still outstanding. The account was NOT deleted automatically; review the failed steps and retry again.')
            Write-OnboardLog 'WARN' 'Resume' ('Resume finished for {0} <{1}> with {2} outstanding failure(s).' -f $displayName, $expectedUpn, [Math]::Max($errors.Count, $failedSet.Count))
        }
    } catch {
        $msg = Get-OnboardErrorText $_
        $errors.Add($msg)
        $result.Outcome = 'CreatedWithWarnings'
        $warnings.Add('Resume stopped because of an unexpected error. The account was NOT deleted automatically.')
        Write-OnboardLog 'ERROR' 'Resume' ('Resume failed: {0}' -f $msg)
    }

    if ($null -ne $state.Tap -and $state.Tap.Created) {
        $result.TemporaryAccessPass = [ordered]@{
            Value           = [string]$state.Tap.Value
            LifetimeMinutes = [int]$state.Tap.LifetimeMinutes
            OneTimeUse      = [bool]$state.Tap.OneTimeUse
            CreatedAt       = [string]$state.Tap.CreatedAt
        }
    }
    $result.Steps = @($steps)
    $result.Errors = @($errors)
    $result.Warnings = @($warnings)
    $result.CompletedAt = (Get-Date).ToString('o')
    Write-OnboardRunResultSummary -Sync $Sync -Result $result -Config $config
    $Sync.LastResult = $result
    if ($result.Outcome -eq 'Failed') { $Sync.LastError = ($errors -join ' | ') } else { $Sync.LastError = $null }
    $Sync.Status = 'Ready.'
    return $result
}

function Get-OnboardUserPermissionSnapshot {
    <#
        Read-only worker: captures a user's current direct licenses (with disabled plans), direct
        group memberships (with dynamic, synced and role-assignable flags) and manager as a
        permissions snapshot object that can be exported to JSON and restored later.
    #>
    [CmdletBinding()]
    param([hashtable]$Sync, [Parameter(Mandatory)][AllowEmptyString()][string]$Upn)
    if ($null -eq $Sync -or $null -eq $Sync.Config) { throw 'Configuration is not loaded in the worker.' }
    if (-not $Sync.GraphConnected) { throw 'Microsoft Graph is not connected.' }
    $upn = ([string]$Upn).Trim()
    if ([string]::IsNullOrWhiteSpace($upn)) { throw 'Enter the user principal name (UPN) of the user whose permissions should be exported.' }
    if ($upn -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { throw ('"{0}" is not a valid user principal name (UPN).' -f $upn) }

    $user = Invoke-OnboardGraphRequest -Method GET -Uri ('/users/{0}?$select=id,displayName,userPrincipalName,mailNickname,accountEnabled' -f [uri]::EscapeDataString($upn)) -OutputType PSObject -ErrorAction Stop
    if ($null -eq $user -or [string]::IsNullOrWhiteSpace([string]$user.id)) { throw ('User "{0}" was not found in the tenant.' -f $upn) }
    $userId = [string]$user.id

    $licenses = [System.Collections.Generic.List[object]]::new()
    $seenLic = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $details = @(Get-OnboardGraphCollection -Uri ('/users/{0}/licenseDetails' -f [uri]::EscapeDataString($userId)))
    foreach ($d in @($details)) {
        if ($null -eq $d) { continue }
        $skuId = [string]$d.skuId
        $spn = [string]$d.skuPartNumber
        if ([string]::IsNullOrWhiteSpace($skuId) -and [string]::IsNullOrWhiteSpace($spn)) { continue }
        $dedupe = if (-not [string]::IsNullOrWhiteSpace($skuId)) { 'id:' + $skuId } else { 'spn:' + $spn }
        if (-not $seenLic.Add($dedupe)) { continue }
        $disabled = [System.Collections.Generic.List[string]]::new()
        foreach ($p in @($d.disabledPlans)) {
            if ($null -eq $p) { continue }
            $pt = ([string]$p).Trim()
            if ([string]::IsNullOrWhiteSpace($pt)) { continue }
            if (-not $disabled.Contains($pt)) { $disabled.Add($pt) }
        }
        $licenses.Add([pscustomobject]@{
                skuId         = $skuId
                skuPartNumber = $spn
                disabledPlans = @($disabled)
            })
    }

    $groups = [System.Collections.Generic.List[object]]::new()
    $seenGroups = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $select = 'id,displayName,groupTypes,membershipRule,onPremisesSyncEnabled,isAssignableToRole'
    $memberOf = @()
    try {
        $memberOf = @(Get-OnboardGraphCollection -Uri ('/users/{0}/memberOf/microsoft.graph.group?$select={1}' -f [uri]::EscapeDataString($userId), $select))
    } catch {
        $memberOf = @(Get-OnboardGraphCollection -Uri ('/users/{0}/memberOf/microsoft.graph.group?$select=id,displayName' -f [uri]::EscapeDataString($userId)))
    }
    foreach ($g in @($memberOf)) {
        if ($null -eq $g) { continue }
        $gid = [string]$g.id
        if ([string]::IsNullOrWhiteSpace($gid)) { continue }
        if (-not $seenGroups.Add($gid)) { continue }
        $info = $g
        $types = @()
        try { $types = @($info.groupTypes) } catch { $types = @() }
        $rule = ''
        try { if ($info.membershipRule) { $rule = [string]$info.membershipRule } } catch { $rule = '' }
        $syncRaw = $null
        try { $syncRaw = $info.onPremisesSyncEnabled } catch { $syncRaw = $null }
        $roleRaw = $null
        try { $roleRaw = $info.isAssignableToRole } catch { $roleRaw = $null }
        $needsLookup = $false
        try {
            $needsLookup = ($null -eq $info.PSObject.Properties['groupTypes']) -or ($null -eq $info.PSObject.Properties['onPremisesSyncEnabled']) -or ($null -eq $info.PSObject.Properties['isAssignableToRole'])
        } catch { $needsLookup = $false }
        if ($needsLookup) {
            try {
                $full = Invoke-OnboardGraphRequest -Method GET -Uri ('/groups/{0}?$select={1}' -f [uri]::EscapeDataString($gid), $select) -OutputType PSObject -ErrorAction Stop
                if ($null -ne $full) {
                    try { $types = @($full.groupTypes) } catch { }
                    try { if ($full.membershipRule) { $rule = [string]$full.membershipRule } } catch { }
                    try { $syncRaw = $full.onPremisesSyncEnabled } catch { }
                    try { $roleRaw = $full.isAssignableToRole } catch { }
                }
            } catch { }
        }
        $isDynamic = (($types -contains 'DynamicMembership') -or (-not [string]::IsNullOrWhiteSpace($rule)))
        $isSynced = ($null -ne $syncRaw -and [bool]$syncRaw)
        $isRole = ($roleRaw -eq $true)
        $displayName = if ($g.displayName) { [string]$g.displayName } else { $gid }
        $groups.Add([pscustomobject]@{
                id               = $gid
                displayName      = $displayName
                isDynamic        = [bool]$isDynamic
                isSynced         = [bool]$isSynced
                isRoleAssignable = [bool]$isRole
            })
    }

    $manager = $null
    try {
        $mgr = Invoke-OnboardGraphRequest -Method GET -Uri ('/users/{0}/manager?$select=id,displayName,userPrincipalName' -f [uri]::EscapeDataString($userId)) -OutputType PSObject -ErrorAction Stop
        if ($null -ne $mgr -and -not [string]::IsNullOrWhiteSpace([string]$mgr.id)) {
            $manager = [pscustomobject]@{
                id                = [string]$mgr.id
                displayName       = [string]$mgr.displayName
                userPrincipalName = [string]$mgr.userPrincipalName
            }
        }
    } catch { $manager = $null }

    $exported = [pscustomobject]@{
        Tool        = 'M365-Onboarding-GUI'
        ToolVersion = [string]$script:ToolVersion
        ExportedAt  = (Get-Date).ToString('o')
        User        = [pscustomobject]@{
            id                = $userId
            displayName       = [string]$user.displayName
            userPrincipalName = [string]$user.userPrincipalName
            mailNickname      = [string]$user.mailNickname
            accountEnabled    = [bool]$user.accountEnabled
        }
        Licenses    = @($licenses)
        Groups      = @($groups)
        Manager     = $manager
    }
    Write-OnboardLog 'OK' 'Restore' ('Permissions snapshot exported for {0} <{1}>: {2} direct license(s), {3} direct group(s), manager: {4}.' -f [string]$user.displayName, [string]$user.userPrincipalName, @($licenses).Count, @($groups).Count, $(if ($null -ne $manager) { [string]$manager.displayName } else { 'none' }))
    return $exported
}

function Invoke-OnboardUserRestore {
    <#
        Worker: restores an existing user's account-enabled state (when the snapshot shows the
        account enabled), direct licenses with their disabled plans, direct group memberships and
        manager from a validated permissions snapshot or from the JSON saved by a completed
        user-creation run (mapped to the same snapshot shape). Dry-run performs read-only lookups and
        returns the plan without any Graph write. Live runs require the confirmation typed in the
        Restore tab. Continues over individual item failures and reports Restored,
        RestoredWithWarnings, DryRun or Failed. Never logs secrets.
    #>
    [CmdletBinding()]
    param([hashtable]$Sync, [Parameter(Mandatory)][hashtable]$Request)

    $script:Sync = $Sync
    $runId = '{0}-{1}' -f (Get-Date).ToString('yyyyMMdd_HHmmss'), ([guid]::NewGuid().ToString('N').Substring(0, 8))
    $startedAt = (Get-Date).ToString('o')
    $steps = [System.Collections.Generic.List[object]]::new()
    $errors = [System.Collections.Generic.List[string]]::new()
    $warnings = [System.Collections.Generic.List[string]]::new()

    $config = $null
    if ($Sync -and $Sync.Config) { $config = $Sync.Config }
    $operatorAccount = ''
    if ($Sync -and $Sync.GraphAccount) { $operatorAccount = [string]$Sync.GraphAccount }
    $tenantId = ''
    if ($Sync -and $Sync.GraphTenantId) { $tenantId = [string]$Sync.GraphTenantId }
    $dryRun = ConvertTo-OnboardBoolean $Request['DryRun'] $true
    $targetUpnInput = (ConvertTo-OnboardText $Request['TargetUpn']).ToLowerInvariant()
    $snapshotJson = ''
    try { $snapshotJson = [string]$Request['SnapshotJson'] } catch { $snapshotJson = '' }

    $parsed = ConvertFrom-OnboardRestoreSnapshot -Json $snapshotJson
    $snapshot = $null
    $snapshotError = $null
    if ([bool]$parsed.Ok) { $snapshot = $parsed.Snapshot } else { $snapshotError = [string]$parsed.Error }

    $targetUpn = $targetUpnInput
    if ([string]::IsNullOrWhiteSpace($targetUpn) -and $null -ne $snapshot) { $targetUpn = ([string]$snapshot.User.UserPrincipalName).ToLowerInvariant() }

    $runLogUser = ''
    if ($targetUpn -match '^([^@]+)@') { $runLogUser = $Matches[1] }
    if ([string]::IsNullOrWhiteSpace($runLogUser) -and $null -ne $snapshot) { $runLogUser = [string]$snapshot.User.MailNickname }
    if ([string]::IsNullOrWhiteSpace($runLogUser)) { $runLogUser = $targetUpnInput }

    $artifactBasePath = ''
    try {
        $note = 'Per-user permission restore run log for {0} (mode: {1}).' -f $(if ($targetUpn) { $targetUpn } else { 'unknown user' }), $(if ($dryRun) { 'DryRun' } else { 'Live' })
        $artifactBasePath = Switch-OnboardRunLog -Sync $Sync -UserName $runLogUser -Note $note
    } catch {
        $warnings.Add(('The per-user run log could not be created: {0}' -f (Get-OnboardErrorText $_)))
    }

    $result = [pscustomobject]@{
        RunId            = $runId
        StartedAt        = $startedAt
        CompletedAt      = $null
        Outcome          = 'Failed'
        Mode             = $(if ($dryRun) { 'DryRun' } else { 'Live' })
        DryRun           = $dryRun
        OperatorAccount  = $operatorAccount
        TenantId         = $tenantId
        Request          = [pscustomobject]@{
            Action                    = 'RestorePermissions'
            TargetUserPrincipalName   = $targetUpn
            TargetDisplayName         = ''
            SnapshotUserPrincipalName = $(if ($null -ne $snapshot) { [string]$snapshot.User.UserPrincipalName } else { '' })
            SnapshotMailNickname      = $(if ($null -ne $snapshot) { [string]$snapshot.User.MailNickname } else { '' })
            SnapshotExportedAt        = $(if ($null -ne $snapshot) { [string]$snapshot.ExportedAt } else { '' })
            SnapshotTool              = $(if ($null -ne $snapshot) { [string]$snapshot.Tool } else { '' })
            SnapshotToolVersion       = $(if ($null -ne $snapshot) { [string]$snapshot.ToolVersion } else { '' })
            SnapshotSource            = $(if ($null -ne $snapshot) { [string]$snapshot.Source } else { '' })
            SnapshotOutcome           = $(if ($null -ne $snapshot) { [string]$snapshot.SourceOutcome } else { '' })
            SnapshotRunId             = $(if ($null -ne $snapshot) { [string]$snapshot.SourceRunId } else { '' })
            Licenses                  = $(if ($null -ne $snapshot) { @($snapshot.Licenses | ForEach-Object { [ordered]@{ skuId = [string]$_.SkuId; skuPartNumber = [string]$_.SkuPartNumber; disabledPlans = @($_.DisabledPlans) } }) } else { @() })
            Groups                    = $(if ($null -ne $snapshot) { @($snapshot.Groups | ForEach-Object { [ordered]@{ id = [string]$_.Id; displayName = [string]$_.DisplayName } }) } else { @() })
            Manager                   = $(if ($null -ne $snapshot -and $null -ne $snapshot.Manager) { [ordered]@{ id = [string]$snapshot.Manager.Id; displayName = [string]$snapshot.Manager.DisplayName; userPrincipalName = [string]$snapshot.Manager.UserPrincipalName } } else { $null })
        }
        TargetUser       = $null
        Steps            = @()
        Errors           = @()
        Warnings         = @()
        SummaryPath      = $null
        ArtifactBasePath = $artifactBasePath
        LogFile          = $(if ($Sync) { [string]$Sync.LogFile } else { '' })
    }

    $fatalError = $false
    $actions = @()
    try {
        if ($null -ne $snapshotError) { throw $snapshotError }
        if ($null -eq $snapshot) { throw 'The permissions snapshot could not be read.' }
        if ($null -eq $config) { throw 'Configuration is not loaded in the worker.' }
        if (-not $Sync -or -not $Sync.GraphConnected) { throw 'Microsoft Graph is not connected.' }
        if ($Sync.Tenant -eq $null -or -not $Sync.Tenant.Loaded) { throw 'Tenant inventory is not loaded. Reconnect to Microsoft Graph.' }
        $permissionProfile = Get-OnboardPermissionProfile -Config $config
        if ($permissionProfile -eq 'readonly') {
            throw 'The permission profile is read-only (options.permissionProfile = readonly); permission restore is disabled. Set options.permissionProfile to "provisioning" in onboarding.config.json, reload the configuration, then Disconnect and Connect again.'
        }
        $requiredScopeList = [System.Collections.Generic.List[string]]::new()
        foreach ($scopeName in @(Get-OnboardRequiredScopes -Config $config -Profile $permissionProfile)) {
            if (-not [string]::IsNullOrWhiteSpace([string]$scopeName) -and -not $requiredScopeList.Contains([string]$scopeName)) { $requiredScopeList.Add([string]$scopeName) }
        }
        # Restoring group memberships needs GroupMember.ReadWrite.All even when the configuration lists no groups.
        $mayAddGroups = (@($snapshot.Groups | Where-Object { $null -ne $_ -and -not [bool]$_.Dynamic -and -not [bool]$_.Synced -and -not [bool]$_.RoleAssignable }).Count -gt 0)
        if ($mayAddGroups -and -not $requiredScopeList.Contains('GroupMember.ReadWrite.All')) { $requiredScopeList.Add('GroupMember.ReadWrite.All') }
        $requiredScopes = @($requiredScopeList)
        $granted = @($Sync.GraphScopes)
        $missing = @($requiredScopes | Where-Object { $granted -notcontains $_ })
        if ($missing.Count -gt 0) { throw ('The Microsoft Graph session is missing required scope(s): {0}. Disconnect and reconnect. If GroupMember.ReadWrite.All is listed, add the groups to restore under "groups" in onboarding.config.json, reload the configuration, then reconnect.' -f ($missing -join ', ')) }
        if ([string]::IsNullOrWhiteSpace($targetUpn) -or $targetUpn -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { throw ('"{0}" is not a valid target user principal name (UPN).' -f $targetUpn) }
        if (-not $dryRun -and [bool]$config.safety.requireTypedConfirmation) {
            $typed = ''
            try { $typed = [string]$Request['Confirmation'] } catch { $typed = '' }
            if ($typed -cne $targetUpn) { throw 'Live permission restore requires the target UPN to be typed exactly in the confirmation dialog.' }
        }

        Write-OnboardLog 'PLAN' 'Restore' ('Starting permission restore for {0} (run {1}; mode: {2}).' -f $targetUpn, $runId, $result.Mode)

        # ---- Resolve the target user (read-only) -------------------------------------------------------
        $user = Invoke-OnboardGraphRequest -Method GET -Uri ('/users/{0}?$select=id,displayName,userPrincipalName,mailNickname,accountEnabled' -f [uri]::EscapeDataString($targetUpn)) -OutputType PSObject -ErrorAction Stop
        if ($null -eq $user -or [string]::IsNullOrWhiteSpace([string]$user.id)) { throw ('Target user "{0}" was not found in the tenant.' -f $targetUpn) }
        $userId = [string]$user.id
        $targetDisplay = if ($user.displayName) { [string]$user.displayName } else { $targetUpn }
        $targetActualUpn = if ($user.userPrincipalName) { [string]$user.userPrincipalName } else { $targetUpn }
        $result.TargetUser = [pscustomobject]@{
            Id                = $userId
            DisplayName       = $targetDisplay
            UserPrincipalName = $targetActualUpn
            MailNickname      = [string]$user.mailNickname
            AccountEnabled    = [bool]$user.accountEnabled
        }
        $result.Request.TargetDisplayName = $targetDisplay

        # ---- Read the current tenant state (read-only) -------------------------------------------------
        $currentLicenses = @(Get-OnboardGraphCollection -Uri ('/users/{0}/licenseDetails' -f [uri]::EscapeDataString($userId)))
        $currentGroupIds = [System.Collections.Generic.List[string]]::new()
        try {
            $memberOf = @(Get-OnboardGraphCollection -Uri ('/users/{0}/memberOf/microsoft.graph.group?$select=id,displayName' -f [uri]::EscapeDataString($userId)))
            foreach ($m in @($memberOf)) {
                if ($null -ne $m -and -not [string]::IsNullOrWhiteSpace([string]$m.id)) {
                    $mid = [string]$m.id
                    if (-not $currentGroupIds.Contains($mid)) { $currentGroupIds.Add($mid) }
                }
            }
        } catch {
            $warnings.Add(('The current group memberships of {0} could not be read ({1}); missing memberships are still restored.' -f $targetActualUpn, (Get-OnboardErrorText $_)))
        }
        $currentManagerId = ''
        try {
            $curMgr = Invoke-OnboardGraphRequest -Method GET -Uri ('/users/{0}/manager?$select=id,displayName,userPrincipalName' -f [uri]::EscapeDataString($userId)) -OutputType PSObject -ErrorAction Stop
            if ($null -ne $curMgr) { $currentManagerId = [string]$curMgr.id }
        } catch { $currentManagerId = '' }

        $catalog = @(Get-OnboardAvailableLicenses -Config $config -Sync $Sync)
        $plan = Get-OnboardRestorePlan -Snapshot $snapshot -Catalog $catalog -CurrentLicenses $currentLicenses -CurrentGroupIds @($currentGroupIds) -CurrentAccountEnabled ([bool]$user.accountEnabled) -CurrentManagerId $currentManagerId
        foreach ($w in @($plan.Warnings)) {
            if ([string]::IsNullOrWhiteSpace([string]$w)) { continue }
            $warnings.Add([string]$w)
            Write-OnboardLog 'WARN' 'Restore' ([string]$w)
        }
        $actions = @($plan.Actions)

        if ($dryRun) {
            foreach ($a in $actions) {
                $steps.Add((New-OnboardStepResult -Key ([string]$a.Key) -Title ([string]$a.Title) -Status 'DryRun' -Message ('Dry run: {0}' -f [string]$a.Message)))
                Write-OnboardLog 'DRYRUN' 'Restore' ('{0} - {1}' -f [string]$a.Title, [string]$a.Message)
            }
        } else {
            foreach ($a in $actions) {
                $sw = [System.Diagnostics.Stopwatch]::StartNew()
                $key = [string]$a.Key
                $title = [string]$a.Title
                $type = [string]$a.Type
                try {
                    switch ($type) {
                        'EnableAccount' {
                            $body = '{"accountEnabled":true}'
                            $null = Invoke-OnboardGraphRequest -Method PATCH -Uri ('/users/{0}' -f [uri]::EscapeDataString($userId)) -Body $body -ContentType 'application/json' -ErrorAction Stop
                            $sw.Stop()
                            $msg = 'Account re-enabled (accountEnabled=true).'
                            $steps.Add((New-OnboardStepResult -Key $key -Title $title -Status 'Success' -Message $msg -DurationMs ([int]$sw.ElapsedMilliseconds) -Label 'Account re-enabled'))
                            Write-OnboardLog 'OK' 'Restore' ('{0}: {1}' -f $targetActualUpn, $msg)
                        }
                        'AssignLicense' {
                            $plans = @($a.DisabledPlans | ForEach-Object { [string]$_ })
                            $payload = [ordered]@{ addLicenses = @([ordered]@{ skuId = [string]$a.SkuId; disabledPlans = @($plans) }); removeLicenses = @() }
                            $body = $payload | ConvertTo-Json -Depth 6 -Compress
                            $null = Invoke-OnboardGraphRequest -Method POST -Uri ('/users/{0}/assignLicense' -f [uri]::EscapeDataString($userId)) -Body $body -ContentType 'application/json' -ErrorAction Stop
                            $sw.Stop()
                            $msg = ('Assigned {0} ({1}).' -f [string]$a.DisplayName, [string]$a.SkuPartNumber)
                            $steps.Add((New-OnboardStepResult -Key $key -Title $title -Status 'Success' -Message $msg -DurationMs ([int]$sw.ElapsedMilliseconds) -Label 'License restored'))
                            Write-OnboardLog 'OK' 'Restore' ('{0}: {1}' -f $targetActualUpn, $msg)
                        }
                        'UpdateLicense' {
                            $plans = @($a.DisabledPlans | ForEach-Object { [string]$_ })
                            $payload = [ordered]@{ addLicenses = @([ordered]@{ skuId = [string]$a.SkuId; disabledPlans = @($plans) }); removeLicenses = @() }
                            $body = $payload | ConvertTo-Json -Depth 6 -Compress
                            $null = Invoke-OnboardGraphRequest -Method POST -Uri ('/users/{0}/assignLicense' -f [uri]::EscapeDataString($userId)) -Body $body -ContentType 'application/json' -ErrorAction Stop
                            $sw.Stop()
                            $msg = ('Updated disabled plans for {0} ({1}).' -f [string]$a.DisplayName, [string]$a.SkuPartNumber)
                            $steps.Add((New-OnboardStepResult -Key $key -Title $title -Status 'Success' -Message $msg -DurationMs ([int]$sw.ElapsedMilliseconds) -Label 'License updated'))
                            Write-OnboardLog 'OK' 'Restore' ('{0}: {1}' -f $targetActualUpn, $msg)
                        }
                        'AddGroup' {
                            $groupId = [string]$a.TargetId
                            $groupInfo = $null
                            try {
                                $groupInfo = Invoke-OnboardGraphRequest -Method GET -Uri ('/groups/{0}?$select=id,displayName,groupTypes,membershipRule,onPremisesSyncEnabled,isAssignableToRole' -f [uri]::EscapeDataString($groupId)) -OutputType PSObject -ErrorAction Stop
                            } catch { $groupInfo = $null }
                            $skipReason = ''
                            if ($null -ne $groupInfo) {
                                $types = @()
                                try { $types = @($groupInfo.groupTypes) } catch { $types = @() }
                                $rule = ''
                                try { if ($groupInfo.membershipRule) { $rule = [string]$groupInfo.membershipRule } } catch { $rule = '' }
                                $syncFlag = $false
                                try { $syncFlag = ($null -ne $groupInfo.onPremisesSyncEnabled -and [bool]$groupInfo.onPremisesSyncEnabled) } catch { $syncFlag = $false }
                                $roleFlag = $false
                                try { $roleFlag = ($groupInfo.isAssignableToRole -eq $true) } catch { $roleFlag = $false }
                                $gName = if ($groupInfo.displayName) { [string]$groupInfo.displayName } else { [string]$a.DisplayName }
                                if (($types -contains 'DynamicMembership') -or (-not [string]::IsNullOrWhiteSpace($rule))) {
                                    $skipReason = ('Group "{0}" ({1}) has dynamic membership and cannot be assigned manually; it was skipped.' -f $gName, $groupId)
                                } elseif ($roleFlag) {
                                    $skipReason = ('Group "{0}" ({1}) is role-assignable (privileged) and was skipped for safety.' -f $gName, $groupId)
                                } elseif ($syncFlag) {
                                    $skipReason = ('Group "{0}" ({1}) is synchronized from on-premises Active Directory and was skipped.' -f $gName, $groupId)
                                }
                            }
                            if ($skipReason) {
                                $sw.Stop()
                                $warnings.Add($skipReason)
                                Write-OnboardLog 'WARN' 'Restore' $skipReason
                                break
                            }
                            $body = [ordered]@{ '@odata.id' = ('https://graph.microsoft.com/v1.0/directoryObjects/{0}' -f $userId) } | ConvertTo-Json -Compress
                            $null = Invoke-OnboardGraphRequest -Method POST -Uri ('/groups/{0}/members/$ref' -f [uri]::EscapeDataString($groupId)) -Body $body -ContentType 'application/json' -ErrorAction Stop
                            $sw.Stop()
                            $msg = ('Added to group {0}.' -f [string]$a.DisplayName)
                            $steps.Add((New-OnboardStepResult -Key $key -Title $title -Status 'Success' -Message $msg -DurationMs ([int]$sw.ElapsedMilliseconds) -Label 'Group membership restored'))
                            Write-OnboardLog 'OK' 'Restore' ('{0}: {1}' -f $targetActualUpn, $msg)
                        }
                        'SetManager' {
                            $body = [ordered]@{ '@odata.id' = ('https://graph.microsoft.com/v1.0/users/{0}' -f [string]$a.TargetId) } | ConvertTo-Json -Compress
                            $null = Invoke-OnboardGraphRequest -Method PUT -Uri ('/users/{0}/manager/$ref' -f [uri]::EscapeDataString($userId)) -Body $body -ContentType 'application/json' -ErrorAction Stop
                            $sw.Stop()
                            $msg = ('Restored manager {0}.' -f [string]$a.DisplayName)
                            $steps.Add((New-OnboardStepResult -Key $key -Title $title -Status 'Success' -Message $msg -DurationMs ([int]$sw.ElapsedMilliseconds) -Label 'Manager restored'))
                            Write-OnboardLog 'OK' 'Restore' ('{0}: {1}' -f $targetActualUpn, $msg)
                        }
                        default { throw ('Unsupported restore action type "{0}".' -f $type) }
                    }
                } catch {
                    $sw.Stop()
                    $details = Get-OnboardFailureDetails -ErrorRecord $_
                    $steps.Add((New-OnboardStepResult -Key $key -Title $title -Status 'Failed' -Message $details.Message -DurationMs ([int]$sw.ElapsedMilliseconds) -Label ($title + ' failed') -ErrorCode $details.Code -Remediation $details.Remediation))
                    $errors.Add(('{0} failed: {1}' -f $title, $details.FailureText))
                    Write-OnboardLog 'ERROR' 'Restore' ('{0} failed for {1}: {2}' -f $title, $targetActualUpn, $details.FailureText)
                }
            }
        }
    } catch {
        $fatalError = $true
        $msg = Get-OnboardErrorText $_
        $errors.Add($msg)
        Write-OnboardLog 'ERROR' 'Restore' ('Permission restore failed for {0}: {1}' -f $(if ($targetUpn) { $targetUpn } else { 'unknown target' }), $msg)
    }

    $failedStepCount = @($steps | Where-Object { [string]$_.Status -eq 'Failed' }).Count
    $successStepCount = @($steps | Where-Object { [string]$_.Status -eq 'Success' }).Count
    if ($fatalError) {
        $result.Outcome = 'Failed'
    } elseif ($dryRun) {
        $result.Outcome = 'DryRun'
        $warnings.Add('Dry run only: no changes were made to the tenant.')
    } elseif ($failedStepCount -gt 0 -and $successStepCount -eq 0) {
        $result.Outcome = 'Failed'
    } elseif ($failedStepCount -gt 0 -or $warnings.Count -gt 0) {
        $result.Outcome = 'RestoredWithWarnings'
    } else {
        $result.Outcome = 'Restored'
    }

    $result.Steps = @($steps)
    $result.Errors = @($errors)
    $result.Warnings = @($warnings)
    $result.CompletedAt = (Get-Date).ToString('o')
    Write-OnboardRunResultSummary -Sync $Sync -Result $result -Config $config
    if ($null -ne $Sync) {
        if ($result.Outcome -eq 'Failed') { $Sync.LastError = ($errors -join ' | ') } else { $Sync.LastError = $null }
        $Sync.Status = 'Ready.'
    }
    if ($result.Outcome -eq 'DryRun') {
        Write-OnboardLog 'OK' 'Restore' ('Restore dry run complete for {0}: {1} action(s) previewed, no changes made.' -f $targetUpn, @($actions).Count)
    } elseif ($result.Outcome -eq 'Restored') {
        Write-OnboardLog 'OK' 'Restore' ('Permission restore completed for {0}: {1} change(s) applied.' -f $targetUpn, $successStepCount)
    } elseif ($result.Outcome -eq 'RestoredWithWarnings') {
        Write-OnboardLog 'WARN' 'Restore' ('Permission restore finished for {0} with warnings: {1} change(s) applied, {2} failed step(s), {3} warning(s).' -f $targetUpn, $successStepCount, $failedStepCount, $warnings.Count)
    } else {
        Write-OnboardLog 'ERROR' 'Restore' ('Permission restore failed for {0}.' -f $targetUpn)
    }
    return $result
}

function Write-OnboardRunResultSummary {
    <# Writes the JSON run summary for a finished result beside its run log (<ArtifactBasePath>.json). Never includes passwords or Temporary Access Pass values. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Sync, [Parameter(Mandatory)]$Result, $Config)
    if ($null -eq $Config) { return }
    $write = $false
    try { $write = ($null -ne $Config.logging -and [bool]$Config.logging.writeJsonSummary) } catch { $write = $false }
    if (-not $write) { return }
    try {
        $summaryDir = ''
        try { $summaryDir = [string]$Sync.LogDirectory } catch { $summaryDir = '' }
        if ([string]::IsNullOrWhiteSpace($summaryDir) -and (Get-Variable -Name LogDirectory -Scope Script -ErrorAction SilentlyContinue)) { $summaryDir = [string]$script:LogDirectory }

        $basePath = ''
        try { $basePath = [string]$Result.ArtifactBasePath } catch { $basePath = '' }
        if (-not [string]::IsNullOrWhiteSpace($basePath)) {
            $summaryPath = $basePath + '.json'
        } else {
            $logPath = ''
            try { $logPath = [string]$Result.LogFile } catch { $logPath = '' }
            if (-not [string]::IsNullOrWhiteSpace($logPath)) {
                if ($logPath.EndsWith('.log', [System.StringComparison]::OrdinalIgnoreCase)) { $basePath = $logPath.Substring(0, $logPath.Length - 4) } else { $basePath = $logPath }
                $summaryPath = $basePath + '.json'
            } else {
                if ([string]::IsNullOrWhiteSpace($summaryDir)) { throw 'The log directory is not configured.' }
                $nick = ''
                try { $nick = [string]$Result.Request.MailNickname } catch { $nick = '' }
                if ([string]::IsNullOrWhiteSpace($nick)) {
                    try { $nick = [string]$Result.Request.TargetUserPrincipalName } catch { $nick = '' }
                }
                if ([string]::IsNullOrWhiteSpace($nick)) {
                    try { $nick = [string]$Result.Request.UserPrincipalName } catch { $nick = '' }
                }
                $basePath = Get-OnboardRunArtifactBasePath -Directory $summaryDir -UserName $nick
                $summaryPath = $basePath + '.json'
            }
        }
        $suffix = 2
        while (Test-Path -LiteralPath $summaryPath) {
            $summaryPath = '{0}_{1}.json' -f $basePath, $suffix
            $suffix++
        }
        $summaryDoc = [ordered]@{
            Tool          = 'M365-Onboarding-GUI'
            ToolVersion   = [string]$script:ToolVersion
            RunId         = [string]$Result.RunId
            StartedAt     = $Result.StartedAt
            CompletedAt   = $Result.CompletedAt
            Outcome       = [string]$Result.Outcome
            Mode          = [string]$Result.Mode
            Operator      = [string]$Result.OperatorAccount
            TenantId      = [string]$Result.TenantId
            Request       = $Result.Request
            CreatedUser   = $Result.CreatedUser
            TemporaryAccessPassIssued = [bool]($null -ne $Result.TemporaryAccessPass -and -not [string]::IsNullOrWhiteSpace([string]$Result.TemporaryAccessPass.Value))
            Steps         = @($Result.Steps)
            Errors        = @($Result.Errors)
            Warnings      = @($Result.Warnings)
            ArtifactBasePath = $basePath
            LogFile       = [string]$Result.LogFile
        }
        try { if ($Result.PSObject.Properties['TargetUser'] -and $null -ne $Result.TargetUser) { $summaryDoc['TargetUser'] = $Result.TargetUser } } catch { }
        try { if ($Result.ResumedFromRunId) { $summaryDoc['ResumedFromRunId'] = [string]$Result.ResumedFromRunId; $summaryDoc['ResumedStepKeys'] = @($Result.ResumedStepKeys) } } catch { }
        Write-OnboardTextFile -Path $summaryPath -Text ($summaryDoc | ConvertTo-Json -Depth 12)
        $Result.SummaryPath = $summaryPath
        Write-OnboardLog 'OK' 'Summary' ('Run summary written: {0}' -f $summaryPath)
    } catch {
        $summaryWarning = 'The run summary could not be written: {0}' -f (Get-OnboardErrorText $_)
        $Result.Warnings = @($Result.Warnings) + @($summaryWarning)
        Write-OnboardLog 'WARN' 'Summary' $summaryWarning
    }
}

function Get-OnboardRunSummaryText {
    <# Formats a finished run result for the summary dialog. Contains no password; a TAP value appears only when one was issued in this result. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Result)
    $lines = [System.Collections.Generic.List[string]]::new()
    $lines.Add((Get-OnboardResultText -Result $Result))
    $lines.Add('')
    if ($Result.ResumedFromRunId) {
        $lines.Add(('Resumed from : {0}' -f [string]$Result.ResumedFromRunId))
        $lines.Add(('Steps retried: {0}' -f $(if (@($Result.ResumedStepKeys).Count -gt 0) { @($Result.ResumedStepKeys) -join ', ' } else { '(webhook notification)' })))
    }
    $lines.Add('Requested access:')
    $req = $Result.Request
    if ($null -ne $req) {
        $lines.Add(('  Licenses : {0}' -f $(if (@($req.Licenses).Count -gt 0) { (@($req.Licenses) | ForEach-Object { [string]$_.DisplayName }) -join ', ' } else { '(none)' })))
        $lines.Add(('  Groups   : {0}' -f $(if (@($req.Groups).Count -gt 0) { (@($req.Groups) | ForEach-Object { [string]$_.DisplayName }) -join ', ' } else { '(none)' })))
        if ([string]$req.PasswordMode -eq 'TemporaryAccessPass') {
            $lines.Add('  Sign-in  : Temporary Access Pass (value shown once in the result; never logged or saved)')
        } else {
            $lines.Add(('  Password : {0} (never shown, logged or saved)' -f $(if ([string]$req.PasswordMode -eq 'Custom') { 'Custom temporary password' } else { 'Generated temporary password' })))
        }
        $ticketText = ''
        try { $ticketText = [string]$req.TicketReference } catch { }
        if (-not [string]::IsNullOrWhiteSpace($ticketText)) { $lines.Add(('  Ticket   : {0}' -f $ticketText)) }
        $copyText = ''
        try { $copyText = [string]$req.CopyAccessFromUpn } catch { }
        if (-not [string]::IsNullOrWhiteSpace($copyText)) { $lines.Add(('  Copied from: {0}' -f $copyText)) }
        $contractorMode = $false
        try { $contractorMode = [bool]$req.Contractor } catch { $contractorMode = $false }
        if ($contractorMode) { $lines.Add('  Contractor: Yes (excluded groups removed, contractor groups added)') }
    }
    if (@($Result.Warnings).Count -gt 0) {
        $lines.Add('')
        $lines.Add('Warnings:')
        foreach ($w in @($Result.Warnings)) { $lines.Add(('  - {0}' -f [string]$w)) }
    }
    return ($lines -join [Environment]::NewLine)
}

function Invoke-OnboardCsvBatch {
    <#
        Runs CSV bulk onboarding sequentially in the worker runspace. Each row is a request hashtable
        without a username; a username is generated and checked, then Invoke-OnboardCreate runs the
        row exactly like a single submission. Stops before the next row when the session creation
        limit is reached. Returns a batch summary object (never containing passwords or TAP values).
    #>
    [CmdletBinding()]
    param([hashtable]$Sync, [object[]]$Rows = @(), [switch]$DryRun, [switch]$BulkConfirmed)
    if ($null -eq $Sync -or $null -eq $Sync.Config) { throw 'Configuration is not loaded in the worker.' }
    $config = $Sync.Config
    $results = [System.Collections.Generic.List[object]]::new()
    $report = [System.Collections.Generic.List[string]]::new()
    $succeeded = 0
    $failed = 0
    $rowList = @($Rows)
    for ($rowIndex = 0; $rowIndex -lt $rowList.Count; $rowIndex++) {
        $row = $rowList[$rowIndex]
        $rowNumber = $rowIndex + 1
        $firstName = ConvertTo-OnboardText $row['FirstName']
        $lastName = ConvertTo-OnboardText $row['LastName']
        $label = ('row {0} ({1} {2})' -f $rowNumber, $firstName, $lastName).Trim()
        if (-not $DryRun) {
            $maxCreates = [int]$config.safety.maxCreatesPerSession
            if ($maxCreates -gt 0 -and [int]$Sync.CreatedCount -ge $maxCreates) {
                $msg = ('Session creation limit reached ({0} of {1}); this and the remaining CSV rows were not processed.' -f [int]$Sync.CreatedCount, $maxCreates)
                for ($skipIndex = $rowIndex; $skipIndex -lt $rowList.Count; $skipIndex++) {
                    $skipNumber = $skipIndex + 1
                    $skipFirst = ConvertTo-OnboardText $rowList[$skipIndex]['FirstName']
                    $skipLast = ConvertTo-OnboardText $rowList[$skipIndex]['LastName']
                    $skipLabel = ('row {0} ({1} {2})' -f $skipNumber, $skipFirst, $skipLast).Trim()
                    $failed++
                    $results.Add([pscustomobject]@{ RowNumber = $skipNumber; Label = $skipLabel; Upn = ''; Outcome = 'NotProcessed'; Errors = @($msg); Warnings = @(); SummaryPath = $null; LogFile = $null; DisplayName = '' })
                    $report.Add(('Row {0}: NOT PROCESSED - {1}' -f $skipNumber, $msg))
                }
                Write-OnboardLog 'WARN' 'CsvBatch' $msg
                break
            }
        }
        try {
            $domain = ConvertTo-OnboardText $row['Domain']
            if ([string]::IsNullOrWhiteSpace($domain)) { $domain = [string]$config.organization.defaultDomain }
            $check = Test-OnboardUsername -Sync $Sync -Config $config -FirstName $firstName -LastName $lastName -FormatId (ConvertTo-OnboardText $row['FormatId']) -Domain $domain -RequestKey ('csv-row-' + $rowNumber)
            if (-not [bool]$check.Success -or [string]::IsNullOrWhiteSpace([string]$check.Upn)) {
                $err = if ($check.Error) { [string]$check.Error } else { 'No available username could be generated.' }
                $failed++
                $results.Add([pscustomobject]@{ RowNumber = $rowNumber; Label = $label; Upn = ''; Outcome = 'Failed'; Errors = @($err); Warnings = @(); SummaryPath = $null; LogFile = $null; DisplayName = '' })
                $report.Add(('Row {0}: FAILED before creation - {1}' -f $rowNumber, $err))
                Write-OnboardLog 'ERROR' 'CsvBatch' ('Row {0} username check failed: {1}' -f $rowNumber, $err)
                continue
            }
            $req = @{}
            foreach ($k in $row.Keys) { $req[$k] = $row[$k] }
            $req['FirstName'] = $firstName
            $req['LastName'] = $lastName
            $req['FormatId'] = [string]$check.FormatId
            $req['Domain'] = $domain
            $req['LocalPart'] = [string]$check.LocalPart
            $req['Upn'] = [string]$check.Upn
            $req['DryRun'] = [bool]$DryRun
            if (-not [string]::IsNullOrWhiteSpace([string]$req['DisplayName'])) { } else { $req['DisplayName'] = (('{0} {1}' -f $firstName, $lastName).Trim()) }
            if (-not $DryRun -and $BulkConfirmed) { $req['Confirmation'] = [string]$check.Upn } else { $req['Confirmation'] = '' }
            $res = Invoke-OnboardCreate -Sync $Sync -Request $req
            $outcome = [string]$res.Outcome
            if ($outcome -eq 'Created' -or $outcome -eq 'CreatedWithWarnings' -or $outcome -eq 'DryRun') { $succeeded++ } else { $failed++ }
            $results.Add([pscustomobject]@{
                    RowNumber      = $rowNumber
                    Label          = $label
                    Upn            = [string]$check.Upn
                    DisplayName    = [string]$req['DisplayName']
                    Outcome        = $outcome
                    Errors         = @($res.Errors)
                    Warnings       = @($res.Warnings)
                    SummaryPath    = $res.SummaryPath
                    LogFile        = $res.LogFile
                    ArtifactBasePath = $res.ArtifactBasePath
                })
            $line = 'Row {0}: {1} - {2} {3}' -f $rowNumber, $outcome, [string]$check.Upn, [string]$req['DisplayName']
            if (@($res.Errors).Count -gt 0) { $line += ' | ' + (@($res.Errors) -join '; ') }
            $report.Add($line.Trim())
            Write-OnboardLog 'INFO' 'CsvBatch' ('Row {0} finished with outcome {1} for {2}.' -f $rowNumber, $outcome, [string]$check.Upn)
        } catch {
            $failed++
            $err = Get-OnboardErrorText $_
            $results.Add([pscustomobject]@{ RowNumber = $rowNumber; Label = $label; Upn = ''; DisplayName = ''; Outcome = 'Failed'; Errors = @($err); Warnings = @(); SummaryPath = $null; LogFile = $null })
            $report.Add(('Row {0}: FAILED - {1}' -f $rowNumber, $err))
            Write-OnboardLog 'ERROR' 'CsvBatch' ('Row {0} failed: {1}' -f $rowNumber, $err)
        }
    }
    $modeText = if ($DryRun) { 'dry run' } else { 'live creation' }
    $header = ('CSV batch {0} finished: {1} row(s) processed, {2} succeeded, {3} failed.' -f $modeText, $results.Count, $succeeded, $failed)
    $text = $header + [Environment]::NewLine + [Environment]::NewLine + ($report -join [Environment]::NewLine)
    return [pscustomobject]@{
        Outcome    = 'BatchComplete'
        DryRun     = [bool]$DryRun
        Total      = $results.Count
        Succeeded  = $succeeded
        Failed     = $failed
        Results    = @($results)
        ReportText = $text
    }
}


# ===================================================================================================
# MAIN WINDOW XAML
# ===================================================================================================

$mainXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Microsoft 365 User Onboarding" Height="1280" Width="1520" MinHeight="640" MinWidth="1200"
        WindowStartupLocation="CenterScreen" Background="#F1F4F8" FontFamily="Segoe UI" FontSize="13"
        UseLayoutRounding="True" TextOptions.TextFormattingMode="Display">
  <Window.Resources>
    <Style x:Key="Btn" TargetType="Button">
      <Setter Property="Height" Value="34"/>
      <Setter Property="Padding" Value="14,0"/>
      <Setter Property="Background" Value="#FFFFFF"/>
      <Setter Property="Foreground" Value="#1F2D3D"/>
      <Setter Property="BorderBrush" Value="#C7D2DE"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}"
                    BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" SnapsToDevicePixels="True">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" Margin="{TemplateBinding Padding}" RecognizesAccessKey="True"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="Bd" Property="Opacity" Value="0.86"/>
              </Trigger>
              <Trigger Property="IsPressed" Value="True">
                <Setter TargetName="Bd" Property="Opacity" Value="0.72"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False">
                <Setter TargetName="Bd" Property="Opacity" Value="0.42"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="BtnPrimary" TargetType="Button" BasedOn="{StaticResource Btn}">
      <Setter Property="Background" Value="#1B5E9E"/>
      <Setter Property="BorderBrush" Value="#1B5E9E"/>
      <Setter Property="Foreground" Value="#FFFFFF"/>
    </Style>
    <Style x:Key="BtnDanger" TargetType="Button" BasedOn="{StaticResource Btn}">
      <Setter Property="Background" Value="#B42318"/>
      <Setter Property="BorderBrush" Value="#B42318"/>
      <Setter Property="Foreground" Value="#FFFFFF"/>
    </Style>
    <Style x:Key="BtnSmall" TargetType="Button" BasedOn="{StaticResource Btn}">
      <Setter Property="Height" Value="28"/>
      <Setter Property="Padding" Value="10,0"/>
      <Setter Property="FontSize" Value="11.5"/>
    </Style>
    <Style x:Key="BtnTiny" TargetType="Button" BasedOn="{StaticResource Btn}">
      <Setter Property="Height" Value="25"/>
      <Setter Property="Padding" Value="8,0"/>
      <Setter Property="FontSize" Value="11"/>
    </Style>
    <Style x:Key="Tb" TargetType="TextBox">
      <Setter Property="Height" Value="32"/>
      <Setter Property="Padding" Value="7,4"/>
      <Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="BorderBrush" Value="#C7D2DE"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Background" Value="#FFFFFF"/>
      <Setter Property="Foreground" Value="#1F2D3D"/>
    </Style>
    <Style x:Key="Combo" TargetType="ComboBox">
      <Setter Property="Height" Value="32"/>
      <Setter Property="Padding" Value="6,4"/>
      <Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="BorderBrush" Value="#C7D2DE"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Background" Value="#FFFFFF"/>
      <Setter Property="Foreground" Value="#1F2D3D"/>
    </Style>
    <Style x:Key="PwdBox" TargetType="PasswordBox">
      <Setter Property="Height" Value="32"/>
      <Setter Property="Padding" Value="7,4"/>
      <Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="BorderBrush" Value="#C7D2DE"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Background" Value="#FFFFFF"/>
      <Setter Property="Foreground" Value="#1F2D3D"/>
    </Style>
    <Style x:Key="Card" TargetType="Border">
      <Setter Property="Background" Value="#FFFFFF"/>
      <Setter Property="BorderBrush" Value="#DCE3EB"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="CornerRadius" Value="8"/>
      <Setter Property="Padding" Value="16"/>
      <Setter Property="Margin" Value="0,0,0,12"/>
    </Style>
    <Style x:Key="CardTight" TargetType="Border" BasedOn="{StaticResource Card}">
      <Setter Property="Padding" Value="12,9"/>
      <Setter Property="Margin" Value="0,0,0,8"/>
    </Style>
    <Style x:Key="CardHeader" TargetType="TextBlock">
      <Setter Property="FontSize" Value="15"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Foreground" Value="#17324D"/>
    </Style>
    <Style x:Key="CardHead" TargetType="TextBlock" BasedOn="{StaticResource CardHeader}">
      <Setter Property="FontSize" Value="13.5"/>
    </Style>
    <Style x:Key="FieldLabel" TargetType="TextBlock">
      <Setter Property="FontSize" Value="11.5"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Foreground" Value="#475569"/>
      <Setter Property="Margin" Value="0,8,0,3"/>
    </Style>
    <Style x:Key="LabelTight" TargetType="TextBlock" BasedOn="{StaticResource FieldLabel}">
      <Setter Property="Margin" Value="0,5,0,2"/>
    </Style>
    <Style x:Key="Hint" TargetType="TextBlock">
      <Setter Property="FontSize" Value="11.5"/>
      <Setter Property="Foreground" Value="#64748B"/>
      <Setter Property="TextWrapping" Value="Wrap"/>
      <Setter Property="LineHeight" Value="17"/>
    </Style>
    <Style x:Key="Chk" TargetType="CheckBox">
      <Setter Property="Foreground" Value="#1F2D3D"/>
      <Setter Property="Margin" Value="0,5,0,5"/>
      <Setter Property="VerticalContentAlignment" Value="Center"/>
    </Style>
    <Style x:Key="ReadOnlyValue" TargetType="TextBlock">
      <Setter Property="FontSize" Value="12.5"/>
      <Setter Property="Foreground" Value="#1F2D3D"/>
      <Setter Property="TextWrapping" Value="Wrap"/>
    </Style>
    <Style x:Key="Tab" TargetType="TabItem">
      <Setter Property="Foreground" Value="#475569"/>
      <Setter Property="FontSize" Value="13"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="TabItem">
            <Border x:Name="Bd" Background="Transparent" BorderBrush="Transparent" BorderThickness="0,0,0,2" Padding="14,9,14,8" Margin="0,0,6,0">
              <ContentPresenter ContentSource="Header" RecognizesAccessKey="True" HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsSelected" Value="True">
                <Setter TargetName="Bd" Property="BorderBrush" Value="#1B5E9E"/>
                <Setter Property="Foreground" Value="#1B5E9E"/>
              </Trigger>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="Bd" Property="Background" Value="#EAF1F8"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
  </Window.Resources>

  <Grid x:Name="RootPanel">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>

    <!-- Header -->
    <Border Grid.Row="0" Background="#12263A" Padding="20,13">
      <Grid>
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="Auto"/>
        </Grid.ColumnDefinitions>
        <StackPanel Grid.Column="0" Orientation="Horizontal" VerticalAlignment="Center">
          <Border x:Name="HeaderLogoBorder" Visibility="Collapsed" Background="#FFFFFF" CornerRadius="6" Padding="5,4" Margin="0,0,12,0" VerticalAlignment="Center">
            <Image x:Name="HeaderLogoImage" Height="38" MaxWidth="140" Stretch="Uniform"/>
          </Border>
          <StackPanel VerticalAlignment="Center">
            <TextBlock Text="Microsoft 365 User Onboarding" Foreground="#FFFFFF" FontSize="20" FontWeight="SemiBold"/>
            <TextBlock Text="Config-driven provisioning, least-privilege Microsoft Graph access, permission readiness and full audit logging" Foreground="#A9C1D9" FontSize="12" Margin="0,3,0,0"/>
          </StackPanel>
        </StackPanel>
        <StackPanel Grid.Column="1" HorizontalAlignment="Right" VerticalAlignment="Center">
          <TextBlock x:Name="HeaderOperatorText" Text="Not connected" Foreground="#FFFFFF" FontSize="12" HorizontalAlignment="Right" TextTrimming="CharacterEllipsis" MaxWidth="430"/>
          <TextBlock x:Name="HeaderProfileText" Text="Permission profile: provisioning (not connected)" Foreground="#A9C1D9" FontSize="11" HorizontalAlignment="Right" Margin="0,3,0,0"/>
          <TextBlock x:Name="VersionText" Text="v1.6.0" Foreground="#8FA9C4" FontSize="11" HorizontalAlignment="Right" Margin="0,2,0,0"/>
          <Button x:Name="HeaderGitHubButton" Content="GitHub repository" Style="{StaticResource BtnSmall}" Height="23" Padding="8,0" FontSize="11" HorizontalAlignment="Right" Margin="0,4,0,0" ToolTip="Open the project page on GitHub"/>
        </StackPanel>
      </Grid>
    </Border>

    <!-- Connection and configuration bar -->
    <Border Grid.Row="1" Style="{StaticResource Card}" Margin="14,12,14,0" Padding="14,10">
      <Grid>
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="1.05*"/>
          <ColumnDefinition Width="16"/>
          <ColumnDefinition Width="1.15*"/>
          <ColumnDefinition Width="16"/>
          <ColumnDefinition Width="Auto"/>
        </Grid.ColumnDefinitions>
        <StackPanel Grid.Column="0" VerticalAlignment="Center">
          <TextBlock Text="CONFIGURATION" FontSize="10.5" FontWeight="SemiBold" Foreground="#64748B"/>
          <TextBlock x:Name="ConfigSummaryText" Text="Loading configuration..." FontSize="12.5" Foreground="#1F2D3D" TextTrimming="CharacterEllipsis" Margin="0,2,0,0"/>
          <TextBlock x:Name="ConfigPathText" Text="" FontSize="10.5" Foreground="#64748B" TextTrimming="CharacterEllipsis" Margin="0,1,0,0"/>
        </StackPanel>
        <StackPanel Grid.Column="2" VerticalAlignment="Center">
          <TextBlock Text="MICROSOFT GRAPH" FontSize="10.5" FontWeight="SemiBold" Foreground="#64748B"/>
          <TextBlock x:Name="GraphStatusText" Text="Not connected" FontSize="12.5" Foreground="#64748B" TextTrimming="CharacterEllipsis" Margin="0,2,0,0"/>
          <StackPanel Orientation="Horizontal" Margin="0,5,0,0">
            <TextBlock Text="Tenant ID (optional):" VerticalAlignment="Center" Foreground="#475569" FontSize="11"/>
            <TextBox x:Name="TenantInput" Style="{StaticResource Tb}" Height="26" Width="230" Margin="6,0,0,0" FontSize="11.5"/>
          </StackPanel>
        </StackPanel>
        <StackPanel Grid.Column="4" Orientation="Horizontal" VerticalAlignment="Center">
          <Button x:Name="ReloadConfigButton" Content="Reload config" Style="{StaticResource Btn}" Width="118" Margin="0,0,8,0"/>
          <Button x:Name="GraphConnectButton" Content="Connect" Style="{StaticResource BtnPrimary}" Width="112"/>
        </StackPanel>
      </Grid>
    </Border>

    <!-- Main tabs -->
    <TabControl x:Name="MainTabs" Grid.Row="2" Margin="10,6,10,0" Background="Transparent" BorderThickness="0" Padding="0">
      <TabItem Header="New User" Style="{StaticResource Tab}">
        <ScrollViewer x:Name="NewUserScrollViewer" Margin="4,4,4,2" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Padding="0,0,10,0">
        <Grid>
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="1.02*" MinWidth="350"/>
            <ColumnDefinition Width="10"/>
            <ColumnDefinition Width="1.08*" MinWidth="360"/>
            <ColumnDefinition Width="10"/>
            <ColumnDefinition Width="1.12*" MinWidth="410"/>
          </Grid.ColumnDefinitions>

          <!-- Left column: identity, role, manager -->
          <StackPanel Grid.Column="0">
            <!-- 1. Name and username -->
            <Border x:Name="IdentityCard" Style="{StaticResource CardTight}">
              <StackPanel>
                <TextBlock Text="1. Name and username" Style="{StaticResource CardHead}"/>
                <Grid Margin="0,5,0,0">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="8"/>
                    <ColumnDefinition Width="*"/>
                  </Grid.ColumnDefinitions>
                  <StackPanel Grid.Column="0">
                    <TextBlock Text="First name *" Style="{StaticResource LabelTight}" Margin="0,0,0,2"/>
                    <TextBox x:Name="FirstNameInput" Style="{StaticResource Tb}" Height="29"/>
                  </StackPanel>
                  <StackPanel Grid.Column="2">
                    <TextBlock Text="Last name *" Style="{StaticResource LabelTight}" Margin="0,0,0,2"/>
                    <TextBox x:Name="LastNameInput" Style="{StaticResource Tb}" Height="29"/>
                  </StackPanel>
                </Grid>
                <TextBlock Text="Display name *" Style="{StaticResource LabelTight}"/>
                <TextBox x:Name="DisplayNameInput" Style="{StaticResource Tb}" Height="29"/>
                <TextBlock x:Name="DisplayNameHint" Style="{StaticResource Hint}" FontSize="10.5" Margin="0,2,0,0" Text="Auto-generated from the first and last name. Edit it if the directory name should differ."/>

                <Border Background="#F7FAFD" BorderBrush="#DCE6F0" BorderThickness="1" CornerRadius="6" Padding="8,5" Margin="0,6,0,0">
                  <StackPanel>
                    <TextBlock Text="GENERATED USERNAME (UPN)" FontSize="10" FontWeight="SemiBold" Foreground="#64748B"/>
                    <TextBlock x:Name="UsernamePreviewText" Text="Enter first and last name" FontFamily="Consolas" FontSize="14" FontWeight="SemiBold" Foreground="#17324D" Margin="0,1,0,0" TextTrimming="CharacterEllipsis"/>
                    <TextBlock x:Name="UsernameStatusText" Text="Not checked" FontSize="10.5" Foreground="#64748B" Margin="0,1,0,0" TextWrapping="Wrap"/>
                  </StackPanel>
                </Border>

                <Grid Margin="0,5,0,0">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="8"/>
                    <ColumnDefinition Width="*"/>
                  </Grid.ColumnDefinitions>
                  <StackPanel Grid.Column="0">
                    <TextBlock Text="Username format" Style="{StaticResource LabelTight}" Margin="0,0,0,2"/>
                    <ComboBox x:Name="FormatCombo" Style="{StaticResource Combo}" Height="29" DisplayMemberPath="Label" SelectedValuePath="Id" ToolTip="Auto tries every enabled format in priority order, then numeric suffixes for collisions. Choosing a specific format skips Auto."/>
                  </StackPanel>
                  <StackPanel Grid.Column="2">
                    <TextBlock Text="Domain" Style="{StaticResource LabelTight}" Margin="0,0,0,2"/>
                    <ComboBox x:Name="DomainCombo" Style="{StaticResource Combo}" Height="29"/>
                  </StackPanel>
                </Grid>
              </StackPanel>
            </Border>

            <!-- 2. Role and location -->
            <Border x:Name="RoleCard" Style="{StaticResource CardTight}">
              <StackPanel>
                <TextBlock Text="2. Role and location" Style="{StaticResource CardHead}"/>
                <Grid Margin="0,5,0,0">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="8"/>
                    <ColumnDefinition Width="*"/>
                  </Grid.ColumnDefinitions>
                  <StackPanel Grid.Column="0">
                    <TextBlock Text="Department *" Style="{StaticResource LabelTight}" Margin="0,0,0,2"/>
                    <ComboBox x:Name="DepartmentCombo" Style="{StaticResource Combo}" Height="29" DisplayMemberPath="DisplayName" SelectedValuePath="Id"/>
                  </StackPanel>
                  <StackPanel Grid.Column="2">
                    <TextBlock Text="Location *" Style="{StaticResource LabelTight}" Margin="0,0,0,2"/>
                    <ComboBox x:Name="LocationCombo" Style="{StaticResource Combo}" Height="29" DisplayMemberPath="DisplayName" SelectedValuePath="Id"/>
                  </StackPanel>
                </Grid>
                <Grid Margin="0,1,0,0">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="8"/>
                    <ColumnDefinition Width="*"/>
                  </Grid.ColumnDefinitions>
                  <StackPanel Grid.Column="0">
                    <TextBlock Text="Job title" Style="{StaticResource LabelTight}"/>
                    <ComboBox x:Name="JobTitleCombo" Style="{StaticResource Combo}" Height="29" IsEditable="True"/>
                  </StackPanel>
                  <StackPanel Grid.Column="2">
                    <TextBlock Text="Usage location" Style="{StaticResource LabelTight}"/>
                    <ComboBox x:Name="UsageLocationCombo" Style="{StaticResource Combo}" Height="29" DisplayMemberPath="DisplayName" SelectedValuePath="Code" ToolTip="ISO 3166-1 alpha-2 usage location code required for license assignment."/>
                  </StackPanel>
                </Grid>
                <Border Background="#F7FAFD" BorderBrush="#DCE6F0" BorderThickness="1" CornerRadius="6" Padding="8,6" Margin="0,6,0,0">
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="Auto"/>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="Auto"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <Grid.RowDefinitions>
                      <RowDefinition Height="Auto"/>
                      <RowDefinition Height="Auto"/>
                      <RowDefinition Height="Auto"/>
                    </Grid.RowDefinitions>
                    <TextBlock Grid.Row="0" Grid.Column="0" Text="Office" FontSize="10.5" Foreground="#64748B" VerticalAlignment="Center"/>
                    <TextBlock Grid.Row="0" Grid.Column="1" x:Name="OfficeValueText" Style="{StaticResource ReadOnlyValue}" FontSize="11.5" Text="(from location)" Margin="6,0,0,0"/>
                    <TextBlock Grid.Row="0" Grid.Column="3" Text="Company" FontSize="10.5" Foreground="#64748B" VerticalAlignment="Center"/>
                    <TextBlock Grid.Row="0" Grid.Column="4" x:Name="CompanyValueText" Style="{StaticResource ReadOnlyValue}" FontSize="11.5" Text="(from location)" Margin="6,0,0,0"/>
                    <TextBlock Grid.Row="1" Grid.Column="0" Text="Language" FontSize="10.5" Foreground="#64748B" VerticalAlignment="Center" Margin="0,2,0,0"/>
                    <TextBlock Grid.Row="1" Grid.Column="1" x:Name="LanguageValueText" Style="{StaticResource ReadOnlyValue}" FontSize="11.5" Text="(from location)" Margin="6,2,0,0"/>
                    <TextBlock Grid.Row="2" Grid.Column="0" Text="Address" FontSize="10.5" Foreground="#64748B" VerticalAlignment="Top" Margin="0,2,0,0"/>
                    <TextBlock Grid.Row="2" Grid.Column="1" Grid.ColumnSpan="4" x:Name="AddressValueText" Style="{StaticResource ReadOnlyValue}" FontSize="11.5" Text="(from location)" Margin="6,2,0,0"/>
                  </Grid>
                </Border>
              </StackPanel>
            </Border>

            <!-- 3. Manager -->
            <Border x:Name="ManagerCard" Style="{StaticResource CardTight}" Margin="0">
              <StackPanel>
                <TextBlock Text="3. Manager (optional unless required by config)" Style="{StaticResource CardHead}"/>
                <Grid Margin="0,5,0,0">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                  </Grid.ColumnDefinitions>
                  <TextBox Grid.Column="0" x:Name="ManagerInput" Style="{StaticResource Tb}" Height="29" Margin="0,0,8,0" ToolTip="Search by display name, UPN or email (2+ characters), then select a result. The manager is assigned after the account is created."/>
                  <Button Grid.Column="1" x:Name="ManagerSearchButton" Content="Search" Style="{StaticResource Btn}" Width="76" Height="29"/>
                </Grid>
                <TextBlock x:Name="ManagerSearchStatus" Style="{StaticResource Hint}" FontSize="10.5" Margin="0,4,0,0" Visibility="Collapsed"/>
                <Border x:Name="ManagerSuggestionBorder" Margin="0,4,0,0" BorderBrush="#C7D2DE" BorderThickness="1" CornerRadius="6" Background="#FFFFFF" Visibility="Collapsed">
                  <ListBox x:Name="ManagerSuggestionList" MaxHeight="110" BorderThickness="0" Background="Transparent" HorizontalContentAlignment="Stretch" ScrollViewer.HorizontalScrollBarVisibility="Disabled">
                    <ListBox.ItemTemplate>
                      <DataTemplate>
                        <StackPanel Margin="4,3,4,3">
                          <TextBlock Text="{Binding Headline}" FontWeight="SemiBold" Foreground="#17324D" TextTrimming="CharacterEllipsis"/>
                          <TextBlock Text="{Binding Summary}" FontSize="11" Foreground="#64748B" TextTrimming="CharacterEllipsis"/>
                        </StackPanel>
                      </DataTemplate>
                    </ListBox.ItemTemplate>
                  </ListBox>
                </Border>
                <Border x:Name="ManagerSelectedBorder" Margin="0,5,0,0" Background="#EAF5EE" BorderBrush="#B7DFC5" BorderThickness="1" CornerRadius="6" Padding="8,5" Visibility="Collapsed">
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="Auto"/>
                    </Grid.ColumnDefinitions>
                    <TextBlock Grid.Column="0" x:Name="ManagerSelectedText" Foreground="#14532D" FontSize="11.5" TextWrapping="Wrap" VerticalAlignment="Center"/>
                    <Button Grid.Column="1" x:Name="ManagerClearButton" Content="Clear" Style="{StaticResource BtnSmall}" Height="24" Margin="8,0,0,0" VerticalAlignment="Center"/>
                  </Grid>
                </Border>
              </StackPanel>
            </Border>

            <!-- Lifecycle attributes -->
            <Border x:Name="LifecycleCard" Style="{StaticResource CardTight}" Margin="0">
              <StackPanel>
                <TextBlock Text="4. Lifecycle and start-date attributes (optional)" Style="{StaticResource CardHead}"/>
                <Grid Margin="0,5,0,0">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="8"/>
                    <ColumnDefinition Width="*"/>
                  </Grid.ColumnDefinitions>
                  <StackPanel Grid.Column="0">
                    <TextBlock Text="Employee ID" Style="{StaticResource LabelTight}" Margin="0,0,0,2"/>
                    <TextBox x:Name="EmployeeIdInput" Style="{StaticResource Tb}" Height="27"/>
                  </StackPanel>
                  <StackPanel Grid.Column="2">
                    <TextBlock Text="Employee type" Style="{StaticResource LabelTight}" Margin="0,0,0,2"/>
                    <TextBox x:Name="EmployeeTypeInput" Style="{StaticResource Tb}" Height="27"/>
                  </StackPanel>
                </Grid>
                <Grid Margin="0,4,0,0">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="8"/>
                    <ColumnDefinition Width="*"/>
                  </Grid.ColumnDefinitions>
                  <StackPanel Grid.Column="0">
                    <TextBlock Text="Hire date (yyyy-MM-dd)" Style="{StaticResource LabelTight}" Margin="0,0,0,2"/>
                    <TextBox x:Name="EmployeeHireDateInput" Style="{StaticResource Tb}" Height="27"/>
                  </StackPanel>
                  <StackPanel Grid.Column="2">
                    <TextBlock Text="Leave date (optional)" Style="{StaticResource LabelTight}" Margin="0,0,0,2"/>
                    <TextBox x:Name="EmployeeLeaveDateInput" Style="{StaticResource Tb}" Height="27"/>
                  </StackPanel>
                </Grid>
                <Grid Margin="0,4,0,0">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="8"/>
                    <ColumnDefinition Width="*"/>
                  </Grid.ColumnDefinitions>
                  <StackPanel Grid.Column="0">
                    <TextBlock Text="Mobile phone" Style="{StaticResource LabelTight}" Margin="0,0,0,2"/>
                    <TextBox x:Name="MobilePhoneInput" Style="{StaticResource Tb}" Height="27"/>
                  </StackPanel>
                  <StackPanel Grid.Column="2">
                    <TextBlock Text="Other email addresses" Style="{StaticResource LabelTight}" Margin="0,0,0,2"/>
                    <TextBox x:Name="OtherMailsInput" Style="{StaticResource Tb}" Height="27" ToolTip="Separate multiple addresses with commas or semicolons (maximum 20)."/>
                  </StackPanel>
                </Grid>
                <CheckBox x:Name="ShowInAddressListCheck" Content="Show in global address list" Style="{StaticResource Chk}" Margin="0,4,0,0" IsChecked="True" FontSize="11"/>
              </StackPanel>
            </Border>

            <!-- Copy access and approval -->
            <Border x:Name="CopyApprovalCard" Style="{StaticResource CardTight}" Margin="0">
              <StackPanel>
                <TextBlock Text="5. Copy access and approval" Style="{StaticResource CardHead}"/>
                <Grid Margin="0,5,0,0">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="8"/>
                    <ColumnDefinition Width="*"/>
                  </Grid.ColumnDefinitions>
                  <StackPanel Grid.Column="0">
                    <TextBlock Text="Copy access from colleague (UPN)" Style="{StaticResource LabelTight}" Margin="0,0,0,2"/>
                    <TextBox x:Name="CopyAccessFromInput" Style="{StaticResource Tb}" Height="27" ToolTip="Group memberships and licenses are read from this colleague at run time and copied to the new user."/>
                  </StackPanel>
                  <StackPanel Grid.Column="2">
                    <TextBlock Text="Ticket / approval reference" Style="{StaticResource LabelTight}" Margin="0,0,0,2"/>
                    <TextBox x:Name="TicketReferenceInput" Style="{StaticResource Tb}" Height="27" MaxLength="256"/>
                  </StackPanel>
                </Grid>
              </StackPanel>
            </Border>
          </StackPanel>

          <!-- Middle column: access, account, logo -->
          <StackPanel Grid.Column="2">
            <!-- 4. Licenses and groups -->
            <Border Style="{StaticResource CardTight}">
              <StackPanel>
                <TextBlock Text="6. Licenses and groups" Style="{StaticResource CardHead}"/>
                <StackPanel x:Name="LicenseSectionPanel">
                  <Grid Margin="0,5,0,0">
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="Auto"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <TextBlock Text="LICENSES" FontSize="10.5" FontWeight="SemiBold" Foreground="#64748B" VerticalAlignment="Center"/>
                    <TextBlock Grid.Column="1" x:Name="LicenseHiddenHint" Style="{StaticResource Hint}" FontSize="10" HorizontalAlignment="Right" TextTrimming="CharacterEllipsis" Text=""/>
                  </Grid>
                  <Border BorderBrush="#E2E8F0" BorderThickness="1" CornerRadius="6" Margin="0,3,0,0" Padding="4,3" Background="#FBFCFE">
                    <StackPanel>
                      <TextBlock x:Name="LicenseEmptyText" Style="{StaticResource Hint}" FontSize="10.5" Text="Connect to Microsoft Graph to load the licenses available to assign from the tenant." Margin="4,3,4,3"/>
                      <ScrollViewer MaxHeight="98" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
                        <StackPanel x:Name="LicenseListPanel"/>
                      </ScrollViewer>
                    </StackPanel>
                  </Border>
                </StackPanel>

                <StackPanel x:Name="GroupSectionPanel" Margin="0,6,0,0">
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="Auto"/>
                    </Grid.ColumnDefinitions>
                    <TextBlock Text="GROUPS" FontSize="10.5" FontWeight="SemiBold" Foreground="#64748B" VerticalAlignment="Center"/>
                    <CheckBox x:Name="ContractorCheck" Grid.Column="1" Content="Contractor" Style="{StaticResource Chk}" Margin="0" FontSize="11.5" VerticalAlignment="Center" Visibility="Collapsed"/>
                  </Grid>
                  <TextBlock x:Name="ContractorHintText" Style="{StaticResource Hint}" FontSize="10" Margin="0,2,0,0" Text="" Visibility="Collapsed"/>
                  <Border BorderBrush="#E2E8F0" BorderThickness="1" CornerRadius="6" Margin="0,3,0,0" Padding="4,3" Background="#FBFCFE">
                    <StackPanel>
                      <TextBlock x:Name="GroupEmptyText" Style="{StaticResource Hint}" FontSize="10.5" Text="No groups are defined in the configuration." Margin="4,3,4,3"/>
                      <ScrollViewer MaxHeight="112" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
                        <StackPanel x:Name="GroupListPanel"/>
                      </ScrollViewer>
                    </StackPanel>
                  </Border>
                </StackPanel>
              </StackPanel>
            </Border>

            <!-- 5. Account and password -->
            <Border x:Name="AccountCard" Style="{StaticResource CardTight}">
              <StackPanel>
                <TextBlock Text="7. Account and temporary password" Style="{StaticResource CardHead}"/>
                <CheckBox x:Name="UseTemporaryAccessPassCheck" Content="Use a Temporary Access Pass instead of a password" Style="{StaticResource Chk}" Margin="0,4,0,0" FontSize="11.5" ToolTip="Creates the user without a password and issues a Temporary Access Pass. The pass value is shown once and never logged or saved."/>
                <StackPanel x:Name="TapOptionsPanel" Margin="0,4,0,2">
                  <StackPanel Orientation="Horizontal">
                    <TextBlock Text="TAP lifetime (minutes):" FontSize="11" Foreground="#475569" VerticalAlignment="Center" Margin="0,0,6,0"/>
                    <TextBox x:Name="TapLifetimeInput" Style="{StaticResource Tb}" Height="26" Width="52" FontSize="11.5"/>
                    <CheckBox x:Name="TapOneTimeCheck" Content="One-time use" Style="{StaticResource Chk}" Margin="10,0,0,0" FontSize="11.5" IsChecked="True"/>
                  </StackPanel>
                  <TextBlock x:Name="TapHintText" Style="{StaticResource Hint}" FontSize="10" Margin="0,2,0,0" Text="Lifetime 10-480 minutes. Requires UserAuthenticationMethod.ReadWrite.All and a tenant TAP policy."/>
                </StackPanel>
                <Grid Margin="0,5,0,0">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="Auto"/>
                  </Grid.ColumnDefinitions>
                  <TextBox Grid.Column="0" x:Name="GeneratedPasswordBox" Style="{StaticResource Tb}" Height="29" IsReadOnly="True" FontFamily="Consolas" FontSize="13" Foreground="#17324D" Background="#F7FAFD"/>
                  <Button Grid.Column="1" x:Name="CopyPasswordButton" Content="Copy" Style="{StaticResource Btn}" Padding="6,0" Width="58" Height="29" Margin="6,0,0,0"/>
                  <Button Grid.Column="2" x:Name="RegeneratePasswordButton" Content="Regenerate" Style="{StaticResource Btn}" Padding="6,0" Width="94" Height="29" Margin="5,0,0,0"/>
                </Grid>
                <Grid Margin="0,5,0,0">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="*"/>
                  </Grid.ColumnDefinitions>
                  <TextBlock Grid.Column="0" Text="Password style" FontSize="11" Foreground="#475569" VerticalAlignment="Center" Margin="0,0,6,0"/>
                  <ComboBox Grid.Column="1" x:Name="PasswordStyleCombo" Style="{StaticResource Combo}" Height="27" Width="132" FontSize="11.5" DisplayMemberPath="Label" SelectedValuePath="Id"/>
                  <TextBlock Grid.Column="2" Text="Separator" FontSize="11" Foreground="#475569" VerticalAlignment="Center" Margin="10,0,6,0"/>
                  <ComboBox Grid.Column="3" x:Name="PasswordSeparatorCombo" Style="{StaticResource Combo}" Height="27" Width="78" FontSize="11.5" DisplayMemberPath="Label" SelectedValuePath="Id"/>
                </Grid>
                <TextBlock x:Name="PasswordStyleHintText" Style="{StaticResource Hint}" FontSize="10" Margin="0,3,0,0" Text="Memorable passwords use dictionary words plus a digit and meet the configured minimum length."/>
                <CheckBox x:Name="CustomPasswordCheck" Content="Use a custom temporary password" Style="{StaticResource Chk}" Margin="0,4,0,0"/>
                <StackPanel x:Name="CustomPasswordPanel" Visibility="Collapsed" Margin="0,0,0,0">
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="8"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0">
                      <TextBlock Text="Custom password" Style="{StaticResource LabelTight}"/>
                      <PasswordBox x:Name="CustomPasswordBox" Style="{StaticResource PwdBox}" Height="28"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2">
                      <TextBlock Text="Confirm password" Style="{StaticResource LabelTight}"/>
                      <PasswordBox x:Name="ConfirmPasswordBox" Style="{StaticResource PwdBox}" Height="28"/>
                    </StackPanel>
                  </Grid>
                  <TextBlock Style="{StaticResource Hint}" FontSize="10" Margin="0,2,0,0" Text="Minimum 8 characters with at least 3 of: uppercase, lowercase, digit, symbol. Custom passwords are never logged or saved."/>
                </StackPanel>
                <StackPanel Orientation="Horizontal" Margin="0,4,0,0">
                  <CheckBox x:Name="ForceChangeCheck" Content="Require password change at first sign-in" Style="{StaticResource Chk}" Margin="0,0,12,0" FontSize="11.5"/>
                  <CheckBox x:Name="AccountEnabledCheck" Content="Create account enabled" Style="{StaticResource Chk}" Margin="0" FontSize="11.5" ToolTip="When checked the account can sign in immediately. Clear it to create the account disabled."/>
                </StackPanel>
              </StackPanel>
            </Border>

            <!-- 6. Company logo -->
            <Border Style="{StaticResource CardTight}" Margin="0">
              <StackPanel>
                <TextBlock Text="Company logo" Style="{StaticResource CardHead}"/>
                <Grid Margin="0,5,0,0">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                  </Grid.ColumnDefinitions>
                  <Border Grid.Column="0" Width="72" Height="42" Background="#F7FAFD" BorderBrush="#DCE6F0" BorderThickness="1" CornerRadius="5" Padding="3">
                    <Image x:Name="LogoPreviewImage" Stretch="Uniform"/>
                  </Border>
                  <TextBlock Grid.Column="1" x:Name="LogoPathText" Style="{StaticResource Hint}" FontSize="10.5" Margin="8,0,8,0" VerticalAlignment="Center" Text="No logo selected. Supported formats: JPG, PNG, GIF."/>
                  <StackPanel Grid.Column="2" Orientation="Horizontal" VerticalAlignment="Center">
                    <Button x:Name="ChooseLogoButton" Content="Choose..." Style="{StaticResource BtnSmall}" Height="26" Width="74"/>
                    <Button x:Name="ClearLogoButton" Content="Clear" Style="{StaticResource BtnSmall}" Height="26" Width="50" Margin="5,0,0,0"/>
                  </StackPanel>
                </Grid>
              </StackPanel>
            </Border>
          </StackPanel>

          <!-- Right column: plan, permission readiness, collapsible activity log -->
          <Grid Grid.Column="4">
            <Grid.RowDefinitions>
              <RowDefinition Height="Auto"/>
              <RowDefinition Height="Auto"/>
              <RowDefinition Height="*"/>
            </Grid.RowDefinitions>

            <Border Grid.Row="0" Style="{StaticResource CardTight}">
              <StackPanel>
                <Grid>
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="Auto"/>
                  </Grid.ColumnDefinitions>
                  <TextBlock Grid.Column="0" Text="Validation and execution plan" Style="{StaticResource CardHead}" VerticalAlignment="Center"/>
                  <TextBlock Grid.Column="1" x:Name="PlanCountsText" Style="{StaticResource Hint}" FontSize="10.5" VerticalAlignment="Center" HorizontalAlignment="Right" Margin="6,0,8,0" Text=""/>
                  <Button Grid.Column="2" x:Name="ReviewPlanButton" Content="Review plan" Style="{StaticResource BtnSmall}" Height="25" Width="92"/>
                </Grid>
                <StackPanel Orientation="Horizontal" Margin="0,5,0,0">
                  <Button x:Name="ExportPlanButton" Content="Export plan" Style="{StaticResource BtnSmall}" Height="24" Width="86" Margin="0,0,6,0" ToolTip="Save the current plan as a text file for approval or a ticket."/>
                  <Button x:Name="ResumeFailedButton" Content="Resume failed steps" Style="{StaticResource BtnSmall}" Height="24" Width="124" Margin="0,0,6,0" ToolTip="Re-run only the failed follow-up steps of the last created user."/>
                  <Button x:Name="ImportCsvButton" Content="Import CSV" Style="{StaticResource BtnSmall}" Height="24" Width="78" Margin="0,0,6,0" ToolTip="Load a CSV file with one row per new user."/>
                  <Button x:Name="RunCsvButton" Content="Run CSV" Style="{StaticResource BtnSmall}" Height="24" Width="72" ToolTip="Dry-run or create every row in the imported CSV sequentially."/>
                </StackPanel>
                <TextBlock x:Name="CsvStatusText" Style="{StaticResource Hint}" FontSize="10" Margin="0,3,0,0" Text="Bulk CSV: no file imported." TextTrimming="CharacterEllipsis"/>
                <Border Grid.Row="1" x:Name="PlanStatusBorder" Background="#EEF2F6" BorderBrush="#D7DFE8" BorderThickness="1" CornerRadius="6" Padding="8,5" Margin="0,6,0,5">
                  <TextBlock x:Name="PlanStatusText" Text="Waiting for inputs" FontWeight="SemiBold" FontSize="11.5" Foreground="#475569" TextWrapping="Wrap"/>
                </Border>
                <Border BorderBrush="#E2E8F0" BorderThickness="1" CornerRadius="6" Background="#FBFCFE">
                  <TextBox x:Name="PlanPreviewBox" IsReadOnly="True" BorderThickness="0" Background="Transparent" FontFamily="Consolas" FontSize="10.5" Foreground="#1F2D3D" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Padding="8,6" Height="175" IsTabStop="False"/>
                </Border>
              </StackPanel>
            </Border>

            <Border Grid.Row="1" Style="{StaticResource CardTight}">
              <StackPanel>
                <TextBlock Text="Permissions and readiness" Style="{StaticResource CardHead}"/>
                <TextBlock x:Name="PermissionSummaryText" Style="{StaticResource Hint}" FontSize="10.5" Margin="0,4,0,4" Text="Connect to Microsoft Graph to capture the operator role and per-operation readiness."/>
                <TextBox x:Name="PermissionReadinessBox" IsReadOnly="True" BorderThickness="0" Background="#FBFCFE" FontFamily="Consolas" FontSize="10.5" Foreground="#1F2D3D" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Height="112" IsTabStop="False" Padding="6"/>
              </StackPanel>
            </Border>

            <Border Grid.Row="2" Style="{StaticResource CardTight}" Margin="0" VerticalAlignment="Top">
              <StackPanel>
                <Grid>
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                  </Grid.ColumnDefinitions>
                  <TextBlock Grid.Column="0" Text="Activity log" Style="{StaticResource CardHead}" VerticalAlignment="Center"/>
                  <Button Grid.Column="1" x:Name="ActivityLogToggleButton" Content="Show log" Style="{StaticResource BtnSmall}" Height="25" Width="86"/>
                </Grid>
                <TextBox x:Name="LogBox" Visibility="Collapsed" Height="248" Margin="0,6,0,0" IsReadOnly="True" BorderThickness="0" Background="#0E1A2B" Foreground="#D6E4F5" FontFamily="Consolas" FontSize="11" Padding="8,6" TextWrapping="NoWrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" IsTabStop="False"/>
              </StackPanel>
            </Border>
          </Grid>
        </Grid>
        </ScrollViewer>
      </TabItem>

      <TabItem Header="Restore" Style="{StaticResource Tab}">
        <ScrollViewer x:Name="RestoreScrollViewer" Margin="4,4,4,2" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Padding="0,0,10,0">
        <Grid>
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="1.15*" MinWidth="460"/>
            <ColumnDefinition Width="10"/>
            <ColumnDefinition Width="*" MinWidth="380"/>
          </Grid.ColumnDefinitions>

          <StackPanel Grid.Column="0">
            <Border Style="{StaticResource CardTight}">
              <StackPanel>
                <TextBlock Text="1. Export or import a permissions JSON" Style="{StaticResource CardHead}"/>
                <TextBlock Style="{StaticResource Hint}" FontSize="10.5" Margin="0,4,0,0" Text="Export the direct licenses, direct group memberships and manager of an existing user before they leave or take a break (for example interns on a summer break). Later, import that snapshot JSON - or the JSON saved when the user was created (&lt;username&gt;_onboarding_&lt;date&gt;_&lt;time&gt;.json) - to restore their access."/>
                <TextBlock Text="Existing user UPN *" Style="{StaticResource LabelTight}"/>
                <Grid>
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                  </Grid.ColumnDefinitions>
                  <TextBox Grid.Column="0" x:Name="RestoreTargetUpnInput" Style="{StaticResource Tb}" Height="29" Margin="0,0,8,0" ToolTip="UPN of the existing user whose permissions will be exported or restored. Importing a snapshot or an onboarding run JSON fills this automatically."/>
                  <Button Grid.Column="1" x:Name="RestoreExportButton" Content="Export snapshot" Style="{StaticResource Btn}" Height="29" Width="124" ToolTip="Read the user's current direct licenses, direct groups and manager and save them to a JSON file. Read-only: no changes are made to the tenant."/>
                </Grid>
                <StackPanel Orientation="Horizontal" Margin="0,8,0,0">
                  <Button x:Name="RestoreImportButton" Content="Import JSON" Style="{StaticResource Btn}" Height="29" Width="124" Margin="0,0,8,0" ToolTip="Load and validate a permissions snapshot JSON or an onboarding run JSON saved during user creation. Nothing is written to the tenant until you confirm a restore."/>
                  <Button x:Name="RestoreClearButton" Content="Clear" Style="{StaticResource Btn}" Height="29" Width="76" ToolTip="Clear the loaded snapshot or onboarding run JSON and target UPN from this tab."/>
                </StackPanel>
                <TextBlock x:Name="RestoreSnapshotStatusText" Style="{StaticResource Hint}" FontSize="10.5" Margin="0,7,0,0" Text="No permissions snapshot or onboarding run JSON is loaded."/>
              </StackPanel>
            </Border>
            <Border Style="{StaticResource CardTight}">
              <StackPanel>
                <TextBlock Text="2. Restore source preview" Style="{StaticResource CardHead}"/>
                <TextBlock Style="{StaticResource Hint}" FontSize="10.5" Margin="0,4,0,5" Text="Read-only preview of what the imported permissions snapshot or onboarding run JSON contains and what restore will try to put back. The live user is read again when the restore runs."/>
                <Border BorderBrush="#E2E8F0" BorderThickness="1" CornerRadius="6" Background="#FBFCFE">
                  <TextBox x:Name="RestorePreviewBox" IsReadOnly="True" BorderThickness="0" Background="Transparent" FontFamily="Consolas" FontSize="11" Foreground="#1F2D3D" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Padding="8,6" Height="300" IsTabStop="False" Text="No permissions snapshot or onboarding run JSON is loaded. Export a snapshot for an existing user, or import a previously exported snapshot or an onboarding run JSON."/>
                </Border>
              </StackPanel>
            </Border>
          </StackPanel>

          <StackPanel Grid.Column="2">
            <Border Style="{StaticResource CardTight}">
              <StackPanel>
                <TextBlock Text="3. Restore options" Style="{StaticResource CardHead}"/>
                <CheckBox x:Name="RestoreDryRunCheck" Content="Dry run (preview the restore only - no changes to the tenant)" Style="{StaticResource Chk}" Margin="0,6,0,0" IsChecked="True"/>
                <TextBlock x:Name="RestoreModeText" Style="{StaticResource Hint}" FontSize="10.5" Margin="0,0,0,4" Text="Restore mode: Dry run - nothing will be written to the tenant."/>
                <Button x:Name="RestoreRunButton" Content="Restore dry run" Style="{StaticResource BtnPrimary}" Height="34" HorizontalAlignment="Stretch" Margin="0,6,0,0"/>
                <TextBlock x:Name="RestoreStatusText" Style="{StaticResource Hint}" FontSize="10.5" Margin="0,7,0,0" Text="Import a permissions snapshot or onboarding run JSON, confirm the target UPN, then run a dry run to preview the restore."/>
              </StackPanel>
            </Border>
            <Border Style="{StaticResource CardTight}">
              <StackPanel>
                <TextBlock Text="What restore puts back" Style="{StaticResource CardHead}"/>
                <TextBlock Style="{StaticResource Hint}" FontSize="10.5" Margin="0,5,0,0" Text="Account enabled: if the snapshot shows an enabled account and the user is currently disabled (for example a leaver or intern account kept in the tenant), the account is re-enabled. A snapshot showing a disabled account leaves accountEnabled unchanged."/>
                <TextBlock Style="{StaticResource Hint}" FontSize="10.5" Margin="0,5,0,0" Text="Licenses: direct licenses from the snapshot are assigned, including their disabled plans. Missing or non-assignable licenses and licenses with no available seat are skipped with a warning. Licenses already assigned are updated only when their disabled plans differ."/>
                <TextBlock Style="{StaticResource Hint}" FontSize="10.5" Margin="0,5,0,0" Text="Groups: direct group memberships from the snapshot are added. Dynamic, on-premises synced and role-assignable (privileged) groups are skipped for safety and reported as warnings. Existing memberships not in the snapshot are never removed."/>
                <TextBlock Style="{StaticResource Hint}" FontSize="10.5" Margin="0,5,0,0" Text="Manager: the manager recorded in the snapshot is restored when it differs from the current manager. A snapshot without a manager leaves the current manager unchanged and records a warning."/>
                <TextBlock Style="{StaticResource Hint}" FontSize="10.5" Margin="0,5,0,0" Text="Onboarding creation JSON: the JSON run summary saved with each creation run can be imported directly instead of a snapshot. It provides the account-enabled state, licenses with disabled plans, groups and manager recorded when the account was created. Only completed creation runs (Outcome Created or CreatedWithWarnings) are accepted; dry-run and failed run files are rejected. Group safety flags are not stored in a creation JSON, so each group is re-checked live before it is added."/>
                <TextBlock Style="{StaticResource Hint}" FontSize="10.5" Margin="0,5,0,0" Text="Live restore requires the provisioning permission profile and a typed confirmation of the target UPN when safety.requireTypedConfirmation is true. Each run writes its own audit log and JSON summary in the culture-dated year and month-name folder using the target username, for example 2026\December\jdoe_onboarding_30122026_0131.log."/>
              </StackPanel>
            </Border>
          </StackPanel>
        </Grid>
        </ScrollViewer>
      </TabItem>

      <TabItem Header="Configuration" Style="{StaticResource Tab}">
        <Grid Margin="4,8,4,4">
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
          </Grid.RowDefinitions>
          <TextBlock Grid.Row="0" Style="{StaticResource Hint}" Margin="2,0,0,8" Text="Read-only view of the configuration currently loaded. Edit onboarding.config.json with setup.ps1 (the WPF configuration editor) or a text editor, validate it with -CheckConfig, then select Reload config."/>
          <Grid Grid.Row="1">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="12"/>
              <ColumnDefinition Width="*"/>
            </Grid.ColumnDefinitions>
            <Border Grid.Column="0" Style="{StaticResource Card}" Margin="0">
              <Grid>
                <Grid.RowDefinitions>
                  <RowDefinition Height="Auto"/>
                  <RowDefinition Height="*"/>
                </Grid.RowDefinitions>
                <TextBlock Grid.Row="0" Text="Criteria summary" Style="{StaticResource CardHeader}" Margin="0,0,0,8"/>
                <TextBox Grid.Row="1" x:Name="ConfigSummaryBox" IsReadOnly="True" BorderThickness="0" Background="Transparent" FontFamily="Consolas" FontSize="12" Foreground="#1F2D3D" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" IsTabStop="False"/>
              </Grid>
            </Border>
            <Border Grid.Column="2" Style="{StaticResource Card}" Margin="0">
              <Grid>
                <Grid.RowDefinitions>
                  <RowDefinition Height="Auto"/>
                  <RowDefinition Height="*"/>
                </Grid.RowDefinitions>
                <TextBlock Grid.Row="0" Text="Loaded configuration (JSON)" Style="{StaticResource CardHeader}" Margin="0,0,0,8"/>
                <TextBox Grid.Row="1" x:Name="ConfigRawBox" IsReadOnly="True" BorderThickness="0" Background="#FBFCFE" FontFamily="Consolas" FontSize="11.5" Foreground="#1F2D3D" TextWrapping="NoWrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" IsTabStop="False"/>
              </Grid>
            </Border>
          </Grid>
        </Grid>
      </TabItem>

      <TabItem Header="Help &amp; Permissions" Style="{StaticResource Tab}">
        <ScrollViewer Margin="4,8,4,4" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Padding="0,0,10,0">
          <Grid>
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="1.15*"/>
              <ColumnDefinition Width="12"/>
              <ColumnDefinition Width="*"/>
            </Grid.ColumnDefinitions>
            <StackPanel Grid.Column="0">
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="How onboarding works" Style="{StaticResource CardHeader}"/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="1. Connect to Microsoft Graph with the least-privilege delegated scopes computed from the configuration. The tool loads verified domains, subscribed SKUs and configured groups into a read-only tenant cache."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="2. Enter first and last name. The display name, username candidates and UPN are generated from the configured formats. Every candidate is checked against Entra ID for both UPN and mail nickname collisions, skipping reserved names."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="3. Select department and location. Job title, default licenses, default groups, usage location, office, company, address and language are filled in automatically. Department and location values seed further defaults."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="4. Optional: tick Contractor to remove the configured excluded groups (for example All Staff) and add the configured contractor groups. Search for and select a manager, then review the validation plan and per-operation permission readiness. Blocking errors must be resolved; warnings are shown and recorded."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="5. Create the user. In dry-run mode only validation and read-only collision checks run. In live mode the operator confirms the plan and, when configured, types the exact UPN. The worker validates again before creating anything."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="6. After creation the tool assigns the manager, licenses and group memberships, writes optional lifecycle/start-date attributes, issues an optional Temporary Access Pass (TAP) instead of a password, verifies the account, writes the audit log and JSON run summary. A generated temporary password can be copied once from the main window; a TAP value is shown once in the result and never logged or saved."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="7. Optional helpers: enter a colleague UPN to copy their configured group memberships and direct licenses at run time; record a ticket/approval reference (and optional webhook events); export the plan for approval; import a CSV for bulk onboarding (onboarding-template.csv); or use Resume failed steps to re-run only the failed follow-up steps of the last created user."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Partial success: a failure after the user is created is reported as User created successfully plus the failed step (manager assignment, license assignment, group membership, lifecycle attributes, TAP or verification) with the Graph error code and remediation. The account is never deleted automatically; fix the failed step in Microsoft 365 or use Resume failed steps, and record it in the ticket."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Resilience: every Microsoft Graph request includes the /v1.0 version segment and retries transient failures (HTTP 408/425/429/5xx and throttling) with exponential backoff, honouring Retry-After as configured in options.retry."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="8. Restore tab: export a permissions snapshot (direct licenses with disabled plans, direct group memberships and manager) for an existing user before they leave, disable the account, or take a break. Later import that snapshot JSON - or import the onboarding run JSON saved when the user was created - confirm the target UPN and run a restore. A creation JSON is accepted only when its Outcome is Created or CreatedWithWarnings; it provides the account-enabled state, licenses, groups and manager recorded at creation. Restore re-enables the account when the source shows it enabled, re-assigns direct licenses, adds safe direct groups and restores the manager. Existing access not in the source is never removed; dynamic, synced and role-assignable groups and licences without available seats are skipped with warnings."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Logs: each create, resume and restore run writes its own log in a year and month-name folder under the log folder (for example 2026\December), named &lt;username&gt;_onboarding_&lt;date&gt;_&lt;HHmm&gt;.log using the user's username scheme (for example jdoe, john.doe or doej). The date follows the Windows regional short-date field order with separators removed and two-digit day/month (for example 30122026 on a UK-region machine, 12302026 on a US-region machine, and 12052026 for 5 December in the US) and the time is 24-hour HHmm. The JSON run summary is saved beside the log with the same name and a .json extension. The session log uses the same scheme with the signed-in operator name. Exported permission snapshots default to &lt;username&gt;_permissions_&lt;date&gt;_&lt;HHmm&gt;.json. Use Change log folder to pick and remember another folder. The activity log on the main tab starts minimised and can be expanded with Show log."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Configuration editor: run setup.ps1 in the same folder for a WPF form that edits onboarding.config.json section by section (organization, username formats, locations, licenses, groups, departments, options and safety), validates the JSON with M365-Onboarding-GUI.ps1 -CheckConfig, and saves it safely. Load tenant licences with the read-only Organization.Read.All scope to see Total, Assigned and Available seats (exhausted pools are flagged) and check licences into the catalog for department defaults; usage locations and country defaults use searchable country pickers. It never stores credentials."/>
                </StackPanel>
              </Border>
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Safety controls and secrets" Style="{StaticResource CardHeader}"/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Dry run is enabled by default and is controlled by safety.dryRunDefault in the configuration. Live creation requires an explicit confirmation dialog and, when safety.requireTypedConfirmation is true, the exact UPN typed into the dialog. The Restore tab has its own dry run checkbox, enabled by default, and its own live confirmation dialog that also requires the exact target UPN when safety.requireTypedConfirmation is true."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="safety.maxCreatesPerSession caps live creations per tool session. The counter is shown in the footer and is reset only by restarting the tool."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Temporary passwords are generated with a cryptographically secure random number generator. The default memorable style joins safe dictionary words with a comma, dash or dot separator and appends a digit, always meeting 8+ characters with uppercase, lowercase and digit classes. The random style includes all four character classes and excludes ambiguous characters such as O, 0, I, l and 1. Passwords are never written to logs, JSON summaries, settings or configuration."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="The generated password is shown only in the read-only field on the form so the operator can hand it to the new starter securely. Click Copy to place it on the clipboard; the clipboard is cleared after 60 seconds if it still contains the copied value. Closing the window or selecting Start next user clears the field and the clipboard."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="The tool never stores Graph tokens, passwords or credentials. Only non-sensitive choices (config path, log folder, company logo path) are saved in %APPDATA%\M365Onboarding\settings.json."/>
                </StackPanel>
              </Border>
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="About and links" Style="{StaticResource CardHeader}"/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Microsoft 365 User Onboarding v1.6.0. Single-file PowerShell + WPF onboarding tool with tenant-derived assignable licenses, least-privilege Microsoft Graph access, permission readiness, Temporary Access Pass, lifecycle attributes, copy access, CSV bulk onboarding, retry with resume, approval hand-off, permission snapshot export and restore for returning or re-enabled accounts, restore directly from the onboarding run JSON saved at user creation, year and English month-name audit logs and JSON summaries, a WPF configuration editor (setup.ps1) with live tenant licence inventory, searchable country pickers that set the language, auto-sized buttons, unique list placeholders, unsaved-change prompts, copyable validation dialogs, automatic .bak backups, checkbox defaults and full audit logging."/>
                  <StackPanel Orientation="Horizontal" Margin="0,10,0,0">
                    <Button x:Name="GitHubLinkButton" Content="GitHub repository" Style="{StaticResource BtnSmall}" Width="132" Margin="0,0,8,0"/>
                    <Button x:Name="PortfolioLinkButton" Content="Portfolio" Style="{StaticResource BtnSmall}" Width="90" Margin="0,0,8,0"/>
                    <Button x:Name="LinkedInLinkButton" Content="LinkedIn" Style="{StaticResource BtnSmall}" Width="90"/>
                  </StackPanel>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Links open in your default web browser: the GitHub repository, the author's portfolio and LinkedIn profile."/>
                </StackPanel>
              </Border>
            </StackPanel>
            <StackPanel Grid.Column="2">
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Required Microsoft Graph permissions" Style="{StaticResource CardHeader}"/>
                  <TextBlock x:Name="HelpScopesText" Style="{StaticResource Hint}" Margin="0,8,0,0" Text=""/>
                  <TextBlock Text="Permissions and role detection" Style="{StaticResource CardHeader}"/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="options.permissionProfile selects the least-privilege delegated scopes: read-only (User.Read, User.Read.All, Group.Read.All, Organization.Read.All) or provisioning (User.Read, User.ReadWrite.All, Directory.Read.All and LicenseAssignment.ReadWrite.All, plus GroupMember.ReadWrite.All when groups are configured, UserAuthenticationMethod.ReadWrite.All when Temporary Access Pass is enabled, and User-LifeCycleInfo.ReadWrite.All when lifecycle attributes are enabled)."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="The selected profile and granted scopes determine per-operation readiness for user creation, manager assignment, license assignment, group membership, Temporary Access Pass, lifecycle attributes and verification. Each blocked operation is explained with the missing scope or profile setting and its remediation."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="The Permissions and readiness panel on the New User tab greys sections the operator cannot use. Global Administrator, User Administrator, License Administrator and Groups Administrator are detected from direct roles, group-based roles, PIM active/eligible assignments, Administrative Unit scoped assignments and custom roles. Role detection is advisory only: Microsoft Graph enforces authorisation server-side for every request."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="The operator also needs suitable Entra ID directory role assignments: User Administrator (create users, set managers and profile fields), License Administrator (assign licenses) and Groups Administrator (add group members). Custom roles with the equivalent permissions also work. Role requirements can vary with tenant settings."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Microsoft.Graph.Authentication 2.x is required. Install with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser. Exchange Online PowerShell is not required: mailboxes provision automatically after a license with Exchange Online is assigned."/>
                </StackPanel>
              </Border>
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Current session permissions" Style="{StaticResource CardHeader}"/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,4,0,8" Text="Captured when you connect to Microsoft Graph."/>
                  <TextBox x:Name="PermissionsText" IsReadOnly="True" BorderThickness="0" Background="#FBFCFE" FontFamily="Consolas" FontSize="11.5" Foreground="#1F2D3D" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" MinHeight="190" MaxHeight="340" IsTabStop="False" Padding="8"/>
                </StackPanel>
              </Border>
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Troubleshooting quick reference" Style="{StaticResource CardHeader}"/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Missing scope: the configuration gained groups, Temporary Access Pass or lifecycle attributes after connecting. Select Disconnect and Connect again so the sign-in requests the new scopes."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Temporary Access Pass failed: the tenant needs a TAP policy for the operator (and the user) and the UserAuthenticationMethod.ReadWrite.All scope. The pass value is returned only when creation succeeds."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Resume failed steps: only failed manager, license, group, lifecycle, TAP or verification steps of the last created user are retried; no new user or password is created, and a new TAP is issued only when the TAP step itself had failed. Transient Graph failures retry automatically according to options.retry."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Licenses are derived from the connected tenant's subscribed SKUs, so no hard-coded catalog is required. A license marked not assignable is missing, disabled or not applicable to users (AppliesTo); seat counts include only enabled subscriptions."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Group not resolved: verify the display name is unique, or set the group object id (GUID) in the configuration. Dynamic groups cannot be assigned manually. Synced groups may reject cloud membership changes."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Username unavailable: adjust username.formats, collision.maxAttempts or collision.suffixStart, or add reserved names to avoid."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Config invalid: run .\M365-Onboarding-GUI.ps1 -CheckConfig. Every error is listed; no PowerShell code from the configuration is ever executed. To edit safely, run .\setup.ps1 (WPF configuration editor), which validates with -CheckConfig before saving."/>
                </StackPanel>
              </Border>
            </StackPanel>
          </Grid>
        </ScrollViewer>
      </TabItem>
    </TabControl>

    <!-- Footer -->
    <Border Grid.Row="3" Background="#FFFFFF" BorderBrush="#DCE3EB" BorderThickness="0,1,0,0" Padding="16,10">
      <Grid>
        <Grid.RowDefinitions>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <Grid Grid.Row="0">
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="Auto"/>
            <ColumnDefinition Width="Auto"/>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="Auto"/>
            <ColumnDefinition Width="Auto"/>
            <ColumnDefinition Width="Auto"/>
            <ColumnDefinition Width="Auto"/>
          </Grid.ColumnDefinitions>
          <CheckBox Grid.Column="0" x:Name="DryRunCheck" Content="Dry run (no changes to the tenant)" Style="{StaticResource Chk}" VerticalAlignment="Center" Margin="0,0,14,0"/>
          <Button Grid.Column="1" x:Name="RefreshPlanButton" Content="Refresh plan" Style="{StaticResource Btn}" Width="104"/>
          <StackPanel Grid.Column="2" Orientation="Horizontal" VerticalAlignment="Center" Margin="12,0,12,0">
            <ProgressBar x:Name="BusyBar" Width="100" Height="8" IsIndeterminate="True" Foreground="#1B5E9E" Background="#E2E8F0" BorderThickness="0" Visibility="Hidden" VerticalAlignment="Center"/>
            <TextBlock x:Name="FooterStatus" Text="Starting..." FontSize="12" Foreground="#475569" Margin="10,0,0,0" VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>
          </StackPanel>
          <Button Grid.Column="3" x:Name="NextUserButton" Content="Start next user" Style="{StaticResource Btn}" Width="122" Margin="0,0,8,0" IsEnabled="False"/>
          <Button Grid.Column="4" x:Name="ChangeLogFolderButton" Content="Change log folder" Style="{StaticResource Btn}" Width="132" Margin="0,0,8,0"/>
          <Button Grid.Column="5" x:Name="OpenLogFolderButton" Content="Open logs" Style="{StaticResource Btn}" Width="92" Margin="0,0,8,0"/>
          <Button Grid.Column="6" x:Name="CreateUserButton" Content="Create user" Style="{StaticResource BtnPrimary}" Width="136"/>
        </Grid>
        <TextBlock Grid.Row="1" x:Name="LogPathText" Style="{StaticResource Hint}" Margin="0,7,0,0" Text="Log folder:"/>
      </Grid>
    </Border>
  </Grid>
</Window>
'@

# ===================================================================================================
# UI HELPERS, EVENT HANDLERS, RUNSPACE AND STARTUP
# ===================================================================================================

Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.Windows.Forms

# ---- Load the window and bind named controls --------------------------------------------------------
$xmlReader = [System.Xml.XmlReader]::Create((New-Object System.IO.StringReader($mainXaml)))
try {
    $window = [System.Windows.Markup.XamlReader]::Load($xmlReader)
} finally {
    $xmlReader.Close()
}
$script:Window = $window

$controlNames = @(
    'RootPanel', 'HeaderLogoBorder', 'HeaderLogoImage', 'HeaderOperatorText', 'HeaderProfileText', 'ConfigSummaryText', 'ConfigPathText', 'GraphStatusText', 'GraphConnectButton', 'TenantInput', 'ReloadConfigButton', 'MainTabs', 'NewUserScrollViewer', 'RestoreScrollViewer',
    'IdentityCard', 'RoleCard', 'ManagerCard', 'AccountCard', 'LicenseSectionPanel', 'GroupSectionPanel', 'LicenseHiddenHint', 'ContractorCheck', 'ContractorHintText',
    'FirstNameInput', 'LastNameInput', 'DisplayNameInput', 'DisplayNameHint', 'UsernamePreviewText', 'UsernameStatusText', 'FormatCombo', 'DomainCombo',
    'DepartmentCombo', 'LocationCombo', 'JobTitleCombo', 'UsageLocationCombo', 'OfficeValueText', 'CompanyValueText', 'AddressValueText', 'LanguageValueText',
    'ManagerInput', 'ManagerSearchButton', 'ManagerSearchStatus', 'ManagerSuggestionBorder', 'ManagerSuggestionList', 'ManagerSelectedBorder', 'ManagerSelectedText', 'ManagerClearButton',
    'LicenseEmptyText', 'LicenseListPanel', 'GroupEmptyText', 'GroupListPanel',
    'GeneratedPasswordBox', 'CopyPasswordButton', 'RegeneratePasswordButton', 'PasswordStyleCombo', 'PasswordSeparatorCombo', 'PasswordStyleHintText', 'CustomPasswordCheck', 'CustomPasswordPanel', 'CustomPasswordBox', 'ConfirmPasswordBox', 'ForceChangeCheck', 'AccountEnabledCheck',
    'LogoPreviewImage', 'LogoPathText', 'ChooseLogoButton', 'ClearLogoButton',
    'PlanCountsText', 'PlanStatusBorder', 'PlanStatusText', 'PlanPreviewBox', 'ReviewPlanButton', 'PermissionSummaryText', 'PermissionReadinessBox', 'ActivityLogToggleButton',
    'LogBox', 'ConfigSummaryBox', 'ConfigRawBox', 'HelpScopesText', 'PermissionsText', 'GitHubLinkButton', 'PortfolioLinkButton', 'LinkedInLinkButton',
    'DryRunCheck', 'RefreshPlanButton', 'CreateUserButton', 'NextUserButton', 'ChangeLogFolderButton', 'OpenLogFolderButton', 'BusyBar', 'FooterStatus', 'LogPathText',
    'VersionText', 'HeaderGitHubButton', 'LifecycleCard', 'CopyApprovalCard', 'EmployeeIdInput', 'EmployeeTypeInput', 'EmployeeHireDateInput', 'EmployeeLeaveDateInput', 'MobilePhoneInput', 'OtherMailsInput', 'ShowInAddressListCheck',
    'CopyAccessFromInput', 'TicketReferenceInput', 'UseTemporaryAccessPassCheck', 'TapOptionsPanel', 'TapLifetimeInput', 'TapOneTimeCheck', 'TapHintText',
    'ExportPlanButton', 'ResumeFailedButton', 'ImportCsvButton', 'RunCsvButton', 'CsvStatusText',
    'RestoreTargetUpnInput', 'RestoreExportButton', 'RestoreImportButton', 'RestoreClearButton', 'RestoreSnapshotStatusText',
    'RestorePreviewBox', 'RestoreDryRunCheck', 'RestoreModeText', 'RestoreRunButton', 'RestoreStatusText'
)
foreach ($controlName in $controlNames) {
    $control = $window.FindName($controlName)
    if ($null -eq $control) { throw ("The UI control '{0}' was not found in the window XAML." -f $controlName) }
    Set-Variable -Name $controlName -Value $control -Scope Script
}

# ---- Log directory and module availability ----------------------------------------------------------
$LogDirectory = [System.IO.Path]::GetFullPath($LogDirectory)
if (-not $ValidateOnly) {
    if (-not (Test-Path -LiteralPath $LogDirectory)) {
        $null = New-Item -ItemType Directory -Path $LogDirectory -Force -ErrorAction Stop
    }
}
$logUserName = 'user'
try { $logUserName = [Environment]::UserName } catch { $logUserName = [string]$env:USERNAME }
if ([string]::IsNullOrWhiteSpace($logUserName)) { $logUserName = 'user' }
$script:LogUserName = $logUserName
$script:SessionLogStartedAt = Get-Date
$logFile = Get-OnboardLogPath -Directory $LogDirectory -UserName $logUserName -At $script:SessionLogStartedAt
$script:LogFile = $logFile

$script:GraphModule = Get-Module -ListAvailable -Name 'Microsoft.Graph.Authentication' | Sort-Object Version -Descending | Select-Object -First 1
$script:GraphModuleAvailable = ($null -ne $script:GraphModule)
$graphVersionText = if ($script:GraphModuleAvailable) { [string]$script:GraphModule.Version } else { '' }
$script:GraphModuleVersionText = $graphVersionText

# ---- Configuration path resolution ------------------------------------------------------------------
try { $script:ConfigPathFull = [System.IO.Path]::GetFullPath($ConfigPath) } catch { $script:ConfigPathFull = $ConfigPath }
$script:Config = $null
$script:ConfigResult = $null
$script:Plan = $null
$script:UsernameCheck = $null
$script:ResetRequired = $false
$script:SelectedManager = $null
$script:SelectedLicenseKeys = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
$script:SelectedGroupKeys = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
$script:SuppressEvents = $false
$script:DisplayNameManual = $false
$script:QueuedUsernameCheck = $false
$script:QueuedManagerQuery = $null
$script:PendingOp = $null
$script:SearchOp = $null
$script:LastReloadError = $null
$script:PendingStartupNotice = $null
$script:ClipboardClearValue = $null
$script:LastUsernameLogged = ''
$script:CsvRows = @()
$script:CsvPath = ''
$script:LogoSavePath = ''
$script:Capabilities = $null
$script:ActivityLogExpanded = $false
$script:RestoreSnapshot = $null
$script:RestoreSnapshotJson = ''
$script:RestoreSnapshotPath = ''
$script:RestorePendingExportPath = ''
$script:RestoreLastResult = $null

# ---- Brushes ----------------------------------------------------------------------------------------
$script:BrushOk = (New-Object System.Windows.Media.BrushConverter).ConvertFromString('#0F7B3E')
$script:BrushMuted = (New-Object System.Windows.Media.BrushConverter).ConvertFromString('#64748B')
$script:BrushWarn = (New-Object System.Windows.Media.BrushConverter).ConvertFromString('#B25E09')
$script:BrushError = (New-Object System.Windows.Media.BrushConverter).ConvertFromString('#B42318')
$script:BrushNavy = (New-Object System.Windows.Media.BrushConverter).ConvertFromString('#17324D')
$script:BrushBlue = (New-Object System.Windows.Media.BrushConverter).ConvertFromString('#1B5E9E')

# ---------------------------------------------------------------------------------------------------
# UI helper functions
# ---------------------------------------------------------------------------------------------------

function Get-SelectedValueText {
    [CmdletBinding()]
    param($Combo)
    if ($null -eq $Combo) { return '' }
    if ($null -eq $Combo.SelectedValue) { return '' }
    return [string]$Combo.SelectedValue
}

function Get-AutoDisplayName {
    [CmdletBinding()]
    param([string]$FirstName, [string]$LastName)
    $parts = @((ConvertTo-OnboardText $FirstName), (ConvertTo-OnboardText $LastName)) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
    return ($parts -join ' ')
}

function Get-ActivePassword {
    [CmdletBinding()]
    param()
    if ($script:CustomPasswordCheck.IsChecked -eq $true) { return [string]$script:CustomPasswordBox.Password }
    return [string]$script:GeneratedPasswordBox.Text
}

function Clear-OnboardClipboard {
    <# Clears the clipboard only when it still contains the password this tool copied. #>
    [CmdletBinding()]
    param([switch]$Quiet)
    $value = $script:ClipboardClearValue
    if ([string]::IsNullOrEmpty($value)) { return $false }
    $cleared = $false
    try {
        if ([System.Windows.Clipboard]::ContainsText()) {
            $current = [System.Windows.Clipboard]::GetText()
            if ($current -ceq $value) {
                [System.Windows.Clipboard]::Clear()
                $cleared = $true
            }
        }
    } catch { }
    $script:ClipboardClearValue = $null
    if ($script:ClipboardClearTimer) { try { $script:ClipboardClearTimer.Stop() } catch { } }
    if ($cleared -and -not $Quiet) {
        try { Write-OnboardLog 'INFO' 'Secret' 'Temporary password cleared from the clipboard.' } catch { }
        $script:Sync.Status = 'Temporary password cleared from the clipboard.'
    }
    return $cleared
}

function Test-OnboardLogoExtension {
    <# Returns true when the path has a supported logo extension (.jpg, .jpeg, .png or .gif). #>
    [CmdletBinding()]
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return $false }
    try { $ext = [System.IO.Path]::GetExtension($Path).ToLowerInvariant() } catch { return $false }
    return (@('.jpg', '.jpeg', '.png', '.gif') -contains $ext)
}

function Resolve-OnboardLogoPath {
    <# Resolves a configured relative logo path against the configuration file folder. #>
    [CmdletBinding()]
    param([string]$LogoPath, [string]$ConfigPath)
    if ([string]::IsNullOrWhiteSpace($LogoPath)) { return '' }
    try {
        if ([System.IO.Path]::IsPathRooted($LogoPath)) { return [System.IO.Path]::GetFullPath($LogoPath) }
        $base = ''
        if (-not [string]::IsNullOrWhiteSpace($ConfigPath)) {
            try { $base = [System.IO.Path]::GetDirectoryName([System.IO.Path]::GetFullPath($ConfigPath)) } catch { $base = '' }
        }
        if ([string]::IsNullOrWhiteSpace($base)) { $base = (Get-Location).Path }
        return [System.IO.Path]::GetFullPath((Join-Path -Path $base -ChildPath $LogoPath))
    } catch { return $LogoPath }
}

function Set-OnboardLogoUi {
    <# Loads a JPG/PNG/GIF logo into the header and section preview, optionally persisting the path. #>
    [CmdletBinding()]
    param(
        [AllowEmptyString()][string]$Path = '',
        [switch]$Persist,
        [switch]$Quiet
    )
    $script:LogoPreviewImage.Source = $null
    $script:HeaderLogoImage.Source = $null
    $script:LogoSavePath = ''
    if ([string]::IsNullOrWhiteSpace($Path)) {
        $script:LogoPathText.Text = 'No logo selected. Supported formats: JPG, PNG, GIF.'
        $script:LogoPathText.ToolTip = $null
        $script:LogoPreviewImage.ToolTip = $null
        $script:HeaderLogoImage.ToolTip = $null
        $script:ClearLogoButton.IsEnabled = $false
        if ($Persist) {
            try { Save-OnboardSettings -ConfigPathValue ([string]$script:ConfigPathFull) -LogDirectoryValue ([string]$script:Sync.LogDirectory) -LogoPathValue '' } catch { }
        }
        return $true
    }
    $full = $Path
    try { $full = [System.IO.Path]::GetFullPath($Path) } catch { $full = $Path }
    if (-not (Test-OnboardLogoExtension $full) -or -not (Test-Path -LiteralPath $full)) {
        $script:LogoPathText.Text = 'Logo not loaded. Choose a JPG, PNG or GIF image file.'
        $script:ClearLogoButton.IsEnabled = $false
        if (-not $Quiet) { try { Write-OnboardLog 'WARN' 'Logo' ('Company logo not loaded (missing or unsupported file): {0}' -f $full) } catch { } }
        return $false
    }
    try {
        $bmp = New-Object System.Windows.Media.Imaging.BitmapImage
        $bmp.BeginInit()
        $bmp.CacheOption = [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad
        $bmp.CreateOptions = [System.Windows.Media.Imaging.BitmapCreateOptions]::IgnoreColorProfile
        $bmp.UriSource = New-Object System.Uri($full)
        $bmp.EndInit()
        $bmp.Freeze()
    } catch {
        $script:LogoPathText.Text = 'Logo could not be decoded. Choose another JPG, PNG or GIF image.'
        $script:ClearLogoButton.IsEnabled = $false
        if (-not $Quiet) { try { Write-OnboardLog 'WARN' 'Logo' ('Company logo could not be loaded: {0}' -f (Get-OnboardErrorText $_)) } catch { } }
        return $false
    }
    $script:LogoPreviewImage.Source = $bmp
    $script:HeaderLogoImage.Source = $bmp
    $script:HeaderLogoBorder.Visibility = [System.Windows.Visibility]::Visible
    $script:LogoPathText.Text = ('Logo: {0}' -f [System.IO.Path]::GetFileName($full))
    $script:LogoPathText.ToolTip = $full
    $script:LogoPreviewImage.ToolTip = $full
    $script:ClearLogoButton.IsEnabled = $true
    $script:LogoSavePath = $full
    if ($Persist) {
        try { Save-OnboardSettings -ConfigPathValue ([string]$script:ConfigPathFull) -LogDirectoryValue ([string]$script:Sync.LogDirectory) -LogoPathValue $full } catch { }
        if (-not $Quiet) { try { Write-OnboardLog 'ACTION' 'Logo' ('Company logo selected: {0}' -f $full) } catch { } }
    }
    return $true
}

function Initialize-OnboardLogo {
    <# Loads the saved logo, otherwise organization.logoPath from the configuration. #>
    [CmdletBinding()]
    param()
    $chosen = ''
    $savedLogo = ''
    try { if ($script:SavedSettings -and $script:SavedSettings.LogoPath) { $savedLogo = [string]$script:SavedSettings.LogoPath } } catch { $savedLogo = '' }
    if (-not [string]::IsNullOrWhiteSpace($savedLogo)) {
        $candidate = Resolve-OnboardLogoPath -LogoPath $savedLogo -ConfigPath ''
        if ((Test-OnboardLogoExtension $candidate) -and (Test-Path -LiteralPath $candidate)) { $chosen = $candidate }
        else { try { Write-OnboardLog 'WARN' 'Logo' ('Saved company logo was not found: {0}' -f $savedLogo) } catch { } }
    }
    if ([string]::IsNullOrWhiteSpace($chosen) -and $null -ne $script:Config) {
        $cfgLogo = ''
        try { $cfgLogo = [string]$script:Config.organization.logoPath } catch { $cfgLogo = '' }
        if (-not [string]::IsNullOrWhiteSpace($cfgLogo)) {
            $resolved = Resolve-OnboardLogoPath -LogoPath $cfgLogo -ConfigPath $script:ConfigPathFull
            if ((Test-OnboardLogoExtension $resolved) -and (Test-Path -LiteralPath $resolved)) { $chosen = $resolved }
            else { try { Write-OnboardLog 'WARN' 'Logo' ('Configured organization.logoPath was not found: {0}' -f $resolved) } catch { } }
        }
    }
    if (-not [string]::IsNullOrWhiteSpace($chosen)) {
        if (-not (Set-OnboardLogoUi -Path $chosen -Quiet)) { $null = Set-OnboardLogoUi -Path '' -Quiet }
    } else {
        $null = Set-OnboardLogoUi -Path '' -Quiet
    }
}

function New-OnboardUiPassword {
    <# Generates a temporary password from the selected password style/separator and configured length/word count. #>
    [CmdletBinding()]
    param()
    $cfg = $script:Config
    $length = 16
    $wordCount = 4
    $style = ''
    $separator = ''
    if ($null -ne $cfg) {
        try { $length = [int]$cfg.password.length } catch { $length = 16 }
        try { $wordCount = [int]$cfg.password.wordCount } catch { $wordCount = 4 }
        try { $style = [string]$cfg.password.style } catch { $style = '' }
        try { $separator = [string]$cfg.password.separator } catch { $separator = '' }
    }
    try { if ($script:PasswordStyleCombo.SelectedValue) { $style = [string]$script:PasswordStyleCombo.SelectedValue } } catch { }
    try { if ($script:PasswordSeparatorCombo.SelectedValue) { $separator = [string]$script:PasswordSeparatorCombo.SelectedValue } } catch { }
    if ($style -ne 'random' -and $style -ne 'memorable') { $style = 'memorable' }
    if (@(',', '-', '.') -notcontains $separator) { $separator = '-' }
    if ($style -eq 'random') { return (New-OnboardPassword -Length $length) }
    return (New-OnboardMemorablePassword -WordCount $wordCount -Separator $separator -MinLength $length)
}

function Update-PasswordStyleHint {
    <# Updates the password style description and separator availability. #>
    [CmdletBinding()]
    param()
    $style = 'memorable'
    $separator = '-'
    try { if ($script:PasswordStyleCombo.SelectedValue) { $style = [string]$script:PasswordStyleCombo.SelectedValue } } catch { }
    try { if ($script:PasswordSeparatorCombo.SelectedValue) { $separator = [string]$script:PasswordSeparatorCombo.SelectedValue } } catch { }
    $wordCount = 4
    $length = 8
    if ($script:Config) {
        try { $wordCount = [int]$script:Config.password.wordCount } catch { $wordCount = 4 }
        try { $length = [int]$script:Config.password.length } catch { $length = 8 }
    }
    if ($style -eq 'random') {
        $script:PasswordSeparatorCombo.IsEnabled = $false
        $script:PasswordStyleHintText.Text = ('Random style: mixed character classes, length {0}. Copied and cleared after 60 seconds.' -f $length)
    } else {
        $script:PasswordSeparatorCombo.IsEnabled = $true
        $sepLabel = switch ($separator) { ',' { 'comma' } '.' { 'dot' } default { 'dash' } }
        $script:PasswordStyleHintText.Text = ('Memorable: {0} dictionary words joined with a {1} plus a digit (minimum length {2}). Copied and cleared after 60 seconds.' -f $wordCount, $sepLabel, $length)
    }
}

function Initialize-OnboardPasswordSelectors {
    <# Populates the password style and separator selectors from the configuration defaults. #>
    [CmdletBinding()]
    param([switch]$KeepCurrent)
    $style = 'memorable'
    $separator = '-'
    if ($script:Config) {
        try { $style = ([string]$script:Config.password.style).ToLowerInvariant() } catch { $style = 'memorable' }
        try { $separator = [string]$script:Config.password.separator } catch { $separator = '-' }
    }
    if ($style -ne 'random' -and $style -ne 'memorable') { $style = 'memorable' }
    if (@(',', '-', '.') -notcontains $separator) { $separator = '-' }
    $oldSuppress = $script:SuppressEvents
    $script:SuppressEvents = $true
    try {
        if ($null -eq $script:PasswordStyleCombo.ItemsSource) {
            $script:PasswordStyleCombo.ItemsSource = @(
                [pscustomobject]@{ Id = 'memorable'; Label = 'Memorable words' },
                [pscustomobject]@{ Id = 'random'; Label = 'Random characters' }
            )
        }
        if ($null -eq $script:PasswordSeparatorCombo.ItemsSource) {
            $script:PasswordSeparatorCombo.ItemsSource = @(
                [pscustomobject]@{ Id = '-'; Label = 'Dash (-)' },
                [pscustomobject]@{ Id = ','; Label = 'Comma (,)' },
                [pscustomobject]@{ Id = '.'; Label = 'Dot (.)' }
            )
        }
        $currentStyle = ''
        try { $currentStyle = [string]$script:PasswordStyleCombo.SelectedValue } catch { $currentStyle = '' }
        if ((-not $KeepCurrent) -or ($currentStyle -ne 'memorable' -and $currentStyle -ne 'random')) {
            $script:PasswordStyleCombo.SelectedValue = $style
        }
        $currentSep = ''
        try { $currentSep = [string]$script:PasswordSeparatorCombo.SelectedValue } catch { $currentSep = '' }
        if ((-not $KeepCurrent) -or (@(',', '-', '.') -notcontains $currentSep)) {
            $script:PasswordSeparatorCombo.SelectedValue = $separator
        }
    } finally {
        $script:SuppressEvents = $oldSuppress
    }
    Update-PasswordStyleHint
}

function Get-OnboardContractorOptionInfo {
    <# Returns the contractor option settings, enabled flag and display names of affected groups. #>
    [CmdletBinding()]
    param()
    $enabled = $false
    $exclude = @()
    $extra = @()
    if ($null -ne $script:Config) {
        try {
            if ($script:Config.options -and $script:Config.options.contractor) {
                $enabled = [bool]$script:Config.options.contractor.enabled
                $exclude = @($script:Config.options.contractor.excludeGroupKeys | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { [string]$_ })
                $extra = @($script:Config.options.contractor.extraGroupKeys | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { [string]$_ })
            }
        } catch { $enabled = $false }
    }
    $excludeNames = [System.Collections.Generic.List[string]]::new()
    $extraNames = [System.Collections.Generic.List[string]]::new()
    foreach ($k in $exclude) {
        $g = $null
        try { $g = Get-OnboardConfigGroup -Config $script:Config -Key $k } catch { $g = $null }
        if ($null -ne $g -and -not [string]::IsNullOrWhiteSpace([string]$g.displayName)) { $excludeNames.Add([string]$g.displayName) } else { $excludeNames.Add($k) }
    }
    foreach ($k in $extra) {
        $g = $null
        try { $g = Get-OnboardConfigGroup -Config $script:Config -Key $k } catch { $g = $null }
        if ($null -ne $g -and -not [string]::IsNullOrWhiteSpace([string]$g.displayName)) { $extraNames.Add([string]$g.displayName) } else { $extraNames.Add($k) }
    }
    return [pscustomobject]@{
        Enabled      = $enabled
        ExcludeKeys  = @($exclude)
        ExtraKeys    = @($extra)
        ExcludeNames = @($excludeNames)
        ExtraNames   = @($extraNames)
    }
}

function Update-ContractorUi {
    <# Shows or hides the contractor checkbox and describes which groups it changes. #>
    [CmdletBinding()]
    param()
    $info = Get-OnboardContractorOptionInfo
    $oldSuppress = $script:SuppressEvents
    $script:SuppressEvents = $true
    try {
        if ($info.Enabled) {
            $script:ContractorCheck.Visibility = [System.Windows.Visibility]::Visible
            $script:ContractorHintText.Visibility = [System.Windows.Visibility]::Visible
            $excludeText = if (@($info.ExcludeNames).Count -gt 0) { @($info.ExcludeNames) -join ', ' } else { '(none)' }
            $extraText = if (@($info.ExtraNames).Count -gt 0) { @($info.ExtraNames) -join ', ' } else { '(none)' }
            $hint = 'Contractor: removes {0}; adds {1}.' -f $excludeText, $extraText
            $script:ContractorHintText.Text = $hint
            $script:ContractorCheck.ToolTip = $hint
        } else {
            $script:ContractorCheck.Visibility = [System.Windows.Visibility]::Collapsed
            $script:ContractorHintText.Visibility = [System.Windows.Visibility]::Collapsed
            $script:ContractorCheck.IsChecked = $false
        }
    } finally {
        $script:SuppressEvents = $oldSuppress
    }
}

function Apply-ContractorSelectionUi {
    <# Applies or restores the configured contractor group selection in the UI without changing licenses. #>
    [CmdletBinding()]
    param([bool]$Checked)
    $info = Get-OnboardContractorOptionInfo
    if (-not $info.Enabled) { return }
    if ($Checked) {
        foreach ($k in @($info.ExcludeKeys)) { [void]$script:SelectedGroupKeys.Remove($k) }
        foreach ($k in @($info.ExtraKeys)) {
            if ($null -ne (Get-OnboardConfigGroup -Config $script:Config -Key $k)) { [void]$script:SelectedGroupKeys.Add($k) }
        }
    } else {
        foreach ($k in @($info.ExtraKeys)) { [void]$script:SelectedGroupKeys.Remove($k) }
        foreach ($k in @($info.ExcludeKeys)) {
            if ($null -ne (Get-OnboardConfigGroup -Config $script:Config -Key $k)) { [void]$script:SelectedGroupKeys.Add($k) }
        }
    }
    Update-LicenseGroupLists
}

function Update-ActivityLogLayout {
    <# Shows or hides the activity log panel on the main tab. The log starts minimised. #>
    [CmdletBinding()]
    param()
    if ($script:ActivityLogExpanded) {
        $script:LogBox.Visibility = [System.Windows.Visibility]::Visible
        $script:ActivityLogToggleButton.Content = 'Hide log'
        try { $script:LogBox.ScrollToEnd() } catch { }
    } else {
        $script:LogBox.Visibility = [System.Windows.Visibility]::Collapsed
        $script:ActivityLogToggleButton.Content = 'Show log'
    }
}

function Open-OnboardExternalLink {
    <# Opens a fixed trusted documentation or profile link in the default browser. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Url, [string]$Label = '')
    $allowed = @(
        'https://github.com/ChrisMunnPS/m365-onboarding',
        'https://chrismunnps.github.io/',
        'https://www.linkedin.com/in/chrismunn/'
    )
    if ($allowed -notcontains $Url) { return $false }
    try {
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = $Url
        $psi.UseShellExecute = $true
        $null = [System.Diagnostics.Process]::Start($psi)
        try { Write-OnboardLog 'ACTION' 'Links' ('Opened {0}: {1}' -f $(if ($Label) { $Label } else { 'link' }), $Url) } catch { }
        return $true
    } catch {
        try { Write-OnboardLog 'WARN' 'Links' ('Could not open {0}: {1}' -f $Url, (Get-OnboardErrorText $_)) } catch { }
        return $false
    }
}

function Switch-OnboardLogDirectory {
    <# Switches the active session log to a new folder, writes a fresh header and remembers the folder. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Directory)
    $dir = ([string]$Directory).Trim()
    if ([string]::IsNullOrWhiteSpace($dir)) { return $false }
    try { $full = [System.IO.Path]::GetFullPath($dir) } catch { $full = $dir }
    if (-not (Test-Path -LiteralPath $full)) {
        $null = New-Item -ItemType Directory -Path $full -Force -ErrorAction Stop
    }
    if (-not (Test-Path -LiteralPath $full -PathType Container)) { return $false }
    $newLog = Get-OnboardLogPath -Directory $full -UserName ([string]$script:LogUserName) -At (Get-Date)
    $graphText = ''
    if ($script:GraphModuleAvailable) { $graphText = [string]$script:GraphModuleVersionText }
    try { Write-OnboardLogHeader -LogFile $newLog -Note 'Log folder selected by the operator. Entries before this point remain in the previous session log.' -GraphModuleVersion $graphText } catch { return $false }
    $script:LogFile = $newLog
    $script:LogDirectory = $full
    if ($null -ne $script:Sync) {
        $script:Sync.LogFile = $newLog
        $script:Sync.LogDirectory = $full
    }
    try { Save-OnboardSettings -ConfigPathValue ([string]$script:ConfigPathFull) -LogDirectoryValue $full } catch { }
    try { Write-OnboardLog 'OK' 'Logging' ('Session log folder changed to {0}. New session log: {1}' -f $full, $newLog) } catch { }
    if ($null -ne $script:Sync) { $script:Sync.Status = ('Log folder changed to {0}.' -f $full) }
    Update-UiChrome
    return $true
}

function Select-OnboardLogFolder {
    <# Shows a folder picker and switches the session log when the operator confirms. #>
    [CmdletBinding()]
    param()
    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    try {
        $dialog.Description = 'Choose the folder for Microsoft 365 onboarding logs'
        $dialog.ShowNewFolderButton = $true
        try { if ($null -ne $script:Sync -and (Test-Path -LiteralPath ([string]$script:Sync.LogDirectory))) { $dialog.SelectedPath = [string]$script:Sync.LogDirectory } } catch { }
        $result = $dialog.ShowDialog()
        if ($result -ne [System.Windows.Forms.DialogResult]::OK) { return $false }
        if ([string]::IsNullOrWhiteSpace([string]$dialog.SelectedPath)) { return $false }
        return (Switch-OnboardLogDirectory -Directory ([string]$dialog.SelectedPath))
    } finally {
        $dialog.Dispose()
    }
}

function Select-OnboardLogoFile {
    <# Shows a JPG/PNG/GIF picker, previews the logo and remembers it. #>
    [CmdletBinding()]
    param()
    $dialog = New-Object Microsoft.Win32.OpenFileDialog
    $dialog.Title = 'Choose a company logo'
    $dialog.Filter = 'Logo images (*.jpg;*.jpeg;*.png;*.gif)|*.jpg;*.jpeg;*.png;*.gif|All files (*.*)|*.*'
    $dialog.CheckFileExists = $true
    $dialog.Multiselect = $false
    $ok = $false
    try { $ok = [bool]$dialog.ShowDialog($script:Window) } catch { $ok = [bool]$dialog.ShowDialog() }
    if (-not $ok) { return $false }
    $path = [string]$dialog.FileName
    $loaded = Set-OnboardLogoUi -Path $path -Persist
    if ($loaded) {
        if ($null -ne $script:Sync) { $script:Sync.Status = 'Company logo updated.' }
        try { Write-OnboardLog 'OK' 'Logo' ('Company logo selected: {0}' -f $path) } catch { }
    } else {
        [System.Windows.MessageBox]::Show($script:Window, 'The selected file is not a readable JPG, PNG or GIF image.', 'Company logo', 'OK', 'Warning') | Out-Null
    }
    Update-UiChrome
    return $loaded
}

function Clear-OnboardLogoUi {
    <# Clears the company logo preview and the remembered logo path. #>
    [CmdletBinding()]
    param()
    $null = Set-OnboardLogoUi -Path '' -Persist
    if ($null -ne $script:Sync) { $script:Sync.Status = 'Company logo cleared.' }
    try { Write-OnboardLog 'ACTION' 'Logo' 'Company logo cleared by the operator.' } catch { }
    Update-UiChrome
}

function Update-PermissionReadiness {
    <# Refreshes advisory role capabilities, greys sections the operator cannot use and explains per-operation readiness. #>
    [CmdletBinding()]
    param()
    $sync = $script:Sync
    if ($null -eq $sync) { return }
    $profile = Get-OnboardPermissionProfile -Config $script:Config
    $profileLabel = if ($profile -eq 'readonly') { 'read-only' } else { 'provisioning' }
    $caps = Get-OnboardOperatorCapabilities -Permission $sync.Permissions -Profile $profile
    $script:Capabilities = $caps

    $grey = 0.52
    $userEnabled = [bool]$caps.CanManageUsers
    $licEnabled = [bool]$caps.CanManageLicenses
    $grpEnabled = [bool]$caps.CanManageGroups
    foreach ($card in @($script:IdentityCard, $script:RoleCard, $script:ManagerCard, $script:AccountCard)) {
        if ($null -eq $card) { continue }
        $card.IsEnabled = $userEnabled
        $card.Opacity = if ($userEnabled) { 1.0 } else { $grey }
    }
    if ($script:LicenseSectionPanel) {
        $script:LicenseSectionPanel.IsEnabled = $licEnabled
        $script:LicenseSectionPanel.Opacity = if ($licEnabled) { 1.0 } else { $grey }
    }
    if ($script:GroupSectionPanel) {
        $script:GroupSectionPanel.IsEnabled = $grpEnabled
        $script:GroupSectionPanel.Opacity = if ($grpEnabled) { 1.0 } else { $grey }
    }

    $connLabel = if ($sync.GraphConnected) { 'connected' } else { 'not connected' }
    $script:HeaderProfileText.Text = ('Permission profile: {0} ({1})' -f $profileLabel, $connLabel)

    $summary = [System.Collections.Generic.List[string]]::new()
    $summary.Add(('Profile: {0} ({1})' -f $profileLabel, $connLabel))
    if ($sync.GraphConnected -and $null -ne $sync.Permissions -and $sync.Permissions.Graph) {
        $active = @($caps.ActiveRoles | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
        if ($active.Count -gt 0) { $summary.Add(('Roles (advisory): {0}' -f ($active -join ', '))) }
        else { $summary.Add('Roles (advisory): none reported') }
        if (@($caps.EligibleRoles).Count -gt 0) { $summary.Add(('PIM eligible (activate to use): {0}' -f (@($caps.EligibleRoles) -join ', '))) }
        if (@($caps.CustomRoles).Count -gt 0) { $summary.Add(('Custom role(s): {0} - permissions cannot be inferred' -f (@($caps.CustomRoles) -join ', '))) }
        if (@($caps.AdministrativeUnitRoles).Count -gt 0) {
            $auText = (@($caps.AdministrativeUnitRoles) | ForEach-Object { '{0} @ {1}' -f [string]$_.Role, $(if ([string]::IsNullOrWhiteSpace([string]$_.Scope)) { 'administrative unit' } else { [string]$_.Scope }) }) -join '; '
            $summary.Add(('Administrative Unit scope: {0}' -f $auText))
        }
        $summary.Add(('Sections: users {0} | licenses {1} | groups {2} (advisory; Graph enforces access)' -f $(if ($userEnabled) { 'available' } else { 'greyed' }), $(if ($licEnabled) { 'available' } else { 'greyed' }), $(if ($grpEnabled) { 'available' } else { 'greyed' })))
        $firstNote = @($caps.Notes | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | Select-Object -First 1)
        if ($firstNote.Count -gt 0) { $summary.Add([string]$firstNote[0]) }
    } else {
        $summary.Add('Connect to Microsoft Graph to capture delegated scopes and directory roles.')
    }
    $script:PermissionSummaryText.Text = ($summary -join [Environment]::NewLine)

    if ($null -eq $script:Config) {
        $script:PermissionReadinessBox.Text = 'Load a valid configuration to evaluate per-operation permission readiness.'
        return
    }
    $ops = @(Get-OnboardOperationReadiness -Config $script:Config -Sync $sync)
    $lines = [System.Collections.Generic.List[string]]::new()
    foreach ($op in $ops) {
        $roleBlocked = $false
        $roleText = ''
        switch ([string]$op.Operation) {
            'CreateUser' {
                if (-not $userEnabled) { $roleBlocked = $true; $roleText = 'requires Global Administrator, User Administrator or an equivalent custom role' }
            }
            'AssignManager' {
                if (-not $userEnabled) { $roleBlocked = $true; $roleText = 'requires Global Administrator, User Administrator or an equivalent custom role' }
            }
            'AssignLicenses' {
                if (-not $licEnabled) { $roleBlocked = $true; $roleText = 'requires Global Administrator, License Administrator or an equivalent custom role' }
            }
            'AddGroupMembership' {
                if (-not $grpEnabled) { $roleBlocked = $true; $roleText = 'requires Global Administrator, Groups Administrator or an equivalent custom role' }
            }
        }
        if (-not [bool]$op.Allowed) {
            $line = '[BLOCKED] {0}: {1}' -f [string]$op.Label, [string]$op.Reason
            if (-not [string]::IsNullOrWhiteSpace([string]$op.Remediation)) { $line += (' | Remediation: {0}' -f [string]$op.Remediation) }
            $lines.Add($line)
        } elseif ($roleBlocked) {
            $lines.Add(('[ROLE ADVISORY] {0}: delegated scopes are granted, but detected roles may not permit it ({1}). Graph enforces access when the step runs.' -f [string]$op.Label, $roleText))
        } else {
            $lines.Add(('[READY] {0}: delegated requirement {1} is satisfied.' -f [string]$op.Label, (@($op.RequiredScopes) -join ', ')))
        }
    }
    $script:PermissionReadinessBox.Text = ($lines -join [Environment]::NewLine)
}

function Get-OnboardConfigSummaryText {
    <# Builds the read-only configuration summary shown on the Configuration tab. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Result)

    $nl = [Environment]::NewLine
    $lines = [System.Collections.Generic.List[string]]::new()
    $lines.Add('MICROSOFT 365 USER ONBOARDING CONFIGURATION')
    $lines.Add(('File       : {0}' -f [string]$Result.Path))
    $lines.Add(('Loaded (UTC): {0}' -f ([string]$Result.LoadedAt)))
    $lines.Add('')
    if (-not $Result.Ok) {
        $lines.Add('STATUS: INVALID - fix the errors below, then select Reload config.')
        $lines.Add('')
        $lines.Add(('Errors ({0}):' -f @($Result.Errors).Count))
        foreach ($e in @($Result.Errors)) { $lines.Add(('  - {0}' -f [string]$e)) }
        $lines.Add('')
    } else {
        $lines.Add('STATUS: VALID')
        $lines.Add('')
    }
    if (@($Result.Warnings).Count -gt 0) {
        $lines.Add(('Warnings ({0}):' -f @($Result.Warnings).Count))
        foreach ($w in @($Result.Warnings)) { $lines.Add(('  - {0}' -f [string]$w)) }
        $lines.Add('')
    }
    if ($null -eq $Result.Config) { return ($lines -join $nl) }
    $cfg = $Result.Config

    $lines.Add('ORGANIZATION')
    $lines.Add(('  Display name          : {0}' -f [string]$cfg.organization.displayName))
    $lines.Add(('  Company name          : {0}' -f [string]$cfg.organization.companyName))
    $lines.Add(('  Default domain        : {0}' -f [string]$cfg.organization.defaultDomain))
    $lines.Add(('  Allowed domains       : {0}' -f (@($cfg.organization.allowedDomains) -join ', ')))
    $lines.Add(('  Default usage location: {0}' -f [string]$cfg.organization.defaultUsageLocation))
    $lines.Add(('  Default language      : {0}' -f [string]$cfg.organization.defaultLanguage))
    $lines.Add(('  Company logo          : {0}' -f $(if ($cfg.organization.logoPath) { [string]$cfg.organization.logoPath } else { '(none - choose one in the UI)' })))
    $lines.Add(('  Permission profile    : {0}' -f (Get-OnboardPermissionProfile -Config $cfg)))
    $lines.Add('')

    $lines.Add('USERNAME RULES')
    $lines.Add(('  Max local-part length : {0}    Lowercase: {1}    Strip diacritics: {2}' -f [int]$cfg.username.maxLength, [bool]$cfg.username.lowercase, [bool]$cfg.username.stripDiacritics))
    $lines.Add(('  Collisions            : try {0} suffixes starting at {1}' -f [int]$cfg.username.collision.maxAttempts, [int]$cfg.username.collision.suffixStart))
    $lines.Add('  Formats (priority order, enabled only):')
    $fi = 1
    foreach ($f in @($cfg.username.formats)) {
        $lines.Add(('    {0}. {1,-14} pattern {2,-14} ({3})' -f $fi, [string]$f.id, [string]$f.pattern, [string]$f.label))
        $fi++
    }
    if (@($cfg.username.reserved).Count -gt 0) {
        $lines.Add(('  Reserved local parts  : {0}' -f (@($cfg.username.reserved) -join ', ')))
    } else {
        $lines.Add('  Reserved local parts  : (none)')
    }
    $lines.Add('')

    $lines.Add('USAGE LOCATIONS')
    foreach ($u in @($cfg.usageLocations)) {
        $mark = if ($u.isDefault) { ' (default)' } else { '' }
        $lines.Add(('  {0} - {1}{2}' -f [string]$u.code, [string]$u.name, $mark))
    }
    $lines.Add('')

    $lines.Add('LOCATIONS')
    foreach ($loc in @($cfg.locations)) {
        $lines.Add(('  [{0}] {1} | usage {2} | office {3} | {4}' -f [string]$loc.id, [string]$loc.name, [string]$loc.usageLocation, $(if ($loc.office) { [string]$loc.office } else { '(none)' }), $(if ($loc.city) { [string]$loc.city } else { '(no city)' })))
        $detail = @()
        if ($loc.companyName) { $detail += ('company ' + [string]$loc.companyName) }
        if ($loc.streetAddress) { $detail += ('street ' + [string]$loc.streetAddress) }
        if ($loc.postalCode) { $detail += ('postal ' + [string]$loc.postalCode) }
        if ($loc.country) { $detail += ('country ' + [string]$loc.country) }
        if ($loc.phone) { $detail += ('phone ' + [string]$loc.phone) }
        if ($loc.preferredLanguage) { $detail += ('language ' + [string]$loc.preferredLanguage) }
        if ($detail.Count -gt 0) { $lines.Add(('        {0}' -f ($detail -join ' | '))) }
    }
    $lines.Add('')

    $lines.Add('DEPARTMENTS')
    foreach ($d in @($cfg.departments)) {
        $dl = if ($d.defaultLocationId) { [string]$d.defaultLocationId } else { '(none)' }
        $lines.Add(('  [{0}] {1} | default location {2} | default title {3}' -f [string]$d.id, [string]$d.name, $dl, $(if ($d.defaultJobTitle) { [string]$d.defaultJobTitle } else { '(none)' })))
        if (@($d.jobTitles).Count -gt 0) { $lines.Add(('        job titles : {0}' -f (@($d.jobTitles) -join '; '))) }
        $lines.Add(('        licenses   : {0}' -f $(if (@($d.licenseKeys).Count -gt 0) { (@($d.licenseKeys) -join ', ') } else { '(none)' })))
        $lines.Add(('        groups     : {0}' -f $(if (@($d.groupKeys).Count -gt 0) { (@($d.groupKeys) -join ', ') } else { '(none)' })))
    }
    $lines.Add('')

    $lines.Add('LICENSE CATALOG')
    if (@($cfg.licenses).Count -eq 0) { $lines.Add('  (none - license assignment is disabled, LicenseAssignment.ReadWrite.All is not requested)') }
    foreach ($l in @($cfg.licenses)) {
        $lines.Add(('  [{0}] {1} | skuPartNumber {2} | disabledPlans {3}' -f [string]$l.key, [string]$l.displayName, [string]$l.skuPartNumber, @($l.disabledPlans).Count))
    }
    $lines.Add('')

    $lines.Add('GROUP CATALOG')
    if (@($cfg.groups).Count -eq 0) { $lines.Add('  (none - group assignment is disabled, GroupMember.ReadWrite.All is not requested)') }
    foreach ($g in @($cfg.groups)) {
        $lines.Add(('  [{0}] {1} | id {2}' -f [string]$g.key, [string]$g.displayName, $(if ($g.id) { [string]$g.id } else { '(resolved by unique display name)' })))
    }
    $lines.Add('')

    if ($cfg.options) {
        $lines.Add('OPTIONS')
        $lines.Add(('  Permission profile          : {0}' -f (Get-OnboardPermissionProfile -Config $cfg)))
        $lines.Add(('  Hide group-assigned licenses: {0}' -f [bool]$cfg.options.hideGroupAssignedLicenses))
        if ($cfg.options.contractor) {
            $exKeys = @($cfg.options.contractor.excludeGroupKeys) -join ', '
            $exExtra = @($cfg.options.contractor.extraGroupKeys) -join ', '
            $lines.Add(('  Contractor mode             : enabled={0}; removes [{1}]; adds [{2}]' -f [bool]$cfg.options.contractor.enabled, $(if ($exKeys) { $exKeys } else { '(none)' }), $(if ($exExtra) { $exExtra } else { '(none)' })))
        }
        $lines.Add('')
    }

    $lines.Add('DEFAULTS, REQUIREMENTS AND SAFETY')
    $lines.Add(('  Defaults    : department={0}, location={1}, accountEnabled={2}' -f $(if ($cfg.defaults.departmentId) { [string]$cfg.defaults.departmentId } else { '(none)' }), $(if ($cfg.defaults.locationId) { [string]$cfg.defaults.locationId } else { '(none)' }), [bool]$cfg.defaults.accountEnabled))
    $req = @()
    if ($cfg.requirements.requireDepartment) { $req += 'department' }
    if ($cfg.requirements.requireLocation) { $req += 'location' }
    if ($cfg.requirements.requireJobTitle) { $req += 'job title' }
    if ($cfg.requirements.requireManager) { $req += 'manager' }
    if ($cfg.requirements.requireLicense) { $req += 'license' }
    if ($cfg.requirements.requireAtLeastOneGroup) { $req += 'group' }
    $lines.Add(('  Required    : {0}' -f $(if ($req.Count -gt 0) { $req -join ', ' } else { '(nothing beyond names, username, location and usage location)' })))
    $pwdStyle = 'memorable'
    $pwdWordCount = 4
    $pwdSep = '-'
    try { if ($cfg.password.style) { $pwdStyle = [string]$cfg.password.style } } catch { }
    try { if ($cfg.password.wordCount) { $pwdWordCount = [int]$cfg.password.wordCount } } catch { }
    try { if ($cfg.password.separator) { $pwdSep = [string]$cfg.password.separator } } catch { }
    $lines.Add(('  Password    : style={0}; length {1}; words {2}; separator "{3}"; require change at first sign-in = {4}' -f $pwdStyle, [int]$cfg.password.length, $pwdWordCount, $pwdSep, [bool]$cfg.password.requireChangeNextSignIn))
    $lines.Add(('  Safety      : dryRunDefault={0}; requireTypedConfirmation={1}; maxCreatesPerSession={2}' -f [bool]$cfg.safety.dryRunDefault, [bool]$cfg.safety.requireTypedConfirmation, [int]$cfg.safety.maxCreatesPerSession))
    $lines.Add(('  Logging     : writeJsonSummary={0}' -f [bool]$cfg.logging.writeJsonSummary))
    $lines.Add('')

    $lines.Add('MICROSOFT GRAPH DELEGATED SCOPES REQUESTED')
    foreach ($s in @(Get-OnboardRequiredScopes -Config $cfg)) { $lines.Add(('  - {0}' -f [string]$s)) }

    return ($lines -join $nl)
}

function Get-OnboardScopesHelpText {
    [CmdletBinding()]
    param()
    $lines = [System.Collections.Generic.List[string]]::new()
    if ($null -eq $script:Config) {
        $lines.Add('No valid configuration is loaded.')
        return ($lines -join [Environment]::NewLine)
    }
    $profile = Get-OnboardPermissionProfile -Config $script:Config
    $scopes = @(Get-OnboardRequiredScopes -Config $script:Config -Profile $profile)
    $lines.Add(('Permission profile: {0}' -f $(if ($profile -eq 'readonly') { 'read-only (no write scopes)' } else { 'provisioning' })))
    $lines.Add('Requested when connecting:')
    $lines.Add(('  {0}' -f ($scopes -join ', ')))
    $lines.Add('')
    $lines.Add('Why each scope is needed:')
    if ($profile -eq 'readonly') {
        $lines.Add('  User.Read - read the signed-in operator profile (/me).')
        $lines.Add('  User.Read.All - read tenant users, manager details and collision checks (read-only).')
        $lines.Add('  Group.Read.All - read groups, group members and role-assignable groups for validation and role guidance.')
        $lines.Add('  Organization.Read.All - read verified domains, subscribed SKUs, organization details and directory role data.')
        $lines.Add('  No write scopes are requested in the read-only profile; user creation, license assignment and group changes are disabled.')
    } else {
        $lines.Add('  User.Read - read the signed-in operator profile (/me).')
        $lines.Add('  User.ReadWrite.All - create users, read users, verify the created account and assign the manager.')
        $lines.Add('  Directory.Read.All - read verified domains, subscribed SKUs, group objects and directory role data used by validation and role guidance.')
        if ($scopes -contains 'LicenseAssignment.ReadWrite.All') {
            $lines.Add('  LicenseAssignment.ReadWrite.All - assign the configured license plans (assignLicense) when a license catalog is configured.')
        } else {
            $lines.Add('  LicenseAssignment.ReadWrite.All is NOT requested because the license catalog is empty.')
        }
        if ($scopes -contains 'GroupMember.ReadWrite.All') {
            $lines.Add('  GroupMember.ReadWrite.All - add the new user to configured groups when a group catalog is configured.')
        } else {
            $lines.Add('  GroupMember.ReadWrite.All is NOT requested because the group catalog is empty.')
        }
        $lines.Add('  Not used: User.Create alone is not requested because the workflow also reads and updates users. Exchange Online permissions are not requested because mailboxes provision automatically after license assignment.')
    }
    return ($lines -join [Environment]::NewLine)
}

function Update-ConfigViews {
    [CmdletBinding()]
    param()
    $result = $script:ConfigResult
    if ($null -ne $script:Config) {
        $cfg = $script:Config
        $summary = '{0}  |  {1}  |  {2} departments  |  {3} locations  |  {4} licenses  |  {5} groups' -f [string]$cfg.organization.displayName, [string]$cfg.organization.defaultDomain, @($cfg.departments).Count, @($cfg.locations).Count, @($cfg.licenses).Count, @($cfg.groups).Count
        $script:ConfigSummaryText.Text = $summary
        $loaded = ''
        if ($result) { try { $loaded = ([datetime]::Parse([string]$result.LoadedAt)).ToLocalTime().ToString('yyyy-MM-dd HH:mm') } catch { $loaded = [string]$result.LoadedAt } }
        $pathText = 'Config: {0}' -f $script:ConfigPathFull
        if ($loaded) { $pathText += ('  |  Loaded {0}' -f $loaded) }
        if ($script:LastReloadError) { $pathText += ('  |  Last reload failed at {0}; previous valid configuration is still active' -f $script:LastReloadError) }
        $script:ConfigPathText.Text = $pathText
        $script:ConfigSummaryText.Foreground = $script:BrushNavy
    } else {
        $script:ConfigSummaryText.Text = 'No valid configuration is loaded - fix onboarding.config.json and select Reload config.'
        $script:ConfigSummaryText.Foreground = $script:BrushError
        $script:ConfigPathText.Text = ('Config: {0}' -f $script:ConfigPathFull)
    }
    if ($result) {
        $script:ConfigSummaryBox.Text = Get-OnboardConfigSummaryText -Result $result
        $script:ConfigRawBox.Text = [string]$result.RawJson
    } else {
        $script:ConfigSummaryBox.Text = 'No configuration has been read yet.'
        $script:ConfigRawBox.Text = ''
    }
    $script:HelpScopesText.Text = Get-OnboardScopesHelpText
}

function Format-OnboardPermissionText {
    [CmdletBinding()]
    param()
    $nl = [Environment]::NewLine
    if (-not $script:Sync.GraphConnected -or $null -eq $script:Sync.Permissions) {
        return ('Not connected.' + $nl + $nl + 'Connect to Microsoft Graph to capture the operator, tenant, granted scopes and directory roles.')
    }
    $p = $script:Sync.Permissions.Graph
    $lines = [System.Collections.Generic.List[string]]::new()
    $lines.Add(('Captured (UTC)  : {0}' -f [string]$script:Sync.Permissions.CapturedAt))
    $lines.Add(('Operator account: {0}' -f $(if ($p.Account) { [string]$p.Account } else { '(not reported)' })))
    $lines.Add(('Operator name   : {0}' -f $(if ($p.DisplayName) { [string]$p.DisplayName } else { '(not reported)' })))
    $lines.Add(('Tenant          : {0}' -f $(if ($p.TenantName) { [string]$p.TenantName } else { '(not reported)' })))
    $lines.Add(('Tenant ID       : {0}' -f $(if ($p.TenantId) { [string]$p.TenantId } else { '(not reported)' })))
    $lines.Add(('Initial domain  : {0}' -f $(if ($p.TenantDomain) { [string]$p.TenantDomain } else { '(not reported)' })))
    $lines.Add(('Auth / app      : {0} / {1}' -f [string]$p.AuthType, [string]$p.AppName))
    $lines.Add('')
    $lines.Add('Granted delegated scopes:')
    foreach ($s in @($p.Scopes)) { $lines.Add(('  - {0}' -f [string]$s)) }
    if (@($p.MissingRequiredScopes).Count -gt 0) {
        $lines.Add('')
        $lines.Add('MISSING required scopes at connection time:')
        foreach ($s in @($p.MissingRequiredScopes)) { $lines.Add(('  - {0}' -f [string]$s)) }
    }
    $lines.Add('')
    $lines.Add('Directory roles reported by Graph (direct + group-based + PIM active):')
    if (@($p.DirectoryRoles).Count -gt 0) {
        foreach ($r in @($p.DirectoryRoles)) { $lines.Add(('  - {0}' -f [string]$r)) }
    } else {
        $lines.Add('  (none reported - roles may be held via PIM eligibility, or the list could not be read)')
    }
    $lines.Add('')
    $lines.Add('Role detection detail (advisory):')
    $lines.Add(('  Direct role assignments : {0}' -f $(if (@($p.DirectRoles).Count -gt 0) { (@($p.DirectRoles) -join ', ') } else { '(none)' })))
    $lines.Add(('  Group-based roles       : {0}' -f $(if (@($p.GroupBasedRoles).Count -gt 0) { (@($p.GroupBasedRoles) -join ', ') } else { '(none)' })))
    $lines.Add(('  PIM active roles        : {0}' -f $(if (@($p.PimActiveRoles).Count -gt 0) { (@($p.PimActiveRoles) -join ', ') } else { '(none reported)' })))
    $lines.Add(('  PIM eligible roles      : {0}' -f $(if (@($p.PimEligibleRoles).Count -gt 0) { (@($p.PimEligibleRoles) -join ', ') } else { '(none reported)' })))
    $lines.Add(('  Custom roles            : {0}' -f $(if (@($p.CustomRoles).Count -gt 0) { (@($p.CustomRoles) -join ', ') } else { '(none)' })))
    if (@($p.AdministrativeUnitAssignments).Count -gt 0) {
        $auText = (@($p.AdministrativeUnitAssignments) | ForEach-Object { '{0} @ {1}' -f [string]$_.Role, [string]$_.Scope }) -join '; '
        $lines.Add(('  Administrative Unit     : {0}' -f $auText))
    } else {
        $lines.Add('  Administrative Unit     : (none reported)')
    }
    $lines.Add(('  Role-assignable groups  : {0}' -f $(if (@($p.RoleAssignableGroups).Count -gt 0) { (@($p.RoleAssignableGroups) -join ', ') } else { '(none)' })))
    if (@($p.RoleDetectionNotes).Count -gt 0) {
        $lines.Add('  Detection notes:')
        foreach ($n in @($p.RoleDetectionNotes)) { $lines.Add(('    - {0}' -f [string]$n)) }
    }

    $caps = Get-OnboardOperatorCapabilities -Permission $script:Sync.Permissions -Profile (Get-OnboardPermissionProfile -Config $script:Config)
    $lines.Add('')
    $lines.Add('Advisory role guidance (Microsoft Graph enforces authorisation server-side):')
    $lines.Add(('  Status                 : {0}' -f [string]$caps.DetectionStatus))
    $lines.Add(('  Global Administrator   : {0}' -f $(if ($caps.GlobalAdministrator) { 'detected' } else { 'not detected' })))
    $lines.Add(('  User Administrator     : {0}' -f $(if ($caps.UserAdministrator) { 'detected' } else { 'not detected' })))
    $lines.Add(('  License Administrator  : {0}' -f $(if ($caps.LicenseAdministrator) { 'detected' } else { 'not detected' })))
    $lines.Add(('  Groups Administrator   : {0}' -f $(if ($caps.GroupsAdministrator) { 'detected' } else { 'not detected' })))
    $lines.Add(('  Sections (advisory)    : users={0}, licenses={1}, groups={2}' -f $(if ($caps.CanManageUsers) { 'available' } else { 'greyed' }), $(if ($caps.CanManageLicenses) { 'available' } else { 'greyed' }), $(if ($caps.CanManageGroups) { 'available' } else { 'greyed' })))
    if (@($caps.EligibleRoles).Count -gt 0) {
        $lines.Add(('  PIM eligible           : {0} (activate in Privileged Identity Management if an operation is denied)' -f (@($caps.EligibleRoles) -join ', ')))
    }
    if (@($caps.Notes).Count -gt 0) {
        foreach ($n in @($caps.Notes)) { $lines.Add(('  Note: {0}' -f [string]$n)) }
    }
    $lines.Add('')
    $lines.Add('Per-operation delegated readiness:')
    if ($null -ne $script:Config) {
        foreach ($op in @(Get-OnboardOperationReadiness -Config $script:Config -Sync $script:Sync)) {
            if ([bool]$op.Allowed) {
                $lines.Add(('  [READY] {0} - {1}' -f [string]$op.Label, (@($op.RequiredScopes) -join ', ')))
            } else {
                $rem = ''
                if (-not [string]::IsNullOrWhiteSpace([string]$op.Remediation)) { $rem = (' | Remediation: {0}' -f [string]$op.Remediation) }
                $lines.Add(('  [BLOCKED] {0} - {1}{2}' -f [string]$op.Label, [string]$op.Reason, $rem))
            }
        }
    }
    $lines.Add('')
    $lines.Add('Required Entra ID roles for the workflow (any equivalent custom role permissions also work):')
    $lines.Add('  Global Administrator - full access to every section.')
    $lines.Add('  User Administrator - create users, set managers and profile attributes.')
    $lines.Add('  License Administrator - assign licenses (when licenses are configured).')
    $lines.Add('  Groups Administrator - add group members (when groups are configured).')
    return ($lines -join $nl)
}

function Update-PermissionViews {
    [CmdletBinding()]
    param()
    $sync = $script:Sync
    if ($sync.GraphConnected) {
        $tenant = $sync.Tenant
        $orgName = ''
        if ($sync.Permissions -and $sync.Permissions.Graph -and $sync.Permissions.Graph.TenantName) { $orgName = [string]$sync.Permissions.Graph.TenantName }
        $domainCount = 0
        $skuCount = 0
        $groupCount = 0
        $groupFound = 0
        if ($tenant) {
            $domainCount = @($tenant.Domains).Count
            $skuCount = @($tenant.Skus).Count
            $groupCount = @($tenant.Groups).Count
            $groupFound = @($tenant.Groups | Where-Object { $_.Found }).Count
        }
        $text = 'Connected: {0}' -f [string]$sync.GraphAccount
        if ($orgName) { $text += ('  |  {0}' -f $orgName) }
        $text += ('  |  {0} domain(s), {1} SKU(s), {2}/{3} group(s) resolved' -f $domainCount, $skuCount, $groupFound, $groupCount)
        $hasProblem = $false
        if ($tenant -and ($tenant.DomainError -or $tenant.SkuError -or $tenant.GroupError)) { $hasProblem = $true }
        $missingScopes = @()
        if ($script:Config) {
            $missingScopes = @(Get-OnboardRequiredScopes -Config $script:Config | Where-Object { @($sync.GraphScopes) -notcontains $_ })
        }
        if ($hasProblem) { $text += '  |  inventory warnings - see activity log' }
        if ($missingScopes.Count -gt 0) { $text += ('  |  MISSING SCOPES: {0}' -f ($missingScopes -join ', ')) }
        $script:GraphStatusText.Text = $text
        $script:GraphStatusText.Foreground = $(if ($hasProblem -or $missingScopes.Count -gt 0) { $script:BrushWarn } else { $script:BrushOk })
        $operator = ''
        if ($sync.Permissions -and $sync.Permissions.Graph -and $sync.Permissions.Graph.DisplayName) { $operator = [string]$sync.Permissions.Graph.DisplayName + ' (' + [string]$sync.GraphAccount + ')' } else { $operator = [string]$sync.GraphAccount }
        if ($orgName) { $operator += '  |  ' + $orgName }
        $script:HeaderOperatorText.Text = $operator
        $script:GraphConnectButton.Content = 'Disconnect'
        $script:GraphConnectButton.Style = $window.FindResource('Btn')
    } else {
        $script:GraphStatusText.Text = 'Not connected - select Connect to sign in to Microsoft Graph'
        $script:GraphStatusText.Foreground = $script:BrushMuted
        $script:HeaderOperatorText.Text = 'Not connected'
        $script:GraphConnectButton.Content = 'Connect'
        $script:GraphConnectButton.Style = $window.FindResource('BtnPrimary')
    }
    $script:PermissionsText.Text = Format-OnboardPermissionText
    Update-PermissionReadiness
}

function Update-LicenseGroupLists {
    <# Rebuilds the license and group checkbox lists. Licenses come from the tenant-derived catalog (Get-OnboardAvailableLicenses), not a hard-coded list. #>
    [CmdletBinding()]
    param()
    $script:SuppressAccessEvents = $true
    try {
        $script:LicenseListPanel.Children.Clear()
        $script:GroupListPanel.Children.Clear()
        if ($null -eq $script:Config) {
            $script:LicenseEmptyText.Visibility = [System.Windows.Visibility]::Visible
            $script:GroupEmptyText.Visibility = [System.Windows.Visibility]::Visible
            $script:LicenseHiddenHint.Text = ''
            return
        }
        $catalog = @(Get-OnboardAvailableLicenses -Config $script:Config -Sync $script:Sync)
        $groups = @($script:Config.groups)

        # Hidden group-assigned licenses are removed from the direct-assignment list when enabled.
        $hiddenKeys = @(Get-OnboardHiddenLicenseKeys -Config $script:Config -Sync $script:Sync)
        $hiddenSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        $hiddenLabels = [System.Collections.Generic.List[string]]::new()
        foreach ($hk in $hiddenKeys) {
            if ([string]::IsNullOrWhiteSpace([string]$hk)) { continue }
            [void]$hiddenSet.Add([string]$hk)
            [void]$script:SelectedLicenseKeys.Remove([string]$hk)
            $hLic = Get-OnboardCatalogLicense -Catalog $catalog -Key ([string]$hk)
            if ($null -ne $hLic) { $hiddenLabels.Add(('{0} ({1})' -f [string]$hLic.DisplayName, [string]$hk)) } else { $hiddenLabels.Add([string]$hk) }
        }
        if ($hiddenLabels.Count -gt 0) {
            $script:LicenseHiddenHint.Text = ('Hidden (group-assigned): {0}' -f ($hiddenLabels -join ', '))
            $script:LicenseHiddenHint.ToolTip = 'These licenses are assigned through group membership (options.hideGroupAssignedLicenses = true) and are not offered for direct assignment. Contractor mode can change the selected groups.'
        } else {
            $script:LicenseHiddenHint.Text = ''
            $script:LicenseHiddenHint.ToolTip = $null
        }
        $visibleLicenses = @($catalog | Where-Object { $null -ne $_ -and -not $hiddenSet.Contains([string]$_.Key) })

        $script:LicenseEmptyText.Visibility = $(if ($visibleLicenses.Count -eq 0) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed })
        $script:GroupEmptyText.Visibility = $(if ($groups.Count -eq 0) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed })
        if ($visibleLicenses.Count -eq 0) {
            if ($script:Sync.GraphConnected -and $null -ne $script:Sync.Tenant -and $script:Sync.Tenant.Loaded) { $script:LicenseEmptyText.Text = 'No assignable licenses are available in the connected tenant.' }
            else { $script:LicenseEmptyText.Text = 'Connect to Microsoft Graph to load the licenses available to assign from the tenant.' }
        }
        if ($groups.Count -eq 0) { $script:GroupEmptyText.Text = 'No groups are defined in the configuration. The tool will create users without adding group memberships.' }

        foreach ($lic in $visibleLicenses) {
            $key = [string]$lic.Key
            $assignable = [bool]$lic.Assignable
            $cb = New-Object System.Windows.Controls.CheckBox
            $cb.Tag = $key
            $cb.Margin = New-Object System.Windows.Thickness(2, 4, 2, 4)
            $cb.VerticalContentAlignment = [System.Windows.VerticalAlignment]::Top
            $cb.HorizontalContentAlignment = [System.Windows.HorizontalAlignment]::Stretch
            $panel = New-Object System.Windows.Controls.StackPanel
            $panel.Margin = New-Object System.Windows.Thickness(8, 0, 2, 0)
            $top = New-Object System.Windows.Controls.TextBlock
            $top.Text = ('{0}  ({1})' -f [string]$lic.DisplayName, [string]$lic.SkuPartNumber)
            $top.FontWeight = [System.Windows.FontWeights]::SemiBold
            $top.Foreground = $script:BrushNavy
            $top.TextWrapping = [System.Windows.TextWrapping]::Wrap
            $top.FontSize = 12
            $detail = New-Object System.Windows.Controls.TextBlock
            $detailText = [string]$lic.Detail
            if ($assignable) { $detailText = [string]$lic.Detail }
            $detail.Text = $detailText
            $detail.FontSize = 10.5
            $detail.Foreground = $(if ($assignable) { $script:BrushMuted } else { $script:BrushError })
            $detail.TextWrapping = [System.Windows.TextWrapping]::Wrap
            $detail.Margin = New-Object System.Windows.Thickness(0, 1, 0, 0)
            [void]$panel.Children.Add($top)
            [void]$panel.Children.Add($detail)
            $cb.Content = $panel
            $cb.ToolTip = ('License key: {0} | SKU part number: {1} | Source: {2}' -f $key, [string]$lic.SkuPartNumber, [string]$lic.Source)
            if (-not $assignable) {
                $cb.IsEnabled = $false
                $cb.IsChecked = $false
            } else {
                $cb.IsChecked = $script:SelectedLicenseKeys.Contains($key)
                $cb.Add_Checked({ param($sender, $e) if ($script:SuppressAccessEvents) { return }; [void]$script:SelectedLicenseKeys.Add([string]$sender.Tag); Update-OnboardPlan })
                $cb.Add_Unchecked({ param($sender, $e) if ($script:SuppressAccessEvents) { return }; [void]$script:SelectedLicenseKeys.Remove([string]$sender.Tag); Update-OnboardPlan })
            }
            [void]$script:LicenseListPanel.Children.Add($cb)
        }

        foreach ($grp in $groups) {
            $key = [string]$grp.key
            $cb = New-Object System.Windows.Controls.CheckBox
            $cb.Tag = $key
            $cb.Margin = New-Object System.Windows.Thickness(2, 4, 2, 4)
            $cb.VerticalContentAlignment = [System.Windows.VerticalAlignment]::Top
            $cb.HorizontalContentAlignment = [System.Windows.HorizontalAlignment]::Stretch
            $panel = New-Object System.Windows.Controls.StackPanel
            $panel.Margin = New-Object System.Windows.Thickness(8, 0, 2, 0)
            $top = New-Object System.Windows.Controls.TextBlock
            $top.Text = [string]$grp.displayName
            $top.FontWeight = [System.Windows.FontWeights]::SemiBold
            $top.Foreground = $script:BrushNavy
            $top.TextWrapping = [System.Windows.TextWrapping]::Wrap
            $top.FontSize = 12
            $detail = New-Object System.Windows.Controls.TextBlock
            $detail.Text = Get-OnboardGroupDetail -Config $script:Config -Sync $script:Sync -Group $grp
            $detail.FontSize = 10.5
            $detail.Foreground = $script:BrushMuted
            $detail.TextWrapping = [System.Windows.TextWrapping]::Wrap
            $detail.Margin = New-Object System.Windows.Thickness(0, 1, 0, 0)
            [void]$panel.Children.Add($top)
            [void]$panel.Children.Add($detail)
            $cb.Content = $panel
            $cb.ToolTip = ('Group key: {0}' -f $key)
            $cb.IsChecked = $script:SelectedGroupKeys.Contains($key)
            $cb.Add_Checked({ param($sender, $e) if ($script:SuppressAccessEvents) { return }; [void]$script:SelectedGroupKeys.Add([string]$sender.Tag); Update-OnboardPlan })
            $cb.Add_Unchecked({ param($sender, $e) if ($script:SuppressAccessEvents) { return }; [void]$script:SelectedGroupKeys.Remove([string]$sender.Tag); Update-OnboardPlan })
            [void]$script:GroupListPanel.Children.Add($cb)
        }
    } finally {
        $script:SuppressAccessEvents = $false
    }
}

function Set-DepartmentLicenseDefaultsUi {
    <#
        Selects the current department's default licenses once the tenant catalog is available.
        Called after Microsoft Graph connects, because license assignability cannot be known
        before the tenant inventory is loaded. Existing selections are left untouched. When
        none of the department's defaults exist in the tenant, the first assignable tenant
        license is preselected so the plan is not blocked, and a notice is returned so the
        operator can review the selection.
    #>
    [CmdletBinding()]
    param()
    if ($null -eq $script:Config) { return '' }
    $deptId = Get-SelectedValueText $script:DepartmentCombo
    $Department = Get-OnboardConfigDepartment -Config $script:Config -Id $deptId
    if ($null -eq $Department) { return '' }
    $catalog = @(Get-OnboardAvailableLicenses -Config $script:Config -Sync $script:Sync)
    $hiddenKeys = @(Get-OnboardHiddenLicenseKeys -Config $script:Config -Sync $script:Sync)
    foreach ($k in @(Get-OnboardDepartmentLicenseKeys -Department $Department -Catalog $catalog)) {
        if ($hiddenKeys -contains [string]$k) { continue }
        $entry = Get-OnboardCatalogLicense -Catalog $catalog -Key ([string]$k)
        if ($null -ne $entry -and [bool]$entry.Assignable) { [void]$script:SelectedLicenseKeys.Add([string]$k) }
    }
    if ($script:SelectedLicenseKeys.Count -eq 0) {
        $fallback = @($catalog | Where-Object { $null -ne $_ -and [bool]$_.Assignable -and ($hiddenKeys -notcontains [string]$_.Key) } | Select-Object -First 1)
        if ($fallback.Count -gt 0) {
            $pick = $fallback[0]
            [void]$script:SelectedLicenseKeys.Add([string]$pick.Key)
            $notice = ('Connected to Microsoft Graph, but no default license for department "{0}" is assignable in this tenant. Preselected "{1}" ({2}) so the plan can proceed - review the license selection before continuing.' -f [string]$Department.name, [string]$pick.DisplayName, [string]$pick.Key)
            try { Write-OnboardLog 'WARN' 'Tenant' $notice } catch { }
            return $notice
        }
    }
    return ''
}

function Update-UsageFromLocationSelection {
    [CmdletBinding()]
    param()
    if ($null -eq $script:Config) { return }
    $locId = Get-SelectedValueText $script:LocationCombo
    $loc = Get-OnboardConfigLocation -Config $script:Config -Id $locId
    if ($null -ne $loc) {
        $script:UsageLocationCombo.SelectedValue = [string]$loc.usageLocation
    }
}

function Set-DepartmentDefaultsUi {
    <# Applies department defaults (job title list, default licenses and groups) to the form. #>
    [CmdletBinding()]
    param(
        $Department,
        [switch]$ApplyLocationDefault
    )
    $jobTitles = @()
    $defaultTitle = ''
    if ($null -ne $Department) {
        $jobTitles = @($Department.jobTitles)
        $defaultTitle = [string]$Department.defaultJobTitle
    }
    $script:JobTitleCombo.ItemsSource = $jobTitles
    $script:JobTitleCombo.Text = $defaultTitle

    $script:SelectedLicenseKeys.Clear()
    $script:SelectedGroupKeys.Clear()
    if ($null -ne $Department) {
        $catalog = @(Get-OnboardAvailableLicenses -Config $script:Config -Sync $script:Sync)
        foreach ($k in @(Get-OnboardDepartmentLicenseKeys -Department $Department -Catalog $catalog)) {
            $entry = Get-OnboardCatalogLicense -Catalog $catalog -Key ([string]$k)
            if ($null -ne $entry) {
                if (-not [bool]$entry.Assignable) {
                    if ($script:Sync.GraphConnected) { $script:Sync.Status = ('Department default license "{0}" is not assignable: {1}' -f [string]$k, [string]$entry.Detail) }
                } else { [void]$script:SelectedLicenseKeys.Add([string]$k) }
            } elseif ($null -ne (Get-OnboardConfigLicense -Config $script:Config -Key ([string]$k))) { [void]$script:SelectedLicenseKeys.Add([string]$k) }
        }
        foreach ($k in @($Department.groupKeys)) { if ($null -ne (Get-OnboardConfigGroup -Config $script:Config -Key ([string]$k))) { [void]$script:SelectedGroupKeys.Add([string]$k) } }
    }
    if ($script:ContractorCheck.IsChecked -eq $true) {
        $cinfo = Get-OnboardContractorOptionInfo
        if ($cinfo.Enabled) {
            foreach ($k in @($cinfo.ExcludeKeys)) { [void]$script:SelectedGroupKeys.Remove($k) }
            foreach ($k in @($cinfo.ExtraKeys)) { if ($null -ne (Get-OnboardConfigGroup -Config $script:Config -Key $k)) { [void]$script:SelectedGroupKeys.Add($k) } }
        }
    }
    Update-LicenseGroupLists

    if ($ApplyLocationDefault -and $null -ne $Department -and -not [string]::IsNullOrWhiteSpace([string]$Department.defaultLocationId)) {
        $targetLoc = Get-OnboardConfigLocation -Config $script:Config -Id ([string]$Department.defaultLocationId)
        if ($null -ne $targetLoc) {
            $oldSuppress = $script:SuppressEvents
            $script:SuppressEvents = $true
            try { $script:LocationCombo.SelectedValue = [string]$targetLoc.id } finally { $script:SuppressEvents = $oldSuppress }
            Update-UsageFromLocationSelection
        }
    }
}

function Get-FormState {
    [CmdletBinding()]
    param()
    return @{
        FirstName           = [string]$script:FirstNameInput.Text
        LastName            = [string]$script:LastNameInput.Text
        DisplayName         = [string]$script:DisplayNameInput.Text
        FormatId            = (Get-SelectedValueText $script:FormatCombo)
        Domain              = (Get-SelectedValueText $script:DomainCombo)
        DepartmentId        = (Get-SelectedValueText $script:DepartmentCombo)
        LocationId          = (Get-SelectedValueText $script:LocationCombo)
        UsageLocation       = (Get-SelectedValueText $script:UsageLocationCombo)
        JobTitle            = [string]$script:JobTitleCombo.Text
        Manager             = $script:SelectedManager
        LicenseKeys         = @($script:SelectedLicenseKeys)
        GroupKeys           = @($script:SelectedGroupKeys)
        DryRun              = ($script:DryRunCheck.IsChecked -eq $true)
        AccountEnabled      = ($script:AccountEnabledCheck.IsChecked -eq $true)
        ForceChangePassword = ($script:ForceChangeCheck.IsChecked -eq $true)
        CustomPassword      = ($script:CustomPasswordCheck.IsChecked -eq $true)
        Contractor          = ($script:ContractorCheck.IsChecked -eq $true)
        CustomPasswordValue = [string]$script:CustomPasswordBox.Password
        ConfirmPassword     = [string]$script:ConfirmPasswordBox.Password
        GeneratedPassword   = [string]$script:GeneratedPasswordBox.Text
        UseTemporaryAccessPass         = ($script:UseTemporaryAccessPassCheck.IsChecked -eq $true)
        TemporaryAccessPassLifetimeMinutes = [string]$script:TapLifetimeInput.Text
        TemporaryAccessPassOneTimeUse  = ($script:TapOneTimeCheck.IsChecked -eq $true)
        EmployeeId                     = [string]$script:EmployeeIdInput.Text
        EmployeeType                   = [string]$script:EmployeeTypeInput.Text
        EmployeeHireDate               = [string]$script:EmployeeHireDateInput.Text
        EmployeeLeaveDateTime          = [string]$script:EmployeeLeaveDateInput.Text
        MobilePhone                    = [string]$script:MobilePhoneInput.Text
        OtherMails                     = [string]$script:OtherMailsInput.Text
        ShowInAddressList              = ($script:ShowInAddressListCheck.IsChecked -eq $true)
        CopyAccessFromUpn              = [string]$script:CopyAccessFromInput.Text
        TicketReference                = [string]$script:TicketReferenceInput.Text
    }
}

function Update-UsernamePreview {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Plan)

    $preview = 'Enter first and last name'
    $status = 'Not checked - enter a name to check availability.'
    $color = $script:BrushMuted

    if ($null -eq $script:Config) {
        $script:UsernamePreviewText.Text = 'Configuration not loaded'
        $script:UsernameStatusText.Text = 'Fix the configuration file and reload it.'
        $script:UsernameStatusText.Foreground = $script:BrushError
        return
    }

    $planUpn = ''
    try { $planUpn = [string]$Plan.Identity.Upn } catch { $planUpn = '' }
    $firstName = [string]$script:FirstNameInput.Text
    $lastName = [string]$script:LastNameInput.Text
    $formatId = Get-SelectedValueText $script:FormatCombo
    $domain = Get-SelectedValueText $script:DomainCombo
    if ([string]::IsNullOrWhiteSpace($domain)) { $domain = [string]$script:Config.organization.defaultDomain }

    $currentKey = Get-OnboardUsernameRequestKey -FirstName $firstName -LastName $lastName -FormatId $formatId -Domain $domain
    $candidatePreview = ''
    $candidateError = $null
    if (-not [string]::IsNullOrWhiteSpace($firstName) -or -not [string]::IsNullOrWhiteSpace($lastName)) {
        $generated = Get-OnboardUsernameCandidates -Config $script:Config -FirstName $firstName -LastName $lastName -FormatId $formatId
        if ($generated.Error) { $candidateError = [string]$generated.Error }
        elseif (@($generated.Candidates).Count -gt 0) { $candidatePreview = ('{0}@{1}' -f [string]$generated.Candidates[0].LocalPart, $domain) }
    }

    if (-not [string]::IsNullOrWhiteSpace($planUpn)) {
        $fmt = [string]$Plan.Identity.FormatLabel
        if ([string]::IsNullOrWhiteSpace($fmt)) { $fmt = [string]$Plan.Identity.FormatId }
        $statusText = 'Available  |  Format: {0}  |  Checked {1} candidate(s)' -f $fmt, [int]$Plan.Identity.Attempts
        if ([int]$Plan.Identity.CollidedCount -gt 0) { $statusText += ('; skipped {0} taken or reserved' -f [int]$Plan.Identity.CollidedCount) }
        $script:UsernamePreviewText.Text = $planUpn
        $script:UsernameStatusText.Text = $statusText
        $script:UsernameStatusText.Foreground = $script:BrushOk
        return
    }

    $preview = if ($candidatePreview) { $candidatePreview } else { 'No candidate yet' }
    $check = $script:UsernameCheck
    $checkMatches = ($null -ne $check -and ([string]$check.Key -eq $currentKey))
    $pending = ($script:QueuedUsernameCheck -or ($script:UsernameDebounceTimer -and $script:UsernameDebounceTimer.IsEnabled) -or ($script:SearchOp -and ([string]$script:SearchOp.Kind -eq 'UsernameCheck')))

    if ($null -ne $candidateError) {
        $status = $candidateError
        $color = $script:BrushError
    } elseif ($checkMatches -and -not [bool]$check.Success) {
        $status = if ($check.Error) { [string]$check.Error } else { 'No available username could be generated.' }
        $color = $script:BrushError
    } elseif (-not $script:Sync.GraphConnected) {
        $status = 'Preview only - connect to Microsoft Graph to check availability.'
        $color = $script:BrushWarn
    } elseif ($pending) {
        $status = 'Checking availability...'
        $color = $script:BrushMuted
    } else {
        $status = 'Not checked yet - availability is checked automatically as you type.'
        $color = $script:BrushWarn
    }

    $script:UsernamePreviewText.Text = $preview
    $script:UsernameStatusText.Text = $status
    $script:UsernameStatusText.Foreground = $color
}

function Update-LocationPreview {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Plan)
    $script:OfficeValueText.Text = if ($Plan.Office) { [string]$Plan.Office } else { '(not set)' }
    $script:CompanyValueText.Text = if ($Plan.Company) { [string]$Plan.Company } else { '(not set)' }
    $script:AddressValueText.Text = if ($Plan.Address) { [string]$Plan.Address } else { '(not set)' }
    $script:LanguageValueText.Text = if ($Plan.Language) { [string]$Plan.Language } else { '(not set)' }
}

function Update-OnboardPlan {
    <# Rebuilds the validation plan and refreshes every plan-dependent part of the UI. #>
    [CmdletBinding()]
    param()

    $form = Get-FormState
    $plan = $null
    try {
        $plan = Get-OnboardPlan -Form $form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:UsernameCheck
    } catch {
        $plan = $null
        $script:PlanPreviewBox.Text = ('The plan could not be built: {0}' -f (Get-OnboardErrorText $_))
    }
    $script:Plan = $plan

    if ($script:ResetRequired -and $null -ne $plan) {
        $plan.Ready = $false
        $plan.Errors = @($plan.Errors) + @('A user was already created in this session. Review the result, then select Next user to reset the form before onboarding another account.')
    }

    if ($null -eq $plan) {
        $script:PlanStatusBorder.Background = (New-Object System.Windows.Media.BrushConverter).ConvertFromString('#FDECEA')
        $script:PlanStatusBorder.BorderBrush = (New-Object System.Windows.Media.BrushConverter).ConvertFromString('#F3B9B2')
        $script:PlanStatusText.Text = 'Plan unavailable - resolve the configuration errors first.'
        $script:PlanStatusText.Foreground = $script:BrushError
        $script:PlanCountsText.Text = ''
        Update-UsernamePreviewFromConfigOnly
        Update-UiChrome
        return
    }

    $script:PlanPreviewBox.Text = Get-OnboardPlanText -Plan $plan
    $errors = @($plan.Errors)
    $warnings = @($plan.Warnings)
    $warningSuffix = ''
    if ($warnings.Count -gt 0) { $warningSuffix = ('  ({0} warning(s) - see plan)' -f $warnings.Count) }

    if ($errors.Count -gt 0) {
        $script:PlanStatusBorder.Background = (New-Object System.Windows.Media.BrushConverter).ConvertFromString('#FDECEA')
        $script:PlanStatusBorder.BorderBrush = (New-Object System.Windows.Media.BrushConverter).ConvertFromString('#F3B9B2')
        $script:PlanStatusText.Text = ('Not ready - {0} blocking issue(s) must be resolved.{1}' -f $errors.Count, $warningSuffix)
        $script:PlanStatusText.Foreground = $script:BrushError
    } elseif ($plan.DryRun) {
        $script:PlanStatusBorder.Background = (New-Object System.Windows.Media.BrushConverter).ConvertFromString('#EAF2FB')
        $script:PlanStatusBorder.BorderBrush = (New-Object System.Windows.Media.BrushConverter).ConvertFromString('#B9D3EE')
        $script:PlanStatusText.Text = ('Ready for dry run - no changes will be made to the tenant.{0}' -f $warningSuffix)
        $script:PlanStatusText.Foreground = $script:BrushBlue
    } else {
        $script:PlanStatusBorder.Background = (New-Object System.Windows.Media.BrushConverter).ConvertFromString('#EAF5EE')
        $script:PlanStatusBorder.BorderBrush = (New-Object System.Windows.Media.BrushConverter).ConvertFromString('#B7DFC5')
        $script:PlanStatusText.Text = ('Ready for LIVE creation - confirmation required.{0}' -f $warningSuffix)
        $script:PlanStatusText.Foreground = $script:BrushOk
    }
    $script:PlanCountsText.Text = '{0} license(s)  |  {1} group(s)  |  {2} step(s)' -f @($plan.Licenses).Count, @($plan.Groups).Count, @($plan.Steps).Count
    $script:Sync.DryRun = [bool]$plan.DryRun
    Update-UsernamePreview -Plan $plan
    Update-LocationPreview -Plan $plan
    Update-UiChrome
}

function Update-UsernamePreviewFromConfigOnly {
    [CmdletBinding()]
    param()
    if ($null -eq $script:Config) {
        $script:UsernamePreviewText.Text = 'Configuration not loaded'
        $script:UsernameStatusText.Text = 'Fix the configuration file and reload it.'
        $script:UsernameStatusText.Foreground = $script:BrushError
        return
    }
    $script:UsernamePreviewText.Text = 'Plan unavailable'
    $script:UsernameStatusText.Text = 'Resolve the configuration errors and reload.'
    $script:UsernameStatusText.Foreground = $script:BrushError
}

function Update-UiChrome {
    <# Refreshes footer status, progress indicator and control enablement without rebuilding the plan. #>
    [CmdletBinding()]
    param()
    $sync = $script:Sync
    if ($null -eq $sync) { return }
    $busy = ($sync.Busy -eq $true) -or ($null -ne $script:PendingOp)
    $searching = ($null -ne $script:SearchOp)
    $p = $script:Plan
    $ready = ($null -ne $p -and [bool]$p.Ready)
    $configOk = ($null -ne $script:Config)

    $showProgress = ($busy -or $searching)
    $script:BusyBar.Visibility = if ($showProgress) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Hidden }
    $script:BusyBar.IsIndeterminate = [bool]$showProgress

    $status = [string]$sync.Status
    if ([string]::IsNullOrWhiteSpace($status)) { $status = 'Ready.' }
    $script:FooterStatus.Text = $status

    $script:DryRunCheck.IsEnabled = (-not $busy)
    $script:RefreshPlanButton.IsEnabled = (-not $busy)
    $script:ReloadConfigButton.IsEnabled = (-not $busy -and -not $searching)
    $script:GraphConnectButton.IsEnabled = (-not $busy -and -not $searching)
    $script:ReviewPlanButton.IsEnabled = ($configOk -and -not $busy)
    $profile = Get-OnboardPermissionProfile -Config $script:Config
    $caps = $script:Capabilities
    if ($null -ne $sync) {
        try { $caps = Get-OnboardOperatorCapabilities -Permission $sync.Permissions -Profile $profile } catch { $caps = $null }
    }
    $canManageUsers = ($profile -ne 'readonly' -and ($null -eq $caps -or [bool]$caps.CanManageUsers))
    $script:CreateUserButton.IsEnabled = ($ready -and -not $busy -and -not $searching -and -not $script:QueuedUsernameCheck -and -not $script:ResetRequired -and $canManageUsers)
    $script:CreateUserButton.Content = if ($script:ResetRequired) { 'User created' } elseif ($script:DryRunCheck.IsChecked -eq $true) { 'Run dry run' } else { 'Create user' }
    $useTapNow = ($script:UseTemporaryAccessPassCheck.IsChecked -eq $true)
    $tapOptionOn = $true
    if ($configOk) { $tapOptionOn = Get-OnboardFeatureOption -Config $script:Config -Name 'temporaryAccessPass' -Default $true }
    $script:UseTemporaryAccessPassCheck.IsEnabled = (-not $busy -and $tapOptionOn)
    $script:TapLifetimeInput.IsEnabled = (-not $busy -and $tapOptionOn -and $useTapNow)
    $script:TapOneTimeCheck.IsEnabled = (-not $busy -and $tapOptionOn -and $useTapNow)
    $script:RegeneratePasswordButton.IsEnabled = (-not $busy -and -not $useTapNow)
    $script:CopyPasswordButton.IsEnabled = (-not $busy -and -not $useTapNow -and -not [string]::IsNullOrEmpty((Get-ActivePassword)))
    $script:CustomPasswordCheck.IsEnabled = (-not $busy -and -not $useTapNow)
    $script:GeneratedPasswordBox.IsEnabled = (-not $useTapNow)
    $script:PasswordStyleCombo.IsEnabled = (-not $busy -and -not $useTapNow)
    $script:PasswordSeparatorCombo.IsEnabled = (-not $busy -and -not $useTapNow)
    $script:ForceChangeCheck.IsEnabled = (-not $busy -and -not $useTapNow)
    $script:ManagerSearchButton.IsEnabled = (-not $busy)
    $script:ExportPlanButton.IsEnabled = ($null -ne $script:Plan -and -not $busy)
    $lastRes = $sync.LastResult
    $canResume = $false
    if ($null -ne $lastRes) {
        try {
            if ([string]$lastRes.Outcome -eq 'CreatedWithWarnings' -and $null -ne $lastRes.CreatedUser) {
                if (@($lastRes.Steps | Where-Object { [string]$_.Status -eq 'Failed' }).Count -gt 0) { $canResume = $true }
            }
        } catch { $canResume = $false }
    }
    $script:ResumeFailedButton.IsEnabled = ($canResume -and -not $busy -and -not $searching)
    $script:ImportCsvButton.IsEnabled = (-not $busy -and -not $searching)
    $script:RunCsvButton.IsEnabled = (-not $busy -and -not $searching -and @($script:CsvRows).Count -gt 0 -and $configOk -and -not $script:ResetRequired)
    $script:ChangeLogFolderButton.IsEnabled = (-not $busy -and -not $searching)
    $script:ChooseLogoButton.IsEnabled = (-not $busy)
    $script:ClearLogoButton.IsEnabled = (-not $busy -and -not [string]::IsNullOrWhiteSpace([string]$script:LogoSavePath))

    # Restore tab: export is read-only; restore requires a loaded snapshot and a writable profile.
    $connected = ($sync.GraphConnected -eq $true)
    $restoreTarget = ([string]$script:RestoreTargetUpnInput.Text).Trim()
    $restoreHasSnapshot = ($null -ne $script:RestoreSnapshot)
    $restoreDry = ($script:RestoreDryRunCheck.IsChecked -eq $true)
    $script:RestoreTargetUpnInput.IsEnabled = (-not $busy -and -not $searching)
    $script:RestoreExportButton.IsEnabled = (-not $busy -and -not $searching -and $configOk -and $connected -and -not [string]::IsNullOrWhiteSpace($restoreTarget))
    $script:RestoreImportButton.IsEnabled = (-not $busy -and -not $searching)
    $script:RestoreClearButton.IsEnabled = (-not $busy -and -not $searching -and ($restoreHasSnapshot -or -not [string]::IsNullOrWhiteSpace($restoreTarget) -or -not [string]::IsNullOrWhiteSpace([string]$script:RestoreSnapshotPath)))
    $script:RestoreDryRunCheck.IsEnabled = (-not $busy)
    $script:RestoreRunButton.IsEnabled = (-not $busy -and -not $searching -and $configOk -and $connected -and $restoreHasSnapshot -and $canManageUsers)
    $script:RestoreRunButton.Content = if ($restoreDry) { 'Restore dry run' } else { 'Restore access' }
    $script:RestoreModeText.Text = if ($restoreDry) { 'Restore mode: Dry run - nothing will be written to the tenant.' } else { 'Restore mode: Live - confirmation of the target UPN is required and access will be written to the tenant.' }

    $lastResult = $sync.LastResult
    $canNext = $false
    if ($null -ne $lastResult) {
        $outcome = [string]$lastResult.Outcome
        if ($outcome -eq 'Created' -or $outcome -eq 'CreatedWithWarnings') { $canNext = $true }
    }
    $script:NextUserButton.IsEnabled = ($canNext -and -not $busy -and -not $searching)

    $maxCreates = 0
    if ($configOk) { $maxCreates = [int]$script:Config.safety.maxCreatesPerSession }
    $created = [int]$sync.CreatedCount
    $limitText = if ($maxCreates -gt 0) { ('{0} of {1}' -f $created, $maxCreates) } else { ('{0} (no session limit)' -f $created) }
    $logPath = [string]$sync.LogFile
    $script:LogPathText.Text = 'Log folder: {0}   |   Session log: {1}   |   Live users created this session: {2}' -f [string]$sync.LogDirectory, $(if ($logPath) { [System.IO.Path]::GetFileName($logPath) } else { '(none)' }), $limitText
}

# ---------------------------------------------------------------------------------------------------
# Dialogs
# ---------------------------------------------------------------------------------------------------

function Show-OnboardTextDialog {
    <# Shows a scrollable read-only text dialog (plan review, result summary, configuration errors). #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Title,
        [Parameter(Mandatory)][string]$Header,
        [Parameter(Mandatory)][AllowEmptyString()][string]$Text,
        [string]$SubHeader = '',
        [int]$DialogWidth = 760,
        [int]$DialogHeight = 620
    )

    $xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Dialog" Width="760" Height="620" MinWidth="560" MinHeight="380"
        WindowStartupLocation="CenterOwner" ShowInTaskbar="False" Background="#F1F4F8" FontFamily="Segoe UI" FontSize="13">
  <Window.Resources>
    <Style x:Key="DlgBtn" TargetType="Button">
      <Setter Property="Height" Value="34"/>
      <Setter Property="Padding" Value="16,0"/>
      <Setter Property="Background" Value="#1B5E9E"/>
      <Setter Property="Foreground" Value="#FFFFFF"/>
      <Setter Property="BorderBrush" Value="#1B5E9E"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}"
                    BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" SnapsToDevicePixels="True">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" Margin="{TemplateBinding Padding}"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Opacity" Value="0.86"/></Trigger>
              <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bd" Property="Opacity" Value="0.72"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Bd" Property="Opacity" Value="0.42"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
  </Window.Resources>
  <Grid>
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>
    <Border Grid.Row="0" Background="#12263A" Padding="18,13">
      <TextBlock x:Name="DlgHeader" Text="Header" Foreground="#FFFFFF" FontSize="17" FontWeight="SemiBold" TextWrapping="Wrap"/>
    </Border>
    <TextBlock Grid.Row="1" x:Name="DlgSub" Text="" Foreground="#475569" FontSize="12" Margin="18,10,18,0" TextWrapping="Wrap"/>
    <Border Grid.Row="2" Background="#FFFFFF" BorderBrush="#DCE3EB" BorderThickness="1" CornerRadius="8" Margin="16,10,16,10" Padding="2">
      <TextBox x:Name="DlgText" IsReadOnly="True" BorderThickness="0" Background="Transparent" FontFamily="Consolas" FontSize="12" Foreground="#1F2D3D" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Padding="12,10" IsTabStop="False"/>
    </Border>
    <Border Grid.Row="3" Background="#FFFFFF" BorderBrush="#DCE3EB" BorderThickness="0,1,0,0" Padding="16,10">
      <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
        <Button x:Name="DlgCopy" Content="Copy" Style="{StaticResource DlgBtn}" Width="104" Margin="0,0,8,0" Background="#FFFFFF" Foreground="#1F2D3D" BorderBrush="#C7D2DE" ToolTip="Copy this summary text to the clipboard"/>
        <Button x:Name="DlgOk" Content="OK" Style="{StaticResource DlgBtn}" Width="110" IsDefault="True" IsCancel="True"/>
      </StackPanel>
    </Border>
  </Grid>
</Window>
'@
    $reader = [System.Xml.XmlReader]::Create((New-Object System.IO.StringReader($xaml)))
    try { $dlg = [System.Windows.Markup.XamlReader]::Load($reader) } finally { $reader.Close() }
    $dlg.Title = $Title
    $dlg.Width = $DialogWidth
    $dlg.Height = $DialogHeight
    if ($script:Window) { $dlg.Owner = $script:Window }
    $dlg.FindName('DlgHeader').Text = $Header
    $dlg.FindName('DlgText').Text = $Text
    $sub = $dlg.FindName('DlgSub')
    if ([string]::IsNullOrWhiteSpace($SubHeader)) { $sub.Visibility = [System.Windows.Visibility]::Collapsed } else { $sub.Text = $SubHeader }
    $ok = $dlg.FindName('DlgOk')
    $copy = $dlg.FindName('DlgCopy')
    $copy.Add_Click({
            param($sender, $e)
            $w = [System.Windows.Window]::GetWindow($sender)
            if (-not $w) { return }
            $tb = $w.FindName('DlgText')
            if (-not $tb) { return }
            $copied = $false
            for ($attempt = 1; $attempt -le 4; $attempt++) {
                try {
                    [System.Windows.Clipboard]::SetText([string]$tb.Text)
                    $copied = $true
                    break
                } catch {
                    if ($attempt -lt 4) { Start-Sleep -Milliseconds 60 }
                }
            }
            $btn = $w.FindName('DlgCopy')
            if ($btn) {
                if ($copied) { $btn.Content = 'Copied' } else { $btn.Content = 'Copy failed' }
            }
        })
    $ok.Add_Click({
            param($sender, $e)
            $w = [System.Windows.Window]::GetWindow($sender)
            if ($w) { try { $w.DialogResult = $true } catch { $w.Close() } }
        })
    $null = $dlg.ShowDialog()
    try { $dlg.Close() } catch { }
}

function Show-OnboardConfirmDialog {
    <# Confirmation dialog for dry run or live creation. Returns Confirmed and the typed UPN. #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][AllowEmptyString()][string]$PlanText,
        [switch]$DryRun,
        [switch]$RequireTypedUpn,
        [string]$Upn = ''
    )

    $xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Confirm" Width="760" Height="660" MinWidth="600" MinHeight="500"
        WindowStartupLocation="CenterOwner" ShowInTaskbar="False" Background="#F1F4F8" FontFamily="Segoe UI" FontSize="13">
  <Window.Resources>
    <Style x:Key="DlgBtn" TargetType="Button">
      <Setter Property="Height" Value="34"/>
      <Setter Property="Padding" Value="16,0"/>
      <Setter Property="Background" Value="#FFFFFF"/>
      <Setter Property="Foreground" Value="#1F2D3D"/>
      <Setter Property="BorderBrush" Value="#C7D2DE"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}"
                    BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" SnapsToDevicePixels="True">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" Margin="{TemplateBinding Padding}"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Opacity" Value="0.86"/></Trigger>
              <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bd" Property="Opacity" Value="0.72"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Bd" Property="Opacity" Value="0.42"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="DlgBtnPrimary" TargetType="Button" BasedOn="{StaticResource DlgBtn}">
      <Setter Property="Background" Value="#1B5E9E"/>
      <Setter Property="BorderBrush" Value="#1B5E9E"/>
      <Setter Property="Foreground" Value="#FFFFFF"/>
    </Style>
    <Style x:Key="DlgTb" TargetType="TextBox">
      <Setter Property="Height" Value="34"/>
      <Setter Property="Padding" Value="8,4"/>
      <Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="BorderBrush" Value="#C7D2DE"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Background" Value="#FFFFFF"/>
      <Setter Property="Foreground" Value="#1F2D3D"/>
      <Setter Property="FontFamily" Value="Consolas"/>
      <Setter Property="FontSize" Value="13"/>
    </Style>
  </Window.Resources>
  <Grid>
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>
    <Border Grid.Row="0" Background="#12263A" Padding="18,13">
      <StackPanel>
        <TextBlock x:Name="DlgHeader" Text="Confirm" Foreground="#FFFFFF" FontSize="17" FontWeight="SemiBold"/>
        <TextBlock x:Name="DlgSub" Text="" Foreground="#A9C1D9" FontSize="12" Margin="0,3,0,0" TextWrapping="Wrap"/>
      </StackPanel>
    </Border>
    <Border Grid.Row="1" Background="#FFFFFF" BorderBrush="#DCE3EB" BorderThickness="1" CornerRadius="8" Margin="16,12,16,8" Padding="2">
      <TextBox x:Name="PlanBox" IsReadOnly="True" BorderThickness="0" Background="Transparent" FontFamily="Consolas" FontSize="11.5" Foreground="#1F2D3D" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Padding="12,10" IsTabStop="False"/>
    </Border>
    <StackPanel Grid.Row="2" Margin="18,2,18,8">
      <Border x:Name="NoticeBorder" Background="#FFF7E6" BorderBrush="#F2D08A" BorderThickness="1" CornerRadius="6" Padding="10,8" Margin="0,0,0,8">
        <TextBlock x:Name="NoticeText" Text="" Foreground="#8A4B00" FontSize="12" TextWrapping="Wrap"/>
      </Border>
      <StackPanel x:Name="TypedPanel">
        <TextBlock x:Name="TypedLabel" Text="" FontWeight="SemiBold" Foreground="#17324D" Margin="0,0,0,4" TextWrapping="Wrap"/>
        <TextBox x:Name="ConfirmInput" Style="{StaticResource DlgTb}"/>
        <TextBlock Text="The typed UPN is compared case-sensitively and is never logged or saved." FontSize="11" Foreground="#64748B" Margin="0,4,0,0"/>
      </StackPanel>
    </StackPanel>
    <Border Grid.Row="3" Background="#FFFFFF" BorderBrush="#DCE3EB" BorderThickness="0,1,0,0" Padding="16,10">
      <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
        <Button x:Name="CancelButton" Content="Cancel" Style="{StaticResource DlgBtn}" Width="108" Margin="0,0,8,0" IsCancel="True"/>
        <Button x:Name="ConfirmButton" Content="Confirm" Style="{StaticResource DlgBtnPrimary}" Width="170" IsDefault="True"/>
      </StackPanel>
    </Border>
  </Grid>
</Window>
'@
    $reader = [System.Xml.XmlReader]::Create((New-Object System.IO.StringReader($xaml)))
    try { $dlg = [System.Windows.Markup.XamlReader]::Load($reader) } finally { $reader.Close() }
    if ($script:Window) { $dlg.Owner = $script:Window }
    $header = $dlg.FindName('DlgHeader')
    $sub = $dlg.FindName('DlgSub')
    $planBox = $dlg.FindName('PlanBox')
    $notice = $dlg.FindName('NoticeText')
    $typedPanel = $dlg.FindName('TypedPanel')
    $typedLabel = $dlg.FindName('TypedLabel')
    $typedBox = $dlg.FindName('ConfirmInput')
    $confirm = $dlg.FindName('ConfirmButton')
    $cancel = $dlg.FindName('CancelButton')
    $planBox.Text = $PlanText

    if ($DryRun) {
        $dlg.Title = 'Confirm dry run'
        $header.Text = 'Run dry run?'
        $sub.Text = 'No changes will be made in Microsoft 365 or Entra ID.'
        $notice.Text = 'Dry run validates the plan, checks username availability and previews each step. No user, license, manager or group change is written.'
        $typedPanel.Visibility = [System.Windows.Visibility]::Collapsed
        $confirm.Content = 'Run dry run'
        $confirm.IsEnabled = $true
    } else {
        $dlg.Title = 'Confirm live user creation'
        $header.Text = 'Create this user in Microsoft 365?'
        $sub.Text = 'Live mode writes to the connected tenant. Review the plan before confirming.'
        $notice.Text = 'LIVE MODE: a real user account will be created in Entra ID, followed by the manager, license and group steps shown above. Follow-up failures do not delete the account automatically.'
        $confirm.Content = 'Create user'
        if ($RequireTypedUpn) {
            $typedPanel.Visibility = [System.Windows.Visibility]::Visible
            $typedLabel.Text = ('To confirm, type the new UPN exactly: {0}' -f $Upn)
            $typedBox.Tag = $Upn
            $confirm.IsEnabled = $false
            $confirm.Tag = $Upn
            $typedBox.Add_TextChanged({
                    param($sender, $e)
                    # The confirm button is resolved through the window so the closure holds no captured local variables.
                    $wnd = [System.Windows.Window]::GetWindow($sender)
                    if ($wnd) {
                        $b = $wnd.FindName('ConfirmButton')
                        $t = $wnd.FindName('ConfirmInput')
                        if ($b -and $t) {
                            $expected = [string]$b.Tag
                            $b.IsEnabled = ($t.Text -ceq $expected)
                        }
                    }
                })
            $typedBox.Focus() | Out-Null
        } else {
            $typedPanel.Visibility = [System.Windows.Visibility]::Collapsed
            $confirm.IsEnabled = $true
        }
    }

    $confirm.Add_Click({
            param($sender, $e)
            $w = [System.Windows.Window]::GetWindow($sender)
            if ($w) { try { $w.DialogResult = $true } catch { $w.Close() } }
        })
    $cancel.Add_Click({
            param($sender, $e)
            $w = [System.Windows.Window]::GetWindow($sender)
            if ($w) { try { $w.DialogResult = $false } catch { $w.Close() } }
        })

    $accepted = $dlg.ShowDialog()
    $typed = ''
    try { $typed = [string]$typedBox.Text } catch { $typed = '' }
    try { $dlg.Close() } catch { }
    return [pscustomobject]@{ Confirmed = ($accepted -eq $true); Typed = $typed }
}

function Show-OnboardResultDialog {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Result)
    $outcome = [string]$Result.Outcome
    $userText = ''
    if ($null -ne $Result.CreatedUser) {
        $userText = '{0} <{1}>' -f [string]$Result.CreatedUser.DisplayName, [string]$Result.CreatedUser.UserPrincipalName
    } elseif ($null -ne $Result.Request) {
        $userText = '{0} <{1}>' -f [string]$Result.Request.DisplayName, [string]$Result.Request.UserPrincipalName
    }
    $text = Get-OnboardRunSummaryText -Result $Result
    $tapIssued = ($null -ne $Result.TemporaryAccessPass -and -not [string]::IsNullOrWhiteSpace([string]$Result.TemporaryAccessPass.Value))
    $credentialNote = 'Review the steps below. The new starter temporary password remains on the main window until you select Start next user or close the tool.'
    if ($tapIssued) { $credentialNote = 'Review the steps below. The Temporary Access Pass value is shown in this result only and is NOT logged or saved; copy it now.' }
    if ($Result.ResumedFromRunId) {
        if ($tapIssued) { $credentialNote = 'Resume re-ran only the failed steps. A new Temporary Access Pass was issued because the TAP step had failed; its value is shown in this result only and is NOT logged or saved. Copy it now.' }
        else { $credentialNote = 'Resume re-ran only the failed steps. No new user or password was created.' }
    }
    switch ($outcome) {
        'Created' {
            Show-OnboardTextDialog -Title 'User created' -Header ('User created: {0}' -f $userText) -SubHeader $credentialNote -Text $text -DialogWidth 800 -DialogHeight 650
        }
        'CreatedWithWarnings' {
            Show-OnboardTextDialog -Title 'User created - action required' -Header ('User created with follow-up failures: {0}' -f $userText) -SubHeader 'The account was NOT deleted automatically. Review the failed steps, fix them in Microsoft 365, and document the outcome in the ticket.' -Text $text -DialogWidth 820 -DialogHeight 680
        }
        'DryRun' {
            Show-OnboardTextDialog -Title 'Dry run complete' -Header 'Dry run complete - no changes were made' -SubHeader 'Adjust the form or the configuration and run again, or clear Dry run when you are ready for live creation.' -Text $text -DialogWidth 800 -DialogHeight 640
        }
        default {
            Show-OnboardTextDialog -Title 'Onboarding did not complete' -Header 'Onboarding did not complete - no user was created' -SubHeader 'Resolve the errors below and run again. Nothing was changed in the tenant.' -Text $text -DialogWidth 800 -DialogHeight 580
        }
    }
}

function Show-OnboardRestoreConfirmDialog {
    <# Confirmation dialog for a dry-run or live permission restore. Returns Confirmed and the typed UPN. #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][AllowEmptyString()][string]$PlanText,
        [Parameter(Mandatory)][string]$TargetUpn,
        [switch]$DryRun,
        [switch]$RequireTypedUpn
    )

    $xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Confirm restore" Width="760" Height="660" MinWidth="600" MinHeight="500"
        WindowStartupLocation="CenterOwner" ShowInTaskbar="False" Background="#F1F4F8" FontFamily="Segoe UI" FontSize="13">
  <Window.Resources>
    <Style x:Key="DlgBtn" TargetType="Button">
      <Setter Property="Height" Value="34"/>
      <Setter Property="Padding" Value="16,0"/>
      <Setter Property="Background" Value="#FFFFFF"/>
      <Setter Property="Foreground" Value="#1F2D3D"/>
      <Setter Property="BorderBrush" Value="#C7D2DE"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}"
                    BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" SnapsToDevicePixels="True">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" Margin="{TemplateBinding Padding}"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Opacity" Value="0.86"/></Trigger>
              <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bd" Property="Opacity" Value="0.72"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Bd" Property="Opacity" Value="0.42"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="DlgBtnPrimary" TargetType="Button" BasedOn="{StaticResource DlgBtn}">
      <Setter Property="Background" Value="#1B5E9E"/>
      <Setter Property="BorderBrush" Value="#1B5E9E"/>
      <Setter Property="Foreground" Value="#FFFFFF"/>
    </Style>
    <Style x:Key="DlgTb" TargetType="TextBox">
      <Setter Property="Height" Value="34"/>
      <Setter Property="Padding" Value="8,4"/>
      <Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="BorderBrush" Value="#C7D2DE"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Background" Value="#FFFFFF"/>
      <Setter Property="Foreground" Value="#1F2D3D"/>
      <Setter Property="FontFamily" Value="Consolas"/>
      <Setter Property="FontSize" Value="13"/>
    </Style>
  </Window.Resources>
  <Grid>
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>
    <Border Grid.Row="0" Background="#12263A" Padding="18,13">
      <StackPanel>
        <TextBlock x:Name="DlgHeader" Text="Confirm restore" Foreground="#FFFFFF" FontSize="17" FontWeight="SemiBold"/>
        <TextBlock x:Name="DlgSub" Text="" Foreground="#A9C1D9" FontSize="12" Margin="0,3,0,0" TextWrapping="Wrap"/>
      </StackPanel>
    </Border>
    <Border Grid.Row="1" Background="#FFFFFF" BorderBrush="#DCE3EB" BorderThickness="1" CornerRadius="8" Margin="16,12,16,8" Padding="2">
      <TextBox x:Name="PlanBox" IsReadOnly="True" BorderThickness="0" Background="Transparent" FontFamily="Consolas" FontSize="11.5" Foreground="#1F2D3D" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Padding="12,10" IsTabStop="False"/>
    </Border>
    <StackPanel Grid.Row="2" Margin="18,2,18,8">
      <Border x:Name="NoticeBorder" Background="#FFF7E6" BorderBrush="#F2D08A" BorderThickness="1" CornerRadius="6" Padding="10,8" Margin="0,0,0,8">
        <TextBlock x:Name="NoticeText" Text="" Foreground="#8A4B00" FontSize="12" TextWrapping="Wrap"/>
      </Border>
      <StackPanel x:Name="TypedPanel">
        <TextBlock x:Name="TypedLabel" Text="" FontWeight="SemiBold" Foreground="#17324D" Margin="0,0,0,4" TextWrapping="Wrap"/>
        <TextBox x:Name="ConfirmInput" Style="{StaticResource DlgTb}"/>
        <TextBlock Text="The typed UPN is compared case-sensitively and is never logged or saved." FontSize="11" Foreground="#64748B" Margin="0,4,0,0"/>
      </StackPanel>
    </StackPanel>
    <Border Grid.Row="3" Background="#FFFFFF" BorderBrush="#DCE3EB" BorderThickness="0,1,0,0" Padding="16,10">
      <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
        <Button x:Name="CancelButton" Content="Cancel" Style="{StaticResource DlgBtn}" Width="108" Margin="0,0,8,0" IsCancel="True"/>
        <Button x:Name="ConfirmButton" Content="Restore access" Style="{StaticResource DlgBtnPrimary}" Width="180" IsDefault="True"/>
      </StackPanel>
    </Border>
  </Grid>
</Window>
'@
    $reader = [System.Xml.XmlReader]::Create((New-Object System.IO.StringReader($xaml)))
    try { $dlg = [System.Windows.Markup.XamlReader]::Load($reader) } finally { $reader.Close() }
    if ($script:Window) { $dlg.Owner = $script:Window }
    $header = $dlg.FindName('DlgHeader')
    $sub = $dlg.FindName('DlgSub')
    $planBox = $dlg.FindName('PlanBox')
    $notice = $dlg.FindName('NoticeText')
    $typedPanel = $dlg.FindName('TypedPanel')
    $typedLabel = $dlg.FindName('TypedLabel')
    $typedBox = $dlg.FindName('ConfirmInput')
    $confirm = $dlg.FindName('ConfirmButton')
    $cancel = $dlg.FindName('CancelButton')
    $planBox.Text = $PlanText

    if ($DryRun) {
        $dlg.Title = 'Confirm restore dry run'
        $header.Text = 'Run restore dry run?'
        $sub.Text = 'No changes will be made in Microsoft 365 or Entra ID.'
        $notice.Text = 'Dry run reads the target user, their current licenses, groups and manager, then previews each restore action. Nothing is enabled, assigned or added.'
        $typedPanel.Visibility = [System.Windows.Visibility]::Collapsed
        $confirm.Content = 'Run restore dry run'
        $confirm.IsEnabled = $true
    } else {
        $dlg.Title = 'Confirm live permission restore'
        $header.Text = 'Restore this user''s access in Microsoft 365?'
        $sub.Text = ('Live mode writes to the connected tenant for {0}. Review the restore actions above before confirming.' -f $TargetUpn)
        $notice.Text = 'LIVE MODE: the account may be re-enabled, direct licenses assigned or updated, safe direct groups joined and the manager restored. Existing access that is not in the snapshot is never removed. Group or license items that fail do not stop the remaining actions.'
        $confirm.Content = 'Restore access'
        if ($RequireTypedUpn) {
            $typedPanel.Visibility = [System.Windows.Visibility]::Visible
            $typedLabel.Text = ('To confirm, type the target UPN exactly: {0}' -f $TargetUpn)
            $typedBox.Tag = $TargetUpn
            $confirm.IsEnabled = $false
            $confirm.Tag = $TargetUpn
            $typedBox.Add_TextChanged({
                    param($sender, $e)
                    # The confirm button is resolved through the window so the closure holds no captured local variables.
                    $wnd = [System.Windows.Window]::GetWindow($sender)
                    if ($wnd) {
                        $b = $wnd.FindName('ConfirmButton')
                        $t = $wnd.FindName('ConfirmInput')
                        if ($b -and $t) {
                            $expected = [string]$b.Tag
                            $b.IsEnabled = ($t.Text -ceq $expected)
                        }
                    }
                })
            $typedBox.Focus() | Out-Null
        } else {
            $typedPanel.Visibility = [System.Windows.Visibility]::Collapsed
            $confirm.IsEnabled = $true
        }
    }

    $confirm.Add_Click({
            param($sender, $e)
            $w = [System.Windows.Window]::GetWindow($sender)
            if ($w) { try { $w.DialogResult = $true } catch { $w.Close() } }
        })
    $cancel.Add_Click({
            param($sender, $e)
            $w = [System.Windows.Window]::GetWindow($sender)
            if ($w) { try { $w.DialogResult = $false } catch { $w.Close() } }
        })

    $accepted = $dlg.ShowDialog()
    $typed = ''
    try { $typed = [string]$typedBox.Text } catch { $typed = '' }
    try { $dlg.Close() } catch { }
    return [pscustomobject]@{ Confirmed = ($accepted -eq $true); Typed = $typed }
}

function Show-OnboardRestoreResultDialog {
    <# Shows the restore run result with restore-specific headings (never create or resume wording). #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Result)
    $outcome = [string]$Result.Outcome
    $targetText = ''
    try {
        if ($null -ne $Result.TargetUser) { $targetText = '{0} <{1}>' -f [string]$Result.TargetUser.DisplayName, [string]$Result.TargetUser.UserPrincipalName }
    } catch { $targetText = '' }
    if ([string]::IsNullOrWhiteSpace($targetText)) {
        try { $targetText = [string]$Result.Request.TargetUserPrincipalName } catch { $targetText = '' }
    }
    if ([string]::IsNullOrWhiteSpace($targetText)) { $targetText = 'unknown user' }
    $text = Get-OnboardRestoreSummaryText -Result $Result
    switch ($outcome) {
        'Restored' {
            Show-OnboardTextDialog -Title 'Access restored' -Header ('Access restored: {0}' -f $targetText) -SubHeader 'Review the restored steps below. Existing access that was not in the snapshot was left unchanged.' -Text $text -DialogWidth 820 -DialogHeight 660
        }
        'RestoredWithWarnings' {
            Show-OnboardTextDialog -Title 'Access restored - review warnings' -Header ('Access restored with warnings: {0}' -f $targetText) -SubHeader 'Some items were skipped or failed and are listed below. Nothing was removed from the user. Resolve the warnings or fix failed items in Microsoft 365, then run the restore again if needed.' -Text $text -DialogWidth 840 -DialogHeight 700
        }
        'DryRun' {
            Show-OnboardTextDialog -Title 'Restore dry run complete' -Header 'Restore dry run complete - no changes were made' -SubHeader 'Review the planned restore actions below. Clear Dry run on the Restore tab when you are ready to restore this access for real.' -Text $text -DialogWidth 820 -DialogHeight 660
        }
        default {
            Show-OnboardTextDialog -Title 'Permission restore did not complete' -Header ('Permission restore failed: {0}' -f $targetText) -SubHeader 'Resolve the errors below and try again. Review the activity log for the full audit trail.' -Text $text -DialogWidth 820 -DialogHeight 620
        }
    }
}

# ---------------------------------------------------------------------------------------------------
# Configuration loading and applying
# ---------------------------------------------------------------------------------------------------

function Apply-OnboardConfig {
    <# Applies a valid configuration result to shared state, combos and access lists. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Result, [switch]$Reload)

    $isInitial = ($null -eq $script:Config)
    $prevDept = Get-SelectedValueText $script:DepartmentCombo
    $prevLoc = Get-SelectedValueText $script:LocationCombo
    $prevUsage = Get-SelectedValueText $script:UsageLocationCombo
    $prevFormat = Get-SelectedValueText $script:FormatCombo
    $prevDomain = Get-SelectedValueText $script:DomainCombo
    $prevLicenses = @($script:SelectedLicenseKeys)
    $prevGroups = @($script:SelectedGroupKeys)

    $cfg = $Result.Config
    $script:Config = $cfg
    $script:ConfigResult = $Result
    $script:Sync.Config = $cfg
    $script:Sync.ConfigOk = $true
    $script:Sync.ConfigPath = [string]$Result.Path
    $script:LastReloadError = $null

    $script:SuppressEvents = $true
    try {
        # Domains
        $domains = @($cfg.organization.allowedDomains)
        $script:DomainCombo.ItemsSource = $domains
        $targetDomain = [string]$cfg.organization.defaultDomain
        if ($prevDomain -and ($domains -contains $prevDomain)) { $targetDomain = $prevDomain }
        $script:DomainCombo.SelectedItem = $targetDomain

        # Formats: first entry is Auto (all enabled formats in priority order)
        $formatItems = [System.Collections.Generic.List[object]]::new()
        $formatItems.Add([pscustomobject]@{ Id = ''; Label = 'Auto (all enabled formats, priority order)'; Pattern = '' })
        foreach ($f in @($cfg.username.formats)) {
            $formatItems.Add([pscustomobject]@{ Id = [string]$f.id; Label = ('{0}  -  {1}' -f [string]$f.id, [string]$f.pattern); Pattern = [string]$f.pattern })
        }
        $script:FormatCombo.ItemsSource = @($formatItems)
        $targetFormat = ''
        if ($prevFormat -and (@($cfg.username.formats | Where-Object { $_.id -ieq $prevFormat }).Count -gt 0)) { $targetFormat = $prevFormat }
        $script:FormatCombo.SelectedValue = $targetFormat

        # Usage locations
        $usageItems = [System.Collections.Generic.List[object]]::new()
        foreach ($u in @($cfg.usageLocations)) {
            $usageItems.Add([pscustomobject]@{ Code = [string]$u.code; DisplayName = ('{0} - {1}' -f [string]$u.code, [string]$u.name) })
        }
        $script:UsageLocationCombo.ItemsSource = @($usageItems)

        # Departments and locations
        $deptItems = [System.Collections.Generic.List[object]]::new()
        $deptItems.Add([pscustomobject]@{ Id = ''; DisplayName = '(Select department)' })
        foreach ($d in @($cfg.departments)) { $deptItems.Add([pscustomobject]@{ Id = [string]$d.id; DisplayName = [string]$d.name }) }
        $script:DepartmentCombo.ItemsSource = @($deptItems)

        $locItems = [System.Collections.Generic.List[object]]::new()
        $locItems.Add([pscustomobject]@{ Id = ''; DisplayName = '(Select location)' })
        foreach ($l in @($cfg.locations)) { $locItems.Add([pscustomobject]@{ Id = [string]$l.id; DisplayName = [string]$l.name }) }
        $script:LocationCombo.ItemsSource = @($locItems)

        $deptId = ''
        if ($prevDept -and ($null -ne (Get-OnboardConfigDepartment -Config $cfg -Id $prevDept))) { $deptId = $prevDept }
        elseif ($cfg.defaults.departmentId -and ($null -ne (Get-OnboardConfigDepartment -Config $cfg -Id ([string]$cfg.defaults.departmentId)))) { $deptId = [string]$cfg.defaults.departmentId }
        elseif (@($cfg.departments).Count -gt 0) { $deptId = [string]$cfg.departments[0].id }
        $script:DepartmentCombo.SelectedValue = $deptId
        $dept = Get-OnboardConfigDepartment -Config $cfg -Id $deptId

        $locId = ''
        if ($prevLoc -and ($null -ne (Get-OnboardConfigLocation -Config $cfg -Id $prevLoc))) { $locId = $prevLoc }
        elseif ($cfg.defaults.locationId -and ($null -ne (Get-OnboardConfigLocation -Config $cfg -Id ([string]$cfg.defaults.locationId)))) { $locId = [string]$cfg.defaults.locationId }
        elseif ($null -ne $dept -and $dept.defaultLocationId -and ($null -ne (Get-OnboardConfigLocation -Config $cfg -Id ([string]$dept.defaultLocationId)))) { $locId = [string]$dept.defaultLocationId }
        elseif (@($cfg.locations).Count -gt 0) { $locId = [string]$cfg.locations[0].id }
        $script:LocationCombo.SelectedValue = $locId
        $loc = Get-OnboardConfigLocation -Config $cfg -Id $locId

        $targetUsage = ''
        if ($prevUsage -and ($null -ne (Get-OnboardConfigUsageLocation -Config $cfg -Code $prevUsage))) { $targetUsage = $prevUsage }
        elseif ($null -ne $loc) { $targetUsage = [string]$loc.usageLocation }
        elseif ($cfg.organization.defaultUsageLocation) { $targetUsage = [string]$cfg.organization.defaultUsageLocation }
        $script:UsageLocationCombo.SelectedValue = $targetUsage

        $deptChanged = ((-not $isInitial) -and ($deptId -ne $prevDept))
        if ($isInitial -or $script:Config -eq $null -or $deptChanged -or [string]::IsNullOrWhiteSpace($prevDept)) {
            Set-DepartmentDefaultsUi -Department $dept
        } else {
            # Reload: keep the operator's job title and manually adjusted access selections where still valid.
            $jobTitles = @()
            if ($null -ne $dept) { $jobTitles = @($dept.jobTitles) }
            $script:JobTitleCombo.ItemsSource = $jobTitles
            $keptJobTitle = [string]$script:JobTitleCombo.Text
            $script:JobTitleCombo.Text = $keptJobTitle
            $script:SelectedLicenseKeys.Clear()
            $reloadCatalog = @(Get-OnboardAvailableLicenses -Config $cfg -Sync $script:Sync)
            foreach ($k in $prevLicenses) {
                $keptLic = Get-OnboardCatalogLicense -Catalog $reloadCatalog -Key ([string]$k)
                if ($null -ne $keptLic -and [bool]$keptLic.Assignable) { [void]$script:SelectedLicenseKeys.Add([string]$k) }
            }
            $script:SelectedGroupKeys.Clear()
            foreach ($k in $prevGroups) { if ($null -ne (Get-OnboardConfigGroup -Config $cfg -Key ([string]$k))) { [void]$script:SelectedGroupKeys.Add([string]$k) } }
            Update-LicenseGroupLists
        }

        # Password and safety defaults apply on first load only; on reload keep the operators current choices
        # except that generated passwords are not changed.
        if ($isInitial) {
            $script:ForceChangeCheck.IsChecked = [bool]$cfg.password.requireChangeNextSignIn
            $script:AccountEnabledCheck.IsChecked = [bool]$cfg.defaults.accountEnabled
            $script:DryRunCheck.IsChecked = [bool]$cfg.safety.dryRunDefault
            $script:CustomPasswordCheck.IsChecked = $false
            $script:CustomPasswordPanel.Visibility = [System.Windows.Visibility]::Collapsed
            $script:Sync.DryRun = [bool]$cfg.safety.dryRunDefault
            $script:UseTemporaryAccessPassCheck.IsChecked = $false
            $tapCfg = $null
            try { $tapCfg = $cfg.options.temporaryAccessPass } catch { $tapCfg = $null }
            $tapLifetimeDefault = 60
            $tapOneTimeDefault = $true
            if ($null -ne $tapCfg) {
                if ($null -ne $tapCfg.defaultLifetimeMinutes) { $tapLifetimeDefault = [int]$tapCfg.defaultLifetimeMinutes }
                if ($null -ne $tapCfg.defaultOneTimeUse) { $tapOneTimeDefault = [bool]$tapCfg.defaultOneTimeUse }
            }
            $script:TapLifetimeInput.Text = [string]$tapLifetimeDefault
            $script:TapOneTimeCheck.IsChecked = $tapOneTimeDefault
            $script:ShowInAddressListCheck.IsChecked = $true
        }
        $tapEnabledOption = Get-OnboardFeatureOption -Config $cfg -Name 'temporaryAccessPass' -Default $true
        $lifecycleOption = Get-OnboardFeatureOption -Config $cfg -Name 'lifecycle' -Default $true
        $copyOption = Get-OnboardFeatureOption -Config $cfg -Name 'copyAccess' -Default $true
        if ($tapEnabledOption) { $script:TapHintText.Text = 'Lifetime 10-480 minutes. Requires UserAuthenticationMethod.ReadWrite.All and a tenant TAP policy.' }
        else { $script:TapHintText.Text = 'Temporary Access Pass is disabled by options.temporaryAccessPass.enabled.' }
        $script:LifecycleCard.Visibility = $(if ($lifecycleOption) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed })
        $script:CopyAccessFromInput.IsEnabled = $copyOption
    } finally {
        $script:SuppressEvents = $false
    }

    Initialize-OnboardPasswordSelectors -KeepCurrent:(-not $isInitial)
    Update-ContractorUi
    if ($script:ContractorCheck.IsChecked -eq $true) { Apply-ContractorSelectionUi -Checked $true }
    Initialize-OnboardLogo
    $script:Sync.Config = $cfg
    Update-ConfigViews
    Update-UsernamePreviewFromConfigOnly
    Update-OnboardPlan
    return $true
}

function Show-ConfigErrorsDialog {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Result, [switch]$ReloadFailed)
    $header = 'Configuration is invalid'
    if ($ReloadFailed) { $header = 'Configuration reload failed - the previous configuration is still active' }
    $text = Get-OnboardConfigSummaryText -Result $Result
    Show-OnboardTextDialog -Title 'Onboarding configuration' -Header $header -SubHeader ('File: {0}' -f [string]$Result.Path) -Text $text -DialogWidth 800 -DialogHeight 620
}

function Reload-OnboardConfiguration {
    [CmdletBinding()]
    param()
    if ($script:Sync.Busy -or $script:PendingOp -or $script:SearchOp) { return }
    $result = Read-OnboardConfig -Path $script:ConfigPathFull
    $script:ConfigResult = $result
    if ($result.Ok) {
        $scopeWarning = ''
        if ($script:Sync.GraphConnected -and $script:Config) {
            $before = @(Get-OnboardRequiredScopes -Config $script:Config)
            $after = @(Get-OnboardRequiredScopes -Config $result.Config)
            $newScopes = @($after | Where-Object { $before -notcontains $_ })
            if ($newScopes.Count -gt 0) { $scopeWarning = ('New configuration requires additional scope(s): {0}. Select Disconnect, then Connect again to grant them.' -f ($newScopes -join ', ')) }
        }
        $null = Apply-OnboardConfig -Result $result -Reload
        $script:Sync.Status = 'Configuration reloaded.'
        Write-OnboardLog 'OK' 'Config' ('Configuration reloaded from {0}.' -f [string]$result.Path)
        foreach ($w in @($result.Warnings)) { Write-OnboardLog 'WARN' 'Config' ([string]$w) }
        if ($result.Warnings -and @($result.Warnings).Count -gt 0) {
            Show-OnboardTextDialog -Title 'Configuration reloaded with warnings' -Header 'Configuration reloaded with warnings' -SubHeader ('File: {0}' -f [string]$result.Path) -Text (Get-OnboardConfigSummaryText -Result $result) -DialogWidth 800 -DialogHeight 600
        }
        if ($scopeWarning) {
            Write-OnboardLog 'WARN' 'Config' $scopeWarning
            [System.Windows.MessageBox]::Show($script:Window, $scopeWarning, 'Reconnect required', 'OK', 'Warning') | Out-Null
        }
        Update-LicenseGroupLists
        Update-PermissionViews
        Save-OnboardSettings -ConfigPathValue ([string]$result.Path) -LogDirectoryValue ([string]$script:Sync.LogDirectory)
        Schedule-UsernameCheck -DelayMs 200
    } else {
        $script:LastReloadError = (Get-Date).ToString('HH:mm')
        $script:Sync.ConfigOk = ($null -ne $script:Config)
        Write-OnboardLog 'ERROR' 'Config' ('Configuration reload failed for {0}.' -f [string]$result.Path)
        foreach ($e in @($result.Errors)) { Write-OnboardLog 'ERROR' 'Config' ([string]$e) }
        foreach ($w in @($result.Warnings)) { Write-OnboardLog 'WARN' 'Config' ([string]$w) }
        $script:ConfigPathText.Text = ('Config: {0}  |  Last reload failed at {1}; previous valid configuration is still active' -f $script:ConfigPathFull, $script:LastReloadError)
        Show-ConfigErrorsDialog -Result $result -ReloadFailed
    }
    Update-UiChrome
}

# ---------------------------------------------------------------------------------------------------
# Worker runspace
# ---------------------------------------------------------------------------------------------------

$workerFunctionNames = @(
    'Get-OnboardJsonProperty', 'Get-OnboardJsonArrayProperty', 'Test-OnboardJsonObject', 'ConvertTo-OnboardBoolean', 'ConvertTo-OnboardText', 'ConvertTo-OnboardStrictInt',
    'Write-OnboardTextFile', 'Get-OnboardErrorText', 'ConvertTo-OnboardNameToken', 'Get-OnboardUsernameCandidates',
    'Get-OnboardUsernameRequestKey', 'Test-OnboardPasswordPolicy', 'Get-OnboardRandomInt', 'New-OnboardPassword', 'New-OnboardMemorablePassword',
    'New-OnboardConfiguredPassword', 'Get-OnboardRequiredScopes', 'Get-OnboardPermissionProfile', 'Get-OnboardOperationScopeMap',
    'Get-OnboardConfigDepartment', 'Get-OnboardConfigLocation', 'Get-OnboardConfigUsageLocation', 'Get-OnboardConfigLicense',
    'Get-OnboardConfigGroup', 'Get-OnboardConfigFormat', 'Get-OnboardSkuState', 'Get-OnboardTenantGroup', 'Get-OnboardLicenseDetail',
    'Get-OnboardGroupDetail', 'Get-OnboardPlan', 'Get-OnboardPlanText', 'Get-OnboardResultText', 'Get-OnboardRunSummaryText',
    'Get-OnboardLogPath', 'Get-OnboardCultureDateDigits', 'Get-OnboardFileToken', 'Get-OnboardArtifactFolder', 'Get-OnboardRunArtifactBasePath', 'Get-OnboardPermissionSnapshotFileName', 'Get-OnboardGraphErrorInfo', 'Resolve-OnboardContractorGroupKeys', 'Get-OnboardGroupAssignedSkuPartNumbers',
    'Get-OnboardHiddenLicenseKeys', 'Get-OnboardOperatorCapabilities', 'Get-OnboardOperationReadiness',
    'Write-OnboardLog', 'Write-OnboardLogHeader', 'Switch-OnboardRunLog', 'Initialize-OnboardWorker', 'Get-OnboardGraphCollection', 'Resolve-OnboardTenantGroup',
    'Get-OnboardPermissionSnapshot', 'Connect-OnboardGraph', 'Disconnect-OnboardGraph', 'Search-OnboardManagers',
    'Test-OnboardExactIdentity', 'Test-OnboardUsername', 'New-OnboardStepResult', 'Get-OnboardSafeFileToken', 'Invoke-OnboardCreate',
    'Resolve-OnboardGraphUri', 'Wait-OnboardGraphRetry', 'Get-OnboardGraphRetryAdvice', 'Invoke-OnboardGraphRequest',
    'Get-OnboardFeatureOption', 'Get-OnboardAvailableLicenses', 'Get-OnboardCatalogLicense', 'Get-OnboardDepartmentLicenseKeys',
    'Get-OnboardDomainName', 'Test-OnboardUpnFormat', 'ConvertTo-OnboardLifecycleDate', 'ConvertTo-OnboardOtherMails',
    'Get-OnboardFailureDetails', 'Add-OnboardStepFailed', 'Test-OnboardStepRequested', 'Invoke-OnboardManagerStep',
    'Invoke-OnboardLicenseStep', 'Invoke-OnboardGroupStep', 'Invoke-OnboardLifecycleStep', 'Invoke-OnboardTemporaryAccessPassStep',
    'Invoke-OnboardVerifyStep', 'Invoke-OnboardPostCreateSteps', 'Get-OnboardWebhookConfig', 'Invoke-OnboardWebhookNotify',
    'Resolve-OnboardCopyAccess', 'Write-OnboardRunResultSummary', 'Invoke-OnboardResume', 'Invoke-OnboardCsvBatch',
    'ConvertFrom-OnboardRestoreSnapshot', 'Get-OnboardRestoreSnapshotText', 'Get-OnboardRestorePlan', 'Get-OnboardRestoreSummaryText',
    'Get-OnboardUserPermissionSnapshot', 'Invoke-OnboardUserRestore'
)

$iss = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
foreach ($fnName in $workerFunctionNames) {
    $cmd = Get-Command -Name $fnName -CommandType Function -ErrorAction Stop
    $entry = New-Object System.Management.Automation.Runspaces.SessionStateFunctionEntry -ArgumentList $fnName, $cmd.Definition
    $iss.Commands.Add($entry)
}
$runspace = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace($iss)
$runspace.Name = 'OnboardWorker'
$runspace.ApartmentState = [System.Threading.ApartmentState]::MTA
$runspace.ThreadOptions = [System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
$runspace.Open()
$script:WorkerRunspace = $runspace

# ---- ValidateOnly: verify XAML, controls, config and worker injection, then exit -------------------
if ($ValidateOnly) {
    $probeScript = @'
param($namesCsv)
$missing = @()
foreach ($n in ($namesCsv -split ',')) {
    if (-not (Get-Command -Name $n -CommandType Function -ErrorAction SilentlyContinue)) { $missing += $n }
}
$missing -join ','
'@
    $probe = [powershell]::Create()
    $probe.Runspace = $runspace
    $null = $probe.AddScript($probeScript)
    $null = $probe.AddArgument(($workerFunctionNames -join ','))
    $missingText = ''
    try {
        $probeResult = @($probe.Invoke())
        $missingText = (@($probeResult | ForEach-Object { [string]$_ } | Where-Object { $_ }) -join ',')
    } finally {
        $probe.Dispose()
    }
    try { $runspace.Close() } catch { }
    try { $runspace.Dispose() } catch { }
    $script:WorkerRunspace = $null
    if ($missingText) { throw ('ValidateOnly failed: worker functions missing from the runspace: {0}' -f $missingText) }

    $check = Read-OnboardConfig -Path $script:ConfigPathFull
    if (-not $check.Ok) {
        foreach ($e in @($check.Errors)) { Write-Host ('CONFIG ERROR: {0}' -f [string]$e) }
        throw ('ValidateOnly failed: configuration is invalid ({0} error(s)).' -f @($check.Errors).Count)
    }
    foreach ($w in @($check.Warnings)) { Write-Host ('CONFIG WARN: {0}' -f [string]$w) }
    $reqScopes = @(Get-OnboardRequiredScopes -Config $check.Config)
    $candidateCheck = Get-OnboardUsernameCandidates -Config $check.Config -FirstName 'Ada' -LastName 'Lovelace'
    if ($candidateCheck.Error) { throw ('ValidateOnly failed: username candidate generation failed: {0}' -f [string]$candidateCheck.Error) }
    $samplePassword = New-OnboardConfiguredPassword -Config $check.Config
    $samplePolicy = Test-OnboardPasswordPolicy -Password $samplePassword -MinLength $script:MinPasswordLength
    if (-not $samplePolicy.Ok) { throw 'ValidateOnly failed: generated password did not pass the policy check.' }
    $samplePlan = Get-OnboardPlan -Form @{ FirstName = 'Ada'; LastName = 'Lovelace'; DepartmentId = [string]$check.Config.departments[0].id; LocationId = [string]$check.Config.locations[0].id; DryRun = $true; GeneratedPassword = $samplePassword } -Config $check.Config -Sync $null -UsernameCheck $null
    if ($null -eq $samplePlan) { throw 'ValidateOnly failed: the plan builder returned no result.' }
    Write-Host ('ValidateOnly: XAML loaded ({0} named controls bound), window created, worker runspace opened with {1} injected functions.' -f $controlNames.Count, $workerFunctionNames.Count)
    Write-Host ('ValidateOnly: config valid ({0}); {1} departments, {2} locations, {3} licenses, {4} groups; sample username candidates: {5}.' -f [string]$check.Path, @($check.Config.departments).Count, @($check.Config.locations).Count, @($check.Config.licenses).Count, @($check.Config.groups).Count, @($candidateCheck.Candidates).Count)
    Write-Host ('ValidateOnly: Graph module available = {0} ({1}); required delegated scopes = {2}.' -f $script:GraphModuleAvailable, $(if ($graphVersionText) { $graphVersionText } else { 'not installed' }), ($reqScopes -join ', '))
    return
}

# ---- Shared state (created after ValidateOnly so validation has no side effects) --------------------
$logQueue = New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]'
$sync = [hashtable]::Synchronized(@{
        LogDirectory   = $LogDirectory
        LogFile        = $logFile
        LogQueue       = $logQueue
        Status         = 'Starting...'
        Busy           = $false
        DryRun         = $true
        GraphConnected = $false
        GraphAccount   = $null
        GraphTenantId  = $null
        GraphScopes    = @()
        Permissions    = $null
        Tenant         = $null
        Config         = $null
        ConfigOk       = $false
        ConfigPath     = $script:ConfigPathFull
        CreatedCount   = 0
        LastResult     = $null
        LastError      = $null
    })
$script:Sync = $sync

# Read the configuration once before worker initialisation so the session log header lists the
# correct delegated scopes. The result is applied to the UI after the worker is ready.
$initialConfigResult = Read-OnboardConfig -Path $script:ConfigPathFull
$requiredScopesForLog = @('User.Read', 'User.ReadWrite.All', 'Directory.Read.All')
if ($null -ne $initialConfigResult -and $initialConfigResult.Ok -and $null -ne $initialConfigResult.Config) {
    $requiredScopesForLog = @(Get-OnboardRequiredScopes -Config $initialConfigResult.Config)
}
$script:RequiredGraphScopes = @($requiredScopesForLog)

# ---- Initialise worker settings and log header inside the background runspace ----------------------
$initScript = @'
param($syncArg, $logFile, $logDir, $toolVersion, $graphVer, $scopesCsv)
Initialize-OnboardWorker -Sync $syncArg -LogFile $logFile -LogDirectory $logDir -ToolVersion $toolVersion -GraphModuleVersion $graphVer -RequiredGraphScopesCsv $scopesCsv
'@
$init = [powershell]::Create()
$init.Runspace = $runspace
$null = $init.AddScript($initScript)
$null = $init.AddArgument($sync)
$null = $init.AddArgument($logFile)
$null = $init.AddArgument($LogDirectory)
$null = $init.AddArgument($script:ToolVersion)
$null = $init.AddArgument($graphVersionText)
$null = $init.AddArgument(($requiredScopesForLog -join ','))
$initError = $null
try {
    $null = $init.Invoke()
    if ($init.HadErrors -or $init.Streams.Error.Count -gt 0) {
        $initError = (@($init.Streams.Error | ForEach-Object { Get-OnboardErrorText $_ }) -join ' | ')
    }
} catch {
    $initError = Get-OnboardErrorText $_
} finally {
    $init.Dispose()
}
if ($initError) {
    try { $runspace.Close() } catch { }
    try { $runspace.Dispose() } catch { }
    throw ('Could not initialise the background worker or the session log: {0}' -f $initError)
}

# ---------------------------------------------------------------------------------------------------
# Log display, asynchronous operations and search scheduling
# ---------------------------------------------------------------------------------------------------

function Format-OnboardLogEntry {
    [CmdletBinding()]
    param($Entry)
    if ($null -eq $Entry) { return '' }
    $time = ''
    try { $time = ([datetime]::Parse([string]$Entry.Timestamp)).ToString('HH:mm:ss') } catch { $time = '' }
    $level = ([string]$Entry.Level).PadRight(6)
    return ('{0} [{1}] [{2}] {3}' -f $time, $level, [string]$Entry.Category, [string]$Entry.Message)
}

function Set-ManagerSearchStatus {
    [CmdletBinding()]
    param([string]$Text = '', $Color = $null)
    if ([string]::IsNullOrWhiteSpace($Text)) {
        $script:ManagerSearchStatus.Visibility = [System.Windows.Visibility]::Collapsed
        $script:ManagerSearchStatus.Text = ''
        return
    }
    $script:ManagerSearchStatus.Visibility = [System.Windows.Visibility]::Visible
    $script:ManagerSearchStatus.Text = $Text
    $script:ManagerSearchStatus.Foreground = $(if ($null -ne $Color) { $Color } else { $script:BrushMuted })
}

function Get-CurrentUsernameKey {
    [CmdletBinding()]
    param()
    if ($null -eq $script:Config) { return '' }
    $domain = Get-SelectedValueText $script:DomainCombo
    if ([string]::IsNullOrWhiteSpace($domain)) { $domain = [string]$script:Config.organization.defaultDomain }
    return (Get-OnboardUsernameRequestKey -FirstName ([string]$script:FirstNameInput.Text) -LastName ([string]$script:LastNameInput.Text) -FormatId (Get-SelectedValueText $script:FormatCombo) -Domain $domain)
}

function Invoke-UiOperation {
    <# Starts a long-running worker function in the background runspace and tracks it for completion. #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Script,
        [object[]]$Arguments = @(),
        [Parameter(Mandatory)][string]$Operation
    )
    if (-not $script:WorkerRunspace -or -not $script:Sync -or $script:Sync.Busy -or $null -ne $script:PendingOp) { return $false }

    $script:Sync.Busy = $true
    $script:Sync.LastError = $null
    switch ($Operation) {
        'ConnectGraph' { $script:Sync.Status = 'Connecting to Microsoft Graph - complete sign-in in the browser window...' }
        'DisconnectGraph' { $script:Sync.Status = 'Disconnecting from Microsoft Graph...' }
        'Create' { $script:Sync.Status = 'Executing the onboarding plan...' }
        'RestoreExport' { $script:Sync.Status = 'Reading the user permissions snapshot from Microsoft Graph...' }
        'RestoreRun' { $script:Sync.Status = 'Running the permission restore...' }
        default { $script:Sync.Status = 'Working...' }
    }
    Update-UiChrome

    $ps = [powershell]::Create()
    $ps.Runspace = $script:WorkerRunspace
    $null = $ps.AddScript($Script)
    foreach ($arg in $Arguments) { $null = $ps.AddArgument($arg) }
    try {
        $async = $ps.BeginInvoke()
    } catch {
        $ps.Dispose()
        $script:Sync.Busy = $false
        $msg = Get-OnboardErrorText $_
        $script:Sync.LastError = $msg
        $script:Sync.Status = 'Ready.'
        Write-OnboardLog 'ERROR' 'Worker' ('Could not start background operation: {0}' -f $msg)
        Update-UiChrome
        return $false
    }
    $script:PendingOp = @{ PowerShell = $ps; Async = $async; Operation = $Operation }
    return $true
}

function Complete-UiOperation {
    <# Called from the UI timer when the pending worker operation has finished. #>
    [CmdletBinding()]
    param()
    $op = $script:PendingOp
    if ($null -eq $op) { return }
    if (-not $op.Async.IsCompleted) { return }
    $script:PendingOp = $null

    $output = @()
    $failure = $null
    try {
        $output = @($op.PowerShell.EndInvoke($op.Async))
        foreach ($streamError in @($op.PowerShell.Streams.Error)) {
            if ($streamError) {
                $text = Get-OnboardErrorText $streamError
                if (-not $script:Sync.LastError) { $script:Sync.LastError = $text }
                Write-OnboardLog 'ERROR' 'Worker' $text
            }
        }
        foreach ($streamWarning in @($op.PowerShell.Streams.Warning)) {
            if ($streamWarning) { Write-OnboardLog 'WARN' 'Worker' ([string]$streamWarning) }
        }
    } catch {
        $failure = Get-OnboardErrorText $_
        $script:Sync.LastError = $failure
        Write-OnboardLog 'ERROR' 'Worker' ('Background operation failed: {0}' -f $failure)
    } finally {
        try { $op.PowerShell.Dispose() } catch { }
        $script:Sync.Busy = $false
    }

    $result = $null
    if ($output.Count -gt 0) {
        $last = $output[$output.Count - 1]
        if ($null -ne $last) { $result = $last }
    }

    switch ($op.Operation) {
        'ConnectGraph' {
            $script:UsernameCheck = $null
            $script:QueuedUsernameCheck = $false
            $licenseNotice = ''
            if ($script:Sync.GraphConnected -and $script:SelectedLicenseKeys.Count -eq 0) {
                $licenseNotice = [string](Set-DepartmentLicenseDefaultsUi)
            }
            Update-PermissionViews
            Update-LicenseGroupLists
            if ($script:Sync.GraphConnected) {
                $script:Sync.Status = if ($licenseNotice) { $licenseNotice } else { 'Connected to Microsoft Graph. Tenant inventory loaded.' }
                Update-OnboardPlan
                Schedule-UsernameCheck -DelayMs 200
            } else {
                $script:Sync.Status = 'Ready.'
                $msg = [string]$script:Sync.LastError
                if ([string]::IsNullOrWhiteSpace($msg)) { $msg = 'Microsoft Graph connection failed. See the activity log.' }
                [System.Windows.MessageBox]::Show($script:Window, $msg, 'Microsoft Graph connection', 'OK', 'Error') | Out-Null
            }
        }
        'DisconnectGraph' {
            $script:UsernameCheck = $null
            $script:QueuedUsernameCheck = $false
            $script:Sync.Status = 'Disconnected from Microsoft Graph.'
            Update-PermissionViews
            Update-LicenseGroupLists
        }
        'Create' {
            if ($null -eq $result) { $result = $script:Sync.LastResult }
            $needUsernameRecheck = $false
            if ($null -eq $result) {
                $script:ResetRequired = $false
                $script:UsernameCheck = $null
                $script:QueuedUsernameCheck = $false
                $needUsernameRecheck = $true
                $msg = [string]$script:Sync.LastError
                if ([string]::IsNullOrWhiteSpace($msg)) { $msg = 'The onboarding operation failed before returning a result.' }
                $script:Sync.Status = 'Onboarding failed - no user was created.'
                Write-OnboardLog 'ERROR' 'Onboarding' $msg
                [System.Windows.MessageBox]::Show($script:Window, $msg, 'Onboarding failed', 'OK', 'Error') | Out-Null
            } else {
                $outcome = [string]$result.Outcome
                if ($outcome -eq 'Created' -or $outcome -eq 'CreatedWithWarnings') {
                    # Block another create until the operator deliberately resets the form for the next user.
                    $script:ResetRequired = $true
                    $script:UsernameCheck = $null
                    $script:QueuedUsernameCheck = $false
                } elseif ($outcome -eq 'DryRun') {
                    # Nothing changed in the tenant; the current plan remains valid.
                } else {
                    # The user was not created (for example a collision appeared after the earlier check): re-check history.
                    $script:ResetRequired = $false
                    $script:UsernameCheck = $null
                    $script:QueuedUsernameCheck = $false
                    $needUsernameRecheck = $true
                }
                switch ($outcome) {
                    'Created' { $script:Sync.Status = $(if ([string]$result.Request.PasswordMode -eq 'TemporaryAccessPass') { 'User created. Copy the Temporary Access Pass shown once in the result before starting the next user.' } else { 'User created. Copy the temporary password before starting the next user.' }) }
                    'CreatedWithWarnings' { $script:Sync.Status = 'User created with follow-up failures - review the result, then use Resume failed steps or fix them in Microsoft 365.' }
                    'DryRun' { $script:Sync.Status = 'Dry run complete - no changes were made.' }
                    default { $script:Sync.Status = 'Onboarding failed - no user was created.' }
                }
                Update-LicenseGroupLists
                Show-OnboardResultDialog -Result $result
            }
            if ($needUsernameRecheck) { Schedule-UsernameCheck -DelayMs 200 }
        }
        'Resume' {
            if ($null -eq $result) { $result = $script:Sync.LastResult }
            if ($null -eq $result) {
                $msg = [string]$script:Sync.LastError
                if ([string]::IsNullOrWhiteSpace($msg)) { $msg = 'Resume failed before returning a result.' }
                $script:Sync.Status = 'Resume failed.'
                Write-OnboardLog 'ERROR' 'Resume' $msg
                [System.Windows.MessageBox]::Show($script:Window, $msg, 'Resume failed', 'OK', 'Error') | Out-Null
            } else {
                if ([string]$result.Outcome -eq 'CreatedWithWarnings') {
                    $script:ResetRequired = $true
                    $script:Sync.Status = 'Resume finished with outstanding failures - review the result and retry the remaining failed steps.'
                } else {
                    $script:Sync.Status = 'Resume completed successfully - all previously failed steps are now done.'
                }
                Update-LicenseGroupLists
                Show-OnboardResultDialog -Result $result
            }
        }
        'CsvBatch' {
            if ($null -eq $result) {
                $msg = [string]$script:Sync.LastError
                if ([string]::IsNullOrWhiteSpace($msg)) { $msg = 'The CSV batch failed before returning a summary.' }
                $script:Sync.Status = 'CSV batch failed.'
                Write-OnboardLog 'ERROR' 'CsvBatch' $msg
                [System.Windows.MessageBox]::Show($script:Window, $msg, 'CSV batch failed', 'OK', 'Error') | Out-Null
            } else {
                $batchOutcome = [string]$result.Outcome
                $batchDry = [bool]$result.DryRun
                $createdAny = (-not $batchDry -and (([int]$result.Succeeded) -gt 0))
                if ($createdAny) { $script:ResetRequired = $true }
                $script:Sync.Status = ('CSV batch complete: {0} succeeded, {1} failed.' -f [int]$result.Succeeded, [int]$result.Failed)
                $script:CsvStatusText.Text = ('Last CSV batch: {0} succeeded, {1} failed ({2}).' -f [int]$result.Succeeded, [int]$result.Failed, [string]$result.Outcome)
                Update-LicenseGroupLists
                $header = if ($batchDry) { 'CSV batch dry run complete' } else { 'CSV batch finished' }
                $sub = if ($batchDry) { 'No changes were made to the tenant.' } else { 'Review the per-row outcomes below. The last row result is also available as the current run result.' }
                Show-OnboardTextDialog -Title 'CSV batch results' -Header $header -SubHeader $sub -Text ([string]$result.ReportText) -DialogWidth 860 -DialogHeight 660
            }
        }
        'RestoreExport' {
            $exportPath = [string]$script:RestorePendingExportPath
            $script:RestorePendingExportPath = ''
            if ($null -eq $result -or $null -eq $result.User) {
                $msg = [string]$script:Sync.LastError
                if ([string]::IsNullOrWhiteSpace($msg)) { $msg = 'The permission snapshot could not be exported. See the activity log.' }
                $script:Sync.Status = 'Permission snapshot export failed.'
                $script:RestoreStatusText.Text = ('Snapshot export failed: {0}' -f $msg)
                Write-OnboardLog 'ERROR' 'Restore' $msg
                [System.Windows.MessageBox]::Show($script:Window, $msg, 'Permission snapshot export failed', 'OK', 'Error') | Out-Null
            } else {
                $script:RestoreSnapshot = $result
                try { $script:RestoreSnapshotJson = ($result | ConvertTo-Json -Depth 12) } catch { $script:RestoreSnapshotJson = '' }
                $script:RestoreSnapshotPath = $exportPath
                try { $script:RestorePreviewBox.Text = Get-OnboardRestoreSnapshotText -Snapshot $result } catch { $script:RestorePreviewBox.Text = '' }
                $snapUpn = [string]$result.User.UserPrincipalName
                if (-not [string]::IsNullOrWhiteSpace($snapUpn)) {
                    $script:SuppressEvents = $true
                    try { $script:RestoreTargetUpnInput.Text = $snapUpn } finally { $script:SuppressEvents = $false }
                }
                $written = $false
                $writeError = ''
                if (-not [string]::IsNullOrWhiteSpace($exportPath)) {
                    try {
                        Write-OnboardTextFile -Path $exportPath -Text $script:RestoreSnapshotJson
                        $written = $true
                    } catch { $writeError = Get-OnboardErrorText $_ }
                }
                $licCount = @($result.Licenses).Count
                $grpCount = @($result.Groups).Count
                $mgrText = if ($null -ne $result.Manager) { [string]$result.Manager.DisplayName } else { 'none' }
                if ($written) {
                    $script:RestoreStatusText.Text = ('Snapshot exported to {0} ({1} license(s), {2} group(s), manager: {3}).' -f $exportPath, $licCount, $grpCount, $mgrText)
                    $script:RestoreSnapshotStatusText.Text = ('Snapshot loaded for {0} from {1}. Ready to restore.' -f $snapUpn, [System.IO.Path]::GetFileName($exportPath))
                    $script:Sync.Status = ('Permission snapshot exported to {0}.' -f $exportPath)
                    Write-OnboardLog 'OK' 'Restore' ('Permissions snapshot written to {0} ({1} license(s), {2} group(s), manager: {3}).' -f $exportPath, $licCount, $grpCount, $mgrText)
                } else {
                    $why = if ($writeError) { $writeError } else { 'no save path was chosen' }
                    $script:RestoreStatusText.Text = ('Snapshot was read for {0} but could not be saved: {1}' -f $snapUpn, $why)
                    $script:RestoreSnapshotStatusText.Text = ('Snapshot loaded for {0}; export file not written ({1}). You can still use it to restore now or run Export snapshot again.' -f $snapUpn, $why)
                    $script:Sync.Status = ('Permission snapshot export failed: {0}' -f $why)
                    Write-OnboardLog 'ERROR' 'Restore' ('Permissions snapshot could not be written to {0}: {1}' -f $exportPath, $why)
                    [System.Windows.MessageBox]::Show($script:Window, ('The snapshot was read from Microsoft Graph, but the file could not be written: {0}' -f $why), 'Permission snapshot export failed', 'OK', 'Error') | Out-Null
                }
            }
        }
        'RestoreRun' {
            if ($null -eq $result) {
                $msg = [string]$script:Sync.LastError
                if ([string]::IsNullOrWhiteSpace($msg)) { $msg = 'The permission restore failed before returning a result.' }
                $script:Sync.Status = 'Permission restore failed.'
                $script:RestoreStatusText.Text = ('Restore failed: {0}' -f $msg)
                Write-OnboardLog 'ERROR' 'Restore' $msg
                [System.Windows.MessageBox]::Show($script:Window, $msg, 'Permission restore failed', 'OK', 'Error') | Out-Null
            } else {
                $script:RestoreLastResult = $result
                $restoreOutcome = [string]$result.Outcome
                switch ($restoreOutcome) {
                    'Restored' { $script:Sync.Status = 'Permission restore complete - access was restored for the user.' }
                    'RestoredWithWarnings' { $script:Sync.Status = 'Permission restore finished with warnings - review the result.' }
                    'DryRun' { $script:Sync.Status = 'Restore dry run complete - no changes were made.' }
                    default { $script:Sync.Status = 'Permission restore failed - review the result and activity log.' }
                }
                $script:RestoreStatusText.Text = ('Last restore ({0}): {1} - {2} step(s), {3} warning(s), {4} error(s). Log: {5}' -f [string]$result.Mode, $restoreOutcome, @($result.Steps).Count, @($result.Warnings).Count, @($result.Errors).Count, [System.IO.Path]::GetFileName([string]$result.LogFile))
                Show-OnboardRestoreResultDialog -Result $result
            }
        }
    }

    Update-OnboardPlan
}

function Start-UiSearch {
    <# Starts a short worker search/check in the same runspace. Only one may run at a time. #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Kind,
        [Parameter(Mandatory)][string]$Script,
        [object[]]$Arguments = @(),
        [string]$Meta = '',
        [string]$StatusText = 'Working...'
    )
    if (-not $script:WorkerRunspace -or $script:Sync.Busy -or $null -ne $script:PendingOp -or $null -ne $script:SearchOp) { return $false }
    $ps = [powershell]::Create()
    $ps.Runspace = $script:WorkerRunspace
    $null = $ps.AddScript($Script)
    foreach ($arg in $Arguments) { $null = $ps.AddArgument($arg) }
    try {
        $async = $ps.BeginInvoke()
    } catch {
        $ps.Dispose()
        $msg = Get-OnboardErrorText $_
        Write-OnboardLog 'ERROR' 'Search' ('Could not start background check: {0}' -f $msg)
        return $false
    }
    $script:SearchOp = @{ PowerShell = $ps; Async = $async; Kind = $Kind; Meta = $Meta }
    $script:Sync.Status = $StatusText
    Update-UiChrome
    return $true
}

function Complete-UiSearch {
    <# Called from the UI timer when the running search/check has finished. #>
    [CmdletBinding()]
    param()
    $op = $script:SearchOp
    if ($null -eq $op) { return }
    if (-not $op.Async.IsCompleted) { return }
    $script:SearchOp = $null

    $output = @()
    $failure = $null
    try {
        $output = @($op.PowerShell.EndInvoke($op.Async))
        foreach ($streamError in @($op.PowerShell.Streams.Error)) {
            if ($streamError) {
                $text = Get-OnboardErrorText $streamError
                if (-not $failure) { $failure = $text }
                Write-OnboardLog 'ERROR' 'Search' $text
            }
        }
    } catch {
        $failure = Get-OnboardErrorText $_
        Write-OnboardLog 'ERROR' 'Search' ('Background check failed: {0}' -f $failure)
    } finally {
        try { $op.PowerShell.Dispose() } catch { }
    }

    $result = $null
    if ($output.Count -gt 0) {
        $last = $output[$output.Count - 1]
        if ($null -ne $last) { $result = $last }
    }

    if ($op.Kind -eq 'UsernameCheck') {
        $currentKey = Get-CurrentUsernameKey
        if ($null -eq $result) {
            $msg = if ($failure) { $failure } else { 'The username check did not return a result.' }
            $result = [pscustomobject]@{
                Key = $currentKey; Success = $false; Error = $msg; LocalPart = ''; Upn = ''; MailNickname = ''
                FormatId = ''; FormatLabel = ''; Attempts = 0; Collisions = @()
            }
        }
        $script:UsernameCheck = $result
        if (([string]$result.Key) -ne $currentKey) {
            # Inputs changed while the check was running: queue a fresh check for the current values.
            $script:QueuedUsernameCheck = $false
            Schedule-UsernameCheck -DelayMs 60
        }
        if (-not $script:Sync.Busy -and $null -eq $script:SearchOp) { $script:Sync.Status = 'Ready.' }
        Update-OnboardPlan
    } elseif ($op.Kind -eq 'ManagerSearch') {
        $currentQuery = ([string]$script:ManagerInput.Text).Trim()
        if ($null -ne $script:SelectedManager) {
            # A manager was selected while the search was finishing; discard the result.
            if (-not $script:Sync.Busy) { $script:Sync.Status = 'Ready.' }
        } elseif ($null -ne $result -and ([string]$result.Query -eq $currentQuery)) {
            if ($result.Error) {
                Set-ManagerSearchStatus -Text ('Manager search failed: {0}' -f [string]$result.Error) -Color $script:BrushError
                $script:ManagerSuggestionBorder.Visibility = [System.Windows.Visibility]::Collapsed
                $script:ManagerSuggestionList.ItemsSource = $null
            } elseif ($failure) {
                Set-ManagerSearchStatus -Text ('Manager search failed: {0}' -f $failure) -Color $script:BrushError
                $script:ManagerSuggestionBorder.Visibility = [System.Windows.Visibility]::Collapsed
                $script:ManagerSuggestionList.ItemsSource = $null
            } else {
                $items = @($result.Results)
                if ($items.Count -gt 0) {
                    $script:ManagerSuggestionList.ItemsSource = $items
                    $script:ManagerSuggestionBorder.Visibility = [System.Windows.Visibility]::Visible
                    Set-ManagerSearchStatus -Text ('{0} match(es) - select the manager from the list.' -f $items.Count) -Color $script:BrushMuted
                } else {
                    $script:ManagerSuggestionList.ItemsSource = $null
                    $script:ManagerSuggestionBorder.Visibility = [System.Windows.Visibility]::Collapsed
                    Set-ManagerSearchStatus -Text 'No users matched that search (2+ characters; partial names, UPN and email are supported).' -Color $script:BrushMuted
                }
            }
        }
        if (-not $script:Sync.Busy -and $null -eq $script:SearchOp) { $script:Sync.Status = 'Ready.' }
    }

    Update-UiChrome
}

function Start-UsernameCheck {
    <# Starts the username availability check for the current name/format/domain, or queues it while busy. #>
    [CmdletBinding()]
    param()
    $first = ([string]$script:FirstNameInput.Text).Trim()
    $last = ([string]$script:LastNameInput.Text).Trim()
    if ($null -eq $script:Config -or [string]::IsNullOrWhiteSpace($first) -or [string]::IsNullOrWhiteSpace($last)) {
        $script:UsernameCheck = $null
        $script:QueuedUsernameCheck = $false
        if (-not $script:Sync.Busy -and $null -eq $script:SearchOp) { $script:Sync.Status = 'Ready.' }
        Update-OnboardPlan
        return
    }
    if (-not $script:Sync.GraphConnected) {
        $script:UsernameCheck = $null
        $script:QueuedUsernameCheck = $false
        Update-OnboardPlan
        return
    }
    if ($script:Sync.Busy -or $null -ne $script:PendingOp -or $null -ne $script:SearchOp) {
        $script:QueuedUsernameCheck = $true
        return
    }
    $domain = Get-SelectedValueText $script:DomainCombo
    if ([string]::IsNullOrWhiteSpace($domain)) { $domain = [string]$script:Config.organization.defaultDomain }
    $formatId = Get-SelectedValueText $script:FormatCombo
    $key = Get-OnboardUsernameRequestKey -FirstName $first -LastName $last -FormatId $formatId -Domain $domain
    $script:QueuedUsernameCheck = $false
    $started = Start-UiSearch -Kind 'UsernameCheck' -Meta $key -StatusText 'Checking username availability...' -Script 'param($SyncArg, $ConfigArg, $First, $Last, $FormatId, $Domain, $Key) Test-OnboardUsername -Sync $SyncArg -Config $ConfigArg -FirstName $First -LastName $Last -FormatId $FormatId -Domain $Domain -RequestKey $Key' -Arguments @($script:Sync, $script:Config, $first, $last, $formatId, $domain, $key)
    if (-not $started) {
        $script:QueuedUsernameCheck = $true
    }
    Update-OnboardPlan
}

function Start-ManagerSearch {
    <# Starts a manager search for the supplied query, or queues the latest query while the worker is busy. #>
    [CmdletBinding()]
    param([string]$Query = '')
    $q = ([string]$Query).Trim()
    if ($q.Length -lt 2) {
        $script:ManagerSuggestionBorder.Visibility = [System.Windows.Visibility]::Collapsed
        $script:ManagerSuggestionList.ItemsSource = $null
        Set-ManagerSearchStatus -Text $(if ($q.Length -eq 0) { '' } else { 'Type at least 2 characters to search for a manager.' }) -Color $script:BrushMuted
        return
    }
    if (-not $script:Sync.GraphConnected) {
        Set-ManagerSearchStatus -Text 'Connect to Microsoft Graph to search for managers.' -Color $script:BrushWarn
        return
    }
    if ($script:Sync.Busy -or $null -ne $script:PendingOp -or $null -ne $script:SearchOp) {
        $script:QueuedManagerQuery = $q
        return
    }
    $script:QueuedManagerQuery = $null
    Set-ManagerSearchStatus -Text 'Searching for managers...' -Color $script:BrushMuted
    $started = Start-UiSearch -Kind 'ManagerSearch' -Meta $q -StatusText 'Searching for managers...' -Script 'param($SyncArg, $QueryText) Search-OnboardManagers -Sync $SyncArg -Query $QueryText -Limit 8' -Arguments @($script:Sync, $q)
    if (-not $started) { $script:QueuedManagerQuery = $q }
}

function Schedule-UsernameCheck {
    [CmdletBinding()]
    param([int]$DelayMs = 350)
    if ($null -eq $script:UsernameDebounceTimer) { return }
    try {
        $script:UsernameDebounceTimer.Stop()
        $script:UsernameDebounceTimer.Interval = [TimeSpan]::FromMilliseconds([Math]::Max(10, $DelayMs))
        $script:UsernameDebounceTimer.Start()
    } catch { }
}

function Schedule-ManagerSearch {
    [CmdletBinding()]
    param()
    if ($null -eq $script:ManagerDebounceTimer) { return }
    try {
        $script:ManagerDebounceTimer.Stop()
        $script:ManagerDebounceTimer.Interval = [TimeSpan]::FromMilliseconds(350)
        $script:ManagerDebounceTimer.Start()
    } catch { }
}

function Invoke-UiTick {
    <# UI timer tick: drains the log queue, completes finished operations and updates status. #>
    [CmdletBinding()]
    param()
    $s = $script:Sync
    if ($null -eq $s) { return }

    try {
        $sb = New-Object System.Text.StringBuilder
        $entry = $null
        $drained = 0
        while ($drained -lt 300 -and $s.LogQueue.TryDequeue([ref]$entry)) {
            $drained++
            [void]$sb.AppendLine((Format-OnboardLogEntry -Entry $entry))
        }
        if ($sb.Length -gt 0) {
            $script:LogBox.AppendText($sb.ToString())
            $script:LogBox.ScrollToEnd()
        }

        if ($null -ne $script:PendingOp) {
            Complete-UiOperation
        } elseif ($null -ne $script:SearchOp) {
            Complete-UiSearch
        }

        $idle = (-not $s.Busy) -and ($null -eq $script:PendingOp) -and ($null -eq $script:SearchOp)
        if ($idle) {
            if ($script:QueuedUsernameCheck -and -not $script:UsernameDebounceTimer.IsEnabled) {
                if ($null -eq $script:SelectedManager -or $true) {
                    # Username checks take priority over manager searches so the plan becomes actionable first.
                    if ($script:QueuedManagerQuery -ne $null -and -not $script:ManagerDebounceTimer.IsEnabled) {
                        # leave the manager query queued; Start-UsernameCheck either starts or clears the flag when inputs are not ready
                    }
                    Start-UsernameCheck
                }
            }
            $idle = (-not $s.Busy) -and ($null -eq $script:PendingOp) -and ($null -eq $script:SearchOp)
            if ($idle -and $null -ne $script:QueuedManagerQuery -and -not $script:ManagerDebounceTimer.IsEnabled) {
                $mq = [string]$script:QueuedManagerQuery
                $script:QueuedManagerQuery = $null
                $current = ([string]$script:ManagerInput.Text).Trim()
                if ($null -eq $script:SelectedManager -and $current.Length -ge 2 -and $mq -eq $current) {
                    Start-ManagerSearch -Query $current
                }
            }
        }

        Update-UiChrome
    } catch {
        try {
            $msg = Get-OnboardErrorText $_
            Write-OnboardLog 'ERROR' 'UI' ('UI timer error: {0}' -f $msg)
        } catch { }
    }
}

# ---------------------------------------------------------------------------------------------------
# User actions
# ---------------------------------------------------------------------------------------------------

function Start-OnboardCreateUi {
    <# Validates the current plan, shows the confirmation dialog and starts the worker create/dry-run operation. #>
    [CmdletBinding()]
    param()
    if ($script:Sync.Busy -or $null -ne $script:PendingOp -or $null -ne $script:SearchOp) { return }
    if ($script:ResetRequired) {
        $script:Sync.Status = 'A user was already created. Select Next user to reset the form before onboarding another account.'
        Update-UiChrome
        return
    }
    Update-OnboardPlan
    $plan = $script:Plan
    if ($null -eq $plan -or -not [bool]$plan.Ready) {
        $script:Sync.Status = 'Resolve the blocking issues in the plan before continuing.'
        Update-UiChrome
        return
    }
    $config = $script:Config
    $activePwd = Get-ActivePassword
    $planUsesTap = $false
    try { $planUsesTap = [bool]$plan.Password.UseTemporaryAccessPass } catch { $planUsesTap = $false }
    if (-not $planUsesTap -and [string]::IsNullOrEmpty($activePwd)) {
        $script:Sync.Status = 'A temporary password is required before continuing.'
        Update-UiChrome
        return
    }

    $loc = $plan.Location
    $req = @{
        FirstName           = [string]$plan.Identity.FirstName
        LastName            = [string]$plan.Identity.LastName
        DisplayName         = [string]$plan.Identity.DisplayName
        LocalPart           = [string]$plan.Identity.LocalPart
        Domain              = [string]$plan.Identity.Domain
        Upn                 = [string]$plan.Identity.Upn
        JobTitle            = [string]$plan.JobTitle
        Department          = [string]$plan.DepartmentName
        DepartmentId        = [string]$plan.DepartmentId
        LocationId          = [string]$plan.LocationId
        UsageLocation       = [string]$plan.UsageLocation.code
        Office              = [string]$plan.Office
        Company             = [string]$plan.Company
        StreetAddress       = $(if ($null -ne $loc) { [string]$loc.streetAddress } else { '' })
        City                = $(if ($null -ne $loc) { [string]$loc.city } else { '' })
        State               = $(if ($null -ne $loc) { [string]$loc.state } else { '' })
        PostalCode          = $(if ($null -ne $loc) { [string]$loc.postalCode } else { '' })
        Country             = $(if ($null -ne $loc) { [string]$loc.country } else { '' })
        BusinessPhone       = $(if ($null -ne $loc) { [string]$loc.phone } else { '' })
        PreferredLanguage   = [string]$plan.Language
        Manager             = $plan.Manager
        LicenseKeys         = @($plan.Licenses | ForEach-Object { [string]$_.Key })
        GroupKeys           = @($plan.Groups | ForEach-Object { [string]$_.Key })
        DryRun              = [bool]$plan.DryRun
        Contractor          = [bool]$plan.Contractor
        AccountEnabled      = [bool]$plan.AccountEnabled
        ForceChangePassword = [bool]$plan.Password.ForceChange
        CustomPassword      = [bool]$plan.Password.Custom
        Password            = $activePwd
        Confirmation        = ''
        TicketReference     = [string]$plan.TicketReference
        CopyAccessFromUpn   = [string]$plan.CopyAccessFromUpn
        UseTemporaryAccessPass = [bool]$plan.UseTemporaryAccessPass
        TemporaryAccessPassLifetimeMinutes = $(if ($plan.TemporaryAccessPass) { [int]$plan.TemporaryAccessPass.LifetimeMinutes } else { 60 })
        TemporaryAccessPassOneTimeUse = $(if ($plan.TemporaryAccessPass) { [bool]$plan.TemporaryAccessPass.OneTimeUse } else { $true })
        EmployeeId          = [string]$plan.EmployeeId
        EmployeeType        = [string]$plan.EmployeeType
        EmployeeHireDate    = [string]$plan.EmployeeHireDate
        EmployeeLeaveDateTime = [string]$plan.EmployeeLeaveDateTime
        MobilePhone         = [string]$plan.MobilePhone
        OtherMails          = @($plan.OtherMails)
        ShowInAddressList   = [bool]$plan.ShowInAddressList
        PlanText            = [string]$script:PlanPreviewBox.Text
    }

    $isDryRun = [bool]$plan.DryRun
    $requireTyped = ((-not $isDryRun) -and [bool]$config.safety.requireTypedConfirmation)
    $answer = Show-OnboardConfirmDialog -PlanText ([string]$script:PlanPreviewBox.Text) -DryRun:$isDryRun -RequireTypedUpn:$requireTyped -Upn ([string]$plan.Identity.Upn)
    if (-not $answer.Confirmed) {
        $script:Sync.Status = 'Creation cancelled.'
        Update-UiChrome
        return
    }
    if (-not $isDryRun) {
        $req['Confirmation'] = $(if ($requireTyped) { [string]$answer.Typed } else { '' })
    }

    if ($isDryRun) {
        Write-OnboardLog 'ACTION' 'Onboarding' ('Operator confirmed a DRY RUN for {0}.' -f [string]$plan.Identity.Upn)
    } else {
        Write-OnboardLog 'ACTION' 'Onboarding' ('Operator confirmed LIVE creation for {0}.' -f [string]$plan.Identity.Upn)
    }

    $started = Invoke-UiOperation -Operation 'Create' -Script 'param($SyncArg, $RequestArg) Invoke-OnboardCreate -Sync $SyncArg -Request $RequestArg' -Arguments @($script:Sync, $req)
    if (-not $started) {
        $script:Sync.Status = 'The onboarding operation could not be started. Wait for the current operation to finish.'
        Update-UiChrome
    }
}

function Reset-OnboardForNextUser {
    <# Clears person-specific fields and secrets after a completed live creation while keeping department/location/access defaults. #>
    [CmdletBinding()]
    param()
    if ($script:Sync.Busy -or $null -ne $script:PendingOp -or $null -ne $script:SearchOp) { return }

    $null = Clear-OnboardClipboard
    $cfg = $script:Config
    $newPassword = New-OnboardUiPassword
    $wasContractor = ($script:ContractorCheck.IsChecked -eq $true)
    $forceChange = $true
    $accountEnabled = $true
    $dryRunDefault = $true
    if ($cfg) {
        $forceChange = [bool]$cfg.password.requireChangeNextSignIn
        $accountEnabled = [bool]$cfg.defaults.accountEnabled
        $dryRunDefault = [bool]$cfg.safety.dryRunDefault
    }

    if ($script:UsernameDebounceTimer) { try { $script:UsernameDebounceTimer.Stop() } catch { } }
    if ($script:ManagerDebounceTimer) { try { $script:ManagerDebounceTimer.Stop() } catch { } }
    $script:QueuedUsernameCheck = $false
    $script:QueuedManagerQuery = $null

    $script:SuppressEvents = $true
    try {
        $script:FirstNameInput.Text = ''
        $script:LastNameInput.Text = ''
        $script:DisplayNameInput.Text = ''
        $script:DisplayNameManual = $false
        $script:DisplayNameHint.Text = 'Auto-generated from the first and last name. Edit it if the directory name should differ.'
        $script:UsernameCheck = $null
        $script:SelectedManager = $null
        $script:ManagerInput.Text = ''
        $script:ManagerSelectedBorder.Visibility = [System.Windows.Visibility]::Collapsed
        $script:ManagerSuggestionBorder.Visibility = [System.Windows.Visibility]::Collapsed
        $script:ManagerSuggestionList.ItemsSource = $null
        Set-ManagerSearchStatus -Text ''
        $script:GeneratedPasswordBox.Text = $newPassword
        $script:CustomPasswordCheck.IsChecked = $false
        $script:CustomPasswordPanel.Visibility = [System.Windows.Visibility]::Collapsed
        $script:CustomPasswordBox.Password = ''
        $script:ConfirmPasswordBox.Password = ''
        $script:ForceChangeCheck.IsChecked = $forceChange
        $script:AccountEnabledCheck.IsChecked = $accountEnabled
        $script:DryRunCheck.IsChecked = $dryRunDefault
        $script:ContractorCheck.IsChecked = $false
        $script:TicketReferenceInput.Text = ''
        $script:CopyAccessFromInput.Text = ''
        $script:EmployeeIdInput.Text = ''
        $script:EmployeeTypeInput.Text = ''
        $script:EmployeeHireDateInput.Text = ''
        $script:EmployeeLeaveDateInput.Text = ''
        $script:MobilePhoneInput.Text = ''
        $script:OtherMailsInput.Text = ''
        $script:ShowInAddressListCheck.IsChecked = $true
        $script:UseTemporaryAccessPassCheck.IsChecked = $false
        $tapLifetimeReset = 60
        $tapOneTimeReset = $true
        try {
            if ($cfg.options.temporaryAccessPass) {
                if ($null -ne $cfg.options.temporaryAccessPass.defaultLifetimeMinutes) { $tapLifetimeReset = [int]$cfg.options.temporaryAccessPass.defaultLifetimeMinutes }
                if ($null -ne $cfg.options.temporaryAccessPass.defaultOneTimeUse) { $tapOneTimeReset = [bool]$cfg.options.temporaryAccessPass.defaultOneTimeUse }
            }
        } catch { }
        $script:TapLifetimeInput.Text = [string]$tapLifetimeReset
        $script:TapOneTimeCheck.IsChecked = $tapOneTimeReset
    } finally {
        $script:SuppressEvents = $false
    }
    if ($wasContractor) { Apply-ContractorSelectionUi -Checked $false }

    $script:Sync.DryRun = $dryRunDefault
    $script:Sync.LastResult = $null
    $script:Sync.LastError = $null
    $script:ResetRequired = $false
    $script:Sync.Status = 'Ready for the next user. Department, location, job title and access selections were kept.'
    Write-OnboardLog 'INFO' 'Session' 'Form reset for the next user. Person-specific fields and secrets were cleared; department, location, job title and access selections were kept.'
    Update-OnboardPlan
    try { $null = $script:FirstNameInput.Focus() } catch { }
}

function Split-OnboardCsvList {
    [CmdletBinding()]
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return @() }
    return @($Text -split '[,;|]+' | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ })
}

function ConvertTo-OnboardCsvRowRequest {
    <# Converts one imported CSV row into a worker request hashtable using configuration defaults. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Row, [bool]$DryRun = $true)
    $cfg = $script:Config
    $first = [string]$Row['FirstName']
    $last = [string]$Row['LastName']
    $deptId = [string]$Row['DepartmentId']
    if ([string]::IsNullOrWhiteSpace($deptId) -and $cfg.defaults) { $deptId = [string]$cfg.defaults.departmentId }
    $dept = Get-OnboardConfigDepartment -Config $cfg -Id $deptId
    $locId = [string]$Row['LocationId']
    if ([string]::IsNullOrWhiteSpace($locId) -and $null -ne $dept -and -not [string]::IsNullOrWhiteSpace([string]$dept.defaultLocationId)) { $locId = [string]$dept.defaultLocationId }
    if ([string]::IsNullOrWhiteSpace($locId) -and $cfg.defaults) { $locId = [string]$cfg.defaults.locationId }
    $loc = Get-OnboardConfigLocation -Config $cfg -Id $locId
    $usage = [string]$Row['UsageLocation']
    if ([string]::IsNullOrWhiteSpace($usage) -and $null -ne $loc) { $usage = [string]$loc.usageLocation }
    if ([string]::IsNullOrWhiteSpace($usage) -and $cfg.organization) { $usage = [string]$cfg.organization.defaultUsageLocation }
    $jobTitle = [string]$Row['JobTitle']
    if ([string]::IsNullOrWhiteSpace($jobTitle) -and $null -ne $dept) { $jobTitle = [string]$dept.defaultJobTitle }
    $licenseKeys = @(Split-OnboardCsvList ([string]$Row['LicenseKeys']))
    if ($licenseKeys.Count -eq 0 -and $null -ne $dept) {
        $catalog = @(Get-OnboardAvailableLicenses -Config $cfg -Sync $script:Sync)
        $licenseKeys = @(Get-OnboardDepartmentLicenseKeys -Department $dept -Catalog $catalog)
    }
    $groupKeys = @(Split-OnboardCsvList ([string]$Row['GroupKeys']))
    if ($groupKeys.Count -eq 0 -and $null -ne $dept) { $groupKeys = @($dept.groupKeys | ForEach-Object { [string]$_ }) }
    $manager = $null
    $mgrId = [string]$Row['ManagerId']
    if (-not [string]::IsNullOrWhiteSpace($mgrId)) {
        $mgrName = [string]$Row['ManagerDisplayName']
        if ([string]::IsNullOrWhiteSpace($mgrName)) { $mgrName = $mgrId }
        $manager = [pscustomobject]@{ Id = $mgrId; DisplayName = $mgrName; UserPrincipalName = [string]$Row['ManagerUpn'] }
    }
    $displayName = [string]$Row['DisplayName']
    if ([string]::IsNullOrWhiteSpace($displayName)) { $displayName = (('{0} {1}' -f $first, $last).Trim()) }
    $tapRequested = $false
    $tapRaw = [string]$Row['UseTemporaryAccessPass']
    if (-not [string]::IsNullOrWhiteSpace($tapRaw)) { $tapRequested = ConvertTo-OnboardBoolean $tapRaw $false }
    $tapLifetime = [string]$Row['TemporaryAccessPassLifetimeMinutes']
    if ([string]::IsNullOrWhiteSpace($tapLifetime)) {
        $tapLifetime = '60'
        try { if ($null -ne $cfg.options.temporaryAccessPass.defaultLifetimeMinutes) { $tapLifetime = [string][int]$cfg.options.temporaryAccessPass.defaultLifetimeMinutes } } catch { }
    }
    $tapOneTime = $true
    try { if ($null -ne $cfg.options.temporaryAccessPass.defaultOneTimeUse) { $tapOneTime = [bool]$cfg.options.temporaryAccessPass.defaultOneTimeUse } } catch { }
    if (-not [string]::IsNullOrWhiteSpace([string]$Row['TemporaryAccessPassOneTimeUse'])) { $tapOneTime = ConvertTo-OnboardBoolean ([string]$Row['TemporaryAccessPassOneTimeUse']) $tapOneTime }
    $showAddr = $true
    if (-not [string]::IsNullOrWhiteSpace([string]$Row['ShowInAddressList'])) { $showAddr = ConvertTo-OnboardBoolean ([string]$Row['ShowInAddressList']) $true }
    $accountEnabled = [bool]$cfg.defaults.accountEnabled
    if (-not [string]::IsNullOrWhiteSpace([string]$Row['AccountEnabled'])) { $accountEnabled = ConvertTo-OnboardBoolean ([string]$Row['AccountEnabled']) $accountEnabled }
    $forceChange = [bool]$cfg.password.requireChangeNextSignIn
    if (-not [string]::IsNullOrWhiteSpace([string]$Row['ForceChangePassword'])) { $forceChange = ConvertTo-OnboardBoolean ([string]$Row['ForceChangePassword']) $forceChange }
    return @{
        FirstName = $first; LastName = $last; DisplayName = $displayName; FormatId = [string]$Row['FormatId']; Domain = [string]$Row['Domain']
        JobTitle = $jobTitle; DepartmentId = $deptId; LocationId = $locId; UsageLocation = $usage
        Manager = $manager; LicenseKeys = @($licenseKeys); GroupKeys = @($groupKeys)
        DryRun = $DryRun; AccountEnabled = $accountEnabled; ForceChangePassword = $forceChange; CustomPassword = $false
        Password = (New-OnboardConfiguredPassword -Config $cfg); Confirmation = ''
        TicketReference = [string]$Row['TicketReference']; CopyAccessFromUpn = [string]$Row['CopyAccessFromUpn']
        UseTemporaryAccessPass = $tapRequested; TemporaryAccessPassLifetimeMinutes = $tapLifetime; TemporaryAccessPassOneTimeUse = $tapOneTime
        EmployeeId = [string]$Row['EmployeeId']; EmployeeType = [string]$Row['EmployeeType']
        EmployeeHireDate = [string]$Row['EmployeeHireDate']; EmployeeLeaveDateTime = [string]$Row['EmployeeLeaveDateTime']
        MobilePhone = [string]$Row['MobilePhone']; OtherMails = [string]$Row['OtherMails']; ShowInAddressList = $showAddr
    }
}

function Start-OnboardCsvBatchUi {
    <# Starts the sequential CSV bulk onboarding batch in the worker runspace. #>
    [CmdletBinding()]
    param()
    if ($script:Sync.Busy -or $null -ne $script:PendingOp -or $null -ne $script:SearchOp) { return }
    if ($script:ResetRequired) {
        $script:Sync.Status = 'A user was already created. Select Next user to reset the form before running another batch.'
        Update-UiChrome
        return
    }
    $rows = @($script:CsvRows)
    if ($rows.Count -eq 0 -or $null -eq $script:Config) {
        $script:Sync.Status = 'Import a CSV file with at least one row before running the batch.'
        Update-UiChrome
        return
    }
    $dryRun = ($script:DryRunCheck.IsChecked -eq $true)
    if (-not $dryRun) {
        $answer = [System.Windows.MessageBox]::Show($script:Window, ('Create {0} user(s) from the CSV file in LIVE mode?{1}{1}Each row is validated and created sequentially. Generation of usernames, typed UPN confirmations and creation limits are handled by the batch worker. The account is never deleted automatically if a follow-up step fails.' -f $rows.Count, [Environment]::NewLine), 'Confirm CSV bulk onboarding', 'YesNo', 'Warning')
        if ($answer -ne [System.Windows.MessageBoxResult]::Yes) {
            $script:Sync.Status = 'CSV batch cancelled.'
            Update-UiChrome
            return
        }
    }
    $requests = @()
    foreach ($row in $rows) { $requests += (ConvertTo-OnboardCsvRowRequest -Row $row -DryRun $dryRun) }
    $started = Invoke-UiOperation -Operation 'CsvBatch' -Script 'param($SyncArg, $RowsArg, $DryRunArg, $ConfirmedArg) Invoke-OnboardCsvBatch -Sync $SyncArg -Rows $RowsArg -DryRun:$DryRunArg -BulkConfirmed:$ConfirmedArg' -Arguments @($script:Sync, $requests, [bool]$dryRun, [bool](-not $dryRun))
    if (-not $started) {
        $script:Sync.Status = 'The CSV batch could not be started. Wait for the current operation to finish.'
        Update-UiChrome
    }
}

function Start-OnboardResumeUi {
    <# Starts a worker resume of failed steps from the last created user's run. #>
    [CmdletBinding()]
    param()
    if ($script:Sync.Busy -or $null -ne $script:PendingOp -or $null -ne $script:SearchOp) { return }
    $started = Invoke-UiOperation -Operation 'Resume' -Script 'param($SyncArg) Invoke-OnboardResume -Sync $SyncArg' -Arguments @($script:Sync)
    if (-not $started) {
        $script:Sync.Status = 'Resume could not be started. Wait for the current operation to finish.'
        Update-UiChrome
    }
}

function Export-OnboardPlanUi {
    <# Saves the current plan preview text to a file chosen by the operator (for approval or ticket hand-off). #>
    [CmdletBinding()]
    param()
    if ($null -eq $script:Plan) {
        $script:Sync.Status = 'No plan is available to export yet.'
        Update-UiChrome
        return
    }
    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Title = 'Export onboarding plan'
    $dlg.Filter = 'Text files (*.txt)|*.txt|All files (*.*)|*.*'
    $dlg.DefaultExt = '.txt'
    $stamp = (Get-Date).ToString('yyyyMMdd_HHmmss')
    $dlg.FileName = ('OnboardingPlan_{0}.txt' -f $stamp)
    $ok = $dlg.ShowDialog($script:Window)
    if ($ok -ne $true) { return }
    try {
        $planText = [string]$script:PlanPreviewBox.Text
        Write-OnboardTextFile -Path $dlg.FileName -Text $planText
        $script:Sync.Status = ('Plan exported to {0}.' -f $dlg.FileName)
        Write-OnboardLog 'OK' 'Plan' ('Onboarding plan exported to {0}.' -f $dlg.FileName)
    } catch {
        $script:Sync.Status = ('Plan export failed: {0}' -f (Get-OnboardErrorText $_))
        Write-OnboardLog 'ERROR' 'Plan' $script:Sync.Status
    }
    Update-UiChrome
}

function Import-OnboardRestoreSnapshotUi {
    <# Prompts for a permissions snapshot JSON or an onboarding run JSON file, validates it strictly and loads it into the Restore tab. #>
    [CmdletBinding()]
    param()
    if ($script:Sync.Busy -or $null -ne $script:PendingOp -or $null -ne $script:SearchOp) { return }
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Title = 'Import permissions snapshot or onboarding run JSON'
    $dlg.Filter = 'JSON files (*.json)|*.json|All files (*.*)|*.*'
    $dlg.CheckFileExists = $true
    $dlg.Multiselect = $false
    try {
        if ($null -ne $script:Sync -and (Test-Path -LiteralPath ([string]$script:Sync.LogDirectory))) { $dlg.InitialDirectory = [string]$script:Sync.LogDirectory }
    } catch { }
    $ok = $false
    try { $ok = [bool]$dlg.ShowDialog($script:Window) } catch { $ok = [bool]$dlg.ShowDialog() }
    if (-not $ok) { return }
    $path = [string]$dlg.FileName
    $raw = ''
    $readError = ''
    try {
        $info = New-Object System.IO.FileInfo($path)
        if (-not $info.Exists) { throw 'The selected file no longer exists.' }
        if ($info.Length -gt 5242880) { throw 'The selected JSON file is larger than 5 MB and was rejected.' }
        $raw = [System.IO.File]::ReadAllText($path)
    } catch { $readError = Get-OnboardErrorText $_ }
    if ($readError) {
        $script:RestoreStatusText.Text = ('Import failed: {0}' -f $readError)
        Write-OnboardLog 'WARN' 'Restore' ('Restore source import rejected for {0}: {1}' -f $path, $readError)
        [System.Windows.MessageBox]::Show($script:Window, $readError, 'JSON import failed', 'OK', 'Warning') | Out-Null
        Update-UiChrome
        return
    }
    $parsed = ConvertFrom-OnboardRestoreSnapshot -Json $raw
    if (-not [bool]$parsed.Ok) {
        $msg = [string]$parsed.Error
        $script:RestoreStatusText.Text = ('Import rejected: {0}' -f $msg)
        Write-OnboardLog 'WARN' 'Restore' ('Restore source import rejected for {0}: {1}' -f $path, $msg)
        [System.Windows.MessageBox]::Show($script:Window, ('The selected file is not a valid permissions snapshot or onboarding run JSON.{0}{0}{1}' -f [Environment]::NewLine, $msg), 'JSON import rejected', 'OK', 'Warning') | Out-Null
        Update-UiChrome
        return
    }
    $snap = $parsed.Snapshot
    $snapSource = ''
    try { $snapSource = [string]$snap.Source } catch { $snapSource = '' }
    $isRunRecord = ($snapSource -eq 'OnboardingRun')
    $sourceLabel = if ($isRunRecord) { 'Onboarding run JSON' } else { 'Permissions snapshot' }
    $script:RestoreSnapshot = $snap
    $script:RestoreSnapshotJson = $raw
    $script:RestoreSnapshotPath = $path
    $snapUpn = [string]$snap.User.UserPrincipalName
    $snapNick = [string]$snap.User.MailNickname
    if (-not [string]::IsNullOrWhiteSpace($snapUpn)) {
        $script:SuppressEvents = $true
        try { $script:RestoreTargetUpnInput.Text = $snapUpn } finally { $script:SuppressEvents = $false }
    }
    try { $script:RestorePreviewBox.Text = Get-OnboardRestoreSnapshotText -Snapshot $snap } catch { $script:RestorePreviewBox.Text = '' }
    $licCount = @($snap.Licenses).Count
    $grpCount = @($snap.Groups).Count
    $mgrText = 'none'
    if ($null -ne $snap.Manager) {
        if (-not [string]::IsNullOrWhiteSpace([string]$snap.Manager.DisplayName)) { $mgrText = [string]$snap.Manager.DisplayName }
        elseif (-not [string]::IsNullOrWhiteSpace([string]$snap.Manager.UserPrincipalName)) { $mgrText = [string]$snap.Manager.UserPrincipalName }
        else { $mgrText = [string]$snap.Manager.Id }
    }
    $targetLabel = if ($snapUpn) { $snapUpn } elseif ($snapNick) { $snapNick } else { 'unknown user' }
    $exportedText = if ($snap.ExportedAt) { [string]$snap.ExportedAt } else { '(date not recorded)' }
    $versionLabel = if ($snap.ToolVersion) { [string]$snap.ToolVersion } else { 'unknown' }
    $fileLabel = [System.IO.Path]::GetFileName($path)
    if ($isRunRecord) {
        $outcomeText = ''
        try { $outcomeText = [string]$snap.SourceOutcome } catch { $outcomeText = '' }
        $script:RestoreSnapshotStatusText.Text = ('Onboarding run JSON loaded for {0} from {1} (completed {2} by v{3}, Outcome {4}): {5} license(s), {6} group(s), manager: {7}.' -f $targetLabel, $fileLabel, $exportedText, $versionLabel, $outcomeText, $licCount, $grpCount, $mgrText)
    } else {
        $script:RestoreSnapshotStatusText.Text = ('Snapshot loaded for {0} from {1} (exported {2} by v{3}): {4} license(s), {5} group(s), manager: {6}.' -f $targetLabel, $fileLabel, $exportedText, $versionLabel, $licCount, $grpCount, $mgrText)
    }
    if ([string]::IsNullOrWhiteSpace($snapUpn)) {
        $script:RestoreStatusText.Text = ('{0} imported, but it has no userPrincipalName. Enter the target UPN above and run a dry run to preview the restore. The imported permissions are applied to the UPN you enter.' -f $sourceLabel)
    } else {
        $script:RestoreStatusText.Text = ('{0} imported for {1}. Confirm the target UPN, then run a dry run to preview the restore.' -f $sourceLabel, $snapUpn)
    }
    $script:Sync.Status = ('{0} imported: {1}.' -f $sourceLabel, $fileLabel)
    if ($isRunRecord) {
        Write-OnboardLog 'OK' 'Restore' ('Onboarding run JSON imported from {0}: user {1}, {2} license(s), {3} group(s), manager: {4}.' -f $path, $targetLabel, $licCount, $grpCount, $mgrText)
    } else {
        Write-OnboardLog 'OK' 'Restore' ('Permissions snapshot imported from {0}: user {1}, {2} license(s), {3} group(s), manager: {4}.' -f $path, $targetLabel, $licCount, $grpCount, $mgrText)
    }
    Update-UiChrome
}

function Clear-OnboardRestoreUi {
    <# Clears the loaded snapshot, target UPN and restore status on the Restore tab. #>
    [CmdletBinding()]
    param()
    if ($script:Sync.Busy -or $null -ne $script:PendingOp -or $null -ne $script:SearchOp) { return }
    $script:RestoreSnapshot = $null
    $script:RestoreSnapshotJson = ''
    $script:RestoreSnapshotPath = ''
    $script:RestorePendingExportPath = ''
    $script:RestoreLastResult = $null
    $script:SuppressEvents = $true
    try {
        $script:RestoreTargetUpnInput.Text = ''
        $script:RestoreDryRunCheck.IsChecked = $true
    } finally {
        $script:SuppressEvents = $false
    }
    $script:RestoreSnapshotStatusText.Text = 'No permissions snapshot or onboarding run JSON is loaded.'
    $script:RestorePreviewBox.Text = 'No permissions snapshot or onboarding run JSON is loaded. Export a snapshot for an existing user, or import a previously exported snapshot or an onboarding run JSON.'
    $script:RestoreStatusText.Text = 'Restore form cleared. Import a permissions snapshot or onboarding run JSON, confirm the target UPN, then run a dry run to preview the restore.'
    $script:Sync.Status = 'Restore form cleared.'
    Write-OnboardLog 'INFO' 'Restore' 'Restore form cleared; the loaded snapshot reference was removed from the tab.'
    Update-UiChrome
}

function Start-OnboardRestoreExportUi {
    <# Prompts for a save location and starts the read-only worker that captures the user's permissions snapshot. #>
    [CmdletBinding()]
    param()
    if ($script:Sync.Busy -or $null -ne $script:PendingOp -or $null -ne $script:SearchOp) { return }
    if ($null -eq $script:Config) {
        $script:Sync.Status = 'A valid configuration is required before exporting a permissions snapshot.'
        Update-UiChrome
        return
    }
    if (-not $script:Sync.GraphConnected) {
        $script:Sync.Status = 'Connect to Microsoft Graph before exporting a permissions snapshot.'
        Update-UiChrome
        return
    }
    $upn = ([string]$script:RestoreTargetUpnInput.Text).Trim().ToLowerInvariant()
    if ([string]::IsNullOrWhiteSpace($upn) -or $upn -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') {
        $script:RestoreStatusText.Text = 'Enter a valid existing user UPN (for example jdoe@contoso.com) before exporting a snapshot.'
        $script:Sync.Status = 'Enter a valid UPN to export a permissions snapshot.'
        Write-OnboardLog 'WARN' 'Restore' 'Snapshot export was not started because the target UPN is missing or invalid.'
        Update-UiChrome
        return
    }
    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Title = 'Export permission snapshot'
    $dlg.Filter = 'Permissions snapshot JSON (*.json)|*.json|All files (*.*)|*.*'
    $dlg.DefaultExt = '.json'
    $dlg.AddExtension = $true
    $dlg.OverwritePrompt = $true
    $userToken = $upn
    if ($upn -match '^([^@]+)@') { $userToken = $Matches[1] }
    $dlg.FileName = Get-OnboardPermissionSnapshotFileName -UserName $userToken -At (Get-Date)
    try {
        $logDir = [string]$script:Sync.LogDirectory
        if (-not [string]::IsNullOrWhiteSpace($logDir)) {
            $snapFolder = Get-OnboardArtifactFolder -Directory $logDir -At (Get-Date)
            if (-not (Test-Path -LiteralPath $snapFolder)) { $null = New-Item -ItemType Directory -Path $snapFolder -Force -ErrorAction Stop }
            $dlg.InitialDirectory = $snapFolder
        }
    } catch { }
    $ok = $false
    try { $ok = [bool]$dlg.ShowDialog($script:Window) } catch { $ok = [bool]$dlg.ShowDialog() }
    if (-not $ok) { return }
    $path = [string]$dlg.FileName
    $script:RestorePendingExportPath = $path
    Write-OnboardLog 'ACTION' 'Restore' ('Operator requested a permissions snapshot export for {0} to {1}.' -f $upn, $path)
    $started = Invoke-UiOperation -Operation 'RestoreExport' -Script 'param($SyncArg, $UpnArg) Get-OnboardUserPermissionSnapshot -Sync $SyncArg -Upn $UpnArg' -Arguments @($script:Sync, $upn)
    if (-not $started) {
        $script:RestorePendingExportPath = ''
        $script:Sync.Status = 'The snapshot export could not be started. Wait for the current operation to finish.'
        Update-UiChrome
    }
}

function Start-OnboardRestoreRunUi {
    <# Validates the Restore tab inputs, shows the restore confirmation dialog and starts the restore worker. #>
    [CmdletBinding()]
    param()
    if ($script:Sync.Busy -or $null -ne $script:PendingOp -or $null -ne $script:SearchOp) { return }
    $config = $script:Config
    if ($null -eq $config) {
        $script:Sync.Status = 'A valid configuration is required before restoring permissions.'
        Update-UiChrome
        return
    }
    $snapshot = $script:RestoreSnapshot
    if ($null -eq $snapshot) {
        $script:RestoreStatusText.Text = 'Import a permissions snapshot JSON or onboarding run JSON file before restoring access.'
        $script:Sync.Status = 'Import a permissions snapshot or onboarding run JSON before restoring.'
        Update-UiChrome
        return
    }
    $targetUpn = ([string]$script:RestoreTargetUpnInput.Text).Trim().ToLowerInvariant()
    if ([string]::IsNullOrWhiteSpace($targetUpn) -or $targetUpn -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') {
        $script:RestoreStatusText.Text = 'Enter a valid target user UPN (for example jdoe@contoso.com) before restoring.'
        $script:Sync.Status = 'Enter a valid target UPN to restore permissions.'
        Write-OnboardLog 'WARN' 'Restore' 'Permission restore was not started because the target UPN is missing or invalid.'
        Update-UiChrome
        return
    }
    if (-not $script:Sync.GraphConnected) {
        $script:Sync.Status = 'Connect to Microsoft Graph before restoring permissions.'
        Update-UiChrome
        return
    }
    $profile = Get-OnboardPermissionProfile -Config $config
    if ($profile -eq 'readonly') {
        $msg = 'The permission profile is read-only (options.permissionProfile = readonly); permission restore is disabled. Set options.permissionProfile to "provisioning" in onboarding.config.json, reload the configuration, then Disconnect and Connect again.'
        $script:RestoreStatusText.Text = $msg
        $script:Sync.Status = 'Permission restore is blocked by the read-only permission profile.'
        Write-OnboardLog 'WARN' 'Restore' $msg
        Update-UiChrome
        return
    }
    $caps = $script:Capabilities
    try { $caps = Get-OnboardOperatorCapabilities -Permission $script:Sync.Permissions -Profile $profile } catch { $caps = $null }
    if ($null -ne $caps -and -not [bool]$caps.CanManageUsers) {
        $msg = 'The connected operator does not appear to have a directory role that can update users (User Administrator or equivalent). Restore is blocked until an authorised operator connects.'
        $script:RestoreStatusText.Text = $msg
        $script:Sync.Status = 'Permission restore is blocked by operator role readiness.'
        Write-OnboardLog 'WARN' 'Restore' $msg
        Update-UiChrome
        return
    }
    $required = [System.Collections.Generic.List[string]]::new()
    foreach ($s in @(Get-OnboardRequiredScopes -Config $config -Profile $profile)) {
        if (-not [string]::IsNullOrWhiteSpace([string]$s)) { $required.Add([string]$s) }
    }
    $needsGroupScope = (@($snapshot.Groups | Where-Object { $null -ne $_ -and -not [bool]$_.Dynamic -and -not [bool]$_.Synced -and -not [bool]$_.RoleAssignable }).Count -gt 0)
    if ($needsGroupScope -and -not $required.Contains('GroupMember.ReadWrite.All')) { $required.Add('GroupMember.ReadWrite.All') }
    $granted = @($script:Sync.GraphScopes)
    $missing = @($required | Where-Object { $granted -notcontains $_ })
    if ($missing.Count -gt 0) {
        $msg = 'The Microsoft Graph session is missing required scope(s): {0}. Disconnect and Connect again. If GroupMember.ReadWrite.All is listed, the configuration has no groups yet: add the groups to restore under "groups" in onboarding.config.json, reload the configuration, then reconnect.' -f ($missing -join ', ')
        $script:RestoreStatusText.Text = $msg
        $script:Sync.Status = ('Permission restore is blocked: missing Graph scope(s) {0}.' -f ($missing -join ', '))
        Write-OnboardLog 'WARN' 'Restore' $msg
        Update-UiChrome
        return
    }
    $dryRun = ($script:RestoreDryRunCheck.IsChecked -eq $true)
    $requireTyped = ((-not $dryRun) -and [bool]$config.safety.requireTypedConfirmation)
    $snapshotText = ''
    try { $snapshotText = Get-OnboardRestoreSnapshotText -Snapshot $snapshot } catch { $snapshotText = '' }
    $planLines = [System.Collections.Generic.List[string]]::new()
    if ($dryRun) { $planLines.Add('Permission restore DRY RUN (no changes will be written)') } else { $planLines.Add('Permission restore LIVE (writes to the connected tenant)') }
    $planLines.Add(('Target user      : {0}' -f $targetUpn))
    $snapUpn = ''
    try { $snapUpn = [string]$snapshot.User.UserPrincipalName } catch { $snapUpn = '' }
    if ($snapUpn -and ($snapUpn -ine $targetUpn)) { $planLines.Add(('Source user      : {0}  |  NOTE: different from the target UPN; the imported permissions are applied to the target user above.' -f $snapUpn)) }
    if (-not [string]::IsNullOrWhiteSpace([string]$script:RestoreSnapshotPath)) { $planLines.Add(('Source JSON file : {0}' -f [string]$script:RestoreSnapshotPath)) }
    $planLines.Add('')
    $planLines.Add($snapshotText)
    $planLines.Add('')
    $planLines.Add('The live tenant is read again when the restore runs: the final action list can differ if access already matches, a group is dynamic/synced/role-assignable, or a license has no seat available.')
    $planText = ($planLines -join [Environment]::NewLine)
    $answer = Show-OnboardRestoreConfirmDialog -PlanText $planText -TargetUpn $targetUpn -DryRun:$dryRun -RequireTypedUpn:$requireTyped
    if (-not $answer.Confirmed) {
        $script:Sync.Status = 'Permission restore cancelled.'
        $script:RestoreStatusText.Text = 'Restore cancelled. No changes were made.'
        Write-OnboardLog 'INFO' 'Restore' ('Operator cancelled the {0} permission restore for {1}.' -f $(if ($dryRun) { 'dry run' } else { 'live' }), $targetUpn)
        Update-UiChrome
        return
    }
    $confirmation = ''
    if (-not $dryRun -and $requireTyped) { $confirmation = [string]$answer.Typed }
    $request = @{
        TargetUpn    = $targetUpn
        DryRun       = [bool]$dryRun
        SnapshotJson = [string]$script:RestoreSnapshotJson
        SnapshotPath = [string]$script:RestoreSnapshotPath
        Confirmation = $confirmation
    }
    Write-OnboardLog 'ACTION' 'Restore' ('Operator confirmed {0} permission restore for {1}.' -f $(if ($dryRun) { 'a DRY RUN' } else { 'LIVE' }), $targetUpn)
    $started = Invoke-UiOperation -Operation 'RestoreRun' -Script 'param($SyncArg, $RequestArg) Invoke-OnboardUserRestore -Sync $SyncArg -Request $RequestArg' -Arguments @($script:Sync, $request)
    if (-not $started) {
        $script:Sync.Status = 'The permission restore could not be started. Wait for the current operation to finish.'
        Update-UiChrome
    }
}

# ---------------------------------------------------------------------------------------------------
# Event wiring
# ---------------------------------------------------------------------------------------------------

# ---- Restore tab ------------------------------------------------------------------------------------
$script:RestoreTargetUpnInput.Add_TextChanged({
        if ($script:SuppressEvents) { return }
        Update-UiChrome
    })
$restoreModeChanged = {
    if ($script:SuppressEvents) { return }
    Update-UiChrome
}
$script:RestoreDryRunCheck.Add_Checked($restoreModeChanged)
$script:RestoreDryRunCheck.Add_Unchecked($restoreModeChanged)
$script:RestoreExportButton.Add_Click({ Start-OnboardRestoreExportUi })
$script:RestoreImportButton.Add_Click({ Import-OnboardRestoreSnapshotUi })
$script:RestoreClearButton.Add_Click({ Clear-OnboardRestoreUi })
$script:RestoreRunButton.Add_Click({ Start-OnboardRestoreRunUi })

# ---- Name fields ------------------------------------------------------------------------------------
$nameChangedHandler = {
    if ($script:SuppressEvents) { return }
    if (-not $script:DisplayNameManual) {
        $auto = Get-AutoDisplayName -FirstName ([string]$script:FirstNameInput.Text) -LastName ([string]$script:LastNameInput.Text)
        if (([string]$script:DisplayNameInput.Text) -ne $auto) {
            $script:SuppressEvents = $true
            try { $script:DisplayNameInput.Text = $auto } finally { $script:SuppressEvents = $false }
            $script:DisplayNameHint.Text = 'Auto-generated from the first and last name. Edit it if the directory name should differ.'
        }
    }
    Update-OnboardPlan
    Schedule-UsernameCheck
}
$script:FirstNameInput.Add_TextChanged($nameChangedHandler)
$script:LastNameInput.Add_TextChanged($nameChangedHandler)

$script:DisplayNameInput.Add_TextChanged({
        if ($script:SuppressEvents) { return }
        $auto = Get-AutoDisplayName -FirstName ([string]$script:FirstNameInput.Text) -LastName ([string]$script:LastNameInput.Text)
        $current = ([string]$script:DisplayNameInput.Text).Trim()
        if ([string]::IsNullOrWhiteSpace($current)) {
            $script:DisplayNameManual = $false
            $script:SuppressEvents = $true
            try { $script:DisplayNameInput.Text = $auto } finally { $script:SuppressEvents = $false }
            $script:DisplayNameHint.Text = 'Auto-generated from the first and last name. Edit it if the directory name should differ.'
        } elseif ($current -eq $auto) {
            $script:DisplayNameManual = $false
            $script:DisplayNameHint.Text = 'Auto-generated from the first and last name. Edit it if the directory name should differ.'
        } else {
            $script:DisplayNameManual = $true
            $script:DisplayNameHint.Text = 'Custom display name. Clear the field to return to the automatic "First Last" value.'
        }
        Update-OnboardPlan
    })

# ---- Username format and domain ---------------------------------------------------------------------
$formatDomainChanged = {
    if ($script:SuppressEvents) { return }
    Update-OnboardPlan
    Schedule-UsernameCheck
}
$script:FormatCombo.Add_SelectionChanged($formatDomainChanged)
$script:DomainCombo.Add_SelectionChanged($formatDomainChanged)

# ---- Department, location, usage location and job title --------------------------------------------
$script:DepartmentCombo.Add_SelectionChanged({
        if ($script:SuppressEvents) { return }
        $deptId = Get-SelectedValueText $script:DepartmentCombo
        $dept = Get-OnboardConfigDepartment -Config $script:Config -Id $deptId
        Set-DepartmentDefaultsUi -Department $dept -ApplyLocationDefault
        Update-OnboardPlan
    })

$script:LocationCombo.Add_SelectionChanged({
        if ($script:SuppressEvents) { return }
        Update-UsageFromLocationSelection
        Update-OnboardPlan
    })

$script:UsageLocationCombo.Add_SelectionChanged({
        if ($script:SuppressEvents) { return }
        Update-OnboardPlan
    })

# An editable ComboBox has no TextChanged event of its own: listen to the routed TextBoxBase.TextChanged
# event that bubbles up from the text box inside the ComboBox template (typing and dropdown selection).
$script:JobTitleCombo.AddHandler(
    [System.Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent,
    [System.Windows.Controls.TextChangedEventHandler]{
        param($sender, $e)
        if ($script:SuppressEvents) { return }
        Update-OnboardPlan
    })

# ---- Account and password controls ------------------------------------------------------------------
$dryRunChanged = {
    if ($script:SuppressEvents) { return }
    $checked = ($script:DryRunCheck.IsChecked -eq $true)
    $script:Sync.DryRun = $checked
    $script:Sync.Status = if ($checked) { 'Dry run enabled - no changes will be made to the tenant.' } else { 'Live mode selected - creating a user will require confirmation.' }
    Update-OnboardPlan
}
$script:DryRunCheck.Add_Checked($dryRunChanged)
$script:DryRunCheck.Add_Unchecked($dryRunChanged)

$accessChanged = {
    if ($script:SuppressEvents) { return }
    Update-OnboardPlan
}
$script:ForceChangeCheck.Add_Checked($accessChanged)
$script:ForceChangeCheck.Add_Unchecked($accessChanged)
$script:AccountEnabledCheck.Add_Checked($accessChanged)
$script:AccountEnabledCheck.Add_Unchecked($accessChanged)

$script:CustomPasswordCheck.Add_Checked({
        if ($script:SuppressEvents) { return }
        $script:CustomPasswordPanel.Visibility = [System.Windows.Visibility]::Visible
        Update-OnboardPlan
        try { $null = $script:CustomPasswordBox.Focus() } catch { }
    })
$script:CustomPasswordCheck.Add_Unchecked({
        if ($script:SuppressEvents) { return }
        $script:CustomPasswordPanel.Visibility = [System.Windows.Visibility]::Collapsed
        Update-OnboardPlan
    })
$script:CustomPasswordBox.Add_PasswordChanged({
        if ($script:SuppressEvents) { return }
        Update-OnboardPlan
    })
$script:ConfirmPasswordBox.Add_PasswordChanged({
        if ($script:SuppressEvents) { return }
        Update-OnboardPlan
    })

$script:RegeneratePasswordButton.Add_Click({
        if ($script:Sync.Busy) { return }
        $script:GeneratedPasswordBox.Text = New-OnboardUiPassword
        Write-OnboardLog 'INFO' 'Secret' 'Generated a new temporary password (value not logged).'
        $script:Sync.Status = 'A new temporary password was generated.'
        Update-OnboardPlan
    })

# ---- Password style and separator --------------------------------------------------------------
$passwordStyleChanged = {
    if ($script:SuppressEvents) { return }
    Update-PasswordStyleHint
    if ($script:CustomPasswordCheck.IsChecked -ne $true) {
        $script:GeneratedPasswordBox.Text = New-OnboardUiPassword
        try {
            $styleLabel = [string]$script:PasswordStyleCombo.Text
            $sepLabel = [string]$script:PasswordSeparatorCombo.Text
            Write-OnboardLog 'INFO' 'Secret' ('Password style changed to {0} / {1}; generated a new temporary password (value not logged).' -f $styleLabel, $sepLabel)
        } catch { }
    }
    Update-OnboardPlan
}
$script:PasswordStyleCombo.Add_SelectionChanged($passwordStyleChanged)
$script:PasswordSeparatorCombo.Add_SelectionChanged($passwordStyleChanged)

# ---- Contractor mode ----------------------------------------------------------------------------
$contractorChanged = {
    if ($script:SuppressEvents) { return }
    $checked = ($script:ContractorCheck.IsChecked -eq $true)
    Apply-ContractorSelectionUi -Checked $checked
    if ($checked) { Write-OnboardLog 'ACTION' 'Contractor' 'Contractor mode enabled: excluded groups removed and contractor groups added.' }
    else { Write-OnboardLog 'ACTION' 'Contractor' 'Contractor mode disabled: contractor groups removed and excluded groups restored.' }
    Update-OnboardPlan
}
$script:ContractorCheck.Add_Checked($contractorChanged)
$script:ContractorCheck.Add_Unchecked($contractorChanged)

# ---- Company logo, log folder, activity log and external links ---------------------------------
$script:ChooseLogoButton.Add_Click({
        if ($script:Sync.Busy) { return }
        $null = Select-OnboardLogoFile
    })
$script:ClearLogoButton.Add_Click({
        if ($script:Sync.Busy) { return }
        Clear-OnboardLogoUi
    })
$script:ChangeLogFolderButton.Add_Click({
        if ($script:Sync.Busy -or $null -ne $script:PendingOp -or $null -ne $script:SearchOp) { return }
        $null = Select-OnboardLogFolder
    })
$script:ActivityLogToggleButton.Add_Click({
        $script:ActivityLogExpanded = (-not $script:ActivityLogExpanded)
        Update-ActivityLogLayout
    })
$script:GitHubLinkButton.Add_Click({
        if (-not (Open-OnboardExternalLink -Url $script:ProjectUrl -Label 'GitHub repository')) {
            $script:Sync.Status = 'Could not open the GitHub repository link in the default browser.'
            Update-UiChrome
        }
    })
$script:PortfolioLinkButton.Add_Click({
        if (-not (Open-OnboardExternalLink -Url 'https://chrismunnps.github.io/' -Label 'Portfolio')) {
            $script:Sync.Status = 'Could not open the portfolio link in the default browser.'
            Update-UiChrome
        }
    })
$script:LinkedInLinkButton.Add_Click({
        if (-not (Open-OnboardExternalLink -Url 'https://www.linkedin.com/in/chrismunn/' -Label 'LinkedIn')) {
            $script:Sync.Status = 'Could not open the LinkedIn link in the default browser.'
            Update-UiChrome
        }
    })
$script:HeaderGitHubButton.Add_Click({
        if (-not (Open-OnboardExternalLink -Url $script:ProjectUrl -Label 'GitHub repository')) {
            $script:Sync.Status = 'Could not open the GitHub repository link in the default browser.'
            Update-UiChrome
        }
    })

# ---- Temporary Access Pass, lifecycle, copy access, CSV bulk and plan hand-off ----------------------
$tapChangedHandler = {
    if ($script:SuppressEvents) { return }
    Update-OnboardPlan
}
$script:UseTemporaryAccessPassCheck.Add_Checked($tapChangedHandler)
$script:UseTemporaryAccessPassCheck.Add_Unchecked($tapChangedHandler)
$script:TapOneTimeCheck.Add_Checked($tapChangedHandler)
$script:TapOneTimeCheck.Add_Unchecked($tapChangedHandler)
$script:ShowInAddressListCheck.Add_Checked($tapChangedHandler)
$script:ShowInAddressListCheck.Add_Unchecked($tapChangedHandler)

$personFieldChanged = {
    if ($script:SuppressEvents) { return }
    Update-OnboardPlan
}
foreach ($tb in @($script:TapLifetimeInput, $script:EmployeeIdInput, $script:EmployeeTypeInput, $script:EmployeeHireDateInput, $script:EmployeeLeaveDateInput, $script:MobilePhoneInput, $script:OtherMailsInput, $script:CopyAccessFromInput, $script:TicketReferenceInput)) {
    $tb.Add_TextChanged($personFieldChanged)
}

$script:ExportPlanButton.Add_Click({ Export-OnboardPlanUi })
$script:ResumeFailedButton.Add_Click({ Start-OnboardResumeUi })
$script:RunCsvButton.Add_Click({ Start-OnboardCsvBatchUi })
$script:ImportCsvButton.Add_Click({
        if ($script:Sync.Busy -or $null -ne $script:PendingOp -or $null -ne $script:SearchOp) { return }
        $dlg = New-Object Microsoft.Win32.OpenFileDialog
        $dlg.Title = 'Import onboarding CSV'
        $dlg.Filter = 'CSV files (*.csv)|*.csv|All files (*.*)|*.*'
        $dlg.CheckFileExists = $true
        $ok = $dlg.ShowDialog($script:Window)
        if ($ok -ne $true) { return }
        try {
            $rows = @(Import-Csv -LiteralPath $dlg.FileName -ErrorAction Stop)
            if ($rows.Count -eq 0) { throw 'The CSV file contains no data rows.' }
            $columns = @($rows[0].PSObject.Properties.Name)
            if (($columns -notcontains 'FirstName') -or ($columns -notcontains 'LastName')) { throw 'The CSV file must contain FirstName and LastName columns (see onboarding-template.csv).' }
            $script:CsvRows = @($rows)
            $script:CsvPath = [string]$dlg.FileName
            $script:CsvStatusText.Text = ('CSV: {0} row(s) loaded from {1} (Dry run: {2}). Select Run CSV to preview or create.' -f $rows.Count, [System.IO.Path]::GetFileName([string]$dlg.FileName), $(if ($script:DryRunCheck.IsChecked -eq $true) { 'yes' } else { 'no - live creation' }))
            $script:Sync.Status = ('Imported {0} CSV row(s). Select Run CSV to process them sequentially.' -f $rows.Count)
            Write-OnboardLog 'OK' 'CsvBatch' ('CSV file imported: {0} row(s).' -f $rows.Count)
        } catch {
            $script:CsvRows = @()
            $script:CsvPath = ''
            $script:CsvStatusText.Text = 'Bulk CSV: import failed.'
            $msg = Get-OnboardErrorText $_
            $script:Sync.Status = ('CSV import failed: {0}' -f $msg)
            Write-OnboardLog 'ERROR' 'CsvBatch' $script:Sync.Status
            [System.Windows.MessageBox]::Show($script:Window, $msg, 'CSV import failed', 'OK', 'Warning') | Out-Null
        }
        Update-UiChrome
    })

$script:CopyPasswordButton.Add_Click({
        if ($script:Sync.Busy) { return }
        $plainPassword = Get-ActivePassword
        if ([string]::IsNullOrEmpty($plainPassword)) {
            $script:Sync.Status = 'There is no password to copy.'
            Update-UiChrome
            return
        }
        $copied = $false
        for ($attempt = 1; $attempt -le 4; $attempt++) {
            try {
                [System.Windows.Clipboard]::SetText($plainPassword)
                $copied = $true
                break
            } catch {
                if ($attempt -lt 4) { Start-Sleep -Milliseconds 60 }
            }
        }
        if ($copied) {
            $script:ClipboardClearValue = $plainPassword
            try {
                $script:ClipboardClearTimer.Stop()
                $script:ClipboardClearTimer.Start()
            } catch { }
            Write-OnboardLog 'INFO' 'Secret' 'Temporary password copied to the clipboard. The clipboard will be cleared after 60 seconds if it still contains the password.'
            $script:Sync.Status = 'Temporary password copied. The clipboard will be cleared automatically after 60 seconds.'
        } else {
            Write-OnboardLog 'WARN' 'Secret' 'The clipboard is busy; the temporary password was not copied. Try Copy again.'
            $script:Sync.Status = 'The clipboard is busy. Try Copy again.'
        }
        Update-UiChrome
    })

# ---- Manager search and selection -------------------------------------------------------------------
$script:ManagerInput.Add_TextChanged({
        if ($script:SuppressEvents) { return }
        if ($null -ne $script:SelectedManager) {
            $selectedText = '{0} <{1}>' -f [string]$script:SelectedManager.DisplayName, [string]$script:SelectedManager.UserPrincipalName
            if (([string]$script:ManagerInput.Text).Trim() -ne $selectedText) {
                $script:SelectedManager = $null
                $script:ManagerSelectedBorder.Visibility = [System.Windows.Visibility]::Collapsed
                Update-OnboardPlan
            }
        }
        if ($null -ne $script:SelectedManager) { return }
        $q = ([string]$script:ManagerInput.Text).Trim()
        if ($q.Length -ge 2) {
            Schedule-ManagerSearch
        } else {
            try { $script:ManagerDebounceTimer.Stop() } catch { }
            $script:QueuedManagerQuery = $null
            $script:ManagerSuggestionBorder.Visibility = [System.Windows.Visibility]::Collapsed
            $script:ManagerSuggestionList.ItemsSource = $null
            Set-ManagerSearchStatus -Text $(if ($q.Length -eq 1) { 'Type at least 2 characters to search for a manager.' } else { '' }) -Color $script:BrushMuted
        }
    })

$script:ManagerSearchButton.Add_Click({
        if ($script:Sync.Busy) { return }
        try { $script:ManagerDebounceTimer.Stop() } catch { }
        $q = ([string]$script:ManagerInput.Text).Trim()
        if ($null -ne $script:SelectedManager) {
            $selectedText = '{0} <{1}>' -f [string]$script:SelectedManager.DisplayName, [string]$script:SelectedManager.UserPrincipalName
            if ($q -eq $selectedText) { return }
            $script:SelectedManager = $null
            $script:ManagerSelectedBorder.Visibility = [System.Windows.Visibility]::Collapsed
            Update-OnboardPlan
        }
        if ($q.Length -lt 2) {
            Set-ManagerSearchStatus -Text 'Type at least 2 characters to search for a manager.' -Color $script:BrushWarn
            return
        }
        Start-ManagerSearch -Query $q
    })

$script:ManagerInput.Add_KeyDown({
        param($sender, $e)
        if ($e.Key -eq [System.Windows.Input.Key]::Return) {
            $e.Handled = $true
            if ($script:ManagerSearchButton.IsEnabled) { $script:ManagerSearchButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }
        }
    })

$script:ManagerSuggestionList.Add_SelectionChanged({
        param($sender, $e)
        if ($script:SuppressEvents) { return }
        $item = $script:ManagerSuggestionList.SelectedItem
        if ($null -eq $item) { return }
        $script:SelectedManager = [pscustomobject]@{
            Id                = [string]$item.Id
            DisplayName       = [string]$item.DisplayName
            UserPrincipalName = [string]$item.UserPrincipalName
            AccountEnabled    = [bool]$item.AccountEnabled
            UserType          = [string]$item.UserType
        }
        $selectedText = '{0} <{1}>' -f [string]$script:SelectedManager.DisplayName, [string]$script:SelectedManager.UserPrincipalName
        $script:SuppressEvents = $true
        try {
            $script:ManagerInput.Text = $selectedText
            $script:ManagerSuggestionBorder.Visibility = [System.Windows.Visibility]::Collapsed
            $script:ManagerSuggestionList.ItemsSource = $null
            Set-ManagerSearchStatus -Text ''
            $script:ManagerSelectedText.Text = 'Selected manager: {0}' -f $selectedText
            $disabledNote = ''
            if (-not [bool]$script:SelectedManager.AccountEnabled) { $disabledNote = '  |  WARNING: this account is disabled' }
            if ([string]$script:SelectedManager.UserType -ieq 'Guest') { $disabledNote += '  |  WARNING: this is a guest account' }
            if ($disabledNote) { $script:ManagerSelectedText.Text += $disabledNote }
            $script:ManagerSelectedBorder.Visibility = [System.Windows.Visibility]::Visible
        } finally {
            $script:SuppressEvents = $false
        }
        $script:Sync.Status = 'Manager selected.'
        Update-OnboardPlan
    })

$script:ManagerClearButton.Add_Click({
        if ($script:Sync.Busy) { return }
        $script:SuppressEvents = $true
        try {
            $script:SelectedManager = $null
            $script:ManagerInput.Text = ''
            $script:ManagerSelectedBorder.Visibility = [System.Windows.Visibility]::Collapsed
            $script:ManagerSuggestionBorder.Visibility = [System.Windows.Visibility]::Collapsed
            $script:ManagerSuggestionList.ItemsSource = $null
            Set-ManagerSearchStatus -Text ''
        } finally {
            $script:SuppressEvents = $false
        }
        try { $script:ManagerDebounceTimer.Stop() } catch { }
        $script:QueuedManagerQuery = $null
        $script:Sync.Status = 'Manager cleared.'
        Update-OnboardPlan
        try { $null = $script:ManagerInput.Focus() } catch { }
    })

# ---- Connection and configuration buttons -----------------------------------------------------------
$script:GraphConnectButton.Add_Click({
        if ($script:Sync.Busy -or $null -ne $script:PendingOp -or $null -ne $script:SearchOp) { return }
        if ($script:Sync.GraphConnected) {
            $started = Invoke-UiOperation -Operation 'DisconnectGraph' -Script 'param($SyncArg) Disconnect-OnboardGraph -Sync $SyncArg' -Arguments @($script:Sync)
            return
        }
        if ($null -eq $script:Config) {
            [System.Windows.MessageBox]::Show($script:Window, 'A valid configuration is required before connecting to Microsoft Graph. Fix onboarding.config.json and select Reload config.', 'Configuration required', 'OK', 'Warning') | Out-Null
            return
        }
        try { $script:UsernameDebounceTimer.Stop() } catch { }
        try { $script:ManagerDebounceTimer.Stop() } catch { }
        $script:QueuedUsernameCheck = $false
        $script:QueuedManagerQuery = $null
        $script:UsernameCheck = $null
        $script:ManagerSuggestionBorder.Visibility = [System.Windows.Visibility]::Collapsed
        $script:ManagerSuggestionList.ItemsSource = $null
        Set-ManagerSearchStatus -Text ''
        $tenant = ([string]$script:TenantInput.Text).Trim()
        Write-OnboardLog 'ACTION' 'Connect' 'Operator selected Connect.'
        $started = Invoke-UiOperation -Operation 'ConnectGraph' -Script 'param($SyncArg, $TenantId) Connect-OnboardGraph -Sync $SyncArg -TenantId $TenantId' -Arguments @($script:Sync, $tenant)
    })

$script:ReloadConfigButton.Add_Click({
        if ($script:Sync.Busy -or $null -ne $script:PendingOp -or $null -ne $script:SearchOp) { return }
        Reload-OnboardConfiguration
    })

# ---- Plan, create and next-user buttons -------------------------------------------------------------
$script:RefreshPlanButton.Add_Click({
        if ($script:Sync.Busy) { return }
        Update-OnboardPlan
        $script:Sync.Status = 'Plan refreshed.'
        Update-UiChrome
    })

$script:ReviewPlanButton.Add_Click({
        Update-OnboardPlan
        $plan = $script:Plan
        if ($null -eq $plan) { return }
        $header = if ($plan.DryRun) { 'Execution plan - DRY RUN (no changes will be made)' } else { 'Execution plan - LIVE (confirmation is required to create)' }
        $sub = if ($plan.Ready) { 'The plan is ready. Close this review to continue or cancel.' } else { 'Blocking issues remain. Resolve them before creating or running the plan.' }
        Show-OnboardTextDialog -Title 'Review onboarding plan' -Header $header -SubHeader $sub -Text ([string]$script:PlanPreviewBox.Text) -DialogWidth 800 -DialogHeight 680
    })

$script:CreateUserButton.Add_Click({
        if ($script:Sync.Busy -or $null -ne $script:PendingOp -or $null -ne $script:SearchOp) { return }
        Start-OnboardCreateUi
    })

$script:NextUserButton.Add_Click({
        if ($script:Sync.Busy -or $null -ne $script:PendingOp -or $null -ne $script:SearchOp) { return }
        Reset-OnboardForNextUser
    })

$script:OpenLogFolderButton.Add_Click({
        try {
            $dir = [string]$script:Sync.LogDirectory
            if (Test-Path -LiteralPath $dir) {
                Start-Process -FilePath $dir | Out-Null
            } else {
                [System.Windows.MessageBox]::Show($script:Window, ('The log folder does not exist: {0}' -f $dir), 'Open log folder', 'OK', 'Warning') | Out-Null
            }
        } catch {
            [System.Windows.MessageBox]::Show($script:Window, ('Could not open the log folder: {0}' -f (Get-OnboardErrorText $_)), 'Open log folder', 'OK', 'Warning') | Out-Null
        }
    })

# ---- Window events ----------------------------------------------------------------------------------
$script:Window.Add_Closing({
        param($sender, $e)
        if ($script:Sync -and ($script:Sync.Busy -or $null -ne $script:PendingOp)) {
            $e.Cancel = $true
            [System.Windows.MessageBox]::Show($script:Window, 'An operation is still running. Wait for it to finish before closing the tool.', 'Please wait', 'OK', 'Information') | Out-Null
        } else {
            if ($script:UsernameDebounceTimer) { try { $script:UsernameDebounceTimer.Stop() } catch { } }
            if ($script:ManagerDebounceTimer) { try { $script:ManagerDebounceTimer.Stop() } catch { } }
        }
    })

$script:Window.Add_Loaded({
        try {
            $notice = $script:PendingStartupNotice
            if ($null -ne $notice) {
                $script:PendingStartupNotice = $null
                Show-OnboardTextDialog -Title ([string]$notice.Title) -Header ([string]$notice.Header) -SubHeader ([string]$notice.SubHeader) -Text ([string]$notice.Text) -DialogWidth 800 -DialogHeight 620
            }
            if ($script:FirstNameInput.IsEnabled) { $null = $script:FirstNameInput.Focus() }
        } catch { }
    })

# ---- Timers -----------------------------------------------------------------------------------------
$script:Timer = New-Object System.Windows.Threading.DispatcherTimer
$script:Timer.Interval = [TimeSpan]::FromMilliseconds(120)
$script:Timer.Add_Tick({ Invoke-UiTick })

$script:UsernameDebounceTimer = New-Object System.Windows.Threading.DispatcherTimer
$script:UsernameDebounceTimer.Interval = [TimeSpan]::FromMilliseconds(350)
$script:UsernameDebounceTimer.Add_Tick({
        try { $script:UsernameDebounceTimer.Stop() } catch { }
        if ($script:Sync.Busy -or $null -ne $script:PendingOp -or $null -ne $script:SearchOp) {
            $script:QueuedUsernameCheck = $true
        } else {
            Start-UsernameCheck
        }
    })

$script:ManagerDebounceTimer = New-Object System.Windows.Threading.DispatcherTimer
$script:ManagerDebounceTimer.Interval = [TimeSpan]::FromMilliseconds(350)
$script:ManagerDebounceTimer.Add_Tick({
        try { $script:ManagerDebounceTimer.Stop() } catch { }
        if ($null -ne $script:SelectedManager) { return }
        if ($script:Sync.Busy -or $null -ne $script:PendingOp -or $null -ne $script:SearchOp) {
            $q = ([string]$script:ManagerInput.Text).Trim()
            if ($q.Length -ge 2) { $script:QueuedManagerQuery = $q } else { $script:QueuedManagerQuery = $null }
        } else {
            Start-ManagerSearch -Query ([string]$script:ManagerInput.Text).Trim()
        }
    })

$script:ClipboardClearTimer = New-Object System.Windows.Threading.DispatcherTimer
$script:ClipboardClearTimer.Interval = [TimeSpan]::FromSeconds(60)
$script:ClipboardClearTimer.Add_Tick({
        try { $script:ClipboardClearTimer.Stop() } catch { }
        $null = Clear-OnboardClipboard
        Update-UiChrome
    })

# ---------------------------------------------------------------------------------------------------
# Startup
# ---------------------------------------------------------------------------------------------------

Write-OnboardLog 'INFO' 'Session' ('Microsoft 365 User Onboarding Tool v{0} started.' -f $script:ToolVersion)
Write-OnboardLog 'INFO' 'Session' ('Session log file: {0}' -f $logFile)
if ($script:GraphModuleAvailable) {
    Write-OnboardLog 'INFO' 'Modules' ('Microsoft.Graph.Authentication found (version {0}).' -f $graphVersionText)
} else {
    Write-OnboardLog 'ERROR' 'Modules' 'Microsoft.Graph.Authentication is NOT installed. Run: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser'
}
Write-OnboardLog 'INFO' 'Session' 'Step 1: Connect to Microsoft Graph. Step 2: enter the new starter name and select department and location. Step 3: review the plan and confirm. Dry run is enabled by default.'

# Generate the first temporary password using the configured style (never logged).
$a0 = $initialConfigResult
$initialPasswordConfig = $null
if ($null -ne $a0 -and $a0.Ok -and $null -ne $a0.Config) { $initialPasswordConfig = $a0.Config }
$script:GeneratedPasswordBox.Text = New-OnboardConfiguredPassword -Config $initialPasswordConfig
$script:ActivityLogExpanded = $false
Update-ActivityLogLayout

if ($null -ne $a0 -and $a0.Ok) {
    $null = Apply-OnboardConfig -Result $a0
    Save-OnboardSettings -ConfigPathValue ([string]$a0.Path) -LogDirectoryValue ([string]$script:Sync.LogDirectory)
    Write-OnboardLog 'OK' 'Config' ('Configuration loaded: {0}' -f [string]$a0.Path)
    Write-OnboardLog 'INFO' 'Config' ('Organization "{0}", default domain {1}; {2} department(s), {3} location(s), {4} license(s), {5} group(s).' -f [string]$a0.Config.organization.displayName, [string]$a0.Config.organization.defaultDomain, @($a0.Config.departments).Count, @($a0.Config.locations).Count, @($a0.Config.licenses).Count, @($a0.Config.groups).Count)
    Write-OnboardLog 'INFO' 'Config' ('Required Graph delegated scopes: {0}' -f (@(Get-OnboardRequiredScopes -Config $a0.Config) -join ', '))
    foreach ($w in @($a0.Warnings)) { Write-OnboardLog 'WARN' 'Config' ([string]$w) }
    if (@($a0.Warnings).Count -gt 0) {
        $script:PendingStartupNotice = @{
            Title = 'Configuration loaded with warnings'
            Header = 'Configuration loaded with warnings'
            SubHeader = ('File: {0}' -f [string]$a0.Path)
            Text = (Get-OnboardConfigSummaryText -Result $a0)
        }
    }
} else {
    $script:Config = $null
    $script:ConfigResult = $a0
    $script:Sync.Config = $null
    $script:Sync.ConfigOk = $false
    if ($null -ne $a0) {
        Write-OnboardLog 'ERROR' 'Config' ('Configuration could not be loaded: {0}' -f [string]$a0.Path)
        foreach ($e in @($a0.Errors)) { Write-OnboardLog 'ERROR' 'Config' ([string]$e) }
        foreach ($w in @($a0.Warnings)) { Write-OnboardLog 'WARN' 'Config' ([string]$w) }
        $script:DryRunCheck.IsChecked = $true
        $script:ForceChangeCheck.IsChecked = $true
        $script:AccountEnabledCheck.IsChecked = $true
        $script:Sync.DryRun = $true
        Update-ConfigViews
        Update-OnboardPlan
        $script:PendingStartupNotice = @{
            Title = 'Configuration is invalid'
            Header = 'Configuration is invalid'
            SubHeader = ('File: {0}' -f [string]$a0.Path)
            Text = (Get-OnboardConfigSummaryText -Result $a0)
        }
    } else {
        Update-ConfigViews
        Update-OnboardPlan
    }
}

$script:Sync.Status = 'Ready. Connect to Microsoft Graph to begin.'
Update-PermissionViews
Update-OnboardPlan

# ---- Fit the opening window to the available screen area (content also scrolls if the screen is shorter) ----
try {
    $workArea = [System.Windows.SystemParameters]::WorkArea
    $targetWidth = [Math]::Min(1520, [Math]::Max(900, ($workArea.Width - 24)))
    $targetHeight = [Math]::Min(1280, [Math]::Max(480, ($workArea.Height - 24)))
    $script:Window.Width = $targetWidth
    $script:Window.Height = $targetHeight
    $script:Window.MinWidth = [Math]::Min(1200, $targetWidth)
    $script:Window.MinHeight = [Math]::Min(640, $targetHeight)
} catch { }

# ---- Show the window (blocking) ---------------------------------------------------------------------
try {
    $script:Timer.Start()
    Write-OnboardLog 'INFO' 'Session' 'Ready. Dry run is enabled by default; live creation requires explicit confirmation.'
    $null = $script:Window.ShowDialog()
} finally {
    if ($script:Timer) { try { $script:Timer.Stop() } catch { } }
    if ($script:UsernameDebounceTimer) { try { $script:UsernameDebounceTimer.Stop() } catch { } }
    if ($script:ManagerDebounceTimer) { try { $script:ManagerDebounceTimer.Stop() } catch { } }
    if ($script:ClipboardClearTimer) { try { $script:ClipboardClearTimer.Stop() } catch { } }
    if ($script:SearchOp) {
        try { $script:SearchOp.PowerShell.Stop() } catch { }
        try { $script:SearchOp.PowerShell.Dispose() } catch { }
        $script:SearchOp = $null
    }
    if ($script:PendingOp) {
        try { $script:PendingOp.PowerShell.Stop() } catch { }
        try { $script:PendingOp.PowerShell.Dispose() } catch { }
        $script:PendingOp = $null
    }
    # Clear secrets from memory-backed controls and the clipboard on exit.
    try { $null = Clear-OnboardClipboard -Quiet } catch { }
    try {
        $script:GeneratedPasswordBox.Text = ''
        $script:CustomPasswordBox.Password = ''
        $script:ConfirmPasswordBox.Password = ''
    } catch { }
    if ($script:WorkerRunspace) {
        try { $script:WorkerRunspace.Close() } catch { }
        try { $script:WorkerRunspace.Dispose() } catch { }
        $script:WorkerRunspace = $null
    }
    try {
        $closeLine = '{0} [{1}] [Session] Window closed; tool exited. Created this session: {2}. Secrets cleared.' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss.fff'), 'INFO'.PadRight(6), [int]$script:Sync.CreatedCount
        $closingLog = ''
        try { if ($null -ne $script:Sync) { $closingLog = [string]$script:Sync.LogFile } } catch { $closingLog = '' }
        if ([string]::IsNullOrWhiteSpace($closingLog)) { $closingLog = [string]$script:LogFile }
        if ([string]::IsNullOrWhiteSpace($closingLog)) { $closingLog = $logFile }
        Add-Content -LiteralPath $closingLog -Value $closeLine -Encoding UTF8 -ErrorAction Stop
    } catch { }
    Write-Host ('Session log: {0}' -f ([string]$script:LogFile))
}

