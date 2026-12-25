#Requires -Version 5.1
<#
.SYNOPSIS
    WPF tool for onboarding a new Microsoft 365 user from a config-driven template.

.DESCRIPTION
    Provides a guided, auditable new-user onboarding workflow for helpdesk and IT operations:

      * Loads an admin-maintained JSON configuration (onboarding.config.json) that defines
        locations, usage locations, departments, job titles, username formats, license and
        group catalogs, defaults, requirements and safety settings.
      * Fills in as much of the new user as possible automatically: display name, username,
        UPN, mail nickname, usage location, office, company, address, preferred language,
        job title, default licenses and groups. The manager is selected from a live search.
      * Generates username candidates from the configured formats in priority order and
        checks them against Microsoft Entra ID (UPN and mail nickname) with collision handling.
      * Connects to Microsoft Graph with delegated scopes computed from the config
        (User.Read, User.ReadWrite.All, Directory.Read.All and, only when configured,
        LicenseAssignment.ReadWrite.All and GroupMember.ReadWrite.All).
      * Validates the complete plan (seats, groups, requirements, password policy, manager,
        domain, scopes) before anything is created. Dry run is enabled by default.
      * Creates the user in Entra ID only after explicit confirmation, assigns the manager,
        licenses and group memberships, verifies the result and writes an audit log plus a
        structured JSON run summary.
      * Generates a cryptographically secure temporary password that is never written to the
        log, JSON summary, settings or configuration. The clipboard is cleared automatically.

.PARAMETER ConfigPath
    Path to the onboarding configuration JSON. When omitted the last valid path saved in
    %APPDATA%\M365Onboarding\settings.json is used, falling back to onboarding.config.json
    next to this script.

.PARAMETER LogDirectory
    Folder for session logs and JSON run summaries. When omitted the last folder chosen in
    the window is used, falling back to .\Logs next to this script.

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
    Version : 1.0.0
    Requires: Windows PowerShell 5.1+ or PowerShell 7+ (Windows, STA thread)
    Modules : Microsoft.Graph.Authentication (2.x)

    Microsoft Graph delegated permissions (requested dynamically from the config):
        Core    : User.Read, User.ReadWrite.All, Directory.Read.All
        Licenses: LicenseAssignment.ReadWrite.All   (only when a license catalog is configured)
        Groups  : GroupMember.ReadWrite.All         (only when a group catalog is configured)

    The operator also needs suitable Entra ID directory role permissions (for example
    User Administrator, License Administrator and Groups Administrator, or equivalent
    custom role permissions). No credentials, tokens or passwords are persisted by this tool.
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
$script:ToolVersion = '1.0.0'
$script:ReleaseDate = '2026-12-25'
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
    <# Reads non-sensitive UI preferences (config path and log folder). Never stores secrets or tokens. #>
    [CmdletBinding()]
    param()
    $defaults = @{ ConfigPath = $null; LogDirectory = $null }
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
    } catch { }
    return $defaults
}

function Save-OnboardSettings {
    <# Persists the config path and log folder only. No credentials, tokens or passwords are ever written. #>
    [CmdletBinding()]
    param(
        [string]$ConfigPathValue,
        [string]$LogDirectoryValue
    )
    if (-not $script:SettingsFile) { return }
    try {
        if (-not (Test-Path -LiteralPath $script:SettingsDirectory)) {
            $null = New-Item -ItemType Directory -Path $script:SettingsDirectory -Force -ErrorAction Stop
        }
        $payload = [ordered]@{
            Version      = $script:ToolVersion
            ConfigPath   = if ([string]::IsNullOrWhiteSpace($ConfigPathValue)) { $null } else { $ConfigPathValue }
            LogDirectory = if ([string]::IsNullOrWhiteSpace($LogDirectoryValue)) { $null } else { $LogDirectoryValue }
            UpdatedUtc   = (Get-Date).ToUniversalTime().ToString('o')
        }
        $text = $payload | ConvertTo-Json -Depth 4
        [System.IO.File]::WriteAllText($script:SettingsFile, $text, [System.Text.UTF8Encoding]::new($false))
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
    foreach ($item in @(Get-OnboardJsonProperty $orgRaw 'allowedDomains' @())) {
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

    # ---- usageLocations ----------------------------------------------------------------------------
    $usageList = [System.Collections.Generic.List[object]]::new()
    $usageCodes = [System.Collections.Generic.List[string]]::new()
    $ulRaw = Get-OnboardJsonProperty $root 'usageLocations' @()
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
    $formatsRaw = Get-OnboardJsonProperty $uRaw 'formats' @()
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
    foreach ($r in @(Get-OnboardJsonProperty $uRaw 'reserved' @())) {
        $rv = (ConvertTo-OnboardText $r).ToLowerInvariant()
        if ([string]::IsNullOrWhiteSpace($rv)) { continue }
        if (-not ($reservedList -contains $rv)) { $reservedList.Add($rv) }
    }

    # ---- licenses catalog --------------------------------------------------------------------------
    $licenses = [System.Collections.Generic.List[object]]::new()
    $licenseKeys = [System.Collections.Generic.List[string]]::new()
    $skuPartOwners = @{}
    $licRaw = Get-OnboardJsonProperty $root 'licenses' @()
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
        foreach ($dp in @(Get-OnboardJsonProperty $l 'disabledPlans' @())) {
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
    $grpRaw = Get-OnboardJsonProperty $root 'groups' @()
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
    $locRaw = Get-OnboardJsonProperty $root 'locations' @()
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
    $deptRaw = Get-OnboardJsonProperty $root 'departments' @()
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
        foreach ($jt in @(Get-OnboardJsonProperty $d 'jobTitles' @())) {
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
        foreach ($lk in @(Get-OnboardJsonProperty $d 'licenseKeys' @())) {
            $lkv = ConvertTo-OnboardText $lk
            if ([string]::IsNullOrWhiteSpace($lkv)) { continue }
            if (-not ($licenseKeys -contains $lkv)) {
                $errors.Add(("departments entry '{0}' references unknown license key '{1}'." -f $did, $lkv))
                continue
            }
            if (-not ($deptLicenses -contains $lkv)) { $deptLicenses.Add($lkv) }
        }
        $deptGroups = [System.Collections.Generic.List[string]]::new()
        foreach ($gk in @(Get-OnboardJsonProperty $d 'groupKeys' @())) {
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
    if ($requirements.requireLicense -and $licenses.Count -eq 0) {
        $errors.Add('requirements.requireLicense is true but the licenses catalog is empty.')
    }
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
        }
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
        Write-Host ("  Catalogs     : {0} license(s), {1} group(s)" -f @($cfg.licenses).Count, @($cfg.groups).Count)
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

function Get-OnboardRequiredScopes {
    <# Returns the least-privilege delegated Graph scopes needed for the supplied configuration. #>
    [CmdletBinding()]
    param($Config)
    $scopes = [System.Collections.Generic.List[string]]::new()
    $scopes.Add('User.Read')
    $scopes.Add('User.ReadWrite.All')
    $scopes.Add('Directory.Read.All')
    if ($null -ne $Config) {
        if ($null -ne $Config.licenses -and @($Config.licenses).Count -gt 0) { $scopes.Add('LicenseAssignment.ReadWrite.All') }
        if ($null -ne $Config.groups -and @($Config.groups).Count -gt 0) { $scopes.Add('GroupMember.ReadWrite.All') }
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

    if ($null -eq $Config) {
        $errors.Add('Configuration is not loaded. Fix the configuration file and reload it.')
        return [pscustomobject]@{
            Ready = $false; Errors = @($errors); Warnings = @(); Steps = @()
            Identity = [pscustomobject]$identity; Department = $null; Location = $null; UsageLocation = $null; Manager = $null
            DepartmentName = ''; LocationName = ''; UsageLabel = ''; JobTitle = ''; Office = ''; Company = ''
            Address = ''; Language = ''; Licenses = @(); Groups = @()
            Password = @{ Custom = $false; GeneratedLength = 16; ForceChange = $true }
            AccountEnabled = $true; DryRun = $false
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
                $verifiedDomains = @($Sync.Tenant.Domains | ForEach-Object { ([string]$_.Name).ToLowerInvariant() })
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

    # ---- Licenses ----
    $selectedLicenses = @($Form['LicenseKeys'] | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { [string]$_ } | Select-Object -Unique)
    $skuNeeded = @{}
    foreach ($lk in $selectedLicenses) {
        $lic = Get-OnboardConfigLicense -Config $Config -Key $lk
        if ($null -eq $lic) { $errors.Add(("Selected license key '{0}' is not in the configuration." -f $lk)); continue }
        $sp = ([string]$lic.skuPartNumber).ToUpperInvariant()
        if (-not $skuNeeded.ContainsKey($sp)) { $skuNeeded[$sp] = 0 }
        $skuNeeded[$sp] = [int]$skuNeeded[$sp] + 1
    }
    foreach ($lk in $selectedLicenses) {
        $lic = Get-OnboardConfigLicense -Config $Config -Key $lk
        if ($null -eq $lic) { continue }
        $sp = [string]$lic.skuPartNumber
        $skuState = Get-OnboardSkuState -Sync $Sync -SkuPartNumber $sp
        $detail = ''
        $availableOk = $false
        if (-not [string]::IsNullOrWhiteSpace([string]$skuState.Error)) {
            if ($connected) { $errors.Add(('License "{0}" ({1}): {2}' -f [string]$lic.displayName, $sp, [string]$skuState.Error)) }
            $detail = [string]$skuState.Error
        } else {
            $need = [int]$skuNeeded[($sp.ToUpperInvariant())]
            if ($skuState.Available -lt $need) {
                $errors.Add(('License "{0}" ({1}): {2} seat(s) available but {3} needed.' -f [string]$lic.displayName, $sp, $skuState.Available, $need))
                $detail = ('{0} available but {1} needed' -f $skuState.Available, $need)
            } else {
                $availableOk = $true
                $detail = ('{0} of {1} seat(s) available; {2} needed' -f $skuState.Available, $skuState.EnabledSeats, $need)
            }
        }
        $licensesOut.Add([pscustomobject]@{
                Key           = [string]$lic.key
                DisplayName   = [string]$lic.displayName
                SkuPartNumber = $sp
                DisabledPlans = @($lic.disabledPlans)
                SkuId         = [string]$skuState.SkuId
                Detail        = $detail
                Available     = $availableOk
            })
        if ($availableOk) { $steps.Add(('Assign license {0} ({1})' -f [string]$lic.displayName, $sp)) }
    }
    if ($selectedLicenses.Count -eq 0 -and [bool]$Config.requirements.requireLicense) {
        $errors.Add('Select at least one license (the configuration requires a license).')
    }

    # ---- Groups ----
    $selectedGroups = @($Form['GroupKeys'] | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { [string]$_ } | Select-Object -Unique)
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

    if (-not [string]::IsNullOrWhiteSpace($identity.Upn)) {
        $steps.Add('Verify the created account and write the audit summary')
    }

    # ---- Password ----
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
    if (-not $accountEnabled) { $warnings.Add('The account will be created disabled. The new hire cannot sign in until the account is enabled.') }

    # ---- Session creation limit ----
    $maxCreates = [int]$Config.safety.maxCreatesPerSession
    $createdCount = 0
    if ($null -ne $Sync) { try { $createdCount = [int]$Sync.CreatedCount } catch { $createdCount = 0 } }
    if (-not $dryRun -and $maxCreates -gt 0 -and $createdCount -ge $maxCreates) {
        $errors.Add(('Session creation limit reached ({0} of {1}). Restart the tool before creating more users.' -f $createdCount, $maxCreates))
    }

    return [pscustomobject]@{
        Ready           = ($errors.Count -eq 0)
        Errors          = @($errors)
        Warnings        = @($warnings)
        Steps           = @($steps)
        Identity        = [pscustomobject]$identity
        Department      = $deptOut
        Location        = $locOut
        UsageLocation   = $usageOut
        Manager         = $(if ($managerOut) { [pscustomobject]$managerOut } else { $null })
        DepartmentName  = $deptName
        DepartmentId    = $(if ($null -ne $dept) { [string]$dept.id } else { '' })
        LocationName    = $locName
        LocationId      = $(if ($null -ne $loc) { [string]$loc.id } else { '' })
        UsageLabel      = $usageLabel
        JobTitle        = $jobTitle
        Office          = $office
        Company         = $company
        Address         = $address
        Language        = $language
        Licenses        = @($licensesOut)
        Groups          = @($groupsOut)
        Password        = @{ Custom = $customPwd; GeneratedLength = $pwdLength; ForceChange = $forceChange }
        AccountEnabled  = $accountEnabled
        DryRun          = $dryRun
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
    $lines.Add('')

    $lines.Add('ACCOUNT AND MODE')
    & $add 'Account enabled' $(if ($Plan.AccountEnabled) { 'Yes' } else { 'No (created disabled)' })
    & $add 'Password change' $(if ($Plan.Password.ForceChange) { 'Required at first sign-in' } else { 'Not required' })
    if ($Plan.Password.Custom) { & $add 'Temporary password' 'Custom (hidden, never logged)' }
    else { & $add 'Temporary password' ('Generated, {0} characters (hidden, never logged)' -f $Plan.Password.GeneratedLength) }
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
    $headline = switch ($outcome) {
        'DryRun' { 'DRY RUN COMPLETE - no changes were made' }
        'Created' { 'USER CREATED SUCCESSFULLY' }
        'CreatedWithWarnings' { 'USER CREATED - one or more follow-up steps failed' }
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
        $lines.Add(('  {0} {1} - {2}{3}' -f $tag, [string]$step.Title, [string]$step.Message, $dur))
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
    Add-Content -LiteralPath $LogFile -Value @($header) -Encoding UTF8 -ErrorAction Stop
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
    }

    if (-not (Test-Path -LiteralPath $LogDirectory)) {
        $null = New-Item -ItemType Directory -Path $LogDirectory -Force -ErrorAction Stop
    }

    Write-OnboardLogHeader -LogFile $LogFile -GraphModuleVersion $GraphModuleVersion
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
        $resp = Invoke-MgGraphRequest -Method GET -Uri $next -OutputType PSObject -ErrorAction Stop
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

    $select = 'id,displayName,groupTypes,membershipRule,onPremisesSyncEnabled,securityEnabled,mailEnabled'
    $result = [pscustomobject]@{
        Key                 = [string]$Group.key
        Id                  = ''
        DisplayName         = ''
        ConfiguredName      = [string]$Group.displayName
        Found               = $false
        Error               = $null
        IsDynamic           = $false
        IsSynced            = $false
        NameMismatch        = $false
        MembershipRule      = $null
        SecurityEnabled     = $null
        MailEnabled         = $null
    }

    try {
        $graphGroup = $null
        if ($Mode -eq 'ConfiguredId') {
            $uri = '/groups/{0}?$select={1}' -f [uri]::EscapeDataString([string]$Group.id), $select
            $graphGroup = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject -ErrorAction Stop
        } else {
            $safe = ([string]$Group.displayName).Replace("'", "''")
            $filter = "displayName eq '{0}'" -f $safe
            $uri = '/groups?$filter={0}&$select={1}&$top=5' -f [uri]::EscapeDataString($filter), $select
            $resp = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject -ErrorAction Stop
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
        $result.SecurityEnabled = $graphGroup.securityEnabled
        $result.MailEnabled = $graphGroup.mailEnabled
        if ($Mode -eq 'ConfiguredId' -and ([string]$graphGroup.displayName) -ine [string]$Group.displayName) {
            $result.NameMismatch = $true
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
                $me = Invoke-MgGraphRequest -Method GET -Uri '/me?$select=id,displayName,userPrincipalName' -OutputType PSObject -ErrorAction Stop
                if ($me) {
                    $perm.Graph.UserId = [string]$me.id
                    $perm.Graph.DisplayName = [string]$me.displayName
                }
            } catch {
                Write-OnboardLog 'WARN' 'Permissions' ('Could not read /me: {0}' -f (Get-OnboardErrorText $_))
            }

            try {
                $orgResp = Invoke-MgGraphRequest -Method GET -Uri '/organization?$select=id,displayName,verifiedDomains' -OutputType PSObject -ErrorAction Stop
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

            try {
                $roles = @(Get-OnboardGraphCollection -Uri '/me/transitiveMemberOf/microsoft.graph.directoryRole?$select=id,displayName,roleTemplateId')
                $roleNames = @($roles | ForEach-Object { [string]$_.displayName } | Where-Object { $_ } | Sort-Object -Unique)
                $perm.Graph.DirectoryRoles = @($roleNames)
            } catch {
                Write-OnboardLog 'WARN' 'Permissions' ('Could not read directory roles held by the operator: {0}' -f (Get-OnboardErrorText $_))
            }
            if (@($perm.Graph.DirectoryRoles).Count -gt 0) {
                Write-OnboardLog 'PERM' 'Permissions' ('Entra ID directory roles held by operator: {0}' -f (@($perm.Graph.DirectoryRoles) -join ', '))
            } else {
                Write-OnboardLog 'PERM' 'Permissions' 'Entra ID directory roles held by operator: none reported (the role may still be held via PIM eligibility or the role list could not be read).'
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
    }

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
        $requiredScopes = @(Get-OnboardRequiredScopes -Config $Sync.Config)
        $script:RequiredGraphScopes = $requiredScopes
        $params = @{ Scopes = $requiredScopes; NoWelcome = $true }
        if (-not [string]::IsNullOrWhiteSpace($TenantId)) { $params.TenantId = $TenantId.Trim() }
        Write-OnboardLog 'ACTION' 'Connect' ('Requesting Microsoft Graph delegated scopes: {0}' -f ($requiredScopes -join ', '))
        Connect-MgGraph @params | Out-Null

        $ctx = Get-MgContext -ErrorAction Stop
        if (-not $ctx) { throw 'Connect-MgGraph did not return a context.' }

        $Sync.GraphConnected = $true
        $Sync.GraphAccount = [string]$ctx.Account
        $Sync.GraphTenantId = [string]$ctx.TenantId
        $Sync.GraphScopes = @($ctx.Scopes)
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
            $domains = @(Get-OnboardGraphCollection -Uri '/domains?$select=id,name,isDefault,isInitial,isVerified,authenticationType,status')
            $tenant.Domains = @($domains)
            $default = @($domains | Where-Object { $_.isDefault -eq $true } | Select-Object -First 1)
            if ($default.Count -gt 0) { $tenant.DefaultDomain = [string]$default[0].name }
            Write-OnboardLog 'OK' 'Tenant' ('Verified domains loaded: {0}' -f ((@($domains | ForEach-Object { [string]$_.name })) -join ', '))
        } catch {
            $tenant.DomainError = Get-OnboardErrorText $_
            Write-OnboardLog 'ERROR' 'Tenant' ('Could not load verified domains: {0}' -f $tenant.DomainError)
        }

        # ---- Subscribed SKUs (license seats) -----------------------------------------------------
        try {
            $skusRaw = @(Get-OnboardGraphCollection -Uri '/subscribedSkus?$select=id,skuId,skuPartNumber,appliesTo,enabled,consumedUnits,capabilityStatus,prepaidUnits')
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
                    if ($resolved.NameMismatch) { $extra += (' | WARNING configured name "{0}" differs from tenant name "{1}"' -f [string]$cg.displayName, $resolved.DisplayName) }
                    Write-OnboardLog 'OK' 'Tenant' ('Group "{0}" resolved to {1} ({2}){3}.' -f [string]$cg.displayName, $resolved.DisplayName, $resolved.Id, $extra)
                } else {
                    Write-OnboardLog 'WARN' 'Tenant' ('Group "{0}" could not be resolved: {1}' -f [string]$cg.displayName, [string]$resolved.Error)
                }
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
    $Sync.Permissions = $null
    $Sync.Tenant = @{
        Loaded = $false; Domains = @(); DomainError = $null; Skus = @(); SkuError = $null
        Groups = @(); GroupError = $null; OrganizationName = ''; TenantDomain = ''; DefaultDomain = ''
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
        $resp = Invoke-MgGraphRequest -Method GET -Uri $uri -Headers @{ ConsistencyLevel = 'eventual' } -OutputType PSObject -ErrorAction Stop
        $result.Filter = 'contains'
    } catch {
        $lastError = Get-OnboardErrorText $_
        try {
            $filter = $startsWithParts -join ' or '
            $uri = '/users?$filter={0}&$select={1}&$top={2}' -f [uri]::EscapeDataString($filter), $select, $Limit
            $resp = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject -ErrorAction Stop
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
    $resp = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject -ErrorAction Stop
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
        [int]$DurationMs = 0
    )
    return [pscustomobject]@{
        Key        = $Key
        Title      = $Title
        Status     = $Status
        Message    = $Message
        DurationMs = $DurationMs
        Timestamp  = (Get-Date).ToString('o')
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

function Invoke-OnboardCreate {
    <#
        Validates the request again on the worker side, then creates the user and performs the
        post-create steps (manager, licenses, groups, verification). Dry-run performs validation and
        read-only collision checks only. Passwords are never written to logs, summaries or results.
        A failure after the user is created is reported as a partial success and never auto-deletes.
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

    $config = $null
    if ($Sync -and $Sync.Config) { $config = $Sync.Config }
    $operatorAccount = ''
    if ($Sync -and $Sync.GraphAccount) { $operatorAccount = [string]$Sync.GraphAccount }
    $tenantId = ''
    if ($Sync -and $Sync.GraphTenantId) { $tenantId = [string]$Sync.GraphTenantId }

    $dryRun = ConvertTo-OnboardBoolean $Request['DryRun'] $true
    $requestedUpn = (ConvertTo-OnboardText $Request['Upn']).ToLowerInvariant()
    $displayName = ConvertTo-OnboardText $Request['DisplayName']
    $firstName = ConvertTo-OnboardText $Request['FirstName']
    $lastName = ConvertTo-OnboardText $Request['LastName']
    $localPart = (ConvertTo-OnboardText $Request['LocalPart']).ToLowerInvariant()
    $domain = (ConvertTo-OnboardText $Request['Domain']).ToLowerInvariant()

    $result = [pscustomobject]@{
        RunId            = $runId
        StartedAt        = $startedAt
        CompletedAt      = $null
        Outcome          = 'Failed'
        Mode             = $(if ($dryRun) { 'DryRun' } else { 'Live' })
        DryRun           = $dryRun
        OperatorAccount  = $operatorAccount
        TenantId         = $tenantId
        Request          = $null
        CreatedUser      = $null
        Steps            = @()
        Errors           = @()
        Warnings         = @()
        SummaryPath      = $null
        LogFile          = $(if ($Sync) { [string]$Sync.LogFile } else { '' })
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
        Licenses                      = @($Request['Licenses'] | Where-Object { $null -ne $_ } | ForEach-Object { [ordered]@{ Key = [string]$_.Key; DisplayName = [string]$_.DisplayName; SkuPartNumber = [string]$_.SkuPartNumber } })
        Groups                        = @($Request['Groups'] | Where-Object { $null -ne $_ } | ForEach-Object { [ordered]@{ Key = [string]$_.Key; Id = [string]$_.Id; DisplayName = [string]$_.DisplayName } })
        AccountEnabled                = (ConvertTo-OnboardBoolean $Request['AccountEnabled'] $true)
        ForceChangePasswordNextSignIn = (ConvertTo-OnboardBoolean $Request['ForceChangePassword'] $true)
        PasswordMode                  = $(if (ConvertTo-OnboardBoolean $Request['CustomPassword'] $false) { 'Custom' } else { 'Generated' })
    }
    $result.Request = [pscustomobject]$safeRequest

    $createdUser = $null
    $fatal = $false

    try {
        # ---- Server-side validation (never trust UI state) ---------------------------------------
        if ($null -eq $config) { throw 'Configuration is not loaded in the worker.' }
        if (-not $Sync -or -not $Sync.GraphConnected) { throw 'Microsoft Graph is not connected.' }
        if ($Sync.Tenant -eq $null -or -not $Sync.Tenant.Loaded) { throw 'Tenant inventory is not loaded. Reconnect to Microsoft Graph.' }

        $requiredScopes = @(Get-OnboardRequiredScopes -Config $config)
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
        $verifiedDomains = @($Sync.Tenant.Domains | ForEach-Object { ([string]$_.name).ToLowerInvariant() })
        if ($verifiedDomains -notcontains $domain) { throw ('Domain "{0}" is not a verified domain in the connected tenant.' -f $domain) }

        $reserved = @($config.username.reserved | ForEach-Object { ([string]$_).ToLowerInvariant() })
        if ($reserved -contains $localPart) { throw ('The username "{0}" is reserved by the configuration.' -f $localPart) }

        $usageCode = (ConvertTo-OnboardText $Request['UsageLocation']).ToUpperInvariant()
        if ([string]::IsNullOrWhiteSpace($usageCode) -or $null -eq (Get-OnboardConfigUsageLocation -Config $config -Code $usageCode)) {
            throw 'A valid usage location is required.'
        }

        # Department, location and job title are validated against the configuration rather than trusted from the UI.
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
        $result.Request.Department = $departmentName
        $result.Request.JobTitle = $jobTitle
        $result.Request.Office = $locOffice
        $result.Request.Company = $locCompany
        $result.Request.PreferredLanguage = $locLanguage

        $forceChange = ConvertTo-OnboardBoolean $Request['ForceChangePassword'] ([bool]$config.password.requireChangeNextSignIn)
        $accountEnabled = ConvertTo-OnboardBoolean $Request['AccountEnabled'] ([bool]$config.defaults.accountEnabled)
        $password = [string]$Request['Password']
        if ([string]::IsNullOrEmpty($password)) { throw 'The temporary password is missing from the request.' }
        $policy = Test-OnboardPasswordPolicy -Password $password -MinLength $script:MinPasswordLength
        if (-not $policy.Ok) { throw ('The temporary password does not meet the policy: {0}.' -f ($policy.Issues -join '; ')) }

        $manager = $Request['Manager']
        $managerId = ''
        if ($null -ne $manager) {
            $managerId = [string]$manager.Id
            if ([string]::IsNullOrWhiteSpace($managerId)) { throw 'The selected manager is invalid.' }
        } elseif ([bool]$config.requirements.requireManager) {
            throw 'A manager is required by the configuration.'
        }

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

        # Resolve selected licenses against the cached tenant SKUs.
        # Keys are de-duplicated with a set (not Select-Object -Property) because the config
        # catalog entries are dictionaries, and Select-Object -Property does not reliably read
        # dictionary entries by name.
        $selectedLicenses = @()
        $seenLicenseKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        $neededBySku = @{}
        foreach ($lk in @($Request['LicenseKeys'])) {
            $key = ConvertTo-OnboardText $lk
            if ([string]::IsNullOrWhiteSpace($key)) { continue }
            if (-not $seenLicenseKeys.Add($key)) { continue }
            $lic = Get-OnboardConfigLicense -Config $config -Key $key
            if ($null -eq $lic) { throw ('License key "{0}" is not in the configuration.' -f $key) }
            $sp = ([string]$lic.skuPartNumber).ToUpperInvariant()
            if (-not $neededBySku.ContainsKey($sp)) { $neededBySku[$sp] = 0 }
            $neededBySku[$sp] = [int]$neededBySku[$sp] + 1
            $skuState = Get-OnboardSkuState -Sync $Sync -SkuPartNumber $sp
            if ($skuState.Error) { throw ('License {0}: {1}' -f $sp, [string]$skuState.Error) }
            $selectedLicenses += [pscustomobject]@{
                Key           = [string]$lic.key
                DisplayName   = [string]$lic.displayName
                SkuPartNumber = [string]$lic.skuPartNumber
                SkuId         = [string]$skuState.SkuId
                DisabledPlans = @($lic.disabledPlans)
            }
        }
        foreach ($sp in @($neededBySku.Keys)) {
            $skuState = Get-OnboardSkuState -Sync $Sync -SkuPartNumber $sp
            if ($skuState.Available -lt [int]$neededBySku[$sp]) {
                throw ('License {0}: {1} seat(s) available but {2} needed.' -f $sp, $skuState.Available, [int]$neededBySku[$sp])
            }
        }

        # Resolve selected groups from the cached resolution results.
        $selectedGroups = @()
        foreach ($gk in @($Request['GroupKeys'])) {
            $key = ConvertTo-OnboardText $gk
            if ([string]::IsNullOrWhiteSpace($key)) { continue }
            $cg = Get-OnboardConfigGroup -Config $config -Key $key
            if ($null -eq $cg) { throw ('Group key "{0}" is not in the configuration.' -f $key) }
            $resolved = Get-OnboardTenantGroup -Sync $Sync -Key $key
            if ($null -eq $resolved) { throw ('Group "{0}" has not been resolved in the tenant. Reconnect to Microsoft Graph.' -f [string]$cg.displayName) }
            if (-not $resolved.Found) { throw ('Group "{0}" could not be resolved: {1}' -f [string]$cg.displayName, [string]$resolved.Error) }
            if ($resolved.IsDynamic) { throw ('Group "{0}" has dynamic membership and cannot be assigned manually.' -f [string]$cg.displayName) }
            if (@($selectedGroups | Where-Object { $_.Key -eq $key }).Count -eq 0) {
                $selectedGroups += [pscustomobject]@{ Key = [string]$cg.key; Id = [string]$resolved.Id; DisplayName = [string]$cg.displayName }
            }
        }
        if ($selectedGroups.Count -eq 0 -and [bool]$config.requirements.requireAtLeastOneGroup) { throw 'At least one group is required by the configuration.' }
        if ($selectedLicenses.Count -eq 0 -and [bool]$config.requirements.requireLicense) { throw 'At least one license is required by the configuration.' }

        # Record the access that was actually resolved for summaries and result dialogs.
        $result.Request.Licenses = @($selectedLicenses | ForEach-Object {
                [ordered]@{ Key = [string]$_.Key; DisplayName = [string]$_.DisplayName; SkuPartNumber = [string]$_.SkuPartNumber }
            })
        $result.Request.Groups = @($selectedGroups | ForEach-Object {
                [ordered]@{ Key = [string]$_.Key; Id = [string]$_.Id; DisplayName = [string]$_.DisplayName }
            })

        # Collision re-check immediately before execution (read-only, also used by dry run).
        $identityCheck = Test-OnboardExactIdentity -Upn $expectedUpn -MailNickname $localPart
        if (-not $identityCheck.Available) {
            $conflict = @($identityCheck.Conflicts)[0]
            throw ('The username "{0}" is already in use (for example by {1}). Run the username check again.' -f $expectedUpn, [string]$conflict.UserPrincipalName)
        }

        Write-OnboardLog 'PLAN' 'Onboarding' ('Starting {0} for {1} <{2}> (run {3}).' -f $result.Mode, $displayName, $expectedUpn, $runId)
        Write-OnboardLog 'INFO' 'Onboarding' ('Requested access: {0} license(s), {1} group(s); manager: {2}; account enabled: {3}; password change required: {4}.' -f $selectedLicenses.Count, $selectedGroups.Count, $(if ($managerId) { $managerId } else { 'none' }), $accountEnabled, $forceChange)

        if ($dryRun) {
            $steps.Add((New-OnboardStepResult -Key 'create' -Title ('Create user account "{0}" ({1})' -f $displayName, $expectedUpn) -Status 'DryRun' -Message 'Would create the user in Entra ID. No changes were made.'))
            if ($managerId) {
                $steps.Add((New-OnboardStepResult -Key 'manager' -Title 'Assign manager' -Status 'DryRun' -Message ('Would assign manager {0}.' -f $(if ($manager.DisplayName) { [string]$manager.DisplayName } else { $managerId }))))
            }
            foreach ($lic in $selectedLicenses) {
                $steps.Add((New-OnboardStepResult -Key ('license:' + $lic.Key) -Title ('Assign license {0} ({1})' -f $lic.DisplayName, $lic.SkuPartNumber) -Status 'DryRun' -Message 'Would assign the license.'))
            }
            foreach ($grp in $selectedGroups) {
                $steps.Add((New-OnboardStepResult -Key ('group:' + $grp.Key) -Title ('Add user to group {0}' -f $grp.DisplayName) -Status 'DryRun' -Message 'Would add the user to the group.'))
            }
            $steps.Add((New-OnboardStepResult -Key 'verify' -Title 'Verify the created account and write the audit summary' -Status 'DryRun' -Message 'Would verify the account and write a JSON run summary.'))
            foreach ($s in $steps) { Write-OnboardLog 'DRYRUN' 'Onboarding' ('{0} - {1}' -f $s.Title, $s.Message) }
            $result.Outcome = 'DryRun'
            $warnings.Add('Dry run only: no changes were made to the tenant.')
        } else {
            # ---- Step 1: create the user ----------------------------------------------------------
            $body = [ordered]@{
                accountEnabled    = $accountEnabled
                displayName       = $displayName
                mailNickname      = $localPart
                userPrincipalName = $expectedUpn
                givenName         = $firstName
                surname           = $lastName
                passwordProfile   = [ordered]@{
                    forceChangePasswordNextSignIn = $forceChange
                    password                      = $password
                }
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
                # The request body is intentionally never logged: it contains the temporary password.
                $created = Invoke-MgGraphRequest -Method POST -Uri '/users' -Body $bodyJson -ContentType 'application/json' -OutputType PSObject -ErrorAction Stop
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
                $steps.Add((New-OnboardStepResult -Key 'create' -Title $createTitle -Status 'Success' -Message ('Created user {0} in Entra ID.' -f $createdUpn) -DurationMs ([int]$sw.ElapsedMilliseconds)))
                Write-OnboardLog 'OK' 'Onboarding' ('User created: {0} <{1}> (object id {2}).' -f $displayName, $createdUpn, $createdId)
            } catch {
                $sw.Stop()
                $msg = Get-OnboardErrorText $_
                $steps.Add((New-OnboardStepResult -Key 'create' -Title $createTitle -Status 'Failed' -Message $msg -DurationMs ([int]$sw.ElapsedMilliseconds)))
                $errors.Add(('Create user failed: {0}' -f $msg))
                Write-OnboardLog 'ERROR' 'Onboarding' ('Create user failed: {0}' -f $msg)
                $fatal = $true
            }

            if (-not $fatal -and $null -ne $createdUser) {
                $userId = [string]$createdUser.Id

                # ---- Step 2: manager -------------------------------------------------------------
                if ($managerId) {
                    $mgrTitle = 'Assign manager'
                    $mgrDisplay = if ($manager.DisplayName) { [string]$manager.DisplayName } else { $managerId }
                    $sw = [System.Diagnostics.Stopwatch]::StartNew()
                    try {
                        $mgr = Invoke-MgGraphRequest -Method GET -Uri ('/users/{0}?$select=id,displayName,userPrincipalName,accountEnabled,userType' -f [uri]::EscapeDataString($managerId)) -OutputType PSObject -ErrorAction Stop
                        if ($null -eq $mgr -or [string]$mgr.id -ne $managerId) { throw 'The selected manager was not found in the tenant.' }
                        if ($null -ne $mgr.accountEnabled -and -not [bool]$mgr.accountEnabled) { throw ('The selected manager ({0}) is disabled.' -f [string]$mgr.displayName) }
                        $mgrBody = @{ '@odata.id' = ('https://graph.microsoft.com/v1.0/directoryObjects/{0}' -f [uri]::EscapeDataString($managerId)) } | ConvertTo-Json -Compress
                        $null = Invoke-MgGraphRequest -Method PUT -Uri ('/users/{0}/manager/$ref' -f [uri]::EscapeDataString($userId)) -Body $mgrBody -ContentType 'application/json' -ErrorAction Stop
                        $sw.Stop()
                        $steps.Add((New-OnboardStepResult -Key 'manager' -Title $mgrTitle -Status 'Success' -Message ('Assigned manager {0}.' -f $mgrDisplay) -DurationMs ([int]$sw.ElapsedMilliseconds)))
                        Write-OnboardLog 'OK' 'Onboarding' ('Manager assigned: {0}.' -f $mgrDisplay)
                    } catch {
                        $sw.Stop()
                        $msg = Get-OnboardErrorText $_
                        $steps.Add((New-OnboardStepResult -Key 'manager' -Title $mgrTitle -Status 'Failed' -Message $msg -DurationMs ([int]$sw.ElapsedMilliseconds)))
                        $errors.Add(('Manager assignment failed: {0}' -f $msg))
                        Write-OnboardLog 'ERROR' 'Onboarding' ('Manager assignment failed: {0}' -f $msg)
                    }
                }

                # ---- Step 3: licenses ------------------------------------------------------------
                if ($selectedLicenses.Count -gt 0) {
                    $licTitle = 'Assign licenses ({0})' -f (($selectedLicenses | ForEach-Object { [string]$_.SkuPartNumber }) -join ', ')
                    $sw = [System.Diagnostics.Stopwatch]::StartNew()
                    try {
                        $addLicenses = @()
                        foreach ($lic in $selectedLicenses) {
                            if ([string]::IsNullOrWhiteSpace([string]$lic.SkuId)) { throw ('License {0} does not have a resolved SKU id.' -f [string]$lic.SkuPartNumber) }
                            $addLicenses += [ordered]@{ skuId = [string]$lic.SkuId; disabledPlans = @($lic.DisabledPlans) }
                        }
                        $licBody = [ordered]@{ addLicenses = @($addLicenses); removeLicenses = @() } | ConvertTo-Json -Depth 6 -Compress
                        $null = Invoke-MgGraphRequest -Method POST -Uri ('/users/{0}/assignLicense' -f [uri]::EscapeDataString($userId)) -Body $licBody -ContentType 'application/json' -ErrorAction Stop
                        $sw.Stop()
                        $steps.Add((New-OnboardStepResult -Key 'licenses' -Title $licTitle -Status 'Success' -Message 'Licenses assigned; Exchange Online mailbox provisioning starts automatically.' -DurationMs ([int]$sw.ElapsedMilliseconds)))
                        Write-OnboardLog 'OK' 'Onboarding' ('Licenses assigned: {0}.' -f (($selectedLicenses | ForEach-Object { [string]$_.DisplayName }) -join ', '))
                    } catch {
                        $sw.Stop()
                        $msg = Get-OnboardErrorText $_
                        $steps.Add((New-OnboardStepResult -Key 'licenses' -Title $licTitle -Status 'Failed' -Message $msg -DurationMs ([int]$sw.ElapsedMilliseconds)))
                        $errors.Add(('License assignment failed: {0}' -f $msg))
                        Write-OnboardLog 'ERROR' 'Onboarding' ('License assignment failed: {0}' -f $msg)
                    }
                }

                # ---- Step 4: groups (one step per group) -----------------------------------------
                foreach ($grp in $selectedGroups) {
                    $grpTitle = 'Add user to group {0}' -f $grp.DisplayName
                    $sw = [System.Diagnostics.Stopwatch]::StartNew()
                    try {
                        $grpBody = @{ '@odata.id' = ('https://graph.microsoft.com/v1.0/directoryObjects/{0}' -f [uri]::EscapeDataString($userId)) } | ConvertTo-Json -Compress
                        $null = Invoke-MgGraphRequest -Method POST -Uri ('/groups/{0}/members/$ref' -f [uri]::EscapeDataString([string]$grp.Id)) -Body $grpBody -ContentType 'application/json' -ErrorAction Stop
                        $sw.Stop()
                        $steps.Add((New-OnboardStepResult -Key ('group:' + $grp.Key) -Title $grpTitle -Status 'Success' -Message ('Added to group {0}.' -f $grp.DisplayName) -DurationMs ([int]$sw.ElapsedMilliseconds)))
                        Write-OnboardLog 'OK' 'Onboarding' ('Group membership added: {0}.' -f $grp.DisplayName)
                    } catch {
                        $sw.Stop()
                        $msg = Get-OnboardErrorText $_
                        $steps.Add((New-OnboardStepResult -Key ('group:' + $grp.Key) -Title $grpTitle -Status 'Failed' -Message $msg -DurationMs ([int]$sw.ElapsedMilliseconds)))
                        $errors.Add(('Adding to group "{0}" failed: {1}' -f $grp.DisplayName, $msg))
                        Write-OnboardLog 'ERROR' 'Onboarding' ('Adding to group "{0}" failed: {1}' -f $grp.DisplayName, $msg)
                    }
                }

                # ---- Step 5: verify the account exists with the expected identity -----------------
                $verifyTitle = 'Verify the created account'
                $sw = [System.Diagnostics.Stopwatch]::StartNew()
                try {
                    $verify = Invoke-MgGraphRequest -Method GET -Uri ('/users/{0}?$select=id,displayName,userPrincipalName,mailNickname,accountEnabled,usageLocation,jobTitle,department,officeLocation,companyName,preferredLanguage,mail' -f [uri]::EscapeDataString($userId)) -OutputType PSObject -ErrorAction Stop
                    if ($null -eq $verify -or [string]$verify.id -ne $userId) { throw 'The created user could not be read back.' }
                    if (([string]$verify.userPrincipalName) -ine $expectedUpn) { throw ('Verification returned a different UPN ({0}).' -f [string]$verify.userPrincipalName) }
                    $sw.Stop()
                    $steps.Add((New-OnboardStepResult -Key 'verify' -Title $verifyTitle -Status 'Success' -Message ('Verified {0}; accountEnabled={1}; mailbox={2}.' -f [string]$verify.userPrincipalName, [string]$verify.accountEnabled, $(if ($verify.mail) { [string]$verify.mail } else { 'not yet provisioned' })) -DurationMs ([int]$sw.ElapsedMilliseconds)))
                    Write-OnboardLog 'OK' 'Onboarding' ('Account verified: {0} | mail={1} | accountEnabled={2}.' -f [string]$verify.userPrincipalName, $(if ($verify.mail) { [string]$verify.mail } else { 'pending' }), [string]$verify.accountEnabled)
                } catch {
                    $sw.Stop()
                    $msg = Get-OnboardErrorText $_
                    $steps.Add((New-OnboardStepResult -Key 'verify' -Title $verifyTitle -Status 'Failed' -Message $msg -DurationMs ([int]$sw.ElapsedMilliseconds)))
                    $errors.Add(('Verification failed: {0}' -f $msg))
                    Write-OnboardLog 'WARN' 'Onboarding' ('The user was created, but verification failed: {0}' -f $msg)
                }

                $Sync.CreatedCount = [int]$Sync.CreatedCount + 1
                if ($errors.Count -eq 0) {
                    $result.Outcome = 'Created'
                    Write-OnboardLog 'OK' 'Onboarding' ('Onboarding completed successfully for {0} <{1}>.' -f $displayName, $expectedUpn)
                } else {
                    $result.Outcome = 'CreatedWithWarnings'
                    $warnings.Add('The user was created, but one or more follow-up steps failed. The account was NOT deleted automatically; review the failed steps and fix them in Microsoft 365.')
                    Write-OnboardLog 'WARN' 'Onboarding' ('User {0} <{1}> was created, but {2} follow-up step(s) failed. The account was not deleted automatically.' -f $displayName, $expectedUpn, $errors.Count)
                }
            } else {
                $result.Outcome = 'Failed'
                Write-OnboardLog 'ERROR' 'Onboarding' ('Onboarding failed before any user was created for {0} <{1}>.' -f $displayName, $expectedUpn)
            }
        }
    } catch {
        $fatal = $true
        $msg = Get-OnboardErrorText $_
        if ($errors.Count -eq 0) { $errors.Add($msg) } else { $errors.Add($msg) }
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

    $result.Steps = @($steps)
    $result.Errors = @($errors)
    $result.Warnings = @($warnings)
    $result.CreatedUser = $createdUser
    $result.CompletedAt = (Get-Date).ToString('o')

    # ---- JSON run summary (never contains the password) ------------------------------------------
    if ($config -and $config.logging -and [bool]$config.logging.writeJsonSummary) {
        try {
            $summaryDir = [string]$Sync.LogDirectory
            if ([string]::IsNullOrWhiteSpace($summaryDir)) { $summaryDir = [string]$script:LogDirectory }
            $stamp = (Get-Date).ToString('yyyyMMdd_HHmmss')
            $fileToken = Get-OnboardSafeFileToken -Text $localPart -Fallback 'user'
            $summaryPath = Join-Path -Path $summaryDir -ChildPath ('OnboardingRun_{0}_{1}_{2}.json' -f $stamp, $fileToken, $runId.Substring($runId.Length - 8))
            $suffix = 2
            while (Test-Path -LiteralPath $summaryPath) {
                $summaryPath = Join-Path -Path $summaryDir -ChildPath ('OnboardingRun_{0}_{1}_{2}_{3}.json' -f $stamp, $fileToken, $runId.Substring($runId.Length - 8), $suffix)
                $suffix++
            }
            $summaryDoc = [ordered]@{
                Tool         = 'M365-Onboarding-GUI'
                ToolVersion  = $script:ToolVersion
                RunId        = $runId
                StartedAt    = $startedAt
                CompletedAt  = $result.CompletedAt
                Outcome      = [string]$result.Outcome
                Mode         = [string]$result.Mode
                Operator     = $operatorAccount
                TenantId     = $tenantId
                Request      = $result.Request
                CreatedUser  = $createdUser
                Steps        = @($steps)
                Errors       = @($errors)
                Warnings     = @($warnings)
                LogFile      = [string]$result.LogFile
            }
            Write-OnboardTextFile -Path $summaryPath -Text ($summaryDoc | ConvertTo-Json -Depth 10)
            $result.SummaryPath = $summaryPath
            Write-OnboardLog 'OK' 'Summary' ('Run summary written: {0}' -f $summaryPath)
        } catch {
            $summaryWarning = 'The run summary could not be written: {0}' -f (Get-OnboardErrorText $_)
            $warnings.Add($summaryWarning)
            $result.Warnings = @($warnings)
            Write-OnboardLog 'WARN' 'Summary' $summaryWarning
        }
    }

    if ($Sync) {
        $Sync.LastResult = $result
        if ($result.Outcome -eq 'Failed') { $Sync.LastError = ($errors -join ' | ') } else { $Sync.LastError = $null }
        $Sync.Status = 'Ready.'
    }
    return $result
}

function Get-OnboardRunSummaryText {
    <# Formats a finished run result for the summary dialog. Contains no password. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Result)
    $lines = [System.Collections.Generic.List[string]]::new()
    $lines.Add((Get-OnboardResultText -Result $Result))
    $lines.Add('')
    $lines.Add('Requested access:')
    $req = $Result.Request
    if ($null -ne $req) {
        $lines.Add(('  Licenses : {0}' -f $(if (@($req.Licenses).Count -gt 0) { (@($req.Licenses) | ForEach-Object { [string]$_.DisplayName }) -join ', ' } else { '(none)' })))
        $lines.Add(('  Groups   : {0}' -f $(if (@($req.Groups).Count -gt 0) { (@($req.Groups) | ForEach-Object { [string]$_.DisplayName }) -join ', ' } else { '(none)' })))
        $lines.Add(('  Password : {0} (never shown, logged or saved)' -f $(if ($req.PasswordMode -eq 'Custom') { 'Custom temporary password' } else { 'Generated temporary password' })))
    }
    if (@($Result.Warnings).Count -gt 0) {
        $lines.Add('')
        $lines.Add('Warnings:')
        foreach ($w in @($Result.Warnings)) { $lines.Add(('  - {0}' -f [string]$w)) }
    }
    return ($lines -join [Environment]::NewLine)
}

# ===================================================================================================
# MAIN WINDOW XAML
# ===================================================================================================

$mainXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Microsoft 365 User Onboarding" Height="910" Width="1400" MinHeight="760" MinWidth="1200"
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
    <Style x:Key="CardHeader" TargetType="TextBlock">
      <Setter Property="FontSize" Value="15"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Foreground" Value="#17324D"/>
    </Style>
    <Style x:Key="FieldLabel" TargetType="TextBlock">
      <Setter Property="FontSize" Value="11.5"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Foreground" Value="#475569"/>
      <Setter Property="Margin" Value="0,8,0,3"/>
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
        <StackPanel Grid.Column="0">
          <TextBlock Text="Microsoft 365 User Onboarding" Foreground="#FFFFFF" FontSize="20" FontWeight="SemiBold"/>
          <TextBlock Text="Config-driven new-user provisioning with least-privilege Microsoft Graph access and full audit logging" Foreground="#A9C1D9" FontSize="12" Margin="0,3,0,0"/>
        </StackPanel>
        <StackPanel Grid.Column="1" HorizontalAlignment="Right" VerticalAlignment="Center">
          <TextBlock x:Name="HeaderOperatorText" Text="Not connected" Foreground="#FFFFFF" FontSize="12" HorizontalAlignment="Right" TextTrimming="CharacterEllipsis" MaxWidth="430"/>
          <TextBlock Text="v1.0.0" Foreground="#8FA9C4" FontSize="11" HorizontalAlignment="Right" Margin="0,3,0,0"/>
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
        <Grid Margin="4,8,4,4">
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="665"/>
            <ColumnDefinition Width="12"/>
            <ColumnDefinition Width="*"/>
          </Grid.ColumnDefinitions>

          <!-- Left: onboarding form -->
          <ScrollViewer Grid.Column="0" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Padding="0,0,10,0">
            <StackPanel>
              <!-- 1. Name and username -->
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="1. Name and username" Style="{StaticResource CardHeader}"/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,4,0,8" Text="Enter the first and last name. The display name, username candidates and UPN are filled in automatically using the configured formats."/>
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0">
                      <TextBlock Text="First name *" Style="{StaticResource FieldLabel}" Margin="0,0,0,3"/>
                      <TextBox x:Name="FirstNameInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2">
                      <TextBlock Text="Last name *" Style="{StaticResource FieldLabel}" Margin="0,0,0,3"/>
                      <TextBox x:Name="LastNameInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                  </Grid>
                  <TextBlock Text="Display name *" Style="{StaticResource FieldLabel}"/>
                  <TextBox x:Name="DisplayNameInput" Style="{StaticResource Tb}"/>
                  <TextBlock x:Name="DisplayNameHint" Style="{StaticResource Hint}" Margin="0,3,0,0" Text="Auto-generated from the first and last name. Edit it if the directory name should differ."/>

                  <Border Background="#F7FAFD" BorderBrush="#DCE6F0" BorderThickness="1" CornerRadius="6" Padding="10,8" Margin="0,10,0,0">
                    <Grid>
                      <Grid.ColumnDefinitions>
                        <ColumnDefinition Width="*"/>
                        <ColumnDefinition Width="Auto"/>
                      </Grid.ColumnDefinitions>
                      <StackPanel Grid.Column="0">
                        <TextBlock Text="GENERATED USERNAME (UPN)" FontSize="10.5" FontWeight="SemiBold" Foreground="#64748B"/>
                        <TextBlock x:Name="UsernamePreviewText" Text="Enter first and last name" FontFamily="Consolas" FontSize="15" FontWeight="SemiBold" Foreground="#17324D" Margin="0,3,0,0" TextTrimming="CharacterEllipsis"/>
                        <TextBlock x:Name="UsernameStatusText" Text="Not checked" FontSize="11.5" Foreground="#64748B" Margin="0,3,0,0" TextWrapping="Wrap"/>
                      </StackPanel>
                    </Grid>
                  </Border>

                  <Grid Margin="0,8,0,0">
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0">
                      <TextBlock Text="Username format" Style="{StaticResource FieldLabel}" Margin="0,0,0,3"/>
                      <ComboBox x:Name="FormatCombo" Style="{StaticResource Combo}" DisplayMemberPath="Label" SelectedValuePath="Id"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2">
                      <TextBlock Text="Domain" Style="{StaticResource FieldLabel}" Margin="0,0,0,3"/>
                      <ComboBox x:Name="DomainCombo" Style="{StaticResource Combo}"/>
                    </StackPanel>
                  </Grid>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,6,0,0" Text="Auto tries every enabled format in priority order, then numeric suffixes for collisions. Choosing a specific format skips Auto."/>
                </StackPanel>
              </Border>

              <!-- 2. Role and location -->
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="2. Role and location" Style="{StaticResource CardHeader}"/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,4,0,8" Text="Select a department and location. Job title, default licenses, groups, usage location, office, company, address and language are filled in from the configuration."/>
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0">
                      <TextBlock Text="Department *" Style="{StaticResource FieldLabel}" Margin="0,0,0,3"/>
                      <ComboBox x:Name="DepartmentCombo" Style="{StaticResource Combo}" DisplayMemberPath="DisplayName" SelectedValuePath="Id"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2">
                      <TextBlock Text="Location *" Style="{StaticResource FieldLabel}" Margin="0,0,0,3"/>
                      <ComboBox x:Name="LocationCombo" Style="{StaticResource Combo}" DisplayMemberPath="DisplayName" SelectedValuePath="Id"/>
                    </StackPanel>
                  </Grid>
                  <Grid Margin="0,2,0,0">
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0">
                      <TextBlock Text="Job title" Style="{StaticResource FieldLabel}"/>
                      <ComboBox x:Name="JobTitleCombo" Style="{StaticResource Combo}" IsEditable="True"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2">
                      <TextBlock Text="Usage location (ISO country code)" Style="{StaticResource FieldLabel}"/>
                      <ComboBox x:Name="UsageLocationCombo" Style="{StaticResource Combo}" DisplayMemberPath="DisplayName" SelectedValuePath="Code"/>
                    </StackPanel>
                  </Grid>
                  <Grid Margin="0,4,0,0">
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="14"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0">
                      <TextBlock Text="Office" FontSize="11" Foreground="#64748B"/>
                      <TextBlock x:Name="OfficeValueText" Style="{StaticResource ReadOnlyValue}" Text="(from location)"/>
                      <TextBlock Text="Company" FontSize="11" Foreground="#64748B" Margin="0,6,0,0"/>
                      <TextBlock x:Name="CompanyValueText" Style="{StaticResource ReadOnlyValue}" Text="(from location)"/>
                      <TextBlock Text="Preferred language" FontSize="11" Foreground="#64748B" Margin="0,6,0,0"/>
                      <TextBlock x:Name="LanguageValueText" Style="{StaticResource ReadOnlyValue}" Text="(from location)"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2">
                      <TextBlock Text="Address" FontSize="11" Foreground="#64748B"/>
                      <TextBlock x:Name="AddressValueText" Style="{StaticResource ReadOnlyValue}" Text="(from location)"/>
                    </StackPanel>
                  </Grid>
                </StackPanel>
              </Border>

              <!-- 3. Manager -->
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="3. Manager (optional unless required by config)" Style="{StaticResource CardHeader}"/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,4,0,8" Text="Search for the manager by display name, UPN or email (2+ characters), then select a result. The manager is assigned after the account is created."/>
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="Auto"/>
                    </Grid.ColumnDefinitions>
                    <TextBox Grid.Column="0" x:Name="ManagerInput" Style="{StaticResource Tb}" Margin="0,0,8,0"/>
                    <Button Grid.Column="1" x:Name="ManagerSearchButton" Content="Search" Style="{StaticResource Btn}" Width="86"/>
                  </Grid>
                  <TextBlock x:Name="ManagerSearchStatus" Style="{StaticResource Hint}" Margin="0,5,0,0" Visibility="Collapsed"/>
                  <Border x:Name="ManagerSuggestionBorder" Margin="0,5,0,0" BorderBrush="#C7D2DE" BorderThickness="1" CornerRadius="6" Background="#FFFFFF" Visibility="Collapsed">
                    <ListBox x:Name="ManagerSuggestionList" MaxHeight="170" BorderThickness="0" Background="Transparent" HorizontalContentAlignment="Stretch" ScrollViewer.HorizontalScrollBarVisibility="Disabled">
                      <ListBox.ItemTemplate>
                        <DataTemplate>
                          <StackPanel Margin="4,4,4,4">
                            <TextBlock Text="{Binding Headline}" FontWeight="SemiBold" Foreground="#17324D" TextTrimming="CharacterEllipsis"/>
                            <TextBlock Text="{Binding Summary}" FontSize="11.5" Foreground="#64748B" TextTrimming="CharacterEllipsis"/>
                          </StackPanel>
                        </DataTemplate>
                      </ListBox.ItemTemplate>
                    </ListBox>
                  </Border>
                  <Border x:Name="ManagerSelectedBorder" Margin="0,8,0,0" Background="#EAF5EE" BorderBrush="#B7DFC5" BorderThickness="1" CornerRadius="6" Padding="10,7" Visibility="Collapsed">
                    <Grid>
                      <Grid.ColumnDefinitions>
                        <ColumnDefinition Width="*"/>
                        <ColumnDefinition Width="Auto"/>
                      </Grid.ColumnDefinitions>
                      <TextBlock Grid.Column="0" x:Name="ManagerSelectedText" Foreground="#14532D" FontSize="12" TextWrapping="Wrap" VerticalAlignment="Center"/>
                      <Button Grid.Column="1" x:Name="ManagerClearButton" Content="Clear" Style="{StaticResource BtnSmall}" Margin="8,0,0,0" VerticalAlignment="Center"/>
                    </Grid>
                  </Border>
                </StackPanel>
              </Border>

              <!-- 4. Access -->
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="4. Licenses and groups" Style="{StaticResource CardHeader}"/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,4,0,8" Text="Selections are pre-filled from the department. Seat counts and group resolution are checked live against the connected tenant."/>
                  <TextBlock Text="LICENSES" FontSize="10.5" FontWeight="SemiBold" Foreground="#64748B"/>
                  <Border BorderBrush="#E2E8F0" BorderThickness="1" CornerRadius="6" Margin="0,4,0,0" Padding="6,4" Background="#FBFCFE">
                    <StackPanel>
                      <TextBlock x:Name="LicenseEmptyText" Style="{StaticResource Hint}" Text="No licenses are defined in the configuration." Margin="4,4,4,4"/>
                      <ScrollViewer MaxHeight="150" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
                        <StackPanel x:Name="LicenseListPanel"/>
                      </ScrollViewer>
                    </StackPanel>
                  </Border>
                  <TextBlock Text="GROUPS" FontSize="10.5" FontWeight="SemiBold" Foreground="#64748B" Margin="0,10,0,0"/>
                  <Border BorderBrush="#E2E8F0" BorderThickness="1" CornerRadius="6" Margin="0,4,0,0" Padding="6,4" Background="#FBFCFE">
                    <StackPanel>
                      <TextBlock x:Name="GroupEmptyText" Style="{StaticResource Hint}" Text="No groups are defined in the configuration." Margin="4,4,4,4"/>
                      <ScrollViewer MaxHeight="150" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
                        <StackPanel x:Name="GroupListPanel"/>
                      </ScrollViewer>
                    </StackPanel>
                  </Border>
                </StackPanel>
              </Border>

              <!-- 5. Account and password -->
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="5. Account and temporary password" Style="{StaticResource CardHeader}"/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,4,0,8" Text="A cryptographically secure temporary password is generated automatically. It is hidden from logs and summaries, cleared from the clipboard after 60 seconds and removed when the form is reset or the window closes."/>
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="Auto"/>
                      <ColumnDefinition Width="Auto"/>
                    </Grid.ColumnDefinitions>
                    <TextBox Grid.Column="0" x:Name="GeneratedPasswordBox" Style="{StaticResource Tb}" IsReadOnly="True" FontFamily="Consolas" FontSize="13.5" Foreground="#17324D" Background="#F7FAFD"/>
                    <Button Grid.Column="1" x:Name="CopyPasswordButton" Content="Copy" Style="{StaticResource Btn}" Width="72" Margin="8,0,0,0"/>
                    <Button Grid.Column="2" x:Name="RegeneratePasswordButton" Content="Regenerate" Style="{StaticResource Btn}" Width="96" Margin="6,0,0,0"/>
                  </Grid>
                  <CheckBox x:Name="CustomPasswordCheck" Content="Use a custom temporary password" Style="{StaticResource Chk}" Margin="0,8,0,0"/>
                  <StackPanel x:Name="CustomPasswordPanel" Visibility="Collapsed" Margin="0,2,0,0">
                    <Grid>
                      <Grid.ColumnDefinitions>
                        <ColumnDefinition Width="*"/>
                        <ColumnDefinition Width="10"/>
                        <ColumnDefinition Width="*"/>
                      </Grid.ColumnDefinitions>
                      <StackPanel Grid.Column="0">
                        <TextBlock Text="Custom password" Style="{StaticResource FieldLabel}" Margin="0,4,0,3"/>
                        <PasswordBox x:Name="CustomPasswordBox" Style="{StaticResource PwdBox}"/>
                      </StackPanel>
                      <StackPanel Grid.Column="2">
                        <TextBlock Text="Confirm password" Style="{StaticResource FieldLabel}" Margin="0,4,0,3"/>
                        <PasswordBox x:Name="ConfirmPasswordBox" Style="{StaticResource PwdBox}"/>
                      </StackPanel>
                    </Grid>
                    <TextBlock Style="{StaticResource Hint}" Margin="0,4,0,0" Text="Minimum 8 characters with at least 3 of: uppercase, lowercase, digit, symbol. Custom passwords are never logged or saved."/>
                  </StackPanel>
                  <CheckBox x:Name="ForceChangeCheck" Content="Require password change at first sign-in" Style="{StaticResource Chk}" Margin="0,10,0,0"/>
                  <CheckBox x:Name="AccountEnabledCheck" Content="Create the account enabled (sign-in allowed immediately)" Style="{StaticResource Chk}" Margin="0,0,0,4"/>
                </StackPanel>
              </Border>
            </StackPanel>
          </ScrollViewer>

          <!-- Right: validation plan and activity log -->
          <Grid Grid.Column="2">
            <Grid.RowDefinitions>
              <RowDefinition Height="1.15*"/>
              <RowDefinition Height="12"/>
              <RowDefinition Height="0.85*"/>
            </Grid.RowDefinitions>

            <Border Grid.Row="0" Style="{StaticResource Card}" Margin="0">
              <Grid>
                <Grid.RowDefinitions>
                  <RowDefinition Height="Auto"/>
                  <RowDefinition Height="Auto"/>
                  <RowDefinition Height="*"/>
                  <RowDefinition Height="Auto"/>
                </Grid.RowDefinitions>
                <Grid Grid.Row="0">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                  </Grid.ColumnDefinitions>
                  <TextBlock Text="Validation and execution plan" Style="{StaticResource CardHeader}" VerticalAlignment="Center"/>
                  <TextBlock Grid.Column="1" x:Name="PlanCountsText" Style="{StaticResource Hint}" VerticalAlignment="Center" HorizontalAlignment="Right" Text=""/>
                </Grid>
                <Border Grid.Row="1" x:Name="PlanStatusBorder" Background="#EEF2F6" BorderBrush="#D7DFE8" BorderThickness="1" CornerRadius="6" Padding="10,7" Margin="0,10,0,8">
                  <TextBlock x:Name="PlanStatusText" Text="Waiting for inputs" FontWeight="SemiBold" Foreground="#475569" TextWrapping="Wrap"/>
                </Border>
                <Border Grid.Row="2" BorderBrush="#E2E8F0" BorderThickness="1" CornerRadius="6" Background="#FBFCFE">
                  <TextBox x:Name="PlanPreviewBox" IsReadOnly="True" BorderThickness="0" Background="Transparent" FontFamily="Consolas" FontSize="11.5" Foreground="#1F2D3D" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Padding="10,8" IsTabStop="False"/>
                </Border>
                <Grid Grid.Row="3" Margin="0,10,0,0">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                  </Grid.ColumnDefinitions>
                  <TextBlock Grid.Column="0" Style="{StaticResource Hint}" VerticalAlignment="Center" Text="Resolve all blocking issues before creating a user. Dry run performs read-only checks only."/>
                  <Button Grid.Column="1" x:Name="ReviewPlanButton" Content="Read / review plan" Style="{StaticResource Btn}" Margin="10,0,0,0" Width="140"/>
                </Grid>
              </Grid>
            </Border>

            <Border Grid.Row="2" Style="{StaticResource Card}" Margin="0" Padding="14,12">
              <Grid>
                <Grid.RowDefinitions>
                  <RowDefinition Height="Auto"/>
                  <RowDefinition Height="*"/>
                </Grid.RowDefinitions>
                <Grid Grid.Row="0" Margin="0,0,0,8">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                  </Grid.ColumnDefinitions>
                  <TextBlock Text="Activity log" Style="{StaticResource CardHeader}" VerticalAlignment="Center"/>
                  <TextBlock Grid.Column="1" Style="{StaticResource Hint}" VerticalAlignment="Center" HorizontalAlignment="Right" Text="Full audit trail is in the log file"/>
                </Grid>
                <TextBox Grid.Row="1" x:Name="LogBox" IsReadOnly="True" BorderThickness="0" Background="#0E1A2B" Foreground="#D6E4F5" FontFamily="Consolas" FontSize="11.5" Padding="10,8" TextWrapping="NoWrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" IsTabStop="False"/>
              </Grid>
            </Border>
          </Grid>
        </Grid>
      </TabItem>

      <TabItem Header="Configuration" Style="{StaticResource Tab}">
        <Grid Margin="4,8,4,4">
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
          </Grid.RowDefinitions>
          <TextBlock Grid.Row="0" Style="{StaticResource Hint}" Margin="2,0,0,8" Text="Read-only view of the configuration currently loaded. Edit onboarding.config.json in a text editor, validate it with -CheckConfig, then select Reload config."/>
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
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="4. Search for and select a manager, then review the validation panel. Blocking errors must be resolved. Warnings are shown to the operator and recorded in the plan."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="5. Create the user. In dry-run mode only validation and read-only collision checks run. In live mode the operator confirms the plan and, when configured, types the exact UPN. The worker validates again before creating anything."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="6. After creation the tool assigns the manager, licenses and group memberships, verifies the account, writes the audit log and JSON run summary, and offers the temporary password for one-time clipboard copy."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Important: a failure after the user is created is reported as a partial success. The account is never deleted automatically; fix the failed step in Microsoft 365 and record it in the ticket."/>
                </StackPanel>
              </Border>
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Safety controls and secrets" Style="{StaticResource CardHeader}"/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Dry run is enabled by default and is controlled by safety.dryRunDefault in the configuration. Live creation requires an explicit confirmation dialog and, when safety.requireTypedConfirmation is true, the exact UPN typed into the dialog."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="safety.maxCreatesPerSession caps live creations per tool session. The counter is shown in the footer and is reset only by restarting the tool."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Temporary passwords are generated with a cryptographically secure random number generator using rejection sampling. Generated passwords contain all four character classes and exclude ambiguous characters such as O, 0, I, l and 1. Passwords are never written to logs, JSON summaries, settings or configuration."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="The generated password is shown only in the read-only field on the form so the operator can hand it to the new starter securely. Click Copy to place it on the clipboard; the clipboard is cleared after 60 seconds if it still contains the copied value. Closing the window or selecting Start next user clears the field and the clipboard."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="The tool never stores Graph tokens, passwords or credentials. Only the config path and log folder are saved in %APPDATA%\M365Onboarding\settings.json."/>
                </StackPanel>
              </Border>
            </StackPanel>
            <StackPanel Grid.Column="2">
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Required Microsoft Graph permissions" Style="{StaticResource CardHeader}"/>
                  <TextBlock x:Name="HelpScopesText" Style="{StaticResource Hint}" Margin="0,8,0,0" Text=""/>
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
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Missing scope: the configuration gained licenses or groups after connecting. Select Disconnect and Connect again so the sign-in requests the new scopes."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="License not found or not enabled: check the skuPartNumber in the configuration against the tenant's subscribed SKUs. Seat counts include only enabled subscriptions."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Group not resolved: verify the display name is unique, or set the group object id (GUID) in the configuration. Dynamic groups cannot be assigned manually. Synced groups may reject cloud membership changes."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Username unavailable: adjust username.formats, collision.maxAttempts or collision.suffixStart, or add reserved names to avoid."/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Config invalid: run .\M365-Onboarding-GUI.ps1 -CheckConfig. Every error is listed; no PowerShell code from the configuration is ever executed."/>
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
          </Grid.ColumnDefinitions>
          <CheckBox Grid.Column="0" x:Name="DryRunCheck" Content="Dry run (no changes to the tenant)" Style="{StaticResource Chk}" VerticalAlignment="Center" Margin="0,0,16,0"/>
          <Button Grid.Column="1" x:Name="RefreshPlanButton" Content="Refresh plan" Style="{StaticResource Btn}" Width="112"/>
          <StackPanel Grid.Column="2" Orientation="Horizontal" VerticalAlignment="Center" Margin="16,0,16,0">
            <ProgressBar x:Name="BusyBar" Width="120" Height="8" IsIndeterminate="True" Foreground="#1B5E9E" Background="#E2E8F0" BorderThickness="0" Visibility="Hidden" VerticalAlignment="Center"/>
            <TextBlock x:Name="FooterStatus" Text="Starting..." FontSize="12" Foreground="#475569" Margin="10,0,0,0" VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>
          </StackPanel>
          <Button Grid.Column="3" x:Name="NextUserButton" Content="Start next user" Style="{StaticResource Btn}" Width="132" Margin="0,0,8,0" IsEnabled="False"/>
          <Button Grid.Column="4" x:Name="OpenLogFolderButton" Content="Open log folder" Style="{StaticResource Btn}" Width="128" Margin="0,0,8,0"/>
          <Button Grid.Column="5" x:Name="CreateUserButton" Content="Create user" Style="{StaticResource BtnPrimary}" Width="142"/>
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

# ---- Load the window and bind named controls --------------------------------------------------------
$xmlReader = [System.Xml.XmlReader]::Create((New-Object System.IO.StringReader($mainXaml)))
try {
    $window = [System.Windows.Markup.XamlReader]::Load($xmlReader)
} finally {
    $xmlReader.Close()
}
$script:Window = $window

$controlNames = @(
    'RootPanel', 'HeaderOperatorText', 'ConfigSummaryText', 'ConfigPathText', 'GraphStatusText', 'GraphConnectButton', 'TenantInput', 'ReloadConfigButton', 'MainTabs',
    'FirstNameInput', 'LastNameInput', 'DisplayNameInput', 'DisplayNameHint', 'UsernamePreviewText', 'UsernameStatusText', 'FormatCombo', 'DomainCombo',
    'DepartmentCombo', 'LocationCombo', 'JobTitleCombo', 'UsageLocationCombo', 'OfficeValueText', 'CompanyValueText', 'AddressValueText', 'LanguageValueText',
    'ManagerInput', 'ManagerSearchButton', 'ManagerSearchStatus', 'ManagerSuggestionBorder', 'ManagerSuggestionList', 'ManagerSelectedBorder', 'ManagerSelectedText', 'ManagerClearButton',
    'LicenseEmptyText', 'LicenseListPanel', 'GroupEmptyText', 'GroupListPanel',
    'GeneratedPasswordBox', 'CopyPasswordButton', 'RegeneratePasswordButton', 'CustomPasswordCheck', 'CustomPasswordPanel', 'CustomPasswordBox', 'ConfirmPasswordBox', 'ForceChangeCheck', 'AccountEnabledCheck',
    'PlanCountsText', 'PlanStatusBorder', 'PlanStatusText', 'PlanPreviewBox', 'ReviewPlanButton',
    'LogBox', 'ConfigSummaryBox', 'ConfigRawBox', 'HelpScopesText', 'PermissionsText',
    'DryRunCheck', 'RefreshPlanButton', 'CreateUserButton', 'NextUserButton', 'OpenLogFolderButton', 'BusyBar', 'FooterStatus', 'LogPathText'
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
$logFile = Join-Path -Path $LogDirectory -ChildPath ('M365Onboarding_{0}.log' -f (Get-Date).ToString('yyyyMMdd_HHmmss'))
$script:LogFile = $logFile

$script:GraphModule = Get-Module -ListAvailable -Name 'Microsoft.Graph.Authentication' | Sort-Object Version -Descending | Select-Object -First 1
$script:GraphModuleAvailable = ($null -ne $script:GraphModule)
$graphVersionText = if ($script:GraphModuleAvailable) { [string]$script:GraphModule.Version } else { '' }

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
    $lines.Add(('  Password    : generated length {0}; require change at first sign-in = {1}' -f [int]$cfg.password.length, [bool]$cfg.password.requireChangeNextSignIn))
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
    $scopes = @(Get-OnboardRequiredScopes -Config $script:Config)
    $lines.Add('Requested when connecting:')
    $lines.Add(('  {0}' -f ($scopes -join ', ')))
    $lines.Add('')
    $lines.Add('Why each scope is needed:')
    $lines.Add('  User.Read - read the signed-in operator profile (/me).')
    $lines.Add('  User.ReadWrite.All - create users, read users, verify the created account and assign the manager.')
    $lines.Add('  Directory.Read.All - read verified domains, subscribed SKUs, group objects and directory roles used by validation.')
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
    $lines.Add('')
    $lines.Add('Not used: User.Create alone is not requested because the workflow also reads and updates users. Exchange Online permissions are not requested because mailboxes provision automatically after license assignment.')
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
    $lines.Add('Directory roles reported by Graph:')
    if (@($p.DirectoryRoles).Count -gt 0) {
        foreach ($r in @($p.DirectoryRoles)) { $lines.Add(('  - {0}' -f [string]$r)) }
    } else {
        $lines.Add('  (none reported - roles may be held via PIM eligibility, or the list could not be read)')
    }
    $lines.Add('')
    $lines.Add('Required Entra ID roles for the workflow (any equivalent custom role permissions also work):')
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
}

function Update-LicenseGroupLists {
    <# Rebuilds the license and group checkbox lists from the loaded configuration and selected keys. #>
    [CmdletBinding()]
    param()
    $script:SuppressAccessEvents = $true
    try {
        $script:LicenseListPanel.Children.Clear()
        $script:GroupListPanel.Children.Clear()
        if ($null -eq $script:Config) {
            $script:LicenseEmptyText.Visibility = [System.Windows.Visibility]::Visible
            $script:GroupEmptyText.Visibility = [System.Windows.Visibility]::Visible
            return
        }
        $licenses = @($script:Config.licenses)
        $groups = @($script:Config.groups)
        $script:LicenseEmptyText.Visibility = $(if ($licenses.Count -eq 0) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed })
        $script:GroupEmptyText.Visibility = $(if ($groups.Count -eq 0) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed })
        if ($licenses.Count -eq 0) { $script:LicenseEmptyText.Text = 'No licenses are defined in the configuration. The tool will create users without assigning licenses.' }
        if ($groups.Count -eq 0) { $script:GroupEmptyText.Text = 'No groups are defined in the configuration. The tool will create users without adding group memberships.' }

        foreach ($lic in $licenses) {
            $key = [string]$lic.key
            $cb = New-Object System.Windows.Controls.CheckBox
            $cb.Tag = $key
            $cb.Margin = New-Object System.Windows.Thickness(2, 5, 2, 5)
            $cb.VerticalContentAlignment = [System.Windows.VerticalAlignment]::Top
            $cb.HorizontalContentAlignment = [System.Windows.HorizontalAlignment]::Stretch
            $panel = New-Object System.Windows.Controls.StackPanel
            $panel.Margin = New-Object System.Windows.Thickness(8, 1, 2, 1)
            $top = New-Object System.Windows.Controls.TextBlock
            $top.Text = ('{0}  ({1})' -f [string]$lic.displayName, [string]$lic.skuPartNumber)
            $top.FontWeight = [System.Windows.FontWeights]::SemiBold
            $top.Foreground = $script:BrushNavy
            $top.TextWrapping = [System.Windows.TextWrapping]::Wrap
            $detail = New-Object System.Windows.Controls.TextBlock
            $detail.Text = Get-OnboardLicenseDetail -Config $script:Config -Sync $script:Sync -License $lic
            $detail.FontSize = 11
            $detail.Foreground = $script:BrushMuted
            $detail.TextWrapping = [System.Windows.TextWrapping]::Wrap
            $detail.Margin = New-Object System.Windows.Thickness(0, 1, 0, 0)
            [void]$panel.Children.Add($top)
            [void]$panel.Children.Add($detail)
            $cb.Content = $panel
            $cb.ToolTip = ('License key: {0} | SKU part number: {1}' -f $key, [string]$lic.skuPartNumber)
            $cb.IsChecked = $script:SelectedLicenseKeys.Contains($key)
            $cb.Add_Checked({ param($sender, $e) if ($script:SuppressAccessEvents) { return }; [void]$script:SelectedLicenseKeys.Add([string]$sender.Tag); Update-OnboardPlan })
            $cb.Add_Unchecked({ param($sender, $e) if ($script:SuppressAccessEvents) { return }; [void]$script:SelectedLicenseKeys.Remove([string]$sender.Tag); Update-OnboardPlan })
            [void]$script:LicenseListPanel.Children.Add($cb)
        }

        foreach ($grp in $groups) {
            $key = [string]$grp.key
            $cb = New-Object System.Windows.Controls.CheckBox
            $cb.Tag = $key
            $cb.Margin = New-Object System.Windows.Thickness(2, 5, 2, 5)
            $cb.VerticalContentAlignment = [System.Windows.VerticalAlignment]::Top
            $cb.HorizontalContentAlignment = [System.Windows.HorizontalAlignment]::Stretch
            $panel = New-Object System.Windows.Controls.StackPanel
            $panel.Margin = New-Object System.Windows.Thickness(8, 1, 2, 1)
            $top = New-Object System.Windows.Controls.TextBlock
            $top.Text = [string]$grp.displayName
            $top.FontWeight = [System.Windows.FontWeights]::SemiBold
            $top.Foreground = $script:BrushNavy
            $top.TextWrapping = [System.Windows.TextWrapping]::Wrap
            $detail = New-Object System.Windows.Controls.TextBlock
            $detail.Text = Get-OnboardGroupDetail -Config $script:Config -Sync $script:Sync -Group $grp
            $detail.FontSize = 11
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
        foreach ($k in @($Department.licenseKeys)) { if ($null -ne (Get-OnboardConfigLicense -Config $script:Config -Key ([string]$k))) { [void]$script:SelectedLicenseKeys.Add([string]$k) } }
        foreach ($k in @($Department.groupKeys)) { if ($null -ne (Get-OnboardConfigGroup -Config $script:Config -Key ([string]$k))) { [void]$script:SelectedGroupKeys.Add([string]$k) } }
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
        CustomPasswordValue = [string]$script:CustomPasswordBox.Password
        ConfirmPassword     = [string]$script:ConfirmPasswordBox.Password
        GeneratedPassword   = [string]$script:GeneratedPasswordBox.Text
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
    $script:CreateUserButton.IsEnabled = ($ready -and -not $busy -and -not $searching -and -not $script:QueuedUsernameCheck -and -not $script:ResetRequired)
    $script:CreateUserButton.Content = if ($script:ResetRequired) { 'User created' } elseif ($script:DryRunCheck.IsChecked -eq $true) { 'Run dry run' } else { 'Create user' }
    $script:RegeneratePasswordButton.IsEnabled = (-not $busy)
    $script:CopyPasswordButton.IsEnabled = (-not $busy -and -not [string]::IsNullOrEmpty((Get-ActivePassword)))
    $script:CustomPasswordCheck.IsEnabled = (-not $busy)
    $script:ManagerSearchButton.IsEnabled = (-not $busy)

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
      <Button x:Name="DlgOk" Content="OK" Style="{StaticResource DlgBtn}" Width="110" HorizontalAlignment="Right" IsDefault="True" IsCancel="True"/>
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
    switch ($outcome) {
        'Created' {
            Show-OnboardTextDialog -Title 'User created' -Header ('User created: {0}' -f $userText) -SubHeader 'Review the steps below. The new starter temporary password remains on the main window until you select Start next user or close the tool.' -Text $text -DialogWidth 800 -DialogHeight 650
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
            foreach ($k in $prevLicenses) { if ($null -ne (Get-OnboardConfigLicense -Config $cfg -Key ([string]$k))) { [void]$script:SelectedLicenseKeys.Add([string]$k) } }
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
        }
    } finally {
        $script:SuppressEvents = $false
    }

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
    'Get-OnboardJsonProperty', 'Test-OnboardJsonObject', 'ConvertTo-OnboardBoolean', 'ConvertTo-OnboardText', 'ConvertTo-OnboardStrictInt',
    'Write-OnboardTextFile', 'Get-OnboardErrorText', 'ConvertTo-OnboardNameToken', 'Get-OnboardUsernameCandidates',
    'Get-OnboardUsernameRequestKey', 'Test-OnboardPasswordPolicy', 'Get-OnboardRandomInt', 'New-OnboardPassword', 'Get-OnboardRequiredScopes',
    'Get-OnboardConfigDepartment', 'Get-OnboardConfigLocation', 'Get-OnboardConfigUsageLocation', 'Get-OnboardConfigLicense',
    'Get-OnboardConfigGroup', 'Get-OnboardConfigFormat', 'Get-OnboardSkuState', 'Get-OnboardTenantGroup', 'Get-OnboardLicenseDetail',
    'Get-OnboardGroupDetail', 'Get-OnboardPlan', 'Get-OnboardPlanText', 'Get-OnboardResultText', 'Get-OnboardRunSummaryText',
    'Write-OnboardLog', 'Write-OnboardLogHeader', 'Initialize-OnboardWorker', 'Get-OnboardGraphCollection', 'Resolve-OnboardTenantGroup',
    'Get-OnboardPermissionSnapshot', 'Connect-OnboardGraph', 'Disconnect-OnboardGraph', 'Search-OnboardManagers',
    'Test-OnboardExactIdentity', 'Test-OnboardUsername', 'New-OnboardStepResult', 'Get-OnboardSafeFileToken', 'Invoke-OnboardCreate'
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
    $samplePassword = New-OnboardPassword -Length ([int]$check.Config.password.length)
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
            Update-PermissionViews
            Update-LicenseGroupLists
            if ($script:Sync.GraphConnected) {
                $script:Sync.Status = 'Connected to Microsoft Graph. Tenant inventory loaded.'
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
                    'Created' { $script:Sync.Status = 'User created. Copy the temporary password before starting the next user.' }
                    'CreatedWithWarnings' { $script:Sync.Status = 'User created with follow-up failures - review the result and fix the failed steps.' }
                    'DryRun' { $script:Sync.Status = 'Dry run complete - no changes were made.' }
                    default { $script:Sync.Status = 'Onboarding failed - no user was created.' }
                }
                Update-LicenseGroupLists
                Show-OnboardResultDialog -Result $result
            }
            if ($needUsernameRecheck) { Schedule-UsernameCheck -DelayMs 200 }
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
    if ([string]::IsNullOrEmpty($activePwd)) {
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
        AccountEnabled      = [bool]$plan.AccountEnabled
        ForceChangePassword = [bool]$plan.Password.ForceChange
        CustomPassword      = [bool]$plan.Password.Custom
        Password            = $activePwd
        Confirmation        = ''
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
    $pwdLength = 16
    if ($cfg) { $pwdLength = [int]$cfg.password.length }
    $newPassword = New-OnboardPassword -Length $pwdLength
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
    } finally {
        $script:SuppressEvents = $false
    }

    $script:Sync.DryRun = $dryRunDefault
    $script:Sync.LastResult = $null
    $script:Sync.LastError = $null
    $script:ResetRequired = $false
    $script:Sync.Status = 'Ready for the next user. Department, location, job title and access selections were kept.'
    Write-OnboardLog 'INFO' 'Session' 'Form reset for the next user. Person-specific fields and secrets were cleared; department, location, job title and access selections were kept.'
    Update-OnboardPlan
    try { $null = $script:FirstNameInput.Focus() } catch { }
}

# ---------------------------------------------------------------------------------------------------
# Event wiring
# ---------------------------------------------------------------------------------------------------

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
        $length = 16
        if ($script:Config) { $length = [int]$script:Config.password.length }
        $script:GeneratedPasswordBox.Text = New-OnboardPassword -Length $length
        Write-OnboardLog 'INFO' 'Secret' 'Generated a new temporary password (value not logged).'
        $script:Sync.Status = 'A new temporary password was generated.'
        Update-OnboardPlan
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

# Generate the first temporary password using the configured length (never logged).
$initialPasswordLength = 16
$a0 = $initialConfigResult
if ($null -ne $a0 -and $a0.Ok -and $null -ne $a0.Config) { $initialPasswordLength = [int]$a0.Config.password.length }
$script:GeneratedPasswordBox.Text = New-OnboardPassword -Length $initialPasswordLength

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
        Add-Content -LiteralPath $logFile -Value $closeLine -Encoding UTF8 -ErrorAction Stop
    } catch { }
    Write-Host ('Session log: {0}' -f $logFile)
}

