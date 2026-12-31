# ===================================================================================================
# Shared Pester helpers for M365-Onboarding-GUI
# Dot-source this file inside a BeforeAll block. It loads the production functions directly from
# the application script using the PowerShell AST (nothing in the GUI is executed) and exposes
# small fixtures used by the test files. ASCII only; PowerShell 5.1+ and Pester 5+ compatible.
# ===================================================================================================

$script:AppScriptPath = Join-Path (Split-Path $PSScriptRoot -Parent) 'M365-Onboarding-GUI.ps1'
$script:SampleConfigPath = Join-Path (Split-Path $PSScriptRoot -Parent) 'onboarding.config.json'

$parseTokens = $null
$parseErrors = $null
$onboardAst = [System.Management.Automation.Language.Parser]::ParseFile($script:AppScriptPath, [ref]$parseTokens, [ref]$parseErrors)
if (@($parseErrors).Count -gt 0) {
    throw ('The application script has parse errors: {0}' -f ((@($parseErrors) | ForEach-Object { $_.Message }) -join '; '))
}
$functionDefinitions = @($onboardAst.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true))
foreach ($definition in $functionDefinitions) {
    . ([scriptblock]::Create($definition.Extent.Text))
}

# Script-scope constants normally initialised at the top of the application script.
$script:ToolName = 'Microsoft 365 User Onboarding'
$script:ToolVersion = '1.5.0'
$script:ReleaseDate = '2026-12-31'
$script:SupportedSchemaVersion = '1.0'
$script:MaxUsernameCandidateCount = 80
$script:MinPasswordLength = 8
$script:MaxPasswordLength = 256

function Read-OnboardSampleConfigRaw {
    return (Get-Content -LiteralPath $script:SampleConfigPath -Raw -Encoding UTF8)
}

function Get-OnboardSampleJsonObject {
    return ((Read-OnboardSampleConfigRaw) | ConvertFrom-Json)
}

function ConvertTo-OnboardTestConfig {
    param([Parameter(Mandatory)]$Object)
    $json = $Object | ConvertTo-Json -Depth 20
    return (ConvertTo-OnboardConfig -RawJson $json)
}

function Get-OnboardTestConfig {
    <# Returns the validation result for a copy of the sample configuration after an optional mutation. #>
    param([scriptblock]$Mutate = $null)
    $obj = Get-OnboardSampleJsonObject
    if ($null -ne $Mutate) { & $Mutate $obj }
    return (ConvertTo-OnboardTestConfig -Object $obj)
}

function Get-OnboardSampleConfig {
    $result = ConvertTo-OnboardConfig -RawJson (Read-OnboardSampleConfigRaw)
    if (-not $result.Ok) { throw ('Sample configuration is invalid: {0}' -f ($result.Errors -join '; ')) }
    return $result.Config
}

function New-OnboardFakeSync {
    <# Builds a hashtable shaped like the real shared Sync state, with a healthy fake tenant inventory. #>
    param(
        [Parameter(Mandatory)]$Config,
        [switch]$Disconnected
    )
    $scopes = @(Get-OnboardRequiredScopes -Config $Config)
    $skus = [System.Collections.Generic.List[object]]::new()
    foreach ($lic in @($Config.licenses)) {
        $skus.Add([pscustomobject]@{
                SkuPartNumber    = [string]$lic.skuPartNumber
                CapabilityStatus = 'Enabled'
                SkuIds           = @(('sku-' + [string]$lic.key))
                EnabledSeats     = 25
                Consumed         = 5
            })
    }
    $groups = [System.Collections.Generic.List[object]]::new()
    $gi = 0
    foreach ($g in @($Config.groups)) {
        $gi++
        $groups.Add([pscustomobject]@{
                Key            = [string]$g.key
                Found          = $true
                Id             = ('10000000-0000-0000-0000-{0:D12}' -f $gi)
                DisplayName    = [string]$g.displayName
                Error          = $null
                IsDynamic      = $false
                IsSynced       = $false
                IsRoleAssignable = $false
                NameMismatch   = $false
                MembershipRule = $null
                AssignedSkuPartNumbers = @()
                AssignedSkuIds = @()
            })
    }
    $tenant = [pscustomobject]@{
        Loaded           = $true
        DomainError      = $null
        Domains          = @([pscustomobject]@{ id = [string]$Config.organization.defaultDomain; name = [string]$Config.organization.defaultDomain })
        SkuError         = $null
        Skus             = @($skus)
        GroupError       = $null
        Groups           = @($groups)
        OrganizationName = [string]$Config.organization.displayName
        TenantDomain     = [string]$Config.organization.defaultDomain
        GroupAssignedSkuPartNumbers = @()
    }
    return @{
        GraphConnected = (-not $Disconnected)
        Tenant         = $tenant
        GraphScopes    = @($scopes)
        CreatedCount   = 0
        Config         = $Config
        DryRun         = $true
        Busy           = $false
        LastResult     = $null
        LastError      = $null
        Status         = 'Ready.'
        LogDirectory   = ''
        LogFile        = ''
        LogQueue       = $null
        GraphAccount   = 'ops@contoso.com'
        GraphTenantId  = 'tenant-id'
    }
}

function New-OnboardTestForm {
    <# Returns a form state hashtable matching Get-FormState that produces a valid plan against the sample config. #>
    param(
        [string]$FirstName = 'John',
        [string]$LastName = 'Doe',
        [string]$FormatId = 'flast',
        [bool]$DryRun = $true
    )
    return @{
        FirstName           = $FirstName
        LastName            = $LastName
        DisplayName         = ('{0} {1}' -f $FirstName, $LastName)
        FormatId            = $FormatId
        Domain              = 'contoso.com'
        DepartmentId        = 'it'
        LocationId          = 'hq-nyc'
        UsageLocation       = 'US'
        JobTitle            = 'IT Support Technician'
        Manager             = $null
        LicenseKeys         = @('m365-e3')
        GroupKeys           = @('all-staff', 'it-team')
        DryRun              = $DryRun
        AccountEnabled      = $true
        ForceChangePassword = $true
        CustomPassword      = $false
        CustomPasswordValue = ''
        ConfirmPassword     = ''
        GeneratedPassword   = (New-OnboardPassword -Length 16)
    }
}

function New-OnboardTestUsernameCheck {
    <# Returns a successful username-check object keyed to the supplied form. #>
    param(
        [Parameter(Mandatory)][hashtable]$Form,
        [string]$LocalPart = 'jdoe'
    )
    $domain = [string]$Form['Domain']
    if ([string]::IsNullOrWhiteSpace($domain)) { $domain = 'contoso.com' }
    $key = Get-OnboardUsernameRequestKey -FirstName ([string]$Form['FirstName']) -LastName ([string]$Form['LastName']) -FormatId ([string]$Form['FormatId']) -Domain $domain
    return [pscustomobject]@{
        Key           = $key
        Success       = $true
        LocalPart     = $LocalPart
        Upn           = ('{0}@{1}' -f $LocalPart, $domain)
        MailNickname  = $LocalPart
        FormatId      = [string]$Form['FormatId']
        FormatLabel   = 'Test format'
        Attempts      = 1
        Collisions    = @()
        Error         = $null
        CheckedAt     = (Get-Date).ToString('o')
        FirstName     = [string]$Form['FirstName']
        LastName      = [string]$Form['LastName']
        Domain        = $domain
    }
}

function New-OnboardTestSnapshotDoc {
    <# Returns an ordered permissions snapshot document (same shape as the exported snapshot) for tests. #>
    param(
        [string]$Upn = 'jdoe@contoso.com',
        [string]$MailNickname = 'jdoe',
        [string]$DisplayName = 'John Doe',
        [bool]$AccountEnabled = $true,
        [AllowEmptyCollection()][object[]]$Licenses = $null,
        [AllowEmptyCollection()][object[]]$Groups = $null,
        [object]$Manager = $null,
        [switch]$NoManager,
        [string]$ExportedAt = '2026-12-20T10:00:00.0000000+00:00',
        [string]$ToolVersion = '1.3.0'
    )
    if ($null -eq $Licenses) {
        $Licenses = @([ordered]@{ skuId = 'sku-m365-e3'; skuPartNumber = 'SPE_E3'; disabledPlans = @('SWAY') })
    }
    if ($null -eq $Groups) {
        $Groups = @([ordered]@{ id = 'group-1'; displayName = 'All Staff'; isDynamic = $false; isSynced = $false; isRoleAssignable = $false })
    }
    if ($NoManager) {
        $Manager = $null
    } elseif ($null -eq $Manager) {
        $Manager = [ordered]@{ id = 'manager-1'; displayName = 'Morgan Manager'; userPrincipalName = 'mmanager@contoso.com' }
    }
    return [ordered]@{
        Tool        = 'M365-Onboarding-GUI'
        ToolVersion = $ToolVersion
        ExportedAt  = $ExportedAt
        User        = [ordered]@{
            id                = 'snapshot-user-id'
            displayName       = $DisplayName
            userPrincipalName = $Upn
            mailNickname      = $MailNickname
            accountEnabled    = $AccountEnabled
        }
        Licenses    = @($Licenses)
        Groups      = @($Groups)
        Manager     = $Manager
    }
}

function ConvertTo-OnboardTestSnapshot {
    <# Parses a snapshot document through ConvertFrom-OnboardRestoreSnapshot and returns the Snapshot. #>
    param([Parameter(Mandatory)][object]$Doc)
    $result = ConvertFrom-OnboardRestoreSnapshot -Json ($Doc | ConvertTo-Json -Depth 12)
    if (-not $result.Ok) { throw ('Test snapshot document was rejected: {0}' -f $result.Error) }
    return $result.Snapshot
}

function New-OnboardTestSnapshotJson {
    <# Convenience wrapper returning the JSON string of New-OnboardTestSnapshotDoc. #>
    param(
        [string]$Upn = 'jdoe@contoso.com',
        [string]$MailNickname = 'jdoe',
        [string]$DisplayName = 'John Doe',
        [bool]$AccountEnabled = $true,
        [AllowEmptyCollection()][object[]]$Licenses = $null,
        [AllowEmptyCollection()][object[]]$Groups = $null,
        [object]$Manager = $null,
        [switch]$NoManager,
        [string]$ExportedAt = '2026-12-20T10:00:00.0000000+00:00'
    )
    $doc = New-OnboardTestSnapshotDoc -Upn $Upn -MailNickname $MailNickname -DisplayName $DisplayName -AccountEnabled $AccountEnabled -Licenses $Licenses -Groups $Groups -Manager $Manager -NoManager:$NoManager -ExportedAt $ExportedAt
    return ($doc | ConvertTo-Json -Depth 12)
}

function New-OnboardTestRunSummaryDoc {
    <# Returns an onboarding creation run summary document (same shape as <username>_onboarding_<date>_<time>.json) for tests. #>
    param(
        [string]$Outcome = 'Created',
        [string]$RunId = '20261230_010857-43cba0a1',
        [string]$Upn = 'jdoe@contoso.com',
        [string]$MailNickname = 'jdoe',
        [string]$DisplayName = 'John Doe',
        [string]$UserId = 'created-user-id',
        [bool]$AccountEnabled = $true,
        [AllowEmptyCollection()][object[]]$Licenses = $null,
        [AllowEmptyCollection()][object[]]$Groups = $null,
        [object]$Manager = $null,
        [switch]$NoManager,
        [switch]$NoCreatedUser,
        [string]$StartedAt = '2026-12-30T01:08:57.6039166+00:00',
        [string]$CompletedAt = '2026-12-30T01:08:59.3873956+00:00',
        [string]$ToolVersion = '1.4.0'
    )
    if ($null -eq $Licenses) {
        $Licenses = @([ordered]@{ Key = 'm365-e3'; DisplayName = 'Microsoft 365 E3'; SkuPartNumber = 'SPE_E3'; SkuId = 'sku-m365-e3'; DisabledPlans = @('SWAY') })
    }
    if ($null -eq $Groups) {
        $Groups = @([ordered]@{ Key = 'all-staff'; Id = 'group-1'; DisplayName = 'All Staff' })
    }
    if ($NoManager) {
        $Manager = $null
    } elseif ($null -eq $Manager) {
        $Manager = [ordered]@{ Id = 'manager-1'; DisplayName = 'Morgan Manager'; UserPrincipalName = 'mmanager@contoso.com' }
    }
    $request = [ordered]@{
        DisplayName       = $DisplayName
        FirstName         = 'John'
        LastName          = 'Doe'
        UserPrincipalName = $Upn
        MailNickname      = $MailNickname
        Manager           = $Manager
        Licenses          = @($Licenses)
        Groups            = @($Groups)
        AccountEnabled    = $AccountEnabled
    }
    $doc = [ordered]@{
        Tool        = 'M365-Onboarding-GUI'
        ToolVersion = $ToolVersion
        RunId       = $RunId
        StartedAt   = $StartedAt
        CompletedAt = $CompletedAt
        Outcome     = $Outcome
        Mode        = 'Live'
        Request     = $request
        Steps       = @()
        Errors      = @()
        Warnings    = @()
    }
    if (-not $NoCreatedUser) {
        $doc['CreatedUser'] = [ordered]@{
            Id                = $UserId
            DisplayName       = $DisplayName
            UserPrincipalName = $Upn
            MailNickname      = $MailNickname
        }
    }
    return $doc
}

function New-OnboardTestRunSummaryJson {
    <# Convenience wrapper returning the JSON string of New-OnboardTestRunSummaryDoc. #>
    param(
        [string]$Outcome = 'Created',
        [string]$RunId = '20261230_010857-43cba0a1',
        [string]$Upn = 'jdoe@contoso.com',
        [string]$MailNickname = 'jdoe',
        [string]$DisplayName = 'John Doe',
        [string]$UserId = 'created-user-id',
        [bool]$AccountEnabled = $true,
        [AllowEmptyCollection()][object[]]$Licenses = $null,
        [AllowEmptyCollection()][object[]]$Groups = $null,
        [object]$Manager = $null,
        [switch]$NoManager,
        [switch]$NoCreatedUser,
        [string]$StartedAt = '2026-12-30T01:08:57.6039166+00:00',
        [string]$CompletedAt = '2026-12-30T01:08:59.3873956+00:00'
    )
    $doc = New-OnboardTestRunSummaryDoc -Outcome $Outcome -RunId $RunId -Upn $Upn -MailNickname $MailNickname -DisplayName $DisplayName -UserId $UserId -AccountEnabled $AccountEnabled -Licenses $Licenses -Groups $Groups -Manager $Manager -NoManager:$NoManager -NoCreatedUser:$NoCreatedUser -StartedAt $StartedAt -CompletedAt $CompletedAt
    return ($doc | ConvertTo-Json -Depth 12)
}

function New-OnboardTestCreateRequest {
    <# Returns a worker create/dry-run request matching what Start-OnboardCreateUi sends. #>
    param(
        [string]$Password = '',
        [bool]$DryRun = $true,
        [string]$Confirmation = ''
    )
    if ([string]::IsNullOrEmpty($Password)) { $Password = New-OnboardPassword -Length 16 }
    return @{
        FirstName           = 'John'
        LastName            = 'Doe'
        DisplayName         = 'John Doe'
        LocalPart           = 'jdoe'
        Domain              = 'contoso.com'
        Upn                 = 'jdoe@contoso.com'
        JobTitle            = 'IT Support Technician'
        Department          = 'Information Technology'
        DepartmentId        = 'it'
        LocationId          = 'hq-nyc'
        UsageLocation       = 'US'
        Office              = 'New York HQ'
        Company             = 'Contoso Ltd'
        StreetAddress       = '1 Contoso Way'
        City                = 'New York'
        State               = 'NY'
        PostalCode          = '10001'
        Country             = 'United States'
        BusinessPhone       = '+1 212 555 0100'
        PreferredLanguage   = 'en-US'
        Manager             = $null
        LicenseKeys         = @('m365-e3')
        GroupKeys           = @('all-staff', 'it-team')
        DryRun              = $DryRun
        AccountEnabled      = $true
        ForceChangePassword = $true
        CustomPassword      = $false
        Password            = $Password
        Confirmation        = $Confirmation
    }
}
