# ===================================================================================================
# v1.2.0 feature tests: tenant-derived license catalog, options, Graph URI/retry handling,
# plan and result text, CSV import helpers and release artefacts (pure logic, no UI, no network)
# ===================================================================================================

Describe 'Tenant-derived license catalog' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')

        function New-TestSku {
            param(
                [Parameter(Mandatory)][string]$Part,
                [string]$Status = 'Enabled',
                [int]$Enabled = 10,
                [int]$Consumed = 2,
                [string[]]$SkuIds = @(),
                [string[]]$AppliesTo = @(),
                [string]$SkuId = ''
            )
            $o = [ordered]@{
                SkuPartNumber    = $Part
                CapabilityStatus = $Status
                EnabledSeats     = $Enabled
                Consumed         = $Consumed
                SkuIds           = @($SkuIds)
            }
            if (@($AppliesTo).Count -gt 0) { $o['AppliesTo'] = @($AppliesTo) }
            if (-not [string]::IsNullOrWhiteSpace($SkuId)) { $o['SkuId'] = $SkuId }
            return [pscustomobject]$o
        }

        function New-TestTenantSync {
            param(
                [object[]]$Skus = @(),
                [bool]$Connected = $true,
                [bool]$Loaded = $true,
                [string]$SkuError = ''
            )
            return @{
                GraphConnected = $Connected
                Tenant         = [pscustomobject]@{
                    Loaded                      = $Loaded
                    SkuError                    = $SkuError
                    Skus                        = @($Skus)
                    Groups                      = @()
                    GroupAssignedSkuPartNumbers = @()
                }
            }
        }
    }

    It 'exposes every assignable tenant SKU and maps configured entries to friendly names' {
        $config = Get-OnboardSampleConfig
        $sync = New-OnboardFakeSync -Config $config
        $sync.Tenant.Skus = @($sync.Tenant.Skus) + @(
            (New-TestSku -Part 'ENTERPRISEPACKPLUS' -SkuIds @('sku-extra-1') -Enabled 12 -Consumed 4 -AppliesTo @('User')),
            (New-TestSku -Part 'EXCHANGE_S_DESKLESS' -SkuIds @('sku-extra-2') -Enabled 5 -Consumed 0),
            (New-TestSku -Part 'TEAMS_EXPLORER' -Status 'Suspended' -SkuIds @('sku-susp') -Enabled 9 -Consumed 0)
        )

        $catalog = @(Get-OnboardAvailableLicenses -Config $config -Sync $sync)

        @($catalog).Count | Should -Be 7
        (@($catalog | ForEach-Object { $_.Key }) -join ', ') | Should -Be 'm365-e3, m365-e5, o365-e3, m365-business-premium, power-bi-pro, enterprisepackplus, exchange_s_deskless'
        @($catalog | Where-Object { $_.SkuPartNumber -eq 'TEAMS_EXPLORER' }).Count | Should -Be 0

        $byKey = @{}
        foreach ($entry in $catalog) { $byKey[[string]$entry.Key] = $entry }
        $byKey['m365-e3'].DisplayName | Should -Be 'Microsoft 365 E3'
        $byKey['m365-e3'].SkuPartNumber | Should -Be 'SPE_E3'
        $byKey['m365-e3'].SkuId | Should -Be 'sku-m365-e3'
        $byKey['m365-e3'].Assignable | Should -BeTrue
        $byKey['m365-e3'].Source | Should -Be 'tenant'

        $extra = $byKey['enterprisepackplus']
        $extra.DisplayName | Should -Be 'enterprisepackplus'
        $extra.SkuPartNumber | Should -Be 'ENTERPRISEPACKPLUS'
        $extra.SkuId | Should -Be 'sku-extra-1'
        $extra.Assignable | Should -BeTrue
        $extra.EnabledSeats | Should -Be 12
        $extra.Consumed | Should -Be 4
        $extra.Available | Should -Be 8
        $extra.Source | Should -Be 'tenant'
        $extra.Detail | Should -Match '8 of 12 seat\(s\) available'

        $second = $byKey['exchange_s_deskless']
        $second.DisplayName | Should -Be 'exchange_s_deskless'
        $second.SkuId | Should -Be 'sku-extra-2'
        $second.Detail | Should -Match '5 of 5 seat\(s\) available'

        (Get-OnboardCatalogLicense -Catalog $catalog -Key 'M365-E3').Key | Should -Be 'm365-e3'
        Get-OnboardCatalogLicense -Catalog $catalog -Key 'does-not-exist' | Should -BeNullOrEmpty
    }

    It 'aggregates duplicate SKUs and explains disabled, non-user, id-less and missing entries' {
        $config = [pscustomobject]@{
            licenses = @(
                [pscustomobject]@{ key = 'agg'; displayName = 'Aggregate Plan'; skuPartNumber = 'AGG_SKU'; disabledPlans = @('p1', ' ') },
                [pscustomobject]@{ key = 'disabled'; displayName = 'Disabled Plan'; skuPartNumber = 'DIS_SKU'; disabledPlans = @() },
                [pscustomobject]@{ key = 'group-only'; displayName = 'Group Only'; skuPartNumber = 'GROUPONLY_SKU'; disabledPlans = @() },
                [pscustomobject]@{ key = 'no-id'; displayName = 'No Id'; skuPartNumber = 'NOID_SKU'; disabledPlans = @() },
                [pscustomobject]@{ key = 'missing'; displayName = 'Missing Plan'; skuPartNumber = 'MISSING_SKU'; disabledPlans = @() },
                [pscustomobject]@{ key = 'legacy'; displayName = 'Legacy Id'; skuPartNumber = 'LEGACY_SKU'; disabledPlans = @() },
                [pscustomobject]@{ key = 'mixed'; displayName = 'Mixed Applicability'; skuPartNumber = 'MIXED_SKU'; disabledPlans = @() }
            )
        }
        $sync = New-TestTenantSync -Skus @(
            (New-TestSku -Part 'AGG_SKU' -SkuIds @('sku-a') -Enabled 10 -Consumed 2 -AppliesTo @('User')),
            (New-TestSku -Part 'AGG_SKU' -SkuIds @('sku-a', 'sku-b') -Enabled 5 -Consumed 5 -AppliesTo @('User')),
            (New-TestSku -Part 'DIS_SKU' -Status 'Suspended' -SkuIds @('sku-d') -Enabled 50 -Consumed 0),
            (New-TestSku -Part 'GROUPONLY_SKU' -SkuIds @('sku-g') -AppliesTo @('Group')),
            (New-TestSku -Part 'NOID_SKU' -SkuIds @() -AppliesTo @('User')),
            (New-TestSku -Part 'LEGACY_SKU' -SkuIds @() -SkuId 'sku-legacy'),
            (New-TestSku -Part 'MIXED_SKU' -SkuIds @('sku-m') -AppliesTo @('Group')),
            (New-TestSku -Part 'MIXED_SKU' -SkuIds @('sku-m') -AppliesTo @('User')),
            (New-TestSku -Part 'UNCONFIGURED_DISABLED' -Status 'Suspended' -SkuIds @('sku-u'))
        )

        $catalog = @(Get-OnboardAvailableLicenses -Config $config -Sync $sync)
        @($catalog).Count | Should -Be 7
        @($catalog | Where-Object { $_.SkuPartNumber -eq 'UNCONFIGURED_DISABLED' }).Count | Should -Be 0

        $byKey = @{}
        foreach ($entry in $catalog) { $byKey[[string]$entry.Key] = $entry }

        $agg = $byKey['agg']
        $agg.Assignable | Should -BeTrue
        $agg.EnabledSeats | Should -Be 15
        $agg.Consumed | Should -Be 7
        $agg.Available | Should -Be 8
        $agg.SkuId | Should -Be 'sku-a'
        @($agg.DisabledPlans) | Should -Be @('p1')
        $agg.Source | Should -Be 'tenant'
        $agg.Detail | Should -Be '8 of 15 seat(s) available | 1 disabled plan(s)'

        $disabled = $byKey['disabled']
        $disabled.Assignable | Should -BeFalse
        $disabled.Available | Should -Be 0
        $disabled.SkuId | Should -Be ''
        $disabled.Source | Should -Be 'config'
        $disabled.Detail | Should -Match 'SKU DIS_SKU is present but not enabled \(status: Suspended\)'

        $groupOnly = $byKey['group-only']
        $groupOnly.Assignable | Should -BeFalse
        $groupOnly.Detail | Should -Match 'not available for user assignment \(AppliesTo does not include User\)'

        $noId = $byKey['no-id']
        $noId.Assignable | Should -BeFalse
        $noId.SkuId | Should -Be ''
        $noId.Detail | Should -Match 'does not have an assignable SKU id in the tenant'

        $missing = $byKey['missing']
        $missing.Assignable | Should -BeFalse
        $missing.Detail | Should -Match 'SKU MISSING_SKU was not found in the tenant'

        $byKey['legacy'].Assignable | Should -BeTrue
        $byKey['legacy'].SkuId | Should -Be 'sku-legacy'
        $byKey['mixed'].Assignable | Should -BeTrue
    }

    It 'handles missing inventory and key collisions without throwing' {
        $config = [pscustomobject]@{
            licenses = @(
                [pscustomobject]@{ key = 'aad_premium'; displayName = 'Occupied Key'; skuPartNumber = 'NOT_IN_TENANT'; disabledPlans = @() },
                [pscustomobject]@{ key = 'aad_premium-2'; displayName = 'Occupied Key Two'; skuPartNumber = 'ALSO_MISSING'; disabledPlans = @() }
            )
        }
        $sync = New-TestTenantSync -Skus @((New-TestSku -Part 'AAD_PREMIUM' -SkuIds @('sku-aad') -Enabled 4 -Consumed 1))

        $catalog = @(Get-OnboardAvailableLicenses -Config $config -Sync $sync)
        @($catalog).Count | Should -Be 3
        $catalog[2].Key | Should -Be 'aad_premium-3'
        $catalog[2].SkuPartNumber | Should -Be 'AAD_PREMIUM'
        $catalog[2].SkuId | Should -Be 'sku-aad'
        $catalog[2].Assignable | Should -BeTrue

        $noConfig = @(Get-OnboardAvailableLicenses -Config $null -Sync $sync)
        @($noConfig).Count | Should -Be 1
        $noConfig[0].Key | Should -Be 'aad_premium'

        $disconnected = @(Get-OnboardAvailableLicenses -Config $config -Sync (New-TestTenantSync -Connected $false))
        @($disconnected).Count | Should -Be 2
        $disconnected[0].Assignable | Should -BeFalse
        $disconnected[0].Detail | Should -Match 'Connect to Microsoft Graph'

        $unloaded = @(Get-OnboardAvailableLicenses -Config $config -Sync (New-TestTenantSync -Loaded $false))
        $unloaded[0].Assignable | Should -BeFalse
        $unloaded[0].Detail | Should -Match 'Tenant inventory is not loaded'

        $skuError = @(Get-OnboardAvailableLicenses -Config $config -Sync (New-TestTenantSync -SkuError 'Graph 503'))
        $skuError[0].Detail | Should -Match 'License inventory unavailable: Graph 503'

        $noSync = @(Get-OnboardAvailableLicenses -Config $config -Sync $null)
        @($noSync).Count | Should -Be 2
        $noSync[0].Detail | Should -Match 'Tenant inventory is not available'
    }

    It 'resolves department defaults from license keys and SKU part numbers' {
        $config = Get-OnboardSampleConfig
        $sync = New-OnboardFakeSync -Config $config
        $sync.Tenant.Skus = @($sync.Tenant.Skus) + @((New-TestSku -Part 'AAD_PREMIUM' -SkuIds @('sku-aad')))
        $catalog = @(Get-OnboardAvailableLicenses -Config $config -Sync $sync)

        $dept = [pscustomobject]@{
            licenseKeys             = @('m365-e3', 'M365-E3', '')
            licenseSkuPartNumbers   = @('power_bi_pro', 'SPE_E3', 'AAD_PREMIUM', 'NOT_PRESENT')
        }
        $keys = @(Get-OnboardDepartmentLicenseKeys -Department $dept -Catalog $catalog)
        ($keys -join ', ') | Should -Be 'm365-e3, power-bi-pro, aad_premium'

        $skuOnly = [pscustomobject]@{ licenseKeys = @(); licenseSkuPartNumbers = @('SPE_E3') }
        (@(Get-OnboardDepartmentLicenseKeys -Department $skuOnly -Catalog $catalog) -join ', ') | Should -Be 'm365-e3'

        @(Get-OnboardDepartmentLicenseKeys -Department $null -Catalog $catalog).Count | Should -Be 0

        $cfgNoPbi = Get-OnboardTestConfig {
            param($c)
            $c.licenses = @($c.licenses | Where-Object { $_.key -ne 'power-bi-pro' })
            foreach ($d in $c.departments) {
                $d.licenseKeys = @($d.licenseKeys | Where-Object { $_ -ne 'power-bi-pro' })
            }
        }
        $cfgNoPbi.Ok | Should -Be $true
        $syncNoPbi = New-OnboardFakeSync -Config $cfgNoPbi.Config
        $syncNoPbi.Tenant.Skus = @($syncNoPbi.Tenant.Skus) + @((New-TestSku -Part 'POWER_BI_PRO' -SkuIds @('sku-pbi-tenant')))
        $catalogNoPbi = @(Get-OnboardAvailableLicenses -Config $cfgNoPbi.Config -Sync $syncNoPbi)
        $onlyMissing = [pscustomobject]@{ licenseKeys = @(); licenseSkuPartNumbers = @('POWER_BI_PRO', 'NOT_PRESENT') }
        (@(Get-OnboardDepartmentLicenseKeys -Department $onlyMissing -Catalog $catalogNoPbi) -join ', ') | Should -Be 'power_bi_pro'
        @(Get-OnboardDepartmentLicenseKeys -Department $onlyMissing -Catalog $catalog).Count | Should -Be 1
    }
}

Describe 'v1.2.0 configuration options' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
    }

    It 'ships documented defaults for the new feature options' {
        $cfg = Get-OnboardSampleConfig
        $cfg.options.temporaryAccessPass.enabled | Should -BeTrue
        $cfg.options.temporaryAccessPass.defaultLifetimeMinutes | Should -Be 60
        $cfg.options.temporaryAccessPass.defaultOneTimeUse | Should -BeTrue
        $cfg.options.lifecycle.enabled | Should -BeTrue
        $cfg.options.retry.maxAttempts | Should -Be 4
        $cfg.options.retry.baseDelayMs | Should -Be 500
        $cfg.options.retry.maxDelayMs | Should -Be 30000
        $cfg.options.copyAccess.enabled | Should -BeTrue
        @($cfg.options.copyAccess.excludeGroupKeys).Count | Should -Be 0
        $cfg.options.approval.requireTicket | Should -BeFalse
        $cfg.options.approval.webhook.enabled | Should -BeFalse
        $cfg.options.approval.webhook.url | Should -Be ''
        $cfg.options.approval.webhook.timeoutSeconds | Should -Be 10
        $cfg.options.approval.webhook.blockOnFailure | Should -BeFalse
        $cfg.options.approval.webhook.includePlan | Should -BeTrue
    }

    It 'fills the same defaults when the new option blocks are omitted' {
        $res = Get-OnboardTestConfig { param($c) $c.options = [pscustomobject]@{} }
        $res.Ok | Should -Be $true
        $o = $res.Config.options
        $o.temporaryAccessPass.enabled | Should -BeTrue
        $o.temporaryAccessPass.defaultLifetimeMinutes | Should -Be 60
        $o.temporaryAccessPass.defaultOneTimeUse | Should -BeTrue
        $o.lifecycle.enabled | Should -BeTrue
        $o.retry.maxAttempts | Should -Be 4
        $o.retry.baseDelayMs | Should -Be 500
        $o.retry.maxDelayMs | Should -Be 30000
        $o.copyAccess.enabled | Should -BeTrue
        @($o.copyAccess.excludeGroupKeys).Count | Should -Be 0
        $o.approval.requireTicket | Should -BeFalse
        $o.approval.webhook.enabled | Should -BeFalse
        $o.approval.webhook.timeoutSeconds | Should -Be 10
        $o.approval.webhook.blockOnFailure | Should -BeFalse
        $o.approval.webhook.includePlan | Should -BeTrue
    }

    It 'rejects invalid temporary access pass and lifecycle option shapes' {
        $tapLow = Get-OnboardTestConfig { param($c) $c.options.temporaryAccessPass.defaultLifetimeMinutes = 9 }
        $tapLow.Ok | Should -BeFalse
        ($tapLow.Errors -join ' ') | Should -Match 'options\.temporaryAccessPass\.defaultLifetimeMinutes must be an integer between 10 and 480'

        $tapHigh = Get-OnboardTestConfig { param($c) $c.options.temporaryAccessPass.defaultLifetimeMinutes = 481 }
        $tapHigh.Ok | Should -BeFalse
        ($tapHigh.Errors -join ' ') | Should -Match 'between 10 and 480'

        $tapText = Get-OnboardTestConfig { param($c) $c.options.temporaryAccessPass.defaultLifetimeMinutes = 'soon' }
        $tapText.Ok | Should -BeFalse
        ($tapText.Errors -join ' ') | Should -Match 'between 10 and 480'

        $tapShape = Get-OnboardTestConfig { param($c) $c.options.temporaryAccessPass = 'yes' }
        $tapShape.Ok | Should -BeFalse
        ($tapShape.Errors -join ' ') | Should -Match 'options\.temporaryAccessPass must be a JSON object'

        $lifeShape = Get-OnboardTestConfig { param($c) $c.options.lifecycle = 'on' }
        $lifeShape.Ok | Should -BeFalse
        ($lifeShape.Errors -join ' ') | Should -Match 'options\.lifecycle must be a JSON object'
    }

    It 'rejects out-of-range retry settings and normalises maxDelayMs to baseDelayMs' {
        $badAttempts = Get-OnboardTestConfig { param($c) $c.options.retry.maxAttempts = 11 }
        $badAttempts.Ok | Should -BeFalse
        ($badAttempts.Errors -join ' ') | Should -Match 'options\.retry\.maxAttempts must be an integer between 1 and 10'

        $badBase = Get-OnboardTestConfig { param($c) $c.options.retry.baseDelayMs = -1 }
        $badBase.Ok | Should -BeFalse
        ($badBase.Errors -join ' ') | Should -Match 'options\.retry\.baseDelayMs must be an integer between 0 and 60000'

        $badMax = Get-OnboardTestConfig { param($c) $c.options.retry.maxDelayMs = 300001 }
        $badMax.Ok | Should -BeFalse
        ($badMax.Errors -join ' ') | Should -Match 'options\.retry\.maxDelayMs must be an integer between 0 and 300000'

        $normalised = Get-OnboardTestConfig {
            param($c)
            $c.options.retry.baseDelayMs = 1000
            $c.options.retry.maxDelayMs = 100
        }
        $normalised.Ok | Should -BeTrue
        $normalised.Config.options.retry.maxDelayMs | Should -Be 1000
    }

    It 'validates copy access exclusions and approval webhook settings' {
        $badCopy = Get-OnboardTestConfig { param($c) $c.options.copyAccess.excludeGroupKeys = @('not-a-group') }
        $badCopy.Ok | Should -BeFalse
        ($badCopy.Errors -join ' ') | Should -Match "options\.copyAccess\.excludeGroupKeys references unknown group key 'not-a-group'"

        $goodCopy = Get-OnboardTestConfig { param($c) $c.options.copyAccess.enabled = $false; $c.options.copyAccess.excludeGroupKeys = @('all-staff') }
        $goodCopy.Ok | Should -BeTrue
        $goodCopy.Config.options.copyAccess.enabled | Should -BeFalse
        @($goodCopy.Config.options.copyAccess.excludeGroupKeys) | Should -Be @('all-staff')

        $noUrl = Get-OnboardTestConfig { param($c) $c.options.approval.webhook.enabled = $true; $c.options.approval.webhook.url = '' }
        $noUrl.Ok | Should -BeFalse
        ($noUrl.Errors -join ' ') | Should -Match 'options\.approval\.webhook\.url must be an absolute http\(s\) URL when the webhook is enabled'

        $badUrl = Get-OnboardTestConfig { param($c) $c.options.approval.webhook.enabled = $true; $c.options.approval.webhook.url = 'ftp://hooks.example' }
        $badUrl.Ok | Should -BeFalse
        ($badUrl.Errors -join ' ') | Should -Match 'must be an absolute http\(s\) URL'

        $badUrlOff = Get-OnboardTestConfig { param($c) $c.options.approval.webhook.url = 'not a url' }
        $badUrlOff.Ok | Should -BeFalse
        ($badUrlOff.Errors -join ' ') | Should -Match 'must be an absolute http\(s\) URL when present'

        $badTimeout = Get-OnboardTestConfig { param($c) $c.options.approval.webhook.timeoutSeconds = 61 }
        $badTimeout.Ok | Should -BeFalse
        ($badTimeout.Errors -join ' ') | Should -Match 'options\.approval\.webhook\.timeoutSeconds must be an integer between 1 and 60'

        $goodHook = Get-OnboardTestConfig {
            param($c)
            $c.options.approval.requireTicket = $true
            $c.options.approval.webhook.enabled = $true
            $c.options.approval.webhook.url = 'https://hooks.contoso.example/onboarding'
            $c.options.approval.webhook.timeoutSeconds = 20
            $c.options.approval.webhook.blockOnFailure = $true
            $c.options.approval.webhook.includePlan = $false
        }
        $goodHook.Ok | Should -BeTrue
        $goodHook.Config.options.approval.requireTicket | Should -BeTrue
        $goodHook.Config.options.approval.webhook.enabled | Should -BeTrue
        $goodHook.Config.options.approval.webhook.timeoutSeconds | Should -Be 20
        $goodHook.Config.options.approval.webhook.blockOnFailure | Should -BeTrue
        $goodHook.Config.options.approval.webhook.includePlan | Should -BeFalse
    }

    It 'keeps the schema, VERSION and CSV template in step with the current release' {
        $root = Split-Path $PSScriptRoot -Parent
        (Get-Content -LiteralPath (Join-Path $root 'VERSION') -Raw).Trim() | Should -Be '1.5.0'

        $schema = Get-Content -LiteralPath (Join-Path $root 'onboarding-config.schema.json') -Raw | ConvertFrom-Json
        $optionNames = @($schema.properties.options.properties.PSObject.Properties.Name)
        foreach ($name in @('temporaryAccessPass', 'lifecycle', 'retry', 'copyAccess', 'approval')) {
            $optionNames | Should -Contain $name
        }
        @($schema.properties.options.properties.retry.properties.PSObject.Properties.Name) | Should -Contain 'maxAttempts'
        @($schema.properties.options.properties.retry.properties.PSObject.Properties.Name) | Should -Contain 'baseDelayMs'
        @($schema.properties.options.properties.retry.properties.PSObject.Properties.Name) | Should -Contain 'maxDelayMs'
        @($schema.properties.options.properties.approval.properties.PSObject.Properties.Name) | Should -Contain 'webhook'
        @($schema.properties.licenses.PSObject.Properties.Name) | Should -Not -BeNullOrEmpty

        $rows = @(Import-Csv -Path (Join-Path $root 'onboarding-template.csv'))
        @($rows).Count | Should -BeGreaterThan 0
        $cols = @($rows[0].PSObject.Properties.Name)
        foreach ($c in @('FirstName', 'LastName', 'DepartmentId', 'LocationId', 'JobTitle', 'LicenseKeys', 'GroupKeys', 'UseTemporaryAccessPass', 'TicketReference', 'CopyAccessFromUpn', 'EmployeeHireDate')) {
            $cols | Should -Contain $c
        }
        $rows[0].FirstName | Should -Be 'Alex'
    }
}

Describe 'Graph URI normalisation and retry advice' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')

        function New-TestGraphErrorRecord {
            param(
                [string]$Message = 'Graph call failed',
                [string]$Details = '',
                [hashtable]$Data = @{}
            )
            $ex = [System.Exception]::new($Message)
            foreach ($k in @($Data.Keys)) { $ex.Data[$k] = $Data[$k] }
            $rec = [System.Management.Automation.ErrorRecord]::new($ex, 'GraphError', [System.Management.Automation.ErrorCategory]::NotSpecified, $null)
            if (-not [string]::IsNullOrWhiteSpace($Details)) {
                $rec.ErrorDetails = [System.Management.Automation.ErrorDetails]::new($Details)
            }
            return $rec
        }
    }

    It 'normalises relative and unversioned paths to the expected URL for <In>' -TestCases @(
        @{ In = '/me'; Out = 'https://graph.microsoft.com/v1.0/me' }
        @{ In = 'me'; Out = 'https://graph.microsoft.com/v1.0/me' }
        @{ In = 'users?$select=id'; Out = 'https://graph.microsoft.com/v1.0/users?$select=id' }
        @{ In = '/v1.0/me'; Out = 'https://graph.microsoft.com/v1.0/me' }
        @{ In = 'v1.0/me'; Out = 'https://graph.microsoft.com/v1.0/me' }
        @{ In = '/beta/me'; Out = 'https://graph.microsoft.com/beta/me' }
        @{ In = 'beta/users?$top=1'; Out = 'https://graph.microsoft.com/beta/users?$top=1' }
        @{ In = '/v1.0'; Out = 'https://graph.microsoft.com/v1.0' }
        @{ In = 'https://graph.microsoft.com/me'; Out = 'https://graph.microsoft.com/v1.0/me' }
        @{ In = 'https://graph.microsoft.com/me?$select=id'; Out = 'https://graph.microsoft.com/v1.0/me?$select=id' }
        @{ In = 'https://graph.microsoft.com/v1.0/users?$select=id'; Out = 'https://graph.microsoft.com/v1.0/users?$select=id' }
        @{ In = 'https://graph.microsoft.com/beta/me'; Out = 'https://graph.microsoft.com/beta/me' }
        @{ In = 'https://graph.microsoft.com/beta'; Out = 'https://graph.microsoft.com/beta' }
        @{ In = 'https://graph.microsoft.com/'; Out = 'https://graph.microsoft.com/v1.0' }
        @{ In = 'https://graph.microsoft.com'; Out = 'https://graph.microsoft.com/v1.0' }
        @{ In = '  /users?$filter=x  '; Out = 'https://graph.microsoft.com/v1.0/users?$filter=x' }
    ) {
        param($In, $Out)
        Resolve-OnboardGraphUri -Uri $In | Should -Be $Out
    }

    It 'rejects an empty Graph request URI' {
        { Resolve-OnboardGraphUri -Uri '' } | Should -Throw '*A Microsoft Graph request URI is required*'
        { Resolve-OnboardGraphUri -Uri '   ' } | Should -Throw '*A Microsoft Graph request URI is required*'
    }

    It 'reads status, Graph error code and Retry-After from exception data and details' {
        $rec = New-TestGraphErrorRecord -Message '429 (Too Many Requests)' -Details '{"error":{"code":"TooManyRequests","message":"Too many requests"}}' -Data @{ HttpStatus = 429; RetryAfterSeconds = '2' }
        $advice = Get-OnboardGraphRetryAdvice -ErrorRecord $rec
        $advice.Retryable | Should -BeTrue
        $advice.HttpStatus | Should -Be 429
        $advice.Code | Should -Be 'TooManyRequests'
        $advice.RetryAfterMs | Should -Be 2000

        $bodyOnly = New-TestGraphErrorRecord -Message 'Throttled' -Details '{"error":{"code":"TooManyRequests","message":"Too many requests","retryAfterSeconds":3}}'
        $a2 = Get-OnboardGraphRetryAdvice -ErrorRecord $bodyOnly
        $a2.Retryable | Should -BeTrue
        $a2.Code | Should -Be 'TooManyRequests'
        $a2.RetryAfterMs | Should -Be 3000

        $msgOnly = New-TestGraphErrorRecord -Message 'Response status code does not indicate success: 503 (Service Unavailable).'
        $a3 = Get-OnboardGraphRetryAdvice -ErrorRecord $msgOnly
        $a3.Retryable | Should -BeTrue
        $a3.HttpStatus | Should -Be 503
        $a3.RetryAfterMs | Should -Be -1

        $msData = New-TestGraphErrorRecord -Message 'Too many requests' -Details '{"error":{"code":"TooManyRequests"}}' -Data @{ RetryAfterMs = '1500' }
        (Get-OnboardGraphRetryAdvice -ErrorRecord $msData).RetryAfterMs | Should -Be 1500
    }

    It 'marks transient HTTP statuses and error codes as retryable and permanent failures as not retryable' -TestCases @(
        @{ Status = 408; Retryable = $true }
        @{ Status = 425; Retryable = $true }
        @{ Status = 429; Retryable = $true }
        @{ Status = 500; Retryable = $true }
        @{ Status = 502; Retryable = $true }
        @{ Status = 503; Retryable = $true }
        @{ Status = 504; Retryable = $true }
        @{ Status = 400; Retryable = $false }
        @{ Status = 401; Retryable = $false }
        @{ Status = 403; Retryable = $false }
        @{ Status = 404; Retryable = $false }
        @{ Status = 409; Retryable = $false }
    ) {
        param($Status, $Retryable)
        $rec = New-TestGraphErrorRecord -Message 'Request failed' -Data @{ HttpStatus = $Status }
        $advice = Get-OnboardGraphRetryAdvice -ErrorRecord $rec
        $advice.HttpStatus | Should -Be $Status
        $advice.Retryable | Should -Be $Retryable
    }

    It 'uses error codes when no HTTP status is present and handles empty input' {
        $throttled = New-TestGraphErrorRecord -Message 'Service unavailable' -Details '{"error":{"code":"ServiceUnavailable","message":"Try later"}}'
        $a1 = Get-OnboardGraphRetryAdvice -ErrorRecord $throttled
        $a1.Retryable | Should -BeTrue
        $a1.Code | Should -Be 'ServiceUnavailable'

        $denied = New-TestGraphErrorRecord -Message 'Forbidden' -Details '{"error":{"code":"Authorization_RequestDenied","message":"Insufficient privileges"}}'
        $a2 = Get-OnboardGraphRetryAdvice -ErrorRecord $denied
        $a2.Retryable | Should -BeFalse
        $a2.Code | Should -Be 'Authorization_RequestDenied'
        $a2.RetryAfterMs | Should -Be -1

        $empty = Get-OnboardGraphRetryAdvice -ErrorRecord $null
        $empty.Retryable | Should -BeFalse
        $empty.HttpStatus | Should -Be 0
        $empty.RetryAfterMs | Should -Be -1
        $empty.Code | Should -Be ''
    }
}

Describe 'Plan and result text for v1.2.0 features' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
    }

    BeforeEach {
        $script:Config = Get-OnboardSampleConfig
        $script:Sync = New-OnboardFakeSync -Config $script:Config
        $script:Form = New-OnboardTestForm
    }

    It 'builds a ready plan with TAP, lifecycle attributes, copy access and a ticket reference' {
        $form = $script:Form
        $form.UseTemporaryAccessPass = $true
        $form.TemporaryAccessPassLifetimeMinutes = '45'
        $form.TemporaryAccessPassOneTimeUse = $false
        $form.EmployeeId = 'EMP-1001'
        $form.EmployeeType = 'Employee'
        $form.EmployeeHireDate = '2026-01-06'
        $form.EmployeeLeaveDateTime = '2026-06-30T12:00:00Z'
        $form.MobilePhone = '+44 20 7946 0000'
        $form.OtherMails = 'alex.personal@example.com; second@example.com'
        $form.ShowInAddressList = $false
        $form.TicketReference = 'CHG-1001'
        $form.CopyAccessFromUpn = 'Copy.Source@Contoso.com'
        $check = New-OnboardTestUsernameCheck -Form $form

        $plan = Get-OnboardPlan -Form $form -Config $script:Config -Sync $script:Sync -UsernameCheck $check

        $plan.Ready | Should -BeTrue
        @($plan.Errors).Count | Should -Be 0
        $plan.UseTemporaryAccessPass | Should -BeTrue
        $plan.Password.UseTemporaryAccessPass | Should -BeTrue
        $plan.Password.ForceChange | Should -BeFalse
        $plan.TemporaryAccessPass.Enabled | Should -BeTrue
        $plan.TemporaryAccessPass.LifetimeMinutes | Should -Be 45
        $plan.TemporaryAccessPass.OneTimeUse | Should -BeFalse
        $plan.TemporaryAccessPass.Detail | Should -Be 'Lifetime 45 min, reusable until expiry'
        $plan.Lifecycle.Enabled | Should -BeTrue
        $plan.Lifecycle.Attributes.employeeId | Should -Be 'EMP-1001'
        $plan.Lifecycle.Attributes.employeeType | Should -Be 'Employee'
        $plan.Lifecycle.Attributes.employeeHireDate | Should -Be '2026-01-06T00:00:00Z'
        $plan.Lifecycle.Attributes.employeeLeaveDateTime | Should -Be '2026-06-30T12:00:00Z'
        $plan.Lifecycle.Attributes.mobilePhone | Should -Be '+44 20 7946 0000'
        @($plan.Lifecycle.Attributes.otherMails).Count | Should -Be 2
        $plan.Lifecycle.Attributes.showInAddressList | Should -BeFalse
        $plan.TicketReference | Should -Be 'CHG-1001'
        $plan.ApprovalRequired | Should -BeFalse
        $plan.CopyAccessFromUpn | Should -Be 'copy.source@contoso.com'

        $warnings = ($plan.Warnings -join ' | ')
        $warnings | Should -Match 'hidden from the global address list'
        $warnings | Should -Not -Match 'Dry run only'

        $steps = (@($plan.Steps) -join ' | ')
        $steps | Should -Match 'Write lifecycle attributes \(employeeId, employeeType, mobilePhone, employeeHireDate, employeeLeaveDateTime, otherMails, showInAddressList\)'
        $steps | Should -Match 'Copy access from colleague copy\.source@contoso\.com \(read group memberships and licenses at run time\)'
        $steps | Should -Match 'Create a Temporary Access Pass for jdoe@contoso\.com \(lifetime 45 min, reusable until expiry\)'

        $text = Get-OnboardPlanText -Plan $plan
        $text | Should -Match 'Temp access pass: Yes - Lifetime 45 min, reusable until expiry'
        $text | Should -Match 'Copy access from: copy\.source@contoso\.com'
        $text | Should -Match 'Approval ticket: CHG-1001'
        $text | Should -Match 'Lifecycle\s*: employeeId=EMP-1001; employeeType=Employee; employeeHireDate=2026-01-06T00:00:00Z'
        $text | Should -Match 'Sign-in method : Temporary Access Pass \(no password is created\)'
        $text | Should -Match 'ACCOUNT AND MODE'
    }

    It 'adds blocking plan errors for TAP, lifecycle, ticket and copy access problems' {
        $tapOffCfg = Get-OnboardTestConfig { param($c) $c.options.temporaryAccessPass.enabled = $false }
        $tapOffCfg.Ok | Should -Be $true
        $form = $script:Form
        $form.UseTemporaryAccessPass = $true
        $plan = Get-OnboardPlan -Form $form -Config $tapOffCfg.Config -Sync (New-OnboardFakeSync -Config $tapOffCfg.Config) -UsernameCheck (New-OnboardTestUsernameCheck -Form $form)
        $plan.Ready | Should -BeFalse
        ($plan.Errors -join ' ') | Should -Match 'Temporary Access Pass is disabled by options\.temporaryAccessPass\.enabled\.'
        $plan.TemporaryAccessPass.Requested | Should -BeTrue
        $plan.TemporaryAccessPass.Enabled | Should -BeFalse
        (Get-OnboardPlanText -Plan $plan) | Should -Match 'Requested but unavailable - Disabled by options\.temporaryAccessPass\.enabled'

        $form = New-OnboardTestForm
        $form.UseTemporaryAccessPass = $true
        $form.TemporaryAccessPassLifetimeMinutes = '5'
        $planLow = Get-OnboardPlan -Form $form -Config $script:Config -Sync $script:Sync -UsernameCheck (New-OnboardTestUsernameCheck -Form $form)
        $planLow.Ready | Should -BeFalse
        ($planLow.Errors -join ' ') | Should -Match 'Temporary Access Pass lifetime must be between 10 and 480 minutes\.'

        $form = New-OnboardTestForm
        $form.UseTemporaryAccessPass = $true
        $form.TemporaryAccessPassLifetimeMinutes = 'soon'
        $planText = Get-OnboardPlan -Form $form -Config $script:Config -Sync $script:Sync -UsernameCheck (New-OnboardTestUsernameCheck -Form $form)
        $planText.Ready | Should -BeFalse
        ($planText.Errors -join ' ') | Should -Match 'Temporary Access Pass lifetime must be a whole number of minutes\.'

        $form = New-OnboardTestForm
        $form.EmployeeHireDate = 'not-a-date'
        $form.EmployeeId = ('E' * 129)
        $form.OtherMails = 'ok@example.com; not-an-email'
        $planLife = Get-OnboardPlan -Form $form -Config $script:Config -Sync $script:Sync -UsernameCheck (New-OnboardTestUsernameCheck -Form $form)
        $planLife.Ready | Should -BeFalse
        $lifeErrors = ($planLife.Errors -join ' ')
        $lifeErrors | Should -Match 'Employee hire date: "not-a-date" is not a valid date'
        $lifeErrors | Should -Match 'Employee ID must be 128 characters or fewer'
        $lifeErrors | Should -Match 'Other email address\(es\) are not valid: not-an-email'
    }

    It 'enforces ticket and copy access rules and skips lifecycle attributes when disabled' {
        $ticketCfg = Get-OnboardTestConfig { param($c) $c.options.approval.requireTicket = $true }
        $ticketCfg.Ok | Should -Be $true
        $form = $script:Form
        $planMissing = Get-OnboardPlan -Form $form -Config $ticketCfg.Config -Sync (New-OnboardFakeSync -Config $ticketCfg.Config) -UsernameCheck (New-OnboardTestUsernameCheck -Form $form)
        $planMissing.Ready | Should -BeFalse
        ($planMissing.Errors -join ' ') | Should -Match 'Enter an approval ticket reference \(options\.approval\.requireTicket is true\)\.'
        $planMissing.ApprovalRequired | Should -BeTrue

        $form = New-OnboardTestForm
        $form.TicketReference = 'CHG-77'
        $planWithTicket = Get-OnboardPlan -Form $form -Config $ticketCfg.Config -Sync (New-OnboardFakeSync -Config $ticketCfg.Config) -UsernameCheck (New-OnboardTestUsernameCheck -Form $form)
        $planWithTicket.Ready | Should -BeTrue
        (Get-OnboardPlanText -Plan $planWithTicket) | Should -Match 'Approval ticket: CHG-77'

        $copyOffCfg = Get-OnboardTestConfig { param($c) $c.options.copyAccess.enabled = $false }
        $copyOffCfg.Ok | Should -Be $true
        $form = New-OnboardTestForm
        $form.CopyAccessFromUpn = 'copy.source@contoso.com'
        $planCopyOff = Get-OnboardPlan -Form $form -Config $copyOffCfg.Config -Sync (New-OnboardFakeSync -Config $copyOffCfg.Config) -UsernameCheck (New-OnboardTestUsernameCheck -Form $form)
        $planCopyOff.Ready | Should -BeFalse
        ($planCopyOff.Errors -join ' ') | Should -Match 'Copy access is disabled by options\.copyAccess\.enabled\.'

        $form = New-OnboardTestForm
        $form.CopyAccessFromUpn = 'not-an-upn'
        $planBadUpn = Get-OnboardPlan -Form $form -Config $script:Config -Sync $script:Sync -UsernameCheck (New-OnboardTestUsernameCheck -Form $form)
        $planBadUpn.Ready | Should -BeFalse
        ($planBadUpn.Errors -join ' ') | Should -Match 'Copy access source "not-an-upn" is not a valid user principal name\.'

        $form = New-OnboardTestForm
        $form.CopyAccessFromUpn = 'jdoe@contoso.com'
        $planSelf = Get-OnboardPlan -Form $form -Config $script:Config -Sync $script:Sync -UsernameCheck (New-OnboardTestUsernameCheck -Form $form)
        $planSelf.Ready | Should -BeFalse
        ($planSelf.Errors -join ' ') | Should -Match 'Copy access source must be a different user than the account being created\.'

        $lifeOffCfg = Get-OnboardTestConfig { param($c) $c.options.lifecycle.enabled = $false }
        $lifeOffCfg.Ok | Should -Be $true
        $form = New-OnboardTestForm
        $form.EmployeeId = 'EMP-IGNORED'
        $form.EmployeeHireDate = 'not-a-date'
        $form.ShowInAddressList = $false
        $planLifeOff = Get-OnboardPlan -Form $form -Config $lifeOffCfg.Config -Sync (New-OnboardFakeSync -Config $lifeOffCfg.Config) -UsernameCheck (New-OnboardTestUsernameCheck -Form $form)
        $planLifeOff.Ready | Should -BeTrue
        $planLifeOff.Lifecycle.Enabled | Should -BeFalse
        $planLifeOff.Lifecycle.Attributes | Should -BeNullOrEmpty
        (@($planLifeOff.Steps) -join ' | ') | Should -Not -Match 'Write lifecycle attributes'
        (Get-OnboardPlanText -Plan $planLifeOff) | Should -Not -Match 'Lifecycle\s*:'
    }

    It 'renders TAP, ticket, copy and contractor details in result and summary text' {
        $result = [pscustomobject]@{
            Outcome              = 'Created'
            Mode                 = 'Live'
            RunId                = 'run-tap-1'
            OperatorAccount      = 'ops@contoso.com'
            CreatedUser          = [pscustomobject]@{ DisplayName = 'John Doe'; UserPrincipalName = 'jdoe@contoso.com'; Id = 'created-user-id' }
            Request              = [pscustomobject]@{
                PasswordMode      = 'TemporaryAccessPass'
                TicketReference   = 'CHG-1001'
                CopyAccessFromUpn = 'copy.source@contoso.com'
                Contractor        = $true
                Licenses          = @([pscustomobject]@{ DisplayName = 'Microsoft 365 E3' })
                Groups            = @([pscustomobject]@{ DisplayName = 'IT Team' })
            }
            TemporaryAccessPass  = [pscustomobject]@{ Value = 'TAP-SECRET-9999'; LifetimeMinutes = 45; OneTimeUse = $false }
            Steps                = @([pscustomobject]@{
                    Status     = 'Success'
                    Title      = 'Create a Temporary Access Pass (45 min, reusable until expiry)'
                    Message    = 'Temporary Access Pass created.'
                    Label      = 'Temporary Access Pass created'
                    DurationMs = 12
                })
            Errors               = @()
            Warnings             = @()
            SummaryPath          = 'C:\temp\summary.json'
            LogFile              = 'C:\temp\session.log'
            ResumedFromRunId     = $null
            ResumedStepKeys      = @()
        }

        $text = Get-OnboardResultText -Result $result
        $text | Should -Match 'USER CREATED SUCCESSFULLY'
        $text | Should -Match 'Temp pass    : TAP-SECRET-9999 \(shown once - copy it now; never logged or saved\)'
        $text | Should -Match 'Ticket       : CHG-1001'
        $text | Should -Match 'Temporary Access Pass created: Create a Temporary Access Pass \(45 min, reusable until expiry\)'

        $summary = Get-OnboardRunSummaryText -Result $result
        $summary | Should -Match 'Sign-in  : Temporary Access Pass \(value shown once in the result; never logged or saved\)'
        $summary | Should -Match 'Ticket   : CHG-1001'
        $summary | Should -Match 'Copied from: copy\.source@contoso\.com'
        $summary | Should -Match 'Contractor: Yes \(excluded groups removed, contractor groups added\)'
        $summary | Should -Match 'Licenses : Microsoft 365 E3'
        $summary | Should -Match 'Groups   : IT Team'
    }

    It 'renders resume headlines, retried steps and no TAP when the TAP step was not resumed' {
        $request = [pscustomobject]@{
            PasswordMode      = 'Generated'
            TicketReference   = ''
            CopyAccessFromUpn = ''
            Contractor        = $false
            Licenses          = @([pscustomobject]@{ DisplayName = 'Microsoft 365 E3' })
            Groups            = @([pscustomobject]@{ DisplayName = 'IT Team' })
        }
        $created = [pscustomobject]@{ DisplayName = 'John Doe'; UserPrincipalName = 'jdoe@contoso.com'; Id = 'created-user-id' }
        $steps = @([pscustomobject]@{ Status = 'Success'; Title = 'Assign licenses (SPE_E3)'; Message = 'Licenses assigned.'; Label = 'Licenses assigned'; DurationMs = 5 })

        $done = [pscustomobject]@{
            Outcome = 'Created'; Mode = 'Resume'; RunId = 'run-resume-1'; OperatorAccount = 'ops@contoso.com'
            CreatedUser = $created; Request = $request; TemporaryAccessPass = $null; Steps = $steps
            Errors = @(); Warnings = @(); SummaryPath = ''; LogFile = ''
            ResumedFromRunId = 'run-original-1'; ResumedStepKeys = @('licenses', 'group:it-team')
        }
        $doneText = Get-OnboardResultText -Result $done
        $doneText | Should -Match 'RESUME COMPLETE - all previously failed steps finished'
        $doneText | Should -Match 'Mode         : Resume'
        $doneText | Should -Not -Match 'Temp pass'
        $doneSummary = Get-OnboardRunSummaryText -Result $done
        $doneSummary | Should -Match 'Resumed from : run-original-1'
        $doneSummary | Should -Match 'Steps retried: licenses, group:it-team'
        $doneSummary | Should -Match 'Password : Generated temporary password \(never shown, logged or saved\)'
        $doneSummary | Should -Not -Match 'Password :.*[A-Za-z0-9]{12}'

        $still = [pscustomobject]@{
            Outcome = 'CreatedWithWarnings'; Mode = 'Resume'; RunId = 'run-resume-2'; OperatorAccount = 'ops@contoso.com'
            CreatedUser = $created; Request = $request; TemporaryAccessPass = $null; Steps = $steps
            Errors = @('License assignment failed: simulated'); Warnings = @('Resume completed with one or more failed steps still outstanding.')
            SummaryPath = ''; LogFile = ''; ResumedFromRunId = 'run-original-1'; ResumedStepKeys = @('licenses')
        }
        $stillText = Get-OnboardResultText -Result $still
        $stillText | Should -Match 'RESUME COMPLETE - one or more steps still failed'
        $stillText | Should -Not -Match 'Temp pass'
        $stillSummary = Get-OnboardRunSummaryText -Result $still
        $stillSummary | Should -Match 'Resume completed with one or more failed steps still outstanding\.'
        $stillSummary | Should -Match 'Steps retried: licenses'
    }
}

Describe 'CSV import helpers' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
    }

    BeforeEach {
        $script:Config = Get-OnboardSampleConfig
        $script:Sync = New-OnboardFakeSync -Config $script:Config
    }

    It 'splits list cells on commas, semicolons and pipes' {
        (@(Split-OnboardCsvList ' a, b;c|d ;; ') -join ',') | Should -Be 'a,b,c,d'
        @(Split-OnboardCsvList '').Count | Should -Be 0
        @(Split-OnboardCsvList '   ;; ').Count | Should -Be 0
        @(Split-OnboardCsvList 'single').Count | Should -Be 1
    }

    It 'converts a minimal row using department, location and config defaults' {
        $row = @{ FirstName = 'Alex'; LastName = 'Example' }
        $req = ConvertTo-OnboardCsvRowRequest -Row $row -DryRun $true

        $req | Should -BeOfType [hashtable]
        $req.FirstName | Should -Be 'Alex'
        $req.LastName | Should -Be 'Example'
        $req.DisplayName | Should -Be 'Alex Example'
        $req.DepartmentId | Should -Be 'it'
        $req.LocationId | Should -Be 'hq-nyc'
        $req.UsageLocation | Should -Be 'US'
        $req.JobTitle | Should -Be 'IT Support Technician'
        $req.FormatId | Should -Be ''
        $req.Domain | Should -Be ''
        ($req.LicenseKeys -join ', ') | Should -Be 'm365-e3, power-bi-pro'
        ($req.GroupKeys -join ', ') | Should -Be 'all-staff, it-team'
        $req.DryRun | Should -BeTrue
        $req.AccountEnabled | Should -BeTrue
        $req.ForceChangePassword | Should -BeTrue
        $req.Manager | Should -BeNullOrEmpty
        $req.Confirmation | Should -Be ''
        $req.UseTemporaryAccessPass | Should -BeFalse
        $req.TemporaryAccessPassLifetimeMinutes | Should -Be '60'
        $req.TemporaryAccessPassOneTimeUse | Should -BeTrue
        $req.ShowInAddressList | Should -BeTrue
        $req.TicketReference | Should -Be ''
        $req.CopyAccessFromUpn | Should -Be ''
        $req.EmployeeId | Should -Be ''
        $req.EmployeeHireDate | Should -Be ''
        [string]$req.Password | Should -Not -BeNullOrEmpty
    }

    It 'maps explicit row columns to the worker request without trusting blanks' {
        $row = @{
            FirstName                           = 'Alex'
            LastName                            = 'Example'
            DisplayName                         = 'Alex "AJ" Example'
            FormatId                            = 'first.last'
            Domain                              = 'contoso.com'
            DepartmentId                        = 'sales'
            LocationId                          = 'hq-nyc'
            UsageLocation                       = 'US'
            JobTitle                            = 'Account Executive'
            ManagerId                           = 'manager-user-id'
            ManagerDisplayName                  = 'Morgan Manager'
            ManagerUpn                          = 'mmanager@contoso.com'
            LicenseKeys                         = 'M365-E3 | power-bi-pro'
            GroupKeys                           = 'all-staff; sales-team'
            AccountEnabled                      = 'false'
            ForceChangePassword                 = 'false'
            TicketReference                     = 'CHG-2001'
            CopyAccessFromUpn                   = 'copy.source@contoso.com'
            UseTemporaryAccessPass              = 'true'
            TemporaryAccessPassLifetimeMinutes  = '30'
            TemporaryAccessPassOneTimeUse       = 'false'
            EmployeeId                          = 'EMP-2001'
            EmployeeType                        = 'Contractor'
            EmployeeHireDate                    = '2026-01-06'
            EmployeeLeaveDateTime               = '2026-06-30T12:00:00Z'
            MobilePhone                         = '+44 20 7946 0000'
            OtherMails                          = 'alex.personal@example.com; second@example.com'
            ShowInAddressList                   = 'false'
        }
        $req = ConvertTo-OnboardCsvRowRequest -Row $row -DryRun $false

        $req.DisplayName | Should -Be 'Alex "AJ" Example'
        $req.FormatId | Should -Be 'first.last'
        $req.Domain | Should -Be 'contoso.com'
        $req.DepartmentId | Should -Be 'sales'
        $req.LocationId | Should -Be 'hq-nyc'
        $req.UsageLocation | Should -Be 'US'
        $req.JobTitle | Should -Be 'Account Executive'
        $req.Manager.Id | Should -Be 'manager-user-id'
        $req.Manager.DisplayName | Should -Be 'Morgan Manager'
        $req.Manager.UserPrincipalName | Should -Be 'mmanager@contoso.com'
        ($req.LicenseKeys -join ', ') | Should -Be 'M365-E3, power-bi-pro'
        ($req.GroupKeys -join ', ') | Should -Be 'all-staff, sales-team'
        $req.DryRun | Should -BeFalse
        $req.AccountEnabled | Should -BeFalse
        $req.ForceChangePassword | Should -BeFalse
        $req.TicketReference | Should -Be 'CHG-2001'
        $req.CopyAccessFromUpn | Should -Be 'copy.source@contoso.com'
        $req.UseTemporaryAccessPass | Should -BeTrue
        $req.TemporaryAccessPassLifetimeMinutes | Should -Be '30'
        $req.TemporaryAccessPassOneTimeUse | Should -BeFalse
        $req.EmployeeId | Should -Be 'EMP-2001'
        $req.EmployeeType | Should -Be 'Contractor'
        $req.EmployeeHireDate | Should -Be '2026-01-06'
        $req.EmployeeLeaveDateTime | Should -Be '2026-06-30T12:00:00Z'
        $req.MobilePhone | Should -Be '+44 20 7946 0000'
        $req.OtherMails | Should -Be 'alex.personal@example.com; second@example.com'
        $req.ShowInAddressList | Should -BeFalse
        [string]$req.Password | Should -Not -BeNullOrEmpty

        $salesDefault = ConvertTo-OnboardCsvRowRequest -Row @{ FirstName = 'Sam'; LastName = 'Taylor'; DepartmentId = 'sales' } -DryRun $true
        $salesDefault.LocationId | Should -Be 'london'
        $salesDefault.JobTitle | Should -Be 'Sales Representative'
        $salesDefault.UsageLocation | Should -Not -Be ''
        ($salesDefault.GroupKeys -join ', ') | Should -Be 'all-staff, sales-team'
        $salesDefault.Manager | Should -BeNullOrEmpty

        $managerOnly = ConvertTo-OnboardCsvRowRequest -Row @{ FirstName = 'Sam'; LastName = 'Taylor'; ManagerId = 'mgr-1' } -DryRun $true
        $managerOnly.Manager.Id | Should -Be 'mgr-1'
        $managerOnly.Manager.DisplayName | Should -Be 'mgr-1'
        $managerOnly.Manager.UserPrincipalName | Should -Be ''
    }

    It 'uses configured TAP and boolean defaults when the row leaves cells blank' {
        $cfg = Get-OnboardTestConfig {
            param($c)
            $c.options.temporaryAccessPass.defaultLifetimeMinutes = 90
            $c.options.temporaryAccessPass.defaultOneTimeUse = $false
        }
        $cfg.Ok | Should -Be $true
        $script:Config = $cfg.Config
        $script:Sync = New-OnboardFakeSync -Config $cfg.Config

        $req = ConvertTo-OnboardCsvRowRequest -Row @{ FirstName = 'Sam'; LastName = 'Taylor'; DepartmentId = 'it'; UseTemporaryAccessPass = 'true'; ShowInAddressList = 'maybe' } -DryRun $true
        $req.UseTemporaryAccessPass | Should -BeTrue
        $req.TemporaryAccessPassLifetimeMinutes | Should -Be '90'
        $req.TemporaryAccessPassOneTimeUse | Should -BeFalse
        $req.ShowInAddressList | Should -BeTrue

        $explicit = ConvertTo-OnboardCsvRowRequest -Row @{
            FirstName = 'Sam'; LastName = 'Taylor'; DepartmentId = 'it'
            TemporaryAccessPassLifetimeMinutes = '30'; TemporaryAccessPassOneTimeUse = 'true'; ShowInAddressList = 'false'
        } -DryRun $true
        $explicit.TemporaryAccessPassLifetimeMinutes | Should -Be '30'
        $explicit.TemporaryAccessPassOneTimeUse | Should -BeTrue
        $explicit.ShowInAddressList | Should -BeFalse
    }

    It 'tolerates a row with empty names so the batch worker can report it per row' {
        $req = ConvertTo-OnboardCsvRowRequest -Row @{ FirstName = ''; LastName = '' } -DryRun $true
        $req.FirstName | Should -Be ''
        $req.LastName | Should -Be ''
        $req.DisplayName | Should -Be ''
        $req.DepartmentId | Should -Be 'it'
    }
}

Describe 'Invoke-OnboardGraphRequest URI handling and retries' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')

        function Wait-OnboardGraphRetry {
            [CmdletBinding()]
            param([int]$Milliseconds = 0)
            $script:V12Delays.Add($Milliseconds)
        }

        function Invoke-MgGraphRequest {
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
            $script:V12Calls.Add([pscustomobject]@{ Method = $Method; Uri = $Uri; Body = $Body; ContentType = $ContentType; OutputType = $OutputType })
            foreach ($tf in @($script:V12TransientFailures)) {
                if ($null -eq $tf -or [int]$tf.Remaining -le 0) { continue }
                if ([string]$tf.Method -ne $Method -or $Uri -notlike [string]$tf.Uri) { continue }
                $tf.Remaining = [int]$tf.Remaining - 1
                $ex = [System.Exception]::new([string]$tf.Message)
                if ($tf.ContainsKey('Data') -and $null -ne $tf.Data) {
                    foreach ($dk in @($tf.Data.Keys)) { $ex.Data[$dk] = $tf.Data[$dk] }
                }
                $rec = [System.Management.Automation.ErrorRecord]::new($ex, 'GraphError', [System.Management.Automation.ErrorCategory]::NotSpecified, $null)
                if ($tf.Details) { $rec.ErrorDetails = [System.Management.Automation.ErrorDetails]::new([string]$tf.Details) }
                throw $rec
            }
            return [pscustomobject]@{ ok = $true; uri = $Uri }
        }
    }

    BeforeEach {
        $script:V12Calls = [System.Collections.Generic.List[object]]::new()
        $script:V12Delays = [System.Collections.Generic.List[int]]::new()
        $script:V12TransientFailures = [System.Collections.Generic.List[object]]::new()
        $script:Sync = @{ Config = [pscustomobject]@{ options = @{ retry = @{ maxAttempts = 4; baseDelayMs = 25; maxDelayMs = 60 } } } }
    }

    It 'sends an absolute versioned Graph URL and returns the response' {
        $res = Invoke-OnboardGraphRequest -Method GET -Uri '/me' -OutputType PSObject
        $res.ok | Should -BeTrue
        @($script:V12Calls).Count | Should -Be 1
        $script:V12Calls[0].Uri | Should -Be 'https://graph.microsoft.com/v1.0/me'
        $script:V12Calls[0].Method | Should -Be 'GET'
        @($script:V12Delays).Count | Should -Be 0
    }

    It 'retries transient failures with exponential backoff from options.retry' {
        $script:V12TransientFailures.Add(@{
                Method = 'GET'; Uri = '*/users*'; Remaining = 2
                Message = '503 (Service Unavailable)'
                Details = '{"error":{"code":"ServiceUnavailable","message":"Service unavailable"}}'
                Data = @{ HttpStatus = 503 }
            })

        $res = Invoke-OnboardGraphRequest -Method GET -Uri '/users/abc' -OutputType PSObject

        $res.ok | Should -BeTrue
        @($script:V12Calls).Count | Should -Be 3
        ($script:V12Delays -join ',') | Should -Be '25,50'
        @($script:V12Calls | Where-Object { $_.Uri -ne 'https://graph.microsoft.com/v1.0/users/abc' }).Count | Should -Be 0
    }

    It 'honours Retry-After over the computed delay and caps it' {
        $script:V12TransientFailures.Add(@{
                Method = 'GET'; Uri = '*/users*'; Remaining = 1
                Message = '429 (Too Many Requests)'
                Details = '{"error":{"code":"TooManyRequests","message":"Too many requests"}}'
                Data = @{ HttpStatus = 429; RetryAfterSeconds = '1' }
            })

        $res = Invoke-OnboardGraphRequest -Method GET -Uri '/users/abc' -OutputType PSObject

        $res.ok | Should -BeTrue
        @($script:V12Calls).Count | Should -Be 2
        ($script:V12Delays -join ',') | Should -Be '1000'
    }

    It 'exhausts maxAttempts and rethrows the last error' {
        $script:Sync.Config.options.retry.maxAttempts = 2
        $script:V12TransientFailures.Add(@{
                Method = 'GET'; Uri = '*/users*'; Remaining = 5
                Message = '503 (Service Unavailable)'
                Details = '{"error":{"code":"ServiceUnavailable","message":"Service unavailable"}}'
                Data = @{ HttpStatus = 503 }
            })

        { Invoke-OnboardGraphRequest -Method GET -Uri '/users/abc' -OutputType PSObject } | Should -Throw '*503 (Service Unavailable)*'
        @($script:V12Calls).Count | Should -Be 2
        ($script:V12Delays -join ',') | Should -Be '25'
    }

    It 'does not retry non-transient errors' {
        $script:V12TransientFailures.Add(@{
                Method = 'GET'; Uri = '*/users*'; Remaining = 5
                Message = 'Forbidden'
                Details = '{"error":{"code":"Authorization_RequestDenied","message":"Insufficient privileges"}}'
            })

        { Invoke-OnboardGraphRequest -Method GET -Uri '/users/abc' -OutputType PSObject } | Should -Throw '*Forbidden*'
        @($script:V12Calls).Count | Should -Be 1
        @($script:V12Delays).Count | Should -Be 0
    }
}

Describe 'Tenant domain discovery and connection regression' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')

        function Get-Module {
            [CmdletBinding()]
            param([string]$Name, [switch]$ListAvailable)
            return [pscustomobject]@{ Name = 'Microsoft.Graph.Authentication'; Version = [version]'2.42.0' }
        }

        function Import-Module {
            [CmdletBinding()]
            param([string]$Name)
        }

        function Get-MgContext {
            [CmdletBinding()]
            param()
            if (-not $script:ConnectFakeConnected) { return $null }
            return [pscustomobject]@{
                Account  = 'ops@contoso.com'
                TenantId = 'tenant-id'
                AuthType = 'Delegated'
                AppName  = 'Microsoft Graph Command Line Tools'
                Scopes   = @('User.Read', 'User.ReadWrite.All', 'Directory.Read.All', 'LicenseAssignment.ReadWrite.All')
            }
        }

        function Connect-MgGraph {
            [CmdletBinding()]
            param([string[]]$Scopes, [switch]$NoWelcome, [string]$TenantId)
            $script:ConnectFakeScopes = @($Scopes)
            $script:ConnectFakeConnected = $true
        }

        function Disconnect-MgGraph {
            [CmdletBinding()]
            param()
            $script:ConnectFakeConnected = $false
        }

        function Get-OnboardPermissionSnapshot {
            [CmdletBinding()]
            param([hashtable]$Sync)
            return [pscustomobject]@{
                Graph = [pscustomobject]@{
                    TenantName     = 'Chris Munn Labs'
                    TenantDomain   = 'chrismunnlabs.onmicrosoft.com'
                    DirectoryRoles = @()
                }
            }
        }

        function Write-OnboardLog {
            [CmdletBinding()]
            param([string]$Severity, [string]$Category, [string]$Message)
            $script:ConnectLogs.Add(('{0}|{1}|{2}' -f $Severity, $Category, $Message))
        }

        function Invoke-MgGraphRequest {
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
            $script:ConnectCalls.Add([pscustomobject]@{ Method = $Method; Uri = $Uri })
            $path = [string]$Uri
            if ($path -match '^https?://[^/]+/(v1\.0|beta)(/.*)?$') { $path = $Matches[2] }

            if ($Method -eq 'GET' -and $path -match '^/domains(\?|$)') {
                $select = ''
                if ($Uri -match '[?&]\$select=([^&]+)') { $select = [uri]::UnescapeDataString($Matches[1]) }
                $valid = @('id', 'isDefault', 'isInitial', 'isVerified', 'authenticationType', 'availabilityStatus', 'isAdminManaged', 'isRoot', 'supportedServices')
                foreach ($prop in @($select -split ',' | Where-Object { $_ })) {
                    if ($valid -notcontains $prop) {
                        throw ('Response status code does not indicate success: BadRequest (Bad Request). Parsing OData Select and Expand failed: Could not find a property named ''{0}'' on type ''microsoft.graph.domain''.' -f $prop)
                    }
                }
                return [pscustomobject]@{
                    value = @(
                        [pscustomobject]@{ id = 'chrismunnlabs.onmicrosoft.com'; isDefault = $false; isInitial = $true; isVerified = $true; authenticationType = 'Managed' },
                        [pscustomobject]@{ id = 'chrismunnlabs.com'; isDefault = $true; isInitial = $false; isVerified = $true; authenticationType = 'Managed' }
                    )
                }
            }
            if ($Method -eq 'GET' -and $path -match '^/subscribedSkus(\?|$)') {
                $select = ''
                if ($Uri -match '[?&]\$select=([^&]+)') { $select = [uri]::UnescapeDataString($Matches[1]) }
                $valid = @('id', 'skuId', 'skuPartNumber', 'appliesTo', 'consumedUnits', 'capabilityStatus', 'prepaidUnits', 'servicePlans', 'subscriptionIds', 'accountId')
                foreach ($prop in @($select -split ',' | Where-Object { $_ })) {
                    if ($valid -notcontains $prop) {
                        throw ('Response status code does not indicate success: BadRequest (Bad Request). Parsing OData Select and Expand failed: Could not find a property named ''{0}'' on type ''microsoft.graph.subscribedSku''.' -f $prop)
                    }
                }
                return [pscustomobject]@{
                    value = @(
                        [pscustomobject]@{
                            id = 'tenant-sku-1'; skuId = 'sku-e3'; skuPartNumber = 'SPE_E3'; appliesTo = 'User'
                            consumedUnits = 2; capabilityStatus = 'Enabled'; prepaidUnits = [pscustomobject]@{ enabled = 25 }
                        }
                    )
                }
            }
            if ($Method -eq 'GET' -and $path -match '^/groups\?') {
                $logical = [uri]::UnescapeDataString($Uri)
                $groupName = ''
                if ($logical -match "displayName eq '([^']+)'") { $groupName = $Matches[1] }
                $groupId = 'group-' + (([string]$groupName) -replace '[^A-Za-z0-9]', '-').ToLowerInvariant()
                return [pscustomobject]@{
                    value = @(
                        [pscustomobject]@{
                            id = $groupId; displayName = $groupName; groupTypes = @()
                            onPremisesSyncEnabled = $null; isAssignableToRole = $false
                            securityEnabled = $true; mailEnabled = $false
                        }
                    )
                }
            }
            if ($Method -eq 'GET' -and $path -match '^/groups/[^/]+/assignedLicenses$') {
                return [pscustomobject]@{ value = @() }
            }
            throw ('Unexpected Microsoft Graph call in connect test fake: {0} {1}' -f $Method, $Uri)
        }
    }

    BeforeEach {
        $script:ConnectFakeConnected = $false
        $script:ConnectFakeScopes = @()
        $script:ConnectCalls = [System.Collections.Generic.List[object]]::new()
        $script:ConnectLogs = [System.Collections.Generic.List[string]]::new()

        $script:Sync = @{
            Config         = (Get-OnboardSampleConfig)
            Status         = 'Ready.'
            LastError      = $null
            GraphConnected = $false
            Permissions    = $null
            Tenant         = @{ Loaded = $false }
            LogDirectory   = ''
            LogFile        = ''
        }
    }

    It 'returns domain names from the Graph id property with a legacy name fallback' {
        Get-OnboardDomainName -Domain ([pscustomobject]@{ id = 'Contoso.COM'; name = 'ignored.example' }) | Should -Be 'contoso.com'
        Get-OnboardDomainName -Domain ([pscustomobject]@{ Name = 'Legacy.Example' }) | Should -Be 'legacy.example'
        Get-OnboardDomainName -Domain ([pscustomobject]@{ id = ''; name = '' }) | Should -Be ''
        Get-OnboardDomainName -Domain $null | Should -Be ''
    }

    It 'queries /domains with valid OData properties, loads domains and derives licenses from the tenant' {
        Connect-OnboardGraph -Sync $script:Sync

        $script:Sync.GraphConnected | Should -BeTrue
        $script:Sync.LastError | Should -BeNullOrEmpty
        $domainQuery = @($script:ConnectCalls | Where-Object { $_.Uri -like '*/domains?*' })
        @($domainQuery).Count | Should -Be 1
        $domainQuery[0].Uri | Should -Match '\$select=id,isDefault,isInitial,isVerified,authenticationType$'
        $domainQuery[0].Uri | Should -Not -Match 'name|status'

        $tenant = $script:Sync.Tenant
        $tenant.DomainError | Should -BeNullOrEmpty
        @($tenant.Domains).Count | Should -Be 2
        $tenant.DefaultDomain | Should -Be 'chrismunnlabs.com'
        @($tenant.Domains | ForEach-Object { Get-OnboardDomainName -Domain $_ }) | Should -Contain 'chrismunnlabs.com'
        @($tenant.Domains | ForEach-Object { Get-OnboardDomainName -Domain $_ }) | Should -Contain 'chrismunnlabs.onmicrosoft.com'

        $skuQuery = @($script:ConnectCalls | Where-Object { $_.Uri -match '/subscribedSkus\?' })
        @($skuQuery).Count | Should -Be 1
        $skuQuery[0].Uri | Should -Match '\$select=id,skuId,skuPartNumber,appliesTo,consumedUnits,capabilityStatus,prepaidUnits$'
        $skuQuery[0].Uri | Should -Not -Match '(^|[?&,])enabled([&,]|$)'

        $tenant.SkuError | Should -BeNullOrEmpty
        @($tenant.Skus).Count | Should -Be 1
        $tenant.Skus[0].SkuPartNumber | Should -Be 'SPE_E3'
        $tenant.Skus[0].EnabledSeats | Should -Be 25
        $tenant.Skus[0].Consumed | Should -Be 2

        $catalog = @(Get-OnboardAvailableLicenses -Config $script:Sync.Config -Sync $script:Sync)
        $e3 = Get-OnboardCatalogLicense -Catalog $catalog -Key 'm365-e3'
        $e3 | Should -Not -BeNullOrEmpty
        $e3.Assignable | Should -BeTrue
        $e3.SkuId | Should -Be 'sku-e3'
        $e3.Available | Should -Be 23

        ($script:ConnectLogs -join "`n") | Should -Match 'Verified domains loaded: chrismunnlabs\.onmicrosoft\.com, chrismunnlabs\.com'
        ($script:ConnectLogs -join "`n") | Should -Match 'License inventory loaded: 1 SKU part number\(s\)\.'
    }

    It 'explains missing license selection with the inventory or connection reason' {
        $cfg = Get-OnboardSampleConfig
        $form = New-OnboardTestForm
        $form.LicenseKeys = @()
        $check = New-OnboardTestUsernameCheck -Form $form

        $skuErrorSync = New-OnboardFakeSync -Config $cfg
        $skuErrorSync.Tenant.SkuError = 'BadRequest: inventory query failed'
        $plan = Get-OnboardPlan -Form $form -Config $cfg -Sync $skuErrorSync -UsernameCheck $check
        ($plan.Errors -join ' ') | Should -Match 'Select at least one license'
        ($plan.Errors -join ' ') | Should -Match 'License inventory could not be loaded from Microsoft Graph: BadRequest: inventory query failed'

        $disconnected = New-OnboardFakeSync -Config $cfg -Disconnected
        $planDisconnected = Get-OnboardPlan -Form $form -Config $cfg -Sync $disconnected -UsernameCheck $check
        ($planDisconnected.Errors -join ' ') | Should -Match 'Connect to Microsoft Graph to load assignable licenses'

        $noSkus = New-OnboardFakeSync -Config $cfg
        $noSkus.Tenant.Skus = @()
        $planNoSkus = Get-OnboardPlan -Form $form -Config $cfg -Sync $noSkus -UsernameCheck $check
        ($planNoSkus.Errors -join ' ') | Should -Match 'No assignable licenses were found in the connected tenant'
    }
}
