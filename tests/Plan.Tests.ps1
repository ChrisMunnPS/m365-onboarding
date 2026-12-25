# ===================================================================================================
# Plan building and validation tests (pure logic, no UI and no Graph calls)
# ===================================================================================================

Describe 'Get-OnboardPlan - valid plan' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
        $script:Config = Get-OnboardSampleConfig
    }

    BeforeEach {
        $script:Sync = New-OnboardFakeSync -Config $script:Config
        $script:Form = New-OnboardTestForm
        $script:Check = New-OnboardTestUsernameCheck -Form $script:Form
    }

    It 'builds a ready dry-run plan with every step, identity and access selection' {
        $plan = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $plan.Ready | Should -Be $true
        @($plan.Errors).Count | Should -Be 0
        $plan.DryRun | Should -Be $true
        $plan.Identity.Upn | Should -Be 'jdoe@contoso.com'
        $plan.Identity.MailNickname | Should -Be 'jdoe'
        $plan.DepartmentName | Should -Be 'Information Technology'
        $plan.DepartmentId | Should -Be 'it'
        $plan.LocationName | Should -Be 'New York HQ'
        $plan.LocationId | Should -Be 'hq-nyc'
        $plan.Office | Should -Be 'New York HQ'
        $plan.Company | Should -Be 'Contoso Ltd'
        $plan.Language | Should -Be 'en-US'
        $plan.Address | Should -Match '1 Contoso Way'
        $plan.Address | Should -Match 'New York, NY 10001'
        $plan.UsageLocation.code | Should -Be 'US'
        $plan.UsageLabel | Should -Match 'United States'
        @($plan.Licenses).Count | Should -Be 1
        $plan.Licenses[0].Key | Should -Be 'm365-e3'
        $plan.Licenses[0].Available | Should -Be $true
        $plan.Licenses[0].Detail | Should -Match '20 of 25 seat'
        @($plan.Groups).Count | Should -Be 2
        @($plan.Groups | ForEach-Object { $_.Key }) | Should -Contain 'it-team'
        (@($plan.Steps) -join ' | ') | Should -Match 'Create user account "John Doe" \(jdoe@contoso.com\) in Entra ID'
        (@($plan.Steps) -join ' | ') | Should -Match 'Assign license Microsoft 365 E3 \(SPE_E3\)'
        (@($plan.Steps) -join ' | ') | Should -Match 'Add user to group All Staff'
        (@($plan.Steps) -join ' | ') | Should -Match 'Add user to group IT Team'
        (@($plan.Steps) -join ' | ') | Should -Match 'Verify the created account and write the audit summary'
        @($plan.Steps).Count | Should -Be 5
        $plan.Password.ForceChange | Should -Be $true
        $plan.Password.Custom | Should -Be $false
        $plan.AccountEnabled | Should -Be $true
    }

    It 'renders a readable plan preview that includes the mode, identity, department and access' {
        $plan = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $text = Get-OnboardPlanText -Plan $plan
        $text | Should -Match 'DryRun|DRY RUN - nothing will be changed'
        $text | Should -Match 'UPN\s+: jdoe@contoso\.com'
        $text | Should -Match 'Department\s+: Information Technology'
        $text | Should -Match 'Location\s+: New York HQ'
        $text | Should -Match 'Microsoft 365 E3 \(SPE_E3\)'
        $text | Should -Match 'All Staff'
        $text | Should -Match 'IT Team'
        $text | Should -Match 'No blocking issues found'
    }

    It 'marks a live plan as live and ready when all requirements are met' {
        $script:Form.DryRun = $false
        $script:Check = New-OnboardTestUsernameCheck -Form $script:Form
        $plan = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $plan.Ready | Should -Be $true
        $plan.DryRun | Should -Be $false
        (Get-OnboardPlanText -Plan $plan) | Should -Match 'LIVE - a real account will be created'
    }

    It 'derives the usage location from the selected location when none is chosen' {
        $script:Form.LocationId = 'london'
        $script:Form.UsageLocation = ''
        $script:Check = New-OnboardTestUsernameCheck -Form $script:Form
        $plan = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $plan.Ready | Should -Be $true
        $plan.UsageLocation.code | Should -Be 'GB'
        $plan.LocationId | Should -Be 'london'
        $plan.Language | Should -Be 'en-GB'
    }

    It 'uses the location-specific company name when the location defines one' {
        $script:Form.LocationId = 'berlin'
        $script:Form.UsageLocation = 'DE'
        $script:Check = New-OnboardTestUsernameCheck -Form $script:Form
        $plan = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $plan.Ready | Should -Be $true
        $plan.Company | Should -Be 'Contoso GmbH'
        $plan.Language | Should -Be 'de-DE'
    }

    It 'adds manager assignment as a step and exposes the selected manager on the plan' {
        $script:Form.Manager = [pscustomobject]@{ Id = 'mgr-1'; DisplayName = 'Jane Boss'; UserPrincipalName = 'jane.boss@contoso.com'; AccountEnabled = $true; UserType = 'Member' }
        $plan = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $plan.Ready | Should -Be $true
        $plan.Manager.Id | Should -Be 'mgr-1'
        (@($plan.Steps) -join ' | ') | Should -Match 'Assign manager Jane Boss \(jane\.boss@contoso\.com\)'
        (Get-OnboardPlanText -Plan $plan) | Should -Match 'Jane Boss <jane\.boss@contoso\.com>'
    }

    It 'accepts a valid custom temporary password' {
        $script:Form.CustomPassword = $true
        $script:Form.CustomPasswordValue = 'Abcdef1!'
        $script:Form.ConfirmPassword = 'Abcdef1!'
        $plan = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $plan.Ready | Should -Be $true
        $plan.Password.Custom | Should -Be $true
    }

    It 'still builds a safe, non-ready plan when configuration is missing' {
        $plan = Get-OnboardPlan -Form $script:Form -Config $null -Sync $script:Sync -UsernameCheck $script:Check
        $plan.Ready | Should -Be $false
        ($plan.Errors -join ' ') | Should -Match 'Configuration is not loaded'
        ($plan.Errors -join ' ') | Should -Not -Match 'Username availability'
    }
}

Describe 'Get-OnboardPlan - blocking issues' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
        $script:Config = Get-OnboardSampleConfig
    }

    BeforeEach {
        $script:Sync = New-OnboardFakeSync -Config $script:Config
        $script:Form = New-OnboardTestForm
        $script:Check = New-OnboardTestUsernameCheck -Form $script:Form
    }

    It 'blocks when Microsoft Graph is not connected' {
        $script:Sync = New-OnboardFakeSync -Config $script:Config -Disconnected
        $plan = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $plan.Ready | Should -Be $false
        ($plan.Errors -join ' ') | Should -Match 'Connect to Microsoft Graph before creating a user'
    }

    It 'blocks when tenant inventory is not loaded' {
        $script:Sync.Tenant.Loaded = $false
        $plan = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $plan.Ready | Should -Be $false
        ($plan.Errors -join ' ') | Should -Match 'Tenant inventory is not loaded'
    }

    It 'blocks when the session is missing a required delegated scope' {
        $script:Sync.GraphScopes = @($script:Sync.GraphScopes | Where-Object { $_ -ne 'LicenseAssignment.ReadWrite.All' })
        $plan = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $plan.Ready | Should -Be $false
        ($plan.Errors -join ' ') | Should -Match 'missing required scope'
        ($plan.Errors -join ' ') | Should -Match 'LicenseAssignment\.ReadWrite\.All'
    }

    It 'blocks when the username check is missing or belongs to different inputs' {
        $missing = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $null
        $missing.Ready | Should -Be $false
        ($missing.Errors -join ' ') | Should -Match 'Username availability has not been checked'

        $otherForm = New-OnboardTestForm -FirstName 'Jane'
        $staleCheck = New-OnboardTestUsernameCheck -Form $otherForm
        $stale = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $staleCheck
        $stale.Ready | Should -Be $false
        ($stale.Errors -join ' ') | Should -Match 'Username availability has not been checked'
    }

    It 'surfaces the error from a failed username check' {
        $script:Check.Success = $false
        $script:Check.Error = 'No available username was found after checking 78 candidate(s).'
        $plan = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $plan.Ready | Should -Be $false
        ($plan.Errors -join ' ') | Should -Match 'No available username was found'
    }

    It 'checks the domain against allowedDomains and verified tenant domains' {
        $script:Form.Domain = 'evil.example'
        $script:Check = New-OnboardTestUsernameCheck -Form $script:Form
        $notAllowed = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $notAllowed.Ready | Should -Be $false
        ($notAllowed.Errors -join ' ') | Should -Match "Domain 'evil\.example' is not listed in organization\.allowedDomains"

        $script:Form.Domain = 'contoso.onmicrosoft.com'
        $script:Check = New-OnboardTestUsernameCheck -Form $script:Form
        $notVerified = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $notVerified.Ready | Should -Be $false
        ($notVerified.Errors -join ' ') | Should -Match 'is not a verified domain in the connected tenant'
    }

    It 'blocks when the required department or location is not selected' {
        $script:Form.DepartmentId = ''
        $noDept = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $noDept.Ready | Should -Be $false
        ($noDept.Errors -join ' ') | Should -Match 'Select a department'
        $noDept.DepartmentId | Should -Be ''

        $script:Form.DepartmentId = 'it'
        $script:Form.LocationId = ''
        $noLoc = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $noLoc.Ready | Should -Be $false
        ($noLoc.Errors -join ' ') | Should -Match 'Select a location'
        $noLoc.LocationId | Should -Be ''
    }

    It 'blocks when a required job title is missing or too long' {
        $script:Form.JobTitle = '   '
        $missing = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $missing.Ready | Should -Be $false
        ($missing.Errors -join ' ') | Should -Match 'Select or enter a job title'

        $script:Form.JobTitle = ('x' * 129)
        $tooLong = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $tooLong.Ready | Should -Be $false
        ($tooLong.Errors -join ' ') | Should -Match 'Job title must be 128 characters or fewer'
    }

    It 'blocks when the selected license has insufficient seats or is unknown in the tenant' {
        $sku = @($script:Sync.Tenant.Skus | Where-Object { $_.SkuPartNumber -eq 'SPE_E3' })[0]
        $sku.EnabledSeats = 5
        $sku.Consumed = 5
        $plan = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $plan.Ready | Should -Be $false
        ($plan.Errors -join ' ') | Should -Match '0 seat\(s\) available but 1 needed'
        $plan.Licenses[0].Available | Should -Be $false
        $plan.Licenses[0].Detail | Should -Match '0 available but 1 needed'

        $sku.SkuPartNumber = 'SOMETHING_ELSE'
        $unknown = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $unknown.Ready | Should -Be $false
        ($unknown.Errors -join ' ') | Should -Match 'SKU SPE_E3 was not found in the tenant'
    }

    It 'blocks unknown or missing license and group selections' {
        $script:Form.LicenseKeys = @()
        $script:Form.GroupKeys = @()
        $empty = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $empty.Ready | Should -Be $false
        ($empty.Errors -join ' ') | Should -Match 'Select at least one license'
        ($empty.Errors -join ' ') | Should -Match 'Select at least one group'

        $script:Form.LicenseKeys = @('ghost-license')
        $script:Form.GroupKeys = @('ghost-group')
        $unknown = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $unknown.Ready | Should -Be $false
        ($unknown.Errors -join ' ') | Should -Match "Selected license key 'ghost-license' is not in the configuration"
        ($unknown.Errors -join ' ') | Should -Match "Selected group key 'ghost-group' is not in the configuration"
    }

    It 'blocks dynamic groups and groups that have not been resolved in the tenant' {
        $itTeam = @($script:Sync.Tenant.Groups | Where-Object { $_.Key -eq 'it-team' })[0]
        $itTeam.IsDynamic = $true
        $dynamic = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $dynamic.Ready | Should -Be $false
        ($dynamic.Errors -join ' ') | Should -Match 'dynamic membership and cannot be assigned manually'
        $dynamic.Groups[1].Available | Should -Be $false

        $itTeam.IsDynamic = $false
        $script:Sync.Tenant.Groups = @($script:Sync.Tenant.Groups | Where-Object { $_.Key -ne 'it-team' })
        $unresolved = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $unresolved.Ready | Should -Be $false
        ($unresolved.Errors -join ' ') | Should -Match 'Group "IT Team" has not been resolved in the tenant'
    }

    It 'blocks an unknown or failed group resolution result' {
        $itTeam = @($script:Sync.Tenant.Groups | Where-Object { $_.Key -eq 'it-team' })[0]
        $itTeam.Found = $false
        $itTeam.Error = 'More than one group is named IT Team'
        $plan = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $plan.Ready | Should -Be $false
        ($plan.Errors -join ' ') | Should -Match 'could not be resolved: More than one group is named IT Team'
    }

    It 'blocks a disabled manager and an empty manager when one is required' {
        $script:Form.Manager = [pscustomobject]@{ Id = 'mgr-1'; DisplayName = 'Retired Boss'; UserPrincipalName = 'retired@contoso.com'; AccountEnabled = $false; UserType = 'Member' }
        $disabled = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $disabled.Ready | Should -Be $false
        ($disabled.Errors -join ' ') | Should -Match 'is disabled'

        $script:Form.Manager = $null
        $requireManager = Get-OnboardTestConfig { param($c) $c.requirements.requireManager = $true }
        $requireManager.Ok | Should -Be $true
        $missing = Get-OnboardPlan -Form $script:Form -Config $requireManager.Config -Sync $script:Sync -UsernameCheck $script:Check
        $missing.Ready | Should -Be $false
        ($missing.Errors -join ' ') | Should -Match 'Select a manager'
    }

    It 'rejects a custom password that fails policy or does not match' {
        $script:Form.CustomPassword = $true
        $script:Form.CustomPasswordValue = 'abc'
        $script:Form.ConfirmPassword = 'abc'
        $weak = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $weak.Ready | Should -Be $false
        ($weak.Errors -join ' ') | Should -Match 'Custom temporary password does not meet the policy'

        $script:Form.CustomPasswordValue = 'Abcdef1!'
        $script:Form.ConfirmPassword = 'Abcdef2!'
        $mismatch = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $mismatch.Ready | Should -Be $false
        ($mismatch.Errors -join ' ') | Should -Match 'custom temporary passwords do not match'
    }

    It 'rejects an invalid generated password and an empty generated password' {
        $script:Form.GeneratedPassword = 'short'
        $weak = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $weak.Ready | Should -Be $false
        ($weak.Errors -join ' ') | Should -Match 'Generated temporary password does not meet the policy'

        $script:Form.GeneratedPassword = ''
        $empty = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $empty.Ready | Should -Be $false
        ($empty.Errors -join ' ') | Should -Match 'Temporary password has not been generated'
    }

    It 'blocks live creation once the session creation limit has been reached' {
        $script:Form.DryRun = $false
        $script:Sync.CreatedCount = 10
        $plan = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $plan.Ready | Should -Be $false
        ($plan.Errors -join ' ') | Should -Match 'Session creation limit reached \(10 of 10\)'

        $script:Form.DryRun = $true
        $dry = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $dry.Ready | Should -Be $true
    }

    It 'rejects names that are empty or longer than the allowed length' {
        $script:Form.FirstName = ''
        $script:Check = New-OnboardTestUsernameCheck -Form $script:Form
        $noFirst = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $noFirst.Ready | Should -Be $false
        ($noFirst.Errors -join ' ') | Should -Match 'First name is required'

        $script:Form.FirstName = ('A' * 65)
        $script:Check = New-OnboardTestUsernameCheck -Form $script:Form
        $longFirst = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $longFirst.Ready | Should -Be $false
        ($longFirst.Errors -join ' ') | Should -Match 'First name must be 64 characters or fewer'
    }
}

Describe 'Get-OnboardPlan - warnings' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
        $script:Config = Get-OnboardSampleConfig
    }

    BeforeEach {
        $script:Sync = New-OnboardFakeSync -Config $script:Config
        $script:Form = New-OnboardTestForm
        $script:Check = New-OnboardTestUsernameCheck -Form $script:Form
    }

    It 'warns but stays ready for a disabled account or a password that never expires at first sign-in' {
        $script:Form.AccountEnabled = $false
        $script:Form.ForceChangePassword = $false
        $plan = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $plan.Ready | Should -Be $true
        $plan.AccountEnabled | Should -Be $false
        $plan.Password.ForceChange | Should -Be $false
        $warnings = ($plan.Warnings -join ' ')
        $warnings | Should -Match 'Password change at first sign-in is disabled'
        $warnings | Should -Match 'account will be created disabled'
    }

    It 'warns for a guest manager but does not block' {
        $script:Form.Manager = [pscustomobject]@{ Id = 'mgr-guest'; DisplayName = 'External Boss'; UserPrincipalName = 'boss_partner#EXT#@contoso.com'; AccountEnabled = $true; UserType = 'Guest' }
        $plan = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $plan.Ready | Should -Be $true
        ($plan.Warnings -join ' ') | Should -Match 'guest account'
    }

    It 'warns for a synced group, a name mismatch and records the details' {
        $itTeam = @($script:Sync.Tenant.Groups | Where-Object { $_.Key -eq 'it-team' })[0]
        $itTeam.IsSynced = $true
        $itTeam.NameMismatch = $true
        $itTeam.DisplayName = 'IT Team (Legacy)'
        $plan = Get-OnboardPlan -Form $script:Form -Config $script:Config -Sync $script:Sync -UsernameCheck $script:Check
        $plan.Ready | Should -Be $true
        $warnings = ($plan.Warnings -join ' ')
        $warnings | Should -Match 'synchronized from on-premises AD'
        $warnings | Should -Match 'differs from the configured displayName'
        $warnings | Should -Match 'IT Team \(Legacy\)'
        $plan.Groups[1].Detail | Should -Match 'tenant display name differs from configuration'
        $plan.Groups[1].Detail | Should -Match 'synced from on-premises AD'
    }
}
