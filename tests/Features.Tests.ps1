# ===================================================================================================
# v1.1.0 feature tests: logging names, permission profiles/readiness, role detection,
# contractor groups, hidden group-assigned licenses, logo helpers, settings and Graph errors.
# ===================================================================================================

Describe 'Get-OnboardLogPath' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
        $script:At = [datetime]::new(2026, 12, 25, 2, 31, 0)
    }

    It 'uses the regional short-date pattern, HHmm time and a year/month-name folder for the UK example' {
        $dir = Join-Path $TestDrive 'uk-logs'
        $path = Get-OnboardLogPath -Directory $dir -UserName 'jdoe' -At $script:At -Culture ([System.Globalization.CultureInfo]::GetCultureInfo('en-GB'))
        $path | Should -Be (Join-Path $dir '2026\December\jdoe_onboarding_25122026_0231.log')
    }

    It 'uses the regional short-date pattern for US culture' {
        $dir = Join-Path $TestDrive 'us-logs'
        $path = Get-OnboardLogPath -Directory $dir -UserName 'jdoe' -At $script:At -Culture ([System.Globalization.CultureInfo]::GetCultureInfo('en-US'))
        $path | Should -Be (Join-Path $dir '2026\December\jdoe_onboarding_12252026_0231.log')
    }

    It 'uses the regional short-date pattern for Spanish culture' {
        $dir = Join-Path $TestDrive 'es-logs'
        $path = Get-OnboardLogPath -Directory $dir -UserName 'jdoe' -At $script:At -Culture ([System.Globalization.CultureInfo]::GetCultureInfo('es-ES'))
        $path | Should -Be (Join-Path $dir '2026\December\jdoe_onboarding_25122026_0231.log')
    }

    It 'preserves dots and other username schemes in the file name' {
        $dir = Join-Path $TestDrive 'scheme-logs'
        $dot = Get-OnboardLogPath -Directory $dir -UserName 'john.doe' -At $script:At -Culture ([System.Globalization.CultureInfo]::GetCultureInfo('en-GB'))
        $dot | Should -Be (Join-Path $dir '2026\December\john.doe_onboarding_25122026_0231.log')
        $reverse = Get-OnboardLogPath -Directory $dir -UserName 'doej' -At $script:At -Culture ([System.Globalization.CultureInfo]::GetCultureInfo('en-US'))
        $reverse | Should -Be (Join-Path $dir '2026\December\doej_onboarding_12252026_0231.log')
    }

    It 'supports a different extension for the JSON summary beside the log' {
        $dir = Join-Path $TestDrive 'json-logs'
        $path = Get-OnboardLogPath -Directory $dir -UserName 'jdoe' -At $script:At -Culture ([System.Globalization.CultureInfo]::GetCultureInfo('en-GB')) -Extension '.json'
        $path | Should -Be (Join-Path $dir '2026\December\jdoe_onboarding_25122026_0231.json')
    }

    It 'adds a numeric suffix when a log or json file with the same name already exists' {
        $dir = Join-Path $TestDrive 'collision-logs'
        $folder = Join-Path $dir '2026\December'
        $null = New-Item -ItemType Directory -Path $folder -Force
        $first = Get-OnboardLogPath -Directory $dir -UserName 'jdoe' -At $script:At -Culture ([System.Globalization.CultureInfo]::GetCultureInfo('en-GB'))
        $first | Should -Be (Join-Path $dir '2026\December\jdoe_onboarding_25122026_0231.log')
        Set-Content -LiteralPath $first -Value 'x'
        $second = Get-OnboardLogPath -Directory $dir -UserName 'jdoe' -At $script:At -Culture ([System.Globalization.CultureInfo]::GetCultureInfo('en-GB'))
        $second | Should -Be (Join-Path $dir '2026\December\jdoe_onboarding_25122026_0231_2.log')
        Set-Content -LiteralPath $second -Value 'x'
        $third = Get-OnboardLogPath -Directory $dir -UserName 'jdoe' -At $script:At -Culture ([System.Globalization.CultureInfo]::GetCultureInfo('en-GB'))
        $third | Should -Be (Join-Path $dir '2026\December\jdoe_onboarding_25122026_0231_3.log')
        # A JSON summary with the same base name also triggers the next suffix for both extensions.
        $jsonOnly = Get-OnboardLogPath -Directory $dir -UserName 'amy.chen' -At $script:At -Culture ([System.Globalization.CultureInfo]::GetCultureInfo('en-GB'))
        Set-Content -LiteralPath ([System.IO.Path]::ChangeExtension($jsonOnly, '.json')) -Value '{}'
        $nextJson = Get-OnboardLogPath -Directory $dir -UserName 'amy.chen' -At $script:At -Culture ([System.Globalization.CultureInfo]::GetCultureInfo('en-GB')) -Extension '.json'
        $nextJson | Should -Be (Join-Path $dir '2026\December\amy.chen_onboarding_25122026_0231_2.json')
    }

    It 'uses the invariant English month name for the month folder regardless of date culture' {
        $dir = Join-Path $TestDrive 'month-name-logs'
        $at = [datetime]::new(2027, 1, 5, 9, 5, 0)
        $path = Get-OnboardLogPath -Directory $dir -UserName 'jdoe' -At $at -Culture ([System.Globalization.CultureInfo]::GetCultureInfo('de-DE'))
        $path | Should -Be (Join-Path $dir '2027\January\jdoe_onboarding_05012027_0905.log')

        $usPath = Get-OnboardLogPath -Directory $dir -UserName 'jdoe' -At $at -Culture ([System.Globalization.CultureInfo]::GetCultureInfo('en-US'))
        $usPath | Should -Be (Join-Path $dir '2027\January\jdoe_onboarding_01052027_0905.log')
    }

    It 'does not create folders when building the path' {
        $dir = Join-Path $TestDrive 'pure-logs'
        $path = Get-OnboardLogPath -Directory $dir -UserName 'jdoe' -At $script:At -Culture ([System.Globalization.CultureInfo]::GetCultureInfo('en-GB'))
        $path | Should -Not -BeNullOrEmpty
        (Test-Path -LiteralPath $dir) | Should -BeFalse
    }

    It 'builds the default snapshot file name with the culture date and time' {
        Get-OnboardPermissionSnapshotFileName -UserName 'john.doe' -At $script:At -Culture ([System.Globalization.CultureInfo]::GetCultureInfo('en-GB')) | Should -Be 'john.doe_permissions_25122026_0231.json'
        Get-OnboardPermissionSnapshotFileName -UserName 'doej' -At $script:At -Culture ([System.Globalization.CultureInfo]::GetCultureInfo('en-US')) | Should -Be 'doej_permissions_12252026_0231.json'
    }

    It 'sanitises the username and falls back to user when nothing usable remains' {
        $dir = Join-Path $TestDrive 'name-logs'
        $path = Get-OnboardLogPath -Directory $dir -UserName 'Jane Doe/Admin:*?' -At $script:At -Culture ([System.Globalization.CultureInfo]::GetCultureInfo('en-GB'))
        $path | Should -Be (Join-Path $dir '2026\December\JaneDoeAdmin_onboarding_25122026_0231.log')

        $fallback = Get-OnboardLogPath -Directory $dir -UserName '***' -At $script:At -Culture ([System.Globalization.CultureInfo]::GetCultureInfo('en-GB'))
        $fallback | Should -Be (Join-Path $dir '2026\December\user_onboarding_25122026_0231.log')
    }
}

Describe 'Permission profiles and readiness' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
        $script:SampleConfig = Get-OnboardSampleConfig
    }

    It 'detects the configured permission profile with provisioning as the default' {
        Get-OnboardPermissionProfile -Config $script:SampleConfig | Should -Be 'provisioning'
        $readonly = Get-OnboardTestConfig { param($c) $c.options.permissionProfile = 'readonly' }
        $readonly.Ok | Should -Be $true
        Get-OnboardPermissionProfile -Config $readonly.Config | Should -Be 'readonly'
        Get-OnboardPermissionProfile -Config $null | Should -Be 'provisioning'
    }

    It 'returns the four read-only scopes for the readonly profile' {
        $readonly = Get-OnboardTestConfig { param($c) $c.options.permissionProfile = 'readonly' }
        $scopes = @(Get-OnboardRequiredScopes -Config $readonly.Config)
        ($scopes -join ', ') | Should -Be 'User.Read, User.Read.All, Group.Read.All, Organization.Read.All'
        (@(Get-OnboardRequiredScopes -Config $script:SampleConfig -Profile 'readonly') -join ', ') | Should -Be 'User.Read, User.Read.All, Group.Read.All, Organization.Read.All'
    }

    It 'omits license and group write scopes when the provisioning catalogs are empty' {
        $empty = Get-OnboardTestConfig {
            param($c)
            $c.licenses = @()
            $c.groups = @()
            $c.options.contractor.excludeGroupKeys = @()
            $c.options.contractor.extraGroupKeys = @()
            $c.requirements.requireLicense = $false
            $c.requirements.requireAtLeastOneGroup = $false
            foreach ($d in $c.departments) { $d.licenseKeys = @(); $d.groupKeys = @() }
        }
        $empty.Ok | Should -Be $true
        (@(Get-OnboardRequiredScopes -Config $empty.Config) -join ', ') | Should -Be 'User.Read, User.ReadWrite.All, Directory.Read.All, LicenseAssignment.ReadWrite.All, UserAuthenticationMethod.ReadWrite.All, User-LifeCycleInfo.ReadWrite.All'
        (@(Get-OnboardRequiredScopes -Config $script:SampleConfig) -join ', ') | Should -Be 'User.Read, User.ReadWrite.All, Directory.Read.All, LicenseAssignment.ReadWrite.All, GroupMember.ReadWrite.All, UserAuthenticationMethod.ReadWrite.All, User-LifeCycleInfo.ReadWrite.All'
        $noFeatures = Get-OnboardTestConfig { param($c) $c.groups = @(); $c.options.temporaryAccessPass.enabled = $false; $c.options.lifecycle.enabled = $false; $c.options.contractor.excludeGroupKeys = @(); $c.options.contractor.extraGroupKeys = @(); $c.requirements.requireAtLeastOneGroup = $false; foreach ($d in $c.departments) { $d.groupKeys = @() } }
        $noFeatures.Ok | Should -Be $true
        (@(Get-OnboardRequiredScopes -Config $noFeatures.Config) -join ', ') | Should -Be 'User.Read, User.ReadWrite.All, Directory.Read.All, LicenseAssignment.ReadWrite.All'
    }

    It 'maps the least-privilege scopes required by each workflow operation' {
        $map = Get-OnboardOperationScopeMap -Config $script:SampleConfig
        @($map.Keys) | Should -Contain 'CreateUser'
        @($map.Keys) | Should -Contain 'AssignManager'
        @($map.Keys) | Should -Contain 'AssignLicenses'
        @($map.Keys) | Should -Contain 'AddGroupMembership'
        @($map.Keys) | Should -Contain 'VerifyAccount'
        (@($map['CreateUser']) -join ', ') | Should -Be 'User.ReadWrite.All'
        (@($map['AssignLicenses']) -join ', ') | Should -Be 'LicenseAssignment.ReadWrite.All'
        (@($map['AddGroupMembership']) -join ', ') | Should -Be 'GroupMember.ReadWrite.All'

        $readonlyMap = Get-OnboardOperationScopeMap -Config $script:SampleConfig -Profile 'readonly'
        (@($readonlyMap['CreateUser']) -join ', ') | Should -Be 'User.Read, User.Read.All'
        (@($readonlyMap['AddGroupMembership']) -join ', ') | Should -Be 'Group.Read.All'
        (@($readonlyMap['VerifyAccount']) -join ', ') | Should -Be 'User.Read.All'

        $empty = Get-OnboardTestConfig {
            param($c)
            $c.licenses = @()
            $c.groups = @()
            $c.options.contractor.excludeGroupKeys = @()
            $c.options.contractor.extraGroupKeys = @()
            $c.requirements.requireLicense = $false
            $c.requirements.requireAtLeastOneGroup = $false
            foreach ($d in $c.departments) { $d.licenseKeys = @(); $d.groupKeys = @() }
        }
        $emptyMap = Get-OnboardOperationScopeMap -Config $empty.Config
        (@($emptyMap['AssignLicenses']) -join ', ') | Should -Be 'LicenseAssignment.ReadWrite.All'
        @($emptyMap['AddGroupMembership']).Count | Should -Be 0
    }

    It 'reports every operation blocked while disconnected' {
        $sync = New-OnboardFakeSync -Config $script:SampleConfig -Disconnected
        $ops = @(Get-OnboardOperationReadiness -Config $script:SampleConfig -Sync $sync)
        $ops.Count | Should -Be 7
        @($ops | Where-Object { $_.Allowed }).Count | Should -Be 0
        foreach ($op in $ops) {
            $op.Reason | Should -Match 'not connected to Microsoft Graph'
            $op.Remediation | Should -Match 'Connect to Microsoft Graph'
            $op.Label | Should -Not -BeNullOrEmpty
        }
    }

    It 'marks every operation ready when connected with all required scopes' {
        $sync = New-OnboardFakeSync -Config $script:SampleConfig
        $ops = @(Get-OnboardOperationReadiness -Config $script:SampleConfig -Sync $sync)
        $ops.Count | Should -Be 7
        @($ops | Where-Object { -not $_.Allowed }).Count | Should -Be 0
        foreach ($op in $ops) {
            @($op.MissingScopes).Count | Should -Be 0
            $op.Reason | Should -Be ''
        }
    }

    It 'explains exactly which operation is blocked when a delegated scope is missing' {
        $sync = New-OnboardFakeSync -Config $script:SampleConfig
        $sync.GraphScopes = @('User.Read', 'User.ReadWrite.All', 'Directory.Read.All', 'GroupMember.ReadWrite.All', 'UserAuthenticationMethod.ReadWrite.All', 'User-LifeCycleInfo.ReadWrite.All')
        $ops = @(Get-OnboardOperationReadiness -Config $script:SampleConfig -Sync $sync)
        $licenses = @($ops | Where-Object { $_.Operation -eq 'AssignLicenses' })[0]
        $licenses.Allowed | Should -Be $false
        @($licenses.MissingScopes) | Should -Contain 'LicenseAssignment.ReadWrite.All'
        $licenses.Reason | Should -Match 'missing required delegated scope\(s\): LicenseAssignment.ReadWrite.All'
        $licenses.Remediation | Should -Match 'Disconnect, then Connect again'
        foreach ($name in @('CreateUser', 'AssignManager', 'AddGroupMembership', 'VerifyAccount')) {
            (@($ops | Where-Object { $_.Operation -eq $name })[0]).Allowed | Should -Be $true
        }
    }

    It 'blocks every write operation under the readonly profile, with profile-specific remediation' {
        $readonly = Get-OnboardTestConfig { param($c) $c.options.permissionProfile = 'readonly' }
        $sync = New-OnboardFakeSync -Config $readonly.Config
        $ops = @(Get-OnboardOperationReadiness -Config $readonly.Config -Sync $sync)
        $ops.Count | Should -Be 7
        @($ops | Where-Object { $_.Allowed }).Count | Should -Be 0
        foreach ($op in $ops) {
            $op.Reason | Should -Match 'read-only permission profile'
            $op.Remediation | Should -Match 'options\.permissionProfile to "provisioning"'
        }
    }

    It 'adds per-operation blocking errors to the plan under the readonly profile' {
        $readonly = Get-OnboardTestConfig { param($c) $c.options.permissionProfile = 'readonly' }
        $sync = New-OnboardFakeSync -Config $readonly.Config
        $form = New-OnboardTestForm
        $check = New-OnboardTestUsernameCheck -Form $form
        $plan = Get-OnboardPlan -Form $form -Config $readonly.Config -Sync $sync -UsernameCheck $check

        $plan.Ready | Should -Be $false
        $plan.PermissionProfile | Should -Be 'readonly'
        $plan.OperatorCapabilities.CanManageUsers | Should -Be $false
        @($plan.OperationReadiness).Count | Should -Be 7
        $joinedErrors = ($plan.Errors -join ' | ')
        $joinedErrors | Should -Match 'Operation "Create user account" is blocked'
        $joinedErrors | Should -Match 'Operation "Assign licenses" is blocked'
        $joinedErrors | Should -Match 'Operation "Add group memberships" is blocked'
        $joinedErrors | Should -Match 'Operation "Verify created account" is blocked'
        $text = Get-OnboardPlanText -Plan $plan
        $text | Should -Match 'Permission profile: readonly \(no write operations\)'
        $text | Should -Match 'Blocked operations \('
    }
}

Describe 'Role detection and advisory operator capabilities' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')

        function New-TestPermission {
            param(
                [string[]]$DirectoryRoles = @(),
                [string[]]$PimActiveRoles = @(),
                [string[]]$PimEligibleRoles = @(),
                [string[]]$CustomRoles = @(),
                [object[]]$AdministrativeUnitAssignments = @(),
                [string[]]$RoleAssignableGroups = @()
            )
            return @{
                Graph = @{
                    DirectoryRoles                = @($DirectoryRoles)
                    PimActiveRoles                = @($PimActiveRoles)
                    PimEligibleRoles              = @($PimEligibleRoles)
                    CustomRoles                   = @($CustomRoles)
                    AdministrativeUnitAssignments = @($AdministrativeUnitAssignments)
                    RoleAssignableGroups          = @($RoleAssignableGroups)
                    RoleDetectionNotes            = @()
                }
            }
        }
    }

    It 'stays inconclusive and leaves controls enabled when no role information is available' {
        $notConnected = Get-OnboardOperatorCapabilities -Permission $null -Profile 'provisioning'
        $notConnected.Inconclusive | Should -Be $true
        $notConnected.CanManageUsers | Should -Be $true
        $notConnected.CanManageLicenses | Should -Be $true
        $notConnected.CanManageGroups | Should -Be $true
        $notConnected.DetectionStatus | Should -Match 'Not connected'

        $empty = New-TestPermission
        $noRoles = Get-OnboardOperatorCapabilities -Permission $empty -Profile 'provisioning'
        $noRoles.Inconclusive | Should -Be $true
        $noRoles.CanManageUsers | Should -Be $true
        $noRoles.CanManageLicenses | Should -Be $true
        $noRoles.CanManageGroups | Should -Be $true
        ($noRoles.Notes -join ' ') | Should -Match 'No Entra ID directory roles were reported'
        ($noRoles.Notes -join ' ') | Should -Match 'advisory only'
    }

    It 'disables every write capability when the permission profile is readonly' {
        $readonly = Get-OnboardOperatorCapabilities -Permission (New-TestPermission -DirectoryRoles @('Global Administrator')) -Profile 'readonly'
        $readonly.CanManageUsers | Should -Be $false
        $readonly.CanManageLicenses | Should -Be $false
        $readonly.CanManageGroups | Should -Be $false
        $readonly.DetectionStatus | Should -Match 'Read-only permission profile'
        ($readonly.Notes -join ' ') | Should -Match 'read-only permission profile'
    }

    It 'grants all capabilities to a Global Administrator' {
        $caps = Get-OnboardOperatorCapabilities -Permission (New-TestPermission -DirectoryRoles @('Global Administrator')) -Profile 'provisioning'
        $caps.GlobalAdministrator | Should -Be $true
        $caps.CanManageUsers | Should -Be $true
        $caps.CanManageLicenses | Should -Be $true
        $caps.CanManageGroups | Should -Be $true
        $caps.Inconclusive | Should -Be $false
        $caps.DetectionStatus | Should -Match 'advisory'
    }

    It 'greys out only the sections a User Administrator cannot manage' {
        $caps = Get-OnboardOperatorCapabilities -Permission (New-TestPermission -DirectoryRoles @('User Administrator')) -Profile 'provisioning'
        $caps.UserAdministrator | Should -Be $true
        $caps.CanManageUsers | Should -Be $true
        $caps.CanManageLicenses | Should -Be $false
        $caps.CanManageGroups | Should -Be $false
        ($caps.Notes -join ' ') | Should -Match 'License assignment requires Global Administrator or License Administrator'
        ($caps.Notes -join ' ') | Should -Match 'Group membership changes require Global Administrator or Groups Administrator'
    }

    It 'greys out only the sections a License Administrator cannot manage' {
        $caps = Get-OnboardOperatorCapabilities -Permission (New-TestPermission -DirectoryRoles @('License Administrator')) -Profile 'provisioning'
        $caps.LicenseAdministrator | Should -Be $true
        $caps.CanManageLicenses | Should -Be $true
        $caps.CanManageUsers | Should -Be $false
        $caps.CanManageGroups | Should -Be $false
        ($caps.Notes -join ' ') | Should -Match 'User creation, manager assignment and profile fields require Global Administrator or User Administrator'
    }

    It 'greys out only the sections a Groups Administrator cannot manage' {
        $caps = Get-OnboardOperatorCapabilities -Permission (New-TestPermission -DirectoryRoles @('Groups Administrator')) -Profile 'provisioning'
        $caps.GroupsAdministrator | Should -Be $true
        $caps.CanManageGroups | Should -Be $true
        $caps.CanManageUsers | Should -Be $false
        $caps.CanManageLicenses | Should -Be $false
    }

    It 'treats PIM-eligible roles as inactive and tells the operator to activate them' {
        $caps = Get-OnboardOperatorCapabilities -Permission (New-TestPermission -PimEligibleRoles @('User Administrator')) -Profile 'provisioning'
        $caps.CanManageUsers | Should -Be $false
        $caps.CanManageLicenses | Should -Be $false
        $caps.CanManageGroups | Should -Be $false
        @($caps.EligibleRoles) | Should -Contain 'User Administrator'
        @($caps.ActiveRoles).Count | Should -Be 0
        ($caps.Notes -join ' ') | Should -Match 'PIM-eligible role "User Administrator" is not currently activated'
    }

    It 'counts PIM-active roles as active assignments' {
        $caps = Get-OnboardOperatorCapabilities -Permission (New-TestPermission -PimActiveRoles @('License Administrator')) -Profile 'provisioning'
        $caps.CanManageLicenses | Should -Be $true
        $caps.CanManageUsers | Should -Be $false
        @($caps.ActiveRoles) | Should -Contain 'License Administrator'
    }

    It 'keeps every section enabled for custom administrative roles and flags the result as inconclusive' {
        $caps = Get-OnboardOperatorCapabilities -Permission (New-TestPermission -CustomRoles @('Onboarding Operator')) -Profile 'provisioning'
        @($caps.CustomRoles) | Should -Contain 'Onboarding Operator'
        $caps.CanManageUsers | Should -Be $true
        $caps.CanManageLicenses | Should -Be $true
        $caps.CanManageGroups | Should -Be $true
        $caps.Inconclusive | Should -Be $true
        ($caps.Notes -join ' ') | Should -Match 'Custom directory role\(s\) detected \(Onboarding Operator\)'
    }

    It 'reports administrative-unit scoping and role-assignable group membership as advisory notes' {
        $perm = New-TestPermission -DirectoryRoles @('User Administrator') -AdministrativeUnitAssignments @([pscustomobject]@{ Role = 'User Administrator'; Scope = 'Contoso UK' }) -RoleAssignableGroups @('Helpdesk Admins')
        $caps = Get-OnboardOperatorCapabilities -Permission $perm -Profile 'provisioning'
        $caps.CanManageUsers | Should -Be $true
        @($caps.AdministrativeUnitRoles).Count | Should -Be 1
        @($caps.RoleAssignableGroups) | Should -Contain 'Helpdesk Admins'
        ($caps.Notes -join ' ') | Should -Match 'Role "User Administrator" is scoped to an administrative unit \(Contoso UK\)'
        ($caps.Notes -join ' ') | Should -Match 'Role-assignable group membership detected \(Helpdesk Admins\)'
    }
}

Describe 'Contractor group handling and hidden group-assigned licenses' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
        $script:SampleConfig = Get-OnboardSampleConfig
    }

    It 'returns the requested groups unchanged when Contractor mode is not selected' {
        $resolved = @(Resolve-OnboardContractorGroupKeys -Config $script:SampleConfig -GroupKeys @('all-staff', 'it-team') -Contractor $false)
        ($resolved -join ', ') | Should -Be 'all-staff, it-team'
    }

    It 'removes excluded groups when Contractor mode is selected' {
        $resolved = @(Resolve-OnboardContractorGroupKeys -Config $script:SampleConfig -GroupKeys @('all-staff', 'it-team') -Contractor $true)
        ($resolved -join ', ') | Should -Be 'it-team'
    }

    It 'removes excluded groups, adds extra contractor groups and de-duplicates case-insensitively' {
        $cfg = Get-OnboardTestConfig {
            param($c)
            $c.groups += [pscustomobject]@{ key = 'contractors'; displayName = 'Contractors'; id = '' }
            $c.options.contractor.excludeGroupKeys = @('all-staff')
            $c.options.contractor.extraGroupKeys = @('contractors', 'it-team')
        }
        $cfg.Ok | Should -Be $true
        $resolved = @(Resolve-OnboardContractorGroupKeys -Config $cfg.Config -GroupKeys @('All-Staff', 'IT-TEAM', 'it-team') -Contractor $true)
        ($resolved -join ', ') | Should -Be 'IT-TEAM, contractors'
    }

    It 'leaves groups unchanged when contractor mode is disabled in configuration' {
        $cfg = Get-OnboardTestConfig { param($c) $c.options.contractor.enabled = $false }
        $cfg.Ok | Should -Be $true
        $resolved = @(Resolve-OnboardContractorGroupKeys -Config $cfg.Config -GroupKeys @('all-staff', 'it-team') -Contractor $true)
        ($resolved -join ', ') | Should -Be 'all-staff, it-team'
    }

    It 'applies contractor group substitution in the plan and reports warnings' {
        $cfg = Get-OnboardTestConfig {
            param($c)
            $c.groups += [pscustomobject]@{ key = 'contractors'; displayName = 'Contractors'; id = '' }
            $c.options.contractor.excludeGroupKeys = @('all-staff')
            $c.options.contractor.extraGroupKeys = @('contractors')
        }
        $cfg.Ok | Should -Be $true
        $sync = New-OnboardFakeSync -Config $cfg.Config
        $form = New-OnboardTestForm
        $form['Contractor'] = $true
        $check = New-OnboardTestUsernameCheck -Form $form

        $plan = Get-OnboardPlan -Form $form -Config $cfg.Config -Sync $sync -UsernameCheck $check
        $plan.Ready | Should -Be $true
        $plan.Contractor | Should -Be $true
        (@($plan.Groups | ForEach-Object { $_.Key }) -join ', ') | Should -Be 'it-team, contractors'
        (@($plan.Groups | ForEach-Object { $_.DisplayName }) -join ', ') | Should -Not -Match 'All Staff'
        $joinedWarnings = ($plan.Warnings -join ' | ')
        $joinedWarnings | Should -Match 'Contractor mode: group "All Staff" is excluded'
        $joinedWarnings | Should -Match 'Contractor mode: group "Contractors" is added'
        $text = Get-OnboardPlanText -Plan $plan
        $text | Should -Match 'Contractor mode: On \(excluded groups removed, contractor groups added\)'
        $text | Should -Match 'Groups \(2\)'
        $text | Should -Match 'Contractors'
        $text | Should -Not -Match 'Add user to group All Staff'
    }

    It 'keeps excluded groups in the plan when Contractor mode is unchecked' {
        $sync = New-OnboardFakeSync -Config $script:SampleConfig
        $form = New-OnboardTestForm
        $check = New-OnboardTestUsernameCheck -Form $form
        $plan = Get-OnboardPlan -Form $form -Config $script:SampleConfig -Sync $sync -UsernameCheck $check

        $plan.Contractor | Should -Be $false
        (@($plan.Groups | ForEach-Object { $_.Key }) -join ', ') | Should -Be 'all-staff, it-team'
        ($plan.Warnings -join ' ') | Should -Not -Match 'Contractor mode'
        (Get-OnboardPlanText -Plan $plan) | Should -Not -Match 'Contractor mode'
    }

    It 'collects SKU part numbers assigned to resolved tenant groups' {
        $sync = New-OnboardFakeSync -Config $script:SampleConfig
        $sync.Tenant.GroupAssignedSkuPartNumbers = @('SPB')
        $sync.Tenant.Groups[1].AssignedSkuPartNumbers = @('POWER_BI_PRO')
        $sync.Tenant.Groups[2].AssignedSkuIds = @('sku-m365-e5')
        $parts = @(Get-OnboardGroupAssignedSkuPartNumbers -Sync $sync)
        $parts | Should -Contain 'SPB'
        $parts | Should -Contain 'POWER_BI_PRO'
        $parts | Should -Contain 'SPE_E5'
    }

    It 'returns no hidden licenses unless the option is enabled and a group carries the SKU' {
        $sync = New-OnboardFakeSync -Config $script:SampleConfig
        $sync.Tenant.GroupAssignedSkuPartNumbers = @('SPE_E3')
        @(Get-OnboardHiddenLicenseKeys -Config $script:SampleConfig -Sync $sync).Count | Should -Be 0

        $hiddenCfg = Get-OnboardTestConfig { param($c) $c.options.hideGroupAssignedLicenses = $true }
        $hiddenCfg.Ok | Should -Be $true
        $keys = @(Get-OnboardHiddenLicenseKeys -Config $hiddenCfg.Config -Sync $sync)
        ($keys -join ', ') | Should -Be 'm365-e3'
        @(Get-OnboardHiddenLicenseKeys -Config $hiddenCfg.Config -Sync (New-OnboardFakeSync -Config $hiddenCfg.Config)).Count | Should -Be 0
    }

    It 'removes hidden group-assigned licenses from the plan and explains why' {
        $hiddenCfg = Get-OnboardTestConfig { param($c) $c.options.hideGroupAssignedLicenses = $true }
        $hiddenCfg.Ok | Should -Be $true
        $sync = New-OnboardFakeSync -Config $hiddenCfg.Config
        $sync.Tenant.GroupAssignedSkuPartNumbers = @('SPE_E3')
        $form = New-OnboardTestForm
        $form['LicenseKeys'] = @('m365-e3', 'power-bi-pro')
        $check = New-OnboardTestUsernameCheck -Form $form

        $plan = Get-OnboardPlan -Form $form -Config $hiddenCfg.Config -Sync $sync -UsernameCheck $check
        $plan.Ready | Should -Be $true
        (@($plan.Licenses | ForEach-Object { $_.Key }) -join ', ') | Should -Be 'power-bi-pro'
        (@($plan.HiddenLicenseKeys) -join ', ') | Should -Be 'm365-e3'
        ($plan.Warnings -join ' ') | Should -Match 'is assigned through group membership and hidden by options\.hideGroupAssignedLicenses'
        $text = Get-OnboardPlanText -Plan $plan
        $text | Should -Match 'Hidden licenses: assigned through groups: m365-e3'
        $text | Should -Not -Match 'Microsoft 365 E3 \(SPE_E3\)'
        $text | Should -Match 'Power BI Pro \(POWER_BI_PRO\)'
    }

    It 'does not hide group-assigned licenses when the option is false' {
        $sync = New-OnboardFakeSync -Config $script:SampleConfig
        $sync.Tenant.GroupAssignedSkuPartNumbers = @('SPE_E3')
        $form = New-OnboardTestForm
        $form['LicenseKeys'] = @('m365-e3', 'power-bi-pro')
        $check = New-OnboardTestUsernameCheck -Form $form

        $plan = Get-OnboardPlan -Form $form -Config $script:SampleConfig -Sync $sync -UsernameCheck $check
        (@($plan.Licenses | ForEach-Object { $_.Key }) -join ', ') | Should -Be 'm365-e3, power-bi-pro'
        @($plan.HiddenLicenseKeys).Count | Should -Be 0
        ($plan.Warnings -join ' ') | Should -Not -Match 'hidden by options\.hideGroupAssignedLicenses'
    }
}

Describe 'Logo helpers and settings persistence' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
        $script:OriginalSettingsDirectory = $script:SettingsDirectory
        $script:OriginalSettingsFile = $script:SettingsFile
        $script:OriginalSavedSettings = $script:SavedSettings
    }

    AfterAll {
        $script:SettingsDirectory = $script:OriginalSettingsDirectory
        $script:SettingsFile = $script:OriginalSettingsFile
        $script:SavedSettings = $script:OriginalSavedSettings
    }

    It 'accepts only jpg, jpeg, png and gif logo extensions' {
        foreach ($path in @('logo.jpg', 'LOGO.JPEG', 'brand.png', 'C:\brand\mark.gif', 'assets/logo.PnG')) {
            Test-OnboardLogoExtension -Path $path | Should -Be $true
        }
        foreach ($path in @('', '   ', 'logo.bmp', 'logo.svg', 'logo.webp', 'logo', 'C:\brand\logo.png.exe')) {
            Test-OnboardLogoExtension -Path $path | Should -Be $false
        }
    }

    It 'resolves relative logo paths against the configuration folder and keeps rooted paths' {
        $cfgPath = Join-Path $TestDrive 'cfg\onboarding.config.json'
        $relative = Resolve-OnboardLogoPath -LogoPath 'brand\logo.png' -ConfigPath $cfgPath
        $relative | Should -Be ([System.IO.Path]::GetFullPath((Join-Path $TestDrive 'cfg\brand\logo.png')))

        $parent = Resolve-OnboardLogoPath -LogoPath '..\shared\logo.png' -ConfigPath $cfgPath
        $parent | Should -Be ([System.IO.Path]::GetFullPath((Join-Path $TestDrive 'shared\logo.png')))

        $rooted = Join-Path $TestDrive 'rooted-logo.gif'
        Resolve-OnboardLogoPath -LogoPath $rooted -ConfigPath $cfgPath | Should -Be ([System.IO.Path]::GetFullPath($rooted))
        Resolve-OnboardLogoPath -LogoPath '' -ConfigPath $cfgPath | Should -Be ''
    }

    It 'persists only non-sensitive settings fields and reads them back' {
        $script:SettingsDirectory = Join-Path $TestDrive 'appdata\settings'
        $script:SettingsFile = Join-Path $script:SettingsDirectory 'settings.json'
        $script:SavedSettings = @{ ConfigPath = $null; LogDirectory = $null; LogoPath = $null }

        Save-OnboardSettings -ConfigPathValue 'C:\Config\onboarding.config.json' -LogDirectoryValue 'C:\Logs\Onboarding' -LogoPathValue 'C:\Brand\logo.png'
        $raw = Get-Content -LiteralPath $script:SettingsFile -Raw
        $json = $raw | ConvertFrom-Json
        (@($json.PSObject.Properties.Name | Sort-Object) -join ', ') | Should -Be 'ConfigPath, LogDirectory, LogoPath, UpdatedUtc, Version'
        $json.Version | Should -Be $script:ToolVersion
        $json.ConfigPath | Should -Be 'C:\Config\onboarding.config.json'
        $json.LogDirectory | Should -Be 'C:\Logs\Onboarding'
        $json.LogoPath | Should -Be 'C:\Brand\logo.png'
        $raw | Should -Not -Match 'password|token|secret'

        $read = Read-OnboardSettings
        $read.ConfigPath | Should -Be 'C:\Config\onboarding.config.json'
        $read.LogDirectory | Should -Be 'C:\Logs\Onboarding'
        $read.LogoPath | Should -Be 'C:\Brand\logo.png'
    }

    It 'preserves the remembered logo path when settings are saved without a logo value' {
        $script:SettingsDirectory = Join-Path $TestDrive 'appdata-preserve'
        $script:SettingsFile = Join-Path $script:SettingsDirectory 'settings.json'
        Save-OnboardSettings -ConfigPathValue 'C:\Config\onboarding.config.json' -LogDirectoryValue 'C:\Logs' -LogoPathValue 'C:\Brand\logo.png'
        $script:SavedSettings = Read-OnboardSettings

        Save-OnboardSettings -ConfigPathValue 'C:\Config\onboarding.config.json' -LogDirectoryValue 'D:\Logs'
        $read = Read-OnboardSettings
        $read.LogoPath | Should -Be 'C:\Brand\logo.png'
        $read.LogDirectory | Should -Be 'D:\Logs'

        Save-OnboardSettings -ConfigPathValue 'C:\Config\onboarding.config.json' -LogDirectoryValue 'D:\Logs' -LogoPathValue ''
        $readCleared = Read-OnboardSettings
        $readCleared.LogoPath | Should -BeNullOrEmpty
    }

    It 'returns empty defaults when the settings file is missing or corrupt' {
        $script:SettingsDirectory = Join-Path $TestDrive 'appdata-missing'
        $script:SettingsFile = Join-Path $script:SettingsDirectory 'settings.json'
        $missing = Read-OnboardSettings
        $missing.ConfigPath | Should -BeNullOrEmpty
        $missing.LogDirectory | Should -BeNullOrEmpty
        $missing.LogoPath | Should -BeNullOrEmpty

        $null = New-Item -ItemType Directory -Path $script:SettingsDirectory -Force
        Set-Content -LiteralPath $script:SettingsFile -Value '{ not json'
        $corrupt = Read-OnboardSettings
        $corrupt.ConfigPath | Should -BeNullOrEmpty
        $corrupt.LogoPath | Should -BeNullOrEmpty
    }
}

Describe 'Graph error extraction and partial-success result text' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')

        function New-TestErrorRecord {
            param(
                [string]$Message = 'Graph call failed',
                [string]$DetailsJson = '',
                [string]$InnerMessage = ''
            )
            $ex = if ($InnerMessage) {
                [System.Exception]::new($Message, [System.Exception]::new($InnerMessage))
            } else {
                [System.Exception]::new($Message)
            }
            $record = [System.Management.Automation.ErrorRecord]::new($ex, 'TestGraphError', [System.Management.Automation.ErrorCategory]::NotSpecified, $null)
            if ($DetailsJson) { $record.ErrorDetails = [System.Management.Automation.ErrorDetails]::new($DetailsJson) }
            return $record
        }
    }

    It 'extracts the Graph error code from the error details JSON and maps it to remediation' {
        $record = New-TestErrorRecord -Message 'Insufficient privileges' -DetailsJson '{"error":{"code":"Authorization_RequestDenied","message":"Insufficient privileges to complete the operation."}}'
        $info = Get-OnboardGraphErrorInfo -ErrorRecord $record
        $info.Code | Should -Be 'Authorization_RequestDenied'
        $info.Message | Should -Match 'Insufficient privileges'
        $info.Remediation | Should -Match "Entra ID directory role"
        $info.Remediation | Should -Match 'Disconnect, then Connect again'
    }

    It 'maps common Graph error codes to specific remediation guidance' {
        $bad = Get-OnboardGraphErrorInfo -ErrorRecord (New-TestErrorRecord -DetailsJson '{"error":{"code":"Request_BadRequest","message":"Invalid value."}}')
        $bad.Code | Should -Be 'Request_BadRequest'
        $bad.Remediation | Should -Match 'rejected by Microsoft Graph'

        $throttle = Get-OnboardGraphErrorInfo -ErrorRecord (New-TestErrorRecord -DetailsJson '{"error":{"code":"TooManyRequests","message":"Too many requests."}}')
        $throttle.Remediation | Should -Match 'throttled'

        $notFound = Get-OnboardGraphErrorInfo -ErrorRecord (New-TestErrorRecord -DetailsJson '{"error":{"code":"Request_ResourceNotFound","message":"Not found."}}')
        $notFound.Remediation | Should -Match 'Refresh the connection inventory'

        $auth = Get-OnboardGraphErrorInfo -ErrorRecord (New-TestErrorRecord -DetailsJson '{"error":{"code":"InvalidAuthenticationToken","message":"Access token expired."}}')
        $auth.Remediation | Should -Match 'session is no longer valid'
    }

    It 'falls back to HTTP status from the inner exception and still never exposes credentials' {
        $record = New-TestErrorRecord -Message 'Forbidden' -InnerMessage 'Response status code does not indicate success: 403 (Forbidden).'
        $info = Get-OnboardGraphErrorInfo -ErrorRecord $record
        $info.Code | Should -Be ''
        $info.HttpStatus | Should -Be '403'
        $info.Remediation | Should -Match 'HTTP 403|Entra ID directory role'
        ($info | ConvertTo-Json -Depth 4) | Should -Not -Match 'Bearer |access_token|password'
    }

    It 'handles a missing ErrorRecord and non-JSON details without throwing' {
        $none = Get-OnboardGraphErrorInfo -ErrorRecord $null
        $none.Code | Should -Be ''
        $none.Message | Should -Be 'Unknown error.'
        $none.Remediation | Should -Match 'not deleted automatically'

        $plain = Get-OnboardGraphErrorInfo -ErrorRecord (New-TestErrorRecord -Message 'Gateway failed' -DetailsJson 'upstream gateway error')
        $plain.Code | Should -Be ''
        $plain.Message | Should -Match 'Gateway failed'
        $plain.Message | Should -Match 'upstream gateway error'
        $plain.Remediation | Should -Match 'Check the Microsoft Graph error details'
    }

    It 'renders distinct partial-success step labels, Graph error codes and remediation without a password' {
        $result = [pscustomobject]@{
            RunId           = '11111111-2222-3333-4444-555555555555'
            Mode            = 'Live'
            Outcome         = 'CreatedWithWarnings'
            OperatorAccount = 'ops@contoso.com'
            CreatedUser     = [pscustomobject]@{ Id = 'user-id'; DisplayName = 'John Doe'; UserPrincipalName = 'jdoe@contoso.com' }
            Request         = [pscustomobject]@{ DisplayName = 'John Doe'; UserPrincipalName = 'jdoe@contoso.com' }
            SummaryPath     = 'C:\Logs\summary.json'
            LogFile         = 'C:\Logs\session.log'
            Steps           = @(
                [pscustomobject]@{ Key = 'create'; Title = 'Create user account "John Doe" (jdoe@contoso.com)'; Status = 'Success'; Message = 'Created user.'; Label = 'User created successfully'; ErrorCode = ''; Remediation = ''; DurationMs = 10 }
                [pscustomobject]@{ Key = 'manager'; Title = 'Assign manager'; Status = 'Failed'; Message = 'Forbidden'; Label = 'Manager assignment failed'; ErrorCode = 'Authorization_RequestDenied'; Remediation = 'Check the operator Entra ID role.'; DurationMs = 5 }
                [pscustomobject]@{ Key = 'licenses'; Title = 'Assign licenses (SPE_E3)'; Status = 'Failed'; Message = 'Forbidden'; Label = 'License assignment failed'; ErrorCode = 'Authorization_RequestDenied'; Remediation = 'Check the delegated scope.'; DurationMs = 5 }
                [pscustomobject]@{ Key = 'group:it-team'; Title = 'Add user to group IT Team'; Status = 'Failed'; Message = 'Conflict'; Label = 'Group membership failed'; ErrorCode = 'Request_Conflict'; Remediation = 'Review the group membership.'; DurationMs = 5 }
                [pscustomobject]@{ Key = 'verify'; Title = 'Verify the created account'; Status = 'Failed'; Message = 'Not found'; Label = 'Verification failed'; ErrorCode = 'Request_ResourceNotFound'; Remediation = 'Refresh the inventory.'; DurationMs = 5 }
            )
            Errors          = @('Manager assignment failed: Forbidden (Graph error code: Authorization_RequestDenied)', 'License assignment failed: Forbidden (Graph error code: Authorization_RequestDenied)')
            Warnings        = @('The user was created, but one or more follow-up steps failed. The account was NOT deleted automatically.')
        }

        $text = Get-OnboardResultText -Result $result
        $text | Should -Match 'USER CREATED - one or more follow-up steps failed'
        $text | Should -Match 'User created successfully: Create user account'
        $text | Should -Match 'Manager assignment failed: Assign manager'
        $text | Should -Match 'License assignment failed: Assign licenses'
        $text | Should -Match 'Group membership failed: Add user to group IT Team'
        $text | Should -Match 'Verification failed: Verify the created account'
        $text | Should -Match 'Graph error code : Authorization_RequestDenied'
        $text | Should -Match 'Graph error code : Request_Conflict'
        $text | Should -Match 'Remediation      : Check the operator Entra ID role\.'
        $text | Should -Match 'Remediation      : Check the delegated scope\.'
        $text | Should -Not -Match 'Password\s*:'
    }

    It 'uses distinct headlines for success, dry run and failure results' {
        $base = @{ RunId = 'run'; Mode = 'Live'; OperatorAccount = 'ops@contoso.com'; CreatedUser = $null; Request = $null; SummaryPath = $null; LogFile = $null; Steps = @(); Errors = @(); Warnings = @() }

        $created = [pscustomobject]($base + @{ Outcome = 'Created' })
        (Get-OnboardResultText -Result $created) | Should -Match 'USER CREATED SUCCESSFULLY'
        $dry = [pscustomobject]($base + @{ Outcome = 'DryRun' })
        (Get-OnboardResultText -Result $dry) | Should -Match 'DRY RUN COMPLETE - no changes were made'
        $failed = [pscustomobject]($base + @{ Outcome = 'Failed' })
        (Get-OnboardResultText -Result $failed) | Should -Match 'ONBOARDING DID NOT COMPLETE'
    }
}
