# ===================================================================================================
# Worker create/dry-run tests (Microsoft Graph is replaced by an in-memory fake)
# ===================================================================================================

Describe 'Invoke-OnboardCreate' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
        $script:SampleConfig = Get-OnboardSampleConfig
        $script:CreatedUserId = 'created-user-id'

        # In-memory stand-in for Microsoft Graph. It records every call and lets each test toggle failures.
        function Invoke-MgGraphRequest {
            [CmdletBinding()]
            param(
                [Parameter(Mandatory)][string]$Method,
                [Parameter(Mandatory)][string]$Uri,
                [string]$Body,
                [string]$ContentType,
                [string]$OutputType
            )
            $script:GraphCalls.Add([pscustomobject]@{ Method = $Method; Uri = $Uri; Body = $Body })

            if ($Method -eq 'GET' -and $Uri.StartsWith('/users?')) {
                $values = @()
                $logical = [uri]::UnescapeDataString($Uri)
                if (-not [string]::IsNullOrEmpty($script:ConflictUpn) -and $logical.Contains($script:ConflictUpn)) {
                    $values = @([pscustomobject]@{ id = 'existing-user-id'; userPrincipalName = $script:ConflictUpn; mailNickname = 'jdoe'; displayName = 'Existing User' })
                }
                return [pscustomobject]@{ value = $values }
            }
            if ($Method -eq 'POST' -and $Uri -eq '/users') {
                if ($script:FailUsers) { throw 'Simulated user creation failure' }
                $parsed = $Body | ConvertFrom-Json
                return [pscustomobject]@{ id = $script:CreatedUserId; userPrincipalName = [string]$parsed.userPrincipalName; displayName = [string]$parsed.displayName }
            }
            if ($Method -eq 'POST' -and $Uri.EndsWith('/assignLicense')) {
                if ($script:FailLicenses) { throw 'Simulated license assignment failure' }
                return $null
            }
            if ($Method -eq 'POST' -and $Uri.StartsWith('/groups/') -and $Uri.EndsWith('/members/$ref')) {
                if ($script:FailGroups) { throw 'Simulated group membership failure' }
                return $null
            }
            if ($Method -eq 'GET' -and $Uri.StartsWith('/users/' + $script:CreatedUserId)) {
                if ($script:FailVerify) { throw 'Simulated verification failure' }
                return [pscustomobject]@{
                    id                = $script:CreatedUserId
                    displayName       = 'John Doe'
                    userPrincipalName = 'jdoe@contoso.com'
                    mailNickname      = 'jdoe'
                    accountEnabled    = $true
                    mail              = 'jdoe@contoso.com'
                }
            }
            throw ('Unexpected Microsoft Graph call in test fake: {0} {1}' -f $Method, $Uri)
        }
    }

    BeforeEach {
        $script:GraphCalls = [System.Collections.Generic.List[object]]::new()
        $script:ConflictUpn = $null
        $script:FailUsers = $false
        $script:FailLicenses = $false
        $script:FailGroups = $false
        $script:FailVerify = $false
        $script:LogDir = Join-Path $TestDrive ('logs-' + [guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $script:LogDir -Force
        $script:LogFile = Join-Path $script:LogDir 'session.log'
    }

    Context 'Dry run' {
        It 'returns a dry-run result with resolved access, no Graph writes and no password in outputs' {
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $pwd = New-OnboardPassword -Length 24
            $request = New-OnboardTestCreateRequest -Password $pwd -DryRun $true

            $result = Invoke-OnboardCreate -Sync $sync -Request $request

            $result.Outcome | Should -Be 'DryRun'
            $result.Mode | Should -Be 'DryRun'
            $result.DryRun | Should -Be $true
            @($result.Errors).Count | Should -Be 0
            @($result.Steps).Count | Should -Be 5
            @($result.Steps | Where-Object { $_.Status -ne 'DryRun' }).Count | Should -Be 0
            $result.Request.Department | Should -Be 'Information Technology'
            $result.Request.JobTitle | Should -Be 'IT Support Technician'
            $result.Request.Office | Should -Be 'New York HQ'
            $result.Request.Company | Should -Be 'Contoso Ltd'
            $result.Request.PreferredLanguage | Should -Be 'en-US'
            $result.Request.UserPrincipalName | Should -Be 'jdoe@contoso.com'
            @($result.Request.Licenses).Count | Should -Be 1
            $result.Request.Licenses[0].DisplayName | Should -Be 'Microsoft 365 E3'
            $result.Request.Licenses[0].SkuPartNumber | Should -Be 'SPE_E3'
            @($result.Request.Groups).Count | Should -Be 2
            (@($result.Request.Groups | ForEach-Object { $_.DisplayName }) -join ', ') | Should -Be 'All Staff, IT Team'
            $result.Request.PasswordMode | Should -Be 'Generated'
            $result.CreatedUser | Should -BeNullOrEmpty
            $sync.CreatedCount | Should -Be 0
            $sync.LastResult.RunId | Should -Be $result.RunId
            @($script:GraphCalls | Where-Object { $_.Method -ne 'GET' }).Count | Should -Be 0
            @($script:GraphCalls).Count | Should -Be 1

            # Summaries and logs contain the validated request but never the password.
            $result.SummaryPath | Should -Not -BeNullOrEmpty
            (Test-Path -LiteralPath $result.SummaryPath) | Should -BeTrue
            $summaryRaw = Get-Content -LiteralPath $result.SummaryPath -Raw
            $summary = $summaryRaw | ConvertFrom-Json
            $summary.Outcome | Should -Be 'DryRun'
            $summary.Mode | Should -Be 'DryRun'
            $summary.Operator | Should -Be 'ops@contoso.com'
            $summary.TenantId | Should -Be 'tenant-id'
            $summary.Request.Department | Should -Be 'Information Technology'
            $summary.Request.Company | Should -Be 'Contoso Ltd'
            $summary.Request.UserPrincipalName | Should -Be 'jdoe@contoso.com'
            @($summary.Request.Licenses).Count | Should -Be 1
            $summary.Request.Licenses[0].DisplayName | Should -Be 'Microsoft 365 E3'
            @($summary.Request.Groups).Count | Should -Be 2
            $summary.Request.PSObject.Properties.Name | Should -Not -Contain 'Password'
            $summary.Request.PSObject.Properties.Name | Should -Not -Contain 'CustomPassword'

            $summaryRaw | Should -Not -Match ([regex]::Escape($pwd))
            $logRaw = Get-Content -LiteralPath $script:LogFile -Raw
            $logRaw | Should -Not -Match ([regex]::Escape($pwd))
            $logRaw | Should -Match 'DRYRUN'
            $resultJson = $result | ConvertTo-Json -Depth 12
            $resultJson | Should -Not -Match ([regex]::Escape($pwd))
            $resultJson | Should -Not -Match '"Password"\s*:'

            $summaryText = Get-OnboardRunSummaryText -Result $result
            $summaryText | Should -Match 'DRY RUN COMPLETE'
            $summaryText | Should -Match 'Microsoft 365 E3'
            $summaryText | Should -Match 'IT Team'
            $summaryText | Should -Not -Match ([regex]::Escape($pwd))
        }

        It 'derives department, office and company from configuration ids instead of trusting client text' {
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $request = New-OnboardTestCreateRequest -DryRun $true
            $request.DepartmentId = 'finance'
            $request.LocationId = 'london'
            $request.UsageLocation = 'GB'
            $request.Department = 'Spoofed Department'
            $request.Office = 'Spoofed Office'
            $request.Company = 'Spoofed Company'
            $request.JobTitle = 'Controller'

            $result = Invoke-OnboardCreate -Sync $sync -Request $request

            $result.Outcome | Should -Be 'DryRun'
            $result.Request.Department | Should -Be 'Finance'
            $result.Request.Office | Should -Be 'London Office'
            $result.Request.Company | Should -Be 'Contoso Ltd'
            $result.Request.PreferredLanguage | Should -Be 'en-GB'
            $result.Request.UsageLocation | Should -Be 'GB'
            $result.Request.JobTitle | Should -Be 'Controller'
        }

        It 'fails when the identity is taken between the UI check and execution' {
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $script:ConflictUpn = 'jdoe@contoso.com'
            $request = New-OnboardTestCreateRequest -DryRun $true

            $result = Invoke-OnboardCreate -Sync $sync -Request $request

            $result.Outcome | Should -Be 'Failed'
            ($result.Errors -join ' ') | Should -Match 'is already in use'
            @($script:GraphCalls | Where-Object { $_.Method -ne 'GET' }).Count | Should -Be 0
            $sync.CreatedCount | Should -Be 0
            $sync.LastResult.RunId | Should -Be $result.RunId
            $sync.LastError | Should -Not -BeNullOrEmpty
        }

        It 'rejects missing department, location and job title requirements worker-side' {
            $cases = @(
                @{ Name = 'blank department'; DepartmentId = ''; Expected = 'valid department is required' },
                @{ Name = 'unknown department'; DepartmentId = 'ghost-dept'; Expected = 'Department id "ghost-dept" is not defined' },
                @{ Name = 'blank location'; LocationId = ''; Expected = 'valid location is required' },
                @{ Name = 'unknown location'; LocationId = 'ghost-site'; Expected = 'Location id "ghost-site" is not defined' },
                @{ Name = 'blank job title'; JobTitle = ''; Expected = 'job title is required' },
                @{ Name = 'oversized job title'; JobTitle = ('T' * 129); Expected = 'Job title must be 128 characters' }
            )
            foreach ($case in $cases) {
                $script:GraphCalls.Clear()
                $sync = New-OnboardFakeSync -Config $script:SampleConfig
                $sync.LogDirectory = $script:LogDir
                $sync.LogFile = $script:LogFile
                $request = New-OnboardTestCreateRequest -DryRun $true
                $request.DepartmentId = 'it'
                $request.LocationId = 'hq-nyc'
                $request.JobTitle = 'IT Support Technician'
                if ($case.ContainsKey('DepartmentId')) { $request.DepartmentId = $case.DepartmentId }
                if ($case.ContainsKey('LocationId')) { $request.LocationId = $case.LocationId }
                if ($case.ContainsKey('JobTitle')) { $request.JobTitle = $case.JobTitle }

                $result = Invoke-OnboardCreate -Sync $sync -Request $request

                $result.Outcome | Should -Be 'Failed' -Because $case.Name
                ($result.Errors -join ' ') | Should -Match ([regex]::Escape($case.Expected)) -Because $case.Name
                @($script:GraphCalls).Count | Should -Be 0 -Because $case.Name
                $sync.CreatedCount | Should -Be 0 -Because $case.Name
            }
        }

        It 'rejects an invalid usage location, domain, username or password worker-side' {
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile

            $badUsage = New-OnboardTestCreateRequest -DryRun $true
            $badUsage.UsageLocation = 'ZZ'
            $r1 = Invoke-OnboardCreate -Sync $sync -Request $badUsage
            $r1.Outcome | Should -Be 'Failed'
            ($r1.Errors -join ' ') | Should -Match 'valid usage location is required'

            $badDomain = New-OnboardTestCreateRequest -DryRun $true
            $badDomain.Domain = 'evil.example'
            $badDomain.Upn = 'jdoe@evil.example'
            $r2 = Invoke-OnboardCreate -Sync $sync -Request $badDomain
            $r2.Outcome | Should -Be 'Failed'
            ($r2.Errors -join ' ') | Should -Match 'not listed in organization.allowedDomains'

            $badUpn = New-OnboardTestCreateRequest -DryRun $true
            $badUpn.Upn = 'someone.else@contoso.com'
            $r3 = Invoke-OnboardCreate -Sync $sync -Request $badUpn
            $r3.Outcome | Should -Be 'Failed'
            ($r3.Errors -join ' ') | Should -Match 'UPN in the request does not match'

            $reservedVariant = Get-OnboardTestConfig { param($c) $c.username.reserved += 'jdoe' }
            $reservedVariant.Ok | Should -Be $true
            $syncReserved = New-OnboardFakeSync -Config $reservedVariant.Config
            $syncReserved.LogFile = $script:LogFile
            $syncReserved.LogDirectory = $script:LogDir
            $r4 = Invoke-OnboardCreate -Sync $syncReserved -Request (New-OnboardTestCreateRequest -DryRun $true)
            $r4.Outcome | Should -Be 'Failed'
            ($r4.Errors -join ' ') | Should -Match 'is reserved by the configuration'

            $weakPwd = New-OnboardTestCreateRequest -DryRun $true
            $weakPwd.Password = 'abc'
            $r5 = Invoke-OnboardCreate -Sync $sync -Request $weakPwd
            $r5.Outcome | Should -Be 'Failed'
            ($r5.Errors -join ' ') | Should -Match 'temporary password does not meet the policy'

            $noPwd = New-OnboardTestCreateRequest -DryRun $true
            $noPwd.Password = ''
            $r6 = Invoke-OnboardCreate -Sync $sync -Request $noPwd
            $r6.Outcome | Should -Be 'Failed'
            ($r6.Errors -join ' ') | Should -Match 'temporary password is missing'

            @($script:GraphCalls).Count | Should -Be 0
            $sync.CreatedCount | Should -Be 0
        }

        It 'rejects invalid license and group selections and seat shortages worker-side' {
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile

            $badLicense = New-OnboardTestCreateRequest -DryRun $true
            $badLicense.LicenseKeys = @('ghost-license')
            $r1 = Invoke-OnboardCreate -Sync $sync -Request $badLicense
            $r1.Outcome | Should -Be 'Failed'
            ($r1.Errors -join ' ') | Should -Match 'License key "ghost-license" is not in the configuration'

            $badGroup = New-OnboardTestCreateRequest -DryRun $true
            $badGroup.GroupKeys = @('ghost-group')
            $r2 = Invoke-OnboardCreate -Sync $sync -Request $badGroup
            $r2.Outcome | Should -Be 'Failed'
            ($r2.Errors -join ' ') | Should -Match 'Group key "ghost-group" is not in the configuration'

            $sku = @($sync.Tenant.Skus | Where-Object { $_.SkuPartNumber -eq 'SPE_E3' })[0]
            $sku.EnabledSeats = 5
            $sku.Consumed = 5
            $r3 = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -DryRun $true)
            $r3.Outcome | Should -Be 'Failed'
            ($r3.Errors -join ' ') | Should -Match '0 seat\(s\) available but 1 needed'

            $dynamicGroup = Get-OnboardTestConfig { param($c) $c.groups[1].displayName = 'All Staff' }
            $dynamicGroup.Ok | Should -Be $true
            $syncDynamic = New-OnboardFakeSync -Config $dynamicGroup.Config
            (@($syncDynamic.Tenant.Groups | Where-Object { $_.Key -eq 'all-staff' }))[0].IsDynamic = $true
            $r4 = Invoke-OnboardCreate -Sync $syncDynamic -Request (New-OnboardTestCreateRequest -DryRun $true)
            $r4.Outcome | Should -Be 'Failed'
            ($r4.Errors -join ' ') | Should -Match 'dynamic membership and cannot be assigned manually'

            @($script:GraphCalls).Count | Should -Be 0
        }

        It 'blocks when Graph is not connected, tenant inventory is missing or a scope is missing' {
            $disconnected = New-OnboardFakeSync -Config $script:SampleConfig -Disconnected
            $disconnected.LogDirectory = $script:LogDir
            $disconnected.LogFile = $script:LogFile
            $r1 = Invoke-OnboardCreate -Sync $disconnected -Request (New-OnboardTestCreateRequest -DryRun $true)
            $r1.Outcome | Should -Be 'Failed'
            ($r1.Errors -join ' ') | Should -Match 'Microsoft Graph is not connected'

            $notLoaded = New-OnboardFakeSync -Config $script:SampleConfig
            $notLoaded.LogDirectory = $script:LogDir
            $notLoaded.LogFile = $script:LogFile
            $notLoaded.Tenant.Loaded = $false
            $r2 = Invoke-OnboardCreate -Sync $notLoaded -Request (New-OnboardTestCreateRequest -DryRun $true)
            $r2.Outcome | Should -Be 'Failed'
            ($r2.Errors -join ' ') | Should -Match 'Tenant inventory is not loaded'

            $noScope = New-OnboardFakeSync -Config $script:SampleConfig
            $noScope.LogDirectory = $script:LogDir
            $noScope.LogFile = $script:LogFile
            $noScope.GraphScopes = @($noScope.GraphScopes | Where-Object { $_ -ne 'GroupMember.ReadWrite.All' })
            $r3 = Invoke-OnboardCreate -Sync $noScope -Request (New-OnboardTestCreateRequest -DryRun $true)
            $r3.Outcome | Should -Be 'Failed'
            ($r3.Errors -join ' ') | Should -Match 'missing required scope'
            ($r3.Errors -join ' ') | Should -Match 'GroupMember\.ReadWrite\.All'

            @($script:GraphCalls).Count | Should -Be 0
        }

        It 'skips the JSON summary when logging.writeJsonSummary is false' {
            $noSummary = Get-OnboardTestConfig { param($c) $c.logging.writeJsonSummary = $false }
            $noSummary.Ok | Should -Be $true
            $sync = New-OnboardFakeSync -Config $noSummary.Config
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile

            $result = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -DryRun $true)

            $result.Outcome | Should -Be 'DryRun'
            $result.SummaryPath | Should -BeNullOrEmpty
            @(Get-ChildItem -LiteralPath $script:LogDir -Filter 'OnboardingRun_*.json').Count | Should -Be 0
        }
    }

    Context 'Live creation' {
        It 'creates the user with the full Graph payload, post-create steps and a password-free audit summary' {
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $pwd = New-OnboardPassword -Length 24
            $request = New-OnboardTestCreateRequest -Password $pwd -DryRun $false -Confirmation 'jdoe@contoso.com'

            $result = Invoke-OnboardCreate -Sync $sync -Request $request

            $result.Outcome | Should -Be 'Created'
            $result.Mode | Should -Be 'Live'
            $result.DryRun | Should -Be $false
            @($result.Errors).Count | Should -Be 0
            @($result.Steps).Count | Should -Be 5
            @($result.Steps | Where-Object { $_.Status -ne 'Success' }).Count | Should -Be 0
            $result.CreatedUser.Id | Should -Be $script:CreatedUserId
            $result.CreatedUser.UserPrincipalName | Should -Be 'jdoe@contoso.com'
            $sync.CreatedCount | Should -Be 1
            $sync.LastError | Should -BeNullOrEmpty

            $posts = @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' })
            @($posts).Count | Should -Be 4
            @($script:GraphCalls | Where-Object { $_.Method -notin @('GET', 'POST') }).Count | Should -Be 0
            $createCall = @($posts | Where-Object { $_.Uri -eq '/users' })[0]
            $createCall | Should -Not -BeNullOrEmpty
            $body = $createCall.Body | ConvertFrom-Json
            $body.userPrincipalName | Should -Be 'jdoe@contoso.com'
            $body.displayName | Should -Be 'John Doe'
            $body.mailNickname | Should -Be 'jdoe'
            $body.givenName | Should -Be 'John'
            $body.surname | Should -Be 'Doe'
            $body.accountEnabled | Should -Be $true
            $body.department | Should -Be 'Information Technology'
            $body.jobTitle | Should -Be 'IT Support Technician'
            $body.usageLocation | Should -Be 'US'
            $body.officeLocation | Should -Be 'New York HQ'
            $body.companyName | Should -Be 'Contoso Ltd'
            $body.streetAddress | Should -Be '1 Contoso Way'
            $body.city | Should -Be 'New York'
            $body.state | Should -Be 'NY'
            $body.postalCode | Should -Be '10001'
            $body.country | Should -Be 'United States'
            $body.preferredLanguage | Should -Be 'en-US'
            @($body.businessPhones).Count | Should -Be 1
            $body.businessPhones[0] | Should -Be '+1 212 555 0100'
            $body.passwordProfile.password | Should -BeExactly $pwd
            $body.passwordProfile.forceChangePasswordNextSignIn | Should -Be $true

            $licenseCall = @($posts | Where-Object { $_.Uri.EndsWith('/assignLicense') })[0]
            $licenseBody = $licenseCall.Body | ConvertFrom-Json
            @($licenseBody.addLicenses).Count | Should -Be 1
            $licenseBody.addLicenses[0].skuId | Should -Be 'sku-m365-e3'
            @($licenseBody.removeLicenses).Count | Should -Be 0

            @($posts | Where-Object { $_.Uri -like '/groups/*/members/$ref' }).Count | Should -Be 2

            # The password must only ever exist in the Graph request, never in results, summaries or logs.
            $summaryRaw = Get-Content -LiteralPath $result.SummaryPath -Raw
            $summaryRaw | Should -Not -Match ([regex]::Escape($pwd))
            $summary = $summaryRaw | ConvertFrom-Json
            $summary.Outcome | Should -Be 'Created'
            $summary.Mode | Should -Be 'Live'
            $summary.Request.Department | Should -Be 'Information Technology'
            $summary.Request.Office | Should -Be 'New York HQ'
            $summary.Request.Company | Should -Be 'Contoso Ltd'
            $summary.Request.PasswordMode | Should -Be 'Generated'
            @($summary.Request.Licenses).Count | Should -Be 1
            $summary.Request.Licenses[0].DisplayName | Should -Be 'Microsoft 365 E3'
            @($summary.Request.Groups).Count | Should -Be 2
            $summary.Request.PSObject.Properties.Name | Should -Not -Contain 'Password'
            $summary.CreatedUser.Id | Should -Be $script:CreatedUserId

            $logRaw = Get-Content -LiteralPath $script:LogFile -Raw
            $logRaw | Should -Not -Match ([regex]::Escape($pwd))
            $logRaw | Should -Match 'User created: John Doe <jdoe@contoso.com>'
            $logRaw | Should -Match 'Onboarding completed successfully'
            $resultJson = $result | ConvertTo-Json -Depth 12
            $resultJson | Should -Not -Match ([regex]::Escape($pwd))
            $resultJson | Should -Not -Match '"Password"\s*:'

            $summaryText = Get-OnboardRunSummaryText -Result $result
            $summaryText | Should -Match 'USER CREATED SUCCESSFULLY'
            $summaryText | Should -Match 'Microsoft 365 E3'
            $summaryText | Should -Match 'All Staff'
            $summaryText | Should -Match 'Generated temporary password \(never shown, logged or saved\)'
            $summaryText | Should -Not -Match ([regex]::Escape($pwd))
        }

        It 'reports partial success without deleting the user when license assignment fails' {
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $script:FailLicenses = $true
            $pwd = New-OnboardPassword -Length 24

            $result = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -Password $pwd -DryRun $false -Confirmation 'jdoe@contoso.com')

            $result.Outcome | Should -Be 'CreatedWithWarnings'
            $result.CreatedUser.Id | Should -Be $script:CreatedUserId
            $sync.CreatedCount | Should -Be 1
            ($result.Errors -join ' ') | Should -Match 'License assignment failed: Simulated license assignment failure'
            ($result.Warnings -join ' ') | Should -Match 'NOT deleted automatically'
            (@($result.Steps | Where-Object { $_.Key -eq 'create' })[0]).Status | Should -Be 'Success'
            (@($result.Steps | Where-Object { $_.Key -eq 'licenses' })[0]).Status | Should -Be 'Failed'
            (@($result.Steps | Where-Object { $_.Key -eq 'verify' })[0]).Status | Should -Be 'Success'
            @($script:GraphCalls | Where-Object { $_.Method -eq 'DELETE' }).Count | Should -Be 0

            $summary = (Get-Content -LiteralPath $result.SummaryPath -Raw) | ConvertFrom-Json
            $summary.Outcome | Should -Be 'CreatedWithWarnings'
            $summary.CreatedUser.Id | Should -Be $script:CreatedUserId
            (Get-Content -LiteralPath $result.SummaryPath -Raw) | Should -Not -Match ([regex]::Escape($pwd))
        }

        It 'reports partial success when verification fails after the user was created' {
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $script:FailVerify = $true

            $result = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com')

            $result.Outcome | Should -Be 'CreatedWithWarnings'
            $result.CreatedUser.Id | Should -Be $script:CreatedUserId
            $sync.CreatedCount | Should -Be 1
            ($result.Errors -join ' ') | Should -Match 'Verification failed: Simulated verification failure'
            (@($result.Steps | Where-Object { $_.Key -eq 'verify' })[0]).Status | Should -Be 'Failed'
            (@($result.Steps | Where-Object { $_.Key -eq 'create' })[0]).Status | Should -Be 'Success'
            @($script:GraphCalls | Where-Object { $_.Method -eq 'DELETE' }).Count | Should -Be 0
        }

        It 'fails cleanly and records the validated request when user creation itself fails' {
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $script:FailUsers = $true

            $result = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com')

            $result.Outcome | Should -Be 'Failed'
            $result.CreatedUser | Should -BeNullOrEmpty
            $sync.CreatedCount | Should -Be 0
            ($result.Errors -join ' ') | Should -Match 'Create user failed: Simulated user creation failure'
            @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' }).Count | Should -Be 1
            @($script:GraphCalls | Where-Object { $_.Uri.EndsWith('/assignLicense') }).Count | Should -Be 0
            @($script:GraphCalls | Where-Object { $_.Uri -like '/groups/*' }).Count | Should -Be 0

            $summary = (Get-Content -LiteralPath $result.SummaryPath -Raw) | ConvertFrom-Json
            $summary.Outcome | Should -Be 'Failed'
            $summary.Request.Department | Should -Be 'Information Technology'
            @($summary.Request.Licenses).Count | Should -Be 1
            @($summary.Request.Groups).Count | Should -Be 2
        }

        It 'requires an exact case-sensitive typed UPN confirmation before any Graph call' {
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile

            $wrongCase = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -DryRun $false -Confirmation 'JDOE@contoso.com')
            $wrongCase.Outcome | Should -Be 'Failed'
            ($wrongCase.Errors -join ' ') | Should -Match 'Typed confirmation does not match the UPN exactly'
            @($script:GraphCalls).Count | Should -Be 0
            $sync.CreatedCount | Should -Be 0

            $empty = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -DryRun $false -Confirmation '')
            $empty.Outcome | Should -Be 'Failed'
            ($empty.Errors -join ' ') | Should -Match 'Typed confirmation does not match'
            @($script:GraphCalls).Count | Should -Be 0
        }

        It 'enforces the per-session creation cap worker-side' {
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $sync.CreatedCount = 10

            $result = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com')

            $result.Outcome | Should -Be 'Failed'
            ($result.Errors -join ' ') | Should -Match 'Session creation limit reached \(10 of 10\)'
            @($script:GraphCalls).Count | Should -Be 0
            $sync.CreatedCount | Should -Be 10
        }

        It 'does not require typed confirmation when the configuration disables it' {
            $noTyped = Get-OnboardTestConfig { param($c) $c.safety.requireTypedConfirmation = $false }
            $noTyped.Ok | Should -Be $true
            $sync = New-OnboardFakeSync -Config $noTyped.Config
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile

            $result = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -DryRun $false -Confirmation '')

            $result.Outcome | Should -Be 'Created'
            $sync.CreatedCount | Should -Be 1
        }

        It 'records custom password mode without exposing the password' {
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $pwd = 'Custom-Passw0rd!'
            $request = New-OnboardTestCreateRequest -Password $pwd -DryRun $false -Confirmation 'jdoe@contoso.com'
            $request.CustomPassword = $true

            $result = Invoke-OnboardCreate -Sync $sync -Request $request

            $result.Outcome | Should -Be 'Created'
            $result.Request.PasswordMode | Should -Be 'Custom'
            $summaryRaw = Get-Content -LiteralPath $result.SummaryPath -Raw
            $summaryRaw | Should -Not -Match ([regex]::Escape($pwd))
            $summary = $summaryRaw | ConvertFrom-Json
            $summary.Request.PasswordMode | Should -Be 'Custom'
            $summary.Request.PSObject.Properties.Name | Should -Not -Contain 'Password'
            $logRaw = Get-Content -LiteralPath $script:LogFile -Raw
            $logRaw | Should -Not -Match ([regex]::Escape($pwd))
        }
    }
}
