# ===================================================================================================
# Worker create/dry-run tests (Microsoft Graph is replaced by an in-memory fake)
# ===================================================================================================

Describe 'Invoke-OnboardCreate' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
        $script:SampleConfig = Get-OnboardSampleConfig
        $script:CreatedUserId = 'created-user-id'
        $script:CreatedGroup2Id = '10000000-0000-0000-0000-000000000002'
        $script:CopySourceId = 'source-user-id'

        # Record retry delays instead of sleeping; every Graph request still goes through Invoke-OnboardGraphRequest.
        function Wait-OnboardGraphRetry {
            [CmdletBinding()]
            param([int]$Milliseconds = 0)
            $script:RetryDelays.Add($Milliseconds)
        }

        # In-memory stand-in for Microsoft Graph. It records every call and lets each test toggle failures.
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
            $path = [string]$Uri
            if ($path -match '^https?://[^/]+/(v1\.0|beta)(/.*)?$') { $path = $Matches[2]; if ([string]::IsNullOrEmpty($path)) { $path = '/' } }
            $script:GraphCalls.Add([pscustomobject]@{ Method = $Method; Uri = $path; FullUri = $Uri; Body = $Body })
            $route = [uri]::UnescapeDataString($path)

            foreach ($tf in @($script:TransientFailures)) {
                if ($null -eq $tf -or [int]$tf.Remaining -le 0) { continue }
                if ([string]$tf.Method -ne $Method -or $path -notlike [string]$tf.Uri) { continue }
                $tf.Remaining = [int]$tf.Remaining - 1
                $ex = [System.Exception]::new([string]$tf.Message)
                if ($tf.ContainsKey('Data') -and $null -ne $tf.Data) {
                    foreach ($dk in @($tf.Data.Keys)) { $ex.Data[$dk] = $tf.Data[$dk] }
                }
                $record = [System.Management.Automation.ErrorRecord]::new($ex, 'GraphError', [System.Management.Automation.ErrorCategory]::NotSpecified, $null)
                if ($tf.Details) { $record.ErrorDetails = [System.Management.Automation.ErrorDetails]::new([string]$tf.Details) }
                throw $record
            }

            if ($null -ne $script:GraphError -and $Method -eq $script:GraphError.Method -and $path -like $script:GraphError.Uri) {
                $ex = [System.Exception]::new([string]$script:GraphError.Message)
                $record = [System.Management.Automation.ErrorRecord]::new($ex, 'GraphError', [System.Management.Automation.ErrorCategory]::NotSpecified, $null)
                if ($script:GraphError.Details) { $record.ErrorDetails = [System.Management.Automation.ErrorDetails]::new([string]$script:GraphError.Details) }
                throw $record
            }

            if ($Method -eq 'GET' -and $path.StartsWith('/users?')) {
                $values = @()
                $logical = [uri]::UnescapeDataString($path)
                if (-not [string]::IsNullOrEmpty($script:ConflictUpn) -and $logical.Contains($script:ConflictUpn)) {
                    $values = @([pscustomobject]@{ id = 'existing-user-id'; userPrincipalName = $script:ConflictUpn; mailNickname = 'jdoe'; displayName = 'Existing User' })
                }
                return [pscustomobject]@{ value = $values }
            }
            if ($Method -eq 'GET' -and $route.StartsWith('/users/copy.source@contoso.com?')) {
                return [pscustomobject]@{
                    id                = $script:CopySourceId
                    displayName       = 'Casey Colleague'
                    userPrincipalName = 'copy.source@contoso.com'
                    accountEnabled    = $true
                    userType          = 'Member'
                }
            }
            if ($Method -eq 'GET' -and $route.StartsWith('/users/ghost@contoso.com?')) { return $null }
            if ($Method -eq 'GET' -and $route.StartsWith('/users/' + $script:CopySourceId + '/memberOf?')) {
                return [pscustomobject]@{ value = @($script:CopyMemberships) }
            }
            if ($Method -eq 'GET' -and $route.StartsWith('/users/' + $script:CopySourceId + '/licenseDetails')) {
                return [pscustomobject]@{ value = @($script:CopyLicenseDetails) }
            }
            if ($Method -eq 'POST' -and $path -eq '/users') {
                if ($script:FailUsers) { throw 'Simulated user creation failure' }
                $parsed = $Body | ConvertFrom-Json
                $script:LastCreatedUpn = [string]$parsed.userPrincipalName
                $script:LastCreatedDisplayName = [string]$parsed.displayName
                $script:LastCreatedMailNickname = [string]$parsed.mailNickname
                return [pscustomobject]@{ id = $script:CreatedUserId; userPrincipalName = $script:LastCreatedUpn; displayName = $script:LastCreatedDisplayName }
            }
            if ($Method -eq 'POST' -and $path.EndsWith('/assignLicense')) {
                if ($script:FailLicenses) { throw 'Simulated license assignment failure' }
                return $null
            }
            if ($Method -eq 'POST' -and $path.EndsWith('/authentication/temporaryAccessPassMethods')) {
                if ($script:FailTap) { throw 'Simulated TAP creation failure' }
                $tapBody = $Body | ConvertFrom-Json
                return [pscustomobject]@{ temporaryAccessPass = 'TAP-VALUE-TEST-1234'; lifetimeInMinutes = [int]$tapBody.lifetimeInMinutes; isUsableOnce = [bool]$tapBody.isUsableOnce }
            }
            if ($Method -eq 'PATCH' -and $path -eq ('/users/' + $script:CreatedUserId)) {
                if ($script:FailLifecycle) { throw 'Simulated lifecycle update failure' }
                return $null
            }
            if ($Method -eq 'POST' -and $path.StartsWith('/groups/') -and $path.EndsWith('/members/$ref')) {
                if ($script:FailGroups) { throw 'Simulated group membership failure' }
                return $null
            }
            if ($Method -eq 'GET' -and $path.StartsWith('/users/manager-user-id')) {
                return [pscustomobject]@{
                    id                = 'manager-user-id'
                    displayName       = 'Morgan Manager'
                    userPrincipalName = 'mmanager@contoso.com'
                    accountEnabled    = $true
                    userType          = 'Member'
                }
            }
            if ($Method -eq 'PUT' -and $path.EndsWith('/manager/$ref')) {
                if ($script:FailManager) { throw 'Simulated manager assignment failure' }
                return $null
            }
            if ($Method -eq 'GET' -and $path.StartsWith('/users/' + $script:CreatedUserId)) {
                if ($script:FailVerify) { throw 'Simulated verification failure' }
                return [pscustomobject]@{
                    id                = $script:CreatedUserId
                    displayName       = $script:LastCreatedDisplayName
                    userPrincipalName = $script:LastCreatedUpn
                    mailNickname      = $script:LastCreatedMailNickname
                    accountEnabled    = $true
                    mail              = $script:LastCreatedUpn
                }
            }
            throw ('Unexpected Microsoft Graph call in test fake: {0} {1}' -f $Method, $Uri)
        }

        # In-memory stand-in for the approval webhook endpoint.
        function Invoke-RestMethod {
            [CmdletBinding()]
            param(
                [Parameter(Mandatory)][string]$Method,
                [Parameter(Mandatory)][string]$Uri,
                [string]$ContentType,
                [string]$Body,
                [int]$TimeoutSec
            )
            $script:WebhookCalls.Add([pscustomobject]@{ Method = $Method; Uri = $Uri; ContentType = $ContentType; Body = $Body; TimeoutSec = $TimeoutSec })
            $eventName = ''
            try { $eventName = [string]($Body | ConvertFrom-Json).event } catch { $eventName = '' }
            if (@($script:FailWebhookEvents) -contains $eventName) {
                throw ('Simulated webhook delivery failure for {0}' -f $Uri)
            }
            return [pscustomobject]@{ ok = $true }
        }
    }

    BeforeEach {
        $script:GraphCalls = [System.Collections.Generic.List[object]]::new()
        $script:RetryDelays = [System.Collections.Generic.List[int]]::new()
        $script:TransientFailures = [System.Collections.Generic.List[object]]::new()
        $script:WebhookCalls = [System.Collections.Generic.List[object]]::new()
        $script:FailWebhookEvents = @()
        $script:CopyMemberships = @()
        $script:CopyLicenseDetails = @()
        $script:ConflictUpn = $null
        $script:FailUsers = $false
        $script:FailLicenses = $false
        $script:FailGroups = $false
        $script:FailVerify = $false
        $script:FailManager = $false
        $script:FailTap = $false
        $script:FailLifecycle = $false
        $script:LastCreatedUpn = 'jdoe@contoso.com'
        $script:LastCreatedDisplayName = 'John Doe'
        $script:LastCreatedMailNickname = 'jdoe'
        $script:GraphError = $null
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
            $logRaw = Get-Content -LiteralPath $result.LogFile -Raw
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
            @(Get-ChildItem -LiteralPath $script:LogDir -Recurse -Filter '*.json' -ErrorAction SilentlyContinue).Count | Should -Be 0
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

            $logRaw = Get-Content -LiteralPath $result.LogFile -Raw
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
            $logRaw = Get-Content -LiteralPath $result.LogFile -Raw
            $logRaw | Should -Not -Match ([regex]::Escape($pwd))
        }

        It 'reports manager assignment, group membership and verification failures with distinct labels and never deletes the user' {
            $script:FailManager = $true
            $script:FailGroups = $true
            $script:FailVerify = $true
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $request = New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com'
            $request.Manager = @{ Id = 'manager-user-id'; DisplayName = 'Morgan Manager'; UserPrincipalName = 'mmanager@contoso.com' }

            $result = Invoke-OnboardCreate -Sync $sync -Request $request

            $result.Outcome | Should -Be 'CreatedWithWarnings'
            $result.CreatedUser.Id | Should -Be $script:CreatedUserId
            $result.Steps[0].Label | Should -Be 'User created successfully'
            ($result.Steps | Where-Object { $_.Key -eq 'manager' })[0].Label | Should -Be 'Manager assignment failed'
            @($result.Steps | Where-Object { $_.Key -like 'group:*' -and $_.Label -eq 'Group membership failed' }).Count | Should -Be 2
            ($result.Steps | Where-Object { $_.Key -eq 'verify' })[0].Label | Should -Be 'Verification failed'
            $joined = ($result.Errors -join ' | ')
            $joined | Should -Match 'Manager assignment failed: Simulated manager assignment failure'
            $joined | Should -Match 'Adding to group "All Staff" failed: Simulated group membership failure'
            $joined | Should -Match 'Adding to group "IT Team" failed: Simulated group membership failure'
            $joined | Should -Match 'Verification failed: Simulated verification failure'
            @($script:GraphCalls | Where-Object { $_.Method -eq 'DELETE' }).Count | Should -Be 0
            $text = Get-OnboardResultText -Result $result
            $text | Should -Match 'USER CREATED - one or more follow-up steps failed'
            $text | Should -Match 'User created successfully:'
            $text | Should -Match 'Manager assignment failed: Assign manager'
            $text | Should -Match 'Group membership failed: Add user to group All Staff'
            $text | Should -Match 'Verification failed: Verify the created account'
        }

        It 'shows the Graph error code and remediation when a post-create license assignment is denied' {
            $script:GraphError = @{
                Method  = 'POST'
                Uri     = '*/assignLicense'
                Message = 'Forbidden'
                Details = '{"error":{"code":"Authorization_RequestDenied","message":"Insufficient privileges to complete the operation."}}'
            }
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $pwd = New-OnboardPassword -Length 24

            $result = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -Password $pwd -DryRun $false -Confirmation 'jdoe@contoso.com')

            $result.Outcome | Should -Be 'CreatedWithWarnings'
            $licenseStep = @($result.Steps | Where-Object { $_.Key -eq 'licenses' })[0]
            $licenseStep.Status | Should -Be 'Failed'
            $licenseStep.Label | Should -Be 'License assignment failed'
            $licenseStep.ErrorCode | Should -Be 'Authorization_RequestDenied'
            $licenseStep.Remediation | Should -Match 'Entra ID directory role'
            $licenseStep.Message | Should -Match 'Insufficient privileges'
            ($result.Errors -join ' ') | Should -Match 'License assignment failed: .*\(Graph error code: Authorization_RequestDenied\)'
            ($result.Errors -join ' ') | Should -Match 'Remediation: Check the operator'
            $text = Get-OnboardResultText -Result $result
            $text | Should -Match 'License assignment failed: Assign licenses \(SPE_E3\)'
            $text | Should -Match 'Graph error code : Authorization_RequestDenied'
            $text | Should -Match 'Remediation      : Check the operator'
            $text | Should -Not -Match ([regex]::Escape($pwd))

            $summaryRaw = Get-Content -LiteralPath $result.SummaryPath -Raw
            $summary = $summaryRaw | ConvertFrom-Json
            $summaryLicense = @($summary.Steps | Where-Object { $_.Key -eq 'licenses' })[0]
            $summaryLicense.ErrorCode | Should -Be 'Authorization_RequestDenied'
            $summaryRaw | Should -Not -Match ([regex]::Escape($pwd))
            (Get-Content -LiteralPath $result.LogFile -Raw) | Should -Not -Match ([regex]::Escape($pwd))
        }
    }

    Context 'Options and profiles' {
        It 'blocks the worker in the readonly permission profile before any Graph call' {
            $readonly = Get-OnboardTestConfig { param($c) $c.options.permissionProfile = 'readonly' }
            $readonly.Ok | Should -Be $true
            $sync = New-OnboardFakeSync -Config $readonly.Config
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile

            $result = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -DryRun $true)

            $result.Outcome | Should -Be 'Failed'
            ($result.Errors -join ' ') | Should -Match 'permission profile is read-only'
            @($script:GraphCalls).Count | Should -Be 0
            $sync.CreatedCount | Should -Be 0
        }

        It 'applies contractor group substitution in the worker and records it in the request and summary' {
            $cfg = Get-OnboardTestConfig {
                param($c)
                $c.groups += [pscustomobject]@{ key = 'contractors'; displayName = 'Contractors'; id = '' }
                $c.options.contractor.excludeGroupKeys = @('all-staff')
                $c.options.contractor.extraGroupKeys = @('contractors')
            }
            $cfg.Ok | Should -Be $true
            $sync = New-OnboardFakeSync -Config $cfg.Config
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $request = New-OnboardTestCreateRequest -DryRun $true
            $request['Contractor'] = $true

            $result = Invoke-OnboardCreate -Sync $sync -Request $request

            $result.Outcome | Should -Be 'DryRun'
            $result.Request.Contractor | Should -Be $true
            (@($result.Request.Groups | ForEach-Object { $_.Key }) -join ', ') | Should -Be 'it-team, contractors'
            (@($result.Request.Groups | ForEach-Object { $_.DisplayName }) -join ', ') | Should -Not -Match 'All Staff'
            (@($result.Steps | ForEach-Object { $_.Title }) -join ' | ') | Should -Match 'Add user to group Contractors'
            (@($result.Steps | ForEach-Object { $_.Title }) -join ' | ') | Should -Not -Match 'All Staff'
            $summary = (Get-Content -LiteralPath $result.SummaryPath -Raw) | ConvertFrom-Json
            $summary.Request.Contractor | Should -Be $true
            (@($summary.Request.Groups | ForEach-Object { $_.Key }) -join ', ') | Should -Be 'it-team, contractors'

            $plainRequest = New-OnboardTestCreateRequest -DryRun $true
            $plain = Invoke-OnboardCreate -Sync $sync -Request $plainRequest
            $plain.Outcome | Should -Be 'DryRun'
            $plain.Request.Contractor | Should -Be $false
            (@($plain.Request.Groups | ForEach-Object { $_.Key }) -join ', ') | Should -Be 'all-staff, it-team'
        }

        It 'filters hidden group-assigned licenses from the worker request and warns about them' {
            $hiddenCfg = Get-OnboardTestConfig { param($c) $c.options.hideGroupAssignedLicenses = $true }
            $hiddenCfg.Ok | Should -Be $true
            $sync = New-OnboardFakeSync -Config $hiddenCfg.Config
            $sync.Tenant.GroupAssignedSkuPartNumbers = @('SPE_E3')
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $request = New-OnboardTestCreateRequest -DryRun $true
            $request.LicenseKeys = @('m365-e3', 'power-bi-pro')

            $result = Invoke-OnboardCreate -Sync $sync -Request $request

            $result.Outcome | Should -Be 'DryRun'
            (@($result.Request.Licenses | ForEach-Object { $_.Key }) -join ', ') | Should -Be 'power-bi-pro'
            ($result.Warnings -join ' ') | Should -Match 'License "Microsoft 365 E3" \(m365-e3\) is assigned through group membership and hidden by options\.hideGroupAssignedLicenses'
            (@($result.Steps | ForEach-Object { $_.Title }) -join ' | ') | Should -Not -Match 'Microsoft 365 E3'
            (@($result.Steps | ForEach-Object { $_.Title }) -join ' | ') | Should -Match 'Power BI Pro \(POWER_BI_PRO\)'
            $summary = (Get-Content -LiteralPath $result.SummaryPath -Raw) | ConvertFrom-Json
            @($summary.Request.Licenses).Count | Should -Be 1
            $summary.Request.Licenses[0].Key | Should -Be 'power-bi-pro'
            ($summary.Warnings -join ' ') | Should -Match 'hidden by options\.hideGroupAssignedLicenses'

            $onlyHidden = New-OnboardTestCreateRequest -DryRun $true
            $onlyHidden.LicenseKeys = @('m365-e3')
            $blocked = Invoke-OnboardCreate -Sync $sync -Request $onlyHidden
            $blocked.Outcome | Should -Be 'Failed'
            ($blocked.Errors -join ' ') | Should -Match 'At least one license is required'
        }
    }

    Context 'Temporary Access Pass and lifecycle attributes' {
        It 'creates the user without a password and returns the TAP value once outside logs and summaries' {
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $request = New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com'
            $request.Password = ''
            $request.UseTemporaryAccessPass = $true
            $request.TemporaryAccessPassLifetimeMinutes = '90'
            $request.TemporaryAccessPassOneTimeUse = $false

            $result = Invoke-OnboardCreate -Sync $sync -Request $request

            $result.Outcome | Should -Be 'Created'
            $result.Mode | Should -Be 'Live'
            $result.Request.PasswordMode | Should -Be 'TemporaryAccessPass'
            $result.Request.UseTemporaryAccessPass | Should -BeTrue
            $result.Request.TemporaryAccessPassLifetimeMinutes | Should -Be 90
            $result.Request.TemporaryAccessPassOneTimeUse | Should -BeFalse
            $result.Request.ForceChangePasswordNextSignIn | Should -BeFalse
            $result.TemporaryAccessPass | Should -Not -BeNullOrEmpty
            $result.TemporaryAccessPass.Value | Should -Be 'TAP-VALUE-TEST-1234'
            $result.TemporaryAccessPass.LifetimeMinutes | Should -Be 90
            $result.TemporaryAccessPass.OneTimeUse | Should -BeFalse

            $createCall = @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' -and $_.Uri -eq '/users' })[0]
            $createBody = $createCall.Body | ConvertFrom-Json
            @($createBody.PSObject.Properties.Name) | Should -Not -Contain 'passwordProfile'
            @($createBody.PSObject.Properties.Name) | Should -Not -Contain 'password'

            $tapCall = @($script:GraphCalls | Where-Object { $_.Uri -like '*/authentication/temporaryAccessPassMethods' })[0]
            $tapCall.Uri | Should -Be '/users/created-user-id/authentication/temporaryAccessPassMethods'
            $tapCall.FullUri | Should -Be 'https://graph.microsoft.com/v1.0/users/created-user-id/authentication/temporaryAccessPassMethods'
            $tapBody = $tapCall.Body | ConvertFrom-Json
            $tapBody.lifetimeInMinutes | Should -Be 90
            $tapBody.isUsableOnce | Should -BeFalse

            @($result.Steps).Count | Should -Be 6
            (@($result.Steps | ForEach-Object { $_.Key }) -join ', ') | Should -Be 'create, licenses, group:all-staff, group:it-team, tap, verify'
            $tapStep = @($result.Steps | Where-Object { $_.Key -eq 'tap' })[0]
            $tapStep.Status | Should -Be 'Success'
            $tapStep.Label | Should -Be 'Temporary Access Pass created'
            $tapStep.Title | Should -Match '90 min'
            $tapStep.Title | Should -Match 'reusable until expiry'

            $summaryRaw = Get-Content -LiteralPath $result.SummaryPath -Raw
            $summary = $summaryRaw | ConvertFrom-Json
            $summary.Outcome | Should -Be 'Created'
            $summary.TemporaryAccessPassIssued | Should -BeTrue
            @($summary.PSObject.Properties.Name) | Should -Not -Contain 'TemporaryAccessPass'
            $summary.Request.PasswordMode | Should -Be 'TemporaryAccessPass'
            $summaryRaw | Should -Not -Match 'TAP-VALUE-TEST-1234'
            $logRaw = Get-Content -LiteralPath $result.LogFile -Raw
            $logRaw | Should -Not -Match 'TAP-VALUE-TEST-1234'
            $logRaw | Should -Match 'Temporary Access Pass created for jdoe@contoso\.com \(lifetime 90 min, one-time use: False\)'
            $summaryText = Get-OnboardRunSummaryText -Result $result
            $summaryText | Should -Match 'Temp pass    : TAP-VALUE-TEST-1234 \(shown once - copy it now; never logged or saved\)'
            $summaryText | Should -Match 'Temporary Access Pass \(value shown once in the result; never logged or saved\)'
            $summaryText | Should -Not -Match 'Password :'
            $resultText = Get-OnboardResultText -Result $result
            $resultText | Should -Match 'Temp pass    : TAP-VALUE-TEST-1234 \(shown once - copy it now; never logged or saved\)'
        }

        It 'supports TAP in dry run and validates lifetime and the feature toggle worker-side' {
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $request = New-OnboardTestCreateRequest -DryRun $true
            $request.Password = ''
            $request.UseTemporaryAccessPass = $true
            $request.TemporaryAccessPassLifetimeMinutes = '60'

            $result = Invoke-OnboardCreate -Sync $sync -Request $request

            $result.Outcome | Should -Be 'DryRun'
            $result.TemporaryAccessPass | Should -BeNullOrEmpty
            $result.Request.PasswordMode | Should -Be 'TemporaryAccessPass'
            @($result.Steps | Where-Object { $_.Key -eq 'tap' -and $_.Status -eq 'DryRun' }).Count | Should -Be 1
            @($script:GraphCalls | Where-Object { $_.Method -ne 'GET' }).Count | Should -Be 0

            $script:GraphCalls.Clear()
            $badLifetime = New-OnboardTestCreateRequest -DryRun $true
            $badLifetime.Password = ''
            $badLifetime.UseTemporaryAccessPass = $true
            $badLifetime.TemporaryAccessPassLifetimeMinutes = '5'
            $r1 = Invoke-OnboardCreate -Sync $sync -Request $badLifetime
            $r1.Outcome | Should -Be 'Failed'
            ($r1.Errors -join ' ') | Should -Match 'Temporary Access Pass lifetime must be between 10 and 480 minutes'
            @($script:GraphCalls).Count | Should -Be 0

            $badText = New-OnboardTestCreateRequest -DryRun $true
            $badText.Password = ''
            $badText.UseTemporaryAccessPass = $true
            $badText.TemporaryAccessPassLifetimeMinutes = 'soon'
            $r2 = Invoke-OnboardCreate -Sync $sync -Request $badText
            $r2.Outcome | Should -Be 'Failed'
            ($r2.Errors -join ' ') | Should -Match 'is not a whole number of minutes'
            @($script:GraphCalls).Count | Should -Be 0

            $offCfg = Get-OnboardTestConfig { param($c) $c.options.temporaryAccessPass.enabled = $false }
            $offCfg.Ok | Should -Be $true
            $syncOff = New-OnboardFakeSync -Config $offCfg.Config
            $syncOff.LogDirectory = $script:LogDir
            $syncOff.LogFile = $script:LogFile
            $syncOff.GraphScopes | Should -Not -Contain 'UserAuthenticationMethod.ReadWrite.All'
            $tapOff = New-OnboardTestCreateRequest -DryRun $true
            $tapOff.Password = ''
            $tapOff.UseTemporaryAccessPass = $true
            $r3 = Invoke-OnboardCreate -Sync $syncOff -Request $tapOff
            $r3.Outcome | Should -Be 'Failed'
            ($r3.Errors -join ' ') | Should -Match 'Temporary Access Pass is disabled by options\.temporaryAccessPass\.enabled'
            @($script:GraphCalls).Count | Should -Be 0

            $plain = Invoke-OnboardCreate -Sync $syncOff -Request (New-OnboardTestCreateRequest -DryRun $true)
            $plain.Outcome | Should -Be 'DryRun'
            @($plain.Steps | Where-Object { $_.Key -eq 'tap' }).Count | Should -Be 0
        }

        It 'reports a failed TAP step without a value and resume issues the TAP once when that step failed' {
            $script:FailTap = $true
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $request = New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com'
            $request.Password = ''
            $request.UseTemporaryAccessPass = $true

            $result = Invoke-OnboardCreate -Sync $sync -Request $request

            $result.Outcome | Should -Be 'CreatedWithWarnings'
            $result.TemporaryAccessPass | Should -BeNullOrEmpty
            $failedTap = @($result.Steps | Where-Object { $_.Key -eq 'tap' })[0]
            $failedTap.Status | Should -Be 'Failed'
            $failedTap.Label | Should -Be 'Temporary Access Pass creation failed'
            ($result.Errors -join ' ') | Should -Match 'Temporary Access Pass creation failed: Simulated TAP creation failure'
            $failedSummary = (Get-Content -LiteralPath $result.SummaryPath -Raw) | ConvertFrom-Json
            $failedSummary.TemporaryAccessPassIssued | Should -BeFalse
            (Get-Content -LiteralPath $result.SummaryPath -Raw) | Should -Not -Match 'TAP-VALUE-TEST-1234'
            (Get-Content -LiteralPath $result.LogFile -Raw) | Should -Not -Match 'TAP-VALUE-TEST-1234'

            $script:FailTap = $false
            $script:GraphCalls.Clear()
            $resumed = Invoke-OnboardResume -Sync $sync

            $resumed.Outcome | Should -Be 'Created'
            $resumed.Mode | Should -Be 'Resume'
            @($resumed.ResumedStepKeys) | Should -Be @('tap')
            @($resumed.Steps).Count | Should -Be 1
            $resumed.Steps[0].Status | Should -Be 'Success'
            $resumed.Steps[0].Key | Should -Be 'tap'
            $resumed.TemporaryAccessPass.Value | Should -Be 'TAP-VALUE-TEST-1234'
            $sync.CreatedCount | Should -Be 1
            @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' -and $_.Uri -eq '/users' }).Count | Should -Be 0
            @($script:GraphCalls | Where-Object { $_.Uri -like '*/temporaryAccessPassMethods' }).Count | Should -Be 1
            $resumedSummaryRaw = Get-Content -LiteralPath $resumed.SummaryPath -Raw
            $resumedSummary = $resumedSummaryRaw | ConvertFrom-Json
            $resumedSummary.Mode | Should -Be 'Resume'
            $resumedSummary.TemporaryAccessPassIssued | Should -BeTrue
            $resumedSummaryRaw | Should -Not -Match 'TAP-VALUE-TEST-1234'
            $resumedSummaryText = Get-OnboardRunSummaryText -Result $resumed
            $resumedSummaryText | Should -Match 'RESUME COMPLETE'
            $resumedSummaryText | Should -Match 'Temp pass    : TAP-VALUE-TEST-1234 \(shown once - copy it now; never logged or saved\)'
            $resumedSummaryText | Should -Match 'Temporary Access Pass \(value shown once in the result; never logged or saved\)'
            (Get-OnboardResultText -Result $resumed) | Should -Match 'TAP-VALUE-TEST-1234'
        }

        It 'writes lifecycle attributes in a PATCH after creation and records them in the request and summary' {
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $request = New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com'
            $request.EmployeeId = 'EMP-1001'
            $request.EmployeeType = 'Employee'
            $request.EmployeeHireDate = '2026-01-06'
            $request.EmployeeLeaveDateTime = '2026-06-30T12:00:00Z'
            $request.MobilePhone = '+44 20 7946 0000'
            $request.OtherMails = 'alex.personal@example.com; second@example.com'
            $request.ShowInAddressList = $false

            $result = Invoke-OnboardCreate -Sync $sync -Request $request

            $result.Outcome | Should -Be 'Created'
            @($result.Steps).Count | Should -Be 6
            $lifecycleStep = @($result.Steps | Where-Object { $_.Key -eq 'lifecycle' })[0]
            $lifecycleStep.Status | Should -Be 'Success'
            $lifecycleStep.Label | Should -Be 'Lifecycle attributes written'
            $lifecycleStep.Title | Should -Match 'Write lifecycle attributes \(employeeId, employeeType, employeeHireDate, employeeLeaveDateTime, mobilePhone, otherMails, showInAddressList\)'
            ($result.Warnings -join ' ') | Should -Match 'Show in address list is disabled'

            $patchCall = @($script:GraphCalls | Where-Object { $_.Method -eq 'PATCH' -and $_.Uri -eq '/users/created-user-id' })[0]
            $patchCall.FullUri | Should -Be 'https://graph.microsoft.com/v1.0/users/created-user-id'
            $body = $patchCall.Body | ConvertFrom-Json
            $body.employeeId | Should -Be 'EMP-1001'
            $body.employeeType | Should -Be 'Employee'
            ([datetime]$body.employeeHireDate).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ') | Should -Be '2026-01-06T00:00:00Z'
            ([datetime]$body.employeeLeaveDateTime).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ') | Should -Be '2026-06-30T12:00:00Z'
            $body.mobilePhone | Should -Be '+44 20 7946 0000'
            @($body.otherMails).Count | Should -Be 2
            $body.showInAddressList | Should -BeFalse

            $result.Request.EmployeeId | Should -Be 'EMP-1001'
            $result.Request.EmployeeHireDate | Should -Be '2026-01-06T00:00:00Z'
            $result.Request.ShowInAddressList | Should -BeFalse
            $result.Request.LifecycleAttributes.showInAddressList | Should -BeFalse
            $summary = (Get-Content -LiteralPath $result.SummaryPath -Raw) | ConvertFrom-Json
            $summary.Request.EmployeeId | Should -Be 'EMP-1001'
            $summary.Request.EmployeeType | Should -Be 'Employee'
            @($summary.Request.OtherMails).Count | Should -Be 2
            $summary.Request.LifecycleAttributes.showInAddressList | Should -BeFalse
        }

        It 'rejects invalid lifecycle dates and other email addresses before any Graph call' {
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile

            $badDate = New-OnboardTestCreateRequest -DryRun $true
            $badDate.EmployeeHireDate = 'not-a-date'
            $r1 = Invoke-OnboardCreate -Sync $sync -Request $badDate
            $r1.Outcome | Should -Be 'Failed'
            ($r1.Errors -join ' ') | Should -Match 'Employee hire date: "not-a-date" is not a valid date'
            @($script:GraphCalls).Count | Should -Be 0

            $badMails = New-OnboardTestCreateRequest -DryRun $true
            $badMails.OtherMails = 'ok@example.com; not-an-email'
            $r2 = Invoke-OnboardCreate -Sync $sync -Request $badMails
            $r2.Outcome | Should -Be 'Failed'
            ($r2.Errors -join ' ') | Should -Match 'Other email address\(es\) are not valid: not-an-email'
            @($script:GraphCalls).Count | Should -Be 0

            $longId = New-OnboardTestCreateRequest -DryRun $true
            $longId.EmployeeId = ('E' * 129)
            $r3 = Invoke-OnboardCreate -Sync $sync -Request $longId
            $r3.Outcome | Should -Be 'Failed'
            ($r3.Errors -join ' ') | Should -Match 'Employee ID must be 128 characters or fewer'
            @($script:GraphCalls).Count | Should -Be 0
        }

        It 'skips lifecycle attributes when options.lifecycle.enabled is false and does not send a PATCH' {
            $cfg = Get-OnboardTestConfig { param($c) $c.options.lifecycle.enabled = $false }
            $cfg.Ok | Should -Be $true
            $sync = New-OnboardFakeSync -Config $cfg.Config
            $sync.GraphScopes | Should -Not -Contain 'User-LifeCycleInfo.ReadWrite.All'
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $request = New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com'
            $request.EmployeeId = 'EMP-2002'
            $request.EmployeeHireDate = '2026-02-01'
            $request.ShowInAddressList = $false

            $result = Invoke-OnboardCreate -Sync $sync -Request $request

            $result.Outcome | Should -Be 'Created'
            @($result.Steps).Count | Should -Be 5
            @($result.Steps | Where-Object { $_.Key -eq 'lifecycle' }).Count | Should -Be 0
            @($script:GraphCalls | Where-Object { $_.Method -eq 'PATCH' }).Count | Should -Be 0
            $result.Request.LifecycleAttributes | Should -BeNullOrEmpty
            @($result.Request.PSObject.Properties.Name) | Should -Not -Contain 'EmployeeId'
            ($result.Warnings -join ' ') | Should -Not -Match 'Show in address list is disabled'
            $summary = (Get-Content -LiteralPath $result.SummaryPath -Raw) | ConvertFrom-Json
            @($summary.Request.PSObject.Properties.Name) | Should -Not -Contain 'EmployeeId'
        }

        It 'reports a failed lifecycle PATCH and resume retries only that step with the saved attributes' {
            $script:FailLifecycle = $true
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $request = New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com'
            $request.EmployeeId = 'EMP-3003'
            $request.EmployeeHireDate = '2026-03-02'

            $result = Invoke-OnboardCreate -Sync $sync -Request $request

            $result.Outcome | Should -Be 'CreatedWithWarnings'
            $failedLifecycle = @($result.Steps | Where-Object { $_.Key -eq 'lifecycle' })[0]
            $failedLifecycle.Status | Should -Be 'Failed'
            $failedLifecycle.Label | Should -Be 'Lifecycle attribute update failed'
            ($result.Errors -join ' ') | Should -Match 'Lifecycle attribute update failed: Simulated lifecycle update failure'

            $script:FailLifecycle = $false
            $script:GraphCalls.Clear()
            $resumed = Invoke-OnboardResume -Sync $sync

            $resumed.Outcome | Should -Be 'Created'
            @($resumed.ResumedStepKeys) | Should -Be @('lifecycle')
            @($resumed.Steps).Count | Should -Be 1
            $resumed.Steps[0].Key | Should -Be 'lifecycle'
            $resumed.Steps[0].Status | Should -Be 'Success'
            @($script:GraphCalls).Count | Should -Be 1
            $patchCall = $script:GraphCalls[0]
            $patchCall.Method | Should -Be 'PATCH'
            $patchBody = $patchCall.Body | ConvertFrom-Json
            $patchBody.employeeId | Should -Be 'EMP-3003'
            ([datetime]$patchBody.employeeHireDate).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ') | Should -Be '2026-03-02T00:00:00Z'
            $sync.CreatedCount | Should -Be 1
        }
    }

    Context 'Copy access from a colleague' {
        It 'merges configured access with copied groups and licenses while skipping excluded, privileged, synced, dynamic, hidden and unknown items' {
            $cfg = Get-OnboardTestConfig {
                param($c)
                $c.groups += [pscustomobject]@{ key = 'excluded'; displayName = 'Excluded Group'; id = '' }
                $c.groups += [pscustomobject]@{ key = 'dynamic-group'; displayName = 'Dynamic Group'; id = '' }
                $c.groups += [pscustomobject]@{ key = 'role-group'; displayName = 'Role Group'; id = '' }
                $c.groups += [pscustomobject]@{ key = 'synced-group'; displayName = 'Synced Group'; id = '' }
                $c.options.copyAccess.excludeGroupKeys = @('excluded')
                $c.options.hideGroupAssignedLicenses = $true
            }
            $cfg.Ok | Should -Be $true
            $sync = New-OnboardFakeSync -Config $cfg.Config
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $sync.Tenant.GroupAssignedSkuPartNumbers = @('SPE_E3')
            (@($sync.Tenant.Groups | Where-Object { $_.Key -eq 'dynamic-group' })[0]).IsDynamic = $true
            (@($sync.Tenant.Groups | Where-Object { $_.Key -eq 'role-group' })[0]).IsRoleAssignable = $true
            (@($sync.Tenant.Groups | Where-Object { $_.Key -eq 'synced-group' })[0]).IsSynced = $true
            $groupId = @{}
            foreach ($g in @($sync.Tenant.Groups)) { $groupId[[string]$g.Key] = [string]$g.Id }
            $script:CopyMemberships = @(
                [pscustomobject]@{ id = $groupId['all-staff']; displayName = 'All Staff' },
                [pscustomobject]@{ id = $groupId['excluded']; displayName = 'Excluded Group' },
                [pscustomobject]@{ id = $groupId['dynamic-group']; displayName = 'Dynamic Group' },
                [pscustomobject]@{ id = $groupId['role-group']; displayName = 'Role Group' },
                [pscustomobject]@{ id = $groupId['synced-group']; displayName = 'Synced Group' },
                [pscustomobject]@{ id = '99999999-0000-0000-0000-000000000001'; displayName = 'Unmanaged Group' }
            )
            $script:CopyLicenseDetails = @(
                [pscustomobject]@{ skuId = 'sku-m365-e3'; skuPartNumber = 'SPE_E3'; disabledPlans = @(); servicePlans = @() },
                [pscustomobject]@{
                    skuId = 'sku-power-bi-pro'; skuPartNumber = 'POWER_BI_PRO'; disabledPlans = @()
                    servicePlans = @(
                        [pscustomobject]@{ servicePlanId = 'sp-powerbi-off'; servicePlanName = 'Power BI Pro Off'; capabilityStatus = 'Disabled' },
                        [pscustomobject]@{ servicePlanId = 'sp-powerbi-on'; servicePlanName = 'Power BI Pro On'; capabilityStatus = 'Success' }
                    )
                },
                [pscustomobject]@{ skuId = 'sku-flow'; skuPartNumber = 'FLOW_FREE'; disabledPlans = @(); servicePlans = @() }
            )
            $request = New-OnboardTestCreateRequest -DryRun $true
            $request.LicenseKeys = @('m365-e3')
            $request.GroupKeys = @('it-team')
            $request.CopyAccessFromUpn = 'copy.source@contoso.com'

            $result = Invoke-OnboardCreate -Sync $sync -Request $request

            $result.Outcome | Should -Be 'DryRun'
            $result.Request.CopyAccessFromUpn | Should -Be 'copy.source@contoso.com'
            (@($result.Request.Licenses | ForEach-Object { $_.Key }) -join ', ') | Should -Be 'power-bi-pro'
            $copiedLicense = $result.Request.Licenses[0]
            $copiedLicense.DisplayName | Should -Be 'Power BI Pro'
            @($copiedLicense.DisabledPlans) | Should -Contain 'sp-powerbi-off'
            @($copiedLicense.DisabledPlans) | Should -Not -Contain 'sp-powerbi-on'
            (@($result.Request.Groups | ForEach-Object { $_.Key }) -join ', ') | Should -Be 'it-team, all-staff'

            $warnings = ($result.Warnings -join ' | ')
            $warnings | Should -Match 'Copy access: group "Excluded Group" \(excluded\) is excluded by options\.copyAccess\.excludeGroupKeys'
            $warnings | Should -Match 'Copy access: group "Dynamic Group" \(dynamic-group\) has dynamic membership'
            $warnings | Should -Match 'Copy access: group "Role Group" \(role-group\) is role-assignable \(privileged\)'
            $warnings | Should -Match 'Copy access: group "Synced Group" \(synced-group\) is synchronized from on-premises AD'
            $warnings | Should -Match 'Copy access: license "Microsoft 365 E3" \(m365-e3\) is assigned through group membership and hidden'
            $warnings | Should -Match 'Copy access: license FLOW_FREE is not available in the tenant catalog'
            $warnings | Should -Match 'License "Microsoft 365 E3" \(m365-e3\) is assigned through group membership and hidden'

            $copyStep = @($result.Steps | Where-Object { $_.Key -eq 'copy' })[0]
            $copyStep.Status | Should -Be 'DryRun'
            $copyStep.Title | Should -Be 'Copy access from colleague copy.source@contoso.com'
            $copyStep.Message | Should -Be 'Resolved 1 group(s) and 1 license(s) to copy from copy.source@contoso.com.'
            $stepKeys = @($result.Steps | ForEach-Object { $_.Key })
            $stepKeys | Should -Contain 'group:it-team'
            $stepKeys | Should -Contain 'group:all-staff'
            $stepKeys | Should -Not -Contain 'group:excluded'
            $stepKeys | Should -Not -Contain 'group:dynamic-group'
            $stepKeys | Should -Not -Contain 'group:role-group'
            $stepKeys | Should -Not -Contain 'group:synced-group'
            $stepKeys | Should -Contain 'license:power-bi-pro'
            @($script:GraphCalls | Where-Object { $_.Method -ne 'GET' }).Count | Should -Be 0
            $logRaw = Get-Content -LiteralPath $result.LogFile -Raw
            $logRaw | Should -Match 'Unmanaged Group.*is not a configured group and was not copied'
            $logRaw | Should -Match 'Copied access from copy\.source@contoso\.com: 1 group\(s\), 1 license\(s\)'

            $summary = (Get-Content -LiteralPath $result.SummaryPath -Raw) | ConvertFrom-Json
            $summary.Request.CopyAccessFromUpn | Should -Be 'copy.source@contoso.com'
            @($summary.Request.Licenses).Count | Should -Be 1
            @($summary.Request.Groups).Count | Should -Be 2
        }

        It 'rejects copy access when disabled, malformed, self-referencing or pointing at a missing user' {
            $offCfg = Get-OnboardTestConfig { param($c) $c.options.copyAccess.enabled = $false }
            $offCfg.Ok | Should -Be $true
            $syncOff = New-OnboardFakeSync -Config $offCfg.Config
            $syncOff.LogDirectory = $script:LogDir
            $syncOff.LogFile = $script:LogFile
            $offRequest = New-OnboardTestCreateRequest -DryRun $true
            $offRequest.CopyAccessFromUpn = 'copy.source@contoso.com'
            $r0 = Invoke-OnboardCreate -Sync $syncOff -Request $offRequest
            $r0.Outcome | Should -Be 'Failed'
            ($r0.Errors -join ' ') | Should -Match 'Copy access from a colleague is disabled by options\.copyAccess\.enabled'
            @($script:GraphCalls).Count | Should -Be 0

            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile

            $badUpn = New-OnboardTestCreateRequest -DryRun $true
            $badUpn.CopyAccessFromUpn = 'not-an-upn'
            $r1 = Invoke-OnboardCreate -Sync $sync -Request $badUpn
            $r1.Outcome | Should -Be 'Failed'
            ($r1.Errors -join ' ') | Should -Match 'is not a valid UPN'
            @($script:GraphCalls).Count | Should -Be 0

            $self = New-OnboardTestCreateRequest -DryRun $true
            $self.CopyAccessFromUpn = 'jdoe@contoso.com'
            $r2 = Invoke-OnboardCreate -Sync $sync -Request $self
            $r2.Outcome | Should -Be 'Failed'
            ($r2.Errors -join ' ') | Should -Match 'must be a different user than the account being created'
            @($script:GraphCalls).Count | Should -Be 0

            $ghost = New-OnboardTestCreateRequest -DryRun $true
            $ghost.CopyAccessFromUpn = 'ghost@contoso.com'
            $r3 = Invoke-OnboardCreate -Sync $sync -Request $ghost
            $r3.Outcome | Should -Be 'Failed'
            ($r3.Errors -join ' ') | Should -Match 'Copy access from ghost@contoso\.com failed'
            ($r3.Errors -join ' ') | Should -Match 'was not found in the tenant'
            @($script:GraphCalls | Where-Object { $_.Method -eq 'GET' -and $_.Uri -like '/users/ghost*' }).Count | Should -Be 1
        }
    }

    Context 'Retry with exponential backoff' {
        It 'retries transient failures with exponential backoff and uses absolute versioned Graph URLs' {
            $cfg = Get-OnboardTestConfig {
                param($c)
                $c.options.retry.maxAttempts = 4
                $c.options.retry.baseDelayMs = 10
                $c.options.retry.maxDelayMs = 100
            }
            $cfg.Ok | Should -Be $true
            $sync = New-OnboardFakeSync -Config $cfg.Config
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $script:TransientFailures.Add(@{
                    Method = 'POST'; Uri = '*/assignLicense'; Remaining = 2
                    Message = '429 (Too Many Requests)'
                    Details = '{"error":{"code":"TooManyRequests","message":"Too many requests"}}'
                })

            $result = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com')

            $result.Outcome | Should -Be 'Created'
            @($script:GraphCalls | Where-Object { $_.Uri -like '*/assignLicense' }).Count | Should -Be 3
            ($script:RetryDelays -join ',') | Should -Be '10,20'
            @($script:GraphCalls | Where-Object { $_.FullUri -notlike 'https://graph.microsoft.com/v1.0/*' }).Count | Should -Be 0
            $logRaw = Get-Content -LiteralPath $result.LogFile -Raw
            $logRaw | Should -Match 'retrying in 10 ms \(attempt 2 of 4\)'
            $logRaw | Should -Match 'retrying in 20 ms \(attempt 3 of 4\)'
            @($result.Steps | Where-Object { $_.Status -ne 'Success' }).Count | Should -Be 0
        }

        It 'honours Retry-After from the service instead of the computed backoff' {
            $cfg = Get-OnboardTestConfig {
                param($c)
                $c.options.retry.maxAttempts = 3
                $c.options.retry.baseDelayMs = 10
                $c.options.retry.maxDelayMs = 50
            }
            $cfg.Ok | Should -Be $true
            $sync = New-OnboardFakeSync -Config $cfg.Config
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $script:TransientFailures.Add(@{
                    Method = 'POST'; Uri = '*/assignLicense'; Remaining = 1
                    Message = '429 (Too Many Requests)'
                    Details = '{"error":{"code":"TooManyRequests","message":"Too many requests"}}'
                    Data = @{ HttpStatus = 429; RetryAfterSeconds = '2' }
                })

            $result = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com')

            $result.Outcome | Should -Be 'Created'
            @($script:GraphCalls | Where-Object { $_.Uri -like '*/assignLicense' }).Count | Should -Be 2
            ($script:RetryDelays -join ',') | Should -Be '2000'
            $logRaw = Get-Content -LiteralPath $result.LogFile -Raw
            $logRaw | Should -Match 'retrying in 2000 ms \(attempt 2 of 3\)'
        }

        It 'stops after maxAttempts, caps computed backoff at maxDelayMs and reports the Graph error' {
            $cfg = Get-OnboardTestConfig {
                param($c)
                $c.options.retry.maxAttempts = 3
                $c.options.retry.baseDelayMs = 40
                $c.options.retry.maxDelayMs = 50
            }
            $cfg.Ok | Should -Be $true
            $sync = New-OnboardFakeSync -Config $cfg.Config
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $script:TransientFailures.Add(@{
                    Method = 'POST'; Uri = '*/assignLicense'; Remaining = 5
                    Message = '503 (Service Unavailable)'
                    Details = '{"error":{"code":"ServiceUnavailable","message":"Service unavailable"}}'
                })

            $result = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com')

            $result.Outcome | Should -Be 'CreatedWithWarnings'
            @($script:GraphCalls | Where-Object { $_.Uri -like '*/assignLicense' }).Count | Should -Be 3
            ($script:RetryDelays -join ',') | Should -Be '40,50'
            $licenseStep = @($result.Steps | Where-Object { $_.Key -eq 'licenses' })[0]
            $licenseStep.Status | Should -Be 'Failed'
            $licenseStep.ErrorCode | Should -Be 'ServiceUnavailable'
            $licenseStep.Label | Should -Be 'License assignment failed'
            ($result.Errors -join ' ') | Should -Match 'License assignment failed: 503 \(Service Unavailable\) \(Graph error code: ServiceUnavailable\)'
            $sync.CreatedCount | Should -Be 1
            @($script:GraphCalls | Where-Object { $_.Method -eq 'DELETE' }).Count | Should -Be 0
        }

        It 'does not retry non-transient Graph errors' {
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $script:TransientFailures.Add(@{
                    Method = 'POST'; Uri = '*/assignLicense'; Remaining = 5
                    Message = 'Forbidden'
                    Details = '{"error":{"code":"Authorization_RequestDenied","message":"Insufficient privileges"}}'
                })

            $result = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com')

            $result.Outcome | Should -Be 'CreatedWithWarnings'
            @($script:GraphCalls | Where-Object { $_.Uri -like '*/assignLicense' }).Count | Should -Be 1
            @($script:RetryDelays).Count | Should -Be 0
            $licenseStep = @($result.Steps | Where-Object { $_.Key -eq 'licenses' })[0]
            $licenseStep.ErrorCode | Should -Be 'Authorization_RequestDenied'
        }
    }

    Context 'Approval ticket and webhook hand-off' {
        It 'posts requested and completed events with the plan and ticket but never a password or the webhook URL' {
            $cfg = Get-OnboardTestConfig {
                param($c)
                $c.options.approval.webhook.enabled = $true
                $c.options.approval.webhook.url = 'https://hooks.contoso.example/secret-token-abc?key=XYZ'
                $c.options.approval.webhook.timeoutSeconds = 5
                $c.options.approval.webhook.includePlan = $true
            }
            $cfg.Ok | Should -Be $true
            $url = [string]$cfg.Config.options.approval.webhook.url
            $sync = New-OnboardFakeSync -Config $cfg.Config
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $pwd = New-OnboardPassword -Length 24
            $request = New-OnboardTestCreateRequest -Password $pwd -DryRun $false -Confirmation 'jdoe@contoso.com'
            $request.TicketReference = 'CHG-1001'
            $request.PlanText = 'PLAN-SENTINEL-123'

            $result = Invoke-OnboardCreate -Sync $sync -Request $request

            $result.Outcome | Should -Be 'Created'
            @($script:WebhookCalls).Count | Should -Be 2
            @($script:WebhookCalls | Where-Object { $_.Uri -ne $url -or $_.Method -ne 'Post' -or $_.TimeoutSec -ne 5 }).Count | Should -Be 0
            $requestedBody = $script:WebhookCalls[0].Body | ConvertFrom-Json
            $completedBody = $script:WebhookCalls[1].Body | ConvertFrom-Json
            $requestedBody.event | Should -Be 'onboarding.requested'
            $requestedBody.outcome | Should -Be 'requested'
            $requestedBody.ticketReference | Should -Be 'CHG-1001'
            $requestedBody.runId | Should -Be $result.RunId
            $requestedBody.mode | Should -Be 'Live'
            $requestedBody.operator | Should -Be 'ops@contoso.com'
            $requestedBody.tenantId | Should -Be 'tenant-id'
            $requestedBody.request.UserPrincipalName | Should -Be 'jdoe@contoso.com'
            $requestedBody.request.PSObject.Properties.Name | Should -Not -Contain 'Password'
            $requestedBody.createdUser | Should -BeNullOrEmpty
            $requestedBody.plan | Should -Be 'PLAN-SENTINEL-123'
            $completedBody.event | Should -Be 'onboarding.completed'
            $completedBody.outcome | Should -Be 'Created'
            $completedBody.createdUser.id | Should -Be 'created-user-id'
            $completedBody.ticketReference | Should -Be 'CHG-1001'
            $completedBody.plan | Should -Be 'PLAN-SENTINEL-123'

            foreach ($call in @($script:WebhookCalls)) {
                $call.Body | Should -Not -Match ([regex]::Escape($pwd))
                $call.Body | Should -Not -Match '"Password"\s*:'
                $call.Body | Should -Not -Match '"CustomPassword"\s*:'
            }
            $requestedStep = @($result.Steps | Where-Object { $_.Key -eq 'webhook:requested' })[0]
            $completedStep = @($result.Steps | Where-Object { $_.Key -eq 'webhook:completed' })[0]
            $requestedStep.Status | Should -Be 'Success'
            $requestedStep.Label | Should -Be 'Approval webhook delivered'
            $completedStep.Status | Should -Be 'Success'
            $completedStep.Label | Should -Be 'Completion webhook delivered'

            $logRaw = Get-Content -LiteralPath $result.LogFile -Raw
            $logRaw | Should -Not -Match 'secret-token-abc'
            $logRaw | Should -Not -Match 'hooks\.contoso\.example'
            $logRaw | Should -Match 'Webhook event "onboarding\.completed" delivered'
            $summaryRaw = Get-Content -LiteralPath $result.SummaryPath -Raw
            $summaryRaw | Should -Not -Match 'secret-token-abc'
            $summaryRaw | Should -Not -Match 'hooks\.contoso\.example'
            $summaryRaw | Should -Not -Match ([regex]::Escape($pwd))
            $result.SummaryPath | Should -Not -BeNullOrEmpty
        }

        It 'omits the plan from webhook payloads when includePlan is false and never sends TAP values' {
            $cfg = Get-OnboardTestConfig {
                param($c)
                $c.options.approval.webhook.enabled = $true
                $c.options.approval.webhook.url = 'https://hooks.contoso.example/plan-off'
                $c.options.approval.webhook.includePlan = $false
            }
            $cfg.Ok | Should -Be $true
            $sync = New-OnboardFakeSync -Config $cfg.Config
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $request = New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com'
            $request.Password = ''
            $request.UseTemporaryAccessPass = $true
            $request.PlanText = 'PLAN-SENTINEL-SECRET'

            $result = Invoke-OnboardCreate -Sync $sync -Request $request

            $result.Outcome | Should -Be 'Created'
            $result.TemporaryAccessPass.Value | Should -Be 'TAP-VALUE-TEST-1234'
            @($script:WebhookCalls).Count | Should -Be 2
            foreach ($call in @($script:WebhookCalls)) {
                $body = $call.Body | ConvertFrom-Json
                @($body.PSObject.Properties.Name) | Should -Not -Contain 'plan'
                $call.Body | Should -Not -Match 'PLAN-SENTINEL-SECRET'
                $call.Body | Should -Not -Match 'TAP-VALUE-TEST-1234'
            }
        }

        It 'blocks creation when the pre-flight webhook fails and blockOnFailure is true' {
            $cfg = Get-OnboardTestConfig {
                param($c)
                $c.options.approval.webhook.enabled = $true
                $c.options.approval.webhook.url = 'https://hooks.contoso.example/secret-token-block'
                $c.options.approval.webhook.blockOnFailure = $true
            }
            $cfg.Ok | Should -Be $true
            $sync = New-OnboardFakeSync -Config $cfg.Config
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $script:FailWebhookEvents = @('onboarding.requested')

            $result = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com')

            $result.Outcome | Should -Be 'Failed'
            $result.CreatedUser | Should -BeNullOrEmpty
            ($result.Errors -join ' ') | Should -Match 'Approval webhook pre-flight failed'
            ($result.Errors -join ' ') | Should -Match 'blockOnFailure'
            @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' }).Count | Should -Be 0
            @($script:WebhookCalls).Count | Should -Be 1
            (($script:WebhookCalls[0].Body | ConvertFrom-Json).event) | Should -Be 'onboarding.requested'
            $sync.CreatedCount | Should -Be 0
            $failedStep = @($result.Steps | Where-Object { $_.Key -eq 'webhook:requested' })[0]
            $failedStep.Status | Should -Be 'Failed'
            $failedStep.Label | Should -Be 'Approval webhook failed'
            $logRaw = Get-Content -LiteralPath $result.LogFile -Raw
            $logRaw | Should -Not -Match 'secret-token-block'
            $logRaw | Should -Not -Match 'hooks\.contoso\.example'
            $logRaw | Should -Match '\[webhook url\]'
        }

        It 'continues creation when blockOnFailure is false and reports the warning and completion event' {
            $cfg = Get-OnboardTestConfig {
                param($c)
                $c.options.approval.webhook.enabled = $true
                $c.options.approval.webhook.url = 'https://hooks.contoso.example/warn-only'
            }
            $cfg.Ok | Should -Be $true
            $sync = New-OnboardFakeSync -Config $cfg.Config
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $script:FailWebhookEvents = @('onboarding.requested')

            $result = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com')

            $result.Outcome | Should -Be 'CreatedWithWarnings'
            $result.CreatedUser.Id | Should -Be 'created-user-id'
            $sync.CreatedCount | Should -Be 1
            $result.Warnings -join ' ' | Should -Match 'Approval webhook pre-flight failed'
            $result.Warnings -join ' ' | Should -Match 'blockOnFailure is false'
            @($script:WebhookCalls).Count | Should -Be 2
            (($script:WebhookCalls[0].Body | ConvertFrom-Json).event) | Should -Be 'onboarding.requested'
            (($script:WebhookCalls[1].Body | ConvertFrom-Json).event) | Should -Be 'onboarding.created_with_warnings'
            @($result.Steps | Where-Object { $_.Key -eq 'webhook:requested' })[0].Status | Should -Be 'Failed'
            @($result.Steps | Where-Object { $_.Key -eq 'webhook:completed' })[0].Status | Should -Be 'Success'
            @($script:GraphCalls | Where-Object { $_.Method -eq 'DELETE' }).Count | Should -Be 0
        }

        It 'posts onboarding.failed when user creation fails' {
            $cfg = Get-OnboardTestConfig {
                param($c)
                $c.options.approval.webhook.enabled = $true
                $c.options.approval.webhook.url = 'https://hooks.contoso.example/failure-event'
            }
            $cfg.Ok | Should -Be $true
            $sync = New-OnboardFakeSync -Config $cfg.Config
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $script:FailUsers = $true

            $result = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com')

            $result.Outcome | Should -Be 'Failed'
            @($script:WebhookCalls).Count | Should -Be 2
            (($script:WebhookCalls[0].Body | ConvertFrom-Json).event) | Should -Be 'onboarding.requested'
            (($script:WebhookCalls[1].Body | ConvertFrom-Json).event) | Should -Be 'onboarding.failed'
            $failedStep = @($result.Steps | Where-Object { $_.Key -eq 'webhook:completed' })[0]
            $failedStep.Status | Should -Be 'Success'
            $failedStep.Label | Should -Be 'Failure webhook delivered'
            $sync.CreatedCount | Should -Be 0
        }

        It 'requires a ticket reference worker-side when options.approval.requireTicket is true' {
            $cfg = Get-OnboardTestConfig { param($c) $c.options.approval.requireTicket = $true }
            $cfg.Ok | Should -Be $true
            $sync = New-OnboardFakeSync -Config $cfg.Config
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile

            $missing = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com')
            $missing.Outcome | Should -Be 'Failed'
            ($missing.Errors -join ' ') | Should -Match 'ticket or approval reference is required by options\.approval\.requireTicket'
            @($script:GraphCalls).Count | Should -Be 0
            $sync.CreatedCount | Should -Be 0

            $withTicket = New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com'
            $withTicket.TicketReference = 'CHG-2002'
            $ok = Invoke-OnboardCreate -Sync $sync -Request $withTicket
            $ok.Outcome | Should -Be 'Created'
            $ok.Request.TicketReference | Should -Be 'CHG-2002'
            $summary = (Get-Content -LiteralPath $ok.SummaryPath -Raw) | ConvertFrom-Json
            $summary.Request.TicketReference | Should -Be 'CHG-2002'
        }

        It 'resumes only a failed completion webhook without calling Microsoft Graph again' {
            $cfg = Get-OnboardTestConfig {
                param($c)
                $c.options.approval.webhook.enabled = $true
                $c.options.approval.webhook.url = 'https://hooks.contoso.example/resume-webhook'
            }
            $cfg.Ok | Should -Be $true
            $sync = New-OnboardFakeSync -Config $cfg.Config
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $script:FailWebhookEvents = @('onboarding.completed')

            $first = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com')

            $first.Outcome | Should -Be 'CreatedWithWarnings'
            @($first.Steps | Where-Object { $_.Key -eq 'webhook:completed' })[0].Status | Should -Be 'Failed'
            $sync.CreatedCount | Should -Be 1

            $script:FailWebhookEvents = @()
            $script:GraphCalls.Clear()
            $script:WebhookCalls.Clear()
            $resumed = Invoke-OnboardResume -Sync $sync

            $resumed.Outcome | Should -Be 'Created'
            $resumed.Mode | Should -Be 'Resume'
            @($resumed.Steps).Count | Should -Be 1
            $resumed.Steps[0].Key | Should -Be 'webhook:completed'
            $resumed.Steps[0].Status | Should -Be 'Success'
            $resumed.Steps[0].Label | Should -Be 'Completion webhook delivered'
            @($script:GraphCalls).Count | Should -Be 0
            @($script:WebhookCalls).Count | Should -Be 1
            (($script:WebhookCalls[0].Body | ConvertFrom-Json).event) | Should -Be 'onboarding.completed'
            $sync.CreatedCount | Should -Be 1
        }
    }

    Context 'Resume failed steps' {
        It 'resumes only failed post-create steps without creating a new user or incrementing the session count' {
            $script:FailManager = $true
            $script:FailLicenses = $true
            $script:FailGroups = $true
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $request = New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com'
            $request.Manager = @{ Id = 'manager-user-id'; DisplayName = 'Morgan Manager'; UserPrincipalName = 'mmanager@contoso.com' }

            $first = Invoke-OnboardCreate -Sync $sync -Request $request

            $first.Outcome | Should -Be 'CreatedWithWarnings'
            @($first.Steps).Count | Should -Be 6
            @($first.Steps | Where-Object { $_.Status -eq 'Failed' }).Count | Should -Be 4
            @($first.Steps | Where-Object { $_.Status -eq 'Success' }).Count | Should -Be 2
            $sync.CreatedCount | Should -Be 1
            $originalRunId = $first.RunId

            $script:FailManager = $false
            $script:FailLicenses = $false
            $script:FailGroups = $false
            $script:GraphCalls.Clear()
            $script:RetryDelays.Clear()
            $resumed = Invoke-OnboardResume -Sync $sync

            $resumed.Outcome | Should -Be 'Created'
            $resumed.Mode | Should -Be 'Resume'
            $resumed.DryRun | Should -BeFalse
            $resumed.ResumedFromRunId | Should -Be $originalRunId
            (@($resumed.ResumedStepKeys) -join ', ') | Should -Be 'manager, licenses, group:all-staff, group:it-team'
            $resumed.CreatedUser.Id | Should -Be 'created-user-id'
            $resumed.CreatedUser.UserPrincipalName | Should -Be 'jdoe@contoso.com'
            @($resumed.Errors).Count | Should -Be 0
            @($resumed.Steps).Count | Should -Be 4
            @($resumed.Steps | Where-Object { $_.Status -ne 'Success' }).Count | Should -Be 0
            (@($resumed.Steps | ForEach-Object { $_.Key }) -join ', ') | Should -Be 'manager, licenses, group:all-staff, group:it-team'
            $sync.CreatedCount | Should -Be 1
            $sync.LastResult.RunId | Should -Be $resumed.RunId
            $sync.LastError | Should -BeNullOrEmpty

            @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' -and $_.Uri -eq '/users' }).Count | Should -Be 0
            @($script:GraphCalls | Where-Object { $_.Method -eq 'DELETE' }).Count | Should -Be 0
            @($script:GraphCalls | Where-Object { $_.Uri -match '^/users/created-user-id\?\$select=' }).Count | Should -Be 0
            @($script:GraphCalls | Where-Object { $_.Uri -like '*/assignLicense' }).Count | Should -Be 1
            @($script:GraphCalls | Where-Object { $_.Uri -like '/groups/*/members/$ref' }).Count | Should -Be 2
            @($script:GraphCalls | Where-Object { $_.Uri -like '/users/manager-user-id*' }).Count | Should -Be 1
            @($script:GraphCalls | Where-Object { $_.Uri -like '*/manager/$ref' }).Count | Should -Be 1

            $resumedSummaryRaw = Get-Content -LiteralPath $resumed.SummaryPath -Raw
            $resumedSummary = $resumedSummaryRaw | ConvertFrom-Json
            $resumedSummary.Outcome | Should -Be 'Created'
            $resumedSummary.Mode | Should -Be 'Resume'
            $resumedSummary.ResumedFromRunId | Should -Be $originalRunId
            (@($resumedSummary.ResumedStepKeys) -join ', ') | Should -Be 'manager, licenses, group:all-staff, group:it-team'
            $resumedSummary.TemporaryAccessPassIssued | Should -BeFalse
            $resumedSummary.Request.PasswordMode | Should -Be 'Generated'
            $resumedSummaryRaw | Should -Not -Match '"Password"\s*:'

            $resumedText = Get-OnboardRunSummaryText -Result $resumed
            $resumedText | Should -Match 'RESUME COMPLETE - all previously failed steps finished'
            $resumedText | Should -Match ('Resumed from : ' + [regex]::Escape($originalRunId))
            $resumedText | Should -Match 'Steps retried: manager, licenses, group:all-staff, group:it-team'
            $logRaw = Get-Content -LiteralPath $resumed.LogFile -Raw
            $logRaw | Should -Match 'Resuming run'
            $logRaw | Should -Match 'All previously failed steps completed'
        }

        It 'keeps remaining failures after a partial resume and a further resume retries only what still fails' {
            $script:FailLicenses = $true
            $script:FailGroups = $true
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile

            $first = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com')
            $first.Outcome | Should -Be 'CreatedWithWarnings'
            $sync.CreatedCount | Should -Be 1

            $script:FailGroups = $false
            $script:GraphCalls.Clear()
            $second = Invoke-OnboardResume -Sync $sync

            $second.Outcome | Should -Be 'CreatedWithWarnings'
            @($second.Steps).Count | Should -Be 3
            @($second.Steps | Where-Object { $_.Status -eq 'Failed' }).Count | Should -Be 1
            @($second.Steps | Where-Object { $_.Key -eq 'licenses' })[0].Status | Should -Be 'Failed'
            @($second.Steps | Where-Object { $_.Key -eq 'group:all-staff' })[0].Status | Should -Be 'Success'
            @($second.Steps | Where-Object { $_.Key -eq 'group:it-team' })[0].Status | Should -Be 'Success'
            ($second.Errors -join ' ') | Should -Match 'License assignment failed: Simulated license assignment failure'
            $second.Warnings -join ' ' | Should -Match 'Resume completed with one or more failed steps still outstanding'
            $sync.CreatedCount | Should -Be 1

            $script:FailLicenses = $false
            $script:GraphCalls.Clear()
            $third = Invoke-OnboardResume -Sync $sync

            $third.Outcome | Should -Be 'Created'
            @($third.ResumedStepKeys) | Should -Be @('licenses')
            @($third.Steps).Count | Should -Be 1
            $third.Steps[0].Key | Should -Be 'licenses'
            $third.Steps[0].Status | Should -Be 'Success'
            @($script:GraphCalls).Count | Should -Be 1
            $script:GraphCalls[0].Uri | Should -Be '/users/created-user-id/assignLicense'
            $sync.CreatedCount | Should -Be 1
            $sync.LastResult.Outcome | Should -Be 'Created'

            { Invoke-OnboardResume -Sync $sync } | Should -Throw '*completed successfully*'
        }

        It 'does not re-issue a TAP that succeeded when a different follow-up step is resumed' {
            $script:FailLicenses = $true
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $request = New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com'
            $request.Password = ''
            $request.UseTemporaryAccessPass = $true

            $first = Invoke-OnboardCreate -Sync $sync -Request $request

            $first.Outcome | Should -Be 'CreatedWithWarnings'
            $first.TemporaryAccessPass.Value | Should -Be 'TAP-VALUE-TEST-1234'
            @($first.Steps | Where-Object { $_.Key -eq 'tap' })[0].Status | Should -Be 'Success'
            @($first.Steps | Where-Object { $_.Key -eq 'licenses' })[0].Status | Should -Be 'Failed'

            $script:FailLicenses = $false
            $script:GraphCalls.Clear()
            $resumed = Invoke-OnboardResume -Sync $sync

            $resumed.Outcome | Should -Be 'Created'
            @($resumed.ResumedStepKeys) | Should -Be @('licenses')
            @($resumed.Steps).Count | Should -Be 1
            $resumed.Steps[0].Key | Should -Be 'licenses'
            $resumed.TemporaryAccessPass | Should -BeNullOrEmpty
            @($script:GraphCalls | Where-Object { $_.Uri -like '*/temporaryAccessPassMethods' }).Count | Should -Be 0
            @($script:GraphCalls | Where-Object { $_.Uri -like '*/assignLicense' }).Count | Should -Be 1
            (Get-OnboardResultText -Result $resumed) | Should -Not -Match 'Temp pass'
            $sync.CreatedCount | Should -Be 1
        }

        It 'throws when there is no previous run, no created user or no failed steps to resume' {
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile

            { Invoke-OnboardResume -Sync $sync } | Should -Throw '*There is no previous run to resume*'

            $dry = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -DryRun $true)
            $dry.Outcome | Should -Be 'DryRun'
            { Invoke-OnboardResume -Sync $sync } | Should -Throw '*did not create a user*'

            $live = Invoke-OnboardCreate -Sync $sync -Request (New-OnboardTestCreateRequest -DryRun $false -Confirmation 'jdoe@contoso.com')
            $live.Outcome | Should -Be 'Created'
            { Invoke-OnboardResume -Sync $sync } | Should -Throw '*completed successfully; there are no failed steps to resume*'
        }
    }

    Context 'CSV bulk onboarding' {
        It 'runs converted CSV rows sequentially in dry run and reports per-row outcomes without secrets' {
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $script:Config = $script:SampleConfig
            $script:Sync = $sync
            $rows = @(
                @{ FirstName = 'Alex'; LastName = 'Example'; DepartmentId = 'sales'; LocationId = 'london'; JobTitle = ''; LicenseKeys = 'm365-e3; power-bi-pro'; GroupKeys = 'sales-team'; TicketReference = 'CHG-3001' },
                @{ FirstName = 'Sam'; LastName = 'Taylor'; DepartmentId = 'it'; LocationId = 'hq-nyc'; JobTitle = 'Support Engineer'; LicenseKeys = ''; GroupKeys = '' }
            )
            $requests = @()
            foreach ($row in $rows) { $requests += (ConvertTo-OnboardCsvRowRequest -Row $row -DryRun $true) }
            $secret = [string]$requests[0].Password

            $batch = Invoke-OnboardCsvBatch -Sync $sync -Rows $requests -DryRun

            $batch.Outcome | Should -Be 'BatchComplete'
            $batch.DryRun | Should -BeTrue
            $batch.Total | Should -Be 2
            $batch.Succeeded | Should -Be 2
            $batch.Failed | Should -Be 0
            @($batch.Results).Count | Should -Be 2
            $batch.Results[0].RowNumber | Should -Be 1
            $batch.Results[0].Upn | Should -Be 'aexample@contoso.com'
            $batch.Results[0].Outcome | Should -Be 'DryRun'
            $batch.Results[0].Label | Should -Be 'row 1 (Alex Example)'
            $batch.Results[1].RowNumber | Should -Be 2
            $batch.Results[1].Upn | Should -Be 'staylor@contoso.com'
            $batch.Results[1].Outcome | Should -Be 'DryRun'
            $batch.ReportText | Should -Match 'CSV batch dry run finished: 2 row\(s\) processed, 2 succeeded, 0 failed\.'
            $batch.ReportText | Should -Match 'Row 1: DryRun - aexample@contoso\.com Alex Example'
            $batch.ReportText | Should -Match 'Row 2: DryRun - staylor@contoso\.com Sam Taylor'
            $batch.ReportText | Should -Not -Match ([regex]::Escape($secret))
            ($batch | ConvertTo-Json -Depth 10) | Should -Not -Match ([regex]::Escape($secret))
            @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' -and $_.Uri -eq '/users' }).Count | Should -Be 0
            $sync.CreatedCount | Should -Be 0
        }

        It 'creates rows in live mode with bulk confirmation and marks every remaining row NotProcessed at the session limit' {
            $cfg = Get-OnboardTestConfig { param($c) $c.safety.maxCreatesPerSession = 1 }
            $cfg.Ok | Should -Be $true
            $sync = New-OnboardFakeSync -Config $cfg.Config
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $script:Config = $cfg.Config
            $script:Sync = $sync
            $rows = @(
                @{ FirstName = 'Alex'; LastName = 'Example'; DepartmentId = 'it'; LocationId = 'hq-nyc'; LicenseKeys = 'm365-e3'; GroupKeys = 'it-team'; TicketReference = 'CHG-4001' },
                @{ FirstName = 'Sam'; LastName = 'Taylor'; DepartmentId = 'it'; LocationId = 'hq-nyc'; LicenseKeys = 'm365-e3'; GroupKeys = 'it-team' },
                @{ FirstName = 'Pat'; LastName = 'Jones'; DepartmentId = 'it'; LocationId = 'hq-nyc'; LicenseKeys = 'm365-e3'; GroupKeys = 'it-team' }
            )
            $requests = @()
            foreach ($row in $rows) { $requests += (ConvertTo-OnboardCsvRowRequest -Row $row -DryRun $false) }
            $secrets = @($requests | ForEach-Object { [regex]::Escape([string]$_.Password) })

            $batch = Invoke-OnboardCsvBatch -Sync $sync -Rows $requests -BulkConfirmed

            $batch.Outcome | Should -Be 'BatchComplete'
            $batch.DryRun | Should -BeFalse
            $batch.Total | Should -Be 3
            $batch.Succeeded | Should -Be 1
            $batch.Failed | Should -Be 2
            @($batch.Results).Count | Should -Be 3
            $batch.Results[0].RowNumber | Should -Be 1
            $batch.Results[0].Upn | Should -Be 'aexample@contoso.com'
            $batch.Results[0].Outcome | Should -Be 'Created'
            $batch.Results[0].SummaryPath | Should -Not -BeNullOrEmpty
            $batch.Results[1].RowNumber | Should -Be 2
            $batch.Results[1].Upn | Should -Be ''
            $batch.Results[1].Outcome | Should -Be 'NotProcessed'
            ($batch.Results[1].Errors -join ' ') | Should -Match 'Session creation limit reached \(1 of 1\)'
            $batch.Results[2].RowNumber | Should -Be 3
            $batch.Results[2].Outcome | Should -Be 'NotProcessed'
            ($batch.Results[2].Errors -join ' ') | Should -Match 'Session creation limit reached \(1 of 1\)'
            $batch.ReportText | Should -Match 'CSV batch live creation finished: 3 row\(s\) processed, 1 succeeded, 2 failed\.'
            $batch.ReportText | Should -Match 'Row 2: NOT PROCESSED'
            $batch.ReportText | Should -Match 'Row 3: NOT PROCESSED'
            @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' -and $_.Uri -eq '/users' }).Count | Should -Be 1
            $sync.CreatedCount | Should -Be 1
            $batchJson = $batch | ConvertTo-Json -Depth 10
            $logRaw = Get-Content -LiteralPath $batch.Results[0].LogFile -Raw
            $summaryRaw = Get-Content -LiteralPath $batch.Results[0].SummaryPath -Raw
            foreach ($pattern in $secrets) {
                $batch.ReportText | Should -Not -Match $pattern
                $batchJson | Should -Not -Match $pattern
                $logRaw | Should -Not -Match $pattern
                $summaryRaw | Should -Not -Match $pattern
            }
        }

        It 'continues after a row fails and reports live failures without bulk confirmation' {
            $sync = New-OnboardFakeSync -Config $script:SampleConfig
            $sync.LogDirectory = $script:LogDir
            $sync.LogFile = $script:LogFile
            $script:Config = $script:SampleConfig
            $script:Sync = $sync
            $rows = @(
                @{ FirstName = 'Alex'; LastName = 'Example'; DepartmentId = 'ghost-dept'; LocationId = 'hq-nyc'; LicenseKeys = 'm365-e3'; GroupKeys = 'it-team' },
                @{ FirstName = 'Sam'; LastName = 'Taylor'; DepartmentId = 'it'; LocationId = 'hq-nyc'; LicenseKeys = 'm365-e3'; GroupKeys = 'it-team' }
            )
            $requests = @()
            foreach ($row in $rows) { $requests += (ConvertTo-OnboardCsvRowRequest -Row $row -DryRun $false) }

            $batch = Invoke-OnboardCsvBatch -Sync $sync -Rows $requests -BulkConfirmed

            $batch.Outcome | Should -Be 'BatchComplete'
            $batch.Total | Should -Be 2
            $batch.Succeeded | Should -Be 1
            $batch.Failed | Should -Be 1
            $batch.Results[0].Outcome | Should -Be 'Failed'
            ($batch.Results[0].Errors -join ' ') | Should -Match 'Department id "ghost-dept" is not defined'
            $batch.Results[1].Upn | Should -Be 'staylor@contoso.com'
            $batch.Results[1].Outcome | Should -Be 'Created'
            @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' -and $_.Uri -eq '/users' }).Count | Should -Be 1
            $sync.CreatedCount | Should -Be 1

            $script:GraphCalls.Clear()
            $script:LastCreatedUpn = 'alex.example@contoso.com'
            $script:LastCreatedDisplayName = 'Alex Example'
            $noConfirmSync = New-OnboardFakeSync -Config $script:SampleConfig
            $noConfirmSync.LogDirectory = $script:LogDir
            $noConfirmSync.LogFile = $script:LogFile
            $oneRow = ConvertTo-OnboardCsvRowRequest -Row @{ FirstName = 'Alex'; LastName = 'Example'; DepartmentId = 'it'; LocationId = 'hq-nyc'; LicenseKeys = 'm365-e3'; GroupKeys = 'it-team' } -DryRun $false
            $unconfirmed = Invoke-OnboardCsvBatch -Sync $noConfirmSync -Rows @($oneRow)

            $unconfirmed.Total | Should -Be 1
            $unconfirmed.Succeeded | Should -Be 0
            $unconfirmed.Failed | Should -Be 1
            $unconfirmed.Results[0].Outcome | Should -Be 'Failed'
            ($unconfirmed.Results[0].Errors -join ' ') | Should -Match 'Typed confirmation does not match the UPN exactly'
            @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' -and $_.Uri -eq '/users' }).Count | Should -Be 0
            $noConfirmSync.CreatedCount | Should -Be 0
        }
    }
}

