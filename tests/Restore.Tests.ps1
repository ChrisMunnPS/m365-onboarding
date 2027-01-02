# ===================================================================================================
# v1.3.0 restore feature tests: culture-dated artifact folders and file names, permissions snapshot
# export and validation, restore planning, dry-run and live restore against an in-memory Graph fake.
# ===================================================================================================

Describe 'v1.3.0 artifact naming and culture-dated run folders' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
        $script:At = [datetime]::new(2026, 12, 25, 2, 31, 0)
        $script:EnGb = [System.Globalization.CultureInfo]::GetCultureInfo('en-GB')
        $script:EnUs = [System.Globalization.CultureInfo]::GetCultureInfo('en-US')
        $script:EsEs = [System.Globalization.CultureInfo]::GetCultureInfo('es-ES')
        $script:EnCa = [System.Globalization.CultureInfo]::GetCultureInfo('en-CA')
    }

    It 'formats culture short-date digits with separators removed and two-digit day and month' {
        Get-OnboardCultureDateDigits -At $script:At -Culture $script:EnGb | Should -Be '25122026'
        Get-OnboardCultureDateDigits -At $script:At -Culture $script:EnUs | Should -Be '12252026'
        Get-OnboardCultureDateDigits -At $script:At -Culture $script:EsEs | Should -Be '25122026'
        Get-OnboardCultureDateDigits -At $script:At -Culture $script:EnCa | Should -Be '20261225'
        Get-OnboardCultureDateDigits -At ([datetime]::new(2026, 12, 29, 1, 25, 0)) -Culture $script:EnGb | Should -Be '29122026'
        Get-OnboardCultureDateDigits -At ([datetime]::new(2026, 12, 5, 1, 25, 0)) -Culture $script:EnGb | Should -Be '05122026'
        # US regional order is kept, but the day and month are padded to two digits.
        Get-OnboardCultureDateDigits -At ([datetime]::new(2026, 12, 5, 1, 25, 0)) -Culture $script:EnUs | Should -Be '12052026'
        Get-OnboardCultureDateDigits -At ([datetime]::new(2027, 1, 5, 9, 5, 0)) -Culture $script:EnUs | Should -Be '01052027'
        Get-OnboardCultureDateDigits -At ([datetime]::new(2027, 1, 5, 9, 5, 0)) -Culture $script:EnCa | Should -Be '20270105'
    }

    It 'builds culture-independent year and English month-name folders without creating them' {
        $dir = Join-Path $TestDrive 'folder-check'
        Get-OnboardArtifactFolder -Directory $dir -At $script:At | Should -Be (Join-Path $dir '2026\December')
        Get-OnboardArtifactFolder -Directory $dir -At ([datetime]::new(2027, 1, 2, 0, 5, 0)) | Should -Be (Join-Path $dir '2027\January')
        (Test-Path -LiteralPath $dir) | Should -BeFalse
    }

    It 'builds run artifact base paths with the culture date and the target username scheme' {
        $dir = Join-Path $TestDrive 'run-artifacts'
        $at = [datetime]::new(2026, 12, 29, 1, 25, 0)
        $base = Get-OnboardRunArtifactBasePath -Directory $dir -UserName 'jdoe' -At $at -Culture $script:EnGb
        $base | Should -Be (Join-Path $dir '2026\December\jdoe_onboarding_29122026_0125')
        (Test-Path -LiteralPath $dir) | Should -BeFalse

        $dot = Get-OnboardRunArtifactBasePath -Directory $dir -UserName 'john.doe' -At $at -Culture $script:EnUs
        $dot | Should -Be (Join-Path $dir '2026\December\john.doe_onboarding_12292026_0125')

        $reverse = Get-OnboardRunArtifactBasePath -Directory $dir -UserName 'doej' -At $at -Culture $script:EsEs
        $reverse | Should -Be (Join-Path $dir '2026\December\doej_onboarding_29122026_0125')

        Get-OnboardLogPath -Directory $dir -UserName 'doej' -At $at -Culture $script:EsEs -Extension 'json' | Should -Be (Join-Path $dir '2026\December\doej_onboarding_29122026_0125.json')
    }

    It 'sanitises username tokens while preserving dots and caps very long names at 64 characters' {
        Get-OnboardFileToken -Text '***' | Should -Be 'user'
        Get-OnboardFileToken -Text 'john.doe' | Should -Be 'john.doe'
        Get-OnboardFileToken -Text '..john.doe..' | Should -Be 'john.doe'
        Get-OnboardFileToken -Text 'Jane Doe/Admin:*?' | Should -Be 'JaneDoeAdmin'
        (Get-OnboardFileToken -Text ('a' * 80)).Length | Should -Be 64
    }

    It 'adds a numeric suffix when either the log or the JSON summary already exists' {
        $dir = Join-Path $TestDrive 'run-collision'
        $folder = Join-Path $dir '2026\December'
        $null = New-Item -ItemType Directory -Path $folder -Force
        $at = [datetime]::new(2026, 12, 29, 1, 25, 0)
        $first = Get-OnboardRunArtifactBasePath -Directory $dir -UserName 'jdoe' -At $at -Culture $script:EnGb
        $first | Should -Be (Join-Path $dir '2026\December\jdoe_onboarding_29122026_0125')
        Set-Content -LiteralPath ($first + '.log') -Value 'x'
        $second = Get-OnboardRunArtifactBasePath -Directory $dir -UserName 'jdoe' -At $at -Culture $script:EnGb
        $second | Should -Be (Join-Path $dir '2026\December\jdoe_onboarding_29122026_0125_2')
        Set-Content -LiteralPath ($second + '.json') -Value '{}'
        $third = Get-OnboardRunArtifactBasePath -Directory $dir -UserName 'jdoe' -At $at -Culture $script:EnGb
        $third | Should -Be (Join-Path $dir '2026\December\jdoe_onboarding_29122026_0125_3')
    }

    It 'switches the active log to a new year/month artifact with a header and returns the shared base path' {
        $dir = Join-Path $TestDrive 'switch-log'
        $sync = @{ LogDirectory = $dir; LogFile = ''; LogQueue = $null }
        $at = [datetime]::new(2026, 12, 29, 1, 25, 0)
        $base = Switch-OnboardRunLog -Sync $sync -UserName 'john.doe' -Note 'Unit test run note' -At $at -Culture $script:EnGb
        $base | Should -Be (Join-Path $dir '2026\December\john.doe_onboarding_29122026_0125')
        $sync.LogFile | Should -Be ($base + '.log')
        (Test-Path -LiteralPath $sync.LogFile) | Should -BeTrue
        $raw = Get-Content -LiteralPath $sync.LogFile -Raw
        $raw | Should -Match 'Microsoft 365 User Onboarding Tool v1\.6\.0'
        $raw | Should -Match 'Unit test run note'
        $raw | Should -Match 'Log file :'
        (Test-Path -LiteralPath (Join-Path $dir '2026\December')) | Should -BeTrue

        $secondBase = Switch-OnboardRunLog -Sync $sync -UserName 'john.doe' -At $at -Culture $script:EnGb
        $secondBase | Should -Be (Join-Path $dir '2026\December\john.doe_onboarding_29122026_0125_2')
        $sync.LogFile | Should -Be ($secondBase + '.log')
    }
}

Describe 'ConvertFrom-OnboardRestoreSnapshot' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
    }

    It 'accepts a valid snapshot and exposes the user, licenses, groups and manager' {
        $doc = New-OnboardTestSnapshotDoc -Licenses @(
            [ordered]@{ skuId = 'sku-m365-e3'; skuPartNumber = 'SPE_E3'; disabledPlans = @('SWAY', 'INTUNE_SMBIZ') },
            [ordered]@{ skuPartNumber = 'POWER_BI_PRO'; disabledPlans = @() }
        ) -Groups @(
            [ordered]@{ id = 'group-1'; displayName = 'All Staff'; isDynamic = $false; isSynced = $false; isRoleAssignable = $false },
            [ordered]@{ id = 'group-2'; displayName = 'Sales Team'; isDynamic = $true; isSynced = $false; isRoleAssignable = $false }
        )
        $r = ConvertFrom-OnboardRestoreSnapshot -Json ($doc | ConvertTo-Json -Depth 12)
        $r.Ok | Should -BeTrue
        $r.Error | Should -BeNullOrEmpty
        $s = $r.Snapshot
        $s.Tool | Should -Be 'M365-Onboarding-GUI'
        $s.ToolVersion | Should -Be '1.3.0'
        $s.ExportedAt | Should -Be '2026-12-20T10:00:00.0000000+00:00'
        $s.Source | Should -Be 'PermissionsSnapshot'
        $s.SourceOutcome | Should -Be ''
        $s.SourceRunId | Should -Be ''
        $s.User.Id | Should -Be 'snapshot-user-id'
        $s.User.DisplayName | Should -Be 'John Doe'
        $s.User.UserPrincipalName | Should -Be 'jdoe@contoso.com'
        $s.User.MailNickname | Should -Be 'jdoe'
        $s.User.AccountEnabled | Should -BeTrue
        @($s.Licenses).Count | Should -Be 2
        $s.Licenses[0].SkuId | Should -Be 'sku-m365-e3'
        $s.Licenses[0].SkuPartNumber | Should -Be 'SPE_E3'
        (@($s.Licenses[0].DisabledPlans) -join ', ') | Should -Be 'SWAY, INTUNE_SMBIZ'
        $s.Licenses[1].SkuId | Should -Be ''
        $s.Licenses[1].SkuPartNumber | Should -Be 'POWER_BI_PRO'
        @($s.Licenses[1].DisabledPlans).Count | Should -Be 0
        @($s.Groups).Count | Should -Be 2
        $s.Groups[0].Id | Should -Be 'group-1'
        $s.Groups[0].DisplayName | Should -Be 'All Staff'
        $s.Groups[0].Dynamic | Should -BeFalse
        $s.Groups[1].Id | Should -Be 'group-2'
        $s.Groups[1].Dynamic | Should -BeTrue
        $s.Groups[1].Synced | Should -BeFalse
        $s.Groups[1].RoleAssignable | Should -BeFalse
        $s.Manager.Id | Should -Be 'manager-1'
        $s.Manager.DisplayName | Should -Be 'Morgan Manager'
        $s.Manager.UserPrincipalName | Should -Be 'mmanager@contoso.com'
    }

    It 'normalises the UPN, disabled plans and the alternate group flag names' {
        $doc = New-OnboardTestSnapshotDoc -Upn 'John.Doe@Contoso.COM' -NoManager -Licenses @(
            [ordered]@{ skuId = 'sku-1'; disabledPlans = @(' SWAY ', 'SWAY', '', 'INTUNE_SMBIZ') }
        ) -Groups @(
            [ordered]@{ id = 'g-1'; displayName = 'A'; dynamic = $true; synced = $false; roleAssignable = $true }
        )
        $s = ConvertTo-OnboardTestSnapshot -Doc $doc
        $s.User.UserPrincipalName | Should -Be 'john.doe@contoso.com'
        (@($s.Licenses[0].DisabledPlans) -join ', ') | Should -Be 'SWAY, INTUNE_SMBIZ'
        $s.Licenses[0].SkuPartNumber | Should -Be ''
        $s.Groups[0].Dynamic | Should -BeTrue
        $s.Groups[0].Synced | Should -BeFalse
        $s.Groups[0].RoleAssignable | Should -BeTrue
        $s.Manager | Should -BeNullOrEmpty
    }

    It 'accepts a snapshot with only a mail nickname and defaults optional arrays and flags' {
        $r = ConvertFrom-OnboardRestoreSnapshot -Json '{"User":{"mailNickname":"jdoe"}}'
        $r.Ok | Should -BeTrue
        $r.Snapshot.User.UserPrincipalName | Should -Be ''
        $r.Snapshot.User.MailNickname | Should -Be 'jdoe'
        $r.Snapshot.User.AccountEnabled | Should -BeTrue
        @($r.Snapshot.Licenses).Count | Should -Be 0
        @($r.Snapshot.Groups).Count | Should -Be 0
        $r.Snapshot.Manager | Should -BeNullOrEmpty
    }

    It 'skips duplicate group ids instead of failing' {
        $doc = New-OnboardTestSnapshotDoc -Groups @(
            [ordered]@{ id = 'group-1'; displayName = 'First' },
            [ordered]@{ id = 'GROUP-1'; displayName = 'Duplicate' },
            [ordered]@{ id = 'group-2'; displayName = 'Second' }
        )
        $s = ConvertTo-OnboardTestSnapshot -Doc $doc
        @($s.Groups).Count | Should -Be 2
        $s.Groups[0].DisplayName | Should -Be 'First'
        $s.Groups[1].Id | Should -Be 'group-2'
    }

    It 'rejects empty, whitespace and malformed JSON' {
        (ConvertFrom-OnboardRestoreSnapshot -Json '').Ok | Should -BeFalse
        (ConvertFrom-OnboardRestoreSnapshot -Json '   ').Ok | Should -BeFalse
        (ConvertFrom-OnboardRestoreSnapshot -Json $null).Ok | Should -BeFalse
        $bad = ConvertFrom-OnboardRestoreSnapshot -Json '{"User": '
        $bad.Ok | Should -BeFalse
        $bad.Error | Should -Match 'not valid JSON'
        $notObject = ConvertFrom-OnboardRestoreSnapshot -Json '[{"User":{"userPrincipalName":"jdoe@contoso.com"}}]'
        $notObject.Ok | Should -BeFalse
        $notObject.Error | Should -Match 'single JSON object'
    }

    It 'rejects snapshot JSON larger than 5 MB' {
        $big = '{"pad":"' + ('x' * 5242881) + '"}'
        $r = ConvertFrom-OnboardRestoreSnapshot -Json $big
        $r.Ok | Should -BeFalse
        $r.Error | Should -Match 'larger than 5 MB'
    }

    It 'rejects a missing or invalid User object' {
        $missing = ConvertFrom-OnboardRestoreSnapshot -Json '{"Tool":"x","Licenses":[],"Groups":[]}'
        $missing.Ok | Should -BeFalse
        $missing.Error | Should -Match 'missing a valid "User" object'
        $noId = ConvertFrom-OnboardRestoreSnapshot -Json '{"User":{"displayName":"John Doe"}}'
        $noId.Ok | Should -BeFalse
        $noId.Error | Should -Match 'userPrincipalName or mailNickname'
        $badUpn = ConvertFrom-OnboardRestoreSnapshot -Json '{"User":{"userPrincipalName":"not-a-upn"}}'
        $badUpn.Ok | Should -BeFalse
        $badUpn.Error | Should -Match 'not a valid UPN'
    }

    It 'rejects malformed Licenses arrays and entries' {
        $notArray = ConvertFrom-OnboardRestoreSnapshot -Json '{"User":{"userPrincipalName":"jdoe@contoso.com"},"Licenses":{"skuId":"sku-1"}}'
        $notArray.Ok | Should -BeFalse
        $notArray.Error | Should -Match '"Licenses" property must be a JSON array'
        $notObject = ConvertFrom-OnboardRestoreSnapshot -Json '{"User":{"userPrincipalName":"jdoe@contoso.com"},"Licenses":["SPE_E3"]}'
        $notObject.Ok | Should -BeFalse
        $notObject.Error | Should -Match 'License entry 1 in the snapshot must be a JSON object'
        $noId = ConvertFrom-OnboardRestoreSnapshot -Json '{"User":{"userPrincipalName":"jdoe@contoso.com"},"Licenses":[{"disabledPlans":[]}]}'
        $noId.Ok | Should -BeFalse
        $noId.Error | Should -Match 'must include skuId or skuPartNumber'
        $badId = ConvertFrom-OnboardRestoreSnapshot -Json '{"User":{"userPrincipalName":"jdoe@contoso.com"},"Licenses":[{"skuId":"bad sku/id"}]}'
        $badId.Ok | Should -BeFalse
        $badId.Error | Should -Match 'invalid skuId'
        $plansNotArray = ConvertFrom-OnboardRestoreSnapshot -Json '{"User":{"userPrincipalName":"jdoe@contoso.com"},"Licenses":[{"skuId":"sku-1","disabledPlans":"SWAY"}]}'
        $plansNotArray.Ok | Should -BeFalse
        $plansNotArray.Error | Should -Match 'has a "disabledPlans" value that is not a JSON array'
        $planNotString = ConvertFrom-OnboardRestoreSnapshot -Json '{"User":{"userPrincipalName":"jdoe@contoso.com"},"Licenses":[{"skuId":"sku-1","disabledPlans":[123]}]}'
        $planNotString.Ok | Should -BeFalse
        $planNotString.Error | Should -Match 'disabledPlans value that is not a string'
        $duplicate = ConvertFrom-OnboardRestoreSnapshot -Json '{"User":{"userPrincipalName":"jdoe@contoso.com"},"Licenses":[{"skuId":"sku-1"},{"skuId":"SKU-1"}]}'
        $duplicate.Ok | Should -BeFalse
        $duplicate.Error | Should -Match 'duplicates another entry'
    }

    It 'rejects malformed Groups arrays and entries' {
        $notArray = ConvertFrom-OnboardRestoreSnapshot -Json '{"User":{"userPrincipalName":"jdoe@contoso.com"},"Groups":{"id":"g-1"}}'
        $notArray.Ok | Should -BeFalse
        $notArray.Error | Should -Match '"Groups" property must be a JSON array'
        $notObject = ConvertFrom-OnboardRestoreSnapshot -Json '{"User":{"userPrincipalName":"jdoe@contoso.com"},"Groups":["group-1"]}'
        $notObject.Ok | Should -BeFalse
        $notObject.Error | Should -Match 'Group entry 1 in the snapshot must be a JSON object'
        $noId = ConvertFrom-OnboardRestoreSnapshot -Json '{"User":{"userPrincipalName":"jdoe@contoso.com"},"Groups":[{"displayName":"All Staff"}]}'
        $noId.Ok | Should -BeFalse
        $noId.Error | Should -Match 'must include the group id'
        $badId = ConvertFrom-OnboardRestoreSnapshot -Json '{"User":{"userPrincipalName":"jdoe@contoso.com"},"Groups":[{"id":"bad id"}]}'
        $badId.Ok | Should -BeFalse
        $badId.Error | Should -Match 'invalid group id'
    }

    It 'rejects a malformed Manager object' {
        $notObject = ConvertFrom-OnboardRestoreSnapshot -Json '{"User":{"userPrincipalName":"jdoe@contoso.com"},"Manager":"manager-1"}'
        $notObject.Ok | Should -BeFalse
        $notObject.Error | Should -Match 'must be a JSON object or null'
        $noId = ConvertFrom-OnboardRestoreSnapshot -Json '{"User":{"userPrincipalName":"jdoe@contoso.com"},"Manager":{"displayName":"Morgan"}}'
        $noId.Ok | Should -BeFalse
        $noId.Error | Should -Match 'must include the manager id'
        $badId = ConvertFrom-OnboardRestoreSnapshot -Json '{"User":{"userPrincipalName":"jdoe@contoso.com"},"Manager":{"id":"bad id"}}'
        $badId.Ok | Should -BeFalse
        $badId.Error | Should -Match 'has an invalid id'
    }
}

Describe 'ConvertFrom-OnboardRestoreSnapshot with onboarding creation JSON' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
    }

    It 'maps a completed creation run summary to the snapshot shape' {
        $doc = New-OnboardTestRunSummaryDoc -RunId '20261230_010857-43cba0a1' -CompletedAt '2026-12-30T01:08:59.3873956+00:00' -Licenses @(
            [ordered]@{ Key = 'm365-e3'; DisplayName = 'Microsoft 365 E3'; SkuPartNumber = 'SPE_E3'; SkuId = 'sku-m365-e3'; DisabledPlans = @('SWAY', 'INTUNE_SMBIZ') },
            [ordered]@{ Key = 'power-bi-pro'; DisplayName = 'Power BI Pro'; SkuPartNumber = 'POWER_BI_PRO'; SkuId = 'sku-power-bi-pro'; DisabledPlans = @() }
        ) -Groups @(
            [ordered]@{ Key = 'all-staff'; Id = 'group-1'; DisplayName = 'All Staff' },
            [ordered]@{ Key = 'it-team'; Id = 'group-2'; DisplayName = 'IT Team' }
        )
        $r = ConvertFrom-OnboardRestoreSnapshot -Json ($doc | ConvertTo-Json -Depth 12)
        $r.Ok | Should -BeTrue
        $r.Error | Should -BeNullOrEmpty
        $s = $r.Snapshot
        $s.Source | Should -Be 'OnboardingRun'
        $s.SourceOutcome | Should -Be 'Created'
        $s.SourceRunId | Should -Be '20261230_010857-43cba0a1'
        $s.Tool | Should -Be 'M365-Onboarding-GUI'
        $s.ToolVersion | Should -Be '1.4.0'
        $s.ExportedAt | Should -Be '2026-12-30T01:08:59.3873956+00:00'
        $s.User.Id | Should -Be 'created-user-id'
        $s.User.DisplayName | Should -Be 'John Doe'
        $s.User.UserPrincipalName | Should -Be 'jdoe@contoso.com'
        $s.User.MailNickname | Should -Be 'jdoe'
        $s.User.AccountEnabled | Should -BeTrue
        @($s.Licenses).Count | Should -Be 2
        $s.Licenses[0].SkuId | Should -Be 'sku-m365-e3'
        $s.Licenses[0].SkuPartNumber | Should -Be 'SPE_E3'
        (@($s.Licenses[0].DisabledPlans) -join ', ') | Should -Be 'SWAY, INTUNE_SMBIZ'
        $s.Licenses[1].SkuId | Should -Be 'sku-power-bi-pro'
        $s.Licenses[1].SkuPartNumber | Should -Be 'POWER_BI_PRO'
        @($s.Licenses[1].DisabledPlans).Count | Should -Be 0
        @($s.Groups).Count | Should -Be 2
        $s.Groups[0].Id | Should -Be 'group-1'
        $s.Groups[0].DisplayName | Should -Be 'All Staff'
        $s.Groups[0].Dynamic | Should -BeFalse
        $s.Groups[0].Synced | Should -BeFalse
        $s.Groups[0].RoleAssignable | Should -BeFalse
        $s.Groups[1].Id | Should -Be 'group-2'
        $s.Manager.Id | Should -Be 'manager-1'
        $s.Manager.DisplayName | Should -Be 'Morgan Manager'
        $s.Manager.UserPrincipalName | Should -Be 'mmanager@contoso.com'
    }

    It 'accepts CreatedWithWarnings and falls back to the Request identity when CreatedUser is missing' {
        $doc = New-OnboardTestRunSummaryDoc -Outcome 'CreatedWithWarnings' -NoCreatedUser -AccountEnabled $false -NoManager -Licenses @() -Groups @() -Upn 'Jane.Intern@Contoso.COM' -MailNickname 'jane.intern' -DisplayName 'Jane Intern'
        $s = (ConvertFrom-OnboardRestoreSnapshot -Json ($doc | ConvertTo-Json -Depth 12)).Snapshot
        $s.Source | Should -Be 'OnboardingRun'
        $s.SourceOutcome | Should -Be 'CreatedWithWarnings'
        $s.User.Id | Should -Be ''
        $s.User.UserPrincipalName | Should -Be 'jane.intern@contoso.com'
        $s.User.MailNickname | Should -Be 'jane.intern'
        $s.User.DisplayName | Should -Be 'Jane Intern'
        $s.User.AccountEnabled | Should -BeFalse
        @($s.Licenses).Count | Should -Be 0
        @($s.Groups).Count | Should -Be 0
        $s.Manager | Should -BeNullOrEmpty
    }

    It 'prefers CreatedUser identity, defaults a missing AccountEnabled to true and falls back to StartedAt' {
        $doc = New-OnboardTestRunSummaryDoc
        $doc['CreatedUser'] = [ordered]@{ Id = 'actual-id'; DisplayName = 'Created Display'; UserPrincipalName = 'Created.Upn@Contoso.COM'; MailNickname = 'created.nick' }
        $doc['Request']['UserPrincipalName'] = 'requested@contoso.com'
        $doc['Request']['MailNickname'] = 'requested'
        $doc['Request']['DisplayName'] = 'Requested Display'
        $doc['Request'].Remove('AccountEnabled')
        $doc.Remove('CompletedAt')
        $s = ConvertTo-OnboardTestSnapshot -Doc $doc
        $s.User.Id | Should -Be 'actual-id'
        $s.User.DisplayName | Should -Be 'Created Display'
        $s.User.UserPrincipalName | Should -Be 'created.upn@contoso.com'
        $s.User.MailNickname | Should -Be 'created.nick'
        $s.User.AccountEnabled | Should -BeTrue
        $s.ExportedAt | Should -Be '2026-12-30T01:08:57.6039166+00:00'
    }

    It 'rejects creation run JSON that is not a completed creation' {
        $dry = ConvertFrom-OnboardRestoreSnapshot -Json (New-OnboardTestRunSummaryJson -Outcome 'DryRun')
        $dry.Ok | Should -BeFalse
        $dry.Error | Should -Match 'Outcome "DryRun"'
        $dry.Error | Should -Match 'cannot be restored'
        $failed = ConvertFrom-OnboardRestoreSnapshot -Json (New-OnboardTestRunSummaryJson -Outcome 'Failed')
        $failed.Ok | Should -BeFalse
        $failed.Error | Should -Match 'Outcome "Failed"'
        $doc = New-OnboardTestRunSummaryDoc
        $doc.Remove('Outcome')
        $missing = ConvertFrom-OnboardRestoreSnapshot -Json ($doc | ConvertTo-Json -Depth 12)
        $missing.Ok | Should -BeFalse
        $missing.Error | Should -Match 'has no Outcome'
    }

    It 'rejects malformed creation run JSON structures' {
        $badRequest = ConvertFrom-OnboardRestoreSnapshot -Json '{"Outcome":"Created","Request":"not-an-object"}'
        $badRequest.Ok | Should -BeFalse
        $badRequest.Error | Should -Match 'missing a valid "Request" object'

        $noIdentity = New-OnboardTestRunSummaryDoc -NoCreatedUser -Upn '' -MailNickname ''
        $noIdentityResult = ConvertFrom-OnboardRestoreSnapshot -Json ($noIdentity | ConvertTo-Json -Depth 12)
        $noIdentityResult.Ok | Should -BeFalse
        $noIdentityResult.Error | Should -Match 'must include userPrincipalName or mailNickname'

        $badUpn = ConvertFrom-OnboardRestoreSnapshot -Json (New-OnboardTestRunSummaryJson -Upn 'not-a-upn')
        $badUpn.Ok | Should -BeFalse
        $badUpn.Error | Should -Match 'onboarding run JSON userPrincipalName "not-a-upn" is not a valid UPN'

        $doc = New-OnboardTestRunSummaryDoc
        $doc['Request']['Licenses'] = [ordered]@{ SkuId = 'sku-m365-e3' }
        $licNotArray = ConvertFrom-OnboardRestoreSnapshot -Json ($doc | ConvertTo-Json -Depth 12)
        $licNotArray.Ok | Should -BeFalse
        $licNotArray.Error | Should -Match '"Request\.Licenses" property must be a JSON array'

        $dup = ConvertFrom-OnboardRestoreSnapshot -Json (New-OnboardTestRunSummaryJson -Licenses @(
                [ordered]@{ Key = 'a'; SkuId = 'sku-1'; SkuPartNumber = 'SPE_E3' },
                [ordered]@{ Key = 'b'; SkuId = 'SKU-1'; SkuPartNumber = 'SPE_E3' }
            ))
        $dup.Ok | Should -BeFalse
        $dup.Error | Should -Match 'duplicates another entry'

        $noSku = ConvertFrom-OnboardRestoreSnapshot -Json (New-OnboardTestRunSummaryJson -Licenses @([ordered]@{ Key = 'a'; DisplayName = 'No SKU' }))
        $noSku.Ok | Should -BeFalse
        $noSku.Error | Should -Match 'must include skuId or skuPartNumber'

        $badSku = ConvertFrom-OnboardRestoreSnapshot -Json (New-OnboardTestRunSummaryJson -Licenses @([ordered]@{ SkuId = 'bad sku/id' }))
        $badSku.Ok | Should -BeFalse
        $badSku.Error | Should -Match 'invalid skuId'

        $doc = New-OnboardTestRunSummaryDoc
        $doc['Request']['Groups'] = 'not-an-array'
        $grpNotArray = ConvertFrom-OnboardRestoreSnapshot -Json ($doc | ConvertTo-Json -Depth 12)
        $grpNotArray.Ok | Should -BeFalse
        $grpNotArray.Error | Should -Match '"Request\.Groups" property must be a JSON array'

        $grpNoId = ConvertFrom-OnboardRestoreSnapshot -Json (New-OnboardTestRunSummaryJson -Groups @([ordered]@{ Key = 'all-staff'; DisplayName = 'All Staff' }))
        $grpNoId.Ok | Should -BeFalse
        $grpNoId.Error | Should -Match 'must include the group id'

        $mgrNotObject = ConvertFrom-OnboardRestoreSnapshot -Json (New-OnboardTestRunSummaryJson -Manager 'manager-1')
        $mgrNotObject.Ok | Should -BeFalse
        $mgrNotObject.Error | Should -Match '"Request\.Manager" property must be a JSON object or null'

        $mgrNoId = ConvertFrom-OnboardRestoreSnapshot -Json (New-OnboardTestRunSummaryJson -Manager ([ordered]@{ DisplayName = 'Morgan' }))
        $mgrNoId.Ok | Should -BeFalse
        $mgrNoId.Error | Should -Match '"Request\.Manager" object must include the manager id'
    }

    It 'plans a restore from a creation JSON using the same rules as a snapshot' {
        $snap = ConvertTo-OnboardTestSnapshot -Doc (New-OnboardTestRunSummaryDoc -AccountEnabled $true -Licenses @(
                [ordered]@{ Key = 'm365-e3'; SkuId = 'sku-m365-e3'; SkuPartNumber = 'SPE_E3'; DisabledPlans = @('SWAY') }
            ) -Groups @(
                [ordered]@{ Key = 'all-staff'; Id = 'group-1'; DisplayName = 'All Staff' }
            ) -Manager ([ordered]@{ Id = 'manager-1'; DisplayName = 'Morgan Manager'; UserPrincipalName = 'mmanager@contoso.com' }))
        $catalog = @([pscustomobject]@{ DisplayName = 'Microsoft 365 E3'; SkuPartNumber = 'SPE_E3'; SkuId = 'sku-m365-e3'; Available = 20; Assignable = $true; Detail = '20 of 25 seat(s) available' })
        $plan = Get-OnboardRestorePlan -Snapshot $snap -Catalog $catalog -CurrentLicenses @() -CurrentGroupIds @() -CurrentAccountEnabled $false -CurrentManagerId ''
        (@($plan.Actions | ForEach-Object { $_.Type }) -join ', ') | Should -Be 'EnableAccount, AssignLicense, AddGroup, SetManager'
        @($plan.Warnings).Count | Should -Be 0
        $licenseAction = @($plan.Actions | Where-Object { $_.Type -eq 'AssignLicense' })[0]
        $licenseAction.SkuId | Should -Be 'sku-m365-e3'
        (@($licenseAction.DisabledPlans) -join ', ') | Should -Be 'SWAY'
    }
}

Describe 'Get-OnboardRestorePlan' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')

        function New-RestoreTestCatalog {
            return @(
                [pscustomobject]@{ Key = 'm365-e3'; DisplayName = 'Microsoft 365 E3'; SkuPartNumber = 'SPE_E3'; SkuId = 'sku-m365-e3'; DisabledPlans = @(); Available = 20; Assignable = $true; Detail = '20 of 25 seat(s) available' },
                [pscustomobject]@{ Key = 'm365-e5'; DisplayName = 'Microsoft 365 E5'; SkuPartNumber = 'SPE_E5'; SkuId = 'sku-m365-e5'; DisabledPlans = @(); Available = 10; Assignable = $true; Detail = '10 of 25 seat(s) available' },
                [pscustomobject]@{ Key = 'o365-e3'; DisplayName = 'Office 365 E3'; SkuPartNumber = 'ENTERPRISEPACK'; SkuId = 'sku-o365-e3'; DisabledPlans = @(); Available = 5; Assignable = $true; Detail = '5 of 25 seat(s) available' },
                [pscustomobject]@{ Key = 'power-bi-pro'; DisplayName = 'Power BI Pro'; SkuPartNumber = 'POWER_BI_PRO'; SkuId = 'sku-power-bi-pro'; DisabledPlans = @(); Available = 3; Assignable = $true; Detail = '3 of 25 seat(s) available' },
                [pscustomobject]@{ Key = 'suspended'; DisplayName = 'Suspended Suite'; SkuPartNumber = 'SUSPENDED'; SkuId = ''; DisabledPlans = @(); Available = 0; Assignable = $false; Detail = 'SKU SUSPENDED is present but not enabled (status: Suspended).' }
            )
        }
    }

    It 'builds enable, assign, add-group and manager actions and warns for unsafe groups' {
        $snapshot = ConvertTo-OnboardTestSnapshot -Doc (New-OnboardTestSnapshotDoc -AccountEnabled $true -Licenses @(
                [ordered]@{ skuId = 'sku-m365-e3'; skuPartNumber = 'SPE_E3'; disabledPlans = @('SWAY') },
                [ordered]@{ skuId = 'sku-power-bi-pro'; skuPartNumber = 'POWER_BI_PRO'; disabledPlans = @() }
            ) -Groups @(
                [ordered]@{ id = 'group-safe-1'; displayName = 'All Staff' },
                [ordered]@{ id = 'group-safe-2'; displayName = 'IT Team' },
                [ordered]@{ id = 'group-dynamic'; displayName = 'Dynamic Team'; isDynamic = $true },
                [ordered]@{ id = 'group-synced'; displayName = 'Synced Team'; isSynced = $true },
                [ordered]@{ id = 'group-role'; displayName = 'Privileged Team'; isRoleAssignable = $true }
            ))
        $plan = Get-OnboardRestorePlan -Snapshot $snapshot -Catalog (New-RestoreTestCatalog) -CurrentLicenses @() -CurrentGroupIds @('group-safe-2') -CurrentAccountEnabled $false -CurrentManagerId 'manager-old'

        (@($plan.Actions | ForEach-Object { $_.Key }) -join ', ') | Should -Be 'account:enable, license:sku-m365-e3, license:sku-power-bi-pro, group:group-safe-1, manager'
        (@($plan.Actions | ForEach-Object { $_.Type }) -join ', ') | Should -Be 'EnableAccount, AssignLicense, AssignLicense, AddGroup, SetManager'
        @($plan.Warnings).Count | Should -Be 3
        $w = $plan.Warnings -join ' '
        $w | Should -Match 'Dynamic Team.*dynamic membership'
        $w | Should -Match 'Synced Team.*synchronized from on-premises'
        $w | Should -Match 'Privileged Team.*role-assignable'

        $enable = @($plan.Actions | Where-Object { $_.Type -eq 'EnableAccount' })[0]
        $enable.Title | Should -Match 'jdoe@contoso\.com'
        $lic = @($plan.Actions | Where-Object { $_.Key -eq 'license:sku-m365-e3' })[0]
        $lic.SkuId | Should -Be 'sku-m365-e3'
        $lic.SkuPartNumber | Should -Be 'SPE_E3'
        (@($lic.DisabledPlans) -join ',') | Should -Be 'SWAY'
        $power = @($plan.Actions | Where-Object { $_.Key -eq 'license:sku-power-bi-pro' })[0]
        @($power.DisabledPlans).Count | Should -Be 0
        $group = @($plan.Actions | Where-Object { $_.Type -eq 'AddGroup' })[0]
        $group.TargetId | Should -Be 'group-safe-1'
        $mgr = @($plan.Actions | Where-Object { $_.Type -eq 'SetManager' })[0]
        $mgr.TargetId | Should -Be 'manager-1'
    }

    It 'leaves the account disabled and warns when the snapshot shows a disabled account and no manager' {
        $snapshot = ConvertTo-OnboardTestSnapshot -Doc (New-OnboardTestSnapshotDoc -AccountEnabled $false -Licenses @() -Groups @() -NoManager)
        $plan = Get-OnboardRestorePlan -Snapshot $snapshot -Catalog (New-RestoreTestCatalog) -CurrentLicenses @() -CurrentGroupIds @() -CurrentAccountEnabled $false -CurrentManagerId 'manager-old'
        @($plan.Actions).Count | Should -Be 0
        @($plan.Warnings).Count | Should -Be 2
        ($plan.Warnings -join ' ') | Should -Match 'snapshot shows the account disabled'
        ($plan.Warnings -join ' ') | Should -Match 'does not include a manager'
    }

    It 'does not enable an account that is already enabled' {
        $snapshot = ConvertTo-OnboardTestSnapshot -Doc (New-OnboardTestSnapshotDoc -AccountEnabled $true -Licenses @() -Groups @() -Manager ([ordered]@{ id = 'manager-1' }))
        $plan = Get-OnboardRestorePlan -Snapshot $snapshot -Catalog (New-RestoreTestCatalog) -CurrentLicenses @() -CurrentGroupIds @() -CurrentAccountEnabled $true -CurrentManagerId 'manager-1'
        @($plan.Actions).Count | Should -Be 0
        @($plan.Warnings).Count | Should -Be 0
    }

    It 'updates a license only when its disabled plans differ from the snapshot' {
        $snapshot = ConvertTo-OnboardTestSnapshot -Doc (New-OnboardTestSnapshotDoc -Licenses @(
                [ordered]@{ skuId = 'sku-m365-e3'; skuPartNumber = 'SPE_E3'; disabledPlans = @('SWAY', 'INTUNE_SMBIZ') }
            ) -Groups @() -Manager ([ordered]@{ id = 'manager-1' }))

        $same = Get-OnboardRestorePlan -Snapshot $snapshot -Catalog (New-RestoreTestCatalog) -CurrentLicenses @(
            [pscustomobject]@{ SkuId = 'sku-m365-e3'; SkuPartNumber = 'SPE_E3'; DisabledPlans = @('intune_smbiz', 'sway') }
        ) -CurrentGroupIds @() -CurrentAccountEnabled $true -CurrentManagerId 'manager-1'
        @($same.Actions).Count | Should -Be 0
        @($same.Warnings).Count | Should -Be 0

        $changed = Get-OnboardRestorePlan -Snapshot $snapshot -Catalog (New-RestoreTestCatalog) -CurrentLicenses @(
            [pscustomobject]@{ SkuId = 'sku-m365-e3'; SkuPartNumber = 'SPE_E3'; DisabledPlans = @('SWAY') }
        ) -CurrentGroupIds @() -CurrentAccountEnabled $true -CurrentManagerId 'manager-1'
        @($changed.Actions).Count | Should -Be 1
        $changed.Actions[0].Type | Should -Be 'UpdateLicense'
        $changed.Actions[0].Key | Should -Be 'license:sku-m365-e3'
        (@($changed.Actions[0].DisabledPlans) -join ', ') | Should -Be 'SWAY, INTUNE_SMBIZ'

        $bySpn = Get-OnboardRestorePlan -Snapshot $snapshot -Catalog (New-RestoreTestCatalog) -CurrentLicenses @(
            [pscustomobject]@{ SkuId = ''; SkuPartNumber = 'SPE_E3'; DisabledPlans = @('SWAY', 'INTUNE_SMBIZ') }
        ) -CurrentGroupIds @() -CurrentAccountEnabled $true -CurrentManagerId 'manager-1'
        @($bySpn.Actions).Count | Should -Be 0
    }

    It 'warns and skips licenses that are missing, non-assignable, have no SKU id or have no free seats' {
        $catalog = @(New-RestoreTestCatalog) + @(
            [pscustomobject]@{ Key = 'full'; DisplayName = 'Full Suite'; SkuPartNumber = 'FULL'; SkuId = 'sku-full'; DisabledPlans = @(); Available = 0; Assignable = $true; Detail = '0 of 5 seat(s) available' },
            [pscustomobject]@{ Key = 'noid'; DisplayName = 'No Id Suite'; SkuPartNumber = 'NOID'; SkuId = ''; DisabledPlans = @(); Available = 5; Assignable = $true; Detail = '5 of 5 seat(s) available' }
        )
        $snapshot = ConvertTo-OnboardTestSnapshot -Doc (New-OnboardTestSnapshotDoc -Licenses @(
                [ordered]@{ skuId = 'sku-ghost'; skuPartNumber = 'GHOST'; disabledPlans = @() },
                [ordered]@{ skuPartNumber = 'SUSPENDED'; disabledPlans = @() },
                [ordered]@{ skuId = 'sku-noid'; skuPartNumber = 'NOID'; disabledPlans = @() },
                [ordered]@{ skuId = 'sku-full'; skuPartNumber = 'FULL'; disabledPlans = @() }
            ) -Groups @() -Manager ([ordered]@{ id = 'manager-1' }))
        $plan = Get-OnboardRestorePlan -Snapshot $snapshot -Catalog $catalog -CurrentLicenses @() -CurrentGroupIds @() -CurrentAccountEnabled $true -CurrentManagerId 'manager-1'
        @($plan.Actions).Count | Should -Be 0
        @($plan.Warnings).Count | Should -Be 4
        $w = $plan.Warnings -join ' '
        $w | Should -Match 'License GHOST was not found in the tenant license catalog'
        $w | Should -Match 'License SUSPENDED \(Suspended Suite\) is not assignable in this tenant'
        $w | Should -Match 'License NOID \(No Id Suite\) has no assignable SKU id'
        $w | Should -Match 'No available seats for license FULL \(Full Suite\)'
    }

    It 'matches a snapshot license by SKU part number when its skuId is not in the catalog' {
        $snapshot = ConvertTo-OnboardTestSnapshot -Doc (New-OnboardTestSnapshotDoc -Licenses @(
                [ordered]@{ skuId = 'sku-previous'; skuPartNumber = 'SPE_E3'; disabledPlans = @('SWAY') }
            ) -Groups @() -Manager ([ordered]@{ id = 'manager-1' }))
        $plan = Get-OnboardRestorePlan -Snapshot $snapshot -Catalog (New-RestoreTestCatalog) -CurrentLicenses @() -CurrentGroupIds @() -CurrentAccountEnabled $true -CurrentManagerId 'manager-1'
        @($plan.Actions).Count | Should -Be 1
        $plan.Actions[0].Type | Should -Be 'AssignLicense'
        $plan.Actions[0].SkuId | Should -Be 'sku-m365-e3'
        $plan.Actions[0].SkuPartNumber | Should -Be 'SPE_E3'
    }

    It 'adds only missing safe groups and never plans to remove existing memberships' {
        $snapshot = ConvertTo-OnboardTestSnapshot -Doc (New-OnboardTestSnapshotDoc -Licenses @() -Groups @(
                [ordered]@{ id = 'group-existing'; displayName = 'Existing Team' },
                [ordered]@{ id = 'group-new'; displayName = 'New Team' }
            ) -Manager ([ordered]@{ id = 'manager-1' }))
        $plan = Get-OnboardRestorePlan -Snapshot $snapshot -Catalog (New-RestoreTestCatalog) -CurrentLicenses @() -CurrentGroupIds @('GROUP-EXISTING', 'group-other') -CurrentAccountEnabled $true -CurrentManagerId 'manager-1'
        @($plan.Actions).Count | Should -Be 1
        $plan.Actions[0].Type | Should -Be 'AddGroup'
        $plan.Actions[0].TargetId | Should -Be 'group-new'
        @($plan.Actions | Where-Object { $_.Type -match 'Remove' }).Count | Should -Be 0
        @($plan.Warnings).Count | Should -Be 0
    }

    It 'restores the manager only when it differs and warns when the snapshot has no manager' {
        $withManager = ConvertTo-OnboardTestSnapshot -Doc (New-OnboardTestSnapshotDoc -Licenses @() -Groups @() -Manager ([ordered]@{ id = 'manager-1'; displayName = 'Morgan Manager' }))
        $same = Get-OnboardRestorePlan -Snapshot $withManager -Catalog (New-RestoreTestCatalog) -CurrentLicenses @() -CurrentGroupIds @() -CurrentAccountEnabled $true -CurrentManagerId 'MANAGER-1'
        @($same.Actions).Count | Should -Be 0
        @($same.Warnings).Count | Should -Be 0

        $different = Get-OnboardRestorePlan -Snapshot $withManager -Catalog (New-RestoreTestCatalog) -CurrentLicenses @() -CurrentGroupIds @() -CurrentAccountEnabled $true -CurrentManagerId 'manager-old'
        @($different.Actions).Count | Should -Be 1
        $different.Actions[0].Type | Should -Be 'SetManager'
        $different.Actions[0].TargetId | Should -Be 'manager-1'

        $noManager = ConvertTo-OnboardTestSnapshot -Doc (New-OnboardTestSnapshotDoc -Licenses @() -Groups @() -NoManager)
        $none = Get-OnboardRestorePlan -Snapshot $noManager -Catalog (New-RestoreTestCatalog) -CurrentLicenses @() -CurrentGroupIds @() -CurrentAccountEnabled $true -CurrentManagerId 'manager-old'
        @($none.Actions).Count | Should -Be 0
        @($none.Warnings).Count | Should -Be 1
        $none.Warnings[0] | Should -Match 'does not include a manager'
    }
}

Describe 'Get-OnboardUserPermissionSnapshot' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')

        function Wait-OnboardGraphRetry {
            [CmdletBinding()]
            param([int]$Milliseconds = 0)
            $script:RetryDelays.Add($Milliseconds)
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
            $path = [string]$Uri
            if ($path -match '^https?://[^/]+/(v1\.0|beta)(/.*)?$') { $path = $Matches[2]; if ([string]::IsNullOrEmpty($path)) { $path = '/' } }
            $script:GraphCalls.Add([pscustomobject]@{ Method = $Method; Uri = $path; Body = $Body })
            $route = [uri]::UnescapeDataString($path)
            if ($Method -eq 'GET' -and $route -match '^/users/([^/]+)/manager\?') {
                if ($script:ManagerThrows) { throw 'Simulated manager lookup failure' }
                return $script:SnapshotManager
            }
            if ($Method -eq 'GET' -and $route -match '^/users/([^/]+)/memberOf/microsoft\.graph\.group\?') {
                if ($route -match '\$select=id,displayName$') { return [pscustomobject]@{ value = @($script:MinimalGroups) } }
                if ($script:RichSelectThrows) { throw 'Simulated selective group lookup failure' }
                return [pscustomobject]@{ value = @($script:SnapshotGroups) }
            }
            if ($Method -eq 'GET' -and $route -match '^/users/([^/]+)/licenseDetails') {
                return [pscustomobject]@{ value = @($script:SnapshotLicenses) }
            }
            if ($Method -eq 'GET' -and $route -match '^/groups/([^/?]+)\?') {
                $gid = $Matches[1]
                if ($script:FullGroups.ContainsKey($gid)) { return $script:FullGroups[$gid] }
                return $null
            }
            if ($Method -eq 'GET' -and $route -match '^/users/([^/?]+)\?') {
                $who = $Matches[1]
                if ($null -ne $script:ExportUser -and ($who -ieq [string]$script:ExportUser.userPrincipalName -or $who -ieq [string]$script:ExportUser.id)) { return $script:ExportUser }
                return $null
            }
            throw ('Unexpected Microsoft Graph call in snapshot export test fake: {0} {1}' -f $Method, $Uri)
        }
    }

    BeforeEach {
        $script:GraphCalls = [System.Collections.Generic.List[object]]::new()
        $script:RetryDelays = [System.Collections.Generic.List[int]]::new()
        $script:LogDir = Join-Path $TestDrive ('export-logs-' + [guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $script:LogDir -Force
        $script:LogFile = Join-Path $script:LogDir 'session.log'
        $script:Sync = $null
        $script:ExportUser = [pscustomobject]@{ id = 'source-user-id'; displayName = 'Jane Intern'; userPrincipalName = 'jane.intern@contoso.com'; mailNickname = 'jane.intern'; accountEnabled = $false }
        $script:SnapshotLicenses = @(
            [pscustomobject]@{ skuId = 'sku-m365-e3'; skuPartNumber = 'SPE_E3'; disabledPlans = @('SWAY') },
            [pscustomobject]@{ skuId = 'sku-m365-e3'; skuPartNumber = 'SPE_E3'; disabledPlans = @('SWAY') },
            [pscustomobject]@{ skuId = 'sku-power-bi-pro'; skuPartNumber = 'POWER_BI_PRO'; disabledPlans = @() }
        )
        $script:SnapshotGroups = @(
            [pscustomobject]@{ id = 'group-safe'; displayName = 'All Staff'; groupTypes = @('Unified'); membershipRule = $null; onPremisesSyncEnabled = $null; isAssignableToRole = $false },
            [pscustomobject]@{ id = 'group-dynamic'; displayName = 'Dynamic Sales'; groupTypes = @('DynamicMembership'); membershipRule = 'user.department -eq "Sales"'; onPremisesSyncEnabled = $null; isAssignableToRole = $false },
            [pscustomobject]@{ id = 'group-synced'; displayName = 'AD Synced'; groupTypes = @(); membershipRule = $null; onPremisesSyncEnabled = $true; isAssignableToRole = $false },
            [pscustomobject]@{ id = 'group-role'; displayName = 'Privileged Access'; groupTypes = @(); membershipRule = $null; onPremisesSyncEnabled = $null; isAssignableToRole = $true }
        )
        $script:MinimalGroups = @($script:SnapshotGroups | ForEach-Object { [pscustomobject]@{ id = $_.id; displayName = $_.displayName } })
        $script:FullGroups = @{}
        foreach ($g in @($script:SnapshotGroups)) { $script:FullGroups[[string]$g.id] = $g }
        $script:SnapshotManager = [pscustomobject]@{ id = 'manager-1'; displayName = 'Morgan Manager'; userPrincipalName = 'mmanager@contoso.com' }
        $script:ManagerThrows = $false
        $script:RichSelectThrows = $false
    }

    It 'captures the user, deduplicated direct licenses, direct groups with safety flags and the manager' {
        $sync = New-OnboardFakeSync -Config (Get-OnboardSampleConfig)
        $sync.LogDirectory = $script:LogDir
        $sync.LogFile = $script:LogFile
        $script:Sync = $sync

        $snap = Get-OnboardUserPermissionSnapshot -Sync $sync -Upn 'jane.intern@contoso.com'

        $snap.Tool | Should -Be 'M365-Onboarding-GUI'
        $snap.ToolVersion | Should -Be '1.6.0'
        $snap.ExportedAt | Should -Match '^\d{4}-\d{2}-\d{2}T'
        $snap.User.Id | Should -Be 'source-user-id'
        $snap.User.DisplayName | Should -Be 'Jane Intern'
        $snap.User.UserPrincipalName | Should -Be 'jane.intern@contoso.com'
        $snap.User.MailNickname | Should -Be 'jane.intern'
        $snap.User.AccountEnabled | Should -BeFalse
        @($snap.Licenses).Count | Should -Be 2
        $snap.Licenses[0].skuId | Should -Be 'sku-m365-e3'
        $snap.Licenses[0].skuPartNumber | Should -Be 'SPE_E3'
        (@($snap.Licenses[0].disabledPlans) -join ',') | Should -Be 'SWAY'
        $snap.Licenses[1].skuId | Should -Be 'sku-power-bi-pro'
        @($snap.Licenses[1].disabledPlans).Count | Should -Be 0

        @($snap.Groups).Count | Should -Be 4
        $byId = @{}
        foreach ($g in @($snap.Groups)) { $byId[[string]$g.id] = $g }
        $byId['group-safe'].displayName | Should -Be 'All Staff'
        $byId['group-safe'].isDynamic | Should -BeFalse
        $byId['group-safe'].isSynced | Should -BeFalse
        $byId['group-safe'].isRoleAssignable | Should -BeFalse
        $byId['group-dynamic'].isDynamic | Should -BeTrue
        $byId['group-dynamic'].isSynced | Should -BeFalse
        $byId['group-synced'].isSynced | Should -BeTrue
        $byId['group-role'].isRoleAssignable | Should -BeTrue
        $snap.Manager.id | Should -Be 'manager-1'
        $snap.Manager.displayName | Should -Be 'Morgan Manager'
        $snap.Manager.userPrincipalName | Should -Be 'mmanager@contoso.com'

        @($script:GraphCalls | Where-Object { $_.Method -ne 'GET' }).Count | Should -Be 0
        @($script:GraphCalls).Count | Should -Be 4
        $logRaw = Get-Content -LiteralPath $script:LogFile -Raw
        $logRaw | Should -Match 'Permissions snapshot exported for Jane Intern <jane\.intern@contoso\.com>: 2 direct license\(s\), 4 direct group\(s\), manager: Morgan Manager\.'

        $parsed = ConvertFrom-OnboardRestoreSnapshot -Json ($snap | ConvertTo-Json -Depth 12)
        $parsed.Ok | Should -BeTrue
        $parsed.Snapshot.User.AccountEnabled | Should -BeFalse
        $parsedBy = @{}
        foreach ($g in @($parsed.Snapshot.Groups)) { $parsedBy[[string]$g.Id] = $g }
        $parsedBy['group-dynamic'].Dynamic | Should -BeTrue
        $parsedBy['group-synced'].Synced | Should -BeTrue
        $parsedBy['group-role'].RoleAssignable | Should -BeTrue
        $parsed.Snapshot.Manager.Id | Should -Be 'manager-1'
    }

    It 'returns a null manager when the manager lookup fails' {
        $script:ManagerThrows = $true
        $sync = New-OnboardFakeSync -Config (Get-OnboardSampleConfig)
        $sync.LogDirectory = $script:LogDir
        $sync.LogFile = $script:LogFile
        $script:Sync = $sync

        $snap = Get-OnboardUserPermissionSnapshot -Sync $sync -Upn 'jane.intern@contoso.com'

        $snap.Manager | Should -BeNullOrEmpty
        @($snap.Licenses).Count | Should -Be 2
        (Get-Content -LiteralPath $script:LogFile -Raw) | Should -Match 'manager: none'
    }

    It 'falls back to per-group lookups when the richer group select is unavailable' {
        $script:RichSelectThrows = $true
        $sync = New-OnboardFakeSync -Config (Get-OnboardSampleConfig)
        $sync.LogDirectory = $script:LogDir
        $sync.LogFile = $script:LogFile
        $script:Sync = $sync

        $snap = Get-OnboardUserPermissionSnapshot -Sync $sync -Upn 'jane.intern@contoso.com'

        @($snap.Groups).Count | Should -Be 4
        $byId = @{}
        foreach ($g in @($snap.Groups)) { $byId[[string]$g.id] = $g }
        $byId['group-safe'].isDynamic | Should -BeFalse
        $byId['group-dynamic'].isDynamic | Should -BeTrue
        $byId['group-synced'].isSynced | Should -BeTrue
        $byId['group-role'].isRoleAssignable | Should -BeTrue
        @($script:GraphCalls | Where-Object { $_.Method -eq 'GET' -and $_.Uri -match '^/groups/' }).Count | Should -Be 4
    }

    It 'rejects an invalid UPN and a disconnected session before any Graph call' {
        $sync = New-OnboardFakeSync -Config (Get-OnboardSampleConfig)
        $sync.LogDirectory = $script:LogDir
        $sync.LogFile = $script:LogFile
        $script:Sync = $sync
        { Get-OnboardUserPermissionSnapshot -Sync $sync -Upn 'not-a-upn' } | Should -Throw '*not a valid user principal name*'
        { Get-OnboardUserPermissionSnapshot -Sync $sync -Upn '' } | Should -Throw '*Enter the user principal name*'
        @($script:GraphCalls).Count | Should -Be 0

        $offline = New-OnboardFakeSync -Config (Get-OnboardSampleConfig) -Disconnected
        $offline.LogDirectory = $script:LogDir
        $offline.LogFile = $script:LogFile
        { Get-OnboardUserPermissionSnapshot -Sync $offline -Upn 'jane.intern@contoso.com' } | Should -Throw '*not connected*'
        @($script:GraphCalls).Count | Should -Be 0
    }

    It 'fails when the user does not exist in the tenant' {
        $script:ExportUser = $null
        $sync = New-OnboardFakeSync -Config (Get-OnboardSampleConfig)
        $sync.LogDirectory = $script:LogDir
        $sync.LogFile = $script:LogFile
        $script:Sync = $sync
        { Get-OnboardUserPermissionSnapshot -Sync $sync -Upn 'ghost@contoso.com' } | Should -Throw '*was not found in the tenant*'
    }
}

Describe 'Invoke-OnboardUserRestore' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')

        function Wait-OnboardGraphRetry {
            [CmdletBinding()]
            param([int]$Milliseconds = 0)
            $script:RetryDelays.Add($Milliseconds)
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
            $path = [string]$Uri
            if ($path -match '^https?://[^/]+/(v1\.0|beta)(/.*)?$') { $path = $Matches[2]; if ([string]::IsNullOrEmpty($path)) { $path = '/' } }
            $script:GraphCalls.Add([pscustomobject]@{ Method = $Method; Uri = $path; Body = $Body })
            $route = [uri]::UnescapeDataString($path)

            foreach ($f in @($script:FailCalls)) {
                if ($null -ne $f -and [string]$f.Method -eq $Method -and $route -like [string]$f.Uri) { throw [string]$f.Message }
            }

            if ($Method -eq 'GET' -and $route -match '^/users/([^/]+)/manager\?') {
                if ($script:CurrentManagerThrows) { throw 'Simulated current manager lookup failure' }
                return $script:CurrentManager
            }
            if ($Method -eq 'GET' -and $route -match '^/users/([^/]+)/memberOf/') {
                if ($script:MemberOfThrows) { throw 'Simulated memberOf failure' }
                return [pscustomobject]@{ value = @($script:CurrentGroups) }
            }
            if ($Method -eq 'GET' -and $route -match '^/users/([^/]+)/licenseDetails') {
                return [pscustomobject]@{ value = @($script:CurrentLicenses) }
            }
            if ($Method -eq 'GET' -and $route -match '^/users/([^/?]+)\?') {
                $who = $Matches[1]
                if ($null -ne $script:TargetUser -and ($who -ieq [string]$script:TargetUser.userPrincipalName -or $who -ieq [string]$script:TargetUser.id)) { return $script:TargetUser }
                return $null
            }
            if ($Method -eq 'GET' -and $route -match '^/groups/([^/?]+)\?') {
                $gid = $Matches[1]
                if ($script:LiveGroups.ContainsKey($gid)) { return $script:LiveGroups[$gid] }
                return $null
            }
            if ($Method -eq 'PATCH' -and $route -match '^/users/([^/?]+)$') { return $null }
            if ($Method -eq 'POST' -and $route -match '^/users/([^/]+)/assignLicense$') { return $null }
            if ($Method -eq 'POST' -and $route -match '^/groups/([^/]+)/members/\$ref$') { return $null }
            if ($Method -eq 'PUT' -and $route -match '^/users/([^/]+)/manager/\$ref$') { return $null }
            throw ('Unexpected Microsoft Graph call in restore test fake: {0} {1}' -f $Method, $Uri)
        }

        function New-RestoreTestSync {
            param($Config, [switch]$Disconnected)
            $s = New-OnboardFakeSync -Config $Config -Disconnected:$Disconnected
            $s.LogDirectory = $script:LogDir
            $s.LogFile = $script:SessionLog
            return $s
        }

        function New-RestoreTestRequest {
            param(
                [string]$Upn = 'jane.intern@contoso.com',
                [string]$SnapshotJson = '',
                [bool]$DryRun = $true,
                [string]$Confirmation = ''
            )
            return @{ TargetUpn = $Upn; DryRun = $DryRun; SnapshotJson = $SnapshotJson; SnapshotPath = ''; Confirmation = $Confirmation }
        }

        function Get-NoGroupsTestConfig {
            $built = Get-OnboardTestConfig { param($c)
                $c.groups = @()
                foreach ($d in $c.departments) { $d.groupKeys = @() }
                $c.requirements.requireAtLeastOneGroup = $false
                $c.options.contractor.excludeGroupKeys = @()
            }
            if (-not $built.Ok) { throw ('No-groups test config is invalid: ' + ($built.Errors -join '; ')) }
            return $built.Config
        }

        function Get-ExpectedRunFolder {
            $now = Get-Date
            return (Join-Path $script:LogDir (Join-Path $now.ToString('yyyy', [System.Globalization.CultureInfo]::InvariantCulture) $now.ToString('MMMM', [System.Globalization.CultureInfo]::InvariantCulture)))
        }
    }

    BeforeEach {
        $script:GraphCalls = [System.Collections.Generic.List[object]]::new()
        $script:RetryDelays = [System.Collections.Generic.List[int]]::new()
        $script:FailCalls = @()
        $script:LogDir = Join-Path $TestDrive ('restore-logs-' + [guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $script:LogDir -Force
        $script:SessionLog = Join-Path $script:LogDir 'session.log'
        $script:Sync = $null
        $script:CurrentLicenses = @()
        $script:CurrentGroups = @()
        $script:CurrentManager = $null
        $script:CurrentManagerThrows = $false
        $script:MemberOfThrows = $false
        $script:LiveGroups = @{}
        $script:TargetUser = [pscustomobject]@{
            id = 'target-user-id'; displayName = 'Jane Intern'; userPrincipalName = 'jane.intern@contoso.com'; mailNickname = 'jane.intern'; accountEnabled = $false
        }
        $script:LiveGroups['group-safe-1'] = [pscustomobject]@{ id = 'group-safe-1'; displayName = 'All Staff'; groupTypes = @('Unified'); membershipRule = $null; onPremisesSyncEnabled = $null; isAssignableToRole = $false }
    }

    It 'returns a dry-run restore plan with no Graph writes and writes a culture-dated run log and JSON summary' {
        $sync = New-RestoreTestSync -Config (Get-OnboardSampleConfig)
        $json = New-OnboardTestSnapshotJson -Upn 'jane.intern@contoso.com' -MailNickname 'jane.intern' -AccountEnabled $true -Licenses @(
            [ordered]@{ skuId = 'sku-m365-e3'; skuPartNumber = 'SPE_E3'; disabledPlans = @('SWAY') }
        ) -Groups @(
            [ordered]@{ id = 'group-safe-1'; displayName = 'All Staff' }
        ) -Manager ([ordered]@{ id = 'manager-1'; displayName = 'Morgan Manager'; userPrincipalName = 'mmanager@contoso.com' })

        $result = Invoke-OnboardUserRestore -Sync $sync -Request (New-RestoreTestRequest -SnapshotJson $json -DryRun $true)

        $result.Outcome | Should -Be 'DryRun'
        $result.Mode | Should -Be 'DryRun'
        $result.DryRun | Should -BeTrue
        @($result.Errors).Count | Should -Be 0
        @($result.Steps).Count | Should -Be 4
        @($result.Steps | Where-Object { [string]$_.Status -ne 'DryRun' }).Count | Should -Be 0
        ($result.Warnings -join ' ') | Should -Match 'Dry run only: no changes were made to the tenant\.'
        @($script:GraphCalls | Where-Object { $_.Method -ne 'GET' }).Count | Should -Be 0

        $expectedFolder = Get-ExpectedRunFolder
        $sync.LogFile | Should -Be $result.LogFile
        ([System.IO.Path]::GetDirectoryName($result.LogFile)) | Should -Be $expectedFolder
        ([System.IO.Path]::GetFileName($result.LogFile)) | Should -Match '^jane\.intern_onboarding_\d+_\d{4}\.log$'
        $result.ArtifactBasePath | Should -Be (Join-Path $expectedFolder ([System.IO.Path]::GetFileNameWithoutExtension($result.LogFile)))
        $result.SummaryPath | Should -Be ($result.ArtifactBasePath + '.json')
        (Test-Path -LiteralPath $result.LogFile) | Should -BeTrue
        (Test-Path -LiteralPath $result.SummaryPath) | Should -BeTrue

        $logRaw = Get-Content -LiteralPath $result.LogFile -Raw
        $logRaw | Should -Match 'Microsoft 365 User Onboarding Tool v1\.6\.0'
        $logRaw | Should -Match 'Starting permission restore for jane\.intern@contoso\.com'
        $logRaw | Should -Match 'DRYRUN'
        $logRaw | Should -Match 'Assign license Microsoft 365 E3 \(SPE_E3\)'
        $logRaw | Should -Match 'Restore dry run complete for jane\.intern@contoso\.com: 4 action\(s\) previewed, no changes made\.'

        $summary = Get-Content -LiteralPath $result.SummaryPath -Raw | ConvertFrom-Json
        $summary.ToolVersion | Should -Be '1.6.0'
        $summary.Outcome | Should -Be 'DryRun'
        $summary.Mode | Should -Be 'DryRun'
        $summary.Request.Action | Should -Be 'RestorePermissions'
        $summary.Request.TargetUserPrincipalName | Should -Be 'jane.intern@contoso.com'
        $summary.TargetUser.UserPrincipalName | Should -Be 'jane.intern@contoso.com'
        $summary.ArtifactBasePath | Should -Be $result.ArtifactBasePath
        $summary.LogFile | Should -Be $result.LogFile
        @($summary.Steps).Count | Should -Be 4
        $summary.TemporaryAccessPassIssued | Should -BeFalse
        $summary.Request.PSObject.Properties.Name | Should -Not -Contain 'Confirmation'
        $summary.Request.PSObject.Properties.Name | Should -Not -Contain 'SnapshotJson'
    }

    It 'restores account enabled, licenses with disabled plans, groups and manager in live mode' {
        $sync = New-RestoreTestSync -Config (Get-OnboardSampleConfig)
        $json = New-OnboardTestSnapshotJson -Upn 'jane.intern@contoso.com' -MailNickname 'jane.intern' -AccountEnabled $true -Licenses @(
            [ordered]@{ skuId = 'sku-m365-e3'; skuPartNumber = 'SPE_E3'; disabledPlans = @('SWAY') }
        ) -Groups @(
            [ordered]@{ id = 'group-safe-1'; displayName = 'All Staff' }
        ) -Manager ([ordered]@{ id = 'manager-1'; displayName = 'Morgan Manager'; userPrincipalName = 'mmanager@contoso.com' })

        $result = Invoke-OnboardUserRestore -Sync $sync -Request (New-RestoreTestRequest -SnapshotJson $json -DryRun $false -Confirmation 'jane.intern@contoso.com')

        $result.Outcome | Should -Be 'Restored'
        $result.Mode | Should -Be 'Live'
        $result.DryRun | Should -BeFalse
        @($result.Errors).Count | Should -Be 0
        @($result.Warnings).Count | Should -Be 0
        @($result.Steps).Count | Should -Be 4
        (@($result.Steps | ForEach-Object { $_.Status }) -join ', ') | Should -Be 'Success, Success, Success, Success'
        (@($result.Steps | ForEach-Object { $_.Key }) -join ', ') | Should -Be 'account:enable, license:sku-m365-e3, group:group-safe-1, manager'

        $patchCall = @($script:GraphCalls | Where-Object { $_.Method -eq 'PATCH' -and $_.Uri -eq '/users/target-user-id' })
        $patchCall.Count | Should -Be 1
        ($patchCall[0].Body | ConvertFrom-Json).accountEnabled | Should -BeTrue

        $assign = @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' -and $_.Uri -eq '/users/target-user-id/assignLicense' })
        $assign.Count | Should -Be 1
        $assignBody = $assign[0].Body | ConvertFrom-Json
        @($assignBody.addLicenses).Count | Should -Be 1
        $assignBody.addLicenses[0].skuId | Should -Be 'sku-m365-e3'
        (@($assignBody.addLicenses[0].disabledPlans) -join ',') | Should -Be 'SWAY'
        @($assignBody.removeLicenses).Count | Should -Be 0

        $groupPost = @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' -and $_.Uri -eq '/groups/group-safe-1/members/$ref' })
        $groupPost.Count | Should -Be 1
        $groupPost[0].Body | Should -Match ([regex]::Escape('https://graph.microsoft.com/v1.0/directoryObjects/target-user-id'))

        $managerPut = @($script:GraphCalls | Where-Object { $_.Method -eq 'PUT' -and $_.Uri -eq '/users/target-user-id/manager/$ref' })
        $managerPut.Count | Should -Be 1
        ($managerPut[0].Body | ConvertFrom-Json).'@odata.id' | Should -Be 'https://graph.microsoft.com/v1.0/users/manager-1'
        @($script:GraphCalls | Where-Object { $_.Method -eq 'DELETE' }).Count | Should -Be 0

        $logRaw = Get-Content -LiteralPath $result.LogFile -Raw
        $logRaw | Should -Match 'Permission restore completed for jane\.intern@contoso\.com: 4 change\(s\) applied\.'
        $summary = Get-Content -LiteralPath $result.SummaryPath -Raw | ConvertFrom-Json
        $summary.Outcome | Should -Be 'Restored'
        $summary.Mode | Should -Be 'Live'
        $summary.TargetUser.Id | Should -Be 'target-user-id'
        $summary.Request.TargetDisplayName | Should -Be 'Jane Intern'
        @($summary.Steps).Count | Should -Be 4
    }

    It 'names each run artifact with the target username scheme' {
        $cases = @(
            @{ Upn = 'jdoe@contoso.com'; Pattern = '^jdoe_onboarding_\d+_\d{4}\.log$' },
            @{ Upn = 'john.doe@contoso.com'; Pattern = '^john\.doe_onboarding_\d+_\d{4}\.log$' },
            @{ Upn = 'doej@contoso.com'; Pattern = '^doej_onboarding_\d+_\d{4}\.log$' }
        )
        foreach ($case in $cases) {
            $script:GraphCalls.Clear()
            $script:TargetUser = [pscustomobject]@{ id = 'target-user-id'; displayName = 'Scheme User'; userPrincipalName = [string]$case.Upn; mailNickname = 'scheme'; accountEnabled = $true }
            $sync = New-RestoreTestSync -Config (Get-OnboardSampleConfig)
            $json = New-OnboardTestSnapshotJson -Upn ([string]$case.Upn) -MailNickname 'scheme' -AccountEnabled $true -Licenses @() -Groups @() -Manager ([ordered]@{ id = 'manager-1'; displayName = 'Morgan Manager' })

            $result = Invoke-OnboardUserRestore -Sync $sync -Request (New-RestoreTestRequest -Upn ([string]$case.Upn) -SnapshotJson $json -DryRun $true)

            $result.Outcome | Should -Be 'DryRun'
            $expectedFolder = Get-ExpectedRunFolder
            ([System.IO.Path]::GetDirectoryName($result.LogFile)) | Should -Be $expectedFolder
            ([System.IO.Path]::GetFileName($result.LogFile)) | Should -Match ([string]$case.Pattern)
            ([System.IO.Path]::GetDirectoryName($result.SummaryPath)) | Should -Be $expectedFolder
            ([System.IO.Path]::GetFileName($result.SummaryPath)) | Should -Match (([string]$case.Pattern) -replace 'log\$', 'json$')
        }
    }

    It 'restores access live from an onboarding creation JSON and records its source in the summary' {
        $sync = New-RestoreTestSync -Config (Get-OnboardSampleConfig)
        $json = New-OnboardTestRunSummaryJson -Upn 'jane.intern@contoso.com' -MailNickname 'jane.intern' -AccountEnabled $true -RunId '20261230_010857-43cba0a1' -Outcome 'Created' -Licenses @(
            [ordered]@{ Key = 'm365-e3'; DisplayName = 'Microsoft 365 E3'; SkuPartNumber = 'SPE_E3'; SkuId = 'sku-m365-e3'; DisabledPlans = @('SWAY') }
        ) -Groups @(
            [ordered]@{ Key = 'all-staff'; Id = 'group-safe-1'; DisplayName = 'All Staff' }
        ) -Manager ([ordered]@{ Id = 'manager-1'; DisplayName = 'Morgan Manager'; UserPrincipalName = 'mmanager@contoso.com' })

        $result = Invoke-OnboardUserRestore -Sync $sync -Request (New-RestoreTestRequest -SnapshotJson $json -DryRun $false -Confirmation 'jane.intern@contoso.com')

        $result.Outcome | Should -Be 'Restored'
        $result.Mode | Should -Be 'Live'
        @($result.Errors).Count | Should -Be 0
        @($result.Warnings).Count | Should -Be 0
        (@($result.Steps | ForEach-Object { $_.Key }) -join ', ') | Should -Be 'account:enable, license:sku-m365-e3, group:group-safe-1, manager'
        (@($result.Steps | ForEach-Object { $_.Status }) -join ', ') | Should -Be 'Success, Success, Success, Success'

        @($script:GraphCalls | Where-Object { $_.Method -eq 'PATCH' -and $_.Uri -eq '/users/target-user-id' }).Count | Should -Be 1
        $assign = @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' -and $_.Uri -eq '/users/target-user-id/assignLicense' })
        $assign.Count | Should -Be 1
        $assignBody = $assign[0].Body | ConvertFrom-Json
        $assignBody.addLicenses[0].skuId | Should -Be 'sku-m365-e3'
        (@($assignBody.addLicenses[0].disabledPlans) -join ',') | Should -Be 'SWAY'
        @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' -and $_.Uri -eq '/groups/group-safe-1/members/$ref' }).Count | Should -Be 1
        @($script:GraphCalls | Where-Object { $_.Method -eq 'PUT' -and $_.Uri -eq '/users/target-user-id/manager/$ref' }).Count | Should -Be 1

        $summary = Get-Content -LiteralPath $result.SummaryPath -Raw | ConvertFrom-Json
        $summary.Request.Action | Should -Be 'RestorePermissions'
        $summary.Request.SnapshotSource | Should -Be 'OnboardingRun'
        $summary.Request.SnapshotOutcome | Should -Be 'Created'
        $summary.Request.SnapshotRunId | Should -Be '20261230_010857-43cba0a1'
        $summary.Request.SnapshotToolVersion | Should -Be '1.4.0'
        $summary.Request.SnapshotUserPrincipalName | Should -Be 'jane.intern@contoso.com'
        $exportedRaw = $summary.Request.SnapshotExportedAt
        $exportedText = if ($exportedRaw -is [datetime]) { $exportedRaw.ToString('o', [System.Globalization.CultureInfo]::InvariantCulture) } else { [string]$exportedRaw }
        $exportedText | Should -Match '^2026-12-30T01:08:59'
    }

    It 'skips a group from a creation JSON when the live group is dynamic' {
        $script:LiveGroups['group-safe-1'] = [pscustomobject]@{ id = 'group-safe-1'; displayName = 'Dynamic Sales'; groupTypes = @('DynamicMembership'); membershipRule = 'user.department -eq "Sales"'; onPremisesSyncEnabled = $null; isAssignableToRole = $false }
        $sync = New-RestoreTestSync -Config (Get-OnboardSampleConfig)
        $json = New-OnboardTestRunSummaryJson -Upn 'jane.intern@contoso.com' -MailNickname 'jane.intern' -AccountEnabled $true -Licenses @() -Groups @(
            [ordered]@{ Key = 'all-staff'; Id = 'group-safe-1'; DisplayName = 'All Staff' }
        ) -Manager ([ordered]@{ Id = 'manager-1'; DisplayName = 'Morgan Manager'; UserPrincipalName = 'mmanager@contoso.com' })

        $result = Invoke-OnboardUserRestore -Sync $sync -Request (New-RestoreTestRequest -SnapshotJson $json -DryRun $false -Confirmation 'jane.intern@contoso.com')

        $result.Outcome | Should -Be 'RestoredWithWarnings'
        ($result.Warnings -join ' ') | Should -Match 'has dynamic membership'
        @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' -and $_.Uri -like '/groups/*/members/*' }).Count | Should -Be 0
    }

    It 'rejects a dry-run creation JSON as a restore source without any Graph call' {
        $sync = New-RestoreTestSync -Config (Get-OnboardSampleConfig)
        $json = New-OnboardTestRunSummaryJson -Upn 'jane.intern@contoso.com' -Outcome 'DryRun'

        $result = Invoke-OnboardUserRestore -Sync $sync -Request (New-RestoreTestRequest -SnapshotJson $json -DryRun $true)

        $result.Outcome | Should -Be 'Failed'
        ($result.Errors -join ' ') | Should -Match 'Outcome "DryRun"'
        @($script:GraphCalls).Count | Should -Be 0
        (Test-Path -LiteralPath $result.SummaryPath) | Should -BeTrue
    }

    It 'updates disabled plans in place and restores with no warnings' {
        $script:TargetUser.accountEnabled = $true
        $script:CurrentManager = [pscustomobject]@{ id = 'manager-1' }
        $script:CurrentLicenses = @([pscustomobject]@{ skuId = 'sku-m365-e3'; skuPartNumber = 'SPE_E3'; disabledPlans = @() })
        $sync = New-RestoreTestSync -Config (Get-OnboardSampleConfig)
        $json = New-OnboardTestSnapshotJson -Upn 'jane.intern@contoso.com' -MailNickname 'jane.intern' -AccountEnabled $true -Licenses @(
            [ordered]@{ skuId = 'sku-m365-e3'; skuPartNumber = 'SPE_E3'; disabledPlans = @('SWAY', 'INTUNE_SMBIZ') }
        ) -Groups @() -Manager ([ordered]@{ id = 'manager-1' })

        $result = Invoke-OnboardUserRestore -Sync $sync -Request (New-RestoreTestRequest -SnapshotJson $json -DryRun $false -Confirmation 'jane.intern@contoso.com')

        $result.Outcome | Should -Be 'Restored'
        @($result.Errors).Count | Should -Be 0
        @($result.Warnings).Count | Should -Be 0
        @($result.Steps).Count | Should -Be 1
        $result.Steps[0].Key | Should -Be 'license:sku-m365-e3'
        $result.Steps[0].Status | Should -Be 'Success'
        $assign = @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' -and $_.Uri -eq '/users/target-user-id/assignLicense' })
        $assign.Count | Should -Be 1
        $body = $assign[0].Body | ConvertFrom-Json
        $body.addLicenses[0].skuId | Should -Be 'sku-m365-e3'
        (@($body.addLicenses[0].disabledPlans) -join ', ') | Should -Be 'SWAY, INTUNE_SMBIZ'
        @($script:GraphCalls | Where-Object { $_.Method -eq 'PATCH' }).Count | Should -Be 0
        @($script:GraphCalls | Where-Object { $_.Method -eq 'PUT' }).Count | Should -Be 0
    }

    It 'skips licenses and groups that cannot be restored and reports RestoredWithWarnings' {
        $sync = New-RestoreTestSync -Config (Get-OnboardSampleConfig)
        foreach ($sku in @($sync.Tenant.Skus)) {
            if ([string]$sku.SkuPartNumber -eq 'SPE_E3') { $sku.Consumed = $sku.EnabledSeats }
            if ([string]$sku.SkuPartNumber -eq 'SPE_E5') { $sku.CapabilityStatus = 'Suspended' }
        }
        $script:TargetUser.accountEnabled = $true
        $script:CurrentManager = [pscustomobject]@{ id = 'manager-1'; displayName = 'Morgan Manager' }
        $script:LiveGroups['group-dynamic-1'] = [pscustomobject]@{ id = 'group-dynamic-1'; displayName = 'Dynamic Live'; groupTypes = @('DynamicMembership'); membershipRule = 'user.department -eq "Sales"'; onPremisesSyncEnabled = $null; isAssignableToRole = $false }
        $script:LiveGroups['group-synced-1'] = [pscustomobject]@{ id = 'group-synced-1'; displayName = 'Synced Live'; groupTypes = @(); membershipRule = $null; onPremisesSyncEnabled = $true; isAssignableToRole = $false }
        $script:LiveGroups['group-role-1'] = [pscustomobject]@{ id = 'group-role-1'; displayName = 'Role Live'; groupTypes = @(); membershipRule = $null; onPremisesSyncEnabled = $null; isAssignableToRole = $true }
        $script:LiveGroups['group-dynamic-snap'] = [pscustomobject]@{ id = 'group-dynamic-snap'; displayName = 'Dynamic Snapshot'; groupTypes = @('Unified'); membershipRule = $null; onPremisesSyncEnabled = $null; isAssignableToRole = $false }

        $json = New-OnboardTestSnapshotJson -Upn 'jane.intern@contoso.com' -MailNickname 'jane.intern' -AccountEnabled $true -Licenses @(
            [ordered]@{ skuId = 'sku-m365-e3'; skuPartNumber = 'SPE_E3'; disabledPlans = @() },
            [ordered]@{ skuId = 'sku-m365-e5'; skuPartNumber = 'SPE_E5'; disabledPlans = @() },
            [ordered]@{ skuId = 'sku-missing'; skuPartNumber = 'SPE_MISSING'; disabledPlans = @() },
            [ordered]@{ skuId = 'sku-power-bi-pro'; skuPartNumber = 'POWER_BI_PRO'; disabledPlans = @() }
        ) -Groups @(
            [ordered]@{ id = 'group-safe-1'; displayName = 'All Staff' },
            [ordered]@{ id = 'group-dynamic-1'; displayName = 'Dynamic Live' },
            [ordered]@{ id = 'group-synced-1'; displayName = 'Synced Live' },
            [ordered]@{ id = 'group-role-1'; displayName = 'Role Live' },
            [ordered]@{ id = 'group-dynamic-snap'; displayName = 'Dynamic Snapshot'; isDynamic = $true }
        ) -Manager ([ordered]@{ id = 'manager-1'; displayName = 'Morgan Manager' })

        $result = Invoke-OnboardUserRestore -Sync $sync -Request (New-RestoreTestRequest -SnapshotJson $json -DryRun $false -Confirmation 'jane.intern@contoso.com')

        $result.Outcome | Should -Be 'RestoredWithWarnings'
        @($result.Errors).Count | Should -Be 0
        @($result.Steps).Count | Should -Be 2
        (@($result.Steps | ForEach-Object { $_.Status }) -join ', ') | Should -Be 'Success, Success'
        (@($result.Steps | ForEach-Object { $_.Key }) -join ', ') | Should -Be 'license:sku-power-bi-pro, group:group-safe-1'
        @($result.Warnings).Count | Should -Be 7
        @($result.Warnings | Where-Object { $_ -match 'dynamic membership' }).Count | Should -Be 2
        $w = $result.Warnings -join ' '
        $w | Should -Match 'No available seats for license SPE_E3 \(Microsoft 365 E3\)'
        $w | Should -Match 'License SPE_E5 \(Microsoft 365 E5\) is not assignable in this tenant'
        $w | Should -Match 'License SPE_MISSING was not found in the tenant license catalog'
        $w | Should -Match 'Group "Dynamic Snapshot" \(group-dynamic-snap\) has dynamic membership'
        $w | Should -Match 'Group "Dynamic Live" \(group-dynamic-1\) has dynamic membership'
        $w | Should -Match 'Group "Synced Live" \(group-synced-1\) is synchronized from on-premises Active Directory'
        $w | Should -Match 'Group "Role Live" \(group-role-1\) is role-assignable \(privileged\)'

        @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' -and $_.Uri -like '*/assignLicense' }).Count | Should -Be 1
        @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' -and $_.Uri -like '/groups/*/members/$ref' }).Count | Should -Be 1
        @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' -and $_.Uri -eq '/groups/group-safe-1/members/$ref' }).Count | Should -Be 1
        @($script:GraphCalls | Where-Object { $_.Method -eq 'PATCH' }).Count | Should -Be 0
        @($script:GraphCalls | Where-Object { $_.Method -eq 'PUT' }).Count | Should -Be 0
        $assign = @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' -and $_.Uri -like '*/assignLicense' })[0]
        ($assign.Body | ConvertFrom-Json).addLicenses[0].skuId | Should -Be 'sku-power-bi-pro'
    }

    It 'blocks a live restore without the exact typed confirmation and writes no changes' {
        $sync = New-RestoreTestSync -Config (Get-OnboardSampleConfig)
        $json = New-OnboardTestSnapshotJson -Upn 'jane.intern@contoso.com' -MailNickname 'jane.intern' -AccountEnabled $true -Licenses @(
            [ordered]@{ skuId = 'sku-m365-e3'; skuPartNumber = 'SPE_E3'; disabledPlans = @() }
        ) -Groups @() -Manager ([ordered]@{ id = 'manager-1' })
        foreach ($typed in @('wrong@contoso.com', 'JANE.INTERN@CONTOSO.COM', '')) {
            $script:GraphCalls.Clear()
            $result = Invoke-OnboardUserRestore -Sync $sync -Request (New-RestoreTestRequest -SnapshotJson $json -DryRun $false -Confirmation $typed)
            $result.Outcome | Should -Be 'Failed'
            ($result.Errors -join ' ') | Should -Match 'requires the target UPN to be typed exactly'
            @($script:GraphCalls).Count | Should -Be 0
        }
    }

    It 'reports Failed for a malformed snapshot without any Graph call' {
        $sync = New-RestoreTestSync -Config (Get-OnboardSampleConfig)
        $result = Invoke-OnboardUserRestore -Sync $sync -Request (New-RestoreTestRequest -SnapshotJson '{"User": ' -DryRun $true)
        $result.Outcome | Should -Be 'Failed'
        ($result.Errors -join ' ') | Should -Match 'not valid JSON'
        @($script:GraphCalls).Count | Should -Be 0
        (Test-Path -LiteralPath $result.LogFile) | Should -BeTrue
        (Test-Path -LiteralPath $result.SummaryPath) | Should -BeTrue
        (Get-Content -LiteralPath $result.LogFile -Raw) | Should -Match 'Permission restore failed for jane\.intern@contoso\.com'
    }

    It 'reports Failed when the target user is not found in the tenant' {
        $script:TargetUser = $null
        $sync = New-RestoreTestSync -Config (Get-OnboardSampleConfig)
        $json = New-OnboardTestSnapshotJson -Upn 'ghost@contoso.com' -MailNickname 'ghost' -Licenses @() -Groups @() -NoManager
        $result = Invoke-OnboardUserRestore -Sync $sync -Request (New-RestoreTestRequest -Upn 'ghost@contoso.com' -SnapshotJson $json -DryRun $true)
        $result.Outcome | Should -Be 'Failed'
        ($result.Errors -join ' ') | Should -Match 'was not found in the tenant'
        $result.TargetUser | Should -BeNullOrEmpty
        @($script:GraphCalls | Where-Object { $_.Method -ne 'GET' }).Count | Should -Be 0
        (Test-Path -LiteralPath $result.SummaryPath) | Should -BeTrue
    }

    It 'continues after an item fails and reports RestoredWithWarnings when other items succeed' {
        $sync = New-RestoreTestSync -Config (Get-OnboardSampleConfig)
        $script:FailCalls = @(@{ Method = 'POST'; Uri = '*/assignLicense'; Message = 'Simulated license assignment failure' })
        $json = New-OnboardTestSnapshotJson -Upn 'jane.intern@contoso.com' -MailNickname 'jane.intern' -AccountEnabled $true -Licenses @(
            [ordered]@{ skuId = 'sku-m365-e3'; skuPartNumber = 'SPE_E3'; disabledPlans = @() }
        ) -Groups @(
            [ordered]@{ id = 'group-safe-1'; displayName = 'All Staff' }
        ) -Manager ([ordered]@{ id = 'manager-1'; displayName = 'Morgan Manager' })

        $result = Invoke-OnboardUserRestore -Sync $sync -Request (New-RestoreTestRequest -SnapshotJson $json -DryRun $false -Confirmation 'jane.intern@contoso.com')

        $result.Outcome | Should -Be 'RestoredWithWarnings'
        @($result.Steps).Count | Should -Be 4
        (@($result.Steps | ForEach-Object { $_.Key + '=' + $_.Status }) -join ', ') | Should -Be 'account:enable=Success, license:sku-m365-e3=Failed, group:group-safe-1=Success, manager=Success'
        @($result.Errors).Count | Should -Be 1
        ($result.Errors -join ' ') | Should -Match 'Simulated license assignment failure'
        @($script:GraphCalls | Where-Object { $_.Method -eq 'PATCH' }).Count | Should -Be 1
        @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' -and $_.Uri -eq '/groups/group-safe-1/members/$ref' }).Count | Should -Be 1
        @($script:GraphCalls | Where-Object { $_.Method -eq 'PUT' -and $_.Uri -eq '/users/target-user-id/manager/$ref' }).Count | Should -Be 1
        (Get-Content -LiteralPath $result.LogFile -Raw) | Should -Match 'Permission restore finished for jane\.intern@contoso\.com with warnings'
        $summary = Get-Content -LiteralPath $result.SummaryPath -Raw | ConvertFrom-Json
        $summary.Outcome | Should -Be 'RestoredWithWarnings'
        @($summary.Errors).Count | Should -Be 1
    }

    It 'reports Failed when every live action fails' {
        $script:TargetUser.accountEnabled = $true
        $script:CurrentManager = [pscustomobject]@{ id = 'manager-1' }
        $sync = New-RestoreTestSync -Config (Get-OnboardSampleConfig)
        $script:FailCalls = @(@{ Method = 'POST'; Uri = '*/assignLicense'; Message = 'Simulated license assignment failure' })
        $json = New-OnboardTestSnapshotJson -Upn 'jane.intern@contoso.com' -MailNickname 'jane.intern' -AccountEnabled $true -Licenses @(
            [ordered]@{ skuId = 'sku-m365-e3'; skuPartNumber = 'SPE_E3'; disabledPlans = @() }
        ) -Groups @() -Manager ([ordered]@{ id = 'manager-1' })
        $result = Invoke-OnboardUserRestore -Sync $sync -Request (New-RestoreTestRequest -SnapshotJson $json -DryRun $false -Confirmation 'jane.intern@contoso.com')
        $result.Outcome | Should -Be 'Failed'
        @($result.Steps).Count | Should -Be 1
        $result.Steps[0].Status | Should -Be 'Failed'
        @($result.Errors).Count | Should -Be 1
        $summary = Get-Content -LiteralPath $result.SummaryPath -Raw | ConvertFrom-Json
        $summary.Outcome | Should -Be 'Failed'
    }

    It 'warns and continues when the current group memberships cannot be read' {
        $script:MemberOfThrows = $true
        $script:TargetUser.accountEnabled = $true
        $script:CurrentManager = [pscustomobject]@{ id = 'manager-1' }
        $sync = New-RestoreTestSync -Config (Get-OnboardSampleConfig)
        $json = New-OnboardTestSnapshotJson -Upn 'jane.intern@contoso.com' -MailNickname 'jane.intern' -AccountEnabled $true -Licenses @() -Groups @(
            [ordered]@{ id = 'group-safe-1'; displayName = 'All Staff' }
        ) -Manager ([ordered]@{ id = 'manager-1' })
        $result = Invoke-OnboardUserRestore -Sync $sync -Request (New-RestoreTestRequest -SnapshotJson $json -DryRun $false -Confirmation 'jane.intern@contoso.com')
        $result.Outcome | Should -Be 'RestoredWithWarnings'
        @($result.Steps).Count | Should -Be 1
        $result.Steps[0].Status | Should -Be 'Success'
        ($result.Warnings -join ' ') | Should -Match 'current group memberships of jane\.intern@contoso\.com could not be read'
        @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' -and $_.Uri -eq '/groups/group-safe-1/members/$ref' }).Count | Should -Be 1
    }

    It 'blocks the readonly permission profile before any Graph call' {
        $cfg = Get-OnboardTestConfig { param($c) $c.options.permissionProfile = 'readonly' }
        $cfg.Ok | Should -BeTrue
        $sync = New-RestoreTestSync -Config $cfg.Config
        $json = New-OnboardTestSnapshotJson -Upn 'jane.intern@contoso.com' -MailNickname 'jane.intern' -Licenses @() -Groups @() -NoManager
        $result = Invoke-OnboardUserRestore -Sync $sync -Request (New-RestoreTestRequest -SnapshotJson $json -DryRun $false -Confirmation 'jane.intern@contoso.com')
        $result.Outcome | Should -Be 'Failed'
        ($result.Errors -join ' ') | Should -Match 'read-only'
        @($script:GraphCalls).Count | Should -Be 0
    }

    It 'blocks when a required Graph scope was not granted' {
        $sync = New-RestoreTestSync -Config (Get-OnboardSampleConfig)
        $sync.GraphScopes = @($sync.GraphScopes | Where-Object { $_ -ne 'GroupMember.ReadWrite.All' })
        $json = New-OnboardTestSnapshotJson -Upn 'jane.intern@contoso.com' -MailNickname 'jane.intern' -Licenses @() -Groups @(
            [ordered]@{ id = 'group-safe-1'; displayName = 'All Staff' }
        ) -NoManager
        $result = Invoke-OnboardUserRestore -Sync $sync -Request (New-RestoreTestRequest -SnapshotJson $json -DryRun $true)
        $result.Outcome | Should -Be 'Failed'
        ($result.Errors -join ' ') | Should -Match 'missing required scope'
        ($result.Errors -join ' ') | Should -Match 'GroupMember\.ReadWrite\.All'
        @($script:GraphCalls).Count | Should -Be 0
    }

    It 'requires GroupMember.ReadWrite.All when the snapshot has groups even if the configuration lists none' {
        $noGroups = Get-NoGroupsTestConfig

        $syncWithGroup = New-RestoreTestSync -Config $noGroups
        $jsonWithGroup = New-OnboardTestSnapshotJson -Upn 'jane.intern@contoso.com' -MailNickname 'jane.intern' -Licenses @() -Groups @(
            [ordered]@{ id = 'group-safe-1'; displayName = 'All Staff' }
        ) -NoManager
        $r1 = Invoke-OnboardUserRestore -Sync $syncWithGroup -Request (New-RestoreTestRequest -SnapshotJson $jsonWithGroup -DryRun $true)
        $r1.Outcome | Should -Be 'Failed'
        ($r1.Errors -join ' ') | Should -Match 'missing required scope'
        ($r1.Errors -join ' ') | Should -Match 'GroupMember\.ReadWrite\.All'
        @($script:GraphCalls).Count | Should -Be 0

        $script:GraphCalls.Clear()
        $syncNoGroups = New-RestoreTestSync -Config $noGroups
        $jsonNoGroups = New-OnboardTestSnapshotJson -Upn 'jane.intern@contoso.com' -MailNickname 'jane.intern' -Licenses @() -Groups @() -NoManager
        $r2 = Invoke-OnboardUserRestore -Sync $syncNoGroups -Request (New-RestoreTestRequest -SnapshotJson $jsonNoGroups -DryRun $true)
        $r2.Outcome | Should -Be 'DryRun'
        ($r2.Errors -join ' ') | Should -Not -Match 'GroupMember\.ReadWrite\.All'
        @($script:GraphCalls | Where-Object { $_.Method -ne 'GET' }).Count | Should -Be 0
    }

    It 'blocks when Graph is not connected or tenant inventory is not loaded' {
        $json = New-OnboardTestSnapshotJson -Upn 'jane.intern@contoso.com' -MailNickname 'jane.intern' -Licenses @() -Groups @() -NoManager
        $offline = New-RestoreTestSync -Config (Get-OnboardSampleConfig) -Disconnected
        $r1 = Invoke-OnboardUserRestore -Sync $offline -Request (New-RestoreTestRequest -SnapshotJson $json -DryRun $true)
        $r1.Outcome | Should -Be 'Failed'
        ($r1.Errors -join ' ') | Should -Match 'Microsoft Graph is not connected'
        @($script:GraphCalls).Count | Should -Be 0

        $notLoaded = New-RestoreTestSync -Config (Get-OnboardSampleConfig)
        $notLoaded.Tenant.Loaded = $false
        $r2 = Invoke-OnboardUserRestore -Sync $notLoaded -Request (New-RestoreTestRequest -SnapshotJson $json -DryRun $true)
        $r2.Outcome | Should -Be 'Failed'
        ($r2.Errors -join ' ') | Should -Match 'Tenant inventory is not loaded'
        @($script:GraphCalls).Count | Should -Be 0
    }

    It 'accepts a live restore without a typed confirmation when safety.requireTypedConfirmation is false' {
        $cfg = Get-OnboardTestConfig { param($c) $c.safety.requireTypedConfirmation = $false }
        $cfg.Ok | Should -BeTrue
        $sync = New-RestoreTestSync -Config $cfg.Config
        $json = New-OnboardTestSnapshotJson -Upn 'jane.intern@contoso.com' -MailNickname 'jane.intern' -AccountEnabled $true -Licenses @(
            [ordered]@{ skuId = 'sku-m365-e3'; skuPartNumber = 'SPE_E3'; disabledPlans = @() }
        ) -Groups @() -Manager ([ordered]@{ id = 'manager-1'; displayName = 'Morgan Manager' })
        $result = Invoke-OnboardUserRestore -Sync $sync -Request (New-RestoreTestRequest -SnapshotJson $json -DryRun $false -Confirmation '')
        $result.Outcome | Should -Be 'Restored'
        @($script:GraphCalls | Where-Object { $_.Method -eq 'PATCH' -and $_.Uri -eq '/users/target-user-id' }).Count | Should -Be 1
        @($script:GraphCalls | Where-Object { $_.Method -eq 'POST' -and $_.Uri -eq '/users/target-user-id/assignLicense' }).Count | Should -Be 1
        @($script:GraphCalls | Where-Object { $_.Method -eq 'PUT' -and $_.Uri -eq '/users/target-user-id/manager/$ref' }).Count | Should -Be 1
    }
}

Describe 'Restore text helpers' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
    }

    It 'renders a readable snapshot preview with flags, counts and manager' {
        $doc = New-OnboardTestSnapshotDoc -Licenses @(
            [ordered]@{ skuId = 'sku-m365-e3'; skuPartNumber = 'SPE_E3'; disabledPlans = @('SWAY', 'INTUNE_SMBIZ') },
            [ordered]@{ skuId = 'sku-power-bi-pro'; skuPartNumber = 'POWER_BI_PRO'; disabledPlans = @() }
        ) -Groups @(
            [ordered]@{ id = 'group-dynamic'; displayName = 'Dynamic Sales'; isDynamic = $true },
            [ordered]@{ id = 'group-synced'; displayName = 'Synced Team'; isSynced = $true },
            [ordered]@{ id = 'group-role'; displayName = 'Privileged Team'; isRoleAssignable = $true },
            [ordered]@{ id = 'group-safe'; displayName = 'All Staff' }
        )
        $snap = ConvertTo-OnboardTestSnapshot -Doc $doc
        $text = Get-OnboardRestoreSnapshotText -Snapshot $snap
        $text | Should -Match 'Snapshot tool\s+: M365-Onboarding-GUI v1\.3\.0'
        $text | Should -Match 'Exported at\s+: 2026-12-20T10:00:00\.0000000\+00:00'
        $text | Should -Match 'User\s+: John Doe <jdoe@contoso\.com>'
        $text | Should -Match 'Mail nickname\s+: jdoe'
        $text | Should -Match 'Account enabled\s+: Yes'
        $text | Should -Match 'Direct licenses to restore \(2\):'
        $text | Should -Match 'SPE_E3 \(sku-m365-e3\) \| disabled plans: SWAY, INTUNE_SMBIZ'
        $text | Should -Match 'POWER_BI_PRO \(sku-power-bi-pro\)'
        $text | Should -Match 'Direct groups to restore \(4\):'
        $text | Should -Match 'Dynamic Sales \(group-dynamic\) \[dynamic membership'
        $text | Should -Match 'Synced Team \(group-synced\) \[synced from on-premises AD'
        $text | Should -Match 'Privileged Team \(group-role\) \[role-assignable/privileged'
        $text | Should -Match 'All Staff \(group-safe\)'
        $text | Should -Match 'Manager to restore : Morgan Manager <mmanager@contoso\.com> \(manager-1\)'
    }

    It 'renders a disabled snapshot account, empty lists and a missing manager' {
        $snap = ConvertTo-OnboardTestSnapshot -Doc (New-OnboardTestSnapshotDoc -AccountEnabled $false -Licenses @() -Groups @() -NoManager)
        $text = Get-OnboardRestoreSnapshotText -Snapshot $snap
        $text | Should -Match 'Account enabled\s+: No \(snapshot shows a disabled account'
        $text | Should -Match 'Direct licenses to restore \(0\):'
        $text | Should -Match 'Direct groups to restore \(0\):'
        $text | Should -Match '\(none\)'
        $text | Should -Match 'Manager to restore : \(none in snapshot'
        Get-OnboardRestoreSnapshotText -Snapshot $null | Should -Be 'No permissions snapshot is loaded.'
    }

    It 'renders a restore summary with the outcome headline, steps, warnings, errors and artifact paths' {
        $result = [pscustomobject]@{
            Outcome     = 'RestoredWithWarnings'
            Mode        = 'Live'
            DryRun      = $false
            TargetUser  = [pscustomobject]@{ DisplayName = 'Jane Intern'; UserPrincipalName = 'jane.intern@contoso.com' }
            Request     = [pscustomobject]@{ TargetUserPrincipalName = 'jane.intern@contoso.com'; SnapshotExportedAt = '2026-12-20T10:00:00.0000000+00:00'; SnapshotTool = 'M365-Onboarding-GUI'; SnapshotToolVersion = '1.3.0'; SnapshotUserPrincipalName = 'jane.intern@contoso.com' }
            Steps       = @(
                [pscustomobject]@{ Status = 'Success'; Title = 'Re-enable the user account'; Message = 'Account re-enabled (accountEnabled=true).' },
                [pscustomobject]@{ Status = 'Failed'; Title = 'Assign license Microsoft 365 E3 (SPE_E3)'; Message = 'Insufficient licenses.' }
            )
            Warnings    = @('Group "Dynamic Sales" (group-dynamic) has dynamic membership and cannot be assigned manually; it was skipped.')
            Errors      = @('Assign license Microsoft 365 E3 (SPE_E3) failed: Simulated license assignment failure')
            LogFile     = 'C:\logs\2026\December\jane.intern_onboarding_29122026_0125.log'
            SummaryPath = 'C:\logs\2026\December\jane.intern_onboarding_29122026_0125.json'
        }
        $text = Get-OnboardRestoreSummaryText -Result $result
        $text | Should -Match 'PERMISSION RESTORE COMPLETE WITH WARNINGS'
        $text | Should -Match 'Target user : Jane Intern <jane\.intern@contoso\.com>'
        $text | Should -Match 'Mode\s+: Live \(live\)'
        $text | Should -Match 'Outcome\s+: RestoredWithWarnings'
        $text | Should -Match 'Snapshot\s+: exported 2026-12-20T10:00:00\.0000000\+00:00 by M365-Onboarding-GUI v1\.3\.0'
        $text | Should -Match 'Snapshot UPN: jane\.intern@contoso\.com'
        $text | Should -Match '\[Success\] Re-enable the user account - Account re-enabled'
        $text | Should -Match '\[Failed\] Assign license Microsoft 365 E3 \(SPE_E3\) - Insufficient licenses\.'
        $text | Should -Match 'Warnings:'
        $text | Should -Match 'Group "Dynamic Sales" \(group-dynamic\) has dynamic membership'
        $text | Should -Match 'Errors:'
        $text | Should -Match 'Simulated license assignment failure'
        $text | Should -Match 'Log file\s+: C:\\logs\\2026\\December\\jane\.intern_onboarding_29122026_0125\.log'
        $text | Should -Match 'Summary JSON: C:\\logs\\2026\\December\\jane\.intern_onboarding_29122026_0125\.json'
    }

    It 'renders a creation JSON preview and notes that groups are re-checked live' {
        $snap = ConvertTo-OnboardTestSnapshot -Doc (New-OnboardTestRunSummaryDoc -Outcome 'CreatedWithWarnings' -RunId 'run-123')
        $text = Get-OnboardRestoreSnapshotText -Snapshot $snap
        $text | Should -Match 'Snapshot tool\s+: M365-Onboarding-GUI v1\.4\.0'
        $text | Should -Match 'Source\s+: Onboarding creation JSON \(Outcome CreatedWithWarnings; run run-123\)'
        $text | Should -Match 'Recorded at\s+: 2026-12-30T01:08:59\.3873956\+00:00'
        $text | Should -Match 'User\s+: John Doe <jdoe@contoso\.com>'
        $text | Should -Match 'Direct licenses to restore \(1\):'
        $text | Should -Match 'SPE_E3 \(sku-m365-e3\) \| disabled plans: SWAY'
        $text | Should -Match 'Direct groups to restore \(1\):'
        $text | Should -Match 're-checked live before membership is added'
        $text | Should -Not -Match 'Exported at'
    }

    It 'renders a restore summary whose source was an onboarding creation JSON' {
        $result = [pscustomobject]@{
            Outcome    = 'DryRun'
            Mode       = 'DryRun'
            DryRun     = $true
            TargetUser = [pscustomobject]@{ DisplayName = 'Jane Intern'; UserPrincipalName = 'jane.intern@contoso.com' }
            Request    = [pscustomobject]@{
                TargetUserPrincipalName   = 'jane.intern@contoso.com'
                SnapshotExportedAt        = '2026-12-30T01:08:59.3873956+00:00'
                SnapshotTool              = 'M365-Onboarding-GUI'
                SnapshotToolVersion       = '1.4.0'
                SnapshotUserPrincipalName = 'jane.intern@contoso.com'
                SnapshotSource            = 'OnboardingRun'
                SnapshotOutcome           = 'CreatedWithWarnings'
                SnapshotRunId             = 'run-123'
            }
            Steps      = @()
            Warnings   = @('Dry run only: no changes were made to the tenant.')
            Errors     = @()
        }
        $text = Get-OnboardRestoreSummaryText -Result $result
        $text | Should -Match 'Source\s+: onboarding creation JSON completed 2026-12-30T01:08:59\.3873956\+00:00 by M365-Onboarding-GUI v1\.4\.0 \(Outcome CreatedWithWarnings\)'
        $text | Should -Match 'Snapshot UPN: jane\.intern@contoso\.com'
        $text | Should -Not -Match 'Snapshot\s+: exported'
    }

    It 'uses dry-run and failure headlines and reports when no changes were required' {
        $dry = [pscustomobject]@{
            Outcome = 'DryRun'; Mode = 'DryRun'; DryRun = $true
            Steps = @(); Warnings = @(); Errors = @()
            Request = [pscustomobject]@{ TargetUserPrincipalName = 'jdoe@contoso.com'; SnapshotUserPrincipalName = '' }
        }
        $dryText = Get-OnboardRestoreSummaryText -Result $dry
        $dryText | Should -Match 'RESTORE DRY RUN COMPLETE - NO CHANGES WERE MADE'
        $dryText | Should -Match 'Mode\s+: DryRun \(dry run - no changes written\)'
        $dryText | Should -Match '\(no changes were required\)'
        $dryText | Should -Match 'Snapshot UPN: \(none\)'

        $failed = [pscustomobject]@{
            Outcome = 'Failed'; Mode = 'Live'; DryRun = $false
            Steps = @(); Warnings = @(); Errors = @('Target user "ghost@contoso.com" was not found in the tenant.')
            Request = [pscustomobject]@{ TargetUserPrincipalName = 'ghost@contoso.com' }
        }
        $failedText = Get-OnboardRestoreSummaryText -Result $failed
        $failedText | Should -Match 'PERMISSION RESTORE FAILED'
        $failedText | Should -Match 'Target user : ghost@contoso\.com'
        $failedText | Should -Match 'was not found in the tenant\.'
    }
}
