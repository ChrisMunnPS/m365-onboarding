# ===================================================================================================
# Username normalization, candidate ordering and availability-check tests
# ===================================================================================================

Describe 'ConvertTo-OnboardNameToken' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
    }

    It 'removes diacritics, punctuation and whitespace and lowercases by default' {
        $jose = 'Jos' + [char]0x00E9
        $mary = ' Mary-Jane '
        ConvertTo-OnboardNameToken -Text $jose | Should -Be 'jose'
        ConvertTo-OnboardNameToken -Text $mary | Should -Be 'maryjane'
        ConvertTo-OnboardNameToken -Text "O'Connor" | Should -Be 'oconnor'
    }

    It 'transliterates common special Latin characters' {
        $oystein = [string][char]0x00D8 + 'ystein'
        $strasse = 'Stra' + [char]0x00DF + 'e'
        ConvertTo-OnboardNameToken -Text $oystein | Should -Be 'oystein'
        ConvertTo-OnboardNameToken -Text $strasse | Should -Be 'strasse'
    }

    It 'preserves case when Lowercase is false' {
        ConvertTo-OnboardNameToken -Text 'Mary-Jane' -Lowercase $false | Should -Be 'MaryJane'
    }

    It 'returns an empty string when no letters or digits remain' {
        ConvertTo-OnboardNameToken -Text '  ---  ' | Should -Be ''
    }
}

Describe 'Get-OnboardUsernameCandidates' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
        $script:Config = Get-OnboardSampleConfig
    }

    It 'places the base candidate of every enabled format first, in configuration order' {
        $generated = Get-OnboardUsernameCandidates -Config $script:Config -FirstName 'John' -LastName 'Doe'
        $generated.Error | Should -BeNullOrEmpty
        $candidates = @($generated.Candidates)
        $candidates[0].LocalPart | Should -Be 'jdoe'
        $candidates[0].FormatId | Should -Be 'flast'
        $candidates[1].LocalPart | Should -Be 'john.doe'
        $candidates[1].FormatId | Should -Be 'first.last'
        $candidates[2].LocalPart | Should -Be 'johnd'
        $candidates[2].FormatId | Should -Be 'firstl'
        $candidates[0].IsSuffix | Should -BeFalse
        $candidates[1].IsSuffix | Should -BeFalse
        $candidates[2].IsSuffix | Should -BeFalse
    }

    It 'appends numeric suffixes per format after all base candidates' {
        $generated = Get-OnboardUsernameCandidates -Config $script:Config -FirstName 'John' -LastName 'Doe'
        $candidates = @($generated.Candidates)
        $candidates[3].LocalPart | Should -Be 'jdoe1'
        $candidates[4].LocalPart | Should -Be 'john.doe1'
        $candidates[5].LocalPart | Should -Be 'johnd1'
        $candidates[6].LocalPart | Should -Be 'jdoe2'
        $candidates[3].IsSuffix | Should -BeTrue
        $candidates[3].Suffix | Should -Be 1
        $candidates[3].BaseLocalPart | Should -Be 'jdoe'
        $candidates[6].Suffix | Should -Be 2
        $candidates.Count | Should -Be 78
    }

    It 'uses only the requested format when FormatId is supplied' {
        $generated = Get-OnboardUsernameCandidates -Config $script:Config -FirstName 'John' -LastName 'Doe' -FormatId 'first.last'
        $candidates = @($generated.Candidates)
        $candidates.Count | Should -Be 26
        $candidates[0].LocalPart | Should -Be 'john.doe'
        $candidates[1].LocalPart | Should -Be 'john.doe1'
        @($candidates | Where-Object { $_.FormatId -ne 'first.last' }).Count | Should -Be 0
    }

    It 'returns an error for a disabled or unknown explicit format' {
        $disabled = Get-OnboardUsernameCandidates -Config $script:Config -FirstName 'John' -LastName 'Doe' -FormatId 'last.first'
        $disabled.Error | Should -Match 'not configured or is disabled'
        @($disabled.Candidates).Count | Should -Be 0

        $unknown = Get-OnboardUsernameCandidates -Config $script:Config -FirstName 'John' -LastName 'Doe' -FormatId 'nope'
        $unknown.Error | Should -Match 'not configured or is disabled'
    }

    It 'returns an error when names contain no usable characters' {
        $generated = Get-OnboardUsernameCandidates -Config $script:Config -FirstName '---' -LastName '!!!'
        $generated.Error | Should -Match 'Enter first and last names'
        @($generated.Candidates).Count | Should -Be 0
    }

    It 'deduplicates identical base candidates produced by different formats' {
        $variant = Get-OnboardTestConfig {
            param($c)
            $c.username.formats = @(
                [pscustomobject]@{ id = 'a'; label = 'A'; pattern = '{f}{last}'; enabled = $true },
                [pscustomobject]@{ id = 'b'; label = 'B'; pattern = '{f}{last}'; enabled = $true },
                [pscustomobject]@{ id = 'c'; label = 'C'; pattern = '{first}.{last}'; enabled = $true }
            )
            $c.username.collision.maxAttempts = 1
        }
        $variant.Ok | Should -Be $true
        $generated = Get-OnboardUsernameCandidates -Config $variant.Config -FirstName 'John' -LastName 'Doe'
        $candidates = @($generated.Candidates)
        (@($candidates | ForEach-Object { $_.LocalPart }) -join ',') | Should -Be 'jdoe,john.doe,jdoe1,john.doe1'
        $candidates[0].FormatId | Should -Be 'a'
    }

    It 'respects maxLength and never leaves a trailing separator after truncation' {
        $variant = Get-OnboardTestConfig {
            param($c)
            $c.username.maxLength = 12
        }
        $variant.Ok | Should -Be $true
        $generated = Get-OnboardUsernameCandidates -Config $variant.Config -FirstName 'Alexandria' -LastName 'Montgomery'
        $generated.Error | Should -BeNullOrEmpty
        $candidates = @($generated.Candidates)
        $candidates.Count | Should -BeGreaterThan 0
        foreach ($candidate in $candidates) {
            $candidate.LocalPart.Length | Should -BeLessOrEqual 12
            $candidate.LocalPart | Should -Match '^[a-z0-9]([a-z0-9._-]*[a-z0-9])?$'
        }
        $candidates[0].LocalPart | Should -Be 'amontgomery'
    }

    It 'caps the total number of generated candidates' {
        $variant = Get-OnboardTestConfig {
            param($c)
            $c.username.collision.maxAttempts = 100
        }
        $variant.Ok | Should -Be $true
        $generated = Get-OnboardUsernameCandidates -Config $variant.Config -FirstName 'John' -LastName 'Doe'
        @($generated.Candidates).Count | Should -Be 80
    }
}

Describe 'Test-OnboardUsername' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
        $script:Config = Get-OnboardSampleConfig
        $script:TakenUpns = @()

        # Local stand-in for the Graph identity check so candidate ordering can be tested offline.
        function Test-OnboardExactIdentity {
            param([string]$Upn, [string]$MailNickname)
            $conflicts = @()
            if ($script:TakenUpns -contains $Upn) {
                $conflicts += [pscustomobject]@{ Id = 'existing'; UserPrincipalName = $Upn; MailNickname = $MailNickname; DisplayName = 'Existing User' }
            }
            return [pscustomobject]@{ Available = (@($conflicts).Count -eq 0); Conflicts = @($conflicts) }
        }
    }

    BeforeEach {
        $script:TakenUpns = @()
    }

    It 'skips reserved local parts and taken identities and reports both as collisions' {
        $variant = Get-OnboardTestConfig {
            param($c)
            $c.username.reserved += 'jdoe'
            $c.username.reserved += 'john.doe'
        }
        $variant.Ok | Should -Be $true
        $script:TakenUpns = @('johnd@contoso.com')
        $sync = @{ GraphConnected = $true }

        $result = Test-OnboardUsername -Sync $sync -Config $variant.Config -FirstName 'John' -LastName 'Doe' -FormatId '' -Domain 'contoso.com' -RequestKey 'key-1'

        $result.Success | Should -Be $true
        $result.LocalPart | Should -Be 'jdoe1'
        $result.Upn | Should -Be 'jdoe1@contoso.com'
        $result.FormatId | Should -Be 'flast'
        $result.Attempts | Should -Be 4
        @($result.Collisions).Count | Should -Be 3
        $result.Collisions[0].Reason | Should -Be 'Reserved by configuration'
        $result.Collisions[1].Reason | Should -Be 'Reserved by configuration'
        $result.Collisions[2].Reason | Should -Be 'Already exists in the tenant'
        $result.Key | Should -Be 'key-1'
    }

    It 'returns the first free base candidate with zero collisions' {
        $sync = @{ GraphConnected = $true }
        $result = Test-OnboardUsername -Sync $sync -Config $script:Config -FirstName 'John' -LastName 'Doe' -Domain 'contoso.com' -RequestKey 'key-2'
        $result.Success | Should -Be $true
        $result.LocalPart | Should -Be 'jdoe'
        $result.Upn | Should -Be 'jdoe@contoso.com'
        $result.FormatId | Should -Be 'flast'
        $result.Attempts | Should -Be 1
        @($result.Collisions).Count | Should -Be 0
    }

    It 'reports failure when every candidate is taken' {
        $variant = Get-OnboardTestConfig {
            param($c)
            $c.username.collision.maxAttempts = 1
        }
        $variant.Ok | Should -Be $true
        $script:TakenUpns = @('jdoe@contoso.com', 'john.doe@contoso.com', 'johnd@contoso.com', 'jdoe1@contoso.com', 'john.doe1@contoso.com', 'johnd1@contoso.com')
        $sync = @{ GraphConnected = $true }
        $result = Test-OnboardUsername -Sync $sync -Config $variant.Config -FirstName 'John' -LastName 'Doe' -Domain 'contoso.com'
        $result.Success | Should -Be $false
        $result.LocalPart | Should -Be ''
        $result.Attempts | Should -Be 6
        $result.Error | Should -Match 'No available username was found after checking 6 candidate'
    }

    It 'uses the request key so stale results do not match changed inputs' {
        $sync = @{ GraphConnected = $true }
        $form = New-OnboardTestForm
        $key = Get-OnboardUsernameRequestKey -FirstName 'John' -LastName 'Doe' -FormatId 'flast' -Domain 'contoso.com'
        $result = Test-OnboardUsername -Sync $sync -Config $script:Config -FirstName 'John' -LastName 'Doe' -FormatId 'flast' -Domain 'contoso.com' -RequestKey $key
        $result.Key | Should -Be $key
    }
}
