# ===================================================================================================
# Temporary password generation and policy tests
# ===================================================================================================

Describe 'New-OnboardPassword' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
    }

    It 'generates a password of the requested length for valid configuration lengths' {
        foreach ($length in @(12, 16, 24, 32, 64)) {
            $pwd = New-OnboardPassword -Length $length
            $pwd.Length | Should -Be $length
        }
    }

    It 'always includes all four character classes for the supported lengths' {
        foreach ($length in @(4, 8, 12, 16, 64)) {
            $pwd = New-OnboardPassword -Length $length
            $pwd | Should -Match '[A-Z]'
            $pwd | Should -Match '[a-z]'
            $pwd | Should -Match '[0-9]'
            $pwd | Should -Match '[^A-Za-z0-9]'
        }
    }

    It 'never uses ambiguous characters' {
        for ($i = 0; $i -lt 25; $i++) {
            $pwd = New-OnboardPassword -Length 64
            $pwd | Should -Not -MatchExactly '[0O1lI]'
        }
    }

    It 'produces different passwords across calls' {
        $seen = @{}
        for ($i = 0; $i -lt 20; $i++) {
            $pwd = New-OnboardPassword -Length 16
            $seen.ContainsKey($pwd) | Should -Be $false
            $seen[$pwd] = $true
        }
    }

    It 'enforces the minimum generation floor for very short requests' {
        $pwd = New-OnboardPassword -Length 4
        $pwd.Length | Should -Be 8
        (Test-OnboardPasswordPolicy -Password $pwd).Ok | Should -Be $true
    }

    It 'caps generated passwords at 64 characters' {
        $pwd = New-OnboardPassword -Length 128
        $pwd.Length | Should -Be 64
    }

    It 'satisfies the default password policy for every generated password' {
        for ($i = 0; $i -lt 25; $i++) {
            $pwd = New-OnboardPassword -Length 16
            $result = Test-OnboardPasswordPolicy -Password $pwd
            $result.Ok | Should -Be $true
            @($result.Issues).Count | Should -Be 0
        }
    }
}

Describe 'Test-OnboardPasswordPolicy' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
    }

    It 'accepts passwords that meet length and 3-of-4 character classes' {
        (Test-OnboardPasswordPolicy -Password 'Abcdef1!').Ok | Should -Be $true
        (Test-OnboardPasswordPolicy -Password 'correct-HORSE-9').Ok | Should -Be $true
        (Test-OnboardPasswordPolicy -Password 'Abcd1234').Ok | Should -Be $true
        (Test-OnboardPasswordPolicy -Password 'ABCDef!@#').Ok | Should -Be $true
    }

    It 'rejects passwords shorter than the minimum' {
        $result = Test-OnboardPasswordPolicy -Password 'Ab1!xyz'
        $result.Ok | Should -Be $false
        ($result.Issues -join '; ') | Should -Match 'at least 8 characters'
    }

    It 'rejects passwords with fewer than three character classes' {
        foreach ($pwd in @('abcdefg1', 'ABCDEFG1', 'Abcdefgh', '12345678', 'abcdefgh')) {
            $result = Test-OnboardPasswordPolicy -Password $pwd
            $result.Ok | Should -Be $false
            ($result.Issues -join '; ') | Should -Match 'at least 3 of'
        }
    }

    It 'rejects passwords longer than the maximum' {
        $long = 'Ab1!' + ('x' * 260)
        $result = Test-OnboardPasswordPolicy -Password $long
        $result.Ok | Should -Be $false
        ($result.Issues -join '; ') | Should -Match 'no more than 256 characters'
    }

    It 'reports both length and class issues at once' {
        $result = Test-OnboardPasswordPolicy -Password 'abc'
        $result.Ok | Should -Be $false
        @($result.Issues).Count | Should -Be 2
    }

    It 'honours a custom minimum length' {
        $result = Test-OnboardPasswordPolicy -Password 'Abcdef1!' -MinLength 12
        $result.Ok | Should -Be $false
        ($result.Issues -join '; ') | Should -Match 'at least 12 characters'
    }
}

Describe 'New-OnboardMemorablePassword' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
    }

    It 'builds four capitalised words separated by dashes with a trailing digit' {
        $pwd = New-OnboardMemorablePassword
        $pwd | Should -Match '^([A-Z][a-z]+-){3}[A-Z][a-z]+[0-9]+$'
        ($pwd.Length -ge 12) | Should -Be $true
        (Test-OnboardPasswordPolicy -Password $pwd).Ok | Should -Be $true
    }

    It 'honours the requested separator and word count' {
        $comma = New-OnboardMemorablePassword -WordCount 3 -Separator ','
        $comma | Should -Match '^[A-Z][a-z]+,[A-Z][a-z]+,[A-Z][a-z]+[0-9]+$'

        $dot = New-OnboardMemorablePassword -WordCount 5 -Separator '.'
        $dot | Should -Match '^([A-Z][a-z]+\.){4}[A-Z][a-z]+[0-9]+$'
        (Test-OnboardPasswordPolicy -Password $comma).Ok | Should -Be $true
        (Test-OnboardPasswordPolicy -Password $dot).Ok | Should -Be $true
    }

    It 'pads with digits until the requested minimum length is reached and never exceeds 256 characters' {
        for ($i = 0; $i -lt 5; $i++) {
            $pwd = New-OnboardMemorablePassword -WordCount 3 -Separator '-' -MinLength 32
            ($pwd.Length -ge 32) | Should -Be $true
            $pwd | Should -Match '[0-9]{2,}$'
            (Test-OnboardPasswordPolicy -Password $pwd).Ok | Should -Be $true
        }
        $long = New-OnboardMemorablePassword -WordCount 8 -Separator '.' -MinLength 300
        ($long.Length -le 256) | Should -Be $true
    }

    It 'clamps invalid word counts and falls back to a dash for unsupported separators' {
        $low = New-OnboardMemorablePassword -WordCount 1 -Separator ';'
        $low | Should -Match '^[A-Z][a-z]+-[A-Z][a-z]+-[A-Z][a-z]+[0-9]+$'

        $high = New-OnboardMemorablePassword -WordCount 25 -Separator '-'
        ([regex]::Matches($high, '-')).Count | Should -Be 7
    }

    It 'meets the password policy and is unique across many calls for every separator' {
        $seen = @{}
        foreach ($sep in @(',', '-', '.')) {
            for ($i = 0; $i -lt 10; $i++) {
                $pwd = New-OnboardMemorablePassword -WordCount 4 -Separator $sep -MinLength 16
                $seen.ContainsKey($pwd) | Should -Be $false
                $seen[$pwd] = $true
                (Test-OnboardPasswordPolicy -Password $pwd).Ok | Should -Be $true
                $pwd | Should -Match '[A-Z]'
                $pwd | Should -Match '[a-z]'
                $pwd | Should -Match '[0-9]'
            }
        }
    }
}

Describe 'New-OnboardConfiguredPassword' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
    }

    It 'returns a memorable password for the default sample configuration' {
        $cfgResult = Get-OnboardTestConfig {
            param($c)
            $c.password.style = 'memorable'
            $c.password.wordCount = 4
            $c.password.separator = '-'
            $c.password.length = 12
        }
        $cfgResult.Ok | Should -Be $true
        $pwd = New-OnboardConfiguredPassword -Config $cfgResult.Config
        $pwd | Should -Match '^([A-Z][a-z]+-){3}[A-Z][a-z]+[0-9]+$'
        (Test-OnboardPasswordPolicy -Password $pwd).Ok | Should -Be $true
    }

    It 'uses the configured word count, separator and minimum length' {
        $cfgResult = Get-OnboardTestConfig {
            param($c)
            $c.password.style = 'memorable'
            $c.password.wordCount = 5
            $c.password.separator = '.'
            $c.password.length = 24
        }
        $cfgResult.Ok | Should -Be $true
        for ($i = 0; $i -lt 5; $i++) {
            $pwd = New-OnboardConfiguredPassword -Config $cfgResult.Config
            $pwd | Should -Match '^([A-Z][a-z]+\.){4}[A-Z][a-z]+[0-9]+$'
            ($pwd.Length -ge 24) | Should -Be $true
        }
    }

    It 'returns a random four-class password when the style is random' {
        $cfgResult = Get-OnboardTestConfig {
            param($c)
            $c.password.style = 'random'
            $c.password.length = 20
        }
        $cfgResult.Ok | Should -Be $true
        $pwd = New-OnboardConfiguredPassword -Config $cfgResult.Config
        $pwd.Length | Should -Be 20
        $pwd | Should -Match '[A-Z]'
        $pwd | Should -Match '[a-z]'
        $pwd | Should -Match '[0-9]'
        $pwd | Should -Match '[^A-Za-z0-9]'
        $pwd | Should -Not -MatchExactly '[0O1lI]'
    }

    It 'falls back to a memorable password when no configuration is supplied' {
        $pwd = New-OnboardConfiguredPassword -Config $null
        $pwd | Should -Match '^([A-Z][a-z]+-){3}[A-Z][a-z]+[0-9]+$'
        (Test-OnboardPasswordPolicy -Password $pwd).Ok | Should -Be $true
    }
}
