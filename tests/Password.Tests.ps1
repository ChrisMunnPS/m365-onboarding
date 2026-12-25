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
