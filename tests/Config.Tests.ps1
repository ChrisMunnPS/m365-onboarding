# ===================================================================================================
# Configuration loading and validation tests
# ===================================================================================================

Describe 'Configuration validation' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
    }

    It 'accepts the shipped sample configuration and normalises key fields' {
        $raw = Read-OnboardSampleConfigRaw
        $result = ConvertTo-OnboardConfig -RawJson $raw
        $result.Ok | Should -Be $true
        @($result.Errors).Count | Should -Be 0
        $result.Config.schemaVersion | Should -Be '1.0'
        $result.Config.organization.displayName | Should -Be 'Contoso Ltd'
        $result.Config.organization.defaultDomain | Should -Be 'contoso.com'
        @($result.Config.organization.allowedDomains) | Should -Contain 'contoso.com'
        @($result.Config.usageLocations).Count | Should -Be 4
        @($result.Config.locations).Count | Should -Be 4
        @($result.Config.departments).Count | Should -Be 7
        @($result.Config.licenses).Count | Should -Be 5
        @($result.Config.groups).Count | Should -Be 7
        @($result.Config.username.formats).Count | Should -Be 3
        (@($result.Config.username.formats | ForEach-Object { $_.id }) -join ',') | Should -Be 'flast,first.last,firstl'
        $result.Config.password.length | Should -Be 16
        $result.Config.safety.dryRunDefault | Should -Be $true
        $result.Config.safety.requireTypedConfirmation | Should -Be $true
        $result.Config.safety.maxCreatesPerSession | Should -Be 10
    }

    It 'accepts single-item arrays and empty optional arrays without unrolling them' {
        $result = Get-OnboardTestConfig { param($c)
            $c.organization.allowedDomains = @('contoso.com')
            $c.username.formats = @($c.username.formats[0])
            $c.username.reserved = @('admin')
            $c.usageLocations = @($c.usageLocations[0])
            $c.locations = @($c.locations[0])
            $c.licenses = @($c.licenses[0])
            $c.groups = @($c.groups[0])
            $c.departments = @($c.departments[0])
            $c.departments[0].jobTitles = @('Sole Title')
            $c.departments[0].defaultJobTitle = 'Sole Title'
            $c.departments[0].licenseKeys = @('m365-e3')
            $c.departments[0].groupKeys = @('all-staff')
            $c.defaults.departmentId = [string]$c.departments[0].id
            $c.defaults.locationId = [string]$c.locations[0].id
            $c.options.contractor.excludeGroupKeys = @()
            $c.options.contractor.extraGroupKeys = @()
            $c.options.copyAccess.excludeGroupKeys = @()
            $c.options.copyAccess.enabled = $false
        }
        $result.Ok | Should -BeTrue
        @($result.Errors).Count | Should -Be 0
        @($result.Config.organization.allowedDomains) | Should -Be @('contoso.com')
        @($result.Config.username.formats).Count | Should -Be 1
        @($result.Config.username.reserved) | Should -Be @('admin')
        @($result.Config.usageLocations).Count | Should -Be 1
        @($result.Config.locations).Count | Should -Be 1
        @($result.Config.licenses).Count | Should -Be 1
        @($result.Config.groups).Count | Should -Be 1
        @($result.Config.departments).Count | Should -Be 1
        @($result.Config.departments[0].jobTitles) | Should -Be @('Sole Title')
        @($result.Config.departments[0].licenseKeys) | Should -Be @('m365-e3')
        @($result.Config.departments[0].groupKeys) | Should -Be @('all-staff')
        @($result.Config.options.contractor.excludeGroupKeys).Count | Should -Be 0
        @($result.Config.options.copyAccess.excludeGroupKeys).Count | Should -Be 0
    }

    It 'fails with clear errors when required sections are missing' {
        $result = ConvertTo-OnboardConfig -RawJson '{}'
        $result.Ok | Should -Be $false
        $result.Config | Should -BeNullOrEmpty
        $joined = ($result.Errors -join ' ')
        $joined | Should -Match 'organization must be a JSON object'
        $joined | Should -Match 'usageLocations must contain at least one entry'
        $joined | Should -Match 'username must be a JSON object'
        $joined | Should -Match 'locations must contain at least one valid location'
        $joined | Should -Match 'departments must contain at least one valid department'
    }

    It 'rejects malformed JSON without throwing' {
        $result = ConvertTo-OnboardConfig -RawJson '{ "organization": '
        $result.Ok | Should -Be $false
        ($result.Errors -join ' ') | Should -Match 'not valid JSON'
    }

    It 'treats every configuration value as inert data' {
        $marker = 'Contoso $(throw "config-was-executed")'
        $result = Get-OnboardTestConfig { param($c) $c.organization.displayName = $marker; $c.usageLocations[0].name = '$([System.IO.File]::WriteAllText("x","y"))' }
        $result.Ok | Should -Be $true
        $result.Config.organization.displayName | Should -BeExactly $marker
        $result.Config.usageLocations[0].name | Should -BeExactly '$([System.IO.File]::WriteAllText("x","y"))'
    }

    It 'rejects an unsupported schemaVersion' {
        $result = Get-OnboardTestConfig { param($c) $c.schemaVersion = '2.0' }
        $result.Ok | Should -Be $false
        ($result.Errors -join ' ') | Should -Match "schemaVersion '2.0' is not supported"
    }

    It 'warns when schemaVersion is missing and assumes the supported version' {
        $result = Get-OnboardTestConfig { param($c) $c.PSObject.Properties.Remove('schemaVersion') }
        $result.Ok | Should -Be $true
        ($result.Warnings -join ' ') | Should -Match 'schemaVersion is not set'
    }

    It 'inserts the default domain into allowedDomains and warns when it is missing' {
        $result = Get-OnboardTestConfig { param($c) $c.organization.allowedDomains = @('contoso.onmicrosoft.com') }
        $result.Ok | Should -Be $true
        ($result.Warnings -join ' ') | Should -Match 'added to allowedDomains'
        $result.Config.organization.allowedDomains[0] | Should -Be 'contoso.com'
        @($result.Config.organization.allowedDomains) | Should -Contain 'contoso.onmicrosoft.com'
    }

    It 'rejects two license entries that map to the same SKU part number' {
        $result = Get-OnboardTestConfig { param($c) $c.licenses[1].skuPartNumber = 'SPE_E3' }
        $result.Ok | Should -Be $false
        ($result.Errors -join ' ') | Should -Match "both use skuPartNumber 'SPE_E3'"
    }

    It 'rejects duplicate license keys and duplicate group keys' {
        $dupLicense = Get-OnboardTestConfig { param($c) $c.licenses[1].key = 'm365-e3' }
        $dupLicense.Ok | Should -Be $false
        ($dupLicense.Errors -join ' ') | Should -Match "licenses contains duplicate key 'm365-e3'"

        $dupGroup = Get-OnboardTestConfig { param($c) $c.groups[1].key = 'all-staff' }
        $dupGroup.Ok | Should -Be $false
        ($dupGroup.Errors -join ' ') | Should -Match "groups contains duplicate key 'all-staff'"
    }

    It 'rejects department references to unknown license and group keys' {
        $badLicense = Get-OnboardTestConfig { param($c) $c.departments[0].licenseKeys = @('no-such-license') }
        $badLicense.Ok | Should -Be $false
        ($badLicense.Errors -join ' ') | Should -Match "unknown license key 'no-such-license'"

        $badGroup = Get-OnboardTestConfig { param($c) $c.departments[0].groupKeys = @('no-such-group') }
        $badGroup.Ok | Should -Be $false
        ($badGroup.Errors -join ' ') | Should -Match "unknown group key 'no-such-group'"
    }

    It 'rejects an invalid group object id' {
        $result = Get-OnboardTestConfig { param($c) $c.groups[0].id = 'not-a-guid' }
        $result.Ok | Should -Be $false
        ($result.Errors -join ' ') | Should -Match 'invalid id'
    }

    It 'rejects unknown tokens and missing name tokens in username formats' {
        $unknownToken = Get-OnboardTestConfig { param($c) $c.username.formats[0].pattern = '{first}.{middle}' }
        $unknownToken.Ok | Should -Be $false
        ($unknownToken.Errors -join ' ') | Should -Match 'unknown token'

        $noName = Get-OnboardTestConfig { param($c) $c.username.formats[0].pattern = '{f}{l}' }
        $noName.Ok | Should -Be $false
        ($noName.Errors -join ' ') | Should -Match 'must include \{first\} or \{last\}'
    }

    It 'rejects a configuration with no enabled username formats' {
        $result = Get-OnboardTestConfig { param($c) foreach ($f in $c.username.formats) { $f.enabled = $false } }
        $result.Ok | Should -Be $false
        ($result.Errors -join ' ') | Should -Match 'username.formats must contain at least one enabled, valid format'
    }

    It 'rejects invalid usage location codes and duplicate codes' {
        $badCode = Get-OnboardTestConfig { param($c) $c.usageLocations[0].code = 'USA' }
        $badCode.Ok | Should -Be $false
        ($badCode.Errors -join ' ') | Should -Match "invalid code 'USA'"

        $dupCode = Get-OnboardTestConfig { param($c) $c.usageLocations[1].code = 'US' }
        $dupCode.Ok | Should -Be $false
        ($dupCode.Errors -join ' ') | Should -Match "duplicate code 'US'"
    }

    It 'rejects out-of-range numeric settings' {
        $result = Get-OnboardTestConfig {
            param($c)
            $c.username.maxLength = 4
            $c.username.collision.maxAttempts = 0
            $c.password.length = 8
            $c.safety.maxCreatesPerSession = -1
        }
        $result.Ok | Should -Be $false
        $joined = ($result.Errors -join ' ')
        $joined | Should -Match 'username.maxLength must be an integer between 8 and 64'
        $joined | Should -Match 'username.collision.maxAttempts must be an integer between 1 and 100'
        $joined | Should -Match 'password.length must be an integer between 12 and 64'
        $joined | Should -Match 'safety.maxCreatesPerSession must be an integer between 0 and 1000'
    }

    It 'accepts an empty optional licenses catalog because assignable licenses are derived from the tenant' {
        $noLicense = Get-OnboardTestConfig {
            param($c)
            $c.licenses = @()
            foreach ($d in $c.departments) { $d.licenseKeys = @() }
        }
        $noLicense.Ok | Should -Be $true
        @($noLicense.Config.licenses).Count | Should -Be 0
    }

    It 'rejects an empty groups catalog while requireAtLeastOneGroup is true' {
        $noGroup = Get-OnboardTestConfig {
            param($c)
            $c.groups = @()
            foreach ($d in $c.departments) { $d.groupKeys = @() }
        }
        $noGroup.Ok | Should -Be $false
        ($noGroup.Errors -join ' ') | Should -Match 'requireAtLeastOneGroup is true but the groups catalog is empty'
    }

    It 'rejects defaults and department defaults that reference unknown ids' {
        $result = Get-OnboardTestConfig {
            param($c)
            $c.defaults.departmentId = 'ghost'
            $c.defaults.locationId = 'ghost-site'
            $c.departments[0].defaultLocationId = 'ghost-site'
        }
        $result.Ok | Should -Be $false
        $joined = ($result.Errors -join ' ')
        $joined | Should -Match "defaults.departmentId references unknown department 'ghost'"
        $joined | Should -Match "defaults.locationId references unknown location 'ghost-site'"
        $joined | Should -Match "unknown defaultLocationId 'ghost-site'"
    }

    It 'validates a format pattern with {f} or {l} only and accepts it when a name token exists' {
        $result = Get-OnboardTestConfig { param($c) $c.username.formats[2].pattern = '{first}-{l}' }
        $result.Ok | Should -Be $true
        $result.Config.username.formats[2].pattern | Should -Be '{first}-{l}'
    }

    It 'normalises v1.1 logo, password, options and contractor settings from the sample' {
        $result = ConvertTo-OnboardConfig -RawJson (Read-OnboardSampleConfigRaw)
        $result.Ok | Should -Be $true
        $result.Config.organization.logoPath | Should -Be ''
        $result.Config.password.style | Should -Be 'memorable'
        $result.Config.password.wordCount | Should -Be 4
        $result.Config.password.separator | Should -Be '-'
        $result.Config.options.permissionProfile | Should -Be 'provisioning'
        $result.Config.options.hideGroupAssignedLicenses | Should -Be $false
        $result.Config.options.contractor.enabled | Should -Be $true
        (@($result.Config.options.contractor.excludeGroupKeys) -join ',') | Should -Be 'all-staff'
        @($result.Config.options.contractor.extraGroupKeys).Count | Should -Be 0
    }

    It 'applies v1.1 defaults when the optional sections and fields are omitted' {
        $result = Get-OnboardTestConfig {
            param($c)
            $c.organization.PSObject.Properties.Remove('logoPath')
            $c.PSObject.Properties.Remove('options')
            $c.password.PSObject.Properties.Remove('style')
            $c.password.PSObject.Properties.Remove('wordCount')
            $c.password.PSObject.Properties.Remove('separator')
        }
        $result.Ok | Should -Be $true
        $result.Config.organization.logoPath | Should -Be ''
        $result.Config.password.style | Should -Be 'memorable'
        $result.Config.password.wordCount | Should -Be 4
        $result.Config.password.separator | Should -Be '-'
        $result.Config.options.permissionProfile | Should -Be 'provisioning'
        $result.Config.options.hideGroupAssignedLicenses | Should -Be $false
        $result.Config.options.contractor.enabled | Should -Be $true
        @($result.Config.options.contractor.excludeGroupKeys).Count | Should -Be 0
        @($result.Config.options.contractor.extraGroupKeys).Count | Should -Be 0
    }

    It 'accepts supported logo extensions and rejects unsupported logo file types' {
        foreach ($logo in @('logo.png', 'assets\\brand.jpg', '/brand/logo.JPEG', 'C:\\Brand\\mark.gif')) {
            $ok = Get-OnboardTestConfig { param($c) $c.organization.logoPath = $logo }
            $ok.Ok | Should -Be $true
            $ok.Config.organization.logoPath | Should -Be $logo
        }
        $bad = Get-OnboardTestConfig { param($c) $c.organization.logoPath = 'brand.bmp' }
        $bad.Ok | Should -Be $false
        ($bad.Errors -join ' ') | Should -Match 'organization\.logoPath must be a \.jpg, \.jpeg, \.png or \.gif image file'
    }

    It 'accepts valid password styles, word counts and separators' {
        foreach ($style in @('memorable', 'random')) {
            $r = Get-OnboardTestConfig { param($c) $c.password.style = $style }
            $r.Ok | Should -Be $true
            $r.Config.password.style | Should -Be $style
        }
        foreach ($wc in @(3, 8)) {
            $r = Get-OnboardTestConfig { param($c) $c.password.wordCount = $wc }
            $r.Ok | Should -Be $true
            $r.Config.password.wordCount | Should -Be $wc
        }
        foreach ($sep in @(',', '-', '.')) {
            $r = Get-OnboardTestConfig { param($c) $c.password.separator = $sep }
            $r.Ok | Should -Be $true
            $r.Config.password.separator | Should -Be $sep
        }
    }

    It 'rejects invalid password styles, word counts and separators' {
        $result = Get-OnboardTestConfig {
            param($c)
            $c.password.style = 'pin'
            $c.password.wordCount = 9
            $c.password.separator = ';'
        }
        $result.Ok | Should -Be $false
        $joined = ($result.Errors -join ' ')
        $joined | Should -Match "password\.style must be 'memorable' or 'random'"
        $joined | Should -Match 'password\.wordCount must be an integer between 3 and 8'
        $joined | Should -Match 'password\.separator must be one of: comma \(,\), dash \(-\) or dot \(\.\)'

        $tooFew = Get-OnboardTestConfig { param($c) $c.password.wordCount = 2 }
        $tooFew.Ok | Should -Be $false
        ($tooFew.Errors -join ' ') | Should -Match 'password\.wordCount must be an integer between 3 and 8'
    }

    It 'validates permission profile, hidden license flag and contractor group options' {
        $ok = Get-OnboardTestConfig {
            param($c)
            $c.options.permissionProfile = 'readonly'
            $c.options.hideGroupAssignedLicenses = $true
            $c.options.contractor.enabled = $false
            $c.options.contractor.excludeGroupKeys = @('all-staff')
            $c.options.contractor.extraGroupKeys = @('it-team')
        }
        $ok.Ok | Should -Be $true
        $ok.Config.options.permissionProfile | Should -Be 'readonly'
        $ok.Config.options.hideGroupAssignedLicenses | Should -Be $true
        $ok.Config.options.contractor.enabled | Should -Be $false
        (@($ok.Config.options.contractor.extraGroupKeys) -join ',') | Should -Be 'it-team'

        $badProfile = Get-OnboardTestConfig { param($c) $c.options.permissionProfile = 'write' }
        $badProfile.Ok | Should -Be $false
        ($badProfile.Errors -join ' ') | Should -Match "options\.permissionProfile must be 'provisioning' or 'readonly'"

        $single = Get-OnboardTestConfig { param($c) $c.options.contractor.excludeGroupKeys = @('all-staff') }
        $single.Ok | Should -Be $true
        (@($single.Config.options.contractor.excludeGroupKeys) -join ',') | Should -Be 'all-staff'

        $badShape = Get-OnboardTestConfig { param($c) $c.options.contractor.excludeGroupKeys = 'all-staff' }
        $badShape.Ok | Should -Be $false
        ($badShape.Errors -join ' ') | Should -Match 'options\.contractor\.excludeGroupKeys must be an array of group keys'

        $badExtra = Get-OnboardTestConfig { param($c) $c.options.contractor.extraGroupKeys = @('ghost-group') }
        $badExtra.Ok | Should -Be $false
        ($badExtra.Errors -join ' ') | Should -Match "options\.contractor\.extraGroupKeys references unknown group key 'ghost-group'"

        $badExclude = Get-OnboardTestConfig { param($c) $c.options.contractor.excludeGroupKeys = @('ghost-group') }
        $badExclude.Ok | Should -Be $false
        ($badExclude.Errors -join ' ') | Should -Match "options\.contractor\.excludeGroupKeys references unknown group key 'ghost-group'"

        $badObj = Get-OnboardTestConfig { param($c) $c.options.contractor = 'yes' }
        $badObj.Ok | Should -Be $false
        ($badObj.Errors -join ' ') | Should -Match 'options\.contractor must be a JSON object'
    }
}

Describe 'Read-OnboardConfig file handling' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
    }

    It 'reports a clear error for a missing file' {
        $missing = Join-Path $TestDrive 'does-not-exist.json'
        $result = Read-OnboardConfig -Path $missing
        $result.Ok | Should -Be $false
        ($result.Errors -join ' ') | Should -Match 'Configuration file not found'
    }

    It 'reports invalid JSON from a file and does not return a config' {
        $path = Join-Path $TestDrive 'broken.json'
        Set-Content -LiteralPath $path -Value '{ "schemaVersion": "1.0", ' -Encoding UTF8
        $result = Read-OnboardConfig -Path $path
        $result.Ok | Should -Be $false
        $result.Config | Should -BeNullOrEmpty
        ($result.Errors -join ' ') | Should -Match 'not valid JSON'
    }

    It 'loads the sample configuration file and returns raw JSON, warnings and a timestamp' {
        $result = Read-OnboardConfig -Path $script:SampleConfigPath
        $result.Ok | Should -Be $true
        $result.Config | Should -Not -BeNullOrEmpty
        $result.RawJson | Should -Match '"schemaVersion"'
        $result.Path | Should -Be ([System.IO.Path]::GetFullPath($script:SampleConfigPath))
        $result.LoadedAt | Should -Not -BeNullOrEmpty
        @($result.Warnings).Count | Should -Be 0
    }
}
