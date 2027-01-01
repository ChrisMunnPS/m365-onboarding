# ===================================================================================================
# v1.4.0 setup.ps1 configuration editor tests and UI layout/copy dialog checks.
# ===================================================================================================

Describe 'setup.ps1 configuration editor' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
        $script:RepoRoot = Split-Path -Parent $PSScriptRoot
        $script:SetupPath = Join-Path $script:RepoRoot 'setup.ps1'
        $script:MainPath = Join-Path $script:RepoRoot 'M365-Onboarding-GUI.ps1'
        $script:SamplePath = Join-Path $script:RepoRoot 'onboarding.config.json'
        $script:HostExe = (Get-Process -Id $PID).Path

        function Import-SetupFunctions {
            param([string[]]$Names)
            $tokens = $null
            $errors = $null
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:SetupPath, [ref]$tokens, [ref]$errors)
            foreach ($name in $Names) {
                $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $true)
                if ($fn) { . ([scriptblock]::Create($fn.Extent.Text)) }
            }
        }
    }

    It 'ships as parseable ASCII with all key editor sections and controls' {
        $bytes = [System.IO.File]::ReadAllBytes($script:SetupPath)
        @($bytes | Where-Object { $_ -gt 127 }).Count | Should -Be 0
        $tokens = $null
        $errors = $null
        $null = [System.Management.Automation.Language.Parser]::ParseFile($script:SetupPath, [ref]$tokens, [ref]$errors)
        @($errors).Count | Should -Be 0
        $text = [System.IO.File]::ReadAllText($script:SetupPath)
        foreach ($section in @('Organization and defaults', 'Username', 'Locations', 'Licenses and groups', 'Departments', 'Options', 'JSON preview')) {
            $text | Should -Match ([regex]::Escape($section))
        }
        $text | Should -Match 'M365-Onboarding-GUI\.ps1.*-CheckConfig'
        $text | Should -Match '\[System\.IO\.File\]::Replace'
    }

    It 'loads the XAML and round-trips the sample configuration through -CheckConfig in ValidateOnly mode' {
        $output = & $script:HostExe -NoProfile -File $script:SetupPath -ValidateOnly -ConfigPath $script:SamplePath 2>&1
        $LASTEXITCODE | Should -Be 0
        $joined = ($output -join "`n")
        $joined | Should -Match 'XAML loaded \(\d+ named controls bound\)'
        $joined | Should -Match 'Config round-trip OK \(7 department\(s\), 4 location\(s\), 4 usage location\(s\), 5 license\(s\), 7 group\(s\)\)'
        $joined | Should -Match 'Main validation passed'
    }

    It 'round-trips single-item and empty arrays without corrupting JSON shape' {
        $config = Get-Content -LiteralPath $script:SamplePath -Raw | ConvertFrom-Json
        $config.departments = @($config.departments[0])
        $config.departments[0].jobTitles = @('Sole Title')
        $config.departments[0].defaultJobTitle = 'Sole Title'
        $config.departments[0].licenseKeys = @('m365-e3')
        $config.departments[0].groupKeys = @('all-staff')
        $config.licenses = @($config.licenses[0])
        $config.groups = @($config.groups[0])
        $config.locations = @($config.locations[0])
        $config.usageLocations = @($config.usageLocations[0])
        $config.username.formats = @($config.username.formats[0])
        $config.username.reserved = @('admin')
        $config.organization.allowedDomains = @('contoso.com')
        $config.defaults.departmentId = [string]$config.departments[0].id
        $config.defaults.locationId = [string]$config.locations[0].id
        $config.options.contractor.excludeGroupKeys = @()
        $config.options.contractor.extraGroupKeys = @()
        $config.options.copyAccess.excludeGroupKeys = @()
        $fixture = Join-Path $TestDrive 'single-item.config.json'
        [System.IO.File]::WriteAllText($fixture, ($config | ConvertTo-Json -Depth 20), [System.Text.UTF8Encoding]::new($false))

        $output = & $script:HostExe -NoProfile -File $script:SetupPath -ValidateOnly -ConfigPath $fixture 2>&1
        $LASTEXITCODE | Should -Be 0
        ($output -join "`n") | Should -Match 'Config round-trip OK \(1 department\(s\), 1 location\(s\), 1 usage location\(s\), 1 license\(s\), 1 group\(s\)\)'
    }

    It 'atomically writes new and existing config files without leaving temp files' {
        . Import-SetupFunctions -Names @('Write-SetupConfigFile')
        $folder = Join-Path $TestDrive 'writer'
        $newTarget = Join-Path $folder 'nested\onboarding.config.json'
        $written = Write-SetupConfigFile -TargetPath $newTarget -JsonText '{"value":1}'
        $written | Should -Be ([System.IO.Path]::GetFullPath($newTarget))
        [System.IO.File]::ReadAllText($newTarget) | Should -Be '{"value":1}'
        @(Get-ChildItem -LiteralPath (Split-Path -Parent $newTarget) -Filter '*.tmp').Count | Should -Be 0

        $existing = Join-Path $TestDrive 'existing.config.json'
        [System.IO.File]::WriteAllText($existing, '{"value":0}')
        Write-SetupConfigFile -TargetPath $existing -JsonText '{"value":2}' | Should -Be ([System.IO.Path]::GetFullPath($existing))
        [System.IO.File]::ReadAllText($existing) | Should -Be '{"value":2}'
        @(Get-ChildItem -LiteralPath $TestDrive -Filter '*.tmp').Count | Should -Be 0
    }

    It 'preserves empty and single-item arrays when converting parsed JSON to ordered data' {
        . Import-SetupFunctions -Names @('ConvertTo-OrderedData')
        $json = '{"licenses":[{"key":"only"}],"empty":[],"nested":{"items":["one"]},"pairs":[1,2]}'
        $model = ConvertTo-OrderedData ($json | ConvertFrom-Json)
        ($model['licenses'] -is [System.Collections.IList]) | Should -BeTrue
        ($model['empty'] -is [System.Collections.IList]) | Should -BeTrue
        ($model['nested'] -is [System.Collections.IDictionary]) | Should -BeTrue
        ($model['nested']['items'] -is [System.Collections.IList]) | Should -BeTrue
        @($model['licenses']).Count | Should -Be 1
        @($model['empty']).Count | Should -Be 0
        @($model['nested']['items']) | Should -Be @('one')
        @($model['pairs']).Count | Should -Be 2
        $roundTrip = ($model | ConvertTo-Json -Depth 8) | ConvertFrom-Json
        @($roundTrip.empty).Count | Should -Be 0
        @($roundTrip.licenses).Count | Should -Be 1
    }

    It 'fills missing sections from defaults without replacing existing values' {
        . Import-SetupFunctions -Names @('ConvertTo-OrderedData', 'Get-MapValue', 'Merge-DefaultKeys', 'Assert-MapSection', 'Assert-ListSection', 'Initialize-ModelDefaults')
        $defaults = [ordered]@{
            organization    = [ordered]@{ displayName = 'Default Org' }
            username        = [ordered]@{ maxLength = 64; formats = @(); reserved = @() }
            usageLocations  = @()
            locations       = @()
            licenses        = @()
            groups          = @()
            departments     = @()
            defaults        = [ordered]@{ accountEnabled = $true }
            requirements    = [ordered]@{ requireLocation = $true }
            password        = [ordered]@{ length = 16 }
            options         = [ordered]@{
                permissionProfile    = 'provisioning'
                contractor           = [ordered]@{ enabled = $true }
                temporaryAccessPass  = [ordered]@{ enabled = $true }
                lifecycle            = [ordered]@{ enabled = $true }
                retry                = [ordered]@{ maxAttempts = 4 }
                copyAccess           = [ordered]@{ enabled = $true }
                approval             = [ordered]@{ requireTicket = $false; webhook = [ordered]@{ enabled = $false } }
            }
            safety          = [ordered]@{ dryRunDefault = $true }
            logging         = [ordered]@{ writeJsonSummary = $true }
        }
        $model = ConvertTo-OrderedData ('{"username":{"maxLength":32,"formats":[{"id":"only"}]},"departments":[],"options":{"retry":{"maxAttempts":7}}}' | ConvertFrom-Json)
        Initialize-ModelDefaults -Model $model -Defaults $defaults
        $model['organization']['displayName'] | Should -Be 'Default Org'
        $model['username']['maxLength'] | Should -Be 32
        @($model['username']['formats']).Count | Should -Be 1
        @($model['username']['reserved']).Count | Should -Be 0
        @($model['departments']).Count | Should -Be 0
        $model['options']['retry']['maxAttempts'] | Should -Be 7
        $model['options']['approval']['webhook']['enabled'] | Should -BeFalse
    }

    It 'rejects a configuration whose fixed section has the wrong JSON shape' {
        . Import-SetupFunctions -Names @('ConvertTo-OrderedData', 'Get-MapValue', 'Merge-DefaultKeys', 'Assert-MapSection', 'Assert-ListSection', 'Initialize-ModelDefaults')
        $defaults = [ordered]@{
            organization = [ordered]@{}; username = [ordered]@{ collision = [ordered]@{}; formats = @(); reserved = @() }
            usageLocations = @(); locations = @(); licenses = @(); groups = @(); departments = @()
            defaults = [ordered]@{}; requirements = [ordered]@{}; password = [ordered]@{}; safety = [ordered]@{}; logging = [ordered]@{}
            options = [ordered]@{
                contractor = [ordered]@{}; temporaryAccessPass = [ordered]@{}; lifecycle = [ordered]@{}
                retry = [ordered]@{}; copyAccess = [ordered]@{}; approval = [ordered]@{ webhook = [ordered]@{} }
            }
        }
        $model = ConvertTo-OrderedData ('{"options":{"retry":[]}}' | ConvertFrom-Json)
        { Initialize-ModelDefaults -Model $model -Defaults $defaults } | Should -Throw '*options.retry*JSON object*'
    }
}

Describe 'v1.4.0 main window layout and result dialog copy action' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
        $script:MainText = [System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent $PSScriptRoot) 'M365-Onboarding-GUI.ps1'))
    }

    It 'wraps the New User and Restore tabs in vertical scroll viewers and opens taller' {
        $script:MainText | Should -Match '<ScrollViewer x:Name="NewUserScrollViewer"[^>]*VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled"'
        $script:MainText | Should -Match '<ScrollViewer x:Name="RestoreScrollViewer"[^>]*VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled"'
        $script:MainText | Should -Match 'Title="Microsoft 365 User Onboarding" Height="1280" Width="1520" MinHeight="640" MinWidth="1200"'
        $script:MainText | Should -Match "'NewUserScrollViewer', 'RestoreScrollViewer'"
    }

    It 'fits the opening window to the screen work area before showing it' {
        $script:MainText | Should -Match '\[System\.Windows\.SystemParameters\]::WorkArea'
        $script:MainText | Should -Match '\$targetWidth = \[Math\]::Min\(1520'
        $script:MainText | Should -Match '\$targetHeight = \[Math\]::Min\(1280'
        $script:MainText | Should -Match '\$script:Window\.MinHeight = \[Math\]::Min\(640, \$targetHeight\)'
    }

    It 'adds a Copy button before OK in the shared text dialog and copies its summary text' {
        $dialogStart = $script:MainText.IndexOf('function Show-OnboardTextDialog')
        $dialogEnd = $script:MainText.IndexOf('function Show-OnboardConfirmDialog', $dialogStart)
        $dialogStart | Should -BeGreaterThan 0
        $dialogEnd | Should -BeGreaterThan $dialogStart
        $dialog = $script:MainText.Substring($dialogStart, $dialogEnd - $dialogStart)
        $dialog | Should -Match '<Button x:Name="DlgCopy" Content="Copy"[^>]*>'
        $dialog | Should -Match '<Button x:Name="DlgOk" Content="OK"[^>]*>'
        $dialog.IndexOf('x:Name="DlgCopy"') | Should -BeLessThan $dialog.IndexOf('x:Name="DlgOk"')
        $dialog | Should -Match '\[System\.Windows\.Clipboard\]::SetText\(\[string\]\$tb\.Text\)'
        $dialog | Should -Match "if \(\`$copied\) \{ \`$btn\.Content = 'Copied' \} else \{ \`$btn\.Content = 'Copy failed' \}"
    }

    It 'routes creation and restore result summaries through the shared Copy-enabled dialog' {
        $script:MainText | Should -Match "Show-OnboardTextDialog -Title 'User created'"
        $script:MainText | Should -Match "Show-OnboardTextDialog -Title 'User created - action required'"
        $script:MainText | Should -Match "Show-OnboardTextDialog -Title 'Access restored'"
        $script:MainText | Should -Match "Show-OnboardTextDialog -Title 'Access restored - review warnings'"
    }
}

Describe 'v1.5.x setup.ps1 country search, tenant licences and defaults' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
        $script:RepoRoot = Split-Path -Parent $PSScriptRoot
        $script:SetupPath = Join-Path $script:RepoRoot 'setup.ps1'
        $script:SetupText = [System.IO.File]::ReadAllText($script:SetupPath)

        function Import-SetupFunctions {
            param([string[]]$Names)
            $tokens = $null
            $errors = $null
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:SetupPath, [ref]$tokens, [ref]$errors)
            foreach ($name in $Names) {
                $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $true)
                if ($fn) { . ([scriptblock]::Create($fn.Extent.Text)) }
            }
        }

        function Import-SetupCountryData {
            $tokens = $null
            $errors = $null
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:SetupPath, [ref]$tokens, [ref]$errors)
            foreach ($variable in @('$script:CountryData', '$script:Countries')) {
                $node = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq $variable }, $true) | Select-Object -First 1
                if (-not $node) { throw ('Could not find {0} in setup.ps1.' -f $variable) }
                Invoke-Expression $node.Extent.Text
            }
        }
    }

    It 'embeds the full ISO 3166-1 country list with searchable resolution and language helpers' {
        Import-SetupCountryData
        . Import-SetupFunctions -Names @('Get-CountryByCode', 'Find-CountryMatches', 'Resolve-CountryCode', 'Get-CountryLabel', 'Get-CountryLanguage')
        @($script:CountryData).Count | Should -Be 249
        @($script:Countries | ForEach-Object { $_.Code } | Select-Object -Unique).Count | Should -Be 249
        foreach ($c in @($script:Countries)) {
            $c.Code | Should -Match '^[A-Z]{2}$'
            $c.Label | Should -Be ('{0} - {1}' -f $c.Code, $c.Name)
            $c.Language | Should -Match '^[a-z]{2,3}(-[A-Za-z]{4})?-[A-Z]{2}$'
        }
        (Get-CountryByCode -Code 'gb').Name | Should -Be 'United Kingdom'
        (Resolve-CountryCode -Text 'United Kingdom') | Should -Be 'GB'
        (Resolve-CountryCode -Text 'GB - United Kingdom') | Should -Be 'GB'
        (Resolve-CountryCode -Text 'France') | Should -Be 'FR'
        (Resolve-CountryCode -Text 'zz') | Should -Be 'ZZ'
        (Resolve-CountryCode -Text 'Atlantis') | Should -Be 'Atlantis'
        (@(Find-CountryMatches -Query 'united k').Code -join ',') | Should -Be 'GB'
        (@(Find-CountryMatches -Query 'GB').Code -join ',') | Should -Be 'GB'
        @(Find-CountryMatches -Query '').Count | Should -Be 249
        @(Find-CountryMatches -Query 'uni').Count | Should -BeGreaterThan 1
        (Get-CountryLabel -Code 'US') | Should -Be 'US - United States'
        (Get-CountryLanguage -Code 'GB') | Should -Be 'en-GB'
        (Get-CountryLanguage -Code 'US') | Should -Be 'en-US'
        (Get-CountryLanguage -Code 'FR') | Should -Be 'fr-FR'
        (Get-CountryLanguage -Code 'DE') | Should -Be 'de-DE'
        (Get-CountryLanguage -Code 'CA') | Should -Be 'en-CA'
        (Get-CountryLanguage -Code 'JP') | Should -Be 'ja-JP'
        (Get-CountryLanguage -Code 'BR') | Should -Be 'pt-BR'
        (Get-CountryLanguage -Code 'ZZ') | Should -Be ''
    }

    It 'aggregates subscribed SKUs into Total, Assigned and Available rows and flags exhausted pools' {
        . Import-SetupFunctions -Names @('ConvertFrom-SetupSubscribedSkus')
        $raw = @(
            [pscustomobject]@{ skuId = 'sku-e3-a'; skuPartNumber = 'SPE_E3'; consumedUnits = 5; capabilityStatus = 'Enabled'; appliesTo = @('User'); prepaidUnits = [pscustomobject]@{ enabled = 5 } },
            [pscustomobject]@{ skuId = 'sku-e3-b'; skuPartNumber = 'spe_e3'; consumedUnits = 2; capabilityStatus = 'Enabled'; appliesTo = 'User'; prepaidUnits = [pscustomobject]@{ enabled = 5 } },
            [pscustomobject]@{ skuId = 'sku-e5'; skuPartNumber = 'SPE_E5'; consumedUnits = 4; capabilityStatus = 'Enabled'; appliesTo = 'User'; prepaidUnits = [pscustomobject]@{ enabled = 10 } },
            [pscustomobject]@{ skuId = 'sku-susp'; skuPartNumber = 'OLD_SKU'; consumedUnits = 0; capabilityStatus = 'Suspended'; appliesTo = 'User'; prepaidUnits = [pscustomobject]@{ enabled = 3 } },
            [pscustomobject]@{ skuId = 'sku-grp'; skuPartNumber = 'GROUP_SKU'; consumedUnits = 0; capabilityStatus = 'Enabled'; appliesTo = 'Group'; prepaidUnits = [pscustomobject]@{ enabled = 2 } }
        )
        $rows = @(ConvertFrom-SetupSubscribedSkus -Skus $raw)
        @($rows).Count | Should -Be 4
        $e3 = @($rows | Where-Object { $_.SkuPartNumber -eq 'SPE_E3' })[0]
        $e3.Total | Should -Be 10
        $e3.Assigned | Should -Be 7
        $e3.Available | Should -Be 3
        $e3.Exhausted | Should -BeFalse
        $e3.Assignable | Should -BeTrue
        @($e3.SkuIds).Count | Should -Be 2
        $e3.StatusText | Should -Be 'Available'

        $e5 = @($rows | Where-Object { $_.SkuPartNumber -eq 'SPE_E5' })[0]
        $e5.Total | Should -Be 10
        $e5.Assigned | Should -Be 4
        $e5.Available | Should -Be 6
        $e5.Exhausted | Should -BeFalse

        $susp = @($rows | Where-Object { $_.SkuPartNumber -eq 'OLD_SKU' })[0]
        $susp.Total | Should -Be 0
        $susp.Assignable | Should -BeFalse
        $susp.Exhausted | Should -BeFalse
        $susp.StatusText | Should -Be 'Not enabled'

        $grp = @($rows | Where-Object { $_.SkuPartNumber -eq 'GROUP_SKU' })[0]
        $grp.Assignable | Should -BeFalse
        $grp.StatusText | Should -Be 'Not for users'

        $zero = @(ConvertFrom-SetupSubscribedSkus -Skus @([pscustomobject]@{ skuId = 'z'; skuPartNumber = 'ZERO_SKU'; consumedUnits = 0; capabilityStatus = 'Enabled'; appliesTo = 'User'; prepaidUnits = [pscustomobject]@{ enabled = 0 } }))[0]
        $zero.Total | Should -Be 0
        $zero.Available | Should -Be 0
        $zero.Exhausted | Should -BeTrue
        $zero.StatusText | Should -Be 'Exhausted'
    }

    It 'adds, annotates and removes catalog licences from tenant inventory without breaking department defaults' {
        . Import-SetupFunctions -Names @('ConvertTo-OrderedData', 'Get-MapValue', 'Get-MapText', 'Get-MapArray', 'Find-SetupTenantRow', 'ConvertFrom-SetupSubscribedSkus', 'Add-SetupCatalogLicenseForTenantSku', 'Remove-SetupCatalogLicenseByKey', 'Get-SetupCatalogLicenseBySku', 'Get-SetupDepartmentLicenseOptions')
        $model = ConvertTo-OrderedData ('{"licenses":[{"key":"m365-e3","displayName":"Microsoft 365 E3","skuPartNumber":"SPE_E3","disabledPlans":[]}],"departments":[{"id":"it","licenseKeys":["m365-e3"]}]}' | ConvertFrom-Json)
        $inventory = @(ConvertFrom-SetupSubscribedSkus -Skus @(
                [pscustomobject]@{ skuId = 'sku-e3'; skuPartNumber = 'SPE_E3'; consumedUnits = 5; capabilityStatus = 'Enabled'; appliesTo = 'User'; prepaidUnits = [pscustomobject]@{ enabled = 5 } },
                [pscustomobject]@{ skuId = 'sku-e5'; skuPartNumber = 'SPE_E5'; consumedUnits = 4; capabilityStatus = 'Enabled'; appliesTo = 'User'; prepaidUnits = [pscustomobject]@{ enabled = 10 } }
            ))

        (Get-SetupCatalogLicenseBySku -Model $model -SkuPartNumber 'spe_e3')['key'] | Should -Be 'm365-e3'
        (Add-SetupCatalogLicenseForTenantSku -Model $model -SkuPartNumber 'spe_e3') | Should -Be 'm365-e3'
        @($model['licenses']).Count | Should -Be 1
        (Add-SetupCatalogLicenseForTenantSku -Model $model -SkuPartNumber 'SPE_E5') | Should -Be 'spe_e5'
        (Add-SetupCatalogLicenseForTenantSku -Model $model -SkuPartNumber 'SPE_E5') | Should -Be 'spe_e5'
        (Add-SetupCatalogLicenseForTenantSku -Model $model -SkuPartNumber 'TEAMS_EXPLORATORY') | Should -Be 'teams_exploratory'
        @($model['licenses']).Count | Should -Be 3

        $options = @(Get-SetupDepartmentLicenseOptions -Model $model -Inventory $inventory)
        $e3Opt = @($options | Where-Object { $_.Key -eq 'm365-e3' })[0]
        $e3Opt.Exhausted | Should -BeTrue
        $e3Opt.Label | Should -Match 'EXHAUSTED \(0/5 available\)'
        $e5Opt = @($options | Where-Object { $_.Key -eq 'spe_e5' })[0]
        $e5Opt.Exhausted | Should -BeFalse
        $e5Opt.Label | Should -Match '6/10 available'
        $teamsOpt = @($options | Where-Object { $_.Key -eq 'teams_exploratory' })[0]
        $teamsOpt.Label | Should -Match 'not in tenant'

        $blocked = Remove-SetupCatalogLicenseByKey -Model $model -Key 'm365-e3'
        $blocked.Removed | Should -BeFalse
        $blocked.Reason | Should -Match 'department "it"'
        (Get-SetupCatalogLicenseBySku -Model $model -SkuPartNumber 'SPE_E3') | Should -Not -BeNullOrEmpty
        (Remove-SetupCatalogLicenseByKey -Model $model -Key 'spe_e5').Removed | Should -BeTrue
        (Get-SetupCatalogLicenseBySku -Model $model -SkuPartNumber 'SPE_E5') | Should -BeNullOrEmpty
        (Remove-SetupCatalogLicenseByKey -Model $model -Key 'missing').Removed | Should -BeFalse
    }

    It 'reads tenant licences through the setup Graph wrapper with read-only Organization.Read.All and paging' {
        $script:SetupText | Should -Match "'Organization\.Read\.All'"
        $script:SetupText | Should -Not -Match 'ReadWrite\.All'
        $script:SetupText | Should -Match ([regex]::Escape('/subscribedSkus?$select=id,skuId,skuPartNumber,appliesTo,consumedUnits,capabilityStatus,prepaidUnits'))
        @([regex]::Matches($script:SetupText, 'Invoke-MgGraphRequest')).Count | Should -Be 1
        $script:SetupText | Should -Match 'function Invoke-OnboardGraphRequest'
        $script:SetupText | Should -Match 'function Get-SetupTenantLicenseInventory'

        . Import-SetupFunctions -Names @('Get-SetupGraphCollection')
        $script:RequestedUris = @()
        function Invoke-OnboardGraphRequest {
            param([string]$Method, [string]$Uri, [string]$OutputType)
            $script:RequestedUris += $Uri
            if ($Uri -like '*page=2*') {
                return [pscustomobject]@{ value = @([pscustomobject]@{ skuPartNumber = 'B' }); '@odata.nextLink' = $null }
            }
            return [pscustomobject]@{ value = @([pscustomobject]@{ skuPartNumber = 'A' }); '@odata.nextLink' = 'https://graph.microsoft.com/v1.0/subscribedSkus?page=2' }
        }
        $all = @(Get-SetupGraphCollection -Uri '/subscribedSkus')
        @($all).Count | Should -Be 2
        @($all | ForEach-Object { $_.skuPartNumber }) -join ',' | Should -Be 'A,B'
        @($script:RequestedUris).Count | Should -Be 2
        $script:RequestedUris[0] | Should -Be '/subscribedSkus'
        $script:RequestedUris[1] | Should -Be 'https://graph.microsoft.com/v1.0/subscribedSkus?page=2'
    }

    It 'keeps organization names with apostrophes and trailing text exact through JSON round-trip' {
        . Import-SetupFunctions -Names @('ConvertTo-OrderedData', 'Get-JsonFromModel')
        $json = '{"organization":{"displayName":"Chris Munn''s Labs","companyName":"Chris Munn''s Labs"}}'
        $script:Model = ConvertTo-OrderedData ($json | ConvertFrom-Json)
        $out = Get-JsonFromModel | ConvertFrom-Json
        $out.organization.displayName | Should -Be "Chris Munn's Labs"
        $out.organization.companyName | Should -Be "Chris Munn's Labs"
        $script:SetupText | Should -Match '<TextBox x:Name="OrgDisplayName"[^>]*MaxLength="0"'
        $script:SetupText | Should -Match '<TextBox x:Name="OrgCompanyName"[^>]*MaxLength="0"'
    }

    It 'uses searchable country pickers and checkbox panels with selection-preserving list refreshes' {
        $script:SetupText | Should -Match '<ComboBox x:Name="OrgDefaultUsageLocation"[^>]*DisplayMemberPath="Label"[^>]*SelectedValuePath="Code"[^>]*IsEditable="True"'
        $script:SetupText | Should -Match '<ComboBox x:Name="LocUsageInput"[^>]*DisplayMemberPath="Label"[^>]*SelectedValuePath="Code"[^>]*IsEditable="True"'
        $script:SetupText | Should -Match '<ComboBox x:Name="UsageCountryCombo"[^>]*DisplayMemberPath="Label"[^>]*SelectedValuePath="Code"[^>]*IsEditable="True"'
        $script:SetupText | Should -Not -Match 'UsageCodeInput|UsageNameInput'
        $script:SetupText | Should -Match '<StackPanel x:Name="DeptLicenseKeysPanel"'
        $script:SetupText | Should -Match '<StackPanel x:Name="DeptGroupKeysPanel"'
        $script:SetupText | Should -Not -Match 'DeptLicenseKeysList|DeptGroupKeysList'
        $script:SetupText | Should -Match '\$prevDeptId = \[string\]\$script:DefaultsDepartmentCombo\.SelectedValue'
        $script:SetupText | Should -Match '\$script:DefaultsDepartmentCombo\.SelectedValue = \$prevDeptId'
        $script:SetupText | Should -Match '\$script:DeptLicenseKeysPanel\.Children\.Clear\(\)'
    }

    It 'updates the default and location language when a country is selected' {
        $script:SetupText | Should -Match 'function Get-CountryLanguage'
        $script:SetupText | Should -Match 'function Set-CountryLanguageTarget'
        $script:SetupText | Should -Match '\$target\.Text = \$language'
        $script:SetupText | Should -Match 'Initialize-CountryCombo -Combo \$script:OrgDefaultUsageLocation -LanguageTarget \$script:OrgDefaultLanguage'
        $script:SetupText | Should -Match 'Initialize-CountryCombo -Combo \$script:LocUsageInput -LanguageTarget \$script:LocLanguageInput'
        $script:SetupText | Should -Match 'Set-CountryLanguageTarget -Combo \$sender -Code \$selectedCode'
        $script:SetupText | Should -Match 'Set-CountryLanguageTarget -Combo \$sender -Code \$changedCode'
        $script:SetupText | Should -Match 'if \(\[string\]\$c\.Code -ine \$oldCode\) \{ \$changedCode = \[string\]\$c\.Code \}'

        Import-SetupCountryData
        . Import-SetupFunctions -Names @('Get-CountryByCode', 'Get-CountryLanguage')
        (Get-CountryLanguage -Code 'GB') | Should -Be 'en-GB'
        (Get-CountryLanguage -Code 'AU') | Should -Be 'en-AU'
        (Get-CountryLanguage -Code 'CA') | Should -Be 'en-CA'
        (Get-CountryLanguage -Code 'IE') | Should -Be 'en-IE'
        (Get-CountryLanguage -Code 'NZ') | Should -Be 'en-NZ'
    }

    It 'adds valid unique usage locations and applies country changes immediately' {
        $script:SetupText | Should -Match 'function Get-SetupNextUsageLocationCountry'
        $script:SetupText | Should -Match 'function Update-SetupSelectedUsageLocation'
        $script:SetupText | Should -Match '\$nextCountry = Get-SetupNextUsageLocationCountry -Model \$script:Model'
        $script:SetupText | Should -Match 'code = \[string\]\$nextCountry\.Code; name = \[string\]\$nextCountry\.Name'
        $script:SetupText | Should -Not -Match "items \+= \[ordered\]@\{ code = ''; name = ''"
        $script:SetupText | Should -Match '\$script:UsageCountryCombo\.Add_SelectionChanged\(\{'
        $script:SetupText | Should -Match '\$script:UsageCountryCombo\.Add_LostFocus\(\{'
        $script:SetupText | Should -Match 'Set-CountryComboCode -Combo \$script:UsageCountryCombo -Code \$code'

        Import-SetupCountryData
        . Import-SetupFunctions -Names @('Get-MapValue', 'Get-MapText', 'Get-CountryByCode', 'Get-SetupNextUsageLocationCountry')
        $none = Get-SetupNextUsageLocationCountry -Model ([ordered]@{ usageLocations = @() })
        $none.Code | Should -Be 'US'
        $some = Get-SetupNextUsageLocationCountry -Model ([ordered]@{ usageLocations = @([ordered]@{ code = 'US' }, [ordered]@{ code = 'GB' }) })
        $some.Code | Should -Be 'CA'
        $sample = @('US', 'GB', 'CA', 'DE', 'ZA', 'IT')
        $model = [ordered]@{ usageLocations = @($sample | ForEach-Object { [ordered]@{ code = $_ } }) }
        $next = Get-SetupNextUsageLocationCountry -Model $model
        $next.Code | Should -Not -BeNullOrEmpty
        $sample | Should -Not -Contain $next.Code
        (Get-CountryByCode -Code $next.Code).Name | Should -Be $next.Name
    }

    It 'sizes editor buttons to their content instead of fixed widths' {
        $buttons = @([regex]::Matches($script:SetupText, '<Button\b[^>]*>'))
        $buttons.Count | Should -Be 27
        foreach ($b in $buttons) {
            $tag = $b.Value
            $tag | Should -Not -Match '\sWidth="'
            $tag | Should -Match '\sMinWidth="\d+"'
        }
        $script:SetupText | Should -Match '<Button x:Name="TenantLicensesButton" Content="Load tenant licences"[^>]*MinWidth="170"'
        $script:SetupText | Should -Match '<Button x:Name="DeptUpdateButton" Content="Apply changes to selected department"[^>]*MinWidth="250"'
        $script:SetupText | Should -Match '<Button Grid\.Column="2" x:Name="FooterSaveButton" Content="Save configuration"[^>]*MinWidth="160"'
    }
}
