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
        $dialogStart = $script:SetupText.IndexOf('function Show-SetupValidationDialog')
        $dialogStart | Should -BeGreaterThan 0
        $editorUi = $script:SetupText.Substring(0, $dialogStart)
        $buttons = @([regex]::Matches($editorUi, '<Button\b[^>]*>'))
        $buttons.Count | Should -Be 27
        foreach ($b in $buttons) {
            $tag = $b.Value
            $tag | Should -Not -Match '\sWidth="'
            $tag | Should -Match '\sMinWidth="\d+"'
        }
        $dialogButtons = @([regex]::Matches($script:SetupText.Substring($dialogStart), '<Button\b[^>]*>'))
        $dialogButtons.Count | Should -Be 3
        foreach ($b in $dialogButtons) {
            $tag = $b.Value
            $tag | Should -Not -Match '\sWidth="'
            $tag | Should -Match '\sMinWidth="\d+"'
        }
        $script:SetupText | Should -Match '<Button x:Name="TenantLicensesButton" Content="Load tenant licences"[^>]*MinWidth="170"'
        $script:SetupText | Should -Match '<Button x:Name="DeptUpdateButton" Content="Apply changes to selected department"[^>]*MinWidth="250"'
        $script:SetupText | Should -Match '<Button Grid\.Column="2" x:Name="FooterSaveButton" Content="Save configuration"[^>]*MinWidth="160"'
    }
}

Describe 'v1.6.0 setup.ps1 editor safeguards' {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'Common.ps1')
        $script:RepoRoot = Split-Path -Parent $PSScriptRoot
        $script:SetupPath = Join-Path $script:RepoRoot 'setup.ps1'
        $script:SamplePath = Join-Path $script:RepoRoot 'onboarding.config.json'
        $script:HostExe = (Get-Process -Id $PID).Path
        $script:SetupText = [System.IO.File]::ReadAllText($script:SetupPath)
        Add-Type -AssemblyName PresentationCore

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

    It 'generates unique placeholder ids and names for list adds' {
        . Import-SetupFunctions -Names @('Get-SetupUniqueValue')
        (Get-SetupUniqueValue -Existing @() -Base 'new-location') | Should -Be 'new-location'
        (Get-SetupUniqueValue -Existing @('new-location') -Base 'new-location') | Should -Be 'new-location-2'
        (Get-SetupUniqueValue -Existing @('NEW-LOCATION', 'new-location-2') -Base 'new-location') | Should -Be 'new-location-3'
        (Get-SetupUniqueValue -Existing @('New department') -Base 'New department' -Separator ' ') | Should -Be 'New department 2'
        (Get-SetupUniqueValue -Existing @('New department', 'New department 2') -Base 'New department' -Separator ' ') | Should -Be 'New department 3'

        @([regex]::Matches($script:SetupText, 'Get-SetupUniqueValue -Existing')).Count | Should -Be 7
        foreach ($button in @('FormatAddButton', 'LocationAddButton', 'LicenseAddButton', 'GroupAddButton', 'DeptAddButton')) {
            $marker = '$script:{0}.Add_Click' -f $button
            $start = $script:SetupText.IndexOf($marker)
            $start | Should -BeGreaterThan 0
            $end = $script:SetupText.IndexOf('.Add_Click', ($start + $marker.Length))
            $block = $script:SetupText.Substring($start, $end - $start)
            $block | Should -Match 'Get-SetupUniqueValue'
        }
    }

    It 'keeps only one default usage location and labels the default row' {
        . Import-SetupFunctions -Names @('Set-SetupUsageDefaultFlag')
        $script:Model = [ordered]@{
            usageLocations = @(
                [ordered]@{ code = 'US'; name = 'United States'; default = $true },
                [ordered]@{ code = 'GB'; name = 'United Kingdom'; default = $false },
                [ordered]@{ code = 'CA'; name = 'Canada'; default = $false }
            )
        }
        Set-SetupUsageDefaultFlag -Index 2 -IsDefault $true
        @($script:Model['usageLocations'] | Where-Object { $_['default'] }).Count | Should -Be 1
        $script:Model['usageLocations'][2]['default'] | Should -BeTrue
        $script:Model['usageLocations'][0]['default'] | Should -BeFalse
        Set-SetupUsageDefaultFlag -Index 2 -IsDefault $false
        @($script:Model['usageLocations'] | Where-Object { $_['default'] }).Count | Should -Be 0

        $script:SetupText | Should -Match 'if \(Get-MapBool \$_ ''default'' \$false\) \{ '' \(default\)'' \} else \{ '''' \}'
        $script:SetupText | Should -Match '\$script:UsageDefaultCheck\.Add_Checked\(\{'
        $script:SetupText | Should -Match '\$script:UsageDefaultCheck\.Add_Unchecked\(\{'
        $script:SetupText | Should -Match 'Set-SetupUsageDefaultFlag -Index \$idx -IsDefault \$true'
    }

    It 'strips temporary paths and headers from validation output and parses errors and warnings' {
        . Import-SetupFunctions -Names @('Format-SetupValidationOutput', 'Get-SetupValidationMessages')
        $tempPath = Join-Path ([System.IO.Path]::GetTempPath()) 'onboarding_setup_deadbeef.json'
        $raw = @(
            ('Config INVALID: {0}' -f $tempPath),
            "ERROR: departments entry 'it' references unknown defaultLocationId 'missing'.",
            ('WARN: fallback path {0} was ignored' -f $tempPath),
            ''
        ) -join [Environment]::NewLine
        $clean = Format-SetupValidationOutput -Text $raw -TempPath $tempPath
        $clean | Should -Not -Match 'Config INVALID:'
        $clean | Should -Not -Match 'Config OK:'
        $clean | Should -Not -Match 'onboarding_setup_deadbeef'
        $clean | Should -Match 'WARN: fallback path'
        $clean | Should -Match "ERROR: departments entry 'it'"
        (Format-SetupValidationOutput -Text ('Config OK: {0}' -f $tempPath) -TempPath $tempPath) | Should -Be ''

        $errors = @(Get-SetupValidationMessages -Text $raw -Prefix 'ERROR:')
        $errors.Count | Should -Be 1
        $errors[0] | Should -Be "departments entry 'it' references unknown defaultLocationId 'missing'."
        $warnings = @(Get-SetupValidationMessages -Text $raw -Prefix 'WARN:')
        $warnings.Count | Should -Be 1
        $warnings[0] | Should -Match 'fallback path'
        $script:SetupText | Should -Match 'function Test-SetupConfigText'
        $script:SetupText | Should -Match 'Errors = \$errorMessages; Warnings = \$warningMessages; UsedTool = \$true'
    }

    It 'maps validation errors to the editor tab that owns the affected fields' {
        . Import-SetupFunctions -Names @('Get-SetupTabIndexForValidationError', 'Get-SetupTabName')
        (Get-SetupTabIndexForValidationError -Message "usageLocations entry has an invalid code 'XX'.") | Should -Be 2
        (Get-SetupTabIndexForValidationError -Message 'Each locations entry must be a JSON object.') | Should -Be 2
        (Get-SetupTabIndexForValidationError -Message "locations contains duplicate id 'hq'.") | Should -Be 2
        (Get-SetupTabIndexForValidationError -Message "username format id 'bad id' is invalid.") | Should -Be 1
        (Get-SetupTabIndexForValidationError -Message 'Each username.formats entry must be a JSON object.') | Should -Be 1
        (Get-SetupTabIndexForValidationError -Message "licenses contains duplicate key 'e3'.") | Should -Be 3
        (Get-SetupTabIndexForValidationError -Message 'Each groups entry must be a JSON object.') | Should -Be 3
        (Get-SetupTabIndexForValidationError -Message "departments entry 'it' references unknown defaultLocationId 'x'.") | Should -Be 4
        (Get-SetupTabIndexForValidationError -Message 'options.retry.maxAttempts must be an integer between 1 and 10.') | Should -Be 5
        (Get-SetupTabIndexForValidationError -Message 'organization.defaultDomain is required.') | Should -Be 0
        (Get-SetupTabIndexForValidationError -Message 'requirements.requireAtLeastOneGroup is true but the groups catalog is empty.') | Should -Be 0
        (Get-SetupTabIndexForValidationError -Message '') | Should -Be 0
        (Get-SetupTabName -Index 2) | Should -Be 'Locations'
        (Get-SetupTabName -Index 4) | Should -Be 'Departments'
    }

    It 'describes references and only-entry warnings for removal confirmations' {
        . Import-SetupFunctions -Names @('Get-MapValue', 'Get-MapText', 'Get-MapBool', 'Get-MapArray', 'Get-SetupRemovalDetails')
        $script:Model = [ordered]@{
            organization = [ordered]@{ defaultUsageLocation = 'GB' }
            defaults = [ordered]@{ locationId = 'hq'; departmentId = 'it' }
            username = [ordered]@{ formats = @([ordered]@{ id = 'flast'; enabled = $true }, [ordered]@{ id = 'f.last'; enabled = $false }) }
            usageLocations = @(
                [ordered]@{ code = 'US'; name = 'United States'; default = $true },
                [ordered]@{ code = 'GB'; name = 'United Kingdom'; default = $false }
            )
            locations = @(
                [ordered]@{ id = 'hq'; name = 'HQ'; usageLocation = 'GB' },
                [ordered]@{ id = 'remote'; name = 'Remote'; usageLocation = 'US' }
            )
            licenses = @([ordered]@{ key = 'e3'; skuPartNumber = 'SPE_E3' }, [ordered]@{ key = 'e5'; skuPartNumber = 'SPE_E5' })
            groups = @([ordered]@{ key = 'all'; displayName = 'All staff' }, [ordered]@{ key = 'contractors'; displayName = 'Contractors' })
            departments = @([ordered]@{ id = 'it'; defaultLocationId = 'hq'; licenseKeys = @('e3'); groupKeys = @('all') })
            options = [ordered]@{
                contractor = [ordered]@{ excludeGroupKeys = @('contractors'); extraGroupKeys = @() }
                copyAccess = [ordered]@{ excludeGroupKeys = @(); extraGroupKeys = @('all') }
            }
        }
        (Get-SetupRemovalDetails -Kind 'username format' -Index 0) | Should -Match 'only enabled username format'
        (Get-SetupRemovalDetails -Kind 'username format' -Index 1) | Should -Be ''
        (Get-SetupRemovalDetails -Kind 'usage location' -Index 0) | Should -Match 'marked as the default usage location'
        (Get-SetupRemovalDetails -Kind 'usage location' -Index 0) | Should -Match 'Used by location "remote"'
        (Get-SetupRemovalDetails -Kind 'usage location' -Index 1) | Should -Match 'organization default usage location'
        (Get-SetupRemovalDetails -Kind 'location' -Index 0) | Should -Match 'default location in Defaults'
        (Get-SetupRemovalDetails -Kind 'location' -Index 0) | Should -Match 'department "it"'
        (Get-SetupRemovalDetails -Kind 'license' -Index 0) | Should -Match 'default license by department "it"'
        (Get-SetupRemovalDetails -Kind 'license' -Index 1) | Should -Be ''
        (Get-SetupRemovalDetails -Kind 'group' -Index 0) | Should -Match 'options\.copyAccess\.extraGroupKeys'
        (Get-SetupRemovalDetails -Kind 'group' -Index 0) | Should -Match 'department "it"'
        (Get-SetupRemovalDetails -Kind 'group' -Index 1) | Should -Match 'options\.contractor\.excludeGroupKeys'
        (Get-SetupRemovalDetails -Kind 'department' -Index 0) | Should -Match 'default department in Defaults'

        $script:Model = [ordered]@{
            organization = [ordered]@{ defaultUsageLocation = 'US' }
            defaults = [ordered]@{ locationId = 'hq'; departmentId = 'it' }
            username = [ordered]@{ formats = @([ordered]@{ id = 'flast'; enabled = $true }) }
            usageLocations = @([ordered]@{ code = 'US'; name = 'United States'; default = $true })
            locations = @([ordered]@{ id = 'hq'; name = 'HQ'; usageLocation = 'US' })
            licenses = @(); groups = @()
            departments = @([ordered]@{ id = 'it'; defaultLocationId = 'hq'; licenseKeys = @(); groupKeys = @() })
            options = [ordered]@{ contractor = [ordered]@{}; copyAccess = [ordered]@{} }
        }
        (Get-SetupRemovalDetails -Kind 'usage location' -Index 0) | Should -Match 'At least one usage location is required'
        (Get-SetupRemovalDetails -Kind 'location' -Index 0) | Should -Match 'At least one location is required'
        (Get-SetupRemovalDetails -Kind 'department' -Index 0) | Should -Match 'At least one department is required'

        @([regex]::Matches($script:SetupText, 'Confirm-SetupRemoval -Kind')).Count | Should -Be 6
        $script:SetupText | Should -Match "Add_Click\(\{\s+Sync-AllEditors\s+\`$idx = \[int\]\`$script:FormatList\.SelectedIndex"
        $script:SetupText | Should -Match '\$answer = \[System\.Windows\.MessageBox\]::Show\(\$script:Window, \$text, ''Confirm removal'', ''YesNo'', ''Warning''\)'
    }

    It 'creates timestamped backups before overwriting an existing configuration' {
        . Import-SetupFunctions -Names @('Backup-SetupConfigFile')
        $target = Join-Path $TestDrive 'backup-test.config.json'
        (Backup-SetupConfigFile -TargetPath $target) | Should -Be ''
        [System.IO.File]::WriteAllText($target, '{"value":1}', [System.Text.UTF8Encoding]::new($false))
        $b1 = Backup-SetupConfigFile -TargetPath $target
        $b1 | Should -Not -BeNullOrEmpty
        Test-Path -LiteralPath $b1 | Should -BeTrue
        [System.IO.File]::ReadAllText($b1) | Should -Be '{"value":1}'
        (Split-Path -Leaf $b1) | Should -Match '^backup-test\.config\.json\.\d{8}-\d{6}(-\d+)?\.bak$'
        $b2 = Backup-SetupConfigFile -TargetPath $target
        $b2 | Should -Not -BeNullOrEmpty
        $b2 | Should -Not -Be $b1
        Test-Path -LiteralPath $b2 | Should -BeTrue
        [System.IO.File]::ReadAllText($target) | Should -Be '{"value":1}'

        $saveStart = $script:SetupText.IndexOf('function Save-SetupConfig {')
        $saveEnd = $script:SetupText.IndexOf('function Open-SetupConfigFile {')
        $saveBody = $script:SetupText.Substring($saveStart, $saveEnd - $saveStart)
        $saveBody.IndexOf('Backup-SetupConfigFile -TargetPath $TargetPath') | Should -BeGreaterThan 0
        $saveBody.IndexOf('Backup-SetupConfigFile -TargetPath $TargetPath') | Should -BeLessThan $saveBody.IndexOf('Write-SetupConfigFile -TargetPath $TargetPath')
        $saveBody | Should -Match 'Set-SetupDirtyState -Dirty \$false'
    }

    It 'tracks unsaved changes, prompts before close/reload/load, and shows the status indicator' {
        . Import-SetupFunctions -Names @('Set-SetupDirtyState', 'Update-SetupDirtyStateOnEdit', 'Confirm-SetupUnsavedChanges')
        $script:SuppressDirtyTracking = $false
        $script:SuppressCountryFilter = $false
        $script:IsLoadingLists = $false
        $script:SetupStatusText = $null
        $script:DirtyStateText = [pscustomobject]@{ Text = ''; Foreground = $null }
        $script:Model = [ordered]@{}
        $script:HasUnsavedChanges = $false
        Set-SetupDirtyState -Dirty $false
        $script:DirtyStateText.Text | Should -Be 'No unsaved changes'
        ($script:DirtyStateText.Foreground -eq [System.Windows.Media.Brushes]::ForestGreen) | Should -BeTrue
        $script:SuppressDirtyTracking = $true
        Update-SetupDirtyStateOnEdit
        $script:HasUnsavedChanges | Should -BeFalse
        $script:SuppressDirtyTracking = $false
        Update-SetupDirtyStateOnEdit
        $script:HasUnsavedChanges | Should -BeTrue
        $script:DirtyStateText.Text | Should -Be 'Unsaved changes'
        ($script:DirtyStateText.Foreground -eq [System.Windows.Media.Brushes]::DarkGoldenrod) | Should -BeTrue
        Set-SetupDirtyState -Dirty $false
        $script:HasUnsavedChanges = $false
        (Confirm-SetupUnsavedChanges -Action 'testing') | Should -BeTrue

        $script:SetupText | Should -Match '<TextBlock x:Name="DirtyStateText"[^>]*Text="No unsaved changes"'
        $script:SetupText | Should -Match '\[System\.Windows\.Controls\.Primitives\.TextBoxBase\]::TextChangedEvent'
        $script:SetupText | Should -Match '\[System\.Windows\.Controls\.Primitives\.Selector\]::SelectionChangedEvent'
        $script:SetupText | Should -Match '\[System\.Windows\.Controls\.Primitives\.ToggleButton\]::CheckedEvent'
        $script:SetupText | Should -Match '\[System\.Windows\.Controls\.Primitives\.ToggleButton\]::UncheckedEvent'
        $script:SetupText | Should -Match '\$script:Window\.Add_Closing\(\{'
        $script:SetupText | Should -Match '\$script:FooterReloadButton\.Add_Click\(\{\s+if \(-not \(Confirm-SetupUnsavedChanges -Action ''reloading the configuration''\)\) \{ return \}'
        $script:SetupText | Should -Match 'if \(-not \(Confirm-SetupUnsavedChanges -Action \(''opening \{0\}'' -f \[System\.IO\.Path\]::GetFileName\(\$chosenPath\)\)\)\) \{ return \}'
        $script:SetupText | Should -Match '\$answer = \[System\.Windows\.MessageBox\]::Show\(\$script:Window, \$text, ''Unsaved changes'', ''YesNoCancel'', ''Warning''\)'
        $script:SetupText | Should -Match '\$script:SuppressDirtyTracking = \$prevSuppress'
    }

    It 'shows validation results in a Copy-enabled dialog and selects the tab for the first error' {
        $dialogStart = $script:SetupText.IndexOf('function Show-SetupValidationDialog')
        $dialogEnd = $script:SetupText.IndexOf('function Test-SetupConfigText', $dialogStart)
        $dialogStart | Should -BeGreaterThan 0
        $dialogEnd | Should -BeGreaterThan $dialogStart
        $dialog = $script:SetupText.Substring($dialogStart, $dialogEnd - $dialogStart)
        $dialog | Should -Match '<Button x:Name="SetupDialogCopy" Content="Copy"'
        $dialog | Should -Match '<Button x:Name="SetupDialogExtra" Content="Save anyway"'
        $dialog | Should -Match '<Button x:Name="SetupDialogOk" Content="OK"'
        $dialog | Should -Match '\[System\.Windows\.Clipboard\]::SetText\(\[string\]\$script:SetupActiveDialogText\.Text\)'
        $dialog | Should -Match '\$sender\.Content = ''Copied'''
        $dialog | Should -Match '\$sender\.Content = ''Copy failed'''
        $dialog | Should -Match 'if \(\$ShowSaveAnyway\)'
        $dialog.IndexOf('x:Name="SetupDialogCopy"') | Should -BeLessThan $dialog.IndexOf('x:Name="SetupDialogOk"')

        $script:SetupText | Should -Match 'Select-SetupTabForValidationErrors -Check \$check'
        @([regex]::Matches($script:SetupText, 'Select-SetupTabForValidationErrors -Check \$check')).Count | Should -Be 2
        $script:SetupText | Should -Match '\$proceed = \[bool\]\(Show-SetupValidationDialog -Title ''Configuration validation failed''[^\r\n]*-ShowSaveAnyway\)'
        $script:SetupText | Should -Match 'Show-SetupValidationDialog -Title ''Configuration valid'''
        $script:SetupText | Should -Match 'Show-SetupValidationDialog -Title ''Configuration invalid'''
        $script:SetupText | Should -Match 'Get-SetupCurrentJson'
        $script:SetupText | Should -Match '\$script:SetupTabs\.SelectedIndex = \$idx'
    }

    It 'returns sanitized validation output from -ValidateOnly without a temp path' {
        $config = Get-Content -LiteralPath $script:SamplePath -Raw | ConvertFrom-Json
        $config.organization.defaultDomain = 'not a valid domain'
        $fixture = Join-Path $TestDrive 'invalid-setup-validateonly.config.json'
        [System.IO.File]::WriteAllText($fixture, ($config | ConvertTo-Json -Depth 20), [System.Text.UTF8Encoding]::new($false))
        $output = & $script:HostExe -NoProfile -File $script:SetupPath -ValidateOnly -ConfigPath $fixture 2>&1
        $LASTEXITCODE | Should -Not -Be 0
        $joined = ($output -join "`n")
        $joined | Should -Match 'Setup ValidateOnly failed'
        $joined | Should -Match 'ERROR: organization\.defaultDomain'
        $joined | Should -Not -Match 'Config INVALID:'
        $joined | Should -Not -Match 'onboarding_setup_'
        $joined | Should -Not -Match 'AppData\\Local\\Temp'
    }
}
