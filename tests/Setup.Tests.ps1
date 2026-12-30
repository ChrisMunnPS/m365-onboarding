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
