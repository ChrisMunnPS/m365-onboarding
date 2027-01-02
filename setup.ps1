#Requires -Version 5.1
<#
.SYNOPSIS
    WPF configuration editor for the Microsoft 365 User Onboarding tool (onboarding.config.json).

.DESCRIPTION
    Loads an existing onboarding.config.json (or starts from built-in defaults when the file is
    missing), lets an administrator edit the common configuration sections in a form and saves
    the result as JSON. When M365-Onboarding-GUI.ps1 is present beside this script, the JSON is
    validated with its -CheckConfig mode before it overwrites the target file.

    Sections covered: organization, defaults, requirements, password policy, logging, safety,
    username formats/collision/reserved names, usage locations, locations, license catalog,
    group catalog, departments, permission profile and all options blocks (contractor,
    Temporary Access Pass, lifecycle, retry, copy access, approval/webhook).

.PARAMETER ConfigPath
    Path to the configuration file to edit. Defaults to onboarding.config.json beside this script.

.PARAMETER ValidateOnly
    Loads the XAML, verifies every named control and exits without showing the window. For build
    validation and tests.

.EXAMPLE
    pwsh -STA -File .\setup.ps1

.EXAMPLE
    powershell.exe -STA -File .\setup.ps1 -ConfigPath .\onboarding.config.json
#>

[CmdletBinding()]
param(
    [string]$ConfigPath,
    [switch]$ValidateOnly
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase

if ([string]::IsNullOrWhiteSpace($ConfigPath)) {
    $ConfigPath = Join-Path $PSScriptRoot 'onboarding.config.json'
}

$defaultConfigJson = @'
{
  "schemaVersion": "1.0",
  "organization": {
    "displayName": "Contoso Ltd",
    "companyName": "Contoso Ltd",
    "defaultDomain": "contoso.com",
    "allowedDomains": ["contoso.com", "contoso.onmicrosoft.com"],
    "defaultUsageLocation": "US",
    "defaultLanguage": "en-US",
    "logoPath": ""
  },
  "username": {
    "maxLength": 64,
    "lowercase": true,
    "stripDiacritics": true,
    "formats": [
      { "id": "flast", "label": "First initial + last name (jdoe)", "pattern": "{f}{last}", "enabled": true },
      { "id": "first.last", "label": "First name + dot + last name (john.doe)", "pattern": "{first}.{last}", "enabled": true },
      { "id": "firstl", "label": "First name + last initial (johnd)", "pattern": "{first}{l}", "enabled": true }
    ],
    "collision": { "maxAttempts": 25, "suffixStart": 1 },
    "reserved": ["admin", "administrator", "root", "support", "helpdesk", "it", "hr", "finance", "sales", "noreply", "no-reply", "postmaster", "hostmaster", "webmaster", "abuse", "security", "privacy", "legal", "billing", "info", "contact", "office"]
  },
  "usageLocations": [
    { "code": "US", "name": "United States", "default": true },
    { "code": "GB", "name": "United Kingdom", "default": false }
  ],
  "locations": [
    {
      "id": "hq-nyc",
      "name": "New York HQ",
      "usageLocation": "US",
      "office": "New York HQ",
      "companyName": "Contoso Ltd",
      "streetAddress": "1 Contoso Way",
      "city": "New York",
      "state": "NY",
      "postalCode": "10001",
      "country": "United States",
      "phone": "+1 212 555 0100",
      "preferredLanguage": "en-US"
    }
  ],
  "licenses": [
    { "key": "m365-e3", "displayName": "Microsoft 365 E3", "skuPartNumber": "SPE_E3", "disabledPlans": [] }
  ],
  "groups": [
    { "key": "all-staff", "displayName": "All Staff", "id": "" }
  ],
  "departments": [
    {
      "id": "it",
      "name": "Information Technology",
      "defaultLocationId": "hq-nyc",
      "jobTitles": ["IT Support Technician", "Systems Administrator"],
      "defaultJobTitle": "IT Support Technician",
      "licenseKeys": ["m365-e3"],
      "groupKeys": ["all-staff"]
    }
  ],
  "defaults": { "departmentId": "it", "locationId": "hq-nyc", "accountEnabled": true },
  "requirements": {
    "requireDepartment": true,
    "requireLocation": true,
    "requireJobTitle": true,
    "requireManager": false,
    "requireLicense": true,
    "requireAtLeastOneGroup": true
  },
  "password": {
    "length": 16,
    "style": "memorable",
    "wordCount": 4,
    "separator": "-",
    "requireChangeNextSignIn": true
  },
  "options": {
    "permissionProfile": "provisioning",
    "hideGroupAssignedLicenses": false,
    "contractor": { "enabled": true, "excludeGroupKeys": ["all-staff"], "extraGroupKeys": [] },
    "temporaryAccessPass": { "enabled": true, "defaultLifetimeMinutes": 60, "defaultOneTimeUse": true },
    "lifecycle": { "enabled": true },
    "retry": { "maxAttempts": 4, "baseDelayMs": 500, "maxDelayMs": 30000 },
    "copyAccess": { "enabled": true, "excludeGroupKeys": [] },
    "approval": {
      "requireTicket": false,
      "webhook": {
        "enabled": false,
        "url": "",
        "timeoutSeconds": 10,
        "blockOnFailure": false,
        "includePlan": true
      }
    }
  },
  "safety": {
    "dryRunDefault": true,
    "requireTypedConfirmation": true,
    "maxCreatesPerSession": 10
  },
  "logging": { "writeJsonSummary": true }
}
'@

$mainXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Microsoft 365 Onboarding - Configuration Setup" Height="840" Width="1240" MinHeight="640" MinWidth="1020"
        WindowStartupLocation="CenterScreen" Background="#F1F4F8" FontFamily="Segoe UI" FontSize="13"
        UseLayoutRounding="True" TextOptions.TextFormattingMode="Display">
  <Window.Resources>
    <Style x:Key="Card" TargetType="Border">
      <Setter Property="Background" Value="#FFFFFF"/>
      <Setter Property="BorderBrush" Value="#DCE3EB"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="CornerRadius" Value="8"/>
      <Setter Property="Padding" Value="14,12"/>
      <Setter Property="Margin" Value="0,0,0,10"/>
    </Style>
    <Style x:Key="Btn" TargetType="Button">
      <Setter Property="Height" Value="32"/>
      <Setter Property="Padding" Value="12,0"/>
      <Setter Property="Background" Value="#FFFFFF"/>
      <Setter Property="Foreground" Value="#1F2D3D"/>
      <Setter Property="BorderBrush" Value="#C7D2DE"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}"
                    BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" SnapsToDevicePixels="True">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" Margin="{TemplateBinding Padding}"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Opacity" Value="0.86"/></Trigger>
              <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bd" Property="Opacity" Value="0.72"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Bd" Property="Opacity" Value="0.42"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="BtnPrimary" TargetType="Button" BasedOn="{StaticResource Btn}">
      <Setter Property="Background" Value="#1B5E9E"/>
      <Setter Property="BorderBrush" Value="#1B5E9E"/>
      <Setter Property="Foreground" Value="#FFFFFF"/>
    </Style>
    <Style x:Key="Tb" TargetType="TextBox">
      <Setter Property="Height" Value="28"/>
      <Setter Property="Padding" Value="7,4"/>
      <Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="BorderBrush" Value="#C7D2DE"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Background" Value="#FFFFFF"/>
      <Setter Property="Foreground" Value="#1F2D3D"/>
    </Style>
    <Style x:Key="MultiTb" TargetType="TextBox">
      <Setter Property="Padding" Value="7,5"/>
      <Setter Property="BorderBrush" Value="#C7D2DE"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Background" Value="#FFFFFF"/>
      <Setter Property="Foreground" Value="#1F2D3D"/>
      <Setter Property="AcceptsReturn" Value="True"/>
      <Setter Property="TextWrapping" Value="Wrap"/>
      <Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
    </Style>
    <Style x:Key="Combo" TargetType="ComboBox">
      <Setter Property="Height" Value="28"/>
      <Setter Property="Padding" Value="6,2"/>
      <Setter Property="BorderBrush" Value="#C7D2DE"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Background" Value="#FFFFFF"/>
    </Style>
    <Style x:Key="Label" TargetType="TextBlock">
      <Setter Property="FontSize" Value="11"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Foreground" Value="#475569"/>
      <Setter Property="Margin" Value="0,7,0,2"/>
    </Style>
    <Style x:Key="Head" TargetType="TextBlock">
      <Setter Property="FontSize" Value="13.5"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Foreground" Value="#17324D"/>
      <Setter Property="Margin" Value="0,0,0,4"/>
    </Style>
    <Style x:Key="Hint" TargetType="TextBlock">
      <Setter Property="FontSize" Value="10.5"/>
      <Setter Property="Foreground" Value="#64748B"/>
      <Setter Property="TextWrapping" Value="Wrap"/>
    </Style>
    <Style x:Key="Chk" TargetType="CheckBox">
      <Setter Property="Foreground" Value="#1F2D3D"/>
      <Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Margin" Value="0,5,14,0"/>
    </Style>
    <Style x:Key="Tab" TargetType="TabItem">
      <Setter Property="FontSize" Value="12.5"/>
      <Setter Property="Padding" Value="12,7"/>
    </Style>
    <Style x:Key="ListBoxStyle" TargetType="ListBox">
      <Setter Property="BorderBrush" Value="#C7D2DE"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Background" Value="#FBFCFE"/>
      <Setter Property="MinHeight" Value="140"/>
      <Setter Property="MaxHeight" Value="320"/>
    </Style>
  </Window.Resources>
  <Grid>
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>

    <Border Grid.Row="0" Background="#12263A" Padding="18,12">
      <Grid>
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="Auto"/>
        </Grid.ColumnDefinitions>
        <StackPanel Grid.Column="0">
          <TextBlock Text="Microsoft 365 Onboarding - Configuration Setup" Foreground="#FFFFFF" FontSize="18" FontWeight="SemiBold"/>
          <TextBlock x:Name="ConfigPathText" Text="Configuration: onboarding.config.json" Foreground="#A9C1D9" FontSize="11.5" Margin="0,3,0,0" TextTrimming="CharacterEllipsis"/>
        </StackPanel>
        <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center">
          <Button x:Name="LoadButton" Content="Load..." Style="{StaticResource Btn}" MinWidth="86" Margin="0,0,6,0"/>
          <Button x:Name="SaveButton" Content="Save" Style="{StaticResource BtnPrimary}" MinWidth="82" Margin="0,0,6,0"/>
          <Button x:Name="SaveAsButton" Content="Save as..." Style="{StaticResource Btn}" MinWidth="92" Margin="0,0,6,0"/>
          <Button x:Name="ValidateButton" Content="Validate" Style="{StaticResource Btn}" MinWidth="86"/>
        </StackPanel>
      </Grid>
    </Border>

    <Border Grid.Row="1" Background="#F8FAFC" BorderBrush="#DCE3EB" BorderThickness="0,0,0,1" Padding="14,7">
      <Grid>
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="Auto"/>
        </Grid.ColumnDefinitions>
        <TextBlock x:Name="SetupStatusText" Grid.Column="0" Style="{StaticResource Hint}" FontSize="11.5" VerticalAlignment="Center" Text="Ready."/>
        <TextBlock x:Name="DirtyStateText" Grid.Column="1" FontSize="11.5" FontWeight="SemiBold" Foreground="#15803D" Margin="12,0,0,0" VerticalAlignment="Center" Text="No unsaved changes"/>
      </Grid>
    </Border>

    <TabControl x:Name="SetupTabs" Grid.Row="2" Margin="12,10,12,0" Background="Transparent" BorderThickness="0" Padding="0">
      <TabItem Header="Organization and defaults" Style="{StaticResource Tab}">
        <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Margin="2,6,2,2" Padding="0,0,10,0">
          <Grid>
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="12"/>
              <ColumnDefinition Width="*"/>
            </Grid.ColumnDefinitions>
            <StackPanel Grid.Column="0">
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Organization" Style="{StaticResource Head}"/>
                  <TextBlock Text="Display name" Style="{StaticResource Label}"/>
                  <TextBox x:Name="OrgDisplayName" Style="{StaticResource Tb}" MaxLength="0"/>
                  <TextBlock Text="Company name" Style="{StaticResource Label}"/>
                  <TextBox x:Name="OrgCompanyName" Style="{StaticResource Tb}" MaxLength="0"/>
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0">
                      <TextBlock Text="Default domain" Style="{StaticResource Label}"/>
                      <TextBox x:Name="OrgDefaultDomain" Style="{StaticResource Tb}"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2">
                      <TextBlock Text="Default usage location (country)" Style="{StaticResource Label}"/>
                      <ComboBox x:Name="OrgDefaultUsageLocation" Style="{StaticResource Combo}" DisplayMemberPath="Label" SelectedValuePath="Code" IsEditable="True" IsTextSearchEnabled="False" StaysOpenOnEdit="True"/>
                    </StackPanel>
                  </Grid>
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0">
                      <TextBlock Text="Default language" Style="{StaticResource Label}"/>
                      <TextBox x:Name="OrgDefaultLanguage" Style="{StaticResource Tb}"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2">
                      <TextBlock Text="Logo path (optional)" Style="{StaticResource Label}"/>
                      <TextBox x:Name="OrgLogoPath" Style="{StaticResource Tb}"/>
                    </StackPanel>
                  </Grid>
                  <TextBlock Text="Allowed domains (one per line or comma separated)" Style="{StaticResource Label}"/>
                  <TextBox x:Name="OrgAllowedDomains" Style="{StaticResource MultiTb}" Height="72"/>
                </StackPanel>
              </Border>
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Defaults" Style="{StaticResource Head}"/>
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0">
                      <TextBlock Text="Default department" Style="{StaticResource Label}"/>
                      <ComboBox x:Name="DefaultsDepartmentCombo" Style="{StaticResource Combo}" DisplayMemberPath="Label" SelectedValuePath="Id"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2">
                      <TextBlock Text="Default location" Style="{StaticResource Label}"/>
                      <ComboBox x:Name="DefaultsLocationCombo" Style="{StaticResource Combo}" DisplayMemberPath="Label" SelectedValuePath="Id"/>
                    </StackPanel>
                  </Grid>
                  <CheckBox x:Name="DefaultsAccountEnabledCheck" Content="Create new accounts enabled by default" Style="{StaticResource Chk}"/>
                </StackPanel>
              </Border>
            </StackPanel>

            <StackPanel Grid.Column="2">
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Requirements" Style="{StaticResource Head}"/>
                  <UniformGrid Columns="2">
                    <CheckBox x:Name="ReqDepartmentCheck" Content="Require department" Style="{StaticResource Chk}"/>
                    <CheckBox x:Name="ReqLocationCheck" Content="Require location" Style="{StaticResource Chk}"/>
                    <CheckBox x:Name="ReqJobTitleCheck" Content="Require job title" Style="{StaticResource Chk}"/>
                    <CheckBox x:Name="ReqManagerCheck" Content="Require manager" Style="{StaticResource Chk}"/>
                    <CheckBox x:Name="ReqLicenseCheck" Content="Require at least one license" Style="{StaticResource Chk}"/>
                    <CheckBox x:Name="ReqGroupCheck" Content="Require at least one group" Style="{StaticResource Chk}"/>
                  </UniformGrid>
                </StackPanel>
              </Border>
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Password policy" Style="{StaticResource Head}"/>
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0">
                      <TextBlock Text="Length (12-64)" Style="{StaticResource Label}"/>
                      <TextBox x:Name="PasswordLengthInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2">
                      <TextBlock Text="Style" Style="{StaticResource Label}"/>
                      <ComboBox x:Name="PasswordStyleCombo" Style="{StaticResource Combo}"/>
                    </StackPanel>
                  </Grid>
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0">
                      <TextBlock Text="Word count (memorable)" Style="{StaticResource Label}"/>
                      <TextBox x:Name="PasswordWordCountInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2">
                      <TextBlock Text="Separator" Style="{StaticResource Label}"/>
                      <ComboBox x:Name="PasswordSeparatorCombo" Style="{StaticResource Combo}"/>
                    </StackPanel>
                  </Grid>
                  <CheckBox x:Name="PasswordRequireChangeCheck" Content="Require password change at first sign-in" Style="{StaticResource Chk}"/>
                </StackPanel>
              </Border>
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Safety and logging" Style="{StaticResource Head}"/>
                  <CheckBox x:Name="SafetyDryRunCheck" Content="Dry run enabled by default" Style="{StaticResource Chk}"/>
                  <CheckBox x:Name="SafetyTypedConfirmCheck" Content="Require typed UPN confirmation for live runs" Style="{StaticResource Chk}"/>
                  <TextBlock Text="Maximum live creations per session (0 = unlimited)" Style="{StaticResource Label}"/>
                  <TextBox x:Name="SafetyMaxCreatesInput" Style="{StaticResource Tb}" Width="120" HorizontalAlignment="Left"/>
                  <CheckBox x:Name="LoggingWriteJsonCheck" Content="Write JSON run summaries beside logs" Style="{StaticResource Chk}"/>
                </StackPanel>
              </Border>
            </StackPanel>
          </Grid>
        </ScrollViewer>
      </TabItem>

      <TabItem Header="Username" Style="{StaticResource Tab}">
        <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Margin="2,6,2,2" Padding="0,0,10,0">
          <Grid>
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="12"/>
              <ColumnDefinition Width="*"/>
            </Grid.ColumnDefinitions>
            <StackPanel Grid.Column="0">
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Username generation" Style="{StaticResource Head}"/>
                  <CheckBox x:Name="UsernameLowercaseCheck" Content="Lowercase generated usernames" Style="{StaticResource Chk}"/>
                  <CheckBox x:Name="UsernameStripDiacriticsCheck" Content="Strip diacritics/transliterate names" Style="{StaticResource Chk}"/>
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0">
                      <TextBlock Text="Max length" Style="{StaticResource Label}"/>
                      <TextBox x:Name="UsernameMaxLengthInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2">
                      <TextBlock Text="Collision attempts" Style="{StaticResource Label}"/>
                      <TextBox x:Name="CollisionMaxAttemptsInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                    <StackPanel Grid.Column="4">
                      <TextBlock Text="Suffix start" Style="{StaticResource Label}"/>
                      <TextBox x:Name="CollisionSuffixStartInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                  </Grid>
                </StackPanel>
              </Border>
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Reserved usernames (one per line or comma separated)" Style="{StaticResource Head}"/>
                  <TextBox x:Name="ReservedInput" Style="{StaticResource MultiTb}" Height="220"/>
                </StackPanel>
              </Border>
            </StackPanel>
            <StackPanel Grid.Column="2">
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Username formats" Style="{StaticResource Head}"/>
                  <TextBlock Style="{StaticResource Hint}" Text="Patterns use {first}, {last}, {f} (first initial) and {l} (last initial). Enabled formats are tried in list order."/>
                  <ListBox x:Name="FormatList" Style="{StaticResource ListBoxStyle}" Margin="0,6,0,0" Height="150"/>
                  <Grid Margin="0,8,0,0">
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0">
                      <TextBlock Text="Format id" Style="{StaticResource Label}"/>
                      <TextBox x:Name="FormatIdInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2">
                      <TextBlock Text="Pattern" Style="{StaticResource Label}"/>
                      <TextBox x:Name="FormatPatternInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                  </Grid>
                  <TextBlock Text="Label" Style="{StaticResource Label}"/>
                  <TextBox x:Name="FormatLabelInput" Style="{StaticResource Tb}"/>
                  <CheckBox x:Name="FormatEnabledCheck" Content="Enabled" Style="{StaticResource Chk}"/>
                  <StackPanel Orientation="Horizontal" Margin="0,6,0,0">
                    <Button x:Name="FormatAddButton" Content="Add" Style="{StaticResource Btn}" MinWidth="76" Margin="0,0,6,0"/>
                    <Button x:Name="FormatUpdateButton" Content="Update selected" Style="{StaticResource Btn}" MinWidth="126" Margin="0,0,6,0"/>
                    <Button x:Name="FormatRemoveButton" Content="Remove" Style="{StaticResource Btn}" MinWidth="82"/>
                  </StackPanel>
                </StackPanel>
              </Border>
            </StackPanel>
          </Grid>
        </ScrollViewer>
      </TabItem>

      <TabItem Header="Locations" Style="{StaticResource Tab}">
        <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Margin="2,6,2,2" Padding="0,0,10,0">
          <Grid>
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="12"/>
              <ColumnDefinition Width="1.3*"/>
            </Grid.ColumnDefinitions>
            <StackPanel Grid.Column="0">
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Usage locations" Style="{StaticResource Head}"/>
                  <ListBox x:Name="UsageList" Style="{StaticResource ListBoxStyle}" Height="120"/>
                  <TextBlock Text="Country / usage location" Style="{StaticResource Label}"/>
                  <ComboBox x:Name="UsageCountryCombo" Style="{StaticResource Combo}" DisplayMemberPath="Label" SelectedValuePath="Code" IsEditable="True" IsTextSearchEnabled="False" StaysOpenOnEdit="True"/>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,3,0,0" Text="Type a country name or ISO code (for example GB or United Kingdom) to search the list. Custom two-letter codes already in the file are preserved."/>
                  <CheckBox x:Name="UsageDefaultCheck" Content="Default usage location" Style="{StaticResource Chk}"/>
                  <StackPanel Orientation="Horizontal" Margin="0,6,0,0">
                    <Button x:Name="UsageAddButton" Content="Add" Style="{StaticResource Btn}" MinWidth="70" Margin="0,0,6,0"/>
                    <Button x:Name="UsageUpdateButton" Content="Update selected" Style="{StaticResource Btn}" MinWidth="120" Margin="0,0,6,0"/>
                    <Button x:Name="UsageRemoveButton" Content="Remove" Style="{StaticResource Btn}" MinWidth="76"/>
                  </StackPanel>
                </StackPanel>
              </Border>
            </StackPanel>
            <StackPanel Grid.Column="2">
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Locations" Style="{StaticResource Head}"/>
                  <ListBox x:Name="LocationList" Style="{StaticResource ListBoxStyle}" Height="120"/>
                  <Grid Margin="0,8,0,0">
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0">
                      <TextBlock Text="Id" Style="{StaticResource Label}"/>
                      <TextBox x:Name="LocIdInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2">
                      <TextBlock Text="Name" Style="{StaticResource Label}"/>
                      <TextBox x:Name="LocNameInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                  </Grid>
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0">
                      <TextBlock Text="Usage location (country)" Style="{StaticResource Label}"/>
                      <ComboBox x:Name="LocUsageInput" Style="{StaticResource Combo}" DisplayMemberPath="Label" SelectedValuePath="Code" IsEditable="True" IsTextSearchEnabled="False" StaysOpenOnEdit="True"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2">
                      <TextBlock Text="Office" Style="{StaticResource Label}"/>
                      <TextBox x:Name="LocOfficeInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                    <StackPanel Grid.Column="4">
                      <TextBlock Text="Language" Style="{StaticResource Label}"/>
                      <TextBox x:Name="LocLanguageInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                  </Grid>
                  <TextBlock Text="Company name" Style="{StaticResource Label}"/>
                  <TextBox x:Name="LocCompanyInput" Style="{StaticResource Tb}"/>
                  <TextBlock Text="Street address" Style="{StaticResource Label}"/>
                  <TextBox x:Name="LocStreetInput" Style="{StaticResource Tb}"/>
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0">
                      <TextBlock Text="City" Style="{StaticResource Label}"/>
                      <TextBox x:Name="LocCityInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2">
                      <TextBlock Text="State" Style="{StaticResource Label}"/>
                      <TextBox x:Name="LocStateInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                    <StackPanel Grid.Column="4">
                      <TextBlock Text="Postal code" Style="{StaticResource Label}"/>
                      <TextBox x:Name="LocPostalInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                    <StackPanel Grid.Column="6">
                      <TextBlock Text="Country" Style="{StaticResource Label}"/>
                      <TextBox x:Name="LocCountryInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                  </Grid>
                  <TextBlock Text="Phone" Style="{StaticResource Label}"/>
                  <TextBox x:Name="LocPhoneInput" Style="{StaticResource Tb}"/>
                  <StackPanel Orientation="Horizontal" Margin="0,6,0,0">
                    <Button x:Name="LocationAddButton" Content="Add" Style="{StaticResource Btn}" MinWidth="70" Margin="0,0,6,0"/>
                    <Button x:Name="LocationUpdateButton" Content="Update selected" Style="{StaticResource Btn}" MinWidth="120" Margin="0,0,6,0"/>
                    <Button x:Name="LocationRemoveButton" Content="Remove" Style="{StaticResource Btn}" MinWidth="76"/>
                  </StackPanel>
                </StackPanel>
              </Border>
            </StackPanel>
          </Grid>
        </ScrollViewer>
      </TabItem>

      <TabItem Header="Licenses and groups" Style="{StaticResource Tab}">
        <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Margin="2,6,2,2" Padding="0,0,10,0">
          <Grid>
            <Grid.RowDefinitions>
              <RowDefinition Height="Auto"/>
              <RowDefinition Height="Auto"/>
            </Grid.RowDefinitions>
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="12"/>
              <ColumnDefinition Width="*"/>
            </Grid.ColumnDefinitions>
            <Border Grid.Row="0" Grid.ColumnSpan="3" Style="{StaticResource Card}">
              <StackPanel>
                <Grid>
                  <TextBlock Text="Tenant licenses" Style="{StaticResource Head}"/>
                  <Button x:Name="TenantLicensesButton" Content="Load tenant licences" Style="{StaticResource Btn}" MinWidth="170" HorizontalAlignment="Right"/>
                </Grid>
                <TextBlock x:Name="TenantLicenseStatusText" Style="{StaticResource Hint}" Text="Not connected. Load tenant licences to see Total, Assigned and Available seats from the signed-in tenant."/>
                <Grid Margin="0,8,0,2">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="34"/>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="110"/>
                    <ColumnDefinition Width="55"/>
                    <ColumnDefinition Width="70"/>
                    <ColumnDefinition Width="75"/>
                    <ColumnDefinition Width="105"/>
                  </Grid.ColumnDefinitions>
                  <TextBlock Grid.Column="0" Text="Use" Style="{StaticResource Hint}" FontWeight="SemiBold"/>
                  <TextBlock Grid.Column="1" Text="License" Style="{StaticResource Hint}" FontWeight="SemiBold"/>
                  <TextBlock Grid.Column="2" Text="SKU" Style="{StaticResource Hint}" FontWeight="SemiBold"/>
                  <TextBlock Grid.Column="3" Text="Total" Style="{StaticResource Hint}" FontWeight="SemiBold"/>
                  <TextBlock Grid.Column="4" Text="Assigned" Style="{StaticResource Hint}" FontWeight="SemiBold"/>
                  <TextBlock Grid.Column="5" Text="Available" Style="{StaticResource Hint}" FontWeight="SemiBold"/>
                  <TextBlock Grid.Column="6" Text="Status" Style="{StaticResource Hint}" FontWeight="SemiBold"/>
                </Grid>
                <ScrollViewer MaxHeight="230" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
                  <StackPanel x:Name="TenantLicenseListPanel"/>
                </ScrollViewer>
              </StackPanel>
            </Border>
            <StackPanel Grid.Row="1" Grid.Column="0">
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="License catalog" Style="{StaticResource Head}"/>
                  <TextBlock Style="{StaticResource Hint}" Text="Optional friendly mapping. Checked tenant licences are added here with their key, display name and disabled plans; department defaults select from this catalog."/>
                  <ListBox x:Name="LicenseList" Style="{StaticResource ListBoxStyle}" Height="150" Margin="0,6,0,0"/>
                  <Grid Margin="0,8,0,0">
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0">
                      <TextBlock Text="Key" Style="{StaticResource Label}"/>
                      <TextBox x:Name="LicKeyInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2">
                      <TextBlock Text="SKU part number" Style="{StaticResource Label}"/>
                      <TextBox x:Name="LicSkuPartInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                  </Grid>
                  <TextBlock Text="Display name" Style="{StaticResource Label}"/>
                  <TextBox x:Name="LicDisplayNameInput" Style="{StaticResource Tb}"/>
                  <TextBlock Text="Disabled plans (comma separated)" Style="{StaticResource Label}"/>
                  <TextBox x:Name="LicDisabledPlansInput" Style="{StaticResource Tb}"/>
                  <StackPanel Orientation="Horizontal" Margin="0,6,0,0">
                    <Button x:Name="LicenseAddButton" Content="Add" Style="{StaticResource Btn}" MinWidth="70" Margin="0,0,6,0"/>
                    <Button x:Name="LicenseUpdateButton" Content="Update selected" Style="{StaticResource Btn}" MinWidth="120" Margin="0,0,6,0"/>
                    <Button x:Name="LicenseRemoveButton" Content="Remove" Style="{StaticResource Btn}" MinWidth="76"/>
                  </StackPanel>
                </StackPanel>
              </Border>
            </StackPanel>
            <StackPanel Grid.Row="1" Grid.Column="2">
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Group catalog" Style="{StaticResource Head}"/>
                  <TextBlock Style="{StaticResource Hint}" Text="The id can be left empty when connected; groups are resolved from the tenant after connect. Use the object id to pin a specific group."/>
                  <ListBox x:Name="GroupList" Style="{StaticResource ListBoxStyle}" Height="150" Margin="0,6,0,0"/>
                  <TextBlock Text="Key" Style="{StaticResource Label}"/>
                  <TextBox x:Name="GrpKeyInput" Style="{StaticResource Tb}"/>
                  <TextBlock Text="Display name" Style="{StaticResource Label}"/>
                  <TextBox x:Name="GrpDisplayNameInput" Style="{StaticResource Tb}"/>
                  <TextBlock Text="Object id (optional)" Style="{StaticResource Label}"/>
                  <TextBox x:Name="GrpIdInput" Style="{StaticResource Tb}"/>
                  <StackPanel Orientation="Horizontal" Margin="0,6,0,0">
                    <Button x:Name="GroupAddButton" Content="Add" Style="{StaticResource Btn}" MinWidth="70" Margin="0,0,6,0"/>
                    <Button x:Name="GroupUpdateButton" Content="Update selected" Style="{StaticResource Btn}" MinWidth="120" Margin="0,0,6,0"/>
                    <Button x:Name="GroupRemoveButton" Content="Remove" Style="{StaticResource Btn}" MinWidth="76"/>
                  </StackPanel>
                </StackPanel>
              </Border>
            </StackPanel>
          </Grid>
        </ScrollViewer>
      </TabItem>

      <TabItem Header="Departments" Style="{StaticResource Tab}">
        <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Margin="2,6,2,2" Padding="0,0,10,0">
          <Grid>
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="0.7*"/>
              <ColumnDefinition Width="12"/>
              <ColumnDefinition Width="1.3*"/>
            </Grid.ColumnDefinitions>
            <Border Grid.Column="0" Style="{StaticResource Card}">
              <StackPanel>
                <TextBlock Text="Departments" Style="{StaticResource Head}"/>
                <ListBox x:Name="DeptList" Style="{StaticResource ListBoxStyle}" Height="420"/>
                <StackPanel Orientation="Horizontal" Margin="0,8,0,0">
                  <Button x:Name="DeptAddButton" Content="Add" Style="{StaticResource Btn}" MinWidth="70" Margin="0,0,6,0"/>
                  <Button x:Name="DeptRemoveButton" Content="Remove" Style="{StaticResource Btn}" MinWidth="76"/>
                </StackPanel>
              </StackPanel>
            </Border>
            <Border Grid.Column="2" Style="{StaticResource Card}">
              <StackPanel>
                <TextBlock Text="Department details" Style="{StaticResource Head}"/>
                <Grid>
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="10"/>
                    <ColumnDefinition Width="*"/>
                  </Grid.ColumnDefinitions>
                  <StackPanel Grid.Column="0">
                    <TextBlock Text="Id" Style="{StaticResource Label}"/>
                    <TextBox x:Name="DeptIdInput" Style="{StaticResource Tb}"/>
                  </StackPanel>
                  <StackPanel Grid.Column="2">
                    <TextBlock Text="Name" Style="{StaticResource Label}"/>
                    <TextBox x:Name="DeptNameInput" Style="{StaticResource Tb}"/>
                  </StackPanel>
                </Grid>
                <Grid>
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="10"/>
                    <ColumnDefinition Width="*"/>
                  </Grid.ColumnDefinitions>
                  <StackPanel Grid.Column="0">
                    <TextBlock Text="Default location" Style="{StaticResource Label}"/>
                    <ComboBox x:Name="DeptDefaultLocationCombo" Style="{StaticResource Combo}" DisplayMemberPath="Label" SelectedValuePath="Id"/>
                  </StackPanel>
                  <StackPanel Grid.Column="2">
                    <TextBlock Text="Default job title" Style="{StaticResource Label}"/>
                    <TextBox x:Name="DeptDefaultJobTitleInput" Style="{StaticResource Tb}"/>
                  </StackPanel>
                </Grid>
                <TextBlock Text="Job titles (one per line)" Style="{StaticResource Label}"/>
                <TextBox x:Name="DeptJobTitlesInput" Style="{StaticResource MultiTb}" Height="70"/>
                <TextBlock Text="License SKU part numbers (optional, one per line)" Style="{StaticResource Label}"/>
                <TextBox x:Name="DeptLicenseSkusInput" Style="{StaticResource MultiTb}" Height="48"/>
                <Grid Margin="0,4,0,0">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="10"/>
                    <ColumnDefinition Width="*"/>
                  </Grid.ColumnDefinitions>
                  <StackPanel Grid.Column="0">
                    <TextBlock Text="Default licenses (check one or more)" Style="{StaticResource Label}"/>
                    <Border BorderBrush="#C7D2DE" BorderThickness="1" Background="#FBFCFE" Height="104">
                      <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
                        <StackPanel x:Name="DeptLicenseKeysPanel" Margin="6,4"/>
                      </ScrollViewer>
                    </Border>
                  </StackPanel>
                  <StackPanel Grid.Column="2">
                    <TextBlock Text="Default groups (check one or more)" Style="{StaticResource Label}"/>
                    <Border BorderBrush="#C7D2DE" BorderThickness="1" Background="#FBFCFE" Height="104">
                      <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
                        <StackPanel x:Name="DeptGroupKeysPanel" Margin="6,4"/>
                      </ScrollViewer>
                    </Border>
                  </StackPanel>
                </Grid>
                <Button x:Name="DeptUpdateButton" Content="Apply changes to selected department" Style="{StaticResource Btn}" MinWidth="250" HorizontalAlignment="Left" Margin="0,8,0,0"/>
              </StackPanel>
            </Border>
          </Grid>
        </ScrollViewer>
      </TabItem>

      <TabItem Header="Options" Style="{StaticResource Tab}">
        <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Margin="2,6,2,2" Padding="0,0,10,0">
          <Grid>
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="12"/>
              <ColumnDefinition Width="*"/>
            </Grid.ColumnDefinitions>
            <StackPanel Grid.Column="0">
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Permission and license display" Style="{StaticResource Head}"/>
                  <TextBlock Text="Permission profile" Style="{StaticResource Label}"/>
                  <ComboBox x:Name="OptPermissionProfileCombo" Style="{StaticResource Combo}" Width="220" HorizontalAlignment="Left"/>
                  <CheckBox x:Name="OptHideGroupLicensesCheck" Content="Hide group-assigned licenses in the license list" Style="{StaticResource Chk}"/>
                </StackPanel>
              </Border>
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Contractor groups" Style="{StaticResource Head}"/>
                  <CheckBox x:Name="ContractorEnabledCheck" Content="Enable contractor mode" Style="{StaticResource Chk}"/>
                  <TextBlock Text="Excluded group keys (comma separated)" Style="{StaticResource Label}"/>
                  <TextBox x:Name="ContractorExcludeInput" Style="{StaticResource Tb}"/>
                  <TextBlock Text="Extra contractor group keys (comma separated)" Style="{StaticResource Label}"/>
                  <TextBox x:Name="ContractorExtraInput" Style="{StaticResource Tb}"/>
                </StackPanel>
              </Border>
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Copy access from a colleague" Style="{StaticResource Head}"/>
                  <CheckBox x:Name="CopyEnabledCheck" Content="Allow copy access" Style="{StaticResource Chk}"/>
                  <TextBlock Text="Excluded group keys (comma separated)" Style="{StaticResource Label}"/>
                  <TextBox x:Name="CopyExcludeInput" Style="{StaticResource Tb}"/>
                </StackPanel>
              </Border>
            </StackPanel>
            <StackPanel Grid.Column="2">
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Temporary Access Pass and lifecycle" Style="{StaticResource Head}"/>
                  <CheckBox x:Name="TapEnabledCheck" Content="Allow Temporary Access Pass" Style="{StaticResource Chk}"/>
                  <CheckBox x:Name="TapOneTimeCheck" Content="One-time use by default" Style="{StaticResource Chk}"/>
                  <TextBlock Text="Default TAP lifetime (minutes, 10-480)" Style="{StaticResource Label}"/>
                  <TextBox x:Name="TapLifetimeInput" Style="{StaticResource Tb}" Width="100" HorizontalAlignment="Left"/>
                  <CheckBox x:Name="LifecycleEnabledCheck" Content="Enable lifecycle / start-date attributes" Style="{StaticResource Chk}"/>
                </StackPanel>
              </Border>
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Graph retry policy" Style="{StaticResource Head}"/>
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0">
                      <TextBlock Text="Max attempts" Style="{StaticResource Label}"/>
                      <TextBox x:Name="RetryMaxAttemptsInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2">
                      <TextBlock Text="Base delay (ms)" Style="{StaticResource Label}"/>
                      <TextBox x:Name="RetryBaseDelayInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                    <StackPanel Grid.Column="4">
                      <TextBlock Text="Max delay (ms)" Style="{StaticResource Label}"/>
                      <TextBox x:Name="RetryMaxDelayInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                  </Grid>
                </StackPanel>
              </Border>
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="Approval and optional webhook" Style="{StaticResource Head}"/>
                  <CheckBox x:Name="ApprovalRequireTicketCheck" Content="Require a ticket / approval reference" Style="{StaticResource Chk}"/>
                  <CheckBox x:Name="WebhookEnabledCheck" Content="Enable approval webhook" Style="{StaticResource Chk}"/>
                  <TextBlock Text="Webhook URL" Style="{StaticResource Label}"/>
                  <TextBox x:Name="WebhookUrlInput" Style="{StaticResource Tb}"/>
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0">
                      <TextBlock Text="Timeout (seconds)" Style="{StaticResource Label}"/>
                      <TextBox x:Name="WebhookTimeoutInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2" VerticalAlignment="Bottom">
                      <CheckBox x:Name="WebhookBlockCheck" Content="Block on failure" Style="{StaticResource Chk}"/>
                      <CheckBox x:Name="WebhookIncludePlanCheck" Content="Include plan in payload" Style="{StaticResource Chk}"/>
                    </StackPanel>
                  </Grid>
                </StackPanel>
              </Border>
            </StackPanel>
          </Grid>
        </ScrollViewer>
      </TabItem>

      <TabItem Header="JSON preview" Style="{StaticResource Tab}">
        <Grid Margin="2,6,2,2">
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
          </Grid.RowDefinitions>
          <StackPanel Grid.Row="0" Orientation="Horizontal" Margin="0,0,0,8">
            <Button x:Name="RefreshPreviewButton" Content="Refresh preview" Style="{StaticResource Btn}" MinWidth="130" Margin="0,0,8,0"/>
            <Button x:Name="ValidatePreviewButton" Content="Validate JSON" Style="{StaticResource Btn}" MinWidth="120" Margin="0,0,8,0"/>
            <TextBlock Style="{StaticResource Hint}" Text="Read-only view of the configuration that will be saved. Use Save to write it to disk." VerticalAlignment="Center"/>
          </StackPanel>
          <Border Grid.Row="1" Background="#FFFFFF" BorderBrush="#DCE3EB" BorderThickness="1" CornerRadius="8" Padding="6">
            <TextBox x:Name="JsonPreviewBox" IsReadOnly="True" BorderThickness="0" Background="Transparent" FontFamily="Consolas" FontSize="11.5" Foreground="#1F2D3D" TextWrapping="NoWrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto"/>
          </Border>
        </Grid>
      </TabItem>
    </TabControl>

    <Border Grid.Row="3" Background="#FFFFFF" BorderBrush="#DCE3EB" BorderThickness="0,1,0,0" Padding="14,8">
      <Grid>
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="Auto"/>
          <ColumnDefinition Width="Auto"/>
        </Grid.ColumnDefinitions>
        <TextBlock Grid.Column="0" Style="{StaticResource Hint}" VerticalAlignment="Center" Text="Changes are kept in this window until Save is selected. The main onboarding tool validates the JSON with -CheckConfig before saving when it is present."/>
        <Button Grid.Column="1" x:Name="FooterReloadButton" Content="Reload file" Style="{StaticResource Btn}" MinWidth="104" Margin="0,0,8,0"/>
        <Button Grid.Column="2" x:Name="FooterSaveButton" Content="Save configuration" Style="{StaticResource BtnPrimary}" MinWidth="160"/>
      </Grid>
    </Border>
  </Grid>
</Window>
'@

$controlNames = @(
    'ConfigPathText', 'LoadButton', 'SaveButton', 'SaveAsButton', 'ValidateButton', 'SetupStatusText', 'DirtyStateText', 'SetupTabs',
    'OrgDisplayName', 'OrgCompanyName', 'OrgDefaultDomain', 'OrgDefaultUsageLocation', 'OrgDefaultLanguage', 'OrgLogoPath', 'OrgAllowedDomains',
    'DefaultsDepartmentCombo', 'DefaultsLocationCombo', 'DefaultsAccountEnabledCheck',
    'ReqDepartmentCheck', 'ReqLocationCheck', 'ReqJobTitleCheck', 'ReqManagerCheck', 'ReqLicenseCheck', 'ReqGroupCheck',
    'PasswordLengthInput', 'PasswordStyleCombo', 'PasswordWordCountInput', 'PasswordSeparatorCombo', 'PasswordRequireChangeCheck',
    'SafetyDryRunCheck', 'SafetyTypedConfirmCheck', 'SafetyMaxCreatesInput', 'LoggingWriteJsonCheck',
    'UsernameLowercaseCheck', 'UsernameStripDiacriticsCheck', 'UsernameMaxLengthInput', 'CollisionMaxAttemptsInput', 'CollisionSuffixStartInput',
    'FormatList', 'FormatIdInput', 'FormatLabelInput', 'FormatPatternInput', 'FormatEnabledCheck', 'FormatAddButton', 'FormatUpdateButton', 'FormatRemoveButton', 'ReservedInput',
    'UsageList', 'UsageCountryCombo', 'UsageDefaultCheck', 'UsageAddButton', 'UsageUpdateButton', 'UsageRemoveButton',
    'LocationList', 'LocIdInput', 'LocNameInput', 'LocUsageInput', 'LocOfficeInput', 'LocCompanyInput', 'LocStreetInput', 'LocCityInput', 'LocStateInput', 'LocPostalInput', 'LocCountryInput', 'LocPhoneInput', 'LocLanguageInput', 'LocationAddButton', 'LocationUpdateButton', 'LocationRemoveButton',
    'TenantLicensesButton', 'TenantLicenseStatusText', 'TenantLicenseListPanel',
    'LicenseList', 'LicKeyInput', 'LicDisplayNameInput', 'LicSkuPartInput', 'LicDisabledPlansInput', 'LicenseAddButton', 'LicenseUpdateButton', 'LicenseRemoveButton',
    'GroupList', 'GrpKeyInput', 'GrpDisplayNameInput', 'GrpIdInput', 'GroupAddButton', 'GroupUpdateButton', 'GroupRemoveButton',
    'DeptList', 'DeptIdInput', 'DeptNameInput', 'DeptDefaultLocationCombo', 'DeptDefaultJobTitleInput', 'DeptJobTitlesInput', 'DeptLicenseSkusInput', 'DeptLicenseKeysPanel', 'DeptGroupKeysPanel', 'DeptAddButton', 'DeptUpdateButton', 'DeptRemoveButton',
    'OptPermissionProfileCombo', 'OptHideGroupLicensesCheck', 'ContractorEnabledCheck', 'ContractorExcludeInput', 'ContractorExtraInput',
    'CopyEnabledCheck', 'CopyExcludeInput', 'TapEnabledCheck', 'TapOneTimeCheck', 'TapLifetimeInput', 'LifecycleEnabledCheck',
    'RetryMaxAttemptsInput', 'RetryBaseDelayInput', 'RetryMaxDelayInput', 'ApprovalRequireTicketCheck', 'WebhookEnabledCheck', 'WebhookUrlInput', 'WebhookTimeoutInput', 'WebhookBlockCheck', 'WebhookIncludePlanCheck',
    'RefreshPreviewButton', 'ValidatePreviewButton', 'JsonPreviewBox', 'FooterReloadButton', 'FooterSaveButton'
)

$xmlReader = [System.Xml.XmlReader]::Create((New-Object System.IO.StringReader($mainXaml)))
try {
    $window = [System.Windows.Markup.XamlReader]::Load($xmlReader)
} finally {
    $xmlReader.Close()
}
$script:Window = $window
foreach ($controlName in $controlNames) {
    $control = $window.FindName($controlName)
    if ($null -eq $control) { throw ("The setup UI control '{0}' was not found in the XAML." -f $controlName) }
    Set-Variable -Name $controlName -Value $control -Scope Script
}

$script:ConfigPath = [System.IO.Path]::GetFullPath($ConfigPath)
$script:Model = $null
$script:IsLoadingLists = $false
$script:SuppressCountryFilter = $false
$script:SuppressTenantEvents = $false
$script:SuppressDirtyTracking = $false
$script:SuppressUsageDefaultEvents = $false
$script:HasUnsavedChanges = $false
$script:SetupDialogAccepted = $false
$script:TenantInventory = @()
$script:TenantInventoryLoaded = $false
$script:TenantLicenseError = ''
$script:TenantAccount = ''

# ISO 3166-1 alpha-2 country/area codes and English names (ASCII, offline).
# Usage locations in Microsoft 365 are the two-letter country/region codes in this list.
$script:CountryData = @(
    'AD|Andorra|ca-AD', 'AE|United Arab Emirates|ar-AE', 'AF|Afghanistan|fa-AF', 'AG|Antigua and Barbuda|en-AG', 'AI|Anguilla|en-AI',
    'AL|Albania|sq-AL', 'AM|Armenia|hy-AM', 'AO|Angola|pt-AO', 'AQ|Antarctica|en-US', 'AR|Argentina|es-AR', 'AS|American Samoa|en-AS',
    'AT|Austria|de-AT', 'AU|Australia|en-AU', 'AW|Aruba|nl-AW', 'AX|Aland Islands|sv-AX', 'AZ|Azerbaijan|az-Latn-AZ', 'BA|Bosnia and Herzegovina|bs-Latn-BA',
    'BB|Barbados|en-BB', 'BD|Bangladesh|bn-BD', 'BE|Belgium|nl-BE', 'BF|Burkina Faso|fr-BF', 'BG|Bulgaria|bg-BG', 'BH|Bahrain|ar-BH',
    'BI|Burundi|fr-BI', 'BJ|Benin|fr-BJ', 'BL|Saint Barthelemy|fr-BL', 'BM|Bermuda|en-BM', 'BN|Brunei Darussalam|ms-BN', 'BO|Bolivia|es-BO',
    'BQ|Bonaire, Sint Eustatius and Saba|nl-BQ', 'BR|Brazil|pt-BR', 'BS|Bahamas|en-BS', 'BT|Bhutan|dz-BT', 'BV|Bouvet Island|nb-NO',
    'BW|Botswana|en-BW', 'BY|Belarus|be-BY', 'BZ|Belize|en-BZ', 'CA|Canada|en-CA', 'CC|Cocos (Keeling) Islands|en-CC',
    'CD|Congo (Democratic Republic)|fr-CD', 'CF|Central African Republic|fr-CF', 'CG|Congo|fr-CG', 'CH|Switzerland|de-CH',
    'CI|Cote d''Ivoire|fr-CI', 'CK|Cook Islands|en-CK', 'CL|Chile|es-CL', 'CM|Cameroon|fr-CM', 'CN|China|zh-CN', 'CO|Colombia|es-CO',
    'CR|Costa Rica|es-CR', 'CU|Cuba|es-CU', 'CV|Cabo Verde|pt-CV', 'CW|Curacao|nl-CW', 'CX|Christmas Island|en-CX', 'CY|Cyprus|el-CY',
    'CZ|Czechia|cs-CZ', 'DE|Germany|de-DE', 'DJ|Djibouti|fr-DJ', 'DK|Denmark|da-DK', 'DM|Dominica|en-DM', 'DO|Dominican Republic|es-DO',
    'DZ|Algeria|ar-DZ', 'EC|Ecuador|es-EC', 'EE|Estonia|et-EE', 'EG|Egypt|ar-EG', 'EH|Western Sahara|ar-MA', 'ER|Eritrea|ti-ER', 'ES|Spain|es-ES',
    'ET|Ethiopia|am-ET', 'FI|Finland|fi-FI', 'FJ|Fiji|en-FJ', 'FK|Falkland Islands (Malvinas)|en-FK', 'FM|Micronesia|en-FM',
    'FO|Faroe Islands|fo-FO', 'FR|France|fr-FR', 'GA|Gabon|fr-GA', 'GB|United Kingdom|en-GB', 'GD|Grenada|en-GD', 'GE|Georgia|ka-GE',
    'GF|French Guiana|fr-GF', 'GG|Guernsey|en-GG', 'GH|Ghana|en-GH', 'GI|Gibraltar|en-GI', 'GL|Greenland|kl-GL', 'GM|Gambia|en-GM',
    'GN|Guinea|fr-GN', 'GP|Guadeloupe|fr-GP', 'GQ|Equatorial Guinea|es-GQ', 'GR|Greece|el-GR',
    'GS|South Georgia and the South Sandwich Islands|en-GB', 'GT|Guatemala|es-GT', 'GU|Guam|en-GU', 'GW|Guinea-Bissau|pt-GW',
    'GY|Guyana|en-GY', 'HK|Hong Kong|zh-HK', 'HM|Heard Island and McDonald Islands|en-AU', 'HN|Honduras|es-HN', 'HR|Croatia|hr-HR',
    'HT|Haiti|fr-HT', 'HU|Hungary|hu-HU', 'ID|Indonesia|id-ID', 'IE|Ireland|en-IE', 'IL|Israel|he-IL', 'IM|Isle of Man|en-IM', 'IN|India|en-IN',
    'IO|British Indian Ocean Territory|en-IO', 'IQ|Iraq|ar-IQ', 'IR|Iran|fa-IR', 'IS|Iceland|is-IS', 'IT|Italy|it-IT', 'JE|Jersey|en-JE',
    'JM|Jamaica|en-JM', 'JO|Jordan|ar-JO', 'JP|Japan|ja-JP', 'KE|Kenya|en-KE', 'KG|Kyrgyzstan|ky-KG', 'KH|Cambodia|km-KH', 'KI|Kiribati|en-KI',
    'KM|Comoros|fr-KM', 'KN|Saint Kitts and Nevis|en-KN', 'KP|Korea (Democratic People''s Republic)|ko-KP',
    'KR|Korea (Republic of)|ko-KR', 'KW|Kuwait|ar-KW', 'KY|Cayman Islands|en-KY', 'KZ|Kazakhstan|kk-KZ',
    'LA|Lao People''s Democratic Republic|lo-LA', 'LB|Lebanon|ar-LB', 'LC|Saint Lucia|en-LC', 'LI|Liechtenstein|de-LI',
    'LK|Sri Lanka|si-LK', 'LR|Liberia|en-LR', 'LS|Lesotho|en-LS', 'LT|Lithuania|lt-LT', 'LU|Luxembourg|lb-LU', 'LV|Latvia|lv-LV', 'LY|Libya|ar-LY',
    'MA|Morocco|ar-MA', 'MC|Monaco|fr-MC', 'MD|Moldova|ro-MD', 'ME|Montenegro|sr-Latn-ME', 'MF|Saint Martin (French part)|fr-MF',
    'MG|Madagascar|mg-MG', 'MH|Marshall Islands|en-MH', 'MK|North Macedonia|mk-MK', 'ML|Mali|fr-ML', 'MM|Myanmar|my-MM', 'MN|Mongolia|mn-MN',
    'MO|Macao|zh-MO', 'MP|Northern Mariana Islands|en-MP', 'MQ|Martinique|fr-MQ', 'MR|Mauritania|ar-MR', 'MS|Montserrat|en-MS',
    'MT|Malta|mt-MT', 'MU|Mauritius|en-MU', 'MV|Maldives|dv-MV', 'MW|Malawi|en-MW', 'MX|Mexico|es-MX', 'MY|Malaysia|ms-MY', 'MZ|Mozambique|pt-MZ',
    'NA|Namibia|en-NA', 'NC|New Caledonia|fr-NC', 'NE|Niger|fr-NE', 'NF|Norfolk Island|en-NF', 'NG|Nigeria|en-NG', 'NI|Nicaragua|es-NI',
    'NL|Netherlands|nl-NL', 'NO|Norway|nb-NO', 'NP|Nepal|ne-NP', 'NR|Nauru|en-NR', 'NU|Niue|en-NU', 'NZ|New Zealand|en-NZ', 'OM|Oman|ar-OM',
    'PA|Panama|es-PA', 'PE|Peru|es-PE', 'PF|French Polynesia|fr-PF', 'PG|Papua New Guinea|en-PG', 'PH|Philippines|en-PH', 'PK|Pakistan|ur-PK',
    'PL|Poland|pl-PL', 'PM|Saint Pierre and Miquelon|fr-PM', 'PN|Pitcairn|en-PN', 'PR|Puerto Rico|es-PR', 'PS|Palestine, State of|ar-PS',
    'PT|Portugal|pt-PT', 'PW|Palau|en-PW', 'PY|Paraguay|es-PY', 'QA|Qatar|ar-QA', 'RE|Reunion|fr-RE', 'RO|Romania|ro-RO', 'RS|Serbia|sr-Latn-RS',
    'RU|Russian Federation|ru-RU', 'RW|Rwanda|rw-RW', 'SA|Saudi Arabia|ar-SA', 'SB|Solomon Islands|en-SB', 'SC|Seychelles|en-SC',
    'SD|Sudan|ar-SD', 'SE|Sweden|sv-SE', 'SG|Singapore|en-SG', 'SH|Saint Helena, Ascension and Tristan da Cunha|en-SH',
    'SI|Slovenia|sl-SI', 'SJ|Svalbard and Jan Mayen|nb-NO', 'SK|Slovakia|sk-SK', 'SL|Sierra Leone|en-SL', 'SM|San Marino|it-SM',
    'SN|Senegal|fr-SN', 'SO|Somalia|so-SO', 'SR|Suriname|nl-SR', 'SS|South Sudan|en-SS', 'ST|Sao Tome and Principe|pt-ST',
    'SV|El Salvador|es-SV', 'SX|Sint Maarten (Dutch part)|nl-SX', 'SY|Syrian Arab Republic|ar-SY', 'SZ|Eswatini|en-SZ',
    'TC|Turks and Caicos Islands|en-TC', 'TD|Chad|fr-TD', 'TF|French Southern Territories|fr-FR', 'TG|Togo|fr-TG', 'TH|Thailand|th-TH',
    'TJ|Tajikistan|tg-TJ', 'TK|Tokelau|en-TK', 'TL|Timor-Leste|pt-TL', 'TM|Turkmenistan|tk-TM', 'TN|Tunisia|ar-TN', 'TO|Tonga|en-TO',
    'TR|Turkiye|tr-TR', 'TT|Trinidad and Tobago|en-TT', 'TV|Tuvalu|en-TV', 'TW|Taiwan|zh-TW', 'TZ|Tanzania|sw-TZ', 'UA|Ukraine|uk-UA',
    'UG|Uganda|en-UG', 'UM|United States Minor Outlying Islands|en-US', 'US|United States|en-US', 'UY|Uruguay|es-UY',
    'UZ|Uzbekistan|uz-Latn-UZ', 'VA|Holy See|it-VA', 'VC|Saint Vincent and the Grenadines|en-VC', 'VE|Venezuela|es-VE',
    'VG|Virgin Islands (British)|en-VG', 'VI|Virgin Islands (U.S.)|en-VI', 'VN|Viet Nam|vi-VN', 'VU|Vanuatu|en-VU',
    'WF|Wallis and Futuna|fr-WF', 'WS|Samoa|en-WS', 'YE|Yemen|ar-YE', 'YT|Mayotte|fr-YT', 'ZA|South Africa|en-ZA', 'ZM|Zambia|en-ZM',
    'ZW|Zimbabwe|en-ZW'
)
$script:Countries = @($script:CountryData | ForEach-Object {
        $parts = ([string]$_).Split('|')
        [pscustomobject]@{ Code = $parts[0]; Name = $parts[1]; Label = ('{0} - {1}' -f $parts[0], $parts[1]); Language = $(if ($parts.Count -gt 2) { [string]$parts[2] } else { '' }) }
    })

function Get-CountryLanguage {
    <# Returns the default Microsoft 365 language tag for a country code (for example GB returns en-GB). #>
    param([string]$Code)
    $c = Get-CountryByCode -Code $Code
    if ($null -eq $c) { return '' }
    return [string]$c.Language
}

function Get-CountryByCode {
    param([string]$Code)
    $text = ([string]$Code).Trim()
    if ([string]::IsNullOrWhiteSpace($text)) { return $null }
    foreach ($c in @($script:Countries)) { if ([string]$c.Code -ieq $text) { return $c } }
    return $null
}

function Find-CountryMatches {
    <# Returns country objects whose label contains every search token. An exact code returns that country. #>
    param([string]$Query)
    $q = ([string]$Query).Trim()
    if ([string]::IsNullOrWhiteSpace($q)) { return @($script:Countries) }
    $exact = Get-CountryByCode -Code $q
    if ($null -ne $exact -and $q.Length -eq 2) { return @($exact) }
    $tokens = @($q -split '\s+' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    $found = [System.Collections.Generic.List[object]]::new()
    foreach ($c in @($script:Countries)) {
        $label = [string]$c.Label
        $all = $true
        foreach ($token in $tokens) {
            if ($label.IndexOf($token, [System.StringComparison]::OrdinalIgnoreCase) -lt 0) { $all = $false; break }
        }
        if ($all) { $found.Add($c) }
    }
    return @($found)
}

function Resolve-CountryCode {
    <# Resolves a typed country label, country name, ISO code or unique partial match to an uppercase code. Unknown values are returned trimmed so validation can report them. #>
    param([string]$Text)
    $raw = ([string]$Text).Trim()
    if ([string]::IsNullOrWhiteSpace($raw)) { return '' }
    $byCode = Get-CountryByCode -Code $raw
    if ($null -ne $byCode) { return [string]$byCode.Code }
    foreach ($c in @($script:Countries)) {
        if ([string]$c.Name -ieq $raw -or [string]$c.Label -ieq $raw) { return [string]$c.Code }
    }
    if ($raw.Contains(' - ')) {
        $prefix = $raw.Substring(0, $raw.IndexOf(' - ')).Trim()
        $byPrefix = Get-CountryByCode -Code $prefix
        if ($null -ne $byPrefix) { return [string]$byPrefix.Code }
    }
    $found = @(Find-CountryMatches -Query $raw)
    if ($found.Count -eq 1) { return [string]$found[0].Code }
    if ($raw -match '^[A-Za-z]{2}$') { return $raw.ToUpperInvariant() }
    return $raw
}

function Get-CountryLabel {
    param([string]$Code)
    $c = Get-CountryByCode -Code $Code
    if ($null -ne $c) { return [string]$c.Label }
    return ([string]$Code).Trim()
}

function Set-CountryComboCode {
    param($Combo, [string]$Code)
    if ($null -eq $Combo) { return }
    $script:SuppressCountryFilter = $true
    try {
        $Combo.ItemsSource = $script:Countries
        $c = Get-CountryByCode -Code $Code
        if ($null -ne $c) {
            $Combo.SelectedValue = [string]$c.Code
            $Combo.Text = [string]$c.Label
        } else {
            $Combo.SelectedIndex = -1
            $Combo.Text = ([string]$Code).Trim()
        }
    } catch { } finally {
        $script:SuppressCountryFilter = $false
    }
}

function Get-CountryComboCode {
    param($Combo)
    if ($null -eq $Combo) { return '' }
    return (Resolve-CountryCode -Text ([string]$Combo.Text))
}

function Set-CountryLanguageTarget {
    <# Updates the language text box linked to a country ComboBox when a different country is selected. #>
    param($Combo, [string]$Code)
    if ($null -eq $Combo) { return }
    $target = $Combo.Tag
    if ($null -eq $target -or $target -isnot [System.Windows.Controls.TextBox]) { return }
    $language = Get-CountryLanguage -Code $Code
    if ([string]::IsNullOrWhiteSpace($language)) { return }
    try { $target.Text = $language } catch { }
}

function Initialize-CountryCombo {
    param($Combo, $LanguageTarget)
    if ($null -eq $Combo) { return }
    if ($null -ne $LanguageTarget) { $Combo.Tag = $LanguageTarget }
    $Combo.ItemsSource = $script:Countries
    $Combo.IsEditable = $true
    $Combo.IsTextSearchEnabled = $false
    $Combo.StaysOpenOnEdit = $true
    $Combo.AddHandler([System.Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent, [System.Windows.Controls.TextChangedEventHandler]{
            param($sender, $e)
            if ($script:SuppressCountryFilter) { return }
            Update-SetupDirtyStateOnEdit
            try {
                $text = [string]$sender.Text
                if ($sender.SelectedItem -and ([string]$sender.SelectedItem.Label -eq $text)) { return }
                $script:SuppressCountryFilter = $true
                try {
                    $sender.ItemsSource = @(Find-CountryMatches -Query $text)
                    if ($sender.IsKeyboardFocusWithin -and -not [string]::IsNullOrWhiteSpace($text)) {
                        try { $sender.IsDropDownOpen = $true } catch { }
                    }
                } finally {
                    $script:SuppressCountryFilter = $false
                }
            } catch { }
        })
    $Combo.Add_SelectionChanged({
            param($sender, $e)
            if ($script:SuppressCountryFilter) { return }
            Update-SetupDirtyStateOnEdit
            if ($null -eq $sender.SelectedItem) { return }
            $selectedCode = ''
            try {
                $script:SuppressCountryFilter = $true
                try {
                    $selectedCode = [string]$sender.SelectedItem.Code
                    $label = [string]$sender.SelectedItem.Label
                    $sender.ItemsSource = $script:Countries
                    $sender.Text = $label
                } finally {
                    $script:SuppressCountryFilter = $false
                }
            } catch { }
            if (-not [string]::IsNullOrWhiteSpace($selectedCode)) {
                Set-CountryLanguageTarget -Combo $sender -Code $selectedCode
            }
        })
    $Combo.Add_LostFocus({
            param($sender, $e)
            if ($script:SuppressCountryFilter) { return }
            $changedCode = ''
            try {
                $script:SuppressCountryFilter = $true
                try {
                    $oldCode = [string]$sender.SelectedValue
                    $raw = [string]$sender.Text
                    $code = Resolve-CountryCode -Text $raw
                    $sender.ItemsSource = $script:Countries
                    if ([string]::IsNullOrWhiteSpace($code)) {
                        $sender.SelectedIndex = -1
                        $sender.Text = ''
                    } else {
                        $c = Get-CountryByCode -Code $code
                        if ($null -ne $c) {
                            $sender.SelectedValue = [string]$c.Code
                            $sender.Text = [string]$c.Label
                            if ([string]$c.Code -ine $oldCode) { $changedCode = [string]$c.Code }
                        } else {
                            $sender.SelectedIndex = -1
                            $sender.Text = $raw.Trim()
                        }
                    }
                } finally {
                    $script:SuppressCountryFilter = $false
                }
            } catch { }
            if (-not [string]::IsNullOrWhiteSpace($changedCode)) {
                Set-CountryLanguageTarget -Combo $sender -Code $changedCode
            }
        })
}

function Initialize-CountryCombos {
    Initialize-CountryCombo -Combo $script:OrgDefaultUsageLocation -LanguageTarget $script:OrgDefaultLanguage
    Initialize-CountryCombo -Combo $script:LocUsageInput -LanguageTarget $script:LocLanguageInput
    Initialize-CountryCombo -Combo $script:UsageCountryCombo
}

function Get-SetupCheckPanelKeys {
    param($Panel)
    $keys = [System.Collections.Generic.List[string]]::new()
    if ($null -eq $Panel) { return @() }
    foreach ($child in @($Panel.Children)) {
        if ($child -is [System.Windows.Controls.CheckBox] -and $child.IsChecked -eq $true) { $keys.Add([string]$child.Tag) }
    }
    return @($keys)
}

function Set-SetupCheckPanelSelection {
    param($Panel, $Keys)
    if ($null -eq $Panel) { return }
    $set = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($k in @($Keys)) { if (-not [string]::IsNullOrWhiteSpace([string]$k)) { [void]$set.Add([string]$k) } }
    foreach ($child in @($Panel.Children)) {
        if ($child -is [System.Windows.Controls.CheckBox]) { $child.IsChecked = $set.Contains([string]$child.Tag) }
    }
}

function Find-SetupTenantRow {
    param($Inventory, [string]$SkuPartNumber)
    if ([string]::IsNullOrWhiteSpace($SkuPartNumber)) { return $null }
    foreach ($row in @($Inventory)) {
        if ($null -ne $row -and ([string]$row.SkuPartNumber -ieq $SkuPartNumber)) { return $row }
    }
    return $null
}

function ConvertFrom-SetupSubscribedSkus {
    <#
        Pure conversion of Microsoft Graph /subscribedSkus objects into per-SKU inventory rows with
        Total (prepaidUnits.enabled), Assigned (consumedUnits), Available, Assignable and Exhausted
        flags. Multiple subscribedSku records with the same SKU part number are aggregated.
    #>
    param($Skus)
    $grouped = [ordered]@{}
    foreach ($s in @($Skus)) {
        if ($null -eq $s) { continue }
        $part = ([string]$s.skuPartNumber).Trim().ToUpperInvariant()
        if ([string]::IsNullOrWhiteSpace($part)) { continue }
        if (-not $grouped.Contains($part)) {
            $grouped[$part] = @{
                SkuPartNumber    = $part
                SkuId            = ''
                SkuIds           = [System.Collections.Generic.List[string]]::new()
                Total            = 0
                Assigned         = 0
                HasEnabled       = $false
                CapabilityStatus = ''
                AppliesTo        = [System.Collections.Generic.List[string]]::new()
            }
        }
        $e = $grouped[$part]
        $sid = [string]$s.skuId
        if (-not [string]::IsNullOrWhiteSpace($sid) -and -not ($e.SkuIds -contains $sid)) {
            $e.SkuIds.Add($sid)
            if ([string]::IsNullOrWhiteSpace([string]$e.SkuId)) { $e.SkuId = $sid }
        }
        $status = [string]$s.capabilityStatus
        if (-not [string]::IsNullOrWhiteSpace($status) -and [string]::IsNullOrWhiteSpace([string]$e.CapabilityStatus)) { $e.CapabilityStatus = $status }
        $applies = @()
        try {
            if ($null -ne $s.appliesTo) {
                if ($s.appliesTo -is [string]) { $applies = @([string]$s.appliesTo) }
                else { $applies = @($s.appliesTo | ForEach-Object { [string]$_ }) }
            }
        } catch { $applies = @() }
        foreach ($a in @($applies)) {
            if (-not [string]::IsNullOrWhiteSpace($a) -and -not ($e.AppliesTo -contains $a)) { $e.AppliesTo.Add($a) }
        }
        if ($status -ieq 'Enabled') {
            $e.HasEnabled = $true
            $enabled = 0
            try {
                if ($null -ne $s.prepaidUnits -and $null -ne $s.prepaidUnits.enabled) { $enabled = [int]$s.prepaidUnits.enabled }
                elseif ($null -ne $s.enabled) { $enabled = [int]$s.enabled }
            } catch { $enabled = 0 }
            $e.Total += $enabled
            try { $e.Assigned += [int]$s.consumedUnits } catch { }
        }
    }
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($key in @($grouped.Keys | Sort-Object)) {
        $e = $grouped[$key]
        $hasUser = ($e.AppliesTo.Count -eq 0)
        foreach ($a in @($e.AppliesTo)) { if ($a -ieq 'User') { $hasUser = $true } }
        $assignable = ([bool]$e.HasEnabled) -and $hasUser -and ($e.SkuIds.Count -gt 0)
        $available = [Math]::Max(0, ([int]$e.Total - [int]$e.Assigned))
        $exhausted = $assignable -and ($available -le 0)
        $statusText = 'Available'
        if (-not $e.HasEnabled) { $statusText = 'Not enabled' }
        elseif (-not $hasUser) { $statusText = 'Not for users' }
        elseif ($e.SkuIds.Count -eq 0) { $statusText = 'No SKU id' }
        elseif ($exhausted) { $statusText = 'Exhausted' }
        $detail = if ($assignable) { '{0} of {1} seat(s) available' -f $available, [int]$e.Total } else { 'Not assignable: {0}' -f $statusText }
        $rows.Add([pscustomobject]@{
                SkuPartNumber    = [string]$e.SkuPartNumber
                DisplayName      = [string]$e.SkuPartNumber
                SkuId            = [string]$e.SkuId
                SkuIds           = @($e.SkuIds)
                Total            = [int]$e.Total
                Assigned         = [int]$e.Assigned
                Available        = [int]$available
                CapabilityStatus = [string]$e.CapabilityStatus
                AppliesTo        = @($e.AppliesTo)
                Assignable       = [bool]$assignable
                Exhausted        = [bool]$exhausted
                StatusText       = [string]$statusText
                Detail           = [string]$detail
            })
    }
    return @($rows)
}

function Resolve-SetupGraphUri {
    <# Normalises a Microsoft Graph request path to an absolute versioned URL; mirrors Resolve-OnboardGraphUri. #>
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Uri)
    $text = ([string]$Uri).Trim()
    if ([string]::IsNullOrWhiteSpace($text)) { throw 'A Microsoft Graph request URI is required.' }
    $base = 'https://graph.microsoft.com'
    if ($text -match '^https?://') {
        try {
            $parsed = [uri]$text
            $path = $parsed.AbsolutePath
            if ($path -match '(?i)^/(v1\.0|beta)(/|$)') { return $text }
            $prefix = '{0}://{1}' -f $parsed.Scheme, $parsed.Authority
            if ([string]::IsNullOrEmpty($path) -or $path -eq '/') { return ($prefix + '/v1.0' + $parsed.Query) }
            return ($prefix + '/v1.0' + $path + $parsed.Query)
        } catch { return $text }
    }
    if ($text -match '(?i)^/?(v1\.0|beta)(/|$)') {
        if ($text.StartsWith('/')) { return ($base + $text) }
        return ($base + '/' + $text)
    }
    if ($text.StartsWith('/')) { return ($base + '/v1.0' + $text) }
    return ($base + '/v1.0/' + $text.TrimStart('/'))
}

function Invoke-OnboardGraphRequest {
    <# Single entry point for Graph requests made by setup.ps1 (read-only tenant inventory calls). #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Method,
        [Parameter(Mandatory)][string]$Uri,
        [string]$Body,
        [string]$ContentType,
        [hashtable]$Headers,
        [string]$OutputType
    )
    $normalized = Resolve-SetupGraphUri -Uri $Uri
    $call = @{ Method = $Method; Uri = $normalized; ErrorAction = 'Stop' }
    if ($PSBoundParameters.ContainsKey('Body')) { $call['Body'] = $Body }
    if ($PSBoundParameters.ContainsKey('ContentType')) { $call['ContentType'] = $ContentType }
    if ($PSBoundParameters.ContainsKey('Headers')) { $call['Headers'] = $Headers }
    if ($PSBoundParameters.ContainsKey('OutputType')) { $call['OutputType'] = $OutputType }
    for ($attempt = 1; ; $attempt++) {
        try { return (Invoke-MgGraphRequest @call) } catch {
            $msg = [string]$_.Exception.Message
            $transient = ($msg -match '(?i)429|throttl|timeout|temporar|\b50[234]\b')
            if (-not $transient -or $attempt -ge 3) { throw }
            Start-Sleep -Milliseconds (400 * $attempt)
        }
    }
}

function Get-SetupGraphCollection {
    <# Returns all items from a Microsoft Graph collection, following @odata.nextLink paging. #>
    param([Parameter(Mandatory)][string]$Uri, [int]$MaxPages = 100)
    $items = [System.Collections.Generic.List[object]]::new()
    $next = $Uri
    $guard = 0
    while ($next -and $guard -lt $MaxPages) {
        $guard++
        $resp = Invoke-OnboardGraphRequest -Method GET -Uri $next -OutputType PSObject
        if ($null -eq $resp) { break }
        $values = $null
        try { $values = $resp.value } catch { $values = $null }
        if ($null -ne $values) { foreach ($v in @($values)) { $items.Add($v) } }
        $next = $null
        try { $next = $resp.'@odata.nextLink' } catch { $next = $null }
    }
    return @($items)
}

function Get-SetupTenantLicenseInventory {
    <#
        Connects interactively with the least-privilege read-only Organization.Read.All scope, reads
        /subscribedSkus and returns Total/Assigned/Available inventory rows. Stores no credentials.
    #>
    param([string]$TenantId = '')
    $result = [pscustomobject]@{ Ok = $false; Licenses = @(); Account = ''; Error = $null }
    try {
        $module = Get-Module -ListAvailable -Name 'Microsoft.Graph.Authentication' | Sort-Object Version -Descending | Select-Object -First 1
        if (-not $module) { throw 'Microsoft.Graph.Authentication is not installed. Run: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser' }
        if (-not (Get-Module -Name 'Microsoft.Graph.Authentication')) { Import-Module -Name 'Microsoft.Graph.Authentication' -ErrorAction Stop }
        $existing = $null
        try { $existing = Get-MgContext -ErrorAction SilentlyContinue } catch { $existing = $null }
        if ($existing) { try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch { } }
        $params = @{ Scopes = @('Organization.Read.All'); NoWelcome = $true }
        if (-not [string]::IsNullOrWhiteSpace($TenantId)) { $params['TenantId'] = $TenantId.Trim() }
        Connect-MgGraph @params | Out-Null
        $ctx = Get-MgContext -ErrorAction Stop
        if (-not $ctx) { throw 'Connect-MgGraph did not return a context.' }
        $result.Account = [string]$ctx.Account
        $raw = @(Get-SetupGraphCollection -Uri '/subscribedSkus?$select=id,skuId,skuPartNumber,appliesTo,consumedUnits,capabilityStatus,prepaidUnits')
        $result.Licenses = @(ConvertFrom-SetupSubscribedSkus -Skus $raw)
        $result.Ok = $true
    } catch {
        $result.Error = [string]$_.Exception.Message
    }
    return $result
}

function Add-SetupCatalogLicenseForTenantSku {
    <# Adds a friendly catalog entry for a tenant SKU part number when absent and returns its key. #>
    param($Model, [string]$SkuPartNumber)
    if ($null -eq $Model -or [string]::IsNullOrWhiteSpace($SkuPartNumber)) { return '' }
    $sp = $SkuPartNumber.Trim().ToUpperInvariant()
    foreach ($lic in @($Model['licenses'])) {
        if ($null -ne $lic -and ([string](Get-MapText $lic 'skuPartNumber')) -ieq $sp) { return (Get-MapText $lic 'key') }
    }
    $base = ($sp -replace '[^A-Za-z0-9._-]', '-').ToLowerInvariant()
    if ([string]::IsNullOrWhiteSpace($base)) { $base = 'sku' }
    if ($base -notmatch '^[A-Za-z0-9]') { $base = 'sku-' + $base }
    $used = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($lic in @($Model['licenses'])) { $k = Get-MapText $lic 'key'; if ($k) { [void]$used.Add($k) } }
    $key = $base
    $suffix = 2
    while (-not $used.Add($key)) { $key = '{0}-{1}' -f $base, $suffix; $suffix++ }
    $items = @($Model['licenses'])
    $items += [ordered]@{ key = $key; displayName = $sp; skuPartNumber = $sp; disabledPlans = @() }
    $Model['licenses'] = @($items)
    return $key
}

function Remove-SetupCatalogLicenseByKey {
    <# Removes a catalog license only when no department references it as a default licenseKey. #>
    param($Model, [string]$Key)
    if ($null -eq $Model -or [string]::IsNullOrWhiteSpace($Key)) { return [pscustomobject]@{ Removed = $false; Reason = 'No license key.' } }
    foreach ($dept in @($Model['departments'])) {
        if ($null -eq $dept) { continue }
        foreach ($lk in @(Get-MapArray $dept 'licenseKeys')) {
            if ([string]$lk -ieq $Key) {
                return [pscustomobject]@{ Removed = $false; Reason = ('License "{0}" is used by department "{1}" defaults. Remove it from the department first.' -f $Key, (Get-MapText $dept 'id')) }
            }
        }
    }
    $keep = @()
    $found = $false
    foreach ($lic in @($Model['licenses'])) {
        if ($null -ne $lic -and ([string](Get-MapText $lic 'key')) -ieq $Key) { $found = $true; continue }
        $keep += $lic
    }
    if (-not $found) { return [pscustomobject]@{ Removed = $false; Reason = ('License "{0}" is not in the catalog.' -f $Key) } }
    $Model['licenses'] = @($keep)
    return [pscustomobject]@{ Removed = $true; Reason = '' }
}

function Get-SetupCatalogLicenseBySku {
    param($Model, [string]$SkuPartNumber)
    if ($null -eq $Model -or [string]::IsNullOrWhiteSpace($SkuPartNumber)) { return $null }
    foreach ($lic in @($Model['licenses'])) {
        if ($null -ne $lic -and ([string](Get-MapText $lic 'skuPartNumber')) -ieq $SkuPartNumber) { return $lic }
    }
    return $null
}

function Get-SetupDepartmentLicenseOptions {
    <# Builds department default license checkbox options from the catalog, annotated with tenant availability when loaded. #>
    param($Model, $Inventory)
    $options = [System.Collections.Generic.List[object]]::new()
    if ($null -eq $Model) { return @() }
    foreach ($lic in @($Model['licenses'])) {
        if ($null -eq $lic) { continue }
        $key = Get-MapText $lic 'key'
        if ([string]::IsNullOrWhiteSpace($key)) { continue }
        $display = Get-MapText $lic 'displayName'
        if ([string]::IsNullOrWhiteSpace($display)) { $display = $key }
        $sku = Get-MapText $lic 'skuPartNumber'
        $label = '{0} ({1})' -f $display, $key
        $tooltip = 'License key: {0} | SKU part number: {1}' -f $key, $sku
        $exhausted = $false
        $available = $null
        $total = $null
        if (-not [string]::IsNullOrWhiteSpace($sku) -and @($Inventory).Count -gt 0) {
            $row = Find-SetupTenantRow -Inventory $Inventory -SkuPartNumber $sku
            if ($null -ne $row) {
                $available = [int]$row.Available
                $total = [int]$row.Total
                $exhausted = [bool]$row.Exhausted
                if ($row.Exhausted) { $label += ' - EXHAUSTED ({0}/{1} available)' -f $available, $total }
                elseif ($row.Assignable) { $label += ' - {0}/{1} available' -f $available, $total }
                else { $label += ' - {0}' -f [string]$row.StatusText }
                $tooltip += ' | Tenant: {0}' -f [string]$row.Detail
            } else {
                $label += ' - not in tenant'
            }
        }
        $options.Add([pscustomobject]@{
                Key       = $key
                Label     = $label
                Exhausted = [bool]$exhausted
                Available = $available
                Total     = $total
                ToolTip   = $tooltip
            })
    }
    return @($options)
}

function ConvertTo-OrderedData {
    param($Value)
    if ($null -eq $Value) { return $null }
    if ($Value -is [System.Collections.IDictionary]) {
        $map = [ordered]@{}
        foreach ($k in @($Value.Keys)) { $map[[string]$k] = ConvertTo-OrderedData $Value[$k] }
        return $map
    }
    if ($Value -is [pscustomobject]) {
        $map = [ordered]@{}
        foreach ($p in $Value.PSObject.Properties) { $map[[string]$p.Name] = ConvertTo-OrderedData $p.Value }
        return $map
    }
    if (($Value -is [System.Collections.IEnumerable]) -and -not ($Value -is [string])) {
        $list = [System.Collections.Generic.List[object]]::new()
        foreach ($item in $Value) { $list.Add((ConvertTo-OrderedData $item)) }
        # Keep arrays as arrays (including empty and single-item arrays) instead of
        # letting PowerShell unroll them into $null or a scalar.
        return ,([object[]]$list.ToArray())
    }
    return $Value
}

function Get-MapValue {
    param($Map, [string]$Key, $Default = '')
    if ($null -eq $Map) { return $Default }
    if ($Map -is [System.Collections.IDictionary]) {
        if ($Map.Contains($Key)) {
            $v = $Map[$Key]
            if ($null -eq $v) { return $Default }
            return $v
        }
    }
    return $Default
}

function Get-MapText {
    param($Map, [string]$Key, [string]$Default = '')
    return [string](Get-MapValue -Map $Map -Key $Key -Default $Default)
}

function Get-MapBool {
    param($Map, [string]$Key, [bool]$Default = $false)
    $v = Get-MapValue -Map $Map -Key $Key -Default $Default
    if ($v -is [bool]) { return $v }
    $s = ([string]$v).Trim().ToLowerInvariant()
    if ($s -eq 'true' -or $s -eq '1' -or $s -eq 'yes') { return $true }
    return $false
}

function Get-MapInt {
    param($Map, [string]$Key, [int]$Default = 0)
    $n = 0
    if ([int]::TryParse(([string](Get-MapValue -Map $Map -Key $Key -Default $Default)).Trim(), [ref]$n)) { return $n }
    return $Default
}

function Get-MapArray {
    param($Map, [string]$Key)
    $v = Get-MapValue -Map $Map -Key $Key -Default @()
    if ($null -eq $v) { return @() }
    if ($v -is [System.Collections.IDictionary] -or $v -is [pscustomobject]) { return @($v) }
    if ($v -is [string]) { return @($v) }
    return @($v)
}

function Merge-DefaultKeys {
    param($Target, $Defaults)
    if ($null -eq $Target -or -not ($Target -is [System.Collections.IDictionary])) { return }
    if ($null -eq $Defaults -or -not ($Defaults -is [System.Collections.IDictionary])) { return }
    foreach ($k in @($Defaults.Keys)) {
        $dv = $Defaults[$k]
        if (-not $Target.Contains($k) -or $null -eq $Target[$k]) {
            if ($dv -is [System.Collections.IDictionary]) {
                $child = [ordered]@{}
                Merge-DefaultKeys -Target $child -Defaults $dv
                $Target[$k] = $child
            } else {
                $Target[$k] = $dv
            }
        } elseif ($dv -is [System.Collections.IDictionary] -and $Target[$k] -is [System.Collections.IDictionary]) {
            Merge-DefaultKeys -Target $Target[$k] -Defaults $dv
        }
    }
}

function Assert-MapSection {
    param($Map, [string]$Key, [string]$Label)
    if (-not $Map.Contains($Key) -or $null -eq $Map[$Key]) {
        $Map[$Key] = [ordered]@{}
        return
    }
    if (-not ($Map[$Key] -is [System.Collections.IDictionary])) {
        throw ("Configuration section '{0}' must be a JSON object." -f $Label)
    }
}

function Assert-ListSection {
    param($Map, [string]$Key, [string]$Label)
    if (-not $Map.Contains($Key) -or $null -eq $Map[$Key]) {
        $Map[$Key] = @()
        return
    }
    if (-not ($Map[$Key] -is [System.Collections.IList])) {
        throw ("Configuration section '{0}' must be a JSON array." -f $Label)
    }
}

function Initialize-ModelDefaults {
    param($Model, $Defaults)
    if (-not ($Model -is [System.Collections.IDictionary])) {
        throw 'The configuration root must be a JSON object.'
    }
    Merge-DefaultKeys -Target $Model -Defaults $Defaults
    foreach ($mapKey in @('organization', 'username', 'defaults', 'requirements', 'password', 'options', 'safety', 'logging')) {
        Assert-MapSection -Map $Model -Key $mapKey -Label $mapKey
    }
    foreach ($listKey in @('usageLocations', 'locations', 'licenses', 'groups', 'departments')) {
        Assert-ListSection -Map $Model -Key $listKey -Label $listKey
    }
    $u = $Model['username']
    Assert-MapSection -Map $u -Key 'collision' -Label 'username.collision'
    Assert-ListSection -Map $u -Key 'formats' -Label 'username.formats'
    Assert-ListSection -Map $u -Key 'reserved' -Label 'username.reserved'
    $opt = $Model['options']
    foreach ($optKey in @('contractor', 'temporaryAccessPass', 'lifecycle', 'retry', 'copyAccess', 'approval')) {
        Assert-MapSection -Map $opt -Key $optKey -Label ('options.' + $optKey)
    }
    Assert-MapSection -Map $opt['approval'] -Key 'webhook' -Label 'options.approval.webhook'
}

function Split-MultiText {
    param([string]$Text, [string]$SeparatorPattern = '[\r\n,;]+')
    if ([string]::IsNullOrWhiteSpace($Text)) { return @() }
    $parts = @($Text -split $SeparatorPattern | ForEach-Object { ([string]$_).Trim() } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    return @($parts)
}

function Split-Lines {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return @() }
    $parts = @($Text -split '[\r\n]+' | ForEach-Object { ([string]$_).Trim() } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    return @($parts)
}

function Get-Checked {
    param($Box)
    return ($null -ne $Box -and $Box.IsChecked -eq $true)
}

function Set-Checked {
    param($Box, [bool]$Value)
    if ($null -ne $Box) { $Box.IsChecked = $Value }
}

function Set-Status {
    param([string]$Text)
    $script:SetupStatusText.Text = $Text
}

function Set-SetupDirtyState {
    <# Sets the unsaved-changes indicator shown in the status bar. #>
    param([bool]$Dirty)
    $script:HasUnsavedChanges = $Dirty
    if ($null -eq $script:DirtyStateText) { return }
    if ($Dirty) {
        $script:DirtyStateText.Text = 'Unsaved changes'
        $script:DirtyStateText.Foreground = [System.Windows.Media.Brushes]::DarkGoldenrod
    } else {
        $script:DirtyStateText.Text = 'No unsaved changes'
        $script:DirtyStateText.Foreground = [System.Windows.Media.Brushes]::ForestGreen
    }
}

function Update-SetupDirtyStateOnEdit {
    <# Marks the configuration dirty when the user changes a field or a list entry. #>
    if ($null -eq $script:Model) { return }
    if ($script:IsLoadingLists -or $script:SuppressDirtyTracking -or $script:SuppressCountryFilter) { return }
    if (-not $script:HasUnsavedChanges) { Set-SetupDirtyState -Dirty $true }
}

function Get-SetupUniqueValue {
    <# Returns Base when it is unused, otherwise Base + separator + the first free number (2, 3, ...). #>
    param([string[]]$Existing, [string]$Base, [string]$Separator = '-')
    $used = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($v in @($Existing)) {
        if ($null -ne $v) { [void]$used.Add([string]$v) }
    }
    $baseText = [string]$Base
    if (-not $used.Contains($baseText)) { return $baseText }
    $n = 2
    while ($true) {
        $candidate = '{0}{1}{2}' -f $baseText, $Separator, $n
        if (-not $used.Contains($candidate)) { return $candidate }
        $n++
    }
}

function Set-SetupUsageDefaultFlag {
    <# Marks one usage location as the default and clears the flag on every other row so at most one stays default. #>
    param([int]$Index, [bool]$IsDefault)
    if ($null -eq $script:Model) { return }
    $items = @($script:Model['usageLocations'])
    if ($Index -lt 0 -or $Index -ge $items.Count) { return }
    if ($IsDefault) {
        for ($i = 0; $i -lt $items.Count; $i++) {
            if ($i -ne $Index -and $null -ne $items[$i]) { $items[$i]['default'] = $false }
        }
    }
    if ($null -ne $items[$Index]) { $items[$Index]['default'] = $IsDefault }
}

function Get-JsonFromModel {
    return ($script:Model | ConvertTo-Json -Depth 20)
}

function Add-SetupCheckBox {
    param($Panel, [string]$Text, [string]$Tag, [bool]$Checked = $false, [string]$ToolTip = '')
    if ($null -eq $Panel) { return $null }
    $cb = New-Object System.Windows.Controls.CheckBox
    $cb.Content = $Text
    $cb.Tag = $Tag
    $cb.IsChecked = $Checked
    $cb.Margin = New-Object System.Windows.Thickness(0, 3, 0, 3)
    $cb.VerticalContentAlignment = [System.Windows.VerticalAlignment]::Center
    if (-not [string]::IsNullOrWhiteSpace($ToolTip)) { $cb.ToolTip = $ToolTip }
    [void]$Panel.Children.Add($cb)
    return $cb
}

function Update-ListSources {
    # Refresh combo boxes and selection lists that depend on list values. Current selections are
    # captured before ItemsSource is replaced and restored afterwards so list edits elsewhere never
    # blank the default department/location or the department default license/group checkboxes.
    $prevDeptId = [string]$script:DefaultsDepartmentCombo.SelectedValue
    $prevLocId = [string]$script:DefaultsLocationCombo.SelectedValue
    $prevDeptLocId = [string]$script:DeptDefaultLocationCombo.SelectedValue
    $prevUsageIdx = [int]$script:UsageList.SelectedIndex
    $prevLocationIdx = [int]$script:LocationList.SelectedIndex
    $prevLicenseIdx = [int]$script:LicenseList.SelectedIndex
    $prevGroupIdx = [int]$script:GroupList.SelectedIndex
    $prevDeptIdx = [int]$script:DeptList.SelectedIndex
    $prevFormatIdx = [int]$script:FormatList.SelectedIndex
    $checkedLicKeys = @(Get-SetupCheckPanelKeys -Panel $script:DeptLicenseKeysPanel)
    $checkedGrpKeys = @(Get-SetupCheckPanelKeys -Panel $script:DeptGroupKeysPanel)

    $script:IsLoadingLists = $true
    try {
        $deptItems = @()
        $deptItems += [pscustomobject]@{ Id = ''; Label = '(none)' }
        foreach ($d in @($script:Model['departments'])) {
            $deptItems += [pscustomobject]@{ Id = [string](Get-MapText $d 'id'); Label = ('{0} - {1}' -f (Get-MapText $d 'id'), (Get-MapText $d 'name')) }
        }
        $locItems = @()
        $locItems += [pscustomobject]@{ Id = ''; Label = '(none)' }
        foreach ($l in @($script:Model['locations'])) {
            $locItems += [pscustomobject]@{ Id = [string](Get-MapText $l 'id'); Label = ('{0} - {1}' -f (Get-MapText $l 'id'), (Get-MapText $l 'name')) }
        }
        $script:DefaultsDepartmentCombo.ItemsSource = @($deptItems)
        $script:DefaultsLocationCombo.ItemsSource = @($locItems)
        $script:DeptDefaultLocationCombo.ItemsSource = @($locItems)

        $script:UsageList.ItemsSource = @(@($script:Model['usageLocations']) | ForEach-Object { '{0} - {1}{2}' -f (Get-MapText $_ 'code'), (Get-MapText $_ 'name'), $(if (Get-MapBool $_ 'default' $false) { ' (default)' } else { '' }) })
        $script:LocationList.ItemsSource = @(@($script:Model['locations']) | ForEach-Object { '{0} - {1}' -f (Get-MapText $_ 'id'), (Get-MapText $_ 'name') })
        $script:LicenseList.ItemsSource = @(@($script:Model['licenses']) | ForEach-Object { '{0} - {1} ({2})' -f (Get-MapText $_ 'key'), (Get-MapText $_ 'displayName'), (Get-MapText $_ 'skuPartNumber') })
        $script:GroupList.ItemsSource = @(@($script:Model['groups']) | ForEach-Object { '{0} - {1}' -f (Get-MapText $_ 'key'), (Get-MapText $_ 'displayName') })
        $script:DeptList.ItemsSource = @(@($script:Model['departments']) | ForEach-Object { '{0} - {1}' -f (Get-MapText $_ 'id'), (Get-MapText $_ 'name') })
        $formats = @($script:Model['username']['formats'])
        $script:FormatList.ItemsSource = @($formats | ForEach-Object { '{0} - {1} [{2}]{3}' -f (Get-MapText $_ 'id'), (Get-MapText $_ 'pattern'), (Get-MapText $_ 'label'), $(if (Get-MapBool $_ 'enabled' $true) { '' } else { ' (disabled)' }) })

        # Restore combo selections if the value still exists in the rebuilt list.
        if ($prevDeptId -and @($deptItems | Where-Object { $_.Id -eq $prevDeptId }).Count -gt 0) { $script:DefaultsDepartmentCombo.SelectedValue = $prevDeptId }
        elseif (-not $prevDeptId) { $script:DefaultsDepartmentCombo.SelectedValue = '' }
        if ($prevLocId -and @($locItems | Where-Object { $_.Id -eq $prevLocId }).Count -gt 0) { $script:DefaultsLocationCombo.SelectedValue = $prevLocId }
        elseif (-not $prevLocId) { $script:DefaultsLocationCombo.SelectedValue = '' }
        if ($prevDeptLocId -and @($locItems | Where-Object { $_.Id -eq $prevDeptLocId }).Count -gt 0) { $script:DeptDefaultLocationCombo.SelectedValue = $prevDeptLocId }
        elseif (-not $prevDeptLocId) { $script:DeptDefaultLocationCombo.SelectedValue = '' }

        # Restore list selections while selection-changed handlers are still suppressed.
        if ($prevUsageIdx -ge 0 -and $prevUsageIdx -lt @($script:UsageList.Items).Count) { $script:UsageList.SelectedIndex = $prevUsageIdx }
        if ($prevLocationIdx -ge 0 -and $prevLocationIdx -lt @($script:LocationList.Items).Count) { $script:LocationList.SelectedIndex = $prevLocationIdx }
        if ($prevLicenseIdx -ge 0 -and $prevLicenseIdx -lt @($script:LicenseList.Items).Count) { $script:LicenseList.SelectedIndex = $prevLicenseIdx }
        if ($prevGroupIdx -ge 0 -and $prevGroupIdx -lt @($script:GroupList.Items).Count) { $script:GroupList.SelectedIndex = $prevGroupIdx }
        if ($prevDeptIdx -ge 0 -and $prevDeptIdx -lt @($script:DeptList.Items).Count) { $script:DeptList.SelectedIndex = $prevDeptIdx }
        if ($prevFormatIdx -ge 0 -and $prevFormatIdx -lt @($script:FormatList.Items).Count) { $script:FormatList.SelectedIndex = $prevFormatIdx }

        # Rebuild department default license/group checkbox lists from the catalogs, preserving
        # any checks already made in the editor.
        $script:DeptLicenseKeysPanel.Children.Clear()
        $licSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($k in @($checkedLicKeys)) { if ($k) { [void]$licSet.Add($k) } }
        foreach ($opt in @(Get-SetupDepartmentLicenseOptions -Model $script:Model -Inventory $script:TenantInventory)) {
            $null = Add-SetupCheckBox -Panel $script:DeptLicenseKeysPanel -Text ([string]$opt.Label) -Tag ([string]$opt.Key) -Checked ($licSet.Contains([string]$opt.Key)) -ToolTip ([string]$opt.ToolTip)
        }
        $script:DeptGroupKeysPanel.Children.Clear()
        $grpSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($k in @($checkedGrpKeys)) { if ($k) { [void]$grpSet.Add($k) } }
        foreach ($g in @($script:Model['groups'])) {
            $k = Get-MapText $g 'key'
            if ([string]::IsNullOrWhiteSpace($k)) { continue }
            $label = '{0} ({1})' -f (Get-MapText $g 'displayName'), $k
            $null = Add-SetupCheckBox -Panel $script:DeptGroupKeysPanel -Text $label -Tag $k -Checked ($grpSet.Contains($k)) -ToolTip ('Group key: {0}' -f $k)
        }
    } finally {
        $script:IsLoadingLists = $false
    }
}

function Clear-ListSelectors {
    $script:IsLoadingLists = $true
    try {
        $script:UsageList.SelectedIndex = -1
        $script:LocationList.SelectedIndex = -1
        $script:LicenseList.SelectedIndex = -1
        $script:GroupList.SelectedIndex = -1
        $script:DeptList.SelectedIndex = -1
        $script:FormatList.SelectedIndex = -1
    } finally {
        $script:IsLoadingLists = $false
    }
}

function Load-ListEditors {
    Update-ListSources
    $script:UsageList.SelectedIndex = $(if (@($script:UsageList.Items).Count -gt 0) { 0 } else { -1 })
    $script:LocationList.SelectedIndex = $(if (@($script:LocationList.Items).Count -gt 0) { 0 } else { -1 })
    $script:LicenseList.SelectedIndex = $(if (@($script:LicenseList.Items).Count -gt 0) { 0 } else { -1 })
    $script:GroupList.SelectedIndex = $(if (@($script:GroupList.Items).Count -gt 0) { 0 } else { -1 })
    $script:DeptList.SelectedIndex = $(if (@($script:DeptList.Items).Count -gt 0) { 0 } else { -1 })
    $script:FormatList.SelectedIndex = $(if (@($script:FormatList.Items).Count -gt 0) { 0 } else { -1 })
    Load-FormatEditor
    Load-UsageEditor
    Load-LocationEditor
    Load-LicenseEditor
    Load-GroupEditor
    Load-DeptEditor
}

function Load-ConfigIntoUi {
    $m = $script:Model
    $org = $m['organization']
    $script:OrgDisplayName.Text = Get-MapText $org 'displayName'
    $script:OrgCompanyName.Text = Get-MapText $org 'companyName'
    $script:OrgDefaultDomain.Text = Get-MapText $org 'defaultDomain'
    Set-CountryComboCode -Combo $script:OrgDefaultUsageLocation -Code (Get-MapText $org 'defaultUsageLocation')
    $script:OrgDefaultLanguage.Text = Get-MapText $org 'defaultLanguage'
    $script:OrgLogoPath.Text = Get-MapText $org 'logoPath'
    $script:OrgAllowedDomains.Text = (@(Get-MapArray $org 'allowedDomains') -join [Environment]::NewLine)

    $defs = $m['defaults']
    $script:DefaultsAccountEnabledCheck.IsChecked = Get-MapBool $defs 'accountEnabled' $true
    $req = $m['requirements']
    $script:ReqDepartmentCheck.IsChecked = Get-MapBool $req 'requireDepartment' $true
    $script:ReqLocationCheck.IsChecked = Get-MapBool $req 'requireLocation' $true
    $script:ReqJobTitleCheck.IsChecked = Get-MapBool $req 'requireJobTitle' $true
    $script:ReqManagerCheck.IsChecked = Get-MapBool $req 'requireManager' $false
    $script:ReqLicenseCheck.IsChecked = Get-MapBool $req 'requireLicense' $true
    $script:ReqGroupCheck.IsChecked = Get-MapBool $req 'requireAtLeastOneGroup' $true

    $pwd = $m['password']
    $script:PasswordLengthInput.Text = [string](Get-MapInt $pwd 'length' 16)
    $script:PasswordWordCountInput.Text = [string](Get-MapInt $pwd 'wordCount' 4)
    $script:PasswordStyleCombo.ItemsSource = @('memorable', 'random')
    $style = Get-MapText $pwd 'style' 'memorable'
    if ($style -notin @('memorable', 'random')) { $style = 'memorable' }
    $script:PasswordStyleCombo.SelectedItem = $style
    $script:PasswordSeparatorCombo.ItemsSource = @('-', ',', '.')
    $sep = Get-MapText $pwd 'separator' '-'
    if ($sep -notin @('-', ',', '.')) { $sep = '-' }
    $script:PasswordSeparatorCombo.SelectedItem = $sep
    $script:PasswordRequireChangeCheck.IsChecked = Get-MapBool $pwd 'requireChangeNextSignIn' $true

    $safety = $m['safety']
    $script:SafetyDryRunCheck.IsChecked = Get-MapBool $safety 'dryRunDefault' $true
    $script:SafetyTypedConfirmCheck.IsChecked = Get-MapBool $safety 'requireTypedConfirmation' $true
    $script:SafetyMaxCreatesInput.Text = [string](Get-MapInt $safety 'maxCreatesPerSession' 10)
    $script:LoggingWriteJsonCheck.IsChecked = Get-MapBool $m['logging'] 'writeJsonSummary' $true

    $u = $m['username']
    $script:UsernameLowercaseCheck.IsChecked = Get-MapBool $u 'lowercase' $true
    $script:UsernameStripDiacriticsCheck.IsChecked = Get-MapBool $u 'stripDiacritics' $true
    $script:UsernameMaxLengthInput.Text = [string](Get-MapInt $u 'maxLength' 64)
    $collision = Get-MapValue $u 'collision' $null
    $script:CollisionMaxAttemptsInput.Text = [string](Get-MapInt $collision 'maxAttempts' 25)
    $script:CollisionSuffixStartInput.Text = [string](Get-MapInt $collision 'suffixStart' 1)
    $script:ReservedInput.Text = (@(Get-MapArray $u 'reserved') -join [Environment]::NewLine)

    $opt = $m['options']
    $script:OptPermissionProfileCombo.ItemsSource = @('provisioning', 'readonly')
    $profile = Get-MapText $opt 'permissionProfile' 'provisioning'
    if ($profile -notin @('provisioning', 'readonly')) { $profile = 'provisioning' }
    $script:OptPermissionProfileCombo.SelectedItem = $profile
    $script:OptHideGroupLicensesCheck.IsChecked = Get-MapBool $opt 'hideGroupAssignedLicenses' $false
    $contractor = Get-MapValue $opt 'contractor' $null
    $script:ContractorEnabledCheck.IsChecked = Get-MapBool $contractor 'enabled' $true
    $script:ContractorExcludeInput.Text = (@(Get-MapArray $contractor 'excludeGroupKeys') -join ', ')
    $script:ContractorExtraInput.Text = (@(Get-MapArray $contractor 'extraGroupKeys') -join ', ')
    $copy = Get-MapValue $opt 'copyAccess' $null
    $script:CopyEnabledCheck.IsChecked = Get-MapBool $copy 'enabled' $true
    $script:CopyExcludeInput.Text = (@(Get-MapArray $copy 'excludeGroupKeys') -join ', ')
    $tap = Get-MapValue $opt 'temporaryAccessPass' $null
    $script:TapEnabledCheck.IsChecked = Get-MapBool $tap 'enabled' $true
    $script:TapLifetimeInput.Text = [string](Get-MapInt $tap 'defaultLifetimeMinutes' 60)
    $script:TapOneTimeCheck.IsChecked = Get-MapBool $tap 'defaultOneTimeUse' $true
    $life = Get-MapValue $opt 'lifecycle' $null
    $script:LifecycleEnabledCheck.IsChecked = Get-MapBool $life 'enabled' $true
    $retry = Get-MapValue $opt 'retry' $null
    $script:RetryMaxAttemptsInput.Text = [string](Get-MapInt $retry 'maxAttempts' 4)
    $script:RetryBaseDelayInput.Text = [string](Get-MapInt $retry 'baseDelayMs' 500)
    $script:RetryMaxDelayInput.Text = [string](Get-MapInt $retry 'maxDelayMs' 30000)
    $approval = Get-MapValue $opt 'approval' $null
    $script:ApprovalRequireTicketCheck.IsChecked = Get-MapBool $approval 'requireTicket' $false
    $webhook = Get-MapValue $approval 'webhook' $null
    $script:WebhookEnabledCheck.IsChecked = Get-MapBool $webhook 'enabled' $false
    $script:WebhookUrlInput.Text = Get-MapText $webhook 'url'
    $script:WebhookTimeoutInput.Text = [string](Get-MapInt $webhook 'timeoutSeconds' 10)
    $script:WebhookBlockCheck.IsChecked = Get-MapBool $webhook 'blockOnFailure' $false
    $script:WebhookIncludePlanCheck.IsChecked = Get-MapBool $webhook 'includePlan' $true

    Load-ListEditors
    $deptDefault = Get-MapText $defs 'departmentId'
    $locDefault = Get-MapText $defs 'locationId'
    $script:DefaultsDepartmentCombo.SelectedValue = $deptDefault
    $script:DefaultsLocationCombo.SelectedValue = $locDefault
    $script:JsonPreviewBox.Text = Get-JsonFromModel
    Update-TenantLicenseUi
}

function Update-ModelFromSimpleUi {
    $m = $script:Model
    $org = $m['organization']
    # Keep the exact organization text (do not trim or truncate); names such as "Chris Munn's Labs" must save intact.
    $org['displayName'] = [string]$script:OrgDisplayName.Text
    $org['companyName'] = [string]$script:OrgCompanyName.Text
    $org['defaultDomain'] = [string]$script:OrgDefaultDomain.Text
    $org['defaultUsageLocation'] = Get-CountryComboCode -Combo $script:OrgDefaultUsageLocation
    $org['defaultLanguage'] = [string]$script:OrgDefaultLanguage.Text
    $org['logoPath'] = [string]$script:OrgLogoPath.Text
    $org['allowedDomains'] = @(Split-MultiText ([string]$script:OrgAllowedDomains.Text))

    $defs = $m['defaults']
    $defs['departmentId'] = [string]$script:DefaultsDepartmentCombo.SelectedValue
    $defs['locationId'] = [string]$script:DefaultsLocationCombo.SelectedValue
    $defs['accountEnabled'] = [bool](Get-Checked $script:DefaultsAccountEnabledCheck)

    $req = $m['requirements']
    $req['requireDepartment'] = [bool](Get-Checked $script:ReqDepartmentCheck)
    $req['requireLocation'] = [bool](Get-Checked $script:ReqLocationCheck)
    $req['requireJobTitle'] = [bool](Get-Checked $script:ReqJobTitleCheck)
    $req['requireManager'] = [bool](Get-Checked $script:ReqManagerCheck)
    $req['requireLicense'] = [bool](Get-Checked $script:ReqLicenseCheck)
    $req['requireAtLeastOneGroup'] = [bool](Get-Checked $script:ReqGroupCheck)

    $pwd = $m['password']
    $n = 0
    if ([int]::TryParse(([string]$script:PasswordLengthInput.Text).Trim(), [ref]$n)) { $pwd['length'] = $n }
    if ([int]::TryParse(([string]$script:PasswordWordCountInput.Text).Trim(), [ref]$n)) { $pwd['wordCount'] = $n }
    $pwd['style'] = [string]$script:PasswordStyleCombo.SelectedItem
    $pwd['separator'] = [string]$script:PasswordSeparatorCombo.SelectedItem
    $pwd['requireChangeNextSignIn'] = [bool](Get-Checked $script:PasswordRequireChangeCheck)

    $safety = $m['safety']
    $safety['dryRunDefault'] = [bool](Get-Checked $script:SafetyDryRunCheck)
    $safety['requireTypedConfirmation'] = [bool](Get-Checked $script:SafetyTypedConfirmCheck)
    if ([int]::TryParse(([string]$script:SafetyMaxCreatesInput.Text).Trim(), [ref]$n)) { $safety['maxCreatesPerSession'] = $n }
    $m['logging']['writeJsonSummary'] = [bool](Get-Checked $script:LoggingWriteJsonCheck)

    $u = $m['username']
    $u['lowercase'] = [bool](Get-Checked $script:UsernameLowercaseCheck)
    $u['stripDiacritics'] = [bool](Get-Checked $script:UsernameStripDiacriticsCheck)
    if ([int]::TryParse(([string]$script:UsernameMaxLengthInput.Text).Trim(), [ref]$n)) { $u['maxLength'] = $n }
    if (-not ($u['collision'] -is [System.Collections.IDictionary])) { $u['collision'] = [ordered]@{} }
    if ([int]::TryParse(([string]$script:CollisionMaxAttemptsInput.Text).Trim(), [ref]$n)) { $u['collision']['maxAttempts'] = $n }
    if ([int]::TryParse(([string]$script:CollisionSuffixStartInput.Text).Trim(), [ref]$n)) { $u['collision']['suffixStart'] = $n }
    $u['reserved'] = @(Split-MultiText ([string]$script:ReservedInput.Text))

    $opt = $m['options']
    $opt['permissionProfile'] = [string]$script:OptPermissionProfileCombo.SelectedItem
    $opt['hideGroupAssignedLicenses'] = [bool](Get-Checked $script:OptHideGroupLicensesCheck)
    if (-not ($opt['contractor'] -is [System.Collections.IDictionary])) { $opt['contractor'] = [ordered]@{} }
    $opt['contractor']['enabled'] = [bool](Get-Checked $script:ContractorEnabledCheck)
    $opt['contractor']['excludeGroupKeys'] = @(Split-MultiText ([string]$script:ContractorExcludeInput.Text))
    $opt['contractor']['extraGroupKeys'] = @(Split-MultiText ([string]$script:ContractorExtraInput.Text))
    if (-not ($opt['copyAccess'] -is [System.Collections.IDictionary])) { $opt['copyAccess'] = [ordered]@{} }
    $opt['copyAccess']['enabled'] = [bool](Get-Checked $script:CopyEnabledCheck)
    $opt['copyAccess']['excludeGroupKeys'] = @(Split-MultiText ([string]$script:CopyExcludeInput.Text))
    if (-not ($opt['temporaryAccessPass'] -is [System.Collections.IDictionary])) { $opt['temporaryAccessPass'] = [ordered]@{} }
    $opt['temporaryAccessPass']['enabled'] = [bool](Get-Checked $script:TapEnabledCheck)
    if ([int]::TryParse(([string]$script:TapLifetimeInput.Text).Trim(), [ref]$n)) { $opt['temporaryAccessPass']['defaultLifetimeMinutes'] = $n }
    $opt['temporaryAccessPass']['defaultOneTimeUse'] = [bool](Get-Checked $script:TapOneTimeCheck)
    if (-not ($opt['lifecycle'] -is [System.Collections.IDictionary])) { $opt['lifecycle'] = [ordered]@{} }
    $opt['lifecycle']['enabled'] = [bool](Get-Checked $script:LifecycleEnabledCheck)
    if (-not ($opt['retry'] -is [System.Collections.IDictionary])) { $opt['retry'] = [ordered]@{} }
    if ([int]::TryParse(([string]$script:RetryMaxAttemptsInput.Text).Trim(), [ref]$n)) { $opt['retry']['maxAttempts'] = $n }
    if ([int]::TryParse(([string]$script:RetryBaseDelayInput.Text).Trim(), [ref]$n)) { $opt['retry']['baseDelayMs'] = $n }
    if ([int]::TryParse(([string]$script:RetryMaxDelayInput.Text).Trim(), [ref]$n)) { $opt['retry']['maxDelayMs'] = $n }
    if (-not ($opt['approval'] -is [System.Collections.IDictionary])) { $opt['approval'] = [ordered]@{} }
    $opt['approval']['requireTicket'] = [bool](Get-Checked $script:ApprovalRequireTicketCheck)
    if (-not ($opt['approval']['webhook'] -is [System.Collections.IDictionary])) { $opt['approval']['webhook'] = [ordered]@{} }
    $webhook = $opt['approval']['webhook']
    $webhook['enabled'] = [bool](Get-Checked $script:WebhookEnabledCheck)
    $webhook['url'] = [string]$script:WebhookUrlInput.Text
    if ([int]::TryParse(([string]$script:WebhookTimeoutInput.Text).Trim(), [ref]$n)) { $webhook['timeoutSeconds'] = $n }
    $webhook['blockOnFailure'] = [bool](Get-Checked $script:WebhookBlockCheck)
    $webhook['includePlan'] = [bool](Get-Checked $script:WebhookIncludePlanCheck)
}

# ---- List editor load/sync functions ---------------------------------------------------------------
function Sync-FormatEditor {
    $idx = [int]$script:FormatList.SelectedIndex
    $formats = @($script:Model['username']['formats'])
    if ($idx -lt 0 -or $idx -ge $formats.Count) { return }
    $f = $formats[$idx]
    $f['id'] = ([string]$script:FormatIdInput.Text).Trim()
    $f['label'] = ([string]$script:FormatLabelInput.Text).Trim()
    $f['pattern'] = ([string]$script:FormatPatternInput.Text).Trim()
    $f['enabled'] = [bool](Get-Checked $script:FormatEnabledCheck)
}
function Load-FormatEditor {
    $prevSuppress = $script:SuppressDirtyTracking
    $script:SuppressDirtyTracking = $true
    try {
        $idx = [int]$script:FormatList.SelectedIndex
        $formats = @($script:Model['username']['formats'])
        if ($idx -lt 0 -or $idx -ge $formats.Count) {
            $script:FormatIdInput.Text = ''; $script:FormatLabelInput.Text = ''; $script:FormatPatternInput.Text = ''; $script:FormatEnabledCheck.IsChecked = $true
            return
        }
        $f = $formats[$idx]
        $script:FormatIdInput.Text = Get-MapText $f 'id'
        $script:FormatLabelInput.Text = Get-MapText $f 'label'
        $script:FormatPatternInput.Text = Get-MapText $f 'pattern'
        $script:FormatEnabledCheck.IsChecked = Get-MapBool $f 'enabled' $true
    } finally {
        $script:SuppressDirtyTracking = $prevSuppress
    }
}

function Sync-UsageEditor {
    $idx = [int]$script:UsageList.SelectedIndex
    $items = @($script:Model['usageLocations'])
    if ($idx -lt 0 -or $idx -ge $items.Count) { return }
    $it = $items[$idx]
    $code = Resolve-CountryCode -Text ([string]$script:UsageCountryCombo.Text)
    $country = Get-CountryByCode -Code $code
    if ($null -ne $country) {
        $name = [string]$country.Name
    } else {
        $oldCode = Get-MapText $it 'code'
        if ($oldCode -ieq $code) { $name = Get-MapText $it 'name' } else { $name = $code }
        if ([string]::IsNullOrWhiteSpace($name)) { $name = $code }
    }
    $it['code'] = $code
    $it['name'] = $name
    Set-SetupUsageDefaultFlag -Index $idx -IsDefault ([bool](Get-Checked $script:UsageDefaultCheck))
}
function Load-UsageEditor {
    $prevSuppress = $script:SuppressDirtyTracking
    $prevUsageDefault = $script:SuppressUsageDefaultEvents
    $script:SuppressDirtyTracking = $true
    $script:SuppressUsageDefaultEvents = $true
    try {
        $idx = [int]$script:UsageList.SelectedIndex
        $items = @($script:Model['usageLocations'])
        if ($idx -lt 0 -or $idx -ge $items.Count) {
            Set-CountryComboCode -Combo $script:UsageCountryCombo -Code ''
            $script:UsageDefaultCheck.IsChecked = $false
            return
        }
        $it = $items[$idx]
        Set-CountryComboCode -Combo $script:UsageCountryCombo -Code (Get-MapText $it 'code')
        $script:UsageDefaultCheck.IsChecked = Get-MapBool $it 'default' $false
    } finally {
        $script:SuppressUsageDefaultEvents = $prevUsageDefault
        $script:SuppressDirtyTracking = $prevSuppress
    }
}

function Get-SetupNextUsageLocationCountry {
    <# Returns a valid country not already in the usage-location catalog for a newly added row. #>
    param($Model)
    $used = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    if ($null -ne $Model -and $null -ne $Model['usageLocations']) {
        foreach ($u in @($Model['usageLocations'])) {
            if ($null -eq $u) { continue }
            $code = ([string](Get-MapText $u 'code')).Trim()
            if (-not [string]::IsNullOrWhiteSpace($code)) { [void]$used.Add($code) }
        }
    }
    foreach ($code in @('US', 'GB', 'CA', 'AU', 'NZ', 'IE', 'DE', 'FR', 'ZA', 'IT')) {
        if (-not $used.Contains($code)) {
            $c = Get-CountryByCode -Code $code
            if ($null -ne $c) { return $c }
        }
    }
    foreach ($c in @($script:Countries)) {
        if (-not $used.Contains([string]$c.Code)) { return $c }
    }
    return $script:Countries[0]
}

function Update-SetupSelectedUsageLocation {
    <# Applies the country chosen in the usage-location picker to the selected row immediately. #>
    if ($script:IsLoadingLists -or $script:SuppressCountryFilter) { return }
    $idx = [int]$script:UsageList.SelectedIndex
    $items = @($script:Model['usageLocations'])
    if ($idx -lt 0 -or $idx -ge $items.Count) { return }
    $code = Resolve-CountryCode -Text ([string]$script:UsageCountryCombo.Text)
    if ([string]::IsNullOrWhiteSpace($code)) { return }
    Sync-UsageEditor
    Update-ListSources
    $script:UsageList.SelectedIndex = $idx
    Set-CountryComboCode -Combo $script:UsageCountryCombo -Code $code
    Set-Status 'Usage location updated.'
}

function Sync-LocationEditor {
    $idx = [int]$script:LocationList.SelectedIndex
    $items = @($script:Model['locations'])
    if ($idx -lt 0 -or $idx -ge $items.Count) { return }
    $it = $items[$idx]
    $it['id'] = ([string]$script:LocIdInput.Text).Trim()
    $it['name'] = ([string]$script:LocNameInput.Text).Trim()
    $it['usageLocation'] = Get-CountryComboCode -Combo $script:LocUsageInput
    $it['office'] = ([string]$script:LocOfficeInput.Text).Trim()
    $it['companyName'] = ([string]$script:LocCompanyInput.Text).Trim()
    $it['streetAddress'] = ([string]$script:LocStreetInput.Text).Trim()
    $it['city'] = ([string]$script:LocCityInput.Text).Trim()
    $it['state'] = ([string]$script:LocStateInput.Text).Trim()
    $it['postalCode'] = ([string]$script:LocPostalInput.Text).Trim()
    $it['country'] = ([string]$script:LocCountryInput.Text).Trim()
    $it['phone'] = ([string]$script:LocPhoneInput.Text).Trim()
    $it['preferredLanguage'] = ([string]$script:LocLanguageInput.Text).Trim()
}
function Load-LocationEditor {
    $prevSuppress = $script:SuppressDirtyTracking
    $script:SuppressDirtyTracking = $true
    try {
        $idx = [int]$script:LocationList.SelectedIndex
        $items = @($script:Model['locations'])
        if ($idx -lt 0 -or $idx -ge $items.Count) {
            foreach ($b in @($script:LocIdInput, $script:LocNameInput, $script:LocOfficeInput, $script:LocCompanyInput, $script:LocStreetInput, $script:LocCityInput, $script:LocStateInput, $script:LocPostalInput, $script:LocCountryInput, $script:LocPhoneInput, $script:LocLanguageInput)) { $b.Text = '' }
            Set-CountryComboCode -Combo $script:LocUsageInput -Code ''
            return
        }
        $it = $items[$idx]
        $script:LocIdInput.Text = Get-MapText $it 'id'
        $script:LocNameInput.Text = Get-MapText $it 'name'
        Set-CountryComboCode -Combo $script:LocUsageInput -Code (Get-MapText $it 'usageLocation')
        $script:LocOfficeInput.Text = Get-MapText $it 'office'
        $script:LocCompanyInput.Text = Get-MapText $it 'companyName'
        $script:LocStreetInput.Text = Get-MapText $it 'streetAddress'
        $script:LocCityInput.Text = Get-MapText $it 'city'
        $script:LocStateInput.Text = Get-MapText $it 'state'
        $script:LocPostalInput.Text = Get-MapText $it 'postalCode'
        $script:LocCountryInput.Text = Get-MapText $it 'country'
        $script:LocPhoneInput.Text = Get-MapText $it 'phone'
        $script:LocLanguageInput.Text = Get-MapText $it 'preferredLanguage'
    } finally {
        $script:SuppressDirtyTracking = $prevSuppress
    }
}

function Sync-LicenseEditor {
    $idx = [int]$script:LicenseList.SelectedIndex
    $items = @($script:Model['licenses'])
    if ($idx -lt 0 -or $idx -ge $items.Count) { return }
    $it = $items[$idx]
    $it['key'] = ([string]$script:LicKeyInput.Text).Trim()
    $it['displayName'] = ([string]$script:LicDisplayNameInput.Text).Trim()
    $it['skuPartNumber'] = ([string]$script:LicSkuPartInput.Text).Trim()
    $it['disabledPlans'] = @(Split-MultiText ([string]$script:LicDisabledPlansInput.Text))
}
function Load-LicenseEditor {
    $prevSuppress = $script:SuppressDirtyTracking
    $script:SuppressDirtyTracking = $true
    try {
        $idx = [int]$script:LicenseList.SelectedIndex
        $items = @($script:Model['licenses'])
        if ($idx -lt 0 -or $idx -ge $items.Count) {
            $script:LicKeyInput.Text = ''; $script:LicDisplayNameInput.Text = ''; $script:LicSkuPartInput.Text = ''; $script:LicDisabledPlansInput.Text = ''
            return
        }
        $it = $items[$idx]
        $script:LicKeyInput.Text = Get-MapText $it 'key'
        $script:LicDisplayNameInput.Text = Get-MapText $it 'displayName'
        $script:LicSkuPartInput.Text = Get-MapText $it 'skuPartNumber'
        $script:LicDisabledPlansInput.Text = (@(Get-MapArray $it 'disabledPlans') -join ', ')
    } finally {
        $script:SuppressDirtyTracking = $prevSuppress
    }
}

function Sync-GroupEditor {
    $idx = [int]$script:GroupList.SelectedIndex
    $items = @($script:Model['groups'])
    if ($idx -lt 0 -or $idx -ge $items.Count) { return }
    $it = $items[$idx]
    $it['key'] = ([string]$script:GrpKeyInput.Text).Trim()
    $it['displayName'] = ([string]$script:GrpDisplayNameInput.Text).Trim()
    $it['id'] = ([string]$script:GrpIdInput.Text).Trim()
}
function Load-GroupEditor {
    $prevSuppress = $script:SuppressDirtyTracking
    $script:SuppressDirtyTracking = $true
    try {
        $idx = [int]$script:GroupList.SelectedIndex
        $items = @($script:Model['groups'])
        if ($idx -lt 0 -or $idx -ge $items.Count) {
            $script:GrpKeyInput.Text = ''; $script:GrpDisplayNameInput.Text = ''; $script:GrpIdInput.Text = ''
            return
        }
        $it = $items[$idx]
        $script:GrpKeyInput.Text = Get-MapText $it 'key'
        $script:GrpDisplayNameInput.Text = Get-MapText $it 'displayName'
        $script:GrpIdInput.Text = Get-MapText $it 'id'
    } finally {
        $script:SuppressDirtyTracking = $prevSuppress
    }
}

function Sync-DeptEditor {
    $idx = [int]$script:DeptList.SelectedIndex
    $items = @($script:Model['departments'])
    if ($idx -lt 0 -or $idx -ge $items.Count) { return }
    $it = $items[$idx]
    $it['id'] = ([string]$script:DeptIdInput.Text).Trim()
    $it['name'] = ([string]$script:DeptNameInput.Text).Trim()
    $it['defaultLocationId'] = [string]$script:DeptDefaultLocationCombo.SelectedValue
    $it['defaultJobTitle'] = ([string]$script:DeptDefaultJobTitleInput.Text).Trim()
    $it['jobTitles'] = @(Split-Lines ([string]$script:DeptJobTitlesInput.Text))
    $it['licenseSkuPartNumbers'] = @(Split-MultiText ([string]$script:DeptLicenseSkusInput.Text))
    $it['licenseKeys'] = @(Get-SetupCheckPanelKeys -Panel $script:DeptLicenseKeysPanel)
    $it['groupKeys'] = @(Get-SetupCheckPanelKeys -Panel $script:DeptGroupKeysPanel)
}
function Load-DeptEditor {
    $prevSuppress = $script:SuppressDirtyTracking
    $script:SuppressDirtyTracking = $true
    try {
        $idx = [int]$script:DeptList.SelectedIndex
        $items = @($script:Model['departments'])
        Set-SetupCheckPanelSelection -Panel $script:DeptLicenseKeysPanel -Keys @()
        Set-SetupCheckPanelSelection -Panel $script:DeptGroupKeysPanel -Keys @()
        if ($idx -lt 0 -or $idx -ge $items.Count) {
            $script:DeptIdInput.Text = ''; $script:DeptNameInput.Text = ''; $script:DeptDefaultLocationCombo.SelectedValue = ''; $script:DeptDefaultJobTitleInput.Text = ''
            $script:DeptJobTitlesInput.Text = ''; $script:DeptLicenseSkusInput.Text = ''
            return
        }
        $it = $items[$idx]
        $script:DeptIdInput.Text = Get-MapText $it 'id'
        $script:DeptNameInput.Text = Get-MapText $it 'name'
        $script:DeptDefaultLocationCombo.SelectedValue = Get-MapText $it 'defaultLocationId'
        $script:DeptDefaultJobTitleInput.Text = Get-MapText $it 'defaultJobTitle'
        $script:DeptJobTitlesInput.Text = (@(Get-MapArray $it 'jobTitles') -join [Environment]::NewLine)
        $script:DeptLicenseSkusInput.Text = (@(Get-MapArray $it 'licenseSkuPartNumbers') -join [Environment]::NewLine)
        Set-SetupCheckPanelSelection -Panel $script:DeptLicenseKeysPanel -Keys @(Get-MapArray $it 'licenseKeys')
        Set-SetupCheckPanelSelection -Panel $script:DeptGroupKeysPanel -Keys @(Get-MapArray $it 'groupKeys')
    } finally {
        $script:SuppressDirtyTracking = $prevSuppress
    }
}

function Sync-AllEditors {
    if ($null -eq $script:Model) { return }
    try { Sync-FormatEditor } catch { }
    try { Sync-UsageEditor } catch { }
    try { Sync-LocationEditor } catch { }
    try { Sync-LicenseEditor } catch { }
    try { Sync-GroupEditor } catch { }
    try { Sync-DeptEditor } catch { }
}

function Get-SetupCurrentJson {
    <# Syncs every list editor and simple field, updates the model, and returns the JSON that would be saved. #>
    Sync-AllEditors
    Update-ModelFromSimpleUi
    return (Get-JsonFromModel)
}

function Format-SetupValidationOutput {
    <# Removes temp-file paths and header lines from -CheckConfig output so validation dialogs stay readable. #>
    param([string]$Text, [string]$TempPath = '')
    $clean = [System.Collections.Generic.List[string]]::new()
    foreach ($line in @(([string]$Text) -split '\r?\n')) {
        $t = ([string]$line).Trim()
        if ([string]::IsNullOrWhiteSpace($t)) { continue }
        if ($t -match '^Config (OK|INVALID):') { continue }
        if (-not [string]::IsNullOrWhiteSpace($TempPath)) { $t = $t.Replace($TempPath, '').Trim() }
        if ([string]::IsNullOrWhiteSpace($t)) { continue }
        $clean.Add($t)
    }
    return ($clean -join [Environment]::NewLine)
}

function Get-SetupValidationMessages {
    param([string]$Text, [string]$Prefix)
    $messages = [System.Collections.Generic.List[string]]::new()
    $prefixText = [string]$Prefix
    foreach ($line in @(([string]$Text) -split '\r?\n')) {
        $t = ([string]$line).Trim()
        if ($t.StartsWith($prefixText, [System.StringComparison]::OrdinalIgnoreCase)) {
            $msg = $t.Substring($prefixText.Length).Trim()
            if (-not [string]::IsNullOrWhiteSpace($msg)) { $messages.Add($msg) }
        }
    }
    return @($messages.ToArray())
}

function Get-SetupTabIndexForValidationError {
    <# Maps the first validation error to the editor tab that contains the affected fields. #>
    param([string]$Message)
    $m = ([string]$Message).Trim()
    if ([string]::IsNullOrWhiteSpace($m)) { return 0 }
    $rules = @(
        @{ Pattern = '^(Each\s+)?usageLocations\b'; Tab = 2 },
        @{ Pattern = '^(Each\s+)?locations\b'; Tab = 2 },
        @{ Pattern = '^(Each\s+)?username(\.|\b)'; Tab = 1 },
        @{ Pattern = '^(Each\s+)?licenses\b'; Tab = 3 },
        @{ Pattern = '^(Each\s+)?groups\b'; Tab = 3 },
        @{ Pattern = '^(Each\s+)?departments\b'; Tab = 4 },
        @{ Pattern = '^options(\.|\b)'; Tab = 5 }
    )
    foreach ($rule in $rules) {
        if ($m -match [string]$rule.Pattern) { return [int]$rule.Tab }
    }
    return 0
}

function Get-SetupTabName {
    param([int]$Index)
    $titles = @('Organization and defaults', 'Username', 'Locations', 'Licenses and groups', 'Departments', 'Options', 'JSON preview')
    if ($Index -lt 0 -or $Index -ge $titles.Count) { return '' }
    return [string]$titles[$Index]
}

function Select-SetupTabForValidationErrors {
    <# Selects the tab for the first error and returns its index. #>
    param($Check)
    $errors = @()
    if ($null -ne $Check) {
        $prop = $Check.PSObject.Properties['Errors']
        if ($null -ne $prop -and $null -ne $prop.Value) { $errors = @($prop.Value) }
        if ($errors.Count -eq 0) {
            $outProp = $Check.PSObject.Properties['Output']
            if ($null -ne $outProp -and -not [string]::IsNullOrWhiteSpace([string]$outProp.Value)) {
                $errors = @(Get-SetupValidationMessages -Text ([string]$outProp.Value) -Prefix 'ERROR:')
            }
        }
    }
    $first = ''
    if ($errors.Count -gt 0) { $first = [string]$errors[0] }
    $idx = Get-SetupTabIndexForValidationError -Message $first
    if ($null -ne $script:SetupTabs -and $script:SetupTabs.Items.Count -gt 0) {
        if ($idx -ge 0 -and $idx -lt $script:SetupTabs.Items.Count) { $script:SetupTabs.SelectedIndex = $idx }
    }
    return $idx
}

function Show-SetupValidationDialog {
    <# Copy-enabled modal dialog for validation results. Returns true only when Save anyway is selected. #>
    param([string]$Title, [string]$Heading, [string]$Text, [switch]$ShowSaveAnyway)
    $dialogXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Configuration validation" Height="440" Width="700" MinHeight="300" MinWidth="480"
        WindowStartupLocation="CenterOwner" Background="#F1F4F8" FontFamily="Segoe UI" FontSize="13"
        UseLayoutRounding="True">
  <Window.Resources>
    <Style x:Key="DlgBtn" TargetType="Button">
      <Setter Property="Height" Value="32"/>
      <Setter Property="Padding" Value="12,0"/>
      <Setter Property="Background" Value="#FFFFFF"/>
      <Setter Property="Foreground" Value="#1F2D3D"/>
      <Setter Property="BorderBrush" Value="#C7D2DE"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Cursor" Value="Hand"/>
    </Style>
  </Window.Resources>
  <Grid Margin="16">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>
    <TextBlock x:Name="SetupDialogHeading" Grid.Row="0" FontSize="14" FontWeight="SemiBold" Foreground="#17324D" TextWrapping="Wrap" Margin="0,0,0,10"/>
    <Border Grid.Row="1" Background="#FFFFFF" BorderBrush="#DCE3EB" BorderThickness="1" CornerRadius="6" Padding="8">
      <TextBox x:Name="SetupDialogText" IsReadOnly="True" BorderThickness="0" Background="Transparent" FontFamily="Consolas" FontSize="12" Foreground="#1F2D3D" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled"/>
    </Border>
    <StackPanel Grid.Row="2" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
      <Button x:Name="SetupDialogCopy" Content="Copy" Style="{StaticResource DlgBtn}" MinWidth="80" Margin="0,0,8,0"/>
      <Button x:Name="SetupDialogExtra" Content="Save anyway" Style="{StaticResource DlgBtn}" MinWidth="110" Margin="0,0,8,0" Visibility="Collapsed"/>
      <Button x:Name="SetupDialogOk" Content="OK" Style="{StaticResource DlgBtn}" MinWidth="80" IsDefault="True" IsCancel="True"/>
    </StackPanel>
  </Grid>
</Window>
'@
    $xmlReader = [System.Xml.XmlReader]::Create((New-Object System.IO.StringReader($dialogXaml)))
    try { $dlg = [System.Windows.Markup.XamlReader]::Load($xmlReader) } finally { $xmlReader.Close() }
    $script:SetupDialogAccepted = $false
    $script:SetupActiveDialog = $dlg
    $script:SetupActiveDialogText = $dlg.FindName('SetupDialogText')
    $headingBlock = $dlg.FindName('SetupDialogHeading')
    $copyButton = $dlg.FindName('SetupDialogCopy')
    $extraButton = $dlg.FindName('SetupDialogExtra')
    $okButton = $dlg.FindName('SetupDialogOk')
    $dlg.Title = $Title
    $headingBlock.Text = $Heading
    $script:SetupActiveDialogText.Text = $Text
    if ($ShowSaveAnyway) {
        $extraButton.Visibility = [System.Windows.Visibility]::Visible
        $extraButton.IsDefault = $true
        $okButton.Content = 'Cancel'
        $okButton.IsDefault = $false
    } else {
        $extraButton.Visibility = [System.Windows.Visibility]::Collapsed
        $okButton.Content = 'OK'
        $okButton.IsDefault = $true
    }
    $copyButton.Add_Click({
        param($sender, $e)
        try {
            [System.Windows.Clipboard]::SetText([string]$script:SetupActiveDialogText.Text)
            $sender.Content = 'Copied'
        } catch {
            $sender.Content = 'Copy failed'
        }
    })
    $okButton.Add_Click({
        param($sender, $e)
        if ($null -ne $script:SetupActiveDialog) { $script:SetupActiveDialog.DialogResult = $false }
    })
    $extraButton.Add_Click({
        param($sender, $e)
        $script:SetupDialogAccepted = $true
        if ($null -ne $script:SetupActiveDialog) { $script:SetupActiveDialog.DialogResult = $true }
    })
    try { $dlg.Owner = $script:Window } catch { }
    $null = $dlg.ShowDialog()
    $script:SetupActiveDialog = $null
    $script:SetupActiveDialogText = $null
    return [bool]$script:SetupDialogAccepted
}

function Test-SetupConfigText {
    <# Writes the candidate JSON to a temp file and runs M365-Onboarding-GUI.ps1 -CheckConfig when found beside this script. Returns sanitized output plus parsed errors/warnings. #>
    param([string]$JsonText)
    $tempFile = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), ('onboarding_setup_' + [guid]::NewGuid().ToString('N') + '.json'))
    try {
        [System.IO.File]::WriteAllText($tempFile, $JsonText, [System.Text.UTF8Encoding]::new($false))
        $mainScript = Join-Path $PSScriptRoot 'M365-Onboarding-GUI.ps1'
        if (-not (Test-Path -LiteralPath $mainScript)) {
            return [pscustomobject]@{ Ok = $true; Output = 'JSON saved; main tool not found beside setup.ps1 so -CheckConfig validation was skipped.'; Errors = @(); Warnings = @(); UsedTool = $false }
        }
        $exe = (Get-Process -Id $PID).Path
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = $exe
        $psi.Arguments = ('-NoProfile -ExecutionPolicy Bypass -File "{0}" -CheckConfig -ConfigPath "{1}"' -f $mainScript, $tempFile)
        $psi.UseShellExecute = $false
        $psi.CreateNoWindow = $true
        $psi.RedirectStandardOutput = $true
        $psi.RedirectStandardError = $true
        $proc = New-Object System.Diagnostics.Process
        $proc.StartInfo = $psi
        $null = $proc.Start()
        $stdoutTask = $proc.StandardOutput.ReadToEndAsync()
        $stderrTask = $proc.StandardError.ReadToEndAsync()
        if (-not $proc.WaitForExit(30000)) {
            try { $proc.Kill() } catch { }
            $timeoutText = 'Configuration validation timed out after 30 seconds.'
            return [pscustomobject]@{ Ok = $false; Output = $timeoutText; Errors = @($timeoutText); Warnings = @(); UsedTool = $true }
        }
        $outText = ($stdoutTask.Result + [Environment]::NewLine + $stderrTask.Result).Trim()
        $cleanOutput = Format-SetupValidationOutput -Text $outText -TempPath $tempFile
        $errorMessages = @(Get-SetupValidationMessages -Text $outText -Prefix 'ERROR:')
        $warningMessages = @(Get-SetupValidationMessages -Text $outText -Prefix 'WARN:')
        $ok = ($proc.ExitCode -eq 0)
        if (-not $ok -and $errorMessages.Count -eq 0) {
            if ([string]::IsNullOrWhiteSpace($cleanOutput)) {
                $cleanOutput = 'Configuration validation failed without returning any details.'
            }
            $errorMessages = @($cleanOutput -split '\r?\n' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        }
        return [pscustomobject]@{ Ok = $ok; Output = $cleanOutput; Errors = $errorMessages; Warnings = $warningMessages; UsedTool = $true }
    } catch {
        $failureText = 'Validation could not run: {0}' -f $_.Exception.Message
        return [pscustomobject]@{ Ok = $false; Output = $failureText; Errors = @($failureText); Warnings = @(); UsedTool = $false }
    } finally {
        try { if (Test-Path -LiteralPath $tempFile) { Remove-Item -LiteralPath $tempFile -Force } } catch { }
    }
}

function Backup-SetupConfigFile {
    <# Copies an existing configuration file to a timestamped .bak beside it before Save replaces the file. #>
    param([string]$TargetPath)
    if ([string]::IsNullOrWhiteSpace($TargetPath)) { return '' }
    if (-not [System.IO.File]::Exists($TargetPath)) { return '' }
    try {
        $dir = Split-Path -Parent $TargetPath
        $name = [System.IO.Path]::GetFileName($TargetPath)
        $stamp = (Get-Date).ToString('yyyyMMdd-HHmmss')
        $backupPath = Join-Path $dir ('{0}.{1}.bak' -f $name, $stamp)
        $n = 2
        while ([System.IO.File]::Exists($backupPath)) {
            $backupPath = Join-Path $dir ('{0}.{1}-{2}.bak' -f $name, $stamp, $n)
            $n++
        }
        [System.IO.File]::Copy($TargetPath, $backupPath, $false)
        return $backupPath
    } catch {
        return ''
    }
}

function Get-SetupRemovalDetails {
    <# Describes what else in the configuration references the selected list entry, for the removal confirmation prompt. #>
    param([string]$Kind, [int]$Index)
    if ($null -eq $script:Model) { return '' }
    $notes = [System.Collections.Generic.List[string]]::new()
    $kindKey = ([string]$Kind).Trim().ToLowerInvariant()
    switch ($kindKey) {
        'username format' {
            $formats = @($script:Model['username']['formats'])
            if ($Index -lt 0 -or $Index -ge $formats.Count) { return '' }
            if (Get-MapBool $formats[$Index] 'enabled' $true) {
                $enabled = @($formats | Where-Object { Get-MapBool $_ 'enabled' $true })
                if ($enabled.Count -le 1) { $notes.Add('This is the only enabled username format; validation requires at least one enabled format.') }
            }
        }
        'usage location' {
            $items = @($script:Model['usageLocations'])
            if ($Index -lt 0 -or $Index -ge $items.Count) { return '' }
            $code = Get-MapText $items[$Index] 'code'
            if ($items.Count -le 1) { $notes.Add('At least one usage location is required.') }
            if (Get-MapBool $items[$Index] 'default' $false) { $notes.Add('It is marked as the default usage location.') }
            if ((Get-MapText $script:Model['organization'] 'defaultUsageLocation') -ieq $code) { $notes.Add('It is the organization default usage location.') }
            $using = @()
            foreach ($l in @($script:Model['locations'])) {
                if ((Get-MapText $l 'usageLocation') -ieq $code) { $using += ('location "{0}" ({1})' -f (Get-MapText $l 'id'), (Get-MapText $l 'name')) }
            }
            if ($using.Count -gt 0) { $notes.Add('Used by ' + ($using -join ', ') + '.') }
        }
        'location' {
            $locs = @($script:Model['locations'])
            if ($Index -lt 0 -or $Index -ge $locs.Count) { return '' }
            $id = Get-MapText $locs[$Index] 'id'
            if ($locs.Count -le 1) { $notes.Add('At least one location is required.') }
            if ((Get-MapText $script:Model['defaults'] 'locationId') -ieq $id) { $notes.Add('It is the default location in Defaults.') }
            $using = @()
            foreach ($d in @($script:Model['departments'])) {
                if ((Get-MapText $d 'defaultLocationId') -ieq $id) { $using += ('department "{0}"' -f (Get-MapText $d 'id')) }
            }
            if ($using.Count -gt 0) { $notes.Add('Used as the default location by ' + ($using -join ', ') + '; those departments will need a new default location.') }
        }
        'license' {
            $lics = @($script:Model['licenses'])
            if ($Index -lt 0 -or $Index -ge $lics.Count) { return '' }
            $key = Get-MapText $lics[$Index] 'key'
            $using = @()
            foreach ($d in @($script:Model['departments'])) {
                if (@(Get-MapArray $d 'licenseKeys') -contains $key) { $using += ('department "{0}"' -f (Get-MapText $d 'id')) }
            }
            if ($using.Count -gt 0) { $notes.Add('Used as a default license by ' + ($using -join ', ') + '; the configuration will fail validation until those department defaults are updated.') }
        }
        'group' {
            $grps = @($script:Model['groups'])
            if ($Index -lt 0 -or $Index -ge $grps.Count) { return '' }
            $key = Get-MapText $grps[$Index] 'key'
            $refs = @()
            foreach ($d in @($script:Model['departments'])) {
                if (@(Get-MapArray $d 'groupKeys') -contains $key) { $refs += ('department "{0}"' -f (Get-MapText $d 'id')) }
            }
            $opt = $script:Model['options']
            foreach ($optName in @('contractor', 'copyAccess')) {
                $block = Get-MapValue $opt $optName $null
                foreach ($prop in @('excludeGroupKeys', 'extraGroupKeys')) {
                    if (@(Get-MapArray $block $prop) -contains $key) { $refs += ('options.{0}.{1}' -f $optName, $prop) }
                }
            }
            if ($refs.Count -gt 0) { $notes.Add('Referenced by ' + ($refs -join ', ') + '; the configuration will fail validation until those references are removed.') }
        }
        'department' {
            $depts = @($script:Model['departments'])
            if ($Index -lt 0 -or $Index -ge $depts.Count) { return '' }
            $id = Get-MapText $depts[$Index] 'id'
            if ($depts.Count -le 1) { $notes.Add('At least one department is required.') }
            if ((Get-MapText $script:Model['defaults'] 'departmentId') -ieq $id) { $notes.Add('It is the default department in Defaults.') }
        }
    }
    return ($notes -join ' ')
}

function Confirm-SetupRemoval {
    <# Asks the operator to confirm removing the selected catalog entry or item. #>
    param([string]$Kind, [int]$Index, [string]$Label)
    $details = Get-SetupRemovalDetails -Kind $Kind -Index $Index
    $text = ('Remove {0} "{1}"?' -f $Kind, $Label)
    if (-not [string]::IsNullOrWhiteSpace($details)) { $text += ([Environment]::NewLine + [Environment]::NewLine + $details) }
    $text += ([Environment]::NewLine + [Environment]::NewLine + 'The change is kept in this window until Save is selected.')
    $answer = [System.Windows.MessageBox]::Show($script:Window, $text, 'Confirm removal', 'YesNo', 'Warning')
    return ($answer -eq [System.Windows.MessageBoxResult]::Yes)
}

function Confirm-SetupUnsavedChanges {
    <# Prompts Save / Discard / Cancel when there are unsaved edits. Returns true when the caller may continue. #>
    param([string]$Action = 'continuing')
    if (-not $script:HasUnsavedChanges) { return $true }
    $text = ('You have unsaved changes in this configuration. Save them before {0}?' -f $Action) + [Environment]::NewLine + [Environment]::NewLine + 'Yes = Save changes' + [Environment]::NewLine + 'No = Discard changes' + [Environment]::NewLine + 'Cancel = Return to the editor'
    $answer = [System.Windows.MessageBox]::Show($script:Window, $text, 'Unsaved changes', 'YesNoCancel', 'Warning')
    if ($answer -eq [System.Windows.MessageBoxResult]::Cancel -or $answer -eq [System.Windows.MessageBoxResult]::None) { return $false }
    if ($answer -eq [System.Windows.MessageBoxResult]::No) { return $true }
    if ($answer -eq [System.Windows.MessageBoxResult]::Yes) { return [bool](Save-SetupConfig -TargetPath $script:ConfigPath) }
    return $false
}

function Write-SetupConfigFile {
    <# Atomically writes JSON to TargetPath via a temporary file in the same folder. Returns the full path. #>
    param([string]$TargetPath, [string]$JsonText)
    $TargetPath = [System.IO.Path]::GetFullPath($TargetPath)
    $dir = Split-Path -Parent $TargetPath
    if (-not [string]::IsNullOrWhiteSpace($dir) -and -not (Test-Path -LiteralPath $dir)) {
        $null = New-Item -ItemType Directory -Path $dir -Force
    }
    $tempPath = Join-Path $dir ('.' + [System.IO.Path]::GetFileName($TargetPath) + '.' + [guid]::NewGuid().ToString('N') + '.tmp')
    try {
        [System.IO.File]::WriteAllText($tempPath, $JsonText, [System.Text.UTF8Encoding]::new($false))
        if ([System.IO.File]::Exists($TargetPath)) {
            # Use NullString rather than $null: PowerShell converts $null to an empty string, which
            # makes File.Replace fail with "The path is empty".
            [System.IO.File]::Replace($tempPath, $TargetPath, [NullString]::Value)
        } else {
            [System.IO.File]::Move($tempPath, $TargetPath)
        }
    } finally {
        try { if ([System.IO.File]::Exists($tempPath)) { [System.IO.File]::Delete($tempPath) } } catch { }
    }
    return $TargetPath
}

function Save-SetupConfig {
    param([string]$TargetPath)
    $json = Get-SetupCurrentJson
    $script:JsonPreviewBox.Text = $json
    $check = Test-SetupConfigText -JsonText $json
    if (-not [bool]$check.Ok) {
        $tabIdx = Select-SetupTabForValidationErrors -Check $check
        $tabName = Get-SetupTabName -Index $tabIdx
        $heading = 'Validation reported errors for the configuration.'
        if (-not [string]::IsNullOrWhiteSpace($tabName)) { $heading = ('Validation reported errors for the configuration. The {0} tab has been opened for the first error.' -f $tabName) }
        $heading += ' Save anyway? The main tool may reject this configuration until it is fixed.'
        $detail = [string]$check.Output
        if ([string]::IsNullOrWhiteSpace($detail)) { $detail = 'No details were returned by the validation tool.' }
        Set-Status ('Validation reported errors. The {0} tab has been opened.' -f $tabName)
        $proceed = [bool](Show-SetupValidationDialog -Title 'Configuration validation failed' -Heading $heading -Text $detail -ShowSaveAnyway)
        if (-not $proceed) {
            Set-Status 'Save cancelled - fix the validation errors and try again.'
            return $false
        }
    }
    $targetExisted = $false
    try { $targetExisted = [System.IO.File]::Exists([System.IO.Path]::GetFullPath($TargetPath)) } catch { $targetExisted = $false }
    $backupPath = ''
    try {
        $backupPath = Backup-SetupConfigFile -TargetPath $TargetPath
        $TargetPath = Write-SetupConfigFile -TargetPath $TargetPath -JsonText ($json + [Environment]::NewLine)
    } catch {
        Set-Status ('Could not save {0}: {1}' -f $TargetPath, $_.Exception.Message)
        [System.Windows.MessageBox]::Show($script:Window, ('Could not save {0}:{1}{1}{2}' -f $TargetPath, [Environment]::NewLine, $_.Exception.Message), 'Configuration save failed', 'OK', 'Warning') | Out-Null
        return $false
    }
    $script:ConfigPath = $TargetPath
    $script:ConfigPathText.Text = ('Configuration: {0}' -f $TargetPath)
    Set-SetupDirtyState -Dirty $false
    $summary = if ([bool]$check.Ok) { 'Configuration saved and validated.' } else { 'Configuration saved with validation warnings.' }
    $statusText = '{0} {1}' -f $summary, $TargetPath
    if (-not [string]::IsNullOrWhiteSpace($backupPath)) {
        $statusText += (' Backup: {0}' -f [System.IO.Path]::GetFileName($backupPath))
    } elseif ($targetExisted) {
        $statusText += ' Warning: the previous file could not be backed up.'
    }
    Set-Status $statusText
    return $true
}

function Open-SetupConfigFile {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) {
        Set-Status ('Configuration file not found: {0}. Starting from built-in defaults.' -f $Path)
        $script:Model = ConvertTo-OrderedData ($defaultConfigJson | ConvertFrom-Json)
        $defaults = ConvertTo-OrderedData ($defaultConfigJson | ConvertFrom-Json)
        Initialize-ModelDefaults -Model $script:Model -Defaults $defaults
        $script:ConfigPath = [System.IO.Path]::GetFullPath($Path)
        $script:ConfigPathText.Text = ('Configuration: {0} (new)' -f $script:ConfigPath)
        $script:IsLoadingLists = $true
        try { Load-ConfigIntoUi } finally { $script:IsLoadingLists = $false }
        Set-SetupDirtyState -Dirty $false
        return $true
    }
    try {
        $raw = [System.IO.File]::ReadAllText($Path)
        $parsed = $raw | ConvertFrom-Json
        $script:Model = ConvertTo-OrderedData $parsed
        $defaults = ConvertTo-OrderedData ($defaultConfigJson | ConvertFrom-Json)
        Initialize-ModelDefaults -Model $script:Model -Defaults $defaults
        $script:ConfigPath = [System.IO.Path]::GetFullPath($Path)
        $script:ConfigPathText.Text = ('Configuration: {0}' -f $script:ConfigPath)
        $script:IsLoadingLists = $true
        try { Load-ConfigIntoUi } finally { $script:IsLoadingLists = $false }
        Set-Status ('Loaded {0}. Edit the sections and select Save to write changes.' -f $script:ConfigPath)
        Set-SetupDirtyState -Dirty $false
        return $true
    } catch {
        if (-not $ValidateOnly) {
            [System.Windows.MessageBox]::Show($script:Window, ('Could not load {0}:{1}{1}{2}' -f $Path, [Environment]::NewLine, $_.Exception.Message), 'Configuration load failed', 'OK', 'Warning') | Out-Null
        }
        Set-Status ('Could not load {0}: {1}' -f $Path, $_.Exception.Message)
        return $false
    }
}

function Update-SetupTenantStatusText {
    if ($null -eq $script:TenantLicenseStatusText) { return }
    if (-not $script:TenantInventoryLoaded) {
        if (-not [string]::IsNullOrWhiteSpace($script:TenantLicenseError)) {
            $script:TenantLicenseStatusText.Text = ('Could not load tenant licences: {0} Configuration editing still works offline.' -f $script:TenantLicenseError)
        } else {
            $script:TenantLicenseStatusText.Text = 'Not connected. Load tenant licences to see Total, Assigned and Available seats from the signed-in tenant.'
        }
        return
    }
    $rows = @($script:TenantInventory)
    $assignable = @($rows | Where-Object { $_.Assignable }).Count
    $exhausted = @($rows | Where-Object { $_.Exhausted }).Count
    $checked = 0
    if ($null -ne $script:Model) {
        foreach ($row in $rows) {
            if ($null -ne (Get-SetupCatalogLicenseBySku -Model $script:Model -SkuPartNumber ([string]$row.SkuPartNumber))) { $checked++ }
        }
    }
    $who = if (-not [string]::IsNullOrWhiteSpace($script:TenantAccount)) { $script:TenantAccount } else { 'signed-in tenant' }
    $text = 'Connected as {0} (read-only Organization.Read.All). {1} tenant licence(s), {2} assignable, {3} exhausted; {4} checked in the license catalog.' -f $who, $rows.Count, $assignable, $exhausted, $checked
    if (-not [string]::IsNullOrWhiteSpace($script:TenantLicenseError)) { $text += (' Last connection error: {0}' -f $script:TenantLicenseError) }
    $script:TenantLicenseStatusText.Text = $text
}

function Update-TenantLicenseUi {
    if ($null -eq $script:TenantLicenseListPanel) { return }
    $script:SuppressTenantEvents = $true
    try {
        $script:TenantLicenseListPanel.Children.Clear()
        if ($null -ne $script:TenantLicensesButton) {
            $script:TenantLicensesButton.Content = $(if ($script:TenantInventoryLoaded) { 'Reload tenant licences' } else { 'Load tenant licences' })
        }
        Update-SetupTenantStatusText
        if (-not $script:TenantInventoryLoaded) { return }
        $rows = @($script:TenantInventory)
        if ($rows.Count -eq 0) {
            $empty = New-Object System.Windows.Controls.TextBlock
            $empty.Text = 'The tenant returned no subscribed licences.'
            $empty.Foreground = [System.Windows.Media.Brushes]::SlateGray
            $empty.Margin = New-Object System.Windows.Thickness(0, 6, 0, 6)
            [void]$script:TenantLicenseListPanel.Children.Add($empty)
            return
        }
        foreach ($row in $rows) {
            $sku = [string]$row.SkuPartNumber
            $catalogLicense = $null
            if ($null -ne $script:Model) { $catalogLicense = Get-SetupCatalogLicenseBySku -Model $script:Model -SkuPartNumber $sku }
            $line = New-Object System.Windows.Controls.Grid
            $line.Margin = New-Object System.Windows.Thickness(0, 3, 0, 3)
            $cols = @(34, 0, 110, 55, 70, 75, 105)
            foreach ($w in $cols) {
                $cd = New-Object System.Windows.Controls.ColumnDefinition
                if ($w -eq 0) { $cd.Width = New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star) }
                else { $cd.Width = New-Object System.Windows.GridLength([double]$w) }
                [void]$line.ColumnDefinitions.Add($cd)
            }
            $cb = New-Object System.Windows.Controls.CheckBox
            $cb.Name = ('TenantLicense_' + [guid]::NewGuid().ToString('N'))
            $cb.Tag = $sku
            $cb.IsChecked = ($null -ne $catalogLicense)
            $cb.IsEnabled = [bool]$row.Assignable
            $cb.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
            $cb.ToolTip = $(if ($row.Assignable) { 'Check to include this tenant licence in the license catalog so departments can select it for onboarding.' } else { 'Not assignable: {0}' -f [string]$row.StatusText })
            $cb.Add_Checked({ param($sender, $e) Set-SetupTenantLicenseChecked -SkuPartNumber ([string]$sender.Tag) -Checked $true -Box $sender })
            $cb.Add_Unchecked({ param($sender, $e) Set-SetupTenantLicenseChecked -SkuPartNumber ([string]$sender.Tag) -Checked $false -Box $sender })
            [System.Windows.Controls.Grid]::SetColumn($cb, 0)
            [void]$line.Children.Add($cb)

            $nameBlock = New-Object System.Windows.Controls.TextBlock
            $nameBlock.Text = [string]$row.DisplayName
            $nameBlock.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
            $nameBlock.TextTrimming = [System.Windows.TextTrimming]::CharacterEllipsis
            $nameBlock.ToolTip = [string]$row.Detail
            [System.Windows.Controls.Grid]::SetColumn($nameBlock, 1)
            [void]$line.Children.Add($nameBlock)

            $skuBlock = New-Object System.Windows.Controls.TextBlock
            $skuBlock.Text = $sku
            $skuBlock.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
            [System.Windows.Controls.Grid]::SetColumn($skuBlock, 2)
            [void]$line.Children.Add($skuBlock)

            $values = @([string]$row.Total, [string]$row.Assigned, [string]$row.Available, [string]$row.StatusText)
            for ($i = 0; $i -lt $values.Count; $i++) {
                $tb = New-Object System.Windows.Controls.TextBlock
                $tb.Text = $values[$i]
                $tb.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
                if ($i -eq 3) {
                    if ($row.Exhausted -or -not $row.Assignable) { $tb.Foreground = [System.Windows.Media.Brushes]::Firebrick; $tb.FontWeight = [System.Windows.FontWeights]::SemiBold }
                    else { $tb.Foreground = [System.Windows.Media.Brushes]::ForestGreen }
                }
                [System.Windows.Controls.Grid]::SetColumn($tb, (3 + $i))
                [void]$line.Children.Add($tb)
            }
            [void]$script:TenantLicenseListPanel.Children.Add($line)
        }
    } finally {
        $script:SuppressTenantEvents = $false
    }
}

function Set-SetupTenantLicenseChecked {
    param([string]$SkuPartNumber, [bool]$Checked, $Box)
    if ($script:SuppressTenantEvents -or $null -eq $script:Model) { return }
    $row = Find-SetupTenantRow -Inventory $script:TenantInventory -SkuPartNumber $SkuPartNumber
    if ($null -eq $row) { return }
    if (-not [bool]$row.Assignable) {
        if ($null -ne $Box) { $script:SuppressTenantEvents = $true; try { $Box.IsChecked = $false } finally { $script:SuppressTenantEvents = $false } }
        Set-Status ('License {0} cannot be used for onboarding: {1}' -f $SkuPartNumber, [string]$row.StatusText)
        return
    }
    if ($Checked) {
        $key = Add-SetupCatalogLicenseForTenantSku -Model $script:Model -SkuPartNumber $SkuPartNumber
        Update-ListSources
        if ($key) { Set-Status ('Added {0} ({1}) to the license catalog. Check it in a department to assign it during onboarding.' -f $SkuPartNumber, $key) }
        Update-SetupDirtyStateOnEdit
    } else {
        $lic = Get-SetupCatalogLicenseBySku -Model $script:Model -SkuPartNumber $SkuPartNumber
        if ($null -ne $lic) {
            $key = Get-MapText $lic 'key'
            $res = Remove-SetupCatalogLicenseByKey -Model $script:Model -Key $key
            if (-not $res.Removed) {
                if ($null -ne $Box) { $script:SuppressTenantEvents = $true; try { $Box.IsChecked = $true } finally { $script:SuppressTenantEvents = $false } }
                Set-Status ([string]$res.Reason)
                return
            }
            Update-ListSources
            Set-Status ('Removed {0} ({1}) from the license catalog.' -f $SkuPartNumber, $key)
            Update-SetupDirtyStateOnEdit
        } else {
            Update-ListSources
        }
    }
    Update-SetupTenantStatusText
}

function Connect-SetupTenantLicenses {
    if ($null -ne $script:TenantLicensesButton) { $script:TenantLicensesButton.IsEnabled = $false }
    if ($null -ne $script:TenantLicenseStatusText) { $script:TenantLicenseStatusText.Text = 'Connecting to Microsoft Graph - complete sign-in in the browser window...' }
    try {
        $result = Get-SetupTenantLicenseInventory
        if ([bool]$result.Ok) {
            $script:TenantInventory = @($result.Licenses)
            $script:TenantInventoryLoaded = $true
            $script:TenantAccount = [string]$result.Account
            $script:TenantLicenseError = ''
            Set-Status ('Loaded {0} tenant licence(s) from Microsoft Graph.' -f @($script:TenantInventory).Count)
            Update-ListSources
            Update-TenantLicenseUi
        } else {
            $script:TenantLicenseError = [string]$result.Error
            Set-Status ('Could not load tenant licences: {0}' -f $script:TenantLicenseError)
            Update-TenantLicenseUi
            if (-not $ValidateOnly) {
                [System.Windows.MessageBox]::Show($script:Window, ('Could not load tenant licences:{0}{0}{1}{0}{0}Configuration editing and saving still work offline.' -f [Environment]::NewLine, $script:TenantLicenseError), 'Tenant licences', 'OK', 'Warning') | Out-Null
            }
        }
    } catch {
        $script:TenantLicenseError = [string]$_.Exception.Message
        Set-Status ('Could not load tenant licences: {0}' -f $script:TenantLicenseError)
        Update-TenantLicenseUi
    } finally {
        if ($null -ne $script:TenantLicensesButton) { $script:TenantLicensesButton.IsEnabled = $true }
    }
}

# ---- Event handlers -------------------------------------------------------------------------------
Initialize-CountryCombos
$script:UsageCountryCombo.Add_SelectionChanged({
        if ($script:IsLoadingLists -or $script:SuppressCountryFilter) { return }
        Update-SetupSelectedUsageLocation
    })
$script:UsageCountryCombo.Add_LostFocus({
        if ($script:IsLoadingLists -or $script:SuppressCountryFilter) { return }
        Update-SetupSelectedUsageLocation
    })
$script:UsageDefaultCheck.Add_Checked({
        if ($script:IsLoadingLists -or $script:SuppressDirtyTracking -or $script:SuppressUsageDefaultEvents -or $null -eq $script:Model) { return }
        $idx = [int]$script:UsageList.SelectedIndex
        $items = @($script:Model['usageLocations'])
        if ($idx -lt 0 -or $idx -ge $items.Count) { return }
        Set-SetupUsageDefaultFlag -Index $idx -IsDefault $true
        Update-ListSources
        $script:UsageList.SelectedIndex = $idx
        Set-Status 'Default usage location changed. Only one usage location is marked as the default.'
        Update-SetupDirtyStateOnEdit
    })
$script:UsageDefaultCheck.Add_Unchecked({
        if ($script:IsLoadingLists -or $script:SuppressDirtyTracking -or $script:SuppressUsageDefaultEvents -or $null -eq $script:Model) { return }
        $idx = [int]$script:UsageList.SelectedIndex
        $items = @($script:Model['usageLocations'])
        if ($idx -lt 0 -or $idx -ge $items.Count) { return }
        Set-SetupUsageDefaultFlag -Index $idx -IsDefault $false
        Update-ListSources
        $script:UsageList.SelectedIndex = $idx
        $stillDefault = @($items | Where-Object { Get-MapBool $_ 'default' $false }).Count
        if ($stillDefault -eq 0) { Set-Status 'No usage location is marked as the default; validation will warn and use the first entry.' } else { Set-Status 'Default usage location cleared for this row.' }
        Update-SetupDirtyStateOnEdit
    })
$script:SetupDirtyTextChangedHandler = [System.Windows.Controls.TextChangedEventHandler]{
    param($sender, $e)
    if ($null -ne $sender -and ([string]$sender.Name -eq 'JsonPreviewBox')) { return }
    Update-SetupDirtyStateOnEdit
}
$script:SetupDirtySelectionChangedHandler = [System.Windows.Controls.SelectionChangedEventHandler]{
    param($sender, $e)
    if ($sender -isnot [System.Windows.Controls.ComboBox]) { return }
    Update-SetupDirtyStateOnEdit
}
$script:SetupDirtyToggleHandler = [System.Windows.RoutedEventHandler]{
    param($sender, $e)
    if ($null -ne $sender -and ([string]$sender.Name) -like 'TenantLicense_*') { return }
    if ($script:SuppressTenantEvents) { return }
    Update-SetupDirtyStateOnEdit
}
$script:Window.AddHandler([System.Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent, $script:SetupDirtyTextChangedHandler)
$script:Window.AddHandler([System.Windows.Controls.Primitives.Selector]::SelectionChangedEvent, $script:SetupDirtySelectionChangedHandler)
$script:Window.AddHandler([System.Windows.Controls.Primitives.ToggleButton]::CheckedEvent, $script:SetupDirtyToggleHandler)
$script:Window.AddHandler([System.Windows.Controls.Primitives.ToggleButton]::UncheckedEvent, $script:SetupDirtyToggleHandler)
$script:TenantLicensesButton.Add_Click({ Connect-SetupTenantLicenses })
$script:FormatList.Add_SelectionChanged({ if (-not $script:IsLoadingLists) { Load-FormatEditor } })
$script:UsageList.Add_SelectionChanged({ if (-not $script:IsLoadingLists) { Load-UsageEditor } })
$script:LocationList.Add_SelectionChanged({ if (-not $script:IsLoadingLists) { Load-LocationEditor } })
$script:LicenseList.Add_SelectionChanged({ if (-not $script:IsLoadingLists) { Load-LicenseEditor } })
$script:GroupList.Add_SelectionChanged({ if (-not $script:IsLoadingLists) { Load-GroupEditor } })
$script:DeptList.Add_SelectionChanged({ if (-not $script:IsLoadingLists) { Load-DeptEditor } })

$script:FormatAddButton.Add_Click({
        Sync-FormatEditor
        $formats = @($script:Model['username']['formats'])
        $existingIds = @($formats | ForEach-Object { Get-MapText $_ 'id' })
        $newId = Get-SetupUniqueValue -Existing $existingIds -Base 'new-format'
        $formats += [ordered]@{ id = $newId; label = 'New format'; pattern = '{first}.{last}'; enabled = $true }
        $script:Model['username']['formats'] = @($formats)
        Update-ListSources
        $script:FormatList.SelectedIndex = $formats.Count - 1
        Load-FormatEditor
        Set-Status ('Format added ({0}). Edit the fields and select Update selected.' -f $newId)
        Update-SetupDirtyStateOnEdit
    })
$script:FormatUpdateButton.Add_Click({
        $idx = [int]$script:FormatList.SelectedIndex
        Sync-FormatEditor
        Update-ListSources
        if ($idx -ge 0) { $script:FormatList.SelectedIndex = $idx; Load-FormatEditor }
        Set-Status 'Format updated.'
        Update-SetupDirtyStateOnEdit
    })
$script:FormatRemoveButton.Add_Click({
        Sync-AllEditors
        $idx = [int]$script:FormatList.SelectedIndex
        $formats = @($script:Model['username']['formats'])
        if ($idx -lt 0 -or $idx -ge $formats.Count) { return }
        $label = Get-MapText $formats[$idx] 'id'
        if (-not (Confirm-SetupRemoval -Kind 'username format' -Index $idx -Label $label)) { Set-Status 'Format removal cancelled.'; return }
        $keep = @()
        for ($i = 0; $i -lt $formats.Count; $i++) { if ($i -ne $idx) { $keep += $formats[$i] } }
        $script:Model['username']['formats'] = @($keep)
        Update-ListSources
        $script:FormatList.SelectedIndex = [Math]::Min($idx, $keep.Count - 1)
        Load-FormatEditor
        Set-Status 'Format removed.'
        Update-SetupDirtyStateOnEdit
    })

$script:UsageAddButton.Add_Click({
        Sync-UsageEditor
        $items = @($script:Model['usageLocations'])
        $nextCountry = Get-SetupNextUsageLocationCountry -Model $script:Model
        $items += [ordered]@{ code = [string]$nextCountry.Code; name = [string]$nextCountry.Name; default = $false }
        $script:Model['usageLocations'] = @($items)
        Update-ListSources
        $script:UsageList.SelectedIndex = $items.Count - 1
        Load-UsageEditor
        Set-Status ('Usage location added ({0}). Select a country in the searchable list to change it.' -f [string]$nextCountry.Label)
        Update-SetupDirtyStateOnEdit
    })
$script:UsageUpdateButton.Add_Click({
        $idx = [int]$script:UsageList.SelectedIndex
        Sync-UsageEditor
        Update-ListSources
        if ($idx -ge 0) { $script:UsageList.SelectedIndex = $idx; Load-UsageEditor }
        Set-Status 'Usage location updated.'
        Update-SetupDirtyStateOnEdit
    })
$script:UsageRemoveButton.Add_Click({
        Sync-AllEditors
        $idx = [int]$script:UsageList.SelectedIndex
        $items = @($script:Model['usageLocations'])
        if ($idx -lt 0 -or $idx -ge $items.Count) { return }
        $label = Get-MapText $items[$idx] 'code'
        if (-not (Confirm-SetupRemoval -Kind 'usage location' -Index $idx -Label $label)) { Set-Status 'Usage location removal cancelled.'; return }
        $keep = @(); for ($i = 0; $i -lt $items.Count; $i++) { if ($i -ne $idx) { $keep += $items[$i] } }
        $script:Model['usageLocations'] = @($keep)
        Update-ListSources
        $script:UsageList.SelectedIndex = [Math]::Min($idx, $keep.Count - 1)
        Load-UsageEditor
        Set-Status 'Usage location removed.'
        Update-SetupDirtyStateOnEdit
    })

$script:LocationAddButton.Add_Click({
        Sync-LocationEditor
        $items = @($script:Model['locations'])
        $newId = Get-SetupUniqueValue -Existing @(@($items | ForEach-Object { Get-MapText $_ 'id' })) -Base 'new-location'
        $newName = Get-SetupUniqueValue -Existing @(@($items | ForEach-Object { Get-MapText $_ 'name' })) -Base 'New location' -Separator ' '
        $items += [ordered]@{ id = $newId; name = $newName; usageLocation = 'US'; office = ''; companyName = ''; streetAddress = ''; city = ''; state = ''; postalCode = ''; country = ''; phone = ''; preferredLanguage = 'en-US' }
        $script:Model['locations'] = @($items)
        Update-ListSources
        $script:LocationList.SelectedIndex = $items.Count - 1
        Load-LocationEditor
        Set-Status ('Location added ({0}).' -f $newId)
        Update-SetupDirtyStateOnEdit
    })
$script:LocationUpdateButton.Add_Click({
        $idx = [int]$script:LocationList.SelectedIndex
        Sync-LocationEditor
        Update-ListSources
        if ($idx -ge 0) { $script:LocationList.SelectedIndex = $idx; Load-LocationEditor }
        Set-Status 'Location updated.'
        Update-SetupDirtyStateOnEdit
    })
$script:LocationRemoveButton.Add_Click({
        Sync-AllEditors
        $idx = [int]$script:LocationList.SelectedIndex
        $items = @($script:Model['locations'])
        if ($idx -lt 0 -or $idx -ge $items.Count) { return }
        $label = Get-MapText $items[$idx] 'id'
        if (-not (Confirm-SetupRemoval -Kind 'location' -Index $idx -Label $label)) { Set-Status 'Location removal cancelled.'; return }
        $keep = @(); for ($i = 0; $i -lt $items.Count; $i++) { if ($i -ne $idx) { $keep += $items[$i] } }
        $script:Model['locations'] = @($keep)
        Update-ListSources
        $script:LocationList.SelectedIndex = [Math]::Min($idx, $keep.Count - 1)
        Load-LocationEditor
        Set-Status 'Location removed.'
        Update-SetupDirtyStateOnEdit
    })

$script:LicenseAddButton.Add_Click({
        Sync-LicenseEditor
        $items = @($script:Model['licenses'])
        $newKey = Get-SetupUniqueValue -Existing @(@($items | ForEach-Object { Get-MapText $_ 'key' })) -Base 'new-license'
        $items += [ordered]@{ key = $newKey; displayName = 'New license'; skuPartNumber = ''; disabledPlans = @() }
        $script:Model['licenses'] = @($items)
        Update-ListSources
        $script:LicenseList.SelectedIndex = $items.Count - 1
        Load-LicenseEditor
        Update-TenantLicenseUi
        Set-Status ('License added ({0}).' -f $newKey)
        Update-SetupDirtyStateOnEdit
    })
$script:LicenseUpdateButton.Add_Click({
        $idx = [int]$script:LicenseList.SelectedIndex
        Sync-LicenseEditor
        Update-ListSources
        if ($idx -ge 0) { $script:LicenseList.SelectedIndex = $idx; Load-LicenseEditor }
        Update-TenantLicenseUi
        Set-Status 'License updated.'
        Update-SetupDirtyStateOnEdit
    })
$script:LicenseRemoveButton.Add_Click({
        Sync-AllEditors
        $idx = [int]$script:LicenseList.SelectedIndex
        $items = @($script:Model['licenses'])
        if ($idx -lt 0 -or $idx -ge $items.Count) { return }
        $label = Get-MapText $items[$idx] 'key'
        if (-not (Confirm-SetupRemoval -Kind 'license' -Index $idx -Label $label)) { Set-Status 'License removal cancelled.'; return }
        $keep = @(); for ($i = 0; $i -lt $items.Count; $i++) { if ($i -ne $idx) { $keep += $items[$i] } }
        $script:Model['licenses'] = @($keep)
        Update-ListSources
        $script:LicenseList.SelectedIndex = [Math]::Min($idx, $keep.Count - 1)
        Load-LicenseEditor
        Update-TenantLicenseUi
        Set-Status 'License removed.'
        Update-SetupDirtyStateOnEdit
    })

$script:GroupAddButton.Add_Click({
        Sync-GroupEditor
        $items = @($script:Model['groups'])
        $newKey = Get-SetupUniqueValue -Existing @(@($items | ForEach-Object { Get-MapText $_ 'key' })) -Base 'new-group'
        $items += [ordered]@{ key = $newKey; displayName = 'New group'; id = '' }
        $script:Model['groups'] = @($items)
        Update-ListSources
        $script:GroupList.SelectedIndex = $items.Count - 1
        Load-GroupEditor
        Set-Status ('Group added ({0}).' -f $newKey)
        Update-SetupDirtyStateOnEdit
    })
$script:GroupUpdateButton.Add_Click({
        $idx = [int]$script:GroupList.SelectedIndex
        Sync-GroupEditor
        Update-ListSources
        if ($idx -ge 0) { $script:GroupList.SelectedIndex = $idx; Load-GroupEditor }
        Set-Status 'Group updated.'
        Update-SetupDirtyStateOnEdit
    })
$script:GroupRemoveButton.Add_Click({
        Sync-AllEditors
        $idx = [int]$script:GroupList.SelectedIndex
        $items = @($script:Model['groups'])
        if ($idx -lt 0 -or $idx -ge $items.Count) { return }
        $label = Get-MapText $items[$idx] 'key'
        if (-not (Confirm-SetupRemoval -Kind 'group' -Index $idx -Label $label)) { Set-Status 'Group removal cancelled.'; return }
        $keep = @(); for ($i = 0; $i -lt $items.Count; $i++) { if ($i -ne $idx) { $keep += $items[$i] } }
        $script:Model['groups'] = @($keep)
        Update-ListSources
        $script:GroupList.SelectedIndex = [Math]::Min($idx, $keep.Count - 1)
        Load-GroupEditor
        Set-Status 'Group removed.'
        Update-SetupDirtyStateOnEdit
    })

$script:DeptAddButton.Add_Click({
        Sync-DeptEditor
        $items = @($script:Model['departments'])
        $newId = Get-SetupUniqueValue -Existing @(@($items | ForEach-Object { Get-MapText $_ 'id' })) -Base 'new-department'
        $newName = Get-SetupUniqueValue -Existing @(@($items | ForEach-Object { Get-MapText $_ 'name' })) -Base 'New department' -Separator ' '
        $items += [ordered]@{ id = $newId; name = $newName; defaultLocationId = ''; jobTitles = @(); defaultJobTitle = ''; licenseKeys = @(); groupKeys = @(); licenseSkuPartNumbers = @() }
        $script:Model['departments'] = @($items)
        Update-ListSources
        $script:DeptList.SelectedIndex = $items.Count - 1
        Load-DeptEditor
        Set-Status ('Department added ({0}).' -f $newId)
        Update-SetupDirtyStateOnEdit
    })
$script:DeptUpdateButton.Add_Click({
        $idx = [int]$script:DeptList.SelectedIndex
        Sync-DeptEditor
        Update-ListSources
        if ($idx -ge 0) { $script:DeptList.SelectedIndex = $idx; Load-DeptEditor }
        Set-Status 'Department updated.'
        Update-SetupDirtyStateOnEdit
    })
$script:DeptRemoveButton.Add_Click({
        Sync-AllEditors
        $idx = [int]$script:DeptList.SelectedIndex
        $items = @($script:Model['departments'])
        if ($idx -lt 0 -or $idx -ge $items.Count) { return }
        $label = Get-MapText $items[$idx] 'id'
        if (-not (Confirm-SetupRemoval -Kind 'department' -Index $idx -Label $label)) { Set-Status 'Department removal cancelled.'; return }
        $keep = @(); for ($i = 0; $i -lt $items.Count; $i++) { if ($i -ne $idx) { $keep += $items[$i] } }
        $script:Model['departments'] = @($keep)
        Update-ListSources
        $script:DeptList.SelectedIndex = [Math]::Min($idx, $keep.Count - 1)
        Load-DeptEditor
        Set-Status 'Department removed.'
        Update-SetupDirtyStateOnEdit
    })

$script:LoadButton.Add_Click({
        $dlg = New-Object Microsoft.Win32.OpenFileDialog
        $dlg.Title = 'Open onboarding configuration'
        $dlg.Filter = 'JSON configuration (*.json)|*.json|All files (*.*)|*.*'
        $dlg.CheckFileExists = $true
        try {
            $dir = Split-Path -Parent $script:ConfigPath
            if ($dir -and (Test-Path -LiteralPath $dir)) { $dlg.InitialDirectory = $dir }
        } catch { }
        try { $ok = [bool]$dlg.ShowDialog($script:Window) } catch { $ok = [bool]$dlg.ShowDialog() }
        if ($ok) {
            $chosenPath = [string]$dlg.FileName
            if (-not (Confirm-SetupUnsavedChanges -Action ('opening {0}' -f [System.IO.Path]::GetFileName($chosenPath)))) { return }
            $null = Open-SetupConfigFile -Path $chosenPath
        }
    })
$script:FooterReloadButton.Add_Click({
        if (-not (Confirm-SetupUnsavedChanges -Action 'reloading the configuration')) { return }
        $null = Open-SetupConfigFile -Path $script:ConfigPath
    })
$script:SaveButton.Add_Click({ $null = Save-SetupConfig -TargetPath $script:ConfigPath })
$script:FooterSaveButton.Add_Click({ $null = Save-SetupConfig -TargetPath $script:ConfigPath })
$script:SaveAsButton.Add_Click({
        $dlg = New-Object Microsoft.Win32.SaveFileDialog
        $dlg.Title = 'Save onboarding configuration as'
        $dlg.Filter = 'JSON configuration (*.json)|*.json|All files (*.*)|*.*'
        $dlg.DefaultExt = '.json'
        $dlg.OverwritePrompt = $true
        $dlg.FileName = [System.IO.Path]::GetFileName($script:ConfigPath)
        try {
            $dir = Split-Path -Parent $script:ConfigPath
            if ($dir -and (Test-Path -LiteralPath $dir)) { $dlg.InitialDirectory = $dir }
        } catch { }
        try { $ok = [bool]$dlg.ShowDialog($script:Window) } catch { $ok = [bool]$dlg.ShowDialog() }
        if ($ok) { $null = Save-SetupConfig -TargetPath ([string]$dlg.FileName) }
    })
$script:RefreshPreviewButton.Add_Click({
        $script:JsonPreviewBox.Text = Get-SetupCurrentJson
        Set-Status 'JSON preview refreshed.'
    })
$script:ValidateButton.Add_Click({
        $json = Get-SetupCurrentJson
        $script:JsonPreviewBox.Text = $json
        $check = Test-SetupConfigText -JsonText $json
        $detail = [string]$check.Output
        if ([string]::IsNullOrWhiteSpace($detail)) { $detail = 'No details were returned by the validation tool.' }
        if ([bool]$check.Ok) {
            $warnings = @()
            if ($null -ne $check.PSObject.Properties['Warnings'] -and $null -ne $check.Warnings) { $warnings = @($check.Warnings) }
            $heading = 'Configuration is valid.'
            if ($warnings.Count -gt 0) { $heading = 'Configuration is valid with warnings.' }
            Set-Status 'Validation passed.'
            $null = Show-SetupValidationDialog -Title 'Configuration valid' -Heading $heading -Text $detail
        } else {
            $tabIdx = Select-SetupTabForValidationErrors -Check $check
            $tabName = Get-SetupTabName -Index $tabIdx
            Set-Status ('Validation failed. The {0} tab has been opened for the first error.' -f $tabName)
            $heading = ('Configuration validation failed. The {0} tab has been opened for the first error.' -f $tabName)
            $null = Show-SetupValidationDialog -Title 'Configuration invalid' -Heading $heading -Text $detail
        }
    })
$script:ValidatePreviewButton.Add_Click({
        try { [void]$script:ValidateButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))) } catch { }
    })
$script:Window.Add_Closing({
        param($sender, $e)
        if (-not (Confirm-SetupUnsavedChanges -Action 'closing the editor')) { $e.Cancel = $true }
    })

if ($ValidateOnly) {
    $loaded = Open-SetupConfigFile -Path $script:ConfigPath
    if (-not $loaded) {
        Write-Output ('Setup ValidateOnly failed: {0}' -f $script:SetupStatusText.Text)
        exit 1
    }
    Sync-AllEditors
    Update-ModelFromSimpleUi
    $roundTripJson = Get-JsonFromModel
    try {
        $roundTrip = $roundTripJson | ConvertFrom-Json
    } catch {
        Write-Output ('Setup ValidateOnly failed: round-trip JSON is invalid: {0}' -f $_.Exception.Message)
        exit 1
    }
    $counts = '{0} department(s), {1} location(s), {2} usage location(s), {3} license(s), {4} group(s)' -f @($roundTrip.departments).Count, @($roundTrip.locations).Count, @($roundTrip.usageLocations).Count, @($roundTrip.licenses).Count, @($roundTrip.groups).Count
    $check = Test-SetupConfigText -JsonText $roundTripJson
    if (-not [bool]$check.Ok) {
        Write-Output ('Setup ValidateOnly failed: main tool rejected the round-trip JSON: {0}' -f [string]$check.Output)
        exit 1
    }
    $mainResult = if ([bool]$check.UsedTool) { 'Main validation passed.' } else { 'Main tool not found beside setup.ps1; -CheckConfig validation skipped.' }
    Write-Output ('Setup ValidateOnly: XAML loaded ({0} named controls bound). Config round-trip OK ({1}). {2} Config path: {3}' -f $controlNames.Count, $counts, $mainResult, $script:ConfigPath)
    exit 0
}

try {
    $workArea = [System.Windows.SystemParameters]::WorkArea
    $script:Window.Width = [Math]::Min(1240, [Math]::Max(900, ($workArea.Width - 24)))
    $script:Window.Height = [Math]::Min(840, [Math]::Max(520, ($workArea.Height - 24)))
    $script:Window.MinWidth = [Math]::Min(1020, $script:Window.Width)
    $script:Window.MinHeight = [Math]::Min(640, $script:Window.Height)
} catch { }

$null = Open-SetupConfigFile -Path $script:ConfigPath
$null = $script:Window.ShowDialog()
