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
          <Button x:Name="LoadButton" Content="Load..." Style="{StaticResource Btn}" Width="86" Margin="0,0,6,0"/>
          <Button x:Name="SaveButton" Content="Save" Style="{StaticResource BtnPrimary}" Width="82" Margin="0,0,6,0"/>
          <Button x:Name="SaveAsButton" Content="Save as..." Style="{StaticResource Btn}" Width="92" Margin="0,0,6,0"/>
          <Button x:Name="ValidateButton" Content="Validate" Style="{StaticResource Btn}" Width="86"/>
        </StackPanel>
      </Grid>
    </Border>

    <Border Grid.Row="1" Background="#F8FAFC" BorderBrush="#DCE3EB" BorderThickness="0,0,0,1" Padding="14,7">
      <TextBlock x:Name="SetupStatusText" Style="{StaticResource Hint}" FontSize="11.5" Text="Ready."/>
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
                  <TextBox x:Name="OrgDisplayName" Style="{StaticResource Tb}"/>
                  <TextBlock Text="Company name" Style="{StaticResource Label}"/>
                  <TextBox x:Name="OrgCompanyName" Style="{StaticResource Tb}"/>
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
                      <TextBlock Text="Default usage location" Style="{StaticResource Label}"/>
                      <TextBox x:Name="OrgDefaultUsageLocation" Style="{StaticResource Tb}"/>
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
                    <Button x:Name="FormatAddButton" Content="Add" Style="{StaticResource Btn}" Width="76" Margin="0,0,6,0"/>
                    <Button x:Name="FormatUpdateButton" Content="Update selected" Style="{StaticResource Btn}" Width="126" Margin="0,0,6,0"/>
                    <Button x:Name="FormatRemoveButton" Content="Remove" Style="{StaticResource Btn}" Width="82"/>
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
                  <Grid Margin="0,8,0,0">
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="10"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0">
                      <TextBlock Text="Code (for example US)" Style="{StaticResource Label}"/>
                      <TextBox x:Name="UsageCodeInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2">
                      <TextBlock Text="Name" Style="{StaticResource Label}"/>
                      <TextBox x:Name="UsageNameInput" Style="{StaticResource Tb}"/>
                    </StackPanel>
                  </Grid>
                  <CheckBox x:Name="UsageDefaultCheck" Content="Default usage location" Style="{StaticResource Chk}"/>
                  <StackPanel Orientation="Horizontal" Margin="0,6,0,0">
                    <Button x:Name="UsageAddButton" Content="Add" Style="{StaticResource Btn}" Width="70" Margin="0,0,6,0"/>
                    <Button x:Name="UsageUpdateButton" Content="Update selected" Style="{StaticResource Btn}" Width="120" Margin="0,0,6,0"/>
                    <Button x:Name="UsageRemoveButton" Content="Remove" Style="{StaticResource Btn}" Width="76"/>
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
                      <TextBlock Text="Usage location" Style="{StaticResource Label}"/>
                      <TextBox x:Name="LocUsageInput" Style="{StaticResource Tb}"/>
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
                    <Button x:Name="LocationAddButton" Content="Add" Style="{StaticResource Btn}" Width="70" Margin="0,0,6,0"/>
                    <Button x:Name="LocationUpdateButton" Content="Update selected" Style="{StaticResource Btn}" Width="120" Margin="0,0,6,0"/>
                    <Button x:Name="LocationRemoveButton" Content="Remove" Style="{StaticResource Btn}" Width="76"/>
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
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="12"/>
              <ColumnDefinition Width="*"/>
            </Grid.ColumnDefinitions>
            <StackPanel Grid.Column="0">
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Text="License catalog" Style="{StaticResource Head}"/>
                  <TextBlock Style="{StaticResource Hint}" Text="Optional friendly mapping. Assignable licenses are discovered from the connected tenant; entries here provide keys, display names and disabled plans."/>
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
                    <Button x:Name="LicenseAddButton" Content="Add" Style="{StaticResource Btn}" Width="70" Margin="0,0,6,0"/>
                    <Button x:Name="LicenseUpdateButton" Content="Update selected" Style="{StaticResource Btn}" Width="120" Margin="0,0,6,0"/>
                    <Button x:Name="LicenseRemoveButton" Content="Remove" Style="{StaticResource Btn}" Width="76"/>
                  </StackPanel>
                </StackPanel>
              </Border>
            </StackPanel>
            <StackPanel Grid.Column="2">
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
                    <Button x:Name="GroupAddButton" Content="Add" Style="{StaticResource Btn}" Width="70" Margin="0,0,6,0"/>
                    <Button x:Name="GroupUpdateButton" Content="Update selected" Style="{StaticResource Btn}" Width="120" Margin="0,0,6,0"/>
                    <Button x:Name="GroupRemoveButton" Content="Remove" Style="{StaticResource Btn}" Width="76"/>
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
                  <Button x:Name="DeptAddButton" Content="Add" Style="{StaticResource Btn}" Width="70" Margin="0,0,6,0"/>
                  <Button x:Name="DeptRemoveButton" Content="Remove" Style="{StaticResource Btn}" Width="76"/>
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
                    <TextBlock Text="Default license keys (multi-select)" Style="{StaticResource Label}"/>
                    <ListBox x:Name="DeptLicenseKeysList" SelectionMode="Multiple" Style="{StaticResource ListBoxStyle}" Height="100"/>
                  </StackPanel>
                  <StackPanel Grid.Column="2">
                    <TextBlock Text="Default group keys (multi-select)" Style="{StaticResource Label}"/>
                    <ListBox x:Name="DeptGroupKeysList" SelectionMode="Multiple" Style="{StaticResource ListBoxStyle}" Height="100"/>
                  </StackPanel>
                </Grid>
                <Button x:Name="DeptUpdateButton" Content="Apply changes to selected department" Style="{StaticResource Btn}" Width="250" HorizontalAlignment="Left" Margin="0,8,0,0"/>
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
            <Button x:Name="RefreshPreviewButton" Content="Refresh preview" Style="{StaticResource Btn}" Width="130" Margin="0,0,8,0"/>
            <Button x:Name="ValidatePreviewButton" Content="Validate JSON" Style="{StaticResource Btn}" Width="120" Margin="0,0,8,0"/>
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
        <Button Grid.Column="1" x:Name="FooterReloadButton" Content="Reload file" Style="{StaticResource Btn}" Width="104" Margin="0,0,8,0"/>
        <Button Grid.Column="2" x:Name="FooterSaveButton" Content="Save configuration" Style="{StaticResource BtnPrimary}" Width="160"/>
      </Grid>
    </Border>
  </Grid>
</Window>
'@

$controlNames = @(
    'ConfigPathText', 'LoadButton', 'SaveButton', 'SaveAsButton', 'ValidateButton', 'SetupStatusText', 'SetupTabs',
    'OrgDisplayName', 'OrgCompanyName', 'OrgDefaultDomain', 'OrgDefaultUsageLocation', 'OrgDefaultLanguage', 'OrgLogoPath', 'OrgAllowedDomains',
    'DefaultsDepartmentCombo', 'DefaultsLocationCombo', 'DefaultsAccountEnabledCheck',
    'ReqDepartmentCheck', 'ReqLocationCheck', 'ReqJobTitleCheck', 'ReqManagerCheck', 'ReqLicenseCheck', 'ReqGroupCheck',
    'PasswordLengthInput', 'PasswordStyleCombo', 'PasswordWordCountInput', 'PasswordSeparatorCombo', 'PasswordRequireChangeCheck',
    'SafetyDryRunCheck', 'SafetyTypedConfirmCheck', 'SafetyMaxCreatesInput', 'LoggingWriteJsonCheck',
    'UsernameLowercaseCheck', 'UsernameStripDiacriticsCheck', 'UsernameMaxLengthInput', 'CollisionMaxAttemptsInput', 'CollisionSuffixStartInput',
    'FormatList', 'FormatIdInput', 'FormatLabelInput', 'FormatPatternInput', 'FormatEnabledCheck', 'FormatAddButton', 'FormatUpdateButton', 'FormatRemoveButton', 'ReservedInput',
    'UsageList', 'UsageCodeInput', 'UsageNameInput', 'UsageDefaultCheck', 'UsageAddButton', 'UsageUpdateButton', 'UsageRemoveButton',
    'LocationList', 'LocIdInput', 'LocNameInput', 'LocUsageInput', 'LocOfficeInput', 'LocCompanyInput', 'LocStreetInput', 'LocCityInput', 'LocStateInput', 'LocPostalInput', 'LocCountryInput', 'LocPhoneInput', 'LocLanguageInput', 'LocationAddButton', 'LocationUpdateButton', 'LocationRemoveButton',
    'LicenseList', 'LicKeyInput', 'LicDisplayNameInput', 'LicSkuPartInput', 'LicDisabledPlansInput', 'LicenseAddButton', 'LicenseUpdateButton', 'LicenseRemoveButton',
    'GroupList', 'GrpKeyInput', 'GrpDisplayNameInput', 'GrpIdInput', 'GroupAddButton', 'GroupUpdateButton', 'GroupRemoveButton',
    'DeptList', 'DeptIdInput', 'DeptNameInput', 'DeptDefaultLocationCombo', 'DeptDefaultJobTitleInput', 'DeptJobTitlesInput', 'DeptLicenseSkusInput', 'DeptLicenseKeysList', 'DeptGroupKeysList', 'DeptAddButton', 'DeptUpdateButton', 'DeptRemoveButton',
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

function Get-JsonFromModel {
    return ($script:Model | ConvertTo-Json -Depth 20)
}

function Update-ListSources {
    # Refresh combo boxes and selection lists that depend on list values.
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

        $licKeys = @()
        foreach ($lic in @($script:Model['licenses'])) { $k = Get-MapText $lic 'key'; if ($k) { $licKeys += $k } }
        $grpKeys = @()
        foreach ($g in @($script:Model['groups'])) { $k = Get-MapText $g 'key'; if ($k) { $grpKeys += $k } }

        $script:UsageList.ItemsSource = @(@($script:Model['usageLocations']) | ForEach-Object { '{0} - {1}' -f (Get-MapText $_ 'code'), (Get-MapText $_ 'name') })
        $script:LocationList.ItemsSource = @(@($script:Model['locations']) | ForEach-Object { '{0} - {1}' -f (Get-MapText $_ 'id'), (Get-MapText $_ 'name') })
        $script:LicenseList.ItemsSource = @(@($script:Model['licenses']) | ForEach-Object { '{0} - {1} ({2})' -f (Get-MapText $_ 'key'), (Get-MapText $_ 'displayName'), (Get-MapText $_ 'skuPartNumber') })
        $script:GroupList.ItemsSource = @(@($script:Model['groups']) | ForEach-Object { '{0} - {1}' -f (Get-MapText $_ 'key'), (Get-MapText $_ 'displayName') })
        $script:DeptList.ItemsSource = @(@($script:Model['departments']) | ForEach-Object { '{0} - {1}' -f (Get-MapText $_ 'id'), (Get-MapText $_ 'name') })
        $formats = @($script:Model['username']['formats'])
        $script:FormatList.ItemsSource = @($formats | ForEach-Object { '{0} - {1} [{2}]{3}' -f (Get-MapText $_ 'id'), (Get-MapText $_ 'pattern'), (Get-MapText $_ 'label'), $(if (Get-MapBool $_ 'enabled' $true) { '' } else { ' (disabled)' }) })

        $script:DeptLicenseKeysList.ItemsSource = @($licKeys)
        $script:DeptGroupKeysList.ItemsSource = @($grpKeys)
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
    $script:UsageList.SelectedIndex = 0
    $script:LocationList.SelectedIndex = 0
    $script:LicenseList.SelectedIndex = 0
    $script:GroupList.SelectedIndex = 0
    $script:DeptList.SelectedIndex = 0
    $script:FormatList.SelectedIndex = 0
}

function Load-ConfigIntoUi {
    $m = $script:Model
    $org = $m['organization']
    $script:OrgDisplayName.Text = Get-MapText $org 'displayName'
    $script:OrgCompanyName.Text = Get-MapText $org 'companyName'
    $script:OrgDefaultDomain.Text = Get-MapText $org 'defaultDomain'
    $script:OrgDefaultUsageLocation.Text = Get-MapText $org 'defaultUsageLocation'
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
    $script:DefaultsDepartmentCombo.SelectedValue = Get-MapText $defs 'departmentId'
    $script:DefaultsLocationCombo.SelectedValue = Get-MapText $defs 'locationId'
    $script:JsonPreviewBox.Text = Get-JsonFromModel
}

function Update-ModelFromSimpleUi {
    $m = $script:Model
    $org = $m['organization']
    $org['displayName'] = [string]$script:OrgDisplayName.Text
    $org['companyName'] = [string]$script:OrgCompanyName.Text
    $org['defaultDomain'] = [string]$script:OrgDefaultDomain.Text
    $org['defaultUsageLocation'] = [string]$script:OrgDefaultUsageLocation.Text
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
}

function Sync-UsageEditor {
    $idx = [int]$script:UsageList.SelectedIndex
    $items = @($script:Model['usageLocations'])
    if ($idx -lt 0 -or $idx -ge $items.Count) { return }
    $it = $items[$idx]
    $it['code'] = ([string]$script:UsageCodeInput.Text).Trim()
    $it['name'] = ([string]$script:UsageNameInput.Text).Trim()
    $it['default'] = [bool](Get-Checked $script:UsageDefaultCheck)
}
function Load-UsageEditor {
    $idx = [int]$script:UsageList.SelectedIndex
    $items = @($script:Model['usageLocations'])
    if ($idx -lt 0 -or $idx -ge $items.Count) {
        $script:UsageCodeInput.Text = ''; $script:UsageNameInput.Text = ''; $script:UsageDefaultCheck.IsChecked = $false
        return
    }
    $it = $items[$idx]
    $script:UsageCodeInput.Text = Get-MapText $it 'code'
    $script:UsageNameInput.Text = Get-MapText $it 'name'
    $script:UsageDefaultCheck.IsChecked = Get-MapBool $it 'default' $false
}

function Sync-LocationEditor {
    $idx = [int]$script:LocationList.SelectedIndex
    $items = @($script:Model['locations'])
    if ($idx -lt 0 -or $idx -ge $items.Count) { return }
    $it = $items[$idx]
    $it['id'] = ([string]$script:LocIdInput.Text).Trim()
    $it['name'] = ([string]$script:LocNameInput.Text).Trim()
    $it['usageLocation'] = ([string]$script:LocUsageInput.Text).Trim()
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
    $idx = [int]$script:LocationList.SelectedIndex
    $items = @($script:Model['locations'])
    if ($idx -lt 0 -or $idx -ge $items.Count) {
        foreach ($b in @($script:LocIdInput, $script:LocNameInput, $script:LocUsageInput, $script:LocOfficeInput, $script:LocCompanyInput, $script:LocStreetInput, $script:LocCityInput, $script:LocStateInput, $script:LocPostalInput, $script:LocCountryInput, $script:LocPhoneInput, $script:LocLanguageInput)) { $b.Text = '' }
        return
    }
    $it = $items[$idx]
    $script:LocIdInput.Text = Get-MapText $it 'id'
    $script:LocNameInput.Text = Get-MapText $it 'name'
    $script:LocUsageInput.Text = Get-MapText $it 'usageLocation'
    $script:LocOfficeInput.Text = Get-MapText $it 'office'
    $script:LocCompanyInput.Text = Get-MapText $it 'companyName'
    $script:LocStreetInput.Text = Get-MapText $it 'streetAddress'
    $script:LocCityInput.Text = Get-MapText $it 'city'
    $script:LocStateInput.Text = Get-MapText $it 'state'
    $script:LocPostalInput.Text = Get-MapText $it 'postalCode'
    $script:LocCountryInput.Text = Get-MapText $it 'country'
    $script:LocPhoneInput.Text = Get-MapText $it 'phone'
    $script:LocLanguageInput.Text = Get-MapText $it 'preferredLanguage'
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
    $licSel = @($script:DeptLicenseKeysList.SelectedItems | ForEach-Object { [string]$_ })
    $grpSel = @($script:DeptGroupKeysList.SelectedItems | ForEach-Object { [string]$_ })
    $it['licenseKeys'] = @($licSel)
    $it['groupKeys'] = @($grpSel)
}
function Load-DeptEditor {
    $idx = [int]$script:DeptList.SelectedIndex
    $items = @($script:Model['departments'])
    $script:DeptLicenseKeysList.SelectedItems.Clear()
    $script:DeptGroupKeysList.SelectedItems.Clear()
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
    $licSet = @{}
    foreach ($k in @(Get-MapArray $it 'licenseKeys')) { $licSet[[string]$k] = $true }
    for ($i = 0; $i -lt @($script:DeptLicenseKeysList.Items).Count; $i++) {
        $val = [string]$script:DeptLicenseKeysList.Items[$i]
        if ($licSet.ContainsKey($val)) { $script:DeptLicenseKeysList.SelectedItems.Add($script:DeptLicenseKeysList.Items[$i]) }
    }
    $grpSet = @{}
    foreach ($k in @(Get-MapArray $it 'groupKeys')) { $grpSet[[string]$k] = $true }
    for ($i = 0; $i -lt @($script:DeptGroupKeysList.Items).Count; $i++) {
        $val = [string]$script:DeptGroupKeysList.Items[$i]
        if ($grpSet.ContainsKey($val)) { $script:DeptGroupKeysList.SelectedItems.Add($script:DeptGroupKeysList.Items[$i]) }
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

function Test-SetupConfigText {
    <# Writes the candidate JSON to a temp file and runs M365-Onboarding-GUI.ps1 -CheckConfig when found beside this script. #>
    param([string]$JsonText)
    $tempFile = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), ('onboarding_setup_' + [guid]::NewGuid().ToString('N') + '.json'))
    try {
        [System.IO.File]::WriteAllText($tempFile, $JsonText, [System.Text.UTF8Encoding]::new($false))
        $mainScript = Join-Path $PSScriptRoot 'M365-Onboarding-GUI.ps1'
        if (-not (Test-Path -LiteralPath $mainScript)) {
            return [pscustomobject]@{ Ok = $true; Output = 'JSON saved; main tool not found beside setup.ps1 so -CheckConfig validation was skipped.'; UsedTool = $false }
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
            return [pscustomobject]@{ Ok = $false; Output = 'Configuration validation timed out after 30 seconds.'; UsedTool = $true }
        }
        $outText = ($stdoutTask.Result + [Environment]::NewLine + $stderrTask.Result).Trim()
        if ($proc.ExitCode -eq 0) {
            return [pscustomobject]@{ Ok = $true; Output = $outText; UsedTool = $true }
        }
        return [pscustomobject]@{ Ok = $false; Output = $outText; UsedTool = $true }
    } catch {
        return [pscustomobject]@{ Ok = $false; Output = ('Validation could not run: {0}' -f $_.Exception.Message); UsedTool = $false }
    } finally {
        try { if (Test-Path -LiteralPath $tempFile) { Remove-Item -LiteralPath $tempFile -Force } } catch { }
    }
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
    Sync-AllEditors
    Update-ModelFromSimpleUi
    $json = Get-JsonFromModel
    $script:JsonPreviewBox.Text = $json
    $check = Test-SetupConfigText -JsonText $json
    if (-not [bool]$check.Ok) {
        $answer = [System.Windows.MessageBox]::Show($script:Window, ('Validation reported errors for the configuration:{0}{0}{1}{0}{0}Save anyway? The main tool may reject this configuration until it is fixed.' -f [Environment]::NewLine, [string]$check.Output), 'Configuration validation failed', 'YesNo', 'Warning')
        if ($answer -ne [System.Windows.MessageBoxResult]::Yes) {
            Set-Status 'Save cancelled - fix the validation errors and try again.'
            return $false
        }
    }
    try {
        $TargetPath = Write-SetupConfigFile -TargetPath $TargetPath -JsonText ($json + [Environment]::NewLine)
    } catch {
        Set-Status ('Could not save {0}: {1}' -f $TargetPath, $_.Exception.Message)
        [System.Windows.MessageBox]::Show($script:Window, ('Could not save {0}:{1}{1}{2}' -f $TargetPath, [Environment]::NewLine, $_.Exception.Message), 'Configuration save failed', 'OK', 'Warning') | Out-Null
        return $false
    }
    $script:ConfigPath = $TargetPath
    $script:ConfigPathText.Text = ('Configuration: {0}' -f $TargetPath)
    $summary = if ([bool]$check.Ok) { 'Configuration saved and validated.' } else { 'Configuration saved with validation warnings.' }
    Set-Status ('{0} {1}' -f $summary, $TargetPath)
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
        return $true
    } catch {
        if (-not $ValidateOnly) {
            [System.Windows.MessageBox]::Show($script:Window, ('Could not load {0}:{1}{1}{2}' -f $Path, [Environment]::NewLine, $_.Exception.Message), 'Configuration load failed', 'OK', 'Warning') | Out-Null
        }
        Set-Status ('Could not load {0}: {1}' -f $Path, $_.Exception.Message)
        return $false
    }
}

# ---- Event handlers -------------------------------------------------------------------------------
$script:FormatList.Add_SelectionChanged({ if (-not $script:IsLoadingLists) { Load-FormatEditor } })
$script:UsageList.Add_SelectionChanged({ if (-not $script:IsLoadingLists) { Load-UsageEditor } })
$script:LocationList.Add_SelectionChanged({ if (-not $script:IsLoadingLists) { Load-LocationEditor } })
$script:LicenseList.Add_SelectionChanged({ if (-not $script:IsLoadingLists) { Load-LicenseEditor } })
$script:GroupList.Add_SelectionChanged({ if (-not $script:IsLoadingLists) { Load-GroupEditor } })
$script:DeptList.Add_SelectionChanged({ if (-not $script:IsLoadingLists) { Load-DeptEditor } })

$script:FormatAddButton.Add_Click({
        Sync-FormatEditor
        $formats = @($script:Model['username']['formats'])
        $formats += [ordered]@{ id = 'new-format'; label = 'New format'; pattern = '{first}.{last}'; enabled = $true }
        $script:Model['username']['formats'] = @($formats)
        Update-ListSources
        $script:FormatList.SelectedIndex = $formats.Count - 1
        Load-FormatEditor
        Set-Status 'Format added. Edit the fields and select Update selected.'
    })
$script:FormatUpdateButton.Add_Click({
        $idx = [int]$script:FormatList.SelectedIndex
        Sync-FormatEditor
        Update-ListSources
        if ($idx -ge 0) { $script:FormatList.SelectedIndex = $idx; Load-FormatEditor }
        Set-Status 'Format updated.'
    })
$script:FormatRemoveButton.Add_Click({
        $idx = [int]$script:FormatList.SelectedIndex
        $formats = @($script:Model['username']['formats'])
        if ($idx -lt 0 -or $idx -ge $formats.Count) { return }
        $keep = @()
        for ($i = 0; $i -lt $formats.Count; $i++) { if ($i -ne $idx) { $keep += $formats[$i] } }
        $script:Model['username']['formats'] = @($keep)
        Update-ListSources
        $script:FormatList.SelectedIndex = [Math]::Min($idx, $keep.Count - 1)
        Load-FormatEditor
        Set-Status 'Format removed.'
    })

$script:UsageAddButton.Add_Click({
        Sync-UsageEditor
        $items = @($script:Model['usageLocations'])
        $items += [ordered]@{ code = 'XX'; name = 'New usage location'; default = $false }
        $script:Model['usageLocations'] = @($items)
        Update-ListSources
        $script:UsageList.SelectedIndex = $items.Count - 1
        Load-UsageEditor
        Set-Status 'Usage location added.'
    })
$script:UsageUpdateButton.Add_Click({
        $idx = [int]$script:UsageList.SelectedIndex
        Sync-UsageEditor
        Update-ListSources
        if ($idx -ge 0) { $script:UsageList.SelectedIndex = $idx; Load-UsageEditor }
        Set-Status 'Usage location updated.'
    })
$script:UsageRemoveButton.Add_Click({
        $idx = [int]$script:UsageList.SelectedIndex
        $items = @($script:Model['usageLocations'])
        if ($idx -lt 0 -or $idx -ge $items.Count) { return }
        $keep = @(); for ($i = 0; $i -lt $items.Count; $i++) { if ($i -ne $idx) { $keep += $items[$i] } }
        $script:Model['usageLocations'] = @($keep)
        Update-ListSources
        $script:UsageList.SelectedIndex = [Math]::Min($idx, $keep.Count - 1)
        Load-UsageEditor
        Set-Status 'Usage location removed.'
    })

$script:LocationAddButton.Add_Click({
        Sync-LocationEditor
        $items = @($script:Model['locations'])
        $items += [ordered]@{ id = 'new-location'; name = 'New location'; usageLocation = 'US'; office = ''; companyName = ''; streetAddress = ''; city = ''; state = ''; postalCode = ''; country = ''; phone = ''; preferredLanguage = 'en-US' }
        $script:Model['locations'] = @($items)
        Update-ListSources
        $script:LocationList.SelectedIndex = $items.Count - 1
        Load-LocationEditor
        Set-Status 'Location added.'
    })
$script:LocationUpdateButton.Add_Click({
        $idx = [int]$script:LocationList.SelectedIndex
        Sync-LocationEditor
        Update-ListSources
        if ($idx -ge 0) { $script:LocationList.SelectedIndex = $idx; Load-LocationEditor }
        Set-Status 'Location updated.'
    })
$script:LocationRemoveButton.Add_Click({
        $idx = [int]$script:LocationList.SelectedIndex
        $items = @($script:Model['locations'])
        if ($idx -lt 0 -or $idx -ge $items.Count) { return }
        $keep = @(); for ($i = 0; $i -lt $items.Count; $i++) { if ($i -ne $idx) { $keep += $items[$i] } }
        $script:Model['locations'] = @($keep)
        Update-ListSources
        $script:LocationList.SelectedIndex = [Math]::Min($idx, $keep.Count - 1)
        Load-LocationEditor
        Set-Status 'Location removed.'
    })

$script:LicenseAddButton.Add_Click({
        Sync-LicenseEditor
        $items = @($script:Model['licenses'])
        $items += [ordered]@{ key = 'new-license'; displayName = 'New license'; skuPartNumber = ''; disabledPlans = @() }
        $script:Model['licenses'] = @($items)
        Update-ListSources
        $script:LicenseList.SelectedIndex = $items.Count - 1
        Load-LicenseEditor
        Set-Status 'License added.'
    })
$script:LicenseUpdateButton.Add_Click({
        $idx = [int]$script:LicenseList.SelectedIndex
        Sync-LicenseEditor
        Update-ListSources
        if ($idx -ge 0) { $script:LicenseList.SelectedIndex = $idx; Load-LicenseEditor }
        Set-Status 'License updated.'
    })
$script:LicenseRemoveButton.Add_Click({
        $idx = [int]$script:LicenseList.SelectedIndex
        $items = @($script:Model['licenses'])
        if ($idx -lt 0 -or $idx -ge $items.Count) { return }
        $keep = @(); for ($i = 0; $i -lt $items.Count; $i++) { if ($i -ne $idx) { $keep += $items[$i] } }
        $script:Model['licenses'] = @($keep)
        Update-ListSources
        $script:LicenseList.SelectedIndex = [Math]::Min($idx, $keep.Count - 1)
        Load-LicenseEditor
        Set-Status 'License removed.'
    })

$script:GroupAddButton.Add_Click({
        Sync-GroupEditor
        $items = @($script:Model['groups'])
        $items += [ordered]@{ key = 'new-group'; displayName = 'New group'; id = '' }
        $script:Model['groups'] = @($items)
        Update-ListSources
        $script:GroupList.SelectedIndex = $items.Count - 1
        Load-GroupEditor
        Set-Status 'Group added.'
    })
$script:GroupUpdateButton.Add_Click({
        $idx = [int]$script:GroupList.SelectedIndex
        Sync-GroupEditor
        Update-ListSources
        if ($idx -ge 0) { $script:GroupList.SelectedIndex = $idx; Load-GroupEditor }
        Set-Status 'Group updated.'
    })
$script:GroupRemoveButton.Add_Click({
        $idx = [int]$script:GroupList.SelectedIndex
        $items = @($script:Model['groups'])
        if ($idx -lt 0 -or $idx -ge $items.Count) { return }
        $keep = @(); for ($i = 0; $i -lt $items.Count; $i++) { if ($i -ne $idx) { $keep += $items[$i] } }
        $script:Model['groups'] = @($keep)
        Update-ListSources
        $script:GroupList.SelectedIndex = [Math]::Min($idx, $keep.Count - 1)
        Load-GroupEditor
        Set-Status 'Group removed.'
    })

$script:DeptAddButton.Add_Click({
        Sync-DeptEditor
        $items = @($script:Model['departments'])
        $items += [ordered]@{ id = 'new-department'; name = 'New department'; defaultLocationId = ''; jobTitles = @(); defaultJobTitle = ''; licenseKeys = @(); groupKeys = @(); licenseSkuPartNumbers = @() }
        $script:Model['departments'] = @($items)
        Update-ListSources
        $script:DeptList.SelectedIndex = $items.Count - 1
        Load-DeptEditor
        Set-Status 'Department added.'
    })
$script:DeptUpdateButton.Add_Click({
        $idx = [int]$script:DeptList.SelectedIndex
        Sync-DeptEditor
        Update-ListSources
        if ($idx -ge 0) { $script:DeptList.SelectedIndex = $idx; Load-DeptEditor }
        Set-Status 'Department updated.'
    })
$script:DeptRemoveButton.Add_Click({
        $idx = [int]$script:DeptList.SelectedIndex
        $items = @($script:Model['departments'])
        if ($idx -lt 0 -or $idx -ge $items.Count) { return }
        $keep = @(); for ($i = 0; $i -lt $items.Count; $i++) { if ($i -ne $idx) { $keep += $items[$i] } }
        $script:Model['departments'] = @($keep)
        Update-ListSources
        $script:DeptList.SelectedIndex = [Math]::Min($idx, $keep.Count - 1)
        Load-DeptEditor
        Set-Status 'Department removed.'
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
        if ($ok) { $null = Open-SetupConfigFile -Path ([string]$dlg.FileName) }
    })
$script:FooterReloadButton.Add_Click({ $null = Open-SetupConfigFile -Path $script:ConfigPath })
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
        Sync-AllEditors
        Update-ModelFromSimpleUi
        $script:JsonPreviewBox.Text = Get-JsonFromModel
        Set-Status 'JSON preview refreshed.'
    })
$script:ValidateButton.Add_Click({
        Sync-AllEditors
        Update-ModelFromSimpleUi
        $json = Get-JsonFromModel
        $script:JsonPreviewBox.Text = $json
        $check = Test-SetupConfigText -JsonText $json
        if ([bool]$check.Ok) {
            Set-Status 'Validation passed.'
            [System.Windows.MessageBox]::Show($script:Window, ('Configuration is valid.{0}{0}{1}' -f [Environment]::NewLine, [string]$check.Output), 'Configuration valid', 'OK', 'Information') | Out-Null
        } else {
            Set-Status 'Validation failed.'
            [System.Windows.MessageBox]::Show($script:Window, ('Configuration validation failed:{0}{0}{1}' -f [Environment]::NewLine, [string]$check.Output), 'Configuration invalid', 'OK', 'Warning') | Out-Null
        }
    })
$script:ValidatePreviewButton.Add_Click({
        try { [void]$script:ValidateButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))) } catch { }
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
