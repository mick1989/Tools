#Requires -Version 5.1
<#
.SYNOPSIS
    Intune Assignments Manager Tool (WPF).
.DESCRIPTION
    Tabbladen (na 'Verbinden met Graph'):
      - Configuration Policies : Settings Catalog, Device Config (incl. update
        rings), Administrative Templates, Security Baselines
      - Apps                   : alle Intune-apps, toevoegen en bulk-import
      - Compliance             : compliance policies
      - Scripts & Remediations : platform scripts, remediations (met schema),
        macOS shell scripts en custom attributes
      - Autopilot              : deployment profiles aanmaken/bewerken (met
        dynamische groep op group tag), assignments, apparaten (group tag
        wijzigen, hardware hash importeren, sync, verwijderen)
      - Enrollment             : Enrollment Status Page, device platform/limit
        restrictions en de Autopilot-profielen
      - Windows Update         : feature, quality en driver updates
      - App Protection & Config: MAM- en app configuration policies
      - Filters                : assignment filters
      - Assignments overview   : alle toewijzingen in 1 lijst, per groep zoeken,
        groep kopieren/vervangen, export naar CSV
    Elk tabblad kan: include/exclude (los en in bulk), Alle gebruikers/apparaten,
    filters, inhoud bekijken en vergelijken, bewerken, dupliceren, verwijderen
    met JSON-backup en export/import als JSON (ook naar een andere tenant).

    Oorspronkelijke onderdelen:
      - Configuration Policies: Settings Catalog + klassieke Device Configuration
        profielen. Per policy groep(en) includen/excluden, of toewijzen aan
        Alle gebruikers / Alle apparaten.
      - Apps: alle Intune-apps (mobileApps). Per app groep(en) includen/excluden
        met een zichtbaar gekozen install intent (Required / Available /
        Uninstall / Available without enrollment). De intent van een bestaande
        toewijzing kan ook achteraf gewijzigd worden.
    Beide tabbladen ondersteunen het selecteren en bewerken van meerdere
    items tegelijk (bulk include/exclude).

    Policy-inhoud: dubbelklik op een policy (of 'Inhoud bekijken') toont alle
    instellingen. Bij meerdere geselecteerde policies worden de instellingen
    naast elkaar gezet (gelijk / conflict / uniek), te exporteren naar CSV.
    Settings Catalog policies met hetzelfde platform/technologie/template
    kunnen samengevoegd worden tot een nieuwe policy (bronnen blijven intact).

    Policies verwijderen (los of in bulk): na bevestiging wordt van elke
    policy eerst een JSON-backup (incl. instellingen en toewijzingen) gemaakt
    in de map 'Policy-backups' naast dit script; mislukt de backup, dan wordt
    die policy niet verwijderd.

    Bestaande assignments behouden bij opslaan hun oorspronkelijke target
    en app-instellingen (notificaties, delivery optimization, etc.).

    Assignment filters: elke include-toewijzing (groep, Alle gebruikers,
    Alle apparaten) kan een filter krijgen in include- of exclude-modus, los
    of in bulk. Het tabblad 'Filters' toont alle filters met hun gebruik en
    kan filters aanmaken, wijzigen, valideren en verwijderen (met regelbouwer).

    Apps toevoegen (tabblad Apps > '+ App toevoegen') voor alle platformen, met logo:
      Windows : Win32 (.intunewin), MSI (LOB), Microsoft Store (WinGet),
                Microsoft 365 Apps, Microsoft Edge, weblink
      iOS     : App Store (zoeken), LOB (.ipa), weblink
      Android : Store-app (device admin), LOB (.apk), weblink
      macOS   : PKG, DMG, Microsoft Edge, Microsoft 365 Apps, Defender, weblink
    Bulk-import (tabblad Apps > 'Map scannen (.intunewin)'): scant een map
    (optioneel met submappen) op .intunewin-bestanden en importeert de
    aangevinkte als Win32-apps. MSI-pakketten en PSADT krijgen automatisch
    opdrachten (en bij MSI detectie). Onder 'Toewijzingen na import' stel je
    toewijzingen in (Required / Available / Uninstall, groep, Alle gebruikers,
    Alle apparaten, uitsluiting, optioneel met filter); elke geimporteerde app
    krijgt die direct na publicatie. Naast het pakket worden herkend:
      <naam>.detection.ps1 / <naam>.detect.ps1 / detection.ps1 / detect.ps1
      <naam>.png/.jpg, logo.png/.jpg of icon.png/.jpg (logo van de app)
      <naam>.json of intune.json, bijvoorbeeld:
        { "displayName": "7-Zip", "publisher": "Igor Pavlov", "version": "24.08",
          "description": "...", "installCommandLine": "...", "uninstallCommandLine": "...",
          "runAsAccount": "system", "logo": "7zip.png",
          "detection": { "type": "file", "path": "C:\\Program Files\\7-Zip", "fileOrFolderName": "7z.exe" } }
      detection.type: msi (productCode) | file (path, fileOrFolderName) |
                      registry (keyPath, valueName, value) | script (script)
    Bestanden worden versleuteld en in blokken naar Intune geupload. Apps
    kunnen ook bewerkt (naam, beschrijving, logo, ...) en verwijderd worden (met
    JSON-backup van de app-gegevens en toewijzingen in 'App-backups').
.NOTES
    Vereist: Microsoft.Graph.Authentication module
    Installeren: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
    Scopes:   DeviceManagementConfiguration / ServiceConfig / Apps / Scripts
              .ReadWrite.All en Group.ReadWrite.All (admin consent nodig).
              Scripts staat sinds juli 2025 los van Configuration; Group.ReadWrite
              is nodig om dynamische Autopilot-groepen aan te maken.
#>

if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    $script = $MyInvocation.MyCommand.Path
    if ($script) {
        Start-Process powershell.exe -ArgumentList "-STA -NoProfile -ExecutionPolicy Bypass -File `"$script`"" -Wait
    }
    exit
}

Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.Data
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

#region --- Globale state ---

$script:GraphRoot      = "https://graph.microsoft.com/v1.0"
$script:GraphBeta      = "https://graph.microsoft.com/beta"
$script:GroupNameCache = @{}
$script:Tabs           = @{}
$script:Window         = $null
$script:NameAllUsers   = "Alle gebruikers"
$script:NameAllDevices = "Alle apparaten"
$script:BackupRoot     = if ($PSScriptRoot) { Join-Path $PSScriptRoot 'Policy-backups' }
                         else { Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Intune-Policy-backups' }
$script:AppBackupRoot  = if ($PSScriptRoot) { Join-Path $PSScriptRoot 'App-backups' }
                         else { Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Intune-App-backups' }

# Assignment filters (id -> filter-object), gevuld door Get-AssignmentFilters
$script:Filters        = @{}
$script:FiltersLoaded  = $false

$script:FilterPlatforms = @(
    [pscustomobject]@{ Label = 'Windows 10 en later';                 Value = 'windows10AndLater' }
    [pscustomobject]@{ Label = 'iOS/iPadOS';                          Value = 'iOS' }
    [pscustomobject]@{ Label = 'macOS';                               Value = 'macOS' }
    [pscustomobject]@{ Label = 'Android Enterprise';                  Value = 'androidForWork' }
    [pscustomobject]@{ Label = 'Android device administrator';        Value = 'android' }
    [pscustomobject]@{ Label = 'Android (AOSP)';                      Value = 'androidAOSP' }
    [pscustomobject]@{ Label = 'Windows (app protection / MAM)';      Value = 'windowsMobileApplicationManagement' }
    [pscustomobject]@{ Label = 'iOS/iPadOS (app protection / MAM)';   Value = 'iOSMobileApplicationManagement' }
    [pscustomobject]@{ Label = 'Android (app protection / MAM)';      Value = 'androidMobileApplicationManagement' }
)

# Operatoren uit getPlatformSupportedProperties -> syntax in de filterregel
$script:FilterOperators = [ordered]@{
    equals = '-eq'; notEquals = '-ne'; startsWith = '-startsWith'; notStartsWith = '-notStartsWith'
    contains = '-contains'; notContains = '-notContains'; endsWith = '-endsWith'; notEndsWith = '-notEndsWith'
    in = '-in'; notIn = '-notIn'; greaterThan = '-gt'; greaterThanOrEquals = '-ge'
    lessThan = '-lt'; lessThanOrEquals = '-le'
}

# Terugval als getPlatformSupportedProperties niet beschikbaar is
$script:FilterFallbackProps = @('deviceName', 'manufacturer', 'model', 'osVersion', 'deviceOwnership',
                                'enrollmentProfileName', 'deviceCategory', 'operatingSystemSKU', 'deviceTrustType')

$script:AppIntents = @(
    [pscustomobject]@{ Label = "Required";                     Value = "required" }
    [pscustomobject]@{ Label = "Available";                    Value = "available" }
    [pscustomobject]@{ Label = "Uninstall";                    Value = "uninstall" }
    [pscustomobject]@{ Label = "Available without enrollment"; Value = "availableWithoutEnrollment" }
)

$script:AppTypeLabels = @{
    'win32LobApp'              = 'Win32'
    'winGetApp'                = 'Microsoft Store (WinGet)'
    'officeSuiteApp'           = 'Microsoft 365 Apps'
    'windowsMicrosoftEdgeApp'  = 'Microsoft Edge'
    'windowsMobileMSI'         = 'MSI (LOB)'
    'windowsUniversalAppX'     = 'AppX/MSIX (LOB)'
    'windowsWebApp'            = 'Windows web link'
    'webApp'                   = 'Web link'
    'iosVppApp'                = 'iOS VPP'
    'iosStoreApp'              = 'iOS Store'
    'iosLobApp'                = 'iOS LOB'
    'managedIOSStoreApp'       = 'iOS Store (managed)'
    'androidManagedStoreApp'   = 'Android Managed Store'
    'androidStoreApp'          = 'Android Store'
    'androidLobApp'            = 'Android LOB'
    'managedAndroidStoreApp'   = 'Android Store (managed)'
    'macOSLobApp'              = 'macOS LOB'
    'macOSPkgApp'              = 'macOS PKG'
    'macOSDmgApp'              = 'macOS DMG'
    'macOSMicrosoftEdgeApp'    = 'macOS Edge'
    'macOSOfficeSuiteApp'      = 'macOS Office'
    'macOSMicrosoftDefenderApp' = 'macOS Defender'
    'macOSWebClip'             = 'macOS web clip'
    'iosiPadOSWebClip'         = 'iOS web clip'
    'androidManagedStoreWebApp' = 'Android web link'
    'androidForWorkApp'        = 'Android for Work'
    'microsoftStoreForBusinessApp' = 'Store for Business'
    'windowsStoreApp'          = 'Microsoft Store (legacy)'
    'windowsAppX'              = 'AppX (LOB)'
    'managedAndroidLobApp'     = 'Android LOB (managed)'
    'managedIOSLobApp'         = 'iOS LOB (managed)'
}

#endregion

#region --- UI basis-helpers ---

function New-Brush {
    param([string]$Hex)
    $b = [System.Windows.Media.BrushConverter]::new().ConvertFromString($Hex)
    $b.Freeze()
    return $b
}

function Update-UI {
    # Laat WPF de wachtrij verwerken zodat statusbalk/log direct zichtbaar
    # worden tijdens langlopende Graph-calls op de UI-thread.
    if ($script:Window) {
        $script:Window.Dispatcher.Invoke([action]{ }, [System.Windows.Threading.DispatcherPriority]::Background)
    }
}

function Wait-UI {
    param([int]$Seconds)
    $end = (Get-Date).AddSeconds($Seconds)
    while ((Get-Date) -lt $end) { Start-Sleep -Milliseconds 200; Update-UI }
}

function Get-ComboTag {
    param($Cmb)
    if ($Cmb.SelectedItem) { return [string]$Cmb.SelectedItem.Tag }
    return $null
}

function Set-ComboTag {
    param($Cmb, [string]$Value)
    foreach ($i in $Cmb.Items) {
        if ([string]$i.Tag -eq $Value) { $Cmb.SelectedItem = $i; return }
    }
}

function Show-Msg {
    param([string]$Text, [string]$Title = "Info", [string]$Button = "OK", [string]$Icon = "Information", $Owner = $null)
    if ($Owner) { return [System.Windows.MessageBox]::Show($Owner, $Text, $Title, $Button, $Icon) }
    if ($script:Window -and $script:Window.IsLoaded) {
        return [System.Windows.MessageBox]::Show($script:Window, $Text, $Title, $Button, $Icon)
    }
    return [System.Windows.MessageBox]::Show($Text, $Title, $Button, $Icon)
}

function Write-Log {
    param([string]$Message, [string]$Type = "info")
    if ($null -eq $script:LogPara) { return }
    $ts = Get-Date -Format "HH:mm:ss"
    $color = switch ($Type) {
        "success" { "#50C850" }
        "error"   { "#F05050" }
        "warning" { "#FFB432" }
        "api"     { "#82B4FF" }
        default   { "#C8C8C8" }
    }
    $prefix = switch ($Type) {
        "success" { "[OK]  " }
        "error"   { "[ERR] " }
        "warning" { "[WRN] " }
        "api"     { "[API] " }
        default   { "[INF] " }
    }
    $r1 = New-Object System.Windows.Documents.Run("$ts ")
    $r1.Foreground = New-Brush "#828282"
    $r2 = New-Object System.Windows.Documents.Run("$prefix$Message")
    $r2.Foreground = New-Brush $color
    $script:LogPara.Inlines.Add($r1)
    $script:LogPara.Inlines.Add($r2)
    $script:LogPara.Inlines.Add((New-Object System.Windows.Documents.LineBreak))
    $script:LogBox.ScrollToEnd()
}

function Set-Status {
    param([string]$Text, [string]$Type = "info")
    if ($null -eq $script:LblStatus) { return }
    $script:LblStatus.Text = $Text
    $script:StatusBar.Background = switch ($Type) {
        "success" { New-Brush "#53D4A6" }
        "error"   { New-Brush "#D64545" }
        default   { New-Brush "#01153D" }
    }
    $script:LblStatus.Foreground = if ($Type -eq 'success') { New-Brush "#01153D" } else { New-Brush "#FFFFFF" }
    # Tijdens 'App toevoegen' / bulk-import staat het hoofdvenster erachter: voortgang ook in het dialoog tonen
    if ($script:AA_Win -and $script:AA_LblProgress -and $script:AA_Win.IsVisible) { $script:AA_LblProgress.Text = $Text }
    if ($script:BI_Win -and $script:BI_LblProgress -and $script:BI_Win.IsVisible) { $script:BI_LblProgress.Text = $Text }
    Update-UI
}

function Enter-Busy {
    param([string]$Text)
    $script:MainTabs.IsEnabled   = $false
    $script:BtnConnect.IsEnabled = $false
    $script:Window.Cursor = [System.Windows.Input.Cursors]::Wait
    if ($Text) { Set-Status $Text }
}

function Exit-Busy {
    $script:MainTabs.IsEnabled   = $true
    $script:BtnConnect.IsEnabled = $true
    $script:Window.Cursor = $null
}

function New-Table {
    param([string[]]$Columns)
    $t = New-Object System.Data.DataTable
    foreach ($c in $Columns) { [void]$t.Columns.Add($c) }
    return ,$t
}

function ConvertTo-LikeLiteral {
    param([string]$Text)
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $Text.ToCharArray()) {
        $s = [string]$ch
        if ('[', ']', '*', '%' -contains $s) { [void]$sb.Append("[$s]") }
        elseif ($s -eq "'") { [void]$sb.Append("''") }
        else { [void]$sb.Append($s) }
    }
    return $sb.ToString()
}

#endregion

#region --- Graph verbinding ---

function Connect-ToGraph {
    param([string]$LoginHint)
    $scopes = @(
        "DeviceManagementConfiguration.ReadWrite.All",
        "DeviceManagementServiceConfig.ReadWrite.All",
        "DeviceManagementApps.ReadWrite.All",
        "DeviceManagementScripts.ReadWrite.All",
        "Group.ReadWrite.All"
    )
    $script:RequiredScopes = $scopes
    try {
        # Vanaf module-versie 2.34.0 dwingt Microsoft.Graph.Authentication WAM
        # (Windows Account Manager) af, waardoor Connect-MgGraph stilzwijgend het
        # al gecachte Windows-account gebruikt zonder inlogscherm of account-kiezer.
        # Versie 2.33.0 gebruikt nog de normale browser-login met account-kiezer,
        # dus die pinnen we hier expliciet vast.
        if (-not (Get-Module -Name Microsoft.Graph.Authentication)) {
            try {
                Import-Module Microsoft.Graph.Authentication -RequiredVersion 2.33.0 -ErrorAction Stop
            }
            catch {
                Write-Warning "Microsoft.Graph.Authentication 2.33.0 niet gevonden, gebruik de standaard versie (kan WAM afdwingen)."
                Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
            }
        }
        # Ontkoppel een eventuele bestaande (mogelijk verlopen of met te weinig
        # scopes gecachte) sessie eerst, anders hergebruikt Connect-MgGraph soms
        # stilzwijgend een oud token zonder de hier gevraagde scopes.
        try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch { }
        $p = @{ Scopes = $scopes; NoWelcome = $true; ErrorAction = 'Stop' }
        if ($LoginHint) { $p.LoginHint = $LoginHint }
        Connect-MgGraph @p | Out-Null
        return $true
    }
    catch {
        Show-Msg "Verbinding mislukt:`n$($_.Exception.Message)" "Fout" "OK" "Error" | Out-Null
        return $false
    }
}

function Test-Connected {
    $ctx = $null
    try { $ctx = Get-MgContext -ErrorAction Stop } catch { }
    if (-not $ctx) {
        Show-Msg "Verbind eerst met Microsoft Graph (knop rechtsboven)." "Niet verbonden" "OK" "Warning" | Out-Null
        return $false
    }
    return $true
}

function Invoke-Graph {
    param([string]$Uri, [string]$Method = "GET", $Body = $null, [switch]$Quiet, [switch]$Probe)
    $short = $Uri -replace 'https://graph\.microsoft\.com/(v1\.0|beta)/', ''
    if (-not $Quiet) { Write-Log "$Method $short" "api" }
    # SkipHttpErrorCheck: anders gooit de module bij 4xx/5xx een fout zonder
    # de response body, en zie je niet WAAROM Graph het verzoek afwijst.
    $p = @{ Uri = $Uri; Method = $Method; SkipHttpErrorCheck = $true; StatusCodeVariable = 'sc'; ErrorAction = 'Stop' }
    $json = $null
    if ($Body) { $json = ($Body | ConvertTo-Json -Depth 50); $p.Body = $json; $p.ContentType = "application/json" }
    $sc = 0
    try {
        $resp = Invoke-MgGraphRequest @p
    }
    catch {
        Write-Log "FOUT bij $Method $short`: $($_.Exception.Message)" "error"
        throw $_.Exception.Message
    }
    # Werd StatusCodeVariable niet gevuld, herken een fout dan aan de body.
    $hasError = ($resp -is [System.Collections.IDictionary] -and $resp.Contains('error')) -or ($resp -is [string] -and $resp -match '^\s*\{\s*"error"')
    if ([int]$sc -eq 0 -and $hasError) { $sc = 400 }
    if ([int]$sc -lt 400) { return $resp }

    $errMsg = "HTTP $sc"
    $detail = $resp
    if ($detail -is [string]) { try { $detail = $detail | ConvertFrom-Json } catch { } }
    if ($detail.error) {
        $inner = [string]$detail.error.message
        # Intune stopt een JSON-object in error.message; haal daar de leesbare
        # tekst (met Activity ID voor support) uit en laat de proxy-URL weg.
        try {
            $j = $inner | ConvertFrom-Json -ErrorAction Stop
            if ($j.Message) { $inner = ([string]$j.Message -replace '\s+-\s+Url:.*$', '' -replace 'Operation ID \(for customer support\): [0-]+ - ', '') }
        } catch { }
        $errMsg = "HTTP $sc $($detail.error.code): $inner"
        # Intune verstopt de echte oorzaak vaak in innerError / details.
        foreach ($d in @($detail.error.details)) { if ($d.message) { $errMsg += " | $($d.message)" } }
    }
    elseif ($resp) { $errMsg = "HTTP $sc - $($resp | ConvertTo-Json -Depth 6 -Compress)" }
    # Probe: een poging waarvoor een terugval bestaat, dus geen echte fout
    if ($Probe) { Write-Log "$Method $short niet ondersteund: $errMsg" "warning"; throw $errMsg }
    Write-Log "FOUT bij $Method $short`: $errMsg" "error"
    if ($json -and $json.Length -lt 4000) { Write-Log "Verstuurde body: $(($Body | ConvertTo-Json -Depth 50 -Compress))" "warning" }
    throw $errMsg
}

function Get-AllGraphPages {
    param([string]$Uri, [switch]$Probe)
    $all = @()
    do {
        $r = Invoke-Graph -Uri $Uri -Probe:$Probe
        if ($r.value) { $all += $r.value }
        $Uri = $r.'@odata.nextLink'
    } while ($Uri)
    return $all
}

function Get-AllGraphPagesWithAssignments {
    # Probeert assignments direct mee te laden via $expand (1 call per pagina
    # i.p.v. 1 call per item). Valt terug op zonder $expand als de endpoint
    # dat niet ondersteunt; de assignments worden dan per item opgehaald.
    param([string]$BaseUri, [string]$Select)
    try {
        return Get-AllGraphPages -Uri "$BaseUri`?`$select=$Select&`$expand=assignments"
    }
    catch {
        Write-Log "`$expand=assignments niet ondersteund, assignments worden per item opgehaald" "warning"
        return Get-AllGraphPages -Uri "$BaseUri`?`$select=$Select"
    }
}

#endregion

#region --- Intune-onderdelen (kinds) ---

# Per Graph-resource: op welk tabblad, onder welk pad en wat de assign-call
# verwacht. Mode 'items' = losse POST/DELETE per toewijzing (Autopilot);
# de rest gebruikt de assign-actie die alle toewijzingen in 1x vervangt.
# Filters/Exclude = wordt dit door Intune ondersteund voor dit onderdeel.
$script:Kinds = [ordered]@{}
function Add-Kind {
    param([string]$Kind, [string]$Tab, [string]$Label, [string]$Base = 'deviceManagement', [string]$NameProp = 'displayName',
          [string]$AssignProp = 'assignments', [string]$Select = '', [bool]$Filters = $true, [bool]$Exclude = $true,
          [bool]$AllUsers = $true, [string]$Mode = 'assign')
    $script:Kinds[$Kind] = [pscustomobject]@{
        Kind = $Kind; Tab = $Tab; Label = $Label; Base = $Base; NameProp = $NameProp; AssignProp = $AssignProp
        Select = $Select; Filters = $Filters; Exclude = $Exclude; AllUsers = $AllUsers; Mode = $Mode
    }
}
Add-Kind configurationPolicies            P 'Settings Catalog' -NameProp 'name'
Add-Kind deviceConfigurations             P 'Device Config'
Add-Kind groupPolicyConfigurations        P 'Administrative Template'
Add-Kind intents                          P 'Security Baseline (intent)' -Filters $false
Add-Kind deviceCompliancePolicies         C 'Compliance'
Add-Kind compliancePolicies               C 'Compliance (Linux)' -NameProp 'name' -Filters $false
Add-Kind deviceManagementScripts          S 'Platform script (Windows)' -AssignProp 'deviceManagementScriptAssignments' -Filters $false
Add-Kind deviceHealthScripts              S 'Remediation' -AssignProp 'deviceHealthScriptAssignments' -Select 'isGlobalScript'
Add-Kind deviceShellScripts               S 'Shell script (macOS)' -AssignProp 'deviceManagementScriptAssignments' -Filters $false
Add-Kind deviceCustomAttributeShellScripts S 'Custom attribute (macOS)' -AssignProp 'deviceManagementScriptAssignments' -Filters $false
Add-Kind windowsAutopilotDeploymentProfiles E 'Autopilot deployment profile' -Filters $false -AllUsers $false -Mode 'items'
Add-Kind deviceEnrollmentConfigurations   E 'Enrollment' -AssignProp 'enrollmentConfigurationAssignments' -Exclude $false
Add-Kind windowsFeatureUpdateProfiles     U 'Feature update' -Filters $false
Add-Kind windowsQualityUpdateProfiles     U 'Quality update (expedite)' -Filters $false
Add-Kind windowsQualityUpdatePolicies     U 'Quality update (hotpatch)' -Filters $false
Add-Kind windowsDriverUpdateProfiles      U 'Driver update' -Filters $false
Add-Kind iosManagedAppProtections         M 'App protection (iOS)'     -Base 'deviceAppManagement'
Add-Kind androidManagedAppProtections     M 'App protection (Android)' -Base 'deviceAppManagement'
Add-Kind windowsManagedAppProtections     M 'App protection (Windows)' -Base 'deviceAppManagement'
Add-Kind targetedManagedAppConfigurations M 'App config (managed apps)'    -Base 'deviceAppManagement'
Add-Kind mobileAppConfigurations          M 'App config (managed devices)' -Base 'deviceAppManagement'

$script:TabDefs = [ordered]@{
    P = @{ Header = 'Configuration Policies';   Singular = 'policy';            Plural = 'policies' }
    A = @{ Header = 'Apps';                     Singular = 'app';               Plural = 'apps' }
    C = @{ Header = 'Compliance';               Singular = 'compliance policy'; Plural = 'compliance policies' }
    S = @{ Header = 'Scripts & Remediations';   Singular = 'script';            Plural = 'scripts' }
    E = @{ Header = 'Enrollment';               Singular = 'enrollment profile'; Plural = 'enrollment profiles' }
    U = @{ Header = 'Windows Update';           Singular = 'update policy';     Plural = 'update policies' }
    M = @{ Header = 'App Protection & Config';  Singular = 'app policy';        Plural = 'app policies' }
}

# @odata.type -> leesbaar type, waar 1 resource meerdere soorten bevat
$script:ODataLabels = @{
    'windowsUpdateForBusinessConfiguration'               = 'Update ring'
    'windows10EnrollmentCompletionPageConfiguration'      = 'Enrollment Status Page'
    'deviceEnrollmentLimitConfiguration'                  = 'Device limit restriction'
    'deviceEnrollmentPlatformRestrictionConfiguration'    = 'Device platform restriction'
    'deviceEnrollmentPlatformRestrictionsConfiguration'   = 'Device platform restriction'
    'deviceEnrollmentWindowsHelloForBusinessConfiguration' = 'Windows Hello for Business'
    'deviceComanagementAuthorityConfiguration'            = 'Co-management'
    'deviceEnrollmentNotificationConfiguration'           = 'Enrollment notification'
    'windowsRestoreDeviceEnrollmentConfiguration'         = 'Windows Backup and Restore'
    'windows10CompliancePolicy'                           = 'Compliance (Windows)'
    'iosCompliancePolicy'                                 = 'Compliance (iOS)'
    'macOSCompliancePolicy'                               = 'Compliance (macOS)'
    'androidCompliancePolicy'                             = 'Compliance (Android DA)'
    'androidWorkProfileCompliancePolicy'                  = 'Compliance (Android WP)'
    'androidDeviceOwnerCompliancePolicy'                  = 'Compliance (Android)'
    'aospDeviceOwnerCompliancePolicy'                     = 'Compliance (AOSP)'
    'iosMobileAppConfiguration'                           = 'App config (iOS devices)'
    'androidManagedStoreAppConfiguration'                 = 'App config (Android devices)'
}

function Get-ItemUri {
    param($Item)
    $base = if ($Item.Kind -eq 'mobileApps') { 'deviceAppManagement' } else { $script:Kinds[$Item.Kind].Base }
    return "$script:GraphBeta/$base/$($Item.Kind)/$($Item.Id)"
}

function ConvertTo-Item {
    # Graph-object -> item zoals de tabbladen het gebruiken
    param($K, $Raw)
    $type  = ([string]$Raw.'@odata.type') -replace '^#?microsoft\.graph\.', ''
    $label = if ($script:ODataLabels.ContainsKey($type)) { $script:ODataLabels[$type] } else { $K.Label }
    # De standaardconfiguraties van de tenant gelden altijd voor iedereen
    $locked = $K.Kind -eq 'deviceEnrollmentConfigurations' -and
              (([string]$Raw.id) -match '_Default' -or ([string]$Raw.deviceEnrollmentConfigurationType) -like 'default*')
    $global = $K.Kind -eq 'deviceHealthScripts' -and [bool]$Raw.isGlobalScript
    if ($locked) { $label += ' (default)' }
    if ($global) { $label += ' (Microsoft)' }
    # Bij veel toewijzingen levert $expand maar een deel; dan apart ophalen,
    # anders zou opslaan de rest wissen.
    $loaded = $Raw.ContainsKey('assignments') -and -not $Raw.'assignments@odata.nextLink'
    return [pscustomobject]@{
        Key = "$($K.Kind)_$($Raw.id)"; Id = [string]$Raw.id; Name = [string]$Raw[$K.NameProp]
        Kind = $K.Kind; TypeLabel = $label; ODataType = $type
        Assignments = @($Raw.assignments); AssignmentsLoaded = $loaded
        Locked = $locked; NoDelete = ($locked -or $global)
    }
}

function Get-KindItems {
    param($K)
    $uri = "$script:GraphBeta/$($K.Base)/$($K.Kind)"
    $sel = "id,$($K.NameProp)"
    if ($K.Select) { $sel += ",$($K.Select)" }
    # Niet elk endpoint accepteert $select/$expand; steeds een stap eenvoudiger
    $tries = @("$uri`?`$select=$sel&`$expand=assignments", "$uri`?`$expand=assignments", $uri)
    for ($i = 0; $i -lt $tries.Count; $i++) {
        try {
            $raw = @(Get-AllGraphPages -Uri $tries[$i] -Probe)
            return @($raw | ForEach-Object { ConvertTo-Item $K $_ })
        }
        catch {
            if ($i -eq $tries.Count - 1 -or $_.Exception.Message -match 'HTTP (401|403|429|5\d\d)') { throw }
        }
    }
}

function Get-AllTabItems {
    # Alle items van een tabblad. Een onderdeel dat niet opgehaald kan worden
    # (rechten, licentie) wordt overgeslagen en in LoadFailures gemeld.
    param([string]$Tab)
    $script:LoadFailures = @()
    $all = @()
    foreach ($k in @($script:Kinds.Values | Where-Object { $_.Tab -eq $Tab })) {
        Set-Status "$($k.Label) ophalen..."
        try { $all += @(Get-KindItems $k) }
        catch {
            $script:LoadFailures += $k.Label
            Write-Log "$($k.Label) kon niet opgehaald worden: $($_.Exception.Message)" "error"
        }
    }
    return $all
}

function Get-BlockReason {
    # Waarom een actie op dit item niet kan ('' = mag wel).
    # Action: Include / Exclude / allUsers / allDevices / filter / remove
    param($Item, [string]$Action)
    if ($Item.Kind -eq 'mobileApps') { return '' }
    $k = $script:Kinds[$Item.Kind]
    if ($Item.Locked) { return "'$($Item.Name)' is een standaardconfiguratie van de tenant; de toewijzing daarvan ligt vast." }
    if ($Action -eq 'Exclude' -and -not $k.Exclude) { return "Intune ondersteunt geen exclude-groepen voor $($Item.TypeLabel). Gebruik eventueel een filter." }
    if ($Action -eq 'allUsers' -and -not $k.AllUsers) { return "$($Item.TypeLabel) kan niet aan Alle gebruikers toegewezen worden." }
    if ($Action -eq 'filter' -and -not $k.Filters) { return "Intune ondersteunt geen assignment filters voor $($Item.TypeLabel)." }
    return ''
}

function Limit-Filter {
    # Het gekozen filter, of geen filter als het onderdeel dat niet ondersteunt
    param($Item, $Filter)
    if (-not $Filter.Id) { return $Filter }
    $why = Get-BlockReason $Item 'filter'
    if (-not $why) { return $Filter }
    Write-Log "$why Toewijzing op '$($Item.Name)' krijgt geen filter." "warning"
    return [pscustomobject]@{ Id = ''; Type = 'none' }
}

#endregion

#region --- Intune / Graph domein ---


function Get-AppIntentLabel {
    param([string]$Value)
    $m = $script:AppIntents | Where-Object { $_.Value -eq $Value } | Select-Object -First 1
    if ($m) { return $m.Label }
    return $Value
}


function Get-AllApps {
    $apps = Get-AllGraphPagesWithAssignments -BaseUri "$script:GraphBeta/deviceAppManagement/mobileApps" -Select "id,displayName"
    return @($apps | ForEach-Object {
        $type  = ($_.'@odata.type' -replace '#microsoft\.graph\.', '')
        $label = if ($script:AppTypeLabels.ContainsKey($type)) { $script:AppTypeLabels[$type] } else { $type }
        [pscustomobject]@{
            Key = $_.id; Id = $_.id; Name = $_.displayName; Kind = 'mobileApps'; TypeLabel = $label; ODataType = $type
            Assignments = @($_.assignments); AssignmentsLoaded = $_.ContainsKey('assignments')
        }
    })
}


function Get-ItemAssignments {
    param($Ctx, $Item)
    return @(Get-AllGraphPages -Uri "$(Get-ItemUri $Item)/assignments")
}

function New-Entry {
    # Een include/exclude-regel. Target is $null voor nieuw toegevoegde groepen
    # (wordt bij opslaan opgebouwd); bestaande regels bewaren het originele
    # target en eventuele app-settings. FilterId/FilterType = assignment filter
    # (FilterType: include / exclude / none). Schedule/RunRemediation gelden
    # alleen voor Remediations.
    param([string]$Id, [string]$Name, [string]$Intent, [bool]$IsGroup = $true, $Target = $null, $Settings = $null,
          [string]$FilterId = '', [string]$FilterType = 'none', $Schedule = $null, [bool]$RunRemediation = $true)
    if (-not $FilterId) { $FilterType = 'none' }
    return [pscustomobject]@{
        Id = $Id; Name = $Name; IsGroup = $IsGroup; Intent = $Intent; Target = $Target; Settings = $Settings
        FilterId = $FilterId; FilterType = $FilterType; Schedule = $Schedule; RunRemediation = $RunRemediation
    }
}

function New-SpecialEntry {
    param([ValidateSet('allUsers', 'allDevices')][string]$Kind, [string]$Intent)
    if ($Kind -eq 'allUsers') {
        return New-Entry -Id 'allUsers' -Name $script:NameAllUsers -Intent $Intent -IsGroup $false `
            -Target @{ '@odata.type' = '#microsoft.graph.allLicensedUsersAssignmentTarget' }
    }
    return New-Entry -Id 'allDevices' -Name $script:NameAllDevices -Intent $Intent -IsGroup $false `
        -Target @{ '@odata.type' = '#microsoft.graph.allDevicesAssignmentTarget' }
}

function New-EntryFromAssignment {
    param($A, [string]$Id, [string]$Name, [bool]$IsGroup = $true)
    $t = $A.target
    $fid = [string]$t.deviceAndAppManagementAssignmentFilterId
    $fty = [string]$t.deviceAndAppManagementAssignmentFilterType
    if (-not $fty) { $fty = 'none' }
    return New-Entry -Id $Id -Name $Name -IsGroup $IsGroup -Intent $A.intent -Target $t -Settings $A.settings `
        -FilterId $fid -FilterType $fty -Schedule $A.runSchedule `
        -RunRemediation $(if ($null -eq $A.runRemediationScript) { $true } else { [bool]$A.runRemediationScript })
}

function Split-Assignments {
    param($Assignments)
    $include = New-Object System.Collections.ArrayList
    $exclude = New-Object System.Collections.ArrayList
    $other   = New-Object System.Collections.ArrayList

    foreach ($a in @($Assignments)) {
        if (-not $a) { continue }
        $t = $a.target
        switch ($t.'@odata.type') {
            '#microsoft.graph.groupAssignmentTarget' {
                [void]$include.Add((New-EntryFromAssignment -A $a -Id $t.groupId))
            }
            '#microsoft.graph.exclusionGroupAssignmentTarget' {
                [void]$exclude.Add((New-EntryFromAssignment -A $a -Id $t.groupId))
            }
            '#microsoft.graph.allLicensedUsersAssignmentTarget' {
                [void]$include.Add((New-EntryFromAssignment -A $a -Id 'allUsers' -Name $script:NameAllUsers -IsGroup $false))
            }
            '#microsoft.graph.allDevicesAssignmentTarget' {
                [void]$include.Add((New-EntryFromAssignment -A $a -Id 'allDevices' -Name $script:NameAllDevices -IsGroup $false))
            }
            default { [void]$other.Add($a) }
        }
    }
    return [pscustomobject]@{ Include = $include; Exclude = $exclude; Other = $other }
}

function Resolve-GroupNames {
    param([string[]]$Ids)
    $unique  = @($Ids | Where-Object { $_ } | Select-Object -Unique)
    $toFetch = @($unique | Where-Object { -not $script:GroupNameCache.ContainsKey($_) })

    for ($i = 0; $i -lt $toFetch.Count; $i += 900) {
        $end   = [Math]::Min($i + 899, $toFetch.Count - 1)
        $chunk = @($toFetch[$i..$end])
        $body  = @{ ids = $chunk; types = @('group') }
        try {
            $r = Invoke-Graph -Uri "$script:GraphRoot/directoryObjects/getByIds" -Method POST -Body $body
            foreach ($obj in $r.value) { $script:GroupNameCache[$obj.id] = $obj.displayName }
        } catch { }
        foreach ($id in $chunk) {
            if (-not $script:GroupNameCache.ContainsKey($id)) { $script:GroupNameCache[$id] = "(onbekende groep)" }
        }
    }
}

function Set-EntryNames {
    param($DataList)
    $ids = foreach ($d in $DataList) {
        foreach ($e in (@($d.Include) + @($d.Exclude))) { if ($e.IsGroup) { $e.Id } }
    }
    Resolve-GroupNames -Ids @($ids)
    foreach ($d in $DataList) {
        foreach ($e in (@($d.Include) + @($d.Exclude))) {
            if ($e.IsGroup) { $e.Name = $script:GroupNameCache[$e.Id] }
        }
    }
}

function Search-Groups {
    param([string]$Query)
    $q = [uri]::EscapeDataString("startswith(displayName,'$($Query -replace "'", "''")')")
    $uri = "$script:GraphRoot/groups?`$filter=$q&`$select=id,displayName,groupTypes,membershipRule&`$top=50"
    return @(Get-AllGraphPages -Uri $uri | Sort-Object { [string]$_.displayName })
}


function New-EntryPayload {
    param($Entry, [bool]$Exclude, [bool]$IsApp, $Item = $null)
    $target = @{}
    if ($Entry.Target) {
        foreach ($k in @($Entry.Target.Keys)) { $target[$k] = $Entry.Target[$k] }
    }
    else {
        $type = if ($Exclude) { '#microsoft.graph.exclusionGroupAssignmentTarget' } else { '#microsoft.graph.groupAssignmentTarget' }
        $target = @{ '@odata.type' = $type; groupId = $Entry.Id }
    }
    # Exclusion-targets ondersteunen geen filter; includes krijgen het gekozen filter (of none)
    if ($Exclude -or -not $Entry.FilterId -or $Entry.FilterType -eq 'none') {
        $target['deviceAndAppManagementAssignmentFilterId']   = $null
        $target['deviceAndAppManagementAssignmentFilterType'] = 'none'
        # Onderdelen zonder filterondersteuning: de velden helemaal niet meesturen
        if ($Item -and $Item.Kind -ne 'mobileApps' -and -not $script:Kinds[$Item.Kind].Filters) {
            $target.Remove('deviceAndAppManagementAssignmentFilterId')
            $target.Remove('deviceAndAppManagementAssignmentFilterType')
        }
    }
    else {
        $target['deviceAndAppManagementAssignmentFilterId']   = $Entry.FilterId
        $target['deviceAndAppManagementAssignmentFilterType'] = $Entry.FilterType
    }
    $p = @{ target = $target }
    if ($IsApp) {
        $p.intent = if ($Entry.Intent) { $Entry.Intent } else { 'required' }
        if ($Entry.Settings) { $p.settings = $Entry.Settings }
    }
    elseif ($Item -and $Item.Kind -eq 'deviceHealthScripts') {
        if ($Exclude) { $p.runRemediationScript = $false; $p.runSchedule = $null }
        else {
            $p.runRemediationScript = [bool]$Entry.RunRemediation
            $p.runSchedule = if ($Entry.Schedule) { $Entry.Schedule } else { New-DefaultSchedule }
        }
    }
    return $p
}

function New-DefaultSchedule {
    return @{ '@odata.type' = '#microsoft.graph.deviceHealthScriptDailySchedule'; interval = 1; useUtc = $false; time = '09:00:00' }
}

function Format-Schedule {
    param($S)
    if (-not $S) { return 'Daily, 09:00 (standaard)' }
    $t = ([string]$S.time) -replace '^(\d\d:\d\d).*$', '$1'
    $utc = if ($S.useUtc) { ' UTC' } else { '' }
    switch -Wildcard ([string]$S.'@odata.type') {
        '*HourlySchedule'  { return "Elke $($S.interval) uur" }
        '*RunOnceSchedule' { return "Once, $($S.date) $t$utc" }
        default            { return "Elke $($S.interval) dag(en), $t$utc" }
    }
}

function Get-TargetKey {
    param($Target)
    return "$(([string]$Target.'@odata.type') -replace '^#', '')|$($Target.groupId)"
}

function Save-AssignmentDiff {
    # Autopilot-profielen hebben geen assign-actie voor groepen: alleen het
    # verschil met de huidige situatie wordt verwijderd / toegevoegd.
    param($Item, $Payload)
    $uri  = "$(Get-ItemUri $Item)/assignments"
    $have = @{}
    foreach ($a in @(Get-AllGraphPages -Uri $uri)) { if ($a) { $have[(Get-TargetKey $a.target)] = $a.id } }
    $want = @{}
    foreach ($p in $Payload) { $want[(Get-TargetKey $p.target)] = $p.target }
    # Eerst toevoegen, dan pas verwijderen: mislukt het toevoegen, dan blijft de
    # oude situatie staan. Alleen een groep die van richting wisselt moet eerst weg.
    $gone = @($have.Keys | Where-Object { -not $want.ContainsKey($_) })
    $wantGroups = @($want.Values | ForEach-Object { [string]$_.groupId })
    $flip = @($gone | Where-Object { $wantGroups -contains ($_ -split '\|')[1] })
    foreach ($k in $flip) { Invoke-Graph -Uri "$uri/$($have[$k])" -Method DELETE | Out-Null }
    foreach ($k in @($want.Keys)) {
        if ($have.ContainsKey($k)) { continue }
        Invoke-Graph -Uri $uri -Method POST -Body @{
            '@odata.type' = '#microsoft.graph.windowsAutopilotDeploymentProfileAssignment'; target = $want[$k]
        } | Out-Null
    }
    foreach ($k in $gone) { if ($flip -notcontains $k) { Invoke-Graph -Uri "$uri/$($have[$k])" -Method DELETE | Out-Null } }
}

function Save-ItemAssignments {
    param($Ctx, $Data)
    $item = $Data.Item
    if ($item.Locked) { throw (Get-BlockReason $item 'remove') }
    $payload = New-Object System.Collections.ArrayList
    foreach ($o in $Data.Other) {
        $p = @{ target = $o.target }
        if ($Ctx.IsApp) {
            $p.intent = $o.intent
            if ($o.settings) { $p.settings = $o.settings }
        }
        if ($item.Kind -eq 'deviceHealthScripts') { $p.runRemediationScript = [bool]$o.runRemediationScript; $p.runSchedule = $o.runSchedule }
        [void]$payload.Add($p)
    }
    foreach ($e in $Data.Include) { [void]$payload.Add((New-EntryPayload -Entry $e -Exclude $false -IsApp $Ctx.IsApp -Item $item)) }
    foreach ($e in $Data.Exclude) { [void]$payload.Add((New-EntryPayload -Entry $e -Exclude $true  -IsApp $Ctx.IsApp -Item $item)) }
    $arr = $payload.ToArray()

    if ($Ctx.IsApp) {
        Invoke-Graph -Uri "$(Get-ItemUri $item)/assign" -Method POST -Body @{ mobileAppAssignments = $arr } | Out-Null
        return
    }
    $k = $script:Kinds[$item.Kind]
    if ($k.Mode -eq 'items') { Save-AssignmentDiff -Item $item -Payload $arr }
    else { Invoke-Graph -Uri "$(Get-ItemUri $item)/assign" -Method POST -Body @{ $k.AssignProp = $arr } | Out-Null }
}

function Backup-App {
    # JSON-backup van de app-gegevens en toewijzingen (de geuploade inhoud
    # zelf, zoals een .intunewin, kan Intune niet teruggeven).
    param($Item, [string]$Folder)
    if (-not (Test-Path $Folder)) { New-Item -ItemType Directory -Path $Folder -Force | Out-Null }
    $base = "$script:GraphBeta/deviceAppManagement/mobileApps/$($Item.Id)"
    $obj = Invoke-Graph -Uri $base
    $obj['assignments'] = @((Invoke-Graph -Uri "$base/assignments").value)
    $safe = $Item.Name -replace '[\\/:*?"<>|]', '_'
    $file = Join-Path $Folder "$($safe)_$($Item.Id).json"
    ConvertTo-Json -InputObject $obj -Depth 50 | Set-Content -Path $file -Encoding UTF8
    return $file
}

function Remove-App {
    param($Item)
    Invoke-Graph -Uri "$script:GraphBeta/deviceAppManagement/mobileApps/$($Item.Id)" -Method DELETE | Out-Null
}

function Get-AssignmentFilters {
    $all = Get-AllGraphPages -Uri "$script:GraphBeta/deviceManagement/assignmentFilters"
    $map = @{}
    foreach ($f in $all) { $map[[string]$f.id] = $f }
    $script:Filters = $map
    $script:FiltersLoaded = $true
    return $map
}

function Get-FilterPlatformLabel {
    param([string]$Value)
    $m = $script:FilterPlatforms | Where-Object { $_.Value -eq $Value } | Select-Object -First 1
    if ($m) { return $m.Label }
    return $Value
}

function Get-FilterName {
    param([string]$Id)
    if (-not $Id) { return '' }
    if ($script:Filters.ContainsKey($Id)) { return [string]$script:Filters[$Id].displayName }
    return '(onbekend filter)'
}

function Format-FilterShort {
    # Korte notatie voor lijsten: "[filter+ Naam]" of "[filter- Naam]"
    param($Entry)
    if (-not $Entry.FilterId -or $Entry.FilterType -eq 'none') { return '' }
    $sign = if ($Entry.FilterType -eq 'exclude') { '-' } else { '+' }
    return "[filter$sign $(Get-FilterName $Entry.FilterId)]"
}

function ConvertTo-Hash {
    # Losse kopie als (geneste) hashtable; werkt voor Graph-antwoorden en voor
    # ConvertFrom-Json-objecten, zodat beide hetzelfde behandeld kunnen worden.
    param($O)
    if ($null -eq $O) { return $null }
    if ($O -is [System.Collections.IDictionary]) {
        $h = [ordered]@{}
        foreach ($k in @($O.Keys)) { $h[[string]$k] = ConvertTo-Hash $O[$k] }
        return $h
    }
    if ($O -is [System.Management.Automation.PSCustomObject]) {
        $h = [ordered]@{}
        foreach ($p in $O.PSObject.Properties) { $h[$p.Name] = ConvertTo-Hash $p.Value }
        return $h
    }
    if ($O -is [System.Collections.IList]) {
        $l = New-Object System.Collections.ArrayList
        foreach ($x in $O) { [void]$l.Add((ConvertTo-Hash $x)) }
        return , $l.ToArray()
    }
    return $O
}

function Get-ItemFull {
    # Volledig object incl. onderdelen die Graph apart aanbiedt (instellingen,
    # acties, apps) en toewijzingen. Genoeg om het later opnieuw aan te maken.
    param($Item)
    $uri = Get-ItemUri $Item
    $exp = switch ($Item.Kind) {
        'deviceCompliancePolicies'         { '?$expand=scheduledActionsForRule($expand=scheduledActionConfigurations)' }
        'iosManagedAppProtections'         { '?$expand=apps' }
        'androidManagedAppProtections'     { '?$expand=apps' }
        'windowsManagedAppProtections'     { '?$expand=apps' }
        'targetedManagedAppConfigurations' { '?$expand=apps' }
        default { '' }
    }
    $obj = Invoke-Graph -Uri "$uri$exp"
    if ($Item.Kind -in 'configurationPolicies', 'compliancePolicies', 'intents') {
        $obj['settings'] = @(Get-AllGraphPages -Uri "$uri/settings")
    }
    elseif ($Item.Kind -eq 'groupPolicyConfigurations') {
        $vals = @(Get-AllGraphPages -Uri "$uri/definitionValues?`$expand=definition")
        foreach ($v in $vals) {
            $v['presentationValues'] = @(Get-AllGraphPages -Uri "$uri/definitionValues/$($v.id)/presentationValues?`$expand=presentation")
        }
        $obj['definitionValues'] = $vals
    }
    $obj['assignments'] = @(Get-AllGraphPages -Uri "$uri/assignments")
    $obj['toolKind'] = $Item.Kind
    try { $obj['toolTenantId'] = (Get-MgContext).TenantId } catch { }
    return $obj
}

function Backup-Policy {
    # Schrijft de volledige policy (incl. instellingen en toewijzingen) als JSON
    # weg. Terugzetten kan met '+ Nieuw > Import from JSON'.
    param($Item, [string]$Folder)
    if (-not (Test-Path -LiteralPath $Folder)) { New-Item -ItemType Directory -Path $Folder -Force | Out-Null }
    $obj  = Get-ItemFull $Item
    $safe = $Item.Name -replace '[\\/:*?"<>|]', '_'
    if ($safe.Length -gt 80) { $safe = $safe.Substring(0, 80) }
    $file = Join-Path $Folder "$($safe)_$($Item.Id).json"
    ConvertTo-Json -InputObject $obj -Depth 50 | Set-Content -LiteralPath $file -Encoding UTF8
    return $file
}

function Remove-Policy {
    param($Item)
    $uri = Get-ItemUri $Item
    if ($script:Kinds[$Item.Kind].Mode -eq 'items') {
        # Een toegewezen Autopilot-profiel laat zich niet verwijderen
        foreach ($a in @(Get-AllGraphPages -Uri "$uri/assignments")) { if ($a) { Invoke-Graph -Uri "$uri/assignments/$($a.id)" -Method DELETE | Out-Null } }
    }
    Invoke-Graph -Uri $uri -Method DELETE | Out-Null
}

# Velden die Graph teruggeeft maar niet accepteert bij aanmaken
$script:CreateSkipProps = @(
    'id', 'createdDateTime', 'lastModifiedDateTime', 'version', 'assignments', 'isAssigned', 'supportsScopeTags', 'priority',
    'deviceEnrollmentConfigurationType', 'isGlobalScript', 'highestAvailableVersion', 'deviceHealthScriptType', 'deployedAppCount',
    'deviceReporting', 'newUpdates', 'inventorySyncStatus', 'deployableContentDisplayName', 'endOfSupportDate', 'releaseDateDisplayName',
    'settingCount', 'creationSource', 'policyConfigurationIngestionType', 'toolKind', 'toolTenantId', 'definitionValues', 'apps',
    'qualityUpdatesPauseStartDate', 'featureUpdatesPauseStartDate', 'qualityUpdatesPauseExpiryDateTime', 'featureUpdatesPauseExpiryDateTime',
    'qualityUpdatesRollbackStartDateTime', 'featureUpdatesRollbackStartDateTime', 'assignedDevices', 'intendedDeploymentProfile'
)

function Remove-ODataNoise {
    # Verwijdert @odata-annotaties, behalve @odata.type
    param($O)
    if ($O -is [System.Collections.IDictionary]) {
        foreach ($k in @($O.Keys)) {
            if ($k -ne '@odata.type' -and $k -like '*@odata.*') { $O.Remove($k); continue }
            Remove-ODataNoise $O[$k]
        }
    }
    elseif ($O -is [System.Array]) { foreach ($x in $O) { Remove-ODataNoise $x } }
}

function New-ItemFromObject {
    # Maakt een nieuw item aan op basis van een (geexporteerd) object, zonder
    # toewijzingen. Geeft het aangemaakte Graph-object terug.
    param([string]$Kind, $Source, [string]$Name)
    $k = $script:Kinds[$Kind]
    if (-not $k) { throw "Onbekend onderdeel '$Kind'." }
    if ($Kind -eq 'intents') { throw "Security baselines (intents) kunnen niet via Graph opnieuw aangemaakt worden vanuit JSON." }
    $src = ConvertTo-Hash $Source
    Remove-ODataNoise $src
    $body = [ordered]@{}
    foreach ($p in @($src.Keys)) { if ($script:CreateSkipProps -notcontains $p) { $body[$p] = $src[$p] } }
    $body[$k.NameProp] = $Name
    # Scope tags hebben per tenant eigen id's
    $sameTenant = $false
    try { $sameTenant = ([string]$src['toolTenantId'] -eq (Get-MgContext).TenantId) } catch { }
    if ($body.Contains('roleScopeTagIds') -and -not $sameTenant) { $body['roleScopeTagIds'] = @('0') }

    switch ($Kind) {
        { $_ -in 'configurationPolicies', 'compliancePolicies' } {
            $body['settings'] = @(foreach ($s in @($src['settings'])) {
                if ($s) { @{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationSetting'; settingInstance = $s['settingInstance'] } }
            })
            $tpl = if ($src['templateReference']) { [string]$src['templateReference']['templateId'] } else { '' }
            $body.Remove('templateReference')
            if ($tpl) { $body['templateReference'] = @{ templateId = $tpl } }
            if ($body.Contains('scheduledActionsForRule')) { $body['scheduledActionsForRule'] = @(ConvertTo-ScheduledActions $src['scheduledActionsForRule']) }
        }
        'deviceCompliancePolicies' { $body['scheduledActionsForRule'] = @(ConvertTo-ScheduledActions $src['scheduledActionsForRule']) }
        'deviceConfigurations' {
            foreach ($o in @($body['omaSettings'])) {
                if (-not $o -or -not $o['isEncrypted']) { continue }
                # Versleutelde OMA-waarden zijn alleen vanuit de bronpolicy zelf leesbaar
                if (-not $sameTenant -or -not $src['id']) { throw "OMA-URI '$($o['displayName'])' is versleuteld en alleen te kopieren vanuit de oorspronkelijke tenant." }
                $r = Invoke-Graph -Uri "$script:GraphBeta/deviceManagement/deviceConfigurations/$($src['id'])/getOmaSettingPlainTextValue(secretReferenceValueId='$($o['secretReferenceValueId'])')"
                $o['value'] = $r.value
                $o.Remove('isEncrypted'); $o.Remove('secretReferenceValueId')
            }
        }
        'windowsAutopilotDeploymentProfiles' { foreach ($p in $script:DeprecatedProps) { $body.Remove($p) } }
    }

    $uri = "$script:GraphBeta/$($k.Base)/$Kind"
    $new = Invoke-Graph -Uri $uri -Method POST -Body $body

    # Onderdelen die pas na het aanmaken gevuld kunnen worden
    $warn = 0
    if ($Kind -eq 'groupPolicyConfigurations') {
        foreach ($v in @($src['definitionValues'])) {
            if (-not $v) { continue }
            $def = "$script:GraphBeta/deviceManagement/groupPolicyDefinitions('$($v['definition']['id'])')"
            $pv = @(foreach ($x in @($v['presentationValues'])) {
                if (-not $x) { continue }
                $n = [ordered]@{ '@odata.type' = $x['@odata.type']; 'presentation@odata.bind' = "$def/presentations('$($x['presentation']['id'])')" }
                foreach ($f in 'value', 'values') { if ($x.Contains($f)) { $n[$f] = $x[$f] } }
                $n
            })
            try {
                Invoke-Graph -Uri "$uri/$($new.id)/definitionValues" -Method POST -Body @{
                    enabled = [bool]$v['enabled']; 'definition@odata.bind' = $def; presentationValues = $pv
                } | Out-Null
            }
            catch { $warn++; Write-Log "Instelling '$($v['definition']['displayName'])' niet overgenomen: $($_.Exception.Message)" "warning" }
        }
    }
    elseif (@($src['apps']).Count -gt 0 -and $src['apps']) {
        $apps = @(foreach ($a in @($src['apps'])) { @{ mobileAppIdentifier = $a['mobileAppIdentifier'] } })
        $b = @{ apps = $apps }
        if ($src['appGroupType']) { $b.appGroupType = $src['appGroupType'] }
        try { Invoke-Graph -Uri "$uri/$($new.id)/targetApps" -Method POST -Body $b | Out-Null }
        catch { $warn++; Write-Log "Apps van '$Name' niet overgenomen: $($_.Exception.Message)" "warning" }
    }
    if ($warn -gt 0) { $new['toolWarnings'] = $warn }
    return $new
}

function ConvertTo-ScheduledActions {
    # Een compliance policy moet altijd minimaal de actie 'block' hebben
    param($Rules)
    $out = @(foreach ($r in @($Rules)) {
        if (-not $r) { continue }
        @{
            ruleName = if ($r['ruleName']) { $r['ruleName'] } else { 'PasswordRequired' }
            scheduledActionConfigurations = @(foreach ($c in @($r['scheduledActionConfigurations'])) {
                if (-not $c) { continue }
                @{ actionType = $c['actionType']; gracePeriodHours = [int]$c['gracePeriodHours']
                   notificationTemplateId = [string]$c['notificationTemplateId']; notificationMessageCCList = @($c['notificationMessageCCList'] | Where-Object { $_ }) }
            })
        }
    })
    if ($out.Count -eq 0) { $out = @(New-BlockRule 0) }
    return $out
}

function New-BlockRule {
    param([int]$Days)
    return @{ ruleName = 'PasswordRequired'; scheduledActionConfigurations = @(
        @{ actionType = 'block'; gracePeriodHours = ($Days * 24); notificationTemplateId = ''; notificationMessageCCList = @() }) }
}

#endregion

#region --- Policy-inhoud (instellingen bekijken / vergelijken / samenvoegen) ---

# Metadata-eigenschappen van klassieke profielen die geen instelling zijn
$script:DcSkipProps = @(
    'id', 'createdDateTime', 'lastModifiedDateTime', 'displayName', 'description', 'version',
    'roleScopeTagIds', 'supportsScopeTags', 'assignments',
    'deviceManagementApplicabilityRuleOsEdition', 'deviceManagementApplicabilityRuleOsVersion',
    'deviceManagementApplicabilityRuleDeviceMode', 'toolKind', 'toolTenantId', 'priority', 'definitionValues'
)

function Add-ContentRow {
    # Key is de vergelijkingssleutel (gelijk tussen policies = dezelfde instelling)
    param($Rows, [string]$Key, [string]$Setting, [string]$Path, [string]$Value, [bool]$Configured = $true)
    [void]$Rows.Add([pscustomobject]@{ Key = $Key; Setting = $Setting; Path = $Path; Value = $Value; Configured = $Configured })
}

function Get-SettingDefName {
    param($Defs, [string]$Id)
    $d = $Defs[$Id]
    if ($d -and $d.displayName) { return [string]$d.displayName }
    if ($d -and $d.name) { return [string]$d.name }
    return $Id
}

function Get-ChoiceLabel {
    param($Def, $Value)
    if ($null -eq $Value) { return '' }
    if ($Def) {
        foreach ($o in @($Def.options)) {
            if ($o -and $o.itemId -eq $Value) {
                if ($o.displayName) { return [string]$o.displayName }
                if ($o.name) { return [string]$o.name }
            }
        }
    }
    return [string]$Value
}

function Format-SimpleSettingValue {
    param($V)
    if (-not $V) { return '' }
    if ([string]$V.'@odata.type' -like '*SecretSettingValue') { return '(geheim)' }
    return [string]$V.value
}

function Add-SettingInstanceRows {
    # Zet een (geneste) Settings Catalog settingInstance om naar platte regels.
    # Groepen leveren zelf geen regel op, alleen hun kinderen.
    param($Inst, $Defs, [string]$ParentPath, [string]$ParentKey, $Rows)
    if (-not $Inst) { return }
    $defId = [string]$Inst.settingDefinitionId
    $def   = $Defs[$defId]
    $name  = Get-SettingDefName $Defs $defId
    $key   = if ($ParentKey) { "$ParentKey/$defId" } else { $defId }
    $here  = if ($ParentPath) { "$ParentPath > $name" } else { $name }
    $type  = ([string]$Inst.'@odata.type') -replace '#microsoft\.graph\.deviceManagementConfiguration', ''

    switch ($type) {
        'ChoiceSettingInstance' {
            $v = $Inst.choiceSettingValue
            Add-ContentRow $Rows $key $name $ParentPath (Get-ChoiceLabel $def $v.value)
            foreach ($ch in @($v.children)) { Add-SettingInstanceRows $ch $Defs $here $key $Rows }
        }
        'ChoiceSettingCollectionInstance' {
            $vals = @($Inst.choiceSettingCollectionValue | Where-Object { $_ })
            Add-ContentRow $Rows $key $name $ParentPath (@($vals | ForEach-Object { Get-ChoiceLabel $def $_.value }) -join '; ')
            foreach ($v in $vals) {
                foreach ($ch in @($v.children)) { Add-SettingInstanceRows $ch $Defs $here $key $Rows }
            }
        }
        'SimpleSettingInstance' {
            Add-ContentRow $Rows $key $name $ParentPath (Format-SimpleSettingValue $Inst.simpleSettingValue)
        }
        'SimpleSettingCollectionInstance' {
            $vals = @($Inst.simpleSettingCollectionValue | Where-Object { $_ } | ForEach-Object { Format-SimpleSettingValue $_ })
            Add-ContentRow $Rows $key $name $ParentPath ($vals -join '; ')
        }
        'GroupSettingInstance' {
            foreach ($ch in @($Inst.groupSettingValue.children)) { Add-SettingInstanceRows $ch $Defs $here $key $Rows }
        }
        'GroupSettingCollectionInstance' {
            $items = @($Inst.groupSettingCollectionValue | Where-Object { $_ })
            for ($i = 0; $i -lt $items.Count; $i++) {
                $p = $here; $k = $key
                if ($items.Count -gt 1) { $p = "$here [$($i + 1)]"; $k = "$key[$i]" }
                foreach ($ch in @($items[$i].children)) { Add-SettingInstanceRows $ch $Defs $p $k $Rows }
            }
        }
        default {
            Add-ContentRow $Rows $key $name $ParentPath (ConvertTo-Json -InputObject $Inst -Compress -Depth 20)
        }
    }
}

function ConvertTo-FriendlyName {
    param([string]$Name)
    $s = $Name -creplace '(?<=[a-z0-9])(?=[A-Z])', ' '
    if ($s.Length -gt 0) { $s = $s.Substring(0, 1).ToUpper() + $s.Substring(1) }
    return $s
}

function Test-ValueConfigured {
    # Klassieke profielen geven ALLE eigenschappen terug; null / '' /
    # notConfigured / false / lege lijst betekent in de praktijk "niet ingesteld".
    param($Value)
    if ($null -eq $Value) { return $false }
    if ($Value -is [bool]) { return $Value }
    if ($Value -is [string]) { return ($Value -ne '' -and $Value -ne 'notConfigured') }
    if ($Value -is [System.Collections.ICollection]) { return ($Value.Count -gt 0) }
    return $true
}

function Format-PlainValue {
    param($Value)
    if ($null -eq $Value) { return '' }
    if ($Value -is [bool]) { return $Value.ToString().ToLower() }
    if ($Value -is [System.Collections.IDictionary]) { return (ConvertTo-Json -InputObject $Value -Compress -Depth 10) }
    if ($Value -is [System.Array]) { return (@($Value | ForEach-Object { Format-PlainValue $_ }) -join '; ') }
    return [string]$Value
}

function Add-OmaSettingRows {
    param($OmaSettings, $Rows, [string]$PolicyId)
    foreach ($o in @($OmaSettings)) {
        if (-not $o) { continue }
        $val = $o.value
        if ($o.isEncrypted -and $o.secretReferenceValueId) {
            try {
                $r = Invoke-Graph -Uri "$script:GraphBeta/deviceManagement/deviceConfigurations/$PolicyId/getOmaSettingPlainTextValue(secretReferenceValueId='$($o.secretReferenceValueId)')"
                $val = $r.value
            }
            catch { $val = '(versleuteld - niet leesbaar)' }
        }
        if ([string]$o.'@odata.type' -like '*StringXml' -and $val) {
            try { $val = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String([string]$val)) } catch { }
        }
        $label = if ($o.displayName) { [string]$o.displayName } else { [string]$o.omaUri }
        Add-ContentRow $Rows "oma:$($o.omaUri)" $label "OMA-URI: $($o.omaUri)" (Format-PlainValue $val) $true
    }
}

function Add-DeviceConfigRows {
    param($Obj, [string]$KeyPrefix, [string]$PathPrefix, $Rows, [int]$Depth, [string]$PolicyId)
    foreach ($k in @($Obj.Keys | Sort-Object)) {
        if ($k -like '*@odata*') { continue }
        if ($Depth -eq 0 -and $script:DcSkipProps -contains $k) { continue }
        $v    = $Obj[$k]
        $name = ConvertTo-FriendlyName $k
        if ($Depth -eq 0 -and $k -eq 'omaSettings') {
            Add-OmaSettingRows -OmaSettings $v -Rows $Rows -PolicyId $PolicyId
            continue
        }
        if ($v -is [System.Collections.IDictionary] -and $Depth -lt 3) {
            $sub = if ($PathPrefix) { "$PathPrefix > $name" } else { $name }
            Add-DeviceConfigRows -Obj $v -KeyPrefix "$KeyPrefix$k." -PathPrefix $sub -Rows $Rows -Depth ($Depth + 1) -PolicyId $PolicyId
            continue
        }
        Add-ContentRow $Rows "dc:$KeyPrefix$k" $name $PathPrefix (Format-PlainValue $v) (Test-ValueConfigured $v)
    }
}

function Add-SpecialContentRows {
    # Leesbare regels voor inhoud die Graph gecodeerd of genest teruggeeft
    param($Obj, $Item, $Rows)
    foreach ($k in 'scriptContent', 'detectionScriptContent', 'remediationScriptContent', 'payloadJson', 'encodedSettingXml') {
        if ($Obj[$k]) { try { $Obj[$k] = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String([string]$Obj[$k])) } catch { } }
    }
    foreach ($v in @($Obj['definitionValues'])) {
        if (-not $v) { continue }
        $d = $v.definition
        $vals = @($v.presentationValues | Where-Object { $_ } | ForEach-Object { "$($_.presentation.label): $(Format-PlainValue $(if ($null -ne $_.value) { $_.value } else { $_.values }))" })
        $txt = $(if ($v.enabled) { 'Enabled' } else { 'Disabled' }) + $(if ($vals.Count) { ' | ' + ($vals -join '; ') } else { '' })
        Add-ContentRow $Rows "adm:$($d.id)" ([string]$d.displayName) "$($d.classType) $($d.categoryPath)" $txt $true
    }
    if ($Item.Kind -eq 'intents') {
        foreach ($x in @($Obj['settings'])) {
            if (-not $x) { continue }
            $n = ([string]$x.definitionId) -replace '^deviceConfiguration--', ''
            Add-ContentRow $Rows "int:$n" $n '' (([string]$x.valueJson).Trim('"')) ([string]$x.valueJson -notin '', 'null', '"notConfigured"', 'false')
        }
        $Obj.Remove('settings')
    }
}

function Get-PolicyContent {
    # Haalt alle instellingen van 1 policy op als platte regels. Voor Settings
    # Catalog worden ook de ruwe settingInstances bewaard (nodig voor samenvoegen).
    param($Item)
    $rows = New-Object System.Collections.ArrayList
    $c = [pscustomobject]@{
        Item = $Item; Info = ''; Rows = $rows; IsSettingsCatalog = ($Item.Kind -eq 'configurationPolicies')
        Raw = @(); TopNames = @{}; Platforms = ''; Technologies = ''; TemplateId = ''; RoleScopeTagIds = @('0')
    }

    if ($c.IsSettingsCatalog -or $Item.Kind -eq 'compliancePolicies') {
        $base = Get-ItemUri $Item
        $meta = Invoke-Graph -Uri $base
        $settings = Get-AllGraphPages -Uri "$base/settings?`$expand=settingDefinitions"
        $raw = New-Object System.Collections.ArrayList
        foreach ($s in $settings) {
            $inst = $s.settingInstance
            if (-not $inst) { continue }
            [void]$raw.Add($inst)
            $defs = @{}
            foreach ($d in @($s.settingDefinitions)) { if ($d) { $defs[$d.id] = $d } }
            $c.TopNames[[string]$inst.settingDefinitionId] = Get-SettingDefName $defs $inst.settingDefinitionId
            Add-SettingInstanceRows $inst $defs '' '' $rows
        }
        $c.Raw          = $raw.ToArray()
        $c.Platforms    = [string]$meta.platforms
        $c.Technologies = [string]$meta.technologies
        $tpl = $meta.templateReference
        if ($tpl -and $tpl.templateId) { $c.TemplateId = [string]$tpl.templateId }
        if ($meta.roleScopeTagIds) { $c.RoleScopeTagIds = @($meta.roleScopeTagIds) }
        $tplTxt = if ($tpl -and $tpl.templateDisplayName) { " | Template: $($tpl.templateDisplayName)" } else { '' }
        $c.Info = "Settings Catalog | Platform: $($c.Platforms) | Technologie: $($c.Technologies)$tplTxt | $($raw.Count) instelling(en)"
    }
    else {
        $obj = Get-ItemFull $Item
        Add-SpecialContentRows -Obj $obj -Item $Item -Rows $rows
        $odType = ([string]$obj.'@odata.type') -replace '#microsoft\.graph\.', ''
        Add-DeviceConfigRows -Obj $obj -KeyPrefix '' -PathPrefix '' -Rows $rows -Depth 0 -PolicyId $Item.Id
        $conf = @($rows | Where-Object { $_.Configured }).Count
        $c.Info = "$($Item.TypeLabel) ($odType) | $conf geconfigureerd van $($rows.Count) eigenschappen"
    }
    return $c
}

function Get-UniqueNames {
    param([string[]]$Names)
    $seen = @{}
    $out = foreach ($n in $Names) {
        $b = $n; $i = 2
        while ($seen.ContainsKey($n)) { $n = "$b ($i)"; $i++ }
        $seen[$n] = 1
        $n
    }
    return @($out)
}

function Build-PolicyCompareTable {
    # 1 regel per instelling-sleutel, 1 waardekolom (P1..Pn) per policy.
    # State: same / conflict / unique (niet in alle policies) / single.
    param($Contents)
    $n = $Contents.Count
    $t = New-Table (@('Key', 'Instelling', 'Pad') + @(1..$n | ForEach-Object { "P$_" }) + @('Status', 'State', 'Configured'))
    $map = [ordered]@{}
    for ($i = 0; $i -lt $n; $i++) {
        foreach ($r in $Contents[$i].Rows) {
            $e = $map[$r.Key]
            if (-not $e) {
                $e = @{ Setting = $r.Setting; Path = $r.Path; Values = @{}; Configured = $false }
                $map[$r.Key] = $e
            }
            if ($e.Values.ContainsKey($i)) { $e.Values[$i] = "$($e.Values[$i]); $($r.Value)" }
            else { $e.Values[$i] = $r.Value }
            if ($r.Configured) { $e.Configured = $true }
        }
    }
    $names = @($Contents | ForEach-Object { $_.Item.Name })
    foreach ($k in $map.Keys) {
        $e = $map[$k]
        $present  = @($e.Values.Keys)
        $distinct = @($e.Values.Values | Select-Object -Unique)
        if ($n -eq 1)                   { $state = 'single';   $status = '' }
        elseif ($distinct.Count -gt 1)  { $state = 'conflict'; $status = 'Conflict' }
        elseif ($present.Count -lt $n) {
            $state  = 'unique'
            $status = if ($present.Count -eq 1) { "Alleen in: $($names[$present[0]])" } else { "In $($present.Count) van $n" }
        }
        else                            { $state = 'same';     $status = 'Gelijk' }
        $vals = New-Object System.Collections.ArrayList
        [void]$vals.AddRange(@($k, $e.Setting, $e.Path))
        for ($i = 0; $i -lt $n; $i++) { [void]$vals.Add([string]$e.Values[$i]) }
        [void]$vals.AddRange(@($status, $state, $(if ($e.Configured) { '1' } else { '0' })))
        [void]$t.Rows.Add([object[]]$vals.ToArray())
    }
    return ,$t
}

function Get-MergePlan {
    # Unie van alle top-level settingInstances. Identiek = 1x opnemen; zelfde
    # instelling met andere waarde = conflict, de policy met voorrang wint.
    param($Contents, [int]$PrioIndex = 0)
    $order = @($Contents[$PrioIndex]) + @(for ($i = 0; $i -lt $Contents.Count; $i++) { if ($i -ne $PrioIndex) { $Contents[$i] } })
    $byId      = @{}
    $settings  = New-Object System.Collections.ArrayList
    $conflicts = New-Object System.Collections.ArrayList
    $dup = 0
    foreach ($c in $order) {
        foreach ($inst in $c.Raw) {
            $id   = [string]$inst.settingDefinitionId
            $json = ConvertTo-Json -InputObject $inst -Depth 50 -Compress
            if ($byId.ContainsKey($id)) {
                if ($byId[$id].Json -ceq $json) { $dup++ }
                else { [void]$conflicts.Add("$($c.TopNames[$id]):  '$($byId[$id].Owner)' wint van '$($c.Item.Name)'") }
                continue
            }
            $byId[$id] = @{ Json = $json; Owner = $c.Item.Name }
            [void]$settings.Add($inst)
        }
    }
    return [pscustomobject]@{ Settings = $settings; Conflicts = $conflicts; Duplicates = $dup }
}

#endregion

#region --- XAML ---

$script:StylesXaml = @'
<Style TargetType="Button">
  <Setter Property="Foreground" Value="White"/>
  <Setter Property="Background" Value="#2289D0"/>
  <Setter Property="BorderThickness" Value="0"/>
  <Setter Property="Padding" Value="12,6"/>
  <Setter Property="Margin" Value="0,0,8,6"/>
  <Setter Property="Cursor" Value="Hand"/>
  <Setter Property="Template">
    <Setter.Value>
      <ControlTemplate TargetType="Button">
        <Border x:Name="bd" Background="{TemplateBinding Background}" CornerRadius="4" Padding="{TemplateBinding Padding}">
          <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="bd" Property="Opacity" Value="0.85"/></Trigger>
          <Trigger Property="IsPressed" Value="True"><Setter TargetName="bd" Property="Opacity" Value="0.7"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="bd" Property="Opacity" Value="0.4"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate>
    </Setter.Value>
  </Setter>
</Style>
<Style x:Key="BtnBlue"  TargetType="Button" BasedOn="{StaticResource {x:Type Button}}"/>
<Style x:Key="BtnGreen" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}"><Setter Property="Background" Value="#53D4A6"/><Setter Property="Foreground" Value="#01153D"/></Style>
<Style x:Key="BtnRed"   TargetType="Button" BasedOn="{StaticResource {x:Type Button}}"><Setter Property="Background" Value="#D64545"/></Style>
<Style x:Key="BtnGray"  TargetType="Button" BasedOn="{StaticResource {x:Type Button}}"><Setter Property="Background" Value="#7A7A7A"/></Style>
<Style x:Key="BtnPurple" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}"><Setter Property="Background" Value="#1A6FAB"/></Style>
<Style x:Key="BtnDark"  TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
  <Setter Property="Background" Value="#53D4A6"/><Setter Property="Foreground" Value="#01153D"/><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Padding" Value="16,8"/><Setter Property="Margin" Value="0"/>
</Style>
<Style x:Key="BtnLog"   TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
  <Setter Property="Background" Value="#464646"/><Setter Property="Foreground" Value="#B4B4B4"/>
  <Setter Property="Padding" Value="10,2"/><Setter Property="Margin" Value="0,2,4,2"/>
</Style>
<Style TargetType="DataGrid">
  <Setter Property="AutoGenerateColumns" Value="False"/>
  <Setter Property="IsReadOnly" Value="True"/>
  <Setter Property="CanUserAddRows" Value="False"/>
  <Setter Property="CanUserDeleteRows" Value="False"/>
  <Setter Property="CanUserResizeRows" Value="False"/>
  <Setter Property="HeadersVisibility" Value="Column"/>
  <Setter Property="GridLinesVisibility" Value="Horizontal"/>
  <Setter Property="HorizontalGridLinesBrush" Value="#E6E6E6"/>
  <Setter Property="AlternatingRowBackground" Value="#EAF4FB"/>
  <Setter Property="Background" Value="White"/>
  <Setter Property="BorderBrush" Value="#DDDDDD"/>
  <Setter Property="BorderThickness" Value="1"/>
  <Setter Property="SelectionUnit" Value="FullRow"/>
  <Setter Property="MinRowHeight" Value="26"/>
</Style>
<Style TargetType="DataGridColumnHeader">
  <Setter Property="FontWeight" Value="SemiBold"/>
  <Setter Property="Padding" Value="6,5"/>
  <Setter Property="Background" Value="#F0F0F0"/>
  <Setter Property="BorderBrush" Value="#DDDDDD"/>
  <Setter Property="BorderThickness" Value="0,0,1,1"/>
</Style>
<Style x:Key="CellText" TargetType="TextBlock">
  <Setter Property="Margin" Value="6,0"/>
  <Setter Property="VerticalAlignment" Value="Center"/>
  <Setter Property="TextTrimming" Value="CharacterEllipsis"/>
  <Setter Property="ToolTip" Value="{Binding Text, RelativeSource={RelativeSource Self}}"/>
</Style>
<Style x:Key="CellStatus" TargetType="TextBlock" BasedOn="{StaticResource CellText}">
  <Setter Property="Foreground" Value="#D64545"/>
  <Setter Property="FontWeight" Value="SemiBold"/>
</Style>
<Style TargetType="ComboBox">
  <Setter Property="Height" Value="28"/>
  <Setter Property="VerticalContentAlignment" Value="Center"/>
</Style>
'@

function Get-TabXaml {
    param([string]$P, [bool]$IsApp)
    $what     = $script:TabDefs[$P].Singular
    $loadText = $script:TabDefs[$P].Plural
    $loadText = $loadText.Substring(0, 1).ToUpper() + $loadText.Substring(1) + ' laden'
    $schedCol = if ($P -eq 'S') { '<DataGridTextColumn Header="Schedule" Binding="{Binding Schema}" Width="150" ElementStyle="{StaticResource CellText}"/>' } else { '' }

    $intentCol = ''
    $intentBar = ''
    $bulkIntent = ''
    $viewBtn = '<Button x:Name="' + $P + '_BtnView" Content="Inhoud bekijken" Style="{StaticResource BtnPurple}" ToolTip="Toon alle instellingen van deze policy (ook via dubbelklik in de lijst)"/>' +
               '<Button x:Name="' + $P + '_BtnDelete" Content="Verwijderen" Style="{StaticResource BtnRed}" ToolTip="Verwijdert dit item uit Intune (na bevestiging, met JSON-backup)"/>' +
               '<Button x:Name="' + $P + '_BtnEditItem" Content="Bewerken" Style="{StaticResource BtnBlue}" ToolTip="Naam, beschrijving en (waar mogelijk) de instellingen wijzigen"/>' +
               '<Button x:Name="' + $P + '_BtnDuplicate" Content="Duplicate" Style="{StaticResource BtnBlue}" ToolTip="Maakt een kopie, eventueel met dezelfde toewijzingen"/>' +
               '<Button x:Name="' + $P + '_BtnExport" Content="Export JSON" Style="{StaticResource BtnBlue}" ToolTip="Exporteert dit item als JSON; importeren kan via + Nieuw, ook in een andere tenant"/>'
    if ($P -eq 'S') {
        $viewBtn += '<Button x:Name="' + $P + '_BtnSchedule" Content="Schedule..." Style="{StaticResource BtnPurple}" ToolTip="Schema van de geselecteerde Include-regel wijzigen (alleen Remediations)"/>'
    }
    $bulkView = @"
<WrapPanel Margin="0,0,0,12">
  <Button x:Name="${P}_BtnBulkView" Content="Inhoud vergelijken / samenvoegen" Style="{StaticResource BtnPurple}" ToolTip="Zet de instellingen van alle geselecteerde items naast elkaar (samenvoegen kan alleen bij Settings Catalog)"/>
  <Button x:Name="${P}_BtnBulkExport" Content="Selectie exporteren (JSON)" Style="{StaticResource BtnBlue}"/>
  <Button x:Name="${P}_BtnBulkDelete" Content="Geselecteerde items verwijderen" Style="{StaticResource BtnRed}" ToolTip="Verwijdert alle geselecteerde policies uit Intune (na bevestiging, met JSON-backup)"/>
</WrapPanel>
"@
    $bulkHint = 'Kies een groep om als include of exclude toe te voegen aan alle geselecteerde items. Een groep die al in de andere richting staat wordt automatisch verplaatst.'
    $addAppBtn = '<Button x:Name="' + $P + '_BtnNew" Content="+ Nieuw  &#9662;" Style="{StaticResource BtnGreen}" ToolTip="Nieuw item aanmaken of importeren uit JSON"/>'
    $filterRow = @"
    <WrapPanel>
      <TextBlock Text="Filter:" FontWeight="SemiBold" Width="50" VerticalAlignment="Center" Margin="0,0,6,6"/>
      <ComboBox x:Name="${P}_CmbFilter" Width="200" Margin="0,0,6,6"
                ToolTip="Assignment filter voor nieuwe includes. Het filterplatform moet passen bij het platform van de $what."/>
      <ComboBox x:Name="${P}_CmbFilterMode" Width="80" Margin="0,0,6,6"
                ToolTip="Include = alleen apparaten die aan het filter voldoen; Exclude = apparaten die voldoen overslaan"/>
      <Button x:Name="${P}_BtnChangeFilter" Content="Wijzig selectie" Style="{StaticResource BtnBlue}" Padding="10,5"
              ToolTip="Zet dit filter op de geselecteerde Include-regel (Exclude-groepen kunnen geen filter hebben)"/>
    </WrapPanel>
"@
    $intentRow = ''
    $optsHint = 'Gekozen filter wordt meegegeven bij nieuwe includes. Exclude-groepen kunnen geen filter hebben.'
    $bulkFilter = @"
<WrapPanel Margin="0,0,0,4">
  <TextBlock Text="Filter:" FontWeight="SemiBold" VerticalAlignment="Center" Margin="0,0,8,6"/>
  <ComboBox x:Name="${P}_CmbBulkFilter" Width="250" Margin="0,0,8,6"/>
  <ComboBox x:Name="${P}_CmbBulkFilterMode" Width="90" Margin="0,0,8,6"/>
  <Button x:Name="${P}_BtnBulkSetFilter" Content="Op alle includes van selectie zetten" Style="{StaticResource BtnBlue}"
          ToolTip="Zet dit filter (of geen filter) op alle bestaande include-toewijzingen van de geselecteerde items"/>
</WrapPanel>
"@
    if ($IsApp) {
        $viewBtn  = '<Button x:Name="' + $P + '_BtnAppEdit" Content="App bewerken" Style="{StaticResource BtnPurple}" ToolTip="Naam, beschrijving, uitgever, links en notities wijzigen (ook via dubbelklik in de lijst)"/>' +
                    '<Button x:Name="' + $P + '_BtnDelete" Content="App verwijderen" Style="{StaticResource BtnRed}" ToolTip="Verwijdert de app uit Intune (na bevestiging, met JSON-backup van gegevens en toewijzingen)"/>'
        $bulkView = @"
<WrapPanel Margin="0,0,0,12">
  <Button x:Name="${P}_BtnBulkDelete" Content="Geselecteerde apps verwijderen" Style="{StaticResource BtnRed}" ToolTip="Verwijdert alle geselecteerde apps uit Intune (na bevestiging, met JSON-backup)"/>
</WrapPanel>
"@
        $addAppBtn = '<Button x:Name="' + $P + '_BtnAddApp" Content="+ App toevoegen" Style="{StaticResource BtnGreen}" ToolTip="Nieuwe app toevoegen voor Windows, iOS/iPadOS, Android of macOS"/>' +
                     '<Button x:Name="' + $P + '_BtnBulkImport" Content="Map scannen (.intunewin)" Style="{StaticResource BtnGreen}" ToolTip="Een map scannen op .intunewin-bestanden en die in bulk als Win32-apps importeren"/>'
        $intentCol = '<DataGridTextColumn Header="Intent" Binding="{Binding Intent}" Width="150" ElementStyle="{StaticResource CellText}"/>'
        $intentRow = @"
    <WrapPanel>
      <TextBlock Text="Intent:" FontWeight="SemiBold" Width="50" VerticalAlignment="Center" Margin="0,0,6,6"/>
      <ComboBox x:Name="${P}_CmbIntent" Width="286" Margin="0,0,6,6"
                ToolTip="Install intent bij toevoegen (include en exclude). 'Available' werkt alleen voor gebruikersgroepen of Alle gebruikers."/>
      <Button x:Name="${P}_BtnChangeIntent" Content="Wijzig selectie" Style="{StaticResource BtnBlue}" Padding="10,5"
              ToolTip="Zet deze intent op de geselecteerde Include- of Exclude-regel"/>
    </WrapPanel>
"@
        $optsHint = "Intent en filter worden gebruikt bij toevoegen. 'Available' alleen voor gebruikers; Exclude-groepen kunnen geen filter hebben."
        $bulkIntent = @"
<WrapPanel Margin="0,0,0,4">
  <TextBlock Text="Install intent:" FontWeight="SemiBold" VerticalAlignment="Center" Margin="0,0,8,6"/>
  <ComboBox x:Name="${P}_CmbBulkIntent" Width="210" Margin="0,0,8,6"/>
</WrapPanel>
"@
        $bulkHint = 'Kies de install intent en daarna een groep om als include of exclude toe te voegen aan alle geselecteerde apps. Een groep die al in de andere richting staat wordt automatisch verplaatst.'
    }

    return @"
<Grid>
  <Grid.ColumnDefinitions>
    <ColumnDefinition Width="3*" MinWidth="450"/>
    <ColumnDefinition Width="5"/>
    <ColumnDefinition Width="2*" MinWidth="420"/>
  </Grid.ColumnDefinitions>

  <DockPanel Grid.Column="0">
    <Border DockPanel.Dock="Top" Background="White" Padding="8,8,8,2" BorderBrush="#E0E0E0" BorderThickness="0,0,0,1">
      <DockPanel LastChildFill="False">
        <Button x:Name="${P}_BtnLoad" Content="$loadText" Style="{StaticResource BtnBlue}"/>
        $addAppBtn
        <TextBlock Text="Zoeken:" VerticalAlignment="Center" Margin="6,0,6,6"/>
        <TextBox x:Name="${P}_TxtFilter" Width="170" Height="28" VerticalContentAlignment="Center" Margin="0,0,10,6" ToolTip="Zoekt in type, naam en in include/exclude groepen"/>
        <ComboBox x:Name="${P}_CmbShow" Width="130" Margin="0,0,10,6" ToolTip="Filter op toewijzing"/>
        <TextBlock x:Name="${P}_LblCount" VerticalAlignment="Center" Foreground="Gray" Margin="0,0,0,6"/>
        <Button x:Name="${P}_BtnSaveAll" DockPanel.Dock="Right" Content="Alle wijzigingen opslaan" Style="{StaticResource BtnGreen}" Margin="0,0,0,6"/>
      </DockPanel>
    </Border>
    <DataGrid x:Name="${P}_Grid" SelectionMode="Extended" BorderThickness="0">
      <DataGrid.Columns>
        <DataGridTextColumn Header="Type"    Binding="{Binding Type}"    Width="160" ElementStyle="{StaticResource CellText}"/>
        <DataGridTextColumn Header="Naam"    Binding="{Binding Naam}"    Width="2*"  ElementStyle="{StaticResource CellText}"/>
        <DataGridTextColumn Header="Include" Binding="{Binding Include}" Width="2*"  ElementStyle="{StaticResource CellText}"/>
        <DataGridTextColumn Header="Exclude" Binding="{Binding Exclude}" Width="*"   ElementStyle="{StaticResource CellText}"/>
        <DataGridTextColumn Header="Status"  Binding="{Binding Status}"  Width="120" ElementStyle="{StaticResource CellStatus}"/>
      </DataGrid.Columns>
    </DataGrid>
  </DockPanel>

  <GridSplitter Grid.Column="1" HorizontalAlignment="Stretch" Background="#D0D0D0" ResizeDirection="Columns"/>

  <Border x:Name="${P}_Editor" Grid.Column="2" Background="White" Padding="12" IsEnabled="False">
    <Grid>
      <Grid.RowDefinitions>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="*"/>
      </Grid.RowDefinitions>
      <TextBlock x:Name="${P}_LblSelected" Text="Selecteer een $what" FontSize="15" FontWeight="SemiBold" TextWrapping="Wrap"/>
      <TextBlock x:Name="${P}_LblDirty" Grid.Row="1" Foreground="#D64545" FontWeight="SemiBold" Margin="0,2,0,2"/>

      <Grid x:Name="${P}_SinglePanel" Grid.Row="2">
        <Grid.RowDefinitions>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="3*"/>
          <RowDefinition Height="2*"/>
          <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <Border Grid.Row="0" Background="#EAF4FB" BorderBrush="#C9E1F2" BorderThickness="1" CornerRadius="4" Padding="10,8,10,4" Margin="0,4,0,6">
          <StackPanel>
            $intentRow
            $filterRow
            <TextBlock Foreground="#5B6573" FontSize="11" TextWrapping="Wrap" Margin="0,0,0,4" Text="$optsHint"/>
          </StackPanel>
        </Border>
        <GroupBox Grid.Row="1" Margin="0,2,0,6" Padding="6" BorderBrush="#CCCCCC">
          <GroupBox.Header><TextBlock Text="Include - deze groep(en) krijgen deze toewijzing" FontWeight="SemiBold" Foreground="#1F8A65"/></GroupBox.Header>
          <DockPanel>
            <WrapPanel DockPanel.Dock="Bottom" Margin="0,8,0,0">
              <Button x:Name="${P}_BtnAddInclude"    Content="+ Groep"           Style="{StaticResource BtnGreen}"/>
              <Button x:Name="${P}_BtnAddAllUsers"   Content="+ Alle gebruikers" Style="{StaticResource BtnGreen}"/>
              <Button x:Name="${P}_BtnAddAllDevices" Content="+ Alle apparaten"  Style="{StaticResource BtnGreen}"/>
              <Button x:Name="${P}_BtnRemoveInclude" Content="Verwijderen"       Style="{StaticResource BtnGray}"/>
            </WrapPanel>
            <DataGrid x:Name="${P}_IncGrid" SelectionMode="Single" CanUserSortColumns="False">
              <DataGrid.Columns>
                <DataGridTextColumn Header="Groep" Binding="{Binding Groep}" Width="*" ElementStyle="{StaticResource CellText}"/>
                $intentCol
                <DataGridTextColumn Header="Filter" Binding="{Binding Filter}" Width="*" ElementStyle="{StaticResource CellText}"/>
                $schedCol
              </DataGrid.Columns>
            </DataGrid>
          </DockPanel>
        </GroupBox>
        <GroupBox Grid.Row="2" Margin="0,0,0,6" Padding="6" BorderBrush="#CCCCCC">
          <GroupBox.Header><TextBlock Text="Exclude - deze groep(en) worden UITGESLOTEN" FontWeight="SemiBold" Foreground="#D64545"/></GroupBox.Header>
          <DockPanel>
            <WrapPanel DockPanel.Dock="Bottom" Margin="0,8,0,0">
              <Button x:Name="${P}_BtnAddExclude"    Content="+ Groep"     Style="{StaticResource BtnRed}"/>
              <Button x:Name="${P}_BtnRemoveExclude" Content="Verwijderen" Style="{StaticResource BtnGray}"/>
            </WrapPanel>
            <DataGrid x:Name="${P}_ExcGrid" SelectionMode="Single" CanUserSortColumns="False">
              <DataGrid.Columns>
                <DataGridTextColumn Header="Groep" Binding="{Binding Groep}" Width="*" ElementStyle="{StaticResource CellText}"/>
                $intentCol
              </DataGrid.Columns>
            </DataGrid>
          </DockPanel>
        </GroupBox>
        <WrapPanel Grid.Row="3" Margin="0,4,0,0">
          <Button x:Name="${P}_BtnSave"   Content="Wijzigingen opslaan" Style="{StaticResource BtnBlue}"/>
          <Button x:Name="${P}_BtnCancel" Content="Ongedaan maken"      Style="{StaticResource BtnGray}"/>
          $viewBtn
        </WrapPanel>
      </Grid>

      <StackPanel x:Name="${P}_BulkPanel" Grid.Row="2" Visibility="Collapsed" Margin="0,8,0,0">
        <TextBlock x:Name="${P}_LblBulkCount" Margin="0,0,0,12"/>
        $bulkIntent
        $bulkFilter
        <WrapPanel Margin="0,0,0,6">
          <Button x:Name="${P}_BtnBulkInclude" Content="+ Groep INCLUDEN voor selectie" Style="{StaticResource BtnGreen}"/>
          <Button x:Name="${P}_BtnBulkExclude" Content="+ Groep EXCLUDEN voor selectie" Style="{StaticResource BtnRed}"/>
        </WrapPanel>
        <WrapPanel Margin="0,0,0,6">
          <Button x:Name="${P}_BtnBulkAllUsers"   Content="+ Alle gebruikers INCLUDEN voor selectie" Style="{StaticResource BtnGreen}"/>
          <Button x:Name="${P}_BtnBulkAllDevices" Content="+ Alle apparaten INCLUDEN voor selectie"  Style="{StaticResource BtnGreen}"/>
        </WrapPanel>
        <WrapPanel Margin="0,0,0,12">
          <Button x:Name="${P}_BtnBulkSave"   Content="Wijzigingen opslaan voor selectie" Style="{StaticResource BtnBlue}"/>
          <Button x:Name="${P}_BtnBulkCancel" Content="Ongedaan maken voor selectie"      Style="{StaticResource BtnGray}"/>
        </WrapPanel>
        $bulkView
        <TextBlock TextWrapping="Wrap" Foreground="Gray" Text="$bulkHint"/>
      </StackPanel>
    </Grid>
  </Border>
</Grid>
"@
}

$script:MainXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Intune Manager - Easy Office Online" Width="1400" Height="920" MinWidth="1100" MinHeight="650"
        WindowStartupLocation="CenterScreen" Background="#F6F9FC" FontFamily="Segoe UI" FontSize="12">
  <Window.Resources>
{{STYLES}}
  </Window.Resources>
  <Grid>
    <Grid.RowDefinitions>
      <RowDefinition Height="60"/>
      <RowDefinition Height="*" MinHeight="320"/>
      <RowDefinition Height="5"/>
      <RowDefinition Height="140" MinHeight="60"/>
      <RowDefinition Height="28"/>
    </Grid.RowDefinitions>

    <Border Grid.Row="0" Background="#01153D">
      <DockPanel Margin="16,0,12,0">
        <Button x:Name="BtnConnect" DockPanel.Dock="Right" Content="Verbinden met Graph" Style="{StaticResource BtnDark}" VerticalAlignment="Center"/>
        <TextBlock x:Name="LblConn" DockPanel.Dock="Right" Text="Niet verbonden" Foreground="#FDC651" VerticalAlignment="Center" Margin="0,0,14,0"/>
        <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
          <Border Background="#53D4A6" CornerRadius="4" Width="8" Height="30" Margin="0,0,12,0"/>
          <StackPanel VerticalAlignment="Center">
            <TextBlock Text="Intune Manager" Foreground="White" FontSize="20" FontWeight="SemiBold"/>
            <TextBlock Text="Easy Office Online  |  assignments, apps, policies, Autopilot en enrollment in een overzicht" Foreground="#A9C4DD" FontSize="11"/>
          </StackPanel>
        </StackPanel>
      </DockPanel>
    </Border>

    <TabControl x:Name="MainTabs" Grid.Row="1" Margin="6,6,6,0" Padding="0">
{{TABS}}
    </TabControl>

    <GridSplitter Grid.Row="2" HorizontalAlignment="Stretch" VerticalAlignment="Stretch" Background="#3C3C3C" ResizeDirection="Rows"/>

    <DockPanel Grid.Row="3" Background="#1E1E1E">
      <Border DockPanel.Dock="Top" Background="#2D2D2D" Height="28">
        <DockPanel>
          <Button x:Name="BtnClearLog" DockPanel.Dock="Right" Content="Leegmaken" Style="{StaticResource BtnLog}"/>
          <TextBlock Text="  Uitvoer / Log" Foreground="#B4B4B4" FontWeight="SemiBold" VerticalAlignment="Center"/>
        </DockPanel>
      </Border>
      <RichTextBox x:Name="LogBox" IsReadOnly="True" Background="#141414" Foreground="#C8C8C8" BorderThickness="0"
                   FontFamily="Consolas" FontSize="12" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto">
        <FlowDocument PageWidth="5000">
          <Paragraph x:Name="LogPara" Margin="4,2"/>
        </FlowDocument>
      </RichTextBox>
    </DockPanel>

    <Border x:Name="StatusBar" Grid.Row="4" Background="#01153D">
      <TextBlock x:Name="LblStatus" Foreground="White" VerticalAlignment="Center" Margin="12,0" Text="Welkom - verbind eerst met Microsoft Graph"/>
    </Border>
  </Grid>
</Window>
'@

$script:GroupPickerXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Groep zoeken" Width="480" Height="500" WindowStartupLocation="CenterOwner"
        ResizeMode="NoResize" ShowInTaskbar="False" Background="White" FontFamily="Segoe UI" FontSize="12">
  <Window.Resources>
{{STYLES}}
  </Window.Resources>
  <Grid Margin="14">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>
    <TextBlock x:Name="GP_LblTitle" Text="Zoek op groepsnaam (begint met, min. 2 tekens):" TextWrapping="Wrap" Margin="0,0,0,6"/>
    <DockPanel Grid.Row="1" Margin="0,0,0,8">
      <Button x:Name="GP_BtnSearch" DockPanel.Dock="Right" Content="Zoeken" Margin="8,0,0,0"/>
      <TextBox x:Name="GP_Txt" Height="28" VerticalContentAlignment="Center"/>
    </DockPanel>
    <ListBox x:Name="GP_List" Grid.Row="2"/>
    <StackPanel Grid.Row="3" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,10,0,0">
      <Button x:Name="GP_BtnOk" Content="OK" MinWidth="90"/>
      <Button x:Name="GP_BtnCancel" Content="Annuleren" Style="{StaticResource BtnGray}" IsCancel="True" MinWidth="90" Margin="0,0,0,6"/>
    </StackPanel>
  </Grid>
</Window>
'@

$script:PolicyViewXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Policy inhoud" Width="1250" Height="800" MinWidth="800" MinHeight="450" WindowStartupLocation="CenterOwner"
        ShowInTaskbar="False" Background="White" FontFamily="Segoe UI" FontSize="12">
  <Window.Resources>
{{STYLES}}
<Style TargetType="DataGridCell">
  <Setter Property="BorderThickness" Value="0"/>
  <Style.Triggers>
    <DataTrigger Binding="{Binding State}" Value="conflict"><Setter Property="Background" Value="#FDE7E9"/></DataTrigger>
    <DataTrigger Binding="{Binding State}" Value="unique"><Setter Property="Background" Value="#FFF4CE"/></DataTrigger>
    <Trigger Property="IsSelected" Value="True"><Setter Property="Background" Value="#CCE4F7"/><Setter Property="Foreground" Value="Black"/></Trigger>
  </Style.Triggers>
</Style>
  </Window.Resources>
  <Grid Margin="12">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>
    <TextBlock x:Name="PV_LblTitle" FontSize="15" FontWeight="SemiBold" TextWrapping="Wrap"/>
    <TextBlock x:Name="PV_LblInfo" Grid.Row="1" Foreground="#555555" TextWrapping="Wrap" Margin="0,2,0,8"/>
    <WrapPanel Grid.Row="2" Margin="0,0,0,6">
      <TextBlock Text="Zoeken:" VerticalAlignment="Center" Margin="0,0,6,0"/>
      <TextBox x:Name="PV_TxtFilter" Width="260" Height="28" VerticalContentAlignment="Center" Margin="0,0,14,0" ToolTip="Zoekt in instelling, pad en waarden"/>
      <CheckBox x:Name="PV_ChkConfigured" Content="Alleen geconfigureerde waarden" IsChecked="True" VerticalAlignment="Center" Margin="0,0,14,0"
                ToolTip="Verbergt eigenschappen van klassieke profielen die leeg / notConfigured / false zijn"/>
      <CheckBox x:Name="PV_ChkDiff" Content="Alleen verschillen (conflict / niet overal)" VerticalAlignment="Center" Margin="0,0,14,0"/>
      <TextBlock x:Name="PV_LblCount" Foreground="Gray" VerticalAlignment="Center"/>
    </WrapPanel>
    <DataGrid x:Name="PV_Grid" Grid.Row="3" SelectionMode="Single" AlternatingRowBackground="White"/>
    <TextBox x:Name="PV_TxtDetail" Grid.Row="4" Height="120" Margin="0,8,0,0" IsReadOnly="True" TextWrapping="Wrap"
             VerticalScrollBarVisibility="Auto" FontFamily="Consolas" Background="#FAFAFA"/>
    <DockPanel Grid.Row="5" Margin="0,10,0,0" LastChildFill="False">
      <Button x:Name="PV_BtnExport" Content="Exporteren naar CSV" Style="{StaticResource BtnBlue}"/>
      <Button x:Name="PV_BtnMerge" Content="Samenvoegen tot nieuwe policy..." Style="{StaticResource BtnGreen}"
              ToolTip="Maakt een nieuwe Settings Catalog policy met alle instellingen van de geselecteerde policies"/>
      <Button x:Name="PV_BtnClose" DockPanel.Dock="Right" Content="Sluiten" Style="{StaticResource BtnGray}" IsCancel="True" Margin="0,0,0,6"/>
    </DockPanel>
  </Grid>
</Window>
'@

$script:PolicyMergeXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Policies samenvoegen" Width="620" Height="560" WindowStartupLocation="CenterOwner"
        ShowInTaskbar="False" Background="White" FontFamily="Segoe UI" FontSize="12">
  <Window.Resources>
{{STYLES}}
  </Window.Resources>
  <Grid Margin="14">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>
    <TextBlock Text="Naam nieuwe policy:" Margin="0,0,0,4"/>
    <TextBox x:Name="PM_TxtName" Grid.Row="1" Height="28" VerticalContentAlignment="Center"/>
    <TextBlock Grid.Row="2" Text="Beschrijving:" Margin="0,10,0,4"/>
    <TextBox x:Name="PM_TxtDesc" Grid.Row="3" Height="56" TextWrapping="Wrap" AcceptsReturn="True" VerticalScrollBarVisibility="Auto"/>
    <TextBlock x:Name="PM_LblPrio" Grid.Row="4" Text="Bij conflict voorrang geven aan:" Margin="0,10,0,4"/>
    <ComboBox x:Name="PM_CmbPrio" Grid.Row="5"/>
    <TextBox x:Name="PM_TxtSummary" Grid.Row="6" Margin="0,10,0,0" IsReadOnly="True" TextWrapping="Wrap"
             VerticalScrollBarVisibility="Auto" Background="#FAFAFA"/>
    <StackPanel Grid.Row="7" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,10,0,0">
      <Button x:Name="PM_BtnOk" Content="Policy aanmaken" Style="{StaticResource BtnGreen}" MinWidth="110"/>
      <Button x:Name="PM_BtnCancel" Content="Annuleren" Style="{StaticResource BtnGray}" IsCancel="True" MinWidth="90" Margin="0,0,0,6"/>
    </StackPanel>
  </Grid>
</Window>
'@

function ConvertFrom-Xaml {
    param([string]$Text)
    [xml]$x = $Text
    return [System.Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader $x))
}

#endregion

#region --- Groep kiezen dialoog ---

function Show-GroupPicker {
    param([string]$Title = '')
    $script:GP_Win    = ConvertFrom-Xaml ($script:GroupPickerXaml.Replace('{{STYLES}}', $script:StylesXaml))
    $script:GP_Win.Owner = if ($script:BI_Win -and $script:BI_Win.IsVisible) { $script:BI_Win } else { $script:Window }
    $script:GP_Txt    = $script:GP_Win.FindName('GP_Txt')
    $script:GP_List   = $script:GP_Win.FindName('GP_List')
    $script:GP_Map    = @{}
    $script:GP_Result = $null
    if ($Title) { $script:GP_Win.FindName('GP_LblTitle').Text = "$Title`nZoek op begin van de groepsnaam (min. 2 tekens)." }

    $script:GP_Search = {
        $q = $script:GP_Txt.Text.Trim()
        if ($q.Length -lt 2) {
            [System.Windows.MessageBox]::Show($script:GP_Win, "Voer minimaal 2 tekens in.", "Zoeken", "OK", "Information") | Out-Null
            return
        }
        $script:GP_List.Items.Clear(); $script:GP_Map.Clear()
        $script:GP_Win.Cursor = [System.Windows.Input.Cursors]::Wait
        try {
            $results = Search-Groups -Query $q
            foreach ($r in $results) {
                $label = $r.displayName
                if ($script:GP_Map.ContainsKey($label)) { $label = "$($r.displayName)  [$($r.id)]" }
                $script:GP_Map[$label] = $r
                [void]$script:GP_List.Items.Add($label)
            }
            if ($results.Count -eq 0) { [void]$script:GP_List.Items.Add("(geen resultaten)") }
            elseif ($results.Count -eq 1) { $script:GP_List.SelectedIndex = 0 }
        }
        catch {
            [System.Windows.MessageBox]::Show($script:GP_Win, "Zoeken mislukt:`n$($_.Exception.Message)", "Fout", "OK", "Error") | Out-Null
        }
        finally { $script:GP_Win.Cursor = $null }
    }
    $script:GP_Accept = {
        $sel = [string]$script:GP_List.SelectedItem
        if ($sel -and $script:GP_Map.ContainsKey($sel)) {
            $script:GP_Result = $script:GP_Map[$sel]
            $script:GP_Win.DialogResult = $true
        }
    }

    $script:GP_Win.FindName('GP_BtnSearch').Add_Click({ & $script:GP_Search })
    $script:GP_Win.FindName('GP_BtnOk').Add_Click({ & $script:GP_Accept })
    $script:GP_List.Add_MouseDoubleClick({ & $script:GP_Accept })
    $script:GP_Txt.Add_PreviewKeyDown({
        if ($_.Key -eq 'Return') { & $script:GP_Search; $_.Handled = $true }
    })
    $script:GP_Win.Add_ContentRendered({ [void]$script:GP_Txt.Focus() })

    [void]$script:GP_Win.ShowDialog()
    return $script:GP_Result
}

#endregion

#region --- Policy-inhoud venster ---

function Add-GridColumn {
    param($Grid, [string]$Header, [string]$Binding, [double]$Star = 1, [double]$Pixel = 0, $ElementStyle = $null)
    $col = New-Object System.Windows.Controls.DataGridTextColumn
    # TextBlock als header, zodat underscores in policynamen niet als access key gelden
    $hdr = New-Object System.Windows.Controls.TextBlock
    $hdr.Text = $Header; $hdr.ToolTip = $Header; $hdr.TextTrimming = 'CharacterEllipsis'
    $col.Header  = $hdr
    $col.Binding = New-Object System.Windows.Data.Binding($Binding)
    $col.Width = if ($Pixel -gt 0) { New-Object System.Windows.Controls.DataGridLength($Pixel) }
                 else { New-Object System.Windows.Controls.DataGridLength($Star, [System.Windows.Controls.DataGridLengthUnitType]::Star) }
    $col.MinWidth = 110
    if ($ElementStyle) { $col.ElementStyle = $ElementStyle }
    [void]$Grid.Columns.Add($col)
}

function Test-IsRowClick {
    # True als de (dubbel)klik op een DataGrid-regel viel en niet op header/scrollbar
    param($Source)
    $d = $Source
    while ($d) {
        if ($d -is [System.Windows.Controls.DataGridRow]) { return $true }
        if ($d -is [System.Windows.Media.Visual]) { $d = [System.Windows.Media.VisualTreeHelper]::GetParent($d) }
        elseif ($d -is [System.Windows.FrameworkContentElement]) { $d = $d.Parent }
        else { return $false }
    }
    return $false
}

function Show-PolicyContent {
    param($Ctx, [string[]]$Keys)
    $Keys = @($Keys | Where-Object { $_ })
    if ($Keys.Count -eq 0) { return }
    if ($Keys.Count -gt 15) {
        $r = Show-Msg "Je gaat $($Keys.Count) policies vergelijken, dat wordt een erg brede tabel. Doorgaan?" "Vergelijken" "YesNo" "Question"
        if ($r -ne 'Yes') { return }
    }
    $contents = New-Object System.Collections.ArrayList
    $failed = $null
    Enter-Busy "Policy-inhoud ophalen..."
    try {
        $i = 0
        foreach ($k in $Keys) {
            $i++
            $item = $Ctx.Data[$k].Item
            Set-Status "Inhoud ophalen ($i/$($Keys.Count)): $($item.Name)"
            [void]$contents.Add((Get-PolicyContent -Item $item))
        }
    }
    catch { $failed = $_.Exception.Message }
    finally { Exit-Busy }
    if ($failed) {
        Set-Status "Inhoud ophalen mislukt" "error"
        Show-Msg "Inhoud ophalen mislukt:`n$failed" "Fout" "OK" "Error" | Out-Null
        return
    }
    Set-Status "Inhoud van $($contents.Count) $(if ($contents.Count -eq 1) { 'policy' } else { 'policies' }) geladen" "success"

    $script:PV_Reload = $false
    $script:PV_DeleteSources = $false
    Show-PolicyViewWindow -Contents $contents.ToArray()
    if ($script:PV_DeleteSources) { Invoke-DeletePolicies $Ctx $Keys }
    if ($script:PV_Reload) { [void](Invoke-LoadItems $Ctx) }
}

function Show-PolicyViewWindow {
    param($Contents)
    $n = $Contents.Count
    $script:PV_Contents = $Contents
    $script:PV_Win = ConvertFrom-Xaml ($script:PolicyViewXaml.Replace('{{STYLES}}', $script:StylesXaml))
    $script:PV_Win.Owner = $script:Window
    foreach ($nm in 'PV_LblTitle', 'PV_LblInfo', 'PV_TxtFilter', 'PV_ChkConfigured', 'PV_ChkDiff', 'PV_LblCount',
                    'PV_Grid', 'PV_TxtDetail', 'PV_BtnExport', 'PV_BtnMerge', 'PV_BtnClose') {
        Set-Variable -Scope Script -Name $nm -Value $script:PV_Win.FindName($nm)
    }
    $script:PV_Names     = @(Get-UniqueNames @($Contents | ForEach-Object { $_.Item.Name }))
    $script:PV_ValueCols = @(1..$n | ForEach-Object { "P$_" })
    $script:PV_Table     = Build-PolicyCompareTable -Contents $Contents

    $cellStyle = $script:PV_Win.FindResource('CellText')
    $g = $script:PV_Grid
    Add-GridColumn $g 'Instelling' 'Instelling' 2 -ElementStyle $cellStyle
    Add-GridColumn $g 'Pad' 'Pad' 1.5 -ElementStyle $cellStyle
    if ($n -eq 1) { Add-GridColumn $g 'Waarde' 'P1' 3 -ElementStyle $cellStyle }
    else {
        for ($i = 0; $i -lt $n; $i++) { Add-GridColumn $g $script:PV_Names[$i] "P$($i + 1)" 1.5 -ElementStyle $cellStyle }
        Add-GridColumn $g 'Status' 'Status' -Pixel 150 -ElementStyle $cellStyle
    }
    $g.ItemsSource = $script:PV_Table.DefaultView

    $hasDc = @($Contents | Where-Object { -not $_.IsSettingsCatalog }).Count -gt 0
    if (-not $hasDc) { $script:PV_ChkConfigured.Visibility = 'Collapsed' }
    $script:PV_BtnMerge.Visibility = if ($n -gt 1 -and -not $hasDc) { 'Visible' } else { 'Collapsed' }

    if ($n -eq 1) {
        $script:PV_Win.Title       = "Policy inhoud - $($Contents[0].Item.Name)"
        $script:PV_LblTitle.Text   = $Contents[0].Item.Name
        $script:PV_LblInfo.Text    = $Contents[0].Info
        $script:PV_ChkDiff.Visibility = 'Collapsed'
        $script:PV_Summary = ''
    }
    else {
        $script:PV_Win.Title     = "Policies vergelijken ($n)"
        $script:PV_LblTitle.Text = "$n policies vergelijken"
        $lines = for ($i = 0; $i -lt $n; $i++) { "$($i + 1). $($script:PV_Names[$i])  -  $($Contents[$i].Info)" }
        $script:PV_LblInfo.Text = (@($lines) -join "`n") + "`nRood = conflict (verschillende waarden), geel = staat niet in alle policies."
        $states = @($script:PV_Table.Rows | ForEach-Object { $_['State'] })
        $script:PV_Summary = "Gelijk: $(@($states | Where-Object { $_ -eq 'same' }).Count) | " +
                             "Conflict: $(@($states | Where-Object { $_ -eq 'conflict' }).Count) | " +
                             "Niet overal: $(@($states | Where-Object { $_ -eq 'unique' }).Count)"
    }

    $script:PV_TxtFilter.Add_TextChanged({ Update-PolicyViewFilter })
    $script:PV_ChkConfigured.Add_Click({ Update-PolicyViewFilter })
    $script:PV_ChkDiff.Add_Click({ Update-PolicyViewFilter })
    $script:PV_Grid.Add_SelectionChanged({ Update-PolicyViewDetail })
    $script:PV_BtnExport.Add_Click({ Export-PolicyView })
    $script:PV_BtnMerge.Add_Click({ Invoke-MergePolicies })
    $script:PV_BtnClose.Add_Click({ $script:PV_Win.Close() })
    $script:PV_Win.Add_ContentRendered({ [void]$script:PV_TxtFilter.Focus() })

    Update-PolicyViewFilter
    [void]$script:PV_Win.ShowDialog()
}

function Update-PolicyViewFilter {
    $parts = @()
    if ($script:PV_ChkConfigured.IsChecked -eq $true -and $script:PV_ChkConfigured.Visibility -eq 'Visible') { $parts += "Configured = '1'" }
    if ($script:PV_ChkDiff.IsChecked -eq $true -and $script:PV_ChkDiff.Visibility -eq 'Visible') { $parts += "State IN ('conflict','unique')" }
    $f = $script:PV_TxtFilter.Text.Trim()
    if ($f) {
        $lit = ConvertTo-LikeLiteral $f
        $cols = @('Instelling', 'Pad') + $script:PV_ValueCols
        $parts += '(' + ((@($cols | ForEach-Object { "$_ LIKE '*$lit*'" })) -join ' OR ') + ')'
    }
    $view = $script:PV_Table.DefaultView
    $view.RowFilter = $parts -join ' AND '
    $txt = "$($view.Count) van $($script:PV_Table.Rows.Count) instellingen"
    if ($script:PV_Summary) { $txt += "   ($script:PV_Summary)" }
    $script:PV_LblCount.Text = $txt
}

function Update-PolicyViewDetail {
    $rv = $script:PV_Grid.SelectedItem
    if (-not $rv) { $script:PV_TxtDetail.Text = ''; return }
    $row = $rv.Row
    $lines = New-Object System.Collections.ArrayList
    [void]$lines.Add("Instelling : $($row['Instelling'])")
    if ([string]$row['Pad']) { [void]$lines.Add("Pad        : $($row['Pad'])") }
    [void]$lines.Add("Sleutel    : $($row['Key'])")
    if ([string]$row['Status']) { [void]$lines.Add("Status     : $($row['Status'])") }
    [void]$lines.Add('')
    for ($i = 0; $i -lt $script:PV_Names.Count; $i++) {
        $v = [string]$row["P$($i + 1)"]
        if ($script:PV_Names.Count -gt 1) { [void]$lines.Add("[$($script:PV_Names[$i])]") } else { [void]$lines.Add("Waarde:") }
        [void]$lines.Add($(if ($v) { $v } else { '(niet aanwezig)' }))
        [void]$lines.Add('')
    }
    $script:PV_TxtDetail.Text = (@($lines) -join "`r`n").TrimEnd()
}

function Export-PolicyView {
    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Filter = "CSV-bestand (*.csv)|*.csv"
    $base = if ($script:PV_Contents.Count -eq 1) { $script:PV_Contents[0].Item.Name } else { "Policy-vergelijking" }
    $dlg.FileName = ($base -replace '[\\/:*?"<>|]', '_') + ".csv"
    if (-not $dlg.ShowDialog($script:PV_Win)) { return }
    $multi = $script:PV_Names.Count -gt 1
    $out = foreach ($rv in $script:PV_Table.DefaultView) {
        $o = [ordered]@{ Instelling = $rv.Row['Instelling']; Pad = $rv.Row['Pad'] }
        for ($i = 0; $i -lt $script:PV_Names.Count; $i++) {
            $col = if ($multi) { $script:PV_Names[$i] } else { 'Waarde' }
            $o[$col] = $rv.Row["P$($i + 1)"]
        }
        if ($multi) { $o['Status'] = $rv.Row['Status'] }
        [pscustomobject]$o
    }
    try {
        @($out) | Export-Csv -Path $dlg.FileName -Delimiter ';' -NoTypeInformation -Encoding UTF8
        Write-Log "Policy-inhoud geexporteerd naar $($dlg.FileName)" "success"
        Show-Msg "Geexporteerd naar:`n$($dlg.FileName)" "Export" -Owner $script:PV_Win | Out-Null
    }
    catch {
        Show-Msg "Exporteren mislukt:`n$($_.Exception.Message)" "Fout" "OK" "Error" -Owner $script:PV_Win | Out-Null
    }
}

function Update-MergeSummary {
    $prio = [Math]::Max(0, $script:PM_CmbPrio.SelectedIndex)
    $plan = Get-MergePlan -Contents $script:PV_Contents -PrioIndex $prio
    $txt = "$($plan.Settings.Count) instelling(en) in de nieuwe policy`r`n" +
           "$($plan.Duplicates) dubbele instelling(en) (identiek, 1x opgenomen)`r`n" +
           "$($plan.Conflicts.Count) conflict(en)"
    if ($plan.Conflicts.Count -gt 0) {
        $txt += "`r`n`r`nConflicten - de hele instelling (incl. onderliggende waarden) wordt overgenomen uit de policy met voorrang:`r`n- " +
                (@($plan.Conflicts) -join "`r`n- ")
    }
    $txt += "`r`n`r`nDe nieuwe policy krijgt GEEN toewijzingen. De originele policies blijven ongewijzigd."
    $script:PM_TxtSummary.Text = $txt
}

function Show-MergeDialog {
    $names = @($script:PV_Contents | ForEach-Object { $_.Item.Name })
    $script:PM_Win = ConvertFrom-Xaml ($script:PolicyMergeXaml.Replace('{{STYLES}}', $script:StylesXaml))
    $script:PM_Win.Owner = $script:PV_Win
    foreach ($nm in 'PM_TxtName', 'PM_TxtDesc', 'PM_CmbPrio', 'PM_LblPrio', 'PM_TxtSummary') {
        Set-Variable -Scope Script -Name $nm -Value $script:PM_Win.FindName($nm)
    }
    $script:PM_Result = $null
    $script:PM_TxtName.Text = "Samengevoegd - " + ($names -join ' + ')
    $script:PM_TxtDesc.Text = "Samengevoegd uit: " + ($names -join ', ')
    foreach ($nm in $names) { [void]$script:PM_CmbPrio.Items.Add($nm) }
    $script:PM_CmbPrio.SelectedIndex = 0
    Update-MergeSummary
    if (@((Get-MergePlan -Contents $script:PV_Contents).Conflicts).Count -eq 0) {
        $script:PM_CmbPrio.IsEnabled = $false
        $script:PM_LblPrio.Text = "Bij conflict voorrang geven aan: (niet nodig, geen conflicten)"
    }
    $script:PM_CmbPrio.Add_SelectionChanged({ Update-MergeSummary })
    $script:PM_Win.FindName('PM_BtnOk').Add_Click({
        $nm = $script:PM_TxtName.Text.Trim()
        if (-not $nm) {
            [System.Windows.MessageBox]::Show($script:PM_Win, "Vul een naam in.", "Samenvoegen", "OK", "Warning") | Out-Null
            return
        }
        $script:PM_Result = [pscustomobject]@{
            Name = $nm; Description = $script:PM_TxtDesc.Text.Trim(); Prio = [Math]::Max(0, $script:PM_CmbPrio.SelectedIndex)
        }
        $script:PM_Win.DialogResult = $true
    })
    [void]$script:PM_Win.ShowDialog()
    return $script:PM_Result
}

function Invoke-MergePolicies {
    $contents = $script:PV_Contents
    $first = $contents[0]
    $bad = @($contents | Where-Object {
        $_.Platforms -ne $first.Platforms -or $_.Technologies -ne $first.Technologies -or $_.TemplateId -ne $first.TemplateId
    })
    if ($bad.Count -gt 0) {
        $lines = foreach ($c in $contents) {
            $tpl = if ($c.TemplateId) { $c.TemplateId } else { 'geen' }
            "- $($c.Item.Name): $($c.Platforms) / $($c.Technologies) / template: $tpl"
        }
        Show-Msg ("Samenvoegen kan alleen als alle policies hetzelfde platform, dezelfde technologie en hetzelfde template hebben:`n`n" +
                  (@($lines) -join "`n")) "Samenvoegen niet mogelijk" "OK" "Warning" -Owner $script:PV_Win | Out-Null
        return
    }

    $opts = Show-MergeDialog
    if (-not $opts) { return }
    $plan = Get-MergePlan -Contents $contents -PrioIndex $opts.Prio
    $settings = @(foreach ($inst in $plan.Settings) {
        @{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationSetting'; settingInstance = $inst }
    })
    $body = @{
        name            = $opts.Name
        description     = $opts.Description
        platforms       = $first.Platforms
        technologies    = $first.Technologies
        roleScopeTagIds = @($first.RoleScopeTagIds)
        settings        = $settings
    }
    if ($first.TemplateId) { $body.templateReference = @{ templateId = $first.TemplateId } }

    $script:PV_Win.Cursor = [System.Windows.Input.Cursors]::Wait
    try {
        $r = Invoke-Graph -Uri "$script:GraphBeta/deviceManagement/configurationPolicies" -Method POST -Body $body
        Write-Log "Nieuwe policy '$($opts.Name)' aangemaakt met $($plan.Settings.Count) instelling(en) (id $($r.id))" "success"
    }
    catch {
        $script:PV_Win.Cursor = $null
        Show-Msg "Aanmaken van de samengevoegde policy mislukt:`n$($_.Exception.Message)" "Fout" "OK" "Error" -Owner $script:PV_Win | Out-Null
        return
    }
    $script:PV_Win.Cursor = $null
    $a = Show-Msg ("Policy '$($opts.Name)' is aangemaakt met $($plan.Settings.Count) instelling(en), nog zonder toewijzingen.`n" +
                   "De originele policies zijn niet gewijzigd.`n`n" +
                   "Wil je de $($contents.Count) bronpolicies nu verwijderen?`n" +
                   "(Je krijgt eerst nog een overzicht ter bevestiging en er wordt een backup gemaakt. " +
                   "Tip: wijs de nieuwe policy eerst toe voordat je de bronnen verwijdert.)`n`n" +
                   "Bij 'Nee' wordt alleen de policylijst opnieuw geladen.") "Samengevoegd" "YesNo" "Question" -Owner $script:PV_Win
    $script:PV_DeleteSources = ($a -eq 'Yes')
    $script:PV_Reload = $true
    $script:PV_Win.Close()
}

#endregion

#region --- Tab-logica (gedeeld door Policies en Apps) ---

function New-TabContext {
    param([string]$Prefix, [bool]$IsApp)
    $singular = $script:TabDefs[$Prefix].Singular; $plural = $script:TabDefs[$Prefix].Plural
    $c = @{
        Prefix = $Prefix; IsApp = $IsApp; Singular = $singular; Plural = $plural
        Data = @{}; Table = $null; SelectedKey = $null; SelectedKeys = @()
    }
    $names = 'Grid', 'TxtFilter', 'LblCount', 'BtnLoad', 'BtnSaveAll', 'Editor', 'LblSelected', 'LblDirty',
             'SinglePanel', 'BulkPanel', 'IncGrid', 'ExcGrid', 'BtnAddInclude', 'BtnAddAllUsers', 'BtnAddAllDevices',
             'BtnRemoveInclude', 'BtnAddExclude', 'BtnRemoveExclude', 'BtnSave', 'BtnCancel', 'LblBulkCount',
             'BtnBulkInclude', 'BtnBulkExclude', 'BtnBulkAllUsers', 'BtnBulkAllDevices', 'BtnBulkSave', 'BtnBulkCancel', 'CmbIntent', 'BtnChangeIntent', 'CmbBulkIntent',
             'BtnView', 'BtnBulkView', 'BtnDelete', 'BtnBulkDelete',
             'CmbFilter', 'CmbFilterMode', 'BtnChangeFilter', 'CmbBulkFilter', 'CmbBulkFilterMode', 'BtnBulkSetFilter',
             'BtnAddApp', 'BtnAppEdit', 'BtnBulkImport',
             'BtnNew', 'BtnEditItem', 'BtnDuplicate', 'BtnExport', 'BtnBulkExport', 'BtnSchedule', 'CmbShow', 'TabItem'
    foreach ($n in $names) { $c[$n] = $script:Window.FindName("$($Prefix)_$n") }

    foreach ($cmb in @($c.CmbIntent, $c.CmbBulkIntent)) {
        if (-not $cmb) { continue }
        foreach ($o in $script:AppIntents) { [void]$cmb.Items.Add($o.Label) }
        $cmb.SelectedIndex = 0
    }
    foreach ($cmb in @($c.CmbFilterMode, $c.CmbBulkFilterMode)) {
        if (-not $cmb) { continue }
        [void]$cmb.Items.Add('Include'); [void]$cmb.Items.Add('Exclude')
        $cmb.SelectedIndex = 0
    }
    foreach ($t in 'Alles', 'Toegewezen', 'Niet toegewezen') { [void]$c.CmbShow.Items.Add($t) }
    $c.CmbShow.SelectedIndex = 0
    Update-FilterCombo $c.CmbFilter
    Update-FilterCombo $c.CmbBulkFilter
    return $c
}

function Update-FilterCombo {
    # Vult een filter-keuzelijst: "(geen filter)" + alle filters, selectie blijft behouden
    param($Cmb)
    if (-not $Cmb) { return }
    $keep = $null
    if ($Cmb.SelectedItem) { $keep = [string]$Cmb.SelectedItem.Tag }
    $Cmb.Items.Clear()
    $none = New-Object System.Windows.Controls.ComboBoxItem
    $none.Content = '(geen filter)'; $none.Tag = ''
    [void]$Cmb.Items.Add($none)
    $sel = $none
    foreach ($f in @($script:Filters.Values | Sort-Object { [string]$_.displayName })) {
        $it = New-Object System.Windows.Controls.ComboBoxItem
        $it.Content = "$($f.displayName)  ($(Get-FilterPlatformLabel $f.platform))"
        $it.Tag = [string]$f.id
        $it.ToolTip = [string]$f.rule
        [void]$Cmb.Items.Add($it)
        if ($keep -and $keep -eq [string]$f.id) { $sel = $it }
    }
    $Cmb.SelectedItem = $sel
}

function Update-AllFilterCombos {
    foreach ($c in $script:Tabs.Values) {
        Update-FilterCombo $c.CmbFilter
        Update-FilterCombo $c.CmbBulkFilter
    }
}

function Get-SelectedFilter {
    # Geeft @{ Id; Type } terug op basis van de filter-keuzelijsten van de tab
    param($Ctx, [switch]$Bulk)
    $cmb  = if ($Bulk) { $Ctx.CmbBulkFilter } else { $Ctx.CmbFilter }
    $mode = if ($Bulk) { $Ctx.CmbBulkFilterMode } else { $Ctx.CmbFilterMode }
    $id = ''
    if ($cmb -and $cmb.SelectedItem) { $id = [string]$cmb.SelectedItem.Tag }
    if (-not $id) { return [pscustomobject]@{ Id = ''; Type = 'none' } }
    $type = if ([string]$mode.SelectedItem -eq 'Exclude') { 'exclude' } else { 'include' }
    return [pscustomobject]@{ Id = $id; Type = $type }
}

function Set-EntryFilter {
    param($Entry, $Filter)
    $Entry.FilterId   = $Filter.Id
    $Entry.FilterType = $Filter.Type
}

function Invoke-EnsureFilters {
    # Filters op de achtergrond laden zodat namen en keuzelijsten kloppen
    if ($script:FiltersLoaded) { return }
    try {
        Get-AssignmentFilters | Out-Null
        Update-AllFilterCombos
        Write-Log "$($script:Filters.Count) assignment filter(s) geladen" "info"
    }
    catch { Write-Log "Assignment filters konden niet geladen worden: $($_.Exception.Message)" "warning" }
}

function Get-Ctx {
    param($Sender)
    return $script:Tabs[[string]$Sender.Tag]
}

function Get-SelectedIntent {
    param($Ctx, [switch]$Bulk)
    if (-not $Ctx.IsApp) { return $null }
    $cmb = if ($Bulk) { $Ctx.CmbBulkIntent } else { $Ctx.CmbIntent }
    $m = $script:AppIntents | Where-Object { $_.Label -eq [string]$cmb.SelectedItem } | Select-Object -First 1
    if ($m) { return $m.Value }
    return 'required'
}

function Format-EntryList {
    param($Ctx, $Entries)
    $parts = foreach ($e in @($Entries)) {
        $s = if ($Ctx.IsApp) { "$($e.Name) ($(Get-AppIntentLabel $e.Intent))" } else { $e.Name }
        $f = Format-FilterShort $e
        if ($f) { "$s $f" } else { $s }
    }
    return (@($parts) -join ", ")
}

function Get-AssignedFlag {
    param($D)
    if ($D.Item.Locked -or ($D.Include.Count + $D.Other.Count) -gt 0) { return '1' }
    return '0'
}

function Build-MainTable {
    param($Ctx)
    $t = New-Table @('Key', 'Type', 'Naam', 'Include', 'Exclude', 'Status', 'Asg')
    $t.PrimaryKey = [System.Data.DataColumn[]]@($t.Columns['Key'])
    foreach ($kv in $Ctx.Data.GetEnumerator()) {
        $d = $kv.Value
        $status = if ($d.Dirty) { "* niet opgeslagen" } else { "" }
        [void]$t.Rows.Add($kv.Key, $d.Item.TypeLabel, $d.Item.Name,
            (Format-EntryList $Ctx $d.Include), (Format-EntryList $Ctx $d.Exclude), $status, (Get-AssignedFlag $d))
    }
    $t.DefaultView.Sort = 'Naam ASC'
    $Ctx.Table = $t
    $Ctx.Grid.ItemsSource = $t.DefaultView
    Update-Filter $Ctx
}

function Update-Filter {
    param($Ctx)
    if (-not $Ctx.Table) { return }
    $parts = @()
    $f = $Ctx.TxtFilter.Text.Trim()
    if ($f) {
        $lit = ConvertTo-LikeLiteral $f
        $parts += "(Type LIKE '*$lit*' OR Naam LIKE '*$lit*' OR Include LIKE '*$lit*' OR Exclude LIKE '*$lit*')"
    }
    if ($Ctx.CmbShow.SelectedIndex -eq 1) { $parts += "Asg = '1'" }
    elseif ($Ctx.CmbShow.SelectedIndex -eq 2) { $parts += "Asg = '0'" }
    $Ctx.Table.DefaultView.RowFilter = $parts -join ' AND '
    $Ctx.LblCount.Text = "$($Ctx.Table.DefaultView.Count) $($Ctx.Plural)"
}

function Update-GridRow {
    param($Ctx, $Key)
    if (-not $Ctx.Table) { return }
    $row = $Ctx.Table.Rows.Find($Key)
    if (-not $row) { return }
    $d = $Ctx.Data[$Key]
    $row['Include'] = Format-EntryList $Ctx $d.Include
    $row['Exclude'] = Format-EntryList $Ctx $d.Exclude
    $row['Status']  = if ($d.Dirty) { "* niet opgeslagen" } else { "" }
    # Pas na opslaan: anders verdwijnt een rij tijdens het bewerken uit de gefilterde lijst
    if (-not $d.Dirty) { $row['Asg'] = Get-AssignedFlag $d }
}

function New-EntryTable {
    param($Entries, $Item = $null)
    $t = New-Table @('Idx', 'Groep', 'Intent', 'Filter', 'Schema')
    $i = 0
    foreach ($e in $Entries) {
        $ft = ''
        if ($e.FilterId -and $e.FilterType -ne 'none') {
            $mode = if ($e.FilterType -eq 'exclude') { 'Exclude' } else { 'Include' }
            $ft = "$(Get-FilterName $e.FilterId) ($mode)"
        }
        [void]$t.Rows.Add([string]$i, $e.Name, (Get-AppIntentLabel $e.Intent), $ft, $(if ($Item -and $Item.Kind -eq 'deviceHealthScripts') { (Format-Schedule $e.Schedule) + $(if (-not $e.RunRemediation) { ' (detect only)' } else { '' }) } else { '' }))
        $i++
    }
    return ,$t
}

function Update-Editor {
    param($Ctx, $Key)
    $d = $Ctx.Data[$Key]
    $Ctx.LblSelected.Text = "$($d.Item.Name)  [$($d.Item.TypeLabel)]"
    $Ctx.IncGrid.ItemsSource = (New-EntryTable $d.Include $d.Item).DefaultView
    $Ctx.ExcGrid.ItemsSource = (New-EntryTable $d.Exclude).DefaultView
    $extra = if ($d.Other.Count -gt 0) { "  (+ $($d.Other.Count) overige toewijzing(en), blijven behouden)" } else { "" }
    if ($d.Item.Locked) { $extra = "Standaardconfiguratie van de tenant: geldt voor iedereen, toewijzing ligt vast." }
    $Ctx.LblDirty.Text = if ($d.Dirty) { "Niet opgeslagen wijzigingen$extra" } else { $extra.Trim() }
}

function Update-Both {
    param($Ctx, $Key)
    Update-Editor  $Ctx $Key
    Update-GridRow $Ctx $Key
}

function Reset-Editor {
    param($Ctx)
    $Ctx.SelectedKey  = $null
    $Ctx.SelectedKeys = @()
    $Ctx.Editor.IsEnabled = $false
    $Ctx.LblSelected.Text = "Selecteer een $($Ctx.Singular)"
    $Ctx.LblDirty.Text = ""
    $Ctx.IncGrid.ItemsSource = $null
    $Ctx.ExcGrid.ItemsSource = $null
    $Ctx.SinglePanel.Visibility = 'Visible'
    $Ctx.BulkPanel.Visibility   = 'Collapsed'
}

function Update-Selection {
    param($Ctx)
    $keys = @($Ctx.Grid.SelectedItems | ForEach-Object { [string]$_.Row['Key'] })
    $n = $keys.Count
    if ($n -eq 1) {
        $Ctx.SelectedKey  = $keys[0]
        $Ctx.SelectedKeys = $keys
        Update-Editor $Ctx $keys[0]
        $Ctx.SinglePanel.Visibility = 'Visible'
        $Ctx.BulkPanel.Visibility   = 'Collapsed'
        $Ctx.Editor.IsEnabled = $true
    }
    elseif ($n -gt 1) {
        $Ctx.SelectedKey  = $null
        $Ctx.SelectedKeys = $keys
        $Ctx.LblSelected.Text  = "$n $($Ctx.Plural) geselecteerd"
        $Ctx.LblDirty.Text     = ""
        $Ctx.LblBulkCount.Text = "$n $($Ctx.Plural) geselecteerd - kies hieronder een actie"
        $Ctx.SinglePanel.Visibility = 'Collapsed'
        $Ctx.BulkPanel.Visibility   = 'Visible'
        $Ctx.Editor.IsEnabled = $true
    }
    else { Reset-Editor $Ctx }
}

function Invoke-LoadItems {
    # Geeft $true terug als alles volledig geladen is
    param($Ctx)
    if (-not (Test-Connected)) { return $false }
    $done = $false
    Enter-Busy "$($Ctx.Plural) ophalen..."
    Write-Log "$($Ctx.Plural) ophalen..." "info"
    try {
        Invoke-EnsureFilters
        $script:LoadFailures = @()
        $items = @(if ($Ctx.IsApp) { Get-AllApps } else { Get-AllTabItems $Ctx.Prefix })
        $newData = @{}
        $i = 0
        foreach ($it in $items) {
            $i++
            if ($it.AssignmentsLoaded) { $assignments = $it.Assignments }
            else {
                Set-Status "Assignments ophalen ($i/$($items.Count))..."
                $assignments = Get-ItemAssignments -Ctx $Ctx -Item $it
            }
            $split = Split-Assignments -Assignments $assignments
            $newData[$it.Key] = [pscustomobject]@{ Item = $it; Include = $split.Include; Exclude = $split.Exclude; Other = $split.Other; Dirty = $false }
        }
        Set-Status "Groepsnamen ophalen..."
        Set-EntryNames -DataList $newData.Values

        $Ctx.Data = $newData
        Reset-Editor $Ctx
        Build-MainTable $Ctx
        Write-Log "$($items.Count) $($Ctx.Plural) geladen" "success"
        if ($script:LoadFailures.Count) { Set-Status "$($items.Count) $($Ctx.Plural) geladen, NIET opgehaald: $($script:LoadFailures -join ', ') - zie log" "error" }
        else { Set-Status "$($items.Count) $($Ctx.Plural) geladen" "success"; $done = $true }
    }
    catch {
        Set-Status "Fout: $($_.Exception.Message)" "error"
        Write-Log "Fout bij ophalen $($Ctx.Plural): $($_.Exception.Message)" "error"
    }
    finally { Exit-Busy }
    return $done
}

function Reload-OneItem {
    param($Ctx, $Key)
    $d = $Ctx.Data[$Key]
    $split = Split-Assignments -Assignments (Get-ItemAssignments -Ctx $Ctx -Item $d.Item)
    $d.Include = $split.Include
    $d.Exclude = $split.Exclude
    $d.Other   = $split.Other
    $d.Dirty   = $false
    Set-EntryNames -DataList @($d)
}

function Save-OneItem {
    param($Ctx, $Key)
    $d = $Ctx.Data[$Key]
    try {
        Save-ItemAssignments -Ctx $Ctx -Data $d
        $d.Dirty = $false
        Write-Log "Assignments opgeslagen voor '$($d.Item.Name)'" "success"
        # Herladen zodat de weergave exact de server-state toont
        try { Reload-OneItem -Ctx $Ctx -Key $Key } catch { }
    }
    catch {
        Write-Log "Opslaan mislukt voor '$($d.Item.Name)': $($_.Exception.Message)" "error"
    }
    Update-GridRow $Ctx $Key
    if ($Ctx.SelectedKey -eq $Key) { Update-Editor $Ctx $Key }
}

function Add-EntryToData {
    # Voegt een regel toe aan Include of Exclude en haalt dezelfde groep weg
    # uit de andere kant (een groep kan niet in beide tegelijk staan).
    param($Data, $Entry, [ValidateSet('Include', 'Exclude')][string]$Side, [switch]$Quiet)
    $otherSide = if ($Side -eq 'Include') { 'Exclude' } else { 'Include' }
    $own = $Data.$Side
    $oth = $Data.$otherSide
    if (@($own | ForEach-Object { $_.Id }) -contains $Entry.Id) { return $false }
    for ($i = $oth.Count - 1; $i -ge 0; $i--) {
        if ($oth[$i].Id -eq $Entry.Id) {
            $oth.RemoveAt($i)
            if (-not $Quiet) { Write-Log "'$($Entry.Name)' verplaatst van $otherSide naar $Side" "info" }
        }
    }
    [void]$own.Add($Entry)
    $Data.Dirty = $true
    return $true
}

function Invoke-AddGroup {
    param($Ctx, [string]$Side)
    if (-not $Ctx.SelectedKey) { return }
    $d = $Ctx.Data[$Ctx.SelectedKey]
    $why = Get-BlockReason $d.Item $Side
    if ($why) { Show-Msg $why "Niet mogelijk" | Out-Null; return }
    $g = Show-GroupPicker
    if (-not $g) { return }
    $e = New-Entry -Id $g.id -Name $g.displayName -Intent (Get-SelectedIntent $Ctx)
    if ($Side -eq 'Include') { Set-EntryFilter $e (Limit-Filter $d.Item (Get-SelectedFilter $Ctx)) }
    if (-not (Add-EntryToData -Data $d -Entry $e -Side $Side)) {
        $hint = if ($Ctx.IsApp -and $Side -eq 'Include') { "`nGebruik 'Intent van selectie wijzigen' om de intent aan te passen." } else { "" }
        Show-Msg "Groep '$($g.displayName)' staat al in $Side.$hint" "Al aanwezig" | Out-Null
        return
    }
    Update-Both $Ctx $Ctx.SelectedKey
}

function Invoke-AddSpecial {
    param($Ctx, [string]$Kind)
    if (-not $Ctx.SelectedKey) { return }
    $d = $Ctx.Data[$Ctx.SelectedKey]
    $why = Get-BlockReason $d.Item $Kind
    if ($why) { Show-Msg $why "Niet mogelijk" | Out-Null; return }
    $e = New-SpecialEntry -Kind $Kind -Intent (Get-SelectedIntent $Ctx)
    Set-EntryFilter $e (Limit-Filter $d.Item (Get-SelectedFilter $Ctx))
    if (-not (Add-EntryToData -Data $d -Entry $e -Side 'Include')) {
        Show-Msg "'$($e.Name)' staat al in Include." "Al aanwezig" | Out-Null
        return
    }
    Update-Both $Ctx $Ctx.SelectedKey
}

function Invoke-RemoveEntry {
    param($Ctx, [string]$Side)
    if (-not $Ctx.SelectedKey) { return }
    $grid = if ($Side -eq 'Include') { $Ctx.IncGrid } else { $Ctx.ExcGrid }
    if (-not $grid.SelectedItem) { return }
    $idx = [int]$grid.SelectedItem.Row['Idx']
    $d = $Ctx.Data[$Ctx.SelectedKey]
    $removed = $d.$Side[$idx]
    $d.$Side.RemoveAt($idx)
    $d.Dirty = $true
    Write-Log "'$($removed.Name)' verwijderd uit $Side van '$($d.Item.Name)'" "info"
    Update-Both $Ctx $Ctx.SelectedKey
}

function Invoke-ChangeIntent {
    param($Ctx)
    if (-not $Ctx.SelectedKey) { return }
    $side = $null
    if ($Ctx.IncGrid.SelectedItem) { $side = 'Include'; $row = $Ctx.IncGrid.SelectedItem }
    elseif ($Ctx.ExcGrid.SelectedItem) { $side = 'Exclude'; $row = $Ctx.ExcGrid.SelectedItem }
    if (-not $side) {
        Show-Msg "Selecteer eerst een groep in Include of Exclude." "Intent wijzigen" | Out-Null
        return
    }
    $d = $Ctx.Data[$Ctx.SelectedKey]
    $e = $d.$side[[int]$row.Row['Idx']]
    $new = Get-SelectedIntent $Ctx
    if ($e.Intent -eq $new) { return }
    $old = $e.Intent
    $e.Intent = $new
    # Een installatie-deadline hoort alleen bij Required; bij andere intents
    # wordt die door Intune geweigerd, dus die halen we weg.
    if ($new -ne 'required' -and $e.Settings -is [System.Collections.IDictionary] -and $e.Settings.Contains('installTimeSettings')) {
        $e.Settings['installTimeSettings'] = $null
    }
    $d.Dirty = $true
    Write-Log "Intent van '$($e.Name)' ($side) gewijzigd: $(Get-AppIntentLabel $old) -> $(Get-AppIntentLabel $new)" "info"
    Update-Both $Ctx $Ctx.SelectedKey
}

function Invoke-ChangeFilter {
    param($Ctx)
    if (-not $Ctx.SelectedKey) { return }
    if (-not $Ctx.IncGrid.SelectedItem) {
        $why = if ($Ctx.ExcGrid.SelectedItem) { "Exclude-groepen kunnen geen filter hebben.`n" } else { '' }
        Show-Msg "$($why)Selecteer eerst een regel in Include." "Filter wijzigen" | Out-Null
        return
    }
    $d = $Ctx.Data[$Ctx.SelectedKey]
    $e = $d.Include[[int]$Ctx.IncGrid.SelectedItem.Row['Idx']]
    $f = Get-SelectedFilter $Ctx
    $why = if ($f.Id) { Get-BlockReason $d.Item 'filter' } else { '' }
    if ($why) { Show-Msg $why "Niet mogelijk" | Out-Null; return }
    if ($e.FilterId -eq $f.Id -and $e.FilterType -eq $f.Type) { return }
    Set-EntryFilter $e $f
    $d.Dirty = $true
    $txt = if ($f.Id) { "$(Get-FilterName $f.Id) ($($f.Type))" } else { 'geen filter' }
    Write-Log "Filter van '$($e.Name)' op '$($d.Item.Name)' gewijzigd naar: $txt" "info"
    Update-Both $Ctx $Ctx.SelectedKey
}

function Invoke-BulkSetFilter {
    param($Ctx)
    if ($Ctx.SelectedKeys.Count -eq 0) { return }
    $f = Get-SelectedFilter $Ctx -Bulk
    $txt = if ($f.Id) { "filter '$(Get-FilterName $f.Id)' ($($f.Type))" } else { 'GEEN filter (bestaande filters weghalen)' }
    $nInc = 0
    foreach ($k in $Ctx.SelectedKeys) { $nInc += $Ctx.Data[$k].Include.Count }
    if ($nInc -eq 0) { Show-Msg "De selectie heeft nog geen include-toewijzingen." "Filter instellen" | Out-Null; return }
    $r = Show-Msg "$txt instellen op $nInc include-toewijzing(en) van $($Ctx.SelectedKeys.Count) $($Ctx.Plural)?`n(Wordt pas doorgevoerd na opslaan.)" "Filter instellen" "YesNo" "Question"
    if ($r -ne 'Yes') { return }
    foreach ($k in $Ctx.SelectedKeys) {
        $d = $Ctx.Data[$k]
        $why = if ($f.Id) { Get-BlockReason $d.Item 'filter' } else { '' }
        if ($why) { Write-Log "Overgeslagen: $why" "warning"; continue }
        $changed = $false
        foreach ($e in $d.Include) {
            if ($e.FilterId -ne $f.Id -or $e.FilterType -ne $f.Type) { Set-EntryFilter $e $f; $changed = $true }
        }
        if ($changed) { $d.Dirty = $true; Update-GridRow $Ctx $k }
    }
    Write-Log "$txt ingesteld op de includes van $($Ctx.SelectedKeys.Count) $($Ctx.Plural) (nog niet opgeslagen)" "success"
    Set-Status "Filter ingesteld voor selectie - nog niet opgeslagen" "success"
}

function Invoke-SaveSingle {
    param($Ctx)
    if (-not $Ctx.SelectedKey) { return }
    $key = $Ctx.SelectedKey
    Enter-Busy "Opslaan..."
    try { Save-OneItem -Ctx $Ctx -Key $key } finally { Exit-Busy }
    $d = $Ctx.Data[$key]
    if ($d.Dirty) { Set-Status "Opslaan mislukt voor '$($d.Item.Name)'" "error" }
    else { Set-Status "Opgeslagen: $($d.Item.Name)" "success" }
}

function Invoke-SaveMany {
    param($Ctx, [switch]$All)
    $keys  = if ($All) { @($Ctx.Data.Keys) } else { @($Ctx.SelectedKeys) }
    $dirty = @($keys | Where-Object { $Ctx.Data[$_].Dirty })
    $scope = if ($All) { "" } else { " uit de selectie" }
    if ($dirty.Count -eq 0) {
        Show-Msg "Geen openstaande wijzigingen$scope." "Niets te doen" | Out-Null
        return
    }
    $confirm = Show-Msg "$($dirty.Count) $($Ctx.Plural)$scope met wijzigingen opslaan?" "Bevestigen" "YesNo" "Question"
    if ($confirm -ne 'Yes') { return }
    Enter-Busy "Opslaan..."
    $ok = 0; $fail = 0; $i = 0
    try {
        foreach ($k in $dirty) {
            $i++
            Set-Status "Opslaan ($i/$($dirty.Count))..."
            Save-OneItem -Ctx $Ctx -Key $k
            if ($Ctx.Data[$k].Dirty) { $fail++ } else { $ok++ }
        }
    }
    finally { Exit-Busy }
    Set-Status "$ok opgeslagen, $fail mislukt" $(if ($fail -eq 0) { "success" } else { "error" })
}

function Invoke-CancelSingle {
    param($Ctx)
    if (-not $Ctx.SelectedKey) { return }
    Enter-Busy "Herladen..."
    try {
        Reload-OneItem -Ctx $Ctx -Key $Ctx.SelectedKey
        Update-Both $Ctx $Ctx.SelectedKey
        Write-Log "Wijzigingen ongedaan gemaakt, opnieuw geladen vanuit Intune" "info"
        Set-Status "Opnieuw geladen" "success"
    }
    catch {
        Show-Msg "Herladen mislukt:`n$($_.Exception.Message)" "Fout" "OK" "Error" | Out-Null
    }
    finally { Exit-Busy }
}

function Invoke-CancelBulk {
    param($Ctx)
    if ($Ctx.SelectedKeys.Count -eq 0) { return }
    $errCount = 0
    Enter-Busy "Herladen..."
    try {
        foreach ($k in $Ctx.SelectedKeys) {
            try { Reload-OneItem -Ctx $Ctx -Key $k; Update-GridRow $Ctx $k }
            catch { $errCount++ }
        }
    }
    finally { Exit-Busy }
    Write-Log "Wijzigingen ongedaan gemaakt voor $($Ctx.SelectedKeys.Count - $errCount) van $($Ctx.SelectedKeys.Count) geselecteerde $($Ctx.Plural)" "info"
    Set-Status "Selectie opnieuw geladen" $(if ($errCount -eq 0) { "success" } else { "error" })
    if ($errCount -gt 0) { Show-Msg "Herladen mislukt voor $errCount $($Ctx.Plural)." "Fout" "OK" "Error" | Out-Null }
}

function Invoke-BulkAdd {
    param($Ctx, [string]$Side)
    if ($Ctx.SelectedKeys.Count -eq 0) { return }
    $g = Show-GroupPicker
    if (-not $g) { return }
    $intent = Get-SelectedIntent $Ctx -Bulk
    $filter = Get-SelectedFilter $Ctx -Bulk
    $changed = 0
    foreach ($k in $Ctx.SelectedKeys) {
        $why = Get-BlockReason $Ctx.Data[$k].Item $Side
        if ($why) { Write-Log "Overgeslagen: $why" "warning"; continue }
        # Per item een eigen entry-object, zodat latere wijzigingen per item los staan
        $e = New-Entry -Id $g.id -Name $g.displayName -Intent $intent
        if ($Side -eq 'Include') { Set-EntryFilter $e (Limit-Filter $Ctx.Data[$k].Item $filter) }
        if (Add-EntryToData -Data $Ctx.Data[$k] -Entry $e -Side $Side -Quiet) {
            Update-GridRow $Ctx $k
            $changed++
        }
    }
    $intentTxt = if ($Ctx.IsApp) { " ($(Get-AppIntentLabel $intent))" } else { "" }
    Write-Log "Groep '$($g.displayName)' toegevoegd als $($Side.ToUpper())$intentTxt voor $changed van $($Ctx.SelectedKeys.Count) geselecteerde $($Ctx.Plural) (nog niet opgeslagen)" "success"
    Set-Status "Groep '$($g.displayName)' als $Side$intentTxt toegevoegd voor $changed $($Ctx.Plural) - nog niet opgeslagen" "success"
}

function Invoke-BulkAddSpecial {
    param($Ctx, [string]$Kind)
    if ($Ctx.SelectedKeys.Count -eq 0) { return }
    $intent = Get-SelectedIntent $Ctx -Bulk
    $filter = Get-SelectedFilter $Ctx -Bulk
    $changed = 0
    $name = ''
    foreach ($k in $Ctx.SelectedKeys) {
        $why = Get-BlockReason $Ctx.Data[$k].Item $Kind
        if ($why) { Write-Log "Overgeslagen: $why" "warning"; continue }
        $e = New-SpecialEntry -Kind $Kind -Intent $intent
        Set-EntryFilter $e (Limit-Filter $Ctx.Data[$k].Item $filter)
        $name = $e.Name
        if (Add-EntryToData -Data $Ctx.Data[$k] -Entry $e -Side 'Include' -Quiet) {
            Update-GridRow $Ctx $k
            $changed++
        }
    }
    $intentTxt = if ($Ctx.IsApp) { " ($(Get-AppIntentLabel $intent))" } else { "" }
    Write-Log "'$name' toegevoegd als INCLUDE$intentTxt voor $changed van $($Ctx.SelectedKeys.Count) geselecteerde $($Ctx.Plural) (nog niet opgeslagen)" "success"
    Set-Status "'$name' als Include$intentTxt toegevoegd voor $changed $($Ctx.Plural) - nog niet opgeslagen" "success"
}

function Invoke-DeletePolicies {
    # Verwijdert policies of apps (afhankelijk van de tab), na bevestiging en
    # met eerst een JSON-backup per item. Mislukt de backup, dan blijft het item staan.
    param($Ctx, [string[]]$Keys)
    $Keys = @($Keys | Where-Object { $_ -and $Ctx.Data.ContainsKey($_) })
    $fixed = @($Keys | Where-Object { $Ctx.Data[$_].Item.NoDelete })
    if ($fixed.Count) {
        Show-Msg "$($fixed.Count) standaard- of Microsoft-item(s) kunnen niet verwijderd worden en worden overgeslagen." "Verwijderen" | Out-Null
        $Keys = @($Keys | Where-Object { $fixed -notcontains $_ })
    }
    $n = $Keys.Count
    if ($n -eq 0) { return }
    $what = if ($n -eq 1) { $Ctx.Singular } else { $Ctx.Plural }
    $backupRoot = if ($Ctx.IsApp) { $script:AppBackupRoot } else { $script:BackupRoot }

    $list = New-Object System.Collections.ArrayList
    $assigned = 0
    foreach ($k in $Keys) {
        $d = $Ctx.Data[$k]
        $isAssigned = ($d.Include.Count + $d.Exclude.Count + $d.Other.Count) -gt 0
        if ($isAssigned) { $assigned++ }
        if ($list.Count -lt 20) {
            [void]$list.Add("- $($d.Item.Name)  [$($d.Item.TypeLabel)]$(if ($isAssigned) { '  (TOEGEWEZEN)' })")
        }
    }
    if ($n -gt 20) { [void]$list.Add("... en nog $($n - 20)") }
    $loss = if ($Ctx.IsApp) { 'Intune kan de app daarna niet meer beheren of verwijderen op apparaten.' }
            else { 'Apparaten/gebruikers verliezen deze instellingen.' }
    $warn = if ($assigned -gt 0) { "`n`nLET OP: $assigned hiervan is nog toegewezen. $loss" } else { '' }
    $bk = if ($Ctx.IsApp) { "Van elke app wordt eerst een JSON-backup (gegevens + toewijzingen, NIET het installatiebestand) gemaakt in:" }
          else { "Van elke policy wordt eerst een JSON-backup gemaakt in:" }
    $msg = "Weet je zeker dat je $n $what DEFINITIEF uit Intune wilt verwijderen?`n`n$(@($list) -join "`n")$warn" +
           "`n`n$bk`n$backupRoot"
    $title = if ($Ctx.IsApp) { 'Apps verwijderen' } else { 'Policies verwijderen' }
    if ((Show-Msg $msg $title "YesNo" "Warning") -ne 'Yes') { return }
    if ($n -gt 1 -or $assigned -gt 0) {
        if ((Show-Msg "Laatste controle: $n $what verwijderen? Dit kan niet ongedaan worden gemaakt in Intune." "Bevestigen" "YesNo" "Warning") -ne 'Yes') { return }
    }

    # Eerst de selectie leegmaken: verwijderde regels mogen niet meer geselecteerd zijn
    $Ctx.Grid.UnselectAll()
    Reset-Editor $Ctx
    $folder = Join-Path $backupRoot (Get-Date -Format 'yyyy-MM-dd_HHmmss')
    $ok = 0; $fail = 0; $i = 0
    Enter-Busy "Verwijderen..."
    try {
        foreach ($k in $Keys) {
            $i++
            $d = $Ctx.Data[$k]
            Set-Status "Verwijderen ($i/$n): $($d.Item.Name)"
            try {
                $file = if ($Ctx.IsApp) { Backup-App -Item $d.Item -Folder $folder } else { Backup-Policy -Item $d.Item -Folder $folder }
                Write-Log "Backup van '$($d.Item.Name)' opgeslagen: $file" "info"
            }
            catch {
                Write-Log "Backup mislukt voor '$($d.Item.Name)', $($Ctx.Singular) is NIET verwijderd: $($_.Exception.Message)" "error"
                $fail++
                continue
            }
            try {
                if ($Ctx.IsApp) { Remove-App -Item $d.Item } else { Remove-Policy -Item $d.Item }
                Write-Log "Verwijderd: '$($d.Item.Name)'" "success"
                $row = if ($Ctx.Table) { $Ctx.Table.Rows.Find($k) }
                if ($row) { $row.Delete() }
                $Ctx.Data.Remove($k)
                $ok++
            }
            catch { $fail++ }
        }
    }
    finally {
        if ($Ctx.Table) { $Ctx.Table.AcceptChanges() }
        Exit-Busy
    }
    Update-Filter $Ctx
    Set-Status "$ok verwijderd, $fail mislukt" $(if ($fail -eq 0) { "success" } else { "error" })
    if ($fail -gt 0) { Show-Msg "$fail $what niet verwijderd, zie het log voor details." "Verwijderen" "OK" "Warning" | Out-Null }
}

function Register-TabEvents {
    param($Ctx)
    foreach ($k in @($Ctx.Keys)) {
        $ctl = $Ctx[$k]
        if ($ctl -is [System.Windows.FrameworkElement]) { $ctl.Tag = $Ctx.Prefix }
    }

    $Ctx.BtnLoad.Add_Click({ [void](Invoke-LoadItems (Get-Ctx $this)) })
    $Ctx.TxtFilter.Add_TextChanged({ Update-Filter (Get-Ctx $this) })
    $Ctx.CmbShow.Add_SelectionChanged({ Update-Filter (Get-Ctx $this) })
    $Ctx.Grid.Add_SelectionChanged({
        if ($_.OriginalSource -ne $this) { return }
        Update-Selection (Get-Ctx $this)
    })

    # Maar 1 van beide lijsten tegelijk geselecteerd, zodat "Intent wijzigen" eenduidig is
    $Ctx.IncGrid.Add_SelectionChanged({ $c = Get-Ctx $this; if ($c.IncGrid.SelectedItem) { $c.ExcGrid.UnselectAll() } })
    $Ctx.ExcGrid.Add_SelectionChanged({ $c = Get-Ctx $this; if ($c.ExcGrid.SelectedItem) { $c.IncGrid.UnselectAll() } })

    $Ctx.BtnAddInclude.Add_Click({    Invoke-AddGroup    (Get-Ctx $this) 'Include' })
    $Ctx.BtnAddExclude.Add_Click({    Invoke-AddGroup    (Get-Ctx $this) 'Exclude' })
    $Ctx.BtnAddAllUsers.Add_Click({   Invoke-AddSpecial  (Get-Ctx $this) 'allUsers' })
    $Ctx.BtnAddAllDevices.Add_Click({ Invoke-AddSpecial  (Get-Ctx $this) 'allDevices' })
    $Ctx.BtnRemoveInclude.Add_Click({ Invoke-RemoveEntry (Get-Ctx $this) 'Include' })
    $Ctx.BtnRemoveExclude.Add_Click({ Invoke-RemoveEntry (Get-Ctx $this) 'Exclude' })
    if ($Ctx.BtnChangeIntent) { $Ctx.BtnChangeIntent.Add_Click({ Invoke-ChangeIntent (Get-Ctx $this) }) }

    $Ctx.BtnSave.Add_Click({       Invoke-SaveSingle   (Get-Ctx $this) })
    $Ctx.BtnCancel.Add_Click({     Invoke-CancelSingle (Get-Ctx $this) })
    $Ctx.BtnSaveAll.Add_Click({    Invoke-SaveMany     (Get-Ctx $this) -All })
    $Ctx.BtnBulkSave.Add_Click({   Invoke-SaveMany     (Get-Ctx $this) })
    $Ctx.BtnBulkCancel.Add_Click({ Invoke-CancelBulk   (Get-Ctx $this) })
    $Ctx.BtnBulkInclude.Add_Click({ Invoke-BulkAdd (Get-Ctx $this) 'Include' })
    $Ctx.BtnBulkExclude.Add_Click({ Invoke-BulkAdd (Get-Ctx $this) 'Exclude' })
    $Ctx.BtnBulkAllUsers.Add_Click({   Invoke-BulkAddSpecial (Get-Ctx $this) 'allUsers' })
    $Ctx.BtnBulkAllDevices.Add_Click({ Invoke-BulkAddSpecial (Get-Ctx $this) 'allDevices' })

    $Ctx.BtnChangeFilter.Add_Click({  Invoke-ChangeFilter  (Get-Ctx $this) })
    $Ctx.BtnBulkSetFilter.Add_Click({ Invoke-BulkSetFilter (Get-Ctx $this) })

    if ($Ctx.IsApp) {
        $Ctx.BtnAddApp.Add_Click({     Invoke-AddApp (Get-Ctx $this) })
        $Ctx.BtnBulkImport.Add_Click({ Invoke-BulkImport (Get-Ctx $this) })
        $Ctx.BtnAppEdit.Add_Click({    $c = Get-Ctx $this; Invoke-EditApp $c $c.SelectedKey })
        $Ctx.BtnDelete.Add_Click({     $c = Get-Ctx $this; Invoke-DeletePolicies $c @($c.SelectedKey) })
        $Ctx.BtnBulkDelete.Add_Click({ $c = Get-Ctx $this; Invoke-DeletePolicies $c $c.SelectedKeys })
        $Ctx.Grid.Add_MouseDoubleClick({
            $c = Get-Ctx $this
            if ($c.SelectedKey -and (Test-IsRowClick $_.OriginalSource)) { Invoke-EditApp $c $c.SelectedKey }
        })
    }
    else {
        Initialize-NewMenu $Ctx
        $Ctx.BtnEditItem.Add_Click({   Invoke-EditItem      (Get-Ctx $this) })
        $Ctx.BtnDuplicate.Add_Click({  Invoke-DuplicateItem (Get-Ctx $this) })
        $Ctx.BtnExport.Add_Click({     Invoke-ExportItems   (Get-Ctx $this) })
        $Ctx.BtnBulkExport.Add_Click({ Invoke-ExportItems   (Get-Ctx $this) })
        if ($Ctx.BtnSchedule) { $Ctx.BtnSchedule.Add_Click({ Invoke-EditSchedule (Get-Ctx $this) }) }
        $Ctx.BtnView.Add_Click({     $c = Get-Ctx $this; Show-PolicyContent $c @($c.SelectedKey) })
        $Ctx.BtnBulkView.Add_Click({ $c = Get-Ctx $this; Show-PolicyContent $c $c.SelectedKeys })
        $Ctx.BtnDelete.Add_Click({     $c = Get-Ctx $this; Invoke-DeletePolicies $c @($c.SelectedKey) })
        $Ctx.BtnBulkDelete.Add_Click({ $c = Get-Ctx $this; Invoke-DeletePolicies $c $c.SelectedKeys })
        $Ctx.Grid.Add_MouseDoubleClick({
            $c = Get-Ctx $this
            if ($c.SelectedKey -and (Test-IsRowClick $_.OriginalSource)) { Show-PolicyContent $c @($c.SelectedKey) }
        })
    }
}

#endregion

#region --- Filters-tabblad ---

$script:FilterTabXaml = @'
<Grid>
  <Grid.ColumnDefinitions>
    <ColumnDefinition Width="3*" MinWidth="450"/>
    <ColumnDefinition Width="5"/>
    <ColumnDefinition Width="2*" MinWidth="460"/>
  </Grid.ColumnDefinitions>

  <DockPanel Grid.Column="0">
    <Border DockPanel.Dock="Top" Background="White" Padding="8,8,8,2" BorderBrush="#E0E0E0" BorderThickness="0,0,0,1">
      <WrapPanel>
        <Button x:Name="F_BtnLoad" Content="Filters laden" Style="{StaticResource BtnBlue}"/>
        <Button x:Name="F_BtnNew" Content="+ Nieuw filter" Style="{StaticResource BtnGreen}"/>
        <TextBlock Text="Zoeken:" VerticalAlignment="Center" Margin="6,0,6,6"/>
        <TextBox x:Name="F_TxtFilter" Width="220" Height="28" VerticalContentAlignment="Center" Margin="0,0,10,6" ToolTip="Zoekt in naam, platform en regel"/>
        <TextBlock x:Name="F_LblCount" VerticalAlignment="Center" Foreground="Gray" Margin="0,0,0,6"/>
      </WrapPanel>
    </Border>
    <DataGrid x:Name="F_Grid" SelectionMode="Single" BorderThickness="0">
      <DataGrid.Columns>
        <DataGridTextColumn Header="Naam"     Binding="{Binding Naam}"     Width="2*"  ElementStyle="{StaticResource CellText}"/>
        <DataGridTextColumn Header="Platform" Binding="{Binding Platform}" Width="170" ElementStyle="{StaticResource CellText}"/>
        <DataGridTextColumn Header="Type"     Binding="{Binding Type}"     Width="85"  ElementStyle="{StaticResource CellText}"/>
        <DataGridTextColumn Header="Regel"    Binding="{Binding Regel}"    Width="3*"  ElementStyle="{StaticResource CellText}"/>
        <DataGridTextColumn Header="Gebruik"  Binding="{Binding Gebruik}"  Width="75"  ElementStyle="{StaticResource CellText}"/>
      </DataGrid.Columns>
    </DataGrid>
  </DockPanel>

  <GridSplitter Grid.Column="1" HorizontalAlignment="Stretch" Background="#D0D0D0" ResizeDirection="Columns"/>

  <Border x:Name="F_Editor" Grid.Column="2" Background="White" Padding="12" IsEnabled="False">
    <Grid>
      <Grid.RowDefinitions>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="2*" MinHeight="70"/>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="*" MinHeight="60"/>
      </Grid.RowDefinitions>
      <TextBlock x:Name="F_LblTitle" Text="Selecteer of maak een filter" FontSize="15" FontWeight="SemiBold" TextWrapping="Wrap" Margin="0,0,0,8"/>
      <Grid Grid.Row="1">
        <Grid.ColumnDefinitions><ColumnDefinition Width="95"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
        <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
        <TextBlock Text="Naam:" VerticalAlignment="Center" Margin="0,0,0,6"/>
        <TextBox x:Name="F_TxtName" Grid.Column="1" Height="28" VerticalContentAlignment="Center" Margin="0,0,0,6"/>
        <TextBlock Grid.Row="1" Text="Beschrijving:" VerticalAlignment="Center" Margin="0,0,0,6"/>
        <TextBox x:Name="F_TxtDesc" Grid.Row="1" Grid.Column="1" Height="28" VerticalContentAlignment="Center" Margin="0,0,0,6"/>
        <TextBlock Grid.Row="2" Text="Platform:" VerticalAlignment="Center" Margin="0,0,0,6"/>
        <ComboBox x:Name="F_CmbPlatform" Grid.Row="2" Grid.Column="1" Margin="0,0,0,6"
                  ToolTip="Het platform kan na het aanmaken niet meer gewijzigd worden"/>
      </Grid>
      <Border Grid.Row="2" Background="#EAF4FB" BorderBrush="#C9E1F2" BorderThickness="1" CornerRadius="4" Padding="10,8,10,4" Margin="0,4,0,6">
        <StackPanel>
          <TextBlock Text="Regelbouwer" FontWeight="SemiBold" Margin="0,0,0,6"/>
          <WrapPanel>
            <ComboBox x:Name="F_CmbJoin" Width="60" Margin="0,0,6,6"/>
            <ComboBox x:Name="F_CmbProp" Width="190" Margin="0,0,6,6"/>
            <ComboBox x:Name="F_CmbOp" Width="120" Margin="0,0,6,6"/>
            <ComboBox x:Name="F_CmbVal" Width="190" IsEditable="True" Margin="0,0,6,6"
                      ToolTip="Waarde; bij 'in' / 'notIn' meerdere waarden scheiden met komma"/>
            <Button x:Name="F_BtnAddRule" Content="Toevoegen aan regel" Style="{StaticResource BtnBlue}"/>
          </WrapPanel>
        </StackPanel>
      </Border>
      <TextBlock Grid.Row="3" Text="Regel (syntax: (device.eigenschap -operator &quot;waarde&quot;) and/or ...):" Margin="0,2,0,4"/>
      <TextBox x:Name="F_TxtRule" Grid.Row="4" AcceptsReturn="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto"
               FontFamily="Consolas" Background="#FAFAFA"/>
      <TextBlock x:Name="F_LblValid" Grid.Row="5" Margin="0,4,0,4" TextWrapping="Wrap" FontWeight="SemiBold"/>
      <WrapPanel Grid.Row="6" Margin="0,4,0,4">
        <Button x:Name="F_BtnSave"     Content="Opslaan"          Style="{StaticResource BtnGreen}"/>
        <Button x:Name="F_BtnValidate" Content="Regel valideren"  Style="{StaticResource BtnBlue}"/>
        <Button x:Name="F_BtnUsage"    Content="Gebruik tonen"    Style="{StaticResource BtnPurple}"
                ToolTip="Toont welke policies/apps dit filter gebruiken (op basis van de geladen tabbladen)"/>
        <Button x:Name="F_BtnDelete"   Content="Filter verwijderen" Style="{StaticResource BtnRed}"/>
      </WrapPanel>
      <TextBox x:Name="F_TxtUsage" Grid.Row="7" IsReadOnly="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto"
               Background="#FAFAFA" Foreground="#374957"/>
    </Grid>
  </Border>
</Grid>
'@

function Initialize-FilterTab {
    $script:FT = @{ Table = $null; CurrentId = $null; PropCache = @{}; Props = @() }
    foreach ($n in 'F_BtnLoad', 'F_BtnNew', 'F_TxtFilter', 'F_LblCount', 'F_Grid', 'F_Editor', 'F_LblTitle', 'F_TxtName',
                   'F_TxtDesc', 'F_CmbPlatform', 'F_CmbJoin', 'F_CmbProp', 'F_CmbOp', 'F_CmbVal', 'F_BtnAddRule',
                   'F_TxtRule', 'F_LblValid', 'F_BtnSave', 'F_BtnValidate', 'F_BtnUsage', 'F_BtnDelete', 'F_TxtUsage') {
        Set-Variable -Scope Script -Name $n -Value $script:Window.FindName($n)
    }
    foreach ($p in $script:FilterPlatforms) {
        $it = New-Object System.Windows.Controls.ComboBoxItem
        $it.Content = $p.Label; $it.Tag = $p.Value
        [void]$script:F_CmbPlatform.Items.Add($it)
    }
    [void]$script:F_CmbJoin.Items.Add('and'); [void]$script:F_CmbJoin.Items.Add('or')
    $script:F_CmbJoin.SelectedIndex = 0

    $script:F_BtnLoad.Add_Click({ Invoke-LoadFilterTab })
    $script:F_BtnNew.Add_Click({ Start-NewFilter })
    $script:F_TxtFilter.Add_TextChanged({ Update-FilterTabView })
    $script:F_Grid.Add_SelectionChanged({
        if ($_.OriginalSource -ne $this) { return }
        $rv = $script:F_Grid.SelectedItem
        if ($rv) { Show-FilterInEditor ([string]$rv.Row['Id']) }
    })
    $script:F_CmbPlatform.Add_SelectionChanged({ if ($_.OriginalSource -eq $this) { Update-FilterProps } })
    $script:F_CmbProp.Add_SelectionChanged({ if ($_.OriginalSource -eq $this) { Update-FilterOps } })
    $script:F_BtnAddRule.Add_Click({ Add-FilterRuleClause })
    $script:F_TxtRule.Add_TextChanged({ $script:F_LblValid.Text = '' })
    $script:F_BtnSave.Add_Click({ Save-FilterFromEditor })
    $script:F_BtnValidate.Add_Click({ Test-FilterRuleFromEditor | Out-Null })
    $script:F_BtnUsage.Add_Click({ Show-FilterUsage })
    $script:F_BtnDelete.Add_Click({ Remove-FilterFromEditor })
}

function Get-FilterUsageMap {
    # filterId -> lijst met "Policy/App: naam -> groep (include/exclude)" uit de geladen tabbladen
    $map = @{}
    foreach ($c in $script:Tabs.Values) {
        $kind = $script:TabDefs[$c.Prefix].Header
        foreach ($d in $c.Data.Values) {
            foreach ($e in $d.Include) {
                if (-not $e.FilterId -or $e.FilterType -eq 'none') { continue }
                if (-not $map.ContainsKey($e.FilterId)) { $map[$e.FilterId] = New-Object System.Collections.ArrayList }
                [void]$map[$e.FilterId].Add("$kind`: $($d.Item.Name)  ->  $($e.Name) (filtermodus $($e.FilterType))")
            }
        }
    }
    return $map
}

function Test-TabsLoaded {
    foreach ($c in $script:Tabs.Values) { if (-not $c.Table) { return $false } }
    return $true
}

function Build-FilterTable {
    $usage = Get-FilterUsageMap
    $all = Test-TabsLoaded
    $t = New-Table @('Id', 'Naam', 'Platform', 'Type', 'Regel', 'Gebruik')
    $t.PrimaryKey = [System.Data.DataColumn[]]@($t.Columns['Id'])
    foreach ($f in $script:Filters.Values) {
        $n = 0
        if ($usage.ContainsKey([string]$f.id)) { $n = $usage[[string]$f.id].Count }
        $u = if ($n -gt 0) { [string]$n } elseif ($all) { '0' } else { '?' }
        $type = if ($f.assignmentFilterManagementType -eq 'apps') { 'Apps' } else { 'Apparaten' }
        $rule = ([string]$f.rule) -replace '\s+', ' '
        [void]$t.Rows.Add([string]$f.id, [string]$f.displayName, (Get-FilterPlatformLabel $f.platform), $type, $rule, $u)
    }
    $t.DefaultView.Sort = 'Naam ASC'
    $script:FT.Table = $t
    $script:F_Grid.ItemsSource = $t.DefaultView
    Update-FilterTabView
}

function Update-FilterTabView {
    if (-not $script:FT.Table) { return }
    $f = $script:F_TxtFilter.Text.Trim()
    if ($f) {
        $lit = ConvertTo-LikeLiteral $f
        $script:FT.Table.DefaultView.RowFilter = "Naam LIKE '*$lit*' OR Platform LIKE '*$lit*' OR Regel LIKE '*$lit*'"
    }
    else { $script:FT.Table.DefaultView.RowFilter = '' }
    $txt = "$($script:FT.Table.DefaultView.Count) filters"
    if (-not (Test-TabsLoaded)) { $txt += "   (Gebruik '?' = laad eerst alles via Assignments overview)" }
    $script:F_LblCount.Text = $txt
}

function Invoke-LoadFilterTab {
    param([string]$SelectId)
    Enter-Busy "Filters ophalen..."
    try {
        Get-AssignmentFilters | Out-Null
        Update-AllFilterCombos
        Build-FilterTable
        Set-Status "$($script:Filters.Count) filters geladen" "success"
        Write-Log "$($script:Filters.Count) assignment filter(s) geladen" "success"
        # Namen in de policy/app-lijsten bijwerken
        foreach ($c in $script:Tabs.Values) { foreach ($k in @($c.Data.Keys)) { Update-GridRow $c $k } }
    }
    catch {
        Set-Status "Filters ophalen mislukt: $($_.Exception.Message)" "error"
        return
    }
    finally { Exit-Busy }
    if ($SelectId) {
        foreach ($rv in $script:FT.Table.DefaultView) {
            if ([string]$rv.Row['Id'] -eq $SelectId) { $script:F_Grid.SelectedItem = $rv; $script:F_Grid.ScrollIntoView($rv); break }
        }
    }
    else { Start-NewFilter -Disabled }
}

function Set-ComboByTag {
    param($Cmb, [string]$Tag)
    foreach ($it in $Cmb.Items) {
        if ($it -is [System.Windows.Controls.ComboBoxItem] -and [string]$it.Tag -eq $Tag) { $Cmb.SelectedItem = $it; return $true }
    }
    return $false
}

function Start-NewFilter {
    param([switch]$Disabled)
    $script:FT.CurrentId = $null
    $script:F_Grid.UnselectAll()
    $script:F_Editor.IsEnabled = -not $Disabled
    $script:F_LblTitle.Text = if ($Disabled) { 'Selecteer of maak een filter' } else { 'Nieuw filter' }
    $script:F_TxtName.Text = ''; $script:F_TxtDesc.Text = ''; $script:F_TxtRule.Text = ''
    $script:F_LblValid.Text = ''; $script:F_TxtUsage.Text = ''
    $script:F_CmbPlatform.IsEnabled = $true
    $script:F_BtnDelete.IsEnabled = $false
    $script:F_BtnUsage.IsEnabled = $false
    if (-not $script:F_CmbPlatform.SelectedItem) { $script:F_CmbPlatform.SelectedIndex = 0 }
    if (-not $Disabled) { [void]$script:F_TxtName.Focus() }
}

function Show-FilterInEditor {
    param([string]$Id)
    $f = $script:Filters[$Id]
    if (-not $f) { return }
    $script:FT.CurrentId = $Id
    $script:F_Editor.IsEnabled = $true
    $script:F_LblTitle.Text = [string]$f.displayName
    $script:F_TxtName.Text = [string]$f.displayName
    $script:F_TxtDesc.Text = [string]$f.description
    [void](Set-ComboByTag $script:F_CmbPlatform ([string]$f.platform))
    $script:F_CmbPlatform.IsEnabled = $false
    $script:F_TxtRule.Text = [string]$f.rule
    $script:F_LblValid.Text = ''
    $script:F_BtnDelete.IsEnabled = $true
    $script:F_BtnUsage.IsEnabled = $true
    $script:F_TxtUsage.Text = ''
}

function Get-EditorFilterPlatform {
    if ($script:F_CmbPlatform.SelectedItem) { return [string]$script:F_CmbPlatform.SelectedItem.Tag }
    return 'windows10AndLater'
}

function Get-FilterMgmtType {
    param([string]$Platform)
    if ($Platform -like '*MobileApplicationManagement') { return 'apps' }
    return 'devices'
}

function Update-FilterProps {
    # Ondersteunde eigenschappen per platform ophalen (gecachet), met terugval
    $platform = Get-EditorFilterPlatform
    if (-not $script:FT.PropCache.ContainsKey($platform)) {
        $props = @()
        try {
            $r = Invoke-Graph -Uri "$script:GraphBeta/deviceManagement/assignmentFilters/getPlatformSupportedProperties(platform='$platform')" -Quiet
            $props = @($r.value | Where-Object { $_ -and $_.name })
        }
        catch { $props = @() }
        if ($props.Count -eq 0) {
            $props = @($script:FilterFallbackProps | ForEach-Object {
                @{ name = $_; dataType = 'String'; supportedOperators = @('equals', 'notEquals', 'startsWith', 'contains', 'in', 'notIn'); supportedValues = @() }
            })
        }
        $script:FT.PropCache[$platform] = $props
    }
    $script:FT.Props = $script:FT.PropCache[$platform]
    $script:F_CmbProp.Items.Clear()
    foreach ($p in @($script:FT.Props | Sort-Object { [string]$_.name })) { [void]$script:F_CmbProp.Items.Add([string]$p.name) }
    if ($script:F_CmbProp.Items.Count -gt 0) { $script:F_CmbProp.SelectedIndex = 0 }
}

function Update-FilterOps {
    $name = [string]$script:F_CmbProp.SelectedItem
    $p = $script:FT.Props | Where-Object { [string]$_.name -eq $name } | Select-Object -First 1
    $script:F_CmbOp.Items.Clear()
    $script:F_CmbVal.Items.Clear()
    $script:F_CmbVal.Text = ''
    if (-not $p) { return }
    foreach ($o in @($p.supportedOperators)) {
        if ($script:FilterOperators.Contains([string]$o)) { [void]$script:F_CmbOp.Items.Add([string]$o) }
    }
    if ($script:F_CmbOp.Items.Count -eq 0) { foreach ($o in 'equals', 'notEquals', 'startsWith', 'contains') { [void]$script:F_CmbOp.Items.Add($o) } }
    $script:F_CmbOp.SelectedIndex = 0
    foreach ($v in @($p.supportedValues)) { if ($v) { [void]$script:F_CmbVal.Items.Add([string]$v) } }
}

function Add-FilterRuleClause {
    $name = [string]$script:F_CmbProp.SelectedItem
    $op   = [string]$script:F_CmbOp.SelectedItem
    $val  = $script:F_CmbVal.Text.Trim()
    if (-not $name -or -not $op) { return }
    if (-not $val) { Show-Msg "Vul een waarde in." "Regelbouwer" | Out-Null; return }
    $p = $script:FT.Props | Where-Object { [string]$_.name -eq $name } | Select-Object -First 1
    $prop = if ($name.Contains('.')) { $name } else { "device.$name" }
    $isText = -not ([string]$p.dataType -match 'bool|int|long|double|decimal')
    $q = { param($x) if ($isText) { '"' + ($x -replace '"', '\"') + '"' } else { $x } }
    if ($op -in 'in', 'notIn') {
        $vals = @($val -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ } | ForEach-Object { & $q $_ })
        $valTxt = '[' + ($vals -join ', ') + ']'
    }
    else { $valTxt = & $q $val }
    $clause = "($prop $($script:FilterOperators[$op]) $valTxt)"
    $cur = $script:F_TxtRule.Text.Trim()
    $script:F_TxtRule.Text = if ($cur) { "$cur $([string]$script:F_CmbJoin.SelectedItem) $clause" } else { $clause }
}

function Test-FilterRuleFromEditor {
    $rule = $script:F_TxtRule.Text.Trim()
    if (-not $rule) { $script:F_LblValid.Text = 'Regel is leeg.'; $script:F_LblValid.Foreground = New-Brush '#D64545'; return $false }
    $platform = Get-EditorFilterPlatform
    $body = @{ deviceAndAppManagementAssignmentFilter = @{
        '@odata.type' = '#microsoft.graph.deviceAndAppManagementAssignmentFilter'
        displayName = $(if ($script:F_TxtName.Text.Trim()) { $script:F_TxtName.Text.Trim() } else { 'validatie' })
        platform = $platform; rule = $rule; assignmentFilterManagementType = (Get-FilterMgmtType $platform)
    } }
    try {
        $r = Invoke-Graph -Uri "$script:GraphBeta/deviceManagement/assignmentFilters/validateFilter" -Method POST -Body $body
        $ok = $r.isValidRule
        if ($null -eq $ok -and $r.value) { $ok = $r.value.isValidRule }
        if ($ok) {
            $script:F_LblValid.Text = 'Regel is geldig.'; $script:F_LblValid.Foreground = New-Brush '#1F8A65'
            return $true
        }
        $script:F_LblValid.Text = 'Regel is NIET geldig.'; $script:F_LblValid.Foreground = New-Brush '#D64545'
        return $false
    }
    catch {
        $script:F_LblValid.Text = "Validatie mislukt: $($_.Exception.Message)"; $script:F_LblValid.Foreground = New-Brush '#D64545'
        return $false
    }
}

function Save-FilterFromEditor {
    $name = $script:F_TxtName.Text.Trim()
    $rule = $script:F_TxtRule.Text.Trim()
    if (-not $name -or -not $rule) { Show-Msg "Naam en regel zijn verplicht." "Filter opslaan" "OK" "Warning" | Out-Null; return }
    if (-not (Test-FilterRuleFromEditor)) {
        if ((Show-Msg "De regel lijkt niet geldig. Toch opslaan?" "Filter opslaan" "YesNo" "Warning") -ne 'Yes') { return }
    }
    $platform = Get-EditorFilterPlatform
    $id = $script:FT.CurrentId
    try {
        if ($id) {
            Invoke-Graph -Uri "$script:GraphBeta/deviceManagement/assignmentFilters/$id" -Method PATCH -Body @{
                displayName = $name; description = $script:F_TxtDesc.Text.Trim(); rule = $rule
            } | Out-Null
            Write-Log "Filter '$name' bijgewerkt" "success"
        }
        else {
            $r = Invoke-Graph -Uri "$script:GraphBeta/deviceManagement/assignmentFilters" -Method POST -Body @{
                '@odata.type' = '#microsoft.graph.deviceAndAppManagementAssignmentFilter'
                displayName = $name; description = $script:F_TxtDesc.Text.Trim(); platform = $platform; rule = $rule
                assignmentFilterManagementType = (Get-FilterMgmtType $platform); roleScopeTags = @('0')
            }
            $id = [string]$r.id
            Write-Log "Filter '$name' aangemaakt (id $id)" "success"
        }
    }
    catch {
        Show-Msg "Opslaan mislukt:`n$($_.Exception.Message)" "Fout" "OK" "Error" | Out-Null
        return
    }
    Invoke-LoadFilterTab -SelectId $id
}

function Show-FilterUsage {
    $id = $script:FT.CurrentId
    if (-not $id) { return }
    $usage = Get-FilterUsageMap
    $lines = New-Object System.Collections.ArrayList
    if ($usage.ContainsKey($id)) { foreach ($l in ($usage[$id] | Sort-Object)) { [void]$lines.Add($l) } }
    $txt = if ($lines.Count -gt 0) { "Gebruikt in $($lines.Count) toewijzing(en):`r`n" + (@($lines) -join "`r`n") }
           else { "Niet gevonden in de geladen policies/apps." }
    if (-not (Test-TabsLoaded)) { $txt += "`r`n`r`nLet op: niet alle tabbladen zijn geladen (Policies en Apps), dus dit overzicht kan onvolledig zijn." }
    $script:F_TxtUsage.Text = $txt
}

function Remove-FilterFromEditor {
    $id = $script:FT.CurrentId
    if (-not $id) { return }
    $f = $script:Filters[$id]
    $usage = Get-FilterUsageMap
    $n = 0; if ($usage.ContainsKey($id)) { $n = $usage[$id].Count }
    $warn = if ($n -gt 0) { "`n`nLET OP: dit filter wordt nog gebruikt in $n toewijzing(en); Intune weigert dan het verwijderen. Haal het eerst weg bij die toewijzingen." } else { '' }
    if ((Show-Msg "Filter '$($f.displayName)' definitief verwijderen?$warn" "Filter verwijderen" "YesNo" "Warning") -ne 'Yes') { return }
    try {
        Invoke-Graph -Uri "$script:GraphBeta/deviceManagement/assignmentFilters/$id" -Method DELETE | Out-Null
        Write-Log "Filter '$($f.displayName)' verwijderd" "success"
    }
    catch {
        Show-Msg "Verwijderen mislukt:`n$($_.Exception.Message)" "Fout" "OK" "Error" | Out-Null
        return
    }
    Invoke-LoadFilterTab
}

#endregion

#region --- App-upload (versleutelen + Azure Storage) ---

function Read-IntuneWinInfo {
    # Leest Detection.xml uit een .intunewin (gemaakt met IntuneWinAppUtil)
    param([string]$Path)
    $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $det = $zip.Entries | Where-Object { $_.FullName -like '*Metadata/Detection.xml' } | Select-Object -First 1
        if (-not $det) { throw "Geen Detection.xml gevonden. Is dit een .intunewin gemaakt met IntuneWinAppUtil?" }
        $sr = New-Object System.IO.StreamReader($det.Open())
        try { [xml]$x = $sr.ReadToEnd() } finally { $sr.Dispose() }
        return $x.ApplicationInfo
    }
    finally { $zip.Dispose() }
}

function Export-IntuneWinContent {
    # Haalt het (al versleutelde) pakket uit de .intunewin
    param([string]$Path, [string]$FileName, [string]$Destination)
    $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $e = $zip.Entries | Where-Object { $_.FullName -like "*Contents/$FileName" } | Select-Object -First 1
        if (-not $e) { throw "Versleuteld pakket '$FileName' niet gevonden in de .intunewin." }
        [System.IO.Compression.ZipFileExtensions]::ExtractToFile($e, $Destination, $true)
    }
    finally { $zip.Dispose() }
}

function Protect-LobFile {
    # Versleutelt een LOB-bestand zoals Intune verwacht: [HMAC 32][IV 16][AES-256-CBC data]
    param([string]$Source, [string]$Target)
    $aes = [System.Security.Cryptography.Aes]::Create()
    $aes.KeySize = 256
    $aes.GenerateKey(); $aes.GenerateIV()
    $hmac = New-Object System.Security.Cryptography.HMACSHA256
    $out = [System.IO.File]::Open($Target, [System.IO.FileMode]::Create, [System.IO.FileAccess]::ReadWrite)
    try {
        $out.Write((New-Object byte[] 32), 0, 32)
        $out.Write($aes.IV, 0, $aes.IV.Length)
        $cs = New-Object System.Security.Cryptography.CryptoStream($out, $aes.CreateEncryptor(), [System.Security.Cryptography.CryptoStreamMode]::Write)
        $in = [System.IO.File]::OpenRead($Source)
        try { $in.CopyTo($cs) } finally { $in.Dispose() }
        $cs.FlushFinalBlock()
        [void]$out.Seek(32, [System.IO.SeekOrigin]::Begin)
        $mac = $hmac.ComputeHash($out)
        [void]$out.Seek(0, [System.IO.SeekOrigin]::Begin)
        $out.Write($mac, 0, $mac.Length)
        $out.Flush()
    }
    finally { $out.Dispose() }
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $fs = [System.IO.File]::OpenRead($Source)
    try { $digest = $sha.ComputeHash($fs) } finally { $fs.Dispose() }
    return @{
        encryptionKey        = [Convert]::ToBase64String($aes.Key)
        macKey               = [Convert]::ToBase64String($hmac.Key)
        initializationVector = [Convert]::ToBase64String($aes.IV)
        mac                  = [Convert]::ToBase64String($mac)
        profileIdentifier    = 'ProfileVersion1'
        fileDigest           = [Convert]::ToBase64String($digest)
        fileDigestAlgorithm  = 'SHA256'
    }
}

function Get-MsiProperties {
    param([string]$Path)
    $props = @{}
    $installer = New-Object -ComObject WindowsInstaller.Installer
    $db = $null; $view = $null
    try {
        $db = $installer.GetType().InvokeMember('OpenDatabase', 'InvokeMethod', $null, $installer, @($Path, 0))
        $view = $db.GetType().InvokeMember('OpenView', 'InvokeMethod', $null, $db, @('SELECT Property, Value FROM Property'))
        [void]$view.GetType().InvokeMember('Execute', 'InvokeMethod', $null, $view, $null)
        while ($true) {
            $rec = $view.GetType().InvokeMember('Fetch', 'InvokeMethod', $null, $view, $null)
            if (-not $rec) { break }
            $k = $rec.GetType().InvokeMember('StringData', 'GetProperty', $null, $rec, 1)
            $v = $rec.GetType().InvokeMember('StringData', 'GetProperty', $null, $rec, 2)
            $props[$k] = $v
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($rec)
        }
        [void]$view.GetType().InvokeMember('Close', 'InvokeMethod', $null, $view, $null)
    }
    finally {
        foreach ($o in @($view, $db, $installer)) { if ($o) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) } }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
    return $props
}

function Get-IpaInfo {
    # Probeert bundle-id en versies uit Info.plist van een .ipa te lezen (alleen XML-plist)
    param([string]$Path)
    $r = @{}
    $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $e = $zip.Entries | Where-Object { $_.FullName -match '^Payload/[^/]+\.app/Info\.plist$' } | Select-Object -First 1
        if (-not $e) { return $r }
        $sr = New-Object System.IO.StreamReader($e.Open())
        try { $txt = $sr.ReadToEnd() } finally { $sr.Dispose() }
        if (-not $txt.TrimStart().StartsWith('<')) { return $r }   # binaire plist: handmatig invullen
        [xml]$x = $txt
        $keys = @($x.plist.dict.ChildNodes)
        for ($i = 0; $i -lt $keys.Count - 1; $i++) {
            if ($keys[$i].Name -eq 'key') { $r[$keys[$i].InnerText] = $keys[$i + 1].InnerText }
        }
    }
    catch { }
    finally { $zip.Dispose() }
    return $r
}

function Wait-ContentFileState {
    param([string]$Uri, [string]$State, [int]$TimeoutMinutes = 15)
    $deadline = (Get-Date).AddMinutes($TimeoutMinutes)
    while ($true) {
        $f = Invoke-Graph -Uri $Uri -Quiet
        $s = [string]$f.uploadState
        if ($s -eq "${State}Success") { return $f }
        if ($s -like '*Failed' -or $s -like '*TimedOut') { throw "Intune meldt uploadstatus '$s'" }
        if ((Get-Date) -gt $deadline) { throw "Time-out bij wachten op '$State' (laatste status: $s)" }
        for ($j = 0; $j -lt 4; $j++) { Start-Sleep -Milliseconds 500; Update-UI }
    }
}

function Send-ToAzureBlob {
    # Uploadt in blokken van 6 MB naar de SAS-URI; vernieuwt de URI na 7 minuten
    param([string]$SasUri, [string]$Path, [string]$FileUri)
    $chunk = 6MB
    $fs = [System.IO.File]::OpenRead($Path)
    $ids = New-Object System.Collections.ArrayList
    $total = [double]$fs.Length; $sent = 0; $i = 0
    $renewAt = (Get-Date).AddMinutes(7)
    $oldPref = $ProgressPreference; $ProgressPreference = 'SilentlyContinue'
    try {
        $buf = New-Object byte[] $chunk
        while (($read = $fs.Read($buf, 0, $chunk)) -gt 0) {
            if ((Get-Date) -gt $renewAt) {
                Invoke-Graph -Uri "$FileUri/renewUpload" -Method POST -Body @{} | Out-Null
                $SasUri = (Wait-ContentFileState -Uri $FileUri -State 'azureStorageUriRenewal').azureStorageUri
                $renewAt = (Get-Date).AddMinutes(7)
            }
            $id = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes($i.ToString('000000')))
            [void]$ids.Add($id)
            if ($read -eq $chunk) { $body = $buf } else { $body = New-Object byte[] $read; [Array]::Copy($buf, $body, $read) }
            $uri = "$SasUri&comp=block&blockid=$([Uri]::EscapeDataString($id))"
            $try = 0
            while ($true) {
                try {
                    Invoke-WebRequest -Uri $uri -Method Put -Headers @{ 'x-ms-blob-type' = 'BlockBlob' } -Body $body `
                        -ContentType 'application/octet-stream' -UseBasicParsing | Out-Null
                    break
                }
                catch {
                    $try++
                    if ($try -ge 3) { throw "Blok $i uploaden mislukt: $($_.Exception.Message)" }
                    Start-Sleep -Seconds 2
                }
            }
            $sent += $read; $i++
            Set-Status ("Uploaden {0:N0}%  ({1:N1} van {2:N1} MB)" -f (100 * $sent / $total), ($sent / 1MB), ($total / 1MB))
        }
        $xml = '<?xml version="1.0" encoding="utf-8"?><BlockList>' + ((@($ids) | ForEach-Object { "<Latest>$_</Latest>" }) -join '') + '</BlockList>'
        Invoke-WebRequest -Uri "$SasUri&comp=blocklist" -Method Put -Body $xml -ContentType 'application/xml' -UseBasicParsing | Out-Null
    }
    finally {
        $fs.Dispose()
        $ProgressPreference = $oldPref
    }
}

function Send-AppContent {
    # Volledige content-flow: contentVersion > file > Azure upload > commit > committedContentVersion
    param([string]$AppId, [string]$ODataType, [string]$EncryptedPath, [string]$FileName, [long]$Size,
          $EncryptionInfo, [string]$Manifest = $null)
    $base = "$script:GraphBeta/deviceAppManagement/mobileApps/$AppId/microsoft.graph.$ODataType"
    Set-Status "Contentversie aanmaken..."
    $cv = Invoke-Graph -Uri "$base/contentVersions" -Method POST -Body @{}
    $encSize = (Get-Item -LiteralPath $EncryptedPath).Length
    $fileBody = @{
        '@odata.type' = '#microsoft.graph.mobileAppContentFile'
        name = $FileName; size = $Size; sizeEncrypted = $encSize; isDependency = $false
        manifest = $(if ($Manifest) { $Manifest } else { $null })
    }
    $file = Invoke-Graph -Uri "$base/contentVersions/$($cv.id)/files" -Method POST -Body $fileBody
    $fileUri = "$base/contentVersions/$($cv.id)/files/$($file.id)"
    Set-Status "Wachten op opslaglocatie van Intune..."
    $f = Wait-ContentFileState -Uri $fileUri -State 'azureStorageUriRequest'
    Send-ToAzureBlob -SasUri $f.azureStorageUri -Path $EncryptedPath -FileUri $fileUri
    Set-Status "Bestand vastleggen (commit)..."
    Invoke-Graph -Uri "$fileUri/commit" -Method POST -Body @{ fileEncryptionInfo = $EncryptionInfo } | Out-Null
    Wait-ContentFileState -Uri $fileUri -State 'commitFile' | Out-Null
    Invoke-Graph -Uri "$script:GraphBeta/deviceAppManagement/mobileApps/$AppId" -Method PATCH -Body @{
        '@odata.type' = "#microsoft.graph.$ODataType"; committedContentVersion = [string]$cv.id
    } | Out-Null
}

function New-IosManifest {
    param([string]$BundleId, [string]$Version, [string]$Title)
    $esc = { param($s) [System.Security.SecurityElement]::Escape([string]$s) }
    $xml = '<?xml version="1.0" encoding="UTF-8"?><!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">' +
           '<plist version="1.0"><dict><key>items</key><array><dict><key>assets</key><array><dict><key>kind</key><string>software-package</string>' +
           '<key>url</key><string>{UrlPlaceHolder}</string></dict></array><key>metadata</key><dict>' +
           '<key>AppRestrictionPolicyTemplate</key><string>http://management.microsoft.com/PolicyTemplates/AppRestrictions/iOS/v1</string>' +
           '<key>AppRestrictionTechnology</key><string>Windows Intune Application Restrictions Technology</string>' +
           "<key>bundle-identifier</key><string>$(& $esc $BundleId)</string><key>bundle-version</key><string>$(& $esc $Version)</string>" +
           "<key>kind</key><string>software</string><key>subtitle</key><string>LaunchMeSubtitle</string><key>title</key><string>$(& $esc $Title)</string>" +
           '</dict></dict></array></dict></plist>'
    return [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($xml))
}

function New-MsiManifest {
    param($Props)
    $ctx = switch ([string]$Props['ALLUSERS']) { '1' { 'System' } '2' { 'Any' } default { 'User' } }
    $machine = if ($ctx -eq 'User') { 'false' } else { 'true' }
    $user    = if ($ctx -eq 'System') { 'false' } else { 'true' }
    $xml = "<MobileMsiData MsiExecutionContext=`"$ctx`" MsiRequiresReboot=`"false`" MsiUpgradeCode=`"$($Props['UpgradeCode'])`" " +
           "MsiIsMachineInstall=`"$machine`" MsiIsUserInstall=`"$user`" MsiIncludesServices=`"false`" " +
           "MsiContainsSystemRegistryKeys=`"false`" MsiContainsSystemFolders=`"false`"></MobileMsiData>"
    return [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($xml))
}

$script:IconFileFilter = 'Afbeeldingen (*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.ico)|*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.ico'

function Read-AppIcon {
    # Leest een afbeelding als app-logo voor Intune (largeIcon). PNG/JPG blijven
    # zoals ze zijn; andere formaten en grote afbeeldingen (> 1024 px of > 1 MB)
    # worden omgezet naar PNG van maximaal 512 px.
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "Logo '$Path' bestaat niet" }
    $bytes = [System.IO.File]::ReadAllBytes($Path)
    $ms = New-Object System.IO.MemoryStream(, $bytes)
    try {
        $dec = [System.Windows.Media.Imaging.BitmapDecoder]::Create($ms, [System.Windows.Media.Imaging.BitmapCreateOptions]::PreservePixelFormat,
                                                                     [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad)
    }
    catch { throw "'$([System.IO.Path]::GetFileName($Path))' is geen geldige afbeelding" }
    finally { $ms.Dispose() }
    $frame = $dec.Frames | Sort-Object { $_.PixelWidth } -Descending | Select-Object -First 1
    $ext = [System.IO.Path]::GetExtension($Path).ToLower()
    $max = [Math]::Max($frame.PixelWidth, $frame.PixelHeight)
    if ($ext -in '.png', '.jpg', '.jpeg' -and $max -le 1024 -and $bytes.Length -le 1MB) {
        $type = if ($ext -eq '.png') { 'image/png' } else { 'image/jpeg' }
        return @{ Type = $type; Base64 = [Convert]::ToBase64String($bytes); Source = $Path }
    }
    $src = $frame
    if ($max -gt 512) {
        $scale = 512.0 / $max
        $src = New-Object System.Windows.Media.Imaging.TransformedBitmap($frame, (New-Object System.Windows.Media.ScaleTransform($scale, $scale)))
    }
    $enc = New-Object System.Windows.Media.Imaging.PngBitmapEncoder
    $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($src))
    $out = New-Object System.IO.MemoryStream
    $enc.Save($out)
    $b64 = [Convert]::ToBase64String($out.ToArray())
    $out.Dispose()
    return @{ Type = 'image/png'; Base64 = $b64; Source = $Path }
}

function ConvertTo-IconImage {
    # Base64 -> ImageSource voor een voorbeeldweergave
    param([string]$Base64)
    if (-not $Base64) { return $null }
    try {
        $ms = New-Object System.IO.MemoryStream(, [Convert]::FromBase64String($Base64))
        $bi = New-Object System.Windows.Media.Imaging.BitmapImage
        $bi.BeginInit(); $bi.CacheOption = 'OnLoad'; $bi.StreamSource = $ms; $bi.DecodePixelWidth = 128; $bi.EndInit()
        $bi.Freeze(); $ms.Dispose()
        return $bi
    }
    catch { return $null }
}

function Select-IconFile {
    param($Owner)
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Filter = "$script:IconFileFilter|Alle bestanden (*.*)|*.*"
    $dlg.Title = 'Logo kiezen'
    if (-not $dlg.ShowDialog($Owner)) { return $null }
    return $dlg.FileName
}

function New-IconPayload {
    param($Icon)
    return @{ '@odata.type' = '#microsoft.graph.mimeContent'; type = $Icon.Type; value = $Icon.Base64 }
}

#endregion

#region --- App toevoegen / bewerken ---

$script:AddAppXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="App toevoegen" Width="920" Height="820" MinWidth="720" MinHeight="520" WindowStartupLocation="CenterOwner"
        ShowInTaskbar="False" Background="White" FontFamily="Segoe UI" FontSize="12">
  <Window.Resources>
{{STYLES}}
  </Window.Resources>
  <Grid Margin="14">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>
    <WrapPanel>
      <TextBlock Text="Platform:" FontWeight="SemiBold" VerticalAlignment="Center" Margin="0,0,8,6"/>
      <ComboBox x:Name="AA_CmbPlatform" Width="160" Margin="0,0,18,6"/>
      <TextBlock Text="App-type:" FontWeight="SemiBold" VerticalAlignment="Center" Margin="0,0,8,6"/>
      <ComboBox x:Name="AA_CmbType" Width="380" Margin="0,0,0,6"/>
    </WrapPanel>
    <TextBlock x:Name="AA_LblInfo" Grid.Row="1" TextWrapping="Wrap" Foreground="#374957" Margin="0,4,0,8"/>
    <Border x:Name="AA_SearchPanel" Grid.Row="2" Visibility="Collapsed" Background="#EAF4FB" BorderBrush="#C9E1F2"
            BorderThickness="1" CornerRadius="4" Padding="10,8,10,8" Margin="0,0,0,8">
      <StackPanel>
        <TextBlock x:Name="AA_LblSearch" FontWeight="SemiBold" Margin="0,0,0,6"/>
        <DockPanel Margin="0,0,0,6">
          <Button x:Name="AA_BtnSearch" DockPanel.Dock="Right" Content="Zoeken" Style="{StaticResource BtnBlue}" Margin="8,0,0,0"/>
          <TextBox x:Name="AA_TxtSearch" Height="28" VerticalContentAlignment="Center"/>
        </DockPanel>
        <ListBox x:Name="AA_LstSearch" Height="130"/>
      </StackPanel>
    </Border>
    <ScrollViewer Grid.Row="3" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
      <Grid x:Name="AA_Form" Margin="0,0,10,0"/>
    </ScrollViewer>
    <TextBlock x:Name="AA_LblProgress" Grid.Row="4" Foreground="#1A6FAB" FontWeight="SemiBold" TextWrapping="Wrap" Margin="0,8,0,0"/>
    <StackPanel Grid.Row="5" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,10,0,0">
      <Button x:Name="AA_BtnOk" Content="App aanmaken" Style="{StaticResource BtnGreen}" MinWidth="120"/>
      <Button x:Name="AA_BtnCancel" Content="Annuleren" Style="{StaticResource BtnGray}" IsCancel="True" MinWidth="90" Margin="0,0,0,6"/>
    </StackPanel>
  </Grid>
</Window>
'@

$script:EditAppXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="App bewerken" Width="820" Height="830" MinWidth="600" MinHeight="500" WindowStartupLocation="CenterOwner"
        ShowInTaskbar="False" Background="White" FontFamily="Segoe UI" FontSize="12">
  <Window.Resources>
{{STYLES}}
  </Window.Resources>
  <Grid Margin="14">
    <Grid.ColumnDefinitions><ColumnDefinition Width="150"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>
    <TextBlock x:Name="EA_LblTitle" Grid.ColumnSpan="2" FontSize="15" FontWeight="SemiBold" TextWrapping="Wrap" Margin="0,0,0,10"/>
    <TextBlock Grid.Row="1" Text="Naam *" VerticalAlignment="Center" Margin="0,0,0,6"/>
    <TextBox x:Name="EA_TxtName" Grid.Row="1" Grid.Column="1" Height="28" VerticalContentAlignment="Center" Margin="0,0,0,6"/>
    <TextBlock Grid.Row="2" Text="Beschrijving *" Margin="0,4,0,6"/>
    <TextBox x:Name="EA_TxtDesc" Grid.Row="2" Grid.Column="1" Height="80" AcceptsReturn="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" Margin="0,0,0,6"/>
    <TextBlock Grid.Row="3" Text="Uitgever *" VerticalAlignment="Center" Margin="0,0,0,6"/>
    <TextBox x:Name="EA_TxtPublisher" Grid.Row="3" Grid.Column="1" Height="28" VerticalContentAlignment="Center" Margin="0,0,0,6"/>
    <TextBlock Grid.Row="4" Text="Info-URL" VerticalAlignment="Center" Margin="0,0,0,6"/>
    <TextBox x:Name="EA_TxtInfoUrl" Grid.Row="4" Grid.Column="1" Height="28" VerticalContentAlignment="Center" Margin="0,0,0,6"/>
    <TextBlock Grid.Row="5" Text="Privacy-URL" VerticalAlignment="Center" Margin="0,0,0,6"/>
    <TextBox x:Name="EA_TxtPrivacyUrl" Grid.Row="5" Grid.Column="1" Height="28" VerticalContentAlignment="Center" Margin="0,0,0,6"/>
    <TextBlock Grid.Row="6" Text="Ontwikkelaar" VerticalAlignment="Center" Margin="0,0,0,6"/>
    <TextBox x:Name="EA_TxtDeveloper" Grid.Row="6" Grid.Column="1" Height="28" VerticalContentAlignment="Center" Margin="0,0,0,6"/>
    <TextBlock Grid.Row="7" Text="Eigenaar" VerticalAlignment="Center" Margin="0,0,0,6"/>
    <TextBox x:Name="EA_TxtOwner" Grid.Row="7" Grid.Column="1" Height="28" VerticalContentAlignment="Center" Margin="0,0,0,6"/>
    <TextBlock Grid.Row="8" Text="Notities" Margin="0,4,0,6"/>
    <TextBox x:Name="EA_TxtNotes" Grid.Row="8" Grid.Column="1" Height="56" AcceptsReturn="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" Margin="0,0,0,6"/>
    <CheckBox x:Name="EA_ChkFeatured" Grid.Row="9" Grid.Column="1" Content="Uitgelicht in de Company Portal" Margin="0,2,0,8"/>
    <TextBlock Grid.Row="10" Text="Logo" VerticalAlignment="Center" Margin="0,0,0,6"/>
    <StackPanel Grid.Row="10" Grid.Column="1" Orientation="Horizontal" Margin="0,0,0,8">
      <Border Width="64" Height="64" BorderBrush="#C9E1F2" BorderThickness="1" Background="#F6F9FC" CornerRadius="4" Margin="0,0,10,0">
        <Image x:Name="EA_ImgIcon" Stretch="Uniform" Margin="4"/>
      </Border>
      <Button x:Name="EA_BtnIcon" Content="Logo wijzigen..." Style="{StaticResource BtnBlue}" VerticalAlignment="Center"/>
      <TextBlock x:Name="EA_LblIcon" VerticalAlignment="Center" Foreground="#5B6573" Margin="6,0,0,6"/>
    </StackPanel>
    <TextBlock Grid.Row="11" Grid.ColumnSpan="2" Text="Alle eigenschappen (alleen lezen):" Foreground="#374957" Margin="0,4,0,4"/>
    <TextBox x:Name="EA_TxtDetails" Grid.Row="12" Grid.ColumnSpan="2" IsReadOnly="True" FontFamily="Consolas" Background="#FAFAFA"
             VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto"/>
    <StackPanel Grid.Row="13" Grid.ColumnSpan="2" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,10,0,0">
      <Button x:Name="EA_BtnSave" Content="Opslaan" Style="{StaticResource BtnGreen}" MinWidth="100"/>
      <Button x:Name="EA_BtnClose" Content="Sluiten" Style="{StaticResource BtnGray}" IsCancel="True" MinWidth="90" Margin="0,0,0,6"/>
    </StackPanel>
  </Grid>
</Window>
'@

$script:OsWindows = @('v10_1607|Windows 10 1607 of later', 'v10_1809|Windows 10 1809 of later', 'v10_1903|Windows 10 1903 of later',
                      'v10_2004|Windows 10 2004 of later', 'v10_21H1|Windows 10 21H1 of later')
$script:OsIos     = @('v12_0|iOS 12.0', 'v13_0|iOS 13.0', 'v14_0|iOS 14.0', 'v15_0|iOS 15.0', 'v16_0|iOS 16.0',
                      'v17_0|iOS 17.0', 'v18_0|iOS 18.0', 'v26_0|iOS 26.0')
$script:OsAndroid = @('v8_0|Android 8.0', 'v9_0|Android 9.0', 'v10_0|Android 10', 'v11_0|Android 11', 'v12_0|Android 12',
                      'v13_0|Android 13', 'v14_0|Android 14', 'v15_0|Android 15')
$script:OsMac     = @('v11_0|macOS 11', 'v12_0|macOS 12', 'v13_0|macOS 13', 'v14_0|macOS 14', 'v15_0|macOS 15', 'v26_0|macOS 26')
$script:OfficeApps = @('access|Access', 'bing|Bing (Microsoft Search)', 'excel|Excel', 'groove|OneDrive (Groove)', 'infoPath|InfoPath',
                       'lync|Skype for Business', 'oneDrive|OneDrive', 'oneNote|OneNote', 'outlook|Outlook', 'powerPoint|PowerPoint',
                       'publisher|Publisher', 'sharePointDesigner|SharePoint Designer', 'teams|Teams', 'visio|Visio', 'word|Word')

function New-AppField {
    param([string]$Key, [string]$Label, [string]$Type = 'text', $Default = '', [string[]]$Options = @(),
          [switch]$Required, [string]$Hint = '', [string]$ShowKey = '', [string[]]$ShowIn = @(), [string]$FileFilter = '')
    return [pscustomobject]@{
        Key = $Key; Label = $Label; Type = $Type; Default = $Default; Options = $Options; Required = [bool]$Required
        Hint = $Hint; ShowKey = $ShowKey; ShowIn = $ShowIn; FileFilter = $FileFilter
    }
}

function Get-BaseAppFields {
    param([string]$Name = '', [string]$Publisher = '', [string]$Desc = '')
    return @(
        (New-AppField 'displayName' 'Naam' -Default $Name -Required)
        (New-AppField 'description' 'Beschrijving' 'multi' -Default $Desc -Hint 'Leeg = de naam wordt als beschrijving gebruikt')
        (New-AppField 'publisher' 'Uitgever' -Default $Publisher -Required)
    )
}

function Get-ExtraAppFields {
    return @(
        (New-AppField 'informationUrl' 'Info-URL')
        (New-AppField 'privacyInformationUrl' 'Privacy-URL')
        (New-AppField 'notes' 'Notities' 'multi')
        (New-AppField 'isFeatured' 'Uitgelicht in de Company Portal' 'check' $false)
        (New-AppField 'logo' 'Logo' 'icon' -Hint 'PNG of JPG (andere formaten worden omgezet). Wordt getoond in de Company Portal.')
    )
}

function New-MinOs {
    param([string]$ODataType, [string]$Key)
    $h = @{ '@odata.type' = "#microsoft.graph.$ODataType" }
    $h[$Key] = $true
    return $h
}

function Get-IncludedMacApps {
    param($V)
    $list = New-Object System.Collections.ArrayList
    [void]$list.Add(@{ '@odata.type' = '#microsoft.graph.macOSIncludedApp'; bundleId = $V.primaryBundleId.Trim(); bundleVersion = $V.primaryBundleVersion.Trim() })
    foreach ($line in ([string]$V.includedApps -split "`r?`n")) {
        $p = @($line.Split(';') | ForEach-Object { $_.Trim() })
        if ($p[0] -and $p[0] -ne $V.primaryBundleId.Trim()) {
            $ver = if ($p.Count -gt 1) { $p[1] } else { '' }
            [void]$list.Add(@{ '@odata.type' = '#microsoft.graph.macOSIncludedApp'; bundleId = $p[0]; bundleVersion = $ver })
        }
    }
    return $list.ToArray()
}

function Get-AppDefinitions {
    $defs = New-Object System.Collections.ArrayList
    $add = { param($h) [void]$defs.Add([pscustomobject]$h) }
    $webInfo = 'Een snelkoppeling naar een website in de Company Portal.'

    # ---------- Windows ----------
    & $add @{
        Id = 'win32'; Platform = 'Windows'; Label = 'Windows app (Win32) - .intunewin'; OData = 'win32LobApp'; Upload = 'intunewin'; Search = $null
        Info = 'Kies een .intunewin (gemaakt met IntuneWinAppUtil). Naam, opdrachtregels en (bij MSI) detectie worden zoveel mogelijk automatisch ingevuld.'
        Fields = @(
            (New-AppField 'file' 'Pakket (.intunewin)' 'file' -Required -FileFilter 'Intune-pakket (*.intunewin)|*.intunewin')
        ) + (Get-BaseAppFields) + @(
            (New-AppField 'displayVersion' 'Versie')
            (New-AppField 'installCmd' 'Installatieopdracht' -Required)
            (New-AppField 'uninstallCmd' 'Verwijderopdracht' -Required)
            (New-AppField 'runAs' 'Installeren als' 'combo' 'system' @('system|Systeem', 'user|Gebruiker'))
            (New-AppField 'restart' 'Herstartgedrag' 'combo' 'basedOnReturnCode' @('basedOnReturnCode|Op basis van returncode', 'allow|Herstart toestaan', 'suppress|Geen herstart', 'force|Altijd herstarten'))
            (New-AppField 'maxRun' 'Max. installatieduur (min)' 'number' '60')
            (New-AppField 'arch' 'Architectuur' 'combo' 'all' @('all|Alle (x86 en x64)', 'x64|Alleen x64', 'x86|Alleen x86', 'arm64|Alleen ARM64', 'x64,arm64|x64 en ARM64'))
            (New-AppField 'minOs' 'Minimaal besturingssysteem' 'combo' 'v10_1607' $script:OsWindows)
            (New-AppField 'allowUninstall' 'Verwijderen via Company Portal toestaan (bij Available)' 'check' $true)
            (New-AppField 'detType' 'Detectieregel' 'combo' 'file' @('msi|MSI-productcode', 'file|Bestand of map bestaat', 'registry|Register', 'script|PowerShell-script'))
            (New-AppField 'detMsiCode' 'MSI-productcode' -Required -ShowKey 'detType' -ShowIn @('msi') -Hint '{xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx}')
            (New-AppField 'detPath' 'Map' -Required -ShowKey 'detType' -ShowIn @('file') -Hint 'bv. C:\Program Files\Contoso')
            (New-AppField 'detFile' 'Bestand of map' -Required -ShowKey 'detType' -ShowIn @('file') -Hint 'bv. contoso.exe')
            (New-AppField 'detRegKey' 'Registersleutel' -Required -ShowKey 'detType' -ShowIn @('registry') -Hint 'bv. HKEY_LOCAL_MACHINE\SOFTWARE\Contoso')
            (New-AppField 'detRegName' 'Waardenaam' -ShowKey 'detType' -ShowIn @('registry') -Hint 'Leeg = alleen controleren of de sleutel bestaat')
            (New-AppField 'detRegValue' 'Waarde moet gelijk zijn aan' -ShowKey 'detType' -ShowIn @('registry') -Hint 'Leeg = alleen controleren of de waarde bestaat')
            (New-AppField 'det32' '32-bits pad/register op 64-bits systemen' 'check' $false -ShowKey 'detType' -ShowIn @('file', 'registry'))
            (New-AppField 'detScript' 'Detectiescript (.ps1)' 'file' -Required -ShowKey 'detType' -ShowIn @('script') -FileFilter 'PowerShell (*.ps1)|*.ps1')
        ) + (Get-ExtraAppFields)
        OnFile = {
            param($path)
            $i = Read-IntuneWinInfo $path
            $script:AA_State.IntuneWin = $i
            $setup = [string]$i.SetupFile
            Set-AppFieldValue 'displayName' ([System.IO.Path]::GetFileNameWithoutExtension($setup)) -OnlyIfEmpty
            if ($i.MsiInfo -and [string]$i.MsiInfo.MsiProductCode) {
                $code = [string]$i.MsiInfo.MsiProductCode
                Set-AppFieldValue 'installCmd' "msiexec /i `"$setup`" /qn"
                Set-AppFieldValue 'uninstallCmd' "msiexec /x `"$code`" /qn"
                Set-AppFieldValue 'detType' 'msi'
                Set-AppFieldValue 'detMsiCode' $code
                Set-AppFieldValue 'displayVersion' ([string]$i.MsiInfo.MsiProductVersion)
                if ([string]$i.MsiInfo.MsiPublisher) { Set-AppFieldValue 'publisher' ([string]$i.MsiInfo.MsiPublisher) -OnlyIfEmpty }
            }
            elseif ($setup -like '*.ps1') {
                Set-AppFieldValue 'installCmd' "powershell.exe -ExecutionPolicy Bypass -NoProfile -File `".\$setup`""
            }
            else { Set-AppFieldValue 'installCmd' "`"$setup`"" }
        }
        Build = {
            param($v)
            $i = $script:AA_State.IntuneWin
            if (-not $i) { throw "Kies eerst een geldig .intunewin-bestand." }
            $c32 = [bool]$v.det32
            switch ($v.detType) {
                'msi' {
                    $det = @{ '@odata.type' = '#microsoft.graph.win32LobAppProductCodeDetection'
                              productCode = $v.detMsiCode.Trim(); productVersionOperator = 'notConfigured'; productVersion = $null }
                }
                'file' {
                    $det = @{ '@odata.type' = '#microsoft.graph.win32LobAppFileSystemDetection'
                              path = $v.detPath.Trim(); fileOrFolderName = $v.detFile.Trim(); check32BitOn64System = $c32
                              detectionType = 'exists'; operator = 'notConfigured'; detectionValue = $null }
                }
                'registry' {
                    $det = @{ '@odata.type' = '#microsoft.graph.win32LobAppRegistryDetection'
                              keyPath = $v.detRegKey.Trim(); check32BitOn64System = $c32
                              valueName = $(if ($v.detRegName.Trim()) { $v.detRegName.Trim() } else { $null })
                              detectionType = 'exists'; operator = 'notConfigured'; detectionValue = $null }
                    if ($v.detRegValue.Trim()) {
                        $det.detectionType = 'string'; $det.operator = 'equal'; $det.detectionValue = $v.detRegValue.Trim()
                    }
                }
                'script' {
                    $det = @{ '@odata.type' = '#microsoft.graph.win32LobAppPowerShellScriptDetection'
                              scriptContent = [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($v.detScript))
                              enforceSignatureCheck = $false; runAs32Bit = $false }
                }
            }
            $maxRun = 60; [void][int]::TryParse([string]$v.maxRun, [ref]$maxRun)
            $rc = foreach ($p in @(@(0, 'success'), @(1707, 'success'), @(3010, 'softReboot'), @(1641, 'hardReboot'), @(1618, 'retry'))) {
                @{ '@odata.type' = '#microsoft.graph.win32LobAppReturnCode'; returnCode = $p[0]; type = $p[1] }
            }
            $b = @{
                fileName = [string]$i.FileName; setupFilePath = [string]$i.SetupFile
                installCommandLine = $v.installCmd.Trim(); uninstallCommandLine = $v.uninstallCmd.Trim()
                installExperience = @{ '@odata.type' = '#microsoft.graph.win32LobAppInstallExperience'
                                       runAsAccount = $v.runAs; deviceRestartBehavior = $v.restart; maxRunTimeInMinutes = $maxRun }
                returnCodes = @($rc)
                detectionRules = @($det)
                minimumSupportedOperatingSystem = (New-MinOs 'windowsMinimumOperatingSystem' $v.minOs)
                allowAvailableUninstall = [bool]$v.allowUninstall
            }
            if ($v.displayVersion.Trim()) { $b.displayVersion = $v.displayVersion.Trim() }
            if ($v.arch -eq 'all') { $b.applicableArchitectures = 'x86,x64' } else { $b.allowedArchitectures = $v.arch }
            if ($i.MsiInfo -and [string]$i.MsiInfo.MsiProductCode) {
                $m = $i.MsiInfo
                $pt = switch ([string]$m.MsiExecutionContext) { 'System' { 'perMachine' } 'User' { 'perUser' } default { 'dualPurpose' } }
                $b.msiInformation = @{
                    '@odata.type' = '#microsoft.graph.win32LobAppMsiInformation'
                    productCode = [string]$m.MsiProductCode; productVersion = [string]$m.MsiProductVersion
                    upgradeCode = [string]$m.MsiUpgradeCode; requiresReboot = ([string]$m.MsiRequiresReboot -eq 'true')
                    packageType = $pt; productName = $v.displayName.Trim(); publisher = [string]$m.MsiPublisher
                }
            }
            return $b
        }
    }

    & $add @{
        Id = 'msi'; Platform = 'Windows'; Label = 'Windows MSI (LOB) - .msi'; OData = 'windowsMobileMSI'; Upload = 'lob'; Search = $null
        Info = 'Een losse .msi. Productcode, versie, naam en uitgever worden uit de MSI gelezen. Voor installers met extra bestanden of scripts: gebruik Win32 (.intunewin).'
        Fields = @(
            (New-AppField 'file' 'Bestand (.msi)' 'file' -Required -FileFilter 'Windows Installer (*.msi)|*.msi')
        ) + (Get-BaseAppFields) + @(
            (New-AppField 'productCode' 'Productcode' -Required)
            (New-AppField 'productVersion' 'Productversie' -Required)
            (New-AppField 'commandLine' 'Extra opdrachtregelargumenten' -Hint 'Optioneel, bv. TRANSFORMS=... (Intune installeert al stil)')
            (New-AppField 'ignoreVersionDetection' 'Versie negeren bij detectie (app werkt zichzelf bij)' 'check' $false)
        ) + (Get-ExtraAppFields)
        OnFile = {
            param($path)
            $p = Get-MsiProperties $path
            $script:AA_State.Msi = $p
            Set-AppFieldValue 'displayName' ([string]$p['ProductName']) -OnlyIfEmpty
            Set-AppFieldValue 'publisher' ([string]$p['Manufacturer']) -OnlyIfEmpty
            Set-AppFieldValue 'productCode' ([string]$p['ProductCode'])
            Set-AppFieldValue 'productVersion' ([string]$p['ProductVersion'])
        }
        Build = {
            param($v)
            return @{
                fileName = [System.IO.Path]::GetFileName($v.file); commandLine = $v.commandLine.Trim()
                productCode = $v.productCode.Trim(); productVersion = $v.productVersion.Trim(); identityVersion = $v.productVersion.Trim()
                ignoreVersionDetection = [bool]$v.ignoreVersionDetection
            }
        }
        Manifest = {
            param($v)
            $p = $script:AA_State.Msi
            if (-not $p) { $p = @{ ALLUSERS = '1'; UpgradeCode = '' } }
            return (New-MsiManifest $p)
        }
    }

    & $add @{
        Id = 'winget'; Platform = 'Windows'; Label = 'Microsoft Store-app (nieuw, WinGet)'; OData = 'winGetApp'; Upload = $null; Search = 'winget'
        Info = 'Zoek de app in de Microsoft Store en kies een resultaat; de pakket-ID wordt dan ingevuld. Intune houdt Store-apps zelf up-to-date.'
        Fields = @(
            (New-AppField 'packageIdentifier' 'Store pakket-ID' -Required -Hint 'bv. 9WZDNCRFJ3PZ (Company Portal)')
        ) + (Get-BaseAppFields) + @(
            (New-AppField 'runAs' 'Installatiegedrag' 'combo' 'user' @('user|Gebruiker', 'system|Systeem'))
        ) + (Get-ExtraAppFields)
        Build = {
            param($v)
            return @{
                packageIdentifier = $v.packageIdentifier.Trim()
                installExperience = @{ '@odata.type' = '#microsoft.graph.winGetAppInstallExperience'; runAsAccount = $v.runAs }
            }
        }
    }

    & $add @{
        Id = 'm365win'; Platform = 'Windows'; Label = 'Microsoft 365 Apps (Windows)'; OData = 'officeSuiteApp'; Upload = $null; Search = $null
        Info = 'Microsoft 365 Apps via de Office CDN. Vink de apps aan die NIET geinstalleerd moeten worden.'
        Fields = (Get-BaseAppFields 'Microsoft 365 Apps voor Windows' 'Microsoft' 'Microsoft 365 Apps voor Windows 10 en later') + @(
            (New-AppField 'arch' 'Architectuur' 'combo' 'x64' @('x64|64-bits', 'x86|32-bits'))
            (New-AppField 'channel' 'Updatekanaal' 'combo' 'monthlyEnterprise' @('current|Current Channel', 'monthlyEnterprise|Monthly Enterprise Channel', 'deferred|Semi-Annual Enterprise Channel', 'firstReleaseCurrent|Current Channel (Preview)'))
            (New-AppField 'excluded' 'Apps uitsluiten' 'checks' @('groove', 'infoPath', 'lync', 'sharePointDesigner', 'bing') $script:OfficeApps)
            (New-AppField 'addVisio' 'Visio toevoegen (licentie nodig)' 'check' $false)
            (New-AppField 'addProject' 'Project toevoegen (licentie nodig)' 'check' $false)
            (New-AppField 'locales' 'Talen' -Default 'nl-nl' -Hint 'Taalcodes gescheiden door komma, bv. nl-nl, en-us. Leeg = taal van Windows')
            (New-AppField 'shared' 'Gedeelde computeractivering' 'check' $false)
            (New-AppField 'removeOld' 'Oudere Office-versies (MSI) verwijderen' 'check' $true)
        ) + (Get-ExtraAppFields)
        Build = {
            param($v)
            $ex = @{ '@odata.type' = '#microsoft.graph.excludedApps' }
            foreach ($o in $script:OfficeApps) { $k = $o.Split('|')[0]; $ex[$k] = (@($v.excluded) -contains $k) }
            $ids = @('o365ProPlusRetail')
            if ($v.addVisio) { $ids += 'visioProRetail' }
            if ($v.addProject) { $ids += 'projectProRetail' }
            $loc = @([string]$v.locales -split '[,; ]+' | Where-Object { $_ })
            return @{
                productIds = $ids; excludedApps = $ex; updateChannel = $v.channel; officePlatformArchitecture = $v.arch
                localesToInstall = $loc; useSharedComputerActivation = [bool]$v.shared; autoAcceptEula = $true
                shouldUninstallOlderVersionsOfOffice = [bool]$v.removeOld; installProgressDisplayLevel = 'none'
            }
        }
    }

    & $add @{
        Id = 'edgewin'; Platform = 'Windows'; Label = 'Microsoft Edge (Windows)'; OData = 'windowsMicrosoftEdgeApp'; Upload = $null; Search = $null
        Info = 'Microsoft Edge voor Windows 10/11.'
        Fields = (Get-BaseAppFields 'Microsoft Edge voor Windows' 'Microsoft' 'Microsoft Edge voor Windows 10 en later') + @(
            (New-AppField 'channel' 'Kanaal' 'combo' 'stable' @('stable|Stable', 'beta|Beta', 'dev|Dev'))
        ) + (Get-ExtraAppFields)
        Build = { param($v) return @{ channel = $v.channel; displayLanguageLocale = $null } }
    }

    & $add @{
        Id = 'webwin'; Platform = 'Windows'; Label = 'Weblink (Windows)'; OData = 'windowsWebApp'; Upload = $null; Search = $null
        Info = $webInfo
        Fields = @((New-AppField 'appUrl' 'URL' -Required -Hint 'https://...')) + (Get-BaseAppFields) + (Get-ExtraAppFields)
        Build = { param($v) return @{ appUrl = $v.appUrl.Trim() } }
    }

    # ---------- iOS/iPadOS ----------
    & $add @{
        Id = 'iosstore'; Platform = 'iOS/iPadOS'; Label = 'App Store-app (iOS/iPadOS)'; OData = 'iosStoreApp'; Upload = $null; Search = 'itunes'
        Info = 'Zoek de app in de App Store en kies een resultaat; bundle-ID, URL, icoon en minimale iOS-versie worden ingevuld. (Voor gekochte apps via Apple Business Manager/VPP: die komen via de VPP-token vanzelf in de lijst.)'
        Fields = @(
            (New-AppField 'bundleId' 'Bundle-ID' -Required)
            (New-AppField 'appStoreUrl' 'App Store-URL' -Required)
        ) + (Get-BaseAppFields) + @(
            (New-AppField 'iPad' 'Geschikt voor iPad' 'check' $true)
            (New-AppField 'iPhone' 'Geschikt voor iPhone/iPod' 'check' $true)
            (New-AppField 'minOs' 'Minimale iOS-versie' 'combo' 'v15_0' $script:OsIos)
        ) + (Get-ExtraAppFields)
        Build = {
            param($v)
            return @{
                bundleId = $v.bundleId.Trim(); appStoreUrl = $v.appStoreUrl.Trim()
                applicableDeviceType = @{ '@odata.type' = '#microsoft.graph.iosDeviceType'; iPad = [bool]$v.iPad; iPhoneAndIPod = [bool]$v.iPhone }
                minimumSupportedOperatingSystem = (New-MinOs 'iosMinimumOperatingSystem' $v.minOs)
            }
        }
    }

    & $add @{
        Id = 'ioslob'; Platform = 'iOS/iPadOS'; Label = 'iOS/iPadOS LOB-app (.ipa)'; OData = 'iosLobApp'; Upload = 'lob'; Search = $null
        Info = 'Een ondertekende .ipa (enterprise/ad-hoc). Bundle-ID en versies worden uit Info.plist gelezen als die als XML is opgeslagen, anders vul je ze zelf in.'
        Fields = @(
            (New-AppField 'file' 'Bestand (.ipa)' 'file' -Required -FileFilter 'iOS-app (*.ipa)|*.ipa')
        ) + (Get-BaseAppFields) + @(
            (New-AppField 'bundleId' 'Bundle-ID' -Required)
            (New-AppField 'versionNumber' 'Versie (CFBundleShortVersionString)' -Required)
            (New-AppField 'buildNumber' 'Build (CFBundleVersion)' -Required)
            (New-AppField 'expiration' 'Verloopdatum profiel (jjjj-mm-dd)' -Required -Default ((Get-Date).AddYears(1).ToString('yyyy-MM-dd')))
            (New-AppField 'iPad' 'Geschikt voor iPad' 'check' $true)
            (New-AppField 'iPhone' 'Geschikt voor iPhone/iPod' 'check' $true)
            (New-AppField 'minOs' 'Minimale iOS-versie' 'combo' 'v15_0' $script:OsIos)
        ) + (Get-ExtraAppFields)
        OnFile = {
            param($path)
            $p = Get-IpaInfo $path
            if ($p.Count -eq 0) { Write-Log "Info.plist niet als XML leesbaar; vul bundle-ID en versies handmatig in" "warning"; return }
            Set-AppFieldValue 'bundleId' ([string]$p['CFBundleIdentifier'])
            Set-AppFieldValue 'versionNumber' ([string]$p['CFBundleShortVersionString'])
            Set-AppFieldValue 'buildNumber' ([string]$p['CFBundleVersion'])
            $n = if ($p['CFBundleDisplayName']) { $p['CFBundleDisplayName'] } else { $p['CFBundleName'] }
            Set-AppFieldValue 'displayName' ([string]$n) -OnlyIfEmpty
        }
        Build = {
            param($v)
            $exp = [datetime]::ParseExact($v.expiration.Trim(), 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
            return @{
                fileName = [System.IO.Path]::GetFileName($v.file); bundleId = $v.bundleId.Trim()
                versionNumber = $v.versionNumber.Trim(); buildNumber = $v.buildNumber.Trim()
                expirationDateTime = $exp.ToString('yyyy-MM-ddT00:00:00Z')
                applicableDeviceType = @{ '@odata.type' = '#microsoft.graph.iosDeviceType'; iPad = [bool]$v.iPad; iPhoneAndIPod = [bool]$v.iPhone }
                minimumSupportedOperatingSystem = (New-MinOs 'iosMinimumOperatingSystem' $v.minOs)
            }
        }
        Manifest = { param($v) return (New-IosManifest $v.bundleId.Trim() $v.buildNumber.Trim() $v.displayName.Trim()) }
    }

    & $add @{
        Id = 'webios'; Platform = 'iOS/iPadOS'; Label = 'Weblink (iOS/iPadOS)'; OData = 'webApp'; Upload = $null; Search = $null
        Info = $webInfo
        Fields = @((New-AppField 'appUrl' 'URL' -Required -Hint 'https://...')) + (Get-BaseAppFields) + @(
            (New-AppField 'useManagedBrowser' 'Openen in een beheerde browser (Edge)' 'check' $false)
        ) + (Get-ExtraAppFields)
        Build = { param($v) return @{ appUrl = $v.appUrl.Trim(); useManagedBrowser = [bool]$v.useManagedBrowser } }
    }

    # ---------- Android ----------
    $gpInfo = ' Managed Google Play-apps (Android Enterprise) keur je eenmalig goed via managed Google Play in de Intune-portal; daarna staan ze vanzelf in de lijst en wijs je ze hier toe.'
    & $add @{
        Id = 'androidstore'; Platform = 'Android'; Label = 'Android Store-app (device administrator)'; OData = 'androidStoreApp'; Upload = $null; Search = $null
        Info = 'Een Google Play-link voor Android device administrator.' + $gpInfo
        Fields = @(
            (New-AppField 'packageId' 'Package-ID' -Required -Hint 'bv. com.microsoft.teams')
            (New-AppField 'appStoreUrl' 'Play Store-URL' -Hint 'Leeg = wordt opgebouwd uit de package-ID')
        ) + (Get-BaseAppFields) + @(
            (New-AppField 'minOs' 'Minimale Android-versie' 'combo' 'v8_0' $script:OsAndroid)
        ) + (Get-ExtraAppFields)
        Build = {
            param($v)
            $pkg = $v.packageId.Trim()
            $url = if ($v.appStoreUrl.Trim()) { $v.appStoreUrl.Trim() } else { "https://play.google.com/store/apps/details?id=$pkg" }
            return @{ packageId = $pkg; appStoreUrl = $url; minimumSupportedOperatingSystem = (New-MinOs 'androidMinimumOperatingSystem' $v.minOs) }
        }
    }

    & $add @{
        Id = 'androidlob'; Platform = 'Android'; Label = 'Android LOB-app (.apk)'; OData = 'androidLobApp'; Upload = 'lob'; Search = $null
        Info = 'Een eigen .apk voor device administrator of AOSP. Package-ID en versies vul je zelf in (zie de app-ontwikkelaar of aapt).' + $gpInfo
        Fields = @(
            (New-AppField 'file' 'Bestand (.apk)' 'file' -Required -FileFilter 'Android-app (*.apk)|*.apk')
        ) + (Get-BaseAppFields) + @(
            (New-AppField 'packageId' 'Package-ID' -Required)
            (New-AppField 'versionName' 'Versienaam' -Required -Hint 'bv. 1.2.3')
            (New-AppField 'versionCode' 'Versiecode' -Required -Hint 'bv. 123')
            (New-AppField 'targeted' 'Platform' 'combo' 'androidDeviceAdministrator' @('androidDeviceAdministrator|Android device administrator', 'androidOpenSourceProject|Android (AOSP)'))
            (New-AppField 'minOs' 'Minimale Android-versie' 'combo' 'v8_0' $script:OsAndroid)
        ) + (Get-ExtraAppFields)
        Build = {
            param($v)
            return @{
                fileName = [System.IO.Path]::GetFileName($v.file); packageId = $v.packageId.Trim()
                versionName = $v.versionName.Trim(); versionCode = $v.versionCode.Trim(); targetedPlatforms = $v.targeted
                minimumSupportedOperatingSystem = (New-MinOs 'androidMinimumOperatingSystem' $v.minOs)
            }
        }
    }

    & $add @{
        Id = 'webandroid'; Platform = 'Android'; Label = 'Weblink (Android)'; OData = 'webApp'; Upload = $null; Search = $null
        Info = $webInfo
        Fields = @((New-AppField 'appUrl' 'URL' -Required -Hint 'https://...')) + (Get-BaseAppFields) + @(
            (New-AppField 'useManagedBrowser' 'Openen in een beheerde browser (Edge)' 'check' $false)
        ) + (Get-ExtraAppFields)
        Build = { param($v) return @{ appUrl = $v.appUrl.Trim(); useManagedBrowser = [bool]$v.useManagedBrowser } }
    }

    # ---------- macOS ----------
    foreach ($m in @(
        @{ Id = 'macpkg'; Label = 'macOS app (PKG) - .pkg'; OData = 'macOSPkgApp'; Ext = 'pkg'; Filter = 'macOS-pakket (*.pkg)|*.pkg' }
        @{ Id = 'macdmg'; Label = 'macOS app (DMG) - .dmg'; OData = 'macOSDmgApp'; Ext = 'dmg'; Filter = 'macOS-schijfkopie (*.dmg)|*.dmg' }
    )) {
        & $add @{
            Id = $m.Id; Platform = 'macOS'; Label = $m.Label; OData = $m.OData; Upload = 'lob'; Search = $null
            Info = "Een .$($m.Ext) met de app. Bundle-ID en versie van de hoofd-app (CFBundleIdentifier / CFBundleShortVersionString) gebruikt Intune voor detectie."
            Fields = @(
                (New-AppField 'file' "Bestand (.$($m.Ext))" 'file' -Required -FileFilter $m.Filter)
            ) + (Get-BaseAppFields) + @(
                (New-AppField 'primaryBundleId' 'Bundle-ID hoofd-app' -Required -Hint 'bv. com.contoso.app')
                (New-AppField 'primaryBundleVersion' 'Versie hoofd-app' -Required -Hint 'bv. 1.2.3')
                (New-AppField 'includedApps' 'Extra apps in het pakket' 'multi' -Hint 'Optioneel, een per regel: bundleId;versie')
                (New-AppField 'ignoreVersionDetection' 'Versie negeren bij detectie (app werkt zichzelf bij)' 'check' $false)
                (New-AppField 'minOs' 'Minimale macOS-versie' 'combo' 'v12_0' $script:OsMac)
            ) + (Get-ExtraAppFields)
            Build = {
                param($v)
                return @{
                    fileName = [System.IO.Path]::GetFileName($v.file)
                    primaryBundleId = $v.primaryBundleId.Trim(); primaryBundleVersion = $v.primaryBundleVersion.Trim()
                    includedApps = @(Get-IncludedMacApps $v); ignoreVersionDetection = [bool]$v.ignoreVersionDetection
                    minimumSupportedOperatingSystem = (New-MinOs 'macOSMinimumOperatingSystem' $v.minOs)
                }
            }
        }
    }

    & $add @{
        Id = 'edgemac'; Platform = 'macOS'; Label = 'Microsoft Edge (macOS)'; OData = 'macOSMicrosoftEdgeApp'; Upload = $null; Search = $null
        Info = 'Microsoft Edge voor macOS.'
        Fields = (Get-BaseAppFields 'Microsoft Edge voor macOS' 'Microsoft' 'Microsoft Edge voor macOS') + @(
            (New-AppField 'channel' 'Kanaal' 'combo' 'stable' @('stable|Stable', 'beta|Beta', 'dev|Dev'))
        ) + (Get-ExtraAppFields)
        Build = { param($v) return @{ channel = $v.channel } }
    }
    & $add @{
        Id = 'officemac'; Platform = 'macOS'; Label = 'Microsoft 365 Apps (macOS)'; OData = 'macOSOfficeSuiteApp'; Upload = $null; Search = $null
        Info = 'Word, Excel, PowerPoint, Outlook, OneNote, Teams en OneDrive voor macOS.'
        Fields = (Get-BaseAppFields 'Microsoft 365 Apps voor macOS' 'Microsoft' 'Microsoft 365 Apps voor macOS') + (Get-ExtraAppFields)
        Build = { param($v) return @{} }
    }
    & $add @{
        Id = 'defendermac'; Platform = 'macOS'; Label = 'Microsoft Defender for Endpoint (macOS)'; OData = 'macOSMicrosoftDefenderApp'; Upload = $null; Search = $null
        Info = 'Microsoft Defender voor macOS. Vergeet de bijbehorende configuratieprofielen (onboarding, systeemextensies, volledige schijftoegang) niet.'
        Fields = (Get-BaseAppFields 'Microsoft Defender voor macOS' 'Microsoft' 'Microsoft Defender for Endpoint voor macOS') + (Get-ExtraAppFields)
        Build = { param($v) return @{} }
    }
    & $add @{
        Id = 'webmac'; Platform = 'macOS'; Label = 'Weblink (macOS)'; OData = 'webApp'; Upload = $null; Search = $null
        Info = $webInfo
        Fields = @((New-AppField 'appUrl' 'URL' -Required -Hint 'https://...')) + (Get-BaseAppFields) + (Get-ExtraAppFields)
        Build = { param($v) return @{ appUrl = $v.appUrl.Trim(); useManagedBrowser = $false } }
    }

    return $defs.ToArray()
}

function Get-AppFieldValue {
    param([string]$Key)
    $c = $script:AA_Ctl[$Key]
    if (-not $c) { return $null }
    switch ($c.Spec.Type) {
        'check'  { return [bool]$c.Ctl.IsChecked }
        'combo'  { if ($c.Ctl.SelectedItem) { return [string]$c.Ctl.SelectedItem.Tag } return '' }
        'checks' { return @($c.Ctl.Children | Where-Object { $_.IsChecked } | ForEach-Object { [string]$_.Tag }) }
        'icon'   { if ($script:AA_State.Icon) { return [string]$script:AA_State.Icon.Source } return '' }
        default  { return [string]$c.Ctl.Text }
    }
}

function Set-AppFieldValue {
    param([string]$Key, $Value, [switch]$OnlyIfEmpty)
    $c = $script:AA_Ctl[$Key]
    if (-not $c) { return }
    switch ($c.Spec.Type) {
        'check'  { $c.Ctl.IsChecked = [bool]$Value }
        'combo'  { [void](Set-ComboByTag $c.Ctl ([string]$Value)) }
        'checks' { foreach ($cb in $c.Ctl.Children) { $cb.IsChecked = (@($Value) -contains [string]$cb.Tag) } }
        'icon'   { }
        default  {
            if ($OnlyIfEmpty -and $c.Ctl.Text.Trim()) { return }
            if ($null -ne $Value -and [string]$Value) { $c.Ctl.Text = [string]$Value }
        }
    }
}

function Test-AppFieldVisible {
    param([string]$Key)
    $c = $script:AA_Ctl[$Key]
    if (-not $c -or -not $c.Spec.ShowKey) { return $true }
    return (@($c.Spec.ShowIn) -contains [string](Get-AppFieldValue $c.Spec.ShowKey))
}

function Update-AppFormVisibility {
    foreach ($k in @($script:AA_Ctl.Keys)) {
        $vis = if (Test-AppFieldVisible $k) { 'Visible' } else { 'Collapsed' }
        foreach ($el in $script:AA_Ctl[$k].Els) { $el.Visibility = $vis }
    }
}

function Build-AppForm {
    param($Def)
    $script:AA_State = @{ Def = $Def; IntuneWin = $null; Msi = $null; Icon = $null; Search = @() }
    $script:AA_Ctl = [ordered]@{}
    $g = $script:AA_Form
    $g.Children.Clear(); $g.RowDefinitions.Clear(); $g.ColumnDefinitions.Clear()
    $c0 = New-Object System.Windows.Controls.ColumnDefinition; $c0.Width = New-Object System.Windows.GridLength(220)
    $c1 = New-Object System.Windows.Controls.ColumnDefinition
    $g.ColumnDefinitions.Add($c0); $g.ColumnDefinitions.Add($c1)

    $row = 0
    foreach ($f in $Def.Fields) {
        $rd = New-Object System.Windows.Controls.RowDefinition; $rd.Height = [System.Windows.GridLength]::Auto
        $g.RowDefinitions.Add($rd)

        $lbl = New-Object System.Windows.Controls.TextBlock
        $lbl.Text = if ($f.Type -eq 'check') { '' } elseif ($f.Required) { "$($f.Label) *" } else { $f.Label }
        $lbl.Margin = (New-Object System.Windows.Thickness(0, 6, 10, 6)); $lbl.TextWrapping = 'Wrap'
        $lbl.VerticalAlignment = if ($f.Type -in 'multi', 'checks') { 'Top' } else { 'Center' }

        $panel = New-Object System.Windows.Controls.StackPanel
        $panel.Margin = (New-Object System.Windows.Thickness(0, 3, 0, 3))
        switch ($f.Type) {
            'combo' {
                $ctl = New-Object System.Windows.Controls.ComboBox
                foreach ($o in $f.Options) {
                    $p = $o.Split('|', 2)
                    $it = New-Object System.Windows.Controls.ComboBoxItem
                    $it.Tag = $p[0]; $it.Content = $(if ($p.Count -gt 1) { $p[1] } else { $p[0] })
                    [void]$ctl.Items.Add($it)
                }
                $ctl.Add_SelectionChanged({ Update-AppFormVisibility })
                [void]$panel.Children.Add($ctl)
            }
            'check' {
                $ctl = New-Object System.Windows.Controls.CheckBox
                $ctl.Content = $f.Label; $ctl.Margin = (New-Object System.Windows.Thickness(0, 4, 0, 4))
                [void]$panel.Children.Add($ctl)
            }
            'checks' {
                $ctl = New-Object System.Windows.Controls.WrapPanel
                foreach ($o in $f.Options) {
                    $p = $o.Split('|', 2)
                    $cb = New-Object System.Windows.Controls.CheckBox
                    $cb.Tag = $p[0]; $cb.Content = $p[1]; $cb.Margin = (New-Object System.Windows.Thickness(0, 3, 14, 3)); $cb.Width = 170
                    [void]$ctl.Children.Add($cb)
                }
                [void]$panel.Children.Add($ctl)
            }
            'file' {
                $dock = New-Object System.Windows.Controls.DockPanel
                $btn = New-Object System.Windows.Controls.Button
                $btn.Content = 'Bladeren...'; $btn.Margin = (New-Object System.Windows.Thickness(8, 0, 0, 0))
                $btn.Style = $script:AA_Win.FindResource('BtnBlue')
                [System.Windows.Controls.DockPanel]::SetDock($btn, 'Right')
                $ctl = New-Object System.Windows.Controls.TextBox
                $ctl.Height = 28; $ctl.VerticalContentAlignment = 'Center'
                $btn.Tag = $f.Key
                $btn.Add_Click({ Invoke-AppFileBrowse ([string]$this.Tag) })
                [void]$dock.Children.Add($btn); [void]$dock.Children.Add($ctl)
                [void]$panel.Children.Add($dock)
            }
            'multi' {
                $ctl = New-Object System.Windows.Controls.TextBox
                $ctl.Height = 64; $ctl.AcceptsReturn = $true; $ctl.TextWrapping = 'Wrap'; $ctl.VerticalScrollBarVisibility = 'Auto'
                [void]$panel.Children.Add($ctl)
            }
            'icon' {
                $sp = New-Object System.Windows.Controls.StackPanel
                $sp.Orientation = 'Horizontal'
                $bd = New-Object System.Windows.Controls.Border
                $bd.Width = 64; $bd.Height = 64; $bd.BorderBrush = New-Brush '#C9E1F2'; $bd.BorderThickness = 1
                $bd.Background = New-Brush '#F6F9FC'; $bd.CornerRadius = 4; $bd.Margin = (New-Object System.Windows.Thickness(0, 0, 10, 0))
                $ctl = New-Object System.Windows.Controls.Image
                $ctl.Stretch = 'Uniform'; $ctl.Margin = (New-Object System.Windows.Thickness(4))
                $bd.Child = $ctl
                $b1 = New-Object System.Windows.Controls.Button
                $b1.Content = 'Logo kiezen...'; $b1.Style = $script:AA_Win.FindResource('BtnBlue'); $b1.VerticalAlignment = 'Center'
                $b1.Add_Click({ Invoke-AppIconBrowse })
                $b2 = New-Object System.Windows.Controls.Button
                $b2.Content = 'Geen logo'; $b2.Style = $script:AA_Win.FindResource('BtnGray'); $b2.VerticalAlignment = 'Center'
                $b2.Add_Click({ $script:AA_State.Icon = $null; Update-AppIconPreview })
                $lblI = New-Object System.Windows.Controls.TextBlock
                $lblI.VerticalAlignment = 'Center'; $lblI.Foreground = New-Brush '#5B6573'; $lblI.Margin = (New-Object System.Windows.Thickness(6, 0, 0, 6))
                $script:AA_IconLabel = $lblI
                [void]$sp.Children.Add($bd); [void]$sp.Children.Add($b1); [void]$sp.Children.Add($b2); [void]$sp.Children.Add($lblI)
                [void]$panel.Children.Add($sp)
            }
            default {
                $ctl = New-Object System.Windows.Controls.TextBox
                $ctl.Height = 28; $ctl.VerticalContentAlignment = 'Center'
                [void]$panel.Children.Add($ctl)
            }
        }
        if ($f.Hint) {
            $h = New-Object System.Windows.Controls.TextBlock
            $h.Text = $f.Hint; $h.Foreground = New-Brush '#5B6573'; $h.FontSize = 11; $h.TextWrapping = 'Wrap'; $h.Margin = (New-Object System.Windows.Thickness(2, 2, 0, 0))
            [void]$panel.Children.Add($h)
        }
        [System.Windows.Controls.Grid]::SetRow($lbl, $row); [System.Windows.Controls.Grid]::SetColumn($lbl, 0)
        [System.Windows.Controls.Grid]::SetRow($panel, $row); [System.Windows.Controls.Grid]::SetColumn($panel, 1)
        [void]$g.Children.Add($lbl); [void]$g.Children.Add($panel)
        $script:AA_Ctl[$f.Key] = @{ Spec = $f; Ctl = $ctl; Els = @($lbl, $panel) }
        $row++
    }
    foreach ($f in $Def.Fields) {
        if ($f.Type -eq 'checks') { Set-AppFieldValue $f.Key @($f.Default) }
        elseif ($null -ne $f.Default -and [string]$f.Default -ne '') { Set-AppFieldValue $f.Key $f.Default }
    }

    $script:AA_LblInfo.Text = $Def.Info
    $script:AA_LstSearch.Items.Clear()
    $script:AA_TxtSearch.Text = ''
    if ($Def.Search) {
        $script:AA_SearchPanel.Visibility = 'Visible'
        $script:AA_LblSearch.Text = if ($Def.Search -eq 'winget') { 'Zoeken in de Microsoft Store' } else { 'Zoeken in de App Store' }
    }
    else { $script:AA_SearchPanel.Visibility = 'Collapsed' }
    $script:AA_LblProgress.Text = ''
    Update-AppFormVisibility
    Update-AppIconPreview
}

function Invoke-AppFileBrowse {
    param([string]$Key)
    $c = $script:AA_Ctl[$Key]
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Filter = if ($c.Spec.FileFilter) { "$($c.Spec.FileFilter)|Alle bestanden (*.*)|*.*" } else { 'Alle bestanden (*.*)|*.*' }
    if (-not $dlg.ShowDialog($script:AA_Win)) { return }
    $c.Ctl.Text = $dlg.FileName
    $def = $script:AA_State.Def
    if ($Key -ne 'file') { return }
    Set-AppFieldValue 'displayName' ([System.IO.Path]::GetFileNameWithoutExtension($dlg.FileName)) -OnlyIfEmpty
    if ($def.OnFile) {
        $script:AA_Win.Cursor = [System.Windows.Input.Cursors]::Wait
        try { & $def.OnFile $dlg.FileName }
        catch {
            Show-Msg "Bestand kon niet gelezen worden:`n$($_.Exception.Message)" "Bestand" "OK" "Warning" -Owner $script:AA_Win | Out-Null
        }
        finally { $script:AA_Win.Cursor = $null; Update-AppFormVisibility }
    }
}

function Update-AppIconPreview {
    $c = $script:AA_Ctl['logo']
    if (-not $c) { return }
    $ic = $script:AA_State.Icon
    $c.Ctl.Source = if ($ic) { ConvertTo-IconImage $ic.Base64 } else { $null }
    if ($script:AA_IconLabel) {
        $script:AA_IconLabel.Text = if (-not $ic) { '(geen logo)' }
                                    elseif ($ic.Source) { [System.IO.Path]::GetFileName([string]$ic.Source) }
                                    else { 'uit de store' }
    }
}

function Invoke-AppIconBrowse {
    $f = Select-IconFile -Owner $script:AA_Win
    if (-not $f) { return }
    try { $script:AA_State.Icon = Read-AppIcon $f; Update-AppIconPreview }
    catch { Show-Msg "Logo kon niet gelezen worden:`n$($_.Exception.Message)" "Logo" "OK" "Warning" -Owner $script:AA_Win | Out-Null }
}

function Get-ClosestOsKey {
    # Kiest uit opties als 'v15_0|..' de hoogste versie <= de opgegeven versie
    param([string[]]$Options, [string]$Version)
    $target = $null
    try { $target = [version](($Version -split '\.')[0..1] -join '.') } catch { }
    if (-not $target) { try { $target = [version]"$(($Version -split '\.')[0]).0" } catch { return $Options[0].Split('|')[0] } }
    $best = $Options[0].Split('|')[0]
    foreach ($o in $Options) {
        $k = $o.Split('|')[0]
        try { $v = [version](($k.TrimStart('v') -replace '_', '.')) } catch { continue }
        if ($v -le $target) { $best = $k }
    }
    return $best
}

function Invoke-AppSearch {
    $def = $script:AA_State.Def
    $q = $script:AA_TxtSearch.Text.Trim()
    if ($q.Length -lt 2) { Show-Msg "Voer minimaal 2 tekens in." "Zoeken" -Owner $script:AA_Win | Out-Null; return }
    $script:AA_LstSearch.Items.Clear()
    $script:AA_State.Search = @()
    $script:AA_Win.Cursor = [System.Windows.Input.Cursors]::Wait
    try {
        if ($def.Search -eq 'winget') {
            $body = @{ Query = @{ KeyWord = $q; MatchType = 'Substring' } } | ConvertTo-Json -Depth 5
            $r = Invoke-RestMethod -Uri 'https://storeedgefd.dsx.mp.microsoft.com/v9.0/manifestSearch' -Method Post -Body $body `
                    -ContentType 'application/json' -UseBasicParsing
            $res = @($r.Data | Select-Object -First 50 | ForEach-Object {
                [pscustomobject]@{ Label = "$($_.PackageName)  -  $($_.Publisher)   [$($_.PackageIdentifier)]"; Data = $_ }
            })
        }
        else {
            $u = "https://itunes.apple.com/search?term=$([Uri]::EscapeDataString($q))&entity=software,iPadSoftware&country=nl&limit=40"
            $r = Invoke-RestMethod -Uri $u -UseBasicParsing
            $res = @($r.results | ForEach-Object {
                [pscustomobject]@{ Label = "$($_.trackName)  -  $($_.sellerName)   [$($_.bundleId)]"; Data = $_ }
            })
        }
        $script:AA_State.Search = $res
        foreach ($x in $res) { [void]$script:AA_LstSearch.Items.Add($x.Label) }
        if ($res.Count -eq 0) { [void]$script:AA_LstSearch.Items.Add('(geen resultaten)') }
    }
    catch {
        Show-Msg "Zoeken mislukt:`n$($_.Exception.Message)`n`nJe kunt de gegevens ook handmatig invullen." "Zoeken" "OK" "Warning" -Owner $script:AA_Win | Out-Null
    }
    finally { $script:AA_Win.Cursor = $null }
}

function Select-AppSearchResult {
    $idx = $script:AA_LstSearch.SelectedIndex
    if ($idx -lt 0 -or $idx -ge @($script:AA_State.Search).Count) { return }
    $d = $script:AA_State.Search[$idx].Data
    $def = $script:AA_State.Def
    $script:AA_Win.Cursor = [System.Windows.Input.Cursors]::Wait
    try {
        if ($def.Search -eq 'winget') {
            Set-AppFieldValue 'packageIdentifier' ([string]$d.PackageIdentifier)
            Set-AppFieldValue 'displayName' ([string]$d.PackageName)
            Set-AppFieldValue 'publisher' ([string]$d.Publisher)
            try {
                $m = Invoke-RestMethod -Uri "https://storeedgefd.dsx.mp.microsoft.com/v9.0/packageManifests/$([Uri]::EscapeDataString([string]$d.PackageIdentifier))" -UseBasicParsing
                $ver = @($m.Data.Versions)[-1]
                $loc = $ver.DefaultLocale
                $desc = if ($loc.ShortDescription) { $loc.ShortDescription } else { $loc.Description }
                if ($desc) { Set-AppFieldValue 'description' ([string]$desc) }
                if ($loc.PrivacyUrl) { Set-AppFieldValue 'privacyInformationUrl' ([string]$loc.PrivacyUrl) }
                if ($loc.PublisherUrl) { Set-AppFieldValue 'informationUrl' ([string]$loc.PublisherUrl) }
                $scope = [string](@($ver.Installers)[0].Scope)
                if ($scope -eq 'machine') { Set-AppFieldValue 'runAs' 'system' } elseif ($scope -eq 'user') { Set-AppFieldValue 'runAs' 'user' }
            }
            catch { Write-Log "Store-details niet opgehaald (pakket-ID is wel ingevuld): $($_.Exception.Message)" "warning" }
        }
        else {
            Set-AppFieldValue 'bundleId' ([string]$d.bundleId)
            Set-AppFieldValue 'appStoreUrl' (([string]$d.trackViewUrl) -replace '\?.*$', '')
            Set-AppFieldValue 'displayName' ([string]$d.trackName)
            Set-AppFieldValue 'publisher' ([string]$d.sellerName)
            $desc = [string]$d.description
            if ($desc.Length -gt 1500) { $desc = $desc.Substring(0, 1500) + '...' }
            Set-AppFieldValue 'description' $desc
            $dev = @($d.supportedDevices) -join ' '
            Set-AppFieldValue 'iPad' ($dev -match 'iPad')
            Set-AppFieldValue 'iPhone' ($dev -match 'iPhone')
            if ($d.minimumOsVersion) { Set-AppFieldValue 'minOs' (Get-ClosestOsKey $script:OsIos ([string]$d.minimumOsVersion)) }
            if ($d.sellerUrl) { Set-AppFieldValue 'informationUrl' ([string]$d.sellerUrl) }
            $art = if ($d.artworkUrl512) { [string]$d.artworkUrl512 } else { [string]$d.artworkUrl100 }
            $script:AA_State.Icon = $null
            if ($art) {
                try {
                    $resp = Invoke-WebRequest -Uri $art -UseBasicParsing
                    $type = if ($art -like '*.png') { 'image/png' } else { 'image/jpeg' }
                    $script:AA_State.Icon = @{ Type = $type; Base64 = [Convert]::ToBase64String($resp.Content); Source = '' }
                }
                catch { }
            }
            Update-AppIconPreview
        }
    }
    finally { $script:AA_Win.Cursor = $null }
}

function New-IntuneApp {
    # AutoCleanup: bij een mislukte upload de half aangemaakte app zonder vragen
    # verwijderen (bulk-import); anders wordt het eerst gevraagd.
    param($Def, $V, [switch]$AutoCleanup)
    $body = & $Def.Build $V
    $name = $V.displayName.Trim()
    $body['@odata.type'] = "#microsoft.graph.$($Def.OData)"
    $body['displayName'] = $name
    $body['description'] = if ($V.description.Trim()) { $V.description.Trim() } else { $name }
    $body['publisher']   = $V.publisher.Trim()
    foreach ($k in 'informationUrl', 'privacyInformationUrl', 'notes') {
        if ($V.Contains($k) -and ([string]$V[$k]).Trim()) { $body[$k] = ([string]$V[$k]).Trim() }
    }
    if ($V.Contains('isFeatured')) { $body['isFeatured'] = [bool]$V.isFeatured }
    if ($script:AA_State.Icon) {
        $body['largeIcon'] = New-IconPayload $script:AA_State.Icon
    }

    Set-Status "App '$name' aanmaken in Intune..."
    $app = Invoke-Graph -Uri "$script:GraphBeta/deviceAppManagement/mobileApps" -Method POST -Body $body
    Write-Log "App '$name' aangemaakt ($($Def.Label), id $($app.id))" "success"

    if ($Def.Upload) {
        $tmp = Join-Path ([System.IO.Path]::GetTempPath()) ("intune-upload-" + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $tmp -Force | Out-Null
        try {
            if ($Def.Upload -eq 'intunewin') {
                $i = $script:AA_State.IntuneWin
                $enc = Join-Path $tmp 'IntunePackage.intunewin'
                Set-Status "Pakket uitpakken..."
                Export-IntuneWinContent -Path $V.file -FileName ([string]$i.FileName) -Destination $enc
                $ei = $i.EncryptionInfo
                $encInfo = @{
                    encryptionKey = [string]$ei.EncryptionKey; macKey = [string]$ei.MacKey
                    initializationVector = [string]$ei.InitializationVector; mac = [string]$ei.Mac
                    profileIdentifier = 'ProfileVersion1'; fileDigest = [string]$ei.FileDigest
                    fileDigestAlgorithm = [string]$ei.FileDigestAlgorithm
                }
                Send-AppContent -AppId $app.id -ODataType $Def.OData -EncryptedPath $enc -FileName ([string]$i.FileName) `
                    -Size ([long]$i.UnencryptedContentSize) -EncryptionInfo $encInfo
            }
            else {
                $src = $V.file
                $enc = Join-Path $tmp 'encrypted.bin'
                Set-Status "Bestand versleutelen..."
                $encInfo = Protect-LobFile -Source $src -Target $enc
                $manifest = $null
                if ($Def.PSObject.Properties['Manifest'] -and $Def.Manifest) { $manifest = & $Def.Manifest $V }
                Send-AppContent -AppId $app.id -ODataType $Def.OData -EncryptedPath $enc -FileName ([System.IO.Path]::GetFileName($src)) `
                    -Size ((Get-Item -LiteralPath $src).Length) -EncryptionInfo $encInfo -Manifest $manifest
            }
            Write-Log "Bestand voor '$name' geupload en vastgelegd" "success"
        }
        catch {
            $err = $_.Exception.Message
            Write-Log "Upload voor '$name' mislukt: $err" "error"
            $a = 'Yes'
            if (-not $AutoCleanup) {
                $a = Show-Msg ("De app '$name' is aangemaakt, maar het uploaden van het bestand is mislukt:`n$err`n`n" +
                               "Zonder bestand is de app niet bruikbaar. De half aangemaakte app weer verwijderen?") "Upload mislukt" "YesNo" "Error" -Owner $script:AA_Win
            }
            if ($a -eq 'Yes') {
                try { Remove-App -Item ([pscustomobject]@{ Id = [string]$app.id }); Write-Log "Half aangemaakte app '$name' verwijderd" "info" } catch { }
            }
            throw "Upload mislukt: $err"
        }
        finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
    }
    return [pscustomobject]@{ Id = [string]$app.id; Name = $name }
}

function Invoke-CreateAppFromDialog {
    $def = $script:AA_State.Def
    if (-not $def) { return }
    $v = @{}
    $missing = New-Object System.Collections.ArrayList
    foreach ($k in @($script:AA_Ctl.Keys)) {
        $v[$k] = Get-AppFieldValue $k
        $spec = $script:AA_Ctl[$k].Spec
        if ($spec.Required -and (Test-AppFieldVisible $k) -and -not ([string]$v[$k]).Trim()) { [void]$missing.Add($spec.Label) }
    }
    if ($v.Contains('file') -and $v.file -and -not (Test-Path -LiteralPath $v.file)) { [void]$missing.Add('Bestand (bestaat niet)') }
    if ($missing.Count -gt 0) {
        Show-Msg "Vul de verplichte velden in:`n- $(@($missing) -join "`n- ")" "App toevoegen" "OK" "Warning" -Owner $script:AA_Win | Out-Null
        return
    }
    $script:AA_Win.IsEnabled = $false
    $script:AA_Win.Cursor = [System.Windows.Input.Cursors]::Wait
    try {
        $script:AA_Result = New-IntuneApp -Def $def -V $v
        Set-Status "App '$($script:AA_Result.Name)' toegevoegd" "success"
    }
    catch {
        Set-Status "App toevoegen mislukt" "error"
        Show-Msg "App toevoegen mislukt:`n$($_.Exception.Message)" "Fout" "OK" "Error" -Owner $script:AA_Win | Out-Null
    }
    finally {
        $script:AA_Win.IsEnabled = $true
        $script:AA_Win.Cursor = $null
    }
    if ($script:AA_Result) { $script:AA_Win.DialogResult = $true }
}

function Update-AppTypeList {
    $plat = [string]$script:AA_CmbPlatform.SelectedItem
    $script:AA_CmbType.Items.Clear()
    foreach ($d in @($script:AA_Defs | Where-Object { $_.Platform -eq $plat })) {
        $it = New-Object System.Windows.Controls.ComboBoxItem
        $it.Content = $d.Label; $it.Tag = $d.Id
        [void]$script:AA_CmbType.Items.Add($it)
    }
    $script:AA_CmbType.SelectedIndex = 0
}

function Show-AddAppDialog {
    $script:AA_Win = ConvertFrom-Xaml ($script:AddAppXaml.Replace('{{STYLES}}', $script:StylesXaml))
    $script:AA_Win.Owner = $script:Window
    foreach ($n in 'AA_CmbPlatform', 'AA_CmbType', 'AA_LblInfo', 'AA_SearchPanel', 'AA_LblSearch', 'AA_BtnSearch', 'AA_TxtSearch',
                   'AA_LstSearch', 'AA_Form', 'AA_LblProgress', 'AA_BtnOk') {
        Set-Variable -Scope Script -Name $n -Value $script:AA_Win.FindName($n)
    }
    $script:AA_Defs = Get-AppDefinitions
    $script:AA_Result = $null
    $script:AA_Ctl = [ordered]@{}
    foreach ($p in 'Windows', 'iOS/iPadOS', 'Android', 'macOS') { [void]$script:AA_CmbPlatform.Items.Add($p) }

    $script:AA_CmbPlatform.Add_SelectionChanged({ Update-AppTypeList })
    $script:AA_CmbType.Add_SelectionChanged({
        if (-not $script:AA_CmbType.SelectedItem) { return }
        $id = [string]$script:AA_CmbType.SelectedItem.Tag
        $d = $script:AA_Defs | Where-Object { $_.Id -eq $id } | Select-Object -First 1
        if ($d) { Build-AppForm $d }
    })
    $script:AA_BtnSearch.Add_Click({ Invoke-AppSearch })
    $script:AA_TxtSearch.Add_PreviewKeyDown({ if ($_.Key -eq 'Return') { Invoke-AppSearch; $_.Handled = $true } })
    $script:AA_LstSearch.Add_SelectionChanged({ Select-AppSearchResult })
    $script:AA_BtnOk.Add_Click({ Invoke-CreateAppFromDialog })

    $script:AA_CmbPlatform.SelectedIndex = 0
    [void]$script:AA_Win.ShowDialog()
    $res = $script:AA_Result
    $script:AA_Win = $null
    return $res
}

function Invoke-AddApp {
    param($Ctx)
    $res = Show-AddAppDialog
    if (-not $res) { return }
    Write-Log "App-lijst herladen; de nieuwe app '$($res.Name)' wordt geselecteerd zodat je hem direct kunt toewijzen" "info"
    [void](Invoke-LoadItems $Ctx)
    if ($Ctx.Table) {
        foreach ($rv in $Ctx.Table.DefaultView) {
            if ([string]$rv.Row['Key'] -eq $res.Id) { $Ctx.Grid.SelectedItem = $rv; $Ctx.Grid.ScrollIntoView($rv); break }
        }
    }
}

function Invoke-EditApp {
    param($Ctx, [string]$Key)
    if (-not $Key -or -not $Ctx.Data.ContainsKey($Key)) { return }
    $d = $Ctx.Data[$Key]
    Enter-Busy "App-gegevens ophalen..."
    try { $app = Invoke-Graph -Uri "$script:GraphBeta/deviceAppManagement/mobileApps/$($d.Item.Id)" }
    catch { Show-Msg "Ophalen mislukt:`n$($_.Exception.Message)" "Fout" "OK" "Error" | Out-Null; return }
    finally { Exit-Busy }
    Set-Status "App-gegevens geladen" "success"

    $script:EA_Win = ConvertFrom-Xaml ($script:EditAppXaml.Replace('{{STYLES}}', $script:StylesXaml))
    $script:EA_Win.Owner = $script:Window
    foreach ($n in 'EA_LblTitle', 'EA_TxtName', 'EA_TxtDesc', 'EA_TxtPublisher', 'EA_TxtInfoUrl', 'EA_TxtPrivacyUrl', 'EA_TxtDeveloper',
                   'EA_TxtOwner', 'EA_TxtNotes', 'EA_ChkFeatured', 'EA_TxtDetails', 'EA_BtnSave', 'EA_ImgIcon', 'EA_BtnIcon', 'EA_LblIcon') {
        Set-Variable -Scope Script -Name $n -Value $script:EA_Win.FindName($n)
    }
    $script:EA_App = $app
    $script:EA_Saved = $false
    $script:EA_NewIcon = $null
    # Huidig logo tonen (zit niet altijd in de standaard GET)
    $cur = $app['largeIcon']
    if (-not ($cur -and $cur['value'])) {
        try { $cur = (Invoke-Graph -Uri "$script:GraphBeta/deviceAppManagement/mobileApps/$($d.Item.Id)?`$select=largeIcon" -Quiet)['largeIcon'] } catch { $cur = $null }
    }
    if ($cur -and $cur['value']) {
        $script:EA_ImgIcon.Source = ConvertTo-IconImage ([string]$cur['value'])
        $script:EA_LblIcon.Text = "huidig logo ($([string]$cur['type']))"
    }
    else { $script:EA_LblIcon.Text = '(geen logo)' }
    $script:EA_BtnIcon.Add_Click({
        $f = Select-IconFile -Owner $script:EA_Win
        if (-not $f) { return }
        try {
            $script:EA_NewIcon = Read-AppIcon $f
            $script:EA_ImgIcon.Source = ConvertTo-IconImage $script:EA_NewIcon.Base64
            $script:EA_LblIcon.Text = "nieuw: $([System.IO.Path]::GetFileName($f)) (wordt opgeslagen bij Opslaan)"
        }
        catch { [System.Windows.MessageBox]::Show($script:EA_Win, "Logo kon niet gelezen worden:`n$($_.Exception.Message)", "Logo", "OK", "Warning") | Out-Null }
    })
    $script:EA_LblTitle.Text = "$($app.displayName)  [$($d.Item.TypeLabel)]"
    $script:EA_TxtName.Text = [string]$app.displayName
    $script:EA_TxtDesc.Text = [string]$app.description
    $script:EA_TxtPublisher.Text = [string]$app.publisher
    $script:EA_TxtInfoUrl.Text = [string]$app.informationUrl
    $script:EA_TxtPrivacyUrl.Text = [string]$app.privacyInformationUrl
    $script:EA_TxtDeveloper.Text = [string]$app.developer
    $script:EA_TxtOwner.Text = [string]$app.owner
    $script:EA_TxtNotes.Text = [string]$app.notes
    $script:EA_ChkFeatured.IsChecked = [bool]$app.isFeatured
    $show = @{}
    foreach ($k in $app.Keys) { if ($k -ne 'largeIcon') { $show[$k] = $app[$k] } }
    $script:EA_TxtDetails.Text = ConvertTo-Json -InputObject $show -Depth 10

    $script:EA_BtnSave.Add_Click({
        $nm = $script:EA_TxtName.Text.Trim()
        if (-not $nm -or -not $script:EA_TxtPublisher.Text.Trim()) {
            [System.Windows.MessageBox]::Show($script:EA_Win, "Naam en uitgever zijn verplicht.", "App bewerken", "OK", "Warning") | Out-Null
            return
        }
        $desc = $script:EA_TxtDesc.Text.Trim(); if (-not $desc) { $desc = $nm }
        $body = @{
            '@odata.type' = [string]$script:EA_App['@odata.type']
            displayName = $nm; description = $desc; publisher = $script:EA_TxtPublisher.Text.Trim()
            informationUrl = $script:EA_TxtInfoUrl.Text.Trim(); privacyInformationUrl = $script:EA_TxtPrivacyUrl.Text.Trim()
            developer = $script:EA_TxtDeveloper.Text.Trim(); owner = $script:EA_TxtOwner.Text.Trim()
            notes = $script:EA_TxtNotes.Text.Trim(); isFeatured = [bool]$script:EA_ChkFeatured.IsChecked
        }
        if ($script:EA_NewIcon) { $body['largeIcon'] = New-IconPayload $script:EA_NewIcon }
        $script:EA_Win.Cursor = [System.Windows.Input.Cursors]::Wait
        try {
            Invoke-Graph -Uri "$script:GraphBeta/deviceAppManagement/mobileApps/$($script:EA_App.id)" -Method PATCH -Body $body | Out-Null
            Write-Log "App '$nm' bijgewerkt" "success"
            $script:EA_Saved = $nm
            $script:EA_Win.DialogResult = $true
        }
        catch {
            $script:EA_Win.Cursor = $null
            [System.Windows.MessageBox]::Show($script:EA_Win, "Opslaan mislukt:`n$($_.Exception.Message)", "Fout", "OK", "Error") | Out-Null
        }
    })
    [void]$script:EA_Win.ShowDialog()
    if ($script:EA_Saved) {
        $d.Item.Name = $script:EA_Saved
        $row = if ($Ctx.Table) { $Ctx.Table.Rows.Find($Key) }
        if ($row) { $row['Naam'] = $script:EA_Saved }
        if ($Ctx.SelectedKey -eq $Key) { Update-Editor $Ctx $Key }
        Set-Status "App '$($script:EA_Saved)' opgeslagen" "success"
    }
}

#endregion

#region --- Bulk-import .intunewin ---

$script:BulkImportXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Map scannen - .intunewin bulk-import" Width="1320" Height="900" MinWidth="900" MinHeight="560"
        WindowStartupLocation="CenterOwner" ShowInTaskbar="False" Background="White" FontFamily="Segoe UI" FontSize="12">
  <Window.Resources>
{{STYLES}}
<Style x:Key="BulkStatus" TargetType="TextBlock" BasedOn="{StaticResource CellText}">
  <Setter Property="Foreground" Value="#D64545"/>
  <Setter Property="FontWeight" Value="SemiBold"/>
  <Style.Triggers>
    <DataTrigger Binding="{Binding Status}" Value="Klaar voor import"><Setter Property="Foreground" Value="#1F8A65"/></DataTrigger>
    <DataTrigger Binding="{Binding Status}" Value="Geimporteerd"><Setter Property="Foreground" Value="#1F8A65"/></DataTrigger>
    <DataTrigger Binding="{Binding Status}" Value="Geimporteerd + toegewezen"><Setter Property="Foreground" Value="#1F8A65"/></DataTrigger>
    <DataTrigger Binding="{Binding Status}" Value="Geimporteerd, toewijzen mislukt"><Setter Property="Foreground" Value="#B4690E"/></DataTrigger>
    <DataTrigger Binding="{Binding Status}" Value="Naam bestaat al in Intune"><Setter Property="Foreground" Value="#B4690E"/></DataTrigger>
    <DataTrigger Binding="{Binding Status}" Value="Bezig..."><Setter Property="Foreground" Value="#1A6FAB"/></DataTrigger>
  </Style.Triggers>
</Style>
  </Window.Resources>
  <Grid x:Name="BI_Root" Margin="14">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>
    <DockPanel Margin="0,0,0,6">
      <TextBlock Text="Map:" FontWeight="SemiBold" VerticalAlignment="Center" Margin="0,0,8,6"/>
      <Button x:Name="BI_BtnScan" DockPanel.Dock="Right" Content="Scannen" Style="{StaticResource BtnGreen}" Margin="8,0,0,6"/>
      <CheckBox x:Name="BI_ChkRecurse" DockPanel.Dock="Right" Content="Inclusief submappen" IsChecked="True" VerticalAlignment="Center" Margin="10,0,0,6"/>
      <Button x:Name="BI_BtnBrowse" DockPanel.Dock="Right" Content="Bladeren..." Style="{StaticResource BtnBlue}" Margin="8,0,0,6"/>
      <TextBox x:Name="BI_TxtFolder" Height="28" VerticalContentAlignment="Center" Margin="0,0,0,6"/>
    </DockPanel>
    <Border Grid.Row="1" Background="#EAF4FB" BorderBrush="#C9E1F2" BorderThickness="1" CornerRadius="4" Padding="10,8,10,4" Margin="0,0,0,8">
      <StackPanel>
        <WrapPanel>
          <TextBlock Text="Standaard uitgever:" VerticalAlignment="Center" Margin="0,0,6,6"/>
          <TextBox x:Name="BI_TxtPublisher" Width="150" Height="26" VerticalContentAlignment="Center" Margin="0,0,14,6"
                   ToolTip="Gebruikt voor pakketten zonder uitgever (geen MSI en geen JSON)"/>
          <TextBlock Text="Installeren als:" VerticalAlignment="Center" Margin="0,0,6,6"/>
          <ComboBox x:Name="BI_CmbRunAs" Width="100" Margin="0,0,14,6"/>
          <TextBlock Text="Herstart:" VerticalAlignment="Center" Margin="0,0,6,6"/>
          <ComboBox x:Name="BI_CmbRestart" Width="170" Margin="0,0,14,6"/>
          <TextBlock Text="Architectuur:" VerticalAlignment="Center" Margin="0,0,6,6"/>
          <ComboBox x:Name="BI_CmbArch" Width="140" Margin="0,0,14,6"/>
          <TextBlock Text="Min. OS:" VerticalAlignment="Center" Margin="0,0,6,6"/>
          <ComboBox x:Name="BI_CmbMinOs" Width="190" Margin="0,0,14,6"/>
          <CheckBox x:Name="BI_ChkSkipExisting" Content="Niet aanvinken als de naam al in Intune staat" IsChecked="True" VerticalAlignment="Center" Margin="0,0,0,6"/>
        </WrapPanel>
        <TextBlock Foreground="#5B6573" FontSize="11" TextWrapping="Wrap" Margin="0,0,0,4"
                   Text="Automatisch: MSI-pakketten krijgen productcode-detectie en msiexec-opdrachten; PSADT (Deploy-Application.exe / Invoke-AppDeployToolkit.exe) krijgt install/uninstall-opdrachten. Naast het .intunewin-bestand worden herkend: &lt;naam&gt;.detection.ps1 of detect.ps1 / detection.ps1 (detectiescript) en &lt;naam&gt;.json of intune.json (naam, uitgever, versie, opdrachten, detectie, logo) en intune.json (naam, uitgever, versie, opdrachten, detectie).lt;naamintune.json (naam, uitgever, versie, opdrachten, detectie).gt;.png / logo.png / icon.png (logo). Naam, versie, uitgever en opdrachten zijn in de lijst te wijzigen."/>
      </StackPanel>
    </Border>
    <StackPanel Grid.Row="2">
    <Border Background="#F2FBF7" BorderBrush="#BFE9D8" BorderThickness="1" CornerRadius="4" Padding="10,8,10,6" Margin="0,0,0,8">
      <Grid>
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="12"/>
          <ColumnDefinition Width="1.1*"/>
        </Grid.ColumnDefinitions>
        <StackPanel>
          <TextBlock Text="Toewijzingen na import (voor alle geimporteerde apps)" FontWeight="SemiBold" Margin="0,0,0,6"/>
          <WrapPanel>
            <TextBlock Text="Intent:" VerticalAlignment="Center" Width="48" Margin="0,0,6,6"/>
            <ComboBox x:Name="BI_CmbAsgIntent" Width="200" Margin="0,0,10,6"/>
            <TextBlock Text="Filter:" VerticalAlignment="Center" Margin="0,0,6,6"/>
            <ComboBox x:Name="BI_CmbAsgFilter" Width="190" Margin="0,0,6,6"/>
            <ComboBox x:Name="BI_CmbAsgFilterMode" Width="80" Margin="0,0,0,6"/>
          </WrapPanel>
          <WrapPanel>
            <Button x:Name="BI_BtnAsgGroup"   Content="+ Groep"           Style="{StaticResource BtnGreen}"/>
            <Button x:Name="BI_BtnAsgUsers"   Content="+ Alle gebruikers" Style="{StaticResource BtnGreen}"/>
            <Button x:Name="BI_BtnAsgDevices" Content="+ Alle apparaten"  Style="{StaticResource BtnGreen}"/>
            <Button x:Name="BI_BtnAsgExclude" Content="+ Groep uitsluiten" Style="{StaticResource BtnRed}"/>
          </WrapPanel>
          <TextBlock Foreground="#5B6573" FontSize="11" TextWrapping="Wrap"
                     Text="Kies eerst intent en filter, dan het doel. Available werkt alleen voor gebruikers(groepen). Leeg laten = apps zonder toewijzing importeren."/>
        </StackPanel>
        <DockPanel Grid.Column="2">
          <Button x:Name="BI_BtnAsgRemove" DockPanel.Dock="Bottom" HorizontalAlignment="Left" Content="Geselecteerde toewijzing verwijderen"
                  Style="{StaticResource BtnGray}" Margin="0,6,0,0"/>
          <DataGrid x:Name="BI_AsgGrid" Height="126" SelectionMode="Single">
            <DataGrid.Columns>
              <DataGridTextColumn Header="Type"   Binding="{Binding Type}"   Width="70"  ElementStyle="{StaticResource CellText}"/>
              <DataGridTextColumn Header="Doel"   Binding="{Binding Doel}"   Width="2*"  ElementStyle="{StaticResource CellText}"/>
              <DataGridTextColumn Header="Intent" Binding="{Binding Intent}" Width="110" ElementStyle="{StaticResource CellText}"/>
              <DataGridTextColumn Header="Filter" Binding="{Binding Filter}" Width="1.5*" ElementStyle="{StaticResource CellText}"/>
            </DataGrid.Columns>
          </DataGrid>
        </DockPanel>
      </Grid>
    </Border>
    <WrapPanel Margin="0,0,0,6">
      <Button x:Name="BI_BtnAll" Content="Alles aanvinken" Style="{StaticResource BtnGray}"/>
      <Button x:Name="BI_BtnNone" Content="Alles uitvinken" Style="{StaticResource BtnGray}"/>
      <Button x:Name="BI_BtnDetScript" Content="Detectiescript voor geselecteerde regels..." Style="{StaticResource BtnPurple}"
              ToolTip="Een .ps1 als detectieregel instellen voor alle geselecteerde (blauw gemarkeerde) regels"/>
      <Button x:Name="BI_BtnLogo" Content="Logo voor geselecteerde regels..." Style="{StaticResource BtnPurple}"
              ToolTip="Een afbeelding als logo instellen voor alle geselecteerde (blauw gemarkeerde) regels"/>
      <Button x:Name="BI_BtnCheck" Content="Opnieuw controleren" Style="{StaticResource BtnBlue}"/>
      <TextBlock x:Name="BI_LblCount" VerticalAlignment="Center" Foreground="Gray" Margin="6,0,0,6"/>
    </WrapPanel>
    </StackPanel>
    <DataGrid x:Name="BI_Grid" Grid.Row="3" IsReadOnly="False" SelectionMode="Extended" SelectionUnit="FullRow">
      <DataGrid.Columns>
        <DataGridTemplateColumn Header="Import" Width="58" SortMemberPath="Import">
          <DataGridTemplateColumn.CellTemplate>
            <DataTemplate>
              <CheckBox IsChecked="{Binding Import, UpdateSourceTrigger=PropertyChanged}" HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </DataTemplate>
          </DataGridTemplateColumn.CellTemplate>
        </DataGridTemplateColumn>
        <DataGridTextColumn Header="Naam" Binding="{Binding Naam}" Width="1.6*" ElementStyle="{StaticResource CellText}"/>
        <DataGridTextColumn Header="Versie" Binding="{Binding Versie}" Width="80" ElementStyle="{StaticResource CellText}"/>
        <DataGridTextColumn Header="Uitgever" Binding="{Binding Uitgever}" Width="120" ElementStyle="{StaticResource CellText}"/>
        <DataGridTextColumn Header="Installatieopdracht" Binding="{Binding Installatie}" Width="2*" ElementStyle="{StaticResource CellText}"/>
        <DataGridTextColumn Header="Verwijderopdracht" Binding="{Binding Verwijderen}" Width="2*" ElementStyle="{StaticResource CellText}"/>
        <DataGridTextColumn Header="Detectie" Binding="{Binding Detectie}" Width="1.4*" IsReadOnly="True" ElementStyle="{StaticResource CellText}"/>
        <DataGridTextColumn Header="Logo" Binding="{Binding Logo}" Width="0.9*" IsReadOnly="True" ElementStyle="{StaticResource CellText}"/>
        <DataGridTextColumn Header="Status" Binding="{Binding Status}" Width="1.4*" IsReadOnly="True" ElementStyle="{StaticResource BulkStatus}"/>
        <DataGridTextColumn Header="Bestand" Binding="{Binding Bestand}" Width="1.4*" IsReadOnly="True" ElementStyle="{StaticResource CellText}"/>
      </DataGrid.Columns>
    </DataGrid>
    <TextBlock x:Name="BI_LblProgress" Grid.Row="4" Foreground="#1A6FAB" FontWeight="SemiBold" TextWrapping="Wrap" Margin="0,8,0,0"/>
    <StackPanel Grid.Row="5" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,10,0,0">
      <Button x:Name="BI_BtnImport" Content="Aangevinkte importeren" Style="{StaticResource BtnGreen}" MinWidth="160"/>
      <Button x:Name="BI_BtnClose" Content="Sluiten" Style="{StaticResource BtnGray}" IsCancel="True" MinWidth="90" Margin="0,0,0,6"/>
    </StackPanel>
  </Grid>
</Window>
'@

$script:BulkStatusReady    = 'Klaar voor import'
$script:BulkStatusExists   = 'Naam bestaat al in Intune'
$script:BulkStatusImported = 'Geimporteerd'

function Add-ComboOptions {
    param($Cmb, [string[]]$Options, [string]$Default)
    foreach ($o in $Options) {
        $p = $o.Split('|', 2)
        $it = New-Object System.Windows.Controls.ComboBoxItem
        $it.Tag = $p[0]; $it.Content = $(if ($p.Count -gt 1) { $p[1] } else { $p[0] })
        [void]$Cmb.Items.Add($it)
    }
    [void](Set-ComboByTag $Cmb $Default)
}

function Get-BulkDetLabel {
    param($Det)
    if (-not $Det) { return 'ONTBREEKT' }
    switch ($Det.detType) {
        'msi'      { return "MSI $($Det.detMsiCode)" }
        'script'   { return "Script: $([System.IO.Path]::GetFileName($Det.detScript))" }
        'file'     { return "Bestand: $(Join-Path $Det.detPath $Det.detFile)" }
        'registry' { return "Register: $($Det.detRegKey)$(if ($Det.detRegName) { '\' + $Det.detRegName })" }
    }
    return 'ONTBREEKT'
}

function Get-BulkLogoLabel {
    param([string]$Path)
    if (-not $Path) { return '' }
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return "ONTBREEKT: $([System.IO.Path]::GetFileName($Path))" }
    return [System.IO.Path]::GetFileName($Path)
}

function Set-BulkLogo {
    $rows = @($script:BI_Grid.SelectedItems | Where-Object { $_ -is [System.Data.DataRowView] })
    if ($rows.Count -eq 0) { Show-Msg "Selecteer eerst een of meer regels in de lijst." "Logo" -Owner $script:BI_Win | Out-Null; return }
    $f = Select-IconFile -Owner $script:BI_Win
    if (-not $f) { return }
    try { Read-AppIcon $f | Out-Null }
    catch { Show-Msg "Logo kon niet gelezen worden:`n$($_.Exception.Message)" "Logo" "OK" "Warning" -Owner $script:BI_Win | Out-Null; return }
    foreach ($rv in $rows) {
        $item = $script:BI_Items[[string]$rv.Row['Key']]
        if (-not $item -or $item.Error) { continue }
        $item.Logo = $f
        $rv.Row['Logo'] = Get-BulkLogoLabel $f
    }
}

function Get-BulkPackageDefaults {
    # Leidt naam, opdrachten en detectie af uit Detection.xml en bestanden naast het pakket
    param([string]$Path, $Info)
    $dir  = Split-Path -Parent $Path
    $base = [System.IO.Path]::GetFileNameWithoutExtension($Path)
    $setup = [string]$Info.SetupFile
    $r = @{ Name = $base; Version = ''; Publisher = ''; Install = ''; Uninstall = ''; Description = ''; RunAs = ''; Det = $null; Logo = ''; Source = @() }

    # Logo naast het pakket: <naam>.png/.jpg of logo.* / icon.* in dezelfde map
    $logoCands = foreach ($n in $base, 'logo', 'icon') { foreach ($e in 'png', 'jpg', 'jpeg') { Join-Path $dir "$n.$e" } }
    $logo = $logoCands | Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } | Select-Object -First 1
    if ($logo) { $r.Logo = $logo; $r.Source += 'logo' }

    $generic = @('install', 'setup', 'deploy-application', 'invoke-appdeploytoolkit', 'package', 'intunepackage', 'app')
    if ($generic -contains $base.ToLower()) { $r.Name = Split-Path -Leaf $dir }

    $msi = $Info.MsiInfo
    if ($msi -and [string]$msi.MsiProductCode) {
        $code = [string]$msi.MsiProductCode
        $r.Install   = "msiexec /i `"$setup`" /qn"
        $r.Uninstall = "msiexec /x `"$code`" /qn"
        $r.Version   = [string]$msi.MsiProductVersion
        $r.Publisher = [string]$msi.MsiPublisher
        $r.Det = @{ detType = 'msi'; detMsiCode = $code }
        $r.Source += 'MSI'
    }
    elseif ($setup -match '^(Deploy-Application|Invoke-AppDeployToolkit)\.exe$') {
        $r.Install   = "$setup -DeploymentType Install -DeployMode Silent"
        $r.Uninstall = "$setup -DeploymentType Uninstall -DeployMode Silent"
        $r.Source += 'PSADT'
    }
    elseif ($setup -like '*.ps1') {
        $r.Install = "powershell.exe -ExecutionPolicy Bypass -NoProfile -File `".\$setup`""
    }
    else { $r.Install = "`"$setup`"" }

    # Detectiescript naast het pakket (specifiek ook in de bovenliggende map)
    $cands = @((Join-Path $dir "$base.detection.ps1"), (Join-Path $dir "$base.detect.ps1"),
               (Join-Path $dir 'detection.ps1'), (Join-Path $dir 'detect.ps1'))
    $parent = Split-Path -Parent $dir
    if ($parent) { $cands += @((Join-Path $parent "$base.detection.ps1"), (Join-Path $parent "$base.detect.ps1")) }
    $script = $cands | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
    if ($script) { $r.Det = @{ detType = 'script'; detScript = $script }; $r.Source += 'detectiescript' }

    # JSON met metadata
    $json = @((Join-Path $dir "$base.json"), (Join-Path $dir 'intune.json')) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
    if ($json) {
        try {
            $j = Get-Content -LiteralPath $json -Raw -Encoding UTF8 | ConvertFrom-Json
            if ($j.displayName)          { $r.Name = [string]$j.displayName }
            if ($j.publisher)            { $r.Publisher = [string]$j.publisher }
            if ($j.version)              { $r.Version = [string]$j.version }
            if ($j.description)          { $r.Description = [string]$j.description }
            if ($j.installCommandLine)   { $r.Install = [string]$j.installCommandLine }
            if ($j.uninstallCommandLine) { $r.Uninstall = [string]$j.uninstallCommandLine }
            if ($j.runAsAccount)         { $r.RunAs = [string]$j.runAsAccount }
            $jl = if ($j.logo) { [string]$j.logo } elseif ($j.icon) { [string]$j.icon } else { '' }
            if ($jl) {
                if (-not [System.IO.Path]::IsPathRooted($jl)) { $jl = Join-Path (Split-Path -Parent $json) $jl }
                $r.Logo = $jl
            }
            $d = $j.detection
            if ($d -and $d.type) {
                $c32 = [bool]$d.check32BitOn64System
                switch ([string]$d.type) {
                    'msi'      { $r.Det = @{ detType = 'msi'; detMsiCode = [string]$d.productCode } }
                    'file'     { $r.Det = @{ detType = 'file'; detPath = [string]$d.path; detFile = [string]$d.fileOrFolderName; det32 = $c32 } }
                    'registry' { $r.Det = @{ detType = 'registry'; detRegKey = [string]$d.keyPath; detRegName = [string]$d.valueName; detRegValue = [string]$d.value; det32 = $c32 } }
                    'script'   {
                        $sp = [string]$d.script
                        if ($sp -and -not [System.IO.Path]::IsPathRooted($sp)) { $sp = Join-Path (Split-Path -Parent $json) $sp }
                        $r.Det = @{ detType = 'script'; detScript = $sp }
                    }
                }
            }
            $r.Source += 'JSON'
        }
        catch { Write-Log "JSON '$json' niet leesbaar: $($_.Exception.Message)" "warning" }
    }
    return $r
}

function Get-ExistingAppNames {
    $set = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $ctx = $script:Tabs['A']
    if ($ctx.Table) {
        foreach ($d in $ctx.Data.Values) { [void]$set.Add([string]$d.Item.Name) }
    }
    else {
        foreach ($a in (Get-AllGraphPages -Uri "$script:GraphBeta/deviceAppManagement/mobileApps?`$select=id,displayName")) {
            [void]$set.Add([string]$a.displayName)
        }
    }
    return ,$set
}

function Get-BulkMissing {
    param($Row)
    $item = $script:BI_Items[[string]$Row['Key']]
    $miss = @()
    if (-not $item -or -not $item.Info) { return @('leesbaar pakket') }
    if (-not ([string]$Row['Naam']).Trim()) { $miss += 'naam' }
    if (-not ([string]$Row['Uitgever']).Trim() -and -not $script:BI_TxtPublisher.Text.Trim()) { $miss += 'uitgever' }
    if (-not ([string]$Row['Installatie']).Trim()) { $miss += 'installatieopdracht' }
    if (-not ([string]$Row['Verwijderen']).Trim()) { $miss += 'verwijderopdracht' }
    if (-not $item.Det) { $miss += 'detectie' }
    elseif ($item.Det.detType -eq 'script' -and -not (Test-Path -LiteralPath $item.Det.detScript)) { $miss += 'detectiescript (bestand weg)' }
    return $miss
}

function Update-BulkStatus {
    param([switch]$SetChecks)
    foreach ($row in $script:BI_Table.Rows) {
        if ([string]$row["Status"] -like "$($script:BulkStatusImported)*") { continue }
        $item = $script:BI_Items[[string]$row['Key']]
        if ($item.Error) { $row['Status'] = "Fout: $($item.Error)"; $row['Import'] = $false; continue }
        $miss = @(Get-BulkMissing $row)
        $exists = $script:BI_Existing.Contains(([string]$row['Naam']).Trim())
        if ($miss.Count -gt 0) { $row['Status'] = "Ontbreekt: $($miss -join ', ')" }
        elseif ($exists) { $row['Status'] = $script:BulkStatusExists }
        else { $row['Status'] = $script:BulkStatusReady }
        if ($SetChecks) {
            $row['Import'] = ($miss.Count -eq 0) -and -not ($exists -and $script:BI_ChkSkipExisting.IsChecked -eq $true)
        }
    }
    Update-BulkCount
}

function Update-BulkCount {
    if (-not $script:BI_Table) { return }
    $n = $script:BI_Table.Rows.Count
    $c = @($script:BI_Table.Rows | Where-Object { $_['Import'] -eq $true }).Count
    $ok = @($script:BI_Table.Rows | Where-Object { [string]$_['Status'] -eq $script:BulkStatusReady }).Count
    $script:BI_LblCount.Text = "$n pakket(ten) gevonden, $ok klaar voor import, $c aangevinkt"
}

function Invoke-BulkScan {
    $folder = $script:BI_TxtFolder.Text.Trim()
    if (-not $folder -or -not (Test-Path -LiteralPath $folder -PathType Container)) {
        Show-Msg "Kies eerst een bestaande map." "Map scannen" "OK" "Warning" -Owner $script:BI_Win | Out-Null
        return
    }
    $script:BI_Win.Cursor = [System.Windows.Input.Cursors]::Wait
    try {
        $files = @(Get-ChildItem -LiteralPath $folder -Filter '*.intunewin' -File -Recurse:($script:BI_ChkRecurse.IsChecked -eq $true) -ErrorAction SilentlyContinue |
                   Sort-Object FullName)
        Set-Status "Bestaande apps in Intune ophalen voor duplicaatcontrole..."
        try { $script:BI_Existing = Get-ExistingAppNames }
        catch {
            $script:BI_Existing = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
            Write-Log "Bestaande app-namen niet opgehaald; duplicaatcontrole staat uit: $($_.Exception.Message)" "warning"
        }
        $t = New-Object System.Data.DataTable
        [void]$t.Columns.Add('Key')
        [void]$t.Columns.Add('Import', [bool])
        foreach ($c in 'Naam', 'Versie', 'Uitgever', 'Installatie', 'Verwijderen', 'Detectie', 'Logo', 'Status', 'Bestand') { [void]$t.Columns.Add($c) }
        $t.PrimaryKey = [System.Data.DataColumn[]]@($t.Columns['Key'])
        $script:BI_Items = @{}
        $i = 0
        foreach ($f in $files) {
            $i++
            Set-Status "Pakket lezen ($i/$($files.Count)): $($f.Name)"
            $item = [pscustomobject]@{ Path = $f.FullName; Info = $null; Det = $null; Logo = ''; Description = ''; RunAs = ''; Error = '' }
            $d = $null
            try {
                $item.Info = Read-IntuneWinInfo $f.FullName
                $d = Get-BulkPackageDefaults -Path $f.FullName -Info $item.Info
                $item.Det = $d.Det; $item.Logo = $d.Logo; $item.Description = $d.Description; $item.RunAs = $d.RunAs
            }
            catch {
                $item.Error = if ($_.Exception.Message -like '*OpenRead*' -or $_.Exception.InnerException -is [System.IO.InvalidDataException]) {
                    'geen geldig .intunewin-bestand (beschadigd of geen zip)'
                } else { $_.Exception.Message }
            }
            $script:BI_Items[$f.FullName] = $item
            $rel = $f.FullName.Substring($folder.TrimEnd('\').Length).TrimStart('\')
            if ($d) {
                [void]$t.Rows.Add($f.FullName, $false, $d.Name, $d.Version, $d.Publisher, $d.Install, $d.Uninstall, (Get-BulkDetLabel $d.Det), (Get-BulkLogoLabel $d.Logo), '', $rel)
            }
            else {
                [void]$t.Rows.Add($f.FullName, $false, $f.BaseName, '', '', '', '', '', '', '', $rel)
            }
        }
        $script:BI_Table = $t
        $script:BI_Grid.ItemsSource = $t.DefaultView
        Update-BulkStatus -SetChecks
        Set-Status "$($files.Count) .intunewin-bestand(en) gevonden in $folder" "success"
        Write-Log "Map gescand: $folder - $($files.Count) pakket(ten)" "info"
    }
    finally { $script:BI_Win.Cursor = $null }
}

function Set-BulkDetectionScript {
    $rows = @($script:BI_Grid.SelectedItems | Where-Object { $_ -is [System.Data.DataRowView] })
    if ($rows.Count -eq 0) { Show-Msg "Selecteer eerst een of meer regels in de lijst." "Detectiescript" -Owner $script:BI_Win | Out-Null; return }
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Filter = 'PowerShell (*.ps1)|*.ps1'
    if (-not $dlg.ShowDialog($script:BI_Win)) { return }
    foreach ($rv in $rows) {
        $item = $script:BI_Items[[string]$rv.Row['Key']]
        if (-not $item -or $item.Error) { continue }
        $item.Det = @{ detType = 'script'; detScript = $dlg.FileName }
        $rv.Row['Detectie'] = Get-BulkDetLabel $item.Det
    }
    Update-BulkStatus
}

function New-BulkAppValues {
    param($Row, $Item)
    $pub = ([string]$Row['Uitgever']).Trim()
    if (-not $pub) { $pub = $script:BI_TxtPublisher.Text.Trim() }
    $runAs = if ($Item.RunAs -in 'system', 'user') { $Item.RunAs } else { [string]$script:BI_CmbRunAs.SelectedItem.Tag }
    $v = @{
        file = $Item.Path; displayName = ([string]$Row['Naam']).Trim(); description = $Item.Description; publisher = $pub
        displayVersion = ([string]$Row['Versie']).Trim(); installCmd = ([string]$Row['Installatie']).Trim()
        uninstallCmd = ([string]$Row['Verwijderen']).Trim(); runAs = $runAs
        restart = [string]$script:BI_CmbRestart.SelectedItem.Tag; maxRun = '60'
        arch = [string]$script:BI_CmbArch.SelectedItem.Tag; minOs = [string]$script:BI_CmbMinOs.SelectedItem.Tag
        allowUninstall = $true
        detType = 'file'; detMsiCode = ''; detPath = ''; detFile = ''; detRegKey = ''; detRegName = ''; detRegValue = ''
        det32 = $false; detScript = ''
        informationUrl = ''; privacyInformationUrl = ''; notes = "Geimporteerd uit $([System.IO.Path]::GetFileName($Item.Path))"; isFeatured = $false
    }
    foreach ($k in @($Item.Det.Keys)) { $v[$k] = $Item.Det[$k] }
    return $v
}

function Update-BulkAsgGrid {
    $t = New-Table @('Idx', 'Type', 'Doel', 'Intent', 'Filter')
    $i = 0
    foreach ($a in $script:BI_Asg) {
        $f = ''
        if ($a.Entry.FilterId -and $a.Entry.FilterType -ne 'none') {
            $f = "$(Get-FilterName $a.Entry.FilterId) ($(if ($a.Entry.FilterType -eq 'exclude') { 'Exclude' } else { 'Include' }))"
        }
        [void]$t.Rows.Add([string]$i, $a.Side, $a.Entry.Name, (Get-AppIntentLabel $a.Entry.Intent), $f)
        $i++
    }
    $script:BI_AsgGrid.ItemsSource = $t.DefaultView
}

function Add-BulkAssignment {
    # Kind: group | allUsers | allDevices | exclude
    param([string]$Kind)
    $intent = if ($script:BI_CmbAsgIntent.SelectedItem) { [string]$script:BI_CmbAsgIntent.SelectedItem.Tag } else { 'required' }
    if ($Kind -eq 'allDevices' -and $intent -like 'available*') {
        Show-Msg "'Available' kan niet aan Alle apparaten worden toegewezen; kies Required/Uninstall of Alle gebruikers." "Toewijzing" "OK" "Warning" -Owner $script:BI_Win | Out-Null
        return
    }
    $side = 'Include'
    switch ($Kind) {
        'allUsers'   { $e = New-SpecialEntry -Kind 'allUsers' -Intent $intent }
        'allDevices' { $e = New-SpecialEntry -Kind 'allDevices' -Intent $intent }
        default {
            $g = Show-GroupPicker
            if (-not $g) { return }
            $e = New-Entry -Id $g.id -Name $g.displayName -Intent $intent
            if ($Kind -eq 'exclude') { $side = 'Exclude' }
        }
    }
    if (@($script:BI_Asg | Where-Object { $_.Entry.Id -eq $e.Id }).Count -gt 0) {
        Show-Msg "'$($e.Name)' staat al in de lijst met toewijzingen." "Toewijzing" -Owner $script:BI_Win | Out-Null
        return
    }
    if ($side -eq 'Include') {
        $fid = ''
        if ($script:BI_CmbAsgFilter.SelectedItem) { $fid = [string]$script:BI_CmbAsgFilter.SelectedItem.Tag }
        if ($fid) {
            $ft = if ($script:BI_CmbAsgFilterMode.SelectedItem -and [string]$script:BI_CmbAsgFilterMode.SelectedItem.Tag -eq 'exclude') { 'exclude' } else { 'include' }
            Set-EntryFilter $e ([pscustomobject]@{ Id = $fid; Type = $ft })
        }
    }
    [void]$script:BI_Asg.Add([pscustomobject]@{ Side = $side; Entry = $e })
    Update-BulkAsgGrid
}

function Remove-BulkAssignment {
    $rv = $script:BI_AsgGrid.SelectedItem
    if (-not $rv) { return }
    $script:BI_Asg.RemoveAt([int]$rv.Row['Idx'])
    Update-BulkAsgGrid
}

function Wait-AppPublished {
    # Een app kan pas toegewezen worden als Intune hem gepubliceerd heeft
    param([string]$AppId, [int]$TimeoutMinutes = 5)
    $deadline = (Get-Date).AddMinutes($TimeoutMinutes)
    while ($true) {
        $a = Invoke-Graph -Uri "$script:GraphBeta/deviceAppManagement/mobileApps/$AppId`?`$select=id,publishingState" -Quiet
        if ([string]$a.publishingState -eq 'published') { return $true }
        if ((Get-Date) -gt $deadline) { return $false }
        for ($j = 0; $j -lt 6; $j++) { Start-Sleep -Milliseconds 500; Update-UI }
    }
}

function Set-BulkAppAssignments {
    param([string]$AppId, [string]$Name)
    $payload = @(foreach ($a in $script:BI_Asg) { New-EntryPayload -Entry $a.Entry -Exclude ($a.Side -eq 'Exclude') -IsApp $true })
    Set-Status "Wachten tot Intune '$Name' heeft gepubliceerd..."
    if (-not (Wait-AppPublished -AppId $AppId)) { Write-Log "'$Name' is na 5 minuten nog niet gepubliceerd; toewijzen wordt toch geprobeerd" "warning" }
    $try = 0
    while ($true) {
        try {
            Set-Status "Toewijzingen instellen voor '$Name'..."
            Invoke-Graph -Uri "$script:GraphBeta/deviceAppManagement/mobileApps/$AppId/assign" -Method POST -Body @{ mobileAppAssignments = $payload } | Out-Null
            Write-Log "$($payload.Count) toewijzing(en) ingesteld voor '$Name'" "success"
            return
        }
        catch {
            $try++
            if ($try -ge 3) { throw }
            for ($j = 0; $j -lt 10; $j++) { Start-Sleep -Milliseconds 500; Update-UI }
        }
    }
}

function Invoke-BulkImportRun {
    [void]$script:BI_Grid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Row, $true)
    if (-not $script:BI_Table) { return }
    Update-BulkStatus
    $rows = @($script:BI_Table.Rows | Where-Object { $_['Import'] -eq $true })
    if ($rows.Count -eq 0) { Show-Msg "Vink eerst de pakketten aan die je wilt importeren." "Importeren" -Owner $script:BI_Win | Out-Null; return }
    $bad = @($rows | Where-Object { [string]$_['Status'] -like 'Ontbreekt*' -or [string]$_['Status'] -like 'Fout*' })
    $dup = @($rows | Where-Object { [string]$_['Status'] -eq $script:BulkStatusExists })
    $go  = @($rows | Where-Object { [string]$_['Status'] -in $script:BulkStatusReady, $script:BulkStatusExists })
    if ($go.Count -eq 0) { Show-Msg "Geen van de aangevinkte pakketten is compleet. Zie de kolom Status." "Importeren" "OK" "Warning" -Owner $script:BI_Win | Out-Null; return }
    $msg = "$($go.Count) app(s) aanmaken en uploaden als Win32-app?"
    if ($dup.Count -gt 0) { $msg += "`n`nLET OP: $($dup.Count) daarvan heeft een naam die al in Intune staat (er komt dan een tweede app bij)." }
    if ($bad.Count -gt 0) { $msg += "`n`n$($bad.Count) aangevinkte pakket(ten) zijn niet compleet en worden overgeslagen." }
    if ($script:BI_Asg.Count -gt 0) {
        $lines = foreach ($a in $script:BI_Asg) {
            $f = Format-FilterShort $a.Entry
            "- $($a.Side): $($a.Entry.Name) ($(Get-AppIntentLabel $a.Entry.Intent))$(if ($f) { " $f" })"
        }
        $msg += "`n`nElke app krijgt deze toewijzing(en):`n$(@($lines) -join "`n")"
    }
    else { $msg += "`n`nDe apps krijgen GEEN toewijzingen (lijst 'Toewijzingen na import' is leeg)." }
    if ((Show-Msg $msg "Importeren" "YesNo" "Question" -Owner $script:BI_Win) -ne 'Yes') { return }

    $def = Get-AppDefinitions | Where-Object { $_.Id -eq 'win32' } | Select-Object -First 1
    $ok = 0; $fail = 0; $i = 0; $asgFail = 0
    $script:BI_Root.IsEnabled = $false
    $script:BI_Win.Cursor = [System.Windows.Input.Cursors]::Wait
    try {
        foreach ($row in $go) {
            $i++
            $item = $script:BI_Items[[string]$row['Key']]
            $row['Status'] = 'Bezig...'
            Set-Status "[$i/$($go.Count)] $($row['Naam'])"
            try {
                $script:AA_State = @{ Def = $def; IntuneWin = $item.Info; Msi = $null; Icon = $null; Search = @() }
                if ($item.Logo) {
                    # Een onleesbaar logo blokkeert de import niet
                    try { $script:AA_State.Icon = Read-AppIcon $item.Logo }
                    catch { Write-Log "Logo voor '$($row['Naam'])' overgeslagen: $($_.Exception.Message)" "warning" }
                }
                $v = New-BulkAppValues -Row $row -Item $item
                $res = New-IntuneApp -Def $def -V $v -AutoCleanup
                $row['Status'] = $script:BulkStatusImported
                $row['Import'] = $false
                [void]$script:BI_Existing.Add($res.Name)
                $script:BI_Created += @($res.Id)
                $ok++
                if ($script:BI_Asg.Count -gt 0) {
                    try {
                        Set-BulkAppAssignments -AppId $res.Id -Name $res.Name
                        $row['Status'] = "$($script:BulkStatusImported) + toegewezen"
                    }
                    catch {
                        $row['Status'] = "$($script:BulkStatusImported), toewijzen mislukt"
                        Write-Log "Toewijzen mislukt voor '$($res.Name)' (app staat wel in Intune): $($_.Exception.Message)" "error"
                        $asgFail++
                    }
                }
            }
            catch {
                $row['Status'] = "Fout: $($_.Exception.Message)"
                Write-Log "Import mislukt voor '$($row['Naam'])': $($_.Exception.Message)" "error"
                $fail++
            }
            Update-BulkCount
        }
    }
    finally {
        $script:BI_Root.IsEnabled = $true
        $script:BI_Win.Cursor = $null
        $script:AA_State = $null
    }
    Set-Status "Bulk-import: $ok geimporteerd, $fail mislukt" $(if ($fail -eq 0) { 'success' } else { 'error' })
    Write-Log "Bulk-import klaar: $ok geimporteerd, $fail mislukt" $(if ($fail -eq 0) { 'success' } else { 'warning' })
    $asgTxt = if ($asgFail -gt 0) { "`nBij $asgFail app(s) is het toewijzen mislukt; die apps staan wel in Intune. Wijs ze toe via het tabblad Apps." } else { '' }
    Show-Msg "$ok app(s) geimporteerd, $fail mislukt.$asgTxt$(if ($fail + $asgFail -gt 0) { "`nZie de kolom Status en het log voor details." })" "Bulk-import" -Owner $script:BI_Win | Out-Null
}

function Invoke-BulkImport {
    param($Ctx)
    $script:BI_Win = ConvertFrom-Xaml ($script:BulkImportXaml.Replace('{{STYLES}}', $script:StylesXaml))
    $script:BI_Win.Owner = $script:Window
    foreach ($n in 'BI_Root', 'BI_TxtFolder', 'BI_BtnBrowse', 'BI_ChkRecurse', 'BI_BtnScan', 'BI_TxtPublisher', 'BI_CmbRunAs', 'BI_CmbRestart',
                   'BI_CmbArch', 'BI_CmbMinOs', 'BI_ChkSkipExisting', 'BI_BtnAll', 'BI_BtnNone', 'BI_BtnDetScript', 'BI_BtnCheck',
                   'BI_LblCount', 'BI_Grid', 'BI_LblProgress', 'BI_BtnImport', 'BI_BtnLogo',
                   'BI_CmbAsgIntent', 'BI_CmbAsgFilter', 'BI_CmbAsgFilterMode', 'BI_BtnAsgGroup', 'BI_BtnAsgUsers',
                   'BI_BtnAsgDevices', 'BI_BtnAsgExclude', 'BI_AsgGrid', 'BI_BtnAsgRemove') {
        Set-Variable -Scope Script -Name $n -Value $script:BI_Win.FindName($n)
    }
    $script:BI_Asg = New-Object System.Collections.ArrayList
    Add-ComboOptions $script:BI_CmbAsgIntent @('required|Required', 'available|Available', 'uninstall|Uninstall', 'availableWithoutEnrollment|Available without enrollment') 'available'
    Add-ComboOptions $script:BI_CmbAsgFilterMode @('include|Include', 'exclude|Exclude') 'include'
    Invoke-EnsureFilters
    Update-FilterCombo $script:BI_CmbAsgFilter
    Update-BulkAsgGrid
    $script:BI_BtnAsgGroup.Add_Click({ Add-BulkAssignment 'group' })
    $script:BI_BtnAsgUsers.Add_Click({ Add-BulkAssignment 'allUsers' })
    $script:BI_BtnAsgDevices.Add_Click({ Add-BulkAssignment 'allDevices' })
    $script:BI_BtnAsgExclude.Add_Click({ Add-BulkAssignment 'exclude' })
    $script:BI_BtnAsgRemove.Add_Click({ Remove-BulkAssignment })
    $script:BI_AsgGrid.Add_PreviewKeyDown({ if ($_.Key -eq 'Delete') { Remove-BulkAssignment; $_.Handled = $true } })
    $script:BI_Table = $null
    $script:BI_Items = @{}
    $script:BI_Created = @()
    $script:BI_Existing = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    Add-ComboOptions $script:BI_CmbRunAs @('system|Systeem', 'user|Gebruiker') 'system'
    Add-ComboOptions $script:BI_CmbRestart @('basedOnReturnCode|Op basis van returncode', 'allow|Herstart toestaan', 'suppress|Geen herstart', 'force|Altijd herstarten') 'basedOnReturnCode'
    Add-ComboOptions $script:BI_CmbArch @('all|Alle (x86 en x64)', 'x64|Alleen x64', 'x86|Alleen x86', 'arm64|Alleen ARM64', 'x64,arm64|x64 en ARM64') 'all'
    Add-ComboOptions $script:BI_CmbMinOs $script:OsWindows 'v10_1607'

    $script:BI_BtnBrowse.Add_Click({
        Add-Type -AssemblyName System.Windows.Forms
        $fb = New-Object System.Windows.Forms.FolderBrowserDialog
        $fb.Description = 'Map met .intunewin-bestanden'
        if ($script:BI_TxtFolder.Text -and (Test-Path -LiteralPath $script:BI_TxtFolder.Text)) { $fb.SelectedPath = $script:BI_TxtFolder.Text }
        if ($fb.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $script:BI_TxtFolder.Text = $fb.SelectedPath; Invoke-BulkScan }
    })
    $script:BI_BtnScan.Add_Click({ Invoke-BulkScan })
    $script:BI_TxtFolder.Add_PreviewKeyDown({ if ($_.Key -eq 'Return') { Invoke-BulkScan; $_.Handled = $true } })
    $script:BI_BtnAll.Add_Click({ if ($script:BI_Table) { foreach ($r in $script:BI_Table.Rows) { if ([string]$r["Status"] -notlike "$($script:BulkStatusImported)*") { $r['Import'] = $true } }; Update-BulkCount } })
    $script:BI_BtnNone.Add_Click({ if ($script:BI_Table) { foreach ($r in $script:BI_Table.Rows) { $r['Import'] = $false }; Update-BulkCount } })
    $script:BI_BtnDetScript.Add_Click({ Set-BulkDetectionScript })
    $script:BI_BtnLogo.Add_Click({ Set-BulkLogo })
    $script:BI_BtnCheck.Add_Click({
        [void]$script:BI_Grid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Row, $true)
        if ($script:BI_Table) { Update-BulkStatus }
    })
    $script:BI_TxtPublisher.Add_LostFocus({ if ($script:BI_Table) { Update-BulkStatus } })
    $script:BI_Grid.Add_RowEditEnding({
        # Na het bewerken van een regel de status opnieuw bepalen (zodra WPF de waarde heeft vastgelegd)
        $script:BI_Win.Dispatcher.BeginInvoke([action]{ if ($script:BI_Table) { Update-BulkStatus } }, [System.Windows.Threading.DispatcherPriority]::Background) | Out-Null
    })
    $script:BI_Grid.Add_CurrentCellChanged({ Update-BulkCount })
    $script:BI_BtnImport.Add_Click({ Invoke-BulkImportRun })
    $script:BI_Win.Add_ContentRendered({ [void]$script:BI_TxtFolder.Focus() })

    [void]$script:BI_Win.ShowDialog()
    $created = @($script:BI_Created)
    $script:BI_Win = $null
    if ($created.Count -gt 0) {
        Write-Log "App-lijst herladen na bulk-import ($($created.Count) nieuwe app(s))" "info"
        [void](Invoke-LoadItems $Ctx)
    }
}

#endregion

#region --- Aanmaken / bewerken / dupliceren / import-export ---

$script:FormXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Formulier" Width="680" SizeToContent="Height" MaxHeight="820" WindowStartupLocation="CenterOwner"
        ShowInTaskbar="False" Background="White" FontFamily="Segoe UI" FontSize="12">
  <Window.Resources>
{{STYLES}}
  </Window.Resources>
  <DockPanel Margin="16">
    <TextBlock x:Name="FD_LblTitle" DockPanel.Dock="Top" FontSize="16" FontWeight="SemiBold" Foreground="#01153D" TextWrapping="Wrap"/>
    <TextBlock x:Name="FD_LblInfo" DockPanel.Dock="Top" Foreground="#5B6573" TextWrapping="Wrap" Margin="0,4,0,8"/>
    <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
      <Button x:Name="FD_BtnOk" Content="Opslaan" Style="{StaticResource BtnGreen}" MinWidth="110" IsDefault="True"/>
      <Button Content="Annuleren" Style="{StaticResource BtnGray}" IsCancel="True" MinWidth="90" Margin="0,0,0,6"/>
    </StackPanel>
    <ScrollViewer VerticalScrollBarVisibility="Auto">
      <Grid x:Name="FD_Grid" Margin="0,0,8,0">
        <Grid.ColumnDefinitions><ColumnDefinition Width="210"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
      </Grid>
    </ScrollViewer>
  </DockPanel>
</Window>
'@

function New-Field {
    # T: text / multi / int / bool / combo / editcombo / file / checks
    param([string]$N, [string]$L, [string]$T = 'text', $D = $null, $O = @(), [string]$H = '', [switch]$Req, [switch]$NewOnly,
          [int]$Min = 0, [int]$Max = 100000, [string]$Filter = 'PowerShell (*.ps1)|*.ps1|Alle bestanden|*.*')
    return @{ N = $N; L = $L; T = $T; D = $D; O = $O; H = $H; Req = [bool]$Req; NewOnly = [bool]$NewOnly; Min = $Min; Max = $Max; Filter = $Filter }
}

function New-Opt { param([string]$V, [string]$L) return @{ V = $V; L = $L } }

function Show-FormDialog {
    # Bouwt een invoerformulier uit velddefinities. Geeft een hashtable met
    # waarden terug, of $null bij annuleren.
    param([string]$Title, $Fields, $Values = @{}, [string]$Info = '', [string]$OkText = 'Opslaan', [scriptblock]$Validate = $null)
    $script:FD_Win = ConvertFrom-Xaml ($script:FormXaml.Replace('{{STYLES}}', $script:StylesXaml))
    $script:FD_Win.Owner = $script:Window
    $script:FD_Win.Title = $Title
    $script:FD_Win.FindName('FD_LblTitle').Text = $Title
    $lblInfo = $script:FD_Win.FindName('FD_LblInfo')
    $lblInfo.Text = $Info
    if (-not $Info) { $lblInfo.Visibility = 'Collapsed' }
    $script:FD_Win.FindName('FD_BtnOk').Content = $OkText
    $grid = $script:FD_Win.FindName('FD_Grid')
    $script:FD_Fields = @($Fields); $script:FD_Ctl = @{}; $script:FD_Validate = $Validate; $script:FD_Result = $null

    $row = 0
    foreach ($f in $script:FD_Fields) {
        $rd = New-Object System.Windows.Controls.RowDefinition
        $rd.Height = [System.Windows.GridLength]::Auto
        $grid.RowDefinitions.Add($rd)
        $val = if ($Values.Contains($f.N) -and $null -ne $Values[$f.N]) { $Values[$f.N] } else { $f.D }

        if ($f.T -ne 'bool') {
            $lbl = New-Object System.Windows.Controls.TextBlock
            $lbl.Text = $f.L + $(if ($f.Req) { ' *' } else { '' })
            $lbl.Margin = '0,6,10,6'; $lbl.TextWrapping = 'Wrap'
            [System.Windows.Controls.Grid]::SetRow($lbl, $row)
            [void]$grid.Children.Add($lbl)
        }
        $sp = New-Object System.Windows.Controls.StackPanel
        $sp.Margin = '0,2,0,4'
        [System.Windows.Controls.Grid]::SetRow($sp, $row); [System.Windows.Controls.Grid]::SetColumn($sp, 1)

        switch ($f.T) {
            'bool' {
                $c = New-Object System.Windows.Controls.CheckBox
                $c.Content = $f.L; $c.IsChecked = [bool]$val; $c.Margin = '0,4,0,2'
            }
            { $_ -in 'combo', 'editcombo' } {
                $c = New-Object System.Windows.Controls.ComboBox
                foreach ($o in @($f.O)) {
                    $it = New-Object System.Windows.Controls.ComboBoxItem
                    $it.Content = $o.L; $it.Tag = $o.V
                    [void]$c.Items.Add($it)
                    if ([string]$o.V -eq [string]$val) { $c.SelectedItem = $it }
                }
                if ($f.T -eq 'editcombo') { $c.IsEditable = $true; if (-not $c.SelectedItem) { $c.Text = [string]$val } }
                elseif (-not $c.SelectedItem) {
                    # Onbekende bestaande waarde tonen in plaats van stil vervangen
                    if ($null -ne $val -and [string]$val) {
                        $it = New-Object System.Windows.Controls.ComboBoxItem
                        $it.Content = [string]$val; $it.Tag = [string]$val
                        [void]$c.Items.Add($it); $c.SelectedItem = $it
                    }
                    elseif ($c.Items.Count -gt 0) { $c.SelectedIndex = 0 }
                }
            }
            'checks' {
                $c = New-Object System.Windows.Controls.ListBox
                $c.Height = 150
                $on = @($val | ForEach-Object { [string]$_ })
                foreach ($o in @($f.O)) {
                    $cb = New-Object System.Windows.Controls.CheckBox
                    # TextBlock: een underscore in de naam is geen sneltoets
                    $tb = New-Object System.Windows.Controls.TextBlock
                    $tb.Text = $o.L
                    $cb.Content = $tb; $cb.Tag = $o.V; $cb.IsChecked = ($on -contains [string]$o.V)
                    [void]$c.Items.Add($cb)
                }
            }
            'file' {
                $c = New-Object System.Windows.Controls.TextBox
                $c.IsReadOnly = $true; $c.Height = 28; $c.VerticalContentAlignment = 'Center'; $c.Background = '#FAFAFA'
                $dp = New-Object System.Windows.Controls.DockPanel
                $b = New-Object System.Windows.Controls.Button
                $b.Content = 'Bladeren...'; $b.Margin = '8,0,0,0'; $b.Tag = $f.N
                [System.Windows.Controls.DockPanel]::SetDock($b, 'Right')
                $b.Add_Click({
                    $n = [string]$this.Tag
                    $fd = @($script:FD_Fields | Where-Object { $_.N -eq $n })[0]
                    $dlg = New-Object Microsoft.Win32.OpenFileDialog
                    $dlg.Filter = $fd.Filter
                    if ($dlg.ShowDialog($script:FD_Win)) {
                        $script:FD_Ctl[$n].Text = $dlg.FileName
                        # Naam alvast voorstellen op basis van het bestand
                        $nm = $script:FD_Ctl['displayName']
                        if ($nm -and -not $nm.Text.Trim()) { $nm.Text = [IO.Path]::GetFileNameWithoutExtension($dlg.FileName) }
                    }
                })
                [void]$dp.Children.Add($b); [void]$dp.Children.Add($c)
            }
            default {
                $c = New-Object System.Windows.Controls.TextBox
                $c.Text = [string]$val
                if ($f.T -eq 'multi') { $c.Height = 60; $c.AcceptsReturn = $true; $c.TextWrapping = 'Wrap'; $c.VerticalScrollBarVisibility = 'Auto' }
                else { $c.Height = 28; $c.VerticalContentAlignment = 'Center' }
            }
        }
        $script:FD_Ctl[$f.N] = $c
        if ($f.T -eq 'file') { [void]$sp.Children.Add($dp) } else { [void]$sp.Children.Add($c) }
        if ($f.H) {
            $h = New-Object System.Windows.Controls.TextBlock
            $h.Text = $f.H; $h.Foreground = '#5B6573'; $h.FontSize = 11; $h.TextWrapping = 'Wrap'; $h.Margin = '0,2,0,0'
            [void]$sp.Children.Add($h)
        }
        [void]$grid.Children.Add($sp)
        $row++
    }

    $script:FD_Win.FindName('FD_BtnOk').Add_Click({
        $r = @{}; $errs = @()
        foreach ($f in $script:FD_Fields) {
            $c = $script:FD_Ctl[$f.N]
            switch ($f.T) {
                'bool'      { $r[$f.N] = [bool]$c.IsChecked }
                'combo'     { $r[$f.N] = if ($c.SelectedItem) { [string]$c.SelectedItem.Tag } else { '' } }
                'editcombo' { $r[$f.N] = $c.Text.Trim() }
                'checks'    { $r[$f.N] = @($c.Items | Where-Object { $_.IsChecked } | ForEach-Object { [string]$_.Tag }) }
                'int' {
                    $t = $c.Text.Trim(); $n = 0
                    if (-not $t) { $r[$f.N] = $null }
                    elseif ([int]::TryParse($t, [ref]$n) -and $n -ge $f.Min -and $n -le $f.Max) { $r[$f.N] = $n }
                    else { $errs += "$($f.L): vul een getal in van $($f.Min) t/m $($f.Max)." ; $r[$f.N] = 0 }
                }
                default     { $r[$f.N] = $c.Text.Trim() }
            }
            if ($f.Req -and ($null -eq $r[$f.N] -or [string]$r[$f.N] -eq '')) { $errs += "$($f.L) is verplicht." }
        }
        if ($errs.Count -eq 0 -and $script:FD_Validate) { $errs += @(& $script:FD_Validate $r | Where-Object { $_ }) }
        if ($errs.Count -gt 0) {
            [System.Windows.MessageBox]::Show($script:FD_Win, ($errs -join "`n"), "Controleer de invoer", "OK", "Warning") | Out-Null
            return
        }
        $script:FD_Result = $r
        $script:FD_Win.DialogResult = $true
    })
    [void]$script:FD_Win.ShowDialog()
    return $script:FD_Result
}

function Get-FileBase64 {
    param([string]$Path, [switch]$UnixLines)
    $bytes = [IO.File]::ReadAllBytes($Path)
    if ($UnixLines) {
        # macOS weigert scripts met Windows-regeleinden; ook een BOM breekt de shebang
        $t = [Text.Encoding]::UTF8.GetString($bytes).TrimStart([char]0xFEFF) -replace "`r`n", "`n"
        $bytes = [Text.Encoding]::UTF8.GetBytes($t)
    }
    return [Convert]::ToBase64String($bytes)
}

function Get-NameFields {
    param([string]$NameProp = 'displayName')
    New-Field $NameProp 'Name' -Req
    New-Field description 'Description' multi
}

function Get-FeatureUpdateVersions {
    $v = @()
    try {
        $v = @(Get-AllGraphPages -Uri "$script:GraphBeta/deviceManagement/windowsUpdateCatalogItems/microsoft.graph.windowsFeatureUpdateCatalogItem" -Probe |
            ForEach-Object { [string]$_.version } | Where-Object { $_ } | Select-Object -Unique | Sort-Object -Descending)
    } catch { }
    if ($v.Count -eq 0) { $v = @('Windows 11, version 25H2', 'Windows 11, version 24H2', 'Windows 11, version 23H2') }
    return @($v | ForEach-Object { New-Opt $_ $_ })
}

function Get-WindowsAppOptions {
    # Apps die de Enrollment Status Page kan volgen
    $types = 'win32LobApp', 'winGetApp', 'officeSuiteApp', 'windowsMobileMSI', 'windowsUniversalAppX', 'windowsAppX'
    try {
        return @(Get-AllGraphPages -Uri "$script:GraphBeta/deviceAppManagement/mobileApps?`$select=id,displayName" |
            Where-Object { $types -contains (([string]$_.'@odata.type') -replace '#microsoft\.graph\.', '') } |
            Sort-Object { [string]$_.displayName } | ForEach-Object { New-Opt $_.id $_.displayName })
    }
    catch { Write-Log "Apps voor de ESP konden niet opgehaald worden: $($_.Exception.Message)" "warning"; return @() }
}

# Formulieren per type. Fields = velden, Body = waarden -> Graph-body
# ($Edit: alleen velden die gewijzigd mogen worden), Read = Graph-object -> waarden.
$script:Forms = [ordered]@{
    platformScript = @{
        Tab = 'S'; Kind = 'deviceManagementScripts'; OData = ''; Label = 'Platform script (Windows)'
        Fields = {
            New-Field file 'Script (.ps1)' file -H 'Bij bewerken: leeg laten om het huidige script te behouden.'
            Get-NameFields
            New-Field runAsAccount 'Run this script using' combo 'system' @((New-Opt system 'System'), (New-Opt user 'Logged on user'))
            New-Field enforceSignatureCheck 'Enforce script signature check' bool $false
            New-Field runAs64 'Run script in 64 bit PowerShell host' bool $true
        }
        Read = { param($o) @{ displayName = $o.displayName; description = $o.description; runAsAccount = $o.runAsAccount; enforceSignatureCheck = $o.enforceSignatureCheck; runAs64 = (-not $o.runAs32Bit) } }
        Body = {
            param($v, $Edit)
            $b = @{ displayName = $v.displayName; description = $v.description; runAsAccount = $v.runAsAccount; enforceSignatureCheck = $v.enforceSignatureCheck; runAs32Bit = (-not $v.runAs64) }
            if ($v.file) { $b.scriptContent = Get-FileBase64 $v.file; $b.fileName = [IO.Path]::GetFileName($v.file) }
            $b
        }
        Need = @('file')
    }
    remediation = @{
        Tab = 'S'; Kind = 'deviceHealthScripts'; OData = ''; Label = 'Remediation'
        Fields = {
            New-Field file 'Detection script (.ps1)' file -H 'Bij bewerken: leeg laten om het huidige script te behouden.'
            New-Field file2 'Remediation script (.ps1)' file -H 'Optioneel; zonder dit script wordt alleen gedetecteerd.'
            Get-NameFields
            New-Field publisher 'Publisher' text 'Easy Office Online'
            New-Field runAsAccount 'Run this script using' combo 'system' @((New-Opt system 'System'), (New-Opt user 'Logged on user'))
            New-Field enforceSignatureCheck 'Enforce script signature check' bool $false
            New-Field runAs64 'Run script in 64-bit PowerShell' bool $true
        }
        Read = { param($o) @{ displayName = $o.displayName; description = $o.description; publisher = $o.publisher; runAsAccount = $o.runAsAccount; enforceSignatureCheck = $o.enforceSignatureCheck; runAs64 = (-not $o.runAs32Bit) } }
        Body = {
            param($v, $Edit)
            $b = @{ displayName = $v.displayName; description = $v.description; publisher = $v.publisher; runAsAccount = $v.runAsAccount; enforceSignatureCheck = $v.enforceSignatureCheck; runAs32Bit = (-not $v.runAs64) }
            if ($v.file) { $b.detectionScriptContent = Get-FileBase64 $v.file }
            if ($v.file2) { $b.remediationScriptContent = Get-FileBase64 $v.file2 }
            $b
        }
        Need = @('file')
    }
    shellScript = @{
        Tab = 'S'; Kind = 'deviceShellScripts'; OData = ''; Label = 'Shell script (macOS)'
        Fields = {
            New-Field file 'Script (.sh)' file -Filter 'Shell script (*.sh)|*.sh|Alle bestanden|*.*' -H 'Moet met #! beginnen. Bij bewerken: leeg laten om het huidige script te behouden.'
            Get-NameFields
            New-Field runAsAccount 'Run script as' combo 'system' @((New-Opt system 'Root (system)'), (New-Opt user 'Signed-in user'))
            New-Field blockExecutionNotifications 'Hide script notifications on devices' bool $true
            New-Field executionFrequency 'Script frequency' combo 'PT0S' @((New-Opt PT0S 'Not configured (1x)'), (New-Opt PT15M 'Every 15 minutes'), (New-Opt PT30M 'Every 30 minutes'), (New-Opt PT1H 'Every 1 hour'), (New-Opt PT2H 'Every 2 hours'), (New-Opt PT3H 'Every 3 hours'), (New-Opt PT6H 'Every 6 hours'), (New-Opt PT12H 'Every 12 hours'), (New-Opt P1D 'Every 1 day'), (New-Opt P7D 'Every 1 week'))
            New-Field retryCount 'Max number of times to retry' int 3 -Max 3
        }
        Read = $null
        Body = {
            param($v, $Edit)
            $b = @{ displayName = $v.displayName; description = $v.description; runAsAccount = $v.runAsAccount; blockExecutionNotifications = $v.blockExecutionNotifications; executionFrequency = $v.executionFrequency; retryCount = [int]$v.retryCount }
            if ($v.file) { $b.scriptContent = Get-FileBase64 $v.file -UnixLines; $b.fileName = [IO.Path]::GetFileName($v.file) }
            $b
        }
        Need = @('file')
    }
    esp = @{
        Tab = 'E'; Kind = 'deviceEnrollmentConfigurations'; OData = 'windows10EnrollmentCompletionPageConfiguration'; Label = 'Enrollment Status Page'
        Fields = {
            Get-NameFields
            New-Field showInstallationProgress 'Show app and profile configuration progress' bool $true
            New-Field installProgressTimeoutInMinutes 'Show an error when installation takes longer than (minutes)' int 60 -Req -Min 1 -Max 1440
            New-Field customErrorMessage 'Custom message when an error occurs' multi 'De installatie kon niet worden voltooid. Probeer het opnieuw of neem contact op met de servicedesk.'
            New-Field allowLogCollectionOnInstallFailure 'Turn on log collection and diagnostics page for end users' bool $true
            New-Field trackInstallProgressForAutopilotOnly 'Only show page to devices provisioned by out-of-box experience (OOBE)' bool $true
            New-Field installQualityUpdates 'Install Windows quality updates (might restart the device)' bool $false
            New-Field blockDeviceUse 'Block device use until all apps and profiles are installed' bool $true -H 'De volgende drie opties gelden alleen als dit aan staat.'
            New-Field allowDeviceResetOnInstallFailure 'Allow users to reset device if installation error occurs' bool $false
            New-Field allowDeviceUseOnInstallFailure 'Allow users to use device if installation error occurs' bool $false
            New-Field allowNonBlockingAppInstallation 'Only fail selected blocking apps in technician phase' bool $false
            New-Field selectedMobileAppIds 'Block device use until these apps are installed' checks @() (Get-WindowsAppOptions) -H 'Niets aangevinkt = alle verplichte apps (All).'
        }
        Read = {
            param($o)
            $h = @{}
            foreach ($p in 'displayName', 'description', 'showInstallationProgress', 'installProgressTimeoutInMinutes', 'customErrorMessage', 'allowLogCollectionOnInstallFailure',
                          'trackInstallProgressForAutopilotOnly', 'installQualityUpdates', 'allowDeviceResetOnInstallFailure', 'allowDeviceUseOnInstallFailure',
                          'allowNonBlockingAppInstallation', 'selectedMobileAppIds') { $h[$p] = $o[$p] }
            # In Graph heet 'Block device use = No' dat resetten, gebruiken en opnieuw proberen allemaal mag
            $h.blockDeviceUse = -not ($o.allowDeviceResetOnInstallFailure -and $o.allowDeviceUseOnInstallFailure -and -not $o.blockDeviceSetupRetryByUser)
            $h
        }
        Body = {
            param($v, $Edit)
            $b = @{}
            foreach ($p in 'displayName', 'description', 'showInstallationProgress', 'installProgressTimeoutInMinutes', 'customErrorMessage', 'allowLogCollectionOnInstallFailure',
                          'trackInstallProgressForAutopilotOnly', 'installQualityUpdates', 'allowDeviceResetOnInstallFailure', 'allowDeviceUseOnInstallFailure', 'allowNonBlockingAppInstallation') { $b[$p] = $v[$p] }
            $b.selectedMobileAppIds = @($v.selectedMobileAppIds)
            $b.disableUserStatusTrackingAfterFirstUser = $true
            $b.blockDeviceSetupRetryByUser = [bool]$v.blockDeviceUse
            if (-not $v.blockDeviceUse) {
                $b.allowDeviceResetOnInstallFailure = $true; $b.allowDeviceUseOnInstallFailure = $true
                $b.selectedMobileAppIds = @(); $b.allowNonBlockingAppInstallation = $false
            }
            $b
        }
        Need = @()
    }
    platformRestriction = @{
        Tab = 'E'; Kind = 'deviceEnrollmentConfigurations'; OData = 'deviceEnrollmentPlatformRestrictionConfiguration'; Label = 'Device platform restriction'
        Fields = {
            Get-NameFields
            New-Field platformType 'Platform' combo 'windows' @((New-Opt windows 'Windows (MDM)'), (New-Opt ios 'iOS/iPadOS'), (New-Opt mac 'macOS'), (New-Opt androidForWork 'Android Enterprise (work profile)'), (New-Opt android 'Android device administrator')) -NewOnly
            New-Field platformBlocked 'Block platform' bool $false
            New-Field personalDeviceEnrollmentBlocked 'Block personally owned devices' bool $true
            New-Field osMinimumVersion 'Min OS version' text -H 'Leeg = geen minimum. Windows bijv. 10.0.22631'
            New-Field osMaximumVersion 'Max OS version' text
        }
        Read = {
            param($o)
            $r = $o.platformRestriction
            @{ displayName = $o.displayName; description = $o.description; platformType = $o.platformType; platformBlocked = $r.platformBlocked
               personalDeviceEnrollmentBlocked = $r.personalDeviceEnrollmentBlocked; osMinimumVersion = $r.osMinimumVersion; osMaximumVersion = $r.osMaximumVersion }
        }
        Body = {
            param($v, $Edit, $Old)
            $r = @{ '@odata.type' = '#microsoft.graph.deviceEnrollmentPlatformRestriction'; platformBlocked = $v.platformBlocked
                    personalDeviceEnrollmentBlocked = $v.personalDeviceEnrollmentBlocked; osMinimumVersion = $v.osMinimumVersion; osMaximumVersion = $v.osMaximumVersion
                    blockedManufacturers = @(); blockedSkus = @() }
            if ($Edit -and $Old) {
                $r.blockedManufacturers = @($Old.platformRestriction.blockedManufacturers | Where-Object { $_ })
                $r.blockedSkus = @($Old.platformRestriction.blockedSkus | Where-Object { $_ })
            }
            $b = @{ displayName = $v.displayName; description = $v.description; platformRestriction = $r }
            if (-not $Edit) { $b.platformType = $v.platformType }
            $b
        }
        Need = @()
    }
    limitRestriction = @{
        Tab = 'E'; Kind = 'deviceEnrollmentConfigurations'; OData = 'deviceEnrollmentLimitConfiguration'; Label = 'Device limit restriction'
        Fields = { Get-NameFields; New-Field limit 'Device limit (1-15)' int 5 -Req -Min 1 -Max 15 }
        Read = $null
        Body = { param($v, $Edit) @{ displayName = $v.displayName; description = $v.description; limit = [int]$v.limit } }
        Need = @()
    }
    updateRing = @{
        Tab = 'P'; Kind = 'deviceConfigurations'; OData = 'windowsUpdateForBusinessConfiguration'; Label = 'Update ring for Windows'
        Fields = {
            Get-NameFields
            New-Field microsoftUpdateServiceAllowed 'Microsoft product updates: Allow' bool $true
            New-Field driversAllowed 'Windows drivers: Allow' bool $true
            New-Field qualityUpdatesDeferralPeriodInDays 'Quality update deferral period (days)' int 7 -Max 30
            New-Field featureUpdatesDeferralPeriodInDays 'Feature update deferral period (days)' int 0 -Max 365 -H 'Zet op 0 als je Feature update policies gebruikt.'
            New-Field allowWindows11Upgrade 'Upgrade Windows 10 devices to latest Windows 11 release' bool $false
            New-Field featureUpdatesRollbackWindowInDays 'Feature update uninstall period (2-60 days)' int 10 -Req -Min 2 -Max 60
            New-Field automaticUpdateMode 'Automatic update behavior' combo 'windowsDefault' @((New-Opt windowsDefault 'Reset to default'), (New-Opt autoInstallAtMaintenanceTime 'Auto install at maintenance time (active hours 08-17)'), (New-Opt notifyDownload 'Notify download')) -NewOnly
            New-Field deadlineForQualityUpdatesInDays 'Deadline for quality updates (days)' int 3 -Max 30 -H 'Deadlines leeg laten = niet instellen.'
            New-Field deadlineForFeatureUpdatesInDays 'Deadline for feature updates (days)' int 7 -Max 30
            New-Field deadlineGracePeriodInDays 'Grace period (days)' int 2 -Max 7
        }
        Read = {
            param($o)
            $h = @{ driversAllowed = (-not $o.driversExcluded) }
            foreach ($p in 'displayName', 'description', 'microsoftUpdateServiceAllowed', 'qualityUpdatesDeferralPeriodInDays', 'featureUpdatesDeferralPeriodInDays', 'allowWindows11Upgrade',
                          'featureUpdatesRollbackWindowInDays', 'deadlineForQualityUpdatesInDays', 'deadlineForFeatureUpdatesInDays', 'deadlineGracePeriodInDays') {
                # Leeg tonen i.p.v. de standaardwaarde, anders zou opslaan iets toevoegen
                $h[$p] = if ($null -eq $o[$p]) { '' } else { $o[$p] }
            }
            $h
        }
        Body = {
            param($v, $Edit)
            $b = @{ driversExcluded = (-not $v.driversAllowed) }
            foreach ($p in 'displayName', 'description', 'microsoftUpdateServiceAllowed', 'qualityUpdatesDeferralPeriodInDays', 'featureUpdatesDeferralPeriodInDays', 'allowWindows11Upgrade',
                          'featureUpdatesRollbackWindowInDays', 'deadlineForQualityUpdatesInDays', 'deadlineForFeatureUpdatesInDays', 'deadlineGracePeriodInDays') { $b[$p] = $v[$p] }
            if (-not $Edit) {
                $b.automaticUpdateMode = $v.automaticUpdateMode
                $b.deliveryOptimizationMode = 'userDefined'; $b.prereleaseFeatures = 'userDefined'; $b.businessReadyUpdatesOnly = 'userDefined'
                $b.userPauseAccess = 'enabled'; $b.userWindowsUpdateScanAccess = 'enabled'; $b.updateNotificationLevel = 'defaultNotifications'
                if ($v.automaticUpdateMode -eq 'autoInstallAtMaintenanceTime') {
                    $b.installationSchedule = @{ '@odata.type' = '#microsoft.graph.windowsUpdateActiveHoursInstall'; activeHoursStart = '08:00:00.0000000'; activeHoursEnd = '17:00:00.0000000' }
                }
            }
            $b
        }
        Need = @()
    }
    featureUpdate = @{
        Tab = 'U'; Kind = 'windowsFeatureUpdateProfiles'; OData = ''; Label = 'Feature update'
        Fields = {
            Get-NameFields
            New-Field featureUpdateVersion 'Feature update to deploy' editcombo '' (Get-FeatureUpdateVersions) -Req
            New-Field installFeatureUpdatesOptional 'Make available to users as an optional update' bool $false
            New-Field installLatestWindows10OnWindows11IneligibleDevice 'When a device isn''t capable of running Windows 11, install the latest Windows 10 feature update' bool $false
        }
        Read = $null
        Body = { param($v, $Edit) @{ displayName = $v.displayName; description = $v.description; featureUpdateVersion = $v.featureUpdateVersion; installFeatureUpdatesOptional = $v.installFeatureUpdatesOptional; installLatestWindows10OnWindows11IneligibleDevice = $v.installLatestWindows10OnWindows11IneligibleDevice } }
        Need = @()
    }
    driverUpdate = @{
        Tab = 'U'; Kind = 'windowsDriverUpdateProfiles'; OData = ''; Label = 'Driver update'
        Fields = {
            Get-NameFields
            New-Field approvalType 'Approval method' combo 'automatic' @((New-Opt automatic 'Automatically approve all recommended driver updates'), (New-Opt manual 'Manually approve and deploy driver updates')) -NewOnly
            New-Field deploymentDeferralInDays 'Make updates available after (days)' int 7 -Max 30 -H 'Alleen van toepassing bij automatisch goedkeuren.'
        }
        Read = $null
        Body = {
            param($v, $Edit, $Old)
            $b = @{ displayName = $v.displayName; description = $v.description }
            $mode = if ($Edit) { [string]$Old.approvalType } else { $v.approvalType; $b.approvalType = $v.approvalType }
            if ($mode -eq 'automatic') { $b.deploymentDeferralInDays = [int]$v.deploymentDeferralInDays }
            $b
        }
        Need = @()
    }
    winCompliance = @{
        Tab = 'C'; Kind = 'deviceCompliancePolicies'; OData = 'windows10CompliancePolicy'; Label = 'Compliance policy (Windows)'
        Fields = {
            Get-NameFields
            New-Field graceDays 'Mark device noncompliant after (days)' int 0 -Max 365 -NewOnly -H '0 = direct.'
            New-Field bitLockerEnabled 'Require BitLocker' bool $true
            New-Field secureBootEnabled 'Require Secure Boot to be enabled on the device' bool $true
            New-Field codeIntegrityEnabled 'Require code integrity' bool $false
            New-Field storageRequireEncryption 'Require encryption of data storage on device' bool $false
            New-Field tpmRequired 'Trusted Platform Module (TPM): Require' bool $true
            New-Field activeFirewallRequired 'Firewall: Require' bool $true
            New-Field antivirusRequired 'Antivirus: Require' bool $true
            New-Field antiSpywareRequired 'Antispyware: Require' bool $true
            New-Field defenderEnabled 'Microsoft Defender Antimalware: Require' bool $false
            New-Field rtpEnabled 'Real-time protection: Require' bool $false
            New-Field signatureOutOfDate 'Defender security intelligence up-to-date: Require' bool $false
            New-Field osMinimumVersion 'Minimum OS version' text -H 'Bijv. 10.0.22631.0; leeg = geen minimum.'
            New-Field osMaximumVersion 'Maximum OS version' text
        }
        Read = $null
        Body = {
            param($v, $Edit)
            $b = @{}
            foreach ($p in 'displayName', 'description', 'bitLockerEnabled', 'secureBootEnabled', 'codeIntegrityEnabled', 'storageRequireEncryption', 'tpmRequired', 'activeFirewallRequired',
                          'antivirusRequired', 'antiSpywareRequired', 'defenderEnabled', 'rtpEnabled', 'signatureOutOfDate') { $b[$p] = $v[$p] }
            foreach ($p in 'osMinimumVersion', 'osMaximumVersion') { $b[$p] = if ($v[$p]) { $v[$p] } else { $null } }
            if (-not $Edit) { $b.scheduledActionsForRule = @(New-BlockRule ([int]$v.graceDays)) }
            $b
        }
        Need = @()
    }
}

function Test-FormNeed {
    # Scriptbestanden zijn alleen bij aanmaken verplicht
    param($Form, $V, [bool]$Edit)
    foreach ($n in $Form.Need) {
        if ($Edit) { continue }
        if ($null -eq $V[$n] -or [string]$V[$n] -eq '') { 'Kies een scriptbestand.' }
    }
}

function Add-ItemToTab {
    # Voegt een net aangemaakt item toe aan de lijst en selecteert het, zonder
    # openstaande wijzigingen op andere items kwijt te raken.
    param($Ctx, [string]$Kind, $Raw)
    if (-not $Ctx.Table) { [void](Invoke-LoadItems $Ctx) }
    $r = ConvertTo-Hash $Raw
    $h = @{}; foreach ($k in $r.Keys) { $h[$k] = $r[$k] }
    $h['assignments'] = @()
    $it = ConvertTo-Item $script:Kinds[$Kind] $h
    $e = Split-Assignments -Assignments @()
    $Ctx.Data[$it.Key] = [pscustomobject]@{ Item = $it; Include = $e.Include; Exclude = $e.Exclude; Other = $e.Other; Dirty = $false }
    Reset-Editor $Ctx
    Build-MainTable $Ctx
    Select-TabItem $Ctx $it.Key
    return $it
}

function Select-TabItem {
    param($Ctx, [string]$Key)
    $find = { foreach ($rv in $Ctx.Grid.Items) { if ([string]$rv.Row['Key'] -eq $Key) { return $rv } } }
    $hit = & $find
    if (-not $hit -and $Ctx.Data.ContainsKey($Key)) {
        # Weggefilterd door zoekveld of toewijzingsfilter
        $Ctx.TxtFilter.Text = ''
        if ($Ctx.CmbShow) { $Ctx.CmbShow.SelectedIndex = 0 }
        $hit = & $find
    }
    if ($hit) { $Ctx.Grid.SelectedItem = $hit; $Ctx.Grid.ScrollIntoView($hit) }
}

function Invoke-NewItem {
    param($Ctx, [string]$FormKey)
    if (-not (Test-Connected)) { return }
    $f = $script:Forms[$FormKey]
    Enter-Busy "Formulier voorbereiden..."
    try { $fields = @(& $f.Fields) } finally { Exit-Busy }
    $script:FormCheck = @{ Form = $f; Edit = $false }
    $v = Show-FormDialog -Title "$($f.Label) aanmaken" -Fields $fields -OkText 'Aanmaken' `
        -Info 'Toewijzen doe je na het aanmaken rechts in het scherm; het nieuwe item wordt automatisch geselecteerd.' `
        -Validate { param($r) Test-FormNeed $script:FormCheck.Form $r $script:FormCheck.Edit }
    if (-not $v) { return }
    Enter-Busy "$($f.Label) aanmaken..."
    $new = $null
    try {
        $body = & $f.Body $v $false $null
        if ($f.OData) { $body['@odata.type'] = "#microsoft.graph.$($f.OData)" }
        $new = Invoke-Graph -Uri "$script:GraphBeta/$($script:Kinds[$f.Kind].Base)/$($f.Kind)" -Method POST -Body $body
        Write-Log "$($f.Label) '$($v.displayName)' aangemaakt (id $($new.id))" "success"
    }
    catch {
        Set-Status "Aanmaken mislukt" "error"
        Show-Msg "Aanmaken mislukt:`n$($_.Exception.Message)" "Fout" "OK" "Error" | Out-Null
        return
    }
    finally { Exit-Busy }
    [void](Add-ItemToTab $Ctx $f.Kind $new)
    Set-Status "'$($v.displayName)' aangemaakt - nog niet toegewezen" "success"
}

function Get-FormForItem {
    param($Item)
    foreach ($f in $script:Forms.Values) {
        if ($f.Kind -eq $Item.Kind -and (-not $f.OData -or $f.OData -eq $Item.ODataType)) { return $f }
    }
    return $null
}

function Invoke-EditItem {
    param($Ctx)
    if (-not $Ctx.SelectedKey) { return }
    $d = $Ctx.Data[$Ctx.SelectedKey]; $item = $d.Item
    if ($item.NoDelete) { Show-Msg "'$($item.Name)' is een standaard- of Microsoft-item en kan hier niet bewerkt worden." "Bewerken" | Out-Null; return }
    $f = Get-FormForItem $item
    $nameProp = $script:Kinds[$item.Kind].NameProp
    $fields = @(); $obj = $null
    Enter-Busy "Gegevens ophalen..."
    try {
        $obj = Invoke-Graph -Uri (Get-ItemUri $item)
        $fields = if ($f) { @(& $f.Fields | Where-Object { -not $_.NewOnly }) } else { @(Get-NameFields $nameProp) }
    }
    catch { Show-Msg "Ophalen mislukt:`n$($_.Exception.Message)" "Fout" "OK" "Error" | Out-Null; return }
    finally { Exit-Busy }

    $vals = @{}
    if ($f -and $f.Read) { $vals = & $f.Read $obj }
    else { foreach ($x in $fields) { $vals[$x.N] = if ($null -ne $obj[$x.N]) { $obj[$x.N] } else { '' } } }
    # Een lege checkbox-waarde betekent 'uit', niet de standaardwaarde van het formulier
    foreach ($x in $fields) { if ($x.T -eq 'bool') { $vals[$x.N] = ($vals[$x.N] -eq $true) } }

    $info = if ($f) { '' } else { 'Voor dit type kun je hier de naam en beschrijving wijzigen; de instellingen zelf wijzig je in de Intune-portal.' }
    $script:FormCheck = @{ Form = $(if ($f) { $f } else { @{ Need = @() } }); Edit = $true }
    $v = Show-FormDialog -Title "$($item.TypeLabel) bewerken" -Fields $fields -Values $vals -Info $info `
        -Validate { param($r) Test-FormNeed $script:FormCheck.Form $r $script:FormCheck.Edit }
    if (-not $v) { return }
    Enter-Busy "Opslaan..."
    try {
        $body = if ($f) { & $f.Body $v $true $obj } else { @{ $nameProp = $v[$nameProp]; description = $v.description } }
        if ($obj.'@odata.type') { $body['@odata.type'] = [string]$obj.'@odata.type' }
        Invoke-Graph -Uri (Get-ItemUri $item) -Method PATCH -Body $body | Out-Null
        $item.Name = [string]$v[$nameProp]
        $row = $Ctx.Table.Rows.Find($item.Key)
        if ($row) { $row['Naam'] = $item.Name }
        Update-Editor $Ctx $item.Key
        Write-Log "'$($item.Name)' bijgewerkt" "success"
        Set-Status "'$($item.Name)' bijgewerkt" "success"
    }
    catch {
        Set-Status "Bijwerken mislukt" "error"
        Show-Msg "Bijwerken mislukt:`n$($_.Exception.Message)" "Fout" "OK" "Error" | Out-Null
    }
    finally { Exit-Busy }
}

function Invoke-DuplicateItem {
    param($Ctx)
    if (-not $Ctx.SelectedKey) { return }
    $src = $Ctx.Data[$Ctx.SelectedKey]; $item = $src.Item
    if ($item.NoDelete -or $item.Kind -eq 'intents') { Show-Msg "'$($item.Name)' ($($item.TypeLabel)) kan niet gedupliceerd worden." "Duplicate" | Out-Null; return }
    $v = Show-FormDialog -Title "Duplicate: $($item.Name)" -OkText 'Dupliceren' -Fields @(
        (New-Field displayName 'New name' text "$($item.Name) - kopie" -Req)
        (New-Field asg 'Toewijzingen ook overnemen' bool $false -H 'Komen als niet-opgeslagen wijziging klaar te staan; pas na opslaan actief.')
    )
    if (-not $v) { return }
    Enter-Busy "Dupliceren..."
    $new = $null
    try { $new = New-ItemFromObject -Kind $item.Kind -Source (Get-ItemFull $item) -Name $v.displayName }
    catch {
        Set-Status "Dupliceren mislukt" "error"
        Show-Msg "Dupliceren mislukt:`n$($_.Exception.Message)" "Fout" "OK" "Error" | Out-Null
        return
    }
    finally { Exit-Busy }
    $warn = [int]$new['toolWarnings']
    $n = Add-ItemToTab $Ctx $item.Kind $new
    if ($v.asg) {
        $dst = $Ctx.Data[$n.Key]
        foreach ($side in 'Include', 'Exclude') { foreach ($e in $src.$side) { [void]$dst.$side.Add((Copy-Entry $e)) } }
        $dst.Dirty = ($dst.Include.Count + $dst.Exclude.Count) -gt 0
        Update-Both $Ctx $n.Key
    }
    Write-Log "'$($item.Name)' gedupliceerd naar '$($v.displayName)'" "success"
    if ($warn -gt 0) {
        Set-Status "Gedupliceerd, maar $warn onderdeel/onderdelen niet overgenomen - zie log" "error"
        Show-Msg "De kopie is aangemaakt, maar $warn onderdeel/onderdelen konden niet overgenomen worden. Zie het log." "Duplicate" "OK" "Warning" | Out-Null
    }
    else { Set-Status "Gedupliceerd naar '$($v.displayName)'" "success" }
}

function Copy-Entry {
    param($E)
    $t = $null
    if ($E.Target) { $t = @{}; foreach ($k in @($E.Target.Keys)) { $t[$k] = $E.Target[$k] } }
    return New-Entry -Id $E.Id -Name $E.Name -Intent $E.Intent -IsGroup $E.IsGroup -Target $t -Settings $E.Settings `
        -FilterId $E.FilterId -FilterType $E.FilterType -Schedule $E.Schedule -RunRemediation $E.RunRemediation
}

function Invoke-ExportItems {
    param($Ctx)
    $keys = @($Ctx.SelectedKeys)
    if ($keys.Count -eq 0) { return }
    Add-Type -AssemblyName System.Windows.Forms
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = "Kies de map voor de JSON-export ($($keys.Count) item(s))"
    if ($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }
    $ok = 0; $fail = 0
    Enter-Busy "Exporteren..."
    try {
        foreach ($k in $keys) {
            $it = $Ctx.Data[$k].Item
            Set-Status "Exporteren ($($ok + $fail + 1)/$($keys.Count)): $($it.Name)"
            try { [void](Backup-Policy -Item $it -Folder $dlg.SelectedPath); $ok++ }
            catch { $fail++; Write-Log "Export van '$($it.Name)' mislukt: $($_.Exception.Message)" "error" }
        }
    }
    finally { Exit-Busy }
    Write-Log "$ok item(s) geexporteerd naar $($dlg.SelectedPath)" "success"
    Set-Status "$ok geexporteerd, $fail mislukt" $(if ($fail) { 'error' } else { 'success' })
}

function Get-JsonKind {
    # Onderdeel van een exportbestand; oudere backups hebben nog geen toolKind
    param($O)
    if ($O.toolKind) { return [string]$O.toolKind }
    if ($O.settings -and $O.platforms) { return 'configurationPolicies' }
    $t = [string]$O.'@odata.type'
    if ($t -like '*CompliancePolicy') { return 'deviceCompliancePolicies' }
    if ($t -like '*Configuration' -and $t -notlike '*Enrollment*' -and $t -notlike '*App*') { return 'deviceConfigurations' }
    return ''
}

function Invoke-ImportJson {
    # Maakt nieuwe items aan uit exports/backups. Ieder bestand komt op het
    # tabblad terecht waar het onderdeel bij hoort.
    param($Ctx)
    if (-not (Test-Connected)) { return }
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Filter = "JSON (*.json)|*.json"; $dlg.Multiselect = $true
    if (Test-Path -LiteralPath $script:BackupRoot) { $dlg.InitialDirectory = $script:BackupRoot }
    if (-not $dlg.ShowDialog($script:Window)) { return }

    $list = @(); $bad = @()
    foreach ($p in $dlg.FileNames) {
        $leaf = [IO.Path]::GetFileName($p)
        try { $o = Get-Content -LiteralPath $p -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $bad += "- $leaf`: geen geldige JSON"; continue }
        $kind = Get-JsonKind $o
        if (-not $kind -or -not $script:Kinds.Contains($kind)) { $bad += "- $leaf`: onbekend type"; continue }
        $list += [pscustomobject]@{ File = $leaf; Obj = $o; Kind = $kind; Name = [string]$o.($script:Kinds[$kind].NameProp) }
    }
    if ($list.Count -eq 0) { Show-Msg "Niets te importeren:`n`n$($bad -join "`n")" "Import from JSON" "OK" "Warning" | Out-Null; return }

    $mg = Get-MgContext
    $txt = (@($list | Select-Object -First 20 | ForEach-Object { "- $($_.Name)  [$($script:Kinds[$_.Kind].Label)]" }) -join "`n")
    if ($list.Count -gt 20) { $txt += "`n... en nog $($list.Count - 20)" }
    if ($bad.Count) { $txt += "`n`nOvergeslagen:`n$($bad -join "`n")" }
    $q = "$($list.Count) item(s) aanmaken in tenant $($mg.TenantId)?`nAccount: $($mg.Account)`n`n$txt`n`nEr worden altijd NIEUWE items gemaakt, zonder toewijzingen."
    if ((Show-Msg $q "Import from JSON" "YesNo" "Question") -ne 'Yes') { return }

    $ok = 0; $fail = 0; $warn = 0; $tabs = @{}
    Enter-Busy "Importeren..."
    try {
        foreach ($x in $list) {
            Set-Status "Importeren ($($ok + $fail + 1)/$($list.Count)): $($x.Name)"
            try {
                $new = New-ItemFromObject -Kind $x.Kind -Source $x.Obj -Name $x.Name
                if ([int]$new['toolWarnings'] -gt 0) { $warn++ }
                $tabs[$script:Kinds[$x.Kind].Tab] += @([pscustomobject]@{ Kind = $x.Kind; Raw = $new })
                Write-Log "Geimporteerd: '$($x.Name)'" "success"
                $ok++
            }
            catch { $fail++; Write-Log "Import van '$($x.Name)' ($($x.File)) mislukt: $($_.Exception.Message)" "error" }
        }
    }
    finally { Exit-Busy }
    # Alleen tabbladen bijwerken die al geladen zijn (of waar je nu bent)
    foreach ($t in $tabs.Keys) {
        $c = $script:Tabs[$t]
        if (-not $c.Table -and $t -ne $Ctx.Prefix) { continue }
        foreach ($n in $tabs[$t]) { [void](Add-ItemToTab $c $n.Kind $n.Raw) }
    }
    Set-Status "$ok geimporteerd, $fail mislukt" $(if ($fail) { 'error' } else { 'success' })
    if ($fail -or $warn) { Show-Msg "$ok geimporteerd, $fail mislukt, $warn onvolledig. Zie het log voor details." "Import from JSON" "OK" "Warning" | Out-Null }
}

function Invoke-EditSchedule {
    # Schema van de geselecteerde include-regel (Remediations)
    param($Ctx)
    if (-not $Ctx.SelectedKey) { return }
    $d = $Ctx.Data[$Ctx.SelectedKey]
    if ($d.Item.Kind -ne 'deviceHealthScripts') { Show-Msg "Een schema geldt alleen voor Remediations." "Schedule" | Out-Null; return }
    if (-not $Ctx.IncGrid.SelectedItem) { Show-Msg "Selecteer eerst een regel in Include." "Schedule" | Out-Null; return }
    $e = $d.Include[[int]$Ctx.IncGrid.SelectedItem.Row['Idx']]
    $s = if ($e.Schedule) { $e.Schedule } else { New-DefaultSchedule }
    $type = switch -Wildcard ([string]$s.'@odata.type') { '*Hourly*' { 'Hourly' } '*RunOnce*' { 'RunOnce' } default { 'Daily' } }
    $v = Show-FormDialog -Title "Schedule - $($e.Name)" -OkText 'Toepassen' -Info 'Wordt pas doorgevoerd na opslaan.' -Values @{
        type = $type; interval = $s.interval; time = (([string]$s.time) -replace '^(\d\d:\d\d).*$', '$1'); date = [string]$s.date; useUtc = [bool]$s.useUtc; run = [bool]$e.RunRemediation
    } -Fields @(
        (New-Field type 'Frequency' combo 'Daily' @((New-Opt Hourly 'Hourly'), (New-Opt Daily 'Daily'), (New-Opt RunOnce 'Once')))
        (New-Field interval 'Repeats every (hours/days)' int 1 -Min 1 -Max 23 -H 'Uren bij Hourly, dagen bij Daily.')
        (New-Field time 'Start time (HH:mm)' text '09:00')
        (New-Field date 'Date (yyyy-MM-dd)' text -H 'Alleen voor Once.')
        (New-Field useUtc 'UTC' bool $false)
        (New-Field run 'Run remediation script' bool $true -H 'Uit = alleen detecteren.')
    ) -Validate {
        param($r)
        $x = [datetime]::MinValue; $ci = [Globalization.CultureInfo]::InvariantCulture
        if ($null -eq $r.interval -and $r.type -ne 'RunOnce') { 'Vul een interval in.' }
        if ($r.type -ne 'Hourly' -and -not [datetime]::TryParseExact($r.time, 'HH:mm', $ci, 'None', [ref]$x)) { 'Tijd moet HH:mm zijn, bijvoorbeeld 09:00.' }
        if ($r.type -eq 'RunOnce' -and -not [datetime]::TryParseExact($r.date, 'yyyy-MM-dd', $ci, 'None', [ref]$x)) { 'Datum moet yyyy-MM-dd zijn.' }
    }
    if (-not $v) { return }
    $n = @{ '@odata.type' = "#microsoft.graph.deviceHealthScript$($v.type)Schedule"; interval = $(if ($v.type -eq 'RunOnce') { 1 } else { [int]$v.interval }) }
    if ($v.type -ne 'Hourly') { $n.useUtc = $v.useUtc; $n.time = "$($v.time):00" }
    if ($v.type -eq 'RunOnce') { $n.date = $v.date }
    $e.Schedule = $n; $e.RunRemediation = $v.run
    $d.Dirty = $true
    Write-Log "Schema van '$($e.Name)' op '$($d.Item.Name)': $(Format-Schedule $n)" "info"
    Update-Both $Ctx $Ctx.SelectedKey
}

function Initialize-NewMenu {
    # Vult het menu van de knop '+ Nieuw' met de formulieren van dit tabblad
    param($Ctx)
    if (-not $Ctx.BtnNew) { return }
    $m = New-Object System.Windows.Controls.ContextMenu
    foreach ($k in $script:Forms.Keys) {
        if ($script:Forms[$k].Tab -ne $Ctx.Prefix) { continue }
        $mi = New-Object System.Windows.Controls.MenuItem
        $mi.Header = $script:Forms[$k].Label; $mi.Tag = "$($Ctx.Prefix)|$k"
        $mi.Add_Click({ $p = ([string]$this.Tag).Split('|'); Invoke-NewItem $script:Tabs[$p[0]] $p[1] })
        [void]$m.Items.Add($mi)
    }
    if ($Ctx.Prefix -eq 'E') {
        $mi = New-Object System.Windows.Controls.MenuItem
        $mi.Header = 'Autopilot deployment profile (tabblad Autopilot)'
        $mi.Add_Click({ $script:MainTabs.SelectedItem = $script:TabAutopilot; $script:APTabs.SelectedIndex = 0 })
        [void]$m.Items.Add($mi)
    }
    if ($m.Items.Count -gt 0) { [void]$m.Items.Add((New-Object System.Windows.Controls.Separator)) }
    $mi = New-Object System.Windows.Controls.MenuItem
    $mi.Header = 'Import from JSON...'; $mi.Tag = $Ctx.Prefix
    $mi.Add_Click({ Invoke-ImportJson (Get-Ctx $this) })
    [void]$m.Items.Add($mi)
    $Ctx.BtnNew.ContextMenu = $m
    $Ctx.BtnNew.Add_Click({ $this.ContextMenu.PlacementTarget = $this; $this.ContextMenu.Placement = 'Bottom'; $this.ContextMenu.IsOpen = $true })
}

#endregion

#region --- Assignments-overzicht ---

$script:OverviewTabXaml = @'
<DockPanel>
  <Border DockPanel.Dock="Top" Background="White" Padding="8,8,8,2" BorderBrush="#E0E0E0" BorderThickness="0,0,0,1">
    <StackPanel>
      <WrapPanel>
        <Button x:Name="O_BtnLoadAll" Content="Alles laden" Style="{StaticResource BtnBlue}" ToolTip="Laadt alle onderdelen (policies, apps, compliance, scripts, enrollment, updates, app protection)"/>
        <Button x:Name="O_BtnRefresh" Content="Overzicht verversen" Style="{StaticResource BtnGray}" ToolTip="Bouwt het overzicht opnieuw op uit de al geladen tabbladen, incl. niet-opgeslagen wijzigingen"/>
        <Button x:Name="O_BtnGroup" Content="Filter op groep..." Style="{StaticResource BtnPurple}" ToolTip="Toont alles wat aan 1 groep is toegewezen"/>
        <Button x:Name="O_BtnReplace" Content="Groep kopieren / vervangen..." Style="{StaticResource BtnPurple}" ToolTip="Zet overal waar groep A is toegewezen ook groep B erbij, of vervang A door B"/>
        <Button x:Name="O_BtnSaveAll" Content="Alle wijzigingen opslaan" Style="{StaticResource BtnGreen}" ToolTip="Slaat openstaande wijzigingen van alle tabbladen op"/>
        <Button x:Name="O_BtnExport" Content="Exporteren naar CSV" Style="{StaticResource BtnBlue}"/>
      </WrapPanel>
      <WrapPanel>
        <TextBlock Text="Toon:" VerticalAlignment="Center" Margin="0,0,6,6"/>
        <ComboBox x:Name="O_CmbShow" Width="210" Margin="0,0,12,6"/>
        <TextBlock Text="Zoeken:" VerticalAlignment="Center" Margin="0,0,6,6"/>
        <TextBox x:Name="O_TxtFilter" Width="240" Height="28" VerticalContentAlignment="Center" Margin="0,0,10,6" ToolTip="Zoekt in naam, type, groep en filter"/>
        <Button x:Name="O_BtnClearGroup" Style="{StaticResource BtnGray}" Visibility="Collapsed" ToolTip="Groepsfilter wissen"/>
        <TextBlock x:Name="O_LblCount" VerticalAlignment="Center" Foreground="Gray" Margin="0,0,0,6"/>
      </WrapPanel>
    </StackPanel>
  </Border>
  <DataGrid x:Name="O_Grid" SelectionMode="Single" BorderThickness="0" ToolTip="Dubbelklik om naar het item te gaan">
    <DataGrid.Columns>
      <DataGridTextColumn Header="Onderdeel"  Binding="{Binding Onderdeel}" Width="165" ElementStyle="{StaticResource CellText}"/>
      <DataGridTextColumn Header="Type"       Binding="{Binding Type}"      Width="175" ElementStyle="{StaticResource CellText}"/>
      <DataGridTextColumn Header="Naam"       Binding="{Binding Naam}"      Width="2*"  ElementStyle="{StaticResource CellText}"/>
      <DataGridTextColumn Header="Assignment" Binding="{Binding Richting}"  Width="100" ElementStyle="{StaticResource CellText}"/>
      <DataGridTextColumn Header="Groep"      Binding="{Binding Groep}"     Width="2*"  ElementStyle="{StaticResource CellText}"/>
      <DataGridTextColumn Header="Intent"     Binding="{Binding Intent}"    Width="110" ElementStyle="{StaticResource CellText}"/>
      <DataGridTextColumn Header="Filter"     Binding="{Binding Filter}"    Width="*"   ElementStyle="{StaticResource CellText}"/>
      <DataGridTextColumn Header="Status"     Binding="{Binding Status}"    Width="120" ElementStyle="{StaticResource CellStatus}"/>
    </DataGrid.Columns>
  </DataGrid>
</DockPanel>
'@

function Initialize-OverviewTab {
    $script:OV = @{ Table = $null; GroupId = '' }
    foreach ($n in 'O_BtnLoadAll', 'O_BtnRefresh', 'O_BtnGroup', 'O_BtnReplace', 'O_BtnSaveAll', 'O_BtnExport', 'O_CmbShow', 'O_TxtFilter', 'O_BtnClearGroup', 'O_LblCount', 'O_Grid') {
        Set-Variable -Scope Script -Name $n -Value $script:Window.FindName($n)
    }
    foreach ($t in 'Alles', 'Alleen toegewezen', 'Niet toegewezen', 'Alle gebruikers / Alle apparaten', 'Alleen excludes', 'Onbekende / verwijderde groep', 'Niet opgeslagen') { [void]$script:O_CmbShow.Items.Add($t) }
    $script:O_CmbShow.SelectedIndex = 0
    $script:O_BtnLoadAll.Add_Click({ Invoke-LoadAllTabs })
    $script:O_BtnRefresh.Add_Click({ Build-Overview })
    $script:O_CmbShow.Add_SelectionChanged({ Update-OverviewFilter })
    $script:O_TxtFilter.Add_TextChanged({ Update-OverviewFilter })
    $script:O_BtnClearGroup.Add_Click({ $script:OV.GroupId = ''; $script:O_BtnClearGroup.Visibility = 'Collapsed'; Update-OverviewFilter })
    $script:O_BtnGroup.Add_Click({
        if (-not (Test-Connected)) { return }
        $g = Show-GroupPicker
        if (-not $g) { return }
        $script:OV.GroupId = [string]$g.id
        $script:O_BtnClearGroup.Content = "Groep: $($g.displayName)  X"
        $script:O_BtnClearGroup.Visibility = 'Visible'
        Build-Overview
    })
    $script:O_BtnReplace.Add_Click({ Invoke-CopyGroupAssignments })
    $script:O_BtnSaveAll.Add_Click({ Invoke-SaveAllTabs })
    $script:O_BtnExport.Add_Click({ Export-Overview })
    $script:O_Grid.Add_MouseDoubleClick({
        $rv = $script:O_Grid.SelectedItem
        if (-not $rv -or -not (Test-IsRowClick $_.OriginalSource)) { return }
        $c = $script:Tabs[[string]$rv.Row['Tab']]
        $script:MainTabs.SelectedItem = $c.TabItem
        Select-TabItem $c ([string]$rv.Row['Key'])
    })
}

function Get-DirtyCount {
    $n = 0
    foreach ($c in $script:Tabs.Values) { $n += @($c.Data.Values | Where-Object { $_.Dirty }).Count }
    return $n
}

function Invoke-LoadAllTabs {
    if (-not (Test-Connected)) { return }
    $n = Get-DirtyCount
    if ($n -gt 0 -and (Show-Msg "Er zijn $n item(s) met niet-opgeslagen wijzigingen. Die gaan verloren bij opnieuw laden. Doorgaan?" "Alles laden" "YesNo" "Warning") -ne 'Yes') { return }
    $failed = @()
    foreach ($p in $script:TabDefs.Keys) {
        if (-not (Invoke-LoadItems $script:Tabs[$p])) { $failed += $script:TabDefs[$p].Header }
    }
    Build-Overview
    if ($failed.Count) { Set-Status "Niet volledig geladen: $($failed -join ', ') - zie log" "error" }
    else { Set-Status "Alle onderdelen geladen" "success" }
}

function Build-Overview {
    $t = New-Table @('Tab', 'Key', 'Onderdeel', 'Type', 'Naam', 'Richting', 'Groep', 'GroupId', 'Intent', 'Filter', 'Status')
    foreach ($p in $script:TabDefs.Keys) {
        $c = $script:Tabs[$p]
        foreach ($kv in $c.Data.GetEnumerator()) {
            $d = $kv.Value
            $st = if ($d.Dirty) { '* niet opgeslagen' } else { '' }
            $add = {
                param($Dir, $Grp, $Gid, $Int, $Flt)
                [void]$t.Rows.Add($p, $kv.Key, $script:TabDefs[$p].Header, $d.Item.TypeLabel, $d.Item.Name, $Dir, $Grp, $Gid, $Int, $Flt, $st)
            }
            foreach ($side in 'Include', 'Exclude') {
                foreach ($e in $d.$side) {
                    $int = if ($c.IsApp) { Get-AppIntentLabel $e.Intent } else { '' }
                    & $add $side $e.Name $e.Id $int ((Format-FilterShort $e).Trim('[', ']'))
                }
            }
            foreach ($o in $d.Other) { & $add 'Overig' (([string]$o.target.'@odata.type') -replace '#microsoft\.graph\.', '') '' '' '' }
            if (($d.Include.Count + $d.Exclude.Count + $d.Other.Count) -eq 0) {
                & $add 'Geen' $(if ($d.Item.Locked) { '(geldt voor iedereen)' } else { '(niet toegewezen)' }) $(if ($d.Item.Locked) { 'locked' } else { '' }) '' ''
            }
        }
    }
    $t.DefaultView.Sort = 'Onderdeel ASC, Naam ASC, Richting DESC'
    $script:OV.Table = $t
    $script:O_Grid.ItemsSource = $t.DefaultView
    Update-OverviewFilter
}

function Update-OverviewFilter {
    if (-not $script:OV.Table) { return }
    $parts = @()
    switch ($script:O_CmbShow.SelectedIndex) {
        1 { $parts += "Richting <> 'Geen'" }
        2 { $parts += "Richting = 'Geen' AND GroupId = ''" }
        3 { $parts += "GroupId IN ('allUsers','allDevices')" }
        4 { $parts += "Richting = 'Exclude'" }
        5 { $parts += "Groep = '(onbekende groep)'" }
        6 { $parts += "Status <> ''" }
    }
    if ($script:OV.GroupId) { $parts += "GroupId = '$($script:OV.GroupId)'" }
    $f = $script:O_TxtFilter.Text.Trim()
    if ($f) {
        $l = ConvertTo-LikeLiteral $f
        $parts += "(Naam LIKE '*$l*' OR Type LIKE '*$l*' OR Onderdeel LIKE '*$l*' OR Groep LIKE '*$l*' OR Filter LIKE '*$l*')"
    }
    $v = $script:OV.Table.DefaultView
    $v.RowFilter = $parts -join ' AND '
    $txt = "$($v.Count) van $($script:OV.Table.Rows.Count) regels"
    $miss = @($script:TabDefs.Keys | Where-Object { -not $script:Tabs[$_].Table } | ForEach-Object { $script:TabDefs[$_].Header })
    if ($miss.Count) { $txt += "   (nog niet geladen: $($miss -join ', '))" }
    $script:O_LblCount.Text = $txt
}

function Export-Overview {
    if (-not $script:OV.Table -or $script:OV.Table.DefaultView.Count -eq 0) { Show-Msg "Er is niets om te exporteren. Klik eerst op 'Alles laden'." "Export" | Out-Null; return }
    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Filter = "CSV-bestand (*.csv)|*.csv"; $dlg.FileName = "Intune-assignments_$(Get-Date -Format 'yyyy-MM-dd').csv"
    if (-not $dlg.ShowDialog($script:Window)) { return }
    try {
        @(foreach ($rv in $script:OV.Table.DefaultView) {
            $o = [ordered]@{}
            foreach ($c in 'Onderdeel', 'Type', 'Naam', 'Richting', 'Groep', 'GroupId', 'Intent', 'Filter', 'Status') { $o[$c] = $rv.Row[$c] }
            [pscustomobject]$o
        }) | Export-Csv -LiteralPath $dlg.FileName -Delimiter ';' -NoTypeInformation -Encoding UTF8
        Write-Log "Overzicht geexporteerd naar $($dlg.FileName)" "success"
        Set-Status "Overzicht geexporteerd" "success"
    }
    catch { Show-Msg "Exporteren mislukt:`n$($_.Exception.Message)" "Fout" "OK" "Error" | Out-Null }
}

function Invoke-CopyGroupAssignments {
    # Groep B krijgt dezelfde toewijzingen als groep A (zelfde richting, intent,
    # filter en schema). Staat klaar als niet-opgeslagen wijziging.
    if (-not (Test-Connected)) { return }
    if (@($script:Tabs.Values | Where-Object { $_.Table }).Count -eq 0) { Show-Msg "Klik eerst op 'Alles laden'." "Groep kopieren" | Out-Null; return }
    $a = Show-GroupPicker -Title 'BRONGROEP: van welke groep de toewijzingen overnemen?'
    if (-not $a) { return }
    $b = Show-GroupPicker -Title "DOELGROEP: welke groep krijgt de toewijzingen van '$($a.displayName)'?"
    if (-not $b) { return }
    if ($a.id -eq $b.id) { Show-Msg "Bron en doel zijn dezelfde groep." "Groep kopieren" | Out-Null; return }
    $hits = @(foreach ($p in $script:TabDefs.Keys) {
        $c = $script:Tabs[$p]
        foreach ($d in $c.Data.Values) { foreach ($s in 'Include', 'Exclude') { foreach ($e in @($d.$s)) { if ($e.Id -eq $a.id) { [pscustomobject]@{ Ctx = $c; D = $d; Side = $s; E = $e } } } } }
    })
    if ($hits.Count -eq 0) { Show-Msg "'$($a.displayName)' is nergens toegewezen in de geladen onderdelen." "Groep kopieren" | Out-Null; return }
    $r = Show-Msg ("'$($a.displayName)' staat op $($hits.Count) plek(ken).`n`nJa = '$($b.displayName)' TOEVOEGEN naast de bestaande groep`n" +
        "Nee = '$($a.displayName)' VERVANGEN door '$($b.displayName)'`n`nEr wordt nog niets opgeslagen; controleer eerst het overzicht.") "Groep kopieren / vervangen" "YesNoCancel" "Question"
    if ($r -notin 'Yes', 'No') { return }
    $n = 0; $skip = 0
    foreach ($h in $hits) {
        $other = if ($h.Side -eq 'Include') { 'Exclude' } else { 'Include' }
        if (@($h.D.$other | Where-Object { $_.Id -eq $b.id }).Count -gt 0) {
            # Nooit stil een include in een exclude veranderen of andersom
            $skip++; Write-Log "'$($h.D.Item.Name)' overgeslagen: '$($b.displayName)' staat daar al in $other" "warning"; continue
        }
        if (@($h.D.$($h.Side) | Where-Object { $_.Id -eq $b.id }).Count -eq 0) {
            $e = Copy-Entry $h.E
            $e.Id = [string]$b.id; $e.Name = [string]$b.displayName; $e.Target = $null
            [void]$h.D.$($h.Side).Add($e)
        }
        elseif ($r -eq 'Yes') { continue }
        if ($r -eq 'No') { $h.D.$($h.Side).Remove($h.E) }
        $h.D.Dirty = $true; $n++
        Update-GridRow $h.Ctx $h.D.Item.Key
        if ($h.Ctx.SelectedKey -eq $h.D.Item.Key) { Update-Editor $h.Ctx $h.D.Item.Key }
    }
    Build-Overview
    $script:O_CmbShow.SelectedIndex = 6
    Write-Log "$n item(s) aangepast voor '$($b.displayName)', $skip overgeslagen (nog niet opgeslagen)" "success"
    Set-Status "$n item(s) klaargezet, $skip overgeslagen - klik op 'Alle wijzigingen opslaan' om door te voeren" "success"
}

function Invoke-SaveAllTabs {
    $todo = @(foreach ($p in $script:TabDefs.Keys) { $c = $script:Tabs[$p]; foreach ($k in @($c.Data.Keys)) { if ($c.Data[$k].Dirty) { [pscustomobject]@{ Ctx = $c; Key = $k } } } })
    if ($todo.Count -eq 0) { Show-Msg "Geen openstaande wijzigingen." "Opslaan" | Out-Null; return }
    $per = @($todo | Group-Object { $_.Ctx.Prefix } | ForEach-Object { "- $($script:TabDefs[$_.Name].Header): $($_.Count)" }) -join "`n"
    if ((Show-Msg "$($todo.Count) item(s) met wijzigingen opslaan in tenant $((Get-MgContext).TenantId)?`n`n$per" "Bevestigen" "YesNo" "Question") -ne 'Yes') { return }
    $ok = 0; $fail = 0
    Enter-Busy "Opslaan..."
    try {
        foreach ($x in $todo) {
            Set-Status "Opslaan ($($ok + $fail + 1)/$($todo.Count))..."
            Save-OneItem -Ctx $x.Ctx -Key $x.Key
            if ($x.Ctx.Data[$x.Key].Dirty) { $fail++ } else { $ok++ }
        }
    }
    finally { Exit-Busy }
    # Alles opgeslagen: het filter "Niet opgeslagen" zou een lege lijst tonen
    if (-not $fail -and $script:O_CmbShow.SelectedIndex -eq 6) { $script:O_CmbShow.SelectedIndex = 0 }
    Build-Overview
    Set-Status "$ok opgeslagen, $fail mislukt" $(if ($fail) { 'error' } else { 'success' })
    if ($fail) { Show-Msg "$fail item(s) niet opgeslagen; die staan nog als 'niet opgeslagen' in het overzicht. Zie het log voor de reden." "Opslaan" "OK" "Warning" | Out-Null }
}

#endregion

#region --- Autopilot: state ---

$script:ProfilesUri     = "$script:GraphBeta/deviceManagement/windowsAutopilotDeploymentProfiles"
$script:GroupCache      = @{}
$script:TagCounts       = $null
$script:QueueData       = @{}
$script:QTable          = $null
$script:ExistingData    = @{}
$script:ExistingAssign  = @{}
$script:ETable          = $null
$script:EditKey         = $null
$script:APEditId        = $null   # id van het bestaande profiel dat in het formulier bewerkt wordt
$script:CreatedProfiles = @{}     # wachtrij-key -> al aangemaakt profiel (voor herstart na een fout)
$script:TemplateProfile = $null   # bestaand profiel uit de tenant als sjabloon
$script:BackupDir       = Join-Path $env:LOCALAPPDATA "IntuneAutopilotProfielenTool"
$script:FormLoading     = $false
$script:LastAutoName    = ""
$script:LastAutoGroup   = ""

#endregion

#region --- Autopilot: groepen en group tags ---

function Get-GroupInfo {
    param([string]$Id)
    if ($script:GroupCache.ContainsKey($Id)) { return $script:GroupCache[$Id] }
    try {
        $g = Invoke-Graph -Uri "$script:GraphRoot/groups/$Id`?`$select=id,displayName,groupTypes,membershipRule"
    }
    catch {
        $g = @{ id = $Id; displayName = "$Id (niet gevonden)"; groupTypes = @(); membershipRule = $null }
    }
    $script:GroupCache[$Id] = $g
    return $g
}

function Get-TagsFromRule {
    param([string]$Rule)
    if (-not $Rule) { return @() }
    return @([regex]::Matches($Rule, '\[OrderID\]:([^"'')]+)', 'IgnoreCase') | ForEach-Object { $_.Groups[1].Value.Trim() })
}

function Update-TagDeviceCounts {
    # Aantal Autopilot-apparaten per group tag, voor het overzicht.
    $script:TagCounts = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([System.StringComparer]::OrdinalIgnoreCase)
    try {
        # Geen $select: dit endpoint wijst dat in sommige tenants af met een 400.
        foreach ($d in (Get-AllGraphPages "$script:GraphBeta/deviceManagement/windowsAutopilotDeviceIdentities")) {
            $t = [string]$d.groupTag
            if (-not $t) { continue }
            if ($script:TagCounts.ContainsKey($t)) { $script:TagCounts[$t]++ } else { $script:TagCounts[$t] = 1 }
        }
    }
    catch { Write-Log "Autopilot-apparaten konden niet geteld worden: $($_.Exception.Message)" "warning" }
}

function Get-TagDeviceCount {
    param([string[]]$Tags)
    if (-not $script:TagCounts -or @($Tags).Count -eq 0) { return '' }
    $n = 0
    foreach ($t in $Tags) { if ($script:TagCounts.ContainsKey($t)) { $n += $script:TagCounts[$t] } }
    return [string]$n
}

#endregion

#region --- Autopilot / groep logica ---

function Get-GroupTagRule {
    param([string]$Tag)
    return "(device.devicePhysicalIds -any (_ -eq `"[OrderID]:$Tag`"))"
}

function Get-AutoProfileName { param([string]$Tag) if ($Tag) { return "Autopilot - $Tag" } return "" }
function Get-AutoGroupName   { param([string]$Tag) if ($Tag) { return "Autopilot Devices - $Tag" } return "" }

function New-QueueItem {
    # Normaliseert een (bijv. uit JSON geladen) object naar een volledig item
    # met standaardwaarden voor ontbrekende velden.
    param($Src)
    $d = [ordered]@{
        Name = ""; Description = ""; GroupTag = ""; GroupName = ""
        JoinType = "azureAD"; Mode = "userDriven"; DeviceType = "windowsPc"
        ConvertDevices = $true; Locale = "os-default"; SkipKeyboard = $true
        HideEula = $true; HidePrivacy = $true; HideEscape = $true
        UserType = "standard"; Preprov = $false
        UseNameTemplate = $false; NameTemplate = ""; SkipAdCheck = $false
    }
    if ($Src) {
        foreach ($k in @($d.Keys)) {
            $v = $Src.$k
            if ($null -ne $v) { $d[$k] = $v }
        }
    }
    return [pscustomobject]$d
}

function Test-NameTemplate {
    param([string]$T)
    if (-not $T) { return "Apparaatnaam-sjabloon is leeg." }
    $hasSerial = $T -match '%SERIAL%'
    $hasRand   = $T -match '%RAND:\d+%'
    if ($hasSerial -and $hasRand) { return "Gebruik %SERIAL% of %RAND:x%, niet allebei." }
    $randLen = 0
    foreach ($m in [regex]::Matches($T, '%RAND:(\d+)%')) { $randLen += [int]$m.Groups[1].Value }
    $static = ($T -replace '%SERIAL%', '') -replace '%RAND:\d+%', ''
    if ($static -notmatch '^[A-Za-z0-9-]*$') {
        return "Apparaatnaam-sjabloon mag alleen letters, cijfers en koppeltekens bevatten (plus %SERIAL% of %RAND:x%)."
    }
    if (($static.Length + $randLen) -gt 15) { return "Apparaatnaam-sjabloon levert meer dan 15 tekens op." }
    if ($hasSerial -and $static.Length -ge 15) { return "Geen ruimte meer over voor %SERIAL% (max. 15 tekens)." }
    if (-not $hasSerial -and -not $hasRand -and $static -match '^\d+$') { return "Apparaatnaam mag niet alleen uit cijfers bestaan." }
    return $null
}

function Test-QueueItem {
    param($It, [string]$IgnoreKey)
    $errs = @()
    if (-not $It.Name)                    { $errs += "Naam profiel is verplicht." }
    elseif ($It.Name.Length -gt 200)      { $errs += "Naam profiel is langer dan 200 tekens." }
    if (-not $It.GroupTag)                { $errs += "Group tag is verplicht." }
    elseif ($It.GroupTag -match "[`"']")  { $errs += "Group tag mag geen aanhalingstekens bevatten." }
    if (-not $It.GroupName)               { $errs += "Naam dynamische groep is verplicht." }
    elseif ($It.GroupName.Length -gt 256) { $errs += "Naam dynamische groep is langer dan 256 tekens." }
    if ($It.Locale -notmatch '^(os-default|user-select|[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8})+)$') {
        $errs += "Taal '$($It.Locale)' is ongeldig. Gebruik os-default, user-select of een code als nl-NL."
    }
    if ($It.JoinType -eq 'hybrid' -and $It.Mode -eq 'selfDeploying') {
        $errs += "Self-Deploying wordt niet ondersteund bij Hybrid join."
    }
    if ($It.Mode -eq 'selfDeploying' -and $It.Locale -eq 'user-select') {
        $errs += "Self-Deploying heeft geen gebruiker in de OOBE; kies een vaste taal of os-default in plaats van user-select."
    }
    if ($It.UseNameTemplate -and $It.JoinType -eq 'azureAD') {
        $e = Test-NameTemplate $It.NameTemplate
        if ($e) { $errs += $e }
    }
    foreach ($k in $script:QueueData.Keys) {
        if ($k -eq $IgnoreKey) { continue }
        $o = $script:QueueData[$k]
        if ($o.Name -eq $It.Name)           { $errs += "Er staat al een profiel met naam '$($It.Name)' in de lijst." }
        if ($o.GroupTag -eq $It.GroupTag)   { $errs += "Group tag '$($It.GroupTag)' staat al in de lijst." }
        if ($o.GroupName -eq $It.GroupName) { $errs += "Groep '$($It.GroupName)' staat al in de lijst." }
    }
    return $errs
}

function Get-EspSettings {
    # Zoals nielskok.tech ze meestuurt. Het echte ESP-gedrag regel je met een
    # apart Enrollment Status Page-profiel; dit blok is alleen voor tenants die
    # het profiel zonder dit blok weigeren.
    return [ordered]@{
        '@odata.type'                                    = 'microsoft.graph.windowsEnrollmentStatusScreenSettings'
        hideInstallationProgress                         = $true
        allowDeviceUseBeforeProfileAndAppInstallComplete = $true
        blockDeviceSetupRetryByUser                      = $false
        allowLogCollectionOnInstallFailure               = $true
        customErrorMessage                               = "Er is een fout opgetreden. Neem contact op met uw IT-beheerder."
        installProgressTimeoutInMinutes                  = 60
        allowDeviceUseOnInstallFailure                   = $true
    }
}

function New-ProfileBody {
    # Variant 'current' = de huidige beta-namen (locale, hardwareHashExtraction-
    # Enabled, preprovisioningAllowed, outOfBoxExperienceSetting). 'legacy' =
    # de sinds mei 2024 deprecated namen, alleen als terugval voor tenants die
    # de nieuwe namen (nog) weigeren.
    # hybridAzureADJoinSkipConnectivityCheck bestaat ALLEEN op het hybrid-type
    # (activeDirectory...); meesturen bij Entra join geeft een 400.
    # 'nielskok' = exact de opbouw van nielskok.tech/powershellautomation/
    # create-autopilot-profile-powershell: oude namen, geneste @odata.type,
    # enrollmentStatusScreenSettings, en geen deviceType/roleScopeTagIds.
    param($It, [ValidateSet('current', 'legacy', 'nielskok')][string]$Variant = 'current')
    $self     = $It.Mode -eq 'selfDeploying'
    $hybrid   = $It.JoinType -eq 'hybrid'
    $usage    = if ($self) { 'shared' } else { 'singleUser' }
    $userType = if ($self) { 'standard' } else { $It.UserType }
    $preprov  = [bool]$It.Preprov -and -not $self
    $template = if (-not $hybrid -and $It.UseNameTemplate) { $It.NameTemplate } else { "" }

    if ($Variant -eq 'nielskok') {
        $nk = [ordered]@{
            '@odata.type'       = if ($hybrid) { '#microsoft.graph.activeDirectoryWindowsAutopilotDeploymentProfile' } else { '#microsoft.graph.azureADWindowsAutopilotDeploymentProfile' }
            displayName         = $It.Name
            description         = $It.Description
            language            = $It.Locale
            extractHardwareHash = [bool]$It.ConvertDevices
            enableWhiteGlove    = $preprov
            outOfBoxExperienceSettings = [ordered]@{
                '@odata.type'             = 'microsoft.graph.outOfBoxExperienceSettings'
                hidePrivacySettings       = [bool]$It.HidePrivacy
                hideEULA                  = [bool]$It.HideEula
                userType                  = $userType
                deviceUsageType           = $usage
                skipKeyboardSelectionPage = [bool]$It.SkipKeyboard
                hideEscapeLink            = [bool]$It.HideEscape
            }
            enrollmentStatusScreenSettings = (Get-EspSettings)
        }
        if ($template) { $nk.deviceNameTemplate = $template }
        if ($hybrid) { $nk.hybridAzureADJoinSkipConnectivityCheck = [bool]$It.SkipAdCheck }
        return $nk
    }

    $body = [ordered]@{
        '@odata.type'      = if ($hybrid) { '#microsoft.graph.activeDirectoryWindowsAutopilotDeploymentProfile' } else { '#microsoft.graph.azureADWindowsAutopilotDeploymentProfile' }
        displayName        = $It.Name
        description        = $It.Description
        deviceType         = $It.DeviceType
        deviceNameTemplate = $template
        roleScopeTagIds    = @("0")
    }
    if ($Variant -eq 'current') {
        $body.locale                        = $It.Locale
        $body.hardwareHashExtractionEnabled = [bool]$It.ConvertDevices
        $body.preprovisioningAllowed        = $preprov
        $body.outOfBoxExperienceSetting     = [ordered]@{
            privacySettingsHidden        = [bool]$It.HidePrivacy
            eulaHidden                   = [bool]$It.HideEula
            userType                     = $userType
            deviceUsageType              = $usage
            keyboardSelectionPageSkipped = [bool]$It.SkipKeyboard
            escapeLinkHidden             = [bool]$It.HideEscape
        }
    }
    else {
        $body.language            = $It.Locale
        $body.extractHardwareHash = [bool]$It.ConvertDevices
        $body.enableWhiteGlove    = $preprov
        $body.outOfBoxExperienceSettings = [ordered]@{
            hidePrivacySettings       = [bool]$It.HidePrivacy
            hideEULA                  = [bool]$It.HideEula
            userType                  = $userType
            deviceUsageType           = $usage
            skipKeyboardSelectionPage = [bool]$It.SkipKeyboard
            hideEscapeLink            = [bool]$It.HideEscape
        }
    }
    if ($hybrid) { $body.hybridAzureADJoinSkipConnectivityCheck = [bool]$It.SkipAdCheck }
    return $body
}

function ConvertFrom-Profile {
    # Zet een Graph-profiel om naar een formulier-item (nieuwe property-namen
    # met terugval op de oude).
    param($P)
    $o = $P.outOfBoxExperienceSetting
    $l = $P.outOfBoxExperienceSettings
    function Pick($a, $b, $default) { if ($null -ne $a) { return $a } if ($null -ne $b) { return $b } return $default }

    $usage  = Pick $o.deviceUsageType $l.deviceUsageType 'singleUser'
    $locale = Pick $P.locale $P.language 'os-default'
    if (-not $locale) { $locale = 'os-default' }
    return New-QueueItem ([pscustomobject]@{
        Name            = $P.displayName
        Description     = $P.description
        JoinType        = if ($P.'@odata.type' -like '*activeDirectory*') { 'hybrid' } else { 'azureAD' }
        Mode            = if ($usage -eq 'shared') { 'selfDeploying' } else { 'userDriven' }
        DeviceType      = Pick $P.deviceType $null 'windowsPc'
        ConvertDevices  = [bool](Pick $P.hardwareHashExtractionEnabled $P.extractHardwareHash $false)
        Locale          = $locale
        SkipKeyboard    = [bool](Pick $o.keyboardSelectionPageSkipped $l.skipKeyboardSelectionPage $false)
        HideEula        = [bool](Pick $o.eulaHidden $l.hideEULA $false)
        HidePrivacy     = [bool](Pick $o.privacySettingsHidden $l.hidePrivacySettings $false)
        HideEscape      = [bool](Pick $o.escapeLinkHidden $l.hideEscapeLink $false)
        UserType        = Pick $o.userType $l.userType 'standard'
        Preprov         = [bool](Pick $P.preprovisioningAllowed $P.enableWhiteGlove $false)
        UseNameTemplate = [bool]$P.deviceNameTemplate
        NameTemplate    = [string]$P.deviceNameTemplate
        SkipAdCheck     = [bool]$P.hybridAzureADJoinSkipConnectivityCheck
    })
}

function Get-OrCreateTagGroup {
    param($It, [bool]$Reuse)
    $rule   = Get-GroupTagRule $It.GroupTag
    $filter = [uri]::EscapeDataString("displayName eq '$($It.GroupName -replace "'", "''")'")
    $found  = @(Get-AllGraphPages "$script:GraphRoot/groups?`$filter=$filter&`$select=id,displayName,groupTypes,membershipRule")

    if ($found.Count -gt 1) { throw "Er bestaan $($found.Count) groepen met de naam '$($It.GroupName)'; kies een unieke naam." }
    if ($found.Count -eq 1) {
        $g = $found[0]
        if (-not $Reuse) { throw "Groep '$($It.GroupName)' bestaat al (vink 'Bestaande groep hergebruiken' aan om hem te gebruiken)." }
        $norm = { param($s) ([string]$s -replace '\s', '').ToLowerInvariant() }
        if ((& $norm $g.membershipRule) -ne (& $norm $rule)) {
            Write-Log "Bestaande groep '$($g.displayName)' heeft een andere regel: $($g.membershipRule)" "warning"
        }
        Write-Log "Bestaande groep hergebruikt: $($g.displayName) ($($g.id))" "info"
        return $g
    }

    $nick = ($It.GroupTag -replace '[^A-Za-z0-9]', '')
    if ($nick.Length -gt 40) { $nick = $nick.Substring(0, 40) }
    $nick = "autopilot-$nick-" + ([guid]::NewGuid().ToString('N').Substring(0, 6))
    $body = [ordered]@{
        displayName                   = $It.GroupName
        description                   = "Dynamische Autopilot-apparaatgroep voor group tag '$($It.GroupTag)' (profiel: $($It.Name))"
        mailEnabled                   = $false
        mailNickname                  = $nick
        securityEnabled               = $true
        groupTypes                    = @("DynamicMembership")
        membershipRule                = $rule
        membershipRuleProcessingState = "On"
    }
    $g = Invoke-Graph -Uri "$script:GraphRoot/groups" -Method POST -Body $body
    Write-Log "Dynamische groep aangemaakt: $($g.displayName) ($($g.id))" "success"
    $script:GroupCache[$g.id] = $g
    return $g
}

$script:DeprecatedProps = @('language', 'extractHardwareHash', 'enableWhiteGlove', 'outOfBoxExperienceSettings')
$script:ReadOnlyProps   = @('id', 'createdDateTime', 'lastModifiedDateTime', 'assignments', 'assignedDevices', 'intendedDeploymentProfile')

function Get-TemplateProfile {
    # Een bestaand profiel uit de tenant (meestal via de portal gemaakt) als
    # sjabloon: dat heeft gegarandeerd een opbouw die deze tenant accepteert.
    if ($script:TemplateProfile) { return $script:TemplateProfile }
    $list = @(Get-AllGraphPages "$script:ProfilesUri`?`$select=id,displayName" | Where-Object { $_.displayName -notlike 'ZZ-Diagnose-*' })
    if ($list.Count -eq 0) { return $null }
    $pick = $null
    foreach ($p in ($list | Select-Object -First 5)) {
        $f = Invoke-Graph -Uri "$script:ProfilesUri/$($p.id)"
        if (-not $pick) { $pick = $f }
        if ([string]$f.'@odata.type' -like '*azureAD*') { $pick = $f; break }
    }
    # JSON-rondje: losgekoppelde kopie als PSCustomObject.
    $script:TemplateProfile = $pick | ConvertTo-Json -Depth 10 | ConvertFrom-Json
    Write-Log "Sjabloonprofiel uit de tenant: '$($script:TemplateProfile.displayName)'" "info"
    return $script:TemplateProfile
}

function ConvertTo-PostBody {
    param($Src, [switch]$DropDeprecated)
    $b = [ordered]@{}
    foreach ($pr in $Src.PSObject.Properties) {
        $n = $pr.Name
        if ($n -ne '@odata.type' -and $n -like '*@odata.*') { continue }
        if ($script:ReadOnlyProps -contains $n) { continue }
        if ($DropDeprecated -and $script:DeprecatedProps -contains $n) { continue }
        $b[$n] = $pr.Value
    }
    return $b
}

function New-TenantTemplateBody {
    # Variant 'tenant': het sjabloonprofiel met de instellingen van dit item.
    param($It)
    $t = Get-TemplateProfile
    if (-not $t) { throw "Geen bestaand Autopilot-profiel in de tenant om als sjabloon te gebruiken." }
    $self   = $It.Mode -eq 'selfDeploying'
    $hybrid = $It.JoinType -eq 'hybrid'
    $b = ConvertTo-PostBody $t -DropDeprecated
    $b['@odata.type']                   = if ($hybrid) { '#microsoft.graph.activeDirectoryWindowsAutopilotDeploymentProfile' } else { '#microsoft.graph.azureADWindowsAutopilotDeploymentProfile' }
    $b['displayName']                   = $It.Name
    $b['description']                   = $It.Description
    $b['deviceType']                    = $It.DeviceType
    $b['deviceNameTemplate']            = if (-not $hybrid -and $It.UseNameTemplate) { $It.NameTemplate } else { "" }
    $b['locale']                        = $It.Locale
    $b['hardwareHashExtractionEnabled'] = [bool]$It.ConvertDevices
    $b['preprovisioningAllowed']        = [bool]$It.Preprov -and -not $self
    $o = [ordered]@{}
    if ($b.Contains('outOfBoxExperienceSetting') -and $b['outOfBoxExperienceSetting']) {
        foreach ($pr in $b['outOfBoxExperienceSetting'].PSObject.Properties) { $o[$pr.Name] = $pr.Value }
    }
    $o['privacySettingsHidden']        = [bool]$It.HidePrivacy
    $o['eulaHidden']                   = [bool]$It.HideEula
    $o['userType']                     = if ($self) { 'standard' } else { $It.UserType }
    $o['deviceUsageType']              = if ($self) { 'shared' } else { 'singleUser' }
    $o['keyboardSelectionPageSkipped'] = [bool]$It.SkipKeyboard
    $o['escapeLinkHidden']             = [bool]$It.HideEscape
    $b['outOfBoxExperienceSetting'] = $o
    if ($hybrid) { $b['hybridAzureADJoinSkipConnectivityCheck'] = [bool]$It.SkipAdCheck }
    elseif ($b.Contains('hybridAzureADJoinSkipConnectivityCheck')) { $b.Remove('hybridAzureADJoinSkipConnectivityCheck') }
    return $b
}

function New-AutopilotProfile {
    param($It)
    # Varianten na elkaar; een 400 betekent 'deze body niet', dan de volgende.
    $errs = @()
    foreach ($v in 'current', 'tenant', 'nielskok', 'legacy') {
        try {
            $body = if ($v -eq 'tenant') { New-TenantTemplateBody $It } else { New-ProfileBody $It -Variant $v }
            $p = Invoke-Graph -Uri $script:ProfilesUri -Method POST -Body $body
            if ($v -ne 'current') { Write-Log "Profiel aangemaakt met variant '$v'." "warning" }
            return $p
        }
        catch {
            $errs += "[$v] $($_.Exception.Message)"
            # Bij rechten-, throttling- of serverfouten heeft een andere body geen zin.
            if ($_.Exception.Message -match 'HTTP (401|403|429|5\d\d)') { break }
            Write-Log "Variant '$v' afgewezen, volgende variant proberen..." "warning"
        }
    }
    throw "Intune weigert het profiel ($($errs.Count) varianten geprobeerd, zie log). Gebruik 'Diagnose' om de oorzaak te zoeken."
}

function Invoke-DiagnoseProfile {
    # Intune geeft bij een ongeldige Autopilot-body een kale 400 zonder reden.
    # Test 1-3 bepalen of het aan de tenant/het account ligt (zelfs een kopie
    # van een bestaand profiel geweigerd?). Daarna wordt vanaf een basisprofiel
    # stap voor stap een veld toegevoegd. Testprofielen worden direct verwijderd.
    if (-not (Test-Connected)) { return }
    $sel = $script:APQ_Grid.SelectedItem
    $it  = if ($sel -and $script:QueueData.ContainsKey([string]$sel.Row.Key)) { $script:QueueData[[string]$sel.Row.Key] } else { Get-ItemFromForm }
    if (-not $it.Name) { $it.Name = "Diagnose" }
    $r = Show-Msg "Diagnose voor '$($it.Name)'.`n`nEr worden tijdelijke testprofielen ('ZZ-Diagnose-...') aangemaakt en direct weer verwijderd, zonder toewijzingen.`n`nDoorgaan?" "Diagnose" "YesNo" "Question"
    if ($r -ne 'Yes') { return }

    $full = New-ProfileBody $it -Variant 'current'
    $oobe = $full.outOfBoxExperienceSetting
    $results = [ordered]@{}
    $n = 0

    $tryPost = {
        param([string]$Name, $Body)
        $script:DiagN++
        $Body['displayName'] = "ZZ-Diagnose-$($script:DiagN)-" + ([guid]::NewGuid().ToString('N').Substring(0, 6))
        Set-Status "Diagnose test $($script:DiagN): $Name"
        try {
            $p = Invoke-Graph -Uri $script:ProfilesUri -Method POST -Body $Body
            Write-Log "Diagnose test $($script:DiagN): $Name -> GEACCEPTEERD" "success"
            try { [void](Invoke-Graph -Uri "$script:ProfilesUri/$($p.id)" -Method DELETE) }
            catch { Write-Log "Testprofiel '$($Body['displayName'])' kon niet verwijderd worden; verwijder het handmatig." "warning" }
            return $true
        }
        catch {
            Write-Log "Diagnose test $($script:DiagN): $Name -> GEWEIGERD" "error"
            return $false
        }
    }

    $script:DiagN = 0
    Enter-Busy "Diagnose bezig..."
    try {
        Write-Log "=== Diagnose '$($it.Name)' gestart ===" "info"
        $tpl = $null
        try { $tpl = Get-TemplateProfile } catch { Write-Log "Bestaande profielen konden niet gelezen worden: $($_.Exception.Message)" "warning" }
        if ($tpl) {
            $results['copyExact']  = & $tryPost "Exacte kopie van bestaand profiel '$($tpl.displayName)'" (ConvertTo-PostBody $tpl)
            $results['copyClean']  = & $tryPost "Kopie van '$($tpl.displayName)' zonder deprecated velden" (ConvertTo-PostBody $tpl -DropDeprecated)
            $results['tenant']     = & $tryPost "Kopie van '$($tpl.displayName)' met de instellingen van dit profiel" (New-TenantTemplateBody $it)
        }
        else { Write-Log "Geen bestaand profiel in de tenant; kopie-tests overgeslagen." "warning" }

        # Cumulatief vanaf een basis (type + naam + OOBE User-Driven).
        $steps = @(
            @{ Id = 'base';   Name = "Basis: type + naam + OOBE (User-Driven)"; Keys = @() }
            @{ Id = 'usage';  Name = "+ deviceUsageType '$($oobe.deviceUsageType)' / userType '$($oobe.userType)'"; Keys = @('usage') }
            @{ Id = 'locale'; Name = "+ locale '$($full.locale)'"; Keys = @('locale') }
            @{ Id = 'hash';   Name = "+ hardwareHashExtractionEnabled $($full.hardwareHashExtractionEnabled)"; Keys = @('hardwareHashExtractionEnabled') }
            @{ Id = 'tmpl';   Name = "+ deviceNameTemplate '$($full.deviceNameTemplate)'"; Keys = @('deviceNameTemplate') }
            @{ Id = 'misc';   Name = "+ deviceType / preprovisioning / beschrijving"; Keys = @('deviceType', 'preprovisioningAllowed', 'description', 'hybridAzureADJoinSkipConnectivityCheck') }
            @{ Id = 'scope';  Name = "+ roleScopeTagIds ['0']"; Keys = @('roleScopeTagIds') }
            @{ Id = 'esp';    Name = "+ enrollmentStatusScreenSettings (zoals nielskok.tech)"; Keys = @('esp') }
        )
        $accepted = New-Object System.Collections.Generic.List[string]
        foreach ($s in $steps) {
            $tryKeys = @($accepted) + $s.Keys
            $body = [ordered]@{ '@odata.type' = $full.'@odata.type'; displayName = '' }
            foreach ($k in $tryKeys) { if ($full.Contains($k)) { $body[$k] = $full[$k] } }
            $o = [ordered]@{}
            foreach ($k in $oobe.Keys) { $o[$k] = $oobe[$k] }
            if ($tryKeys -notcontains 'usage') { $o.deviceUsageType = 'singleUser'; $o.userType = 'standard' }
            $body.outOfBoxExperienceSetting = $o
            if ($tryKeys -contains 'esp') { $body.enrollmentStatusScreenSettings = Get-EspSettings }
            $ok = & $tryPost $s.Name $body
            $results[$s.Id] = $ok
            if ($ok) { foreach ($k in $s.Keys) { $accepted.Add($k) } }
        }
        $results['nielskok'] = & $tryPost "Volledige body volgens nielskok.tech" (New-ProfileBody $it -Variant 'nielskok')
    }
    finally { Exit-Busy }

    $names = @{
        usage = "Self-Deploying (deviceUsageType 'shared')"; locale = "taal '$($full.locale)'"; hash = "converteren naar Autopilot"
        tmpl = "naamsjabloon '$($full.deviceNameTemplate)'"; misc = "apparaattype / pre-provisioning / beschrijving"
        scope = "scope tag '0'"; esp = "enrollmentStatusScreenSettings"
    }
    $anyOk = @($results.Values | Where-Object { $_ }).Count -gt 0
    if (-not $anyOk) {
        $msg = "Elke test werd geweigerd" + $(if ($results.Contains('copyExact')) { ", zelfs een exacte kopie van een bestaand profiel uit deze tenant" } else { "" }) +
               ".`n`nDit ligt dus niet aan de instellingen maar aan de tenant, het account of Intune zelf. Controleer:`n" +
               "- of het account de rol Intune Administrator heeft (bij GDAP: of die rol in de relatie zit)`n" +
               "- of je in de Intune-portal met hetzelfde account wel een profiel kunt maken`n" +
               "- de Microsoft 365 / Intune Service Health voor storingen`n`n" +
               "De Activity ID's in de log kun je bij Microsoft Support aanleveren."
    }
    elseif ($results['tenant']) {
        $msg = "Een kopie van het bestaande profiel met jouw instellingen wordt geaccepteerd. 'Alles aanmaken' gebruikt die variant automatisch; probeer het opnieuw."
    }
    elseif ($results['base']) {
        $bad = @($names.Keys | Where-Object { $results.Contains($_) -and -not $results[$_] } | ForEach-Object { $names[$_] })
        $msg = if ($bad.Count) { "Het basisprofiel werkt, maar Intune weigert:`n`n- " + ($bad -join "`n- ") + "`n`nPas deze instelling aan in het formulier en probeer het opnieuw." } else { "Alle losse stappen werken. Probeer 'Alles aanmaken' opnieuw." }
    }
    else {
        $msg = "Sommige tests werkten, maar het basisprofiel niet. Zie de log voor de details per test."
    }
    $summary = ($results.Keys | ForEach-Object { "$_=$(if ($results[$_]) { 'ok' } else { 'X' })" }) -join ', '
    Write-Log "=== Diagnose klaar: $summary ===" $(if ($anyOk) { "info" } else { "warning" })
    Set-Status "Diagnose klaar - zie log" $(if ($anyOk) { "success" } else { "error" })
    Show-Msg $msg "Diagnose" "OK" $(if ($anyOk) { "Information" } else { "Warning" }) | Out-Null
}

function Add-ProfileAssignment {
    param([string]$ProfileId, [string]$GroupId, [switch]$Exclude)
    $targetType = if ($Exclude) { '#microsoft.graph.exclusionGroupAssignmentTarget' } else { '#microsoft.graph.groupAssignmentTarget' }
    $body = [ordered]@{
        '@odata.type' = '#microsoft.graph.windowsAutopilotDeploymentProfileAssignment'
        target        = [ordered]@{
            '@odata.type' = $targetType
            groupId       = $GroupId
        }
    }
    # Een net aangemaakte groep is soms nog niet direct bekend bij Intune;
    # daarom een paar keer opnieuw proberen.
    for ($i = 1; $i -le 4; $i++) {
        try {
            [void](Invoke-Graph -Uri "$script:ProfilesUri/$ProfileId/assignments" -Method POST -Body $body)
            return
        }
        catch {
            if ($i -eq 4) { throw }
            Write-Log "Toewijzing mislukt (poging $i/4), over 5 seconden opnieuw..." "warning"
            Wait-UI 5
        }
    }
}

#endregion

#region --- Autopilot: group tag dialoog ---

$script:TagDialogXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Group tag toewijzen" Width="520" SizeToContent="Height" WindowStartupLocation="CenterOwner"
        ResizeMode="NoResize" ShowInTaskbar="False" Background="White" FontFamily="Segoe UI" FontSize="12">
  <Window.Resources>
{{STYLES}}
  </Window.Resources>
  <StackPanel Margin="14">
    <TextBlock x:Name="APT_LblInfo" TextWrapping="Wrap" Margin="0,0,0,10"/>
    <TextBlock Text="Group tag:" FontWeight="SemiBold" Margin="0,0,0,2"/>
    <TextBox x:Name="APT_TxtTag"/>
    <TextBlock Text="Naam dynamische groep:" Margin="0,4,0,2"/>
    <TextBox x:Name="APT_TxtGroup"/>
    <TextBlock x:Name="APT_LblRule" Style="{StaticResource Hint}" FontFamily="Consolas"/>
    <CheckBox x:Name="APT_ChkReuse" IsChecked="True" Content="Bestaande groep met dezelfde naam hergebruiken"/>
    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,10,0,0">
      <Button x:Name="APT_BtnOk" Content="Aanmaken en toewijzen" Style="{StaticResource BtnGreen}"/>
      <Button Content="Annuleren" Style="{StaticResource BtnGray}" IsCancel="True" Margin="0,0,0,6"/>
    </StackPanel>
  </StackPanel>
</Window>
'@

function Show-TagDialog {
    param([string]$ProfileName)
    $script:APT_Win = ConvertFrom-Xaml ($script:TagDialogXaml.Replace('{{STYLES}}', $script:StylesXaml + $script:APBaseStyles))
    $script:APT_Win.Owner = $script:Window
    foreach ($n in 'APT_LblInfo', 'APT_TxtTag', 'APT_TxtGroup', 'APT_LblRule', 'APT_ChkReuse') {
        Set-Variable -Scope Script -Name $n -Value $script:APT_Win.FindName($n)
    }
    $script:APT_Result   = $null
    $script:APT_LastAuto = ""
    $script:APT_LblInfo.Text = "Er wordt een dynamische apparaatgroep op deze group tag aangemaakt (of een bestaande hergebruikt) en profiel '$ProfileName' wordt eraan toegewezen."

    $script:APT_TxtTag.Add_TextChanged({
        $tag  = $script:APT_TxtTag.Text.Trim()
        $auto = Get-AutoGroupName $tag
        if ($script:APT_TxtGroup.Text -eq $script:APT_LastAuto) { $script:APT_TxtGroup.Text = $auto }
        $script:APT_LastAuto = $auto
        $script:APT_LblRule.Text = if ($tag) { "Regel: " + (Get-GroupTagRule $tag) } else { "" }
    })
    $script:APT_Win.FindName('APT_BtnOk').Add_Click({
        $tag = $script:APT_TxtTag.Text.Trim(); $grp = $script:APT_TxtGroup.Text.Trim()
        if (-not $tag -or -not $grp) {
            [System.Windows.MessageBox]::Show($script:APT_Win, "Vul een group tag en een groepsnaam in.", "Ontbrekend", "OK", "Warning") | Out-Null
            return
        }
        if ($tag -match "[`"']") {
            [System.Windows.MessageBox]::Show($script:APT_Win, "Group tag mag geen aanhalingstekens bevatten.", "Ongeldig", "OK", "Warning") | Out-Null
            return
        }
        $script:APT_Result = [pscustomobject]@{ GroupTag = $tag; GroupName = $grp; Reuse = [bool]$script:APT_ChkReuse.IsChecked }
        $script:APT_Win.DialogResult = $true
    })
    $script:APT_Win.Add_ContentRendered({ [void]$script:APT_TxtTag.Focus() })
    [void]$script:APT_Win.ShowDialog()
    return $script:APT_Result
}

#endregion

#region --- Autopilot: Formulier ---

function Update-FormState {
    $hybrid = (Get-ComboTag $script:APF_CmbJoin) -eq 'hybrid'
    if ($hybrid) { Set-ComboTag $script:APF_CmbMode 'userDriven' }
    $script:APF_CmbMode.IsEnabled = -not $hybrid
    $script:APF_ChkSkipAd.Visibility = if ($hybrid) { 'Visible' } else { 'Collapsed' }

    $self = (Get-ComboTag $script:APF_CmbMode) -eq 'selfDeploying'
    # Self-Deploying: geen gebruiker in OOBE, dus accounttype en
    # pre-provisioning zijn niet van toepassing; alleen Entra join.
    $script:APF_CmbUserType.IsEnabled = -not $self
    $script:APF_ChkPreprov.IsEnabled  = -not $self
    if ($self) { $script:APF_ChkPreprov.IsChecked = $false }
    $script:APF_CmbJoin.IsEnabled = -not $self -and -not $script:APEditId

    $script:APF_ChkApplyName.IsEnabled = -not $hybrid
    if ($hybrid) { $script:APF_ChkApplyName.IsChecked = $false }
    $script:APF_TxtNameTemplate.IsEnabled = [bool]$script:APF_ChkApplyName.IsChecked
}

function Update-TagDerived {
    # Profiel- en groepsnaam volgen de group tag zolang de gebruiker ze niet
    # zelf heeft aangepast.
    $tag = $script:APF_TxtTag.Text.Trim()
    if ($tag) { $script:APF_LblRule.Text = "Regel: " + (Get-GroupTagRule $tag) }
    else      { $script:APF_LblRule.Text = "Regel: vul een group tag in" }
    if ($script:FormLoading) { return }

    $autoName  = Get-AutoProfileName $tag
    $autoGroup = Get-AutoGroupName $tag
    if ($script:APF_TxtName.Text -eq $script:LastAutoName)   { $script:APF_TxtName.Text  = $autoName }
    if ($script:APF_TxtGroup.Text -eq $script:LastAutoGroup) { $script:APF_TxtGroup.Text = $autoGroup }
    $script:LastAutoName  = $autoName
    $script:LastAutoGroup = $autoGroup
}

function Get-ItemFromForm {
    return New-QueueItem ([pscustomobject]@{
        Name            = $script:APF_TxtName.Text.Trim()
        Description     = $script:APF_TxtDesc.Text.Trim()
        GroupTag        = $script:APF_TxtTag.Text.Trim()
        GroupName       = $script:APF_TxtGroup.Text.Trim()
        JoinType        = Get-ComboTag $script:APF_CmbJoin
        Mode            = Get-ComboTag $script:APF_CmbMode
        DeviceType      = Get-ComboTag $script:APF_CmbDeviceType
        ConvertDevices  = [bool]$script:APF_ChkConvert.IsChecked
        Locale          = $script:APF_CmbLocale.Text.Trim()
        SkipKeyboard    = [bool]$script:APF_ChkKeyboard.IsChecked
        HideEula        = [bool]$script:APF_ChkEula.IsChecked
        HidePrivacy     = [bool]$script:APF_ChkPrivacy.IsChecked
        HideEscape      = [bool]$script:APF_ChkEscape.IsChecked
        UserType        = Get-ComboTag $script:APF_CmbUserType
        Preprov         = [bool]$script:APF_ChkPreprov.IsChecked
        UseNameTemplate = [bool]$script:APF_ChkApplyName.IsChecked
        NameTemplate    = $script:APF_TxtNameTemplate.Text.Trim()
        SkipAdCheck     = [bool]$script:APF_ChkSkipAd.IsChecked
    })
}

function Set-FormFromItem {
    param($It)
    $script:FormLoading = $true
    try {
        $script:APF_TxtTag.Text   = $It.GroupTag
        $script:APF_TxtName.Text  = $It.Name
        $script:APF_TxtDesc.Text  = $It.Description
        $script:APF_TxtGroup.Text = $It.GroupName
        Set-ComboTag $script:APF_CmbJoin       $It.JoinType
        Set-ComboTag $script:APF_CmbMode       $It.Mode
        Set-ComboTag $script:APF_CmbDeviceType $It.DeviceType
        Set-ComboTag $script:APF_CmbUserType   $It.UserType
        $script:APF_CmbLocale.Text            = $It.Locale
        $script:APF_ChkConvert.IsChecked      = [bool]$It.ConvertDevices
        $script:APF_ChkKeyboard.IsChecked     = [bool]$It.SkipKeyboard
        $script:APF_ChkEula.IsChecked         = [bool]$It.HideEula
        $script:APF_ChkPrivacy.IsChecked      = [bool]$It.HidePrivacy
        $script:APF_ChkEscape.IsChecked       = [bool]$It.HideEscape
        $script:APF_ChkPreprov.IsChecked      = [bool]$It.Preprov
        $script:APF_ChkApplyName.IsChecked    = [bool]$It.UseNameTemplate
        $script:APF_TxtNameTemplate.Text      = $It.NameTemplate
        $script:APF_ChkSkipAd.IsChecked       = [bool]$It.SkipAdCheck
    }
    finally { $script:FormLoading = $false }
    $script:LastAutoName  = Get-AutoProfileName $It.GroupTag
    $script:LastAutoGroup = Get-AutoGroupName $It.GroupTag
    Update-TagDerived
    Update-FormState
}

function Reset-Form {
    $script:APEditId = $null
    foreach ($c in $script:APF_TxtTag, $script:APF_TxtGroup, $script:APF_CmbDeviceType) { $c.IsEnabled = $true }
    $script:EditKey = $null
    Set-FormFromItem (New-QueueItem $null)
    $script:APF_LblTitle.Text   = "Nieuw profiel"
    $script:APF_BtnAdd.Content  = "Toevoegen aan lijst"
    [void]$script:APF_TxtTag.Focus()
}

#endregion

#region --- Autopilot: Wachtrij ---

function Get-JoinLabel { param([string]$J) if ($J -eq 'hybrid') { return 'Hybrid' } return 'Entra' }
function Get-ModeLabel { param([string]$M) if ($M -eq 'selfDeploying') { return 'Self-Deploying' } return 'User-Driven' }

function Get-QueueRow {
    param([string]$Key)
    $rows = $script:QTable.Select("Key = '$Key'")
    if ($rows.Count -gt 0) { return $rows[0] }
    return $null
}

function Set-QueueRow {
    param([string]$Key, $It, [string]$Status)
    $row = Get-QueueRow $Key
    if (-not $row) {
        $row = $script:QTable.NewRow()
        $row.Key = $Key
        $script:QTable.Rows.Add($row)
    }
    $row.Naam     = $It.Name
    $row.GroupTag = $It.GroupTag
    $row.Groep    = $It.GroupName
    $row.Join     = Get-JoinLabel $It.JoinType
    $row.Modus    = Get-ModeLabel $It.Mode
    if ($Status) { $row.Status = $Status }
    Update-QueueCount
}

function Set-QueueStatus {
    param([string]$Key, [string]$Status)
    $row = Get-QueueRow $Key
    if ($row) { $row.Status = $Status }
    Update-UI
}

function Update-QueueCount {
    $n    = $script:QTable.Rows.Count
    $open = @($script:QTable.Rows | Where-Object { $_.Status -ne 'Aangemaakt' }).Count
    $script:APQ_LblCount.Text = "$n in lijst, $open nog aan te maken"
}

function Invoke-AddToQueue {
    $it = Get-ItemFromForm
    if ($script:EditKey) {
        $row = Get-QueueRow $script:EditKey
        if ($row -and ($row.Status -eq 'Aangemaakt' -or $script:CreatedProfiles.ContainsKey($script:EditKey))) {
            Show-Msg "Dit profiel is al aangemaakt in de tenant. Wijzig het daar, of maak er een nieuwe regel van via 'Formulier leegmaken'." "Al aangemaakt" "OK" "Warning" | Out-Null
            return
        }
    }
    $errs = @(Test-QueueItem $it $script:EditKey)
    if ($errs.Count -gt 0) {
        Show-Msg ("Controleer het formulier:`n`n- " + ($errs -join "`n- ")) "Ongeldige invoer" "OK" "Warning" | Out-Null
        return
    }
    if ($it.ConvertDevices -eq $false) {
        Write-Log "Let op: '$($it.Name)' converteert bestaande apparaten niet naar Autopilot." "warning"
    }
    if ($script:EditKey) {
        $script:QueueData[$script:EditKey] = $it
        Set-QueueRow $script:EditKey $it 'Nieuw'
        Write-Log "Bijgewerkt in lijst: $($it.Name)" "info"
    }
    else {
        $key = [guid]::NewGuid().ToString()
        $script:QueueData[$key] = $it
        Set-QueueRow $key $it 'Nieuw'
        Write-Log "Toegevoegd aan lijst: $($it.Name) (tag '$($it.GroupTag)')" "info"
    }
    $script:APQ_Grid.UnselectAll()
    Reset-Form
}

function Invoke-QueueSelection {
    $sel = $script:APQ_Grid.SelectedItem
    if (-not $sel) { return }
    $key = [string]$sel.Row.Key
    if (-not $script:QueueData.ContainsKey($key)) { return }
    Reset-Form
    $script:EditKey = $key
    Set-FormFromItem $script:QueueData[$key]
    $script:APF_LblTitle.Text  = "Bewerken: $($script:QueueData[$key].Name)"
    $script:APF_BtnAdd.Content = "Bijwerken in lijst"
}

function Invoke-RemoveFromQueue {
    $sel = $script:APQ_Grid.SelectedItem
    if (-not $sel) { Show-Msg "Selecteer eerst een regel." "Verwijderen" | Out-Null; return }
    $key = [string]$sel.Row.Key
    $script:QueueData.Remove($key)
    $script:CreatedProfiles.Remove($key)
    $sel.Row.Delete()
    $script:QTable.AcceptChanges()
    Reset-Form
    Update-QueueCount
}

function Invoke-SaveList {
    if ($script:QueueData.Count -eq 0) { Show-Msg "De lijst is leeg." "Opslaan" | Out-Null; return }
    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Filter   = "JSON (*.json)|*.json"
    $dlg.FileName = "autopilot-profielen.json"
    if (-not $dlg.ShowDialog($script:Window)) { return }
    $items = foreach ($r in $script:QTable.Rows) { $script:QueueData[[string]$r.Key] }
    ConvertTo-Json -InputObject @($items) -Depth 5 | Set-Content -Path $dlg.FileName -Encoding UTF8
    Write-Log "Lijst opgeslagen: $($dlg.FileName) ($(@($items).Count) profiel(en))" "success"
}

function Save-AutoBackup {
    # Schrijft items naar een JSON met tijdstempel in de back-upmap. Geeft het
    # pad terug, of $null als opslaan mislukt (een back-up mag nooit de actie blokkeren).
    param($Items, [string]$Prefix)
    if (@($Items).Count -eq 0) { return $null }
    try {
        if (-not (Test-Path $script:BackupDir)) { [void](New-Item -ItemType Directory -Path $script:BackupDir -Force) }
        $tenant = ''
        try { $tenant = "-" + (Get-MgContext).TenantId.Substring(0, 8) } catch { }
        $path = Join-Path $script:BackupDir ("{0}{1}-{2}.json" -f $Prefix, $tenant, (Get-Date -Format 'yyyyMMdd-HHmmss'))
        ConvertTo-Json -InputObject @($Items) -Depth 8 | Set-Content -Path $path -Encoding UTF8
        return $path
    }
    catch {
        Write-Log "Back-up opslaan mislukt: $($_.Exception.Message)" "warning"
        return $null
    }
}

function Invoke-OpenBackupDir {
    if (-not (Test-Path $script:BackupDir)) { [void](New-Item -ItemType Directory -Path $script:BackupDir -Force) }
    Start-Process explorer.exe $script:BackupDir
}

function Invoke-ExportExisting {
    # Exporteert de (gefilterde) profielen uit de tenant in hetzelfde formaat
    # als 'Lijst opslaan', zodat je ze met 'Importeren' / 'Lijst laden' terug
    # kunt zetten, in deze of een andere tenant. Toewijzingen en de ruwe
    # Graph-data gaan als naslag mee.
    $rows = @($script:ETable.DefaultView | ForEach-Object { $_.Row })
    if ($rows.Count -eq 0) { Show-Msg "Laad eerst de profielen (en controleer het filter)." "Exporteren" | Out-Null; return }
    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Filter   = "JSON (*.json)|*.json"
    $dlg.FileName = "autopilot-export-$(Get-Date -Format 'yyyyMMdd-HHmm').json"
    if (-not $dlg.ShowDialog($script:Window)) { return }

    $items = @(); $noTag = 0
    foreach ($r in $rows) {
        $id = [string]$r.Key
        $p  = $script:ExistingData[$id]
        if (-not $p) { continue }
        $entries = @($script:ExistingAssign[$id])
        $tagged  = @($entries | Where-Object { $_.Richting -eq 'Include' -and $_.Tags.Count -gt 0 })
        $it = ConvertFrom-Profile $p
        if ($tagged.Count -gt 0) {
            $it.GroupTag  = $tagged[0].Tags[0]
            $it.GroupName = $tagged[0].Groep
        }
        else { $noTag++ }
        $extra = [ordered]@{
            SourceProfileId = $id
            ExtraGroupTags  = @($tagged | ForEach-Object { $_.Tags } | Select-Object -Skip 1)
            Assignments     = @($entries | ForEach-Object { [ordered]@{ Richting = $_.Richting; Groep = $_.Groep; GroupId = $_.GroupId; GroupTag = $_.GroupTag; Regel = $_.Regel } })
            Raw             = $p
        }
        foreach ($k in $extra.Keys) { $it | Add-Member -NotePropertyName $k -NotePropertyValue $extra[$k] }
        $items += $it
    }
    try {
        ConvertTo-Json -InputObject @($items) -Depth 10 | Set-Content -Path $dlg.FileName -Encoding UTF8
    }
    catch { Show-Msg "Exporteren mislukt:`n$($_.Exception.Message)" "Fout" "OK" "Error" | Out-Null; return }
    Write-Log "$($items.Count) profiel(en) geexporteerd naar $($dlg.FileName)" "success"
    if ($noTag -gt 0) {
        Write-Log "$noTag profiel(en) zonder group tag-toewijzing; vul bij importeren zelf een group tag in." "warning"
    }
    Set-Status "$($items.Count) profiel(en) geexporteerd" "success"
}

function Invoke-ImportToQueue {
    Invoke-LoadList
    $script:APTabs.SelectedIndex = 0
}

function Invoke-LoadList {
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Filter = "JSON (*.json)|*.json"
    if (Test-Path $script:BackupDir) { $dlg.InitialDirectory = $script:BackupDir }
    if (-not $dlg.ShowDialog($script:Window)) { return }
    # ConvertFrom-Json geeft in Windows PowerShell 5.1 een JSON-array als 1
    # object door; ForEach-Object pakt hem uit tot losse items.
    try { $data = @(Get-Content -Path $dlg.FileName -Raw -Encoding UTF8 | ConvertFrom-Json | ForEach-Object { $_ }) }
    catch { Show-Msg "Bestand kon niet gelezen worden:`n$($_.Exception.Message)" "Fout" "OK" "Error" | Out-Null; return }

    $added = 0; $skipped = @()
    foreach ($o in $data) {
        $it = New-QueueItem $o
        $errs = @(Test-QueueItem $it $null)
        if ($errs.Count -gt 0) {
            Write-Log "Overgeslagen '$($it.Name)': $($errs -join ' ')" "warning"
            $skipped += "- $($it.Name): $($errs[0])"
            continue
        }
        $key = [guid]::NewGuid().ToString()
        $script:QueueData[$key] = $it
        Set-QueueRow $key $it 'Nieuw'
        $added++
    }
    Write-Log "Lijst geladen: $added toegevoegd, $($skipped.Count) overgeslagen" "success"
    if ($skipped.Count -gt 0) {
        Show-Msg "$added profiel(en) toegevoegd, $($skipped.Count) overgeslagen:`n`n$($skipped -join "`n")" "Lijst geladen" "OK" "Warning" | Out-Null
    }
}

function Invoke-CreateAll {
    if (-not (Test-Connected)) { return }
    $keys = @($script:QTable.Rows | Where-Object { $_.Status -ne 'Aangemaakt' } | ForEach-Object { [string]$_.Key })
    if ($keys.Count -eq 0) { Show-Msg "Er staan geen profielen in de lijst die nog aangemaakt moeten worden." "Aanmaken" | Out-Null; return }

    $ctx = Get-MgContext
    $r = Show-Msg "$($keys.Count) profiel(en) + dynamische groep(en) aanmaken in tenant $($ctx.TenantId)?`n`nAccount: $($ctx.Account)" "Bevestigen" "YesNo" "Question"
    if ($r -ne 'Yes') { return }

    $reuse = [bool]$script:APQ_ChkReuse.IsChecked
    $ok = 0; $fail = 0
    $failedItems = @()
    $bk = Save-AutoBackup -Items @($keys | ForEach-Object { $script:QueueData[$_] }) -Prefix "wachtrij"
    if ($bk) { Write-Log "Back-up van de wachtrij opgeslagen: $bk" "info" }
    Enter-Busy "Bestaande profielen ophalen..."
    try {
        $existing = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($p in (Get-AllGraphPages "$script:ProfilesUri`?`$select=id,displayName")) { [void]$existing.Add([string]$p.displayName) }

        # Fase 1: alle profielen. Pas als die bestaan worden er groepen gemaakt,
        # zodat een geweigerd profiel nooit een losse groep achterlaat.
        Write-Log "=== Fase 1: Autopilot-profielen aanmaken ===" "info"
        $i = 0
        foreach ($key in $keys) {
            $i++
            $it = $script:QueueData[$key]
            Set-Status "Profielen ($i/$($keys.Count)): $($it.Name)..."
            Set-QueueStatus $key 'Bezig...'
            if ($script:CreatedProfiles.ContainsKey($key)) {
                Write-Log "Profiel '$($it.Name)' bestaat al uit een eerdere poging." "info"
                Set-QueueStatus $key 'Profiel aangemaakt, groep volgt'
                continue
            }
            try {
                if ($existing.Contains($it.Name)) { throw "Er bestaat al een Autopilot-profiel met de naam '$($it.Name)'." }
                $prof = New-AutopilotProfile $it
                Write-Log "Profiel aangemaakt: $($prof.displayName) ($($prof.id))" "success"
                [void]$existing.Add($it.Name)
                $script:CreatedProfiles[$key] = $prof
                Set-QueueStatus $key 'Profiel aangemaakt, groep volgt'
            }
            catch {
                $msg = $_.Exception.Message
                Write-Log "$($it.Name): $msg" "error"
                Set-QueueStatus $key "Fout: $msg"
                $failedItems += $it
                $fail++
            }
        }

        # Fase 2: groepen en toewijzingen, alleen voor gelukte profielen.
        $todo = @($keys | Where-Object { $script:CreatedProfiles.ContainsKey($_) })
        if ($todo.Count -gt 0) { Write-Log "=== Fase 2: groepen aanmaken en toewijzen ($($todo.Count)) ===" "info" }
        else { Write-Log "Geen profielen aangemaakt; er worden geen groepen gemaakt." "warning" }
        $i = 0
        foreach ($key in $todo) {
            $i++
            $it   = $script:QueueData[$key]
            $prof = $script:CreatedProfiles[$key]
            Set-Status "Groepen ($i/$($todo.Count)): $($it.GroupName)..."
            try {
                try {
                    $grp = Get-OrCreateTagGroup $it $reuse
                }
                catch {
                    throw "Profiel aangemaakt, maar groep mislukt: $($_.Exception.Message). Klik nogmaals op 'Alles aanmaken' om het af te maken."
                }
                try {
                    Add-ProfileAssignment $prof.id $grp.id
                }
                catch {
                    throw "Profiel en groep aangemaakt, maar toewijzen mislukt: $($_.Exception.Message). Klik nogmaals op 'Alles aanmaken' om het af te maken."
                }
                [void]$script:CreatedProfiles.Remove($key)
                Write-Log "Profiel '$($prof.displayName)' toegewezen aan '$($grp.displayName)'" "success"
                Set-QueueStatus $key 'Aangemaakt'
                $ok++
            }
            catch {
                $msg = $_.Exception.Message
                Write-Log "$($it.Name): $msg" "error"
                Set-QueueStatus $key "Fout: $msg"
                $failedItems += $it
                $fail++
            }
        }
    }
    catch {
        Write-Log "Afgebroken: $($_.Exception.Message)" "error"
        $fail++
    }
    finally {
        Exit-Busy
        Update-QueueCount
    }
    if ($failedItems.Count -gt 0) {
        $fp = Save-AutoBackup -Items $failedItems -Prefix "mislukt"
        if ($fp) { Write-Log "Mislukte profielen opgeslagen in $fp (laadbaar via 'Lijst laden...')" "warning" }
    }
    if ($fail -eq 0) { Set-Status "$ok profiel(en) aangemaakt en toegewezen" "success" }
    else { Set-Status "$ok gelukt, $fail mislukt - zie log" "error" }
}

#endregion

#region --- Autopilot: Bestaande profielen ---

function Get-AssignmentEntries {
    param($P)
    $list = @()
    foreach ($a in @($P.assignments)) {
        $gid = $a.target.groupId
        if (-not $gid) { continue }
        $g    = Get-GroupInfo $gid
        $tags = @(Get-TagsFromRule $g.membershipRule)
        $list += [pscustomobject]@{
            AssignmentId = $a.id
            GroupId      = $gid
            Richting     = if ($a.target.'@odata.type' -like '*exclusion*') { 'Exclude' } else { 'Include' }
            Groep        = $g.displayName
            Tags         = $tags
            GroupTag     = ($tags -join ', ')
            Type         = if (@($g.groupTypes) -contains 'DynamicMembership') { 'Dynamisch' } else { 'Toegewezen' }
            Regel        = [string]$g.membershipRule
            Apparaten    = Get-TagDeviceCount $tags
        }
    }
    return ,$list
}

function Set-ExistingRow {
    param($P)
    $entries = Get-AssignmentEntries $P
    $script:ExistingAssign[$P.id] = $entries
    $inc = @($entries | Where-Object { $_.Richting -eq 'Include' })
    $incTags = @($inc | ForEach-Object { $_.Tags } | Where-Object { $_ } | Select-Object -Unique)

    $rows = $script:ETable.Select("Key = '$($P.id)'")
    if ($rows.Count -gt 0) { $row = $rows[0] }
    else { $row = $script:ETable.NewRow(); $row.Key = $P.id; $script:ETable.Rows.Add($row) }

    $it = ConvertFrom-Profile $P
    $row.Naam       = $P.displayName
    $row.GroupTags  = if ($incTags.Count -gt 0) { $incTags -join ', ' } elseif ($entries.Count -eq 0) { '(niet toegewezen)' } else { '(geen tag)' }
    $row.Apparaten  = Get-TagDeviceCount $incTags
    $row.Groepen    = (@($entries | ForEach-Object { if ($_.Richting -eq 'Exclude') { "(excl) $($_.Groep)" } else { $_.Groep } }) -join '; ')
    $row.Join       = Get-JoinLabel $it.JoinType
    $row.Modus      = Get-ModeLabel $it.Mode
    $row.Toegewezen = if ($inc.Count -gt 0) { '1' } else { '0' }
    $row.Gewijzigd  = if ($P.lastModifiedDateTime) { ([datetime]$P.lastModifiedDateTime).ToLocalTime().ToString('yyyy-MM-dd HH:mm') } else { '' }
}

function Invoke-LoadExisting {
    if (-not (Test-Connected)) { return }
    Enter-Busy "Autopilot-profielen laden..."
    try {
        $profiles = $null
        try {
            $profiles = @(Get-AllGraphPages "$script:ProfilesUri`?`$expand=assignments")
        }
        catch {
            Write-Log "`$expand=assignments niet ondersteund, assignments per profiel ophalen..." "warning"
            $profiles = @(Get-AllGraphPages $script:ProfilesUri)
            foreach ($p in $profiles) {
                $p['assignments'] = @(Get-AllGraphPages "$script:ProfilesUri/$($p.id)/assignments")
            }
        }
        Set-Status "Autopilot-apparaten per group tag tellen..."
        Update-TagDeviceCounts

        $script:ExistingData   = @{}
        $script:ExistingAssign = @{}
        $script:ETable.Rows.Clear()
        foreach ($p in ($profiles | Sort-Object { $_.displayName })) {
            $script:ExistingData[$p.id] = $p
            Set-ExistingRow $p
        }
        Update-ExistingFilter
        Update-Detail
        Set-Status "$($profiles.Count) Autopilot-profiel(en) geladen" "success"
        Write-Log "$($profiles.Count) Autopilot-profiel(en) geladen" "success"
    }
    catch {
        Set-Status "Laden mislukt" "error"
        Show-Msg "Laden mislukt:`n$($_.Exception.Message)" "Fout" "OK" "Error" | Out-Null
    }
    finally { Exit-Busy }
}

function Update-ExistingFilter {
    $parts = @()
    $q = $script:APE_TxtFilter.Text.Trim()
    if ($q) {
        $l = ConvertTo-LikeLiteral $q
        $parts += "(Naam LIKE '*$l*' OR GroupTags LIKE '*$l*' OR Groepen LIKE '*$l*')"
    }
    if ($script:APE_ChkUnassigned.IsChecked) { $parts += "Toegewezen = '0'" }
    $script:ETable.DefaultView.RowFilter = ($parts -join ' AND ')
    $script:APE_LblCount.Text = "$($script:ETable.DefaultView.Count) van $($script:ETable.Rows.Count)"
}

function Get-SelectedProfileId {
    $sel = $script:APE_Grid.SelectedItem
    if ($sel) { return [string]$sel.Row.Key }
    return $null
}

function Select-ExistingRow {
    param([string]$Id)
    foreach ($item in $script:APE_Grid.Items) {
        if ([string]$item.Row.Key -eq $Id) {
            $script:APE_Grid.SelectedItem = $item
            $script:APE_Grid.ScrollIntoView($item)
            return
        }
    }
}

function Update-Detail {
    $script:DTable.Rows.Clear()
    $script:APD_TxtRule.Text = ""
    $id = Get-SelectedProfileId
    if (-not $id -or -not $script:ExistingData.ContainsKey($id)) {
        $script:APD_Panel.IsEnabled  = $false
        $script:APD_LblTitle.Text    = "Selecteer een profiel"
        $script:APD_LblSummary.Text  = "Klik links op een profiel om de instellingen en toewijzingen te zien en te beheren."
        return
    }
    $p  = $script:ExistingData[$id]
    $it = ConvertFrom-Profile $p
    $yn = { param($b) if ($b) { 'ja' } else { 'nee' } }
    $script:APD_Panel.IsEnabled = $true
    $script:APD_LblTitle.Text   = $p.displayName
    $lines = @(
        "Join: $(Get-JoinLabel $it.JoinType)   |   Modus: $(Get-ModeLabel $it.Mode)   |   Taal: $($it.Locale)",
        "Accounttype: $($it.UserType)   |   Naamsjabloon: $(if ($it.NameTemplate) { $it.NameTemplate } else { '-' })",
        "Converteren naar Autopilot: $(& $yn $it.ConvertDevices)   |   Pre-provisioning: $(& $yn $it.Preprov)",
        "EULA verbergen: $(& $yn $it.HideEula)   |   Privacy verbergen: $(& $yn $it.HidePrivacy)   |   Toetsenbord overslaan: $(& $yn $it.SkipKeyboard)"
    )
    if ($p.description) { $lines = @("Beschrijving: $($p.description)") + $lines }
    $script:APD_LblSummary.Text = $lines -join "`n"

    foreach ($e in @($script:ExistingAssign[$id])) {
        $row = $script:DTable.NewRow()
        $row.AssignmentId = $e.AssignmentId
        $row.GroupId      = $e.GroupId
        $row.Richting     = $e.Richting
        $row.Groep        = $e.Groep
        $row.GroupTag     = if ($e.GroupTag) { $e.GroupTag } else { '-' }
        $row.Type         = $e.Type
        $row.Apparaten    = $e.Apparaten
        $row.Regel        = $e.Regel
        $script:DTable.Rows.Add($row)
    }
}

function Update-ExistingProfile {
    # Assignments van 1 profiel opnieuw ophalen en overzicht + detail verversen.
    param([string]$Id)
    $p = $script:ExistingData[$Id]
    $p['assignments'] = @(Get-AllGraphPages "$script:ProfilesUri/$Id/assignments")
    Set-ExistingRow $p
    Update-ExistingFilter
    Select-ExistingRow $Id
    Update-Detail
}

function Invoke-DetailAddTag {
    $id = Get-SelectedProfileId
    if (-not $id) { return }
    $p = $script:ExistingData[$id]
    $r = Show-TagDialog -ProfileName $p.displayName
    if (-not $r) { return }
    Enter-Busy "Group tag '$($r.GroupTag)' toewijzen..."
    try {
        $it  = [pscustomobject]@{ Name = $p.displayName; GroupTag = $r.GroupTag; GroupName = $r.GroupName }
        $grp = Get-OrCreateTagGroup $it $r.Reuse
        if (@($script:ExistingAssign[$id] | Where-Object { $_.GroupId -eq $grp.id }).Count -gt 0) {
            Write-Log "Groep '$($grp.displayName)' is al aan dit profiel toegewezen." "warning"
        }
        else {
            Add-ProfileAssignment $id $grp.id
            Write-Log "Profiel '$($p.displayName)' toegewezen aan '$($grp.displayName)' (tag '$($r.GroupTag)')" "success"
        }
        Update-ExistingProfile $id
        Set-Status "Group tag '$($r.GroupTag)' toegewezen" "success"
    }
    catch {
        Set-Status "Toewijzen mislukt" "error"
        Show-Msg "Toewijzen mislukt:`n$($_.Exception.Message)" "Fout" "OK" "Error" | Out-Null
    }
    finally { Exit-Busy }
}

function Invoke-DetailAddGroup {
    param([switch]$Exclude)
    $id = Get-SelectedProfileId
    if (-not $id) { return }
    $p = $script:ExistingData[$id]
    $title = if ($Exclude) { "Groep zoeken om UIT TE SLUITEN (begint met, min. 2 tekens):" } else { "Groep zoeken om toe te wijzen (begint met, min. 2 tekens):" }
    $g = Show-GroupPicker -Title $title
    if (-not $g) { return }
    if (@($script:ExistingAssign[$id] | Where-Object { $_.GroupId -eq $g.id }).Count -gt 0) {
        Show-Msg "Groep '$($g.displayName)' staat al bij dit profiel. Verwijder eerst de bestaande toewijzing als je de richting wilt wijzigen." "Al toegewezen" "OK" "Warning" | Out-Null
        return
    }
    $script:GroupCache[$g.id] = $g
    Enter-Busy "Groep toewijzen..."
    try {
        Add-ProfileAssignment $id $g.id -Exclude:$Exclude
        $dir = if ($Exclude) { 'uitgesloten voor' } else { 'toegewezen aan' }
        Write-Log "Groep '$($g.displayName)' $dir profiel '$($p.displayName)'" "success"
        Update-ExistingProfile $id
        Set-Status "Toewijzing toegevoegd" "success"
    }
    catch {
        Set-Status "Toewijzen mislukt" "error"
        Show-Msg "Toewijzen mislukt:`n$($_.Exception.Message)" "Fout" "OK" "Error" | Out-Null
    }
    finally { Exit-Busy }
}

function Invoke-DetailRemove {
    $id  = Get-SelectedProfileId
    $sel = $script:APD_Grid.SelectedItem
    if (-not $id -or -not $sel) { Show-Msg "Selecteer eerst een toewijzing." "Verwijderen" | Out-Null; return }
    $p = $script:ExistingData[$id]
    $r = Show-Msg "Toewijzing van '$($sel.Row.Groep)' aan profiel '$($p.displayName)' verwijderen?`n`nDe groep zelf blijft bestaan." "Bevestigen" "YesNo" "Question"
    if ($r -ne 'Yes') { return }
    Enter-Busy "Toewijzing verwijderen..."
    try {
        [void](Invoke-Graph -Uri "$script:ProfilesUri/$id/assignments/$($sel.Row.AssignmentId)" -Method DELETE)
        Write-Log "Toewijzing '$($sel.Row.Groep)' verwijderd van '$($p.displayName)'" "success"
        Update-ExistingProfile $id
        Set-Status "Toewijzing verwijderd" "success"
    }
    catch {
        Set-Status "Verwijderen mislukt" "error"
        Show-Msg "Verwijderen mislukt:`n$($_.Exception.Message)" "Fout" "OK" "Error" | Out-Null
    }
    finally { Exit-Busy }
}

function Invoke-OpenGroup {
    $sel = $script:APD_Grid.SelectedItem
    if (-not $sel) { Show-Msg "Selecteer eerst een toewijzing." "Groep openen" | Out-Null; return }
    Start-Process "https://entra.microsoft.com/#view/Microsoft_AAD_IAM/GroupDetailsMenuBlade/~/Overview/groupId/$($sel.Row.GroupId)"
}

function Invoke-CopyExisting {
    $sel = $script:APE_Grid.SelectedItem
    if (-not $sel) { Show-Msg "Selecteer eerst een profiel." "Kopieren" | Out-Null; return }
    $p = $script:ExistingData[[string]$sel.Row.Key]
    if (-not $p) { return }
    $it = ConvertFrom-Profile $p
    $it.Name      = ""
    $it.GroupTag  = ""
    $it.GroupName = ""
    $script:APQ_Grid.UnselectAll()
    Reset-Form
    Set-FormFromItem $it
    $script:APF_LblTitle.Text = "Nieuw profiel (gebaseerd op '$($p.displayName)')"
    $script:APTabs.SelectedIndex = 0
    [void]$script:APF_TxtTag.Focus()
    Write-Log "Instellingen van '$($p.displayName)' naar het formulier gekopieerd; vul een group tag in." "info"
}

#endregion

#region --- Autopilot: XAML en koppeling ---

$script:APBaseStyles = @'
<Style x:Key="CellTag" TargetType="TextBlock" BasedOn="{StaticResource CellText}">
  <Setter Property="FontWeight" Value="SemiBold"/>
  <Setter Property="Foreground" Value="#1A6FAB"/>
</Style>
<Style x:Key="CellDir" TargetType="TextBlock" BasedOn="{StaticResource CellText}">
  <Setter Property="FontWeight" Value="SemiBold"/>
  <Setter Property="Foreground" Value="#1F8A65"/>
  <Style.Triggers>
    <DataTrigger Binding="{Binding Richting}" Value="Exclude"><Setter Property="Foreground" Value="#D64545"/></DataTrigger>
  </Style.Triggers>
</Style>
<Style TargetType="TextBox">
  <Setter Property="Height" Value="26"/>
  <Setter Property="VerticalContentAlignment" Value="Center"/>
  <Setter Property="Margin" Value="0,0,0,6"/>
</Style>
<Style TargetType="CheckBox">
  <Setter Property="Margin" Value="0,2,0,6"/>
  <Setter Property="VerticalAlignment" Value="Center"/>
</Style>
<Style x:Key="Lbl" TargetType="TextBlock">
  <Setter Property="VerticalAlignment" Value="Center"/>
  <Setter Property="Margin" Value="0,0,10,6"/>
</Style>
<Style x:Key="Hint" TargetType="TextBlock">
  <Setter Property="Foreground" Value="#666666"/>
  <Setter Property="TextWrapping" Value="Wrap"/>
  <Setter Property="Margin" Value="0,0,0,6"/>
</Style>
'@

$script:AutopilotTabXaml = @'
<Grid>
  <Grid.Resources>
<Style x:Key="CellTag" TargetType="TextBlock" BasedOn="{StaticResource CellText}">
  <Setter Property="FontWeight" Value="SemiBold"/>
  <Setter Property="Foreground" Value="#1A6FAB"/>
</Style>
<Style x:Key="CellDir" TargetType="TextBlock" BasedOn="{StaticResource CellText}">
  <Setter Property="FontWeight" Value="SemiBold"/>
  <Setter Property="Foreground" Value="#1F8A65"/>
  <Style.Triggers>
    <DataTrigger Binding="{Binding Richting}" Value="Exclude"><Setter Property="Foreground" Value="#D64545"/></DataTrigger>
  </Style.Triggers>
</Style>
<Style TargetType="TextBox">
  <Setter Property="Height" Value="26"/>
  <Setter Property="VerticalContentAlignment" Value="Center"/>
  <Setter Property="Margin" Value="0,0,0,6"/>
</Style>
<Style TargetType="CheckBox">
  <Setter Property="Margin" Value="0,2,0,6"/>
  <Setter Property="VerticalAlignment" Value="Center"/>
</Style>
<Style x:Key="Lbl" TargetType="TextBlock">
  <Setter Property="VerticalAlignment" Value="Center"/>
  <Setter Property="Margin" Value="0,0,10,6"/>
</Style>
<Style x:Key="Hint" TargetType="TextBlock">
  <Setter Property="Foreground" Value="#666666"/>
  <Setter Property="TextWrapping" Value="Wrap"/>
  <Setter Property="Margin" Value="0,0,0,6"/>
</Style>
<Style x:Key="CellStatus" TargetType="TextBlock" BasedOn="{StaticResource CellText}">
  <Setter Property="Foreground" Value="#D64545"/>
  <Setter Property="FontWeight" Value="SemiBold"/>
  <Style.Triggers>
    <DataTrigger Binding="{Binding Status}" Value="Aangemaakt"><Setter Property="Foreground" Value="#1F8A65"/></DataTrigger>
    <DataTrigger Binding="{Binding Status}" Value="Nieuw"><Setter Property="Foreground" Value="#555555"/></DataTrigger>
    <DataTrigger Binding="{Binding Status}" Value="Bezig..."><Setter Property="Foreground" Value="#2289D0"/></DataTrigger>
    <DataTrigger Binding="{Binding Status}" Value="Profiel aangemaakt, groep volgt"><Setter Property="Foreground" Value="#2289D0"/></DataTrigger>
  </Style.Triggers>
</Style>
<Style TargetType="ComboBox">
  <Setter Property="Height" Value="26"/>
  <Setter Property="VerticalContentAlignment" Value="Center"/>
  <Setter Property="Margin" Value="0,0,0,6"/>
</Style>
  </Grid.Resources>
    <TabControl x:Name="APTabs" Margin="4" Padding="0">
      <TabItem Header="New deployment profile" Padding="14,6">
        <Grid>
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="2*" MinWidth="460"/>
            <ColumnDefinition Width="5"/>
            <ColumnDefinition Width="3*" MinWidth="450"/>
          </Grid.ColumnDefinitions>

          <!-- Formulier -->
          <DockPanel Grid.Column="0" Background="White">
            <Border DockPanel.Dock="Bottom" BorderBrush="#E0E0E0" BorderThickness="0,1,0,0" Padding="12,8,12,2">
              <WrapPanel>
                <Button x:Name="APF_BtnAdd"   Content="Toevoegen aan lijst" Style="{StaticResource BtnGreen}"/>
                <Button x:Name="APF_BtnClear" Content="Formulier leegmaken" Style="{StaticResource BtnGray}"/>
              </WrapPanel>
            </Border>
            <ScrollViewer VerticalScrollBarVisibility="Auto">
              <StackPanel Margin="12">
                <TextBlock x:Name="APF_LblTitle" Text="Nieuw profiel" FontSize="15" FontWeight="SemiBold" Margin="0,0,0,8"/>

                <GroupBox Padding="8" Margin="0,0,0,8" BorderBrush="#CCCCCC">
                  <GroupBox.Header><TextBlock Text="Group tag en groep" FontWeight="SemiBold" Foreground="#2289D0"/></GroupBox.Header>
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="150"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <Grid.RowDefinitions>
                      <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
                      <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
                    </Grid.RowDefinitions>
                    <TextBlock Grid.Row="0" Text="Group tag:" Style="{StaticResource Lbl}" FontWeight="SemiBold"/>
                    <TextBox   Grid.Row="0" Grid.Column="1" x:Name="APF_TxtTag" ToolTip="De Autopilot group tag (OrderID) zoals ingesteld op de apparaten"/>
                    <TextBlock Grid.Row="1" Text="Naam profiel:" Style="{StaticResource Lbl}"/>
                    <TextBox   Grid.Row="1" Grid.Column="1" x:Name="APF_TxtName"/>
                    <TextBlock Grid.Row="2" Text="Beschrijving:" Style="{StaticResource Lbl}"/>
                    <TextBox   Grid.Row="2" Grid.Column="1" x:Name="APF_TxtDesc"/>
                    <TextBlock Grid.Row="3" Text="Dynamic device group:" Style="{StaticResource Lbl}"/>
                    <TextBox   Grid.Row="3" Grid.Column="1" x:Name="APF_TxtGroup"/>
                    <TextBlock Grid.Row="4" Grid.Column="1" x:Name="APF_LblRule" Style="{StaticResource Hint}" FontFamily="Consolas" Text="Regel: vul een group tag in"/>
                  </Grid>
                </GroupBox>

                <GroupBox Padding="8" Margin="0,0,0,8" BorderBrush="#CCCCCC">
                  <GroupBox.Header><TextBlock Text="Deployment" FontWeight="SemiBold" Foreground="#2289D0"/></GroupBox.Header>
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="150"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <Grid.RowDefinitions>
                      <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
                      <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
                    </Grid.RowDefinitions>
                    <TextBlock Grid.Row="0" Text="Deployment mode:" Style="{StaticResource Lbl}"/>
                    <ComboBox  Grid.Row="0" Grid.Column="1" x:Name="APF_CmbMode">
                      <ComboBoxItem Tag="userDriven"    Content="User-Driven"/>
                      <ComboBoxItem Tag="selfDeploying" Content="Self-Deploying"/>
                    </ComboBox>
                    <TextBlock Grid.Row="1" Text="Join to Microsoft Entra ID as:" Style="{StaticResource Lbl}" TextWrapping="Wrap"/>
                    <ComboBox  Grid.Row="1" Grid.Column="1" x:Name="APF_CmbJoin">
                      <ComboBoxItem Tag="azureAD" Content="Microsoft Entra joined"/>
                      <ComboBoxItem Tag="hybrid"  Content="Microsoft Entra hybrid joined"/>
                    </ComboBox>
                    <CheckBox  Grid.Row="2" Grid.Column="1" x:Name="APF_ChkSkipAd" Content="Skip AD connectivity check (hybrid)"/>
                    <TextBlock Grid.Row="3" Text="Device type:" Style="{StaticResource Lbl}"/>
                    <ComboBox  Grid.Row="3" Grid.Column="1" x:Name="APF_CmbDeviceType">
                      <ComboBoxItem Tag="windowsPc"      Content="Windows PC"/>
                      <ComboBoxItem Tag="holoLens"       Content="HoloLens"/>
                      <ComboBoxItem Tag="surfaceHub2"    Content="Surface Hub 2"/>
                      <ComboBoxItem Tag="surfaceHub2S"   Content="Surface Hub 2S"/>
                    </ComboBox>
                    <CheckBox  Grid.Row="4" Grid.Column="1" x:Name="APF_ChkConvert" Content="Convert all targeted devices to Autopilot"/>
                  </Grid>
                </GroupBox>

                <GroupBox Padding="8" Margin="0,0,0,8" BorderBrush="#CCCCCC">
                  <GroupBox.Header><TextBlock Text="Out-of-box experience (OOBE)" FontWeight="SemiBold" Foreground="#2289D0"/></GroupBox.Header>
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="150"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <Grid.RowDefinitions>
                      <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
                      <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
                      <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
                      <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
                    </Grid.RowDefinitions>
                    <TextBlock Grid.Row="0" Text="Language (Region):" Style="{StaticResource Lbl}"/>
                    <ComboBox  Grid.Row="0" Grid.Column="1" x:Name="APF_CmbLocale" IsEditable="True">
                      <ComboBoxItem Content="os-default"/>
                      <ComboBoxItem Content="user-select"/>
                      <ComboBoxItem Content="nl-NL"/>
                      <ComboBoxItem Content="nl-BE"/>
                      <ComboBoxItem Content="en-US"/>
                      <ComboBoxItem Content="en-GB"/>
                      <ComboBoxItem Content="de-DE"/>
                      <ComboBoxItem Content="fr-FR"/>
                      <ComboBoxItem Content="fr-BE"/>
                    </ComboBox>
                    <TextBlock Grid.Row="1" Grid.Column="1" Style="{StaticResource Hint}" Text="os-default = taal van het besturingssysteem, user-select = gebruiker kiest zelf. Andere codes (bijv. es-ES) kun je ook intypen."/>
                    <CheckBox  Grid.Row="2" Grid.Column="1" x:Name="APF_ChkKeyboard" Content="Automatically configure keyboard"/>
                    <CheckBox  Grid.Row="3" Grid.Column="1" x:Name="APF_ChkEula"     Content="Microsoft Software License Terms: Hide"/>
                    <CheckBox  Grid.Row="4" Grid.Column="1" x:Name="APF_ChkPrivacy"  Content="Privacy settings: Hide"/>
                    <CheckBox  Grid.Row="5" Grid.Column="1" x:Name="APF_ChkEscape"   Content="Hide change account options"/>
                    <TextBlock Grid.Row="6" Text="User account type:" Style="{StaticResource Lbl}"/>
                    <ComboBox  Grid.Row="6" Grid.Column="1" x:Name="APF_CmbUserType">
                      <ComboBoxItem Tag="standard"      Content="Standard"/>
                      <ComboBoxItem Tag="administrator" Content="Administrator"/>
                    </ComboBox>
                    <CheckBox  Grid.Row="7" Grid.Column="1" x:Name="APF_ChkPreprov" Content="Allow pre-provisioned deployment"/>
                    <CheckBox  Grid.Row="8" Grid.Column="1" x:Name="APF_ChkApplyName" Content="Apply device name template"/>
                    <TextBlock Grid.Row="9" Text="Device name template:" Style="{StaticResource Lbl}"/>
                    <TextBox   Grid.Row="9" Grid.Column="1" x:Name="APF_TxtNameTemplate" ToolTip="Bijv. EOO-%SERIAL% of LT-%RAND:5%"/>
                    <TextBlock Grid.Row="10" Grid.Column="1" Style="{StaticResource Hint}" Text="Max. 15 tekens. Gebruik %SERIAL% of %RAND:x%. Niet beschikbaar bij hybrid join."/>
                  </Grid>
                </GroupBox>
              </StackPanel>
            </ScrollViewer>
          </DockPanel>

          <GridSplitter Grid.Column="1" HorizontalAlignment="Stretch" Background="#D0D0D0" ResizeDirection="Columns"/>

          <!-- Wachtrij -->
          <DockPanel Grid.Column="2">
            <Border DockPanel.Dock="Top" Background="White" Padding="8,8,8,2" BorderBrush="#E0E0E0" BorderThickness="0,0,0,1">
              <StackPanel>
                <DockPanel LastChildFill="False">
                  <Button x:Name="APQ_BtnCreate"   Content="Alles aanmaken in tenant" Style="{StaticResource BtnGreen}"/>
                  <Button x:Name="APQ_BtnRemove"   Content="Verwijderen uit lijst"    Style="{StaticResource BtnRed}"/>
                  <Button x:Name="APQ_BtnDiagnose" Content="Diagnose" Style="{StaticResource BtnBlue}"
                          ToolTip="Test met tijdelijke profielen welk veld Intune weigert (geselecteerde regel, of het formulier)"/>
                  <TextBlock x:Name="APQ_LblCount" VerticalAlignment="Center" Foreground="Gray" Margin="4,0,0,6"/>
                  <Button x:Name="APQ_BtnBackups"  DockPanel.Dock="Right" Content="Back-ups" Style="{StaticResource BtnGray}" Margin="0,0,0,6"
                          ToolTip="Opent de map met automatische back-ups (voor elke run en van mislukte profielen)"/>
                  <Button x:Name="APQ_BtnLoadList" DockPanel.Dock="Right" Content="Lijst laden..."   Style="{StaticResource BtnGray}"/>
                  <Button x:Name="APQ_BtnSaveList" DockPanel.Dock="Right" Content="Lijst opslaan..." Style="{StaticResource BtnGray}"/>
                </DockPanel>
                <CheckBox x:Name="APQ_ChkReuse" IsChecked="True" Content="Bestaande groep met dezelfde naam hergebruiken (anders: fout)"/>
              </StackPanel>
            </Border>
            <TextBlock DockPanel.Dock="Bottom" Style="{StaticResource Hint}" Margin="8,6,8,4"
                       Text="Per regel wordt aangemaakt: 1) dynamische apparaatgroep op de group tag, 2) het Autopilot-profiel, 3) toewijzing van het profiel aan die groep. Klik op een regel om hem in het formulier te bewerken."/>
            <DataGrid x:Name="APQ_Grid" SelectionMode="Single" BorderThickness="0">
              <DataGrid.Columns>
                <DataGridTextColumn Header="Naam profiel" Binding="{Binding Naam}"     Width="2*"  ElementStyle="{StaticResource CellText}"/>
                <DataGridTextColumn Header="Group tag"    Binding="{Binding GroupTag}" Width="*"   ElementStyle="{StaticResource CellText}"/>
                <DataGridTextColumn Header="Groep"        Binding="{Binding Groep}"    Width="2*"  ElementStyle="{StaticResource CellText}"/>
                <DataGridTextColumn Header="Join"         Binding="{Binding Join}"     Width="70"  ElementStyle="{StaticResource CellText}"/>
                <DataGridTextColumn Header="Modus"        Binding="{Binding Modus}"    Width="100" ElementStyle="{StaticResource CellText}"/>
                <DataGridTextColumn Header="Status"       Binding="{Binding Status}"   Width="2*"  ElementStyle="{StaticResource CellStatus}"/>
              </DataGrid.Columns>
            </DataGrid>
          </DockPanel>
        </Grid>
      </TabItem>

      <TabItem Header="Deployment profiles &amp; assignments" Padding="14,6">
        <Grid>
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="3*" MinWidth="520"/>
            <ColumnDefinition Width="5"/>
            <ColumnDefinition Width="2*" MinWidth="440"/>
          </Grid.ColumnDefinitions>

          <DockPanel Grid.Column="0">
            <Border DockPanel.Dock="Top" Background="White" Padding="8,8,8,2" BorderBrush="#E0E0E0" BorderThickness="0,0,0,1">
              <WrapPanel>
                <Button x:Name="APE_BtnLoad" Content="Profielen laden" Style="{StaticResource BtnBlue}"/>
                <TextBlock Text="Zoeken:" VerticalAlignment="Center" Margin="6,0,6,6"/>
                <TextBox x:Name="APE_TxtFilter" Width="220" Margin="0,0,10,6" ToolTip="Zoekt in naam, group tag en toegewezen groepen"/>
                <CheckBox x:Name="APE_ChkUnassigned" Content="Alleen zonder toewijzing" Margin="0,0,10,6"/>
                <TextBlock x:Name="APE_LblCount" VerticalAlignment="Center" Foreground="Gray" Margin="10,0,12,6"/>
                <Button x:Name="APE_BtnCopy" Content="Kopieer naar formulier" Style="{StaticResource BtnGreen}" Margin="0,0,0,6"/>
                <Button x:Name="APE_BtnEdit" Content="Bewerken" Style="{StaticResource BtnBlue}" ToolTip="Opent dit profiel in het formulier om de instellingen te wijzigen"/>
                <Button x:Name="APE_BtnImport" Content="Importeren..." Style="{StaticResource BtnGray}"
                        ToolTip="Laadt een export of opgeslagen lijst in de wachtrij (tabblad Nieuwe profielen)"/>
                <Button x:Name="APE_BtnExport" Content="Exporteren..." Style="{StaticResource BtnGray}"
                        ToolTip="Exporteert de zichtbare profielen (incl. group tag en toewijzingen) als JSON-back-up"/>
              <Button x:Name="APE_BtnDelete" Content="Verwijderen" Style="{StaticResource BtnRed}" Margin="0,0,8,6" ToolTip="Verwijdert het profiel uit Intune (met JSON-backup)"/>
              </WrapPanel>
            </Border>
            <DataGrid x:Name="APE_Grid" SelectionMode="Single" BorderThickness="0">
              <DataGrid.Columns>
                <DataGridTextColumn Header="Naam"       Binding="{Binding Naam}"      Width="2*"  ElementStyle="{StaticResource CellText}"/>
                <DataGridTextColumn Header="Group tag"  Binding="{Binding GroupTags}" Width="*"   ElementStyle="{StaticResource CellTag}"/>
                <DataGridTextColumn Header="Apparaten"  Binding="{Binding Apparaten}" Width="75"  ElementStyle="{StaticResource CellText}"/>
                <DataGridTextColumn Header="Toegewezen groepen" Binding="{Binding Groepen}" Width="2*" ElementStyle="{StaticResource CellText}"/>
                <DataGridTextColumn Header="Join"       Binding="{Binding Join}"      Width="60"  ElementStyle="{StaticResource CellText}"/>
                <DataGridTextColumn Header="Modus"      Binding="{Binding Modus}"     Width="100" ElementStyle="{StaticResource CellText}"/>
                <DataGridTextColumn Header="Gewijzigd"  Binding="{Binding Gewijzigd}" Width="115" ElementStyle="{StaticResource CellText}"/>
              </DataGrid.Columns>
            </DataGrid>
          </DockPanel>

          <GridSplitter Grid.Column="1" HorizontalAlignment="Stretch" Background="#D0D0D0" ResizeDirection="Columns"/>

          <Border x:Name="APD_Panel" Grid.Column="2" Background="White" Padding="12" IsEnabled="False">
            <Grid>
              <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="*"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
              </Grid.RowDefinitions>
              <TextBlock x:Name="APD_LblTitle" Text="Selecteer een profiel" FontSize="15" FontWeight="SemiBold" TextWrapping="Wrap"/>
              <Border Grid.Row="1" Background="#EAF4FB" BorderBrush="#C9E1F2" BorderThickness="1" CornerRadius="4" Padding="10,6" Margin="0,6,0,8">
                <TextBlock x:Name="APD_LblSummary" TextWrapping="Wrap" Foreground="#333333" LineHeight="18"/>
              </Border>
              <GroupBox Grid.Row="2" Padding="6" BorderBrush="#CCCCCC">
                <GroupBox.Header><TextBlock Text="Assignments" FontWeight="SemiBold" Foreground="#2289D0"/></GroupBox.Header>
                <DockPanel>
                  <WrapPanel DockPanel.Dock="Bottom" Margin="0,8,0,0">
                    <Button x:Name="APD_BtnAddTag"     Content="+ Group tag"        Style="{StaticResource BtnGreen}" ToolTip="Maakt (of hergebruikt) een dynamische groep op een group tag en wijst het profiel eraan toe"/>
                    <Button x:Name="APD_BtnAddInclude" Content="+ Bestaande groep"  Style="{StaticResource BtnGreen}"/>
                    <Button x:Name="APD_BtnAddExclude" Content="+ Exclude groep"    Style="{StaticResource BtnRed}"/>
                    <Button x:Name="APD_BtnRemove"     Content="Toewijzing verwijderen" Style="{StaticResource BtnGray}"/>
                    <Button x:Name="APD_BtnOpenGroup"  Content="Groep openen in Entra"  Style="{StaticResource BtnBlue}"/>
                  </WrapPanel>
                  <DataGrid x:Name="APD_Grid" SelectionMode="Single" CanUserSortColumns="False">
                    <DataGrid.Columns>
                      <DataGridTextColumn Header="Richting"  Binding="{Binding Richting}"  Width="70"  ElementStyle="{StaticResource CellDir}"/>
                      <DataGridTextColumn Header="Groep"     Binding="{Binding Groep}"     Width="2*"  ElementStyle="{StaticResource CellText}"/>
                      <DataGridTextColumn Header="Group tag" Binding="{Binding GroupTag}"  Width="*"   ElementStyle="{StaticResource CellTag}"/>
                      <DataGridTextColumn Header="Type"      Binding="{Binding Type}"      Width="85"  ElementStyle="{StaticResource CellText}"/>
                      <DataGridTextColumn Header="Apparaten" Binding="{Binding Apparaten}" Width="70"  ElementStyle="{StaticResource CellText}"/>
                    </DataGrid.Columns>
                  </DataGrid>
                </DockPanel>
              </GroupBox>
              <TextBlock Grid.Row="3" Text="Membership rule van geselecteerde groep:" Foreground="#555555" Margin="0,8,0,2"/>
              <TextBox Grid.Row="4" x:Name="APD_TxtRule" IsReadOnly="True" FontFamily="Consolas" Height="44" TextWrapping="Wrap" VerticalContentAlignment="Top" Background="#FAFAFA"/>
            </Grid>
          </Border>
        </Grid>
      </TabItem>
      <TabItem Header="Devices" Padding="14,6">
{{TAB_DEVICES}}
      </TabItem>
    </TabControl>
</Grid>
'@

function Initialize-AutopilotTab {
    $names = 'APTabs', 'APE_BtnEdit', 'APE_BtnDelete',
        'APF_LblTitle', 'APF_TxtTag', 'APF_TxtName', 'APF_TxtDesc', 'APF_TxtGroup', 'APF_LblRule', 'APF_CmbMode', 'APF_CmbJoin',
        'APF_ChkSkipAd', 'APF_CmbDeviceType', 'APF_ChkConvert', 'APF_CmbLocale', 'APF_ChkKeyboard', 'APF_ChkEula',
        'APF_ChkPrivacy', 'APF_ChkEscape', 'APF_CmbUserType', 'APF_ChkPreprov', 'APF_ChkApplyName', 'APF_TxtNameTemplate',
        'APF_BtnAdd', 'APF_BtnClear',
        'APQ_BtnCreate', 'APQ_BtnRemove', 'APQ_BtnDiagnose','APQ_BtnSaveList', 'APQ_BtnLoadList', 'APQ_BtnBackups', 'APQ_LblCount', 'APQ_ChkReuse', 'APQ_Grid',
        'APE_BtnLoad', 'APE_TxtFilter', 'APE_ChkUnassigned', 'APE_LblCount', 'APE_BtnCopy', 'APE_BtnExport', 'APE_BtnImport', 'APE_Grid',
        'APD_Panel', 'APD_LblTitle', 'APD_LblSummary', 'APD_Grid', 'APD_TxtRule',
        'APD_BtnAddTag', 'APD_BtnAddInclude', 'APD_BtnAddExclude', 'APD_BtnRemove', 'APD_BtnOpenGroup'
    foreach ($n in $names) { Set-Variable -Scope Script -Name $n -Value $script:Window.FindName($n) }

    $script:QTable = New-Table @('Key', 'Naam', 'GroupTag', 'Groep', 'Join', 'Modus', 'Status')
    $script:APQ_Grid.ItemsSource = $script:QTable.DefaultView
    $script:ETable = New-Table @('Key', 'Naam', 'GroupTags', 'Apparaten', 'Groepen', 'Join', 'Modus', 'Toegewezen', 'Gewijzigd')
    $script:APE_Grid.ItemsSource = $script:ETable.DefaultView
    $script:DTable = New-Table @('AssignmentId', 'GroupId', 'Richting', 'Groep', 'GroupTag', 'Type', 'Apparaten', 'Regel')
    $script:APD_Grid.ItemsSource = $script:DTable.DefaultView
    $script:ExistingAssign = @{}

    # Formulier
    $script:APF_TxtTag.Add_TextChanged({ Update-TagDerived })
    $script:APF_CmbJoin.Add_SelectionChanged({ Update-FormState })
    $script:APF_CmbMode.Add_SelectionChanged({ Update-FormState })
    $script:APF_ChkApplyName.Add_Click({ Update-FormState })
    $script:APF_BtnAdd.Add_Click({ if ($script:APEditId) { Save-ExistingProfile } else { Invoke-AddToQueue } })
    $script:APF_BtnClear.Add_Click({ $script:APQ_Grid.UnselectAll(); Reset-Form })

    # Wachtrij
    $script:APQ_Grid.Add_SelectionChanged({
        if ($_.OriginalSource -ne $this) { return }
        Invoke-QueueSelection
    })
    $script:APQ_BtnRemove.Add_Click({ Invoke-RemoveFromQueue })
    $script:APQ_BtnDiagnose.Add_Click({ Invoke-DiagnoseProfile })
    $script:APQ_BtnSaveList.Add_Click({ Invoke-SaveList })
    $script:APQ_BtnLoadList.Add_Click({ Invoke-LoadList })
    $script:APQ_BtnCreate.Add_Click({ Invoke-CreateAll })
    $script:APQ_BtnBackups.Add_Click({ Invoke-OpenBackupDir })

    # Bestaande profielen
    $script:APE_BtnLoad.Add_Click({ Invoke-LoadExisting })
    $script:APE_TxtFilter.Add_TextChanged({ Update-ExistingFilter })
    $script:APE_ChkUnassigned.Add_Click({ Update-ExistingFilter })
    $script:APE_BtnCopy.Add_Click({ Invoke-CopyExisting })
    $script:APE_BtnExport.Add_Click({ Invoke-ExportExisting })
    $script:APE_BtnImport.Add_Click({ Invoke-ImportToQueue })
    $script:APE_Grid.Add_SelectionChanged({
        if ($_.OriginalSource -ne $this) { return }
        Update-Detail
    })

    # Toewijzingen (detailpaneel)
    $script:APD_Grid.Add_SelectionChanged({
        $sel = $script:APD_Grid.SelectedItem
        $script:APD_TxtRule.Text = if ($sel) { [string]$sel.Row.Regel } else { "" }
    })
    $script:APD_Grid.Add_MouseDoubleClick({ Invoke-OpenGroup })
    $script:APD_BtnAddTag.Add_Click({ Invoke-DetailAddTag })
    $script:APD_BtnAddInclude.Add_Click({ Invoke-DetailAddGroup })
    $script:APD_BtnAddExclude.Add_Click({ Invoke-DetailAddGroup -Exclude })
    $script:APD_BtnRemove.Add_Click({ Invoke-DetailRemove })
    $script:APD_BtnOpenGroup.Add_Click({ Invoke-OpenGroup })
    $script:APE_BtnEdit.Add_Click({ Invoke-EditExisting })
    $script:APE_BtnDelete.Add_Click({ Invoke-DeleteExisting })

    Reset-Form
    Update-QueueCount
    Update-ExistingFilter
    Update-Detail
    Initialize-DevicesTab
}

#endregion

#region --- Autopilot: bestaand profiel bewerken / verwijderen ---

function Invoke-EditExisting {
    $id = Get-SelectedProfileId
    if (-not $id) { Show-Msg "Selecteer eerst een profiel." "Bewerken" | Out-Null; return }
    $p = $script:ExistingData[$id]
    $script:APQ_Grid.UnselectAll()
    Reset-Form
    Set-FormFromItem (ConvertFrom-Profile $p)
    $script:APEditId = $id
    $script:APF_LblTitle.Text  = "Bestaand profiel bewerken: $($p.displayName)"
    $script:APF_BtnAdd.Content = "Wijzigingen opslaan in tenant"
    foreach ($c in $script:APF_TxtTag, $script:APF_TxtGroup, $script:APF_CmbJoin, $script:APF_CmbDeviceType) { $c.IsEnabled = $false }
    $script:APTabs.SelectedIndex = 0
}

function Save-ExistingProfile {
    if (-not (Test-Connected)) { return }
    $id = $script:APEditId
    $it = Get-ItemFromForm
    # Tag en groep horen niet bij het profiel zelf; toewijzen gaat via het andere tabblad
    $chk = $it.PSObject.Copy(); $chk.GroupTag = "bewerken-$id"; $chk.GroupName = "bewerken-$id"
    $errs = @(Test-QueueItem $chk '')
    if ($errs.Count) { Show-Msg ("Controleer het formulier:`n`n- " + ($errs -join "`n- ")) "Ongeldige invoer" "OK" "Warning" | Out-Null; return }
    if ((Show-Msg "Autopilot-profiel '$($it.Name)' bijwerken in de tenant?" "Bevestigen" "YesNo" "Question") -ne 'Yes') { return }
    Enter-Busy "Profiel bijwerken..."
    try {
        $body = New-ProfileBody $it -Variant 'current'
        $body.Remove('deviceType'); $body.Remove('roleScopeTagIds')
        Invoke-Graph -Uri "$script:ProfilesUri/$id" -Method PATCH -Body $body | Out-Null
        $p = Invoke-Graph -Uri "$script:ProfilesUri/$id"
        $script:ExistingData[$id] = $p
        Update-ExistingProfile $id
        Write-Log "Autopilot-profiel '$($it.Name)' bijgewerkt" "success"
        Set-Status "Profiel bijgewerkt" "success"
    }
    catch {
        Set-Status "Bijwerken mislukt" "error"
        Show-Msg "Bijwerken mislukt:`n$($_.Exception.Message)" "Fout" "OK" "Error" | Out-Null
        return
    }
    finally { Exit-Busy }
    Reset-Form
    $script:APTabs.SelectedIndex = 1
}

function Invoke-DeleteExisting {
    $id = Get-SelectedProfileId
    if (-not $id) { Show-Msg "Selecteer eerst een profiel." "Verwijderen" | Out-Null; return }
    $p = $script:ExistingData[$id]
    $n = @($script:ExistingAssign[$id] | Where-Object { $_ }).Count
    $q = "Autopilot-profiel '$($p.displayName)' DEFINITIEF verwijderen?`n`n$n toewijzing(en) vervallen. De groepen zelf blijven bestaan.`n`nEr wordt eerst een JSON-backup gemaakt in:`n$script:BackupRoot"
    if ((Show-Msg $q "Profiel verwijderen" "YesNo" "Warning") -ne 'Yes') { return }
    $item = [pscustomobject]@{ Kind = 'windowsAutopilotDeploymentProfiles'; Id = $id; Name = [string]$p.displayName }
    Enter-Busy "Profiel verwijderen..."
    try {
        $f = Backup-Policy -Item $item -Folder (Join-Path $script:BackupRoot (Get-Date -Format 'yyyy-MM-dd_HHmmss'))
        Write-Log "Backup opgeslagen: $f" "info"
        Remove-Policy -Item $item
        $script:ExistingData.Remove($id); $script:ExistingAssign.Remove($id)
        foreach ($r in @($script:ETable.Select("Key = '$id'"))) { $r.Delete() }
        $script:ETable.AcceptChanges()
        Update-ExistingFilter; Update-Detail
        if ($script:APEditId -eq $id) { Reset-Form }
        Write-Log "Autopilot-profiel '$($p.displayName)' verwijderd" "success"
        Set-Status "Profiel verwijderd" "success"
    }
    catch {
        Set-Status "Verwijderen mislukt" "error"
        Show-Msg "Verwijderen mislukt:`n$($_.Exception.Message)`n`nLaad de profielen opnieuw om te zien welke toewijzingen er nog zijn." "Fout" "OK" "Error" | Out-Null
    }
    finally { Exit-Busy }
}

#endregion

#region --- Autopilot: apparaten ---

$script:DevicesUri = "$script:GraphBeta/deviceManagement/windowsAutopilotDeviceIdentities"

$script:APDevicesXaml = @'
<DockPanel>
  <Border DockPanel.Dock="Top" Background="White" Padding="8,8,8,2" BorderBrush="#E0E0E0" BorderThickness="0,0,0,1">
    <WrapPanel>
      <Button x:Name="APV_BtnLoad" Content="Apparaten laden" Style="{StaticResource BtnBlue}"/>
      <Button x:Name="APV_BtnImport" Content="Import hardware hash (CSV)..." Style="{StaticResource BtnGreen}" ToolTip="CSV van Get-WindowsAutopilotInfo: Device Serial Number, Windows Product ID, Hardware Hash en optioneel Group Tag en Assigned User"/>
      <Button x:Name="APV_BtnTag" Content="Change group tag..." Style="{StaticResource BtnPurple}" ToolTip="Zet de group tag op alle geselecteerde apparaten"/>
      <Button x:Name="APV_BtnSync" Content="Sync" Style="{StaticResource BtnBlue}" ToolTip="Start een synchronisatie met de Autopilot-service"/>
      <Button x:Name="APV_BtnExport" Content="Exporteren naar CSV" Style="{StaticResource BtnBlue}"/>
      <Button x:Name="APV_BtnDelete" Content="Apparaten verwijderen" Style="{StaticResource BtnRed}" ToolTip="Verwijdert de Autopilot-registratie van de geselecteerde apparaten"/>
      <TextBlock Text="Zoeken:" VerticalAlignment="Center" Margin="6,0,6,6"/>
      <TextBox x:Name="APV_TxtFilter" Width="200" ToolTip="Zoekt in serienummer, model, group tag, gebruiker en status"/>
      <TextBlock x:Name="APV_LblCount" VerticalAlignment="Center" Foreground="Gray" Margin="10,0,0,6"/>
    </WrapPanel>
  </Border>
  <DataGrid x:Name="APV_Grid" SelectionMode="Extended" BorderThickness="0">
    <DataGrid.Columns>
      <DataGridTextColumn Header="Serial number"  Binding="{Binding Serial}"  Width="160" ElementStyle="{StaticResource CellText}"/>
      <DataGridTextColumn Header="Manufacturer"   Binding="{Binding Merk}"    Width="130" ElementStyle="{StaticResource CellText}"/>
      <DataGridTextColumn Header="Model"          Binding="{Binding Model}"   Width="*"   ElementStyle="{StaticResource CellText}"/>
      <DataGridTextColumn Header="Group tag"      Binding="{Binding Tag}"     Width="140" ElementStyle="{StaticResource CellTag}"/>
      <DataGridTextColumn Header="Profile status" Binding="{Binding Profiel}" Width="150" ElementStyle="{StaticResource CellText}"/>
      <DataGridTextColumn Header="Enrollment"     Binding="{Binding Enroll}"  Width="110" ElementStyle="{StaticResource CellText}"/>
      <DataGridTextColumn Header="User"           Binding="{Binding User}"    Width="*"   ElementStyle="{StaticResource CellText}"/>
      <DataGridTextColumn Header="Last contacted" Binding="{Binding Contact}" Width="130" ElementStyle="{StaticResource CellText}"/>
    </DataGrid.Columns>
  </DataGrid>
</DockPanel>
'@

function Initialize-DevicesTab {
    foreach ($n in 'APV_BtnLoad', 'APV_BtnImport', 'APV_BtnTag', 'APV_BtnSync', 'APV_BtnExport', 'APV_BtnDelete', 'APV_TxtFilter', 'APV_LblCount', 'APV_Grid') {
        Set-Variable -Scope Script -Name $n -Value $script:Window.FindName($n)
    }
    $script:VTable = New-Table @('Id', 'Serial', 'Merk', 'Model', 'Tag', 'Profiel', 'Enroll', 'User', 'Contact')
    $script:VTable.DefaultView.Sort = 'Serial ASC'
    $script:APV_Grid.ItemsSource = $script:VTable.DefaultView
    $script:APV_BtnLoad.Add_Click({ Invoke-LoadDevices })
    $script:APV_TxtFilter.Add_TextChanged({ Update-DeviceFilter })
    $script:APV_BtnTag.Add_Click({ Invoke-ChangeGroupTag })
    $script:APV_BtnSync.Add_Click({ Invoke-AutopilotSync })
    $script:APV_BtnDelete.Add_Click({ Invoke-DeleteDevices })
    $script:APV_BtnImport.Add_Click({ Invoke-ImportHashes })
    $script:APV_BtnExport.Add_Click({ Export-Devices })
}

function Format-GraphDate {
    param($V)
    if (-not $V) { return '' }
    try { $d = if ($V -is [datetime]) { $V } else { [datetime]::Parse([string]$V, [Globalization.CultureInfo]::InvariantCulture) } } catch { return [string]$V }
    if ($d.Year -lt 2000) { return '' }
    return $d.ToLocalTime().ToString('yyyy-MM-dd HH:mm')
}

function Invoke-LoadDevices {
    if (-not (Test-Connected)) { return }
    Enter-Busy "Autopilot-apparaten laden..."
    try {
        $list = @(Get-AllGraphPages -Uri $script:DevicesUri)
        $script:VTable.Rows.Clear()
        foreach ($d in $list) {
            [void]$script:VTable.Rows.Add([string]$d.id, [string]$d.serialNumber, [string]$d.manufacturer, [string]$d.model, [string]$d.groupTag,
                (ConvertTo-FriendlyName ([string]$d.deploymentProfileAssignmentStatus)), (ConvertTo-FriendlyName ([string]$d.enrollmentState)),
                [string]$d.userPrincipalName, (Format-GraphDate $d.lastContactedDateTime))
        }
        Update-DeviceFilter
        Write-Log "$($list.Count) Autopilot-apparaten geladen" "success"
        Set-Status "$($list.Count) Autopilot-apparaten geladen" "success"
    }
    catch { Set-Status "Laden mislukt: $($_.Exception.Message)" "error" }
    finally { Exit-Busy }
}

function Update-DeviceFilter {
    $f = $script:APV_TxtFilter.Text.Trim()
    if ($f) {
        $l = ConvertTo-LikeLiteral $f
        $script:VTable.DefaultView.RowFilter = (@('Serial', 'Merk', 'Model', 'Tag', 'Profiel', 'Enroll', 'User') | ForEach-Object { "$_ LIKE '*$l*'" }) -join ' OR '
    }
    else { $script:VTable.DefaultView.RowFilter = '' }
    $script:APV_LblCount.Text = "$($script:VTable.DefaultView.Count) van $($script:VTable.Rows.Count) apparaten"
}

function Get-SelectedDevices {
    $rows = @($script:APV_Grid.SelectedItems | ForEach-Object { $_.Row })
    if ($rows.Count -eq 0) { Show-Msg "Selecteer eerst een of meer apparaten." "Apparaten" | Out-Null }
    return $rows
}

function Invoke-ChangeGroupTag {
    $rows = @(Get-SelectedDevices)
    if ($rows.Count -eq 0) { return }
    $cur = @($rows | ForEach-Object { [string]$_['Tag'] } | Select-Object -Unique)
    $v = Show-FormDialog -Title "Change group tag - $($rows.Count) apparaat/apparaten" -OkText 'Wijzigen' `
        -Info "Huidige tag(s): $((@($cur | ForEach-Object { if ($_) { $_ } else { '(leeg)' } })) -join ', '). Leeg opslaan verwijdert de tag. Het kan even duren voordat dynamische groepen en het profiel volgen." `
        -Fields @((New-Field tag 'Group tag' text $(if ($cur.Count -eq 1) { $cur[0] } else { '' }))) `
        -Validate { param($r) if ($r.tag -match "[`"']") { 'Group tag mag geen aanhalingstekens bevatten.' } }
    if (-not $v) { return }
    $new = if ($v.tag) { "'$($v.tag)'" } else { '(leeg)' }
    if ((Show-Msg "Group tag van $($rows.Count) apparaat/apparaten wijzigen naar $new?" "Bevestigen" "YesNo" "Question") -ne 'Yes') { return }
    $ok = 0; $fail = 0
    Enter-Busy "Group tags wijzigen..."
    try {
        foreach ($r in $rows) {
            Set-Status "Group tag wijzigen ($($ok + $fail + 1)/$($rows.Count))..."
            try {
                Invoke-Graph -Uri "$script:DevicesUri/$($r['Id'])/updateDeviceProperties" -Method POST -Body @{ groupTag = $v.tag } | Out-Null
                Write-Log "$($r['Serial']): group tag '$($r['Tag'])' -> '$($v.tag)'" "success"
                $r['Tag'] = $v.tag; $ok++
            }
            catch { $fail++ }
        }
    }
    finally { Exit-Busy }
    Set-Status "$ok gewijzigd, $fail mislukt" $(if ($fail) { 'error' } else { 'success' })
}

function Invoke-AutopilotSync {
    if (-not (Test-Connected)) { return }
    try {
        Invoke-Graph -Uri "$script:GraphBeta/deviceManagement/windowsAutopilotSettings/sync" -Method POST | Out-Null
        Set-Status "Synchronisatie gestart - laad de apparaten over een paar minuten opnieuw" "success"
    }
    catch { Show-Msg "Synchroniseren mislukt (dit kan maar eens per 10 minuten):`n$($_.Exception.Message)" "Sync" "OK" "Warning" | Out-Null }
}

function Export-Devices {
    if ($script:VTable.DefaultView.Count -eq 0) { Show-Msg "Laad eerst de apparaten." "Export" | Out-Null; return }
    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Filter = "CSV-bestand (*.csv)|*.csv"; $dlg.FileName = "Autopilot-apparaten_$(Get-Date -Format 'yyyy-MM-dd').csv"
    if (-not $dlg.ShowDialog($script:Window)) { return }
    try {
        @($script:VTable.DefaultView | ForEach-Object { $r = $_.Row; [pscustomobject][ordered]@{
            'Serial number' = $r['Serial']; Manufacturer = $r['Merk']; Model = $r['Model']; 'Group tag' = $r['Tag']; 'Profile status' = $r['Profiel']
            Enrollment = $r['Enroll']; User = $r['User']; 'Last contacted' = $r['Contact'] } }) | Export-Csv -LiteralPath $dlg.FileName -Delimiter ';' -NoTypeInformation -Encoding UTF8
        Set-Status "Geexporteerd naar $($dlg.FileName)" "success"
    }
    catch { Show-Msg "Exporteren mislukt:`n$($_.Exception.Message)" "Fout" "OK" "Error" | Out-Null }
}

function Invoke-DeleteDevices {
    $rows = @(Get-SelectedDevices)
    if ($rows.Count -eq 0) { return }
    $list = @($rows | Select-Object -First 20 | ForEach-Object { "- $($_['Serial'])  $($_['Model'])  [$($_['Tag'])]" }) -join "`n"
    if ($rows.Count -gt 20) { $list += "`n... en nog $($rows.Count - 20)" }
    $q = "Autopilot-registratie van $($rows.Count) apparaat/apparaten DEFINITIEF verwijderen?`n`n$list`n`nOpnieuw registreren kan alleen met de hardware hash. Een apparaat dat nog in Intune is ingeschreven, moet je daar eerst verwijderen."
    if ((Show-Msg $q "Apparaten verwijderen" "YesNo" "Warning") -ne 'Yes') { return }
    $ok = 0; $fail = 0
    Enter-Busy "Apparaten verwijderen..."
    try {
        foreach ($r in $rows) {
            $sn = [string]$r['Serial']
            Set-Status "Verwijderen ($($ok + $fail + 1)/$($rows.Count)): $sn"
            try {
                Invoke-Graph -Uri "$script:DevicesUri/$($r['Id'])" -Method DELETE | Out-Null
                Write-Log "Autopilot-apparaat $sn verwijderd" "success"
                $r.Delete(); $ok++
            }
            catch { $fail++ }
        }
        $script:VTable.AcceptChanges()
    }
    finally { Exit-Busy }
    Update-DeviceFilter
    Set-Status "$ok verwijderd, $fail mislukt" $(if ($fail) { 'error' } else { 'success' })
}

function Read-HashCsv {
    # Leest en controleert een hardware hash-CSV. Geeft Items en Errors terug.
    param([string]$Path)
    $items = @(); $errs = @()
    $first = [string](Get-Content -LiteralPath $Path -TotalCount 1)
    $delim = if ($first -like '*;*') { ';' } else { ',' }
    $i = 1
    foreach ($r in @(Import-Csv -LiteralPath $Path -Delimiter $delim)) {
        $i++
        $sn = ([string]$r.'Device Serial Number').Trim(); $hash = ([string]$r.'Hardware Hash').Trim()
        if (-not $sn -and -not $hash) { continue }
        if (-not $hash) { $errs += "Regel $i ($sn): geen Hardware Hash"; continue }
        try { [void][Convert]::FromBase64String($hash) } catch { $errs += "Regel $i ($sn): Hardware Hash is ongeldig of afgekapt"; continue }
        $items += [pscustomobject]@{ Serial = $sn; Product = ([string]$r.'Windows Product ID').Trim(); Hash = $hash; Tag = ([string]$r.'Group Tag').Trim(); User = ([string]$r.'Assigned User').Trim() }
    }
    return [pscustomobject]@{ Items = $items; Errors = $errs }
}

function Invoke-ImportHashes {
    if (-not (Test-Connected)) { return }
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Filter = "CSV-bestand (*.csv)|*.csv"; $dlg.Multiselect = $true
    if (-not $dlg.ShowDialog($script:Window)) { return }
    $items = @(); $errs = @()
    foreach ($f in $dlg.FileNames) {
        try { $x = Read-HashCsv $f; $items += $x.Items; $errs += $x.Errors } catch { $errs += "$([IO.Path]::GetFileName($f)): $($_.Exception.Message)" }
    }
    if ($items.Count -eq 0) { Show-Msg "Geen geldige apparaten gevonden. De CSV moet de kolommen 'Device Serial Number' en 'Hardware Hash' hebben.`n`n$($errs -join "`n")" "Import" "OK" "Warning" | Out-Null; return }
    $info = "$($items.Count) apparaat/apparaten gevonden: $((@($items | Select-Object -First 8 | ForEach-Object { $_.Serial })) -join ', ')$(if ($items.Count -gt 8) { ', ...' })."
    if ($errs.Count) { $info += "`nOvergeslagen: $($errs -join '; ')" }
    $info += "`nTenant: $((Get-MgContext).TenantId)"
    $v = Show-FormDialog -Title 'Import hardware hash' -OkText 'Importeren' -Info $info -Fields @(
        (New-Field tag 'Group tag' text -H 'Voor alle apparaten zonder eigen Group Tag in de CSV. Mag leeg blijven.')
    ) -Validate { param($r) if ($r.tag -match "[`"']") { 'Group tag mag geen aanhalingstekens bevatten.' } }
    if (-not $v) { return }

    $uri = "$script:GraphBeta/deviceManagement/importedWindowsAutopilotDeviceIdentities"
    $open = @{}; $ok = 0; $fail = 0
    Enter-Busy "Hardware hashes importeren..."
    try {
        foreach ($d in $items) {
            Set-Status "Uploaden ($($open.Count + $fail + 1)/$($items.Count)): $($d.Serial)"
            $b = @{ '@odata.type' = '#microsoft.graph.importedWindowsAutopilotDeviceIdentity'; serialNumber = $d.Serial; hardwareIdentifier = $d.Hash; groupTag = $(if ($d.Tag) { $d.Tag } else { $v.tag }) }
            if ($d.Product) { $b.productKey = $d.Product }
            if ($d.User) { $b.assignedUserPrincipalName = $d.User }
            try { $r = Invoke-Graph -Uri $uri -Method POST -Body $b; $open[[string]$r.id] = $d.Serial } catch { $fail++ }
        }
        # Intune verwerkt de import op de achtergrond; status volgen (max. 15 min)
        $end = (Get-Date).AddMinutes(15)
        while ($open.Count -gt 0 -and (Get-Date) -lt $end) {
            Set-Status "Intune verwerkt de import: nog $($open.Count) bezig, $ok klaar, $fail mislukt..."
            Wait-UI 10
            foreach ($id in @($open.Keys)) {
                try { $s = (Invoke-Graph -Uri "$uri/$id" -Quiet).state } catch { continue }
                $st = [string]$s.deviceImportStatus
                if ($st -notin 'complete', 'error', 'partial') { continue }
                if ($st -eq 'complete') { $ok++; Write-Log "$($open[$id]): geimporteerd" "success" }
                else { $fail++; Write-Log "$($open[$id]): import mislukt ($($s.deviceErrorCode) $($s.deviceErrorName))" "error" }
                $open.Remove($id)
                # Verwerkte importregel opruimen; het apparaat zelf blijft staan
                try { Invoke-Graph -Uri "$uri/$id" -Method DELETE -Quiet | Out-Null } catch { }
            }
        }
        if ($ok -gt 0) { try { Invoke-Graph -Uri "$script:GraphBeta/deviceManagement/windowsAutopilotSettings/sync" -Method POST | Out-Null } catch { } }
    }
    finally { Exit-Busy }
    $msg = "$ok geimporteerd, $fail mislukt"
    if ($open.Count) { $msg += ", $($open.Count) nog in verwerking bij Intune" }
    Set-Status $msg $(if ($fail) { 'error' } else { 'success' })
    Show-Msg "$msg.`n`nNa een synchronisatie verschijnen de apparaten in de lijst; dat kan enkele minuten duren." "Import hardware hash" "OK" $(if ($fail) { 'Warning' } else { 'Information' }) | Out-Null
}

#endregion

#region --- Hoofdvenster ---

function Reset-TenantState {
    # Na (opnieuw) verbinden: alles van de vorige tenant weg, zodat nooit
    # gegevens van klant A in tenant B opgeslagen kunnen worden.
    foreach ($c in $script:Tabs.Values) {
        $c.Data = @{}; $c.Table = $null; $c.Grid.ItemsSource = $null; $c.LblCount.Text = ''
        Reset-Editor $c
    }
    $script:OV.Table = $null; $script:OV.GroupId = ''; $script:O_Grid.ItemsSource = $null; $script:O_LblCount.Text = ''
    $script:O_BtnClearGroup.Visibility = 'Collapsed'
    $script:GroupCache = @{}; $script:TagCounts = $null; $script:TemplateProfile = $null; $script:CreatedProfiles = @{}
    foreach ($row in $script:QTable.Rows) { $row.Status = 'Nieuw' }
    Update-QueueCount
    $script:ETable.Rows.Clear(); $script:ExistingData = @{}; $script:ExistingAssign = @{}
    if ($script:APEditId) { Reset-Form }
    Update-ExistingFilter; Update-Detail
    $script:VTable.Rows.Clear(); Update-DeviceFilter
}

function Show-MainWindow {
    $tab = { param($Name, $Header, $Body) "      <TabItem x:Name=`"$Name`" Header=`"$([Security.SecurityElement]::Escape($Header))`" Padding=`"10,6`">`n$Body`n      </TabItem>`n" }
    $auto = $script:AutopilotTabXaml.Replace('{{TAB_DEVICES}}', $script:APDevicesXaml)
    $tabs = ''
    foreach ($p in $script:TabDefs.Keys) {
        # Autopilot staat voor Enrollment, zoals de volgorde bij het uitrollen
        if ($p -eq 'E') { $tabs += & $tab 'TabAutopilot' 'Autopilot' $auto }
        $tabs += & $tab "$($p)_TabItem" $script:TabDefs[$p].Header (Get-TabXaml -P $p -IsApp ($p -eq 'A'))
    }
    $tabs += & $tab 'TabFilters' 'Filters' $script:FilterTabXaml
    $tabs += & $tab 'TabOverview' 'Assignments overview' $script:OverviewTabXaml
    $xaml = $script:MainXaml.Replace('{{TABS}}', $tabs).Replace('{{STYLES}}', $script:StylesXaml)
    $script:Window = ConvertFrom-Xaml $xaml

    foreach ($n in 'BtnConnect', 'LblConn', 'MainTabs', 'TabAutopilot', 'BtnClearLog', 'LogBox', 'LogPara', 'StatusBar', 'LblStatus') {
        Set-Variable -Scope Script -Name $n -Value $script:Window.FindName($n)
    }

    foreach ($p in $script:TabDefs.Keys) { $script:Tabs[$p] = New-TabContext -Prefix $p -IsApp ($p -eq 'A') }
    foreach ($ctx in $script:Tabs.Values) { Register-TabEvents $ctx }
    Initialize-FilterTab
    Initialize-OverviewTab
    Initialize-AutopilotTab

    $script:BtnClearLog.Add_Click({ $script:LogPara.Inlines.Clear() })

    $script:BtnConnect.Add_Click({
        $n = Get-DirtyCount
        if ($n -gt 0 -and (Show-Msg "Er zijn $n item(s) met niet-opgeslagen wijzigingen. Die gaan verloren bij opnieuw verbinden. Doorgaan?" "Opnieuw verbinden" "YesNo" "Warning") -ne 'Yes') { return }
        Set-Status "Verbinding maken - browser opent zo..."
        $script:BtnConnect.IsEnabled = $false
        $script:Window.WindowState = 'Minimized'
        # Geen LoginHint: laat gewoon het normale Microsoft-inlogscherm zien,
        # zodat je daar zelf het account voor de juiste tenant intypt.
        $ok = Connect-ToGraph
        $script:Window.WindowState = 'Normal'
        [void]$script:Window.Activate()
        $script:BtnConnect.IsEnabled = $true
        if ($ok) {
            $ctx = Get-MgContext
            $acc = $ctx.Account
            $script:LblConn.Text = $acc
            $script:LblConn.Foreground = New-Brush "#53D4A6"
            $script:BtnConnect.Content = "Opnieuw verbinden"
            Set-Status "Verbonden als $acc" "success"
            Write-Log "Verbonden met Microsoft Graph als: $acc (tenant $($ctx.TenantId))" "success"
            Write-Log "Toegekende scopes: $($ctx.Scopes -join ', ')" "info"
            $missing = $script:RequiredScopes | Where-Object { $ctx.Scopes -notcontains $_ }
            if (@($missing).Count -gt 0) {
                Write-Log "LET OP: deze scope(s) staan niet in de toegekende lijst, mogelijk ontbreekt admin consent: $($missing -join ', ')" "warning"
            }
            # Mogelijk een andere tenant: filters en groepsnamen opnieuw ophalen
            $script:GroupNameCache = @{}
            $script:FiltersLoaded = $false
            $script:Filters = @{}
            Reset-TenantState
            Invoke-LoadFilterTab
        }
        else {
            Set-Status "Verbinding mislukt" "error"
            Write-Log "Verbinding met Microsoft Graph mislukt" "error"
        }
    })

    $script:Window.Add_Closing({
        $n = Get-DirtyCount
        $q = @($script:QTable.Rows | Where-Object { $_.Status -ne 'Aangemaakt' }).Count
        if ($n -gt 0 -or $q -gt 0) {
            $what = @()
            if ($n -gt 0) { $what += "$n item(s) met niet-opgeslagen wijzigingen" }
            if ($q -gt 0) { $what += "$q Autopilot-profiel(en) in de lijst die nog niet zijn aangemaakt" }
            $r = Show-Msg "Er zijn $($what -join ' en '). Toch afsluiten?" "Afsluiten" "YesNo" "Warning"
            if ($r -ne 'Yes') { $_.Cancel = $true }
        }
    })

    [void]$script:Window.ShowDialog()
}

#endregion

Show-MainWindow
