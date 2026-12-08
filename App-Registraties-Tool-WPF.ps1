#Requires -Version 5.1
<#
.SYNOPSIS
    App-registraties Beheer (WPF) - app-registraties in Entra ID instellen,
    met een (steeds ander) admin-account per klant/tenant.
.DESCRIPTION
    Tabblad App-registraties: lijst met filter; per app:
      Algemeen              naam, beschrijving, notities, doelgroep, groepsclaims,
                            ID's kopieren, openen in portal, admin-consent-URL.
      Authenticatie         redirect-URI's (web, SPA, mobiel/desktop), impliciete
                            tokens, public client flows, front-channel logout.
      Geheimen & certs      client secrets maken (waarde 1x getoond + kopieren),
                            certificaat uploaden of zelfondertekend maken,
                            federated credentials, verwijderen.
      API-machtigingen      toevoegen (kiezer met zoeken), machtigingensets
                            (ingebouwd + eigen sets), admin consent verlenen
                            of intrekken, consent-status per machtiging.
      API & rollen          Application ID URI, eigen scopes en app-rollen.
      Eigenaren             toevoegen / verwijderen.
      Enterprise app        service principal aanmaken, aanmelden aan/uit,
                            toewijzing vereist, zichtbaar in Mijn apps,
                            gebruikers en groepen toewijzen.
      JSON                  volledige app bekijken en gericht aanpassen.
    Verder: nieuwe app (met sjabloon + set + secret + consent in 1 keer),
    exporteren/importeren (app kopieren naar een andere tenant), verloop-
    overzicht van alle secrets/certificaten (met vernieuwen), machtigingen-
    overzicht van alle apps, verwijderde apps herstellen.

    Mail-app wizard (bijv. website-contactformulier): app die via Graph alleen
    mag mailen ALS een vaste mailbox. Naam wordt afgeleid van het domein
    ("Website klant.nl - mail"). Beperking via Exchange Online RBAC for
    Applications (aanbevolen, geen Mail.Send in Entra) of Application Access
    Policy (Graph Mail.Send + admin consent). Daarna secret (standaard 24
    maanden), vervaldatum in de notities en een .ics-herinnering 30 dagen
    voor verloop. Exchange-login gebruikt hetzelfde account (+ tenant bij GDAP)
    en vereist module ExchangeOnlineManagement + rol Exchange Administrator.

    Inloggen: altijd met account-kiezer (Prompt=SelectAccount). Elke keer
    inloggen begint schoon, zodat je per klant met een ander account kunt
    werken. Eerder gebruikte account/tenant-combinaties staan onder 'Recent'.
    Het token blijft alleen in dit proces (geen cache op schijf).

    Voor elke wijziging of verwijdering wordt een JSON-back-up van de app
    gemaakt in %LOCALAPPDATA%\AppRegistratieTool\Backups\<tenant>.
.NOTES
    Vereist: Microsoft.Graph.Authentication (2.33.0 aanbevolen)
      Install-Module Microsoft.Graph.Authentication -RequiredVersion 2.33.0 -Scope CurrentUser
    Rollen: Application Administrator of Cloud Application Administrator.
            Admin consent voor Microsoft Graph-toepassingsmachtigingen:
            Privileged Role Administrator of Global Administrator.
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
Add-Type -AssemblyName System.Windows.Forms

#region --- Globale state ---

$script:GraphRoot   = "https://graph.microsoft.com/v1.0"
$script:GraphScopes = @(
    'Application.ReadWrite.All', 'AppRoleAssignment.ReadWrite.All',
    'DelegatedPermissionGrant.ReadWrite.All', 'Directory.Read.All'
)
$script:GraphClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e'   # Microsoft Graph Command Line Tools
$script:Window        = $null
$script:Connected     = $false
$script:Msal          = $null
$script:MsalAuthority = $null
$script:Auth          = $null
$script:TenantId      = $null
$script:OrgName       = ''
$script:MeId          = $null
$script:LongOp        = $false
$script:StopRequested = $false

$script:Apps          = @()
$script:Current       = $null     # geselecteerde app-registratie
$script:CurrentSp     = $null     # service principal (enterprise app) van de geselecteerde app
$script:SpLoaded      = $false
$script:TabLoaded     = @{}
$script:ResCache      = @{}       # appId van een API -> service principal (of $false)
$script:PermGrants    = @()
$script:SuppressSel   = $false
$script:PermOvStale   = $true
$script:DeletedStale  = $true

$script:AppDir   = Join-Path $env:LOCALAPPDATA 'AppRegistratieTool'
$script:Settings = $null

$script:GraphApiId = '00000003-0000-0000-c000-000000000000'
$script:ExoApiId   = '00000002-0000-0ff1-ce00-000000000000'

$script:KnownApis = [ordered]@{
    '00000003-0000-0000-c000-000000000000' = 'Microsoft Graph'
    '00000002-0000-0ff1-ce00-000000000000' = 'Office 365 Exchange Online'
    '00000003-0000-0ff1-ce00-000000000000' = 'Office 365 SharePoint Online'
    'c5393580-f805-4401-95e8-94b7a6ef2fc2' = 'Office 365 Management APIs'
    'c161e42e-d4df-4a3d-9b42-e7a3c31f59d4' = 'Microsoft Intune API'
    'fc780465-2017-40d4-a0c5-307022471b92' = 'WindowsDefenderATP'
    '48ac35b8-9aa8-4d74-927d-1f4a14a0b239' = 'Skype and Teams Tenant Admin API'
    '797f4846-ba00-4fd7-ba43-dac1f8f63013' = 'Azure Service Management'
    'cfa8b339-82a2-471a-a3c9-0fc0be7a4093' = 'Azure Key Vault'
    '00000009-0000-0000-c000-000000000000' = 'Power BI Service'
    '00000007-0000-0000-c000-000000000000' = 'Dynamics CRM'
}

$script:Audiences = [ordered]@{
    AzureADMyOrg                       = 'Alleen deze organisatie (single tenant)'
    AzureADMultipleOrgs                = 'Elke Entra ID-organisatie (multitenant)'
    AzureADandPersonalMicrosoftAccount = 'Multitenant + persoonlijke Microsoft-accounts'
    PersonalMicrosoftAccount           = 'Alleen persoonlijke Microsoft-accounts'
}
$script:AudShort = @{
    AzureADMyOrg = 'Single'; AzureADMultipleOrgs = 'Multi'; AzureADandPersonalMicrosoftAccount = 'Multi+MSA'; PersonalMicrosoftAccount = 'MSA'
}
$script:GroupClaims = [ordered]@{
    None             = 'Geen'
    SecurityGroup    = 'Beveiligingsgroepen'
    DirectoryRole    = 'Directory-rollen'
    ApplicationGroup = 'Alleen groepen toegewezen aan de app'
    All              = 'Alle groepen (incl. distributielijsten)'
}

# Ingebouwde machtigingensets: namen worden per tenant naar ID's vertaald
$script:BuiltinSets = @(
    @{ Name = 'Graph - Intune beheer (toepassing)'; Items = @(@{ Api = $script:GraphApiId; Type = 'Role'; Values = @(
        'DeviceManagementApps.ReadWrite.All', 'DeviceManagementConfiguration.ReadWrite.All', 'DeviceManagementManagedDevices.ReadWrite.All',
        'DeviceManagementServiceConfig.ReadWrite.All', 'DeviceManagementRBAC.ReadWrite.All', 'Group.ReadWrite.All', 'Directory.Read.All') }) }
    @{ Name = 'Graph - Intune lezen (toepassing)'; Items = @(@{ Api = $script:GraphApiId; Type = 'Role'; Values = @(
        'DeviceManagementApps.Read.All', 'DeviceManagementConfiguration.Read.All', 'DeviceManagementManagedDevices.Read.All', 'Directory.Read.All') }) }
    @{ Name = 'Graph - Gebruikers en groepen lezen (toepassing)'; Items = @(@{ Api = $script:GraphApiId; Type = 'Role'; Values = @('User.Read.All', 'Group.Read.All', 'Directory.Read.All') }) }
    @{ Name = 'Graph - Gebruikers en groepen beheren (toepassing)'; Items = @(@{ Api = $script:GraphApiId; Type = 'Role'; Values = @('User.ReadWrite.All', 'Group.ReadWrite.All', 'Directory.ReadWrite.All') }) }
    @{ Name = 'Graph - Mail verzenden (toepassing)'; Items = @(@{ Api = $script:GraphApiId; Type = 'Role'; Values = @('Mail.Send') }) }
    @{ Name = 'Graph - SharePoint/OneDrive alle sites (toepassing)'; Items = @(@{ Api = $script:GraphApiId; Type = 'Role'; Values = @('Sites.ReadWrite.All', 'Files.ReadWrite.All') }) }
    @{ Name = 'Graph - Rapporten en auditlogboek (toepassing)'; Items = @(@{ Api = $script:GraphApiId; Type = 'Role'; Values = @('Reports.Read.All', 'AuditLog.Read.All', 'Directory.Read.All') }) }
    @{ Name = 'Graph - Aanmelden en profiel (gedelegeerd)'; Items = @(@{ Api = $script:GraphApiId; Type = 'Scope'; Values = @('openid', 'profile', 'email', 'offline_access', 'User.Read') }) }
    @{ Name = 'Exchange Online - app-only beheer (Exchange.ManageAsApp)'; Items = @(@{ Api = $script:ExoApiId; Type = 'Role'; Values = @('Exchange.ManageAsApp') }) }
)

$script:Templates = [ordered]@{
    empty   = 'Leeg'
    daemon  = 'Script / achtergrondtaak (app-only met secret of certificaat)'
    desktop = 'PowerShell- of desktop-tool (interactief inloggen)'
    web     = 'Webapp (aanmelden met Entra ID)'
    spa     = 'Single-page app (SPA)'
}

$script:KindLabels = @{ user = 'Gebruikers'; group = 'Groepen' }

#endregion

#region --- UI basis-helpers ---

function New-Brush {
    param([string]$Hex)
    $b = [System.Windows.Media.BrushConverter]::new().ConvertFromString($Hex)
    $b.Freeze()
    return $b
}

function Update-UI {
    if ($script:Window) {
        $script:Window.Dispatcher.Invoke([action]{ }, [System.Windows.Threading.DispatcherPriority]::Background)
    }
}

function Show-Msg {
    param([string]$Text, [string]$Title = "Info", [string]$Button = "OK", [string]$Icon = "Information")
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
        "success" { New-Brush "#107C10" }
        "error"   { New-Brush "#C42B1C" }
        default   { New-Brush "#0078D4" }
    }
    Update-UI
}

function Enter-Busy {
    param([string]$Text)
    $script:MainArea.IsEnabled = $false
    $script:HeaderPanel.IsEnabled = $false
    $script:Window.Cursor = [System.Windows.Input.Cursors]::Wait
    if ($Text) { Set-Status $Text }
}

function Exit-Busy {
    if ($script:LongOp) { return }
    $script:MainArea.IsEnabled = $true
    $script:HeaderPanel.IsEnabled = $true
    $script:Window.Cursor = $null
}

function Start-LongOp {
    param([string]$Text)
    Enter-Busy $Text
    $script:LongOp = $true
    $script:StopRequested = $false
    $script:BtnStop.IsEnabled = $true
    $script:BtnStop.Visibility = 'Visible'
}

function Stop-LongOp {
    $script:LongOp = $false
    $script:BtnStop.Visibility = 'Collapsed'
    Exit-Busy
}

function Wait-Ui {
    param([int]$Seconds)
    for ($i = 0; $i -lt ($Seconds * 10); $i++) { Update-UI; Start-Sleep -Milliseconds 100 }
}

function New-Table {
    param([string[]]$Columns)
    $t = New-Object System.Data.DataTable
    foreach ($c in $Columns) { [void]$t.Columns.Add($c) }
    return ,$t
}

function Set-GridRows {
    param($Grid, [string[]]$Columns, $Rows)
    $t = New-Table $Columns
    foreach ($r in @($Rows)) {
        if ($null -eq $r) { continue }
        $dr = $t.NewRow()
        foreach ($c in $Columns) { $dr[$c] = [string]$r[$c] }
        [void]$t.Rows.Add($dr)
    }
    $Grid.ItemsSource = $t.DefaultView
}

function Get-SelectedRows {
    param($Grid)
    return @($Grid.SelectedItems | ForEach-Object { $_.Row })
}

function ConvertTo-Plain {
    # Diepe kopie naar hashtables/arrays; datums als ISO-tekst (PS 5.1 maakt
    # van DateTime anders "\/Date(...)\/" in JSON, wat Graph niet accepteert).
    param($InputObject)
    if ($null -eq $InputObject) { return $null }
    if ($InputObject -is [datetime]) { return $InputObject.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'") }
    if ($InputObject -is [DateTimeOffset]) { return $InputObject.UtcDateTime.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'") }
    if ($InputObject -is [byte[]]) { return [Convert]::ToBase64String($InputObject) }
    if ($InputObject -is [string] -or $InputObject -is [ValueType]) { return $InputObject }
    if ($InputObject -is [System.Collections.IDictionary]) {
        $h = [ordered]@{}
        foreach ($k in @($InputObject.Keys)) { $h[[string]$k] = ConvertTo-Plain $InputObject[$k] }
        return $h
    }
    if ($InputObject -is [System.Management.Automation.PSCustomObject]) {
        $h = [ordered]@{}
        foreach ($p in $InputObject.PSObject.Properties) { $h[$p.Name] = ConvertTo-Plain $p.Value }
        return $h
    }
    if ($InputObject -is [System.Collections.IEnumerable]) {
        $list = @(foreach ($i in $InputObject) { ,(ConvertTo-Plain $i) })
        return ,$list
    }
    return $InputObject
}

function ConvertTo-JsonText {
    param($Object)
    $json = ConvertTo-Plain $Object | ConvertTo-Json -Depth 30
    $json = $json -replace '\\u0027', "'" -replace '\\u003c', '<' -replace '\\u003e', '>' -replace '\\u0026', '&'
    return (Format-Json $json)
}

function Format-Json {
    param([string]$Json)
    $indent = 0
    $out = New-Object System.Text.StringBuilder
    foreach ($line in ($Json -split "`r?`n")) {
        $t = $line.Trim()
        if (-not $t) { continue }
        if ($t -match '^[\}\]]') { $indent = [Math]::Max(0, $indent - 1) }
        $t = $t -replace '^("[^"]*"):\s+', '$1: '
        [void]$out.AppendLine((' ' * (2 * $indent)) + $t)
        if ($t -match '[\{\[]$') { $indent++ }
    }
    return $out.ToString().TrimEnd()
}

function Get-Dt {
    param($Value)
    if ($null -eq $Value -or "$Value" -eq '') { return $null }
    if ($Value -is [datetime]) { $d = $Value }
    else {
        try { $d = [datetime]::Parse([string]$Value, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AdjustToUniversal -bor [Globalization.DateTimeStyles]::AssumeUniversal) }
        catch { return $null }
        $d = [datetime]::SpecifyKind($d, 'Utc')
    }
    if ($d.Kind -eq 'Utc') { return $d.ToLocalTime() }
    return $d
}

function Format-Dt {
    param($Value, [switch]$Time)
    $d = Get-Dt $Value
    if (-not $d) { return '' }
    if ($Time) { return $d.ToString('dd-MM-yyyy HH:mm') }
    return $d.ToString('dd-MM-yyyy')
}

function Get-Lines {
    param([string]$Text)
    return @($Text -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -Unique)
}

function Set-Clip {
    param([string]$Text, [string]$What = 'Tekst')
    if (-not $Text) { return }
    try { [System.Windows.Clipboard]::SetText($Text); Set-Status "$What gekopieerd naar het klembord" "success" }
    catch { Show-Msg "Kopieren mislukt: $_" "Klembord" | Out-Null }
}

function Test-Guid {
    param([string]$Text)
    $g = [guid]::Empty
    return [guid]::TryParse($Text, [ref]$g)
}

function Get-SafeName {
    param([string]$Text, [int]$Max = 60)
    $n = ($Text -replace '[\\/:*?"<>|]', '_').Trim()
    if ($n.Length -gt $Max) { $n = $n.Substring(0, $Max) }
    if (-not $n) { $n = 'app' }
    return $n
}

#endregion

#region --- Instellingen en back-ups ---

function Get-Settings {
    if ($script:Settings) { return $script:Settings }
    $file = Join-Path $script:AppDir 'settings.json'
    $s = $null
    if (Test-Path $file) {
        try { $s = ConvertTo-Plain (Get-Content $file -Raw -Encoding UTF8 | ConvertFrom-Json) } catch { }
    }
    if (-not $s) { $s = [ordered]@{} }
    if (-not $s.Contains('LastAdmin'))  { $s.LastAdmin = '' }
    if (-not $s.Contains('LastTenant')) { $s.LastTenant = '' }
    $s.History    = @($s.History | Where-Object { $_ })
    $s.CustomSets = @($s.CustomSets | Where-Object { $_ })
    $script:Settings = $s
    return $s
}

function Save-Settings {
    try {
        if (-not (Test-Path $script:AppDir)) { [void](New-Item -ItemType Directory -Path $script:AppDir -Force) }
        $file = Join-Path $script:AppDir 'settings.json'
        $script:Settings | ConvertTo-Json -Depth 10 | Set-Content -Path $file -Encoding UTF8
    }
    catch { Write-Log "Instellingen opslaan mislukt: $_" "warning" }
}

function Add-History {
    param([string]$Upn, [string]$Tenant, [string]$Org, [string]$TenantId)
    $s = Get-Settings
    $rest = @($s.History | Where-Object { $_ -and -not ([string]$_.upn -eq $Upn -and [string]$_.tenant -eq $Tenant) })
    $entry = [ordered]@{ upn = $Upn; tenant = $Tenant; org = $Org; tenantId = $TenantId; last = (Get-Date).ToString('s') }
    $s.History = @(@($entry) + $rest | Select-Object -First 30)
    $s.LastAdmin = $Upn
    $s.LastTenant = $Tenant
    Save-Settings
    Update-RecentCombo
}

function Update-RecentCombo {
    $s = Get-Settings
    $items = @(foreach ($h in @($s.History)) {
        $where = if ($h.org) { [string]$h.org } elseif ($h.tenant) { [string]$h.tenant } else { 'eigen tenant' }
        $t = if ($h.tenant) { "  [$($h.tenant)]" } else { '' }
        [pscustomobject]@{ Label = "$($h.upn)  ->  $where$t"; Upn = [string]$h.upn; Tenant = [string]$h.tenant }
    })
    $script:CmbRecent.ItemsSource = $items
}

function Get-BackupDir {
    $d = Join-Path $script:AppDir "Backups\$($script:TenantId)"
    if (-not (Test-Path $d)) { [void](New-Item -ItemType Directory -Path $d -Force) }
    return $d
}

function Save-Backup {
    param($Object, [string]$Action)
    if ($null -eq $Object) { return }
    try {
        $file = Join-Path (Get-BackupDir) ("{0}_{1}_{2}.json" -f (Get-Date -Format 'yyyyMMdd-HHmmss'), $Action, (Get-SafeName ([string]$Object.displayName)))
        $wrap = [ordered]@{ action = $Action; date = (Get-Date).ToString('s'); tenant = $script:TenantId; object = $Object }
        ConvertTo-JsonText $wrap | Set-Content -Path $file -Encoding UTF8
    }
    catch { Write-Log "Back-up maken mislukt: $_" "warning" }
}

#endregion

#region --- Modules en verbinding ---

function Initialize-Modules {
    # Vanaf 2.34.0 dwingt Microsoft.Graph.Authentication WAM af (geen account-kiezer)
    try { Import-Module Microsoft.Graph.Authentication -RequiredVersion 2.33.0 -ErrorAction Stop }
    catch {
        try { Import-Module Microsoft.Graph.Authentication -ErrorAction Stop }
        catch { return $false }
    }
    $script:MsalAvailable = [bool]('Microsoft.Identity.Client.PublicClientApplicationBuilder' -as [type])
    if (-not $script:MsalAvailable) {
        $base = (Get-Module Microsoft.Graph.Authentication).ModuleBase
        $sub  = if ($PSVersionTable.PSEdition -eq 'Core') { 'Core' } else { 'Desktop' }
        $dll  = Join-Path $base "Dependencies\$sub\Microsoft.Identity.Client.dll"
        if (-not (Test-Path $dll)) {
            $dll = Get-ChildItem $base -Recurse -Filter 'Microsoft.Identity.Client.dll' -ErrorAction SilentlyContinue |
                Where-Object { $_.FullName -match "\\$sub\\" } | Select-Object -First 1 -ExpandProperty FullName
        }
        if ($dll) {
            try { Add-Type -Path $dll -ErrorAction Stop; $script:MsalAvailable = $true } catch { }
        }
    }
    return $true
}

function Wait-MsalTask {
    param($Task)
    while (-not $Task.IsCompleted) { Update-UI; Start-Sleep -Milliseconds 100 }
    if ($Task.IsCanceled) { throw "Inloggen geannuleerd of verlopen" }
    if ($Task.IsFaulted) { throw $Task.Exception.GetBaseException().Message }
    return $Task.Result
}

function Get-MsalApp {
    param([string]$Tenant)
    $authority = "https://login.microsoftonline.com/$(if ($Tenant) { $Tenant } else { 'organizations' })"
    if (-not $script:Msal -or $script:MsalAuthority -ne $authority) {
        $script:Msal = [Microsoft.Identity.Client.PublicClientApplicationBuilder]::Create($script:GraphClientId).
            WithAuthority($authority).WithRedirectUri('http://localhost').Build()
        $script:MsalAuthority = $authority
    }
    return $script:Msal
}

function Connect-GraphWithToken {
    param($Result)
    $sec = ConvertTo-SecureString $Result.AccessToken -AsPlainText -Force
    Connect-MgGraph -AccessToken $sec -NoWelcome -ErrorAction Stop | Out-Null
    $script:Auth = @{ Account = $Result.Account; Expires = $Result.ExpiresOn.LocalDateTime; Scopes = @($Result.Scopes) }
}

function Connect-ToGraph {
    # Altijd de account-kiezer, en eerdere accounts in dit proces vergeten:
    # zo log je bewust in met het account dat bij deze klant hoort.
    param([string]$Tenant, [string]$LoginHint)
    try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch { }
    $script:Auth = $null
    if ($script:MsalAvailable) {
        $app = Get-MsalApp $Tenant
        foreach ($a in @((Wait-MsalTask $app.GetAccountsAsync()))) { [void](Wait-MsalTask $app.RemoveAsync($a)) }
        $b = $app.AcquireTokenInteractive([string[]]$script:GraphScopes).
            WithUseEmbeddedWebView($false).WithPrompt([Microsoft.Identity.Client.Prompt]::SelectAccount)
        if ($LoginHint) { $b = $b.WithLoginHint($LoginHint) }
        $cts = New-Object System.Threading.CancellationTokenSource ([TimeSpan]::FromMinutes(5))
        $r = Wait-MsalTask $b.ExecuteAsync($cts.Token)
        Connect-GraphWithToken $r
        return $r.Account.Username
    }
    Write-Log "MSAL niet beschikbaar - standaard Graph-login (browser kiest mogelijk automatisch een account)" "warning"
    $p = @{ Scopes = $script:GraphScopes; NoWelcome = $true; ContextScope = 'Process'; ErrorAction = 'Stop' }
    if ($Tenant) { $p.TenantId = $Tenant }
    Connect-MgGraph @p | Out-Null
    return (Get-MgContext).Account
}

function Update-GraphToken {
    if (-not $script:Auth -or (Get-Date) -lt $script:Auth.Expires.AddMinutes(-5)) { return }
    try {
        $r = Wait-MsalTask $script:Msal.AcquireTokenSilent([string[]]$script:GraphScopes, $script:Auth.Account).ExecuteAsync()
        Connect-GraphWithToken $r
        Write-Log "Graph-token vernieuwd (geldig tot $($script:Auth.Expires.ToString('HH:mm')))" "info"
    }
    catch {
        Write-Log "Token vernieuwen mislukt, klik zo nodig op 'Opnieuw inloggen': $_" "warning"
        $script:Auth.Expires = (Get-Date).AddHours(1)
    }
}

function Disconnect-All {
    try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch { }
    if ($script:Msal) {
        try { foreach ($a in @((Wait-MsalTask $script:Msal.GetAccountsAsync()))) { [void](Wait-MsalTask $script:Msal.RemoveAsync($a)) } } catch { }
    }
    $script:Auth = $null
    $script:Connected = $false
}

#endregion

#region --- Graph helpers ---

function Invoke-Graph {
    param([string]$Uri, [string]$Method = "GET", $Body = $null, [hashtable]$Headers = $null, [switch]$AllowNotFound, [switch]$Quiet)
    Update-GraphToken
    $short = $Uri -replace 'https://graph\.microsoft\.com/(v1\.0|beta)/', ''
    if (-not $Quiet) { Write-Log "$Method $short" "api" }
    $p = @{ Uri = $Uri; Method = $Method }
    if ($null -ne $Body) {
        $p.Body = if ($Body -is [string]) { $Body } else { ConvertTo-Plain $Body | ConvertTo-Json -Depth 30 }
        $p.ContentType = "application/json; charset=utf-8"
    }
    if ($Headers) { $p.Headers = $Headers }
    try {
        return Invoke-MgGraphRequest @p
    }
    catch {
        $errMsg = $_.Exception.Message
        if ($_.ErrorDetails.Message) {
            try {
                $detail = ($_.ErrorDetails.Message | ConvertFrom-Json)
                if ($detail.error.message) { $errMsg = $detail.error.message }
                else { $errMsg = "$errMsg - $($_.ErrorDetails.Message)" }
            }
            catch { $errMsg = "$errMsg - $($_.ErrorDetails.Message)" }
        }
        if ($AllowNotFound -and $errMsg -match 'does not exist|NotFound|404') { return $null }
        Write-Log "FOUT bij $Method $short`: $errMsg" "error"
        throw $errMsg
    }
}

function Invoke-GraphRetry {
    # Vlak na het aanmaken is een object nog niet overal bekend (replicatie)
    param([string]$Uri, [string]$Method = 'GET', $Body = $null, [int]$Tries = 6)
    for ($i = 1; $i -le $Tries; $i++) {
        try { return Invoke-Graph -Uri $Uri -Method $Method -Body $Body }
        catch {
            if ($i -ge $Tries -or "$_" -notmatch 'does not exist|not found|NotFound|ResourceNotFound|valid application|no longer exists|replica') { throw }
            Write-Log "Nog niet beschikbaar (replicatie) - opnieuw over 3 seconden..." "warning"
            Wait-Ui 3
        }
    }
}

function Get-GraphPaged {
    param([string]$Uri, [hashtable]$Headers = $null)
    $all = New-Object System.Collections.ArrayList
    do {
        $r = Invoke-Graph -Uri $Uri -Headers $Headers -Quiet
        foreach ($v in @($r.value)) { if ($null -ne $v) { [void]$all.Add($v) } }
        $Uri = $r['@odata.nextLink']
        if ($Uri) { Set-Status "$($all.Count) geladen..." }
    } while ($Uri -and -not $script:StopRequested)
    return $all.ToArray()
}

#endregion

#region --- API's en machtigingen (naam <-> ID) ---

function Get-ResourceSp {
    # Service principal van een API (Microsoft Graph, Exchange, ...) in deze tenant
    param([string]$AppId, [switch]$Create)
    if ($script:ResCache.ContainsKey($AppId) -and ($script:ResCache[$AppId] -or -not $Create)) { return $script:ResCache[$AppId] }
    $sel = "`$select=id,appId,displayName,appRoles,oauth2PermissionScopes"
    $sp = $null
    try {
        $r = Invoke-Graph "$($script:GraphRoot)/servicePrincipals?`$filter=appId eq '$AppId'&$sel" -Quiet
        $sp = @($r.value)[0]
    }
    catch { }
    if (-not $sp -and $Create) {
        try {
            Write-Log "API $(Get-ApiName $AppId) staat nog niet in deze tenant - service principal aanmaken" "info"
            [void](Invoke-Graph "$($script:GraphRoot)/servicePrincipals" -Method POST -Body @{ appId = $AppId })
            $r = Invoke-GraphRetry "$($script:GraphRoot)/servicePrincipals?`$filter=appId eq '$AppId'&$sel"
            $sp = @($r.value)[0]
        }
        catch { Write-Log "Service principal voor $AppId aanmaken mislukt: $_" "warning" }
    }
    $script:ResCache[$AppId] = $(if ($sp) { $sp } else { $false })
    return $script:ResCache[$AppId]
}

function Get-ResourceSpById {
    param([string]$SpId)
    foreach ($v in $script:ResCache.Values) { if ($v -and [string]$v.id -eq $SpId) { return $v } }
    try {
        $sp = Invoke-Graph "$($script:GraphRoot)/servicePrincipals/$SpId`?`$select=id,appId,displayName,appRoles,oauth2PermissionScopes" -Quiet
        if ($sp) { $script:ResCache[[string]$sp.appId] = $sp }
        return $sp
    }
    catch { return $null }
}

function Get-ApiName {
    param([string]$AppId)
    if ($script:KnownApis.Contains($AppId)) { return $script:KnownApis[$AppId] }
    $c = $script:ResCache[$AppId]
    if ($c) { return [string]$c.displayName }
    $own = $script:Apps | Where-Object { $_.appId -eq $AppId } | Select-Object -First 1
    if ($own) { return "$($own.displayName) (eigen app)" }
    return $AppId
}

function Get-PermInfo {
    param($Sp, [string]$Id, [string]$Type)
    $v = $null
    if ($Sp) {
        $list = if ($Type -eq 'Role') { @($Sp.appRoles) } else { @($Sp.oauth2PermissionScopes) }
        $v = $list | Where-Object { $_ -and [string]$_.id -eq $Id } | Select-Object -First 1
    }
    if (-not $v) { return @{ Value = $Id; Desc = '(onbekende machtiging)'; Admin = ($Type -eq 'Role'); Known = $false } }
    if ($Type -eq 'Role') { return @{ Value = [string]$v.value; Desc = [string]$v.displayName; Admin = $true; Known = $true } }
    return @{ Value = [string]$v.value; Desc = [string]$v.adminConsentDisplayName; Admin = ([string]$v.type -eq 'Admin'); Known = $true }
}

function Get-TypeLabel {
    param([string]$Type)
    if ($Type -eq 'Role') { return 'Toepassing' }
    return 'Gedelegeerd'
}

function Get-RraList {
    # requiredResourceAccess als bewerkbare lijst
    param($App)
    $list = New-Object System.Collections.ArrayList
    foreach ($r in @($App.requiredResourceAccess)) {
        if (-not $r) { continue }
        $items = @(foreach ($ra in @($r.resourceAccess)) { if ($ra) { @{ id = [string]$ra.id; type = [string]$ra.type } } })
        [void]$list.Add(@{ resourceAppId = [string]$r.resourceAppId; resourceAccess = $items })
    }
    return ,$list
}

function Add-ToRra {
    # Voegt machtigingen toe aan een lijst uit Get-RraList; geeft aantal nieuwe terug
    param($List, [string]$ApiId, [string]$Type, [string[]]$Ids)
    $entry = $List | Where-Object { $_.resourceAppId -eq $ApiId } | Select-Object -First 1
    if (-not $entry) {
        $entry = @{ resourceAppId = $ApiId; resourceAccess = @() }
        [void]$List.Add($entry)
    }
    $n = 0
    foreach ($id in $Ids) {
        if (@($entry.resourceAccess | Where-Object { $_.id -eq $id -and $_.type -eq $Type }).Count) { continue }
        $entry.resourceAccess = @($entry.resourceAccess) + @(@{ id = $id; type = $Type })
        $n++
    }
    return $n
}

function Get-AllSets {
    $s = Get-Settings
    $out = @()
    foreach ($b in $script:BuiltinSets) { $out += [pscustomobject]@{ Name = $b.Name; Items = $b.Items; Custom = $false } }
    foreach ($c in @($s.CustomSets)) { $out += [pscustomobject]@{ Name = "[eigen] $($c.Name)"; Items = @($c.Items); Custom = $true; RawName = [string]$c.Name } }
    return $out
}

function Get-SetText {
    param($Set)
    $sb = New-Object System.Text.StringBuilder
    foreach ($it in @($Set.Items)) {
        [void]$sb.AppendLine("$(Get-ApiName $it.Api) - $(Get-TypeLabel $it.Type):")
        foreach ($v in @($it.Values)) { [void]$sb.AppendLine("   $v") }
        [void]$sb.AppendLine()
    }
    return $sb.ToString()
}

function Resolve-PermSet {
    # Namen uit een set omzetten naar ID's in deze tenant
    param($Set)
    $items = New-Object System.Collections.ArrayList
    $missing = @()
    foreach ($it in @($Set.Items)) {
        $res = Get-ResourceSp ([string]$it.Api) -Create
        if (-not $res) { $missing += "$(Get-ApiName $it.Api) (API niet gevonden)"; continue }
        $src = if ($it.Type -eq 'Role') { @($res.appRoles) } else { @($res.oauth2PermissionScopes) }
        $ids = @()
        foreach ($v in @($it.Values)) {
            $m = $src | Where-Object { $_ -and [string]$_.value -eq [string]$v } | Select-Object -First 1
            if ($m) { $ids += [string]$m.id } else { $missing += "$v" }
        }
        if ($ids.Count) { [void]$items.Add(@{ Api = [string]$it.Api; Type = [string]$it.Type; Ids = $ids }) }
    }
    return @{ Items = $items; Missing = $missing }
}

#endregion

#region --- Overzicht-helpers ---

function Get-ExpiryState {
    param($End)
    if (-not $End) { return @('Onbekend', '#8A8A8A', '') }
    $d = [int][Math]::Floor(($End - (Get-Date)).TotalDays)
    if ($d -lt 0) { return @('Verlopen', '#C42B1C', $d) }
    if ($d -le 30) { return @('Verloopt binnenkort', '#B26200', $d) }
    return @('Geldig', '#107C10', $d)
}

function Get-Thumbprint {
    param($Value)
    if ($null -eq $Value -or "$Value" -eq '') { return '' }
    try {
        $bytes = if ($Value -is [byte[]]) { $Value } else { [Convert]::FromBase64String([string]$Value) }
        return [BitConverter]::ToString($bytes).Replace('-', '')
    }
    catch { return [string]$Value }
}

function Get-AppCreds {
    param($App)
    $out = @()
    foreach ($p in @($App.passwordCredentials)) {
        if ($null -eq $p) { continue }
        $end = Get-Dt $p.endDateTime
        $st = Get-ExpiryState $end
        $out += @{
            Soort = 'Secret'; Naam = [string]$p.displayName; Hint = $(if ($p.hint) { "$($p.hint)..." } else { '' })
            Begin = Format-Dt $p.startDateTime; Einde = Format-Dt $p.endDateTime; Dagen = [string]$st[2]; Status = $st[0]; Kleur = $st[1]
            KeyId = [string]$p.keyId; App = [string]$App.displayName; AppId = [string]$App.appId; ObjId = [string]$App.id; EndDate = $end
        }
    }
    foreach ($k in @($App.keyCredentials)) {
        if ($null -eq $k) { continue }
        $end = Get-Dt $k.endDateTime
        $st = Get-ExpiryState $end
        $out += @{
            Soort = 'Certificaat'; Naam = [string]$k.displayName; Hint = Get-Thumbprint $k.customKeyIdentifier
            Begin = Format-Dt $k.startDateTime; Einde = Format-Dt $k.endDateTime; Dagen = [string]$st[2]; Status = $st[0]; Kleur = $st[1]
            KeyId = [string]$k.keyId; App = [string]$App.displayName; AppId = [string]$App.appId; ObjId = [string]$App.id; EndDate = $end
        }
    }
    return $out
}

function Get-AppRow {
    param($App)
    $creds = @(Get-AppCreds $App)
    $nSec = @($creds | Where-Object { $_.Soort -eq 'Secret' }).Count
    $nCer = @($creds | Where-Object { $_.Soort -eq 'Certificaat' }).Count
    $valid = @($creds | Where-Object { $_.EndDate -and $_.EndDate -ge (Get-Date) } | Sort-Object { $_.EndDate })
    $expired = @($creds | Where-Object { $_.EndDate -and $_.EndDate -lt (Get-Date) })
    $status = '-'; $kleur = '#8A8A8A'; $warn = $false
    if ($creds.Count) {
        if (-not $valid.Count) { $status = 'Verlopen'; $kleur = '#C42B1C'; $warn = $true }
        else {
            $days = [int][Math]::Floor(($valid[0].EndDate - (Get-Date)).TotalDays)
            if ($days -le 30) { $status = "Verloopt over $days d ($($valid[0].Einde))"; $kleur = '#B26200'; $warn = $true }
            else {
                $status = "Geldig tot $($valid[0].Einde)"
                if ($expired.Count) { $status += " (+$($expired.Count) verlopen)" }
                $kleur = '#107C10'
            }
        }
    }
    $nApp = 0; $nDel = 0
    foreach ($r in @($App.requiredResourceAccess)) {
        foreach ($ra in @($r.resourceAccess)) { if ($ra.type -eq 'Role') { $nApp++ } elseif ($ra) { $nDel++ } }
    }
    $perm = @()
    if ($nApp) { $perm += "$nApp app" }
    if ($nDel) { $perm += "$nDel gedel." }
    return @{
        Naam = [string]$App.displayName; AppId = [string]$App.appId; Id = [string]$App.id
        Doelgroep = [string]$script:AudShort[[string]$App.signInAudience]
        Aangemaakt = Format-Dt $App.createdDateTime
        Geheimen = $(if ($creds.Count) { "$nSec / $nCer" } else { '' })
        Verloop = $status; Kleur = $kleur; Machtigingen = ($perm -join ', ')
        Warn = $warn; HasApp = ($nApp -gt 0); NoCreds = (-not $creds.Count); Multi = ([string]$App.signInAudience -ne 'AzureADMyOrg')
    }
}

#endregion


#region --- Dialogen ---

function ConvertFrom-Xaml {
    param([string]$Text)
    [xml]$x = $Text
    return [System.Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader $x))
}

function Get-StyleDictionary {
    return (ConvertFrom-Xaml "<ResourceDictionary xmlns=`"http://schemas.microsoft.com/winfx/2006/xaml/presentation`" xmlns:x=`"http://schemas.microsoft.com/winfx/2006/xaml`">$($script:StylesXaml)</ResourceDictionary>")
}

function Show-InputDialog {
    # Velden: @( @{ Key; Label; Value; Multi; Options; Check } )
    param([string]$Title, $Fields, [string]$Hint = '', [int]$Width = 540, $Owner = $script:Window)
    $w = New-Object System.Windows.Window
    $w.Title = $Title; $w.Width = $Width; $w.SizeToContent = 'Height'; $w.WindowStartupLocation = 'CenterOwner'
    $w.FontFamily = 'Segoe UI'; $w.FontSize = 12; $w.Background = New-Brush '#F5F5F5'; $w.ResizeMode = 'NoResize'
    if ($Owner) { $w.Owner = $Owner }
    $w.Resources = Get-StyleDictionary
    $sp = New-Object System.Windows.Controls.StackPanel
    $sp.Margin = '14'
    if ($Hint) {
        $h = New-Object System.Windows.Controls.TextBlock
        $h.Text = $Hint; $h.TextWrapping = 'Wrap'; $h.Foreground = New-Brush '#555555'; $h.Margin = '0,0,0,10'
        [void]$sp.Children.Add($h)
    }
    $ctl = @{}
    foreach ($f in $Fields) {
        if (-not $f.Check) {
            $l = New-Object System.Windows.Controls.TextBlock
            $l.Text = $f.Label; $l.Margin = '0,0,0,3'
            [void]$sp.Children.Add($l)
        }
        if ($f.Options) {
            $c = New-Object System.Windows.Controls.ComboBox
            $c.ItemsSource = @($f.Options); $c.Margin = '0,0,0,8'; $c.Height = 26
            $c.SelectedItem = $(if ($f.Value) { $f.Value } else { @($f.Options)[0] })
        }
        elseif ($f.Check) {
            $c = New-Object System.Windows.Controls.CheckBox
            $c.Content = $f.Check; $c.IsChecked = [bool]$f.Value; $c.Margin = '0,0,0,8'
        }
        else {
            $c = New-Object System.Windows.Controls.TextBox
            $c.Text = [string]$f.Value; $c.Margin = '0,0,0,8'; $c.Padding = '4,3'
            if ($f.Multi) {
                $c.AcceptsReturn = $true; $c.Height = 110; $c.TextWrapping = 'NoWrap'
                $c.VerticalScrollBarVisibility = 'Auto'; $c.FontFamily = 'Consolas'
            }
        }
        $ctl[$f.Key] = $c
        [void]$sp.Children.Add($c)
    }
    $bp = New-Object System.Windows.Controls.StackPanel
    $bp.Orientation = 'Horizontal'; $bp.HorizontalAlignment = 'Right'; $bp.Margin = '0,6,0,0'
    $ok = New-Object System.Windows.Controls.Button
    $ok.Content = 'OK'; $ok.Style = $w.Resources['BtnGreen']; $ok.IsDefault = -not ($Fields | Where-Object { $_.Multi })
    $cancel = New-Object System.Windows.Controls.Button
    $cancel.Content = 'Annuleren'; $cancel.Style = $w.Resources['BtnGray']; $cancel.IsCancel = $true
    [void]$bp.Children.Add($ok); [void]$bp.Children.Add($cancel)
    [void]$sp.Children.Add($bp)
    $w.Content = $sp
    $ok.Add_Click({ $w.DialogResult = $true })
    $w.Add_ContentRendered({ $first = $sp.Children | Where-Object { $_ -is [System.Windows.Controls.TextBox] } | Select-Object -First 1; if ($first) { [void]$first.Focus(); $first.SelectAll() } })
    if (-not $w.ShowDialog()) { return $null }
    $res = @{}
    foreach ($k in $ctl.Keys) {
        $c = $ctl[$k]
        $res[$k] = if ($c -is [System.Windows.Controls.ComboBox]) { [string]$c.SelectedItem }
                   elseif ($c -is [System.Windows.Controls.CheckBox]) { [bool]$c.IsChecked }
                   else { $c.Text }
    }
    return $res
}

function Show-ValuesWindow {
    # Toont waarden (bijv. een nieuw secret) met kopieerknoppen.
    # Items: @( @{ Label; Value } )
    param([string]$Title, [string]$Intro, $Items, [string]$Warning = '')
    $w = New-Object System.Windows.Window
    $w.Title = $Title; $w.Width = 760; $w.SizeToContent = 'Height'; $w.WindowStartupLocation = 'CenterOwner'
    $w.FontFamily = 'Segoe UI'; $w.FontSize = 12; $w.Background = New-Brush '#F5F5F5'; $w.ResizeMode = 'NoResize'
    $w.Owner = $script:Window
    $w.Resources = Get-StyleDictionary
    $sp = New-Object System.Windows.Controls.StackPanel
    $sp.Margin = '14'
    if ($Intro) {
        $t = New-Object System.Windows.Controls.TextBlock
        $t.Text = $Intro; $t.TextWrapping = 'Wrap'; $t.Margin = '0,0,0,10'
        [void]$sp.Children.Add($t)
    }
    if ($Warning) {
        $b = New-Object System.Windows.Controls.Border
        $b.Background = New-Brush '#FFF4CE'; $b.BorderBrush = New-Brush '#E0C060'; $b.BorderThickness = '1'; $b.Padding = '8'; $b.Margin = '0,0,0,10'
        $t = New-Object System.Windows.Controls.TextBlock
        $t.Text = $Warning; $t.TextWrapping = 'Wrap'; $t.FontWeight = 'SemiBold'
        $b.Child = $t
        [void]$sp.Children.Add($b)
    }
    $grid = New-Object System.Windows.Controls.Grid
    foreach ($wd in 170, -1, 90) {
        $cd = New-Object System.Windows.Controls.ColumnDefinition
        $cd.Width = if ($wd -lt 0) { New-Object System.Windows.GridLength(1, 'Star') } else { New-Object System.Windows.GridLength($wd) }
        $grid.ColumnDefinitions.Add($cd)
    }
    $all = New-Object System.Text.StringBuilder
    $row = 0
    foreach ($it in $Items) {
        $grid.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition))
        $l = New-Object System.Windows.Controls.TextBlock
        $l.Text = $it.Label; $l.VerticalAlignment = 'Center'; $l.Margin = '0,0,8,6'
        [System.Windows.Controls.Grid]::SetRow($l, $row)
        $tb = New-Object System.Windows.Controls.TextBox
        $tb.Text = [string]$it.Value; $tb.IsReadOnly = $true; $tb.FontFamily = 'Consolas'; $tb.Height = 26; $tb.VerticalContentAlignment = 'Center'; $tb.Margin = '0,0,0,6'
        [System.Windows.Controls.Grid]::SetRow($tb, $row); [System.Windows.Controls.Grid]::SetColumn($tb, 1)
        $btn = New-Object System.Windows.Controls.Button
        $btn.Content = 'Kopieren'; $btn.Style = $w.Resources['BtnBlue']; $btn.Margin = '8,0,0,6'; $btn.Padding = '8,3'; $btn.Tag = [string]$it.Value
        $btn.Add_Click({ param($s) try { [System.Windows.Clipboard]::SetText([string]$s.Tag) } catch { } })
        [System.Windows.Controls.Grid]::SetRow($btn, $row); [System.Windows.Controls.Grid]::SetColumn($btn, 2)
        [void]$grid.Children.Add($l); [void]$grid.Children.Add($tb); [void]$grid.Children.Add($btn)
        [void]$all.AppendLine("$($it.Label): $($it.Value)")
        $row++
    }
    [void]$sp.Children.Add($grid)
    $bp = New-Object System.Windows.Controls.StackPanel
    $bp.Orientation = 'Horizontal'; $bp.HorizontalAlignment = 'Right'; $bp.Margin = '0,10,0,0'
    $ba = New-Object System.Windows.Controls.Button
    $ba.Content = 'Alles kopieren'; $ba.Style = $w.Resources['BtnBlue']; $ba.Tag = $all.ToString()
    $ba.Add_Click({ param($s) try { [System.Windows.Clipboard]::SetText([string]$s.Tag) } catch { } })
    $bc = New-Object System.Windows.Controls.Button
    $bc.Content = 'Sluiten'; $bc.Style = $w.Resources['BtnGray']; $bc.IsCancel = $true
    [void]$bp.Children.Add($ba); [void]$bp.Children.Add($bc)
    [void]$sp.Children.Add($bp)
    $w.Content = $sp
    [void]$w.ShowDialog()
}

function Show-TextWindow {
    param([string]$Title, [string]$Text)
    $w = New-Object System.Windows.Window
    $w.Title = $Title; $w.Width = 820; $w.Height = 640; $w.WindowStartupLocation = 'CenterOwner'; $w.Owner = $script:Window
    $tb = New-Object System.Windows.Controls.TextBox
    $tb.Text = $Text; $tb.IsReadOnly = $true; $tb.FontFamily = 'Consolas'; $tb.FontSize = 12
    $tb.VerticalScrollBarVisibility = 'Auto'; $tb.HorizontalScrollBarVisibility = 'Auto'; $tb.Padding = '6'
    $w.Content = $tb
    [void]$w.ShowDialog()
}

function Search-Objects {
    param([string]$Kind, [string]$Text)
    $q = $Text.Trim().Replace('"', '')
    $hdr = @{ ConsistencyLevel = 'eventual' }
    $out = @()
    if ($Kind -eq 'user') {
        $uri = if ($q) { "$($script:GraphRoot)/users?`$search=`"displayName:$q`" OR `"userPrincipalName:$q`"&`$select=id,displayName,userPrincipalName&`$top=50&`$orderby=displayName" }
               else { "$($script:GraphRoot)/users?`$select=id,displayName,userPrincipalName&`$top=50&`$orderby=displayName&`$count=true" }
        $r = Invoke-Graph $uri -Headers $hdr -Quiet
        $out = @($r.value | ForEach-Object { @{ id = [string]$_.id; kind = 'user'; name = "$($_.displayName) ($($_.userPrincipalName))" } })
    }
    elseif ($Kind -eq 'group') {
        $uri = if ($q) { "$($script:GraphRoot)/groups?`$search=`"displayName:$q`"&`$select=id,displayName&`$top=50&`$orderby=displayName" }
               else { "$($script:GraphRoot)/groups?`$select=id,displayName&`$top=50&`$orderby=displayName&`$count=true" }
        $r = Invoke-Graph $uri -Headers $hdr -Quiet
        $out = @($r.value | ForEach-Object { @{ id = [string]$_.id; kind = 'group'; name = [string]$_.displayName } })
    }
    return $out
}

function Show-ObjectPicker {
    param([string[]]$Kinds = @('user'), [string]$Title = 'Kiezen', [switch]$Single)
    $xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="620" Height="560" WindowStartupLocation="CenterOwner" FontFamily="Segoe UI" FontSize="12" Background="#F5F5F5">
  <Window.Resources>{{STYLES}}</Window.Resources>
  <DockPanel Margin="12">
    <DockPanel DockPanel.Dock="Top" Margin="0,0,0,8">
      <ComboBox x:Name="CmbKind" DockPanel.Dock="Left" Width="120" Margin="0,0,8,0" DisplayMemberPath="Label"/>
      <Button x:Name="BtnFind" DockPanel.Dock="Right" Content="Zoeken" Margin="8,0,0,0"/>
      <TextBox x:Name="TxtFind" Height="26" VerticalContentAlignment="Center"/>
    </DockPanel>
    <TextBlock DockPanel.Dock="Top" Style="{StaticResource Hint}" Text="Typ (een deel van) de naam en druk op Enter. Ctrl/Shift voor meerdere."/>
    <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,8,0,0">
      <Button x:Name="BtnOk" Content="Toevoegen" Style="{StaticResource BtnGreen}"/>
      <Button x:Name="BtnCancel" Content="Annuleren" Style="{StaticResource BtnGray}" IsCancel="True"/>
    </StackPanel>
    <ListBox x:Name="LstRes" SelectionMode="Extended" DisplayMemberPath="name"/>
  </DockPanel>
</Window>
'@
    $w = ConvertFrom-Xaml $xaml.Replace('{{STYLES}}', $script:StylesXaml)
    $w.Title = $Title
    $w.Owner = $script:Window
    $cmb = $w.FindName('CmbKind'); $txt = $w.FindName('TxtFind'); $lst = $w.FindName('LstRes')
    if ($Single) { $lst.SelectionMode = 'Single' }
    $cmb.ItemsSource = @($Kinds | ForEach-Object { [pscustomobject]@{ Kind = $_; Label = $script:KindLabels[$_] } })
    $cmb.SelectedIndex = 0
    if ($Kinds.Count -eq 1) { $cmb.Visibility = 'Collapsed' }
    $find = {
        try {
            $w.Cursor = [System.Windows.Input.Cursors]::Wait
            $res = @(Search-Objects ([string]$cmb.SelectedItem.Kind) $txt.Text)
            $lst.ItemsSource = @($res | ForEach-Object { [pscustomobject]$_ })
        }
        catch { [System.Windows.MessageBox]::Show($w, "Zoeken mislukt:`n$_", 'Fout', 'OK', 'Error') | Out-Null }
        finally { $w.Cursor = $null }
    }
    $w.FindName('BtnFind').Add_Click($find)
    $txt.Add_KeyDown({ if ($_.Key -eq 'Return') { & $find } })
    $cmb.Add_SelectionChanged({ & $find })
    $lst.Add_MouseDoubleClick({ if ($lst.SelectedItem) { $w.DialogResult = $true } })
    $w.FindName('BtnOk').Add_Click({ if ($lst.SelectedItems.Count) { $w.DialogResult = $true } })
    $w.Add_ContentRendered({ [void]$txt.Focus(); & $find })
    if ($w.ShowDialog()) {
        return @($lst.SelectedItems | ForEach-Object { @{ id = $_.id; kind = $_.kind; name = $_.name } })
    }
    return @()
}

$script:PermPickerXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="API-machtigingen toevoegen" Width="860" Height="700" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="12" Background="#F5F5F5">
  <Window.Resources>{{STYLES}}</Window.Resources>
  <DockPanel Margin="12">
    <Grid DockPanel.Dock="Top">
      <Grid.ColumnDefinitions><ColumnDefinition Width="90"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
      <Grid.RowDefinitions><RowDefinition/><RowDefinition/></Grid.RowDefinitions>
      <TextBlock Text="API" Style="{StaticResource FieldLabel}"/>
      <ComboBox x:Name="CmbApi" Grid.Column="1" Grid.ColumnSpan="2" Height="26" Margin="0,0,0,6" DisplayMemberPath="Label"/>
      <TextBlock Grid.Row="1" Text="Andere API" Style="{StaticResource FieldLabel}"/>
      <TextBox x:Name="TxtApiFind" Grid.Row="1" Grid.Column="1" Style="{StaticResource FieldBox}"
               ToolTip="Naam of app-ID van een API (service principal) in deze tenant, bijv. een eigen API"/>
      <Button x:Name="BtnApiFind" Grid.Row="1" Grid.Column="2" Content="Zoeken" Margin="8,0,0,6" Padding="10,3"/>
    </Grid>
    <StackPanel DockPanel.Dock="Top" Orientation="Horizontal" Margin="0,4,0,8">
      <RadioButton x:Name="RbApp" Content="Toepassingsmachtigingen (app-only, zonder gebruiker)" Margin="0,0,24,0" IsChecked="True"/>
      <RadioButton x:Name="RbDel" Content="Gedelegeerde machtigingen (namens de ingelogde gebruiker)"/>
    </StackPanel>
    <DockPanel DockPanel.Dock="Top" Margin="0,0,0,6">
      <TextBlock Text="Filter:" VerticalAlignment="Center" Margin="0,0,6,0"/>
      <TextBox x:Name="TxtPermFind" Height="26" VerticalContentAlignment="Center" ToolTip="Zoekt in naam en omschrijving, bijv. DeviceManagement of Mail"/>
    </DockPanel>
    <TextBlock DockPanel.Dock="Top" Style="{StaticResource Hint}" Text="Klik op machtigingen om ze aan of uit te vinken. Je kunt wisselen van API en type; de selectie blijft bewaard."/>
    <DockPanel DockPanel.Dock="Bottom" Margin="0,8,0,0">
      <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
        <Button x:Name="BtnOk" Content="Toevoegen" Style="{StaticResource BtnGreen}"/>
        <Button x:Name="BtnCancel" Content="Annuleren" Style="{StaticResource BtnGray}" IsCancel="True"/>
      </StackPanel>
      <TextBlock x:Name="LblSel" VerticalAlignment="Center" Foreground="Gray" TextWrapping="Wrap"/>
    </DockPanel>
    <ListBox x:Name="LstPerms" SelectionMode="Multiple" ScrollViewer.HorizontalScrollBarVisibility="Disabled">
      <ListBox.ItemTemplate>
        <DataTemplate>
          <StackPanel Margin="2,3">
            <StackPanel Orientation="Horizontal">
              <TextBlock Text="{Binding Value}" FontWeight="SemiBold"/>
              <TextBlock Text="{Binding Extra}" Foreground="#B26200" Margin="10,0,0,0"/>
            </StackPanel>
            <TextBlock Text="{Binding Desc}" Foreground="#555555" TextWrapping="Wrap"/>
          </StackPanel>
        </DataTemplate>
      </ListBox.ItemTemplate>
    </ListBox>
  </DockPanel>
</Window>
'@

function Show-PermPicker {
    # Geeft een lijst @{ Api; Type; Id } terug
    $app = $script:Current
    $w = ConvertFrom-Xaml $script:PermPickerXaml.Replace('{{STYLES}}', $script:StylesXaml)
    $w.Owner = $script:Window
    $cmb = $w.FindName('CmbApi'); $lst = $w.FindName('LstPerms'); $txt = $w.FindName('TxtPermFind'); $lbl = $w.FindName('LblSel')
    $rbApp = $w.FindName('RbApp'); $rbDel = $w.FindName('RbDel'); $txtApi = $w.FindName('TxtApiFind')
    $st = @{ Sp = $null; ApiId = ''; Chosen = @{}; Busy = $false }
    $existing = @{}
    foreach ($r in @($app.requiredResourceAccess)) { foreach ($ra in @($r.resourceAccess)) { if ($ra) { $existing["$($r.resourceAppId)|$($ra.type)|$($ra.id)"] = $true } } }

    $apis = New-Object 'System.Collections.ObjectModel.ObservableCollection[object]'
    foreach ($k in $script:KnownApis.Keys) { $apis.Add([pscustomobject]@{ Id = $k; Label = $script:KnownApis[$k] }) }
    foreach ($r in @($app.requiredResourceAccess)) {
        if ($r -and -not @($apis | Where-Object { $_.Id -eq $r.resourceAppId }).Count) { $apis.Add([pscustomobject]@{ Id = [string]$r.resourceAppId; Label = Get-ApiName $r.resourceAppId }) }
    }
    $cmb.ItemsSource = $apis

    $fill = {
        $st.Busy = $true
        try {
            $type = if ($rbApp.IsChecked) { 'Role' } else { 'Scope' }
            $f = $txt.Text.Trim()
            $items = @()
            if ($st.Sp) {
                $src = if ($type -eq 'Role') { @($st.Sp.appRoles) } else { @($st.Sp.oauth2PermissionScopes) }
                foreach ($p in @($src | Where-Object { $_ -and $_.isEnabled -ne $false } | Sort-Object { [string]$_.value })) {
                    $desc = if ($type -eq 'Role') { "$($p.displayName) - $($p.description)" } else { "$($p.adminConsentDisplayName) - $($p.adminConsentDescription)" }
                    if ($f -and "$($p.value) $desc" -notlike "*$f*") { continue }
                    $key = "$($st.ApiId)|$type|$($p.id)"
                    $extra = @()
                    if ($existing.ContainsKey($key)) { $extra += 'al toegevoegd' }
                    if ($type -eq 'Role' -or [string]$p.type -eq 'Admin') { $extra += 'beheerder-consent vereist' }
                    $items += [pscustomobject]@{ Id = [string]$p.id; Value = [string]$p.value; Desc = $desc; Extra = ($extra -join ', '); Key = $key; Type = $type }
                }
            }
            $lst.ItemsSource = $items
            foreach ($i in $items) { if ($st.Chosen.ContainsKey($i.Key)) { [void]$lst.SelectedItems.Add($i) } }
            $names = @($st.Chosen.Values | ForEach-Object { $_.Value })
            $lbl.Text = if ($names.Count) { "$($names.Count) geselecteerd: $($names -join ', ')" } elseif (-not $st.Sp -and $st.ApiId) { 'Deze API is niet gevonden in de tenant.' } else { 'Niets geselecteerd' }
        }
        finally { $st.Busy = $false }
    }
    $lst.Add_SelectionChanged({
        if ($st.Busy) { return }
        foreach ($i in @($_.AddedItems)) { $st.Chosen[$i.Key] = @{ Api = $st.ApiId; Type = $i.Type; Id = $i.Id; Value = $i.Value } }
        foreach ($i in @($_.RemovedItems)) { $st.Chosen.Remove($i.Key) }
        $names = @($st.Chosen.Values | ForEach-Object { $_.Value })
        $lbl.Text = if ($names.Count) { "$($names.Count) geselecteerd: $($names -join ', ')" } else { 'Niets geselecteerd' }
    })
    $cmb.Add_SelectionChanged({
        $sel = $cmb.SelectedItem
        if (-not $sel) { return }
        $w.Cursor = [System.Windows.Input.Cursors]::Wait
        try {
            $st.ApiId = [string]$sel.Id
            $st.Sp = Get-ResourceSp $st.ApiId -Create
            if ($st.Sp -and $sel.Label -eq $sel.Id) { $sel.Label = [string]$st.Sp.displayName }
        }
        finally { $w.Cursor = $null }
        & $fill
    })
    $rbApp.Add_Checked({ & $fill })
    $rbDel.Add_Checked({ & $fill })
    $txt.Add_TextChanged({ & $fill })
    $findApi = {
        $q = $txtApi.Text.Trim().Replace('"', '').Replace("'", '')
        if (-not $q) { return }
        $w.Cursor = [System.Windows.Input.Cursors]::Wait
        try {
            $uri = if (Test-Guid $q) { "$($script:GraphRoot)/servicePrincipals?`$filter=appId eq '$q'&`$select=appId,displayName" }
                   else { "$($script:GraphRoot)/servicePrincipals?`$search=`"displayName:$q`"&`$select=appId,displayName&`$top=25" }
            $r = Invoke-Graph $uri -Headers @{ ConsistencyLevel = 'eventual' } -Quiet
            $found = @($r.value)
            if (-not $found.Count) { [System.Windows.MessageBox]::Show($w, "Geen API gevonden voor '$q'.", 'Zoeken') | Out-Null; return }
            $first = $null
            foreach ($f in $found) {
                $ex = @($apis | Where-Object { $_.Id -eq $f.appId })[0]
                if (-not $ex) { $ex = [pscustomobject]@{ Id = [string]$f.appId; Label = "$($f.displayName)  ($($f.appId))" }; $apis.Add($ex) }
                if (-not $first) { $first = $ex }
            }
            $cmb.SelectedItem = $first
            if ($found.Count -gt 1) { $lbl.Text = "$($found.Count) API's gevonden en toegevoegd aan de lijst bovenaan." }
        }
        catch { [System.Windows.MessageBox]::Show($w, "Zoeken mislukt:`n$_", 'Fout', 'OK', 'Error') | Out-Null }
        finally { $w.Cursor = $null }
    }
    $w.FindName('BtnApiFind').Add_Click($findApi)
    $txtApi.Add_KeyDown({ if ($_.Key -eq 'Return') { & $findApi } })
    $w.FindName('BtnOk').Add_Click({ if ($st.Chosen.Count) { $w.DialogResult = $true } })
    $w.Add_ContentRendered({ $cmb.SelectedIndex = 0; [void]$txt.Focus() })
    if ($w.ShowDialog()) { return @($st.Chosen.Values) }
    return @()
}

function Show-SetPicker {
    # Kies een machtigingenset; eigen sets kunnen hier ook verwijderd worden
    $w = New-Object System.Windows.Window
    $w.Title = 'Machtigingenset toepassen'; $w.Width = 860; $w.Height = 520; $w.WindowStartupLocation = 'CenterOwner'
    $w.FontFamily = 'Segoe UI'; $w.FontSize = 12; $w.Background = New-Brush '#F5F5F5'; $w.Owner = $script:Window
    $w.Resources = Get-StyleDictionary
    $dp = New-Object System.Windows.Controls.DockPanel
    $dp.Margin = '12'
    $hint = New-Object System.Windows.Controls.TextBlock
    $hint.Text = "Kies een set. De machtigingen worden op naam opgezocht in deze tenant en toegevoegd aan de app (bestaande blijven staan). Eigen sets maak je met 'Opslaan als set' op het tabblad API-machtigingen."
    $hint.TextWrapping = 'Wrap'; $hint.Foreground = New-Brush '#555555'; $hint.Margin = '0,0,0,8'
    [System.Windows.Controls.DockPanel]::SetDock($hint, 'Top')
    [void]$dp.Children.Add($hint)
    $bp = New-Object System.Windows.Controls.StackPanel
    $bp.Orientation = 'Horizontal'; $bp.HorizontalAlignment = 'Right'; $bp.Margin = '0,8,0,0'
    [System.Windows.Controls.DockPanel]::SetDock($bp, 'Bottom')
    $bDel = New-Object System.Windows.Controls.Button; $bDel.Content = 'Eigen set verwijderen'; $bDel.Style = $w.Resources['BtnRed']
    $bOk = New-Object System.Windows.Controls.Button; $bOk.Content = 'Toepassen'; $bOk.Style = $w.Resources['BtnGreen']
    $bCa = New-Object System.Windows.Controls.Button; $bCa.Content = 'Annuleren'; $bCa.Style = $w.Resources['BtnGray']; $bCa.IsCancel = $true
    [void]$bp.Children.Add($bDel); [void]$bp.Children.Add($bOk); [void]$bp.Children.Add($bCa)
    [void]$dp.Children.Add($bp)
    $g = New-Object System.Windows.Controls.Grid
    $c1 = New-Object System.Windows.Controls.ColumnDefinition; $c1.Width = New-Object System.Windows.GridLength(1, 'Star')
    $c2 = New-Object System.Windows.Controls.ColumnDefinition; $c2.Width = New-Object System.Windows.GridLength(1, 'Star')
    $g.ColumnDefinitions.Add($c1); $g.ColumnDefinitions.Add($c2)
    $lst = New-Object System.Windows.Controls.ListBox
    $lst.DisplayMemberPath = 'Name'; $lst.Margin = '0,0,8,0'
    $prev = New-Object System.Windows.Controls.TextBox
    $prev.IsReadOnly = $true; $prev.FontFamily = 'Consolas'; $prev.VerticalScrollBarVisibility = 'Auto'; $prev.Padding = '6'
    [System.Windows.Controls.Grid]::SetColumn($prev, 1)
    [void]$g.Children.Add($lst); [void]$g.Children.Add($prev)
    [void]$dp.Children.Add($g)
    $w.Content = $dp
    $lst.ItemsSource = @(Get-AllSets)
    $lst.Add_SelectionChanged({ if ($lst.SelectedItem) { $prev.Text = Get-SetText $lst.SelectedItem; $bDel.IsEnabled = [bool]$lst.SelectedItem.Custom } })
    $lst.Add_MouseDoubleClick({ if ($lst.SelectedItem) { $w.DialogResult = $true } })
    $bOk.Add_Click({ if ($lst.SelectedItem) { $w.DialogResult = $true } })
    $bDel.Add_Click({
        $it = $lst.SelectedItem
        if (-not $it -or -not $it.Custom) { return }
        if ([System.Windows.MessageBox]::Show($w, "Eigen set '$($it.RawName)' verwijderen?", 'Verwijderen', 'YesNo', 'Question') -ne 'Yes') { return }
        $s = Get-Settings
        $s.CustomSets = @($s.CustomSets | Where-Object { [string]$_.Name -ne $it.RawName })
        Save-Settings
        $lst.ItemsSource = @(Get-AllSets)
        $prev.Text = ''
    })
    $bDel.IsEnabled = $false
    if ($w.ShowDialog()) { return $lst.SelectedItem }
    return $null
}

#endregion


#region --- App-registraties laden en tonen ---

function Update-AllData {
    Enter-Busy "App-registraties laden..."
    try {
        $script:Apps = @(Get-GraphPaged "$($script:GraphRoot)/applications?`$top=999")
        $script:PermOvStale = $true
        $script:DeletedStale = $true
        Update-AppGrid
        Update-ExpiryGrid
        Show-AppDetail
        Invoke-MainTab
        Set-Status "Klaar - $($script:Apps.Count) app-registraties" "success"
    }
    catch { Set-Status "Laden mislukt: $_" "error" }
    finally { Exit-Busy }
}

function Update-AppGrid {
    param([string]$Select)
    $f = $script:TxtFilter.Text.Trim()
    $mode = [string]$script:CmbAppFilter.SelectedItem
    $keep = if ($Select) { @($Select) } else { @(Get-SelectedRows $script:AppGrid | ForEach-Object { $_['Id'] }) }
    $rows = foreach ($a in @($script:Apps | Sort-Object { [string]$_.displayName })) {
        $r = Get-AppRow $a
        if ($f -and "$($r.Naam) $($r.AppId) $($r.Id)" -notlike "*$f*") { continue }
        if ($mode -like 'Verlopen*' -and -not $r.Warn) { continue }
        if ($mode -like 'Met toepassings*' -and -not $r.HasApp) { continue }
        if ($mode -like 'Zonder geheimen*' -and -not $r.NoCreds) { continue }
        if ($mode -like 'Multitenant*' -and -not $r.Multi) { continue }
        $r
    }
    $rows = @($rows)
    $script:SuppressSel = $true
    try {
        Set-GridRows $script:AppGrid @('Naam', 'AppId', 'Doelgroep', 'Aangemaakt', 'Geheimen', 'Verloop', 'Kleur', 'Machtigingen', 'Id') $rows
        foreach ($item in @($script:AppGrid.Items)) {
            if ($keep -contains $item.Row['Id']) { [void]$script:AppGrid.SelectedItems.Add($item); $script:AppGrid.ScrollIntoView($item) }
        }
    }
    finally { $script:SuppressSel = $false }
    $warn = @($script:Apps | Where-Object { (Get-AppRow $_).Warn }).Count
    $script:LblCount.Text = "$($rows.Count) van $($script:Apps.Count)" + $(if ($warn) { "  -  $warn met verlopen/verlopende geheimen" } else { '' })
}

function Update-CurrentApp {
    # De geselecteerde app opnieuw ophalen na een wijziging
    if (-not $script:Current) { return }
    $id = [string]$script:Current.id
    $a = Invoke-GraphRetry "$($script:GraphRoot)/applications/$id"
    $found = $false
    $script:Apps = @($script:Apps | ForEach-Object { if ([string]$_.id -eq $id) { $found = $true; $a } else { $_ } })
    if (-not $found) { $script:Apps = @($script:Apps) + @($a) }
    $script:Current = $a
    $script:PermOvStale = $true
    Update-AppGrid -Select $id
    Update-ExpiryGrid
    Show-AppDetail
}

function Show-AppDetail {
    $sel = @(Get-SelectedRows $script:AppGrid)
    if ($sel.Count -ne 1) {
        $script:Current = $null
        $script:DetailArea.IsEnabled = $false
        $script:LblAppTitle.Text = if ($sel.Count) { "$($sel.Count) apps geselecteerd" } else { 'Selecteer een app-registratie' }
        $script:LblAppSub.Text = if ($sel.Count) { 'Exporteren en verwijderen werken op de hele selectie.' } else { '' }
        return
    }
    $id = [string]$sel[0]['Id']
    $app = $script:Apps | Where-Object { [string]$_.id -eq $id } | Select-Object -First 1
    if (-not $app) { return }
    if (-not $script:Current -or [string]$script:Current.id -ne $id) { $script:CurrentSp = $null; $script:SpLoaded = $false }
    $script:Current = $app
    $script:TabLoaded = @{}
    $script:DetailArea.IsEnabled = $true
    $script:LblAppTitle.Text = [string]$app.displayName
    $script:LblAppSub.Text = "App-ID $($app.appId)   -   $($script:Audiences[[string]$app.signInAudience])"
    Show-General
    Show-Auth
    Show-Expose
    Show-Json
    Invoke-DetailTab
}

function Invoke-DetailTab {
    if (-not $script:Current -or -not $script:DetailTabs.SelectedItem) { return }
    $tag = [string]$script:DetailTabs.SelectedItem.Tag
    if (-not $tag -or $script:TabLoaded[$tag]) { return }
    $script:TabLoaded[$tag] = $true
    switch ($tag) {
        'creds'  { Show-Creds }
        'perms'  { Show-Perms }
        'owners' { Show-Owners }
        'ent'    { Show-Enterprise }
    }
}

function Invoke-MainTab {
    if (-not $script:Connected -or -not $script:MainArea.SelectedItem) { return }
    $tag = [string]$script:MainArea.SelectedItem.Tag
    if ($tag -eq 'permov' -and $script:PermOvStale) { Update-PermOverview -Reload }
    if ($tag -eq 'deleted' -and $script:DeletedStale) { Update-DeletedGrid }
}

function Get-SelectedApps {
    $ids = @(Get-SelectedRows $script:AppGrid | ForEach-Object { $_['Id'] })
    return @($script:Apps | Where-Object { $ids -contains [string]$_.id })
}

function Update-App {
    # PATCH op de geselecteerde app (met back-up vooraf) en daarna opnieuw tonen
    param([hashtable]$Body, [string]$What = 'wijzigen')
    $app = $script:Current
    Save-Backup $app $What
    [void](Invoke-Graph "$($script:GraphRoot)/applications/$($app.id)" -Method PATCH -Body $Body)
    Write-Log "App '$($app.displayName)': $What opgeslagen" "success"
    Update-CurrentApp
}

function Invoke-Safe {
    # Voert een actie uit met busy-cursor en nette foutmelding
    param([scriptblock]$Action, [string]$Busy = 'Bezig...', [string]$Fail = 'Mislukt')
    Enter-Busy $Busy
    try { & $Action; Set-Status "Klaar" "success" }
    catch { Set-Status "$Fail" "error"; Show-Msg "$Fail`:`n$_" "Fout" "OK" "Error" | Out-Null }
    finally { Exit-Busy }
}

#endregion

#region --- Tab Algemeen ---

function Set-ComboByValue {
    param($Combo, $Map, [string]$Value)
    $items = @($Map.Keys | ForEach-Object { [pscustomobject]@{ Value = $_; Label = $Map[$_] } })
    if ($Value -and -not $Map.Contains($Value)) { $items += [pscustomobject]@{ Value = $Value; Label = $Value } }
    $Combo.ItemsSource = $items
    $Combo.SelectedItem = $items | Where-Object { $_.Value -eq $Value } | Select-Object -First 1
}

function Show-General {
    $a = $script:Current
    $script:TxtGName.Text = [string]$a.displayName
    $script:TxtGDesc.Text = [string]$a.description
    $script:TxtGNotes.Text = [string]$a.notes
    Set-ComboByValue $script:CmbGAudience $script:Audiences ([string]$a.signInAudience)
    $gc = if ($a.groupMembershipClaims) { [string]$a.groupMembershipClaims } else { 'None' }
    Set-ComboByValue $script:CmbGGroups $script:GroupClaims $gc
    $script:TxtGAppId.Text = [string]$a.appId
    $script:TxtGObjId.Text = [string]$a.id
    $script:TxtGTenant.Text = [string]$script:TenantId
    $script:TxtGPub.Text = [string]$a.publisherDomain
    $script:TxtGCreated.Text = Format-Dt $a.createdDateTime -Time
}

function Save-General {
    $a = $script:Current
    $name = $script:TxtGName.Text.Trim()
    if (-not $name) { Show-Msg "Naam is verplicht." "Algemeen" | Out-Null; return }
    $aud = [string]$script:CmbGAudience.SelectedItem.Value
    $gc = [string]$script:CmbGGroups.SelectedItem.Value
    $body = @{
        displayName = $name
        description = $(if ($script:TxtGDesc.Text.Trim()) { $script:TxtGDesc.Text.Trim() } else { $null })
        notes       = $(if ($script:TxtGNotes.Text.Trim()) { $script:TxtGNotes.Text.Trim() } else { $null })
        groupMembershipClaims = $(if ($gc -and $gc -ne 'None') { $gc } else { $null })
    }
    if ($aud -ne [string]$a.signInAudience) {
        $body.signInAudience = $aud
        if ($aud -like '*Personal*') {
            # Persoonlijke accounts vereisen v2-tokens
            $api = ConvertTo-Plain $a.api
            if (-not $api) { $api = [ordered]@{} }
            $api.requestedAccessTokenVersion = 2
            $body.api = $api
        }
    }
    Invoke-Safe -Busy 'Opslaan...' -Fail 'Opslaan mislukt' -Action { Update-App $body 'algemeen' }
}

function Open-Portal {
    param([switch]$Enterprise)
    $a = $script:Current
    if (-not $a) { return }
    if ($Enterprise) {
        $sp = Get-AppSp
        if (-not $sp) { Show-Msg "Er is nog geen enterprise app voor deze registratie." "Portal" | Out-Null; return }
        $url = "https://portal.azure.com/$($script:TenantId)/#view/Microsoft_AAD_IAM/ManagedAppMenuBlade/~/Overview/objectId/$($sp.id)/appId/$($a.appId)"
    }
    else { $url = "https://portal.azure.com/$($script:TenantId)/#view/Microsoft_AAD_RegisteredApps/ApplicationMenuBlade/~/Overview/appId/$($a.appId)" }
    Start-Process $url
}

#endregion

#region --- Tab Authenticatie ---

function Show-Auth {
    $a = $script:Current
    $script:TxtAWeb.Text = (@($a.web.redirectUris | Where-Object { $_ }) -join "`r`n")
    $script:ChkAIdTok.IsChecked = [bool]$a.web.implicitGrantSettings.enableIdTokenIssuance
    $script:ChkAAccTok.IsChecked = [bool]$a.web.implicitGrantSettings.enableAccessTokenIssuance
    $script:TxtALogout.Text = [string]$a.web.logoutUrl
    $script:TxtAHome.Text = [string]$a.web.homePageUrl
    $script:TxtASpa.Text = (@($a.spa.redirectUris | Where-Object { $_ }) -join "`r`n")
    $script:TxtAPub.Text = (@($a.publicClient.redirectUris | Where-Object { $_ }) -join "`r`n")
    $script:ChkAPublic.IsChecked = [bool]$a.isFallbackPublicClient
}

function Add-AuthLine {
    param($Box, [string]$Uri)
    $lines = @(Get-Lines $Box.Text)
    if ($lines -notcontains $Uri) { $lines += $Uri }
    $Box.Text = $lines -join "`r`n"
}

function Save-Auth {
    $web = [ordered]@{
        redirectUris = @(Get-Lines $script:TxtAWeb.Text)
        logoutUrl    = $(if ($script:TxtALogout.Text.Trim()) { $script:TxtALogout.Text.Trim() } else { $null })
        homePageUrl  = $(if ($script:TxtAHome.Text.Trim()) { $script:TxtAHome.Text.Trim() } else { $null })
        implicitGrantSettings = @{
            enableIdTokenIssuance     = [bool]$script:ChkAIdTok.IsChecked
            enableAccessTokenIssuance = [bool]$script:ChkAAccTok.IsChecked
        }
    }
    $body = @{
        web = $web
        spa = @{ redirectUris = @(Get-Lines $script:TxtASpa.Text) }
        publicClient = @{ redirectUris = @(Get-Lines $script:TxtAPub.Text) }
        isFallbackPublicClient = [bool]$script:ChkAPublic.IsChecked
    }
    Invoke-Safe -Busy 'Opslaan...' -Fail 'Opslaan mislukt' -Action { Update-App $body 'authenticatie' }
}

#endregion

#region --- Tab Geheimen en certificaten ---

function Show-Creds {
    $a = $script:Current
    $rows = @(Get-AppCreds $a)
    try {
        $fed = @(Get-GraphPaged "$($script:GraphRoot)/applications/$($a.id)/federatedIdentityCredentials")
        foreach ($f in $fed) {
            $rows += @{ Soort = 'Federated'; Naam = [string]$f.name; Hint = "$($f.issuer)  |  $($f.subject)"; Begin = ''; Einde = ''; Dagen = ''
                        Status = 'Verloopt niet'; Kleur = '#0063B1'; KeyId = [string]$f.id }
        }
    }
    catch { Write-Log "Federated credentials niet opgehaald: $_" "warning" }
    Set-GridRows $script:CredGrid @('Soort', 'Naam', 'Hint', 'Begin', 'Einde', 'Dagen', 'Status', 'Kleur', 'KeyId') $rows
}

function Get-MonthsOption {
    param([string]$Text)
    if ($Text -match '^(\d+)') { return [int]$Matches[1] }
    return 12
}

$script:DurationOptions = @('3 maanden', '6 maanden', '12 maanden (aanbevolen)', '18 maanden', '24 maanden')

function New-AppSecret {
    param($App, [string]$Name, [int]$Months)
    $body = @{ passwordCredential = @{ displayName = $Name; endDateTime = (Get-Date).AddMonths($Months).ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'") } }
    $r = Invoke-GraphRetry "$($script:GraphRoot)/applications/$($App.id)/addPassword" -Method POST -Body $body
    Write-Log "Secret '$Name' aangemaakt voor '$($App.displayName)' (geldig tot $(Format-Dt $r.endDateTime))" "success"
    return $r
}

function Show-NewSecret {
    param($App, $Secret)
    Show-ValuesWindow -Title "Nieuw client secret - $($App.displayName)" -Items @(
        @{ Label = 'Tenant-ID'; Value = $script:TenantId }
        @{ Label = 'App-ID (client-ID)'; Value = $App.appId }
        @{ Label = 'Secret-waarde'; Value = $Secret.secretText }
        @{ Label = 'Secret-ID'; Value = $Secret.keyId }
        @{ Label = 'Geldig tot'; Value = (Format-Dt $Secret.endDateTime) }
    ) -Warning 'Kopieer de secret-waarde nu en bewaar hem veilig (bijv. in de wachtwoordkluis). Hij wordt nergens opgeslagen en is hierna niet meer op te vragen.'
}

function Invoke-NewSecret {
    $a = $script:Current
    $res = Show-InputDialog -Title 'Nieuw client secret' -Fields @(
        @{ Key = 'n'; Label = 'Omschrijving'; Value = "Secret $(Get-Date -Format 'yyyy-MM-dd')" }
        @{ Key = 'd'; Label = 'Geldigheid'; Options = $script:DurationOptions; Value = $script:DurationOptions[2] }
    )
    if (-not $res) { return }
    $s = $null
    Invoke-Safe -Busy 'Secret aanmaken...' -Fail 'Secret aanmaken mislukt' -Action {
        $script:TmpSecret = New-AppSecret $a $res.n (Get-MonthsOption $res.d)
    }
    $s = $script:TmpSecret; $script:TmpSecret = $null
    if ($s) {
        Show-NewSecret $a $s
        Invoke-Safe -Busy 'Vernieuwen...' -Action { Update-CurrentApp }
    }
}

function Get-KeyCredBody {
    param($K)
    return [ordered]@{
        keyId = [string]$K.keyId; type = [string]$K.type; usage = [string]$K.usage; displayName = [string]$K.displayName
        customKeyIdentifier = ConvertTo-Plain $K.customKeyIdentifier
        startDateTime = ConvertTo-Plain $K.startDateTime; endDateTime = ConvertTo-Plain $K.endDateTime; key = $null
    }
}

function Add-CertToApp {
    param($App, [System.Security.Cryptography.X509Certificates.X509Certificate2]$Cert)
    $list = @(foreach ($k in @($App.keyCredentials)) { if ($k) { Get-KeyCredBody $k } })
    $list += [ordered]@{
        type = 'AsymmetricX509Cert'; usage = 'Verify'; displayName = $Cert.Subject
        key = [Convert]::ToBase64String($Cert.GetRawCertData())
        startDateTime = $Cert.NotBefore.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'")
        endDateTime   = $Cert.NotAfter.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'")
    }
    Save-Backup $App 'certificaat-toevoegen'
    [void](Invoke-Graph "$($script:GraphRoot)/applications/$($App.id)" -Method PATCH -Body @{ keyCredentials = $list })
    Write-Log "Certificaat $($Cert.Thumbprint) toegevoegd aan '$($App.displayName)'" "success"
}

function Invoke-UploadCert {
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Filter = 'Certificaat (*.cer;*.crt;*.pem)|*.cer;*.crt;*.pem|Alle bestanden (*.*)|*.*'
    $dlg.Title = 'Openbaar certificaat kiezen (geen .pfx met prive-sleutel)'
    if (-not $dlg.ShowDialog()) { return }
    try { $cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2 -ArgumentList $dlg.FileName }
    catch { Show-Msg "Certificaat kon niet gelezen worden:`n$_" "Certificaat" "OK" "Error" | Out-Null; return }
    $msg = "Certificaat toevoegen?`n`nOnderwerp: $($cert.Subject)`nThumbprint: $($cert.Thumbprint)`nGeldig: $($cert.NotBefore.ToString('dd-MM-yyyy')) t/m $($cert.NotAfter.ToString('dd-MM-yyyy'))"
    if ((Show-Msg $msg "Certificaat uploaden" "YesNo" "Question") -ne 'Yes') { return }
    $a = $script:Current
    Invoke-Safe -Busy 'Certificaat uploaden...' -Fail 'Uploaden mislukt' -Action { Add-CertToApp $a $cert; Update-CurrentApp }
}

function Invoke-SelfSignedCert {
    $a = $script:Current
    $res = Show-InputDialog -Title 'Zelfondertekend certificaat maken' -Hint "Het certificaat wordt gemaakt in je persoonlijke certificaatarchief (CurrentUser\My) op deze pc, het openbare deel wordt aan de app toegevoegd. Optioneel wordt ook een .pfx (met prive-sleutel) geexporteerd, beveiligd met een willekeurig wachtwoord." -Fields @(
        @{ Key = 's'; Label = 'Onderwerp'; Value = "CN=$($a.displayName)" }
        @{ Key = 'y'; Label = 'Geldigheid'; Options = @('1 jaar', '2 jaar', '3 jaar'); Value = '2 jaar' }
        @{ Key = 'p'; Check = 'Ook .pfx exporteren (met wachtwoord)'; Value = $true }
    )
    if (-not $res) { return }
    $years = [int]($res.y -replace '\D', '')
    $script:TmpCertInfo = $null
    Invoke-Safe -Busy 'Certificaat maken...' -Fail 'Certificaat maken mislukt' -Action {
        $cert = New-SelfSignedCertificate -Subject $res.s -CertStoreLocation 'Cert:\CurrentUser\My' -KeyExportPolicy Exportable `
            -KeySpec Signature -KeyLength 2048 -KeyAlgorithm RSA -HashAlgorithm SHA256 -NotAfter (Get-Date).AddYears($years) -ErrorAction Stop
        $dir = Join-Path $script:AppDir "Certificaten\$($script:TenantId)"
        if (-not (Test-Path $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
        $base = Join-Path $dir ("{0}_{1}" -f (Get-SafeName $a.displayName 40), $cert.Thumbprint)
        [void](Export-Certificate -Cert $cert -FilePath "$base.cer" -ErrorAction Stop)
        $items = @(
            @{ Label = 'Tenant-ID'; Value = $script:TenantId }
            @{ Label = 'App-ID (client-ID)'; Value = $a.appId }
            @{ Label = 'Thumbprint'; Value = $cert.Thumbprint }
            @{ Label = 'Geldig tot'; Value = $cert.NotAfter.ToString('dd-MM-yyyy') }
            @{ Label = 'Openbaar (.cer)'; Value = "$base.cer" }
        )
        if ($res.p) {
            $chars = 'abcdefghijkmnpqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ23456789!#%+'.ToCharArray()
            $pw = -join (1..20 | ForEach-Object { $chars[(Get-Random -Maximum $chars.Length)] })
            $sec = ConvertTo-SecureString $pw -AsPlainText -Force
            [void](Export-PfxCertificate -Cert $cert -FilePath "$base.pfx" -Password $sec -ErrorAction Stop)
            $items += @{ Label = 'Prive (.pfx)'; Value = "$base.pfx" }
            $items += @{ Label = 'Pfx-wachtwoord'; Value = $pw }
        }
        Add-CertToApp $a $cert
        $script:TmpCertInfo = @{ Items = $items; Dir = $dir }
        Update-CurrentApp
    }
    if ($script:TmpCertInfo) {
        Show-ValuesWindow -Title "Certificaat - $($a.displayName)" -Intro "Het certificaat staat in CurrentUser\My op deze pc en is toegevoegd aan de app. Verbinden kan bijv. met:  Connect-MgGraph -ClientId <App-ID> -TenantId <Tenant-ID> -CertificateThumbprint <Thumbprint>" `
            -Items $script:TmpCertInfo.Items -Warning $(if ($res.p) { 'Bewaar het pfx-wachtwoord nu veilig; het wordt nergens opgeslagen. Verwijder het .pfx-bestand zodra het op de juiste plek staat.' } else { '' })
        Start-Process explorer.exe "`"$($script:TmpCertInfo.Dir)`""
        $script:TmpCertInfo = $null
    }
}

function Invoke-NewFederated {
    $a = $script:Current
    $res = Show-InputDialog -Title 'Federated credential toevoegen' -Hint 'Voor workload identity federation (bijv. GitHub Actions, Azure DevOps, Kubernetes): geen secret nodig. Voorbeeld GitHub: issuer https://token.actions.githubusercontent.com, subject repo:organisatie/repo:ref:refs/heads/main' -Fields @(
        @{ Key = 'n'; Label = 'Naam (uniek, zonder spaties)'; Value = 'github-main' }
        @{ Key = 'i'; Label = 'Issuer'; Value = 'https://token.actions.githubusercontent.com' }
        @{ Key = 's'; Label = 'Subject'; Value = 'repo:organisatie/repo:ref:refs/heads/main' }
        @{ Key = 'u'; Label = 'Audience'; Value = 'api://AzureADTokenExchange' }
        @{ Key = 'd'; Label = 'Omschrijving (optioneel)'; Value = '' }
    )
    if (-not $res) { return }
    $body = @{ name = $res.n.Trim(); issuer = $res.i.Trim(); subject = $res.s.Trim(); audiences = @($res.u.Trim()) }
    if ($res.d.Trim()) { $body.description = $res.d.Trim() }
    Invoke-Safe -Busy 'Toevoegen...' -Fail 'Toevoegen mislukt' -Action {
        [void](Invoke-Graph "$($script:GraphRoot)/applications/$($a.id)/federatedIdentityCredentials" -Method POST -Body $body)
        Write-Log "Federated credential '$($body.name)' toegevoegd" "success"
        Show-Creds
    }
}

function Remove-Creds {
    $a = $script:Current
    $sel = @(Get-SelectedRows $script:CredGrid)
    if (-not $sel.Count) { Show-Msg "Selecteer eerst een of meer regels." "Verwijderen" | Out-Null; return }
    $list = ($sel | ForEach-Object { "- $($_['Soort']): $($_['Naam']) $(if ($_['Einde']) { "(tot $($_['Einde']))" })" }) -join "`n"
    if ((Show-Msg "Verwijderen uit '$($a.displayName)'?`n`n$list`n`nScripts of apps die dit gebruiken, kunnen daarna niet meer aanmelden." "Verwijderen" "YesNo" "Warning") -ne 'Yes') { return }
    Invoke-Safe -Busy 'Verwijderen...' -Fail 'Verwijderen mislukt' -Action {
        Save-Backup $a 'geheimen-verwijderen'
        $certIds = @()
        foreach ($r in $sel) {
            switch ($r['Soort']) {
                'Secret' {
                    [void](Invoke-Graph "$($script:GraphRoot)/applications/$($a.id)/removePassword" -Method POST -Body @{ keyId = $r['KeyId'] })
                    Write-Log "Secret '$($r['Naam'])' verwijderd" "success"
                }
                'Certificaat' { $certIds += [string]$r['KeyId'] }
                'Federated' {
                    [void](Invoke-Graph "$($script:GraphRoot)/applications/$($a.id)/federatedIdentityCredentials/$($r['KeyId'])" -Method DELETE)
                    Write-Log "Federated credential '$($r['Naam'])' verwijderd" "success"
                }
            }
        }
        if ($certIds.Count) {
            $keep = @(foreach ($k in @($a.keyCredentials)) { if ($k -and $certIds -notcontains [string]$k.keyId) { Get-KeyCredBody $k } })
            [void](Invoke-Graph "$($script:GraphRoot)/applications/$($a.id)" -Method PATCH -Body @{ keyCredentials = $keep })
            Write-Log "$($certIds.Count) certificaat/certificaten verwijderd" "success"
        }
        Update-CurrentApp
    }
}

#endregion

#region --- Tab API-machtigingen ---

function Get-AppSp {
    param([switch]$Refresh)
    if ($script:SpLoaded -and -not $Refresh) { return $script:CurrentSp }
    $r = Invoke-Graph "$($script:GraphRoot)/servicePrincipals?`$filter=appId eq '$($script:Current.appId)'" -Quiet
    $script:CurrentSp = @($r.value)[0]
    $script:SpLoaded = $true
    return $script:CurrentSp
}

function New-AppSp {
    $a = $script:Current
    $sp = Invoke-GraphRetry "$($script:GraphRoot)/servicePrincipals" -Method POST -Body @{ appId = [string]$a.appId; tags = @('WindowsAzureActiveDirectoryIntegratedApp') }
    $script:CurrentSp = $sp
    $script:SpLoaded = $true
    Write-Log "Enterprise app (service principal) aangemaakt voor '$($a.displayName)'" "success"
    return $sp
}

function Get-GrantScopes {
    param([string]$ResSpId, [switch]$Users)
    $out = @()
    foreach ($g in @($script:PermGrants)) {
        if (-not $g -or [string]$g.resourceId -ne $ResSpId) { continue }
        $isAll = [string]$g.consentType -eq 'AllPrincipals'
        if (($Users -and -not $isAll) -or (-not $Users -and $isAll)) {
            $out += @(([string]$g.scope).Split(' ', [StringSplitOptions]::RemoveEmptyEntries))
        }
    }
    return $out
}

function Show-Perms {
    $a = $script:Current
    Enter-Busy "Machtigingen en consent laden..."
    try {
        $sp = Get-AppSp
        $script:PermGrants = @()
        $assign = @()
        if ($sp) {
            $script:PermGrants = @(Get-GraphPaged "$($script:GraphRoot)/oauth2PermissionGrants?`$filter=clientId eq '$($sp.id)'")
            $assign = @(Get-GraphPaged "$($script:GraphRoot)/servicePrincipals/$($sp.id)/appRoleAssignments")
        }
        $rows = New-Object System.Collections.ArrayList
        $seen = @{}
        $missingConsent = 0
        foreach ($rra in @($a.requiredResourceAccess)) {
            if (-not $rra) { continue }
            $res = Get-ResourceSp ([string]$rra.resourceAppId)
            foreach ($ra in @($rra.resourceAccess)) {
                if (-not $ra) { continue }
                $info = Get-PermInfo $res ([string]$ra.id) ([string]$ra.type)
                $row = @{
                    API = Get-ApiName $rra.resourceAppId; Machtiging = $info.Value; Omschrijving = $info.Desc; Type = Get-TypeLabel $ra.type
                    Admin = $(if ($info.Admin) { 'Ja' } else { 'Nee' }); ApiId = [string]$rra.resourceAppId; PermId = [string]$ra.id; PType = [string]$ra.type
                    InApp = '1'; AsgId = ''; ResSpId = $(if ($res) { [string]$res.id } else { '' })
                }
                if (-not $sp) { $row.Consent = 'Geen enterprise app'; $row.Kleur = '#8A8A8A' }
                elseif (-not $res) { $row.Consent = 'API niet in tenant'; $row.Kleur = '#8A8A8A' }
                elseif ($ra.type -eq 'Role') {
                    $x = $assign | Where-Object { [string]$_.resourceId -eq [string]$res.id -and [string]$_.appRoleId -eq [string]$ra.id } | Select-Object -First 1
                    if ($x) { $row.Consent = 'Verleend'; $row.Kleur = '#107C10'; $row.AsgId = [string]$x.id; $seen["R|$($res.id)|$($ra.id)"] = $true }
                    else { $row.Consent = 'Niet verleend'; $row.Kleur = '#B26200'; $missingConsent++ }
                }
                else {
                    if (@(Get-GrantScopes $res.id) -contains $info.Value) { $row.Consent = 'Verleend'; $row.Kleur = '#107C10'; $seen["S|$($res.id)|$($info.Value)"] = $true }
                    elseif (@(Get-GrantScopes $res.id -Users) -contains $info.Value) { $row.Consent = 'Door gebruiker(s)'; $row.Kleur = '#0063B1' }
                    else { $row.Consent = 'Niet verleend'; $row.Kleur = '#B26200'; $missingConsent++ }
                }
                [void]$rows.Add($row)
            }
        }
        # Wel verleend, maar niet (meer) in de app-registratie aangevraagd
        foreach ($x in $assign) {
            if ($seen.ContainsKey("R|$($x.resourceId)|$($x.appRoleId)")) { continue }
            $res = Get-ResourceSpById ([string]$x.resourceId)
            $info = Get-PermInfo $res ([string]$x.appRoleId) 'Role'
            [void]$rows.Add(@{
                API = $(if ($res) { Get-ApiName $res.appId } else { [string]$x.resourceDisplayName }); Machtiging = $info.Value; Omschrijving = $info.Desc
                Type = 'Toepassing'; Admin = 'Ja'; Consent = 'Verleend, niet aangevraagd'; Kleur = '#7A3E9D'
                ApiId = $(if ($res) { [string]$res.appId } else { '' }); PermId = [string]$x.appRoleId; PType = 'Role'; InApp = ''; AsgId = [string]$x.id; ResSpId = [string]$x.resourceId
            })
        }
        foreach ($g in @($script:PermGrants | Where-Object { $_ -and $_.consentType -eq 'AllPrincipals' })) {
            $res = Get-ResourceSpById ([string]$g.resourceId)
            foreach ($v in @(([string]$g.scope).Split(' ', [StringSplitOptions]::RemoveEmptyEntries))) {
                if ($seen.ContainsKey("S|$($g.resourceId)|$v")) { continue }
                [void]$rows.Add(@{
                    API = $(if ($res) { Get-ApiName $res.appId } else { [string]$g.resourceId }); Machtiging = $v; Omschrijving = ''
                    Type = 'Gedelegeerd'; Admin = ''; Consent = 'Verleend, niet aangevraagd'; Kleur = '#7A3E9D'
                    ApiId = $(if ($res) { [string]$res.appId } else { '' }); PermId = ''; PType = 'Scope'; InApp = ''; AsgId = ''; ResSpId = [string]$g.resourceId
                })
            }
        }
        Set-GridRows $script:PermGrid @('API', 'Machtiging', 'Type', 'Omschrijving', 'Admin', 'Consent', 'Kleur', 'ApiId', 'PermId', 'PType', 'InApp', 'AsgId', 'ResSpId') @($rows | Sort-Object { $_.API }, { $_.Type }, { $_.Machtiging })
        $script:LblPInfo.Text = if (-not $sp) { "Er is nog geen enterprise app (service principal) in deze tenant; die wordt aangemaakt bij 'Admin consent verlenen'." }
                                elseif ($missingConsent) { "$missingConsent machtiging(en) zonder admin consent." }
                                else { 'Alle aangevraagde machtigingen hebben consent.' }
        Set-Status "Machtigingen geladen" "success"
    }
    catch { Set-Status "Machtigingen laden mislukt: $_" "error" }
    finally { Exit-Busy }
}

function Invoke-AddPerms {
    $chosen = @(Show-PermPicker)
    if (-not $chosen.Count) { return }
    $list = Get-RraList $script:Current
    $n = 0
    foreach ($grp in ($chosen | Group-Object { "$($_.Api)|$($_.Type)" })) {
        $first = $grp.Group[0]
        $n += Add-ToRra $list $first.Api $first.Type @($grp.Group | ForEach-Object { $_.Id })
    }
    if (-not $n) { Show-Msg "Alle gekozen machtigingen stonden er al." "Machtigingen" | Out-Null; return }
    Invoke-Safe -Busy 'Machtigingen toevoegen...' -Fail 'Toevoegen mislukt' -Action {
        Update-App @{ requiredResourceAccess = @($list) } "$n machtiging(en) toevoegen"
    }
    Ask-Consent
}

function Ask-Consent {
    if ((Show-Msg "Machtigingen zijn toegevoegd. Nu direct admin consent verlenen?" "Admin consent" "YesNo" "Question") -eq 'Yes') { Grant-AdminConsent -NoConfirm }
}

function Invoke-ApplySet {
    $set = Show-SetPicker
    if (-not $set) { return }
    $script:TmpResolved = $null
    Invoke-Safe -Busy 'Set opzoeken in deze tenant...' -Fail 'Set toepassen mislukt' -Action {
        $resolved = Resolve-PermSet $set
        $list = Get-RraList $script:Current
        $n = 0
        foreach ($it in $resolved.Items) { $n += Add-ToRra $list $it.Api $it.Type $it.Ids }
        if ($n) { Update-App @{ requiredResourceAccess = @($list) } "set '$($set.Name)' toepassen" }
        $script:TmpResolved = @{ N = $n; Missing = $resolved.Missing }
    }
    $r = $script:TmpResolved; $script:TmpResolved = $null
    if (-not $r) { return }
    if ($r.Missing.Count) { Show-Msg "Niet gevonden in deze tenant (overgeslagen):`n$($r.Missing -join "`n")" "Machtigingenset" "OK" "Warning" | Out-Null }
    if (-not $r.N) { Show-Msg "Alle machtigingen uit deze set stonden er al." "Machtigingenset" | Out-Null; return }
    Ask-Consent
}

function Save-PermSet {
    $a = $script:Current
    $items = @()
    foreach ($rra in @($a.requiredResourceAccess)) {
        if (-not $rra) { continue }
        $res = Get-ResourceSp ([string]$rra.resourceAppId)
        foreach ($t in 'Role', 'Scope') {
            $vals = @(foreach ($ra in @($rra.resourceAccess | Where-Object { $_ -and $_.type -eq $t })) { $i = Get-PermInfo $res $ra.id $t; if ($i.Known) { $i.Value } })
            if ($vals.Count) { $items += [ordered]@{ Api = [string]$rra.resourceAppId; Type = $t; Values = $vals } }
        }
    }
    if (-not $items.Count) { Show-Msg "Deze app heeft geen (bekende) machtigingen om op te slaan." "Set opslaan" | Out-Null; return }
    $res = Show-InputDialog -Title 'Machtigingen opslaan als set' -Hint 'De set wordt op deze pc bewaard en kan in elke tenant worden toegepast (machtigingen worden op naam opgezocht).' -Fields @(
        @{ Key = 'n'; Label = 'Naam van de set'; Value = [string]$a.displayName }
    )
    if (-not $res -or -not $res.n.Trim()) { return }
    $s = Get-Settings
    $name = $res.n.Trim()
    $s.CustomSets = @(@($s.CustomSets | Where-Object { [string]$_.Name -ne $name }) + @([ordered]@{ Name = $name; Items = $items }))
    Save-Settings
    Write-Log "Machtigingenset '$name' opgeslagen" "success"
}

function Remove-Perms {
    $sel = @(Get-SelectedRows $script:PermGrid)
    if (-not $sel.Count) { Show-Msg "Selecteer eerst een of meer machtigingen." "Verwijderen" | Out-Null; return }
    $inApp = @($sel | Where-Object { $_['InApp'] -eq '1' })
    $granted = @($sel | Where-Object { $_['Consent'] -like 'Verleend*' })
    $msg = "Uit de app-registratie halen:`n$((($inApp | ForEach-Object { "- $($_['API']): $($_['Machtiging']) ($($_['Type']))" }) -join "`n"))"
    $revoke = $false
    if ($granted.Count) {
        $ans = Show-Msg "$msg`n`nVoor $($granted.Count) hiervan is consent verleend. Consent ook intrekken?`n`nJa = verwijderen + consent intrekken`nNee = alleen uit de registratie halen" "Machtigingen verwijderen" "YesNoCancel" "Question"
        if ($ans -eq 'Cancel') { return }
        $revoke = ($ans -eq 'Yes')
    }
    elseif ((Show-Msg $msg "Machtigingen verwijderen" "YesNo" "Question") -ne 'Yes') { return }
    Invoke-Safe -Busy 'Verwijderen...' -Fail 'Verwijderen mislukt' -Action {
        if ($revoke) { Revoke-ConsentRows $granted }
        if ($inApp.Count) {
            $list = Get-RraList $script:Current
            foreach ($r in $inApp) {
                foreach ($e in @($list | Where-Object { $_.resourceAppId -eq $r['ApiId'] })) {
                    $e.resourceAccess = @($e.resourceAccess | Where-Object { -not ($_.id -eq $r['PermId'] -and $_.type -eq $r['PType']) })
                }
            }
            $list = @($list | Where-Object { @($_.resourceAccess).Count })
            Update-App @{ requiredResourceAccess = @($list) } "$($inApp.Count) machtiging(en) verwijderen"
        }
        else { Show-Perms }
    }
}

function Grant-AdminConsent {
    param([switch]$NoConfirm)
    $a = $script:Current
    $rra = @($a.requiredResourceAccess | Where-Object { $_ -and @($_.resourceAccess).Count })
    if (-not $rra.Count) { Show-Msg "Deze app vraagt nog geen machtigingen aan." "Admin consent" | Out-Null; return }
    if (-not $NoConfirm) {
        $txt = "Admin consent verlenen voor '$($a.displayName)' namens de hele organisatie ($($script:OrgName))?`n`n"
        foreach ($r in $rra) {
            $res = Get-ResourceSp ([string]$r.resourceAppId)
            $txt += "$(Get-ApiName $r.resourceAppId):`n"
            foreach ($ra in @($r.resourceAccess)) { $i = Get-PermInfo $res $ra.id $ra.type; $txt += "   $($i.Value) ($(Get-TypeLabel $ra.type))`n" }
        }
        if ((Show-Msg $txt "Admin consent" "YesNo" "Question") -ne 'Yes') { return }
    }
    Enter-Busy "Admin consent verlenen..."
    $ok = 0; $err = 0
    try {
        $sp = Get-AppSp
        if (-not $sp) { $sp = New-AppSp }
        $grants = @(Get-GraphPaged "$($script:GraphRoot)/oauth2PermissionGrants?`$filter=clientId eq '$($sp.id)'")
        $assign = @(Get-GraphPaged "$($script:GraphRoot)/servicePrincipals/$($sp.id)/appRoleAssignments")
        foreach ($r in $rra) {
            $res = Get-ResourceSp ([string]$r.resourceAppId) -Create
            if (-not $res) { Write-Log "API $($r.resourceAppId) niet gevonden - overgeslagen" "error"; $err++; continue }
            $scopes = @()
            foreach ($ra in @($r.resourceAccess)) {
                $info = Get-PermInfo $res ([string]$ra.id) ([string]$ra.type)
                if ($ra.type -eq 'Role') {
                    if (@($assign | Where-Object { [string]$_.resourceId -eq [string]$res.id -and [string]$_.appRoleId -eq [string]$ra.id }).Count) { continue }
                    try {
                        [void](Invoke-GraphRetry "$($script:GraphRoot)/servicePrincipals/$($sp.id)/appRoleAssignments" -Method POST -Body @{
                            principalId = [string]$sp.id; resourceId = [string]$res.id; appRoleId = [string]$ra.id })
                        Write-Log "Consent: $($info.Value) (toepassing) op $($res.displayName)" "success"
                        $ok++
                    }
                    catch { $err++ }
                }
                elseif ($info.Known) { $scopes += $info.Value }
                else { Write-Log "Onbekende gedelegeerde machtiging $($ra.id) overgeslagen" "warning" }
            }
            if ($scopes.Count) {
                try {
                    $g = $grants | Where-Object { [string]$_.resourceId -eq [string]$res.id -and $_.consentType -eq 'AllPrincipals' } | Select-Object -First 1
                    if ($g) {
                        $cur = @(([string]$g.scope).Split(' ', [StringSplitOptions]::RemoveEmptyEntries))
                        $new = @(@($cur) + @($scopes) | Select-Object -Unique)
                        if ($new.Count -gt $cur.Count) {
                            [void](Invoke-Graph "$($script:GraphRoot)/oauth2PermissionGrants/$($g.id)" -Method PATCH -Body @{ scope = ($new -join ' ') })
                            Write-Log "Consent bijgewerkt (gedelegeerd) op $($res.displayName): $($new -join ' ')" "success"
                            $ok++
                        }
                    }
                    else {
                        [void](Invoke-GraphRetry "$($script:GraphRoot)/oauth2PermissionGrants" -Method POST -Body @{
                            clientId = [string]$sp.id; consentType = 'AllPrincipals'; resourceId = [string]$res.id; scope = ($scopes -join ' ') })
                        Write-Log "Consent (gedelegeerd) op $($res.displayName): $($scopes -join ' ')" "success"
                        $ok++
                    }
                }
                catch { $err++ }
            }
        }
        if ($err) { Set-Status "Admin consent: $ok gelukt, $err mislukt (zie log - rol Privileged Role Administrator/Global Administrator nodig?)" "error" }
        else { Set-Status "Admin consent verleend" "success" }
    }
    catch { Set-Status "Admin consent mislukt: $_" "error"; Show-Msg "Admin consent mislukt:`n$_" "Fout" "OK" "Error" | Out-Null }
    finally { Exit-Busy }
    $script:TabLoaded.Remove('perms'); $script:TabLoaded.Remove('ent')
    Invoke-DetailTab
}

function Revoke-ConsentRows {
    param($Rows)
    $sp = Get-AppSp
    if (-not $sp) { return }
    foreach ($r in $Rows) {
        if ($r['PType'] -eq 'Role') {
            if (-not $r['AsgId']) { continue }
            [void](Invoke-Graph "$($script:GraphRoot)/servicePrincipals/$($sp.id)/appRoleAssignments/$($r['AsgId'])" -Method DELETE)
            Write-Log "Consent ingetrokken: $($r['Machtiging']) (toepassing)" "success"
        }
        else {
            $g = $script:PermGrants | Where-Object { $_ -and [string]$_.resourceId -eq $r['ResSpId'] -and $_.consentType -eq 'AllPrincipals' } | Select-Object -First 1
            if (-not $g) { continue }
            $new = @(([string]$g.scope).Split(' ', [StringSplitOptions]::RemoveEmptyEntries) | Where-Object { $_ -ne $r['Machtiging'] })
            if ($new.Count) {
                [void](Invoke-Graph "$($script:GraphRoot)/oauth2PermissionGrants/$($g.id)" -Method PATCH -Body @{ scope = ($new -join ' ') })
                $g.scope = $new -join ' '
            }
            else {
                [void](Invoke-Graph "$($script:GraphRoot)/oauth2PermissionGrants/$($g.id)" -Method DELETE)
                $g.scope = ''
            }
            Write-Log "Consent ingetrokken: $($r['Machtiging']) (gedelegeerd)" "success"
        }
    }
}

function Invoke-RevokeConsent {
    $sel = @(Get-SelectedRows $script:PermGrid | Where-Object { $_['Consent'] -like 'Verleend*' })
    if (-not $sel.Count) { Show-Msg "Selecteer machtigingen met consent 'Verleend'." "Consent intrekken" | Out-Null; return }
    $list = ($sel | ForEach-Object { "- $($_['API']): $($_['Machtiging']) ($($_['Type']))" }) -join "`n"
    if ((Show-Msg "Consent intrekken voor:`n`n$list" "Consent intrekken" "YesNo" "Warning") -ne 'Yes') { return }
    Invoke-Safe -Busy 'Consent intrekken...' -Fail 'Intrekken mislukt' -Action { Revoke-ConsentRows $sel; Show-Perms }
}

function Copy-ConsentUrl {
    $a = $script:Current
    $url = "https://login.microsoftonline.com/$($script:TenantId)/adminconsent?client_id=$($a.appId)"
    Set-Clip $url 'Admin-consent-URL'
    Write-Log "Admin-consent-URL: $url" "info"
}

#endregion

#region --- Tab API & rollen ---

function Show-Expose {
    $a = $script:Current
    $script:TxtXUri.Text = (@($a.identifierUris | Where-Object { $_ }) -join "`r`n")
    $rows = foreach ($s in @($a.api.oauth2PermissionScopes | Where-Object { $_ })) {
        @{ Waarde = [string]$s.value; Naam = [string]$s.adminConsentDisplayName
           Consent = $(if ($s.type -eq 'Admin') { 'Alleen beheerders' } else { 'Beheerders en gebruikers' })
           Actief = $(if ($s.isEnabled) { 'Ja' } else { 'Nee' }); Id = [string]$s.id }
    }
    Set-GridRows $script:ScopeGrid @('Waarde', 'Naam', 'Consent', 'Actief', 'Id') @($rows)
    $rows = foreach ($r in @($a.appRoles | Where-Object { $_ })) {
        $m = @($r.allowedMemberTypes)
        @{ Waarde = [string]$r.value; Naam = [string]$r.displayName
           Voor = $(if ($m -contains 'User' -and $m -contains 'Application') { 'Gebruikers/groepen + apps' } elseif ($m -contains 'Application') { 'Apps' } else { 'Gebruikers/groepen' })
           Actief = $(if ($r.isEnabled) { 'Ja' } else { 'Nee' }); Id = [string]$r.id }
    }
    Set-GridRows $script:RoleGrid @('Waarde', 'Naam', 'Voor', 'Actief', 'Id') @($rows)
}

function Save-IdentifierUris {
    $uris = @(Get-Lines $script:TxtXUri.Text)
    Invoke-Safe -Busy 'Opslaan...' -Fail 'Opslaan mislukt' -Action { Update-App @{ identifierUris = $uris } 'Application ID URI' }
}

function Get-ApiCopy {
    $api = ConvertTo-Plain $script:Current.api
    if (-not $api) { $api = [ordered]@{} }
    if (-not $api.Contains('oauth2PermissionScopes')) { $api.oauth2PermissionScopes = @() }
    $api.oauth2PermissionScopes = @($api.oauth2PermissionScopes | Where-Object { $_ })
    return $api
}

function New-Scope {
    $a = $script:Current
    $res = Show-InputDialog -Title 'Scope toevoegen' -Fields @(
        @{ Key = 'v'; Label = 'Scopenaam (waarde in het token)'; Value = 'access_as_user' }
        @{ Key = 't'; Label = 'Wie mag toestemming geven'; Options = @('Beheerders en gebruikers', 'Alleen beheerders') }
        @{ Key = 'an'; Label = 'Weergavenaam (beheerder)'; Value = "Toegang tot $($a.displayName)" }
        @{ Key = 'ad'; Label = 'Omschrijving (beheerder)'; Value = "Hiermee kan de app namens de ingelogde gebruiker $($a.displayName) gebruiken." }
        @{ Key = 'un'; Label = 'Weergavenaam (gebruiker, optioneel)'; Value = "Toegang tot $($a.displayName)" }
        @{ Key = 'ud'; Label = 'Omschrijving (gebruiker, optioneel)'; Value = "Hiermee kan de app namens jou $($a.displayName) gebruiken." }
    )
    if (-not $res -or -not $res.v.Trim()) { return }
    $api = Get-ApiCopy
    $api.oauth2PermissionScopes = @($api.oauth2PermissionScopes) + @([ordered]@{
        id = [guid]::NewGuid().ToString(); value = $res.v.Trim(); type = $(if ($res.t -like 'Alleen*') { 'Admin' } else { 'User' })
        adminConsentDisplayName = $res.an; adminConsentDescription = $res.ad
        userConsentDisplayName = $(if ($res.un) { $res.un } else { $null }); userConsentDescription = $(if ($res.ud) { $res.ud } else { $null })
        isEnabled = $true
    })
    $body = @{ api = $api }
    if (-not @($a.identifierUris | Where-Object { $_ }).Count) {
        $body.identifierUris = @("api://$($a.appId)")
        Write-Log "Application ID URI wordt ingesteld op api://$($a.appId) (vereist voor scopes)" "info"
    }
    Invoke-Safe -Busy 'Scope toevoegen...' -Fail 'Scope toevoegen mislukt' -Action { Update-App $body "scope '$($res.v.Trim())' toevoegen" }
}

function Set-ScopeState {
    param([switch]$Delete)
    $ids = @(Get-SelectedRows $script:ScopeGrid | ForEach-Object { $_['Id'] })
    if (-not $ids.Count) { return }
    if ($Delete -and (Show-Msg "$($ids.Count) scope(s) verwijderen? Apps die deze scope gebruiken, verliezen toegang." "Verwijderen" "YesNo" "Warning") -ne 'Yes') { return }
    Invoke-Safe -Busy 'Opslaan...' -Fail 'Opslaan mislukt' -Action {
        $api = Get-ApiCopy
        if ($Delete) {
            # Een scope moet eerst uitgeschakeld zijn voordat hij weg mag
            if (@($api.oauth2PermissionScopes | Where-Object { $ids -contains [string]$_.id -and $_.isEnabled }).Count) {
                foreach ($s in $api.oauth2PermissionScopes) { if ($ids -contains [string]$s.id) { $s.isEnabled = $false } }
                [void](Invoke-Graph "$($script:GraphRoot)/applications/$($script:Current.id)" -Method PATCH -Body @{ api = $api })
            }
            $api.oauth2PermissionScopes = @($api.oauth2PermissionScopes | Where-Object { $ids -notcontains [string]$_.id })
            Update-App @{ api = $api } "$($ids.Count) scope(s) verwijderen"
        }
        else {
            foreach ($s in $api.oauth2PermissionScopes) { if ($ids -contains [string]$s.id) { $s.isEnabled = -not [bool]$s.isEnabled } }
            Update-App @{ api = $api } 'scope aan/uit'
        }
    }
}

function New-AppRole {
    $res = Show-InputDialog -Title 'App-rol toevoegen' -Fields @(
        @{ Key = 'n'; Label = 'Weergavenaam'; Value = 'Lezers' }
        @{ Key = 'v'; Label = 'Waarde (in de roles-claim van het token)'; Value = 'Data.Read' }
        @{ Key = 'd'; Label = 'Omschrijving'; Value = 'Mag gegevens lezen' }
        @{ Key = 'm'; Label = 'Toewijsbaar aan'; Options = @('Gebruikers/groepen', 'Apps (toepassingsmachtiging)', 'Beide') }
    )
    if (-not $res -or -not $res.v.Trim()) { return }
    $types = switch -Wildcard ($res.m) { 'Apps*' { @('Application') } 'Beide' { @('User', 'Application') } default { @('User') } }
    $roles = @(ConvertTo-Plain $script:Current.appRoles | Where-Object { $_ })
    $roles += [ordered]@{ id = [guid]::NewGuid().ToString(); displayName = $res.n; value = $res.v.Trim(); description = $res.d; allowedMemberTypes = $types; isEnabled = $true }
    Invoke-Safe -Busy 'App-rol toevoegen...' -Fail 'App-rol toevoegen mislukt' -Action { Update-App @{ appRoles = $roles } "app-rol '$($res.v.Trim())' toevoegen" }
}

function Set-RoleState {
    param([switch]$Delete)
    $ids = @(Get-SelectedRows $script:RoleGrid | ForEach-Object { $_['Id'] })
    if (-not $ids.Count) { return }
    if ($Delete -and (Show-Msg "$($ids.Count) app-rol(len) verwijderen? Toewijzingen van deze rol vervallen." "Verwijderen" "YesNo" "Warning") -ne 'Yes') { return }
    Invoke-Safe -Busy 'Opslaan...' -Fail 'Opslaan mislukt' -Action {
        $roles = @(ConvertTo-Plain $script:Current.appRoles | Where-Object { $_ })
        if ($Delete) {
            if (@($roles | Where-Object { $ids -contains [string]$_.id -and $_.isEnabled }).Count) {
                foreach ($r in $roles) { if ($ids -contains [string]$r.id) { $r.isEnabled = $false } }
                [void](Invoke-Graph "$($script:GraphRoot)/applications/$($script:Current.id)" -Method PATCH -Body @{ appRoles = $roles })
            }
            $roles = @($roles | Where-Object { $ids -notcontains [string]$_.id })
            Update-App @{ appRoles = $roles } "$($ids.Count) app-rol(len) verwijderen"
        }
        else {
            foreach ($r in $roles) { if ($ids -contains [string]$r.id) { $r.isEnabled = -not [bool]$r.isEnabled } }
            Update-App @{ appRoles = $roles } 'app-rol aan/uit'
        }
    }
}

#endregion

#region --- Tab Eigenaren ---

function Show-Owners {
    $a = $script:Current
    try {
        $own = @(Get-GraphPaged "$($script:GraphRoot)/applications/$($a.id)/owners?`$select=id,displayName,userPrincipalName,appId")
        $rows = foreach ($o in $own) {
            $t = ([string]$o['@odata.type']) -replace '#microsoft\.graph\.', ''
            @{ Naam = [string]$o.displayName; Account = $(if ($o.userPrincipalName) { [string]$o.userPrincipalName } else { [string]$o.appId })
               Type = $(switch ($t) { 'user' { 'Gebruiker' } 'servicePrincipal' { 'Service principal' } default { $t } }); Id = [string]$o.id }
        }
        Set-GridRows $script:OwnerGrid @('Naam', 'Account', 'Type', 'Id') @($rows)
        $script:LblOInfo.Text = if (-not $own.Count) { 'Deze app heeft geen eigenaren. Tip: voeg minstens een beheerder toe, zodat duidelijk is wie verantwoordelijk is.' } else { "$($own.Count) eigenaar/eigenaren" }
    }
    catch { Write-Log "Eigenaren ophalen mislukt: $_" "error" }
}

function Add-Owners {
    param([switch]$Me)
    $a = $script:Current
    $ids = @()
    if ($Me) {
        if (-not $script:MeId) { Show-Msg "Je eigen account is niet gevonden in deze tenant (bij GDAP normaal). Kies een gebruiker uit de tenant." "Eigenaar" | Out-Null; return }
        $ids = @($script:MeId)
    }
    else { $ids = @(Show-ObjectPicker -Kinds user -Title 'Eigenaar toevoegen' | ForEach-Object { $_.id }) }
    if (-not $ids.Count) { return }
    Invoke-Safe -Busy 'Eigenaar toevoegen...' -Fail 'Eigenaar toevoegen mislukt' -Action {
        foreach ($id in $ids) {
            try {
                [void](Invoke-Graph "$($script:GraphRoot)/applications/$($a.id)/owners/`$ref" -Method POST -Body @{ '@odata.id' = "https://graph.microsoft.com/v1.0/directoryObjects/$id" })
                Write-Log "Eigenaar toegevoegd ($id)" "success"
            }
            catch { if ("$_" -notmatch 'already exist') { throw } }
        }
        Show-Owners
    }
}

function Remove-Owners {
    $a = $script:Current
    $sel = @(Get-SelectedRows $script:OwnerGrid)
    if (-not $sel.Count) { return }
    if ((Show-Msg "Eigenaar(s) verwijderen:`n$((($sel | ForEach-Object { "- $($_['Naam'])" }) -join "`n"))" "Eigenaren" "YesNo" "Question") -ne 'Yes') { return }
    Invoke-Safe -Busy 'Verwijderen...' -Fail 'Verwijderen mislukt' -Action {
        foreach ($r in $sel) { [void](Invoke-Graph "$($script:GraphRoot)/applications/$($a.id)/owners/$($r['Id'])/`$ref" -Method DELETE) }
        Write-Log "$($sel.Count) eigenaar(s) verwijderd" "success"
        Show-Owners
    }
}

#endregion

#region --- Tab Enterprise app ---

function Show-Enterprise {
    try {
        $sp = Get-AppSp -Refresh
        if (-not $sp) {
            $script:LblEStatus.Text = 'Er is nog geen enterprise app (service principal) voor deze registratie in deze tenant. Zonder enterprise app kan niemand aanmelden en kan geen consent worden verleend.'
            $script:BtnECreate.Visibility = 'Visible'
            $script:PnlE.IsEnabled = $false
            $script:EAsgGrid.ItemsSource = $null
            return
        }
        $script:LblEStatus.Text = "Enterprise app aanwezig (object-ID $($sp.id), type $($sp.servicePrincipalType))."
        $script:BtnECreate.Visibility = 'Collapsed'
        $script:PnlE.IsEnabled = $true
        $script:ChkEEnabled.IsChecked = [bool]$sp.accountEnabled
        $script:ChkEReq.IsChecked = [bool]$sp.appRoleAssignmentRequired
        $script:ChkEVisible.IsChecked = -not (@($sp.tags) -contains 'HideApp')
        $asg = @(Get-GraphPaged "$($script:GraphRoot)/servicePrincipals/$($sp.id)/appRoleAssignedTo")
        $roles = @{}
        foreach ($r in @($script:Current.appRoles)) { if ($r) { $roles[[string]$r.id] = [string]$r.displayName } }
        $rows = foreach ($x in $asg) {
            @{ Naam = [string]$x.principalDisplayName; Type = $(switch ([string]$x.principalType) { 'User' { 'Gebruiker' } 'Group' { 'Groep' } 'ServicePrincipal' { 'App' } default { [string]$x.principalType } })
               Rol = $(if ([string]$x.appRoleId -eq [guid]::Empty.ToString()) { 'Standaardtoegang' } elseif ($roles.ContainsKey([string]$x.appRoleId)) { $roles[[string]$x.appRoleId] } else { [string]$x.appRoleId })
               Sinds = Format-Dt $x.createdDateTime; Id = [string]$x.id }
        }
        Set-GridRows $script:EAsgGrid @('Naam', 'Type', 'Rol', 'Sinds', 'Id') @($rows)
    }
    catch { Write-Log "Enterprise app ophalen mislukt: $_" "error" }
}

function Save-Enterprise {
    $sp = Get-AppSp
    if (-not $sp) { return }
    $tags = @($sp.tags | Where-Object { $_ -and $_ -ne 'HideApp' })
    if (-not $script:ChkEVisible.IsChecked) { $tags += 'HideApp' }
    if ($tags -notcontains 'WindowsAzureActiveDirectoryIntegratedApp') { $tags += 'WindowsAzureActiveDirectoryIntegratedApp' }
    $body = @{ accountEnabled = [bool]$script:ChkEEnabled.IsChecked; appRoleAssignmentRequired = [bool]$script:ChkEReq.IsChecked; tags = $tags }
    Invoke-Safe -Busy 'Opslaan...' -Fail 'Opslaan mislukt' -Action {
        [void](Invoke-Graph "$($script:GraphRoot)/servicePrincipals/$($sp.id)" -Method PATCH -Body $body)
        Write-Log "Enterprise app bijgewerkt" "success"
        Show-Enterprise
    }
}

function Add-EntAssignment {
    $sp = Get-AppSp
    if (-not $sp) { return }
    $objs = @(Show-ObjectPicker -Kinds user, group -Title 'Gebruikers of groepen toewijzen')
    if (-not $objs.Count) { return }
    $roleId = [guid]::Empty.ToString()
    $userRoles = @($script:Current.appRoles | Where-Object { $_ -and $_.isEnabled -and @($_.allowedMemberTypes) -contains 'User' })
    if ($userRoles.Count) {
        $res = Show-InputDialog -Title 'Rol kiezen' -Fields @(@{ Key = 'r'; Label = 'Met welke app-rol toewijzen?'; Options = @($userRoles | ForEach-Object { "$($_.displayName) ($($_.value))" }) })
        if (-not $res) { return }
        $roleId = [string](@($userRoles | Where-Object { "$($_.displayName) ($($_.value))" -eq $res.r })[0].id)
    }
    Invoke-Safe -Busy 'Toewijzen...' -Fail 'Toewijzen mislukt' -Action {
        foreach ($o in $objs) {
            try {
                [void](Invoke-Graph "$($script:GraphRoot)/servicePrincipals/$($sp.id)/appRoleAssignedTo" -Method POST -Body @{ principalId = $o.id; resourceId = [string]$sp.id; appRoleId = $roleId })
                Write-Log "Toegewezen: $($o.name)" "success"
            }
            catch { if ("$_" -notmatch 'already exists') { throw } else { Write-Log "$($o.name) was al toegewezen" "warning" } }
        }
        Show-Enterprise
    }
}

function Remove-EntAssignment {
    $sp = Get-AppSp
    $sel = @(Get-SelectedRows $script:EAsgGrid)
    if (-not $sp -or -not $sel.Count) { return }
    if ((Show-Msg "Toewijzing verwijderen voor:`n$((($sel | ForEach-Object { "- $($_['Naam'])" }) -join "`n"))" "Toewijzingen" "YesNo" "Question") -ne 'Yes') { return }
    Invoke-Safe -Busy 'Verwijderen...' -Fail 'Verwijderen mislukt' -Action {
        foreach ($r in $sel) { [void](Invoke-Graph "$($script:GraphRoot)/servicePrincipals/$($sp.id)/appRoleAssignedTo/$($r['Id'])" -Method DELETE) }
        Write-Log "$($sel.Count) toewijzing(en) verwijderd" "success"
        Show-Enterprise
    }
}

#endregion

#region --- Tab JSON ---

$script:JsonReadOnly = @('id', 'appId', 'createdDateTime', 'deletedDateTime', 'publisherDomain', 'passwordCredentials', 'keyCredentials',
    'applicationTemplateId', 'disabledByMicrosoftStatus', 'verifiedPublisher', 'certification', 'uniqueName', 'tokenEncryptionKeyId')

function Show-Json {
    $o = ConvertTo-Plain $script:Current
    foreach ($k in @($o.Keys)) { if ($k -like '@odata*') { $o.Remove($k) } }
    $script:TxtJson.Text = ConvertTo-JsonText $o
}

function Save-Json {
    try { $new = ConvertTo-Plain ($script:TxtJson.Text | ConvertFrom-Json) }
    catch { Show-Msg "Ongeldige JSON:`n$_" "JSON" "OK" "Error" | Out-Null; return }
    $old = ConvertTo-Plain $script:Current
    $body = @{}
    foreach ($k in @($new.Keys)) {
        if ($script:JsonReadOnly -contains $k -or $k -like '*@odata*') { continue }
        $a = ConvertTo-Json @($old[$k]) -Depth 30 -Compress
        $b = ConvertTo-Json @($new[$k]) -Depth 30 -Compress
        if ($a -ne $b) { $body[$k] = $new[$k] }
    }
    if ($body.Contains('info') -and $body.info) { $body.info.Remove('logoUrl') }
    if (-not $body.Count) { Show-Msg "Geen wijzigingen gevonden (alleen-lezen velden zoals secrets en certificaten worden genegeerd)." "JSON" | Out-Null; return }
    if ((Show-Msg "Deze velden worden bijgewerkt:`n$(($body.Keys | Sort-Object) -join ', ')`n`nOpslaan?" "JSON opslaan" "YesNo" "Question") -ne 'Yes') { return }
    Invoke-Safe -Busy 'Opslaan...' -Fail 'Opslaan mislukt' -Action { Update-App $body 'JSON-wijziging' }
}

#endregion

#region --- Nieuw, verwijderen, export, import ---

function Get-TemplateBody {
    param([string]$Key, $App)
    switch ($Key) {
        'desktop' {
            $App.publicClient = @{ redirectUris = @('http://localhost', 'https://login.microsoftonline.com/common/oauth2/nativeclient') }
            $App.isFallbackPublicClient = $true
        }
        'web' {
            $App.web = @{ redirectUris = @('https://localhost/signin-oidc'); implicitGrantSettings = @{ enableIdTokenIssuance = $true; enableAccessTokenIssuance = $false } }
        }
        'spa' { $App.spa = @{ redirectUris = @('http://localhost:3000') } }
    }
}

function Complete-NewApp {
    # Na het aanmaken: enterprise app, eigenaar, consent en secret
    param($App, [bool]$Sp, [bool]$Owner, [bool]$Consent, [bool]$Secret)
    $script:Apps = @($script:Apps) + @($App)
    $script:Current = $App
    $script:CurrentSp = $null
    $script:SpLoaded = $false
    if ($Sp -or $Consent) { [void](New-AppSp) }
    if ($Owner) {
        if ($script:MeId) {
            try {
                [void](Invoke-GraphRetry "$($script:GraphRoot)/applications/$($App.id)/owners/`$ref" -Method POST -Body @{ '@odata.id' = "https://graph.microsoft.com/v1.0/directoryObjects/$($script:MeId)" })
                Write-Log "Jezelf toegevoegd als eigenaar" "success"
            }
            catch { if ("$_" -notmatch 'already exist') { Write-Log "Eigenaar toevoegen mislukt: $_" "warning" } }
        }
        else { Write-Log "Eigen account niet in deze tenant (GDAP) - geen eigenaar toegevoegd" "warning" }
    }
    $newSecret = $null
    if ($Secret) { $newSecret = New-AppSecret $App "Secret $(Get-Date -Format 'yyyy-MM-dd')" 12 }
    $fresh = Invoke-GraphRetry "$($script:GraphRoot)/applications/$($App.id)"
    $script:Apps = @($script:Apps | ForEach-Object { if ([string]$_.id -eq [string]$App.id) { $fresh } else { $_ } })
    $script:Current = $fresh
    Exit-Busy
    Update-AppGrid -Select ([string]$App.id)
    Update-ExpiryGrid
    Show-AppDetail
    if ($Consent -and @($fresh.requiredResourceAccess).Count) { Grant-AdminConsent -NoConfirm }
    if ($newSecret) { Show-NewSecret $fresh $newSecret }
}

function Invoke-NewApp {
    $sets = @(Get-AllSets)
    $res = Show-InputDialog -Title 'Nieuwe app-registratie' -Width 600 -Fields @(
        @{ Key = 'n'; Label = 'Naam'; Value = '' }
        @{ Key = 'a'; Label = 'Wie mag aanmelden (doelgroep)'; Options = @($script:Audiences.Values); Value = $script:Audiences['AzureADMyOrg'] }
        @{ Key = 't'; Label = 'Sjabloon'; Options = @($script:Templates.Values) }
        @{ Key = 's'; Label = 'Machtigingenset (optioneel)'; Options = @('(geen)') + @($sets | ForEach-Object { $_.Name }) }
        @{ Key = 'sp'; Check = 'Enterprise app (service principal) aanmaken'; Value = $true }
        @{ Key = 'o'; Check = 'Mijzelf als eigenaar toevoegen'; Value = $true }
        @{ Key = 'c'; Check = 'Admin consent direct verlenen voor de machtigingen'; Value = $false }
        @{ Key = 'sec'; Check = 'Client secret aanmaken (12 maanden)'; Value = $false }
    )
    if (-not $res) { return }
    $name = $res.n.Trim()
    if (-not $name) { Show-Msg "Naam is verplicht." "Nieuwe app" | Out-Null; return }
    if (@($script:Apps | Where-Object { $_.displayName -eq $name }).Count -and (Show-Msg "Er bestaat al een app met de naam '$name'. Toch aanmaken?" "Nieuwe app" "YesNo" "Question") -ne 'Yes') { return }
    $aud = @($script:Audiences.Keys | Where-Object { $script:Audiences[$_] -eq $res.a })[0]
    $tpl = @($script:Templates.Keys | Where-Object { $script:Templates[$_] -eq $res.t })[0]
    Enter-Busy "App aanmaken..."
    try {
        $body = [ordered]@{ displayName = $name; signInAudience = $aud }
        if ($aud -like '*Personal*') { $body.api = @{ requestedAccessTokenVersion = 2 } }
        Get-TemplateBody $tpl $body
        if ($res.s -ne '(geen)') {
            $set = $sets | Where-Object { $_.Name -eq $res.s } | Select-Object -First 1
            $resolved = Resolve-PermSet $set
            $list = New-Object System.Collections.ArrayList
            foreach ($it in $resolved.Items) { [void](Add-ToRra $list $it.Api $it.Type $it.Ids) }
            $body.requiredResourceAccess = @($list)
            if ($resolved.Missing.Count) { Write-Log "Niet gevonden in deze tenant: $($resolved.Missing -join ', ')" "warning" }
        }
        $new = Invoke-Graph "$($script:GraphRoot)/applications" -Method POST -Body $body
        Write-Log "App-registratie '$name' aangemaakt (App-ID $($new.appId))" "success"
        Complete-NewApp $new -Sp $res.sp -Owner $res.o -Consent $res.c -Secret $res.sec
        Set-Status "App '$name' aangemaakt" "success"
    }
    catch { Set-Status "Aanmaken mislukt: $_" "error"; Show-Msg "Aanmaken mislukt:`n$_" "Fout" "OK" "Error" | Out-Null }
    finally { Exit-Busy }
}

function Remove-Apps {
    $sel = @(Get-SelectedApps)
    if (-not $sel.Count) { Show-Msg "Selecteer eerst een of meer apps." "Verwijderen" | Out-Null; return }
    $list = ($sel | ForEach-Object { "- $($_.displayName)  ($($_.appId))" }) -join "`n"
    if ((Show-Msg "Deze app-registratie(s) verwijderen?`n`n$list`n`nDe enterprise app wordt ook verwijderd. Herstellen kan 30 dagen via tab 'Verwijderde apps'." "Verwijderen" "YesNo" "Warning") -ne 'Yes') { return }
    Start-LongOp "Verwijderen..."
    try {
        foreach ($a in $sel) {
            if ($script:StopRequested) { break }
            Save-Backup $a 'verwijderen'
            try {
                [void](Invoke-Graph "$($script:GraphRoot)/applications/$($a.id)" -Method DELETE)
                Write-Log "Verwijderd: $($a.displayName)" "success"
                $script:Apps = @($script:Apps | Where-Object { $_.id -ne $a.id })
            }
            catch { }
        }
    }
    finally { Stop-LongOp }
    $script:DeletedStale = $true
    $script:PermOvStale = $true
    Update-AppGrid
    Update-ExpiryGrid
    Show-AppDetail
}

function Export-Apps {
    $sel = @(Get-SelectedApps)
    if (-not $sel.Count) { Show-Msg "Selecteer eerst een of meer apps." "Exporteren" | Out-Null; return }
    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Filter = 'JSON (*.json)|*.json'
    $dlg.FileName = if ($sel.Count -eq 1) { "AppReg - $(Get-SafeName $sel[0].displayName).json" } else { "AppRegs - $(Get-SafeName $script:OrgName) - $(Get-Date -Format 'yyyy-MM-dd').json" }
    if (-not $dlg.ShowDialog()) { return }
    # API-namen meesturen voor de leesbaarheid
    $apis = @{}
    foreach ($a in $sel) { foreach ($r in @($a.requiredResourceAccess)) { if ($r) { $apis[[string]$r.resourceAppId] = Get-ApiName $r.resourceAppId } } }
    $data = [ordered]@{ tool = 'AppRegistratieTool'; exportedAt = (Get-Date).ToString('s'); tenantId = $script:TenantId; tenantName = $script:OrgName; apiNames = $apis; apps = @($sel) }
    ConvertTo-JsonText $data | Set-Content -Path $dlg.FileName -Encoding UTF8
    Write-Log "$($sel.Count) app(s) geexporteerd naar $($dlg.FileName) (zonder secrets/certificaten)" "success"
    Set-Status "Export opgeslagen" "success"
}

function New-AppFromObject {
    # Maakt een nieuwe app op basis van een geexporteerde app (zonder geheimen)
    param($Src, [string]$Name)
    $b = [ordered]@{ displayName = $Name }
    foreach ($k in 'description', 'notes', 'signInAudience', 'groupMembershipClaims', 'isFallbackPublicClient', 'requiredResourceAccess', 'appRoles', 'optionalClaims', 'tags', 'serviceManagementReference') {
        if ($Src.Contains($k) -and $null -ne $Src[$k]) { $b[$k] = $Src[$k] }
    }
    if ($Src.web) {
        $web = [ordered]@{ redirectUris = @($Src.web.redirectUris | Where-Object { $_ }) }
        if ($Src.web.logoutUrl) { $web.logoutUrl = $Src.web.logoutUrl }
        if ($Src.web.homePageUrl) { $web.homePageUrl = $Src.web.homePageUrl }
        if ($Src.web.implicitGrantSettings) { $web.implicitGrantSettings = $Src.web.implicitGrantSettings }
        $b.web = $web
    }
    if ($Src.spa) { $b.spa = @{ redirectUris = @($Src.spa.redirectUris | Where-Object { $_ }) } }
    if ($Src.publicClient) { $b.publicClient = @{ redirectUris = @($Src.publicClient.redirectUris | Where-Object { $_ }) } }
    if ($Src.info) {
        $info = [ordered]@{}
        foreach ($k in 'marketingUrl', 'privacyStatementUrl', 'supportUrl', 'termsOfServiceUrl') { if ($Src.info[$k]) { $info[$k] = $Src.info[$k] } }
        if ($info.Count) { $b.info = $info }
    }
    if ([string]$b.signInAudience -like '*Personal*') { $b.api = @{ requestedAccessTokenVersion = 2 } }
    $new = Invoke-Graph "$($script:GraphRoot)/applications" -Method POST -Body $b
    Write-Log "App '$Name' aangemaakt (App-ID $($new.appId))" "success"
    # Application ID URI en eigen scopes in een tweede stap (URI moet bestaan voor scopes)
    $uris = @(foreach ($u in @($Src.identifierUris | Where-Object { $_ })) { if ($u -eq "api://$($Src.appId)") { "api://$($new.appId)" } else { $u } })
    $scopes = @($Src.api.oauth2PermissionScopes | Where-Object { $_ })
    if ($uris.Count -or $scopes.Count -or $Src.api.requestedAccessTokenVersion) {
        $api = [ordered]@{ oauth2PermissionScopes = $scopes }
        if ($Src.api.requestedAccessTokenVersion) { $api.requestedAccessTokenVersion = $Src.api.requestedAccessTokenVersion }
        if ($scopes.Count -and -not $uris.Count) { $uris = @("api://$($new.appId)") }
        try { [void](Invoke-GraphRetry "$($script:GraphRoot)/applications/$($new.id)" -Method PATCH -Body @{ identifierUris = $uris; api = $api }) }
        catch {
            Write-Log "Application ID URI '$($uris -join ', ')' niet overgenomen (domein niet geverifieerd in deze tenant?) - api://$($new.appId) gebruikt" "warning"
            [void](Invoke-GraphRetry "$($script:GraphRoot)/applications/$($new.id)" -Method PATCH -Body @{ identifierUris = @("api://$($new.appId)"); api = $api })
        }
    }
    return $new
}

function Import-Apps {
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Filter = 'JSON (*.json)|*.json'
    $dlg.Title = 'Export van deze tool (of JSON van een app-registratie) kiezen'
    if (-not $dlg.ShowDialog()) { return }
    try { $obj = ConvertTo-Plain (Get-Content $dlg.FileName -Raw -Encoding UTF8 | ConvertFrom-Json) }
    catch { Show-Msg "Bestand kon niet gelezen worden:`n$_" "Importeren" "OK" "Error" | Out-Null; return }
    $src = if ($obj -is [System.Collections.IDictionary] -and $obj.Contains('apps')) { @($obj.apps) }
           elseif ($obj -is [System.Collections.IDictionary] -and $obj.Contains('object')) { @($obj.object) }   # back-up uit deze tool
           elseif ($obj -is [System.Collections.IDictionary] -and $obj.Contains('value')) { @($obj.value) }
           else { @($obj) }
    $src = @($src | Where-Object { $_ -is [System.Collections.IDictionary] -and $_.displayName })
    if (-not $src.Count) { Show-Msg "Geen app-registraties gevonden in dit bestand." "Importeren" | Out-Null; return }
    $fields = @()
    if ($src.Count -eq 1) { $fields += @{ Key = 'n'; Label = 'Naam van de nieuwe app'; Value = [string]$src[0].displayName } }
    $fields += @{ Key = 'sp'; Check = 'Enterprise app (service principal) aanmaken'; Value = $true }
    $fields += @{ Key = 'o'; Check = 'Mijzelf als eigenaar toevoegen'; Value = $true }
    $fields += @{ Key = 'c'; Check = 'Admin consent direct verlenen'; Value = $false }
    $fields += @{ Key = 'sec'; Check = 'Client secret aanmaken (12 maanden)'; Value = $false }
    $from = if ($obj -is [System.Collections.IDictionary] -and $obj.tenantName) { " uit '$($obj.tenantName)'" } else { '' }
    $res = Show-InputDialog -Title 'App-registratie(s) importeren' -Width 600 -Fields $fields -Hint "$($src.Count) app(s)$from worden als NIEUWE app aangemaakt in $($script:OrgName):`n$(($src | ForEach-Object { '- ' + $_.displayName }) -join "`n")`n`nRedirect-URI's, machtigingen, scopes en app-rollen gaan mee. Secrets en certificaten niet."
    if (-not $res) { return }
    Start-LongOp "Importeren..."
    $done = @()
    try {
        foreach ($s in $src) {
            if ($script:StopRequested) { break }
            $name = if ($src.Count -eq 1 -and $res.n.Trim()) { $res.n.Trim() } else { [string]$s.displayName }
            if (@($script:Apps | Where-Object { $_.displayName -eq $name }).Count) {
                if ((Show-Msg "Er bestaat al een app '$name'. Toch nog een aanmaken?" "Importeren" "YesNo" "Question") -ne 'Yes') { continue }
            }
            try {
                $new = New-AppFromObject $s $name
                $script:LongOp = $false
                Complete-NewApp $new -Sp $res.sp -Owner $res.o -Consent $res.c -Secret $res.sec
                $script:LongOp = $true
                Enter-Busy
                $done += $name
            }
            catch { Write-Log "Importeren van '$name' mislukt: $_" "error" }
        }
    }
    finally { Stop-LongOp }
    Set-Status "$($done.Count) app(s) geimporteerd" $(if ($done.Count -eq $src.Count) { 'success' } else { 'error' })
}

#endregion

#region --- Verloop-overzicht ---

function Update-ExpiryGrid {
    $f = $script:TxtExpFilter.Text.Trim()
    $mode = [string]$script:CmbExpDays.SelectedItem
    $limit = if ($mode -match '(\d+)') { [int]$Matches[1] } else { $null }
    $rows = foreach ($a in $script:Apps) {
        foreach ($c in @(Get-AppCreds $a)) {
            if ($mode -eq 'Alleen verlopen' -and $c.Status -ne 'Verlopen') { continue }
            if ($null -ne $limit -and (-not $c.EndDate -or ($c.EndDate - (Get-Date)).TotalDays -gt $limit)) { continue }
            if ($f -and "$($c.App) $($c.Naam) $($c.AppId)" -notlike "*$f*") { continue }
            $c
        }
    }
    $rows = @($rows | Sort-Object { if ($_.EndDate) { $_.EndDate } else { [datetime]::MaxValue } })
    Set-GridRows $script:ExpGrid @('App', 'Soort', 'Naam', 'Hint', 'Einde', 'Dagen', 'Status', 'Kleur', 'AppId', 'ObjId', 'KeyId') $rows
    $script:LblExpCount.Text = "$($rows.Count) geheimen/certificaten"
}

function Invoke-RenewSecrets {
    $sel = @(Get-SelectedRows $script:ExpGrid | Where-Object { $_['Soort'] -eq 'Secret' })
    if (-not $sel.Count) { Show-Msg "Selecteer een of meer secrets (certificaten vernieuw je via het tabblad van de app)." "Vernieuwen" | Out-Null; return }
    $res = Show-InputDialog -Title 'Secrets vernieuwen' -Hint "Voor elk gekozen secret wordt een NIEUW secret met dezelfde omschrijving aangemaakt. Het oude blijft bestaan tot je het zelf verwijdert, zodat je eerst de scripts/apps kunt bijwerken.`n`n$((($sel | ForEach-Object { "- $($_['App']): $($_['Naam'])" }) -join "`n"))" -Fields @(
        @{ Key = 'd'; Label = 'Geldigheid nieuw secret'; Options = $script:DurationOptions; Value = $script:DurationOptions[2] }
    )
    if (-not $res) { return }
    $months = Get-MonthsOption $res.d
    $items = @()
    Start-LongOp "Secrets vernieuwen..."
    try {
        foreach ($r in $sel) {
            if ($script:StopRequested) { break }
            $a = $script:Apps | Where-Object { [string]$_.id -eq $r['ObjId'] } | Select-Object -First 1
            if (-not $a) { continue }
            try {
                $s = New-AppSecret $a ([string]$r['Naam']) $months
                $items += @{ Label = "$($a.displayName) - App-ID"; Value = $a.appId }
                $items += @{ Label = "$($a.displayName) - secret"; Value = $s.secretText }
            }
            catch { }
        }
    }
    finally { Stop-LongOp }
    if ($items.Count) {
        Show-ValuesWindow -Title 'Nieuwe secrets' -Intro "Tenant-ID: $($script:TenantId)   -   geldig tot $((Get-Date).AddMonths($months).ToString('dd-MM-yyyy'))" -Items $items `
            -Warning 'Kopieer de waarden nu; ze worden nergens opgeslagen. Verwijder de oude secrets pas als alles is bijgewerkt.'
    }
    Update-AllData
}

#endregion

#region --- Machtigingen-overzicht en verwijderde apps ---

function Update-PermOverview {
    param([switch]$Reload)
    if ($Reload -or $script:PermOvStale) {
        Enter-Busy "Machtigingen van alle apps opzoeken..."
        try {
            $list = New-Object System.Collections.ArrayList
            foreach ($a in $script:Apps) {
                foreach ($rra in @($a.requiredResourceAccess)) {
                    if (-not $rra) { continue }
                    $res = Get-ResourceSp ([string]$rra.resourceAppId)
                    foreach ($ra in @($rra.resourceAccess)) {
                        if (-not $ra) { continue }
                        $i = Get-PermInfo $res ([string]$ra.id) ([string]$ra.type)
                        [void]$list.Add(@{ App = [string]$a.displayName; API = Get-ApiName $rra.resourceAppId; Machtiging = $i.Value; Omschrijving = $i.Desc
                                           Type = Get-TypeLabel $ra.type; Hoog = $(if ($ra.type -eq 'Role' -and $i.Value -match 'ReadWrite\.All|FullControl|ManageAsApp|RoleManagement|AppRoleAssignment|Directory\.ReadWrite') { 'Ja' } else { '' }); Id = [string]$a.id })
                    }
                }
            }
            $script:PermOvRows = $list.ToArray()
            $script:PermOvStale = $false
            Set-Status "Machtigingen-overzicht geladen" "success"
        }
        catch { Set-Status "Overzicht laden mislukt: $_" "error" }
        finally { Exit-Busy }
    }
    $f = $script:TxtPOFilter.Text.Trim()
    $t = [string]$script:CmbPOType.SelectedItem
    $rows = @($script:PermOvRows | Where-Object {
        ($t -eq 'Alle typen' -or ($t -eq 'Alleen toepassing' -and $_.Type -eq 'Toepassing') -or ($t -eq 'Alleen gedelegeerd' -and $_.Type -eq 'Gedelegeerd') -or ($t -eq 'Alleen hoge rechten' -and $_.Hoog)) -and
        (-not $f -or "$($_.App) $($_.API) $($_.Machtiging)" -like "*$f*")
    } | Sort-Object { $_.App }, { $_.API }, { $_.Machtiging })
    Set-GridRows $script:POGrid @('App', 'API', 'Machtiging', 'Type', 'Hoog', 'Omschrijving', 'Id') $rows
    $script:LblPOCount.Text = "$($rows.Count) regels, $(@($rows | ForEach-Object { $_.Id } | Select-Object -Unique).Count) apps"
}

function Update-DeletedGrid {
    Enter-Busy "Verwijderde apps ophalen..."
    try {
        $del = @(Get-GraphPaged "$($script:GraphRoot)/directory/deletedItems/microsoft.graph.application?`$select=id,appId,displayName,deletedDateTime")
        $rows = foreach ($d in $del) {
            $dt = Get-Dt $d.deletedDateTime
            @{ Naam = [string]$d.displayName; AppId = [string]$d.appId; Verwijderd = Format-Dt $d.deletedDateTime -Time
               Definitief = $(if ($dt) { $dt.AddDays(30).ToString('dd-MM-yyyy') } else { '' }); Id = [string]$d.id }
        }
        Set-GridRows $script:DelGrid @('Naam', 'AppId', 'Verwijderd', 'Definitief', 'Id') @($rows | Sort-Object { $_.Naam })
        $script:DeletedStale = $false
        Set-Status "$($del.Count) verwijderde app(s)" "success"
    }
    catch { Set-Status "Ophalen mislukt: $_" "error" }
    finally { Exit-Busy }
}

function Restore-DeletedApps {
    $sel = @(Get-SelectedRows $script:DelGrid)
    if (-not $sel.Count) { return }
    if ((Show-Msg "Herstellen:`n$((($sel | ForEach-Object { "- $($_['Naam'])" }) -join "`n"))`n`nDe enterprise app wordt niet automatisch hersteld; maak die zo nodig opnieuw aan (tab Enterprise app)." "Herstellen" "YesNo" "Question") -ne 'Yes') { return }
    Invoke-Safe -Busy 'Herstellen...' -Fail 'Herstellen mislukt' -Action {
        foreach ($r in $sel) {
            [void](Invoke-Graph "$($script:GraphRoot)/directory/deletedItems/$($r['Id'])/restore" -Method POST)
            Write-Log "Hersteld: $($r['Naam'])" "success"
        }
    }
    Update-AllData
    Update-DeletedGrid
}

function Remove-DeletedApps {
    $sel = @(Get-SelectedRows $script:DelGrid)
    if (-not $sel.Count) { return }
    $res = Show-InputDialog -Title 'Definitief verwijderen' -Hint "Dit kan NIET ongedaan worden gemaakt:`n$((($sel | ForEach-Object { "- $($_['Naam'])" }) -join "`n"))`n`nTyp VERWIJDEREN om te bevestigen." -Fields @(@{ Key = 'x'; Label = 'Bevestiging'; Value = '' })
    if (-not $res -or $res.x -cne 'VERWIJDEREN') { return }
    Invoke-Safe -Busy 'Definitief verwijderen...' -Fail 'Verwijderen mislukt' -Action {
        foreach ($r in $sel) {
            [void](Invoke-Graph "$($script:GraphRoot)/directory/deletedItems/$($r['Id'])" -Method DELETE)
            Write-Log "Definitief verwijderd: $($r['Naam'])" "success"
        }
        Update-DeletedGrid
    }
}

function Export-GridCsv {
    param($Grid, [string[]]$Columns, [string]$Name)
    if (-not $Grid.ItemsSource) { return }
    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Filter = 'CSV (*.csv)|*.csv'
    $dlg.FileName = "$Name - $(Get-SafeName $script:OrgName) - $(Get-Date -Format 'yyyy-MM-dd').csv"
    if (-not $dlg.ShowDialog()) { return }
    $out = foreach ($drv in $Grid.ItemsSource) {
        $o = [ordered]@{}
        foreach ($c in $Columns) { $o[$c] = $drv.Row[$c] }
        [pscustomobject]$o
    }
    $out | Export-Csv -Path $dlg.FileName -NoTypeInformation -Delimiter ';' -Encoding UTF8
    Write-Log "CSV opgeslagen: $($dlg.FileName)" "success"
}

function Select-AppById {
    param([string]$Id)
    if (-not $Id) { return }
    $script:MainArea.SelectedIndex = 0
    $script:TxtFilter.Text = ''
    $script:CmbAppFilter.SelectedIndex = 0
    Update-AppGrid -Select $Id
    Show-AppDetail
}

#endregion

#region --- Mail-app wizard + Exchange Online (beperken tot mailbox) ---

# Exchange Online draait in een eigen achtergrond-runspace, zodat het
# venster blijft reageren tijdens de (browser)login en de cmdlets.
$script:ExoSync = [hashtable]::Synchronized(@{ Log = New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]' })
$script:ExoRs   = $null
$script:ExoKey  = $null

function Invoke-ExoWork {
    param([string]$Script, $Params, [string]$Status = 'Exchange Online...')
    if (-not $script:ExoRs) {
        $rs = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace()
        $rs.ApartmentState = 'STA'
        $rs.ThreadOptions = 'ReuseThread'
        $rs.Open()
        $rs.SessionStateProxy.SetVariable('Sync', $script:ExoSync)
        $script:ExoRs = $rs
    }
    Set-Status $Status
    $ps = [powershell]::Create()
    $ps.Runspace = $script:ExoRs
    [void]$ps.AddScript($Script)
    if ($null -ne $Params) { [void]$ps.AddArgument($Params) }
    $h = $ps.BeginInvoke()
    $item = $null
    while (-not $h.IsCompleted) {
        while ($script:ExoSync.Log.TryDequeue([ref]$item)) { Write-Log ([string]$item[0]) ([string]$item[1]) }
        Update-UI
        Start-Sleep -Milliseconds 150
    }
    $out = $null; $err = $null
    try { $out = $ps.EndInvoke($h) }
    catch {
        $ex = $_.Exception
        while ($ex.InnerException -and $ex -is [System.Management.Automation.MethodInvocationException]) { $ex = $ex.InnerException }
        $err = $ex.Message
    }
    while ($script:ExoSync.Log.TryDequeue([ref]$item)) { Write-Log ([string]$item[0]) ([string]$item[1]) }
    $ps.Dispose()
    if ($err) { Write-Log "Exchange: $err" "error"; throw $err }
    return @($out)
}

$script:ExoConnectScript = @'
param($P)
$ErrorActionPreference = 'Stop'
function L { param($m, $t = 'info') $Sync.Log.Enqueue([object[]]@($m, $t)) }
if (-not (Get-Module -ListAvailable ExchangeOnlineManagement)) {
    throw "Module ExchangeOnlineManagement ontbreekt. Installeer met: Install-Module ExchangeOnlineManagement -Scope CurrentUser"
}
Import-Module ExchangeOnlineManagement
try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch { }
$prm = @{ UserPrincipalName = $P.Upn; ShowBanner = $false }
if ($P.Tenant) { $prm.DelegatedOrganization = $P.Tenant }
# Zonder WAM: gewone browserlogin, zodat je het juiste (admin-)account kiest
if ((Get-Command Connect-ExchangeOnline).Parameters.ContainsKey('DisableWAM')) { $prm.DisableWAM = $true }
L ("Connect-ExchangeOnline -UserPrincipalName {0}{1}" -f $P.Upn, $(if ($P.Tenant) { " -DelegatedOrganization $($P.Tenant)" } else { '' })) 'api'
Connect-ExchangeOnline @prm
L "Verbonden met Exchange Online" 'success'
'@

$script:ExoDisconnectScript = @'
try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch { }
'@

$script:ExoMailScopeScript = @'
param($P)
$ErrorActionPreference = 'Stop'
function L { param($m, $t = 'info') $Sync.Log.Enqueue([object[]]@($m, $t)) }
$out = New-Object System.Collections.ArrayList
$mbs = @($P.Mailboxes)

if ($P.Method -eq 'rbac') {
    # 1. Verwijzing naar de Entra service principal (vlak na aanmaken soms nog niet zichtbaar)
    $sp = $null
    for ($i = 1; $i -le 12 -and -not $sp; $i++) {
        try { $sp = Get-ServicePrincipal -Identity $P.AppId -ErrorAction Stop } catch { $sp = $null }
        if ($sp) { L "Service principal bestaat al in Exchange"; break }
        try {
            L "New-ServicePrincipal -AppId $($P.AppId) -ObjectId $($P.SpId)" 'api'
            $sp = New-ServicePrincipal -AppId $P.AppId -ObjectId $P.SpId -DisplayName $P.Name -ErrorAction Stop
            L "Service principal aangemaakt in Exchange" 'success'
        }
        catch {
            L "Service principal nog niet beschikbaar voor Exchange ($i/12) - wacht 15 s: $($_.Exception.Message)" 'warning'
            Start-Sleep -Seconds 15
        }
    }
    if (-not $sp) { throw "Service principal kon niet in Exchange worden aangemaakt (replicatie duurt soms langer; probeer het over een paar minuten opnieuw)." }

    # 2. Management scope met alleen de toegestane mailbox(en)
    $scope = "AppMail-$($P.AppId)"
    $filter = (@($mbs | ForEach-Object { "PrimarySmtpAddress -eq '$_'" })) -join ' -or '
    $ex = $null
    try { $ex = Get-ManagementScope -Identity $scope -ErrorAction Stop } catch { }
    if ($ex) { L "Set-ManagementScope $scope" 'api'; Set-ManagementScope -Identity $scope -RecipientRestrictionFilter $filter -Confirm:$false }
    else { L "New-ManagementScope $scope" 'api'; [void](New-ManagementScope -Name $scope -RecipientRestrictionFilter $filter) }
    L "Scope: $filter" 'success'

    # 3. Rol 'Application Mail.Send' alleen binnen die scope
    $asg = "AppMail-Send-$($P.AppId)"
    $exa = $null
    try { $exa = Get-ManagementRoleAssignment -Identity $asg -ErrorAction Stop } catch { }
    if ($exa) { L "Set-ManagementRoleAssignment $asg" 'api'; Set-ManagementRoleAssignment -Identity $asg -CustomResourceScope $scope -Confirm:$false }
    else { L "New-ManagementRoleAssignment 'Application Mail.Send'" 'api'; [void](New-ManagementRoleAssignment -Name $asg -Role 'Application Mail.Send' -App $P.AppId -CustomResourceScope $scope) }
    L "Rol Application Mail.Send toegewezen binnen de scope" 'success'

    # 4. Testen
    foreach ($t in @($mbs) + @($P.Test | Where-Object { $_ })) {
        try {
            $r = @(Test-ServicePrincipalAuthorization -Identity $P.AppId -Resource $t -ErrorAction Stop | Where-Object { "$($_.RoleName)" -like '*Mail.Send*' })
            $in = if ($r.Count) { "$($r[0].InScope)" } else { 'geen Mail.Send-rol' }
            $want = if ($mbs -contains $t) { 'True' } else { 'False' }
            $ok = if ($in -eq $want) { 'OK' } else { 'LET OP' }
            [void]$out.Add("$ok  $t  ->  InScope = $in  (verwacht $want)")
        }
        catch { [void]$out.Add("??  $t  ->  test mislukt: $($_.Exception.Message)") }
    }
}
else {
    # Application Access Policy (legacy): beperkt de Entra-machtiging Mail.Send
    $existing = @()
    try { $existing = @(Get-ApplicationAccessPolicy -ErrorAction Stop | Where-Object { "$($_.AppId)" -eq $P.AppId }) } catch { }
    $useGroup = $false
    foreach ($m in $mbs) {
        if ($existing | Where-Object { "$($_.ScopeIdentity)" -like "*$m*" -or "$($_.ScopeName)" -eq $m }) { L "Policy voor $m bestaat al" ; continue }
        try {
            L "New-ApplicationAccessPolicy -AppId $($P.AppId) -PolicyScopeGroupId $m -AccessRight RestrictAccess" 'api'
            [void](New-ApplicationAccessPolicy -AppId $P.AppId -PolicyScopeGroupId $m -AccessRight RestrictAccess -Description "$($P.Name): alleen $m")
            L "Policy aangemaakt voor $m" 'success'
        }
        catch {
            if ($_.Exception.Message -match 'already exist') { L "Policy voor $m bestaat al"; continue }
            L "Policy direct op mailbox niet gelukt ($($_.Exception.Message)) - val terug op een mail-enabled beveiligingsgroep" 'warning'
            $useGroup = $true
            break
        }
    }
    if ($useGroup) {
        $gname = "AppMail-" + $P.AppId.Substring(0, 8)
        $g = $null
        try { $g = Get-DistributionGroup -Identity $gname -ErrorAction Stop } catch { }
        if (-not $g) {
            L "New-DistributionGroup $gname (Security)" 'api'
            $g = New-DistributionGroup -Name $gname -Alias $gname -Type Security -Members $mbs -Notes "Scope voor app $($P.Name) ($($P.AppId))"
            Set-DistributionGroup -Identity $gname -HiddenFromAddressListsEnabled $true
        }
        else { foreach ($m in $mbs) { try { Add-DistributionGroupMember -Identity $gname -Member $m -ErrorAction Stop } catch { } } }
        L "New-ApplicationAccessPolicy met groep $gname" 'api'
        [void](New-ApplicationAccessPolicy -AppId $P.AppId -PolicyScopeGroupId $g.PrimarySmtpAddress -AccessRight RestrictAccess -Description "$($P.Name): alleen leden van $gname")
        L "Policy aangemaakt met groep $($g.PrimarySmtpAddress)" 'success'
    }
    foreach ($t in @($mbs) + @($P.Test | Where-Object { $_ })) {
        try {
            $r = Test-ApplicationAccessPolicy -Identity $t -AppId $P.AppId -ErrorAction Stop
            $want = if ($mbs -contains $t) { 'Granted' } else { 'Denied' }
            $ok = if ("$($r.AccessCheckResult)" -eq $want) { 'OK' } else { 'LET OP' }
            [void]$out.Add("$ok  $t  ->  $($r.AccessCheckResult)  (verwacht $want)")
        }
        catch { [void]$out.Add("??  $t  ->  test mislukt: $($_.Exception.Message)") }
    }
}
return $out.ToArray()
'@

$script:ExoCheckScript = @'
param($P)
$ErrorActionPreference = 'Stop'
$o = New-Object System.Collections.ArrayList
[void]$o.Add("App-ID: $($P.AppId)")
[void]$o.Add("")
[void]$o.Add("== RBAC for Applications ==")
$sp = $null
try { $sp = Get-ServicePrincipal -Identity $P.AppId -ErrorAction Stop } catch { }
if (-not $sp) { [void]$o.Add("Geen service principal in Exchange (geen RBAC-toewijzingen).") }
else {
    try {
        foreach ($a in @(Get-ManagementRoleAssignment -RoleAssignee $sp.Identity -ErrorAction Stop)) {
            [void]$o.Add("Rol: $($a.Role)  |  scope: $($a.CustomResourceScope)$($a.RecipientAdministrativeUnitScope)  |  naam: $($a.Name)")
            if ($a.CustomResourceScope) {
                try { $s = Get-ManagementScope -Identity $a.CustomResourceScope -ErrorAction Stop; [void]$o.Add("      filter: $($s.RecipientFilter)") } catch { }
            }
        }
    }
    catch { [void]$o.Add("Toewijzingen ophalen mislukt: $($_.Exception.Message)") }
    if ($P.Mailbox) {
        try {
            foreach ($r in @(Test-ServicePrincipalAuthorization -Identity $P.AppId -Resource $P.Mailbox -ErrorAction Stop)) {
                [void]$o.Add("Test $($P.Mailbox): $($r.RoleName) -> InScope = $($r.InScope)")
            }
        }
        catch { [void]$o.Add("Test mislukt: $($_.Exception.Message)") }
    }
}
[void]$o.Add("")
[void]$o.Add("== Application Access Policies ==")
try {
    $pol = @(Get-ApplicationAccessPolicy -ErrorAction Stop | Where-Object { "$($_.AppId)" -eq $P.AppId })
    if (-not $pol.Count) { [void]$o.Add("Geen policies voor deze app.") }
    foreach ($p in $pol) { [void]$o.Add("$($p.AccessRight): $($p.ScopeName) ($($p.ScopeIdentity))  -  $($p.Description)") }
    if ($P.Mailbox -and $pol.Count) {
        $r = Test-ApplicationAccessPolicy -Identity $P.Mailbox -AppId $P.AppId
        [void]$o.Add("Test $($P.Mailbox): $($r.AccessCheckResult)")
    }
}
catch { [void]$o.Add("Policies ophalen mislukt: $($_.Exception.Message)") }
return $o.ToArray()
'@

function Connect-Exo {
    $upn = if ($script:Auth -and $script:Auth.Account) { [string]$script:Auth.Account.Username } else { $script:TxtAdmin.Text.Trim() }
    $tenant = $script:TxtTenant.Text.Trim()
    $key = "$upn|$tenant"
    if ($script:ExoKey -eq $key) { return }
    $script:ExoKey = $null
    [void](Invoke-ExoWork $script:ExoConnectScript @{ Upn = $upn; Tenant = $tenant } 'Inloggen bij Exchange Online - rond de login af in de browser...')
    $script:ExoKey = $key
}

function Disconnect-Exo {
    if (-not $script:ExoKey -or -not $script:ExoRs) { $script:ExoKey = $null; return }
    try { [void](Invoke-ExoWork $script:ExoDisconnectScript $null 'Exchange Online afmelden...') } catch { }
    $script:ExoKey = $null
}

function Get-MailboxList {
    param([string]$Text)
    return @($Text -split '[;,\s]+' | ForEach-Object { $_.Trim().ToLower() } | Where-Object { $_ -match '^[^@\s]+@[^@\s]+\.[^@\s]+$' } | Select-Object -Unique)
}

function Show-MailWizard {
    $cur = $script:Current
    $dash = [string][char]0x2013
    $xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Mail-app: verzenden vanaf vaste mailbox" Width="680" SizeToContent="Height" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="12" Background="#F5F5F5" ResizeMode="NoResize">
  <Window.Resources>{{STYLES}}</Window.Resources>
  <StackPanel Margin="14">
    <TextBlock Style="{StaticResource Hint}" Foreground="#444444"
               Text="Voor bijv. een website-contactformulier: de app mag via Microsoft Graph alleen mail versturen ALS de opgegeven mailbox(en), niet namens andere mailboxen. Vereist naast deze login ook Exchange Online PowerShell (zelfde account, rol Exchange Administrator)."/>
    <GroupBox Header="Toepassen op">
      <StackPanel>
        <RadioButton x:Name="RbNew" Content="Nieuwe app-registratie aanmaken" IsChecked="True"/>
        <RadioButton x:Name="RbExisting"/>
      </StackPanel>
    </GroupBox>
    <GroupBox Header="Afzender">
      <Grid>
        <Grid.ColumnDefinitions><ColumnDefinition Width="150"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
        <Grid.RowDefinitions><RowDefinition/><RowDefinition/><RowDefinition/></Grid.RowDefinitions>
        <TextBlock Text="Mailbox(en)" Style="{StaticResource FieldLabel}"/>
        <TextBox x:Name="TxtMb" Grid.Column="1" Style="{StaticResource FieldBox}" ToolTip="Bijv. contact@klant.nl - meerdere scheiden met ; (gedeelde mailbox kan ook)"/>
        <TextBlock Grid.Row="1" Text="Naam app" Style="{StaticResource FieldLabel}"/>
        <TextBox x:Name="TxtName" Grid.Row="1" Grid.Column="1" Style="{StaticResource FieldBox}" ToolTip="Wordt automatisch gevuld vanuit het domein; je kunt hem aanpassen"/>
        <TextBlock Grid.Row="2" Text="Controle-adres (optioneel)" Style="{StaticResource FieldLabel}"/>
        <TextBox x:Name="TxtTest" Grid.Row="2" Grid.Column="1" Style="{StaticResource FieldBox}" ToolTip="Een andere mailbox in de tenant; de test moet laten zien dat de app daar NIET bij kan"/>
      </Grid>
    </GroupBox>
    <GroupBox Header="Beperken via">
      <StackPanel>
        <RadioButton x:Name="RbRbac" IsChecked="True" Content="RBAC for Applications (aanbevolen, opvolger)"/>
        <TextBlock Style="{StaticResource Hint}" Margin="20,0,0,6" Text="Rol 'Application Mail.Send' in Exchange met een scope op alleen deze mailbox(en). Er wordt GEEN Mail.Send in Entra toegekend (die zou de beperking opheffen); een bestaande wordt na bevestiging weggehaald."/>
        <RadioButton x:Name="RbAap" Content="Application Access Policy (legacy)"/>
        <TextBlock Style="{StaticResource Hint}" Margin="20,0,0,0" Text="Microsoft Graph Mail.Send (toepassing) met admin consent, beperkt met New-ApplicationAccessPolicy. Werkt nog, maar Microsoft adviseert nieuwe apps via RBAC te doen."/>
      </StackPanel>
    </GroupBox>
    <GroupBox Header="Client secret">
      <StackPanel>
        <StackPanel Orientation="Horizontal">
          <TextBlock Text="Geldigheid" VerticalAlignment="Center" Margin="0,0,10,0"/>
          <ComboBox x:Name="CmbSecret" Width="200" Height="26"/>
        </StackPanel>
        <CheckBox x:Name="ChkIcs" Content="Agenda-herinnering (.ics) maken: 30 dagen voor de vervaldatum vernieuwen" IsChecked="True" Margin="0,8,0,0"/>
        <CheckBox x:Name="ChkNotes" Content="Vervaldatum en beperking ook in de notities van de app zetten" IsChecked="True" Margin="0,6,0,0"/>
      </StackPanel>
    </GroupBox>
    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,4,0,0">
      <Button x:Name="BtnOk" Content="Uitvoeren" Style="{StaticResource BtnGreen}"/>
      <Button x:Name="BtnCancel" Content="Annuleren" Style="{StaticResource BtnGray}" IsCancel="True"/>
    </StackPanel>
  </StackPanel>
</Window>
'@
    $w = ConvertFrom-Xaml $xaml.Replace('{{STYLES}}', $script:StylesXaml)
    $w.Owner = $script:Window
    $rbNew = $w.FindName('RbNew'); $rbEx = $w.FindName('RbExisting'); $txtMb = $w.FindName('TxtMb'); $txtName = $w.FindName('TxtName')
    $txtTest = $w.FindName('TxtTest'); $rbRbac = $w.FindName('RbRbac'); $cmb = $w.FindName('CmbSecret'); $chkIcs = $w.FindName('ChkIcs'); $chkNotes = $w.FindName('ChkNotes')
    $st = @{ Edited = $false; Setting = $false }
    if ($cur) { $rbEx.Content = "Geselecteerde app: $($cur.displayName)" } else { $rbEx.Content = 'Geselecteerde app (geen app geselecteerd)'; $rbEx.IsEnabled = $false }
    $cmb.ItemsSource = @('Geen nieuw secret', '6 maanden', '12 maanden', '18 maanden', '24 maanden')
    $cmb.SelectedItem = '24 maanden'
    $setName = {
        if ($st.Edited -or -not $rbNew.IsChecked) { return }
        $m = @(Get-MailboxList $txtMb.Text)
        $st.Setting = $true
        $txtName.Text = if ($m.Count) { "Website $(($m[0] -split '@')[1]) $dash mail" } else { '' }
        $st.Setting = $false
    }
    $txtMb.Add_TextChanged({ & $setName })
    $txtName.Add_TextChanged({ if (-not $st.Setting) { $st.Edited = [bool]$txtName.Text } })
    $rbNew.Add_Checked({ $txtName.IsEnabled = $true; & $setName })
    $rbEx.Add_Checked({ $txtName.IsEnabled = $false; $st.Setting = $true; $txtName.Text = [string]$cur.displayName; $st.Setting = $false })
    $w.FindName('BtnOk').Add_Click({
        if (-not @(Get-MailboxList $txtMb.Text).Count) { [System.Windows.MessageBox]::Show($w, 'Vul minstens een geldig mailadres in.', 'Mail-app') | Out-Null; return }
        if ($rbNew.IsChecked -and -not $txtName.Text.Trim()) { [System.Windows.MessageBox]::Show($w, 'Vul een naam in.', 'Mail-app') | Out-Null; return }
        $w.DialogResult = $true
    })
    $w.Add_ContentRendered({ [void]$txtMb.Focus() })
    if (-not $w.ShowDialog()) { return $null }
    return @{
        New = [bool]$rbNew.IsChecked; Name = $txtName.Text.Trim(); Mailboxes = @(Get-MailboxList $txtMb.Text)
        Test = @(Get-MailboxList $txtTest.Text); Method = $(if ($rbRbac.IsChecked) { 'rbac' } else { 'aap' })
        Months = $(if ([string]$cmb.SelectedItem -match '^(\d+)') { [int]$Matches[1] } else { 0 })
        Ics = [bool]$chkIcs.IsChecked; Notes = [bool]$chkNotes.IsChecked
    }
}

function Save-ExpiryReminder {
    param([string]$AppName, [string]$AppId, [datetime]$End)
    $remind = $End.AddDays(-30)
    if ($remind -lt (Get-Date)) { $remind = (Get-Date).AddDays(1) }
    # ICS-tekst: \ ; , escapen en regeleinden als \n
    $esc = { param($t) ($t.Replace('\', '\\').Replace(';', '\;').Replace(',', '\,').Replace("`r`n", '\n').Replace("`n", '\n')) }
    $sum = & $esc "Client secret vernieuwen: $AppName ($($script:OrgName))"
    $desc = & $esc ("Het client secret van app-registratie '$AppName' verloopt op $($End.ToString('dd-MM-yyyy')).`n" +
        "Tenant: $($script:OrgName) ($($script:TenantId))`nApp-ID: $AppId`n`n" +
        "Maak een nieuw secret (App-registraties Beheer > tab Verloop of Geheimen), zet het in de website en verwijder daarna het oude.")
    $ics = @(
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//AppRegistratieTool//NL', 'BEGIN:VEVENT',
        "UID:$([guid]::NewGuid())", "DTSTAMP:$((Get-Date).ToUniversalTime().ToString('yyyyMMddTHHmmssZ'))",
        "DTSTART;VALUE=DATE:$($remind.ToString('yyyyMMdd'))", "DTEND;VALUE=DATE:$($remind.AddDays(1).ToString('yyyyMMdd'))",
        "SUMMARY:$sum", "DESCRIPTION:$desc", 'TRANSP:TRANSPARENT',
        'BEGIN:VALARM', 'TRIGGER:-PT15H', 'ACTION:DISPLAY', "DESCRIPTION:$sum", 'END:VALARM',
        'END:VEVENT', 'END:VCALENDAR'
    ) -join "`r`n"
    $dir = Join-Path $script:AppDir 'Herinneringen'
    if (-not (Test-Path $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    $file = Join-Path $dir ("{0} - secret verloopt {1}.ics" -f (Get-SafeName $AppName 50), $End.ToString('yyyy-MM-dd'))
    [System.IO.File]::WriteAllText($file, $ics, (New-Object System.Text.UTF8Encoding($false)))
    Write-Log "Herinnering opgeslagen: $file" "success"
    try { Start-Process $file } catch { Start-Process explorer.exe "`"$dir`"" }
}

function Invoke-MailAppWizard {
    $o = Show-MailWizard
    if (-not $o) { return }
    $mbText = $o.Mailboxes -join ', '
    $step = 'voorbereiden'
    $app = $null; $secret = $null; $tests = @()
    Enter-Busy "Mail-app instellen..."
    try {
        # Graph: Mail.Send-id opzoeken
        $graph = Get-ResourceSp $script:GraphApiId -Create
        $mailSend = @($graph.appRoles | Where-Object { $_.value -eq 'Mail.Send' })[0]
        if (-not $mailSend) { throw "Machtiging Mail.Send niet gevonden in Microsoft Graph" }

        $step = 'app-registratie'
        if ($o.New) {
            $body = [ordered]@{
                displayName = $o.Name; signInAudience = 'AzureADMyOrg'
                description = "Verstuurt mail via Microsoft Graph als $mbText (website/formulier)"
            }
            if ($o.Method -eq 'aap') {
                $body.requiredResourceAccess = @(@{ resourceAppId = $script:GraphApiId; resourceAccess = @(@{ id = [string]$mailSend.id; type = 'Role' }) })
            }
            $app = Invoke-Graph "$($script:GraphRoot)/applications" -Method POST -Body $body
            Write-Log "App-registratie '$($o.Name)' aangemaakt (App-ID $($app.appId))" "success"
            $script:Apps = @($script:Apps) + @($app)
            $script:Current = $app; $script:CurrentSp = $null; $script:SpLoaded = $false
            if ($script:MeId) {
                try { [void](Invoke-GraphRetry "$($script:GraphRoot)/applications/$($app.id)/owners/`$ref" -Method POST -Body @{ '@odata.id' = "https://graph.microsoft.com/v1.0/directoryObjects/$($script:MeId)" }) } catch { }
            }
        }
        else { $app = $script:Current }

        $step = 'enterprise app'
        $sp = Get-AppSp
        if (-not $sp) { $sp = New-AppSp }

        $step = 'Entra-machtiging Mail.Send'
        $assign = @(Get-GraphPaged "$($script:GraphRoot)/servicePrincipals/$($sp.id)/appRoleAssignments")
        $entraGrant = $assign | Where-Object { [string]$_.resourceId -eq [string]$graph.id -and [string]$_.appRoleId -eq [string]$mailSend.id } | Select-Object -First 1
        $inRra = @($app.requiredResourceAccess | Where-Object { $_.resourceAppId -eq $script:GraphApiId } | ForEach-Object { @($_.resourceAccess) } | Where-Object { $_.id -eq $mailSend.id -and $_.type -eq 'Role' }).Count -gt 0
        if ($o.Method -eq 'rbac' -and ($entraGrant -or $inRra)) {
            $ans = Show-Msg "Deze app heeft Mail.Send (toepassing) in Entra$(if ($entraGrant) { ' met admin consent' }). Die geldt voor ALLE mailboxen en heft de RBAC-beperking op.`n`nWeghalen (aanbevolen)?" "Mail.Send in Entra" "YesNo" "Warning"
            if ($ans -eq 'Yes') {
                if ($entraGrant) { [void](Invoke-Graph "$($script:GraphRoot)/servicePrincipals/$($sp.id)/appRoleAssignments/$($entraGrant.id)" -Method DELETE) }
                if ($inRra) {
                    $list = Get-RraList $app
                    foreach ($e in $list) { if ($e.resourceAppId -eq $script:GraphApiId) { $e.resourceAccess = @($e.resourceAccess | Where-Object { -not ($_.id -eq [string]$mailSend.id -and $_.type -eq 'Role') }) } }
                    [void](Invoke-Graph "$($script:GraphRoot)/applications/$($app.id)" -Method PATCH -Body @{ requiredResourceAccess = @($list | Where-Object { @($_.resourceAccess).Count }) })
                }
                Write-Log "Mail.Send (Entra) weggehaald - toegang loopt nu alleen via Exchange RBAC" "success"
            }
            else { Write-Log "Mail.Send in Entra blijft staan: de app kan dan als ELKE mailbox mailen!" "warning" }
        }
        if ($o.Method -eq 'aap' -and -not $inRra) {
            $list = Get-RraList $app
            [void](Add-ToRra $list $script:GraphApiId 'Role' @([string]$mailSend.id))
            [void](Invoke-Graph "$($script:GraphRoot)/applications/$($app.id)" -Method PATCH -Body @{ requiredResourceAccess = @($list) })
            Write-Log "Mail.Send (toepassing) toegevoegd aan de app-registratie" "success"
        }

        # Eerst beperken in Exchange, pas daarna (bij AAP) consent: zo is er nooit onbeperkte toegang
        $step = 'Exchange Online-login'
        Connect-Exo
        $step = 'beperking in Exchange Online'
        $tests = @(Invoke-ExoWork $script:ExoMailScopeScript @{
            Method = $o.Method; AppId = [string]$app.appId; SpId = [string]$sp.id; Name = $(if ($o.New) { $o.Name } else { [string]$app.displayName })
            Mailboxes = $o.Mailboxes; Test = $o.Test } 'Beperking instellen in Exchange Online...')

        if ($o.Method -eq 'aap' -and -not $entraGrant) {
            $step = 'admin consent Mail.Send'
            [void](Invoke-GraphRetry "$($script:GraphRoot)/servicePrincipals/$($sp.id)/appRoleAssignments" -Method POST -Body @{
                principalId = [string]$sp.id; resourceId = [string]$graph.id; appRoleId = [string]$mailSend.id })
            Write-Log "Admin consent verleend: Mail.Send (toepassing)" "success"
        }

        if ($o.Months) {
            $step = 'client secret'
            $secret = New-AppSecret $app "Website mail $(Get-Date -Format 'yyyy-MM-dd')" $o.Months
        }

        if ($o.Notes) {
            $step = 'notities'
            $fresh = Invoke-GraphRetry "$($script:GraphRoot)/applications/$($app.id)"
            $line = "[$(Get-Date -Format 'dd-MM-yyyy')] Mail.Send beperkt tot $mbText via $(if ($o.Method -eq 'rbac') { 'Exchange RBAC for Applications' } else { 'Application Access Policy' })."
            if ($secret) { $line += " Secret verloopt $(Format-Dt $secret.endDateTime) - op tijd vernieuwen." }
            $notes = (@([string]$fresh.notes, $line) | Where-Object { $_ }) -join "`r`n"
            if ($notes.Length -gt 1024) { $notes = $notes.Substring($notes.Length - 1024) }
            [void](Invoke-Graph "$($script:GraphRoot)/applications/$($app.id)" -Method PATCH -Body @{ notes = $notes })
        }
        $step = 'klaar'
        Set-Status "Mail-app ingesteld" "success"
    }
    catch {
        Set-Status "Mislukt bij stap: $step" "error"
        $extra = if ($app) { "`n`nDe app '$($app.displayName)' bestaat wel. Selecteer hem en start de wizard opnieuw met 'Geselecteerde app' om het af te maken." } else { '' }
        Show-Msg "Mislukt bij stap '$step':`n$_$extra" "Mail-app" "OK" "Error" | Out-Null
    }
    finally { Exit-Busy }

    if ($app) {
        try {
            $fresh = Invoke-GraphRetry "$($script:GraphRoot)/applications/$($app.id)"
            $script:Apps = @($script:Apps | ForEach-Object { if ([string]$_.id -eq [string]$app.id) { $fresh } else { $_ } })
            $script:PermOvStale = $true
            Update-AppGrid -Select ([string]$app.id)
            Update-ExpiryGrid
            Show-AppDetail
        }
        catch { }
    }
    if ($step -ne 'klaar') { return }

    $items = @(
        @{ Label = 'Tenant-ID'; Value = $script:TenantId }
        @{ Label = 'App-ID (client-ID)'; Value = $app.appId }
        @{ Label = 'Afzender'; Value = $mbText }
    )
    if ($secret) {
        $items += @{ Label = 'Client secret'; Value = $secret.secretText }
        $items += @{ Label = 'Secret verloopt op'; Value = (Format-Dt $secret.endDateTime) }
    }
    $items += @{ Label = 'Graph-endpoint'; Value = "POST https://graph.microsoft.com/v1.0/users/$($o.Mailboxes[0])/sendMail" }
    $items += @{ Label = 'Token-scope'; Value = 'https://graph.microsoft.com/.default' }
    $intro = "Klaar. Controle in Exchange:`n$(($tests | ForEach-Object { '   ' + $_ }) -join "`n")`n`nLet op: wijzigingen in Exchange kunnen 30 minuten tot 2 uur duren voordat ze overal gelden."
    Show-ValuesWindow -Title "Mail-app - $($app.displayName)" -Intro $intro -Items $items `
        -Warning $(if ($secret) { 'Kopieer het secret nu en zet het in de website-configuratie; het is hierna niet meer op te vragen.' } else { '' })
    if ($secret -and $o.Ics) { Save-ExpiryReminder ([string]$app.displayName) ([string]$app.appId) (Get-Dt $secret.endDateTime) }
}

function Invoke-ExoCheck {
    $a = $script:Current
    if (-not $a) { return }
    $res = Show-InputDialog -Title 'Exchange-toegang controleren' -Hint 'Toont de RBAC-roltoewijzingen en Application Access Policies van deze app in Exchange Online. Vul optioneel een mailbox in om te testen of de app daar bij kan.' -Fields @(
        @{ Key = 'm'; Label = 'Mailbox om te testen (optioneel)'; Value = '' }
    )
    if (-not $res) { return }
    $out = $null
    Enter-Busy "Exchange controleren..."
    try {
        Connect-Exo
        $out = @(Invoke-ExoWork $script:ExoCheckScript @{ AppId = [string]$a.appId; Mailbox = $res.m.Trim() } 'Exchange controleren...')
        Set-Status "Klaar" "success"
    }
    catch { Set-Status "Controleren mislukt" "error"; Show-Msg "Controleren mislukt:`n$_" "Exchange" "OK" "Error" | Out-Null }
    finally { Exit-Busy }
    if ($out) { Show-TextWindow "Exchange-toegang - $($a.displayName)" ($out -join "`r`n") }
}

#endregion


#region --- XAML ---

$script:StylesXaml = @'
<Style TargetType="Button">
  <Setter Property="Foreground" Value="White"/>
  <Setter Property="Background" Value="#0078D4"/>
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
<Style x:Key="BtnGreen" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}"><Setter Property="Background" Value="#107C10"/></Style>
<Style x:Key="BtnRed"   TargetType="Button" BasedOn="{StaticResource {x:Type Button}}"><Setter Property="Background" Value="#C42B1C"/></Style>
<Style x:Key="BtnGray"  TargetType="Button" BasedOn="{StaticResource {x:Type Button}}"><Setter Property="Background" Value="#7A7A7A"/></Style>
<Style x:Key="BtnDark"  TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
  <Setter Property="Background" Value="#005A9E"/><Setter Property="Padding" Value="14,7"/><Setter Property="Margin" Value="8,0,0,0"/>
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
  <Setter Property="AlternatingRowBackground" Value="#F3F8FE"/>
  <Setter Property="Background" Value="White"/>
  <Setter Property="BorderBrush" Value="#DDDDDD"/>
  <Setter Property="BorderThickness" Value="1"/>
  <Setter Property="SelectionUnit" Value="FullRow"/>
  <Setter Property="SelectionMode" Value="Extended"/>
  <Setter Property="MinRowHeight" Value="24"/>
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
  <Setter Property="Foreground" Value="{Binding Kleur}"/>
  <Setter Property="FontWeight" Value="SemiBold"/>
</Style>
<Style TargetType="GroupBox">
  <Setter Property="Margin" Value="0,0,0,8"/>
  <Setter Property="Padding" Value="8,6"/>
  <Setter Property="BorderBrush" Value="#CCCCCC"/>
  <Setter Property="Background" Value="White"/>
</Style>
<Style x:Key="FieldLabel" TargetType="TextBlock">
  <Setter Property="VerticalAlignment" Value="Center"/>
  <Setter Property="Margin" Value="0,0,8,6"/>
  <Setter Property="Foreground" Value="#333333"/>
</Style>
<Style x:Key="FieldBox" TargetType="TextBox">
  <Setter Property="Height" Value="26"/>
  <Setter Property="VerticalContentAlignment" Value="Center"/>
  <Setter Property="Margin" Value="0,0,0,6"/>
  <Setter Property="Padding" Value="4,0"/>
</Style>
<Style x:Key="UriBox" TargetType="TextBox">
  <Setter Property="AcceptsReturn" Value="True"/>
  <Setter Property="Height" Value="70"/>
  <Setter Property="FontFamily" Value="Consolas"/>
  <Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
  <Setter Property="HorizontalScrollBarVisibility" Value="Auto"/>
  <Setter Property="Margin" Value="0,0,0,6"/>
  <Setter Property="Padding" Value="4,2"/>
</Style>
<Style x:Key="Hint" TargetType="TextBlock">
  <Setter Property="Foreground" Value="Gray"/>
  <Setter Property="TextWrapping" Value="Wrap"/>
  <Setter Property="Margin" Value="0,0,0,8"/>
</Style>
<Style x:Key="Tool" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
  <Setter Property="Padding" Value="10,4"/><Setter Property="Margin" Value="0,0,6,6"/>
</Style>
<Style x:Key="ToolGray" TargetType="Button" BasedOn="{StaticResource Tool}"><Setter Property="Background" Value="#7A7A7A"/></Style>
<Style x:Key="ToolGreen" TargetType="Button" BasedOn="{StaticResource Tool}"><Setter Property="Background" Value="#107C10"/></Style>
<Style x:Key="ToolRed" TargetType="Button" BasedOn="{StaticResource Tool}"><Setter Property="Background" Value="#C42B1C"/></Style>
<Style x:Key="ToolSmall" TargetType="Button" BasedOn="{StaticResource Tool}"><Setter Property="Padding" Value="8,2"/><Setter Property="Background" Value="#5A7FA6"/></Style>
<Style x:Key="Sep" TargetType="Border"><Setter Property="Width" Value="1"/><Setter Property="Background" Value="#CCCCCC"/><Setter Property="Margin" Value="4,2,10,8"/></Style>
'@

$script:MainXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="App-registraties Beheer" Width="1560" Height="960" MinWidth="1150" MinHeight="700"
        WindowStartupLocation="CenterScreen" Background="#F5F5F5" FontFamily="Segoe UI" FontSize="12">
  <Window.Resources>
{{STYLES}}
  </Window.Resources>
  <Grid>
    <Grid.RowDefinitions>
      <RowDefinition Height="70"/>
      <RowDefinition Height="*" MinHeight="400"/>
      <RowDefinition Height="5"/>
      <RowDefinition Height="150" MinHeight="60"/>
      <RowDefinition Height="30"/>
    </Grid.RowDefinitions>

    <Border Grid.Row="0" Background="#0078D4">
      <DockPanel Margin="16,0,12,0">
        <StackPanel x:Name="HeaderPanel" DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center">
          <TextBlock Text="Recent:" Foreground="White" VerticalAlignment="Center" Margin="0,0,6,0"/>
          <ComboBox x:Name="CmbRecent" Width="270" Height="26" DisplayMemberPath="Label"
                    ToolTip="Eerder gebruikte account + tenant. Kiezen vult de velden; daarna Inloggen."/>
          <Button x:Name="BtnRecentDel" Content="x" Style="{StaticResource BtnDark}" Padding="7,3" Margin="4,0,0,0" ToolTip="Gekozen regel uit de lijst 'Recent' verwijderen"/>
          <TextBlock Text="Account:" Foreground="White" VerticalAlignment="Center" Margin="14,0,6,0"/>
          <TextBox x:Name="TxtAdmin" Width="220" Height="26" VerticalContentAlignment="Center"
                   ToolTip="Wordt als hint in het inlogscherm gezet; je kiest altijd zelf het account."/>
          <TextBlock Text="Tenant (optioneel):" Foreground="White" VerticalAlignment="Center" Margin="12,0,6,0"/>
          <TextBox x:Name="TxtTenant" Width="170" Height="26" VerticalContentAlignment="Center"
                   ToolTip="Leeg = thuis-tenant van het account. Voor een klant via GDAP: domein (klant.onmicrosoft.com) of tenant-ID."/>
          <Button x:Name="BtnConnect" Content="Inloggen" Style="{StaticResource BtnDark}"/>
          <Button x:Name="BtnDisconnect" Content="Uitloggen" Style="{StaticResource BtnDark}" IsEnabled="False"/>
        </StackPanel>
        <StackPanel VerticalAlignment="Center">
          <TextBlock Text="App-registraties Beheer" Foreground="White" FontSize="20" FontWeight="SemiBold"/>
          <TextBlock x:Name="LblConn" Text="Niet verbonden" Foreground="#FFC864" Margin="1,1,0,0" TextTrimming="CharacterEllipsis"/>
        </StackPanel>
      </DockPanel>
    </Border>

    <TabControl x:Name="MainArea" Grid.Row="1" Margin="6,6,6,0" IsEnabled="False">

      <TabItem Header="App-registraties" Tag="apps">
        <DockPanel Margin="6">
          <WrapPanel DockPanel.Dock="Top">
            <Button x:Name="BtnRefresh" Content="Vernieuwen" Style="{StaticResource ToolGray}"/>
            <Border Style="{StaticResource Sep}"/>
            <Button x:Name="BtnNew" Content="Nieuwe app..." Style="{StaticResource ToolGreen}"/>
            <Button x:Name="BtnMailApp" Content="Mail-app (website, 1 mailbox)..." Style="{StaticResource ToolGreen}"
                    ToolTip="App die via Graph alleen mag mailen als een vaste mailbox: Mail.Send + beperking in Exchange + secret + herinnering"/>
            <Button x:Name="BtnImport" Content="Importeren..." Style="{StaticResource Tool}" ToolTip="App(s) uit een export (bijv. van een andere tenant) als nieuwe app aanmaken"/>
            <Button x:Name="BtnExport" Content="Exporteren..." Style="{StaticResource Tool}" ToolTip="Geselecteerde app(s) opslaan als JSON (zonder secrets/certificaten)"/>
            <Border Style="{StaticResource Sep}"/>
            <Button x:Name="BtnDelete" Content="Verwijderen" Style="{StaticResource ToolRed}"/>
          </WrapPanel>
          <DockPanel DockPanel.Dock="Top" Margin="0,0,0,6">
            <ComboBox x:Name="CmbAppFilter" DockPanel.Dock="Right" Width="270" Height="26" Margin="8,0,0,0"/>
            <TextBlock x:Name="LblCount" DockPanel.Dock="Right" VerticalAlignment="Center" Foreground="Gray" Margin="8,0,0,0"/>
            <TextBlock Text="Filter:" VerticalAlignment="Center" Margin="0,0,6,0"/>
            <TextBox x:Name="TxtFilter" Height="26" VerticalContentAlignment="Center" ToolTip="Zoekt in naam, app-ID en object-ID"/>
          </DockPanel>
          <Grid>
            <Grid.ColumnDefinitions><ColumnDefinition Width="5*" MinWidth="420"/><ColumnDefinition Width="5"/><ColumnDefinition Width="6*" MinWidth="560"/></Grid.ColumnDefinitions>
            <DataGrid x:Name="AppGrid">
              <DataGrid.Columns>
                <DataGridTextColumn Header="Naam"         Binding="{Binding Naam}"         Width="2*"  ElementStyle="{StaticResource CellText}"/>
                <DataGridTextColumn Header="App-ID"       Binding="{Binding AppId}"        Width="*"   ElementStyle="{StaticResource CellText}"/>
                <DataGridTextColumn Header="Doelgroep"    Binding="{Binding Doelgroep}"    Width="70"  ElementStyle="{StaticResource CellText}"/>
                <DataGridTextColumn Header="Aangemaakt"   Binding="{Binding Aangemaakt}"   Width="80"  ElementStyle="{StaticResource CellText}"/>
                <DataGridTextColumn Header="Sec / cert"   Binding="{Binding Geheimen}"     Width="70"  ElementStyle="{StaticResource CellText}"/>
                <DataGridTextColumn Header="Verloop"      Binding="{Binding Verloop}"      Width="1.4*" ElementStyle="{StaticResource CellStatus}"/>
                <DataGridTextColumn Header="Machtigingen" Binding="{Binding Machtigingen}" Width="100" ElementStyle="{StaticResource CellText}"/>
              </DataGrid.Columns>
            </DataGrid>
            <GridSplitter Grid.Column="1" HorizontalAlignment="Stretch" Background="Transparent"/>
            <DockPanel Grid.Column="2">
              <StackPanel DockPanel.Dock="Top" Margin="4,0,0,6">
                <TextBlock x:Name="LblAppTitle" Text="Selecteer een app-registratie" FontSize="16" FontWeight="SemiBold" TextTrimming="CharacterEllipsis"/>
                <TextBlock x:Name="LblAppSub" Foreground="Gray"/>
              </StackPanel>
              <TabControl x:Name="DetailTabs" IsEnabled="False">
                <TabItem Header="Algemeen" Tag="general">
                  <ScrollViewer VerticalScrollBarVisibility="Auto">
                    <StackPanel x:Name="DetailArea" Margin="8">
                      <Grid>
                        <Grid.ColumnDefinitions><ColumnDefinition Width="140"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                        <Grid.RowDefinitions>
                          <RowDefinition/><RowDefinition/><RowDefinition/><RowDefinition/><RowDefinition/>
                          <RowDefinition/><RowDefinition/><RowDefinition/><RowDefinition/><RowDefinition/>
                        </Grid.RowDefinitions>
                        <TextBlock Grid.Row="0" Text="Weergavenaam" Style="{StaticResource FieldLabel}"/>
                        <TextBox x:Name="TxtGName" Grid.Row="0" Grid.Column="1" Grid.ColumnSpan="2" Style="{StaticResource FieldBox}"/>
                        <TextBlock Grid.Row="1" Text="Beschrijving" Style="{StaticResource FieldLabel}"/>
                        <TextBox x:Name="TxtGDesc" Grid.Row="1" Grid.Column="1" Grid.ColumnSpan="2" Style="{StaticResource FieldBox}"/>
                        <TextBlock Grid.Row="2" Text="Notities" Style="{StaticResource FieldLabel}" VerticalAlignment="Top" Margin="0,4,8,6"/>
                        <TextBox x:Name="TxtGNotes" Grid.Row="2" Grid.Column="1" Grid.ColumnSpan="2" Height="60" AcceptsReturn="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" Margin="0,0,0,6" Padding="4,2"
                                 ToolTip="Bijv. waarvoor de app is, contactpersoon, ticketnummer"/>
                        <TextBlock Grid.Row="3" Text="Doelgroep" Style="{StaticResource FieldLabel}"/>
                        <ComboBox x:Name="CmbGAudience" Grid.Row="3" Grid.Column="1" Grid.ColumnSpan="2" Height="26" Margin="0,0,0,6" DisplayMemberPath="Label"/>
                        <TextBlock Grid.Row="4" Text="Groepsclaims in token" Style="{StaticResource FieldLabel}"/>
                        <ComboBox x:Name="CmbGGroups" Grid.Row="4" Grid.Column="1" Grid.ColumnSpan="2" Height="26" Margin="0,0,0,6" DisplayMemberPath="Label"/>
                        <TextBlock Grid.Row="5" Text="App-ID (client-ID)" Style="{StaticResource FieldLabel}"/>
                        <TextBox x:Name="TxtGAppId" Grid.Row="5" Grid.Column="1" Style="{StaticResource FieldBox}" IsReadOnly="True" FontFamily="Consolas" Background="#F7F7F7"/>
                        <Button x:Name="BtnCopyAppId" Grid.Row="5" Grid.Column="2" Content="Kopieren" Style="{StaticResource ToolSmall}" Margin="6,0,0,6"/>
                        <TextBlock Grid.Row="6" Text="Object-ID" Style="{StaticResource FieldLabel}"/>
                        <TextBox x:Name="TxtGObjId" Grid.Row="6" Grid.Column="1" Style="{StaticResource FieldBox}" IsReadOnly="True" FontFamily="Consolas" Background="#F7F7F7"/>
                        <Button x:Name="BtnCopyObjId" Grid.Row="6" Grid.Column="2" Content="Kopieren" Style="{StaticResource ToolSmall}" Margin="6,0,0,6"/>
                        <TextBlock Grid.Row="7" Text="Tenant-ID" Style="{StaticResource FieldLabel}"/>
                        <TextBox x:Name="TxtGTenant" Grid.Row="7" Grid.Column="1" Style="{StaticResource FieldBox}" IsReadOnly="True" FontFamily="Consolas" Background="#F7F7F7"/>
                        <Button x:Name="BtnCopyTenant" Grid.Row="7" Grid.Column="2" Content="Kopieren" Style="{StaticResource ToolSmall}" Margin="6,0,0,6"/>
                        <TextBlock Grid.Row="8" Text="Uitgever-domein" Style="{StaticResource FieldLabel}"/>
                        <TextBox x:Name="TxtGPub" Grid.Row="8" Grid.Column="1" Grid.ColumnSpan="2" Style="{StaticResource FieldBox}" IsReadOnly="True" Background="#F7F7F7"/>
                        <TextBlock Grid.Row="9" Text="Aangemaakt" Style="{StaticResource FieldLabel}"/>
                        <TextBox x:Name="TxtGCreated" Grid.Row="9" Grid.Column="1" Grid.ColumnSpan="2" Style="{StaticResource FieldBox}" IsReadOnly="True" Background="#F7F7F7"/>
                      </Grid>
                      <WrapPanel Margin="0,6,0,0">
                        <Button x:Name="BtnGSave" Content="Opslaan" Style="{StaticResource ToolGreen}"/>
                        <Button x:Name="BtnGAll" Content="Verbindingsgegevens kopieren" Style="{StaticResource Tool}" ToolTip="Tenant-ID + App-ID, handig voor scripts"/>
                        <Button x:Name="BtnGPortal" Content="Openen in portal" Style="{StaticResource ToolGray}"/>
                        <Button x:Name="BtnGConsentUrl" Content="Admin-consent-URL kopieren" Style="{StaticResource ToolGray}" ToolTip="Voor een beheerder van een andere organisatie (multitenant-app)"/>
                      </WrapPanel>
                    </StackPanel>
                  </ScrollViewer>
                </TabItem>

                <TabItem Header="Authenticatie" Tag="auth">
                  <ScrollViewer VerticalScrollBarVisibility="Auto">
                    <StackPanel Margin="8">
                      <TextBlock Style="{StaticResource Hint}" Text="Een redirect-URI per regel. Web en SPA vereisen https (behalve http://localhost)."/>
                      <GroupBox Header="Web">
                        <StackPanel>
                          <TextBox x:Name="TxtAWeb" Style="{StaticResource UriBox}"/>
                          <Grid>
                            <Grid.ColumnDefinitions><ColumnDefinition Width="160"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
                            <Grid.RowDefinitions><RowDefinition/><RowDefinition/></Grid.RowDefinitions>
                            <TextBlock Text="Front-channel logout-URL" Style="{StaticResource FieldLabel}"/>
                            <TextBox x:Name="TxtALogout" Grid.Column="1" Style="{StaticResource FieldBox}"/>
                            <TextBlock Grid.Row="1" Text="Startpagina-URL" Style="{StaticResource FieldLabel}"/>
                            <TextBox x:Name="TxtAHome" Grid.Row="1" Grid.Column="1" Style="{StaticResource FieldBox}"/>
                          </Grid>
                          <WrapPanel>
                            <CheckBox x:Name="ChkAIdTok" Content="ID-tokens (impliciete en hybride flows)" Margin="0,0,18,4"/>
                            <CheckBox x:Name="ChkAAccTok" Content="Access-tokens (impliciete flow, verouderd)" Margin="0,0,0,4"/>
                          </WrapPanel>
                        </StackPanel>
                      </GroupBox>
                      <GroupBox Header="Single-page application (SPA)">
                        <TextBox x:Name="TxtASpa" Style="{StaticResource UriBox}"/>
                      </GroupBox>
                      <GroupBox Header="Mobiel en desktop (public client)">
                        <StackPanel>
                          <TextBox x:Name="TxtAPub" Style="{StaticResource UriBox}"/>
                          <WrapPanel>
                            <TextBlock Text="Snel toevoegen:" VerticalAlignment="Center" Margin="0,0,8,6"/>
                            <Button x:Name="BtnAAddLocal" Content="http://localhost" Style="{StaticResource ToolSmall}" ToolTip="Voor MSAL / PowerShell-tools met systeembrowser"/>
                            <Button x:Name="BtnAAddNative" Content="nativeclient" Style="{StaticResource ToolSmall}" ToolTip="https://login.microsoftonline.com/common/oauth2/nativeclient"/>
                            <Button x:Name="BtnAAddMsal" Content="msal{app-id}://auth" Style="{StaticResource ToolSmall}"/>
                          </WrapPanel>
                          <CheckBox x:Name="ChkAPublic" Content="Public client flows toestaan (device code, ROPC, Windows-integrated)" Margin="0,4,0,0"/>
                        </StackPanel>
                      </GroupBox>
                      <WrapPanel><Button x:Name="BtnASave" Content="Opslaan" Style="{StaticResource ToolGreen}"/></WrapPanel>
                    </StackPanel>
                  </ScrollViewer>
                </TabItem>

                <TabItem Header="Geheimen &amp; certificaten" Tag="creds">
                  <DockPanel Margin="6">
                    <WrapPanel DockPanel.Dock="Top">
                      <Button x:Name="BtnCNewSecret" Content="Nieuw secret..." Style="{StaticResource ToolGreen}"/>
                      <Button x:Name="BtnCUpload" Content="Certificaat uploaden..." Style="{StaticResource Tool}"/>
                      <Button x:Name="BtnCSelf" Content="Zelfondertekend certificaat maken..." Style="{StaticResource Tool}"/>
                      <Button x:Name="BtnCFed" Content="Federated credential..." Style="{StaticResource Tool}"/>
                      <Border Style="{StaticResource Sep}"/>
                      <Button x:Name="BtnCDel" Content="Verwijderen" Style="{StaticResource ToolRed}"/>
                    </WrapPanel>
                    <DataGrid x:Name="CredGrid">
                      <DataGrid.Columns>
                        <DataGridTextColumn Header="Soort"  Binding="{Binding Soort}"  Width="85"  ElementStyle="{StaticResource CellText}"/>
                        <DataGridTextColumn Header="Naam"   Binding="{Binding Naam}"   Width="*"   ElementStyle="{StaticResource CellText}"/>
                        <DataGridTextColumn Header="Hint / thumbprint / subject" Binding="{Binding Hint}" Width="1.3*" ElementStyle="{StaticResource CellText}"/>
                        <DataGridTextColumn Header="Begin"  Binding="{Binding Begin}"  Width="80"  ElementStyle="{StaticResource CellText}"/>
                        <DataGridTextColumn Header="Einde"  Binding="{Binding Einde}"  Width="80"  ElementStyle="{StaticResource CellText}"/>
                        <DataGridTextColumn Header="Dagen"  Binding="{Binding Dagen}"  Width="50"  ElementStyle="{StaticResource CellText}"/>
                        <DataGridTextColumn Header="Status" Binding="{Binding Status}" Width="120" ElementStyle="{StaticResource CellStatus}"/>
                      </DataGrid.Columns>
                    </DataGrid>
                  </DockPanel>
                </TabItem>

                <TabItem Header="API-machtigingen" Tag="perms">
                  <DockPanel Margin="6">
                    <WrapPanel DockPanel.Dock="Top">
                      <Button x:Name="BtnPAdd" Content="Toevoegen..." Style="{StaticResource ToolGreen}"/>
                      <Button x:Name="BtnPSet" Content="Machtigingenset..." Style="{StaticResource ToolGreen}"/>
                      <Button x:Name="BtnPDel" Content="Verwijderen" Style="{StaticResource ToolRed}"/>
                      <Border Style="{StaticResource Sep}"/>
                      <Button x:Name="BtnPConsent" Content="Admin consent verlenen" Style="{StaticResource Tool}"/>
                      <Button x:Name="BtnPRevoke" Content="Consent intrekken" Style="{StaticResource ToolGray}"/>
                      <Border Style="{StaticResource Sep}"/>
                      <Button x:Name="BtnPSaveSet" Content="Opslaan als set..." Style="{StaticResource ToolGray}"/>
                      <Button x:Name="BtnPReload" Content="Vernieuwen" Style="{StaticResource ToolGray}"/>
                      <Border Style="{StaticResource Sep}"/>
                      <Button x:Name="BtnPMailScope" Content="Beperken tot mailbox (Exchange)..." Style="{StaticResource Tool}"/>
                      <Button x:Name="BtnPExoCheck" Content="Exchange-toegang controleren..." Style="{StaticResource ToolGray}"/>
                    </WrapPanel>
                    <TextBlock x:Name="LblPInfo" DockPanel.Dock="Top" Style="{StaticResource Hint}" Margin="0,0,0,4"/>
                    <DataGrid x:Name="PermGrid">
                      <DataGrid.Columns>
                        <DataGridTextColumn Header="API"          Binding="{Binding API}"          Width="*"   ElementStyle="{StaticResource CellText}"/>
                        <DataGridTextColumn Header="Machtiging"   Binding="{Binding Machtiging}"   Width="1.3*" ElementStyle="{StaticResource CellText}"/>
                        <DataGridTextColumn Header="Type"         Binding="{Binding Type}"         Width="85"  ElementStyle="{StaticResource CellText}"/>
                        <DataGridTextColumn Header="Omschrijving" Binding="{Binding Omschrijving}" Width="1.5*" ElementStyle="{StaticResource CellText}"/>
                        <DataGridTextColumn Header="Admin"        Binding="{Binding Admin}"        Width="50"  ElementStyle="{StaticResource CellText}"/>
                        <DataGridTextColumn Header="Consent"      Binding="{Binding Consent}"      Width="150" ElementStyle="{StaticResource CellStatus}"/>
                      </DataGrid.Columns>
                    </DataGrid>
                  </DockPanel>
                </TabItem>

                <TabItem Header="API &amp; rollen" Tag="expose">
                  <ScrollViewer VerticalScrollBarVisibility="Auto">
                    <StackPanel Margin="8">
                      <GroupBox Header="Application ID URI (een per regel)">
                        <StackPanel>
                          <TextBox x:Name="TxtXUri" Style="{StaticResource UriBox}" Height="46"/>
                          <WrapPanel>
                            <Button x:Name="BtnXUriDefault" Content="Standaard (api://app-id)" Style="{StaticResource ToolSmall}"/>
                            <Button x:Name="BtnXUriSave" Content="Opslaan" Style="{StaticResource ToolGreen}"/>
                          </WrapPanel>
                        </StackPanel>
                      </GroupBox>
                      <GroupBox Header="Scopes die deze API aanbiedt (gedelegeerd)">
                        <StackPanel>
                          <WrapPanel>
                            <Button x:Name="BtnXScopeNew" Content="Scope toevoegen..." Style="{StaticResource ToolGreen}"/>
                            <Button x:Name="BtnXScopeToggle" Content="Aan/uit" Style="{StaticResource Tool}"/>
                            <Button x:Name="BtnXScopeDel" Content="Verwijderen" Style="{StaticResource ToolRed}"/>
                          </WrapPanel>
                          <DataGrid x:Name="ScopeGrid" Height="150">
                            <DataGrid.Columns>
                              <DataGridTextColumn Header="Waarde"   Binding="{Binding Waarde}"  Width="*"   ElementStyle="{StaticResource CellText}"/>
                              <DataGridTextColumn Header="Naam"     Binding="{Binding Naam}"    Width="1.4*" ElementStyle="{StaticResource CellText}"/>
                              <DataGridTextColumn Header="Consent door" Binding="{Binding Consent}" Width="150" ElementStyle="{StaticResource CellText}"/>
                              <DataGridTextColumn Header="Actief"   Binding="{Binding Actief}"  Width="55"  ElementStyle="{StaticResource CellText}"/>
                            </DataGrid.Columns>
                          </DataGrid>
                        </StackPanel>
                      </GroupBox>
                      <GroupBox Header="App-rollen">
                        <StackPanel>
                          <WrapPanel>
                            <Button x:Name="BtnXRoleNew" Content="App-rol toevoegen..." Style="{StaticResource ToolGreen}"/>
                            <Button x:Name="BtnXRoleToggle" Content="Aan/uit" Style="{StaticResource Tool}"/>
                            <Button x:Name="BtnXRoleDel" Content="Verwijderen" Style="{StaticResource ToolRed}"/>
                          </WrapPanel>
                          <DataGrid x:Name="RoleGrid" Height="150">
                            <DataGrid.Columns>
                              <DataGridTextColumn Header="Waarde" Binding="{Binding Waarde}" Width="*"   ElementStyle="{StaticResource CellText}"/>
                              <DataGridTextColumn Header="Naam"   Binding="{Binding Naam}"   Width="1.2*" ElementStyle="{StaticResource CellText}"/>
                              <DataGridTextColumn Header="Voor"   Binding="{Binding Voor}"   Width="160" ElementStyle="{StaticResource CellText}"/>
                              <DataGridTextColumn Header="Actief" Binding="{Binding Actief}" Width="55"  ElementStyle="{StaticResource CellText}"/>
                            </DataGrid.Columns>
                          </DataGrid>
                        </StackPanel>
                      </GroupBox>
                    </StackPanel>
                  </ScrollViewer>
                </TabItem>

                <TabItem Header="Eigenaren" Tag="owners">
                  <DockPanel Margin="6">
                    <WrapPanel DockPanel.Dock="Top">
                      <Button x:Name="BtnOAdd" Content="Toevoegen..." Style="{StaticResource ToolGreen}"/>
                      <Button x:Name="BtnOAddMe" Content="Mijzelf toevoegen" Style="{StaticResource Tool}"/>
                      <Button x:Name="BtnODel" Content="Verwijderen" Style="{StaticResource ToolRed}"/>
                    </WrapPanel>
                    <TextBlock x:Name="LblOInfo" DockPanel.Dock="Top" Style="{StaticResource Hint}"/>
                    <DataGrid x:Name="OwnerGrid">
                      <DataGrid.Columns>
                        <DataGridTextColumn Header="Naam"    Binding="{Binding Naam}"    Width="*"   ElementStyle="{StaticResource CellText}"/>
                        <DataGridTextColumn Header="Account" Binding="{Binding Account}" Width="1.3*" ElementStyle="{StaticResource CellText}"/>
                        <DataGridTextColumn Header="Type"    Binding="{Binding Type}"    Width="120" ElementStyle="{StaticResource CellText}"/>
                      </DataGrid.Columns>
                    </DataGrid>
                  </DockPanel>
                </TabItem>

                <TabItem Header="Enterprise app" Tag="ent">
                  <DockPanel Margin="6">
                    <StackPanel DockPanel.Dock="Top">
                      <TextBlock x:Name="LblEStatus" TextWrapping="Wrap" Margin="0,0,0,6"/>
                      <WrapPanel><Button x:Name="BtnECreate" Content="Enterprise app aanmaken" Style="{StaticResource ToolGreen}" Visibility="Collapsed"/></WrapPanel>
                    </StackPanel>
                    <DockPanel x:Name="PnlE">
                      <GroupBox DockPanel.Dock="Top" Header="Eigenschappen">
                        <StackPanel>
                          <CheckBox x:Name="ChkEEnabled" Content="Ingeschakeld: gebruikers kunnen zich aanmelden" Margin="0,0,0,6"/>
                          <CheckBox x:Name="ChkEReq" Content="Toewijzing vereist (alleen toegewezen gebruikers/groepen krijgen toegang)" Margin="0,0,0,6"/>
                          <CheckBox x:Name="ChkEVisible" Content="Zichtbaar voor gebruikers (Mijn apps)" Margin="0,0,0,6"/>
                          <WrapPanel>
                            <Button x:Name="BtnESave" Content="Opslaan" Style="{StaticResource ToolGreen}"/>
                            <Button x:Name="BtnEPortal" Content="Openen in portal" Style="{StaticResource ToolGray}"/>
                          </WrapPanel>
                        </StackPanel>
                      </GroupBox>
                      <GroupBox Header="Toegewezen gebruikers en groepen">
                        <DockPanel>
                          <WrapPanel DockPanel.Dock="Top">
                            <Button x:Name="BtnEAsgAdd" Content="Toewijzen..." Style="{StaticResource ToolGreen}"/>
                            <Button x:Name="BtnEAsgDel" Content="Verwijderen" Style="{StaticResource ToolRed}"/>
                          </WrapPanel>
                          <DataGrid x:Name="EAsgGrid" MinHeight="120">
                            <DataGrid.Columns>
                              <DataGridTextColumn Header="Naam"  Binding="{Binding Naam}"  Width="*"   ElementStyle="{StaticResource CellText}"/>
                              <DataGridTextColumn Header="Type"  Binding="{Binding Type}"  Width="80"  ElementStyle="{StaticResource CellText}"/>
                              <DataGridTextColumn Header="Rol"   Binding="{Binding Rol}"   Width="*"   ElementStyle="{StaticResource CellText}"/>
                              <DataGridTextColumn Header="Sinds" Binding="{Binding Sinds}" Width="85"  ElementStyle="{StaticResource CellText}"/>
                            </DataGrid.Columns>
                          </DataGrid>
                        </DockPanel>
                      </GroupBox>
                    </DockPanel>
                  </DockPanel>
                </TabItem>

                <TabItem Header="JSON" Tag="json">
                  <DockPanel Margin="6">
                    <WrapPanel DockPanel.Dock="Top">
                      <Button x:Name="BtnJSave" Content="Wijzigingen opslaan" Style="{StaticResource ToolGreen}"/>
                      <Button x:Name="BtnJReset" Content="Terugzetten" Style="{StaticResource ToolGray}"/>
                      <TextBlock Style="{StaticResource Hint}" VerticalAlignment="Center" Margin="6,0,0,6"
                                 Text="Alleen gewijzigde velden worden opgeslagen; secrets, certificaten en ID's zijn alleen-lezen."/>
                    </WrapPanel>
                    <TextBox x:Name="TxtJson" AcceptsReturn="True" AcceptsTab="True" FontFamily="Consolas" FontSize="12"
                             VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto"/>
                  </DockPanel>
                </TabItem>
              </TabControl>
            </DockPanel>
          </Grid>
        </DockPanel>
      </TabItem>

      <TabItem Header="Verloop secrets / certificaten" Tag="expiry">
        <DockPanel Margin="6">
          <WrapPanel DockPanel.Dock="Top">
            <Button x:Name="BtnExpRenew" Content="Geselecteerde secrets vernieuwen..." Style="{StaticResource ToolGreen}"/>
            <Button x:Name="BtnExpOpen" Content="App openen" Style="{StaticResource Tool}"/>
            <Button x:Name="BtnExpCsv" Content="Exporteren (CSV)" Style="{StaticResource ToolGray}"/>
          </WrapPanel>
          <DockPanel DockPanel.Dock="Top" Margin="0,0,0,6">
            <ComboBox x:Name="CmbExpDays" DockPanel.Dock="Right" Width="200" Height="26" Margin="8,0,0,0"/>
            <TextBlock x:Name="LblExpCount" DockPanel.Dock="Right" VerticalAlignment="Center" Foreground="Gray" Margin="8,0,0,0"/>
            <TextBlock Text="Filter:" VerticalAlignment="Center" Margin="0,0,6,0"/>
            <TextBox x:Name="TxtExpFilter" Height="26" VerticalContentAlignment="Center"/>
          </DockPanel>
          <DataGrid x:Name="ExpGrid">
            <DataGrid.Columns>
              <DataGridTextColumn Header="App"    Binding="{Binding App}"    Width="1.5*" ElementStyle="{StaticResource CellText}"/>
              <DataGridTextColumn Header="Soort"  Binding="{Binding Soort}"  Width="85"  ElementStyle="{StaticResource CellText}"/>
              <DataGridTextColumn Header="Naam"   Binding="{Binding Naam}"   Width="*"   ElementStyle="{StaticResource CellText}"/>
              <DataGridTextColumn Header="Hint / thumbprint" Binding="{Binding Hint}" Width="*" ElementStyle="{StaticResource CellText}"/>
              <DataGridTextColumn Header="Einde"  Binding="{Binding Einde}"  Width="85"  ElementStyle="{StaticResource CellText}"/>
              <DataGridTextColumn Header="Dagen"  Binding="{Binding Dagen}"  Width="55"  ElementStyle="{StaticResource CellText}"/>
              <DataGridTextColumn Header="Status" Binding="{Binding Status}" Width="130" ElementStyle="{StaticResource CellStatus}"/>
              <DataGridTextColumn Header="App-ID" Binding="{Binding AppId}"  Width="260" ElementStyle="{StaticResource CellText}"/>
            </DataGrid.Columns>
          </DataGrid>
        </DockPanel>
      </TabItem>

      <TabItem Header="Machtigingen-overzicht" Tag="permov">
        <DockPanel Margin="6">
          <WrapPanel DockPanel.Dock="Top">
            <Button x:Name="BtnPOReload" Content="Vernieuwen" Style="{StaticResource ToolGray}"/>
            <Button x:Name="BtnPOOpen" Content="App openen" Style="{StaticResource Tool}"/>
            <Button x:Name="BtnPOCsv" Content="Exporteren (CSV)" Style="{StaticResource ToolGray}"/>
          </WrapPanel>
          <DockPanel DockPanel.Dock="Top" Margin="0,0,0,6">
            <ComboBox x:Name="CmbPOType" DockPanel.Dock="Right" Width="180" Height="26" Margin="8,0,0,0"/>
            <TextBlock x:Name="LblPOCount" DockPanel.Dock="Right" VerticalAlignment="Center" Foreground="Gray" Margin="8,0,0,0"/>
            <TextBlock Text="Filter:" VerticalAlignment="Center" Margin="0,0,6,0"/>
            <TextBox x:Name="TxtPOFilter" Height="26" VerticalContentAlignment="Center" ToolTip="Zoekt in app, API en machtiging (bijv. Mail.Send)"/>
          </DockPanel>
          <TextBlock DockPanel.Dock="Top" Style="{StaticResource Hint}" Text="Aangevraagde machtigingen van alle app-registraties. 'Hoog' markeert brede toepassingsrechten (ReadWrite.All, FullControl, rolbeheer, Exchange.ManageAsApp). Consent-status zie je per app op het tabblad API-machtigingen."/>
          <DataGrid x:Name="POGrid">
            <DataGrid.Columns>
              <DataGridTextColumn Header="App"          Binding="{Binding App}"          Width="1.3*" ElementStyle="{StaticResource CellText}"/>
              <DataGridTextColumn Header="API"          Binding="{Binding API}"          Width="*"   ElementStyle="{StaticResource CellText}"/>
              <DataGridTextColumn Header="Machtiging"   Binding="{Binding Machtiging}"   Width="1.3*" ElementStyle="{StaticResource CellText}"/>
              <DataGridTextColumn Header="Type"         Binding="{Binding Type}"         Width="85"  ElementStyle="{StaticResource CellText}"/>
              <DataGridTextColumn Header="Hoog"         Binding="{Binding Hoog}"         Width="45"  ElementStyle="{StaticResource CellText}"/>
              <DataGridTextColumn Header="Omschrijving" Binding="{Binding Omschrijving}" Width="1.5*" ElementStyle="{StaticResource CellText}"/>
            </DataGrid.Columns>
          </DataGrid>
        </DockPanel>
      </TabItem>

      <TabItem Header="Verwijderde apps" Tag="deleted">
        <DockPanel Margin="6">
          <WrapPanel DockPanel.Dock="Top">
            <Button x:Name="BtnDelReload" Content="Vernieuwen" Style="{StaticResource ToolGray}"/>
            <Button x:Name="BtnDelRestore" Content="Herstellen" Style="{StaticResource ToolGreen}"/>
            <Button x:Name="BtnDelPurge" Content="Definitief verwijderen..." Style="{StaticResource ToolRed}"/>
            <Button x:Name="BtnBackupDir" Content="Map met back-ups openen" Style="{StaticResource ToolGray}"/>
          </WrapPanel>
          <TextBlock DockPanel.Dock="Top" Style="{StaticResource Hint}" Text="Verwijderde app-registraties blijven 30 dagen herstelbaar. Daarnaast maakt deze tool voor elke wijziging een JSON-back-up op deze pc; die kun je via Importeren opnieuw aanmaken."/>
          <DataGrid x:Name="DelGrid">
            <DataGrid.Columns>
              <DataGridTextColumn Header="Naam"                   Binding="{Binding Naam}"       Width="*"   ElementStyle="{StaticResource CellText}"/>
              <DataGridTextColumn Header="App-ID"                 Binding="{Binding AppId}"      Width="280" ElementStyle="{StaticResource CellText}"/>
              <DataGridTextColumn Header="Verwijderd op"          Binding="{Binding Verwijderd}" Width="120" ElementStyle="{StaticResource CellText}"/>
              <DataGridTextColumn Header="Definitief weg rond"    Binding="{Binding Definitief}" Width="130" ElementStyle="{StaticResource CellText}"/>
            </DataGrid.Columns>
          </DataGrid>
        </DockPanel>
      </TabItem>
    </TabControl>

    <GridSplitter Grid.Row="2" HorizontalAlignment="Stretch" Background="#3C3C3C" ResizeDirection="Rows"/>

    <DockPanel Grid.Row="3" Background="#1E1E1E">
      <Border DockPanel.Dock="Top" Background="#2D2D2D" Height="30">
        <DockPanel>
          <Button x:Name="BtnClearLog" DockPanel.Dock="Right" Content="Leegmaken" Style="{StaticResource BtnLog}"/>
          <TextBlock Text="  Log" Foreground="#B4B4B4" FontWeight="SemiBold" VerticalAlignment="Center"/>
        </DockPanel>
      </Border>
      <RichTextBox x:Name="LogBox" IsReadOnly="True" Background="#141414" Foreground="#C8C8C8" BorderThickness="0"
                   FontFamily="Consolas" FontSize="12" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto">
        <FlowDocument PageWidth="5000">
          <Paragraph x:Name="LogPara" Margin="4,2"/>
        </FlowDocument>
      </RichTextBox>
    </DockPanel>

    <Border x:Name="StatusBar" Grid.Row="4" Background="#0078D4">
      <DockPanel>
        <Button x:Name="BtnStop" DockPanel.Dock="Right" Content="Stoppen" Style="{StaticResource BtnRed}" Padding="14,2" Margin="0,3,8,3" Visibility="Collapsed"/>
        <TextBlock x:Name="LblStatus" Foreground="White" VerticalAlignment="Center" Margin="12,0" Text="Welkom - kies het account voor deze klant en log in"/>
      </DockPanel>
    </Border>
  </Grid>
</Window>
'@

#endregion


#region --- Hoofdvenster ---

function Clear-TenantData {
    $script:Apps = @()
    $script:Current = $null
    $script:CurrentSp = $null
    $script:SpLoaded = $false
    $script:ResCache = @{}
    $script:PermGrants = @()
    $script:PermOvRows = @()
    $script:PermOvStale = $true
    $script:DeletedStale = $true
    $script:MeId = $null
    foreach ($g in $script:AppGrid, $script:CredGrid, $script:PermGrid, $script:ScopeGrid, $script:RoleGrid, $script:OwnerGrid, $script:EAsgGrid, $script:ExpGrid, $script:POGrid, $script:DelGrid) { $g.ItemsSource = $null }
    $script:TxtJson.Text = ''
    $script:DetailTabs.IsEnabled = $false
    $script:LblAppTitle.Text = 'Selecteer een app-registratie'
    $script:LblAppSub.Text = ''
}

function Invoke-Connect {
    $tenant = $script:TxtTenant.Text.Trim()
    $hint = $script:TxtAdmin.Text.Trim()
    if ($script:Connected) { Disconnect-All }
    Disconnect-Exo
    Clear-TenantData
    $script:MainArea.IsEnabled = $false
    $script:LblConn.Text = 'Inloggen...'
    $script:LblConn.Foreground = New-Brush "#FFC864"
    Set-Status "Inloggen - kies in de browser het account voor deze klant..."
    $script:HeaderPanel.IsEnabled = $false
    $script:Window.WindowState = 'Minimized'
    $upn = $null
    try { $upn = Connect-ToGraph -Tenant $tenant -LoginHint $hint }
    catch {
        $script:Window.WindowState = 'Normal'
        Show-Msg "Inloggen mislukt:`n$_" "Inloggen" "OK" "Error" | Out-Null
        Set-Status "Inloggen mislukt" "error"
    }
    finally {
        $script:Window.WindowState = 'Normal'
        [void]$script:Window.Activate()
        $script:HeaderPanel.IsEnabled = $true
    }
    if (-not $upn) { $script:LblConn.Text = 'Niet verbonden'; return }
    $ctx = Get-MgContext
    $script:TenantId = [string]$ctx.TenantId
    if (-not $script:TenantId -and $script:Auth) { $script:TenantId = [string]$script:Auth.Account.HomeAccountId.TenantId }
    $script:Connected = $true
    $script:OrgName = ''
    try {
        # Bij GDAP is dit de klant-tenant, niet de thuis-tenant van het account
        $o = (Invoke-Graph "$($script:GraphRoot)/organization?`$select=displayName,id" -Quiet).value[0]
        $script:OrgName = [string]$o.displayName
        if ($o.id) { $script:TenantId = [string]$o.id }
    }
    catch { }
    if (-not $script:OrgName) { $script:OrgName = $script:TenantId }
    try { $script:MeId = [string](Invoke-Graph "$($script:GraphRoot)/me?`$select=id" -Quiet).id } catch { $script:MeId = $null }
    $script:TxtAdmin.Text = $upn
    Add-History -Upn $upn -Tenant $tenant -Org $script:OrgName -TenantId $script:TenantId
    $script:LblConn.Text = "$upn  @  $($script:OrgName)"
    $script:LblConn.ToolTip = "Account: $upn`nTenant: $($script:OrgName) ($($script:TenantId))"
    $script:LblConn.Foreground = New-Brush "#90EE90"
    $script:Window.Title = "App-registraties Beheer - $($script:OrgName)"
    $script:BtnConnect.Content = 'Ander account / opnieuw'
    $script:BtnDisconnect.IsEnabled = $true
    $script:MainArea.IsEnabled = $true
    Write-Log "Ingelogd als $upn - tenant $($script:OrgName) ($($script:TenantId))" "success"
    if ($script:Auth) {
        $missing = @($script:GraphScopes | Where-Object { $script:Auth.Scopes -notcontains $_ })
        if ($missing.Count) { Write-Log "LET OP: niet toegekend (admin consent voor Graph Command Line Tools nodig?): $($missing -join ', ')" "warning" }
    }
    Update-AllData
}

function New-MainWindow {
    $script:Window = ConvertFrom-Xaml $script:MainXaml.Replace('{{STYLES}}', $script:StylesXaml)
    $names = @(
        'HeaderPanel', 'CmbRecent', 'BtnRecentDel', 'TxtAdmin', 'TxtTenant', 'LblConn', 'BtnConnect', 'BtnDisconnect', 'MainArea',
        'BtnRefresh', 'BtnNew', 'BtnMailApp', 'BtnPMailScope', 'BtnPExoCheck', 'BtnImport', 'BtnExport', 'BtnDelete', 'CmbAppFilter', 'LblCount', 'TxtFilter', 'AppGrid',
        'LblAppTitle', 'LblAppSub', 'DetailTabs', 'DetailArea',
        'TxtGName', 'TxtGDesc', 'TxtGNotes', 'CmbGAudience', 'CmbGGroups', 'TxtGAppId', 'BtnCopyAppId', 'TxtGObjId', 'BtnCopyObjId',
        'TxtGTenant', 'BtnCopyTenant', 'TxtGPub', 'TxtGCreated', 'BtnGSave', 'BtnGAll', 'BtnGPortal', 'BtnGConsentUrl',
        'TxtAWeb', 'TxtALogout', 'TxtAHome', 'ChkAIdTok', 'ChkAAccTok', 'TxtASpa', 'TxtAPub', 'BtnAAddLocal', 'BtnAAddNative', 'BtnAAddMsal', 'ChkAPublic', 'BtnASave',
        'BtnCNewSecret', 'BtnCUpload', 'BtnCSelf', 'BtnCFed', 'BtnCDel', 'CredGrid',
        'BtnPAdd', 'BtnPSet', 'BtnPDel', 'BtnPConsent', 'BtnPRevoke', 'BtnPSaveSet', 'BtnPReload', 'LblPInfo', 'PermGrid',
        'TxtXUri', 'BtnXUriDefault', 'BtnXUriSave', 'BtnXScopeNew', 'BtnXScopeToggle', 'BtnXScopeDel', 'ScopeGrid',
        'BtnXRoleNew', 'BtnXRoleToggle', 'BtnXRoleDel', 'RoleGrid',
        'BtnOAdd', 'BtnOAddMe', 'BtnODel', 'LblOInfo', 'OwnerGrid',
        'LblEStatus', 'BtnECreate', 'PnlE', 'ChkEEnabled', 'ChkEReq', 'ChkEVisible', 'BtnESave', 'BtnEPortal', 'BtnEAsgAdd', 'BtnEAsgDel', 'EAsgGrid',
        'BtnJSave', 'BtnJReset', 'TxtJson',
        'BtnExpRenew', 'BtnExpOpen', 'BtnExpCsv', 'CmbExpDays', 'LblExpCount', 'TxtExpFilter', 'ExpGrid',
        'BtnPOReload', 'BtnPOOpen', 'BtnPOCsv', 'CmbPOType', 'LblPOCount', 'TxtPOFilter', 'POGrid',
        'BtnDelReload', 'BtnDelRestore', 'BtnDelPurge', 'BtnBackupDir', 'DelGrid',
        'BtnClearLog', 'LogBox', 'LogPara', 'StatusBar', 'LblStatus', 'BtnStop'
    )
    foreach ($n in $names) {
        $ctl = $script:Window.FindName($n)
        if ($null -eq $ctl) { throw "XAML-element '$n' niet gevonden" }
        Set-Variable -Scope Script -Name $n -Value $ctl
    }
    # DetailArea is alleen het Algemeen-paneel; het hele detailgedeelte is DetailTabs
    $script:DetailArea = $script:DetailTabs

    $s = Get-Settings
    $script:TxtAdmin.Text = [string]$s.LastAdmin
    $script:TxtTenant.Text = [string]$s.LastTenant
    Update-RecentCombo
    $script:CmbAppFilter.ItemsSource = @('Alle apps', 'Verlopen of verloopt binnen 30 dagen', 'Met toepassingsmachtigingen', 'Zonder geheimen of certificaten', 'Multitenant / persoonlijke accounts')
    $script:CmbAppFilter.SelectedIndex = 0
    $script:CmbExpDays.ItemsSource = @('Alles', 'Alleen verlopen', 'Verlopen of binnen 30 dagen', 'Verlopen of binnen 60 dagen', 'Verlopen of binnen 90 dagen')
    $script:CmbExpDays.SelectedIndex = 0
    $script:CmbPOType.ItemsSource = @('Alle typen', 'Alleen toepassing', 'Alleen gedelegeerd', 'Alleen hoge rechten')
    $script:CmbPOType.SelectedIndex = 0

    # --- Verbinden ---
    $script:CmbRecent.Add_SelectionChanged({
        $it = $script:CmbRecent.SelectedItem
        if ($it) { $script:TxtAdmin.Text = $it.Upn; $script:TxtTenant.Text = $it.Tenant }
    })
    $script:BtnRecentDel.Add_Click({
        $it = $script:CmbRecent.SelectedItem
        if (-not $it) { return }
        $st = Get-Settings
        $st.History = @($st.History | Where-Object { -not ([string]$_.upn -eq $it.Upn -and [string]$_.tenant -eq $it.Tenant) })
        Save-Settings
        Update-RecentCombo
    })
    $script:BtnConnect.Add_Click({ Invoke-Connect })
    $script:TxtTenant.Add_KeyDown({ if ($_.Key -eq 'Return') { Invoke-Connect } })
    $script:BtnDisconnect.Add_Click({
        Disconnect-All
        Disconnect-Exo
        Clear-TenantData
        $script:MainArea.IsEnabled = $false
        $script:BtnDisconnect.IsEnabled = $false
        $script:BtnConnect.Content = 'Inloggen'
        $script:LblConn.Text = 'Niet verbonden'
        $script:LblConn.Foreground = New-Brush "#FFC864"
        $script:Window.Title = 'App-registraties Beheer'
        Write-Log "Uitgelogd" "info"
        Set-Status "Uitgelogd - kies het account voor de volgende klant en log in"
    })

    # --- App-lijst ---
    $script:BtnRefresh.Add_Click({ Update-AllData })
    $script:TxtFilter.Add_TextChanged({ if ($script:Connected) { Update-AppGrid } })
    $script:CmbAppFilter.Add_SelectionChanged({ if ($script:Connected) { Update-AppGrid } })
    $script:AppGrid.Add_SelectionChanged({ if (-not $script:SuppressSel) { Show-AppDetail } })
    $script:BtnNew.Add_Click({ Invoke-NewApp })
    $script:BtnMailApp.Add_Click({ Invoke-MailAppWizard })
    $script:BtnPMailScope.Add_Click({ Invoke-MailAppWizard })
    $script:BtnPExoCheck.Add_Click({ Invoke-ExoCheck })
    $script:BtnImport.Add_Click({ Import-Apps })
    $script:BtnExport.Add_Click({ Export-Apps })
    $script:BtnDelete.Add_Click({ Remove-Apps })
    $script:DetailTabs.Add_SelectionChanged({ if ($_.OriginalSource -eq $script:DetailTabs) { Invoke-DetailTab } })
    $script:MainArea.Add_SelectionChanged({ if ($_.OriginalSource -eq $script:MainArea) { Invoke-MainTab } })

    # --- Algemeen ---
    $script:BtnGSave.Add_Click({ Save-General })
    $script:BtnCopyAppId.Add_Click({ Set-Clip $script:TxtGAppId.Text 'App-ID' })
    $script:BtnCopyObjId.Add_Click({ Set-Clip $script:TxtGObjId.Text 'Object-ID' })
    $script:BtnCopyTenant.Add_Click({ Set-Clip $script:TxtGTenant.Text 'Tenant-ID' })
    $script:BtnGAll.Add_Click({ Set-Clip "Tenant: $($script:OrgName)`r`nTenant-ID: $($script:TenantId)`r`nApp: $($script:Current.displayName)`r`nApp-ID (client-ID): $($script:Current.appId)" 'Verbindingsgegevens' })
    $script:BtnGPortal.Add_Click({ Open-Portal })
    $script:BtnGConsentUrl.Add_Click({ Copy-ConsentUrl })

    # --- Authenticatie ---
    $script:BtnASave.Add_Click({ Save-Auth })
    $script:BtnAAddLocal.Add_Click({ Add-AuthLine $script:TxtAPub 'http://localhost' })
    $script:BtnAAddNative.Add_Click({ Add-AuthLine $script:TxtAPub 'https://login.microsoftonline.com/common/oauth2/nativeclient' })
    $script:BtnAAddMsal.Add_Click({ Add-AuthLine $script:TxtAPub "msal$($script:Current.appId)://auth" })

    # --- Geheimen ---
    $script:BtnCNewSecret.Add_Click({ Invoke-NewSecret })
    $script:BtnCUpload.Add_Click({ Invoke-UploadCert })
    $script:BtnCSelf.Add_Click({ Invoke-SelfSignedCert })
    $script:BtnCFed.Add_Click({ Invoke-NewFederated })
    $script:BtnCDel.Add_Click({ Remove-Creds })

    # --- Machtigingen ---
    $script:BtnPAdd.Add_Click({ Invoke-AddPerms })
    $script:BtnPSet.Add_Click({ Invoke-ApplySet })
    $script:BtnPDel.Add_Click({ Remove-Perms })
    $script:BtnPConsent.Add_Click({ Grant-AdminConsent })
    $script:BtnPRevoke.Add_Click({ Invoke-RevokeConsent })
    $script:BtnPSaveSet.Add_Click({ Save-PermSet })
    $script:BtnPReload.Add_Click({ $script:SpLoaded = $false; Show-Perms })

    # --- API & rollen ---
    $script:BtnXUriDefault.Add_Click({ Add-AuthLine $script:TxtXUri "api://$($script:Current.appId)" })
    $script:BtnXUriSave.Add_Click({ Save-IdentifierUris })
    $script:BtnXScopeNew.Add_Click({ New-Scope })
    $script:BtnXScopeToggle.Add_Click({ Set-ScopeState })
    $script:BtnXScopeDel.Add_Click({ Set-ScopeState -Delete })
    $script:BtnXRoleNew.Add_Click({ New-AppRole })
    $script:BtnXRoleToggle.Add_Click({ Set-RoleState })
    $script:BtnXRoleDel.Add_Click({ Set-RoleState -Delete })

    # --- Eigenaren ---
    $script:BtnOAdd.Add_Click({ Add-Owners })
    $script:BtnOAddMe.Add_Click({ Add-Owners -Me })
    $script:BtnODel.Add_Click({ Remove-Owners })

    # --- Enterprise app ---
    $script:BtnECreate.Add_Click({ Invoke-Safe -Busy 'Enterprise app aanmaken...' -Fail 'Aanmaken mislukt' -Action { [void](New-AppSp); Show-Enterprise } })
    $script:BtnESave.Add_Click({ Save-Enterprise })
    $script:BtnEPortal.Add_Click({ Open-Portal -Enterprise })
    $script:BtnEAsgAdd.Add_Click({ Add-EntAssignment })
    $script:BtnEAsgDel.Add_Click({ Remove-EntAssignment })

    # --- JSON ---
    $script:BtnJSave.Add_Click({ Save-Json })
    $script:BtnJReset.Add_Click({ Show-Json })

    # --- Verloop ---
    $script:TxtExpFilter.Add_TextChanged({ if ($script:Connected) { Update-ExpiryGrid } })
    $script:CmbExpDays.Add_SelectionChanged({ if ($script:Connected) { Update-ExpiryGrid } })
    $script:BtnExpRenew.Add_Click({ Invoke-RenewSecrets })
    $script:BtnExpOpen.Add_Click({ $r = @(Get-SelectedRows $script:ExpGrid)[0]; if ($r) { Select-AppById $r['ObjId'] } })
    $script:ExpGrid.Add_MouseDoubleClick({ $r = @(Get-SelectedRows $script:ExpGrid)[0]; if ($r) { Select-AppById $r['ObjId'] } })
    $script:BtnExpCsv.Add_Click({ Export-GridCsv $script:ExpGrid @('App', 'AppId', 'Soort', 'Naam', 'Hint', 'Einde', 'Dagen', 'Status') 'Verloop secrets' })

    # --- Machtigingen-overzicht ---
    $script:BtnPOReload.Add_Click({ Update-PermOverview -Reload })
    $script:TxtPOFilter.Add_TextChanged({ if ($script:Connected -and -not $script:PermOvStale) { Update-PermOverview } })
    $script:CmbPOType.Add_SelectionChanged({ if ($script:Connected -and -not $script:PermOvStale) { Update-PermOverview } })
    $script:BtnPOOpen.Add_Click({ $r = @(Get-SelectedRows $script:POGrid)[0]; if ($r) { Select-AppById $r['Id'] } })
    $script:POGrid.Add_MouseDoubleClick({ $r = @(Get-SelectedRows $script:POGrid)[0]; if ($r) { Select-AppById $r['Id'] } })
    $script:BtnPOCsv.Add_Click({ Export-GridCsv $script:POGrid @('App', 'API', 'Machtiging', 'Type', 'Hoog', 'Omschrijving') 'Machtigingen' })

    # --- Verwijderde apps ---
    $script:BtnDelReload.Add_Click({ Update-DeletedGrid })
    $script:BtnDelRestore.Add_Click({ Restore-DeletedApps })
    $script:BtnDelPurge.Add_Click({ Remove-DeletedApps })
    $script:BtnBackupDir.Add_Click({ Start-Process explorer.exe "`"$(Get-BackupDir)`"" })

    # --- Algemeen ---
    $script:BtnStop.Add_Click({
        $script:StopRequested = $true
        $script:BtnStop.IsEnabled = $false
        Set-Status "Stoppen na de huidige stap..."
    })
    $script:BtnClearLog.Add_Click({ $script:LogPara.Inlines.Clear() })
    $script:Window.Add_Closing({
        if ($script:LongOp) {
            $script:StopRequested = $true
            $_.Cancel = $true
            Set-Status "Bezig - wordt gestopt, sluit daarna opnieuw"
        }
    })
    $script:Window.Add_Closed({
        Disconnect-All
        Disconnect-Exo
        if ($script:ExoRs) { try { $script:ExoRs.Dispose() } catch { } }
    })
}

function Show-MainWindow {
    New-MainWindow
    Write-Log "Kies onder 'Recent' of typ het account (en eventueel de tenant) van deze klant en klik Inloggen. Het inlogscherm vraagt altijd welk account." "info"
    if (-not $script:MsalAvailable) { Write-Log "MSAL niet gevonden in de Graph-module - terugval op standaard login" "warning" }
    Write-Log "Back-ups van gewijzigde/verwijderde apps: $($script:AppDir)\Backups" "info"
    [void]$script:Window.ShowDialog()
}

#endregion

if (-not (Initialize-Modules)) {
    [System.Windows.MessageBox]::Show("Module Microsoft.Graph.Authentication niet gevonden.`n`nInstalleer met:`nInstall-Module Microsoft.Graph.Authentication -RequiredVersion 2.33.0 -Scope CurrentUser", "Module ontbreekt", "OK", "Error") | Out-Null
    exit 1
}
Show-MainWindow
