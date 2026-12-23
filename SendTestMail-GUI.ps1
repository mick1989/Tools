<#
.SYNOPSIS
    WPF GUI om een testmail via SMTP te versturen.
.DESCRIPTION
    Interactief SMTP-server, poort, credentials, afzender, ontvanger, onderwerp en body invullen
    en een testmail versturen. Ondersteunt impliciete SSL (465) en
    STARTTLS (587/25/2525) via een eigen SMTP-client op SslStream.
#>

# WPF vereist STA; herstart indien nodig
if ([System.Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
    $exe = (Get-Process -Id $PID).Path
    Start-Process -FilePath $exe -ArgumentList "-NoProfile -STA -ExecutionPolicy Bypass -File `"$PSCommandPath`""
    return
}

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase

[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="EOO - SMTP Testmail versturings" Width="560" Height="660"
        WindowStartupLocation="CenterScreen" ResizeMode="CanResizeWithGrip"
        FontFamily="Segoe UI" FontSize="13" Background="#F5F6F8">
    <Window.Resources>
        <Style TargetType="TextBlock" x:Key="Lbl">
            <Setter Property="VerticalAlignment" Value="Center"/>
            <Setter Property="Margin" Value="0,0,10,0"/>
        </Style>
        <Style TargetType="TextBox">
            <Setter Property="Height" Value="28"/>
            <Setter Property="Margin" Value="0,4"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
            <Setter Property="Padding" Value="4,0"/>
        </Style>
        <Style TargetType="PasswordBox">
            <Setter Property="Height" Value="28"/>
            <Setter Property="Margin" Value="0,4"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
            <Setter Property="Padding" Value="4,0"/>
        </Style>
        <Style TargetType="ComboBox">
            <Setter Property="Height" Value="28"/>
            <Setter Property="Margin" Value="0,4"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
        </Style>
        <Style TargetType="GroupBox">
            <Setter Property="Margin" Value="0,0,0,10"/>
            <Setter Property="Padding" Value="8"/>
            <Setter Property="Background" Value="White"/>
        </Style>
    </Window.Resources>

    <Grid Margin="14">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="90"/>
        </Grid.RowDefinitions>

        <!-- Server -->
        <GroupBox Grid.Row="0" Header="SMTP server">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="110"/>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="80"/>
                </Grid.ColumnDefinitions>
                <Grid.RowDefinitions>
                    <RowDefinition/>
                    <RowDefinition/>
                    <RowDefinition/>
                    <RowDefinition/>
                </Grid.RowDefinitions>

                <TextBlock Style="{StaticResource Lbl}" Text="Server"/>
                <ComboBox Grid.Column="1" x:Name="cbServer" IsEditable="True">
                    <ComboBoxItem Content="server122.yourhosting.nl"/>
                    <ComboBoxItem Content="c23008-p1.proxhost.nl"/>
                    <ComboBoxItem Content="smtp.eoo.support"/>
                </ComboBox>
                <TextBlock Grid.Column="2" Style="{StaticResource Lbl}" Text="Poort" Margin="10,0,10,0"/>
                <ComboBox Grid.Column="3" x:Name="cbPort" IsEditable="True">
                    <ComboBoxItem Content="465"/>
                    <ComboBoxItem Content="587"/>
                    <ComboBoxItem Content="25"/>
                    <ComboBoxItem Content="2525"/>
                </ComboBox>

                <TextBlock Grid.Row="1" Style="{StaticResource Lbl}" Text="Beveiliging"/>
                <ComboBox Grid.Row="1" Grid.Column="1" x:Name="cbSecurity" SelectedIndex="1">
                    <ComboBoxItem Content="STARTTLS (587/25)"/>
                    <ComboBoxItem Content="SSL/TLS (465)"/>
                    <ComboBoxItem Content="Geen"/>
                </ComboBox>
                <CheckBox Grid.Row="1" Grid.Column="2" Grid.ColumnSpan="2" x:Name="chkAuth" Content="Authenticatie" IsChecked="True" Margin="10,0,0,0" VerticalAlignment="Center"/>

                <TextBlock Grid.Row="2" Style="{StaticResource Lbl}" Text="Gebruikersnaam"/>
                <TextBox Grid.Row="2" Grid.Column="1" Grid.ColumnSpan="3" x:Name="tbUser"/>

                <TextBlock Grid.Row="3" Style="{StaticResource Lbl}" Text="Wachtwoord"/>
                <PasswordBox Grid.Row="3" Grid.Column="1" Grid.ColumnSpan="3" x:Name="pbPass"/>
            </Grid>
        </GroupBox>

        <!-- Adressen -->
        <GroupBox Grid.Row="1" Header="Bericht">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="110"/>
                    <ColumnDefinition Width="*"/>
                </Grid.ColumnDefinitions>
                <Grid.RowDefinitions>
                    <RowDefinition/>
                    <RowDefinition/>
                    <RowDefinition/>
                </Grid.RowDefinitions>
                <TextBlock Style="{StaticResource Lbl}" Text="Van"/>
                <TextBox Grid.Column="1" x:Name="tbFrom" ToolTip="Leeg = gebruikersnaam"/>
                <TextBlock Grid.Row="1" Style="{StaticResource Lbl}" Text="Aan"/>
                <TextBox Grid.Row="1" Grid.Column="1" x:Name="tbTo" ToolTip="Meerdere adressen scheiden met ; of ,"/>
                <TextBlock Grid.Row="2" Style="{StaticResource Lbl}" Text="Onderwerp"/>
                <TextBox Grid.Row="2" Grid.Column="1" x:Name="tbSubject" Text="EOO testmail versturings"/>
            </Grid>
        </GroupBox>

        <!-- Body -->
        <GroupBox Grid.Row="2" Header="Inhoud">
            <TextBox x:Name="tbBody" Height="Auto" AcceptsReturn="True" TextWrapping="Wrap"
                     VerticalContentAlignment="Top" VerticalScrollBarVisibility="Auto" Padding="4"
                     Text="Dit is een testmail van EOO."/>
        </GroupBox>

        <!-- Knoppen -->
        <StackPanel Grid.Row="3" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,0,0,10">
            <Button x:Name="btnClear" Content="Log wissen" Width="100" Height="32" Margin="0,0,8,0"/>
            <Button x:Name="btnSend" Content="Verstuur testmail" Width="150" Height="32"
                    Background="#0B5CAD" Foreground="White" FontWeight="SemiBold" IsDefault="True"/>
        </StackPanel>

        <!-- Log -->
        <TextBox Grid.Row="4" x:Name="tbLog" Height="Auto" IsReadOnly="True" TextWrapping="Wrap"
                 VerticalContentAlignment="Top" VerticalScrollBarVisibility="Auto"
                 FontFamily="Consolas" FontSize="12" Background="#1E1E1E" Foreground="#D4D4D4" Padding="4"/>
    </Grid>
</Window>
'@

$reader = New-Object System.Xml.XmlNodeReader $xaml
$window = [Windows.Markup.XamlReader]::Load($reader)

$ui = @{}
$xaml.SelectNodes('//*[@*[local-name()="Name"]]') | ForEach-Object {
    $ui[$_.Name] = $window.FindName($_.Name)
}

$ui.cbServer.SelectedIndex = 0
$ui.cbPort.SelectedIndex   = 0

function Write-Log {
    param([string]$Message)
    $line = "[{0}] {1}`r`n" -f (Get-Date -Format 'HH:mm:ss'), $Message
    $ui.tbLog.AppendText($line)
    $ui.tbLog.ScrollToEnd()
    # Log direct tekenen, ook tijdens het versturen
    $window.Dispatcher.Invoke([Action]{}, [System.Windows.Threading.DispatcherPriority]::Render)
}

# ---------------------------------------------------------------------------
# SMTP client. System.Net.Mail.SmtpClient kan geen impliciete SSL (poort 465).
# ---------------------------------------------------------------------------
$script:TlsInfo = @{}

function Read-SmtpReply {
    param($Conn, [string]$Expect, [string]$Step)
    $lines = @()
    do {
        $line = $Conn.Reader.ReadLine()
        if ($null -eq $line) { throw "${Step}: de server heeft de verbinding verbroken." }
        $lines += $line
    } while ($line.Length -gt 3 -and $line[3] -eq '-')
    if (-not $line.StartsWith($Expect)) { throw "${Step}: server antwoordt '$($lines -join ' | ')'" }
    $lines
}

function Send-SmtpCommand {
    param($Conn, [string]$Command, [string]$Expect, [string]$Step)
    $Conn.Writer.WriteLine($Command)
    Read-SmtpReply -Conn $Conn -Expect $Expect -Step $Step
}

function Set-SmtpStream {
    param($Conn, $Stream)
    $Conn.Stream = $Stream
    $Conn.Reader = New-Object System.IO.StreamReader($Stream, [System.Text.Encoding]::ASCII)
    $Conn.Writer = New-Object System.IO.StreamWriter($Stream, [System.Text.Encoding]::ASCII)
    $Conn.Writer.NewLine   = "`r`n"
    $Conn.Writer.AutoFlush = $true
}

function Enable-SmtpTls {
    param($Conn, [string]$Server)
    $script:TlsInfo = @{ Errors = 'None'; Names = ''; Expires = '' }
    $callback = [System.Net.Security.RemoteCertificateValidationCallback]{
        param($source, $cert, $chain, $policyErrors)
        $script:TlsInfo.Errors = "$policyErrors"
        if ($cert) {
            $c2  = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($cert)
            $san = $c2.Extensions | Where-Object { $_.Oid.Value -eq '2.5.29.17' }
            $script:TlsInfo.Names   = if ($san) { $san.Format($false) } else { $c2.Subject }
            $script:TlsInfo.Expires = $c2.NotAfter.ToString('yyyy-MM-dd')
        }
        "$policyErrors" -eq 'None'
    }
    $ssl = New-Object System.Net.Security.SslStream($Conn.Stream, $false, $callback)
    try {
        # None = het besturingssysteem kiest de TLS-versie
        $ssl.AuthenticateAsClient($Server, $null, [System.Security.Authentication.SslProtocols]::None, $false)
    }
    catch {
        $i = $script:TlsInfo
        if ($i.Errors -match 'NameMismatch') {
            throw "Certificaat hoort niet bij '$Server'. Het is geldig voor: $($i.Names). Vul die naam in als server."
        }
        if ($i.Errors -ne 'None') {
            throw "Certificaat niet vertrouwd ($($i.Errors)). Namen: $($i.Names), geldig tot $($i.Expires)."
        }
        throw "TLS-verbinding mislukt: $($_.Exception.GetBaseException().Message)"
    }
    Set-SmtpStream -Conn $Conn -Stream $ssl
    Write-Log "TLS OK ($($ssl.SslProtocol)), certificaat geldig tot $($script:TlsInfo.Expires)."
}

function Connect-Smtp {
    param([string]$Server, [int]$Port, [ValidateSet('STARTTLS', 'SSL', 'Geen')][string]$Security,
          [string]$User, [string]$Password, [int]$TimeoutMs = 15000)

    $conn = @{ Client = New-Object System.Net.Sockets.TcpClient; Stream = $null; Reader = $null; Writer = $null }
    try {
        try { $connected = $conn.Client.ConnectAsync($Server, $Port).Wait($TimeoutMs) }
        catch { throw "Kan niet verbinden met ${Server}:${Port}: $($_.Exception.GetBaseException().Message)" }
        if (-not $connected) { throw "Geen antwoord van ${Server}:$Port (time-out). Poort geblokkeerd of verkeerd?" }

        $net = $conn.Client.GetStream()
        $net.ReadTimeout  = $TimeoutMs
        $net.WriteTimeout = $TimeoutMs
        Set-SmtpStream -Conn $conn -Stream $net

        if ($Security -eq 'SSL') { Enable-SmtpTls -Conn $conn -Server $Server }
        $null = Read-SmtpReply -Conn $conn -Expect '220' -Step 'Begroeting'

        $ehlo = "EHLO $([System.Net.Dns]::GetHostName())"
        $caps = Send-SmtpCommand $conn $ehlo '250' 'EHLO'
        if ($Security -eq 'STARTTLS') {
            if (-not ($caps -match '^250[- ]STARTTLS')) { throw "Server biedt geen STARTTLS aan op poort $Port." }
            $null = Send-SmtpCommand $conn 'STARTTLS' '220' 'STARTTLS'
            Enable-SmtpTls -Conn $conn -Server $Server
            $caps = Send-SmtpCommand $conn $ehlo '250' 'EHLO na STARTTLS'
        }

        if ($User) {
            $utf8 = [System.Text.Encoding]::UTF8
            $auth = "$($caps -match '^250[- ]AUTH')"
            if ($auth -match '\bPLAIN\b') {
                $token = [Convert]::ToBase64String($utf8.GetBytes("`0$User`0$Password"))
                $null = Send-SmtpCommand $conn "AUTH PLAIN $token" '235' 'Inloggen'
            }
            elseif ($auth -match '\bLOGIN\b') {
                $null = Send-SmtpCommand $conn 'AUTH LOGIN' '334' 'Inloggen'
                $null = Send-SmtpCommand $conn ([Convert]::ToBase64String($utf8.GetBytes($User))) '334' 'Inloggen'
                $null = Send-SmtpCommand $conn ([Convert]::ToBase64String($utf8.GetBytes($Password))) '235' 'Inloggen'
            }
            else { throw 'Server biedt geen ondersteunde authenticatie (PLAIN of LOGIN) aan.' }
            Write-Log "Ingelogd als $User."
        }
        $conn
    }
    catch {
        $conn.Client.Dispose()
        throw
    }
}

function ConvertTo-MimeHeader {
    param([string]$Text)
    $Text = $Text -replace '[\r\n]+', ' '
    if ($Text -notmatch '[^\x20-\x7E]' -and $Text.Length -le 60) { return $Text }
    # RFC 2047: stukken van max. 45 bytes, zonder tekens doormidden te knippen
    $utf8 = [System.Text.Encoding]::UTF8
    $parts = @(); $chunk = ''
    $e = [System.Globalization.StringInfo]::GetTextElementEnumerator($Text)
    while ($e.MoveNext()) {
        $el = $e.GetTextElement()
        if ($chunk -and $utf8.GetByteCount($chunk + $el) -gt 45) { $parts += $chunk; $chunk = '' }
        $chunk += $el
    }
    if ($chunk) { $parts += $chunk }
    ($parts | ForEach-Object { "=?utf-8?B?$([Convert]::ToBase64String($utf8.GetBytes($_)))?=" }) -join "`r`n "
}

function Format-MailAddress {
    param([System.Net.Mail.MailAddress]$Address)
    if (-not $Address.DisplayName) { return "<$($Address.Address)>" }
    $name = ConvertTo-MimeHeader $Address.DisplayName
    if ($name -notlike '=[?]*') { $name = '"' + ($name -replace '(["\\])', '\$1') + '"' }
    "$name <$($Address.Address)>"
}

function Send-SmtpMessage {
    param($Conn, [System.Net.Mail.MailAddress]$From, [System.Net.Mail.MailAddress[]]$To, [string]$Subject, [string]$Body)

    $null = Send-SmtpCommand $Conn "MAIL FROM:<$($From.Address)>" '250' 'Afzender'
    foreach ($t in $To) { $null = Send-SmtpCommand $Conn "RCPT TO:<$($t.Address)>" '25' "Ontvanger $($t.Address)" }
    $null = Send-SmtpCommand $Conn 'DATA' '354' 'DATA'

    $now  = [DateTimeOffset]::Now
    $date = $now.ToString('ddd, dd MMM yyyy HH:mm:ss ', [System.Globalization.CultureInfo]::InvariantCulture) + $now.ToString('zzz').Replace(':', '')
    $text = $Body -replace '\r?\n', "`r`n"
    $mime = @(
        "From: $(Format-MailAddress $From)"
        "To: $(($To | ForEach-Object { Format-MailAddress $_ }) -join ",`r`n ")"
        "Subject: $(ConvertTo-MimeHeader $Subject)"
        "Date: $date"
        "Message-ID: <$([guid]::NewGuid())@$($From.Host)>"
        'MIME-Version: 1.0'
        'Content-Type: text/plain; charset=utf-8'
        'Content-Transfer-Encoding: base64'
        ''
        [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($text), 'InsertLineBreaks')
        '.'
    ) -join "`r`n"
    $reply = Send-SmtpCommand $Conn $mime '250' 'Bericht'
    try { $null = Send-SmtpCommand $Conn 'QUIT' '221' 'QUIT' } catch { }   # bericht is al geaccepteerd
    "$reply"
}

# Poort 465 hoort bij impliciete SSL, 587/25/2525 bij STARTTLS
$ui.cbPort.AddHandler(
    [System.Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent,
    [System.Windows.Controls.TextChangedEventHandler]{
        switch ($ui.cbPort.Text.Trim()) {
            '465'                               { $ui.cbSecurity.SelectedIndex = 1 }
            { $_ -in '587', '25', '2525' }      { $ui.cbSecurity.SelectedIndex = 0 }
        }
    })

# Authenticatie aan/uit schakelt velden
$ui.chkAuth.Add_Click({
    $enabled = [bool]$ui.chkAuth.IsChecked
    $ui.tbUser.IsEnabled = $enabled
    $ui.pbPass.IsEnabled = $enabled
})

$ui.btnClear.Add_Click({ $ui.tbLog.Clear() })

$ui.btnSend.Add_Click({
    $server  = $ui.cbServer.Text.Trim()
    $portTxt = $ui.cbPort.Text.Trim()
    $useAuth = [bool]$ui.chkAuth.IsChecked
    $user    = $ui.tbUser.Text.Trim()
    $from    = $ui.tbFrom.Text.Trim()
    if (-not $from) { $from = $user }
    $toList  = $ui.tbTo.Text -split '[;,]' | ForEach-Object { $_.Trim() } | Where-Object { $_ }

    # Validatie
    $port = 0
    $errors = @()
    if (-not $server)                                 { $errors += 'SMTP server is leeg.' }
    if (-not [int]::TryParse($portTxt, [ref]$port))   { $errors += 'Poort is geen geldig getal.' }
    if ($useAuth -and -not $user)                     { $errors += 'Gebruikersnaam is leeg.' }
    if (-not $from)                                   { $errors += 'Afzender (Van) is leeg.' }
    if (-not $toList)                                 { $errors += 'Ontvanger (Aan) is leeg.' }
    if ($errors) {
        [System.Windows.MessageBox]::Show(($errors -join "`n"), 'Controleer invoer', 'OK', 'Warning') | Out-Null
        return
    }

    # Adressen vooraf controleren
    try {
        $fromAddr = [System.Net.Mail.MailAddress]$from
        $toAddr   = [System.Net.Mail.MailAddress[]]@($toList)
    }
    catch {
        [System.Windows.MessageBox]::Show('Van of Aan bevat een ongeldig e-mailadres.', 'Controleer invoer', 'OK', 'Warning') | Out-Null
        return
    }

    $security = ('STARTTLS', 'SSL', 'Geen')[$ui.cbSecurity.SelectedIndex]
    if ($security -eq 'Geen' -and $useAuth) {
        Write-Log 'Waarschuwing: zonder beveiliging gaat het wachtwoord onversleuteld over het netwerk.'
    }

    $ui.btnSend.IsEnabled = $false
    $window.Cursor = [System.Windows.Input.Cursors]::Wait
    Write-Log "Verbinden met ${server}:$port (beveiliging: $security, auth: $useAuth)..."

    $conn = $null
    try {
        $login = @{}
        if ($useAuth) { $login = @{ User = $user; Password = $ui.pbPass.Password } }
        $conn  = Connect-Smtp -Server $server -Port $port -Security $security @login
        $reply = Send-SmtpMessage -Conn $conn -From $fromAddr -To $toAddr -Subject $ui.tbSubject.Text -Body $ui.tbBody.Text
        Write-Log "Geaccepteerd door server: $reply"
        [System.Windows.MessageBox]::Show('Testmail geaccepteerd door de server.', 'Gelukt', 'OK', 'Information') | Out-Null
    }
    catch {
        $message = $_.Exception.GetBaseException().Message
        Write-Log "FOUT: $message"
        [System.Windows.MessageBox]::Show("Versturen mislukt:`n$message", 'Fout', 'OK', 'Error') | Out-Null
    }
    finally {
        if ($conn) { $conn.Client.Dispose() }
        $window.Cursor = $null
        $ui.btnSend.IsEnabled = $true
    }
})

$window.ShowDialog() | Out-Null
