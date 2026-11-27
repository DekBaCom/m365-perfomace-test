<#
.SYNOPSIS
    Microsoft 365 latency and performance troubleshooter for implementers.
    GUI with a test menu, HTML report, automatic findings, history and trend, alerts and support bundle.

.DESCRIPTION
    Test groups (choose in the GUI menu, or with -Include in headless mode):

    [Network]      Public HTTPS endpoints. Each sample measures DNS, TCP 443 (direct) and HTTPS
                   time to first byte (new connection each sample, so TLS is included). The HTTPS
                   request follows the system proxy, like Office does. Also a Teams media test:
                   STUN request over UDP 3478 to the Teams transport relay.
    [Service]      Signed-in performance through Microsoft Graph: Graph API, Entra ID profile,
                   Exchange inbox read, SharePoint root site and library, Teams joined teams,
                   OneDrive upload/download throughput (a test file is created and deleted),
                   and service health with active issues.
    [App]          Desktop app launch: Outlook, Word, Excel, PowerPoint, OneNote, new Teams.
                   Measures time until the main window (with a title) appears, then closes the app.
                   Optional: compare with safe mode (/safe), which loads no add-ins.
    [Diagnostics]  Office client (Click-to-Run version, channel, add-ins, disabled items, OST size),
                   network path (proxy per endpoint, WinHTTP proxy, VPN, DNS servers, front door
                   CNAMEs, Microsoft 365 endpoint category Optimize/Allow/Default) and machine health
                   (CPU, memory, disk, uptime, Wi-Fi signal, top CPU processes).

    After the run:
      - Findings: rule-based diagnosis with a recommendation for each finding.
      - Optional traceroute (per-hop latency and loss) for endpoints that are WARN/CRIT/DOWN.
      - History: every run is appended to history.csv; the report shows baseline and trend.
      - Optional alerts: Teams Workflows webhook and/or e-mail through Graph.
      - Optional support bundle (zip) with report, JSON data, ipconfig and proxy output.

    The GUI runs tests in a background runspace, so the window stays responsive and Cancel works.

    Sign-in uses the Microsoft.Graph.Authentication module (Install-Module Microsoft.Graph.Authentication
    -Scope CurrentUser). Delegated scopes requested:
      User.Read, Organization.Read.All, ServiceHealth.Read.All, Mail.ReadBasic, Files.ReadWrite,
      Sites.Read.All, Team.ReadBasic.All, plus Mail.Send only when -AlertEmail is set.
    Organization.Read.All and ServiceHealth.Read.All need admin consent. Service health also needs
    a role such as Global Reader or Service Support Administrator.

    Requires Windows PowerShell 5.1 or PowerShell 7 on Windows. No local admin rights needed.

    Exit codes in headless mode: 0 = all OK, 1 = at least one WARN, 2 = at least one CRIT/DOWN.

.PARAMETER TenantName
    Tenant short name, for example "contoso". Needed for the SharePoint and OneDrive endpoint tests.

.PARAMETER Samples
    Measurements per test (1-20). Default 3. App launch tests use the same value; OneDrive transfer
    uses at most 3; new Teams always uses 1.

.PARAMETER TimeoutSec
    Timeout per network step in seconds (1-60). Default 10.

.PARAMETER WarnMs / CritMs
    Network endpoints: average HTTPS TTFB thresholds. Default 300 / 800.

.PARAMETER PerfWarnMs / PerfCritMs
    Signed-in Graph calls: average response time thresholds. Default 1000 / 3000.

.PARAMETER AppWarnMs / AppCritMs
    Desktop app launch thresholds. Default 3000 / 8000.

.PARAMETER AppTimeoutSec
    Seconds to wait for an app main window. Default 60.

.PARAMETER TransferSizeMB
    OneDrive test file size in MB (1-50). Default 4.

.PARAMETER MinMbpsWarn / MinMbpsCrit
    OneDrive throughput below these values gives WARN / CRIT. Default 5 / 1.

.PARAMETER OutputPath
    Folder for reports, history and bundles. Default: Documents\M365LatencyReports.

.PARAMETER NoGui
    Headless mode: no window. Writes the report and exits with an exit code.

.PARAMETER SignIn
    Headless mode: sign in to Microsoft Graph so the [Service] tests can run.

.PARAMETER UseDeviceCode
    Use the device-code sign-in flow (the code is printed in the console).

.PARAMETER Include
    Headless mode: names of the tests to run, wildcards allowed. See -ListTests.
    Default: all [Network] and [Diagnostics] tests, plus [Service] tests when -SignIn is used.
    Desktop app tests run only when named here.

.PARAMETER ListTests
    Print the test names and exit.

.PARAMETER CompareSafeMode
    App tests: also launch each app with /safe and compare the times.

.PARAMETER TraceSlow
    Run a traceroute for every network endpoint that is WARN, CRIT or DOWN.

.PARAMETER SupportBundle
    Headless mode: also create the support bundle zip.

.PARAMETER TeamsWebhookUrl
    URL of a Teams Workflows webhook ("When a Teams webhook request is received"). Enables Teams alerts.

.PARAMETER AlertEmail
    Address(es) for alert e-mail, separated by ; or ,. Sent through Graph as the signed-in user.

.PARAMETER AlertLevel
    CRIT (default): alert on CRIT/DOWN. WARN: alert on WARN, CRIT and DOWN.

.EXAMPLE
    .\Test-M365Latency.ps1 -TenantName contoso

.EXAMPLE
    .\Test-M365Latency.ps1 -TenantName contoso -NoGui -SignIn -TraceSlow -SupportBundle

.EXAMPLE
    .\Test-M365Latency.ps1 -NoGui -Samples 1 -CompareSafeMode -Include 'Outlook*','Office client*'

.NOTES
    Contribute by Mr.Abdulloh Etaeluengoh
#>
[CmdletBinding()]
param(
    [string]$TenantName = '',
    [ValidateRange(1, 20)] [int]$Samples = 3,
    [ValidateRange(1, 60)] [int]$TimeoutSec = 10,
    [int]$WarnMs = 300,
    [int]$CritMs = 800,
    [int]$PerfWarnMs = 1000,
    [int]$PerfCritMs = 3000,
    [int]$AppWarnMs = 3000,
    [int]$AppCritMs = 8000,
    [ValidateRange(5, 300)] [int]$AppTimeoutSec = 60,
    [ValidateRange(1, 50)] [int]$TransferSizeMB = 4,
    [double]$MinMbpsWarn = 5,
    [double]$MinMbpsCrit = 1,
    [string]$OutputPath = (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'M365LatencyReports'),
    [switch]$NoGui,
    [switch]$SignIn,
    [switch]$UseDeviceCode,
    [string[]]$Include,
    [switch]$ListTests,
    [switch]$CompareSafeMode,
    [switch]$TraceSlow,
    [switch]$SupportBundle,
    [string]$TeamsWebhookUrl = '',
    [string]$AlertEmail = '',
    [ValidateSet('CRIT', 'WARN')] [string]$AlertLevel = 'CRIT'
)

# Windows PowerShell 5.1 may default to older TLS versions
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
Add-Type -AssemblyName System.Net.Http

# All settings in one hashtable, shared with the background runspace
$Cfg = @{
    TimeoutSec      = $TimeoutSec
    WarnMs          = $WarnMs
    CritMs          = $CritMs
    PerfWarnMs      = $PerfWarnMs
    PerfCritMs      = $PerfCritMs
    AppWarnMs       = $AppWarnMs
    AppCritMs       = $AppCritMs
    AppTimeoutSec   = $AppTimeoutSec
    TransferSizeMB  = $TransferSizeMB
    MinMbpsWarn     = $MinMbpsWarn
    MinMbpsCrit     = $MinMbpsCrit
    DnsWarnMs       = 100
    MediaWarnMs     = 100
    MediaCritMs     = 200
    OutputPath      = $OutputPath
    TeamsWebhookUrl = $TeamsWebhookUrl
    AlertEmail      = $AlertEmail
    AlertLevel      = $AlertLevel
}

# =============================================================================
# CORE: every function the background runspace needs. Loaded in both the main
# session (dot-sourced) and the worker runspace (as text).
# =============================================================================
$CoreScript = {

# ---------------------------------------------------------------------------
# Plumbing: progress events, cancel, formatting
# ---------------------------------------------------------------------------
function Send-Event {
    param([string]$Type, $Data)
    if ($Sync -and $Sync.Queue) { $Sync.Queue.Enqueue([pscustomobject]@{ Type = $Type; Data = $Data }) }
    elseif ($Type -eq 'Status') { Write-Host $Data }
}

function Test-Cancel { return [bool]($Sync -and $Sync.Cancel) }

function Format-Ms {
    param($Value)
    if ($null -eq $Value) { return 'n/a' }
    return ([double]$Value).ToString('0.0', [Globalization.CultureInfo]::InvariantCulture) + ' ms'
}

function Get-Stats {
    param([double[]]$Values)
    if (-not $Values -or $Values.Count -eq 0) { return [pscustomobject]@{ Avg = $null; Min = $null; Max = $null } }
    $m = $Values | Measure-Object -Average -Minimum -Maximum
    [pscustomobject]@{
        Avg = [math]::Round($m.Average, 1)
        Min = [math]::Round($m.Minimum, 1)
        Max = [math]::Round($m.Maximum, 1)
    }
}

function Get-Median {
    param([double[]]$Values)
    if (-not $Values -or $Values.Count -eq 0) { return $null }
    $s = $Values | Sort-Object
    $n = $s.Count
    if ($n % 2 -eq 1) { return [double]$s[[int](($n - 1) / 2)] }
    return ([double]$s[$n / 2 - 1] + [double]$s[$n / 2]) / 2
}

function Get-LevelFromValue {
    param($Value, [double]$Warn, [double]$Crit, [int]$Failures = 0)
    if ($null -eq $Value) { return 'DOWN' }
    if ($Value -ge $Crit) { return 'CRIT' }
    if ($Value -ge $Warn -or $Failures -gt 0) { return 'WARN' }
    return 'OK'
}

function Get-LevelFromMbps {
    param($Mbps, [int]$Failures = 0)
    if ($null -eq $Mbps) { return 'DOWN' }
    if ($Mbps -lt $Cfg.MinMbpsCrit) { return 'CRIT' }
    if ($Mbps -lt $Cfg.MinMbpsWarn -or $Failures -gt 0) { return 'WARN' }
    return 'OK'
}

# Maps a Graph service health status to OK / WARN / CRIT
function Convert-HealthStatus {
    param([string]$Status)
    switch -Regex ($Status) {
        '^(serviceOperational|serviceRestored|postIncidentReviewPublished|falsePositive)$' { return 'OK' }
        '^serviceInterruption$'                                                         { return 'CRIT' }
        default                                                                         { return 'WARN' }
    }
}

function New-ResultRow {
    param(
        [string]$Group, [string]$Service, [string]$Endpoint = '',
        [int]$Samples = 0, [int]$Failures = 0,
        $DNS_ms = $null, $TCP_ms = $null, $Avg_ms = $null, $Min_ms = $null, $Max_ms = $null,
        $HttpStatus = $null, [string]$Status = 'OK', [string]$Detail = '', [string]$LastError = '',
        [string]$Kind = '', [hashtable]$Extra = @{}
    )
    $Extra['Kind'] = $Kind
    [pscustomobject]@{
        Group      = $Group
        Service    = $Service
        Endpoint   = $Endpoint
        Samples    = $Samples
        Failures   = $Failures
        DNS_ms     = $DNS_ms
        TCP_ms     = $TCP_ms
        Avg_ms     = $Avg_ms
        Min_ms     = $Min_ms
        Max_ms     = $Max_ms
        HttpStatus = $HttpStatus
        Status     = $Status
        Detail     = $Detail
        LastError  = $LastError
        Extra      = $Extra
        TestedAt   = Get-Date
    }
}

# ---------------------------------------------------------------------------
# Test catalogue
# ---------------------------------------------------------------------------
function New-TestItem {
    param($Group, $Name, $Kind, $Url = $null, $GraphUri = $null, $Exe = $null,
          $SafeArg = $null, [bool]$Store = $false, $AppKey = $null, [bool]$DefaultOn = $false)
    [pscustomobject]@{
        Group = $Group; Name = $Name; Kind = $Kind; Url = $Url; GraphUri = $GraphUri; Exe = $Exe
        SafeArg = $SafeArg; Store = $Store; AppKey = $AppKey; DefaultOn = $DefaultOn
    }
}

function Get-TestCatalog {
    param([string]$Tenant = '')
    $t = $Tenant.Trim()
    $sp = $null; $od = $null
    if ($t) { $sp = "https://$($t).sharepoint.com/"; $od = "https://$($t)-my.sharepoint.com/" }

    @(
        New-TestItem 'Network' 'Exchange Online'            'Endpoint' 'https://outlook.office365.com/'              -DefaultOn $true
        New-TestItem 'Network' 'Microsoft Teams'            'Endpoint' 'https://teams.microsoft.com/'                -DefaultOn $true
        New-TestItem 'Network' 'Entra ID (sign-in)'         'Endpoint' 'https://login.microsoftonline.com/'          -DefaultOn $true
        New-TestItem 'Network' 'Microsoft Graph'            'Endpoint' 'https://graph.microsoft.com/v1.0/$metadata'  -DefaultOn $true
        New-TestItem 'Network' 'Office.com'                 'Endpoint' 'https://www.office.com/'                     -DefaultOn $true
        New-TestItem 'Network' 'SharePoint Online'          'Endpoint' $sp                                           -DefaultOn $true
        New-TestItem 'Network' 'OneDrive for Business'      'Endpoint' $od                                           -DefaultOn $true
        New-TestItem 'Network' 'Intune admin center'        'Endpoint' 'https://intune.microsoft.com/'               -DefaultOn $true
        New-TestItem 'Network' 'Microsoft Defender portal'  'Endpoint' 'https://security.microsoft.com/'             -DefaultOn $true
        New-TestItem 'Network' 'Office CDN (updates)'       'Endpoint' 'https://officecdn.microsoft.com/'            -DefaultOn $true
        New-TestItem 'Network' 'Teams media (UDP 3478)'     'TeamsMedia'                                             -DefaultOn $true

        New-TestItem 'Service' 'Graph API (signed-in)'          'GraphCall' -GraphUri '/v1.0/organization?$select=id'
        New-TestItem 'Service' 'Entra ID - read profile'        'GraphCall' -GraphUri '/v1.0/me?$select=id,displayName'
        New-TestItem 'Service' 'Exchange Online - read inbox'   'GraphCall' -GraphUri '/v1.0/me/mailFolders/inbox/messages?$top=10&$select=id,subject,receivedDateTime'
        New-TestItem 'Service' 'SharePoint Online - root site'  'GraphCall' -GraphUri '/v1.0/sites/root?$select=id,webUrl'
        New-TestItem 'Service' 'SharePoint Online - list files' 'GraphCall' -GraphUri '/v1.0/sites/root/drive/root/children?$top=20&$select=id,name'
        New-TestItem 'Service' 'Teams - joined teams'           'GraphCall' -GraphUri '/v1.0/me/joinedTeams?$select=id,displayName'
        New-TestItem 'Service' 'OneDrive - upload/download'     'OneDrive'
        New-TestItem 'Service' 'Service health'                 'Health'

        New-TestItem 'App' 'Outlook (desktop app)'    'App' -Exe 'OUTLOOK.EXE'  -SafeArg '/safe' -AppKey 'Outlook'
        New-TestItem 'App' 'Word (desktop app)'       'App' -Exe 'WINWORD.EXE'  -SafeArg '/safe' -AppKey 'Word'
        New-TestItem 'App' 'Excel (desktop app)'      'App' -Exe 'EXCEL.EXE'    -SafeArg '/safe' -AppKey 'Excel'
        New-TestItem 'App' 'PowerPoint (desktop app)' 'App' -Exe 'POWERPNT.EXE' -SafeArg '/safe' -AppKey 'PowerPoint'
        New-TestItem 'App' 'OneNote (desktop app)'    'App' -Exe 'ONENOTE.EXE'
        New-TestItem 'App' 'Teams (new, desktop app)' 'App' -Exe 'ms-teams.exe' -Store $true

        New-TestItem 'Diagnostics' 'Office client and add-ins'      'ClientInfo'  -DefaultOn $true
        New-TestItem 'Diagnostics' 'Network path (proxy, VPN, DNS)' 'NetworkPath' -DefaultOn $true
        New-TestItem 'Diagnostics' 'Machine health'                 'Machine'     -DefaultOn $true
    )
}

# ---------------------------------------------------------------------------
# HTTP helpers
# ---------------------------------------------------------------------------
function New-HttpClient {
    param([bool]$AllowRedirect = $true, [int]$TimeoutSec = 100)
    $h = New-Object System.Net.Http.HttpClientHandler
    $h.AllowAutoRedirect = $AllowRedirect
    try { $h.DefaultProxyCredentials = [System.Net.CredentialCache]::DefaultCredentials } catch { }
    $c = New-Object System.Net.Http.HttpClient($h)
    $c.Timeout = [TimeSpan]::FromSeconds($TimeoutSec)
    return $c
}

function Invoke-HttpTimed {
    param(
        $Client, [string]$Method = 'GET', [string]$Uri, [string]$Token,
        [byte[]]$Body, [string]$ContentType = 'application/octet-stream',
        [switch]$HeadersOnly, [switch]$ReadBytes
    )
    $out = [ordered]@{ Status = $null; HeaderMs = $null; TotalMs = $null; Content = $null; Bytes = 0; Error = $null }
    $req = New-Object System.Net.Http.HttpRequestMessage([System.Net.Http.HttpMethod]::new($Method), $Uri)
    if ($Token) {
        $req.Headers.Authorization = New-Object System.Net.Http.Headers.AuthenticationHeaderValue('Bearer', $Token)
    }
    if ($Body) {
        $content = [System.Net.Http.ByteArrayContent]::new($Body)
        $content.Headers.ContentType = [System.Net.Http.Headers.MediaTypeHeaderValue]::Parse($ContentType)
        $req.Content = $content
    }
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        $resp = $Client.SendAsync($req, [System.Net.Http.HttpCompletionOption]::ResponseHeadersRead).GetAwaiter().GetResult()
        $out.HeaderMs = $sw.Elapsed.TotalMilliseconds
        $out.Status   = [int]$resp.StatusCode
        if ($ReadBytes) {
            $b = $resp.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult()
            $out.Bytes = $b.Length
        }
        elseif (-not $HeadersOnly) {
            $out.Content = $resp.Content.ReadAsStringAsync().GetAwaiter().GetResult()
        }
        $out.TotalMs = $sw.Elapsed.TotalMilliseconds
        $resp.Dispose()
    }
    catch {
        $out.Error = $_.Exception.GetBaseException().Message
    }
    finally {
        $req.Dispose()
    }
    return [pscustomobject]$out
}

function Get-GraphErrorText {
    param($Response)
    if ($Response.Error) { return $Response.Error }
    try {
        $j = $Response.Content | ConvertFrom-Json
        if ($j.error) { return "HTTP $($Response.Status) $($j.error.code): $($j.error.message)" }
    }
    catch { }
    return "HTTP $($Response.Status)"
}

function Get-ProxyForUri {
    param([uri]$Uri)
    try {
        $p = [System.Net.WebRequest]::GetSystemWebProxy()
        if ($p.IsBypassed($Uri)) { return [pscustomobject]@{ Proxied = $false; Proxy = 'DIRECT' } }
        $pu = $p.GetProxy($Uri)
        if ($pu -and $pu.AbsoluteUri -ne $Uri.AbsoluteUri) { return [pscustomobject]@{ Proxied = $true; Proxy = $pu.Authority } }
        return [pscustomobject]@{ Proxied = $false; Proxy = 'DIRECT' }
    }
    catch {
        return [pscustomobject]@{ Proxied = $false; Proxy = 'unknown' }
    }
}

function Test-TcpConnect {
    param([string]$HostName, [int]$Port, [int]$TimeoutMs)
    $c = New-Object System.Net.Sockets.TcpClient
    try {
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $ar = $c.BeginConnect($HostName, $Port, $null, $null)
        if (-not $ar.AsyncWaitHandle.WaitOne($TimeoutMs, $false)) { throw 'TCP connect timeout' }
        $c.EndConnect($ar)
        return $sw.Elapsed.TotalMilliseconds
    }
    finally {
        $c.Close()
    }
}

# ---------------------------------------------------------------------------
# [Network] endpoint test: DNS, TCP 443 (direct), HTTPS TTFB (system proxy)
# ---------------------------------------------------------------------------
function Measure-Endpoint {
    param($Item, [int]$Samples)

    $uri      = [uri]$Item.Url
    $hostName = $uri.Host
    $px       = Get-ProxyForUri $uri

    $dns = @(); $tcp = @(); $ttfb = @()
    $fails = 0; $tcpFail = 0; $code = $null; $err = ''

    for ($i = 1; $i -le $Samples; $i++) {
        if (Test-Cancel) { break }

        $dnsOk = $false
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        try {
            [void][System.Net.Dns]::GetHostAddresses($hostName)
            $dns  += $sw.Elapsed.TotalMilliseconds
            $dnsOk = $true
        }
        catch { $err = "DNS: $($_.Exception.GetBaseException().Message)" }

        if ($dnsOk) {
            try { $tcp += (Test-TcpConnect -HostName $hostName -Port 443 -TimeoutMs ($Cfg.TimeoutSec * 1000)) }
            catch {
                $tcpFail++
                if (-not $px.Proxied) { $err = "TCP: $($_.Exception.GetBaseException().Message)" }
            }
        }

        $client = New-HttpClient -AllowRedirect $false -TimeoutSec $Cfg.TimeoutSec
        $r = Invoke-HttpTimed -Client $client -Uri $Item.Url -HeadersOnly
        $client.Dispose()
        if ($null -ne $r.Status) { $ttfb += $r.HeaderMs; $code = $r.Status }
        else { $fails++; $err = "HTTPS: $($r.Error)" }

        if ($i -lt $Samples) { Start-Sleep -Milliseconds 300 }
    }

    $sD = Get-Stats $dns; $sT = Get-Stats $tcp; $sH = Get-Stats $ttfb
    $status = Get-LevelFromValue $sH.Avg $Cfg.WarnMs $Cfg.CritMs $fails
    if ($status -eq 'OK' -and $code -ge 500) { $status = 'WARN' }

    $detail = @()
    if ($px.Proxied) { $detail += "via proxy $($px.Proxy)" } else { $detail += 'direct' }
    if ($tcpFail -gt 0 -and $px.Proxied) { $detail += 'direct TCP 443 blocked (normal when a proxy is required)' }

    New-ResultRow -Group $Item.Group -Service $Item.Name -Endpoint $hostName -Samples $Samples -Failures $fails `
        -DNS_ms $sD.Avg -TCP_ms $sT.Avg -Avg_ms $sH.Avg -Min_ms $sH.Min -Max_ms $sH.Max -HttpStatus $code `
        -Status $status -Detail ($detail -join '; ') -LastError $err -Kind 'Endpoint' `
        -Extra @{ Host = $hostName; DnsAvg = $sD.Avg; TcpAvg = $sT.Avg; TcpFail = $tcpFail; Proxied = $px.Proxied; Proxy = $px.Proxy }
}

# ---------------------------------------------------------------------------
# [Network] Teams media: STUN binding request over UDP 3478 to the Teams relay
# ---------------------------------------------------------------------------
function Test-TeamsMediaUdp {
    param($Item, [int]$Samples)

    $hostName = 'worldaz.tr.teams.microsoft.com'
    $port     = 3478
    try {
        $ip = [System.Net.Dns]::GetHostAddresses($hostName) |
              Where-Object { $_.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork } |
              Select-Object -First 1
    }
    catch { $ip = $null }
    if (-not $ip) {
        return New-ResultRow -Group $Item.Group -Service $Item.Name -Endpoint "$($hostName):$port" -Status 'DOWN' `
            -LastError 'DNS: cannot resolve the Teams relay' -Kind 'TeamsMedia'
    }

    $times = @(); $fails = 0; $err = ''
    $rand  = New-Object System.Random
    for ($i = 1; $i -le $Samples; $i++) {
        if (Test-Cancel) { break }
        $udp = New-Object System.Net.Sockets.UdpClient
        $udp.Client.ReceiveTimeout = 2000
        try {
            $tid = New-Object byte[] 12
            $rand.NextBytes($tid)
            # STUN header: Binding Request (0x0001), length 0, magic cookie 0x2112A442, transaction ID
            $msg = [byte[]](@(0x00, 0x01, 0x00, 0x00, 0x21, 0x12, 0xA4, 0x42) + $tid)
            $sw = [System.Diagnostics.Stopwatch]::StartNew()
            [void]$udp.Send($msg, $msg.Length, (New-Object System.Net.IPEndPoint($ip, $port)))
            $remote = New-Object System.Net.IPEndPoint([System.Net.IPAddress]::Any, 0)
            $resp = $udp.Receive([ref]$remote)
            if ($resp.Length -ge 20 -and $resp[0] -eq 0x01) { $times += $sw.Elapsed.TotalMilliseconds }
            else { $fails++; $err = 'Unexpected UDP reply' }
        }
        catch { $fails++; $err = 'No STUN reply on UDP 3478 within 2 s' }
        finally { $udp.Close() }
        Start-Sleep -Milliseconds 200
    }

    $tcpText = ''
    try { $tcpText = 'TCP 443 fallback reachable (' + (Format-Ms ([math]::Round((Test-TcpConnect -HostName $hostName -Port 443 -TimeoutMs 5000), 1))) + ')' }
    catch { $tcpText = 'TCP 443 fallback not reachable' }

    $s = Get-Stats $times
    if ($times.Count -eq 0) {
        $status = 'WARN'
        $detail = "UDP blocked or no reply; $tcpText"
    }
    else {
        $status = Get-LevelFromValue $s.Avg $Cfg.MediaWarnMs $Cfg.MediaCritMs $fails
        $detail = "UDP round trip; $tcpText"
    }

    New-ResultRow -Group $Item.Group -Service $Item.Name -Endpoint "$($hostName):$port ($ip)" -Samples $Samples `
        -Failures $fails -Avg_ms $s.Avg -Min_ms $s.Min -Max_ms $s.Max -Status $status -Detail $detail `
        -LastError $err -Kind 'TeamsMedia' -Extra @{ UdpOk = ($times.Count -gt 0) }
}

# ---------------------------------------------------------------------------
# [Service] signed-in Graph tests
# ---------------------------------------------------------------------------
function Measure-GraphCall {
    param($Client, [string]$Token, $Item, [int]$Samples)

    $uri   = 'https://graph.microsoft.com' + $Item.GraphUri
    $times = @(); $fails = 0; $code = $null; $err = ''; $count = $null

    for ($i = 1; $i -le $Samples; $i++) {
        if (Test-Cancel) { break }
        $r = Invoke-HttpTimed -Client $Client -Uri $uri -Token $Token
        $code = $r.Status
        if ($r.Status -ge 200 -and $r.Status -lt 300) {
            $times += $r.TotalMs
            try {
                $j = $r.Content | ConvertFrom-Json
                if ($null -ne $j.value) { $count = @($j.value).Count }
            }
            catch { }
        }
        else {
            $fails++
            $err = Get-GraphErrorText $r
        }
        if ($i -lt $Samples) { Start-Sleep -Milliseconds 200 }
    }

    $s = Get-Stats $times
    if ($times.Count -eq 0 -and $code -in 401, 403, 404) {
        return New-ResultRow -Group $Item.Group -Service $Item.Name -Endpoint $Item.GraphUri -Samples $Samples `
            -Failures $fails -HttpStatus $code -Status 'SKIPPED' `
            -LastError "$err (missing permission, admin consent, license or mailbox)" -Kind 'GraphCall'
    }
    $status = Get-LevelFromValue $s.Avg $Cfg.PerfWarnMs $Cfg.PerfCritMs $fails
    $detail = 'Signed-in request, connection reused'
    if ($null -ne $count) { $detail += "; $count item(s) returned" }

    New-ResultRow -Group $Item.Group -Service $Item.Name -Endpoint $Item.GraphUri -Samples $Samples -Failures $fails `
        -Avg_ms $s.Avg -Min_ms $s.Min -Max_ms $s.Max -HttpStatus $code -Status $status -Detail $detail `
        -LastError $err -Kind 'GraphCall'
}

function Measure-OneDriveTransfer {
    param($Client, [string]$Token, $Item, [int]$Samples)

    $size  = $Cfg.TransferSizeMB * 1MB
    $bytes = New-Object byte[] $size
    (New-Object System.Random).NextBytes($bytes)
    $label = "$($Cfg.TransferSizeMB) MB"

    $up = @(); $down = @(); $upMbps = @(); $downMbps = @()
    $upFail = 0; $downFail = 0; $err = ''
    $count = [math]::Min($Samples, 3)

    for ($i = 1; $i -le $count; $i++) {
        if (Test-Cancel) { break }
        Send-Event 'Status' "OneDrive transfer $i/$count ($label) ..."
        $name = 'probe-' + [guid]::NewGuid().ToString('N') + '.bin'
        $u = Invoke-HttpTimed -Client $Client -Method 'PUT' -Token $Token -Body $bytes `
            -Uri ('https://graph.microsoft.com/v1.0/me/drive/root:/M365LatencyProbe/' + $name + ':/content')
        if ($u.Status -lt 200 -or $u.Status -ge 300) {
            $upFail++; $err = "Upload: $(Get-GraphErrorText $u)"
            continue
        }
        $up     += $u.TotalMs
        $upMbps += ($size * 8 / 1e6) / ($u.TotalMs / 1000)

        $id = $null
        try { $id = ($u.Content | ConvertFrom-Json).id } catch { }
        if (-not $id) { $downFail++; $err = 'Upload response had no item id'; continue }

        $d = Invoke-HttpTimed -Client $Client -Token $Token -ReadBytes `
            -Uri "https://graph.microsoft.com/v1.0/me/drive/items/$id/content"
        if ($d.Status -eq 200 -and $d.Bytes -gt 0) {
            $down     += $d.TotalMs
            $downMbps += ($d.Bytes * 8 / 1e6) / ($d.TotalMs / 1000)
        }
        else { $downFail++; $err = "Download: $(Get-GraphErrorText $d)" }

        [void](Invoke-HttpTimed -Client $Client -Method 'DELETE' -Token $Token `
            -Uri "https://graph.microsoft.com/v1.0/me/drive/items/$id")
    }

    if ($up.Count -eq 0 -and $err -match 'HTTP 40[134]') {
        return New-ResultRow -Group $Item.Group -Service "OneDrive upload ($label)" -Endpoint '/me/drive' `
            -Samples $count -Failures $upFail -Status 'SKIPPED' -LastError "$err (missing permission or no OneDrive)" -Kind 'OneDrive'
    }

    $sU = Get-Stats $up; $mU = Get-Stats $upMbps
    $sD = Get-Stats $down; $mD = Get-Stats $downMbps
    $inv = [Globalization.CultureInfo]::InvariantCulture
    $upText   = if ($null -ne $mU.Avg) { $mU.Avg.ToString('0.0', $inv) + ' Mbps' } else { 'n/a' }
    $downText = if ($null -ne $mD.Avg) { $mD.Avg.ToString('0.0', $inv) + ' Mbps' } else { 'n/a' }

    @(
        New-ResultRow -Group $Item.Group -Service "OneDrive upload ($label)" -Endpoint '/me/drive (PUT)' -Samples $count `
            -Failures $upFail -Avg_ms $sU.Avg -Min_ms $sU.Min -Max_ms $sU.Max -Status (Get-LevelFromMbps $mU.Avg $upFail) `
            -Detail "Throughput $upText" -LastError $err -Kind 'OneDrive' -Extra @{ Mbps = $mU.Avg; Direction = 'Upload' }
        New-ResultRow -Group $Item.Group -Service "OneDrive download ($label)" -Endpoint '/me/drive (GET)' -Samples $count `
            -Failures $downFail -Avg_ms $sD.Avg -Min_ms $sD.Min -Max_ms $sD.Max -Status (Get-LevelFromMbps $mD.Avg $downFail) `
            -Detail "Throughput $downText" -LastError $err -Kind 'OneDrive' -Extra @{ Mbps = $mD.Avg; Direction = 'Download' }
    )
}

function Get-M365ServiceHealth {
    param($Client, [string]$Token)

    $base = 'https://graph.microsoft.com/v1.0/admin/serviceAnnouncement'
    $o = Invoke-HttpTimed -Client $Client -Token $Token -Uri ($base + '/healthOverviews?$select=service,status')
    if ($o.Status -ne 200) { throw (Get-GraphErrorText $o) }
    $services = @(($o.Content | ConvertFrom-Json).value | ForEach-Object {
        [pscustomobject]@{ Service = $_.service; Status = $_.status; Level = (Convert-HealthStatus $_.status) }
    })

    # Read issues page by page and keep the unresolved ones
    $issues = @()
    $next   = $base + '/issues'
    $pages  = 0
    while ($next -and $pages -lt 5) {
        $r = Invoke-HttpTimed -Client $Client -Token $Token -Uri $next
        if ($r.Status -ne 200) { throw (Get-GraphErrorText $r) }
        $j = $r.Content | ConvertFrom-Json
        $issues += @($j.value | Where-Object { -not $_.isResolved } | ForEach-Object {
            [pscustomobject]@{
                Id = $_.id; Service = $_.service; Classification = $_.classification
                Title = $_.title; Status = $_.status; Start = [string]$_.startDateTime
            }
        })
        $next = $j.'@odata.nextLink'
        $pages++
    }

    [pscustomobject]@{ Services = $services; Issues = $issues }
}

# ---------------------------------------------------------------------------
# [App] desktop app launch
# ---------------------------------------------------------------------------
function Get-AppPath {
    param([string]$Exe)
    $roots = @(
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths',
        'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths',
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths'
    )
    foreach ($root in $roots) {
        $key = Join-Path $root $Exe
        if (Test-Path -LiteralPath $key) {
            $p = (Get-ItemProperty -LiteralPath $key -ErrorAction SilentlyContinue).'(default)'
            if ($p) { $p = $p.Trim('"') }
            if ($p -and (Test-Path -LiteralPath $p)) { return $p }
        }
    }
    return $null
}

function Invoke-AppLaunchOnce {
    param([string]$Path, [string]$ProcName, [string]$Arguments, [int]$TimeoutSec)

    $out = [ordered]@{ Ms = $null; Error = $null; StillRunning = $false }
    $sw  = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        if ($Arguments) { Start-Process -FilePath $Path -ArgumentList $Arguments | Out-Null }
        else            { Start-Process -FilePath $Path | Out-Null }

        # Wait for a main window that has a title (a splash screen has none)
        while ($true) {
            $w = Get-Process -Name $ProcName -ErrorAction SilentlyContinue |
                 Where-Object { $_.MainWindowHandle -ne 0 -and $_.MainWindowTitle }
            if ($w) { $out.Ms = $sw.Elapsed.TotalMilliseconds; break }
            if ($sw.Elapsed.TotalSeconds -ge $TimeoutSec) { throw "No main window within $TimeoutSec s" }
            if (Test-Cancel) { throw 'Cancelled' }
            Start-Sleep -Milliseconds 100
        }
    }
    catch { $out.Error = "Launch: $($_.Exception.Message)" }

    # Close it again. Never kill: unsaved work stays protected.
    Start-Sleep -Milliseconds 1000
    Get-Process -Name $ProcName -ErrorAction SilentlyContinue | ForEach-Object { [void]$_.CloseMainWindow() }
    $cw = [System.Diagnostics.Stopwatch]::StartNew()
    while ((Get-Process -Name $ProcName -ErrorAction SilentlyContinue) -and $cw.Elapsed.TotalSeconds -lt 20) {
        Start-Sleep -Milliseconds 300
    }
    if (Get-Process -Name $ProcName -ErrorAction SilentlyContinue) { $out.StillRunning = $true }
    Start-Sleep -Milliseconds 800
    return [pscustomobject]$out
}

function Measure-AppLaunch {
    param($Item, [int]$Samples, [bool]$CompareSafe)

    $procName = [IO.Path]::GetFileNameWithoutExtension($Item.Exe)
    if ($Item.Store) {
        $path = Join-Path $env:LOCALAPPDATA ('Microsoft\WindowsApps\' + $Item.Exe)
        if (-not (Test-Path -LiteralPath $path)) { $path = $null }
    }
    else { $path = Get-AppPath -Exe $Item.Exe }

    if (-not $path) {
        return New-ResultRow -Group $Item.Group -Service $Item.Name -Endpoint $Item.Exe -Status 'SKIPPED' `
            -LastError "Not installed ($($Item.Exe) not found)" -Kind 'App' -Extra @{ App = $Item.AppKey }
    }
    if (Get-Process -Name $procName -ErrorAction SilentlyContinue) {
        $hint = if ($Item.Store) { 'Already running. Quit it from the system tray icon, then run again' }
                else { 'Already running. Close it, then run again' }
        return New-ResultRow -Group $Item.Group -Service $Item.Name -Endpoint $path -Status 'SKIPPED' `
            -LastError $hint -Kind 'App' -Extra @{ App = $Item.AppKey }
    }

    $count = if ($Item.Store) { 1 } else { $Samples }
    $times = @(); $fails = 0; $err = ''; $stuck = $false

    for ($i = 1; $i -le $count; $i++) {
        if (Test-Cancel) { break }
        Send-Event 'Status' "Launching $($Item.Name) ($i/$count) ..."
        $res = Invoke-AppLaunchOnce -Path $path -ProcName $procName -TimeoutSec $Cfg.AppTimeoutSec
        if ($null -ne $res.Ms) { $times += $res.Ms } else { $fails++; $err = $res.Error }
        if ($res.StillRunning) {
            $stuck = $true
            if (-not $Item.Store) { $err = 'App did not close after the test. Close it manually' }
            break
        }
    }

    $safeAvg = $null
    if ($CompareSafe -and $Item.SafeArg -and -not $stuck -and -not (Test-Cancel)) {
        $safeTimes = @()
        for ($i = 1; $i -le $count; $i++) {
            if (Test-Cancel) { break }
            Send-Event 'Status' "Launching $($Item.Name) in safe mode ($i/$count) ..."
            $res = Invoke-AppLaunchOnce -Path $path -ProcName $procName -Arguments $Item.SafeArg -TimeoutSec $Cfg.AppTimeoutSec
            if ($null -ne $res.Ms) { $safeTimes += $res.Ms }
            if ($res.StillRunning) { $err = 'App did not close after the safe-mode test. Close it manually'; break }
        }
        $safeAvg = (Get-Stats $safeTimes).Avg
    }

    $s = Get-Stats $times
    $detail = 'Time to main window'
    if ($null -ne $safeAvg) { $detail += "; safe mode $(Format-Ms $safeAvg)" }
    if ($Item.Store -and $stuck) { $detail += '; still running in the tray (normal for Teams)' }

    New-ResultRow -Group $Item.Group -Service $Item.Name -Endpoint $path -Samples $count -Failures $fails `
        -Avg_ms $s.Avg -Min_ms $s.Min -Max_ms $s.Max -Status (Get-LevelFromValue $s.Avg $Cfg.AppWarnMs $Cfg.AppCritMs $fails) `
        -Detail $detail -LastError $err -Kind 'App' -Extra @{ App = $Item.AppKey; SafeAvg = $safeAvg }
}

# ---------------------------------------------------------------------------
# [Diagnostics] Office client, network path, machine health
# ---------------------------------------------------------------------------
function Get-OfficeClientInfo {
    $channels = @{
        '492350f6-3a01-4f97-b9c0-c7c6ddf67d60' = 'Current Channel'
        '64256afe-f5d9-4f86-8936-8840a6a4f5be' = 'Current Channel (Preview)'
        '55336b82-a18d-4dd6-b5f6-9e5095c314a6' = 'Monthly Enterprise Channel'
        '7ffbc6bf-bc32-4f92-8982-f9dd17fd3114' = 'Semi-Annual Enterprise Channel'
        'b8f9b850-328d-4355-9145-c59439a0c4cf' = 'Semi-Annual Enterprise Channel (Preview)'
        '5440fd1f-7ecb-4221-8110-145efaa6372f' = 'Beta Channel'
    }

    $c2r = $null
    $cfgKey = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue
    if ($cfgKey) {
        $src = @($cfgKey.UpdateChannel, $cfgKey.CDNBaseUrl) | Where-Object { $_ } | Select-Object -First 1
        $channel = 'Unknown'
        foreach ($k in $channels.Keys) { if ($src -and $src -match $k) { $channel = $channels[$k] } }
        $c2r = [pscustomobject]@{
            Version  = $cfgKey.VersionToReport
            Platform = $cfgKey.Platform
            Channel  = $channel
            Products = $cfgKey.ProductReleaseIds
        }
    }

    $apps  = 'Outlook', 'Word', 'Excel', 'PowerPoint'
    $roots = @(
        @{ Scope = 'User';             Path = 'HKCU:\Software\Microsoft\Office\{0}\Addins' }
        @{ Scope = 'Machine';          Path = 'HKLM:\Software\Microsoft\Office\{0}\Addins' }
        @{ Scope = 'Machine (32-bit)'; Path = 'HKLM:\Software\WOW6432Node\Microsoft\Office\{0}\Addins' }
        @{ Scope = 'Machine (C2R)';    Path = 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\Microsoft\Office\{0}\Addins' }
    )
    $addins = @()
    foreach ($app in $apps) {
        foreach ($root in $roots) {
            $p = $root.Path -f $app
            if (-not (Test-Path -LiteralPath $p)) { continue }
            foreach ($k in (Get-ChildItem -LiteralPath $p -ErrorAction SilentlyContinue)) {
                $v  = Get-ItemProperty -LiteralPath $k.PSPath -ErrorAction SilentlyContinue
                $lb = $v.LoadBehavior
                $state = switch ($lb) {
                    3       { 'Load at startup' }
                    9       { 'On demand' }
                    16      { 'First run, then on demand' }
                    1       { 'Loaded (not at startup)' }
                    0       { 'Disabled' }
                    2       { 'Disabled' }
                    default { "LoadBehavior $lb" }
                }
                $addins += [pscustomobject]@{
                    App          = $app
                    Name         = $(if ($v.FriendlyName) { $v.FriendlyName } else { $k.PSChildName })
                    ProgId       = $k.PSChildName
                    LoadBehavior = $lb
                    State        = $state
                    Scope        = $root.Scope
                    Startup      = ($lb -eq 3)
                }
            }
        }
    }

    $disabled = foreach ($app in $apps) {
        $key = "HKCU:\Software\Microsoft\Office\16.0\$app\Resiliency\DisabledItems"
        if (Test-Path -LiteralPath $key) {
            $n = (Get-Item -LiteralPath $key).ValueCount
            if ($n -gt 0) { [pscustomobject]@{ App = $app; DisabledItems = $n } }
        }
    }

    $ost = @(Get-ChildItem -Path (Join-Path $env:LOCALAPPDATA 'Microsoft\Outlook') -Filter '*.ost' -ErrorAction SilentlyContinue |
        ForEach-Object { [pscustomobject]@{ File = $_.Name; Size_GB = [math]::Round($_.Length / 1GB, 2); LastWrite = $_.LastWriteTime } })

    $newTeams = $null; $newOutlook = $null
    try { $newTeams   = (Get-AppxPackage -Name 'MSTeams' -ErrorAction Stop | Select-Object -First 1).Version } catch { }
    try { $newOutlook = (Get-AppxPackage -Name 'Microsoft.OutlookForWindows' -ErrorAction Stop | Select-Object -First 1).Version } catch { }

    [pscustomobject]@{
        ClickToRun    = $c2r
        AddIns        = $addins
        DisabledItems = @($disabled)
        OstFiles      = $ost
        NewTeams      = $newTeams
        NewOutlook    = $newOutlook
    }
}

function Get-M365EndpointCategories {
    $cache = Join-Path $Cfg.OutputPath 'm365-endpoints-cache.json'
    $raw = $null
    if ((Test-Path -LiteralPath $cache) -and ((Get-Item -LiteralPath $cache).LastWriteTime -gt (Get-Date).AddHours(-24))) {
        $raw = Get-Content -LiteralPath $cache -Raw
    }
    else {
        $c = New-HttpClient -TimeoutSec 20
        $r = Invoke-HttpTimed -Client $c -Uri ("https://endpoints.office.com/endpoints/worldwide?clientrequestid=" + [guid]::NewGuid())
        $c.Dispose()
        if ($r.Status -ne 200) { return $null }
        $raw = $r.Content
        Set-Content -LiteralPath $cache -Value $raw -Encoding UTF8
    }
    $data = $raw | ConvertFrom-Json
    @(foreach ($e in $data) {
        foreach ($u in @($e.urls)) {
            if ($u) { [pscustomobject]@{ Pattern = ($u -replace '<tenant>', '*'); Category = $e.category; ServiceArea = $e.serviceArea } }
        }
    })
}

function Get-HostCategory {
    param([string]$HostName, $Patterns)
    if (-not $Patterns) { return 'unknown (endpoint list not available)' }
    $rank = @{ Optimize = 3; Allow = 2; Default = 1 }
    $best = $null
    foreach ($p in $Patterns) {
        if ($HostName -like $p.Pattern) {
            if (-not $best -or $rank[$p.Category] -gt $rank[$best.Category]) { $best = $p }
        }
    }
    if ($best) { return "$($best.Category) ($($best.ServiceArea))" }
    return 'Not listed'
}

function Get-CnameChain {
    param([string]$HostName)
    try {
        $recs = Resolve-DnsName -Name $HostName -Type A -DnsOnly -ErrorAction Stop
        $names = @($recs | Where-Object { $_.Type -eq 'CNAME' } | ForEach-Object { $_.NameHost })
        $ip = $recs | Where-Object { $_.Type -eq 'A' } | Select-Object -First 1 -ExpandProperty IPAddress
        return [pscustomobject]@{ Chain = ($names -join ' > '); IP = $ip }
    }
    catch {
        return [pscustomobject]@{ Chain = "lookup failed: $($_.Exception.Message)"; IP = $null }
    }
}

function Get-NetworkPathInfo {
    param([string[]]$Hosts)

    $is = Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Internet Settings' -ErrorAction SilentlyContinue
    $userProxy = [pscustomobject]@{
        Enabled       = [bool]$is.ProxyEnable
        Server        = $is.ProxyServer
        AutoConfigUrl = $is.AutoConfigURL
        Bypass        = $is.ProxyOverride
    }
    $winHttp = (netsh winhttp show proxy 2>$null | Out-String).Trim()

    $vpnPattern = 'VPN|TAP-|WireGuard|Wintun|AnyConnect|GlobalProtect|PANGP|Forti|Juniper|Pulse|Zscaler|SonicWall|Check Point|OpenVPN|Cisco'
    $adapters = @(Get-NetAdapter -ErrorAction SilentlyContinue | Where-Object { $_.Status -eq 'Up' } |
        Select-Object Name, InterfaceDescription, LinkSpeed, MediaType)
    $vpn = @($adapters | Where-Object { $_.InterfaceDescription -match $vpnPattern -or $_.Name -match $vpnPattern } |
        ForEach-Object { "$($_.Name) ($($_.InterfaceDescription))" })
    try {
        $vpn += @(Get-VpnConnection -ErrorAction Stop | Where-Object { $_.ConnectionStatus -eq 'Connected' } |
            ForEach-Object { "$($_.Name) (Windows VPN)" })
    }
    catch { }

    $dns = @(Get-DnsClientServerAddress -AddressFamily IPv4 -ErrorAction SilentlyContinue |
        Where-Object { $_.ServerAddresses } |
        ForEach-Object { [pscustomobject]@{ Interface = $_.InterfaceAlias; Servers = ($_.ServerAddresses -join ', ') } })

    $gw = @(Get-NetIPConfiguration -ErrorAction SilentlyContinue | Where-Object { $_.IPv4DefaultGateway } |
        ForEach-Object {
            [pscustomobject]@{
                Interface = $_.InterfaceAlias
                IPv4      = (@($_.IPv4Address | ForEach-Object { $_.IPAddress }) -join ', ')
                Gateway   = (@($_.IPv4DefaultGateway | ForEach-Object { $_.NextHop }) -join ', ')
            }
        })

    Send-Event 'Status' 'Reading Microsoft 365 endpoint list ...'
    $patterns = $null
    try { $patterns = Get-M365EndpointCategories } catch { }

    $paths = @(foreach ($h in ($Hosts | Select-Object -Unique)) {
        if (Test-Cancel) { break }
        $cn = Get-CnameChain $h
        [pscustomobject]@{
            Host      = $h
            Category  = Get-HostCategory -HostName $h -Patterns $patterns
            Proxy     = (Get-ProxyForUri ([uri]"https://$h/")).Proxy
            IP        = $cn.IP
            FrontDoor = $cn.Chain
        }
    })

    [pscustomobject]@{
        UserProxy    = $userProxy
        WinHttpProxy = $winHttp
        Vpn          = $vpn
        Adapters     = $adapters
        DnsServers   = $dns
        Gateways     = $gw
        Endpoints    = $paths
        IpConfig     = (ipconfig /all | Out-String)
    }
}

function Get-WifiInfo {
    $out = [ordered]@{ Ssid = $null; Signal = $null }
    try {
        foreach ($l in (netsh wlan show interfaces 2>$null)) {
            if ($l -match '^\s*SSID\s*:\s*(.+)$') { $out.Ssid = $Matches[1].Trim() }
            elseif ($l -match ':\s*(\d{1,3})\s*%\s*$') { $out.Signal = [int]$Matches[1] }
        }
    }
    catch { }
    return [pscustomobject]$out
}

function Get-MachineHealth {
    $os   = Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue
    $cpu  = @(Get-CimInstance Win32_Processor -ErrorAction SilentlyContinue)
    $disk = Get-CimInstance Win32_LogicalDisk -Filter "DeviceID='$($env:SystemDrive)'" -ErrorAction SilentlyContinue
    $cores = [Environment]::ProcessorCount

    $top = @(Get-CimInstance Win32_PerfFormattedData_PerfProc_Process -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -notin '_Total', 'Idle' } |
        Sort-Object PercentProcessorTime -Descending | Select-Object -First 5 |
        ForEach-Object {
            [pscustomobject]@{
                Process   = $_.Name
                CPU_pct   = [math]::Round($_.PercentProcessorTime / $cores, 1)
                Memory_MB = [math]::Round($_.WorkingSetPrivate / 1MB, 0)
            }
        })

    $wifi = Get-WifiInfo
    [pscustomobject]@{
        OS                  = $(if ($os) { "$($os.Caption) $($os.Version)" } else { $null })
        CpuLoad_pct         = $(if ($cpu) { [math]::Round(($cpu | Measure-Object -Property LoadPercentage -Average).Average, 0) } else { $null })
        Cores               = $cores
        MemoryTotal_GB      = $(if ($os) { [math]::Round($os.TotalVisibleMemorySize / 1MB, 1) } else { $null })
        MemoryFree_pct      = $(if ($os) { [math]::Round($os.FreePhysicalMemory / $os.TotalVisibleMemorySize * 100, 1) } else { $null })
        SystemDriveFree_GB  = $(if ($disk) { [math]::Round($disk.FreeSpace / 1GB, 1) } else { $null })
        SystemDriveFree_pct = $(if ($disk -and $disk.Size) { [math]::Round($disk.FreeSpace / $disk.Size * 100, 1) } else { $null })
        Uptime_days         = $(if ($os) { [math]::Round(((Get-Date) - $os.LastBootUpTime).TotalDays, 1) } else { $null })
        WifiSsid            = $wifi.Ssid
        WifiSignal_pct      = $wifi.Signal
        TopCpu              = $top
    }
}

# ---------------------------------------------------------------------------
# Traceroute with per-hop latency and loss (ICMP)
# ---------------------------------------------------------------------------
function Invoke-TraceRoute {
    param([string]$HostName, [int]$MaxHops = 20, [int]$Probes = 3, [int]$TimeoutMs = 1000)

    $target = [System.Net.Dns]::GetHostAddresses($HostName) |
              Where-Object { $_.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork } |
              Select-Object -First 1
    if (-not $target) { throw "No IPv4 address for $HostName" }

    $ping    = New-Object System.Net.NetworkInformation.Ping
    $buf     = [byte[]](, 0x61 * 32)
    $hops    = @()
    $silent  = 0
    $reached = $false

    for ($ttl = 1; $ttl -le $MaxHops; $ttl++) {
        if (Test-Cancel) { break }
        $opt = New-Object System.Net.NetworkInformation.PingOptions($ttl, $true)
        $times = @(); $addr = $null; $lost = 0
        for ($p = 1; $p -le $Probes; $p++) {
            $sw = [System.Diagnostics.Stopwatch]::StartNew()
            try { $reply = $ping.Send($target, $TimeoutMs, $buf, $opt) } catch { $reply = $null }
            $ms = $sw.Elapsed.TotalMilliseconds
            if ($reply -and ($reply.Status -eq 'TtlExpired' -or $reply.Status -eq 'Success')) {
                $times += $ms
                $addr = $reply.Address.ToString()
                if ($reply.Status -eq 'Success') { $reached = $true }
            }
            else { $lost++ }
        }
        $s = Get-Stats $times
        $hops += [pscustomobject]@{
            Hop      = $ttl
            Address  = $(if ($addr) { $addr } else { '*' })
            Avg_ms   = $s.Avg
            Loss_pct = [math]::Round($lost / $Probes * 100)
        }
        if ($reached) { break }
        if ($addr) { $silent = 0 } else { $silent++; if ($silent -ge 4) { break } }
    }
    $ping.Dispose()

    [pscustomobject]@{ Host = $HostName; Target = $target.ToString(); Reached = $reached; Hops = $hops }
}

# ---------------------------------------------------------------------------
# Run orchestration (used by GUI worker and headless mode)
# ---------------------------------------------------------------------------
function Invoke-M365Run {
    param($Job)

    $run = [pscustomobject]@{
        Started     = Get-Date
        Finished    = $null
        Tenant      = $Job.Tenant
        Samples     = $Job.Samples
        SignedIn    = [bool]$Job.Token
        Account     = $Job.Account
        Results     = New-Object System.Collections.ArrayList
        Health      = $null
        HealthError = $null
        Client      = $null
        Network     = $null
        Machine     = $null
        Traces      = @()
        Findings    = @()
        Cancelled   = $false
        AlertResult = $null
    }

    $items  = @($Job.Items)
    $client = if ($Job.Token) { New-HttpClient -AllowRedirect $true -TimeoutSec 120 } else { $null }
    $total  = $items.Count + $(if ($Job.TraceSlow) { 1 } else { 0 })
    $n = 0

    foreach ($item in $items) {
        if (Test-Cancel) { $run.Cancelled = $true; break }
        Send-Event 'Progress' @{ Value = $n; Max = $total }
        Send-Event 'Status' "Testing $($item.Name) ..."
        $n++

        $rows = @()
        try {
            switch ($item.Kind) {
                'Endpoint' {
                    if (-not $item.Url) {
                        $rows = @(New-ResultRow -Group $item.Group -Service $item.Name -Status 'SKIPPED' -Kind 'Endpoint' `
                            -LastError 'Tenant name not set (Tenant box or -TenantName)')
                    }
                    else { $rows = @(Measure-Endpoint -Item $item -Samples $Job.Samples) }
                }
                'TeamsMedia' { $rows = @(Test-TeamsMediaUdp -Item $item -Samples $Job.Samples) }
                'GraphCall' {
                    if (-not $Job.Token) { $rows = @(New-ResultRow -Group $item.Group -Service $item.Name -Status 'SKIPPED' -LastError 'Sign-in required' -Kind 'GraphCall') }
                    else { $rows = @(Measure-GraphCall -Client $client -Token $Job.Token -Item $item -Samples $Job.Samples) }
                }
                'OneDrive' {
                    if (-not $Job.Token) { $rows = @(New-ResultRow -Group $item.Group -Service $item.Name -Status 'SKIPPED' -LastError 'Sign-in required' -Kind 'OneDrive') }
                    else { $rows = @(Measure-OneDriveTransfer -Client $client -Token $Job.Token -Item $item -Samples $Job.Samples) }
                }
                'Health' {
                    if (-not $Job.Token) { $rows = @(New-ResultRow -Group $item.Group -Service $item.Name -Status 'SKIPPED' -LastError 'Sign-in required' -Kind 'Health') }
                    else {
                        $sw = [System.Diagnostics.Stopwatch]::StartNew()
                        try {
                            $run.Health = Get-M365ServiceHealth -Client $client -Token $Job.Token
                            $bad   = @($run.Health.Services | Where-Object { $_.Level -ne 'OK' })
                            $level = if ($bad | Where-Object { $_.Level -eq 'CRIT' }) { 'CRIT' } elseif ($bad) { 'WARN' } else { 'OK' }
                            $rows = @(New-ResultRow -Group $item.Group -Service $item.Name -Endpoint '/admin/serviceAnnouncement' -Samples 1 `
                                -Avg_ms ([math]::Round($sw.Elapsed.TotalMilliseconds, 1)) -Status $level -Kind 'Health' `
                                -Detail "$(@($run.Health.Services).Count) services, $($bad.Count) not healthy, $(@($run.Health.Issues).Count) active issue(s)")
                        }
                        catch {
                            $run.HealthError = $_.Exception.Message
                            $rows = @(New-ResultRow -Group $item.Group -Service $item.Name -Status 'SKIPPED' -Kind 'Health' `
                                -LastError "$($_.Exception.Message) (needs ServiceHealth.Read.All and a reader role)")
                        }
                    }
                }
                'App' { $rows = @(Measure-AppLaunch -Item $item -Samples $Job.Samples -CompareSafe $Job.CompareSafe) }
                'ClientInfo'  { $run.Client  = Get-OfficeClientInfo }
                'NetworkPath' { $run.Network = Get-NetworkPathInfo -Hosts $Job.PathHosts }
                'Machine'     { $run.Machine = Get-MachineHealth }
            }
        }
        catch {
            $rows = @(New-ResultRow -Group $item.Group -Service $item.Name -Status 'WARN' -Kind $item.Kind `
                -LastError "Test error: $($_.Exception.Message)")
        }

        foreach ($r in $rows) {
            [void]$run.Results.Add($r)
            Send-Event 'Row' $r
        }
    }

    if ($Job.TraceSlow -and -not $run.Cancelled) {
        $slow = @($run.Results | Where-Object { $_.Extra.Kind -eq 'Endpoint' -and $_.Status -in 'WARN', 'CRIT', 'DOWN' -and $_.Extra.Host })
        foreach ($r in $slow) {
            if (Test-Cancel) { $run.Cancelled = $true; break }
            Send-Event 'Status' "Traceroute to $($r.Extra.Host) ..."
            try { $run.Traces += Invoke-TraceRoute -HostName $r.Extra.Host }
            catch { $run.Traces += [pscustomobject]@{ Host = $r.Extra.Host; Target = $null; Reached = $false; Hops = @(); Error = $_.Exception.Message } }
        }
    }
    Send-Event 'Progress' @{ Value = $total; Max = $total }

    if ($client) { $client.Dispose() }
    $run.Finished = Get-Date
    return $run
}

# ---------------------------------------------------------------------------
# Findings: rule-based diagnosis
# ---------------------------------------------------------------------------
function Get-HistoryValues {
    param($History, [string]$Service)
    $inv = [Globalization.CultureInfo]::InvariantCulture
    @($History | Where-Object { $_.Service -eq $Service -and $_.Avg_ms } | Select-Object -Last 20 |
        ForEach-Object { [double]::Parse($_.Avg_ms, $inv) })
}

function Get-Findings {
    param($Run, $History)

    $f = New-Object System.Collections.ArrayList
    function Add-F([string]$Sev, [string]$Area, [string]$Text, [string]$Fix) {
        [void]$f.Add([pscustomobject]@{ Severity = $Sev; Area = $Area; Finding = $Text; Recommendation = $Fix; Index = $f.Count })
    }
    $results = @($Run.Results)

    # Microsoft-side service health
    if ($Run.Health) {
        foreach ($s in @($Run.Health.Services | Where-Object { $_.Level -ne 'OK' })) {
            Add-F $s.Level 'Service health' "Microsoft reports '$($s.Status)' for $($s.Service)." `
                'The slowness may be on the Microsoft side. Read the active issue in the report or in the admin center before changing local settings.'
        }
    }

    # Network endpoints
    $dnsList = if ($Run.Network) { (@($Run.Network.DnsServers | ForEach-Object { $_.Servers }) -join '; ') } else { 'see Network path' }
    foreach ($r in @($results | Where-Object { $_.Extra.Kind -eq 'Endpoint' })) {
        if ($r.Status -eq 'DOWN') {
            Add-F 'CRIT' 'Connectivity' "$($r.Service) ($($r.Extra.Host)) is not reachable: $($r.LastError)" `
                "Check that firewall and proxy allow https://$($r.Extra.Host) (TCP 443)."
            continue
        }
        if ($r.Status -notin 'WARN', 'CRIT') { continue }
        if ($null -ne $r.Extra.DnsAvg -and $r.Extra.DnsAvg -ge $Cfg.DnsWarnMs) {
            Add-F 'WARN' 'DNS' "$($r.Service): DNS lookup takes $(Format-Ms $r.Extra.DnsAvg) on average." `
                "Check the DNS servers ($dnsList). Use a resolver close to the user, because Microsoft picks the front door from the DNS location."
        }
        if ($r.Extra.Proxied) {
            Add-F 'WARN' 'Proxy' "$($r.Service) is slow ($(Format-Ms $r.Avg_ms)) and goes through proxy $($r.Extra.Proxy)." `
                'Bypass the proxy and SSL inspection for Microsoft 365 Optimize and Allow endpoints.'
        }
        elseif ($null -ne $r.Extra.TcpAvg -and $r.Extra.TcpAvg -ge ($Cfg.WarnMs / 2)) {
            Add-F 'WARN' 'Network latency' "$($r.Service): TCP connect alone takes $(Format-Ms $r.Extra.TcpAvg)." `
                'The delay is in the network path. See the traceroute section (enable Traceroute) to find the slow hop.'
        }
        else {
            Add-F 'WARN' 'Endpoint' "$($r.Service) responds slowly ($(Format-Ms $r.Avg_ms)) while DNS and TCP look normal." `
                'Check SSL inspection or security agents on this PC, and compare with another network.'
        }
    }

    # Network path
    if ($Run.Network) {
        foreach ($e in @($Run.Network.Endpoints | Where-Object { $_.Category -like 'Optimize*' -and $_.Proxy -notin 'DIRECT', 'unknown' })) {
            Add-F 'WARN' 'Proxy' "Optimize endpoint $($e.Host) goes through proxy $($e.Proxy)." `
                'Microsoft recommends sending Optimize endpoints direct, without proxy or SSL inspection (Microsoft 365 network connectivity principles).'
        }
        if (@($Run.Network.Vpn).Count -gt 0) {
            Add-F 'WARN' 'VPN' "VPN is active: $(@($Run.Network.Vpn) -join ', ')." `
                'Check that the VPN uses split tunnelling for Microsoft 365 Optimize endpoints (Exchange, SharePoint, Teams media), so traffic does not go through the VPN.'
        }
    }

    # Teams media
    foreach ($r in @($results | Where-Object { $_.Extra.Kind -eq 'TeamsMedia' })) {
        if (-not $r.Extra.UdpOk) {
            Add-F 'WARN' 'Teams media' 'No reply on UDP 3478 from the Teams relay.' `
                'Allow outbound UDP 3478-3481 to 13.107.64.0/18, 52.112.0.0/14 and 52.122.0.0/15. Without UDP, Teams falls back to TCP and call quality drops. Confirm with the Microsoft Teams Network Assessment Tool.'
        }
        elseif ($r.Status -in 'WARN', 'CRIT') {
            Add-F $r.Status 'Teams media' "UDP round trip to the Teams relay is $(Format-Ms $r.Avg_ms)." `
                'Microsoft targets under 100 ms round trip for good call quality. Check the network path and Wi-Fi.'
        }
    }

    # Signed-in service performance
    foreach ($r in @($results | Where-Object { $_.Extra.Kind -eq 'GraphCall' })) {
        if ($r.Status -in 'WARN', 'CRIT') {
            Add-F $r.Status 'Service performance' "$($r.Service) takes $(Format-Ms $r.Avg_ms) per request." `
                'If the public endpoints are fast but signed-in calls are slow, the delay is in the service or tenant. Check Service health and try at another time.'
        }
        elseif ($r.Status -eq 'SKIPPED' -and $r.HttpStatus -in 401, 403) {
            Add-F 'INFO' 'Permissions' "$($r.Service) was skipped: $($r.LastError)" `
                'Grant admin consent for the scopes listed in the script help, or ignore this test.'
        }
    }
    foreach ($r in @($results | Where-Object { $_.Extra.Kind -eq 'OneDrive' -and $_.Status -in 'WARN', 'CRIT' })) {
        Add-F $r.Status 'Bandwidth' "$($r.Service): $($r.Detail)." `
            'Low throughput to SharePoint/OneDrive. Check bandwidth, QoS, proxy and VPN. Compare with a wired connection.'
    }

    # Desktop apps
    $client = $Run.Client
    foreach ($r in @($results | Where-Object { $_.Extra.Kind -eq 'App' -and $null -ne $_.Avg_ms })) {
        $safe = $r.Extra.SafeAvg
        if ($null -ne $safe -and ($r.Avg_ms - $safe) -gt 1500 -and $r.Avg_ms -gt ($safe * 1.5)) {
            $names = ''
            if ($client -and $r.Extra.App) {
                $names = (@($client.AddIns | Where-Object { $_.App -eq $r.Extra.App -and $_.Startup } | ForEach-Object { $_.Name }) -join ', ')
            }
            if (-not $names) { $names = 'see the add-ins table' }
            Add-F 'WARN' 'Office add-ins' "$($r.Service) starts in $(Format-Ms $r.Avg_ms), but only $(Format-Ms $safe) in safe mode." `
                "Add-ins slow down startup. Startup add-ins: $names. Disable them one at a time (File > Options > Add-ins), or in Outlook check File > Info > Slow and Disabled Add-ins."
        }
        elseif ($r.Status -in 'WARN', 'CRIT' -and $null -eq $safe) {
            Add-F 'INFO' 'Office apps' "$($r.Service) starts slowly ($(Format-Ms $r.Avg_ms))." `
                'Run again with "Compare Office safe mode" to check whether add-ins are the cause.'
        }
    }

    # Office client
    if ($client) {
        if (-not $client.ClickToRun) {
            Add-F 'INFO' 'Office client' 'Click-to-Run configuration not found (MSI Office, or Office not installed).' `
                'Microsoft 365 Apps should be the Click-to-Run version on a supported update channel.'
        }
        foreach ($d in @($client.DisabledItems)) {
            Add-F 'INFO' 'Office add-ins' "$($d.App) has $($d.DisabledItems) item(s) disabled by Office resiliency (crashed or too slow)." `
                'Review File > Options > Add-ins > Disabled Items, and fix or remove the add-in.'
        }
        foreach ($o in @($client.OstFiles)) {
            if ($o.Size_GB -ge 50) {
                Add-F 'CRIT' 'Outlook' "OST file $($o.File) is $($o.Size_GB) GB (default limit is 50 GB)." `
                    'Reduce the Cached Exchange Mode sync window ("Mail to keep offline") and archive old mail.'
            }
            elseif ($o.Size_GB -ge 20) {
                Add-F 'WARN' 'Outlook' "OST file $($o.File) is $($o.Size_GB) GB." `
                    'A large OST slows Outlook. Reduce the sync window ("Mail to keep offline") or archive old mail.'
            }
        }
    }

    # Machine
    $m = $Run.Machine
    if ($m) {
        $topText = (@($m.TopCpu | Select-Object -First 3 | ForEach-Object { "$($_.Process) $($_.CPU_pct)%" }) -join ', ')
        if ($m.CpuLoad_pct -ge 85) {
            Add-F 'WARN' 'Machine' "CPU load is $($m.CpuLoad_pct)% (top: $topText)." 'High CPU makes Office slow regardless of the network. Check the top processes.'
        }
        if ($null -ne $m.MemoryFree_pct -and $m.MemoryFree_pct -lt 10) {
            Add-F 'WARN' 'Machine' "Only $($m.MemoryFree_pct)% memory is free (of $($m.MemoryTotal_GB) GB)." 'Close unused apps or add memory.'
        }
        if ($null -ne $m.SystemDriveFree_pct -and $m.SystemDriveFree_pct -lt 10) {
            Add-F 'WARN' 'Machine' "System drive has $($m.SystemDriveFree_GB) GB ($($m.SystemDriveFree_pct)%) free." 'Free up disk space; OST and Office cache need room.'
        }
        if ($m.Uptime_days -ge 14) {
            Add-F 'INFO' 'Machine' "PC has been running for $($m.Uptime_days) days." 'Restart the PC to finish pending updates.'
        }
        if ($null -ne $m.WifiSignal_pct -and $m.WifiSignal_pct -lt 50) {
            Add-F 'WARN' 'Wi-Fi' "Wi-Fi signal is $($m.WifiSignal_pct)% ($($m.WifiSsid))." 'Move closer to the access point or test with a cable to confirm.'
        }
    }

    # Trend against this PC's history
    foreach ($r in @($results | Where-Object { $null -ne $_.Avg_ms })) {
        $prev = Get-HistoryValues -History $History -Service $r.Service
        if ($prev.Count -ge 3) {
            $base = Get-Median $prev
            if ($base -gt 0 -and $r.Avg_ms -gt (2 * $base) -and ($r.Avg_ms - $base) -gt 100) {
                Add-F 'WARN' 'Trend' "$($r.Service) is $(Format-Ms $r.Avg_ms) now, usually $(Format-Ms ([math]::Round($base, 1))) on this PC." `
                    'Something changed compared with previous runs (network, VPN, proxy, location or service). Compare with the earlier reports.'
            }
        }
    }

    foreach ($r in @($results | Where-Object { $_.LastError -like 'Test error:*' })) {
        Add-F 'INFO' 'Script' "$($r.Service) could not run. $($r.LastError)" `
            'Run the script in Windows PowerShell 5.1 or PowerShell 7 on Windows, as the signed-in user.'
    }

    $problems = @($f | Where-Object { $_.Severity -in 'WARN', 'CRIT' })
    $badRows  = @($results | Where-Object { $_.Status -in 'WARN', 'CRIT', 'DOWN' })
    if ($problems.Count -eq 0 -and $badRows.Count -eq 0) {
        Add-F 'INFO' 'Summary' 'No network, service or client problem was detected in this run.' `
            'If users still see slowness, test the exact workflow (large folders, shared mailboxes, a specific SharePoint site) and collect Office logs.'
    }

    $order = @{ CRIT = 0; WARN = 1; INFO = 2 }
    return @($f | Sort-Object @{ Expression = { $order[$_.Severity] } }, Index | Select-Object Severity, Area, Finding, Recommendation)
}

# ---------------------------------------------------------------------------
# Completion: findings, report, history, alerts
# ---------------------------------------------------------------------------
function Complete-M365Run {
    param($Run, $Job)

    $histPath = Join-Path $Cfg.OutputPath 'history.csv'
    $history  = @()
    if (Test-Path -LiteralPath $histPath) {
        try { $history = @(Import-Csv -LiteralPath $histPath | Where-Object { $_.Computer -eq $env:COMPUTERNAME }) } catch { }
    }

    Send-Event 'Status' 'Analysing results ...'
    $Run.Findings = @(Get-Findings -Run $Run -History $history | Where-Object { $_ })

    $report = Join-Path $Cfg.OutputPath ('M365-Latency-{0}.html' -f $Run.Started.ToString('yyyyMMdd-HHmmss'))
    Export-HtmlReport -Run $Run -History $history -FilePath $report

    $inv  = [Globalization.CultureInfo]::InvariantCulture
    $rows = @($Run.Results | Where-Object { $null -ne $_.Avg_ms } | ForEach-Object {
        [pscustomobject]@{
            Timestamp = $Run.Started.ToString('s')
            Computer  = $env:COMPUTERNAME
            Group     = $_.Group
            Service   = $_.Service
            Avg_ms    = ([double]$_.Avg_ms).ToString('0.0', $inv)
            Status    = $_.Status
        }
    })
    if ($rows.Count -gt 0) {
        try { $rows | Export-Csv -LiteralPath $histPath -Append -NoTypeInformation -Encoding UTF8 -Force } catch { }
    }

    if ($Job.SendAlerts) {
        Send-Event 'Status' 'Sending alerts ...'
        try { $Run.AlertResult = Send-M365Alerts -Run $Run -ReportPath $report -Token $Job.Token }
        catch { $Run.AlertResult = "Alert failed: $($_.Exception.Message)" }
    }
    return $report
}

function Send-M365Alerts {
    param($Run, [string]$ReportPath, [string]$Token)

    $levels = if ($Cfg.AlertLevel -eq 'WARN') { @('WARN', 'CRIT', 'DOWN') } else { @('CRIT', 'DOWN') }
    $bad    = @($Run.Results | Where-Object { $levels -contains $_.Status })
    $badF   = @($Run.Findings | Where-Object { $levels -contains $_.Severity })
    if ($bad.Count -eq 0 -and $badF.Count -eq 0) { return 'No alert needed' }

    $title = "Microsoft 365 latency alert: $env:COMPUTERNAME ($env:USERNAME)"
    $sent  = @()

    if ($Cfg.TeamsWebhookUrl) {
        $facts = @($bad | Select-Object -First 15 | ForEach-Object {
            @{ title = $_.Service; value = "$($_.Status) $(Format-Ms $_.Avg_ms) $($_.LastError)".Trim() }
        })
        $body = @(
            @{ type = 'TextBlock'; size = 'Medium'; weight = 'Bolder'; wrap = $true; text = $title }
            @{ type = 'TextBlock'; wrap = $true; isSubtle = $true; text = "Time: $($Run.Started.ToString('yyyy-MM-dd HH:mm')) | Report: $ReportPath" }
        )
        if ($facts.Count -gt 0) { $body += @{ type = 'FactSet'; facts = $facts } }
        foreach ($x in ($badF | Select-Object -First 5)) {
            $body += @{ type = 'TextBlock'; wrap = $true; text = "**$($x.Severity) $($x.Area):** $($x.Finding)" }
        }
        $card = @{
            type        = 'message'
            attachments = @(@{
                contentType = 'application/vnd.microsoft.card.adaptive'
                content     = @{ '$schema' = 'http://adaptivecards.io/schemas/adaptive-card.json'; type = 'AdaptiveCard'; version = '1.4'; body = $body }
            })
        }
        $json = $card | ConvertTo-Json -Depth 12
        $c = New-HttpClient -TimeoutSec 30
        $r = Invoke-HttpTimed -Client $c -Method 'POST' -Uri $Cfg.TeamsWebhookUrl -Body ([Text.Encoding]::UTF8.GetBytes($json)) -ContentType 'application/json'
        $c.Dispose()
        if ($r.Status -lt 200 -or $r.Status -ge 300) { throw "Teams webhook: $(Get-GraphErrorText $r)" }
        $sent += 'Teams'
    }

    if ($Cfg.AlertEmail) {
        if (-not $Token) { throw 'E-mail alert needs sign-in (Mail.Send)' }
        $enc  = { param($s) [System.Net.WebUtility]::HtmlEncode([string]$s) }
        $rowsHtml = ($bad | ForEach-Object { "<tr><td>$(& $enc $_.Service)</td><td>$($_.Status)</td><td>$(Format-Ms $_.Avg_ms)</td><td>$(& $enc $_.LastError)</td></tr>" }) -join ''
        $fHtml    = ($badF | ForEach-Object { "<li><b>$($_.Severity) $(& $enc $_.Area):</b> $(& $enc $_.Finding) <i>$(& $enc $_.Recommendation)</i></li>" }) -join ''
        $html = "<h3>$(& $enc $title)</h3><table border='1' cellpadding='4' style='border-collapse:collapse'><tr><th>Service</th><th>Status</th><th>Avg</th><th>Error</th></tr>$rowsHtml</table><ul>$fHtml</ul><p>The full report is attached.</p>"

        $msg = @{
            subject      = $title
            body         = @{ contentType = 'HTML'; content = $html }
            toRecipients = @($Cfg.AlertEmail -split '[;,]' | Where-Object { $_.Trim() } | ForEach-Object { @{ emailAddress = @{ address = $_.Trim() } } })
        }
        $bytes = [IO.File]::ReadAllBytes($ReportPath)
        if ($bytes.Length -lt 3MB) {
            $msg.attachments = @(@{
                '@odata.type' = '#microsoft.graph.fileAttachment'
                name          = [IO.Path]::GetFileName($ReportPath)
                contentType   = 'text/html'
                contentBytes  = [Convert]::ToBase64String($bytes)
            })
        }
        $json = @{ message = $msg; saveToSentItems = $true } | ConvertTo-Json -Depth 12
        $c = New-HttpClient -TimeoutSec 60
        $r = Invoke-HttpTimed -Client $c -Method 'POST' -Uri 'https://graph.microsoft.com/v1.0/me/sendMail' -Token $Token `
            -Body ([Text.Encoding]::UTF8.GetBytes($json)) -ContentType 'application/json'
        $c.Dispose()
        if ($r.Status -ne 202) { throw "sendMail: $(Get-GraphErrorText $r)" }
        $sent += 'e-mail'
    }

    if ($sent.Count -eq 0) { return 'No alert channel configured' }
    return "Alert sent ($($sent -join ', '))"
}

# ---------------------------------------------------------------------------
# HTML report
# ---------------------------------------------------------------------------
function New-Sparkline {
    param([double[]]$Values)
    if (-not $Values -or $Values.Count -lt 2) { return '' }
    $inv = [Globalization.CultureInfo]::InvariantCulture
    $w = 110; $h = 22
    $min = ($Values | Measure-Object -Minimum).Minimum
    $max = ($Values | Measure-Object -Maximum).Maximum
    $range = [math]::Max(1, $max - $min)
    $pts = @(); $lx = 0; $ly = 0
    for ($i = 0; $i -lt $Values.Count; $i++) {
        $lx = [math]::Round($i * ($w - 6) / ($Values.Count - 1) + 3, 1)
        $ly = [math]::Round($h - 3 - (($Values[$i] - $min) / $range * ($h - 6)), 1)
        $pts += $lx.ToString($inv) + ',' + $ly.ToString($inv)
    }
    "<svg width='$w' height='$h' viewBox='0 0 $w $h'><polyline fill='none' stroke='#2f7ed8' stroke-width='1.5' points='$($pts -join ' ')'/><circle cx='$($lx.ToString($inv))' cy='$($ly.ToString($inv))' r='2.5' fill='#1f3b5a'/></svg>"
}

function Export-HtmlReport {
    param($Run, $History, [string]$FilePath)

    $inv = [Globalization.CultureInfo]::InvariantCulture
    function Enc([object]$Value) { [System.Net.WebUtility]::HtmlEncode([string]$Value) }
    function Num([object]$Value) {
        if ($null -eq $Value -or $Value -eq '') { return 'n/a' }
        return ([double]$Value).ToString('0.0', [Globalization.CultureInfo]::InvariantCulture)
    }
    function Badge([string]$Level) { "<span class='badge b-$Level'>$Level</span>" }
    function Table($Objects, [string[]]$Columns) {
        $rows = @($Objects)
        if ($rows.Count -eq 0) { return '<p class="muted">No data.</p>' }
        $head = ($Columns | ForEach-Object { "<th>$(Enc $_)</th>" }) -join ''
        $body = foreach ($o in $rows) {
            '<tr>' + (($Columns | ForEach-Object { "<td>$(Enc $o.$_)</td>" }) -join '') + '</tr>'
        }
        "<table><thead><tr>$head</tr></thead><tbody>$($body -join "`n")</tbody></table>"
    }

    $results = @($Run.Results)
    $counts  = @{ OK = 0; WARN = 0; CRIT = 0; DOWN = 0; SKIPPED = 0 }
    foreach ($r in $results) { if ($counts.ContainsKey($r.Status)) { $counts[$r.Status]++ } }
    $fCounts = @{ CRIT = 0; WARN = 0; INFO = 0 }
    foreach ($x in @($Run.Findings | Where-Object { $_ })) { $fCounts[$x.Severity]++ }

    # Findings
    $findRows = foreach ($x in @($Run.Findings | Where-Object { $_ })) {
        "<tr><td>$(Badge $x.Severity)</td><td>$(Enc $x.Area)</td><td>$(Enc $x.Finding)</td><td>$(Enc $x.Recommendation)</td></tr>"
    }
    $findingsHtml = if ($findRows) {
        "<table><thead><tr><th>Severity</th><th>Area</th><th>Finding</th><th>Recommendation</th></tr></thead><tbody>$($findRows -join "`n")</tbody></table>"
    } else { '<p class="muted">No findings.</p>' }

    # Results with baseline and trend
    $resRows = foreach ($r in $results) {
        $prev = Get-HistoryValues -History $History -Service $r.Service
        $base = Get-Median $prev
        $baseText = 'n/a'; $deltaText = ''; $spark = ''
        if ($null -ne $base -and $null -ne $r.Avg_ms) {
            $baseText = Num $base
            if ($base -gt 0) {
                $d = ($r.Avg_ms - $base) / $base * 100
                $cls = if ($d -ge 50) { 'up' } elseif ($d -le -20) { 'down' } else { '' }
                $deltaText = "<span class='$cls'>" + $(if ($d -ge 0) { '+' } else { '' }) + $d.ToString('0', $inv) + '%</span>'
            }
            $spark = New-Sparkline -Values (@($prev) + [double]$r.Avg_ms)
        }
        $failText = if ($r.Status -eq 'SKIPPED') { '-' } else { "$($r.Failures) / $($r.Samples)" }
        $code = if ($null -ne $r.HttpStatus) { $r.HttpStatus } else { '' }
        @"
<tr>
  <td>$(Enc $r.Group)</td>
  <td><b>$(Enc $r.Service)</b><br><span class="mono">$(Enc $r.Endpoint)</span></td>
  <td class="num">$failText</td>
  <td class="num">$(Num $r.DNS_ms)</td>
  <td class="num">$(Num $r.TCP_ms)</td>
  <td class="num"><b>$(Num $r.Avg_ms)</b></td>
  <td class="num">$(Num $r.Min_ms) / $(Num $r.Max_ms)</td>
  <td class="num">$code</td>
  <td>$(Badge $r.Status)</td>
  <td class="num">$baseText</td>
  <td class="num">$deltaText</td>
  <td>$spark</td>
  <td class="small">$(Enc $r.Detail)<div class="err">$(Enc $r.LastError)</div></td>
</tr>
"@
    }

    # Service health
    $healthHtml = ''
    if ($Run.Health) {
        $svc = foreach ($s in @($Run.Health.Services)) { "<tr><td>$(Enc $s.Service)</td><td>$(Enc $s.Status)</td><td>$(Badge $s.Level)</td></tr>" }
        $iss = foreach ($i in @($Run.Health.Issues)) {
            "<tr><td class='mono'>$(Enc $i.Id)</td><td>$(Enc $i.Service)</td><td>$(Enc $i.Classification)</td><td>$(Enc $i.Title)</td><td>$(Enc $i.Start)</td><td>$(Enc $i.Status)</td></tr>"
        }
        if (-not $iss) { $iss = '<tr><td colspan="6">No active issues.</td></tr>' }
        $healthHtml = @"
<details open><summary>Service health (Microsoft Graph)</summary>
<table><thead><tr><th>Service</th><th>Health status</th><th>Level</th></tr></thead><tbody>$($svc -join "`n")</tbody></table>
<h3>Active issues</h3>
<table><thead><tr><th>ID</th><th>Service</th><th>Classification</th><th>Title</th><th>Started</th><th>Status</th></tr></thead><tbody>$($iss -join "`n")</tbody></table>
</details>
"@
    }
    elseif ($Run.HealthError) {
        $healthHtml = "<details open><summary>Service health</summary><p class='err'>$(Enc $Run.HealthError)</p></details>"
    }

    # Office client
    $clientHtml = ''
    if ($Run.Client) {
        $c = $Run.Client
        $c2r = if ($c.ClickToRun) { Table @($c.ClickToRun) @('Version', 'Channel', 'Platform', 'Products') } else { '<p class="muted">Click-to-Run not found.</p>' }
        $addins = Table (@($c.AddIns) | Sort-Object App, @{ Expression = 'Startup'; Descending = $true }, Name) @('App', 'Name', 'State', 'LoadBehavior', 'Scope', 'ProgId')
        $clientHtml = @"
<details open><summary>Office client and add-ins</summary>
$c2r
<p>New Teams: $(Enc $(if ($c.NewTeams) { $c.NewTeams } else { 'not installed' })) &nbsp;|&nbsp; New Outlook: $(Enc $(if ($c.NewOutlook) { $c.NewOutlook } else { 'not installed' }))</p>
<h3>Add-ins</h3>
$addins
<h3>Disabled by Office resiliency</h3>
$(Table @($c.DisabledItems) @('App', 'DisabledItems'))
<h3>Outlook data files (OST)</h3>
$(Table @($c.OstFiles) @('File', 'Size_GB', 'LastWrite'))
</details>
"@
    }

    # Network path
    $netHtml = ''
    if ($Run.Network) {
        $n = $Run.Network
        $vpnText = if (@($n.Vpn).Count) { Enc (@($n.Vpn) -join ', ') } else { 'none detected' }
        $netHtml = @"
<details open><summary>Network path</summary>
<p><b>VPN:</b> $vpnText</p>
<p><b>User proxy:</b> enabled=$(Enc $n.UserProxy.Enabled), server=$(Enc $n.UserProxy.Server), PAC=$(Enc $n.UserProxy.AutoConfigUrl)</p>
<p><b>WinHTTP proxy:</b></p><pre>$(Enc $n.WinHttpProxy)</pre>
<h3>Endpoints</h3>
$(Table @($n.Endpoints) @('Host', 'Category', 'Proxy', 'IP', 'FrontDoor'))
<h3>Adapters, DNS and gateway</h3>
$(Table @($n.Adapters) @('Name', 'InterfaceDescription', 'LinkSpeed', 'MediaType'))
$(Table @($n.DnsServers) @('Interface', 'Servers'))
$(Table @($n.Gateways) @('Interface', 'IPv4', 'Gateway'))
</details>
"@
    }

    # Machine
    $machHtml = ''
    if ($Run.Machine) {
        $m = $Run.Machine
        $machHtml = @"
<details open><summary>Machine health</summary>
$(Table @($m) @('OS', 'CpuLoad_pct', 'Cores', 'MemoryTotal_GB', 'MemoryFree_pct', 'SystemDriveFree_GB', 'SystemDriveFree_pct', 'Uptime_days', 'WifiSsid', 'WifiSignal_pct'))
<h3>Top CPU processes</h3>
$(Table @($m.TopCpu) @('Process', 'CPU_pct', 'Memory_MB'))
</details>
"@
    }

    # Traceroutes
    $traceHtml = ''
    if (@($Run.Traces).Count) {
        $parts = foreach ($t in @($Run.Traces)) {
            $title = "$(Enc $t.Host) ($(Enc $t.Target)) - " + $(if ($t.Reached) { 'destination reached' } else { 'destination did not answer (ICMP is often blocked at the Microsoft edge)' })
            $errText = if ($t.PSObject.Properties['Error'] -and $t.Error) { "<p class='err'>$(Enc $t.Error)</p>" } else { '' }
            "<h3>$title</h3>$errText" + (Table @($t.Hops) @('Hop', 'Address', 'Avg_ms', 'Loss_pct'))
        }
        $traceHtml = "<details open><summary>Traceroute</summary>$($parts -join "`n")</details>"
    }

    $generated  = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $tenantText = if ($Run.Tenant) { Enc $Run.Tenant } else { 'not specified' }
    $signText   = if ($Run.SignedIn) { 'signed in' + $(if ($Run.Account) { ' as ' + (Enc $Run.Account) } else { '' }) } else { 'not signed in' }
    $cancelText = if ($Run.Cancelled) { "<p class='err'><b>Run was cancelled. Results are partial.</b></p>" } else { '' }

    $html = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>Microsoft 365 Latency Report - $(Enc $env:COMPUTERNAME)</title>
<style>
  body { font-family: 'Segoe UI', Arial, sans-serif; margin: 24px; color: #222; background: #f5f7fa; }
  h1 { margin: 0 0 4px; font-size: 22px; }
  h2 { margin: 26px 0 8px; font-size: 17px; }
  h3 { margin: 16px 0 6px; font-size: 14px; }
  .meta { color: #555; font-size: 13px; margin-bottom: 18px; line-height: 1.6; }
  .cards { display: flex; gap: 12px; margin-bottom: 18px; flex-wrap: wrap; }
  .card { background: #fff; border-radius: 8px; padding: 10px 16px; min-width: 100px; box-shadow: 0 1px 3px rgba(0,0,0,.1); font-size: 13px; }
  .card b { display: block; font-size: 22px; }
  .c-OK { color: #0b6623; } .c-WARN { color: #9a6b00; } .c-CRIT { color: #9c0006; } .c-DOWN { color: #c00000; } .c-SKIPPED, .c-INFO { color: #555; }
  table { width: 100%; border-collapse: collapse; background: #fff; box-shadow: 0 1px 3px rgba(0,0,0,.1); margin-bottom: 10px; }
  th, td { padding: 7px 9px; border-bottom: 1px solid #e5e8ec; text-align: left; font-size: 13px; vertical-align: top; }
  th { background: #1f3b5a; color: #fff; font-weight: 600; }
  td.num { text-align: right; font-variant-numeric: tabular-nums; white-space: nowrap; }
  .mono, pre { font-family: Consolas, monospace; font-size: 12px; color: #444; }
  pre { background: #fff; padding: 8px; white-space: pre-wrap; }
  .badge { padding: 2px 8px; border-radius: 12px; font-weight: 600; font-size: 12px; white-space: nowrap; }
  .b-OK { background: #c6efce; color: #0b6623; }
  .b-WARN { background: #ffeb9c; color: #7a5b00; }
  .b-CRIT { background: #ffc7ce; color: #9c0006; }
  .b-DOWN { background: #c00000; color: #fff; }
  .b-SKIPPED { background: #e4e7eb; color: #555; }
  .b-INFO { background: #dbe9f7; color: #1f3b5a; }
  .up { color: #9c0006; font-weight: 600; } .down { color: #0b6623; }
  .err { color: #9c0006; font-size: 12px; word-break: break-word; }
  .small { font-size: 12px; max-width: 320px; }
  .muted, .note { color: #666; font-size: 12px; }
  details { background: #fff; border-radius: 8px; padding: 6px 12px; margin: 14px 0; box-shadow: 0 1px 3px rgba(0,0,0,.08); }
  summary { font-weight: 600; font-size: 15px; cursor: pointer; padding: 6px 0; }
</style>
</head>
<body>
<h1>Microsoft 365 Latency Report</h1>
<div class="meta">
  Generated: $generated &nbsp;|&nbsp; Computer: $(Enc $env:COMPUTERNAME) &nbsp;|&nbsp; User: $(Enc $env:USERNAME) &nbsp;|&nbsp; Tenant: $tenantText &nbsp;|&nbsp; Graph: $signText<br>
  Samples per test: $($Run.Samples) &nbsp;|&nbsp; Thresholds: network WARN &ge; $($Cfg.WarnMs) ms, CRIT &ge; $($Cfg.CritMs) ms; signed-in WARN &ge; $($Cfg.PerfWarnMs) ms, CRIT &ge; $($Cfg.PerfCritMs) ms;
  apps WARN &ge; $($Cfg.AppWarnMs) ms, CRIT &ge; $($Cfg.AppCritMs) ms; OneDrive WARN &lt; $($Cfg.MinMbpsWarn) Mbps, CRIT &lt; $($Cfg.MinMbpsCrit) Mbps
</div>
$cancelText
<div class="cards">
  <div class="card c-OK">OK<b>$($counts.OK)</b></div>
  <div class="card c-WARN">WARN<b>$($counts.WARN)</b></div>
  <div class="card c-CRIT">CRIT<b>$($counts.CRIT)</b></div>
  <div class="card c-DOWN">DOWN<b>$($counts.DOWN)</b></div>
  <div class="card c-SKIPPED">SKIPPED<b>$($counts.SKIPPED)</b></div>
  <div class="card c-CRIT">Findings CRIT<b>$($fCounts.CRIT)</b></div>
  <div class="card c-WARN">Findings WARN<b>$($fCounts.WARN)</b></div>
</div>

<h2>Findings and recommendations</h2>
$findingsHtml

<h2>Results</h2>
<table>
<thead><tr>
  <th>Group</th><th>Test</th><th>Failed / samples</th><th>DNS (ms)</th><th>TCP (ms)</th><th>Avg (ms)</th><th>Min / max (ms)</th>
  <th>HTTP</th><th>Status</th><th>Baseline (ms)</th><th>vs baseline</th><th>Trend</th><th>Detail / error</th>
</tr></thead>
<tbody>
$($resRows -join "`n")
</tbody>
</table>

$healthHtml
$clientHtml
$netHtml
$machHtml
$traceHtml

<p class="note">
  Network rows: Avg is HTTPS time to first byte through the system proxy (DNS, TCP and TLS included). TCP is a direct connect test.
  Service rows: signed-in Microsoft Graph requests on a reused connection. App rows: time from launch until the main window with a title appears.
  Baseline is the median of the last 20 runs on this computer. Results describe this computer's path to Microsoft 365
  (ISP, VPN, proxy, DNS), not the service SLA.
</p>
<p class="note">Contribute by Mr.Abdulloh Etaeluengoh</p>
</body>
</html>
"@

    Set-Content -LiteralPath $FilePath -Value $html -Encoding UTF8
}

# ---------------------------------------------------------------------------
# Support bundle and text details
# ---------------------------------------------------------------------------
function New-SupportBundle {
    param($Run, [string]$ReportPath)

    $stamp = $Run.Started.ToString('yyyyMMdd-HHmmss')
    $tmp   = Join-Path ([IO.Path]::GetTempPath()) ("M365Bundle-" + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tmp -Force | Out-Null
    try {
        if ($ReportPath -and (Test-Path -LiteralPath $ReportPath)) { Copy-Item -LiteralPath $ReportPath -Destination $tmp }
        $Run.Results  | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $tmp 'results.json') -Encoding UTF8
        $Run.Findings | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $tmp 'findings.json') -Encoding UTF8
        if ($Run.Client)  { $Run.Client  | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $tmp 'office-client.json') -Encoding UTF8 }
        if ($Run.Machine) { $Run.Machine | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $tmp 'machine.json') -Encoding UTF8 }
        if ($Run.Health)  { $Run.Health  | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $tmp 'service-health.json') -Encoding UTF8 }
        if (@($Run.Traces).Count) { $Run.Traces | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $tmp 'traceroute.json') -Encoding UTF8 }
        if ($Run.Network) {
            $Run.Network | Select-Object * -ExcludeProperty IpConfig | ConvertTo-Json -Depth 6 |
                Set-Content -LiteralPath (Join-Path $tmp 'network.json') -Encoding UTF8
            Set-Content -LiteralPath (Join-Path $tmp 'ipconfig-all.txt') -Value $Run.Network.IpConfig -Encoding UTF8
            Set-Content -LiteralPath (Join-Path $tmp 'winhttp-proxy.txt') -Value $Run.Network.WinHttpProxy -Encoding UTF8
        }
        $hist = Join-Path $Cfg.OutputPath 'history.csv'
        if (Test-Path -LiteralPath $hist) { Copy-Item -LiteralPath $hist -Destination $tmp }

        $zip = Join-Path $Cfg.OutputPath ("M365-SupportBundle-$($env:COMPUTERNAME)-$stamp.zip")
        Compress-Archive -Path (Join-Path $tmp '*') -DestinationPath $zip -Force
        return $zip
    }
    finally {
        Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Format-RunDetails {
    param($Run)
    $sb = New-Object System.Text.StringBuilder
    function Add-Section([string]$Title, $Obj) {
        [void]$sb.AppendLine("==== $Title ====")
        if ($null -ne $Obj -and @($Obj).Count -gt 0) {
            [void]$sb.AppendLine((($Obj | Format-Table -AutoSize -Wrap | Out-String -Width 220).TrimEnd()))
        }
        else { [void]$sb.AppendLine('(none)') }
        [void]$sb.AppendLine()
    }

    if ($Run.AlertResult) { [void]$sb.AppendLine("Alert: $($Run.AlertResult)`r`n") }
    if ($Run.Client) {
        Add-Section 'Office Click-to-Run' $Run.Client.ClickToRun
        Add-Section 'Office add-ins' (@($Run.Client.AddIns) | Select-Object App, Name, State, Scope)
        Add-Section 'Disabled by Office resiliency' $Run.Client.DisabledItems
        Add-Section 'Outlook OST files' $Run.Client.OstFiles
    }
    if ($Run.Network) {
        [void]$sb.AppendLine("==== Network ====")
        [void]$sb.AppendLine("VPN: " + $(if (@($Run.Network.Vpn).Count) { @($Run.Network.Vpn) -join ', ' } else { 'none detected' }))
        [void]$sb.AppendLine("User proxy: enabled=$($Run.Network.UserProxy.Enabled) server=$($Run.Network.UserProxy.Server) PAC=$($Run.Network.UserProxy.AutoConfigUrl)")
        [void]$sb.AppendLine("WinHTTP: $($Run.Network.WinHttpProxy)")
        [void]$sb.AppendLine()
        Add-Section 'Endpoint path' $Run.Network.Endpoints
        Add-Section 'DNS servers' $Run.Network.DnsServers
        Add-Section 'Gateways' $Run.Network.Gateways
    }
    if ($Run.Machine) {
        Add-Section 'Machine' ($Run.Machine | Select-Object * -ExcludeProperty TopCpu)
        Add-Section 'Top CPU processes' $Run.Machine.TopCpu
    }
    foreach ($t in @($Run.Traces)) { Add-Section "Traceroute $($t.Host) ($($t.Target))" $t.Hops }
    return $sb.ToString()
}

} # end of $CoreScript

. $CoreScript

# =============================================================================
# Microsoft Graph sign-in (main session only)
# =============================================================================
function Get-GraphScopes {
    $s = @('User.Read', 'Organization.Read.All', 'ServiceHealth.Read.All', 'Mail.ReadBasic',
           'Files.ReadWrite', 'Sites.Read.All', 'Team.ReadBasic.All')
    if ($Cfg.AlertEmail) { $s += 'Mail.Send' }
    return $s
}

function Connect-M365Graph {
    param([switch]$UseDeviceCode)
    if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)) {
        throw 'Module Microsoft.Graph.Authentication is missing. Install it with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser'
    }
    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
    $connectArgs = @{ Scopes = (Get-GraphScopes); NoWelcome = $true }
    if ($UseDeviceCode) { $connectArgs['UseDeviceAuthentication'] = $true }
    Connect-MgGraph @connectArgs | Out-Null
    return (Get-MgContext).Account
}

# Reads the current access token from the Graph SDK session, so the tests can call
# Graph directly (no SDK overhead in the timing, and usable from the worker runspace).
function Get-GraphAccessToken {
    $resp = Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/me?$select=id' -OutputType HttpResponseMessage
    $token = $resp.RequestMessage.Headers.Authorization.Parameter
    $resp.Dispose()
    if (-not $token) { throw 'Could not read the access token from the Graph session' }
    return $token
}

# =============================================================================
# GUI (main thread). Tests run in a background runspace.
# =============================================================================
function New-Grid {
    param([string[]]$Columns)
    $g = New-Object System.Windows.Forms.DataGridView
    $g.Dock                = 'Fill'
    $g.ReadOnly            = $true
    $g.AllowUserToAddRows  = $false
    $g.RowHeadersVisible   = $false
    $g.SelectionMode       = 'FullRowSelect'
    $g.AutoSizeColumnsMode = 'Fill'
    $g.BackgroundColor     = [System.Drawing.Color]::White
    foreach ($c in $Columns) { [void]$g.Columns.Add($c, $c) }

    $g.Add_CellFormatting({
        param($sender, $e)
        $col = $sender.Columns[$e.ColumnIndex].Name
        if ($col -in 'Status', 'Level', 'Severity' -and $e.Value) {
            switch ([string]$e.Value) {
                'OK'      { $e.CellStyle.BackColor = [System.Drawing.Color]::FromArgb(198, 239, 206) }
                'WARN'    { $e.CellStyle.BackColor = [System.Drawing.Color]::FromArgb(255, 235, 156) }
                'CRIT'    { $e.CellStyle.BackColor = [System.Drawing.Color]::FromArgb(255, 199, 206) }
                'SKIPPED' { $e.CellStyle.BackColor = [System.Drawing.Color]::FromArgb(230, 230, 230) }
                'INFO'    { $e.CellStyle.BackColor = [System.Drawing.Color]::FromArgb(219, 233, 247) }
                'DOWN'    {
                    $e.CellStyle.BackColor = [System.Drawing.Color]::FromArgb(192, 0, 0)
                    $e.CellStyle.ForeColor = [System.Drawing.Color]::White
                }
            }
        }
    })
    return $g
}

function Add-ResultRow {
    param($r)
    [void]$script:grid.Rows.Add([object[]]@(
        $r.Group, $r.Service, $r.Endpoint, "$($r.Failures)/$($r.Samples)",
        $r.DNS_ms, $r.TCP_ms, $r.Avg_ms, $r.Min_ms, $r.Max_ms,
        $r.HttpStatus, $r.Status, $r.Detail, $r.LastError))
}

function Show-RunDetails {
    param($Run)
    $script:healthGrid.Rows.Clear()
    $script:issueGrid.Rows.Clear()
    $script:findGrid.Rows.Clear()
    if (-not $Run) { return }
    if ($Run.Health) {
        foreach ($s in @($Run.Health.Services)) { [void]$script:healthGrid.Rows.Add([object[]]@($s.Service, $s.Status, $s.Level)) }
        foreach ($i in @($Run.Health.Issues)) {
            [void]$script:issueGrid.Rows.Add([object[]]@($i.Id, $i.Service, $i.Classification, $i.Title, $i.Start, $i.Status))
        }
    }
    foreach ($x in @($Run.Findings | Where-Object { $_ })) {
        [void]$script:findGrid.Rows.Add([object[]]@($x.Severity, $x.Area, $x.Finding, $x.Recommendation))
    }
    $script:txtDetails.Text = Format-RunDetails $Run
}

function Set-MenuChecks {
    param([ValidateSet('All', 'None', 'Network', 'Apps', 'Service')][string]$Mode)
    for ($i = 0; $i -lt $script:menuItems.Count; $i++) {
        $g = $script:menuItems[$i].Group
        $on = switch ($Mode) {
            'All'     { $true }
            'None'    { $false }
            'Network' { $g -in 'Network', 'Diagnostics' }
            'Apps'    { $g -in 'App', 'Diagnostics' }
            'Service' { $script:menu.GetItemChecked($i) -or $g -eq 'Service' }
        }
        $script:menu.SetItemChecked($i, [bool]$on)
    }
}

function Read-WorkerQueue {
    $evt = $null
    while ($script:sync.Queue.TryDequeue([ref]$evt)) {
        switch ($evt.Type) {
            'Status'   { $script:statusLabel.Text = [string]$evt.Data }
            'Row'      { Add-ResultRow $evt.Data }
            'Progress' {
                $max = [math]::Max(1, [int]$evt.Data.Max)
                $script:progress.Maximum = $max
                $script:progress.Value   = [math]::Min([int]$evt.Data.Value, $max)
            }
        }
    }
}

function Set-RunningState {
    param([bool]$Running)
    $script:btnRun.Enabled    = -not $Running
    $script:btnCancel.Enabled = $Running
    $script:btnOpen.Enabled   = (-not $Running) -and [bool]$script:lastReport
    $script:btnBundle.Enabled = (-not $Running) -and [bool]$script:lastRun
    $script:btnSignIn.Enabled = (-not $Running) -and (-not $script:signedIn)
    $script:menu.Enabled      = -not $Running
}

function Start-GuiRun {
    $tenant  = $script:txtTenant.Text.Trim()
    $catalog = @(Get-TestCatalog -Tenant $tenant)
    $names   = @($script:menu.CheckedIndices | ForEach-Object { $script:menuItems[$_].Name })
    $selected = @($catalog | Where-Object { $names -contains $_.Name })
    if ($selected.Count -eq 0) { $script:statusLabel.Text = 'Nothing selected. Tick at least one test in the menu.'; return }

    $token = $null
    if ($script:signedIn -and ($selected | Where-Object { $_.Group -eq 'Service' })) {
        try { $token = Get-GraphAccessToken }
        catch { $script:statusLabel.Text = "Could not get a Graph token: $($_.Exception.Message)"; return }
    }

    $job = @{
        Items       = $selected
        Tenant      = $tenant
        Samples     = [int]$script:numSamples.Value
        Token       = $token
        Account     = $script:account
        CompareSafe = $script:chkSafe.Checked
        TraceSlow   = $script:chkTrace.Checked
        SendAlerts  = $script:chkAlert.Checked
        PathHosts   = @($catalog | Where-Object { $_.Url } | ForEach-Object { ([uri]$_.Url).Host })
    }

    $script:grid.Rows.Clear()
    $script:lastRun = $null; $script:lastReport = $null
    Show-RunDetails $null
    $script:txtDetails.Text = ''

    $script:sync = [hashtable]::Synchronized(@{
        Queue = New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]'
        Cancel = $false; Run = $null; ReportPath = $null; Error = $null
    })

    $rs = [runspacefactory]::CreateRunspace()
    $rs.Open()
    $rs.SessionStateProxy.SetVariable('Sync', $script:sync)
    $rs.SessionStateProxy.SetVariable('Cfg', $Cfg)
    $rs.SessionStateProxy.SetVariable('Job', $job)

    $worker = @'
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
Add-Type -AssemblyName System.Net.Http
try {
    $run = Invoke-M365Run -Job $Job
    $Sync.Run = $run
    $Sync.ReportPath = Complete-M365Run -Run $run -Job $Job
}
catch {
    $Sync.Error = "$($_.Exception.Message) $($_.InvocationInfo.PositionMessage)"
}
'@
    $ps = [powershell]::Create()
    $ps.Runspace = $rs
    [void]$ps.AddScript($CoreScript.ToString() + "`n" + $worker)

    $script:rs = $rs
    $script:ps = $ps
    $script:handle = $ps.BeginInvoke()
    Set-RunningState $true
    $script:statusLabel.Text = 'Running ...'
    $script:timer.Start()
}

function Complete-GuiRun {
    $script:timer.Stop()
    try { [void]$script:ps.EndInvoke($script:handle) } catch { }
    Read-WorkerQueue
    $script:ps.Dispose()
    $script:rs.Close()
    $script:rs.Dispose()
    $script:handle = $null

    $run = $script:sync.Run
    $script:lastRun    = $run
    $script:lastReport = $script:sync.ReportPath
    Show-RunDetails $run

    if ($script:sync.Error) {
        $script:statusLabel.Text = "Run failed: $($script:sync.Error)"
    }
    else {
        $state  = if ($run -and $run.Cancelled) { 'Cancelled (partial results)' } else { 'Finished' }
        $alert  = if ($run -and $run.AlertResult) { " | $($run.AlertResult)" } else { '' }
        $nFind  = @($run.Findings | Where-Object { $_.Severity -in 'WARN', 'CRIT' }).Count
        $script:statusLabel.Text = "$state $(Get-Date -Format 'HH:mm:ss'). $nFind finding(s) to check. Report: $($script:lastReport)$alert"
        if ($nFind -gt 0) { $script:tabs.SelectedTab = $script:tabFind }
    }
    $script:progress.Value = 0
    Set-RunningState $false
}

function Show-LatencyGui {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $script:lastRun    = $null
    $script:lastReport = $null
    $script:signedIn   = $false
    $script:account    = $null
    $script:handle     = $null

    $form = New-Object System.Windows.Forms.Form
    $form.Text          = 'Microsoft 365 Latency Monitor  |  Contribute by Mr.Abdulloh Etaeluengoh'
    $form.Size          = New-Object System.Drawing.Size(1280, 720)
    $form.StartPosition = 'CenterScreen'
    $form.Font          = New-Object System.Drawing.Font('Segoe UI', 9)

    # ---- Tabs -------------------------------------------------------------
    $script:grid = New-Grid -Columns 'Group', 'Service', 'Endpoint', 'Fail/Total', 'DNS_ms', 'TCP_ms', 'Avg_ms',
                                     'Min_ms', 'Max_ms', 'HTTP', 'Status', 'Detail', 'LastError'
    $script:findGrid   = New-Grid -Columns 'Severity', 'Area', 'Finding', 'Recommendation'
    $script:healthGrid = New-Grid -Columns 'Service', 'Health status', 'Level'
    $script:issueGrid  = New-Grid -Columns 'ID', 'Service', 'Classification', 'Title', 'Started', 'Status'
    $script:findGrid.DefaultCellStyle.WrapMode = 'True'
    $script:findGrid.AutoSizeRowsMode = 'AllCells'

    $split = New-Object System.Windows.Forms.SplitContainer
    $split.Dock        = 'Fill'
    $split.Orientation = 'Horizontal'
    $split.Panel1.Controls.Add($script:healthGrid)
    $split.Panel2.Controls.Add($script:issueGrid)

    $script:txtDetails = New-Object System.Windows.Forms.TextBox
    $script:txtDetails.Multiline  = $true
    $script:txtDetails.ReadOnly   = $true
    $script:txtDetails.ScrollBars = 'Both'
    $script:txtDetails.WordWrap   = $false
    $script:txtDetails.Dock       = 'Fill'
    $script:txtDetails.Font       = New-Object System.Drawing.Font('Consolas', 9)

    $tabRes = New-Object System.Windows.Forms.TabPage -ArgumentList 'Results'
    $tabRes.Controls.Add($script:grid)
    $script:tabFind = New-Object System.Windows.Forms.TabPage -ArgumentList 'Findings'
    $script:tabFind.Controls.Add($script:findGrid)
    $tabHealth = New-Object System.Windows.Forms.TabPage -ArgumentList 'Service health'
    $tabHealth.Controls.Add($split)
    $tabDet = New-Object System.Windows.Forms.TabPage -ArgumentList 'Client / network / machine'
    $tabDet.Controls.Add($script:txtDetails)

    $script:tabs = New-Object System.Windows.Forms.TabControl
    $script:tabs.Dock = 'Fill'
    foreach ($t in $tabRes, $script:tabFind, $tabHealth, $tabDet) { [void]$script:tabs.TabPages.Add($t) }

    # ---- Left menu --------------------------------------------------------
    $script:menuItems = @(Get-TestCatalog -Tenant '')
    $script:menu = New-Object System.Windows.Forms.CheckedListBox
    $script:menu.Dock         = 'Fill'
    $script:menu.CheckOnClick = $true
    foreach ($it in $script:menuItems) {
        [void]$script:menu.Items.Add("[$($it.Group)] $($it.Name)", [bool]$it.DefaultOn)
    }

    $menuButtons = New-Object System.Windows.Forms.FlowLayoutPanel
    $menuButtons.Dock    = 'Bottom'
    $menuButtons.Height  = 70
    $menuButtons.Padding = New-Object System.Windows.Forms.Padding(4, 4, 4, 0)
    foreach ($def in @(@('All', 'All'), @('None', 'None'), @('Network', 'Network'), @('Office apps', 'Apps'), @('+ Service', 'Service'))) {
        $b = New-Object System.Windows.Forms.Button
        $b.Text  = $def[0]
        $b.Tag   = $def[1]
        $b.Width = 88
        $b.Add_Click({ param($s, $e) Set-MenuChecks -Mode $s.Tag })
        $menuButtons.Controls.Add($b)
    }

    $menuLabel = New-Object System.Windows.Forms.Label
    $menuLabel.Text    = 'Select tests:'
    $menuLabel.Dock    = 'Top'
    $menuLabel.Height  = 24
    $menuLabel.Padding = New-Object System.Windows.Forms.Padding(4, 6, 0, 0)

    $leftPanel = New-Object System.Windows.Forms.Panel
    $leftPanel.Dock  = 'Left'
    $leftPanel.Width = 300
    $leftPanel.Controls.Add($script:menu)
    $leftPanel.Controls.Add($menuButtons)
    $leftPanel.Controls.Add($menuLabel)

    # ---- Toolbar ----------------------------------------------------------
    $top = New-Object System.Windows.Forms.FlowLayoutPanel
    $top.Dock         = 'Top'
    $top.Height       = 76
    $top.WrapContents = $true
    $top.Padding      = New-Object System.Windows.Forms.Padding(8, 6, 8, 0)

    function New-Label([string]$Text) {
        $l = New-Object System.Windows.Forms.Label
        $l.Text = $Text; $l.AutoSize = $true
        $l.Margin = New-Object System.Windows.Forms.Padding(6, 7, 2, 0)
        return $l
    }
    function New-Button([string]$Text, [int]$Width = 100) {
        $b = New-Object System.Windows.Forms.Button
        $b.Text = $Text; $b.Width = $Width
        return $b
    }

    $script:txtTenant = New-Object System.Windows.Forms.TextBox
    $script:txtTenant.Width = 130
    $script:txtTenant.Text  = $TenantName

    $script:numSamples = New-Object System.Windows.Forms.NumericUpDown
    $script:numSamples.Minimum = 1; $script:numSamples.Maximum = 20; $script:numSamples.Value = $Samples
    $script:numSamples.Width   = 55

    $script:btnSignIn = New-Button 'Sign in'
    $script:btnSignIn.Add_Click({
        try {
            $script:statusLabel.Text = 'Signing in to Microsoft Graph (check the browser or sign-in window) ...'
            [System.Windows.Forms.Application]::DoEvents()
            $script:account  = Connect-M365Graph -UseDeviceCode:$UseDeviceCode
            $script:signedIn = $true
            $script:btnSignIn.Text    = 'Signed in'
            $script:btnSignIn.Enabled = $false
            Set-MenuChecks -Mode 'Service'
            $script:statusLabel.Text = "Signed in as $($script:account). [Service] tests were ticked."
        }
        catch { $script:statusLabel.Text = "Sign-in failed: $($_.Exception.Message)" }
    })

    $script:btnRun = New-Button 'Run test'
    $script:btnRun.Add_Click({ Start-GuiRun })

    $script:btnCancel = New-Button 'Cancel' 80
    $script:btnCancel.Enabled = $false
    $script:btnCancel.Add_Click({
        if ($script:sync) { $script:sync.Cancel = $true }
        $script:statusLabel.Text = 'Cancelling after the current step ...'
    })

    $script:btnOpen = New-Button 'Open report'
    $script:btnOpen.Enabled = $false
    $script:btnOpen.Add_Click({ if ($script:lastReport) { Start-Process -FilePath $script:lastReport } })

    $script:btnBundle = New-Button 'Support bundle' 115
    $script:btnBundle.Enabled = $false
    $script:btnBundle.Add_Click({
        try {
            $zip = New-SupportBundle -Run $script:lastRun -ReportPath $script:lastReport
            $script:statusLabel.Text = "Support bundle: $zip"
            Start-Process -FilePath 'explorer.exe' -ArgumentList "/select,`"$zip`""
        }
        catch { $script:statusLabel.Text = "Bundle failed: $($_.Exception.Message)" }
    })

    $btnFolder = New-Button 'Open folder'
    $btnFolder.Add_Click({ Start-Process -FilePath $OutputPath })

    $script:chkSafe = New-Object System.Windows.Forms.CheckBox
    $script:chkSafe.Text = 'Compare Office safe mode'; $script:chkSafe.AutoSize = $true
    $script:chkSafe.Checked = [bool]$CompareSafeMode
    $script:chkSafe.Margin = New-Object System.Windows.Forms.Padding(6, 6, 6, 0)

    $script:chkTrace = New-Object System.Windows.Forms.CheckBox
    $script:chkTrace.Text = 'Traceroute slow endpoints'; $script:chkTrace.AutoSize = $true
    $script:chkTrace.Checked = [bool]$TraceSlow
    $script:chkTrace.Margin = New-Object System.Windows.Forms.Padding(6, 6, 6, 0)

    $script:chkAlert = New-Object System.Windows.Forms.CheckBox
    $script:chkAlert.AutoSize = $true
    $script:chkAlert.Margin = New-Object System.Windows.Forms.Padding(6, 6, 6, 0)
    if ($Cfg.TeamsWebhookUrl -or $Cfg.AlertEmail) {
        $script:chkAlert.Text = "Send alerts ($($Cfg.AlertLevel))"; $script:chkAlert.Checked = $true
    }
    else {
        $script:chkAlert.Text = 'Send alerts (set -TeamsWebhookUrl / -AlertEmail)'; $script:chkAlert.Enabled = $false
    }

    $breakAfter = $btnFolder
    $top.Controls.AddRange(@(
        (New-Label 'Tenant:'), $script:txtTenant, (New-Label 'Samples:'), $script:numSamples,
        $script:btnSignIn, $script:btnRun, $script:btnCancel, $script:btnOpen, $script:btnBundle, $btnFolder,
        $script:chkSafe, $script:chkTrace, $script:chkAlert))
    $top.SetFlowBreak($breakAfter, $true)

    # ---- Status bar -------------------------------------------------------
    $script:statusLabel = New-Object System.Windows.Forms.ToolStripStatusLabel
    $script:statusLabel.Spring    = $true
    $script:statusLabel.TextAlign = 'MiddleLeft'
    $script:statusLabel.Text = 'Ready. Tick tests on the left, optionally Sign in for [Service] tests, then Run test.'
    $script:progress = New-Object System.Windows.Forms.ToolStripProgressBar
    $script:progress.Width = 200
    $strip = New-Object System.Windows.Forms.StatusStrip
    [void]$strip.Items.Add($script:statusLabel)
    [void]$strip.Items.Add($script:progress)

    # ---- Worker polling ---------------------------------------------------
    $script:timer = New-Object System.Windows.Forms.Timer
    $script:timer.Interval = 250
    $script:timer.Add_Tick({
        Read-WorkerQueue
        if ($script:handle -and $script:handle.IsCompleted) { Complete-GuiRun }
    })

    $form.Add_FormClosing({
        if ($script:handle -and -not $script:handle.IsCompleted) {
            $script:sync.Cancel = $true
            try { $script:ps.Stop() } catch { }
        }
    })

    $form.Controls.Add($script:tabs)
    $form.Controls.Add($leftPanel)
    $form.Controls.Add($top)
    $form.Controls.Add($strip)

    [void]$form.ShowDialog()
    $script:timer.Dispose()
    $form.Dispose()
}

# =============================================================================
# Entry point
# =============================================================================
if ($ListTests) {
    Get-TestCatalog -Tenant $TenantName | ForEach-Object { '[{0}] {1}' -f $_.Group, $_.Name }
    return
}

if (-not (Test-Path -LiteralPath $OutputPath)) {
    New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null
}

if ($NoGui) {
    $token = $null; $account = $null
    if ($SignIn) {
        $account = Connect-M365Graph -UseDeviceCode:$UseDeviceCode
        Write-Host "Signed in as $account"
        $token = Get-GraphAccessToken
    }

    $catalog  = @(Get-TestCatalog -Tenant $TenantName)
    $selected = @($catalog | Where-Object {
        $item = $_
        if ($Include) { [bool]($Include | Where-Object { $item.Name -like $_ }) }
        else { $item.Group -in 'Network', 'Diagnostics' -or ($SignIn -and $item.Group -eq 'Service') }
    })

    $job = @{
        Items       = $selected
        Tenant      = $TenantName
        Samples     = $Samples
        Token       = $token
        Account     = $account
        CompareSafe = [bool]$CompareSafeMode
        TraceSlow   = [bool]$TraceSlow
        SendAlerts  = [bool]($TeamsWebhookUrl -or $AlertEmail)
        PathHosts   = @($catalog | Where-Object { $_.Url } | ForEach-Object { ([uri]$_.Url).Host })
    }

    $run    = Invoke-M365Run -Job $job
    $report = Complete-M365Run -Run $run -Job $job
    $run.Results | Format-Table Group, Service, Avg_ms, Status, Detail -AutoSize | Out-String -Width 200 | Write-Host
    $run.Findings | Format-Table Severity, Area, Finding -AutoSize -Wrap | Out-String -Width 200 | Write-Host
    Write-Host "Report written: $report"
    if ($run.AlertResult) { Write-Host $run.AlertResult }
    if ($SupportBundle) { Write-Host "Support bundle: $(New-SupportBundle -Run $run -ReportPath $report)" }

    $levels = @($run.Results | ForEach-Object { $_.Status }) + @($run.Findings | ForEach-Object { $_.Severity })
    if ($levels -contains 'CRIT' -or $levels -contains 'DOWN') { exit 2 }
    if ($levels -contains 'WARN') { exit 1 }
    exit 0
}
else {
    Show-LatencyGui
}
