<#
.SYNOPSIS
    Intune Remediations detection script: lightweight Microsoft 365 latency check for many PCs.

.DESCRIPTION
    Deploy in Intune: Devices > Scripts and remediations > Create.
      - Detection script file      : this file
      - Remediation script         : none (report only)
      - Run this script using the logged-on credentials : Yes   (so the user's proxy is used)
      - Run script in 64-bit PowerShell                 : Yes
      - Schedule                                        : for example every 1 or 4 hours

    The script measures HTTPS time to first byte (system proxy) for key Microsoft 365 endpoints,
    detects VPN and proxy, and writes ONE compact JSON line. Intune shows it in the
    "Pre-remediation detection output" column, so you can export and filter it per device.
    Exit code 1 (= "With issues" in Intune) when an endpoint is CRIT or DOWN, otherwise 0.

    Optional: send each run to Log Analytics with the Logs Ingestion API. Fill in $LogAnalytics.
    You need:
      1. A custom table, for example M365Latency_CL, with columns:
         TimeGenerated (datetime), Computer (string), UserName (string), Service (string),
         Host (string), AvgMs (real), Failures (int), Status (string), Proxy (string), Vpn (boolean)
      2. A Data Collection Endpoint (DCE) and a Data Collection Rule (DCR) for that table,
         with input stream name 'Custom-M365Latency_CL'.
      3. An app registration with a client secret, given the role
         "Monitoring Metrics Publisher" on the DCR.
    Security note: the client secret is readable on every device that runs this script.
    Give the app no permission other than that single DCR role, and rotate the secret regularly.

    Example KQL:
      M365Latency_CL
      | where TimeGenerated > ago(24h)
      | summarize avg(AvgMs), countif(Status in ('CRIT','DOWN')) by Service, bin(TimeGenerated, 1h)

.NOTES
    Contribute by Mr.Abdulloh Etaeluengoh
#>

# ---------------------------- settings ----------------------------
$TenantName = ''        # for example 'contoso' to include SharePoint/OneDrive; leave empty to skip
$Samples    = 2
$TimeoutSec = 10
$WarnMs     = 300
$CritMs     = 800

$LogAnalytics = @{
    Enabled        = $false
    TenantId       = ''     # Entra tenant ID (GUID)
    AppId          = ''     # app registration (client) ID
    AppSecret      = ''     # client secret value
    DceUri         = ''     # for example https://my-dce-abcd.westeurope-1.ingest.monitor.azure.com
    DcrImmutableId = ''     # for example dcr-0123456789abcdef0123456789abcdef
    StreamName     = 'Custom-M365Latency_CL'
}
# ------------------------------------------------------------------

$ErrorActionPreference = 'SilentlyContinue'
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
Add-Type -AssemblyName System.Net.Http

$targets = [ordered]@{
    'Exchange Online' = 'https://outlook.office365.com/'
    'Microsoft Teams' = 'https://teams.microsoft.com/'
    'Entra ID'        = 'https://login.microsoftonline.com/'
    'Microsoft Graph' = 'https://graph.microsoft.com/v1.0/$metadata'
    'Office.com'      = 'https://www.office.com/'
}
if ($TenantName) {
    $targets['SharePoint Online'] = "https://$($TenantName).sharepoint.com/"
    $targets['OneDrive']          = "https://$($TenantName)-my.sharepoint.com/"
}

function Measure-Ttfb {
    param([string]$Url)
    $times = @(); $fails = 0
    for ($i = 1; $i -le $Samples; $i++) {
        $h = New-Object System.Net.Http.HttpClientHandler
        $h.AllowAutoRedirect = $false
        try { $h.DefaultProxyCredentials = [System.Net.CredentialCache]::DefaultCredentials } catch { }
        $c = New-Object System.Net.Http.HttpClient($h)
        $c.Timeout = [TimeSpan]::FromSeconds($TimeoutSec)
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        try {
            $r = $c.GetAsync($Url, [System.Net.Http.HttpCompletionOption]::ResponseHeadersRead).GetAwaiter().GetResult()
            $times += $sw.Elapsed.TotalMilliseconds
            $r.Dispose()
        }
        catch { $fails++ }
        finally { $c.Dispose() }
        Start-Sleep -Milliseconds 300
    }
    $avg = if ($times.Count) { [math]::Round(($times | Measure-Object -Average).Average, 1) } else { $null }
    [pscustomobject]@{ Avg = $avg; Failures = $fails }
}

# Proxy and VPN
$sysProxy = [System.Net.WebRequest]::GetSystemWebProxy()
$vpnPattern = 'VPN|TAP-|WireGuard|Wintun|AnyConnect|GlobalProtect|PANGP|Forti|Juniper|Pulse|Zscaler|SonicWall|Check Point|OpenVPN|Cisco'
$vpnActive = [bool](Get-NetAdapter | Where-Object { $_.Status -eq 'Up' -and ($_.InterfaceDescription -match $vpnPattern -or $_.Name -match $vpnPattern) })

$now  = (Get-Date).ToUniversalTime()
$rows = foreach ($name in $targets.Keys) {
    $url = $targets[$name]
    $uri = [uri]$url
    $proxy = 'DIRECT'
    try {
        if (-not $sysProxy.IsBypassed($uri)) {
            $p = $sysProxy.GetProxy($uri)
            if ($p -and $p.AbsoluteUri -ne $uri.AbsoluteUri) { $proxy = $p.Authority }
        }
    }
    catch { $proxy = 'unknown' }

    $m = Measure-Ttfb -Url $url
    $status = if ($null -eq $m.Avg) { 'DOWN' } elseif ($m.Avg -ge $CritMs) { 'CRIT' } elseif ($m.Avg -ge $WarnMs -or $m.Failures) { 'WARN' } else { 'OK' }

    [pscustomobject]@{
        TimeGenerated = $now.ToString('o')
        Computer      = $env:COMPUTERNAME
        UserName      = $env:USERNAME
        Service       = $name
        Host          = $uri.Host
        AvgMs         = $m.Avg
        Failures      = $m.Failures
        Status        = $status
        Proxy         = $proxy
        Vpn           = $vpnActive
    }
}

# Optional upload to Log Analytics (Logs Ingestion API)
$laResult = 'off'
if ($LogAnalytics.Enabled) {
    try {
        $form = 'client_id=' + [uri]::EscapeDataString($LogAnalytics.AppId) +
                '&client_secret=' + [uri]::EscapeDataString($LogAnalytics.AppSecret) +
                '&scope=' + [uri]::EscapeDataString('https://monitor.azure.com//.default') +
                '&grant_type=client_credentials'
        $tok = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$($LogAnalytics.TenantId)/oauth2/v2.0/token" `
            -Body $form -ContentType 'application/x-www-form-urlencoded'
        $uri  = "$($LogAnalytics.DceUri)/dataCollectionRules/$($LogAnalytics.DcrImmutableId)/streams/$($LogAnalytics.StreamName)?api-version=2023-01-01"
        $body = ConvertTo-Json -InputObject @($rows) -Depth 3
        Invoke-RestMethod -Method Post -Uri $uri -Headers @{ Authorization = "Bearer $($tok.access_token)" } `
            -Body ([Text.Encoding]::UTF8.GetBytes($body)) -ContentType 'application/json' | Out-Null
        $laResult = 'sent'
    }
    catch { $laResult = "failed: $($_.Exception.Message)" }
}

# One compact line for Intune (only the last 2048 characters are kept)
$worst = if ($rows | Where-Object { $_.Status -in 'CRIT', 'DOWN' }) { 'CRIT' } elseif ($rows | Where-Object { $_.Status -eq 'WARN' }) { 'WARN' } else { 'OK' }
$summary = [ordered]@{
    worst = $worst
    vpn   = $vpnActive
    la    = $laResult
    r     = @($rows | ForEach-Object { '{0}={1}:{2}{3}' -f $_.Service, $_.Status, $_.AvgMs, $(if ($_.Proxy -ne 'DIRECT') { '@proxy' } else { '' }) })
}
Write-Output ($summary | ConvertTo-Json -Compress)

if ($worst -eq 'CRIT') { exit 1 } else { exit 0 }
