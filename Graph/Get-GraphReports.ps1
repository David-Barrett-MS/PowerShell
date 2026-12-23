#
# Get-GraphReports.ps1
#
# By David Barrett, Microsoft Ltd. Use at your own risk. No warranties are given.
#
# DISCLAIMER:
# THIS CODE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
# IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
# FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
# AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
# LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
# OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN
# THE SOFTWARE.

<#
.SYNOPSIS
Download Microsoft 365 usage reports from Microsoft Graph.

.DESCRIPTION
Supports all 75 report methods listed on the v1.0 reportRoot resource page,
including Teams, Outlook, Microsoft 365, OneDrive, SharePoint, Skype for Business
and Viva Engage (whose endpoint names still use Yammer).

Period defaults to D7 and applies to every period-capable report. Date selects
the date overload instead; period-only reports are skipped with a log message.
The three activation reports have no time parameters and are always included.
Selecting a single incompatible report with Date is an error.
Date must be yyyy-MM-dd; date-based reports normally retain only the last 30 days.
The service validates report availability, date retention and tenant licensing.
There are no other function parameters on these v1.0 report methods.

Reports are saved unchanged as CSV files, with the endpoint, period/date (or
current for parameterless reports), and a UTC run timestamp in each filename.
OutputPath defaults to the reports subfolder of the current location and is
created if necessary. Existing exports are replaced only after a successful
download. Each successful export returns an object with Report, RequestUrl and
OutputFile. Failures are logged, other reports continue, and the script throws
at the end if any reports failed. Throttling and transient service failures
are retried up to MaxRetries times, honoring Retry-After.

Uses the Auth.ps1, Logging.ps1 and Graph.ps1 build modules. Download redirects
are followed without an Authorization header. TraceGraphCalls may record
short-lived preauthenticated download URLs; protect trace files accordingly.

.PREREQUISITES
Register an application with Microsoft Graph Reports.Read.All and grant admin
consent. Application authentication uses AppId, AppSecretKey and a tenant-specific
TenantId. Delegated authentication uses AppId and RedirectUrl and requires an
appropriate Microsoft Entra reporting role, such as Reports Reader.
Personal Microsoft accounts are not supported.

.EXAMPLE
.\Get-GraphReports.ps1 -AppId $clientId -TenantId $tenantId -AppSecretKey $secretKey
Downloads all reports using D7 where applicable into .\reports.

.EXAMPLE
.\Get-GraphReports.ps1 -AppId $clientId -TenantId $tenantId -Period D30 -OutputPath ".\reports-D30"
Downloads all reports using delegated authentication and a 30-day period.

.EXAMPLE
.\Get-GraphReports.ps1 -AppId $clientId -TenantId $tenantId -AppSecretKey $secretKey -Date ((Get-Date).AddDays(-3).ToString("yyyy-MM-dd"))
Downloads date-capable reports for three days ago and current activations.

.EXAMPLE
.\Get-GraphReports.ps1 -AppId $clientId -TenantId $tenantId -AppSecretKey $secretKey -Report getMailboxUsageDetail -Period D7
Downloads only the mailbox usage detail report.

.LINK
https://learn.microsoft.com/en-us/graph/api/resources/reportroot?view=graph-rest-1.0
.LINK
https://learn.microsoft.com/en-us/graph/reportroot-concept-overview
#>

[CmdletBinding(DefaultParameterSetName="Period")]
param (
<# Auth.ps1 %PARAMS_START% #>
    [Parameter(Mandatory=$False,HelpMessage="Application Id (obtained when registering the application in Azure AD).")]
    [ValidateNotNullOrEmpty()]
    [string]$AppId,

    [Parameter(Mandatory=$False,HelpMessage="Application secret key as a String or SecureString (obtained when registering the application in Azure AD). If not specified, delegate permissions are assumed.")]
    [ValidateNotNullOrEmpty()]
    [ValidateScript({
        if ($_ -isnot [string] -and $_ -isnot [System.Security.SecureString])
        {
            throw "AppSecretKey must be a String or SecureString."
        }
        if ($_.Length -eq 0) { throw "AppSecretKey must not be empty." }
        return $true
    })]
    [object]$AppSecretKey,

    [Parameter(Mandatory=$False,HelpMessage="Redirect Url (specified when registering the application in Azure AD, use localhost).  Required for delegate permissions.")]
    [ValidateNotNullOrEmpty()]
    [string]$RedirectUrl = "http://localhost/code",

    [Parameter(Mandatory=$False,HelpMessage="Tenant Id.  Default is common, which requires the application to be registered for multi-tenant use (and consented to in target tenant).")]
    [ValidateNotNullOrEmpty()]
    [string]$TenantId = "common",

    [Parameter(Mandatory=$False,HelpMessage="User (me to access as authenticating user when using delegate permissions).")]
    [ValidateNotNullOrEmpty()]
    [string]$User = "me",

    [Parameter(Mandatory=$False,HelpMessage="Timeout for HTTP requests (default is 30 seconds, which is same as Microsoft Graph endpoint).  Only works for Powershell 7.4+ (prior to that, timeout is infinite).")]
    [ValidateRange(0,300)]
    [int]$ConnectionTimeout = 30,    
<# Auth.ps1 %PARAMS_END% #>

<# Logging.ps1 %PARAMS_START% #>
    [Parameter(Mandatory=$False,HelpMessage="If included, activity is logged to a file (same as script name with .log appended).")]	
    [switch]$LogToFile,
<# Logging.ps1 %PARAMS_END% #>

<# Graph.ps1 %PARAMS_START% #>
    [Parameter(Mandatory=$False,HelpMessage="If specified, all Graph calls will be logged to file (same name as script, ending in .trace).")]
    [switch]$TraceGraphCalls,
<# Graph.ps1 %PARAMS_END% #>

    [Parameter(Mandatory=$False,ParameterSetName="Period",HelpMessage="Aggregation period for every report that supports it (default D7).")]
    [ValidateSet("D7", "D30", "D90", "D180")]
    [string]$Period = "D7",

    [Parameter(Mandatory=$True,ParameterSetName="Date",HelpMessage="Report date in yyyy-MM-dd format. Period-only reports are skipped.")]
    [ValidateScript({
        $parsed = [datetime]::MinValue
        if (![datetime]::TryParseExact($_, "yyyy-MM-dd", [Globalization.CultureInfo]::InvariantCulture,
            [Globalization.DateTimeStyles]::None, [ref]$parsed))
        {
            throw "Date must be a valid date in yyyy-MM-dd format."
        }
        return $true
    })]
    [string]$Date,

    [Parameter(Mandatory=$False,HelpMessage="One report endpoint name, for example getMailboxUsageDetail. Omit to download all applicable reports.")]
    [ValidateNotNullOrEmpty()]
    [string]$Report,

    [Parameter(Mandatory=$False,HelpMessage="Folder for CSV reports. Defaults to the reports subfolder of the current location.")]
    [ValidateNotNullOrEmpty()]
    [string]$OutputPath = (Join-Path (Get-Location).Path "reports"),

    [Parameter(Mandatory=$False,HelpMessage="Maximum retries per request after HTTP 429, 503 or 504 (default 3).")]
    [ValidateRange(0,10)]
    [int]$MaxRetries = 3
)

$script:ScriptVersion = "1.0.0"

<# Logging.ps1 %FUNCTIONS_START% #>
if ($LogToFile) {
    $script:logFile = "$($MyInvocation.InvocationName).log"
}

Function UpdateDetailsWithCallingMethod([string]$Details)
{
    # Update the log message with details of the function that logged it
    $timeInfo = "$([DateTime]::Now.ToShortDateString()) $([DateTime]::Now.ToLongTimeString())"
    $callingFunction = (Get-PSCallStack)[2].Command # The function we are interested in will always be frame 2 on the stack

    # Only add function name if it's actually a function (not a script file)
    if (![String]::IsNullOrEmpty($callingFunction) -and $callingFunction -notlike "*.ps1")
    {
        return "$timeInfo [$callingFunction] $Details"
    }
    return "$timeInfo $Details"
}

Function LogToFile([string]$LogEntry)
{
	if ( [String]::IsNullOrEmpty($script:logFile) ) { return }
	$LogEntry | Out-File $script:logFile -Append
}

Function LogVerbose([string]$Details)
{
    $Details = UpdateDetailsWithCallingMethod( $Details )
    Write-Verbose $Details
    if ( $VerbosePreference -eq "SilentlyContinue") { return }
    LogToFile $Details
}

Function Log([string]$Details, [System.ConsoleColor]$ForegroundColor = "Gray")
{
    $Details = UpdateDetailsWithCallingMethod( $Details )
    Write-Host $Details -ForegroundColor $ForegroundColor
    LogToFile $Details
}
Log "$($MyInvocation.MyCommand.Name) version $($script:ScriptVersion) starting"
<# Logging.ps1 %FUNCTIONS_END% #>

if ([string]::IsNullOrWhiteSpace($AppId)) { throw "AppId is required." }
if ([string]::IsNullOrWhiteSpace($OutputPath)) { throw "OutputPath must not be blank." }

<# Auth.ps1 %FUNCTIONS_START% #>
function GetAppSecretKeyValue([object]$Secret)
{
    if ($Secret -is [string] -and $Secret.Length -gt 0) { return $Secret }
    if ($Secret -isnot [System.Security.SecureString] -or $Secret.Length -eq 0)
    {
        throw "AppSecretKey must be a nonempty String or SecureString."
    }

    $secretPointer = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($Secret)
    try
    {
        return [System.Runtime.InteropServices.Marshal]::PtrToStringBSTR($secretPointer)
    }
    finally
    {
        [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($secretPointer)
    }
}

function GetAppAuthToken()
{
    # Acquire token for application permissions
    $body = @{grant_type="client_credentials";scope="https://graph.microsoft.com/.default";client_id=$AppId}
    try
    {
        # Convert only at the token request boundary; never replace the caller's secret.
        $body.client_secret = GetAppSecretKeyValue $AppSecretKey
        $script:oauth = Invoke-RestMethod -Method Post -Uri https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token -Body $body
        $script:token_expires = (Get-Date).AddSeconds($oauth.expires_in)
    }
    catch
    {
        Write-Host "Failed to obtain OAuth token" -ForegroundColor Red
        $Error[0]
        exit # Failed to obtain a token
    }
    finally
    {
        $body.Remove("client_secret")
    }
    $script:graphBaseUrl = "https://graph.microsoft.com/v1.0/users/$User/"
}

function RenewOAuthToken()
{
    # If using app flow, we just obtain a new token

    if ($null -ne $AppSecretKey)
    {
        GetAppAuthToken
        return
    }

    # If using delegate flow, we need to refresh the token
    $body = @{grant_type="refresh_token";scope="https://graph.microsoft.com/.default";client_id=$AppId;refresh_token=$oauth.refresh_token}
    try
    {
        $script:oauth = Invoke-RestMethod -Method Post -Uri https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token -Body $body
        $script:token_expires = (Get-Date).AddSeconds($oauth.expires_in)
    }
    catch
    {
        Log "Failed to renew OAuth token" Red
        exit # Failed to renew the token
    }
    Log "Successfully renewed OAuth token"
}

function UpdateHeaders()
{
    # Ensure the OAuth token is renewed if it is about to expire
    if ($script:token_expires -lt (Get-Date).AddMinutes(5))
    {
        RenewOAuthToken
    }

    # Prepare the request headers
    if ($null -eq $script:headers -or $script:headers.Count -eq 0)
    {
        $script:headers = @{
            'Authorization'  = "$($oauth.token_type) $($oauth.access_token)";
            'Content-Type'   = 'application/json';
        }    
    }
    $script:headers["Authorization"] = "$($oauth.token_type) $($oauth.access_token)"
}



## Authentication

if ($null -eq $AppSecretKey)
{
    # Acquire auth code (needed to request token)
    $authUrl = "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/authorize?client_id=$AppId&response_type=code&redirect_uri=$RedirectUrl&response_mode=query&scope=openid%20profile%20email%20offline_access%20"
    Start-Process $authUrl

    Write-Host "Please complete log-in via the web browser, and then paste the redirect URL (including auth code) here to continue" -ForegroundColor Green
    $authcode = Read-Host "Auth code"
    $codeStart = $authcode.IndexOf("?code=")
    if ($codeStart -gt 0)
    {
        $authcode = $authcode.Substring($codeStart+6)
    }
    $codeEnd = $authcode.IndexOf("&session_state=")
    if ($codeEnd -gt 0)
    {
        $authcode = $authcode.Substring(0, $codeEnd)
    }
    Write-Verbose "Using auth code: $authcode"

    # Acquire token (using the auth code)
    $body = @{grant_type="authorization_code";scope="https://graph.microsoft.com/.default";client_id=$AppId;code=$authcode;redirect_uri=$RedirectUrl}
    try
    {
        $oauth = Invoke-RestMethod -Method Post -Uri https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token -Body $body
        $script:token_expires = (Get-Date).AddSeconds($oauth.expires_in)
    }
    catch
    {
        Log "Failed to obtain OAuth token" Red
        $Error[0]
        exit # Failed to obtain a token
    }
    $graphBaseUrl = "https://graph.microsoft.com/v1.0/me/"
}
else
{
    GetAppAuthToken
}
Log "Successfully obtained OAuth token"
<# Auth.ps1 %FUNCTIONS_END% #>

<# Graph.ps1 %FUNCTIONS_START% #>

$script:traceFile = "$($MyInvocation.InvocationName).trace"
function GetGraphErrorResponse([System.Management.Automation.ErrorRecord]$ErrorRecord)
{
    $response = $ErrorRecord.Exception.Response
    if ($null -eq $response) { return $null }
    $responseHeaders = @{}
    if ($response.Headers -is [System.Net.WebHeaderCollection])
    {
        foreach ($name in $response.Headers.AllKeys) { $responseHeaders[$name] = $response.Headers[$name] }
    }
    else
    {
        foreach ($header in $response.Headers.GetEnumerator()) { $responseHeaders[$header.Key] = $header.Value -join ", " }
    }
    if ($null -ne $response.Content -and $null -ne $response.Content.Headers)
    {
        foreach ($header in $response.Content.Headers.GetEnumerator()) { $responseHeaders[$header.Key] = $header.Value -join ", " }
    }
    $content = $ErrorRecord.ErrorDetails.Message
    if ([string]::IsNullOrEmpty($content))
    {
        if ($null -ne $response.Content)
        {
            try { $content = $response.Content.ReadAsStringAsync().GetAwaiter().GetResult() }
            catch { $content = "" }
        }
        elseif ($response -is [System.Net.HttpWebResponse])
        {
            try
            {
                $reader = [System.IO.StreamReader]::new($response.GetResponseStream())
                try { $content = $reader.ReadToEnd() }
                finally { $reader.Dispose() }
            }
            catch { $content = "" }
        }
    }
    $status = [int]$response.StatusCode
    $description = $response.ReasonPhrase
    if ([string]::IsNullOrEmpty($description)) { $description = $response.StatusDescription }
    $rawContent = "HTTP $status $description`r`n"
    foreach ($name in $responseHeaders.Keys) { $rawContent += "${name}: $($responseHeaders[$name])`r`n" }
    $rawContent += "`r`n$content"
    return [PSCustomObject]@{ StatusCode = $status; Headers = $responseHeaders; Content = $content; RawContent = $rawContent }
}

# Full responses and caller-managed redirects are opt-in; existing calls still return content.
function TraceInvokeRestMethod($method, $url, $body, [switch]$ReturnResponse, [switch]$NoRedirect)
{
    UpdateHeaders
    Write-Verbose "Calling URL: $url"
    if ($TraceGraphCalls)
    {
        Add-Content -Path $script:traceFile -Value "$method $url" -Encoding UTF8
    }
    try
    {
        $result = $null
        $invokeParameters = @{
            Method = $method
            Uri = $url
            Headers = $script:headers
            ContentType = "application/json"
            MaximumRedirection = 0  # Disable automatic redirects so we can handle them manually
            UseBasicParsing = $true
        }
        if ($PSVersionTable.PSVersion -ge [version]7.4)
        {
            # PowerShell 7.4+ supports ConnectionTimeoutSeconds
            $invokeParameters.ConnectionTimeoutSeconds = $ConnectionTimeout
        }
        elseif ($ReturnResponse)
        {
            $invokeParameters.TimeoutSec = $ConnectionTimeout
        }

        # Write request headers, excluding Authorization
        if ($TraceGraphCalls)
        {
            $invokeParameters.Headers.GetEnumerator() | Where-Object { $_.Key -ne "Authorization" } | ForEach-Object {
                "$($_.Key): $($_.Value)" | out-file $script:traceFile -Append -Encoding UTF8
            }
            "Date: $([datetime]::UtcNow.ToString('r'))" | out-file $script:traceFile -Append -Encoding UTF8
        }

        if ($method -eq "POST" -or $method -eq "PATCH")
        {            
            if ($TraceGraphCalls)
            {
                "`r`n$body" | out-file $script:traceFile -Append -Encoding UTF8
            }
            $invokeParameters.Body = $body
        }

        $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
        $result = Invoke-WebRequest @invokeParameters -ErrorAction Stop
        $stopwatch.Stop()
        LogVerbose "Web request total time: $($stopwatch.Elapsed.TotalMilliseconds) ms"

        if ($TraceGraphCalls)
        {
            "" | out-file $script:traceFile -Append -Encoding UTF8
            $result.RawContent | out-file $script:traceFile -Append -Encoding UTF8
            "`r`n" | out-file $script:traceFile -Append -Encoding UTF8
        }
    }
    catch
    {
        if ($ReturnResponse -and ($NoRedirect -or !$_.Exception.Response -or $_.Exception.Response.StatusCode -ne 308))
        {
            $errorResponse = GetGraphErrorResponse $_
            if ($TraceGraphCalls)
            {
                "" | out-file $script:traceFile -Append -Encoding UTF8
                if ($null -ne $errorResponse) { $errorResponse.RawContent | out-file $script:traceFile -Append -Encoding UTF8 }
                else { $_ | out-file $script:traceFile -Append -Encoding UTF8 }
                "`r`n" | out-file $script:traceFile -Append -Encoding UTF8
            }
            if ($null -ne $errorResponse) { return $errorResponse }
            throw
        }

        # Check for HTTP 308 Permanent Redirect (archive mailbox redirect)
        if (!$NoRedirect -and $_.Exception.Response -and $_.Exception.Response.StatusCode -eq 308)
        {
            $redirectUrl = $_.Exception.Response.Headers['Location']
            if ($redirectUrl)
            {
                LogVerbose "Received HTTP 308 redirect to: $redirectUrl"
                
                if ($TraceGraphCalls)
                {
                    "" | out-file $script:traceFile -Append -Encoding UTF8
                    "HTTP 308 Permanent Redirect" | out-file $script:traceFile -Append -Encoding UTF8
                    "Location: $redirectUrl" | out-file $script:traceFile -Append -Encoding UTF8
                    "Following redirect..." | out-file $script:traceFile -Append -Encoding UTF8
                    "`r`n" | out-file $script:traceFile -Append -Encoding UTF8
                }
                
                # Follow the redirect by making a new request
                return TraceInvokeRestMethod $method $redirectUrl $body -ReturnResponse:$ReturnResponse
            }
        }
        
        if ($TraceGraphCalls)
        {
            # Check if there is a result object
            if ($result) {
                # If the result contains raw content, log it to the trace file
                if ($result.RawContent) {
                    "" | out-file $script:traceFile -Append -Encoding UTF8
                    $result.RawContent | out-file $script:traceFile -Append -Encoding UTF8
                    "`r`n" | out-file $script:traceFile -Append -Encoding UTF8
                }
                else {
                    # If raw content is not available, log the entire result object
                    $result | out-file $script:traceFile -Append -Encoding UTF8
                }                
            }
            else {
                # If no result object is available, check for exception response details
                if ($Error[0].Exception.Response)
                {
                    # Extract and log response headers if available
                    $headers = $Error[0].Exception.Response.Headers
                    if ($headers -and $headers.Key.Count -gt 0) {
                        for ($i=0; $i -lt $headers.Key.Count; $i++)
                        {
                            "$($headers.Key[$i]): $($headers.Value[$i])" | out-file $script:traceFile -Append -Encoding UTF8
                        }
                        "" | out-file $script:traceFile -Append -Encoding UTF8
                    }
                    else {
                        # Log a message if no response headers are returned
                        Log "No response headers returned" Red
                    }
                }
                else {
                    # Log a message if no further error details are available
                    Log "No further error details available" Red
                }                
            }
            # Log the error object to the trace file
            $Error[0] | out-file $script:traceFile -Append -Encoding UTF8
        }
        Log "$method failed to URL: $url" Red
        if ($Error[0].ErrorDetails.Message)
        {
            $errResponse = $null
            $errResponse = $Error[0].ErrorDetails.Message | ConvertFrom-Json -ErrorAction SilentlyContinue
            if ($errResponse)
            {
                if ($errResponse.error.details.message)
                {
                    Log "Error: $($errResponse.error.details.message)" Red
                }            
            }
        }
        return $null
    }
    if ($ReturnResponse) { return $result }
    return $result.Content
}

function ResolveGraphRequestUrl([string]$Url, [string]$BaseUrl, [scriptblock]$ValidateUrl)
{
    $target = $null
    if (![Uri]::TryCreate($Url, [UriKind]::Absolute, [ref]$target))
    {
        if ([string]::IsNullOrEmpty($BaseUrl)) { throw "An absolute Graph URL is required." }
        $target = [Uri]::new([Uri]$BaseUrl, $Url)
    }
    if ($target.Scheme -ne "https" -or $target.Host -ne "graph.microsoft.com" -or
        !$target.IsDefaultPort -or $target.UserInfo -or $target.Fragment)
    {
        throw "Rejected an unsafe Graph redirect or pagination URL."
    }
    if ($null -ne $ValidateUrl) { $null = & $ValidateUrl $target.AbsoluteUri }
    return $target.AbsoluteUri
}

# RequestOptions enables strict JSON responses, bounded redirects and per-response observation.
# Supported keys: MaxRedirects, ValidateUrl, OnResponse, OnRedirect.
# ValidateUrl must throw to reject a URL.
function InvokeGraphRequest([string]$method, [string]$url, [object]$body, [hashtable]$RequestOptions)
{
    if ($null -eq $RequestOptions) { $RequestOptions = @{} }
    $redirectLimit = 10
    if ($RequestOptions.ContainsKey("MaxRedirects")) { $redirectLimit = [int]$RequestOptions.MaxRedirects }
    if ($redirectLimit -lt 0 -or $redirectLimit -gt 50) { throw "MaxRedirects must be between 0 and 50." }
    $urlToGet = ResolveGraphRequestUrl $url -ValidateUrl $RequestOptions.ValidateUrl
    $initialUrl = $urlToGet
    $visited = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    for ($hop = 0; $hop -le $redirectLimit; $hop++)
    {
        if (!$visited.Add($urlToGet)) { throw "Graph redirect loop at $urlToGet" }
        $clientRequestId = [Guid]::NewGuid().ToString()
        $started = [DateTime]::UtcNow
        $response = $null
        $responseHeaders = @{}
        $transportError = $null
        try
        {
            if ($null -eq $script:headers) { $script:headers = @{ "Content-Type" = "application/json" } }
            $script:headers["client-request-id"] = $clientRequestId
            $script:headers["return-client-request-id"] = "true"
            $response = TraceInvokeRestMethod $method $urlToGet $body -ReturnResponse -NoRedirect
            foreach ($name in $response.Headers.Keys) { $responseHeaders[$name] = $response.Headers[$name] -join ", " }
        }
        catch { $transportError = $_.Exception.Message }
        $record = [PSCustomObject]@{
            StartedUtc = $started.ToString("o")
            FinishedUtc = [DateTime]::UtcNow.ToString("o")
            Method = $method
            Url = $urlToGet
            ClientRequestId = $clientRequestId
            Status = $(if ($null -ne $response) { [int]$response.StatusCode } else { $null })
            Headers = $(if ($null -ne $response) { $responseHeaders } else { $null })
            Body = $(if ($null -ne $response) { [string]$response.Content } else { $null })
            TransportError = $transportError
        }
        if ($null -ne $RequestOptions.OnResponse) { $null = & $RequestOptions.OnResponse $record }
        if ($transportError) { throw "Transport failure for ${urlToGet}: $transportError" }
        $data = $null
        if ($record.Status -ne 308 -and ![string]::IsNullOrWhiteSpace($record.Body))
        {
            try { $data = ConvertFrom-Json -InputObject $record.Body -ErrorAction Stop }
            catch { throw "HTTP $($record.Status) returned invalid JSON at $urlToGet." }
        }
        $redirect = $null
        if ($record.Status -eq 308)
        {
            $redirect = $responseHeaders["Location"]
            if ([string]::IsNullOrWhiteSpace($redirect)) { throw "HTTP 308 without a Location header at $urlToGet" }
        }
        elseif ($data.error.code -eq "ErrorArchiveFolderMovedPermanently")
        {
            $redirect = $data.error.message
            if ([string]::IsNullOrWhiteSpace($redirect)) { throw "Archive-moved error without a redirect URL at $urlToGet" }
        }
        if ($redirect)
        {
            $nextUrl = ResolveGraphRequestUrl $redirect $urlToGet -ValidateUrl $RequestOptions.ValidateUrl
            if ($hop -ge $redirectLimit) { throw "Exceeded MaxRedirects ($redirectLimit) for $initialUrl" }
            if ($visited.Contains($nextUrl)) { throw "Graph redirect loop at $nextUrl" }
            if ($null -ne $RequestOptions.OnRedirect) { $null = & $RequestOptions.OnRedirect $urlToGet $nextUrl }
            LogVerbose "Following Graph redirect: $urlToGet -> $nextUrl"
            $urlToGet = $nextUrl
            continue
        }
        if ($record.Status -lt 200 -or $record.Status -ge 300 -or $null -ne $data.error -or
            ($record.Status -eq 200 -and $null -eq $data))
        {
            throw "$method failed: HTTP $($record.Status), code '$($data.error.code)', URL $urlToGet."
        }
        return [PSCustomObject]@{
            Data = $data; Url = $urlToGet; RequestUrl = $initialUrl
            Status = $record.Status; Headers = $responseHeaders; Body = $record.Body
        }
    }
}

function GET($url, [hashtable]$RequestOptions)
{
    if ($null -ne $RequestOptions) { return InvokeGraphRequest "GET" $url $null $RequestOptions }
    Write-Verbose "Calling URL: $url"
    try
    {
        $result = TraceInvokeRestMethod "GET" $url
    }
    catch
    {
        Write-Host "GET failed from URL: $url" -ForegroundColor Red
        return $null
    }
    return $result
}

function POST($url, $body, $contentType="application/json")
{
    Write-Verbose "Calling URL: $url"
    try
    {
        $result = TraceInvokeRestMethod "POST" $url $body $contentType
    }
    catch
    {
        Write-Host "POST failed to URL: $url" -ForegroundColor Red
        return $null
    }
    # Return result or empty string (HTTP 202 with no content is success)
    if ($null -eq $result) { return "" }
    return $result
}

function PATCH($url, $body)
{
    Write-Verbose "Calling URL: $url"
    try
    {
        $result = TraceInvokeRestMethod "PATCH" $url $body
    }
    catch
    {
        Write-Host "PATCH failed at URL: $url" -ForegroundColor Red
    }
    return $result
}

function DELETE($url)
{
    Write-Verbose "Calling URL: $url"
    try
    {
        $result = TraceInvokeRestMethod "DELETE" $url
    }
    catch
    {
        Write-Host "DELETE failed at URL: $url" -ForegroundColor Red
        return $null
    }
    # Return result or empty string (HTTP 204 with no content is success)
    if ($null -eq $result) { return "" }
    return $result
}

function rawGET($url)
{
    return TraceInvokeRestMethod "GET" $url $null
}

<# Graph.ps1 %FUNCTIONS_END% #>

# Capabilities follow the v1.0 reportRoot methods, not name-based heuristics.
$reportCatalog = [ordered]@{
    getTeamsDeviceUsageUserDetail = "Period,Date"
    getTeamsDeviceUsageUserCounts = "Period"
    getTeamsDeviceUsageDistributionUserCounts = "Period"
    getTeamsUserActivityUserDetail = "Period,Date"
    getTeamsUserActivityCounts = "Period"
    getTeamsUserActivityUserCounts = "Period"
    getTeamsTeamActivityDetail = "Period,Date"
    getTeamsTeamActivityCounts = "Period"
    getTeamsTeamActivityDistributionCounts = "Period"
    getTeamsTeamCounts = "Period"
    getEmailActivityUserDetail = "Period,Date"
    getEmailActivityCounts = "Period"
    getEmailActivityUserCounts = "Period"
    getEmailAppUsageUserDetail = "Period,Date"
    getEmailAppUsageAppsUserCounts = "Period"
    getEmailAppUsageUserCounts = "Period"
    getEmailAppUsageVersionsUserCounts = "Period"
    getMailboxUsageDetail = "Period"
    getMailboxUsageMailboxCounts = "Period"
    getMailboxUsageQuotaStatusMailboxCounts = "Period"
    getMailboxUsageStorage = "Period"
    getOffice365ActivationsUserDetail = "None"
    getOffice365ActivationCounts = "None"
    getOffice365ActivationsUserCounts = "None"
    getOffice365ActiveUserDetail = "Period,Date"
    getOffice365ActiveUserCounts = "Period"
    getOffice365ServicesUserCounts = "Period"
    getM365AppUserDetail = "Period,Date"
    getM365AppUserCounts = "Period"
    getM365AppPlatformUserCounts = "Period"
    getOffice365GroupsActivityDetail = "Period,Date"
    getOffice365GroupsActivityCounts = "Period"
    getOffice365GroupsActivityGroupCounts = "Period"
    getOffice365GroupsActivityStorage = "Period"
    getOffice365GroupsActivityFileCounts = "Period"
    getOneDriveActivityUserDetail = "Period,Date"
    getOneDriveActivityUserCounts = "Period"
    getOneDriveActivityFileCounts = "Period"
    getOneDriveUsageAccountDetail = "Period,Date"
    getOneDriveUsageAccountCounts = "Period"
    getOneDriveUsageFileCounts = "Period"
    getOneDriveUsageStorage = "Period"
    getSharePointActivityUserDetail = "Period,Date"
    getSharePointActivityFileCounts = "Period"
    getSharePointActivityUserCounts = "Period"
    getSharePointActivityPages = "Period"
    getSharePointSiteUsageDetail = "Period,Date"
    getSharePointSiteUsageFileCounts = "Period"
    getSharePointSiteUsageSiteCounts = "Period"
    getSharePointSiteUsageStorage = "Period"
    getSharePointSiteUsagePages = "Period"
    getSkypeForBusinessActivityUserDetail = "Period,Date"
    getSkypeForBusinessActivityCounts = "Period"
    getSkypeForBusinessActivityUserCounts = "Period"
    getSkypeForBusinessDeviceUsageUserDetail = "Period,Date"
    getSkypeForBusinessDeviceUsageDistributionUserCounts = "Period"
    getSkypeForBusinessDeviceUsageUserCounts = "Period"
    getSkypeForBusinessOrganizerActivityCounts = "Period"
    getSkypeForBusinessOrganizerActivityUserCounts = "Period"
    getSkypeForBusinessOrganizerActivityMinuteCounts = "Period"
    getSkypeForBusinessParticipantActivityCounts = "Period"
    getSkypeForBusinessParticipantActivityUserCounts = "Period"
    getSkypeForBusinessParticipantActivityMinuteCounts = "Period"
    getSkypeForBusinessPeerToPeerActivityCounts = "Period"
    getSkypeForBusinessPeerToPeerActivityUserCounts = "Period"
    getSkypeForBusinessPeerToPeerActivityMinuteCounts = "Period"
    getYammerActivityUserDetail = "Period,Date"
    getYammerActivityCounts = "Period"
    getYammerActivityUserCounts = "Period"
    getYammerDeviceUsageUserDetail = "Period,Date"
    getYammerDeviceUsageDistributionUserCounts = "Period"
    getYammerDeviceUsageUserCounts = "Period"
    getYammerGroupsActivityDetail = "Period,Date"
    getYammerGroupsActivityGroupCounts = "Period"
    getYammerGroupsActivityCounts = "Period"
}

$selectedReports = @($reportCatalog.Keys)
if ($PSBoundParameters.ContainsKey("Report"))
{
    $selectedReports = @($reportCatalog.Keys | Where-Object { $_ -eq $Report })
    if ($selectedReports.Count -eq 0)
    {
        throw "Unknown report '$Report'. Valid report endpoints: $($reportCatalog.Keys -join ', ')."
    }
    if ($Date -and $reportCatalog[$selectedReports[0]] -eq "Period")
    {
        throw "Report '$Report' does not support Date. Use Period instead."
    }
}
if (!(Test-Path -LiteralPath $OutputPath))
{
    $null = New-Item -ItemType Directory -Path $OutputPath -Force -ErrorAction Stop
}
$outputFolder = Get-Item -LiteralPath $OutputPath -ErrorAction Stop
if (!$outputFolder.PSIsContainer -or $outputFolder.PSProvider.Name -ne "FileSystem")
{
    throw "OutputPath must be a file system folder."
}

function Invoke-ReportRequest([string]$Url, [string]$Destination)
{
    for ($attempt = 0; $attempt -le $MaxRetries; $attempt++)
    {
        if ([string]::IsNullOrEmpty($Destination))
        {
            $response = TraceInvokeRestMethod "GET" $Url $null -ReturnResponse -NoRedirect
        }
        else
        {
            # Preauthenticated downloads must never use the Graph headers.
            $request = @{
                Uri = $Url
                Method = "GET"
                Headers = @{}
                UseBasicParsing = $true
                MaximumRedirection = 0
                OutFile = $Destination
                PassThru = $true
                ErrorAction = "Stop"
            }
            if ($PSVersionTable.PSVersion -ge [version]7.4)
            {
                $request.ConnectionTimeoutSeconds = $ConnectionTimeout
            }
            else { $request.TimeoutSec = $ConnectionTimeout }
            try { $response = Invoke-WebRequest @request }
            catch
            {
                $response = GetGraphErrorResponse $_
                if ($null -eq $response) { throw "Report download transport failure: $($_.Exception.Message)" }
            }
        }
        if ($null -eq $response) { throw "No response received for report request." }
        $status = [int]$response.StatusCode
        if ($status -notin @(429, 503, 504)) { return $response }
        if ($attempt -eq $MaxRetries) { throw "Report request failed: HTTP $status after $MaxRetries retries." }

        $delay = [int][Math]::Pow(2, $attempt + 1)
        $retryAfter = $response.Headers["Retry-After"] -join ", "
        $seconds = 0
        $retryDate = [datetimeoffset]::MinValue
        if ([int]::TryParse($retryAfter, [ref]$seconds) -and $seconds -ge 0) { $delay = $seconds }
        elseif ([datetimeoffset]::TryParse($retryAfter, [ref]$retryDate))
        {
            $delay = [int][Math]::Max(0, [Math]::Ceiling(($retryDate - [datetimeoffset]::UtcNow).TotalSeconds))
        }
        Log "HTTP $status; retry $($attempt + 1) of $MaxRetries in $delay seconds." Yellow
        Start-Sleep -Seconds $delay
    }
}

function Export-GraphReport([string]$Url, [string]$OutputFile)
{
    $temporaryFile = "$OutputFile.$([guid]::NewGuid().ToString('N')).tmp"
    try
    {
        $response = Invoke-ReportRequest $Url
        $downloadUrl = $null
        for ($hop = 0; ; $hop++)
        {
            $status = [int]$response.StatusCode
            if ($status -notin @(301, 302, 303, 307, 308)) { break }
            if ($hop -ge 5) { throw "Report download exceeded 5 redirects." }
            $location = $response.Headers["Location"] -join ""
            $target = $null
            if ([string]::IsNullOrWhiteSpace($location) -or
                ![uri]::TryCreate([uri]$(if ($downloadUrl) { $downloadUrl } else { $Url }), $location, [ref]$target) -or
                $target.Scheme -ne "https" -or !$target.IsDefaultPort -or $target.UserInfo -or $target.Fragment)
            {
                throw "Report redirect must specify a valid HTTPS download URL."
            }
            $downloadUrl = $target.AbsoluteUri
            $response = Invoke-ReportRequest $downloadUrl $temporaryFile
        }
        if ($status -ne 200) { throw "Report request failed: HTTP $status." }
        $contentType = $response.Headers["Content-Type"] -join ", "
        if ($contentType -match "(?i)json|html|xml") { throw "Expected a CSV report, received '$contentType'." }
        if (!$downloadUrl)
        {
            if ($response.Content -is [byte[]])
            {
                [IO.File]::WriteAllBytes($temporaryFile, $response.Content)
            }
            else
            {
                if ([string]::IsNullOrWhiteSpace([string]$response.Content)) { throw "Report response was empty." }
                [IO.File]::WriteAllText($temporaryFile, [string]$response.Content, [Text.UTF8Encoding]::new($false))
            }
        }
        if (!(Test-Path -LiteralPath $temporaryFile) -or
            (Get-Item -LiteralPath $temporaryFile).Length -eq 0)
        {
            throw "Report download was empty."
        }
        Move-Item -LiteralPath $temporaryFile -Destination $OutputFile -Force -ErrorAction Stop
    }
    finally
    {
        if (Test-Path -LiteralPath $temporaryFile)
        {
            Remove-Item -LiteralPath $temporaryFile -Force -ErrorAction Stop
        }
    }
}

$runTimestamp = [datetime]::UtcNow.ToString("yyyyMMddTHHmmssfffZ")
$failures = 0
$exported = 0
foreach ($endpoint in $selectedReports)
{
    $capabilities = $reportCatalog[$endpoint]
    $suffix = "current"
    $functionArguments = ""
    if ($capabilities -ne "None")
    {
        if ($Date)
        {
            if ($capabilities -eq "Period")
            {
                Log "Skipping $endpoint because it does not support Date." Yellow
                continue
            }
            $functionArguments = "(date=$Date)"
            $suffix = $Date
        }
        else
        {
            $functionArguments = "(period='$($Period.ToUpperInvariant())')"
            $suffix = $Period.ToUpperInvariant()
        }
    }
    $url = "https://graph.microsoft.com/v1.0/reports/$endpoint$functionArguments"
    $outputFile = Join-Path $outputFolder.FullName "$endpoint-$suffix-$runTimestamp.csv"
    try
    {
        Log "Retrieving $endpoint ($suffix)."
        Export-GraphReport $url $outputFile
        $exported++
        Log "Saved $outputFile"
        [PSCustomObject]@{ Report=$endpoint; RequestUrl=$url; OutputFile=$outputFile }
    }
    catch
    {
        $failures++
        Log "Failed to export ${endpoint}: $($_.Exception.Message)" Red
        Write-Error -Message "Failed to export ${endpoint}: $($_.Exception.Message)" -ErrorAction Continue
    }
}
Log "Exported $exported report(s); $failures failed."
if ($failures -gt 0) { throw "Export failed for $failures report(s). See the errors above." }
Log "Completed"