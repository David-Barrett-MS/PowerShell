#
# ImportExport-Messages.ps1
#
# By David Barrett, Microsoft Ltd. Use at your own risk.  No warranties are given.
#
#  DISCLAIMER:
# THIS CODE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
# IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
# FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
# AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
# LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
# OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN
# THE SOFTWARE.

<#
.SYNOPSIS
Sample script demonstrating how to export/import messages to/from an Exchange Online mailbox using Microsoft Graph.

.DESCRIPTION
This script demonstrates how to use Microsoft Graph to:
1. Export messages from a mailbox to the file system
2. Copy messages between mailboxes  
3. Import messages from the file system to a mailbox

https://learn.microsoft.com/en-us/graph/mailbox-import-export-concept-overview

When exporting, messages are saved as JSON files with metadata (including original message ID, received date/time, etc.) in a separate metadata file.
When importing, the script scans all folders under the ImportPath and imports messages to the corresponding folders in the target mailbox.

SourceArchive and TargetArchive select the online archive of the specified mailbox.
With an archive switch, folder paths use the mailbox import/export folder API.
"Archive" selects the folder named Archive; "@MailboxRoot" selects the mailbox root.
Use IncludeSubfolders to process a folder's descendants.
With SourceArchive and no TargetMailbox or ExportPath, items are copied to the
source mailbox's primary mailbox. Specifying ExportPath alone exports only to disk.
Item failures are logged and counted while processing continues. Imports create new
items; rerunning a partial copy can create duplicates of already imported items.
Archive discovery requires User.Read.All. Folder access requires MailboxFolder.Read
or MailboxFolder.Read.All, and creating folders requires the corresponding ReadWrite permission.
Import and export also require the applicable MailboxItem permissions.

See https://github.com/David-Barrett-MS/PowerShell/wiki/ImportExport%E2%80%90Messages.ps1 for details and usage instructions.

.PREREQUISITES
Grant the appropriate Microsoft Graph MailboxItem and mailbox-folder permissions.
Online archive discovery also requires User.Read.All.

.EXAMPLE

# Export messages from Inbox and Sent Items folders of a mailbox to the file system
.\ImportExport-Messages.ps1 -AppId $clientId -TenantId $tenantId -AppSecretKey $secretKey -SourceMailbox $SourceMailbox -Folders @("Inbox","SentItems") -ExportPath "C:\temp\mbxexport"

# Export messages from Inbox folder of a mailbox to the file system, including subfolders and creating folders in target if they do not exist
.\ImportExport-Messages.ps1 -AppId $clientId -TenantId $tenantId -AppSecretKey $secretKey -SourceMailbox $SourceMailbox -TargetMailbox $TargetMailbox -Folders @("Inbox") -CreateFolders -IncludeSubfolders -ExportPath "C:\temp\mbxexport"

# Import messages from the file system to a target mailbox
.\ImportExport-Messages.ps1 -AppId $clientId -TenantId $tenantId -AppSecretKey $secretKey -TargetMailbox $TargetMailbox -ImportPath "C:\temp\mbxexport" -CreateFolders

# Export an online archive and its subfolders
.\ImportExport-Messages.ps1 -AppId $clientId -TenantId $tenantId -AppSecretKey $secretKey -SourceMailbox $SourceMailbox -SourceArchive -Folders @("@MailboxRoot") -IncludeSubfolders -ExportPath "C:\temp\archive"

# Copy the Archive folder from an online archive back to the same user's primary mailbox
.\ImportExport-Messages.ps1 -AppId $clientId -TenantId $tenantId -AppSecretKey $secretKey -SourceMailbox $SourceMailbox -SourceArchive -Folders @("Archive")
#>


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

    [Parameter(Mandatory=$False,HelpMessage="Source mailbox (required for export mode).")]
    [ValidateNotNullOrEmpty()]
    [string]$SourceMailbox = "",

    [Parameter(Mandatory=$False,HelpMessage="Source mailbox is archive mailbox (not primary).")]
    [switch]$SourceArchive,

    [Parameter(Mandatory=$False,HelpMessage="Target mailbox. With SourceArchive and no ExportPath, defaults to the source mailbox's primary mailbox.")]
    [ValidateNotNullOrEmpty()]
    [string]$TargetMailbox = "",

    [Parameter(Mandatory=$False,HelpMessage="Target mailbox is archive mailbox (not primary).")]
    [switch]$TargetArchive,

    [Parameter(Mandatory=$False,HelpMessage="If specified, folders will be created in the target mailbox if they do not exist.")]
    [switch]$CreateFolders,

    [Parameter(Mandatory=$False,HelpMessage="If specified, subfolders will be included.")]
    [switch]$IncludeSubfolders,

    [Parameter(Mandatory=$False,HelpMessage="Export path (only required if exporting items to the file system).")]
    [ValidateNotNullOrEmpty()]
    [string]$ExportPath = "",

    [Parameter(Mandatory=$False,HelpMessage="Import path (only required if importing items from the file system).")]
    [ValidateNotNullOrEmpty()]
    [string]$ImportPath = "",

    [Parameter(Mandatory=$False,HelpMessage="Folders to process (required for export mode, ignored for import mode).")]
    [ValidateNotNullOrEmpty()]
    $Folders = @("Inbox"),

    [Parameter(Mandatory=$False,HelpMessage="If specified, only items that were created before the specified date will be processed (useful for archiving)")]
    [DateTime]$OnlyItemsCreatedBefore,

    [Parameter(Mandatory=$False,HelpMessage="If specified, only items that were sent or received before the specified date will be processed (useful for archiving).")]
    [DateTime]$OnlyItemsSentReceivedBefore,

    [Parameter(Mandatory=$False,HelpMessage="If specified, only items that were created before the specified date will be processed (useful for archiving)")]
    [DateTime]$OnlyItemsCreatedAfter,

    [Parameter(Mandatory=$False,HelpMessage="If specified, only items that were sent or received after the specified date will be processed (useful for archiving).")]
    [DateTime]$OnlyItemsSentReceivedAfter,

    [Parameter(Mandatory=$False,HelpMessage="If specified, only items that were modified before the specified date will be processed.")]
    [DateTime]$OnlyItemsModifiedBefore,

    [Parameter(Mandatory=$False,HelpMessage="If specified, only items that were modified after the specified date will be processed.")]
    [DateTime]$OnlyItemsModifiedAfter    

)

$script:ScriptVersion = "1.0.7"
$scriptStartTime = [DateTime]::Now
$defaultTargetMailbox = $false

if ($SourceArchive -and !$TargetArchive -and [string]::IsNullOrEmpty($TargetMailbox) -and
    [string]::IsNullOrEmpty($ExportPath) -and [string]::IsNullOrEmpty($ImportPath))
{
    $TargetMailbox = $SourceMailbox
    $defaultTargetMailbox = $true
}

# Parameter validation
if (![String]::IsNullOrEmpty($ImportPath))
{
    # Import mode - require TargetMailbox
    if ([String]::IsNullOrEmpty($TargetMailbox))
    {
        Write-Host "Error: TargetMailbox is required when ImportPath is specified" -ForegroundColor Red
        exit
    }
}
else
{
    # Export mode - require SourceMailbox
    if ([String]::IsNullOrEmpty($SourceMailbox))
    {
        Write-Host "Error: SourceMailbox is required for export mode" -ForegroundColor Red
        exit
    }
}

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

function Get-MailboxContext([string]$Mailbox, [bool]$Archive)
{
    $context = @{ MailboxId = $Mailbox; Archive = $Archive; Tenant = $null }
    if (!$Archive -and $Mailbox -ne "me") { return $context }

    $userPath = if ($Mailbox -eq "me") { "me" } else { "users/$([Uri]::EscapeDataString($Mailbox))" }
    $url = "https://graph.microsoft.com/beta/$userPath/settings/exchange"
    $settings = (GET $url -RequestOptions @{}).Data
    if (!$Archive)
    {
        $primaryId = [string]$settings.primaryMailboxId
        if ($primaryId -notmatch '^MBX:[0-9a-fA-F-]{36}@[0-9a-fA-F-]{36}$')
        {
            throw "Exchange settings did not return a valid primary mailbox ID for $Mailbox."
        }
        $context.MailboxId = $primaryId
        return $context
    }
    $archiveId = [string]$settings.inPlaceArchiveMailboxId
    if ($archiveId -notmatch '^MBX:(?<archive>[0-9a-fA-F-]{36})@(?<tenant>[0-9a-fA-F-]{36})$')
    {
        throw "Exchange settings did not return a valid in-place archive mailbox ID for $Mailbox."
    }
    $archiveGuid = [Guid]::Empty
    $tenantGuid = [Guid]::Empty
    if (![Guid]::TryParse($Matches.archive, [ref]$archiveGuid) -or $archiveGuid -eq [Guid]::Empty -or
        ![Guid]::TryParse($Matches.tenant, [ref]$tenantGuid) -or $tenantGuid -eq [Guid]::Empty)
    {
        throw "Exchange settings returned invalid archive or tenant GUIDs for $Mailbox."
    }
    $configuredTenant = [Guid]::Empty
    if ([Guid]::TryParse($TenantId, [ref]$configuredTenant) -and $configuredTenant -ne $tenantGuid)
    {
        throw "The discovered archive tenant does not match TenantId for $Mailbox."
    }
    if ($archiveId -eq $settings.primaryMailboxId) { throw "The archive and primary mailbox IDs are identical for $Mailbox." }
    $context.MailboxId = $archiveId
    $context.Tenant = $tenantGuid.ToString()
    Log "Using online archive for ${Mailbox}: $archiveId"
    return $context
}

function Get-AdminMailboxUrl([hashtable]$Context)
{
    return "https://graph.microsoft.com/beta/admin/exchange/mailboxes/$($Context.MailboxId)"
}

function Invoke-AdminRequest([string]$Method, [string]$Url, [object]$Body, [hashtable]$Context, [int]$MaxRedirects = 10)
{
    $tenant = $Context.Tenant
    $expectedMailbox = $Context.MailboxId
    $validator = {
        param([string]$RequestUrl)
        $path = [Uri]::UnescapeDataString(([Uri]$RequestUrl).AbsolutePath)
        if ($path -notmatch '^/beta/admin/exchange/mailboxes/(?<mailbox>[^/]+)(?:/|$)')
        {
            throw "Unexpected mailbox import/export URL."
        }
        $routedMailbox = $Matches.mailbox
        if ($tenant)
        {
            if ($routedMailbox -notmatch "^MBX:[0-9a-fA-F-]{36}@$([Regex]::Escape($tenant))$")
            {
                throw "Archive request targets a mailbox outside the discovered tenant."
            }
        }
        elseif ($routedMailbox -ne $expectedMailbox -and $routedMailbox -notmatch '^MBX:[0-9a-fA-F-]{36}@[0-9a-fA-F-]{36}$')
        {
            throw "Unexpected target mailbox in import/export URL."
        }
    }.GetNewClosure()
    return InvokeGraphRequest $Method $Url $Body @{ MaxRedirects = $MaxRedirects; ValidateUrl = $validator }
}

function Get-AdminCollection([string]$Url, [hashtable]$Context)
{
    $seen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    while ($Url)
    {
        $response = Invoke-AdminRequest "GET" $Url $null $Context
        if (!$seen.Add($response.Url)) { throw "Repeated mailbox collection page: $($response.Url)" }
        if ($null -eq $response.Data.PSObject.Properties["value"] -or $response.Data.value -isnot [array])
        {
            throw "Expected a mailbox collection at $($response.Url)."
        }
        foreach ($entry in $response.Data.value) { $entry }
        $next = $response.Data.'@odata.nextLink'
        $Url = if ($next) { ResolveGraphRequestUrl $next $response.Url } else { $null }
    }
}

function Find-AdminFolder([string]$FolderPath, [hashtable]$Context, [bool]$Create)
{
    $path = $FolderPath.Trim('\')
    if ([string]::IsNullOrWhiteSpace($path)) { throw "A folder path is required." }
    $cache = GetCurrentFolderCache (Get-AdminMailboxUrl $Context)
    $parts = $path -split '\\'
    $base = Get-AdminMailboxUrl $Context
    $currentPath = ""
    $folder = $null
    for ($i = 0; $i -lt $parts.Count; $i++)
    {
        $name = $parts[$i]
        $currentPath = if ($currentPath) { "$currentPath\$name" } else { $name }
        if ($cache.ContainsKey($currentPath)) { $folder = $cache[$currentPath]; continue }

        $collectionUrl = if ($null -eq $folder) { "$base/folders" } else {
            "$base/folders/$([Uri]::EscapeDataString([string]$folder.id))/childFolders"
        }
        $children = @(Get-AdminCollection $collectionUrl $Context)
        if ($i -eq 0 -and $name -ieq "@MailboxRoot")
        {
            $parentId = @($children | Where-Object { $_.parentFolderId } | Select-Object -First 1).parentFolderId
            if (!$parentId) { throw "Cannot resolve the mailbox root: no folder with a parentFolderId was returned." }
            $folder = (Invoke-AdminRequest "GET" "$base/folders/$([Uri]::EscapeDataString([string]$parentId))" $null $Context).Data
        }
        else
        {
            $matches = @(if ($i -eq 0 -and $Context.Archive -and $name -ieq "Archive") {
                $children | Where-Object { $_.displayName -ieq $name }
            } elseif ($i -eq 0 -and $script:wellKnownFolderNames -contains $name) {
                $children | Where-Object { $_.wellKnownName -ieq $name }
            } else {
                $children | Where-Object { $_.displayName -ieq $name }
            })
            if (!$matches.Count -and $i -eq 0 -and $script:wellKnownFolderNames -contains $name)
            {
                if ($Context.Archive -and $name -ieq "Archive")
                {
                    $matches = @($children | Where-Object { $_.wellKnownName -ieq $name })
                }
                else
                {
                    $matches = @($children | Where-Object { $_.displayName -ieq $name })
                }
            }
            if ($matches.Count -gt 1) { Log "Multiple folders named '$name'; using the first match." Yellow }
            if ($matches.Count) { $folder = $matches[0] }
            elseif ($Create)
            {
                $body = @{ displayName = $name; type = "IPF.Note" } | ConvertTo-Json
                $folder = (Invoke-AdminRequest "POST" $collectionUrl $body $Context 0).Data
                Log "Created folder '$name' in mailbox $($Context.MailboxId)" Green
            }
            else
            {
                Log "Folder '$currentPath' not found in mailbox $($Context.MailboxId)" Red
                return $null
            }
        }
        if ([string]::IsNullOrWhiteSpace([string]$folder.id)) { throw "Folder '$currentPath' has no ID." }
        $cache[$currentPath] = $folder
    }
    return $folder
}

# Well-known folder names from https://learn.microsoft.com/en-us/graph/api/resources/mailfolder?view=graph-rest-1.0
$script:wellKnownFolderNames = @(
    "archive",
    "clutter",
    "conflicts",
    "conversationhistory",
    "deleteditems",
    "drafts",
    "inbox",
    "junkemail",
    "localfailures",
    "msgfolderroot",
    "outbox",
    "recoverableitemsdeletions",
    "scheduled",
    "searchfolders",
    "sentitems",
    "serverfailures",
    "syncissues"
)

# Helper function to get the folder cache for the specified mailbox
function GetCurrentFolderCache($Mailbox)
{
    # Get or create cache for this mailbox
    if (-not $script:folderCaches.ContainsKey($Mailbox))
    {
        $script:folderCaches[$Mailbox] = @{}
        LogVerbose "Created new folder cache for mailbox: $Mailbox"
    }
    
    return $script:folderCaches[$Mailbox]
}

# Function to find a folder by path (e.g., "\inbox\subfolder1")
function FindFolder($folderPath, $Mailbox)
{
    LogVerbose "Searching for folder path: $folderPath in mailbox: $Mailbox"
    
    # Normalize the path (remove leading/trailing backslashes, convert to lowercase)
    $folderPath = $folderPath.Trim('\').ToLower()
    
    # Build the base URL for this mailbox
    $mailboxBaseUrl = "https://graph.microsoft.com/v1.0/users/$Mailbox/"
    
    # Get the cache for the specified mailbox
    $cache = GetCurrentFolderCache $Mailbox
    
    # Check cache first
    if ($cache.ContainsKey($folderPath))
    {
        LogVerbose "Found folder in cache: $folderPath"
        return $cache[$folderPath]
    }
    
    # Split the path into individual folder names
    $pathParts = $folderPath -split '\\'
    
    $currentFolderId = $null
    $currentPath = ""
    
    for ($i = 0; $i -lt $pathParts.Length; $i++)
    {
        $folderName = $pathParts[$i]
        
        # Build the current path being processed
        if ($i -eq 0)
        {
            $currentPath = $folderName
        }
        else
        {
            $currentPath += "\$folderName"
        }
        
        # Check if this path is already cached
        if ($cache.ContainsKey($currentPath))
        {
            $currentFolderId = $cache[$currentPath].id
            LogVerbose "Found cached folder: $currentPath (ID: $currentFolderId)"
            continue
        }
        
        # Process the current folder level
        if ($i -eq 0)
        {
            # This is the root level - check if it's a well-known folder name
            if ($script:wellKnownFolderNames -contains $folderName)
            {
                LogVerbose "Accessing well-known folder: $folderName"
                $url = "$($mailboxBaseUrl)mailFolders/$folderName"
                $result = GET $url
                
                if ($result)
                {
                    $folder = $result | ConvertFrom-Json
                    $currentFolderId = $folder.id
                    $cache[$currentPath] = $folder
                    Log "Found well-known folder '$folderName' with ID: $currentFolderId"
                }
                else
                {
                    Log "Failed to access well-known folder '$folderName'" Red
                    return $null
                }
            }
            else
            {
                Log "Invalid root folder name '$folderName'. Must be one of the well-known folder names: $($script:wellKnownFolderNames -join ', ')" Red
                return $null
            }
        }
        else
        {
            # This is a subfolder - search for it under the current parent folder
            LogVerbose "Searching for subfolder '$folderName' under parent folder ID: $currentFolderId"
            $url = "$($mailboxBaseUrl)mailFolders/$currentFolderId/childFolders?`$filter=displayName eq '$folderName'"
            $result = GET $url
            
            if ($result)
            {
                $folders = ($result | ConvertFrom-Json).value
                if ($folders.Count -gt 0)
                {
                    $folder = $folders[0]
                    $currentFolderId = $folder.id
                    $cache[$currentPath] = $folder
                    LogVerbose "Found subfolder '$folderName' with ID: $currentFolderId"
                    
                    if ($folders.Count -gt 1)
                    {
                        Log "Warning: Multiple subfolders found with name '$folderName', using first match"
                    }
                }
                else
                {
                    Log "Subfolder '$folderName' not found under parent folder" Red
                    return $null
                }
            }
            else
            {
                Log "Failed to search for subfolder '$folderName'" Red
                return $null
            }
        }
    }
    
    # Return the final folder object from cache
    if ($cache.ContainsKey($folderPath))
    {
        Log "Successfully resolved folder path: $folderPath"
        return $cache[$folderPath]
    }
    
    Log "Folder path '$folderPath' could not be resolved" Red
    return $null
}

# Function to create a folder
function CreateFolder($parentFolderId, $folderName, $Mailbox)
{
    LogVerbose "Creating folder '$folderName' under parent folder ID: $parentFolderId in mailbox: $Mailbox"
    
    # Build the base URL for this mailbox
    $mailboxBaseUrl = "https://graph.microsoft.com/v1.0/users/$Mailbox/"
    
    # Build the request body
    $folderRequest = @{
        displayName = $folderName
    } | ConvertTo-Json
    
    # Create the folder
    $url = "$($mailboxBaseUrl)mailFolders/$parentFolderId/childFolders"
    $result = POST $url $folderRequest
    
    if ($result)
    {
        $folder = $result | ConvertFrom-Json
        Log "Created folder '$folderName' with ID: $($folder.id)" Green
        return $folder
    }
    else
    {
        Log "Failed to create folder '$folderName'" Red
        return $null
    }
}

# Function to find or create a folder by path
function FindOrCreateFolder($folderPath, $Mailbox)
{
    LogVerbose "Finding or creating folder path: $folderPath in mailbox: $Mailbox"
    
    # Keep the original path for folder creation (preserves case)
    $originalPath = $folderPath.Trim('\\')
    
    # Normalize the path for cache lookups (lowercase)
    $normalizedPath = $originalPath.ToLower()
    
    # Build the base URL for this mailbox
    $mailboxBaseUrl = "https://graph.microsoft.com/v1.0/users/$Mailbox/"
    
    # Get the cache for the specified mailbox
    $cache = GetCurrentFolderCache $Mailbox
    
    # Check cache first (using normalized path)
    if ($cache.ContainsKey($normalizedPath))
    {
        LogVerbose "Found folder in cache: $normalizedPath"
        return $cache[$normalizedPath]
    }
    
    # Split the paths into individual folder names
    $pathParts = $normalizedPath -split '\\'
    $originalPathParts = $originalPath -split '\\'
    
    $currentFolderId = $null
    $currentPath = ""
    $currentOriginalPath = ""
    
    for ($i = 0; $i -lt $pathParts.Length; $i++)
    {
        $folderName = $pathParts[$i]
        $originalFolderName = $originalPathParts[$i]
        
        # Build the current path being processed
        if ($i -eq 0)
        {
            $currentPath = $folderName
            $currentOriginalPath = $originalFolderName
        }
        else
        {
            $currentPath += "\$folderName"
            $currentOriginalPath += "\$originalFolderName"
        }
        
        # Check if this path is already cached (using normalized path)
        if ($cache.ContainsKey($currentPath))
        {
            $currentFolderId = $cache[$currentPath].id
            LogVerbose "Found cached folder: $currentPath (ID: $currentFolderId)"
            continue
        }
        
        # Process the current folder level
        if ($i -eq 0)
        {
            # This is the root level - check if it's a well-known folder name
            if ($script:wellKnownFolderNames -contains $folderName)
            {
                LogVerbose "Accessing well-known folder: $folderName"
                $url = "$($mailboxBaseUrl)mailFolders/$folderName"
                $result = GET $url
                
                if ($result)
                {
                    $folder = $result | ConvertFrom-Json
                    $currentFolderId = $folder.id
                    $cache[$currentPath] = $folder
                    LogVerbose "Found well-known folder '$folderName' with ID: $currentFolderId"
                }
                else
                {
                    Log "Failed to access well-known folder '$folderName'" Red
                    return $null
                }
            }
            else
            {
                Log "Invalid root folder name '$folderName'. Must be one of the well-known folder names: $($script:wellKnownFolderNames -join ', ')" Red
                return $null
            }
        }
        else
        {
            # This is a subfolder - search for it under the current parent folder
            LogVerbose "Searching for subfolder '$folderName' under parent folder ID: $currentFolderId"
            $url = "$($mailboxBaseUrl)mailFolders/$currentFolderId/childFolders?`$filter=displayName eq '$folderName'"
            $result = GET $url
            
            if ($result)
            {
                $folders = ($result | ConvertFrom-Json).value
                if ($folders.Count -gt 0)
                {
                    $folder = $folders[0]
                    $currentFolderId = $folder.id
                    $cache[$currentPath] = $folder
                    LogVerbose "Found subfolder '$folderName' with ID: $currentFolderId"
                    
                    if ($folders.Count -gt 1)
                    {
                        Log "Warning: Multiple subfolders found with name '$folderName', using first match" Yellow
                    }
                }
                else
                {
                    # Subfolder not found, create it if CreateFolders is set
                    if ($CreateFolders)
                    {
                        $folder = CreateFolder $currentFolderId $originalFolderName $Mailbox
                        if ($folder)
                        {
                            $currentFolderId = $folder.id
                            $cache[$currentPath] = $folder
                        }
                        else
                        {
                            Log "Failed to create subfolder '$originalFolderName'" Red
                            return $null
                        }
                    }
                    else
                    {
                        Log "Subfolder '$folderName' not found under parent folder" Red
                        return $null
                    }
                }
            }
            else
            {
                Log "Failed to search for subfolder '$folderName'" Red
                return $null
            }
        }
    }
    
    # Return the final folder object from cache (using normalized path)
    if ($cache.ContainsKey($normalizedPath))
    {
        Log "Successfully resolved folder path: $originalPath"
        return $cache[$normalizedPath]
    }
    
    Log "Folder path '$originalPath' could not be resolved" Red
    return $null
}

# Function to generate OData filter for date-based filtering during export
function Get-DateFilterForExport()
{
    $filters = @()
    
    # Created date filters
    if ($script:OnlyItemsCreatedBefore)
    {
        $dateString = $script:OnlyItemsCreatedBefore.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
        $filters += "createdDateTime lt $dateString"
        LogVerbose "Added filter: createdDateTime lt $dateString"
    }
    
    if ($script:OnlyItemsCreatedAfter)
    {
        $dateString = $script:OnlyItemsCreatedAfter.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
        $filters += "createdDateTime gt $dateString"
        LogVerbose "Added filter: createdDateTime gt $dateString"
    }
    
    # Sent/Received date filters
    if ($script:OnlyItemsSentReceivedBefore)
    {
        $dateString = $script:OnlyItemsSentReceivedBefore.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
        $filters += "receivedDateTime lt $dateString"
        LogVerbose "Added filter: receivedDateTime lt $dateString"
    }
    
    if ($script:OnlyItemsSentReceivedAfter)
    {
        $dateString = $script:OnlyItemsSentReceivedAfter.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
        $filters += "receivedDateTime gt $dateString"
        LogVerbose "Added filter: receivedDateTime gt $dateString"
    }
    
    # Modified date filters
    if ($script:OnlyItemsModifiedBefore)
    {
        $dateString = $script:OnlyItemsModifiedBefore.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
        $filters += "lastModifiedDateTime lt $dateString"
        LogVerbose "Added filter: lastModifiedDateTime lt $dateString"
    }
    
    if ($script:OnlyItemsModifiedAfter)
    {
        $dateString = $script:OnlyItemsModifiedAfter.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
        $filters += "lastModifiedDateTime gt $dateString"
        LogVerbose "Added filter: lastModifiedDateTime gt $dateString"
    }
    
    # Combine filters with 'and'
    if ($filters.Count -gt 0)
    {
        $filterString = $filters -join ' and '
        LogVerbose "Generated OData filter: $filterString"
        return $filterString
    }
    
    return $null
}

# Function to test if an item's date metadata is within the specified range
function Test-ItemDateWithinRange($metadata)
{
    # If no metadata is provided, default is to process the item
    if (!$metadata)
    {
        LogVerbose "No metadata available for date validation, defaulting to process item"
        return $true
    }
    
    try
    {
        $metadataObj = $metadata | ConvertFrom-Json
        
        # Check created date filters
        if ($script:OnlyItemsCreatedBefore -and $metadataObj.createdDateTime)
        {
            $createdDate = [DateTime]::Parse($metadataObj.createdDateTime)
            if ($createdDate -ge $script:OnlyItemsCreatedBefore)
            {
                LogVerbose "Item created date ($createdDate) is not before $($script:OnlyItemsCreatedBefore), skipping"
                return $false
            }
        }
        
        if ($script:OnlyItemsCreatedAfter -and $metadataObj.createdDateTime)
        {
            $createdDate = [DateTime]::Parse($metadataObj.createdDateTime)
            if ($createdDate -le $script:OnlyItemsCreatedAfter)
            {
                LogVerbose "Item created date ($createdDate) is not after $($script:OnlyItemsCreatedAfter), skipping"
                return $false
            }
        }
        
        # Check sent/received date filters
        if ($script:OnlyItemsSentReceivedBefore -and $metadataObj.receivedDateTime)
        {
            $receivedDate = [DateTime]::Parse($metadataObj.receivedDateTime)
            if ($receivedDate -ge $script:OnlyItemsSentReceivedBefore)
            {
                LogVerbose "Item received date ($receivedDate) is not before $($script:OnlyItemsSentReceivedBefore), skipping"
                return $false
            }
        }
        
        if ($script:OnlyItemsSentReceivedAfter -and $metadataObj.receivedDateTime)
        {
            $receivedDate = [DateTime]::Parse($metadataObj.receivedDateTime)
            if ($receivedDate -le $script:OnlyItemsSentReceivedAfter)
            {
                LogVerbose "Item received date ($receivedDate) is not after $($script:OnlyItemsSentReceivedAfter), skipping"
                return $false
            }
        }
        
        # Check modified date filters
        if ($script:OnlyItemsModifiedBefore -and $metadataObj.lastModifiedDateTime)
        {
            $modifiedDate = [DateTime]::Parse($metadataObj.lastModifiedDateTime)
            if ($modifiedDate -ge $script:OnlyItemsModifiedBefore)
            {
                LogVerbose "Item modified date ($modifiedDate) is not before $($script:OnlyItemsModifiedBefore), skipping"
                return $false
            }
        }
        
        if ($script:OnlyItemsModifiedAfter -and $metadataObj.lastModifiedDateTime)
        {
            $modifiedDate = [DateTime]::Parse($metadataObj.lastModifiedDateTime)
            if ($modifiedDate -le $script:OnlyItemsModifiedAfter)
            {
                LogVerbose "Item modified date ($modifiedDate) is not after $($script:OnlyItemsModifiedAfter), skipping"
                return $false
            }
        }
        
        # All date checks passed (or no relevant dates in metadata)
        return $true
    }
    catch
    {
        Log "Failed to parse metadata for date validation: $($_.Exception.Message)" Yellow
        # Default to processing if metadata can't be parsed
        return $true
    }
}

# Function to get items from a folder using the export API (beta endpoint)
function ListItemsForExport($folderId, $folderName)
{
    LogVerbose "Retrieving items for export from folder: $folderName"
    
    $items = @()
    if ($script:useAdminFolders)
    {
        $base = Get-AdminMailboxUrl $script:sourceContext
        $url = "$base/folders/$([Uri]::EscapeDataString([string]$folderId))/items"
        $dateFilter = Get-DateFilterForExport
        if ($dateFilter) { $url += "?`$filter=$dateFilter" }
        $seen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        while ($url)
        {
            $page = Invoke-AdminRequest "GET" $url $null $script:sourceContext
            if (!$seen.Add($page.Url)) { throw "Repeated item collection page: $($page.Url)" }
            if ($null -eq $page.Data.PSObject.Properties["value"] -or $page.Data.value -isnot [array])
            {
                throw "Expected an item collection at $($page.Url)."
            }
            $itemsUrl = $page.Url.Split('?')[0]
            foreach ($item in $page.Data.value)
            {
                if ($null -eq $item) { $item = [PSCustomObject]@{ id = $null } }
                $item | Add-Member -NotePropertyName ExportItemsUrl -NotePropertyValue $itemsUrl
                $items += $item
            }
            $next = $page.Data.'@odata.nextLink'
            $url = if ($next) { ResolveGraphRequestUrl $next $page.Url } else { $null }
        }
        Log "Total items retrieved from '$folderName': $($items.Count)"
        return $items
    }
    # Use the correct mailbox export API endpoint
    # GET /admin/exchange/mailboxes/{mailboxId}/folders/{mailboxFolderId}/items
    $url = "https://graph.microsoft.com/beta/admin/exchange/mailboxes/$SourceMailbox/folders/$folderId/items"
    
    # Apply date filter if any date parameters are specified
    $dateFilter = Get-DateFilterForExport
    if ($dateFilter)
    {
        $url += "?`$filter=$dateFilter"
        Log "Applying date filter for export: $dateFilter"
    }
    
    do
    {
        $result = GET $url
        if ($result)
        {
            $data = $result | ConvertFrom-Json
            if ($data.value)
            {
                $items += $data.value
                Log "Retrieved $($data.value.Count) items (total: $($items.Count))"
            }
            $url = $data.'@odata.nextLink'
        }
        else
        {
            $url = $null
        }
    } while ($url)
    
    Log "Total items retrieved from '$folderName': $($items.Count)"
    return $items
}

# Function to export an item using the beta mailbox export API
function ExportItem($folderId, $itemId, $itemsUrl)
{
    LogVerbose "Exporting item: $itemId from folder: $folderId"

    if ($script:useAdminFolders)
    {
        if (!$itemsUrl) { throw "The routed item collection URL is required for export." }
        $metadataResponse = Invoke-AdminRequest "GET" "$itemsUrl/$([Uri]::EscapeDataString([string]$itemId))" $null $script:sourceContext
        $metadata = $metadataResponse.Body
        $routedPath = ([Uri]$metadataResponse.Url).AbsolutePath
        if ($routedPath -notmatch '^/beta/admin/exchange/mailboxes/(?<mailbox>[^/]+)/folders(?:/[^/]+|\([^/]+\))/items(?:/[^/]+|\([^/]+\))$')
        {
            throw "Cannot determine the mailbox for the routed export item."
        }
        $routedMailbox = [Uri]::UnescapeDataString($Matches.mailbox)
        $routedItemId = [string]$metadataResponse.Data.id
        if (!$routedItemId) { throw "The exported item's metadata has no ID." }
        $exportUrl = "https://graph.microsoft.com/beta/admin/exchange/mailboxes/$routedMailbox/exportItems"
        $exportRequest = @{ ItemIds = @($routedItemId) } | ConvertTo-Json -Depth 10
        $seen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        while ($true)
        {
            if (!$seen.Add($exportUrl) -or $seen.Count -gt 10) { throw "Export item redirect loop or limit exceeded." }
            $response = Invoke-AdminRequest "POST" $exportUrl $exportRequest $script:sourceContext
            $results = @($response.Data.value)
            if ($results.Count -ne 1 -or $null -eq $results[0]) { throw "Export returned an unexpected item response." }
            $item = $results[0]
            if ($item.Error.code -eq "ErrorArchiveFolderMovedPermanently")
            {
                if ([string]::IsNullOrWhiteSpace([string]$item.Error.message)) { throw "Export redirect has no URL." }
                $exportUrl = ResolveGraphRequestUrl $item.Error.message $response.Url
                continue
            }
            if ($item.Error -or [string]::IsNullOrEmpty([string]$item.data))
            {
                throw "Export failed for item ${itemId}: $($item.Error.code) $($item.Error.message)"
            }
            return @{ metadata = $metadata; exportData = $response.Body }
        }
    }
    
    # Stage 1: Get the item metadata
    # GET /admin/exchange/mailboxes/{mailboxId}/folders/{mailboxFolderId}/items/{mailboxItemId}
    $metadataUrl = "https://graph.microsoft.com/beta/admin/exchange/mailboxes/$SourceMailbox/folders/$folderId/items/$itemId"
    $metadata = rawGET $metadataUrl
    
    if (!$metadata)
    {
        Log "Failed to retrieve item metadata for $itemId" Red
        return $null
    }
    
    LogVerbose "Retrieved item metadata for $itemId"
    
    # Stage 2: Export the item data using the exportItems API
    # POST /admin/exchange/mailboxes/{mailboxId}/exportItems
    $exportUrl = "https://graph.microsoft.com/beta/admin/exchange/mailboxes/$SourceMailbox/exportItems"
    
    # Build the request body with the item IDs to export
    # The API expects ItemIds as an array of item IDs
    $exportRequest = @{
        ItemIds = @($itemId)
    } | ConvertTo-Json -Depth 10
    
    $exportData = POST $exportUrl $exportRequest
    
    if (!$exportData)
    {
        Log "Failed to export item data for $itemId" Red
        return $null
    }
    
    # Check for archive mailbox redirect (ErrorArchiveFolderMovedPermanently)
    $exportDataObj = $exportData | ConvertFrom-Json
    if ($exportDataObj.value -and $exportDataObj.value.Count -gt 0)
    {
        $item = $exportDataObj.value[0]
        if ($item.Error -and $item.Error.code -eq "ErrorArchiveFolderMovedPermanently")
        {
            # Item is in an auxiliary archive mailbox, retry with redirect URL
            $redirectUrl = $item.Error.message
            if (![String]::IsNullOrEmpty($redirectUrl))
            {
                LogVerbose "Item in auxiliary archive, redirecting to: $redirectUrl"
                Log "Item $itemId is in auxiliary archive mailbox, following redirect" Yellow
                
                # Retry the export with the redirect URL
                $exportData = POST $redirectUrl $exportRequest
                
                if (!$exportData)
                {
                    Log "Failed to export item data from auxiliary archive for $itemId" Red
                    return $null
                }
            }
            else
            {
                Log "ErrorArchiveFolderMovedPermanently but no redirect URL provided for $itemId" Red
                return $null
            }
        }
    }
    
    LogVerbose "Successfully exported item $itemId"
    
    # Return both metadata and export data
    return @{
        metadata = $metadata
        exportData = $exportData
    }
}

# Function to save exported item (metadata and data) to files
function SaveExportedItemToFiles($exportResult, $messageId, $folderPath, $receivedDateTime)
{
    if ([String]::IsNullOrEmpty($ExportPath))
    {
        LogVerbose "ExportPath not specified, skipping file save"
        return $false
    }
    
    if (!$exportResult -or !$exportResult.metadata -or !$exportResult.exportData)
    {
        Log "No export data to save for message $messageId" Yellow
        return $false
    }
    
    try
    {
        # Normalize the folder path (remove leading backslash)
        $normalizedFolderPath = $folderPath.Trim('\')
        
        # Create the target directory path
        $targetDirectory = Join-Path -Path $ExportPath -ChildPath $normalizedFolderPath
        
        # Create directory if it doesn't exist
        if (-not (Test-Path -Path $targetDirectory))
        {
            New-Item -ItemType Directory -Path $targetDirectory -Force | Out-Null
            LogVerbose "Created directory: $targetDirectory"
        }
        
        # Save metadata as JSON file with .metadata.json extension
        $metadataFileName = "$messageId.metadata.json"
        $metadataFilePath = Join-Path -Path $targetDirectory -ChildPath $metadataFileName
        [System.IO.File]::WriteAllText($metadataFilePath, $exportResult.metadata)
        LogVerbose "Saved metadata to: $metadataFilePath"
        
        # Save export data as JSON file
        $dataFileName = "$messageId.json"
        $dataFilePath = Join-Path -Path $targetDirectory -ChildPath $dataFileName
        [System.IO.File]::WriteAllText($dataFilePath, $exportResult.exportData)
        LogVerbose "Saved data to: $dataFilePath"
        
        Log "Saved item files: $messageId.metadata.json and $messageId.json (Received: $receivedDateTime)"
        return $true
    }
    catch
    {
        Log "Failed to save item $messageId to files: $($_.Exception.Message)" Red
        return $false
    }
}

# Function to read exported item (metadata and data) from files
function ReadExportedItemFromFiles($dataFilePath)
{
    try
    {
        # Check if the data file exists
        if (-not (Test-Path -Path $dataFilePath))
        {
            Log "Data file not found: $dataFilePath" Red
            return $null
        }
        
        # Metadata file path (same name with .metadata.json extension)
        $messageId = [System.IO.Path]::GetFileNameWithoutExtension($dataFilePath)
        $directory = [System.IO.Path]::GetDirectoryName($dataFilePath)
        $metadataFilePath = Join-Path -Path $directory -ChildPath "$messageId.metadata.json"
        
        # Read the data file
        $exportData = [System.IO.File]::ReadAllText($dataFilePath)
        LogVerbose "Read export data from: $dataFilePath"
        
        # Read metadata file (optional - for logging purposes)
        $metadata = $null
        if (Test-Path -Path $metadataFilePath)
        {
            $metadata = [System.IO.File]::ReadAllText($metadataFilePath)
            LogVerbose "Read metadata from: $metadataFilePath"
        }
        else
        {
            LogVerbose "Metadata file not found: $metadataFilePath"
        }
        
        # Return both metadata and export data
        return @{
            metadata = $metadata
            exportData = $exportData
            messageId = $messageId
        }
    }
    catch
    {
        Log "Failed to read exported item from files: $($_.Exception.Message)" Red
        return $null
    }
}

# Function to import an item to a target mailbox
function ImportItemToMailbox($targetMailbox, $folderId, $exportData, $visitedMailboxes)
{
    LogVerbose "Importing item to mailbox: $targetMailbox, folder: $folderId"
    if ($null -eq $visitedMailboxes) { $visitedMailboxes = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase) }
    if (!$visitedMailboxes.Add([string]$targetMailbox) -or $visitedMailboxes.Count -gt 10)
    {
        Log "Import mailbox redirect loop or limit exceeded for $targetMailbox" Red
        return @{ Success = $false; DataSize = 0 }
    }
    
    # Initialize result object
    $result = @{
        Success = $false
        DataSize = 0
    }
    
    # Step 1: Create an import session to get the upload URL
    # POST /admin/exchange/mailboxes/{mailboxId}/createImportSession
    $createSessionUrl = "https://graph.microsoft.com/beta/admin/exchange/mailboxes/$targetMailbox/createImportSession"
    
    try
    {
        # Build the request body for creating the import session
        $sessionRequest = @{
            folderId = $folderId
        } | ConvertTo-Json -Depth 10
        
        $importSessionAttempts = 0
        $sessionResult = $null

        while ($importSessionAttempts -lt 3 -and !$sessionResult)
        {
            LogVerbose "Creating import session for folder: $folderId"        
            if ($script:useAdminFolders)
            {
                $sessionResult = (Invoke-AdminRequest "POST" $createSessionUrl $sessionRequest $script:targetContext 0).Body
            }
            else
            {
                $sessionResult = POST $createSessionUrl $sessionRequest
            }
            if (!$sessionResult)
            {
                LogVerbose "Failed to create import session on attempt $($importSessionAttempts + 1)"
                $importSessionAttempts++
            }
        }
        
        if (!$sessionResult)
        {
            Log "Failed to create import session" Red
            return $result
        }
        
        # Parse the session response to get the import URL
        $sessionData = $sessionResult | ConvertFrom-Json
        $uploadUrl = $sessionData.importUrl
        
        if ([String]::IsNullOrEmpty($uploadUrl))
        {
            Log "No import URL returned from import session" Red
            return $result
        }
        
        LogVerbose "Import session created, import URL: $uploadUrl"
        
        # Step 2: Upload the exported data to the import URL
        LogVerbose "Uploading exported data to import session"
        
        # Parse the export data to extract the message data
        $exportDataObj = $exportData | ConvertFrom-Json
        
        # Log the structure for debugging
        LogVerbose "Export data structure: $($exportDataObj | ConvertTo-Json -Depth 2 -Compress)"
        
        # The export API returns: {"@odata.context": "...", "value": [{"itemId": "...", "changeKey": "...", "data": "..."}]}
        # The import API expects: {"FolderId": "...", "Mode": "create", "Data": "..."}
        
        if ($exportDataObj.value -and $exportDataObj.value.Count -gt 0)
        {
            $messageData = $exportDataObj.value[0].data
            
            if ([String]::IsNullOrEmpty($messageData))
            {
                Log "No message data found in export response" Red
                return $result
            }
            
            # Store the data size for statistics
            $result.DataSize = $messageData.Length
            
            LogVerbose "Extracted message data (length: $($messageData.Length) characters)"
            
            # Construct the import request body per API documentation
            $importBody = @{
                FolderId = $folderId
                Mode = "create"
                Data = $messageData
            } | ConvertTo-Json -Depth 10
        }
        else
        {
            Log "Export data does not contain expected 'value' array" Red
            return $result
        }
        
        # The import URL is pre-authenticated (token in URL), so we should not include auth headers
        # Use minimal headers for the POST request
        $uploadHeaders = @{
            'Content-Type' = 'application/json'
        }
        
        $invokeParameters = @{
            Method = "POST"
            Uri = $uploadUrl
            Headers = $uploadHeaders
            Body = $importBody
            ContentType = "application/json"
        }
        if ($script:useAdminFolders) { $invokeParameters.MaximumRedirection = 0 }
               
        $maxRetries = 5
        $retryCount = 0
        $uploadSuccess = $false
        $uploadResult = $null
        
        while ($retryCount -le $maxRetries -and !$uploadSuccess)
        {
            try
            {
                # Trace web request (but not the payload)
                if ($TraceGraphCalls)
                {
                    if ($retryCount -gt 0)
                    {
                        "Retry attempt $retryCount of $maxRetries" | out-file $script:traceFile -Append
                    }
                    Add-Content -Path $script:traceFile -Value "POST $uploadUrl"
                    $uploadHeaders.GetEnumerator() | Where-Object { $_.Key -ne "Authorization" } | ForEach-Object {
                        "$($_.Key): $($_.Value)" | out-file $script:traceFile -Append
                    }
                    "Date: $([datetime]::UtcNow.ToString('r'))" | out-file $script:traceFile -Append
                    "(Request body omitted - message data payload)" | out-file $script:traceFile -Append
                }
                
                $uploadResult = Invoke-WebRequest @invokeParameters -ErrorAction Stop
                
                # Trace web response
                if ($TraceGraphCalls)
                {
                    "" | out-file $script:traceFile -Append
                    "HTTP $($uploadResult.StatusCode) $($uploadResult.StatusDescription)" | out-file $script:traceFile -Append
                    $uploadResult.Headers.GetEnumerator() | ForEach-Object {
                        "$($_.Key): $($_.Value)" | out-file $script:traceFile -Append
                    }
                    "" | out-file $script:traceFile -Append
                    $uploadResult.Content | out-file $script:traceFile -Append
                    "`r`n" | out-file $script:traceFile -Append
                }
                
                $uploadSuccess = $true
            }
            catch
            {
                $statusCode = 0
                $retryAfter = 0
                $rateLimitReason = ""
                $shouldRetry = $false
                $isArchiveRedirect = $false
                $redirectMailboxId = $null
                
                # Extract status code and check if it's a throttling error or archive redirect
                if ($_.Exception.Response)
                {
                    try
                    {
                        $statusCode = [int]$_.Exception.Response.StatusCode
                        $statusDescription = $_.Exception.Response.StatusDescription
                        if ([string]::IsNullOrEmpty($statusDescription))
                        {
                            $statusDescription = $_.Exception.Response.ReasonPhrase
                        }
                        
                        # Log HTTP error status to trace file
                        if ($TraceGraphCalls)
                        {
                            "" | out-file $script:traceFile -Append
                            "HTTP $statusCode $statusDescription" | out-file $script:traceFile -Append
                        }
                        
                        # The service can report an auxiliary archive in a 308 or 409 response.
                        if ($statusCode -in @(308, 409) -and $_.ErrorDetails.Message)
                        {
                            $errorObj = $_.ErrorDetails.Message | ConvertFrom-Json -ErrorAction SilentlyContinue
                            $errorMessage = if ($errorObj.error.message) { $errorObj.error.message } else { $errorObj.Message }
                            if ($errorMessage)
                            {
                                if ($errorMessage -match 'The target session is expected in mailbox (MBX:[0-9a-fA-F-]{36}@[0-9a-fA-F-]{36})')
                                {
                                    $redirectMailboxId = $matches[1]
                                    $isArchiveRedirect = $true
                                    Log "Target folder is in auxiliary archive mailbox: $redirectMailboxId" Yellow
                                }
                            }
                        }
                        
                        # Parse response headers (single loop for both extraction and logging)
                        $headers = $_.Exception.Response.Headers
                        if ($headers)
                        {
                            $rateLimitExceeded = ""
                            foreach ($header in $headers)
                            {
                                # Log header if tracing
                                if ($TraceGraphCalls)
                                {
                                    "$($header.Key): $($header.Value -join ', ')" | out-file $script:traceFile -Append
                                }
                                
                                # Extract throttling-related headers
                                if ($statusCode -eq 429)
                                {
                                    if ($header.Key -eq 'Retry-After')
                                    {
                                        $retryAfter = [int]($header.Value -join '')
                                    }
                                    elseif ($header.Key -eq 'Rate-Limit-Reason')
                                    {
                                        $rateLimitReason = $header.Value -join ''
                                    }
                                    elseif ($header.Key -eq 'RateLimit-Exceeded')
                                    {
                                        $rateLimitExceeded = $header.Value -join ''
                                    }
                                }
                            }
                            $rateLimitReason = "$rateLimitExceeded $rateLimitReason".Trim()

                        }
                        
                        # Set retry flag for throttling errors
                        if ($statusCode -eq 429)
                        {
                            $shouldRetry = $true
                        }
                        
                        # Log response body/payload
                        if ($TraceGraphCalls)
                        {
                            "" | out-file $script:traceFile -Append
                            if ($_.ErrorDetails.Message)
                            {
                                $_.ErrorDetails.Message | out-file $script:traceFile -Append
                            }
                            else
                            {
                                "(No error response payload)" | out-file $script:traceFile -Append
                            }
                        }
                    }
                    catch
                    {
                        if ($TraceGraphCalls)
                        {
                            "Unable to retrieve error response details: $($_.Exception.Message)" | out-file $script:traceFile -Append
                        }
                    }
                }
                else
                {
                    if ($TraceGraphCalls)
                    {
                        "" | out-file $script:traceFile -Append
                        "HTTP ERROR (no response object available)" | out-file $script:traceFile -Append
                        "" | out-file $script:traceFile -Append
                        if ($_.ErrorDetails.Message)
                        {
                            $_.ErrorDetails.Message | out-file $script:traceFile -Append
                        }
                        else
                        {
                            "(No error response payload)" | out-file $script:traceFile -Append
                        }
                    }
                }
                
                # Handle archive mailbox redirect (HTTP 409)
                if ($isArchiveRedirect -and $redirectMailboxId)
                {
                    if ($script:targetContext.Tenant -and $redirectMailboxId -notmatch "@$([Regex]::Escape($script:targetContext.Tenant))$")
                    {
                        Log "Rejected import redirect to a different tenant: $redirectMailboxId" Red
                        return $result
                    }
                    Log "Recreating import session for auxiliary archive mailbox: $redirectMailboxId" Yellow
                    
                    if ($TraceGraphCalls)
                    {
                        "Detected auxiliary archive redirect, recreating import session..." | out-file $script:traceFile -Append
                        "`r`n" | out-file $script:traceFile -Append
                    }
                    
                    # Retry the entire import process with the correct mailbox ID
                    return ImportItemToMailbox $redirectMailboxId $folderId $exportData $visitedMailboxes
                }
                
                # Handle retry logic for throttling
                if ($shouldRetry -and $retryCount -lt $maxRetries)
                {
                    $retryCount++
                    if ($retryAfter -gt 0)
                    {
                        Log "Throttled 429 $rateLimitReason. Waiting $retryAfter seconds before retry $retryCount of $maxRetries..." Yellow
                        if ($TraceGraphCalls)
                        {
                            "Waiting $retryAfter seconds before retry..." | out-file $script:traceFile -Append
                            "`r`n" | out-file $script:traceFile -Append
                        }
                        Start-Sleep -Seconds $retryAfter
                    }
                    else
                    {
                        # Default wait if no Retry-After header
                        $defaultWait = 30
                        Log "Throttled 429 $rateLimitReason. No Retry-After header, waiting $defaultWait seconds before retry $retryCount of $maxRetries..." Yellow
                        if ($TraceGraphCalls)
                        {
                            "No Retry-After header, waiting $defaultWait seconds before retry..." | out-file $script:traceFile -Append
                            "`r`n" | out-file $script:traceFile -Append
                        }
                        Start-Sleep -Seconds $defaultWait
                    }
                }
                else
                {
                    # No retry, or max retries exceeded
                    if ($TraceGraphCalls)
                    {
                        "`r`n" | out-file $script:traceFile -Append
                    }
                    
                    if ($statusCode -eq 429)
                    {
                        Log "Failed to import item after $retryCount retries (throttling): $($_.Exception.Message)" Red
                    }
                    else
                    {
                        Log "Failed to import item: $($_.Exception.Message)" Red
                    }
                    
                    if ($_.ErrorDetails.Message)
                    {
                        LogVerbose "Error response: $($_.ErrorDetails.Message)"
                    }
                    return $result
                }
            }
        }
        
        if ($uploadSuccess -and ($uploadResult.StatusCode -eq 200 -or $uploadResult.StatusCode -eq 201))
        {
            Log "Successfully imported item to mailbox $targetMailbox"
            $result.Success = $true
            return $result
        }
        else
        {
            Log "Failed to upload data to import session after retries" Red
            return $result
        }
    }
    catch
    {
        # Catch any unexpected errors not related to the web request
        Log "Unexpected error during import: $($_.Exception.Message)" Red
        if ($TraceGraphCalls)
        {
            "" | out-file $script:traceFile -Append
            "UNEXPECTED ERROR: $($_.Exception.Message)" | out-file $script:traceFile -Append
            $_ | out-file $script:traceFile -Append
            "`r`n" | out-file $script:traceFile -Append
        }
        return $result
    }
}

# Function to get child folders from a folder
function GetChildFolders($folderId, $folderPath)
{
    LogVerbose "Getting child folders from: $folderPath"

    if ($script:useAdminFolders)
    {
        $base = Get-AdminMailboxUrl $script:sourceContext
        $url = "$base/folders/$([Uri]::EscapeDataString([string]$folderId))/childFolders"
        foreach ($folder in @(Get-AdminCollection $url $script:sourceContext))
        {
            if (!$folder.id -or !$folder.displayName) { throw "A child folder is missing its ID or display name." }
            @{ id = $folder.id; displayName = $folder.displayName; path = "$folderPath\$($folder.displayName)" }
        }
        return
    }
    
    $childFolders = @()
    $url = "$($script:graphBaseUrl)mailFolders/$folderId/childFolders"
    
    do
    {
        $result = GET $url
        if ($result)
        {
            $data = $result | ConvertFrom-Json
            if ($data.value)
            {
                foreach ($folder in $data.value)
                {
                    # Build the full path for the child folder
                    $childPath = if ($folderPath) { "$folderPath\$($folder.displayName)" } else { $folder.displayName }
                    
                    # Add folder info with full path
                    $childFolders += @{
                        id = $folder.id
                        displayName = $folder.displayName
                        path = $childPath
                    }
                }
            }
            
            # Check for paging
            if ($data.'@odata.nextLink')
            {
                $url = $data.'@odata.nextLink'
            }
            else
            {
                $url = $null
            }
        }
        else
        {
            $url = $null
        }
    } while ($url)
    
    LogVerbose "Found $($childFolders.Count) child folder(s)"
    return $childFolders
}

# Function to process a  folder and optionally its subfolders
function ProcessFolderAndSubfolders($folderPath)
{
    Log "Processing folder: $folderPath"
    
    $folder = if ($script:useAdminFolders) { Find-AdminFolder $folderPath $script:sourceContext $false } else { FindFolder $folderPath $SourceMailbox }
    if (!$folder)
    {
        if ($script:useAdminFolders) { throw "Source folder '$folderPath' was not found." }
        Log "Skipping folder '$folderPath' - not found" Yellow
        return
    }
    
    # Process messages in this folder
    $messages = @(ListItemsForExport $folder.id $folderPath)
    
    if ($messages.Count -gt 0)
    {
        Log "Found $($messages.Count) message(s) in '$folderPath'"

        # Validate target mailbox folder once per folder (if importing)
        $targetFolder = $null
        if (![String]::IsNullOrEmpty($TargetMailbox))
        {
            LogVerbose "Validating target folder in mailbox: $TargetMailbox"
            
            # Use FindOrCreateFolder if CreateFolders is set, otherwise use FindFolder
            if ($script:useAdminFolders)
            {
                $targetFolder = Find-AdminFolder $folderPath $script:targetContext $CreateFolders.IsPresent
            }
            elseif ($CreateFolders)
            {
                $targetFolder = FindOrCreateFolder $folderPath $TargetMailbox
            }
            else
            {
                $targetFolder = FindFolder $folderPath $TargetMailbox
            }
            
            if ($targetFolder)
            {
                Log "Target folder '$folderPath' validated in mailbox $TargetMailbox (ID: $($targetFolder.id))"
            }
            else
            {
                Log "Target folder '$folderPath' not found in mailbox $TargetMailbox, import will be skipped" Yellow
            }
        }

        # Process messages for export
        $exportedCount = 0
        $exportFailedCount = 0
        $importSuccessCount = 0
        $importFailedCount = 0
        if ($script:useAdminFolders -and ![string]::IsNullOrEmpty($TargetMailbox) -and !$targetFolder)
        {
            $importFailedCount = $messages.Count
            $script:statistics.ImportFailed += $messages.Count
        }
        $saveSuccessCount = 0
        $saveFailedCount = 0
        
        foreach ($message in $messages)
        {
            LogVerbose "Processing message: (Received: $($message.receivedDateTime))"
            if ([string]::IsNullOrWhiteSpace([string]$message.id))
            {
                $exportFailedCount++
                $script:statistics.ExportFailed++
                Log "Failed to export an item in '$folderPath': the item has no ID." Red
                continue
            }

            # Export the message content (two-stage process: metadata + data)
            $exportErrorLogged = $false
            try
            {
                $exportResult = ExportItem $folder.id $message.id $message.ExportItemsUrl
            }
            catch
            {
                $exportResult = $null
                $exportErrorLogged = $true
                Log "Failed to export message $($message.id) in '${folderPath}': $($_.Exception.Message)" Red
            }
            
            if ($exportResult)
            {
                $exportedCount++
                $script:statistics.ExportSuccess++
                
                # Save to file system if ExportPath is specified
                if (![String]::IsNullOrEmpty($ExportPath))
                {
                    try
                    {
                        $saved = SaveExportedItemToFiles $exportResult $message.id $folderPath $message.receivedDateTime
                    }
                    catch
                    {
                        $saved = $false
                        Log "Failed to save message $($message.id) in '${folderPath}': $($_.Exception.Message)" Red
                    }
                    if ($saved)
                    {
                        $saveSuccessCount++
                        $script:statistics.SaveSuccess++
                    }
                    else
                    {
                        $saveFailedCount++
                        $script:statistics.SaveFailed++
                    }
                }

                # Import to target mailbox if folder validation succeeded
                if ($targetFolder)
                {
                    $importMailbox = if ($script:useAdminFolders) { $script:targetContext.MailboxId } else { $TargetMailbox }
                    $importErrorLogged = $false
                    try
                    {
                        $importResult = ImportItemToMailbox $importMailbox $targetFolder.id $exportResult.exportData
                    }
                    catch
                    {
                        $importResult = $null
                        $importErrorLogged = $true
                        Log "Failed to import message $($message.id) in '${folderPath}': $($_.Exception.Message)" Red
                    }
                    if ($importResult.Success)
                    {
                        $importSuccessCount++
                        $script:statistics.ImportSuccess++
                        LogVerbose "Successfully imported message $($message.id) to target mailbox"
                    }
                    else
                    {
                        $importFailedCount++
                        $script:statistics.ImportFailed++
                        if (!$importErrorLogged) { Log "Failed to import message $($message.id) to target mailbox" Red }
                    }
                }
            }
            else
            {
                $exportFailedCount++
                $script:statistics.ExportFailed++
                if (!$exportErrorLogged) { Log "Failed to export message $($message.id)" Red }
            }
        }
        
        # Update folders processed count
        $script:statistics.FoldersProcessed++
        
        # Build summary message for this folder
        $summaryParts = @()
        $summaryParts += "Exports: $exportedCount succeeded, $exportFailedCount failed"
        
        if (![String]::IsNullOrEmpty($ExportPath))
        {
            $summaryParts += "Saves: $saveSuccessCount succeeded, $saveFailedCount failed"
        }
        
        if (![String]::IsNullOrEmpty($TargetMailbox))
        {
            $summaryParts += "Imports: $importSuccessCount succeeded, $importFailedCount failed"
        }
        
        $summary = $summaryParts -join " | "
        Log "Complete for '$folderPath': $summary" $(if ($exportFailedCount -eq 0 -and $saveFailedCount -eq 0 -and $importFailedCount -eq 0) { "Green" } else { "Yellow" })
    }
    else
    {
        Log "No messages found in folder '$folderPath'" Yellow
    }
    
    # Process subfolders if IncludeSubfolders is specified
    if ($IncludeSubfolders)
    {
        $childFolders = @(GetChildFolders $folder.id $folderPath)
        
        if ($childFolders.Count -gt 0)
        {
            LogVerbose "Processing $($childFolders.Count) subfolder(s) of '$folderPath'"
            
            foreach ($childFolder in $childFolders)
            {
                # Recursively process each child folder
                ProcessFolderAndSubfolders $childFolder.path
            }
        }
        else
        {
            LogVerbose "No subfolders found in '$folderPath'"
        }
    }
}

# Function to import all exported items from the file system
function ImportFromFileSystem()
{
    if ([String]::IsNullOrEmpty($ImportPath))
    {
        Log "ImportPath not specified" Red
        return
    }
    
    if ([String]::IsNullOrEmpty($TargetMailbox))
    {
        Log "TargetMailbox must be specified when importing from file system" Red
        return
    }
    
    if (-not (Test-Path -Path $ImportPath))
    {
        Log "ImportPath does not exist: $ImportPath" Red
        return
    }
    
    Log "Importing messages from: $ImportPath to mailbox: $TargetMailbox"
    
    # Start timing for import statistics
    $importStartTime = Get-Date
    $totalBytesImported = 0
    $successfulImports = 0
    
    # Find all .json files (excluding .metadata.json files)
    $dataFiles = Get-ChildItem -Path $ImportPath -Filter "*.json" -Recurse | Where-Object { $_.Name -notlike "*.metadata.json" }
    
    if ($dataFiles.Count -eq 0)
    {
        Log "No exported message files found in $ImportPath" Yellow
        return
    }
    
    Log "Found $($dataFiles.Count) message file(s) to import"
    
    # Group files by folder path
    $folderGroups = @{}
    foreach ($file in $dataFiles)
    {
        # Get the relative path from ImportPath
        $relativePath = $file.DirectoryName.Substring($ImportPath.Length).TrimStart('\', '/')
        
        # Normalize path (use backslash as separator)
        $folderPath = $relativePath -replace '/', '\'
        
        if ([String]::IsNullOrEmpty($folderPath))
        {
            Log "Skipping file at root level (no folder path): $($file.Name)" Yellow
            continue
        }
        
        if (-not $folderGroups.ContainsKey($folderPath))
        {
            $folderGroups[$folderPath] = @()
        }
        
        $folderGroups[$folderPath] += $file
    }
    
    Log "Messages organized into $($folderGroups.Count) folder(s)"
    
    # Process each folder
    foreach ($folderPath in $folderGroups.Keys)
    {
        Log "Processing folder: $folderPath"
        
        # Find or create the target folder
        $targetFolder = $null
        if ($script:useAdminFolders)
        {
            $targetFolder = Find-AdminFolder $folderPath $script:targetContext $CreateFolders.IsPresent
        }
        elseif ($CreateFolders)
        {
            $targetFolder = FindOrCreateFolder $folderPath $TargetMailbox
        }
        else
        {
            $targetFolder = FindFolder $folderPath $TargetMailbox
        }
        
        if (-not $targetFolder)
        {
            Log "Target folder '$folderPath' not found in mailbox $TargetMailbox, skipping $($folderGroups[$folderPath].Count) message(s)" Yellow
            $script:statistics.ImportFailed += $folderGroups[$folderPath].Count
            continue
        }
        
        Log "Target folder '$folderPath' validated (ID: $($targetFolder.id))"
        
        # Import each message file in this folder
        $importSuccessCount = 0
        $importFailedCount = 0
        
        foreach ($file in $folderGroups[$folderPath])
        {
            LogVerbose "Importing file: $($file.FullName)"
            
            # Read the exported item from files
            try
            {
                $exportedItem = ReadExportedItemFromFiles $file.FullName
            }
            catch
            {
                Log "Failed to read exported item from $($file.FullName): $($_.Exception.Message)" Red
                $importFailedCount++
                $script:statistics.ImportFailed++
                continue
            }
            
            if (-not $exportedItem)
            {
                Log "Failed to read exported item from: $($file.FullName)" Red
                $importFailedCount++
                $script:statistics.ImportFailed++
                continue
            }
            
            # Extract received date from metadata (if available)
            $receivedDateTime = "Unknown"
            if ($exportedItem.metadata)
            {
                try
                {
                    $metadataObj = $exportedItem.metadata | ConvertFrom-Json
                    if ($metadataObj.receivedDateTime)
                    {
                        $receivedDateTime = $metadataObj.receivedDateTime
                    }
                }
                catch
                {
                    LogVerbose "Failed to parse metadata: $($_.Exception.Message)"
                }
            }
            
            # Validate date range before importing
            try
            {
                $withinRange = Test-ItemDateWithinRange $exportedItem.metadata
            }
            catch
            {
                Log "Failed to validate item $($file.FullName): $($_.Exception.Message)" Red
                $importFailedCount++
                $script:statistics.ImportFailed++
                continue
            }
            if (-not $withinRange)
            {
                LogVerbose "Item does not meet date criteria, skipping: $($file.Name)"
                continue
            }
            
            LogVerbose "Importing message: (Received: $receivedDateTime)"
            
            # Import the item to the target mailbox
            $importMailbox = if ($script:useAdminFolders) { $script:targetContext.MailboxId } else { $TargetMailbox }
            try
            {
                $importResult = ImportItemToMailbox $importMailbox $targetFolder.id $exportedItem.exportData
            }
            catch
            {
                Log "Failed to import $($file.FullName): $($_.Exception.Message)" Red
                $importFailedCount++
                $script:statistics.ImportFailed++
                continue
            }
            
            if ($importResult.Success)
            {
                $importSuccessCount++
                $script:statistics.ImportSuccess++
                $totalBytesImported += $importResult.DataSize
                $successfulImports++
                
                # Format size for display using PowerShell numeric literals
                $sizeDisplay = switch ($importResult.DataSize)
                {
                    {$_ -ge 1GB} { "{0:N2} GB" -f ($_ / 1GB); break }
                    {$_ -ge 1MB} { "{0:N2} MB" -f ($_ / 1MB); break }
                    {$_ -ge 1KB} { "{0:N2} KB" -f ($_ / 1KB); break }
                    default      { "{0:N0} bytes" -f $_ }
                }
                
                Log "Imported: $($file.Name) ($sizeDisplay)"
            }
            else
            {
                $importFailedCount++
                $script:statistics.ImportFailed++
                Log "Failed to import: $($file.Name)" Red
            }
        }
        
        # Update folders processed count
        $script:statistics.FoldersProcessed++
        
        Log "Complete for '$folderPath': Imports: $importSuccessCount succeeded, $importFailedCount failed" $(if ($importFailedCount -eq 0) { "Green" } else { "Yellow" })
    }
    
    # Calculate and display import statistics
    $importEndTime = Get-Date
    $importDuration = ($importEndTime - $importStartTime).TotalSeconds
    
    Log "" 
    Log "=== Import Statistics ===" Cyan
    Log "Total items imported: $successfulImports" Cyan
    Log "Total items failed: $($script:statistics.ImportFailed)" Cyan
    
    if ($successfulImports -gt 0)
    {
        $totalMB = $totalBytesImported / 1MB
        $averageBytes = $totalBytesImported / $successfulImports
        $averageKB = $averageBytes / 1KB
        
        Log "Total data imported: $($totalMB.ToString('N2')) MB ($totalBytesImported bytes)" Cyan
        Log "Average message size: $($averageKB.ToString('N2')) KB ($([int]$averageBytes) bytes)" Cyan
        
        if ($importDuration -gt 0)
        {
            $mbPerSecond = $totalMB / $importDuration
            Log "Import duration: $($importDuration.ToString('N2')) seconds" Cyan
            Log "Import speed: $($mbPerSecond.ToString('N2')) MB/s" Cyan
        }
    }
    Log "========================" Cyan
}

################
# Main code
################

# Cache for folder paths and their IDs (per mailbox)
$script:folderCaches = @{}
$script:useAdminFolders = $SourceArchive.IsPresent -or $TargetArchive.IsPresent
$script:sourceContext = $null
$script:targetContext = $null
if ($defaultTargetMailbox) { Log "No target mailbox or export path specified; copying to the primary mailbox of $SourceMailbox." }
if ($SourceArchive -and [string]::IsNullOrWhiteSpace($SourceMailbox)) { throw "SourceMailbox is required with SourceArchive." }
if ($TargetArchive -and [string]::IsNullOrWhiteSpace($TargetMailbox)) { throw "TargetMailbox is required with TargetArchive." }
if ($script:useAdminFolders)
{
    if (![string]::IsNullOrEmpty($ImportPath) -and $SourceArchive) { throw "SourceArchive cannot be used when importing from the file system." }
    if ([string]::IsNullOrEmpty($ImportPath)) { $script:sourceContext = Get-MailboxContext $SourceMailbox $SourceArchive.IsPresent }
    if (![string]::IsNullOrEmpty($TargetMailbox)) { $script:targetContext = Get-MailboxContext $TargetMailbox $TargetArchive.IsPresent }
}

# Global statistics tracking
$script:statistics = @{
    ExportSuccess = 0
    ExportFailed = 0
    ImportSuccess = 0
    ImportFailed = 0
    SaveSuccess = 0
    SaveFailed = 0
    FoldersProcessed = 0
}

# Check if we're importing from file system or exporting
if (![String]::IsNullOrEmpty($ImportPath))
{
    # Import mode - read from file system and import to target mailbox
    Log "Operating in IMPORT mode (from file system)"
    ImportFromFileSystem
}
else
{
    # Export mode - export from source mailbox
    Log "Operating in EXPORT mode (from source mailbox)"
    
    # Update the base Graph URL to use the source mailbox
    if (![String]::IsNullOrEmpty($SourceMailbox))
    {
        if ($SourceMailbox -eq "me" -and [String]::IsNullOrEmpty($AppSecretKey))
        {
            # Using delegate permissions with "me"
            $script:graphBaseUrl = "https://graph.microsoft.com/v1.0/me/"
        }
        else
        {
            # Using specific mailbox (email address or user ID)
            $script:graphBaseUrl = "https://graph.microsoft.com/v1.0/users/$SourceMailbox/"
        }
        $sourceLocation = if ($SourceArchive) { "online archive" } else { "primary mailbox" }
        Log "Using source mailbox: $SourceMailbox ($sourceLocation)"
    }
    
    # Process each folder specified in $Folders parameter
    foreach ($folderName in $Folders)
    {
        ProcessFolderAndSubfolders $folderName
    }
}

# Log final statistics
Log ""
Log "========================================" Cyan
Log "         OPERATION SUMMARY" Cyan
Log "========================================" Cyan
Log "Folders processed: $($script:statistics.FoldersProcessed)"
Log ""
Log "Export Operations:"
Log "  Successful: $($script:statistics.ExportSuccess)" $(if ($script:statistics.ExportSuccess -gt 0) { "Green" } else { "Gray" })
Log "  Failed:     $($script:statistics.ExportFailed)" $(if ($script:statistics.ExportFailed -gt 0) { "Red" } else { "Gray" })

if (![String]::IsNullOrEmpty($ExportPath))
{
    Log ""
    Log "File System Save Operations:"
    Log "  Successful: $($script:statistics.SaveSuccess)" $(if ($script:statistics.SaveSuccess -gt 0) { "Green" } else { "Gray" })
    Log "  Failed:     $($script:statistics.SaveFailed)" $(if ($script:statistics.SaveFailed -gt 0) { "Red" } else { "Gray" })
}

if (![String]::IsNullOrEmpty($TargetMailbox))
{
    Log ""
    Log "Import Operations:"
    Log "  Successful: $($script:statistics.ImportSuccess)" $(if ($script:statistics.ImportSuccess -gt 0) { "Green" } else { "Gray" })
    Log "  Failed:     $($script:statistics.ImportFailed)" $(if ($script:statistics.ImportFailed -gt 0) { "Red" } else { "Gray" })
}

Log "========================================" Cyan

# Determine overall status
$totalFailures = $script:statistics.ExportFailed + $script:statistics.SaveFailed + $script:statistics.ImportFailed
if ($totalFailures -eq 0)
{
    Log "Completed successfully - no failures" Green
}
else
{
    Log "Completed with $totalFailures total failure(s)" Yellow
}

Log "Script finished in $([DateTime]::Now.Subtract($scriptStartTime).ToString())" Green