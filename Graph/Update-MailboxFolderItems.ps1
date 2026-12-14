#
# Update-MailboxFolderItems.ps1
#
# By David Barrett, Microsoft Ltd. Use at your own risk. No warranties are given.
#
# THIS CODE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
# IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
# FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
# AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
# LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
# OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN
# THE SOFTWARE.

<#
.SYNOPSIS
Finds and updates mailbox items using Microsoft Graph.

.DESCRIPTION
Graph equivalent of the EWS Update-FolderItems.ps1 script. Processes messages
(including meeting requests), contacts, or calendar events in an Exchange Online
primary mailbox, or messages in its online archive. All candidates are read before any changes, so deletion and
draft creation do not change pagination or introduce new candidates during a run.
All filters are combined with AND. Within each address/domain list, any match
qualifies. Recipient filters inspect To and, unless excluded, CC (never BCC).
Negative recipient criteria require at least one recipient outside the supplied
lists. Sender filters use sender, falling back to from. *.example.com matches
both example.com and its subdomains. Subject matching ignores case and accents.

FolderPath accepts one or more backslash-separated display-name paths, relative to msgfolderroot
for Message or the default Contacts folder for Contact. A leading root display
name is not required. Well-known mail folder names (e.g. inbox, deleteditems)
are accepted as the first component, with or without the legacy
WellKnownFolderName. prefix. Omit FolderPath to select msgfolderroot,
the default Contacts folder, or the default calendar. FolderId selects a Graph
mail folder, contact folder, or calendar by ID instead. For Event, FolderPath
selects a calendar by name; ProcessSubfolders processes all calendars when no
folder is specified (calendars do not expose an EWS-style folder hierarchy).
Message mode does not enumerate contacts or calendar events in mail folders;
run separately with the appropriate ItemType. Hidden mail folders are included
in recursion, but hidden/associated items are not.

Archive requires an explicit Mailbox (or User). It discovers inPlaceArchiveMailboxId
through /beta/users/{Mailbox}/settings/exchange and uses the returned MBX identity
with v1.0 mailFolders. Autoexpanded archives use the build library's HTTP 308 and
ErrorArchiveFolderMovedPermanently handling. Routed folder/message URLs are
retained for subsequent reads and writes, including relative pagination links.
FolderPath selects archive display-name paths; FolderId selects an archive folder
ID. Archive does not support well-known folder aliases, including the legacy
WellKnownFolderName. prefix. With no folder selection, all top-level archive
folders are processed; ProcessSubfolders additionally descends into their children.
The primary mailbox's folder named "archive" is not the online archive.

AddItemProperties sets legacy extended properties, not arbitrary Graph fields.
Property keys accept Graph IDs (e.g. "String 0x007D",
"String {00020329-0000-0000-C000-000000000046} Name Example"), 8-digit MAPI
tags (e.g. 0x007D001F), or {GUID}/name/hexType and {GUID}/0xID/hexType.
Common, Address, Appointment, Task, Meeting, PublicStrings and InternetHeaders
may replace the GUID in slash syntax. Numeric named IDs require the 0x prefix.
Use named property IDs rather than mailbox-specific proptags above 0x7FFF.
Binary values accept byte[] or base64; array properties accept arrays. Graph
does not expose every MAPI property, and properties exposed as native Graph
fields should not be accessed through the legacy extended-property API.
PropertiesMustExist and PropertiesMustMatch use the same property-key syntax.

MaximumNumberOfItemsToProcess is a global matched-item limit, not a per-folder
limit. After that many matches, remaining matches are previewed without writes,
or processing stops with StopAfterMaximumNumberOfItemsProcessed. Failed writes
terminate the script; the original message is never deleted after a failed
resend. There are no automatic mutation retries, since a timed-out send might
already have succeeded. Check drafts/sent items before rerunning a failed resend.

.NOTES
PREREQUISITES
Register and consent an Entra application. AppId is required. AppSecretKey
selects application authentication and requires an explicit mailbox and tenant.
Without a secret the shared build system uses interactive delegated OAuth.
Read-only use: Mail.Read, Contacts.Read, or Calendars.Read as applicable.
Updates/deletes: Mail.ReadWrite, Contacts.ReadWrite, or Calendars.ReadWrite.
Meeting responses additionally require Calendars.ReadWrite; conflict checks
require calendar read access. Resend requires Mail.ReadWrite and Mail.Send
(Mail.Send is unnecessary for ResendCreateDraftOnly). Delegated access to other
mailboxes also needs the applicable .Shared permissions and Exchange sharing
rights. ResendFrom needs authorized Send As/Send on Behalf rights and, for
delegated sending as another mailbox, Mail.Send.Shared.
Archive discovery additionally requires User.Read.All, as in Test-ArchiveMailbox.ps1.

Limitations and intentional differences from EWS:
* This script uses standard Graph v1.0 mailFolders/contacts/calendars endpoints.
  Archive discovery uses beta. Public folders, associated items, on-premises Exchange and
  arbitrary EWS item classes (tasks, notes, etc.) are not supported here.
  Archive mode supports Message only; resend and calendar responses must be run
  against a primary-mailbox copy in this script.
* Graph has no documented legacy extended-property deletion operation or
  Outlook contact-photo deletion operation. DeleteItemProperties and
  DeleteContactPhoto are rejected, not replaced with empty property values.
* Default message Delete moves to Deleted Items, unlike EWS SoftDelete, which
  bypasses Deleted Items. HardDelete uses permanentDelete (Recoverable Items /
  Purges; retention/holds still apply) and is supported only for Message here.
  Contact/Event use normal Graph DELETE. Deleting organizer events may send
  cancellations; Graph has no EWS SendCancellationsMode.SendToNone equivalent.
  Archive uses message DELETE rather than a move to a well-known destination.
* SearchFilter is Graph message $search syntax, NOT general EWS AQS. It is
  message-only and Graph limits search results to 1,000. Use Filter (OData)
  or client-side criteria for uncapped enumeration. Filter and SearchFilter
  cannot be combined. LoadAllItemProperties means default Graph properties,
  not EWS FirstClassProperties, attachments, MIME or all extended properties.
* Resend creates a forward draft (retaining Graph-forwardable attachments),
  restores the original subject/body, replaces recipients, clears CC/BCC and
  optionally sends it. This is not byte-for-byte MIME replay: transport headers,
  original sender identity, S/MIME signatures and protected content cannot be
  guaranteed. ResendTo or ResendToForInReceivedHeader is required. Received
  headers are untrusted; inspect targets with WhatIf before sending.
  Header selection uses the oldest Received header containing a "for" address.
  Failed draft edits/sends leave the draft for inspection and report its ID.
* Meeting requests must have an associated calendar event. Conflict checking
  checks the default calendar, excludes the invitation itself, cancelled and
  free events, and expands recurrence in the requested interval. Recurring
  invitations cannot be conflict-checked here (one interval is insufficient).
  Event deletion and meeting responses must be run separately because a decline
  can itself delete the event. Subject edits apply only after acceptance, to the attendee's event; Graph
  does not offer EWS's general silent calendar-update controls.
* GetItemBatchSize controls Graph page size (1-1000), not EWS GetItem batching.
  LoadItemsIndividually re-fetches candidates separately before processing.
  Authentication, tracing and logging use the repository's Graph build modules,
  not the EWS authentication/logging parameters.

API references:
https://learn.microsoft.com/graph/api/resources/extended-properties-overview
https://learn.microsoft.com/graph/api/profilephoto-delete
https://learn.microsoft.com/graph/api/message-permanentdelete
https://learn.microsoft.com/graph/api/message-createforward
https://learn.microsoft.com/graph/api/eventmessage-get
https://learn.microsoft.com/graph/handle-archive-mailbox-redirects

.EXAMPLE
.\Update-MailboxFolderItems.ps1 -AppId $clientId -FolderPath inbox -ProcessSubfolders -SubjectContains "test" -MarkAsRead -WhatIf

.EXAMPLE
.\Update-MailboxFolderItems.ps1 -AppId $clientId -TenantId $tenantId -AppSecretKey $secretKey -Mailbox $Mailbox -FolderPath inbox -Delete -MaximumNumberOfItemsToProcess 10 -StopAfterMaximumNumberOfItemsProcessed

.EXAMPLE
.\Update-MailboxFolderItems.ps1 -AppId $clientId -ItemType Contact -MatchContactAddresses user@contoso.com -ListMatches

.EXAMPLE
.\Update-MailboxFolderItems.ps1 -AppId $clientId -FolderPath inbox -PropertiesMustExist "String 0x007D" -AddItemProperties @{"String {00020329-0000-0000-C000-000000000046} Name Reviewed"="Yes"} -WhatIf

.EXAMPLE
.\Update-MailboxFolderItems.ps1 -AppId $clientId -FolderPath inbox -Resend -ResendTo recovery@contoso.com -ResendCreateDraftOnly -WhatIf

.EXAMPLE
.\Update-MailboxFolderItems.ps1 -AppId $clientId -Mailbox $Mailbox -Archive -ProcessSubfolders -MarkAsRead -WhatIf
#>

[CmdletBinding(SupportsShouldProcess=$True,ConfirmImpact="High")]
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
<# Mailbox.ps1 %PARAMS_START% #>
    [Parameter(Mandatory=$False,HelpMessage="Mailbox (me to access own mailbox when using delegate permissions).")]
    [ValidateNotNullOrEmpty()]
    [string]$Mailbox = "me",
<# Mailbox.ps1 %PARAMS_END% #>

    [Parameter(Mandatory=$False,HelpMessage="Graph resource type to process; run separately for each type.")]
    [ValidateSet("Message","Contact","Event")]
    [string]$ItemType = "Message",

    [Parameter(Mandatory=$False,HelpMessage="Folder display-name path, well-known mail folder name, or calendar name.")]
    [ValidateNotNullOrEmpty()]
    [string[]]$FolderPath,

    [Parameter(Mandatory=$False,HelpMessage="Graph mail folder, contact folder, or calendar ID; alternative to FolderPath.")]
    [ValidateNotNullOrEmpty()]
    [string]$FolderId,

    [Parameter(Mandatory=$False,HelpMessage="Process child folders, or all calendars when no calendar is selected.")]
    [switch]$ProcessSubfolders,

    [Parameter(Mandatory=$False,HelpMessage="Delete matching items using normal Graph deletion.")]
    [switch]$Delete,

    [Parameter(Mandatory=$False,HelpMessage="Use permanentDelete for messages; requires Delete.")]
    [switch]$HardDelete,

    [Parameter(Mandatory=$False,HelpMessage="Legacy extended property IDs and values to add or replace.")]
    [ValidateNotNullOrEmpty()]
    [hashtable]$AddItemProperties,

    [Parameter(Mandatory=$False,HelpMessage="Return matching Graph objects on the success pipeline.")]
    [switch]$ListMatches,

    [Parameter(Mandatory=$False,HelpMessage="Retrieve default Graph properties instead of selecting the necessary fields.")]
    [switch]$LoadAllItemProperties,

    [Parameter(Mandatory=$False,HelpMessage="Re-fetch each candidate separately before evaluating client-side filters.")]
    [switch]$LoadItemsIndividually,

    [Parameter(Mandatory=$False,HelpMessage="Maximum matched items to act on before previewing the remainder; 0 means unlimited.")]
    [ValidateRange(0,2147483647)]
    [int]$MaximumNumberOfItemsToProcess = 0,

    [Parameter(Mandatory=$False,HelpMessage="Stop rather than preview after reaching the maximum matched-item limit.")]
    [switch]$StopAfterMaximumNumberOfItemsProcessed,

    [Parameter(Mandatory=$False,HelpMessage="Accept matching meeting request messages or attendee events.")]
    [switch]$AcceptCalendarInvite,

    [Parameter(Mandatory=$False,HelpMessage="Decline instead of accepting when a busy event overlaps in the default calendar.")]
    [switch]$DeclineCalendarInviteIfConflict,

    [Parameter(Mandatory=$False,HelpMessage="Clear the accepted attendee event subject.")]
    [switch]$DeleteSubject,

    [Parameter(Mandatory=$False,HelpMessage="Append the organizer name to the accepted attendee event subject.")]
    [switch]$AddOrganizerToSubject,

    [Parameter(Mandatory=$False,HelpMessage="Decline matching meeting request messages or attendee events.")]
    [switch]$DeclineCalendarInvite,

    [Parameter(Mandatory=$False,HelpMessage="Match contacts with any of these email addresses; requires ItemType Contact.")]
    [ValidateNotNullOrEmpty()]
    [string[]]$MatchContactAddresses,

    [Parameter(Mandatory=$False,HelpMessage="Mark matching messages read.")]
    [switch]$MarkAsRead,

    [Parameter(Mandatory=$False,HelpMessage="Mark matching messages unread.")]
    [switch]$MarkAsUnread,

    [Parameter(Mandatory=$False,HelpMessage="Create and optionally send a forward-based copy of each matching message.")]
    [switch]$Resend,

    [Parameter(Mandatory=$False,HelpMessage="Keep resend copies in Drafts without sending.")]
    [switch]$ResendCreateDraftOnly,

    [Parameter(Mandatory=$False,HelpMessage="Authorized From address for resend copies.")]
    [ValidateNotNullOrEmpty()]
    [string]$ResendFrom,

    [Parameter(Mandatory=$False,HelpMessage="Replacement recipients for resend copies.")]
    [ValidateNotNullOrEmpty()]
    [string[]]$ResendTo,

    [Parameter(Mandatory=$False,HelpMessage="Text or HTML to prepend to resend copies, matching the original body type.")]
    [string]$ResendPrependText = "",

    [Parameter(Mandatory=$False,HelpMessage="Replace ORIGINALSENDER, ORIGINALRECIPIENTS and ORIGINALSENTTIME comment tokens.")]
    [switch]$ResendUpdatePrependTextFields,

    [Parameter(Mandatory=$False,HelpMessage="Use the oldest Received header containing a for address as the resend target.")]
    [switch]$ResendToForInReceivedHeader,

    [Parameter(Mandatory=$False,HelpMessage="Graph message search syntax; capped by Graph at 1000 results, not EWS AQS.")]
    [ValidateNotNullOrEmpty()]
    [string]$SearchFilter,

    [Parameter(Mandatory=$False,HelpMessage="Server-side Graph OData filter, in addition to client-side criteria.")]
    [ValidateNotNullOrEmpty()]
    [string]$Filter,

    [Parameter(Mandatory=$False,HelpMessage="Case- and accent-insensitive subject substring (displayName for contacts).")]
    [ValidateNotNullOrEmpty()]
    [string]$SubjectContains,

    [Parameter(Mandatory=$False,HelpMessage="Match a recipient outside these domains; supports *.domain.com.")]
    [ValidateNotNullOrEmpty()]
    [string[]]$RecipientsNotFromDomains,

    [Parameter(Mandatory=$False,HelpMessage="Match a recipient outside these email addresses.")]
    [ValidateNotNullOrEmpty()]
    [string[]]$RecipientsNotFromAddresses,

    [Parameter(Mandatory=$False,HelpMessage="Match a recipient in these domains; supports *.domain.com.")]
    [ValidateNotNullOrEmpty()]
    [string[]]$RecipientsFromDomains,

    [Parameter(Mandatory=$False,HelpMessage="Ignore CC when evaluating recipient criteria.")]
    [switch]$ExcludeCCRecipients,

    [Parameter(Mandatory=$False,HelpMessage="Exclude senders in these domains; supports *.domain.com.")]
    [ValidateNotNullOrEmpty()]
    [string[]]$SenderNotFromDomains,

    [Parameter(Mandatory=$False,HelpMessage="Exclude these sender email addresses.")]
    [ValidateNotNullOrEmpty()]
    [string[]]$SenderNotFromAddresses,

    [Parameter(Mandatory=$False,HelpMessage="Require a sender in these domains; supports *.domain.com.")]
    [ValidateNotNullOrEmpty()]
    [string[]]$SenderFromDomains,

    [Parameter(Mandatory=$False,HelpMessage="Require one of these sender email addresses.")]
    [ValidateNotNullOrEmpty()]
    [string[]]$SenderFromAddresses,

    [Parameter(Mandatory=$False,HelpMessage="Match items created strictly after this time.")]
    [datetime]$CreatedAfter,

    [Parameter(Mandatory=$False,HelpMessage="Match items created strictly before this time.")]
    [datetime]$CreatedBefore,

    [Parameter(Mandatory=$False,HelpMessage="Legacy extended property IDs which must all exist.")]
    [ValidateNotNullOrEmpty()]
    [string[]]$PropertiesMustExist,

    [Parameter(Mandatory=$False,HelpMessage="Legacy extended property IDs and values which must all match.")]
    [ValidateNotNullOrEmpty()]
    [hashtable]$PropertiesMustMatch,

    [Parameter(Mandatory=$False,HelpMessage="Number of items requested per Graph page.")]
    [ValidateRange(1,1000)]
    [int]$GetItemBatchSize = 100,

    [Parameter(Mandatory=$False,HelpMessage="Discover and process the online archive, including autoexpanded archive redirects; requires an explicit mailbox.")]
    [switch]$Archive,

    [Parameter(Mandatory=$False,HelpMessage="Unsupported by these Graph endpoints.")]
    [switch]$PublicFolders,

    [Parameter(Mandatory=$False,HelpMessage="Associated items cannot be enumerated through these Graph endpoints.")]
    [switch]$AssociatedItems,

    [Parameter(Mandatory=$False,HelpMessage="Graph has no documented operation to delete legacy extended properties.")]
    [ValidateNotNullOrEmpty()]
    [string[]]$DeleteItemProperties,

    [Parameter(Mandatory=$False,HelpMessage="Graph does not support deleting Outlook contact photos.")]
    [switch]$DeleteContactPhoto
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
<# Mailbox.ps1 %FUNCTIONS_START% #>
# RequestOptions returns routed response metadata; omitting it retains parsed JSON results.
function GetMailboxFolder($queryString, [string]$BaseUrl = $script:graphBaseUrl, [hashtable]$RequestOptions,
    [string]$FolderId, [switch]$ChildFolders)
{
    $url = $BaseUrl.TrimEnd('/') + "/mailFolders"
    if (![string]::IsNullOrEmpty($FolderId)) { $url += "/" + [Uri]::EscapeDataString($FolderId) }
    if ($ChildFolders)
    {
        if ([string]::IsNullOrEmpty($FolderId)) { throw "FolderId is required when listing child folders." }
        $url += "/childFolders"
    }
    $url += $queryString
    if ($null -ne $RequestOptions) { return GET $url -RequestOptions $RequestOptions }
    $response = GET $url
    if ($null -eq $response)
    {
        return $null
    }
    return ConvertFrom-Json ($response)
}

function GetFolderMessages($folderId, $queryString, [string]$BaseUrl = $script:graphBaseUrl, [hashtable]$RequestOptions)
{
    if ($null -ne $RequestOptions) { $folderId = [Uri]::EscapeDataString($folderId) }
    $url = $BaseUrl.TrimEnd('/') + "/mailFolders/$folderId/messages$queryString"
    if ($null -ne $RequestOptions) { return GET $url -RequestOptions $RequestOptions }
    $response = GET $url
    if ($null -eq $response)
    {
        return $null
    }
    return ConvertFrom-Json ($response)
}

function GetMessages($queryString)
{
    $url = $script:graphBaseUrl + "messages$queryString"
    $response = GET $url
    if ($null -eq $response)
    {
        return $null
    }
    return ConvertFrom-Json ($response)
}

function GetFolderMessageById($folderId, $messageId, $queryString, [string]$BaseUrl = $script:graphBaseUrl, [hashtable]$RequestOptions)
{
    if ($null -ne $RequestOptions)
    {
        $folderId = [Uri]::EscapeDataString($folderId)
        $messageId = [Uri]::EscapeDataString($messageId)
    }
    $url = $BaseUrl.TrimEnd('/') + "/mailFolders/$folderId/messages/$messageId$queryString"
    if ($null -ne $RequestOptions) { return GET $url -RequestOptions $RequestOptions }
    $response = GET $url
    if ($null -eq $response)
    {
        return $null
    }
    return ConvertFrom-Json ($response)
}

function GetFolderMessageByIdAttachments($folderId, $messageId)
{
    $url = $script:graphBaseUrl + "mailFolders/$folderId/messages/$messageId/attachments"
    $response = GET $url
    if ($null -eq $response)
    {
        return $null
    }
    return ConvertFrom-Json ($response)
}

function DeleteFolderMessageById($folderId, $messageId)
{
    $url = $script:graphBaseUrl + "mailFolders/$folderId/messages/$messageId"
    $response = DELETE $url
    if ($null -eq $response)
    {
        return $null
    }
    return $response
}

function CreateMailboxFolder($parentFolderId, $folderName)
{
    $url = $script:graphBaseUrl + "mailFolders/$parentFolderId/childFolders"
    $body = @{
        displayName = $folderName
    } | ConvertTo-Json
    $response = POST $url $body
    if ($null -eq $response)
    {
        return $null
    }
    return ConvertFrom-Json ($response)
}

function CopyMessageToFolder($messageId, $destinationFolderId)
{
    $url = $script:graphBaseUrl + "messages/$messageId/copy"
    $body = @{
        destinationId = $destinationFolderId
    } | ConvertTo-Json
    $response = POST $url $body
    if ($null -eq $response)
    {
        return $null
    }
    return ConvertFrom-Json ($response)
}

<# Mailbox.ps1 %FUNCTIONS_END% #>

function ConvertTo-ItemPropertyId([string]$Definition)
{
    $types = @{
        "0002"="Short"; "0003"="Integer"; "0004"="Float"; "0005"="Double"
        "0006"="Currency"; "0007"="ApplicationTime"; "000B"="Boolean"
        "0014"="Long"; "001E"="String"; "001F"="String"; "0040"="SystemTime"
        "0048"="CLSID"; "0102"="Binary"; "1002"="ShortArray"; "1003"="IntegerArray"
        "1004"="FloatArray"; "1005"="DoubleArray"; "1006"="CurrencyArray"
        "1007"="ApplicationTimeArray"; "1014"="LongArray"; "101E"="StringArray"
        "101F"="StringArray"; "1040"="SystemTimeArray"; "1048"="CLSIDArray"
        "1102"="BinaryArray"
    }
    if ($Definition -match '^(?:0x)?([0-9a-f]{4})([0-9a-f]{4})$')
    {
        $id = $Matches[1]
        $type = $types[$Matches[2]]
        if (!$type) { throw "Unsupported MAPI property type in '$Definition'." }
        $Definition = "$type 0x$id"
    }
    elseif ($Definition.Contains("/"))
    {
        $parts = $Definition -split "/",3
        $sets = @{
            Common="00062008"; Address="00062004"; Appointment="00062002"
            Task="00062003"; PublicStrings="00020329"; InternetHeaders="00020386"
        }
        if ($parts.Count -ne 3) { throw "Expected propertySet/name/hexType: '$Definition'." }
        $guidText = $parts[0]
        if ($sets.ContainsKey($guidText)) { $guidText = "$($sets[$guidText])-0000-0000-C000-000000000046" }
        if ($guidText -eq "Meeting") { $guidText = "6ED8DA90-450B-101B-98DA-00AA003F1305" }
        $guid = [guid]::Parse($guidText)
        $type = $types[($parts[2] -replace '^0x','').PadLeft(4,'0')]
        if (!$type) { throw "Unsupported MAPI property type in '$Definition'." }
        $kind = "Name"
        if ($parts[1] -match '^0x[0-9a-f]+$') { $kind = "Id" }
        $Definition = "$type {$guid} $kind $($parts[1])"
    }
    if ($Definition -notmatch '^(\w+) (0x[0-9a-f]{1,4}|\{[0-9a-f-]{36}\} (Name .+|Id 0x[0-9a-f]{1,4}))$' -or
        $types.Values -notcontains ($Definition -split ' ',2)[0])
    {
        throw "Invalid Graph extended property ID '$Definition'."
    }
    if ($Definition -match '^\w+ 0x([0-9a-f]+)$' -and [Convert]::ToInt32($Matches[1],16) -ge 0x8000)
    {
        throw "Use a named property GUID and name/ID instead of mailbox-specific proptag '$Definition'."
    }
    return $Definition
}

function ConvertTo-ItemPropertyValue([string]$Id, [object]$Value)
{
    if ($null -eq $Value) { throw "Null is not a valid extended property value for '$Id'." }
    $type = ($Id -split ' ',2)[0]
    if ($type.EndsWith("Array",[StringComparison]::OrdinalIgnoreCase))
    {
        $elementType = $type.Substring(0,$type.Length-5)
        $values = @($Value | ForEach-Object { ConvertTo-ItemPropertyValue "$elementType 0x0001" $_ })
        return ,([string[]]$values)
    }
    if ($type -eq "Binary" -and $Value -is [byte[]]) { return [Convert]::ToBase64String($Value) }
    if ($Value -is [bool]) { return $Value.ToString().ToLowerInvariant() }
    if ($Value -is [datetime]) { return $Value.ToUniversalTime().ToString("o") }
    if ($Value -is [System.IFormattable]) { return $Value.ToString($null,[Globalization.CultureInfo]::InvariantCulture) }
    return [string]$Value
}

function Initialize-ItemUpdate
{
    if ($PublicFolders -or $AssociatedItems -or $DeleteItemProperties -or $DeleteContactPhoto)
    {
        throw "PublicFolders, AssociatedItems, DeleteItemProperties and DeleteContactPhoto are unsupported. See Get-Help .\Update-MailboxFolderItems.ps1 -Full for limitations."
    }
    if ($Archive -and $Mailbox -eq "me") { throw "Archive requires an explicit Mailbox (or User) for discovery." }
    if ($Archive -and ($ItemType -ne "Message" -or $Resend -or $AcceptCalendarInvite -or $DeclineCalendarInvite))
    {
        throw "Archive supports Message folder operations here; resend and calendar responses require a primary-mailbox run."
    }
    if ($Archive -and @($FolderPath | Where-Object { $_ -match '^\\?WellKnownFolderName\.' }).Count)
    {
        throw "Archive folders require display-name paths or FolderId, not well-known folder aliases."
    }
    if (!$AppId) { throw "AppId is required." }
    if ($FolderPath -and $FolderId) { throw "Specify FolderPath or FolderId, not both." }
    if ($MarkAsRead -and $MarkAsUnread) { throw "MarkAsRead and MarkAsUnread are mutually exclusive." }
    if ($AcceptCalendarInvite -and $DeclineCalendarInvite) { throw "AcceptCalendarInvite and DeclineCalendarInvite are mutually exclusive." }
    if (($DeclineCalendarInviteIfConflict -or $DeleteSubject -or $AddOrganizerToSubject) -and !$AcceptCalendarInvite)
    {
        throw "Conflict checking and accepted subject changes require AcceptCalendarInvite."
    }
    if ($HardDelete -and (!$Delete -or $ItemType -ne "Message")) { throw "HardDelete requires Delete and ItemType Message." }
    if ($StopAfterMaximumNumberOfItemsProcessed -and $MaximumNumberOfItemsToProcess -eq 0)
    {
        throw "StopAfterMaximumNumberOfItemsProcessed requires a positive MaximumNumberOfItemsToProcess."
    }
    if ($CreatedAfter -and $CreatedBefore -and $CreatedAfter -ge $CreatedBefore) { throw "CreatedAfter must precede CreatedBefore." }
    if ($SearchFilter -and ($Filter -or $ItemType -ne "Message")) { throw "SearchFilter is message-only and cannot be combined with Filter." }
    if ($MatchContactAddresses -and $ItemType -ne "Contact") { throw "MatchContactAddresses requires ItemType Contact." }
    if ($ItemType -eq "Contact" -and ($AcceptCalendarInvite -or $DeclineCalendarInvite))
    {
        throw "Contacts cannot respond to meeting invitations."
    }
    if ($ItemType -eq "Event" -and $Delete -and ($AcceptCalendarInvite -or $DeclineCalendarInvite))
    {
        throw "Run event deletion and meeting responses separately; declining an event can itself delete it."
    }
    if ($ItemType -ne "Message" -and ($MarkAsRead -or $MarkAsUnread -or $Resend -or $RecipientsFromDomains -or
        $RecipientsNotFromDomains -or $RecipientsNotFromAddresses -or $SenderFromDomains -or $SenderFromAddresses -or
        $SenderNotFromDomains -or $SenderNotFromAddresses -or $ExcludeCCRecipients))
    {
        throw "Read state, resend and sender/recipient filters require ItemType Message."
    }
    if (!$Resend -and ($ResendCreateDraftOnly -or $ResendFrom -or $ResendTo -or $ResendPrependText -or
        $ResendUpdatePrependTextFields -or $ResendToForInReceivedHeader))
    {
        throw "Resend options require Resend."
    }
    if ($Resend -and (!$ResendTo -and !$ResendToForInReceivedHeader)) { throw "Resend requires an explicit recipient or Received-header selection." }
    if ($ResendTo -and $ResendToForInReceivedHeader) { throw "Choose ResendTo or ResendToForInReceivedHeader, not both." }
    if ($Resend -and ($AcceptCalendarInvite -or $DeclineCalendarInvite)) { throw "Run resend and meeting response actions separately." }
    foreach ($address in @($ResendTo) + @($ResendFrom))
    {
        if ($address -and ([System.Net.Mail.MailAddress]::new($address)).Address -ne $address)
        {
            throw "Supply a plain SMTP address: '$address'."
        }
    }
    $script:propertiesToAdd = @{}
    $script:propertiesToMatch = @{}
    $script:propertiesToRequire = @(foreach ($property in $PropertiesMustExist) { ConvertTo-ItemPropertyId $property })
    foreach ($key in $AddItemProperties.Keys)
    {
        $id = ConvertTo-ItemPropertyId $key
        $script:propertiesToAdd[$id] = ConvertTo-ItemPropertyValue $id $AddItemProperties[$key]
    }
    foreach ($key in $PropertiesMustMatch.Keys)
    {
        $id = ConvertTo-ItemPropertyId $key
        $script:propertiesToMatch[$id] = ConvertTo-ItemPropertyValue $id $PropertiesMustMatch[$key]
    }
    $script:propertyIds = @(@($script:propertiesToRequire) + @($script:propertiesToMatch.Keys) | Select-Object -Unique)
    $script:itemsMatched = 0
    $script:itemsProcessed = 0
    $script:archiveTenant = $null
    if ($SearchFilter) { Log "SearchFilter uses Graph search syntax and may return at most 1,000 results per folder." Yellow }
}

function Initialize-ItemArchive
{
    $discoveryUrl = "https://graph.microsoft.com/beta/users/$([Uri]::EscapeDataString($Mailbox))/settings/exchange"
    $settings = (InvokeGraphRequest "GET" $discoveryUrl $null @{MaxRedirects=0}).Data
    $id = [string]$settings.inPlaceArchiveMailboxId
    if ($id -notmatch '^MBX:(?<archive>[0-9a-f-]{36})@(?<tenant>[0-9a-f-]{36})$')
    {
        throw "Exchange settings returned no valid inPlaceArchiveMailboxId for '$Mailbox'."
    }
    $archiveGuid = [guid]::Parse($Matches.archive)
    $tenantGuid = [guid]::Parse($Matches.tenant)
    if ($archiveGuid -eq [guid]::Empty -or $tenantGuid -eq [guid]::Empty -or $id -eq $settings.primaryMailboxId)
    {
        throw "Exchange settings returned an invalid archive mailbox identity."
    }
    $configuredTenant = [guid]::Empty
    if ([guid]::TryParse($TenantId,[ref]$configuredTenant) -and $configuredTenant -ne $tenantGuid)
    {
        throw "Discovered archive tenant does not match TenantId."
    }
    $script:archiveTenant = $tenantGuid.ToString()
    $script:graphBaseUrl = "https://graph.microsoft.com/v1.0/users/$id/"
    Log "Processing online archive $id"
}

function Assert-ItemArchiveUrl([string]$Url)
{
    $path = [Uri]::UnescapeDataString(([Uri]$Url).AbsolutePath)
    $tenant = [regex]::Escape($script:archiveTenant)
    if (!$script:archiveTenant -or $path -notmatch "^/(v1\.0|beta)/users/MBX:[0-9a-f-]{36}@$tenant/mailFolders(?:/|\('(?:[^']|'')+'\)(?:/|$)|$)")
    {
        throw "Archive URL must remain on an MBX mailFolders route in the discovered archive tenant."
    }
}

function Invoke-ItemRequest([string]$Method, [string]$Url, [object]$Body, [switch]$ReturnResponse)
{
    $json = $null
    if ($null -ne $Body) { $json = ConvertTo-Json -InputObject $Body -Depth 30 -Compress }
    $options = @{ MaxRedirects = 0 }
    if ($Archive)
    {
        $options = @{
            MaxRedirects = 10
            ValidateUrl = { param($target) Assert-ItemArchiveUrl $target }
            OnRedirect = { param($from,$to) LogVerbose "Archive redirect: $from -> $to" }
        }
    }
    $response = InvokeGraphRequest $Method $Url $json $options
    if ($ReturnResponse) { return $response }
    return $response.Data
}

function Get-ItemCollection([string]$Url, [switch]$IncludeRoute)
{
    $visited = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    while ($Url)
    {
        if (!$visited.Add($Url)) { throw "Pagination loop at '$Url'." }
        $response = Invoke-ItemRequest "GET" $Url -ReturnResponse
        if ($response.Url -cne $Url -and !$visited.Add($response.Url)) { throw "Pagination loop at '$($response.Url)'." }
        $page = $response.Data
        if ($null -eq $page -or $null -eq $page.PSObject.Properties["value"]) { throw "Expected a Graph collection at '$Url'." }
        foreach ($entry in $page.value)
        {
            if ($IncludeRoute)
            {
                if (!$entry.id) { throw "Graph collection entry has no ID at '$($response.Url)'." }
                $resourceUrl = ([Uri]$response.Url).GetLeftPart([UriPartial]::Path).TrimEnd("/") + "/" + [Uri]::EscapeDataString($entry.id)
                [PSCustomObject]@{Data=$entry;Url=$resourceUrl}
            }
            else { $entry }
        }
        $Url = $null
        if ($page.'@odata.nextLink') { $Url = ResolveGraphRequestUrl $page.'@odata.nextLink' $response.Url }
    }
}

function Get-ItemArchiveFolder([string]$Url)
{
    $response = Invoke-ItemRequest "GET" $Url -ReturnResponse
    if (!$response.Data.id) { throw "Archive folder GET returned no ID at '$($response.Url)'." }
    return [PSCustomObject]@{Data=$response.Data;Url=([Uri]$response.Url).GetLeftPart([UriPartial]::Path)}
}

function Get-ItemArchiveFolders([string]$Path)
{
    if ($FolderId)
    {
        $roots = @(Get-ItemArchiveFolder "$($script:graphBaseUrl)mailFolders/$([Uri]::EscapeDataString($FolderId))")
    }
    else
    {
        $roots = @(Get-ItemCollection "$($script:graphBaseUrl)mailFolders?includeHiddenFolders=true&`$top=100" -IncludeRoute)
    }
    if ($Path)
    {
        $parts = @($Path.Trim('\') -split '\\')
        for ($i=0; $i -lt $parts.Count; $i++)
        {
            $part = $parts[$i]
            $matchesByName = @($roots | Where-Object { $_.Data.displayName -eq $part })
            if ($matchesByName.Count -ne 1) { throw "Archive folder component '$part' resolved to $($matchesByName.Count) folders; use FolderId to disambiguate." }
            $selected = Get-ItemArchiveFolder $matchesByName[0].Url
            $roots = @($selected)
            if ($i -lt $parts.Count-1)
            {
                $roots = @(Get-ItemCollection "$($selected.Url)/childFolders?includeHiddenFolders=true&`$top=100" -IncludeRoute)
            }
        }
    }
    $queue = [System.Collections.Generic.Queue[object]]::new()
    foreach ($root in $roots) { $queue.Enqueue($root) }
    $seen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    while ($queue.Count)
    {
        $folder = Get-ItemArchiveFolder $queue.Dequeue().Url
        if (!$seen.Add($folder.Url)) { continue }
        $folder
        if ($ProcessSubfolders)
        {
            foreach ($child in @(Get-ItemCollection "$($folder.Url)/childFolders?includeHiddenFolders=true&`$top=100" -IncludeRoute))
            {
                $queue.Enqueue($child)
            }
        }
    }
}

function Get-ItemQuery([switch]$Individual)
{
    $query = [System.Collections.Generic.List[string]]::new()
    if (!$Individual) { $query.Add("`$top=$GetItemBatchSize") }
    if (!$LoadAllItemProperties)
    {
        $fields = "id,subject,createdDateTime"
        if ($ItemType -eq "Message")
        {
            $fields += ",isRead,sender,from,toRecipients,ccRecipients"
            if ($Resend) { $fields += ",body,sentDateTime,internetMessageHeaders" }
        }
        elseif ($ItemType -eq "Contact") { $fields = "id,displayName,createdDateTime,emailAddresses" }
        else { $fields += ",start,end,organizer,isOrganizer,isCancelled,type,recurrence,responseStatus" }
        $query.Add("`$select=$fields")
    }
    elseif ($Resend)
    {
        # internetMessageHeaders is opt-in even when default properties are loaded.
        $query.Add("`$select=*,internetMessageHeaders")
    }
    $expansions = @()
    foreach ($collection in @("singleValueExtendedProperties","multiValueExtendedProperties"))
    {
        $ids = @($script:propertyIds | Where-Object { ($_.Split(' ')[0] -like "*Array") -eq ($collection -eq "multiValueExtendedProperties") })
        if ($ids.Count)
        {
            $clauses = @($ids | ForEach-Object { "id eq '$($_.Replace("'","''"))'" })
            $expansions += "$collection(`$filter=$($clauses -join ' or '))"
        }
    }
    if ($expansions.Count) { $query.Add("`$expand=$([Uri]::EscapeDataString(($expansions -join ',')))") }
    if (!$Individual)
    {
        if ($Filter) { $query.Add("`$filter=$([Uri]::EscapeDataString($Filter))") }
        if ($SearchFilter) { $query.Add("`$search=$([Uri]::EscapeDataString((ConvertTo-Json -InputObject $SearchFilter -Compress)))") }
    }
    return "?" + ($query -join "&")
}

function Get-UpdateFolders([string]$Path)
{
    if ($Archive) { Get-ItemArchiveFolders $Path; return }
    $base = $script:graphBaseUrl.TrimEnd("/")
    $Path = $Path -replace '^WellKnownFolderName\.',''
    if ($ItemType -eq "Event")
    {
        if ($FolderId) { return Invoke-ItemRequest "GET" "$base/calendars/$([Uri]::EscapeDataString($FolderId))" }
        if ($Path -eq "calendar") { return Invoke-ItemRequest "GET" "$base/calendar" }
        if ($Path -or $ProcessSubfolders)
        {
            $calendars = @(Get-ItemCollection "$base/calendars?`$top=100")
            if (!$Path) { return $calendars }
            $matchesByName = @($calendars | Where-Object { $_.name -eq $Path })
            if ($matchesByName.Count -ne 1) { throw "Calendar '$Path' resolved to $($matchesByName.Count) calendars; use FolderId to disambiguate." }
            return $matchesByName[0]
        }
        return Invoke-ItemRequest "GET" "$base/calendar"
    }
    $collection = "mailFolders"
    $root = "msgfolderroot"
    if ($ItemType -eq "Contact") { $collection = "contactFolders"; $root = "contacts" }
    if ($FolderId) { $root = $FolderId }
    if ($ItemType -eq "Contact" -and !$FolderId)
    {
        $current = [PSCustomObject]@{ id="contacts"; displayName="Contacts" }
    }
    else { $current = Invoke-ItemRequest "GET" "$base/$collection/$([Uri]::EscapeDataString($root))" }
    if ($Path)
    {
        $parts = @($Path.Trim('\') -split '\\')
        $wellKnown = @("archive","clutter","conflicts","conversationhistory","deleteditems","drafts","inbox",
            "junkemail","localfailures","msgfolderroot","outbox","recoverableitemsdeletions","scheduled",
            "searchfolders","sentitems","serverfailures","syncissues")
        if ($ItemType -eq "Message" -and $wellKnown -contains $parts[0])
        {
            $current = Invoke-ItemRequest "GET" "$base/$collection/$($parts[0])"
            $parts = @($parts | Select-Object -Skip 1)
        }
        elseif ($parts[0] -eq $current.displayName -or ($ItemType -eq "Contact" -and $parts[0] -eq "contacts"))
        {
            $parts = @($parts | Select-Object -Skip 1)
        }
        foreach ($part in $parts)
        {
            $childrenUrl = "$base/$collection/$([Uri]::EscapeDataString($current.id))/childFolders?`$top=100"
            if ($ItemType -eq "Contact" -and $current.id -eq "contacts") { $childrenUrl = "$base/contactFolders?`$top=100" }
            if ($ItemType -eq "Message") { $childrenUrl += "&includeHiddenFolders=true" }
            $found = @(Get-ItemCollection $childrenUrl | Where-Object { $_.displayName -eq $part })
            if ($found.Count -ne 1) { throw "Folder component '$part' resolved to $($found.Count) folders; use FolderId to disambiguate." }
            $current = $found[0]
        }
    }
    if (!$current.id) { throw "Graph did not return a folder ID." }
    $queue = [System.Collections.Generic.Queue[object]]::new()
    $seen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $queue.Enqueue($current)
    while ($queue.Count)
    {
        $folder = $queue.Dequeue()
        if (!$seen.Add($folder.id)) { continue }
        $folder
        if ($ProcessSubfolders)
        {
            $childrenUrl = "$base/$collection/$([Uri]::EscapeDataString($folder.id))/childFolders?`$top=100"
            if ($ItemType -eq "Contact" -and $folder.id -eq "contacts") { $childrenUrl = "$base/contactFolders?`$top=100" }
            if ($ItemType -eq "Message") { $childrenUrl += "&includeHiddenFolders=true" }
            foreach ($child in @(Get-ItemCollection $childrenUrl)) { $queue.Enqueue($child) }
        }
    }
}

function Test-ItemDomain([string]$Address, [string[]]$Domains)
{
    $at = $Address.LastIndexOf("@")
    if ($at -lt 0) { return $false }
    $domain = $Address.Substring($at+1)
    foreach ($candidate in $Domains)
    {
        if ($candidate.StartsWith("*."))
        {
            $suffix = $candidate.Substring(2)
            if ($domain -eq $suffix -or $domain.EndsWith(".$suffix",[StringComparison]::OrdinalIgnoreCase)) { return $true }
        }
        elseif ($domain -eq $candidate) { return $true }
    }
    return $false
}

function Test-UpdateItem($Item)
{
    $subject = $Item.subject
    if ($ItemType -eq "Contact") { $subject = $Item.displayName }
    if ($SubjectContains -and [Globalization.CultureInfo]::InvariantCulture.CompareInfo.IndexOf(
        [string]$subject,$SubjectContains,([Globalization.CompareOptions]::IgnoreCase -bor [Globalization.CompareOptions]::IgnoreNonSpace)) -lt 0)
    {
        return $false
    }
    if ($CreatedAfter -or $CreatedBefore)
    {
        if (!$Item.createdDateTime) { return $false }
        $created = [datetimeoffset]::Parse($Item.createdDateTime,[Globalization.CultureInfo]::InvariantCulture)
        if ($CreatedAfter -and $created -le [datetimeoffset]$CreatedAfter) { return $false }
        if ($CreatedBefore -and $created -ge [datetimeoffset]$CreatedBefore) { return $false }
    }
    if ($MatchContactAddresses -and !@($Item.emailAddresses | Where-Object { $MatchContactAddresses -contains $_.address }).Count) { return $false }
    $sender = $Item.sender.emailAddress.address
    if (!$sender) { $sender = $Item.from.emailAddress.address }
    if ($SenderFromDomains -or $SenderFromAddresses -or $SenderNotFromDomains -or $SenderNotFromAddresses)
    {
        if (!$sender) { return $false }
        if ($SenderFromDomains -and !(Test-ItemDomain $sender $SenderFromDomains)) { return $false }
        if ($SenderFromAddresses -and $SenderFromAddresses -notcontains $sender) { return $false }
        if ($SenderNotFromDomains -and (Test-ItemDomain $sender $SenderNotFromDomains)) { return $false }
        if ($SenderNotFromAddresses -contains $sender) { return $false }
    }
    if ($RecipientsFromDomains -or $RecipientsNotFromDomains -or $RecipientsNotFromAddresses)
    {
        $recipients = @($Item.toRecipients)
        if (!$ExcludeCCRecipients) { $recipients += @($Item.ccRecipients) }
        $eligible = @($recipients | Where-Object {
            $address = $_.emailAddress.address
            $address -and (!$RecipientsNotFromAddresses -or $RecipientsNotFromAddresses -notcontains $address) -and
            (!$RecipientsNotFromDomains -or !(Test-ItemDomain $address $RecipientsNotFromDomains)) -and
            (!$RecipientsFromDomains -or (Test-ItemDomain $address $RecipientsFromDomains))
        })
        if (!$eligible.Count) { return $false }
    }
    $properties = @{}
    foreach ($property in @($Item.singleValueExtendedProperties) + @($Item.multiValueExtendedProperties))
    {
        if ($property.id) { $properties[$property.id] = $property.value }
    }
    foreach ($id in $script:propertiesToRequire) { if (!$properties.ContainsKey($id)) { return $false } }
    foreach ($id in $script:propertiesToMatch.Keys)
    {
        if (!$properties.ContainsKey($id)) { return $false }
        $actual = @($properties[$id])
        $expected = @($script:propertiesToMatch[$id])
        if ($actual.Count -ne $expected.Count) { return $false }
        for ($i=0; $i -lt $actual.Count; $i++) { if ($actual[$i] -cne $expected[$i]) { return $false } }
    }
    return $true
}

function Get-ResendRecipients($Item)
{
    if (!$ResendToForInReceivedHeader) { return ,([string[]]$ResendTo) }
    $received = @($Item.internetMessageHeaders | Where-Object { $_.name -eq "Received" })
    for ($i=$received.Count-1; $i -ge 0; $i--)
    {
        $header = $received[$i].value -replace "\r?\n[ `t]+"," "
        if ($header -match '(?i)\bfor\s+<?([A-Z0-9.!#$%&''*+/=?^_`{|}~-]+@[A-Z0-9.-]+)>?\s*(?:;|$)')
        {
            $address = ([System.Net.Mail.MailAddress]::new($Matches[1])).Address
            return ,([string[]]@($address))
        }
    }
    throw "No Received header with a usable for address in message '$($Item.id)'; no resend or deletion performed."
}

function Invoke-ItemResend($Item, [string]$ItemUrl, [string[]]$Targets)
{
    $recipients = @($Targets | ForEach-Object { @{emailAddress=@{address=$_}} })
    $draft = Invoke-ItemRequest "POST" "$ItemUrl/createForward" @{message=@{toRecipients=$recipients}}
    if (!$draft.id) { throw "createForward returned no draft ID; original message is unchanged." }
    $draftUrl = $script:graphBaseUrl + "messages/$([Uri]::EscapeDataString($draft.id))"
    try
    {
        $prepend = $ResendPrependText
        if ($ResendUpdatePrependTextFields)
        {
            $sender = [string]$Item.from.emailAddress.address
            $targetText = $Targets -join "; "
            $sent = [string]$Item.sentDateTime
            if ($Item.body.contentType -eq "html")
            {
                $sender = [System.Net.WebUtility]::HtmlEncode($sender)
                $targetText = [System.Net.WebUtility]::HtmlEncode($targetText)
                $sent = [System.Net.WebUtility]::HtmlEncode($sent)
            }
            $prepend = $prepend.Replace("<!-- %ORIGINALSENDER% -->",$sender).
                Replace("<!-- %ORIGINALRECIPIENTS% -->",$targetText).
                Replace("<!-- %ORIGINALSENTTIME% -->",$sent)
        }
        $content = [string]$Item.body.content
        if ($prepend)
        {
            if ($Item.body.contentType -eq "html")
            {
                $bodyTag = [regex]::Match($content,'(?is)<body\b[^>]*>')
                if ($bodyTag.Success) { $content = $content.Insert($bodyTag.Index+$bodyTag.Length,"<p>$prepend</p>") }
                else { $content = "<p>$prepend</p>$content" }
            }
            else { $content = "$prepend`r`n`r`n$content" }
        }
        $update = @{
            subject=[string]$Item.subject; body=@{contentType=$Item.body.contentType;content=$content}
            toRecipients=$recipients; ccRecipients=@(); bccRecipients=@()
        }
        if ($ResendFrom) { $update.from = @{emailAddress=@{address=$ResendFrom}} }
        $null = Invoke-ItemRequest "PATCH" $draftUrl $update
        if (!$ResendCreateDraftOnly) { $null = Invoke-ItemRequest "POST" "$draftUrl/send" }
        Log "Resend copy $(if ($ResendCreateDraftOnly) {'saved as draft'} else {'submitted'}) for $($Targets -join '; '); draft ID: $($draft.id)"
    }
    catch
    {
        throw "Resend failed for '$($Item.id)'; draft '$($draft.id)' may remain. Original not deleted. $($_.Exception.Message)"
    }
}

function Test-CalendarConflict($Event)
{
    if ($Event.recurrence -or $Event.type -eq "seriesMaster")
    {
        throw "Conflict checking recurring invitations is unsupported; no response sent for '$($Event.id)'."
    }
    if (!$Event.start.dateTime -or !$Event.end.dateTime) { throw "Event '$($Event.id)' has no usable start/end time." }
    # Event reads request UTC so that calendarView range parameters have unambiguous offsets.
    $start = [datetimeoffset]::Parse($Event.start.dateTime,[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::AssumeUniversal)
    $end = [datetimeoffset]::Parse($Event.end.dateTime,[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::AssumeUniversal)
    $url = $script:graphBaseUrl + "calendarView?startDateTime=$([Uri]::EscapeDataString($start.ToString('o')))&endDateTime=$([Uri]::EscapeDataString($end.ToString('o')))&`$select=id,iCalUId,start,end,showAs,isCancelled&`$top=1000"
    foreach ($other in @(Get-ItemCollection $url))
    {
        if ($other.id -eq $Event.id -or ($Event.iCalUId -and $other.iCalUId -eq $Event.iCalUId) -or $other.isCancelled -or $other.showAs -eq "free") { continue }
        $otherStart = [datetimeoffset]::Parse($other.start.dateTime,[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::AssumeUniversal)
        $otherEnd = [datetimeoffset]::Parse($other.end.dateTime,[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::AssumeUniversal)
        if ($otherStart -lt $end -and $otherEnd -gt $start) { return $true }
    }
    return $false
}

function Invoke-ItemMeetingResponse($Item, [string]$ItemUrl)
{
    $event = $Item
    if ($ItemType -eq "Message")
    {
        if ($Item.'@odata.type' -ne "#microsoft.graph.eventMessageRequest") { return }
        $expanded = Invoke-ItemRequest "GET" "$($ItemUrl)?`$expand=event"
        $event = $expanded.event
        if (!$event.id) { throw "Meeting request '$($Item.id)' has no associated calendar event; no response sent." }
    }
    $eventUrl = $script:graphBaseUrl + "events/$([Uri]::EscapeDataString($event.id))"
    $event = Invoke-ItemRequest "GET" $eventUrl
    if ($event.isOrganizer) { throw "Cannot accept or decline organizer event '$($event.id)'." }
    if ($event.isCancelled) { throw "Cannot respond to cancelled event '$($event.id)'." }
    $decline = [bool]$DeclineCalendarInvite
    if ($AcceptCalendarInvite -and $DeclineCalendarInviteIfConflict) { $decline = Test-CalendarConflict $event }
    $action = "accept"
    if ($decline) { $action = "decline" }
    $null = Invoke-ItemRequest "POST" "$eventUrl/$action" @{sendResponse=$true}
    if (!$decline -and ($DeleteSubject -or $AddOrganizerToSubject))
    {
        $subject = [string]$event.subject
        if ($DeleteSubject) { $subject = "" }
        if ($AddOrganizerToSubject)
        {
            $organizer = $event.organizer.emailAddress.name
            if (!$organizer) { $organizer = $event.organizer.emailAddress.address }
            if ($subject) { $subject += " - " }
            $subject += $organizer
        }
        $null = Invoke-ItemRequest "PATCH" $eventUrl @{subject=$subject}
    }
}

function Invoke-MatchedItem($Item, [string]$ItemUrl, [switch]$PreviewOnly)
{
    $actions = @()
    if ($AcceptCalendarInvite) { $actions += "accept invitation$(if ($DeclineCalendarInviteIfConflict) {' or decline on conflict'})" }
    if ($DeclineCalendarInvite) { $actions += "decline invitation" }
    if ($MarkAsRead) { $actions += "mark read" }
    if ($MarkAsUnread) { $actions += "mark unread" }
    if ($script:propertiesToAdd.Count) { $actions += "set extended properties" }
    $targets = @()
    if ($Resend)
    {
        $targets = Get-ResendRecipients $Item
        $actions += "resend to $($targets -join '; ')$(if ($ResendCreateDraftOnly) {' (draft only)'})"
    }
    if ($Delete) { $actions += "$(if ($HardDelete) {'permanently delete'} else {'delete'})" }
    if (!$actions.Count) { return }
    $description = $actions -join ", "
    $target = "$($Item.id) ($($Item.subject)$($Item.displayName))"
    if ($PreviewOnly)
    {
        Log "What if (matched-item limit): $description on $target"
        return
    }
    if (!$script:itemCmdlet.ShouldProcess($target,$description)) { return }
    if ($Resend) { Invoke-ItemResend $Item $ItemUrl $targets }
    if ($AcceptCalendarInvite -or $DeclineCalendarInvite) { Invoke-ItemMeetingResponse $Item $ItemUrl }
    if ($Delete)
    {
        if ($ItemType -eq "Message" -and !$HardDelete -and !$Archive)
        {
            $null = Invoke-ItemRequest "POST" "$ItemUrl/move" @{destinationId="deleteditems"}
        }
        elseif ($HardDelete) { $null = Invoke-ItemRequest "POST" "$ItemUrl/permanentDelete" }
        else { $null = Invoke-ItemRequest "DELETE" $ItemUrl }
    }
    else
    {
        $update = @{}
        foreach ($collection in @("singleValueExtendedProperties","multiValueExtendedProperties"))
        {
            $properties = @(
                foreach ($id in $script:propertiesToAdd.Keys)
                {
                    if (($id.Split(' ')[0] -like "*Array") -eq ($collection -eq "multiValueExtendedProperties"))
                    {
                        @{id=$id;value=$script:propertiesToAdd[$id]}
                    }
                }
            )
            if ($properties.Count) { $update[$collection] = $properties }
        }
        if ($MarkAsRead) { $update.isRead = $true }
        if ($MarkAsUnread) { $update.isRead = $false }
        if ($update.Count) { $null = Invoke-ItemRequest "PATCH" $ItemUrl $update }
    }
    $script:itemsProcessed++
}

function Invoke-FolderItemUpdate
{
    if ($Archive) { Initialize-ItemArchive }
    $script:headers["Prefer"] = 'IdType="ImmutableId", outlook.timezone="UTC"'
    $folderCollection = "mailFolders"
    $itemCollection = "messages"
    if ($ItemType -eq "Contact") { $folderCollection = "contactFolders"; $itemCollection = "contacts" }
    if ($ItemType -eq "Event") { $folderCollection = "calendars"; $itemCollection = "events" }
    $candidates = [System.Collections.Generic.List[object]]::new()
    $seen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $seenFolders = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $query = Get-ItemQuery
    $paths = @("")
    if ($FolderPath) { $paths = $FolderPath }
    foreach ($path in $paths)
    {
        foreach ($folder in @(Get-UpdateFolders $path))
        {
            $folderUrl = $null
            if ($Archive) { $folderUrl = $folder.Url; $folder = $folder.Data }
            $folderKey = $folder.id
            if ($Archive) { $folderKey = $folderUrl }
            if (!$seenFolders.Add($folderKey)) { continue }
            Log "Reading $ItemType items in folder $($folder.displayName)$($folder.name) [$($folder.id)]"
            $url = "$($script:graphBaseUrl)$folderCollection/$([Uri]::EscapeDataString($folder.id))/$itemCollection$query"
            if ($ItemType -eq "Contact" -and $folder.id -eq "contacts") { $url = "$($script:graphBaseUrl)contacts$query" }
            if ($Archive) { $url = "$folderUrl/messages$query" }
            foreach ($entry in @(Get-ItemCollection $url -IncludeRoute:$Archive))
            {
                $item = $entry
                $itemUrl = $null
                if ($Archive) { $item = $entry.Data; $itemUrl = $entry.Url }
                if (!$item.id) { throw "Graph returned an item without an ID." }
                if (!$Archive) { $itemUrl = "$($script:graphBaseUrl)$itemCollection/$([Uri]::EscapeDataString($item.id))" }
                $itemKey = $item.id
                if ($Archive) { $itemKey = $itemUrl }
                if ($seen.Add($itemKey)) { $candidates.Add([PSCustomObject]@{Data=$item;Url=$itemUrl}) }
            }
        }
    }
    foreach ($candidate in $candidates)
    {
        $itemUrl = $candidate.Url
        $item = $candidate.Data
        if ($LoadItemsIndividually)
        {
            $response = Invoke-ItemRequest "GET" ($itemUrl + (Get-ItemQuery -Individual)) -ReturnResponse
            $item = $response.Data
            $itemUrl = ([Uri]$response.Url).GetLeftPart([UriPartial]::Path)
        }
        if (!(Test-UpdateItem $item)) { continue }
        $script:itemsMatched++
        if ($ListMatches) { $item }
        $preview = $MaximumNumberOfItemsToProcess -gt 0 -and $script:itemsMatched -gt $MaximumNumberOfItemsToProcess
        Invoke-MatchedItem $item $itemUrl -PreviewOnly:$preview
        if ($StopAfterMaximumNumberOfItemsProcessed -and $script:itemsMatched -ge $MaximumNumberOfItemsToProcess) { break }
    }
    Log "Completed: $($script:itemsMatched) matched, $($script:itemsProcessed) processed (previews excluded)."
}

if ($PSBoundParameters.ContainsKey("Mailbox") -and $PSBoundParameters.ContainsKey("User") -and $Mailbox -ne $User)
{
    throw "Mailbox and User must identify the same mailbox when both are supplied."
}
if (!$PSBoundParameters.ContainsKey("Mailbox")) { $Mailbox = $User }
$User = $Mailbox
if ($null -ne $AppSecretKey -and ($Mailbox -eq "me" -or $TenantId -eq "common"))
{
    throw "Application authentication requires an explicit Mailbox (or User) and TenantId."
}
Initialize-ItemUpdate
$script:itemCmdlet = $PSCmdlet

$savedWhatIfPreference = $WhatIfPreference
$WhatIfPreference = $false
try
{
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
}
finally
{
    $WhatIfPreference = $savedWhatIfPreference
}

if ($Mailbox -eq "me") { $script:graphBaseUrl = "https://graph.microsoft.com/v1.0/me/" }
else { $script:graphBaseUrl = "https://graph.microsoft.com/v1.0/users/$([Uri]::EscapeDataString($Mailbox))/" }
if ($null -eq $script:headers) { $script:headers = @{} }
try
{
    Invoke-FolderItemUpdate
}
catch
{
    Log "Processing stopped: $($_.Exception.Message)" Red
    throw
}