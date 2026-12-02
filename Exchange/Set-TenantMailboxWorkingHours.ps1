#
# Set-TenantMailboxWorkingHours.ps1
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

#requires -Version 7.0
<#
.SYNOPSIS
Sets legacy calendar working hours with per-mailbox before/after evidence.
.DESCRIPTION
Run in an existing, connected Exchange Online PowerShell session. Without
-Filter, all mailboxes returned by Get-Mailbox -ResultSize Unlimited are in scope.
-WhatIf still reads settings and writes evidence, but never changes a mailbox.
.PARAMETER Filter
Optional server-side Get-Mailbox OPATH filter. Omit to include every mailbox
returned within the connected administrator's RBAC scope.
.PARAMETER WorkingHoursStartTime
Local workday start in WorkingHoursTimeZone. Defaults to 09:00:00.
.PARAMETER WorkingHoursEndTime
Local workday end in WorkingHoursTimeZone. Defaults to 18:00:00.
.PARAMETER WorkingHoursTimeZone
Time-zone ID for both times. UTC is fixed; GMT Standard Time follows UK DST.
.PARAMETER WorkDays
Weekdays sharing the same start/end interval. Defaults to Monday-Friday.
.PARAMETER OutputDirectory
Parent folder for a unique run directory containing requested.json,
summary.csv and username-based before/after working-hours JSON files.
.EXAMPLE
.\Set-TenantMailboxWorkingHours.ps1 -Filter "RecipientTypeDetails -eq 'UserMailbox'" -WhatIf
Reads and saves settings for user mailboxes without updating them.
.EXAMPLE
.\Set-TenantMailboxWorkingHours.ps1
Applies the default hours to all mailboxes returned in the connected session.
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Alias('MailboxFilter')][string]$Filter,
    [timespan]$WorkingHoursStartTime = '09:00:00',
    [timespan]$WorkingHoursEndTime = '18:00:00',
    [ValidateNotNullOrEmpty()][string]$WorkingHoursTimeZone = 'UTC',
    [ValidateSet('Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday')]
    [ValidateNotNullOrEmpty()][string[]]$WorkDays = @('Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday'),
    [string]$OutputDirectory = (Join-Path $PSScriptRoot 'evidence')
)
# Stop on cmdlet errors so they can be classified per mailbox, rather than
# accidentally treating a failed Exchange call as a successful update.
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
# Validate the daily interval and zone before enumerating or changing mailboxes.
if ($WorkingHoursStartTime -lt [timespan]::Zero -or $WorkingHoursEndTime.TotalDays -ge 1 -or
    $WorkingHoursEndTime -le $WorkingHoursStartTime) {
    throw 'Working hours must satisfy 00:00:00 <= start < end < 24:00:00.'
}
$null = [TimeZoneInfo]::FindSystemTimeZoneById($WorkingHoursTimeZone)
# Authentication and tenant selection belong to the existing Exchange session.
# This script neither connects automatically nor uses the Graph token cache.
foreach ($command in @('Get-Mailbox', 'Get-MailboxCalendarConfiguration', 'Set-MailboxCalendarConfiguration')) {
    if (-not (Get-Command $command -ErrorAction SilentlyContinue)) {
        throw "Missing $command. Install/import ExchangeOnlineManagement as needed and run Connect-ExchangeOnline first."
    }
}
# Isolate each run so rerunning the script cannot overwrite earlier snapshots.
$run = Join-Path $OutputDirectory ([datetime]::UtcNow.ToString('yyyyMMddTHHmmssfffZ') + '-tenant-hours-' + [guid]::NewGuid().ToString('N'))
# Evidence is intentionally written even under -WhatIf.
$null = [IO.Directory]::CreateDirectory($run)
$summaryPath = Join-Path $run 'summary.csv'
# Keep the intended scope and values alongside the actual before/after results.
$requestedDays = @($WorkDays | Sort-Object -Unique)
$requested = @{
    StartedUtc = [datetime]::UtcNow.ToString('o'); Filter = $Filter
    WorkingHoursStartTime = $WorkingHoursStartTime.ToString('c')
    WorkingHoursEndTime = $WorkingHoursEndTime.ToString('c')
    WorkingHoursTimeZone = $WorkingHoursTimeZone; WorkDays = $requestedDays
    WhatIf = [bool]$WhatIfPreference
    Scope = 'All mailboxes returned by Get-Mailbox within the connected administrator RBAC scope, limited by Filter if supplied.'
}
[IO.File]::WriteAllText((Join-Path $run 'requested.json'), ($requested | ConvertTo-Json -Depth 10))
Write-Host "Evidence: $run"
Write-Host "Target: $($requestedDays -join ', ') $WorkingHoursStartTime-$WorkingHoursEndTime $WorkingHoursTimeZone"
if ([string]::IsNullOrWhiteSpace($Filter)) { Write-Warning 'No filter supplied: ALL mailboxes returned by Get-Mailbox in the connected session are in scope.' }
else { Write-Host "Get-Mailbox filter: $Filter" }

function Get-WorkingDays {
    param([string]$Days)
    # Exchange can return grouped flags (for example Weekdays). Expand and sort
    # them so equivalent day sets compare equally during readback verification.
    $expanded = foreach ($day in ($Days -split ',\s*')) {
        switch ($day.Trim()) {
            'Weekdays' { 'Monday'; 'Tuesday'; 'Wednesday'; 'Thursday'; 'Friday' }
            'WeekendDays' { 'Saturday'; 'Sunday' }
            'AllDays' { 'Monday'; 'Tuesday'; 'Wednesday'; 'Thursday'; 'Friday'; 'Saturday'; 'Sunday' }
            'None' {}
            default { $day.Trim() }
        }
    }
    @($expanded | Sort-Object -Unique) -join ','
}
function Save-WorkingHours {
    param([string]$Identity, [string]$Phase, [string]$Path)
    $configuration = @(Get-MailboxCalendarConfiguration -Identity $Identity -ErrorAction Stop)
    if ($configuration.Count -ne 1) { throw 'Expected exactly one mailbox calendar configuration.' }
    $configuration = $configuration[0]
    # Local and remote Exchange sessions can expose the zone as an object or text.
    $zone = $configuration.WorkingHoursTimeZone
    $zoneId = if ($null -ne $zone -and $zone.PSObject.Properties['Id']) { [string]$zone.Id } else { [string]$zone }
    $record = [ordered]@{
        Mailbox = $Identity; Phase = $Phase; CapturedUtc = [datetime]::UtcNow.ToString('o')
        WorkDays = [string]$configuration.WorkDays
        WorkingHoursStartTime = ([timespan]$configuration.WorkingHoursStartTime).ToString('c')
        WorkingHoursEndTime = ([timespan]$configuration.WorkingHoursEndTime).ToString('c')
        WorkingHoursTimeZone = $zoneId
    }
    # Store only working-hours fields, identity and capture time, not the entire
    # calendar configuration. A write failure prevents a subsequent mailbox Set.
    [IO.File]::WriteAllText($Path, ($record | ConvertTo-Json -Depth 10))
    $record
}
# Use server-side filtering and remove Get-Mailbox's default result-size limit.
# The filter remains a parameter value; it is never evaluated as PowerShell code.
$query = @{ ResultSize = 'Unlimited'; ErrorAction = 'Stop' }
if (-not [string]::IsNullOrWhiteSpace($Filter)) { $query.Filter = $Filter }
$counts = @{ Processed = 0; Updated = 0; Skipped = 0; Failed = 0 }
try {
    # Process sequentially as results arrive, retaining completed-mailbox evidence
    # if enumeration or the session fails partway through the tenant.
    Get-Mailbox @query | ForEach-Object {
        $mailbox = $_
        $counts.Processed++
        $identity = [string]$mailbox.PrimarySmtpAddress
        # Target Exchange by SMTP identity; label files using the username.
        # Sanitize filenames and add a sequence to prevent name collisions.
        $username = [string]$mailbox.UserPrincipalName
        if ([string]::IsNullOrWhiteSpace($username)) { $username = $identity }
        if ([string]::IsNullOrWhiteSpace($username)) { $username = "mailbox-$($counts.Processed)" }
        $safeName = [regex]::Replace($username, '[^a-zA-Z0-9@._-]', '_').Trim('.')
        if ($safeName.Length -gt 100) { $safeName = $safeName.Substring(0, 100) }
        if (-not $safeName) { $safeName = 'mailbox' }
        $prefix = '{0:D6}-{1}' -f $counts.Processed, $safeName
        $beforePath = Join-Path $run "$prefix-before.json"
        $afterPath = Join-Path $run "$prefix-after.json"
        $errors = [Collections.Generic.List[string]]::new()
        $row = [ordered]@{
            Mailbox = $identity; Username = $username; State = 'Pending'; SetAttempted = $false
            BeforeFile = ''; AfterFile = ''; StartedUtc = [datetime]::UtcNow.ToString('o'); CompletedUtc = ''; Error = ''
        }
        Write-Host "[$($counts.Processed)] $identity : reading before settings"
        try {
            if ([string]::IsNullOrWhiteSpace($identity)) { throw 'Mailbox has no primary SMTP identity; refusing an implicit self-target.' }
            # Do not mutate this mailbox unless its original hours are on disk.
            $null = Save-WorkingHours $identity 'before' $beforePath
            $row.BeforeFile = $beforePath
            $setSucceeded = $false
            try {
                # Gate the Set call with the script's -WhatIf/-Confirm decision.
                # Suppress the inner cmdlet's duplicate confirmation prompt.
                if ($PSCmdlet.ShouldProcess($identity, "Set legacy working hours to $WorkingHoursStartTime-$WorkingHoursEndTime $WorkingHoursTimeZone ($($requestedDays -join ', '))")) {
                    $row.SetAttempted = $true
                    Set-MailboxCalendarConfiguration -Identity $identity -WorkDays ($requestedDays -join ',') `
                        -WorkingHoursStartTime $WorkingHoursStartTime -WorkingHoursEndTime $WorkingHoursEndTime `
                        -WorkingHoursTimeZone $WorkingHoursTimeZone -Confirm:$false -ErrorAction Stop | Out-Null
                    $setSucceeded = $true
                    $row.State = 'Updated'
                } else { $row.State = 'Skipped' }
            } catch {
                $row.State = 'Failed'
                $errors.Add("Set: $($_.Exception.Message)")
            } finally {
                # Read back even after a failed Set: the server might have applied a partial change.
                Write-Host "[$($counts.Processed)] $identity : reading after settings"
                try {
                    $after = Save-WorkingHours $identity 'after' $afterPath
                    $row.AfterFile = $afterPath
                    # Check actual readback, not just the absence of a Set error.
                    # This immediate check does not guarantee later sync stability.
                    if ($setSucceeded -and (
                        [timespan]$after.WorkingHoursStartTime -ne $WorkingHoursStartTime -or
                        [timespan]$after.WorkingHoursEndTime -ne $WorkingHoursEndTime -or
                        $after.WorkingHoursTimeZone -ne $WorkingHoursTimeZone -or
                        (Get-WorkingDays $after.WorkDays) -ne ($requestedDays -join ','))) {
                        throw 'Immediate readback does not match the requested working hours; see before/after files.'
                    }
                } catch {
                    # A missing identity or failed before read/save skips the Set entirely.
                    $row.State = 'Failed'
                    $errors.Add("After/verification: $($_.Exception.Message)")
                }
            }
        } catch {
            $row.State = 'Failed'
            $errors.Add("Before: $($_.Exception.Message)")
        }
        $row.CompletedUtc = [datetime]::UtcNow.ToString('o')
        $row.Error = $errors -join ' | '
        $counts[$row.State]++
        # Append each result immediately. Mailbox-level failures do not block
        # later mailboxes; the final terminating error signals a partial failure.
        # A summary-write failure terminates the run instead of continuing unlogged changes.
        [pscustomobject]$row | Export-Csv -LiteralPath $summaryPath -Append -NoTypeInformation -Encoding utf8 -WhatIf:$false -Confirm:$false
        Write-Host "[$($counts.Processed)] $identity : $($row.State)"
        if ($errors.Count) { Write-Warning $row.Error }
    }
} finally {
    # Always print the evidence location, including on an interrupted/failed run.
    Write-Host "Finished: $($counts.Processed) processed, $($counts.Updated) updated, $($counts.Skipped) skipped, $($counts.Failed) failed. Evidence: $run"
}
if ($counts.Failed) { throw "$($counts.Failed) mailbox operation(s) failed. See $summaryPath. Other mailboxes were processed." }
[pscustomobject]@{ Processed = $counts.Processed; Updated = $counts.Updated; Skipped = $counts.Skipped; Failed = $counts.Failed; EvidenceDirectory = $run }
