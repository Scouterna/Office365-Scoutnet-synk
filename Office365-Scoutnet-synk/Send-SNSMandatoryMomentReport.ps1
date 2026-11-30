<#
.SYNOPSIS
    Gets a named value from a dictionary or object.

.DESCRIPTION
    Reads a key from an IDictionary or a property from another PowerShell object.
    Returns null when the object is null or does not contain the requested name.

.PARAMETER Object
    Dictionary or object to read from.

.PARAMETER Name
    Key or property name to retrieve.

.OUTPUTS
    System.Object
    The value associated with the name, or null when it is not present.
#>
function Get-SNSMandatoryMomentValue
{
    param (
        [Parameter()]
        $Object,

        [Parameter(Mandatory)]
        [string]$Name
    )

    if ($null -eq $Object)
    {
        return $null
    }

    if ($Object -is [System.Collections.IDictionary])
    {
        if ($Object.Contains($Name))
        {
            return $Object[$Name]
        }
        return $null
    }

    $property = $Object.PSObject.Properties[$Name]
    if ($null -ne $property)
    {
        return $property.Value
    }
    return $null
}

<#
.SYNOPSIS
    Gets role names from nested Scoutnet role data.

.DESCRIPTION
    Recursively searches dictionaries and collections for role_name values and
    writes each discovered role name to the pipeline.

.PARAMETER RoleData
    Nested role information from a Scoutnet member record.

.OUTPUTS
    System.String
    The role names found in the supplied role data.
#>
function Get-SNSMandatoryMomentRoleName
{
    param (
        [Parameter()]
        $RoleData
    )

    if ($null -eq $RoleData)
    {
        return
    }

    $roleName = Get-SNSMandatoryMomentValue -Object $RoleData -Name 'role_name'
    if (-not [string]::IsNullOrWhiteSpace([string]$roleName))
    {
        Write-Output $roleName
        return
    }

    if ($RoleData -is [System.Collections.IDictionary])
    {
        foreach ($value in $RoleData.Values)
        {
            Get-SNSMandatoryMomentRoleName -RoleData $value
        }
    }
    elseif ($RoleData -is [System.Collections.IEnumerable] -and $RoleData -isnot [string])
    {
        foreach ($value in $RoleData)
        {
            Get-SNSMandatoryMomentRoleName -RoleData $value
        }
    }
}

<#
.SYNOPSIS
    Converts a Scoutnet date field to a date-only value.

.DESCRIPTION
    Reads the value member of a Scoutnet field object and parses it using
    invariant culture. Empty values return null. Invalid dates cause an error
    that identifies the member field.

.PARAMETER Value
    Scoutnet field object containing a value property.

.PARAMETER FieldName
    Member field name, used in an error if the date cannot be parsed.

.OUTPUTS
    System.DateTime
    The parsed date with its time component removed, or null for an empty value.

.EXAMPLE
    ConvertTo-SNSMandatoryMomentDate -Value @{ value = '2025-03-01' } -FieldName 'pc_course_89'
#>
function ConvertTo-SNSMandatoryMomentDate
{
    param (
        [Parameter()]
        $Value,

        [Parameter(Mandatory)]
        [string]$FieldName
    )

    $dateValue = Get-SNSMandatoryMomentValue -Object $Value -Name 'value'
    if ([string]::IsNullOrWhiteSpace([string]$dateValue))
    {
        return $null
    }

    $date = [datetime]::MinValue
    $parsed = [datetime]::TryParse(
        [string]$dateValue,
        [Globalization.CultureInfo]::InvariantCulture,
        [Globalization.DateTimeStyles]::None,
        [ref]$date
    )
    if (-not $parsed)
    {
        throw "Could not parse '$dateValue' in member field '$FieldName' as a date."
    }
    return $date.Date
}

<#
.SYNOPSIS
    Gets the Scoutnet member number of a member record.

.DESCRIPTION
    Reads member_no from the member record. When it is missing, the key of the
    member in the member list is used.

.PARAMETER Member
    Member record from the Scoutnet member list.

.PARAMETER Key
    Key of the member in the member list. Used when the record has no member_no.

.OUTPUTS
    System.String
    The member number, or an empty string when it cannot be determined.
#>
function Get-SNSMandatoryMomentMemberNumber
{
    param (
        [Parameter()]
        $Member,

        [Parameter()]
        $Key
    )

    $memberNumber = [string](Get-SNSMandatoryMomentValue -Object (Get-SNSMandatoryMomentValue -Object $Member -Name 'member_no') -Name 'value')
    if ([string]::IsNullOrWhiteSpace($memberNumber))
    {
        $memberNumber = [string]$Key
    }
    return $memberNumber.Trim()
}

<#
.SYNOPSIS
    Creates the HTML report for Scoutnet mandatory moments.

.DESCRIPTION
    Builds separate tables for Trygga möten and Registerutdrag. Includes members
    older than the configured minimum age who hold at least one non-excluded
    group or troop role and whose moment date is missing or older than the
    configured validity period. The report starts with an explanation of
    these inclusion criteria.

.PARAMETER Memberlist
    Scoutnet member list returned by Get-SNSApiGroupMemberlist.

.PARAMETER MinimumAge
    Minimum age threshold. Members must be older than this age.

.PARAMETER ValidityYears
    Number of years a completed mandatory moment remains valid.

.PARAMETER DaysBefore
    Number of days before the validity ends that members are listed.

.PARAMETER CourseDescription
    Configured description displayed above the Trygga möten table.

.PARAMETER PoliceCheckDescription
    Configured description displayed above the Registerutdrag table.

.PARAMETER ExcludedRoles
    Role names that do not qualify a member for inclusion in the report. A
    member with at least one other role is still included.

.PARAMETER CourseExemptMembers
    Member numbers that are never listed under Trygga möten.

.PARAMETER PoliceCheckExemptMembers
    Member numbers that are never listed under Registerutdrag.

.PARAMETER AsOfDate
    Date used for age and validity calculations. Defaults to today.

.OUTPUTS
    System.String
    Complete HTML document for the mandatory moment report.

.EXAMPLE
    $html = ConvertTo-SNSMandatoryMomentReportHtml -Memberlist $memberlist `
        -MinimumAge 15 -ValidityYears 3 `
        -CourseDescription $conf.MandatoryMomentCourseDescription `
        -PoliceCheckDescription $conf.MandatoryMomentPoliceCheckDescription
#>
function ConvertTo-SNSMandatoryMomentReportHtml
{
    param (
        [Parameter(Mandatory)]
        [System.Collections.IDictionary]$Memberlist,

        [Parameter(Mandatory)]
        [int]$MinimumAge,

        [Parameter(Mandatory)]
        [int]$ValidityYears,

        [Parameter()]
        [int]$DaysBefore = 0,

        [Parameter()]
        [string]$CourseDescription,

        [Parameter()]
        [string]$PoliceCheckDescription,

        [Parameter()]
        [string[]]$ExcludedRoles = @(),

        [Parameter()]
        [string[]]$CourseExemptMembers = @(),

        [Parameter()]
        [string[]]$PoliceCheckExemptMembers = @(),
        [Parameter()]
        [datetime]$AsOfDate = [datetime]::Today
    )

    if ($null -eq $Memberlist.data -or $Memberlist.data -isnot [System.Collections.IDictionary])
    {
        throw "The member list does not contain the expected 'data' dictionary."
    }

    $members = @($Memberlist.data.Values)
    $unitNamesById = @{}
    foreach ($member in $members)
    {
        $unit = Get-SNSMandatoryMomentValue -Object $member -Name 'unit'
        $unitId = Get-SNSMandatoryMomentValue -Object $unit -Name 'raw_value'
        $unitName = Get-SNSMandatoryMomentValue -Object $unit -Name 'value'
        if (-not [string]::IsNullOrWhiteSpace([string]$unitId) -and
            -not [string]::IsNullOrWhiteSpace([string]$unitName))
        {
            $unitNamesById[[string]$unitId] = [string]$unitName
        }
    }

    $cutoffDate = $AsOfDate.Date.AddYears(-$ValidityYears).AddDays($DaysBefore)
    $moments = @(
        @{ Field = 'pc_course_89'; Name = 'Trygga möten'; Description = $CourseDescription; Exempt = @($CourseExemptMembers | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | ForEach-Object { "$_".Trim() }) }
        @{ Field = 'latest_police_check'; Name = 'Registerutdrag'; Description = $PoliceCheckDescription; Exempt = @($PoliceCheckExemptMembers | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | ForEach-Object { "$_".Trim() }) }
    )

    $html = [System.Text.StringBuilder]::new()
    [void]$html.AppendLine('<!doctype html><html lang="sv"><head><meta charset="utf-8">')
    [void]$html.AppendLine('<meta name="viewport" content="width=device-width, initial-scale=1">')
    [void]$html.AppendLine('<style>body{font-family:Arial,sans-serif;color:#222}table{border-collapse:collapse;width:100%;margin-bottom:2em}th,td{border:1px solid #bbb;padding:6px;text-align:left}th{background:#eee}section{margin-bottom:2em}</style>')
    [void]$html.AppendLine('</head><body>')
    $inclusionReason = "En medlem är med i listan om medlemmen är äldre än $MinimumAge år, har minst en kår- eller avdelningsroll och det var minst $ValidityYears år sedan momentet gjordes eller det upphör inom $DaysBefore dagar."
    $inclusionReason = [System.Net.WebUtility]::HtmlEncode($inclusionReason)
    [void]$html.AppendLine("<p>$inclusionReason</p>")

    foreach ($moment in $moments)
    {
        $description = [System.Net.WebUtility]::HtmlEncode($moment.Description)
        [void]$html.AppendLine("<section><h2>$($moment.Name)</h2><p>$description</p>")
        [void]$html.AppendLine('<table><thead><tr><th>Efternamn</th><th>Förnamn</th><th>Datum när momentet gjordes</th><th>Roller i kåren</th><th>Roller på avdelning</th></tr></thead><tbody>')

        foreach ($memberEntry in $Memberlist.data.GetEnumerator())
        {
            $member = $memberEntry.Value
            if ($moment.Exempt.Count -gt 0 -and
                (Get-SNSMandatoryMomentMemberNumber -Member $member -Key $memberEntry.Key) -in $moment.Exempt)
            {
                continue
            }

            $birthDate = ConvertTo-SNSMandatoryMomentDate -Value $member.date_of_birth -FieldName 'date_of_birth'
            if ($null -eq $birthDate)
            {
                continue
            }

            $age = $AsOfDate.Year - $birthDate.Year
            if ($birthDate.Date -gt $AsOfDate.Date.AddYears(-$age))
            {
                $age--
            }
            if ($age -le $MinimumAge)
            {
                continue
            }

            $roles = Get-SNSMandatoryMomentValue -Object $member.roles -Name 'value'
            $groupRoles = @(Get-SNSMandatoryMomentRoleName -RoleData (Get-SNSMandatoryMomentValue -Object $roles -Name 'group') | Sort-Object -Unique)
            $troopRoles = Get-SNSMandatoryMomentValue -Object $roles -Name 'troop'
            $unitRoleDescriptions = @(
                if ($troopRoles -is [System.Collections.IDictionary])
                {
                    foreach ($troopEntry in $troopRoles.GetEnumerator())
                    {
                        $troopRoleNames = @(Get-SNSMandatoryMomentRoleName -RoleData $troopEntry.Value | Sort-Object -Unique)
                        if ($troopRoleNames.Count -gt 0)
                        {
                            $troopId = [string]$troopEntry.Key
                            $troopName = $unitNamesById[$troopId]
                            if ([string]::IsNullOrWhiteSpace($troopName))
                            {
                                $troopName = "Avdelning $troopId"
                            }
                            "$troopName`: $($troopRoleNames -join ', ')"
                        }
                    }
                }
            )
            $unitRoles = @(Get-SNSMandatoryMomentRoleName -RoleData $troopRoles | Sort-Object -Unique)
            $qualifyingGroupRoles = @($groupRoles | Where-Object { $_ -notin $ExcludedRoles })
            $qualifyingUnitRoles = @($unitRoles | Where-Object { $_ -notin $ExcludedRoles })
            if ($qualifyingGroupRoles.Count -eq 0 -and $qualifyingUnitRoles.Count -eq 0)
            {
                continue
            }

            $completedDate = ConvertTo-SNSMandatoryMomentDate -Value $member[$moment.Field] -FieldName $moment.Field
            if ($null -ne $completedDate -and $completedDate -gt $cutoffDate)
            {
                continue
            }

            $lastName = [System.Net.WebUtility]::HtmlEncode([string](Get-SNSMandatoryMomentValue -Object $member.last_name -Name 'value'))
            $firstName = [System.Net.WebUtility]::HtmlEncode([string](Get-SNSMandatoryMomentValue -Object $member.first_name -Name 'value'))
            $dateText = if ($null -eq $completedDate) { 'Aldrig utfört' } else { $completedDate.ToString('yyyy-MM-dd') }
            $dateText = [System.Net.WebUtility]::HtmlEncode($dateText)
            $groupRoleText = [System.Net.WebUtility]::HtmlEncode(($groupRoles -join ', '))
            $unitRoleText = [System.Net.WebUtility]::HtmlEncode(($unitRoleDescriptions -join '; '))
            [void]$html.AppendLine("<tr><td>$lastName</td><td>$firstName</td><td>$dateText</td><td>$groupRoleText</td><td>$unitRoleText</td></tr>")
        }

        [void]$html.AppendLine('</tbody></table></section>')
    }

    [void]$html.AppendLine('</body></html>')
    return $html.ToString()
}

<#
.SYNOPSIS
    Determines whether the mandatory moment report is due.

.DESCRIPTION
    Checks whether the configured daily, weekly, or monthly reporting cadence is
    due. Weekly is due 7 days and monthly is due 30 days after the previous
    successful run.

.PARAMETER Frequency
    Reporting cadence: Daily, Weekly (every 7 days), or Monthly (every 30 days).

.PARAMETER LastSentDate
    Date and time of the last successful report. DateTime.MinValue means no
    report has previously been sent.

.PARAMETER AsOfDate
    Date used to determine the current reporting period. Defaults to today.

.OUTPUTS
    System.Boolean
    True when a report is due; otherwise, false.

.EXAMPLE
    Test-SNSMandatoryMomentReportDue -Frequency Monthly -AsOfDate (Get-Date)
#>
function Test-SNSMandatoryMomentReportDue
{
    param (
        [Parameter(Mandatory)]
        [ValidateSet('Monthly', 'Weekly', 'Daily')]
        [string]$Frequency,

        [Parameter()]
        [datetime]$LastSentDate = [datetime]::MinValue,

        [Parameter()]
        [datetime]$AsOfDate = [datetime]::Today
    )

    $today = $AsOfDate.Date
    switch ($Frequency)
    {
        'Monthly' {
            return $LastSentDate -eq [datetime]::MinValue -or
                $today -ge $LastSentDate.Date.AddDays(30)
        }
        'Weekly' {
            return $LastSentDate -eq [datetime]::MinValue -or
                $today -ge $LastSentDate.Date.AddDays(7)
        }
        'Daily' {
            return $LastSentDate.Date -lt $today
        }
    }
}

<#
.SYNOPSIS
    Creates and emails the mandatory moment report.

.DESCRIPTION
    Validates the report configuration and saved last-sent value, checks whether
    the configured reporting period is due, generates the HTML report, and sends
    it to the configured recipients using Microsoft Graph. Returns false when
    the report is not due or there are no recipients; returns true after a
    successful send. If Memberlist is not supplied, it is fetched from Scoutnet.

.PARAMETER Configuration
    Report configuration. Defaults to the current SNS configuration.

.PARAMETER Memberlist
    Optional Scoutnet member list. When omitted, the member list is fetched using
    the configured member-list credential.

.PARAMETER LastSentValue
    Raw value of the MandatoryMomentReportLastSent Automation variable. An empty,
    missing or invalid (not a date) value makes the report run regardless of the
    configured cadence.

.PARAMETER AsOfDate
    Date used for reporting cadence, member ages, and moment validity. Defaults
    to today.

.OUTPUTS
    System.Boolean
    True when the report is sent; false when no send is due or no recipients are
    configured.

.EXAMPLE
    $lastSent = Get-AutomationVariable -Name 'MandatoryMomentReportLastSent'
    $sent = Send-SNSMandatoryMomentReport -Configuration $conf -LastSentValue $lastSent
    if ($sent) {
        Set-AutomationVariable -Name 'MandatoryMomentReportLastSent' -Value (Get-Date -Format 'o')
    }
#>
function Send-SNSMandatoryMomentReport
{
    [CmdletBinding()]
    [OutputType([bool])]
    param (
        [Parameter()]
        $Configuration = (Get-SNSConfiguration),

        [Parameter()]
        [System.Collections.IDictionary]$Memberlist,

        [Parameter()]
        [object]$LastSentValue,

        [Parameter()]
        [datetime]$AsOfDate = [datetime]::Today,

        [Parameter()]
        [string]$FrequencyOverride
    )

    $frequency = if ([string]::IsNullOrWhiteSpace($FrequencyOverride)) { $Configuration.MandatoryMomentReportFrequency } else { $FrequencyOverride }

    $lastSentDate = [datetime]::MinValue
    $forceSend = $false
    if ($null -eq $LastSentValue -or [string]::IsNullOrWhiteSpace([string]$LastSentValue))
    {
        Write-SNSLog "No previous report date available; the report is sent regardless of the configured cadence."
        $forceSend = $true
    }
    else
    {
        $parsedLastSentDate = [datetime]::MinValue
        if (-not [datetime]::TryParse(
            [string]$LastSentValue,
            [Globalization.CultureInfo]::InvariantCulture,
            [Globalization.DateTimeStyles]::RoundtripKind,
            [ref]$parsedLastSentDate
        ))
        {
            Write-SNSLog -Level "Warn" "Automation variable 'MandatoryMomentReportLastSent' does not contain a valid date; the report is sent regardless of the configured cadence."
            $forceSend = $true
        }
        else
        {
            $lastSentDate = $parsedLastSentDate
        }
    }

    if ($frequency -notin @('Monthly', 'Weekly', 'Daily'))
    {
        throw "Report frequency must be 'Monthly', 'Weekly', or 'Daily'."
    }
    if ($Configuration.MandatoryMomentMinimumAge -lt 0)
    {
        throw 'MandatoryMomentMinimumAge must be zero or greater.'
    }
    if ($Configuration.MandatoryMomentValidityYears -lt 1)
    {
        throw 'MandatoryMomentValidityYears must be at least one.'
    }

    if (-not $forceSend -and -not (Test-SNSMandatoryMomentReportDue `
        -Frequency $frequency `
        -LastSentDate $lastSentDate `
        -AsOfDate $AsOfDate))
    {
        Write-SNSLog "Mandatory moment report is not due ($frequency)."
        return $false
    }

    $recipients = @($Configuration.MandatoryMomentReportRecipients |
        Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    $recipientRoles = @($Configuration.MandatoryMomentReportRecipientsRole |
        Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    if ($null -eq $Memberlist -and $recipientRoles.Count -gt 0)
    {
        $Memberlist = Get-SNSApiGroupMemberlist -Credential $Configuration.CredentialMemberlist
    }
    $office365Mailboxes = @()
    $mailboxesByAddress = @{}
    $mailboxesByScoutnetId = @{}
    if ($recipients.Count -gt 0 -or $recipientRoles.Count -gt 0)
    {
        try
        {
            $office365Mailboxes = @(Get-EXOMailbox -RecipientTypeDetails 'UserMailbox' `
                -Properties CustomAttribute1, PrimarySmtpAddress, UserPrincipalName, EmailAddresses `
                -ErrorAction Stop -Verbose:$false)
        }
        catch
        {
            Write-SNSLog -Level 'Error' "Could not retrieve Office 365 mailboxes for mandatory moment report recipients. Error $_"
            throw
        }

        foreach ($mailbox in $office365Mailboxes)
        {
            $scoutnetId = [string]$mailbox.CustomAttribute1
            $primarySmtpAddress = [string]$mailbox.PrimarySmtpAddress
            if (-not [string]::IsNullOrWhiteSpace($scoutnetId) -and
                -not [string]::IsNullOrWhiteSpace($primarySmtpAddress))
            {
                $mailboxesByScoutnetId[$scoutnetId] = $primarySmtpAddress
            }
            if (-not [string]::IsNullOrWhiteSpace($primarySmtpAddress))
            {
                $mailboxesByAddress[$primarySmtpAddress] = $primarySmtpAddress
                $userPrincipalName = [string]$mailbox.UserPrincipalName
                if (-not [string]::IsNullOrWhiteSpace($userPrincipalName))
                {
                    $mailboxesByAddress[$userPrincipalName] = $primarySmtpAddress
                }
                foreach ($emailAddress in @($mailbox.EmailAddresses))
                {
                    $address = [string]$emailAddress -replace '^(?i)smtp:', ''
                    if ($address -match '^[^:]+@[^:]+$')
                    {
                        $mailboxesByAddress[$address] = $primarySmtpAddress
                    }
                }
            }
        }
    }

    if ($recipientRoles.Count -gt 0 -and $null -ne $Memberlist)
    {
        $memberData = Get-SNSMandatoryMomentValue -Object $Memberlist -Name 'data'
        if ($memberData -is [System.Collections.IDictionary])
        {
            foreach ($memberEntry in $memberData.GetEnumerator())
            {
                $member = $memberEntry.Value
                $roles = Get-SNSMandatoryMomentValue -Object (Get-SNSMandatoryMomentValue -Object $member -Name 'roles') -Name 'value'
                $memberRoles = @(Get-SNSMandatoryMomentRoleName -RoleData $roles)
                if (@($memberRoles | Where-Object { $_ -in $recipientRoles }).Count -gt 0)
                {
                    $scoutnetId = Get-SNSMandatoryMomentValue -Object (Get-SNSMandatoryMomentValue -Object $member -Name 'member_no') -Name 'value'
                    if ([string]::IsNullOrWhiteSpace([string]$scoutnetId))
                    {
                        $scoutnetId = [string]$memberEntry.Key
                    }
                    if ($mailboxesByScoutnetId.ContainsKey([string]$scoutnetId))
                    {
                        $recipients += $mailboxesByScoutnetId[[string]$scoutnetId]
                    }
                }
            }
        }
    }
    $unvalidatedRecipients = @($recipients | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Sort-Object -Unique)
    $recipients = @(
        foreach ($recipient in $unvalidatedRecipients)
        {
            if (-not $mailboxesByAddress.ContainsKey([string]$recipient))
            {
                Write-SNSLog -Level 'Error' 'Mandatory moment report recipient validation failed. Every recipient must be a Microsoft 365 user mailbox in this tenant.'
                throw 'Mandatory moment report recipients must resolve to Microsoft 365 user mailboxes in this tenant.'
            }
            $mailboxesByAddress[[string]$recipient]
        }
    ) | Sort-Object -Unique
    if ($recipients.Count -eq 0)
    {
        Write-SNSLog -Level 'Error' 'Mandatory moment report not sent because no recipients are configured.'
        return $false
    }
    if ([string]::IsNullOrWhiteSpace($Configuration.EmailFromAddress))
    {
        throw 'EmailFromAddress must be configured to send the mandatory moment report.'
    }

    if ($null -eq $Memberlist)
    {
        $Memberlist = Get-SNSApiGroupMemberlist -Credential $Configuration.CredentialMemberlist
    }

    $html = ConvertTo-SNSMandatoryMomentReportHtml `
        -Memberlist $Memberlist `
        -MinimumAge $Configuration.MandatoryMomentMinimumAge `
        -ValidityYears $Configuration.MandatoryMomentValidityYears `
        -DaysBefore $Configuration.MandatoryMomentDaysBefore `
        -CourseDescription $Configuration.MandatoryMomentCourseDescription `
        -PoliceCheckDescription $Configuration.MandatoryMomentPoliceCheckDescription `
        -ExcludedRoles $Configuration.MandatoryMomentExcludedRoles `
        -CourseExemptMembers $Configuration.MandatoryMomentCourseExemptMembers `
        -PoliceCheckExemptMembers $Configuration.MandatoryMomentPoliceCheckExemptMembers `
        -AsOfDate $AsOfDate

    $params = @{
        Message = @{
            Subject = 'Rapport: obligatoriska moment'
            Body = @{
                ContentType = 'HTML'
                Content = $html
            }
            ToRecipients = @(
                foreach ($recipient in $recipients)
                {
                    @{
                        EmailAddress = @{
                            Address = $recipient
                        }
                    }
                }
            )
        }
        SaveToSentItems = 'false'
    }

    Send-MgUserMail -UserId $Configuration.EmailFromAddress -BodyParameter $params -ErrorAction Stop | Out-Null
    Write-SNSLog "Mandatory moment report sent to $($recipients -join ', ')."
    return $true
}
