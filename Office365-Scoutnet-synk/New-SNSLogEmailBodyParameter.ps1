function New-SNSLogEmailBodyParameter
{
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute(
        'PSUseShouldProcessForStateChangingFunctions',
        '',
        Justification = 'Funktionen bygger och returnerar endast en bodyparameter; den ändrar inte systemtillstånd.'
    )]
    <#
    .SYNOPSIS
        Creates an editable HTML BodyParameter for sending a run log with Microsoft Graph.

    .DESCRIPTION
        Reads the configured log file, converts it to HTML and highlights warning and error
        lines. Optionally places Get-SNSRunSummary output before the full log.

    .PARAMETER Configuration
        Configuration to use. If omitted, the current module configuration is used.

    .PARAMETER Subject
        Subject for the email.

    .PARAMETER ToRecipients
        One or more recipient email addresses.

    .PARAMETER IncludeRunSummary
        Include the Get-SNSRunSummary text before the log.

    .PARAMETER IncludeScoutnetRoles
        Append the HTML role tables from ConvertTo-SNSRoleHtml after the log.

    .PARAMETER WarningColor
        CSS color for warning rows. Defaults to yellow.

    .PARAMETER ErrorColor
        CSS color for error rows. Defaults to red.

    .OUTPUTS
        System.Collections.Hashtable. Complete Microsoft Graph Send-MgUserMail BodyParameter.

    .EXAMPLE
        $bodyParameter = New-SNSLogEmailBodyParameter -Configuration $conf `
            -Subject $LogEmailSubject -ToRecipients $LogEmailToAddress -IncludeRunSummary
        $bodyParameter.Message.Body.Content = $bodyParameter.Message.Body.Content.Replace('old', 'new')
        Send-MgUserMail -UserId $LogEmailFromAddress -BodyParameter $bodyParameter
    #>
    [CmdletBinding()]
    [OutputType([hashtable])]
    param (
        [Parameter()]
        $Configuration,

        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Subject,

        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string[]]$ToRecipients,

        [Parameter()]
        [switch]$IncludeRunSummary,

        [Parameter()]
        [switch]$IncludeScoutnetRoles,

        [Parameter()]
        [ValidatePattern('^(#[0-9A-Fa-f]{3}([0-9A-Fa-f])?|#[0-9A-Fa-f]{6}([0-9A-Fa-f]{2})?|[A-Za-z]+)$')]
        [string]$WarningColor = 'yellow',

        [Parameter()]
        [ValidatePattern('^(#[0-9A-Fa-f]{3}([0-9A-Fa-f])?|#[0-9A-Fa-f]{6}([0-9A-Fa-f]{2})?|[A-Za-z]+)$')]
        [string]$ErrorColor = 'red'
    )

    if ($null -ne $Configuration)
    {
        $Script:SNSConf = $Configuration
    }
    if ($null -eq $Script:SNSConf)
    {
        throw 'No configuration specified. Please provide a configuration!'
    }
    if ([string]::IsNullOrWhiteSpace($Script:SNSConf.LogFilePath))
    {
        throw 'The configuration does not specify LogFilePath.'
    }

    $logContent = if (Test-Path -LiteralPath $Script:SNSConf.LogFilePath)
    {
        Get-Content -LiteralPath $Script:SNSConf.LogFilePath -Raw -Encoding UTF8 -ErrorAction Stop
    }
    else
    {
        ''
    }

    $html = [System.Text.StringBuilder]::new()
    [void]$html.AppendLine('<html><body>')
    if ($IncludeRunSummary)
    {
        $summary = Get-SNSRunSummary -Configuration $Script:SNSConf
        [void]$html.AppendLine('<h2>Sammanfattning</h2>')
        [void]$html.Append('<pre style="font-family:Consolas,monospace;white-space:pre-wrap">')
        [void]$html.Append([System.Net.WebUtility]::HtmlEncode($summary))
        [void]$html.AppendLine('</pre><hr>')
    }

    [void]$html.AppendLine('<h2>Logg</h2>')
    [void]$html.AppendLine('<pre style="font-family:Consolas,monospace;white-space:pre-wrap">')
    foreach ($line in [regex]::Split([string]$logContent, '\r?\n'))
    {
        $encodedLine = [System.Net.WebUtility]::HtmlEncode($line)
        if ($line -match '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2} WARNING:')
        {
            [void]$html.Append('<span style="background-color:')
            [void]$html.Append($WarningColor)
            [void]$html.Append(';color:#000000">')
            [void]$html.Append($encodedLine)
            [void]$html.Append('</span>')
        }
        elseif ($line -match '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2} ERROR:')
        {
            [void]$html.Append('<span style="background-color:')
            [void]$html.Append($ErrorColor)
            [void]$html.Append(';color:#000000">')
            [void]$html.Append($encodedLine)
            [void]$html.Append('</span>')
        }
        else
        {
            [void]$html.Append($encodedLine)
        }
        [void]$html.AppendLine()
    }
    [void]$html.AppendLine('</pre>')
    if ($IncludeScoutnetRoles)
    {
        [void]$html.AppendLine('<hr><h2>Scoutnet-roller</h2>')
        [void]$html.Append((ConvertTo-SNSRoleHtml -Configuration $Script:SNSConf))
    }
    [void]$html.AppendLine('</body></html>')

    $recipients = @(
        foreach ($address in $ToRecipients)
        {
            @{
                EmailAddress = @{
                    Address = $address
                }
            }
        }
    )

    return @{
        Message = @{
            Subject = $Subject
            Body = @{
                ContentType = 'HTML'
                Content = $html.ToString()
            }
            ToRecipients = $recipients
        }
        SaveToSentItems = 'false'
    }
}
