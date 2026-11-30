function Get-SNSRoleEntry
{
    <#
    .SYNOPSIS
        Extracts role names and IDs from nested Scoutnet role data.

    .DESCRIPTION
        Recursively traverses dictionaries, collections, and objects in Scoutnet role data.
        For each role_name entry, returns its name and the containing dictionary key as its ID.

    .PARAMETER RoleData
        Nested role data to inspect. May be null.

    .OUTPUTS
        System.Management.Automation.PSCustomObject. Each result has Name and Id properties.

    .EXAMPLE
        Get-SNSRoleEntry -RoleData $member.roles.value.group
    #>
    param (
        [Parameter()]
        $RoleData
    )

    if ($null -eq $RoleData)
    {
        return
    }

    if ($RoleData -is [System.Collections.IDictionary])
    {
        $roleName = Get-SNMicrosoft365Value -Object $RoleData -Name 'role_name'
        if (-not [string]::IsNullOrWhiteSpace([string]$roleName))
        {
            [PSCustomObject]@{
                Name = [string]$roleName
                Id = ''
            }
            return
        }

        foreach ($entry in $RoleData.GetEnumerator())
        {
            foreach ($roleEntry in @(Get-SNSRoleEntry -RoleData $entry.Value))
            {
                # The dictionary key directly containing role_name is the Scoutnet role ID.
                if ([string]::IsNullOrWhiteSpace([string]$roleEntry.Id))
                {
                    $roleEntry.Id = [string]$entry.Key
                }
                Write-Output $roleEntry
            }
        }
    }
    elseif ($RoleData -is [System.Collections.IEnumerable] -and $RoleData -isnot [string])
    {
        foreach ($value in $RoleData)
        {
            Get-SNSRoleEntry -RoleData $value
        }
    }
    elseif ($RoleData -isnot [string] -and $RoleData -isnot [ValueType])
    {
        foreach ($property in $RoleData.PSObject.Properties)
        {
            Get-SNSRoleEntry -RoleData $property.Value
        }
    }
}

function ConvertTo-SNSRoleHtml
{
    <#
    .SYNOPSIS
        Creates an HTML overview of Scoutnet roles, IDs, departments, and members.

    .DESCRIPTION
        Retrieves the Scoutnet member list using the configured credentials and builds an
        HTML fragment with separate tables for scout association-level and department-level
        roles. The tables include role IDs; department-level rows also include department
        names and IDs. Member names are listed for each role.

    .PARAMETER Configuration
        Configuration containing the Scoutnet member-list credentials. If omitted, the
        current module configuration is used.

    .OUTPUTS
        System.String. An HTML fragment containing role tables, role IDs, department names
        and IDs, and member names.

    .EXAMPLE
        $roleHtml = ConvertTo-SNSRoleHtml -Configuration $conf
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param (
        [Parameter()]
        $Configuration
    )

    if ($Configuration)
    {
        $Script:SNSConf = $Configuration
    }

    if (-not $Script:SNSConf)
    {
        throw 'No configuration specified. Please provide a configuration!'
    }

    $memberlist = Get-SNSApiGroupMemberlist -Credential $Script:SNSConf.CredentialMemberlist
    if ($null -eq $memberlist -or $null -eq $memberlist.data)
    {
        throw 'No data returned from Scoutnet.'
    }

    if ($memberlist.data -isnot [System.Collections.IDictionary])
    {
        throw "The member list does not contain the expected 'data' dictionary."
    }

    # Troop role keys are unit IDs; this lookup lets the report show readable unit names.
    $unitNamesById = @{}
    foreach ($member in $memberlist.data.Values)
    {
        $unit = Get-SNMicrosoft365Value -Object $member -Name 'unit'
        $unitId = [string](Get-SNMicrosoft365Value -Object $unit -Name 'raw_value')
        $unitName = [string](Get-SNMicrosoft365Value -Object $unit -Name 'value')
        if (-not [string]::IsNullOrWhiteSpace($unitId) -and -not [string]::IsNullOrWhiteSpace($unitName))
        {
            $unitNamesById[$unitId] = $unitName
        }
    }

    $groupRoles = @{}
    $groupRoleIds = @{}
    $troopRoles = @{}
    $troopRoleIds = @{}
    $troopDepartmentIds = @{}

    # Aggregate across members first so each role/departments row can list unique members.
    foreach ($memberEntry in $memberlist.data.GetEnumerator())
    {
        $member = $memberEntry.Value
        $firstNameData = Get-SNMicrosoft365Value -Object $member -Name 'first_name'
        $lastNameData = Get-SNMicrosoft365Value -Object $member -Name 'last_name'
        $firstName = [string](Get-SNMicrosoft365Value -Object $firstNameData -Name 'value')
        $lastName = [string](Get-SNMicrosoft365Value -Object $lastNameData -Name 'value')
        if ([string]::IsNullOrWhiteSpace($firstName) -and $firstNameData -is [string])
        {
            $firstName = $firstNameData
        }
        if ([string]::IsNullOrWhiteSpace($lastName) -and $lastNameData -is [string])
        {
            $lastName = $lastNameData
        }
        $memberName = "$firstName $lastName".Trim()
        if ([string]::IsNullOrWhiteSpace($memberName))
        {
            $memberName = [string]$memberEntry.Key
        }

        $roles = Get-SNMicrosoft365Value -Object $member -Name 'roles'
        $roleValues = Get-SNMicrosoft365Value -Object $roles -Name 'value'
        $groupRoleData = Get-SNMicrosoft365Value -Object $roleValues -Name 'group'
        foreach ($roleEntry in @(Get-SNSRoleEntry -RoleData $groupRoleData))
        {
            $roleName = [string]$roleEntry.Name
            $roleId = [string]$roleEntry.Id
            if (-not $groupRoles.ContainsKey($roleName))
            {
                $groupRoles[$roleName] = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            }
            if (-not $groupRoleIds.ContainsKey($roleName))
            {
                $groupRoleIds[$roleName] = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            }
            if (-not [string]::IsNullOrWhiteSpace($roleId))
            {
                [void]$groupRoleIds[$roleName].Add($roleId)
            }
            [void]$groupRoles[$roleName].Add($memberName)
        }

        $troopRoleData = Get-SNMicrosoft365Value -Object $roleValues -Name 'troop'
        if ($troopRoleData -is [System.Collections.IDictionary])
        {
            # Keep each troop's role subtree paired with its unit ID for the department lookup.
            $troopItems = $troopRoleData.GetEnumerator()
        }
        else
        {
            $troopItems = @()
        }
        foreach ($troopItem in $troopItems)
        {
            $troopId = [string]$troopItem.Key
            $department = [string]$unitNamesById[$troopId]
            if ([string]::IsNullOrWhiteSpace($department))
            {
                $department = $troopId
            }
            if (-not $troopDepartmentIds.ContainsKey($department))
            {
                $troopDepartmentIds[$department] = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            }
            if (-not [string]::IsNullOrWhiteSpace($troopId))
            {
                [void]$troopDepartmentIds[$department].Add($troopId)
            }

            foreach ($roleEntry in @(Get-SNSRoleEntry -RoleData $troopItem.Value))
            {
                $roleName = [string]$roleEntry.Name
                $roleId = [string]$roleEntry.Id
                if (-not $troopRoles.ContainsKey($roleName))
                {
                    $troopRoles[$roleName] = @{}
                }
                if (-not $troopRoleIds.ContainsKey($roleName))
                {
                    $troopRoleIds[$roleName] = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                }
                if (-not [string]::IsNullOrWhiteSpace($roleId))
                {
                    [void]$troopRoleIds[$roleName].Add($roleId)
                }
                if (-not $troopRoles[$roleName].ContainsKey($department))
                {
                    $troopRoles[$roleName][$department] = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                }
                [void]$troopRoles[$roleName][$department].Add($memberName)
            }
        }
    }

    $html = [System.Text.StringBuilder]::new()
    $headerStyle = 'background-color:#1F4E78;color:#FFFFFF;border:1px solid #163A5A;padding:6px;text-align:left'
    $cellStyle = 'border:1px solid #7F8C8D;padding:6px;vertical-align:top'
    $rowColors = @('#FFFFFF', '#EAF2F8')
    [void]$html.AppendLine('<div class="scoutnet-roles">')
    [void]$html.AppendLine('<h3>Roller på scoutkårsnivå</h3>')
    if ($groupRoles.Count -eq 0)
    {
        [void]$html.AppendLine('<p>Inga roller hittades.</p>')
    }
    else
    {
        [void]$html.AppendLine('<table border="1" cellpadding="0" cellspacing="0" style="border-collapse:collapse;width:100%;border:1px solid #7F8C8D"><thead><tr>')
        foreach ($heading in @('Roll', 'Roll-ID', 'Anv&auml;ndare'))
        {
            [void]$html.Append('<th style="')
            [void]$html.Append($headerStyle)
            [void]$html.Append('">')
            [void]$html.Append($heading)
            [void]$html.Append('</th>')
        }
        [void]$html.AppendLine('</tr></thead><tbody>')
        $rowIndex = 0
        foreach ($roleName in @($groupRoles.Keys | Sort-Object))
        {
            # Alternating row colors improve readability in long email tables.
            $rowStyle = "background-color:$($rowColors[$rowIndex % $rowColors.Count])"
            [void]$html.Append('<tr style="')
            [void]$html.Append($rowStyle)
            [void]$html.Append('"><td style="')
            [void]$html.Append($cellStyle)
            [void]$html.Append('">')
            # Encode Scoutnet-provided values before inserting them into HTML.
            [void]$html.Append([System.Net.WebUtility]::HtmlEncode($roleName))
            [void]$html.Append('</td><td style="')
            [void]$html.Append($cellStyle)
            [void]$html.Append('">')
            $roleIdText = ($groupRoleIds[$roleName] | Sort-Object) -join ', '
            [void]$html.Append([System.Net.WebUtility]::HtmlEncode($roleIdText))
            [void]$html.Append('</td><td style="')
            [void]$html.Append($cellStyle)
            [void]$html.Append('">')
            $memberIndex = 0
            foreach ($memberName in @($groupRoles[$roleName] | Sort-Object))
            {
                if ($memberIndex -gt 0)
                {
                    [void]$html.Append('<br>')
                }
                [void]$html.Append([System.Net.WebUtility]::HtmlEncode($memberName))
                $memberIndex++
            }
            [void]$html.AppendLine('</td></tr>')
            $rowIndex++
        }
        [void]$html.AppendLine('</tbody></table>')
    }

    [void]$html.AppendLine('<h3>Roller på avdelningsnivå</h3>')
    if ($troopRoles.Count -eq 0)
    {
        [void]$html.AppendLine('<p>Inga roller hittades.</p>')
    }
    else
    {
        [void]$html.AppendLine('<table border="1" cellpadding="0" cellspacing="0" style="border-collapse:collapse;width:100%;border:1px solid #7F8C8D"><thead><tr>')
        foreach ($heading in @('Roll', 'Roll-ID', 'Avdelning', 'Avdelnings-ID', 'Anv&auml;ndare'))
        {
            [void]$html.Append('<th style="')
            [void]$html.Append($headerStyle)
            [void]$html.Append('">')
            [void]$html.Append($heading)
            [void]$html.Append('</th>')
        }
        [void]$html.AppendLine('</tr></thead><tbody>')
        $rowIndex = 0
        # Build a stable department-first order, then list each department's roles by name.
        $departments = @($troopRoles.Values | ForEach-Object { $_.Keys } | Sort-Object -Unique)
        foreach ($department in $departments)
        {
            foreach ($roleName in @($troopRoles.Keys | Sort-Object))
            {
                if (-not $troopRoles[$roleName].ContainsKey($department))
                {
                    continue
                }

                $rowStyle = "background-color:$($rowColors[$rowIndex % $rowColors.Count])"
                [void]$html.Append('<tr style="')
                [void]$html.Append($rowStyle)
                [void]$html.Append('"><td style="')
                [void]$html.Append($cellStyle)
                [void]$html.Append('">')
                [void]$html.Append([System.Net.WebUtility]::HtmlEncode($roleName))
                [void]$html.Append('</td><td style="')
                [void]$html.Append($cellStyle)
                [void]$html.Append('">')
                $roleIdText = ($troopRoleIds[$roleName] | Sort-Object) -join ', '
                [void]$html.Append([System.Net.WebUtility]::HtmlEncode($roleIdText))
                [void]$html.Append('</td><td style="')
                [void]$html.Append($cellStyle)
                [void]$html.Append('">')
                [void]$html.Append([System.Net.WebUtility]::HtmlEncode($department))
                [void]$html.Append('</td><td style="')
                [void]$html.Append($cellStyle)
                [void]$html.Append('">')
                $departmentIdText = ($troopDepartmentIds[$department] | Sort-Object) -join ', '
                [void]$html.Append([System.Net.WebUtility]::HtmlEncode($departmentIdText))
                [void]$html.Append('</td><td style="')
                [void]$html.Append($cellStyle)
                [void]$html.Append('">')
                $memberIndex = 0
                foreach ($memberName in @($troopRoles[$roleName][$department] | Sort-Object))
                {
                    if ($memberIndex -gt 0)
                    {
                        [void]$html.Append('<br>')
                    }
                    [void]$html.Append([System.Net.WebUtility]::HtmlEncode($memberName))
                    $memberIndex++
                }
                [void]$html.AppendLine('</td></tr>')
                $rowIndex++
            }
        }
        [void]$html.AppendLine('</tbody></table>')
    }
    [void]$html.AppendLine('</div>')
    return $html.ToString()
}
