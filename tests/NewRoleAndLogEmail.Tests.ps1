BeforeAll {
    $modulePath = Join-Path $PSScriptRoot '..\Office365-Scoutnet-synk\Office365-Scoutnet-synk.psm1'
    Import-Module $modulePath -Force -ErrorAction Stop
}

AfterAll {
    Remove-Module Office365-Scoutnet-synk -ErrorAction SilentlyContinue
}

Describe 'ConvertTo-SNSRoleHtml' {
    It 'groups members by role and sorts troop rows by department then role' {
        InModuleScope Office365-Scoutnet-synk {
            $configuration = [pscustomobject]@{
                CredentialMemberlist = [pscredential]::new(
                    'test',
                    (ConvertTo-SecureString 'test' -AsPlainText -Force)
                )
                LogFilePath = 'unused.log'
            }
            $memberlist = @{
                data = [ordered]@{
                    'member-1' = @{
                        first_name = @{ value = 'Alice' }
                        last_name = @{ value = 'Able' }
                        unit = @{ raw_value = '2'; value = 'Beta' }
                        roles = @{
                            value = @{
                                group = @{
                                    '1' = @{ role_name = 'Kassor' }
                                    '2' = @{ role_name = 'Ledare' }
                                }
                                troop = @{
                                    '2' = @{
                                        '1' = @{ role_name = 'Ledare' }
                                        '2' = @{ role_name = 'Admin' }
                                    }
                                }
                            }
                        }
                    }
                    'member-2' = @{
                        first_name = @{ value = 'Bob' }
                        last_name = @{ value = 'Baker' }
                        unit = @{ raw_value = '1'; value = 'Alpha' }
                        roles = @{
                            value = @{
                                group = @{ '1' = @{ role_name = 'Kassor' } }
                                troop = @{
                                    '1' = @{ '1' = @{ role_name = 'Admin' } }
                                }
                            }
                        }
                    }
                }
            }
            Mock Get-SNSApiGroupMemberlist { $memberlist }

            $html = ConvertTo-SNSRoleHtml -Configuration $configuration

            $html | Should -Match 'Roller på scoutkårsnivå'
            $html | Should -Match 'Roller på avdelningsnivå'
            $html | Should -Match 'Roll-ID'
            $html | Should -Match 'Avdelnings-ID'
            $html | Should -Match 'Ledare</td><td[^>]*>2'
            $html | Should -Match 'Beta</td><td[^>]*>2'
            $html | Should -Match 'Alice Able<br>Bob Baker|Bob Baker<br>Alice Able'
            ([regex]::Matches($html, '<tr style="background-color:').Count) | Should -Be 5
            $decodedHtml = [System.Net.WebUtility]::HtmlDecode($html)
            $troopRows = [regex]::Matches(
                $decodedHtml,
                '<tr style="background-color:[^"]+"><td[^>]*>([^<]*)</td><td[^>]*>([^<]*)</td><td[^>]*>([^<]*)</td><td[^>]*>([^<]*)</td><td[^>]*>([^<]*)</td></tr>'
            )
            $troopSortOrder = @($troopRows | ForEach-Object { "$($_.Groups[3].Value)|$($_.Groups[1].Value)" })
            ($troopSortOrder -join ',') | Should -Be 'Alpha|Admin,Beta|Admin,Beta|Ledare'
            $html | Should -Match 'border:1px solid #7F8C8D'
        }
    }
}

Describe 'New-SNSLogEmailBodyParameter' {
    BeforeEach {
        $script:logPath = Join-Path $TestDrive 'email.log'
        Set-Content -LiteralPath $script:logPath -Encoding utf8 -Value @(
            '2026-01-01 10:00:00 INFO: Started'
            '2026-01-01 10:00:01 WARNING: <warning>'
            '2026-01-01 10:00:02 ERROR: <error>'
        )
    }

    It 'returns editable Graph body parameters with summary and colored escaped log lines' {
        InModuleScope Office365-Scoutnet-synk -Parameters @{ LogPath = $script:logPath } {
            param($LogPath)
            $configuration = [pscustomobject]@{
                LogFilePath = $LogPath
                CredentialMemberlist = [pscredential]::new(
                    'test',
                    (ConvertTo-SecureString 'test' -AsPlainText -Force)
                )
            }

            $bodyParameter = New-SNSLogEmailBodyParameter -Configuration $configuration `
                -Subject 'Sync log' -ToRecipients @('admin@example.test', 'owner@example.test') `
                -IncludeRunSummary -WarningColor '#FFF2CC' -ErrorColor '#F4CCCC'

            $bodyParameter.Message.Subject | Should -Be 'Sync log'
            $bodyParameter.Message.Body.ContentType | Should -Be 'HTML'
            $bodyParameter.Message.ToRecipients.Count | Should -Be 2
            $bodyParameter.Message.ToRecipients[0].EmailAddress.Address | Should -Be 'admin@example.test'
            $bodyParameter.SaveToSentItems | Should -Be 'false'
            $content = $bodyParameter.Message.Body.Content
            $content.IndexOf('Sammanfattning') | Should -BeLessThan $content.IndexOf('Logg')
            $content | Should -Match 'background-color:#FFF2CC;color:#000000'
            $content | Should -Match 'background-color:#F4CCCC;color:#000000'
            $content | Should -Match '&lt;warning&gt;'
            $content | Should -Match '&lt;error&gt;'
            $content | Should -Not -Match '(?<!;)<warning>|(?<!;)<error>'
        }
    }

    It 'appends the Scoutnet role tables after the log when requested' {
        InModuleScope Office365-Scoutnet-synk -Parameters @{ LogPath = $script:logPath } {
            param($LogPath)
            $configuration = [pscustomobject]@{
                LogFilePath = $LogPath
                CredentialMemberlist = [pscredential]::new(
                    'test',
                    (ConvertTo-SecureString 'test' -AsPlainText -Force)
                )
            }
            $memberlist = @{
                data = @{
                    'member-1' = @{
                        first_name = @{ value = 'Casey' }
                        last_name = @{ value = 'Member' }
                        unit = @{ raw_value = 'unit-1'; value = 'Avdelning' }
                        roles = @{
                            value = @{
                                group = @{ '1' = @{ role_name = 'Kårroll' } }
                                troop = @{ 'unit-1' = @{ '2' = @{ role_name = 'Trupproll' } } }
                            }
                        }
                    }
                }
            }
            Mock Get-SNSApiGroupMemberlist { $memberlist }

            $bodyParameter = New-SNSLogEmailBodyParameter -Configuration $configuration `
                -Subject 'Sync log' -ToRecipients 'admin@example.test' -IncludeScoutnetRoles

            $content = [System.Net.WebUtility]::HtmlDecode($bodyParameter.Message.Body.Content)
            $logPosition = $content.IndexOf('<h2>Logg</h2>')
            $rolesPosition = $content.IndexOf('<h2>Scoutnet-roller</h2>')
            ($rolesPosition -gt $logPosition) | Should -BeTrue
            $content | Should -Match 'Kårroll'
            $content | Should -Match 'Trupproll'
            $content | Should -Match 'Casey Member'
            $content | Should -Match 'Avdelning'
        }
    }
}
