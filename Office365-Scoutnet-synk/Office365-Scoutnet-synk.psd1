#
# Module manifest for module 'Office365-Scoutnet-synk'
#

@{

# Script module or binary module file associated with this manifest.
RootModule = 'Office365-Scoutnet-synk.psm1'

# Version number of this module.
ModuleVersion = '3.3.1'

# Supported PSEditions
# CompatiblePSEditions = @()

# ID used to uniquely identify this module
GUID = '41b4ce61-ef8a-404a-8989-73c1eb3e5e02'

# Author of this module
Author = 'Karl Thorén <karl.thoren@scouterna.se>'

# Company or vendor of this module
CompanyName = 'Scouterna'

# Copyright statement for this module
Copyright = 'c 2019 All rights reserved.'

# Description of the functionality provided by this module
Description = @'
Funktioner för att synkronisera Scoutnet med Microsoft 365.

För mer information, se dokumentationen: https://github.com/Scouterna/Office365-Scoutnet-synk/wiki

Uppgradering från tidigare versioner: https://github.com/Scouterna/Office365-Scoutnet-synk/wiki/Ny-version
'@

# Minimum version of the Windows PowerShell engine required by this module
PowerShellVersion = '7.6'

# Name of the Windows PowerShell host required by this module
# PowerShellHostName = ''

# Minimum version of the Windows PowerShell host required by this module
# PowerShellHostVersion = ''

# Minimum version of Microsoft .NET Framework required by this module. This prerequisite is valid for the PowerShell Desktop edition only.
# DotNetFrameworkVersion = ''

# Minimum version of the common language runtime (CLR) required by this module. This prerequisite is valid for the PowerShell Desktop edition only.
# CLRVersion = ''

# Processor architecture (None, X86, Amd64) required by this module
# ProcessorArchitecture = ''

# Modules that must be imported into the global environment prior to importing this module
RequiredModules = @(@{ModuleName='Microsoft.Graph.Authentication';
                        RequiredVersion="2.41.2"; },
                    @{ModuleName='Microsoft.Graph.Users';
                        RequiredVersion="2.41.2"; },
                    @{ModuleName='Microsoft.Graph.Users.Actions';
                        RequiredVersion="2.41.2"; },
                    @{ModuleName='Microsoft.Graph.Groups';
                        RequiredVersion="2.41.2"; },
                    @{ModuleName='Microsoft.Graph.Teams';
                        RequiredVersion="2.41.2"; },
                    @{ModuleName='Microsoft.Graph.Identity.DirectoryManagement';
                        RequiredVersion="2.41.2"; },
                    @{ModuleName='ExchangeOnlineManagement';
                        RequiredVersion="3.10.1"; })

# Assemblies that must be loaded prior to importing this module
# RequiredAssemblies = @()

# Script files (.ps1) that are run in the caller's environment prior to importing this module.
# ScriptsToProcess = @()

# Type files (.ps1xml) to be loaded when importing this module
# TypesToProcess = @()

# Format files (.ps1xml) to be loaded when importing this module
# FormatsToProcess = @()

# Modules to import as nested modules of the module specified in RootModule/ModuleToProcess
# NestedModules = @()

# Functions to export from this module, for best performance, do not use wildcards and do not delete the entry, use an empty array if there are no functions to export.
FunctionsToExport = @(
    'Write-SNSLog',
    'Get-SNSRunSummary',
    'New-SNSLogEmailBodyParameter',
    'SNSUpdateExchangeDistributionGroups',
    'Send-SNSMandatoryMomentReport',
    'Send-SNSMandatoryMomentReminder',
    'Invoke-SNSMandatoryMomentReportAndReminder',
    'Update-SNMicrosoft365Group',
    'ConvertTo-SNSRoleHtml',
    'Update-SNSharedMailbox',
    'Invoke-SNSUppdateOffice365User',
    'New-SNSConfiguration',
    'Set-SNSConfiguration',
    'Connect-SnSOffice365',
    'Disconnect-SnSOffice365'
)

# Cmdlets to export from this module, for best performance, do not use wildcards and do not delete the entry, use an empty array if there are no cmdlets to export.
CmdletsToExport = @()

# Variables to export from this module
VariablesToExport = @()

# Aliases to export from this module, for best performance, do not use wildcards and do not delete the entry, use an empty array if there are no aliases to export.
AliasesToExport = @()

# DSC resources to export from this module
# DscResourcesToExport = @()

# List of all modules packaged with this module
# ModuleList = @()

# List of all files packaged with this module
# FileList = @()

# Private data to pass to the module specified in RootModule/ModuleToProcess. This may also contain a PSData hashtable with additional module metadata used by PowerShell.
PrivateData = @{

    PSData = @{

        #Prerelease = "rc1"

        # Tags applied to this module. These help with module discovery in online galleries.
        Tags = @('scoutnet',
                 'scouternasetjanster',
                 'scouterna')

        # A URL to the license for this module.
        LicenseUri = 'https://github.com/Scouterna/Office365-Scoutnet-synk/blob/master/LICENSE'

        # A URL to the main website for this project.
        ProjectUri = 'https://github.com/Scouterna/Office365-Scoutnet-synk'

        # A URL to an icon representing this module.
        # IconUri = ''

        # ReleaseNotes of this module
        ReleaseNotes = @'
Uppgradering från tidigare versioner: https://github.com/Scouterna/Office365-Scoutnet-synk/wiki/Ny-version

## 3.3.1
### Bugfixar och förbättringar
- Releaseflödet skapar nu changelog från Conventional Commits och publicerar GitHub-releaser kompatibla med immutabla releaser.

## 3.3.0
### Nya funktioner
- Ny funktion New-SNSLogEmailBodyParameter skapar en redigerbar HTML-bodyparameter för loggmejl med färgmarkering av varningar och fel.
- New-SNSLogEmailBodyParameter kan även lägga till en tabell över Scoutnet-roller och medlemmar efter loggen.
- Ny inställning team_owners_role väljer ytterligare ägare till Teams från medlemmar med angivna Scoutnet-roller. Stöds för grupper med source troop_roles eller group_roles.
- Ny inställning MandatoryMomentReportRecipientsRole lägger till rapportmottagare utifrån Scoutnet-roller. Både dessa och manuellt angivna mottagare valideras mot användarbrevlådor i Microsoft 365 och skickas till deras primära e-postadresser.

## 3.2.1
### Bugfixar och förbättringar
- Uppdaterad Get-RandomPassword så att den genererar starkare lösenord med fler tecken. Lösenordet som genereras är nu 20 tecken långt och innehåller minst 1 gemen, 1 versal, 1 siffra och 1 specialtecken.
  Tidigare version genererade lösenord som inte alltid uppfyllde Microsofts krav på lösenordskomplexitet.

## 3.2.0
### Nya funktioner
- Ny inställning IncludeNicknameInDisplayName (standard av). När den är på visas smeknamnet från Scoutnet i visningsnamnet som "Förnamn (smeknamn) Efternamn", både för nya och befintliga konton. Se https://github.com/Scouterna/Office365-Scoutnet-synk/wiki/Manual-Konfiguration
- Ny funktion Update-SNSharedMailbox för delade mailboxar. Skapar delade mailboxar och synkar Full Access och Skicka som (Send As) utifrån maillistor och roller i Scoutnet. Se https://github.com/Scouterna/Office365-Scoutnet-synk/wiki/Manual-Delade-mailboxar
- Ny funktion Send-SNSMandatoryMomentReminder skickar påminnelser till ledare som behöver göra eller förnya Trygga möten eller registerutdrag. Se https://github.com/Scouterna/Office365-Scoutnet-synk/wiki/Manual-Obligatoriska-moment
- Ny funktion Invoke-SNSMandatoryMomentReportAndReminder kör rapport och påminnelser med gemensamt kördatum. Anropet kan begränsas till rapport eller påminnelser.
- Update-SNMicrosoft365Group och Update-SNSharedMailbox: keep_members lägger nu till extra medlemmar utan Scoutnet-koppling och skyddar dem från borttagning. source är valfritt när keep_members anges. Se https://github.com/Scouterna/Office365-Scoutnet-synk/wiki/Manual-Microsoft-365-grupper
- Distributionsgrupper har nya inställningar: send_as, require_moderation, moderators, bypass_moderation, moderation_notification, member_join_restriction och member_depart_restriction. Se https://github.com/Scouterna/Office365-Scoutnet-synk/wiki/Manual-Distributionsgrupper

### Bugfixar och förbättringar
- Inga buggar rapporterade.

För fullständig lista över ändringar, se https://github.com/Scouterna/Office365-Scoutnet-synk/releases
'@

    } # End of PSData hashtable

} # End of PrivateData hashtable

# HelpInfo URI of this module
# HelpInfoURI = ''

# Default prefix for commands exported from this module. Override the default prefix using Import-Module -Prefix.
# DefaultCommandPrefix = ''

}
