# Codex instructions

These instructions apply to work in this repository. Follow them together with the user's request and any higher-priority instructions. The corresponding GitHub Copilot guidance is in `.github/copilot-instructions.md`.

## Project overview

Office365-Scoutnet-synk (v3.2.0) is a PowerShell 7.6+ module that synchronizes Scoutnet members, leader roles, and mailing lists with Microsoft 365 user accounts, distribution lists, Microsoft 365 groups, Teams, and shared mailboxes. It also sends compliance reports and reminders for mandatory requirements (*Trygga möten* and *registerutdrag*). Scripts run locally and as Azure Automation runbooks using Managed Identity.

## Runtime and dependencies

- Require PowerShell 7.6. Do not introduce Windows PowerShell 5.1 syntax or legacy MSOnline/AzureAD cmdlets.
- Keep exact module dependency versions aligned with the module manifest:
  - Microsoft.Graph.Authentication 2.41.2
  - Microsoft.Graph.Users 2.41.2
  - Microsoft.Graph.Users.Actions 2.41.2
  - Microsoft.Graph.Groups 2.41.2
  - Microsoft.Graph.Teams 2.41.2
  - Microsoft.Graph.Identity.DirectoryManagement 2.41.2
  - ExchangeOnlineManagement 3.10.1
- `Connect-SnSOffice365` uses an explicit Exchange Online command allowlist (`$conf.commandNames`). Add every newly used Exchange Online cmdlet to that list so it is available in Managed Identity sessions in Azure Automation.

## Module architecture and behavior

- The public API currently exports 13 functions. Do not export internal helpers or `$SNSConf`:
  - Configuration and authentication: `New-SNSConfiguration`, `Set-SNSConfiguration`, `Connect-SnSOffice365`, `Disconnect-SnSOffice365`
  - Synchronization: `Invoke-SNSUppdateOffice365User`, `SNSUpdateExchangeDistributionGroups`, `Update-SNMicrosoft365Group`, `Update-SNSharedMailbox`
  - Mandatory moments: `Send-SNSMandatoryMomentReport`, `Send-SNSMandatoryMomentReminder`, `Invoke-SNSMandatoryMomentReportAndReminder`
  - Logging and summary: `Write-SNSLog`, `Get-SNSRunSummary`
- Validate all rule hashtables (`MailListSettings`, `Microsoft365GroupSettings`, and `SharedMailboxSettings`) before fetching external data or changing Microsoft 365 state. Invalid settings should fail fast with no side effects.
- Link Scoutnet members to Microsoft 365 accounts using the Scoutnet member ID stored in `CustomAttribute1`.

## PowerShell quality rules

All `.ps1`, `.psm1`, and `.psd1` files must satisfy the enforced rules in `PSScriptAnalyzerSettings.psd1`. CI treats lint warnings as errors. In particular:

1. Do not assign default values to `[switch]` parameters.
2. Do not leave trailing spaces after a line-continuation backtick.
3. Preserve all required fields when editing `Office365-Scoutnet-synk.psd1`.
4. Do not use reserved characters in function names.
5. Do not define parameters that collide with PowerShell common parameters such as `Verbose`, `Debug`, `ErrorAction`, `WhatIf`, or `Confirm`.
6. Functions declaring `SupportsShouldProcess` must call `$PSCmdlet.ShouldProcess(...)` before changes. Functions calling `ShouldProcess` must declare `SupportsShouldProcess`.
7. Use approved PowerShell verbs for new functions.
8. Use full cmdlet and parameter names; do not use aliases such as `%`, `?`, `select`, `gci`, `cd`, or `rm`.
9. Do not leave unused local variables.
10. Remove trailing spaces and tabs from every line.

Additional standards:

- Core code under `Office365-Scoutnet-synk/` must run unattended both in Azure Automation with Managed Identity and locally. Do not use `Read-Host` or assume an interactive session inside the module.
- Preserve arrays when returning collections; avoid accidental enumeration/unwrapping (for example, use `Write-Output -NoEnumerate` or unary comma where appropriate).
- Use `Write-SNSLog` for operational logging. Wrap external Scoutnet REST, Microsoft Graph, and Exchange Online calls in `try`/`catch` with `-ErrorAction Stop`.
- Never log secrets, access tokens, or sensitive personal data.

## Tests and privacy

- Pester tests live in `tests/`. For new features and bug fixes, use Pester and mock Scoutnet, Graph, and Exchange Online calls when testing is requested or authorized by the active task instructions.
- Unit tests must run with the installed PowerShell 7.x executable (`pwsh`) and a compatible Pester version. Do not rely on Windows PowerShell 5.1 or Pester 3.x; keep test scripts runnable under the repository's required PowerShell 7.6+ runtime.
- Never commit real Scoutnet member data, personal identity numbers, email addresses, or tenant IDs. Sanitize downloaded JSON test fixtures with `anonymize_json.py`.

## Documentation and language

- Write user-facing documentation, wiki manuals, release notes in `Office365-Scoutnet-synk.psd1`, and default email templates in Swedish.
- Follow `.markdownlint.json` for Markdown changes.
- Swedish user documentation is in the sibling `Office365-Scoutnet-synk.wiki` directory. When changing a configuration setting, exported function, parameter, or behavior, update the relevant wiki pages:
  - `Home.md`, `_Sidebar.md`, and `Manual.md`: wiki entry points and navigation
  - `Manual-Konfiguration.md`: configuration and authentication functions and global `$conf` settings
  - `Manual-Användarkonton.md`: user account synchronization
  - `Manual-Distributionsgrupper.md`: distribution lists and `$conf.MailListSettings`
  - `Manual-Microsoft-365-grupper.md`: Microsoft 365 groups, security groups, Teams, and `$conf.Microsoft365GroupSettings`
  - `Manual-Delade-mailboxar.md`: shared mailboxes and `$conf.SharedMailboxSettings`
  - `Manual-Obligatoriska-moment.md`: mandatory moment reports and reminders
  - `Manual-Körningssammanfattning.md`: run summary output
  - `Microsoft-Azure-Runbook.md` and `Körning-på-dator.md`: Azure Automation and local execution
  - `Ny-version.md`: upgrade instructions and version requirements
  - `Test.md`, `Automatiserade-tester.md`, and `Anonymisera-nedladdade-JSON-filer.md`: WhatIf testing, Pester, and JSON anonymization
  - `Teknik.md` and `Support.md`: technical information and support
- Read only the wiki pages relevant to the change; do not load every wiki page at once. `Funktionsreferens` is generated and published to GitHub Pages; it is not stored in the wiki repository.
- When creating or editing GitHub issues with `gh issue create` or `gh issue edit`, follow the structure of existing issues such as #78. Write issue content in Swedish, with useful headings, implementation details, code examples, expected capabilities, and technical references.

## Git commits

- Write commit messages in Swedish and follow the [Conventional Commits](https://www.conventionalcommits.org/) format: `<type>[optional scope]: <beskrivning på svenska>`.
- Use a standard type such as `feat`, `fix`, `docs`, `test`, `refactor`, `build`, `ci`, `chore`, or `perf`. Keep the type token in its standard form; write the scope, description, body, and footers in Swedish.
- Sign every commit with `git commit -S`. Use the automatically configured signing key; do not create unsigned commits.
