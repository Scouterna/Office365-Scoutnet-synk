---
name: Embedded and M365 Agent Rules
alwaysApply: true
---

# General Execution Rules
- Before editing files, inspect `platformio.ini` (for C/C++) or existing `.psd1`/`.psm1` files (for PowerShell).
- Make focused, minimal edits and explain what changed.

# PlatformIO / ESP32 Workflow
- After modifying C/C++ files or `platformio.ini`, run `pio run` in the terminal to verify compilation.
- If `pio run` fails, read the compiler error, fix the code, and re-run `pio run` until it compiles cleanly.
- Never run `pio run -t upload` without asking for confirmation first.

# PowerShell / Microsoft 365 Workflow
- Always run `Invoke-ScriptAnalyzer` (if installed) on modified `.ps1` or `.psm1` files to catch syntax or best-practice issues.
- NEVER execute scripts that modify, create, or delete live Microsoft 365 tenant objects (`New-Mg*`, `Set-Mg*`, `Remove-Mg*`, `Set-Mailbox`, etc.) without explicit user approval or `-WhatIf`.
- Test all changes so the pass unit test. Unit tests is run by `Pester`.