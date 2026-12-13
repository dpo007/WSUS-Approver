# WSUS Automatic Approval/Declination

## Status: intermediate implementation, not production ready

WSUS-Approver is being redesigned as WSUS-UpdateManager 2.0. **Do not deploy
this intermediate version to production.** It validates the new policy
configuration and can synchronize WSUS, but does not yet evaluate or change
updates. Policy-based declination is intended to be the default in the final
workflow; it is currently blocked because subscription, category, language and
lifecycle safeguards are incomplete. A run that reaches this gate returns
**exit code 50**, not success. Automatic approval, upgrade approval and
reevaluation are also unavailable; requesting them fails before synchronization.

The script manages update policy, not WSUS maintenance. It does not permanently
delete update metadata, remove content, perform database maintenance or run
cleanup tools. Declining an update does not guarantee immediate cleanup. Use
native WSUS cleanup or a complementary maintenance tool separately.

The original script was `wsus-approval.ps1` from
[hkbakke/wsus-helpers](https://github.com/hkbakke/wsus-helpers).

## Parameters

All switches default to false. None of the parameters triggers an interactive
mandatory-parameter prompt.

| Parameter | Default | Meaning |
| --- | --- | --- |
| `-WsusServer` | `localhost` | WSUS server name. |
| `-Port` | `8530` | WSUS port, from 1 through 65535. |
| `-UseSSL` | false | Connect using SSL. |
| `-AllowedCategories` | none | Required architecture permissions, with optional release-type permissions. |
| `-AllowedLanguages` | `en-us`, `en-gb` | Intended language permissions; filtering is not yet implemented. An explicitly empty array means all languages. |
| `-NoSync` | false | Do not start a new synchronization; wait for an existing one. |
| `-AutoApprove` | false | Request automatic approval; currently rejected as unavailable. |
| `-IncludeUpgrades` | false | Request upgrade approval; requires `-AutoApprove`, which is currently unavailable. |
| `-ReevaluateDeclined` | false | Request reevaluation of previously declined updates; currently rejected as unavailable. |

`AllowedCategories` must include at least one of `X64`, `X86`, `ARM64` or
`IA64`. `Preview` and `Beta` are optional independent release-type permissions:
neither authorizes an architecture, and when both release types apply both
permissions will be required. Production releases need no release-type
permission. These are **intended semantics**, not implemented filtering.

Categories are case-insensitive, trimmed and deduplicated. Empty or
whitespace-only entries and unsupported names are rejected, as are lists
containing only `Preview` and/or `Beta`. Languages are trimmed, normalized to
lowercase and deduplicated; empty or whitespace-only *entries* are rejected.
An explicitly empty **array**, `-AllowedLanguages @()`, means all languages.
Locale validation and language filtering are deferred to issue #8.

Configuration errors that reach the script body return code 20 before WSUS
connection, synchronization or update writes. For example, an invocation with
no arguments fails without prompting. Unrecognized or legacy arguments,
including `-DryRun`, `-WhatIf` and `-Confirm`, are rejected with code 20 before
WSUS calls; they are never silently ignored. PowerShell's own parameter-binding
errors, such as a non-numeric port, occur before the script body; they are not
logged or assigned a standardized exit code. The normalized configuration and
intended policy choices are logged.

### Examples

```powershell
# Starts a real synchronization if none is running, then exits 50 at the policy gate.
.\WSUS-Approver.ps1 -AllowedCategories X64

# Starts no new synchronization; still waits if another sync is in progress.
.\WSUS-Approver.ps1 -AllowedCategories X64, IA64 -NoSync

# Explicitly selects unrestricted languages; policy processing is still unavailable.
.\WSUS-Approver.ps1 -AllowedCategories X64, Beta -AllowedLanguages @() -NoSync
```

### Breaking changes and migration

- Replace the old `-DeclineX64`, `-DeclineX86`, `-DeclineARM64`,
  `-DeclineIA64`, `-DeclinePreview` and `-DeclineBeta` booleans with the
  positive `-AllowedCategories` list. Explicitly list each allowed
  architecture and any permitted release types.
- Replace `-RestrictToLanguages` with `-AllowedLanguages`; use an empty array
  for unrestricted languages.
- Replace `-Reset` with `-ReevaluateDeclined` only when restoration is
  implemented in issue #9. The new switch currently fails explicitly.
- `-DeclineOnly` is removed: policy declination is intended to be the default
  and `-AutoApprove` is opt-in. Neither update operation is enabled yet.
- `-DryRun` is removed. Native `-WhatIf` and `-Confirm` are **not implemented**
  until issue #4. There is currently no simulation mode. Synchronization is a
  real WSUS write, so use `-NoSync` to avoid starting it; the script still
  waits for an existing synchronization. Update mutations are entirely gated.
- `-IncludeUpgrades` now requires `-AutoApprove`; neither can currently run.

The script filename and repository branding remain unchanged during this work.

## Synchronization

By default, the script starts synchronization only when WSUS reports it is
idle. It rechecks immediately before starting to reduce races with other
administrators or scheduled jobs; WSUS ultimately decides whether the start
call can succeed. If a sync is already running or stopping, the script waits
without starting another, including with `-NoSync`. If `-NoSync` is specified
and WSUS is idle, no sync is started and no previous result is required.

The wait is bounded to **two hours**, polling at most every **10 seconds**.
Two hours allows for a lengthy metadata sync without waiting indefinitely;
10 seconds limits API load while providing useful progress responsiveness.
The deadline bounds polling, not the execution time of an individual WSUS API
call, which cannot be interrupted. A status or history call that returns after
the deadline cannot lead to a new synchronization or establish success. A start
call that returns late may already have started synchronization. A timeout
returns 41 and does not stop the server's synchronization.

Idle status alone does not establish success. The script compares the
`ISynchronizationInfo` history identity and result with the prior history and
accepts only a verifiable new `Succeeded` result. Failed, canceled, unknown or
unrecognized results return 40 and include WSUS error details where available.
If a fresh result cannot be established, the script does not rely on a stale
success: it waits until the deadline and returns 41, or returns 40 for an
ambiguous failed/canceled history record observed after an existing sync. This
conservative identity check may reject a sync when WSUS does not expose a
distinguishable record. API exceptions are retained in diagnostics. No update
changes occur after any synchronization outcome in this intermediate version.

## Runtime requirements and diagnostics

Use **64-bit Windows PowerShell 5.1 Desktop** on Windows with the WSUS
Administration Console's `UpdateServices` PowerShell module. PowerShell 7,
other editions or versions, non-Windows systems and 32-bit processes are
rejected; the script never relaunches itself. Configuration is validated
before runtime checks, so a missing required architecture is reported even on
an unsupported host.

The script initializes a uniquely named log under `logs` before validation,
records the environment, configuration, failures, remediation and exit code,
and reports failures on the PowerShell error stream. If logging cannot be
initialized or written, diagnostics fall back to standard error. Per-execution
logs older than 30 days are removed on a best-effort basis; unrelated files and
legacy rotating logs are left untouched. Connection and permission checks use
read-only operations, not writes made solely to test permissions.

### Exit codes

| Code | Meaning | Status |
| --- | --- | --- |
| 0 | Completed successfully | Reserved for a future completed policy workflow |
| 1 | Unexpected failure | Implemented |
| 10 | Unsupported operating system | Implemented |
| 11 | Unsupported PowerShell edition | Implemented |
| 12 | Unsupported PowerShell version | Implemented |
| 13 | Unsupported process architecture | Implemented |
| 14 | `UpdateServices` module unavailable | Implemented |
| 15 | `UpdateServices` module failed to import | Implemented |
| 20 | Invalid configuration | Implemented |
| 30 | WSUS connection failure | Implemented |
| 31 | Verifiable WSUS permission failure | Implemented |
| 40 | Synchronization failure | Implemented |
| 41 | Synchronization timeout | Implemented |
| 50 | Processing failure or unavailable policy operation | Implemented |
| 51 | Partial update-processing failure after a mutation attempt | Retained for future processing; update writes are currently gated |

## Remaining work

Native ShouldProcess is tracked in #4, subscription matching in #5, safe
category filtering in #6, superseded and expired handling in #7, language
filtering in #8, restoration in #9, and safe approval/upgrade eligibility in
#10. None of those update operations is implemented by this intermediate
workflow.

## Development and tests

Pester 6.3.0 is a development/testing dependency only, not a runtime
dependency. Use Windows PowerShell 5.1 as the authoritative test environment;
PowerShell 7 is a secondary compatibility check. From the repository root,
run the following in each host:

```powershell
Import-Module Pester -RequiredVersion 6.3.0 -Force
Write-Output "PowerShell: $($PSVersionTable.PSVersion)"
Write-Output "Pester: $((Get-Module Pester).Version)"
Invoke-Pester -Path .\tests\WSUS-Approver.Tests.ps1
```

Tests use isolated fake WSUS operations and do not connect to a live server.
