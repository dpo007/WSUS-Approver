# WSUS Automatic Approval/Declination

## Status: intermediate implementation, not production ready

WSUS-Approver is being redesigned as WSUS-UpdateManager 2.0. **Do not deploy
this intermediate version to production.** It validates the new policy
configuration, can synchronize WSUS, and uses native PowerShell
`ShouldProcess` authorization for that synchronization. It reads the current subscription but
does not enumerate or change updates, and update-policy simulation is not
implemented. The shared internal policy evaluator applies lifecycle protection
before subscription, category and language filtering, and is tested with isolated
fixtures. The command does not run it against the catalogue.
Policy-based declination is intended to be the default in the final workflow;
it is currently blocked because final action selection is incomplete. A run
that reaches this gate returns
**exit code 50**, not success. Automatic approval and upgrade approval are
also unavailable; requesting them fails before synchronization.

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
| `-AllowedLanguages` | `en-us`, `en-gb` | Allowed WSUS language codes. An explicitly empty array means unrestricted languages and skips language metadata reads. |
| `-NoSync` | false | Do not start a new synchronization; wait for an existing one. |
| `-WhatIf` | false | Use native PowerShell `ShouldProcess` to report and skip WSUS writes. Existing synchronizations are still awaited. |
| `-Confirm` | false | Request native PowerShell confirmation before WSUS writes. |
| `-AutoApprove` | false | Request automatic approval; currently rejected as unavailable. |
| `-IncludeUpgrades` | false | Request upgrade approval; requires `-AutoApprove`, which is currently unavailable. |

`AllowedCategories` must include at least one of `X64`, `X86`, `ARM64` or
`IA64`. `Preview` and `Beta` are optional independent release-type permissions:
neither authorizes an architecture, and when both release types apply both
permissions are required. Production releases need no release-type permission.
These rules are implemented in the internal category evaluator, not run by the
command against the catalogue.

Categories are case-insensitive, trimmed and deduplicated. Empty or
whitespace-only entries and unsupported names are rejected, as are lists
containing only `Preview` and/or `Beta`. Languages are trimmed, normalized to
lowercase and deduplicated. Empty entries and unrecognized locale codes are
rejected. An explicitly empty **array**, `-AllowedLanguages @()`, means
unrestricted languages.

Configuration errors that reach the script body return code 20 before WSUS
connection, synchronization or update writes. For example, an invocation with
no arguments fails without prompting. Native PowerShell common parameters
`-WhatIf` and `-Confirm` are supported. Unknown and obsolete parameter names,
including `-DryRun`, are rejected by PowerShell's native parameter binder
before the script body; these errors are not logged and do not receive the
script's standardized exit codes. Invalid typed values such as a non-numeric
port fail the same way. Parameter abbreviations follow PowerShell's native
binding rules, including ambiguity errors when an abbreviation matches more
than one parameter. The normalized configuration and intended policy choices
are logged when the script body is reached.

### Examples

```powershell
# Starts synchronization if idle, then exits 50 at the policy gate.
.\WSUS-Approver.ps1 -AllowedCategories X64

# Starts no new synchronization; still waits if another sync is in progress.
.\WSUS-Approver.ps1 -AllowedCategories X64, ARM64 -NoSync

# Configures X64 and Beta (not Preview); skips starting sync and exits 50.
.\WSUS-Approver.ps1 -AllowedCategories X64, Beta -NoSync

# Reports but does not start synchronization. Existing syncs are not stopped.
.\WSUS-Approver.ps1 -AllowedCategories X64 -WhatIf

# Requests native confirmation before starting synchronization.
.\WSUS-Approver.ps1 -AllowedCategories X64 -Confirm

# Explicitly selects unrestricted languages; policy processing is still unavailable.
.\WSUS-Approver.ps1 -AllowedCategories X64, Beta -AllowedLanguages @() -NoSync

# Allows generic English and all regional English variants in the evaluator.
.\WSUS-Approver.ps1 -AllowedCategories X64 -AllowedLanguages en -NoSync
```

### Breaking changes and migration

- Replace the old `-DeclineX64`, `-DeclineX86`, `-DeclineARM64`,
  `-DeclineIA64`, `-DeclinePreview` and `-DeclineBeta` booleans with the
  positive `-AllowedCategories` list. Explicitly list each allowed
  architecture and any permitted release types.
- Replace `-RestrictToLanguages` with `-AllowedLanguages`; use an empty array
  for unrestricted languages.
- `-Reset` is removed. Automatic restoration is deferred beyond 2.0; where
  metadata is retained, use supported WSUS administration to reinstate a
  previously declined update to Not Approved manually.
- `-DeclineOnly` is removed: policy declination is intended to be the default
  and `-AutoApprove` is opt-in. Neither update operation is enabled yet.
- `-DryRun` is obsolete and rejected by native parameter binding. Use
  `-WhatIf` to prevent WSUS writes, or `-NoSync` to skip only a new
  synchronization. `-NoSync` is not a simulation: it still waits for an
  existing synchronization and then reaches the policy-processing gate.
- `-WhatIf` and `-Confirm` use PowerShell's native `ShouldProcess` behavior.
  WhatIf reports a proposed synchronization and skips its start. Confirmation
  is requested explicitly by `-Confirm` or by a standard PowerShell
  `ConfirmPreference` that applies to the medium-impact operation.
- `-IncludeUpgrades` now requires `-AutoApprove`; neither can currently run.

The script filename and repository branding remain unchanged during this work.

## Synchronization

By default, the script starts synchronization only when WSUS reports it is
idle. Native `ShouldProcess` authorizes the start. If confirmation takes time,
the script rechecks its two-hour deadline and WSUS status before the write; if
another synchronization started meanwhile, it does not start a second one.
WSUS ultimately decides whether the start call can succeed. If a sync is
already running or stopping, the script waits without starting another,
including with `-NoSync` or `-WhatIf`. If `-NoSync` is specified and WSUS is
idle, no sync is started, no authorization prompt is shown, and no previous
result is required.

`-WhatIf` prevents this run from starting synchronization and prevents any
future WSUS update mutations. It still initializes and writes the local
diagnostic log and runs the existing 30-day log-retention mechanism. An already
running synchronization is neither started nor stopped; it is awaited, as in
ordinary execution. A future policy simulation would use the catalogue
available on WSUS, not hypothetical updates from a synchronization this run
did not start. No policy decisions are currently simulated, and the run reaches
the existing exit-code-50 processing gate.

`-Confirm` requests native confirmation. `ConfirmImpact` is `Medium`, below
PowerShell's default `ConfirmPreference` of `High`, so ordinary scheduled
execution does not unexpectedly prompt. An explicitly supplied `-Confirm` or
a lower standard `ConfirmPreference` can prompt. If an administrator declines,
the start is logged as skipped, not attempted or successful, and the script
does not wait for a synchronization it did not start. Native `Yes`, `Yes to
All`, `No` and `No to All` behavior is retained; the script adds no custom
confirmation menu. WhatIf and confirmation messages do not enter the function's
integer success stream.

The reusable authorization rule for issues #5 through #10 is to make each
operation-owning helper an advanced function with
`[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]`,
then call `$PSCmdlet.ShouldProcess(<meaningful target>, <meaningful action>)`
in that helper immediately before its existing WSUS write. Perform the write
only when it returns true. Log proposed, skipped, authorized, attempted,
completed and failed outcomes accurately; do not add a separate confirmation
preference, suppress native prompts, or prompt twice. Apply this to
synchronization, declination, approval and license acceptance.
Do not add permanent update deletion.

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

## Subscription matching

After synchronization handling, the script reads a fresh subscription's
selected categories and classifications once. Empty collections mean nothing
is selected; a missing or malformed collection is a processing failure
(code 50), and a verifiable permission failure returns code 31. These reads
do not enumerate the update catalogue.

The internal evaluator requires **both** a selected classification and an
associated product selected directly or through its family or company. It
compares WSUS GUIDs, not localized display names, and follows only the
ancestry needed to resolve the selection. A shared update matches if any
associated product is selected. Past catalogue membership is not a match.
This follows the documented [subscription hierarchy](https://learn.microsoft.com/en-us/previous-versions/ms820580(v=msdn.10))
and [update category methods](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms752700(v=vs.85)).
Downstream servers obtain selections from upstream; how effective selections
appear in a downstream subscription has not been validated in a live system.

Missing classification or product identities and missing required ancestry
are preserved for review. A documented
[`WsusObjectNotFoundException`](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms753048(v=vs.85))
during an update read produces a review finding with the original message.
Permission, transport and other failures propagate rather than being treated
as an empty catalogue.

## Lifecycle protection

The shared policy evaluator checks lifecycle metadata before subscription or
category filtering. It reads the documented WSUS
[`IUpdate.PublicationState`](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms751997(v=vs.85)),
[`PublicationState` values](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms752754(v=vs.85)),
[`IUpdate.IsSuperseded`](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms751990(v=vs.85)),
[`IUpdate.IsDeclined`](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms751988(v=vs.85))
and
[`IUpdate.IsWsusInfrastructureUpdate`](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms751991(v=vs.85))
properties. Expired, superseded, already-declined and infrastructure updates
are preserved with a `Review` finding. Missing or invalid lifecycle metadata
also requires review. Only an update with `PublicationState` `Published` and
known, valid false values for the other lifecycle flags continues to ordinary
policy evaluation. A policy mismatch cannot override these protections.

Supersedence alone is not grounds for automatic declination. Microsoft
recommends not assuming a superseded update should be declined; a superseding
update may not cover earlier operating systems or the same client need. WSUS
does not automatically decline superseded updates merely because a newer
update is approved. WSUS can be configured to automatically decline expired
updates when a new revision causes them to expire through **Options >
Automatic Approvals > Advanced**. The native
[Server Cleanup Wizard](https://learn.microsoft.com/en-us/windows-server/administration/windows-server-update-services/manage/the-server-cleanup-wizard)
can also decline expired updates and eligible superseded updates. Superseded
updates are eligible for cleanup only when they are not mandatory, have been
on the server for at least 30 days, are not reported as needed by any client,
have not been explicitly deployed to a computer group for 90 days or more, and
a superseding update is approved for installation to a group. Autoapproved
updates may remain approved; an administrator may need to change them to
**Not Approved** before the cleanup wizard can decline them. See Microsoft's
[WSUS update operations](https://learn.microsoft.com/en-us/windows-server/administration/windows-server-update-services/manage/updates-operations)
for the native supersedence guidance.

WSUS-UpdateManager does not run expiration handling, cleanup or other WSUS
maintenance. Previously declined update restoration is not implemented and is
deferred beyond 2.0 (#9).

## Language filtering

The internal language evaluator reads the documented WSUS
[`IUpdate.GetSupportedUpdateLanguages()`](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms747152(v=vs.85))
method. WSUS returns a `System.Collections.Specialized.StringCollection` of
RFC 1766 language codes, stored in lowercase; the native
[`UpdateLanguage.All`](https://learn.microsoft.com/en-us/previous-versions/ms824308(v=msdn.10))
value identifies updates that apply to every language. No title-based language
guessing is used.

Language matching is case-insensitive. A generic allowed code such as `en`
matches generic `en` and regional codes such as `en-us` or `en-gb`. A regional
allowance such as `en-us` matches that exact region and a generic `en` update
code, but does not match a different region such as `en-gb`. Invalid or
unrecognized metadata, and missing or empty supported-language collections,
produce `Review`. An update with valid language metadata that contains no
allowed language is `Excluded`; any update supporting an allowed language or
the native `All` value is not excluded by language.

An empty `AllowedLanguages` array bypasses the update-language API entirely.
This filter is an administrative preference, not proof of client applicability
or a substitute for WSUS synchronization settings. Configure WSUS to include
the languages needed by clients on the upstream server; downstream servers can
select a subset of upstream languages. See Microsoft's guidance on
[planning WSUS deployments and languages](https://learn.microsoft.com/en-us/windows-server/administration/windows-server-update-services/plan/plan-your-wsus-deployment).
This script does not change WSUS language synchronization settings or restore
language files that were not synchronized.

## Category filtering and shared findings

Preview and Beta are independent permissions. Recognized labels such as
`Update Preview for`, `Preview of Monthly Quality Rollup`, `(Preview)`,
`Beta Channel`, and `(Beta)` are checked in the current title and legacy
name. If both types are indicated, both permissions are required. Token
boundaries prevent names such as `Betaware` or a `Preview Pane` from being
interpreted as release labels.

For architecture, only an explicit host label in a recognized English Windows
OS servicing title, such as `Cumulative Update for Windows 11 for
arm64-based Systems (KB1234567)`, can establish an exclusion. The evaluator
recognizes X64, X86, ARM64 and IA64. It does not interpret application,
redistributable, Edge edition or .NET binary labels as OS-host restrictions:
an X86 application can run on X64 through
[WOW64](https://learn.microsoft.com/en-us/windows/win32/winprog64/running-32-bit-applications).
Neutral-looking and ordinary unlabeled titles do not create an exclusion.
They are not thereby proven neutral, production, applicable or safe.

Conflicting title and legacy OS labels, mixed or unsupported host labels,
recognized host labels in otherwise unrecognized Windows titles, legacy-only
excluded hosts, and a missing current title require review. Before returning a
subscription, category or language exclusion, the evaluator checks
[`GetRelatedUpdates(UpdatesBundledByThisUpdate)`](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms747148(v=vs.85)).
It preserves bundles and unavailable child collections for review instead of
assuming every child has the parent's restriction. This is a conservative
veto, not a reconstruction of bundle applicability. Unrecognized or localized
title formats may not be detected; the supported
[`IUpdate`](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms752700(v=vs.85))
interface does not expose universal release-type or supported-host fields.

Subscription, category, language and combined evaluations use the same finding:

| Status | Meaning |
| --- | --- |
| `Excluded` | A policy exclusion was detected, with no material uncertainty detected. |
| `NoExclusion` | No exclusion was detected. For subscription matching, both classification and product were confirmed selected. This is not a claim of client applicability or permission to write. |
| `Review` | Lifecycle protection, infrastructure protection or material uncertainty, including unavailable language metadata, requires preservation or review. |

Findings carry readable reasons. `Review` takes precedence over `Excluded`,
while retaining reasons from completed checks. No finding by itself authorizes
approval or declination. The shared evaluator applies lifecycle protection
before subscription, category and language checks. Future action selection must
preserve administrative approvals, reported client need and material
uncertainty. Final operational action selection remains work for #10.
The current command does not evaluate catalogue updates, simulate policy, or
select any update action; it still stops at the exit-code-50 gate.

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

Native ShouldProcess authorization is implemented for synchronization; update
mutations and policy simulation remain unavailable. Internal subscription
matching and category filtering are simplified under #20, language filtering
is implemented under #8, and the shared evaluator applies lifecycle
protection from #7. Remaining work includes safe approval/upgrade eligibility
in #10.
Automatic restoration is deferred beyond 2.0 (#9); WSUS handles supersedence
retirement and maintenance.
The temporary blanket update-mutation regression guard remains until
legitimate update mutation paths are introduced; the permanent-deletion
prohibition remains in place.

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
