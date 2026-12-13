# WSUS Automatic Approval/Declination

## Status: intermediate implementation, not production ready

WSUS-Approver is being redesigned as WSUS-UpdateManager 2.0. **Do not deploy
this intermediate version to production.** It validates the new policy
configuration, can synchronize WSUS, and uses native PowerShell
`ShouldProcess` authorization for that synchronization. It reads the current subscription but
does not enumerate or change updates, and update-policy simulation is not
implemented. Internal subscription and category evaluators are available for
future policy processing and are tested with isolated fixtures.
Policy-based declination is intended to be the default in the final workflow;
it is currently blocked because language filtering and final
lifecycle-dependent action selection are incomplete. Read-only lifecycle
evaluators are implemented but are not called by the command. A run that reaches this gate returns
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
| `-WhatIf` | false | Use native PowerShell `ShouldProcess` to report and skip WSUS writes. Existing synchronizations are still awaited. |
| `-Confirm` | false | Request native PowerShell confirmation before WSUS writes. |
| `-AutoApprove` | false | Request automatic approval; currently rejected as unavailable. |
| `-IncludeUpgrades` | false | Request upgrade approval; requires `-AutoApprove`, which is currently unavailable. |
| `-ReevaluateDeclined` | false | Request reevaluation of previously declined updates; currently rejected as unavailable. |

`AllowedCategories` must include at least one of `X64`, `X86`, `ARM64` or
`IA64`. `Preview` and `Beta` are optional independent release-type permissions:
neither authorizes an architecture, and when both release types apply both
permissions are required. Production releases need no release-type permission.
These rules are implemented in the internal category evaluator, not run by the
command against the catalogue.

Categories are case-insensitive, trimmed and deduplicated. Empty or
whitespace-only entries and unsupported names are rejected, as are lists
containing only `Preview` and/or `Beta`. Languages are trimmed, normalized to
lowercase and deduplicated; empty or whitespace-only *entries* are rejected.
An explicitly empty **array**, `-AllowedLanguages @()`, means all languages.
Locale validation and language filtering are deferred to issue #8.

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
synchronization, declination, approval, license acceptance and restoration.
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

After preflight and successful synchronization handling (including a skipped
start), the script obtains a fresh subscription and reads its selected
categories and classifications once. An empty collection means nothing is
selected; a missing or malformed collection is a processing failure (code 50),
and a verifiable permission failure returns code 31. These reads do not change
the subscription or inspect the update catalogue.

The internal evaluator requires **both** a selected classification and at
least one associated product selected directly or through its product family
or company. It compares WSUS GUIDs, not localized display titles. Shared
updates may match through any associated product. Updates still in the
catalogue after their products or classifications were removed do not qualify
solely because they were synchronized in the past.

Missing category or classification identities, unresolved ancestry and
contradictory metadata require review. The documented
[`IsWsusInfrastructureUpdate`](https://learn.microsoft.com/en-us/previous-versions/ms823034(v=msdn.10))
flag identifies updates covered by a
[separate WSUS infrastructure rule](https://learn.microsoft.com/en-us/previous-versions/ms822159(v=msdn.10));
such updates and updates with unknown infrastructure status are preserved for
review, not automatically considered eligible or ineligible.

The shared finding contains `Status` (`Eligible`, `Ineligible`, or
`Indeterminate`), `Reasons`, and `Evidence` such as the classification GUID,
product ancestry and matched category GUIDs. `Indeterminate` takes precedence
over a known mismatch but retains that mismatch in the reasons. No finding
grants permission to approve or decline; existing approvals and client
applicability are not evaluated. The implementation follows the documented
[subscription hierarchy](https://learn.microsoft.com/en-us/previous-versions/ms820580(v=msdn.10))
and [update identity methods](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms752700(v=vs.85)).
Live integration, including how effective upstream selections are reflected
in downstream subscription snapshots, has not been validated.

For future catalogue processing, a documented
[`WsusObjectNotFoundException`](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms753048(v=vs.85))
as the underlying cause of an individual metadata read stops reads for that
update and returns an `Indeterminate` finding with the failed read and original
message in `Evidence.MissingObject`. A stale update revision can cause this;
a missing ancestor does not prove the update itself is gone. Null or
incomplete metadata is also indeterminate but does not report an exception.
Callers should log the per-update finding with the update identity and may
continue to the next item. Other exceptions, including permission, transport,
and object-not-found wrappers with a different underlying cause, propagate
unchanged. Callers must surface those as failures, not keep processing under
an assumption that the catalogue is empty or individual objects are missing.

## Category eligibility

The internal evaluator checks release type before host architecture. For
example, `X64` permits otherwise eligible production updates for X64 hosts,
but does not permit previews or betas. `X64, Beta` also permits otherwise
eligible X64 beta updates, but not previews or updates restricted to other
hosts. Both `Preview` and `Beta` are required when both labels apply.

The architecture check uses the architectures of the hosts a package
supports, not the architecture of its binaries. It accepts a verified
architecture-neutral package and a verified multi-architecture package that
supports at least one allowed host. An X86 application, component or
[redistributable](https://learn.microsoft.com/en-us/cpp/windows/latest-supported-vc-redist)
can apply to an X64 host; an X86 binary by itself neither confirms nor rules
out X64 applicability. Windows supports many X86 applications on X64 via
[WOW64](https://learn.microsoft.com/en-us/windows/win32/winprog64/running-32-bit-applications).

The documented WSUS
[`IUpdate`](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms752700(v=vs.85))
and [`IInstallableItem`](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/aa354298(v=vs.85))
interfaces don't provide universal release-type or supported-host fields.
The internal reader uses the original `UpdateSource`, classification GUID
already read for subscription matching, `KnowledgebaseArticles`, `Title`,
`LegacyName`, and [`IUpdate.Id`](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms752950(v=vs.85)).
It uses those facts to make bounded inferences for Microsoft's own update
entries. It does not query the web or WSUS database during evaluation.

| Microsoft Update catalogue form | Conservative inference |
| --- | --- |
| Recognized Windows client, Windows Server or OS-specific .NET Framework security servicing title, Security Updates GUID, and matching KB article | Production; a recognized current title can establish a matching host. |
| Recognized Windows or .NET Framework `Cumulative Update Preview` title, Updates or Update Rollups GUID, and matching KB article | Preview; still requires an allowed host. |
| Recognized Microsoft Edge Beta Channel title and Updates GUID | Beta; the edition is not a host architecture. |
| Recognized Office or Visual C++ redistributable security title, Security Updates GUID, and matching KB article | Production; Office `32-Bit Edition` and redistributable binary labels do not establish host support. |
| Missing, conflicting, unsupported or localized evidence with no corroboration | Indeterminate; missing markers or `n/a` do not imply production, neutrality, or support for multiple hosts. |

See Microsoft's [classification GUIDs](https://learn.microsoft.com/en-us/powershell/module/updateservices/get-wsusclassification)
and [Windows release cycle](https://learn.microsoft.com/en-us/windows/deployment/update/release-cycle),
and representative catalogue entries for [Windows KB5051987](https://www.catalog.update.microsoft.com/Search.aspx?q=KB5051987),
[Server security KB5051979](https://www.catalog.update.microsoft.com/Search.aspx?q=KB5051979),
[Server preview KB5061906](https://www.catalog.update.microsoft.com/Search.aspx?q=KB5061906),
[.NET Framework preview KB5074828](https://www.catalog.update.microsoft.com/Search.aspx?q=KB5074828),
[Edge Beta](https://www.catalog.update.microsoft.com/Search.aspx?q=155.0.4283.24),
[Office KB5002887](https://www.catalog.update.microsoft.com/Search.aspx?q=KB5002887),
and [Visual C++ KB2538242](https://www.catalog.update.microsoft.com/Search.aspx?q=KB2538242).
An unlabeled cumulative title in the generic `Updates` classification, such
as [Server KB5136487](https://www.catalog.update.microsoft.com/Search.aspx?q=KB5136487),
does not by itself establish a production release.
Inferring a host requires a recognized current Microsoft Update title and
matching KB metadata, even when the release type is independently verified.
`LegacyName` can corroborate or contradict a hint, but cannot establish host
applicability alone. A nonmatching title alone cannot establish exclusion.
`Ineligible` may result when a single explicit `-based Systems` host in a
recognized Windows OS servicing title is outside the configured architectures.
This requires a concrete revision, Microsoft Update origin, matching KB and
release classification, no conflicting evidence, and an empty result from
the supported [`GetRelatedUpdates(UpdatesBundledByThisUpdate)`](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms747148(v=vs.85))
read. Bundled children or unavailable bundle evidence leave this inference
unresolved. This exclusion rule does not apply to .NET Framework or application
binary labels. An architecture inference is not a client applicability check,
and `Ineligible` never independently authorizes declination.

Microsoft's [enterprise update naming guidance](https://techcommunity.microsoft.com/blog/windows-itpro-blog/simplified-windows-update-titles/4465287)
shows a WSUS title with an OS build after the KB, as in
[KB5143578](https://www.catalog.update.microsoft.com/Search.aspx?q=KB5143578).
The parser permits one optional numeric `(build.revision)` there, only in
the recognized OS host form. Architecture still comes from the explicit host
qualifier, never from the build. The shorter client-facing title without
a host qualifier remains unresolved. [`IUpdate.Title`](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms752003(v=vs.85))
is localized; no live WSUS revisions were sampled.

Optional independently verified facts must identify the exact update by
`UpdateId` (non-empty GUID) and `RevisionNumber` (positive integer). Missing,
different or stale identities produce `Indeterminate`; the supplied facts
are not used. A caller may supply a complete `ReleaseTypes` set (`Production`
alone, or `Preview` and/or `Beta`) and/or complete `HostArchitectures`
(`X64`, `X86`, `ARM64`, `IA64`, or `Neutral` alone). `PackageArchitectures`
is diagnostic only. The finding distinguishes `Verified`, `CatalogueInference`,
and `Unresolved` sources. Disagreement with catalogue evidence is preserved
for review, not silently overridden. Matching the revision does not assert
that it is current or that any client needs it.

This covers common servicing entries, not the entire catalogue. The supported
API cannot reliably extract general release-channel or package applicability
facts for ambiguous entries, including many application, neutral-looking and
mixed packages. Wider coverage would require reviewed revision-keyed
publisher or offline catalogue evidence, or a separately qualified source of
supported applicability rules. Neither is required or enabled here.

The shared combined evaluator returns `Eligible` only if both subscription
and category checks pass. It retains reasons and evidence from both checks,
with `Indeterminate` taking precedence over a known mismatch. Findings
describe the implemented policy stages only. The script still stops at code
50 without evaluating catalogue updates, simulating policy, or selecting an
approval or declination action. Language filtering and final
lifecycle-dependent action selection remain unavailable.

## Lifecycle evaluation (internal only)

Issue #7 adds read-only lifecycle and client-evidence evaluators, but the
command entrypoint does not call them, enumerate the update catalogue, or
process updates. Their deterministic tests use isolated fixtures. This remains
an intermediate implementation and is not production-ready.

### Expiration and supersedence are different

The evaluator uses the documented `IUpdate.PublicationState` (`Published` or
`Expired`) to identify expiration. It does not infer expiration from age,
declined status, title, release date, or supersedence. WSUS expiration
automatically removes approval rules and declines the update. A finding only
reports an expired update as already declined when `IsDeclined` is true and
complete revision-specific approval evidence confirms there are no remaining
approvals. Conflicting state or unavailable approval evidence is unresolved.
No finding recommends restoring an expired update, repeating an already
performed decline, or deleting catalogue metadata or content.

`IUpdate.IsSuperseded` means that another update supersedes the current update.
The relationship lookup uses `UpdatesThatSupersedeThisUpdate`, not the reverse
relationship, bundled updates, or prerequisite links. Traversal is bound to
update GUID and revision identities, de-duplicates repeated relationships,
detects cycles, and has a fixed safety bound. Missing, stale, contradictory,
or incomplete relationships do not establish replacement coverage. A chain
does not by itself prove equivalent applicability: every proposed replacement
must separately pass policy, current-revision, publication, client-reporting,
and approval checks.

**Superseded does not mean safe to decline.** A replacement that fails or has
indeterminate subscription/category eligibility cannot establish coverage.
The accepted subscription and category evaluators are reused; the lifecycle
code does not duplicate their policy rules. `Eligible` here means eligible
under those implemented policy stages only. It is not complete future
approval eligibility because language filtering and final action selection
remain unfinished.

### Client applicability, freshness, and effective approval

The read-only roster helper uses `IUpdateServer.GetComputerTargets()` to
represent all client targets known to WSUS. A caller evaluating multiple
updates should acquire and reuse one complete roster rather than repeat a
client-wide query for each update. Each update's per-client evidence uses
`IUpdate.GetUpdateInstallationInfoPerComputerTarget` for the All Computers
group and must account for every target in that roster. An empty roster,
missing client record, incomplete group membership, or contradictory report
does not prove that no client needs the update.

The explicit freshness contract requires a UTC evaluation time and a UTC
cutoff. Each client's `LastReportedStatusTime` must be at or after the cutoff
and no later than the evaluation time. Missing, stale, or future-dated times
are unresolved. WSUS reports the last client status time but does not define a
universal acceptable age; the internal cutoff has no default and is not a
public script parameter. No production retention or inactivity policy is
assumed.

For the original update, `NotInstalled`, `Downloaded`, `Failed`, and
`InstalledPendingReboot` preserve the update; unknown or unrecognized states
are unresolved. A replacement only covers a client when that client's current
report says `Installed`, WSUS reports an effective `Install` action for the
client, and a non-optional, active approval record matches the exact
replacement revision and effective target group. `NotApplicable`, pending,
failed, downloaded, missing, stale, or unknown replacement reports do not count
as installed coverage. Different replacements may cover different clients,
but each client needing coverage must have its own verified replacement.

Approval evaluation does not use aggregate `IUpdate.IsApproved` or the mere
presence of an approval. It uses
`IUpdateInstallationInfo.UpdateApprovalAction` and
`UpdateApprovalTargetGroupId` for the effective per-client result, then matches
that result to a revision-specific `IUpdateApproval` record with action
`Install`, state `Active`, and `IsOptional` false. WSUS computes the effective
approval across a client's group memberships and group hierarchy; the
evaluator does not try to recreate that conflict-resolution logic. If the
effective group, approval record, or revision cannot be matched, it preserves
the update.

`Get-WsusReplacementApprovalDependency` is read-only planning logic.
Decline-only evaluation can satisfy the dependency only from already verified
effective coverage; it never creates an approval. In a future `AutoApprove`
workflow, the dependency also requires a successful approval outcome for
every exact replacement revision used to cover clients. Proposed, skipped,
failed, partial, unrelated, or stale-revision approvals do not satisfy it.
`AutoApprove` remains rejected by the command, and Issue #7 adds no approval
or decline writes.

### Finding contract and deferred consumers

The combined finding keeps `PolicyStatus` (subscription/category result)
separate from `LifecycleState`, `RequiresPreservation`,
`RetirementCandidate`, and `MutationAuthorized`. A policy mismatch never
bypasses client-need or uncertainty protections. A retirement candidate is
only a potential candidate; `MutationAuthorized` remains false and no WSUS
mutation follows from the finding.

Issues #8 through #10 are expected to consume these findings without
collapsing policy eligibility into lifecycle safety: #8 adds language
filtering; #9 handles previously declined update provenance and restoration;
and #10 supplies final approval/upgrade eligibility, action ordering, native
`ShouldProcess` execution, and the approval-before-dependent-decline workflow.
They must preserve the evidence and reasons emitted here. No restoration,
upgrade eligibility, catalogue simulation, or operational approval/decline
path is implemented in Issue #7.

API references: [IUpdate](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms752700(v=vs.85)),
[UpdateRelationship](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/bb294966(v=vs.85)),
[IUpdateInstallationInfo properties](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms752726(v=vs.85)),
[IComputerTarget](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/aa354292(v=vs.85)),
[IUpdateApproval](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms752706(v=vs.85)),
[UpdateInstallationState](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms752934(v=vs.85)),
[PublicationState](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms752754(v=vs.85)),
and [Managing WSUS updates](https://learn.microsoft.com/en-us/windows-server/administration/windows-server-update-services/manage/updates-operations).
Fixtures verify the implementation contract, not live server behavior; no live
WSUS integration was performed.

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
matching and category filtering are implemented in #5 and #6. Issue #7 adds
read-only expiration, supersedence, client coverage, and approval-dependency
evaluators, but they are not invoked by the command and do not select an
action. Remaining work includes language filtering in #8, restoration in #9,
and final safe approval/upgrade eligibility and execution in #10. The temporary
blanket update-mutation regression guard and permanent-deletion prohibition
remain in place until authorized future issues implement those paths.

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
