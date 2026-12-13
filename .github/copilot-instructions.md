# Code readability and comments

- Write readable, conventional PowerShell for a junior PowerShell developer.
- Use vertical spacing and multiline blocks to make the flow easy to follow.
- Add concise comments that explain why a decision was made or how tricky
  behavior works. Avoid comments that merely repeat what the code does.
- When tidying code, preserve existing behavior.
- Do not repurpose PowerShell automatic variables as ordinary working variables.
  Variable names are case-insensitive; reserve $Matches for regex captures.

## Project scope and simplicity

WSUS-UpdateManager is a lightweight PowerShell administrative automation script, not a patch-management platform or WSUS maintenance utility.

- Prefer native WSUS capabilities over custom implementations of equivalent functionality.
- Automate synchronization, administrative filtering and optional approval preferences. Leave client applicability, deployment, reporting, supersedence retirement and maintenance to WSUS.
- Prefer straightforward predicates, documented API properties and conventional PowerShell control flow.
- Distinguish a detected policy exclusion, no detected exclusion and material uncertainty. No detected exclusion does not prove client applicability or authorize a write.
- Preserve genuinely uncertain updates, existing administrative approvals and reported client need rather than building elaborate systems to resolve every conceivable ambiguity. The only approved exception to existing installation approval preservation is the explicit, narrowly scoped RetireDeselectedProducts option; retain its approval, lifecycle, bundle and client-status safeguards.
- Do not introduce dependency graphs, external metadata frameworks, persistent state databases, generalized policy engines or speculative abstractions without explicit owner authorization.
- Do not expand issue scope merely to accommodate hypothetical future requirements.
- Add proportionate safeguards addressing realistic operational risks. Never permanently delete update metadata or perform server maintenance.
- Prefer representative regression tests and practical operational validation over exhaustive tests of speculative scenarios. Preserve accepted safety behavior, native ShouldProcess and accurate action logging.
- Keep the script understandable and maintainable by a junior PowerShell developer. Every new component should have a clear operational purpose and proportionate implementation cost.

When a proposed implementation becomes substantially more complex than the problem it solves, identify the concern and propose a simpler alternative before proceeding.

The owner-approved scope reconciliation is tracked in #20. Do not merge the abandoned lifecycle implementation in PR #19. Previously declined update restoration is deferred beyond 2.0 (#9). Issue #11 completed read-only operational acceptance; live writes and production deployment require separate owner authorization. Preserve the accepted runtime behavior during rebranding and release preparation.
