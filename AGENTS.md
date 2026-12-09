# Inventory project instructions

## Responsibilities

- Use the bundled guarded helper for Excel VBA development, automation, and testing.
- Codex agents with the installed $excel-vba-development skill must also read and follow it. Its local location is `%USERPROFILE%\.codex\skills\excel-vba-development\SKILL.md`. Resolve `%USERPROFILE%` before reading it.
- The guarded helper and its supporting files are included in `tools/excel-vba/`. Project scripts must load that repository copy using paths relative to the scripts. Developers can run the tests without Codex or the installed skill. Read the [guarded workflow](tools/excel-vba/guarded-workflow.md) and [test prerequisites](tests/README.md#prerequisites).
- This AGENTS.md defines this project's working-copy protection, naming, versioning, and release requirements.
- The guarded workflow defines reusable Excel automation, workbook handling, VBA development, testing, and cleanup procedures. Read and follow it; do not duplicate those procedures here.

## Change implementation and validation

- Define the intended outcome and relevant checks before implementation. For a bug, reproduce the incorrect behavior. For an enhancement, define the new capability and observable acceptance criteria. For a refactor, identify the behavior that must remain unchanged.
- Inspect the current workbook and existing development work. Read relevant settings, protection, filters, data, and dependencies instead of assuming default values.
- Make the smallest complete change, including necessary error handling and rollback. Preserve unrelated user changes.
- For a small change, start with the existing implementation and verification tools. New infrastructure is not a prerequisite. Execution mistakes, incorrect assumptions, and unclear communication must first be addressed directly rather than turned into a tooling project.
- Scale verification to the changed behavior and its consequences. Reuse existing tools and fixtures. Do not create a new runner or testing framework for each bug or enhancement.
- Treat execution as unattended by default. Do not infer the user's presence from recent messages, approval clicks, an unlocked desktop, or active windows. Do not use desktop screenshot capture, window-state capture, or UI-inspection tools during unattended execution, including alternate interfaces and wrappers around the same desktop capture backend. Use guarded Excel automation and nonvisual checks instead.
- The agent is responsible for identifying required visual inspections and bringing them to the user's attention. Complete independent nonvisual work first, explain the specific outstanding visual check, and proactively ask whether the user is ready to supervise it. Do not require the user to remember the check, initiate it, or use a special phrase. Use desktop inspection only after the user confirms readiness for that check or explicitly requests that check in the current interaction. A general instruction to start or continue work is insufficient. Authorization is limited to that check and ends when it finishes or the user says they are leaving. Until then, keep the check explicitly outstanding and do not attempt or retry desktop inspection.
- Immediately before every authorized visual inspection, run `tools/Get-WorkstationLockState.ps1 -RequireUnlocked`. This uses the native Windows session query validated through a Locked → Unlocked → Locked cycle. Proceed only when the command succeeds and reports `UnlockedPreflightPassed: true` for the execution and physical-console sessions. Locked, unknown, disconnected, mismatched sessions, access denied, or any execution error blocks desktop inspection. The current sandbox denies this query; use normal reviewed outside-sandbox execution, which may be batched with other authorized checks. Never use screenshots or desktop input to probe lock state. An unlocked result does not waive the unattended-execution restriction or establish user presence. If the preflight blocks inspection, report the outstanding visual check and let the user unlock Windows when ready.
- Use the shared project runner at `tests/Invoke-InventoryTests.ps1` when its existing cases cover the change. Its existence does not require extending it for every task. Tests are grouped by capability and selected by suite or case. See `tests/README.md` for commands, available cases, and report interpretation.
- Before proposing substantial tooling work, identify the observed bottleneck, compare the simplest existing approach, and define how the benefit would be measured. State when a benefit is only a hypothesis. Obtain informed direction before expanding a workbook task into a separate tooling project.
- During diagnosis, run the relevant case. Distinguish a product defect from an automation or test-setup problem. After two unsuccessful diagnostic attempts, change the diagnostic approach. Do not repeat the full workflow automatically or stop working merely because two attempts failed.
- Do not reinstall or save unchanged production code to correct a test fixture. Keep focused diagnosis separate from final validation. Save and verify actual workbook changes using the skill, then validate the finished saved workbook in a fresh Excel process. Repeat or broaden verification when changes, failures, or unresolved concerns justify it.
- Treat test assertions as evidence of behavior, not a target count. Preserve required source protection, exact saved-code checks, actual-result assertions, and release approval.
- Report what changed, what passed, remaining limitations, and any release decision needed. Use recorded chat or execution timestamps for elapsed-time claims. Do not infer a whole task's duration from individual file timestamps.
- Distinguish test execution time from total task time. Faster case selection and larger assertion counts do not establish faster development. Compare like-for-like measurements before claiming an improvement. If work expands or takes materially longer than expected, explain the concrete cause and the smallest next step rather than silently broadening scope.
- Keep tests in source files. Load them only into guarded disposable copies. Never save synthetic records, test modules, or fixture changes into application workbooks or releases.

## Source and working-copy protection

- Perform development, corrections, and testing exclusively on a separate development workbook. Preserve the source workbook unchanged.
- The bundled helper enforces separate-working-copy protection through its guarded workflow. Use that workflow for all workbook modifications.
- Before modifying an existing workbook, confirm that the source and development paths are correctly bound and that the skill's working-copy protection is active. Stop if protection cannot be established.
- Never modify or overwrite an accepted workbook version. Preserve all previously accepted versions unchanged.
- Never overwrite an existing development copy without first determining whether it contains work that must be preserved.

## Workbook names

Use a stable base name, represented by <WorkbookName>, without a development or release suffix.

Local application workbooks and their active provenance sidecars live in `assets/workbooks/`. Workbook ZIP archives and original release records live in `assets/releases/`. These directories are excluded from Git. Production VBA exports live in `src/vba/`; requirements live in `docs/requirements/`. Keep `README.md`, `AGENTS.md`, and `RELEASES.md` at the project root. The public repository and release downloads must contain zero Excel documents or real inventory data. Do not alter the user's `backups/` directory without a separate request.

- Development workbook: <WorkbookName>-dev.xlsm
- Accepted release: <WorkbookName>-v<MAJOR>.<MINOR>.<PATCH>.xlsm

Do not assign a new semantic version number while development is underway.

## Semantic versioning

Choose the increment from the actual completed changes.

- MAJOR: Incompatible changes.
- MINOR: Backward-compatible new functionality.
- PATCH: Backward-compatible bug fixes.

## Development and release workflow

1. Identify the latest accepted workbook version. If acceptance or the source baseline is unclear, resolve it with the user before starting development. A versioned filename alone does not establish acceptance.
2. Before making changes, create a separate development copy named <WorkbookName>-dev.xlsm from that source. If a development copy already exists, determine whether it contains work that must be preserved before deciding how to proceed.
3. Never modify or overwrite the accepted source workbook or any other accepted workbook version.
4. Perform development, corrections, and testing exclusively on the development copy.
5. Do not assign a new semantic version number while development is underway.
6. Once development is complete, evaluate the actual changes to determine the appropriate semantic version increment.
7. Validate the completed development workbook using the skill's procedures.
8. Present the proposed version number and validation results for explicit user approval. Approval must apply to the validated development workbook and the proposed version.
9. Only after explicit approval, create the new versioned release from the validated development workbook. Do not overwrite an existing release.
10. Preserve all previously accepted versions unchanged.
11. Never overwrite an existing development copy without first determining whether it contains work that must be preserved.
12. After creating and verifying the approved release, delete the development copy only if it contains no changes that are absent from the release. If this cannot be established, preserve the development copy.

