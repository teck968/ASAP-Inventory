# ASAP Inventory — Update Mechanism Requirements

Status: Living draft  
Last updated: 2026-12-08  
Scope: Updates initiated from an existing inventory workbook

## 1. Purpose and document status

Let an end user obtain and apply a new application version from within their existing inventory workbook. Keep their workbook and operational data on their computer. Publish application source and update packages on public GitHub without publishing Excel documents.

This draft defines the update workflow, agreed requirements, proposed implementation details, and open decisions. Proposed details remain subject to review.

Requirement identifiers remain stable as the document changes. Use these statuses:

- **Agreed:** An established project requirement.
- **Proposed:** An implementation detail pending review.
- **Open:** A decision still needed. Open items do not establish constraints.

## 2. End-user workflow

The agreed target experience is:

1. The user opens their existing inventory workbook.
2. They click **Check for Updates**.
3. If an applicable update exists, the workbook offers to apply it.
4. The user approves the update.
5. The updater obtains the release components, creates a new local workbook copy, applies the update, and validates the result.
6. After a successful update, the user continues in the upgraded workbook.

Users do not arrange update files, choose where individual components belong, import VBA modules, or manually change rows, columns, cells, or tables. The exact messages, file naming, and handoff behavior remain to be designed.

## 3. Agreed requirements

### 3.1 Initiation and application code

**UPD-001 — Start inside the existing workbook.** The existing workbook shall provide the Check for Updates action. The normal update workflow shall not require the user to open a separate updater application or downloaded workbook.

**UPD-002 — Obtain consent.** The updater shall ask the user whether to apply an available update before installing it.

**UPD-003 — Implement the updater in VBA.** The updater shall be part of the workbook's VBA source code. Any automatic changes to workbook structure required by a release shall also be application code. They are not written instructions for end users to carry out.

**UPD-004 — Automate component handling.** After approval, the updater shall download and place the required components without asking users to manipulate source files or maintain a specific folder arrangement.

### 3.2 Distribution and public contents

**UPD-005 — Use public GitHub distribution.** Users shall be able to check for and download updates without creating a GitHub account or supplying GitHub credentials.

**UPD-006 — Publish zero Excel documents.** The public repository, its history, and its release downloads shall contain no Excel documents. Update ZIP files shall also contain no Excel documents. Workbook copies used for development or testing shall remain local.

**UPD-007 — Publish application components.** The planned public contents are:

| Component | Contents |
|---|---|
| VBA source | Inventory functions, updater, automatic workbook changes, and workbook/worksheet event code. Event code runs in response to actions such as opening a workbook or changing a cell; it is not operational log data. |
| Forms and resources | Form definitions, controls, and supporting files, including native `.frm` and `.frx` exports. |
| Release information | Version, release notes, supported upgrade paths, download references, and file hashes for checking integrity. |
| Update packages | Approved source, forms, resources, and release information packaged for the workbook to download. |
| Development and testing files | Build scripts, tests, and clearly identified synthetic test data in non-workbook formats. |
| Project documentation and configuration | Developer guidance, license, and rules excluding private files. |

**UPD-008 — Keep private content out of publication.** Real inventory data, operational logs, credentials, and users' workbook files shall not be published or uploaded by the updater. Exported source and form resources shall be reviewed before publication for embedded private content.

### 3.3 Local workbook handling

**UPD-009 — Upgrade a local copy.** The updater shall create a new local copy of the current workbook and apply the release to that copy. It shall preserve the original workbook for recovery rather than modify its running VBA project in place.

**UPD-010 — Preserve current workbook content.** The local copy shall carry forward the user's current records, history, settings, and workbook content. The same preservation requirement applies to all content; no category of data is allowed to be less accurate.

Content includes worksheet names and locations, cell values and formulas, formatting, tables, named ranges, validation, PivotTables and caches, charts, drawings, and other existing workbook objects. Formula spill results shall be handled through Excel's formula behavior rather than independently imported as fixed values.

**UPD-011 — Apply release-specific changes automatically.** If a release requires a new column, table, formula, sheet, or another workbook change, its code shall make that change locally. A release that changes only code or forms shall not require unrelated structural changes.

**UPD-012 — Accommodate workbook evolution.** The mechanism shall not require a permanent, frozen workbook shape or a general-purpose exporter and importer for every Excel entity. A native workbook copy is the starting point. Required changes and conflicts shall be handled for the applicable release.

**UPD-013 — Complete the upgrade into the new workbook.** The updater shall validate the updated copy before presenting it as ready for use and shall provide a clear transition to it. The exact validation and handoff rules are open below.

### 3.4 Permissions and testing

**UPD-014 — Allow permission requests.** The design may ask users for permission or guide them through an authorized setup step when Excel requires it. The design shall not assume that asking for permission is prohibited.

**UPD-015 — Use one representative computer for initial testing.** Use the existing development computer as the initial representative Windows Excel test machine. Testing every end user's computer is not a prerequisite.

## 4. Proposed completion and failure requirements

These are proposed implementation requirements for review, separate from the agreed requirements above.

| ID | Proposed requirement |
|---|---|
| UPD-016 | Show the installed version, available version, and a short description of the release before installation. Report clearly when no applicable update exists. |
| UPD-017 | Validate the download, release compatibility, and required permissions before changing the destination workbook. Define how the updater establishes that a package is an approved release. A file hash alone does not establish who published it. |
| UPD-018 | Save the user's current work successfully before creating the upgrade copy. If saving or copying fails, report the failure and stop the update. |
| UPD-019 | Detect conflicts with release-specific changes. Preserve unrelated user changes. Stop and explain an unresolved conflict instead of silently discarding or overwriting content. |
| UPD-020 | Handle network, permission, storage, installation, and validation failures with a readable result. Keep the original workbook available and do not present a failed copy as a completed upgrade. |
| UPD-021 | Save and reopen the upgraded workbook to verify its installed version, required components, critical inventory operations, and content preservation before handoff. Distinguish intended release changes from unintended differences. |
| UPD-022 | Prevent two workbooks from appearing to be the active inventory file after handoff. Define what happens to the old workbook, failed copies, downloaded files, and recovery copies. |
| UPD-023 | Record a local update result with source version, destination version, outcome, and useful failure details. Do not send inventory or workbook content to GitHub. |

## 5. Initial rollout and open decisions

An existing workbook must first receive the updater before it can offer Check for Updates. That initial rollout is separate from subsequent updates and must respect the zero-Excel-documents rule for public GitHub.

| ID | Open decision |
|---|---|
| DEC-001 | How will the updater first be installed in workbooks that do not already contain it? |
| DEC-002 | What release structure will the [ASAP-Inventory repository](https://github.com/teck968/ASAP-Inventory) use for update packages? Package layout and release-feed conventions remain to be defined. |
| DEC-003 | What information and controls appear in the update and consent interface? |
| DEC-004 | Where are upgraded and recovery copies saved, how are they named, and how does the user resume normal work? |
| DEC-005 | How are approved packages verified before execution, and how is release publication controlled? |
| DEC-006 | Which prior versions can each release upgrade, and how are incompatible or customized workbook structures detected and resolved? |
| DEC-007 | What permission guidance is offered when installation is blocked, including when a user cannot change an organization-managed setting? |
| DEC-008 | What workbook conditions and functional checks must pass before an upgrade is declared successful? How are recalculated formulas and refreshed reports evaluated? |

Resolve these decisions as needed for implementation while preserving the agreed end-user workflow.

## 6. Prototype evidence and its limits

The local feasibility prototype passed on one representative Windows Excel computer using its existing security settings without changing them.

| Tested | Result |
|---|---|
| VBA in one workbook downloads source-only components and installs them in a separate copy | Passed using a temporary local feed. |
| Standard module, worksheet code, and native scanner form with supporting resources | Installed and executed after saving and restarting Excel. |
| Preservation comparison | 75 checks passed, covering the workbook content and objects examined by the prototype. |
| Self-update and missing-download rejection | Passed. The missing-download case left destination code unchanged. |
| Anonymous public GitHub access from workbook VBA | Separate release-metadata and source-download tests passed over HTTPS without credentials. |
| Accepted Inventory 1.0.0 and private data | Accepted workbook unchanged; no files or inventory data uploaded to GitHub. |

The prototype controller was a separate test workbook. It did not yet integrate the updater into the existing inventory workbook's user interface. The installation test and public GitHub access test were separate tests, not a complete project release download and installation.

Not yet implemented: the production Check for Updates workflow, project release feed, pre-install package approval verification, release-specific workbook changes, complete failure recovery, or automatic handoff. Prototype preservation checks do not establish support for every possible future workbook change.

See the [prototype overview](../../experiments/updater/README.md) for the test method and limitations. Detailed reports, including `feasibility-result.json`, are retained locally under `.inventory-dev-work/updater-prototype/` and are not distributed in this repository.

## 7. Development and release controls

Follow the project's existing [AGENTS.md](../../AGENTS.md) for development-copy protection, testing, versioning, and release approval. Preserve accepted workbook versions unchanged. Do not assign a new application version while development is underway. Obtain explicit approval of the validated development workbook and proposed version before creating a new accepted release.

The update mechanism is an unreleased addition to the application. This requirements draft does not change the accepted Inventory 1.0.0 release.

## 8. Document history

| Date | Change |
|---|---|
| 2026-12-07 | Initial living draft. Captured agreed workflow, public source-only distribution, local-copy approach, prototype evidence, proposed safeguards, and open decisions. |
| 2026-12-08 | Clarified the repository, representative test environment, and local evidence references. |
