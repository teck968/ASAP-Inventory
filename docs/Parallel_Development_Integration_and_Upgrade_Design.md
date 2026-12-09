# Parallel Development, Integration, and Upgrade Design

Date: December 8, 2026  
Status: Discussion record and proposed design; implementation is not authorized by this document  
Source: The discussion after 9:34 PM Eastern in the chat titled **Enhancements batch 1**

## 1. Purpose and status

This document captures the discussion about developing multiple Inventory changes in separate chats and Git worktrees, combining the finished changes, and reusing component-transfer procedures for automatic workbook upgrades.

A Git worktree is a separate checkout of the repository. It lets an agent change source files independently of agents working in other checkouts.

The discussion established the need for separate development and integration responsibilities. It also explored a simpler integration process based on exported application components and procedures that reproduce sheet and table changes. The detailed role instructions, handoff format, and shared transfer procedure have not yet been implemented.

The document distinguishes three kinds of information:

| Status | Meaning |
|---|---|
| Existing control or capability | A project rule, tool, or behavior already established outside this proposed design. |
| Discussion direction | A responsibility or approach identified during the discussion. |
| Proposed detail or open decision | A possible implementation or a decision that still needs to be made. |

This record does not replace [AGENTS.md](../AGENTS.md), the [guarded Excel workflow](../tools/excel-vba/guarded-workflow.md), or the [update-mechanism requirements](requirements/ASAP_Inventory-Auto_Update-Requirements.md). Existing source-protection and release-approval requirements continue to apply.

## 2. Boundary of the discussion

The 9:34 PM confirmation completed the earlier discussion about checking Windows lock state before an attended visual inspection. That operating rule remains in AGENTS.md. It does not authorize visual inspection during unattended development or integration.

The subsequent discussion began with parallel development and continued through shared procedures for development, integration, and end-user upgrades. It did not authorize starting new agents, creating worktrees, merging branches, implementing a new transfer tool, or publishing an upgrade.

The earlier four workbook enhancements, their release decision, and the detailed investigation of desktop-capture failures are outside this document's main scope. They were referenced only to explain why integration should reuse existing validation and why performance claims need evidence.

## 3. Functional workbooks are required for parallel workbook development

**Discussion direction:** Each development agent needs its own functional development workbook when implementing and testing changes to the Excel application.

The agents can start from the same agreed baseline, but they must not edit the same development workbook concurrently. Each agent needs a separate working directory and a separately guarded workbook copy. Baseline selection and preservation of existing development work remain governed by AGENTS.md.

The exported VBA files do not reconstruct the whole workbook. Worksheet contents, table definitions, formatting, validation, and PivotTable definitions also contribute to the running application. A repository checkout containing only VBA exports is not a complete workbook build.

The baseline must therefore be identified explicitly. A future agent must not assume that a filename, an arbitrary workbook found in a worktree, or a source export establishes the correct starting point.

Workbooks and real inventory data remain local. Separate worktrees do not change the prohibition on placing Excel documents or operational data in the public repository or release downloads.

## 4. Completing branches does not eliminate integration

Two agents can independently finish and validate their changes while leaving a separate task: combining those changes into one working application.

That task has two parts:

1. Combine the source changes and resolve conflicts.
2. Apply the combined changes to one guarded development workbook and validate the resulting application.

Excel workbook files cannot be merged as though they were text source files. Choosing one agent's workbook would not automatically include changes made only in the other workbook.

Passing tests in each worktree establishes evidence about those separate versions. It does not, by itself, establish that the combined version behaves correctly.

## 5. Proposed simpler integration approach

The user proposed exporting all application modules after each worktree has completed development and validation. If those exports merge cleanly, the combined exports could be imported into a new workbook.

The approach is viable, particularly for changes confined to application code and forms. In this discussion, a **new workbook** means a fresh copy of the agreed functional baseline. It does not mean an empty workbook created from scratch.

The proposed sequence is:

1. Each development agent completes its change and validates the saved workbook.
2. Each agent exports the validated application components into source files.
3. Merge those exported files into one combined source set.
4. Resolve any code, form, structural, or behavioral conflicts.
5. Create a guarded integration copy of the functional baseline.
6. Install the combined source and apply any required structural-change procedures in their defined order.
7. Save and verify the integrated workbook under the existing guarded workflow, then validate the combined result.
8. Present the result and any release proposal under the existing approval rules.

The combined source set must be assembled before installation. Importing every export from one agent and then every export from another could overwrite the first agent's changes with unchanged baseline versions from the second agent.

The exact installation order, event handling during installation, and orchestration commands remain implementation details to define. They must preserve the intended behavior of workbook and worksheet event code.

### 5.1 Confidence in a clean source merge

A clean source merge means Git did not identify incompatible overlapping text edits. It is useful evidence, but it does not prove that the combined behaviors agree.

| Changes being combined | Implication |
|---|---|
| Separate modules with independent behavior | A good candidate for straightforward assembly and focused validation. |
| Separate modules using shared records or functions | Their shared assumptions and interactions still need checking. |
| Changes to columns, tables, settings, or other workbook objects | Source installation must be accompanied by the corresponding structural changes. |

No defensible numerical probability of success was established. Confidence depends on the actual changes and their dependencies.

For example, one agent could remove Barcodes while another adds a reporting module that assumes TYPE is column C. The files could merge cleanly, but the reporting module would read the wrong field after the column removal.

## 6. Integration validation should be proportionate

The discussion corrected an earlier implication that combining changes requires repeating all development and diagnosis from each worktree.

**Discussion direction:** Reuse the agents' completed work, tests, and evidence. Validate the assembled application and the interactions affected by combining the changes. Do not repeat the entire development process automatically.

The relevant checks can include:

- Verification that the intended merged source was installed and saved.
- Tests for each changed capability.
- Tests for shared behavior and interactions affected by the merge.
- Checks that required sheet and table changes were applied correctly.
- Appropriate preservation checks for existing data, history, settings, and workbook objects.
- Save and fresh-process verification required by the guarded workflow.

The existing shared test runner should be reused where its cases cover the changes. A new runner or general testing framework is not a prerequisite for integration.

The discussion referenced a recorded final run of 21 cases and 310 assertions that completed in 13.95 seconds. This is a test-execution observation, not a controlled benchmark or an estimate of total development or integration time. The associated local report is retained under `tests/.test-runs/20261209-010812-6a78d16a/report.json` and is not part of the public repository.

That observation illustrates why rerunning the existing suite once on the integrated workbook may be inexpensive. The earlier hours-long delay involved stalled desktop inspection. It does not establish that module import, automated testing, or every future integration will take hours.

Any required visual inspection remains subject to the existing unattended-work and lock-preflight rules. A successful source merge does not waive them.

## 7. Reproducing sheet and table changes

Exporting VBA does not export the fact that a column was deleted, a table was resized, or a worksheet object was added. Those changes need a reproducible application step.

**Discussion direction:** A development agent that changes workbook structure should deliver a small procedure that applies that change, alongside the application components and validation evidence.

Such a procedure can be called a **migration**: application code that changes an existing workbook from one expected structure to another. A migration is specific to the intended change. The discussion did not propose a general exporter and importer for every possible Excel object.

### 7.1 Example: remove the Barcodes column

A procedure for this change would:

1. Verify that the expected Assets sheet and table exist.
2. Locate Barcodes by its header name.
3. Remove the intended column and update the affected report dependencies.
4. Verify that the expected remaining fields and records are correct.
5. If the column is already absent, verify that the intended final structure is present and make no additional change.

This last behavior makes the procedure safe to run more than once. It should verify the result rather than skip blindly because a step was previously marked complete.

### 7.2 Robustness rules discussed

- Identify sheets, tables, and columns by their intended names rather than relying only on fixed positions.
- Check the expected starting structure before making changes.
- Check the resulting structure and relevant preserved content afterward.
- Stop when the workbook has an unexpected structure that cannot be reconciled safely.
- Work only on the guarded development or integration copy, preserving the original.
- Define the execution order when one structural change depends on another.

The proposed starting point is one small procedure per structural change and a simple list defining their execution order. A larger migration framework has not been selected or authorized.

The resulting integration pattern is: copy the functional baseline, install the merged components, run the required structural changes in order, and validate the combined workbook.

## 8. Merge-conflict categories and responses

The discussion identified four categories. Some are visible to Git; others require understanding the application and its intended final structure.

| Category | Example | Response discussed |
|---|---|---|
| Overlapping code edits | Both agents change `CommitScan`. | Combine both intended behaviors in the procedure and run the affected tests. Git will commonly identify the textual overlap. |
| Competing form layouts | Both agents rearrange `frmInventory`. | Choose a starting layout and deliberately apply the other intended changes. Native `.frx` resources cannot be merged line by line. Keep the form definition and its resources consistent. |
| Conflicting structural changes | One agent renames TYPE while another adds a formula that refers to TYPE. | Reconcile the intended final structure, order the structural-change procedures, and update dependent references. |
| Behavioral conflicts | Source files merge cleanly, but one change violates an assumption used by another. | Test the interaction and adjust the implementation to satisfy the applicable requirements. Git cannot reliably identify this category. |

A component-transfer procedure installs a resolved change set. It does not decide which conflicting behavior should win.

### 8.1 Reducing conflicts before implementation

The discussion proposed identifying intended behavior, expected source and workbook objects to change, structural changes, and dependencies early enough to reveal likely overlap.

For example, separate inventory operations could be developed in parallel while one agent owns a shared form-layout change. This is a coordination option, not a blanket rule prohibiting all overlapping development.

The initial suggestion that finished tests would be supplied to agents with the requirements was corrected. Agents own the work of identifying and preparing their validation; the user is not responsible for supplying those tests.

### 8.2 Responsibility for resolution

The agent assigned to integration should ordinarily resolve implementation conflicts using the agreed requirements and verify the result.

The user should be involved when requirements contradict each other, the intended outcome is unclear, or a resolution requires a new product decision. Routine implementation conflicts should not automatically become user decisions.

The integration result should record relevant conflicts and their resolutions so a later agent or reviewer can understand what changed.

## 9. Two distinct agent roles

**Discussion direction:** Define development and integration as separate roles that can be assigned to agents in different chats.

The roles are responsibilities, not permanent identities or agents that already exist. This discussion did not start either role in a new chat.

| Role | Responsibilities | Expected handoff or result |
|---|---|---|
| Development agent | Understand a change request, inspect the baseline and existing work, implement the change on a guarded copy, identify relevant checks, create or update tests when needed, and validate the saved result. | Requirements or their durable references, exported application changes, any structural-change procedures, tests, and validation evidence. |
| Integration agent | Read the completed handoffs, combine source changes, resolve implementation conflicts, assemble one guarded integration workbook, apply structural changes in order, and validate the combined result. | The integrated development workbook, matching source, validation evidence, relevant conflict resolutions, remaining limitations, and any release decision required. |

These roles do not require the same chat to perform both stages. An agent in a future chat must be able to take the integration role without relying on the originating conversations.

## 10. Tests are the development agent's responsibility

The current process is:

1. The user supplies the change request.
2. The development agent defines the intended observable outcome and relevant checks.
3. The agent selects existing cases and creates or updates tests where the change requires them.
4. The agent performs validation and reports the results and limitations.
5. The agent delivers the relevant tests and evidence with the completed changes for reuse during integration.

The user is not expected to supply completed tests with every requirement. The integration agent also remains responsible for identifying checks needed for interactions that arise only after combining changes.

Tests and synthetic fixtures must stay in their appropriate source and disposable-test locations. The proposed handoff does not authorize saving test modules or synthetic records into application workbooks or releases.

## 11. Durable instructions and handoffs

The discussion corrected the ambiguous use of **you** when describing who would perform a future merge. Responsibilities must refer to **the agent assigned to integration**, not to the assistant instance or memory in this chat.

A usable cross-chat process therefore needs:

- Repository instructions defining each role and the integration procedure.
- A consistent handoff format.
- Durable requirements or references to them.
- Available application exports and structural-change procedures.
- Available tests and validation evidence.
- A record of relevant unresolved issues and integration decisions.

The exact handoff schema, file names, and storage locations remain to be defined. The discussion identified the need for these materials; it did not approve a finished handoff format.

Handoff records must respect the existing distinction between public application source and local private workbooks or operational evidence. Future chats need enough information to locate the correct local baseline and understand the change without publishing private workbook contents.

## 12. Shared export and installation procedure

The user asked whether a standard procedure could make component export and import easier and faster, and also support the upcoming automatic-upgrade feature.

**Proposed direction:** Standardize the proven component-transfer operations so they can support all three workflows.

| Workflow | Use of the common procedure |
|---|---|
| Development | Export validated application components, including forms and any structural-change procedures. |
| Integration | Install the resolved, merged components into a guarded functional workbook copy. |
| End-user upgrade | Obtain an approved package from GitHub and apply its components and structural changes to a new local copy of the user's workbook. |

A **package** is the collection of application files and installation information needed to apply a change set. The discussion proposed a component list identifying each file, its type, and its intended destination. It did not select a final package format.

### 12.1 Responsibilities proposed for the common procedure

- Identify the expected component files and their destinations.
- Handle ordinary modules, workbook and worksheet code, forms, and form resources correctly.
- Preserve the association between workbook or worksheet event code and its existing Excel object.
- Apply structural-change procedures in the defined order.
- Verify the intended target and preserve the source workbook.
- Verify installed and saved code under the applicable guarded workflow.
- Return a clear success or failure result.

Workbook and worksheet code must not be imported as ordinary class modules. Native forms require their associated resources. A transfer procedure needs to account for these differences rather than treating every file as an interchangeable module.

The common procedure would install an already resolved package. Source merging, conflict resolution, and decisions about intended product behavior remain integration responsibilities.

## 13. Existing implementation that can be reused

The repository already contains two relevant foundations:

| Existing resource | Relevant capability |
|---|---|
| [Guarded Excel helper](../tools/excel-vba/README.md) | Separate working-copy protection, Excel process ownership, target checks, guarded standard-module operations, macro result assertions, and save verification. |
| [Updater feasibility prototype](../experiments/updater/README.md) | VBA-driven download and installation of a standard module, worksheet code, and a native form with resources into a separate workbook copy, followed by execution checks after restarting Excel. |

The prototype also demonstrated preservation comparisons and rejection of selected invalid installation conditions. A separate test demonstrated anonymous access to public GitHub release metadata and source text over HTTPS.

These results do not establish a production updater. The positive installation test used a trusted local feed. Public GitHub transport and installation were tested separately, not as a complete project release-download-and-install workflow.

The prototype does not yet provide the complete Check for Updates interface, project release feed, approved-package verification before installation, version-specific structural changes, automatic handoff, or complete recovery after a mid-install failure. Its existing file and target restrictions are specific to its test scenario.

Reusing this work means reviewing and standardizing the proven operations. It does not mean deploying the prototype unchanged.

## 14. Sharing implementation between development and end-user upgrades

Development automation currently uses PowerShell and the guarded Excel helper. The agreed end-user updater must run in VBA from the existing workbook.

The discussion identified two levels of reuse:

1. Share the package format, component-handling rules, structural-change information, and expected installation behavior.
2. Potentially place suitable installation logic in VBA so both the developer tooling and the workbook-hosted updater can invoke it.

The second option remains a design choice. The discussion did not establish that every development safeguard, transport operation, or validation step should be implemented in one identical script for all environments.

The proposed starting point is the common component-transfer procedure. GitHub downloading, user consent, approved-package verification, compatibility checks, recovery, and handoff are additional updater responsibilities.

The [update requirements](requirements/ASAP_Inventory-Auto_Update-Requirements.md) remain authoritative about what is already agreed and what is proposed or open. In particular, updates must preserve the user's original workbook, apply changes to a local copy, and keep Excel documents and real inventory data out of public distribution. The package-approval method remains an open decision; file hashes alone do not establish who approved or published a package.

## 15. Benefits, limits, and measurement

The clearest expected benefits of a standard transfer procedure are consistency, repeatability, and fewer installation mistakes across different agents and chats.

Faster operation is a plausible benefit, but no comparative benchmark was established. A standard procedure must be compared with the existing guarded tools before claiming a speed improvement.

The earlier desktop-capture stalls do not demonstrate that module transfer itself is the dominant bottleneck. They also do not justify replacing the existing safeguards or expanding an ordinary workbook task into a general tooling project.

The discussion supports beginning with a narrow, reusable procedure based on the existing helper and prototype. The exact implementation scope and measurement criteria still need to be selected before substantial tooling work begins.

## 16. Decisions still to make

The following decisions remain open:

| Area | Decision needed |
|---|---|
| Role instructions | Where and how to define the development and integration roles for future chats. |
| Handoff | The consistent format and locations for requirements references, exports, structural steps, tests, and evidence. |
| Baseline identity | How a handoff identifies the agreed functional workbook and any existing development work that must be preserved, within the current protection rules. |
| Component package | The file layout and component-list format, including destination identification and consistency checks. |
| Structural steps | How to list their order and dependencies and describe their expected starting and resulting structures. |
| Shared implementation | Which installation operations should be shared in VBA and which remain in developer or updater orchestration. |
| Integration execution | The exact commands and event-handling sequence used to assemble and validate a combined workbook. |
| Conflicts | The operational record and escalation process for implementation conflicts versus conflicting requirements. |
| Upgrade completion | Approved-package verification, supported upgrade paths, recovery, initial rollout, and end-user handoff, as tracked in the update requirements. |
| Measurement | How to compare the proposed transfer procedure with the existing approach before claiming a performance benefit. |

These are design tasks, not claims that a new framework or process already exists. Existing release approval, workbook preservation, testing, and unattended-execution controls remain in force while the design is refined.

## 17. Discussion chronology

Times below are Eastern on December 8, 2026. They identify the conversation topics, not the duration of implementation work.

| Approximate time | Topic |
|---|---|
| 9:34 PM | Confirmation of the native lock-state preflight; boundary of this discussion record. |
| 10:03 PM | Functional workbook copies required for agents developing in separate chats and worktrees. |
| 10:05 PM | A separate integration task remains after independent development completes. |
| 10:07–10:12 PM | Simpler integration through merged exports, a functional baseline copy, and proportionate combined validation. |
| 10:14 PM | Small, repeatable procedures for sheet and table changes. |
| 10:16 PM | Code, form-layout, structural, and behavioral conflicts and how to address them. |
| 10:22 PM | Correction: agents prepare and deliver tests; the user does not supply completed tests with requirements. |
| 10:23 PM | Correction: integration must be an explicit role usable by future chats, not a promise tied to this conversation. |
| 10:26 PM | Development and integration identified as two distinct agent roles. |
| 10:28 PM | A reusable export-and-install procedure and its relationship to the automatic-upgrade feature. |
| 10:33 PM | Summary of the discussion topics and confirmation that the proposed process had not yet been implemented. |

## 18. Related project documents

- [Project instructions and release controls](../AGENTS.md)
- [Workbook functional requirements](requirements/ASAP_Inventory_Workbook-Functional_Requirements.md)
- [Automatic-update requirements](requirements/ASAP_Inventory-Auto_Update-Requirements.md)
- [Application source and export limitations](../src/vba/README.md)
- [Guarded Excel workflow](../tools/excel-vba/guarded-workflow.md)
- [Existing Excel helper](../tools/excel-vba/README.md)
- [Regression runner and test organization](../tests/README.md)
- [Updater feasibility prototype and its limits](../experiments/updater/README.md)
