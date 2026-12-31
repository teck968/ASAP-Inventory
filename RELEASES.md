# ASAP Inventory release notes

## 0.3.0 — test prerelease

[Download 0.3.0 for review](https://github.com/teck968/ASAP-Inventory/releases/tag/app-v0.3.0).
Adds interchangeable database adapters and locally verified PostgreSQL support.
SQLite remains the default; existing inventories are not switched or migrated.
PostgreSQL preparation includes protected connection settings, portable backup
and restore operations, upgrade recovery and preserved submission retries.
No hosted database or company data is included.

This is a review prerelease, excluded from the normal automatic-update feed.
Use a separate test installation with fictional data. Version 0.2.1 remains the
latest ordinary release. No production release is being published.

## 0.2.1 — experimental

[Download 0.2.1](https://github.com/teck968/ASAP-Inventory/releases/tag/app-v0.2.1).
Automatic-update test target for 0.2.0. Application code, inventory behavior and
database schema are unchanged; the version and build identity advance to allow
the normal automatic-update mechanism to be evaluated. Includes a signed update
from 0.2.0 and the approved previous public builds. No company data is included.

## 0.2.0 — experimental

[Download 0.2.0](https://github.com/teck968/ASAP-Inventory/releases/tag/app-v0.2.0).
Batch 20: run Install.exe from the extracted Windows ZIP; the installed
application and shortcut retain their existing names. The actual installed
version appears in subdued grey at the bottom of the navigation. Ticker messages
with a full announcement stay underlined to show they can be opened.

Includes a signed update from 0.1.3 and the previously approved predecessors.
No company inventory, backups or credentials are included. Source stays private.

## 0.1.3 — experimental

[Download 0.1.3](https://github.com/teck968/ASAP-Inventory/releases/tag/app-v0.1.3).
Newer build of the same fixed application code as 0.1.2, for testing signed updates
from 0.1.2. No additional feature or database-schema change.

## 0.1.2 — experimental

[Download 0.1.2](https://github.com/teck968/ASAP-Inventory/releases/tag/app-v0.1.2).
Fixed starting installer for installation-and-update evaluation. Prevents false
Add Units errors from background draft reports during a program update. Keeps an
animated progress indicator visible while installing, reconnecting and restoring
unfinished work. Genuine uncertain-save recovery remains available.

Install 0.1.2 into a separate test inventory, then update to 0.1.3 through the
application. Neither release contains company inventory or credentials. Earlier
releases remain unchanged.

## 0.1.1 — experimental

[Download 0.1.1](https://github.com/teck968/ASAP-Inventory/releases/tag/app-v0.1.1).
Clarifies the bundled matching-version reinstallation and download instructions.
Inventory logic and database schema are unchanged. Includes a signed update from
0.1.0. Evaluation uses fictional inventories; production acceptance is separate.

## 0.1.0 — experimental

[Download 0.1.0](https://github.com/teck968/ASAP-Inventory/releases/tag/app-v0.1.0).
First evaluation release. Local package checks passed; live download/update evaluation uses fictional inventories. No company inventory, backups or credentials are included.

Use [the latest release](https://github.com/teck968/ASAP-Inventory/releases/latest) for a new installation. Use the matching release when reinstalling an existing version.
