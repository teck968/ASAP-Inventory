# ASAP Inventory downloads

Windows installation packages, signed updates and release notes for ASAP Inventory.

## Install or reinstall

1. Open [the latest release](https://github.com/teck968/ASAP-Inventory/releases/latest).
2. Download **ASAPInventory-Windows.zip** and extract the complete ZIP to a local folder.
3. Open **Install.exe**, beside the extracted **ASAPInventory** folder, and follow the installation screen.
4. Use the installed ASAP Inventory shortcut to open the application.

No GitHub account or sign-in is required. Keep all files from the ZIP together.
Older 0.1.0–0.1.3 downloads use their original ASAPInventory.exe entry point.
When reinstalling, download the same release as the installed version and select the existing installation folder to preserve its inventory. Use the application update action to move to a newer release; setup does not bypass update compatibility checks.
Do not delete the inventory data folder. Keep a verified backup before changing an installation.

## Updates

The running application checks for updates every 15 minutes. Use its update notice or
Maintenance → Program updates to install an available update. Automatic installation
can be configured in Settings → Program updates.

**ASAPInventory.update.zip** and **ASAPInventory.update.json** are files for the updater.
For a first installation or reinstallation, use **ASAPInventory-Windows.zip**.

## Current production release

[Download **0.4.0**](https://github.com/teck968/ASAP-Inventory/releases/tag/app-v0.4.0).
Promoted after review using the exact test-release files. It is available through
the normal application update mechanism under each installation's saved settings.
Production support starts at **0.3.0**. Earlier 0.1.0–0.2.1 experimental releases
are unsupported; their existing files remain unchanged.

This release adds verified TEST/production labels and approved, resumable upgrade
paths that preserve unfinished work. SQLite remains the default. It does not move
an existing inventory to PostgreSQL or configure hosting.

## Test releases

[Download **0.5.0 — TEST**](https://github.com/teck968/ASAP-Inventory/releases/tag/app-v0.5.0).
Batch 24 is available for review as a prerelease and is excluded from automatic
updates. Production 0.4.0 remains the normal update target. Review with a separate
test installation; extract the complete ZIP and run Install.exe.


[0.3.1 remains a test prerelease](https://github.com/teck968/ASAP-Inventory/releases/tag/app-v0.3.1)
and stays excluded from automatic updates. Version 0.4.0 has completed review
and is now the production release.

## Earlier releases

Earlier experimental downloads remain available and unchanged in the
[release history](https://github.com/teck968/ASAP-Inventory/releases).
The application runs locally on Windows; downloading it does not provide access
to company inventory or synchronize databases between computers.

## Repository contents

This repository contains download instructions and release files. Application source
is maintained separately in a private repository. Releases contain no company inventory,
backups or access credentials. Required third-party notices are included in each package.
