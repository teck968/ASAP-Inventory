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

## Test release for review

[Download the **0.3.0 test release**](https://github.com/teck968/ASAP-Inventory/releases/tag/app-v0.3.0).
Use **ASAPInventory-Windows.zip**, extract it completely and run **Install.exe**.
Review this prerelease in a separate test installation with fictional data.

SQLite remains the default. This release adds interchangeable database adapters
and locally verified PostgreSQL support; it does not move an existing inventory
to PostgreSQL or configure hosting. It is excluded from automatic updates.
The latest ordinary release remains **0.2.1**.

## Experimental releases

The current experimental package is **0.2.1**, containing the same application
code as 0.2.0 for automatic-update evaluation. For update testing, start with
[0.2.0](https://github.com/teck968/ASAP-Inventory/releases/tag/app-v0.2.0)
in a separate test inventory, then use the application's update action to install
the current release. Earlier downloads remain available and unchanged.

The initial releases are experimental and intended for evaluation with fictional
inventory. Publication is not approval to replace an operational inventory.
The application runs locally on Windows; downloading it does not provide access to
any company inventory or synchronize databases between computers.

## Repository contents

This repository contains download instructions and release files. Application source
is maintained separately in a private repository. Releases contain no company inventory,
backups or access credentials. Required third-party notices are included in each package.
