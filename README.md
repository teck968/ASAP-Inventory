# ASAP Inventory downloads

Windows installation packages, signed updates and release notes for ASAP Inventory.

## Install or reinstall

1. Open [the latest release](https://github.com/teck968/ASAP-Inventory/releases/latest).
2. Download **ASAPInventory-Windows.zip** and extract the complete ZIP to a local folder.
3. Open **ASAPInventory.exe** and follow the installation screen.
4. Use the installed ASAP Inventory shortcut to open the application.

No GitHub account or sign-in is required. Keep all files from the ZIP together.
When reinstalling, download the same release as the installed version and select the existing installation folder to preserve its inventory. Use the application update action to move to a newer release; setup does not bypass update compatibility checks.
Do not delete the inventory data folder. Keep a verified backup before changing an installation.

## Updates

The running application checks for updates every 15 minutes. Use its update notice or
Maintenance → Program updates to install an available update. Automatic installation
can be configured in Settings → Program updates.

**ASAPInventory.update.zip** and **ASAPInventory.update.json** are files for the updater.
For a first installation or reinstallation, use **ASAPInventory-Windows.zip**.

## Experimental releases

For the fixed installation-and-update test, start with
[0.1.2](https://github.com/teck968/ASAP-Inventory/releases/tag/app-v0.1.2), then
use the application's update action to install **0.1.3**. Both contain the update
feedback fixes. Version 0.1.3 is a newer build of the same application code for
testing the update path. The older 0.1.0 and 0.1.1 downloads do not contain these fixes.

The initial releases are experimental and intended for evaluation with fictional
inventory. Publication is not approval to replace an operational inventory.
The application runs locally on Windows; downloading it does not provide access to
any company inventory or synchronize databases between computers.

## Repository contents

This repository contains download instructions and release files. Application source
is maintained separately in a private repository. Releases contain no company inventory,
backups or access credentials. Required third-party notices are included in each package.
