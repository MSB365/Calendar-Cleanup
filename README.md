# M365 Orphaned Calendar Cleanup Tool

![Version](https://img.shields.io/badge/version-1.01-blue)
![License](https://img.shields.io/badge/license-MIT-green)
![Author](https://img.shields.io/badge/author-Drago%20Petrovic-orange)

## Description
Automate the cleanup of orphaned recurring meetings in Microsoft 365. When a user is deleted, their organized meetings often stay active in room mailboxes or colleagues' calendars. This tool provides a professional GUI to search and purge these meetings globally.

## Features
- **Modern GUI**: Built with PowerShell WinForms.
- **MFA Support**: Integrated Modern Authentication using `Connect-IPPSSession`.
- **Global Purge**: Uses Compliance Search to find and hard-delete items across the whole tenant.
- **Reporting**: Generates a clean HTML report on the desktop after every successful operation.
- **Safety Checks**: Includes a version check for the `ExchangeOnlineManagement` module (v3.9.0+ required).

## Technical Insights
Because the original organizer's mailbox is typically deleted before this tool is used, the script utilizes the **Compliance Search (Purview)** API. 
> **Note:** This is a "sledgehammer" approach. The script searches the entire Exchange infrastructure for a specific subject and purges it. Selective deletion of specific attendees is not possible via this API.

## Requirements
- **Module**: `ExchangeOnlineManagement` v3.9.0 or higher.
- **Permissions**: The user must be a member of the **eDiscovery Manager** role group in the Microsoft Purview Compliance Center.
- **PowerShell**: Version 5.1 or PowerShell 7 (running in STA mode).

## Usage
1. Download `delete-calendar-entries.ps1`.
2. Right-click the file and select **Run with PowerShell**.
3. Accept the EULA (MIT License).
4. Click **Connect** to authenticate.
5. Enter the **exact** subject of the meeting.
6. Click **Search** and wait for the results.
7. Click **Globally delete** to purge the entries.

## Change Log
- **V1.01**: Fixed `ActiveX` STA threading issues, corrected `DialogResult` comparison, and fixed the polling loop logic.
- **V1.00**: Initial release.

## Author
**Drago Petrovic** *Microsoft MVP | dotCLOUD Solutions* [www.msb365.net](https://www.msb365.net)

## License
This project is licensed under the MIT License - see the script header for details.
