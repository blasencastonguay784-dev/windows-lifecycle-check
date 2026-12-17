# Get-WindowsLifecycle

Reports how long the Windows and Office installation on a machine remains supported, in the format you can paste into a ticket.

One script. Reads the registry and WMI, prints a report, changes nothing. No install, no elevation required for the default run.

## Data files

The dates this script applies are also published as plain data, for a spreadsheet, an inventory import, or a scheduled job of your own:

- [`lifecycle-dates.csv`](https://mylicensekeys.com/lifecycle-dates.csv) - 35 rows, one per product, version and edition, with the source recorded for every date.
- [`lifecycle-dates.json`](https://mylicensekeys.com/lifecycle-dates.json) - the same rows as JSON, ISO 8601 dates, one object per row.

Free to use, no attribution required, no key, no rate limit. A date that is wrong is a bug: open an issue here and it gets fixed.

## Why this exists

Microsoft publishes end-of-servicing dates in three separate places: the Windows release information pages, the Lifecycle product pages, and the ESU FAQ. Getting one machine's answer means opening four pages, and two of them answer a different question than the one you asked:

- The version number alone does not give the date. Windows 11 Home and Windows 11 Enterprise on the same version end a full year apart.
- Windows 10 22H2 and Windows 11 22H2 share a version label and differ in end date by a year. Matching on the label gives the wrong answer.
- Office for Mac retired years before the Windows build of the same release. Office 2016 for Mac ended in 2020, its Windows build in 2025.
- Office 2016 and 2019 lost the ability to connect to Microsoft 365 services in October 2023, which is not a support date at all and does not appear in any lifecycle table.

This script resolves the edition, version and build, picks the correct track, and returns the date.

## Usage

```powershell
.\Get-WindowsLifecycle.ps1
```

Plain text, suitable for a ticket or a handover note:

```
Machine     : WORKSTATION-04
Checked     : 2026-12-18
OS          : Microsoft Windows 11 Pro
Version     : 24H2
Build       : 26100.2314
Activation  : Licensed
End of updates: 2026-10-13
Status      : Ended (-66 days)

Full table: https://mylicensekeys.com/guides/windows-office-end-of-support-dates
```

Markdown, for a report or a README:

```powershell
.\Get-WindowsLifecycle.ps1 -Markdown
```

JSON, for an inventory script that loops over machines:

```powershell
.\Get-WindowsLifecycle.ps1 -Json
```

## What it reports

| Field | Source |
| --- | --- |
| Edition, version, build | `HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion` |
| Edition track | `EditionID`, which is language-neutral |
| Activation state | `Win32_OperatingSystem` licence class via CIM |
| End of updates | Built-in table, matched on build number first |
| Office version | `ClickToRun\Configuration` if present |

The edition track matters because it changes the answer. Home, Pro, Pro Education and Pro for Workstations receive 24 months of updates per version. Enterprise, Education and IoT receive 36 months on the same version. The installer is identical; only the clock differs.

## What it does not do

- It does not read, print or transmit product keys.
- It does not print product identifiers or channel information.
- It does not change, activate or reconfigure anything.
- It does not require internet access. The date table is embedded so it works on an isolated machine.

## Date coverage

Windows 11: 21H2 through 26H2, both servicing tracks, plus Enterprise LTSC 2024.

Windows 10: 22H2, Enterprise LTSC 2019, Enterprise LTSC 2021. Extended Security Updates dates are not computed, because enrolment determines them.

Windows Server: 2016, 2019, 2022, by fixed lifecycle.

Office: detected and reported by version. The support date depends on the release, which Click-to-Run configuration does not identify unambiguously, so the script reports the version rather than guessing the date.

## Data sources

- [Windows 11 release information](https://learn.microsoft.com/en-us/windows/release-health/windows11-release-information)
- [Windows 10 release information](https://learn.microsoft.com/en-us/windows/release-health/release-information)
- [Windows Server release information](https://learn.microsoft.com/en-us/windows/release-health/windows-server-release-info)
- [End of support resources for Office](https://learn.microsoft.com/en-us/microsoft-365-apps/end-of-support/resources)
- [Extended Security Updates FAQ](https://learn.microsoft.com/en-us/lifecycle/faq/extended-security-updates)

A single table combining all of the above, with the ESU years and the Mac dates side by side, is maintained at
<https://mylicensekeys.com/guides/windows-office-end-of-support-dates> (also available as [CSV](https://mylicensekeys.com/lifecycle-dates.csv)).

## Compatibility

Windows PowerShell 5.1 and PowerShell 7. Tested on Windows 11 26H2.

## License

MIT. See [LICENSE](LICENSE).
