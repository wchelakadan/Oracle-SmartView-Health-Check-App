# Oracle Smart View Client Health Check

A small Windows tool that checks why the **Oracle Smart View** add-in isn't loading in Excel, and fixes the most common causes with one click.

If the Smart View ribbon has disappeared, Excel keeps disabling the add-in, or a new laptop "just doesn't show Smart View," run this tool before opening a ticket.

**Free for everyone who uses Smart View**, including:

- **Oracle Fusion Cloud ERP** users (for example, General Ledger balances and Financial Reporting in Excel)
- **Oracle EPM Cloud** users (Planning / EPBCS, FCCS, ARCS, Narrative Reporting, Essbase)
- **On-premises Oracle EPM / Hyperion** users

> **Disclaimer:** This is an independent community tool. It is **not** made, supported, or endorsed by Oracle. "Oracle" and "Smart View" are trademarks of Oracle Corporation.

---

## What it checks

| # | Check | What it looks for | Can it fix it? |
|---|-------|-------------------|----------------|
| 1 | **Excel Process State** | Whether Excel is running. Excel must be closed before fixes are applied. | No. Close Excel yourself. |
| 2 | **Smart View Install & HsAddin.dll** | Finds the Smart View install folder using the registry, the add-in's COM registration, or the usual install paths, and confirms `HsAddin.dll` is there. | No. Reinstall Smart View if this fails. |
| 3 | **COM Add-in Disabled Items Blocklist** | Excel's *Resiliency* lists (`DisabledItems` and `CrashingAddinList`) where Excel puts add-ins it has turned off. | Yes (see the note below) |
| 4 | **COM Add-in LoadBehavior** | Whether `Hyperion.CommonAddin` is set to load when Excel starts (`LoadBehavior = 3`). | Yes, for the current user (HKCU). HKLM settings need an administrator. |
| 5 | **Microsoft Edge WebView2 Runtime** | Whether WebView2 is installed. Smart View needs it for Oracle Cloud (Fusion Cloud ERP and EPM Cloud) single sign-on and web forms. | No. Install WebView2 from Microsoft. |
| 6 | **Legacy Formula Add-in (HsTbar.xla)** | Whether the optional `HsTbar.xla` add-in is loaded. It's only needed for older workbooks that use legacy Smart View functions. | Yes. Adds it to Excel's startup add-ins. |

Each row shows **PASS** (green), **WARN** (yellow) or **FAIL** (red), with details.

---

## Requirements

- Windows 10 or 11
- Microsoft Excel 2016, 2019, 2021 or Microsoft 365 (Office version 16.0)
- Oracle Smart View for Office installed
- Windows PowerShell 5.1 (built into Windows)
- No administrator rights needed for the checks or the current-user fixes

---

## How to use it

1. **Download** `SmartView Health Check.zip` from this repository and extract it to a folder.
2. **Unblock the files.** Windows marks downloaded files as untrusted. Right-click the zip **before extracting**, choose **Properties**, tick **Unblock**, then click **OK**.
3. **Close Excel** completely.
4. **Run the tool** in either of these ways:
   - Double-click `Smart_View_ClientHealthCheck.exe`, **or**
   - Double-click `Run_SmartView_HealthCheck.bat`, which runs `SmartViewHealthCheck.ps1`.
5. Review the results.
6. If **Fix Problems** is enabled, click it to apply the available fixes, then open Excel and check the Smart View ribbon.
7. Click **Save Report As...** to save a text report you can attach to a help-desk ticket.
8. Click **Re-run Checks** any time to refresh.

---

## What "Fix Problems" changes

All fixes change **current-user registry settings only** (`HKEY_CURRENT_USER`):

| Fix | Registry change |
|-----|-----------------|
| Disabled items | Clears **all** entries under `HKCU\Software\Microsoft\Office\16.0\Excel\Resiliency\DisabledItems` and `...\CrashingAddinList` |
| LoadBehavior | Sets `HKCU\Software\Microsoft\Office\Excel\Addins\Hyperion.CommonAddin\LoadBehavior` to `3` |
| HsTbar.xla | Adds a new `OPEN`/`OPENn` value under `HKCU\Software\Microsoft\Office\16.0\Excel\Options` pointing to `HsTbar.xla` |

> ⚠️ **Please note (current version):**
> - The disabled-items fix clears Excel's **whole** disabled and crashing add-ins lists, not only the Smart View entries. Other add-ins that Excel had disabled may load again the next time Excel starts.
> - If the HsTbar.xla check can be fixed, **Fix Problems** applies that fix too, even though HsTbar.xla is optional.
> - The tool doesn't back up the registry before making changes. If you want a backup, export the keys above with `regedit` first.
>
> More targeted fixes are planned. See the [Roadmap](#roadmap).

---

## What's in the zip

| File | Purpose |
|------|---------|
| `SmartViewHealthCheck.ps1` | The PowerShell script that runs the checks, the fixes and the window. You can read all of it here. |
| `Run_SmartView_HealthCheck.bat` | Launcher. Runs the script with `-ExecutionPolicy Bypass` and a hidden console window. |
| `Smart_View_ClientHealthCheck.exe` | The same script packaged as a Windows program, for users who prefer double-clicking an `.exe`. |

---

## Troubleshooting

| Problem | What to try |
|---------|-------------|
| Windows Defender or SmartScreen blocks the `.exe` | Unsigned programs built from PowerShell scripts are often flagged. Use `Run_SmartView_HealthCheck.bat` instead, or ask IT to approve the file. |
| The `.bat` opens and closes with nothing showing | Your company may block PowerShell scripts through Group Policy. Contact IT. |
| Check 2 fails | Smart View isn't installed or the install is damaged. Reinstall Smart View for Office. |
| Check 4 fails and can't be fixed | The setting is only in HKLM (machine-wide), so changing it needs administrator rights. Ask IT. |
| The ribbon is still missing after the fixes | In Excel, go to **File → Options → Add-ins → Manage: COM Add-ins → Go** and make sure **Oracle Smart View for Office** is ticked. Also check that Smart View and Excel are the same bitness (both 32-bit or both 64-bit). |

---

## Roadmap

- [ ] Remove only the Smart View (`HsAddin.dll`) entries from Excel's disabled-items lists
- [ ] Back up registry keys automatically before any fix
- [ ] Make the HsTbar.xla fix opt-in
- [ ] Add a check that Excel and Smart View bitness match (32-bit vs 64-bit)
- [ ] Save the full report without truncation (CSV option)
- [ ] Show an error when a fix fails instead of always reporting success
- [ ] Code-sign the `.exe` and publish it through GitHub Releases

---

## Author

Built by **Wilson Chelakadan**, a finance systems professional working with Oracle Cloud ERP and EPM.

Feedback and suggestions are welcome. Please open an [issue](../../issues).

## License

Released under the [MIT License](LICENSE). It's free to use, share and modify, including at work. The software is provided "as is," without warranty. Test fixes on your own machine first.
