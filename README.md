<h1 align="center">SheetDock + StatDock</h1>
<p align="center"><b>Navigate big workbooks faster and see your numbers without leaving the sheet.</b><br>
A free, lightweight add-in for desktop Microsoft Excel on Windows.</p>

<p align="center">
  <a href="#quick-install--update-command-prompt"><img alt="Install in one command" src="https://img.shields.io/badge/install-one%20command-2f6fed"></a>
  <img alt="Windows + Excel desktop" src="https://img.shields.io/badge/Windows-Excel%20desktop-217346">
  <img alt="No admin rights" src="https://img.shields.io/badge/admin%20rights-not%20needed-8250df">
  <a href="LICENSE"><img alt="MIT license" src="https://img.shields.io/badge/license-MIT-blue"></a>
</p>

![SheetDock in Excel: ribbon tab, sheet pane, live Quick Stats in the status bar, and a statistic being dropped into a cell as a formula](docs/images/screenshot.png)
<sub>SheetDock running in desktop Excel (dark theme): the SheetDock ribbon tab, the sheet pane on the left, Quick Stats in the status bar, and a statistic dragged onto a cell (`=SUM(A1:D12)`).</sub>

## Why you will like it

| | |
| --- | --- |
| **Jump to any sheet in one click** | A dockable pane lists every worksheet. No more scrolling a crowded tab strip in workbooks with dozens of sheets. |
| **Numbers at a glance** | Select cells and Average, Count, Sum, Min and Max appear in the status bar, live, with no extra window. |
| **Drag a statistic into a cell** | Drop any statistic onto a cell and it becomes a formula. Undo works because it uses Excel's own Paste. |
| **Stays out of your way** | Hides itself over File > Print and Excel dialogs, and waits while Excel is busy calculating. |
| **One-line install and update** | One Command Prompt command removes the old version and installs the newest build. No admin rights, no Node.js, no .NET SDK. |
| **Free and open source** | MIT license. Read the code, build it yourself, or send a pull request. |

## Ribbon

A **SheetDock** tab with three small groups: **Sheets** (SheetDock pane, Excel sheet tabs on/off), **Statistics** (Quick Stats), and **Help** (this page). Every button has a keyboard shortcut: press Alt, then Y (the SheetDock tab), then P, T, Q or H.

## Quick install / update (Command Prompt)

GitHub Actions builds the add-in on every push to `main` and publishes the result as the `latest` build. This script downloads that finished build (not the source), removes the old version, and installs the new one. Excel must be closed. No Node.js, .NET SDK or administrator rights are needed.

```cmd
curl.exe -L -o Install-SheetDock.cmd "https://raw.githubusercontent.com/Ada9digit/Excel_Sheetdock/main/Install-SheetDock.cmd"
Install-SheetDock.cmd
```

Then open Excel and enable SheetDock in **File → Options → Add-ins → Manage: Excel Add-ins → Go**. Run the same two lines again for every later update. To only uninstall, close Excel and run `del "%APPDATA%\Microsoft\AddIns\SheetDock64-packed.xll"`.

## Get the add-in without installing npm

A GitHub Actions workflow builds the add-in on a Windows runner and uploads the packaged `.xll` files as an artifact. A successful build has been produced by this workflow.

1. Open [Build Excel add-in on GitHub Actions](https://github.com/Ada9digit/Excel_Sheetdock/actions/workflows/build-addin.yml).
2. Select the latest successful **Build Excel add-in** run.
3. Under **Artifacts**, download `SheetDock-Excel-AddIn`.
4. Extract the ZIP archive and locate the packaged `.xll` file.
5. In desktop Excel, open **File → Options → Add-ins**.
6. At **Manage: Excel Add-ins**, select **Go → Browse**, then choose the extracted `.xll` file.
7. Confirm that the SheetDock/StatDock add-in is enabled.

The workflow artifact is retained for 14 days. If no recent artifact is available, open the workflow page and use **Run workflow**.

## Features

### SheetDock

- Shows workbook worksheets in a dockable navigation pane.
- Displays worksheet navigation controls as chips.
- Provides quick switching between worksheets.
- Uses a visual theme aligned with StatDock.

### StatDock

- Displays statistics for the current Excel selection in the status bar.
- Uses event-driven refresh with debounce.
- Polls selectively for changes that may not raise an Excel event, such as filtering or hiding rows.
- Respects Excel's `DisplayStatusBar` setting.
- Suspends or delays refreshes during startup, mouse operations, and periods when Excel is busy or calculating.
- Uses Excel's native Paste command for formula insertion so undo remains managed by Excel.

## Requirements

- Windows desktop.
- Microsoft Excel desktop.
- The project targets .NET Framework 4.8.
- The GitHub Actions build uses a Windows runner; npm and Node.js are not required to download the Actions artifact.

## Build locally (optional)

For a local build, use Windows and [Node.js](https://nodejs.org/) 16 or later. The project has no npm package dependencies, so `npm install` is not required.

```powershell
npm run build
```

The build script uses the .NET SDK to compile the .NET Framework 4.8 project. If `dotnet` is not available on PATH, the script can download a portable SDK into `.dotnet\` (internet access required).

Other scripts:

```powershell
npm run rebuild          # clean and build; stops safely if Excel is still open
npm run rebuild:install  # rebuild, then run Installer.bat
npm run clean            # remove generated build output
```

**Important:** `npm run rebuild` and `npm run rebuild:install` do not terminate Excel. They stop with an error if Excel is still running; save your work and close Excel before retrying. Force termination is available only through the explicit `node scripts/build.js --clean --kill-excel` command, and should be used only after saving all workbooks. `Installer.bat` is a per-user installer: it checks that Excel is closed, does not terminate Excel, and does not request administrator privileges.

## How StatDock refreshes

StatDock separates three responsibilities:

1. **Debounce:** merges consecutive Excel events before a full statistics capture.
2. **Track:** keeps the status-bar strip positioned and visible without performing a full COM statistics read.
3. **Poll:** detects selected changes, such as filtering or hidden rows, that may not raise an Excel event.

The refresh gate in `StatHost` prevents nested captures while Excel is processing related events. It uses update-running, event-mute, filter-settle, poll, and busy-retry timing guards.

## Native Paste and undo

Formula insertion uses the clipboard and Excel's native `CommandBars.ExecuteMso("Paste")` command rather than assigning directly to `Range.Formula`. This design is intended to keep the operation in Excel's native undo history.

Before and after the operation, StatDock uses `StatHost.BeginExternalEdit()` and `StatHost.EndExternalEdit(250)` to hold back refreshes while Excel raises related events.

The implementation is in `StatDock/Core/Commands.cs`. Validate undo and redo in your Excel version and workbook before relying on a workflow.

## Troubleshooting

### The add-in does not load

- Confirm that the extracted `.xll` file matches the Excel installation and that Excel Add-ins lists it as enabled.
- If Windows blocks the downloaded file, close Excel, open the file's Properties, and use **Unblock** if that option is present.
- Reopen Excel and check the Add-ins list.

### The build fails because an XLL is in use

Close Excel before rebuilding. If a previous Excel process is still holding the file, save all work and close that process before cleaning `bin` and `obj`.

### Excel appears to keep refreshing after formula paste

The native Paste operation can raise Activate, Select, Change, and Calculate events. Confirm that the current `Commands.PasteFormulaNative()` path still calls `BeginExternalEdit()` and `EndExternalEdit(250)`. Do not remove the refresh mute/settle logic without testing the full paste workflow.

### Compiler error CS0656 involving Microsoft.CSharp.RuntimeBinder

Do not reintroduce `dynamic` for `CommandBars.ExecuteMso` in `Commands.cs`. The current implementation uses reflection to avoid a runtime-binder dependency.

## Project structure

```text
SheetDock/
├── CombinedAddIn.cs
├── Ribbon/
├── SheetDock/
│   └── Navigation/
│       └── NavigatorPane.cs
└── StatDock/
    ├── Core/
    │   ├── Commands.cs
    │   ├── StatEngine.cs
    │   └── StatHost.cs
    └── UI/
        └── StatBar.cs
```

| File | Responsibility |
| --- | --- |
| `CombinedAddIn.cs` | Excel-DNA add-in entry point |
| `SheetDock/Navigation/NavigatorPane.cs` | Worksheet navigation pane |
| `StatDock/Core/Commands.cs` | StatDock commands and native formula paste |
| `StatDock/Core/StatEngine.cs` | Selection capture and statistics calculation |
| `StatDock/Core/StatHost.cs` | Lifecycle, refresh scheduling, debounce, and polling |
| `StatDock/UI/StatBar.cs` | Status-bar interface |

## Manual test checklist

These checks should be run in desktop Excel after installing a new build:

- [ ] Add-in loads and its ribbon appears.
- [ ] SheetDock switches between worksheets.
- [ ] StatDock appears in the status bar.
- [ ] Selection changes refresh the displayed statistics.
- [ ] Filtering and hiding/unhiding rows refresh the displayed statistics.
- [ ] Formula drag/paste completes without a repeated refresh loop.
- [ ] Excel's native Undo and Redo behave as expected.
- [ ] Excel remains responsive during calculation and paste operations.

## License

[MIT](LICENSE).
