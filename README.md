<h1 align="center">SheetDock + StatDock</h1>
<p align="center"><b>Navigate big workbooks faster and see your numbers without leaving the sheet.</b><br>
A free, lightweight add-in for desktop Microsoft Excel on Windows.</p>

<p align="center">
  <a href="#install-or-update-2-minutes"><img alt="Install in one command" src="https://img.shields.io/badge/install-one%20command-2f6fed"></a>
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
| **Drag a statistic into a cell** | Drop any statistic onto a cell and it becomes a formula. Undo works as usual. |
| **Stays out of your way** | Hides itself over File > Print and Excel dialogs, and waits while Excel is busy calculating. |
| **One-line install and update** | One Command Prompt command removes the old version and installs the newest one. No admin rights needed. |
| **Free and open source** | MIT license. |

## Install or update (2 minutes)

1. **Close Excel.** Save your work first.
2. Open **Command Prompt** and run:

```cmd
curl.exe -f -L -o "%TEMP%\Install-SheetDock.cmd" https://raw.githubusercontent.com/Ada9digit/Excel_Sheetdock/main/Install-SheetDock.cmd && "%TEMP%\Install-SheetDock.cmd"
```

3. Open Excel. If the **SheetDock** tab is not there, go to **File → Options → Add-ins → Manage: Excel Add-ins → Go** and tick SheetDock.

To **update**, run the same line again: it removes the old version and installs the newest one.
To **uninstall**, close Excel and run `del "%APPDATA%\Microsoft\AddIns\SheetDock64-packed.xll"`.

Works on Windows with desktop Microsoft Excel. It does not need administrator rights, and it does not send your data anywhere.

## Check your version and update

Press **SheetDock → Update**. If a newer build exists it asks first, then waits until you close Excel and installs it.

Older copies have no Update button: run the install line above once. To see how recent your copy is, close Excel and run in Command Prompt:

```cmd
dir "%APPDATA%\Microsoft\AddIns\SheetDock64-packed.xll"
```

The date shown is when it was installed. Compare it with the date of the newest commit on the [commits page](https://github.com/Ada9digit/Excel_Sheetdock/commits/main). If a newer change exists, update by running the install line above again. Your Excel settings are not touched.

## How to use it

- **SheetDock pane:** open the **SheetDock** tab and press **SheetDock Pane**. Click a sheet to jump to it. Press **Excel Sheet Tabs** to hide or show Excel's own tab strip. Tabs are visible by default, your choice is remembered, and saved files keep their tabs visible.
- **Quick Stats:** press **Quick Stats**, then select some cells. Average, Count, Sum, Min and Max show in the status bar.
- **Make a formula from a statistic:** drag a statistic from the status bar onto a cell. The cell gets the matching formula, for example `=SUM(A1:D12)`.
- **Keyboard:** press Alt, then Y, then P (pane), T (sheet tabs), Q (Quick Stats) H (guide) or U (update).

## Troubleshooting

- **The SheetDock tab is missing:** enable it in **File → Options → Add-ins → Manage: Excel Add-ins → Go**.
- **Excel says the file is blocked:** close Excel, right-click `%APPDATA%\Microsoft\AddIns\SheetDock64-packed.xll`, choose **Properties**, tick **Unblock**, then reopen Excel. The installer normally does this for you.
- **The installer says Excel is running:** close every Excel window (check the Task Manager too) and run it again. It never closes Excel for you.
- **Download failed:** check your internet connection and run the line again.
- **Quick Stats hides while printing:** this is on purpose; it comes back when you return to the worksheet.

Something else not working? [Open an issue](https://github.com/Ada9digit/Excel_Sheetdock/issues/new) and say which Excel version you use.

## License

[MIT](LICENSE).
