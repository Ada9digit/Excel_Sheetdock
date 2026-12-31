using System;
using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using Excel = Microsoft.Office.Interop.Excel;

namespace SheetDock
{
    [ComVisible(true)]
    public class SheetDockRibbon : ExcelRibbon
    {
        public override string GetCustomUI(string RibbonID)
        {
            return @"<?xml version=""1.0"" encoding=""UTF-8""?>
<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">
  <ribbon>
    <tabs>
      <tab id=""SheetDockTab"" label=""SheetDock"" keytip=""Y"">
        <group id=""SheetDockNavGroup"" label=""Sheets"">
          <button id=""btnTogglePane""
                  label=""SheetDock Pane""
                  size=""large""
                  getImage=""GetIcon""
                  keytip=""P""
                  onAction=""OnTogglePane""
                  screentip=""SheetDock pane (show / hide)""
                  supertip=""Dockable list of every worksheet with chips for quick switching, folders, and sheet actions.""/>
          <button id=""btnToggleTabs""
                  label=""Excel Sheet Tabs""
                  size=""large""
                  getImage=""GetIcon""
                  keytip=""T""
                  onAction=""OnToggleTabs""
                  screentip=""Excel's built-in sheet tabs (show / hide)""
                  supertip=""Hide or show the native tab strip at the bottom. Your choice is remembered; saved files always keep their sheet tabs visible.""/>
        </group>
        <group id=""SheetDockStatGroup"" label=""Statistics"">
          <button id=""btnToggleStats""
                  label=""Quick Stats""
                  size=""large""
                  imageMso=""AutoSum""
                  keytip=""Q""
                  onAction=""OnToggleStats""
                  screentip=""Quick Stats (show / hide)""
                  supertip=""Live selection statistics in the status bar. Drag any statistic onto a cell to turn it into a formula.""/>
        </group>
        <group id=""SheetDockHelpGroup"" label=""Help"">
          <button id=""btnUpdate""
                  label=""Update""
                  size=""large""
                  getImage=""GetIcon""
                  keytip=""U""
                  onAction=""OnUpdate""
                  screentip=""Check for a new version""
                  supertip=""Checks GitHub for a newer build and installs it after you close Excel.""/>
          <button id=""btnHelp""
                  label=""Guide""
                  size=""large""
                  imageMso=""Help""
                  keytip=""H""
                  onAction=""OnOpenHelp""
                  screentip=""Guide and latest version""
                  supertip=""Open the SheetDock project page: features, the one-line update command, and release notes.""/>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";
        }

        // Own icons (drawn in code): the built-in imageMso names used before did not render in this Excel.
        public System.Drawing.Bitmap GetIcon(IRibbonControl control)
        {
            var bmp = new System.Drawing.Bitmap(32, 32, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (var g = System.Drawing.Graphics.FromImage(bmp))
            using (var pen = new System.Drawing.Pen(System.Drawing.Color.FromArgb(76, 154, 255), 2f))
            using (var blue = new System.Drawing.SolidBrush(System.Drawing.Color.FromArgb(76, 154, 255)))
            using (var white = new System.Drawing.SolidBrush(System.Drawing.Color.White))
            {
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                g.Clear(System.Drawing.Color.Transparent);
                if (control.Id == "btnTogglePane")
                {
                    // window with a docked list on the left
                    g.DrawRectangle(pen, 3, 4, 25, 23);
                    g.FillRectangle(blue, 3, 4, 10, 23);
                    for (int y = 9; y <= 21; y += 6) g.FillRectangle(white, 5, y, 6, 2);
                }
                else if (control.Id == "btnUpdate")
                {
                    // download arrow above a tray
                    g.FillRectangle(blue, 13, 4, 6, 12);
                    g.FillPolygon(blue, new[] { new System.Drawing.Point(7, 15), new System.Drawing.Point(25, 15), new System.Drawing.Point(16, 23) });
                    g.FillRectangle(blue, 5, 26, 22, 3);
                }
                else
                {
                    // worksheet area with the tab strip at the bottom
                    g.DrawRectangle(pen, 3, 4, 25, 16);
                    g.FillRectangle(blue, 3, 23, 8, 5);
                    g.DrawRectangle(pen, 13, 23, 7, 4);
                    g.DrawRectangle(pen, 22, 23, 6, 4);
                }
            }
            return bmp;
        }

        public void OnTogglePane(IRibbonControl control)
        {
            try { CombinedAddIn.TogglePane(); }
            catch (Exception ex)
            {
                System.Windows.Forms.MessageBox.Show(
                    "Error toggle pane:\n" + ex.GetType().Name + "\n" + ex.Message,
                    "SheetDock");
            }
        }

        public void OnToggleTabs(IRibbonControl control)
        {
            try
            {
                CombinedAddIn.ToggleSheetTabs();
            }
            catch (Exception ex)
            {
                System.Windows.Forms.MessageBox.Show(
                    "Error toggle tabs:\n" + ex.GetType().Name + "\n" + ex.Message,
                    "SheetDock");
            }
        }

        public void OnUpdate(IRibbonControl control) => Updater.Run();

        public void OnOpenHelp(IRibbonControl control)
        {
            try
            {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                {
                    FileName = "https://github.com/Ada9digit/Excel_Sheetdock#readme",
                    UseShellExecute = true
                });
            }
            catch (Exception ex)
            {
                System.Windows.Forms.MessageBox.Show(
                    "Could not open the project page.\n" + ex.GetType().Name + "\n" + ex.Message,
                    "SheetDock");
            }
        }

        public void OnToggleStats(IRibbonControl control)
        {
            try
            {
                // StatDock remains a separate module, but its control is unified
                // on the SheetDock ribbon through an Excel-DNA command.
                ((Excel.Application)ExcelDnaUtil.Application).Run("StatDock_Toggle");
            }
            catch (Exception ex)
            {
                System.Windows.Forms.MessageBox.Show(
                    "Quick Stats is not available.\n" + ex.GetType().Name + "\n" + ex.Message,
                    "SheetDock");
            }
        }
    }
}
