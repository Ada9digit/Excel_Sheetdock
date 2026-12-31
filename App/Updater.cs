using System;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Reflection;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace SheetDock
{
    /// <summary>
    /// "Update" button: compares this build number with the latest GitHub release and, if the user
    /// agrees, starts the installer. The installer waits until Excel is closed; Excel is never killed.
    /// </summary>
    internal static class Updater
    {
        private const string ReleaseApi = "https://api.github.com/repos/Ada9digit/Excel_Sheetdock/releases/latest";
        private const string InstallerUrl = "https://raw.githubusercontent.com/Ada9digit/Excel_Sheetdock/main/Install-SheetDock.cmd";
        private const string Title = "SheetDock";

        /// <summary>Build number stamped by CI (version 1.0.N). 0 = built by hand.</summary>
        public static int CurrentBuild
        {
            get { return Math.Max(0, Assembly.GetExecutingAssembly().GetName().Version.Build); }
        }

        /// <summary>Build number from the release title "Build N". 0 = not found.</summary>
        internal static int ParseBuild(string releaseJson)
        {
            var m = Regex.Match(releaseJson ?? "", "\"name\"\\s*:\\s*\"Build (\\d+)\"");
            return m.Success && int.TryParse(m.Groups[1].Value, out int n) ? n : 0;
        }

        public static void Run()
        {
            try
            {
                ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
                int latest = ParseBuild(Download(ReleaseApi));
                int current = CurrentBuild;

                if (latest == 0)
                {
                    Info("Could not read the latest build number. Try again later.");
                    return;
                }
                if (latest <= current)
                {
                    Info("You are up to date (build " + current + ").");
                    return;
                }

                var answer = MessageBox.Show(
                    "Build " + latest + " is available (yours: " + (current == 0 ? "unknown" : current.ToString()) + ").\n\n" +
                    "Install it? A small window will wait until you save your work and close Excel.",
                    Title, MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (answer != DialogResult.Yes) return;

                string script = Path.Combine(Path.GetTempPath(), "Install-SheetDock.cmd");
                // cmd.exe needs CRLF line endings; the raw file from GitHub may use LF.
                File.WriteAllText(script, Download(InstallerUrl).Replace("\r\n", "\n").Replace("\n", "\r\n"));
                Process.Start(new ProcessStartInfo
                {
                    FileName = "cmd.exe",
                    Arguments = "/c \"\"" + script + "\" /wait\"",
                    UseShellExecute = true
                });
            }
            catch (Exception ex)
            {
                Info("Update failed. Check your internet connection.\n" + ex.Message);
            }
        }

        private static string Download(string url)
        {
            var request = (HttpWebRequest)WebRequest.Create(url);
            request.UserAgent = "SheetDock";
            request.Timeout = 10000;
            request.ReadWriteTimeout = 10000;
            using (var response = request.GetResponse())
            using (var reader = new StreamReader(response.GetResponseStream()))
                return reader.ReadToEnd();
        }

        private static void Info(string text)
        {
            MessageBox.Show(text, Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }
}
