using System;
using System.IO;
using System.Reflection;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Security.Cryptography;
using System.Windows.Forms;
using System.Runtime.InteropServices;

[assembly: AssemblyVersion("1.1.0.0")]
[assembly: AssemblyProduct("M365 Out of Office Manager")]
internal static class Launcher {
    const string Title = "M365 Out of Office Manager";
    static readonly string Root = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "App");
    static readonly bool German = CultureInfo.CurrentUICulture.TwoLetterISOLanguageName == "de";
    static string T(string de, string en) { return German ? de : en; }

    [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
    static extern uint GetFileAttributesW(string name);

    static bool Marked(string path) {
        if (GetFileAttributesW(path + ":Zone.Identifier") != UInt32.MaxValue) return true;
        // File attributes on alternate streams are not supported on every volume.
        using (var stream = CreateFileW(path + ":Zone.Identifier", 0, 7, IntPtr.Zero, 3, 0, IntPtr.Zero))
            return !stream.IsInvalid;
    }

    [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
    static extern Microsoft.Win32.SafeHandles.SafeFileHandle CreateFileW(string path, uint access, uint share,
        IntPtr security, uint mode, uint flags, IntPtr template);

    static List<string> Verify() {
        var pending = new List<string>();
        using (var manifest = new StreamReader(Assembly.GetExecutingAssembly().GetManifestResourceStream("files")))
        using (var sha = SHA256.Create()) {
            string line;
            while ((line = manifest.ReadLine()) != null) {
                var name = line.Substring(65);
                var path = Path.Combine(Root, name);
                if ((File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0 ||
                    BitConverter.ToString(sha.ComputeHash(File.ReadAllBytes(path))).Replace("-", "") != line.Substring(0,64))
                    throw new Exception(T("Datei stimmt nicht mit dem Paket überein: ", "Package mismatch: ") + name);
                if (name.EndsWith(".ps1") && Marked(path)) pending.Add(name);
            }
        }
        return pending;
    }

    static void Run(string arguments) {
        var start = new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, @"WindowsPowerShell\v1.0\powershell.exe"),
            "-NoLogo -NoProfile -NonInteractive -STA " + arguments);
        start.WorkingDirectory = Root;
        start.UseShellExecute = false;
        start.CreateNoWindow = true;
        start.RedirectStandardError = true;
        using (var process = Process.Start(start)) {
            var error = process.StandardError.ReadToEnd();
            process.WaitForExit();
            if (process.ExitCode != 0) throw new Exception(error.Length > 0 ? error : "PowerShell: " + process.ExitCode);
        }
    }

    [STAThread]
    static int Main() {
        Application.EnableVisualStyles();
        try {
            var files = Verify();
            if (files.Count > 0) {
                var text = T("Die Prüfsummen stimmen mit dem Starter überein.\nNur bei vertrauenswürdiger Quelle fortfahren.\n\nDownload-Markierung dieser Dateien entfernen?",
                    "Checksums match the launcher. Continue only if you trust the source.\n\nUnblock these downloaded files?");
                if (MessageBox.Show(text + "\n\n" + String.Join("\n", files), Title, MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return 2;
                Verify();
                Run("-Command \"$ErrorActionPreference='Stop'; Unblock-File -LiteralPath '"
                    + String.Join("','", files) + "'\"");
                if (Verify().Count != 0) throw new Exception(T("Freigabe fehlgeschlagen.", "Could not unblock files."));
            }
            Run("-ExecutionPolicy RemoteSigned -File .\\Start.ps1");
            return 0;
        } catch (Exception ex) {
            MessageBox.Show(ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }
    }
}
