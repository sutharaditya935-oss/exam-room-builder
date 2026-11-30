// Exam Room Builder - single-file launcher.
// The whole app (ExamBuilder.ps1, the student room template, README, samples) is embedded in this .exe.
// On start it unpacks them to %LOCALAPPDATA%\ExamRoomBuilder\app-<fingerprint>\ (only once per version)
// and opens the app window with Windows' own PowerShell - no console window, no .bat.
// Build with build.ps1 (uses the C# compiler that comes with Windows / .NET Framework 4).
using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Security.Cryptography;
using System.Windows.Forms;

[assembly: AssemblyTitle("Exam Room Builder")]
[assembly: AssemblyProduct("Exam Room Builder")]
[assembly: AssemblyDescription("Create exam rooms and GMIU question papers")]
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyFileVersion("1.0.0.0")]

static class Program
{
    const string AppTitle = "Exam Room Builder";

    [STAThread]
    static int Main(string[] args)
    {
        try
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            string[] names = asm.GetManifestResourceNames();
            Array.Sort(names, StringComparer.Ordinal);

            // fingerprint of the embedded files: a newer .exe unpacks into a fresh folder
            string fp;
            using (SHA256 sha = SHA256.Create())
            {
                foreach (string n in names)
                {
                    if (!n.StartsWith("app/")) continue;
                    byte[] nb = System.Text.Encoding.UTF8.GetBytes(n);
                    sha.TransformBlock(nb, 0, nb.Length, null, 0);
                    using (Stream s = asm.GetManifestResourceStream(n))
                    using (MemoryStream ms = new MemoryStream())
                    {
                        s.CopyTo(ms);
                        byte[] b = ms.ToArray();
                        sha.TransformBlock(b, 0, b.Length, null, 0);
                    }
                }
                sha.TransformFinalBlock(new byte[0], 0, 0);
                fp = BitConverter.ToString(sha.Hash).Replace("-", "").Substring(0, 12).ToLowerInvariant();
            }

            string baseDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ExamRoomBuilder");
            string root = Path.Combine(baseDir, "app-" + fp);
            string marker = Path.Combine(root, ".complete");
            if (!File.Exists(marker))
            {
                foreach (string n in names)
                {
                    if (!n.StartsWith("app/")) continue;
                    string rel = n.Substring(4).Replace('/', Path.DirectorySeparatorChar);
                    string dest = Path.Combine(root, rel);
                    Directory.CreateDirectory(Path.GetDirectoryName(dest));
                    using (Stream s = asm.GetManifestResourceStream(n))
                    using (FileStream f = File.Create(dest))
                    {
                        s.CopyTo(f);
                    }
                }
                File.WriteAllText(marker, DateTime.Now.ToString("o"));
            }

            // sample exams where faculty can find them: Documents\Exam Room Builder\Samples (never overwritten)
            try
            {
                string docs = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), AppTitle);
                string samplesSrc = Path.Combine(root, "Samples");
                if (Directory.Exists(samplesSrc))
                {
                    string samplesDst = Path.Combine(docs, "Samples");
                    Directory.CreateDirectory(samplesDst);
                    foreach (string f in Directory.GetFiles(samplesSrc))
                    {
                        string d = Path.Combine(samplesDst, Path.GetFileName(f));
                        if (!File.Exists(d)) File.Copy(f, d);
                    }
                }
                string readme = Path.Combine(root, "README.txt");
                string readmeDst = Path.Combine(docs, "README.txt");
                if (File.Exists(readme)) File.Copy(readme, readmeDst, true);
            }
            catch { /* samples are a convenience only */ }

            string ps = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), @"WindowsPowerShell\v1.0\powershell.exe");
            ProcessStartInfo psi = new ProcessStartInfo(ps,
                "-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File \"" + Path.Combine(root, "ExamBuilder.ps1") + "\"");
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;
            psi.WorkingDirectory = root;
            Process.Start(psi);
            return 0;
        }
        catch (Exception ex)
        {
            MessageBox.Show(AppTitle + " could not start:\n\n" + ex.Message, AppTitle, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }
    }
}
