// CoolWord Setup - Trinh cai dat & go bo doc lap (single-file EXE) cho CoolWord.
// Bien dich bang csc.exe (.NET Framework 4.x) voi WinForms thuan, khong phu thuoc WPF hay tien trinh con.

using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle("CoolWord Setup - Trình Cài Đặt CoolWord")]
[assembly: AssemblyDescription("Bộ cài đặt độc lập Add-in CoolWord cho Microsoft Word 2010 - 2024 / 365")]
[assembly: AssemblyProduct("CoolWord Add-in Setup")]
[assembly: AssemblyCompany("CoolWord Project")]
[assembly: AssemblyCopyright("Copyright © CoolWord 2026")]
[assembly: AssemblyVersion("1.1.0.0")]
[assembly: AssemblyFileVersion("1.1.0.0")]
[assembly: ComVisible(false)]

namespace CoolWord.Setup
{
    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            bool silent = false;
            bool doUninstall = false;
            string customDir = null;

            if (args != null)
            {
                for (int i = 0; i < args.Length; i++)
                {
                    string raw = args[i];
                    if (string.IsNullOrWhiteSpace(raw)) continue;
                    string a = raw.Trim().ToLowerInvariant();
                    if (a == "/s" || a == "/silent" || a == "-silent" || a == "/quiet" || a == "-quiet" || a == "/q")
                    {
                        silent = true;
                    }
                    else if (a == "--install" || a == "/install" || a == "-install")
                    {
                        silent = true;
                    }
                    else if (a == "--uninstall" || a == "/uninstall" || a == "-uninstall" || a == "/u" || a == "/remove")
                    {
                        doUninstall = true;
                        if (a == "--uninstall") silent = true;
                    }
                    else if (!a.StartsWith("/") && !a.StartsWith("-") && string.IsNullOrEmpty(customDir))
                    {
                        customDir = raw.Trim();
                    }
                }
            }

            if (silent)
            {
                return RunSilent(doUninstall, customDir);
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new SetupForm(doUninstall, customDir));
            return 0;
        }

        private static int RunSilent(bool uninstall, string customDir)
        {
            try
            {
                if (CoolWordInstallerEngine.GetRunningWordProcesses().Length > 0)
                {
                    Console.Error.WriteLine("LOI: Microsoft Word dang mo. Hay dong tat ca cua so Word truoc khi cai dat/go bo.");
                    return 2;
                }

                string targetDir = string.IsNullOrWhiteSpace(customDir)
                    ? CoolWordInstallerEngine.ResolveExistingInstallDirOrDefault()
                    : Path.GetFullPath(customDir);

                if (uninstall)
                {
                    CoolWordInstallerEngine.Uninstall(targetDir, null);
                    Console.WriteLine("Da go bo CoolWord thanh cong.");
                }
                else
                {
                    CoolWordInstallerEngine.Install(targetDir, true, false, null);
                    Console.WriteLine("Da cai dat CoolWord thanh cong vao: " + targetDir);
                }
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("LOI: " + ex.Message);
                return 1;
            }
        }
    }

    internal sealed class InstallStatus
    {
        public bool FilesPresent;
        public bool RegistryPresent;
        public string InstalledDir;
        public string InstalledVersion;
        public int WordProcessCount;
        public bool IsInstalled { get { return FilesPresent && RegistryPresent; } }
    }

    internal static class CoolWordInstallerEngine
    {
        public const string AddInProgId = "CoolWord.AddIn";
        public const string AddInClsid = "{4D7E9A11-8B2C-4F6D-9E3A-1C2B3D4E5F6A}";
        public const string AddInClassName = "CoolWord.AddIn.CoolWordAddIn";

        public const string TaskPaneProgId = "CoolWord.TaskPaneHost";
        public const string TaskPaneClsid = "{7C5E8A12-3D4F-4E9B-8A1C-2F3E4D5C6B7A}";
        public const string TaskPaneClassName = "CoolWord.AddIn.TaskPaneHost";

        public const string AsmVersion = "1.0.0.0";
        public const string AsmFullName = "CoolWord, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null";
        public const string DisplayVersion = "1.1.0";

        private const string WordAddInRegPath = @"Software\Microsoft\Office\Word\Addins\" + AddInProgId;
        private const string DotNetCategoryGuid = "{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}";
        private const string UninstallSubKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\CoolWord";

        public static string DefaultInstallDir
        {
            get
            {
                return Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "CoolWord");
            }
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool DeleteFileW(string lpFileName);

        private static void UnblockFile(string filePath)
        {
            try { DeleteFileW(filePath + ":Zone.Identifier"); } catch { }
        }

        private static RegistryView[] GetViews()
        {
            if (Environment.Is64BitOperatingSystem)
            {
                return new[] { RegistryView.Registry64, RegistryView.Registry32 };
            }
            return new[] { RegistryView.Default };
        }

        public static Process[] GetRunningWordProcesses()
        {
            try { return Process.GetProcessesByName("WINWORD"); }
            catch { return new Process[0]; }
        }

        public static string ResolveExistingInstallDirOrDefault()
        {
            foreach (RegistryView view in GetViews())
            {
                try
                {
                    using (RegistryKey root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
                    using (RegistryKey uninst = root.OpenSubKey(UninstallSubKey, false))
                    {
                        if (uninst != null)
                        {
                            string loc = uninst.GetValue("InstallLocation") as string;
                            if (!string.IsNullOrWhiteSpace(loc)) return loc;
                        }
                    }

                    using (RegistryKey root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
                    using (RegistryKey inproc = root.OpenSubKey(@"Software\Classes\CLSID\" + AddInClsid + @"\InprocServer32", false))
                    {
                        if (inproc != null)
                        {
                            string cb = inproc.GetValue("CodeBase") as string;
                            if (!string.IsNullOrWhiteSpace(cb))
                            {
                                Uri u;
                                if (Uri.TryCreate(cb, UriKind.Absolute, out u) && u.IsFile)
                                {
                                    string dir = Path.GetDirectoryName(u.LocalPath);
                                    if (!string.IsNullOrWhiteSpace(dir)) return dir;
                                }
                            }
                        }
                    }
                }
                catch { }
            }
            return DefaultInstallDir;
        }

        public static InstallStatus GetStatus(string dir)
        {
            var st = new InstallStatus();
            st.InstalledDir = string.IsNullOrWhiteSpace(dir) ? ResolveExistingInstallDirOrDefault() : dir;
            string dllPath = Path.Combine(st.InstalledDir, "CoolWord.dll");
            st.FilesPresent = File.Exists(dllPath);

            if (st.FilesPresent)
            {
                try
                {
                    FileVersionInfo fvi = FileVersionInfo.GetVersionInfo(dllPath);
                    st.InstalledVersion = string.IsNullOrEmpty(fvi.FileVersion) ? DisplayVersion : fvi.FileVersion;
                }
                catch
                {
                    st.InstalledVersion = DisplayVersion;
                }
            }

            foreach (RegistryView view in GetViews())
            {
                try
                {
                    using (RegistryKey root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
                    using (RegistryKey ak = root.OpenSubKey(WordAddInRegPath, false))
                    using (RegistryKey ck = root.OpenSubKey(@"Software\Classes\CLSID\" + AddInClsid, false))
                    {
                        if (ak != null && ck != null)
                        {
                            object lb = ak.GetValue("LoadBehavior");
                            if (lb != null && Convert.ToInt32(lb) == 3)
                            {
                                st.RegistryPresent = true;
                                break;
                            }
                        }
                    }
                }
                catch { }
            }

            st.WordProcessCount = GetRunningWordProcesses().Length;
            return st;
        }

        public static void Install(string installDir, bool createShortcuts, bool launchWord, Action<int, string> report)
        {
            if (string.IsNullOrWhiteSpace(installDir))
            {
                throw new ArgumentException("Đường dẫn thư mục cài đặt không hợp lệ.");
            }

            string targetDir = Path.GetFullPath(installDir);
            Action<int, string> log = delegate(int pct, string msg)
            {
                if (report != null) report(pct, msg);
            };

            log(10, "Đang chuẩn bị thư mục cài đặt...");
            Directory.CreateDirectory(targetDir);
            Directory.CreateDirectory(Path.Combine(targetDir, "AddIn"));

            log(30, "Đang giải nén CoolWord.dll & thư viện phụ trợ...");
            string dllPath = Path.Combine(targetDir, "CoolWord.dll");
            string qrPath = Path.Combine(targetDir, "QRCoder.dll");
            string studioPath = Path.Combine(targetDir, "CoolWord.Studio.exe");
            string ribbonPath = Path.Combine(targetDir, "AddIn", "Ribbon.xml");

            ExtractEmbeddedGzip("CoolWord.Setup.Payload.CoolWord.dll.gz", dllPath);
            ExtractEmbeddedGzip("CoolWord.Setup.Payload.QRCoder.dll.gz", qrPath);
            ExtractEmbeddedGzip("CoolWord.Setup.Payload.CoolWord.Studio.exe.gz", studioPath);
            ExtractEmbeddedGzip("CoolWord.Setup.Payload.Ribbon.xml.gz", ribbonPath);

            log(55, "Đang sao chép trình quản lý gỡ cài đặt...");
            string installedSetupPath = Path.Combine(targetDir, "CoolWord_Setup.exe");
            CopySelfSetupIfDifferent(installedSetupPath);

            log(75, "Đang đăng ký COM Add-in trực tiếp cho Word (32-bit & 64-bit)...");
            UnregisterAddIn();
            RegisterAddIn(dllPath);
            RegisterWindowsUninstallEntry(targetDir, installedSetupPath);

            if (createShortcuts)
            {
                log(90, "Đang tạo lối tắt CoolWord Studio...");
                CreateAppShortcuts(targetDir, studioPath);
            }

            if (launchWord)
            {
                try { Process.Start("winword.exe"); } catch { }
            }

            log(100, "Đã cài đặt CoolWord " + DisplayVersion + " thành công!");
        }

        public static void Uninstall(string installDir, Action<int, string> report)
        {
            string targetDir = string.IsNullOrWhiteSpace(installDir)
                ? ResolveExistingInstallDirOrDefault()
                : Path.GetFullPath(installDir);

            Action<int, string> log = delegate(int pct, string msg)
            {
                if (report != null) report(pct, msg);
            };

            log(25, "Đang hủy đăng ký COM Add-in khỏi Microsoft Word...");
            UnregisterAddIn();

            log(50, "Đang xóa thông tin gỡ cài đặt Windows...");
            RemoveWindowsUninstallEntry();

            log(75, "Đang xóa lối tắt và tệp chương trình...");
            DeleteShortcuts();
            RemoveInstallDirectory(targetDir);

            log(100, "Đã gỡ bỏ CoolWord hoàn toàn khỏi máy tính.");
        }

        private static void ExtractEmbeddedGzip(string resourceName, string targetFilePath)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            using (Stream resStream = asm.GetManifestResourceStream(resourceName))
            {
                if (resStream == null)
                {
                    throw new FileNotFoundException("Không tìm thấy tài nguyên đóng gói: " + resourceName);
                }

                using (GZipStream gz = new GZipStream(resStream, CompressionMode.Decompress))
                using (FileStream fs = new FileStream(targetFilePath, FileMode.Create, FileAccess.Write, FileShare.None))
                {
                    byte[] buffer = new byte[8192];
                    int read;
                    while ((read = gz.Read(buffer, 0, buffer.Length)) > 0)
                    {
                        fs.Write(buffer, 0, read);
                    }
                }
            }
            UnblockFile(targetFilePath);
        }

        private static void CopySelfSetupIfDifferent(string installedSetupPath)
        {
            try
            {
                string currentExe = Process.GetCurrentProcess().MainModule.FileName;
                if (!string.Equals(Path.GetFullPath(currentExe), Path.GetFullPath(installedSetupPath), StringComparison.OrdinalIgnoreCase))
                {
                    File.Copy(currentExe, installedSetupPath, true);
                    UnblockFile(installedSetupPath);
                }
            }
            catch { }
        }

        private static void RegisterAddIn(string dllPath)
        {
            string codeBase = new Uri(Path.GetFullPath(dllPath)).AbsoluteUri;
            foreach (RegistryView view in GetViews())
            {
                using (RegistryKey root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
                {
                    RegisterComClass(root, AddInProgId, AddInClsid, AddInClassName, codeBase, false);
                    RegisterComClass(root, TaskPaneProgId, TaskPaneClsid, TaskPaneClassName, codeBase, true);

                    using (RegistryKey wordKey = root.CreateSubKey(WordAddInRegPath))
                    {
                        if (wordKey != null)
                        {
                            wordKey.SetValue("FriendlyName", "CoolWord - Bộ Công Cụ Tiếng Việt", RegistryValueKind.String);
                            wordKey.SetValue("Description", "Đổi số ra chữ Tiếng Việt & Chuẩn hóa văn bản cho MS Word 2010 - 2024 / 365", RegistryValueKind.String);
                            wordKey.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                        }
                    }

                    foreach (string ver in new[] { "14.0", "15.0", "16.0" })
                    {
                        string resBase = @"Software\Microsoft\Office\" + ver + @"\Word\Resiliency";
                        try
                        {
                            using (RegistryKey noDisable = root.CreateSubKey(resBase + @"\DoNotDisableAddinList"))
                            {
                                if (noDisable != null)
                                {
                                    noDisable.SetValue(AddInProgId, 1, RegistryValueKind.DWord);
                                }
                            }
                        }
                        catch { }

                        try
                        {
                            using (RegistryKey disabled = root.OpenSubKey(resBase + @"\DisabledItems", true))
                            {
                                if (disabled != null)
                                {
                                    foreach (string valName in disabled.GetValueNames())
                                    {
                                        byte[] bytes = disabled.GetValue(valName) as byte[];
                                        if (bytes == null) continue;
                                        string txt = Encoding.Unicode.GetString(bytes);
                                        if (txt.IndexOf("coolword", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                            txt.IndexOf(AddInClsid, StringComparison.OrdinalIgnoreCase) >= 0)
                                        {
                                            disabled.DeleteValue(valName, false);
                                        }
                                    }
                                }
                            }
                        }
                        catch { }
                    }
                }
            }
        }

        private static void UnregisterAddIn()
        {
            foreach (RegistryView view in GetViews())
            {
                try
                {
                    using (RegistryKey root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
                    {
                        root.DeleteSubKeyTree(WordAddInRegPath, false);
                        root.DeleteSubKeyTree(@"Software\Classes\" + AddInProgId, false);
                        root.DeleteSubKeyTree(@"Software\Classes\CLSID\" + AddInClsid, false);
                        root.DeleteSubKeyTree(@"Software\Classes\" + TaskPaneProgId, false);
                        root.DeleteSubKeyTree(@"Software\Classes\CLSID\" + TaskPaneClsid, false);
                    }
                }
                catch { }
            }
        }

        private static void RegisterComClass(
            RegistryKey root,
            string progId,
            string clsid,
            string className,
            string codeBase,
            bool isActiveXControl)
        {
            using (RegistryKey p = root.CreateSubKey(@"Software\Classes\" + progId))
            {
                if (p != null)
                {
                    p.SetValue("", className, RegistryValueKind.String);
                    using (RegistryKey pc = p.CreateSubKey("CLSID"))
                    {
                        if (pc != null) pc.SetValue("", clsid, RegistryValueKind.String);
                    }
                }
            }

            using (RegistryKey k = root.CreateSubKey(@"Software\Classes\CLSID\" + clsid))
            {
                if (k == null) return;
                k.SetValue("", className, RegistryValueKind.String);
                using (RegistryKey pk = k.CreateSubKey("ProgId"))
                {
                    if (pk != null) pk.SetValue("", progId, RegistryValueKind.String);
                }
                using (k.CreateSubKey(@"Implemented Categories\" + DotNetCategoryGuid)) { }

                foreach (string sub in new[] { "InprocServer32", @"InprocServer32\" + AsmVersion })
                {
                    using (RegistryKey sk = k.CreateSubKey(sub))
                    {
                        if (sk == null) continue;
                        if (sub == "InprocServer32")
                        {
                            sk.SetValue("", "mscoree.dll", RegistryValueKind.String);
                            sk.SetValue("ThreadingModel", "Both", RegistryValueKind.String);
                        }
                        sk.SetValue("Class", className, RegistryValueKind.String);
                        sk.SetValue("Assembly", AsmFullName, RegistryValueKind.String);
                        sk.SetValue("RuntimeVersion", "v4.0.30319", RegistryValueKind.String);
                        sk.SetValue("CodeBase", codeBase, RegistryValueKind.String);
                    }
                }

                if (isActiveXControl)
                {
                    using (k.CreateSubKey("Control")) { }
                    using (k.CreateSubKey("Programmable")) { }
                }
            }
        }

        private static void RegisterWindowsUninstallEntry(string targetDir, string installedSetupPath)
        {
            try
            {
                using (RegistryKey k = Registry.CurrentUser.CreateSubKey(UninstallSubKey))
                {
                    if (k == null) return;
                    k.SetValue("DisplayName", "CoolWord - Bộ Công Cụ Tiếng Việt Cho MS Word", RegistryValueKind.String);
                    k.SetValue("DisplayVersion", DisplayVersion, RegistryValueKind.String);
                    k.SetValue("Publisher", "CoolWord Project", RegistryValueKind.String);
                    k.SetValue("InstallLocation", targetDir, RegistryValueKind.String);
                    k.SetValue("DisplayIcon", installedSetupPath, RegistryValueKind.String);
                    k.SetValue("UninstallString", "\"" + installedSetupPath + "\" /uninstall", RegistryValueKind.String);
                    k.SetValue("QuietUninstallString", "\"" + installedSetupPath + "\" /uninstall /s", RegistryValueKind.String);
                    k.SetValue("NoModify", 1, RegistryValueKind.DWord);
                    k.SetValue("NoRepair", 1, RegistryValueKind.DWord);
                }
            }
            catch { }
        }

        private static void RemoveWindowsUninstallEntry()
        {
            try { Registry.CurrentUser.DeleteSubKeyTree(UninstallSubKey, false); } catch { }
        }

        private static void RemoveInstallDirectory(string targetDir)
        {
            if (string.IsNullOrWhiteSpace(targetDir) || !Directory.Exists(targetDir)) return;
            try
            {
                string currentExe = Process.GetCurrentProcess().MainModule.FileName;
                bool runningFromTarget = Path.GetFullPath(currentExe)
                    .StartsWith(Path.GetFullPath(targetDir).TrimEnd('\\') + "\\", StringComparison.OrdinalIgnoreCase);

                if (runningFromTarget)
                {
                    foreach (string f in Directory.GetFiles(targetDir))
                    {
                        if (!string.Equals(Path.GetFullPath(f), Path.GetFullPath(currentExe), StringComparison.OrdinalIgnoreCase))
                        {
                            try { File.Delete(f); } catch { }
                        }
                    }
                    foreach (string d in Directory.GetDirectories(targetDir))
                    {
                        try { Directory.Delete(d, true); } catch { }
                    }
                    ProcessStartInfo psi = new ProcessStartInfo
                    {
                        FileName = "cmd.exe",
                        Arguments = string.Format("/c ping 127.0.0.1 -n 3 > nul & rd /s /q \"{0}\"", targetDir),
                        WindowStyle = ProcessWindowStyle.Hidden,
                        CreateNoWindow = true
                    };
                    Process.Start(psi);
                }
                else
                {
                    Directory.Delete(targetDir, true);
                }
            }
            catch { }
        }

        private static void CreateAppShortcuts(string installDir, string studioExe)
        {
            try
            {
                string desktopLnk = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory),
                    "CoolWord Studio.lnk");
                CreateWindowsShortcut(desktopLnk, studioExe, string.Empty, installDir, "Quản lý Add-in CoolWord cho Microsoft Word");

                string startMenuDir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.Programs),
                    "CoolWord");
                Directory.CreateDirectory(startMenuDir);
                CreateWindowsShortcut(
                    Path.Combine(startMenuDir, "CoolWord Studio.lnk"),
                    studioExe,
                    string.Empty,
                    installDir,
                    "Quản lý Add-in CoolWord cho Microsoft Word");
            }
            catch { }
        }

        private static void DeleteShortcuts()
        {
            try
            {
                string desktopLnk = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory),
                    "CoolWord Studio.lnk");
                if (File.Exists(desktopLnk)) File.Delete(desktopLnk);

                string startMenuDir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.Programs),
                    "CoolWord");
                if (Directory.Exists(startMenuDir)) Directory.Delete(startMenuDir, true);
            }
            catch { }
        }

        private static void CreateWindowsShortcut(string shortcutPath, string targetPath, string arguments, string workingDir, string description)
        {
            Type shellType = Type.GetTypeFromProgID("WScript.Shell");
            if (shellType == null) return;
            object shell = Activator.CreateInstance(shellType);
            try
            {
                object shortcut = shellType.InvokeMember("CreateShortcut", BindingFlags.InvokeMethod, null, shell, new object[] { shortcutPath });
                Type scType = shortcut.GetType();
                scType.InvokeMember("TargetPath", BindingFlags.SetProperty, null, shortcut, new object[] { targetPath });
                scType.InvokeMember("WorkingDirectory", BindingFlags.SetProperty, null, shortcut, new object[] { workingDir });
                scType.InvokeMember("Description", BindingFlags.SetProperty, null, shortcut, new object[] { description });
                if (!string.IsNullOrEmpty(arguments))
                {
                    scType.InvokeMember("Arguments", BindingFlags.SetProperty, null, shortcut, new object[] { arguments });
                }
                scType.InvokeMember("Save", BindingFlags.InvokeMethod, null, shortcut, null);
            }
            finally
            {
                Marshal.ReleaseComObject(shell);
            }
        }
    }

    internal sealed class SetupForm : Form
    {
        private static readonly Color WordBlue = Color.FromArgb(24, 90, 189);
        private static readonly Color WordBlueDark = Color.FromArgb(16, 63, 145);
        private static readonly Color BgGray = Color.FromArgb(244, 246, 249);
        private static readonly Color BorderGray = Color.FromArgb(226, 232, 240);
        private static readonly Color TextDark = Color.FromArgb(15, 23, 42);
        private static readonly Color TextMuted = Color.FromArgb(71, 85, 105);
        private static readonly Color SuccessGreen = Color.FromArgb(4, 120, 87);
        private static readonly Color ErrorRed = Color.FromArgb(185, 28, 28);

        private TextBox _txtDir;
        private CheckBox _chkShortcut;
        private CheckBox _chkOpenWord;
        private Label _lblStatus;
        private ProgressBar _progressBar;
        private Button _btnInstall;
        private Button _btnUninstall;
        private Button _btnClose;
        private Button _btnBrowse;
        private bool _isBusy;

        public SetupForm(bool startInUninstallMode, string customDir)
        {
            string initialDir = string.IsNullOrWhiteSpace(customDir)
                ? CoolWordInstallerEngine.ResolveExistingInstallDirOrDefault()
                : customDir;

            BuildUi(initialDir);
            RefreshStatus();

            if (startInUninstallMode)
            {
                Shown += delegate { StartOperation(true); };
            }
        }

        private void BuildUi(string initialDir)
        {
            Text = "Cài Đặt CoolWord - Bộ Công Cụ Tiếng Việt Cho MS Word";
            Size = new Size(560, 520);
            MinimumSize = new Size(560, 520);
            MaximumSize = new Size(560, 520);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = BgGray;
            Font = new Font("Segoe UI", 9.5f);

            // Header Banner
            Panel pnlHeader = new Panel
            {
                Dock = DockStyle.Top,
                Height = 82,
                BackColor = WordBlue,
                Padding = new Padding(20, 14, 20, 14)
            };
            pnlHeader.Paint += delegate(object s, PaintEventArgs e)
            {
                using (var br = new LinearGradientBrush(pnlHeader.ClientRectangle, WordBlue, WordBlueDark, 90f))
                {
                    e.Graphics.FillRectangle(br, pnlHeader.ClientRectangle);
                }
            };

            Label lblTitle = new Label
            {
                Text = "CoolWord Add-in cho Microsoft Word",
                Font = new Font("Segoe UI", 14.5f, FontStyle.Bold),
                ForeColor = Color.White,
                BackColor = Color.Transparent,
                AutoSize = true,
                Location = new Point(20, 14)
            };
            Label lblSub = new Label
            {
                Text = "Đổi số ra chữ • Chuẩn NĐ 30/2020 (Bộ Công an / BV 19-8) • QR Code / VietQR • Xuất PDF/A, Excel, PPT",
                Font = new Font("Segoe UI", 8.8f),
                ForeColor = Color.FromArgb(219, 234, 254),
                BackColor = Color.Transparent,
                AutoSize = false,
                Size = new Size(500, 32),
                Location = new Point(21, 44)
            };
            pnlHeader.Controls.Add(lblTitle);
            pnlHeader.Controls.Add(lblSub);
            Controls.Add(pnlHeader);

            // Card 1: Folder selection
            Panel cardDir = CreateCard(20, 98, 504, 88);
            Label lblDir = new Label
            {
                Text = "Thư mục cài đặt (Không yêu cầu quyền Quản trị viên / Admin):",
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = TextDark,
                AutoSize = true,
                Location = new Point(14, 12)
            };
            _txtDir = new TextBox
            {
                Text = initialDir,
                Location = new Point(14, 40),
                Size = new Size(382, 26),
                Font = new Font("Segoe UI", 9.5f)
            };
            _btnBrowse = new Button
            {
                Text = "Chọn...",
                Location = new Point(404, 39),
                Size = new Size(84, 27),
                FlatStyle = FlatStyle.System
            };
            _btnBrowse.Click += delegate
            {
                using (var fbd = new FolderBrowserDialog())
                {
                    fbd.Description = "Chọn thư mục cài đặt CoolWord:";
                    fbd.SelectedPath = _txtDir.Text;
                    if (fbd.ShowDialog(this) == DialogResult.OK)
                    {
                        _txtDir.Text = fbd.SelectedPath;
                        RefreshStatus();
                    }
                }
            };
            cardDir.Controls.Add(lblDir);
            cardDir.Controls.Add(_txtDir);
            cardDir.Controls.Add(_btnBrowse);
            Controls.Add(cardDir);

            // Card 2: Options
            Panel cardOpt = CreateCard(20, 198, 504, 124);
            Label lblOpt = new Label
            {
                Text = "Tùy chọn cấu hình:",
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = TextDark,
                AutoSize = true,
                Location = new Point(14, 12)
            };
            _chkShortcut = new CheckBox
            {
                Text = "Tạo lối tắt CoolWord Studio trên Desktop & Start Menu",
                Checked = true,
                AutoSize = true,
                ForeColor = TextDark,
                Location = new Point(16, 38)
            };
            _chkOpenWord = new CheckBox
            {
                Text = "Khởi động Microsoft Word sau khi cài đặt xong",
                Checked = false,
                AutoSize = true,
                ForeColor = TextDark,
                Location = new Point(16, 64)
            };
            Label lblNote = new Label
            {
                Text = "Hỗ trợ Microsoft Word 2010, 2013, 2016, 2019, 2021, 2024 & 365 (cả 32-bit và 64-bit).",
                Font = new Font("Segoe UI", 8.5f),
                ForeColor = TextMuted,
                AutoSize = false,
                Size = new Size(474, 26),
                Location = new Point(14, 92)
            };
            cardOpt.Controls.Add(lblOpt);
            cardOpt.Controls.Add(_chkShortcut);
            cardOpt.Controls.Add(_chkOpenWord);
            cardOpt.Controls.Add(lblNote);
            Controls.Add(cardOpt);

            // Status & Progress
            Panel cardStatus = CreateCard(20, 334, 504, 82);
            cardStatus.BackColor = Color.FromArgb(235, 243, 252);
            _lblStatus = new Label
            {
                Text = "Đang kiểm tra trạng thái...",
                Font = new Font("Segoe UI", 9.2f),
                ForeColor = TextDark,
                AutoSize = false,
                Size = new Size(476, 42),
                Location = new Point(14, 10)
            };
            _progressBar = new ProgressBar
            {
                Location = new Point(14, 56),
                Size = new Size(476, 14),
                Minimum = 0,
                Maximum = 100,
                Value = 0
            };
            cardStatus.Controls.Add(_lblStatus);
            cardStatus.Controls.Add(_progressBar);
            Controls.Add(cardStatus);

            // Footer
            Panel pnlFooter = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 56,
                BackColor = Color.White,
                Padding = new Padding(20, 10, 20, 10)
            };
            pnlFooter.Paint += delegate(object s, PaintEventArgs e)
            {
                using (var pen = new Pen(BorderGray))
                {
                    e.Graphics.DrawLine(pen, 0, 0, pnlFooter.Width, 0);
                }
            };

            _btnUninstall = new Button
            {
                Text = "Gỡ cài đặt",
                Location = new Point(20, 11),
                Size = new Size(105, 34),
                FlatStyle = FlatStyle.System
            };
            _btnUninstall.Click += delegate { StartOperation(true); };

            _btnInstall = new Button
            {
                Text = "Cài Đặt Ngay",
                Location = new Point(282, 11),
                Size = new Size(142, 34),
                BackColor = WordBlue,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold)
            };
            _btnInstall.FlatAppearance.BorderSize = 0;
            _btnInstall.Click += delegate { StartOperation(false); };

            _btnClose = new Button
            {
                Text = "Đóng",
                Location = new Point(434, 11),
                Size = new Size(90, 34),
                FlatStyle = FlatStyle.System
            };
            _btnClose.Click += delegate { Close(); };

            pnlFooter.Controls.Add(_btnUninstall);
            pnlFooter.Controls.Add(_btnInstall);
            pnlFooter.Controls.Add(_btnClose);
            Controls.Add(pnlFooter);
        }

        private Panel CreateCard(int x, int y, int w, int h)
        {
            Panel p = new Panel
            {
                Location = new Point(x, y),
                Size = new Size(w, h),
                BackColor = Color.White
            };
            p.Paint += delegate(object s, PaintEventArgs e)
            {
                using (var pen = new Pen(BorderGray))
                {
                    e.Graphics.DrawRectangle(pen, 0, 0, p.Width - 1, p.Height - 1);
                }
            };
            return p;
        }

        private void RefreshStatus()
        {
            InstallStatus st = CoolWordInstallerEngine.GetStatus(_txtDir.Text.Trim());
            if (st.WordProcessCount > 0)
            {
                _lblStatus.Text = string.Format("Phát hiện {0} cửa sổ Microsoft Word đang mở. Vui lòng đóng Word trước khi cài đặt.", st.WordProcessCount);
                _lblStatus.ForeColor = ErrorRed;
            }
            else if (st.IsInstalled)
            {
                _lblStatus.Text = string.Format("CoolWord (v{0}) đã được cài đặt. Nhấn 'Cài Đặt Ngay' để cập nhật bản mới.", st.InstalledVersion);
                _lblStatus.ForeColor = SuccessGreen;
            }
            else
            {
                _lblStatus.Text = "Sẵn sàng cài đặt CoolWord phiên bản " + CoolWordInstallerEngine.DisplayVersion + " vào Microsoft Word.";
                _lblStatus.ForeColor = TextDark;
            }
        }

        private void SetBusy(bool busy)
        {
            _isBusy = busy;
            _btnInstall.Enabled = !busy;
            _btnUninstall.Enabled = !busy;
            _btnClose.Enabled = !busy;
            _btnBrowse.Enabled = !busy;
            _txtDir.Enabled = !busy;
            _chkShortcut.Enabled = !busy;
            _chkOpenWord.Enabled = !busy;
        }

        private void StartOperation(bool uninstall)
        {
            if (_isBusy) return;

            string dir = _txtDir.Text.Trim();
            if (CoolWordInstallerEngine.GetRunningWordProcesses().Length > 0)
            {
                DialogResult res = MessageBox.Show(
                    this,
                    "Microsoft Word hiện đang mở và có thể giữ khóa tệp CoolWord.dll.\n\n" +
                    "Nhấn 'Yes' để lưu tự động không được (sẽ đóng Word ngay) hoặc 'No' để tự lưu tài liệu rồi đóng Word trước.",
                    "CoolWord Setup",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Warning);

                if (res == DialogResult.No)
                {
                    RefreshStatus();
                    return;
                }

                foreach (Process p in CoolWordInstallerEngine.GetRunningWordProcesses())
                {
                    try
                    {
                        if (!p.CloseMainWindow()) p.Kill();
                        p.WaitForExit(3000);
                    }
                    catch { }
                }

                if (CoolWordInstallerEngine.GetRunningWordProcesses().Length > 0)
                {
                    MessageBox.Show(this, "Vui lòng đóng Microsoft Word thủ công rồi nhấn thử lại.", "CoolWord Setup",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    RefreshStatus();
                    return;
                }
            }

            bool createShortcuts = _chkShortcut.Checked;
            bool launchWord = _chkOpenWord.Checked;
            SetBusy(true);
            _progressBar.Value = 5;

            Thread worker = new Thread(delegate()
            {
                try
                {
                    Action<int, string> report = delegate(int pct, string msg)
                    {
                        if (IsDisposed) return;
                        BeginInvoke((MethodInvoker)delegate
                        {
                            _progressBar.Value = Math.Max(0, Math.Min(100, pct));
                            _lblStatus.Text = msg;
                            _lblStatus.ForeColor = TextDark;
                        });
                    };

                    if (uninstall)
                    {
                        CoolWordInstallerEngine.Uninstall(dir, report);
                    }
                    else
                    {
                        CoolWordInstallerEngine.Install(dir, createShortcuts, launchWord, report);
                    }

                    if (IsDisposed) return;
                    BeginInvoke((MethodInvoker)delegate
                    {
                        SetBusy(false);
                        _progressBar.Value = 100;
                        _lblStatus.ForeColor = SuccessGreen;
                        string okMsg = uninstall
                            ? "Đã gỡ cài đặt CoolWord khỏi Microsoft Word thành công."
                            : string.Format("Đã cài đặt thành công CoolWord vào:\n{0}\n\nHãy mở Microsoft Word để sử dụng tab CoolWord!", dir);
                        _lblStatus.Text = uninstall ? okMsg : "Đã cài đặt CoolWord thành công!";
                        MessageBox.Show(this, okMsg, "CoolWord Setup", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    });
                }
                catch (Exception ex)
                {
                    if (IsDisposed) return;
                    BeginInvoke((MethodInvoker)delegate
                    {
                        SetBusy(false);
                        _progressBar.Value = 0;
                        _lblStatus.Text = "Lỗi: " + ex.Message;
                        _lblStatus.ForeColor = ErrorRed;
                        MessageBox.Show(this, "Không thể hoàn tất:\n" + ex.Message, "Lỗi CoolWord Setup", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    });
                }
            });
            worker.IsBackground = true;
            worker.SetApartmentState(ApartmentState.STA);
            worker.Start();
        }
    }
}
