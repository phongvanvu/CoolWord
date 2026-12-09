using System;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

[assembly: AssemblyTitle("CoolWord Setup - Trình Cài Đặt CoolWord")]
[assembly: AssemblyDescription("Bộ cài đặt độc lập Add-in CoolWord cho Microsoft Word 2016+")]
[assembly: AssemblyProduct("CoolWord Add-in Setup")]
[assembly: AssemblyCompany("CoolWord Project")]
[assembly: AssemblyCopyright("Copyright © CoolWord 2026")]
[assembly: AssemblyVersion("1.1.0.0")]
[assembly: AssemblyFileVersion("1.1.0.0")]

namespace CoolWord.Setup
{
    public static class Program
    {
        private static readonly Brush WordBlue = BrushFromHex("#185ABD");
        private static readonly Brush WordBlueLight = BrushFromHex("#EBF3FC");
        private static readonly Brush AppBg = BrushFromHex("#F4F6F9");
        private static readonly Brush CardBg = Brushes.White;
        private static readonly Brush BorderGray = BrushFromHex("#E2E8F0");
        private static readonly Brush TextPrimary = BrushFromHex("#0F172A");
        private static readonly Brush TextSecondary = BrushFromHex("#475569");
        private static readonly Brush SuccessGreen = BrushFromHex("#047857");
        private static readonly Brush ErrorRed = BrushFromHex("#B91C1C");

        private static string DefaultInstallDir
        {
            get
            {
                return Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "CoolWord");
            }
        }

        [STAThread]
        public static int Main(string[] args)
        {
            if (args != null && args.Length > 0)
            {
                string cmd = args[0].Trim().ToLowerInvariant();
                if (cmd == "--install" || cmd == "/install" || cmd == "/s")
                {
                    string targetDir = (args.Length > 1 && !string.IsNullOrWhiteSpace(args[1]))
                        ? args[1].Trim()
                        : DefaultInstallDir;
                    string msg;
                    bool ok = ExecuteInstall(targetDir, true, false, out msg);
                    Console.WriteLine(msg);
                    return ok ? 0 : 1;
                }

                if (cmd == "--uninstall" || cmd == "/uninstall" || cmd == "/u")
                {
                    string targetDir = (args.Length > 1 && !string.IsNullOrWhiteSpace(args[1]))
                        ? args[1].Trim()
                        : DefaultInstallDir;
                    string msg;
                    bool ok = ExecuteUninstall(targetDir, out msg);
                    Console.WriteLine(msg);
                    return ok ? 0 : 1;
                }
            }

            Application app = new Application();
            Window win = BuildWindow();
            app.Run(win);
            return 0;
        }

        private static Window BuildWindow()
        {
            Window win = new Window
            {
                Title = "Cài Đặt CoolWord - Bộ Công Cụ Tiếng Việt Cho MS Word",
                Width = 540,
                Height = 520,
                ResizeMode = ResizeMode.CanMinimize,
                WindowStartupLocation = WindowStartupLocation.CenterScreen,
                Background = AppBg
            };

            Grid root = new Grid();
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            root.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });

            // Header Banner
            Border header = new Border
            {
                Background = WordBlue,
                Padding = new Thickness(20, 16, 20, 16)
            };
            StackPanel headerStack = new StackPanel();
            headerStack.Children.Add(new TextBlock
            {
                Text = "CoolWord Add-in cho Microsoft Word",
                FontFamily = new FontFamily("Segoe UI"),
                FontSize = 18,
                FontWeight = FontWeights.SemiBold,
                Foreground = Brushes.White
            });
            headerStack.Children.Add(new TextBlock
            {
                Text = "Đổi số ra chữ • Chuẩn NĐ 30/2020 (Bộ Công an / BV 19-8) • QR Code / VietQR • Xuất PDF/A, Excel, PPT",
                FontFamily = new FontFamily("Segoe UI"),
                FontSize = 11.5,
                Foreground = BrushFromHex("#DBEAFE"),
                TextWrapping = TextWrapping.Wrap,
                Margin = new Thickness(0, 4, 0, 0)
            });
            header.Child = headerStack;
            Grid.SetRow(header, 0);
            root.Children.Add(header);

            // Body
            StackPanel body = new StackPanel { Margin = new Thickness(20, 16, 20, 12) };

            // Card 1: Thư mục cài đặt
            Border pathCard = CreateCard();
            StackPanel pathStack = new StackPanel();
            pathStack.Children.Add(new TextBlock
            {
                Text = "Thư mục cài đặt (Không yêu cầu quyền Quản trị viên):",
                FontFamily = new FontFamily("Segoe UI"),
                FontSize = 12,
                FontWeight = FontWeights.SemiBold,
                Foreground = TextPrimary,
                Margin = new Thickness(0, 0, 0, 8)
            });

            Grid dirGrid = new Grid();
            dirGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            dirGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(8) });
            dirGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(88) });

            TextBox txtDir = new TextBox
            {
                Text = DefaultInstallDir,
                Height = 30,
                FontFamily = new FontFamily("Segoe UI"),
                FontSize = 12,
                Padding = new Thickness(8, 5, 8, 5),
                BorderBrush = BrushFromHex("#CBD5E1"),
                BorderThickness = new Thickness(1),
                VerticalContentAlignment = VerticalAlignment.Center
            };
            Grid.SetColumn(txtDir, 0);
            dirGrid.Children.Add(txtDir);

            Button btnBrowse = CreateButton("Chọn...", false);
            btnBrowse.Height = 30;
            btnBrowse.Click += (s, e) =>
            {
                using (var fbd = new System.Windows.Forms.FolderBrowserDialog())
                {
                    fbd.Description = "Chọn thư mục cài đặt CoolWord:";
                    fbd.SelectedPath = txtDir.Text;
                    if (fbd.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                    {
                        txtDir.Text = fbd.SelectedPath;
                    }
                }
            };
            Grid.SetColumn(btnBrowse, 2);
            dirGrid.Children.Add(btnBrowse);
            pathStack.Children.Add(dirGrid);
            pathCard.Child = pathStack;
            body.Children.Add(pathCard);

            // Card 2: Tùy chọn cài đặt
            Border optCard = CreateCard();
            StackPanel optStack = new StackPanel();
            optStack.Children.Add(new TextBlock
            {
                Text = "Tùy chọn cấu hình:",
                FontFamily = new FontFamily("Segoe UI"),
                FontSize = 12,
                FontWeight = FontWeights.SemiBold,
                Foreground = TextPrimary,
                Margin = new Thickness(0, 0, 0, 8)
            });

            CheckBox chkShortcut = CreateCheckBox("Tạo lối tắt CoolWord Studio trên Desktop & Start Menu", true);
            CheckBox chkOpenWord = CreateCheckBox("Khởi động Microsoft Word sau khi cài đặt xong", false);
            optStack.Children.Add(chkShortcut);
            optStack.Children.Add(chkOpenWord);

            TextBlock noteText = new TextBlock
            {
                Text = "Lưu ý: Vui lòng đóng Microsoft Word trước khi nhấn Cài đặt để cập nhật tệp Add-in mới nhất.",
                FontFamily = new FontFamily("Segoe UI"),
                FontSize = 11.5,
                Foreground = TextSecondary,
                TextWrapping = TextWrapping.Wrap,
                Margin = new Thickness(0, 8, 0, 0)
            };
            optStack.Children.Add(noteText);
            optCard.Child = optStack;
            body.Children.Add(optCard);

            // Status box
            Border statusBox = new Border
            {
                Background = WordBlueLight,
                BorderBrush = BrushFromHex("#B4D6FA"),
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(6),
                Padding = new Thickness(12, 10, 12, 10),
                Margin = new Thickness(0, 4, 0, 0)
            };
            TextBlock lblStatus = new TextBlock
            {
                Text = "Sẵn sàng cài đặt CoolWord phiên bản 1.1.0 vào Microsoft Word.",
                FontFamily = new FontFamily("Segoe UI"),
                FontSize = 12,
                Foreground = TextPrimary,
                TextWrapping = TextWrapping.Wrap
            };
            statusBox.Child = lblStatus;
            body.Children.Add(statusBox);

            Grid.SetRow(body, 1);
            root.Children.Add(body);

            // Footer Buttons
            Border footer = new Border
            {
                Background = Brushes.White,
                BorderBrush = BorderGray,
                BorderThickness = new Thickness(0, 1, 0, 0),
                Padding = new Thickness(20, 12, 20, 12)
            };
            Grid footerGrid = new Grid();
            footerGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            footerGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            footerGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            footerGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(8) });
            footerGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

            Button btnUninstall = CreateButton("Gỡ cài đặt", false);
            btnUninstall.Width = 110;
            btnUninstall.Height = 34;
            Grid.SetColumn(btnUninstall, 0);
            footerGrid.Children.Add(btnUninstall);

            Button btnInstall = CreateButton("Cài Đặt Ngay", true);
            btnInstall.Width = 140;
            btnInstall.Height = 34;
            Grid.SetColumn(btnInstall, 2);
            footerGrid.Children.Add(btnInstall);

            Button btnClose = CreateButton("Đóng", false);
            btnClose.Width = 86;
            btnClose.Height = 34;
            btnClose.Click += (s, e) => win.Close();
            Grid.SetColumn(btnClose, 4);
            footerGrid.Children.Add(btnClose);

            btnInstall.Click += (s, e) =>
            {
                string dir = txtDir.Text.Trim();
                if (IsWordRunning())
                {
                    MessageBoxResult res = MessageBox.Show(
                        "Microsoft Word hiện đang mở và có thể giữ khóa tệp Add-in.\n\n" +
                        "Vui lòng lưu tài liệu và đóng Microsoft Word trước khi tiếp tục, hoặc nhấn 'Yes' để thử đóng Word tự động / 'No' để hủy.",
                        "CoolWord Setup",
                        MessageBoxButton.YesNo,
                        MessageBoxImage.Warning);

                    if (res == MessageBoxResult.No)
                    {
                        lblStatus.Text = "Đã tạm hoãn cài đặt. Hãy đóng Microsoft Word rồi thử lại.";
                        lblStatus.Foreground = ErrorRed;
                        return;
                    }

                    TryCloseWordProcesses();
                    System.Threading.Thread.Sleep(600);
                }

                string msg;
                bool ok = ExecuteInstall(dir, chkShortcut.IsChecked == true, chkOpenWord.IsChecked == true, out msg);
                lblStatus.Text = msg;
                lblStatus.Foreground = ok ? SuccessGreen : ErrorRed;
                if (ok)
                {
                    MessageBox.Show(msg, "Cài đặt hoàn tất", MessageBoxButton.OK, MessageBoxImage.Information);
                }
                else
                {
                    MessageBox.Show(msg, "Lỗi cài đặt", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            };

            btnUninstall.Click += (s, e) =>
            {
                string dir = txtDir.Text.Trim();
                if (IsWordRunning())
                {
                    MessageBox.Show(
                        "Vui lòng lưu tài liệu và đóng Microsoft Word trước khi gỡ cài đặt CoolWord.",
                        "CoolWord Setup",
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning);
                    return;
                }

                string msg;
                bool ok = ExecuteUninstall(dir, out msg);
                lblStatus.Text = msg;
                lblStatus.Foreground = ok ? SuccessGreen : ErrorRed;
                MessageBox.Show(msg, ok ? "Gỡ cài đặt hoàn tất" : "Thông báo", MessageBoxButton.OK,
                    ok ? MessageBoxImage.Information : MessageBoxImage.Warning);
            };

            footer.Child = footerGrid;
            Grid.SetRow(footer, 2);
            root.Children.Add(footer);

            win.Content = root;
            return win;
        }

        public static bool ExecuteInstall(string installDir, bool createShortcuts, bool launchWord, out string message)
        {
            message = string.Empty;
            if (string.IsNullOrWhiteSpace(installDir))
            {
                message = "Đường dẫn thư mục cài đặt không hợp lệ.";
                return false;
            }

            try
            {
                Directory.CreateDirectory(installDir);
                Directory.CreateDirectory(Path.Combine(installDir, "AddIn"));

                ExtractEmbeddedGzip("CoolWord.Setup.Payload.CoolWord.dll.gz", Path.Combine(installDir, "CoolWord.dll"));
                ExtractEmbeddedGzip("CoolWord.Setup.Payload.QRCoder.dll.gz", Path.Combine(installDir, "QRCoder.dll"));
                ExtractEmbeddedGzip("CoolWord.Setup.Payload.CoolWord.Studio.exe.gz", Path.Combine(installDir, "CoolWord.Studio.exe"));
                ExtractEmbeddedGzip("CoolWord.Setup.Payload.Ribbon.xml.gz", Path.Combine(installDir, "AddIn", "Ribbon.xml"));

                // Gọi CoolWord.Studio.exe --install để đăng ký COM & Add-in từ đúng đường dẫn vừa giải nén
                string studioExe = Path.Combine(installDir, "CoolWord.Studio.exe");
                int exitCode;
                string output = RunProcessAndCapture(studioExe, "--install", installDir, out exitCode);
                if (exitCode != 0)
                {
                    message = "Đăng ký Add-in vào Microsoft Word thất bại: " + output;
                    return false;
                }

                if (createShortcuts)
                {
                    CreateAppShortcuts(installDir, studioExe);
                }

                if (launchWord)
                {
                    try { Process.Start("winword.exe"); } catch { }
                }

                message = string.Format(
                    "Đã cài đặt thành công CoolWord vào:\n{0}\n\nAdd-in đã được kích hoạt trong Microsoft Word. Bạn có thể mở Word để sử dụng tab CoolWord ngay!",
                    installDir);
                return true;
            }
            catch (Exception ex)
            {
                message = "Lỗi trong quá trình cài đặt: " + ex.Message;
                return false;
            }
        }

        public static bool ExecuteUninstall(string installDir, out string message)
        {
            message = string.Empty;
            try
            {
                string studioExe = Path.Combine(installDir, "CoolWord.Studio.exe");
                if (File.Exists(studioExe))
                {
                    int exitCode;
                    RunProcessAndCapture(studioExe, "--uninstall", installDir, out exitCode);
                }
                else
                {
                    // Fallback: gỡ trực tiếp Registry nếu thư mục không còn Studio.exe
                    RemoveWordRegistryFallback();
                }

                DeleteShortcuts();

                try
                {
                    if (Directory.Exists(installDir))
                    {
                        Directory.Delete(installDir, true);
                    }
                }
                catch { }

                message = "Đã gỡ cài đặt CoolWord khỏi Microsoft Word thành công.";
                return true;
            }
            catch (Exception ex)
            {
                message = "Lỗi khi gỡ cài đặt: " + ex.Message;
                return false;
            }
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
        }

        private static string RunProcessAndCapture(string exePath, string arguments, string workingDir, out int exitCode)
        {
            ProcessStartInfo psi = new ProcessStartInfo
            {
                FileName = exePath,
                Arguments = arguments,
                WorkingDirectory = workingDir,
                UseShellExecute = false,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                CreateNoWindow = true
            };

            using (Process p = Process.Start(psi))
            {
                string stdout = p.StandardOutput.ReadToEnd();
                string stderr = p.StandardError.ReadToEnd();
                p.WaitForExit();
                exitCode = p.ExitCode;
                return string.IsNullOrWhiteSpace(stderr) ? stdout.Trim() : (stdout + "\n" + stderr).Trim();
            }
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
                System.Runtime.InteropServices.Marshal.ReleaseComObject(shell);
            }
        }

        private static void RemoveWordRegistryFallback()
        {
            try { Microsoft.Win32.Registry.CurrentUser.DeleteSubKeyTree(@"Software\Microsoft\Office\Word\Addins\CoolWord.AddIn", false); } catch { }
            try { Microsoft.Win32.Registry.CurrentUser.DeleteSubKeyTree(@"Software\Classes\CoolWord.AddIn", false); } catch { }
            try { Microsoft.Win32.Registry.CurrentUser.DeleteSubKeyTree(@"Software\Classes\CoolWord.TaskPaneHost", false); } catch { }
        }

        private static bool IsWordRunning()
        {
            return Process.GetProcessesByName("WINWORD").Length > 0;
        }

        private static void TryCloseWordProcesses()
        {
            foreach (Process p in Process.GetProcessesByName("WINWORD"))
            {
                try
                {
                    if (!p.CloseMainWindow())
                    {
                        p.Kill();
                    }
                    p.WaitForExit(3000);
                }
                catch { }
            }
        }

        private static Border CreateCard()
        {
            return new Border
            {
                Background = CardBg,
                BorderBrush = BorderGray,
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(8),
                Padding = new Thickness(14),
                Margin = new Thickness(0, 0, 0, 10)
            };
        }

        private static CheckBox CreateCheckBox(string text, bool isChecked)
        {
            return new CheckBox
            {
                IsChecked = isChecked,
                Margin = new Thickness(0, 0, 0, 6),
                Content = new TextBlock
                {
                    Text = text,
                    FontFamily = new FontFamily("Segoe UI"),
                    FontSize = 12,
                    Foreground = TextPrimary
                }
            };
        }

        private static Button CreateButton(string text, bool primary)
        {
            return new Button
            {
                Content = text,
                FontFamily = new FontFamily("Segoe UI"),
                FontSize = 12.5,
                FontWeight = primary ? FontWeights.SemiBold : FontWeights.Normal,
                Background = primary ? WordBlue : Brushes.White,
                Foreground = primary ? Brushes.White : TextPrimary,
                BorderBrush = primary ? WordBlue : BrushFromHex("#CBD5E1"),
                BorderThickness = new Thickness(1),
                Cursor = System.Windows.Input.Cursors.Hand
            };
        }

        private static SolidColorBrush BrushFromHex(string hex)
        {
            Color color = (Color)ColorConverter.ConvertFromString(hex);
            SolidColorBrush brush = new SolidColorBrush(color);
            brush.Freeze();
            return brush;
        }
    }
}
