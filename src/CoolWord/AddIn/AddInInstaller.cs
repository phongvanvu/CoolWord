using System;
using System.IO;
using System.Reflection;
using System.Text;
using Microsoft.Win32;

namespace CoolWord.AddIn
{
    public static class AddInInstaller
    {
        public const string AddInProgId = "CoolWord.AddIn";
        public const string AddInClsid = "{4D7E9A11-8B2C-4F6D-9E3A-1C2B3D4E5F6A}";
        public const string AddInClassName = "CoolWord.AddIn.CoolWordAddIn";

        public const string TaskPaneProgId = "CoolWord.TaskPaneHost";
        public const string TaskPaneClsid = "{7C5E8A12-3D4F-4E9B-8A1C-2F3E4D5C6B7A}";
        public const string TaskPaneClassName = "CoolWord.AddIn.TaskPaneHost";

        private const string WordAddInRegPath = @"Software\Microsoft\Office\Word\Addins\" + AddInProgId;
        private const string DotNetCategoryGuid = "{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}";

        private static RegistryView[] GetRegistryViews()
        {
            if (Environment.Is64BitOperatingSystem)
            {
                return new[] { RegistryView.Registry64, RegistryView.Registry32 };
            }
            return new[] { RegistryView.Default };
        }

        public static bool IsInstalled()
        {
            try
            {
                foreach (RegistryView view in GetRegistryViews())
                {
                    using (RegistryKey root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
                    using (RegistryKey key = root.OpenSubKey(WordAddInRegPath, false))
                    using (RegistryKey clsidKey = root.OpenSubKey(@"Software\Classes\CLSID\" + AddInClsid, false))
                    {
                        if (key != null && clsidKey != null)
                        {
                            object lb = key.GetValue("LoadBehavior");
                            if (lb != null && Convert.ToInt32(lb) == 3)
                            {
                                return true;
                            }
                        }
                    }
                }
                return false;
            }
            catch
            {
                return false;
            }
        }

        public static bool InstallForCurrentUser(out string message)
        {
            Assembly asm = typeof(CoolWordAddIn).Assembly;
            return InstallForCurrentUser(asm.Location, out message);
        }

        public static bool InstallForCurrentUser(string dllPath, out string message)
        {
            try
            {
                if (string.IsNullOrEmpty(dllPath) || !File.Exists(dllPath))
                {
                    message = "Không tìm thấy tệp CoolWord.dll tại đường dẫn thực thi.";
                    return false;
                }

                Assembly asm = typeof(CoolWordAddIn).Assembly;
                string fullDllPath = Path.GetFullPath(dllPath);
                string codeBase = new Uri(fullDllPath).AbsoluteUri;
                string asmFullName = asm.FullName;
                string asmVersion = asm.GetName().Version.ToString();

                // Đăng ký đồng bộ trên cả Registry 64-bit và 32-bit để hỗ trợ Word 32-bit lẫn 64-bit
                foreach (RegistryView view in GetRegistryViews())
                {
                    using (RegistryKey root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
                    {
                        RegisterComClass(root, AddInProgId, AddInClsid, AddInClassName, asmFullName, asmVersion, codeBase, false);
                        RegisterComClass(root, TaskPaneProgId, TaskPaneClsid, TaskPaneClassName, asmFullName, asmVersion, codeBase, true);

                        using (RegistryKey wordKey = root.CreateSubKey(WordAddInRegPath))
                        {
                            if (wordKey != null)
                            {
                                wordKey.SetValue("FriendlyName", "CoolWord - Bộ Công Cụ Tiếng Việt", RegistryValueKind.String);
                                wordKey.SetValue("Description", "Đổi số ra chữ Tiếng Việt & Chuẩn hóa văn bản cho MS Word 2016+", RegistryValueKind.String);
                                wordKey.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                            }
                        }

                        // Đảm bảo Word (2010 / 2013 / 2016+) không vô hiệu hóa Add-in và xóa trạng thái bị chặn cũ
                        string[] officeVersions = new[] { "14.0", "15.0", "16.0" };
                        foreach (string ver in officeVersions)
                        {
                            string resBase = @"Software\Microsoft\Office\" + ver + @"\Word\Resiliency";
                            try
                            {
                                using (RegistryKey noDisableKey = root.CreateSubKey(resBase + @"\DoNotDisableAddinList"))
                                {
                                    if (noDisableKey != null)
                                    {
                                        noDisableKey.SetValue(AddInProgId, 1, RegistryValueKind.DWord);
                                    }
                                }
                            }
                            catch { }

                            try
                            {
                                using (RegistryKey disabledKey = root.OpenSubKey(resBase + @"\DisabledItems", true))
                                {
                                    if (disabledKey != null)
                                    {
                                        foreach (string valName in disabledKey.GetValueNames())
                                        {
                                            byte[] bytes = disabledKey.GetValue(valName) as byte[];
                                            if (bytes == null) continue;
                                            string txt = Encoding.Unicode.GetString(bytes);
                                            if (txt.IndexOf("coolword", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                                txt.IndexOf(AddInClsid, StringComparison.OrdinalIgnoreCase) >= 0)
                                            {
                                                disabledKey.DeleteValue(valName, false);
                                            }
                                        }
                                    }
                                }
                            }
                            catch { }
                        }
                    }
                }

                message = "Đã đăng ký thành công Add-in CoolWord vào Microsoft Word (" + fullDllPath + "). Hãy khởi động lại MS Word để sử dụng!";
                return true;
            }
            catch (Exception ex)
            {
                message = "Lỗi khi đăng ký Add-in: " + ex.Message;
                return false;
            }
        }

        public static bool UninstallForCurrentUser(out string message)
        {
            try
            {
                foreach (RegistryView view in GetRegistryViews())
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

                message = "Đã gỡ cài đặt Add-in CoolWord khỏi Microsoft Word.";
                return true;
            }
            catch (Exception ex)
            {
                message = "Lỗi khi gỡ cài đặt Add-in: " + ex.Message;
                return false;
            }
        }

        private static void RegisterComClass(
            RegistryKey root,
            string progId,
            string clsid,
            string className,
            string asmFullName,
            string asmVersion,
            string codeBase,
            bool isActiveXControl)
        {
            using (RegistryKey progIdKey = root.CreateSubKey(@"Software\Classes\" + progId))
            {
                if (progIdKey != null)
                {
                    progIdKey.SetValue("", className, RegistryValueKind.String);
                    using (RegistryKey clsidSub = progIdKey.CreateSubKey("CLSID"))
                    {
                        if (clsidSub != null) clsidSub.SetValue("", clsid, RegistryValueKind.String);
                    }
                }
            }

            string clsidKeyPath = @"Software\Classes\CLSID\" + clsid;
            using (RegistryKey clsidKey = root.CreateSubKey(clsidKeyPath))
            {
                if (clsidKey == null) return;
                clsidKey.SetValue("", className, RegistryValueKind.String);

                using (RegistryKey inproc = clsidKey.CreateSubKey("InprocServer32"))
                {
                    if (inproc != null)
                    {
                        inproc.SetValue("", "mscoree.dll", RegistryValueKind.String);
                        inproc.SetValue("ThreadingModel", "Both", RegistryValueKind.String);
                        inproc.SetValue("Class", className, RegistryValueKind.String);
                        inproc.SetValue("Assembly", asmFullName, RegistryValueKind.String);
                        inproc.SetValue("RuntimeVersion", "v4.0.30319", RegistryValueKind.String);
                        inproc.SetValue("CodeBase", codeBase, RegistryValueKind.String);

                        using (RegistryKey verKey = inproc.CreateSubKey(asmVersion))
                        {
                            if (verKey != null)
                            {
                                verKey.SetValue("Class", className, RegistryValueKind.String);
                                verKey.SetValue("Assembly", asmFullName, RegistryValueKind.String);
                                verKey.SetValue("RuntimeVersion", "v4.0.30319", RegistryValueKind.String);
                                verKey.SetValue("CodeBase", codeBase, RegistryValueKind.String);
                            }
                        }
                    }
                }

                using (RegistryKey progIdSub = clsidKey.CreateSubKey("ProgId"))
                {
                    if (progIdSub != null) progIdSub.SetValue("", progId, RegistryValueKind.String);
                }

                using (RegistryKey catKey = clsidKey.CreateSubKey(@"Implemented Categories\" + DotNetCategoryGuid))
                {
                }

                if (isActiveXControl)
                {
                    using (clsidKey.CreateSubKey("Control")) { }
                    using (clsidKey.CreateSubKey("Programmable")) { }
                }
            }
        }
    }
}
