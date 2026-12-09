using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows;
using CoolWord.Core;
using CoolWord.Modules.AdminFormat;
using CoolWord.Modules.NameSplit;
using CoolWord.Modules.NumberToText;
using CoolWord.Modules.Pdf;
using CoolWord.Modules.QuickInput;
using CoolWord.Modules.TextUtilities;
using CoolWord.Modules.WordToWord;
using CoolWord.Modules.WordToExcel;
using CoolWord.Modules.WordToPowerPoint;
using CoolWord.Modules.BatchEmail;
using CoolWord.Modules.ImageTools;
using CoolWord.Modules.GoogleTranslate;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace CoolWord.AddIn
{
    [ComVisible(true)]
    [Guid("4D7E9A11-8B2C-4F6D-9E3A-1C2B3D4E5F6A")]
    [ProgId("CoolWord.AddIn")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class CoolWordAddIn : IDTExtensibility2, Office.IRibbonExtensibility, Office.ICustomTaskPaneConsumer
    {
        private Word.Application _wordApp;
        private WordDocumentService _wordService;
        private Office.IRibbonUI _ribbon;
        private Office.ICTPFactory _ctpFactory;
        private Office.CustomTaskPane _customTaskPane;
        private TaskPaneHost _taskPaneHost;

        public static void Log(string message)
        {
            try
            {
                string logDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "CoolWord");
                if (!Directory.Exists(logDir)) Directory.CreateDirectory(logDir);
                string logFile = Path.Combine(logDir, "addin_debug.log");
                File.AppendAllText(logFile, string.Format("[{0:yyyy-MM-dd HH:mm:ss.fff}] {1}\r\n", DateTime.Now, message));
            }
            catch { }
        }

        private static bool _resolverRegistered;
        private static readonly object ResolverLock = new object();

        static CoolWordAddIn()
        {
            EnsureAssemblyResolverRegistered();
            Log("CoolWordAddIn static ctor: AssemblyResolve registered.");
        }

        public static void EnsureAssemblyResolverRegistered()
        {
            lock (ResolverLock)
            {
                if (_resolverRegistered) return;
                _resolverRegistered = true;
                AppDomain.CurrentDomain.AssemblyResolve += OnAssemblyResolve;
            }
        }

        public CoolWordAddIn()
        {
            EnsureAssemblyResolverRegistered();
            Log("CoolWordAddIn instance created.");
        }

        private static Assembly OnAssemblyResolve(object sender, ResolveEventArgs args)
        {
            try
            {
                AssemblyName requestedName = new AssemblyName(args.Name);
                Assembly selfAsm = typeof(CoolWordAddIn).Assembly;

                string baseDir = Path.GetDirectoryName(selfAsm.Location);
                if (!string.IsNullOrEmpty(baseDir))
                {
                    string candidate = Path.Combine(baseDir, requestedName.Name + ".dll");
                    if (File.Exists(candidate))
                    {
                        Log("AssemblyResolve resolved from disk: " + requestedName.Name);
                        return Assembly.LoadFrom(candidate);
                    }
                }

                string resName = "CoolWord.Libs." + requestedName.Name + ".dll";
                using (Stream resStream = selfAsm.GetManifestResourceStream(resName))
                {
                    if (resStream != null)
                    {
                        byte[] bytes = new byte[resStream.Length];
                        int offset = 0;
                        while (offset < bytes.Length)
                        {
                            int read = resStream.Read(bytes, offset, bytes.Length - offset);
                            if (read <= 0) break;
                            offset += read;
                        }
                        Log("AssemblyResolve resolved from embedded resource: " + resName);
                        return Assembly.Load(bytes);
                    }
                }
            }
            catch (Exception ex)
            {
                Log("AssemblyResolve error: " + ex.Message);
            }
            return null;
        }

        #region IDTExtensibility2

        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            Log(string.Format("OnConnection called: ConnectMode={0}, App={1}", ConnectMode, Application != null));
            try
            {
                if (AddInInst != null)
                {
                    try
                    {
                        AddInInst.GetType().InvokeMember("Object", BindingFlags.SetProperty, null, AddInInst, new object[] { this });
                    }
                    catch { }
                }

                _wordApp = Application as Word.Application;
                _wordService = new WordDocumentService(_wordApp);
                _wordService.SelectionChanged += (s, e) =>
                {
                    if (_ribbon != null)
                    {
                        try { _ribbon.Invalidate(); } catch { }
                    }
                };

                SettingsService.SettingsChanged += (s, e) =>
                {
                    if (_ribbon != null)
                    {
                        try { _ribbon.Invalidate(); } catch { }
                    }
                };
                Log("OnConnection initialized WordDocumentService successfully.");
            }
            catch (Exception ex)
            {
                Log("OnConnection ERROR: " + ex);
            }
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            try
            {
                if (_customTaskPane != null)
                {
                    _customTaskPane.Visible = false;
                    _customTaskPane = null;
                }
                if (_wordService != null)
                {
                    _wordService.Attach(null);
                    _wordService = null;
                }
                _wordApp = null;
            }
            catch { }
        }

        public void OnAddInsUpdate(ref Array custom)
        {
        }

        public void OnStartupComplete(ref Array custom)
        {
        }

        public void OnBeginShutdown(ref Array custom)
        {
        }

        #endregion

        #region IRibbonExtensibility

        public string GetCustomUI(string RibbonID)
        {
            Log(string.Format("GetCustomUI called with RibbonID={0}", RibbonID));
            try
            {
                string overrideFile = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "CoolWord", "test_ribbon.xml");
                if (File.Exists(overrideFile))
                {
                    string xml = File.ReadAllText(overrideFile);
                    Log(string.Format("GetCustomUI loaded test_ribbon.xml override ({0} bytes)", xml.Length));
                    return xml;
                }

                Assembly asm = typeof(CoolWordAddIn).Assembly;
                using (Stream stream = asm.GetManifestResourceStream("CoolWord.AddIn.Ribbon.xml"))
                {
                    if (stream != null)
                    {
                        using (StreamReader reader = new StreamReader(stream))
                        {
                            string xml = reader.ReadToEnd();
                            Log(string.Format("GetCustomUI successfully loaded embedded Ribbon.xml ({0} bytes)", xml.Length));
                            return xml;
                        }
                    }
                }

                string dir = Path.GetDirectoryName(asm.Location);
                string fileCandidate = Path.Combine(dir ?? "", "Ribbon.xml");
                if (File.Exists(fileCandidate))
                {
                    string xml = File.ReadAllText(fileCandidate);
                    Log(string.Format("GetCustomUI successfully loaded disk Ribbon.xml ({0} bytes)", xml.Length));
                    return xml;
                }
                Log("GetCustomUI WARNING: Ribbon.xml was NOT found in embedded resources or on disk!");
            }
            catch (Exception ex)
            {
                Log("GetCustomUI ERROR: " + ex);
            }

            return string.Empty;
        }

        #endregion

        #region ICustomTaskPaneConsumer

        public void CTPFactoryAvailable(Office.ICTPFactory CTPFactoryInst)
        {
            _ctpFactory = CTPFactoryInst;
        }

        private void EnsureTaskPaneCreated()
        {
            if (_customTaskPane != null || _ctpFactory == null)
                return;

            try
            {
                _customTaskPane = _ctpFactory.CreateCTP(
                    "CoolWord.TaskPaneHost",
                    "CoolWord - Công Cụ Tiếng Việt",
                    Type.Missing);

                _customTaskPane.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
                _customTaskPane.Width = 380;
                _customTaskPane.VisibleStateChange += OnTaskPaneVisibleStateChange;

                _taskPaneHost = _customTaskPane.ContentControl as TaskPaneHost;
                if (_taskPaneHost != null)
                {
                    _taskPaneHost.InitializeControl(_wordService);
                }
            }
            catch (Exception ex)
            {
                NotifyStatus("Không thể khởi tạo bảng công cụ CoolWord: " + ex.Message);
            }
        }

        private void OnTaskPaneVisibleStateChange(Office.CustomTaskPane CustomTaskPaneInst)
        {
            if (_ribbon != null)
            {
                try { _ribbon.InvalidateControl("btnToggleTaskPane"); } catch { }
            }
        }

        #endregion

        #region Ribbon & Context Menu Callbacks

        public void OnRibbonLoad(Office.IRibbonUI ribbonUI)
        {
            Log(string.Format("OnRibbonLoad called: ribbonUI={0}", ribbonUI != null));
            _ribbon = ribbonUI;
        }

        public string GetContextQuickLabel(Office.IRibbonControl control)
        {
            try
            {
                if (_wordService == null)
                    return "CoolWord: Đổi số ra chữ Tiếng Việt";

                string selected = _wordService.GetSelectedText();
                if (string.IsNullOrWhiteSpace(selected))
                    return "CoolWord: Đổi số ra chữ Tiếng Việt";

                NumberConvertOptions options = SettingsService.Current.ToNumberConvertOptions();
                ParsedNumberInfo parsed = NumberExtractor.Extract(selected, options.ReadingMode);
                if (!parsed.IsValid)
                    return "CoolWord: Đổi số ra chữ Tiếng Việt";

                string words = VietnameseNumberConverter.ConvertParsed(parsed, options);
                if (string.IsNullOrEmpty(words))
                    return "CoolWord: Đổi số ra chữ Tiếng Việt";

                string displayWords = words.Length > 52 ? words.Substring(0, 49) + "..." : words;
                return string.Format("Đổi số: \"{0}\"", displayWords);
            }
            catch
            {
                return "CoolWord: Đổi số ra chữ Tiếng Việt";
            }
        }

        public void OnConvertQuickClick(Office.IRibbonControl control)
        {
            ExecuteConvertWithMode(null);
        }

        public void OnConvertAppendParenClick(Office.IRibbonControl control)
        {
            ExecuteConvertWithMode(WordInsertMode.AppendInParentheses);
        }

        public void OnConvertReplaceClick(Office.IRibbonControl control)
        {
            ExecuteConvertWithMode(WordInsertMode.ReplaceSelection);
        }

        public void OnConvertAppendLabelClick(Office.IRibbonControl control)
        {
            ExecuteConvertWithMode(WordInsertMode.AppendWithLabelInParentheses);
        }

        public void OnConvertNewLineClick(Office.IRibbonControl control)
        {
            ExecuteConvertWithMode(WordInsertMode.AppendOnNewLine);
        }

        public void OnConvertBatchClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            NumberConvertOptions options = SettingsService.Current.ToNumberConvertOptions();
            _wordService.ConvertAllNumbersInSelection(options, out status);
            NotifyStatus(status);
        }

        public void OnCopyConvertedClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string selected = _wordService.GetSelectedText();
            NumberConvertOptions options = SettingsService.Current.ToNumberConvertOptions();
            ParsedNumberInfo parsed = NumberExtractor.Extract(selected, options.ReadingMode);
            if (!parsed.IsValid)
            {
                NotifyStatus("Vui lòng bôi đen một con số hợp lệ để sao chép kết quả đọc số.");
                return;
            }

            string words = VietnameseNumberConverter.ConvertParsed(parsed, options);
            try
            {
                Clipboard.SetText(words);
                SettingsService.Current.AddHistory(parsed.MatchedText, words);
                SettingsService.Save();
                NotifyStatus("Đã sao chép vào Clipboard: " + words);
            }
            catch (Exception ex)
            {
                NotifyStatus("Lỗi sao chép: " + ex.Message);
            }
        }

        public void OnSetUnitVnd(Office.IRibbonControl control)
        {
            SettingsService.Current.ReadingMode = (int)NumberReadingMode.CurrencyVnd;
            SettingsService.Save();
            NotifyStatus("Đã chuyển sang chế độ đọc: Tiền Việt Nam (đồng)");
        }

        public void OnSetUnitUsd(Office.IRibbonControl control)
        {
            SettingsService.Current.ReadingMode = (int)NumberReadingMode.CurrencyUsd;
            SettingsService.Save();
            NotifyStatus("Đã chuyển sang chế độ đọc: Ngoại tệ USD (đô la Mỹ / xu)");
        }

        public void OnSetUnitPure(Office.IRibbonControl control)
        {
            SettingsService.Current.ReadingMode = (int)NumberReadingMode.PureNumber;
            SettingsService.Save();
            NotifyStatus("Đã chuyển sang chế độ đọc: Số thuần túy");
        }

        public void OnSetDialectCommon(Office.IRibbonControl control)
        {
            SettingsService.Current.Dialect = (int)VietnameseDialect.MixedCommon;
            SettingsService.Save();
            NotifyStatus("Đã chọn phương ngữ: Phổ thông hành chính (nghìn, lẻ, tư)");
        }

        public void OnSetDialectNorth(Office.IRibbonControl control)
        {
            SettingsService.Current.Dialect = (int)VietnameseDialect.StandardNorth;
            SettingsService.Save();
            NotifyStatus("Đã chọn phương ngữ: Chuẩn Bắc Bộ (nghìn, linh, tư)");
        }

        public void OnSetDialectSouth(Office.IRibbonControl control)
        {
            SettingsService.Current.Dialect = (int)VietnameseDialect.StandardSouth;
            SettingsService.Save();
            NotifyStatus("Đã chọn phương ngữ: Chuẩn Nam Bộ (ngàn, lẻ, bốn)");
        }

        public bool GetItalicPressed(Office.IRibbonControl control)
        {
            return SettingsService.Current.ItalicizeConvertedText;
        }

        public void OnToggleItalic(Office.IRibbonControl control, bool pressed)
        {
            SettingsService.Current.ItalicizeConvertedText = pressed;
            SettingsService.Save();
            NotifyStatus(pressed ? "Đã bật in nghiêng chữ khi chèn." : "Đã tắt in nghiêng chữ khi chèn.");
        }

        public void OnCleanTextClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.TransformSelectedText(TextCleanModule.NormalizeVietnameseText, "Chuẩn hóa dấu câu & khoảng trắng", out status);
            NotifyStatus(status);
        }

        public void OnCaseTitleClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.TransformSelectedText(TextCleanModule.ToTitleCaseVi, "Viết Hoa Đầu Mỗi Từ", out status);
            NotifyStatus(status);
        }

        public void OnCaseSentenceClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.TransformSelectedText(TextCleanModule.ToSentenceCaseVi, "Viết hoa đầu câu", out status);
            NotifyStatus(status);
        }

        public void OnCaseUpperClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            CultureInfo vi = new CultureInfo("vi-VN");
            _wordService.TransformSelectedText(t => t.ToUpper(vi), "Đổi sang CHỮ IN HOA", out status);
            NotifyStatus(status);
        }

        public void OnCaseLowerClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            CultureInfo vi = new CultureInfo("vi-VN");
            _wordService.TransformSelectedText(t => t.ToLower(vi), "Đổi sang chữ thường", out status);
            NotifyStatus(status);
        }

        public bool GetTaskPanePressed(Office.IRibbonControl control)
        {
            return _customTaskPane != null && _customTaskPane.Visible;
        }

        public void OnToggleTaskPane(Office.IRibbonControl control, bool pressed)
        {
            EnsureTaskPaneCreated();
            if (_customTaskPane != null)
            {
                _customTaskPane.Visible = pressed;
            }
        }

        public void OnOpenTaskPaneFromContext(Office.IRibbonControl control)
        {
            EnsureTaskPaneCreated();
            if (_customTaskPane != null)
            {
                _customTaskPane.Visible = true;
            }
            if (_ribbon != null)
            {
                try { _ribbon.InvalidateControl("btnToggleTaskPane"); } catch { }
            }
        }

        public void OnDecree30OneClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.ApplyDecree30FullStandard(new AdminDocOptions(), out status);
            NotifyStatus(status);
        }

        public void OnInsertQuocHieuClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.InsertDecree30Header(new AdminDocOptions(), out status);
            NotifyStatus(status);
        }

        public void OnInsertNoiNhanChuKyClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.InsertDecree30FooterSignature(new AdminDocOptions(), out status);
            NotifyStatus(status);
        }

        public void OnDecree30MarginsOnlyClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.ApplyDecree30MarginsOnly(new AdminDocOptions(), out status);
            NotifyStatus(status);
        }

        public void OnCleanDocGarbageClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.CleanFullDocumentGarbage(out status);
            NotifyStatus(status);
        }

        public void OnOpenDecree30PaneClick(Office.IRibbonControl control)
        {
            EnsureTaskPaneCreated();
            if (_customTaskPane != null)
            {
                _customTaskPane.Visible = true;
            }
            if (_taskPaneHost != null && _taskPaneHost.WpfControl != null)
            {
                _taskPaneHost.WpfControl.SelectModule("admin-decree30");
            }
            if (_ribbon != null)
            {
                try { _ribbon.InvalidateControl("btnToggleTaskPane"); } catch { }
            }
        }

        #region Callbacks Nhóm In Ấn & Xuất Bản

        public void OnPrintCurrentPageClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.PrintCurrentPage(out status);
            NotifyStatus(status);
        }

        public void OnPrintManualDuplexClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.PrintManualDuplex(out status);
            NotifyStatus(status);
        }

        public void OnPrintOddPagesClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.PrintOddPagesOnly(out status);
            NotifyStatus(status);
        }

        public void OnPrintEvenPagesClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.PrintEvenPagesOnly(out status);
            NotifyStatus(status);
        }

        public void OnPrintSelectionClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.PrintSelection(out status);
            NotifyStatus(status);
        }

        public void OnPrintTwoPagesPerSheetClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.PrintTwoPagesPerSheet(out status);
            NotifyStatus(status);
        }

        public void OnExportPdfClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.ExportQuickPdf(null, out status);
            NotifyStatus(status);
        }

        #endregion

        #region Callbacks Nhóm Tiện Ích & Xuất Bản PDF

        public void OnExportAccountingPdfAClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.ExportAccountingPdfA(null, out status);
            NotifyStatus(status);
        }

        public void OnExportQuickPdfClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.ExportQuickPdf(null, out status);
            NotifyStatus(status);
        }

        public void OnExportSelectionPdfClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.ExportSelectionToPdf(null, out status);
            NotifyStatus(status);
        }

        public void OnExportCurrentPagePdfClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.ExportCurrentPageToPdf(null, out status);
            NotifyStatus(status);
        }

        public void OnExportOptimizedPdfClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            PdfOptions opts = new PdfOptions
            {
                OptimizeForMinimumSize = true,
                OpenAfterExport = true
            };
            string status;
            _wordService.ExportCustomPdf(opts, null, out status);
            NotifyStatus(status);
        }

        public void OnWatermarkThanhToanClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.AddAccountingWatermark("ĐÃ THANH TOÁN", out status);
            NotifyStatus(status);
        }

        public void OnWatermarkKiemToanClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.AddAccountingWatermark("ĐÃ KIỂM TOÁN", out status);
            NotifyStatus(status);
        }

        public void OnWatermarkBanSaoClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.AddAccountingWatermark("BẢN SAO KẾ TOÁN", out status);
            NotifyStatus(status);
        }

        public void OnWatermarkNoiBoClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.AddAccountingWatermark("LƯU HÀNH NỘI BỘ", out status);
            NotifyStatus(status);
        }

        public void OnRemoveWatermarkClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.RemoveAccountingWatermark(out status);
            NotifyStatus(status);
        }

        public void OnOpenPdfPaneClick(Office.IRibbonControl control)
        {
            EnsureTaskPaneCreated();
            if (_customTaskPane != null)
            {
                _customTaskPane.Visible = true;
            }
            if (_taskPaneHost != null && _taskPaneHost.WpfControl != null)
            {
                _taskPaneHost.WpfControl.SelectModule("pdf-utilities");
            }
            if (_ribbon != null)
            {
                try { _ribbon.InvalidateControl("btnToggleTaskPane"); } catch { }
            }
        }

        #endregion

        #region Callbacks Nhóm Nhập Liệu Nhanh

        public void OnSaveSelectionAsSnippetClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            bool ok = _wordService.SaveCurrentSelectionAsSnippet(null, "Cá nhân", null, out status);
            NotifyStatus(status);
            if (ok)
            {
                EnsureTaskPaneCreated();
                if (_customTaskPane != null)
                {
                    _customTaskPane.Visible = true;
                }
                if (_taskPaneHost != null && _taskPaneHost.WpfControl != null)
                {
                    _taskPaneHost.WpfControl.SelectModule("quick-input");
                }
            }
        }

        public void OnInsertSnippetLuatDn(Office.IRibbonControl control)
        {
            InsertSnippetById("snip-luat-dn");
        }

        public void OnInsertSnippetLuatLd(Office.IRibbonControl control)
        {
            InsertSnippetById("snip-luat-ld");
        }

        public void OnInsertSnippetNd30(Office.IRibbonControl control)
        {
            InsertSnippetById("snip-nd30");
        }

        public void OnInsertSnippetKinhGui(Office.IRibbonControl control)
        {
            InsertSnippetById("snip-kinh-gui");
        }

        public void OnInsertSnippetHieuLucQd(Office.IRibbonControl control)
        {
            InsertSnippetById("snip-hieu-luc-qd");
        }

        public void OnInsertSnippetDnTamUng(Office.IRibbonControl control)
        {
            InsertSnippetById("snip-dn-tam-ung");
        }

        public void OnInsertSnippetDnThanhToan(Office.IRibbonControl control)
        {
            InsertSnippetById("snip-dn-thanh-toan");
        }

        public void OnInsertSnippetThongTinNh(Office.IRibbonControl control)
        {
            InsertSnippetById("snip-tt-nh");
        }

        public void OnInsertSnippetDieuKhoanTt(Office.IRibbonControl control)
        {
            InsertSnippetById("snip-dk-tt");
        }

        public void OnInsertSnippetCamDoanKt(Office.IRibbonControl control)
        {
            InsertSnippetById("snip-cam-ket-kt");
        }

        public void OnInsertSnippetBaoMat(Office.IRibbonControl control)
        {
            InsertSnippetById("snip-bao-mat");
        }

        public void OnInsertSnippetBatKhaKhang(Office.IRibbonControl control)
        {
            InsertSnippetById("snip-bat-kha-khang");
        }

        public void OnInsertSnippetTranhChap(Office.IRibbonControl control)
        {
            InsertSnippetById("snip-tranh-chap");
        }

        public void OnInsertSnippetBoxUnchecked(Office.IRibbonControl control)
        {
            InsertSnippetById("snip-box-unchecked");
        }

        public void OnInsertSnippetBoxChecked(Office.IRibbonControl control)
        {
            InsertSnippetById("snip-box-checked");
        }

        public void OnInsertSnippetArrow(Office.IRibbonControl control)
        {
            InsertSnippetById("snip-arrow");
        }

        public void OnInsertSnippetStar(Office.IRibbonControl control)
        {
            InsertSnippetById("snip-star");
        }

        public void OnOpenQuickInputPaneClick(Office.IRibbonControl control)
        {
            EnsureTaskPaneCreated();
            if (_customTaskPane != null)
            {
                _customTaskPane.Visible = true;
            }
            if (_taskPaneHost != null && _taskPaneHost.WpfControl != null)
            {
                _taskPaneHost.WpfControl.SelectModule("quick-input");
            }
            if (_ribbon != null)
            {
                try { _ribbon.InvalidateControl("btnToggleTaskPane"); } catch { }
            }
        }

        private void InsertSnippetById(string snippetId)
        {
            if (_wordService == null || string.IsNullOrEmpty(snippetId)) return;

            QuickSnippet snip = QuickInputService.GetAllSnippets()
                .FirstOrDefault(s => string.Equals(s.Id, snippetId, StringComparison.OrdinalIgnoreCase));
            if (snip != null)
            {
                string status;
                _wordService.InsertTextSnippet(snip.Content, out status);
                NotifyStatus(status);
            }
        }

        #endregion

        #region Callbacks Nhóm Tách Họ - Tên

        public void OnSplitNameTable2Click(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.SplitTableColumn2(out status);
            NotifyStatus(status);
        }

        public void OnSplitNameTable3Click(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.SplitTableColumn3(out status);
            NotifyStatus(status);
        }

        public void OnMergeNameColumnsClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.MergeTableColumns(out status);
            NotifyStatus(status);
        }

        public void OnSplitNameSelectionTextClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.SplitSelectedTextLines("\t", out status);
            NotifyStatus(status);
        }

        public void OnNormalizeNameSelectionClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.NormalizeSelectedNames(out status);
            NotifyStatus(status);
        }

        public void OnOpenNameSplitPaneClick(Office.IRibbonControl control)
        {
            EnsureTaskPaneCreated();
            if (_customTaskPane != null)
            {
                _customTaskPane.Visible = true;
            }
            if (_taskPaneHost != null && _taskPaneHost.WpfControl != null)
            {
                _taskPaneHost.WpfControl.SelectModule("name-split");
            }
            if (_ribbon != null)
            {
                try { _ribbon.InvalidateControl("btnToggleTaskPane"); } catch { }
            }
        }

        #endregion

        #region Callbacks Nhóm Word ➔ Word

        public void OnConvertTcvnToUnicodeClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.ConvertEncodingToUnicode(false, "TCVN3", out status);
            NotifyStatus(status);
        }

        public void OnConvertVniToUnicodeClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.ConvertEncodingToUnicode(false, "VNI", out status);
            NotifyStatus(status);
        }

        public void OnSaveAsDocxClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.SaveAsDocx(out status);
            NotifyStatus(status);
        }

        public void OnSaveAsDoc97Click(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.SaveAsDoc97(out status);
            NotifyStatus(status);
        }

        public void OnConvertDocmFolderToDocxClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;

            string selectedFolder = string.Empty;
            using (var fbd = new System.Windows.Forms.FolderBrowserDialog())
            {
                fbd.Description = "Chọn thư mục chứa các file Word Macro (.docm) cần chuyển đổi sang .docx (Có sao lưu an toàn):";
                fbd.ShowNewFolderButton = false;
                if (fbd.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    selectedFolder = fbd.SelectedPath;
                }
            }

            if (string.IsNullOrEmpty(selectedFolder)) return;

            string status;
            _wordService.ConvertDocmFolderToDocx(selectedFolder, false, true, out status);
            NotifyStatus(status);
        }

        public void OnMergeWordDocsClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.MergeWordDocuments(null, out status);
            NotifyStatus(status);
        }

        public void OnSplitWordBySectionsClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.SplitDocumentBySections(null, out status);
            NotifyStatus(status);
        }

        public void OnSplitWordByPagesClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.SplitDocumentByPages(null, out status);
            NotifyStatus(status);
        }

        public void OnOpenWordToWordPaneClick(Office.IRibbonControl control)
        {
            EnsureTaskPaneCreated();
            if (_customTaskPane != null)
            {
                _customTaskPane.Visible = true;
            }
            if (_taskPaneHost != null && _taskPaneHost.WpfControl != null)
            {
                _taskPaneHost.WpfControl.SelectModule("word-to-word");
            }
            if (_ribbon != null)
            {
                try { _ribbon.InvalidateControl("btnToggleTaskPane"); } catch { }
            }
        }

        #endregion

        #region Callbacks Nhóm Word ➔ Excel

        public void OnExportAllTablesExcelClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.ExportAllTablesToExcel(null, true, false, out status);
            NotifyStatus(status);
        }

        public void OnExportSelectedTableExcelClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.ExportSelectedTableToExcel(null, true, out status);
            NotifyStatus(status);
        }

        public void OnExportAccountingTableExcelClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.ExportAccountingTableToExcel(null, true, out status);
            NotifyStatus(status);
        }

        public void OnExportParagraphsExcelClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.ExportParagraphsToExcel(null, true, out status);
            NotifyStatus(status);
        }

        public void OnOpenWordToExcelPaneClick(Office.IRibbonControl control)
        {
            EnsureTaskPaneCreated();
            if (_customTaskPane != null)
            {
                _customTaskPane.Visible = true;
            }
            if (_taskPaneHost != null && _taskPaneHost.WpfControl != null)
            {
                _taskPaneHost.WpfControl.SelectModule("word-to-excel");
            }
            if (_ribbon != null)
            {
                try { _ribbon.InvalidateControl("btnToggleTaskPane"); } catch { }
            }
        }

        #endregion

        #region Callbacks Nhóm Word ➔ PowerPoint

        public void OnCreateSlidesFromHeadingsClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.CreateSlidesFromHeadings(null, true, out status);
            NotifyStatus(status);
        }

        public void OnCreateSlidesFromPagesClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.CreateSlidesFromPages(null, true, out status);
            NotifyStatus(status);
        }

        public void OnCreateSlidesFromSectionsClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.CreateSlidesFromSections(null, true, out status);
            NotifyStatus(status);
        }

        public void OnExportTablesToSlidesClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.ExportTablesToSlides(null, true, out status);
            NotifyStatus(status);
        }

        public void OnCreateFinancialPptClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.CreateFinancialPresentation(null, true, out status);
            NotifyStatus(status);
        }

        public void OnOpenWordToPowerPointPaneClick(Office.IRibbonControl control)
        {
            EnsureTaskPaneCreated();
            if (_customTaskPane != null)
            {
                _customTaskPane.Visible = true;
            }
            if (_taskPaneHost != null && _taskPaneHost.WpfControl != null)
            {
                _taskPaneHost.WpfControl.SelectModule("word-to-ppt");
            }
            if (_ribbon != null)
            {
                try { _ribbon.InvalidateControl("btnToggleTaskPane"); } catch { }
            }
        }

        #endregion

        #region Callbacks Ribbon Image Loader

        public stdole.IPictureDisp GetRibbonImage(Office.IRibbonControl control)
        {
            if (control == null) return null;
            Log("GetRibbonImage called for: " + control.Id);
            try
            {
                System.Drawing.Bitmap bmp = null;
                switch (control.Id)
                {
                    case "menuBatchMail":
                        bmp = RibbonIconFactory.CreateMailMergeIcon();
                        break;
                    case "menuImageTools":
                        bmp = RibbonIconFactory.CreateImageToolsIcon();
                        break;
                    case "menuGoogleTranslate":
                        bmp = RibbonIconFactory.CreateGoogleTranslateIcon();
                        break;
                    case "menuTableOfContents":
                        bmp = RibbonIconFactory.CreateTableOfContentsIcon();
                        break;
                    case "menuQrCode":
                        bmp = RibbonIconFactory.CreateQrCodeIcon();
                        break;
                }

                if (bmp != null)
                {
                    return PictureDispConverter.ToIPictureDisp(bmp);
                }
            }
            catch (Exception ex)
            {
                Log("GetRibbonImage error: " + ex);
            }
            return null;
        }

        #endregion

        #region Callbacks Nhóm Gửi Mail Hàng Loạt

        public void OnSendCurrentDocPdfClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.SendCurrentDocumentViaEmail(string.Empty, string.Empty, string.Empty, true, out status);
            NotifyStatus(status);
        }

        public void OnSendCurrentDocDocxClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.SendCurrentDocumentViaEmail(string.Empty, string.Empty, string.Empty, false, out status);
            NotifyStatus(status);
        }

        public void OnSendAccountingVouchersClick(Office.IRibbonControl control)
        {
            EnsureTaskPaneCreated();
            if (_customTaskPane != null) _customTaskPane.Visible = true;
            if (_taskPaneHost != null && _taskPaneHost.WpfControl != null)
            {
                _taskPaneHost.WpfControl.SelectModule("batch-email");
            }
            if (_ribbon != null) try { _ribbon.InvalidateControl("btnToggleTaskPane"); } catch { }
        }

        public void OnBatchMailMergeClick(Office.IRibbonControl control)
        {
            EnsureTaskPaneCreated();
            if (_customTaskPane != null) _customTaskPane.Visible = true;
            if (_taskPaneHost != null && _taskPaneHost.WpfControl != null)
            {
                _taskPaneHost.WpfControl.SelectModule("batch-email");
            }
            if (_ribbon != null) try { _ribbon.InvalidateControl("btnToggleTaskPane"); } catch { }
        }

        public void OnOpenBatchEmailPaneClick(Office.IRibbonControl control)
        {
            EnsureTaskPaneCreated();
            if (_customTaskPane != null) _customTaskPane.Visible = true;
            if (_taskPaneHost != null && _taskPaneHost.WpfControl != null)
            {
                _taskPaneHost.WpfControl.SelectModule("batch-email");
            }
            if (_ribbon != null) try { _ribbon.InvalidateControl("btnToggleTaskPane"); } catch { }
        }

        #endregion

        #region Callbacks Nhóm Xử Lý Hình Ảnh

        public void OnExportAllImagesClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.ExportAllImages(null, out status);
            NotifyStatus(status);
        }

        public void OnCenterAllImagesClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.CenterAllImages(out status);
            NotifyStatus(status);
        }

        public void OnInsertOfficialStampClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.InsertOfficialStampOrSignature(null, true, 130f, out status);
            NotifyStatus(status);
        }

        public void OnBatchInsertImagesClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.BatchInsertImages(null, 360f, out status);
            NotifyStatus(status);
        }

        public void OnOpenImageToolsPaneClick(Office.IRibbonControl control)
        {
            EnsureTaskPaneCreated();
            if (_customTaskPane != null) _customTaskPane.Visible = true;
            if (_taskPaneHost != null && _taskPaneHost.WpfControl != null)
            {
                _taskPaneHost.WpfControl.SelectModule("image-tools");
            }
            if (_ribbon != null) try { _ribbon.InvalidateControl("btnToggleTaskPane"); } catch { }
        }

        #endregion

        #region Callbacks Nhóm Google Dịch

        public void OnTranslateSelectionAppendClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.TranslateSelectedText("auto", "vi", false, out status);
            NotifyStatus(status);
        }

        public void OnTranslateSelectionReplaceClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.TranslateSelectedText("auto", "vi", true, out status);
            NotifyStatus(status);
        }

        public void OnTranslateEntireDocClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.TranslateEntireDocument("auto", "vi", out status);
            NotifyStatus(status);
        }

        public void OnInsertBilingualFinancialTableClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.TranslateFinancialAndLegalTerms("en", true, out status);
            NotifyStatus(status);
        }

        public void OnOpenGoogleTranslatePaneClick(Office.IRibbonControl control)
        {
            EnsureTaskPaneCreated();
            if (_customTaskPane != null) _customTaskPane.Visible = true;
            if (_taskPaneHost != null && _taskPaneHost.WpfControl != null)
            {
                _taskPaneHost.WpfControl.SelectModule("google-translate");
            }
            if (_ribbon != null) try { _ribbon.InvalidateControl("btnToggleTaskPane"); } catch { }
        }

        #endregion

        #region Callbacks Nhóm Tạo Mục Lục (Table of Contents)

        public void OnInsertTocStandardClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.InsertTableOfContents(3, true, out status);
            NotifyStatus(status);
        }

        public void OnInsertTocDetailedClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.InsertTableOfContents(5, true, out status);
            NotifyStatus(status);
        }

        public void OnInsertAccountingTocClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.InsertAccountingFinancialToc(true, out status);
            NotifyStatus(status);
        }

        public void OnAutoAssignHeadingsClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            int count;
            string status;
            _wordService.AutoAssignHeadings(out count, out status);
            NotifyStatus(status);
        }

        public void OnInsertTableOfTablesClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.InsertTableOfFigures(true, true, out status);
            NotifyStatus(status);
        }

        public void OnInsertTableOfFiguresClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.InsertTableOfFigures(false, true, out status);
            NotifyStatus(status);
        }

        public void OnUpdateAllTocClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.UpdateAllTablesOfContents(true, out status);
            NotifyStatus(status);
        }

        public void OnUpdateTocPageNumbersOnlyClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.UpdateAllTablesOfContents(false, out status);
            NotifyStatus(status);
        }

        public void OnFormatTocDecree30Click(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.FormatTableOfContentsDecree30(out status);
            NotifyStatus(status);
        }

        public void OnDeleteAllTocClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            _wordService.DeleteAllTablesOfContents(out status);
            NotifyStatus(status);
        }

        public void OnOpenTocPaneClick(Office.IRibbonControl control)
        {
            EnsureTaskPaneCreated();
            if (_customTaskPane != null) _customTaskPane.Visible = true;
            if (_taskPaneHost != null && _taskPaneHost.WpfControl != null)
            {
                _taskPaneHost.WpfControl.SelectModule("table-of-contents");
            }
            if (_ribbon != null) try { _ribbon.InvalidateControl("btnToggleTaskPane"); } catch { }
        }

        #endregion

        #region Callbacks Nhóm Mã QR Code

        public void OnInsertQrFromSelectionClick(Office.IRibbonControl control)
        {
            if (_wordService == null) return;
            string status;
            bool ok = _wordService.InsertQrCodeFromSelection(out status);
            NotifyStatus(status);
        }

        public void OnInsertVietQrQuickClick(Office.IRibbonControl control)
        {
            EnsureTaskPaneCreated();
            if (_customTaskPane != null) _customTaskPane.Visible = true;
            if (_taskPaneHost != null && _taskPaneHost.WpfControl != null)
            {
                _taskPaneHost.WpfControl.SelectModule("qr-code");
            }
            if (_ribbon != null) try { _ribbon.InvalidateControl("btnToggleTaskPane"); } catch { }
            NotifyStatus("Đã mở bảng điều khiển tạo mã VietQR thanh toán ngân hàng.");
        }

        public void OnInsertVCardQrClick(Office.IRibbonControl control)
        {
            EnsureTaskPaneCreated();
            if (_customTaskPane != null) _customTaskPane.Visible = true;
            if (_taskPaneHost != null && _taskPaneHost.WpfControl != null)
            {
                _taskPaneHost.WpfControl.SelectModule("qr-code");
            }
            if (_ribbon != null) try { _ribbon.InvalidateControl("btnToggleTaskPane"); } catch { }
            NotifyStatus("Đã mở bảng điều khiển tạo mã QR Danh thiếp vCard.");
        }

        public void OnInsertAdminDocQrClick(Office.IRibbonControl control)
        {
            EnsureTaskPaneCreated();
            if (_customTaskPane != null) _customTaskPane.Visible = true;
            if (_taskPaneHost != null && _taskPaneHost.WpfControl != null)
            {
                _taskPaneHost.WpfControl.SelectModule("qr-code");
            }
            if (_ribbon != null) try { _ribbon.InvalidateControl("btnToggleTaskPane"); } catch { }
            NotifyStatus("Đã mở bảng điều khiển tạo mã QR Tra cứu văn bản hành chính.");
        }

        public void OnOpenQrCodePaneClick(Office.IRibbonControl control)
        {
            EnsureTaskPaneCreated();
            if (_customTaskPane != null) _customTaskPane.Visible = true;
            if (_taskPaneHost != null && _taskPaneHost.WpfControl != null)
            {
                _taskPaneHost.WpfControl.SelectModule("qr-code");
            }
            if (_ribbon != null) try { _ribbon.InvalidateControl("btnToggleTaskPane"); } catch { }
            NotifyStatus("Đã mở bảng điều khiển Tạo Mã QR Code.");
        }

        #endregion

        private void ExecuteConvertWithMode(WordInsertMode? overrideInsertMode)
        {
            if (_wordService == null) return;

            NumberConvertOptions options = SettingsService.Current.ToNumberConvertOptions();
            if (overrideInsertMode.HasValue)
            {
                options.InsertMode = overrideInsertMode.Value;
                SettingsService.Current.InsertMode = (int)overrideInsertMode.Value;
                SettingsService.Save();
            }

            string converted;
            string status;
            _wordService.ConvertSelectedNumber(options, out converted, out status);
            NotifyStatus(status);
        }

        private void NotifyStatus(string message)
        {
            if (string.IsNullOrWhiteSpace(message)) return;

            try
            {
                if (_wordApp != null)
                {
                    _wordApp.StatusBar = "CoolWord: " + message;
                }
            }
            catch { }

            try
            {
                if (_taskPaneHost != null && _taskPaneHost.WpfControl != null)
                {
                    _taskPaneHost.WpfControl.UpdateStatus(message);
                }
            }
            catch { }
        }

        #endregion
    }
}
