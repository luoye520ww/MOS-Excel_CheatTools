using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace MosExcelTools
{
    public class Form1 : Form
    {
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wp, string lp);
        private const int EM_SETCUEBANNER = 0x1501;

        private const string HintExtra = "可掛載額外匯入用 .txt / .csv / 圖片檔（支援多選或直接拖入，同目錄會自動掛載）";
        private const string HintPreview = "選中上方任一項目，這裡會顯示完整範本指令文字...";

        private TabControl tabs;
        private TextBox txtExcel, txtWord, txtExtra, boxTask, boxLog;
        private TextBox txtFind, txtPreview;
        private ListBox listCat;
        private ListView listTpl;
        private Button btnExcel, btnWord, btnExtra, btnPreset, btnCheck, btnGo, btnSave, btnOpen, btnDir, btnStop;
        private CheckBox chkOverwrite, chkPQ, chkFix, chkAutoSave;
        private Label lblTip;

        private string lastOutFile;
        private string lastSrcFile;
        private readonly List<string> autoFiles = new List<string>();
        private readonly List<string> userFiles = new List<string>();
        private Dictionary<string, TplItem[]> tplMap;

        private CancellationTokenSource cts;
        private int runSeq = 0;
        private volatile int excelPid = 0;
        private bool busy = false;

        private readonly float scale;
        private readonly Font fNorm;
        private readonly Font fBold;
        private readonly Font fTitle;
        private readonly Font fLog;

        private static readonly Color C_Bg = Color.FromArgb(243, 246, 250);
        private static readonly Color C_Card = Color.White;
        private static readonly Color C_Line = Color.FromArgb(214, 222, 232);
        private static readonly Color C_Blue = Color.FromArgb(26, 115, 232);
        private static readonly Color C_Green = Color.FromArgb(22, 163, 74);
        private static readonly Color C_Red = Color.FromArgb(220, 38, 38);
        private static readonly Color C_OffBg = Color.FromArgb(226, 232, 240);
        private static readonly Color C_OffFg = Color.FromArgb(148, 163, 184);
        private static readonly Color C_Dark = Color.FromArgb(30, 41, 59);
        private static readonly Color C_Gray = Color.FromArgb(100, 116, 139);

        private int Px(int n) { return (int)Math.Round(n * scale); }

        private static string GetUiFontName()
        {
            var set = new HashSet<string>(FontFamily.Families.Select(f => f.Name), StringComparer.OrdinalIgnoreCase);
            foreach (var name in new[] { "Microsoft JhengHei UI", "Microsoft JhengHei", "Microsoft YaHei UI", "Microsoft YaHei", "Segoe UI" })
                if (set.Contains(name)) return name;
            return SystemFonts.MessageBoxFont.Name;
        }

        public Form1()
        {
            using (var g = CreateGraphics())
                scale = Math.Max(1.0f, g.DpiX / 96.0f);

            string fn = GetUiFontName();
            fNorm = new Font(fn, 9.5f, FontStyle.Regular);
            fBold = new Font(fn, 9.5f, FontStyle.Bold);
            fTitle = new Font(fn, 12.5f, FontStyle.Bold);
            fLog = new Font(fn, 9.2f, FontStyle.Regular);

            Text = "MOS-Excel_Tools v1.0-Debug";
            AutoScaleMode = AutoScaleMode.None;
            ClientSize = new Size(Px(980), Px(720));
            MinimumSize = new Size(Px(860), Px(620));
            StartPosition = FormStartPosition.CenterScreen;
            Font = fNorm;
            BackColor = C_Bg;
            ForeColor = C_Dark;
            AllowDrop = true;
            DragEnter += OnDragIn;
            DragDrop += OnDrop;

            InitLayoutUi();
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            // 關視窗的時候要把還在跑的背景 Excel 關掉，不然檔案會一直被鎖著
            StopWorkerNow(false);
            base.OnFormClosing(e);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (cts != null) { try { cts.Dispose(); } catch { } cts = null; }
                if (fNorm != null) fNorm.Dispose();
                if (fBold != null) fBold.Dispose();
                if (fTitle != null) fTitle.Dispose();
                if (fLog != null) fLog.Dispose();
            }
            base.Dispose(disposing);
        }

        private void SafeUi(Action act)
        {
            if (IsDisposed || Disposing || !IsHandleCreated) return;
            try
            {
                if (InvokeRequired) BeginInvoke(act);
                else act();
            }
            catch (ObjectDisposedException) { }
            catch (InvalidOperationException) { }
        }

        private void SetHint(TextBox tb, string text)
        {
            tb.HandleCreated += (s, e) => SendMessage(tb.Handle, EM_SETCUEBANNER, (IntPtr)1, text);
            if (tb.IsHandleCreated) SendMessage(tb.Handle, EM_SETCUEBANNER, (IntPtr)1, text);
        }

        private Button MakeBtn(string text, int h, Color bg, Color fg, bool bold = false)
        {
            var b = new Button
            {
                Text = text,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                MinimumSize = new Size(Px(88), Px(h)),
                Padding = new Padding(Px(12), Px(2), Px(12), Px(2)),
                BackColor = bg,
                ForeColor = fg,
                Font = bold ? fBold : fNorm,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand,
                UseVisualStyleBackColor = false,
                TextAlign = ContentAlignment.MiddleCenter
            };
            b.FlatAppearance.BorderSize = (bg == Color.White || bg == Color.FromArgb(239, 246, 255)) ? 1 : 0;
            b.FlatAppearance.BorderColor = C_Line;
            return b;
        }

        private void ToggleExportBtns(bool on)
        {
            btnSave.Enabled = on;
            btnSave.BackColor = on ? C_Green : C_OffBg;
            btnSave.ForeColor = on ? Color.White : C_OffFg;
            btnOpen.Enabled = on;
            btnDir.Enabled = on;
        }

        private void InitLayoutUi()
        {
            var topBar = new Panel
            {
                Dock = DockStyle.Top,
                Height = Px(44),
                BackColor = Color.FromArgb(22, 50, 92),
                Padding = new Padding(Px(16), 0, Px(16), 0)
            };
            topBar.Controls.Add(new Label
            {
                Text = "MOS-Excel_Tools v1.0-Debug",
                ForeColor = Color.White,
                Font = fTitle,
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft
            });

            var body = new Panel { Dock = DockStyle.Fill, Padding = new Padding(Px(12), Px(10), Px(12), Px(12)), BackColor = C_Bg };
            tabs = new TabControl { Dock = DockStyle.Fill, Padding = new Point(Px(14), Px(6)), Font = fBold };
            var p1 = new TabPage("智能一鍵解題與匯出") { BackColor = C_Bg, Padding = new Padding(Px(10)), Font = fNorm };
            var p2 = new TabPage("全題型範本庫 (69 項)") { BackColor = C_Bg, Padding = new Padding(Px(10)), Font = fNorm };
            tabs.TabPages.Add(p1);
            tabs.TabPages.Add(p2);
            body.Controls.Add(tabs);

            Controls.Add(body);
            Controls.Add(topBar);

            BuildMainPage(p1);
            BuildTemplatePage(p2);
        }

        private void BuildMainPage(TabPage page)
        {
            var root = new TableLayoutPanel { Dock = DockStyle.Fill, RowCount = 5, ColumnCount = 1, BackColor = C_Bg };
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 46));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 54));
            page.Controls.Add(root);

            var card = new Panel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                BackColor = C_Card,
                Padding = new Padding(Px(12), Px(10), Px(12), Px(8)),
                Margin = new Padding(0, 0, 0, Px(8))
            };
            card.Paint += (s, e) => ControlPaint.DrawBorder(e.Graphics, card.ClientRectangle, C_Line, ButtonBorderStyle.Solid);

            var grid = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, RowCount = 4, ColumnCount = 4 };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            for (int i = 0; i < 4; i++) grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            // Excel
            grid.Controls.Add(new Label { Text = "Excel 作業檔案：", AutoSize = true, Anchor = AnchorStyles.Left, Font = fBold, Margin = new Padding(0, Px(6), Px(8), Px(6)) }, 0, 0);
            txtExcel = new TextBox { Dock = DockStyle.Fill, Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(0, Px(5), Px(8), Px(5)), BorderStyle = BorderStyle.FixedSingle };
            SetHint(txtExcel, "點擊右側選擇，或直接拖放 .xlsx / Word / 附屬檔 / 練習資料夾到視窗內...");
            btnExcel = MakeBtn("選擇 .xlsx", 30, Color.White, C_Dark);
            btnExcel.Dock = DockStyle.Fill; btnExcel.Margin = new Padding(0, Px(2), Px(6), Px(2));
            btnExcel.Click += (s, e) => PickExcel();
            btnPreset = MakeBtn("自動識別題庫", 30, Color.FromArgb(239, 246, 255), C_Blue, true);
            btnPreset.Dock = DockStyle.Fill; btnPreset.Margin = new Padding(0, Px(2), 0, Px(2));
            btnPreset.Click += (s, e) => LoadPresetFromExcel();
            grid.Controls.Add(txtExcel, 1, 0);
            grid.Controls.Add(btnExcel, 2, 0);
            grid.Controls.Add(btnPreset, 3, 0);

            // Word
            grid.Controls.Add(new Label { Text = "題目文件(Word)：", AutoSize = true, Anchor = AnchorStyles.Left, Font = fBold, Margin = new Padding(0, Px(6), Px(8), Px(6)) }, 0, 1);
            txtWord = new TextBox { Dock = DockStyle.Fill, Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(0, Px(5), Px(8), Px(5)), BorderStyle = BorderStyle.FixedSingle };
            SetHint(txtWord, "支援 .docx / .doc / .txt（各種列表、表格、文字方塊均自動解析）");
            btnWord = MakeBtn("選擇 Word", 30, Color.White, C_Dark);
            btnWord.Dock = DockStyle.Fill; btnWord.Margin = new Padding(0, Px(2), Px(6), Px(2));
            btnWord.Click += (s, e) => PickWord();
            var btnClrTask = MakeBtn("清空題目", 30, Color.White, C_Gray);
            btnClrTask.Dock = DockStyle.Fill; btnClrTask.Margin = new Padding(0, Px(2), 0, Px(2));
            btnClrTask.Click += (s, e) => { boxTask.Clear(); boxLog.Clear(); };
            grid.Controls.Add(txtWord, 1, 1);
            grid.Controls.Add(btnWord, 2, 1);
            grid.Controls.Add(btnClrTask, 3, 1);

            // 附屬資料檔
            grid.Controls.Add(new Label { Text = "附屬資料檔(選填)：", AutoSize = true, Anchor = AnchorStyles.Left, Font = fBold, Margin = new Padding(0, Px(6), Px(8), Px(6)) }, 0, 2);
            txtExtra = new TextBox { Dock = DockStyle.Fill, Anchor = AnchorStyles.Left | AnchorStyles.Right, ReadOnly = true, BackColor = Color.FromArgb(248, 250, 252), Margin = new Padding(0, Px(5), Px(8), Px(5)), BorderStyle = BorderStyle.FixedSingle };
            btnExtra = MakeBtn("掛載檔案", 30, Color.White, C_Dark);
            btnExtra.Dock = DockStyle.Fill; btnExtra.Margin = new Padding(0, Px(2), Px(6), Px(2));
            btnExtra.Click += (s, e) => PickExtraFiles();
            var btnClrExtra = MakeBtn("清空掛載", 30, Color.White, C_Gray);
            btnClrExtra.Dock = DockStyle.Fill; btnClrExtra.Margin = new Padding(0, Px(2), 0, Px(2));
            btnClrExtra.Click += (s, e) => { autoFiles.Clear(); userFiles.Clear(); RefreshExtraBox(); };
            grid.Controls.Add(txtExtra, 1, 2);
            grid.Controls.Add(btnExtra, 2, 2);
            grid.Controls.Add(btnClrExtra, 3, 2);
            RefreshExtraBox();

            // 選項列
            var opts = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, WrapContents = true, Margin = new Padding(0, Px(4), 0, 0) };
            chkOverwrite = new CheckBox { Text = "覆蓋原檔(自動備份)", AutoSize = true, Checked = false, Margin = new Padding(0, Px(2), Px(16), Px(2)) };
            chkPQ = new CheckBox { Text = "匯入文字用 PowerQuery(取消則極速)", AutoSize = true, Checked = true, Margin = new Padding(0, Px(2), Px(16), Px(2)) };
            chkFix = new CheckBox { Text = "自動糾偏列號/錯別字", AutoSize = true, Checked = true, Margin = new Padding(0, Px(2), Px(16), Px(2)) };
            chkAutoSave = new CheckBox { Text = "完成後自動彈出另存視窗", AutoSize = true, Checked = false, Margin = new Padding(0, Px(2), 0, Px(2)) };
            opts.Controls.AddRange(new Control[] { chkOverwrite, chkPQ, chkFix, chkAutoSave });
            grid.Controls.Add(opts, 0, 3);
            grid.SetColumnSpan(opts, 4);

            card.Controls.Add(grid);
            root.Controls.Add(card, 0, 0);

            // 題目框
            var grpTask = new GroupBox { Text = " 題目清單（每行 1 題，可自由編輯數值、儲存格或條件；亦可從第 2 頁範本庫雙擊插入） ", Dock = DockStyle.Fill, Padding = new Padding(Px(10), Px(6), Px(10), Px(10)), BackColor = C_Card, ForeColor = C_Dark, Margin = new Padding(0, 0, 0, Px(6)) };
            boxTask = new TextBox { Dock = DockStyle.Fill, Multiline = true, ScrollBars = ScrollBars.Vertical, Font = fNorm, BorderStyle = BorderStyle.FixedSingle, BackColor = Color.White };
            grpTask.Controls.Add(boxTask);
            root.Controls.Add(grpTask, 0, 1);

            // 按鈕列
            var bar = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, WrapContents = true, Padding = new Padding(0, Px(2), 0, Px(2)), Margin = new Padding(0, 0, 0, Px(2)) };
            btnGo = MakeBtn("▶ 一鍵極速完成", 38, C_Blue, Color.White, true);
            btnGo.Margin = new Padding(0, 0, Px(8), Px(2));
            btnGo.Click += (s, e) => StartRun();

            btnSave = MakeBtn("匯出結果 (另存新檔)", 38, C_OffBg, C_OffFg, true);
            btnSave.Margin = new Padding(0, 0, Px(8), Px(2));
            btnSave.Enabled = false;
            btnSave.Click += (s, e) => SaveAsResult();

            btnCheck = MakeBtn("預覽題幹解析", 38, Color.White, C_Dark);
            btnCheck.Margin = new Padding(0, 0, Px(8), Px(2));
            btnCheck.Click += (s, e) => PreviewTasks();

            btnOpen = MakeBtn("開啟成品 Excel", 38, Color.White, C_Dark);
            btnOpen.Margin = new Padding(0, 0, Px(8), Px(2));
            btnOpen.Enabled = false;
            btnOpen.Click += (s, e) => { if (!string.IsNullOrEmpty(lastOutFile) && File.Exists(lastOutFile)) Process.Start(new ProcessStartInfo(lastOutFile) { UseShellExecute = true }); };

            btnDir = MakeBtn("開啟所在資料夾", 38, Color.White, C_Dark);
            btnDir.Margin = new Padding(0, 0, Px(8), Px(2));
            btnDir.Enabled = false;
            btnDir.Click += (s, e) => { if (!string.IsNullOrEmpty(lastOutFile)) Process.Start("explorer.exe", "/select,\"" + lastOutFile + "\""); };

            btnStop = MakeBtn("清空 / 中止任務", 38, C_Red, Color.White, true);
            btnStop.Margin = new Padding(0, 0, 0, Px(2));
            btnStop.Click += (s, e) => ResetAll();

            bar.Controls.AddRange(new Control[] { btnGo, btnSave, btnCheck, btnOpen, btnDir, btnStop });
            root.Controls.Add(bar, 0, 2);

            lblTip = new Label
            {
                Text = "就緒 — 請選擇或拖放 .xlsx / .docx 檔案（支援繁體/簡體 Windows 與 Excel）",
                AutoSize = true,
                ForeColor = C_Gray,
                Font = fNorm,
                Margin = new Padding(Px(2), Px(2), 0, Px(6))
            };
            root.Controls.Add(lblTip, 0, 3);

            var grpLog = new GroupBox { Text = " 執行日誌、寫入公式與全表 0 錯誤校驗報告 ", Dock = DockStyle.Fill, Padding = new Padding(Px(10), Px(6), Px(10), Px(10)), BackColor = C_Card, ForeColor = C_Dark };
            boxLog = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(20, 27, 38),
                ForeColor = Color.FromArgb(226, 236, 248),
                Font = fLog,
                BorderStyle = BorderStyle.FixedSingle
            };
            grpLog.Controls.Add(boxLog);
            root.Controls.Add(grpLog, 0, 4);
        }

        private void BuildTemplatePage(TabPage page)
        {
            tplMap = ExamPresets.GetTemplates();

            var grid = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 2, BackColor = C_Bg };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, Px(245)));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            grid.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

            grid.Controls.Add(new Label
            {
                Text = "MO-200 / 高三五大分類：",
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Font = fBold,
                Margin = new Padding(0, Px(6), 0, Px(6))
            }, 0, 0);

            var sBar = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, RowCount = 1, Margin = new Padding(Px(10), 0, 0, Px(4)) };
            sBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            sBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            sBar.Controls.Add(new Label { Text = "快速搜尋：", AutoSize = true, Anchor = AnchorStyles.Left, Font = fBold, Margin = new Padding(0, Px(6), Px(6), Px(6)) }, 0, 0);
            txtFind = new TextBox { Dock = DockStyle.Fill, Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(0, Px(4), 0, Px(4)), BorderStyle = BorderStyle.FixedSingle };
            SetHint(txtFind, "輸入關鍵字篩選（如 VLOOKUP、圖片、頁尾、凍結、COUNTIF、走勢圖...）");
            txtFind.TextChanged += (s, e) => ReloadTemplates();
            sBar.Controls.Add(txtFind, 1, 0);
            grid.Controls.Add(sBar, 1, 0);

            listCat = new ListBox
            {
                Dock = DockStyle.Fill,
                Font = fNorm,
                ItemHeight = Px(30),
                DrawMode = DrawMode.OwnerDrawFixed,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = C_Card,
                IntegralHeight = false
            };
            listCat.DrawItem += (s, e) =>
            {
                if (e.Index < 0) return;
                bool sel = (e.State & DrawItemState.Selected) != 0;
                using (var br = new SolidBrush(sel ? C_Blue : C_Card))
                    e.Graphics.FillRectangle(br, e.Bounds);
                TextRenderer.DrawText(e.Graphics, listCat.Items[e.Index].ToString(), sel ? fBold : fNorm,
                    new Rectangle(e.Bounds.X + Px(8), e.Bounds.Y, e.Bounds.Width - Px(12), e.Bounds.Height),
                    sel ? Color.White : C_Dark, TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis);
            };
            listCat.Items.Add("全部 69 項技能範本");
            foreach (var k in tplMap.Keys) listCat.Items.Add(k);
            listCat.SelectedIndexChanged += (s, e) => ReloadTemplates();
            grid.Controls.Add(listCat, 0, 1);

            var right = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Margin = new Padding(Px(10), 0, 0, 0) };
            right.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            right.RowStyles.Add(new RowStyle(SizeType.Absolute, Px(64)));
            right.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            listTpl = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true,
                MultiSelect = false,
                Font = fNorm,
                BackColor = C_Card,
                BorderStyle = BorderStyle.FixedSingle
            };
            listTpl.Columns.Add("技能 / 題型名稱", Px(220));
            listTpl.Columns.Add("標準指令範本（雙擊立即插入至題目清單）", Px(440));
            listTpl.SizeChanged += (s, e) => FitTplCols();
            listTpl.SelectedIndexChanged += (s, e) =>
            {
                SetPreviewText(listTpl.SelectedItems.Count > 0 ? listTpl.SelectedItems[0].SubItems[1].Text : "");
            };

            txtPreview = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                BackColor = Color.FromArgb(248, 250, 252),
                ForeColor = C_Gray,
                Text = HintPreview,
                BorderStyle = BorderStyle.FixedSingle,
                Margin = new Padding(0, Px(6), 0, Px(6))
            };

            Action addTpl = () =>
            {
                if (listTpl.SelectedItems.Count == 0) return;
                string tpl = listTpl.SelectedItems[0].SubItems[1].Text;
                if (!string.IsNullOrWhiteSpace(boxTask.Text) && !boxTask.Text.EndsWith("\n"))
                    boxTask.AppendText(Environment.NewLine);
                boxTask.AppendText(tpl + Environment.NewLine);
                tabs.SelectedIndex = 0;
                lblTip.Text = "已插入範本至題目清單，修改工作表名或儲存格後即可執行";
            };
            listTpl.DoubleClick += (s, e) => addTpl();

            var btnAdd = MakeBtn("+ 插入選中範本到題目清單（亦可直接雙擊列表項目）", 38, C_Blue, Color.White, true);
            btnAdd.Dock = DockStyle.Fill;
            btnAdd.Click += (s, e) => addTpl();

            right.Controls.Add(listTpl, 0, 0);
            right.Controls.Add(txtPreview, 0, 1);
            right.Controls.Add(btnAdd, 0, 2);

            grid.Controls.Add(right, 1, 1);
            page.Controls.Add(grid);

            listCat.SelectedIndex = 1;
        }

        private void SetPreviewText(string txt)
        {
            if (string.IsNullOrEmpty(txt))
            {
                txtPreview.ForeColor = C_Gray;
                txtPreview.Text = HintPreview;
            }
            else
            {
                txtPreview.ForeColor = C_Dark;
                txtPreview.Text = txt;
            }
        }

        private void FitTplCols()
        {
            if (listTpl == null || listTpl.Columns.Count < 2) return;
            int w = listTpl.ClientSize.Width - listTpl.Columns[0].Width - 4;
            if (w > Px(180)) listTpl.Columns[1].Width = w;
        }

        private void ReloadTemplates()
        {
            if (listTpl == null || tplMap == null) return;
            listTpl.BeginUpdate();
            listTpl.Items.Clear();
            string kw = StrUtil.ToTrad((txtFind?.Text ?? "").Trim());
            IEnumerable<TplItem> src;
            if (!string.IsNullOrEmpty(kw) || listCat.SelectedIndex <= 0)
                src = tplMap.Values.SelectMany(arr => arr);
            else
                src = tplMap[listCat.SelectedItem.ToString()];

            foreach (var it in src)
            {
                if (!string.IsNullOrEmpty(kw))
                {
                    string all = StrUtil.ToTrad(it.Name + " " + it.Text);
                    if (all.IndexOf(kw, StringComparison.OrdinalIgnoreCase) < 0) continue;
                }
                listTpl.Items.Add(new ListViewItem(new[] { it.Name, it.Text }));
            }
            if (listTpl.Items.Count > 0)
            {
                listTpl.Items[0].Selected = true;
                SetPreviewText(listTpl.Items[0].SubItems[1].Text);
            }
            else
            {
                SetPreviewText("");
            }
            FitTplCols();
            listTpl.EndUpdate();
        }

        public void SaveScreenshots(string outDir)
        {
            Directory.CreateDirectory(outDir);
            Show();
            Application.DoEvents();
            tabs.SelectedIndex = 0;
            Application.DoEvents();
            using (var bmp = new Bitmap(Width, Height))
            {
                DrawToBitmap(bmp, new Rectangle(0, 0, Width, Height));
                bmp.Save(Path.Combine(outDir, "ui_tab1.png"), ImageFormat.Png);
            }
            tabs.SelectedIndex = 1;
            Application.DoEvents();
            ReloadTemplates();
            Application.DoEvents();
            using (var bmp = new Bitmap(Width, Height))
            {
                DrawToBitmap(bmp, new Rectangle(0, 0, Width, Height));
                bmp.Save(Path.Combine(outDir, "ui_tab2.png"), ImageFormat.Png);
            }
            Close();
        }

        private List<string> AllExtraFiles()
        {
            var res = new List<string>();
            foreach (var f in userFiles.Concat(autoFiles))
            {
                if (File.Exists(f) && !res.Any(x => string.Equals(x, f, StringComparison.OrdinalIgnoreCase)))
                    res.Add(f);
            }
            return res;
        }

        private void RefreshExtraBox()
        {
            var all = AllExtraFiles();
            if (all.Count == 0)
            {
                txtExtra.ForeColor = C_Gray;
                txtExtra.Text = HintExtra;
            }
            else if (all.Count == 1)
            {
                txtExtra.ForeColor = C_Dark;
                txtExtra.Text = all[0];
            }
            else
            {
                txtExtra.ForeColor = C_Dark;
                txtExtra.Text = $"已掛載 {all.Count} 個檔案：" + string.Join("；", all.Select(Path.GetFileName));
            }
        }

        private void AddUserFiles(IEnumerable<string> paths)
        {
            foreach (var p in paths)
            {
                if (!File.Exists(p)) continue;
                if (!userFiles.Any(x => string.Equals(x, p, StringComparison.OrdinalIgnoreCase)))
                    userFiles.Add(p);
            }
            RefreshExtraBox();
        }

        private static bool IsExtraFile(string path)
        {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            return ext == ".txt" || ext == ".csv" || ext == ".png" || ext == ".jpg" || ext == ".jpeg" || ext == ".bmp";
        }

        private void OnDragIn(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop)) e.Effect = DragDropEffects.Copy;
        }

        private void OnDrop(object sender, DragEventArgs e)
        {
            var paths = (string[])e.Data.GetData(DataFormats.FileDrop);
            if (paths == null || paths.Length == 0) return;

            string dropExcel = null;
            string dropWord = null;
            var dropExtras = new List<string>();

            foreach (var p in paths)
            {
                if (Directory.Exists(p))
                {
                    var x = Directory.GetFiles(p, "*.xlsx").FirstOrDefault(f => !Path.GetFileName(f).StartsWith("~$") && !f.Contains("_已完成"));
                    var d = Directory.GetFiles(p, "*.*").FirstOrDefault(f =>
                        !Path.GetFileName(f).StartsWith("~$") &&
                        (f.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) || f.EndsWith(".doc", StringComparison.OrdinalIgnoreCase)));
                    var ex = Directory.GetFiles(p, "*.*").Where(f => !Path.GetFileName(f).StartsWith("~$") && IsExtraFile(f)).ToList();
                    if (x != null) dropExcel = x;
                    if (d != null) dropWord = d;
                    dropExtras.AddRange(ex);
                }
                else if (p.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)) dropExcel = p;
                else if (p.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) || p.EndsWith(".doc", StringComparison.OrdinalIgnoreCase)) dropWord = p;
                else if (IsExtraFile(p)) dropExtras.Add(p);
            }

            // 先載入 Excel，再載入 Word，最後加附屬檔，這樣順序亂拖也不會把附屬檔洗掉
            if (dropExcel != null) LoadExcel(dropExcel, dropWord == null);
            if (dropWord != null) LoadWord(dropWord);
            if (dropExtras.Count > 0)
            {
                AddUserFiles(dropExtras);
                lblTip.Text = $"已掛載 {AllExtraFiles().Count} 個附屬資料檔";
            }
        }

        private void PickExcel()
        {
            using (var dlg = new OpenFileDialog { Filter = "Excel 活頁簿 (*.xlsx)|*.xlsx" })
                if (dlg.ShowDialog() == DialogResult.OK) LoadExcel(dlg.FileName, true);
        }

        private void PickWord()
        {
            using (var dlg = new OpenFileDialog { Filter = "Word / 文字題目檔 (*.docx;*.doc;*.txt)|*.docx;*.doc;*.txt|所有檔案 (*.*)|*.*" })
                if (dlg.ShowDialog() == DialogResult.OK) LoadWord(dlg.FileName);
        }

        private void PickExtraFiles()
        {
            using (var dlg = new OpenFileDialog
            {
                Title = "掛載附屬資料檔（可多選 .txt / .csv / 圖片）",
                Filter = "附屬資料檔 (*.txt;*.csv;*.png;*.jpg;*.jpeg;*.bmp)|*.txt;*.csv;*.png;*.jpg;*.jpeg;*.bmp|所有檔案 (*.*)|*.*",
                Multiselect = true
            })
            {
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    AddUserFiles(dlg.FileNames);
                    lblTip.Text = $"已掛載 {AllExtraFiles().Count} 個附屬檔案";
                }
            }
        }

        private void LoadExcel(string path, bool autoLoadWord)
        {
            txtExcel.Text = path;
            string dir = Path.GetDirectoryName(path);

            // 只更新同目錄自動掛載檔，不動使用者手動掛載進來的檔案
            autoFiles.Clear();
            if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir))
            {
                var found = Directory.GetFiles(dir, "*.*")
                    .Where(f => !Path.GetFileName(f).StartsWith("~$") && IsExtraFile(f))
                    .ToList();
                autoFiles.AddRange(found);
            }
            RefreshExtraBox();

            if (autoLoadWord && !string.IsNullOrEmpty(dir) && Directory.Exists(dir))
            {
                var doc = Directory.GetFiles(dir, "*.*").FirstOrDefault(f =>
                    !Path.GetFileName(f).StartsWith("~$") &&
                    (f.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) || f.EndsWith(".doc", StringComparison.OrdinalIgnoreCase)));
                if (doc != null) LoadWord(doc);
                else LoadPresetFromExcel();
            }
        }

        private void LoadWord(string path)
        {
            txtWord.Text = path;
            try
            {
                boxTask.Text = DocReader.ReadTasks(path);
                lblTip.Text = "已讀取題目文件：" + Path.GetFileName(path);
            }
            catch (Exception ex) { AddLog("讀取題目檔失敗：" + ex.Message); }
        }

        private void LoadPresetFromExcel()
        {
            if (string.IsNullOrWhiteSpace(txtExcel.Text) || !File.Exists(txtExcel.Text))
            {
                MessageBox.Show("請先選擇 Excel (.xlsx) 檔案。", "提示");
                return;
            }
            string packName;
            string tasks = ExamPresets.MatchBuiltIn(txtExcel.Text, out packName);
            if (tasks != null)
            {
                boxTask.Text = tasks;
                lblTip.Text = "自動識別題庫：" + packName;
                AddLog($"[識別] 已自動匹配內建題庫：{packName}");
            }
            else
            {
                lblTip.Text = "未匹配內建預設，請載入 Word 文件、貼上題目或使用第 2 頁「範本庫」";
            }
        }

        private void PreviewTasks()
        {
            boxLog.Clear();
            var book = File.Exists(txtExcel.Text.Trim()) ? BookInfo.Read(txtExcel.Text.Trim()) : null;
            var list = TaskParser.ParseAll(boxTask.Text, book);
            AddLog($"=== 共解析出 {list.Count} 條題目{(book != null ? $"（已讀取 {book.Sheets.Count} 張工作表結構輔助識別）" : "")} ===");
            foreach (var it in list)
            {
                string tag = it.Kind == "UNKNOWN" ? "將跳過" : it.Kind;
                AddLog($"  {it.No}. [{tag}] {it.Desc}");
            }
        }

        private void AddLog(string msg)
        {
            SafeUi(() => boxLog.AppendText(msg + Environment.NewLine));
        }

        private void StopWorkerNow(bool asyncKill)
        {
            bool wasBusy = busy;
            Interlocked.Increment(ref runSeq);

            var oldCts = cts;
            cts = null;
            if (oldCts != null)
            {
                try { oldCts.Cancel(); } catch { }
                try { oldCts.Dispose(); } catch { }
            }

            int pid = excelPid;
            excelPid = 0;
            if (wasBusy && pid > 0)
            {
                Action killFn = () =>
                {
                    try
                    {
                        if (asyncKill) Thread.Sleep(250);
                        using (var p = Process.GetProcessById(pid))
                        {
                            if (!p.HasExited && string.Equals(p.ProcessName, "EXCEL", StringComparison.OrdinalIgnoreCase))
                                p.Kill();
                        }
                    }
                    catch { }
                };
                if (asyncKill) ThreadPool.QueueUserWorkItem(_ => killFn());
                else killFn();
            }
            busy = false;
        }

        private void ResetAll()
        {
            bool wasBusy = busy;
            StopWorkerNow(true);

            txtExcel.Clear();
            txtWord.Clear();
            autoFiles.Clear();
            userFiles.Clear();
            RefreshExtraBox();
            boxTask.Clear();
            boxLog.Clear();
            lastOutFile = null;
            lastSrcFile = null;
            btnGo.Enabled = true;
            ToggleExportBtns(false);
            lblTip.Text = wasBusy
                ? "已強制中止進行中任務並清空所有欄位，可載入下一份練習"
                : "已清空全部任務與欄位，可載入下一份練習檔案";
        }

        private void SaveAsResult()
        {
            if (string.IsNullOrEmpty(lastOutFile) || !File.Exists(lastOutFile))
            {
                MessageBox.Show("目前還沒有可匯出的成品檔案，請先點擊「一鍵極速完成」。", "提示");
                return;
            }
            string defName = !string.IsNullOrEmpty(lastSrcFile) ? Path.GetFileName(lastSrcFile) : Path.GetFileName(lastOutFile);
            using (var dlg = new SaveFileDialog
            {
                Title = "匯出完成後的 Excel 作業",
                Filter = "Excel 活頁簿 (*.xlsx)|*.xlsx",
                FileName = defName,
                InitialDirectory = Path.GetDirectoryName(lastOutFile)
            })
            {
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    try
                    {
                        if (!string.Equals(Path.GetFullPath(lastOutFile), Path.GetFullPath(dlg.FileName), StringComparison.OrdinalIgnoreCase))
                            File.Copy(lastOutFile, dlg.FileName, true);
                        lastOutFile = dlg.FileName;
                        AddLog($"[匯出成功] 已儲存至：{dlg.FileName}");
                        lblTip.Text = "已匯出成品：" + Path.GetFileName(dlg.FileName);
                        MessageBox.Show("匯出成功！\n儲存位置：" + dlg.FileName, "匯出完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (Exception ex) { MessageBox.Show("匯出失敗：" + ex.Message, "錯誤", MessageBoxButtons.OK, MessageBoxIcon.Error); }
                }
            }
        }

        private void StartRun()
        {
            string xlsx = txtExcel.Text.Trim();
            if (string.IsNullOrEmpty(xlsx) || !File.Exists(xlsx))
            {
                MessageBox.Show("請先選擇有效的 Excel (.xlsx) 檔案！", "提示");
                return;
            }
            var book = BookInfo.Read(xlsx);
            var tasks = TaskParser.ParseAll(boxTask.Text, book);
            if (tasks.Count == 0)
            {
                MessageBox.Show("題目清單為空，請上傳 Word 檔案、貼上題目、點「自動識別題庫」或從範本庫插入！", "提示");
                return;
            }

            boxLog.Clear();
            btnGo.Enabled = false;
            ToggleExportBtns(false);
            lastSrcFile = xlsx;
            busy = true;
            int mySeq = Interlocked.Increment(ref runSeq);
            if (cts != null) { try { cts.Dispose(); } catch { } }
            cts = new CancellationTokenSource();
            var tok = cts.Token;
            lblTip.Text = "正在呼叫本機 Excel 離線作答中（可隨時點紅色按鈕中止清空）...";

            var cfg = new RunConfig
            {
                Overwrite = chkOverwrite.Checked,
                MakeBackup = true,
                UsePQ = chkPQ.Checked,
                FixTypos = chkFix.Checked,
                ExtraFiles = AllExtraFiles()
            };

            Action<string> safeLog = msg =>
            {
                if (mySeq != runSeq || tok.IsCancellationRequested) return;
                AddLog(msg);
            };

            var th = new Thread(() =>
            {
                try
                {
                    var res = ExcelWorker.Run(xlsx, tasks, cfg, safeLog, tok, pid =>
                    {
                        if (mySeq == runSeq) excelPid = pid;
                    });
                    if (mySeq != runSeq || tok.IsCancellationRequested) return;
                    SafeUi(() =>
                    {
                        if (mySeq != runSeq) return;
                        busy = false;
                        excelPid = 0;
                        lastOutFile = res.OutFile;
                        btnGo.Enabled = true;
                        bool exists = File.Exists(lastOutFile);
                        ToggleExportBtns(exists);
                        int skipped = res.Total - res.Done;
                        lblTip.Text = skipped == 0 && res.ErrCells.Count == 0
                            ? $"全部完成 ({res.Done}/{res.Total})，耗時 {res.CostMs} ms，0 錯誤！請點綠色「匯出結果」"
                            : $"已完成 {res.Done}/{res.Total}（跳過 {skipped} 題，耗時 {res.CostMs} ms）— 可直接匯出答案 .xlsx";
                        if (exists && chkAutoSave.Checked) SaveAsResult();
                    });
                }
                catch (OperationCanceledException) { }
                catch (Exception ex)
                {
                    if (mySeq != runSeq || tok.IsCancellationRequested) return;
                    SafeUi(() =>
                    {
                        if (mySeq != runSeq) return;
                        busy = false;
                        excelPid = 0;
                        btnGo.Enabled = true;
                        AddLog("[嚴重錯誤] " + ex.Message);
                        lblTip.Text = "執行出錯，請檢查日誌";
                    });
                }
            });
            th.SetApartmentState(ApartmentState.STA);
            th.IsBackground = true;
            th.Start();
        }
    }

    static class Program
    {
        [DllImport("user32.dll")]
        private static extern bool SetProcessDPIAware();

        [STAThread]
        static int Main(string[] args)
        {
            try { SetProcessDPIAware(); } catch { }

            if (args.Length >= 2 && args[0] == "--screenshot")
            {
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                using (var f = new Form1())
                    f.SaveScreenshots(args[1]);
                return 0;
            }

            if (args.Length >= 4 && args[0] == "--auto")
            {
                string xlsx = args[1];
                string srcTasks = args[2];
                string outXlsx = args[3];
                string logFile = args.Length >= 5 && !args[4].StartsWith("--") ? args[4] : null;
                bool fast = args.Contains("--fast");

                string text;
                if (srcTasks != "PRESET" && File.Exists(srcTasks))
                    text = DocReader.ReadTasks(srcTasks);
                else
                {
                    string tmpName;
                    text = ExamPresets.MatchBuiltIn(xlsx, out tmpName);
                }

                var book = BookInfo.Read(xlsx);
                var tasks = TaskParser.ParseAll(text, book);
                if (tasks.Count == 0)
                {
                    if (!string.IsNullOrEmpty(logFile))
                        File.WriteAllText(logFile, "ERROR: 無法讀取題目或題目數量為 0", Encoding.UTF8);
                    return 2;
                }

                var cfg = new RunConfig
                {
                    OutPath = outXlsx,
                    UsePQ = !fast,
                    FixTypos = true
                };
                for (int i = 0; i < args.Length - 1; i++)
                    if (args[i] == "--attach" && File.Exists(args[i + 1]))
                        cfg.ExtraFiles.Add(args[i + 1]);

                var res = ExcelWorker.Run(xlsx, tasks, cfg);
                string report = $"RESULT ok={res.Ok} done={res.Done}/{res.Total} ms={res.CostMs} errs={res.ErrCells.Count}\r\n"
                    + string.Join("\r\n", res.Logs);
                if (!string.IsNullOrEmpty(logFile))
                    File.WriteAllText(logFile, report, Encoding.UTF8);
                return res.Ok ? 0 : 1;
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new Form1());
            return 0;
        }
    }
}
