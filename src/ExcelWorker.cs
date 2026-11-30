using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml.Linq;

namespace MosExcelTools
{
    public static class ExcelWorker
    {
        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);

        // 同時支援 Excel 表格(ListObject) 跟一般儲存格範圍
        private class ColRef
        {
            public bool IsTable;
            public dynamic Table;
            public dynamic ListCol;
            public string Name;
            public int ColIdx;
            public int HdrRow;
            public int Row1;
            public int Row2;
            public int StartCol;
            public dynamic DataRange;
            public dynamic FullRange;

            public string RowRef
            {
                get { return IsTable ? $"[@[{Name}]]" : $"{StrUtil.ColToLetter(ColIdx)}{Row1}"; }
            }

            public string WholeRef
            {
                get { return IsTable ? $"{Table.Name}[{Name}]" : $"${StrUtil.ColToLetter(ColIdx)}${Row1}:${StrUtil.ColToLetter(ColIdx)}${Row2}"; }
            }
        }

        private static string Need(Dictionary<string, string> d, string key, string label)
        {
            string v = StrUtil.GetVal(d, key);
            if (string.IsNullOrWhiteSpace(v))
                throw new Exception($"題目缺少必要資訊（{label}）");
            return v;
        }

        private static dynamic GetSheet(dynamic wb, string hint, List<string> logs)
        {
            var names = new List<string>();
            int n = wb.Sheets.Count;
            for (int i = 1; i <= n; i++)
                names.Add((string)wb.Sheets.Item(i).Name);

            if (string.IsNullOrWhiteSpace(hint)) return wb.Sheets.Item(1);
            string hit = StrUtil.BestMatch(hint, names, 350);
            if (hit == null)
                throw new Exception($"找不到與 [{hint}] 相符的工作表（現有：{string.Join("、", names)}）");
            if (hit != hint)
                logs.Add($"  ↳ 工作表名稱自動修正：[{hint}] → [{hit}]");
            return wb.Sheets.Item(hit);
        }

        private static dynamic GetTable(dynamic ws, string tableName = null)
        {
            int cnt = ws.ListObjects.Count;
            if (cnt == 0)
                throw new Exception($"工作表 [{ws.Name}] 內沒有 Excel 表格");
            if (!string.IsNullOrEmpty(tableName))
            {
                for (int i = 1; i <= cnt; i++)
                    if ((string)ws.ListObjects.Item(i).Name == tableName)
                        return ws.ListObjects.Item(i);
            }
            return ws.ListObjects.Item(1);
        }

        private static ColRef FindCol(dynamic ws, string hint, List<string> logs)
        {
            if (string.IsNullOrWhiteSpace(hint))
                throw new Exception("題目未指明欄位名稱");

            // 優先用工作表裡的 Excel 表格
            if ((int)ws.ListObjects.Count > 0)
            {
                dynamic tbl = ws.ListObjects.Item(1);
                var cols = new List<string>();
                int cnt = tbl.ListColumns.Count;
                for (int i = 1; i <= cnt; i++)
                    cols.Add((string)tbl.ListColumns.Item(i).Name);

                string hit = StrUtil.BestMatch(hint, cols, 300);
                if (hit == null && (hint.Contains("無單") || hint.Contains("無交易") || hint.Contains("无单")))
                    hit = cols.FirstOrDefault(x => x.Contains("無") || x.Contains("无"));
                if (hit == null)
                    throw new Exception($"找不到與 [{hint}] 相符的表格欄位（現有：{string.Join("、", cols)}）");
                if (hit != hint)
                    logs.Add($"  ↳ 欄位名稱自動修正：[{hint}] → [{hit}]");

                dynamic lc = tbl.ListColumns.Item(hit);
                return new ColRef
                {
                    IsTable = true,
                    Table = tbl,
                    ListCol = lc,
                    Name = hit,
                    ColIdx = (int)lc.Range.Column,
                    HdrRow = (int)tbl.HeaderRowRange.Row,
                    Row1 = (int)tbl.DataBodyRange.Row,
                    Row2 = (int)tbl.DataBodyRange.Row + (int)tbl.DataBodyRange.Rows.Count - 1,
                    StartCol = (int)tbl.Range.Column,
                    DataRange = lc.DataBodyRange,
                    FullRange = lc.Range
                };
            }

            // 沒有 Excel 表格時，往一般範圍前 10 列掃描表頭
            dynamic used = ws.UsedRange;
            int uR1 = (int)used.Row;
            int uR2 = uR1 + (int)used.Rows.Count - 1;
            int uC1 = (int)used.Column;
            int uC2 = uC1 + (int)used.Columns.Count - 1;
            int maxScanR = Math.Min(uR2, uR1 + 9);

            int bestSc = -1;
            int bestR = -1;
            int bestC = -1;
            string bestTxt = null;
            var allHdrs = new List<string>();

            for (int r = uR1; r <= maxScanR; r++)
            {
                for (int c = uC1; c <= uC2; c++)
                {
                    string txt = Convert.ToString(ws.Cells[r, c].Text ?? "").Trim();
                    if (string.IsNullOrEmpty(txt)) continue;
                    allHdrs.Add(txt);
                    int sc = StrUtil.CalcScore(hint, txt);
                    if (sc > bestSc)
                    {
                        bestSc = sc;
                        bestR = r;
                        bestC = c;
                        bestTxt = txt;
                    }
                }
            }

            if (bestSc < 350 || bestR < 0)
                throw new Exception($"一般範圍中找不到與 [{hint}] 相符的標題欄");

            if (bestTxt != hint)
                logs.Add($"  ↳ 欄位名稱自動修正（一般範圍）：[{hint}] → [{bestTxt}]");

            // 只看表頭連續欄位範圍，避免旁邊隔著空白欄的備註格影響範圍判斷
            int blkC1 = bestC, blkC2 = bestC;
            while (blkC1 > uC1 && !string.IsNullOrEmpty(Convert.ToString(ws.Cells[bestR, blkC1 - 1].Text ?? "").Trim())) blkC1--;
            while (blkC2 < uC2 && !string.IsNullOrEmpty(Convert.ToString(ws.Cells[bestR, blkC2 + 1].Text ?? "").Trim())) blkC2++;

            // 找出資料結束列（扣掉最底下的空白列跟合計/總計列）
            int endR = uR2;
            while (endR > bestR)
            {
                bool hasAny = false;
                string firstTxt = Convert.ToString(ws.Cells[endR, blkC1].Text ?? "").Trim();
                if (firstTxt == "總計" || firstTxt == "合計" || firstTxt == "總計：" || firstTxt == "合計：")
                {
                    endR--;
                    continue;
                }
                for (int c = blkC1; c <= blkC2; c++)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(ws.Cells[endR, c].Text ?? "").Trim()))
                    {
                        hasAny = true;
                        break;
                    }
                }
                if (hasAny) break;
                endR--;
            }
            if (endR <= bestR) endR = bestR + 1;

            string let = StrUtil.ColToLetter(bestC);
            return new ColRef
            {
                IsTable = false,
                Name = bestTxt,
                ColIdx = bestC,
                HdrRow = bestR,
                Row1 = bestR + 1,
                Row2 = endR,
                StartCol = blkC1,
                DataRange = ws.Range[$"{let}{bestR + 1}:{let}{endR}"],
                FullRange = ws.Range[$"{let}{bestR}:{let}{endR}"]
            };
        }

        private static dynamic GetHeaderRange(dynamic ws)
        {
            if ((int)ws.ListObjects.Count > 0)
                return ws.ListObjects.Item(1).HeaderRowRange;
            dynamic used = ws.UsedRange;
            int r1 = (int)used.Row;
            int r2 = Math.Min(r1 + (int)used.Rows.Count - 1, r1 + 5);
            int c1 = (int)used.Column;
            int c2 = c1 + (int)used.Columns.Count - 1;
            int hdrRow = r1, bestCnt = 0;
            for (int r = r1; r <= r2; r++)
            {
                int cnt = 0;
                for (int c = c1; c <= c2; c++)
                    if (!string.IsNullOrEmpty(Convert.ToString(ws.Cells[r, c].Text ?? "").Trim())) cnt++;
                if (cnt >= 2 && cnt > bestCnt) { bestCnt = cnt; hdrRow = r; }
            }
            return ws.Range[$"{StrUtil.ColToLetter(c1)}{hdrRow}:{StrUtil.ColToLetter(c2)}{hdrRow}"];
        }

        private static string GetDefinedName(dynamic wb, string hint, List<string> logs)
        {
            var list = new List<string>();
            int n = wb.Names.Count;
            for (int i = 1; i <= n; i++)
                list.Add((string)wb.Names.Item(i).Name);

            string hit = StrUtil.BestMatch(hint, list, 450);
            if (hit == null)
                throw new Exception($"找不到與 [{hint}] 相符的定義名稱（現有：{string.Join("、", list)}）");
            if (hit != hint)
                logs.Add($"  ↳ 定義名稱自動修正：[{hint}] → [{hit}]");
            return hit;
        }

        private static string FormatVal(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return "\"\"";
            double d;
            if (double.TryParse(raw.TrimEnd('%'), NumberStyles.Any, CultureInfo.InvariantCulture, out d))
                return raw;
            return "\"" + raw.Replace("\"", "\"\"") + "\"";
        }

        private static string FindStyleName(dynamic wb, string hint)
        {
            string norm = StrUtil.ToTrad(hint).Trim();
            var list = new List<string>();
            int cnt = wb.Styles.Count;
            for (int i = 1; i <= cnt; i++)
                list.Add((string)wb.Styles.Item(i).Name);

            if (list.Contains(hint)) return hint;

            // 不同語言版 Excel 的內建樣式名不一樣（像簡體叫「标题」、繁體叫「標題」、英文叫 Title）
            var map = new Dictionary<string, string[]> {
                { "標題", new[] { "標題", "标题", "Title" } },
                { "標題 1", new[] { "標題 1", "标题 1", "Heading 1" } },
                { "標題 2", new[] { "標題 2", "标题 2", "Heading 2" } },
                { "標題 3", new[] { "標題 3", "标题 3", "Heading 3" } },
                { "標題 4", new[] { "標題 4", "标题 4", "Heading 4" } },
                { "好", new[] { "好", "Good" } },
                { "差", new[] { "差", "Bad" } },
                { "適中", new[] { "適中", "适中", "Neutral" } },
                { "總計", new[] { "總計", "汇总", "Total" } },
                { "計算", new[] { "計算", "计算", "Calculation" } },
                { "輸入", new[] { "輸入", "输入", "Input" } },
                { "輸出", new[] { "輸出", "输出", "Output" } },
                { "備註", new[] { "備註", "注释", "Note" } },
                { "警告文字", new[] { "警告文字", "警告文本", "Warning Text" } },
                { "說明文字", new[] { "說明文字", "解释性文本", "Explanatory Text" } },
                { "檢查儲存格", new[] { "檢查儲存格", "检查单元格", "Check Cell" } },
                { "連結儲存格", new[] { "連結儲存格", "链接单元格", "Linked Cell" } },
                { "一般", new[] { "一般", "Normal", "常规" } },
                { "百分比", new[] { "百分比", "Percent" } },
                { "貨幣", new[] { "貨幣", "Currency" } },
                { "千分位", new[] { "千分位", "Comma" } }
            };
            for (int i = 1; i <= 6; i++)
            {
                string[] acc = new[] { $"強調文字{i}", $"強調文字 {i}", $"着色 {i}", $"Accent{i}" };
                map[$"強調文字{i}"] = acc;
                map[$"強調文字 {i}"] = acc;
                foreach (var pct in new[] { "20%", "40%", "60%" })
                {
                    string[] pAcc = new[] { $"{pct} - 強調文字{i}", $"{pct} - 強調文字 {i}", $"{pct} - 着色 {i}", $"{pct} - Accent{i}" };
                    map[$"{pct} - 強調文字{i}"] = pAcc;
                    map[$"{pct} - 強調文字 {i}"] = pAcc;
                }
            }

            string[] alts;
            if (map.TryGetValue(norm, out alts))
                foreach (var a in alts)
                    if (list.Contains(a)) return a;

            string fuzzy = StrUtil.BestMatch(hint, list, 400);
            return fuzzy ?? hint;
        }

        private static string HfCode(string text)
        {
            string s = StrUtil.ToTrad(text);
            if (s == "頁碼" || s == "目前頁碼") return "&P";
            if (s == "總頁數" || s == "頁數") return "&N";
            if (s == "工作表名稱" || s == "工作表") return "&A";
            if (s == "檔案名稱" || s == "檔名") return "&F";
            if (s == "日期" || s == "目前日期") return "&D";
            if (s == "時間" || s == "目前時間") return "&T";
            if (s == "檔案路徑") return "&Z&F";
            return text;
        }

        // 橫條圖樣式 4 在 Excel 其實是 ChartStyle 219，不是 4 也不是 204
        private static int GetChartStyleId(int chartType, int num)
        {
            if (chartType == 57 || chartType == 58 || chartType == 59) return num == 1 ? 201 : 215 + num;
            if (chartType == 5 || chartType == 68 || chartType == 69 || chartType == -4102) return 250 + num;
            if (chartType == 4 || chartType == 65 || chartType == 66) return 226 + num;
            return 200 + num;
        }

        private static bool IsMostlyNumeric(dynamic rng)
        {
            int rows = Math.Min((int)rng.Rows.Count, 12);
            int numCnt = 0, txtCnt = 0;
            for (int r = 1; r <= rows; r++)
            {
                object v = rng.Cells[r, 1].Value2;
                if (v == null) continue;
                if (v is double || v is int || v is decimal || v is float) numCnt++;
                else if (!string.IsNullOrWhiteSpace(Convert.ToString(v))) txtCnt++;
            }
            return numCnt > 0 && numCnt >= txtCnt;
        }

        private static string PickExtraFile(string hint, string origXlsx, RunConfig cfg, string[] exts)
        {
            Func<string, bool> matchExt = f =>
                exts.Any(e => f.EndsWith(e, StringComparison.OrdinalIgnoreCase));

            if (cfg.ExtraFiles != null && cfg.ExtraFiles.Count > 0)
            {
                var mounted = cfg.ExtraFiles.Where(f => File.Exists(f) && matchExt(f)).ToList();
                if (!string.IsNullOrEmpty(hint) && mounted.Count > 0)
                {
                    string stemHint = Path.GetFileNameWithoutExtension(hint);
                    string best = StrUtil.BestMatch(stemHint, mounted.Select(Path.GetFileNameWithoutExtension), 200);
                    string hit = mounted.FirstOrDefault(f => Path.GetFileNameWithoutExtension(f) == best);
                    if (!string.IsNullOrEmpty(hit)) return hit;
                }
                if (mounted.Count == 1) return mounted[0];
            }

            string dir = Path.GetDirectoryName(Path.GetFullPath(origXlsx));
            if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir))
            {
                var locals = Directory.GetFiles(dir, "*.*").Where(matchExt).ToList();
                if (!string.IsNullOrEmpty(hint) && locals.Count > 0)
                {
                    string stemHint = Path.GetFileNameWithoutExtension(hint);
                    string best = StrUtil.BestMatch(stemHint, locals.Select(Path.GetFileNameWithoutExtension), 200);
                    string hit = locals.FirstOrDefault(f => Path.GetFileNameWithoutExtension(f) == best);
                    if (!string.IsNullOrEmpty(hit)) return hit;
                }
                if (locals.Count == 1) return locals[0];
            }
            return null;
        }

        public static RunResult Run(
            string xlsxPath,
            List<TaskItem> tasks,
            RunConfig cfg,
            Action<string> onLog = null,
            CancellationToken ct = default(CancellationToken),
            Action<int> onPid = null)
        {
            var res = new RunResult { Total = tasks.Count };
            var sw = Stopwatch.StartNew();

            Action<string> log = msg =>
            {
                if (ct.IsCancellationRequested) return;
                res.Logs.Add(msg);
                if (onLog != null) onLog(msg);
            };

            string srcFull = Path.GetFullPath(xlsxPath);
            string outFile = srcFull;
            try
            {
                if (!string.IsNullOrEmpty(cfg.OutPath))
                {
                    outFile = Path.GetFullPath(cfg.OutPath);
                    string outDir = Path.GetDirectoryName(outFile);
                    if (!string.IsNullOrEmpty(outDir)) Directory.CreateDirectory(outDir);
                    File.Copy(srcFull, outFile, true);
                }
                else if (!cfg.Overwrite)
                {
                    string dir = Path.GetDirectoryName(srcFull);
                    string stem = Path.GetFileNameWithoutExtension(srcFull);
                    string ext = Path.GetExtension(srcFull);
                    outFile = Path.Combine(dir, stem + "_已完成" + ext);
                    File.Copy(srcFull, outFile, true);
                }
                else if (cfg.MakeBackup)
                {
                    string dir = Path.GetDirectoryName(srcFull);
                    string bakDir = Path.Combine(dir, "_backup");
                    Directory.CreateDirectory(bakDir);
                    string bakFile = Path.Combine(bakDir, Path.GetFileNameWithoutExtension(srcFull) + "_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + Path.GetExtension(srcFull));
                    File.Copy(srcFull, bakFile, true);
                    log($"[備份] 原檔已備份至：{bakFile}");
                }
            }
            catch (IOException)
            {
                throw new Exception($"無法寫入目標檔案「{Path.GetFileName(outFile)}」，請先關閉正在開啟該檔案的 Excel 視窗後再重試！");
            }

            res.OutFile = outFile;
            dynamic xl = null;
            dynamic wb = null;
            bool removeInfo = false;

            try
            {
                ct.ThrowIfCancellationRequested();
                Type xlType = Type.GetTypeFromProgID("Excel.Application");
                if (xlType == null) throw new Exception("找不到本機 Microsoft Excel，請確認已安裝 Office Excel。");

                xl = Activator.CreateInstance(xlType);
                try
                {
                    uint pid;
                    GetWindowThreadProcessId(new IntPtr((int)xl.Hwnd), out pid);
                    if (pid > 0 && onPid != null) onPid((int)pid);
                }
                catch { }

                xl.Visible = false;
                xl.DisplayAlerts = false;
                xl.ScreenUpdating = false;

                ct.ThrowIfCancellationRequested();
                wb = xl.Workbooks.Open(outFile);
                if ((bool)wb.ReadOnly)
                    throw new Exception("活頁簿處於唯讀狀態，請先關閉正在開啟此檔案的 Excel 視窗！");

                var skipList = new List<string>();
                foreach (var item in tasks)
                {
                    if (ct.IsCancellationRequested) throw new OperationCanceledException(ct);
                    string shortTxt = item.Raw.Length > 48 ? item.Raw.Substring(0, 48) + "..." : item.Raw;
                    var oneSw = Stopwatch.StartNew();

                    try
                    {
                        if (item.Kind == "REMOVE_DOC_INFO")
                        {
                            removeInfo = true;
                            res.Done++;
                            log($"{item.No}. {shortTxt}（已完成）");
                            log("   ↳ 將於存檔前清除文件屬性與個人資訊");
                            continue;
                        }
                        if (item.Kind == "UNKNOWN")
                        {
                            skipList.Add($"第 {item.No} 題：{shortTxt}");
                            log($"{item.No}. {shortTxt}（已跳過：暫無法自動識別，請手動補做或使用範本庫）");
                            continue;
                        }

                        DoOneTask(xl, wb, item, srcFull, outFile, cfg, log);
                        if (ct.IsCancellationRequested) throw new OperationCanceledException(ct);
                        res.Done++;
                        log($"{item.No}. {shortTxt}（已完成，{oneSw.ElapsedMilliseconds} ms）");
                    }
                    catch (OperationCanceledException) { throw; }
                    catch (Exception ex)
                    {
                        if (ct.IsCancellationRequested) throw new OperationCanceledException(ct);
                        try { xl.CutCopyMode = false; } catch { }
                        skipList.Add($"第 {item.No} 題：{shortTxt}（{ex.Message}）");
                        log($"{item.No}. {shortTxt}（失敗已跳過：{ex.Message}）");
                    }
                }

                if (ct.IsCancellationRequested) throw new OperationCanceledException(ct);
                try { xl.CalculateFull(); } catch { }

                if (removeInfo)
                {
                    try
                    {
                        wb.RemoveDocumentInformation(8);
                        log("   ↳ 已清除活頁簿文件摘要與個人資訊");
                    }
                    catch (Exception ex) { log("   ↳ 清除文件屬性警告：" + ex.Message); }
                }

                if (ct.IsCancellationRequested) throw new OperationCanceledException(ct);
                wb.Save();

                if (skipList.Count > 0)
                {
                    log("------------------------------------------------------------");
                    log($"【需手動檢查項目（共 {skipList.Count} 題已跳過，其餘均已自動完成）】");
                    foreach (var s in skipList) log("  • " + s);
                }
            }
            finally
            {
                if (onPid != null) onPid(0);
                if (wb != null)
                {
                    try { wb.Close(false); } catch { }
                    try { Marshal.FinalReleaseComObject(wb); } catch { }
                }
                if (xl != null)
                {
                    try { xl.Quit(); } catch { }
                    try { Marshal.FinalReleaseComObject(xl); } catch { }
                }
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }

            res.ErrCells = CheckErrors(outFile);
            sw.Stop();
            res.CostMs = sw.ElapsedMilliseconds;
            int skipNum = res.Total - res.Done;
            res.Ok = res.Done == tasks.Count(t => t.Kind != "UNKNOWN") && res.ErrCells.Count == 0;

            log("============================================================");
            if (res.ErrCells.Count == 0)
                log($"【作答總結】已完成 {res.Done}/{res.Total} 題，跳過 {skipNum} 題，公式錯誤 0 個（耗時 {res.CostMs} ms）");
            else
                log($"【作答總結】已完成 {res.Done}/{res.Total} 題，跳過 {skipNum} 題，偵測到 {res.ErrCells.Count} 個公式錯誤：{string.Join("；", res.ErrCells)}");
            log($"【答案檔案】{outFile}");

            return res;
        }

        private static List<string> CheckErrors(string xlsxPath)
        {
            var errs = new List<string>();
            try
            {
                using (var zip = ZipFile.OpenRead(xlsxPath))
                {
                    XNamespace m = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                    foreach (var entry in zip.Entries)
                    {
                        if (entry.FullName.StartsWith("xl/worksheets/sheet") && entry.FullName.EndsWith(".xml"))
                        {
                            using (var st = entry.Open())
                            {
                                var doc = XDocument.Load(st);
                                foreach (var c in doc.Descendants(m + "c"))
                                {
                                    if (c.Attribute("t")?.Value == "e")
                                        errs.Add($"{entry.Name}!{c.Attribute("r")?.Value}={c.Element(m + "v")?.Value}");
                                }
                            }
                        }
                    }
                }
            }
            catch { }
            return errs;
        }

        private static void DoOneTask(dynamic xl, dynamic wb, TaskItem t, string srcXlsx, string outXlsx, RunConfig cfg, Action<string> log)
        {
            var p = t.Data;
            string shHint = StrUtil.GetVal(p, "sheet");
            var notes = new List<string>();

            switch (t.Kind)
            {
                case "DIRECT_FORMULA":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    ws.Range[Need(p, "range", "儲存格範圍")].Formula = Need(p, "formula", "公式內容");
                    break;
                }
                case "SET_DOC_PROP":
                {
                    wb.BuiltinDocumentProperties[Need(p, "prop", "屬性名稱")].Value = StrUtil.GetVal(p, "val");
                    break;
                }
                case "EXPORT_PDF":
                {
                    string pdf = Path.ChangeExtension(outXlsx, ".pdf");
                    if (!string.IsNullOrEmpty(shHint))
                    {
                        dynamic ws = GetSheet(wb, shHint, notes);
                        ws.ExportAsFixedFormat(0, pdf);
                    }
                    else wb.ExportAsFixedFormat(0, pdf);
                    log($"  ↳ 已匯出 PDF：{pdf}");
                    break;
                }
                case "SHOW_FORMULAS":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    ws.Activate();
                    xl.ActiveWindow.DisplayFormulas = true;
                    break;
                }
                case "FREEZE_PANES":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    ws.Activate();
                    xl.ActiveWindow.FreezePanes = false;
                    string mode = StrUtil.GetVal(p, "mode", "rows");
                    if (mode == "rows")
                    {
                        int r = int.Parse(StrUtil.GetVal(p, "rows", "1"));
                        ws.Cells[r + 1, 1].Select();
                        xl.ActiveWindow.FreezePanes = true;
                    }
                    else if (mode == "cols")
                    {
                        int c = int.Parse(StrUtil.GetVal(p, "cols", "1"));
                        ws.Cells[1, c + 1].Select();
                        xl.ActiveWindow.FreezePanes = true;
                    }
                    else if (mode == "cell")
                    {
                        ws.Range[Need(p, "cell", "凍結儲存格")].Select();
                        xl.ActiveWindow.FreezePanes = true;
                    }
                    break;
                }
                case "SHEET_RENAME":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    ws.Name = Need(p, "newName", "新工作表名稱");
                    break;
                }
                case "SHEET_TAB_COLOR":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    ws.Tab.Color = StrUtil.ParseColor(StrUtil.GetVal(p, "color"));
                    break;
                }
                case "SHEET_VISIBILITY":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    ws.Visible = StrUtil.GetVal(p, "visible") == "1" ? -1 : 0;
                    break;
                }
                case "SHEET_DELETE":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    ws.Delete();
                    break;
                }
                case "SHEET_COPY":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    ws.Copy(Type.Missing, wb.Sheets.Item(wb.Sheets.Count));
                    if (p.ContainsKey("newName") && !string.IsNullOrWhiteSpace(p["newName"]))
                        wb.Sheets.Item(wb.Sheets.Count).Name = p["newName"];
                    break;
                }
                case "HIDE_ROWS_COLS":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    bool hide = StrUtil.GetVal(p, "hide") == "1";
                    string span = Need(p, "span", "列或欄範圍");
                    if (StrUtil.GetVal(p, "axis") == "row") ws.Rows[span].Hidden = hide;
                    else ws.Columns[span].Hidden = hide;
                    break;
                }
                case "PAGE_SETUP":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    dynamic ps = ws.PageSetup;
                    if (p.ContainsKey("orient")) ps.Orientation = p["orient"] == "landscape" ? 2 : 1;
                    if (p.ContainsKey("printArea")) ps.PrintArea = p["printArea"];
                    if (p.ContainsKey("titleRows")) ps.PrintTitleRows = p["titleRows"];
                    if (p.ContainsKey("fitWide"))
                    {
                        ps.Zoom = false;
                        ps.FitToPagesWide = int.Parse(p["fitWide"]);
                        ps.FitToPagesTall = p["fitTall"] == "0" ? (object)false : (object)int.Parse(p["fitTall"]);
                    }
                    if (p.ContainsKey("printGrid")) ps.PrintGridlines = true;
                    if (p.ContainsKey("printHead")) ps.PrintHeadings = true;
                    if (p.ContainsKey("centerH")) ps.CenterHorizontally = true;
                    if (p.ContainsKey("centerV")) ps.CenterVertically = true;
                    if (p.ContainsKey("HL")) ps.LeftHeader = HfCode(p["HL"]);
                    if (p.ContainsKey("HC")) ps.CenterHeader = HfCode(p["HC"]);
                    if (p.ContainsKey("HR")) ps.RightHeader = HfCode(p["HR"]);
                    if (p.ContainsKey("FL")) ps.LeftFooter = HfCode(p["FL"]);
                    if (p.ContainsKey("FC")) ps.CenterFooter = HfCode(p["FC"]);
                    if (p.ContainsKey("FR")) ps.RightFooter = HfCode(p["FR"]);
                    break;
                }
                case "WORKSHEET_VIEW":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    ws.Activate();
                    if (p.ContainsKey("view")) xl.ActiveWindow.View = int.Parse(p["view"]);
                    if (p.ContainsKey("gridlines")) xl.ActiveWindow.DisplayGridlines = (p["gridlines"] == "1");
                    break;
                }
                case "IMPORT_TEXT":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    string cell = StrUtil.GetVal(p, "cell", "A2");
                    string fileHint = StrUtil.GetVal(p, "file");
                    string txtPath = (!string.IsNullOrEmpty(cfg.ForceTxtFile) && File.Exists(cfg.ForceTxtFile))
                        ? cfg.ForceTxtFile
                        : PickExtraFile(fileHint, srcXlsx, cfg, new[] { ".txt", ".csv" });

                    if (string.IsNullOrEmpty(txtPath) || !File.Exists(txtPath))
                        throw new Exception($"找不到匯入文字檔 [{fileHint}]，請在上方「附屬資料檔」掛載對應的 .txt / .csv 檔案");

                    log($"  ↳ 使用資料檔：{Path.GetFileName(txtPath)}");

                    byte[] raw = File.ReadAllBytes(txtPath);
                    int encCode = 65001;
                    string sample;
                    if (raw.Length >= 2 && raw[0] == 0xFF && raw[1] == 0xFE) { encCode = 1200; sample = Encoding.Unicode.GetString(raw); }
                    else if (raw.Length >= 3 && raw[0] == 0xEF && raw[1] == 0xBB && raw[2] == 0xBF) { encCode = 65001; sample = Encoding.UTF8.GetString(raw); }
                    else
                    {
                        try { sample = new UTF8Encoding(false, true).GetString(raw); encCode = 65001; }
                        catch { encCode = 950; sample = Encoding.GetEncoding(950).GetString(raw); }
                    }

                    string firstLine = sample.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries).FirstOrDefault() ?? "";
                    bool isTab = firstLine.Count(c => c == '\t') >= firstLine.Count(c => c == ',');
                    int colCount = Math.Max(1, firstLine.Split(isTab ? '\t' : ',').Length);
                    string qName = Path.GetFileNameWithoutExtension(txtPath);
                    bool hasHeader = StrUtil.GetVal(p, "hasHeader", "1") == "1";

                    bool pqOk = false;
                    if (cfg.UsePQ)
                    {
                        try
                        {
                            // 重跑時如果同名查詢跟表格已經在裡面，先刪掉避免重複衝突
                            try
                            {
                                int qc = wb.Queries.Count;
                                for (int qi = qc; qi >= 1; qi--)
                                    if ((string)wb.Queries.Item(qi).Name == qName)
                                        wb.Queries.Item(qi).Delete();
                            }
                            catch { }
                            try
                            {
                                int lc = ws.ListObjects.Count;
                                for (int li = lc; li >= 1; li--)
                                    if ((string)ws.ListObjects.Item(li).Name == qName)
                                        ws.ListObjects.Item(li).Delete();
                            }
                            catch { }

                            string delim = isTab ? "#(tab)" : ",";
                            string escPath = txtPath.Replace("\"", "\"\"");
                            string m = hasHeader
                                ? $"let Source = Csv.Document(File.Contents(\"{escPath}\"),[Delimiter=\"{delim}\", Columns={colCount}, Encoding={encCode}, QuoteStyle=QuoteStyle.None]), Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true]) in Promoted"
                                : $"let Source = Csv.Document(File.Contents(\"{escPath}\"),[Delimiter=\"{delim}\", Columns={colCount}, Encoding={encCode}, QuoteStyle=QuoteStyle.None]) in Source";

                            wb.Queries.Add(qName, m);
                            string conn = $"OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location={qName};Extended Properties=\"\"";
                            dynamic tblImp = ws.ListObjects.Add(0, conn, Type.Missing, 1, ws.Range[cell]);
                            tblImp.Name = qName;
                            tblImp.QueryTable.CommandType = 2;
                            tblImp.QueryTable.CommandText = new object[] { $"SELECT * FROM [{qName}]" };
                            tblImp.QueryTable.BackgroundQuery = false;
                            tblImp.QueryTable.Refresh(false);
                            pqOk = true;
                        }
                        catch (Exception ex) { log("  ↳ PowerQuery 失敗，自動改用 QueryTable 匯入：" + ex.Message); }
                    }

                    if (!pqOk)
                    {
                        // 只清舊的 QueryTable 跟起始儲存格以下，不動上面的標題列
                        try
                        {
                            int qtCnt = ws.QueryTables.Count;
                            for (int qi = qtCnt; qi >= 1; qi--) ws.QueryTables.Item(qi).Delete();
                        }
                        catch { }

                        dynamic startRng = ws.Range[cell];
                        int r0 = (int)startRng.Row;
                        int c0 = (int)startRng.Column;
                        int uLastR = (int)ws.UsedRange.Row + (int)ws.UsedRange.Rows.Count - 1;
                        int uLastC = Math.Max((int)ws.UsedRange.Column + (int)ws.UsedRange.Columns.Count - 1, c0 + colCount);
                        if (uLastR >= r0)
                        {
                            string clrAddr = $"{StrUtil.ColToLetter(c0)}{r0}:{StrUtil.ColToLetter(uLastC)}{uLastR}";
                            ws.Range[clrAddr].ClearContents();
                        }

                        dynamic qt = ws.QueryTables.Add("TEXT;" + txtPath, startRng);
                        qt.Name = qName;
                        try { qt.TextFilePlatform = encCode; } catch { }
                        qt.TextFileParseType = 1;
                        qt.TextFileTabDelimiter = isTab;
                        qt.TextFileCommaDelimiter = !isTab;
                        qt.RefreshStyle = 0; // xlOverwriteCells
                        qt.BackgroundQuery = false;
                        qt.Refresh(false);
                    }
                    break;
                }
                case "INSERT_PICTURE":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    string cell = StrUtil.GetVal(p, "cell", "A1");
                    string fileHint = StrUtil.GetVal(p, "file");
                    string imgPath = PickExtraFile(fileHint, srcXlsx, cfg, new[] { ".png", ".jpg", ".jpeg", ".bmp" });
                    if (string.IsNullOrEmpty(imgPath) || !File.Exists(imgPath))
                        throw new Exception($"找不到圖片檔 [{fileHint}]，請在上方「附屬資料檔」掛載對應的圖片");
                    dynamic cRng = ws.Range[cell];
                    ws.Shapes.AddPicture(imgPath, 0, -1, (float)cRng.Left, (float)cRng.Top, -1, -1);
                    log($"  ↳ 已在 {cell} 插入圖片：{Path.GetFileName(imgPath)}");
                    break;
                }
                case "COLUMN_WIDTH":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    string cols = Need(p, "cols", "欄位範圍");
                    if (StrUtil.GetVal(p, "width") == "AUTO") ws.Columns[cols].AutoFit();
                    else ws.Columns[cols].ColumnWidth = double.Parse(StrUtil.GetVal(p, "width", "14"), CultureInfo.InvariantCulture);
                    break;
                }
                case "ROW_HEIGHT":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    string rows = Need(p, "rows", "列範圍");
                    if (StrUtil.GetVal(p, "height") == "AUTO") ws.Rows[rows].AutoFit();
                    else ws.Rows[rows].RowHeight = double.Parse(StrUtil.GetVal(p, "height", "20"), CultureInfo.InvariantCulture);
                    break;
                }
                case "HYPERLINK":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    dynamic cell = ws.Range[Need(p, "cell", "儲存格")];
                    string url = Need(p, "url", "超連結網址");
                    string disp = Convert.ToString(cell.Text ?? "");
                    if (string.IsNullOrEmpty(disp)) disp = url;
                    ws.Hyperlinks.Add(cell, url, "", StrUtil.GetVal(p, "tip"), disp);
                    break;
                }
                case "HYPERLINK_REMOVE":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    ws.Range[Need(p, "range", "儲存格範圍")].Hyperlinks.Delete();
                    break;
                }
                case "WRAP_TEXT":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    string rStr = StrUtil.GetVal(p, "range", "A1");
                    dynamic rng = rStr == "HEADER" ? GetHeaderRange(ws) : ws.Range[rStr];
                    rng.WrapText = true;
                    break;
                }
                case "MERGE_CELLS":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    dynamic rng = ws.Range[Need(p, "range", "合併範圍")];
                    if (StrUtil.GetVal(p, "unmerge") == "1") rng.UnMerge();
                    else
                    {
                        rng.Merge();
                        if (StrUtil.GetVal(p, "center") == "1") rng.HorizontalAlignment = -4108;
                    }
                    break;
                }
                case "COPY_TITLE_FORMAT":
                {
                    dynamic wsSrc = GetSheet(wb, Need(p, "srcSheet", "來源工作表"), notes);
                    dynamic wsDst = GetSheet(wb, Need(p, "dstSheet", "目標工作表"), notes);
                    if (p.ContainsKey("srcRange") && p.ContainsKey("dstRange"))
                    {
                        wsSrc.Range[p["srcRange"]].Copy();
                        wsDst.Range[p["dstRange"]].PasteSpecial(-4122);
                        xl.CutCopyMode = false;
                    }
                    else
                    {
                        int lastCol = Math.Max((int)wsSrc.UsedRange.Columns.Count, 10);
                        if ((int)wsSrc.ListObjects.Count > 0)
                            lastCol = (int)wsSrc.ListObjects.Item(1).Range.Columns.Count;
                        string addr = "A1:" + StrUtil.ColToLetter(lastCol) + "2";
                        wsSrc.Range[addr].Copy();
                        wsDst.Range[addr].PasteSpecial(-4122);
                        xl.CutCopyMode = false;
                        wsDst.Rows[1].RowHeight = wsSrc.Rows[1].RowHeight;
                        wsDst.Rows[2].RowHeight = wsSrc.Rows[2].RowHeight;
                    }
                    break;
                }
                case "PASTE_SPECIAL":
                {
                    dynamic wsSrc = GetSheet(wb, StrUtil.GetVal(p, "srcSheet"), notes);
                    dynamic wsDst = GetSheet(wb, StrUtil.GetVal(p, "dstSheet"), notes);
                    wsSrc.Range[Need(p, "srcRange", "來源範圍")].Copy();
                    int pType = StrUtil.GetVal(p, "valuesOnly") == "1" ? -4163 : -4104;
                    bool trans = StrUtil.GetVal(p, "transpose") == "1";
                    wsDst.Range[Need(p, "dstCell", "目標儲存格")].PasteSpecial(pType, -4142, false, trans);
                    xl.CutCopyMode = false;
                    break;
                }
                case "FIND_REPLACE":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    ws.Cells.Replace(Need(p, "find", "尋找文字"), StrUtil.GetVal(p, "replace"), 2, 1, false);
                    break;
                }
                case "CLEAR_RANGE":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    dynamic rng = ws.Range[Need(p, "range", "儲存格範圍")];
                    if (StrUtil.GetVal(p, "kind") == "formats") rng.ClearFormats();
                    else rng.ClearContents();
                    break;
                }
                case "NUMBER_FORMAT":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    dynamic rng;
                    if (!string.IsNullOrEmpty(StrUtil.GetVal(p, "range")))
                        rng = ws.Range[p["range"]];
                    else
                        rng = FindCol(ws, Need(p, "colName", "範圍或欄位名"), notes).DataRange;
                    rng.NumberFormat = Need(p, "fmt", "數字格式");
                    break;
                }
                case "SPARKLINE":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    string target = Need(p, "target", "走勢圖目標範圍");
                    var rm = Regex.Match(target, @"^([A-Z]+)(\d+):([A-Z]+)(\d+)$", RegexOptions.IgnoreCase);
                    if (!rm.Success) throw new Exception($"走勢圖目標範圍格式無效：{target}");

                    int st = int.Parse(StrUtil.GetVal(p, "sparkType", "1"));
                    int tgtCol = StrUtil.LetterToCol(rm.Groups[1].Value);
                    int r1 = int.Parse(rm.Groups[2].Value);
                    int r2 = int.Parse(rm.Groups[4].Value);
                    int hdrRow = Math.Max(1, r1 - 1);
                    int c1 = 2, c2 = tgtCol - 1;
                    for (int c = 2; c < tgtCol; c++)
                    {
                        string h = Convert.ToString(ws.Cells[hdrRow, c].Text ?? "").Trim();
                        if (h.Contains("時數") || h.Contains("編號") || h.Contains("工號")) c1 = c + 1;
                        else break;
                    }
                    for (int c = tgtCol - 1; c >= c1; c--)
                    {
                        string h = Convert.ToString(ws.Cells[hdrRow, c].Text ?? "").Trim();
                        if (h.Contains("總計") || h.Contains("合計") || h.Contains("總人數") || string.IsNullOrEmpty(h)) c2 = c - 1;
                        else break;
                    }
                    string dataAddr = $"{StrUtil.ColToLetter(c1)}{r1}:{StrUtil.ColToLetter(c2)}{r2}";
                    log($"  ↳ 自動偵測走勢圖資料範圍：{dataAddr}");
                    dynamic sg = ws.Range[target].SparklineGroups.Add(st, dataAddr);
                    if (p.ContainsKey("high")) sg.Points.Highpoint.Visible = true;
                    if (p.ContainsKey("low")) sg.Points.Lowpoint.Visible = true;
                    if (p.ContainsKey("markers")) sg.Points.Markers.Visible = true;
                    break;
                }
                case "TABLE_UNLIST":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    dynamic tbl = GetTable(ws, StrUtil.GetVal(p, "tableName"));
                    tbl.Unlist();
                    break;
                }
                case "RANGE_TO_TABLE":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    dynamic tbl = ws.ListObjects.Add(1, ws.Range[Need(p, "range", "表格範圍")], Type.Missing, 1);
                    tbl.TableStyle = StrUtil.GetVal(p, "style", "TableStyleMedium2");
                    break;
                }
                case "TABLE_RENAME":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    GetTable(ws).Name = Need(p, "newName", "表格名稱");
                    break;
                }
                case "TABLE_BANDED":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    dynamic tbl = GetTable(ws);
                    if (StrUtil.GetVal(p, "rows") == "1") tbl.ShowTableStyleRowStripes = true;
                    if (StrUtil.GetVal(p, "cols") == "1") tbl.ShowTableStyleColumnStripes = true;
                    if (StrUtil.GetVal(p, "firstCol") == "1") tbl.ShowTableStyleFirstColumn = true;
                    if (StrUtil.GetVal(p, "lastCol") == "1") tbl.ShowTableStyleLastColumn = true;
                    break;
                }
                case "DEFINE_NAME":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    wb.Names.Add(Need(p, "name", "範圍名稱"), ws.Range[Need(p, "range", "儲存格範圍")]);
                    break;
                }
                case "REMOVE_DUPLICATES":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    if ((int)ws.ListObjects.Count > 0)
                    {
                        dynamic tbl = ws.ListObjects.Item(1);
                        object colsArg;
                        if (p.ContainsKey("colName"))
                            colsArg = (int)FindCol(ws, p["colName"], notes).ListCol.Index;
                        else
                        {
                            int cnt = tbl.ListColumns.Count;
                            var arr = new object[cnt];
                            for (int i = 0; i < cnt; i++) arr[i] = i + 1;
                            colsArg = arr;
                        }
                        tbl.Range.RemoveDuplicates(colsArg, 1);
                    }
                    else
                    {
                        ws.UsedRange.RemoveDuplicates(1, 1);
                    }
                    break;
                }
                case "DELETE_TABLE_ROW":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    string kw = Need(p, "keyword", "刪除關鍵字");
                    int delCnt = 0;
                    if ((int)ws.ListObjects.Count > 0)
                    {
                        dynamic tbl = ws.ListObjects.Item(1);
                        int rows = tbl.ListRows.Count, cols = tbl.ListColumns.Count;
                        for (int r = rows; r >= 1; r--)
                        {
                            bool hit = false;
                            for (int c = 1; c <= cols; c++)
                            {
                                string txt = Convert.ToString(tbl.ListRows.Item(r).Range.Cells[1, c].Text ?? "");
                                if (txt == kw || txt.Contains(kw)) { hit = true; break; }
                            }
                            if (hit) { tbl.ListRows.Item(r).Delete(); delCnt++; }
                        }
                    }
                    else
                    {
                        dynamic used = ws.UsedRange;
                        int r1 = (int)used.Row, r2 = r1 + (int)used.Rows.Count - 1;
                        int c1 = (int)used.Column, c2 = c1 + (int)used.Columns.Count - 1;
                        for (int r = r2; r >= r1; r--)
                        {
                            bool hit = false;
                            for (int c = c1; c <= c2; c++)
                            {
                                string txt = Convert.ToString(ws.Cells[r, c].Text ?? "");
                                if (txt == kw || txt.Contains(kw)) { hit = true; break; }
                            }
                            if (hit) { ws.Rows[r].Delete(); delCnt++; }
                        }
                    }
                    if (delCnt == 0) throw new Exception($"工作表中未找到包含 [{kw}] 的列");
                    break;
                }
                case "DELETE_CELLS_SHIFT":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    ws.Range[Need(p, "range", "刪除範圍")].Delete(StrUtil.GetVal(p, "dir") == "left" ? -4159 : -4162);
                    break;
                }
                case "ROW_COL_EDIT":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    string span = Need(p, "span", "列或欄範圍");
                    dynamic tgt = StrUtil.GetVal(p, "axis") == "row" ? ws.Rows[span] : ws.Columns[span];
                    if (StrUtil.GetVal(p, "op") == "insert") tgt.Insert();
                    else tgt.Delete();
                    break;
                }
                case "CONDITIONAL_FORMAT":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    dynamic rng = ws.Range[Need(p, "range", "格式化條件範圍")];
                    string kind = StrUtil.GetVal(p, "kind", "cellIs");
                    string clr = StrUtil.GetVal(p, "color", "green");
                    if (kind == "clear") rng.FormatConditions.Delete();
                    else if (kind == "databar") rng.FormatConditions.AddDatabar();
                    else if (kind == "colorscale") rng.FormatConditions.AddColorScale(3);
                    else if (kind == "iconset") rng.FormatConditions.AddIconSetCondition();
                    else if (kind == "aboveavg" || kind == "belowavg")
                    {
                        dynamic cf = rng.FormatConditions.AddAboveAverage();
                        cf.AboveBelow = kind == "aboveavg" ? 0 : 1;
                        SetCfColor(cf, clr);
                    }
                    else if (kind == "duplicate")
                    {
                        dynamic cf = rng.FormatConditions.AddUniqueValues();
                        cf.DupeUnique = 1;
                        SetCfColor(cf, clr);
                    }
                    else
                    {
                        int op = 5;
                        string opStr = StrUtil.GetVal(p, "op", ">");
                        if (opStr == "<") op = 6;
                        else if (opStr == ">=") op = 7;
                        else if (opStr == "<=") op = 8;
                        else if (opStr == "=") op = 3;
                        else if (opStr == "<>") op = 4;
                        dynamic cf = rng.FormatConditions.Add(1, op, StrUtil.GetVal(p, "val", "0"));
                        SetCfColor(cf, clr);
                    }
                    break;
                }
                case "TABLE_SORT":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    string keyStr = Need(p, "keys", "排序欄位");
                    var pairs = keyStr.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries);
                    if ((int)ws.ListObjects.Count > 0)
                    {
                        dynamic tbl = ws.ListObjects.Item(1);
                        tbl.Sort.SortFields.Clear();
                        foreach (var kv in pairs)
                        {
                            var arr = kv.Split('|');
                            var col = FindCol(ws, arr[0], notes);
                            tbl.Sort.SortFields.Add(col.FullRange, 0, arr.Length > 1 && arr[1] == "DESC" ? 2 : 1);
                        }
                        tbl.Sort.Header = 1;
                        tbl.Sort.MatchCase = false;
                        tbl.Sort.Orientation = 1;
                        tbl.Sort.Apply();
                    }
                    else
                    {
                        var firstCol = FindCol(ws, pairs[0].Split('|')[0], notes);
                        // 只排表頭連續的資料區塊，不要把右邊隔著空白欄的統計格一起拖走
                        int c1 = firstCol.ColIdx, c2 = firstCol.ColIdx;
                        while (c1 > 1 && !string.IsNullOrEmpty(Convert.ToString(ws.Cells[firstCol.HdrRow, c1 - 1].Text ?? "").Trim())) c1--;
                        int maxC = (int)ws.UsedRange.Column + (int)ws.UsedRange.Columns.Count - 1;
                        while (c2 < maxC && !string.IsNullOrEmpty(Convert.ToString(ws.Cells[firstCol.HdrRow, c2 + 1].Text ?? "").Trim())) c2++;
                        string blkAddr = $"{StrUtil.ColToLetter(c1)}{firstCol.HdrRow}:{StrUtil.ColToLetter(c2)}{firstCol.Row2}";
                        ws.Sort.SortFields.Clear();
                        foreach (var kv in pairs)
                        {
                            var arr = kv.Split('|');
                            var col = FindCol(ws, arr[0], notes);
                            ws.Sort.SortFields.Add(col.DataRange, 0, arr.Length > 1 && arr[1] == "DESC" ? 2 : 1);
                        }
                        ws.Sort.SetRange(ws.Range[blkAddr]);
                        ws.Sort.Header = 1;
                        ws.Sort.MatchCase = false;
                        ws.Sort.Orientation = 1;
                        ws.Sort.Apply();
                    }
                    break;
                }
                case "TABLE_FILTER":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    if ((int)ws.ListObjects.Count > 0)
                    {
                        dynamic tbl = ws.ListObjects.Item(1);
                        if (StrUtil.GetVal(p, "clear") == "1")
                        {
                            if ((bool)tbl.AutoFilter.FilterMode) tbl.AutoFilter.ShowAllData();
                        }
                        else
                        {
                            string val = Need(p, "value", "篩選條件");
                            int hitCol = -1, cols = tbl.ListColumns.Count;
                            for (int c = 1; c <= cols; c++)
                            {
                                dynamic hit = tbl.ListColumns.Item(c).DataBodyRange.Find(val, Type.Missing, -4163, 1);
                                if (hit != null) { hitCol = c; break; }
                            }
                            if (hitCol < 0) throw new Exception($"表格中找不到篩選值 [{val}]");
                            tbl.Range.AutoFilter(hitCol, val);
                        }
                    }
                    else
                    {
                        if (StrUtil.GetVal(p, "clear") == "1")
                        {
                            if ((bool)ws.FilterMode) ws.ShowAllData();
                        }
                        else
                        {
                            string val = Need(p, "value", "篩選條件");
                            dynamic used = ws.UsedRange;
                            int cols = used.Columns.Count, hitCol = -1;
                            for (int c = 1; c <= cols; c++)
                            {
                                dynamic hit = used.Columns[c].Find(val, Type.Missing, -4163, 1);
                                if (hit != null) { hitCol = c; break; }
                            }
                            if (hitCol < 0) throw new Exception($"工作表中找不到篩選值 [{val}]");
                            used.AutoFilter(hitCol, val);
                        }
                    }
                    break;
                }
                case "TABLE_TOTALS":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    dynamic tbl = GetTable(ws);
                    tbl.ShowTotals = true;
                    string fn = StrUtil.GetVal(p, "fn", "sum");
                    int code = 1;
                    if (fn == "avg") code = 2;
                    else if (fn == "count") code = 3;
                    else if (fn == "max") code = 5;
                    else if (fn == "min") code = 6;

                    int cols = tbl.ListColumns.Count;
                    for (int c = 2; c <= cols; c++)
                    {
                        dynamic lc = tbl.ListColumns.Item(c);
                        string cname = (string)lc.Name;
                        if (cname.Contains("趨勢") || cname.Contains("無") || cname.Contains("備註") || cname.Contains("提醒"))
                            lc.TotalsCalculation = 0;
                        else if (fn == "count" || IsMostlyNumeric(lc.DataBodyRange))
                            lc.TotalsCalculation = code;
                        else
                            lc.TotalsCalculation = 0;
                    }
                    break;
                }
                case "ALIGN_INDENT":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    dynamic rng = !string.IsNullOrEmpty(StrUtil.GetVal(p, "range"))
                        ? ws.Range[p["range"]]
                        : FindCol(ws, Need(p, "colName", "欄位名"), notes).DataRange;
                    string a = StrUtil.GetVal(p, "align", "left");
                    rng.HorizontalAlignment = a == "right" ? -4152 : (a == "center" ? -4108 : -4131);
                    int ind = int.Parse(StrUtil.GetVal(p, "indent", "0"));
                    if (ind > 0) rng.IndentLevel = ind;
                    break;
                }
                case "CELL_STYLE":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    string rStr = StrUtil.GetVal(p, "range", "A1");
                    dynamic rng = rStr == "HEADER" ? GetHeaderRange(ws) : ws.Range[rStr];
                    rng.Style = FindStyleName(wb, StrUtil.GetVal(p, "style", "標題"));
                    break;
                }
                case "ALT_TEXT":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    string txt = Need(p, "text", "替代文字");
                    if (StrUtil.GetVal(p, "target") == "chart" && (int)ws.ChartObjects.Count > 0)
                        ws.ChartObjects(1).ShapeRange.AlternativeText = txt;
                    else if ((int)ws.Shapes.Count > 0)
                        ws.Shapes.Item(1).AlternativeText = txt;
                    else
                        throw new Exception("工作表內找不到圖表或圖形物件");
                    break;
                }
                case "CHART_MOVE":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    if ((int)ws.ChartObjects.Count == 0) throw new Exception($"工作表 [{ws.Name}] 內找不到圖表");
                    ws.ChartObjects(1).Chart.Location(1, Need(p, "newSheet", "新圖表工作表名稱"));
                    break;
                }
                case "CHART_CHANGE_TYPE":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    GetChart(ws).ChartType = int.Parse(StrUtil.GetVal(p, "chartType", "51"));
                    break;
                }
                case "CHART_AXIS_TITLES":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    dynamic ch = GetChart(ws);
                    if (p.ContainsKey("vTitle")) { dynamic axV = ch.Axes(2, 1); axV.HasTitle = true; axV.AxisTitle.Text = p["vTitle"]; }
                    if (p.ContainsKey("hTitle")) { dynamic axH = ch.Axes(1, 1); axH.HasTitle = true; axH.AxisTitle.Text = p["hTitle"]; }
                    break;
                }
                case "CHART_CREATE":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    dynamic srcRng;
                    double topPos, leftPos;
                    if (!string.IsNullOrEmpty(StrUtil.GetVal(p, "range")))
                    {
                        srcRng = ws.Range[p["range"]];
                        int lastR = (int)srcRng.Row + (int)srcRng.Rows.Count + 1;
                        topPos = (double)ws.Rows[lastR].Top;
                        leftPos = (double)ws.Columns[1].Left;
                    }
                    else
                    {
                        var c1 = FindCol(ws, Need(p, "col1", "圖表第1欄"), notes);
                        var c2 = FindCol(ws, Need(p, "col2", "圖表第2欄"), notes);
                        srcRng = xl.Union(c1.FullRange, c2.FullRange);
                        int lastR = c1.Row2 + 2;
                        topPos = (double)ws.Rows[lastR].Top;
                        leftPos = (double)ws.Columns[1].Left;
                    }
                    dynamic co = ws.ChartObjects().Add(leftPos, topPos, 480, 280);
                    dynamic ch = co.Chart;
                    ch.ChartType = int.Parse(StrUtil.GetVal(p, "chartType", "54"));
                    ch.SetSourceData(srcRng);
                    break;
                }
                case "CHART_STYLE_COLOR":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    dynamic ch = GetChart(ws);
                    if (p.ContainsKey("styleNum"))
                    {
                        int ctype = (int)ch.ChartType;
                        int sid = GetChartStyleId(ctype, int.Parse(p["styleNum"]));
                        ch.ChartStyle = sid;
                        log($"  ↳ 圖表類型={ctype} → 套用 ChartStyle={sid}");
                    }
                    if (p.ContainsKey("paletteNum"))
                    {
                        int pnum = int.Parse(p["paletteNum"]);
                        int cid = StrUtil.GetVal(p, "paletteKind") == "彩色" ? (9 + pnum) : (13 + pnum);
                        ch.ChartColor = cid;
                        log($"  ↳ 套用 ChartColor={cid}");
                    }
                    break;
                }
                case "CHART_SWITCH_RC":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    dynamic ch = GetChart(ws);
                    ch.PlotBy = ((int)ch.PlotBy == 1) ? 2 : 1;
                    break;
                }
                case "CHART_LAYOUT":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    GetChart(ws).ApplyLayout(int.Parse(StrUtil.GetVal(p, "layout", "4")));
                    break;
                }
                case "CHART_EXPAND":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    dynamic ch = GetChart(ws);
                    var inc = FindCol(ws, Need(p, "includeCol", "欲納入的欄位"), notes);
                    int r1 = inc.HdrRow, r2 = inc.Row2;
                    int c1 = inc.StartCol, c2 = inc.ColIdx;
                    string addr = $"{StrUtil.ColToLetter(c1)}{r1}:{StrUtil.ColToLetter(c2)}{r2}";
                    ch.SetSourceData(ws.Range[addr]);
                    log($"  ↳ 圖表資料範圍已擴展為：{addr}");
                    break;
                }
                case "CHART_ELEMENTS":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    dynamic ch = GetChart(ws);
                    if (StrUtil.GetVal(p, "delLegend") == "1") ch.HasLegend = false;
                    else if (p.ContainsKey("legendPos"))
                    {
                        ch.HasLegend = true;
                        string lp = p["legendPos"];
                        ch.Legend.Position = lp == "top" ? -4160 : (lp == "bottom" ? -4107 : (lp == "left" ? -4131 : -4152));
                    }
                    if (p.ContainsKey("titlePos"))
                    {
                        ch.SetElement(p["titlePos"] == "overlay" ? 1 : 2);
                        if (p.ContainsKey("titleText")) ch.ChartTitle.Text = p["titleText"];
                    }
                    if (StrUtil.GetVal(p, "dataLabels") == "1")
                    {
                        int sc = ch.SeriesCollection().Count;
                        for (int i = 1; i <= sc; i++)
                        {
                            dynamic ser = ch.SeriesCollection(i);
                            ser.HasDataLabels = true;
                            dynamic dl = ser.DataLabels();
                            bool pct = StrUtil.GetVal(p, "dlPct") == "1";
                            dl.ShowValue = !pct;
                            dl.ShowPercentage = pct;
                            dl.ShowSeriesName = false;
                            dl.ShowCategoryName = false;
                            dl.ShowLegendKey = false;
                            string dp = StrUtil.GetVal(p, "dlPos", "outEnd");
                            dl.Position = dp == "ctr" ? -4108 : (dp == "inEnd" ? 3 : 2);
                        }
                    }
                    break;
                }
                case "FORMULA_COND_AGG":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    string cell = Need(p, "cell", "寫入儲存格");
                    string crit = Need(p, "crit", "篩選條件");
                    var critCol = FindCol(ws, Need(p, "critCol", "條件欄位"), notes);
                    string fn = StrUtil.GetVal(p, "fn", "COUNTIF");
                    string fText;
                    if (fn == "COUNTIF")
                    {
                        fText = $"=COUNTIF({critCol.WholeRef},\"{crit.Replace("\"", "\"\"")}\")";
                    }
                    else
                    {
                        var sumCol = FindCol(ws, StrUtil.GetVal(p, "sumCol", critCol.Name), notes);
                        fText = $"={fn}({critCol.WholeRef},\"{crit.Replace("\"", "\"\"")}\",{sumCol.WholeRef})";
                    }
                    ws.Range[cell].Formula = fText;
                    log($"  ↳ {cell} = {fText} → {ws.Range[cell].Value2}");
                    break;
                }
                case "FORMULA_VLOOKUP":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    var tgt = FindCol(ws, Need(p, "targetCol", "目標欄位"), notes);
                    var key = FindCol(ws, Need(p, "keyCol", "查詢值欄位"), notes);
                    dynamic ls = GetSheet(wb, Need(p, "lookupSheet", "對照工作表"), notes);
                    string rngAbs = Regex.Replace(Need(p, "lookupRange", "對照範圍"), @"([A-Z]+)(\d+)", "$$$1$$$2");
                    string fText = $"=VLOOKUP({key.RowRef},'{ls.Name}'!{rngAbs},{StrUtil.GetVal(p, "colIdx", "2")},{StrUtil.GetVal(p, "exact", "FALSE")})";
                    tgt.DataRange.Formula = fText;
                    log($"  ↳ 欄位 [{tgt.Name}] = {fText}");
                    break;
                }
                case "FORMULA_RANK":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    var tgt = FindCol(ws, Need(p, "targetCol", "排名欄位"), notes);
                    var src = FindCol(ws, Need(p, "srcCol", "比較數值欄位"), notes);
                    string fText = StrUtil.GetVal(p, "order", "0") == "0"
                        ? $"=RANK.EQ({src.RowRef},{src.WholeRef})"
                        : $"=RANK.EQ({src.RowRef},{src.WholeRef},1)";
                    tgt.DataRange.Formula = fText;
                    log($"  ↳ 欄位 [{tgt.Name}] = {fText}");
                    break;
                }
                case "FORMULA_ROUND":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    var tgt = FindCol(ws, Need(p, "targetCol", "目標欄位"), notes);
                    string ex = Convert.ToString(tgt.DataRange.Cells[1, 1].Formula ?? "");
                    if (!ex.StartsWith("=")) throw new Exception($"欄位 [{tgt.Name}] 內尚未有公式可做四捨五入");
                    string newF = $"={StrUtil.GetVal(p, "fn", "ROUND")}({ex.Substring(1)},{StrUtil.GetVal(p, "digits", "0")})";
                    tgt.DataRange.Formula = newF;
                    log($"  ↳ 欄位 [{tgt.Name}] = {newF}");
                    break;
                }
                case "FORMULA_TEXT_EXTRACT":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    var tgt = FindCol(ws, Need(p, "targetCol", "目標欄位"), notes);
                    var src = FindCol(ws, Need(p, "srcCol", "來源欄位"), notes);
                    string fn = StrUtil.GetVal(p, "fn", "LEFT");
                    string fText = fn == "LEN" ? $"=LEN({src.RowRef})"
                        : (fn == "MID" ? $"=MID({src.RowRef},{StrUtil.GetVal(p, "start", "1")},{StrUtil.GetVal(p, "len", "2")})"
                        : $"={fn}({src.RowRef},{StrUtil.GetVal(p, "len", "2")})");
                    tgt.DataRange.Formula = fText;
                    log($"  ↳ 欄位 [{tgt.Name}] = {fText}");
                    break;
                }
                case "FORMULA_DATE_NOW":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    ws.Range[Need(p, "cell", "儲存格")].Formula = $"={StrUtil.GetVal(p, "fn", "TODAY")}()";
                    break;
                }
                case "FORMULA_SUM_NAMES":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    var rawNames = Need(p, "names", "定義名稱").Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
                    var okNames = rawNames.Select(n => GetDefinedName(wb, n, notes)).ToList();
                    string cell = Need(p, "cell", "儲存格");
                    string fText = "=SUM(" + string.Join(",", okNames) + ")";
                    ws.Range[cell].Formula = fText;
                    log($"  ↳ {cell} = {fText} → {ws.Range[cell].Value2}");
                    break;
                }
                case "FORMULA_AGG":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    var col = FindCol(ws, Need(p, "colName", "統計欄位"), notes);
                    string cell = Need(p, "cell", "儲存格");
                    string fText = $"={StrUtil.GetVal(p, "func", "MAX")}({col.WholeRef})";
                    ws.Range[cell].Formula = fText;
                    log($"  ↳ {cell} = {fText} → {ws.Range[cell].Value2}");
                    break;
                }
                case "FORMULA_COUNTBLANK":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    if (p.ContainsKey("cell") && !string.IsNullOrEmpty(p["cell"]))
                    {
                        string cellAddr = p["cell"];
                        var cm = Regex.Match(cellAddr, @"^([A-Z]+)(\d+)$", RegexOptions.IgnoreCase);
                        if (!cm.Success) throw new Exception($"儲存格座標格式無效：{cellAddr}");
                        string colLet = cm.Groups[1].Value.ToUpper();
                        int rowNum = int.Parse(cm.Groups[2].Value);

                        // 像快樂旅行社題目寫 D43 但實際留空在 D42，開啟糾偏時自動檢查上一列
                        if (cfg.FixTypos && rowNum > 2)
                        {
                            string lblCur = Convert.ToString(ws.Cells[rowNum, 1].Text ?? "").Trim();
                            string lblPrev = Convert.ToString(ws.Cells[rowNum - 1, 1].Text ?? "").Trim();
                            string valPrev = Convert.ToString(ws.Cells[rowNum - 1, StrUtil.LetterToCol(colLet)].Text ?? "").Trim();
                            if (string.IsNullOrEmpty(lblCur) && !string.IsNullOrEmpty(lblPrev) && string.IsNullOrEmpty(valPrev))
                            {
                                cellAddr = colLet + (rowNum - 1);
                                log($"  ↳ 偵測到題目列號偏移（第 {rowNum - 1} 列為「{lblPrev}」且 {cellAddr} 為空）→ 自動寫入 {cellAddr}");
                            }
                        }

                        string rngAddr;
                        if (p.ContainsKey("srcCol") && !string.IsNullOrEmpty(p["srcCol"]))
                        {
                            var sc = FindCol(ws, p["srcCol"], notes);
                            rngAddr = (string)sc.DataRange.Address(false, false);
                        }
                        else if ((int)ws.ListObjects.Count > 0)
                        {
                            dynamic tbl = ws.ListObjects.Item(1);
                            int r1 = (int)tbl.DataBodyRange.Row;
                            int r2 = r1 + (int)tbl.DataBodyRange.Rows.Count - 1;
                            rngAddr = $"{colLet}{r1}:{colLet}{r2}";
                        }
                        else
                        {
                            int r1 = (int)ws.UsedRange.Row + 1;
                            int r2 = Math.Max(r1, rowNum - 2);
                            rngAddr = $"{colLet}{r1}:{colLet}{r2}";
                        }

                        string fText = $"=COUNTBLANK({rngAddr})";
                        ws.Range[cellAddr].Formula = fText;
                        log($"  ↳ {cellAddr} = {fText} → {ws.Range[cellAddr].Value2}");
                    }
                    else
                    {
                        var tgt = FindCol(ws, StrUtil.GetVal(p, "targetCol", "無交易週數"), notes);
                        int startC = tgt.StartCol + 1;
                        int endC = tgt.ColIdx - 1;
                        while (endC > startC)
                        {
                            string hn = Convert.ToString(ws.Cells[tgt.HdrRow, endC].Text ?? "").Trim();
                            if (hn.Contains("總計") || hn.Contains("合計") || hn.Contains("趨勢") || string.IsNullOrEmpty(hn)) endC--;
                            else break;
                        }
                        string fText = $"=COUNTBLANK({StrUtil.ColToLetter(startC)}{tgt.Row1}:{StrUtil.ColToLetter(endC)}{tgt.Row1})";
                        tgt.DataRange.Formula = fText;
                        log($"  ↳ 欄位 [{tgt.Name}] = {fText}");
                    }
                    break;
                }
                case "FORMULA_MULTIPLY":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    var tgt = FindCol(ws, Need(p, "targetCol", "目標欄位"), notes);
                    var src = FindCol(ws, Need(p, "srcCol", "來源欄位"), notes);
                    string rhs;
                    if (p.ContainsKey("mulName") && !string.IsNullOrEmpty(p["mulName"]))
                    {
                        rhs = GetDefinedName(wb, p["mulName"], notes);
                    }
                    else
                    {
                        string mc = Need(p, "mulCell", "乘數儲存格或名稱");
                        var cm = Regex.Match(mc, @"^([A-Z]+)(\d+)$", RegexOptions.IgnoreCase);
                        if (!cm.Success) throw new Exception($"無效的乘數儲存格：{mc}");
                        rhs = $"${cm.Groups[1].Value.ToUpper()}${cm.Groups[2].Value}";
                    }
                    string fText = $"={src.RowRef}*{rhs}";
                    tgt.DataRange.Formula = fText;
                    log($"  ↳ 欄位 [{tgt.Name}] = {fText}（首列={tgt.DataRange.Cells[1, 1].Value2}）");
                    break;
                }
                case "FORMULA_CONCAT":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    var tgt = FindCol(ws, Need(p, "targetCol", "目標欄位"), notes);
                    var src = FindCol(ws, Need(p, "part1", "第1段欄位"), notes);
                    string part2 = Need(p, "part2", "第2段內容");

                    string rhs = $"\"{part2.Replace("\"", "\"\"")}\"";
                    if (!part2.Contains("@"))
                    {
                        try
                        {
                            var dummy = new List<string>();
                            var c2 = FindCol(ws, part2, dummy);
                            if (StrUtil.CalcScore(part2, c2.Name) >= 600) rhs = c2.RowRef;
                        }
                        catch { }
                    }
                    string fText = $"=CONCATENATE({src.RowRef},{rhs})";
                    tgt.DataRange.Formula = fText;
                    log($"  ↳ 欄位 [{tgt.Name}] = {fText}（首列={tgt.DataRange.Cells[1, 1].Text}）");
                    break;
                }
                case "FORMULA_IF":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    var tgt = FindCol(ws, Need(p, "targetCol", "目標欄位"), notes);
                    var cond = FindCol(ws, Need(p, "condCol", "條件欄位"), notes);
                    string thr = StrUtil.GetVal(p, "threshold", "0");
                    string rhs = StrUtil.GetVal(p, "isTextCond") == "1" ? FormatVal(thr) : thr;
                    string fText = $"=IF({cond.RowRef}{StrUtil.GetVal(p, "op", "<")}{rhs},{FormatVal(StrUtil.GetVal(p, "trueVal"))},{FormatVal(StrUtil.GetVal(p, "falseVal"))})";
                    tgt.DataRange.Formula = fText;
                    log($"  ↳ 欄位 [{tgt.Name}] = {fText}");
                    break;
                }
                case "FORMULA_CASE":
                {
                    dynamic ws = GetSheet(wb, shHint, notes);
                    var tgt = FindCol(ws, Need(p, "targetCol", "目標欄位"), notes);
                    string ex = Convert.ToString(tgt.DataRange.Cells[1, 1].Formula ?? "");
                    string fn = StrUtil.GetVal(p, "fn", "UPPER");
                    if (ex.StartsWith("="))
                    {
                        string inner = ex.Substring(1);
                        if (!inner.StartsWith(fn + "(", StringComparison.OrdinalIgnoreCase))
                        {
                            string newF = $"={fn}({inner})";
                            tgt.DataRange.Formula = newF;
                            log($"  ↳ 欄位 [{tgt.Name}] = {newF}（首列={tgt.DataRange.Cells[1, 1].Text}）");
                        }
                    }
                    break;
                }
            }

            foreach (var n in notes) log(n);
        }

        private static void SetCfColor(dynamic cf, string color)
        {
            if (color == "red") { cf.Interior.Color = 13551615; cf.Font.Color = 393372; }
            else if (color == "yellow") { cf.Interior.Color = 10284031; cf.Font.Color = 26012; }
            else { cf.Interior.Color = 13561798; cf.Font.Color = 24832; }
        }

        private static dynamic GetChart(dynamic sh)
        {
            try { var _ = sh.ChartType; return sh; }
            catch { }
            if ((int)sh.ChartObjects.Count == 0)
                throw new Exception($"工作表 [{sh.Name}] 內找不到圖表");
            return sh.ChartObjects(1).Chart;
        }
    }
}
