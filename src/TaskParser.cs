using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace MosExcelTools
{
    // 把每行題目文字拆成對應的動作跟參數
    public static class TaskParser
    {
        private static string FindSheetName(string line, BookInfo book)
        {
            var m = Regex.Match(line, @"[【\(（\[「『""“]([^】\)）\]」』""”]+)[】\)）\]」』""”]\s*(?:圖表)?工作(?:表)?");
            if (m.Success) return m.Groups[1].Value.Trim();

            m = Regex.Match(line, @"(?:在|將|把|幫|於)\s*([^\s，,。：:的【\(（\[「『]+?)\s*(?:圖表)?工作(?:表)?");
            if (m.Success) return m.Groups[1].Value.Trim();

            if (book != null)
            {
                string hit = book.GuessSheet(line);
                if (!string.IsNullOrEmpty(hit)) return hit;
            }
            return "";
        }

        private static string FixWidthAndRange(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return "";
            var sb = new StringBuilder(raw.Length);
            foreach (char ch in raw)
            {
                if (ch >= 0xFF01 && ch <= 0xFF5E) sb.Append((char)(ch - 0xFEE0));
                else sb.Append(ch);
            }
            string s = sb.ToString();
            // 把「H4 到 H17」或「C欄至F欄」先統一整理成標準冒號寫法
            s = Regex.Replace(s, @"\b([A-Z]+)(\d+)\s*(?:到|至|~|-|－|—)\s*([A-Z]+)(\d+)\b", "$1$2:$3$4", RegexOptions.IgnoreCase);
            s = Regex.Replace(s, @"\b([A-Z]+)\s*欄?\s*(?:到|至|~|-|－|—)\s*([A-Z]+)\s*欄", "欄位$1:$2", RegexOptions.IgnoreCase);
            return s;
        }

        private static string GetOp(string line, string def = ">")
        {
            if (line.Contains("大於或等於") || line.Contains("等於或大於") || line.Contains("大於等於") || line.Contains("以上") || line.Contains("至少") || line.Contains("不小於") || line.Contains("滿") || line.Contains(">=")) return ">=";
            if (line.Contains("小於或等於") || line.Contains("等於或小於") || line.Contains("小於等於") || line.Contains("以下") || line.Contains("不超過") || line.Contains("不大於") || line.Contains("<=")) return "<=";
            if (line.Contains("不等於") || line.Contains("<>")) return "<>";
            if (line.Contains("大於") || line.Contains("高於") || line.Contains("超過") || line.Contains(">")) return ">";
            if (line.Contains("小於") || line.Contains("低於") || line.Contains("未達") || line.Contains("少於") || line.Contains("不足") || line.Contains("<")) return "<";
            if (line.Contains("等於") || line.Contains("=")) return "=";
            return def;
        }

        public static List<TaskItem> ParseAll(string text, BookInfo book = null)
        {
            var list = new List<TaskItem>();
            if (string.IsNullOrWhiteSpace(text)) return list;

            var lines = text.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
            int no = 0;
            foreach (var raw in lines)
            {
                string s = raw.Trim();
                if (s.StartsWith("#") || s.StartsWith("//")) continue;
                if (Regex.IsMatch(s, @"^(?:專案|項目|Project)\s*\d+", RegexOptions.IgnoreCase) && s.Length < 25) continue;
                if (s.Length < 5) continue;
                s = Regex.Replace(s, @"^(?:\d+[\.、\)\s]+|[①②③④⑤⑥⑦⑧⑨⑩]\s*|\(\d+\)\s*|（\d+）\s*)", "").Trim();
                no++;
                list.Add(ParseOne(no, s, book));
            }
            return list;
        }

        public static TaskItem ParseOne(int no, string rawText, BookInfo book = null)
        {
            string orig = FixWidthAndRange(rawText);
            string line = StrUtil.ToTrad(orig);
            // 常見口語說法統一一下
            line = line.Replace("隔行變色", "帶狀列").Replace("斑馬紋", "帶狀列").Replace("隔列填滿", "帶狀列")
                       .Replace("綠底深綠字", "綠色填滿與深綠色文字").Replace("紅底深紅字", "淺紅色填滿與深紅色文字").Replace("黃底深黃字", "黃色填滿與深黃色文字")
                       .Replace("不然", "否則").Replace("其餘", "否則")
                       .Replace("欄列互換", "調換座標軸").Replace("行列互換", "調換座標軸").Replace("切換行列", "調換座標軸").Replace("切換列與欄", "調換座標軸")
                       .Replace("加總", "總和").Replace("求和", "總和").Replace("加起來", "總和");

            var t = new TaskItem { No = no, Raw = rawText };
            string sh = FindSheetName(orig, book);
            if (!string.IsNullOrEmpty(sh)) t.Data["sheet"] = sh;

            var toks = StrUtil.GetBrackets(orig);
            var hitCols = (book != null && !string.IsNullOrEmpty(sh)) ? book.FindCols(sh, orig) : new List<string>();
            var hitNames = book != null ? book.FindNames(orig) : new List<string>();

            // 題目直接給完整公式，像是 儲存格B10【=SUM(B2:B9)】
            var mDirect = Regex.Match(orig, @"儲(?:存)?格\s*([A-Z]+\d+(?::[A-Z]+\d+)?)[^=]*(?:【(=[^】]+)】|「(=[^」]+)」|\[(=[^\]]+)\])", RegexOptions.IgnoreCase);
            if (mDirect.Success)
            {
                t.Kind = "DIRECT_FORMULA";
                t.Data["range"] = mDirect.Groups[1].Value.ToUpper();
                t.Data["formula"] = (mDirect.Groups[2].Success ? mDirect.Groups[2].Value : (mDirect.Groups[3].Success ? mDirect.Groups[3].Value : mDirect.Groups[4].Value)).Trim();
                t.Desc = $"工作表 [{sh}] {t.Data["range"]} 寫入公式 {t.Data["formula"]}";
                return t;
            }

            // 清除文件屬性與個人資訊
            if (line.Contains("文件摘要") || line.Contains("個人資訊") || line.Contains("私人資訊") || (line.Contains("刪除") && line.Contains("文件屬性")))
            {
                t.Kind = "REMOVE_DOC_INFO";
                t.Desc = "清除活頁簿文件屬性與個人資訊";
                return t;
            }

            // 設定文件屬性
            if (line.Contains("文件屬性") || (line.Contains("屬性") && (line.Contains("主題") || line.Contains("狀態") || line.Contains("標籤") || line.Contains("類別") || line.Contains("作者") || line.Contains("標題"))))
            {
                t.Kind = "SET_DOC_PROP";
                string prop = "Subject";
                if (line.Contains("標題")) prop = "Title";
                else if (line.Contains("主題")) prop = "Subject";
                else if (line.Contains("作者")) prop = "Author";
                else if (line.Contains("標籤") || line.Contains("關鍵字")) prop = "Keywords";
                else if (line.Contains("類別")) prop = "Category";
                else if (line.Contains("狀態")) prop = "Content status";
                else if (line.Contains("公司")) prop = "Company";
                else if (line.Contains("備註") || line.Contains("註解")) prop = "Comments";
                t.Data["prop"] = prop;
                var vm = Regex.Match(orig, @"(?:設定為|設為|改為|為|设为|为)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                t.Data["val"] = vm.Success ? vm.Groups[1].Value.Trim() : (toks.LastOrDefault() ?? "");
                t.Desc = $"設定文件屬性 [{prop}] = [{t.Data["val"]}]";
                return t;
            }

            // 匯出 PDF
            if ((line.Contains("匯出") || line.Contains("另存")) && line.ToUpperInvariant().Contains("PDF"))
            {
                t.Kind = "EXPORT_PDF";
                t.Desc = $"匯出 PDF（工作表=[{(string.IsNullOrEmpty(sh) ? "整本" : sh)}]）";
                return t;
            }

            // 顯示公式
            if (line.Contains("顯示公式"))
            {
                t.Kind = "SHOW_FORMULAS";
                t.Desc = $"工作表 [{sh}] 開啟顯示公式模式";
                return t;
            }

            // 凍結窗格
            if (line.Contains("凍結"))
            {
                t.Kind = "FREEZE_PANES";
                if (line.Contains("取消凍結")) t.Data["mode"] = "unfreeze";
                else if (line.Contains("頂端列") || line.Contains("首列")) { t.Data["mode"] = "rows"; t.Data["rows"] = "1"; }
                else if (line.Contains("首欄")) { t.Data["mode"] = "cols"; t.Data["cols"] = "1"; }
                else
                {
                    var rm = Regex.Match(line, @"第?\s*\d+\s*列(?:到|至|~|-)\s*第?\s*(\d+)\s*列");
                    var sm = Regex.Match(line, @"前\s*(\d+)\s*列");
                    var cm = Regex.Match(orig, @"儲(?:存)?格\s*([A-Z]+\d+)", RegexOptions.IgnoreCase);
                    if (rm.Success) { t.Data["mode"] = "rows"; t.Data["rows"] = rm.Groups[1].Value; }
                    else if (sm.Success) { t.Data["mode"] = "rows"; t.Data["rows"] = sm.Groups[1].Value; }
                    else if (cm.Success) { t.Data["mode"] = "cell"; t.Data["cell"] = cm.Groups[1].Value.ToUpper(); }
                    else { t.Data["mode"] = "rows"; t.Data["rows"] = "1"; }
                }
                t.Desc = $"工作表 [{sh}] 凍結窗格 ({t.Data["mode"]} {StrUtil.GetVal(t.Data, "rows")}{StrUtil.GetVal(t.Data, "cell")})";
                return t;
            }

            // 工作表改名 / 標籤顏色 / 隱藏 / 刪除 / 複製
            if (line.Contains("重新命名") && line.Contains("工作表"))
            {
                t.Kind = "SHEET_RENAME";
                var nm = Regex.Match(orig, @"命名(?:為|为)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                t.Data["newName"] = nm.Success ? nm.Groups[1].Value.Trim() : (toks.LastOrDefault() ?? "");
                t.Desc = $"重新命名工作表 [{sh}] → [{t.Data["newName"]}]";
                return t;
            }
            if ((line.Contains("標籤色彩") || line.Contains("索引標籤")) && (line.Contains("色") || line.Contains("彩")))
            {
                t.Kind = "SHEET_TAB_COLOR";
                var cm = Regex.Match(orig, @"(?:設定為|設為|改為|為|设为|为)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                t.Data["color"] = cm.Success ? cm.Groups[1].Value.Trim() : orig;
                t.Desc = $"工作表 [{sh}] 標籤色彩設為 [{t.Data["color"]}]";
                return t;
            }
            if ((line.Contains("隱藏") || line.Contains("取消隱藏")) && line.Contains("工作表") && !line.Contains("列") && !line.Contains("欄"))
            {
                t.Kind = "SHEET_VISIBILITY";
                t.Data["visible"] = line.Contains("取消隱藏") ? "1" : "0";
                t.Desc = $"{(t.Data["visible"] == "1" ? "取消隱藏" : "隱藏")}工作表 [{sh}]";
                return t;
            }
            if (line.Contains("刪除") && line.Contains("工作表") && !line.Contains("儲") && !line.Contains("表格") && !line.Contains("列") && !line.Contains("欄") && !line.Contains("圖"))
            {
                t.Kind = "SHEET_DELETE";
                t.Desc = $"刪除工作表 [{sh}]";
                return t;
            }
            if (line.Contains("複製") && line.Contains("工作表") && !line.Contains("格式") && !line.Contains("儲") && !line.Contains("範圍"))
            {
                t.Kind = "SHEET_COPY";
                var nm = Regex.Match(orig, @"命名(?:為|为)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                if (nm.Success) t.Data["newName"] = nm.Groups[1].Value.Trim();
                t.Desc = $"複製工作表 [{sh}]";
                return t;
            }

            // 隱藏或顯示列/欄
            if ((line.Contains("隱藏") || line.Contains("取消隱藏")) && (line.Contains("列") || line.Contains("欄")) && !line.Contains("格線"))
            {
                t.Kind = "HIDE_ROWS_COLS";
                t.Data["hide"] = line.Contains("取消隱藏") ? "0" : "1";
                var colRange = Regex.Match(orig, @"([A-Z]+:[A-Z]+)", RegexOptions.IgnoreCase);
                var rowRange = Regex.Match(line, @"第?\s*(\d+)\s*列(?:到|至|~|-)\s*第?\s*(\d+)\s*列");
                var oneRow = Regex.Match(line, @"第\s*(\d+)\s*列");
                var oneCol = Regex.Match(orig, @"(?:欄|列)\s*([A-Z]+)\b");
                if (rowRange.Success) { t.Data["axis"] = "row"; t.Data["span"] = rowRange.Groups[1].Value + ":" + rowRange.Groups[2].Value; }
                else if (oneRow.Success) { t.Data["axis"] = "row"; t.Data["span"] = oneRow.Groups[1].Value + ":" + oneRow.Groups[1].Value; }
                else if (colRange.Success) { t.Data["axis"] = "col"; t.Data["span"] = colRange.Groups[1].Value.ToUpper(); }
                else if (oneCol.Success) { t.Data["axis"] = "col"; t.Data["span"] = oneCol.Groups[1].Value.ToUpper() + ":" + oneCol.Groups[1].Value.ToUpper(); }
                t.Desc = $"工作表 [{sh}] {(t.Data["hide"] == "1" ? "隱藏" : "取消隱藏")} {StrUtil.GetVal(t.Data, "axis")} {StrUtil.GetVal(t.Data, "span")}";
                return t;
            }

            // 列印與頁面設定（不要單純看到「標題列」就搶走，必須跟列印/重複列印有關）
            bool isPrintTitle = (line.Contains("標題列") && (line.Contains("列印") || line.Contains("重複"))) || line.Contains("重複列印");
            if (line.Contains("列印") || line.Contains("頁面") || line.Contains("橫向") || line.Contains("直向") || line.Contains("頁首") || line.Contains("頁尾") || line.Contains("單一頁面") || isPrintTitle)
            {
                t.Kind = "PAGE_SETUP";
                if (line.Contains("橫向")) t.Data["orient"] = "landscape";
                else if (line.Contains("直向")) t.Data["orient"] = "portrait";
                if (line.Contains("列印範圍"))
                {
                    var rm = Regex.Match(orig, @"([A-Z]+\d+:[A-Z]+\d+)", RegexOptions.IgnoreCase);
                    if (rm.Success) t.Data["printArea"] = rm.Groups[1].Value.ToUpper();
                }
                if (isPrintTitle)
                {
                    var rr = Regex.Match(line, @"第?\s*(\d+)\s*列(?:到|至|~|-)\s*第?\s*(\d+)\s*列");
                    var sr = Regex.Match(line, @"第\s*(\d+)\s*列");
                    if (rr.Success) t.Data["titleRows"] = $"${rr.Groups[1].Value}:${rr.Groups[2].Value}";
                    else if (sr.Success) t.Data["titleRows"] = $"${sr.Groups[1].Value}:${sr.Groups[1].Value}";
                }
                if (line.Contains("單一頁面") || line.Contains("1頁寬") || line.Contains("一頁寬"))
                {
                    t.Data["fitWide"] = "1";
                    t.Data["fitTall"] = (line.Contains("所有欄") || line.Contains("寬度")) ? "0" : "1";
                }
                if (line.Contains("列印格線") || (line.Contains("列印") && line.Contains("格線"))) t.Data["printGrid"] = "1";
                if (line.Contains("列印") && (line.Contains("欄名") || (line.Contains("標題") && line.Contains("列號")))) t.Data["printHead"] = "1";
                if (line.Contains("水平置中")) t.Data["centerH"] = "1";
                if (line.Contains("垂直置中")) t.Data["centerV"] = "1";
                if (line.Contains("頁首") || line.Contains("頁尾"))
                {
                    string target = line.Contains("頁首") ? "H" : "F";
                    var hfm = Regex.Matches(orig, @"(左(?:側|邊)?|中(?:央|間)?|右(?:側|邊)?)[^【\(（\[「『]*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                    foreach (Match hm in hfm)
                    {
                        string pos = hm.Groups[1].Value.StartsWith("左") ? "L" : (hm.Groups[1].Value.StartsWith("右") ? "R" : "C");
                        t.Data[target + pos] = hm.Groups[2].Value.Trim();
                    }
                    if (hfm.Count == 0 && toks.Count > 1)
                        t.Data[target + "C"] = toks.Last();
                }
                t.Desc = $"工作表 [{sh}] 頁面與列印設定 ({string.Join(", ", t.Data.Where(kv => kv.Key != "sheet").Select(kv => kv.Key + "=" + kv.Value))})";
                return t;
            }

            // 檢視模式與格線
            if (line.Contains("整頁模式") || line.Contains("分頁預覽") || line.Contains("標準檢視") || (line.Contains("格線") && (line.Contains("隱藏") || line.Contains("顯示"))))
            {
                t.Kind = "WORKSHEET_VIEW";
                if (line.Contains("整頁模式")) t.Data["view"] = "3";
                else if (line.Contains("分頁預覽")) t.Data["view"] = "2";
                else if (line.Contains("標準")) t.Data["view"] = "1";
                if (line.Contains("格線")) t.Data["gridlines"] = line.Contains("隱藏") ? "0" : "1";
                t.Desc = $"工作表 [{sh}] 調整檢視設定";
                return t;
            }

            // 匯入文字 / CSV 檔
            if (line.Contains("匯入") && (line.Contains("文字") || orig.ToLowerInvariant().Contains("txt") || orig.ToLowerInvariant().Contains("csv")))
            {
                t.Kind = "IMPORT_TEXT";
                var cm = Regex.Match(orig, @"儲(?:存)?格\s*([A-Z]+\d+)", RegexOptions.IgnoreCase);
                t.Data["cell"] = cm.Success ? cm.Groups[1].Value.ToUpper() : "A2";
                var fm = Regex.Match(orig, @"(?:匯|导)入\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                t.Data["file"] = fm.Success ? fm.Groups[1].Value.Trim() : (toks.Count > 1 ? toks[1] : "");
                t.Data["hasHeader"] = (line.Contains("標題") || line.Contains("標頭")) ? "1" : "0";
                t.Desc = $"工作表 [{sh}] 從 {t.Data["cell"]} 匯入文字檔 [{t.Data["file"]}] (首列標題={t.Data["hasHeader"]})";
                return t;
            }

            // 插入圖片（吃上方掛載的圖檔）
            if ((line.Contains("插入") || line.Contains("加入") || line.Contains("放入")) &&
                (line.Contains("圖片") || line.Contains("圖檔") || line.Contains("照片") || Regex.IsMatch(orig, @"\.(?:png|jpg|jpeg|bmp)\b", RegexOptions.IgnoreCase)))
            {
                t.Kind = "INSERT_PICTURE";
                var cm = Regex.Match(orig, @"(?:儲(?:存)?格\s*)?([A-Z]+\d+)", RegexOptions.IgnoreCase);
                t.Data["cell"] = cm.Success ? cm.Groups[1].Value.ToUpper() : "A1";
                var fm = Regex.Match(orig, @"[【\(（\[「『]([^】\)）\]」』]+\.(?:png|jpg|jpeg|bmp))[】\)）\]」』]", RegexOptions.IgnoreCase);
                if (!fm.Success) fm = Regex.Match(orig, @"([^\s，,。【\(（\[「『]+\.(?:png|jpg|jpeg|bmp))", RegexOptions.IgnoreCase);
                if (!fm.Success) fm = Regex.Match(orig, @"(?:圖片|圖檔|照片)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                t.Data["file"] = fm.Success ? fm.Groups[1].Value.Trim() : (toks.Count > 1 ? toks.Last() : "");
                t.Desc = $"工作表 [{sh}] 在 {t.Data["cell"]} 插入圖片 [{t.Data["file"]}]";
                return t;
            }

            // 欄寬與列高
            if (line.Contains("欄位寬度") || line.Contains("欄寬") || line.Contains("自動調整欄寬") || (line.Contains("寬度") && Regex.IsMatch(orig, @"[A-Z]+:[A-Z]+", RegexOptions.IgnoreCase)))
            {
                t.Kind = "COLUMN_WIDTH";
                var rm = Regex.Match(orig, @"([A-Z]+:[A-Z]+)", RegexOptions.IgnoreCase);
                var wm = Regex.Match(line, @"(?:設定為|設為|改為|調成|調整為|為|成)\s*(\d+(?:\.\d+)?)");
                t.Data["cols"] = rm.Success ? rm.Groups[1].Value.ToUpper() : "A:Z";
                t.Data["width"] = line.Contains("自動調整") ? "AUTO" : (wm.Success ? wm.Groups[1].Value : "14");
                t.Desc = $"工作表 [{sh}] 設定欄位 {t.Data["cols"]} 寬度 = {t.Data["width"]}";
                return t;
            }
            if (line.Contains("列高") || line.Contains("行高") || line.Contains("自動調整列高"))
            {
                t.Kind = "ROW_HEIGHT";
                var rr = Regex.Match(line, @"第?\s*(\d+)\s*列(?:到|至|~|-)\s*第?\s*(\d+)\s*列");
                var sr = Regex.Match(line, @"第\s*(\d+)\s*列");
                var hm = Regex.Match(line, @"(?:設定為|設為|改為|為)\s*(\d+(?:\.\d+)?)");
                t.Data["rows"] = rr.Success ? $"{rr.Groups[1].Value}:{rr.Groups[2].Value}" : (sr.Success ? $"{sr.Groups[1].Value}:{sr.Groups[1].Value}" : "1:1");
                t.Data["height"] = line.Contains("自動調整") ? "AUTO" : (hm.Success ? hm.Groups[1].Value : "20");
                t.Desc = $"工作表 [{sh}] 設定第 {t.Data["rows"]} 列列高 = {t.Data["height"]}";
                return t;
            }

            // 超連結
            if (line.Contains("超連結"))
            {
                var cm = Regex.Match(orig, @"儲(?:存)?格\s*([A-Z]+\d+(?::[A-Z]+\d+)?)", RegexOptions.IgnoreCase);
                if (line.Contains("移除") || line.Contains("刪除") || line.Contains("取消"))
                {
                    t.Kind = "HYPERLINK_REMOVE";
                    t.Data["range"] = cm.Success ? cm.Groups[1].Value.ToUpper() : "A1";
                    t.Desc = $"工作表 [{sh}] 移除 {t.Data["range"]} 超連結";
                    return t;
                }
                t.Kind = "HYPERLINK";
                t.Data["cell"] = cm.Success ? cm.Groups[1].Value.ToUpper() : "A2";
                var um = Regex.Match(orig, @"(https?://[^】\)）\]」』\s]+|mailto:[^】\)）\]」』\s]+)", RegexOptions.IgnoreCase);
                t.Data["url"] = um.Success ? um.Groups[1].Value.Trim() : "";
                var tm = Regex.Match(orig, @"(?:螢幕|屏幕)提示[^【\(（\[「『]*文字(?:為|为)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                if (!tm.Success) tm = Regex.Match(orig, @"(?:螢幕|屏幕)提示[^【\(（\[「『]*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                t.Data["tip"] = tm.Success ? tm.Groups[1].Value.Trim() : "";
                t.Desc = $"工作表 [{sh}] {t.Data["cell"]} 插入超連結 {t.Data["url"]}";
                return t;
            }

            // 自動換列
            if (line.Contains("自動換列"))
            {
                t.Kind = "WRAP_TEXT";
                var rm = Regex.Match(orig, @"([A-Z]+\d+:[A-Z]+\d+|[A-Z]+\d+)", RegexOptions.IgnoreCase);
                t.Data["range"] = rm.Success ? rm.Groups[1].Value.ToUpper() : (line.Contains("標題列") ? "HEADER" : "A1");
                t.Desc = $"工作表 [{sh}] 範圍 {t.Data["range"]} 啟用自動換列";
                return t;
            }

            // 合併儲存格 / 跨欄置中（避免誤搶文字串接公式）
            if (line.Contains("跨欄置中"))
            {
                t.Kind = "MERGE_CELLS";
                var rm = Regex.Match(orig, @"([A-Z]+\d+:[A-Z]+\d+)", RegexOptions.IgnoreCase);
                t.Data["range"] = rm.Success ? rm.Groups[1].Value.ToUpper() : "A1:G1";
                t.Data["unmerge"] = "0";
                t.Data["center"] = "1";
                t.Desc = $"工作表 [{sh}] {t.Data["range"]} 跨欄置中";
                return t;
            }
            if (line.Contains("合併") && !line.Contains("函數") && !line.Contains("公式") && !line.Contains("地址") &&
                !line.Contains("姓名") && !line.Contains("郵件") && !line.Contains("@") && !line.Contains("文字") &&
                !orig.ToUpperInvariant().Contains("CONCAT") &&
                (Regex.IsMatch(orig, @"[A-Z]+\d+:[A-Z]+\d+", RegexOptions.IgnoreCase) || line.Contains("儲存格") || line.Contains("取消合併")))
            {
                t.Kind = "MERGE_CELLS";
                var rm = Regex.Match(orig, @"([A-Z]+\d+:[A-Z]+\d+)", RegexOptions.IgnoreCase);
                t.Data["range"] = rm.Success ? rm.Groups[1].Value.ToUpper() : "A1:G1";
                t.Data["unmerge"] = line.Contains("取消合併") ? "1" : "0";
                t.Data["center"] = (line.Contains("置中") || line.Contains("居中")) ? "1" : "0";
                t.Desc = $"工作表 [{sh}] {t.Data["range"]} {(t.Data["unmerge"] == "1" ? "取消合併" : "合併儲存格")}";
                return t;
            }

            // 複製格式（標題與副標題，或指定範圍）
            if (line.Contains("複製") && line.Contains("格式") && line.Contains("套用"))
            {
                t.Kind = "COPY_TITLE_FORMAT";
                var ms = Regex.Matches(orig, @"[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*工作表");
                if (ms.Count >= 2)
                {
                    t.Data["srcSheet"] = ms[0].Groups[1].Value.Trim();
                    t.Data["dstSheet"] = ms[1].Groups[1].Value.Trim();
                }
                else if (ms.Count == 1)
                {
                    t.Data["srcSheet"] = ms[0].Groups[1].Value.Trim();
                    t.Data["dstSheet"] = ms[0].Groups[1].Value.Trim();
                }
                var rms = Regex.Matches(orig, @"([A-Z]+\d+:[A-Z]+\d+|[A-Z]+\d+)", RegexOptions.IgnoreCase);
                if (rms.Count >= 2)
                {
                    t.Data["srcRange"] = rms[0].Groups[1].Value.ToUpper();
                    t.Data["dstRange"] = rms[1].Groups[1].Value.ToUpper();
                }
                t.Desc = $"複製 [{StrUtil.GetVal(t.Data, "srcSheet")}] 格式 → [{StrUtil.GetVal(t.Data, "dstSheet")}]";
                return t;
            }

            // 選擇性貼上（值 / 轉置）
            if (line.Contains("複製") && (line.Contains("貼上") || line.Contains("轉置")))
            {
                t.Kind = "PASTE_SPECIAL";
                var ms = Regex.Matches(orig, @"[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*(?:工作表)?");
                var rms = Regex.Matches(orig, @"([A-Z]+\d+:[A-Z]+\d+|[A-Z]+\d+)", RegexOptions.IgnoreCase);
                t.Data["srcSheet"] = sh;
                t.Data["dstSheet"] = ms.Count >= 2 ? ms[ms.Count - 1].Groups[1].Value.Trim() : sh;
                if (rms.Count >= 2)
                {
                    t.Data["srcRange"] = rms[0].Groups[1].Value.ToUpper();
                    t.Data["dstCell"] = rms[1].Groups[1].Value.ToUpper();
                }
                t.Data["valuesOnly"] = (line.Contains("貼上值") || line.Contains("僅值") || line.Contains("數值")) ? "1" : "0";
                t.Data["transpose"] = line.Contains("轉置") ? "1" : "0";
                t.Desc = $"複製 [{t.Data["srcSheet"]}!{StrUtil.GetVal(t.Data, "srcRange")}] 選擇性貼上 → [{t.Data["dstSheet"]}!{StrUtil.GetVal(t.Data, "dstCell")}]";
                return t;
            }

            // 尋找與取代
            if (line.Contains("取代"))
            {
                t.Kind = "FIND_REPLACE";
                var m = Regex.Match(orig, @"將(?:所有)?\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*(?:取代|替換|替换)(?:為|为)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                if (m.Success)
                {
                    t.Data["find"] = m.Groups[1].Value;
                    t.Data["replace"] = m.Groups[2].Value;
                }
                t.Desc = $"工作表 [{sh}] 尋找取代 [{StrUtil.GetVal(t.Data, "find")}] → [{StrUtil.GetVal(t.Data, "replace")}]";
                return t;
            }

            // 清除格式或內容
            if (line.Contains("清除") && (line.Contains("格式") || line.Contains("內容")) && !line.Contains("篩選") && !line.Contains("條件"))
            {
                t.Kind = "CLEAR_RANGE";
                var rm = Regex.Match(orig, @"([A-Z]+\d+:[A-Z]+\d+|[A-Z]+\d+)", RegexOptions.IgnoreCase);
                t.Data["range"] = rm.Success ? rm.Groups[1].Value.ToUpper() : "A1";
                t.Data["kind"] = line.Contains("格式") ? "formats" : "contents";
                t.Desc = $"工作表 [{sh}] 清除 {t.Data["range"]} {(t.Data["kind"] == "formats" ? "格式" : "內容")}";
                return t;
            }

            // 數字格式（避開公式題）
            bool isFormulaTask = line.Contains("函數") || line.Contains("公式") || line.Contains("否則") ||
                                 line.Contains("四捨五入") || orig.ToUpperInvariant().Contains("ROUND");
            if (!isFormulaTask &&
                (line.Contains("數字格式") || line.Contains("貨幣") || line.Contains("會計專用") ||
                 (line.Contains("百分比") && line.Contains("格式")) || line.Contains("小數位數") || line.Contains("千分位")))
            {
                t.Kind = "NUMBER_FORMAT";
                var rm = Regex.Match(orig, @"([A-Z]+\d+:[A-Z]+\d+|[A-Z]+\d+)", RegexOptions.IgnoreCase);
                if (rm.Success) t.Data["range"] = rm.Groups[1].Value.ToUpper();
                else
                {
                    var cm = Regex.Match(orig, @"[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*欄");
                    t.Data["colName"] = cm.Success ? cm.Groups[1].Value.Trim() : (hitCols.FirstOrDefault() ?? "");
                }
                var dm = Regex.Match(line, @"(\d+)\s*位小數|小數(?:點)?第?\s*(\d+)\s*位");
                int dec = dm.Success ? int.Parse(dm.Groups[1].Success ? dm.Groups[1].Value : dm.Groups[2].Value) : 0;
                string z = dec > 0 ? "." + new string('0', dec) : "";
                string fmt = $"#,##0{z}";
                if (line.Contains("貨幣")) fmt = (line.Contains("台幣") || line.Contains("臺幣") || orig.ToUpperInvariant().Contains("NT$")) ? $"\"NT$\"#,##0{z}" : $"$#,##0{z}";
                else if (line.Contains("會計")) fmt = $"_ \"$\"* #,##0{z}_-";
                else if (line.Contains("百分比")) fmt = $"0{z}%";
                t.Data["fmt"] = fmt;
                t.Desc = $"工作表 [{sh}] {StrUtil.GetVal(t.Data, "range")}{StrUtil.GetVal(t.Data, "colName")} 設定數字格式 {fmt}";
                return t;
            }

            // 走勢圖
            if (line.Contains("走勢"))
            {
                t.Kind = "SPARKLINE";
                var rm = Regex.Match(orig, @"([A-Z]+\d+:[A-Z]+\d+)", RegexOptions.IgnoreCase);
                t.Data["target"] = rm.Success ? rm.Groups[1].Value.ToUpper() : "";
                string st = "1";
                if (line.Contains("輸贏") || line.Contains("盈虧")) st = "3";
                else if (line.Contains("直條")) st = "2";
                t.Data["sparkType"] = st;
                if (line.Contains("高點")) t.Data["high"] = "1";
                if (line.Contains("低點")) t.Data["low"] = "1";
                if (line.Contains("標記")) t.Data["markers"] = "1";
                t.Desc = $"工作表 [{sh}] 在 {t.Data["target"]} 插入走勢圖 (type={st})";
                return t;
            }

            // 表格轉回一般範圍
            if ((line.Contains("轉換為一般") || line.Contains("轉換為範圍") || line.Contains("傳統的儲存格範圍")) && line.Contains("表格"))
            {
                t.Kind = "TABLE_UNLIST";
                var tm = Regex.Match(orig, @"將\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*的表格");
                if (tm.Success) t.Data["tableName"] = tm.Groups[1].Value.Trim();
                t.Desc = $"工作表 [{sh}] 將表格轉換為一般儲存格範圍";
                return t;
            }

            // 一般範圍轉為表格
            if (line.Contains("轉換為") && line.Contains("表格"))
            {
                t.Kind = "RANGE_TO_TABLE";
                var rm = Regex.Match(orig, @"([A-Z]+\d+:[A-Z]+\d+)", RegexOptions.IgnoreCase);
                t.Data["range"] = rm.Success ? rm.Groups[1].Value.ToUpper() : "";
                string style = "TableStyleMedium2";
                var sm = Regex.Match(line, @"表格樣式(淺色|中等深淺|深色)\s*(\d+)");
                if (sm.Success)
                {
                    string cat = sm.Groups[1].Value == "淺色" ? "Light" : (sm.Groups[1].Value == "深色" ? "Dark" : "Medium");
                    style = "TableStyle" + cat + sm.Groups[2].Value;
                }
                t.Data["style"] = style;
                t.Desc = $"工作表 [{sh}] 將 {t.Data["range"]} 轉為表格 ({style})";
                return t;
            }

            // 表格重新命名
            if (line.Contains("表格") && line.Contains("命名為"))
            {
                t.Kind = "TABLE_RENAME";
                var nm = Regex.Match(orig, @"命名(?:為|为)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                t.Data["newName"] = nm.Success ? nm.Groups[1].Value.Trim() : (toks.LastOrDefault() ?? "");
                t.Desc = $"工作表 [{sh}] 表格命名為 [{t.Data["newName"]}]";
                return t;
            }

            // 表格樣式選項
            if (line.Contains("表格樣式選項") || line.Contains("每隔一列") || line.Contains("帶狀列") || line.Contains("每隔一欄") || line.Contains("帶狀欄"))
            {
                t.Kind = "TABLE_BANDED";
                t.Data["rows"] = (line.Contains("每隔一列") || line.Contains("帶狀列")) ? "1" : "0";
                t.Data["cols"] = (line.Contains("每隔一欄") || line.Contains("帶狀欄")) ? "1" : "0";
                t.Data["firstCol"] = line.Contains("首欄") ? "1" : "0";
                t.Data["lastCol"] = line.Contains("末欄") ? "1" : "0";
                t.Desc = $"工作表 [{sh}] 修改表格樣式選項 (帶狀列={t.Data["rows"]}, 帶狀欄={t.Data["cols"]})";
                return t;
            }

            // 定義範圍名稱
            if (line.Contains("範圍") && line.Contains("命名為"))
            {
                t.Kind = "DEFINE_NAME";
                var rm = Regex.Match(orig, @"([A-Z]+\d+:[A-Z]+\d+|[A-Z]+\d+)", RegexOptions.IgnoreCase);
                var nm = Regex.Match(orig, @"命名(?:為|为)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                t.Data["range"] = rm.Success ? rm.Groups[1].Value.ToUpper() : "";
                t.Data["name"] = nm.Success ? nm.Groups[1].Value.Trim() : "";
                t.Desc = $"工作表 [{sh}] 定義名稱 [{t.Data["name"]}] = {t.Data["range"]}";
                return t;
            }

            // 移除重複資料
            if (line.Contains("重複") && (line.Contains("移除") || line.Contains("刪除")))
            {
                t.Kind = "REMOVE_DUPLICATES";
                var cm = Regex.Match(orig, @"[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*欄");
                if (cm.Success) t.Data["colName"] = cm.Groups[1].Value.Trim();
                t.Desc = $"工作表 [{sh}] 移除重複資料 (欄位={StrUtil.GetVal(t.Data, "colName", "全部欄")})";
                return t;
            }

            // 刪除含特定字的表格列
            if (line.Contains("表格列刪除") || (line.Contains("含有") && line.Contains("刪除") && line.Contains("表格")))
            {
                t.Kind = "DELETE_TABLE_ROW";
                var km = Regex.Match(orig, @"含有\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                t.Data["keyword"] = km.Success ? km.Groups[1].Value.Trim() : "";
                t.Desc = $"工作表 [{sh}] 僅刪除含 [{t.Data["keyword"]}] 的表格列";
                return t;
            }

            // 刪除儲存格並上移/左移
            if (line.Contains("刪除") && (line.Contains("上移") || line.Contains("左移")))
            {
                t.Kind = "DELETE_CELLS_SHIFT";
                var rm = Regex.Match(orig, @"(?:刪除|删除)[^A-Za-z0-9]*([A-Z]+\d+:[A-Z]+\d+|[A-Z]+\d+)", RegexOptions.IgnoreCase);
                t.Data["range"] = rm.Success ? rm.Groups[1].Value.ToUpper() : "";
                t.Data["dir"] = line.Contains("左移") ? "left" : "up";
                t.Desc = $"工作表 [{sh}] 刪除儲存格 {t.Data["range"]} 並{(t.Data["dir"] == "up" ? "上移" : "左移")}";
                return t;
            }

            // 插入或刪除整列/整欄
            if ((line.Contains("刪除") || line.Contains("插入")) && (Regex.IsMatch(line, @"第\s*\d+\s*列") || Regex.IsMatch(orig, @"欄\s*[A-Z]+")) && !line.Contains("表格列"))
            {
                t.Kind = "ROW_COL_EDIT";
                t.Data["op"] = line.Contains("插入") ? "insert" : "delete";
                var rr = Regex.Match(line, @"第?\s*(\d+)\s*列(?:到|至|~|-)\s*第?\s*(\d+)\s*列");
                var sr = Regex.Match(line, @"第\s*(\d+)\s*列");
                var cr = Regex.Match(orig, @"([A-Z]+:[A-Z]+)", RegexOptions.IgnoreCase);
                if (rr.Success) { t.Data["axis"] = "row"; t.Data["span"] = rr.Groups[1].Value + ":" + rr.Groups[2].Value; }
                else if (sr.Success) { t.Data["axis"] = "row"; t.Data["span"] = sr.Groups[1].Value + ":" + sr.Groups[1].Value; }
                else if (cr.Success) { t.Data["axis"] = "col"; t.Data["span"] = cr.Groups[1].Value.ToUpper(); }
                t.Desc = $"工作表 [{sh}] {(t.Data["op"] == "insert" ? "插入" : "刪除")} {StrUtil.GetVal(t.Data, "axis")} {StrUtil.GetVal(t.Data, "span")}";
                return t;
            }

            // 格式化條件（避開「資料橫條圖形」那種圖表題）
            if (line.Contains("格式化的條件") || line.Contains("條件式格式") || line.Contains("格式化條件") || line.Contains("條件格式") ||
                ((line.Contains("資料橫條") || line.Contains("色階") || line.Contains("圖示集")) && !line.Contains("圖表") && !line.Contains("圖例") && !line.Contains("資料標籤") && !line.Contains("圖形")))
            {
                t.Kind = "CONDITIONAL_FORMAT";
                var rm = Regex.Match(orig, @"([A-Z]+\d+:[A-Z]+\d+)", RegexOptions.IgnoreCase);
                t.Data["range"] = rm.Success ? rm.Groups[1].Value.ToUpper() : "";
                if (line.Contains("清除")) t.Data["kind"] = "clear";
                else if (line.Contains("資料橫條")) t.Data["kind"] = "databar";
                else if (line.Contains("色階")) t.Data["kind"] = "colorscale";
                else if (line.Contains("圖示集")) t.Data["kind"] = "iconset";
                else if (line.Contains("高於平均") || line.Contains("低於平均")) t.Data["kind"] = line.Contains("低於") ? "belowavg" : "aboveavg";
                else if (line.Contains("重複值")) t.Data["kind"] = "duplicate";
                else
                {
                    t.Data["kind"] = "cellIs";
                    t.Data["op"] = GetOp(line, ">");
                    var vm = Regex.Match(line, @"(?:大於|小於|等於|超過|低於|高於|>=|<=|>|<|=)\s*(\d+(?:\.\d+)?%?)");
                    t.Data["val"] = vm.Success ? vm.Groups[1].Value : "0";
                }
                string color = "green";
                if (line.Contains("紅")) color = "red";
                else if (line.Contains("黃")) color = "yellow";
                else if (line.Contains("藍")) color = "blue";
                t.Data["color"] = color;
                t.Desc = $"工作表 [{sh}] {t.Data["range"]} 格式化條件 ({t.Data["kind"]} {StrUtil.GetVal(t.Data, "op")} {StrUtil.GetVal(t.Data, "val")}, {color})";
                return t;
            }

            // 排序
            if (line.Contains("排序"))
            {
                t.Kind = "TABLE_SORT";
                var pmList = Regex.Matches(orig, @"[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*[【\(（\[「『](A到Z|Z到A|最大到最小|最小到最大|遞增|遞減|升序|降序|递增|递减|由小到大|由大到小)[】\)）\]」』]");
                var keys = new List<string>();
                foreach (Match pm in pmList)
                {
                    string col = pm.Groups[1].Value.Trim();
                    string dir = pm.Groups[2].Value.Trim();
                    string d = (dir.Contains("Z到A") || dir.Contains("最大到最小") || dir.Contains("減") || dir.Contains("减") || dir.Contains("降") || dir.Contains("大到小")) ? "DESC" : "ASC";
                    keys.Add(col + "|" + d);
                }
                if (keys.Count == 0 && hitCols.Count > 0)
                {
                    string d = (line.Contains("Z到A") || line.Contains("最大到最小") || line.Contains("遞減") || line.Contains("降序") || line.Contains("由大到小")) ? "DESC" : "ASC";
                    keys.Add(hitCols[0] + "|" + d);
                }
                t.Data["keys"] = string.Join(";", keys);
                t.Desc = $"工作表 [{sh}] 排序: {t.Data["keys"]}";
                return t;
            }

            // 篩選
            if (line.Contains("篩選"))
            {
                t.Kind = "TABLE_FILTER";
                if (line.Contains("清除篩選") || line.Contains("取消篩選"))
                {
                    t.Data["clear"] = "1";
                    t.Desc = $"工作表 [{sh}] 清除篩選";
                }
                else
                {
                    var vm = Regex.Match(orig, @"(?:來自|来自|顯示|显示|為|为|等於|等于)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                    t.Data["value"] = vm.Success ? vm.Groups[1].Value.Trim() : (toks.Count > 1 ? toks[1] : "");
                    t.Desc = $"工作表 [{sh}] 篩選 [{t.Data["value"]}]";
                }
                return t;
            }

            // 表格合計列
            if (line.Contains("合計列") || line.Contains("總計列"))
            {
                t.Kind = "TABLE_TOTALS";
                t.Data["fn"] = line.Contains("平均") ? "avg" : (line.Contains("最大") ? "max" : (line.Contains("最小") ? "min" : (line.Contains("計數") ? "count" : "sum")));
                t.Desc = $"工作表 [{sh}] 啟用表格合計列 ({t.Data["fn"]})";
                return t;
            }

            // 水平對齊與縮排
            if (line.Contains("水平對齊") || line.Contains("縮排"))
            {
                t.Kind = "ALIGN_INDENT";
                var rm = Regex.Match(orig, @"([A-Z]+\d+:[A-Z]+\d+|[A-Z]+\d+)", RegexOptions.IgnoreCase);
                if (rm.Success) t.Data["range"] = rm.Groups[1].Value.ToUpper();
                var cm = Regex.Match(orig, @"每一個\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                if (cm.Success) t.Data["colName"] = cm.Groups[1].Value.Trim();
                else if (!rm.Success) t.Data["colName"] = hitCols.FirstOrDefault() ?? (toks.Count > 1 ? toks[1] : "");
                var im = Regex.Match(line, @"縮排(?:設定為|設為|為)\s*(\d+)");
                t.Data["indent"] = im.Success ? im.Groups[1].Value : "0";
                string align = "left";
                if (line.Contains("向右") || line.Contains("靠右")) align = "right";
                else if (line.Contains("置中") || line.Contains("居中")) align = "center";
                t.Data["align"] = align;
                t.Desc = $"工作表 [{sh}] {StrUtil.GetVal(t.Data, "range")}{StrUtil.GetVal(t.Data, "colName")} {align}對齊並縮排 {t.Data["indent"]}";
                return t;
            }

            // 套用儲存格內建樣式
            if (line.Contains("套用") && line.Contains("樣式") && !line.Contains("圖表") && !line.Contains("表格"))
            {
                t.Kind = "CELL_STYLE";
                var cm = Regex.Match(orig, @"([A-Z]+\d+(?::[A-Z]+\d+)?)", RegexOptions.IgnoreCase);
                t.Data["range"] = cm.Success ? cm.Groups[1].Value.ToUpper() : (line.Contains("標題列") ? "HEADER" : "A1");
                var sm = Regex.Match(orig, @"套用\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*(?:樣式|样式)");
                t.Data["style"] = sm.Success ? sm.Groups[1].Value.Trim() : "標題";
                t.Desc = $"工作表 [{sh}] {t.Data["range"]} 套用儲存格樣式 [{t.Data["style"]}]";
                return t;
            }

            // 替代文字
            if (line.Contains("替代文字"))
            {
                t.Kind = "ALT_TEXT";
                var vm = Regex.Match(orig, @"(?:設定為|設為|改為|為|设为|为)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                t.Data["text"] = vm.Success ? vm.Groups[1].Value.Trim() : (toks.LastOrDefault() ?? "");
                t.Data["target"] = line.Contains("圖表") ? "chart" : "shape";
                t.Desc = $"工作表 [{sh}] 設定替代文字 = [{t.Data["text"]}]";
                return t;
            }

            // 搬移圖表
            if (line.Contains("搬移") && (line.Contains("統計圖") || line.Contains("圖表")))
            {
                t.Kind = "CHART_MOVE";
                var nm = Regex.Match(orig, @"命名(?:為|为)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                t.Data["newSheet"] = nm.Success ? nm.Groups[1].Value.Trim() : (toks.LastOrDefault() ?? "圖表1");
                t.Desc = $"工作表 [{sh}] 搬移圖表至新圖表工作表 [{t.Data["newSheet"]}]";
                return t;
            }

            // 變更圖表類型
            if (line.Contains("圖表類型") && (line.Contains("變更") || line.Contains("修改") || line.Contains("改為")))
            {
                t.Kind = "CHART_CHANGE_TYPE";
                t.Data["chartType"] = GetChartType(line);
                t.Desc = $"工作表 [{sh}] 變更圖表類型 ({t.Data["chartType"]})";
                return t;
            }

            // 圖表座標軸標題
            if (line.Contains("座標軸標題"))
            {
                t.Kind = "CHART_AXIS_TITLES";
                var vm = Regex.Match(orig, @"垂直(?:座|坐)(?:標|标)(?:軸|轴)[^【\(（\[「『]*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                var hm = Regex.Match(orig, @"水平[^【\(（\[「『]*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                if (vm.Success) t.Data["vTitle"] = vm.Groups[1].Value.Trim();
                if (hm.Success) t.Data["hTitle"] = hm.Groups[1].Value.Trim();
                t.Desc = $"工作表 [{sh}] 設定座標軸標題 垂直=[{StrUtil.GetVal(t.Data, "vTitle")}] 水平=[{StrUtil.GetVal(t.Data, "hTitle")}]";
                return t;
            }

            // 建立新圖表
            if (line.Contains("建立") && line.Contains("圖表"))
            {
                t.Kind = "CHART_CREATE";
                t.Data["chartType"] = GetChartType(line);
                var sm = Regex.Match(orig, @"(?:顯示|显示)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*(?:及|與|和|与)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                if (sm.Success)
                {
                    t.Data["col1"] = sm.Groups[1].Value.Trim();
                    t.Data["col2"] = sm.Groups[2].Value.Trim();
                }
                else if (hitCols.Count >= 2)
                {
                    t.Data["col1"] = hitCols[0];
                    t.Data["col2"] = hitCols[1];
                }
                var rm = Regex.Match(orig, @"([A-Z]+\d+:[A-Z]+\d+)", RegexOptions.IgnoreCase);
                if (rm.Success) t.Data["range"] = rm.Groups[1].Value.ToUpper();
                t.Desc = $"工作表 [{sh}] 建立圖表 (type={t.Data["chartType"]}, {StrUtil.GetVal(t.Data, "col1")}+{StrUtil.GetVal(t.Data, "col2")}{StrUtil.GetVal(t.Data, "range")})";
                return t;
            }

            // 圖表樣式與調色盤
            if (line.Contains("圖表樣式") || line.Contains("調色盤"))
            {
                t.Kind = "CHART_STYLE_COLOR";
                var sm = Regex.Match(line, @"樣式\s*(\d+)");
                if (sm.Success) t.Data["styleNum"] = sm.Groups[1].Value;
                var cm = Regex.Match(line, @"(單色|彩色)[^0-9]*調色盤\s*(\d+)");
                if (cm.Success)
                {
                    t.Data["paletteKind"] = cm.Groups[1].Value;
                    t.Data["paletteNum"] = cm.Groups[2].Value;
                }
                t.Desc = $"工作表 [{sh}] 修改圖表樣式={StrUtil.GetVal(t.Data, "styleNum")}, 調色盤={StrUtil.GetVal(t.Data, "paletteKind")}{StrUtil.GetVal(t.Data, "paletteNum")}";
                return t;
            }

            // 圖表行列切換
            if (line.Contains("調換") && (line.Contains("座落軸") || line.Contains("座標軸") || line.Contains("列與欄") || line.Contains("行列")))
            {
                t.Kind = "CHART_SWITCH_RC";
                t.Desc = $"圖表 [{sh}] 切換列與欄資料";
                return t;
            }

            // 圖表快速版面配置
            if (line.Contains("圖表版面") || line.Contains("版面配置"))
            {
                t.Kind = "CHART_LAYOUT";
                var lm = Regex.Match(line, @"版面配置\s*(\d+)");
                t.Data["layout"] = lm.Success ? lm.Groups[1].Value : "4";
                t.Desc = $"工作表 [{sh}] 套用圖表版面配置 {t.Data["layout"]}";
                return t;
            }

            // 擴展圖表範圍
            if (line.Contains("擴展") && line.Contains("圖表"))
            {
                t.Kind = "CHART_EXPAND";
                var im = Regex.Match(orig, @"包括\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                t.Data["includeCol"] = im.Success ? im.Groups[1].Value.Trim() : (hitCols.FirstOrDefault() ?? (toks.Count > 1 ? toks[1] : ""));
                t.Desc = $"工作表 [{sh}] 擴展圖表範圍包含 [{t.Data["includeCol"]}]";
                return t;
            }

            // 圖表元素（圖例、標題、資料標籤）
            if (line.Contains("圖例") || line.Contains("資料標籤") || line.Contains("圖表標題"))
            {
                t.Kind = "CHART_ELEMENTS";
                t.Data["delLegend"] = (line.Contains("刪除") && line.Contains("圖例")) ? "1" : "0";
                if (!line.Contains("刪除") && line.Contains("圖例"))
                {
                    if (line.Contains("上方") || line.Contains("頂部")) t.Data["legendPos"] = "top";
                    else if (line.Contains("下方") || line.Contains("底部")) t.Data["legendPos"] = "bottom";
                    else if (line.Contains("左")) t.Data["legendPos"] = "left";
                    else if (line.Contains("右")) t.Data["legendPos"] = "right";
                }
                if (line.Contains("圖表標題"))
                {
                    t.Data["titlePos"] = (line.Contains("繪圖區內") || line.Contains("覆蓋")) ? "overlay" : "above";
                    var ct = Regex.Match(orig, @"標題(?:設定為|設為|改為|為|显示为|顯示為)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                    if (ct.Success) t.Data["titleText"] = ct.Groups[1].Value.Trim();
                }
                if (line.Contains("資料標籤"))
                {
                    t.Data["dataLabels"] = "1";
                    t.Data["dlPos"] = (line.Contains("右側") || line.Contains("外側")) ? "outEnd" : (line.Contains("內側") ? "inEnd" : (line.Contains("置中") ? "ctr" : "outEnd"));
                    t.Data["dlPct"] = (line.Contains("圓餅") || line.Contains("圓形")) && line.Contains("百分比") ? "1" : "0";
                }
                t.Desc = $"圖表 [{sh}] 調整圖表元素 (刪圖例={t.Data["delLegend"]}, 標題={StrUtil.GetVal(t.Data, "titlePos")}, 標籤={StrUtil.GetVal(t.Data, "dataLabels")})";
                return t;
            }

            // COUNTIF / SUMIF / AVERAGEIF（數值跟文字條件都支援）
            string up = orig.ToUpperInvariant();
            if (up.Contains("COUNTIF") || up.Contains("SUMIF") || up.Contains("AVERAGEIF"))
            {
                t.Kind = "FORMULA_COND_AGG";
                t.Data["fn"] = up.Contains("SUMIF") ? "SUMIF" : (up.Contains("AVERAGEIF") ? "AVERAGEIF" : "COUNTIF");
                var cm = Regex.Match(orig, @"(?:儲(?:存)?格\s*)?([A-Z]+\d+)", RegexOptions.IgnoreCase);
                if (cm.Success) t.Data["cell"] = cm.Groups[1].Value.ToUpper();

                string op = GetOp(line, "=");
                t.Data["op"] = op;

                var vmNum = Regex.Match(line, @"(?:大於或等於|等於或大於|大於等於|小於或等於|等於或小於|小於等於|不等於|大於|小於|等於|超過|低於|高於|>=|<=|<>|>|<|=)\s*(\d+(?:\.\d+)?%?)");
                string textCrit = null;
                if (vmNum.Success)
                {
                    t.Data["crit"] = op + vmNum.Groups[1].Value;
                }
                else
                {
                    var vmTxt = Regex.Match(orig, @"(?:不等於|等於|等于|為|为|是|=|<>)\s*[【\(（\[「『""“]([^】\)）\]」』""”]+)[】\)）\]」』""”]");
                    if (vmTxt.Success)
                    {
                        textCrit = vmTxt.Groups[1].Value.Trim();
                        t.Data["crit"] = op == "=" ? textCrit : op + textCrit;
                    }
                }

                var cols = toks.Where(s => s != sh && s != textCrit && !s.ToUpperInvariant().Contains("IF")).ToList();
                if (cols.Count == 0 && hitCols.Count > 0) cols = hitCols;
                if (cols.Count >= 1) t.Data["critCol"] = cols[0];
                if (cols.Count >= 2) t.Data["sumCol"] = cols[1];
                else if (cols.Count == 1) t.Data["sumCol"] = cols[0];

                t.Desc = $"工作表 [{sh}] {StrUtil.GetVal(t.Data, "cell")} = {t.Data["fn"]}([{StrUtil.GetVal(t.Data, "critCol")}], \"{StrUtil.GetVal(t.Data, "crit")}\")";
                return t;
            }

            // VLOOKUP
            if (up.Contains("VLOOKUP"))
            {
                t.Kind = "FORMULA_VLOOKUP";
                var tm = Regex.Match(orig, @"在\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*欄");
                t.Data["targetCol"] = tm.Success ? tm.Groups[1].Value.Trim() : (hitCols.Count >= 1 ? hitCols[0] : "");
                var km = Regex.Match(orig, @"以\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                t.Data["keyCol"] = km.Success ? km.Groups[1].Value.Trim() : (hitCols.Count >= 2 ? hitCols[1] : "");
                var ls = Regex.Match(orig, @"對照\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*工作表\s*([A-Z]+\d+:[A-Z]+\d+)", RegexOptions.IgnoreCase);
                if (ls.Success)
                {
                    t.Data["lookupSheet"] = ls.Groups[1].Value.Trim();
                    t.Data["lookupRange"] = ls.Groups[2].Value.ToUpper();
                }
                var ci = Regex.Match(line, @"第\s*(\d+)\s*欄");
                t.Data["colIdx"] = ci.Success ? ci.Groups[1].Value : "2";
                t.Data["exact"] = line.Contains("近似") ? "TRUE" : "FALSE";
                t.Desc = $"工作表 [{sh}] 欄位 [{t.Data["targetCol"]}] = VLOOKUP([{t.Data["keyCol"]}], {StrUtil.GetVal(t.Data, "lookupSheet")}!{StrUtil.GetVal(t.Data, "lookupRange")}, {t.Data["colIdx"]}, {t.Data["exact"]})";
                return t;
            }

            // RANK.EQ
            if (up.Contains("RANK") || (line.Contains("排名") && (line.Contains("函數") || line.Contains("公式"))))
            {
                t.Kind = "FORMULA_RANK";
                var tm = Regex.Match(orig, @"在\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*欄");
                t.Data["targetCol"] = tm.Success ? tm.Groups[1].Value.Trim() : (hitCols.FirstOrDefault(c => c.Contains("名")) ?? "排名");
                var sm = Regex.Match(orig, @"(?:對|对)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                t.Data["srcCol"] = sm.Success ? sm.Groups[1].Value.Trim() : (hitCols.FirstOrDefault(c => c != t.Data["targetCol"]) ?? "");
                t.Data["order"] = (line.Contains("由低到高") || line.Contains("遞增")) ? "1" : "0";
                t.Desc = $"工作表 [{sh}] 欄位 [{t.Data["targetCol"]}] = RANK.EQ([{t.Data["srcCol"]}])";
                return t;
            }

            // ROUND / ROUNDUP / ROUNDDOWN
            if (up.Contains("ROUND") || line.Contains("四捨五入"))
            {
                t.Kind = "FORMULA_ROUND";
                var tm = Regex.Match(orig, @"(?:將|在|把)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*欄");
                t.Data["targetCol"] = tm.Success ? tm.Groups[1].Value.Trim() : (hitCols.FirstOrDefault() ?? "");
                var dm = Regex.Match(line, @"第?\s*(\d+)\s*位");
                t.Data["digits"] = dm.Success ? dm.Groups[1].Value : "0";
                t.Data["fn"] = up.Contains("ROUNDUP") ? "ROUNDUP" : (up.Contains("ROUNDDOWN") ? "ROUNDDOWN" : "ROUND");
                t.Desc = $"工作表 [{sh}] 欄位 [{t.Data["targetCol"]}] 公式外包 {t.Data["fn"]}(..., {t.Data["digits"]})";
                return t;
            }

            // LEFT / RIGHT / MID / LEN
            if (Regex.IsMatch(orig, @"\b(LEFT|RIGHT|MID|LEN)\b", RegexOptions.IgnoreCase) || line.Contains("擷取"))
            {
                t.Kind = "FORMULA_TEXT_EXTRACT";
                string fn = up.Contains("RIGHT") || line.Contains("後") ? "RIGHT" : (up.Contains("MID") ? "MID" : (up.Contains("LEN") ? "LEN" : "LEFT"));
                t.Data["fn"] = fn;
                var tm = Regex.Match(orig, @"在\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*欄");
                t.Data["targetCol"] = tm.Success ? tm.Groups[1].Value.Trim() : (hitCols.Count >= 1 ? hitCols[0] : "");
                var sm = Regex.Match(orig, @"(?:擷取|提取|從|从)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                t.Data["srcCol"] = sm.Success ? sm.Groups[1].Value.Trim() : (hitCols.Count >= 2 ? hitCols[1] : "");
                var nm = Regex.Match(line, @"(?:前|後|共)?\s*(\d+)\s*個字");
                t.Data["len"] = nm.Success ? nm.Groups[1].Value : "2";
                var stm = Regex.Match(line, @"第\s*(\d+)\s*個字");
                t.Data["start"] = stm.Success ? stm.Groups[1].Value : "1";
                t.Desc = $"工作表 [{sh}] 欄位 [{t.Data["targetCol"]}] = {fn}([{t.Data["srcCol"]}], {t.Data["len"]})";
                return t;
            }

            // TODAY / NOW
            if (up.Contains("TODAY") || up.Contains("NOW") || line.Contains("目前日期") || line.Contains("當前日期"))
            {
                t.Kind = "FORMULA_DATE_NOW";
                var cm = Regex.Match(orig, @"(?:儲(?:存)?格\s*)?([A-Z]+\d+)", RegexOptions.IgnoreCase);
                t.Data["cell"] = cm.Success ? cm.Groups[1].Value.ToUpper() : "A1";
                t.Data["fn"] = (up.Contains("NOW") || line.Contains("時間")) ? "NOW" : "TODAY";
                t.Desc = $"工作表 [{sh}] {t.Data["cell"]} = {t.Data["fn"]}()";
                return t;
            }

            // SUM 範圍名稱加總
            if (line.Contains("總和") && (line.Contains("範圍名稱") || line.Contains("定義") || hitNames.Count >= 2))
            {
                t.Kind = "FORMULA_SUM_NAMES";
                var cm = Regex.Match(orig, @"(?:儲(?:存)?格\s*)?([A-Z]+\d+)", RegexOptions.IgnoreCase);
                t.Data["cell"] = cm.Success ? cm.Groups[1].Value.ToUpper() : "B32";
                var nmSec = Regex.Match(orig, @"(?:對|对)名(?:為|为)(.+?)的(?:範圍|范围)");
                var nList = nmSec.Success ? StrUtil.GetBrackets(nmSec.Groups[1].Value) : (hitNames.Count > 0 ? hitNames : toks.Skip(1).ToList());
                t.Data["names"] = string.Join(",", nList);
                t.Desc = $"工作表 [{sh}] {t.Data["cell"]} = SUM({t.Data["names"]})";
                return t;
            }

            // MAX / MIN / AVERAGE / COUNT / COUNTA
            if (line.Contains("最大") || line.Contains("最高") || line.Contains("最小") || line.Contains("最低") || line.Contains("平均") || up.Contains("COUNTA") || (up.Contains("COUNT(") && !up.Contains("BLANK")))
            {
                if (line.Contains("函數") || line.Contains("公式") || Regex.IsMatch(orig, @"\b[A-Z]+\d+\b"))
                {
                    t.Kind = "FORMULA_AGG";
                    var cm = Regex.Match(orig, @"(?:儲(?:存)?格\s*)?([A-Z]+\d+)", RegexOptions.IgnoreCase);
                    t.Data["cell"] = cm.Success ? cm.Groups[1].Value.ToUpper() : "";
                    string fn = "MAX";
                    if (up.Contains("COUNTA")) fn = "COUNTA";
                    else if (up.Contains("COUNT")) fn = "COUNT";
                    else if (line.Contains("最小") || line.Contains("最低")) fn = "MIN";
                    else if (line.Contains("平均")) fn = "AVERAGE";
                    t.Data["func"] = fn;
                    var colm = Regex.Match(orig, @"(?:顯示|計算|統計|显示|计算|统计)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*欄");
                    t.Data["colName"] = colm.Success ? colm.Groups[1].Value.Trim() : (hitCols.FirstOrDefault() ?? (toks.Count > 1 ? toks[1] : ""));
                    t.Desc = $"工作表 [{sh}] {t.Data["cell"]} = {fn}([{t.Data["colName"]}])";
                    return t;
                }
            }

            // COUNTBLANK
            if (line.Contains("沒有任何人") || line.Contains("無人") || line.Contains("未能售出") || line.Contains("無單") || line.Contains("無交易") || line.Contains("空白"))
            {
                t.Kind = "FORMULA_COUNTBLANK";
                var cm = Regex.Match(orig, @"(?:儲(?:存)?格\s*)?([A-Z]+\d+)", RegexOptions.IgnoreCase);
                if (cm.Success) t.Data["cell"] = cm.Groups[1].Value.ToUpper();
                var colm = Regex.Match(orig, @"[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*欄");
                if (colm.Success) t.Data["targetCol"] = colm.Groups[1].Value.Trim();
                else if (!cm.Success && hitCols.Count > 0) t.Data["targetCol"] = hitCols.FirstOrDefault(c => c.Contains("無")) ?? hitCols[0];
                var qm = Regex.Match(orig, @"(?:統計|统计)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                if (qm.Success) t.Data["srcCol"] = qm.Groups[1].Value.Trim();
                else if (cm.Success && hitCols.Count > 0) t.Data["srcCol"] = hitCols[0];
                t.Desc = $"工作表 [{sh}] COUNTBLANK ({StrUtil.GetVal(t.Data, "cell")}{StrUtil.GetVal(t.Data, "targetCol")})";
                return t;
            }

            // 欄位 * 名稱 或 欄位 * 絕對儲存格
            if (line.Contains("相乘") || line.Contains("乘積") || line.Contains("乘以"))
            {
                t.Kind = "FORMULA_MULTIPLY";
                var tgtM = Regex.Match(orig, @"(?:在|定的)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*欄");
                var srcM = Regex.Match(orig, @"(?:將|計算|计算|把)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*欄");
                t.Data["targetCol"] = tgtM.Success ? tgtM.Groups[1].Value.Trim() : (hitCols.Count >= 1 ? hitCols[0] : "");
                t.Data["srcCol"] = srcM.Success ? srcM.Groups[1].Value.Trim() : (hitCols.Count >= 2 ? hitCols[1] : "");
                var dnM = Regex.Match(orig, @"名(?:為|为)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                if (dnM.Success) t.Data["mulName"] = dnM.Groups[1].Value.Trim();
                else if (hitNames.Count > 0) t.Data["mulName"] = hitNames[0];
                var cellM = Regex.Match(orig, @"(?:儲(?:存)?格\s*)?([A-Z]+\d+)", RegexOptions.IgnoreCase);
                if (!t.Data.ContainsKey("mulName") && cellM.Success) t.Data["mulCell"] = cellM.Groups[1].Value.ToUpper();
                t.Desc = $"工作表 [{sh}] 欄位 [{t.Data["targetCol"]}] = [{t.Data["srcCol"]}] * {(t.Data.ContainsKey("mulName") ? t.Data["mulName"] : "$" + StrUtil.GetVal(t.Data, "mulCell"))}";
                return t;
            }

            // CONCATENATE 合併文字
            if ((line.Contains("合併") || up.Contains("CONCAT")) && (line.Contains("函數") || line.Contains("公式") || line.Contains("郵件") || line.Contains("@") || line.Contains("文字") || up.Contains("CONCAT")))
            {
                t.Kind = "FORMULA_CONCAT";
                var tm = Regex.Match(orig, @"在\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*欄");
                t.Data["targetCol"] = tm.Success ? tm.Groups[1].Value.Trim() : (hitCols.Count >= 1 ? hitCols[0] : "");
                var pm = Regex.Match(orig, @"(?:將|将|把)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*(?:和|與|及|与)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                if (pm.Success)
                {
                    t.Data["part1"] = pm.Groups[1].Value.Trim();
                    t.Data["part2"] = pm.Groups[2].Value.Trim();
                }
                else
                {
                    var dom = Regex.Match(orig, @"(@[A-Za-z0-9\.\-]+)");
                    if (hitCols.Count >= 2) t.Data["part1"] = hitCols[1];
                    if (dom.Success) t.Data["part2"] = dom.Groups[1].Value;
                }
                t.Desc = $"工作表 [{sh}] 欄位 [{t.Data["targetCol"]}] = CONCATENATE([{StrUtil.GetVal(t.Data, "part1")}], \"{StrUtil.GetVal(t.Data, "part2")}\")";
                return t;
            }

            // IF 條件公式（支援數值或文字條件，也可以沒括號）
            if (line.Contains("否則") && (line.Contains("顯示") || line.Contains("函數") || line.Contains("給") || line.Contains("設為") || line.Contains("則")))
            {
                t.Kind = "FORMULA_IF";
                var tm = Regex.Match(orig, @"在\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*欄");
                var cm = Regex.Match(orig, @"使其在\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]");
                if (tm.Success && cm.Success)
                {
                    t.Data["targetCol"] = tm.Groups[1].Value.Trim();
                    t.Data["condCol"] = cm.Groups[1].Value.Trim();
                }
                else if (hitCols.Count >= 2)
                {
                    var opM = Regex.Match(line, @"(>=|<=|<>|>|<|=|大於|小於|低於|高於|等於|超過|未達|滿|以上|以下|為|是)");
                    if (opM.Success)
                    {
                        int opPos = opM.Index;
                        string c0 = hitCols[0], c1 = hitCols[1];
                        int p0 = StrUtil.CleanKey(orig).IndexOf(StrUtil.CleanKey(c0), StringComparison.Ordinal);
                        int p1 = StrUtil.CleanKey(orig).IndexOf(StrUtil.CleanKey(c1), StringComparison.Ordinal);
                        bool c0Cond = Math.Abs(p0 - opPos) < Math.Abs(p1 - opPos);
                        t.Data["condCol"] = c0Cond ? c0 : c1;
                        t.Data["targetCol"] = c0Cond ? c1 : c0;
                    }
                    else
                    {
                        t.Data["targetCol"] = hitCols[0];
                        t.Data["condCol"] = hitCols[1];
                    }
                }
                else
                {
                    t.Data["targetCol"] = tm.Success ? tm.Groups[1].Value.Trim() : (hitCols.FirstOrDefault() ?? "");
                    t.Data["condCol"] = cm.Success ? cm.Groups[1].Value.Trim() : "";
                }

                t.Data["op"] = GetOp(line, "<");
                var vmNum = Regex.Match(orig, @"(?:>=|<=|<>|>|<|=|大於|大于|小於|小于|低於|低于|高於|高于|等於|等于|超過|超过|未達|未达|滿|满|至少)\s*(\d+(?:\.\d+)?%?)");
                string rest = orig;
                if (vmNum.Success)
                {
                    t.Data["threshold"] = vmNum.Groups[1].Value;
                    rest = orig.Substring(vmNum.Index + vmNum.Length);
                }
                else
                {
                    var vmTxt = Regex.Match(orig, @"(?:不等於|等於|等于|為|为|是|=|<>)\s*[【\(（\[「『""“]([^】\)）\]」』""”]+)[】\)）\]」』""”]");
                    if (vmTxt.Success)
                    {
                        t.Data["threshold"] = vmTxt.Groups[1].Value.Trim();
                        t.Data["isTextCond"] = "1";
                        rest = orig.Substring(vmTxt.Index + vmTxt.Length);
                    }
                    else
                    {
                        t.Data["threshold"] = "0";
                    }
                }

                var tValM = Regex.Match(rest, @"(?:時|时)?(?:顯示|显示|給|给|設為|设为|為|为|則|则)?\s*[【\(（\[「『""“]([^】\)）\]」』""”]+)[】\)）\]」』""”]");
                if (!tValM.Success)
                    tValM = Regex.Match(rest, @"(?:時|时)?(?:顯示|显示|給|给|設為|设为|為|为|則|则)\s*([^】\)）\]」』，,。否則不然其餘\s]+)");
                t.Data["trueVal"] = tValM.Success ? tValM.Groups[1].Value.Trim() : "";

                if (line.Contains("不顯示任何") || line.Contains("留空") || line.Contains("空白"))
                    t.Data["falseVal"] = "";
                else
                {
                    var fValM = Regex.Match(rest, @"(?:否則|否则|不然|其餘|其余)[^【\(（\[「『""“0-9A-Za-z\u4e00-\u9fff]*(?:顯示|显示|給|给|設為|设为)?\s*[【\(（\[「『""“]?([^】\)）\]」』""”，,。\s]+)[】\)）\]」』""”]?");
                    t.Data["falseVal"] = fValM.Success ? fValM.Groups[1].Value.Trim() : "";
                }
                t.Desc = $"工作表 [{sh}] 欄位 [{t.Data["targetCol"]}] = IF([{t.Data["condCol"]}]{t.Data["op"]}{t.Data["threshold"]}, {t.Data["trueVal"]}, {t.Data["falseVal"]})";
                return t;
            }

            // UPPER / LOWER / PROPER
            if (line.Contains("大寫字母") || line.Contains("小寫字母") || line.Contains("首字大寫") || line.Contains("轉大寫") || line.Contains("轉小寫") || up.Contains("PROPER"))
            {
                t.Kind = "FORMULA_CASE";
                var cm = Regex.Match(orig, @"(?:修改|在|把|將)\s*[【\(（\[「『]([^】\)）\]」』]+)[】\)）\]」』]\s*欄");
                t.Data["targetCol"] = cm.Success ? cm.Groups[1].Value.Trim() : (hitCols.FirstOrDefault() ?? (toks.Count > 1 ? toks[1] : ""));
                t.Data["fn"] = line.Contains("首字大寫") || up.Contains("PROPER") ? "PROPER" : (line.Contains("小寫") ? "LOWER" : "UPPER");
                t.Desc = $"工作表 [{sh}] 欄位 [{t.Data["targetCol"]}] 公式外包 {t.Data["fn"]}(...)";
                return t;
            }

            t.Kind = "UNKNOWN";
            t.Desc = "無法自動識別（可到「範本庫」挑標準句式補做）";
            return t;
        }

        private static string GetChartType(string line)
        {
            if (line.Contains("立體") && line.Contains("直條")) return "54";
            if (line.Contains("堆疊") && line.Contains("直條")) return "52";
            if (line.Contains("直條")) return "51";
            if (line.Contains("立體") && line.Contains("橫條")) return "60";
            if (line.Contains("堆疊") && line.Contains("橫條")) return "58";
            if (line.Contains("橫條")) return "57";
            if (line.Contains("立體") && (line.Contains("圓形") || line.Contains("圓餅"))) return "-4102";
            if (line.Contains("圓形") || line.Contains("圓餅")) return "5";
            if (line.Contains("圓環")) return "-4120";
            if (line.Contains("折線")) return "4";
            if (line.Contains("面積")) return "1";
            if (line.Contains("散佈") || line.Contains("散點")) return "-4169";
            return "54";
        }
    }
}
