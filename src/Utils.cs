using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace MosExcelTools
{
    public class RunConfig
    {
        public bool Overwrite = false;
        public bool MakeBackup = true;
        public bool UsePQ = true;
        public bool FixTypos = true;
        public string OutPath = null;
        public string ForceTxtFile = null;
        public List<string> ExtraFiles = new List<string>();
    }

    public class TaskItem
    {
        public int No;
        public string Raw;
        public string Kind;
        public string Desc;
        public Dictionary<string, string> Data = new Dictionary<string, string>();
    }

    public class RunResult
    {
        public bool Ok;
        public string OutFile;
        public long CostMs;
        public int Total;
        public int Done;
        public List<string> Logs = new List<string>();
        public List<string> ErrCells = new List<string>();
    }

    public class TplItem
    {
        public string Name;
        public string Text;
        public TplItem(string name, string text)
        {
            Name = name;
            Text = text;
        }
    }

    public static class StrUtil
    {
        // 直接叫 Windows 內建 API 做簡轉繁，不用裝第三方套件
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
        private static extern int LCMapString(int locale, int flags, string src, int srcLen, StringBuilder dst, int dstLen);

        private const int MAP_TRAD = 0x04000000;

        public static string GetVal(Dictionary<string, string> d, string k, string def = "")
        {
            if (d == null) return def;
            string v;
            return d.TryGetValue(k, out v) ? v : def;
        }

        public static string ToTrad(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            var sb = new StringBuilder(s.Length + 4);
            int n = LCMapString(0x0804, MAP_TRAD, s, s.Length, sb, s.Length + 4);
            if (n <= 0) n = LCMapString(0x0404, MAP_TRAD, s, s.Length, sb, s.Length + 4);
            string res = n > 0 ? sb.ToString(0, n) : s;

            // 大陸跟港澳台 Excel 譯名不太一樣，統一轉成繁體版叫法
            res = res.Replace("單元格", "儲存格")
                     .Replace("工作簿", "活頁簿")
                     .Replace("柱形圖", "直條圖")
                     .Replace("條形圖", "橫條圖")
                     .Replace("餅圖", "圓形圖")
                     .Replace("頁眉", "頁首")
                     .Replace("頁腳", "頁尾")
                     .Replace("打印", "列印")
                     .Replace("查找", "尋找")
                     .Replace("替換", "取代")
                     .Replace("自動換行", "自動換列")
                     .Replace("數據", "資料")
                     .Replace("標籤頁", "工作表")
                     .Replace("網格線", "格線");
            return res;
        }

        public static string CleanKey(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            s = ToTrad(s.Trim());
            // MOS3 的「一Ο五年」裡面那個 Ο 是希臘字母不是數字 0，這裡統一處理
            s = s.Replace('\u039F', '0').Replace('\u03BF', '0').Replace('\u3007', '0').Replace('０', '0');
            s = s.Replace(" ", "").Replace("\t", "").Replace("\u3000", "");
            return s;
        }

        public static List<string> GetBrackets(string line)
        {
            var list = new List<string>();
            if (string.IsNullOrEmpty(line)) return list;
            var ms = Regex.Matches(line, @"[【\(（\[「『""“]([^】\)）\]」』""”]+)[】\)）\]」』""”]");
            foreach (Match m in ms)
            {
                string v = m.Groups[1].Value.Trim();
                if (!string.IsNullOrEmpty(v)) list.Add(v);
            }
            return list;
        }

        public static int CalcScore(string a, string b)
        {
            string na = CleanKey(a);
            string nb = CleanKey(b);
            if (na == nb) return 1000;
            if (na.Length == 0 || nb.Length == 0) return 0;
            if (nb.Contains(na) || na.Contains(nb)) return 800 - Math.Abs(na.Length - nb.Length) * 10;

            var cnt = new Dictionary<char, int>();
            foreach (char c in na)
                cnt[c] = cnt.ContainsKey(c) ? cnt[c] + 1 : 1;

            int same = 0;
            foreach (char c in nb)
            {
                if (cnt.ContainsKey(c) && cnt[c] > 0)
                {
                    same++;
                    cnt[c]--;
                }
            }
            double ratio = (2.0 * same) / (na.Length + nb.Length);
            return (int)(ratio * 700);
        }

        public static string BestMatch(string target, IEnumerable<string> pool, int minScore = 400)
        {
            if (string.IsNullOrWhiteSpace(target) || pool == null) return null;
            string best = null;
            int bestScore = -1;
            foreach (var item in pool)
            {
                int sc = CalcScore(target, item);
                if (sc > bestScore)
                {
                    bestScore = sc;
                    best = item;
                }
            }
            return bestScore >= minScore ? best : null;
        }

        public static string ColToLetter(int col)
        {
            string s = "";
            while (col > 0)
            {
                int rem = (col - 1) % 26;
                s = (char)('A' + rem) + s;
                col = (col - 1) / 26;
            }
            return s;
        }

        public static int LetterToCol(string col)
        {
            int n = 0;
            foreach (char c in (col ?? "").ToUpperInvariant())
                if (c >= 'A' && c <= 'Z') n = n * 26 + (c - 'A' + 1);
            return n;
        }

        public static int ParseColor(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return 0;
            string s = ToTrad(raw);
            // Excel COM 顏色是 BGR 整數
            if (s.Contains("深紅")) return 192;
            if (s.Contains("淺紅") || s.Contains("粉紅")) return 13551615;
            if (s.Contains("紅")) return 255;
            if (s.Contains("橙") || s.Contains("橘")) return 3243501;   // #ED7D31
            if (s.Contains("淺黃")) return 10284031;
            if (s.Contains("黃") || s.Contains("金")) return 65535;
            if (s.Contains("深綠")) return 24832;
            if (s.Contains("淺綠")) return 13561798;
            if (s.Contains("綠")) return 5287936;
            if (s.Contains("淺藍") || s.Contains("天藍")) return 15773696;
            if (s.Contains("深藍")) return 6299648;
            if (s.Contains("藍")) return 12611584;
            if (s.Contains("紫")) return 10498160;
            if (s.Contains("灰")) return 8421504;
            if (s.Contains("黑")) return 0;
            if (s.Contains("白")) return 16777215;
            return 12611584;
        }
    }

    public class SheetInfo
    {
        public string Name;
        public bool IsChart;
        public bool HasChart;
        public List<string> Tables = new List<string>();
        public List<string> Cols = new List<string>();
    }

    // 先不開 Excel，直接解壓 xlsx 的 xml 拿工作表名、欄位名和定義名稱，幫解析題目用
    public class BookInfo
    {
        public string FilePath;
        public List<SheetInfo> Sheets = new List<SheetInfo>();
        public List<string> Names = new List<string>();

        public IEnumerable<string> SheetNames()
        {
            return Sheets.Select(x => x.Name);
        }

        public SheetInfo GetSheet(string hint)
        {
            if (string.IsNullOrWhiteSpace(hint) || Sheets.Count == 0) return null;
            string hit = StrUtil.BestMatch(hint, SheetNames(), 350);
            return hit != null ? Sheets.FirstOrDefault(s => s.Name == hit) : null;
        }

        public string GuessSheet(string text)
        {
            if (string.IsNullOrWhiteSpace(text) || Sheets.Count == 0) return "";
            string norm = StrUtil.CleanKey(text);

            var exacts = Sheets
                .Where(s => norm.Contains(StrUtil.CleanKey(s.Name)))
                .OrderByDescending(s => s.Name.Length)
                .ToList();
            if (exacts.Count > 0) return exacts[0].Name;

            var m = Regex.Match(text, @"[【\(（\[「『""“]([^】\)）\]」』""”]+)[】\)）\]」』""”]\s*(?:圖表)?工作(?:表)?");
            if (m.Success)
            {
                string hit = StrUtil.BestMatch(m.Groups[1].Value.Trim(), SheetNames(), 350);
                if (hit != null) return hit;
            }

            var m2 = Regex.Match(StrUtil.ToTrad(text), @"(?:在|將|把|幫|於|對)\s*([^\s，,。：:的【\(（\[「『]{2,14}?)\s*(?:圖表)?(?:工作表|工作|表)");
            if (m2.Success)
            {
                string hit = StrUtil.BestMatch(m2.Groups[1].Value.Trim(), SheetNames(), 380);
                if (hit != null) return hit;
            }

            foreach (var tok in StrUtil.GetBrackets(text))
            {
                string hit = StrUtil.BestMatch(tok, SheetNames(), 480);
                if (hit != null) return hit;
            }

            // 題目裡可能有錯別字（例如 經營管理 -> 經管管理、成長年 -> 年成長），滑動比對一下
            string bestName = null;
            int bestSc = 0;
            foreach (var s in Sheets)
            {
                string ns = StrUtil.CleanKey(s.Name);
                int len = ns.Length;
                if (len < 2 || norm.Length < len) continue;
                for (int i = 0; i <= norm.Length - len; i++)
                {
                    int sc = StrUtil.CalcScore(norm.Substring(i, len), ns);
                    if (sc > bestSc)
                    {
                        bestSc = sc;
                        bestName = s.Name;
                    }
                }
            }
            return bestSc >= 520 ? bestName : "";
        }

        public List<string> FindCols(string sheetName, string text)
        {
            var hits = new List<Tuple<int, string>>();
            var sh = GetSheet(sheetName);
            if (sh == null || sh.Cols.Count == 0) return new List<string>();

            string norm = StrUtil.CleanKey(text);
            var seen = new HashSet<string>();

            foreach (var c in sh.Cols.OrderByDescending(x => x.Length))
            {
                string nc = StrUtil.CleanKey(c);
                if (nc.Length < 1) continue;
                int pos = norm.IndexOf(nc, StringComparison.Ordinal);
                if (pos >= 0 && !seen.Contains(c))
                {
                    if (nc.Length == 1 && !text.Contains("【" + c + "】") && !text.Contains("(" + c + ")"))
                        continue;
                    seen.Add(c);
                    hits.Add(Tuple.Create(pos, c));
                }
            }
            return hits.OrderBy(x => x.Item1).Select(x => x.Item2).ToList();
        }

        public List<string> FindNames(string text)
        {
            var hits = new List<Tuple<int, string>>();
            string norm = StrUtil.CleanKey(text);
            foreach (var dn in Names.OrderByDescending(x => x.Length))
            {
                string nd = StrUtil.CleanKey(dn);
                if (nd.Length < 2) continue;
                int pos = norm.IndexOf(nd, StringComparison.Ordinal);
                if (pos >= 0) hits.Add(Tuple.Create(pos, dn));
            }
            return hits.OrderBy(x => x.Item1).Select(x => x.Item2).Distinct().ToList();
        }

        public static BookInfo Read(string xlsxPath)
        {
            var info = new BookInfo { FilePath = xlsxPath };
            if (string.IsNullOrWhiteSpace(xlsxPath) || !File.Exists(xlsxPath)) return info;
            try
            {
                using (var zip = ZipFile.OpenRead(xlsxPath))
                {
                    XNamespace m = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                    XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

                    var wbEntry = zip.GetEntry("xl/workbook.xml");
                    var relEntry = zip.GetEntry("xl/_rels/workbook.xml.rels");
                    if (wbEntry == null || relEntry == null) return info;

                    XDocument wbDoc, relDoc;
                    using (var st = wbEntry.Open()) wbDoc = XDocument.Load(st);
                    using (var st = relEntry.Open()) relDoc = XDocument.Load(st);

                    var relMap = relDoc.Root.Elements()
                        .ToDictionary(e => e.Attribute("Id").Value, e => e.Attribute("Target").Value);

                    var strTable = new List<string>();
                    var ssEntry = zip.GetEntry("xl/sharedStrings.xml");
                    if (ssEntry != null)
                    {
                        using (var st = ssEntry.Open())
                        {
                            var ssDoc = XDocument.Load(st);
                            foreach (var si in ssDoc.Descendants(m + "si"))
                                strTable.Add(string.Concat(si.Descendants(m + "t").Select(t => t.Value)));
                        }
                    }

                    foreach (var dn in wbDoc.Descendants(m + "definedName"))
                    {
                        var n = dn.Attribute("name")?.Value;
                        if (!string.IsNullOrEmpty(n) && !n.StartsWith("_xlnm") && n != "anscount")
                            info.Names.Add(n);
                    }

                    foreach (var sh in wbDoc.Descendants(m + "sheet"))
                    {
                        string name = sh.Attribute("name")?.Value ?? "";
                        string rid = sh.Attribute(r + "id")?.Value ?? "";
                        string target;
                        if (!relMap.TryGetValue(rid, out target)) continue;
                        target = "xl/" + target.TrimStart('/');
                        bool isChart = target.Contains("chartsheets/");
                        var sInfo = new SheetInfo { Name = name, IsChart = isChart, HasChart = isChart };

                        if (!isChart)
                        {
                            string sRelPath = target.Replace("worksheets/", "worksheets/_rels/") + ".rels";
                            var sRelEntry = zip.GetEntry(sRelPath);
                            if (sRelEntry != null)
                            {
                                XDocument sRelDoc;
                                using (var st = sRelEntry.Open()) sRelDoc = XDocument.Load(st);
                                foreach (var rel in sRelDoc.Root.Elements())
                                {
                                    string rtype = rel.Attribute("Type")?.Value ?? "";
                                    string rtgt = rel.Attribute("Target")?.Value ?? "";
                                    if (rtype.EndsWith("/table"))
                                    {
                                        string tp = "xl/" + rtgt.Replace("../", "");
                                        var te = zip.GetEntry(tp);
                                        if (te != null)
                                        {
                                            using (var st = te.Open())
                                            {
                                                var td = XDocument.Load(st);
                                                var tn = td.Root.Attribute("name")?.Value;
                                                if (!string.IsNullOrEmpty(tn)) sInfo.Tables.Add(tn);
                                                foreach (var tc in td.Descendants(m + "tableColumn"))
                                                {
                                                    var cn = tc.Attribute("name")?.Value;
                                                    if (!string.IsNullOrEmpty(cn) && !sInfo.Cols.Contains(cn))
                                                        sInfo.Cols.Add(cn);
                                                }
                                            }
                                        }
                                    }
                                    else if (rtype.EndsWith("/drawing"))
                                    {
                                        sInfo.HasChart = true;
                                    }
                                }
                            }

                            // 沒有 Excel 表格的話，掃前 6 列的文字當作候選欄位名
                            if (sInfo.Cols.Count == 0)
                            {
                                var shEntry = zip.GetEntry(target);
                                if (shEntry != null)
                                {
                                    using (var st = shEntry.Open())
                                    {
                                        var sd = XDocument.Load(st);
                                        foreach (var row in sd.Descendants(m + "row"))
                                        {
                                            int rn;
                                            if (int.TryParse(row.Attribute("r")?.Value, out rn) && rn <= 6)
                                            {
                                                foreach (var c in row.Elements(m + "c"))
                                                {
                                                    if (c.Attribute("t")?.Value == "s")
                                                    {
                                                        int idx;
                                                        if (int.TryParse(c.Element(m + "v")?.Value, out idx) && idx >= 0 && idx < strTable.Count)
                                                        {
                                                            string txt = strTable[idx].Trim();
                                                            if (txt.Length >= 2 && txt.Length <= 20 && !sInfo.Cols.Contains(txt))
                                                                sInfo.Cols.Add(txt);
                                                        }
                                                    }
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                        }
                        info.Sheets.Add(sInfo);
                    }
                }
            }
            catch { }
            return info;
        }
    }

    // 讀 docx / 舊版 doc / txt 裡面的題目
    public static class DocReader
    {
        public static string ReadTasks(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath)) return "";
            string ext = Path.GetExtension(filePath).ToLowerInvariant();
            List<string> rawLines;
            if (ext == ".docx")
                rawLines = ReadDocx(filePath);
            else if (ext == ".doc")
                rawLines = ReadOldDoc(filePath);
            else
                rawLines = File.ReadAllLines(filePath, GuessEnc(filePath)).ToList();

            return CleanLines(rawLines);
        }

        private static Encoding GuessEnc(string path)
        {
            byte[] buf = File.ReadAllBytes(path);
            if (buf.Length >= 2 && buf[0] == 0xFF && buf[1] == 0xFE) return Encoding.Unicode;
            if (buf.Length >= 3 && buf[0] == 0xEF && buf[1] == 0xBB && buf[2] == 0xBF) return Encoding.UTF8;
            try { new UTF8Encoding(false, true).GetString(buf); return Encoding.UTF8; }
            catch { return Encoding.GetEncoding(950); }
        }

        private static bool InFallback(XElement el)
        {
            return el.Ancestors().Any(a => a.Name.LocalName == "Fallback");
        }

        private static string GetParaText(XElement p, XNamespace w, bool skipTextbox)
        {
            var sb = new StringBuilder();
            foreach (var node in p.Descendants())
            {
                if (InFallback(node)) continue;
                if (skipTextbox && node.Ancestors(w + "txbxContent").Any()) continue;

                if (node.Name == w + "t") sb.Append(node.Value);
                else if (node.Name == w + "tab") sb.Append(" ");
                else if (node.Name == w + "br" || node.Name == w + "cr") sb.Append("\n");
            }
            return sb.ToString();
        }

        private static List<string> ReadDocx(string path)
        {
            var list = new List<string>();
            var seen = new HashSet<string>();

            using (var zip = ZipFile.OpenRead(path))
            {
                var entry = zip.GetEntry("word/document.xml");
                if (entry == null) return list;

                XDocument doc;
                using (var st = entry.Open()) doc = XDocument.Load(st);

                XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
                var body = doc.Root?.Element(w + "body");
                if (body == null) return list;

                foreach (var child in body.Elements())
                {
                    if (child.Name == w + "p")
                    {
                        string txt = GetParaText(child, w, true);
                        foreach (var sub in txt.Split('\n'))
                        {
                            string s = sub.Trim();
                            if (!string.IsNullOrEmpty(s))
                            {
                                list.Add(s);
                                seen.Add(s);
                            }
                        }
                    }
                    else if (child.Name == w + "tbl")
                    {
                        foreach (var tr in child.Elements(w + "tr"))
                        {
                            var cells = new List<string>();
                            foreach (var tc in tr.Elements(w + "tc"))
                            {
                                string cellTxt = string.Join(" ", tc.Elements(w + "p")
                                    .Select(p => GetParaText(p, w, true).Replace("\n", " ").Trim())
                                    .Where(s => !string.IsNullOrEmpty(s)));
                                if (!string.IsNullOrEmpty(cellTxt)) cells.Add(cellTxt);
                            }
                            if (cells.Count == 0) continue;

                            string joined = string.Join(" ", cells);
                            string norm = StrUtil.ToTrad(joined);
                            if (cells.Count >= 2 && joined.Length < 25 &&
                                (norm.Contains("題號") || norm.Contains("項目") || norm.Contains("配分") || norm.Contains("序號")))
                                continue;

                            if (cells.Count >= 2 && Regex.IsMatch(cells[0], @"^(?:第?\s*\d+\s*題?|任務\s*\d+|Task\s*\d+|\d+[\.、]?)$", RegexOptions.IgnoreCase))
                            {
                                string bodyCell = string.Join(" ", cells.Skip(1).Where(c => !Regex.IsMatch(c, @"^\d+%?分?$"))).Trim();
                                if (!string.IsNullOrEmpty(bodyCell))
                                {
                                    list.Add(bodyCell);
                                    seen.Add(bodyCell);
                                }
                            }
                            else
                            {
                                string s = joined.Trim();
                                list.Add(s);
                                seen.Add(s);
                            }
                        }
                    }
                }

                // 文字方塊裡的題目也要抓出來，跳過 mc:Fallback 才不會重複抓兩次
                foreach (var tb in doc.Descendants(w + "txbxContent"))
                {
                    if (InFallback(tb)) continue;
                    foreach (var p in tb.Elements(w + "p"))
                    {
                        string txt = GetParaText(p, w, false);
                        foreach (var sub in txt.Split('\n'))
                        {
                            string s = sub.Trim();
                            if (!string.IsNullOrEmpty(s) && !seen.Contains(s))
                            {
                                list.Add(s);
                                seen.Add(s);
                            }
                        }
                    }
                }
            }
            return list;
        }

        private static List<string> ReadOldDoc(string path)
        {
            var list = new List<string>();
            dynamic word = null;
            dynamic doc = null;
            try
            {
                Type wt = Type.GetTypeFromProgID("Word.Application");
                if (wt == null) throw new Exception("讀取舊版 .doc 需要本機安裝 Microsoft Word，或請先另存為 .docx。");
                word = Activator.CreateInstance(wt);
                word.Visible = false;
                try { word.DisplayAlerts = 0; } catch { }
                doc = word.Documents.Open(path, false, true, false);
                string all = (string)doc.Content.Text;
                foreach (var line in all.Split(new[] { "\r\n", "\r", "\n" }, StringSplitOptions.RemoveEmptyEntries))
                {
                    string s = line.Trim().Trim('\a', '\f');
                    if (!string.IsNullOrEmpty(s)) list.Add(s);
                }
            }
            finally
            {
                if (doc != null) { try { doc.Close(false); } catch { } try { Marshal.FinalReleaseComObject(doc); } catch { } }
                if (word != null) { try { word.Quit(false); } catch { } try { Marshal.FinalReleaseComObject(word); } catch { } }
            }
            return list;
        }

        private static bool IsTitleOrNoise(string line)
        {
            string norm = StrUtil.ToTrad(line).Trim();
            if (norm.Length < 4) return true;
            if (norm.Length <= 28 && !norm.Contains("工作表") && !norm.Contains("儲存格") && !norm.Contains("刪除") &&
                !norm.Contains("設定") && !norm.Contains("公式") && !norm.Contains("函數") && !norm.Contains("圖表"))
            {
                if (Regex.IsMatch(norm, @"^(?:專案|項目|專題|練習|實習|測驗|作業|Project|MOS|Excel)\s*[0-9一二三四五六七八九十]*", RegexOptions.IgnoreCase))
                    return true;
                if (Regex.IsMatch(norm, @"(?:測驗|練習題|隨堂考|期中考|期末考|考試題|實作題|操作題)$"))
                    return true;
            }
            if (Regex.IsMatch(norm, @"^(?:請開啟|開啟檔案|完成後請|存檔|檔案名稱|檔名|姓名|班級|學號|座號|日期|注意事項|評分標準)", RegexOptions.IgnoreCase) && norm.Length <= 36)
                return true;
            return false;
        }

        private static bool IsOnlyNumberLabel(string line)
        {
            string norm = StrUtil.ToTrad(line).Trim();
            return Regex.IsMatch(norm, @"^(?:第\s*[0-9一二三四五六七八九十]+\s*題|任務\s*\d+|Task\s*\d+|題目\s*\d+|步驟\s*\d+)[:：\.\s]*$", RegexOptions.IgnoreCase);
        }

        private static bool IsNextLinePart(string line)
        {
            string norm = StrUtil.ToTrad(line).Trim();
            return Regex.IsMatch(norm, @"^(?:在公式中|不要刪除|避免表格|將圖表放在|圖表的具體|否則|然後|並將|並且|同時|注意|提示|備註|其中|使其|設定主要水平|並套用)");
        }

        public static string CleanLines(List<string> rawLines)
        {
            var outList = new List<string>();
            bool waitNew = false;
            foreach (var raw in rawLines)
            {
                string s = Regex.Replace(raw ?? "", @"\s+", " ").Trim();
                if (string.IsNullOrEmpty(s)) continue;
                if (IsOnlyNumberLabel(s)) { waitNew = true; continue; }
                if (IsTitleOrNoise(s)) continue;

                string cleaned = Regex.Replace(
                    s,
                    @"^(?:(?:Task|任務|步驟|第)\s*\d+\s*(?:題)?\s*[:：\.\s]+|\(\d+\)\s*|（\d+）\s*|\d+\s*[\.、\)]\s*|[①②③④⑤⑥⑦⑧⑨⑩]\s*|[一二三四五六七八九十]+、\s*|[•●▪■◆◇\-–—\*]\s*)",
                    "",
                    RegexOptions.IgnoreCase).Trim();
                if (string.IsNullOrEmpty(cleaned)) continue;

                if (!waitNew && outList.Count > 0 && IsNextLinePart(cleaned))
                    outList[outList.Count - 1] = outList[outList.Count - 1].TrimEnd('。', '.') + "。" + cleaned;
                else
                    outList.Add(cleaned);

                waitNew = false;
            }
            return string.Join(Environment.NewLine, outList);
        }
    }
}
