using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Windows.Forms;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace ErpTj26
{
    internal static class Program
    {
        [STAThread]
        private static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm());
        }
    }

    /// <summary>主窗体。</summary>
    internal class MainForm : Form
    {
        private TextBox _txt0219;
        private TextBox _txt6219;
        private TextBox _txtKouKuan;
        private Button _btnGenerate;
        private Label _lblStatus;

        public MainForm()
        {
            InitializeUi();
        }

        private void InitializeUi()
        {
            Text = "ERP月度报表生成";
            ClientSize = new Size(680, 250);
            Font = new Font("微软雅黑", 9F);
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); }
            catch { }

            // 第 1 行：百货柜组收付存月报（0219.xlsx）
            var lbl1 = new Label { Text = "百货柜组收付存月报：", Location = new Point(20, 23), AutoSize = true };
            _txt0219 = new TextBox { Location = new Point(230, 20), Width = 330, ReadOnly = true };
            var btn1 = new Button { Text = "选择…", Location = new Point(570, 18), Width = 80 };
            btn1.Click += (s, e) => SelectFile(_txt0219, "选择百货柜组收付存月报", "柜组收付存报表");

            // 第 2 行：超市分类收付存月报（6219.xlsx）
            var lbl2 = new Label { Text = "超市分类收付存月报：", Location = new Point(20, 63), AutoSize = true };
            _txt6219 = new TextBox { Location = new Point(230, 60), Width = 330, ReadOnly = true };
            var btn2 = new Button { Text = "选择…", Location = new Point(570, 58), Width = 80 };
            btn2.Click += (s, e) => SelectFile(_txt6219, "选择超市分类收付存月报", "分类收付存报表");

            // 第 3 行：联销扣款汇总报表
            var lbl3 = new Label { Text = "联销扣款汇总报表：", Location = new Point(20, 103), AutoSize = true };
            _txtKouKuan = new TextBox { Location = new Point(230, 100), Width = 330, ReadOnly = true };
            var btn3 = new Button { Text = "选择…", Location = new Point(570, 98), Width = 80 };
            btn3.Click += (s, e) => SelectFile(_txtKouKuan, "选择联销扣款汇总报表", "联销扣款汇总报表");

            // 生成按钮
            _btnGenerate = new Button { Text = "生成报表数据", Location = new Point(20, 150), Width = 150, Height = 36 };
            _btnGenerate.Click += BtnGenerate_Click;

            // 状态与说明
            _lblStatus = new Label { Text = "请选择上面三个文件后点击“生成报表数据”。", Location = new Point(190, 158), AutoSize = true, ForeColor = Color.DarkGreen };

            var lblHint = new Label
            {
                Text = "说明：erp对应表.xlsx、对应表.xlsx、业种卖区基础数据表.xlsx 需与本程序放在同一目录。",
                Location = new Point(20, 208),
                AutoSize = true,
                ForeColor = Color.Gray
            };

            Controls.Add(lbl1); Controls.Add(_txt0219); Controls.Add(btn1);
            Controls.Add(lbl2); Controls.Add(_txt6219); Controls.Add(btn2);
            Controls.Add(lbl3); Controls.Add(_txtKouKuan); Controls.Add(btn3);
            Controls.Add(_btnGenerate); Controls.Add(_lblStatus); Controls.Add(lblHint);
        }

        private void SelectFile(TextBox target, string title, string requiredText)
        {
            using (var dlg = new OpenFileDialog())
            {
                dlg.Title = title;
                dlg.Filter = "Excel 文件 (*.xlsx)|*.xlsx|所有文件 (*.*)|*.*";
                if (dlg.ShowDialog(this) != DialogResult.OK)
                {
                    return;
                }

                string path = dlg.FileName;
                string titleText;
                try
                {
                    titleText = ReportEngine.ReadTitleText(path);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this,
                        "无法读取所选文件：\n" + ex.Message,
                        "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                if (titleText == null || !titleText.Contains(requiredText))
                {
                    MessageBox.Show(this,
                        "所选文件不正确：报表标题中未包含“" + requiredText + "”。\n\n请重新选择正确的文件。",
                        "文件不匹配", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                target.Text = path;
            }
        }

        private void BtnGenerate_Click(object sender, EventArgs e)
        {
            string p0219 = _txt0219.Text.Trim();
            string p6219 = _txt6219.Text.Trim();
            string pKouKuan = _txtKouKuan.Text.Trim();

            if (p0219.Length == 0 || p6219.Length == 0 || pKouKuan.Length == 0)
            {
                MessageBox.Show(this, "请先选择三个文件。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            foreach (string p in new[] { p0219, p6219, pKouKuan })
            {
                if (!File.Exists(p))
                {
                    MessageBox.Show(this, "文件不存在：\n" + p, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }

            string dir = AppDomain.CurrentDomain.BaseDirectory;
            foreach (string name in new[] { "erp对应表.xlsx", "对应表.xlsx", "业种卖区基础数据表.xlsx" })
            {
                if (!File.Exists(Path.Combine(dir, name)))
                {
                    MessageBox.Show(this,
                        "缺少固定文件：" + name + "\n\n请将 erp对应表.xlsx、对应表.xlsx、业种卖区基础数据表.xlsx 与本程序放在同一目录。",
                        "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }

            _btnGenerate.Enabled = false;
            _lblStatus.Text = "正在生成报表数据，请稍候…";

            var bw = new BackgroundWorker();
            bw.DoWork += (s, ev) =>
            {
                ReportEngine.Generate(p0219, p6219, pKouKuan, dir);
            };
            bw.RunWorkerCompleted += (s, ev) =>
            {
                _btnGenerate.Enabled = true;
                if (ev.Error != null)
                {
                    _lblStatus.Text = "生成失败";
                    MessageBox.Show(this, "生成失败：\n" + ev.Error.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                else
                {
                    _lblStatus.Text = "生成完成。";
                    MessageBox.Show(this, "报表数据生成完成。", "完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            };
            bw.RunWorkerAsync();
        }
    }

    /// <summary>报表生成核心逻辑（与原 erptj26.py 一致）。</summary>
    internal static class ReportEngine
    {
        private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

        public static void Generate(string p0219, string p6219, string pKouKuan, string dir)
        {
            BuildYeZhongMaiQuBiao(p0219, p6219, Path.Combine(dir, "erp对应表.xlsx"), dir);
            BuildKouKuanYeZhongBiao(pKouKuan, Path.Combine(dir, "对应表.xlsx"), dir);
            AppendToJiChuBiao(dir);
        }

        // 以内存方式打开 xlsx（读完后不占用源文件句柄）
        private static XSSFWorkbook OpenXlsx(string path)
        {
            byte[] data = File.ReadAllBytes(path);
            return new XSSFWorkbook(new MemoryStream(data));
        }

        // 读取工作表的标题相关文字（页眉 + 浮动文本框），用于选择文件时校验文件是否正确。
        public static string ReadTitleText(string path)
        {
            XSSFWorkbook wb = OpenXlsx(path);
            var sb = new System.Text.StringBuilder();

            ISheet sheet = wb.GetSheetAt(0);

            // 1) 页眉（左/中/右三部分）。如“柜组收付存报表”“分类收付存报表”在页眉居中段。
            try
            {
                IHeader header = sheet.Header;
                if (header != null)
                {
                    AppendTitlePart(sb, header.Center);
                    AppendTitlePart(sb, header.Left);
                    AppendTitlePart(sb, header.Right);
                }
            }
            catch { }

            // 2) 浮动文本框（shape）里的文字。如“联销扣款汇总报表”在文本框里，页眉为空。
            try
            {
                var xss = sheet as XSSFSheet;
                if (xss != null)
                {
                    XSSFDrawing drawing = xss.GetDrawingPatriarch();
                    if (drawing != null)
                    {
                        foreach (XSSFShape shape in drawing.GetShapes())
                        {
                            var simple = shape as XSSFSimpleShape;
                            if (simple != null)
                            {
                                AppendTitlePart(sb, simple.Text);
                            }
                        }
                    }
                }
            }
            catch { }

            return sb.ToString();
        }

        private static void AppendTitlePart(System.Text.StringBuilder sb, string s)
        {
            if (string.IsNullOrEmpty(s)) return;
            if (sb.Length > 0) sb.Append('\n');
            sb.Append(s);
        }

        // ============ 第一部分：汇总业种卖区表.xlsx ============

        private static void BuildYeZhongMaiQuBiao(string path0219, string path6219, string erpPath, string outDir)
        {
            var erpRows = ReadDuiYingBiao(erpPath);

            var dataRows = new List<DataRow>();
            ReadShouFuCun(path0219, "b", dataRows);
            ReadShouFuCun(path6219, "c", dataRows);

            var byGuizu = new Dictionary<string, List<DataRow>>();
            foreach (var d in dataRows)
            {
                List<DataRow> list;
                if (!byGuizu.TryGetValue(d.Guizu, out list))
                {
                    list = new List<DataRow>();
                    byGuizu[d.Guizu] = list;
                }
                list.Add(d);
            }

            var groups = new Dictionary<string, GroupAccum6>();
            foreach (var erp in erpRows)
            {
                string key = KeyOf(erp.表编号, erp.表名称);
                GroupAccum6 g;
                if (!groups.TryGetValue(key, out g))
                {
                    g = new GroupAccum6 { 表编号 = erp.表编号, 表名称 = erp.表名称, sums = new double[6] };
                    groups[key] = g;
                }

                List<DataRow> matches;
                if (byGuizu.TryGetValue(erp.MIS编号, out matches))
                {
                    foreach (var d in matches)
                    {
                        g.sums[0] += d.Jxse ?? 0;
                        g.sums[1] += d.Sxje ?? 0;
                        g.sums[2] += d.Jfxs ?? 0;
                        g.sums[3] += d.Lqxs ?? 0;
                        g.sums[4] += d.Fl ?? 0;
                        g.sums[5] += d.Mlje ?? 0;
                    }
                }
            }

            var sorted = new List<GroupAccum6>(groups.Values);
            sorted.Sort((a, b) =>
            {
                int c = CompareObj(a.表编号, b.表编号);
                if (c != 0) return c;
                return string.CompareOrdinal(a.表名称, b.表名称);
            });

            string outPath = Path.Combine(outDir, "汇总业种卖区表.xlsx");
            var wb = new XSSFWorkbook();
            ISheet sheet = wb.CreateSheet("Sheet1");
            string[] headers = { "表编号", "表名称", "净销售额", "实销金额", "积分销售", "礼券销售", "返利", "毛利金额" };
            IRow hrow = sheet.CreateRow(0);
            for (int i = 0; i < headers.Length; i++) hrow.CreateCell(i).SetCellValue(headers[i]);

            int rr = 1;
            foreach (var g in sorted)
            {
                IRow row = sheet.CreateRow(rr++);
                WriteCell(row.CreateCell(0), g.表编号);
                row.CreateCell(1).SetCellValue(g.表名称);
                for (int i = 0; i < 6; i++) row.CreateCell(2 + i).SetCellValue(g.sums[i]);
            }

            using (var fs = new FileStream(outPath, FileMode.Create, FileAccess.Write, FileShare.Read))
            {
                wb.Write(fs);
            }
        }

        // ============ 第二部分：汇总扣款业种卖区.xlsx ============

        private static void BuildKouKuanYeZhongBiao(string kkPath, string duiyingPath, string outDir)
        {
            var rows = new List<KkRow>();
            XSSFWorkbook wb = OpenXlsx(kkPath);
            ISheet sheet = wb.GetSheetAt(0);
            for (int r = 4; r <= sheet.LastRowNum; r++)
            {
                IRow row = sheet.GetRow(r);
                if (row == null) continue;
                rows.Add(new KkRow
                {
                    Guizu = CleanCabinet(GetCellValue(row, 1)),
                    Kk = ParseMoney(GetCellValue(row, 8)),
                    Bz = GetCellString(row, 17)
                });
            }

            var bh = new Dictionary<string, double>();
            var mq = new Dictionary<string, double>();
            foreach (var row in rows)
            {
                if (row.Bz == "销售") continue;
                double kk = row.Kk ?? 0;

                string g2 = "b" + SubStr(row.Guizu, 0, 2);
                string g4 = "b" + SubStr(row.Guizu, 0, 4);

                bh[g2] = (bh.ContainsKey(g2) ? bh[g2] : 0) + kk;
                mq[g4] = (mq.ContainsKey(g4) ? mq[g4] : 0) + kk;
            }

            var erpRows = ReadDuiYingBiao(duiyingPath);

            var groups = new Dictionary<string, GroupAccum1>();
            foreach (var erp in erpRows)
            {
                string key = KeyOf(erp.表编号, erp.表名称);
                GroupAccum1 g;
                if (!groups.TryGetValue(key, out g))
                {
                    g = new GroupAccum1 { 表编号 = erp.表编号, 表名称 = erp.表名称, sum = 0 };
                    groups[key] = g;
                }

                double kk = 0;
                double t;
                if (bh.TryGetValue(erp.MIS编号, out t)) kk += t;
                if (mq.TryGetValue(erp.MIS编号, out t)) kk += t;
                g.sum += kk;
            }

            var sorted = new List<GroupAccum1>(groups.Values);
            sorted.Sort((a, b) =>
            {
                int c = CompareObj(a.表编号, b.表编号);
                if (c != 0) return c;
                return string.CompareOrdinal(a.表名称, b.表名称);
            });

            string outPath = Path.Combine(outDir, "汇总扣款业种卖区.xlsx");
            var wbOut = new XSSFWorkbook();
            ISheet sheetOut = wbOut.CreateSheet("Sheet1");
            string[] headers = { "表编号", "表名称", "扣款" };
            IRow hrow = sheetOut.CreateRow(0);
            for (int i = 0; i < headers.Length; i++) hrow.CreateCell(i).SetCellValue(headers[i]);

            int rr = 1;
            foreach (var g in sorted)
            {
                IRow row = sheetOut.CreateRow(rr++);
                WriteCell(row.CreateCell(0), g.表编号);
                row.CreateCell(1).SetCellValue(g.表名称);
                row.CreateCell(2).SetCellValue(g.sum);
            }

            using (var fs = new FileStream(outPath, FileMode.Create, FileAccess.Write, FileShare.Read))
            {
                wbOut.Write(fs);
            }
        }

        // ============ 第三部分：拼入 业种卖区基础数据表.xlsx ============

        private static void AppendToJiChuBiao(string dir)
        {
            string hzPath = Path.Combine(dir, "汇总业种卖区表.xlsx");
            string kkPath = Path.Combine(dir, "汇总扣款业种卖区.xlsx");
            string basePath = Path.Combine(dir, "业种卖区基础数据表.xlsx");

            string tmpPath = basePath + ".tmp";

            XSSFWorkbook wb2 = OpenXlsx(basePath);

            DateTime dt = ComputeNextMonth(wb2.GetSheet("净销"));

            AppendColumn(hzPath, "Sheet1", 2, "净销售额", dt, wb2.GetSheet("净销"));
            AppendColumn(hzPath, "Sheet1", 3, "实销金额", dt, wb2.GetSheet("实销"));
            AppendColumn(hzPath, "Sheet1", 4, "积分销售", dt, wb2.GetSheet("积分"));
            AppendColumn(hzPath, "Sheet1", 5, "礼券销售", dt, wb2.GetSheet("礼券"));
            AppendColumn(hzPath, "Sheet1", 6, "返利", dt, wb2.GetSheet("返利"));
            AppendColumn(hzPath, "Sheet1", 7, "毛利金额", dt, wb2.GetSheet("毛利"));

            AppendColumn(kkPath, "Sheet1", 2, "扣款", dt, wb2.GetSheet("扣款"));

            string[] sheets6 = { "净销", "实销", "积分", "礼券", "返利", "毛利" };
            foreach (string sn in sheets6)
            {
                ISheet ws = wb2.GetSheet(sn);
                int last = ws.LastRowNum;
                double v = NumAt(ws, last, 23) + NumAt(ws, last, 24) + NumAt(ws, last, 25) + NumAt(ws, last, 26);
                SetNum(ws, last, 22, v);
            }

            ISheet flSheet = wb2.GetSheet("返利");
            ISheet kkSheet = wb2.GetSheet("扣款");
            int kkLast = kkSheet.LastRowNum;
            SetNum(kkSheet, kkLast, 22, NumAt(flSheet, kkLast, 22));
            SetNum(kkSheet, kkLast, 23, NumAt(flSheet, kkLast, 23));
            SetNum(kkSheet, kkLast, 24, NumAt(flSheet, kkLast, 24));
            SetNum(kkSheet, kkLast, 25, NumAt(flSheet, kkLast, 25));

            // 设置 fullCalcOnLoad，让 Excel 打开时重算所有公式（避免公式缓存值过期）
            var ctWb = wb2.GetCTWorkbook();
            var calcPr = ctWb.IsSetCalcPr() ? ctWb.calcPr : ctWb.AddNewCalcPr();
            calcPr.fullCalcOnLoad = true;

            using (var outFs = new FileStream(tmpPath, FileMode.Create, FileAccess.Write, FileShare.Read))
            {
                wb2.Write(outFs);
            }

            File.Delete(basePath);
            File.Move(tmpPath, basePath);
        }

        // ============ 数据读取辅助 ============

        private static void ReadShouFuCun(string path, string prefix, List<DataRow> outList)
        {
            XSSFWorkbook wb = OpenXlsx(path);
            ISheet sheet = wb.GetSheet("sheet1");
            for (int r = 5; r <= sheet.LastRowNum; r++)
            {
                IRow row = sheet.GetRow(r);
                if (row == null) continue;
                outList.Add(new DataRow
                {
                    Guizu = prefix + TrimWs(GetCellString(row, 1)),
                    Jxse = ParseMoney(GetCellValue(row, 24)),
                    Sxje = ParseMoney(GetCellValue(row, 25)),
                    Jfxs = ParseMoney(GetCellValue(row, 26)),
                    Lqxs = ParseMoney(GetCellValue(row, 27)),
                    Fl = ParseMoney(GetCellValue(row, 31)),
                    Mlje = ParseMoney(GetCellValue(row, 32))
                });
            }
        }

        private static List<ErpRow> ReadDuiYingBiao(string path)
        {
            var list = new List<ErpRow>();
            XSSFWorkbook wb = OpenXlsx(path);
            ISheet sheet = wb.GetSheet("业种卖区对应表");
            IRow header = sheet.GetRow(0);
            int idxMis = FindCol(header, "MIS编号");
            int idxBh = FindCol(header, "表编号");
            int idxMc = FindCol(header, "表名称");

            for (int r = 1; r <= sheet.LastRowNum; r++)
            {
                IRow row = sheet.GetRow(r);
                if (row == null) continue;
                list.Add(new ErpRow
                {
                    MIS编号 = GetCellString(row, idxMis),
                    表编号 = GetCellValue(row, idxBh),
                    表名称 = GetCellString(row, idxMc)
                });
            }
            return list;
        }

        private static void AppendColumn(string srcPath, string sheetName, int srcCol, string headerName, DateTime dt, ISheet destSheet)
        {
            var t1 = new List<object>();
            XSSFWorkbook wb = OpenXlsx(srcPath);
            ISheet ws = wb.GetSheet(sheetName);
            for (int r = 0; r <= ws.LastRowNum; r++)
            {
                IRow row = ws.GetRow(r);
                object v = (row == null) ? null : GetCellValue(row.GetCell(srcCol));
                if (v != null && string.Equals(v.ToString(), headerName, StringComparison.Ordinal))
                    t1.Add(dt);
                else
                    t1.Add(v);
            }
            AppendRow(destSheet, t1);
        }

        private static void AppendRow(ISheet sheet, List<object> values)
        {
            int rowIdx = sheet.LastRowNum + 1;
            IRow row = sheet.CreateRow(rowIdx);
            for (int i = 0; i < values.Count; i++)
            {
                WriteCell(row.CreateCell(i), values[i]);
            }
        }

        private static DateTime ComputeNextMonth(ISheet sheet)
        {
            int last = sheet.LastRowNum;
            IRow row = sheet.GetRow(last);
            DateTime rq = ReadDate(row.GetCell(0));
            int m = rq.Month + 1;
            int y = rq.Year;
            if (m > 12) { m = 1; y++; }
            return new DateTime(y, m, 1);
        }

        // ============ 单元格/数值 辅助 ============

        private static object GetCellValue(ICell cell)
        {
            if (cell == null) return null;
            switch (cell.CellType)
            {
                case CellType.Numeric:
                    if (DateUtil.IsCellDateFormatted(cell)) return cell.DateCellValue;
                    return cell.NumericCellValue;
                case CellType.String:
                    return cell.StringCellValue;
                case CellType.Boolean:
                    return cell.BooleanCellValue;
                case CellType.Formula:
                    try { return cell.NumericCellValue; }
                    catch { return cell.StringCellValue; }
                default:
                    return null;
            }
        }

        private static object GetCellValue(IRow row, int col)
        {
            return (row == null) ? null : GetCellValue(row.GetCell(col));
        }

        private static string GetCellString(IRow row, int col)
        {
            object v = GetCellValue(row, col);
            if (v == null) return "";
            if (v is double) return NumToStr((double)v);
            return v.ToString();
        }

        private static string NumToStr(double d)
        {
            if (double.IsNaN(d) || double.IsInfinity(d)) return "";
            if (d == Math.Floor(d) && Math.Abs(d) < 1e15)
                return d.ToString("0", Inv);
            string s = d.ToString(Inv);
            if (s.EndsWith(".0")) s = s.Substring(0, s.Length - 2);
            return s;
        }

        private static string CleanCabinet(object v)
        {
            string s;
            if (v == null) s = "";
            else if (v is double) s = NumToStr((double)v);
            else s = v.ToString();

            if (s.EndsWith(".0")) s = s.Substring(0, s.Length - 2);
            if (s.Length == 8) s = "0" + s;
            return s;
        }

        private static double? ParseMoney(object v)
        {
            if (v == null) return null;
            if (v is double)
            {
                double d = (double)v;
                if (double.IsNaN(d) || double.IsInfinity(d)) return null;
                return d;
            }
            string s = v.ToString().Replace(",", "").Replace(" ", "");
            if (s.Length == 0) return null;
            double r;
            if (double.TryParse(s, NumberStyles.Float, Inv, out r)) return r;
            return null;
        }

        private static string SubStr(string s, int start, int len)
        {
            if (string.IsNullOrEmpty(s)) return "";
            if (start >= s.Length) return "";
            int count = Math.Min(len, s.Length - start);
            return s.Substring(start, count);
        }

        private static string TrimWs(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            int start = 0, end = s.Length - 1;
            while (start <= end && IsWsChar(s[start])) start++;
            while (end >= start && IsWsChar(s[end])) end--;
            if (start > end) return "";
            return s.Substring(start, end - start + 1);
        }

        private static bool IsWsChar(char c)
        {
            return char.IsWhiteSpace(c) || c == '　' || c == ' ' || c == ' ' || c == ' ' || c == '﻿';
        }

        private static double NumAt(ISheet ws, int rowIdx, int colIdx)
        {
            IRow row = ws.GetRow(rowIdx);
            if (row == null) return 0;
            ICell cell = row.GetCell(colIdx);
            if (cell == null) return 0;
            if (cell.CellType == CellType.Numeric) return cell.NumericCellValue;
            if (cell.CellType == CellType.Formula)
            {
                try { return cell.NumericCellValue; } catch { }
            }
            double r;
            if (double.TryParse(cell.ToString(), NumberStyles.Float, Inv, out r)) return r;
            return 0;
        }

        private static void SetNum(ISheet ws, int rowIdx, int colIdx, double val)
        {
            IRow row = ws.GetRow(rowIdx);
            if (row == null) row = ws.CreateRow(rowIdx);
            ICell cell = row.GetCell(colIdx);
            if (cell == null) cell = row.CreateCell(colIdx);
            cell.SetCellValue(val);
        }

        private static DateTime ReadDate(ICell cell)
        {
            if (cell == null) throw new Exception("无法读取日期单元格");
            if (cell.CellType == CellType.Numeric)
            {
                if (DateUtil.IsCellDateFormatted(cell)) return cell.DateCellValue;
                return DateUtil.GetJavaDate(cell.NumericCellValue);
            }
            if (cell.CellType == CellType.String)
            {
                return DateTime.Parse(cell.StringCellValue, Inv);
            }
            throw new Exception("日期单元格格式不正确");
        }

        private static void WriteCell(ICell cell, object v)
        {
            if (v == null) return;
            if (v is DateTime)
            {
                DateTime dt = (DateTime)v;
                cell.SetCellValue(dt);
                IWorkbook wb = cell.Sheet.Workbook;
                ICellStyle style = wb.CreateCellStyle();
                style.DataFormat = wb.CreateDataFormat().GetFormat("yyyy/m/d");
                cell.CellStyle = style;
            }
            else if (v is double) cell.SetCellValue((double)v);
            else if (v is bool) cell.SetCellValue((bool)v);
            else if (v is int) cell.SetCellValue((double)(int)v);
            else if (v is long) cell.SetCellValue((double)(long)v);
            else cell.SetCellValue(v.ToString());
        }

        private static int FindCol(IRow headerRow, string name)
        {
            if (headerRow == null) throw new Exception("缺少表头行");
            int last = headerRow.LastCellNum;
            for (int c = 0; c < last; c++)
            {
                ICell cell = headerRow.GetCell(c);
                if (cell != null && cell.CellType == CellType.String && cell.StringCellValue == name)
                    return c;
            }
            throw new Exception("未找到列：" + name);
        }

        private static string KeyOf(object 表编号, string 表名称)
        {
            return (表编号 == null ? "" : 表编号.ToString()) + "\u0001" + (表名称 ?? "");
        }

        private static int CompareObj(object a, object b)
        {
            double? na = ToNum(a);
            double? nb = ToNum(b);
            if (na.HasValue && nb.HasValue) return na.Value.CompareTo(nb.Value);
            string sa = a == null ? "" : a.ToString();
            string sb = b == null ? "" : b.ToString();
            return string.CompareOrdinal(sa, sb);
        }

        private static double? ToNum(object v)
        {
            if (v == null) return null;
            if (v is double) return (double)v;
            if (v is int) return (int)v;
            if (v is long) return (long)v;
            double r;
            if (double.TryParse(v.ToString(), NumberStyles.Float, Inv, out r)) return r;
            return null;
        }

        // ============ 内部数据类 ============

        private class DataRow
        {
            public string Guizu;
            public double? Jxse, Sxje, Jfxs, Lqxs, Fl, Mlje;
        }

        private class ErpRow
        {
            public string MIS编号;
            public object 表编号;
            public string 表名称;
        }

        private class KkRow
        {
            public string Guizu;
            public double? Kk;
            public string Bz;
        }

        private class GroupAccum6
        {
            public object 表编号;
            public string 表名称;
            public double[] sums;
        }

        private class GroupAccum1
        {
            public object 表编号;
            public string 表名称;
            public double sum;
        }
    }
}
