using ExcelDataReader;                 // 讀 Excel
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SQLite;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Media;
using System.Net.Http;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace Prod_History
{
    public partial class Form1 : Form
    {
#if DEBUG
        private static readonly string DataRoot = Path.Combine(Application.StartupPath, @"..\..\data");
#else
        private static readonly string DataRoot = Path.Combine(Application.StartupPath, "data");
#endif
        private static readonly string DbPath = Path.Combine(DataRoot, "serials.db");
        private static readonly string ConnStr =
    $"Data Source={DbPath};Version=3;Cache=Shared;Journal Mode=WAL;Default Timeout=30;";

        private static readonly HttpClient http = new HttpClient() { Timeout = TimeSpan.FromSeconds(8) };

        // 上傳端點
        private static readonly string ApiBase = "http://192.168.1.53:8800/api/storagesource/";
        private static readonly Dictionary<string, string> UploadUrlMap = new Dictionary<string, string>
        {
            { "cells",      ApiBase + "importcell" },
            { "items_bms",  ApiBase + "importbms"  },
            { "items_cap",  ApiBase + "importcap"  },
            { "items_led",  ApiBase + "importled"  },
            { "items_gw",   ApiBase + "importgw"   },
        };

        // 規則
        private static readonly Regex ReBms = new Regex(@"^0101-BMS-(?<run>\d{5})$", RegexOptions.Compiled);
        private static readonly Regex ReCap = new Regex(@"^0101-SGE-(?<run>\d{5})$", RegexOptions.Compiled);
        private static readonly Regex ReLed = new Regex(@"^2QC(?<yy>\d{2})(?<m>[0-9A-Fa-f])(?<run>[0-9A-Fa-f]{5})$", RegexOptions.Compiled);
        private static readonly Regex ReGwFrame = new Regex(@"^P/N#(?<pn>[^#]+)#S/N#(?<sn>[0-9A-Fa-f]{18})#REV#(?<rev>[^#]+)#DAT#(?<dat>\d{4})#$", RegexOptions.Compiled);
        private static readonly Regex ReGwSnCore = new Regex(@"^(?<zzz>220)(?<wwyy>\d{4})(?<sssss>\d{5})(?<run>[0-9A-Fa-f]{6})$", RegexOptions.Compiled);

        private string _currentBox = "";
        private int _scanPassCount = 0;          // 只計 PASS
        private static bool _xlsEncodingReady = false;

        // 上傳用資料列
        private sealed class PendingRow
        {
            public string Table { get; set; }
            public long Id { get; set; }
            public string Ts { get; set; }
            public string BoxSn { get; set; }
            public string ItemSn { get; set; }
            public string Mah { get; set; }
            public string Ocv { get; set; }
            public string Ri { get; set; }
            public string PalletSn { get; set; }
        }

        public Form1() { InitializeComponent(); }

        private void Form1_Load(object sender, EventArgs e)
        {
            Directory.CreateDirectory(DataRoot);
            EnsureDatabase();

            try { txtBox.ImeMode = ImeMode.Disable; } catch { }
            try { txtItem.ImeMode = ImeMode.Disable; } catch { }

            // 掃碼事件
            txtBox.KeyDown += TxtBox_KeyDown_Sequential;
            txtItem.KeyDown += TxtItem_KeyDown_Validate;

            // 匯入（Excel/CSV 自動辨識）
            btnImport.Click += (_, __) => ImportFromFile();

            // 上傳 / 清除
            btnUpload.Click += async (_, __) => await UploadPendingItemsToApiAsync();
            btnClear.Click += (_, __) => { ClearAll(true); txtBox.Focus(); };

            // 初始狀態
            this.Shown += (_, __) => { this.ActiveControl = txtBox; txtBox.SelectAll(); };
            txtNumber.Text = "0";
            SetStatus("就緒");
        }

        // ────────────── 掃碼流程 ──────────────
        private void TxtBox_KeyDown_Sequential(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Enter) return;
            e.SuppressKeyPress = true;

            var box = Sanitize(txtBox.Text);
            if (string.IsNullOrWhiteSpace(box))
            {
                SetStatus("NG - 外箱序號為空");
                try { SystemSounds.Hand.Play(); } catch { }
                txtBox.Focus();
                return;
            }

            // ▲ 新增：偵測外箱是否改變
            bool boxChanged = !string.Equals(_currentBox, box, StringComparison.OrdinalIgnoreCase);
            _currentBox = box;

            if (boxChanged)
            {
                _scanPassCount = 0;          // 歸零掃碼數量
                txtNumber.Text = "0";
                txtItem.Clear();              //（可選）避免上一箱未結束的輸入殘留
            }

            AppendConsole($"{NowStamp()} [外箱] {box}");
            SetStatus("外箱已輸入，請輸入物品序號。");
            txtItem.Focus(); txtItem.SelectAll();
        }


        private void TxtItem_KeyDown_Validate(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Enter) return;
            e.SuppressKeyPress = true;

            var raw = Sanitize(txtItem.Text);

            if (string.IsNullOrWhiteSpace(_currentBox))
            {
                SetStatus("NG - 尚未輸入外箱序號");
                try { SystemSounds.Hand.Play(); } catch { }
                txtBox.Focus(); txtBox.SelectAll();
                return;
            }

            string kind, normalized, reason;
            if (!TryNormalizeAndClassify(raw, out kind, out normalized, out reason))
            {
                SetStatus("NG - " + reason);
                try { SystemSounds.Hand.Play(); } catch { }
                txtItem.Focus(); txtItem.SelectAll();
                return;
            }

            // 一把連線 + 一個交易，避免多連線搶鎖
            using (var conn = new SQLiteConnection(ConnStr))
            {
                conn.Open();
                using (var tx = conn.BeginTransaction())
                {
                    try
                    {
                        // 參數順序要注意： (conn, boxSn, newKind)
                        if (BoxHasOtherKind(conn, _currentBox, kind))
                        {
                            SetStatus("NG - 外箱已綁定其他物品類型，禁止混裝");
                            AppendConsole($"{NowStamp()} [物品] {kind} / {normalized}  (WRONG BOX)");
                            try { SystemSounds.Hand.Play(); } catch { }
                            txtItem.Focus(); txtItem.SelectAll();
                            return;
                        }

                        if (ExistsItemInBox(conn, kind, _currentBox, normalized))
                        {
                            SetStatus("NG - 重覆掃描（同外箱已存在）");
                            AppendConsole($"{NowStamp()} [物品] {kind} / {normalized}  (DUP)");
                            try { SystemSounds.Hand.Play(); } catch { }
                            txtItem.Focus(); txtItem.SelectAll();
                            return;
                        }

                        if (ExistsItemGlobal(conn, normalized))
                        {
                            SetStatus("NG - 該物品序號已存在於系統中（全域重覆）");
                            AppendConsole($"{NowStamp()} [物品] {kind} / {normalized}  (GLOBAL DUP)");
                            try { SystemSounds.Hand.Play(); } catch { }
                            txtItem.Focus(); txtItem.SelectAll();
                            return;
                        }

                        // 寫入 items_* 與事件 JSON — 全都用同一把 conn
                        InsertRowByKind(conn, kind, DateTime.Now, 0, _currentBox, normalized);

                        var jsonObj = new { sn = normalized, mah = "0", ocv = "0", ri = "0", boxsn = _currentBox, palletsn = "0" };
                        InsertEventJson(conn, DateTime.Now, 0, Newtonsoft.Json.JsonConvert.SerializeObject(jsonObj));

                        tx.Commit();

                        SetStatus("PASS");
                        _scanPassCount++;
                        txtNumber.Text = _scanPassCount.ToString();
                        AppendConsole($"{NowStamp()} [物品] {kind} / {normalized}  (PASS)");
                        txtItem.Clear(); txtItem.Focus();
                    }
                    catch (SQLiteException ex)
                    {
                        try { tx.Rollback(); } catch { }
                        SetStatus("NG - 寫入失敗（可能重覆/鎖定）：" + ex.Message);
                        try { SystemSounds.Hand.Play(); } catch { }
                    }
                    catch (Exception ex)
                    {
                        try { tx.Rollback(); } catch { }
                        SetStatus("NG - 寫入失敗：" + ex.Message);
                        try { SystemSounds.Hand.Play(); } catch { }
                    }
                }
            }
        }


        // ────────────── 匯入（單一按鈕：Excel or CSV） ──────────────
        private void ImportFromFile()
        {
            using (var ofd = new OpenFileDialog())
            {
                ofd.Title = "選擇 Excel 或 CSV";
                ofd.Filter = "Excel 檔 (*.xlsx;*.xls)|*.xlsx;*.xls|CSV 檔 (*.csv)|*.csv|所有檔案 (*.*)|*.*";
                if (ofd.ShowDialog() != DialogResult.OK) return;

                string ext = Path.GetExtension(ofd.FileName).ToLowerInvariant();
                if (ext == ".csv")
                {
                    ImportCellsFromCsv(ofd.FileName);
                }
                else
                {
                    ImportFromExcel(ofd.FileName);
                }
            }
        }

        // CSV → 電芯（沿用既有邏輯：B~G 欄）
        private void ImportCellsFromCsv(string csvPath)
        {
            int ok = 0, dup = 0, bad = 0, lineNo = 0;

            // 1) 設定進度條上限（以檔案行數為準）
            int total;
            try
            {
                total = File.ReadLines(csvPath).Count();  // 若檔案極大可改估算或改為不定進度
            }
            catch
            {
                total = 0; // 失敗就不顯示百分比，仍會在每行 StepProgress() 時更新（可視需要改為 Marquee）
            }
            BeginProgress(total, $"匯入 CSV {Path.GetFileName(csvPath)}");

            try
            {
                using (var sr = new StreamReader(csvPath, Encoding.UTF8))
                using (var conn = new SQLiteConnection(ConnStr))
                {
                    conn.Open();
                    using (var tx = conn.BeginTransaction())
                    {
                        string line;
                        while ((line = sr.ReadLine()) != null)
                        {
                            lineNo++;

                            // 進度推進（不論此行是否為空/標題/無效，都先推進）
                            StepProgress();

                            if (line.Length > 0 && line[0] == '\uFEFF')
                                line = line.Substring(1);
                            if (string.IsNullOrWhiteSpace(line))
                                continue;

                            var cols = ParseCsvLine(line);
                            if (AllEmpty(cols)) continue;
                            if (IsHeaderRow(cols)) continue;

                            if (cols.Length < 7)
                            {
                                bad++;
                                AppendConsole($"{NowStamp()} [匯入CSV][第{lineNo}行] 欄位不足：{line}");
                                continue;
                            }

                            string code = cols[1].Trim(); // B
                            string mahStr = cols[2].Trim(); // C
                            string ocvStr = cols[3].Trim(); // D
                            string riStr = cols[4].Trim(); // E
                            string boxsn = string.IsNullOrWhiteSpace(cols[5]) ? "0" : cols[5].Trim(); // F
                            string palletsn = string.IsNullOrWhiteSpace(cols[6]) ? "0" : cols[6].Trim(); // G

                            if (string.IsNullOrWhiteSpace(code))
                            {
                                bad++;
                                AppendConsole($"{NowStamp()} [匯入CSV][第{lineNo}行] 條碼為空：{line}");
                                continue;
                            }

                            // 數值正規化與解析
                            ocvStr = ocvStr.Replace(',', '.');
                            riStr = riStr.Replace(',', '.');
                            mahStr = mahStr.Replace(",", "");

                            if (!int.TryParse(mahStr, out int mah)) 
                            { 
                                bad++; 
                                AppendConsole($"{NowStamp()} [匯入CSV][第{lineNo}行] 容量(mAh) 解析失敗：\"{mahStr}\""); 
                                continue; 
                            }
                            if (!double.TryParse(ocvStr, NumberStyles.Any, CultureInfo.InvariantCulture, out double ocv)) 
                            { 
                                bad++;
                                AppendConsole($"{NowStamp()} [匯入CSV][第{lineNo}行] OCV 解析失敗：\"{ocvStr}\"");
                                continue; 
                            }
                            if (!double.TryParse(riStr, NumberStyles.Any, CultureInfo.InvariantCulture, out double ri)) 
                            { 
                                bad++;
                                AppendConsole($"{NowStamp()} [匯入CSV][第{lineNo}行] Ri 解析失敗：\"{riStr}\"");
                                continue; 
                            }

                            // 重碼檢查
                            if (CellExists(conn, code))
                            {
                                dup++;
                                continue;
                            }

                            // 寫入 DB（cells 與事件 JSON）
                            InsertCell(conn, DateTime.Now, code, mah, ocv, ri, boxsn, palletsn);
                            InsertEventJson(conn, DateTime.Now, 0, BuildCellJson(code, mah, ocv, ri, boxsn, palletsn));
                            ok++;
                        }

                        tx.Commit();
                    }
                }

                AppendConsole($"{NowStamp()} [匯入CSV] 成功 {ok} 筆，重覆 {dup} 筆，錯誤 {bad} 筆。");
                SetStatus($"匯入完成：成功 {ok} / 重覆 {dup} / 錯誤 {bad}");
            }
            catch (Exception ex)
            {
                SetStatus("匯入CSV失敗：" + ex.Message);
                try { SystemSounds.Hand.Play(); } catch { }
            }
            finally
            {
                EndProgress();
            }
        }


        // Excel → 自動判斷 Cells / Gateway
        private void ImportFromExcel(string xlsPath)
        {
            Task.Run(() =>
            {
                try
                {
                    DoImportFromExcel(xlsPath); // 把原本的程式搬到新方法
                }
                catch (Exception ex)
                {
                    AppendConsole($"{NowStamp()} 匯入XLS失敗：{ex.Message}");
                    SetStatus("匯入XLS失敗");
                }
            });
        }

        private void DoImportFromExcel(string xlsPath)
        {
            if (!_xlsEncodingReady)
            {
                Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
                _xlsEncodingReady = true;
            }

            int totalOk = 0, totalDup = 0, totalBad = 0, totalSheets = 0;

            using (var fs = File.Open(xlsPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var reader = ExcelReaderFactory.CreateReader(fs))
            {
                var ds = reader.AsDataSet(new ExcelDataSetConfiguration
                {
                    UseColumnDataType = false,
                    ConfigureDataTable = _ => new ExcelDataTableConfiguration { UseHeaderRow = true }
                });

                foreach (DataTable sheet in ds.Tables)
                {
                    totalSheets++;
                    var kind = DetectSheetKind(sheet);

                    switch (kind)
                    {
                        case SheetKind.Gateway:
                            ImportGatewaySheet(sheet, ref totalOk, ref totalDup, ref totalBad);
                            break;
                        case SheetKind.Cells:
                            ImportCellsSheet(sheet, ref totalOk, ref totalDup, ref totalBad);
                            break;
                        default:
                            AppendConsole($"{NowStamp()} [匯入XLS][{sheet.TableName}] 無法判斷表格型別，已略過。");
                            break;
                    }
                }
            }

            // UI 更新要用 Invoke
            this.Invoke(new Action(() =>
            {
                SetStatus($"匯入完成（共 {totalSheets} 個工作表）：成功 {totalOk} / 重覆 {totalDup} / 錯誤 {totalBad}");
            }));
        }


        // ── 自動判斷（可擴充） ──────────────────────
        private enum SheetKind { Unknown, Cells, Gateway }

        /// <summary>
        /// 依標題自動判斷：含 SERIAL_NUMBER(+ PALLET/CARTON) → Gateway；
        /// 或含 mah/ocv/ri(+ code/sn) → Cells；其餘 Unknown。
        /// </summary>
        private SheetKind DetectSheetKind(DataTable sheet)
        {
            if (sheet == null || sheet.Columns.Count == 0)
                return SheetKind.Unknown;

            var heads = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (DataColumn c in sheet.Columns)
                heads.Add(NormalizeHeaderKey(c.ColumnName));

            // 小工具: 確認表頭是否存在
            bool Has(params string[] names)
            {
                foreach (var n in names)
                {
                    if (heads.Contains(NormalizeHeaderKey(n)))
                        return true;
                }
                return false;
            }

            // Gateway 指標：序號 + (棧板或外箱)
            if (Has("SERIAL_NUMBER", "SERIAL NUMBER", "SERIAL_NO", "SERIAL NO", "SN") &&
               (Has("PALLET_NO", "PALLET NO", "PALLET", "棧板", "栈板") ||
                Has("CARTON_NO", "CARTON NO", "BOX", "BOXNO", "CARTON", "箱號", "箱号")))
                return SheetKind.Gateway;

            // Cells 指標：條碼/序號 + 容量 + OCV + RI
            if (Has("CODE", "BARCODE", "條碼", "条码", "SN", "CELLSN") &&
                (Has("MAH", "CAPACITY", "容量", "容量MAH")) &&
                (Has("OCV", "OCVMV", "電壓", "电压")) &&
                (Has("RI", "RIMOHM", "內阻", "内阻")))
                return SheetKind.Cells;

            return SheetKind.Unknown;
        }



        // Gateway Sheet 實作
        private void ImportGatewaySheet(DataTable sheet, ref int totalOk, ref int totalDup, ref int totalBad)
        {
            int ok = 0, dup = 0, bad = 0, rowNo = 0;

            int colSN = FindColumn(sheet, "SERIAL_NUMBER", "SERIAL NUMBER", "SERIAL_NO", "SERIAL NO", "SN");
            int colPallet = FindColumn(sheet, "PALLET_NO", "PALLET NO", "PALLET");
            int colCarton = FindColumn(sheet, "CARTON_NO", "CARTON NO", "BOX", "BOXNO", "CARTON");
            if (colSN < 0) { AppendConsole($"{NowStamp()} [匯入XLS][{sheet.TableName}] 找不到必要欄位：SERIAL_NUMBER / SN"); return; }

            using (var conn = new SQLiteConnection(ConnStr))
            {
                conn.Open();
                using (var tx = conn.BeginTransaction())
                {
                    foreach (DataRow r in sheet.Rows)
                    {
                        rowNo++;
                        string sn = (r[colSN]?.ToString() ?? "").Trim();
                        string pallet = (colPallet >= 0 ? r[colPallet]?.ToString() : null) ?? "0";
                        string carton = (colCarton >= 0 ? r[colCarton]?.ToString() : null) ?? "0";
                        if (string.IsNullOrWhiteSpace(sn)) { bad++; continue; }

                        string kind, normalized, reason;
                        if (!TryNormalizeAndClassify(sn, out kind, out normalized, out reason) || kind != "Gateway")
                        {
                            if (!TryNormalizeGateway(sn, out normalized, out reason))
                            {
                                bad++; AppendConsole($"{NowStamp()} [匯入XLS][{sheet.TableName}] 第{rowNo}行 SN無效：{sn}，{reason}");
                                continue;
                            }
                            kind = "Gateway";
                        }

                        // 重要：全部用同一個 conn
                        if (ExistsItemGlobal(conn, normalized)) { dup++; continue; }
                        if (ExistsItemInBox(conn, kind, carton, normalized)) { dup++; continue; }
                        if (BoxHasOtherKind(conn, carton, kind))
                        {
                            bad++; AppendConsole($"{NowStamp()} [匯入XLS][{sheet.TableName}] 第{rowNo}行 混箱：{carton} 已有其他類型");
                            continue;
                        }

                        try
                        {
                            InsertRowByKind(conn, "Gateway", DateTime.Now, 0, carton, normalized);

                            // 事件 JSON 也走同一個 conn
                            var payload = new { sn = normalized, mah = "0", ocv = "0", ri = "0", boxsn = carton, palletsn = pallet };
                            InsertEventJson(conn, DateTime.Now, 0, JsonConvert.SerializeObject(payload));
                            ok++;
                        }
                        catch (SQLiteException)
                        {
                            dup++;
                        }
                        catch (Exception ex)
                        {
                            bad++; AppendConsole($"{NowStamp()} [匯入XLS][{sheet.TableName}] 第{rowNo}行 寫入失敗：{ex.Message}");
                        }
                    }
                    tx.Commit();
                }
            }

            totalOk += ok; totalDup += dup; totalBad += bad;
            AppendConsole($"{NowStamp()} [匯入XLS][{sheet.TableName}] Gateway 成功 {ok}，重覆 {dup}，錯誤 {bad}");
        }


        // Cells Sheet 實作（欄位名具容錯）        
        private void ImportCellsSheet(DataTable sheet, ref int totalOk, ref int totalDup, ref int totalBad)
        {
            int ok = 0, dup = 0, bad = 0;

            // 1) 尋找欄位（支援多種寫法）
            int colCode = FindColumn(sheet, "CODE", "BARCODE", "條碼", "条码", "SN", "CELLSN");
            int colMah = FindColumn(sheet, "MAH", "CAPACITY", "容量", "容量MAH");
            int colOcv = FindColumn(sheet, "OCV", "OCV(mV)", "OCVMV", "電壓", "电压");
            int colRi = FindColumn(sheet, "RI", "RI(mohm)", "RIMOHM", "內阻", "内阻");
            int colBox = FindColumn(sheet, "BOXSN", "BOX", "CARTON_NO", "CARTON NO", "箱號", "箱号");
            int colPallet = FindColumn(sheet, "PALLETSN", "PALLET_NO", "PALLET NO", "PALLET", "棧板", "栈板");

            if (colCode < 0 || colMah < 0 || colOcv < 0 || colRi < 0)            {
                
                AppendConsole($"{NowStamp()} [匯入XLS][{sheet.TableName}] Cells 欄位不足（code/mah/ocv/ri）");
                return;
            }

            // 2) 設定進度條：資料列數 = Rows.Count - 1（跳過標題）
            int totalRows = Math.Max(0, sheet.Rows.Count - 1);
            BeginProgress(totalRows, $"匯入 {sheet.TableName}");

            try
            {
                using (var conn = new SQLiteConnection(ConnStr))
                {
                    conn.Open();
                    using (var tx = conn.BeginTransaction())
                    {
                        for (int i = 0; i < sheet.Rows.Count; i++) 
                        {
                            DataRow r = sheet.Rows[i];

                            string code = (r[colCode]?.ToString() ?? "").Trim();
                            string mahStr = (r[colMah]?.ToString() ?? "").Trim().Replace(",", "");
                            string ocvStr = (r[colOcv]?.ToString() ?? "").Trim().Replace(',', '.');
                            string riStr = (r[colRi]?.ToString() ?? "").Trim().Replace(',', '.');
                            string boxsn = (colBox >= 0 ? r[colBox]?.ToString() : null) ?? "0";
                            string palletsn = (colPallet >= 0 ? r[colPallet]?.ToString() : null) ?? "0";

                            // 空列 / 無條碼 → 略過
                            if (string.IsNullOrWhiteSpace(code))
                            {
                                StepProgress();
                                continue;
                            }

                            // 解析數值（失敗則視為壞筆）
                            if (!int.TryParse(mahStr, out int mah))
                            {
                                bad++; StepProgress(); continue;
                            }
                            if (!double.TryParse(ocvStr, NumberStyles.Any, CultureInfo.InvariantCulture, out double ocv))
                            {
                                bad++; StepProgress(); continue;
                            }
                            if (!double.TryParse(riStr, NumberStyles.Any, CultureInfo.InvariantCulture, out double ri))
                            {
                                bad++; StepProgress(); continue;
                            }

                            // 重碼檢查
                            if (CellExists(conn, code))
                            {
                                dup++; StepProgress(); continue;
                            }

                            // 寫入 cells
                            try
                            {
                                InsertCell(conn, DateTime.Now, code, mah, ocv, ri, boxsn, palletsn);
                                // 事件 JSON（統一格式）
                                InsertEventJson(conn, DateTime.Now, 0, BuildCellJson(code, mah, ocv, ri, boxsn, palletsn));
                                ok++;
                            }
                            catch (SQLiteException)
                            {
                                // 多半是唯一鍵衝突
                                dup++;
                            }
                            catch
                            {
                                bad++;
                            }

                            StepProgress();
                        }

                        tx.Commit();
                    }
                }

                totalOk += ok;
                totalDup += dup;
                totalBad += bad;

                AppendConsole($"{NowStamp()} [匯入XLS][{sheet.TableName}] Cells 成功 {ok}，重覆 {dup}，錯誤 {bad}");
            }
            catch (Exception ex)
            {
                AppendConsole($"{NowStamp()} [匯入XLS][{sheet.TableName}] 例外：{ex.Message}");
                SetStatus("匯入發生例外（詳見下方 Console）。");
            }
            finally
            {
                EndProgress();
            }
        }


        // DataTable 欄位尋找（不分大小寫，忽略底線/多空白）
        private static int FindColumn(DataTable dt, params string[] names)
        {
            if (dt == null || dt.Columns.Count == 0) return -1;

            var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < dt.Columns.Count; i++)
            {
                var key = NormalizeHeaderKey(dt.Columns[i].ColumnName);   
                if (!map.ContainsKey(key)) map[key] = i;
            }

            foreach (var n in names)
            {
                var key = NormalizeHeaderKey(n);                           
                if (map.TryGetValue(key, out int idx)) return idx;
            }
            return -1;
        }

        
        // ────────────── 上傳（cells + 四張 items_*） ──────────────
        private async Task UploadPendingItemsToApiAsync()
        {            
            var rows = GetPendingRows();
            int total = rows.Count;
            if (rows.Count == 0)
            {
                SetStatus("無待上傳資料。");
                return;
            }
            AppendConsole($"{NowStamp()} [上傳] 資料上傳中，共 {total} 筆待上傳…");
            // 開始進度條（只顯示進度，不逐筆列印）
            BeginProgress(rows.Count, "上傳資料");

            int ok = 0, dup = 0, fail = 0;

            try
            {
                foreach (var r in rows)
                {
                    // 取得端點
                    if (!UploadUrlMap.TryGetValue(r.Table, out string url) || string.IsNullOrWhiteSpace(url))
                    {
                        fail++;
                        StepProgress();
                        continue;
                    }

                    // 組 payload
                    object payload;
                    if (r.Table == "cells")
                    {
                        payload = new
                        {
                            sn = r.ItemSn,
                            mah = string.IsNullOrWhiteSpace(r.Mah) ? "0" : r.Mah.Trim(),
                            ocv = ToOcvString(r.Ocv),
                            ri = ToRiString(r.Ri),
                            boxsn = string.IsNullOrWhiteSpace(r.BoxSn) ? "0" : r.BoxSn,
                            palletsn = string.IsNullOrWhiteSpace(r.PalletSn) ? "0" : r.PalletSn
                        };
                    }
                    else
                    {
                        payload = new { ts = r.Ts, boxsn = r.BoxSn, itemsn = r.ItemSn };
                    }

                    // 送出
                    try
                    {
                        string json = Newtonsoft.Json.JsonConvert.SerializeObject(payload);
                        using (var content = new StringContent(json, Encoding.UTF8, "application/json"))
                        {
                            var resp = await http.PostAsync(url, content).ConfigureAwait(false);

                            if ((int)resp.StatusCode >= 200 && (int)resp.StatusCode < 300)
                            {
                                // 成功
                                MarkItemUploaded(r.Table, r.Id);
                                ok++;
                            }
                            else if ((int)resp.StatusCode == 409)
                            {
                                // 重覆資料：一律視為非錯誤，並標記 uploaded，避免反覆上傳
                                MarkItemUploaded(r.Table, r.Id);
                                dup++;
                            }
                            else
                            {
                                // 其他狀態碼 → 失敗
                                fail++;
                            }
                        }
                    }
                    catch
                    {
                        // 通訊或序列化等例外 → 失敗
                        fail++;
                    }
                    finally
                    {
                        StepProgress();
                    }
                }
            }
            finally
            {
                EndProgress();
            }

            // 結果只顯示總結
            SetStatus($"上傳完成：成功 {ok} / 重覆 {dup} / 失敗 {fail}");
        }


        private async Task<bool> PostJsonAndMarkAsync(string url, object payload, string table, long id, string box, string item, bool treat409AsOk)
        {
            string json = JsonConvert.SerializeObject(payload);
            using (var content = new StringContent(json, Encoding.UTF8, "application/json"))
            {
                var resp = await http.PostAsync(url, content).ConfigureAwait(false);
                string body = "";
                try { body = await resp.Content.ReadAsStringAsync().ConfigureAwait(false); } catch { }

                if (resp.IsSuccessStatusCode || (treat409AsOk && (int)resp.StatusCode == 409))
                {
                    if ((int)resp.StatusCode == 409)
                        //AppendConsole($"{NowStamp()} [檔案已存在] {table}#{id} ({box}/{item}) {body}");
                        AppendConsole($"{NowStamp()} [檔案已存在]");
                    MarkItemUploaded(table, id);
                    return true;
                }

                AppendConsole($"{NowStamp()} [上傳NG] {table}#{id} ({box}/{item}) HTTP {(int)resp.StatusCode} {resp.ReasonPhrase} {body}");
                return false;
            }
        }

        // ────────────── 撈待上傳資料（合併） ──────────────
        private List<PendingRow> GetPendingRows()
        {
            var list = new List<PendingRow>();
            using (var conn = new SQLiteConnection(ConnStr))
            {
                conn.Open();
                using (var cmd = conn.CreateCommand())
                {
                    cmd.CommandText = @"
SELECT 'cells' AS tbl, id, ts, boxsn AS box, code AS item,
       CAST(mah AS TEXT), CAST(ocv AS TEXT), CAST(ri AS TEXT), palletsn
FROM cells WHERE uploaded=0
UNION ALL
SELECT 'items_bms', id, ts, box_sn, item_sn, NULL, NULL, NULL, NULL
FROM items_bms WHERE uploaded=0
UNION ALL
SELECT 'items_cap', id, ts, box_sn, item_sn, NULL, NULL, NULL, NULL
FROM items_cap WHERE uploaded=0
UNION ALL
SELECT 'items_led', id, ts, box_sn, item_sn, NULL, NULL, NULL, NULL
FROM items_led WHERE uploaded=0
UNION ALL
SELECT 'items_gw', id, ts, box_sn, item_sn, NULL, NULL, NULL, NULL
FROM items_gw WHERE uploaded=0
ORDER BY 2 ASC;";
                    using (var rd = cmd.ExecuteReader())
                    {
                        while (rd.Read())
                        {
                            list.Add(new PendingRow
                            {
                                Table = rd.GetString(0),
                                Id = rd.GetInt64(1),
                                Ts = rd.GetString(2),
                                BoxSn = rd.GetString(3),
                                ItemSn = rd.GetString(4),
                                Mah = rd.IsDBNull(5) ? null : rd.GetString(5),
                                Ocv = rd.IsDBNull(6) ? null : rd.GetString(6),
                                Ri = rd.IsDBNull(7) ? null : rd.GetString(7),
                                PalletSn = rd.IsDBNull(8) ? null : rd.GetString(8),
                            });
                        }
                    }
                }
            }
            return list;
        }

        // ────────────── DB/工具 ──────────────
        private bool CellExists(SQLiteConnection conn, string code)
        {
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = "SELECT COUNT(1) FROM cells WHERE code=@c;";
                cmd.Parameters.AddWithValue("@c", code);
                return Convert.ToInt32(cmd.ExecuteScalar()) > 0;
            }
        }

        private void InsertCell(SQLiteConnection conn, DateTime ts, string code, int mah, double ocv, double ri, string boxsn, string palletsn)
        {
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = @"
INSERT INTO cells(ts, uploaded, code, mah, ocv, ri, boxsn, palletsn)
VALUES(@ts, 0, @code, @mah, @ocv, @ri, @box, @pallet);";
                cmd.Parameters.AddWithValue("@ts", ts.ToString("yyyy-MM-dd HH:mm:ss"));
                cmd.Parameters.AddWithValue("@code", code);
                cmd.Parameters.AddWithValue("@mah", mah);
                cmd.Parameters.AddWithValue("@ocv", ocv);
                cmd.Parameters.AddWithValue("@ri", ri);
                cmd.Parameters.AddWithValue("@box", boxsn ?? "0");
                cmd.Parameters.AddWithValue("@pallet", palletsn ?? "0");
                cmd.ExecuteNonQuery();
            }
        }

        private string BuildCellJson(string code, int mah, double ocv, double ri, string boxsn, string palletsn)
        {
            var obj = new
            {
                sn = code,
                mah = mah.ToString(CultureInfo.InvariantCulture),
                ocv = ocv.ToString(CultureInfo.InvariantCulture),
                ri = ri.ToString(CultureInfo.InvariantCulture),
                boxsn = string.IsNullOrWhiteSpace(boxsn) ? "0" : boxsn,
                palletsn = string.IsNullOrWhiteSpace(palletsn) ? "0" : palletsn
            };
            return JsonConvert.SerializeObject(obj);
        }

        private void InsertRowByKind(SQLiteConnection conn, string kind, DateTime ts, int uploaded, string boxSn, string itemSn)
        {
            string table = kind == "BMS" ? "items_bms" :
                           kind == "CAP" ? "items_cap" :
                           kind == "LED" ? "items_led" : "items_gw";

            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = $"INSERT INTO {table}(ts, uploaded, box_sn, item_sn) VALUES(@ts,@up,@b,@i);";
                cmd.Parameters.AddWithValue("@ts", ts.ToString("yyyy-MM-dd HH:mm:ss"));
                cmd.Parameters.AddWithValue("@up", uploaded);
                cmd.Parameters.AddWithValue("@b", boxSn);
                cmd.Parameters.AddWithValue("@i", itemSn);
                cmd.ExecuteNonQuery();
            }
        }

        private bool ExistsItemInBox(SQLiteConnection conn, string kind, string boxSn, string itemSn)
        {
            string table = kind == "BMS" ? "items_bms" :
                           kind == "CAP" ? "items_cap" :
                           kind == "LED" ? "items_led" : "items_gw";
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = $"SELECT COUNT(1) FROM {table} WHERE box_sn=@b AND item_sn=@i;";
                cmd.Parameters.AddWithValue("@b", boxSn);
                cmd.Parameters.AddWithValue("@i", itemSn);
                return Convert.ToInt32(cmd.ExecuteScalar()) > 0;
            }
        }

        private bool ExistsItemGlobal(SQLiteConnection conn, string itemSn)
        {
            string[] tables = { "items_bms", "items_cap", "items_led", "items_gw" };
            foreach (var tbl in tables)
            {
                using (var cmd = conn.CreateCommand())
                {
                    cmd.CommandText = $"SELECT COUNT(1) FROM {tbl} WHERE item_sn=@i;";
                    cmd.Parameters.AddWithValue("@i", itemSn);
                    if (Convert.ToInt32(cmd.ExecuteScalar()) > 0) return true;
                }
            }
            return false;
        }

        private bool BoxHasOtherKind(SQLiteConnection conn, string boxSn, string newKind)
        {
            string skip = newKind == "BMS" ? "items_bms" :
                          newKind == "CAP" ? "items_cap" :
                          newKind == "LED" ? "items_led" : "items_gw";

            string[] tables = { "items_bms", "items_cap", "items_led", "items_gw" };
            foreach (var tbl in tables)
            {
                if (tbl == skip) continue;
                using (var cmd = conn.CreateCommand())
                {
                    cmd.CommandText = $"SELECT COUNT(1) FROM {tbl} WHERE box_sn=@b;";
                    cmd.Parameters.AddWithValue("@b", boxSn);
                    if (Convert.ToInt32(cmd.ExecuteScalar()) > 0) return true;
                }
            }
            return false;
        }

        private void InsertEventJson(DateTime ts, int uploaded, string payloadJson)
        {
            using (var conn = new SQLiteConnection(ConnStr))
            {
                conn.Open();
                InsertEventJson(conn, ts, uploaded, payloadJson);
            }
        }
        private void InsertEventJson(SQLiteConnection conn, DateTime ts, int uploaded, string payloadJson)
        {
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = @"
INSERT INTO events_json(ts, uploaded, payload_json)
VALUES(@ts, @uploaded, @json);";
                cmd.Parameters.AddWithValue("@ts", ts.ToString("yyyy-MM-dd HH:mm:ss"));
                cmd.Parameters.AddWithValue("@uploaded", uploaded);
                cmd.Parameters.AddWithValue("@json", payloadJson ?? "{}");
                cmd.ExecuteNonQuery();
            }
        }

        private void MarkItemUploaded(string table, long id)
        {
            using (var conn = new SQLiteConnection(ConnStr))
            {
                conn.Open();
                using (var cmd = conn.CreateCommand())
                {
                    cmd.CommandText = $"UPDATE {table} SET uploaded = 1 WHERE id = @id;";
                    cmd.Parameters.AddWithValue("@id", id);
                    cmd.ExecuteNonQuery();
                }
            }
        }

        private void EnsureDatabase()
        {
            bool newDb = !File.Exists(DbPath);
            if (newDb) SQLiteConnection.CreateFile(DbPath);

            using (var conn = new SQLiteConnection(ConnStr))
            {
                conn.Open();
                using (var cmd = conn.CreateCommand())
                {
                    cmd.CommandText = @"
CREATE TABLE IF NOT EXISTS items_bms (
  id        INTEGER PRIMARY KEY AUTOINCREMENT,
  ts        TEXT    NOT NULL,
  uploaded  INTEGER NOT NULL DEFAULT 0,
  box_sn    TEXT    NOT NULL CHECK (box_sn <> ''),
  item_sn   TEXT    NOT NULL
);
CREATE UNIQUE INDEX IF NOT EXISTS ux_bms_box_item ON items_bms(box_sn, item_sn);

CREATE TABLE IF NOT EXISTS items_cap (
  id        INTEGER PRIMARY KEY AUTOINCREMENT,
  ts        TEXT    NOT NULL,
  uploaded  INTEGER NOT NULL DEFAULT 0,
  box_sn    TEXT    NOT NULL CHECK (box_sn <> ''),
  item_sn   TEXT    NOT NULL
);
CREATE UNIQUE INDEX IF NOT EXISTS ux_cap_box_item ON items_cap(box_sn, item_sn);

CREATE TABLE IF NOT EXISTS items_led (
  id        INTEGER PRIMARY KEY AUTOINCREMENT,
  ts        TEXT    NOT NULL,
  uploaded  INTEGER NOT NULL DEFAULT 0,
  box_sn    TEXT    NOT NULL CHECK (box_sn <> ''),
  item_sn   TEXT    NOT NULL
);
CREATE UNIQUE INDEX IF NOT EXISTS ux_led_box_item ON items_led(box_sn, item_sn);

CREATE TABLE IF NOT EXISTS items_gw (
  id        INTEGER PRIMARY KEY AUTOINCREMENT,
  ts        TEXT    NOT NULL,
  uploaded  INTEGER NOT NULL DEFAULT 0,
  box_sn    TEXT    NOT NULL CHECK (box_sn <> ''),
  item_sn   TEXT    NOT NULL
);
CREATE UNIQUE INDEX IF NOT EXISTS ux_gw_box_item ON items_gw(box_sn, item_sn);

CREATE TABLE IF NOT EXISTS events_json (
  id           INTEGER PRIMARY KEY AUTOINCREMENT,
  ts           TEXT    NOT NULL,
  uploaded     INTEGER NOT NULL DEFAULT 0,
  payload_json TEXT    NOT NULL
);
CREATE INDEX IF NOT EXISTS ix_events_uploaded ON events_json(uploaded);

CREATE TABLE IF NOT EXISTS cells (
  id         INTEGER PRIMARY KEY AUTOINCREMENT,
  ts         TEXT    NOT NULL,
  uploaded   INTEGER NOT NULL DEFAULT 0,
  code       TEXT    NOT NULL,
  mah        INTEGER NOT NULL,
  ocv        REAL    NOT NULL,
  ri         REAL    NOT NULL,
  boxsn      TEXT    NOT NULL,
  palletsn   TEXT    NOT NULL
);
CREATE UNIQUE INDEX IF NOT EXISTS ux_cells_code ON cells(code);
";
                    cmd.ExecuteNonQuery();
                }
            }

            // 舊庫可能缺 cells.uploaded → 嘗試補欄
            try
            {
                using (var conn2 = new SQLiteConnection(ConnStr))
                {
                    conn2.Open();
                    using (var cmd2 = conn2.CreateCommand())
                    {
                        cmd2.CommandText = "ALTER TABLE cells ADD COLUMN uploaded INTEGER NOT NULL DEFAULT 0;";
                        cmd2.ExecuteNonQuery();
                    }
                }
            }
            catch { }

            EnsureUniqueItemIndexForAllTables();
        }

        private void EnsureUniqueItemIndexForAllTables()
        {
            TryCreateUniqueItemIndex("items_bms", "ux_bms_item");
            TryCreateUniqueItemIndex("items_cap", "ux_cap_item");
            TryCreateUniqueItemIndex("items_led", "ux_led_item");
            TryCreateUniqueItemIndex("items_gw", "ux_gw_item");
        }

        private void TryCreateUniqueItemIndex(string table, string indexName)
        {
            using (var conn = new SQLiteConnection(ConnStr))
            {
                conn.Open();
                using (var cmd = conn.CreateCommand())
                {
                    try
                    {
                        cmd.CommandText = $"CREATE UNIQUE INDEX IF NOT EXISTS {indexName} ON {table}(item_sn);";
                        cmd.ExecuteNonQuery();
                    }
                    catch (SQLiteException)
                    {
                        int removed = DeduplicateItemSn(table);
                        AppendConsole($"{NowStamp()} [DB] {table} 已移除 {removed} 筆重覆 item_sn。");
                        cmd.CommandText = $"CREATE UNIQUE INDEX IF NOT EXISTS {indexName} ON {table}(item_sn);";
                        cmd.ExecuteNonQuery();
                    }
                }
            }
        }

        private int DeduplicateItemSn(string table)
        {
            using (var conn = new SQLiteConnection(ConnStr))
            {
                conn.Open();
                using (var tx = conn.BeginTransaction())
                using (var cmd = conn.CreateCommand())
                {
                    cmd.CommandText = $"DELETE FROM {table} WHERE rowid NOT IN ( SELECT MIN(rowid) FROM {table} GROUP BY item_sn );";
                    int affected = cmd.ExecuteNonQuery();
                    tx.Commit();
                    return affected;
                }
            }
        }

        // 格式工具
        private static string ToOcvString(string s)
        {
            s = (s ?? "").Trim().Replace(',', '.');
            if (double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out var v))
                return v.ToString("0.00", CultureInfo.InvariantCulture);
            return "0.00";
        }
        private static string ToRiString(string s)
        {
            s = (s ?? "").Trim().Replace(',', '.');
            if (double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out var v))
                return v.ToString("0.0000", CultureInfo.InvariantCulture);
            return "0.0000";
        }

        // CSV 工具
        private static string[] ParseCsvLine(string line)
        {
            var result = new List<string>();
            var sb = new StringBuilder();
            bool inQuotes = false;

            foreach (char ch in line)
            {
                if (ch == '\"')
                {
                    inQuotes = !inQuotes;
                }
                else if (ch == ',' && !inQuotes)
                {
                    result.Add(sb.ToString()); sb.Clear();
                }
                else sb.Append(ch);
            }
            result.Add(sb.ToString());
            return result.ToArray();
        }
        private static bool AllEmpty(string[] cols)
        {
            foreach (var s in cols) if (!string.IsNullOrWhiteSpace(s)) return false;
            return true;
        }
        private bool IsHeaderRow(string[] cols)
        {
            if (cols == null || cols.Length < 4) return false;
            var joined = string.Join(",", cols).ToLowerInvariant();
            return joined.Contains("條碼") ||
                   joined.Contains("serial") ||
                   joined.Contains("容量") ||
                   joined.Contains("mah") ||
                   joined.Contains("ocv") ||
                   joined.Contains("ri");
        }

        // 規則/清空/輸出
        private static string Sanitize(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return string.Empty;
            var sb = new StringBuilder(s.Length);
            foreach (char ch in s.Trim())
            {
                if (char.IsLetterOrDigit(ch) || ch == '-' || ch == '_' || ch == '#' || ch == '/' || ch == ':') sb.Append(ch);
                else if (char.IsWhiteSpace(ch)) sb.Append(' ');
            }
            return sb.ToString().Trim();
        }
        private static string NowStamp() => DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");

        private void ClearAll(bool includeConsole)
        {
            txtBox.Clear(); txtItem.Clear();
            if (includeConsole) txtConsole.Clear();
            _currentBox = "";
            _scanPassCount = 0;
            txtNumber.Text = "0";
            txtBox.Focus();
            SetStatus("已清空，請輸入外箱序號");
        }
        private void AppendConsole(string line)
        {
            if (string.IsNullOrEmpty(line)) return;
            if (txtConsole.InvokeRequired)
                txtConsole.Invoke(new Action(() => { txtConsole.AppendText(line + Environment.NewLine); txtConsole.ScrollToCaret(); }));
            else { txtConsole.AppendText(line + Environment.NewLine); txtConsole.ScrollToCaret(); }
        }
        private void SetStatus(string msg)
        {
            if (lblStatus.InvokeRequired)
                lblStatus.Invoke(new Action(() => { lblStatus.Text = msg; lblStatus.Visible = true; lblStatus.BringToFront(); lblStatus.Refresh(); }));
            else { lblStatus.Text = msg; lblStatus.Visible = true; lblStatus.BringToFront(); lblStatus.Refresh(); }
        }

        // 規則判斷
        private static bool TryNormalizeAndClassify(string input, out string kind, out string normalizedSn, out string reason)
        {
            kind = string.Empty; normalizedSn = string.Empty; reason = string.Empty;

            Match m = ReBms.Match(input);
            if (m.Success) { kind = "BMS"; normalizedSn = input; return true; }

            m = ReCap.Match(input);
            if (m.Success) { kind = "CAP"; normalizedSn = input; return true; }

            m = ReLed.Match(input);
            if (m.Success)
            {
                string mHex = m.Groups["m"].Value; int tmp;
                if (!TryHexMonth(mHex, out tmp)) { reason = "LED 月份需為 1~C 的十六進位。"; return false; }
                kind = "LED"; normalizedSn = input.ToUpperInvariant(); return true;
            }

            m = ReGwFrame.Match(input);
            if (m.Success)
            {
                string snCandidate = m.Groups["sn"].Value;
                if (!TryNormalizeGateway(snCandidate, out normalizedSn, out reason)) { reason = "Gateway S/N 無效：" + reason; return false; }
                kind = "Gateway"; return true;
            }

            if (TryNormalizeGateway(input, out normalizedSn, out reason)) { kind = "Gateway"; return true; }

            reason = "不符合任何編碼規則。";
            return false;
        }
        private static bool TryNormalizeGateway(string snCandidate, out string normalizedSn, out string reason)
        {
            normalizedSn = string.Empty; reason = string.Empty;

            Match mm = ReGwSnCore.Match(snCandidate);
            if (!mm.Success) { reason = "需為 220 + wwyy(4) + sssss(5) + run(6 hex)。"; return false; }

            string zzz = mm.Groups["zzz"].Value;
            string wwyy = mm.Groups["wwyy"].Value;
            string sssss = mm.Groups["sssss"].Value;
            string runHex = mm.Groups["run"].Value.ToUpperInvariant();

            normalizedSn = $"{zzz}{wwyy}{sssss}{runHex}";
            return true;
        }
        private static bool TryHexMonth(string hexChar, out int month)
        {
            month = 0;
            if (!int.TryParse(hexChar, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int val)) return false;
            if (val < 1 || val > 12) return false;
            month = val; return true;
        }
        /// <summary>
        /// 將欄位標題正規化為比對用 key：
        /// 1) Trim → 全大寫
        /// 2) 將底線轉空白、連續空白壓成一個
        /// 3) 去掉所有「非 中文/英數」的符號（括號、斜線、逗號…全拿掉）
        /// 例如： "RI (mohm)"、"RI(mohm)"、"ri" → "RI" 或 "RIMOHM"（視內容）
        /// </summary>
        private static string NormalizeHeaderKey(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
            string key = raw.Trim();

            // 移除括號與內容，例如 (mAh)、(mV)、(mohm)
            key = Regex.Replace(key, @"[\(\)（）]", "");
            key = key.Replace(" ", "")
                     .Replace("_", "")
                     .Replace("-", "");

            return key.ToUpperInvariant();
        }
        private void BeginProgress(int maximum, string caption = null)
        {
            if (maximum <= 0) { EndProgress(); return; }

            Action work = () =>
            {
                try
                {
                    if (!string.IsNullOrEmpty(caption))
                        //AppendConsole($"{NowStamp()} [{caption}] 開始，總筆數 {maximum}。");
                    progressBar.Minimum = 0;
                    progressBar.Maximum = maximum;
                    progressBar.Value = 0;
                    progressBar.Visible = true;
                    progressBar.Refresh();
                }
                catch { }
            };

            if (InvokeRequired) Invoke(work); else work();
        }

        private void StepProgress()
        {
            Action work = () =>
            {
                try
                {
                    if (progressBar.Visible && progressBar.Value < progressBar.Maximum)
                    {
                        progressBar.Value++;
                        // 每 N 筆資料讓 UI 重繪
                        if ((progressBar.Value % 200) == 0 || progressBar.Value == progressBar.Maximum)
                            progressBar.Refresh();
                    }
                }
                catch { }
            };

            if (InvokeRequired) Invoke(work); else work();
        }

        private void EndProgress()
        {
            Action work = () =>
            {
                try
                {
                    progressBar.Visible = false;
                    progressBar.Value = 0;
                }
                catch { }
            };

            if (InvokeRequired) Invoke(work); else work();
        }


    }
}
