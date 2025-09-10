using System;
using System.Collections.Generic;
using System.Data.SQLite; // System.Data.SQLite.Core
using System.IO;
using System.Media;
using System.Net.Http;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Drawing;
using System.Globalization;
using Newtonsoft.Json;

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
        private static readonly string ConnStr = $"Data Source={DbPath};Version=3;";

        private static readonly HttpClient http = new HttpClient() { Timeout = TimeSpan.FromSeconds(8) };

        // 後端 API base 與各表對應端點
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

        // == 上傳用 DTO ==
        private sealed class PendingRow
        {
            public string Table { get; set; }
            public long Id { get; set; }
            public string Ts { get; set; }
            public string BoxSn { get; set; }
            public string ItemSn { get; set; }

            // cells 專用（可為 null/空字串）
            public string Mah { get; set; }
            public string Ocv { get; set; }
            public string Ri { get; set; }
            public string PalletSn { get; set; }
        }

        public Form1()
        {
            InitializeComponent();
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            Directory.CreateDirectory(DataRoot);
            EnsureDatabase();

            try { txtBox.ImeMode = ImeMode.Disable; } catch { }
            try { txtItem.ImeMode = ImeMode.Disable; } catch { }

            txtBox.KeyDown += TxtBox_KeyDown_Sequential;
            txtItem.KeyDown += TxtItem_KeyDown_Validate;

            btnImport.Click += (_, __) => ImportCellsFromCsv();                 // 匯入 CSV → cells
            btnUpload.Click += async (_, __) => await UploadPendingItemsToApiAsync(); // 分流上傳
            btnClear.Click += (_, __) => { ClearAll(true); txtBox.Focus(); };

            this.Shown += Form1_Shown;

            SetStatus("就緒");
        }

        private void Form1_Shown(object sender, EventArgs e)
        {
            this.ActiveControl = txtBox;
            txtBox.SelectAll();
            SetStatus("就緒");
        }

        // ============ 掃描流程 ============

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

            _currentBox = box;
            AppendConsole($"{NowStamp()} [外箱] {box}");
            SetStatus("外箱已輸入，請輸入物品序號。");
            txtItem.Focus();
            txtItem.SelectAll();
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

            if (BoxHasOtherKind(_currentBox, kind))
            {
                SetStatus("NG - 外箱已綁定其他物品類型，禁止混裝");
                AppendConsole($"{NowStamp()} [物品] {kind} / {normalized}  (WRONG BOX)");
                try { SystemSounds.Hand.Play(); } catch { }
                txtItem.Focus(); txtItem.SelectAll();
                return;
            }

            if (ExistsItemInBox(kind, _currentBox, normalized))
            {
                SetStatus("NG - 重覆掃描（同外箱已存在）");
                AppendConsole($"{NowStamp()} [物品] {kind} / {normalized}  (DUP)");
                try { SystemSounds.Hand.Play(); } catch { }
                txtItem.Focus(); txtItem.SelectAll();
                return;
            }

            if (ExistsItemGlobal(normalized))
            {
                SetStatus("NG - 該物品序號已存在於系統中（全域重覆）");
                AppendConsole($"{NowStamp()} [物品] {kind} / {normalized}  (GLOBAL DUP)");
                try { SystemSounds.Hand.Play(); } catch { }
                txtItem.Focus(); txtItem.SelectAll();
                return;
            }

            try
            {
                InsertRowByKind(kind, DateTime.Now, 0, _currentBox, normalized);
            }
            catch (SQLiteException ex)
            {
                SetStatus("NG - 寫入失敗（可能重覆）：" + ex.Message);
                try { SystemSounds.Hand.Play(); } catch { }
                return;
            }
            catch (Exception ex)
            {
                SetStatus("NG - 寫入失敗：" + ex.Message);
                try { SystemSounds.Hand.Play(); } catch { }
                return;
            }

            try
            {
                var jsonObj = new
                {
                    sn = normalized,
                    mah = "0",
                    ocv = "0",
                    ri = "0",
                    boxsn = _currentBox,
                    palletsn = "0"
                };
                InsertEventJson(DateTime.Now, 0, JsonConvert.SerializeObject(jsonObj));
            }
            catch { }

            SetStatus("PASS");
            AppendConsole($"{NowStamp()} [物品] {kind} / {normalized}  (PASS)");
            txtItem.Clear(); txtItem.Focus();
        }

        // ============ 匯入 CSV（電芯資料 → cells） ============

        private void ImportCellsFromCsv()
        {
            using (var ofd = new OpenFileDialog())
            {
                ofd.Title = "選擇電芯 CSV 檔";
                ofd.Filter = "CSV 檔 (*.csv)|*.csv|所有檔案 (*.*)|*.*";
                if (ofd.ShowDialog() != DialogResult.OK) return;

                int ok = 0, dup = 0, bad = 0, lineNo = 0;

                try
                {
                    using (var sr = new StreamReader(ofd.FileName, Encoding.UTF8))
                    using (var conn = new SQLiteConnection(ConnStr))
                    {
                        conn.Open();
                        using (var tx = conn.BeginTransaction())
                        {
                            string line;
                            while ((line = sr.ReadLine()) != null)
                            {
                                lineNo++;

                                if (line.Length > 0 && line[0] == '\uFEFF') line = line.Substring(1);
                                if (string.IsNullOrWhiteSpace(line)) continue;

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
                                    bad++; AppendConsole($"{NowStamp()} [匯入CSV][第{lineNo}行] 條碼為空：{line}");
                                    continue;
                                }

                                int mah;
                                ocvStr = ocvStr.Replace(',', '.');
                                riStr = riStr.Replace(',', '.');
                                mahStr = mahStr.Replace(",", "");
                                double ocv, ri;
                                if (!int.TryParse(mahStr, out mah)) { bad++; AppendConsole($"{NowStamp()} [匯入CSV][第{lineNo}行] 容量無法解析：{line}"); continue; }
                                if (!double.TryParse(ocvStr, NumberStyles.Any, CultureInfo.InvariantCulture, out ocv)) { bad++; AppendConsole($"{NowStamp()} [匯入CSV][第{lineNo}行] OCV 解析失敗：{line}"); continue; }
                                if (!double.TryParse(riStr, NumberStyles.Any, CultureInfo.InvariantCulture, out ri)) { bad++; AppendConsole($"{NowStamp()} [匯入CSV][第{lineNo}行] Ri 解析失敗：{line}"); continue; }

                                if (CellExists(conn, code)) { dup++; continue; }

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
                    SetStatus("匯入失敗：" + ex.Message);
                    try { SystemSounds.Hand.Play(); } catch { }
                }
            }
        }

        // 解析 CSV 單行（支援引號與內含逗號）
        private static string[] ParseCsvLine(string line)
        {
            var result = new List<string>();
            var sb = new StringBuilder();
            bool inQuotes = false;

            for (int i = 0; i < line.Length; i++)
            {
                char c = line[i];
                if (c == '"')
                {
                    if (inQuotes && i + 1 < line.Length && line[i + 1] == '"') { sb.Append('"'); i++; }
                    else { inQuotes = !inQuotes; }
                }
                else if (c == ',' && !inQuotes) { result.Add(sb.ToString()); sb.Clear(); }
                else { sb.Append(c); }
            }
            result.Add(sb.ToString());
            return result.ToArray();
        }
        private static bool AllEmpty(string[] cols)
        {
            for (int i = 0; i < cols.Length; i++) if (!string.IsNullOrWhiteSpace(cols[i])) return false;
            return true;
        }
        private static bool IsHeaderRow(string[] cols)
        {
            if (cols.Length < 2) return false;
            string b = cols[1].Trim();
            string c = cols.Length > 2 ? cols[2].Trim() : "";
            string d = cols.Length > 3 ? cols[3].Trim() : "";
            string e = cols.Length > 4 ? cols[4].Trim() : "";
            if (b.Contains("条码") || b.Contains("條碼") || b.Contains("barcode") || b.Equals("code", StringComparison.OrdinalIgnoreCase)) return true;
            if (c.Contains("容量") || c.IndexOf("mAh", StringComparison.OrdinalIgnoreCase) >= 0) return true;
            if (d.Contains("OCV")) return true;
            if (e.Equals("Ri", StringComparison.OrdinalIgnoreCase) || e.Contains("mohm")) return true;
            if (cols[0].Contains("序号") || cols[0].Contains("序號")) return true;
            return false;
        }

        // cells 是否已存在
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

        // ============ 上傳（cells + 四張 items_*） ============

        private async Task UploadPendingItemsToApiAsync()
        {
            // 來源：cells + 四張 items_* 表
            var rows = GetPendingCellRows();
            rows.AddRange(GetPendingItemRows());

            if (rows.Count == 0)
            {
                SetStatus("無待上傳資料。");
                return;
            }

            int ok = 0, fail = 0;

            foreach (var r in rows)
            {
                if (!UploadUrlMap.TryGetValue(r.Table, out string url) || string.IsNullOrEmpty(url))
                {
                    fail++;
                    AppendConsole($"{NowStamp()} [上傳NG] 無對應端點：{r.Table} #{r.Id} ({r.BoxSn}/{r.ItemSn})");
                    continue;
                }

                try
                {
                    HttpResponseMessage resp;

                    if (r.Table == "cells")
                    {
                        // 後端接受的格式：sn + 全字串欄位；數值以字串送出（建議 OCV 2 位、Ri 4 位）
                        var payload = new
                        {
                            sn = r.ItemSn,
                            mah = string.IsNullOrWhiteSpace(r.Mah) ? "0" : r.Mah.Trim(),
                            ocv = ToOcvString(r.Ocv),
                            ri = ToRiString(r.Ri),
                            boxsn = string.IsNullOrWhiteSpace(r.BoxSn) ? "0" : r.BoxSn,
                            palletsn = string.IsNullOrWhiteSpace(r.PalletSn) ? "0" : r.PalletSn
                        };

                        string json = JsonConvert.SerializeObject(payload);
                        AppendConsole($"{NowStamp()} [cells送出] {json}");

                        using (var content = new StringContent(json, Encoding.UTF8, "application/json"))
                        {
                            resp = await http.PostAsync(url, content).ConfigureAwait(false);
                        }
                    }
                    else
                    {
                        // 其它端點維持 ts/boxsn/itemsn（字串）
                        var dict = new Dictionary<string, string>
                        {
                            ["ts"] = r.Ts,
                            ["boxsn"] = r.BoxSn,
                            ["itemsn"] = r.ItemSn
                        };
                        string json = JsonConvert.SerializeObject(dict);
                        using (var content = new StringContent(json, Encoding.UTF8, "application/json"))
                        {
                            resp = await http.PostAsync(url, content).ConfigureAwait(false);
                        }
                    }

                    string body = "";
                    try { body = await resp.Content.ReadAsStringAsync().ConfigureAwait(false); } catch { }

                    // 成功 or 已存在(409) 都視為成功，避免重送
                    if (resp.IsSuccessStatusCode || (int)resp.StatusCode == 409)
                    {
                        if ((int)resp.StatusCode == 409)
                            AppendConsole($"{NowStamp()} [上傳成功]");

                        MarkItemUploaded(r.Table, r.Id);
                        ok++;
                    }
                    else
                    {
                        fail++;
                        AppendConsole($"{NowStamp()} [上傳NG] {r.Table}#{r.Id} ({r.BoxSn}/{r.ItemSn}) HTTP {(int)resp.StatusCode} {resp.ReasonPhrase} {body}");
                    }
                }
                catch (Exception ex)
                {
                    fail++;
                    AppendConsole($"{NowStamp()} [上傳例外] {r.Table}#{r.Id} ({r.BoxSn}/{r.ItemSn}) {ex.Message}");
                }
            }

            SetStatus($"上傳完成：成功 {ok} 筆，失敗 {fail} 筆。");
            AppendConsole($"{NowStamp()} [上傳完成] 成功 {ok} / 失敗 {fail}");
        }

        private List<PendingRow> GetPendingCellRows()
        {
            var list = new List<PendingRow>();
            using (var conn = new SQLiteConnection(ConnStr))
            {
                conn.Open();
                using (var cmd = conn.CreateCommand())
                {
                    cmd.CommandText = "SELECT id, ts, boxsn, code, mah, ocv, ri, palletsn FROM cells WHERE uploaded = 0 ORDER BY id ASC;";
                    using (var rd = cmd.ExecuteReader())
                    {
                        while (rd.Read())
                        {
                            list.Add(new PendingRow
                            {
                                Table = "cells",
                                Id = rd.GetInt64(0),
                                Ts = rd.GetString(1),
                                BoxSn = rd.GetString(2),
                                ItemSn = rd.GetString(3),
                                Mah = rd.GetValue(4).ToString(),
                                Ocv = rd.GetValue(5).ToString(),
                                Ri = rd.GetValue(6).ToString(),
                                PalletSn = rd.GetValue(7).ToString(),
                            });
                        }
                    }
                }
            }
            return list;
        }

        private List<PendingRow> GetPendingItemRows()
        {
            var list = new List<PendingRow>();
            string[] tables = { "items_bms", "items_cap", "items_led", "items_gw" };

            using (var conn = new SQLiteConnection(ConnStr))
            {
                conn.Open();
                foreach (var tbl in tables)
                {
                    using (var cmd = conn.CreateCommand())
                    {
                        cmd.CommandText = string.Format(
                            "SELECT id, ts, box_sn, item_sn FROM {0} WHERE uploaded = 0 ORDER BY id ASC;", tbl);
                        using (var rd = cmd.ExecuteReader())
                        {
                            while (rd.Read())
                            {
                                list.Add(new PendingRow
                                {
                                    Table = tbl,
                                    Id = rd.GetInt64(0),
                                    Ts = rd.GetString(1),
                                    BoxSn = rd.GetString(2),
                                    ItemSn = rd.GetString(3),
                                });
                            }
                        }
                    }
                }
            }
            return list;
        }

        private void MarkItemUploaded(string table, long id)
        {
            using (var conn = new SQLiteConnection(ConnStr))
            {
                conn.Open();
                using (var cmd = conn.CreateCommand())
                {
                    cmd.CommandText = string.Format("UPDATE {0} SET uploaded = 1 WHERE id = @id;", table);
                    cmd.Parameters.AddWithValue("@id", id);
                    cmd.ExecuteNonQuery();
                }
            }
        }

        // ============ 共用工具/規則 ============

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

            reason = "不符合任何已知規則（BMS/CAP/LED/Gateway）。";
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

            normalizedSn = string.Format("{0}{1}{2}{3}", zzz, wwyy, sssss, runHex);
            return true;
        }

        private static bool TryHexMonth(string hexChar, out int month)
        {
            month = 0; int val;
            if (!int.TryParse(hexChar, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out val)) return false;
            if (val < 1 || val > 12) return false;
            month = val; return true;
        }

        private void ClearAll(bool includeConsole)
        {
            txtBox.Clear(); txtItem.Clear();
            if (includeConsole) txtConsole.Clear();
            _currentBox = "";
            txtBox.Focus();
            SetStatus("已清空，請輸入外箱序號");
        }

        private void AppendConsole(string line)
        {
            if (string.IsNullOrEmpty(line)) return;
            if (txtConsole.InvokeRequired)
                txtConsole.Invoke(new Action(() => { txtConsole.AppendText(line + Environment.NewLine); txtConsole.ScrollToCaret(); }));
            else
            {
                txtConsole.AppendText(line + Environment.NewLine);
                txtConsole.ScrollToCaret();
            }
        }

        private void SetStatus(string msg)
        {
            if (lblStatus.InvokeRequired)
                lblStatus.Invoke(new Action(() => { lblStatus.Text = msg; lblStatus.Visible = true; lblStatus.BringToFront(); lblStatus.Refresh(); }));
            else
            {
                lblStatus.Text = msg; lblStatus.Visible = true; lblStatus.BringToFront(); lblStatus.Refresh();
            }
        }

        private static string NowStamp() { return DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"); }

        private static string Sanitize(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return string.Empty;
            StringBuilder sb = new StringBuilder(s.Length);
            foreach (char ch in s.Trim())
            {
                if (char.IsLetterOrDigit(ch) || ch == '-' || ch == '_' || ch == '#' || ch == '/' || ch == ':') sb.Append(ch);
                else if (char.IsWhiteSpace(ch)) sb.Append(' ');
            }
            return sb.ToString().Trim();
        }

        // ============ SQLite（建表 + 索引 + 去重） ============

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

-- cells（電芯資料，含 uploaded 欄）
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

            // 為四表補 item_sn 唯一索引（若已有重覆，會自動去重後建立）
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
                        cmd.CommandText = string.Format(
                            "CREATE UNIQUE INDEX IF NOT EXISTS {0} ON {1}(item_sn);",
                            indexName, table);
                        cmd.ExecuteNonQuery();
                    }
                    catch (SQLiteException)
                    {
                        int removed = DeduplicateItemSn(table);
                        AppendConsole($"{NowStamp()} [DB] {table} 已移除 {removed} 筆重覆 item_sn。");
                        cmd.CommandText = string.Format(
                            "CREATE UNIQUE INDEX IF NOT EXISTS {0} ON {1}(item_sn);",
                            indexName, table);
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
                    cmd.CommandText = string.Format(@"
DELETE FROM {0}
WHERE rowid NOT IN (
    SELECT MIN(rowid) FROM {0} GROUP BY item_sn
);", table);
                    int affected = cmd.ExecuteNonQuery();
                    tx.Commit();
                    return affected;
                }
            }
        }

        private void InsertRowByKind(string kind, DateTime ts, int uploaded, string boxSn, string itemSn)
        {
            if (string.IsNullOrWhiteSpace(boxSn)) throw new ArgumentException("boxSn 不可為空。");
            if (string.IsNullOrWhiteSpace(itemSn)) throw new ArgumentException("itemSn 不可為空。");

            string table;
            switch (kind)
            {
                case "BMS": table = "items_bms"; break;
                case "CAP": table = "items_cap"; break;
                case "LED": table = "items_led"; break;
                case "Gateway": table = "items_gw"; break;
                default: throw new ArgumentException("未知的類型：" + kind);
            }

            using (var conn = new SQLiteConnection(ConnStr))
            {
                conn.Open();
                using (var tx = conn.BeginTransaction())
                using (var cmd = conn.CreateCommand())
                {
                    cmd.CommandText = string.Format(
                        "INSERT INTO {0}(ts, uploaded, box_sn, item_sn) VALUES(@ts, @uploaded, @box, @item);",
                        table);
                    cmd.Parameters.AddWithValue("@ts", ts.ToString("yyyy-MM-dd HH:mm:ss"));
                    cmd.Parameters.AddWithValue("@uploaded", uploaded);
                    cmd.Parameters.AddWithValue("@box", boxSn);
                    cmd.Parameters.AddWithValue("@item", itemSn);
                    cmd.ExecuteNonQuery();
                    tx.Commit();
                }
            }
        }

        private bool ExistsItemInBox(string kind, string boxSn, string itemSn)
        {
            string table;
            switch (kind)
            {
                case "BMS": table = "items_bms"; break;
                case "CAP": table = "items_cap"; break;
                case "LED": table = "items_led"; break;
                case "Gateway": table = "items_gw"; break;
                default: table = "items_bms"; break;
            }

            using (var conn = new SQLiteConnection(ConnStr))
            {
                conn.Open();
                using (var cmd = conn.CreateCommand())
                {
                    cmd.CommandText = string.Format(
                        "SELECT COUNT(1) FROM {0} WHERE box_sn = @b AND item_sn = @i;",
                        table);
                    cmd.Parameters.AddWithValue("@b", boxSn);
                    cmd.Parameters.AddWithValue("@i", itemSn);
                    int cnt = Convert.ToInt32(cmd.ExecuteScalar());
                    return cnt > 0;
                }
            }
        }

        private bool ExistsItemGlobal(string itemSn)
        {
            string[] tables = { "items_bms", "items_cap", "items_led", "items_gw" };
            using (var conn = new SQLiteConnection(ConnStr))
            {
                conn.Open();
                foreach (var tbl in tables)
                {
                    using (var cmd = conn.CreateCommand())
                    {
                        cmd.CommandText = string.Format("SELECT COUNT(1) FROM {0} WHERE item_sn=@i;", tbl);
                        cmd.Parameters.AddWithValue("@i", itemSn);
                        int cnt = Convert.ToInt32(cmd.ExecuteScalar());
                        if (cnt > 0) return true;
                    }
                }
            }
            return false;
        }

        private bool BoxHasOtherKind(string boxSn, string newKind)
        {
            string[] tables = new string[] { "items_bms", "items_cap", "items_led", "items_gw" };
            string tableForNewKind = "";
            switch (newKind)
            {
                case "BMS": tableForNewKind = "items_bms"; break;
                case "CAP": tableForNewKind = "items_cap"; break;
                case "LED": tableForNewKind = "items_led"; break;
                case "Gateway": tableForNewKind = "items_gw"; break;
                default: tableForNewKind = ""; break;
            }

            using (var conn = new SQLiteConnection(ConnStr))
            {
                conn.Open();
                foreach (string tbl in tables)
                {
                    if (tbl == tableForNewKind) continue;
                    using (var cmd = conn.CreateCommand())
                    {
                        cmd.CommandText = string.Format("SELECT COUNT(1) FROM {0} WHERE box_sn=@b;", tbl);
                        cmd.Parameters.AddWithValue("@b", boxSn);
                        int cnt = Convert.ToInt32(cmd.ExecuteScalar());
                        if (cnt > 0) return true;
                    }
                }
            }
            return false;
        }

        private void InsertEventJson(DateTime ts, int uploaded, string payloadJson)
        {
            using (var conn = new SQLiteConnection(ConnStr))
            {
                conn.Open();
                using (var tx = conn.BeginTransaction())
                using (var cmd = conn.CreateCommand())
                {
                    cmd.CommandText = @"
INSERT INTO events_json(ts, uploaded, payload_json)
VALUES(@ts, @uploaded, @json);";
                    cmd.Parameters.AddWithValue("@ts", ts.ToString("yyyy-MM-dd HH:mm:ss"));
                    cmd.Parameters.AddWithValue("@uploaded", uploaded);
                    cmd.Parameters.AddWithValue("@json", payloadJson ?? "{}");
                    cmd.ExecuteNonQuery();
                    tx.Commit();
                }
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
        // 探測上傳格式：依序嘗試幾個最常見的變體；成功回 true，並 out 出debug訊息
        private async Task<(bool ok, string debug)> TryPostCellsAsync(PendingRow r, string url)
        {
            // 原始資料（轉成 number/處理小數點）
            int vMah = ToIntOrZero(r.Mah);
            double vOcv = ToDoubleOrZero(r.Ocv);
            double vRi = ToDoubleOrZero(r.Ri);
            string box = string.IsNullOrWhiteSpace(r.BoxSn) ? "0" : r.BoxSn;
            string pal = string.IsNullOrWhiteSpace(r.PalletSn) ? "0" : r.PalletSn;

            // 依序嘗試的 payload 變體（從最有可能的開始）
            var variants = new (string name, object payload)[]
            {
        // V1：cellsn + 數值（我們目前的假設）
        ("cellsn-number",
            new { cellsn = r.ItemSn, mah = vMah, ocv = vOcv, ri = vRi, boxsn = box, palletsn = pal }),

        // V2：sn（不是 cellsn），其餘同上
        ("sn-number",
            new { sn = r.ItemSn, mah = vMah, ocv = vOcv, ri = vRi, boxsn = box, palletsn = pal }),

        // V3：所有欄位改字串（有些後端只收字串）
        ("sn-string",
            new { sn = r.ItemSn, mah = r.Mah ?? "0", ocv = (r.Ocv ?? "0").Replace(',', '.'), ri = (r.Ri ?? "0").Replace(',', '.'), boxsn = box, palletsn = pal }),
            };

            foreach (var v in variants)
            {
                string json = JsonConvert.SerializeObject(v.payload);
                try
                {
                    using (var content = new StringContent(json, Encoding.UTF8, "application/json"))
                    {
                        var resp = await http.PostAsync(url, content).ConfigureAwait(false);
                        string body = "";
                        try { body = await resp.Content.ReadAsStringAsync().ConfigureAwait(false); } catch { }

                        // 記錄嘗試細節，方便你比對
                        AppendConsole($"{NowStamp()} [cells試投:{v.name}] -> {json}");
                        AppendConsole($"{NowStamp()} [cells回應:{v.name}] HTTP {(int)resp.StatusCode} {resp.ReasonPhrase} {body}");

                        if (resp.IsSuccessStatusCode)
                        {
                            return (true, $"使用格式 {v.name} 成功");
                        }
                    }
                }
                catch (Exception ex)
                {
                    AppendConsole($"{NowStamp()} [cells例外:{v.name}] {ex.Message}");
                }
            }

            return (false, "所有預設格式均失敗");
        }

        private static int ToIntOrZero(string s)
        {
            if (int.TryParse((s ?? "").Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out var v)) return v;
            // 有些 CSV 會帶逗號，處理一下
            if (int.TryParse((s ?? "").Replace(",", "").Trim(), out v)) return v;
            return 0;
        }
        private static double ToDoubleOrZero(string s)
        {
            s = (s ?? "").Trim().Replace(',', '.'); // 地區性轉小數點
            if (double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out var v)) return v;
            return 0d;
        }
        private static string ToOcvString(string s)
        {
            // OCV 用兩位小數，字串型態，使用 . 作小數點
            s = (s ?? "").Trim().Replace(',', '.');
            if (double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out var v))
                return v.ToString("0.00", CultureInfo.InvariantCulture);
            return "0.00";
        }
        private static string ToRiString(string s)
        {
            // Ri 用四位小數，字串型態
            s = (s ?? "").Trim().Replace(',', '.');
            if (double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out var v))
                return v.ToString("0.0000", CultureInfo.InvariantCulture);
            return "0.0000";
        }

    }
}
