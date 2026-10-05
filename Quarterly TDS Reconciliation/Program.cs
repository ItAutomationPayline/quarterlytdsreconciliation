using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Text;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using Color = System.Drawing.Color;

namespace TDS_reconciliation
{
    /// <summary>
    /// Quarterly TDS Reconciliation
    ///
    /// Input folder expects:
    ///   - 3 GTN files  : filenames containing "gtn" AND a month+year substring (e.g. "January 2026")
    ///   - 1 eTDS file  : filename containing "138"
    ///
    /// Config folder expects:
    ///   - alerts.txt   : one recipient email address per line (blank lines and
    ///                    lines starting with # or // are ignored)
    ///
    /// Email alert is fired ONLY if there is at least one exception OR at least
    /// one non-zero TDS/Gross difference. Both are rendered as HTML tables.
    /// JSON payload is hand-built (no external JSON dependency).
    /// </summary>
    public class QuarterlyReco
    {
        // ── paths ──────────────────────────────────────────────────────────────
        public static string basePath = AppDomain.CurrentDomain.BaseDirectory;
        public static string inputFolder = Path.Combine(basePath, "Input");
        public static string outputFolder = Path.Combine(basePath, "Output");
        public static string configFolder = Path.Combine(basePath, "Config");
        public static string alertsFile = Path.Combine(configFolder, "alerts.txt");

        // ── email / client ─────────────────────────────────────────────────────
        public static string clientName = "";
        public static string emailApiUrl = "https://v0-new-project-hzepur2q591-plhqfw5dn-dayaghans-projects.vercel.app/send-email";      // <-- set later
        public static List<string> recipients = new List<string>();  // loaded from alerts.txt

        // Buffer of everything logged during the run
        public static List<(string When, string Context, string Message)> exceptions
            = new List<(string, string, string)>();

        // Buffer of non-zero difference rows for the mail table
        public static List<DiffRow> differences = new List<DiffRow>();

        public class DiffRow
        {
            public string EmpId;
            public string Month;
            public double GtnTds, EtdsTds, TdsDiff;
            public double GtnGross, EtdsGross, GrossDiff;
        }

        private static string outputFilePath = "";
        private static bool runSucceeded = false;

        /// ── helpers ────────────────────────────────────────────────────────────

        /// <summary>Lower-case + strip spaces/punctuation for loose header matching.</summary>
        private static string Shrink(string s) =>
            s == null ? "" : s.ToLower().Replace(" ", "").Replace(".", "").Replace("/", "").Replace("(", "").Replace(")", "");

        /// <summary>
        /// Return 1-based column index whose header matches <paramref name="name"/> after shrinking.
        /// Returns -1 and logs if not found. Pass mustExist=false to suppress the warning.
        /// </summary>
        private static int FindColumn2(ExcelWorksheet ws, string name, bool mustExist = true)
        {
            string target = Shrink(name);
            int total = ws.Dimension?.End.Column ?? 0;
            int totalrow = ws.Dimension?.End.Row ?? 0;
            for (int r = 1; r <= totalrow; r++)
            {
                for (int c = 1; c <= total; c++)
                {
                    string cellText = Shrink(ws.Cells[r, c].Text);
                    if (string.IsNullOrEmpty(cellText)) continue;

                    if (cellText == target ||
                        cellText.StartsWith(target, StringComparison.OrdinalIgnoreCase) ||
                        cellText.EndsWith(target, StringComparison.OrdinalIgnoreCase))
                        return c;
                }
            }
            if (mustExist)
                Log($"Column '{name}' not found in sheet '{ws.Name}'.", "Column Mapping");
            return -1;
        }
        private static int FindColumn(ExcelWorksheet ws, string name, bool mustExist = true)
        {
            string target = Shrink(name);
            int total = ws.Dimension?.End.Column ?? 0;
            int totalrow = ws.Dimension?.End.Row ?? 0;
            for (int r = 1; r <= totalrow; r++)
            {
                for (int c = 1; c <= total; c++)
                {
                    if (Shrink(ws.Cells[r, c].Text) == target)
                        return c;
                }
            }
            if (mustExist)
                Log($"Column '{name}' not found in sheet '{ws.Name}'.", "Column Mapping");
            return -1;
        }

        /// <summary>Safely parse a cell as double; returns 0 on failure.</summary>
        private static double ToDouble(ExcelRange cell)
        {
            return double.TryParse(cell.Text, out double v) ? v : 0;
        }

        // ── load recipients from Config\alerts.txt ─────────────────────────────
        private static void LoadRecipients()
        {
            recipients.Clear();
            try
            {
                Directory.CreateDirectory(configFolder);

                if (!File.Exists(alertsFile))
                {
                    Log($"Alert list '{alertsFile}' not found. No recipients loaded.", "Config");
                    Console.WriteLine($"WARNING: {alertsFile} not found.");
                    return;
                }

                var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                foreach (var rawLine in File.ReadAllLines(alertsFile))
                {
                    string line = rawLine?.Trim();

                    if (string.IsNullOrWhiteSpace(line)) continue;
                    if (line.StartsWith("#") || line.StartsWith("//")) continue;

                    // Tolerate a line holding several addresses separated by , or ;
                    foreach (var part in line.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries))
                    {
                        string mail = part.Trim();
                        if (mail.Length == 0) continue;

                        if (!IsValidEmail(mail))
                        {
                            Log($"Invalid email address skipped in alerts.txt: '{mail}'", "Config");
                            continue;
                        }

                        if (seen.Add(mail))
                            recipients.Add(mail);
                    }
                }

                if (recipients.Count == 0)
                {
                    Log("alerts.txt contains no valid email addresses.", "Config");
                    Console.WriteLine("WARNING: alerts.txt contains no valid email addresses.");
                }
                else
                {
                    Console.WriteLine($"Alert recipients loaded ({recipients.Count}): {string.Join(", ", recipients)}");
                }
            }
            catch (Exception ex)
            {
                Log("Failed to read alerts.txt: " + ex.Message, "Config");
                Console.WriteLine("ERROR reading alerts.txt: " + ex.Message);
            }
        }

        private static bool IsValidEmail(string mail)
        {
            try
            {
                var addr = new System.Net.Mail.MailAddress(mail);
                return addr.Address.Equals(mail, StringComparison.OrdinalIgnoreCase);
            }
            catch { return false; }
        }

        // ── main ───────────────────────────────────────────────────────────────
        public static void Main(string[] args)
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            Directory.CreateDirectory(outputFolder);

            // Load alert recipients from Config\alerts.txt
            LoadRecipients();
            Console.WriteLine("In input folder, After pasting 138Q and saperate 3 months GTN(Reg+Off merged) with month and year clearly written in it, press enter.");
            Console.ReadLine();
            // Client name captured BEFORE the "press Enter" prompt
            while (string.IsNullOrWhiteSpace(clientName))
            {
                Console.Write("Enter Client Name: ");
                clientName = Console.ReadLine()?.Trim();

                if (string.IsNullOrWhiteSpace(clientName))
                {
                    Console.WriteLine("Client Name cannot be empty. Please try again.");
                }
            }

            if (string.IsNullOrWhiteSpace(clientName)) clientName = "Unknown Client";

            try
            {
                //Console.WriteLine("Paste input files and press Enter to start processing.");
                //Console.ReadLine();

                if (!Run()) return;   // Run() logs + returns false on fatal input errors
                runSucceeded = true;
            }
            catch (Exception ex)
            {
                Log(ex.ToString(), "Fatal Error");
                Console.WriteLine("FATAL: " + ex.Message);
            }
            finally
            {
                SendEmailAlert();
                Console.WriteLine("Press Enter to exit.");
                Console.ReadLine();
            }
        }

        /// <summary>Core processing. Returns false if the run cannot continue.</summary>
        private static bool Run()
        {
            // ── locate input files ─────────────────────────────────────────────
            var allXlsx = Directory.GetFiles(inputFolder, "*.xls*");

            var gtnFiles = allXlsx
                .Where(f => Path.GetFileNameWithoutExtension(f).ToLower().Contains("gtn"))
                .ToList();

            var etdsFiles = allXlsx
                .Where(f => Path.GetFileNameWithoutExtension(f).ToLower().Contains("138"))
                .ToList();

            if (gtnFiles.Count == 0)
            {
                Log("No GTN files found in Input folder.", "Input Validation");
                Console.WriteLine("ERROR: No GTN files found in Input folder.");
                return false;
            }
            if (etdsFiles.Count == 0)
            {
                Log("No eTDS file found in Input folder.", "Input Validation");
                Console.WriteLine("ERROR: No eTDS file found in Input folder.");
                return false;
            }

            string etdsPath = etdsFiles.First();
            Console.WriteLine($"eTDS file : {Path.GetFileName(etdsPath)}");

            // ── parse month+year from each GTN filename ────────────────────────
            var monthNames = new[]
            {
                "January","February","March","April","May","June",
                "July","August","September","October","November","December"
            };

            // Map: "January 2026" -> { EmpId -> (TDS, Gross) }
            var gtnData = new Dictionary<string, Dictionary<string, (double TDS, double Gross)>>(StringComparer.OrdinalIgnoreCase);

            foreach (var gtnPath in gtnFiles)
            {
                string fname = Path.GetFileNameWithoutExtension(gtnPath);

                string detectedLabel = null;
                foreach (var mn in monthNames)
                {
                    int idx = fname.ToLower().IndexOf(mn.ToLower());
                    if (idx >= 0)
                    {
                        string after = fname.Substring(idx + mn.Length).TrimStart();
                        string yearStr = new string(after.TakeWhile(char.IsDigit).ToArray());
                        detectedLabel = yearStr.Length == 4 ? mn + " " + yearStr : mn;
                        break;
                    }
                }

                if (detectedLabel == null)
                {
                    Log($"Could not detect month in GTN filename '{fname}'. File skipped.", "GTN File");
                    continue;
                }

                Console.WriteLine($"GTN file  : {Path.GetFileName(gtnPath)}  →  period: {detectedLabel}");

                var dict = new Dictionary<string, (double TDS, double Gross)>(StringComparer.OrdinalIgnoreCase);
                gtnData[detectedLabel] = dict;

                using (var pkg = new ExcelPackage(new FileInfo(gtnPath)))
                {
                    var ws = pkg.Workbook.Worksheets[0];
                    if (ws == null)
                    {
                        Log($"No worksheet found in '{fname}'.", "GTN File");
                        continue;
                    }

                    int colEmp = FindColumn(ws, "Employee No");
                    int colGross = FindColumn(ws, "GROSS EARNING");
                    int col500 = FindColumn2(ws, "Income Tax", mustExist: false);
                    int col501 = FindColumn2(ws, "Education Cess", mustExist: false);
                    int col501sur = FindColumn2(ws, "Surcharge", mustExist: false);
                    //int col501IT = FindColumn(ws, "501 Income Tax", mustExist: false);
                    //int col502 = FindColumn(ws, "502 Surcharge", mustExist: false);
                    //int col502IT = FindColumn(ws, "502 Income Tax", mustExist: false);
                    //int col502cess = FindColumn(ws, "502 Education Cess", mustExist: false);
                    //int col503cess = FindColumn(ws, "503 Education Cess", mustExist: false);
                    //int col503sur = FindColumn(ws, "503 Surcharge", mustExist: false);
                    //int col504cess = FindColumn(ws, "504 Education Cess", mustExist: false);
                    if (colEmp == -1 || colGross == -1)
                    {
                        Log($"Skipping '{fname}' – mandatory columns (Employee No / GROSS EARNING) missing.", "GTN File");
                        continue;
                    }

                    int rowCount = ws.Dimension.End.Row;
                    for (int r = 2; r <= rowCount; r++)
                    {
                        string empId = ws.Cells[r, colEmp].Text.Trim();
                        if (string.IsNullOrEmpty(empId)) continue;

                        double gross = ToDouble(ws.Cells[r, colGross]);
                        double tds = 0;
                        if (col500 != -1) tds += ToDouble(ws.Cells[r, col500]);
                        if (col501 != -1) tds += ToDouble(ws.Cells[r, col501]);
                        //if (col502 != -1) tds += ToDouble(ws.Cells[r, col502]);
                        //if (col502IT != -1) tds += ToDouble(ws.Cells[r, col502IT]);
                        //if (col502cess != -1) tds += ToDouble(ws.Cells[r, col502cess]);
                        if (col501sur != -1) tds += ToDouble(ws.Cells[r, col501sur]);
                        //if (col503sur != -1) tds += ToDouble(ws.Cells[r, col503sur]);
                        //if (col503cess != -1) tds += ToDouble(ws.Cells[r, col503cess]);
                        //if (col504cess != -1) tds += ToDouble(ws.Cells[r, col504cess]);
                        //if (col501IT != -1) tds += ToDouble(ws.Cells[r, col501IT]);

                        if (dict.ContainsKey(empId))
                            dict[empId] = (dict[empId].TDS + tds, dict[empId].Gross + gross);
                        else
                            dict[empId] = (tds, gross);
                    }
                }
            }

            // ── parse eTDS sheet "DD" ──────────────────────────────────────────
            var etdsData = new Dictionary<string, Dictionary<string, (double TDS, double Gross)>>(StringComparer.OrdinalIgnoreCase);

            using (var pkg = new ExcelPackage(new FileInfo(etdsPath)))
            {
                ExcelWorksheet ddSheet = null;
                foreach (var ws2 in pkg.Workbook.Worksheets)
                {
                    if (ws2.Name.Trim().Equals("DD", StringComparison.OrdinalIgnoreCase))
                    {
                        ddSheet = ws2; break;
                    }
                }

                if (ddSheet == null)
                {
                    Log("Sheet 'DD' not found in eTDS file.", "eTDS File");
                    Console.WriteLine("ERROR: Sheet 'DD' not found in eTDS file.");
                    return false;
                }

                int colEmpE = FindColumn(ddSheet, "Employee No. (provided for reference, not part of eTDS format) ");
                int colTds = FindColumn(ddSheet, "Total Tax Deposited");
                int colGrossE = FindColumn(ddSheet, "Amount Paid/ Credited");
                int colDate = FindColumn(ddSheet, "Date of payment / Credited (dd/mm/yyyy)");

                if (colEmpE == -1 || colTds == -1 || colGrossE == -1 || colDate == -1)
                {
                    Log("One or more required columns missing in eTDS sheet 'DD'.", "eTDS File");
                    Console.WriteLine("ERROR: One or more required columns missing in eTDS sheet 'DD'. Check log.");
                    return false;
                }

                int rowCount = ddSheet.Dimension.End.Row;
                for (int r = 2; r <= rowCount; r++)
                {
                    string empId = ddSheet.Cells[r, colEmpE].Text.Trim();
                    if (string.IsNullOrEmpty(empId)) continue;

                    string dateText = ddSheet.Cells[r, colDate].Text.Trim();
                    string periodLabel = ParseMonthYear(dateText);
                    if (periodLabel == null)
                    {
                        Log($"Cannot parse date '{dateText}' at eTDS row {r} (EmpId {empId}). Row skipped.", "eTDS Date Parse");
                        continue;
                    }

                    double tds = ToDouble(ddSheet.Cells[r, colTds]);
                    double gross = ToDouble(ddSheet.Cells[r, colGrossE]);

                    if (!etdsData.ContainsKey(periodLabel))
                        etdsData[periodLabel] = new Dictionary<string, (double, double)>(StringComparer.OrdinalIgnoreCase);

                    var d = etdsData[periodLabel];
                    if (d.ContainsKey(empId))
                        d[empId] = (d[empId].TDS + tds, d[empId].Gross + gross);
                    else
                        d[empId] = (tds, gross);
                }
            }

            // ── write output ──────────────────────────────────────────────────
            WriteOutput(gtnData, etdsData, etdsPath);

            Console.WriteLine("Processing completed. Output file generated.");
            return true;
        }

        // ── parse "ddMMyyyy" → "Month YYYY" ───────────────────────────────────
        private static string ParseMonthYear(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return null;

            string digits = new string(raw.Where(char.IsDigit).ToArray());
            if (digits.Length < 8) return null;

            if (!int.TryParse(digits.Substring(2, 2), out int month)) return null;
            if (!int.TryParse(digits.Substring(4, 4), out int year)) return null;
            if (month < 1 || month > 12) return null;

            string[] names = {
                "January","February","March","April","May","June",
                "July","August","September","October","November","December"
            };
            return names[month - 1] + " " + year;
        }

        // ── write output xlsx ──────────────────────────────────────────────────
        private static void WriteOutput(
            Dictionary<string, Dictionary<string, (double TDS, double Gross)>> gtnData,
            Dictionary<string, Dictionary<string, (double TDS, double Gross)>> etdsData,
            string etdsPath)
        {
            var months = gtnData.Keys.OrderBy(m =>
            {
                var parts = m.Split(' ');
                string[] names = {
                    "January","February","March","April","May","June",
                    "July","August","September","October","November","December"
                };
                int mi = Array.IndexOf(names, parts[0]);
                int yi = parts.Length > 1 && int.TryParse(parts[1], out int y) ? y : 0;
                return yi * 12 + mi;
            }).ToList();

            var allEmpIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var d in gtnData.Values)
                foreach (var k in d.Keys) allEmpIds.Add(k);
            foreach (var d in etdsData.Values)
                foreach (var k in d.Keys) allEmpIds.Add(k);

            var outPkg = new ExcelPackage();
            var ws = outPkg.Workbook.Worksheets.Add("Quarterly Reconciliation");

            // ── build header row ──────────────────────────────────────────────
            int col = 1;
            ws.Cells[1, col++].Value = "Employee Id";

            foreach (var month in months)
            {
                ws.Cells[1, col++].Value = $"Total TDS in {month} (GTN)";
                ws.Cells[1, col++].Value = $"Total TDS in {month} (eTDS)";
                ws.Cells[1, col++].Value = $"TDS Difference ({month})";
                ws.Cells[1, col++].Value = $"Total Gross in {month} (GTN)";
                ws.Cells[1, col++].Value = $"Total Gross in {month} (eTDS)";
                ws.Cells[1, col++].Value = $"Gross Difference ({month})";
            }
            int totalCols = col - 1;

            // ── data rows ─────────────────────────────────────────────────────
            int row = 2;
            foreach (var empId in allEmpIds.OrderBy(e => e, StringComparer.OrdinalIgnoreCase))
            {
                ws.Cells[row, 1].Value = empId;
                int c = 2;

                foreach (var month in months)
                {
                    double gtnTds = gtnData.ContainsKey(month) && gtnData[month].ContainsKey(empId) ? gtnData[month][empId].TDS : 0;
                    double gtnGross = gtnData.ContainsKey(month) && gtnData[month].ContainsKey(empId) ? gtnData[month][empId].Gross : 0;

                    double etdsTds = etdsData.ContainsKey(month) && etdsData[month].ContainsKey(empId) ? etdsData[month][empId].TDS : 0;
                    double etdsGross = etdsData.ContainsKey(month) && etdsData[month].ContainsKey(empId) ? etdsData[month][empId].Gross : 0;

                    double tdsDiff = Math.Round(gtnTds - etdsTds, 2);
                    double grossDiff = Math.Round(gtnGross - etdsGross, 2);

                    ws.Cells[row, c++].Value = gtnTds;
                    ws.Cells[row, c++].Value = etdsTds;
                    ws.Cells[row, c++].Value = tdsDiff;
                    ws.Cells[row, c++].Value = gtnGross;
                    ws.Cells[row, c++].Value = etdsGross;
                    ws.Cells[row, c++].Value = grossDiff;

                    // Capture non-zero differences for the alert mail
                    if (tdsDiff != 0 || grossDiff != 0)
                    {
                        differences.Add(new DiffRow
                        {
                            EmpId = empId,
                            Month = month,
                            GtnTds = gtnTds,
                            EtdsTds = etdsTds,
                            TdsDiff = tdsDiff,
                            GtnGross = gtnGross,
                            EtdsGross = etdsGross,
                            GrossDiff = grossDiff
                        });
                    }

                    // Anomaly logs
                    if (gtnTds > gtnGross && gtnGross > 0)
                        Log($"EmpId {empId} [{month}]: GTN TDS ({gtnTds}) > GTN Gross ({gtnGross})", "Anomaly");
                    if (etdsTds > etdsGross && etdsGross > 0)
                        Log($"EmpId {empId} [{month}]: eTDS TDS ({etdsTds}) > eTDS Gross ({etdsGross})", "Anomaly");
                }
                row++;
            }

            // ── formatting ────────────────────────────────────────────────────
            using (var headerRange = ws.Cells[1, 1, 1, totalCols])
            {
                headerRange.Style.Font.Bold = true;
                headerRange.Style.Fill.PatternType = ExcelFillStyle.Solid;
                headerRange.Style.Fill.BackgroundColor.SetColor(Color.LightBlue);
                headerRange.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                headerRange.Style.WrapText = true;
                headerRange.Style.Border.BorderAround(ExcelBorderStyle.Thin);
            }

            int lastRow = row - 1;
            if (lastRow >= 1)
            {
                var dataRange = ws.Cells[1, 1, lastRow, totalCols];
                dataRange.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                dataRange.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                dataRange.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                dataRange.Style.Border.Right.Style = ExcelBorderStyle.Thin;
            }

            // Highlight non-zero difference cells
            for (int r = 2; r <= lastRow; r++)
            {
                int c = 2;
                foreach (var month in months)
                {
                    int tdsDiffCol = c + 2;
                    int grossDiffCol = c + 5;

                    double tdsDiff = ws.Cells[r, tdsDiffCol].GetValue<double>();
                    double grossDiff = ws.Cells[r, grossDiffCol].GetValue<double>();

                    if (tdsDiff != 0)
                    {
                        ws.Cells[r, tdsDiffCol].Style.Fill.PatternType = ExcelFillStyle.Solid;
                        ws.Cells[r, tdsDiffCol].Style.Fill.BackgroundColor.SetColor(Color.LightYellow);
                    }
                    if (grossDiff != 0)
                    {
                        ws.Cells[r, grossDiffCol].Style.Fill.PatternType = ExcelFillStyle.Solid;
                        ws.Cells[r, grossDiffCol].Style.Fill.BackgroundColor.SetColor(Color.LightYellow);
                    }
                    c += 6;
                }
            }

            ws.Cells.AutoFitColumns();
            ws.Row(1).Height = 80;
            for (col = 1; col <= ws.Dimension.End.Column; col++)
            {
                if (ws.Cells[1, col].Text.ToLower().Contains("difference"))
                {
                    ws.Cells[1, col].Style.Fill.PatternType = ExcelFillStyle.Solid;
                    ws.Cells[1, col].Style.Fill.BackgroundColor.SetColor(Color.SandyBrown);
                }
            }

            string outFile = Path.Combine(outputFolder, clientName+ " Quarterly_TDS_Reconciliation.xlsx");
            outPkg.SaveAs(new FileInfo(outFile));
            outputFilePath = outFile;
            Console.WriteLine($"Output saved: {outFile}");
        }

        // ── html helpers ───────────────────────────────────────────────────────

        private static string Esc(string s) =>
            (s ?? "").Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");

        private static string Num(double v) => v.ToString("N2");

        /// <summary>Builds the HTML body: exception table + non-zero difference table.</summary>
        private static string BuildHtmlBody()
        {
            var sb = new StringBuilder();

            sb.Append("<div style='font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#222'>");
            sb.Append("<p>Dear Team,</p>");
            sb.Append($"<p>Quarterly TDS Reconciliation for <b>{Esc(clientName)}</b> was executed on " +
                      $"<b>{DateTime.Now:dd-MMM-yyyy HH:mm:ss}</b>.</p>");
            sb.Append($"<p>Status: <b style='color:{(runSucceeded ? "green" : "red")}'>" +
                      $"{(runSucceeded ? "Completed" : "Failed / Incomplete")}</b></p>");

            if (runSucceeded && !string.IsNullOrEmpty(outputFilePath))
                sb.Append($"<p>Output file: {Esc(outputFilePath)}</p>");

            // ── Exceptions table ──────────────────────────────────────────────
            if (exceptions.Count > 0)
            {
                sb.Append($"<h3 style='margin-bottom:6px'>Exceptions / Anomalies ({exceptions.Count})</h3>");
                sb.Append("<table border='1' cellpadding='6' cellspacing='0' " +
                          "style='border-collapse:collapse;font-family:Segoe UI,Arial,sans-serif;font-size:12px'>");
                sb.Append("<tr style='background-color:#ADD8E6;font-weight:bold'>" +
                          "<th>#</th><th>Timestamp</th><th>Category</th><th>Details</th></tr>");

                for (int i = 0; i < exceptions.Count; i++)
                {
                    var e = exceptions[i];
                    string bg = (i % 2 == 0) ? "#FFFFFF" : "#F5F5F5";
                    sb.Append($"<tr style='background-color:{bg}'>" +
                              $"<td align='center'>{i + 1}</td>" +
                              $"<td>{Esc(e.When)}</td>" +
                              $"<td>{Esc(e.Context)}</td>" +
                              $"<td>{Esc(e.Message)}</td></tr>");
                }
                sb.Append("</table>");
            }

            // ── Non-zero differences table ────────────────────────────────────
            if (differences.Count > 0)
            {
                sb.Append($"<h3 style='margin-bottom:6px;margin-top:18px'>Non-Zero Differences ({differences.Count})</h3>");
                sb.Append("<table border='1' cellpadding='6' cellspacing='0' " +
                          "style='border-collapse:collapse;font-family:Segoe UI,Arial,sans-serif;font-size:12px'>");
                sb.Append("<tr style='background-color:#F4A460;font-weight:bold'>" +
                          "<th>#</th><th>Employee Id</th><th>Month</th>" +
                          "<th>TDS (GTN)</th><th>TDS (eTDS)</th><th>TDS Difference</th>" +
                          "<th>Gross (GTN)</th><th>Gross (eTDS)</th><th>Gross Difference</th></tr>");

                for (int i = 0; i < differences.Count; i++)
                {
                    var d = differences[i];
                    string bg = (i % 2 == 0) ? "#FFFFFF" : "#F5F5F5";
                    string tdsStyle = d.TdsDiff != 0 ? "background-color:#FFFACD;font-weight:bold" : "";
                    string grossStyle = d.GrossDiff != 0 ? "background-color:#FFFACD;font-weight:bold" : "";

                    sb.Append($"<tr style='background-color:{bg}'>" +
                              $"<td align='center'>{i + 1}</td>" +
                              $"<td>{Esc(d.EmpId)}</td>" +
                              $"<td>{Esc(d.Month)}</td>" +
                              $"<td align='right'>{Num(d.GtnTds)}</td>" +
                              $"<td align='right'>{Num(d.EtdsTds)}</td>" +
                              $"<td align='right' style='{tdsStyle}'>{Num(d.TdsDiff)}</td>" +
                              $"<td align='right'>{Num(d.GtnGross)}</td>" +
                              $"<td align='right'>{Num(d.EtdsGross)}</td>" +
                              $"<td align='right' style='{grossStyle}'>{Num(d.GrossDiff)}</td></tr>");
                }
                sb.Append("</table>");
            }

            sb.Append("<p style='font-size:11px;color:#777'>This is a system generated mail. Please do not reply.</p>");
            sb.Append("</div>");

            return sb.ToString();
        }

        // ── json helpers (no external dependency) ──────────────────────────────

        private static string JsonEscape(string s)
        {
            if (s == null) return "";
            var sb = new StringBuilder(s.Length + 32);
            foreach (char ch in s)
            {
                switch (ch)
                {
                    case '"': sb.Append("\\\""); break;
                    case '\\': sb.Append("\\\\"); break;
                    case '\b': sb.Append("\\b"); break;
                    case '\f': sb.Append("\\f"); break;
                    case '\n': sb.Append("\\n"); break;
                    case '\r': sb.Append("\\r"); break;
                    case '\t': sb.Append("\\t"); break;
                    default:
                        if (ch < 32 || ch > 126)
                            sb.Append("\\u").Append(((int)ch).ToString("x4"));
                        else
                            sb.Append(ch);
                        break;
                }
            }
            return sb.ToString();
        }

        private static string BuildJsonPayload()
        {
            var sb = new StringBuilder();
            sb.Append("{\"recipients\":[");
            for (int i = 0; i < recipients.Count; i++)
            {
                if (i > 0) sb.Append(',');
                sb.Append('"').Append(JsonEscape(recipients[i])).Append('"');
            }
            sb.Append("],\"subject\":\"").Append(JsonEscape($"{clientName}: Quarterly TDS alert")).Append('"');
            sb.Append(",\"body\":\"").Append(JsonEscape(BuildHtmlBody())).Append('"');
            sb.Append('}');
            return sb.ToString();
        }

        // ── email alert ────────────────────────────────────────────────────────

        /// <summary>POSTs the alert payload to the email API. Skipped when nothing to report.</summary>
        private static void SendEmailAlert()
        {
            try
            {
                // Nothing to report → no mail
                if (exceptions.Count == 0 && differences.Count == 0)
                {
                    Console.WriteLine("No exceptions and no differences found – email alert not sent.");
                    return;
                }

                if (string.IsNullOrWhiteSpace(emailApiUrl) || emailApiUrl == "PUT_API_LINK_HERE")
                {
                    Console.WriteLine("Email API URL not configured – alert skipped.");
                    return;
                }

                if (recipients.Count == 0)
                {
                    Console.WriteLine("No recipients in Config\\alerts.txt – alert skipped.");
                    return;
                }

                string json = BuildJsonPayload();

                using (var http = new HttpClient())
                {
                    http.Timeout = TimeSpan.FromSeconds(60);
                    var content = new StringContent(json, Encoding.UTF8, "application/json");
                    var resp = http.PostAsync(emailApiUrl, content).GetAwaiter().GetResult();

                    if (resp.IsSuccessStatusCode)
                        Console.WriteLine($"Email alert sent successfully to {recipients.Count} recipient(s). " +
                                          $"({exceptions.Count} exception(s), {differences.Count} difference row(s))");
                    else
                        Console.WriteLine($"Email API failed: {(int)resp.StatusCode} {resp.ReasonPhrase}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Email alert failed: " + ex.Message);
            }
        }

        // ── logging ────────────────────────────────────────────────────────────
        public static void Log(string message, string context = "General")
        {
            exceptions.Add((DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"), context, message));
            try
            {
                string logPath = Path.Combine(
                    outputFolder,
                    DateTime.Today.ToString("ddMMMMyyyy") + "_QuarterlyReco.log");
                Directory.CreateDirectory(Path.GetDirectoryName(logPath));
                File.AppendAllText(logPath, $"{DateTime.Now:yyyy-MM-dd HH:mm:ss}  [{context}]  {message}{Environment.NewLine}");
                Console.WriteLine("[LOG] " + message);
            }
            catch { /* silent */ }
        }
    }
}