using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Media;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using Color = System.Drawing.Color;

namespace TDS_reconciliation
{
    /// <summary>
    /// Quarterly TDS Reconciliation
    /// 
    /// Input folder expects:
    ///   - 3 GTN files  : filenames containing "gtn" AND a month+year substring (e.g. "January 2026", "February 2026", "March 2026")
    ///   - 1 eTDS file  : filename containing "etds"
    ///
    /// GTN columns consumed (case-insensitive, spaces stripped):
    ///   Employee No | GROSS EARNING | 500 Income Tax | 501 Education Cess | 502 Surcharge
    ///
    /// eTDS sheet "DD" columns consumed:
    ///   Employee No. (provided for reference, not part of eTDS format)
    ///   Total Tax Deposited
    ///   Amount Paid / Credited (Rs.)
    ///   Date on which tax Deducted   (format ddMMyyyy)
    ///
    /// Output columns (per GTN month, e.g. January 2026):
    ///   Employee Id
    ///   Total TDS in <Month> (from GTN)
    ///   Total TDS in eTDS file for <Month>
    ///   TDS Difference
    ///   Total Gross in <Month> (from GTN)
    ///   Total Gross in eTDS file for <Month>
    ///   Gross Difference
    /// </summary>
    public class QuarterlyReco
    {
        // ── paths ──────────────────────────────────────────────────────────────
        public static string basePath = AppDomain.CurrentDomain.BaseDirectory;
        public static string inputFolder = Path.Combine(basePath, "Input");
        public static string outputFolder = Path.Combine(basePath, "Output");

        // ── helpers ────────────────────────────────────────────────────────────

        /// <summary>Lower-case + strip spaces for loose header matching.</summary>
        private static string Shrink(string s) =>
            s == null ? "" : s.ToLower().Replace(" ", "").Replace(".", "").Replace("/", "").Replace("(", "").Replace(")", "");

        /// <summary>
        /// Return 1-based column index whose header matches <paramref name="name"/> after shrinking.
        /// Returns -1 and logs if not found. Pass mustExist=false to suppress the warning.
        /// </summary>
        private static int FindColumn(ExcelWorksheet ws, string name, bool mustExist = true)
        {
            string target = Shrink(name);
            int total = ws.Dimension?.End.Column ?? 0;
            int totalrow= ws.Dimension?.End.Row ?? 0;
            for (int r = 1; r <= totalrow; r++)
            {
                for (int c = 1; c <= total; c++)
                {
                    if (Shrink(ws.Cells[r, c].Text) == target)
                        return c;
                }
            }
            if (mustExist)
                Log($"Column '{name}' not found in sheet '{ws.Name}'.");
            return -1;
        }

        /// <summary>Safely parse a cell as double; returns 0 on failure.</summary>
        private static double ToDouble(ExcelRange cell)
        {
            return double.TryParse(cell.Text, out double v) ? v : 0;
        }

        // ── main ───────────────────────────────────────────────────────────────
        public static void Main(string[] args)
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            Directory.CreateDirectory(outputFolder);

            Console.WriteLine("Paste input files and press Enter to start processing.");
            Console.ReadLine();

            // ── locate input files ─────────────────────────────────────────────
            var allXlsx = Directory.GetFiles(inputFolder, "*.xls*");

            // GTN files: name contains "gtn" (case-insensitive)
            var gtnFiles = allXlsx
                .Where(f => Path.GetFileNameWithoutExtension(f).ToLower().Contains("gtn"))
                .ToList();

            // eTDS file: name contains "etds" (case-insensitive)
            var etdsFiles = allXlsx
                .Where(f => Path.GetFileNameWithoutExtension(f).ToLower().Contains("etds"))
                .ToList();

            if (gtnFiles.Count == 0)
            {
                Console.WriteLine("ERROR: No GTN files found in Input folder.");
                Console.ReadLine(); return;
            }
            if (etdsFiles.Count == 0)
            {
                Console.WriteLine("ERROR: No eTDS file found in Input folder.");
                Console.ReadLine(); return;
            }

            string etdsPath = etdsFiles.First();
            Console.WriteLine($"eTDS file : {Path.GetFileName(etdsPath)}");

            // ── parse month+year from each GTN filename ────────────────────────
            // Expected substring like "January 2026", "February 2026", etc.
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

                // Try to detect "MonthName YYYY" in filename
                string detectedLabel = null;
                foreach (var mn in monthNames)
                {
                    // look for "january 2026" pattern anywhere in filename (case-insensitive)
                    int idx = fname.ToLower().IndexOf(mn.ToLower());
                    if (idx >= 0)
                    {
                        // try to grab the 4-digit year that follows (with optional space)
                        string after = fname.Substring(idx + mn.Length).TrimStart();
                        string yearStr = new string(after.TakeWhile(char.IsDigit).ToArray());
                        if (yearStr.Length == 4)
                            detectedLabel = mn + " " + yearStr;
                        else
                            detectedLabel = mn; // fallback – no year found
                        break;
                    }
                }

                if (detectedLabel == null)
                {
                    Log($"WARNING: Could not detect month in GTN filename '{fname}'. Skipping.");
                    continue;
                }

                Console.WriteLine($"GTN file  : {Path.GetFileName(gtnPath)}  →  period: {detectedLabel}");

                var dict = new Dictionary<string, (double TDS, double Gross)>(StringComparer.OrdinalIgnoreCase);
                gtnData[detectedLabel] = dict;

                 var pkg = new ExcelPackage(new FileInfo(gtnPath));
                // Use the first worksheet (GTN files typically have one sheet)
                var ws = pkg.Workbook.Worksheets[0];
                if (ws == null) { Log($"No worksheet in {fname}"); continue; }

                int colEmp = FindColumn(ws, "Employee No");
                int colGross = FindColumn(ws, "GROSS EARNING");
                int col500 = FindColumn(ws, "500 Income Tax", mustExist: false);
                int col501 = FindColumn(ws, "501 Education Cess", mustExist: false);
                int col501sur = FindColumn(ws, "501 Surcharge", mustExist: false);
                int col502 = FindColumn(ws, "502 Surcharge", mustExist: false);
                int col502cess = FindColumn(ws, "502 Education Cess", mustExist: false);
                if (colEmp == -1 || colGross == -1)
                {
                    Log($"Skipping {fname} – mandatory columns missing.");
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
                    if (col502 != -1) tds += ToDouble(ws.Cells[r, col502]);
                    if (col502cess != -1) tds += ToDouble(ws.Cells[r, col502cess]);
                    if (col501sur != -1) tds += ToDouble(ws.Cells[r, col501sur]);
                    if (dict.ContainsKey(empId))
                        dict[empId] = (dict[empId].TDS + tds, dict[empId].Gross + gross);
                    else
                        dict[empId] = (tds, gross);
                }
            }

            // ── parse eTDS sheet "DD" ──────────────────────────────────────────
            // Map: "January 2026" -> { EmpId -> (TDS, Gross) }
            var etdsData = new Dictionary<string, Dictionary<string, (double TDS, double Gross)>>(StringComparer.OrdinalIgnoreCase);

            using (var pkg = new ExcelPackage(new FileInfo(etdsPath)))
            {
                ExcelWorksheet ddSheet = null;

                // Find sheet named "DD" (case-insensitive)
                foreach (var ws2 in pkg.Workbook.Worksheets)
                {
                    if (ws2.Name.Trim().Equals("DD", StringComparison.OrdinalIgnoreCase))
                    {
                        ddSheet = ws2; break;
                    }
                }

                if (ddSheet == null)
                {
                    Console.WriteLine("ERROR: Sheet 'DD' not found in eTDS file.");
                    Console.ReadLine(); return;
                }

                int colEmpE = FindColumn(ddSheet, "Employee No. (provided for reference, not part of eTDS format) ");
                int colTds = FindColumn(ddSheet, "Total Tax Deposited");
                int colGrossE = FindColumn(ddSheet, "Amount Paid / Credited Rs");   // shrunk removes . ( )
                int colDate = FindColumn(ddSheet, "Date on which tax Deducted");

                if (colEmpE == -1 || colTds == -1 || colGrossE == -1 || colDate == -1)
                {
                    Console.WriteLine("ERROR: One or more required columns missing in eTDS sheet 'DD'. Check log.");
                    Console.ReadLine(); return;
                }

                int rowCount = ddSheet.Dimension.End.Row;
                for (int r = 2; r <= rowCount; r++)
                {
                    string empId = ddSheet.Cells[r, colEmpE].Text.Trim();
                    if (string.IsNullOrEmpty(empId)) continue;

                    string dateText = ddSheet.Cells[r, colDate].Text.Trim();

                    // Parse ddMMyyyy  e.g. "31012026"
                    string periodLabel = ParseMonthYear(dateText);
                    if (periodLabel == null)
                    {
                        Log($"Cannot parse date '{dateText}' at eTDS row {r}. Skipping.");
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

            Console.WriteLine("Processing completed. Output file generated. Press Enter to exit.");
            Console.ReadLine();
        }

        // ── parse "ddMMyyyy" → "Month YYYY" ───────────────────────────────────
        private static string ParseMonthYear(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return null;

            // Remove any separators so we work with pure digits
            string digits = new string(raw.Where(char.IsDigit).ToArray());

            if (digits.Length < 8) return null;

            // ddMMyyyy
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
            // Ordered list of GTN months (in the order files were discovered)
            var months = gtnData.Keys.OrderBy(m =>
            {
                // Sort by month index for a sensible quarter order
                var parts = m.Split(' ');
                string[] names = {
                    "January","February","March","April","May","June",
                    "July","August","September","October","November","December"
                };
                int mi = Array.IndexOf(names, parts[0]);
                int yi = parts.Length > 1 && int.TryParse(parts[1], out int y) ? y : 0;
                return yi * 12 + mi;
            }).ToList();

            // Collect all employee IDs across all sources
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

            var monthColStart = new Dictionary<string, int>(); // month -> first column of that month's block

            foreach (var month in months)
            {
                monthColStart[month] = col;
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
                    // GTN values
                    double gtnTds = gtnData.ContainsKey(month) && gtnData[month].ContainsKey(empId) ? gtnData[month][empId].TDS : 0;
                    double gtnGross = gtnData.ContainsKey(month) && gtnData[month].ContainsKey(empId) ? gtnData[month][empId].Gross : 0;

                    // eTDS values
                    double etdsTds = etdsData.ContainsKey(month) && etdsData[month].ContainsKey(empId) ? etdsData[month][empId].TDS : 0;
                    double etdsGross = etdsData.ContainsKey(month) && etdsData[month].ContainsKey(empId) ? etdsData[month][empId].Gross : 0;

                    ws.Cells[row, c++].Value = gtnTds;
                    ws.Cells[row, c++].Value = etdsTds;
                    ws.Cells[row, c++].Value = Math.Round(gtnTds - etdsTds, 2);
                    ws.Cells[row, c++].Value = gtnGross;
                    ws.Cells[row, c++].Value = etdsGross;
                    ws.Cells[row, c++].Value = Math.Round(gtnGross - etdsGross, 2);

                    // Anomaly logs
                    if (gtnTds > gtnGross && gtnGross > 0)
                        Log($"EmpId {empId} [{month}]: GTN TDS ({gtnTds}) > GTN Gross ({gtnGross})");
                    if (etdsTds > etdsGross && etdsGross > 0)
                        Log($"EmpId {empId} [{month}]: eTDS TDS ({etdsTds}) > eTDS Gross ({etdsGross})");
                }
                row++;
            }

            // ── formatting ────────────────────────────────────────────────────
            // Header row style
            using (var headerRange = ws.Cells[1, 1, 1, totalCols])
            {
                headerRange.Style.Font.Bold = true;
                headerRange.Style.Fill.PatternType = ExcelFillStyle.Solid;
                headerRange.Style.Fill.BackgroundColor.SetColor(Color.LightBlue);
                headerRange.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                headerRange.Style.WrapText = true;
                headerRange.Style.Border.BorderAround(ExcelBorderStyle.Thin);
            }

            // Borders for all data
            int lastRow = row - 1;
            if (lastRow >= 1)
            {
                var dataRange = ws.Cells[1, 1, lastRow, totalCols];
                dataRange.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                dataRange.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                dataRange.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                dataRange.Style.Border.Right.Style = ExcelBorderStyle.Thin;
            }

            // Highlight non-zero difference cells (TDS diff columns: col 4, 10, 16 ... i.e. every 6th from col 4)
            // And gross diff columns: col 7, 13, 19 ...
            for (int r = 2; r <= lastRow; r++)
            {
                int c = 2;
                foreach (var month in months)
                {
                    // TDS diff at offset c+2, Gross diff at offset c+5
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
                        ws.Cells[r, grossDiffCol].Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.LightYellow);
                    }
                    c += 6;
                }
            }

            ws.Cells.AutoFitColumns();
            ws.Row(1).Height = 80; // taller header for wrapped text

            string outFile = Path.Combine(outputFolder, "Quarterly_TDS_Reconciliation.xlsx");
            outPkg.SaveAs(new FileInfo(outFile));
            Console.WriteLine($"Output saved: {outFile}");
        }

        // ── logging ────────────────────────────────────────────────────────────
        public static void Log(string message)
        {
            try
            {
                string logPath = Path.Combine(
                    outputFolder,
                    DateTime.Today.ToString("ddMMMMyyyy") + "_QuarterlyReco.log");
                Directory.CreateDirectory(Path.GetDirectoryName(logPath));
                File.AppendAllText(logPath, $"{DateTime.Now:yyyy-MM-dd HH:mm:ss}  {message}{Environment.NewLine}");
                Console.WriteLine("[LOG] " + message);
            }
            catch { /* silent */ }
        }
    }
}