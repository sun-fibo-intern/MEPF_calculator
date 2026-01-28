using ClosedXML.Excel;
using MAK_MEPF_Calculator.Views;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace MAK_MEPF_Calculator.Helpers
{
    public static class ExcelTemplateBuilder
    {
        private static readonly string ExcelPath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
            "MAK_MEPF_Calculator.xlsx"
        );

        // =============================================================
        // 🔹 CREATE FULL TEMPLATE (All Sheets)
        // =============================================================
        public static void CreateExcelTemplate()
        {
            try
            {
                using (var wb = new XLWorkbook())
                {
                    BuildCctvSheet(wb.Worksheets.Add("CCTV"));
                    BuildElectricalSheet(wb.Worksheets.Add("Electrical"));
                    BuildFireFightingSheet(wb.Worksheets.Add("FireFighting"));
                    BuildHvacSheet(wb.Worksheets.Add("HVAC"));
                    BuildPheSheet(wb.Worksheets.Add("PHE"));

                    wb.SaveAs(ExcelPath);
                }

                System.Windows.MessageBox.Show(
                    $"✅ Excel Template Created Successfully!\n\nPath: {ExcelPath}",
                    "Success", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Information
                );
            }
            catch (Exception ex)
            {
                System.Windows.MessageBox.Show($"❌ Error creating Excel file:\n{ex.Message}",
                    "Error", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Error);
            }
        }

        // =============================================================
        // 🔹 UPDATE FIRE FIGHTING SHEET WITH BOTH TABLES
        // =============================================================
        public static void UpdateFireFightingSheet(
            Dictionary<string, string> pumpData,
            Dictionary<string, string> flowData,
            List<Views.FireFighting.PumpData> pumpSchedule,
            List<Views.FireFighting.FlowResult> flowResults = null)
        {
            try
            {
                if (!File.Exists(ExcelPath))
                    CreateExcelTemplate();

                using (var wb = new XLWorkbook(ExcelPath))
                {
                    var ws = wb.Worksheets.Contains("FireFighting")
                        ? wb.Worksheet("FireFighting")
                        : wb.Worksheets.Add("FireFighting");

                    UpdateFireFightingWorksheet(ws, pumpData, flowData, pumpSchedule, flowResults);
                    wb.Save();
                }
            }
            catch (Exception ex)
            {
                System.Windows.MessageBox.Show(
                    $"❌ Error saving Fire Fighting data:\n{ex.Message}",
                    "Save Error", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Error
                );
            }
        }

        // =============================================================
        // 🔹 UPDATE PHE SHEET WITH ALL 4 TABLES
        // =============================================================
        public static void UpdatePHESheet(PHEViewModel pheViewModel)
        {
            try
            {
                if (!File.Exists(ExcelPath))
                    CreateExcelTemplate();

                using (var wb = new XLWorkbook(ExcelPath))
                {
                    var ws = wb.Worksheets.Contains("PHE")
                        ? wb.Worksheet("PHE")
                        : wb.Worksheets.Add("PHE");

                    UpdatePHEWorksheet(ws, pheViewModel);
                    wb.Save();
                }
            }
            catch (Exception ex)
            {
                System.Windows.MessageBox.Show(
                    $"❌ Error saving PHE data:\n{ex.Message}",
                    "Save Error", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Error
                );
            }
        }

        // =============================================================
        // 🔹 FIRE FIGHTING SHEET WITH TWO TABLES
        // =============================================================
        private static void BuildFireFightingSheet(IXLWorksheet ws)
        {
            int row = 1;

            // Main Title
            ws.Cell(row, 1).Value = "FIRE FIGHTING CALCULATIONS";
            ws.Range(row, 1, row, 8).Merge().Style.Font.SetBold().Font.FontSize = 18;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightBlue;
            row += 3;

            // ========== TABLE 1: FIRE PUMP CALCULATIONS ==========
            BuildFirePumpTable(ws, ref row, null, null, true);

            // ========== TABLE 2: FLOW CALCULATIONS ==========
            BuildFlowCalculationsTable(ws, ref row, null, null, true);

            ws.Columns().AdjustToContents();
        }

        // =============================================================
        // 🔹 BUILD FIRE PUMP TABLE
        // =============================================================
        private static void BuildFirePumpTable(
            IXLWorksheet ws,
            ref int row,
            Dictionary<string, string> pumpData,
            List<Views.FireFighting.PumpData> pumpSchedule,
            bool isTemplate = true)
        {
            ws.Cell(row, 1).Value = "FIRE PUMP CALCULATIONS";
            ws.Range(row, 1, row, 8).Merge().Style.Font.SetBold().Font.FontSize = 16;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkBlue;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightGray;
            row++;

            // Project Details
            row = AddExcelSection2Column(ws, row, "PROJECT DETAILS", new (string, string)[]
            {
        ("Project Name", isTemplate ? "Reliance Jamnagar Township" : GetSafeValue(pumpData, "ProjectName")),
        ("Project Number", isTemplate ? "207" : GetSafeValue(pumpData, "ProjectNumber")),
        ("Date", isTemplate ? DateTime.Today.ToString("yyyy-MM-dd") : GetSafeValue(pumpData, "Date"))
            });

            // Hydraulic Parameters
            row = AddExcelSection2Column(ws, row, "HYDRAULIC PARAMETERS", new (string, string)[]
            {
        ("Flow Rate (LPM)", isTemplate ? "2400" : GetSafeValue(pumpData, "FlowRateLPM")),
        ("Water Velocity (m/s)", isTemplate ? "2.4" : GetSafeValue(pumpData, "Velocity")),
        ("Total Vertical Travel (m)", isTemplate ? "80.65" : GetSafeValue(pumpData, "VerticalTravel")),
        ("Total Pipe Length (m)", isTemplate ? "160.65" : GetSafeValue(pumpData, "PipeLength")),
        ("Residual Head (m)", isTemplate ? "35" : GetSafeValue(pumpData, "ResidualHead")),
        ("Friction Factor", isTemplate ? "0.022" : GetSafeValue(pumpData, "FrictionFactor")),
        ("Factor of Safety", isTemplate ? "1.2" : GetSafeValue(pumpData, "SafetyFactor"))
            });

            // Calculation Results
            row = AddExcelSection2Column(ws, row, "CALCULATION RESULTS", new (string, string)[]
            {
        ("Flow Rate (m³/s)", isTemplate ? "0.0400" : GetSafeValue(pumpData, "FlowM3S")),
        ("Pipe Diameter (m)", isTemplate ? "0.146" : GetSafeValue(pumpData, "PipeDiameterM")),
        ("Pipe Diameter (mm)", isTemplate ? "145.71" : GetSafeValue(pumpData, "PipeDiameterMM")),
        ("Selected Diameter (mm)", isTemplate ? "150" : GetSafeValue(pumpData, "SelectedDiameter")),
        ("Actual Velocity (m/s)", isTemplate ? "2.265" : GetSafeValue(pumpData, "ActualVelocity")),
        ("Frictional Head (m)", isTemplate ? "8.11" : GetSafeValue(pumpData, "FrictionalHead")),
        ("Total Head (m)", isTemplate ? "123.76" : GetSafeValue(pumpData, "TotalHead")),
        ("Velocity Check", isTemplate ? "✓ Within permissible limit" : GetSafeValue(pumpData, "VelocityCheck"))
            });

            // Load Summary
            row = AddExcelSection2Column(ws, row, "LOAD SUMMARY", new (string, string)[]
            {
        ("Normal Mode Load", isTemplate ? "12 KW" : GetSafeValue(pumpData, "NormalLoad")),
        ("Fire Mode - Running Load", isTemplate ? "164 KW" : GetSafeValue(pumpData, "RunningLoad")),
        ("Fire Mode - Starting Load", isTemplate ? "287 KW" : GetSafeValue(pumpData, "StartingLoad")),
        ("DG Design Load (for Fire)", isTemplate ? "287 KW" : GetSafeValue(pumpData, "DGLoad"))
            });

            // Pump Schedule Table
            row += 2;
            ws.Cell(row, 1).Value = "PUMP SCHEDULE";
            ws.Range(row, 1, row, 8).Merge().Style.Font.SetBold()
              .Fill.SetBackgroundColor(XLColor.LightYellow);
            row++;

            // Headers
            var pumpHeaders = new[] { "Sr.No", "Purpose", "Flow Rate (LPM)", "Head (m)", "HP", "KW", "Working", "Standby" };
            for (int i = 0; i < pumpHeaders.Length; i++)
            {
                ws.Cell(row, i + 1).Value = pumpHeaders[i];
                ws.Cell(row, i + 1).Style.Font.SetBold()
                  .Fill.SetBackgroundColor(XLColor.LightGray);
            }
            row++;

            if (isTemplate || pumpSchedule == null || pumpSchedule.Count == 0)
            {
                // Sample Data for Template
                var samplePumps = new[]
                {
            new XLCellValue[] { 1, "Main Pump", 2400, 124, 110, 82, 1, 0 },
            new XLCellValue[] { 2, "Sprinkler Pump", 2400, 124, 110, 82, 1, 0 },
            new XLCellValue[] { 3, "Common Standby Pump", 2400, 124, 110, 82, 0, 1 },
            new XLCellValue[] { 4, "Hydrant Jockey Pump", 180, 124, 8, 6, 1, 0 },
            new XLCellValue[] { 5, "Sprinkler Jockey Pump", 180, 124, 8, 6, 1, 0 },
            new XLCellValue[] { 6, "Booster Pump", 900, 35, 12, 9, 2, 0 }
        };

                for (int i = 0; i < samplePumps.Length; i++)
                {
                    for (int j = 0; j < samplePumps[i].Length; j++)
                    {
                        ws.Cell(row + i, j + 1).Value = samplePumps[i][j];
                    }
                }

                row += samplePumps.Length;
            }
            else
            {
                // Actual Pump Data
                for (int i = 0; i < pumpSchedule.Count; i++)
                {
                    var pump = pumpSchedule[i];
                    ws.Cell(row + i, 1).Value = (XLCellValue)pump.SrNo;
                    ws.Cell(row + i, 2).Value = (XLCellValue)pump.Purpose;
                    ws.Cell(row + i, 3).Value = (XLCellValue)pump.FlowRate;
                    ws.Cell(row + i, 4).Value = (XLCellValue)pump.Head;
                    ws.Cell(row + i, 5).Value = (XLCellValue)pump.HP;
                    ws.Cell(row + i, 6).Value = (XLCellValue)pump.KW;
                    ws.Cell(row + i, 7).Value = (XLCellValue)pump.Working;
                    ws.Cell(row + i, 8).Value = (XLCellValue)pump.Standby;
                }

                row += pumpSchedule.Count;
            }

            // Add borders for pump schedule
            int lastRow = row - 1;
            int dataRows = isTemplate ? 6 : pumpSchedule?.Count ?? 0;
            ws.Range(lastRow - dataRows, 1, lastRow, pumpHeaders.Length)
              .Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            ws.Range(lastRow - dataRows, 1, lastRow, pumpHeaders.Length)
              .Style.Border.InsideBorder = XLBorderStyleValues.Thin;

            row += 3;
        }

        // =============================================================
        // 🔹 BUILD FLOW CALCULATIONS TABLE
        // =============================================================
        private static void BuildFlowCalculationsTable(
            IXLWorksheet ws,
            ref int row,
            Dictionary<string, string> flowData,
            List<Views.FireFighting.FlowResult> flowResults,
            bool isTemplate = true)
        {
            ws.Cell(row, 1).Value = "FLOW CALCULATIONS";
            ws.Range(row, 1, row, 5).Merge().Style.Font.SetBold().Font.FontSize = 16;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkBlue;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightGray;
            row++;

            // Input Parameters
            row = AddExcelSection2Column(ws, row, "INPUT PARAMETERS", new (string, string)[]
            {
        ("Number of Sprinklers", isTemplate ? "1" : GetSafeValue(flowData, "Sprinklers")),
        ("Flow per Sprinkler (LPM)", isTemplate ? "900" : GetSafeValue(flowData, "Flow"))
            });

            // Results
            row = AddExcelSection2Column(ws, row, "FLOW RESULTS", new (string, string)[]
            {
        ("Total Flow Required", isTemplate ? "900.00 LPM" : GetSafeValue(flowData, "TotalFlow")),
        ("Flow in m³/sec", isTemplate ? "0.015000 m³/s" : GetSafeValue(flowData, "TotalFlowM3"))
            });

            // Detailed Results Table
            row += 2;
            ws.Cell(row, 1).Value = "DETAILED RESULTS";
            ws.Range(row, 1, row, 5).Merge().Style.Font.SetBold()
              .Fill.SetBackgroundColor(XLColor.LightYellow);
            row++;

            // Headers
            var flowHeaders = new[] { "Sr.No", "Description", "Value", "Unit", "Remarks" };
            for (int i = 0; i < flowHeaders.Length; i++)
            {
                ws.Cell(row, i + 1).Value = flowHeaders[i];
                ws.Cell(row, i + 1).Style.Font.SetBold()
                  .Fill.SetBackgroundColor(XLColor.LightGray);
            }
            row++;

            if (isTemplate || flowResults == null || flowResults.Count == 0)
            {
                // Sample Data for Template
                var sampleFlowData = new[]
                {
            new XLCellValue[] { 1, "Number of Sprinklers", 1, "Nos", "Input" },
            new XLCellValue[] { 2, "Flow per Sprinkler", 900, "LPM", "Input" },
            new XLCellValue[] { 3, "Total Flow (LPM)", 900, "LPM", "Calculated" },
            new XLCellValue[] { 4, "Total Flow (m³/s)", 0.015, "m³/s", "Calculated" },
            new XLCellValue[] { 5, "Total Flow (m³/hr)", 54, "m³/hr", "Calculated" },
            new XLCellValue[] { 6, "Hourly Water Requirement", 54000, "Liters", "For 1 hour operation" }
        };

                for (int i = 0; i < sampleFlowData.Length; i++)
                {
                    for (int j = 0; j < sampleFlowData[i].Length; j++)
                    {
                        ws.Cell(row + i, j + 1).Value = sampleFlowData[i][j];
                    }
                }

                row += sampleFlowData.Length;
            }
            else
            {
                // Actual Flow Results Data
                for (int i = 0; i < flowResults.Count; i++)
                {
                    var result = flowResults[i];
                    ws.Cell(row + i, 1).Value = (XLCellValue)result.Index;
                    ws.Cell(row + i, 2).Value = (XLCellValue)result.Description;
                    ws.Cell(row + i, 3).Value = (XLCellValue)result.Value;
                    ws.Cell(row + i, 4).Value = (XLCellValue)result.Unit;
                    ws.Cell(row + i, 5).Value = (XLCellValue)result.Remarks;
                }

                row += flowResults.Count;
            }

            // Add borders for flow table
            int lastRow = row - 1;
            int dataRows = isTemplate ? 6 : flowResults?.Count ?? 0;
            ws.Range(lastRow - dataRows, 1, lastRow, flowHeaders.Length)
              .Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            ws.Range(lastRow - dataRows, 1, lastRow, flowHeaders.Length)
              .Style.Border.InsideBorder = XLBorderStyleValues.Thin;

            ws.Columns().AdjustToContents();
        }

        // =============================================================
        // 🔹 PHE SHEET WITH ALL 4 SECTIONS
        // =============================================================
        private static void BuildPheSheet(IXLWorksheet ws)
        {
            int row = 1;

            // Main Title
            ws.Cell(row, 1).Value = "PHE CALCULATIONS - PLUMBING, HYGIENE & ENVIRONMENT";
            ws.Range(row, 1, row, 10).Merge().Style.Font.SetBold().Font.FontSize = 18;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.FromArgb(251, 140, 0);
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.White;
            row += 3;

            // ========== SECTION 1: DOMESTIC & FLUSHING PUMP ==========
            BuildDomesticFlushingPumpTable(ws, ref row, true);

            // ========== SECTION 2: OWC MACHINE CALCULATION ==========
            BuildOWCMachineTable(ws, ref row, true);

            // ========== SECTION 3: RAIN WATER HARVESTING ==========
            BuildRainWaterTable(ws, ref row, true);

            // ========== SECTION 4: WATER DEMAND CALCULATION ==========
            BuildWaterDemandTable(ws, ref row, true);

            ws.Columns().AdjustToContents();
        }

        // =============================================================
        // 🔹 BUILD DOMESTIC & FLUSHING PUMP TABLE
        // =============================================================
        private static void BuildDomesticFlushingPumpTable(IXLWorksheet ws, ref int row, bool isTemplate = true)
        {
            // SECTION HEADER
            ws.Cell(row, 1).Value = "1. DOMESTIC & FLUSHING PUMP CALCULATIONS";
            ws.Range(row, 1, row, 6).Merge().Style.Font.SetBold().Font.FontSize = 16;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkBlue;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightGray;
            row++;

            // DP PUMP SECTION
            row = AddExcelSection3Column(ws, row, "DOMESTIC PUMP (DP) CALCULATIONS", new (string, string, string)[]
            {
                ("Flow rate", isTemplate ? "150" : "", "lpm"),
                ("Pipe Diameter", isTemplate ? "50" : "", "mm"),
                ("Head", isTemplate ? "108" : "", "mWC"),
                ("Pump efficiency", isTemplate ? "0.6" : "", "n"),
                ("No of Pumps (working)", isTemplate ? "1" : "", ""),
                ("No of Pumps (standby)", isTemplate ? "1" : "", "")
            });

            // DP ELECTRICAL LOAD
            row = AddExcelSection3Column(ws, row, "ELECTRICAL LOAD - DOMESTIC PUMP", new (string, string, string)[]
            {
                ("Electrical Load", "Per Pump", ""),
                ("HP", isTemplate ? "6.0" : "", ""),
                ("KW", isTemplate ? "4.5" : "", "")
            });

            row += 2;

            // FP PUMP SECTION
            ws.Cell(row, 1).Value = "FLUSHING PUMP (FP) CALCULATIONS";
            ws.Range(row, 1, row, 6).Merge().Style.Font.SetBold().Font.FontSize = 14;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkGreen;
            row++;

            // Input Parameters Table for FP Pump
            var fpData = new (string, string, string)[]
            {
                ("Total water demand", isTemplate ? "14" : "", "cum"),
                ("Pumping Hours", isTemplate ? "180" : "", "mins"),
                ("Water Velocity", isTemplate ? "1.8" : "", "m/s (1.5 to 2.4 m/s)"),
                ("Flow rate", isTemplate ? "0.0013" : "", "cum/s"),
                ("Diameter of pipe arrived", isTemplate ? "0.030" : "", "m"),
                ("Diameter of pipe arrived", isTemplate ? "30.29" : "", "mm"),
                ("Total vertical travel from tank bottom", isTemplate ? "89.95" : "", "m"),
                ("Total length of piping", isTemplate ? "169.95" : "", "m"),
                ("Residual head for flow", isTemplate ? "5" : "", "m"),
                ("Friction Factor for pipe", isTemplate ? "0.022" : "", ""),
                ("Diameter of pipe", isTemplate ? "0.05" : "", "m"),
                ("Diameter of pipe", isTemplate ? "50" : "", "mm"),
                ("Factor of safety for piping length", isTemplate ? "1.2" : "", ""),
                ("Frictional head", isTemplate ? "14.48" : "", ""),
                ("Total head", isTemplate ? "109.43" : "", "")
            };

            // Create table with headers
            ws.Cell(row, 1).Value = "Parameter";
            ws.Cell(row, 2).Value = "Value";
            ws.Cell(row, 3).Value = "Unit/Remarks";
            ws.Range(row, 1, row, 3).Style.Font.Bold = true;
            ws.Range(row, 1, row, 3).Style.Fill.BackgroundColor = XLColor.LightGray;
            row++;

            foreach (var (param, value, unit) in fpData)
            {
                ws.Cell(row, 1).Value = param;
                ws.Cell(row, 2).Value = value;
                ws.Cell(row, 3).Value = unit;
                row++;
            }

            row += 3;
        }

        // =============================================================
        // 🔹 BUILD OWC MACHINE TABLE
        // =============================================================
        private static void BuildOWCMachineTable(IXLWorksheet ws, ref int row, bool isTemplate = true)
        {
            // SECTION HEADER
            ws.Cell(row, 1).Value = "2. OWC MACHINE CALCULATION";
            ws.Range(row, 1, row, 10).Merge().Style.Font.SetBold().Font.FontSize = 16;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkBlue;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightGray;
            row++;

            // TOTAL WASTE
            row = AddExcelSection3Column(ws, row, "INPUT PARAMETER", new (string, string, string)[]
            {
                ("Total Biodegradable waste", isTemplate ? "110" : "", "kg/day")
            });

            row += 1;

            // OWC MACHINE SELECTION TABLE HEADER
            ws.Cell(row, 1).Value = "OWC MACHINE SELECTION";
            ws.Range(row, 1, row, 10).Merge().Style.Font.SetBold().Font.FontSize = 14;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkGreen;
            row++;

            // Table Headers
            string[] owcHeaders = {
                "Sr.No", "Select OWC Model", "Per batch capacity (kg)",
                "No. of Batches", "Per Day Capacity (kg)", "Unit Consumed by Machine",
                "HP of Machine", "kW of Machine", "Area of Machine (Sq. Feet)",
                "Area of Machine (Sq. Mtr.)"
            };

            for (int i = 0; i < owcHeaders.Length; i++)
            {
                ws.Cell(row, i + 1).Value = owcHeaders[i];
                ws.Cell(row, i + 1).Style.Font.SetBold()
                  .Fill.SetBackgroundColor(XLColor.LightGray);
            }
            row++;

            if (isTemplate)
            {
                // Sample Data for Template
                var sampleOWCData = new[]
                {
                    new XLCellValue[] { 1, "OWC 120", 50, 8, 400, 8, 16, 11.94, 34, 3 },
                    new XLCellValue[] { 2, "Select", 0, 4, 0, 0, 0, 0.00, 0, 0 },
                    new XLCellValue[] { 3, "Select", 0, 6, 0, 0, 0, 0.00, 0, 0 },
                    new XLCellValue[] { 4, "Select", 0, 0, 0, 0, 0, 0.00, 0, 0 },
                    new XLCellValue[] { 5, "Select", 0, 0, 0, 0, 0, 0.00, 0, 0 },
                    new XLCellValue[] { 6, "Select", 0, 0, 0, 0, 0, 0.00, 0, 0 },
                    new XLCellValue[] { 7, "Select", 0, 0, 0, 0, 0, 0.00, 0, 0 },
                    new XLCellValue[] { 8, "Select", 0, 0, 0, 0, 0, 0.00, 0, 0 }
                };

                for (int i = 0; i < sampleOWCData.Length; i++)
                {
                    for (int j = 0; j < sampleOWCData[i].Length; j++)
                    {
                        ws.Cell(row + i, j + 1).Value = sampleOWCData[i][j];
                    }
                }

                row += sampleOWCData.Length;
            }

            // Add borders for OWC table
            ws.Range(row - 9, 1, row - 1, owcHeaders.Length)
              .Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            ws.Range(row - 9, 1, row - 1, owcHeaders.Length)
              .Style.Border.InsideBorder = XLBorderStyleValues.Thin;

            row += 2;

            // SYSTEM DETAILS
            row = AddExcelSection3Column(ws, row, "SYSTEM DETAILS (Quantity, Area & Power)", new (string, string, string)[]
            {
                ("Total biodegradable waste treated", isTemplate ? "400" : "", "kg"),
                ("Total HP Required for Machine(s)", isTemplate ? "16" : "", "HP"),
                ("Electrical Power of Machine(s)", isTemplate ? "11.94" : "", "kW"),
                ("Total area required for selected machine(s)", isTemplate ? "3" : "", "Sq.Mtr."),
                ("Total area required for small truck & accessing", isTemplate ? "25" : "", "Sq.Mtr."),
                ("Total area required for big truck & accessing", isTemplate ? "0" : "", "Sq.Mtr."),
                ("Total Area Required for System", isTemplate ? "44" : "", "Sq.Mtr.")
            });

            // Note
            ws.Cell(row, 1).Value = "Note: Select total area for system considering area for machines, area for curing & area for truck with accessing area as per project requirements & quantity of waste to be treated.";
            ws.Range(row, 1, row, 6).Merge().Style.Font.Italic = true;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkRed;
            row += 2;
        }

        // =============================================================
        // 🔹 BUILD RAIN WATER HARVESTING TABLE
        // =============================================================
        private static void BuildRainWaterTable(IXLWorksheet ws, ref int row, bool isTemplate = true)
        {
            // SECTION HEADER
            ws.Cell(row, 1).Value = "3. RAIN WATER HARVESTING CALCULATION";
            ws.Range(row, 1, row, 6).Merge().Style.Font.SetBold().Font.FontSize = 16;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkBlue;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightGray;
            row++;

            row = AddExcelSection3Column(ws, row, "RAIN WATER STORAGE TANK CALCULATION", new (string, string, string)[]
            {
                ("Terrace Area", isTemplate ? "269" : "", "Sq. Metre"),
                ("Considering Daily Avg. Rainfall", isTemplate ? "30" : "", "mm/day"),
                ("Runoff Coefficient", isTemplate ? "0.9" : "", ""),
                ("Rain Water Available from Terrace Area", isTemplate ? "7.26" : "", "Cu. Metre"),
                ("Considering 2days Water Storage", isTemplate ? "14.53" : "", "Cu. Metre"),
                ("Hence Rain Water Tank Proposed", isTemplate ? "15" : "", "Cu. Metre")
            });

            row += 2;
        }

        // =============================================================
        // 🔹 BUILD WATER DEMAND TABLE
        // =============================================================
        private static void BuildWaterDemandTable(IXLWorksheet ws, ref int row, bool isTemplate = true)
        {
            // SECTION HEADER
            ws.Cell(row, 1).Value = "4. WATER DEMAND CALCULATION";
            ws.Range(row, 1, row, 6).Merge().Style.Font.SetBold().Font.FontSize = 16;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkBlue;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightGray;
            row++;

            // RESIDENTIAL WATER DEMAND
            row = AddExcelSection3Column(ws, row, "TOTAL WATER DEMAND FOR RESIDENTIAL WING", new (string, string, string)[]
            {
                ("A-WING", "", ""),
                ("Domestic", isTemplate ? "27" : "", "m³/day"),
                ("Flushing", isTemplate ? "14" : "", "m³/day"),
                ("Sub Total", isTemplate ? "41" : "", "m³/day"),
                ("B-WING", "", ""),
                ("Domestic", isTemplate ? "42" : "", "m³/day"),
                ("Flushing", isTemplate ? "21" : "", "m³/day"),
                ("Sub Total", isTemplate ? "63" : "", "m³/day"),
                ("TOTAL", "", ""),
                ("Domestic", isTemplate ? "69" : "", "m³/day"),
                ("Flushing", isTemplate ? "35" : "", "m³/day"),
                ("Irrigation/Landscaping", isTemplate ? "2" : "", "m³/day"),
                ("Swimming Pool", isTemplate ? "3" : "", "m³/day"),
                ("Capacity of STP (85%)", isTemplate ? "88" : "", "m³/day"),
                ("Treated Water (90%)", isTemplate ? "80" : "", "m³/day"),
                ("Total Water Demand (For A & B wing)", isTemplate ? "109" : "", "m³/day")
            });

            row += 2;

            // COMMERCIAL WATER DEMAND
            row = AddExcelSection3Column(ws, row, "WATER DEMAND FOR COMMERCIAL BUILDING", new (string, string, string)[]
            {
                ("TOTAL WATER DEMAND COMMERCIAL BUILDING", "", ""),
                ("Domestic", isTemplate ? "2.5" : "", "m³/day"),
                ("Flushing", isTemplate ? "3.2" : "", "m³/day"),
                ("For Public Parking Domestic", isTemplate ? "4.5" : "", "m³/day"),
                ("For Public Parking Flushing", isTemplate ? "6.5" : "", "m³/day"),
                ("Capacity of STP (85%)", isTemplate ? "14" : "", "m³/day"),
                ("Treated Water (90%)", isTemplate ? "13" : "", "m³/day"),
                ("Total Water Demand (For Commercial Area)", isTemplate ? "17" : "", "m³/day")
            });
        }

        // =============================================================
        // 🔹 UPDATE PHE WORKSHEET WITH LIVE DATA
        // =============================================================
        private static void UpdatePHEWorksheet(IXLWorksheet ws, PHEViewModel pheViewModel)
        {
            ws.Clear();
            int row = 1;

            // Main Title
            ws.Cell(row, 1).Value = "PHE CALCULATIONS - PLUMBING, HYGIENE & ENVIRONMENT";
            ws.Range(row, 1, row, 10).Merge().Style.Font.SetBold().Font.FontSize = 18;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.FromArgb(251, 140, 0);
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.White;
            row += 3;

            // ========== SECTION 1: DOMESTIC & FLUSHING PUMP ==========
            UpdateDomesticFlushingPumpSection(ws, ref row, pheViewModel);

            // ========== SECTION 2: OWC MACHINE CALCULATION ==========
            UpdateOWCMachineSection(ws, ref row, pheViewModel);

            // ========== SECTION 3: RAIN WATER HARVESTING ==========
            UpdateRainWaterSection(ws, ref row, pheViewModel);

            // ========== SECTION 4: WATER DEMAND CALCULATION ==========
            UpdateWaterDemandSection(ws, ref row, pheViewModel);

            ws.Columns().AdjustToContents();
        }

        // =============================================================
        // 🔹 UPDATE DOMESTIC & FLUSHING PUMP SECTION
        // =============================================================
        private static void UpdateDomesticFlushingPumpSection(IXLWorksheet ws, ref int row, PHEViewModel vm)
        {
            // SECTION HEADER
            ws.Cell(row, 1).Value = "1. DOMESTIC & FLUSHING PUMP CALCULATIONS";
            ws.Range(row, 1, row, 6).Merge().Style.Font.SetBold().Font.FontSize = 16;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkBlue;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightGray;
            row++;

            // DP PUMP SECTION
            row = AddExcelSection3Column(ws, row, "DOMESTIC PUMP (DP) CALCULATIONS", new (string, string, string)[]
            {
                ("Flow rate", vm.DpFlowRate.ToString("F0"), "lpm"),
                ("Pipe Diameter", vm.DpPipeDiameter.ToString("F0"), "mm"),
                ("Head", vm.DpHead.ToString("F0"), "mWC"),
                ("Pump efficiency", vm.DpEfficiency.ToString("F2"), "n"),
                ("No of Pumps (working)", vm.DpWorkingPumps.ToString(), ""),
                ("No of Pumps (standby)", vm.DpStandbyPumps.ToString(), "")
            });

            // DP ELECTRICAL LOAD
            row = AddExcelSection3Column(ws, row, "ELECTRICAL LOAD - DOMESTIC PUMP", new (string, string, string)[]
            {
                ("Electrical Load", "Per Pump", "Total"),
                ("HP", vm.DpPumpHP.ToString("F1"), (vm.DpPumpHP * vm.DpWorkingPumps).ToString("F1")),
                ("KW", vm.DpPumpKW.ToString("F1"), (vm.DpPumpKW * vm.DpWorkingPumps).ToString("F1"))
            });

            row += 2;

            // FP PUMP SECTION
            ws.Cell(row, 1).Value = "FLUSHING PUMP (FP) CALCULATIONS";
            ws.Range(row, 1, row, 6).Merge().Style.Font.SetBold().Font.FontSize = 14;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkGreen;
            row++;

            // Create table with headers
            ws.Cell(row, 1).Value = "Parameter";
            ws.Cell(row, 2).Value = "Value";
            ws.Cell(row, 3).Value = "Unit/Remarks";
            ws.Range(row, 1, row, 3).Style.Font.Bold = true;
            ws.Range(row, 1, row, 3).Style.Fill.BackgroundColor = XLColor.LightGray;
            row++;

            var fpData = new List<(string, string, string)>
            {
                ("Total water demand", vm.DpTotalWaterDemand.ToString("F0"), "cum"),
                ("Pumping Hours", vm.DpPumpingHours.ToString("F0"), "mins"),
                ("Water Velocity", vm.DpWaterVelocity.ToString("F1"), "m/s (1.5 to 2.4 m/s)"),
                ("Flow rate", vm.DpFlowCumSec.ToString("F4"), "cum/s"),
                ("Diameter of pipe arrived", vm.DpPipeDiameterM.ToString("F3"), "m"),
                ("Diameter of pipe arrived", vm.DpPipeDiameterMM.ToString("F1"), "mm"),
                ("Total vertical travel from tank bottom", vm.DpVerticalTravel.ToString("F2"), "m"),
                ("Total length of piping", vm.DpTotalPipeLength.ToString("F2"), "m"),
                ("Residual head for flow", vm.DpResidualHead.ToString("F0"), "m"),
                ("Friction Factor for pipe", vm.DpFrictionFactor.ToString("F3"), ""),
                ("Factor of safety for piping length", vm.DpSafetyFactor.ToString("F1"), ""),
                ("Frictional head", vm.DpFrictionalHead.ToString("F2"), ""),
                ("Total head", vm.DpTotalHead.ToString("F2"), "")
            };

            foreach (var (param, value, unit) in fpData)
            {
                ws.Cell(row, 1).Value = param;
                ws.Cell(row, 2).Value = value;
                ws.Cell(row, 3).Value = unit;
                row++;
            }

            row += 3;
        }

        // =============================================================
        // 🔹 UPDATE OWC MACHINE SECTION
        // =============================================================
        private static void UpdateOWCMachineSection(IXLWorksheet ws, ref int row, PHEViewModel vm)
        {
            // SECTION HEADER
            ws.Cell(row, 1).Value = "2. OWC MACHINE CALCULATION";
            ws.Range(row, 1, row, 10).Merge().Style.Font.SetBold().Font.FontSize = 16;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkBlue;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightGray;
            row++;

            // TOTAL WASTE
            row = AddExcelSection3Column(ws, row, "INPUT PARAMETER", new (string, string, string)[]
            {
                ("Total Biodegradable waste", vm.TotalBiodegradableWaste.ToString("F0"), "kg/day")
            });

            row += 1;

            // OWC MACHINE SELECTION TABLE HEADER
            ws.Cell(row, 1).Value = "OWC MACHINE SELECTION";
            ws.Range(row, 1, row, 10).Merge().Style.Font.SetBold().Font.FontSize = 14;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkGreen;
            row++;

            // Table Headers
            string[] owcHeaders = {
                "Sr.No", "Select OWC Model", "Per batch capacity (kg)",
                "No. of Batches", "Per Day Capacity (kg)", "Unit Consumed by Machine",
                "HP of Machine", "kW of Machine", "Area of Machine (Sq. Feet)",
                "Area of Machine (Sq. Mtr.)"
            };

            for (int i = 0; i < owcHeaders.Length; i++)
            {
                ws.Cell(row, i + 1).Value = owcHeaders[i];
                ws.Cell(row, i + 1).Style.Font.SetBold()
                  .Fill.SetBackgroundColor(XLColor.LightGray);
            }
            row++;

            // Actual OWC Data
            for (int i = 0; i < vm.OWCMachines.Count; i++)
            {
                var machine = vm.OWCMachines[i];
                ws.Cell(row + i, 1).Value = (XLCellValue)machine.SrNo;
                ws.Cell(row + i, 2).Value = (XLCellValue)machine.Model;
                ws.Cell(row + i, 3).Value = (XLCellValue)machine.BatchCapacity;
                ws.Cell(row + i, 4).Value = (XLCellValue)machine.BatchesPerDay;
                ws.Cell(row + i, 5).Value = (XLCellValue)machine.DailyCapacity;
                ws.Cell(row + i, 6).Value = (XLCellValue)machine.UnitsConsumed;
                ws.Cell(row + i, 7).Value = (XLCellValue)machine.HP;
                ws.Cell(row + i, 8).Value = (XLCellValue)machine.KW;
                ws.Cell(row + i, 9).Value = (XLCellValue)machine.AreaSqFt;
                ws.Cell(row + i, 10).Value = (XLCellValue)machine.AreaSqM;
            }

            row += vm.OWCMachines.Count;

            // Add borders for OWC table
            ws.Range(row - vm.OWCMachines.Count, 1, row - 1, owcHeaders.Length)
              .Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            ws.Range(row - vm.OWCMachines.Count, 1, row - 1, owcHeaders.Length)
              .Style.Border.InsideBorder = XLBorderStyleValues.Thin;

            row += 2;

            // Calculate totals
            double totalDailyCapacity = vm.OWCMachines.Sum(m => m.DailyCapacity);
            double totalHP = vm.OWCMachines.Sum(m => m.HP);
            double totalKW = vm.OWCMachines.Sum(m => m.KW);
            double totalAreaSqM = vm.OWCMachines.Sum(m => m.AreaSqM);

            // SYSTEM DETAILS
            row = AddExcelSection3Column(ws, row, "SYSTEM DETAILS (Quantity, Area & Power)", new (string, string, string)[]
            {
                ("Total biodegradable waste treated", totalDailyCapacity.ToString("F0"), "kg"),
                ("Total HP Required for Machine(s)", totalHP.ToString("F0"), "HP"),
                ("Electrical Power of Machine(s)", totalKW.ToString("F2"), "kW"),
                ("Total area required for selected machine(s)", totalAreaSqM.ToString("F0"), "Sq.Mtr."),
                ("Total area required for small truck & accessing", "25", "Sq.Mtr."),
                ("Total area required for big truck & accessing", "0", "Sq.Mtr."),
                ("Total Area Required for System", (totalAreaSqM + 25).ToString("F0"), "Sq.Mtr.")
            });

            // Note
            ws.Cell(row, 1).Value = "Note: Select total area for system considering area for machines, area for curing & area for truck with accessing area as per project requirements & quantity of waste to be treated.";
            ws.Range(row, 1, row, 6).Merge().Style.Font.Italic = true;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkRed;
            row += 2;
        }

        // =============================================================
        // 🔹 UPDATE RAIN WATER SECTION
        // =============================================================
        private static void UpdateRainWaterSection(IXLWorksheet ws, ref int row, PHEViewModel vm)
        {
            // SECTION HEADER
            ws.Cell(row, 1).Value = "3. RAIN WATER HARVESTING CALCULATION";
            ws.Range(row, 1, row, 6).Merge().Style.Font.SetBold().Font.FontSize = 16;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkBlue;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightGray;
            row++;

            row = AddExcelSection3Column(ws, row, "RAIN WATER STORAGE TANK CALCULATION", new (string, string, string)[]
            {
                ("Terrace Area", vm.TerraceArea.ToString("F0"), "Sq. Metre"),
                ("Considering Daily Avg. Rainfall", vm.AvgRainfall.ToString("F0"), "mm/day"),
                ("Runoff Coefficient", vm.RunoffCoefficient.ToString("F1"), ""),
                ("Rain Water Available from Terrace Area", vm.RainWaterAvailable.ToString("F2"), "Cu. Metre"),
                ("Considering 2days Water Storage", vm.RainWaterStorage.ToString("F2"), "Cu. Metre"),
                ("Hence Rain Water Tank Proposed", vm.ProposedTankSize.ToString("F0"), "Cu. Metre")
            });

            row += 2;
        }

        // =============================================================
        // 🔹 UPDATE WATER DEMAND SECTION
        // =============================================================
        private static void UpdateWaterDemandSection(IXLWorksheet ws, ref int row, PHEViewModel vm)
        {
            // SECTION HEADER
            ws.Cell(row, 1).Value = "4. WATER DEMAND CALCULATION";
            ws.Range(row, 1, row, 6).Merge().Style.Font.SetBold().Font.FontSize = 16;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkBlue;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightGray;
            row++;

            // Calculate A-Wing total
            double aWingTotal = vm.ADomestic + vm.AFlushing;
            double bWingTotal = vm.BDomestic + vm.BFlushing;
            double totalDomesticFlushing = vm.TotalDomestic + vm.TotalFlushing;

            // RESIDENTIAL WATER DEMAND
            row = AddExcelSection3Column(ws, row, "TOTAL WATER DEMAND FOR RESIDENTIAL WING", new (string, string, string)[]
            {
                ("A-WING", "", ""),
                ("Domestic", vm.ADomestic.ToString("F0"), "m³/day"),
                ("Flushing", vm.AFlushing.ToString("F0"), "m³/day"),
                ("Sub Total", aWingTotal.ToString("F0"), "m³/day"),
                ("B-WING", "", ""),
                ("Domestic", vm.BDomestic.ToString("F0"), "m³/day"),
                ("Flushing", vm.BFlushing.ToString("F0"), "m³/day"),
                ("Sub Total", bWingTotal.ToString("F0"), "m³/day"),
                ("TOTAL", "", ""),
                ("Domestic", vm.TotalDomestic.ToString("F0"), "m³/day"),
                ("Flushing", vm.TotalFlushing.ToString("F0"), "m³/day"),
                ("Irrigation/Landscaping", vm.Irrigation.ToString("F0"), "m³/day"),
                ("Swimming Pool", vm.SwimmingPool.ToString("F0"), "m³/day"),
                ("Capacity of STP (85%)", vm.STPCapacity.ToString("F0"), "m³/day"),
                ("Treated Water (90%)", vm.TreatedWater.ToString("F0"), "m³/day"),
                ("Total Water Demand (For A & B wing)", vm.TotalWaterDemand.ToString("F0"), "m³/day")
            });

            row += 2;

            // Calculate commercial totals
            double commercialTotal = vm.CommercialDomestic + vm.CommercialFlushing +
                                   vm.ParkingDomestic + vm.ParkingFlushing;

            // COMMERCIAL WATER DEMAND
            row = AddExcelSection3Column(ws, row, "WATER DEMAND FOR COMMERCIAL BUILDING", new (string, string, string)[]
            {
                ("TOTAL WATER DEMAND COMMERCIAL BUILDING", "", ""),
                ("Domestic", vm.CommercialDomestic.ToString("F1"), "m³/day"),
                ("Flushing", vm.CommercialFlushing.ToString("F1"), "m³/day"),
                ("For Public Parking Domestic", vm.ParkingDomestic.ToString("F1"), "m³/day"),
                ("For Public Parking Flushing", vm.ParkingFlushing.ToString("F1"), "m³/day"),
                ("Capacity of STP (85%)", vm.CommercialSTPCapacity.ToString("F0"), "m³/day"),
                ("Treated Water (90%)", vm.CommercialTreatedWater.ToString("F0"), "m³/day"),
                ("Total Water Demand (For Commercial Area)", vm.CommercialTotalDemand.ToString("F0"), "m³/day")
            });
        }

        // =============================================================
        // 🔹 HELPER METHODS FOR EXCEL SECTIONS
        // =============================================================

        // For 3-column sections (Parameter, Value, Unit/Remarks)
        private static int AddExcelSection3Column(IXLWorksheet ws, int startRow, string title, params (string, string, string)[] data)
        {
            int row = startRow;

            // Section Title
            ws.Cell(row, 1).Value = title;
            ws.Range(row, 1, row, 3).Merge();
            ws.Cell(row, 1).Style.Font.SetBold().Font.FontColor = XLColor.DarkBlue;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.AliceBlue;
            row += 2;

            // Header
            ws.Cell(row, 1).Value = "Parameter";
            ws.Cell(row, 2).Value = "Value";
            ws.Cell(row, 3).Value = "Unit/Remarks";
            ws.Range(row, 1, row, 3).Style.Font.Bold = true;
            ws.Range(row, 1, row, 3).Style.Fill.BackgroundColor = XLColor.LightGray;
            row++;

            // Data Rows
            foreach (var (key, value, unit) in data)
            {
                if (!string.IsNullOrEmpty(key))
                {
                    ws.Cell(row, 1).Value = key;
                    ws.Cell(row, 2).Value = value;
                    ws.Cell(row, 3).Value = unit;
                    row++;
                }
            }

            // Border formatting
            ws.Range(startRow, 1, row - 1, 3).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            ws.Range(startRow, 1, row - 1, 3).Style.Border.InsideBorder = XLBorderStyleValues.Thin;

            // Add gap before next section
            return row + 2;
        }

        // For 2-column sections (Parameter, Value)
        private static int AddExcelSection2Column(IXLWorksheet ws, int startRow, string title, params (string, string)[] data)
        {
            int row = startRow;

            // Section Title
            ws.Cell(row, 1).Value = title;
            ws.Range(row, 1, row, 2).Merge();
            ws.Cell(row, 1).Style.Font.SetBold().Font.FontColor = XLColor.DarkBlue;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            row += 2;

            // Header
            ws.Cell(row, 1).Value = "Parameter";
            ws.Cell(row, 2).Value = "Value";
            ws.Range(row, 1, row, 2).Style.Font.Bold = true;
            ws.Range(row, 1, row, 2).Style.Fill.BackgroundColor = XLColor.AliceBlue;
            row++;

            // Data Rows
            foreach (var (key, value) in data)
            {
                if (!string.IsNullOrEmpty(key) && !string.IsNullOrEmpty(value))
                {
                    ws.Cell(row, 1).Value = key;
                    ws.Cell(row, 2).Value = value;
                    row++;
                }
            }

            // Border formatting
            ws.Range(startRow, 1, row - 1, 2).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            ws.Range(startRow, 1, row - 1, 2).Style.Border.InsideBorder = XLBorderStyleValues.Thin;

            // Add gap before next section
            return row + 2;
        }

        // =============================================================
        // 🔹 HELPER METHOD FOR SAFE VALUE GETTING
        // =============================================================
        private static string GetSafeValue(Dictionary<string, string> dict, string key)
        {
            if (dict == null || !dict.ContainsKey(key))
                return "";

            var value = dict[key];
            return string.IsNullOrWhiteSpace(value) ? "" : value;
        }

        // =============================================================
        // 🔹 UPDATE FIRE FIGHTING WORKSHEET WITH LIVE DATA
        // =============================================================
        private static void UpdateFireFightingWorksheet(
            IXLWorksheet ws,
            Dictionary<string, string> pumpData,
            Dictionary<string, string> flowData,
            List<Views.FireFighting.PumpData> pumpSchedule,
            List<Views.FireFighting.FlowResult> flowResults)
        {
            ws.Clear();
            int row = 1;

            // Main Title
            ws.Cell(row, 1).Value = "FIRE FIGHTING CALCULATIONS";
            ws.Range(row, 1, row, 8).Merge().Style.Font.SetBold().Font.FontSize = 18;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightBlue;
            row += 3;

            // ========== TABLE 1: FIRE PUMP CALCULATIONS ==========
            BuildFirePumpTable(ws, ref row, pumpData, pumpSchedule, false);

            // ========== TABLE 2: FLOW CALCULATIONS ==========
            BuildFlowCalculationsTable(ws, ref row, flowData, flowResults, false);
        }

        // =============================================================
        // 🔹 UPDATE SPECIFIC SHEET WITH DATA (For other modules)
        // =============================================================
        public static void UpdateSheet(string sheetName, Dictionary<string, string> data)
        {
            try
            {
                if (!File.Exists(ExcelPath))
                    CreateExcelTemplate();

                using (var wb = new XLWorkbook(ExcelPath))
                {
                    var ws = wb.Worksheets.Contains(sheetName)
                        ? wb.Worksheet(sheetName)
                        : wb.Worksheets.Add(sheetName);

                    ws.Clear();

                    // Title
                    ws.Cell(1, 1).Value = $"{sheetName} RESULTS";
                    ws.Range(1, 1, 1, 4).Merge().Style.Font.SetBold().Font.FontSize = 16;
                    ws.Cell(1, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    ws.Cell(1, 1).Style.Fill.BackgroundColor = XLColor.LightGray;

                    int row = 3;

                    if (sheetName == "CCTV")
                    {
                        row = AddCCTVData(ws, row, data);
                    }
                    else
                    {
                        row = AddGenericData(ws, row, $"{sheetName} DATA", data);
                    }

                    ws.Columns().AdjustToContents();
                    wb.Save();
                }
            }
            catch (Exception ex)
            {
                System.Windows.MessageBox.Show(
                    $"❌ Error updating {sheetName} sheet:\n{ex.Message}",
                    "Export Error", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Error
                );
            }
        }

        // =============================================================
        // SHEET  CCTV
        // =============================================================
        private static void BuildCctvSheet(IXLWorksheet ws)
        {
            int row = 1;
            ws.Cell(row, 1).Value = "CCTV STORAGE, UPS & BATTERY CALCULATIONS";
            ws.Range(row, 1, row, 5).Merge().Style.Font.SetBold().Font.FontSize = 18;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightGray;
            row += 2;

            row = AddSection(ws, row, "STORAGE CALCULATION", new string[,]
            {
                {"Bit Rate (Kbps)", "2048", ""}, {"Quantity", "113", ""}, {"Per Camera Mbps", "2", ""},
                {"Single Cam TB", "0.63", ""}, {"Total Bandwidth (Mbps)", "", "226"},
                {"Total Bandwidth + 10%", "", "248.6"}, {"Total Storage (TB)", "", "71.19"},
                {"HDD Required (10TB each)", "", "7.12"}
            });

            row = AddSection(ws, row, "UPS SIZING CALCULATION", new string[,]
            {
                {"CCTV Qty", "253", ""}, {"CCTV Unit Load (W)", "6", ""}, {"NVR Qty", "5", ""},
                {"NVR Unit Load (W)", "40", ""}, {"Power Factor", "0.8", ""}, {"Load Factor", "0.8", ""},
                {"Total Load (KW)", "", "1.63"}, {"UPS Rating (KVA)", "", "3"}
            });

            AddSection(ws, row, "BATTERY SIZING CALCULATION", new string[,]
            {
                {"Load (KVA)", "0.5", ""}, {"Battery Input Voltage (V)", "12", ""}, {"Power Factor", "0.8", ""},
                {"Backup Time (Hours)", "1", ""}, {"Efficiency", "0.9", ""}, {"Discharge Factor", "0.2", ""},
                {"No of Batteries", "1", ""}, {"Required Capacity (AH)", "", "185.19"}
            });
        }


        // =============================================================
        // 🔹 UPDATE CCTV SHEET WITH DATA
        // =============================================================
        public static void UpdateCctvSheet(Dictionary<string, string> data)
        {
            try
            {
                if (!File.Exists(ExcelPath))
                    CreateExcelTemplate();

                using (var wb = new XLWorkbook(ExcelPath))
                {
                    var ws = wb.Worksheets.Contains("CCTV")
                        ? wb.Worksheet("CCTV")
                        : wb.Worksheets.Add("CCTV");

                    UpdateCCTVWorksheet(ws, data);
                    wb.Save();
                }
            }
            catch (Exception ex)
            {
                System.Windows.MessageBox.Show(
                    $"❌ Error saving CCTV data:\n{ex.Message}",
                    "Save Error", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Error
                );
            }
        }

        // =============================================================
        // 🔹 UPDATE CCTV WORKSHEET WITH LIVE DATA
        // =============================================================
        private static void UpdateCCTVWorksheet(IXLWorksheet ws, Dictionary<string, string> data)
        {
            ws.Clear();
            int row = 1;

            // Main Title
            ws.Cell(row, 1).Value = "CCTV STORAGE, UPS & BATTERY CALCULATIONS";
            ws.Range(row, 1, row, 5).Merge().Style.Font.SetBold().Font.FontSize = 18;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightGray;
            ws.Cell(row, 2).Value = $"Generated: {DateTime.Now:yyyy-MM-dd HH:mm:ss}";
            row += 2;

            // 1️⃣ STORAGE SECTION
            row = AddExcelSection2Column(ws, row, "1. STORAGE CALCULATION", new (string, string)[]
            {
        ("Bit Rate (Kbps)", GetSafeValue(data, "BitRate")),
        ("Camera Quantity", GetSafeValue(data, "Quantity")),
        ("Storage per Camera (Mbps)", GetSafeValue(data, "PerCamera")),
        ("Single Camera Storage (TB)", GetSafeValue(data, "SingleCamTB")),
        ("Total Bandwidth (Mbps)", GetSafeValue(data, "TotalBandwidth")),
        ("Total Bandwidth (with 10% buffer)", GetSafeValue(data, "WithBuffer")),
        ("Total Storage Required (TB)", GetSafeValue(data, "TotalStorage")),
        ("HDD Units Required (10TB each)", GetSafeValue(data, "HDD"))
            });

            row += 2;

            // 2️⃣ UPS SECTION
            row = AddExcelSection2Column(ws, row, "2. UPS SIZING CALCULATION", new (string, string)[]
            {
        ("CCTV Quantity", GetSafeValue(data, "CCTVQty")),
        ("CCTV Unit Load (W)", GetSafeValue(data, "CCTVUnit")),
        ("NVR Quantity", GetSafeValue(data, "NVRQty")),
        ("NVR Unit Load (W)", GetSafeValue(data, "NVRUnit")),
        ("Power Factor", GetSafeValue(data, "PowerFactor")),
        ("Load Factor", GetSafeValue(data, "LoadFactor")),
        ("Total Connected Load (KW)", GetSafeValue(data, "TotalLoad")),
        ("Effective Load (KW)", GetSafeValue(data, "EffectiveLoad")),
        ("Recommended UPS Capacity (KVA)", GetSafeValue(data, "UPSResult"))
            });

            row += 2;

            // 3️⃣ BATTERY SECTION
            row = AddExcelSection2Column(ws, row, "3. BATTERY SIZING CALCULATION", new (string, string)[]
            {
        ("Total Load (UPS KVA)", GetSafeValue(data, "LoadKVA")),
        ("Voltage (V)", GetSafeValue(data, "BatteryVolt")),
        ("Power Factor", GetSafeValue(data, "BatteryPF")),
        ("Number of Batteries", GetSafeValue(data, "BatteryCount")),
        ("Backup Hours", GetSafeValue(data, "BackupHours")),
        ("Efficiency", GetSafeValue(data, "Efficiency")),
        ("Discharge Factor", GetSafeValue(data, "Discharge")),
        ("Battery Current (A)", GetSafeValue(data, "BatteryCurrent")),
        ("Required Battery Capacity (AH)", GetSafeValue(data, "BatteryResult")),
        ("Note", GetSafeValue(data, "BatteryNote"))
            });

            // Auto-fit columns
            ws.Columns().AdjustToContents();
        }




        // =============================================================
        // 🔹 SHEETE Electrical
        // =============================================================
        private static void BuildElectricalSheet(IXLWorksheet ws)
        {
            int row = 1;
            ws.Cell(row, 1).Value = "ELECTRICAL LOAD SUMMARY";
            ws.Range(row, 1, row, 5).Merge().Style.Font.SetBold().Font.FontSize = 18;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightGray;
            row += 2;

            AddSection(ws, row, "EQUIPMENT LOAD DETAILS", new string[,]
            {
                {"Lighting Load (KW)", "15", ""}, {"Power Socket Load (KW)", "10", ""},
                {"AC Load (KW)", "25", ""}, {"Others (KW)", "5", ""},
                {"Total Load (KW)", "", "55"}, {"Diversity Factor", "0.8", ""},
                {"Demand Load (KW)", "", "44"}
            });
        }

        // Add this method to your ExcelTemplateBuilder class
        public static void UpdateElectricalSheet(Dictionary<string, string> data)
        {
            try
            {
                if (!File.Exists(ExcelPath))
                    CreateExcelTemplate();

                using (var wb = new XLWorkbook(ExcelPath))
                {
                    var ws = wb.Worksheets.Contains("Electrical")
                        ? wb.Worksheet("Electrical")
                        : wb.Worksheets.Add("Electrical");

                    UpdateElectricalWorksheet(ws, data);
                    wb.Save();
                }
            }
            catch (Exception ex)
            {
                System.Windows.MessageBox.Show(
                    $"❌ Error saving Electrical data:\n{ex.Message}",
                    "Save Error", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Error
                );
            }
        }

        // Add this method to your ExcelTemplateBuilder class
        private static void UpdateElectricalWorksheet(IXLWorksheet ws, Dictionary<string, string> data)
        {
            ws.Clear();
            int row = 1;

            // Main Title
            ws.Cell(row, 1).Value = "ELECTRICAL CALCULATIONS";
            ws.Range(row, 1, row, 5).Merge().Style.Font.SetBold().Font.FontSize = 18;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightGray;
            ws.Cell(row + 1, 1).Value = $"Generated: {DateTime.Now:yyyy-MM-dd HH:mm:ss}";
            ws.Range(row + 1, 1, row + 1, 5).Merge();
            row += 3;

            // 1️⃣ PHASE CALCULATIONS SECTION
            row = AddExcelSection2Column(ws, row, "1. PHASE CALCULATIONS", new (string, string)[]
            {
        ("Single Phase Current", GetSafeValue(data, "SinglePhase_Result")),
        ("Single Phase Power", GetSafeValue(data, "SinglePhase_KW")),
        ("Single Phase PF", GetSafeValue(data, "SinglePhase_PF")),
        ("Single Phase Voltage", GetSafeValue(data, "SinglePhase_Voltage")),
        ("Three Phase Current", GetSafeValue(data, "ThreePhase_Result")),
        ("Three Phase Power", GetSafeValue(data, "ThreePhase_KW")),
        ("Three Phase PF", GetSafeValue(data, "ThreePhase_PF")),
        ("Three Phase Voltage", GetSafeValue(data, "ThreePhase_Voltage"))
            });

            row += 2;

            // 2️⃣ CABLE CALCULATIONS SECTION
            row = AddExcelSection2Column(ws, row, "2. CABLE CALCULATIONS", new (string, string)[]
            {
        ("Cable Size", GetSafeValue(data, "CableSize")),
        ("Cable Current", GetSafeValue(data, "Cable_Current")),
        ("Cable Voltage", GetSafeValue(data, "Cable_Voltage")),
        ("Cable Length", GetSafeValue(data, "Cable_Length")),
        ("Voltage Drop", GetSafeValue(data, "Cable_VoltageDrop")),
        ("Voltage Drop %", GetSafeValue(data, "Cable_VoltageDropPercent")),
        ("Compliance", GetSafeValue(data, "Cable_Compliance")),
        ("Voltage Drop (Detailed)", GetSafeValue(data, "VoltageDrop_Actual")),
        ("Voltage Drop % (Detailed)", GetSafeValue(data, "VoltageDrop_Percent")),
        ("Voltage Drop Status", GetSafeValue(data, "VoltageDrop_Status")),
        ("IEC Compliance", GetSafeValue(data, "VoltageDrop_Compliance"))
            });

            row += 2;

            // 3️⃣ EARTHING CALCULATIONS SECTION
            row = AddExcelSection2Column(ws, row, "3. EARTHING CALCULATIONS", new (string, string)[]
            {
        ("Earthing Size", GetSafeValue(data, "Earthing_Size")),
        ("Fault Current", GetSafeValue(data, "Earthing_FaultCurrent")),
        ("Fluctuation Time", GetSafeValue(data, "Earthing_Time")),
        ("Material", GetSafeValue(data, "Earthing_Material")),
        ("K Value", GetSafeValue(data, "Earthing_KValue")),
        ("Nearest GI Strip", GetSafeValue(data, "Earthing_NearestStrip")),
        ("Compliance", GetSafeValue(data, "Earthing_Compliance"))
            });

            row += 2;

            // 4️⃣ LOAD CALCULATIONS SECTION
            row = AddExcelSection2Column(ws, row, "4. LOAD CALCULATIONS", new (string, string)[]
            {
        ("Flat Load (Connected)", GetSafeValue(data, "FlatLoad_Connected")),
        ("Flat Load (Demand)", GetSafeValue(data, "FlatLoad_Demand")),
        ("Shop Load (Connected)", GetSafeValue(data, "ShopLoad_Connected")),
        ("Shop Load (Demand)", GetSafeValue(data, "ShopLoad_Demand")),
        ("Common Load (Connected)", GetSafeValue(data, "CommonLoad_Connected")),
        ("Common Load (Demand)", GetSafeValue(data, "CommonLoad_Demand")),
        ("Grand Total", GetSafeValue(data, "GrandTotal"))
            });

            // Auto-fit columns
            ws.Columns().AdjustToContents();
        }

        // =============================================================
        // 🔹 SHEETE HVAC
        // =============================================================
        private static void BuildHvacSheet(IXLWorksheet ws)
        {
            int row = 1;

            // Main Title
            ws.Cell(row, 1).Value = "HVAC CALCULATIONS";
            ws.Range(row, 1, row, 5).Merge().Style.Font.SetBold().Font.FontSize = 18;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightGray;
            row += 3;

            // ========== PUMP CALCULATIONS SECTION ==========
            ws.Cell(row, 1).Value = "PUMP CALCULATIONS";
            ws.Range(row, 1, row, 3).Merge().Style.Font.SetBold().Font.FontSize = 16;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkBlue;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightGray;
            row++;

            // Pump Data
            var pumpData = new (string, string)[]
            {
        ("Flow Rate (LPM)", "2400"),
        ("Head (m)", "100"),
        ("Efficiency (%)", "75"),
        ("Working Pumps", "2"),
        ("Standby Pumps", "1"),
        ("Power per Pump (KW)", "52.36"),
        ("Power per Pump (HP)", "70.22"),
        ("Total Power (KW)", "104.72"),
        ("Total Pumps", "3"),
        ("Running Load (KW)", "73.30"),
        ("Starting Load (KW)", "128.28")
            };

            foreach (var (key, value) in pumpData)
            {
                ws.Cell(row, 1).Value = key;
                ws.Cell(row, 2).Value = value;
                row++;
            }

            row += 2;

            // ========== COOLING LOAD SECTION ==========
            ws.Cell(row, 1).Value = "COOLING LOAD CALCULATIONS";
            ws.Range(row, 1, row, 3).Merge().Style.Font.SetBold().Font.FontSize = 16;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkBlue;
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightGray;
            row++;

            // Cooling Data
            var coolingData = new (string, string)[]
            {
        ("Area (m²)", "100"),
        ("Cooling Factor (W/m²)", "150"),
        ("Cooling Load (Watts)", "15000"),
        ("Cooling Load (KW)", "15"),
        ("TR Required", "4.27")
            };

            foreach (var (key, value) in coolingData)
            {
                ws.Cell(row, 1).Value = key;
                ws.Cell(row, 2).Value = value;
                row++;
            }

            // Add borders
            ws.Range(4, 1, row - 1, 2).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            ws.Range(4, 1, row - 1, 2).Style.Border.InsideBorder = XLBorderStyleValues.Thin;

            ws.Columns().AdjustToContents();
        }


        // =============================================================
        // 🔹 HELPER METHODS
        // =============================================================
        private static int AddCCTVData(IXLWorksheet ws, int row, Dictionary<string, string> data)
        {
            // 1️⃣ STORAGE TABLE
            row = AddExcelSection2Column(ws, row, "STORAGE CALCULATION", new (string, string)[]
            {
                ("BitRate (Kbps)", data.GetValueOrDefault("BitRate", "")),
                ("Quantity", data.GetValueOrDefault("Quantity", "")),
                ("Per Camera Mbps", data.GetValueOrDefault("PerCamera", "")),
                ("Single Cam TB", data.GetValueOrDefault("SingleCamTB", "")),
                ("Total Bandwidth (Mbps)", data.GetValueOrDefault("TotalBandwidth", "")),
                ("With Buffer (Mbps)", data.GetValueOrDefault("WithBuffer", "")),
                ("Total Storage (TB)", data.GetValueOrDefault("TotalStorage", "")),
                ("HDD Required (10TB)", data.GetValueOrDefault("HDD", ""))
            });

            // 2️⃣ UPS TABLE
            row = AddExcelSection2Column(ws, row, "UPS SIZING CALCULATION", new (string, string)[]
            {
                ("CCTV Qty", data.GetValueOrDefault("CCTVQty", "")),
                ("CCTV Unit Load (W)", data.GetValueOrDefault("CCTVUnit", "")),
                ("NVR Qty", data.GetValueOrDefault("NVRQty", "")),
                ("NVR Unit Load (W)", data.GetValueOrDefault("NVRUnit", "")),
                ("Power Factor", data.GetValueOrDefault("PowerFactor", "")),
                ("Load Factor", data.GetValueOrDefault("LoadFactor", "")),
                ("UPS Result", data.GetValueOrDefault("UPSResult", ""))
            });

            // 3️⃣ BATTERY TABLE
            row = AddExcelSection2Column(ws, row, "BATTERY SIZING CALCULATION", new (string, string)[]
            {
                ("Load (KVA)", data.GetValueOrDefault("LoadKVA", "")),
                ("Battery Voltage (V)", data.GetValueOrDefault("BatteryVolt", "")),
                ("Power Factor (PF)", data.GetValueOrDefault("BatteryPF", "")),
                ("Backup Time (Hours)", data.GetValueOrDefault("BackupHours", "")),
                ("Efficiency", data.GetValueOrDefault("Efficiency", "")),
                ("Discharge Factor", data.GetValueOrDefault("Discharge", "")),
                ("No. of Batteries", data.GetValueOrDefault("BatteryCount", "")),
                ("Battery Current (A)", data.GetValueOrDefault("BatteryCurrent", "")),
                ("Required Capacity (AH)", data.GetValueOrDefault("BatteryResult", "")),
                ("Note", data.GetValueOrDefault("BatteryNote", ""))
            });

            return row;
        }

        private static int AddGenericData(IXLWorksheet ws, int row, string title, Dictionary<string, string> data)
        {
            return AddExcelSection2Column(ws, row, title, data.Select(kvp => (kvp.Key, kvp.Value)).ToArray());
        }

        private static int AddSection(IXLWorksheet ws, int startRow, string title, string[,] data)
        {
            int row = startRow;
            ws.Cell(row, 1).Value = title;
            ws.Cell(row, 1).Style.Font.Bold = true;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkBlue;
            row++;

            ws.Cell(row, 1).Value = "Parameter";
            ws.Cell(row, 2).Value = "Input";
            ws.Cell(row, 3).Value = "Result";
            ws.Range(row, 1, row, 3).Style.Font.Bold = true;
            row++;

            for (int i = 0; i < data.GetLength(0); i++)
                for (int j = 0; j < 3; j++)
                    ws.Cell(row + i, j + 1).Value = data[i, j];

            ws.Range(startRow, 1, row + data.GetLength(0), 3)
                .Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            ws.Range(startRow, 1, row + data.GetLength(0), 3)
                .Style.Border.InsideBorder = XLBorderStyleValues.Thin;
            ws.Columns().AdjustToContents();
            ws.RangeUsed().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.RangeUsed().Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            ws.RangeUsed().Style.Font.FontSize = 11;

            return row + data.GetLength(0) + 2;
        }
    }
}