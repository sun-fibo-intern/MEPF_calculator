using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using ClosedXML.Excel;
using MAK_MEPF_Calculator.Helpers;

namespace MAK_MEPF_Calculator.Views
{
    public partial class HvacCalculation : Window
    {
        private readonly string ExcelPath;
        private bool _isAutoSave = false;

        public HvacCalculation()
        {
            InitializeComponent();
            ExcelPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "MAK_MEPF_Calculator.xlsx");
            EnsureExcelSheet();
            Loaded += Window_Loaded;
        }

        private void Window_Loaded(object sender, RoutedEventArgs e)
        {
            // Perform initial calculations
            CalculatePump();
            CalculateCooling();

            // Wire up auto-save events
            WireUpTextChangedEvents();
        }

        private void WireUpTextChangedEvents()
        {
            // Wire up text boxes for auto-save
            var textBoxes = new[]
            {
                txtFlowRate, txtHead, txtEfficiency, txtWorkingPumps, txtStandbyPumps,
                txtArea, txtFactor, txtPeopleCount, txtLightingLoad, txtEquipmentLoad,
                txtOccupancyFactor, txtDiversityFactor
            };

            foreach (var textBox in textBoxes)
            {
                textBox.TextChanged += (s, e) =>
                {
                    if (!_isAutoSave)
                    {
                        SaveToExcelDelayed();
                    }
                };
            }
        }

        private void SaveToExcelDelayed()
        {
            var timer = new System.Windows.Threading.DispatcherTimer
            {
                Interval = TimeSpan.FromMilliseconds(1000) // 1 second delay
            };

            timer.Tick += (s, args) =>
            {
                timer.Stop();

                // Mark this as auto-save (no message box, no Excel open)
                _isAutoSave = true;

                try
                {
                    // Perform calculations first
                    CalculatePump();
                    CalculateCooling();
                    CalculateDetailed();

                    // Save to Excel
                    SaveToExcel();
                }
                catch
                {
                    // Silent fail for auto-save
                }

                // Reset flag after save
                _isAutoSave = false;
            };

            timer.Start();
        }

        private void EnsureExcelSheet()
        {
            try
            {
                if (!File.Exists(ExcelPath))
                {
                    ExcelTemplateBuilder.CreateExcelTemplate();
                }
                else
                {
                    // Ensure HVAC sheet exists
                    using var wb = new XLWorkbook(ExcelPath);
                    if (!wb.Worksheets.Any(ws => ws.Name == "HVAC"))
                    {
                        ExcelTemplateBuilder.CreateExcelTemplate();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error setting up Excel: {ex.Message}", "Excel Error");
            }
        }

        private void CalculateAll_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                CalculatePump();
                CalculateCooling();
                CalculateDetailed();

                // Show ONLY the message box, don't open Excel
                MessageBox.Show(
                    "✅ All HVAC calculations are completed.",
                    "Success",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information
                );
            }
            catch (Exception ex)
            {
                MessageBox.Show($"⚠ Error: {ex.Message}", "Calculation Error");
            }
        }

        private void CalculatePump_Click(object sender, RoutedEventArgs e)
        {
            CalculatePump();
        }

        private void CalculatePump()
        {
            try
            {
                double flowRate = double.Parse(txtFlowRate.Text);
                double head = double.Parse(txtHead.Text);
                double efficiency = double.Parse(txtEfficiency.Text) / 100.0; // Convert % to decimal
                double workingPumps = double.Parse(txtWorkingPumps.Text);
                double standbyPumps = double.Parse(txtStandbyPumps.Text);

                // Formula: Power (kW) = (FlowRate(lpm) × Head × 0.0981) / (60 × η)
                double powerKW = (flowRate * head * 0.0981) / (60 * efficiency);
                double powerHP = powerKW * 1.341;
                double totalKW = powerKW * workingPumps;
                double totalPumps = workingPumps + standbyPumps;

                // Calculate loads
                double runningLoad = totalKW * 0.7; // Assuming 70% running load
                double startingLoad = runningLoad * 1.75; // Starting load is 1.75x running load

                // Update UI
                txtPowerKW.Text = $"{powerKW:F2}";
                txtPowerHP.Text = $"{powerHP:F2}";
                txtTotalKW.Text = $"{totalKW:F2}";
                txtTotalPumps.Text = $"{totalPumps}";
                txtRunningLoad.Text = $"{runningLoad:F2}";
                txtStartingLoad.Text = $"{startingLoad:F2}";

                // Update summary
                txtPumpConfigResult.Text = $"{workingPumps}W + {standbyPumps}S";
                txtTotalLoadResult.Text = $"{totalKW:F2}";
                txtStartingLoadResult.Text = $"{startingLoad:F2}";
            }
            catch (Exception ex)
            {
                // Don't show error on initial load
                if (!string.IsNullOrWhiteSpace(txtFlowRate.Text))
                {
                    MessageBox.Show("Please enter valid numeric inputs for pump calculations.\n" + ex.Message,
                        "Input Error", MessageBoxButton.OK, MessageBoxImage.Warning);
                }
            }
        }

        private void CalculateCooling_Click(object sender, RoutedEventArgs e)
        {
            CalculateCooling();
        }

        private void CalculateCooling()
        {
            try
            {
                double area = double.Parse(txtArea.Text);
                double factor = double.Parse(txtFactor.Text);

                // Calculate cooling load
                double loadWatts = area * factor;
                double loadKW = loadWatts / 1000;
                double trRequired = loadKW / 3.517; // 1 TR = 3.517 KW

                // Update UI
                txtCoolingResult.Text = $"{loadWatts:F2}";
                txtCoolingKW.Text = $"{loadKW:F2}";
                txtTRRequired.Text = $"{trRequired:F2}";
            }
            catch (Exception ex)
            {
                // Don't show error on initial load
                if (!string.IsNullOrWhiteSpace(txtArea.Text))
                {
                    MessageBox.Show("Please enter valid numbers for cooling calculation.\n" + ex.Message,
                        "Input Error", MessageBoxButton.OK, MessageBoxImage.Warning);
                }
            }
        }

        private void CalculateDetailed_Click(object sender, RoutedEventArgs e)
        {
            CalculateDetailed();
        }

        private void CalculateDetailed()
        {
            try
            {
                double area = double.Parse(txtArea.Text);
                double peopleCount = double.Parse(txtPeopleCount.Text);
                double lightingLoad = double.Parse(txtLightingLoad.Text);
                double equipmentLoad = double.Parse(txtEquipmentLoad.Text);
                double occupancyFactor = double.Parse(txtOccupancyFactor.Text);
                double diversityFactor = double.Parse(txtDiversityFactor.Text);
                double factor = double.Parse(txtFactor.Text);

                // Calculate individual loads
                double areaLoad = area * factor;
                double peopleLoad = peopleCount * 100; // 100W per person (sensible + latent)
                double lightingLoadTotal = area * lightingLoad;
                double equipmentLoadTotal = area * equipmentLoad;

                // Apply factors
                double sensibleLoad = (areaLoad + lightingLoadTotal + equipmentLoadTotal * 0.7) * occupancyFactor;
                double latentLoad = (peopleLoad * 0.3 + equipmentLoadTotal * 0.3) * diversityFactor;
                double totalLoad = (sensibleLoad + latentLoad) / 1000; // Convert to KW
                double totalTR = totalLoad / 3.517;

                // Calculate equipment sizes
                double chillerSize = Math.Ceiling(totalTR); // Round up to nearest integer
                double ahuCount = Math.Ceiling(totalTR / 10); // 1 AHU per 10 TR
                double chilledWaterFlow = totalTR * 2.4; // 2.4 l/s per TR
                double condenserWaterFlow = totalTR * 3.0; // 3.0 l/s per TR

                // Update UI
                txtSensibleLoadResult.Text = $"{sensibleLoad / 1000:F2}";
                txtLatentLoadResult.Text = $"{latentLoad / 1000:F2}";
                txtTotalTRResult.Text = $"{totalTR:F2}";
                txtChillerSize.Text = $"{chillerSize:F0} TR";
                txtAHUCount.Text = $"{ahuCount:F0} Nos";
                txtChilledWaterFlow.Text = $"{chilledWaterFlow:F2} l/s";
                txtCondenserWaterFlow.Text = $"{condenserWaterFlow:F2} l/s";
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error in detailed calculation: {ex.Message}", "Calculation Error");
            }
        }

        private void SaveToExcel()
        {
            try
            {
                // Prepare pump data
                var pumpData = new Dictionary<string, string>
                {
                    { "Flow Rate (LPM)", txtFlowRate.Text },
                    { "Head (m)", txtHead.Text },
                    { "Efficiency (%)", txtEfficiency.Text },
                    { "Working Pumps", txtWorkingPumps.Text },
                    { "Standby Pumps", txtStandbyPumps.Text },
                    { "Power per Pump (KW)", txtPowerKW.Text },
                    { "Power per Pump (HP)", txtPowerHP.Text },
                    { "Total Power (KW)", txtTotalKW.Text },
                    { "Total Pumps", txtTotalPumps.Text },
                    { "Running Load (KW)", txtRunningLoad.Text },
                    { "Starting Load (KW)", txtStartingLoad.Text },
                    { "Pump Configuration", txtPumpConfigResult.Text },
                    { "Total Load (KW)", txtTotalLoadResult.Text },
                    { "Starting Load (KW) Summary", txtStartingLoadResult.Text }
                };

                // Prepare cooling data
                var coolingData = new Dictionary<string, string>
                {
                    { "Area (m²)", txtArea.Text },
                    { "Cooling Factor (W/m²)", txtFactor.Text },
                    { "Cooling Load (Watts)", txtCoolingResult.Text },
                    { "Cooling Load (KW)", txtCoolingKW.Text },
                    { "TR Required", txtTRRequired.Text }
                };

                // Prepare detailed cooling data
                var detailedData = new Dictionary<string, string>
                {
                    { "People Count", txtPeopleCount.Text },
                    { "Lighting Load (W/m²)", txtLightingLoad.Text },
                    { "Equipment Load (W/m²)", txtEquipmentLoad.Text },
                    { "Occupancy Factor", txtOccupancyFactor.Text },
                    { "Diversity Factor", txtDiversityFactor.Text },
                    { "Sensible Load (KW)", txtSensibleLoadResult.Text },
                    { "Latent Load (KW)", txtLatentLoadResult.Text },
                    { "Total TR", txtTotalTRResult.Text },
                    { "Chiller Size", txtChillerSize.Text },
                    { "AHU Count", txtAHUCount.Text },
                    { "Chilled Water Flow", txtChilledWaterFlow.Text },
                    { "Condenser Water Flow", txtCondenserWaterFlow.Text }
                };

                // Combine all datasets with your original format
                var allData = new Dictionary<string, string>();

                // Add section headers with your exact format
                allData["=== PUMP CALCULATIONS ==="] = "";
                foreach (var item in pumpData)
                    allData[item.Key] = item.Value;

                allData[""] = "";
                allData["=== BASIC COOLING LOAD ==="] = "";
                foreach (var item in coolingData)
                    allData[item.Key] = item.Value;

                allData[""] = "";
                allData["=== DETAILED COOLING LOAD ==="] = "";
                foreach (var item in detailedData)
                    allData[item.Key] = item.Value;

                // Save to Excel with your original formatting
                SaveToExcelWithOriginalFormat(allData);
            }
            catch (IOException)
            {
                if (!_isAutoSave)
                {
                    MessageBox.Show("⚠ Please close Excel file before saving.", "File Locked");
                }
            }
            catch (Exception ex)
            {
                if (!_isAutoSave)
                {
                    MessageBox.Show($"Error saving to Excel: {ex.Message}", "Save Error");
                }
            }
        }

        private void SaveToExcelWithOriginalFormat(Dictionary<string, string> allData)
        {
            try
            {
                XLWorkbook workbook;

                // Load existing workbook or create new one
                if (File.Exists(ExcelPath))
                {
                    workbook = new XLWorkbook(ExcelPath);
                }
                else
                {
                    workbook = new XLWorkbook();
                }

                // Check if HVAC sheet exists, if not create it
                IXLWorksheet worksheet;
                if (workbook.Worksheets.Contains("HVAC"))
                {
                    worksheet = workbook.Worksheet("HVAC");
                    worksheet.Clear(); // Clear existing content
                }
                else
                {
                    worksheet = workbook.Worksheets.Add("HVAC");
                }

                int row = 1;

                // Add title
                var titleCell = worksheet.Cell(row, 1);
                titleCell.Value = "HVAC CALCULATION RESULTS";
                titleCell.Style.Font.Bold = true;
                titleCell.Style.Font.FontSize = 14;
                titleCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                worksheet.Range(row, 1, row, 2).Merge();
                row += 2;

                // Add timestamp
                worksheet.Cell(row, 1).Value = "Generated on:";
                worksheet.Cell(row, 2).Value = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                row += 2;

                // Write all data with your original format
                foreach (var item in allData)
                {
                    // Handle section headers
                    if (item.Key.StartsWith("==="))
                    {
                        var headerCell = worksheet.Cell(row, 1);
                        headerCell.Value = item.Key;
                        headerCell.Style.Font.Bold = true;
                        headerCell.Style.Font.FontColor = XLColor.DarkBlue;
                        row++;
                    }
                    // Handle blank lines
                    else if (string.IsNullOrEmpty(item.Key))
                    {
                        row++;
                    }
                    // Handle regular data
                    else
                    {
                        worksheet.Cell(row, 1).Value = item.Key;
                        worksheet.Cell(row, 2).Value = item.Value;
                        row++;
                    }
                }

                // Format columns
                worksheet.Column(1).Width = 35;
                worksheet.Column(2).Width = 30;

                // Add borders to data
                int dataStartRow = 5;
                int dataEndRow = row - 1;

                if (dataEndRow > dataStartRow)
                {
                    var dataRange = worksheet.Range(dataStartRow, 1, dataEndRow, 2);
                    dataRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                    dataRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
                }

                // Auto-fit rows for better visibility
                worksheet.Rows().AdjustToContents();

                // Save the workbook
                workbook.SaveAs(ExcelPath);

                // Only show success message for manual saves (not auto-save)
                if (!_isAutoSave)
                {
                    MessageBox.Show("✅ Data successfully saved to Excel!", "Success",
                                  MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
            catch (Exception ex)
            {
                if (!_isAutoSave)
                {
                    throw new Exception($"Error saving Excel file: {ex.Message}", ex);
                }
            }
        }

        private void ExportToExcel_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                // Perform calculations first
                CalculatePump();
                CalculateCooling();
                CalculateDetailed();

                // Save to Excel
                SaveToExcel();

                // ✅ Show message & open Excel ONLY for manual click (not auto-save)
                if (!_isAutoSave)
                {
                    MessageBox.Show(
                        "✅ All calculations are done.\nExcel will open now.",
                        "Export Successful",
                        MessageBoxButton.OK,
                        MessageBoxImage.Information
                    );

                    // Open Excel file
                    System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                    {
                        FileName = ExcelPath,
                        UseShellExecute = true
                    });
                }
            }
            catch (Exception ex)
            {
                if (!_isAutoSave)
                {
                    MessageBox.Show($"⚠ Error saving to Excel: {ex.Message}", "Export Error");
                }
            }
        }

        private void Back_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                // Show main window
                var mainWindow = Application.Current.Windows.OfType<MainWindow>().FirstOrDefault();

                if (mainWindow == null)
                {
                    mainWindow = new MainWindow();
                    mainWindow.Show();
                }
                else
                {
                    mainWindow.Show();
                    mainWindow.Focus();
                }

                // Close current window
                this.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error returning to main window: {ex.Message}", "Navigation Error");
            }
        }
    }
}