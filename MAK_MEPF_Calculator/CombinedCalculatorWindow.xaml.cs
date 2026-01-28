using System;
using System.IO;
using System.Windows;
using System.Collections.Generic;
using ClosedXML.Excel;
using MAK_MEPF_Calculator.Helpers;

namespace MAK_MEPF_Calculator.Views
{
    public partial class CombinedCalculatorWindow : Window
    {
        // Store calculation results
        private StorageCalculationResult storageResults;
        private UPSCalculationResult upsResults;
        private BatteryCalculationResult batteryResults;

        // Excel file path
        private readonly string excelPath;
        private bool _isAutoSave = false; // Add this flag
        private bool _isCalculateAll = false; // Flag to track if we're in Calculate All mode

        public CombinedCalculatorWindow()
        {
            InitializeComponent();

            // Excel file path
            excelPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                                     "MAK_MEPF_Calculator.xlsx");

            InitializeExcelFile();
            LoadFromExcel();
        }

        private void InitializeExcelFile()
        {
            try
            {
                // Check if Excel file exists, create if not
                if (!File.Exists(excelPath))
                {
                    MAK_MEPF_Calculator.Helpers.ExcelTemplateBuilder.CreateExcelTemplate();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error setting up Excel: {ex.Message}", "Excel Error",
                              MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        // ===========================================================
        // 🔹 LOAD INPUTS FROM EXCEL
        // ===========================================================
        private void LoadFromExcel()
        {
            try
            {
                if (File.Exists(excelPath))
                {
                    using var wb = new XLWorkbook(excelPath);

                    if (wb.TryGetWorksheet("CCTV", out var cctvSheet))
                    {
                        LoadStorageInputs(cctvSheet);
                        LoadUPSInputs(cctvSheet);
                        LoadBatteryInputs(cctvSheet);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading from Excel: {ex.Message}", "Load Error",
                              MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private void LoadStorageInputs(IXLWorksheet sheet)
        {
            try
            {
                // Look for storage section in the sheet
                txtBitRate.Text = GetCellValue(sheet, "Bit Rate (Kbps)");
                txtQuantity.Text = GetCellValue(sheet, "Camera Quantity");
                txtPerCamera.Text = GetCellValue(sheet, "Storage per Camera (Mbps)");
                txtSingleCamStorage.Text = GetCellValue(sheet, "Single Camera Storage (TB)");
            }
            catch { }
        }

        private void LoadUPSInputs(IXLWorksheet sheet)
        {
            try
            {
                // Look for UPS section in the sheet
                txtCCTVQty.Text = GetCellValue(sheet, "CCTV Quantity");
                txtCCTVUnitLoad.Text = GetCellValue(sheet, "CCTV Unit Load (W)");
                txtNVRQty.Text = GetCellValue(sheet, "NVR Quantity");
                txtNVRUnitLoad.Text = GetCellValue(sheet, "NVR Unit Load (W)");
                txtPF.Text = GetCellValue(sheet, "Power Factor");
                txtLoadFactor.Text = GetCellValue(sheet, "Load Factor");
            }
            catch { }
        }

        private void LoadBatteryInputs(IXLWorksheet sheet)
        {
            try
            {
                // Look for Battery section in the sheet
                txtBatteryLoad.Text = GetCellValue(sheet, "Total Load (UPS KVA)");
                txtBatteryVolt.Text = GetCellValue(sheet, "Voltage (V)");
                txtBatteryPF.Text = GetCellValue(sheet, "Power Factor");
                txtBatteryCount.Text = GetCellValue(sheet, "Number of Batteries");
                txtBatteryBackup.Text = GetCellValue(sheet, "Backup Hours");
                txtBatteryEff.Text = GetCellValue(sheet, "Efficiency");
                txtDischarge.Text = GetCellValue(sheet, "Discharge Factor");
            }
            catch { }
        }

        private string GetCellValue(IXLWorksheet ws, string parameterName)
        {
            try
            {
                // Look in column A for the parameter name
                foreach (var cell in ws.Column(1).CellsUsed())
                {
                    if (cell.GetString().Trim().Equals(parameterName, StringComparison.OrdinalIgnoreCase))
                    {
                        return cell.CellRight().GetString();
                    }
                }
            }
            catch
            {
                // Ignore errors
            }
            return "";
        }

        // ===========================================================
        // 🔹 STORAGE CALCULATION
        // ===========================================================
        private void CalculateStorage_Click(object sender, RoutedEventArgs e)
        {
            bool suppressMessage = _isCalculateAll; // Don't show message if we're in Calculate All mode

            try
            {
                if (!double.TryParse(txtPerCamera.Text, out double perCamMbps) ||
                    !int.TryParse(txtQuantity.Text, out int quantity) ||
                    !double.TryParse(txtSingleCamStorage.Text, out double singleCamTB))
                {
                    if (!_isCalculateAll)
                    {
                        MessageBox.Show("Please enter valid Storage inputs.", "Invalid Input",
                                      MessageBoxButton.OK, MessageBoxImage.Warning);
                    }
                    return;
                }

                double totalBandwidth = quantity * perCamMbps;
                txtTotalBandwidth.Text = totalBandwidth.ToString("F2");

                double totalBandwidthBuffer = totalBandwidth * 1.1;
                txtTotalBandwidthBuffer.Text = totalBandwidthBuffer.ToString("F2");

                double totalStorage = quantity * singleCamTB;
                txtTotalStorage.Text = totalStorage.ToString("F2");

                double hddRequired = Math.Ceiling(totalStorage / 10.0);
                txtHddRequired.Text = hddRequired.ToString();

                // Update summary
                txtTotalCamerasResult.Text = quantity.ToString();
                txtStorageRequiredResult.Text = totalStorage.ToString("F2");
                txtHDDUnitsResult.Text = hddRequired.ToString();

                // Store results
                storageResults = new StorageCalculationResult
                {
                    BitRate = double.Parse(txtBitRate.Text),
                    Quantity = quantity,
                    PerCameraStorage = perCamMbps,
                    SingleCamStorage = singleCamTB,
                    TotalBandwidth = totalBandwidth,
                    TotalBandwidthBuffer = totalBandwidthBuffer,
                    TotalStorage = totalStorage,
                    HDDRequired = hddRequired,
                    CalculationTime = DateTime.Now
                };

                // Auto-save to Excel
                SaveToExcel();

                // Only show message if not in Calculate All mode
                if (!suppressMessage && !_isAutoSave)
                {
                    MessageBox.Show("✅ Storage calculation completed and saved to Excel.", "Done",
                                  MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
            catch (Exception ex)
            {
                if (!_isCalculateAll && !_isAutoSave)
                {
                    MessageBox.Show($"Error in Storage calculation: {ex.Message}", "Error",
                                  MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        // ===========================================================
        // 🔹 UPS CALCULATION
        // ===========================================================
        private void CalculateUPS_Click(object sender, RoutedEventArgs e)
        {
            bool suppressMessage = _isCalculateAll; // Don't show message if we're in Calculate All mode

            try
            {
                if (!int.TryParse(txtCCTVQty.Text, out int cctvQty) ||
                    !double.TryParse(txtCCTVUnitLoad.Text, out double cctvUnitW) ||
                    !int.TryParse(txtNVRQty.Text, out int nvrQty) ||
                    !double.TryParse(txtNVRUnitLoad.Text, out double nvrUnitW) ||
                    !double.TryParse(txtPF.Text, out double pf) ||
                    !double.TryParse(txtLoadFactor.Text, out double loadFactor))
                {
                    if (!_isCalculateAll)
                    {
                        MessageBox.Show("Invalid UPS input values.", "Error",
                                      MessageBoxButton.OK, MessageBoxImage.Warning);
                    }
                    return;
                }

                double cctvKW = (cctvQty * cctvUnitW) / 1000.0;
                double nvrKW = (nvrQty * nvrUnitW) / 1000.0;
                double totalKW = cctvKW + nvrKW;

                txtCCTVConnected.Text = cctvKW.ToString("F3");
                txtNVRConnected.Text = nvrKW.ToString("F3");
                txtTotalKW.Text = totalKW.ToString("F3");

                double effectiveLoad = totalKW / pf;
                double upsKVA = effectiveLoad / loadFactor;

                // Update summary
                txtTotalLoadResult.Text = totalKW.ToString("F3");
                txtEffectiveLoadResult.Text = effectiveLoad.ToString("F3");
                txtUPSCapacityResult.Text = upsKVA.ToString("F2");

                txtUPSResult.Text = $"Recommended UPS: {upsKVA:F2} KVA";

                // Store results
                upsResults = new UPSCalculationResult
                {
                    CCTVQuantity = cctvQty,
                    CCTVUnitLoad = cctvUnitW,
                    NVRQuantity = nvrQty,
                    NVRUnitLoad = nvrUnitW,
                    PowerFactor = pf,
                    LoadFactor = loadFactor,
                    CCTVConnected = cctvKW,
                    NVRConnected = nvrKW,
                    TotalKW = totalKW,
                    EffectiveLoad = effectiveLoad,
                    UPSKVA = upsKVA,
                    CalculationTime = DateTime.Now
                };

                // Auto-save to Excel
                SaveToExcel();

                // Only show message if not in Calculate All mode
                if (!suppressMessage && !_isAutoSave)
                {
                    MessageBox.Show("✅ UPS calculation completed and saved to Excel.", "Done",
                                  MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
            catch (Exception ex)
            {
                if (!_isCalculateAll && !_isAutoSave)
                {
                    MessageBox.Show($"Error in UPS calculation: {ex.Message}", "Error",
                                  MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        // ===========================================================
        // 🔹 BATTERY CALCULATION
        // ===========================================================
        private void CalculateBattery_Click(object sender, RoutedEventArgs e)
        {
            bool suppressMessage = _isCalculateAll; // Don't show message if we're in Calculate All mode

            try
            {
                if (!double.TryParse(txtBatteryLoad.Text, out double kva) ||
                    !double.TryParse(txtBatteryVolt.Text, out double voltage) ||
                    !double.TryParse(txtBatteryPF.Text, out double pf) ||
                    !double.TryParse(txtBatteryBackup.Text, out double backupHours) ||
                    !double.TryParse(txtBatteryEff.Text, out double efficiency) ||
                    !double.TryParse(txtDischarge.Text, out double discharge) ||
                    !int.TryParse(txtBatteryCount.Text, out int batteryCount))
                {
                    if (!_isCalculateAll)
                    {
                        MessageBox.Show("Invalid Battery input values.", "Error",
                                      MessageBoxButton.OK, MessageBoxImage.Warning);
                    }
                    return;
                }

                // Convert KVA to KW
                double totalLoadKW = kva * pf;
                double batteryCurrent = (totalLoadKW * 1000) / (voltage * efficiency);
                double requiredCapacity = batteryCurrent * backupHours / discharge;
                double perBatteryCapacity = requiredCapacity / batteryCount;

                txtBatteryCurrent.Text = batteryCurrent.ToString("F2");
                txtBatteryResult.Text = requiredCapacity.ToString("F2");

                // Update summary
                txtBatteryConfigResult.Text = batteryCount > 1 ?
                    $"{voltage}V x {batteryCount}" :
                    $"{voltage}V Single";
                txtRequiredCapacityResult.Text = requiredCapacity.ToString("F2");
                txtTotalBackupResult.Text = backupHours.ToString("F1");

                if (batteryCount > 1)
                {
                    txtBatteryNote.Text = $"{batteryCount} batteries required, {perBatteryCapacity:F2} AH each";
                }
                else
                {
                    txtBatteryNote.Text = "Single battery configuration";
                }

                // Store results
                batteryResults = new BatteryCalculationResult
                {
                    TotalLoadKVA = kva,
                    Voltage = voltage,
                    PowerFactor = pf,
                    BatteryCount = batteryCount,
                    BackupHours = backupHours,
                    Efficiency = efficiency,
                    DischargeFactor = discharge,
                    TotalLoadKW = totalLoadKW,
                    BatteryCurrent = batteryCurrent,
                    RequiredCapacity = requiredCapacity,
                    PerBatteryCapacity = perBatteryCapacity,
                    CalculationTime = DateTime.Now
                };

                // Auto-save to Excel
                SaveToExcel();

                // Only show message if not in Calculate All mode
                if (!suppressMessage && !_isAutoSave)
                {
                    MessageBox.Show("✅ Battery calculation completed and saved to Excel.", "Done",
                                  MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
            catch (Exception ex)
            {
                if (!_isCalculateAll && !_isAutoSave)
                {
                    MessageBox.Show($"Error in Battery calculation: {ex.Message}", "Error",
                                  MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        private void CalculateAll_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                // Set flag to suppress individual calculation messages
                _isCalculateAll = true;

                // Calculate all three sections
                CalculateStorage_Click(sender, e);
                CalculateUPS_Click(sender, e);
                CalculateBattery_Click(sender, e);

                // Reset the flag
                _isCalculateAll = false;

                // Show ONLY the message box, don't open Excel
                MessageBox.Show("✅ All CCTV calculations are completed.",
                               "Success",
                               MessageBoxButton.OK,
                               MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                _isCalculateAll = false;
                MessageBox.Show($"⚠ Error: {ex.Message}",
                               "Calculation Error",
                               MessageBoxButton.OK,
                               MessageBoxImage.Error);
            }
        }

        // ===========================================================
        // 🔹 SAVE TO EXCEL (called after each calculation)
        // ===========================================================
        private void SaveToExcel()
        {
            try
            {
                var sheetData = new Dictionary<string, string>();

                // Add Storage data if available
                if (storageResults != null)
                {
                    sheetData["BitRate"] = storageResults.BitRate.ToString();
                    sheetData["Quantity"] = storageResults.Quantity.ToString();
                    sheetData["PerCamera"] = storageResults.PerCameraStorage.ToString();
                    sheetData["SingleCamTB"] = storageResults.SingleCamStorage.ToString();
                    sheetData["TotalBandwidth"] = storageResults.TotalBandwidth.ToString("F2");
                    sheetData["WithBuffer"] = storageResults.TotalBandwidthBuffer.ToString("F2");
                    sheetData["TotalStorage"] = storageResults.TotalStorage.ToString("F2");
                    sheetData["HDD"] = storageResults.HDDRequired.ToString();
                }

                // Add UPS data if available
                if (upsResults != null)
                {
                    sheetData["CCTVQty"] = upsResults.CCTVQuantity.ToString();
                    sheetData["CCTVUnit"] = upsResults.CCTVUnitLoad.ToString();
                    sheetData["NVRQty"] = upsResults.NVRQuantity.ToString();
                    sheetData["NVRUnit"] = upsResults.NVRUnitLoad.ToString();
                    sheetData["PowerFactor"] = upsResults.PowerFactor.ToString();
                    sheetData["LoadFactor"] = upsResults.LoadFactor.ToString();
                    sheetData["TotalLoad"] = upsResults.TotalKW.ToString("F3");
                    sheetData["EffectiveLoad"] = upsResults.EffectiveLoad.ToString("F3");
                    sheetData["UPSResult"] = $"Recommended UPS: {upsResults.UPSKVA:F2} KVA";
                }

                // Add Battery data if available
                if (batteryResults != null)
                {
                    sheetData["LoadKVA"] = batteryResults.TotalLoadKVA.ToString();
                    sheetData["BatteryVolt"] = batteryResults.Voltage.ToString();
                    sheetData["BatteryPF"] = batteryResults.PowerFactor.ToString();
                    sheetData["BatteryCount"] = batteryResults.BatteryCount.ToString();
                    sheetData["BackupHours"] = batteryResults.BackupHours.ToString();
                    sheetData["Efficiency"] = batteryResults.Efficiency.ToString();
                    sheetData["Discharge"] = batteryResults.DischargeFactor.ToString();
                    sheetData["BatteryCurrent"] = batteryResults.BatteryCurrent.ToString("F2");
                    sheetData["BatteryResult"] = batteryResults.RequiredCapacity.ToString("F2");
                    sheetData["BatteryNote"] = txtBatteryNote.Text;
                }

                // Update the Excel sheet
                ExcelTemplateBuilder.UpdateCctvSheet(sheetData);
            }
            catch (Exception ex)
            {
                if (!_isAutoSave && !_isCalculateAll)
                {
                    MessageBox.Show($"Error saving to Excel: {ex.Message}", "Save Error",
                                  MessageBoxButton.OK, MessageBoxImage.Warning);
                }
            }
        }

        private void ExportAll_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                // Set flag to suppress individual calculation messages
                _isCalculateAll = true;

                // First calculate everything
                CalculateStorage_Click(sender, e);
                CalculateUPS_Click(sender, e);
                CalculateBattery_Click(sender, e);

                // Reset the flag
                _isCalculateAll = false;

                // Prepare data for Excel
                var sheetData = new Dictionary<string, string>();

                // Add Storage data
                if (storageResults != null)
                {
                    sheetData["BitRate"] = storageResults.BitRate.ToString();
                    sheetData["Quantity"] = storageResults.Quantity.ToString();
                    sheetData["PerCamera"] = storageResults.PerCameraStorage.ToString();
                    sheetData["SingleCamTB"] = storageResults.SingleCamStorage.ToString();
                    sheetData["TotalBandwidth"] = storageResults.TotalBandwidth.ToString("F2");
                    sheetData["WithBuffer"] = storageResults.TotalBandwidthBuffer.ToString("F2");
                    sheetData["TotalStorage"] = storageResults.TotalStorage.ToString("F2");
                    sheetData["HDD"] = storageResults.HDDRequired.ToString();
                }

                // Add UPS data
                if (upsResults != null)
                {
                    sheetData["CCTVQty"] = upsResults.CCTVQuantity.ToString();
                    sheetData["CCTVUnit"] = upsResults.CCTVUnitLoad.ToString();
                    sheetData["NVRQty"] = upsResults.NVRQuantity.ToString();
                    sheetData["NVRUnit"] = upsResults.NVRUnitLoad.ToString();
                    sheetData["PowerFactor"] = upsResults.PowerFactor.ToString();
                    sheetData["LoadFactor"] = upsResults.LoadFactor.ToString();
                    sheetData["TotalLoad"] = upsResults.TotalKW.ToString("F3");
                    sheetData["EffectiveLoad"] = upsResults.EffectiveLoad.ToString("F3");
                    sheetData["UPSResult"] = $"Recommended UPS: {upsResults.UPSKVA:F2} KVA";
                }

                // Add Battery data
                if (batteryResults != null)
                {
                    sheetData["LoadKVA"] = batteryResults.TotalLoadKVA.ToString();
                    sheetData["BatteryVolt"] = batteryResults.Voltage.ToString();
                    sheetData["BatteryPF"] = batteryResults.PowerFactor.ToString();
                    sheetData["BatteryCount"] = batteryResults.BatteryCount.ToString();
                    sheetData["BackupHours"] = batteryResults.BackupHours.ToString();
                    sheetData["Efficiency"] = batteryResults.Efficiency.ToString();
                    sheetData["Discharge"] = batteryResults.DischargeFactor.ToString();
                    sheetData["BatteryCurrent"] = batteryResults.BatteryCurrent.ToString("F2");
                    sheetData["BatteryResult"] = batteryResults.RequiredCapacity.ToString("F2");
                    sheetData["BatteryNote"] = txtBatteryNote.Text;
                }

                // Update the Excel sheet
                ExcelTemplateBuilder.UpdateCctvSheet(sheetData);

                // ✅ Show ONLY ONE message box & open Excel
                MessageBox.Show("✅ All calculations are done.\nExcel will open now.",
                               "Export Successful",
                               MessageBoxButton.OK,
                               MessageBoxImage.Information);

                // Open Excel file
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                {
                    FileName = excelPath,
                    UseShellExecute = true
                });
            }
            catch (Exception ex)
            {
                _isCalculateAll = false;
                MessageBox.Show($"⚠ Error saving to Excel: {ex.Message}", "Export Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        // ===========================================================
        // 🔹 BACK BUTTON
        // ===========================================================
        private void Back_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var main = new MainWindow();
                main.Show();
                this.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Navigation failed: " + ex.Message, "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
    }

    // Helper classes to store calculation results
    public class StorageCalculationResult
    {
        public double BitRate { get; set; }
        public int Quantity { get; set; }
        public double PerCameraStorage { get; set; }
        public double SingleCamStorage { get; set; }
        public double TotalBandwidth { get; set; }
        public double TotalBandwidthBuffer { get; set; }
        public double TotalStorage { get; set; }
        public double HDDRequired { get; set; }
        public DateTime CalculationTime { get; set; }
    }

    public class UPSCalculationResult
    {
        public int CCTVQuantity { get; set; }
        public double CCTVUnitLoad { get; set; }
        public int NVRQuantity { get; set; }
        public double NVRUnitLoad { get; set; }
        public double PowerFactor { get; set; }
        public double LoadFactor { get; set; }
        public double CCTVConnected { get; set; }
        public double NVRConnected { get; set; }
        public double TotalKW { get; set; }
        public double EffectiveLoad { get; set; }
        public double UPSKVA { get; set; }
        public DateTime CalculationTime { get; set; }
    }

    public class BatteryCalculationResult
    {
        public double TotalLoadKVA { get; set; }
        public double Voltage { get; set; }
        public double PowerFactor { get; set; }
        public int BatteryCount { get; set; }
        public double BackupHours { get; set; }
        public double Efficiency { get; set; }
        public double DischargeFactor { get; set; }
        public double TotalLoadKW { get; set; }
        public double BatteryCurrent { get; set; }
        public double RequiredCapacity { get; set; }
        public double PerBatteryCapacity { get; set; }
        public DateTime CalculationTime { get; set; }
    }
}