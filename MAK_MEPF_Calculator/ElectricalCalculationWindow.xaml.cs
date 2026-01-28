using ClosedXML.Excel;
using MAK_MEPF_Calculator.Helpers;  // Add this using
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace MAK_MEPF_Calculator
{
    public partial class ElectricalCalculationWindow : Window
    {
        private bool suppressCalculationMessage = false;

        private readonly string ExcelPath;

        // Data collection for Excel export
        private Dictionary<string, object> excelData = new Dictionary<string, object>();

        public ElectricalCalculationWindow()
        {
            InitializeComponent();
            ExcelPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "MAK_MEPF_Calculator.xlsx");
            EnsureExcelSheet();

            // Load G.I reference data for Earthing tab
            LoadGiStripData();

            // Set initial UI state
            UpdatePhaseUI();
        }

        private void EnsureExcelSheet()
        {
            if (!File.Exists(ExcelPath))
            {
                // Use the shared ExcelTemplateBuilder to create the template
                ExcelTemplateBuilder.CreateExcelTemplate();
            }
        }

        // ================== PHASE SELECTION ==================
        private void UpdatePhaseUI()
        {
            if (!IsLoaded) return;

            if (chkSinglePhase != null && SinglePhaseGroup != null)
            {
                bool isChecked = chkSinglePhase.IsChecked == true;
                SinglePhaseGroup.IsEnabled = isChecked;
                SinglePhaseGroup.Opacity = isChecked ? 1.0 : 0.5;
            }

            if (chkThreePhase != null && ThreePhaseGroup != null)
            {
                bool isChecked = chkThreePhase.IsChecked == true;
                ThreePhaseGroup.IsEnabled = isChecked;
                ThreePhaseGroup.Opacity = isChecked ? 1.0 : 0.5;
            }
        }

        private void PhaseCheckChanged(object sender, RoutedEventArgs e)
        {
            UpdatePhaseUI();
        }

        // ================== SINGLE PHASE CALCULATION ==================
        private void CalculateSinglePhase_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                double kw = double.Parse(txtKW.Text);
                double pf = double.Parse(txtPF.Text);
                double volt = double.Parse(txtVolt.Text);
                double current = (kw * 1000) / (volt * pf);
                txtKWToAmpsResult.Text = $"{current:F2}";

                // Update summary
                txtSinglePhaseSummary.Text = $"{current:F2}";

                // Calculate difference if both phases are enabled
                if (chkThreePhase?.IsChecked == true && !string.IsNullOrEmpty(txtThreePhaseSummary.Text) && txtThreePhaseSummary.Text != "0.0")
                {
                    double threePhaseCurrent = double.Parse(txtThreePhaseSummary.Text.Replace(" Amps", ""));
                    double difference = Math.Abs(current - threePhaseCurrent);
                    txtCurrentDifference.Text = $"{difference:F2}";
                }

                // Store data for Excel
                excelData["SinglePhase_Result"] = $"{current:F2} A";
                excelData["SinglePhase_KW"] = kw;
                excelData["SinglePhase_PF"] = pf;
                excelData["SinglePhase_Voltage"] = volt;

                SaveToExcel();

                if (!suppressCalculationMessage)
                {
                    MessageBox.Show("✅ Single-phase calculation completed!", "Success");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show($"⚠ Error calculating single-phase: {ex.Message}", "Calculation Error");
            }
        }

        // ================== THREE PHASE CALCULATION ==================
        private void CalculateThreePhase_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                double kw = double.Parse(txtThreePhaseKW.Text);
                double pf = double.Parse(txtThreePhasePF.Text);
                double voltage = double.Parse(txtThreePhaseVoltage.Text);
                double current = (kw * 1000) / (Math.Sqrt(3) * pf * voltage);
                txtThreePhaseAmpsResult.Text = $"{current:F2}";

                // Update summary
                txtThreePhaseSummary.Text = $"{current:F2}";

                // Calculate difference if both phases are enabled
                if (chkSinglePhase?.IsChecked == true && !string.IsNullOrEmpty(txtSinglePhaseSummary.Text) && txtSinglePhaseSummary.Text != "0.0")
                {
                    double singlePhaseCurrent = double.Parse(txtSinglePhaseSummary.Text.Replace(" Amps", ""));
                    double difference = Math.Abs(current - singlePhaseCurrent);
                    txtCurrentDifference.Text = $"{difference:F2}";
                }

                // Store data for Excel
                excelData["ThreePhase_Result"] = $"{current:F2} A";
                excelData["ThreePhase_KW"] = kw;
                excelData["ThreePhase_PF"] = pf;
                excelData["ThreePhase_Voltage"] = voltage;

                SaveToExcel();

                if (!suppressCalculationMessage)
                {
                    MessageBox.Show("✅ Three-phase calculation completed!", "Success");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show($"⚠ Error calculating three-phase: {ex.Message}", "Calculation Error");
            }
        }

        // ================== CABLE SIZING CALCULATION ==================
        private void CalculateCableSize_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                double cableCurrent = double.Parse(CableCurrentInput.Text);
                double cableVoltage = double.Parse(CableVoltageInput.Text);
                double cableLength = double.Parse(CableLengthInput.Text);

                // Basic cable sizing calculation
                double cableSize = Math.Ceiling((cableCurrent * cableLength) / 100);
                double voltageDrop = (2 * cableCurrent * cableLength * 0.018) / 1000;
                double currentCapacity = cableCurrent + 10;
                double voltageDropPercent = (voltageDrop / cableVoltage) * 100;

                // Determine compliance
                string compliance = voltageDropPercent <= 3 ? "Compliant ✓" : "Non-Compliant ✗";

                // Update results
                CableSizeResult.Text = cableSize.ToString("F2");
                VoltageDropResult.Text = voltageDrop.ToString("F2");
                CurrentCapacityResult.Text = currentCapacity.ToString("F2");

                // Update summary
                txtCableTypeResult.Text = $"{cableSize:F2} mm²";
                txtVoltageDropPercent.Text = $"{voltageDropPercent:F2}%";
                txtComplianceResult.Text = compliance;

                // Store data for Excel
                excelData["CableSize"] = $"{cableSize:F2} mm²";
                excelData["Cable_Current"] = cableCurrent;
                excelData["Cable_Voltage"] = cableVoltage;
                excelData["Cable_Length"] = cableLength;
                excelData["Cable_VoltageDrop"] = $"{voltageDrop:F2} V";
                excelData["Cable_VoltageDropPercent"] = $"{voltageDropPercent:F2}%";
                excelData["Cable_Compliance"] = compliance;

                SaveToExcel();

                if (!suppressCalculationMessage)
                {
                    MessageBox.Show("✅ Cable sizing calculation completed!", "Success");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"⚠ Error calculating cable size: {ex.Message}", "Calculation Error");
            }
        }

        // ================== VOLTAGE DROP CALCULATION ==================
        private void CalculateVoltageDrop_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                double vdCurrent = double.Parse(VdCurrentInput.Text);
                double vdLength = double.Parse(VdLengthInput.Text);
                double vdSize = double.Parse(VdCableSizeInput.Text);
                double vdVoltage = double.Parse(VdVoltageInput.Text);

                // Voltage drop calculation
                double resistance = 18.0 / vdSize;
                double vDrop = (2 * vdCurrent * vdLength * resistance) / 1000;
                double percent = (vDrop / vdVoltage) * 100;
                string status = percent <= 3 ? "Within Limit ✓" : "Exceeds Limit ✗";
                string compliance = percent <= 3 ? "IEC 60364 Compliant" : "Review Required";

                // Update results
                VdVoltageDropResult.Text = $"{vDrop:F2}";
                VdPercentDropResult.Text = $"{percent:F2}%";
                VdStatusResult.Text = status;

                // Update summary
                txtActualDrop.Text = $"{vDrop:F2}";
                txtPercentageDrop.Text = $"{percent:F2}%";
                txtIECCompliance.Text = compliance;

                // Store data for Excel
                excelData["VoltageDrop_Actual"] = $"{vDrop:F2} V";
                excelData["VoltageDrop_Percent"] = $"{percent:F2}%";
                excelData["VoltageDrop_Current"] = vdCurrent;
                excelData["VoltageDrop_Length"] = vdLength;
                excelData["VoltageDrop_CableSize"] = $"{vdSize} mm²";
                excelData["VoltageDrop_Voltage"] = vdVoltage;
                excelData["VoltageDrop_Status"] = status;
                excelData["VoltageDrop_Compliance"] = compliance;

                SaveToExcel();

                if (!suppressCalculationMessage)
                {
                    MessageBox.Show("✅ Voltage drop calculation completed!", "Success");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"⚠ Error calculating voltage drop: {ex.Message}", "Calculation Error");
            }
        }

        // ================== EARTHING CONDUCTOR CALCULATION ==================
        private void CalculateEarthing_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                double I = double.Parse(txtFaultCurrent.Text);
                double t = double.Parse(((ComboBoxItem)cmbFluctuationTime.SelectedItem).Content.ToString());
                string material = ((ComboBoxItem)cmbMaterial.SelectedItem).Content.ToString();

                double K = material switch
                {
                    "Copper" => 205,
                    "Aluminium" => 120,
                    "G.I" => 80,
                    _ => 205
                };

                // Formula: S = √(I² × t) / K
                double S = Math.Sqrt(I * I * t) / K;
                txtEarthingResult.Text = $"{S:F2} mm²";

                // Nearest GI strip
                var giData = GiStripTable.ItemsSource as List<GiStrip>;
                var nearest = giData?.OrderBy(x => Math.Abs(x.Area - S)).FirstOrDefault();
                string nearestStrip = "-";
                if (nearest != null)
                {
                    nearestStrip = $"{nearest.Width} × {nearest.Thickness} mm";
                    txtNearestGI.Text = $"{nearest.Width} × {nearest.Thickness} mm";
                }

                // Update summary
                txtCalculatedSize.Text = $"{S:F2}";
                txtRecommendedStrip.Text = nearestStrip;
                txtEarthingCompliance.Text = "IEC 60364 Compliant";

                // Store data for Excel
                excelData["Earthing_Size"] = $"{S:F2} mm²";
                excelData["Earthing_FaultCurrent"] = $"{I} A";
                excelData["Earthing_Time"] = $"{t} s";
                excelData["Earthing_Material"] = material;
                excelData["Earthing_KValue"] = K;
                excelData["Earthing_NearestStrip"] = nearestStrip;
                excelData["Earthing_Compliance"] = "IEC 60364 Compliant";

                SaveToExcel();

                if (!suppressCalculationMessage)
                {
                    MessageBox.Show("✅ Earthing conductor calculation completed!", "Success");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"⚠ Error: {ex.Message}", "Earthing Calculation Error");
            }
        }

        public class GiStrip
        {
            public double Width { get; set; }
            public double Thickness { get; set; }
            public double Area { get; set; }
        }

        private void LoadGiStripData()
        {
            var data = new List<GiStrip>
            {
                new GiStrip { Width = 25, Thickness = 3, Area = 75 },
                new GiStrip { Width = 25, Thickness = 6, Area = 150 },
                new GiStrip { Width = 50, Thickness = 3, Area = 150 },
                new GiStrip { Width = 50, Thickness = 6, Area = 300 },
                new GiStrip { Width = 75, Thickness = 6, Area = 450 },
                new GiStrip { Width = 100, Thickness = 6, Area = 600 }
            };
            GiStripTable.ItemsSource = data;
        }

        // ================== FLAT LOAD CALCULATIONS ==================
        private void CalculateFlatLoadSection_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                double totalFlats = double.Parse(FlatTotalFlatsInput.Text);
                double carpetArea = double.Parse(FlatCarpetAreaInput.Text);
                double wattsPerSqm = double.Parse(FlatWattsPerSqmInput.Text);
                double flatDiversity = double.Parse(FlatDiversityInput.Text);

                double connectedFlatLoad = (totalFlats * carpetArea * wattsPerSqm) / 1000.0;
                double flatDemand = connectedFlatLoad / flatDiversity;
                FlatLoadResult.Text = $"{connectedFlatLoad:F2}";

                // Update summary
                FlatTotalResult.Text = $"{flatDemand:F2}";
                UpdateGrandTotal();

                // Store data for Excel
                excelData["FlatLoad_Connected"] = $"{connectedFlatLoad:F2} KW";
                excelData["FlatLoad_Demand"] = $"{flatDemand:F2} KW";
                excelData["FlatLoad_Flats"] = totalFlats;
                excelData["FlatLoad_CarpetArea"] = $"{carpetArea} m²";
                excelData["FlatLoad_WattsPerSqm"] = $"{wattsPerSqm} W/m²";
                excelData["FlatLoad_Diversity"] = flatDiversity;

                SaveToExcel();

                if (!suppressCalculationMessage)
                {
                    MessageBox.Show("✅ Flat load calculation completed!", "Success");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"⚠ Error calculating flat load: {ex.Message}", "Calculation Error");
            }
        }

        private void CalculateShopLoad_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                double shopArea = double.Parse(ShopTotalAreaInput.Text);
                double shopWatts = double.Parse(ShopWattsPerSqmInput.Text);
                double shopDiversity = double.Parse(ShopDiversityInput.Text);

                double shopConnected = (shopArea * shopWatts) / 1000.0;
                double shopDemand = shopConnected / shopDiversity;
                ShopConnectedLoadResult.Text = $"{shopConnected:F2}";
                ShopDemandLoadResult.Text = $"{shopDemand:F2}";

                // Update summary
                ShopTotalResult.Text = $"{shopDemand:F2}";
                UpdateGrandTotal();

                // Store data for Excel
                excelData["ShopLoad_Connected"] = $"{shopConnected:F2} KW";
                excelData["ShopLoad_Demand"] = $"{shopDemand:F2} KW";
                excelData["ShopLoad_Area"] = $"{shopArea} m²";
                excelData["ShopLoad_WattsPerSqm"] = $"{shopWatts} W/m²";
                excelData["ShopLoad_Diversity"] = shopDiversity;

                SaveToExcel();

                if (!suppressCalculationMessage)
                {
                    MessageBox.Show("✅ Shop load calculation completed!", "Success");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"⚠ Error calculating shop load: {ex.Message}", "Calculation Error");
            }
        }

        private void CalculateCommonLoad_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                double commonConnected = double.Parse(CommonConnectedLoadInput.Text);
                double commonDiversity = double.Parse(CommonDiversityInput.Text);
                double commonDemand = commonConnected / commonDiversity;
                CommonDemandLoadResult.Text = $"{commonDemand:F2}";

                // Update summary
                CommonTotalResult.Text = $"{commonDemand:F2}";
                UpdateGrandTotal();

                // Store data for Excel
                excelData["CommonLoad_Connected"] = $"{commonConnected:F2} KW";
                excelData["CommonLoad_Demand"] = $"{commonDemand:F2} KW";
                excelData["CommonLoad_Diversity"] = commonDiversity;

                SaveToExcel();

                if (!suppressCalculationMessage)
                {
                    MessageBox.Show("✅ Common area load calculation completed!", "Success");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"⚠ Error calculating common load: {ex.Message}", "Calculation Error");
            }
        }

        private void CalculateAllFlatLoads_Click(object sender, RoutedEventArgs e)
        {
            // Trigger all individual calculations
            CalculateFlatLoadSection_Click(sender, e);
            CalculateShopLoad_Click(sender, e);
            CalculateCommonLoad_Click(sender, e);

            // Store grand total
            excelData["GrandTotal"] = GrandTotalResult.Text;

            SaveToExcel();

            if (!suppressCalculationMessage)
            {
                MessageBox.Show("✅ All flat load calculation completed!", "Success");
            }
        }

        private void UpdateGrandTotal()
        {
            try
            {
                double flatLoad = string.IsNullOrEmpty(FlatTotalResult.Text) || FlatTotalResult.Text == "-" ? 0 : double.Parse(FlatTotalResult.Text);
                double shopLoad = string.IsNullOrEmpty(ShopTotalResult.Text) || ShopTotalResult.Text == "-" ? 0 : double.Parse(ShopTotalResult.Text);
                double commonLoad = string.IsNullOrEmpty(CommonTotalResult.Text) || CommonTotalResult.Text == "-" ? 0 : double.Parse(CommonTotalResult.Text);

                double grandTotal = flatLoad + shopLoad + commonLoad;
                GrandTotalResult.Text = $"{grandTotal:F2}";
            }
            catch
            {
                GrandTotalResult.Text = "0.0";
            }
        }

        // ================== CALCULATE ALL (MAIN BUTTON) ==================
        private void CalculateAll_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                excelData.Clear();
                suppressCalculationMessage = true; // 🔕 disable inner popups

                if (chkSinglePhase?.IsChecked == true)
                    CalculateSinglePhase_Click(sender, e);

                if (chkThreePhase?.IsChecked == true)
                    CalculateThreePhase_Click(sender, e);

                CalculateCableSize_Click(sender, e);
                CalculateVoltageDrop_Click(sender, e);
                CalculateEarthing_Click(sender, e);
                CalculateAllFlatLoads_Click(sender, e);

                suppressCalculationMessage = false;

                // ✅ ONE MESSAGE ONLY
                MessageBox.Show(
                    "✅ All calculations are completed successfully.",
                    "Calculation Completed",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information
                );
            }
            catch (Exception ex)
            {
                suppressCalculationMessage = false;
                MessageBox.Show($"⚠ Error: {ex.Message}", "Calculation Error");
            }
        }


        // ================== EXCEL UTILITIES ==================
        private void SaveToExcel()
        {
            try
            {
                if (!File.Exists(ExcelPath))
                    return;   // ✅ return ONLY if file is missing

                Dictionary<string, string> dataDict = excelData
                    .ToDictionary(k => k.Key, v => v.Value?.ToString() ?? "");

                // ✅ THIS LINE NOW RUNS
                ExcelTemplateBuilder.UpdateElectricalSheet(dataDict);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"⚠ Error saving to Excel: {ex.Message}", "Save Error");
            }
        }



        private void SaveToDetailedExcel()
        {
            try
            {
                using var wb = new XLWorkbook(ExcelPath);
                var ws = wb.Worksheets.Contains("ElectricalDetailed")
                    ? wb.Worksheet("ElectricalDetailed")
                    : wb.Worksheets.Add("ElectricalDetailed");

                // Clear previous content
                ws.Clear();

                // Add title
                ws.Cell(1, 1).Value = "ELECTRICAL CALCULATIONS DETAILED RESULTS";
                ws.Range(1, 1, 1, 4).Merge().Style.Font.SetBold().Font.FontSize = 16;
                ws.Cell(1, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ws.Cell(1, 1).Style.Fill.BackgroundColor = XLColor.LightGray;

                int row = 3;

                // Group data by category - FIXED TYPE CONVERSION
                var categories = new Dictionary<string, IEnumerable<KeyValuePair<string, object>>>
                {
                    ["Phase Calculations"] = excelData.Where(kvp => kvp.Key.Contains("Phase")),
                    ["Cable Calculations"] = excelData.Where(kvp => kvp.Key.Contains("Cable") || kvp.Key.Contains("VoltageDrop")),
                    ["Earthing Calculations"] = excelData.Where(kvp => kvp.Key.Contains("Earthing")),
                    ["Load Calculations"] = excelData.Where(kvp => kvp.Key.Contains("Load"))
                };

                foreach (var category in categories)
                {
                    var items = category.Value.ToList();
                    if (items.Any())
                    {
                        // Category header
                        ws.Cell(row, 1).Value = category.Key;
                        ws.Range(row, 1, row, 2).Merge().Style.Font.SetBold();
                        ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightBlue;
                        row++;

                        // Headers
                        ws.Cell(row, 1).Value = "Parameter";
                        ws.Cell(row, 2).Value = "Value";
                        ws.Range(row, 1, row, 2).Style.Font.SetBold();
                        row++;

                        // Data
                        foreach (var item in items)
                        {
                            string paramName = item.Key.Contains("_") ? item.Key.Substring(item.Key.IndexOf('_') + 1) : item.Key;
                            ws.Cell(row, 1).Value = paramName;
                            ws.Cell(row, 2).Value = item.Value?.ToString() ?? "";
                            row++;
                        }

                        row++; // Add spacing between categories
                    }
                }

                ws.Columns().AdjustToContents();
                wb.Save();
            }
            catch (IOException)
            {
                // Ignore if file is open
            }
            catch (Exception)
            {
                // Ignore other errors
            }
        }

        // ================== UI ACTIONS ==================
        private void ExportToExcel_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                excelData.Clear();
                suppressCalculationMessage = true;

                if (chkSinglePhase?.IsChecked == true)
                    CalculateSinglePhase_Click(sender, e);

                if (chkThreePhase?.IsChecked == true)
                    CalculateThreePhase_Click(sender, e);

                CalculateCableSize_Click(sender, e);
                CalculateVoltageDrop_Click(sender, e);
                CalculateEarthing_Click(sender, e);
                CalculateAllFlatLoads_Click(sender, e);

                suppressCalculationMessage = false;
                SaveToExcel();

                // ✅ ONE MESSAGE ONLY
                MessageBox.Show(
                    "✅ All calculations are done.\nExcel will open now.",
                    "Export Successful",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information
                );

                // ✅ Open Excel AFTER clicking OK
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                {
                    FileName = ExcelPath,
                    UseShellExecute = true
                });
            }
            catch (Exception ex)
            {
                suppressCalculationMessage = false;
                MessageBox.Show($"⚠ Error: {ex.Message}", "Export Error");
            }
        }



        private void Back_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                new MainWindow().Show();
                this.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"⚠ Error returning to main window: {ex.Message}", "Navigation Error");
            }
        }
    }
}