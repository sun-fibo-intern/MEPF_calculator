using ClosedXML.Excel;
using MAK_MEPF_Calculator.Helpers;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace MAK_MEPF_Calculator.Views
{
    public partial class FireFighting : Window
    {
        // Data Models
        public class PumpData
        {
            public int SrNo { get; set; }
            public string Purpose { get; set; }
            public double FlowRate { get; set; }
            public double Head { get; set; }
            public double HP { get; set; }
            public double KW { get; set; }
            public int Working { get; set; }
            public int Standby { get; set; }
        }

        public class FlowResult
        {
            public int Index { get; set; }
            public string Description { get; set; }
            public double Value { get; set; }
            public string Unit { get; set; }
            public string Remarks { get; set; }
        }

        private ObservableCollection<PumpData> _pumpSchedule;
        private ObservableCollection<FlowResult> _flowResults;
        private readonly string ExcelPath;
        private bool _isLoadingFromExcel = false;
        private bool _isAutoSave = false;

        public FireFighting()
        {
            InitializeComponent();
            ExcelPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                                    "MAK_MEPF_Calculator.xlsx");
            EnsureExcelSheet();
            Loaded += Window_Loaded;
        }

        private void Window_Loaded(object sender, RoutedEventArgs e)
        {
            InitializePumpCalculations();
            LoadFromExcel();
            WireUpEventHandlers();
            ApplyUIStyles();
        }

        private void EnsureExcelSheet()
        {
            if (!File.Exists(ExcelPath))
                ExcelTemplateBuilder.CreateExcelTemplate();
        }

        private void LoadFromExcel()
        {
            try
            {
                _isLoadingFromExcel = true;

                if (File.Exists(ExcelPath))
                {
                    using var wb = new XLWorkbook(ExcelPath);

                    if (wb.TryGetWorksheet("FireFighting", out var fireSheet))
                    {
                        // Load Project Details
                        txtProjectName.Text = GetCellValue(fireSheet, "Project Name");
                        txtProjectNumber.Text = GetCellValue(fireSheet, "Project Number");

                        // Load Hydraulic Parameters
                        txtFlowRateLPM.Text = GetCellValue(fireSheet, "Flow Rate (LPM)");
                        txtVelocity.Text = GetCellValue(fireSheet, "Water Velocity (m/s)");
                        txtVerticalTravel.Text = GetCellValue(fireSheet, "Total Vertical Travel (m)");
                        txtPipeLength.Text = GetCellValue(fireSheet, "Total Pipe Length (m)");
                        txtResidualHead.Text = GetCellValue(fireSheet, "Residual Head (m)");
                        txtFrictionFactor.Text = GetCellValue(fireSheet, "Friction Factor");
                        txtSafetyFactor.Text = GetCellValue(fireSheet, "Factor of Safety");

                        // Load Flow Calculations
                        txtSprinklers.Text = GetCellValue(fireSheet, "Number of Sprinklers");
                        txtFlow.Text = GetCellValue(fireSheet, "Flow per Sprinkler (LPM)");
                    }
                }

                // Perform calculations with loaded data
                CalculatePump();
                CalculateFlow();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading from Excel: {ex.Message}", "Load Error");
            }
            finally
            {
                _isLoadingFromExcel = false;
            }
        }

        private string GetCellValue(IXLWorksheet ws, string parameterName)
        {
            try
            {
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

        private void WireUpEventHandlers()
        {
            // Connect Calculate buttons
            btnCalculatePump.Click += CalculatePump_Click;
            btnCalculateFlow.Click += CalculateFlow_Click;
            btnCalculateAll.Click += CalculateAll_Click;

            // Connect Export buttons
            btnExportToExcel.Click += ExportToExcel_Click;

            // Connect Back button
            btnBackToMain.Click += Back_Click;

            // Wire up text changed events for auto-calculation and auto-save
            WireUpTextChangedEvents();
        }

        private void WireUpTextChangedEvents()
        {
            // For Pump Calculations tab
            var pumpInputs = new[]
            {
                txtProjectName, txtProjectNumber, txtFlowRateLPM, txtVelocity,
                txtVerticalTravel, txtPipeLength, txtResidualHead,
                txtFrictionFactor, txtSafetyFactor
            };

            foreach (var textBox in pumpInputs)
            {
                textBox.TextChanged += (s, e) =>
                {
                    if (!_isLoadingFromExcel)
                    {
                        DelayedPumpCalculation(s, e);
                        SaveToExcelDelayed();
                    }
                };
            }

            // For Flow Calculations tab
            var flowInputs = new[] { txtSprinklers, txtFlow };
            foreach (var textBox in flowInputs)
            {
                textBox.TextChanged += (s, e) =>
                {
                    if (!_isLoadingFromExcel)
                    {
                        DelayedFlowCalculation(s, e);
                        SaveToExcelDelayed();
                    }
                };
            }

            // Date picker
            dpDate.SelectedDateChanged += (s, e) =>
            {
                if (!_isLoadingFromExcel && dpDate.SelectedDate.HasValue)
                {
                    SaveToExcelDelayed();
                }
            };
        }

        private void ApplyUIStyles()
        {
            // Style result text blocks
            var resultTextBlocks = new[]
            {
                txtFlowM3S, txtPipeDiameterM, txtPipeDiameterMM, txtSelectedDiameter,
                txtActualVelocity, txtFrictionalHead, txtTotalHead, txtVelocityCheck,
                txtTotalFlow, txtTotalFlowM3, txtNormalLoad, txtRunningLoad,
                txtStartingLoad, txtDGLoad
            };

            foreach (var textBlock in resultTextBlocks)
            {
                if (textBlock != null)
                    textBlock.FontWeight = FontWeights.Bold;
            }
        }

        private void InitializePumpCalculations()
        {
            _pumpSchedule = new ObservableCollection<PumpData>();
            _flowResults = new ObservableCollection<FlowResult>();

            dgPumpSchedule.ItemsSource = _pumpSchedule;
            DataGridFlowCalc.ItemsSource = _flowResults;

            // Set default date to today
            dpDate.SelectedDate = DateTime.Today;

            // Load default pump schedule
            LoadDefaultPumpSchedule();
        }

        private void LoadDefaultPumpSchedule()
        {
            _pumpSchedule.Clear();

            var pumps = new List<PumpData>
            {
                new PumpData { SrNo = 1, Purpose = "Main Pump", FlowRate = 2400, Head = 124, HP = 110, KW = 82, Working = 1, Standby = 0 },
                new PumpData { SrNo = 2, Purpose = "Sprinkler Pump", FlowRate = 2400, Head = 124, HP = 110, KW = 82, Working = 1, Standby = 0 },
                new PumpData { SrNo = 3, Purpose = "Common Standby Pump", FlowRate = 2400, Head = 124, HP = 110, KW = 82, Working = 0, Standby = 1 },
                new PumpData { SrNo = 4, Purpose = "Hydrant Jockey Pump", FlowRate = 180, Head = 124, HP = 8, KW = 6, Working = 1, Standby = 0 },
                new PumpData { SrNo = 5, Purpose = "Sprinkler Jockey Pump", FlowRate = 180, Head = 124, HP = 8, KW = 6, Working = 1, Standby = 0 },
                new PumpData { SrNo = 6, Purpose = "Booster Pump", FlowRate = 900, Head = 35, HP = 12, KW = 9, Working = 2, Standby = 0 }
            };

            foreach (var pump in pumps)
            {
                _pumpSchedule.Add(pump);
            }
        }

        // ================================= CALCULATE ALL BUTTON =================================
        private void CalculateAll_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                CalculatePump();
                CalculateFlow();

                MessageBox.Show(
                    "✅ All fire fighting calculations are completed.",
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

        // ================================= PUMP CALCULATIONS =================================
        private void DelayedPumpCalculation(object sender, TextChangedEventArgs e)
        {
            // Debounce calculation to improve performance
            var timer = new System.Windows.Threading.DispatcherTimer();
            timer.Interval = TimeSpan.FromMilliseconds(500);
            timer.Tick += (s, args) =>
            {
                timer.Stop();
                CalculatePump();
            };
            timer.Start();
        }

        private void CalculatePump_Click(object sender, RoutedEventArgs e)
        {
            CalculatePump();
        }

        private void CalculatePump()
        {
            try
            {
                if (!ValidatePumpInputs())
                {
                    return;
                }

                // Get parsed values
                double flowRateLPM = double.Parse(txtFlowRateLPM.Text);
                double velocity = double.Parse(txtVelocity.Text);
                double verticalTravel = double.Parse(txtVerticalTravel.Text);
                double pipeLength = double.Parse(txtPipeLength.Text);
                double residualHead = double.Parse(txtResidualHead.Text);
                double frictionFactor = double.Parse(txtFrictionFactor.Text);
                double safetyFactor = double.Parse(txtSafetyFactor.Text);

                // Perform calculations
                PerformPumpCalculations(flowRateLPM, velocity, verticalTravel, pipeLength,
                                      residualHead, frictionFactor, safetyFactor);

                // Update load summary
                UpdateLoadSummary();
            }
            catch (Exception ex)
            {
                // Don't show error for empty fields during initialization
                if (!_isLoadingFromExcel)
                    MessageBox.Show($"✗ Error: {ex.Message}", "Calculation Error");
            }
        }

        private bool ValidatePumpInputs()
        {
            try
            {
                if (string.IsNullOrWhiteSpace(txtFlowRateLPM.Text)) return false;
                if (string.IsNullOrWhiteSpace(txtVelocity.Text)) return false;
                if (string.IsNullOrWhiteSpace(txtVerticalTravel.Text)) return false;
                if (string.IsNullOrWhiteSpace(txtPipeLength.Text)) return false;
                if (string.IsNullOrWhiteSpace(txtResidualHead.Text)) return false;
                if (string.IsNullOrWhiteSpace(txtFrictionFactor.Text)) return false;
                if (string.IsNullOrWhiteSpace(txtSafetyFactor.Text)) return false;

                double flowRateLPM = double.Parse(txtFlowRateLPM.Text);
                double velocity = double.Parse(txtVelocity.Text);
                double verticalTravel = double.Parse(txtVerticalTravel.Text);
                double pipeLength = double.Parse(txtPipeLength.Text);
                double residualHead = double.Parse(txtResidualHead.Text);
                double frictionFactor = double.Parse(txtFrictionFactor.Text);
                double safetyFactor = double.Parse(txtSafetyFactor.Text);

                return flowRateLPM > 0 && velocity > 0 && verticalTravel > 0 &&
                       pipeLength > 0 && residualHead > 0 && frictionFactor > 0 && safetyFactor > 0;
            }
            catch
            {
                return false;
            }
        }

        private void PerformPumpCalculations(double flowRateLPM, double velocity, double verticalTravel,
                                           double pipeLength, double residualHead, double frictionFactor,
                                           double safetyFactor)
        {
            // Convert LPM to m³/s
            double flowRateM3S = flowRateLPM / 60.0 / 1000.0;
            txtFlowM3S.Text = $"{flowRateM3S:F4}";

            // Calculate pipe diameter
            double diameterM = Math.Sqrt((4 * flowRateM3S) / (Math.PI * velocity));
            txtPipeDiameterM.Text = $"{diameterM:F3}";

            // Convert to mm
            double diameterMM = diameterM * 1000;
            txtPipeDiameterMM.Text = $"{diameterMM:F2}";

            // Select nearest standard diameter
            double selectedDiameter = GetNearestStandardDiameter(diameterMM);
            txtSelectedDiameter.Text = $"{selectedDiameter:F0}";

            // Calculate actual velocity
            double area = Math.PI * Math.Pow(selectedDiameter / 1000, 2) / 4;
            double actualVelocity = flowRateM3S / area;
            txtActualVelocity.Text = $"{actualVelocity:F3}";

            // Check velocity
            if (actualVelocity <= 3.0)
            {
                txtVelocityCheck.Text = "✓ Velocity within permissible limit (max 3 m/s)";
                txtVelocityCheck.Foreground = Brushes.Green;
            }
            else
            {
                txtVelocityCheck.Text = "⚠ Velocity exceeds permissible limit (max 3 m/s)";
                txtVelocityCheck.Foreground = Brushes.DarkOrange;
            }

            // Calculate frictional head
            double g = 9.81;
            double effectiveLength = pipeLength * safetyFactor;
            double pipeDiameterM = selectedDiameter / 1000;
            double frictionalHead = frictionFactor * (effectiveLength / pipeDiameterM) *
                                  (Math.Pow(actualVelocity, 2) / (2 * g));
            txtFrictionalHead.Text = $"{frictionalHead:F2}";

            // Calculate total head
            double totalHead = verticalTravel + frictionalHead + residualHead;
            txtTotalHead.Text = $"{totalHead:F2}";

            // Update pump schedule with calculated head
            UpdatePumpHeads(totalHead);
        }

        private double GetNearestStandardDiameter(double diameterMM)
        {
            double[] standardDiameters = { 50, 65, 80, 100, 125, 150, 200, 250, 300 };
            return standardDiameters.OrderBy(d => Math.Abs(d - diameterMM)).First();
        }

        private void UpdatePumpHeads(double totalHead)
        {
            if (_pumpSchedule.Count > 0)
            {
                // Update only pumps that use calculated head
                var pumpsToUpdate = new[] { 0, 1, 2, 3, 4 }; // Indices for Main, Sprinkler, Standby, Hydrant Jockey, Sprinkler Jockey

                foreach (var index in pumpsToUpdate)
                {
                    _pumpSchedule[index].Head = Math.Round(totalHead);
                }

                // Recalculate HP and KW based on new head
                foreach (var pump in _pumpSchedule)
                {
                    // Simple formula: HP = (FlowRate × Head) / (75 × Efficiency)
                    // Assuming 75% efficiency for pumps
                    double efficiency = 0.75;
                    pump.HP = Math.Round((pump.FlowRate * pump.Head) / (75 * efficiency));
                    pump.KW = Math.Round(pump.HP * 0.746);
                }

                dgPumpSchedule.Items.Refresh();
            }
        }

        private void UpdateLoadSummary()
        {
            if (_pumpSchedule.Count == 0) return;

            var totalWorking = _pumpSchedule.Sum(p => p.Working);
            var totalStandby = _pumpSchedule.Sum(p => p.Standby);
            var totalKW = _pumpSchedule.Sum(p => p.KW * p.Working);

            // Calculate running load (assuming 70% of total KW)
            double runningLoad = totalKW * 0.7;
            // Starting load is typically 1.75x running load
            double startingLoad = runningLoad * 1.75;
            // DG load includes 20% margin
            double dgLoad = startingLoad * 1.2;

            // Update UI text boxes
            txtNormalLoad.Text = $"{totalKW:F2} KW";
            txtRunningLoad.Text = $"{runningLoad:F2} KW";
            txtStartingLoad.Text = $"{startingLoad:F2} KW";
            txtDGLoad.Text = $"{dgLoad:F2} KW";
        }

        // ================================= FLOW CALCULATIONS =================================
        private void DelayedFlowCalculation(object sender, TextChangedEventArgs e)
        {
            // Debounce calculation
            var timer = new System.Windows.Threading.DispatcherTimer();
            timer.Interval = TimeSpan.FromMilliseconds(500);
            timer.Tick += (s, args) =>
            {
                timer.Stop();
                CalculateFlow();
            };
            timer.Start();
        }

        private void CalculateFlow_Click(object sender, RoutedEventArgs e)
        {
            CalculateFlow();
        }

        private void CalculateFlow()
        {
            try
            {
                if (!int.TryParse(txtSprinklers.Text, out int numberOfSprinklers) || numberOfSprinklers <= 0)
                {
                    // Don't show error during initialization
                    if (!_isLoadingFromExcel && !string.IsNullOrWhiteSpace(txtSprinklers.Text))
                        MessageBox.Show("⚠ Please enter a valid number of sprinklers", "Validation Error");
                    return;
                }

                if (!double.TryParse(txtFlow.Text, out double flowPerSprinkler) || flowPerSprinkler <= 0)
                {
                    if (!_isLoadingFromExcel && !string.IsNullOrWhiteSpace(txtFlow.Text))
                        MessageBox.Show("⚠ Please enter a valid flow per sprinkler", "Validation Error");
                    return;
                }

                // Calculate total flow
                double totalFlowLPM = numberOfSprinklers * flowPerSprinkler;
                double totalFlowM3S = totalFlowLPM / 60.0 / 1000.0;

                // Update UI
                txtTotalFlow.Text = $"{totalFlowLPM:F2} LPM";
                txtTotalFlowM3.Text = $"{totalFlowM3S:F6} m³/s";

                // Create detailed results for DataGrid
                _flowResults.Clear();
                var flowResults = new List<FlowResult>
                {
                    new FlowResult { Index = 1, Description = "Number of Sprinklers", Value = numberOfSprinklers, Unit = "Nos", Remarks = "Input" },
                    new FlowResult { Index = 2, Description = "Flow per Sprinkler", Value = flowPerSprinkler, Unit = "LPM", Remarks = "Input" },
                    new FlowResult { Index = 3, Description = "Total Flow (LPM)", Value = totalFlowLPM, Unit = "LPM", Remarks = "Calculated" },
                    new FlowResult { Index = 4, Description = "Total Flow (m³/s)", Value = totalFlowM3S, Unit = "m³/s", Remarks = "Calculated" },
                    new FlowResult { Index = 5, Description = "Total Flow (m³/hr)", Value = totalFlowLPM * 60 / 1000, Unit = "m³/hr", Remarks = "Calculated" },
                    new FlowResult { Index = 6, Description = "Hourly Water Requirement", Value = totalFlowLPM * 60, Unit = "Liters", Remarks = "For 1 hour operation" }
                };

                foreach (var result in flowResults)
                {
                    _flowResults.Add(result);
                }

                DataGridFlowCalc.Items.Refresh();
            }
            catch (Exception ex)
            {
                if (!_isLoadingFromExcel)
                    MessageBox.Show($"✗ Error: {ex.Message}", "Calculation Error");
            }
        }

        // ================================= EXCEL EXPORT =================================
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

                ExportToExcel_Click(null, null);

                // Reset flag after save
                _isAutoSave = false;
            };

            timer.Start();
        }


        private void ExportToExcel_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                // Save latest calculated values
                var pumpData = new Dictionary<string, string>
        {
            { "ProjectName", txtProjectName.Text },
            { "ProjectNumber", txtProjectNumber.Text },
            { "Date", dpDate.SelectedDate?.ToString("yyyy-MM-dd") ?? DateTime.Today.ToString("yyyy-MM-dd") },
            { "FlowRateLPM", txtFlowRateLPM.Text },
            { "Velocity", txtVelocity.Text },
            { "VerticalTravel", txtVerticalTravel.Text },
            { "PipeLength", txtPipeLength.Text },
            { "ResidualHead", txtResidualHead.Text },
            { "FrictionFactor", txtFrictionFactor.Text },
            { "SafetyFactor", txtSafetyFactor.Text },
            { "FlowM3S", txtFlowM3S.Text },
            { "PipeDiameterM", txtPipeDiameterM.Text },
            { "PipeDiameterMM", txtPipeDiameterMM.Text },
            { "SelectedDiameter", txtSelectedDiameter.Text },
            { "ActualVelocity", txtActualVelocity.Text },
            { "FrictionalHead", txtFrictionalHead.Text },
            { "TotalHead", txtTotalHead.Text },
            { "VelocityCheck", txtVelocityCheck.Text },
            { "NormalLoad", txtNormalLoad.Text },
            { "RunningLoad", txtRunningLoad.Text },
            { "StartingLoad", txtStartingLoad.Text },
            { "DGLoad", txtDGLoad.Text }
        };

                var flowData = new Dictionary<string, string>
        {
            { "Sprinklers", txtSprinklers.Text },
            { "Flow", txtFlow.Text },
            { "TotalFlow", txtTotalFlow.Text },
            { "TotalFlowM3", txtTotalFlowM3.Text }
        };

                ExcelTemplateBuilder.UpdateFireFightingSheet(
                    pumpData,
                    flowData,
                    _pumpSchedule.ToList(),
                    _flowResults.ToList()
                );

                // ✅ Show message & open Excel ONLY for manual click
                if (!_isAutoSave)
                {
                    MessageBox.Show(
                        "✅ All calculations are done.\nExcel will open now.",
                        "Export Successful",
                        MessageBoxButton.OK,
                        MessageBoxImage.Information
                    );

                    Process.Start(new ProcessStartInfo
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


        // ================================= NAVIGATION =================================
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