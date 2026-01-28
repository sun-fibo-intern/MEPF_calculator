using MAK_MEPF_Calculator.ViewModels;
using OfficeOpenXml;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Input;

namespace MAK_MEPF_Calculator.Views
{
    public partial class PheCalculation : Window
    {
        public PheCalculation()
        {
            InitializeComponent();              // ✅ REQUIRED
            DataContext = new PHEViewModel();   // ✅ MVVM
        }
    }

    public class PHEViewModel : INotifyPropertyChanged
    {
        // Tab 1: Domestic & Flushing Pump Properties
        private double _dpFlowRate = 150;
        private double _dpPipeDiameter = 50;
        private double _dpHead = 108;
        private double _dpEfficiency = 0.6;
        private int _dpWorkingPumps = 1;
        private int _dpStandbyPumps = 1;

        private double _dpTotalWaterDemand = 14;
        private double _dpPumpingHours = 180;
        private double _dpWaterVelocity = 1.8;
        private double _dpFrictionFactor = 0.022;
        private double _dpSafetyFactor = 1.2;
        private double _dpVerticalTravel = 89.95;
        private double _dpTotalPipeLength = 169.95;
        private double _dpResidualHead = 5;

        // Tab 2: OWC Properties
        private double _totalBiodegradableWaste = 110;
        private ObservableCollection<OWCMachine> _owcMachines;

        // Tab 3: Rain Water Harvesting Properties
        private double _terraceArea = 269;
        private double _avgRainfall = 30;
        private double _runoffCoefficient = 0.9;
        private double _storageDays = 2;
        private double _proposedTankSize = 15;

        // Tab 4: Water Demand Properties
        private double _aDomestic = 27;
        private double _aFlushing = 14;
        private double _bDomestic = 42;
        private double _bFlushing = 21;
        private double _totalDomestic = 69;
        private double _totalFlushing = 35;
        private double _irrigation = 2;
        private double _swimmingPool = 3;
        private double _stpCapacity = 88;
        private double _treatedWater = 80;
        private double _totalWaterDemand = 109;

        // Commercial Water Demand
        private double _commercialDomestic = 2.5;
        private double _commercialFlushing = 3.2;
        private double _parkingDomestic = 4.5;
        private double _parkingFlushing = 6.5;
        private double _commercialStpCapacity = 14;
        private double _commercialTreatedWater = 13;
        private double _commercialTotalDemand = 17;

        // Results
        private double _dpFlowCumSec;
        private double _dpPipeDiameterM;
        private double _dpPipeDiameterMM;
        private double _dpFrictionalHead;
        private double _dpTotalHead;
        private double _dpPumpHP;
        private double _dpPumpKW;

        private double _rainWaterAvailable;
        private double _rainWaterStorage;

        // Excel Path and Auto-save flag
        private readonly string ExcelPath;
        private bool _isAutoSave = false;

        // Commands
        public ICommand CalculateDPCommand { get; }
        public ICommand CalculateRainWaterCommand { get; }
        public ICommand LoadFromExcelCommand { get; }
        public ICommand SaveToExcelCommand { get; }
        public ICommand ExportToExcelCommand { get; }
        public ICommand CalculateAllCommand { get; }
        public ICommand BackToMainCommand { get; }

        public PHEViewModel()
        {
            // Initialize Excel path
            ExcelPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                                    "MAK_MEPF_Calculator.xlsx");

            // Initialize commands
            CalculateDPCommand = new RelayCommand(CalculateDomesticPump);
            CalculateRainWaterCommand = new RelayCommand(CalculateRainWater);
            LoadFromExcelCommand = new RelayCommand(LoadFromExcel);
            SaveToExcelCommand = new RelayCommand(ExecuteSaveToExcel);
            ExportToExcelCommand = new RelayCommand(ExecuteExportToExcel);
            CalculateAllCommand = new RelayCommand(ExecuteCalculateAll);
            BackToMainCommand = new RelayCommand(BackToMain);

            InitializeOWCMachines();
            CalculateDomesticPump();
            CalculateRainWater();
        }

        #region Properties

        // Tab 1: Domestic & Flushing Pump Properties
        public double DpFlowRate
        {
            get => _dpFlowRate;
            set { _dpFlowRate = value; OnPropertyChanged(nameof(DpFlowRate)); }
        }

        public double DpPipeDiameter
        {
            get => _dpPipeDiameter;
            set { _dpPipeDiameter = value; OnPropertyChanged(nameof(DpPipeDiameter)); }
        }

        public double DpHead
        {
            get => _dpHead;
            set { _dpHead = value; OnPropertyChanged(nameof(DpHead)); }
        }

        public double DpEfficiency
        {
            get => _dpEfficiency;
            set { _dpEfficiency = value; OnPropertyChanged(nameof(DpEfficiency)); }
        }

        public int DpWorkingPumps
        {
            get => _dpWorkingPumps;
            set { _dpWorkingPumps = value; OnPropertyChanged(nameof(DpWorkingPumps)); }
        }

        public int DpStandbyPumps
        {
            get => _dpStandbyPumps;
            set { _dpStandbyPumps = value; OnPropertyChanged(nameof(DpStandbyPumps)); }
        }

        public double DpTotalWaterDemand
        {
            get => _dpTotalWaterDemand;
            set { _dpTotalWaterDemand = value; OnPropertyChanged(nameof(DpTotalWaterDemand)); }
        }

        public double DpPumpingHours
        {
            get => _dpPumpingHours;
            set { _dpPumpingHours = value; OnPropertyChanged(nameof(DpPumpingHours)); }
        }

        public double DpWaterVelocity
        {
            get => _dpWaterVelocity;
            set { _dpWaterVelocity = value; OnPropertyChanged(nameof(DpWaterVelocity)); }
        }

        public double DpFrictionFactor
        {
            get => _dpFrictionFactor;
            set { _dpFrictionFactor = value; OnPropertyChanged(nameof(DpFrictionFactor)); }
        }

        public double DpSafetyFactor
        {
            get => _dpSafetyFactor;
            set { _dpSafetyFactor = value; OnPropertyChanged(nameof(DpSafetyFactor)); }
        }

        public double DpVerticalTravel
        {
            get => _dpVerticalTravel;
            set { _dpVerticalTravel = value; OnPropertyChanged(nameof(DpVerticalTravel)); }
        }

        public double DpTotalPipeLength
        {
            get => _dpTotalPipeLength;
            set { _dpTotalPipeLength = value; OnPropertyChanged(nameof(DpTotalPipeLength)); }
        }

        public double DpResidualHead
        {
            get => _dpResidualHead;
            set { _dpResidualHead = value; OnPropertyChanged(nameof(DpResidualHead)); }
        }

        // Results
        public double DpFlowCumSec
        {
            get => _dpFlowCumSec;
            set { _dpFlowCumSec = value; OnPropertyChanged(nameof(DpFlowCumSec)); }
        }

        public double DpPipeDiameterM
        {
            get => _dpPipeDiameterM;
            set { _dpPipeDiameterM = value; OnPropertyChanged(nameof(DpPipeDiameterM)); }
        }

        public double DpPipeDiameterMM
        {
            get => _dpPipeDiameterMM;
            set { _dpPipeDiameterMM = value; OnPropertyChanged(nameof(DpPipeDiameterMM)); }
        }

        public double DpFrictionalHead
        {
            get => _dpFrictionalHead;
            set { _dpFrictionalHead = value; OnPropertyChanged(nameof(DpFrictionalHead)); }
        }

        public double DpTotalHead
        {
            get => _dpTotalHead;
            set { _dpTotalHead = value; OnPropertyChanged(nameof(DpTotalHead)); }
        }

        public double DpPumpHP
        {
            get => _dpPumpHP;
            set { _dpPumpHP = value; OnPropertyChanged(nameof(DpPumpHP)); }
        }

        public double DpPumpKW
        {
            get => _dpPumpKW;
            set { _dpPumpKW = value; OnPropertyChanged(nameof(DpPumpKW)); }
        }

        // Tab 2: OWC Properties
        public double TotalBiodegradableWaste
        {
            get => _totalBiodegradableWaste;
            set { _totalBiodegradableWaste = value; OnPropertyChanged(nameof(TotalBiodegradableWaste)); }
        }

        public ObservableCollection<OWCMachine> OWCMachines
        {
            get => _owcMachines;
            set { _owcMachines = value; OnPropertyChanged(nameof(OWCMachines)); }
        }

        // Tab 3: Rain Water Properties
        public double TerraceArea
        {
            get => _terraceArea;
            set { _terraceArea = value; OnPropertyChanged(nameof(TerraceArea)); }
        }

        public double AvgRainfall
        {
            get => _avgRainfall;
            set { _avgRainfall = value; OnPropertyChanged(nameof(AvgRainfall)); }
        }

        public double RunoffCoefficient
        {
            get => _runoffCoefficient;
            set { _runoffCoefficient = value; OnPropertyChanged(nameof(RunoffCoefficient)); }
        }

        public double StorageDays
        {
            get => _storageDays;
            set { _storageDays = value; OnPropertyChanged(nameof(StorageDays)); }
        }

        public double ProposedTankSize
        {
            get => _proposedTankSize;
            set { _proposedTankSize = value; OnPropertyChanged(nameof(ProposedTankSize)); }
        }

        public double RainWaterAvailable
        {
            get => _rainWaterAvailable;
            set { _rainWaterAvailable = value; OnPropertyChanged(nameof(RainWaterAvailable)); }
        }

        public double RainWaterStorage
        {
            get => _rainWaterStorage;
            set { _rainWaterStorage = value; OnPropertyChanged(nameof(RainWaterStorage)); }
        }

        // Tab 4: Water Demand Properties
        public double ADomestic
        {
            get => _aDomestic;
            set { _aDomestic = value; OnPropertyChanged(nameof(ADomestic)); }
        }

        public double AFlushing
        {
            get => _aFlushing;
            set { _aFlushing = value; OnPropertyChanged(nameof(AFlushing)); }
        }

        public double BDomestic
        {
            get => _bDomestic;
            set { _bDomestic = value; OnPropertyChanged(nameof(BDomestic)); }
        }

        public double BFlushing
        {
            get => _bFlushing;
            set { _bFlushing = value; OnPropertyChanged(nameof(BFlushing)); }
        }

        public double TotalDomestic
        {
            get => _totalDomestic;
            set { _totalDomestic = value; OnPropertyChanged(nameof(TotalDomestic)); }
        }

        public double TotalFlushing
        {
            get => _totalFlushing;
            set { _totalFlushing = value; OnPropertyChanged(nameof(TotalFlushing)); }
        }

        public double Irrigation
        {
            get => _irrigation;
            set { _irrigation = value; OnPropertyChanged(nameof(Irrigation)); }
        }

        public double SwimmingPool
        {
            get => _swimmingPool;
            set { _swimmingPool = value; OnPropertyChanged(nameof(SwimmingPool)); }
        }

        public double STPCapacity
        {
            get => _stpCapacity;
            set { _stpCapacity = value; OnPropertyChanged(nameof(STPCapacity)); }
        }

        public double TreatedWater
        {
            get => _treatedWater;
            set { _treatedWater = value; OnPropertyChanged(nameof(TreatedWater)); }
        }

        public double TotalWaterDemand
        {
            get => _totalWaterDemand;
            set { _totalWaterDemand = value; OnPropertyChanged(nameof(TotalWaterDemand)); }
        }

        public double CommercialDomestic
        {
            get => _commercialDomestic;
            set { _commercialDomestic = value; OnPropertyChanged(nameof(CommercialDomestic)); }
        }

        public double CommercialFlushing
        {
            get => _commercialFlushing;
            set { _commercialFlushing = value; OnPropertyChanged(nameof(CommercialFlushing)); }
        }

        public double ParkingDomestic
        {
            get => _parkingDomestic;
            set { _parkingDomestic = value; OnPropertyChanged(nameof(ParkingDomestic)); }
        }

        public double ParkingFlushing
        {
            get => _parkingFlushing;
            set { _parkingFlushing = value; OnPropertyChanged(nameof(ParkingFlushing)); }
        }

        public double CommercialSTPCapacity
        {
            get => _commercialStpCapacity;
            set { _commercialStpCapacity = value; OnPropertyChanged(nameof(CommercialSTPCapacity)); }
        }

        public double CommercialTreatedWater
        {
            get => _commercialTreatedWater;
            set { _commercialTreatedWater = value; OnPropertyChanged(nameof(CommercialTreatedWater)); }
        }

        public double CommercialTotalDemand
        {
            get => _commercialTotalDemand;
            set { _commercialTotalDemand = value; OnPropertyChanged(nameof(CommercialTotalDemand)); }
        }

        #endregion

        private void InitializeOWCMachines()
        {
            OWCMachines = new ObservableCollection<OWCMachine>
            {
                new OWCMachine(1, "OWC 120", 50, 8, 400, 8, 16, 11.94, 34, 3),
                new OWCMachine(2, "Select", 0, 4, 0, 0, 0, 0.00, 0, 0),
                new OWCMachine(3, "Select", 0, 6, 0, 0, 0, 0.00, 0, 0),
                new OWCMachine(4, "Select", 0, 0, 0, 0, 0, 0.00, 0, 0),
                new OWCMachine(5, "Select", 0, 0, 0, 0, 0, 0.00, 0, 0),
                new OWCMachine(6, "Select", 0, 0, 0, 0, 0, 0.00, 0, 0),
                new OWCMachine(7, "Select", 0, 0, 0, 0, 0, 0.00, 0, 0),
                new OWCMachine(8, "Select", 0, 0, 0, 0, 0, 0.00, 0, 0)
            };
        }

        private void ExecuteCalculateAll()
        {
            try
            {
                CalculateDomesticPump();
                CalculateRainWater();

                // Show ONLY the message box, don't open Excel
                MessageBox.Show(
                    "✅ All PHE calculations are completed.",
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

        private void BackToMain()
        {
            // Find and close the current PHE window
            var currentWindow = Application.Current.Windows.OfType<Window>()
                .FirstOrDefault(w => w.DataContext == this);

            if (currentWindow != null)
            {
                // Show main window
                MainWindow mainWindow = new MainWindow();
                mainWindow.Show();

                // Close current window
                currentWindow.Close();
            }
        }

        private void CalculateDomesticPump()
        {
            try
            {
                // DP Pump calculations
                DpFlowCumSec = DpFlowRate / 60000.0; // LPM to m³/s
                DpPipeDiameterM = DpPipeDiameter / 1000.0;

                // Pump Power Calculation: HP = (Q × H × ρ × g) / (η × 746)
                // Where: Q in m³/s, H in m, ρ = 1000 kg/m³, g = 9.81 m/s²
                double pumpPowerWatts = DpFlowCumSec * DpHead * 1000 * 9.81 / DpEfficiency;
                DpPumpHP = pumpPowerWatts / 746;
                DpPumpKW = pumpPowerWatts / 1000;

                // FP Pump calculations
                double flowRateCumSec = DpTotalWaterDemand * 1000 / (DpPumpingHours * 3600); // cum/s

                // Pipe diameter calculation: Q = A × v => A = Q/v => d = √(4Q/(πv))
                double area = flowRateCumSec / DpWaterVelocity;
                DpPipeDiameterMM = Math.Sqrt(4 * area / Math.PI) * 1000;
                DpPipeDiameterM = DpPipeDiameterMM / 1000;

                // Calculate frictional head: Hf = f × (L/D) × (v²/2g)
                double g = 9.81;
                DpFrictionalHead = DpFrictionFactor * (DpTotalPipeLength / DpPipeDiameterM) *
                                  Math.Pow(DpWaterVelocity, 2) / (2 * g);

                // Calculate total head: H = Hv + Hf + Hr
                DpTotalHead = DpVerticalTravel + DpFrictionalHead + DpResidualHead;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error in calculation: {ex.Message}", "Calculation Error",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void CalculateRainWater()
        {
            try
            {
                // Rain water calculation: Q = Area × Rainfall × Runoff Coefficient
                // Convert mm to m: 1 mm = 0.001 m
                RainWaterAvailable = TerraceArea * (AvgRainfall / 1000) * RunoffCoefficient;
                RainWaterStorage = RainWaterAvailable * StorageDays;
                ProposedTankSize = Math.Ceiling(RainWaterStorage); // Round up to nearest integer
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error in rain water calculation: {ex.Message}", "Calculation Error",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void LoadFromExcel()
        {
            try
            {
                string filePath = ExcelPath;
                if (!File.Exists(filePath))
                {
                    MessageBox.Show("Excel file not found. Please save data first.", "File Not Found",
                        MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                ExcelPackage.LicenseContext = OfficeOpenXml.LicenseContext.NonCommercial;
                using (var package = new ExcelPackage(new FileInfo(filePath)))
                {
                    var sheet = package.Workbook.Worksheets["PHE"];
                    if (sheet != null)
                    {
                        // Load Domestic Pump data
                        DpFlowRate = sheet.Cells["B2"].GetValue<double>();
                        DpPipeDiameter = sheet.Cells["B3"].GetValue<double>();
                        DpHead = sheet.Cells["B4"].GetValue<double>();
                        DpEfficiency = sheet.Cells["B5"].GetValue<double>();
                        DpWorkingPumps = sheet.Cells["B8"].GetValue<int>();
                        DpStandbyPumps = sheet.Cells["D8"].GetValue<int>();

                        // Load FP Pump data
                        DpTotalWaterDemand = sheet.Cells["B12"].GetValue<double>();
                        DpPumpingHours = sheet.Cells["B13"].GetValue<double>();
                        DpWaterVelocity = sheet.Cells["B14"].GetValue<double>();
                        DpFrictionFactor = sheet.Cells["B18"].GetValue<double>();
                        DpSafetyFactor = sheet.Cells["B19"].GetValue<double>();
                        DpVerticalTravel = sheet.Cells["B17"].GetValue<double>();
                        DpTotalPipeLength = sheet.Cells["B18"].GetValue<double>();
                        DpResidualHead = sheet.Cells["B19"].GetValue<double>();

                        // Load Rain Water data
                        TerraceArea = sheet.Cells["B50"].GetValue<double>();
                        AvgRainfall = sheet.Cells["B51"].GetValue<double>();
                        RunoffCoefficient = sheet.Cells["B52"].GetValue<double>();
                        StorageDays = sheet.Cells["B55"].GetValue<double>();

                        // Load Water Demand data
                        ADomestic = sheet.Cells["B65"].GetValue<double>();
                        AFlushing = sheet.Cells["B66"].GetValue<double>();
                        BDomestic = sheet.Cells["B70"].GetValue<double>();
                        BFlushing = sheet.Cells["B71"].GetValue<double>();
                        TotalDomestic = sheet.Cells["B76"].GetValue<double>();
                        TotalFlushing = sheet.Cells["B77"].GetValue<double>();
                        Irrigation = sheet.Cells["B78"].GetValue<double>();
                        SwimmingPool = sheet.Cells["B79"].GetValue<double>();
                        STPCapacity = sheet.Cells["B80"].GetValue<double>();
                        TreatedWater = sheet.Cells["B81"].GetValue<double>();
                        TotalWaterDemand = sheet.Cells["B82"].GetValue<double>();

                        // Load Commercial Water Demand
                        CommercialDomestic = sheet.Cells["B90"].GetValue<double>();
                        CommercialFlushing = sheet.Cells["B91"].GetValue<double>();
                        ParkingDomestic = sheet.Cells["B92"].GetValue<double>();
                        ParkingFlushing = sheet.Cells["B93"].GetValue<double>();
                        CommercialSTPCapacity = sheet.Cells["B94"].GetValue<double>();
                        CommercialTreatedWater = sheet.Cells["B95"].GetValue<double>();
                        CommercialTotalDemand = sheet.Cells["B96"].GetValue<double>();

                        // Trigger calculations
                        CalculateDomesticPump();
                        CalculateRainWater();

                        MessageBox.Show("Data loaded successfully from Excel!", "Success",
                            MessageBoxButton.OK, MessageBoxImage.Information);
                    }
                    else
                    {
                        MessageBox.Show("PHE sheet not found in Excel file.", "Sheet Not Found",
                            MessageBoxButton.OK, MessageBoxImage.Warning);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading from Excel: {ex.Message}", "Load Error",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void ExecuteSaveToExcel()
        {
            try
            {
                // Perform calculations first
                CalculateDomesticPump();
                CalculateRainWater();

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

        private void ExecuteExportToExcel()
        {
            // This can be an alias for SaveToExcel or have different behavior
            ExecuteSaveToExcel();
        }

        private void SaveToExcel()
        {
            try
            {
                // Make sure the ExcelTemplateBuilder class exists in your Helpers namespace
                if (!_isAutoSave) // Only use TemplateBuilder for manual saves
                {
                    Helpers.ExcelTemplateBuilder.UpdatePHESheet(this);
                }
                else
                {
                    // For auto-save, use direct save without opening Excel
                    SaveToExcelDirect();
                }
            }
            catch (Exception ex)
            {
                if (!_isAutoSave)
                {
                    MessageBox.Show(
                        $"❌ Error saving to Excel: {ex.Message}",
                        "Save Error",
                        MessageBoxButton.OK,
                        MessageBoxImage.Error
                    );
                }
            }
        }

        private void SaveToExcelDirect()
        {
            try
            {
                // Direct save logic similar to your HVAC code
                // You would need to implement this based on your ExcelTemplateBuilder.UpdatePHESheet logic
                // For now, just call the existing method
                Helpers.ExcelTemplateBuilder.UpdatePHESheet(this);
            }
            catch
            {
                // Silent fail for auto-save
            }
        }

        public event PropertyChangedEventHandler PropertyChanged;
        protected virtual void OnPropertyChanged(string propertyName)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }
    }

    public class OWCMachine
    {
        public int SrNo { get; set; }
        public string Model { get; set; }
        public double BatchCapacity { get; set; }
        public int BatchesPerDay { get; set; }
        public double DailyCapacity { get; set; }
        public int UnitsConsumed { get; set; }
        public double HP { get; set; }
        public double KW { get; set; }
        public double AreaSqFt { get; set; }
        public double AreaSqM { get; set; }

        public OWCMachine(int srNo, string model, double batchCapacity, int batchesPerDay,
                         double dailyCapacity, int unitsConsumed, double hp, double kw,
                         double areaSqFt, double areaSqM)
        {
            SrNo = srNo;
            Model = model;
            BatchCapacity = batchCapacity;
            BatchesPerDay = batchesPerDay;
            DailyCapacity = dailyCapacity;
            UnitsConsumed = unitsConsumed;
            HP = hp;
            KW = kw;
            AreaSqFt = areaSqFt;
            AreaSqM = areaSqM;
        }
    }
}