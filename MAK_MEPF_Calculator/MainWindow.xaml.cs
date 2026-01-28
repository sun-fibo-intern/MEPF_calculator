using MAK_MEPF_Calculator.ViewModels;
using MAK_MEPF_Calculator.Views;
using System.Windows;

namespace MAK_MEPF_Calculator
{
    public partial class MainWindow : Window
    {
        public MainWindow()
        {
            InitializeComponent();
        }

        // 🔹 CCTV Button – Opens the Combined Calculator Window (Storage + UPS + Battery)
        private void Cctv_Click(object sender, RoutedEventArgs e)
        {
            var combinedWindow = new CombinedCalculatorWindow();
            combinedWindow.Show();
            this.Close();
        }

        // 🔹 ELECTRICAL Button – Opens Electrical Calculations window
        private void btnElectrical_Click(object sender, RoutedEventArgs e)
        {
            var electricalWindow = new ElectricalCalculationWindow();
            electricalWindow.Show();
            this.Close();
        }

        // 🔹 FIRE FIGHTING Button – Opens FireFighting window
        private void btnFire_Click(object sender, RoutedEventArgs e)
        {
            var fireWindow = new FireFighting();
            fireWindow.Show();
            this.Close();
        }

        // 🔹 HVAC Button – Opens HVAC calculation window
        private void btnHVAC_Click(object sender, RoutedEventArgs e)
        {
            var hvacWindow = new HvacCalculation();
            hvacWindow.Show();
            this.Close();
        }

        // 🔹 PHE Button – Opens Plumbing & Water Calculation window
        private void btnPHE_Click(object sender, RoutedEventArgs e)
        {
            var pheWindow = new PheCalculation();
            pheWindow.DataContext = new PHEViewModel();
            pheWindow.Show();
            this.Close();
        }

        // 🔹 UPS Button – Shortcut to the same CombinedCalculatorWindow
        private void btnUPS_Click(object sender, RoutedEventArgs e)
        {
            var combinedWindow = new CombinedCalculatorWindow();
            combinedWindow.Show();
            this.Close();
        }

        // 🔹 This method seems to be a duplicate of btnElectrical_Click
        // You can either remove it or keep it as an alternative
        private void Button_Click_1(object sender, RoutedEventArgs e)
        {
            // This is doing the same as btnElectrical_Click
            // You can either remove this method or change it to something else
            var electricalWindow = new ElectricalCalculationWindow();
            electricalWindow.Show();
            this.Close();
        }
    }
}