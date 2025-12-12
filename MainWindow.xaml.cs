using CompareWordDocuments.Helpers;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;

namespace CompareWordDocuments
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        private readonly MainViewModel _vm;

        public MainWindow()
        {
            InitializeComponent();

            // Restore settings on startup
            SettingsHelper.RestoreWindowSettings(this);

            _vm = new MainViewModel();
            DataContext = _vm;
        }

        protected override void OnClosing(System.ComponentModel.CancelEventArgs e)
        {
            // Save settings on close
            SettingsHelper.SaveWindowSettings(this);

            base.OnClosing(e);
        }

        // Double-click handling: delegate to ViewModel so business logic remains testable
        private async void ListView_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            try
            {
                if (_vm.SelectedItem == null)
                    return;


                // If both left and right are directories -> navigate
                if (_vm.SelectedItem.LeftIsDirectory && _vm.SelectedItem.RightIsDirectory                
                    && !string.IsNullOrWhiteSpace(_vm.SelectedItem.LeftFullPath)
                    && !string.IsNullOrWhiteSpace(_vm.SelectedItem.RightFullPath))
                {
                    // navigate into left directory (we choose left as base) — ViewModel implements navigation
                    await _vm.NavigateIntoAsync(_vm.SelectedItem.LeftFullPath, _vm.SelectedItem.RightFullPath);
                    return;
                }

                // If both are files -> compare
                if (!_vm.SelectedItem.LeftIsDirectory && !_vm.SelectedItem.RightIsDirectory
                    && !string.IsNullOrWhiteSpace(_vm.SelectedItem.LeftFullPath)
                    && !string.IsNullOrWhiteSpace(_vm.SelectedItem.RightFullPath))
                {
                    MainViewModel.CompareWithInterop(_vm.SelectedItem.LeftFullPath, _vm.SelectedItem.RightFullPath);
                    return;
                }
            }
            catch (Exception)
            {
                throw;
            }
        }
    }
}