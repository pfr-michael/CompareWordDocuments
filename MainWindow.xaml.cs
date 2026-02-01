using CompareWordDocuments.Helpers;
using System.Windows;
using System.Windows.Input;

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

            // Subscribe to ViewModel focus request
            _vm.ListViewFocusRequested += OnListViewFocusRequested;
        }

        protected override void OnClosing(System.ComponentModel.CancelEventArgs e)
        {
            // Unsubscribe to avoid leaks
            if (_vm != null)
            {
                _vm.ListViewFocusRequested -= OnListViewFocusRequested;
            }

            // Save settings on close
            SettingsHelper.SaveWindowSettings(this);

            base.OnClosing(e);
        }

        // Double-click handling: delegate to ViewModel so business logic remains testable
        private async void ListView_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            try
            {
                Models.FileItem? item = _vm.SelectedItem;
                if (item == null)
                {
                    return;
                }

                // If both left and right are directories -> navigate
                if (item.CurrIsDirectory                
                    && !string.IsNullOrWhiteSpace(item.CurrFullPath))
                {
                    // navigate into left directory (we choose left as base) — ViewModel implements navigation
                    await _vm.NavigateIntoAsync(item.CurrFullPath);
                    return;
                }

                // If both are files -> compare
                if (!item.CurrIsDirectory)
                {
                    MainViewModel.CompareWithInterop(item);
                    return;
                }
            }
            catch (Exception)
            {
                throw;
            }
        }

        // Handle Enter and Backspace on the ListView.
        // Enter: same action as double-click (navigate into dir or compare files)
        // Backspace: execute DirUpCommand
        private async void ListView_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.Key == Key.Enter)
                {
                    e.Handled = true;

                    Models.FileItem? item = _vm.SelectedItem;
                    if (item == null)
                    {
                        return;
                    }

                    if (item.CurrIsDirectory
                        && !string.IsNullOrWhiteSpace(item.CurrFullPath))
                    {
                        await _vm.NavigateIntoAsync(item.CurrFullPath);
                        return;
                    }

                    if (!item.CurrIsDirectory)
                    {
                        MainViewModel.CompareWithInterop(item);
                        return;
                    }
                }
                else if (e.Key == Key.Back)
                {
                    e.Handled = true;
                    if (_vm?.DirUpCommand?.CanExecute(null) == true)
                    {
                        _vm.DirUpCommand.Execute(null);
                    }
                }
            }
            catch (Exception)
            {
                throw;
            }
        }

        // Called when ViewModel requests the ListView to receive focus.
        private void OnListViewFocusRequested()
        {
            Dispatcher.Invoke(() =>
            {
                ListViewMain.Focus();
                Keyboard.Focus(ListViewMain);

                if (ListViewMain.SelectedItem != null)
                {
                    ListViewMain.ScrollIntoView(ListViewMain.SelectedItem);
                }
            });
        }

    }
}