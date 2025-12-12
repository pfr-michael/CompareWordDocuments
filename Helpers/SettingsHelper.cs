using System.Windows;

namespace CompareWordDocuments.Helpers
{
    public static class SettingsHelper
    {
        /// <summary>
        /// Restores window size, location and state from user settings.
        /// </summary>
        /// <param name="window">Window to restore coordinates</param>
        public static void RestoreWindowSettings(Window window)
        {
            // Prevent invalid values (e.g., on first app start)
            double left = Properties.Settings.Default.WindowLeft;
            double top = Properties.Settings.Default.WindowTop;
            double width = Properties.Settings.Default.WindowWidth > 0 ? Properties.Settings.Default.WindowWidth : window.Width;
            double height = Properties.Settings.Default.WindowHeight > 0 ? Properties.Settings.Default.WindowHeight : window.Height;

            // Validate window position
            double workAreaWidth = SystemParameters.WorkArea.Width;
            double workAreaHeight = SystemParameters.WorkArea.Height;

            if (width > workAreaWidth)
            {
                width = workAreaWidth;
            }
            if (height > workAreaHeight)
            {
                height = workAreaHeight;
            }
            if (left + width > workAreaWidth)
            {
                left = workAreaWidth - width;
            }
            if (top + height > workAreaHeight)
            {
                top = workAreaHeight - height;
            }

            window.Width = Properties.Settings.Default.WindowWidth;
            window.Height = Properties.Settings.Default.WindowHeight;
            window.Left = left;
            window.Top = top;

            // Restore window state
            if (Enum.TryParse(Properties.Settings.Default.WindowState, out WindowState state))
            {
                window.WindowState = state;
            }
        }

        /// <summary>
        /// Stores window size, location and state into user settings.
        /// </summary>
        /// <param name="window">Window to save coordinates</param>
        public static void SaveWindowSettings(Window window)
        {
            // Only save settings if the window is not minimized
            WindowState state = window.WindowState == WindowState.Minimized ? WindowState.Normal : window.WindowState;

            Properties.Settings.Default.WindowState = state.ToString();

            // Save size only if window is not maximized
            if (state != WindowState.Maximized)
            {
                Properties.Settings.Default.WindowWidth = window.Width;
                Properties.Settings.Default.WindowHeight = window.Height;
                Properties.Settings.Default.WindowTop = window.Top;
                Properties.Settings.Default.WindowLeft = window.Left;
            }

            Properties.Settings.Default.Save();
        }
    }
}
