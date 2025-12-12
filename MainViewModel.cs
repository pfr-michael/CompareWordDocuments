using CompareWordDocuments.Helpers;
using CompareWordDocuments.Models;
using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Media;
using System.Xml.Linq;
using Word = Microsoft.Office.Interop.Word;

namespace CompareWordDocuments
{
    public class MainViewModel : INotifyPropertyChanged
    {
        public event PropertyChangedEventHandler? PropertyChanged;

        // Collection bound to the ListView in the view.
        public ObservableCollection<FileItem> Items { get; } = [];

        private FileItem? _selectedItem;
        public FileItem? SelectedItem
        {
            get => _selectedItem;
            set 
            { 
                _selectedItem = value; 
                OnPropertyChanged(); 
            }
        }

        private string? _leftPath;
        /// <summary>
        /// Left (old) path shown in the UI.
        /// Setting this triggers a refresh of the listing.
        /// </summary>
        public string? LeftPath
        {
            get => _leftPath;
            set 
            { 
                _leftPath = value; 
                OnPropertyChanged(); 
                RefreshListing(); 
            }
        }

        private string? _rightPath;
        /// <summary>
        /// Right (new) path shown in the UI.
        /// Setting this triggers a refresh of the listing.
        /// </summary>
        public string? RightPath
        {
            get => _rightPath;
            set 
            { 
                _rightPath = value; 
                OnPropertyChanged(); 
                RefreshListing(); 
            }
        }

        private string _subPath = ".";
        public string SubPath
        {
            get => _subPath;
            set 
            { 
                _subPath = value; 
                OnPropertyChanged(); 
                RefreshListing(); 
            }
        }

        public RelayCommand BrowseLeftCommand { get; }
        public RelayCommand BrowseRightCommand { get; }

        public MainViewModel()
        {
            BrowseLeftCommand = new RelayCommand(_ => BrowseLeft());
            BrowseRightCommand = new RelayCommand(_ => BrowseRight());
            LoadSettings();
        }

        protected void OnPropertyChanged([CallerMemberName] string? propertyName = null)
            => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));

        // Load folder from settings.
        private void LoadSettings()
        {
            string path = Properties.Settings.Default.LeftPath;
            if (!string.IsNullOrWhiteSpace(path) && Directory.Exists(path))
            {
                LeftPath = path;
            }
            else
            {
                LeftPath = null;
            }
            
            path = Properties.Settings.Default.RightPath;
            if (!string.IsNullOrWhiteSpace(path) && Directory.Exists(path))
            {
                RightPath = path;
            }
            else
            {
                RightPath = null;
            }
        }

        // Open folder browser for left side.
        private void BrowseLeft()
        {
            string? folder = LeftPath;
            if (string.IsNullOrEmpty(folder))
            {
                folder = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            }

            OpenFolderDialog dlg = new()
            {
                Title = "Select left directory",
                InitialDirectory = folder
            };

            if (dlg.ShowDialog() == true)
            {
                if (!string.IsNullOrWhiteSpace(RightPath) && RightPath == dlg.FolderName)
                {
                    MessageBox.Show("Die Verzeichnisse dürfen nicht gleich sein!", "Fehler", MessageBoxButton.OK, MessageBoxImage.Error);
                }
                else
                {
                    LeftPath = dlg.FolderName;
                    Properties.Settings.Default.LeftPath = LeftPath;
                }
            }
        }

        // Open folder browser for right side.
        private void BrowseRight()
        {
            string? folder = RightPath;
            if (string.IsNullOrEmpty(folder))
            {
                folder = LeftPath;
            }

            if (string.IsNullOrEmpty(folder))
            {
                folder = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            }

            OpenFolderDialog dlg = new()
            {
                Title = "Select right directory",
                InitialDirectory = folder
            };

            if (dlg.ShowDialog() == true)
            {
                if (!string.IsNullOrWhiteSpace(LeftPath) && LeftPath == dlg.FolderName)
                {
                    MessageBox.Show("Die Verzeichnisse dürfen nicht gleich sein!", "Fehler", MessageBoxButton.OK, MessageBoxImage.Error);
                }
                else
                {
                    RightPath = dlg.FolderName;
                    Properties.Settings.Default.RightPath = RightPath;
                }
            }
        }

        /// <summary>
        /// Refresh the Items collection using the current LeftPath and RightPath.
        /// Only directories and .docx files are included. Directories come first then files, both alphabetically.
        /// </summary>
        private void RefreshListing()
        {
            // If both paths are not set, clear the list.
            if (string.IsNullOrWhiteSpace(LeftPath) || string.IsNullOrWhiteSpace(RightPath))
            {
                Items.Clear();
                return;
            }

            try
            {
                string? subPath = SubPath == "." ? "" : SubPath;

                // Enumerate left entries (directories + .docx)
                var leftEntries = SafeEnumerate(Path.Combine(LeftPath, subPath))
                    .Where(p => Directory.Exists(p) || string.Equals(Path.GetExtension(p), ".docx", StringComparison.OrdinalIgnoreCase))
                    .Select(p => new { Path = p, IsDir = Directory.Exists(p) });

                // Enumerate right entries (directories + .docx)
                var rightEntries = SafeEnumerate(Path.Combine(RightPath, subPath))
                    .Where(p => Directory.Exists(p) || string.Equals(Path.GetExtension(p), ".docx", StringComparison.OrdinalIgnoreCase))
                    .Select(p => new { Path = p, IsDir = Directory.Exists(p) });

                // Build lookup dictionaries keyed by name (case-insensitive)
                var leftDict = leftEntries.ToDictionary(e => Path.GetFileName(e.Path), e => e, StringComparer.OrdinalIgnoreCase);
                var rightDict = rightEntries.ToDictionary(e => Path.GetFileName(e.Path), e => e, StringComparer.OrdinalIgnoreCase);

                var allNames = leftDict.Keys.Union(rightDict.Keys, StringComparer.OrdinalIgnoreCase)                    
                    .OrderBy(n => n, StringComparer.OrdinalIgnoreCase)
                    .ToList();

                var temp = new List<FileItem>();

                if (SubPath != ".")
                {
                    var item = new FileItem
                    {
                        LeftDisplayName = "..",
                        LeftFullPath = Path.GetDirectoryName(Path.Combine(LeftPath, subPath)),
                        LeftIsDirectory = true,

                        RightDisplayName = "..",
                        RightFullPath = Path.GetDirectoryName(Path.Combine(RightPath, subPath)),
                        RightIsDirectory = true
                    };
                    temp.Add(item);
                }

                foreach (var name in allNames)
                {
                    leftDict.TryGetValue(name, out var leftValue);
                    rightDict.TryGetValue(name, out var rightValue);

                    var leftIsDir = leftValue != null && leftValue.IsDir;
                    var rightIsDir = rightValue != null && rightValue.IsDir;

                    var isDir = leftIsDir || rightIsDir;

                    var item = new FileItem
                    {
                        LeftDisplayName = leftValue != null ? name : string.Empty,
                        LeftFullPath = leftValue?.Path,
                        LeftIsDirectory = leftIsDir,

                        RightDisplayName = rightValue != null ? name : string.Empty,
                        RightFullPath = rightValue?.Path,
                        RightIsDirectory = rightIsDir
                    };

                    temp.Add(item);
                }

                // Sort: directories first, then files, both alphabetically
                var ordered = temp.OrderByDescending(i => (i.LeftIsDirectory || i.RightIsDirectory))
                                  .ThenBy(i => (i.LeftDisplayName ?? i.RightDisplayName), StringComparer.OrdinalIgnoreCase)
                                  .ToList();

                Items.Clear();
                foreach (var item in ordered)
                {
                    Items.Add(item);
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine(ex);
                Items.Clear();
            }
        }

        // Helper to enumerate filesystem entries with safe error handling.
        private static IEnumerable<string> SafeEnumerate(string path)
        {
            try
            {
                return Directory.EnumerateFileSystemEntries(path);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Failed to enumerate " + path + ": " + ex.Message);
                return [];
            }
        }

        /// <summary>
        /// Navigate into the provided directory on both side.
        /// This sets the OffsetPath and refreshes the listing.
        /// </summary>
        public Task NavigateIntoAsync(string leftPath, string rightPath)
        {
            if (string.IsNullOrWhiteSpace(leftPath) || string.IsNullOrWhiteSpace(rightPath))
            {
                return Task.CompletedTask;
            }

            if (LeftPath is null || RightPath is null)
            {
                return Task.CompletedTask;
            }

            if (Directory.Exists(leftPath) && Directory.Exists(rightPath))
            {
                SubPath = Path.GetRelativePath(LeftPath, leftPath);
            }

            return Task.CompletedTask;
        }

        /// <summary>
        /// Compare two files using Word Interop if available. Falls back to opening both files if Interop fails.
        /// </summary>
        public static void CompareWithInterop(string leftFile, string rightFile)
        {
            Word.Application? app = null;
            Word.Document? docLeft = null;
            Word.Document? docRight = null;
            Word.Document? comparisonDoc = null;

            try
            {
                // Start Word Application
                app = new Word.Application
                {
                    Visible = false
                };

                // Open both documents
                object readOnly = true;

                docLeft = app.Documents.Open(leftFile, ReadOnly: readOnly);
                docRight = app.Documents.Open(rightFile, ReadOnly: readOnly);

                // Compare documents
                //docLeft.Compare(
                //    Name: rightFile,
                //    AuthorName: "AutoCompare",
                //    CompareTarget: Word.WdCompareTarget.wdCompareTargetNew
                //);
                comparisonDoc = app.CompareDocuments(
                    OriginalDocument: docLeft, 
                    RevisedDocument: docRight, 
                    Destination: Word.WdCompareDestination.wdCompareDestinationNew, 
                    RevisedAuthor: "My Comparison", 
                    IgnoreAllComparisonWarnings: true);

                docLeft.Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                docRight.Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                app.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Word comparison failed:\n" + ex.Message);
            }
        }
    }
}
