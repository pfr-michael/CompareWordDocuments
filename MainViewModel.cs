using CompareWordDocuments.Helpers;
using CompareWordDocuments.Models;
using Microsoft.Win32;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Data;
using Word = Microsoft.Office.Interop.Word;

namespace CompareWordDocuments
{
    public class MainViewModel : INotifyPropertyChanged
    {
        public event PropertyChangedEventHandler? PropertyChanged;

        // Event requested by the ViewModel to ask the View to focus the ListView.
        public event Action? ListViewFocusRequested;

        // Collection bound to the ListView in the view.
        public ObservableCollection<FileItem> Items { get; } = [];

        private ICollectionView? _itemsView;
        public ICollectionView? ItemsView
        {
            get => _itemsView;
            private set
            {
                _itemsView = value;
                OnPropertyChanged();
            }
        }

        private readonly List<PrevFileList> _prevEntries = [];

        #region Properties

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

        private string? _prevPath;
        /// <summary>
        /// Previous (old) path shown in the UI.
        /// Setting this triggers a refresh of the listing.
        /// </summary>
        public string? PrevPath
        {
            get => _prevPath;
            set 
            {
                if (_prevPath == value)
                {
                    return;
                }
                _prevPath = value;
                _prevEntries.Clear();

                if (!string.IsNullOrWhiteSpace(value) || Directory.Exists(value))
                {
                    List<string> entries = [.. Directory
                        .EnumerateFileSystemEntries(value, "*", SearchOption.AllDirectories)
                        .Where(p => Directory.Exists(p) || Path.GetExtension(p).Equals(".docx", StringComparison.OrdinalIgnoreCase))];

                    foreach (string entry in entries)
                    {
                        string fileName = Path.GetFileName(entry);
                        string nameWithoutExt = Path.GetFileNameWithoutExtension(entry);
                        string nameShort = nameWithoutExt.Length > MinLengthCompare ? nameWithoutExt[..MinLengthCompare] : nameWithoutExt;
                        bool isDir = Directory.Exists(entry);

                        PrevFileList item = new()
                        {
                            FullPath = entry,
                            RelativePath = Path.GetRelativePath(value!, entry),
                            Name = fileName,
                            ShortName = nameShort,
                            IsDir = isDir,
                        };
                        _prevEntries.Add(item);
                    }
                }

                OnPropertyChanged(); 
                RefreshListing();
            }
        }

        private string? _currPath;
        /// <summary>
        /// Current (new) path shown in the UI.
        /// Setting this triggers a refresh of the listing.
        /// </summary>
        public string? CurrPath
        {
            get => _currPath;
            set 
            {
                if (_currPath == value)
                {
                    return;
                }

                _currPath = value; 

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
                if (_subPath == value)
                {
                    return;
                }

                _subPath = value; 

                OnPropertyChanged(); 
                RefreshListing(); 
            }
        }

        private int _minLengthCompare = 6;
        public int MinLengthCompare 
        { 
            get => _minLengthCompare; 
            set
            {
                _minLengthCompare = value;

                OnPropertyChanged();
                RefreshListing();
            }
        }

        private bool _isBusy;
        public bool IsBusy
        {
            get => _isBusy;
            set
            { 
                _isBusy = value; 
                OnPropertyChanged(); 
            }
        }

        private int _progress;
        public int Progress
        {
            get => _progress;
            set
            { 
                _progress = value; 
                OnPropertyChanged(); 
            }
        }
        #endregion

        public RelayCommand BrowsePrevCommand { get; }
        public RelayCommand BrowseCurrCommand { get; }
        public RelayCommand DirUpCommand { get; }
        public AsyncRelayCommand CompareCommand { get; }

        public MainViewModel()
        {
            BrowsePrevCommand = new RelayCommand(_ => BrowsePrev());
            BrowseCurrCommand = new RelayCommand(_ => BrowseCurr());
            DirUpCommand = new RelayCommand(_ => DirUp());
            CompareCommand = new AsyncRelayCommand(RunComparisonAsync);
            LoadSettings();

            ItemsView = CollectionViewSource.GetDefaultView(Items);
            ItemsView.Filter = FilterByRelativePath;
        }

        protected void OnPropertyChanged([CallerMemberName] string? propertyName = null)
            => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));

        // Load folder from settings.
        private void LoadSettings()
        {
            string path = Properties.Settings.Default.PrevPath;
            if (!string.IsNullOrWhiteSpace(path) && Directory.Exists(path))
            {
                PrevPath = path;
            }
            else
            {
                PrevPath = null;
            }
            
            path = Properties.Settings.Default.CurrPath;
            if (!string.IsNullOrWhiteSpace(path) && Directory.Exists(path))
            {
                CurrPath = path;
            }
            else
            {
                CurrPath = null;
            }
        }

        // Set filter for Listview
        private bool FilterByRelativePath(object obj)
        {
            if (obj is not FileItem item)
                return false;

            if (string.IsNullOrWhiteSpace(SubPath))
                return true;

            return item.CurrRelativePath == SubPath;
        }

        // Open folder browser for previous side.
        private void BrowsePrev()
        {
            string? folder = PrevPath;
            if (string.IsNullOrEmpty(folder))
            {
                folder = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            }

            OpenFolderDialog dlg = new()
            {
                Title = "Select previous directory",
                InitialDirectory = folder
            };

            if (dlg.ShowDialog() == true)
            {
                if (!string.IsNullOrWhiteSpace(CurrPath) && CurrPath == dlg.FolderName)
                {
                    MessageBox.Show("Die Verzeichnisse dürfen nicht gleich sein!", "Fehler", MessageBoxButton.OK, MessageBoxImage.Error);
                }
                else
                {
                    PrevPath = dlg.FolderName;
                    Properties.Settings.Default.PrevPath = PrevPath;
                }
            }
        }

        // Open folder browser for current side.
        private void BrowseCurr()
        {
            string? folder = CurrPath;
            if (string.IsNullOrEmpty(folder))
            {
                folder = PrevPath;
            }

            if (string.IsNullOrEmpty(folder))
            {
                folder = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            }

            OpenFolderDialog dlg = new()
            {
                Title = "Select current directory",
                InitialDirectory = folder
            };

            if (dlg.ShowDialog() == true)
            {
                if (!string.IsNullOrWhiteSpace(PrevPath) && PrevPath == dlg.FolderName)
                {
                    MessageBox.Show("Die Verzeichnisse dürfen nicht gleich sein!", "Fehler", MessageBoxButton.OK, MessageBoxImage.Error);
                }
                else
                {
                    CurrPath = dlg.FolderName;
                    Properties.Settings.Default.CurrPath = CurrPath;
                }
            }
        }

        // Navigate up one directory in the current path.
        private void DirUp()
        {
            if (SubPath is "." or null)
            {
                return;
            }

            // remember previous subpath (the directory we will come from)
            string previousSubPath = SubPath;

            int index = SubPath.LastIndexOf('\\');
            SubPath = index >= 0 ? SubPath[..index] : ".";

            // After SubPath setter runs, RefreshListing() has repopulated Items.
            // Select the FileItem that represents the directory we came from (previousSubPath).
            if (!string.IsNullOrWhiteSpace(previousSubPath) && CurrPath is not null)
            {
                // Compose the full path of the directory we came from
                string previousFullPath = Path.Combine(CurrPath, previousSubPath);

                // Normalize trailing separators for comparison
                static string normalize(string? p) => (p ?? string.Empty).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);

                string normalizedPrevFull = normalize(previousFullPath);

                var found = Items.FirstOrDefault(i => i.CurrIsDirectory &&
                                                      normalize(i.CurrFullPath) == normalizedPrevFull);

                if (found != null)
                {
                    SelectedItem = found;
                }
                else
                {
                    // Fallback: try matching by display name (last segment)
                    string lastSegment = previousSubPath.Contains('\\') ? previousSubPath[(previousSubPath.LastIndexOf('\\') + 1)..] : previousSubPath;
                    var foundByName = Items.FirstOrDefault(i => i.CurrIsDirectory &&
                                                                string.Equals(i.CurrDisplayName, lastSegment, StringComparison.OrdinalIgnoreCase) &&
                                                                i.CurrRelativePath == SubPath);
                    if (foundByName != null)
                    {
                        SelectedItem = foundByName;
                    }
                }
            }

            // Request the view to set focus to the ListView (View will subscribe to this event).
            ListViewFocusRequested?.Invoke();
        }

        private async Task RunComparisonAsync()
        {
            IsBusy = true;
            Progress = 0;

            var progress = new Progress<int>(value => Progress = value);

            try
            {
                // Compare all currently visible (filtered) items.
                if (ItemsView == null)
                {
                    MessageBox.Show("Keine Einträge zum Vergleichen vorhanden.", "Hinweis", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                // Gather visible items that are files and present on both sides.
                List<FileItem> visibleItems = [.. ItemsView
                .Cast<FileItem>()
                .Where(i => !i.CurrIsDirectory
                            && !string.IsNullOrWhiteSpace(i.PrevFullPath)
                            && !string.IsNullOrWhiteSpace(i.CurrFullPath))];

                if (visibleItems.Count == 0)
                {
                    MessageBox.Show("Keine Dokumente zum Vergleichen vorhanden.", "Hinweis", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                await Task.Run(() => CompareDocuments(visibleItems, progress));
            }
            catch (Exception ex)
            {
                MessageBox.Show("Word comparison failed:\n" + ex.Message);
            }
            finally
            {
                IsBusy = false;
            }
        }

        private void CompareDocuments(List<FileItem> visibleItems, IProgress<int> progress)
        {
            int total = visibleItems.Count;
            int count = 0;

            foreach (FileItem item in visibleItems)
            {
                // Only run compare for items that haven't been classified yet.
                if (item.Status == CompareStatus.Exact || item.Status == CompareStatus.Directory)
                {
                    continue;
                }

                // Make the UI selection follow the item being compared.
                SelectedItem = item;
                CompareWithInterop(item);

                count++;
                progress.Report(count * 100 / total);
            }
        }

        /// <summary>
        /// Refresh the Items collection using the current path and previous path.
        /// Only directories and .docx files are included. Directories come first then files, both alphabetically.
        /// </summary>
        private void RefreshListing()
        {
            Items.Clear();

            // If both paths are not set, clear the list.
            if (string.IsNullOrWhiteSpace(PrevPath) || string.IsNullOrWhiteSpace(CurrPath))
            {
                return;
            }

            try
            {
                // read current path and refer folders and files to preview structure
                string subPath = SubPath is "." or null ? "" : SubPath;
                string currentBase = Path.Combine(CurrPath, subPath);

                IEnumerable<string> currentEntries = Directory
                    .EnumerateFileSystemEntries(currentBase, "*", SearchOption.AllDirectories)
                    .Where(p => Directory.Exists(p) || Path.GetExtension(p).Equals(".docx", StringComparison.OrdinalIgnoreCase));

                foreach (string curr in currentEntries)
                {
                    string fileName = Path.GetFileName(curr);
                    string nameWithoutExt = Path.GetFileNameWithoutExtension(curr);
                    string nameShort = nameWithoutExt.Length > MinLengthCompare ? nameWithoutExt[..MinLengthCompare] : nameWithoutExt;
                    bool isDir = Directory.Exists(curr);

                    string relPath = Path.GetRelativePath(CurrPath!, curr);
                    int index = relPath.LastIndexOf('\\');
                    relPath = index >= 0 ? relPath[..index] : ".";

                    FileItem item = new()
                    {
                        CurrDisplayName = fileName,
                        CurrFullPath = curr,
                        CurrRelativePath = relPath,
                        CurrIsDirectory = isDir,
                    };

                    // -------- EXACT MATCH --------
                    List<PrevFileList> matches = [.. _prevEntries.Where(e => string.Equals(e.ShortName, nameShort, StringComparison.OrdinalIgnoreCase))];
                    if (matches.Count == 1)
                    {
                        item.PrevFullPath = matches[0].FullPath;
                        item.PrevDisplayName = matches[0].Name;
                        if (!isDir)
                        {
                            item.Status = BinaryEquals(item.CurrFullPath, item.PrevFullPath!);
                        }
                    }
                    // -------- Filename matches --------
                    else if (matches.Count > 1)
                    {
                        foreach (PrevFileList match in matches)
                        {
                            if (string.Equals(Path.GetFileNameWithoutExtension(match.Name), fileName, StringComparison.OrdinalIgnoreCase))
                            {
                                item.PrevFullPath = match.FullPath;
                                item.PrevDisplayName = match.Name;
                                if (!isDir)
                                {
                                    item.Status = BinaryEquals(item.CurrFullPath, item.PrevFullPath!);
                                }
                                break;
                            }
                        }
                    }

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
        public Task NavigateIntoAsync(string rightPath)
        {
            if (string.IsNullOrWhiteSpace(rightPath))
            {
                return Task.CompletedTask;
            }

            if (PrevPath is null || CurrPath is null)
            {
                return Task.CompletedTask;
            }

            if (Directory.Exists(rightPath))
            {
                SubPath = Path.GetRelativePath(CurrPath, rightPath);
            }

            return Task.CompletedTask;
        }

        /// <summary>
        /// Compare two files using Word Interop if available. Falls back to opening both files if Interop fails.
        /// </summary>
        public static void CompareWithInterop(FileItem item)
        {
            Word.Application? app = null;
            Word.Document? docLeft = null;
            Word.Document? docRight = null;
            Word.Document? comparisonDoc = null;

            try
            {
                if (item.Status == CompareStatus.Unknown
                    && !string.IsNullOrWhiteSpace(item.PrevFullPath)
                    && !string.IsNullOrWhiteSpace(item.CurrFullPath))
                {
                    // Start Word Application
                    app = new Word.Application
                    {
                        Visible = false
                    };

                    // Open both documents
                    object readOnly = true;

                    docLeft = app.Documents.Open(item.PrevFullPath, ReadOnly: readOnly);
                    docRight = app.Documents.Open(item.CurrFullPath, ReadOnly: readOnly);

                    comparisonDoc = app.CompareDocuments(
                        OriginalDocument: docLeft,
                        RevisedDocument: docRight,
                        Destination: Word.WdCompareDestination.wdCompareDestinationNew,
                        RevisedAuthor: "Check",
                        CompareFormatting: false,
                        CompareCaseChanges: false,
                        CompareWhitespace: false,
                        IgnoreAllComparisonWarnings: true);

                    docLeft.Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                    docRight.Close(Word.WdSaveOptions.wdDoNotSaveChanges);

                    int diffCount = comparisonDoc.Revisions.Count;
                    if (diffCount == 0)
                    {
                        item.Status = CompareStatus.Equal;
                        comparisonDoc.Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                    }
                    else
                    {
                        item.Status = CompareStatus.Different;
                        app.Visible = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Word comparison failed:\n" + ex.Message);
            }
        }

        public static CompareStatus BinaryEquals(string file1, string file2)
        {
            const int bufferSize = 1024 * 1024; // 1 MB buffer

            using FileStream? fs1 = OpenFile(file1);
            using FileStream? fs2 = OpenFile(file2);

            if (fs1 is null || fs2 is null || fs1.Length != fs2.Length)
            {
                return CompareStatus.Unknown;
            }

            byte[] buffer1 = new byte[bufferSize];
            byte[] buffer2 = new byte[bufferSize];

            int read1;
            while ((read1 = fs1.Read(buffer1, 0, buffer1.Length)) > 0)
            {
                int read2 = fs2.Read(buffer2, 0, read1);

                if (read1 != read2)
                {
                    return CompareStatus.Unknown;
                }

                for (int i = 0; i < read1; i++)
                {
                    if (buffer1[i] != buffer2[i])
                    {
                        return CompareStatus.Unknown;
                    }
                }
            }

            return CompareStatus.Exact;
        }

        public static FileStream? OpenFile(string file)
        {
            while (true)
            {
                try
                {
                    return new FileStream(file, FileMode.Open, FileAccess.Read);
                }
                catch (IOException)
                {
                    MessageBoxResult result = MessageBox.Show(
                        $"Datei {file} wird noch genutzt. Bitte schließe diese Datei und klicke OK.", 
                        "Datei in Benutzung", 
                        MessageBoxButton.OKCancel, 
                        MessageBoxImage.Warning);
                    if (result == MessageBoxResult.Cancel)
                    {
                        return null;
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Failed to open file:\n" + ex.Message);
                    return null;
                }
            }
        }
    }
}
