using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Media;

namespace CompareWordDocuments.Models
{
    public class FileItem : INotifyPropertyChanged
    {
        public event PropertyChangedEventHandler? PropertyChanged;


        private string? _prevDisplayName;
        public string? PrevDisplayName 
        { 
            get => _prevDisplayName; 
            set 
            { 
                _prevDisplayName = value; 
                OnPropertyChanged(); 
            } 
        }
        public string? PrevFullPath { get; set; }

        private CompareStatus _status = CompareStatus.None;
        public CompareStatus Status 
        { 
            get => _status; 
            set
            {
                _status = value;
                OnPropertyChanged();
            }
        }

        private string? _currDisplayName;
        public string? CurrDisplayName 
        { 
            get => _currDisplayName; 
            set 
            { 
                _currDisplayName = value; 
                OnPropertyChanged(); 
            } 
        }
        public string? CurrFullPath { get; set; }
        public string? CurrRelativePath { get; set; }
        public bool CurrIsDirectory { get; set; }

        protected void OnPropertyChanged([CallerMemberName] string? name = null)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
        }
    }
}
