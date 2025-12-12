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


        private string? _leftDisplayName;
        public string? LeftDisplayName 
        { 
            get => _leftDisplayName; 
            set 
            { 
                _leftDisplayName = value; 
                OnPropertyChanged(); 
            } 
        }
        public string? LeftFullPath { get; set; }
        public bool LeftIsDirectory { get; set; }

        private string? _rightDisplayName;
        public string? RightDisplayName 
        { 
            get => _rightDisplayName; 
            set 
            { 
                _rightDisplayName = value; 
                OnPropertyChanged(); 
            } 
        }
        public string? RightFullPath { get; set; }
        public bool RightIsDirectory { get; set; }

        protected void OnPropertyChanged([CallerMemberName] string? name = null)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
        }
    }
}
