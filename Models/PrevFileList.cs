using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CompareWordDocuments.Models
{
    internal class PrevFileList
    {
        public string? FullPath { get; set; }
        public string? RelativePath { get; set; }
        public string? Name { get; set; }
        public string? ShortName { get; set; }
        public bool? IsDir { get; set; }
    }
}
