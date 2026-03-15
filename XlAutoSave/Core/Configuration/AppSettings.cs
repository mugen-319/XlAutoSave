using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace XlAutoSave.Core.Configuration
{
    public class AppSettings
    {
        public bool AutoSaveEnabled { get; set; } = true;
        public bool ExcludeNewWorkbook { get; set; } = true;
        public int DebounceMilliseconds { get; set; } = 1000;
        public string LogFolderPath { get; set; } = string.Empty;
    }
}
