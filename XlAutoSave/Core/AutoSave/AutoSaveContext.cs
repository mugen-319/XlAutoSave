using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using XlAutoSave.Core.Configuration;

namespace XlAutoSave.Core.AutoSave
{
    public class AutoSaveContext
    {
        private readonly AppSettings _settings;
        public bool AutoSaveEnabled
        {
            get => _settings.AutoSaveEnabled;
            set => _settings.AutoSaveEnabled = value;
        }

        public AutoSaveContext(AppSettings settings)
        {
            _settings = settings;
        }

        public bool ExcludeNewWorkBook => _settings.ExcludeNewWorkbook;
        public int DebounceMilliseconds => _settings.DebounceMilliseconds;
        public string LogFolderPath => _settings.LogFolderPath;
        public bool IsSaving { get; set; }
    }
}
