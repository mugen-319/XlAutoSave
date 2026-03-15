using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace XlAutoSave.Core.Configuration
{
    public interface IAppSettingsService
    {
        AppSettings Load();
        void Save(AppSettings settings);
    }
}
