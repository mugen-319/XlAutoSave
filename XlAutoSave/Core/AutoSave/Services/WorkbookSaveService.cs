using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using NLog.Time;
using XlAutoSave.Core.Logging;
using Excel = Microsoft.Office.Interop.Excel;

namespace XlAutoSave.Core.AutoSave.Services
{
    public class WorkbookSaveService : IWorkbookSaveService
    {
        private readonly IAppLogger _logger;

        public WorkbookSaveService(IAppLogger logger)
        {
            _logger = logger;
        }

        public event EventHandler<AutoSaveFailedEventArgs> SaveFailed;

        public bool Save(Excel.Workbook workbook)
        {
            try
            {
                if (workbook == null)
                {
                    return true;
                }

                _logger.Info($"Save started. Book='${workbook.Name}'");

                workbook.Save();

                _logger.Info($"Save succeeded. Book='${workbook.Name}'");
                return true;
            }
            catch (Exception ex)
            {
                _logger.Error(ex, $"Save failed. Book='${workbook.Name}'");
                SaveFailed?.Invoke(this, new AutoSaveFailedEventArgs(workbook, ex));

#if DEBUG
                throw;
#endif
                return false;
            }
        }
    }
}
