using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using Excel = Microsoft.Office.Interop.Excel;

namespace XlAutoSave.Core.AutoSave.Services
{
    public interface IWorkbookSaveService
    {
        event EventHandler<AutoSaveFailedEventArgs> SaveFailed;
        bool Save(Excel.Workbook workbook);
    }
}
