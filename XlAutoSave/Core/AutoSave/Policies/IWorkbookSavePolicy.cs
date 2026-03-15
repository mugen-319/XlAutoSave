using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using Excel = Microsoft.Office.Interop.Excel;

namespace XlAutoSave.Core.AutoSave.Policies
{
    public interface IWorkbookSavePolicy
    {
        bool CanAutoSave(Excel.Workbook workbook, AutoSaveContext context);
    }
}
