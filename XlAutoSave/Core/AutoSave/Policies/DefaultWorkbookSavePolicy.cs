using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using Excel = Microsoft.Office.Interop.Excel;

namespace XlAutoSave.Core.AutoSave.Policies
{
    public class DefaultWorkbookSavePolicy : IWorkbookSavePolicy
    {
        public bool CanAutoSave(Excel.Workbook workbook, AutoSaveContext context)
        {
            if (workbook == null) return false;
            if (!context.AutoSaveEnabled) return false;
            if (context.ExcludeNewWorkBook && string.IsNullOrEmpty(workbook.Path)) return false;
            if (workbook.ReadOnly) return false;

            return true;
        }
    }
}
