using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Collections.Generic;
using Excel = Microsoft.Office.Interop.Excel;

namespace XlAutoSave.Core.AutoSave.Services
{
    public interface IDirtyWorkbookTracker
    {
        void MarkDirty(Excel.Workbook workbook);
        void ClearDirty(Excel.Workbook workbook);
        bool IsDirty(Excel.Workbook workbook);
        IReadOnlyCollection<string> GetDirtyKeys();
    }
}
