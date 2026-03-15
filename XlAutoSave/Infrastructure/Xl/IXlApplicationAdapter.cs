using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using Excel = Microsoft.Office.Interop.Excel;

namespace XlAutoSave.Infrastructure.Xl
{
    public delegate void WorkbookBeforeCloseHandler(Excel.Workbook workbook, ref bool cancel);

    public interface IXlApplicationAdapter
    {
        event Action<object, Excel.Range> SheetChanged;
        event WorkbookBeforeCloseHandler WorkbookBeforeCloseRequested;

        Excel.Workbooks Workbooks { get; }
    }
}
