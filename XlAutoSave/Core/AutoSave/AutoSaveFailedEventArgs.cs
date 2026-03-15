using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using Excel = Microsoft.Office.Interop.Excel;

namespace XlAutoSave.Core.AutoSave
{
    public class AutoSaveFailedEventArgs : EventArgs
    {
        public Excel.Workbook Workbook { get; }
        public Exception Exception { get; }

        public AutoSaveFailedEventArgs(Excel.Workbook workbook, Exception exception)
        {
            Workbook = workbook;
            Exception = exception;
        }
    }
}
