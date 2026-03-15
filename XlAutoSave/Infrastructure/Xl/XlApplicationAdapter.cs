using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using Microsoft.Office.Interop.Excel;
using Excel = Microsoft.Office.Interop.Excel;

namespace XlAutoSave.Infrastructure.Xl
{
    //public delegate void WorkbookBeforeCloseHandler(Excel.Workbook workbook, ref bool cancel);

    public class XlApplicationAdapter : IXlApplicationAdapter
    {
        private readonly Excel.Application _application;

        public XlApplicationAdapter(Excel.Application application)
        {
            _application = application;
            _application.SheetChange += OnSheetChange;
            _application.WorkbookBeforeClose += OnWorkbookBeforeClose;
        }

        public event Action<object, Excel.Range> SheetChanged;
        public event WorkbookBeforeCloseHandler WorkbookBeforeCloseRequested;

        public Excel.Workbooks Workbooks => _application.Workbooks;

        private void OnSheetChange(object sh, Excel.Range target)
        {
            SheetChanged?.Invoke(sh, target);
        }

        private void OnWorkbookBeforeClose(Excel.Workbook workbook, ref bool cancel)
        {
            var handler = WorkbookBeforeCloseRequested;
            if (handler != null)
            {
                handler(workbook, ref cancel);
            }
        }

        public void UnSubscribe()
        {
            _application.SheetChange -= OnSheetChange;
            _application.WorkbookBeforeClose -= OnWorkbookBeforeClose;
        }
    }
}
