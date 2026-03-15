using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using Excel = Microsoft.Office.Interop.Excel;

namespace XlAutoSave.Core.AutoSave.Services
{
    public class DirtyWorkbookTracker : IDirtyWorkbookTracker
    {
        private readonly HashSet<string> _dirtyWorkbookKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        public void MarkDirty(Excel.Workbook workbook)
        {
            if (workbook == null)
            {
                return;
            }

            _dirtyWorkbookKeys.Add(BuildKey(workbook));
        }

        public void ClearDirty(Excel.Workbook workbook)
        {
            if (workbook == null)
            {
                return;
            }

            _dirtyWorkbookKeys.Remove(BuildKey(workbook));
        }

        public bool IsDirty(Excel.Workbook workbook)
        {
            if (workbook == null)
            {
                return false;
            }

            return _dirtyWorkbookKeys.Contains(BuildKey(workbook));
        }

        public IReadOnlyCollection<string> GetDirtyKeys()
        {
            return new List<string>(_dirtyWorkbookKeys);
        }

        private static string BuildKey(Excel.Workbook workbook)
        {
            return workbook.FullName;
        }
    }
}
