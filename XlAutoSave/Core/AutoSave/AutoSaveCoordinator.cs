using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Threading.Tasks;
using XlAutoSave.Core.AutoSave.Notifications;
using XlAutoSave.Core.AutoSave.Policies;
using XlAutoSave.Core.AutoSave.Services;
using XlAutoSave.Core.Logging;
using XlAutoSave.Infrastructure.Xl;
using Excel = Microsoft.Office.Interop.Excel;

namespace XlAutoSave.Core.AutoSave
{
    public class AutoSaveCoordinator
    {
        private readonly IXlApplicationAdapter _xlAdapter;
        private readonly AutoSaveContext _context;
        private readonly IWorkbookSavePolicy _savePolicy;
        private readonly IDirtyWorkbookTracker _dirtyTracker;
        private readonly IWorkbookSaveService _saveService;
        private readonly IAutoSaveNotificationService _notificationService;
        private readonly IAppLogger _logger;
        private readonly Timer _timer;

        public event EventHandler<AutoSaveFailedEventArgs> AutoSaveFailed;

        public AutoSaveCoordinator(
            IXlApplicationAdapter xlAdapter,
            AutoSaveContext context,
            IWorkbookSavePolicy savePolicy,
            IDirtyWorkbookTracker dirtyTracker,
            IWorkbookSaveService saveService,
            IAutoSaveNotificationService notificationService,
            IAppLogger logger)
        {
            _xlAdapter = xlAdapter;
            _context = context;
            _savePolicy = savePolicy;
            _dirtyTracker = dirtyTracker;
            _saveService = saveService;
            _notificationService = notificationService;
            _logger = logger;
            _timer = new Timer
            {
                Interval = Math.Max(300, _context.DebounceMilliseconds)
            };

            _timer.Tick += Timer_Tick;
            _saveService.SaveFailed += SaveService_SaveFailed;
        }

        public void Initialize()
        {
            _xlAdapter.SheetChanged += XlAdapter_SheetChanged;
            _xlAdapter.WorkbookBeforeCloseRequested += XlAdapter_WorkbookBeforeCloseRequested;

            _logger.Info("AutoSaveCoordinator initialized.");
        }

        public void Shutdown()
        {
            _timer.Stop();
            _timer.Tick -= Timer_Tick;
            _saveService.SaveFailed -= SaveService_SaveFailed;
            _xlAdapter.SheetChanged -= XlAdapter_SheetChanged;
            _xlAdapter.WorkbookBeforeCloseRequested -= XlAdapter_WorkbookBeforeCloseRequested;

            _logger.Info("AutoSaveCoordinator initialize.");
        }

        private void XlAdapter_SheetChanged(object sh, Excel.Range target)
        {
            try
            {
                var worksheet = sh as Excel.Worksheet;
                var workbook = worksheet?.Parent as Excel.Workbook;

                if (workbook == null)
                {
                    return;
                }

                _dirtyTracker.MarkDirty(workbook);

                if (!_savePolicy.CanAutoSave(workbook, _context))
                {
                    return;
                }

                _timer.Stop();
                _timer.Start();
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "SheetChanged handling failed.");
#if DEBUG
                throw;
#endif
            }
        }

        private void XlAdapter_WorkbookBeforeCloseRequested(Excel.Workbook workbook, ref bool cancel)
        {
            try
            {
                _dirtyTracker.ClearDirty(workbook);
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "WorkbookBeforeClose handling failed.");
#if DEBUG
                throw;
#endif
            }
        }

        private void Timer_Tick(object sender, EventArgs e)
        {
            _timer.Stop();
            SaveDirtyWorkbooks();
        }

        private void SaveDirtyWorkbooks()
        {
            if (_context.IsSaving)
            {
                return;
            }

            try
            {
                _context.IsSaving = true;

                foreach (Excel.Workbook workbook in _xlAdapter.Workbooks)
                {
                    if (!_dirtyTracker.IsDirty(workbook))
                    {
                        continue;
                    }

                    if (!_savePolicy.CanAutoSave(workbook, _context))
                    {
                        continue;
                    }

                    if (workbook.Saved)
                    {
                        _dirtyTracker.ClearDirty(workbook);
                        continue;
                    }

                    var result = _saveService.Save(workbook);
                    if (result)
                    {
                        _dirtyTracker.ClearDirty(workbook);
                    }
                }
            }
            catch (Exception ex)
            {
                _logger.Error(ex, "SaveDirtyWorkbooks failed.");
#if DEBUG
                throw;
#endif
            }
            finally
            {
                _context.IsSaving = false;
            }
        }

        private void SaveService_SaveFailed(object sender, AutoSaveFailedEventArgs e)
        {
            _notificationService.NotifyFailure(e);
            AutoSaveFailed?.Invoke(this, e);
        }
    }
}
