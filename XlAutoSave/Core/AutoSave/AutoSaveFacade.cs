using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using XlAutoSave.Core.AutoSave.Notifications;
using XlAutoSave.Core.AutoSave.Policies;
using XlAutoSave.Core.AutoSave.Services;
using XlAutoSave.Core.Configuration;
using XlAutoSave.Core.Logging;
using XlAutoSave.Infrastructure.Xl;
using Excel = Microsoft.Office.Interop.Excel;

namespace XlAutoSave.Core.AutoSave
{
    public class AutoSaveFacade
    {
        private readonly IAppSettingsService _settingsService;
        private readonly AppSettings _settings;
        private readonly AutoSaveContext _context;
        private readonly AutoSaveCoordinator _coordinator;
        private readonly IAppLogger _logger;

        public event EventHandler<AutoSaveFailedEventArgs> AutoSaveFailed;

        public bool AutoSaveEnabled
        {
            get => _context.AutoSaveEnabled;
            set
            {
                if (_context.AutoSaveEnabled == value)
                {
                    return;
                }

                _context.AutoSaveEnabled = value;
                _settingsService.Save(_settings);
                _logger.Info($"AutoSave setting changed. Enabled={value}");
            }
        }

        public AutoSaveFacade(Excel.Application application)
        {
            _settingsService = new AppSettingsService();
            _settings = _settingsService.Load();

            _context = new AutoSaveContext(_settings);
            _logger = new NLogAdapter(_context.LogFolderPath, nameof(AutoSaveFacade));

            var excelAdapter = new XlApplicationAdapter(application);
            var savePolicy = new DefaultWorkbookSavePolicy();
            var dirtyTracker = new DirtyWorkbookTracker();
            var saveService = new WorkbookSaveService(_logger);
            var notificationService = new MessageBoxNotificationService();

            _coordinator = new AutoSaveCoordinator(
                excelAdapter,
                _context,
                savePolicy,
                dirtyTracker,
                saveService,
                notificationService,
                _logger);

            _coordinator.AutoSaveFailed += Coordinator_AutoSaveFailed;
        }

        public void Initialize()
        {
            _coordinator.Initialize();
        }

        public void Shutdown()
        {
            _coordinator.AutoSaveFailed -= Coordinator_AutoSaveFailed;
            _coordinator.Shutdown();
            NLogAdapter.Shutdown();
        }

        private void Coordinator_AutoSaveFailed(object sender, AutoSaveFailedEventArgs e)
        {
            AutoSaveFailed?.Invoke(this, e);
        }
    }
}
