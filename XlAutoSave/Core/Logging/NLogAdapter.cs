using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using NLog;
using NLog.Config;
using NLog.Targets;

namespace XlAutoSave.Core.Logging
{
    public class NLogAdapter : IAppLogger
    {
        private readonly Logger _logger;

        public NLogAdapter(string logFolderPath, string loggerName = "AutoSave")
        {
            InitializeIfNeeded(logFolderPath);
            _logger = LogManager.GetLogger(loggerName);
        }

        public void Info(string message)
        {
            _logger.Info(message);
        }

        public void Error(Exception ex, string message)
        {
            _logger.Error(ex, message);
        }

        public static void Shutdown()
        {
            LogManager.Shutdown();
        }

        private static void InitializeIfNeeded(string logFolderPath)
        {
            if (LogManager.Configuration != null)
            {
                return;
            }

            Directory.CreateDirectory(logFolderPath);

            var config = new LoggingConfiguration();

            var fileTarget = new FileTarget("file")
            {
                FileName = Path.Combine(logFolderPath, "XlAutoSave-${shortdate}.log"),
                Layout = "${longdate}|${level:uppercase=true}|${logger}|${message}${onexception:inner= ${exception:format=ToString}}",
                KeepFileOpen = false,
                Encoding = System.Text.Encoding.UTF8
            };

            config.AddTarget(fileTarget);
            config.AddRule(LogLevel.Info, LogLevel.Fatal, fileTarget);

            LogManager.Configuration = config;
        }
    }
}
