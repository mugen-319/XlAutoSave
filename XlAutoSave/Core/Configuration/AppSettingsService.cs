using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;

namespace XlAutoSave.Core.Configuration
{
    public class AppSettingsService : IAppSettingsService
    {
        private readonly string _baseDirectory;
        private readonly string _settingsPath;

        public AppSettingsService()
        {
            _baseDirectory = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "XlAutoSave");

            _settingsPath = Path.Combine(_baseDirectory, "settings.json");
            Directory.CreateDirectory(_baseDirectory);
        }

        public AppSettings Load()
        {
            try
            {
                if (!File.Exists(_settingsPath))
                {
                    var defaults = CreateDefaultSettings();
                    Save(defaults);
                    return defaults;
                }

                var json = File.ReadAllText(_settingsPath);
                var settings = JsonSerializer.Deserialize<AppSettings>(json);

                if (settings == null)
                {
                    var defaults = CreateDefaultSettings();
                    Save(defaults);
                    return defaults;
                }

                if (settings.DebounceMilliseconds < 300)
                {
                    settings.DebounceMilliseconds = 300;
                }

                return settings;
            }
            catch
            {
                var defaults = CreateDefaultSettings();
                Save(defaults);
                return defaults;
            }
        }

        public void Save(AppSettings settings)
        {
            Directory.CreateDirectory(_baseDirectory);

            var json = JsonSerializer.Serialize(settings, new JsonSerializerOptions 
            { 
                WriteIndented = true 
            });

            File.WriteAllText(_settingsPath, json);
        }

        private AppSettings CreateDefaultSettings()
        {
            return new AppSettings
            {
                AutoSaveEnabled = true,
                ExcludeNewWorkbook = true,
                DebounceMilliseconds = 1000,
                LogFolderPath = Path.Combine(_baseDirectory, "Logs")
            };
        }
    }
}
