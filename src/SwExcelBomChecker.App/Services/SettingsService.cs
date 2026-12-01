using System;
using System.IO;
using Newtonsoft.Json;
using SwExcelBomChecker.Models;

namespace SwExcelBomChecker.Services
{
    public sealed class SettingsService
    {
        private readonly string _settingsPath;

        public SettingsService()
            : this(Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "SwExcelBomChecker",
                "settings.json"))
        {
        }

        public SettingsService(string settingsPath)
        {
            _settingsPath = settingsPath;
        }

        public ComparisonOptions Load()
        {
            try
            {
                if (!File.Exists(_settingsPath))
                {
                    return new ComparisonOptions();
                }

                string json = File.ReadAllText(_settingsPath);
                if (string.IsNullOrWhiteSpace(json))
                {
                    return new ComparisonOptions();
                }

                var loaded = JsonConvert.DeserializeObject<ComparisonOptions>(json);
                return loaded ?? new ComparisonOptions();
            }
            catch
            {
                return new ComparisonOptions();
            }
        }

        public void Save(ComparisonOptions options)
        {
            if (options == null)
            {
                return;
            }

            try
            {
                string dir = Path.GetDirectoryName(_settingsPath);
                if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                {
                    Directory.CreateDirectory(dir);
                }

                string json = JsonConvert.SerializeObject(options, Formatting.Indented);
                File.WriteAllText(_settingsPath, json);
            }
            catch
            {
                // Не прерываем работу UI, если путь настроек недоступен на запись
            }
        }
    }
}
