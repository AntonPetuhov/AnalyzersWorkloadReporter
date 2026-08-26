using System;
using System.Collections.Generic;
using System.Text;
using System.Text.Json;

namespace AnalyzersWorkloadReporter
{
    // Настройки отчёта
    public class MailSettings
    {
        public string[] emailsTo { get; set; }
        public string mail_subject { get; set; }
        public string mail_body { get; set; }
    }
    public class ReportMailSettings
    {
        private readonly string configFilePath;
        private readonly MailSettings defaultSettings;

        public ReportMailSettings(string configFilePath = null)
        {
            this.configFilePath = configFilePath ?? Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "mailsettings.json");

            // Значения по умолчанию
            defaultSettings = new MailSettings
            {
                emailsTo = new[] { "anton.petuhov@dgoi.ru" },
                mail_subject = "Отчёт по умолчанию",
                mail_body = "Отчёт по умолчанию"
            };
        }

        // Получение настроек для конкретного отчёта по ключу
        public MailSettings GetSettings(string reportKey)
        {
            if (!File.Exists(configFilePath))
            {
                return defaultSettings; // настройки по умолчанию
            }

            try
            {
                string json = File.ReadAllText(configFilePath);
                // Десериализуем в словарь
                var allSettings = JsonSerializer.Deserialize<Dictionary<string, MailSettings>>(json);

                if (allSettings == null || !allSettings.TryGetValue(reportKey, out var settings))
                {
                    return defaultSettings; // настройки по умолчанию
                }
                // Если список получателей для reportKey пустой в json
                if (settings.emailsTo == null || settings.emailsTo.Length == 0)
                {
                    return defaultSettings; // настройки по умолчанию
                }

                return settings;
            }
            catch (Exception ex)
            {
                // Ошибка при чтении файла конфигурации. Используются настройки по умолчанию.
                return defaultSettings; // настройки по умолчанию
            }
        }
    }
}
