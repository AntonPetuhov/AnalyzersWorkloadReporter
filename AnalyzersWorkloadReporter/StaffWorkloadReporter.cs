using Microsoft.Data.SqlClient;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Text;
using System.Text.Json;

namespace AnalyzersWorkloadReporter
{
    public class StaffWorkloadReporter
    {
        private const string ReportKey = "StaffWorkload";
        private readonly ReportMailSettings settings;
        private readonly Logger logger;
        private readonly MailSender mailSender;
        string user = "mielogrammauser";
        string password = "Qw123456";
        string connectionString = "Server=CGM-APP11\\SQLCGMAPP11;Database=KDLPROD;MultipleActiveResultSets=true;TrustServerCertificate=True;";
        string myeloUser = "ReportUser";
        string myeloPassword = "Ru123456";
        string myeloConnectionString = "Server=LIS-DATA\\MSSQL;Database=KdlDB;MultipleActiveResultSets=true;TrustServerCertificate=True;";

        private const string ConfigFileName = "ReportsConfig.json"; // конфигурация цветов для отчета


        public StaffWorkloadReporter(Logger logger)
        {
            this.logger = logger;
            this.settings = new ReportMailSettings();
            mailSender = new MailSender(logger);
        }

        private class WorkloadRecord
        {
            public DateTime Date { get; set; }
            public string OperatorName { get; set; }
            public string ItemType { get; set; }  // Услуга/Тест
            public string ItemName { get; set; }
            public int Count { get; set; }
            public double AvgDurationMinutes { get; set; }   // минуты (уже округлено в SQL)
        }

        #region классы конфигурации цветов из JSON
        private class ReportsConfig
        {
            public List<ReportColorConfig> Reports { get; set; } = new();
        }

        private class ReportColorConfig
        {
            public string ReportKey { get; set; }
            public string DefaultColor { get; set; } = "Green";
            public List<StaffColorCategory> Categories { get; set; } = new();
        }

        private class StaffColorCategory
        {
            public string Type { get; set; }             // "Doctor" / "LabTechnician"
            public string Color { get; set; }            // "Red" / "Green"
            public List<string> Employees { get; set; } = new();
        }
        #endregion

        public async Task GenerateReportAsync(DateTime startDate, DateTime endDate)
        {
            try
            {
                logger.Log($"Начало формирования отчета по нагрузке сотрудников КДЛ. Дата формирования: {DateTime.Now}");
                logger.Log($"Период отчёта С: {startDate:dd.MM.yyyy} По: {endDate:dd.MM.yyyy}");

                logger.Log("Получение данных из БД...");
                var records = GetDataFromDB(startDate, endDate);

                // получаем данные из второй БД и сливаем с общей выборкой
                logger.Log("Получение данных по миелограммам из БД...");
                var myeloRecords = GetMyeloDataFromDB(startDate, endDate);
                if (myeloRecords != null && myeloRecords.Count > 0)
                {
                    records ??= new List<WorkloadRecord>();
                    records.AddRange(myeloRecords);
                    logger.Log($"Добавлено строк: {myeloRecords.Count}. Всего записей в общем отчете: {records.Count}");
                }

                if (records == null || records.Count == 0)
                {
                    logger.Log("Нет данных для формирования отчёта.");
                    return;
                }

                string fileName = $"Отчёт по нагрузке сотрудников с {startDate:dd.MM.yyyy} по {endDate:dd.MM.yyyy}.xlsx";
                string filePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, fileName);

                CreateExcelReport(records, filePath);

                logger.Log("Отправка отчета на почту.");
                try
                {
                    var mailSettings = settings.GetSettings(ReportKey);
                    var emailService = new MailSender(
                        logger, mailSettings.emailsTo, mailSettings.mail_subject, mailSettings.mail_body);
                    emailService.SendEmailAsync(filePath);
                }
                catch (Exception ex)
                {
                    logger.Log(ex.ToString());
                }
            }
            catch (Exception ex)
            {
                logger.Log($"Ошибка при формировании отчёта по нагрузке сотрудников: {ex}");
            }
        }

        #region получение данных из БД
        private List<WorkloadRecord> GetDataFromDB(DateTime startDate, DateTime endDate)
        {
            var records = new List<WorkloadRecord>();
            string connStr = string.Concat(connectionString, $"User Id={user};Password={password};");

            
            string query = """
                WITH ServiceItems AS (
                    SELECT
                        RID, inv, inv_name,
                        MAX(OperatorName)   AS OperatorName,
                        MIN(ArrivalDate)    AS ArrivalDate,
                        MAX(ValidationDate) AS ValidationDate
                    FROM KDLReportView
                    WHERE ValidationDate >= @StartDate
                      --AND ValidationDate <  DATEADD(DAY, 1, @EndDate)
                      AND ValidationDate <= @EndDate
                      AND inv IS NOT NULL
                      AND inv_name IS NOT NULL
                      AND ArrivalDate IS NOT NULL
                    GROUP BY RID, inv, inv_name
                ),
                TestItems AS (
                    SELECT
                        RID, test_code, test_name,
                        MAX(OperatorName)   AS OperatorName,
                        MIN(ArrivalDate)    AS ArrivalDate,
                        MAX(ValidationDate) AS ValidationDate
                    FROM KDLReportView
                    WHERE ValidationDate >= @StartDate
                      --AND ValidationDate <  DATEADD(DAY, 1, @EndDate)
                      AND ValidationDate <= @EndDate
                      AND inv IS NULL
                      AND inv_name IS NULL
                      AND test_code NOT IN ('ГЕМ_КОМ')
                      AND ArrivalDate IS NOT NULL
                    GROUP BY RID, test_code, test_name
                )
                SELECT
                    CAST(ValidationDate AS DATE)                            AS Date,
                    ISNULL(OperatorName, N'Не указан')                      AS OperatorName,
                    N'Услуга'                                               AS ItemType,
                    CONCAT(CAST(inv AS NVARCHAR(50)), N' - ', inv_name)     AS ItemName,
                    COUNT(*)                                                AS [Count],
                    ROUND(AVG(CAST(DATEDIFF(SECOND, ArrivalDate, ValidationDate) AS FLOAT)) / 60.0, 0) AS AvgDurationMinutes
                FROM ServiceItems
                GROUP BY CAST(ValidationDate AS DATE),
                         ISNULL(OperatorName, N'Не указан'),
                         inv,
                         inv_name
                UNION ALL
                SELECT
                    CAST(ValidationDate AS DATE)                            AS Date,
                    ISNULL(OperatorName, N'Не указан')                      AS OperatorName,
                    N'Тест'                                                 AS ItemType,
                    test_name                                               AS ItemName,
                    COUNT(*)                                                AS [Count],
                    ROUND(AVG(CAST(DATEDIFF(SECOND, ArrivalDate, ValidationDate) AS FLOAT)) / 60.0, 0) AS AvgDurationMinutes
                FROM TestItems
                GROUP BY CAST(ValidationDate AS DATE),
                         ISNULL(OperatorName, N'Не указан'),
                         test_name
                ORDER BY Date, OperatorName, ItemType, ItemName;
                """;
            

            /*
            string query = """
                                WITH Aggregated AS (
                    SELECT
                        RID,
                        CASE WHEN inv IS NOT NULL AND inv_name IS NOT NULL THEN 1 ELSE 0 END AS IsService,
                        CASE WHEN inv IS NOT NULL AND inv_name IS NOT NULL THEN inv ELSE test_code END AS ItemKey,
                        CASE WHEN inv IS NOT NULL AND inv_name IS NOT NULL THEN inv_name ELSE test_name END AS ItemName,
                        MAX(OperatorName)   AS OperatorName,
                        MIN(ArrivalDate)    AS ArrivalDate,
                        MAX(ValidationDate) AS ValidationDate
                    FROM KDLReportView
                    WHERE ValidationDate >= @StartDate
                      AND ValidationDate <= @EndDate              -- было < DATEADD(DAY, 1, @EndDate), из-за чего цеплялся сегодняшний день
                      AND ArrivalDate IS NOT NULL
                      AND ( (inv IS NOT NULL AND inv_name IS NOT NULL)
                            OR (inv IS NULL AND inv_name IS NULL) )
                    GROUP BY RID, IsService, ItemKey, ItemName
                )
                SELECT
                    CAST(ValidationDate AS DATE) AS Date,
                    ISNULL(OperatorName, N'Не указан') AS OperatorName,
                    CASE IsService WHEN 1 THEN N'Услуга' ELSE N'Тест' END AS ItemType,
                    CASE IsService
                         WHEN 1 THEN CONCAT(CAST(ItemKey AS NVARCHAR(50)), N' - ', ItemName)
                         ELSE ItemName
                    END AS ItemName,
                    COUNT(*) AS [Count],
                    ROUND(AVG(CAST(DATEDIFF(SECOND, ArrivalDate, ValidationDate) AS FLOAT)) / 60.0, 0) AS AvgDurationMinutes
                FROM Aggregated
                GROUP BY
                    CAST(ValidationDate AS DATE),
                    ISNULL(OperatorName, N'Не указан'),
                    IsService,
                    CASE IsService
                         WHEN 1 THEN CONCAT(CAST(ItemKey AS NVARCHAR(50)), N' - ', ItemName)
                         ELSE ItemName
                    END
                ORDER BY Date, OperatorName, ItemType, ItemName;
                """;
            */

            using (var connection = new SqlConnection(connStr))
            {
                connection.Open();
                using (var command = new SqlCommand(query, connection))
                {
                    command.CommandTimeout = 90;
                    command.Parameters.Add(new SqlParameter("@StartDate", startDate));
                    command.Parameters.Add(new SqlParameter("@EndDate", endDate));

                    logger.Log("Получение данных по нагрузке сотрудников");
                    logger.Log(command.CommandText);

                    using (var reader = command.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            records.Add(new WorkloadRecord
                            {
                                Date = reader.GetDateTime(0),
                                OperatorName = reader.IsDBNull(1) ? "Не указан" : reader.GetString(1),
                                ItemType = reader.IsDBNull(2) ? "Тест" : reader.GetString(2),
                                ItemName = reader.IsDBNull(3) ? "-" : reader.GetString(3),
                                Count = reader.IsDBNull(4) ? 0 : reader.GetInt32(4),
                                AvgDurationMinutes = reader.IsDBNull(5) ? 0 : reader.GetDouble(5)
                            });
                        }
                        logger.Log($"Получено строк: {records.Count}");
                    }
                }
            }
            return records;
        }

        // Получение данных по миелограммам из KdlDB
        private List<WorkloadRecord> GetMyeloDataFromDB(DateTime startDate, DateTime endDate)
        {
            var records = new List<WorkloadRecord>();
            string connStr = string.Concat(myeloConnectionString, $"User Id={myeloUser};Password={myeloPassword};");

            string query = """
                WITH Base AS (
                    SELECT
                        u.[User_FIO],
                        u.[User_ID],
                        i.Investigation_Code + ' ' + i.Investigation_Name AS Investigation,
                        reg.RegDate,
                        rs.Req_Status_Chg_Date AS ResultDate
                    FROM Request.Request_Status rs
                        OUTER APPLY (
                            SELECT MAX(rs1.Req_Status_Chg_Date) AS RegDate
                            FROM Request.Request_Status rs1
                            WHERE rs1.Request = rs.Request AND rs1.Status = 2
                        ) reg
                        LEFT JOIN Request.Request_Investigation ri ON ri.Request = rs.Request
                        LEFT JOIN Financing.Investigation i       ON ri.Investigation = i.Investigation_ID
                        LEFT JOIN [User].[User] u                 ON rs.Req_Status_Chg_User = u.User_ID
                    WHERE rs.Status = 7
                      AND rs.Current_Status = 1
                      AND rs.Req_Status_Chg_Date >= @StartDate
                      AND rs.Req_Status_Chg_Date <= @EndDate
                )
                SELECT
                    CAST(ResultDate AS DATE)                            AS ValidationDate,
                    [User_FIO],
                    Investigation,
                    COUNT(*)                                            AS Request_Count,
                    AVG(DATEDIFF(MINUTE, RegDate, ResultDate))          AS Avg_TAT_Min
                FROM Base
                GROUP BY CAST(ResultDate AS DATE), [User_FIO], Investigation
                ORDER BY ValidationDate DESC;
                """;

            try
            {
                using (var connection = new SqlConnection(connStr))
                {
                    connection.Open();
                    using (var command = new SqlCommand(query, connection))
                    {
                        command.CommandTimeout = 90;
                        // Те же параметры и в том же формате, что и в основном запросе
                        command.Parameters.Add(new SqlParameter("@StartDate", startDate));
                        command.Parameters.Add(new SqlParameter("@EndDate", endDate));

                        logger.Log("Получение данных по миелограммам");
                        logger.Log(command.CommandText);

                        using (var reader = command.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                records.Add(new WorkloadRecord
                                {
                                    Date = reader.GetDateTime(0),
                                    OperatorName = reader.IsDBNull(1) ? "Не указан" : reader.GetString(1),
                                    ItemType = "Услуга",                                           
                                    ItemName = reader.IsDBNull(2) ? "-" : reader.GetString(2),
                                    Count = reader.IsDBNull(3) ? 0 : Convert.ToInt32(reader.GetValue(3)),
                                    AvgDurationMinutes = reader.IsDBNull(4) ? 0 : Convert.ToDouble(reader.GetValue(4)) // Avg_TAT_Min
                                });
                            }
                            logger.Log($"Получено строк: {records.Count}");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                // Не валим весь отчёт, если вторая БД недоступна
                logger.Log($"Ошибка получения данных миелограммы: {ex}");
            }
            return records;
        }
        #endregion

        // чтение конфигурации цветов из JSON
        #region Конфигурация цветов (JSON)
        private ReportsConfig LoadReportsConfig()
        {
            string configPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, ConfigFileName);
            if (!File.Exists(configPath))
            {
                logger.Log($"Файл конфигурации цветов не найден: {configPath}. Используется цвет по умолчанию (зелёный).");
                return new ReportsConfig();
            }

            try
            {
                string json = File.ReadAllText(configPath);
                var config = JsonSerializer.Deserialize<ReportsConfig>(json, new JsonSerializerOptions
                {
                    PropertyNameCaseInsensitive = true,
                    ReadCommentHandling = JsonCommentHandling.Skip,
                    AllowTrailingCommas = true
                });
                return config ?? new ReportsConfig();
            }
            catch (Exception ex)
            {
                logger.Log($"Ошибка чтения файла конфигурации цветов: {ex.Message}");
                return new ReportsConfig();
            }
        }

        private Color GetBlockColor(string operatorName, ReportColorConfig reportConfig, Color defaultColor)
        {
            if (reportConfig?.Categories != null)
            {
                foreach (var category in reportConfig.Categories)
                {
                    if (category?.Employees == null) continue;
                    if (category.Employees.Any(e =>
                            string.Equals(e?.Trim(), operatorName?.Trim(), StringComparison.OrdinalIgnoreCase)))
                    {
                        return ParseColor(category.Color, defaultColor);
                    }
                }
            }
            return defaultColor;
        }

        private Color ParseColor(string colorName, Color defaultColor)
        {
            return (colorName ?? string.Empty).Trim().ToLowerInvariant() switch
            {
                "red" => Color.FromArgb(255, 200, 200),    // красный — врачи
                "green" => Color.FromArgb(200, 255, 200),  // зелёный — лаборанты
                _ => defaultColor
            };
        }


        #endregion

        #region формирование отчета excel

        private void CreateExcelReport(List<WorkloadRecord> data, string filePath)
        {
            ExcelPackage.License.SetNonCommercialPersonal("FNKC");
            logger.Log("Формирование Excel отчета...");

            using (var package = new ExcelPackage())
            {
                CreateCombinedSheet(package, data);
                package.SaveAs(new FileInfo(filePath));
            }
        }

        // Единый лист: блок на каждого сотрудника
        private void CreateCombinedSheet(ExcelPackage package, List<WorkloadRecord> data)
        {
            var ws = package.Workbook.Worksheets.Add("Нагрузка сотрудников");

            var dates = data.Select(r => r.Date).Distinct().OrderBy(d => d).ToList();
            var operators = data.Select(r => r.OperatorName).Distinct().OrderBy(o => o).ToList();

            // цвет по JSON - конфигу
            var config = LoadReportsConfig();
            var reportConfig = config.Reports?.FirstOrDefault(r =>
                string.Equals(r.ReportKey, ReportKey, StringComparison.OrdinalIgnoreCase));
            Color defaultColor = ParseColor(reportConfig?.DefaultColor, Color.FromArgb(200, 255, 200));

            int totalCols = 2 + dates.Count + 2; // Тип, Услуга/Тест, dates..., Итого, Среднее
            int currentRow = 1;

            foreach (var op in operators)
            {
                // цвет блока по конфигу(зелёный/ красный)
                Color blockColor = GetBlockColor(op, reportConfig, defaultColor);
                Color lightTint = Color.FromArgb(
                    255 - (255 - blockColor.R) / 4,
                    255 - (255 - blockColor.G) / 4,
                    255 - (255 - blockColor.B) / 4);

                // Заголовок блока: имя сотрудника
                ws.Cells[currentRow, 1].Value = op;
                using (var header = ws.Cells[currentRow, 1, currentRow, totalCols])
                {
                    header.Merge = true;
                    header.Style.Font.Bold = true;
                    header.Style.Font.Size = 12;
                    header.Style.Fill.PatternType = ExcelFillStyle.Solid;
                    header.Style.Fill.BackgroundColor.SetColor(blockColor);
                    header.Style.HorizontalAlignment = ExcelHorizontalAlignment.Left;
                    header.Style.VerticalAlignment = ExcelVerticalAlignment.Center;
                    header.Style.Border.BorderAround(ExcelBorderStyle.Medium);
                }
                currentRow++;

                // Шапка таблицы
                int colHeaderRow = currentRow;
                ws.Cells[currentRow, 1].Value = "Тип";
                ws.Cells[currentRow, 2].Value = "Услуга / Тест";
                int c = 3;
                foreach (var d in dates) { ws.Cells[currentRow, c++].Value = d.ToString("dd.MM"); }
                ws.Cells[currentRow, c].Value = "Итого";
                int totalCountCol = c;
                c++;
                ws.Cells[currentRow, c].Value = "Среднее, мин";
                int avgCol = c;

                using (var hdr = ws.Cells[currentRow, 1, currentRow, totalCols])
                {
                    hdr.Style.Font.Bold = true;
                    hdr.Style.Fill.PatternType = ExcelFillStyle.Solid;
                    hdr.Style.Fill.BackgroundColor.SetColor(Color.LightGray);
                    hdr.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                }
                currentRow++;

                // Строки по услугам/тестам
                var opRecords = data.Where(r => r.OperatorName == op).ToList();
                var items = opRecords
                    .Select(r => (r.ItemType, r.ItemName))
                    .Distinct()
                    .OrderBy(x => x.ItemType).ThenBy(x => x.ItemName)
                    .ToList();

                foreach (var item in items)
                {
                    ws.Cells[currentRow, 1].Value = item.ItemType;
                    ws.Cells[currentRow, 2].Value = item.ItemName;

                    int rowTotal = 0;
                    double rowWeightedMin = 0;
                    int cc = 3;
                    for (int i = 0; i < dates.Count; i++)
                    {
                        var rec = opRecords.FirstOrDefault(r =>
                            r.Date == dates[i] && r.ItemType == item.ItemType && r.ItemName == item.ItemName);
                        int cnt = rec?.Count ?? 0;
                        ws.Cells[currentRow, cc++].Value = cnt;
                        rowTotal += cnt;
                        if (rec != null) rowWeightedMin += rec.AvgDurationMinutes * cnt;
                    }

                    ws.Cells[currentRow, totalCountCol].Value = rowTotal;
                    double itemAvg = rowTotal > 0 ? Math.Round(rowWeightedMin / rowTotal) : 0;
                    ws.Cells[currentRow, avgCol].Value = rowTotal > 0 ? (object)(int)itemAvg : "-";

                    currentRow++;
                }

                // Итоговая строка по сотруднику
                ws.Cells[currentRow, 1].Value = "ИТОГО по сотруднику";
                ws.Cells[currentRow, 1, currentRow, 2].Merge = true;
                int cc2 = 3;
                for (int i = 0; i < dates.Count; i++)
                {
                    int dayTotal = opRecords.Where(r => r.Date == dates[i]).Sum(r => r.Count);
                    ws.Cells[currentRow, cc2++].Value = dayTotal;
                }

                int empTotal = opRecords.Sum(r => r.Count);
                double empWeighted = opRecords.Sum(r => r.AvgDurationMinutes * r.Count);
                ws.Cells[currentRow, totalCountCol].Value = empTotal;
                double empAvg = empTotal > 0 ? Math.Round(empWeighted / empTotal) : 0;
                ws.Cells[currentRow, avgCol].Value = empTotal > 0 ? (object)(int)empAvg : "-";

                // Оформление блока
                // 1. Лёгкая цветовая заливка строк данных (кроме шапки и итога)
                int dataStartRow = colHeaderRow + 1;
                int dataEndRow = currentRow - 1;
                if (dataEndRow >= dataStartRow)
                {
                    using (var dataBlock = ws.Cells[dataStartRow, 1, dataEndRow, totalCols])
                    {
                        dataBlock.Style.Fill.PatternType = ExcelFillStyle.Solid;
                        dataBlock.Style.Fill.BackgroundColor.SetColor(lightTint);
                    }
                }

                // 2. Итоговая строка: жирный + светло-серый
                using (var totalRow = ws.Cells[currentRow, 1, currentRow, totalCols])
                {
                    totalRow.Style.Font.Bold = true;
                    totalRow.Style.Fill.PatternType = ExcelFillStyle.Solid;
                    totalRow.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(225, 225, 225));
                }

                // 3. Рамка вокруг всей таблицы блока
                using (var blockRange = ws.Cells[colHeaderRow, 1, currentRow, totalCols])
                {
                    blockRange.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                    blockRange.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                    blockRange.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                    blockRange.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                }

                // 4. Пустая строка между блоками
                currentRow++;
                currentRow++;
            }

            ws.Cells.AutoFitColumns();
        }

        #endregion
    }
}