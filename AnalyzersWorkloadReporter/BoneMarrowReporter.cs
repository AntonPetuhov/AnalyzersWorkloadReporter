using Microsoft.Data.SqlClient;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Net.NetworkInformation;
using System.Text;
using static System.Runtime.InteropServices.JavaScript.JSType;

namespace AnalyzersWorkloadReporter
{
    public class BoneMarrowReporter
    {
        private const string ReportKey = "BoneMarrow";
        //private const string ReportKey = "TestReport";
        private readonly ReportMailSettings settings;

        private readonly Logger logger;
        private readonly MailSender mailSender;

        string user = "ReportUser";
        string password = "Ru123456";
        string myeloConnectionString = "Server=LIS-DATA\\MSSQL;Database=KdlDB;MultipleActiveResultSets=true;TrustServerCertificate=True;";
        string user_ = "mielogrammauser";
        string password_ = "Qw123456";
        string punctatesConnectionString = "Server=CGM-APP11\\SQLCGMAPP11;Database=KDLPROD;MultipleActiveResultSets=true;TrustServerCertificate=True;";

        /*
        string[] emailsTo = { "anton.petuhov@dgoi.ru" }; // кому отправляем отчет
        private const string send_mail_subj = "Отчет по количеству пунктатов КМ";
        private const string send_mail_text = "Отчет по количеству пунктатов КМ";
        */

        public BoneMarrowReporter(Logger logger)
        {
            this.logger = logger;
            this.settings = new ReportMailSettings();
            mailSender = new MailSender(logger);
        }

        // Вспомогательный класс для хранения записи из БД
        private class BoneMarrowRecord
        {
            public DateTime Date { get; set; }
            public string Name { get; set; }
            public int Count { get; set; }
        }

        public async Task GenerateReportAsync(DateTime startDate, DateTime endDate)
        {
            try
            {
                logger.Log($"Начало формирования отчета по пунктатам КМ. Дата формирования: {DateTime.Now.ToString()}");

                List<BoneMarrowRecord> records = new List<BoneMarrowRecord>();

                //DateTime endDate = DateTime.Today.AddDays(-1);
                //DateTime startDate = endDate.AddDays(-6);
                logger.Log($"Период отчёта С: {startDate:dd.MM.yyyy} По: {endDate:dd.MM.yyyy}");

                // Загрузка данных и формирование Excel

                logger.Log($"Получение данных из БД...");
                records = GetDataFromDB(startDate, endDate);

                if (records == null || records.Count == 0)
                {
                    logger.Log("Нет данных для формирования отчёта.");
                    return;
                }

                // Получаем данные из KDLRPOD..ThyroidView
                var otherPunctates = GetOtherPunctatesFromDB(startDate, endDate);

                // Получаем данные по цитохимическим исследованиям
                var cytochemistry = GetCytochemistryFromDB(startDate, endDate);

                // Формируем Excel-файл
                //string fileName = $"Отчёт по пунктатам костного мозга с {startDate:dd.MM.yyyy} по {endDate:dd.MM.yyyy}.xlsx";
                string fileName = $"Отчёт по пунктатам с {startDate.ToShortDateString()}.xlsx";
                string filePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, fileName);
                //CreateExcelReport(records, otherPunctates, filePath, startDate, endDate);
                CreateExcelReport(records, otherPunctates, cytochemistry, filePath, startDate, endDate);

                logger.Log($"Отправка отчета на почту.");
                try
                {
                    // отправка отчета на email
                    //var emailService = new MailSender(reportlogger);

                    //var emailService = new MailSender(logger, emailsTo, send_mail_subj, send_mail_text);
                    //emailService.SendEmailAsync(filePath);

                    var mailSettings = settings.GetSettings(ReportKey);
                    var emailService = new MailSender(logger, mailSettings.emailsTo, mailSettings.mail_subject, mailSettings.mail_body);

                    emailService.SendEmailAsync(filePath);
                }
                catch (Exception ex)
                {
                    logger.Log(ex.ToString());
                }

            }
            catch (Exception ex)
            {
                logger.Log($"Ошибка при формировании отчёта по пунктатам: {ex}");
            }
        }

        #region получение данных из БД
        // Пунктаты КМ
        private List<BoneMarrowRecord> GetDataFromDB(DateTime startDate, DateTime endDate)
        {
            var records = new List<BoneMarrowRecord>();

            myeloConnectionString = string.Concat(myeloConnectionString, $"User Id = {user}; Password = {password}");

            #region запрос старый
            string query_ = "SELECT CAST(rs.Req_Status_Chg_Date AS DATE) AS Дата, 'Принято заказов' AS Название, COUNT(DISTINCT rs.Request) AS Количество " +
                           "FROM Request.Request_Status rs " +
                           //"WHERE rs.status = 2 AND rs.Req_Status_Chg_Date >= @StartDate AND rs.Req_Status_Chg_Date < DATEADD(DAY, 1, @EndDate) " +
                           "WHERE rs.status = 2 AND rs.Req_Status_Chg_Date >= @StartDate AND rs.Req_Status_Chg_Date <= @EndDate " +
                           "GROUP BY CAST(rs.Req_Status_Chg_Date AS DATE) " +
                           "UNION ALL " +
                           "SELECT CAST(reg.RegDate AS DATE) AS Дата, 'Принято пунктатов' AS Название, COUNT(s.Biomaterial) AS Количество " +
                           "FROM Request.Sample s " +
                           "CROSS APPLY(SELECT rs2.Req_Status_Chg_Date AS RegDate FROM Request.Request_Status rs2 WHERE rs2.Request = s.Request AND rs2.Status = 2) reg " +
                           //"WHERE reg.RegDate >= @StartDate AND reg.RegDate < DATEADD(DAY, 1, @EndDate) " +
                           "WHERE reg.RegDate >= @StartDate AND reg.RegDate <= @EndDate " +
                           "GROUP BY CAST(reg.RegDate AS DATE) " +
                           "UNION ALL " +
                           "SELECT CAST(val.ValDate AS DATE) AS Дата, 'Выдано заключений - описание' AS Название, COUNT(DISTINCT dfr.Request) AS Количество " +
                           "FROM Request.Dyn_Field_Req dfr " +
                           "CROSS APPLY(SELECT rs3.Req_Status_Chg_Date AS ValDate FROM Request.Request_Status rs3 WHERE rs3.Request = dfr.Request AND rs3.Status = 7) val " +
                           //"WHERE dfr.Dyn_Field_Item IN(65, 66, 68, 102) AND val.ValDate >= @StartDate AND val.ValDate < DATEADD(DAY, 1, @EndDate) " +
                           "WHERE dfr.Dyn_Field_Item IN(65, 66, 68, 102) AND val.ValDate >= @StartDate AND val.ValDate <= @EndDate " +
                           "GROUP BY CAST(val.ValDate AS DATE) " +
                           "UNION ALL " +
                           "SELECT CAST(val.ValDate AS DATE) AS Дата, 'Выдано заключений - поиск' AS Название, COUNT(DISTINCT dfr.Request) AS Количество " +
                           "FROM Request.Dyn_Field_Req dfr " +
                           "CROSS APPLY(SELECT rs3.Req_Status_Chg_Date AS ValDate FROM Request.Request_Status rs3 WHERE rs3.Request = dfr.Request AND rs3.Status = 7) val " +
                           //"WHERE dfr.Dyn_Field_Item IN(65, 67, 68, 101, 102, 103) AND val.ValDate >= @StartDate AND val.ValDate < DATEADD(DAY, 1, @EndDate) " +
                           "WHERE dfr.Dyn_Field_Item IN(65, 67, 68, 101, 102, 103) AND val.ValDate >= @StartDate AND val.ValDate <= @EndDate " +
                           "GROUP BY CAST(val.ValDate AS DATE) " +
                           "UNION ALL " +
                           "SELECT CAST(val.ValDate AS DATE) AS Дата, 'Выдано заключений - Заключения ОЛ' AS Название, COUNT(DISTINCT dfr.Request) AS Количество " +
                           "FROM Request.Dyn_Field_Req dfr " +
                           "CROSS APPLY(SELECT rs3.Req_Status_Chg_Date AS ValDate FROM Request.Request_Status rs3 WHERE rs3.Request = dfr.Request AND rs3.Status = 7) val " +
                           //"WHERE dfr.Dyn_Field_Item IN(70, 71, 72, 73, 74, 75, 76, 77, 78, 79, 80, 81, 82, 83, 84, 85, 86, 87, 88, 89, 90, 91, 92, 93, 94, 95, 96, 97, 98, 99) AND val.ValDate >= @StartDate AND val.ValDate < DATEADD(DAY, 1, @EndDate) " +
                           "WHERE dfr.Dyn_Field_Item IN(70, 71, 72, 73, 74, 75, 76, 77, 78, 79, 80, 81, 82, 83, 84, 85, 86, 87, 88, 89, 90, 91, 92, 93, 94, 95, 96, 97, 98, 99) AND val.ValDate >= @StartDate AND val.ValDate <= @EndDate " +
                           "GROUP BY CAST(val.ValDate AS DATE) " +
                           "UNION ALL " +
                           "SELECT CAST(val.ValDate AS DATE) AS Дата, 'Выдано заключений - материал не диагностический' AS Название, COUNT(DISTINCT dfr.Request) AS Количество " +
                           "FROM Request.Dyn_Field_Req dfr " +
                           "CROSS APPLY(SELECT rs3.Req_Status_Chg_Date AS ValDate FROM Request.Request_Status rs3 WHERE rs3.Request = dfr.Request AND rs3.Status = 7) val " +
                           //"WHERE dfr.Dyn_Field_Item IN(69) AND val.ValDate >= @StartDate AND val.ValDate < DATEADD(DAY, 1, @EndDate) " +
                           "WHERE dfr.Dyn_Field_Item IN(69) AND val.ValDate >= @StartDate AND val.ValDate <= @EndDate " +
                           "GROUP BY CAST(val.ValDate AS DATE) " +
                           "UNION ALL " +
                           "SELECT CAST(val2.ValDate AS DATE) AS Дата, 'Выдано пунктатов' AS Название, COUNT(s2.Biomaterial) AS Количество " +
                           "FROM Request.Sample s2 " +
                           "CROSS APPLY(SELECT rs4.Req_Status_Chg_Date AS ValDate FROM Request.Request_Status rs4 WHERE rs4.Request = s2.Request AND rs4.Status = 7) val2 " +
                           //"WHERE val2.ValDate >= @StartDate AND val2.ValDate < DATEADD(DAY, 1, @EndDate) " +
                           "WHERE val2.ValDate >= @StartDate AND val2.ValDate <= @EndDate " +
                           "GROUP BY CAST(val2.ValDate AS DATE)";
            #endregion

            string query = "SELECT CAST(rs.Req_Status_Chg_Date AS DATE) AS Дата, 'Принято заказов' AS Название, COUNT(DISTINCT rs.Request) AS Количество " +
                           "FROM Request.Request_Status rs " +
                           "WHERE rs.status = 2 AND rs.Req_Status_Chg_Date >= @StartDate AND rs.Req_Status_Chg_Date <= @EndDate " +
                           "GROUP BY CAST(rs.Req_Status_Chg_Date AS DATE) " +
                           "UNION ALL " +
                           "SELECT CAST(reg.RegDate AS DATE) AS Дата, 'Принято пунктатов' AS Название, COUNT(s.Biomaterial) AS Количество " +
                           "FROM Request.Sample s " +
                           "CROSS APPLY(SELECT rs2.Req_Status_Chg_Date AS RegDate FROM Request.Request_Status rs2 WHERE rs2.Request = s.Request AND rs2.Status = 2) reg " +
                           "WHERE reg.RegDate >= @StartDate AND reg.RegDate <= @EndDate " +
                           "GROUP BY CAST(reg.RegDate AS DATE) " +
                           "UNION ALL " +
                           "SELECT CAST(val.ValDate AS DATE) AS Дата, 'Выдано заключений - описание' AS Название, COUNT(DISTINCT dfr.Request) AS Количество " +
                           "FROM Request.Dyn_Field_Req dfr " +
                           "CROSS APPLY(SELECT rs3.Req_Status_Chg_Date AS ValDate FROM Request.Request_Status rs3 WHERE rs3.Request = dfr.Request AND rs3.Status = 7) val " +
                           "WHERE dfr.Dyn_Field_Item IN(65, 66, 68, 102) AND val.ValDate >= @StartDate AND val.ValDate <= @EndDate " +
                           "GROUP BY CAST(val.ValDate AS DATE) " +
                           "UNION ALL " +
                           "SELECT CAST(val2.ValDate AS DATE) AS Дата, 'Выдано пунктатов - описание' AS Название, COUNT(s2.Biomaterial) AS Количество " +
                           "FROM Request.Sample s2 " +
                           "CROSS APPLY (SELECT rs4.Req_Status_Chg_Date AS ValDate FROM Request.Request_Status rs4 WHERE rs4.Request = s2.Request AND rs4.Status = 7) val2 " +
                           "WHERE val2.ValDate >= @StartDate AND val2.ValDate <= @EndDate AND " +
                           "EXISTS (SELECT * FROM Request.Dyn_Field_Req dfr " +
                           "WHERE dfr.Request = s2.Request AND dfr.Dyn_Field_Item IN (65, 66, 68, 102)) GROUP BY CAST(val2.ValDate AS DATE) " +
                           "UNION ALL " +
                           "SELECT CAST(val.ValDate AS DATE) AS Дата, 'Выдано заключений - поиск' AS Название, COUNT(DISTINCT dfr.Request) AS Количество " +
                           "FROM Request.Dyn_Field_Req dfr " +
                           "CROSS APPLY(SELECT rs3.Req_Status_Chg_Date AS ValDate FROM Request.Request_Status rs3 WHERE rs3.Request = dfr.Request AND rs3.Status = 7) val " +
                           "WHERE dfr.Dyn_Field_Item IN(65, 67, 68, 101, 102, 103) AND val.ValDate >= @StartDate AND val.ValDate <= @EndDate " +
                           "GROUP BY CAST(val.ValDate AS DATE) " +
                           "UNION ALL " +
                           "SELECT CAST(val2.ValDate AS DATE) AS Дата, 'Выдано пунктатов - поиск' AS Название, COUNT(s2.Biomaterial) AS Количество " +
                           "FROM Request.Sample s2 " +
                           "CROSS APPLY (SELECT rs4.Req_Status_Chg_Date AS ValDate FROM Request.Request_Status rs4 WHERE rs4.Request = s2.Request AND rs4.Status = 7) val2 " +
                           "WHERE val2.ValDate >= @StartDate AND val2.ValDate <= @EndDate AND " +
                           "EXISTS (SELECT * FROM Request.Dyn_Field_Req dfr " +
                           "WHERE dfr.Request = s2.Request AND dfr.Dyn_Field_Item IN (65, 67, 68, 101, 102, 103)) GROUP BY CAST(val2.ValDate AS DATE) " +
                           "UNION ALL " +
                           "SELECT CAST(val.ValDate AS DATE) AS Дата, 'Выдано заключений - Заключения ОЛ' AS Название, COUNT(DISTINCT dfr.Request) AS Количество " +
                           "FROM Request.Dyn_Field_Req dfr " +
                           "CROSS APPLY(SELECT rs3.Req_Status_Chg_Date AS ValDate FROM Request.Request_Status rs3 WHERE rs3.Request = dfr.Request AND rs3.Status = 7) val " +
                           "WHERE dfr.Dyn_Field_Item IN (70, 71, 72, 73, 74, 75, 76, 77, 78, 79, 80, 81, 82, 83, 84, 85, 86, 87, 88, 89, 90, 91, 92, 93, 94, 95, 96, 97, 98, 99) AND val.ValDate >= @StartDate AND val.ValDate <= @EndDate " +
                           "GROUP BY CAST(val.ValDate AS DATE) " +
                           "UNION ALL " +
                           "SELECT CAST(val2.ValDate AS DATE) AS Дата, 'Выдано пунктатов - Заключения ОЛ' AS Название, COUNT(s2.Biomaterial) AS Количество " +
                           "FROM Request.Sample s2 " +
                           "CROSS APPLY (SELECT rs4.Req_Status_Chg_Date AS ValDate FROM Request.Request_Status rs4 WHERE rs4.Request = s2.Request AND rs4.Status = 7) val2 " +
                           "WHERE val2.ValDate >= @StartDate AND val2.ValDate <= @EndDate AND " +
                           "EXISTS (SELECT * FROM Request.Dyn_Field_Req dfr " +
                           "WHERE dfr.Request = s2.Request AND dfr.Dyn_Field_Item IN (70, 71, 72, 73, 74, 75, 76, 77, 78, 79, 80, 81, 82, 83, 84, 85, 86, 87, 88, 89, 90, 91, 92, 93, 94, 95, 96, 97, 98, 99)) GROUP BY CAST(val2.ValDate AS DATE) " +
                           "UNION ALL " +
                           "SELECT CAST(val.ValDate AS DATE) AS Дата, 'Выдано заключений - материал не диагностический' AS Название, COUNT(DISTINCT dfr.Request) AS Количество " +
                           "FROM Request.Dyn_Field_Req dfr " +
                           "CROSS APPLY(SELECT rs3.Req_Status_Chg_Date AS ValDate FROM Request.Request_Status rs3 WHERE rs3.Request = dfr.Request AND rs3.Status = 7) val " +
                           "WHERE dfr.Dyn_Field_Item IN (69) AND val.ValDate >= @StartDate AND val.ValDate <= @EndDate " +
                           "GROUP BY CAST(val.ValDate AS DATE) " +
                           "UNION ALL " +
                           "SELECT CAST(val2.ValDate AS DATE) AS Дата, 'Выдано пунктатов - материал не диагностический' AS Название, COUNT(s2.Biomaterial) AS Количество " +
                           "FROM Request.Sample s2 " +
                           "CROSS APPLY (SELECT rs4.Req_Status_Chg_Date AS ValDate FROM Request.Request_Status rs4 WHERE rs4.Request = s2.Request AND rs4.Status = 7) val2 " +
                           "WHERE val2.ValDate >= @StartDate AND val2.ValDate <= @EndDate AND " +
                           "EXISTS (SELECT * FROM Request.Dyn_Field_Req dfr " +
                           "WHERE dfr.Request = s2.Request AND dfr.Dyn_Field_Item IN (69)) GROUP BY CAST(val2.ValDate AS DATE) " +
                           "UNION ALL " +
                           "SELECT CAST(val2.ValDate AS DATE) AS Дата, 'Выдано пунктатов ВСЕГО' AS Название, COUNT(s2.Biomaterial) AS Количество " +
                           "FROM Request.Sample s2 " +
                           "CROSS APPLY(SELECT rs4.Req_Status_Chg_Date AS ValDate FROM Request.Request_Status rs4 WHERE rs4.Request = s2.Request AND rs4.Status = 7) val2 " +
                           "WHERE val2.ValDate >= @StartDate AND val2.ValDate <= @EndDate " +
                           "GROUP BY CAST(val2.ValDate AS DATE)";

            using (SqlConnection connection = new SqlConnection(myeloConnectionString))
            {
                connection.Open();

                SqlCommand command = new SqlCommand(query, connection);
                using (command)
                {
                    // создаем параметры для дат валидации
                    SqlParameter dateFromParam = new SqlParameter("@StartDate", startDate);
                    command.Parameters.Add(dateFromParam);
                    SqlParameter dateToParam = new SqlParameter("@EndDate", endDate);
                    command.Parameters.Add(dateToParam);

                    logger.Log($"Получение данных по миелограммам (кол-ву пунктатов КМ)");
                    logger.Log($"{command.CommandText}");

                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        if (reader.HasRows)
                        {
                            while (reader.Read())
                            {
                                records.Add(new BoneMarrowRecord
                                {
                                    Date = reader.GetDateTime(0),
                                    Name = reader.GetString(1),
                                    Count = reader.GetInt32(2)
                                });
                            }

                            logger.Log($"Данные получены.");
                        }
                    }
                }
            }
            return records;
        }

        // Цитохимические исследования
        private List<BoneMarrowRecord> GetCytochemistryFromDB(DateTime startDate, DateTime endDate)
        {
            var records = new List<BoneMarrowRecord>();

            string connStr = string.Concat(myeloConnectionString, $"User Id = {user}; Password = {password}");

            string query = """
                 SELECT
                    CAST(rs.Req_Status_Chg_Date AS DATE) AS Дата,
                    t.Test_Name                          AS Название,
                    COUNT(rt.Test)                       AS Количество
                FROM Request.Request_Test rt
                JOIN Test.Test t                    ON t.Test_ID  = rt.Test
                JOIN Request.Request_Status rs      ON rs.Request = rt.Request
                WHERE rt.Test IN (481, 482, 483, 484, 485)
                  AND rt.Validation_Date IS NOT NULL
                  AND rs.Status = 7
                  AND rs.Req_Status_Chg_Date >= @StartDate
                  AND rs.Req_Status_Chg_Date <= @EndDate
                GROUP BY CAST(rs.Req_Status_Chg_Date AS DATE), t.Test_ID, t.Test_Name
                ORDER BY Дата, t.Test_Name;
                """;

            using (SqlConnection connection = new SqlConnection(connStr))
            {
                connection.Open();
                using (SqlCommand command = new SqlCommand(query, connection))
                {
                    command.Parameters.Add(new SqlParameter("@StartDate", startDate));
                    command.Parameters.Add(new SqlParameter("@EndDate", endDate));

                    logger.Log("Получение данных по цитохимическим исследованиям");
                    logger.Log(command.CommandText);

                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            if (reader.IsDBNull(0)) continue;

                            records.Add(new BoneMarrowRecord
                            {
                                Date = reader.GetDateTime(0),
                                Name = reader.IsDBNull(1) ? "-" : reader.GetString(1),
                                Count = reader.IsDBNull(2) ? 0 : reader.GetInt32(2)
                            });
                        }
                        logger.Log($"Цитохимия: получено строк — {records.Count}");
                    }
                }
            }

            return records;

        }

        // Другие пунктаты
        private List<BoneMarrowRecord> GetOtherPunctatesFromDB(DateTime startDate, DateTime endDate)
        {
            var records = new List<BoneMarrowRecord>();

            punctatesConnectionString = string.Concat(punctatesConnectionString, $"User Id = {user_}; Password = {password_}");

            string query = "SELECT CAST(tv.[Дата исследования] AS DATE) AS День, CASE tv.[Код теста] " +
                "WHEN 'КИ1325' THEN 'Пунктаты ЩЖ' " +
                "WHEN 'КИ1326' THEN 'Пунктаты слюнной железы' " +
                "WHEN 'КИ1327' THEN 'Пунктаты лимфоузлов' " +
                "WHEN 'КИ1328' THEN 'Пунктаты паращитовидной железы' END AS Название, " +
                "SUM(ISNULL(TRY_CAST(tv.Результат AS FLOAT), 0)) AS Количество " +
                "FROM KDLPROD..ThyroidReportView tv " +
                "WHERE tv.[Код теста] IN ('КИ1325', 'КИ1326', 'КИ1327', 'КИ1328') AND tv.[Дата исследования] >= @StartDate AND tv.[Дата исследования] <= @EndDate " +
                "GROUP BY CAST(tv.[Дата исследования] AS DATE), " +
                "CASE tv.[Код теста] " +
                "WHEN 'КИ1325' THEN 'Пунктаты ЩЖ' " +
                "WHEN 'КИ1326' THEN 'Пунктаты слюнной железы' " +
                "WHEN 'КИ1327' THEN 'Пунктаты лимфоузлов' " +
                "WHEN 'КИ1328' THEN 'Пунктаты паращитовидной железы' " +
                "END " +
                "ORDER BY День, Название;";

            using (SqlConnection connection = new SqlConnection(punctatesConnectionString))
            {
                connection.Open();

                SqlCommand command = new SqlCommand(query, connection);
                using (command)
                {
                    // создаем параметры для дат валидации
                    SqlParameter dateFromParam = new SqlParameter("@StartDate", startDate);
                    command.Parameters.Add(dateFromParam);
                    SqlParameter dateToParam = new SqlParameter("@EndDate", endDate);
                    command.Parameters.Add(dateToParam);

                    logger.Log($"Получение данных по количеству пунктатов (ЩЖ, ЛУ, ПЩЖ, СЖ)");
                    logger.Log($"{command.CommandText}");

                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        if (reader.HasRows)
                        {
                            while (reader.Read())
                            {
                                records.Add(new BoneMarrowRecord
                                {
                                    Date = reader.IsDBNull(0) ? startDate : reader.GetDateTime(0),
                                    Name = reader.IsDBNull(1) ? "-" : reader.GetString(1),
                                    //Count = reader.GetInt32(2)
                                    Count = reader.IsDBNull(2) ? 0 : (int)reader.GetDouble(2)
                                });
                            }

                            logger.Log($"Данные получены.");
                        }
                        else
                        {
                            records.Add(new BoneMarrowRecord
                            {
                                Date = startDate,
                                Name = "-",
                                Count = 0
                            });
                        }
                    }
                }
            }

            return records;
        }

        #endregion

        #region формирование отчета в excel
        private void CreateExcelReport(List<BoneMarrowRecord> data, List<BoneMarrowRecord> dataList2, List<BoneMarrowRecord> cytochemistry, string filePath, DateTime startDate, DateTime endDate)
        {
            ExcelPackage.License.SetNonCommercialPersonal("FNKC");

            logger.Log($"Фомрирование Excel отчета...");

            using (var package = new ExcelPackage())
            {
                var worksheet = package.Workbook.Worksheets.Add("Пунктаты КМ");

                // Получаем все уникальные даты (отсортированные)
                var dates = data.Select(r => r.Date).Distinct().OrderBy(d => d).ToList();

                // Получаем все уникальные названия категорий 
                var categories = data.Select(r => r.Name).Distinct().ToList();

                // группы - принято, выдано, список кортежей
                var groups = new List<(string GroupName, List<string> Categories)>
                {
                    ("Принято", new List<string> { "Принято заказов", "Принято пунктатов" }),
                    ("Выдано", new List<string> { "Выдано заключений - описание", "Выдано пунктатов - описание",  
                                                  "Выдано заключений - поиск", "Выдано пунктатов - поиск", 
                                                  "Выдано заключений - Заключения ОЛ", "Выдано пунктатов - Заключения ОЛ",
                                                  "Выдано заключений - материал не диагностический", "Выдано пунктатов - материал не диагностический",
                                                  "Выдано пунктатов ВСЕГО" })
                };

                // заполнение заголовков: первая колонка "Показатель", затем даты, последняя "Итого"
                int colIndex = 1;
                worksheet.Cells[1, colIndex].Value = "Показатель";
                colIndex++;

                foreach (var date in dates)
                {
                    worksheet.Cells[1, colIndex].Value = date.ToString("dd.MM");
                    colIndex++;
                }

                int totalCol = colIndex; // номер колонки "Итого"
                // Колонка "Итого"
                worksheet.Cells[1, colIndex].Value = "Итого";

                int currentRow = 2; // начинаем со второй строки 

                // Накопление сумм по дням. 
                var groupSumsByDay = new Dictionary<string, int[]>
                {
                    { "Принято", new int[dates.Count] },
                    { "Выдано", new int[dates.Count] }
                };

                // Общие итоги по группам (сумма за все дни)
                var groupTotalSums = new Dictionary<string, int>
                {
                    { "Принято", 0 },
                    { "Выдано", 0 }
                };

                // Проходим по группам
                foreach (var group in groups)
                {
                    // для каждой категории
                    foreach (var cat in group.Categories)
                    {
                        if (!categories.Contains(cat))
                            continue; 

                        worksheet.Cells[currentRow, 1].Value = cat; // название категории в первом столбце
                        int rowSum = 0; //rowSum – сумма по дням для этой категории(записывается в колонку «Итого»).
                        int col = 2;
                        for (int i = 0; i < dates.Count; i++)
                        {
                            var record = data.FirstOrDefault(r => r.Date == dates[i] && r.Name == cat); // ищет первую запись по двум критериям
                            int count = record?.Count ?? 0;
                            worksheet.Cells[currentRow, col].Value = count;
                            rowSum += count; 
                            //groupSumsByDay[group.GroupName][i] += count; // накапливает сумму по дням для всех категорий группы.
                            col++;
                        }

                        // Итого по строке
                        worksheet.Cells[currentRow, totalCol].Value = rowSum;
                        //groupTotalSums[group.GroupName] += rowSum;
                        //currentRow++;

                        // Применение цвета для всей строки
                        using (var rowRange = worksheet.Cells[currentRow, 1, currentRow, totalCol])
                        {
                            if (group.GroupName == "Принято")
                            {
                                rowRange.Style.Fill.PatternType = ExcelFillStyle.Solid;
                                rowRange.Style.Fill.BackgroundColor.SetColor(Color.LightGreen);
                            }
                            else if (cat == "Выдано пунктатов ВСЕГО")
                            {
                                rowRange.Style.Fill.PatternType = ExcelFillStyle.Solid;
                                rowRange.Style.Fill.BackgroundColor.SetColor(Color.LightYellow);
                            }
                            else // Выдано (кроме "Выдано пунктатов ВСЕГО")
                            {
                                rowRange.Style.Fill.PatternType = ExcelFillStyle.Solid;
                                rowRange.Style.Fill.BackgroundColor.SetColor(Color.LightBlue);
                            }
                        }

                        currentRow++;
                    }

                    /*
                    // Добавляем строку подитога для этой группы, после обработки всех категорий группы
                    // проверка = ли свойство GroupName текущего объекта group строке "Принято".
                    // условие? если_истина : если_ложь
                    string subTotalLabel = group.GroupName == "Принято" ? "Подитог по принятым" : "Подитог по выданным";
                    worksheet.Cells[currentRow, 1].Value = subTotalLabel;
                    worksheet.Cells[currentRow, 1].Style.Font.Bold = true;

                    int colSub = 2;
                    int groupTotal = 0;
                    for (int i = 0; i < dates.Count; i++)
                    {
                        int sum = groupSumsByDay[group.GroupName][i];
                        worksheet.Cells[currentRow, colSub].Value = sum;
                        worksheet.Cells[currentRow, colSub].Style.Font.Bold = true;
                        groupTotal += sum;
                        colSub++;
                    }
                    // Итого по группе
                    worksheet.Cells[currentRow, totalCol].Value = groupTotal;
                    worksheet.Cells[currentRow, totalCol].Style.Font.Bold = true;
                    */

                    //currentRow++;
                }

                #region Форматирование
                // Определяем последнюю строку и столбец
                int lastRow = currentRow - 1;
                int lastCol = totalCol;

                // Заголовки
                using (var headerRange = worksheet.Cells[1, 1, 1, lastCol])
                {
                    headerRange.Style.Font.Bold = true;
                    headerRange.Style.Fill.PatternType = ExcelFillStyle.Solid;
                    headerRange.Style.Fill.BackgroundColor.SetColor(Color.LightGray);
                    headerRange.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                    headerRange.Style.Border.BorderAround(ExcelBorderStyle.Thin);
                }

                // Границы для всех данных
                using (var dataRange = worksheet.Cells[2, 1, lastRow, lastCol])
                {
                    dataRange.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                    dataRange.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                    dataRange.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                    dataRange.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                }

                // Выделим строки подитогов (светло-жёлтый фон)
                for (int row = 2; row <= lastRow; row++)
                {
                    var cellValue = worksheet.Cells[row, 1].Value?.ToString();
                    if (!string.IsNullOrEmpty(cellValue) && cellValue.StartsWith("Подитог"))
                    {
                        using (var subRow = worksheet.Cells[row, 1, row, lastCol])
                        {
                            subRow.Style.Fill.PatternType = ExcelFillStyle.Solid;
                            subRow.Style.Fill.BackgroundColor.SetColor(Color.LightYellow);
                        }
                    }
                }

                // Автоподбор ширины
                worksheet.Cells.AutoFitColumns();

                #endregion

                // второй лист, цитохимия
                CreateCytochemistrySheet(package, cytochemistry, startDate, endDate);

                // третиий Лист, другие пунтктаты
                //AddOtherPunctatesSheet(package, dataList2, startDate, endDate);
                CreateOtherPunctatesSheet(package, dataList2, startDate, endDate);

                // Сохраняем файл
                FileInfo excelFile = new FileInfo(filePath);
                package.SaveAs(excelFile);

            }

        }

        private void CreateOtherPunctatesSheet(ExcelPackage package, List<BoneMarrowRecord> data, DateTime startDate, DateTime endDate)
        {
            var worksheet = package.Workbook.Worksheets.Add("Другие пунктаты");

            // Получаем уникальные даты (сортированные)
            var dates = data.Select(r => r.Date).Distinct().OrderBy(d => d).ToList();
            // Получаем уникальные категории
            var categories = data.Select(r => r.Name).Distinct().OrderBy(n => n).ToList();

            // Заголовки: "Показатель", затем даты, "Итого"
            int colIndex = 1;
            worksheet.Cells[1, colIndex].Value = "Показатель";
            colIndex++;

            foreach (var date in dates)
            {
                worksheet.Cells[1, colIndex].Value = date.ToString("dd.MM");
                colIndex++;
            }

            int totalCol = colIndex;
            worksheet.Cells[1, totalCol].Value = "Итого";

            int currentRow = 2;

            // Для каждой категории
            foreach (var cat in categories)
            {
                worksheet.Cells[currentRow, 1].Value = cat;
                int rowSum = 0;
                int col = 2;
                for (int i = 0; i < dates.Count; i++)
                {
                    var record = data.FirstOrDefault(r => r.Date == dates[i] && r.Name == cat);
                    int count = record?.Count ?? 0;
                    worksheet.Cells[currentRow, col].Value = count;
                    rowSum += count;
                    col++;
                }
                worksheet.Cells[currentRow, totalCol].Value = rowSum;
                currentRow++;
            }

            // (Опционально) Строка "Итого" по всем категориям
            if (categories.Count > 0)
            {
                worksheet.Cells[currentRow, 1].Value = "Всего";
                worksheet.Cells[currentRow, 1].Style.Font.Bold = true;
                int col = 2;
                for (int i = 0; i < dates.Count; i++)
                {
                    int dayTotal = data.Where(r => r.Date == dates[i]).Sum(r => r.Count);
                    worksheet.Cells[currentRow, col].Value = dayTotal;
                    worksheet.Cells[currentRow, col].Style.Font.Bold = true;
                    col++;
                }
                int totalAll = data.Sum(r => r.Count);
                worksheet.Cells[currentRow, totalCol].Value = totalAll;
                worksheet.Cells[currentRow, totalCol].Style.Font.Bold = true;
                currentRow++;
            }

            // Форматирование (аналогично первому листу)
            int lastRow = currentRow - 1;
            int lastCol = totalCol;

            // форматируем если есть хотя бы одна строка данных
            if (lastRow >= 2 && lastCol >= 1)
            {
                // Заголовки
                using (var headerRange = worksheet.Cells[1, 1, 1, lastCol])
                {
                    headerRange.Style.Font.Bold = true;
                    headerRange.Style.Fill.PatternType = ExcelFillStyle.Solid;
                    headerRange.Style.Fill.BackgroundColor.SetColor(Color.LightGray);
                    headerRange.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                    headerRange.Style.Border.BorderAround(ExcelBorderStyle.Thin);
                }

                // Границы для всех данных
                using (var dataRange = worksheet.Cells[2, 1, lastRow, lastCol])
                {
                    dataRange.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                    dataRange.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                    dataRange.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                    dataRange.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                }

                // Автоподбор ширины
                worksheet.Cells.AutoFitColumns();
            }
   
        }

        private void CreateCytochemistrySheet(ExcelPackage package, List<BoneMarrowRecord> data, DateTime startDate, DateTime endDate)
        {
            var worksheet = package.Workbook.Worksheets.Add("Цитохимия");

            // Если данных нет — оставляем понятную заглушку вместо пустого листа
            if (data == null || data.Count == 0)
            {
                worksheet.Cells[1, 1].Value = $"Нет данных за период {startDate:dd.MM.yyyy} – {endDate:dd.MM.yyyy}";
                worksheet.Cells.AutoFitColumns();
                return;
            }

            // Уникальные даты и названия тестов
            var dates = data.Select(r => r.Date).Distinct().OrderBy(d => d).ToList();
            var categories = data.Select(r => r.Name).Distinct().OrderBy(n => n).ToList();

            // Шапка: "Показатель", даты, "Итого"
            int colIndex = 1;
            worksheet.Cells[1, colIndex].Value = "Показатель";
            colIndex++;

            foreach (var date in dates)
            {
                worksheet.Cells[1, colIndex].Value = date.ToString("dd.MM");
                colIndex++;
            }

            int totalCol = colIndex;
            worksheet.Cells[1, totalCol].Value = "Итого";

            int currentRow = 2;

            // Строки по названиям тестов
            foreach (var cat in categories)
            {
                worksheet.Cells[currentRow, 1].Value = cat;
                int rowSum = 0;
                int col = 2;
                for (int i = 0; i < dates.Count; i++)
                {
                    var record = data.FirstOrDefault(r => r.Date == dates[i] && r.Name == cat);
                    int count = record?.Count ?? 0;
                    worksheet.Cells[currentRow, col].Value = count;
                    rowSum += count;
                    col++;
                }
                worksheet.Cells[currentRow, totalCol].Value = rowSum;
                currentRow++;
            }

            // Итоговая строка "Всего"
            worksheet.Cells[currentRow, 1].Value = "Всего";
            worksheet.Cells[currentRow, 1].Style.Font.Bold = true;

            int colT = 2;
            for (int i = 0; i < dates.Count; i++)
            {
                int dayTotal = data.Where(r => r.Date == dates[i]).Sum(r => r.Count);
                worksheet.Cells[currentRow, colT].Value = dayTotal;
                worksheet.Cells[currentRow, colT].Style.Font.Bold = true;
                colT++;
            }
            int totalAll = data.Sum(r => r.Count);
            worksheet.Cells[currentRow, totalCol].Value = totalAll;
            worksheet.Cells[currentRow, totalCol].Style.Font.Bold = true;
            currentRow++;

            // Форматирование (как на остальных листах)
            int lastRow = currentRow - 1;
            int lastCol = totalCol;

            using (var headerRange = worksheet.Cells[1, 1, 1, lastCol])
            {
                headerRange.Style.Font.Bold = true;
                headerRange.Style.Fill.PatternType = ExcelFillStyle.Solid;
                headerRange.Style.Fill.BackgroundColor.SetColor(Color.LightGray);
                headerRange.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                headerRange.Style.Border.BorderAround(ExcelBorderStyle.Thin);
            }

            using (var dataRange = worksheet.Cells[2, 1, lastRow, lastCol])
            {
                dataRange.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                dataRange.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                dataRange.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                dataRange.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
            }

            worksheet.Cells.AutoFitColumns();
        }

        // Добавление выгрузки по другим пунктатам в отчет
        private void AddOtherPunctatesSheet(ExcelPackage package, List<BoneMarrowRecord> data, DateTime startDate, DateTime endDate)
        {
            // Добавляем новый лист
            var worksheet = package.Workbook.Worksheets.Add("Другие пунктаты");

            // Заголовки
            worksheet.Cells[1, 1].Value = "Дата";
            worksheet.Cells[1, 2].Value = "Тип пунктата";
            worksheet.Cells[1, 3].Value = "Количество";

            // Заполняем данные
            int row = 2;
            foreach (var record in data)
            {
                worksheet.Cells[row, 1].Value = record.Date.ToString("dd.MM.yyyy");
                worksheet.Cells[row, 2].Value = record.Name;
                worksheet.Cells[row, 3].Value = record.Count;
                row++;
            }

            // Автоподбор ширины
            worksheet.Cells.AutoFitColumns();

            // Дополнительное форматирование (по желанию)
            using (var range = worksheet.Cells[1, 1, 1, 3])
            {
                range.Style.Font.Bold = true;
                range.Style.Fill.PatternType = ExcelFillStyle.Solid;
                range.Style.Fill.BackgroundColor.SetColor(Color.LightGray);
            }

            // 1. Границы для заголовков (строка 1)
            using (var headerRange = worksheet.Cells[1, 1, 1, 3])
            {
                headerRange.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                headerRange.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                headerRange.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                headerRange.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
            }

            // 2. Границы для данных (если есть строки)
            int lastRow = row - 1; // последняя заполненная строка
            if (lastRow >= 2)
            {
                using (var dataRange = worksheet.Cells[2, 1, lastRow, 3])
                {
                    dataRange.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                    dataRange.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                    dataRange.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                    dataRange.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                }
            }
        }

        #endregion
    }
}
