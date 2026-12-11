using Microsoft.Data.SqlClient;
using System;
using System.Collections.Generic;
using System.Text;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using System.Drawing;

namespace AnalyzersWorkloadReporter
{
    public class Myelogram30Form
    {
        private const string ReportKey = "Myelogram";
        private readonly ReportMailSettings settings;
        private readonly Logger logger;
        private readonly MailSender mailSender;

        string user = "ReportUser";
        string password = "Ru123456";
        string myeloConnectionString = "Server=LIS-DATA\\MSSQL;Database=KdlDB;MultipleActiveResultSets=true;TrustServerCertificate=True;";


        public Myelogram30Form(Logger logger)
        {
            this.logger = logger;
            this.settings = new ReportMailSettings();
            mailSender = new MailSender(logger);
        }

        // Вспомогательный класс для хранения записи из БД
        private class Myelogram30FormRecord
        {
            // public DateTime Date { get; set; }
            public string Name { get; set; }
            // public int Count { get; set; }
            public int hspCount { get; set; }
            public int expressCount { get; set; }
            public int consultCount { get; set; }
            public int ruspoleCount { get; set; }
            public int RPlabCount { get; set; }
        }

        public async Task GenerateReportAsync(DateTime startDate, DateTime endDate)
        {
            try
            {
                logger.Log($"Начало формирования отчета по миелограммам. Дата формирования: {DateTime.Now.ToString()}");

                List<Myelogram30FormRecord> records = new List<Myelogram30FormRecord>();

                logger.Log($"Период отчёта С: {startDate:dd.MM.yyyy} По: {endDate:dd.MM.yyyy}");

                // Загрузка данных и формирование Excel

                logger.Log($"Получение данных из БД...");
                records = GetDataFromDB(startDate, endDate);

                if (records == null || records.Count == 0)
                {
                    logger.Log("Нет данных по миелограммам для формирования отчёта.");
                    //return;
                }

                var cytochemRecords = new List<Myelogram30FormRecord>();
                cytochemRecords = GetDataCytoChemFromDB(startDate, endDate);

                if (cytochemRecords == null || cytochemRecords.Count == 0)
                {
                    logger.Log("Нет данных по цитохимии для формирования отчёта.");
                    //return;
                }

                string fileName = $"Отчет_миелограммы_ЦХ_{startDate:yyyyMMdd}_{endDate:yyyyMMdd}.xlsx";
                string filePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, fileName);
                GenerateExcelReport(records, cytochemRecords, filePath, startDate, endDate);

                logger.Log($"Отправка отчета на почту.");
                try
                {
                    // отправка отчета на email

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
                logger.Log($"Ошибка при формировании отчёта по миелограммам: {ex}");
            }
        }

        // получение данных из БД по миелограммам
        private List<Myelogram30FormRecord> GetDataFromDB(DateTime startDate, DateTime endDate)
        {
            var records = new List<Myelogram30FormRecord>();

            myeloConnectionString = string.Concat(myeloConnectionString, $"User Id = {user}; Password = {password}");

            string query = """
                           SELECT 'Выдано заключений - описание' AS Название,
                                   COUNT(CASE WHEN r.Department =  17 THEN 1 END) AS Консультативное,
                                   COUNT(CASE WHEN r.Department in (29, 30, 31, 69761, 69762, 69763, 69764) THEN 1 END) AS РП,
                                   COUNT(CASE WHEN r.Department NOT IN (17, 29, 30, 31, 69761, 69762, 69763, 69764) THEN 1 END) AS Стационар
                           FROM Request.Request r
                           WHERE EXISTS (SELECT 1 FROM Request.Dyn_Field_Req dfr WHERE dfr.Request = r.Request_ID AND dfr.Dyn_Field_Item IN (65, 66, 68, 102))
                                 AND EXISTS (SELECT 1 FROM Request.Request_Status rs 
                                                WHERE rs.Request = r.Request_ID AND rs.Status = 7 
                                                AND rs.Req_Status_Chg_Date >= @StartDate_
                                                AND rs.Req_Status_Chg_Date < DATEADD(DAY, 1, @EndDate_))

                           UNION ALL

                           SELECT 'Выдано пунктатов - описание' AS Название,
                                  COUNT(CASE WHEN r.Department =  17 THEN s2.Biomaterial END) AS Консультативное,
                                  COUNT(CASE WHEN r.Department in (29, 30, 31, 69761, 69762, 69763, 69764) THEN s2.Biomaterial END) AS РП,
                                  COUNT(CASE WHEN r.Department NOT IN (17, 29, 30, 31, 69761, 69762, 69763, 69764) THEN s2.Biomaterial END) AS Стационар
                           FROM Request.Sample s2
                           JOIN Request.Request r ON r.Request_ID = s2.Request            
                           WHERE EXISTS (SELECT 1 FROM Request.Request_Status rs
                                            WHERE rs.Request = s2.Request AND rs.Status = 7
                                            AND rs.Req_Status_Chg_Date >= @StartDate_
                                            AND rs.Req_Status_Chg_Date <  DATEADD(DAY, 1, @EndDate_))
                           AND EXISTS (SELECT 1 FROM Request.Dyn_Field_Req dfr WHERE dfr.Request = s2.Request AND dfr.Dyn_Field_Item IN (65, 66, 68, 102))

                           UNION ALL

                           SELECT 'Выдано заключений - поиск' AS Название,
                                  COUNT(CASE WHEN r.Department =  17 THEN 1 END) AS Консультативное,
                                  COUNT(CASE WHEN r.Department in (29, 30, 31, 69761, 69762, 69763, 69764) THEN 1 END) AS РП,
                                  COUNT(CASE WHEN r.Department NOT IN (17, 29, 30, 31, 69761, 69762, 69763, 69764) THEN 1 END) AS Стационар
                          FROM Request.Request r
                          WHERE EXISTS (SELECT 1 FROM Request.Dyn_Field_Req dfr WHERE dfr.Request = r.Request_ID AND dfr.Dyn_Field_Item IN (65, 67, 68, 101, 102, 103))
                          AND EXISTS (SELECT 1 FROM Request.Request_Status rs 
                                        WHERE rs.Request = r.Request_ID AND rs.Status = 7
                                        AND rs.Req_Status_Chg_Date >= @StartDate_
                                        AND rs.Req_Status_Chg_Date <  DATEADD(DAY, 1, @EndDate_))

                          UNION ALL
                            
                          SELECT 'Выдано пунктатов - поиск' AS Название,
                                 COUNT(CASE WHEN r.Department =  17 THEN s2.Biomaterial END) AS Консультативное,
                                 COUNT(CASE WHEN r.Department in (29, 30, 31, 69761, 69762, 69763, 69764) THEN s2.Biomaterial END) AS РП,
                                 COUNT(CASE WHEN r.Department NOT IN (17, 29, 30, 31, 69761, 69762, 69763, 69764) THEN s2.Biomaterial END) AS Стационар
                          FROM Request.Sample s2
                          JOIN Request.Request r ON r.Request_ID = s2.Request            
                          WHERE EXISTS (SELECT 1 FROM Request.Request_Status rs 
                                            WHERE rs.Request = s2.Request AND rs.Status = 7
                                            AND rs.Req_Status_Chg_Date >= @StartDate_
                                            AND rs.Req_Status_Chg_Date <  DATEADD(DAY, 1, @EndDate_))
                          AND EXISTS (SELECT 1 FROM Request.Dyn_Field_Req dfr WHERE dfr.Request = s2.Request AND dfr.Dyn_Field_Item IN (65, 67, 68, 101, 102, 103))

                          UNION ALL

                          SELECT 'Выдано заключений - Заключения ОЛ' AS Название,
                                 COUNT(CASE WHEN r.Department =  17 THEN 1 END) AS Консультативное,
                                 COUNT(CASE WHEN r.Department in (29, 30, 31, 69761, 69762, 69763, 69764) THEN 1 END) AS РП,
                                 COUNT(CASE WHEN r.Department NOT IN (17, 29, 30, 31, 69761, 69762, 69763, 69764) THEN 1 END) AS Стационар
                          FROM Request.Request r
                          WHERE EXISTS (SELECT 1 FROM Request.Dyn_Field_Req dfr
                                            WHERE dfr.Request = r.Request_ID
                                            AND dfr.Dyn_Field_Item IN (70, 71, 72, 73, 74, 75, 76, 77, 78, 79, 80, 81, 82, 83, 84, 85, 86, 87, 88, 89, 90, 91, 92, 93, 94, 95, 96, 97, 98, 99))
                          AND EXISTS (SELECT 1 FROM Request.Request_Status rs
                                        WHERE rs.Request = r.Request_ID AND rs.Status = 7
                                        AND rs.Req_Status_Chg_Date >= @StartDate_
                                        AND rs.Req_Status_Chg_Date <  DATEADD(DAY, 1, @EndDate_))

                         UNION ALL

                         SELECT 'Выдано пунктатов - Заключения ОЛ' AS Название,
                                COUNT(CASE WHEN r.Department =  17 THEN s2.Biomaterial END) AS Консультативное,
                                COUNT(CASE WHEN r.Department in (29, 30, 31, 69761, 69762, 69763, 69764) THEN s2.Biomaterial END) AS РП,
                                COUNT(CASE WHEN r.Department NOT IN (17, 29, 30, 31, 69761, 69762, 69763, 69764) THEN s2.Biomaterial END) AS Стационар
                         FROM Request.Sample s2 
                         JOIN Request.Request r ON r.Request_ID = s2.Request            
                         WHERE EXISTS (SELECT 1 FROM Request.Request_Status rs
                                        WHERE rs.Request = s2.Request AND rs.Status = 7
                                        AND rs.Req_Status_Chg_Date >= @StartDate_
                                        AND rs.Req_Status_Chg_Date <  DATEADD(DAY, 1, @EndDate_))
                        AND EXISTS (SELECT 1 FROM Request.Dyn_Field_Req dfr
                                        WHERE dfr.Request = s2.Request
                                        AND dfr.Dyn_Field_Item IN (70, 71, 72, 73, 74, 75, 76, 77, 78, 79, 80, 81, 82, 83, 84, 85, 86, 87, 88, 89, 90, 91, 92, 93, 94, 95, 96, 97, 98, 99))

                        UNION ALL

                        SELECT 'Выдано заключений - материал не диагностический' AS Название,
                               COUNT(CASE WHEN r.Department =  17 THEN 1 END) AS Консультативное,
                               COUNT(CASE WHEN r.Department in (29, 30, 31, 69761, 69762, 69763, 69764) THEN 1 END) AS РП,
                               COUNT(CASE WHEN r.Department NOT IN (17, 29, 30, 31, 69761, 69762, 69763, 69764) THEN 1 END) AS Стационар
                        FROM Request.Request r
                        WHERE EXISTS (SELECT 1 FROM Request.Dyn_Field_Req dfr WHERE dfr.Request = r.Request_ID AND dfr.Dyn_Field_Item IN (69))
                        AND EXISTS (SELECT 1 FROM Request.Request_Status rs
                                        WHERE rs.Request = r.Request_ID AND rs.Status = 7
                                        AND rs.Req_Status_Chg_Date >= @StartDate_
                                        AND rs.Req_Status_Chg_Date <  DATEADD(DAY, 1, @EndDate_))

                        UNION ALL

                        SELECT 'Выдано пунктатов - материал не диагностический' AS Название,
                               COUNT(CASE WHEN r.Department =  17 THEN s2.Biomaterial END) AS Консультативное,
                               COUNT(CASE WHEN r.Department in (29, 30, 31, 69761, 69762, 69763, 69764) THEN s2.Biomaterial END) AS РП,
                               COUNT(CASE WHEN r.Department NOT IN (17, 29, 30, 31, 69761, 69762, 69763, 69764) THEN s2.Biomaterial END) AS Стационар
                        FROM Request.Sample s2
                        JOIN Request.Request r ON r.Request_ID = s2.Request            
                        WHERE EXISTS (SELECT 1 FROM Request.Request_Status rs
                                        WHERE rs.Request = s2.Request AND rs.Status = 7
                                        AND rs.Req_Status_Chg_Date >= @StartDate_
                                        AND rs.Req_Status_Chg_Date <  DATEADD(DAY, 1, @EndDate_))
                        AND EXISTS (SELECT 1 FROM Request.Dyn_Field_Req dfr WHERE dfr.Request = s2.Request AND dfr.Dyn_Field_Item IN (69))

                       UNION ALL

                       SELECT 'Выдано пунктатов ВСЕГО' AS Название,
                              COUNT(CASE WHEN r.Department =  17 THEN s2.Biomaterial END) AS Консультативное,
                              COUNT(CASE WHEN r.Department in (29, 30, 31, 69761, 69762, 69763, 69764) THEN s2.Biomaterial END) AS РП,
                              COUNT(CASE WHEN r.Department NOT IN (17, 29, 30, 31, 69761, 69762, 69763, 69764) THEN s2.Biomaterial END) AS Стационар
                      FROM Request.Sample s2
                      JOIN Request.Request r ON r.Request_ID = s2.Request
                      WHERE EXISTS (SELECT 1 FROM Request.Request_Status rs
                                        WHERE rs.Request = s2.Request AND rs.Status = 7
                                        AND rs.Req_Status_Chg_Date >= @StartDate_
                                        AND rs.Req_Status_Chg_Date <  DATEADD(DAY, 1, @EndDate_));
            
            """;

            using (SqlConnection connection = new SqlConnection(myeloConnectionString))
            {
                connection.Open();
                SqlCommand command = new SqlCommand(query, connection);
                using (command)
                {
                    // создаем параметры для дат валидации
                    SqlParameter dateFromParam = new SqlParameter("@StartDate_", startDate);
                    command.Parameters.Add(dateFromParam);
                    SqlParameter dateToParam = new SqlParameter("@EndDate_", endDate);
                    command.Parameters.Add(dateToParam);

                    logger.Log($"Получение данных по миелограммам:");
                    logger.Log($"{command.CommandText}");

                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        if (reader.HasRows)
                        {
                            while (reader.Read())
                            {
                                records.Add(new Myelogram30FormRecord
                                {
                                    Name = reader.GetString(0),
                                    hspCount = reader.GetInt32(3),
                                    expressCount = 0,
                                    consultCount = reader.GetInt32(1),
                                    ruspoleCount = reader.GetInt32(2),
                                    RPlabCount = 0,
                                });
                            }

                            logger.Log($"Данные получены.");
                        }
                    }
                }
            }

            return records;
        }

        // получение данных из БД по цитохимии
        private List<Myelogram30FormRecord> GetDataCytoChemFromDB(DateTime startDate, DateTime endDate)
        {
            var records = new List<Myelogram30FormRecord>();

            myeloConnectionString = string.Concat(myeloConnectionString, $"User Id = {user}; Password = {password}");

            /*
            string query = """
                            SELECT
                                i.Investigation_Name AS Название,
                                COUNT(CASE WHEN r.Department =  17 THEN ri.Investigation END) AS Консультативное,
                                COUNT(CASE WHEN r.Department IN (29, 30, 31, 69761, 69762, 69763, 69764) THEN ri.Investigation END) AS РП,
                                COUNT(CASE WHEN r.Department NOT IN (17, 29, 30, 31, 69761, 69762, 69763, 69764) THEN ri.Investigation END) AS Стационар
                            FROM Request.Request_Investigation ri
                            JOIN Request.Request r ON r.Request_ID = ri.Request
                            JOIN Financing.Investigation i ON i.Investigation_ID = ri.Investigation
                            WHERE ri.Investigation IN (143, 144, 145, 146, 147)
                            AND EXISTS (SELECT 1 FROM Request.Request_Status rs
                                        WHERE rs.Request = ri.Request AND rs.Status = 7
                                        AND rs.Req_Status_Chg_Date >= @StartDate_ AND rs.Req_Status_Chg_Date <  DATEADD(DAY, 1, @EndDate_)) 
                            GROUP BY i.Investigation_Name
                            ORDER BY i.Investigation_Name  
            """;
            */

            string query = """
                              SELECT
                                t.Test_Name AS Название,
                                COUNT(CASE WHEN r.Department = 17 THEN rt.Test END) AS Консультативное,
                                COUNT(CASE WHEN r.Department IN (29, 30, 31, 69761, 69762, 69763, 69764) THEN rt.Test END) AS РП,
                                COUNT(CASE WHEN r.Department NOT IN (17, 29, 30, 31, 69761, 69762, 69763, 69764) THEN rt.Test END) AS Стационар
                              FROM Request.Request_Test rt
                              JOIN Request.Request r ON r.Request_ID = rt.Request
                              JOIN Test.Test t ON t.Test_ID = rt.Test
                              WHERE rt.Test IN (481, 482, 483, 484, 485)
                              AND EXISTS (SELECT 1 FROM Request.Request_Status rs 
                                WHERE rs.Request = rt.Request AND rs.Status = 7 
                                AND rs.Req_Status_Chg_Date >= @StartDate_ AND rs.Req_Status_Chg_Date <  DATEADD(DAY, 1, @EndDate_))
                                AND rt.Validation_Date IS NOT NULL
                              GROUP BY t.Test_ID, t.Test_Name
                              ORDER BY t.Test_Name;  
            """;

            using (SqlConnection connection = new SqlConnection(myeloConnectionString))
            {
                connection.Open();
                SqlCommand command = new SqlCommand(query, connection);
                using (command)
                {
                    // создаем параметры для дат валидации
                    SqlParameter dateFromParam = new SqlParameter("@StartDate_", startDate);
                    command.Parameters.Add(dateFromParam);
                    SqlParameter dateToParam = new SqlParameter("@EndDate_", endDate);
                    command.Parameters.Add(dateToParam);

                    logger.Log($"Получение данных по цитохимии:");
                    logger.Log($"{command.CommandText}");

                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        if (reader.HasRows)
                        {
                            while (reader.Read())
                            {
                                records.Add(new Myelogram30FormRecord
                                {
                                    Name = reader.GetString(0),
                                    hspCount = reader.GetInt32(3),
                                    expressCount = 0,
                                    consultCount = reader.GetInt32(1),
                                    ruspoleCount = reader.GetInt32(2),
                                    RPlabCount = 0,
                                });
                            }

                            logger.Log($"Данные получены.");
                        }
                    }
                }
            }

            return records;
        }

        #region Формирование отчета excel
        private string GenerateExcelReport(List<Myelogram30FormRecord> myelogramRecords, List<Myelogram30FormRecord> cytoChemRecords, string filePath, DateTime startDate, DateTime endDate)
        {
            ExcelPackage.License.SetNonCommercialPersonal("FNKC");

            logger.Log($"Фомрирование Excel отчета...");

            const int ColumnCount = 9;

            var darkBlue = System.Drawing.ColorTranslator.FromHtml("#1F4E78");
            var lightBlue = System.Drawing.ColorTranslator.FromHtml("#D9E1F2");
            var white = System.Drawing.Color.White;

            //string fileName = $"Отчет_миелограммы_ЦХ_{startDate:yyyyMMdd}_{endDate:yyyyMMdd}.xlsx";
            //string filePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, fileName);

            using var package = new ExcelPackage();
            var ws = package.Workbook.Worksheets.Add("миелограммы_ЦХ");

            // Строка 1: объединённый заголовок
            var titleRange = ws.Cells[1, 1, 1, ColumnCount];
            titleRange.Merge = true;
            titleRange.Value = "Отчет по миелограммам и цитохимии(30 форма)";
            titleRange.Style.Font.Bold = true;
            titleRange.Style.Font.Size = 14;
            titleRange.Style.Font.Color.SetColor(white);                                   
            titleRange.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            titleRange.Style.VerticalAlignment = ExcelVerticalAlignment.Center;
            titleRange.Style.Fill.PatternType = ExcelFillStyle.Solid;                      
            titleRange.Style.Fill.BackgroundColor.SetColor(darkBlue);                      
            titleRange.Style.Border.BorderAround(ExcelBorderStyle.Medium);
            ws.Row(1).Height = 26;

            // Строка 2: шапка
            string[] headers =
            {
                "№",
                "Наименование раздела с указанием видов проведенных исследований",
                "Стационар (тестов по пробам, без контроля качества и калибровок)",
                "в том числе ЭКСПРЕСС (тестов по пробам, без контроля качества и калибровок)",
                "Консультативный отдел (тестов по пробам, без контроля качества и калибровок)",
                "Русское поле (забор бм в Русском поле, исследование-на Самора Машела)",
                "Русское поле (выполнено в Русском поле)",
                "Калибровки",
                "Контроль качества"
            };
            for (int i = 0; i < headers.Length; i++)
            {
                var cell = ws.Cells[2, i + 1];
                cell.Value = headers[i];
                cell.Style.Font.Bold = true;
                cell.Style.Font.Color.SetColor(white);                                    
                cell.Style.WrapText = true;
                cell.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                cell.Style.VerticalAlignment = ExcelVerticalAlignment.Center;
                cell.Style.Fill.PatternType = ExcelFillStyle.Solid;
                cell.Style.Fill.BackgroundColor.SetColor(darkBlue);
                cell.Style.Border.BorderAround(ExcelBorderStyle.Thin);
            }
            ws.Row(2).Height = 70;

            // Секция "миелограмма / количество пунктатов"
            int row = 3;
            // Название — только в ячейке B (столбец 2)
            ws.Cells[row, 2].Value = "миелограмма / количество пунктатов";

            //Подсветка диапазона B..I, без объединения
            var sectionRange = ws.Cells[row, 2, row, ColumnCount];
            sectionRange.Style.Font.Bold = true;
            sectionRange.Style.Font.Italic = true;
            sectionRange.Style.HorizontalAlignment = ExcelHorizontalAlignment.Left;
            sectionRange.Style.VerticalAlignment = ExcelVerticalAlignment.Center;
            sectionRange.Style.Fill.PatternType = ExcelFillStyle.Solid;
            sectionRange.Style.Fill.BackgroundColor.SetColor(lightBlue);

            ApplyRowBorder(ws, row, ColumnCount);   // границы на всю строку A..I
            ws.Row(row).Height = 20;
            row++;

            // Итог по миелограммам формируется отдельно, здесь просто пишем данные
            foreach (var rec in myelogramRecords)
            {
                WriteRecordRow(ws, row, rec, ColumnCount);
                row++;
            }

            // Секция цитохимии
            int chemTotalRow = row;

            // Название — только в ячейке B (столбец 2)
            ws.Cells[chemTotalRow, 2].Value = "Цитохимические исследования ВСЕГО:";

            //Подсветка диапазона B..I, без объединения
            var chemTotalRange = ws.Cells[chemTotalRow, 2, chemTotalRow, ColumnCount];
            chemTotalRange.Style.Font.Bold = true;
            chemTotalRange.Style.HorizontalAlignment = ExcelHorizontalAlignment.Left;
            chemTotalRange.Style.VerticalAlignment = ExcelVerticalAlignment.Center;
            chemTotalRange.Style.Fill.PatternType = ExcelFillStyle.Solid;
            chemTotalRange.Style.Fill.BackgroundColor.SetColor(lightBlue);

            ApplyRowBorder(ws, chemTotalRow, ColumnCount);
            row++;

            int chemFirstRow = row;
            foreach (var rec in cytoChemRecords)
            {
                WriteRecordRow(ws, row, rec, ColumnCount);
                row++;
            }
            int chemLastRow = row - 1;

            // Формулы "ВСЕГО" по цитохимии
            if (cytoChemRecords.Count > 0)
            {
                ws.Cells[chemTotalRow, 3].Formula = $"SUM(C{chemFirstRow}:C{chemLastRow})";
                ws.Cells[chemTotalRow, 4].Formula = $"SUM(D{chemFirstRow}:D{chemLastRow})";
                ws.Cells[chemTotalRow, 5].Formula = $"SUM(E{chemFirstRow}:E{chemLastRow})";
                ws.Cells[chemTotalRow, 6].Formula = $"SUM(F{chemFirstRow}:F{chemLastRow})";
                ws.Cells[chemTotalRow, 7].Formula = $"SUM(G{chemFirstRow}:G{chemLastRow})";
            }

            // Оформление
            ws.Column(1).Width = 4;
            ws.Column(2).Width = 50;
            for (int c = 3; c <= ColumnCount; c++)
                ws.Column(c).Width = 14;

            ws.View.FreezePanes(3, 1);

            package.SaveAs(new FileInfo(filePath));
            return filePath;
        }

        // Записывает одну запись из БД в строку листа.
        private static void WriteRecordRow(ExcelWorksheet ws, int row, Myelogram30FormRecord rec, int columnCount)
        {
            ws.Cells[row, 2].Value = rec.Name;
            ws.Cells[row, 3].Value = rec.hspCount;
            ws.Cells[row, 4].Value = rec.expressCount;
            ws.Cells[row, 5].Value = rec.consultCount;
            ws.Cells[row, 6].Value = rec.ruspoleCount;
            ws.Cells[row, 7].Value = rec.RPlabCount;
            ApplyRowBorder(ws, row, columnCount);
        }

        private static void ApplyRowBorder(ExcelWorksheet ws, int row, int columnCount)
        {
            var range = ws.Cells[row, 1, row, columnCount];
            range.Style.Border.Top.Style = ExcelBorderStyle.Thin;
            range.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
            range.Style.Border.Left.Style = ExcelBorderStyle.Thin;
            range.Style.Border.Right.Style = ExcelBorderStyle.Thin;
        }

        #endregion
    }
}
