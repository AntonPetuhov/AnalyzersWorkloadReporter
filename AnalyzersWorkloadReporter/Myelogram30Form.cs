using Microsoft.Data.SqlClient;
using System;
using System.Collections.Generic;
using System.Text;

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
            public DateTime Date { get; set; }
            public string Name { get; set; }
            public int Count { get; set; }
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
            }
            catch (Exception ex)
            {
                logger.Log($"Ошибка при формировании отчёта по миелограммам: {ex}");
            }
        }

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

                }
            }



    }    
}
