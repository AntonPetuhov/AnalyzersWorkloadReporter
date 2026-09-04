using Microsoft.Data.SqlClient;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using System;
using System.Collections.Generic;
using System.Text;

namespace AnalyzersWorkloadReporter
{
    public class DoctorsOrdersReporter
    {
        private const string ReportKey = "DoctorsOrders";
        private readonly ReportMailSettings settings;

        private readonly Logger logger;
        private readonly MailSender mailSender;

        string user = "mielogrammauser";
        string password = "Qw123456";
        string KDLReportViewConnectionString = "Server=CGM-APP11\\SQLCGMAPP11;Database=KDLPROD;MultipleActiveResultSets=true;TrustServerCertificate=True;";

        public DoctorsOrdersReporter(Logger logger)
        {
            this.logger = logger;
            this.settings = new ReportMailSettings();
            mailSender = new MailSender(logger);
        }

        // Вспомогательный класс для хранения записи из БД
        private class DoctorsOrdersRecord
        {
            public string ClientCode { get; set; }
            public string Client { get; set; }
            public string Doctor { get; set; }
            public string RID { get; set; }
            public string FIO { get; set; }
            public DateTime SampleDate { get; set; }
            public string InvCode { get; set; }
            public string Inv { get; set; }
            public DateTime RegDate { get; set; }
        }

        public async Task GenerateReportAsync(DateTime startDate, DateTime endDate)
        {
            try
            {
                logger.Log($"Начало формирования отчета по назначениям врачей. Дата формирования: {DateTime.Now.ToString()}");

                List<DoctorsOrdersRecord> records = new List<DoctorsOrdersRecord>();

                logger.Log($"Период отчёта С: {startDate:dd.MM.yyyy} По: {endDate:dd.MM.yyyy}");
                logger.Log($"Получение данных из БД...");
                records = GetDataFromDB(startDate, endDate);

                if (records == null || records.Count == 0)
                {
                    logger.Log("Нет данных для формирования отчёта.");
                    return;
                }

                string fileName = $"Отчет по назначениям врачей {startDate:dd.MM.yyyy} - {endDate:dd.MM.yyyy}.xlsx";
                string filePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, fileName);

                CreateExcelReport(records, filePath, startDate, endDate);

                logger.Log($"Отправка отчета на почту.");
                try
                {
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
                logger.Log($"Ошибка при формировании отчёта по назначениям врачей: {ex}");
            }
        }

        #region получение данных из БД
        private List<DoctorsOrdersRecord> GetDataFromDB(DateTime startDate, DateTime endDate)
        {
            var records = new List<DoctorsOrdersRecord>();

            KDLReportViewConnectionString = string.Concat(KDLReportViewConnectionString, $"User Id = {user}; Password = {password}");

            string query = "SELECT kv.ClientCode AS [Код отеделения], kv.Client AS [Отделение], kv.doctor AS [Назначивший врач], " +
                           "kv.RID, kv.FIO, " +
                           "MIN(kv.BiomaterialDate + CAST(kv.BiomaterialTime AS DATETIME)) AS [Дата и время биоматериала], " +
                           "kv.inv AS [Код исследования], kv.inv_name AS [Исследование], MIN(kv.RegistrationDate) AS [Дата взятия биоматериала] " +
                           "FROM KDLPROD..KDLReportView kv WHERE kv.ValidationDate >= @StartDate AND  kv.ValidationDate <= @EndDate AND kv.test_code NOT IN ('ГЕМ_КОМ') " +
                           "GROUP BY kv.ClientCode, kv.Client, kv.doctor, kv.RID, kv.FIO, kv.BiomaterialDate, kv.inv, kv.inv_name, kv.RegistrationDate " +
                           "ORDER BY kv.Client, kv.doctor, kv.inv_name;";

            

            using (SqlConnection connection = new SqlConnection(KDLReportViewConnectionString))
            {
                connection.Open();

                SqlCommand command = new SqlCommand(query, connection);
                command.CommandTimeout = 120;
                using (command)
                {
                    // создаем параметры для дат валидации
                    SqlParameter dateFromParam = new SqlParameter("@StartDate", startDate);
                    command.Parameters.Add(dateFromParam);
                    SqlParameter dateToParam = new SqlParameter("@EndDate", endDate);
                    command.Parameters.Add(dateToParam);

                    logger.Log($"Получение данных по назначениям врачей");
                    logger.Log($"{command.CommandText}");

                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        if (reader.HasRows)
                        {
                            while (reader.Read())
                            {
                                /*
                                records.Add(new DoctorsOrdersRecord
                                {
                                    ClientCode = reader.GetString(0),
                                    Client = reader.GetString(1),
                                    Doctor = reader.GetString(2),
                                    RID = reader.GetString(3),
                                    FIO = reader.GetString(4),
                                    //SampleDate = reader.GetDateTime(5),
                                    SampleDate = reader.IsDBNull(5) ? DateTime.MinValue : reader.GetDateTime(5),
                                    InvCode = reader.GetString(6),
                                    Inv = reader.GetString(7),
                                    //RegDate = reader.GetDateTime(8)
                                    RegDate = reader.IsDBNull(8) ? DateTime.MinValue : reader.GetDateTime(8)
                                });
                                */

                                records.Add(new DoctorsOrdersRecord
                                {
                                    ClientCode = reader.IsDBNull(0) ? "" : reader.GetString(0),
                                    Client = reader.IsDBNull(1) ? "" : reader.GetString(1),
                                    Doctor = reader.IsDBNull(2) ? "" : reader.GetString(2),
                                    RID = reader.IsDBNull(3) ? "" : reader.GetString(3),
                                    FIO = reader.IsDBNull(4) ? "" : reader.GetString(4),
                                    SampleDate = reader.IsDBNull(5) ? DateTime.MinValue : reader.GetDateTime(5),
                                    InvCode = reader.IsDBNull(6) ? "" : reader.GetString(6),
                                    Inv = reader.IsDBNull(7) ? "" : reader.GetString(7),
                                    RegDate = reader.IsDBNull(8) ? DateTime.MinValue : reader.GetDateTime(8)
                                });
                            }

                            logger.Log($"Данные получены.");
                        }
                    }
                }
            }

            return records;
        }
        #endregion

        #region формирование отчета в excel
        private void CreateExcelReport(List<DoctorsOrdersRecord> data, string filePath, DateTime startDate, DateTime endDate)
        {
            ExcelPackage.License.SetNonCommercialPersonal("FNKC");

            logger.Log($"Фомрирование Excel отчета...");

            using (var package = new ExcelPackage())
            {
                var worksheet = package.Workbook.Worksheets.Add("Назначения");

                // Заголовки
                string[] headers = {
                                    "Код отделения", "Отделение", "Назначивший врач",
                                    "RID", "ФИО", "Дата биоматериала",
                                    "Код исследования", "Исследование", "Дата регистрации"
                                    };

                for (int i = 0; i < headers.Length; i++)
                    worksheet.Cells[1, i + 1].Value = headers[i];

                // Стиль заголовков
                using (var range = worksheet.Cells[1, 1, 1, headers.Length])
                {
                    range.Style.Font.Bold = true;
                    range.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                    range.Style.VerticalAlignment = ExcelVerticalAlignment.Center;
                    range.Style.Fill.PatternType = ExcelFillStyle.Solid;
                    range.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.LightSteelBlue);
                    range.Style.Border.BorderAround(ExcelBorderStyle.Thin);
                }

                // 2. Палитра цветов для отделений
                System.Drawing.Color[] clientColors = new System.Drawing.Color[]
                {
                    System.Drawing.Color.FromArgb(220, 230, 241), // светло-голубой
                    System.Drawing.Color.FromArgb(255, 242, 204), // светло-жёлтый
                    System.Drawing.Color.FromArgb(198, 224, 180), // светло-зелёный
                    System.Drawing.Color.FromArgb(255, 204, 204), // светло-розовый
                    System.Drawing.Color.FromArgb(204, 204, 255), // светло-сиреневый
                    System.Drawing.Color.FromArgb(255, 204, 153), // светло-оранжевый
                    System.Drawing.Color.FromArgb(204, 255, 204), // бледно-зелёный
                    System.Drawing.Color.FromArgb(255, 153, 204), // светло-малиновый
                    System.Drawing.Color.FromArgb(204, 229, 255), // небесно-голубой
                    System.Drawing.Color.FromArgb(255, 229, 204)  // персиковый
                };

                // 3. Заполнение данных
                int row = 2;
                string currentClient = null;
                int colorIndex = -1; // -1 означает, что ещё не было отделений

                foreach (var record in data)
                {
                    // Если сменилось отделение – берём следующий цвет
                    if (currentClient != record.Client)
                    {
                        currentClient = record.Client;
                        colorIndex = (colorIndex + 1) % clientColors.Length; // циклически
                    }

                    // Записываем данные
                    worksheet.Cells[row, 1].Value = record.ClientCode;
                    worksheet.Cells[row, 2].Value = record.Client;
                    worksheet.Cells[row, 3].Value = record.Doctor;
                    worksheet.Cells[row, 4].Value = record.RID;
                    worksheet.Cells[row, 5].Value = record.FIO;
                    worksheet.Cells[row, 6].Value = record.SampleDate;
                    worksheet.Cells[row, 7].Value = record.InvCode;
                    worksheet.Cells[row, 8].Value = record.Inv;
                    worksheet.Cells[row, 9].Value = record.RegDate;

                    // Применяем цвет фона для всей строки
                    using (var rowRange = worksheet.Cells[row, 1, row, headers.Length])
                    {
                        rowRange.Style.Fill.PatternType = ExcelFillStyle.Solid;
                        rowRange.Style.Fill.BackgroundColor.SetColor(clientColors[colorIndex]);
                        rowRange.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                        rowRange.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                        rowRange.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                        rowRange.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                    }

                    row++;
                }

                // 4. Форматирование
                worksheet.Cells[1, 1, row - 1, headers.Length].AutoFitColumns();
                worksheet.Cells[1, 1, row - 1, headers.Length].Style.VerticalAlignment = ExcelVerticalAlignment.Center;

                // Формат дат
                worksheet.Cells[1, 6, row - 1, 6].Style.Numberformat.Format = "dd.MM.yyyy HH:mm";
                worksheet.Cells[1, 9, row - 1, 9].Style.Numberformat.Format = "dd.MM.yyyy HH:mm";

                // Закрепляем заголовок
                worksheet.View.FreezePanes(2, 1);

                // 5. Сохранение
                System.IO.FileInfo fileInfo = new System.IO.FileInfo(filePath);
                package.SaveAs(fileInfo);

                logger.Log($"Excel-файл сохранён: {filePath}");

            }
        }
        #endregion
    }
}
