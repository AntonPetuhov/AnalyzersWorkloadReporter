using Microsoft.Data.SqlClient;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Text;

namespace AnalyzersWorkloadReporter
{
    // Отчет по невыполненным заявкам
    public class UnexecutedInvReporter
    {
        private const string ReportKey = "UnexecutedInvestigations";
        private readonly ReportMailSettings settings;
        private readonly Logger logger;
        private readonly MailSender mailSender;

        string user = "mielogrammauser";
        string password = "Qw123456";
        private const string KDLConnectionString = "Server=CGM-APP11\\SQLCGMAPP11;Database=KDLPROD;MultipleActiveResultSets=true;TrustServerCertificate=True;";

        public UnexecutedInvReporter(Logger logger)
        {
            this.logger = logger;
            this.settings = new ReportMailSettings();
            mailSender = new MailSender(logger);
        }

        // Вспомогательный класс для хранения записи из БД
        private class UnexecutedInvRecord
        {
            public string RID { get; set; }
            public DateTime ArrivalDate { get; set; }
            public string PatientID { get; set; }
            public string FIO { get; set; }
            public string Inv { get; set; }
            public string InvName { get; set; }
            public string ClientCode { get; set; }
            //public int ClientCode { get; set; }
            public string Client { get; set; }
            
        }

        public async Task GenerateReportAsync(DateTime startDate, DateTime endDate)
        {
            try
            {
                logger.Log($"Начало формирования отчета невыполненным исследованиям. Дата формирования: {DateTime.Now.ToString()}");

                List<UnexecutedInvRecord> records = new List<UnexecutedInvRecord>();

                logger.Log($"Период отчёта С: {startDate:dd.MM.yyyy} По: {endDate:dd.MM.yyyy}");

                // Загрузка данных и формирование Excel

                logger.Log($"Получение данных из БД...");
                records = GetDataFromDB(startDate, endDate);

                if (records == null || records.Count == 0)
                {
                    logger.Log("Нет данных для формирования отчёта.");
                    //return;
                }

                string fileName = $"Отчет_Невыполненные заявки_{startDate:yyyyMMdd}_{endDate:yyyyMMdd}.xlsx";
                string filePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, fileName);

                GenerateExcelReport(records, filePath, startDate, endDate);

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
                logger.Log($"Ошибка при формировании отчёта по невыполненным заявкам: {ex}");
            }
        }

        // получение данных из БД
        private List<UnexecutedInvRecord> GetDataFromDB(DateTime startDate, DateTime endDate)
        {
            var records = new List<UnexecutedInvRecord>();

            //KDLConnectionString = string.Concat(KDLConnectionString, $"User Id = {user}; Password = {password}");

            var DBconnection = new SqlConnectionStringBuilder(KDLConnectionString)
            {
                UserID = user,
                Password = password
            };

            string query = """
                            SELECT DISTINCT
                                r.rem_rid                          AS RID
                                , b.bes_ank_dttm                     AS ArrivalDate
                                , p.pop_pid                          AS PatientID
                                --, p.pop_enamn + ' ' + p.pop_fnamn    AS FIO
                                , CONCAT(p.pop_enamn, ' ', p.pop_fnamn)    AS FIO
                                , und.und_kod                        AS inv
                                , und.und_benamning                  AS inv_name
                                , r.adr_kod_svar1                    AS ClientCode
                                , a1.adr_beteckn                     AS Client
                            FROM dbo.remiss (NOLOCK) r 
                            INNER JOIN dbo.bestall (NOLOCK) b 
                                ON b.rem_id = r.rem_id 
                            INNER JOIN KDLPROD..pop (NOLOCK) p 
                                ON r.pop_pid = p.pop_pid
                            INNER JOIN KDLPROD..ana (NOLOCK) a 
                                ON a.ana_analyskod = b.ana_analyskod AND a.ana_aktiv = 'X' 
                            INNER JOIN KDLPROD..disciplin (NOLOCK) d 
                                ON d.dis_kod = a.dis_kod
                            LEFT JOIN KDLPROD..investigation_order (NOLOCK) io 
                                ON b.rem_id = io.rem_id AND b.pro_id = io.pro_id AND b.ana_analyskod = io.ana_analyskod
                            LEFT JOIN KDLPROD..undersokning (NOLOCK) und 
                                ON io.und_kod = und.und_kod
                            INNER JOIN adr a1 
                                ON a1.adr_kod = r.adr_kod_svar1
                            WHERE 
                                b.bes_t_dttm IS NULL
                                AND b.bes_ank_dttm >= @StartDate_
                                AND b.bes_ank_dttm <= @EndDate_
                                AND d.dis_kod <> 'F'
                                AND p.pop_pid NOT IN ('76307', '000001', '0001', '0000001', '00001')
                            ORDER BY ArrivalDate, RID, inv;
                            """;

            //using (SqlConnection connection = new SqlConnection(KDLConnectionString))
            using (SqlConnection connection = new SqlConnection(DBconnection.ConnectionString))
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

                    logger.Log($"Получение данных по невыполненным заявкам");
                    //logger.Log($"{command.CommandText}");

                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        if (reader.HasRows)
                        {
                            while (reader.Read())
                            {
                                records.Add(new UnexecutedInvRecord
                                {
                                    RID = reader.GetString(0),
                                    ArrivalDate = reader.GetDateTime(1),
                                    PatientID = reader.GetString(2),
                                    //FIO = reader.GetString(3),
                                    //Inv = reader.GetString(4),
                                    //InvName = reader.GetString(5),
                                    //ClientCode = reader.GetString(6),
                                    //Client = reader.GetString(7)
                                    FIO = reader.IsDBNull(3) ? string.Empty : reader.GetString(3),
                                    Inv = reader.IsDBNull(4) ? string.Empty : reader.GetString(4),
                                    InvName = reader.IsDBNull(5) ? string.Empty : reader.GetString(5),
                                    ClientCode = reader.IsDBNull(6) ? string.Empty : reader.GetString(6),
                                    Client = reader.IsDBNull(7) ? string.Empty : reader.GetString(7)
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
        private string GenerateExcelReport(List<UnexecutedInvRecord> records,  string filePath, DateTime startDate, DateTime endDate)
        {
            ExcelPackage.License.SetNonCommercialPersonal("FNKC");

            logger.Log($"Фомрирование Excel отчета...");

            using var package = new ExcelPackage();
            var ws = package.Workbook.Worksheets.Add("Невыполненные заявки");

            const int columnCount = 8;
            string[] headers =
            {
                "RID",
                "Дата поступления",
                "ID пациента",
                "ФИО",
                "Код исследования",
                "Наименование исследования",
                "Код клиента",
                "Клиент"
            };

            // заголовок отчёта
            ws.Cells[1, 1].Value =
                $"Отчёт по невыполненным заявкам за период с {startDate:dd.MM.yyyyy HH:mm:ss} по {endDate:dd.MM.yyyy HH:mm:ss}";
            ws.Cells[1, 1, 1, columnCount].Merge = true;
            var titleRange = ws.Cells[1, 1, 1, columnCount];
            titleRange.Style.Font.Bold = true;
            titleRange.Style.Font.Size = 12;
            titleRange.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            titleRange.Style.VerticalAlignment = ExcelVerticalAlignment.Center;
            ws.Row(1).Height = 22;

            // шапка таблицы
            const int headerRow = 2;
            for (int i = 0; i < headers.Length; i++)
                ws.Cells[headerRow, i + 1].Value = headers[i];

            var headerRange = ws.Cells[headerRow, 1, headerRow, columnCount];
            headerRange.Style.Font.Bold = true;
            headerRange.Style.Font.Color.SetColor(Color.White);
            headerRange.Style.Fill.PatternType = ExcelFillStyle.Solid;
            headerRange.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(68, 114, 196)); // #4472C4
            headerRange.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            headerRange.Style.VerticalAlignment = ExcelVerticalAlignment.Center;
            headerRange.Style.WrapText = true;
            ws.Row(headerRow).Height = 30;

            // данные
            int row = headerRow + 1;
            foreach (var rec in records)
            {
                ws.Cells[row, 1].Value = rec.RID;
                ws.Cells[row, 2].Value = rec.ArrivalDate;
                ws.Cells[row, 2].Style.Numberformat.Format = "dd.MM.yyyy HH:mm";
                ws.Cells[row, 3].Value = rec.PatientID;
                ws.Cells[row, 4].Value = rec.FIO;
                ws.Cells[row, 5].Value = rec.Inv;
                ws.Cells[row, 6].Value = rec.InvName;
                ws.Cells[row, 7].Value = rec.ClientCode; 
                ws.Cells[row, 8].Value = rec.Client;
                row++;
            }
            int lastRow = row - 1;

            // Границы всей таблицы (внешние + внутренние)
            var tableRange = ws.Cells[headerRow, 1, lastRow, columnCount];
            tableRange.Style.Border.Top.Style = ExcelBorderStyle.Thin;
            tableRange.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
            tableRange.Style.Border.Left.Style = ExcelBorderStyle.Thin;
            tableRange.Style.Border.Right.Style = ExcelBorderStyle.Thin;
            tableRange.Style.VerticalAlignment = ExcelVerticalAlignment.Center;

            if (lastRow > headerRow)
            {
                // Выравнивание по центру
                ws.Cells[headerRow + 1, 1, lastRow, 1].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center; // RID
                ws.Cells[headerRow + 1, 2, lastRow, 2].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center; // Дата
                ws.Cells[headerRow + 1, 3, lastRow, 3].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center; // PatientID
                ws.Cells[headerRow + 1, 5, lastRow, 5].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center; // Inv
                ws.Cells[headerRow + 1, 8, lastRow, 8].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center; // ClientCode

                // «Зебра» — лёгкая подсветка чётных строк данных
                for (int r = headerRow + 1; r <= lastRow; r++)
                {
                    if ((r - headerRow) % 2 == 0)
                    {
                        var fillRange = ws.Cells[r, 1, r, columnCount];
                        fillRange.Style.Fill.PatternType = ExcelFillStyle.Solid;
                        fillRange.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(237, 242, 250)); // #EDF2FA
                    }
                }

                // Автофильтр по шапке
                ws.Cells[headerRow, 1, lastRow, columnCount].AutoFilter = true;
            }

            // Автоширина столбцов (от 10 до 55 символов)
            ws.Cells[1, 1, lastRow, columnCount].AutoFitColumns(10, 55);

            // Закрепление шапки
            ws.View.FreezePanes(headerRow + 1, 1);

            // Настройки печати
            ws.PrinterSettings.Orientation = eOrientation.Landscape;
            ws.PrinterSettings.FitToPage = true;
            ws.PrinterSettings.FitToWidth = 1;
            ws.PrinterSettings.FitToHeight = 0;
            ws.PrinterSettings.RepeatRows = new ExcelAddress($"1:{headerRow}");

            // сохраняем отчет
            var fi = new FileInfo(filePath);
            package.SaveAs(fi);

            return filePath;

        }
        #endregion
    }
}
