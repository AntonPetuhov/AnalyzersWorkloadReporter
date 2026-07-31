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
        private readonly Logger logger;
        private readonly MailSender mailSender;

        string user = "ReportUser";
        string password = "Ru123456";
        string myeloConnectionString = "Server=LIS-DATA\\MSSQL;Database=KdlDB;MultipleActiveResultSets=true;TrustServerCertificate=True;";

        string[] emailsTo = { "anton.petuhov@dgoi.ru" }; // кому отправляем отчет
        private const string send_mail_subj = "Отчет по количеству пунктатов КМ";
        private const string send_mail_text = "Отчет по количеству пунктатов КМ";

        public BoneMarrowReporter(Logger logger)
        {
            this.logger = logger;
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

                // Формируем Excel-файл
                string fileName = $"Отчёт по пунктатам костного мозга с {startDate:dd.MM.yyyy} по {endDate:dd.MM.yyyy}.xlsx";
                string filePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, fileName);
                CreateExcelReport(records, filePath, startDate, endDate);

                logger.Log($"Отправка отчета на почту.");
                try
                {
                    // отправка отчета на email
                    //var emailService = new MailSender(reportlogger);
                    var emailService = new MailSender(logger, emailsTo, send_mail_subj, send_mail_text);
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

        // получение данных из БД
        private List<BoneMarrowRecord> GetDataFromDB(DateTime startDate, DateTime endDate)
        {
            var records = new List<BoneMarrowRecord>();

            myeloConnectionString = string.Concat(myeloConnectionString, $"User Id = {user}; Password = {password}");

            string query = "SELECT CAST(rs.Req_Status_Chg_Date AS DATE) AS Дата, 'Принято заказов' AS Название, COUNT(DISTINCT rs.Request) AS Количество " +
                           "FROM Request.Request_Status rs " +
                           "WHERE rs.status = 2 AND rs.Req_Status_Chg_Date >= @StartDate AND rs.Req_Status_Chg_Date < DATEADD(DAY, 1, @EndDate) " +
                           "GROUP BY CAST(rs.Req_Status_Chg_Date AS DATE) " +
                           "UNION ALL " +
                           "SELECT CAST(reg.RegDate AS DATE) AS Дата, 'Принято пунктатов' AS Название, COUNT(s.Biomaterial) AS Количество " +
                           "FROM Request.Sample s " +
                           "CROSS APPLY(SELECT rs2.Req_Status_Chg_Date AS RegDate FROM Request.Request_Status rs2 WHERE rs2.Request = s.Request AND rs2.Status = 2) reg " +
                           "WHERE reg.RegDate >= @StartDate AND reg.RegDate < DATEADD(DAY, 1, @EndDate) " +
                           "GROUP BY CAST(reg.RegDate AS DATE) " +
                           "UNION ALL " +
                           "SELECT CAST(val.ValDate AS DATE) AS Дата, 'Выдано заключений - описание' AS Название, COUNT(DISTINCT dfr.Request) AS Количество " +
                           "FROM Request.Dyn_Field_Req dfr " +
                           "CROSS APPLY(SELECT rs3.Req_Status_Chg_Date AS ValDate FROM Request.Request_Status rs3 WHERE rs3.Request = dfr.Request AND rs3.Status = 7) val " +
                           "WHERE dfr.Dyn_Field_Item IN(65, 66, 68, 102) AND val.ValDate >= @StartDate AND val.ValDate < DATEADD(DAY, 1, @EndDate) " +
                           "GROUP BY CAST(val.ValDate AS DATE) " +
                           "UNION ALL " +
                           "SELECT CAST(val2.ValDate AS DATE) AS Дата, 'Выдано пунктатов' AS Название, COUNT(s2.Biomaterial) AS Количество " +
                           "FROM Request.Sample s2 " +
                           "CROSS APPLY(SELECT rs4.Req_Status_Chg_Date AS ValDate FROM Request.Request_Status rs4 WHERE rs4.Request = s2.Request AND rs4.Status = 7) val2 " +
                           "WHERE val2.ValDate >= @StartDate AND val2.ValDate < DATEADD(DAY, 1, @EndDate) " +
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

        // формирование отчета в excel
        private void CreateExcelReport(List<BoneMarrowRecord> data, string filePath, DateTime startDate, DateTime endDate)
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
                    ("Выдано", new List<string> { "Выдано заключений - описание", "Выдано пунктатов" })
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
                            groupSumsByDay[group.GroupName][i] += count; // накапливает сумму по дням для всех категорий группы.
                            col++;
                        }
                        // Итого по строке
                        worksheet.Cells[currentRow, totalCol].Value = rowSum;
                        groupTotalSums[group.GroupName] += rowSum;
                        currentRow++;
                    }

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
                    currentRow++;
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

                // Сохраняем файл
                FileInfo excelFile = new FileInfo(filePath);
                package.SaveAs(excelFile);

            }

        }
    }
}
